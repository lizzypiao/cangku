"""
一份式《新手一次性初始化总表.xlsx》生成器与无损并发增量导入器 (V1.3)
终审加固：
1. 严格有限数值校验：增加 math.isfinite 与合理上限 (<= 1e12) 检查，严禁 inf / -inf / nan 超界浮点落账！
2. 彻底废除旧快照整库覆盖 (replace_from)：
   - 阶段一：克隆候选库试导入 + 运行全套沙盒自检（验证表格、公式与功能 100% 正常）；
   - 阶段二：直接在正式库唯一 BEGIN IMMEDIATE 独占写事务内对实时最新账本做增量合并！
     即便在阶段一校验期间有员工刚刚确认入库了 7 公斤（库存 120->127），该笔新入库流水与 127 公斤库存也 100% 完好保留，绝不被旧快照抹掉！
3. 总表、公章、数据库三件套失败一致性回滚 + .system/last_good_init.xlsx 自动备份：
   - 写库成功前不覆盖正式总表；若用户在根目录手工改坏了总表导致聊天“导入总表”失败，支持一键恢复上一份已知良好总表；若切换末尾文件落盘异常，数据库与文件联动回滚！
"""
from __future__ import annotations

import hashlib
import io
import json
import math
import os
import secrets
import sqlite3
import tempfile
import threading
from contextlib import contextmanager
from decimal import Decimal
from pathlib import Path
from typing import Any, Iterator

try:
    import fcntl
except ImportError:  # pragma: no cover - Windows
    fcntl = None  # type: ignore[assignment]

try:
    import msvcrt
except ImportError:  # pragma: no cover - POSIX
    msvcrt = None  # type: ignore[assignment]

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation

from .cost_calc import compile_human_formula, evaluate_cost_formula, normalize_formula_expr, parse_param_cell
from .db import DEFAULT_SETTINGS, LedgerDB, now_str
from .smart_assist import detect_xls_binary_hint, normalize_broadcast_schedule, translate_error_to_plain_chinese


EMPTY_TOKENS = {"", "无", "没有", "暂无", "否", "跳过", "-", "none", "null", "n/a"}
MAX_ALLOWED_NUMBER = 1_000_000_000_000.0  # 1万亿上限，拦截浮点溢出 inf


class ImportCommittedFileSyncWarning(RuntimeError):
    """正式账库已提交并启用新版本，但提交后的文件同步或恢复日志清理步骤遇到异常。"""

    def __init__(
        self,
        bundle_version: int,
        summary: dict[str, Any],
        test_report: dict[str, Any],
        file_error: BaseException,
        files_all_synced: bool = False,
    ) -> None:
        self.bundle_version = int(bundle_version)
        self.summary = summary
        self.test_report = test_report
        self.file_error = file_error
        self.files_all_synced = bool(files_all_synced)
        stage_desc = "本地文件已同步，仅恢复日志待清理" if self.files_all_synced else "本地总表/备份文件待恢复"
        super().__init__(
            f"正式账库已启用第 v{bundle_version} 版（公司：{summary.get('company_name', '')}），"
            f"{stage_desc}：{file_error}"
        )


_TL_FLOCKS = threading.local()


@contextmanager
def _acquire_import_publish_lock(db: LedgerDB, sys_dir: Path) -> Iterator[None]:
    """
    可重入跨平台多进程+多线程串行导入发布锁：
    - 同进程多线程：db.import_publish_lock (RLock)
    - 跨进程锁：POSIX fcntl.flock / Windows msvcrt.locking + 全平台 SQLite 原生 BEGIN IMMEDIATE 内核文件锁
      （即便在缺少 fcntl 的 Windows 或模拟无 fcntl 多进程环境中，也能 100% 串行化两个进程的提交与文件替换，进程强退自动释放！）
    """
    sys_dir.mkdir(parents=True, exist_ok=True)
    lock_file = (sys_dir / ".import_publish.lock").resolve()
    sqlite_lock_file = (sys_dir / ".import_lock.sqlite").resolve()
    key = str(lock_file)
    held: set[str] | None = getattr(_TL_FLOCKS, "held", None)
    if held is None:
        held = set()
        _TL_FLOCKS.held = held

    with db.import_publish_lock:
        if key in held:
            yield
            return
        fp = open(lock_file, "a+b")
        lock_conn: sqlite3.Connection | None = None
        msvcrt_locked = False
        try:
            if fcntl is not None:
                fcntl.flock(fp.fileno(), fcntl.LOCK_EX)
            elif msvcrt is not None:
                fp.seek(0)
                if lock_file.stat().st_size == 0:
                    fp.write(b"L")
                    fp.flush()
                fp.seek(0)
                msvcrt.locking(fp.fileno(), msvcrt.LK_LOCK, 1)
                msvcrt_locked = True

            lock_conn = sqlite3.connect(str(sqlite_lock_file), timeout=30.0, isolation_level=None)
            lock_conn.execute("PRAGMA busy_timeout=30000;")
            lock_conn.execute("BEGIN IMMEDIATE;")
            held.add(key)
            yield
        finally:
            held.discard(key)
            if lock_conn is not None:
                try:
                    lock_conn.execute("ROLLBACK;")
                except sqlite3.Error:
                    pass
                lock_conn.close()
            if fcntl is not None:
                try:
                    fcntl.flock(fp.fileno(), fcntl.LOCK_UN)
                except OSError:
                    pass
            elif msvcrt is not None and msvcrt_locked:
                try:
                    fp.seek(0)
                    msvcrt.locking(fp.fileno(), msvcrt.LK_UNLCK, 1)
                except OSError:
                    pass
            fp.close()


def is_empty_choice(val: Any) -> bool:
    if val is None:
        return True
    return str(val).strip().lower() in EMPTY_TOKENS


def validate_non_negative_number(val: float, field_label: str = "数值") -> float:
    """导入与聊天指令共用的有限非负数值校验器（严禁负数、inf、nan 及超界数字）。"""
    if not isinstance(val, (int, float)) or isinstance(val, bool) or not math.isfinite(float(val)):
        raise ValueError(f"{field_label}不是有效的有限数字（请勿填写无穷大或超大非法数字）")
    f = float(val)
    if f < -1e-12:
        raise ValueError(f"{field_label}不能为负数（当前填了 {val}）")
    if f > MAX_ALLOWED_NUMBER:
        raise ValueError(f"{field_label}超出允许的最大范围（上限 1,000,000,000,000）")
    return round(max(f, 0.0), 4)


def parse_optional_non_negative_float(val: Any, field_label: str = "数值") -> float | None:
    if is_empty_choice(val):
        return None
    s = str(val).strip().replace("元", "").replace("￥", "").replace("¥", "").replace(",", "")
    if is_empty_choice(s):
        return None
    try:
        num = float(s)
    except ValueError as exc:
        raise ValueError(f"{field_label}“{val}”格式不对，请填纯数字（如果没有请填“没有”或留空）") from exc
    return validate_non_negative_number(num, field_label)


def build_one_file_template(with_demo_data: bool = True) -> openpyxl.Workbook:
    wb = openpyxl.Workbook()
    header_fill = PatternFill("solid", fgColor="1F4E78")
    sub_fill = PatternFill("solid", fgColor="D9E1F2")
    tip_fill = PatternFill("solid", fgColor="FFF2CC")
    header_font = Font(name="PingFang SC", size=11, bold=True, color="FFFFFF")
    bold_font = Font(name="PingFang SC", size=11, bold=True)
    normal_font = Font(name="PingFang SC", size=11)
    thin = Side(border_style="thin", color="CCCCCC")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    ws1 = wb.active
    ws1.title = "1_公司与原料产品总表"

    ws1.merge_cells("A1:H1")
    ws1["A1"] = "📋 新手一次性初始化总表（没有的项目直接选/填“没有”或留空，不会卡住！）"
    ws1["A1"].fill = tip_fill
    ws1["A1"].font = Font(name="PingFang SC", size=12, bold=True, color="7F6000")
    ws1["A1"].alignment = Alignment(vertical="center")
    ws1.row_dimensions[1].height = 28

    ws1["A3"] = "【第一部分：公司与合同基础信息】"
    ws1["A3"].font = bold_font
    ws1["A4"] = "设置项"
    ws1["B4"] = "填写内容（直接改这一列）"
    ws1["C4"] = "填写说明（没有就填“没有”）"
    for col in ("A", "B", "C"):
        ws1[f"{col}4"].fill = header_fill
        ws1[f"{col}4"].font = header_font

    settings_rows = [
        ("公司名称", "阳光示范商贸有限公司" if with_demo_data else "", "必填，用于印在销售合同和发货单抬头"),
        ("联系人与电话", "张经理 138****0000" if with_demo_data else "没有", "选填，没有可填“没有”"),
        ("收款银行与账号", "没有", "选填，印在合同底部方便客户打款；没有就填“没有”"),
        ("电子公章文件名", "没有", "开账可留空；换章请随表上传图片。重导原表沿用现有章；停用请填“停用公章”"),
        ("寄样是否扣库存", "否", "可填“否”或“是”（默认“否”，寄小样单独记账不扣大货库存）"),
        ("合同简短条款", "默认", "填“默认”使用通用买卖条款；想自定义就直接写几句大白话"),
        ("库存定期播报周期", "每月", "默认“每月”自动播报一次低库存预警与经营简报（也可下拉选或填 每月15号 / 每15天 / 每周 / 关闭）"),
    ]
    for idx, (k, v, tip) in enumerate(settings_rows, start=5):
        ws1[f"A{idx}"] = k
        ws1[f"B{idx}"] = v
        ws1[f"C{idx}"] = tip
        for col in ("A", "B", "C"):
            ws1[f"{col}{idx}"].font = normal_font
            ws1[f"{col}{idx}"].border = border

    ws1["A12"] = "【第二部分：仓库原料与成品清单】（单位可下拉选也可手打任意单位；产品简码可不填自动生成！）"
    ws1["A12"].font = bold_font

    item_headers = [
        "类别(选:原料/成品)",
        "名称(必填)",
        "单位(可下拉选或手填)",
        "现有库存数量",
        "默认售价/单价(可填没有)",
        "批发/老客价(可填没有)",
        "低库存提醒线(可填没有)",
        "产品编号/简码(选填,不填自动编)",
    ]
    for c_idx, h in enumerate(item_headers, start=1):
        cell = ws1.cell(row=13, column=c_idx, value=h)
        cell.fill = header_fill
        cell.font = header_font
        cell.border = border

    demo_items = [
        ("原料", "基础原料A", "公斤", 200, "没有", "没有", 30, "M001"),
        ("原料", "包装纸箱B", "个", 500, 3.5, "没有", 50, "M002"),
        ("成品", "标准产品一号", "公斤", 120, 68, 58, 20, "P001"),
        ("成品", "精品礼盒二号", "套", 45, 150, "没有", "没有", "P002"),
    ] if with_demo_data else [
        ("原料", "", "公斤", 0, "没有", "没有", "没有", ""),
        ("成品", "", "件", 0, "没有", "没有", "没有", ""),
    ]

    for r_offset, row_vals in enumerate(demo_items):
        r = 14 + r_offset
        for c_idx, val in enumerate(row_vals, start=1):
            cell = ws1.cell(row=r, column=c_idx, value=val)
            cell.font = normal_font
            cell.border = border

    dv_cat = DataValidation(type="list", formula1='"原料,成品"', allow_blank=True)
    ws1.add_data_validation(dv_cat)
    dv_cat.add("A14:A200")

    # 21 种跨行业常用单位下拉提示，且显式关闭强制拦截 (showErrorMessage=False)，老板手打任何冷门单位均不阻拦！
    dv_unit = DataValidation(
        type="list",
        formula1='"件,个,套,箱,包,袋,条,双,米,码,卷,匹,张,平方,公斤,斤,克,吨,升,桶,瓶"',
        allow_blank=True,
    )
    dv_unit.showErrorMessage = False
    ws1.add_data_validation(dv_unit)
    dv_unit.add("C14:C200")

    dv_yesno = DataValidation(type="list", formula1='"否,是"', allow_blank=True)
    ws1.add_data_validation(dv_yesno)
    dv_yesno.add("B9")

    dv_sched = DataValidation(type="list", formula1='"每月,每15天,每周,关闭"', allow_blank=True)
    dv_sched.showErrorMessage = False
    ws1.add_data_validation(dv_sched)
    dv_sched.add("B11")

    for col, w in {"A": 22, "B": 28, "C": 20, "D": 16, "E": 24, "F": 24, "G": 24, "H": 28}.items():
        ws1.column_dimensions[col].width = w

    ws2 = wb.create_sheet(title="2_成本公式与老客户(没有可不填)")
    ws2.merge_cells("A1:G1")
    ws2["A1"] = "💡 这一页全部是【选填】！不需要算成本、或者暂时没有老客户名单，整页不用管，直接跳过！"
    ws2["A1"].fill = tip_fill
    ws2["A1"].font = bold_font
    ws2.row_dimensions[1].height = 26

    ws2["A3"] = "【选填1：产品成本编号计算公式】（用 [1] [2] [3] 代表右边对应的参数，以后群里发 1=新数字 就能秒改重算）"
    ws2["A3"].font = bold_font

    cost_headers = [
        "产品名称(没有填没有)",
        "计算公式(用[1][2]写算式)",
        "[1]号参数=默认值",
        "[2]号参数=默认值",
        "[3]号参数=默认值",
        "[4]号参数=默认值",
        "[5]号参数=默认值",
    ]
    for c_idx, h in enumerate(cost_headers, start=1):
        cell = ws2.cell(row=4, column=c_idx, value=h)
        cell.fill = sub_fill
        cell.font = bold_font
        cell.border = border

    cost_demo = (
        [("标准产品一号", "[1]*[2] + [3] + [4]", "主料单价=18", "每公斤耗料=1.2", "包装纸箱=3.5", "人工水电=8", "没有")]
        if with_demo_data
        else [("没有", "", "", "", "", "", "")]
    )
    for r_offset, row_vals in enumerate(cost_demo):
        r = 5 + r_offset
        for c_idx, val in enumerate(row_vals, start=1):
            cell = ws2.cell(row=r, column=c_idx, value=val)
            cell.font = normal_font
            cell.border = border

    ws2["A10"] = "【选填2：常用老客户名单】（不填也没关系，平时开单输入新客户名字会自动建档）"
    ws2["A10"].font = bold_font
    cust_headers = ["客户名称", "联系人(可填没有)", "电话(可填没有)", "收货地址(可填没有)", "价格档位(标准价/批发价)"]
    for c_idx, h in enumerate(cust_headers, start=1):
        cell = ws2.cell(row=11, column=c_idx, value=h)
        cell.fill = sub_fill
        cell.font = bold_font
        cell.border = border

    if with_demo_data:
        cust_demo = [("宏达示范客户公司", "李总", "139****1111", "示范市工业园区88号", "批发价")]
        for r_offset, row_vals in enumerate(cust_demo):
            r = 12 + r_offset
            for c_idx, val in enumerate(row_vals, start=1):
                cell = ws2.cell(row=r, column=c_idx, value=val)
                cell.font = normal_font
                cell.border = border

    ws2["A16"] = "【附：各行业成本/报价公式抄写参考（也可开账后在聊天框发“新建公式”按向导一步步点选，不用手写！）】"
    ws2["A16"].font = bold_font
    ref_examples = [
        ("① 加工耗料+损耗型", "([1]*[2])*(1+[3]/100)+[4]+[5]", "面料价=25", "单件米数=1.6", "损耗点=5", "包装辅料=3", "人工=12"),
        ("② 多原料混合配方型", "([1]*[2]+[3]*[4])/[5]+[6]", "A料单价=30", "A料重量=60", "B料单价=12", "B料重量=40", "产出总量=100"),
        ("③ 进价+税点保毛利报价", "([1]+[2])*(1+[3]/100)/(1-[4]/100)", "进货成本=40", "单件运费=3", "开票税点=6", "目标毛利率=25", "没有"),
        ("④ 全中文直写（自动编号）", "面料价*米数 + 工费", "面料价=25", "米数=1.6", "工费=12", "没有", "没有"),
    ]
    for r_offset, row_vals in enumerate(ref_examples):
        r = 17 + r_offset
        for c_idx, val in enumerate(row_vals, start=1):
            cell = ws2.cell(row=r, column=c_idx, value=val)
            cell.font = normal_font
            cell.border = border

    for col in ("A", "B", "C", "D", "E", "F", "G"):
        ws2.column_dimensions[col].width = 24

    return wb


def generate_one_file_template(target_path: Path | str, with_demo_data: bool = True) -> Path:
    out = Path(target_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    build_one_file_template(with_demo_data).save(out)
    return out


def generate_template_bytes(with_demo_data: bool = True) -> bytes:
    result = io.BytesIO()
    build_one_file_template(with_demo_data).save(result)
    return result.getvalue()


def _fmt_decimal_plain(v: float) -> str:
    """无损十进制展开 IEEE-754 有限浮点数（不截断 6 位小数、不使用科学计数法，确保原值导出与重导逐位一致）。"""
    fv = float(v)
    if not math.isfinite(fv):
        raise ValueError("参数包含非有限浮点数")
    if fv == 0.0:
        return "0"
    s = format(Decimal(str(fv)), "f")
    if "." in s:
        s = s.rstrip("0").rstrip(".")
    return s or "0"


def export_db_to_init_excel_bytes(db: LedgerDB, seal_dir: Path | None = None) -> bytes:
    """
    根据当前正式账库内已生效真账反演出一份标准《初始化总表.xlsx》字节流：
    - 严格按每个成本参数的原始编号 (idx) 定位列槽位（例如公式 [1]+[3]，第 2 号槽位自动填“没有”、第 3 号槽位精准写入第 5 列），支持 >5 个参数自动扩展表头！
    - 生成后立即通过 parse_and_validate_init_excel 重新解析并逐项与真账做全字段核对，100% 通过后才允许作为有效备份登记！
    """
    with tempfile.TemporaryDirectory(prefix="erp_export_init_") as td:
        p = Path(td) / "from_db.xlsx"
        generate_one_file_template(p, with_demo_data=False)
        wb = openpyxl.load_workbook(str(p))
        ws1 = wb.worksheets[0]
        ws2 = wb.worksheets[1]

        st = db.get_all_settings()
        seal_p = st.get("seal_image_path", "")
        seal_name = "没有"
        if seal_p and Path(seal_p).is_file():
            sp_res = Path(seal_p).resolve()
            if seal_dir is None or (seal_dir / sp_res.name).is_file():
                seal_name = sp_res.name

        terms_val = (
            "默认"
            if st.get("contract_terms", "") == DEFAULT_SETTINGS["contract_terms"]
            else (st.get("contract_terms") or "默认")
        )
        ws1["B5"] = st.get("company_name") or "我的商贸/工厂"
        ws1["B6"] = st.get("company_contact") or "没有"
        ws1["B7"] = st.get("bank_info") or "没有"
        ws1["B8"] = seal_name
        ws1["B9"] = "是" if st.get("sample_deduct_stock") == "是" else "否"
        ws1["B10"] = terms_val
        ws1["B11"] = st.get("report_schedule") or "每月"

        with db.connect() as conn:
            items = conn.execute("SELECT * FROM items ORDER BY id").fetchall()
            formulas = conn.execute("SELECT * FROM cost_formulas ORDER BY id").fetchall()
            customers = conn.execute("SELECT * FROM customers ORDER BY id").fetchall()

        ws1.delete_rows(14, 10)
        if items:
            for idx, it in enumerate(items):
                r = 14 + idx
                ws1.cell(row=r, column=1, value=it["category"])
                ws1.cell(row=r, column=2, value=it["name"])
                ws1.cell(row=r, column=3, value=it["unit"])
                ws1.cell(row=r, column=4, value=float(it["stock"]))
                ws1.cell(row=r, column=5, value="没有" if it["price"] is None else float(it["price"]))
                ws1.cell(row=r, column=6, value="没有" if it["wholesale_price"] is None else float(it["wholesale_price"]))
                ws1.cell(row=r, column=7, value="没有" if it["low_stock_alert"] is None else float(it["low_stock_alert"]))
                ws1.cell(row=r, column=8, value=it["code"])
        else:
            ws1.cell(row=14, column=1, value="原料")
            ws1.cell(row=14, column=2, value="")
            ws1.cell(row=14, column=3, value="公斤")
            ws1.cell(row=14, column=4, value=0)
            ws1.cell(row=14, column=5, value="没有")
            ws1.cell(row=14, column=6, value="没有")
            ws1.cell(row=14, column=7, value="没有")
            ws1.cell(row=14, column=8, value="")

        # 计算所有公式中最大的参数编号（支持 [1]+[3] 跳号及 >5 个编号动态扩列！）
        parsed_formula_params: list[tuple[Any, dict[int, dict[str, Any]]]] = []
        max_param_idx = 5
        for fm in formulas:
            try:
                plist = json.loads(fm["params_json"] or "[]")
            except Exception:
                plist = []
            by_idx = {int(po["idx"]): po for po in plist if "idx" in po}
            if by_idx:
                max_param_idx = max(max_param_idx, max(by_idx.keys()))
            parsed_formula_params.append((fm, by_idx))

        for extra_idx in range(6, max_param_idx + 1):
            ws2.cell(row=4, column=2 + extra_idx, value=f"[{extra_idx}]号参数=默认值")

        ws2.delete_rows(5, 20)
        cur_r = 5
        if parsed_formula_params:
            for fm, by_idx in parsed_formula_params:
                ws2.cell(row=cur_r, column=1, value=fm["product_name"])
                ws2.cell(row=cur_r, column=2, value=fm["formula_expr"])
                for slot_idx in range(1, max_param_idx + 1):
                    po = by_idx.get(slot_idx)
                    if po is not None:
                        p_name = str(po.get("name") or f"参数{slot_idx}").replace("=", "-").replace(":", "-").replace("：", "-").strip()
                        p_unit = str(po.get("unit") or "").strip()
                        val_s = f"{p_name}={_fmt_decimal_plain(float(po['value']))}{p_unit}"
                    else:
                        val_s = "没有"
                    ws2.cell(row=cur_r, column=2 + slot_idx, value=val_s)
                cur_r += 1
        else:
            ws2.cell(row=cur_r, column=1, value="没有")
            cur_r += 1

        cur_r += 2
        ws2.cell(row=cur_r, column=1, value="【选填2：常用老客户名单】")
        cur_r += 1
        for c_i, h in enumerate(["客户名称", "联系人(可填没有)", "电话(可填没有)", "收货地址(可填没有)", "价格档位(标准价/批发价)"], start=1):
            ws2.cell(row=cur_r, column=c_i, value=h)
        cur_r += 1
        for cust in customers:
            ws2.cell(row=cur_r, column=1, value=cust["name"])
            ws2.cell(row=cur_r, column=2, value=cust["contact"] or "没有")
            ws2.cell(row=cur_r, column=3, value=cust["phone"] or "没有")
            ws2.cell(row=cur_r, column=4, value=cust["address"] or "没有")
            ws2.cell(row=cur_r, column=5, value=cust["price_tier"] or "标准价")
            cur_r += 1

        buf = io.BytesIO()
        wb.save(buf)
        out_bytes = buf.getvalue()

    # 强制自检闭环：反向生成的备份必须通过系统自身导入解析校验，且与真账逐项字段 100% 吻合！
    verified_parsed = parse_and_validate_init_excel(seal_dir=seal_dir, excel_bytes=out_bytes)
    if not _parsed_matches_live_db(db, verified_parsed, seal_dir=seal_dir, allow_init_stock_history=False):
        raise RuntimeError("从正式账库反演生成的初始化总表未能与当前真账逐项对齐")
    return out_bytes


def parse_and_validate_init_excel(
    excel_path: Path | str | None = None,
    seal_dir: Path | None = None,
    excel_bytes: bytes | None = None,
    *,
    defer_seal_warning: bool = False,
) -> dict[str, Any]:
    """
    严格单次字节流解析校验器：
    当传入 excel_bytes 时直接基于内存快照解析，绝不二次按磁盘路径打开文件，彻底消除导入期间文件被二次保存造成的版本分裂！
    """
    if excel_bytes is None:
        if excel_path is None:
            raise ValueError("未提供初始化总表文件或字节数据")
        p = Path(excel_path)
        if not p.exists():
            raise FileNotFoundError(f"找不到初始化文件：{p.name}")
        raw_bytes = p.read_bytes()
    else:
        raw_bytes = excel_bytes

    xls_hint = detect_xls_binary_hint(raw_bytes)
    if xls_hint:
        raise ValueError(xls_hint)

    try:
        wb = openpyxl.load_workbook(io.BytesIO(raw_bytes), data_only=True)
    except Exception as exc:
        raise ValueError(translate_error_to_plain_chinese(exc, "读取初始化总表")) from exc

    ws1 = wb.worksheets[0]
    warnings: list[str] = []
    errors: list[str] = []
    settings_update: dict[str, str] = {}

    key_map = {
        "公司名称": "company_name",
        "联系人与电话": "company_contact",
        "收款银行与账号": "bank_info",
        "电子公章文件名": "seal_image_path",
        "寄样是否扣库存": "sample_deduct_stock",
        "合同简短条款": "contract_terms",
        "库存定期播报周期": "report_schedule",
    }
    seal_request = ""
    matched_setting_keys: set[str] = set()
    for r in range(1, 15):
        k_raw = str(ws1.cell(row=r, column=1).value or "").strip()
        if k_raw in key_map:
            matched_setting_keys.add(k_raw)
            v_raw = str(ws1.cell(row=r, column=2).value or "").strip()
            field = key_map[k_raw]
            if field == "company_name":
                settings_update[field] = "我的商贸/工厂" if is_empty_choice(v_raw) else v_raw
            elif field == "contract_terms":
                settings_update[field] = (
                    DEFAULT_SETTINGS["contract_terms"]
                    if (is_empty_choice(v_raw) or v_raw == "默认")
                    else v_raw
                )
            elif field == "sample_deduct_stock":
                settings_update[field] = "是" if v_raw in {"是", "扣", "yes", "true", "1"} else "否"
            elif field == "report_schedule":
                try:
                    settings_update[field] = normalize_broadcast_schedule(v_raw)
                except ValueError as exc:
                    errors.append(f"第 1 页“库存定期播报周期”：{exc}")
            elif field == "seal_image_path":
                seal_request = v_raw
                if is_empty_choice(v_raw) or v_raw == "停用公章":
                    settings_update[field] = ""
                else:
                    safe_name = Path(v_raw.replace("\\", "/")).name
                    if safe_name != v_raw or ".." in v_raw:
                        errors.append(f"电子公章文件名“{v_raw}”不能包含文件夹路径，请只填文件名（如 公章.png）")
                    elif seal_dir and (seal_dir / safe_name).is_file():
                        settings_update[field] = str((seal_dir / safe_name).resolve())
                    else:
                        settings_update[field] = ""
                        if not defer_seal_warning:
                            warnings.append(f"公章图片“{safe_name}”暂未上传，本次合同使用手写签章栏。")
            else:
                settings_update[field] = "" if is_empty_choice(v_raw) else v_raw

    header_row: int | None = None
    for r in range(8, 25):
        c1 = str(ws1.cell(row=r, column=1).value or "").strip()
        c2 = str(ws1.cell(row=r, column=2).value or "").strip()
        c4 = str(ws1.cell(row=r, column=4).value or "").strip()
        if ("类别" in c1) and ("名称" in c2) and ("库存" in c4):
            header_row = r
            break

    if "公司名称" not in matched_setting_keys or header_row is None:
        raise ValueError(
            "你上传的文件不是《新手一次性初始化总表.xlsx》（未识别到“公司名称”设置区与“类别/名称/现有库存”标准表头）。"
            "请勿上传销售订单表或其他报表；可先点击“下载初始化总表”填写后再上传！"
        )

    parsed_items: list[dict[str, Any]] = []
    seen_names: set[str] = set()
    seen_names_upper: dict[str, tuple[int, str]] = {}
    seen_codes: dict[str, str] = {}
    for r in range(header_row + 1, ws1.max_row + 1):
        cat_raw = str(ws1.cell(row=r, column=1).value or "").strip()
        name_raw = str(ws1.cell(row=r, column=2).value or "").strip()
        if is_empty_choice(name_raw):
            continue
        name_up = name_raw.upper()
        if name_raw in seen_names or name_up in seen_names_upper:
            prev_r, prev_nm = seen_names_upper.get(name_up, (r, name_raw))
            errors.append(f"第 1 页第 {r} 行：商品名称“{name_raw}”与第 {prev_r} 行“{prev_nm}”重复出现，请合并为一行")
            continue
        seen_names.add(name_raw)
        seen_names_upper[name_up] = (r, name_raw)

        code_raw = str(ws1.cell(row=r, column=8).value or "").strip() if ws1.max_column >= 8 else ""
        custom_code = ""
        if not is_empty_choice(code_raw) and code_raw not in {"自动", "自动生成"}:
            if any(ch.isspace() for ch in code_raw):
                errors.append(f"第 1 页第 {r} 行“{name_raw}”的产品编号“{code_raw}”不能包含空格，请用字母/数字/短横线（如 A01、P01）")
                continue
            up_code = code_raw.upper()
            if up_code in seen_codes:
                errors.append(f"第 1 页第 {r} 行：产品编号“{code_raw}”与“{seen_codes[up_code]}”重复，每个产品编号必须唯一")
                continue
            seen_codes[up_code] = name_raw
            custom_code = code_raw

        if "原" in cat_raw:
            cat = "原料"
        elif "成" in cat_raw or "产" in cat_raw or "货" in cat_raw:
            cat = "成品"
        elif is_empty_choice(cat_raw):
            cat = "成品"
            warnings.append(f"第 1 页第 {r} 行“{name_raw}”未选类别，已默认归为【成品】")
        else:
            errors.append(f"第 1 页第 {r} 行“{name_raw}”的类别“{cat_raw}”无法识别，请填“原料”或“成品”")
            continue

        unit_raw = str(ws1.cell(row=r, column=3).value or "").strip()
        unit = "件" if is_empty_choice(unit_raw) else unit_raw

        try:
            stock_val = parse_optional_non_negative_float(ws1.cell(row=r, column=4).value, f"第{r}行“{name_raw}”库存") or 0.0
            price_val = parse_optional_non_negative_float(ws1.cell(row=r, column=5).value, f"第{r}行“{name_raw}”单价")
            ws_price_val = parse_optional_non_negative_float(ws1.cell(row=r, column=6).value, f"第{r}行“{name_raw}”批发价")
            low_alert_val = parse_optional_non_negative_float(ws1.cell(row=r, column=7).value, f"第{r}行“{name_raw}”低库存线")
        except ValueError as exc:
            errors.append(f"第 1 页：{exc}")
            continue

        parsed_items.append(
            {
                "row": r,
                "code": custom_code,
                "category": cat,
                "name": name_raw,
                "unit": unit,
                "stock": stock_val,
                "price": price_val,
                "wholesale_price": ws_price_val,
                "low_stock_alert": low_alert_val,
            }
        )

    # 跨行防歧义校验：任何一件商品的【产品编号】不得等于另一件商品的【名称】（防止指令如“出库 A01”与“开单 客户 A01”指向两件货！）
    for it_chk in parsed_items:
        c_chk = str(it_chk.get("code") or "").strip()
        if c_chk:
            up_c = c_chk.upper()
            if up_c in seen_names_upper and seen_names_upper[up_c][1] != it_chk["name"]:
                other_r, other_nm = seen_names_upper[up_c]
                errors.append(
                    f"第 1 页第 {it_chk['row']} 行：商品“{it_chk['name']}”的产品编号“{c_chk}”与第 {other_r} 行另一件商品的名称“{other_nm}”重名撞车，"
                    f"请换一个编号以免日常指令混淆"
                )

    parsed_formulas: list[dict[str, Any]] = []
    parsed_customers: list[dict[str, Any]] = []

    if len(wb.worksheets) >= 2:
        ws2 = wb.worksheets[1]
        section = "cost"
        for r in range(1, ws2.max_row + 1):
            c1 = str(ws2.cell(row=r, column=1).value or "").strip()
            if c1.startswith("【附："):
                break
            if "常用老客户" in c1 or "客户名称" in c1:
                section = "customer_rows" if "客户名称" in c1 else "customer_header"
                continue
            if "产品名称" in c1 or "选填1" in c1 or "这一页全部是" in c1:
                continue

            if section == "cost":
                if is_empty_choice(c1):
                    continue
                expr_raw = str(ws2.cell(row=r, column=2).value or "").strip()
                if is_empty_choice(expr_raw):
                    errors.append(f"第 2 页第 {r} 行“{c1}”填了产品名但未填计算公式（不需要请把产品名改为“没有”）")
                    continue
                params = []
                row_has_err = False
                max_scan_param = max(8, ws2.max_column - 2)
                for p_idx in range(1, max_scan_param + 1):
                    col_i = 2 + p_idx
                    if col_i > ws2.max_column:
                        break
                    try:
                        p_obj = parse_param_cell(ws2.cell(row=r, column=col_i).value, p_idx)
                        if p_obj is not None:
                            if not math.isfinite(float(p_obj["value"])) or abs(float(p_obj["value"])) > MAX_ALLOWED_NUMBER:
                                raise ValueError(f"第 [{p_idx}] 号参数数值超出有效有限范围")
                            params.append(p_obj)
                    except ValueError as exc:
                        errors.append(f"第 2 页第 {r} 行（{c1}）：{exc}")
                        row_has_err = True
                if row_has_err:
                    continue
                try:
                    compiled_expr, compiled_params = compile_human_formula(expr_raw, params)
                    res_val = evaluate_cost_formula(compiled_expr, compiled_params)
                    if not math.isfinite(res_val):
                        raise ValueError("计算结果超出有限数值范围")
                    parsed_formulas.append(
                        {
                            "product_name": c1,
                            "formula_expr": normalize_formula_expr(compiled_expr),
                            "params": compiled_params,
                            "last_result": res_val,
                        }
                    )
                except Exception as exc:
                    errors.append(f"第 2 页第 {r} 行（{c1}）公式无法计算：{exc}")

            elif section == "customer_rows":
                if is_empty_choice(c1):
                    continue
                contact = str(ws2.cell(row=r, column=2).value or "").strip()
                phone = str(ws2.cell(row=r, column=3).value or "").strip()
                addr = str(ws2.cell(row=r, column=4).value or "").strip()
                tier_raw = str(ws2.cell(row=r, column=5).value or "").strip()
                tier = "批发价" if any(k in tier_raw for k in ("批", "代理", "老")) else "标准价"
                parsed_customers.append(
                    {
                        "name": c1,
                        "contact": "" if is_empty_choice(contact) else contact,
                        "phone": "" if is_empty_choice(phone) else phone,
                        "address": "" if is_empty_choice(addr) else addr,
                        "price_tier": tier,
                    }
                )

    if errors:
        raise ValueError("初始化总表存在以下填写错误，请修改后重新导入：\n• " + "\n• ".join(errors))

    settings_update["initialized"] = "1"
    return {
        "settings_update": settings_update,
        "seal_request": seal_request,
        "items": parsed_items,
        "formulas": parsed_formulas,
        "customers": parsed_customers,
        "warnings": warnings,
    }


def _atomic_write_bytes(dst: Path, data: bytes) -> None:
    dst.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp_s = tempfile.mkstemp(prefix=f".tmp_{dst.name}_", dir=str(dst.parent))
    os.close(fd)
    tmp_p = Path(tmp_s)
    try:
        tmp_p.write_bytes(data)
        tmp_p.replace(dst)
    except BaseException:
        tmp_p.unlink(missing_ok=True)
        raise


def _exact_float(v: Any) -> float:
    fv = float(v)
    return 0.0 if fv == 0.0 else fv


def _norm_formula_params(plist: list[dict[str, Any]]) -> tuple[tuple[int, str, float, str], ...]:
    return tuple(
        (
            int(p["idx"]),
            str(p.get("name") or "").strip(),
            _exact_float(p["value"]),
            str(p.get("unit") or "").strip(),
        )
        for p in sorted(plist, key=lambda x: int(x["idx"]))
    )


def _formula_signature(expr: str, params: list[dict[str, Any]]) -> tuple:
    return "".join(normalize_formula_expr(expr).split()), _norm_formula_params(params)


def _parsed_matches_live_db(
    db: LedgerDB,
    parsed: dict[str, Any],
    seal_dir: Path | None,
    allow_init_stock_history: bool = False,
) -> bool:
    """
    严格逐项业务字段比对器（用于核对候选备份或根目录总表是否与当前正式真账 100% 吻合）：
    - 校验全部公司设置（含公章启用状态）、全部物料（类别/单位/库存/售价/批发价/预警线）、
      全部成本公式（算式 + 【每一个编号参数的 idx、名称、数值、单位】 + 结果）、以及全部客户档案！
    """
    if db.get_setting("initialized", "0") != "1":
        return False

    st = db.get_all_settings()
    psu = parsed["settings_update"]
    for k in ("company_name", "company_contact", "bank_info", "sample_deduct_stock", "contract_terms"):
        if str(psu.get(k, "")).strip() != str(st.get(k, "")).strip():
            return False
    if "report_schedule" in psu:
        if str(psu.get("report_schedule") or "每月").strip() != str(st.get("report_schedule") or "每月").strip():
            return False

    db_seal_str = str(st.get("seal_image_path", "")).strip()
    db_has_valid_seal = bool(db_seal_str and Path(db_seal_str).is_file())
    parsed_seal_str = str(psu.get("seal_image_path", "")).strip()
    if db_has_valid_seal:
        # 注意：网页上传公章时总表单元格可能填“没有”，因此对于已有备份允许总表未写公章文件名，但绝不允许指向不同公章文件
        if parsed_seal_str and Path(parsed_seal_str).resolve() != Path(db_seal_str).resolve():
            return False
    else:
        if parsed_seal_str:
            return False

    def _norm_opt(v: Any) -> float | None:
        return None if v is None else round(float(v), 4)

    with db.connect() as conn:
        db_items = conn.execute("SELECT * FROM items").fetchall()
        db_fms = conn.execute("SELECT * FROM cost_formulas").fetchall()
        db_custs = {r["name"]: r for r in conn.execute("SELECT * FROM customers").fetchall()}
        init_stocks: dict[int, float] = {}
        if allow_init_stock_history:
            for mr in conn.execute(
                "SELECT item_id, after_stock FROM stock_movements WHERE ref_type='初始化' AND is_reversed=0 ORDER BY id ASC"
            ).fetchall():
                init_stocks[int(mr["item_id"])] = round(float(mr["after_stock"]), 4)

    if len(parsed["items"]) != len(db_items):
        return False
    db_item_by_name = {r["name"]: r for r in db_items}
    for it in parsed["items"]:
        dbr = db_item_by_name.get(it["name"])
        if dbr is None:
            return False
        if (
            it["category"],
            it["unit"],
            _norm_opt(it["price"]),
            _norm_opt(it["wholesale_price"]),
            _norm_opt(it["low_stock_alert"]),
        ) != (
            dbr["category"],
            dbr["unit"],
            _norm_opt(dbr["price"]),
            _norm_opt(dbr["wholesale_price"]),
            _norm_opt(dbr["low_stock_alert"]),
        ):
            return False
        if it.get("code") and str(it["code"]).strip().upper() != str(dbr["code"]).strip().upper():
            return False
        p_stock = round(float(it["stock"]), 4)
        cur_stock = round(float(dbr["stock"]), 4)
        if p_stock != cur_stock:
            if not allow_init_stock_history:
                return False
            hist_init = init_stocks.get(int(dbr["id"]), 0.0)
            if p_stock != hist_init:
                return False

    parsed_fm_map = {
        f["product_name"]: (
            normalize_formula_expr(f["formula_expr"]),
            _norm_formula_params(f["params"]),
            round(float(f["last_result"]), 4),
        )
        for f in parsed["formulas"]
    }
    db_fm_map: dict[str, Any] = {}
    for r in db_fms:
        try:
            raw_plist = json.loads(r["params_json"] or "[]")
        except Exception:
            return False
        db_fm_map[r["product_name"]] = (
            normalize_formula_expr(r["formula_expr"]),
            _norm_formula_params(raw_plist),
            round(float(r["last_result"] or 0.0), 4),
        )
    if parsed_fm_map != db_fm_map:
        return False

    parsed_cust_map = {
        c["name"]: (c["contact"], c["phone"], c["address"], c["price_tier"])
        for c in parsed["customers"]
    }
    db_cust_map = {
        name: (dc["contact"], dc["phone"], dc["address"], dc["price_tier"])
        for name, dc in db_custs.items()
    }
    if parsed_cust_map != db_cust_map:
        return False
    return True


def _excel_bytes_match_live_db(
    db: LedgerDB,
    excel_bytes: bytes,
    seal_dir: Path | None,
    allow_init_stock_history: bool = False,
) -> bool:
    if db.get_setting("initialized", "0") != "1":
        return False
    try:
        parsed = parse_and_validate_init_excel(seal_dir=seal_dir, excel_bytes=excel_bytes)
    except Exception:
        return False
    return _parsed_matches_live_db(
        db,
        parsed,
        seal_dir=seal_dir,
        allow_init_stock_history=allow_init_stock_history,
    )


def _save_recoverable_draft_copy(draft_bytes: bytes, data_dir: Path) -> Path:
    """在恢复程序必须用已提交版覆盖来历不明的根目录文件前，先在账本目录留存可找回的草稿副本（绝不覆盖已有不同内容的副本）。"""
    data_dir.mkdir(parents=True, exist_ok=True)
    draft_sha = hashlib.sha256(draft_bytes).hexdigest()
    idx = 1
    while True:
        name = "00_恢复前自动留存草稿.xlsx" if idx == 1 else f"00_恢复前自动留存草稿_{idx}.xlsx"
        cand = data_dir / name
        if not cand.exists():
            _atomic_write_bytes(cand, draft_bytes)
            return cand
        try:
            if hashlib.sha256(cand.read_bytes()).hexdigest() == draft_sha:
                return cand
        except OSError:
            pass
        idx += 1


def _overwrite_master_preserving_unknown_draft(
    db: LedgerDB,
    master_tpl_path: Path,
    committed_blob: bytes,
    exp_excel_sha: str,
    aborted_candidate_sha: str = "",
    pre_read_master_bytes: bytes | None = None,
) -> Path | None:
    saved_copy: Path | None = None
    if master_tpl_path.is_file():
        cur_raw = pre_read_master_bytes if pre_read_master_bytes is not None else master_tpl_path.read_bytes()
        m_sha = hashlib.sha256(cur_raw).hexdigest()
        if m_sha == exp_excel_sha:
            return None
        is_known_committed = db.is_superseded_committed_excel_sha(m_sha)
        is_known_aborted_cand = bool(aborted_candidate_sha) and (m_sha == aborted_candidate_sha)
        if (not is_known_committed) and (not is_known_aborted_cand):
            saved_copy = _save_recoverable_draft_copy(cur_raw, master_tpl_path.parent)
    _atomic_write_bytes(master_tpl_path, committed_blob)
    return saved_copy


def reconcile_committed_assets(
    db: LedgerDB,
    master_tpl_path: Path,
    seal_dir: Path,
    *,
    pre_read_master_bytes: bytes | None = None,
    skip_master_overwrite: bool = False,
) -> Path | None:
    """
    重启或异常中断后的三方同源恢复器（在跨进程串行导入发布锁保护下运行）：
    1. 首次建立库内快照（旧库升级或全新初始化）：
       - 若已开账：必须同时核对 last_good_init.xlsx 能否解析【且所有业务字段与真账一致】（淘汰落后于真账的旧厂备份！）；
       - 若无一致备份：核对根目录文件是否与真账全字段（含每个成本分项编号参数）一致；若根目录是草稿，则由真账反演并自校验生成有效备份，完好保留根目录草稿！
    2. 已有库内快照：
       - 兼容识别 V1.4~V1.6 已提交待清理旧日志，绝不误判为未提交去覆盖用户新草稿；
       - 废除 pre_master_sha256 猜测，以真实文件落盘进度判定，用户放回之前另存的未提交草稿在刷新或重启时 100% 原样保留；
       - 对任何无法判断来历且必须恢复为已提交版的文件，一律先在账本根目录留下《00_恢复前自动留存草稿.xlsx》并返回路径供回执提示。
    """
    sys_dir = seal_dir.parent
    sys_dir.mkdir(parents=True, exist_ok=True)
    seal_dir.mkdir(parents=True, exist_ok=True)
    master_tpl_path.parent.mkdir(parents=True, exist_ok=True)

    with _acquire_import_publish_lock(db, sys_dir):
        for folder in (master_tpl_path.parent, seal_dir, sys_dir):
            if folder.is_dir():
                for p in list(folder.iterdir()):
                    if p.is_file() and (p.name.startswith(".staged_") or p.name.startswith(".tmp_")):
                        p.unlink(missing_ok=True)

        last_good_path = sys_dir / "last_good_init.xlsx"
        journal_path = sys_dir / "init_txn_journal.json"
        assets = db.get_committed_assets()

        if assets is None:
            is_initialized = db.get_setting("initialized", "0") == "1"
            baseline_bytes: bytes | None = None

            # 优先级 1：仅当 last_good_init.xlsx 合法且与当前真账完全匹配时才采用（杜绝落后于真账的旧备份冒充已提交快照！）
            if last_good_path.is_file():
                try:
                    lg_raw = last_good_path.read_bytes()
                    if is_initialized:
                        if _excel_bytes_match_live_db(db, lg_raw, seal_dir, allow_init_stock_history=True):
                            baseline_bytes = lg_raw
                    else:
                        parse_and_validate_init_excel(seal_dir=seal_dir, excel_bytes=lg_raw)
                        baseline_bytes = lg_raw
                except Exception:
                    baseline_bytes = None

            # 优先级 2：核对根目录文件是否与真账全字段一致；若为草稿则由真账反演并经重新解析校验后建立备份，绝不覆盖用户草稿！
            if baseline_bytes is None:
                if is_initialized:
                    if master_tpl_path.is_file():
                        m_raw = (
                            pre_read_master_bytes
                            if pre_read_master_bytes is not None
                            else master_tpl_path.read_bytes()
                        )
                        if _excel_bytes_match_live_db(db, m_raw, seal_dir, allow_init_stock_history=False):
                            baseline_bytes = m_raw
                    if baseline_bytes is None:
                        baseline_bytes = export_db_to_init_excel_bytes(db, seal_dir=seal_dir)
                else:
                    baseline_bytes = generate_template_bytes(with_demo_data=True)

            if (not skip_master_overwrite) and (not master_tpl_path.is_file()):
                _atomic_write_bytes(master_tpl_path, baseline_bytes)

            cur_seal_str = db.get_setting("seal_image_path", "")
            has_seal = False
            seal_ext = ""
            seal_bytes = b""
            if cur_seal_str and Path(cur_seal_str).is_file():
                sp = Path(cur_seal_str).resolve()
                has_seal = True
                seal_ext = sp.suffix.lower() or ".png"
                seal_bytes = sp.read_bytes()

            with db.transaction() as conn:
                db.save_committed_assets_in_tx(
                    conn,
                    excel_bytes=baseline_bytes,
                    has_seal=has_seal,
                    seal_ext=seal_ext,
                    seal_bytes=seal_bytes,
                    is_initial_seed=(not is_initialized),
                )
            _atomic_write_bytes(last_good_path, baseline_bytes)
            journal_path.unlink(missing_ok=True)
            return None

        exp_excel_sha = assets["excel_sha256"]
        cur_ver = int(assets["bundle_version"])
        has_seal = assets["has_seal"]
        exp_seal_path = (seal_dir / f"company_seal{assets['seal_ext']}").resolve() if has_seal else None
        existing_seals = sorted(
            [p.resolve() for p in seal_dir.iterdir() if p.is_file() and not p.name.startswith(".")],
            key=lambda x: x.name,
        )

        last_good_ok = (
            last_good_path.is_file()
            and hashlib.sha256(last_good_path.read_bytes()).hexdigest() == exp_excel_sha
        )
        if has_seal and exp_seal_path is not None:
            seal_ok = (
                existing_seals == [exp_seal_path]
                and hashlib.sha256(exp_seal_path.read_bytes()).hexdigest() == assets["seal_sha256"]
                and db.get_setting("seal_image_path", "") == str(exp_seal_path)
            )
        else:
            seal_ok = (len(existing_seals) == 0) and (db.get_setting("seal_image_path", "") == "")

        jdata: dict[str, Any] = {}
        has_journal = journal_path.is_file()
        journal_corrupt = False
        has_uncommitted_journal = False
        if has_journal:
            try:
                raw_j = json.loads(journal_path.read_text(encoding="utf-8"))
                if isinstance(raw_j, dict):
                    jdata = raw_j
                else:
                    journal_corrupt = True
            except Exception:
                journal_corrupt = True
                jdata = {}
            target_j_ver = jdata.get("target_bundle_version")
            if isinstance(target_j_ver, int):
                has_uncommitted_journal = cur_ver < target_j_ver
            else:
                # 兼容 V1.4~V1.6 历史日志格式（无 target_bundle_version，标准结构为 {"txn_id": "...", "started_at": "..."}）：
                # 若日志 JSON 有效且含 txn_id，同时 last_good_init.xlsx 与公章均已对齐当前账库提交快照，
                # 说明旧版导入早已提交并完成备份/公章同步（仅剩日志待清理），绝不误判为“未提交”去覆盖用户新保存的草稿！
                is_legacy_committed_cleanup = (
                    (not journal_corrupt)
                    and isinstance(jdata.get("txn_id"), str)
                    and bool(jdata.get("txn_id").strip())
                    and last_good_ok
                    and seal_ok
                )
                has_uncommitted_journal = not is_legacy_committed_cleanup

        def _sync_seal_to_committed() -> None:
            if has_seal and exp_seal_path is not None:
                _atomic_write_bytes(exp_seal_path, assets["seal_blob"])
                for sf in existing_seals:
                    if sf != exp_seal_path:
                        sf.unlink(missing_ok=True)
                if db.get_setting("seal_image_path", "") != str(exp_seal_path):
                    db.set_settings({"seal_image_path": str(exp_seal_path)})
            else:
                for sf in existing_seals:
                    sf.unlink(missing_ok=True)
                if db.get_setting("seal_image_path", "") != "":
                    db.set_settings({"seal_image_path": ""})

        saved_copy: Path | None = None

        # 情况 A：存在【尚未提交到数据库】的中断导入日志（或无日志但公章被未提交篡改） -> 恢复已提交版前先对无法判断来历的文件留存草稿副本！
        if has_uncommitted_journal or ((not has_journal) and (not seal_ok)):
            if not skip_master_overwrite:
                aborted_cand_sha = (
                    str(jdata.get("candidate_excel_sha256") or "")
                    if (has_journal and not bool(jdata.get("editing_in_place")))
                    else ""
                )
                saved_copy = _overwrite_master_preserving_unknown_draft(
                    db,
                    master_tpl_path,
                    assets["excel_blob"],
                    exp_excel_sha,
                    aborted_candidate_sha=aborted_cand_sha,
                    pre_read_master_bytes=pre_read_master_bytes,
                )
            _atomic_write_bytes(last_good_path, assets["excel_blob"])
            _sync_seal_to_committed()
            journal_path.unlink(missing_ok=True)
            return saved_copy

        # 情况 B：数据库事务【已经提交】（含无残留日志、V1.7+ 已提交日志、或 V1.4~V1.6 已提交待清理旧日志）：
        # 因为阶段三仅在公章与根目录总表均落盘成功后才写 last_good_init.xlsx（并置 files_synced=True），
        # 故当 last_good_ok 为真且未标记 master_sync_failed 时，根目录总表在提交时必已更新完毕；
        # 无论用户在“仅日志待清理”后是现场改写新草稿，还是把之前另存的未提交草稿原样复制回来，均 100% 完好保留！
        master_sync_incomplete = (
            has_journal
            and (not bool(jdata.get("files_synced")))
            and ((not last_good_ok) or bool(jdata.get("master_sync_failed")))
            and (not bool(jdata.get("master_synced")))
        )

        if not last_good_ok:
            _atomic_write_bytes(last_good_path, assets["excel_blob"])
        if not seal_ok:
            _sync_seal_to_committed()

        if not skip_master_overwrite:
            if not master_tpl_path.is_file():
                _atomic_write_bytes(master_tpl_path, assets["excel_blob"])
            else:
                cur_m_raw = (
                    pre_read_master_bytes
                    if pre_read_master_bytes is not None
                    else master_tpl_path.read_bytes()
                )
                m_sha = hashlib.sha256(cur_m_raw).hexdigest()
                if m_sha != exp_excel_sha:
                    is_old_committed = db.is_superseded_committed_excel_sha(m_sha)
                    if is_old_committed or master_sync_incomplete:
                        saved_copy = _overwrite_master_preserving_unknown_draft(
                            db,
                            master_tpl_path,
                            assets["excel_blob"],
                            exp_excel_sha,
                            pre_read_master_bytes=cur_m_raw,
                        )

        if has_journal:
            journal_path.unlink(missing_ok=True)
        return saved_copy


def apply_parsed_init_to_db(
    db: LedgerDB,
    parsed: dict[str, Any],
    override_seal_path: str | None = None,
    commit_assets_payload: dict[str, Any] | None = None,
    wecom_msg_id: str = "",
    wecom_claim_token: str = "",
    wecom_reply_text: str = "",
    previous_sheet: dict[str, Any] | None = None,
    checked_state: dict[str, Any] | None = None,
) -> dict[str, Any]:
    """
    在目标数据库的单个 BEGIN IMMEDIATE 独占写事务中执行实时增量合并：
    - 绝不用旧快照覆盖数据库，100% 保留并发期间刚提交的任何出入库/订单/收款新流水！
    - 锁死已有库存/历史流水物料的计量单位与类别！
    """
    settings_update = dict(parsed["settings_update"])
    if override_seal_path is not None:
        settings_update["seal_image_path"] = override_seal_path

    parsed_items = parsed["items"]
    parsed_formulas = parsed["formulas"]
    parsed_customers = parsed["customers"]
    previous_items = {it["name"]: it for it in previous_sheet["items"]} if previous_sheet else {}
    previous_settings = previous_sheet["settings_update"] if previous_sheet else {}
    warnings: list[str] = list(parsed["warnings"])
    stock_diffs: list[dict[str, Any]] = []

    ts = now_str()
    mat_count = 0
    prod_count = 0
    new_item_count = 0
    updated_item_count = 0

    with db.transaction() as conn:
        unit_conflicts: list[str] = []
        code_conflicts: list[str] = []
        db_all_items = conn.execute("SELECT id, name, code, category, unit, stock FROM items").fetchall()
        sheet_explicit_code_by_name = {
            it["name"]: str(it.get("code") or "").strip()
            for it in parsed_items
        }
        reserved_upper_tokens: set[str] = {
            it["name"].upper() for it in parsed_items
        } | {
            str(it.get("code") or "").strip().upper()
            for it in parsed_items
            if str(it.get("code") or "").strip()
        }

        for item in parsed_items:
            nm = item["name"]
            nm_up = nm.upper()
            want_code = str(item.get("code") or "").strip()
            wc_up = want_code.upper()

            for er in db_all_items:
                er_name = str(er["name"])
                if er_name == nm:
                    continue
                er_eff_code = sheet_explicit_code_by_name.get(er_name) or str(er["code"])
                if er_name.upper() == nm_up:
                    code_conflicts.append(
                        f"【{nm}】与账本已有物品【{er_name}】名称大小写重复冲突，请统一写法"
                    )
                if er_eff_code.upper() == nm_up:
                    code_conflicts.append(
                        f"商品名称【{nm}】与账本已有物品【{er_name}】的编号“{er_eff_code}”重名撞车，请修改名称或编号以免指令混淆"
                    )
                if want_code:
                    if er_eff_code.upper() == wc_up:
                        code_conflicts.append(
                            f"【{nm}】填写的产品编号“{want_code}”已被现有物品【{er_name}（{er_eff_code}）】占用，请换一个编号"
                        )
                    elif er_name.upper() == wc_up:
                        code_conflicts.append(
                            f"【{nm}】填写的产品编号“{want_code}”与现有商品名称【{er_name}】重名撞车，请换一个编号以免指令混淆"
                        )

            existing = conn.execute(
                "SELECT id, category, unit, stock FROM items WHERE name = ?", (item["name"],)
            ).fetchone()
            if existing:
                has_mov = conn.execute(
                    "SELECT 1 FROM stock_movements WHERE item_id=? LIMIT 1", (existing["id"],)
                ).fetchone() is not None
                has_ord = conn.execute(
                    "SELECT 1 FROM order_lines WHERE item_id=? LIMIT 1", (existing["id"],)
                ).fetchone() is not None
                has_history = has_mov or has_ord or abs(float(existing["stock"])) > 1e-9

                if has_history and existing["unit"] != item["unit"]:
                    unit_conflicts.append(
                        f"【{item['name']}】在账本中已有库存或历史流水（原单位：{existing['unit']}），"
                        f"不能在总表直接将单位改为“{item['unit']}”（否则会导致历史流水与账面单位不一致）。"
                        f"如更换了包装规格，请另起一行新增独立商品名称（如“{item['name']}({item['unit']})”）"
                    )
                if has_history and existing["category"] != item["category"]:
                    unit_conflicts.append(
                        f"【{item['name']}】已有历史记录（原类别：{existing['category']}），不能直接改为“{item['category']}”"
                    )

        if unit_conflicts:
            raise ValueError("检测到已有流水物料的单位/类别变更冲突，已拦截保护原账本：\n• " + "\n• ".join(unit_conflicts))
        if code_conflicts:
            raise ValueError("检测到产品编号或名称重名冲突，已拦截保护原账本：\n• " + "\n• ".join(code_conflicts))

        if "report_schedule" in settings_update:
            proposed = settings_update["report_schedule"]
            row = conn.execute("SELECT value FROM company_settings WHERE key='report_schedule'").fetchone()
            current = str(row["value"]) if row else "每月"
            if proposed == previous_settings.get("report_schedule"):
                del settings_update["report_schedule"]
                if current != proposed:
                    warnings.append(f"总表播报周期未改，沿用账上的【{current}】。")
            elif checked_state and current != checked_state["report_schedule"] and current != proposed:
                raise ValueError("核验期间播报周期又有变动，请核对最新设置后重新导入。")
        db.set_settings(settings_update, conn=conn)

        for item in parsed_items:
            if item["category"] == "原料":
                mat_count += 1
            else:
                prod_count += 1

            existing = conn.execute(
                "SELECT id, code, stock, unit, price, wholesale_price, low_stock_alert FROM items WHERE name = ?", (item["name"],)
            ).fetchone()
            want_code = str(item.get("code") or "").strip()
            if existing:
                updated_item_count += 1
                cur_stock = float(existing["stock"])
                sheet_stock = float(item["stock"])
                use_code = want_code if want_code else str(existing["code"])
                reserved_upper_tokens.add(use_code.upper())
                merged = {}
                last_item = previous_items.get(item["name"])
                checked = checked_state["items"].get(item["name"]) if checked_state else None
                for field, label in (("price", "单价"), ("wholesale_price", "批发价"), ("low_stock_alert", "警戒线")):
                    proposed, live = item[field], existing[field]
                    if last_item is not None and proposed == last_item[field]:
                        merged[field] = live
                        if live != proposed:
                            warnings.append(f"【{item['name']}】总表{label}未改，沿用账上{label}：{live if live is not None else '未设置'}。")
                    elif checked is not None and checked[field] != live and live != proposed:
                        raise ValueError(f"核验期间【{item['name']}】的{label}又有变动。请核对账本的最新值，再重新导入。")
                    else:
                        merged[field] = proposed
                conn.execute(
                    """
                    UPDATE items
                    SET code=?, category=?, unit=?, price=?, wholesale_price=?, low_stock_alert=?, updated_at=?
                    WHERE id=?
                    """,
                    (
                        use_code,
                        item["category"],
                        item["unit"],
                        merged["price"],
                        merged["wholesale_price"],
                        merged["low_stock_alert"],
                        ts,
                        existing["id"],
                    ),
                )
                if abs(sheet_stock - cur_stock) > 1e-9:
                    stock_diffs.append(
                        {
                            "name": item["name"],
                            "unit": existing["unit"],
                            "current_stock": cur_stock,
                            "sheet_stock": sheet_stock,
                            "diff": round(sheet_stock - cur_stock, 4),
                        }
                    )
            else:
                new_item_count += 1
                if want_code:
                    code = want_code
                else:
                    prefix = "M" if item["category"] == "原料" else "P"
                    cnt_row = conn.execute(
                        "SELECT COUNT(*) AS c FROM items WHERE category = ?", (item["category"],)
                    ).fetchone()
                    seq = int(cnt_row["c"]) + 1
                    code = f"{prefix}{seq:03d}"
                    while (
                        code.upper() in reserved_upper_tokens
                        or conn.execute(
                            "SELECT 1 FROM items WHERE UPPER(code)=UPPER(?) OR UPPER(name)=UPPER(?)",
                            (code, code),
                        ).fetchone()
                    ):
                        seq += 1
                        code = f"{prefix}{seq:03d}"
                reserved_upper_tokens.add(code.upper())
                cur = conn.execute(
                    """
                    INSERT INTO items(code, category, name, unit, stock, price, wholesale_price, low_stock_alert, updated_at)
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
                    """,
                    (
                        code,
                        item["category"],
                        item["name"],
                        item["unit"],
                        item["stock"],
                        item["price"],
                        item["wholesale_price"],
                        item["low_stock_alert"],
                        ts,
                    ),
                )
                item_id = int(cur.lastrowid)
                if item["stock"] > 0:
                    conn.execute(
                        """
                        INSERT INTO stock_movements(item_id, item_name, category, unit, direction, qty,
                            before_stock, after_stock, unit_price, ref_type, note, created_at)
                        VALUES (?, ?, ?, ?, '入库', ?, 0, ?, ?, '初始化', '初始化总表期初库存', ?)
                        """,
                        (
                            item_id,
                            item["name"],
                            item["category"],
                            item["unit"],
                            item["stock"],
                            item["stock"],
                            item["price"],
                            ts,
                        ),
                    )

        def formula_product(ref: str) -> str:
            row = conn.execute("SELECT name FROM items WHERE name=? OR UPPER(code)=UPPER(?)", (ref, ref)).fetchone()
            return str(row["name"]) if row else ref

        prior_formulas = {}
        if previous_sheet:
            old_codes = {it["code"].upper(): it["name"] for it in previous_sheet["items"] if it["code"]}
            for old in previous_sheet["formulas"]:
                ref = old["product_name"]
                name = old_codes.get(ref.upper()) or formula_product(ref)
                prior_formulas[name] = _formula_signature(old["formula_expr"], old["params"])

        for fm in parsed_formulas:
            target_prod_name = formula_product(fm["product_name"])
            proposed = _formula_signature(fm["formula_expr"], fm["params"])
            prev_fm = conn.execute(
                "SELECT version, formula_expr, params_json FROM cost_formulas WHERE product_name=?",
                (target_prod_name,),
            ).fetchone()
            current = _formula_signature(prev_fm["formula_expr"], json.loads(prev_fm["params_json"])) if prev_fm else None
            if proposed == prior_formulas.get(target_prod_name):
                if current != proposed:
                    warnings.append(f"【{target_prod_name}】总表成本公式及参数未改，沿用账上状态。")
                continue
            if proposed == current:
                continue
            version = int(prev_fm["version"]) if prev_fm else None
            if checked_state and checked_state["formula_versions"].get(target_prod_name) != version:
                raise ValueError(f"核验期间【{target_prod_name}】成本公式或参数又有变动，请核对后重新导入。")
            next_fm_ver = db.next_formula_version(conn, int(prev_fm["version"]) if prev_fm else 0)
            conn.execute(
                """
                INSERT INTO cost_formulas(product_name, formula_expr, params_json, last_result, version, updated_at)
                VALUES (?, ?, ?, ?, ?, ?)
                ON CONFLICT(product_name) DO UPDATE SET
                    formula_expr=excluded.formula_expr,
                    params_json=excluded.params_json,
                    last_result=excluded.last_result,
                    version=excluded.version,
                    updated_at=excluded.updated_at
                """,
                (
                    target_prod_name,
                    fm["formula_expr"],
                    json.dumps(fm["params"], ensure_ascii=False),
                    fm["last_result"],
                    next_fm_ver,
                    ts,
                ),
            )

        for cust in parsed_customers:
            ex_c = conn.execute("SELECT id FROM customers WHERE name = ?", (cust["name"],)).fetchone()
            if ex_c:
                conn.execute(
                    "UPDATE customers SET contact=?, phone=?, address=?, price_tier=? WHERE id=?",
                    (cust["contact"], cust["phone"], cust["address"], cust["price_tier"], ex_c["id"]),
                )
            else:
                cnt_c = int(conn.execute("SELECT COUNT(*) AS c FROM customers").fetchone()["c"]) + 1
                while conn.execute("SELECT 1 FROM customers WHERE code=?", (f"C{cnt_c:03d}",)).fetchone():
                    cnt_c += 1
                conn.execute(
                    """
                    INSERT INTO customers(code, name, contact, phone, address, price_tier, created_at)
                    VALUES (?, ?, ?, ?, ?, ?, ?)
                    """,
                    (f"C{cnt_c:03d}", cust["name"], cust["contact"], cust["phone"], cust["address"], cust["price_tier"], ts),
                )

        committed_bundle_ver: int | None = None
        if commit_assets_payload is not None:
            committed_bundle_ver = db.save_committed_assets_in_tx(
                conn,
                excel_bytes=commit_assets_payload["excel_bytes"],
                has_seal=commit_assets_payload["has_seal"],
                seal_ext=commit_assets_payload["seal_ext"],
                seal_bytes=commit_assets_payload["seal_bytes"],
            )
        if wecom_msg_id:
            db.complete_wecom_msg_claim(
                wecom_msg_id,
                wecom_reply_text,
                claim_token=wecom_claim_token,
                conn=conn,
            )

    if stock_diffs:
        for d in stock_diffs:
            warnings.append(
                f"库存保护：【{d['name']}】当前账面库存为 {d['current_stock']}{d['unit']}，表中为 {d['sheet_stock']}{d['unit']}"
                f"（未自动覆盖已开账库存；如确需盘点改库存，请发：校准库存 {d['name']} {d['sheet_stock']}）"
            )

    return {
        "bundle_version": committed_bundle_ver,
        "company_name": settings_update.get("company_name", ""),
        "has_seal": bool(settings_update.get("seal_image_path")),
        "raw_materials_count": mat_count,
        "products_count": prod_count,
        "new_item_count": new_item_count,
        "updated_item_count": updated_item_count,
        "formulas_count": len(parsed_formulas),
        "customers_count": len(parsed_customers),
        "stock_diffs": stock_diffs,
        "warnings": warnings,
    }


def import_one_file_excel(
    db: LedgerDB,
    excel_path: Path | str,
    seal_dir: Path | None = None,
) -> dict[str, Any]:
    raw_bytes = Path(excel_path).read_bytes()
    parsed = parse_and_validate_init_excel(seal_dir=seal_dir, excel_bytes=raw_bytes)
    return apply_parsed_init_to_db(db, parsed)


def _select_import_seal(
    parsed: dict[str, Any], previous_request: str, assets: dict[str, Any] | None,
    uploaded: bytes | None, uploaded_ext: str,
) -> tuple[str, bytes, str]:
    """附件明确换章；原样重导取已提交的图片字节，不靠原文件名找章。"""
    request = parsed["seal_request"]
    if uploaded is not None:
        if request == "停用公章":
            raise ValueError("总表填写了“停用公章”，又选择了新公章图。请保留本次要做的一项。")
        return uploaded_ext, uploaded, ""
    if request == "停用公章" or (
        request in {"无", "没有"} and not is_empty_choice(previous_request)
        and previous_request != "停用公章"
    ):
        return "", b"", ""
    if assets and assets["has_seal"]:
        warning = ""
        if not is_empty_choice(request) and request != previous_request and request != f"company_seal{assets['seal_ext']}":
            warning = f"总表填写了“{request}”，本次未上传新图，已沿用现有公章。换章请随表上传图片。"
        return assets["seal_ext"], assets["seal_blob"], warning
    supplied_path = parsed["settings_update"].get("seal_image_path")
    if supplied_path and Path(supplied_path).is_file():
        sp = Path(supplied_path)
        return sp.suffix.lower() or ".png", sp.read_bytes(), ""
    if not is_empty_choice(request):
        return "", b"", f"公章图片“{request}”暂未上传，本次合同使用手写签章栏。"
    return "", b"", ""


def import_via_candidate_and_selftest(
    target_db: LedgerDB,
    candidate_excel: Path,
    master_tpl_path: Path,
    seal_dir: Path,
    pending_seal_bytes: bytes | None = None,
    pending_seal_ext: str = ".png",
    wecom_msg_id: str = "",
    wecom_claim_token: str = "",
    out_status: dict[str, Any] | None = None,
) -> tuple[dict[str, Any], dict[str, Any]]:
    """
    无损并发增量导入 + 严格单次字节快照 + 串行版本化文件发布架构 (V1.8)：
    1. 严格单次字节读取：入口仅调用一次 candidate_excel.read_bytes()，全程绝不二次打开读取根目录总表；校验、解析、入账、库内快照、根目录总表和有效备份全部复用同一份字节流！
    2. 阶段一（隔离预演）：克隆候选库试导入 + 运行 8 项沙盒体检，不阻塞期间日常出入库/开单；
    3. 阶段二+三（串行原子提交与版本核验发布）：在 _acquire_import_publish_lock 串行锁内完成 SQLite 提交、版本核对落盘与恢复日志清理；
       暂存文件全程在 try/except 块内受控创建清理，绝不残留 .staged_init_*；通过 out_status 精确回传未提交失败时根目录总表的真实恢复状态！
    """
    from .self_test import run_full_self_test

    if out_status is not None:
        out_status["master_restored"] = False
        out_status["failed_draft_saved"] = False
        out_status["failed_draft_save_error"] = ""

    sys_dir = seal_dir.parent
    sys_dir.mkdir(parents=True, exist_ok=True)
    seal_dir.mkdir(parents=True, exist_ok=True)
    master_tpl_path.parent.mkdir(parents=True, exist_ok=True)

    last_good_backup = sys_dir / "last_good_init.xlsx"
    failed_draft_backup = sys_dir / "last_failed_draft.xlsx"
    journal_path = sys_dir / "init_txn_journal.json"
    editing_master_in_place = candidate_excel.resolve() == master_tpl_path.resolve()
    pre_reconcile_saved_draft: Path | None = None

    # 严格单次读取候选文件字节（绝不二次打开 master_tpl_path / candidate_excel）！
    if not candidate_excel.exists():
        raise FileNotFoundError(f"找不到初始化文件：{candidate_excel.name}")
    candidate_bytes = candidate_excel.read_bytes()

    if editing_master_in_place:
        if target_db.get_committed_assets() is None or journal_path.exists():
            reconcile_committed_assets(
                target_db,
                master_tpl_path,
                seal_dir,
                pre_read_master_bytes=candidate_bytes,
                skip_master_overwrite=True,
            )
    else:
        pre_reconcile_saved_draft = reconcile_committed_assets(target_db, master_tpl_path, seal_dir)

    try:
        # 此入口还会结合附件和已提交公章决定最终章态，提示以该决定为准。
        parsed = parse_and_validate_init_excel(
            seal_dir=seal_dir, excel_bytes=candidate_bytes, defer_seal_warning=True,
        )

        with tempfile.TemporaryDirectory(prefix="erp_cand_import_") as tmp_dir:
            tmp_p = Path(tmp_dir)
            cand_seal_dir = tmp_p / "seals"
            cand_seal_dir.mkdir(parents=True, exist_ok=True)
            cand_db = target_db.clone_to(tmp_p / "candidate.db")
            cand_assets = cand_db.get_committed_assets()
            previous = None
            previous_seal_request = ""
            if cand_assets and cand_db.get_setting("initialized") == "1":
                previous = parsed if cand_assets["excel_blob"] == candidate_bytes else parse_and_validate_init_excel(
                    excel_bytes=cand_assets["excel_blob"]
                )
                previous_seal_request = previous["seal_request"]

            with cand_db.connect() as conn:
                checked_state = {
                    "items": {r["name"]: dict(r) for r in conn.execute(
                        "SELECT name, price, wholesale_price, low_stock_alert FROM items"
                    )},
                    "formula_versions": {r["product_name"]: r["version"] for r in conn.execute(
                        "SELECT product_name, version FROM cost_formulas"
                    )},
                    "report_schedule": cand_db.get_setting("report_schedule", "每月"),
                }
            cand_ext, cand_seal_bytes, _ = _select_import_seal(
                parsed, previous_seal_request, cand_assets, pending_seal_bytes, pending_seal_ext
            )
            cand_seal_override = ""
            if cand_ext:
                cand_sf = cand_seal_dir / f"company_seal{cand_ext}"
                cand_sf.write_bytes(cand_seal_bytes)
                cand_seal_override = str(cand_sf)
            apply_parsed_init_to_db(cand_db, parsed, override_seal_path=cand_seal_override, previous_sheet=previous)
            test_report = run_full_self_test(cand_db)
            if not test_report["all_ok"]:
                raise ValueError(f"候选账本自检未通过，已中止导入并保留原账本！\n\n{test_report['report_text']}")
    except BaseException:
        if editing_master_in_place:
            with _acquire_import_publish_lock(target_db, sys_dir):
                draft_saved_ok = False
                draft_save_err = ""
                cand_sha_err = hashlib.sha256(candidate_bytes).hexdigest()
                try:
                    _atomic_write_bytes(failed_draft_backup, candidate_bytes)
                    if (
                        failed_draft_backup.is_file()
                        and hashlib.sha256(failed_draft_backup.read_bytes()).hexdigest() == cand_sha_err
                    ):
                        draft_saved_ok = True
                        if out_status is not None:
                            out_status["failed_draft_saved"] = True
                    else:
                        draft_save_err = "草稿备份写后校验不一致"
                except Exception as save_exc:
                    draft_save_err = str(save_exc)

                if not draft_saved_ok and out_status is not None:
                    out_status["failed_draft_save_error"] = draft_save_err or "失败草稿文件正被占用或无法写入"

                # 铁律：仅在本次失败草稿【已确认成功留存】后，才将根目录总表恢复为当前生效版本！
                # 若上一次的 last_failed_draft.xlsx 正被 Excel 占用导致本次草稿未能留存，严禁覆盖根目录总表，100% 保留用户刚填好的原表！
                if draft_saved_ok:
                    try:
                        prev_assets = target_db.get_committed_assets()
                        if prev_assets is not None:
                            _atomic_write_bytes(master_tpl_path, prev_assets["excel_blob"])
                            if out_status is not None:
                                out_status["master_restored"] = True
                        elif last_good_backup.is_file():
                            _atomic_write_bytes(master_tpl_path, last_good_backup.read_bytes())
                            if out_status is not None:
                                out_status["master_restored"] = True
                    except OSError:
                        pass
        raise

    # 阶段二 + 阶段三：在同一账库串行导入发布锁内原子完成 SQLite 提交、版本核验落盘与日志清理（彻底杜绝两份并发上传交叉错配与二次读取！）
    with _acquire_import_publish_lock(target_db, sys_dir):
        prev_assets_now = target_db.get_committed_assets()
        committed_seal_ext, committed_seal_bytes, seal_warning = _select_import_seal(
            parsed, previous_seal_request, prev_assets_now, pending_seal_bytes, pending_seal_ext
        )
        committed_seal_has = bool(committed_seal_ext)
        if committed_seal_has != bool(cand_ext):
            raise ValueError("核验期间公章启用状态已有变动，请核对当前公章后重新导入。")
        final_seal_target = (seal_dir / f"company_seal{committed_seal_ext}").resolve() if committed_seal_has else None
        live_override_seal = str(final_seal_target) if final_seal_target else ""
        if seal_warning:
            parsed["warnings"].append(seal_warning)

        txn_id = secrets.token_hex(12)
        staged_tpl: Path | None = None
        staged_seal: Path | None = None

        expected_next_ver = ((int(prev_assets_now["bundle_version"]) if prev_assets_now else 0) + 1)
        cand_sha = hashlib.sha256(candidate_bytes).hexdigest()
        j_payload: dict[str, Any] = {
            "txn_id": txn_id,
            "target_bundle_version": expected_next_ver,
            "candidate_excel_sha256": cand_sha,
            "editing_in_place": bool(editing_master_in_place),
            "files_synced": False,
            "master_synced": False,
            "master_sync_failed": False,
            "started_at": now_str(),
        }

        db_committed = False
        try:
            _atomic_write_bytes(
                journal_path,
                json.dumps(j_payload, ensure_ascii=False).encode("utf-8"),
            )
            fd_tpl, staged_tpl_str = tempfile.mkstemp(
                prefix=".staged_init_", suffix=".xlsx", dir=str(master_tpl_path.parent)
            )
            os.close(fd_tpl)
            staged_tpl = Path(staged_tpl_str)
            staged_tpl.write_bytes(candidate_bytes)
            if committed_seal_has and final_seal_target is not None:
                fd_s, staged_s_str = tempfile.mkstemp(
                    prefix=".staged_seal_", suffix=committed_seal_ext, dir=str(seal_dir)
                )
                os.close(fd_s)
                staged_seal = Path(staged_s_str)
                staged_seal.write_bytes(committed_seal_bytes)

            live_summary = apply_parsed_init_to_db(
                target_db,
                parsed,
                override_seal_path=live_override_seal,
                previous_sheet=previous,
                checked_state=checked_state,
                commit_assets_payload={
                    "excel_bytes": candidate_bytes,
                    "has_seal": committed_seal_has,
                    "seal_ext": committed_seal_ext,
                    "seal_bytes": committed_seal_bytes,
                },
                wecom_msg_id=wecom_msg_id,
                wecom_claim_token=wecom_claim_token,
                wecom_reply_text=f"🎉 【候选核验通过 · 已无损合并启用新总表！】\n{test_report['report_text']}",
            )
            db_committed = True
            live_summary["has_seal"] = committed_seal_has
        except BaseException:
            for tmp_f in (staged_tpl, staged_seal):
                if tmp_f is not None:
                    try:
                        tmp_f.unlink(missing_ok=True)
                    except OSError:
                        pass
            if not db_committed:
                try:
                    journal_path.unlink(missing_ok=True)
                except OSError:
                    pass
            raise

        if pre_reconcile_saved_draft is not None:
            live_summary.setdefault("warnings", []).append(
                f"恢复前检测到一份未入账草稿，已自动为你留存副本至账本目录：《{pre_reconcile_saved_draft.name}》"
            )

        committed_ver = int(live_summary.get("bundle_version") or 1)
        live_summary["bundle_version"] = committed_ver

        # 阶段三：SQLite 已正式提交第 committed_ver 版！
        # 核心铁律：自此之后，任何文件替换、备份写入、恢复日志删除或暂存清理异常，都必须统一以 ImportCommittedFileSyncWarning 报告“已提交”！
        file_sync_err: BaseException | None = None
        seal_synced_ok = False
        master_synced_ok = False
        files_all_synced = False
        try:
            latest_assets = target_db.get_committed_assets()
            if latest_assets is not None and int(latest_assets["bundle_version"]) > committed_ver:
                if staged_tpl is not None:
                    staged_tpl.unlink(missing_ok=True)
                if staged_seal is not None:
                    staged_seal.unlink(missing_ok=True)
                use_excel_blob = latest_assets["excel_blob"]
                use_has_seal = latest_assets["has_seal"]
                use_seal_ext = latest_assets["seal_ext"]
                use_seal_blob = latest_assets["seal_blob"]
                target_ver_on_disk = int(latest_assets["bundle_version"])
            else:
                use_excel_blob = candidate_bytes
                use_has_seal = committed_seal_has
                use_seal_ext = committed_seal_ext
                use_seal_blob = committed_seal_bytes
                target_ver_on_disk = committed_ver

            try:
                if use_has_seal:
                    seal_dst = (seal_dir / f"company_seal{use_seal_ext}").resolve()
                    if staged_seal is not None and staged_seal.is_file() and target_ver_on_disk == committed_ver:
                        staged_seal.replace(seal_dst)
                    else:
                        _atomic_write_bytes(seal_dst, use_seal_blob)
                    for sf in seal_dir.iterdir():
                        if sf.is_file() and not sf.name.startswith(".") and sf.resolve() != seal_dst:
                            sf.unlink(missing_ok=True)
                else:
                    for sf in seal_dir.iterdir():
                        if sf.is_file() and not sf.name.startswith("."):
                            sf.unlink(missing_ok=True)
                seal_synced_ok = True
            except BaseException as exc:
                file_sync_err = exc

            try:
                if staged_tpl is not None and staged_tpl.is_file() and target_ver_on_disk == committed_ver:
                    staged_tpl.replace(master_tpl_path)
                else:
                    _atomic_write_bytes(master_tpl_path, use_excel_blob)
                master_synced_ok = True
            except BaseException as exc:
                j_payload["master_sync_failed"] = True
                if file_sync_err is None:
                    file_sync_err = exc

            # 仅当公章与根目录总表均已落盘成功后才写 last_good_init.xlsx，确保 last_good_ok 严格标志根目录总表已完成同步！
            if seal_synced_ok and master_synced_ok:
                try:
                    _atomic_write_bytes(last_good_backup, use_excel_blob)
                except BaseException as exc:
                    j_payload["master_synced"] = True
                    if file_sync_err is None:
                        file_sync_err = exc

            if file_sync_err is None:
                files_all_synced = True
                j_payload["files_synced"] = True
                j_payload["master_synced"] = True
            else:
                try:
                    _atomic_write_bytes(
                        journal_path,
                        json.dumps(j_payload, ensure_ascii=False).encode("utf-8"),
                    )
                except BaseException:
                    pass

            cleanup_err: BaseException | None = None
            if files_all_synced:
                try:
                    cur_after = target_db.get_committed_assets()
                    if cur_after is not None and int(cur_after["bundle_version"]) == target_ver_on_disk:
                        journal_path.unlink(missing_ok=True)
                except BaseException as exc:
                    cleanup_err = exc
                    try:
                        journal_path.write_bytes(json.dumps(j_payload, ensure_ascii=False).encode("utf-8"))
                    except BaseException:
                        pass

            for tmp_f in (staged_tpl, staged_seal):
                if tmp_f is not None:
                    try:
                        tmp_f.unlink(missing_ok=True)
                    except BaseException as exc:
                        if cleanup_err is None:
                            cleanup_err = exc

            if file_sync_err is not None:
                raise ImportCommittedFileSyncWarning(
                    committed_ver, live_summary, test_report, file_sync_err, files_all_synced=False
                )
            if cleanup_err is not None:
                raise ImportCommittedFileSyncWarning(
                    committed_ver, live_summary, test_report, cleanup_err, files_all_synced=True
                )
        except ImportCommittedFileSyncWarning:
            raise
        except BaseException as post_exc:
            raise ImportCommittedFileSyncWarning(
                committed_ver, live_summary, test_report, post_exc, files_all_synced=files_all_synced
            ) from post_exc

        return live_summary, test_report
