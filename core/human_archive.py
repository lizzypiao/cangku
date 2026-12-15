"""
“人类直接查看”的本地文件夹自动整理同步器 (V1.3)
终审加固：
增加 orders.pdf_dirty 脏标记联动：不仅对缺失或已撤销单据重刷 PDF，任何在正常发货/撤发货时曾因 PDF 阅读器占用而未更新的单据（pdf_dirty=1），
在下次同步或发送【刷新文件夹】时均会无条件重新渲染最新状态覆盖原文件，成功后将 pdf_dirty 清 0！
"""
from __future__ import annotations

import html
import json
import os
import re
import tempfile
import threading
from unicodedata import east_asian_width
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

from .contract_pdf import generate_order_pdf
from .db import LedgerDB, now_str
from .smart_assist import translate_error_to_plain_chinese


_ARCHIVE_LOCK = threading.Lock()


def canonical_order_pdf_name(order_no: str, customer_name: str, doc_type: str) -> str:
    safe_cust = re.sub(r"[\\/:*?\"<>|]", "_", customer_name)
    suffix = "样品单" if doc_type == "寄样" else "销售合同"
    return f"{order_no}_{safe_cust}_{suffix}.pdf"


def order_pdf_dir_for_type(archive_root: Path, doc_type: str) -> Path:
    return (
        archive_root / "03_寄样台账" / "寄样单PDF"
        if doc_type == "寄样"
        else archive_root / "02_销售合同与发货" / "合同PDF"
    )


def publish_order_pdf(
    db: LedgerDB,
    archive_root: Path | str,
    order_id: int,
    render_fn: Any = None,
) -> Path | None:
    """
    带订单版本号 (orders.pdf_version) 乐观校验与库级串行发布锁的单据 PDF 发布器：
    1. 锁外先将快照渲染到独立临时文件 staged_pdf（避免长耗时渲染阻塞并发，且绝不直接覆盖目标文件）；
    2. 落盘替换与清零 pdf_dirty 前，在 db.pdf_publish_lock + BEGIN IMMEDIATE 事务中严格核对 orders.pdf_version == rendered_ver：
       - 若期间该订单已被发货/撤单推进到更新版本，立即丢弃旧版临时文件，绝不用晚生成的“待发货”旧单覆盖已发布的“已发货/已撤销”新单！
    """
    root = Path(archive_root)
    use_render = render_fn or generate_order_pdf

    for _attempt in range(3):
        settings = db.get_all_settings()
        with db.connect() as conn:
            row = conn.execute("SELECT * FROM orders WHERE id=?", (order_id,)).fetchone()
            if not row:
                return None
            order = dict(row)
            lines = [
                dict(r)
                for r in conn.execute("SELECT * FROM order_lines WHERE order_id=? ORDER BY id", (order_id,)).fetchall()
            ]
        if not lines:
            return None

        rendered_ver = int(order.get("pdf_version") or 1)
        canon_name = canonical_order_pdf_name(order["order_no"], order["customer_name"], order["doc_type"])
        pdf_dir = order_pdf_dir_for_type(root, order["doc_type"])
        pdf_dir.mkdir(parents=True, exist_ok=True)
        canon_path = pdf_dir / canon_name

        fd, staged_str = tempfile.mkstemp(
            prefix=f".staged_{order['order_no']}_v{rendered_ver}_",
            suffix=".pdf",
            dir=str(pdf_dir),
        )
        os.close(fd)
        staged_pdf = Path(staged_str)
        try:
            use_render(staged_pdf, settings, order, lines)
            with db.pdf_publish_lock:
                with db.transaction() as wconn:
                    cur = wconn.execute(
                        "SELECT pdf_version, pdf_dirty, contract_pdf, customer_name, doc_type, order_no FROM orders WHERE id=?",
                        (order_id,),
                    ).fetchone()
                    if not cur:
                        staged_pdf.unlink(missing_ok=True)
                        return None
                    cur_ver = int(cur["pdf_version"] or 1)
                    if cur_ver != rendered_ver:
                        # 期间订单状态已升级到新版本：严禁旧版 PDF 覆盖目标文件或清零新版的 pdf_dirty！
                        staged_pdf.unlink(missing_ok=True)
                        cur_canon = order_pdf_dir_for_type(root, cur["doc_type"]) / canonical_order_pdf_name(
                            cur["order_no"], cur["customer_name"], cur["doc_type"]
                        )
                        if int(cur["pdf_dirty"] or 0) == 0 and cur_canon.is_file():
                            return cur_canon
                        continue

                    old_recorded = str(cur["contract_pdf"] or "")
                    staged_pdf.replace(canon_path)
                    if old_recorded and old_recorded != canon_name and (pdf_dir / old_recorded).is_file():
                        (pdf_dir / old_recorded).unlink(missing_ok=True)
                    wconn.execute(
                        "UPDATE orders SET contract_pdf=?, pdf_dirty=0 WHERE id=? AND pdf_version=?",
                        (canon_name, order_id, rendered_ver),
                    )
                    return canon_path
        except BaseException:
            staged_pdf.unlink(missing_ok=True)
            raise
    return None


def _write_styled_xlsx(path: Path, title: str, headers: list[str], rows: list[list[Any]]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = title[:31]

    hfill = PatternFill("solid", fgColor="1F4E78")
    hfont = Font(name="PingFang SC", size=11, bold=True, color="FFFFFF")
    nfont = Font(name="PingFang SC", size=11)
    thin = Side(border_style="thin", color="D9D9D9")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for c_idx, h in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=c_idx, value=h)
        cell.fill = hfill
        cell.font = hfont
        cell.alignment = Alignment(vertical="center")
        cell.border = border
    ws.row_dimensions[1].height = 24

    for r_idx, row in enumerate(rows, start=2):
        for c_idx, val in enumerate(row, start=1):
            cell = ws.cell(row=r_idx, column=c_idx, value=val)
            cell.font = nfont
            cell.border = border

    for col in ws.columns:
        col_letter = col[0].column_letter
        max_width = max(
            sum(2 if east_asian_width(ch) in ("W", "F") else 1 for ch in str(c.value or ""))
            for c in col
        )
        ws.column_dimensions[col_letter].width = min(max(max_width + 3, 10), 42)

    # 宽表横向打印；行数不限，让长台账自然向下分页，每页带上列名。
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    total_width = sum(col.width for col in ws.column_dimensions.values())
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE if total_width > 95 else ws.ORIENTATION_PORTRAIT
    ws.page_margins.left = ws.page_margins.right = 0.3
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.print_title_rows = "1:1"

    fd, tmp_str = tempfile.mkstemp(prefix=f".tmp_{path.stem}_", suffix=".xlsx", dir=str(path.parent))
    os.close(fd)
    tmp_path = Path(tmp_str)
    try:
        wb.save(str(tmp_path))
        tmp_path.replace(path)
    except Exception:
        tmp_path.unlink(missing_ok=True)
        raise


def sync_human_folders(db: LedgerDB, archive_root: Path | str) -> dict[str, Any]:
    with _ARCHIVE_LOCK:
        return _sync_human_folders_unlocked(db, archive_root)


def sync_human_folders_safe(db: LedgerDB, archive_root: Path | str) -> tuple[bool, str]:
    try:
        sync_human_folders(db, archive_root)
        if db.get_setting("archive_dirty", "0") != "0":
            db.set_settings({"archive_dirty": "0"})
        return True, ""
    except Exception as exc:
        try:
            db.set_settings({"archive_dirty": "1"})
        except Exception:
            pass
        return (
            False,
            f"（⚠️ 账目已安全记好没丢，但刷新本地文件夹时遇到占用：{translate_error_to_plain_chinese(exc)}）",
        )


def _sync_human_folders_unlocked(db: LedgerDB, archive_root: Path | str) -> dict[str, Any]:
    root = Path(archive_root)
    root.mkdir(parents=True, exist_ok=True)

    d_stock = root / "01_仓库出入库"
    d_sales = root / "02_销售合同与发货"
    d_sample = root / "03_寄样台账"
    d_cust = root / "04_客户与成本价格档案"
    d_fin = root / "05_财务收款与发票"
    for d in (d_stock, d_sales / "合同PDF", d_sample / "寄样单PDF", d_cust, d_fin):
        d.mkdir(parents=True, exist_ok=True)

    settings = db.get_all_settings()
    with db.connect() as conn:
        raw_items = conn.execute("SELECT * FROM items WHERE category='原料' ORDER BY code").fetchall()
        prod_items = conn.execute("SELECT * FROM items WHERE category='成品' ORDER BY code").fetchall()
        movements = conn.execute("SELECT * FROM stock_movements ORDER BY id DESC").fetchall()
        all_orders = conn.execute("SELECT * FROM orders ORDER BY id DESC").fetchall()
        customers = conn.execute("SELECT * FROM customers ORDER BY id").fetchall()
        formulas = conn.execute("SELECT * FROM cost_formulas ORDER BY product_name").fetchall()
        fin_records = conn.execute("SELECT * FROM finance_records ORDER BY id DESC").fetchall()

    # 精确补刷所有 pdf_dirty=1、文件缺失或文件名未对齐的单据 PDF（均经过 publish_order_pdf 版本核验，绝不回写旧快照！）
    for ord_row in all_orders:
        o_dict = dict(ord_row)
        canon_name = canonical_order_pdf_name(o_dict["order_no"], o_dict["customer_name"], o_dict["doc_type"])
        pdf_dir = (d_sample / "寄样单PDF") if o_dict["doc_type"] == "寄样" else (d_sales / "合同PDF")
        canon_path = pdf_dir / canon_name
        old_recorded = o_dict.get("contract_pdf") or ""
        is_dirty = int(o_dict.get("pdf_dirty") or 0) != 0
        need_rebuild = (
            is_dirty
            or (not canon_path.is_file())
            or (old_recorded != canon_name)
        )
        if need_rebuild:
            publish_order_pdf(db, root, int(o_dict["id"]), render_fn=generate_order_pdf)

    with db.connect() as conn:
        sales_orders = [r for r in conn.execute("SELECT * FROM orders WHERE doc_type='销售' ORDER BY id DESC").fetchall()]
        sample_orders = [r for r in conn.execute("SELECT * FROM orders WHERE doc_type='寄样' ORDER BY id DESC").fetchall()]

    def _fmt_price(v: Any) -> str | float:
        return "未定价" if v is None else float(v)

    _write_styled_xlsx(
        d_stock / "原料实时库存表.xlsx",
        "原料库存",
        ["编号", "原料名称", "单位", "当前库存", "参考单价", "低库存提醒线", "状态", "更新时间"],
        [
            [
                r["code"], r["name"], r["unit"], r["stock"], _fmt_price(r["price"]),
                "无" if r["low_stock_alert"] is None else r["low_stock_alert"],
                "⚠️库存偏低" if (r["low_stock_alert"] is not None and float(r["stock"]) <= float(r["low_stock_alert"])) else "正常",
                r["updated_at"],
            ]
            for r in raw_items
        ],
    )

    _write_styled_xlsx(
        d_stock / "成品实时库存表.xlsx",
        "成品库存",
        ["编号", "成品名称", "单位", "当前库存", "标准售价", "批发/老客价", "低库存提醒线", "状态", "更新时间"],
        [
            [
                r["code"], r["name"], r["unit"], r["stock"], _fmt_price(r["price"]), _fmt_price(r["wholesale_price"]),
                "无" if r["low_stock_alert"] is None else r["low_stock_alert"],
                "⚠️库存偏低" if (r["low_stock_alert"] is not None and float(r["stock"]) <= float(r["low_stock_alert"])) else "正常",
                r["updated_at"],
            ]
            for r in prod_items
        ],
    )

    _write_styled_xlsx(
        d_stock / "出入库流水明细.xlsx",
        "出入库流水",
        ["流水号", "时间", "操作人", "类别", "名称", "动作", "变动数量", "单位", "变动前库存", "变动后库存", "关联来源", "单号", "备注"],
        [
            [
                m["id"], m["created_at"], m["operator_id"], m["category"], m["item_name"],
                f"{m['direction']}(已撤销)" if m["is_reversed"] else m["direction"],
                m["qty"], m["unit"], m["before_stock"], m["after_stock"], m["ref_type"], m["ref_no"], m["note"],
            ]
            for m in movements
        ],
    )

    _write_styled_xlsx(
        d_sales / "销售订单总表.xlsx",
        "销售订单",
        ["订单号", "开单时间", "客户名称", "总数量", "合同总金额(元)", "已收金额(元)", "收款状态", "发票状态", "发票号", "发货状态", "物流单号", "合同PDF文件"],
        [
            [
                o["order_no"], o["created_at"], o["customer_name"], o["total_qty"], o["total_amount"],
                o["paid_amount"], o["payment_status"], o["invoice_status"], o["invoice_no"],
                o["ship_status"], o["tracking_no"], o["contract_pdf"],
            ]
            for o in sales_orders
        ],
    )

    _write_styled_xlsx(
        d_sample / "寄样记录总表.xlsx",
        "寄样台账",
        ["寄样单号", "时间", "客户/收件人", "电话", "收件地址", "样品总数量", "寄出状态", "快递单号", "样品单PDF"],
        [
            [
                o["order_no"], o["created_at"], o["customer_name"], o["phone"], o["address"],
                o["total_qty"], o["ship_status"], o["tracking_no"], o["contract_pdf"],
            ]
            for o in sample_orders
        ],
    )

    _write_styled_xlsx(
        d_cust / "客户名录.xlsx",
        "客户档案",
        ["客户编号", "客户名称", "联系人", "电话", "收货地址", "价格档位", "建档时间"],
        [
            [c["code"], c["name"], c["contact"], c["phone"], c["address"], c["price_tier"], c["created_at"]]
            for c in customers
        ],
    )

    formula_rows = []
    for f in formulas:
        params = json.loads(f["params_json"] or "[]")
        p_desc = " | ".join(f"[{p['idx']}]{p['name']}={p['value']}{p.get('unit','')}" for p in params)
        formula_rows.append([f["product_name"], f["formula_expr"], p_desc, f["last_result"], f["updated_at"]])

    _write_styled_xlsx(
        d_cust / "成本计算公式存档.xlsx",
        "成本公式",
        ["产品名称", "计算公式", "编号参数默认值", "最近核算成本(元)", "更新时间"],
        formula_rows,
    )

    unsettled_rows = []
    for o in sales_orders:
        if o["ship_status"] == "已撤销":
            continue
        unpaid = round(max(float(o["total_amount"]) - float(o["paid_amount"]), 0.0), 2)
        if unpaid > 0.009 or o["invoice_status"] == "未开票":
            unsettled_rows.append(
                [
                    o["order_no"], o["created_at"], o["customer_name"], o["ship_status"],
                    o["total_amount"], o["paid_amount"], unpaid, o["payment_status"], o["invoice_status"], o["invoice_no"],
                ]
            )

    _write_styled_xlsx(
        d_fin / "未收款与待开票清单.xlsx",
        "未收与待开票",
        ["订单号", "开单日期", "客户名称", "发货状态", "订单总额", "已收金额", "尚欠金额", "收款状态", "开票状态", "发票号"],
        unsettled_rows,
    )

    _write_styled_xlsx(
        d_fin / "收款与开票流水.xlsx",
        "财务流水",
        ["流水号", "时间", "操作人", "订单号", "客户名称", "类型", "金额(元)", "发票号", "状态", "备注"],
        [
            [
                fr["id"], fr["created_at"], fr["operator_id"], fr["order_no"], fr["customer_name"],
                fr["record_type"], fr["amount"], fr["invoice_no"],
                "已撤销" if fr["is_reversed"] else "有效", fr["note"],
            ]
            for fr in fin_records
        ],
    )

    active_sales = [o for o in sales_orders if o["ship_status"] != "已撤销"]
    tot_sales_amt = sum(float(o["total_amount"]) for o in active_sales)
    tot_unpaid_amt = sum(max(float(o["total_amount"]) - float(o["paid_amount"]), 0.0) for o in active_sales)
    pending_inv_cnt = sum(1 for o in active_sales if o["invoice_status"] == "未开票")
    active_sample_cnt = sum(1 for o in sample_orders if o["ship_status"] != "已撤销")

    comp = html.escape(settings.get("company_name") or "我的公司")
    snap_time = now_str()

    def _badge(val: str) -> str:
        esc = html.escape(val)
        if val in ("已发货", "已寄出", "已收清", "已开票"):
            cls = "badge ok"
        elif val == "已撤销":
            cls = "badge void"
        elif val in ("待发货", "未收款", "部分收款"):
            cls = "badge warn"
        else:
            cls = "badge neutral"
        return f"<span class='{cls}'>{esc}</span>"

    def _fmt_price_td(val: Any) -> str:
        if val is None:
            return "<span class='muted'>未定价</span>"
        return f"¥{float(val):,.2f}"

    raw_tr = "".join(
        f"<tr><td class='mono'>{html.escape(r['code'])}</td><td class='strong'>{html.escape(r['name'])}</td>"
        f"<td class='num-cell'><b>{r['stock']}</b> <span class='unit'>{html.escape(r['unit'])}</span></td>"
        f"<td class='num-cell'>{_fmt_price_td(r['price'])}</td></tr>"
        for r in raw_items
    ) or "<tr><td colspan='4' class='muted'>暂无原料记录</td></tr>"

    prod_tr = "".join(
        f"<tr><td class='mono'>{html.escape(r['code'])}</td><td class='strong'>{html.escape(r['name'])}</td>"
        f"<td class='num-cell'><b>{r['stock']}</b> <span class='unit'>{html.escape(r['unit'])}</span></td>"
        f"<td class='num-cell'>{_fmt_price_td(r['price'])}</td></tr>"
        for r in prod_items
    ) or "<tr><td colspan='4' class='muted'>暂无成品记录</td></tr>"

    order_tr = "".join(
        f"<tr><td class='mono strong'>{html.escape(o['order_no'])}</td>"
        f"<td class='mono muted'>{html.escape(o['created_at'][:16])}</td>"
        f"<td class='strong'>{html.escape(o['customer_name'])}</td>"
        f"<td class='num-cell strong'>¥{float(o['total_amount']):,.2f}</td>"
        f"<td>{_badge(o['ship_status'])}</td>"
        f"<td>{_badge(o['payment_status'])}</td>"
        f"<td>{_badge(o['invoice_status'])}</td></tr>"
        for o in sales_orders[:30]
    ) or "<tr><td colspan='7' class='muted'>暂无销售订单</td></tr>"

    html_content = f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>{comp} · 账本总目录（离线人类查阅版）</title>
<style>
  * {{ box-sizing: border-box; }}
  body {{
    font-family: -apple-system, BlinkMacSystemFont, "SF Pro Text", "PingFang SC", "Helvetica Neue", "Microsoft YaHei", sans-serif;
    background: #f6f7f9;
    color: #0f172a;
    margin: 0;
    padding: 28px 24px 40px;
    -webkit-font-smoothing: antialiased;
    font-variant-numeric: tabular-nums;
  }}
  .wrap {{ max-width: 1080px; margin: 0 auto; }}
  .hero {{
    background: #ffffff;
    border: 1px solid rgba(15, 23, 42, 0.08);
    padding: 22px 26px;
    border-radius: 16px;
    display: flex;
    justify-content: space-between;
    align-items: center;
    box-shadow: 0 8px 28px rgba(15, 23, 42, 0.05);
    gap: 16px;
  }}
  .hero-left {{ display: flex; align-items: center; gap: 14px; }}
  .hero-mark {{
    width: 42px;
    height: 42px;
    border-radius: 12px;
    background: linear-gradient(145deg, #0f172a 0%, #1e3a8a 100%);
    display: flex;
    align-items: center;
    justify-content: center;
    flex-shrink: 0;
    box-shadow: 0 6px 16px rgba(15, 23, 42, 0.16);
  }}
  .hero h1 {{ margin: 0; font-size: 20px; font-weight: 800; letter-spacing: -0.02em; color: #0f172a; }}
  .hero-sub {{ font-size: 12.5px; color: #64748b; margin-top: 4px; }}
  .hero-time {{
    text-align: right;
    background: #f8fafc;
    border: 1px solid rgba(15, 23, 42, 0.07);
    padding: 8px 14px;
    border-radius: 10px;
    font-size: 11.5px;
    color: #64748b;
  }}
  .hero-time b {{
    display: block;
    margin-top: 2px;
    font-size: 13px;
    color: #0f172a;
    font-family: "SF Mono", Menlo, monospace;
  }}
  .cards {{ display: grid; grid-template-columns: repeat(4, 1fr); gap: 14px; margin: 18px 0; }}
  .card {{
    background: #ffffff;
    padding: 18px 20px;
    border-radius: 14px;
    border: 1px solid rgba(15, 23, 42, 0.08);
    box-shadow: 0 4px 16px rgba(15, 23, 42, 0.03);
    position: relative;
    overflow: hidden;
  }}
  .card::before {{
    content: "";
    position: absolute;
    left: 0;
    right: 0;
    top: 0;
    height: 3px;
    background: var(--bar, #2563eb);
    opacity: 0.85;
  }}
  .card .lbl {{ font-size: 12.5px; font-weight: 600; color: #64748b; }}
  .card .num {{ font-size: 24px; font-weight: 800; color: #0f172a; margin-top: 8px; letter-spacing: -0.02em; }}
  .folders {{
    background: #ffffff;
    padding: 18px 22px;
    border-radius: 14px;
    margin-bottom: 18px;
    border: 1px solid rgba(15, 23, 42, 0.08);
    box-shadow: 0 4px 16px rgba(15, 23, 42, 0.03);
  }}
  .folder-grid {{
    display: grid;
    grid-template-columns: repeat(5, 1fr);
    gap: 10px;
    margin-top: 12px;
  }}
  .f-item {{
    background: #f8fafc;
    border: 1px solid rgba(15, 23, 42, 0.07);
    border-radius: 10px;
    padding: 12px;
  }}
  .f-name {{ font-size: 12.5px; font-weight: 700; color: #0f172a; margin-top: 6px; }}
  .f-desc {{ font-size: 11.5px; color: #64748b; margin-top: 4px; line-height: 1.45; }}
  .grid2 {{ display: grid; grid-template-columns: 1fr 1fr; gap: 16px; margin-bottom: 18px; }}
  .panel {{
    background: #ffffff;
    padding: 18px 20px;
    border-radius: 14px;
    border: 1px solid rgba(15, 23, 42, 0.08);
    box-shadow: 0 4px 16px rgba(15, 23, 42, 0.03);
  }}
  h2 {{
    font-size: 14.5px;
    font-weight: 700;
    margin: 0 0 12px 0;
    color: #0f172a;
    display: flex;
    align-items: center;
    gap: 8px;
    letter-spacing: -0.01em;
  }}
  .h-dot {{ width: 8px; height: 8px; border-radius: 50%; background: #2563eb; display: inline-block; }}
  table {{ width: 100%; border-collapse: collapse; font-size: 13px; }}
  th {{
    text-align: left;
    padding: 9px 10px;
    font-size: 11.5px;
    font-weight: 700;
    color: #64748b;
    background: #f8fafc;
    border-bottom: 1px solid rgba(15, 23, 42, 0.08);
  }}
  td {{
    text-align: left;
    padding: 10px 10px;
    border-bottom: 1px solid rgba(15, 23, 42, 0.06);
    color: #334155;
  }}
  tr:last-child td {{ border-bottom: none; }}
  .mono {{ font-family: "SF Mono", Menlo, monospace; font-size: 12px; }}
  .strong {{ font-weight: 600; color: #0f172a; }}
  .muted {{ color: #94a3b8; }}
  .unit {{ color: #64748b; font-size: 12px; }}
  .badge {{
    display: inline-flex;
    align-items: center;
    padding: 2px 9px;
    border-radius: 999px;
    font-size: 11.5px;
    font-weight: 600;
  }}
  .badge.ok {{ background: #ecfdf5; color: #059669; }}
  .badge.warn {{ background: #fffbeb; color: #d97706; }}
  .badge.void {{ background: #fef2f2; color: #dc2626; }}
  .badge.neutral {{ background: #f1f5f9; color: #475569; }}
</style>
</head>
<body>
<div class="wrap">
  <div class="hero">
    <div class="hero-left">
      <div class="hero-mark">
        <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="#ffffff" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">
          <path d="M21 8a2 2 0 0 0-1-1.73l-7-4a2 2 0 0 0-2 0l-7 4A2 2 0 0 0 3 8v8a2 2 0 0 0 1 1.73l7 4a2 2 0 0 0 2 0l7-4A2 2 0 0 0 21 16Z"/>
          <path d="m3.3 7 8.7 5 8.7-5"/><path d="M12 22V12"/>
        </svg>
      </div>
      <div>
        <h1>{comp} · 本地账本总览</h1>
        <div class="hero-sub">所有业务记录已实时同步为同目录 Excel 与 PDF 文件 · 离线断网或脱离软件均可直接查阅</div>
      </div>
    </div>
    <div class="hero-time">最后同步时间<b>{snap_time}</b></div>
  </div>
  <div class="cards">
    <div class="card" style="--bar:#0f172a;"><div class="lbl">原料 / 成品品种</div><div class="num">{len(raw_items)} 种 / {len(prod_items)} 种</div></div>
    <div class="card" style="--bar:#2563eb;"><div class="lbl">有效销售总额</div><div class="num">¥ {tot_sales_amt:,.2f}</div></div>
    <div class="card" style="--bar:#e11d48;"><div class="lbl">待收货款总额</div><div class="num" style="color:#be123c;">¥ {tot_unpaid_amt:,.2f}</div></div>
    <div class="card" style="--bar:#059669;"><div class="lbl">待开发票订单 / 累计有效寄样单</div><div class="num">{pending_inv_cnt} 单 / {active_sample_cnt} 单</div></div>
  </div>
  <div class="folders">
    <h2><span class="h-dot"></span>自动同步的 5 大本地文件夹</h2>
    <div class="folder-grid">
      <div class="f-item"><svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="#2563eb" stroke-width="2"><path d="M20 20a2 2 0 0 0 2-2V8a2 2 0 0 0-2-2h-7.9a2 2 0 0 1-1.69-.9L9.6 3.9A2 2 0 0 0 7.93 3H4a2 2 0 0 0-2 2v13a2 2 0 0 0 2 2Z"/></svg><div class="f-name">01_仓库出入库</div><div class="f-desc">原料/成品库存表与出入库流水</div></div>
      <div class="f-item"><svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="#2563eb" stroke-width="2"><path d="M20 20a2 2 0 0 0 2-2V8a2 2 0 0 0-2-2h-7.9a2 2 0 0 1-1.69-.9L9.6 3.9A2 2 0 0 0 7.93 3H4a2 2 0 0 0-2 2v13a2 2 0 0 0 2 2Z"/></svg><div class="f-name">02_销售合同与发货</div><div class="f-desc">订单总表与带章销售合同 PDF</div></div>
      <div class="f-item"><svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="#2563eb" stroke-width="2"><path d="M20 20a2 2 0 0 0 2-2V8a2 2 0 0 0-2-2h-7.9a2 2 0 0 1-1.69-.9L9.6 3.9A2 2 0 0 0 7.93 3H4a2 2 0 0 0-2 2v13a2 2 0 0 0 2 2Z"/></svg><div class="f-name">03_寄样台账</div><div class="f-desc">独立寄样记录，不混入销售额</div></div>
      <div class="f-item"><svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="#2563eb" stroke-width="2"><path d="M20 20a2 2 0 0 0 2-2V8a2 2 0 0 0-2-2h-7.9a2 2 0 0 1-1.69-.9L9.6 3.9A2 2 0 0 0 7.93 3H4a2 2 0 0 0-2 2v13a2 2 0 0 0 2 2Z"/></svg><div class="f-name">04_客户与成本档案</div><div class="f-desc">客户名录与编号成本公式存档</div></div>
      <div class="f-item"><svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="#2563eb" stroke-width="2"><path d="M20 20a2 2 0 0 0 2-2V8a2 2 0 0 0-2-2h-7.9a2 2 0 0 1-1.69-.9L9.6 3.9A2 2 0 0 0 7.93 3H4a2 2 0 0 0-2 2v13a2 2 0 0 0 2 2Z"/></svg><div class="f-name">05_财务收款与发票</div><div class="f-desc">未收款待开票清单与财务流水</div></div>
    </div>
  </div>
  <div class="grid2">
    <div class="panel"><h2><span class="h-dot" style="background:#0f172a;"></span>原料实时库存</h2><table><tr><th>编号</th><th>名称</th><th>当前库存</th><th>参考价</th></tr>{raw_tr}</table></div>
    <div class="panel"><h2><span class="h-dot" style="background:#059669;"></span>成品实时库存</h2><table><tr><th>编号</th><th>名称</th><th>当前库存</th><th>标准售价</th></tr>{prod_tr}</table></div>
  </div>
  <div class="panel">
    <h2><span class="h-dot" style="background:#7c3aed;"></span>最近销售订单（前 30 笔）</h2>
    <table><tr><th>单号</th><th>时间</th><th>客户</th><th>金额</th><th>发货状态</th><th>收款状态</th><th>开票状态</th></tr>{order_tr}</table>
  </div>
</div>
</body>
</html>"""

    fd, tmp_html = tempfile.mkstemp(prefix=".tmp_index_", suffix=".html", dir=str(root))
    os.close(fd)
    tmp_html_p = Path(tmp_html)
    try:
        tmp_html_p.write_text(html_content, encoding="utf-8")
        tmp_html_p.replace(root / "00_双击查看总目录.html")
    except Exception:
        tmp_html_p.unlink(missing_ok=True)
        raise

    return {
        "root": str(root),
        "html_index": str(root / "00_双击查看总目录.html"),
        "raw_count": len(raw_items),
        "prod_count": len(prod_items),
        "sales_count": len(sales_orders),
        "sample_count": len(sample_orders),
    }
