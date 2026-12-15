"""
零 AI · 纯指令业务交互引擎（V1.3 终审封版）
终审修复：
1. 通道级本机管理员鉴权 (is_local_admin: bool)：彻底废除按用户名字符串判断管理员！仅已验证的 8790 本机管理入口为 True，
   8791 企微入口无论 FromUserName 叫 "boss" 还是 "local_boss" 一律为 False，严禁跨人撤销或查看他人单据推送文件名！
2. 算成本会话草稿版本核对 + 保存前强制按当前公式重算：进入算成本时记录 base_version，若保存前他人已改公式（version 已变），
   立即拦截旧草稿保存，杜绝把旧参数与错误旧成本写进新公式！
3. 单据 pdf_dirty 事务标记 + 同事务持久化企微推送任务队列：发货/撤单时若旧 PDF 被占用，保持 pdf_dirty=1 供“刷新文件夹”可靠重刷；
   企微推送任务在同一写账事务内持久化入队，进程中断重启后也能自动续推。
4. 数值边界严格有限检查：算成本改数、收款金额、出入库数量全部校验 math.isfinite 与合理上限，拒绝 inf/nan。
"""
from __future__ import annotations

import json
import math
import re
import shutil
import sqlite3
import threading
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

from .contract_pdf import generate_order_pdf
from .cost_calc import (
    FORMULA_WIZARD_TEMPLATES,
    compile_human_formula,
    describe_readable_formula,
    evaluate_cost_formula,
    format_cost_card,
    normalize_formula_expr,
    parse_number_updates,
    parse_param_cell,
    validate_unique_param_names,
)
from .db import BusinessAbortError, LedgerDB, StaleWeComClaimError, now_str
from .human_archive import canonical_order_pdf_name, order_pdf_dir_for_type, publish_order_pdf, sync_human_folders_safe
from .init_excel import MAX_ALLOWED_NUMBER, validate_non_negative_number
from .smart_assist import (
    AmbiguousItemTokenError,
    build_periodic_digest_text,
    normalize_broadcast_schedule,
    parse_smart_order_command,
    resolve_item_from_rows,
    translate_error_to_plain_chinese,
)


@dataclass
class EngineReply:
    text: str
    files: list[Path] = field(default_factory=list)
    mode_after: str = "idle"
    push_queued: bool = False
    ledger_reimported: bool = False


HELP_MENU_TEXT = """📖 【手机/电脑快捷指令菜单】（所有产品均可直接输【产品编号】代替全名！）

🔥 【最常用 6 句（不会背就只发前两个字，系统一步步教你填）】
• 编号                👉 查所有产品【编号 ↔ 名称 ↔ 库存 ↔ 价格】
• 库存 / 低库存 / 流水 👉 查库存、查缺货预警、查最近出入库流水
• 入库 P001 50        👉 原料或成品入库（输编号或名称都行）
• 开单 老王 P001 10   👉 开销售合同（可直接粘贴微信乱格式姓名+电话+地址+P001 10）
• 算成本 / 新建公式    👉 向导式教系统怎么算价，改数发 1=28，存默认发 保存
• 撤销 / 结束          👉 记错账发“撤销”冲回；输错卡住发“结束”立刻重来！

📂 【想看某类详细例子，直接发下面这几个词】
👉 仓库指令  |  开单指令  |  财务指令  |  成本指令  |  全部指令"""

HELP_FULL_TEXT = """📖 【全部指令完整说明书】（纯指令零AI · 产品均支持输编号如 P001/M001）

🛑 【防手忙脚乱 · 万能重置与诊断】
• 结束                👉 输错了或卡在上一条里？发“结束”立刻清空重来
• 指令                👉 查看精简分类导航菜单
• 编号 [关键词]       👉 查全部或指定关键词的产品编号速查表（例：编号 礼盒）
• 撤销 [或 撤销 #编号] 👉 安全冲回本人上一笔操作
• 故障检查            👉 用大白话检查文件夹读写、磁盘空间、待补刷文件与企微状态
• 系统测试 / 刷新文件夹 / 导入总表 / 推送状态

📦 【1. 仓库出入库与低库存预警】
• 库存 / 原料库存 / 成品库存 / 低库存 / 流水
• 入库 编号或名称 数量 [单价]         👉 例：入库 M001 100
• 出库 编号或名称 数量 [用途]         👉 例：出库 M001 30 车间领料
• 校准库存 编号或名称 实盘数 [原因]    👉 例：校准库存 P001 115 月底盘点
• 设预警 编号或名称 警戒数量          👉 例：设预警 P001 25（填“没有”取消预警）
• 新增原料 / 新增成品 名称 单位 库存 单价 [自定编号]
• 改价 编号或名称 新售价 [批发价]     👉 例：改价 P001 72 60

🧾 【2. 销售开单、合同、发货与寄样（支持直接粘贴微信乱格式收件地址！）】
• 开单 收件信息 产品编号 数量 [本单价]
  - 简写例：开单 宏达示范客户公司 P001 10
  - 微信复制粘贴例：开单 张三 138****0000 江苏省苏州市工业园区XX路88号 P001 10
• 寄样 收件信息 产品编号 数量 [快递号] 👉 例：寄样 李老板 P001 1 SF123456
• 发货 单号 [快递单号]                👉 例：发货 单001 SF123456
• 订单 / 待发货 / 寄样记录

💰 【3. 财务收款、开票与定期库存经营播报】
• 收款 单号 [金额]    👉 例：收款 单001 580（不填金额默认收清欠款）
• 开票 单号 [发票号]  👉 例：开票 单001 26330088
• 未收款 / 待开票 / 月报
• 立即播报            👉 立即生成一份《低库存警报+本月经营简报》
• 播报设置 周期       👉 例：播报设置 每月（默认）/ 每月15号 / 每15天 / 每周 / 关闭

🧮 【4. 价格/成本核算（3 种方式告诉系统怎么算）】
• 新建公式 [产品编号]  👉 【推荐新手】1～5 选择题向导，填空自动编好 [1][2][3] 号！
• 设公式 产品 = 面料价25 * 米数1.6 * (1+8%) + 工费12 👉 直接写中文算式自动编号！
• 算成本 [产品编号]    👉 调出参数后发 1=28 秒算新成本与毛利，发 保存 存为新默认"""

HELP_CATEGORY_MENUS: dict[str, str] = {
    "仓库指令": (
        "📦 【仓库出入库指令（怎么发一看就懂）】\n"
        "💡 技巧：嫌打产品全名太长？先发【编号】查简码，下面所有名称都能直接写简码（如 M001、P001）！\n\n"
        "1️⃣ 查货：发【库存】、【低库存】、【原料库存】、【成品库存】或【流水】\n"
        "2️⃣ 进货入库：发【入库 M001 50】（带进价就发：入库 M001 50 18.5）\n"
        "3️⃣ 领料出库：发【出库 M001 20 车间领料】\n"
        "4️⃣ 盘点改数：发【校准库存 P001 115 月底实盘】\n"
        "5️⃣ 设缺货警报：发【设预警 P001 20】（库存跌到 20 就自动提醒！）\n"
        "6️⃣ 加新品种：发【新增成品 礼盒三号 箱 30 128 P003】（单位填箱/米/套/桶都行）"
    ),
    "开单指令": (
        "🧾 【销售开单、寄样与发货（支持乱格式收件人直接粘贴！）】\n\n"
        "1️⃣ 老客户极简开单：\n"
        "   👉 开单 宏达示范客户公司 P001 10\n"
        "2️⃣ 微信收件信息直接复制粘贴开单/寄样（不用自己拆空格！）：\n"
        "   👉 开单 王总 138****0000 浙江省杭州市萧山区XX路88号 P001 10\n"
        "   👉 寄样 收件人:李四 电话139****1111 广东省广州市白云区XX路18号 P001 2 SF123456\n"
        "   （系统自动拆出姓名、电话、地址印上 PDF 合同！）\n"
        "3️⃣ 同一单发多种货：\n"
        "   👉 开单 老王 P001 10 P002 5\n"
        "4️⃣ 实际发出扣库存：\n"
        "   👉 发货 单001 顺丰SF123456"
    ),
    "财务指令": (
        "💰 【财务收款、发票与定期自动播报】\n\n"
        "1️⃣ 查谁还欠钱：发【未收款】\n"
        "2️⃣ 查谁没开票：发【待开票】\n"
        "3️⃣ 登记收到货款：发【收款 单001 500】（若全款收清直接发：收款 单001）\n"
        "4️⃣ 登记开过发票：发【开票 单001 26330088】\n"
        "5️⃣ 看本月签单与实际回款：发【月报】\n"
        "6️⃣ 库存预警+经营定期播报（默认每月自动播报一次）：\n"
        "   • 现在就看一份：发【立即播报】\n"
        "   • 改播报频率：发【播报设置 每月15号】（或 每月 / 每15天 / 每周 / 关闭）"
    ),
    "成本指令": (
        "🧮 【价格/成本怎么算？（不用懂代码，3 种方式任选）】\n\n"
        "✅ 方式一（最省心 · 问答向导）：\n"
        "   直接发【新建公式】（或 新建公式 P001），系统列出常见厂家算法（直接相加 / 单价×用量+损耗% / 多料混合 / 进价+税点保毛利反推报价），前四种按提示填数字，第 5 种可直接写中文算式！\n\n"
        "✅ 方式二（直接写一句中文人话算式）：\n"
        "   👉 设公式 P001 = 面料价25 * 米数1.6 * (1+8%) + 辅料3.5 + 工费12\n"
        "   （系统自动把中文词编成 [1][2][3][4] 号！）\n\n"
        "✅ 平时原料涨跌时秒算新价：\n"
        "   发【算成本 P001】→ 看到编号后直接发【1=28】秒出新成本和毛利 → 发【保存】存为新默认，发【结束】退出。"
    ),
    "全部指令": HELP_FULL_TEXT,
}


RESET_WORDS = {"结束", "退出", "重置", "跳出", "算了", "不弄了", "取消"}
HELP_WORDS = {"指令", "指令查看", "查看指令", "帮助", "菜单", "help", "?", "？"}
CONFIRM_WORDS = {"确认", "确定", "是", "好", "好的", "行", "ok", "OK"}

TOP_COMMAND_PREFIXES = (
    "库存", "原料库存", "成品库存", "低库存", "流水", "出入库记录", "今日记录",
    "编号", "查编号", "产品编号", "编码", "查",
    "入库", "出库", "校准库存", "设预警", "新增原料", "新增成品", "改价",
    "开单", "发货", "寄样", "订单", "待发货", "寄样记录",
    "收款", "开票", "未收款", "待开票", "月报", "销售汇总", "财务汇总",
    "立即播报", "库存播报", "播报设置",
    "算成本", "设公式", "新建公式", "价格向导", "向导设公式", "教系统算价",
    "撤销", "系统测试", "自检", "故障检查", "诊断", "环境检查",
    "导入总表", "读取总表", "刷新文件夹", "推送状态",
    "仓库指令", "开单指令", "财务指令", "成本指令", "全部指令",
)


def _fmt_num(val: float | int | None) -> str:
    if val is None:
        return "未定价"
    f = float(val)
    return str(int(f)) if f.is_integer() else f"{f:.2f}"


def _parse_positive_finite(raw: str, label: str = "数量") -> float:
    try:
        v = float(raw)
    except ValueError as exc:
        raise ValueError(f"{label}“{raw}”不是有效数字") from exc
    if not math.isfinite(v) or v <= 0 or v > MAX_ALLOWED_NUMBER:
        raise ValueError(f"{label}“{raw}”必须是大于 0 且不超过 1万亿 的有效数字")
    return round(v, 4)


class CommandEngine:
    def __init__(self, db: LedgerDB, archive_root: Path | str, auto_sync_folders: bool = True):
        self.db = db
        self.archive_root = Path(archive_root)
        self.auto_sync_folders = auto_sync_folders
        self.pending_recovery_draft_name: str = ""
        self._tl = threading.local()

    @staticmethod
    def canonical_actor_id(user_id: str, channel: str = "local") -> str:
        clean_ch = "wecom" if channel == "wecom" else "local"
        raw = (user_id or ("wecom_user" if clean_ch == "wecom" else "boss")).strip()
        if not raw:
            raw = "wecom_user" if clean_ch == "wecom" else "boss"
        return f"{clean_ch}:{raw}"

    def _active_wecom_ctx(self) -> dict[str, Any]:
        return getattr(self._tl, "wecom_ctx", None) or {
            "msg_id": "",
            "claim_token": "",
            "raw_touser": "",
            "committed": False,
        }

    def _active_claim_token(self) -> str:
        return str(self._active_wecom_ctx().get("claim_token") or "")

    def _write_session_guarded(
        self,
        actor_id: str,
        mode: str,
        state: dict[str, Any],
        finalize_reply: str | None = None,
    ) -> None:
        wctx = self._active_wecom_ctx()
        mid = str(wctx.get("msg_id") or "")
        ctok = str(wctx.get("claim_token") or "")
        with self.db.transaction() as conn:
            if mid and ctok:
                self.db.assert_wecom_claim_active(mid, ctok, conn)
            self.db.set_session(actor_id, mode, state, conn=conn)
            if finalize_reply is not None and mid:
                self.db.complete_wecom_msg_claim(mid, finalize_reply, claim_token=ctok, conn=conn)
                wctx["committed"] = True

    def _clear_session_guarded(self, actor_id: str, finalize_reply: str | None = None) -> str:
        prev_mode, prev_data = self.db.get_session(actor_id)
        prev_desc = str(prev_data.get("title", prev_mode)) if prev_mode != "idle" else ""
        self._write_session_guarded(actor_id, "idle", {}, finalize_reply=finalize_reply)
        return prev_desc

    def _sync_note(self) -> str:
        if not self.auto_sync_folders:
            return ""
        ok, warn_msg = sync_human_folders_safe(self.db, self.archive_root)
        return "" if ok else f"\n{warn_msg}"

    def _order_pdf_target_path(self, doc_type: str, pdf_name: str) -> Path:
        return order_pdf_dir_for_type(self.archive_root, doc_type) / pdf_name

    def _render_single_order_pdf_safe(self, order_id: int) -> tuple[Path | None, str]:
        """事务外通过带 pdf_version 版本核验与串行锁的发布器落盘唯一 PDF，杜绝慢开单 PDF 覆盖快发货 PDF！"""
        try:
            pdf_path = publish_order_pdf(self.db, self.archive_root, order_id, render_fn=generate_order_pdf)
            return pdf_path, ""
        except Exception as exc:
            self.db.set_settings({"archive_dirty": "1"})
            with self.db.connect() as conn:
                row = conn.execute("SELECT contract_pdf, order_no FROM orders WHERE id=?", (order_id,)).fetchone()
            pdf_name = (row["contract_pdf"] or row["order_no"]) if row else str(order_id)
            return None, f"\n（⚠️ 单据 PDF“{pdf_name}”正被阅读器占用暂未覆盖：{exc}。关闭阅读器后发【刷新文件夹】即可自动补刷最新状态）"

    def _import_local_master_excel(self) -> EngineReply:
        from .init_excel import (
            ImportCommittedFileSyncWarning,
            generate_one_file_template,
            import_via_candidate_and_selftest,
        )

        tpl = self.archive_root / "00_新手一次性初始化总表.xlsx"
        if not tpl.exists():
            generate_one_file_template(tpl, with_demo_data=True)
            return EngineReply(
                "📄 已在账本根目录生成《00_新手一次性初始化总表.xlsx》！\n"
                "请打开填写并保存后，再次发送【导入总表】即可经候选校验后启用。"
            )
        seal_dir = self.archive_root / ".system" / "seals"
        imp_status: dict[str, Any] = {}
        try:
            summary, report = import_via_candidate_and_selftest(
                target_db=self.db,
                candidate_excel=tpl,
                master_tpl_path=tpl,
                seal_dir=seal_dir,
                out_status=imp_status,
            )
        except ImportCommittedFileSyncWarning as warn_exc:
            sync_tail = self._sync_note()
            s = warn_exc.summary
            if warn_exc.files_all_synced:
                head_txt = f"⚠️ 【正式账库与本地总表均已启用新版（第 v{warn_exc.bundle_version} 版），仅恢复日志待清理】"
                note_txt = (
                    f"正式账库、根目录总表与有效备份均已更新生效，请勿重复导入；"
                    f"仅清理恢复日志时遇到异常（{warn_exc.file_error}），下次启动或发【刷新文件夹】将自动清理。"
                )
            else:
                head_txt = f"⚠️ 【正式账库已提交启用新版（第 v{warn_exc.bundle_version} 版），本地总表/备份文件待恢复】"
                note_txt = (
                    f"正式账库数据已生效，请勿重复导入；同步本地总表或备份文件时遇到异常（{warn_exc.file_error}），"
                    f"关闭占用的文件后发【刷新文件夹】或重启程序即可自动将本地文件恢复至第 v{warn_exc.bundle_version} 版。"
                )
            return EngineReply(
                f"{head_txt}\n"
                f"• 当前已生效版本：第 v{warn_exc.bundle_version} 版（公司：{s['company_name']} | "
                f"原料 {s['raw_materials_count']} 种、成品 {s['products_count']} 种）\n"
                f"• 状态说明：{note_txt}{sync_tail}\n\n"
                f"{warn_exc.test_report['report_text']}",
                ledger_reimported=True,
            )
        except Exception as exc:
            cur_assets = self.db.get_committed_assets()
            cur_ver = int(cur_assets["bundle_version"]) if cur_assets else 0
            cur_comp = self.db.get_setting("company_name", "")
            if imp_status.get("master_restored") and imp_status.get("failed_draft_saved"):
                restore_note = (
                    f"\n（💡 已自动将《00_新手一次性初始化总表.xlsx》恢复为当前生效版本 v{cur_ver}"
                    f"；刚才未通过校验的草稿已另存至 .system/last_failed_draft.xlsx）"
                )
            elif imp_status.get("failed_draft_save_error"):
                restore_note = (
                    f"\n（⚠️ 本次未通过校验的草稿未能留存至 .system/last_failed_draft.xlsx（{imp_status['failed_draft_save_error']}）；"
                    f"为防止丢失你刚填写的内容，根目录《00_新手一次性初始化总表.xlsx》已原样保留未覆盖！"
                    f"请关闭占用的草稿文件、直接在根目录总表中修正上述错误后重新发送【导入总表】）"
                )
            else:
                restore_note = "\n（💡 根目录《00_新手一次性初始化总表.xlsx》当前仍保留你的原草稿文件未覆盖）"
            plain_exc = translate_error_to_plain_chinese(exc)
            return EngineReply(
                f"❌ 导入未提交（正式账本未改动，当前已生效版本仍为第 v{cur_ver} 版【{cur_comp}】）：\n{plain_exc}{restore_note}"
            )

        sync_tail = self._sync_note()
        warn_txt = ("\n⚠️ 提醒：\n• " + "\n• ".join(summary["warnings"])) if summary["warnings"] else ""
        b_ver = int(summary.get("bundle_version") or 1)
        return EngineReply(
            f"🎉 【候选核验通过 · 已无损合并启用新总表（第 v{b_ver} 版）！】\n"
            f"• 已生效版本：第 v{b_ver} 版（公司：{summary['company_name']}）\n"
            f"• 本表物料：原料 {summary['raw_materials_count']} 种、成品 {summary['products_count']} 种"
            f"（新增 {summary['new_item_count']} 种，更新属性 {summary['updated_item_count']} 种） | "
            f"成本公式 {summary['formulas_count']} 条{warn_txt}{sync_tail}\n\n"
            f"{report['report_text']}",
            ledger_reimported=True,
        )

    def handle_message(
        self,
        text: str,
        user_id: str = "boss",
        wecom_msg_id: str = "",
        wecom_claim_token: str = "",
        is_local_admin: bool = False,
        wecom_push_enabled: bool = False,
        channel: str = "local",
    ) -> EngineReply:
        """
        统一消息入口。
        - channel: 严格区分身份来源（'local' vs 'wecom'），会话与操作归属自动冠以 'local:' / 'wecom:' 命名空间，杜绝两端同名混淆！
        - wecom_claim_token: MsgId 租约栅栏令牌，所有写事务提交前强制核验，失去租约的慢请求立即回滚！
        """
        use_channel = "wecom" if (channel == "wecom" or bool(wecom_msg_id)) else "local"
        effective_admin = bool(is_local_admin) and (use_channel == "local")
        raw_uid = (user_id or ("wecom_user" if use_channel == "wecom" else "boss")).strip()
        actor_id = self.canonical_actor_id(raw_uid, channel=use_channel)

        committed_in_tx = {"done": False}
        self._tl.wecom_ctx = {
            "msg_id": wecom_msg_id,
            "claim_token": wecom_claim_token,
            "raw_touser": raw_uid,
            "committed": False,
        }
        try:
            try:
                rep = self._dispatch_message(
                    text,
                    user_id=actor_id,
                    wecom_msg_id=wecom_msg_id,
                    is_local_admin=effective_admin,
                    wecom_push_enabled=wecom_push_enabled,
                    committed_flag=committed_in_tx,
                )
            except AmbiguousItemTokenError as amb_exc:
                rep = EngineReply(f"❌ {amb_exc}")
            already_committed = committed_in_tx["done"] or bool(self._tl.wecom_ctx["committed"])
            if wecom_msg_id and not already_committed:
                self.db.complete_wecom_msg_claim(
                    wecom_msg_id,
                    rep.text,
                    claim_token=wecom_claim_token,
                )
            return rep
        finally:
            self._tl.wecom_ctx = None

    def _dispatch_message(
        self,
        text: str,
        user_id: str,
        wecom_msg_id: str,
        is_local_admin: bool,
        wecom_push_enabled: bool,
        committed_flag: dict[str, bool],
    ) -> EngineReply:
        msg = (text or "").strip()
        if not msg:
            return EngineReply("请输入指令（发送【指令】查看全部用法，发送【结束】重置当前状态）。")

        if msg in RESET_WORDS:
            prev_mode, prev_data = self.db.get_session(user_id)
            prev = str(prev_data.get("title", prev_mode)) if prev_mode != "idle" else ""
            if prev:
                out_txt = f"🛑 已结束上一条操作（{prev}），当前已清空草稿回到待命状态。\n请直接输入新指令（发【指令】查看用法）。"
            else:
                out_txt = "🛑 当前已在初始待命状态，没有未完成的旧指令。请直接输入新指令（发【指令】查看用法）。"
            self._write_session_guarded(user_id, "idle", {}, finalize_reply=out_txt)
            return EngineReply(out_txt, mode_after="idle")

        if msg.lower() in HELP_WORDS:
            mode, _ = self.db.get_session(user_id)
            tail = "\n\n⚠️ 提醒：你当前还有一条未结束的操作；若想放弃它重新开始，请发【结束】。" if mode != "idle" else ""
            return EngineReply(HELP_MENU_TEXT + tail, mode_after=mode)

        if msg in HELP_CATEGORY_MENUS:
            mode, _ = self.db.get_session(user_id)
            tail = "\n\n⚠️ 提醒：你当前还有一条未结束的操作；若想放弃它重新开始，请发【结束】。" if mode != "idle" else ""
            return EngineReply(HELP_CATEGORY_MENUS[msg] + tail, mode_after=mode)

        mode, state = self.db.get_session(user_id)

        if mode == "confirm_draft":
            if msg in CONFIRM_WORDS:
                try:
                    return self._execute_confirmed_draft(
                        user_id,
                        state,
                        is_local_admin=is_local_admin,
                        wecom_msg_id=wecom_msg_id,
                        wecom_push_enabled=wecom_push_enabled,
                        committed_flag=committed_flag,
                    )
                except BusinessAbortError as exc:
                    err_txt = str(exc)
                    self._write_session_guarded(user_id, "idle", {}, finalize_reply=err_txt)
                    return EngineReply(err_txt, mode_after="idle")
            return EngineReply(
                f"⚠️ 你上一条【{state.get('title', '待确认操作')}】还没确认：\n"
                f"• 确认执行请回复：【确认】\n"
                f"• 放弃上一条并重新输入新指令，请先回复：【结束】",
                mode_after="confirm_draft",
            )

        if mode == "cost_edit":
            if any(msg == p or msg.startswith(p + " ") for p in TOP_COMMAND_PREFIXES):
                self._clear_session_guarded(user_id)
            else:
                return self._handle_cost_session_input(
                    user_id, msg, state, wecom_msg_id=wecom_msg_id, committed_flag=committed_flag
                )

        if mode == "formula_wizard":
            if any(msg == p or msg.startswith(p + " ") for p in TOP_COMMAND_PREFIXES):
                self._clear_session_guarded(user_id)
            else:
                return self._handle_formula_wizard_input(
                    user_id, msg, state, wecom_msg_id=wecom_msg_id, committed_flag=committed_flag
                )

        if mode == "prompt_fill":
            if any(msg == p or msg.startswith(p + " ") for p in TOP_COMMAND_PREFIXES):
                self._clear_session_guarded(user_id)
            else:
                cmd_prefix = state.get("cmd_prefix", "")
                self._clear_session_guarded(user_id)
                msg = f"{cmd_prefix} {msg}".strip()

        if msg in {"导入总表", "读取总表", "初始化"}:
            if not is_local_admin:
                return EngineReply("⚠️ 为保护账本安全，请在电脑本机工作台执行【导入总表】，或在企微直接上传填好的初始化总表文件。")
            return self._import_local_master_excel()

        if msg in {"刷新文件夹", "同步文件夹", "导出报表"}:
            from .init_excel import reconcile_committed_assets

            try:
                saved_draft = reconcile_committed_assets(
                    self.db,
                    self.archive_root / "00_新手一次性初始化总表.xlsx",
                    self.archive_root / ".system" / "seals",
                )
            except Exception as rec_exc:
                return EngineReply(f"❌ {translate_error_to_plain_chinese(rec_exc, '恢复总表与公章文件')}")
            draft_name = ""
            if saved_draft is not None:
                draft_name = saved_draft.name
                self.pending_recovery_draft_name = ""
            elif self.pending_recovery_draft_name:
                draft_name = self.pending_recovery_draft_name
                self.pending_recovery_draft_name = ""
            draft_tip = (
                f"\n（💡 恢复已提交总表前检测到一份未入账文件，已自动为你留存可找回的草稿副本至账本目录：《{draft_name}》）"
                if draft_name
                else ""
            )
            ok, warn_msg = sync_human_folders_safe(self.db, self.archive_root)
            if ok:
                return EngineReply(
                    "✅ 本地 5 大人类查阅文件夹（含已提交总表/公章一致性校验、全部 Excel、最新发货/作废合同 PDF 与离线总目录 HTML）已成功刷新补齐！"
                    + draft_tip
                )
            return EngineReply(f"❌ 刷新文件夹仍遇到占用：{warn_msg}{draft_tip}")

        if msg == "推送状态":
            return EngineReply(self._query_push_status(user_id=user_id, is_local_admin=is_local_admin))

        if msg in {"系统测试", "自检", "测试系统", "功能测试"}:
            from .self_test import run_full_self_test

            report = run_full_self_test(self.db)
            return EngineReply(report["report_text"])

        if msg in {"故障检查", "诊断", "环境检查"}:
            return EngineReply(self._run_plain_health_diagnosis())

        if msg in {"立即播报", "库存播报"}:
            sched = self.db.get_setting("report_schedule", "每月") or "每月"
            return EngineReply(build_periodic_digest_text(self.db, schedule=sched, manual=True))

        if msg == "播报设置" or msg.startswith("播报设置 "):
            raw_arg = msg[len("播报设置") :].strip()
            return self._handle_broadcast_setting(user_id, raw_arg, wecom_msg_id=wecom_msg_id, committed_flag=committed_flag)

        if msg in {"编号", "查编号", "产品编号", "编码"}:
            return EngineReply(self._query_item_codes(""))

        if msg == "撤销" or msg.startswith("撤销 "):
            arg = msg[len("撤销"):].strip()
            return self._prepare_undo(user_id, arg, is_local_admin=is_local_admin)

        if msg in {"库存", "查库存", "全部库存"}:
            return EngineReply(self._query_stock(category=None, low_only=False))
        if msg == "原料库存":
            return EngineReply(self._query_stock(category="原料", low_only=False))
        if msg == "成品库存":
            return EngineReply(self._query_stock(category="成品", low_only=False))
        if msg == "低库存":
            return EngineReply(self._query_stock(category=None, low_only=True))
        if msg in {"流水", "出入库记录", "今日记录"}:
            return EngineReply(self._query_movements())

        if msg in {"订单", "查订单", "销售订单"}:
            return EngineReply(self._query_orders(doc_type="销售", pending_ship_only=False))
        if msg == "待发货":
            return EngineReply(self._query_orders(doc_type="销售", pending_ship_only=True))
        if msg in {"寄样记录", "查寄样"}:
            return EngineReply(self._query_orders(doc_type="寄样", pending_ship_only=False))
        if msg == "未收款":
            return EngineReply(self._query_unpaid_or_unbilled(mode="unpaid"))
        if msg == "待开票":
            return EngineReply(self._query_unpaid_or_unbilled(mode="unbilled"))
        if msg in {"月报", "销售汇总", "财务汇总"}:
            return EngineReply(self._query_monthly_summary())

        parts = msg.split()
        head = parts[0]
        args = parts[1:]

        if head in {"编号", "查编号", "产品编号", "编码", "查"}:
            return EngineReply(self._query_item_codes(" ".join(args)))
        if head == "入库":
            return self._prepare_stock_move(user_id, "入库", args)
        if head == "出库":
            return self._prepare_stock_move(user_id, "出库", args)
        if head == "校准库存":
            return self._prepare_calibrate_stock(user_id, args)
        if head == "设预警":
            return self._prepare_set_low_stock_alert(user_id, args)
        if head in {"新增原料", "新增成品"}:
            cat = "原料" if head == "新增原料" else "成品"
            return self._prepare_add_item(user_id, cat, args)
        if head == "改价":
            return self._prepare_change_price(user_id, args)
        if head == "开单":
            return self._prepare_create_order(user_id, "销售", args, raw_tail=msg[len(head) :].strip())
        if head == "寄样":
            return self._prepare_create_order(user_id, "寄样", args, raw_tail=msg[len(head) :].strip())
        if head == "发货":
            return self._prepare_ship_order(user_id, args)
        if head == "收款":
            return self._prepare_payment(user_id, args)
        if head == "开票":
            return self._prepare_invoice(user_id, args)
        if head == "算成本":
            return self._start_cost_calc(user_id, args)
        if head in {"新建公式", "价格向导", "向导设公式", "教系统算价"}:
            return self._start_formula_wizard(user_id, args)
        if head == "设公式":
            return self._set_cost_formula(
                user_id, msg[len("设公式") :].strip(), wecom_msg_id=wecom_msg_id, committed_flag=committed_flag
            )

        with self.db.connect() as conn:
            item = self._resolve_item(conn, msg)
            if item:
                p_str = "未定价" if item["price"] is None else f"{_fmt_num(item['price'])} 元"
                ws_str = "" if item["wholesale_price"] is None else f" | 批发价：{_fmt_num(item['wholesale_price'])} 元"
                al_str = "" if item["low_stock_alert"] is None else f" | 警戒线：{_fmt_num(item['low_stock_alert'])} {item['unit']}"
                return EngineReply(
                    f"📦 【{item['category']}】[{item['code']}] {item['name']}\n"
                    f"当前库存：{_fmt_num(item['stock'])} {item['unit']} | 标准价：{p_str}{ws_str}{al_str}"
                )

        return EngineReply(
            f"🤔 没看懂这句指令：“{msg}”\n"
            f"• 发【指令】查看手机简明菜单（或发【仓库指令】【开单指令】【成本指令】看例子）\n"
            f"• 发【编号】查看所有产品简码（开单入库可直接输简码如 P001）\n"
            f"• 常用示例：库存 | 入库 M001 50 | 开单 老王 P001 10 | 新建公式 | 结束"
        )

    # =========================================================================
    # 查询方法
    # =========================================================================
    def _query_push_status(self, user_id: str, is_local_admin: bool) -> str:
        """按身份来源隔离查询范围：普通企微成员仅能看到本人单据回执；V1.2 遗留的 sent 明确标注“历史记录，未经核实”！"""
        disp_uid = user_id[6:] if user_id.startswith("wecom:") else user_id
        with self.db.connect() as conn:
            if is_local_admin:
                rows = conn.execute("SELECT * FROM wecom_push_log ORDER BY id DESC LIMIT 10").fetchall()
                scope_label = "全局最近 10 笔"
            else:
                rows = conn.execute(
                    """
                    SELECT * FROM wecom_push_log
                    WHERE user_id = ?
                       OR (? LIKE 'wecom:%' AND user_id = ?)
                    ORDER BY id DESC LIMIT 10
                    """,
                    (user_id, user_id, disp_uid),
                ).fetchall()
                scope_label = f"你本人（{disp_uid}）最近 10 笔"
        if not rows:
            return f"📭 {scope_label}暂无向手机企业微信主动推送单据 PDF 的记录（所有 PDF 均已保存在电脑本地账本文件夹）。"
        lines = [f"📲 【{scope_label}企微单据 PDF 推送回执】"]
        st_map = {
            "accepted": "✅企微接口已接受",
            "sent": "⚠️历史记录，未经核实",
            "failed": "❌推送失败",
            "pending": "⏳待推送/重试中",
        }
        for r in rows:
            st_disp = st_map.get(r["status"], r["status"])
            who = f"[{r['user_id']}] " if is_local_admin else ""
            det = f"（{r['detail']}）" if r["detail"] else ""
            lines.append(f"• #{r['id']} {r['created_at'][5:16]} {who}{r['file_name']} → {st_disp}{det}")
        return "\n".join(lines)

    def _query_stock(self, category: str | None, low_only: bool) -> str:
        with self.db.connect() as conn:
            if category:
                rows = conn.execute("SELECT * FROM items WHERE category=? ORDER BY code", (category,)).fetchall()
            else:
                rows = conn.execute("SELECT * FROM items ORDER BY category DESC, code").fetchall()

        if not rows:
            return "📭 当前账本还没有录入任何原料或成品。请先修改《00_新手一次性初始化总表.xlsx》后在本机发【导入总表】，或发送：新增成品 产品A 件 50 100"

        lines = ["📦 【实时库存清单】"]
        shown = 0
        for cat_label in ("原料", "成品"):
            if category and category != cat_label:
                continue
            sub = [r for r in rows if r["category"] == cat_label]
            if low_only:
                sub = [
                    r for r in sub
                    if r["low_stock_alert"] is not None and float(r["stock"]) <= float(r["low_stock_alert"])
                ]
            if not sub:
                continue
            lines.append(f"\n▸ {cat_label}（共 {len(sub)} 种）：")
            for r in sub:
                shown += 1
                warn = (
                    " ⚠️低于警戒线"
                    if (r["low_stock_alert"] is not None and float(r["stock"]) <= float(r["low_stock_alert"]))
                    else ""
                )
                price_part = "" if r["price"] is None else f" | 单价 ¥{_fmt_num(r['price'])}"
                lines.append(f"  • [{r['code']}] {r['name']}：{_fmt_num(r['stock'])} {r['unit']}{price_part}{warn}")

        if low_only and shown == 0:
            return "✅ 当前所有原料与成品库存充足，没有低于警戒线的品种。"
        lines.append("\n💡 入库、开单、算成本均可直接输左边的【产品编号】（如 P001），发【编号】可搜索简码。")
        return "\n".join(lines)

    @staticmethod
    def _resolve_item(conn: sqlite3.Connection, query_tok: str) -> sqlite3.Row | dict[str, Any] | None:
        q = (query_tok or "").strip()
        if not q:
            return None
        rows = conn.execute(
            "SELECT * FROM items WHERE UPPER(name) = UPPER(?) OR UPPER(code) = UPPER(?)",
            (q, q),
        ).fetchall()
        return resolve_item_from_rows(rows, q)

    @staticmethod
    def _build_low_stock_tail(conn: sqlite3.Connection, item_ids: list[int]) -> str:
        if not item_ids:
            return ""
        uniq_ids = sorted({int(x) for x in item_ids})
        placeholders = ",".join("?" for _ in uniq_ids)
        rows = conn.execute(
            f"SELECT code, name, unit, stock, low_stock_alert FROM items WHERE id IN ({placeholders})",
            tuple(uniq_ids),
        ).fetchall()
        alerts: list[str] = []
        for r in rows:
            if r["low_stock_alert"] is not None and float(r["stock"]) <= float(r["low_stock_alert"]) + 1e-9:
                alerts.append(
                    f"  • [{r['code']}] {r['name']}：当前仅剩 {_fmt_num(r['stock'])} {r['unit']}"
                    f"（警戒线 {_fmt_num(r['low_stock_alert'])} {r['unit']}）"
                )
        if not alerts:
            return ""
        return "\n⚠️ 【低库存警报 · 请留意补货或安排生产】\n" + "\n".join(alerts)

    def _query_item_codes(self, keyword: str = "") -> str:
        kw = (keyword or "").strip()
        with self.db.connect() as conn:
            if kw:
                like_q = f"%{kw}%"
                rows = conn.execute(
                    """
                    SELECT * FROM items
                    WHERE name LIKE ? OR UPPER(code) LIKE UPPER(?)
                    ORDER BY category DESC, code
                    """,
                    (like_q, like_q),
                ).fetchall()
            else:
                rows = conn.execute("SELECT * FROM items ORDER BY category DESC, code").fetchall()

        if not rows:
            if kw:
                return f"📭 没有找到包含“{kw}”的产品或编号。发【编号】可查看全部清单。"
            return "📭 当前账本还没有录入产品，请先上传初始化总表或发：新增成品 产品名 件 20 88"

        head = f"🔖 【产品编号速查表（筛选：{kw}）】" if kw else "🔖 【全部产品编号速查表】（平时指令可直接输编号代替全名！）"
        lines = [head]
        for cat_label in ("成品", "原料"):
            sub = [r for r in rows if r["category"] == cat_label]
            if not sub:
                continue
            lines.append(f"\n▸ {cat_label}（{len(sub)} 种）：")
            for r in sub:
                p_txt = "未定价" if r["price"] is None else f"¥{_fmt_num(r['price'])}"
                lines.append(
                    f"  • 【{r['code']}】 {r['name']}（{r['unit']} | 库存 {_fmt_num(r['stock'])} | {p_txt}）"
                )
        lines.append("\n👉 用法示例：入库 M001 50  |  开单 老王 P001 10  |  算成本 P001")
        return "\n".join(lines)

    def _handle_broadcast_setting(
        self,
        user_id: str,
        raw_arg: str,
        wecom_msg_id: str = "",
        committed_flag: dict[str, bool] | None = None,
    ) -> EngineReply:
        cflag = committed_flag if committed_flag is not None else {"done": False}
        cur_sched = self.db.get_setting("report_schedule", "每月") or "每月"
        if not raw_arg:
            return EngineReply(
                f"📢 当前定期库存与经营播报周期为：【{cur_sched}】（默认每月自动播报一次）\n"
                f"• 想马上看一份播报，请发：【立即播报】\n"
                f"• 想修改播报频率，请发：\n"
                f"  播报设置 每月  |  播报设置 每月15号  |  播报设置 每15天  |  播报设置 每周  |  播报设置 关闭"
            )
        try:
            new_sched = normalize_broadcast_schedule(raw_arg)
        except ValueError as exc:
            return EngineReply(f"❌ {exc}")

        with self.db.transaction() as conn:
            self.db.set_settings({"report_schedule": new_sched}, conn=conn)
            out_txt = (
                f"✅ 已将定期库存预警与经营播报周期设为：【{new_sched}】！\n"
                f"（随时发【立即播报】可马上查看当前缺货警报与本月经营简报）"
            )
            if wecom_msg_id:
                self.db.complete_wecom_msg_claim(
                    wecom_msg_id,
                    out_txt,
                    claim_token=self._active_claim_token(),
                    conn=conn,
                )
                cflag["done"] = True
        return EngineReply(out_txt)

    def _run_plain_health_diagnosis(self) -> str:
        """全中文大白话故障与环境健康检查卡（不吐任何吓人的英文代码）。"""
        lines = ["🩺 【系统运行与文件夹健康检查（大白话版）】", "----------------"]
        # 1. 存储文件夹与可写性检查
        try:
            self.archive_root.mkdir(parents=True, exist_ok=True)
            probe = self.archive_root / ".system" / ".write_probe"
            probe.parent.mkdir(parents=True, exist_ok=True)
            probe.write_text("ok", encoding="utf-8")
            probe.unlink(missing_ok=True)
            lines.append(f"✅ 账本存放位置正常可读写：{self.archive_root}")
        except Exception as exc:
            lines.append(f"❌ 账本存放位置异常：{translate_error_to_plain_chinese(exc)}")

        # 2. 磁盘剩余空间
        try:
            du = shutil.disk_usage(self.archive_root)
            free_gb = du.free / (1024 ** 3)
            if free_gb < 0.2:
                lines.append(f"⚠️ 磁盘剩余空间偏少：仅剩 {du.free / (1024 ** 2):.0f} MB，建议尽快清理磁盘，防止存不下新合同！")
            else:
                lines.append(f"✅ 磁盘空间充足：当前可用 {free_gb:.1f} GB")
        except Exception:
            pass

        # 3. 是否有被 Excel/PDF 阅读器占住未刷新的文件
        dirty_arch = self.db.get_setting("archive_dirty", "0") == "1"
        with self.db.connect() as conn:
            dirty_pdfs = int(conn.execute("SELECT COUNT(*) AS c FROM orders WHERE pdf_dirty=1").fetchone()["c"])
            low_cnt = int(
                conn.execute(
                    "SELECT COUNT(*) AS c FROM items WHERE low_stock_alert IS NOT NULL AND stock <= low_stock_alert"
                ).fetchone()["c"]
            )
            failed_pushes = int(
                conn.execute("SELECT COUNT(*) AS c FROM wecom_push_log WHERE status='failed'").fetchone()["c"]
            )

        if dirty_arch or dirty_pdfs > 0:
            lines.append(
                f"⚠️ 有本地表格或 {dirty_pdfs} 份合同 PDF 刚才因被打开占用尚未更新（账目本身已安全记好）。"
                f"请关闭打开的 Excel/PDF 窗口后发【刷新文件夹】即可一键补齐！"
            )
        else:
            lines.append("✅ 本地 5 大 Excel 与合同 PDF 文件夹与账库 100% 同步最新")

        # 4. 低库存与定期播报状态
        sched = self.db.get_setting("report_schedule", "每月") or "每月"
        if low_cnt > 0:
            lines.append(f"⚠️ 库存提醒：当前有 {low_cnt} 种货品已达或低于警戒线（发【低库存】查看明细） | 定期播报：{sched}")
        else:
            lines.append(f"✅ 库存警报：当前无缺货品种 | 定期自动播报：{sched}")

        # 5. 企业微信推送回执检查
        wcfg_file = self.archive_root / ".system" / "wecom_config.json"
        if wcfg_file.is_file():
            if failed_pushes > 0:
                lines.append(f"⚠️ 企业微信：最近有 {failed_pushes} 笔单据推送未成功，请发【推送状态】查看大白话原因与解决办法")
            else:
                lines.append("✅ 企业微信配置已保存，未见推送报错记录")
        else:
            lines.append("ℹ️ 企业微信：当前为纯电脑单机使用模式（如需手机企业微信发指令，可在右上角【设置】配置）")

        return "\n".join(lines)

    def _query_movements(self) -> str:
        with self.db.connect() as conn:
            rows = conn.execute("SELECT * FROM stock_movements ORDER BY id DESC LIMIT 15").fetchall()
        if not rows:
            return "📭 暂无出入库流水。"
        lines = ["📋 【最近 15 笔出入库流水】"]
        for r in rows:
            rev = "（已撤销）" if r["is_reversed"] else ""
            lines.append(
                f"• #{r['id']} {r['created_at'][5:16]} [{r['category']}] {r['item_name']} "
                f"{r['direction']}{rev} {_fmt_num(r['qty'])}{r['unit']} → 结余 {_fmt_num(r['after_stock'])}（操作人:{r['operator_id']}）"
            )
        return "\n".join(lines)

    def _query_orders(self, doc_type: str, pending_ship_only: bool) -> str:
        with self.db.connect() as conn:
            if pending_ship_only:
                rows = conn.execute(
                    "SELECT * FROM orders WHERE doc_type=? AND ship_status='待发货' ORDER BY id DESC",
                    (doc_type,),
                ).fetchall()
            else:
                rows = conn.execute(
                    "SELECT * FROM orders WHERE doc_type=? ORDER BY id DESC LIMIT 15",
                    (doc_type,),
                ).fetchall()
        label = "待发货销售单" if pending_ship_only else f"{doc_type}单记录"
        if not rows:
            return f"📭 当前没有{label}。"
        lines = [f"🧾 【{label}】"]
        for o in rows:
            if doc_type == "寄样":
                trk = f" | 快递:{o['tracking_no']}" if o["tracking_no"] else ""
                lines.append(
                    f"• {o['order_no']} | {o['customer_name']} | 数量:{_fmt_num(o['total_qty'])} | {o['ship_status']}{trk}"
                )
            else:
                lines.append(
                    f"• {o['order_no']} | {o['customer_name']} | ¥{float(o['total_amount']):,.2f} | "
                    f"{o['ship_status']} | {o['payment_status']} | {o['invoice_status']}"
                )
        return "\n".join(lines)

    def _query_unpaid_or_unbilled(self, mode: str) -> str:
        with self.db.connect() as conn:
            rows = conn.execute(
                "SELECT * FROM orders WHERE doc_type='销售' AND ship_status!='已撤销' ORDER BY id DESC"
            ).fetchall()
        if mode == "unpaid":
            targets = [r for r in rows if round(float(r["total_amount"]) - float(r["paid_amount"]), 2) > 0.009]
            if not targets:
                return "✅ 当前所有有效销售订单均已收清货款！"
            tot = sum(max(round(float(r["total_amount"]) - float(r["paid_amount"]), 2), 0.0) for r in targets)
            lines = [f"💰 【未收清货款清单】（共 {len(targets)} 单，逐单合计待收 ¥{tot:,.2f}）"]
            for r in targets:
                owe = max(round(float(r["total_amount"]) - float(r["paid_amount"]), 2), 0.0)
                lines.append(
                    f"• {r['order_no']} | {r['customer_name']} | 总额 ¥{float(r['total_amount']):,.2f} "
                    f"| 已收 ¥{float(r['paid_amount']):,.2f} | 欠 ¥{owe:,.2f}（{r['ship_status']}）"
                )
            lines.append("\n💡 登记收款请发：收款 单号 金额（例：收款 单001 500）")
            return "\n".join(lines)

        targets = [r for r in rows if r["invoice_status"] == "未开票"]
        if not targets:
            return "✅ 当前所有有效销售订单均已开具发票！"
        tot = sum(float(r["total_amount"]) for r in targets)
        lines = [f"🧾 【待开发票清单】（共 {len(targets)} 单，合计金额 ¥{tot:,.2f}）"]
        for r in targets:
            lines.append(
                f"• {r['order_no']} | {r['customer_name']} | ¥{float(r['total_amount']):,.2f} | {r['payment_status']} | {r['ship_status']}"
            )
        lines.append("\n💡 登记已开票请发：开票 单号 发票号（例：开票 单001 26330088）")
        return "\n".join(lines)

    def _query_monthly_summary(self) -> str:
        month_prefix = now_str()[:7]
        with self.db.connect() as conn:
            month_sales = conn.execute(
                "SELECT * FROM orders WHERE doc_type='销售' AND ship_status!='已撤销' AND created_at LIKE ?",
                (f"{month_prefix}%",),
            ).fetchall()
            all_active_sales = conn.execute(
                "SELECT * FROM orders WHERE doc_type='销售' AND ship_status!='已撤销'"
            ).fetchall()
            month_payments = conn.execute(
                """
                SELECT COALESCE(SUM(fr.amount), 0) AS total_collected
                FROM finance_records fr
                JOIN orders o ON o.id = fr.order_id
                WHERE fr.record_type='收款' AND fr.is_reversed=0
                  AND o.ship_status!='已撤销'
                  AND fr.created_at LIKE ?
                """,
                (f"{month_prefix}%",),
            ).fetchone()
            month_samples = conn.execute(
                "SELECT * FROM orders WHERE doc_type='寄样' AND ship_status!='已撤销' AND created_at LIKE ?",
                (f"{month_prefix}%",),
            ).fetchall()

        month_signed_amt = sum(float(s["total_amount"]) for s in month_sales)
        month_shipped_cnt = sum(1 for s in month_sales if s["ship_status"] == "已发货")
        month_collected_amt = float(month_payments["total_collected"] or 0.0)
        total_unpaid_all = sum(
            max(round(float(s["total_amount"]) - float(s["paid_amount"]), 2), 0.0)
            for s in all_active_sales
        )
        unbilled_cnt_all = sum(1 for s in all_active_sales if s["invoice_status"] == "未开票")

        return (
            f"📊 【{month_prefix} 经营汇总简报】\n"
            f"• 本月新签销售单：{len(month_sales)} 单（已发货 {month_shipped_cnt} 单），签单总额：¥ {month_signed_amt:,.2f} 元\n"
            f"• 本月实际收到回款：¥ {month_collected_amt:,.2f} 元（按有效收款流水日期统计，含历史订单本月回款）\n"
            f"• 当前累计待收欠款：¥ {total_unpaid_all:,.2f} 元（逐单核计）\n"
            f"• 当前累计待开发票：{unbilled_cnt_all} 单\n"
            f"• 本月免费寄样：{len(month_samples)} 单（已与销售额分开统计）\n"
            f"📁 完整 Excel 明细已同步至本地账本文件夹。"
        )

    # =========================================================================
    # 预览准备
    # =========================================================================
    def _prompt_missing(self, user_id: str, cmd_prefix: str, hint: str) -> EngineReply:
        out_txt = f"✏️ {hint}\n（🛑 如果不想操作了，直接发送【结束】即可跳出）"
        self._write_session_guarded(
            user_id,
            "prompt_fill",
            {"title": cmd_prefix, "cmd_prefix": cmd_prefix},
            finalize_reply=out_txt,
        )
        return EngineReply(out_txt, mode_after="prompt_fill")

    def _save_draft(
        self,
        user_id: str,
        title: str,
        action: str,
        payload: dict[str, Any],
        preview_lines: list[str],
    ) -> EngineReply:
        text = "\n".join(preview_lines) + "\n----------------\n✅ 核对无误请回：【确认】\n🛑 输错了想重来请回：【结束】"
        self._write_session_guarded(
            user_id,
            "confirm_draft",
            {"title": title, "action": action, "payload": payload},
            finalize_reply=text,
        )
        return EngineReply(text, mode_after="confirm_draft")

    def _prepare_stock_move(self, user_id: str, direction: str, args: list[str]) -> EngineReply:
        if len(args) < 2:
            return self._prompt_missing(
                user_id,
                direction,
                f"请补充要{direction}的【物品编号或名称】和【数量】，例如：M001 50（或 基础原料A 50）",
            )
        name_or_code = args[0]
        try:
            qty = _parse_positive_finite(args[1], "数量")
        except ValueError as exc:
            return EngineReply(f"❌ {exc}")

        unit_price: float | None = None
        note = ""
        if len(args) >= 3:
            if direction == "入库":
                try:
                    raw_p = float(args[2])
                    unit_price = validate_non_negative_number(raw_p, "单价")
                except ValueError as exc:
                    if any(w in str(exc) for w in ("负数", "有限", "范围")):
                        return EngineReply(f"❌ {exc}")
                    note = " ".join(args[2:])
            else:
                note = " ".join(args[2:])

        with self.db.connect() as conn:
            item = self._resolve_item(conn, name_or_code)
        if not item:
            return EngineReply(
                f"❌ 账本里没有名称或编号为“{name_or_code}”的物品。\n"
                f"• 发【编号】可查看现有全部产品编号\n"
                f"• 如需新增请发：新增原料 {name_or_code} 公斤 0 没有（或 新增成品 {name_or_code} 件 0 100）"
            )
        name = str(item["name"])

        cur_stock = float(item["stock"])
        if direction == "出库" and cur_stock < qty - 1e-9:
            return EngineReply(
                f"❌ 库存不足！【[{item['code']}] {name}】当前库存仅 {_fmt_num(cur_stock)} {item['unit']}，无法出库 {_fmt_num(qty)} {item['unit']}。"
            )
        after = round(cur_stock + qty if direction == "入库" else cur_stock - qty, 4)
        preview = [
            f"📝 【{direction}预览】",
            f"• 物品：[{item['category']} · {item['code']}] {item['name']}",
            f"• {direction}数量：{_fmt_num(qty)} {item['unit']}",
            f"• 库存变化：{_fmt_num(cur_stock)} → {_fmt_num(after)} {item['unit']}",
        ]
        if unit_price is not None:
            preview.append(f"• 本次更新参考单价：¥{unit_price:.2f}")
        if note:
            preview.append(f"• 备注：{note}")

        return self._save_draft(
            user_id,
            f"{direction} {name}",
            "stock_move",
            {
                "item_id": int(item["id"]),
                "direction": direction,
                "qty": qty,
                "unit_price": unit_price,
                "note": note,
            },
            preview,
        )

    def _prepare_calibrate_stock(self, user_id: str, args: list[str]) -> EngineReply:
        if len(args) < 2:
            return self._prompt_missing(
                user_id,
                "校准库存",
                "请补充【物品编号或名称 实盘目标数量 [盘点说明]】，例如：P001 115 月底盘点",
            )
        name_or_code = args[0]
        try:
            target_qty = validate_non_negative_number(float(args[1]), "目标库存")
        except ValueError as exc:
            return EngineReply(f"❌ {exc}" if any(w in str(exc) for w in ("负数", "有限", "范围")) else f"❌ 目标库存“{args[1]}”必须是有效非负数字。")
        note = " ".join(args[2:]) if len(args) >= 3 else "盘点库存校准"

        with self.db.connect() as conn:
            item = self._resolve_item(conn, name_or_code)
        if not item:
            return EngineReply(f"❌ 找不到名称或编号为“{name_or_code}”的物品（发【编号】可查全部简码）。")
        name = str(item["name"])
        cur_stock = float(item["stock"])
        diff = round(target_qty - cur_stock, 4)
        if abs(diff) < 1e-9:
            return EngineReply(f"✅ 【[{item['code']}] {name}】当前账面库存已经是 {_fmt_num(cur_stock)} {item['unit']}，无需调整。")

        sign = f"+{_fmt_num(diff)}" if diff > 0 else _fmt_num(diff)
        return self._save_draft(
            user_id,
            f"校准库存 {name}",
            "calibrate_stock",
            {"item_id": int(item["id"]), "target_qty": target_qty, "note": note},
            [
                "📝 【盘点库存校准预览】",
                f"• 物品：[{item['category']} · {item['code']}] {name}",
                f"• 当前账面：{_fmt_num(cur_stock)} {item['unit']} → 校准后：{_fmt_num(target_qty)} {item['unit']}（差额 {sign}）",
                f"• 说明：{note}",
            ],
        )

    def _prepare_set_low_stock_alert(self, user_id: str, args: list[str]) -> EngineReply:
        if len(args) < 2:
            return self._prompt_missing(
                user_id,
                "设预警",
                "请补充【物品编号或名称 警戒线数量(取消填没有)】，例如：P001 25",
            )
        name_or_code = args[0]
        raw_val = args[1].strip()
        new_alert: float | None = None
        if raw_val not in {"没有", "无", "取消", "关闭"}:
            try:
                new_alert = validate_non_negative_number(float(raw_val), "低库存警戒线")
            except ValueError as exc:
                return EngineReply(f"❌ {exc}" if any(w in str(exc) for w in ("负数", "有限", "范围")) else f"❌ 警戒线数量“{raw_val}”格式不对，请填非负数字（取消预警填“没有”）。")

        with self.db.connect() as conn:
            item = self._resolve_item(conn, name_or_code)
        if not item:
            return EngineReply(f"❌ 找不到名称或编号为“{name_or_code}”的物品（发【编号】可查全部简码）。")

        old_disp = "未设置" if item["low_stock_alert"] is None else f"{_fmt_num(item['low_stock_alert'])} {item['unit']}"
        new_disp = "取消预警" if new_alert is None else f"{_fmt_num(new_alert)} {item['unit']}"
        return self._save_draft(
            user_id,
            f"设预警 {item['name']}",
            "set_alert",
            {"item_id": int(item["id"]), "new_alert": new_alert},
            [
                f"📝 【低库存警报线设置预览】[{item['code']}] {item['name']}",
                f"• 当前库存：{_fmt_num(item['stock'])} {item['unit']}",
                f"• 警戒线调整：{old_disp} → {new_disp}",
            ],
        )

    def _prepare_add_item(self, user_id: str, category: str, args: list[str]) -> EngineReply:
        if len(args) < 1:
            return self._prompt_missing(
                user_id,
                f"新增{category}",
                "请补充【名称 单位 期初库存 单价(没有填没有) [自定义简码]】，例如：新物品A 箱 50 没有 A01",
            )
        name = args[0]
        unit = args[1] if len(args) >= 2 else "件"
        stock = 0.0
        if len(args) >= 3 and args[2] not in {"没有", "无"}:
            try:
                stock = validate_non_negative_number(float(args[2]), "期初库存")
            except ValueError as exc:
                return EngineReply(f"❌ {exc}" if any(w in str(exc) for w in ("负数", "有限", "范围")) else f"❌ 库存数量“{args[2]}”格式不对。")
        price: float | None = None
        if len(args) >= 4 and args[3] not in {"没有", "无"}:
            try:
                price = validate_non_negative_number(float(args[3]), "单价")
            except ValueError as exc:
                return EngineReply(f"❌ {exc}" if any(w in str(exc) for w in ("负数", "有限", "范围")) else f"❌ 单价“{args[3]}”格式不对，没有价格请填“没有”。")
        custom_code = args[4].strip() if len(args) >= 5 and args[4] not in {"没有", "无", "自动"} else ""

        with self.db.connect() as conn:
            ex = conn.execute("SELECT id, name, code FROM items WHERE UPPER(name)=UPPER(?)", (name,)).fetchone()
            if ex:
                return EngineReply(f"⚠️ 账本里已经有“{ex['name']}”（编号 {ex['code']}）了，如需入库请发：入库 {ex['code']} 数量；改价请发：改价 {ex['code']} 新价格")
            clash_by_name = conn.execute("SELECT name, code FROM items WHERE UPPER(code)=UPPER(?)", (name,)).fetchone()
            if clash_by_name:
                return EngineReply(
                    f"❌ 新增拦截：商品名称“{name}”与现有商品【{clash_by_name['name']}】的产品编号“{clash_by_name['code']}”撞车！"
                    f"请区分名称（如加上规格型号），避免日后发指令指向不明。"
                )
            if custom_code:
                ex_c = conn.execute(
                    "SELECT name, code FROM items WHERE UPPER(code)=UPPER(?) OR UPPER(name)=UPPER(?)",
                    (custom_code, custom_code),
                ).fetchone()
                if ex_c:
                    return EngineReply(
                        f"❌ 产品编号“{custom_code}”已与现有商品【{ex_c['name']}（编号 {ex_c['code']}）】的名称或编号撞车，请换一个编号或不填自动生成。"
                    )

        code_tip = custom_code if custom_code else "自动生成"
        return self._save_draft(
            user_id,
            f"新增{category} {name}",
            "add_item",
            {"category": category, "name": name, "unit": unit, "stock": stock, "price": price, "custom_code": custom_code},
            [
                f"📝 【新增{category}预览】",
                f"• 名称：{name}（单位：{unit} | 编号：{code_tip}）",
                f"• 期初库存：{_fmt_num(stock)} {unit}",
                f"• 默认单价：{'未定价(没有)' if price is None else f'¥{price:.2f}'}",
            ],
        )

    def _prepare_change_price(self, user_id: str, args: list[str]) -> EngineReply:
        if len(args) < 2:
            return self._prompt_missing(user_id, "改价", "请补充【编号或名称 新售价 [批发价]】，例如：P001 75 62")
        name_or_code = args[0]
        price: float | None = None
        if args[1] not in {"没有", "无"}:
            try:
                price = validate_non_negative_number(float(args[1]), "标准单价")
            except ValueError as exc:
                return EngineReply(f"❌ {exc}" if any(w in str(exc) for w in ("负数", "有限", "范围")) else f"❌ 价格“{args[1]}”格式不对。")
        ws_price: float | None = None
        has_ws = len(args) >= 3
        if has_ws and args[2] not in {"没有", "无"}:
            try:
                ws_price = validate_non_negative_number(float(args[2]), "批发价")
            except ValueError as exc:
                return EngineReply(f"❌ {exc}" if any(w in str(exc) for w in ("负数", "有限", "范围")) else f"❌ 批发价“{args[2]}”格式不对。")

        with self.db.connect() as conn:
            item = self._resolve_item(conn, name_or_code)
        if not item:
            return EngineReply(f"❌ 找不到名称或编号为“{name_or_code}”的物品（发【编号】可查全部简码）。")
        name = str(item["name"])

        new_ws = ws_price if has_ws else item["wholesale_price"]
        return self._save_draft(
            user_id,
            f"改价 {name}",
            "change_price",
            {
                "item_id": int(item["id"]),
                "old_price": item["price"],
                "old_ws_price": item["wholesale_price"],
                "new_price": price,
                "new_ws_price": new_ws,
            },
            [
                f"📝 【价格调整预览】[{item['code']}] {name}",
                f"• 标准单价：{_fmt_num(item['price'])} → {_fmt_num(price)}",
                f"• 批发/老客价：{_fmt_num(item['wholesale_price'])} → {_fmt_num(new_ws)}",
            ],
        )

    def _prepare_create_order(
        self,
        user_id: str,
        doc_type: str,
        args: list[str],
        raw_tail: str = "",
    ) -> EngineReply:
        cmd_word = "开单" if doc_type == "销售" else "寄样"
        body_str = (raw_tail or " ".join(args)).strip()
        if len(args) < 3 and len(body_str.split()) < 3:
            return self._prompt_missing(
                user_id,
                cmd_word,
                "请补充【客户(或直接粘贴微信姓名电话地址) 产品编号或名称 数量】，例如：老王 P001 20",
            )

        with self.db.connect() as conn:
            items_rows = [dict(r) for r in conn.execute("SELECT * FROM items").fetchall()]
            cust_rows = [dict(r) for r in conn.execute("SELECT * FROM customers").fetchall()]

        smart = parse_smart_order_command(body_str, doc_type, items_rows, cust_rows)
        if not smart.get("ok"):
            if smart.get("reason") == "too_short":
                return self._prompt_missing(
                    user_id,
                    cmd_word,
                    "请补充【客户(或收件人电话地址) 产品编号或名称 数量】，例如：老王 P001 20",
                )
            return EngineReply(str(smart.get("error") or "❌ 未能识别开单格式，请发【开单指令】查看例子。"))

        customer_name = str(smart["customer_name"])
        phone = str(smart.get("phone") or "")
        address = str(smart.get("address") or "")
        cust = smart.get("matched_customer")
        tracking_no = str(smart.get("tracking_no") or "")

        all_items_by_id = {int(r["id"]): r for r in items_rows}
        lines: list[dict[str, Any]] = []
        for entry in smart["raw_items"]:
            item_obj = entry["item"]
            disp_name = str(item_obj["name"])
            try:
                qty = _parse_positive_finite(entry["qty_token"], f"“{disp_name}”数量")
            except ValueError as exc:
                return EngineReply(f"❌ {exc}")

            override_price: float | None = None
            if doc_type == "销售" and entry.get("price_token") is not None:
                try:
                    cand_p = float(entry["price_token"])
                    override_price = validate_non_negative_number(cand_p, f"“{disp_name}”本单单价")
                except ValueError as exc:
                    return EngineReply(f"❌ {exc}")

            if doc_type == "寄样":
                unit_price = 0.0
            else:
                if override_price is not None:
                    unit_price = override_price
                elif cust and cust["price_tier"] == "批发价" and item_obj["wholesale_price"] is not None:
                    unit_price = validate_non_negative_number(float(item_obj["wholesale_price"]), f"“{disp_name}”批发价")
                elif item_obj["price"] is not None:
                    unit_price = validate_non_negative_number(float(item_obj["price"]), f"“{disp_name}”默认售价")
                else:
                    return EngineReply(
                        f"⚠️ 商品“[{item_obj['code']}] {disp_name}”在总表里填的是【没有价格】，开销售单时请在数量后面直接加上本单单价：\n"
                        f"例如：开单 {customer_name} {item_obj['code']} {_fmt_num(qty)} 50"
                    )

            line_amt = round(qty * unit_price, 2)
            if not math.isfinite(line_amt) or line_amt > MAX_ALLOWED_NUMBER:
                return EngineReply("❌ 单行金额超出允许上限，请核对数量与单价。")

            lines.append(
                {
                    "item_id": int(item_obj["id"]),
                    "item_code": str(item_obj["code"]),
                    "item_name": disp_name,
                    "unit": item_obj["unit"],
                    "qty": qty,
                    "unit_price": unit_price,
                    "line_amount": line_amt,
                }
            )

        ded_sample = self.db.get_setting("sample_deduct_stock", "否") == "是"
        if doc_type == "寄样" and ded_sample:
            needed_by_id: dict[int, float] = {}
            for ln in lines:
                iid = ln["item_id"]
                needed_by_id[iid] = round(needed_by_id.get(iid, 0.0) + float(ln["qty"]), 4)
            for iid, need_q in needed_by_id.items():
                it_row = all_items_by_id[iid]
                if float(it_row["stock"]) < need_q - 1e-9:
                    return EngineReply(
                        f"❌ 库存不足无法寄样！【{it_row['name']}】合计需 {_fmt_num(need_q)}{it_row['unit']}，"
                        f"当前库存仅 {_fmt_num(it_row['stock'])}{it_row['unit']}。"
                    )

        tot_qty = round(sum(l["qty"] for l in lines), 4)
        tot_amt = round(sum(l["line_amount"] for l in lines), 2)
        tier_tip = f"（老客户：{cust['price_tier']}）" if cust else "（新客户，确认后自动建档）"

        preview = [f"📝 【{'销售开单' if doc_type == '销售' else '免费寄样'}预览】", f"• 客户/收件人：{customer_name} {tier_tip}"]
        if phone:
            preview.append(f"• 收件电话：{phone}")
        if address:
            preview.append(f"• 收货地址：{address}")
        for l in lines:
            code_lbl = f"[{l['item_code']}] " if l.get("item_code") else ""
            if doc_type == "寄样":
                preview.append(f"  - {code_lbl}{l['item_name']}：{_fmt_num(l['qty'])} {l['unit']}（免费样品）")
            else:
                preview.append(
                    f"  - {code_lbl}{l['item_name']}：{_fmt_num(l['qty'])} {l['unit']} × ¥{l['unit_price']:.2f} = ¥{l['line_amount']:,.2f}"
                )
        if doc_type == "销售":
            preview.append(f"• 合同总金额：¥ {tot_amt:,.2f} 元（确认后生成合同PDF，登记【发货】时再扣库存）")
        else:
            ded_label = "是（仅在实际寄出时扣一次库存）" if ded_sample else "否（不扣大货库存）"
            preview.append(f"• 账目归属：单独计入《寄样台账》，销售额记 0 元 | 扣库存：{ded_label}")
            if tracking_no:
                preview.append(f"• 快递单号：{tracking_no}（确认后直接标记为已寄出）")
            else:
                preview.append("• 寄出状态：待发货（寄出后请发：发货 样xxx 快递单号）")

        return self._save_draft(
            user_id,
            f"{cmd_word} {customer_name}",
            "create_order",
            {
                "doc_type": doc_type,
                "customer_name": customer_name,
                "phone": phone,
                "address": address,
                "lines": lines,
                "total_qty": tot_qty,
                "total_amount": tot_amt,
                "tracking_no": tracking_no,
            },
            preview,
        )

    def _prepare_ship_order(self, user_id: str, args: list[str]) -> EngineReply:
        if len(args) < 1:
            return self._prompt_missing(user_id, "发货", "请补充【单号 快递单号】，例如：单001 顺丰SF123456")
        order_no = args[0]
        tracking_no = " ".join(args[1:]) if len(args) >= 2 else "线下自提/未填单号"

        with self.db.connect() as conn:
            order = conn.execute("SELECT * FROM orders WHERE order_no=?", (order_no,)).fetchone()
            if not order:
                return EngineReply(f"❌ 找不到单号“{order_no}”，请发【订单】、【待发货】或【寄样记录】核对编号。")
            if order["ship_status"] in {"已发货", "已寄出"}:
                return EngineReply(f"⚠️ {order_no} 已经是【{order['ship_status']}】状态（单号：{order['tracking_no']}），无需重复发货。")
            if order["ship_status"] == "已撤销":
                return EngineReply(f"❌ {order_no} 已撤销，不能发货。")

            lines = conn.execute("SELECT * FROM order_lines WHERE order_id=?", (order["id"],)).fetchall()
            must_deduct = (
                (order["doc_type"] == "销售" or self.db.get_setting("sample_deduct_stock", "否") == "是")
                and int(order["stock_deducted"]) == 0
            )
            if must_deduct:
                needed_by_id: dict[int, float] = {}
                for ln in lines:
                    iid = int(ln["item_id"])
                    needed_by_id[iid] = round(needed_by_id.get(iid, 0.0) + float(ln["qty"]), 4)
                for iid, need_q in needed_by_id.items():
                    it = conn.execute("SELECT name, stock, unit FROM items WHERE id=?", (iid,)).fetchone()
                    if float(it["stock"]) < need_q - 1e-9:
                        return EngineReply(
                            f"❌ 库存不足无法发货！【{it['name']}】本单合计需发 {_fmt_num(need_q)}{it['unit']}，"
                            f"但当前库存仅 {_fmt_num(it['stock'])}{it['unit']}（整单未发货）。"
                        )

        return self._save_draft(
            user_id,
            f"发货 {order_no}",
            "ship_order",
            {"order_id": int(order["id"]), "order_no": order_no, "tracking_no": tracking_no},
            [
                f"📝 【发货出库预览】{order_no}",
                f"• 客户：{order['customer_name']}",
                f"• 快递/物流：{tracking_no}",
                "• 明细：" + "、".join(f"{l['item_name']} {_fmt_num(l['qty'])}{l['unit']}" for l in lines),
            ],
        )

    def _prepare_payment(self, user_id: str, args: list[str]) -> EngineReply:
        if len(args) < 1:
            return self._prompt_missing(user_id, "收款", "请补充【订单号 收款金额】，例如：单001 680")
        order_no = args[0]
        with self.db.connect() as conn:
            order = conn.execute("SELECT * FROM orders WHERE order_no=?", (order_no,)).fetchone()
        if not order or order["doc_type"] != "销售":
            return EngineReply(f"❌ 找不到销售订单“{order_no}”。")
        if order["ship_status"] == "已撤销":
            return EngineReply(f"❌ {order_no} 已撤销，严禁登记收款。")

        remain = round(float(order["total_amount"]) - float(order["paid_amount"]), 2)
        if remain <= 0.009:
            return EngineReply(f"✅ {order_no} 已经收清全部货款（¥{float(order['total_amount']):,.2f}），不可重复超额收款。")

        if len(args) >= 2:
            try:
                amt = round(_parse_positive_finite(args[1], "收款金额"), 2)
            except ValueError as exc:
                return EngineReply(f"❌ {exc}")
            if amt > remain + 0.009:
                return EngineReply(
                    f"❌ 超额收款拦截！【{order_no}】订单总额 ¥{float(order['total_amount']):,.2f}，"
                    f"已收 ¥{float(order['paid_amount']):,.2f}，当前最多待收 ¥{remain:,.2f}（你输入了 ¥{amt:,.2f}）。请核对金额或分单登记！"
                )
        else:
            amt = remain

        new_paid = round(float(order["paid_amount"]) + amt, 2)
        status_after = "已收清" if new_paid >= float(order["total_amount"]) - 0.009 else "部分收款"
        return self._save_draft(
            user_id,
            f"收款 {order_no}",
            "payment",
            {"order_id": int(order["id"]), "order_no": order_no, "amount": amt},
            [
                f"📝 【收款登记预览】{order_no}",
                f"• 客户：{order['customer_name']}",
                f"• 订单总额：¥{float(order['total_amount']):,.2f} | 之前已收：¥{float(order['paid_amount']):,.2f}",
                f"• 本次收款：¥{amt:,.2f} → 状态变为【{status_after}】",
            ],
        )

    def _prepare_invoice(self, user_id: str, args: list[str]) -> EngineReply:
        if len(args) < 1:
            return self._prompt_missing(user_id, "开票", "请补充【订单号 发票号(可填已开)】，例如：单001 26330088")
        order_no = args[0]
        inv_no = args[1] if len(args) >= 2 else "已开票"
        with self.db.connect() as conn:
            order = conn.execute("SELECT * FROM orders WHERE order_no=?", (order_no,)).fetchone()
        if not order or order["doc_type"] != "销售":
            return EngineReply(f"❌ 找不到销售订单“{order_no}”。")
        if order["ship_status"] == "已撤销":
            return EngineReply(f"❌ {order_no} 已撤销，严禁登记开票！")
        if order["invoice_status"] == "已开票":
            return EngineReply(f"⚠️ {order_no} 已登记过开票（票号：{order['invoice_no']}）。")

        return self._save_draft(
            user_id,
            f"开票登记 {order_no}",
            "invoice",
            {"order_id": int(order["id"]), "order_no": order_no, "invoice_no": inv_no},
            [
                f"📝 【发票登记预览】{order_no}",
                f"• 客户：{order['customer_name']} | 金额：¥{float(order['total_amount']):,.2f}",
                f"• 登记发票号：{inv_no}",
            ],
        )

    def _prepare_undo(self, user_id: str, arg: str = "", is_local_admin: bool = False) -> EngineReply:
        with self.db.connect() as conn:
            target = None
            if arg:
                clean_id = arg.lstrip("#")
                if not clean_id.isdigit():
                    return EngineReply("❌ 指定撤销编号格式不对，请发：撤销  或  撤销 #编号（如：撤销 #3）")
                target = conn.execute(
                    "SELECT * FROM undo_log WHERE id=? AND is_undone=0", (int(clean_id),)
                ).fetchone()
                if not target:
                    return EngineReply(f"❌ 未找到编号 #{clean_id} 的可撤销记录（可能不存在或已被撤销）。")
                # 严格基于已验证通道 (is_local_admin) 判定跨人权限，绝不凭 user_id 字符串（如企微成员名叫 "boss"）混权！
                if target["user_id"] != user_id and not is_local_admin:
                    return EngineReply(
                        f"❌ 权限保护：记录 #{clean_id}（{target['summary']}）由【{target['user_id']}】操作，"
                        f"为防多人冲错账，仅允许原操作人本人或在电脑本机管理工作台执行跨人撤销！"
                    )
            else:
                target = conn.execute(
                    "SELECT * FROM undo_log WHERE is_undone=0 AND user_id=? ORDER BY id DESC LIMIT 1",
                    (user_id,),
                ).fetchone()
                if not target:
                    if is_local_admin:
                        other_recent = conn.execute(
                            "SELECT * FROM undo_log WHERE is_undone=0 ORDER BY id DESC LIMIT 5"
                        ).fetchall()
                        if other_recent:
                            lines = ["⚠️ 本机管理台当前无最近操作记录；可指定 #编号 撤销以下其他经办人记录："]
                            for r in other_recent:
                                lines.append(f"  • #{r['id']} [{r['user_id']}] {r['summary']}（{r['created_at']}）")
                            lines.append(f"发：撤销 #{other_recent[0]['id']}")
                            return EngineReply("\n".join(lines))
                    return EngineReply("📭 你本人当前没有可撤销的操作记录。")

        ref_disp = f" | 单号/对象：{target['ref_no']}" if target["ref_no"] else ""
        return self._save_draft(
            user_id,
            f"撤销 #{target['id']} {target['summary']}",
            "undo_target",
            {"undo_id": int(target["id"])},
            [
                "⏪ 【撤销操作确认】",
                f"• 记录编号：#{target['id']}（原操作人：{target['user_id']}{ref_disp}）",
                f"• 操作内容：{target['summary']}",
                f"• 操作时间：{target['created_at']}",
            ],
        )

    # =========================================================================
    # 确认草稿后的严格原子执行
    # =========================================================================
    def _commit_msg_and_clear_session(
        self,
        conn: sqlite3.Connection,
        user_id: str,
        wecom_msg_id: str,
        reply_text: str,
        committed_flag: dict[str, bool],
    ) -> None:
        self.db.set_session(user_id, "idle", {}, conn=conn)
        if wecom_msg_id:
            self.db.complete_wecom_msg_claim(
                wecom_msg_id,
                reply_text,
                claim_token=self._active_claim_token(),
                conn=conn,
            )
            committed_flag["done"] = True

    def _execute_confirmed_draft(
        self,
        user_id: str,
        state: dict[str, Any],
        is_local_admin: bool = False,
        wecom_msg_id: str = "",
        wecom_push_enabled: bool = False,
        committed_flag: dict[str, bool] | None = None,
    ) -> EngineReply:
        cflag = committed_flag if committed_flag is not None else {"done": False}
        action = state["action"]
        p = state["payload"]
        ts = now_str()

        if action == "stock_move":
            with self.db.transaction() as conn:
                it = conn.execute("SELECT * FROM items WHERE id=?", (p["item_id"],)).fetchone()
                if not it:
                    raise BusinessAbortError("❌ 该物料已不存在，操作已取消。")
                before = float(it["stock"])
                qty = float(p["qty"])
                if p["direction"] == "出库" and before < qty - 1e-9:
                    raise BusinessAbortError(f"❌ 库存不足（{it['name']} 当前仅剩 {_fmt_num(before)} {it['unit']}），出库已回滚取消。")
                after = round(before + qty if p["direction"] == "入库" else before - qty, 4)
                old_price = it["price"]
                new_price = p["unit_price"] if p["unit_price"] is not None else old_price
                conn.execute(
                    "UPDATE items SET stock=?, price=?, updated_at=? WHERE id=?",
                    (after, new_price, ts, it["id"]),
                )
                cur = conn.execute(
                    """
                    INSERT INTO stock_movements(item_id, item_name, category, unit, direction, qty,
                        before_stock, after_stock, unit_price, ref_type, operator_id, note, created_at)
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, '手动', ?, ?, ?)
                    """,
                    (it["id"], it["name"], it["category"], it["unit"], p["direction"], qty, before, after, p["unit_price"], user_id, p["note"], ts),
                )
                mov_id = int(cur.lastrowid)
                summary = f"{p['direction']} {it['name']} {_fmt_num(qty)}{it['unit']}"
                conn.execute(
                    """
                    INSERT INTO undo_log(user_id, ref_no, action_type, summary, payload_json, created_at)
                    VALUES (?, ?, 'stock_move', ?, ?, ?)
                    """,
                    (
                        user_id,
                        it["name"],
                        summary,
                        json.dumps({
                            "item_id": it["id"],
                            "mov_id": mov_id,
                            "price_changed": p["unit_price"] is not None,
                            "set_price": new_price,
                            "old_price": old_price,
                        }),
                        ts,
                    ),
                )
                low_warn = self._build_low_stock_tail(conn, [int(it["id"])]) if p["direction"] == "出库" else ""
                base_msg = f"✅ 已完成：{summary}，当前结余 {_fmt_num(after)} {it['unit']}。{low_warn}"
                self._commit_msg_and_clear_session(conn, user_id, wecom_msg_id, base_msg, cflag)
            tail = self._sync_note()
            return EngineReply(base_msg + tail)

        if action == "calibrate_stock":
            with self.db.transaction() as conn:
                it = conn.execute("SELECT * FROM items WHERE id=?", (p["item_id"],)).fetchone()
                if not it:
                    raise BusinessAbortError("❌ 该物料不存在。")
                before = float(it["stock"])
                target_qty = float(p["target_qty"])
                diff = round(target_qty - before, 4)
                if abs(diff) < 1e-9:
                    raise BusinessAbortError(f"⚠️ 【{it['name']}】库存已是 {_fmt_num(before)}，未重复校准。")
                conn.execute("UPDATE items SET stock=?, updated_at=? WHERE id=?", (target_qty, ts, it["id"]))
                cur = conn.execute(
                    """
                    INSERT INTO stock_movements(item_id, item_name, category, unit, direction, qty,
                        before_stock, after_stock, ref_type, operator_id, note, created_at)
                    VALUES (?, ?, ?, ?, '盘点校准', ?, ?, ?, '盘点校准', ?, ?, ?)
                    """,
                    (it["id"], it["name"], it["category"], it["unit"], abs(diff), before, target_qty, user_id, p["note"], ts),
                )
                mov_id = int(cur.lastrowid)
                summary = f"校准库存 {it['name']} ({_fmt_num(before)}→{_fmt_num(target_qty)}{it['unit']})"
                conn.execute(
                    """
                    INSERT INTO undo_log(user_id, ref_no, action_type, summary, payload_json, created_at)
                    VALUES (?, ?, 'calibrate_stock', ?, ?, ?)
                    """,
                    (user_id, it["name"], summary, json.dumps({"item_id": it["id"], "mov_id": mov_id, "delta": diff}), ts),
                )
                low_warn = self._build_low_stock_tail(conn, [int(it["id"])])
                base_msg = f"✅ {summary} 已入账！{low_warn}"
                self._commit_msg_and_clear_session(conn, user_id, wecom_msg_id, base_msg, cflag)
            tail = self._sync_note()
            return EngineReply(base_msg + tail)

        if action == "set_alert":
            with self.db.transaction() as conn:
                it = conn.execute("SELECT * FROM items WHERE id=?", (p["item_id"],)).fetchone()
                if not it:
                    raise BusinessAbortError("❌ 找不到该物品。")
                old_alert = it["low_stock_alert"]
                new_alert = p["new_alert"]
                conn.execute(
                    "UPDATE items SET low_stock_alert=?, updated_at=? WHERE id=?",
                    (new_alert, ts, it["id"]),
                )
                new_lbl = "取消预警" if new_alert is None else f"{_fmt_num(new_alert)}{it['unit']}"
                summary = f"设预警 {it['name']} → {new_lbl}"
                conn.execute(
                    """
                    INSERT INTO undo_log(user_id, ref_no, action_type, summary, payload_json, created_at)
                    VALUES (?, ?, 'set_alert', ?, ?, ?)
                    """,
                    (
                        user_id,
                        it["name"],
                        summary,
                        json.dumps({"item_id": int(it["id"]), "old_alert": old_alert, "new_alert": new_alert}),
                        ts,
                    ),
                )
                low_warn = self._build_low_stock_tail(conn, [int(it["id"])])
                base_msg = f"✅ 已将【[{it['code']}] {it['name']}】低库存警报线设为：{new_lbl}。{low_warn}"
                self._commit_msg_and_clear_session(conn, user_id, wecom_msg_id, base_msg, cflag)
            tail = self._sync_note()
            return EngineReply(base_msg + tail)

        if action == "add_item":
            with self.db.transaction() as conn:
                ex = conn.execute("SELECT id, name FROM items WHERE UPPER(name)=UPPER(?)", (p["name"],)).fetchone()
                if ex:
                    raise BusinessAbortError(f"⚠️ 物料“{ex['name']}”已存在，未重复创建。")
                clash_nm = conn.execute("SELECT name, code FROM items WHERE UPPER(code)=UPPER(?)", (p["name"],)).fetchone()
                if clash_nm:
                    raise BusinessAbortError(
                        f"❌ 商品名称“{p['name']}”与现有商品【{clash_nm['name']}】的编号“{clash_nm['code']}”撞车，已中止创建。"
                    )
                want_code = str(p.get("custom_code") or "").strip()
                if want_code:
                    if conn.execute(
                        "SELECT 1 FROM items WHERE UPPER(code)=UPPER(?) OR UPPER(name)=UPPER(?)",
                        (want_code, want_code),
                    ).fetchone():
                        raise BusinessAbortError(f"❌ 产品编号“{want_code}”已与现有商品名称或编号撞车，请更换编号。")
                    code = want_code
                else:
                    prefix = "M" if p["category"] == "原料" else "P"
                    seq = int(conn.execute("SELECT COUNT(*) AS c FROM items WHERE category=?", (p["category"],)).fetchone()["c"]) + 1
                    code = f"{prefix}{seq:03d}"
                    while (
                        code.upper() == str(p["name"]).strip().upper()
                        or conn.execute(
                            "SELECT 1 FROM items WHERE UPPER(code)=UPPER(?) OR UPPER(name)=UPPER(?)",
                            (code, code),
                        ).fetchone()
                    ):
                        seq += 1
                        code = f"{prefix}{seq:03d}"
                cur = conn.execute(
                    """
                    INSERT INTO items(code, category, name, unit, stock, price, updated_at)
                    VALUES (?, ?, ?, ?, ?, ?, ?)
                    """,
                    (code, p["category"], p["name"], p["unit"], p["stock"], p["price"], ts),
                )
                item_id = int(cur.lastrowid)
                mov_id = None
                if p["stock"] > 0:
                    mc = conn.execute(
                        """
                        INSERT INTO stock_movements(item_id, item_name, category, unit, direction, qty,
                            before_stock, after_stock, unit_price, ref_type, operator_id, note, created_at)
                        VALUES (?, ?, ?, ?, '入库', ?, 0, ?, ?, '手动', ?, '新增物料期初库存', ?)
                        """,
                        (item_id, p["name"], p["category"], p["unit"], p["stock"], p["stock"], p["price"], user_id, ts),
                    )
                    mov_id = int(mc.lastrowid)
                summary = f"新增{p['category']} {p['name']} ({code})"
                conn.execute(
                    """
                    INSERT INTO undo_log(user_id, ref_no, action_type, summary, payload_json, created_at)
                    VALUES (?, ?, 'add_item', ?, ?, ?)
                    """,
                    (user_id, p["name"], summary, json.dumps({"item_id": item_id, "mov_id": mov_id}), ts),
                )
                base_msg = f"✅ 已新增[{p['category']}] {p['name']}（编号 {code}），库存 {_fmt_num(p['stock'])} {p['unit']}。"
                self._commit_msg_and_clear_session(conn, user_id, wecom_msg_id, base_msg, cflag)
            tail = self._sync_note()
            return EngineReply(base_msg + tail)

        if action == "change_price":
            with self.db.transaction() as conn:
                it = conn.execute("SELECT * FROM items WHERE id=?", (p["item_id"],)).fetchone()
                if not it:
                    raise BusinessAbortError("❌ 找不到该物品。")
                actual_old_price = it["price"]
                actual_old_ws = it["wholesale_price"]
                conn.execute(
                    "UPDATE items SET price=?, wholesale_price=?, updated_at=? WHERE id=?",
                    (p["new_price"], p["new_ws_price"], ts, p["item_id"]),
                )
                summary = f"改价 {it['name']} → {_fmt_num(p['new_price'])}"
                conn.execute(
                    """
                    INSERT INTO undo_log(user_id, ref_no, action_type, summary, payload_json, created_at)
                    VALUES (?, ?, 'change_price', ?, ?, ?)
                    """,
                    (
                        user_id,
                        it["name"],
                        summary,
                        json.dumps({
                            "item_id": p["item_id"],
                            "old_price": actual_old_price,
                            "old_ws_price": actual_old_ws,
                            "new_price": p["new_price"],
                            "new_ws_price": p["new_ws_price"],
                        }),
                        ts,
                    ),
                )
                base_msg = f"✅ 已更新【{it['name']}】价格为 {_fmt_num(p['new_price'])}。"
                self._commit_msg_and_clear_session(conn, user_id, wecom_msg_id, base_msg, cflag)
            tail = self._sync_note()
            return EngineReply(base_msg + tail)

        if action == "create_order":
            doc_type = p["doc_type"]
            is_sample = doc_type == "寄样"
            ded_sample = self.db.get_setting("sample_deduct_stock", "否") == "是"
            ship_now = bool(is_sample and p.get("tracking_no"))
            deduct_now = bool(ship_now and ded_sample)
            push_queued = False

            with self.db.transaction() as conn:
                if deduct_now:
                    needed_by_id: dict[int, float] = {}
                    for ln in p["lines"]:
                        iid = int(ln["item_id"])
                        needed_by_id[iid] = round(needed_by_id.get(iid, 0.0) + float(ln["qty"]), 4)
                    for iid, need_q in needed_by_id.items():
                        it_chk = conn.execute("SELECT name, stock, unit FROM items WHERE id=?", (iid,)).fetchone()
                        if float(it_chk["stock"]) < need_q - 1e-9:
                            raise BusinessAbortError(
                                f"❌ 库存不足！【{it_chk['name']}】需 {_fmt_num(need_q)}{it_chk['unit']}，"
                                f"当前仅剩 {_fmt_num(it_chk['stock'])}{it_chk['unit']}，整单已取消。"
                            )

                in_phone = str(p.get("phone") or "").strip()
                in_addr = str(p.get("address") or "").strip()
                cust = conn.execute("SELECT * FROM customers WHERE name=?", (p["customer_name"],)).fetchone()
                if not cust:
                    c_seq = int(conn.execute("SELECT COUNT(*) AS c FROM customers").fetchone()["c"]) + 1
                    while conn.execute("SELECT 1 FROM customers WHERE code=?", (f"C{c_seq:03d}",)).fetchone():
                        c_seq += 1
                    cur_c = conn.execute(
                        "INSERT INTO customers(code, name, phone, address, created_at) VALUES (?, ?, ?, ?, ?)",
                        (f"C{c_seq:03d}", p["customer_name"], in_phone, in_addr, ts),
                    )
                    cust_id = int(cur_c.lastrowid)
                    phone, addr = in_phone, in_addr
                else:
                    cust_id = int(cust["id"])
                    phone = in_phone or str(cust["phone"] or "")
                    addr = in_addr or str(cust["address"] or "")
                    if (in_phone and not cust["phone"]) or (in_addr and not cust["address"]):
                        conn.execute(
                            "UPDATE customers SET phone=?, address=? WHERE id=?",
                            (phone, addr, cust_id),
                        )

                o_cnt = int(conn.execute("SELECT COUNT(*) AS c FROM orders WHERE doc_type=?", (doc_type,)).fetchone()["c"]) + 1
                prefix = "样" if is_sample else "单"
                order_no = f"{prefix}{o_cnt:03d}"
                while conn.execute("SELECT 1 FROM orders WHERE order_no=?", (order_no,)).fetchone():
                    o_cnt += 1
                    order_no = f"{prefix}{o_cnt:03d}"

                ship_st = "已寄出" if ship_now else "待发货"
                pay_st = "免收(寄样)" if is_sample else "未收款"
                inv_st = "无需开票(寄样)" if is_sample else "未开票"
                canon_pdf = canonical_order_pdf_name(order_no, p["customer_name"], doc_type)
                expected_pdf_path = self._order_pdf_target_path(doc_type, canon_pdf)

                # 先标记 pdf_dirty=1 与初始 pdf_version=1，事务外 PDF 经版本号校验落盘后才清 0！
                cur_o = conn.execute(
                    """
                    INSERT INTO orders(order_no, doc_type, customer_id, customer_name, phone, address,
                        total_qty, total_amount, paid_amount, payment_status, invoice_status,
                        ship_status, stock_deducted, pdf_dirty, pdf_version, tracking_no, contract_pdf, operator_id, created_at, shipped_at)
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?, 0, ?, ?, ?, ?, 1, 1, ?, ?, ?, ?, ?)
                    """,
                    (
                        order_no, doc_type, cust_id, p["customer_name"], phone, addr,
                        p["total_qty"], p["total_amount"], pay_st, inv_st,
                        ship_st, 1 if deduct_now else 0, p.get("tracking_no", ""), canon_pdf, user_id,
                        ts, ts if ship_now else "",
                    ),
                )
                order_id = int(cur_o.lastrowid)

                mov_ids: list[int] = []
                for ln in p["lines"]:
                    conn.execute(
                        """
                        INSERT INTO order_lines(order_id, item_id, item_name, unit, qty, unit_price, line_amount)
                        VALUES (?, ?, ?, ?, ?, ?, ?)
                        """,
                        (order_id, ln["item_id"], ln["item_name"], ln["unit"], ln["qty"], ln["unit_price"], ln["line_amount"]),
                    )
                    if deduct_now:
                        it = conn.execute("SELECT * FROM items WHERE id=?", (ln["item_id"],)).fetchone()
                        bf = float(it["stock"])
                        af = round(bf - float(ln["qty"]), 4)
                        conn.execute("UPDATE items SET stock=?, updated_at=? WHERE id=?", (af, ts, it["id"]))
                        mc = conn.execute(
                            """
                            INSERT INTO stock_movements(item_id, item_name, category, unit, direction, qty,
                                before_stock, after_stock, ref_type, ref_no, operator_id, note, created_at)
                            VALUES (?, ?, ?, ?, '出库', ?, ?, ?, '寄样', ?, ?, '寄样寄出扣库存', ?)
                            """,
                            (it["id"], it["name"], it["category"], it["unit"], ln["qty"], bf, af, order_no, user_id, ts),
                        )
                        mov_ids.append(int(mc.lastrowid))

                summary = f"{'寄样' if is_sample else '开单'} {order_no} ({p['customer_name']})"
                conn.execute(
                    """
                    INSERT INTO undo_log(user_id, ref_no, action_type, summary, payload_json, created_at)
                    VALUES (?, ?, 'create_order', ?, ?, ?)
                    """,
                    (
                        user_id,
                        order_no,
                        summary,
                        json.dumps({"order_id": order_id, "order_no": order_no, "mov_ids": mov_ids, "initial_ship_status": ship_st}),
                        ts,
                    ),
                )

                # 若来自企业微信且开启主动推送，在同一个写账事务内持久化待推记录（防进程中断漏推！）
                push_note = ""
                if wecom_msg_id:
                    if wecom_push_enabled:
                        raw_touser = str(self._active_wecom_ctx().get("raw_touser") or "")
                        self.db.enqueue_wecom_push(user_id, expected_pdf_path, touser=raw_touser, conn=conn)
                        push_queued = True
                        push_note = "\n📲 单据 PDF 推送任务已持久入队（可发【推送状态】核对企微接口是否已接受）。"
                    else:
                        push_note = "\n📁 单据 PDF 已保存在电脑本地账本文件夹（未配置应用 Secret/AgentId，不自动推送至手机）。"

                low_warn_ord = (
                    self._build_low_stock_tail(conn, [int(ln["item_id"]) for ln in p["lines"]])
                    if deduct_now
                    else ""
                )
                if is_sample:
                    ship_tip = "" if ship_now else f"\n🚚 实际寄出后请发：发货 {order_no} 快递单号"
                    base_msg = f"✅ 寄样单【{order_no}】已建好并记入《寄样台账》（状态：{ship_st}）！\n📄 样品单 PDF：{canon_pdf}{ship_tip}{push_note}{low_warn_ord}"
                else:
                    base_msg = (
                        f"✅ 销售订单【{order_no}】已创建，总额 ¥{p['total_amount']:,.2f}！\n"
                        f"📄 合同 PDF：{canon_pdf}\n"
                        f"🚚 实际发出后请发：发货 {order_no} 快递单号{push_note}{low_warn_ord}"
                    )
                self._commit_msg_and_clear_session(conn, user_id, wecom_msg_id, base_msg, cflag)

            pdf_path, pdf_warn = self._render_single_order_pdf_safe(order_id)
            tail = self._sync_note()
            files_out = [pdf_path] if pdf_path else []
            return EngineReply(base_msg + pdf_warn + tail, files=files_out, push_queued=push_queued)

        if action == "ship_order":
            with self.db.transaction() as conn:
                order = conn.execute("SELECT * FROM orders WHERE id=?", (p["order_id"],)).fetchone()
                if not order:
                    raise BusinessAbortError("❌ 订单不存在。")
                if order["ship_status"] != "待发货":
                    raise BusinessAbortError(
                        f"⚠️ 【{order['order_no']}】当前状态已是“{order['ship_status']}”（可能刚被其他人确认发货或已撤销），未重复扣库！"
                    )

                lines = conn.execute("SELECT * FROM order_lines WHERE order_id=? ORDER BY id", (order["id"],)).fetchall()
                is_sample = order["doc_type"] == "寄样"
                must_deduct = (
                    ((not is_sample) or (self.db.get_setting("sample_deduct_stock", "否") == "是"))
                    and int(order["stock_deducted"]) == 0
                )

                if must_deduct:
                    needed_by_id: dict[int, float] = {}
                    for ln in lines:
                        iid = int(ln["item_id"])
                        needed_by_id[iid] = round(needed_by_id.get(iid, 0.0) + float(ln["qty"]), 4)
                    for iid, need_q in needed_by_id.items():
                        it = conn.execute("SELECT name, stock, unit FROM items WHERE id=?", (iid,)).fetchone()
                        if float(it["stock"]) < need_q - 1e-9:
                            raise BusinessAbortError(
                                f"❌ 发货已整单回滚中止！【{it['name']}】合计需发 {_fmt_num(need_q)}{it['unit']}，"
                                f"当前仅剩 {_fmt_num(it['stock'])}{it['unit']}（未扣减任何商品库存）。"
                            )

                new_st = "已寄出" if is_sample else "已发货"
                new_ded = 1 if (must_deduct or int(order["stock_deducted"]) == 1) else 0
                # 同时置 pdf_dirty=1 且推进 pdf_version+1，确保慢开单 PDF 绝无法覆盖本次发货 PDF！
                upd = conn.execute(
                    """
                    UPDATE orders
                    SET ship_status=?, stock_deducted=?, pdf_dirty=1, pdf_version=COALESCE(pdf_version, 1)+1, tracking_no=?, shipped_at=?
                    WHERE id=? AND ship_status='待发货'
                    """,
                    (new_st, new_ded, p["tracking_no"], ts, order["id"]),
                )
                if upd.rowcount != 1:
                    raise BusinessAbortError(f"⚠️ 【{order['order_no']}】已被并发处理，未重复执行。")

                mov_ids = []
                if must_deduct:
                    ref_type = "寄样" if is_sample else "订单发货"
                    for ln in lines:
                        it = conn.execute("SELECT * FROM items WHERE id=?", (ln["item_id"],)).fetchone()
                        bf = float(it["stock"])
                        af = round(bf - float(ln["qty"]), 4)
                        conn.execute("UPDATE items SET stock=?, updated_at=? WHERE id=?", (af, ts, it["id"]))
                        mc = conn.execute(
                            """
                            INSERT INTO stock_movements(item_id, item_name, category, unit, direction, qty,
                                before_stock, after_stock, unit_price, ref_type, ref_no, operator_id, note, created_at)
                            VALUES (?, ?, ?, ?, '出库', ?, ?, ?, ?, ?, ?, ?, ?, ?)
                            """,
                            (it["id"], it["name"], it["category"], it["unit"], ln["qty"], bf, af, ln["unit_price"], ref_type, order["order_no"], user_id, p["tracking_no"], ts),
                        )
                        mov_ids.append(int(mc.lastrowid))

                summary = f"发货 {order['order_no']} ({p['tracking_no']})"
                conn.execute(
                    """
                    INSERT INTO undo_log(user_id, ref_no, action_type, summary, payload_json, created_at)
                    VALUES (?, ?, 'ship_order', ?, ?, ?)
                    """,
                    (user_id, order["order_no"], summary, json.dumps({"order_id": int(order["id"]), "mov_ids": mov_ids, "deducted_here": must_deduct}), ts),
                )
                low_warn_ship = (
                    self._build_low_stock_tail(conn, [int(ln["item_id"]) for ln in lines])
                    if must_deduct
                    else ""
                )
                base_msg = f"✅ 【{p['order_no']}】已登记{new_st}（{p['tracking_no']}），库存与台账已同步更新！{low_warn_ship}"
                self._commit_msg_and_clear_session(conn, user_id, wecom_msg_id, base_msg, cflag)

            _, pdf_warn = self._render_single_order_pdf_safe(int(order["id"]))
            tail = self._sync_note()
            return EngineReply(base_msg + pdf_warn + tail)

        if action == "payment":
            with self.db.transaction() as conn:
                order = conn.execute("SELECT * FROM orders WHERE id=?", (p["order_id"],)).fetchone()
                if not order or order["ship_status"] == "已撤销":
                    raise BusinessAbortError(f"❌ 【{p['order_no']}】不存在或已被撤销，无法登记收款。")

                valid_paid = float(
                    conn.execute(
                        "SELECT COALESCE(SUM(amount), 0) AS s FROM finance_records WHERE order_id=? AND record_type='收款' AND is_reversed=0",
                        (order["id"],),
                    ).fetchone()["s"]
                )
                remain = round(float(order["total_amount"]) - valid_paid, 2)
                amt = round(float(p["amount"]), 2)
                if amt > remain + 0.009:
                    raise BusinessAbortError(
                        f"❌ 收款超额已拦截！【{order['order_no']}】当前最新待收余额仅为 ¥{max(remain, 0.0):,.2f}（本次试图登记 ¥{amt:,.2f}）。"
                    )

                fc = conn.execute(
                    """
                    INSERT INTO finance_records(order_id, order_no, customer_name, record_type, amount, operator_id, created_at)
                    VALUES (?, ?, ?, '收款', ?, ?, ?)
                    """,
                    (order["id"], order["order_no"], order["customer_name"], amt, user_id, ts),
                )
                fin_id = int(fc.lastrowid)
                new_paid = round(valid_paid + amt, 2)
                new_status = "已收清" if new_paid >= float(order["total_amount"]) - 0.009 else "部分收款"
                conn.execute(
                    "UPDATE orders SET paid_amount=?, payment_status=? WHERE id=?",
                    (new_paid, new_status, order["id"]),
                )
                summary = f"收款 {order['order_no']} ¥{amt:,.2f}"
                conn.execute(
                    """
                    INSERT INTO undo_log(user_id, ref_no, action_type, summary, payload_json, created_at)
                    VALUES (?, ?, 'payment', ?, ?, ?)
                    """,
                    (user_id, order["order_no"], summary, json.dumps({"order_id": order["id"], "fin_id": fin_id, "amount": amt}), ts),
                )
                base_msg = f"✅ 已登记【{p['order_no']}】收款 ¥{amt:,.2f}，当前已收 ¥{new_paid:,.2f}（{new_status}）。"
                self._commit_msg_and_clear_session(conn, user_id, wecom_msg_id, base_msg, cflag)
            tail = self._sync_note()
            return EngineReply(base_msg + tail)

        if action == "invoice":
            with self.db.transaction() as conn:
                order = conn.execute("SELECT * FROM orders WHERE id=?", (p["order_id"],)).fetchone()
                if not order or order["ship_status"] == "已撤销":
                    raise BusinessAbortError(f"❌ 【{p['order_no']}】不存在或已撤销，严禁登记开票！")
                if order["invoice_status"] == "已开票":
                    raise BusinessAbortError(f"⚠️ 【{p['order_no']}】已登记过开票（票号：{order['invoice_no']}），未重复登记。")

                fc = conn.execute(
                    """
                    INSERT INTO finance_records(order_id, order_no, customer_name, record_type, amount, invoice_no, operator_id, created_at)
                    VALUES (?, ?, ?, '开票', ?, ?, ?, ?)
                    """,
                    (order["id"], order["order_no"], order["customer_name"], order["total_amount"], p["invoice_no"], user_id, ts),
                )
                conn.execute(
                    "UPDATE orders SET invoice_status='已开票', invoice_no=? WHERE id=?",
                    (p["invoice_no"], order["id"]),
                )
                summary = f"开票登记 {order['order_no']} ({p['invoice_no']})"
                conn.execute(
                    """
                    INSERT INTO undo_log(user_id, ref_no, action_type, summary, payload_json, created_at)
                    VALUES (?, ?, 'invoice', ?, ?, ?)
                    """,
                    (user_id, order["order_no"], summary, json.dumps({"order_id": order["id"], "fin_id": int(fc.lastrowid)}), ts),
                )
                base_msg = f"✅ 已登记【{p['order_no']}】开具发票（票号：{p['invoice_no']}）。"
                self._commit_msg_and_clear_session(conn, user_id, wecom_msg_id, base_msg, cflag)
            tail = self._sync_note()
            return EngineReply(base_msg + tail)

        if action == "undo_target":
            return self._execute_undo(
                user_id,
                int(p["undo_id"]),
                is_local_admin=is_local_admin,
                wecom_msg_id=wecom_msg_id,
                committed_flag=cflag,
            )

        self._clear_session_guarded(user_id, finalize_reply="❌ 未知草稿类型，已取消。")
        return EngineReply("❌ 未知草稿类型，已取消。")

    def _execute_undo(
        self,
        user_id: str,
        undo_id: int,
        is_local_admin: bool = False,
        wecom_msg_id: str = "",
        committed_flag: dict[str, bool] | None = None,
    ) -> EngineReply:
        cflag = committed_flag if committed_flag is not None else {"done": False}
        ts = now_str()
        order_id_for_pdf: int | None = None

        with self.db.transaction() as conn:
            u = conn.execute("SELECT * FROM undo_log WHERE id=? AND is_undone=0", (undo_id,)).fetchone()
            if not u:
                raise BusinessAbortError(f"⚠️ 记录 #{undo_id} 已被撤销过，未重复执行。")
            if u["user_id"] != user_id and not is_local_admin:
                raise BusinessAbortError(
                    f"❌ 权限保护：记录 #{undo_id} 由【{u['user_id']}】操作，仅允许原操作人本人或本机管理工作台执行撤销！"
                )
            atype = u["action_type"]
            pl = json.loads(u["payload_json"])

            def _reverse_movements(mov_ids: list[int], reason: str) -> None:
                for mid in mov_ids:
                    m = conn.execute("SELECT * FROM stock_movements WHERE id=?", (mid,)).fetchone()
                    if not m or m["is_reversed"]:
                        continue
                    it = conn.execute("SELECT * FROM items WHERE id=?", (m["item_id"],)).fetchone()
                    bf = float(it["stock"])
                    if m["direction"] == "入库":
                        delta = -float(m["qty"])
                    elif m["direction"] == "出库":
                        delta = float(m["qty"])
                    else:
                        delta = -float(pl.get("delta", 0.0))
                    af = round(bf + delta, 4)
                    if af < -1e-9:
                        raise BusinessAbortError(
                            f"❌ 无法撤销！【{it['name']}】该批库存后续已被领用或发出，当前剩余 {_fmt_num(bf)} {it['unit']} 不足以冲回。"
                        )
                    conn.execute("UPDATE items SET stock=?, updated_at=? WHERE id=?", (max(af, 0.0), ts, it["id"]))
                    conn.execute("UPDATE stock_movements SET is_reversed=1 WHERE id=?", (mid,))
                    conn.execute(
                        """
                        INSERT INTO stock_movements(item_id, item_name, category, unit, direction, qty,
                            before_stock, after_stock, ref_type, ref_no, operator_id, note, created_at)
                        VALUES (?, ?, ?, ?, '冲正', ?, ?, ?, '撤销冲正', ?, ?, ?, ?)
                        """,
                        (it["id"], it["name"], it["category"], it["unit"], abs(delta), bf, max(af, 0.0), m["ref_no"], user_id, reason, ts),
                    )

            if atype == "stock_move":
                _reverse_movements([int(pl["mov_id"])], f"撤销#{undo_id}")
                if pl.get("price_changed"):
                    it_now = conn.execute("SELECT price FROM items WHERE id=?", (pl["item_id"],)).fetchone()
                    if it_now and it_now["price"] == pl.get("set_price"):
                        conn.execute("UPDATE items SET price=? WHERE id=?", (pl.get("old_price"), pl["item_id"]))

            elif atype == "calibrate_stock":
                _reverse_movements([int(pl["mov_id"])], f"撤销盘点#{undo_id}")

            elif atype == "add_item":
                iid = int(pl["item_id"])
                used_ord = conn.execute("SELECT 1 FROM order_lines WHERE item_id=? LIMIT 1", (iid,)).fetchone()
                extra_mov = conn.execute(
                    "SELECT 1 FROM stock_movements WHERE item_id=? AND (? IS NULL OR id != ?) LIMIT 1",
                    (iid, pl.get("mov_id"), pl.get("mov_id")),
                ).fetchone()
                if used_ord or extra_mov:
                    raise BusinessAbortError("❌ 该新建物料后续已产生出入库或订单记录，不能直接撤销建档。")
                conn.execute("DELETE FROM stock_movements WHERE item_id=?", (iid,))
                conn.execute("DELETE FROM items WHERE id=?", (iid,))

            elif atype == "change_price":
                it_now = conn.execute("SELECT price, wholesale_price FROM items WHERE id=?", (pl["item_id"],)).fetchone()
                if it_now and (it_now["price"] != pl.get("new_price") or it_now["wholesale_price"] != pl.get("new_ws_price")):
                    raise BusinessAbortError("⚠️ 该物品后续又被修改过新价格，为防覆盖新价格，请直接用【改价】设定目标价。")
                conn.execute(
                    "UPDATE items SET price=?, wholesale_price=?, updated_at=? WHERE id=?",
                    (pl.get("old_price"), pl.get("old_ws_price"), ts, pl["item_id"]),
                )

            elif atype == "set_alert":
                it_now = conn.execute("SELECT low_stock_alert FROM items WHERE id=?", (pl["item_id"],)).fetchone()
                if it_now and it_now["low_stock_alert"] != pl.get("new_alert"):
                    raise BusinessAbortError("⚠️ 该物品后续又修改过警报线，请直接用【设预警】设定新数值。")
                conn.execute(
                    "UPDATE items SET low_stock_alert=?, updated_at=? WHERE id=?",
                    (pl.get("old_alert"), ts, pl["item_id"]),
                )

            elif atype == "create_order":
                ord_row = conn.execute("SELECT * FROM orders WHERE id=?", (pl["order_id"],)).fetchone()
                if not ord_row:
                    raise BusinessAbortError("❌ 找不到该订单。")
                has_pay = float(
                    conn.execute(
                        "SELECT COALESCE(SUM(amount), 0) AS s FROM finance_records WHERE order_id=? AND record_type='收款' AND is_reversed=0",
                        (ord_row["id"],),
                    ).fetchone()["s"]
                ) > 0.009
                has_inv = ord_row["invoice_status"] == "已开票"
                has_indep_ship = conn.execute(
                    "SELECT 1 FROM undo_log WHERE action_type='ship_order' AND is_undone=0 AND ref_no=? LIMIT 1",
                    (ord_row["order_no"],),
                ).fetchone() is not None

                if has_indep_ship or has_pay or has_inv:
                    raise BusinessAbortError(
                        f"❌ 【{ord_row['order_no']}】在开单后已产生独立的发货、收款或开票记录！请先撤销后续记录，再撤销本单。"
                    )
                _reverse_movements(pl.get("mov_ids", []), f"撤单{ord_row['order_no']}")
                conn.execute(
                    "UPDATE orders SET ship_status='已撤销', stock_deducted=0, pdf_dirty=1, pdf_version=COALESCE(pdf_version, 1)+1 WHERE id=?",
                    (ord_row["id"],),
                )
                order_id_for_pdf = int(ord_row["id"])

            elif atype == "ship_order":
                ord_row = conn.execute("SELECT * FROM orders WHERE id=?", (pl["order_id"],)).fetchone()
                if not ord_row or ord_row["ship_status"] not in {"已发货", "已寄出"}:
                    raise BusinessAbortError("❌ 该单当前并非已发货状态，无法撤销发货。")
                _reverse_movements(pl.get("mov_ids", []), f"撤销发货{ord_row['order_no']}")
                new_ded = 0 if pl.get("deducted_here", True) else int(ord_row["stock_deducted"])
                conn.execute(
                    "UPDATE orders SET ship_status='待发货', stock_deducted=?, pdf_dirty=1, pdf_version=COALESCE(pdf_version, 1)+1, tracking_no='', shipped_at='' WHERE id=?",
                    (new_ded, ord_row["id"]),
                )
                order_id_for_pdf = int(ord_row["id"])

            elif atype == "payment":
                conn.execute("UPDATE finance_records SET is_reversed=1 WHERE id=?", (pl["fin_id"],))
                ord_row = conn.execute("SELECT * FROM orders WHERE id=?", (pl["order_id"],)).fetchone()
                valid_sum = round(
                    float(
                        conn.execute(
                            "SELECT COALESCE(SUM(amount), 0) AS s FROM finance_records WHERE order_id=? AND record_type='收款' AND is_reversed=0",
                            (ord_row["id"],),
                        ).fetchone()["s"]
                    ),
                    2,
                )
                if valid_sum <= 0.009:
                    valid_sum = 0.0
                    new_st = "未收款"
                elif valid_sum >= float(ord_row["total_amount"]) - 0.009:
                    new_st = "已收清"
                else:
                    new_st = "部分收款"
                conn.execute(
                    "UPDATE orders SET paid_amount=?, payment_status=? WHERE id=?",
                    (valid_sum, new_st, ord_row["id"]),
                )

            elif atype == "invoice":
                conn.execute("UPDATE finance_records SET is_reversed=1 WHERE id=?", (pl["fin_id"],))
                rem_inv = conn.execute(
                    "SELECT invoice_no FROM finance_records WHERE order_id=? AND record_type='开票' AND is_reversed=0 ORDER BY id DESC LIMIT 1",
                    (pl["order_id"],),
                ).fetchone()
                if rem_inv:
                    conn.execute("UPDATE orders SET invoice_status='已开票', invoice_no=? WHERE id=?", (rem_inv["invoice_no"], pl["order_id"]))
                else:
                    conn.execute("UPDATE orders SET invoice_status='未开票', invoice_no='' WHERE id=?", (pl["order_id"],))

            elif atype == "save_formula":
                prod_name = pl["product_name"]
                cur_fm = conn.execute("SELECT * FROM cost_formulas WHERE product_name=?", (prod_name,)).fetchone()
                if not cur_fm:
                    raise BusinessAbortError(f"⚠️ 【{prod_name}】的成本公式已不存在，无法撤销。")
                expected_ver = pl.get("saved_version")
                if expected_ver is not None and int(cur_fm["version"]) != int(expected_ver):
                    raise BusinessAbortError(
                        f"❌ 无法越过新版本撤销！【{prod_name}】的成本公式在此之后已被更新（当前版本 v{cur_fm['version']}，本条记录为 v{expected_ver}），"
                        f"为保护他人最新修改未执行覆盖。如需回退请先撤销最新一次修改，或直接用【设公式】重新设定。"
                    )
                if pl.get("existed_before"):
                    restored_ver = self.db.next_formula_version(conn, int(cur_fm["version"]))
                    conn.execute(
                        "UPDATE cost_formulas SET formula_expr=?, params_json=?, last_result=?, version=?, updated_at=? WHERE product_name=?",
                        (pl["old_expr"], pl["old_params_json"], pl["old_result"], restored_ver, ts, prod_name),
                    )
                else:
                    conn.execute("DELETE FROM cost_formulas WHERE product_name=?", (prod_name,))

            conn.execute("UPDATE undo_log SET is_undone=1 WHERE id=?", (undo_id,))
            base_msg = f"⏪ 已成功撤销 #{undo_id}：【{u['summary']}】，账目与有效流水已精准核对恢复！"
            self._commit_msg_and_clear_session(conn, user_id, wecom_msg_id, base_msg, cflag)

        pdf_warn = ""
        if order_id_for_pdf is not None:
            _, pdf_warn = self._render_single_order_pdf_safe(order_id_for_pdf)
        tail = self._sync_note()
        return EngineReply(base_msg + pdf_warn + tail)

    # =========================================================================
    # 编号式成本计算器（含会话 base_version 乐观锁与保存前强制公式重算核验！）
    # =========================================================================
    def _persist_cost_formula(
        self,
        user_id: str,
        prod_name_or_code: str,
        expr_norm: str,
        params: list[dict[str, Any]],
        res: float,
        wecom_msg_id: str = "",
        committed_flag: dict[str, bool] | None = None,
        clear_session: bool = False,
    ) -> EngineReply:
        cflag = committed_flag if committed_flag is not None else {"done": False}
        ts = now_str()
        with self.db.transaction() as conn:
            it_row = self._resolve_item(conn, prod_name_or_code)
            prod_name = str(it_row["name"]) if it_row else prod_name_or_code.strip()
            prod_code = str(it_row["code"]) if it_row else ""

            prev = conn.execute("SELECT * FROM cost_formulas WHERE product_name=?", (prod_name,)).fetchone()
            new_ver = self.db.next_formula_version(conn, int(prev["version"]) if prev else 0)
            undo_payload = (
                {
                    "product_name": prod_name,
                    "existed_before": True,
                    "saved_version": new_ver,
                    "old_expr": prev["formula_expr"],
                    "old_params_json": prev["params_json"],
                    "old_result": prev["last_result"],
                }
                if prev
                else {"product_name": prod_name, "existed_before": False, "saved_version": new_ver}
            )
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
                (prod_name, expr_norm, json.dumps(params, ensure_ascii=False), res, new_ver, ts),
            )
            conn.execute(
                """
                INSERT INTO undo_log(user_id, ref_no, action_type, summary, payload_json, created_at)
                VALUES (?, ?, 'save_formula', ?, ?, ?)
                """,
                (user_id, prod_name, f"设公式 {prod_name}", json.dumps(undo_payload, ensure_ascii=False), ts),
            )
            readable = describe_readable_formula(expr_norm, params)
            code_lbl = f"[{prod_code}] " if prod_code else ""
            param_lines = "\n".join(
                f"  [{p['idx']}] {p['name']} = {_fmt_num(p['value'])}{p.get('unit') or ''}"
                for p in sorted(params, key=lambda x: int(x["idx"]))
            )
            call_key = prod_code or prod_name
            base_msg = (
                f"✅ 已设好【{code_lbl}{prod_name}】价格/成本算法（v{new_ver}）！\n"
                f"• 算法：{readable}\n"
                f"{param_lines}\n"
                f"• 当前默认算出结果：¥{res:.2f} 元\n"
                f"👉 以后任何原料或费用变动，只需发【算成本 {call_key}】，再发【1=新数字】就能秒算新价格！"
            )
            if clear_session:
                self.db.set_session(user_id, "idle", {}, conn=conn)
            if wecom_msg_id:
                self.db.complete_wecom_msg_claim(
                    wecom_msg_id,
                    base_msg,
                    claim_token=self._active_claim_token(),
                    conn=conn,
                )
                cflag["done"] = True
        tail = self._sync_note()
        return EngineReply(base_msg + tail, mode_after="idle")

    @staticmethod
    def _wizard_template_menu_text(prod_disp: str) -> str:
        lines = [
            f"🧮 【向导设公式：{prod_disp}】（不用自己写括号或 [1][2] 编号！）",
            "请回复数字 1～5 选择你们厂这个产品的算法类型：",
            "----------------",
        ]
        for k in ("1", "2", "3", "4", "5"):
            lines.append(f"  {k} 👉 {FORMULA_WIZARD_TEMPLATES[k]['title']}")
        lines.append("----------------")
        lines.append("✏️ 请直接回复数字 1、2、3、4 或 5（中途放弃请发【结束】）")
        return "\n".join(lines)

    def _start_formula_wizard(self, user_id: str, args: list[str]) -> EngineReply:
        """零门槛问答向导：一步步教老板告诉系统怎么算产品成本或销售报价。"""
        with self.db.connect() as conn:
            prods = conn.execute("SELECT code, name FROM items WHERE category='成品' ORDER BY code").fetchall()
            if args:
                q = " ".join(args).strip()
                it = self._resolve_item(conn, q)
                prod_name = str(it["name"]) if it else q
                prod_code = str(it["code"]) if it else ""
            elif len(prods) == 1:
                prod_name = str(prods[0]["name"])
                prod_code = str(prods[0]["code"])
            else:
                prod_name = ""
                prod_code = ""

        if not prod_name:
            lines = ["🧮 【向导设公式 · 第 1 步：选产品】"]
            cand_list = [{"code": str(r["code"]), "name": str(r["name"])} for r in prods]
            if cand_list:
                lines.append("请回复下面产品前面的【序号】或【产品编号】（也可以直接输入新产品名）：")
                for idx, r in enumerate(cand_list, start=1):
                    lines.append(f"  {idx}. [{r['code']}] {r['name']}")
            else:
                lines.append("请输入要设置价格计算方式的产品名称（例如：标准产品一号）：")
            lines.append("（发【结束】可随时退出向导）")
            out_txt = "\n".join(lines)
            self._write_session_guarded(
                user_id,
                "formula_wizard",
                {"title": "新建价格公式向导", "step": "pick_product", "candidates": cand_list},
                finalize_reply=out_txt,
            )
            return EngineReply(out_txt, mode_after="formula_wizard")

        disp = f"[{prod_code}] {prod_name}" if prod_code else prod_name
        out_txt = self._wizard_template_menu_text(disp)
        self._write_session_guarded(
            user_id,
            "formula_wizard",
            {
                "title": f"新建公式 {prod_name}",
                "step": "pick_template",
                "product_name": prod_name,
                "product_code": prod_code,
            },
            finalize_reply=out_txt,
        )
        return EngineReply(out_txt, mode_after="formula_wizard")

    def _handle_formula_wizard_input(
        self,
        user_id: str,
        msg: str,
        state: dict[str, Any],
        wecom_msg_id: str = "",
        committed_flag: dict[str, bool] | None = None,
    ) -> EngineReply:
        step = state.get("step", "pick_product")

        if step == "pick_product":
            cands = state.get("candidates") or []
            prod_name = ""
            prod_code = ""
            if msg.isdigit() and 1 <= int(msg) <= len(cands):
                picked = cands[int(msg) - 1]
                prod_name = picked["name"]
                prod_code = picked["code"]
            else:
                with self.db.connect() as conn:
                    it = self._resolve_item(conn, msg)
                if it:
                    prod_name = str(it["name"])
                    prod_code = str(it["code"])
                else:
                    prod_name = msg.strip()
            disp = f"[{prod_code}] {prod_name}" if prod_code else prod_name
            out_txt = self._wizard_template_menu_text(disp)
            self._write_session_guarded(
                user_id,
                "formula_wizard",
                {
                    "title": f"新建公式 {prod_name}",
                    "step": "pick_template",
                    "product_name": prod_name,
                    "product_code": prod_code,
                },
                finalize_reply=out_txt,
            )
            return EngineReply(out_txt, mode_after="formula_wizard")

        if step == "pick_template":
            choice = msg.strip()
            if choice not in FORMULA_WIZARD_TEMPLATES:
                return EngineReply(
                    "❌ 请只回复数字 1、2、3、4 或 5 选择一种计算方式（退出请发【结束】）。",
                    mode_after="formula_wizard",
                )
            tpl_info = FORMULA_WIZARD_TEMPLATES[choice]
            new_state = dict(state)
            new_state["step"] = "fill_values"
            new_state["template_id"] = choice
            out_txt = tpl_info["prompt"] + "\n（放弃请发【结束】）"
            self._write_session_guarded(user_id, "formula_wizard", new_state, finalize_reply=out_txt)
            return EngineReply(out_txt, mode_after="formula_wizard")

        # step == "fill_values"
        prod_name = str(state["product_name"])
        tpl_id = str(state.get("template_id") or "1")
        try:
            if tpl_id == "1":
                raw_tokens = [t for t in re.split(r"[\s,，]+", msg.strip()) if t]
                if len(raw_tokens) < 2:
                    raise ValueError("请至少填 2 项需要相加的费用（例如：主料=22 加工=8 包装=3.5，或直接填数字：22 8 3.5）")
                params: list[dict[str, Any]] = []
                for idx, tok in enumerate(raw_tokens, start=1):
                    if "=" in tok or ":" in tok or "：" in tok:
                        po = parse_param_cell(tok, idx)
                        if po:
                            params.append(po)
                    else:
                        v = validate_non_negative_number(float(tok.rstrip("%")), f"第{idx}项金额")
                        params.append({"idx": idx, "name": f"费用项{idx}", "value": v, "unit": "元"})
                validate_unique_param_names(params)
                expr_norm = " + ".join(f"[{p['idx']}]" for p in params)

            elif tpl_id in {"2", "3", "4"}:
                tpl_cfg = FORMULA_WIZARD_TEMPLATES[tpl_id]
                slots: list[tuple[int, str, str]] = tpl_cfg["slots"]
                raw_tokens = [t for t in re.split(r"[\s,，]+", msg.strip()) if t]
                if len(raw_tokens) != len(slots):
                    slot_names = "、".join(s[1] for s in slots)
                    raise ValueError(
                        f"当前模板需要依次填齐全部 {len(slots)} 个数字（{slot_names}），你只输入了 {len(raw_tokens)} 个；"
                        f"若某项没有费用请明确填 0，原公式未受影响"
                    )
                params = []
                for idx_pos, (s_idx, s_name, s_unit) in enumerate(slots):
                    tok = raw_tokens[idx_pos]
                    if "=" in tok or ":" in tok or "：" in tok:
                        po = parse_param_cell(tok, s_idx)
                        assert po is not None
                        val = validate_non_negative_number(float(po["value"]), s_name)
                        use_name = po["name"]
                    else:
                        clean_num = tok[:-1] if tok.endswith(("%", "％")) else tok
                        val = validate_non_negative_number(float(clean_num), s_name)
                        use_name = s_name
                    params.append({"idx": s_idx, "name": use_name, "value": val, "unit": s_unit})
                validate_unique_param_names(params)

                if tpl_id == "3" and params[4]["value"] <= 0:
                    raise ValueError("第 5 个数字【成品产出总量】必须大于 0")
                if tpl_id == "4" and params[3]["value"] >= 100:
                    raise ValueError("第 4 个数字【目标毛利率%】必须小于 100（例如 25% 填 25）")
                expr_norm = tpl_cfg["expr"]

            else:
                # tpl_id == "5": 自由写中文算式（支持含 '|' 或内联 '面料价25 * 米数1.6 + 工费12'）
                if "|" in msg:
                    lp, rp = msg.split("|", 1)
                    raw_ps = []
                    for idx, tok in enumerate([t for t in rp.strip().split() if t], start=1):
                        po = parse_param_cell(tok, idx)
                        if po:
                            raw_ps.append(po)
                    expr_norm, params = compile_human_formula(lp.strip(), raw_ps)
                else:
                    expr_norm, params = compile_human_formula(msg.strip())
                if not params:
                    raise ValueError("没识别到参数名称和默认数字，请照这样写：面料价25 * 米数1.6 + 工费12")

            for p in params:
                if not math.isfinite(float(p["value"])) or abs(float(p["value"])) > MAX_ALLOWED_NUMBER:
                    raise ValueError(f"[{p['idx']}]号参数数值超出合理范围")
            res = evaluate_cost_formula(expr_norm, params)
            if not math.isfinite(res):
                raise ValueError("计算结果超出有限数值范围")
        except Exception as exc:
            return EngineReply(
                f"❌ 输入格式差一点点：{exc}\n"
                f"请重新输入这一步内容（或发【结束】退出向导）。",
                mode_after="formula_wizard",
            )

        return self._persist_cost_formula(
            user_id=user_id,
            prod_name_or_code=prod_name,
            expr_norm=normalize_formula_expr(expr_norm),
            params=params,
            res=res,
            wecom_msg_id=wecom_msg_id,
            committed_flag=committed_flag,
            clear_session=True,
        )

    def _set_cost_formula(
        self,
        user_id: str,
        body: str,
        wecom_msg_id: str = "",
        committed_flag: dict[str, bool] | None = None,
    ) -> EngineReply:
        if "=" not in body:
            return EngineReply(
                "🧮 告诉系统怎么算价格有 2 种简单办法：\n"
                "1️⃣ 【最省心向导】直接发：新建公式（一步步点选填空，不用写符号！）\n"
                "2️⃣ 【一句话直写】直接写中文名+默认数字，系统自动编号：\n"
                "   👉 设公式 P001 = 面料价25 * 米数1.6 * (1+8%) + 工费12\n"
                "   （也兼容传统格式：设公式 P001 = [1]*[2]+[3] | 主料价=18 耗料=1.2 包装=10）"
            )

        try:
            if "|" in body:
                left_part, param_part = body.split("|", 1)
                prod_raw, expr_raw = left_part.split("=", 1)
                prod_raw = prod_raw.strip()
                if not prod_raw:
                    return EngineReply("❌ 请在等号左边写上产品名称或产品编号（如 P001）。")
                tokens = [t for t in param_part.strip().split() if t.strip()]
                raw_params = []
                for i, tok in enumerate(tokens, start=1):
                    p_obj = parse_param_cell(tok, i)
                    if p_obj:
                        if not math.isfinite(float(p_obj["value"])) or abs(float(p_obj["value"])) > MAX_ALLOWED_NUMBER:
                            raise ValueError(f"第 [{i}] 号参数数值超出允许范围")
                        raw_params.append(p_obj)
                expr_norm, params = compile_human_formula(expr_raw, raw_params)
            else:
                prod_raw, expr_raw = body.split("=", 1)
                prod_raw = prod_raw.strip()
                if not prod_raw:
                    return EngineReply("❌ 请在等号左边写上产品名称或产品编号（如 P001）。")
                expr_norm, params = compile_human_formula(expr_raw)
                if not params:
                    return EngineReply(
                        "✏️ 请在算式里带上各参数的默认数字，例如：\n"
                        "• 设公式 P001 = 面料价25 * 米数1.6 + 工费12\n"
                        "• 或发【新建公式 P001】用问答向导一步步填写！"
                    )
                for p_obj in params:
                    if not math.isfinite(float(p_obj["value"])) or abs(float(p_obj["value"])) > MAX_ALLOWED_NUMBER:
                        raise ValueError(f"第 [{p_obj['idx']}] 号参数数值超出允许范围")

            expr_norm = normalize_formula_expr(expr_norm)
            res = evaluate_cost_formula(expr_norm, params)
            if not math.isfinite(res):
                raise ValueError("计算结果超出有限数值范围")
        except Exception as exc:
            return EngineReply(f"❌ 公式或参数格式有误：{exc}\n💡 不习惯手写算式？直接发【新建公式】让系统一步步问你！")

        return self._persist_cost_formula(
            user_id=user_id,
            prod_name_or_code=prod_raw,
            expr_norm=expr_norm,
            params=params,
            res=res,
            wecom_msg_id=wecom_msg_id,
            committed_flag=committed_flag,
            clear_session=False,
        )

    def _start_cost_calc(self, user_id: str, args: list[str]) -> EngineReply:
        with self.db.connect() as conn:
            formulas = conn.execute("SELECT * FROM cost_formulas ORDER BY id").fetchall()
            if not formulas:
                return EngineReply(
                    "📭 当前还没有配置任何价格/成本计算方式。\n"
                    "👉 最简单的办法：直接发【新建公式】，按 1～5 选一种算法，照提示填写就能建好！\n"
                    "（也可以在《初始化总表》第 2 页填写，或发：设公式 P001 = 主料18 * 耗料1.2 + 包装人工10）"
                )
            target = None
            if args:
                q = args[0]
                resolved_item = self._resolve_item(conn, q)
                resolved_name = str(resolved_item["name"]) if resolved_item else q
                for f in formulas:
                    if f["product_name"] == q or f["product_name"] == resolved_name:
                        target = f
                        break
                if not target and q.isdigit():
                    idx = int(q) - 1
                    if 0 <= idx < len(formulas):
                        target = formulas[idx]
                if not target:
                    return EngineReply(
                        f"❌ 未找到“{q}”的计算公式。\n"
                        f"• 当前已有公式：" + "、".join(f["product_name"] for f in formulas) + "\n"
                        f"• 想给“{q}”新建一套算法，请直接发：新建公式 {q}"
                    )
            elif len(formulas) == 1:
                target = formulas[0]
            else:
                lines = ["🧮 请选择要核算成本/报价的产品（发：算成本 产品编号 或 算成本 序号）："]
                for i, f in enumerate(formulas, start=1):
                    it_c = conn.execute("SELECT code FROM items WHERE name=?", (f["product_name"],)).fetchone()
                    c_tag = f"[{it_c['code']}] " if it_c else ""
                    lines.append(f"  {i}. {c_tag}{f['product_name']}（上次算出：¥{float(f['last_result'] or 0):.2f}）")
                return EngineReply("\n".join(lines))

            item_row = conn.execute("SELECT code, price FROM items WHERE name=?", (target["product_name"],)).fetchone()
            sell_price = float(item_row["price"]) if (item_row and item_row["price"] is not None) else None
            prod_code = str(item_row["code"]) if item_row else ""

        params = json.loads(target["params_json"])
        res = evaluate_cost_formula(target["formula_expr"], params)
        card_txt = format_cost_card(target["product_name"], target["formula_expr"], params, res, sell_price, product_code=prod_code)
        # 同时记录公式记录身份 base_formula_id 与全局单调版本 base_version，杜绝撤后重建或旧草稿覆盖！
        self._write_session_guarded(
            user_id,
            "cost_edit",
            {
                "title": f"算成本 {target['product_name']}",
                "product_name": target["product_name"],
                "product_code": prod_code,
                "base_formula_id": int(target["id"]),
                "base_version": int(target["version"]),
                "formula_expr": target["formula_expr"],
                "params": params,
                "sell_price": sell_price,
                "last_result": res,
            },
            finalize_reply=card_txt,
        )
        return EngineReply(card_txt, mode_after="cost_edit")

    def _handle_cost_session_input(
        self,
        user_id: str,
        msg: str,
        state: dict[str, Any],
        wecom_msg_id: str = "",
        committed_flag: dict[str, bool] | None = None,
    ) -> EngineReply:
        cflag = committed_flag if committed_flag is not None else {"done": False}
        if msg in {"保存", "存为默认"}:
            ts = now_str()
            prod_name = state["product_name"]
            base_fid = state.get("base_formula_id")
            base_ver = state.get("base_version")
            with self.db.transaction() as conn:
                if base_fid is None or base_ver is None:
                    missing_basis_msg = (
                        f"⚠️ 版本保护拦截：当前【{prod_name}】算成本草稿缺少公式记录身份或版本依据（可能来自旧版遗留草稿）！\n"
                        f"已安全退出旧草稿；请重新发【算成本 {prod_name}】加载最新公式后再保存。"
                    )
                    self._commit_msg_and_clear_session(conn, user_id, wecom_msg_id, missing_basis_msg, cflag)
                    return EngineReply(missing_basis_msg, mode_after="idle")

                prev = conn.execute("SELECT * FROM cost_formulas WHERE product_name=?", (prod_name,)).fetchone()
                if not prev:
                    gone_msg = f"❌ 【{prod_name}】的公式已被移除，请重新用【设公式】建立。"
                    self._commit_msg_and_clear_session(conn, user_id, wecom_msg_id, gone_msg, cflag)
                    return EngineReply(gone_msg, mode_after="idle")

                # 严格同时核对公式记录主键 ID 与全局单调版本号（即便同名公式被撤销后重建也不会漏判！）
                if int(prev["id"]) != int(base_fid) or int(prev["version"]) != int(base_ver):
                    conflict_msg = (
                        f"⚠️ 版本冲突拦截：在你试算期间，【{prod_name}】的成本公式已被更新或重建（当前记录 #{prev['id']} v{prev['version']}）！\n"
                        f"为防旧草稿覆盖新公式，本次保存已中止并退出旧草稿；请重新发【算成本 {prod_name}】基于最新公式调整。"
                    )
                    self._commit_msg_and_clear_session(conn, user_id, wecom_msg_id, conflict_msg, cflag)
                    return EngineReply(conflict_msg, mode_after="idle")

                verified_res = evaluate_cost_formula(prev["formula_expr"], state["params"])
                if not math.isfinite(verified_res):
                    return EngineReply("❌ 计算结果超出有限数值范围，无法保存。", mode_after="cost_edit")

                new_ver = self.db.next_formula_version(conn, int(prev["version"]))
                undo_payload = {
                    "product_name": prod_name,
                    "existed_before": True,
                    "saved_version": new_ver,
                    "old_expr": prev["formula_expr"],
                    "old_params_json": prev["params_json"],
                    "old_result": prev["last_result"],
                }
                conn.execute(
                    "UPDATE cost_formulas SET params_json=?, last_result=?, version=?, updated_at=? WHERE product_name=?",
                    (
                        json.dumps(state["params"], ensure_ascii=False),
                        verified_res,
                        new_ver,
                        ts,
                        prod_name,
                    ),
                )
                conn.execute(
                    """
                    INSERT INTO undo_log(user_id, ref_no, action_type, summary, payload_json, created_at)
                    VALUES (?, ?, 'save_formula', ?, ?, ?)
                    """,
                    (user_id, prod_name, f"保存成本参数 {prod_name}", json.dumps(undo_payload, ensure_ascii=False), ts),
                )
                state["base_formula_id"] = int(prev["id"])
                state["base_version"] = new_ver
                state["last_result"] = verified_res
                self.db.set_session(user_id, "cost_edit", state, conn=conn)

                base_msg = (
                    f"💾 已将【{prod_name}】当前编号参数保存为默认值（v{new_ver}，成本 ¥{verified_res:.2f}，支持发【撤销】回退）！\n"
                    f"可继续发【编号=数字】试算，或发【结束】退出算成本。"
                )
                if wecom_msg_id:
                    self.db.complete_wecom_msg_claim(
                        wecom_msg_id,
                        base_msg,
                        claim_token=self._active_claim_token(),
                        conn=conn,
                    )
                    cflag["done"] = True
            tail = self._sync_note()
            return EngineReply(base_msg + tail, mode_after="cost_edit")

        try:
            updates = parse_number_updates(msg)
            for k, v in updates.items():
                if not math.isfinite(v) or abs(v) > MAX_ALLOWED_NUMBER:
                    raise ValueError(f"[{k}]号参数数值超出允许范围")
        except ValueError as exc:
            return EngineReply(
                f"❌ {exc}\n"
                "• 正确示例：1=25 或 1=25 2=1.5\n"
                "• 保存当前参数请发：【保存】 | 退出算成本请发：【结束】",
                mode_after="cost_edit",
            )

        params: list[dict[str, Any]] = [dict(p) for p in state["params"]]
        valid_ids = {int(p["idx"]) for p in params}
        bad_ids = [k for k in updates if k not in valid_ids]
        if bad_ids:
            return EngineReply(
                f"❌ 没有编号 {bad_ids}，当前可用参数编号为：{sorted(valid_ids)}（整条修改未生效，发【结束】可退出）。",
                mode_after="cost_edit",
            )

        for p in params:
            idx = int(p["idx"])
            if idx in updates:
                p["value"] = updates[idx]

        try:
            new_res = evaluate_cost_formula(state["formula_expr"], params)
            if not math.isfinite(new_res):
                raise ValueError("计算结果超出有限数值范围")
        except Exception as exc:
            return EngineReply(f"❌ 计算出错（本次修改未生效）：{exc}", mode_after="cost_edit")

        state["params"] = params
        state["last_result"] = new_res
        card_txt = format_cost_card(state["product_name"], state["formula_expr"], params, new_res, state.get("sell_price"))
        self._write_session_guarded(user_id, "cost_edit", state, finalize_reply=card_txt)
        return EngineReply(card_txt, mode_after="cost_edit")
