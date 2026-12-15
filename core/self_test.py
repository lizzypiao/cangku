"""
系统全功能自动沙盒自检器 (V1.3)
对齐通道级权限 (is_local_admin) 与算成本草稿版本冲突拦截等最新边界。
"""
from __future__ import annotations

import json
import math
import tempfile
from pathlib import Path
from typing import Any

from .command_engine import CommandEngine
from .cost_calc import evaluate_cost_formula
from .db import LedgerDB


def run_full_self_test(source_db: LedgerDB) -> dict[str, Any]:
    data_checks: list[dict[str, Any]] = []
    engine_checks: list[dict[str, Any]] = []

    def _rec_data(name: str, ok: bool, status: str, detail: str) -> None:
        data_checks.append({"name": name, "ok": ok, "status": status, "detail": detail})

    def _rec_eng(name: str, ok: bool, detail: str) -> None:
        engine_checks.append({"name": name, "ok": ok, "detail": detail})

    settings = source_db.get_all_settings()
    with source_db.connect() as conn:
        user_raws = conn.execute("SELECT * FROM items WHERE category='原料'").fetchall()
        user_prods = conn.execute("SELECT * FROM items WHERE category='成品'").fetchall()
        user_fms = conn.execute("SELECT * FROM cost_formulas").fetchall()

    initialized = settings.get("initialized") == "1"
    comp_name = settings.get("company_name") or ""
    seal_desc = "已启用电子公章" if settings.get("seal_image_path") else "无公章（已自动启用免章手写签字栏）"
    _rec_data("公司与合同设置", True, "正常" if initialized else "默认待填", f"公司【{comp_name}】 | {seal_desc}")

    bad_items = [
        r["name"]
        for r in [*user_raws, *user_prods]
        if not math.isfinite(float(r["stock"]))
        or float(r["stock"]) < 0
        or (r["price"] is not None and (not math.isfinite(float(r["price"])) or float(r["price"]) < 0))
        or (r["wholesale_price"] is not None and (not math.isfinite(float(r["wholesale_price"])) or float(r["wholesale_price"]) < 0))
    ]
    no_price_cnt = sum(1 for r in [*user_raws, *user_prods] if r["price"] is None)
    if bad_items:
        _rec_data("你的原料与成品清单", False, "存在非法数值", f"以下物料存在负数或非有限数值：{bad_items}")
    elif not user_raws and not user_prods:
        _rec_data("你的原料与成品清单", True, "空账本", "当前账本为 0 种原料、0 种成品（允许空账起步）")
    else:
        _rec_data(
            "你的原料与成品清单",
            True,
            "已录入",
            f"原料 {len(user_raws)} 种、成品 {len(user_prods)} 种（其中 {no_price_cnt} 种未设固定价，正常兼容）",
        )

    bad_formulas: list[str] = []
    for fm in user_fms:
        try:
            params = json.loads(fm["params_json"])
            val = evaluate_cost_formula(fm["formula_expr"], params)
            if not math.isfinite(val):
                raise ValueError("结果超出有限数值范围")
        except Exception as exc:
            bad_formulas.append(f"{fm['product_name']}({exc})")

    if bad_formulas:
        _rec_data("你的成本计算公式", False, "有错误", "；".join(bad_formulas))
    elif user_fms:
        _rec_data("你的成本计算公式", True, "已核验", f"共 {len(user_fms)} 条成本公式全部可正常求值")
    else:
        _rec_data("你的成本计算公式", True, "未配置(可选)", "未填写成本公式（可选项，已跳过）")

    with tempfile.TemporaryDirectory(prefix="erp_selftest_") as tmp_dir:
        tmp_path = Path(tmp_dir)
        shadow_archive = tmp_path / "human_folders"
        sdb = source_db.clone_to(tmp_path / "shadow.db")
        engine = CommandEngine(sdb, shadow_archive, auto_sync_folders=True)
        u1 = "selftest_alice"
        u2 = "selftest_bob"

        engine.handle_message("新增原料 __沙盒原料M 公斤 100 没有", u1)
        engine.handle_message("确认", u1)
        engine.handle_message("新增成品 __沙盒成品P1 件 20 50", u1)
        engine.handle_message("确认", u1)
        engine.handle_message("新增成品 __沙盒成品P2 件 3 100", u1)
        engine.handle_message("确认", u1)

        # 1. 出入库与负数/inf/超额拦截
        try:
            engine.handle_message("入库 __沙盒原料M 25", u1)
            engine.handle_message("确认", u1)
            engine.handle_message("出库 __沙盒原料M 10", u1)
            engine.handle_message("确认", u1)
            rep_over = engine.handle_message("出库 __沙盒原料M 9999", u1)
            rep_neg = engine.handle_message("改价 __沙盒成品P1 -5", u1)
            rep_inf = engine.handle_message("改价 __沙盒成品P1 1e309", u1)
            with sdb.connect() as conn:
                st_m = float(conn.execute("SELECT stock FROM items WHERE name='__沙盒原料M'").fetchone()["stock"])
            ok1 = abs(st_m - 115.0) < 1e-6 and "库存不足" in rep_over.text and "负数" in rep_neg.text and "有限" in rep_inf.text
            _rec_eng("1. 仓库出入库与负价/超界拦截", ok1, f"100+25-10={st_m} 精确一致，负价格与超界浮点已拦截")
        except Exception as exc:
            _rec_eng("1. 仓库出入库与负价/超界拦截", False, f"异常：{exc}")

        # 2. 超长地址跨页合同 PDF 生成
        ord1_no = ""
        try:
            with sdb.transaction() as conn:
                long_addr = "示范省示范市高新区创新大道888号智慧产业园B区18栋3单元1201室收货点" * 75
                conn.execute(
                    "INSERT INTO customers(code, name, phone, address, price_tier, created_at) VALUES ('CSBOX', '__沙盒超长地址客户', '138****9999', ?, '标准价', '2026-01-01 00:00:00')",
                    (long_addr,),
                )
            engine.handle_message("开单 __沙盒超长地址客户 __沙盒成品P1 4", u1)
            rep_o1 = engine.handle_message("确认", u1)
            pdf_ok = len(rep_o1.files) == 1 and rep_o1.files[0].is_file() and rep_o1.files[0].stat().st_size > 2000
            with sdb.connect() as conn:
                o1 = conn.execute("SELECT * FROM orders WHERE customer_name='__沙盒超长地址客户' ORDER BY id DESC LIMIT 1").fetchone()
                ord1_no = str(o1["order_no"])
            _rec_eng("2. 2200字超长地址跨页PDF合同", pdf_ok, f"订单【{ord1_no}】超长地址自动跨页生成成功")
        except Exception as exc:
            _rec_eng("2. 2200字超长地址跨页PDF合同", False, f"异常：{exc}")

        # 3. 多行缺货整单回滚 & 防并发重复发货
        o_fail_no = ""
        try:
            engine.handle_message("开单 __沙盒超长地址客户 __沙盒成品P1 2 __沙盒成品P2 2", u1)
            engine.handle_message("确认", u1)
            with sdb.connect() as conn:
                o_fail_no = str(conn.execute("SELECT order_no FROM orders WHERE doc_type='销售' ORDER BY id DESC LIMIT 1").fetchone()["order_no"])
            engine.handle_message(f"发货 {o_fail_no} SF-ROLLBACK", u1)
            engine.handle_message("出库 __沙盒成品P2 2", u2)
            engine.handle_message("确认", u2)
            rep_abort = engine.handle_message("确认", u1)
            with sdb.connect() as conn:
                p1_after_abort = float(conn.execute("SELECT stock FROM items WHERE name='__沙盒成品P1'").fetchone()["stock"])

            engine.handle_message(f"发货 {ord1_no} SF-001", u1)
            engine.handle_message(f"发货 {ord1_no} SF-002", u2)
            engine.handle_message("确认", u1)
            rep_dup = engine.handle_message("确认", u2)
            with sdb.connect() as conn:
                p1_final = float(conn.execute("SELECT stock FROM items WHERE name='__沙盒成品P1'").fetchone()["stock"])

            ok3 = "回滚中止" in rep_abort.text and abs(p1_after_abort - 20.0) < 1e-6 and "未重复扣库" in rep_dup.text and abs(p1_final - 16.0) < 1e-6
            _rec_eng("3. 缺货整单回滚与防并发重发", ok3, "第二行缺货时第一行 0 误扣；双人重复确认同一发货单仅扣库 1 次")
        except Exception as exc:
            _rec_eng("3. 缺货整单回滚与防并发重发", False, f"异常：{exc}")

        # 4. 寄样单次扣库与不扣库一步寄样撤销
        try:
            sdb.set_settings({"sample_deduct_stock": "否"})
            engine.handle_message("寄样 沙盒免扣样客 __沙盒成品P1 1 75500001111", u1)
            engine.handle_message("确认", u1)
            engine.handle_message("撤销", u1)
            rep_undo_smp = engine.handle_message("确认", u1)

            sdb.set_settings({"sample_deduct_stock": "是"})
            with sdb.connect() as conn:
                s_before = float(conn.execute("SELECT stock FROM items WHERE name='__沙盒成品P1'").fetchone()["stock"])
            engine.handle_message("寄样 沙盒样客A __沙盒成品P1 2", u1)
            engine.handle_message("确认", u1)
            with sdb.connect() as conn:
                smp1_no = str(conn.execute("SELECT order_no FROM orders WHERE doc_type='寄样' ORDER BY id DESC LIMIT 1").fetchone()["order_no"])
            engine.handle_message(f"发货 {smp1_no} 75500112233", u1)
            engine.handle_message("确认", u1)
            engine.handle_message("寄样 沙盒样客B __沙盒成品P1 1 75500998877", u1)
            engine.handle_message("确认", u1)
            with sdb.connect() as conn:
                s_end = float(conn.execute("SELECT stock FROM items WHERE name='__沙盒成品P1'").fetchone()["stock"])
            ok4 = ("已成功撤销" in rep_undo_smp.text) and abs((s_before - s_end) - 3.0) < 1e-6
            _rec_eng("4. 寄样单次扣库与一步寄样撤销", ok4, "不扣库一步寄样可正常撤销；扣库寄样先建后发与一步寄出均只扣 1 次")
        except Exception as exc:
            _rec_eng("4. 寄样单次扣库与一步寄样撤销", False, f"异常：{exc}")

        # 5. 多人收款撤销对账、即使企微账号名叫 "boss" 无 is_local_admin 也严禁跨人撤销
        try:
            rep_overpay = engine.handle_message(f"收款 {ord1_no} 300", u1)
            engine.handle_message(f"收款 {ord1_no} 50", u1)
            engine.handle_message("确认", u1)
            engine.handle_message("撤销", u1)
            engine.handle_message(f"收款 {ord1_no} 80", u2)
            engine.handle_message("确认", u2)
            engine.handle_message("确认", u1)
            with sdb.connect() as conn:
                paid_now = float(conn.execute("SELECT paid_amount FROM orders WHERE order_no=?", (ord1_no,)).fetchone()["paid_amount"])
                u_create_fail = conn.execute("SELECT id FROM undo_log WHERE ref_no=? AND action_type='create_order'", (o_fail_no,)).fetchone()

            # 即使企微员工账号名与本机经办人完全同名 (u1)，因 channel='wecom' 与 'local' 身份来源物理隔离，依然被拦！
            rep_same_name_wx = engine.handle_message(
                f"撤销 #{u_create_fail['id']}", user_id=u1, is_local_admin=False, channel="wecom"
            )
            engine.handle_message(f"撤销 #{u_create_fail['id']}", u1)
            engine.handle_message("确认", u1)
            rep_void_inv = engine.handle_message(f"开票 {o_fail_no} INV-VOID", u1)

            ok5 = (
                "超额收款拦截" in rep_overpay.text
                and abs(paid_now - 80.0) < 1e-6
                and "权限保护" in rep_same_name_wx.text
                and "严禁登记开票" in rep_void_inv.text
            )
            _rec_eng("5. 双端身份隔离撤销与收款开票边界", ok5, "甲撤50保留乙80；同名企微账号无法撤销本机记录")
        except Exception as exc:
            _rec_eng("5. 通道级撤销权限与收款开票边界", False, f"异常：{exc}")

        # 6. 编号成本公式：记录身份 + 单调版本锁（含撤销后同名重建防覆盖）
        try:
            engine.handle_message("设公式 __沙盒公式品 = [1]*2 | 单价=10", u2)
            engine.handle_message("算成本 __沙盒公式品", u1)
            engine.handle_message("1=22", u1)  # 旧草稿试算 44
            # u2 撤销删除该公式后重建同名公式（成本=80）
            engine.handle_message("撤销", u2)
            engine.handle_message("确认", u2)
            engine.handle_message("设公式 __沙盒公式品 = [1]*2 | 单价=40", u2)
            # u1 在旧草稿点保存 -> 必须被记录身份+单调版本锁拦截，绝不把 80 改回 44！
            rep_draft_conflict = engine.handle_message("保存", u1)
            with sdb.connect() as conn:
                fm_now = conn.execute("SELECT last_result FROM cost_formulas WHERE product_name='__沙盒公式品'").fetchone()
            ok6 = ("版本冲突拦截" in rep_draft_conflict.text) and abs(float(fm_now["last_result"]) - 80.0) < 1e-6
            _rec_eng("6. 编号成本撤后重建防旧草稿覆盖", ok6, "同名公式撤销重建后旧草稿保存被精准拦截，新成本 80 完好保留")
        except Exception as exc:
            _rec_eng("6. 编号成本撤后重建防旧草稿覆盖", False, f"异常：{exc}")

        # 7. 新增物料纳入撤销栈
        try:
            engine.handle_message("新增原料 __临时可撤原料 公斤 10 没有", u1)
            engine.handle_message("确认", u1)
            engine.handle_message("撤销", u1)
            engine.handle_message("确认", u1)
            with sdb.connect() as conn:
                still_there = conn.execute("SELECT 1 FROM items WHERE name='__临时可撤原料'").fetchone()
            _rec_eng("7. 新增物料撤销覆盖", still_there is None, "新增物料可被安全撤销清理")
        except Exception as exc:
            _rec_eng("7. 新增物料撤销覆盖", False, f"异常：{exc}")

        # 8. 【结束】防串台与唯一合同 PDF 原地覆盖检查
        try:
            u1_actor = CommandEngine.canonical_actor_id(u1, "local")
            engine.handle_message("入库 __沙盒原料M 99", u1)
            m_mid, _ = sdb.get_session(u1_actor)
            engine.handle_message("结束", u1)
            m_end, _ = sdb.get_session(u1_actor)
            rep_next = engine.handle_message("库存", u1)
            pdf_files = list((shadow_archive / "02_销售合同与发货" / "合同PDF").glob(f"{o_fail_no}_*.pdf"))
            ok8 = (m_mid == "confirm_draft") and (m_end == "idle") and ("实时库存清单" in rep_next.text) and len(pdf_files) == 1
            _rec_eng("8. 【结束】防串台与唯一作废PDF", ok8, "发“结束”立即跳出不串台；撤单原地更新唯一 PDF 不留双文件")
        except Exception as exc:
            _rec_eng("8. 【结束】防串台与唯一作废PDF", False, f"异常：{exc}")

    data_ok = all(c["ok"] for c in data_checks)
    engine_ok = all(c["ok"] for c in engine_checks)
    all_ok = data_ok and engine_ok
    passed_eng = sum(1 for c in engine_checks if c["ok"])

    lines = [
        f"🩺 【系统自动核验与沙盒体检报告】({'全部通过 🟢' if all_ok else '存在待处理项 🟠'})",
        "（说明：功能演练在独立临时沙盒中运行，你的正式账本未受任何影响）",
        "",
        "【A. 你当前账本资料核验】",
    ]
    for c in data_checks:
        icon = "✅" if c["ok"] else "❌"
        lines.append(f"{icon} {c['name']} [{c['status']}]：{c['detail']}")

    lines.append(f"\n【B. 软件核心引擎防错账演练（{passed_eng}/{len(engine_checks)}）】")
    for c in engine_checks:
        icon = "✅" if c["ok"] else "❌"
        lines.append(f"{icon} {c['name']}：{c['detail']}")

    if all_ok:
        lines.append("----------------\n🎉 账本资料与核心防错账功能全部正常（发【指令】查看操作清单）。")
    else:
        lines.append("----------------\n⚠️ 请先根据上方 ❌ 提示修正问题。")

    return {
        "all_ok": all_ok,
        "data_ok": data_ok,
        "engine_ok": engine_ok,
        "passed": passed_eng,
        "total": len(engine_checks),
        "data_checks": data_checks,
        "checks": engine_checks,
        "report_text": "\n".join(lines),
    }
