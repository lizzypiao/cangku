"""
V1.4 四审全量故障注入与并发时序验收测试：
1. [R4-1] 总表/公章/数据库三方同源崩溃恢复：
   - 故障点 A：两个文件刚换新、数据库尚未提交时进程退出 -> 重启后三者全部一致回到【旧版】；
   - 故障点 B：数据库已提交、随后写 last_good_init.xlsx（或切换文件）失败退出 -> 重启后三者全部一致推进到【新版】；
   - 候选校验期间并发入库 7 公斤（120->127）100% 保留，1e309/inf 与负价拦截。
2. [R4-2] 历史寄样扣库迁移跨版本幂等：同时覆盖原始 V1.0（无 stock_deducted 列）与经过 V1.2（已有 stock_deducted=0 列但历史出库流水仍在）两类升级账库，且重复运行迁移幂等不改库存，发货绝不二次扣库。
3. [R4-3] 企微 PDF 推送全量排空与严格验码：第一份发送期间第二份并发入队不搁置、重启前 51 份积压一次性排空、media/upload 缺 errcode 字段判 failed、V1.2 历史 sent 显示“历史记录，未经核实”。
4. [R4-4] MsgId 慢请求租约超时栅栏令牌 (claim_token)：租约到期被新执行者接管后，原慢请求提交时在同一事务内触发 StaleWeComClaimError 回滚，绝不重复记账。
5. [R4-5] 双端同名身份隔离 (local:alice vs wecom:alice)、同名公式撤销删除后重建及缺版本旧草稿防覆盖、慢开单 PDF 与快发货 PDF 并发乱序完成防旧单覆盖。
6. [R4-6] 19 文件白名单发布 ZIP 与全工作区全字节零隐私扫描。
"""
from __future__ import annotations

import base64
import getpass
import io
import json
import math
import re
import sqlite3
import subprocess
import sys
import tempfile
import threading
import time
import urllib.request
import zipfile
import zlib
from pathlib import Path
from unittest.mock import patch

import openpyxl
from reportlab.pdfbase.pdfutils import asciiBase85Decode

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

import core.command_engine as ce_mod
import core.human_archive as ha_mod
import core.init_excel as ie_mod
import core.self_test as st_mod
from app import build_context, create_app, create_callback_app, drain_pending_wecom_pushes
from core.command_engine import CommandEngine
from core.contract_pdf import generate_order_pdf as real_generate_order_pdf
from core.db import LedgerDB, StaleWeComClaimError
from core.wecom_crypto import WeComCrypto
from scripts.build_clean_release import (
    RELEASE_WHITELIST,
    _UNMASKED_MOBILE_RE,
    build_release,
    scan_bytes_for_privacy,
)


# 最小合法 1x1 PNG（用于公章三方一致性故障注入测试）
TINY_PNG_V1 = base64.b64decode(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGP4z8AAAAMBAQDJ/pLvAAAAAElFTkSuQmCC"
)
TINY_PNG_V2 = base64.b64decode(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGNgYGAAAAAEAAH2FzhVAAAAAElFTkSuQmCC"
)


def _count_pdf_pages_and_verify_streams(pdf_bytes: bytes) -> tuple[int, bytes]:
    assert pdf_bytes.startswith(b"%PDF-")
    pages = len(re.findall(rb"/Type\s*/Page\b", pdf_bytes))
    streams = re.findall(rb"(?<!end)stream[\r\n]+(.*?)endstream", pdf_bytes, re.DOTALL)
    decoded_chunks: list[bytes] = []
    for st in streams:
        st_clean = st.strip()
        try:
            decoded_chunks.append(zlib.decompress(st_clean))
        except zlib.error:
            try:
                a85 = asciiBase85Decode(st_clean)
                decoded_chunks.append(zlib.decompress(a85))
            except Exception:
                pass
    joined = b"\n".join(decoded_chunks)
    assert len(joined) > 500, "PDF 内容流为空或损坏"
    return pages, joined


class _FakeHttpResp:
    def __init__(self, payload: dict | bytes, content_type: str = "application/json") -> None:
        self._raw = payload if isinstance(payload, bytes) else json.dumps(payload).encode("utf-8")
        self.headers = {"Content-Type": content_type}

    def read(self) -> bytes:
        return self._raw

    def __enter__(self) -> "_FakeHttpResp":
        return self

    def __exit__(self, exc_type, exc, tb) -> None:
        return None


def test_r4_three_way_crash_recovery_and_concurrent_import() -> None:
    """[R4-1] 精确复现并验证四审表1两个致命切换故障点 + 并发入库保留！"""
    with tempfile.TemporaryDirectory(prefix="erp_r4_3way_") as tmp:
        data_dir = Path(tmp) / "公司账本数据"
        app1 = create_app(data_dir=data_dir)
        client1 = app1.test_client()
        hdr1 = {"X-Admin-Token": app1.config["ERP_ADMIN_TOKEN"]}

        # 先提交 V1（旧版：旧公司名 + 旧总表 + 旧公章 TINY_PNG_V1）
        demo_bytes = client1.get("/api/template?mode=demo").data
        wb_v1 = openpyxl.load_workbook(io.BytesIO(demo_bytes))
        wb_v1.worksheets[0]["B5"] = "第一版已提交公司"
        buf_v1 = io.BytesIO()
        wb_v1.save(buf_v1)
        v1_excel_bytes = buf_v1.getvalue()

        r_v1 = client1.post(
            "/api/init_upload",
            data={
                "excel_file": (io.BytesIO(v1_excel_bytes), "v1.xlsx"),
                "seal_file": (io.BytesIO(TINY_PNG_V1), "seal_v1.png"),
            },
            headers=hdr1,
            content_type="multipart/form-data",
        )
        assert r_v1.status_code == 200
        seal_file = data_dir / ".system" / "seals" / "company_seal.png"
        tpl_file = data_dir / "00_新手一次性初始化总表.xlsx"
        last_good = data_dir / ".system" / "last_good_init.xlsx"
        assert tpl_file.read_bytes() == v1_excel_bytes
        assert seal_file.read_bytes() == TINY_PNG_V1

        # 构造 V2（新版：新公司名 + 批发价改 56 + 新公章 TINY_PNG_V2）
        wb_v2 = openpyxl.load_workbook(io.BytesIO(v1_excel_bytes))
        wb_v2.worksheets[0]["B5"] = "第二版新提交公司"
        wb_v2.worksheets[0]["F16"] = 56
        buf_v2 = io.BytesIO()
        wb_v2.save(buf_v2)
        v2_excel_bytes = buf_v2.getvalue()

        # ---------------------------------------------------------------------
        # 故障点 A1：正常导入链路中在 SQLite 提交前抛错 -> 磁盘两个文件尚未被改，三者皆为 V1
        # ---------------------------------------------------------------------
        orig_save_assets = LedgerDB.save_committed_assets_in_tx

        def _abort_before_db_commit(self_db, conn, *a, **kw):
            if self_db.db_path == app1.config["ERP_DB"].db_path:
                raise sqlite3.OperationalError("模拟 COMMIT 前进程崩溃中断")
            return orig_save_assets(self_db, conn, *a, **kw)

        with patch.object(LedgerDB, "save_committed_assets_in_tx", _abort_before_db_commit):
            r_abort = client1.post(
                "/api/init_upload",
                data={
                    "excel_file": (io.BytesIO(v2_excel_bytes), "v2_abort.xlsx"),
                    "seal_file": (io.BytesIO(TINY_PNG_V2), "seal_v2.png"),
                },
                headers=hdr1,
                content_type="multipart/form-data",
            )
            assert r_abort.status_code == 400

        # 故障点 A2（极端断电模拟）：即便磁盘上两个文件刚被强行换成 V2 新文件、数据库尚未提交进程直接被 kill -9 退出，
        # 重启 create_app 后也必须自动识别 SQLite 已提交版本为 V1，把总表和公章双双恢复回 V1！
        (data_dir / ".system" / "init_txn_journal.json").write_text('{"started_at":"crash"}', encoding="utf-8")
        tpl_file.write_bytes(v2_excel_bytes)
        seal_file.write_bytes(TINY_PNG_V2)
        assert tpl_file.read_bytes() == v2_excel_bytes and seal_file.read_bytes() == TINY_PNG_V2

        app_restarted_a = create_app(data_dir=data_dir)
        db_a: LedgerDB = app_restarted_a.config["ERP_DB"]
        assert db_a.get_setting("company_name") == "第一版已提交公司", "未提交账库不应变成新版"
        assert tpl_file.read_bytes() == v1_excel_bytes, "重启后根目录总表未恢复为旧版 V1！"
        assert seal_file.read_bytes() == TINY_PNG_V1, "重启后公章未恢复为旧章 V1！"
        assert last_good.read_bytes() == v1_excel_bytes

        # ---------------------------------------------------------------------
        # 故障点 B：数据库【已提交 V2】，随后写 last_good_init.xlsx 失败（且同时并发入库 7 公斤：120 -> 127）！
        # 验证：绝不能把总表和公章回滚成旧版；重启后账库、总表、公章、last_good 四者全部一致为【新版 V2】，且并发 127 公斤完好保留！
        # ---------------------------------------------------------------------
        client_a = app_restarted_a.test_client()
        hdr_a = {"X-Admin-Token": app_restarted_a.config["ERP_ADMIN_TOKEN"]}
        orig_atomic_write = ie_mod._atomic_write_bytes
        real_self_test = st_mod.run_full_self_test

        def _concurrent_stock_in_during_selftest(cand_db: LedgerDB) -> dict:
            res = real_self_test(cand_db)
            client_a.post("/api/chat", json={"text": "入库 标准产品一号 7 切换期间并发入库", "user_id": "bob"}, headers=hdr_a)
            r_c = client_a.post("/api/chat", json={"text": "确认", "user_id": "bob"}, headers=hdr_a).get_json()
            assert "127" in r_c["reply_text"]
            return res

        def _fail_writing_last_good(dst: Path, data: bytes) -> None:
            if dst.name == "last_good_init.xlsx":
                raise OSError("模拟数据库已提交后写 last_good_init.xlsx 失败")
            return orig_atomic_write(dst, data)

        with (
            patch.object(st_mod, "run_full_self_test", side_effect=_concurrent_stock_in_during_selftest),
            patch.object(ie_mod, "_atomic_write_bytes", side_effect=_fail_writing_last_good),
        ):
            r_fail_after_commit = client_a.post(
                "/api/init_upload",
                data={
                    "excel_file": (io.BytesIO(v2_excel_bytes), "v2_commit_then_fail.xlsx"),
                    "seal_file": (io.BytesIO(TINY_PNG_V2), "seal_v2.png"),
                },
                headers=hdr_a,
                content_type="multipart/form-data",
            )
            # 数据库实际已提交新版：接口必须如实报告 committed=True, file_sync_pending=True 及已生效版本号，绝不谎称未提交！
            assert r_fail_after_commit.status_code == 200
            fail_json = r_fail_after_commit.get_json()
            assert fail_json["committed"] is True and fail_json["file_sync_pending"] is True

        # 模拟故障后甚至根目录总表与公章也没来得及换（极端情况：DB 已提交 V2，磁盘仍是 V1），然后重启应用！
        tpl_file.write_bytes(v1_excel_bytes)
        seal_file.write_bytes(TINY_PNG_V1)

        app_restarted_b = create_app(data_dir=data_dir)
        db_b: LedgerDB = app_restarted_b.config["ERP_DB"]
        assert db_b.get_setting("company_name") == "第二版新提交公司"
        assert tpl_file.read_bytes() == v2_excel_bytes, "数据库已提交新版，重启后根目录总表未对齐到新版 V2！"
        assert seal_file.read_bytes() == TINY_PNG_V2, "数据库已提交新版，重启后公章未对齐到新章 V2！"
        assert last_good.read_bytes() == v2_excel_bytes, "重启后 last_good_init.xlsx 未自动修复为新版 V2！"

        with db_b.connect() as conn:
            st_row = conn.execute("SELECT stock, wholesale_price FROM items WHERE name='标准产品一号'").fetchone()
        assert math.isclose(float(st_row["stock"]), 127.0) and math.isclose(float(st_row["wholesale_price"]), 56.0)


def test_r4_v10_and_v12_sample_migration_idempotent() -> None:
    """[R4-2] 同时验证 V1.0 直升与经过 V1.2（已有 stock_deducted=0 列）的旧寄样单账库，重复迁移幂等且发货绝不二次扣库！"""
    v12_intermediary_ddl = """
    CREATE TABLE company_settings (key TEXT PRIMARY KEY, value TEXT NOT NULL DEFAULT '');
    CREATE TABLE items (
        id INTEGER PRIMARY KEY AUTOINCREMENT, code TEXT UNIQUE NOT NULL,
        category TEXT NOT NULL CHECK(category IN ('原料', '成品')),
        name TEXT UNIQUE NOT NULL, unit TEXT NOT NULL DEFAULT '公斤',
        stock REAL NOT NULL DEFAULT 0, price REAL, wholesale_price REAL, low_stock_alert REAL, updated_at TEXT NOT NULL
    );
    CREATE TABLE stock_movements (
        id INTEGER PRIMARY KEY AUTOINCREMENT, item_id INTEGER NOT NULL, item_name TEXT NOT NULL,
        category TEXT NOT NULL, unit TEXT NOT NULL,
        direction TEXT NOT NULL CHECK(direction IN ('入库', '出库', '冲正', '盘点校准')),
        qty REAL NOT NULL, before_stock REAL NOT NULL, after_stock REAL NOT NULL, unit_price REAL,
        ref_type TEXT NOT NULL DEFAULT '手动', ref_no TEXT NOT NULL DEFAULT '',
        operator_id TEXT NOT NULL DEFAULT 'boss',
        note TEXT NOT NULL DEFAULT '', is_reversed INTEGER NOT NULL DEFAULT 0, created_at TEXT NOT NULL
    );
    CREATE TABLE customers (
        id INTEGER PRIMARY KEY AUTOINCREMENT, code TEXT UNIQUE NOT NULL, name TEXT UNIQUE NOT NULL,
        contact TEXT NOT NULL DEFAULT '', phone TEXT NOT NULL DEFAULT '', address TEXT NOT NULL DEFAULT '',
        price_tier TEXT NOT NULL DEFAULT '标准价', note TEXT NOT NULL DEFAULT '', created_at TEXT NOT NULL
    );
    CREATE TABLE orders (
        id INTEGER PRIMARY KEY AUTOINCREMENT, order_no TEXT UNIQUE NOT NULL, doc_type TEXT NOT NULL,
        customer_id INTEGER, customer_name TEXT NOT NULL, phone TEXT NOT NULL DEFAULT '', address TEXT NOT NULL DEFAULT '',
        total_qty REAL NOT NULL DEFAULT 0, total_amount REAL NOT NULL DEFAULT 0, paid_amount REAL NOT NULL DEFAULT 0,
        payment_status TEXT NOT NULL DEFAULT '未收款', invoice_status TEXT NOT NULL DEFAULT '未开票',
        invoice_no TEXT NOT NULL DEFAULT '', ship_status TEXT NOT NULL DEFAULT '待发货',
        stock_deducted INTEGER NOT NULL DEFAULT 0,
        tracking_no TEXT NOT NULL DEFAULT '', contract_pdf TEXT NOT NULL DEFAULT '',
        operator_id TEXT NOT NULL DEFAULT 'boss',
        note TEXT NOT NULL DEFAULT '', created_at TEXT NOT NULL, shipped_at TEXT NOT NULL DEFAULT ''
    );
    CREATE TABLE order_lines (
        id INTEGER PRIMARY KEY AUTOINCREMENT, order_id INTEGER NOT NULL, item_id INTEGER NOT NULL,
        item_name TEXT NOT NULL, unit TEXT NOT NULL, qty REAL NOT NULL, unit_price REAL NOT NULL DEFAULT 0, line_amount REAL NOT NULL DEFAULT 0
    );
    CREATE TABLE finance_records (
        id INTEGER PRIMARY KEY AUTOINCREMENT, order_id INTEGER NOT NULL, order_no TEXT NOT NULL,
        customer_name TEXT NOT NULL, record_type TEXT NOT NULL, amount REAL NOT NULL DEFAULT 0,
        invoice_no TEXT NOT NULL DEFAULT '', operator_id TEXT NOT NULL DEFAULT 'boss',
        note TEXT NOT NULL DEFAULT '', is_reversed INTEGER NOT NULL DEFAULT 0, created_at TEXT NOT NULL
    );
    CREATE TABLE cost_formulas (
        id INTEGER PRIMARY KEY AUTOINCREMENT, product_name TEXT UNIQUE NOT NULL,
        formula_expr TEXT NOT NULL, params_json TEXT NOT NULL, last_result REAL,
        version INTEGER NOT NULL DEFAULT 1, note TEXT NOT NULL DEFAULT '', updated_at TEXT NOT NULL
    );
    CREATE TABLE undo_log (
        id INTEGER PRIMARY KEY AUTOINCREMENT, user_id TEXT NOT NULL DEFAULT 'boss', ref_no TEXT NOT NULL DEFAULT '',
        action_type TEXT NOT NULL, summary TEXT NOT NULL, payload_json TEXT NOT NULL, is_undone INTEGER NOT NULL DEFAULT 0, created_at TEXT NOT NULL
    );
    CREATE TABLE session_state (
        user_id TEXT PRIMARY KEY, mode TEXT NOT NULL DEFAULT 'idle', state_json TEXT NOT NULL DEFAULT '{}', updated_at TEXT NOT NULL
    );
    """
    with tempfile.TemporaryDirectory(prefix="erp_r4_mig12_") as tmp:
        data_dir = Path(tmp) / "公司账本数据"
        db_file = data_dir / ".system" / "ledger.db"
        db_file.parent.mkdir(parents=True, exist_ok=True)
        raw_conn = sqlite3.connect(str(db_file))
        raw_conn.executescript(v12_intermediary_ddl)
        raw_conn.execute("INSERT INTO company_settings(key, value) VALUES ('sample_deduct_stock', '是'), ('initialized', '1')")
        raw_conn.execute(
            "INSERT INTO items(id, code, category, name, unit, stock, price, updated_at) "
            "VALUES (1, 'P001', '成品', '经V12升级商品', '公斤', 8, 100, '2026-01-01 00:00:00')"
        )
        raw_conn.execute(
            "INSERT INTO stock_movements(item_id, item_name, category, unit, direction, qty, before_stock, after_stock, ref_type, ref_no, is_reversed, created_at) "
            "VALUES (1, '经V12升级商品', '成品', '公斤', '入库', 10, 0, 10, '初始化', '', 0, '2026-01-01 00:00:00')"
        )
        # 模拟经过 V1.2 的状态：stock_deducted 字段已存在且被留为 0，但历史有效出库流水（2 公斤，10->8）仍在！
        raw_conn.execute(
            "INSERT INTO orders(id, order_no, doc_type, customer_name, total_qty, total_amount, payment_status, invoice_status, ship_status, stock_deducted, created_at) "
            "VALUES (1, '样001', '寄样', 'V12遗留寄样客户', 2, 0, '无需收款', '无需开票', '待发货', 0, '2026-01-02 00:00:00')"
        )
        raw_conn.execute(
            "INSERT INTO order_lines(order_id, item_id, item_name, unit, qty, unit_price, line_amount) "
            "VALUES (1, 1, '经V12升级商品', '公斤', 2, 0, 0)"
        )
        raw_conn.execute(
            "INSERT INTO stock_movements(item_id, item_name, category, unit, direction, qty, before_stock, after_stock, ref_type, ref_no, is_reversed, created_at) "
            "VALUES (1, '经V12升级商品', '成品', '公斤', '出库', 2, 10, 8, '寄样', '样001', 0, '2026-01-02 00:00:00')"
        )
        raw_conn.commit()
        raw_conn.close()

        # 连续重复运行 3 次迁移，验证幂等且绝不改动库存数值
        for _ in range(3):
            chk_db = LedgerDB(db_file)
            with chk_db.connect() as conn:
                o_row = conn.execute("SELECT stock_deducted FROM orders WHERE order_no='样001'").fetchone()
                s_row = conn.execute("SELECT stock FROM items WHERE id=1").fetchone()
            assert int(o_row["stock_deducted"]) == 1, "经过 V1.2 的账库未按历史有效出库流水修复 stock_deducted=1！"
            assert math.isclose(float(s_row["stock"]), 8.0)

        app = create_app(data_dir=data_dir)
        client = app.test_client()
        hdr = {"X-Admin-Token": app.config["ERP_ADMIN_TOKEN"]}
        client.post("/api/chat", json={"text": "发货 样001 SF888666"}, headers=hdr)
        r_ship = client.post("/api/chat", json={"text": "确认"}, headers=hdr).get_json()
        assert "已寄出" in r_ship["reply_text"]

        with app.config["ERP_DB"].connect() as conn:
            final_stock = float(conn.execute("SELECT stock FROM items WHERE id=1").fetchone()["stock"])
            out_cnt = int(
                conn.execute(
                    "SELECT COUNT(*) AS c FROM stock_movements WHERE ref_no='样001' AND direction='出库' AND is_reversed=0"
                ).fetchone()["c"]
            )
        assert math.isclose(final_stock, 8.0), f"经过 V1.2 的寄样单发货仍重复扣库！库存={final_stock}"
        assert out_cnt == 1, f"出现了重复出库流水：count={out_cnt}"


def test_r4_wecom_push_queue_drain_fencing_token_and_channel_isolation() -> None:
    """[R4-3, R4-4, R4-5a] 企微推送并发接续 + 51 份积压排空 + 缺 errcode 拦截 + 历史 sent 提示 + 慢请求栅栏回滚 + 双端同名隔离！"""
    with tempfile.TemporaryDirectory(prefix="erp_r4_wx_") as tmp:
        data_dir = Path(tmp) / "公司账本数据"
        ctx = build_context(data_dir=data_dir, resume_pushes_async=False)
        admin_app = create_app(ctx=ctx)
        cb_app = create_callback_app(ctx=ctx)
        admin_client = admin_app.test_client()
        cb_client = cb_app.test_client()
        hdr = {"X-Admin-Token": admin_app.config["ERP_ADMIN_TOKEN"]}

        # 8791 严格双路由验证
        assert {r.rule for r in cb_app.url_map.iter_rules()} == {"/wecom/callback", "/wecom/health"}

        aes_key = base64.b64encode(b"0123456789abcdef0123456789abcdef").decode("utf-8").rstrip("=")
        corp_id = "ww_demo_corp_v14"
        wx_token = "demo_wx_token_v14"
        admin_client.post(
            "/api/wecom_config",
            json={
                "corp_id": corp_id,
                "token": wx_token,
                "encoding_aes_key": aes_key,
                "agent_id": "1000002",
                "corp_secret": "mock_secret_v14",
            },
            headers=hdr,
        )
        tpl_bytes = admin_client.get("/api/template?mode=demo").data
        admin_client.post(
            "/api/init_upload",
            data={"excel_file": (io.BytesIO(tpl_bytes), "00_新手一次性初始化总表.xlsx")},
            headers=hdr,
            content_type="multipart/form-data",
        )

        crypto = WeComCrypto(token=wx_token, encoding_aes_key=aes_key, corp_id=corp_id)
        ts = str(int(time.time()))
        nonce = "987654321"

        def build_wx_post(text: str, msg_id: str, from_user: str = "alice") -> tuple[str, bytes]:
            inner = (
                f"<xml><ToUserName><![CDATA[{corp_id}]]></ToUserName>"
                f"<FromUserName><![CDATA[{from_user}]]></FromUserName>"
                f"<CreateTime>{ts}</CreateTime><MsgType><![CDATA[text]]></MsgType>"
                f"<Content><![CDATA[{text}]]></Content><MsgId>{msg_id}</MsgId></xml>"
            )
            enc = crypto.encrypt(inner)
            sig = crypto.compute_signature(ts, nonce, enc)
            outer = f"<xml><ToUserName><![CDATA[{corp_id}]]></ToUserName><Encrypt><![CDATA[{enc}]]></Encrypt></xml>"
            return f"/wecom/callback?msg_signature={sig}&timestamp={ts}&nonce={nonce}", outer.encode("utf-8")

        def decode_wx_resp(xml_bytes: bytes) -> str:
            s = xml_bytes.decode("utf-8")
            sig = re.search(r"<MsgSignature><!\[CDATA\[(.*?)\]\]></MsgSignature>", s).group(1)
            t_s = re.search(r"<TimeStamp>(.*?)</TimeStamp>", s).group(1)
            n_s = re.search(r"<Nonce><!\[CDATA\[(.*?)\]\]></Nonce>", s).group(1)
            return crypto.decrypt_callback_xml(sig, t_s, n_s, s)["Content"]

        def post_wx(text: str, msg_id: str, from_user: str = "alice") -> str:
            u, b = build_wx_post(text, msg_id, from_user)
            r = cb_client.post(u, data=b, content_type="application/xml")
            assert r.status_code == 200
            return decode_wx_resp(r.data)

        # ---------------------------------------------------------------------
        # 1. [R4-5a] 双端同名身份隔离：本机经办人 "alice" 与企微成员 "alice" 同名，会话与撤销归属 100% 物理隔离！
        # ---------------------------------------------------------------------
        admin_client.post("/api/chat", json={"text": "入库 基础原料A 10", "user_id": "alice"}, headers=hdr)
        admin_client.post("/api/chat", json={"text": "确认", "user_id": "alice"}, headers=hdr)
        with ctx.db.connect() as conn:
            local_alice_undo = conn.execute("SELECT id, user_id FROM undo_log ORDER BY id DESC LIMIT 1").fetchone()
        assert local_alice_undo["user_id"] == "local:alice"

        # 企微同名 "alice" 发【撤销】（不带编号）与【撤销 #id】（指定编号）均绝不能触碰本机 "alice" 的记录！
        u_wx_u1, b_wx_u1 = build_wx_post("撤销", "MSG_SAME_NAME_1", from_user="alice")
        assert "没有可撤销" in decode_wx_resp(cb_client.post(u_wx_u1, data=b_wx_u1, content_type="application/xml").data)

        u_wx_u2, b_wx_u2 = build_wx_post(f"撤销 #{local_alice_undo['id']}", "MSG_SAME_NAME_2", from_user="alice")
        assert "权限保护" in decode_wx_resp(cb_client.post(u_wx_u2, data=b_wx_u2, content_type="application/xml").data)

        # ---------------------------------------------------------------------
        # 2. [R4-4] MsgId 慢请求栅栏令牌 (claim_token)：租约到期被新执行者接管后，慢请求提交时必须整事务回滚！
        # ---------------------------------------------------------------------
        # 先准备企微 alice 的入库草稿（210 -> +20 = 230）
        u_prep, b_prep = build_wx_post("入库 基础原料A 20", "MSG_FENCE_PREP", from_user="alice")
        assert "预览" in decode_wx_resp(cb_client.post(u_prep, data=b_prep, content_type="application/xml").data)

        # 请求 A 抢占 MSG_FENCE_CONFIRM，取得 tok_a，然后模拟耗时超过 15 秒租约过期！
        act_a, _, tok_a = ctx.db.acquire_wecom_msg_claim("MSG_FENCE_CONFIRM")
        assert act_a == "execute" and tok_a
        with ctx.db.transaction() as conn:
            conn.execute(
                "UPDATE wecom_msg_dedup SET lease_until=? WHERE msg_id='MSG_FENCE_CONFIRM'",
                (time.time() - 2.0,),
            )

        # 企微超时重推：请求 B 合法接管租约（生成新 tok_b）并成功完成入账（基础原料A: 210 -> 230）
        u_b, b_b = build_wx_post("确认", "MSG_FENCE_CONFIRM", from_user="alice")
        r_b = cb_client.post(u_b, data=b_b, content_type="application/xml")
        assert r_b.status_code == 200 and "230" in decode_wx_resp(r_b.data)

        # 此时慢请求 A 苏醒（比如甚至在另一处草稿或直接携带旧 tok_a 尝试提交写账） -> 必须在事务内被 StaleWeComClaimError 拦下并回滚！
        ctx.db.set_session(
            "wecom:alice",
            "confirm_draft",
            {
                "title": "慢请求残留草稿",
                "action": "stock_move",
                "payload": {"item_id": 1, "direction": "入库", "qty": 20.0, "unit_price": None, "note": ""},
            },
        )
        stale_raised = False
        try:
            ctx.engine.handle_message(
                "确认",
                user_id="alice",
                wecom_msg_id="MSG_FENCE_CONFIRM",
                wecom_claim_token=tok_a,
                channel="wecom",
            )
        except StaleWeComClaimError as stale_exc:
            stale_raised = True
            assert "230" in stale_exc.cached_reply
        assert stale_raised, "失去租约的慢请求提交未被栅栏令牌拦截！"

        with ctx.db.connect() as conn:
            cur_a_stock = float(conn.execute("SELECT stock FROM items WHERE name='基础原料A'").fetchone()["stock"])
        assert math.isclose(cur_a_stock, 230.0), f"慢请求导致重复入库！当前库存={cur_a_stock}"
        ctx.db.clear_session("wecom:alice")

        # ---------------------------------------------------------------------
        # 3. [R4-3c] 上传响应缺少 errcode 字段（仅有 media_id）-> 必须严判 failed，绝不当作成功！
        # ---------------------------------------------------------------------
        def _mock_upload_missing_errcode(req, timeout=15):
            url = req.full_url if hasattr(req, "full_url") else str(req)
            if "gettoken" in url:
                return _FakeHttpResp({"errcode": 0, "access_token": "tok_ok"})
            if "media/upload" in url:
                return _FakeHttpResp({"media_id": "MEDIA_WITHOUT_ERRCODE"})  # 缺少 errcode！
            raise AssertionError(f"不应走到发送步骤: {url}")

        with patch.object(urllib.request, "urlopen", side_effect=_mock_upload_missing_errcode), patch("app.trigger_async_push_drain", lambda c: None):
            post_wx("开单 宏达示范客户公司 标准产品一号 1", "MSG_NO_ERR_1", "wx_u1")
            post_wx("确认", "MSG_NO_ERR_2", "wx_u1")
            drain_pending_wecom_pushes(ctx)

        with ctx.db.connect() as conn:
            r_no_err = conn.execute("SELECT status, detail FROM wecom_push_log ORDER BY id DESC LIMIT 1").fetchone()
        assert r_no_err["status"] == "failed" and "缺少 errcode" in r_no_err["detail"]

        # ---------------------------------------------------------------------
        # 4. [R4-3a] 员工1推送发送进行中，员工2开单入队并触发消费 -> 两份单据必须全部变成 accepted，绝不搁置第二份！
        # ---------------------------------------------------------------------
        first_upload_entered = threading.Event()
        second_enqueued = threading.Event()

        def _mock_concurrent_arrival(req, timeout=15):
            url = req.full_url if hasattr(req, "full_url") else str(req)
            if "gettoken" in url:
                return _FakeHttpResp({"errcode": 0, "access_token": "tok_ok"})
            if "media/upload" in url:
                if not first_upload_entered.is_set():
                    first_upload_entered.set()
                    assert second_enqueued.wait(timeout=4.0), "等待第二份入队超时"
                return _FakeHttpResp({"errcode": 0, "media_id": "MEDIA_CONC_OK"})
            if "message/send" in url:
                return _FakeHttpResp({"errcode": 0, "errmsg": "ok", "msgid": "WX_CONC_OK"})
            raise AssertionError(url)

        with patch("app.trigger_async_push_drain", lambda c: None):
            post_wx("开单 宏达示范客户公司 标准产品一号 1", "MSG_CA_1", "wx_emp1")
            post_wx("确认", "MSG_CA_2", "wx_emp1")

        sample_pdf_file = next((data_dir / "02_销售合同与发货" / "合同PDF").glob("单002_*.pdf"))

        with patch.object(urllib.request, "urlopen", side_effect=_mock_concurrent_arrival):
            t_consumer1 = threading.Thread(target=drain_pending_wecom_pushes, args=(ctx,))
            t_consumer1.start()
            assert first_upload_entered.wait(timeout=4.0)

            # 第一份正在发送途中，员工2的新单入队并触发 drain_pending_wecom_pushes（此时 push_running=True）！
            second_id = ctx.db.enqueue_wecom_push("wecom:wx_emp2", sample_pdf_file, touser="wx_emp2")
            assert drain_pending_wecom_pushes(ctx) == 0  # 已发出接续信号并立即返回
            second_enqueued.set()
            t_consumer1.join(timeout=5.0)

        with ctx.db.connect() as conn:
            st_second = conn.execute("SELECT status FROM wecom_push_log WHERE id=?", (second_id,)).fetchone()["status"]
            rem_pending = int(conn.execute("SELECT COUNT(*) AS c FROM wecom_push_log WHERE status='pending'").fetchone()["c"])
        assert st_second == "accepted" and rem_pending == 0, f"并发第二份单据被搁置: status={st_second}, pending={rem_pending}"

        # ---------------------------------------------------------------------
        # 5. [R4-3b] 重启前积压 51 份待推任务 -> 启动后单次消费循环必须全部处理完 51 份（0 遗留）！
        # ---------------------------------------------------------------------
        for i in range(51):
            ctx.db.enqueue_wecom_push("wecom:wx_batch", sample_pdf_file, touser="wx_batch")

        def _mock_fast_ok(req, timeout=15):
            url = req.full_url if hasattr(req, "full_url") else str(req)
            if "gettoken" in url:
                return _FakeHttpResp({"errcode": 0, "access_token": "tok_ok"})
            if "media/upload" in url:
                return _FakeHttpResp({"errcode": 0, "media_id": "M_51"})
            return _FakeHttpResp({"errcode": 0, "errmsg": "ok", "msgid": "MSG_51"})

        with patch.object(urllib.request, "urlopen", side_effect=_mock_fast_ok):
            restarted_ctx = build_context(data_dir=data_dir, resume_pushes_async=False)
            total_drained = drain_pending_wecom_pushes(restarted_ctx)
        assert total_drained == 51
        with restarted_ctx.db.connect() as conn:
            rem_51 = int(conn.execute("SELECT COUNT(*) AS c FROM wecom_push_log WHERE status='pending'").fetchone()["c"])
        assert rem_51 == 0

        # ---------------------------------------------------------------------
        # 6. [R4-3d] V1.2 历史遗留 status='sent' 必须如实显示“历史记录，未经核实”（绝不冒充“企微接口已接受”）！
        # ---------------------------------------------------------------------
        with ctx.db.transaction() as conn:
            conn.execute(
                "INSERT INTO wecom_push_log(user_id, touser, file_name, file_path, status, detail, created_at, updated_at) "
                "VALUES ('wx_legacy_u', 'wx_legacy_u', '单000_旧版历史单.pdf', '', 'sent', '', '2026-01-01 10:00:00', '2026-01-01 10:00:00')"
            )
        u_leg, b_leg = build_wx_post("推送状态", "MSG_LEG_SENT", from_user="wx_legacy_u")
        leg_txt = decode_wx_resp(cb_client.post(u_leg, data=b_leg, content_type="application/xml").data)
        assert "历史记录，未经核实" in leg_txt and "企微接口已接受" not in leg_txt


def test_r4_formula_recreate_legacy_draft_and_concurrent_order_pdf() -> None:
    """[R4-5b, R4-5c] 同名公式撤销后重建 + 缺版本旧草稿拦截 + 慢开单 PDF 绝不覆盖快发货 PDF！"""
    with tempfile.TemporaryDirectory(prefix="erp_r4_race_") as tmp:
        data_dir = Path(tmp) / "公司账本数据"
        app = create_app(data_dir=data_dir)
        client = app.test_client()
        db: LedgerDB = app.config["ERP_DB"]
        hdr = {"X-Admin-Token": app.config["ERP_ADMIN_TOKEN"]}

        demo_bytes = client.get("/api/template?mode=demo").data
        client.post(
            "/api/init_upload",
            data={"excel_file": (io.BytesIO(demo_bytes), "00_新手一次性初始化总表.xlsx")},
            headers=hdr,
            content_type="multipart/form-data",
        )

        def chat(msg: str, user: str | None = None) -> dict:
            body = {"text": msg} if user is None else {"text": msg, "user_id": user}
            return client.post("/api/chat", json=body, headers=hdr).get_json()

        # 1. [R4-5b] 同名公式新建(v -> 成本20) -> 甲打开算成本改 1=22(试算44) -> 乙撤销删除后重建同名公式(成本80) -> 甲点保存必须被拦截！
        chat("设公式 精品礼盒二号 = [1]*2 | 单价=10", user="bob")
        chat("算成本 精品礼盒二号", user="alice")
        chat("1=22", user="alice")  # alice 草稿中成本为 44

        chat("撤销", user="bob")
        assert "已成功撤销" in chat("确认", user="bob")["reply_text"]
        r_recreate = chat("设公式 精品礼盒二号 = [1]*2 | 单价=40", user="bob")  # 重建成本为 80
        assert "¥80.00" in r_recreate["reply_text"]

        r_alice_save = chat("保存", user="alice")
        assert "版本冲突拦截" in r_alice_save["reply_text"]
        with db.connect() as conn:
            fm_after = conn.execute("SELECT last_result FROM cost_formulas WHERE product_name='精品礼盒二号'").fetchone()
        assert math.isclose(float(fm_after["last_result"]), 80.0), f"撤后重建公式被旧草稿从 80 改成了 {fm_after['last_result']}！"

        # 模拟 V1.2 遗留草稿（缺少 base_version / base_formula_id）-> 点保存必须拒绝并要求重开！
        db.set_session(
            CommandEngine.canonical_actor_id("alice", "local"),
            "cost_edit",
            {
                "title": "算成本 精品礼盒二号",
                "product_name": "精品礼盒二号",
                "formula_expr": "[1]*2",
                "params": [{"idx": 1, "name": "单价", "value": 22.0}],
                "sell_price": 180.0,
                "last_result": 44.0,
            },
        )
        r_legacy_draft = chat("保存", user="alice")
        assert "缺少公式记录身份或版本依据" in r_legacy_draft["reply_text"]
        with db.connect() as conn:
            fm_after2 = conn.execute("SELECT last_result FROM cost_formulas WHERE product_name='精品礼盒二号'").fetchone()
        assert math.isclose(float(fm_after2["last_result"]), 80.0)

        # 2. [R4-5c] 并发乱序 PDF：线程1“开单”渲染 PDF 较慢，期间线程2已完成“发货”并生成含快递号的新 PDF；
        #    线程1晚生成的“待发货”旧 PDF 绝不能覆盖已发货 PDF，数据库与磁盘文件必须一致保持“已发货 + 快递号”！
        engine_no_autosync = CommandEngine(db, data_dir, auto_sync_folders=False)
        engine_no_autosync.handle_message("开单 宏达示范客户公司 标准产品一号 2", user_id="alice")

        v1_render_started = threading.Event()
        v2_ship_done = threading.Event()

        def _delayed_v1_pdf(output_path, settings, order, lines):
            res = real_generate_order_pdf(output_path, settings, order, lines)
            if order.get("ship_status") == "待发货" and not v1_render_started.is_set():
                v1_render_started.set()
                assert v2_ship_done.wait(timeout=5.0), "等待并发发货完成超时"
            return res

        with patch.object(ce_mod, "generate_order_pdf", side_effect=_delayed_v1_pdf):
            t_create = threading.Thread(target=lambda: engine_no_autosync.handle_message("确认", user_id="alice"))
            t_create.start()
            assert v1_render_started.wait(timeout=4.0)

            # 此时 单001 已落库 (v1 待发货)，但开单线程正卡在渲染旧版 PDF；另一位经办人 bob 立即完成发货 (v2 已发货 SF999888777)！
            engine_fast = CommandEngine(db, data_dir, auto_sync_folders=False)
            engine_fast.handle_message("发货 单001 SF999888777", user_id="bob")
            rep_ship = engine_fast.handle_message("确认", user_id="bob")
            assert "已发货" in rep_ship.text
            v2_ship_done.set()
            t_create.join(timeout=5.0)

        # 再执行一次“刷新文件夹”，确认不会退回待发货
        chat("刷新文件夹")
        pdf_file = next((data_dir / "02_销售合同与发货" / "合同PDF").glob("单001_*.pdf"))
        _, pdf_stream = _count_pdf_pages_and_verify_streams(pdf_file.read_bytes())
        sf_octal = b"".join(f"\\000{ch}".encode("ascii") for ch in "SF999888777")
        assert sf_octal in pdf_stream, "慢生成的开单待发货 PDF 覆盖了已发货 PDF，快递单号丢失！"
        with db.connect() as conn:
            ord_final = conn.execute("SELECT ship_status, pdf_dirty FROM orders WHERE order_no='单001'").fetchone()
        assert ord_final["ship_status"] == "已发货" and int(ord_final["pdf_dirty"]) == 0


def test_release_zip_and_entire_workspace_byte_privacy() -> None:
    """[R4-6] 直接对实际产出的 dist/wecom-simple-erp-clean-release.zip 及工作区全部文件做全字节隐私核验（不跳过 dist/！）。"""
    dist_zip = ROOT / "dist" / "wecom-simple-erp-clean-release.zip"
    build_release(dist_zip)
    assert dist_zip.is_file()

    with zipfile.ZipFile(dist_zip, "r") as zf:
        infos = zf.infolist()
        names = [i.filename for i in infos]
        assert len(names) == len(set(names)) == len(RELEASE_WHITELIST), "ZIP 成员数量或唯一性与白名单不一致"
        for rel in RELEASE_WHITELIST:
            arc = f"wecom-simple-erp/{rel}"
            assert arc in names, f"ZIP 缺少白名单文件 {arc}"
            member_bytes = zf.read(arc)
            assert member_bytes == (ROOT / rel).read_bytes(), f"ZIP 成员 {arc} 与源码字节不一致"
            if rel not in {"tests/test_all.py", "scripts/build_clean_release.py"}:
                scan_bytes_for_privacy(member_bytes, f"DIST_ZIP::{arc}")

    current_user = getpass.getuser().encode("utf-8")
    assert not list(ROOT.rglob("*.pyc")), "工作区存在残留 .pyc 文件"

    for path in ROOT.rglob("*"):
        if not path.is_file():
            continue
        rel_str = path.relative_to(ROOT).as_posix()
        if rel_str.startswith(".venv/"):
            continue
        raw = path.read_bytes()
        if len(current_user) >= 3 and current_user.lower() not in {b"root", b"admin", b"user"}:
            assert current_user.lower() not in raw.lower(), f"文件 {rel_str} 检出本机用户名！"

        if rel_str in {"tests/test_all.py", "scripts/build_clean_release.py"}:
            assert not _UNMASKED_MOBILE_RE.search(raw), f"文件 {rel_str} 含未掩码11位手机号（连续或带空格/短横线）！"
            continue
        if rel_str.endswith(".zip"):
            with zipfile.ZipFile(path, "r") as zf:
                for info in zf.infolist():
                    if not info.is_dir() and not info.filename.endswith(("tests/test_all.py", "scripts/build_clean_release.py")):
                        scan_bytes_for_privacy(zf.read(info.filename), f"{rel_str}::{info.filename}")
        else:
            scan_bytes_for_privacy(raw, rel_str)
            if raw.startswith(b"PK\x03\x04"):
                with zipfile.ZipFile(path, "r") as zf:
                    for info in zf.infolist():
                        if not info.is_dir():
                            scan_bytes_for_privacy(zf.read(info.filename), f"{rel_str}::{info.filename}")


def test_r5_four_import_consistency_scenarios() -> None:
    """
    [R5-1] 逐项复现并验证第五轮终审指出的 4 个总表版本一致性场景：
    1) 两份合法总表并发走网页 /api/init_upload 上传（均返回 HTTP 200），完成后及重启后账库、根目录总表、公章、有效备份四者 100% 同版；
    2) 本机聊天“导入总表”期间，磁盘上的《00_新手一次性初始化总表.xlsx》又被保存修改了一次 -> 因严格只读一次字节，入账、库内快照、根目录总表与备份四者 100% 同为同版字节；
    3) 旧账库（含 V1.3 有 last_good 备份及 V1.2 无 last_good 备份两类）首次升级启动 V1.5 时，根目录放有尚未导入的用户草稿 -> 完好保留草稿，绝不把草稿登记为已提交总表，也绝不覆盖有效备份；
    4) 聊天“导入总表”在数据库已提交后写备份失败 -> 如实报告“正式账库已提交启用新版（第 vN 版），本地总表/备份文件待恢复”，绝不谎称“正式账本 100% 未改动”！
    """
    # -------------------------------------------------------------------------
    # 场景 1：两份合法总表并发网页上传（甲版 vs 乙版）
    # -------------------------------------------------------------------------
    with tempfile.TemporaryDirectory(prefix="erp_r5_conc_") as tmp1:
        data_dir = Path(tmp1) / "公司账本数据"
        app = create_app(data_dir=data_dir)
        hdr = {"X-Admin-Token": app.config["ERP_ADMIN_TOKEN"]}
        demo_bytes = app.test_client().get("/api/template?mode=demo").data

        wb_a = openpyxl.load_workbook(io.BytesIO(demo_bytes))
        wb_a.worksheets[0]["B5"] = "并发上传甲版公司"
        wb_a.worksheets[0]["E16"] = 71
        buf_a = io.BytesIO()
        wb_a.save(buf_a)
        bytes_a = buf_a.getvalue()

        wb_b = openpyxl.load_workbook(io.BytesIO(demo_bytes))
        wb_b.worksheets[0]["B5"] = "并发上传乙版公司"
        wb_b.worksheets[0]["E16"] = 82
        buf_b = io.BytesIO()
        wb_b.save(buf_b)
        bytes_b = buf_b.getvalue()

        barrier = threading.Barrier(2)
        real_st = st_mod.run_full_self_test

        def _synced_selftest(cand_db: LedgerDB) -> dict:
            res = real_st(cand_db)
            barrier.wait(timeout=8.0)  # 让甲乙两份总表在同一时刻冲向正式库提交与磁盘文件发布！
            return res

        responses: list[dict] = []

        def _upload_worker(x_bytes: bytes, s_bytes: bytes, label: str) -> None:
            c = app.test_client()
            r = c.post(
                "/api/init_upload",
                data={
                    "excel_file": (io.BytesIO(x_bytes), f"{label}.xlsx"),
                    "seal_file": (io.BytesIO(s_bytes), f"{label}.png"),
                },
                headers=hdr,
                content_type="multipart/form-data",
            )
            assert r.status_code == 200, r.get_data(as_text=True)
            responses.append(r.get_json())

        with patch.object(st_mod, "run_full_self_test", side_effect=_synced_selftest):
            t1 = threading.Thread(target=_upload_worker, args=(bytes_a, TINY_PNG_V1, "a"))
            t2 = threading.Thread(target=_upload_worker, args=(bytes_b, TINY_PNG_V2, "b"))
            t1.start()
            t2.start()
            t1.join(timeout=15.0)
            t2.join(timeout=15.0)

        assert len(responses) == 2
        db_live: LedgerDB = app.config["ERP_DB"]
        final_comp = db_live.get_setting("company_name")
        assert final_comp in {"并发上传甲版公司", "并发上传乙版公司"}
        win_bytes = bytes_a if final_comp == "并发上传甲版公司" else bytes_b
        lose_bytes = bytes_b if final_comp == "并发上传甲版公司" else bytes_a
        win_seal = TINY_PNG_V1 if final_comp == "并发上传甲版公司" else TINY_PNG_V2
        win_price = 71.0 if final_comp == "并发上传甲版公司" else 82.0

        tpl_p = data_dir / "00_新手一次性初始化总表.xlsx"
        lg_p = data_dir / ".system" / "last_good_init.xlsx"
        seal_p = data_dir / ".system" / "seals" / "company_seal.png"

        # 刚上传结束时四者必须完全一致
        assert db_live.get_committed_assets()["excel_blob"] == win_bytes
        assert tpl_p.read_bytes() == win_bytes, "并发上传后根目录总表与正式账库版本错配！"
        assert lg_p.read_bytes() == win_bytes
        assert seal_p.read_bytes() == win_seal

        # 重启后四者依然完全一致
        app_re = create_app(data_dir=data_dir)
        db_re: LedgerDB = app_re.config["ERP_DB"]
        assert db_re.get_setting("company_name") == final_comp
        assert tpl_p.read_bytes() == win_bytes
        assert lg_p.read_bytes() == win_bytes
        assert seal_p.read_bytes() == win_seal
        with db_re.connect() as conn:
            p_now = float(conn.execute("SELECT price FROM items WHERE name='标准产品一号'").fetchone()["price"])
        assert math.isclose(p_now, win_price)

        # 进一步验证：若磁盘根目录总表因外部原因残留较早的已提交旧版 lose_bytes，重启后 committed_asset_history 会识别并自动推进到最新版 win_bytes！
        tpl_p.write_bytes(lose_bytes)
        create_app(data_dir=data_dir)
        assert tpl_p.read_bytes() == win_bytes, "残留较早的已提交旧版总表在重启后未自动推进到当前最新已提交版！"

    # -------------------------------------------------------------------------
    # 场景 2：本机导入期间，根目录《00_新手一次性初始化总表.xlsx》又被 Excel 保存修改了一次
    # -------------------------------------------------------------------------
    with tempfile.TemporaryDirectory(prefix="erp_r5_toctou_") as tmp2:
        data_dir2 = Path(tmp2) / "公司账本数据"
        app2 = create_app(data_dir=data_dir2)
        c2 = app2.test_client()
        hdr2 = {"X-Admin-Token": app2.config["ERP_ADMIN_TOKEN"]}
        tpl2 = data_dir2 / "00_新手一次性初始化总表.xlsx"
        base_b = tpl2.read_bytes()

        wb_first = openpyxl.load_workbook(io.BytesIO(base_b))
        wb_first.worksheets[0]["B5"] = "导入启动时刻甲版"
        wb_first.worksheets[0]["E16"] = 77
        buf_first = io.BytesIO()
        wb_first.save(buf_first)
        first_bytes = buf_first.getvalue()

        wb_second = openpyxl.load_workbook(io.BytesIO(base_b))
        wb_second.worksheets[0]["B5"] = "导入中途二次保存乙版"
        wb_second.worksheets[0]["E16"] = 99
        buf_second = io.BytesIO()
        wb_second.save(buf_second)
        second_bytes = buf_second.getvalue()

        tpl2.write_bytes(first_bytes)
        orig_parse = ie_mod.parse_and_validate_init_excel

        def _overwrite_disk_before_parse(*args, **kwargs):
            # 在第一次读取字节之后、解析开始之前，模拟用户在磁盘上把 Excel 又保存成了乙版！
            tpl2.write_bytes(second_bytes)
            return orig_parse(*args, **kwargs)

        with patch.object(ie_mod, "parse_and_validate_init_excel", side_effect=_overwrite_disk_before_parse):
            rep_imp = c2.post("/api/chat", json={"text": "导入总表"}, headers=hdr2).get_json()
            assert "已无损合并启用" in rep_imp["reply_text"]

        db2: LedgerDB = app2.config["ERP_DB"]
        assert db2.get_setting("company_name") == "导入启动时刻甲版", "二次读取磁盘路径导致账库按乙版入账、与快照分裂！"
        assert db2.get_committed_assets()["excel_blob"] == first_bytes
        assert tpl2.read_bytes() == first_bytes
        assert (data_dir2 / ".system" / "last_good_init.xlsx").read_bytes() == first_bytes

    # -------------------------------------------------------------------------
    # 场景 3：旧账库首次升级（含 V1.3 有 last_good 备份、及 V1.2 无 last_good 备份），根目录有尚未导入的草稿
    # -------------------------------------------------------------------------
    # 3A: V1.3 旧账库（有 last_good_init.xlsx，无 committed_assets 表记录，根目录有未导入草稿）
    with tempfile.TemporaryDirectory(prefix="erp_r5_up13_") as tmp3a:
        data_dir3a = Path(tmp3a) / "公司账本数据"
        # 先建一个正常库提取一份合法模板字节，随后删除 committed_assets 模拟 V1.3 旧账库
        app_seed = create_app(data_dir=data_dir3a)
        tpl_base = (data_dir3a / "00_新手一次性初始化总表.xlsx").read_bytes()

        wb_old = openpyxl.load_workbook(io.BytesIO(tpl_base))
        wb_old.worksheets[0]["B5"] = "升级前已生效旧版公司"
        buf_old = io.BytesIO()
        wb_old.save(buf_old)
        old_committed_bytes = buf_old.getvalue()

        wb_draft = openpyxl.load_workbook(io.BytesIO(tpl_base))
        wb_draft.worksheets[0]["B5"] = "尚未导入的用户草稿公司"
        wb_draft.worksheets[0]["E16"] = 108
        buf_draft = io.BytesIO()
        wb_draft.save(buf_draft)
        unimported_draft_bytes = buf_draft.getvalue()

        c_seed = app_seed.test_client()
        c_seed.post(
            "/api/init_upload",
            data={"excel_file": (io.BytesIO(old_committed_bytes), "old.xlsx")},
            headers={"X-Admin-Token": app_seed.config["ERP_ADMIN_TOKEN"]},
            content_type="multipart/form-data",
        )
        # 抹掉 V1.5 新增表数据，退回 V1.3 状态（账库=旧版，last_good=旧版，根目录=尚未导入的草稿）
        raw_c = sqlite3.connect(str(data_dir3a / ".system" / "ledger.db"))
        raw_c.execute("DROP TABLE committed_assets")
        raw_c.execute("DROP TABLE committed_asset_history")
        raw_c.commit()
        raw_c.close()
        (data_dir3a / "00_新手一次性初始化总表.xlsx").write_bytes(unimported_draft_bytes)

        # 首次启动 V1.5！
        app_up13 = create_app(data_dir=data_dir3a)
        db_up13: LedgerDB = app_up13.config["ERP_DB"]
        assert db_up13.get_setting("company_name") == "升级前已生效旧版公司"
        assert db_up13.get_committed_assets()["excel_blob"] == old_committed_bytes, "草稿被错误登记为了库内已提交总表！"
        assert (data_dir3a / ".system" / "last_good_init.xlsx").read_bytes() == old_committed_bytes, "旧有效备份被草稿覆盖了！"
        assert (data_dir3a / "00_新手一次性初始化总表.xlsx").read_bytes() == unimported_draft_bytes, "用户的未导入草稿被抹掉了！"

        # 再次重启，草稿依然保留
        app_up13_again = create_app(data_dir=data_dir3a)
        assert (data_dir3a / "00_新手一次性初始化总表.xlsx").read_bytes() == unimported_draft_bytes

        # 用户主动发“导入总表”后，草稿才正式入账生效！
        r_imp_draft = app_up13_again.test_client().post(
            "/api/chat",
            json={"text": "导入总表"},
            headers={"X-Admin-Token": app_up13_again.config["ERP_ADMIN_TOKEN"]},
        ).get_json()
        assert "尚未导入的用户草稿公司" in r_imp_draft["reply_text"]
        assert app_up13_again.config["ERP_DB"].get_setting("company_name") == "尚未导入的用户草稿公司"

    # 3B: V1.2 更早期旧账库（甚至连 last_good_init.xlsx 都没有，根目录放着未导入草稿）
    with tempfile.TemporaryDirectory(prefix="erp_r5_up12_") as tmp3b:
        data_dir3b = Path(tmp3b) / "公司账本数据"
        shutil_db_dir = data_dir3b / ".system"
        shutil_db_dir.mkdir(parents=True, exist_ok=True)
        raw12 = sqlite3.connect(str(shutil_db_dir / "ledger.db"))
        raw12.executescript(
            """
            CREATE TABLE company_settings (key TEXT PRIMARY KEY, value TEXT NOT NULL DEFAULT '');
            INSERT INTO company_settings(key, value) VALUES ('company_name', 'V12无备份老账本'), ('initialized', '1');
            CREATE TABLE items (
                id INTEGER PRIMARY KEY AUTOINCREMENT, code TEXT UNIQUE NOT NULL, category TEXT NOT NULL,
                name TEXT UNIQUE NOT NULL, unit TEXT NOT NULL, stock REAL NOT NULL, price REAL, wholesale_price REAL, low_stock_alert REAL, updated_at TEXT NOT NULL
            );
            INSERT INTO items(code, category, name, unit, stock, price, updated_at) VALUES ('P001', '成品', '老成品', '件', 30, 88, '2026-01-01 00:00:00');
            CREATE TABLE stock_movements (
                id INTEGER PRIMARY KEY AUTOINCREMENT, item_id INTEGER NOT NULL, item_name TEXT NOT NULL, category TEXT NOT NULL, unit TEXT NOT NULL,
                direction TEXT NOT NULL, qty REAL NOT NULL, before_stock REAL NOT NULL, after_stock REAL NOT NULL, unit_price REAL,
                ref_type TEXT NOT NULL DEFAULT '手动', ref_no TEXT NOT NULL DEFAULT '', note TEXT NOT NULL DEFAULT '', is_reversed INTEGER NOT NULL DEFAULT 0, created_at TEXT NOT NULL
            );
            CREATE TABLE customers (id INTEGER PRIMARY KEY AUTOINCREMENT, code TEXT UNIQUE NOT NULL, name TEXT UNIQUE NOT NULL, contact TEXT NOT NULL DEFAULT '', phone TEXT NOT NULL DEFAULT '', address TEXT NOT NULL DEFAULT '', price_tier TEXT NOT NULL DEFAULT '标准价', note TEXT NOT NULL DEFAULT '', created_at TEXT NOT NULL);
            CREATE TABLE orders (id INTEGER PRIMARY KEY AUTOINCREMENT, order_no TEXT UNIQUE NOT NULL, doc_type TEXT NOT NULL, customer_id INTEGER, customer_name TEXT NOT NULL, phone TEXT NOT NULL DEFAULT '', address TEXT NOT NULL DEFAULT '', total_qty REAL NOT NULL DEFAULT 0, total_amount REAL NOT NULL DEFAULT 0, paid_amount REAL NOT NULL DEFAULT 0, payment_status TEXT NOT NULL DEFAULT '未收款', invoice_status TEXT NOT NULL DEFAULT '未开票', invoice_no TEXT NOT NULL DEFAULT '', ship_status TEXT NOT NULL DEFAULT '待发货', tracking_no TEXT NOT NULL DEFAULT '', contract_pdf TEXT NOT NULL DEFAULT '', note TEXT NOT NULL DEFAULT '', created_at TEXT NOT NULL, shipped_at TEXT NOT NULL DEFAULT '');
            CREATE TABLE order_lines (id INTEGER PRIMARY KEY AUTOINCREMENT, order_id INTEGER NOT NULL, item_id INTEGER NOT NULL, item_name TEXT NOT NULL, unit TEXT NOT NULL, qty REAL NOT NULL, unit_price REAL NOT NULL DEFAULT 0, line_amount REAL NOT NULL DEFAULT 0);
            CREATE TABLE finance_records (id INTEGER PRIMARY KEY AUTOINCREMENT, order_id INTEGER NOT NULL, order_no TEXT NOT NULL, customer_name TEXT NOT NULL, record_type TEXT NOT NULL, amount REAL NOT NULL DEFAULT 0, invoice_no TEXT NOT NULL DEFAULT '', note TEXT NOT NULL DEFAULT '', is_reversed INTEGER NOT NULL DEFAULT 0, created_at TEXT NOT NULL);
            CREATE TABLE cost_formulas (id INTEGER PRIMARY KEY AUTOINCREMENT, product_name TEXT UNIQUE NOT NULL, formula_expr TEXT NOT NULL, params_json TEXT NOT NULL, last_result REAL, note TEXT NOT NULL DEFAULT '', updated_at TEXT NOT NULL);
            CREATE TABLE undo_log (id INTEGER PRIMARY KEY AUTOINCREMENT, action_type TEXT NOT NULL, summary TEXT NOT NULL, payload_json TEXT NOT NULL, is_undone INTEGER NOT NULL DEFAULT 0, created_at TEXT NOT NULL);
            CREATE TABLE session_state (user_id TEXT PRIMARY KEY, mode TEXT NOT NULL DEFAULT 'idle', state_json TEXT NOT NULL DEFAULT '{}', updated_at TEXT NOT NULL);
            """
        )
        raw12.commit()
        raw12.close()
        (data_dir3b / "00_新手一次性初始化总表.xlsx").write_bytes(unimported_draft_bytes)

        app_up12 = create_app(data_dir=data_dir3b)
        db_up12: LedgerDB = app_up12.config["ERP_DB"]
        assert db_up12.get_setting("company_name") == "V12无备份老账本"
        assert (data_dir3b / "00_新手一次性初始化总表.xlsx").read_bytes() == unimported_draft_bytes, "V1.2 升级抹掉了根目录草稿！"
        parsed_committed = ie_mod.parse_and_validate_init_excel(excel_bytes=db_up12.get_committed_assets()["excel_blob"])
        assert parsed_committed["settings_update"]["company_name"] == "V12无备份老账本", "V1.2 升级误将草稿登记为已提交总表！"

    # -------------------------------------------------------------------------
    # 场景 4：聊天“导入总表”已提交新版、随后写备份失败 -> 严禁回复“正式账本 100% 未改动”，必须准确报告“已提交、文件待恢复”及已生效版本！
    # -------------------------------------------------------------------------
    with tempfile.TemporaryDirectory(prefix="erp_r5_chatmsg_") as tmp4:
        data_dir4 = Path(tmp4) / "公司账本数据"
        app4 = create_app(data_dir=data_dir4)
        c4 = app4.test_client()
        hdr4 = {"X-Admin-Token": app4.config["ERP_ADMIN_TOKEN"]}
        tpl4 = data_dir4 / "00_新手一次性初始化总表.xlsx"

        wb_c4 = openpyxl.load_workbook(io.BytesIO(tpl4.read_bytes()))
        wb_c4.worksheets[0]["B5"] = "聊天已提交新版本公司"
        wb_c4.save(tpl4)

        orig_aw = ie_mod._atomic_write_bytes

        def _fail_backup_only(dst: Path, data: bytes) -> None:
            if dst.name == "last_good_init.xlsx":
                raise OSError("模拟写备份文件权限/空间错误")
            return orig_aw(dst, data)

        with patch.object(ie_mod, "_atomic_write_bytes", side_effect=_fail_backup_only):
            rep_committed_warn = c4.post("/api/chat", json={"text": "导入总表"}, headers=hdr4).get_json()["reply_text"]

        assert "正式账库已提交启用新版（第 v1 版）" in rep_committed_warn
        assert "待恢复" in rep_committed_warn
        assert "聊天已提交新版本公司" in rep_committed_warn
        assert "未改动" not in rep_committed_warn and "未受影响" not in rep_committed_warn

        # 解除错误后发“刷新文件夹”即可把待恢复备份补齐一致
        rep_heal = c4.post("/api/chat", json={"text": "刷新文件夹"}, headers=hdr4).get_json()["reply_text"]
        assert "已成功刷新补齐" in rep_heal
        assert (data_dir4 / ".system" / "last_good_init.xlsx").read_bytes() == tpl4.read_bytes()

        # 对照核验：真正未提交（如填了负售价）时，明确报告“导入未提交（正式账本未改动，当前已生效版本仍为第 v1 版【聊天已提交新版本公司】）”
        wb_neg4 = openpyxl.load_workbook(io.BytesIO(tpl4.read_bytes()))
        wb_neg4.worksheets[0]["E16"] = -8
        wb_neg4.save(tpl4)
        rep_uncommitted = c4.post("/api/chat", json={"text": "导入总表"}, headers=hdr4).get_json()["reply_text"]
        assert "导入未提交" in rep_uncommitted and "第 v1 版【聊天已提交新版本公司】" in rep_uncommitted


def test_r6_windows_multiprocess_legacy_upgrade_and_journal_cleanup() -> None:
    """
    [R6] 逐项复现并验证第六轮终审指出的全部 3 大项（共 5 个细分失败样例）：
    1) 模拟 Windows 缺少 fcntl/msvcrt 的两个独立 OS 进程同时上传甲、乙总表 -> 两次上传完成当刻（无需等重启！）账库、快照、根目录总表、公章、备份五者 100% 同版；
    2) 旧账升级有合法格式但落后于真账的旧备份（真账乙厂、旧备份甲厂、根目录草稿丙厂） -> 淘汰旧备份、保留草稿，由乙厂真账建立有效备份；
    3) 旧账升级无备份，草稿改了成本分项但总成本恰好同为 33.10（3.5+8 vs 4.5+7） -> 精准识别分项差异保留草稿，绝不把草稿登记为已提交备份；
    4) 旧账升级无备份，真账含跳号公式 [1]+[3] -> 反演备份保留参数原编号（第2槽填“没有”、第3槽入第5列），生成的有效备份可直接重新导入 100% 通过；
    5) 提交后文件已全部同步，仅恢复日志 init_txn_journal.json 删除失败 -> 网页与聊天均按已提交返回 committed=True 及已生效版本号，提示无需重复导入。
    """
    # -------------------------------------------------------------------------
    # 1. [R6-1] 两个独立 OS 子进程 + 强制禁用 fcntl 与 msvcrt 并发走 /api/init_upload 上传
    # -------------------------------------------------------------------------
    with tempfile.TemporaryDirectory(prefix="erp_r6_mpwin_") as tmp_mp:
        mp_root = Path(tmp_mp)
        data_dir = mp_root / "公司账本数据"
        app_init = create_app(data_dir=data_dir)
        demo_bytes = app_init.test_client().get("/api/template?mode=demo").data

        wb_a = openpyxl.load_workbook(io.BytesIO(demo_bytes))
        wb_a.worksheets[0]["B5"] = "无fcntl多进程甲版"
        wb_a.worksheets[0]["E16"] = 61
        buf_a = io.BytesIO()
        wb_a.save(buf_a)
        path_a = mp_root / "in_a.xlsx"
        path_a.write_bytes(buf_a.getvalue())
        seal_a = mp_root / "seal_a.png"
        seal_a.write_bytes(TINY_PNG_V1)

        wb_b = openpyxl.load_workbook(io.BytesIO(demo_bytes))
        wb_b.worksheets[0]["B5"] = "无fcntl多进程乙版"
        wb_b.worksheets[0]["E16"] = 92
        buf_b = io.BytesIO()
        wb_b.save(buf_b)
        path_b = mp_root / "in_b.xlsx"
        path_b.write_bytes(buf_b.getvalue())
        seal_b = mp_root / "seal_b.png"
        seal_b.write_bytes(TINY_PNG_V2)

        ready_dir = mp_root / "ready_flags"
        ready_dir.mkdir()

        worker_code = """
import io, sys, time
from pathlib import Path
from unittest.mock import patch
root_p, data_p, xlsx_p, seal_p, ready_p, tag = sys.argv[1:7]
sys.path.insert(0, root_p)
import core.init_excel as ie
import core.self_test as st
ie.fcntl = None
ie.msvcrt = None
from app import create_app
app = create_app(data_dir=Path(data_p))
client = app.test_client()
hdr = {"X-Admin-Token": app.config["ERP_ADMIN_TOKEN"]}
real_st = st.run_full_self_test
def _sync_st(cdb):
    res = real_st(cdb)
    (Path(ready_p) / tag).write_text("1")
    deadline = time.time() + 10.0
    while len(list(Path(ready_p).iterdir())) < 2 and time.time() < deadline:
        time.sleep(0.01)
    return res
with patch.object(st, "run_full_self_test", side_effect=_sync_st):
    r = client.post(
        "/api/init_upload",
        data={
            "excel_file": (io.BytesIO(Path(xlsx_p).read_bytes()), f"{tag}.xlsx"),
            "seal_file": (io.BytesIO(Path(seal_p).read_bytes()), f"{tag}.png"),
        },
        headers=hdr,
        content_type="multipart/form-data",
    )
    assert r.status_code == 200, r.get_data(as_text=True)
"""
        p1 = subprocess.Popen(
            [sys.executable, "-B", "-c", worker_code, str(ROOT), str(data_dir), str(path_a), str(seal_a), str(ready_dir), "proc_a"],
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
        )
        p2 = subprocess.Popen(
            [sys.executable, "-B", "-c", worker_code, str(ROOT), str(data_dir), str(path_b), str(seal_b), str(ready_dir), "proc_b"],
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
        )
        out1, err1 = p1.communicate(timeout=25)
        out2, err2 = p2.communicate(timeout=25)
        assert p1.returncode == 0, err1.decode("utf-8", errors="ignore")
        assert p2.returncode == 0, err2.decode("utf-8", errors="ignore")

        # 关键验收：在【重启前（两次上传刚完成的当刻）】，直接读取原始数据库与磁盘文件，五者必须 100% 同版！
        raw_chk = sqlite3.connect(str(data_dir / ".system" / "ledger.db"))
        raw_chk.row_factory = sqlite3.Row
        win_comp = raw_chk.execute("SELECT value FROM company_settings WHERE key='company_name'").fetchone()["value"]
        ca_blob = bytes(raw_chk.execute("SELECT excel_blob FROM committed_assets WHERE id=1").fetchone()["excel_blob"])
        raw_chk.close()

        assert win_comp in {"无fcntl多进程甲版", "无fcntl多进程乙版"}
        exp_xlsx = path_a.read_bytes() if win_comp == "无fcntl多进程甲版" else path_b.read_bytes()
        exp_seal = TINY_PNG_V1 if win_comp == "无fcntl多进程甲版" else TINY_PNG_V2
        assert ca_blob == exp_xlsx
        assert (data_dir / "00_新手一次性初始化总表.xlsx").read_bytes() == exp_xlsx, "无 fcntl 多进程上传完成当刻根目录总表错配！"
        assert (data_dir / ".system" / "last_good_init.xlsx").read_bytes() == exp_xlsx, "无 fcntl 多进程上传完成当刻有效备份错配！"
        assert (data_dir / ".system" / "seals" / "company_seal.png").read_bytes() == exp_seal, "无 fcntl 多进程上传完成当刻公章错配！"

    # -------------------------------------------------------------------------
    # 2. [R6-3a] 旧账升级：有一份格式合法但落后于真账的旧备份（真账=乙厂，旧备份=甲厂，根目录草稿=丙厂）
    # -------------------------------------------------------------------------
    with tempfile.TemporaryDirectory(prefix="erp_r6_lag_") as tmp_lag:
        d_lag = Path(tmp_lag) / "公司账本数据"
        app_s = create_app(data_dir=d_lag)
        base_tpl = (d_lag / "00_新手一次性初始化总表.xlsx").read_bytes()

        def _make_company_xlsx(cname: str, p_val: float) -> bytes:
            wb = openpyxl.load_workbook(io.BytesIO(base_tpl))
            wb.worksheets[0]["B5"] = cname
            wb.worksheets[0]["E16"] = p_val
            b = io.BytesIO()
            wb.save(b)
            return b.getvalue()

        jia_stale_backup = _make_company_xlsx("甲厂落后旧备份", 68)
        yi_live_truth = _make_company_xlsx("乙厂当前真账", 86)
        bing_unimported_draft = _make_company_xlsx("丙厂未导入草稿", 99)

        # 先把真账导入为“乙厂当前真账”
        app_s.test_client().post(
            "/api/init_upload",
            data={"excel_file": (io.BytesIO(yi_live_truth), "yi.xlsx")},
            headers={"X-Admin-Token": app_s.config["ERP_ADMIN_TOKEN"]},
            content_type="multipart/form-data",
        )
        # 模拟旧版本遗留：删掉 committed_assets 表，把 last_good_init.xlsx 留成落后的“甲厂”，根目录放“丙厂草稿”
        rc = sqlite3.connect(str(d_lag / ".system" / "ledger.db"))
        rc.execute("DROP TABLE committed_assets")
        rc.execute("DROP TABLE committed_asset_history")
        rc.commit()
        rc.close()
        (d_lag / ".system" / "last_good_init.xlsx").write_bytes(jia_stale_backup)
        (d_lag / "00_新手一次性初始化总表.xlsx").write_bytes(bing_unimported_draft)

        app_lag_up = create_app(data_dir=d_lag)
        db_lag: LedgerDB = app_lag_up.config["ERP_DB"]
        assert db_lag.get_setting("company_name") == "乙厂当前真账"
        assert (d_lag / "00_新手一次性初始化总表.xlsx").read_bytes() == bing_unimported_draft, "未导入草稿被覆盖！"
        parsed_ca = ie_mod.parse_and_validate_init_excel(excel_bytes=db_lag.get_committed_assets()["excel_blob"])
        parsed_lg = ie_mod.parse_and_validate_init_excel(excel_bytes=(d_lag / ".system" / "last_good_init.xlsx").read_bytes())
        assert parsed_ca["settings_update"]["company_name"] == "乙厂当前真账", f"误把落后备份登记成已提交快照: {parsed_ca['settings_update']['company_name']}"
        assert parsed_lg["settings_update"]["company_name"] == "乙厂当前真账"

    # -------------------------------------------------------------------------
    # 3. [R6-3b & R6-3c] 旧账升级无备份：
    #    - 草稿把成本分项从 (3.5, 8) 改成 (4.5, 7)，总成本同为 33.10 -> 必须识别分项差异，绝不把草稿当成已提交备份！
    #    - 真账含跳号公式 [1]+[3] -> 反演生成的备份必须保留第 1、3 号参数原位，且能重新通过系统导入校验！
    # -------------------------------------------------------------------------
    with tempfile.TemporaryDirectory(prefix="erp_r6_fm_") as tmp_fm:
        d_fm = Path(tmp_fm) / "公司账本数据"
        app_f = create_app(data_dir=d_fm)
        tpl_fm = (d_fm / "00_新手一次性初始化总表.xlsx").read_bytes()
        # 先导入默认示例总表（标准产品一号: [1]*[2]+[3]+[4] | 18, 1.2, 3.5, 8 -> 33.10），再新增跳号公式 [1]+[3]
        c_f = app_f.test_client()
        hdr_f = {"X-Admin-Token": app_f.config["ERP_ADMIN_TOKEN"]}
        c_f.post(
            "/api/init_upload",
            data={"excel_file": (io.BytesIO(tpl_fm), "init.xlsx")},
            headers=hdr_f,
            content_type="multipart/form-data",
        )
        # 在真账写入合法跳号公式 [1]+[3]（跳过 [2]！）
        with app_f.config["ERP_DB"].transaction() as conn:
            conn.execute(
                """
                INSERT INTO cost_formulas(product_name, formula_expr, params_json, last_result, version, updated_at)
                VALUES ('精品礼盒二号', '[1]+[3]', ?, 55.0, 2, '2026-01-01 00:00:00')
                """,
                (
                    json.dumps(
                        [
                            {"idx": 1, "name": "礼盒主材", "value": 40.0, "unit": ""},
                            {"idx": 3, "name": "烫金工艺", "value": 15.0, "unit": ""},
                        ],
                        ensure_ascii=False,
                    ),
                ),
            )

        # 构造未导入草稿：去掉跳号公式，且把标准产品一号分项 3.5、8 改成 4.5、7（总成本恰好仍是 33.10！）
        wb_same_sum = openpyxl.load_workbook(io.BytesIO(tpl_fm))
        wb_same_sum.worksheets[1]["E5"] = "包装纸箱=4.5"
        wb_same_sum.worksheets[1]["F5"] = "人工水电=7"
        b_same = io.BytesIO()
        wb_same_sum.save(b_same)
        draft_same_sum_bytes = b_same.getvalue()

        # 退回无备份旧账库状态（删除 committed_assets、committed_asset_history 与 last_good_init.xlsx）
        rc2 = sqlite3.connect(str(d_fm / ".system" / "ledger.db"))
        rc2.execute("DROP TABLE committed_assets")
        rc2.execute("DROP TABLE committed_asset_history")
        rc2.commit()
        rc2.close()
        (d_fm / ".system" / "last_good_init.xlsx").unlink(missing_ok=True)
        (d_fm / "00_新手一次性初始化总表.xlsx").write_bytes(draft_same_sum_bytes)

        # 首次升级启动！
        app_fm_up = create_app(data_dir=d_fm)
        assert (d_fm / "00_新手一次性初始化总表.xlsx").read_bytes() == draft_same_sum_bytes, "草稿未保留！"
        rebuilt_lg_bytes = (d_fm / ".system" / "last_good_init.xlsx").read_bytes()
        assert rebuilt_lg_bytes != draft_same_sum_bytes, "分项参数被改但总成本相同的草稿被误登记为了已提交备份！"

        # 验证反向生成的有效备份不仅分项参数仍是 (3.5, 8) 且保留了 [1]+[3] 的第 1、3 号原编号，而且能直接走网页重新导入 100% 通过！
        rebuilt_parsed = ie_mod.parse_and_validate_init_excel(excel_bytes=rebuilt_lg_bytes)
        fm_by_prod = {f["product_name"]: f for f in rebuilt_parsed["formulas"]}
        p1_vals = {int(p["idx"]): float(p["value"]) for p in fm_by_prod["标准产品一号"]["params"]}
        assert math.isclose(p1_vals[3], 3.5) and math.isclose(p1_vals[4], 8.0)
        p2_vals = {int(p["idx"]): float(p["value"]) for p in fm_by_prod["精品礼盒二号"]["params"]}
        assert set(p2_vals.keys()) == {1, 3} and math.isclose(p2_vals[1], 40.0) and math.isclose(p2_vals[3], 15.0)

        r_reimport = app_fm_up.test_client().post(
            "/api/init_upload",
            data={"excel_file": (io.BytesIO(rebuilt_lg_bytes), "reimport_backup.xlsx")},
            headers={"X-Admin-Token": app_fm_up.config["ERP_ADMIN_TOKEN"]},
            content_type="multipart/form-data",
        )
        assert r_reimport.status_code == 200 and r_reimport.get_json()["ok"] is True

    # -------------------------------------------------------------------------
    # 4. [R6-4] 文件已全部同步，仅最后一个清理步骤（删除 init_txn_journal.json）失败：
    #    网页与聊天都必须按“已提交”返回生效版本并告知无需重复导入，绝不能返 HTTP 400 / committed=False / “未改动”！
    # -------------------------------------------------------------------------
    with tempfile.TemporaryDirectory(prefix="erp_r6_jclean_") as tmp_jc:
        d_jc = Path(tmp_jc) / "公司账本数据"
        app_jc = create_app(data_dir=d_jc)
        c_jc = app_jc.test_client()
        hdr_jc = {"X-Admin-Token": app_jc.config["ERP_ADMIN_TOKEN"]}
        tpl_jc = d_jc / "00_新手一次性初始化总表.xlsx"

        wb_j1 = openpyxl.load_workbook(io.BytesIO(tpl_jc.read_bytes()))
        wb_j1.worksheets[0]["B5"] = "网页日志清理异常已生效公司"
        b_j1 = io.BytesIO()
        wb_j1.save(b_j1)

        orig_unlink = Path.unlink

        def _fail_journal_unlink(self_path: Path, *a, **kw):
            if self_path.name == "init_txn_journal.json":
                raise PermissionError("模拟恢复日志文件删除失败")
            return orig_unlink(self_path, *a, **kw)

        with patch.object(Path, "unlink", _fail_journal_unlink):
            r_web_jc = c_jc.post(
                "/api/init_upload",
                data={"excel_file": (io.BytesIO(b_j1.getvalue()), "j1.xlsx")},
                headers=hdr_jc,
                content_type="multipart/form-data",
            )
            assert r_web_jc.status_code == 200, r_web_jc.get_data(as_text=True)
            j_res = r_web_jc.get_json()
            assert j_res["ok"] is True and j_res["committed"] is True and j_res["cleanup_pending"] is True

        # 再测聊天“导入总表”遇到同一恢复日志删除失败
        (d_jc / ".system" / "init_txn_journal.json").unlink(missing_ok=True)
        wb_j2 = openpyxl.load_workbook(io.BytesIO(tpl_jc.read_bytes()))
        wb_j2.worksheets[0]["B5"] = "聊天日志清理异常已生效公司"
        wb_j2.save(tpl_jc)

        with patch.object(Path, "unlink", _fail_journal_unlink):
            chat_jc_txt = c_jc.post("/api/chat", json={"text": "导入总表"}, headers=hdr_jc).get_json()["reply_text"]

        assert "已启用新版" in chat_jc_txt and "请勿重复导入" in chat_jc_txt and "聊天日志清理异常已生效公司" in chat_jc_txt
        assert "未改动" not in chat_jc_txt and "导入未提交" not in chat_jc_txt


def test_r7_high_precision_params_and_draft_after_cleanup_pending() -> None:
    """
    [R7] 逐项复现并验证第七轮终审指出的 2 个发布阻断项（共 4 个细分场景）：
    1) 高精度成本参数导出与重导无损：真账公式 0.1234567 * 1000 = 123.4567，模拟无备份旧库首次升级时不发生 6 位小数截断，启动 0 报错且导出备份重导原值一致；
    2) 高精度参数末位区分草稿：真账参数为 0.12345671，根目录未导入草稿改为 0.12345672，无备份旧库升级后库内快照与有效备份均保持真账 0.12345671，草稿 0.12345672 完好保留；
    3) “仅日志待清理”后保存新草稿并发【刷新文件夹】（及重启）：新草稿逐字节保留，绝不被旧版覆盖，残留恢复日志自动清理；
    4) “仅日志待清理”后保存新草稿并直接发【导入总表】：最终提交生效的必须是用户刚保存的这份新草稿，绝不误提旧版！
    """
    # -------------------------------------------------------------------------
    # 1. [R7-1a] 真账公式 0.1234567 * 1000 = 123.4567 无备份旧库升级不截断、不报错且可重导
    # -------------------------------------------------------------------------
    with tempfile.TemporaryDirectory(prefix="erp_r7_hp1_") as tmp1:
        d1 = Path(tmp1) / "公司账本数据"
        app1 = create_app(data_dir=d1)
        c1 = app1.test_client()
        hdr1 = {"X-Admin-Token": app1.config["ERP_ADMIN_TOKEN"]}
        base_b = (d1 / "00_新手一次性初始化总表.xlsx").read_bytes()

        wb1 = openpyxl.load_workbook(io.BytesIO(base_b))
        ws2_1 = wb1.worksheets[1]
        ws2_1["A5"] = "标准产品一号"
        ws2_1["B5"] = "[1]*[2]"
        ws2_1["C5"] = "单克微价=0.1234567"
        ws2_1["D5"] = "千件批量=1000"
        ws2_1["E5"] = "没有"
        ws2_1["F5"] = "没有"
        buf1 = io.BytesIO()
        wb1.save(buf1)

        r_up1 = c1.post(
            "/api/init_upload",
            data={"excel_file": (io.BytesIO(buf1.getvalue()), "hp1.xlsx")},
            headers=hdr1,
            content_type="multipart/form-data",
        )
        assert r_up1.status_code == 200

        # 构造一份不同内容的根目录草稿，随后退回无备份旧库状态
        wb_draft1 = openpyxl.load_workbook(io.BytesIO(buf1.getvalue()))
        wb_draft1.worksheets[0]["B5"] = "高精度测试未导草稿"
        b_d1 = io.BytesIO()
        wb_draft1.save(b_d1)
        draft1_bytes = b_d1.getvalue()

        rc1 = sqlite3.connect(str(d1 / ".system" / "ledger.db"))
        rc1.execute("DROP TABLE committed_assets")
        rc1.execute("DROP TABLE committed_asset_history")
        rc1.commit()
        rc1.close()
        (d1 / ".system" / "last_good_init.xlsx").unlink(missing_ok=True)
        (d1 / "00_新手一次性初始化总表.xlsx").write_bytes(draft1_bytes)

        # 启动升级：绝不报错，且导出的备份参数原值为 0.1234567（非 0.123457）、结果 123.4567！
        app1_up = create_app(data_dir=d1)
        assert (d1 / "00_新手一次性初始化总表.xlsx").read_bytes() == draft1_bytes
        rebuilt1 = (d1 / ".system" / "last_good_init.xlsx").read_bytes()
        parsed1 = ie_mod.parse_and_validate_init_excel(excel_bytes=rebuilt1)
        fm1 = parsed1["formulas"][0]
        assert fm1["params"][0]["value"] == 0.1234567
        assert fm1["last_result"] == 123.4567

        # 将反向导出的备份重新导入到另一份全新空账库，验证 100% 通过且原值保留！
        d1_empty = Path(tmp1) / "另一空账库"
        app_empty = create_app(data_dir=d1_empty)
        r_re = app_empty.test_client().post(
            "/api/init_upload",
            data={"excel_file": (io.BytesIO(rebuilt1), "reimport_hp1.xlsx")},
            headers={"X-Admin-Token": app_empty.config["ERP_ADMIN_TOKEN"]},
            content_type="multipart/form-data",
        )
        assert r_re.status_code == 200
        with app_empty.config["ERP_DB"].connect() as conn:
            re_p = json.loads(conn.execute("SELECT params_json FROM cost_formulas WHERE product_name='标准产品一号'").fetchone()["params_json"])
        assert re_p[0]["value"] == 0.1234567

    # -------------------------------------------------------------------------
    # 2. [R7-1b] 真账参数 0.12345671 vs 草稿只改第8位小数 0.12345672 -> 必须精准区分，绝不把草稿登记成已提交备份！
    # -------------------------------------------------------------------------
    with tempfile.TemporaryDirectory(prefix="erp_r7_hp2_") as tmp2:
        d2 = Path(tmp2) / "公司账本数据"
        app2 = create_app(data_dir=d2)
        c2 = app2.test_client()
        hdr2 = {"X-Admin-Token": app2.config["ERP_ADMIN_TOKEN"]}
        base2 = (d2 / "00_新手一次性初始化总表.xlsx").read_bytes()

        wb_truth = openpyxl.load_workbook(io.BytesIO(base2))
        wb_truth.worksheets[1]["A5"] = "标准产品一号"
        wb_truth.worksheets[1]["B5"] = "[1]*[2]"
        wb_truth.worksheets[1]["C5"] = "微单价=0.12345671"
        wb_truth.worksheets[1]["D5"] = "系数=10"
        wb_truth.worksheets[1]["E5"] = "没有"
        wb_truth.worksheets[1]["F5"] = "没有"
        b_tr = io.BytesIO()
        wb_truth.save(b_tr)
        assert (
            c2.post(
                "/api/init_upload",
                data={"excel_file": (io.BytesIO(b_tr.getvalue()), "tr.xlsx")},
                headers=hdr2,
                content_type="multipart/form-data",
            ).status_code
            == 200
        )

        wb_dr = openpyxl.load_workbook(io.BytesIO(b_tr.getvalue()))
        wb_dr.worksheets[1]["C5"] = "微单价=0.12345672"
        b_dr = io.BytesIO()
        wb_dr.save(b_dr)
        dr_bytes = b_dr.getvalue()

        rc2 = sqlite3.connect(str(d2 / ".system" / "ledger.db"))
        rc2.execute("DROP TABLE committed_assets")
        rc2.execute("DROP TABLE committed_asset_history")
        rc2.commit()
        rc2.close()
        (d2 / ".system" / "last_good_init.xlsx").unlink(missing_ok=True)
        (d2 / "00_新手一次性初始化总表.xlsx").write_bytes(dr_bytes)

        app2_up = create_app(data_dir=d2)
        db2_up: LedgerDB = app2_up.config["ERP_DB"]
        # 根目录草稿 0.12345672 保留，库内快照与有效备份必须全是真账 0.12345671！
        assert (d2 / "00_新手一次性初始化总表.xlsx").read_bytes() == dr_bytes
        p_ca2 = ie_mod.parse_and_validate_init_excel(excel_bytes=db2_up.get_committed_assets()["excel_blob"])
        p_lg2 = ie_mod.parse_and_validate_init_excel(excel_bytes=(d2 / ".system" / "last_good_init.xlsx").read_bytes())
        assert p_ca2["formulas"][0]["params"][0]["value"] == 0.12345671, "第8位小数草稿被误登记成库内已提交快照！"
        assert p_lg2["formulas"][0]["params"][0]["value"] == 0.12345671, "第8位小数草稿被误登记成有效备份！"

    # -------------------------------------------------------------------------
    # 3. [R7-2a] “仅日志待清理”之后保存新草稿，发【刷新文件夹】（及重启） -> 新草稿完好保留，不被旧版覆盖！
    # -------------------------------------------------------------------------
    orig_unlink = Path.unlink

    def _fail_journal_unlink(self_p: Path, *a, **kw):
        if self_p.name == "init_txn_journal.json":
            raise PermissionError("模拟恢复日志删除失败")
        return orig_unlink(self_p, *a, **kw)

    with tempfile.TemporaryDirectory(prefix="erp_r7_jrefresh_") as tmp3:
        d3 = Path(tmp3) / "公司账本数据"
        app3 = create_app(data_dir=d3)
        c3 = app3.test_client()
        hdr3 = {"X-Admin-Token": app3.config["ERP_ADMIN_TOKEN"]}
        tpl3 = d3 / "00_新手一次性初始化总表.xlsx"

        wb_v1 = openpyxl.load_workbook(io.BytesIO(tpl3.read_bytes()))
        wb_v1.worksheets[0]["B5"] = "第一版已提交旧公司"
        b_v1 = io.BytesIO()
        wb_v1.save(b_v1)
        v1_bytes = b_v1.getvalue()

        with patch.object(Path, "unlink", _fail_journal_unlink):
            r_v1 = c3.post(
                "/api/init_upload",
                data={"excel_file": (io.BytesIO(v1_bytes), "v1.xlsx")},
                headers=hdr3,
                content_type="multipart/form-data",
            )
            assert r_v1.status_code == 200 and r_v1.get_json()["cleanup_pending"] is True
        assert (d3 / ".system" / "init_txn_journal.json").is_file()

        # 用户在“仅日志待清理”状态下，打开根目录总表编辑并保存了新草稿！
        wb_new_draft_a = openpyxl.load_workbook(io.BytesIO(v1_bytes))
        wb_new_draft_a.worksheets[0]["B5"] = "日志待清理后新保存草稿A"
        wb_new_draft_a.worksheets[0]["E16"] = 118
        b_nda = io.BytesIO()
        wb_new_draft_a.save(b_nda)
        new_draft_a_bytes = b_nda.getvalue()
        tpl3.write_bytes(new_draft_a_bytes)

        # 用户发送“刷新文件夹” -> 恢复日志被清理，且根目录新草稿逐字节完好保留（绝不被换回 v1）！
        rep_ref = c3.post("/api/chat", json={"text": "刷新文件夹"}, headers=hdr3).get_json()["reply_text"]
        assert "已成功刷新补齐" in rep_ref
        assert not (d3 / ".system" / "init_txn_journal.json").is_file()
        assert tpl3.read_bytes() == new_draft_a_bytes, "刷新文件夹把用户在日志待清理后新保存的草稿覆盖回了旧版！"
        assert (d3 / ".system" / "last_good_init.xlsx").read_bytes() == v1_bytes

    # -------------------------------------------------------------------------
    # 4. [R7-2b] “仅日志待清理”之后保存新草稿，直接发【导入总表】 -> 最终提交生效的必须是用户刚保存的这份新草稿！
    # -------------------------------------------------------------------------
    with tempfile.TemporaryDirectory(prefix="erp_r7_jimport_") as tmp4:
        d4 = Path(tmp4) / "公司账本数据"
        app4 = create_app(data_dir=d4)
        c4 = app4.test_client()
        hdr4 = {"X-Admin-Token": app4.config["ERP_ADMIN_TOKEN"]}
        tpl4 = d4 / "00_新手一次性初始化总表.xlsx"

        wb4_v1 = openpyxl.load_workbook(io.BytesIO(tpl4.read_bytes()))
        wb4_v1.worksheets[0]["B5"] = "第一版旧公司B"
        wb4_v1.worksheets[0]["E16"] = 68
        b4_v1 = io.BytesIO()
        wb4_v1.save(b4_v1)

        with patch.object(Path, "unlink", _fail_journal_unlink):
            r4_v1 = c4.post(
                "/api/init_upload",
                data={"excel_file": (io.BytesIO(b4_v1.getvalue()), "v1.xlsx")},
                headers=hdr4,
                content_type="multipart/form-data",
            )
            assert r4_v1.status_code == 200 and r4_v1.get_json()["cleanup_pending"] is True
        assert (d4 / ".system" / "init_txn_journal.json").is_file()

        # 用户接着保存了新草稿，并直接发送“导入总表”！
        wb_new_draft_b = openpyxl.load_workbook(io.BytesIO(b4_v1.getvalue()))
        wb_new_draft_b.worksheets[0]["B5"] = "日志待清理后直接导入的新草稿B"
        wb_new_draft_b.worksheets[0]["E16"] = 136
        b_ndb = io.BytesIO()
        wb_new_draft_b.save(b_ndb)
        new_draft_b_bytes = b_ndb.getvalue()
        tpl4.write_bytes(new_draft_b_bytes)

        r_imp4 = c4.post("/api/chat", json={"text": "导入总表"}, headers=hdr4)
        assert r_imp4.status_code == 200
        imp4_txt = r_imp4.get_json()["reply_text"]
        assert "第 v2 版" in imp4_txt and "日志待清理后直接导入的新草稿B" in imp4_txt

        db4: LedgerDB = app4.config["ERP_DB"]
        assert db4.get_setting("company_name") == "日志待清理后直接导入的新草稿B", "导入总表实际重新提交了旧版而非用户刚保存的新草稿！"
        with db4.connect() as conn:
            p4 = float(conn.execute("SELECT price FROM items WHERE name='标准产品一号'").fetchone()["price"])
        assert math.isclose(p4, 136.0)
        assert db4.get_committed_assets()["excel_blob"] == new_draft_b_bytes
        assert tpl4.read_bytes() == new_draft_b_bytes
        assert (d4 / ".system" / "last_good_init.xlsx").read_bytes() == new_draft_b_bytes
        assert not (d4 / ".system" / "init_txn_journal.json").is_file()


def test_r8_v16_journal_copyback_draft_and_strict_single_read() -> None:
    """
    [R8] 逐项复现并验证第八轮终审指出的全部 3 个阻断/回退问题：
    1) 升级时带着 V1.6 实际格式的待清理日志（无 target_bundle_version 字段，{"txn_id": "...", "started_at": "..."}），
       账库与备份均已提交，用户保存新草稿 -> 重启与发【刷新文件夹】均 100% 保留新草稿并清理旧日志；
       对确实未提交或损坏日志且来历不明的文件 -> 恢复已提交版前先在账本目录留存《00_恢复前自动留存草稿.xlsx》，并在回执中明确说明文件名！
    2) 根目录原有未提交草稿 D，网页导入另一份总表 V1 提示“仅日志待清理”，用户再把之前另存的草稿 D 原样复制回根目录 ->
       发【刷新文件夹】与重启应用均 100% 原样保住草稿 D，绝不因哈希与导入前文件相同而误覆盖！
    3) 本机【导入总表】严格只读 1 次根目录总表（read_count == 1，彻底消除第 2 次读取）；
       即使遇到短暂占用或提交前中断，也绝不残留 .staged_init_* 暂存文件，且按实际磁盘状态如实报告“仍保留你的原草稿文件未覆盖”！
    """
    orig_unlink = Path.unlink

    def _fail_journal_unlink(self_p: Path, *a, **kw):
        if self_p.name == "init_txn_journal.json":
            raise PermissionError("模拟恢复日志删除失败")
        return orig_unlink(self_p, *a, **kw)

    # -------------------------------------------------------------------------
    # 1A. 升级时带着 V1.6 格式待清理日志（无 target_bundle_version） + 保存新草稿 -> 刷新与重启均保留草稿！
    # -------------------------------------------------------------------------
    for check_mode in ("refresh", "restart"):
        with tempfile.TemporaryDirectory(prefix=f"erp_r8_v16j_{check_mode}_") as tmp_v16:
            d_v16 = Path(tmp_v16) / "公司账本数据"
            app_v16 = create_app(data_dir=d_v16)
            c_v16 = app_v16.test_client()
            hdr_v16 = {"X-Admin-Token": app_v16.config["ERP_ADMIN_TOKEN"]}
            tpl_v16 = d_v16 / "00_新手一次性初始化总表.xlsx"

            wb_comm = openpyxl.load_workbook(io.BytesIO(tpl_v16.read_bytes()))
            wb_comm.worksheets[0]["B5"] = "V16已提交正式公司"
            wb_comm.worksheets[0]["E16"] = 81
            b_comm = io.BytesIO()
            wb_comm.save(b_comm)
            committed_v16_bytes = b_comm.getvalue()

            assert (
                c_v16.post(
                    "/api/init_upload",
                    data={"excel_file": (io.BytesIO(committed_v16_bytes), "v16.xlsx")},
                    headers=hdr_v16,
                    content_type="multipart/form-data",
                ).status_code
                == 200
            )

            # 按 V1.6 实际格式写入待清理日志（仅有 txn_id 与 started_at，无 target_bundle_version）
            j_file = d_v16 / ".system" / "init_txn_journal.json"
            j_file.write_text(
                json.dumps({"txn_id": "a1b2c3d4e5f60718293a4b5c", "started_at": "2026-12-10 12:00:00"}),
                encoding="utf-8",
            )

            # 用户随后保存了一份新草稿
            wb_nd = openpyxl.load_workbook(io.BytesIO(committed_v16_bytes))
            wb_nd.worksheets[0]["B5"] = "V16升级后用户新草稿"
            wb_nd.worksheets[0]["E16"] = 95
            b_nd = io.BytesIO()
            wb_nd.save(b_nd)
            v16_new_draft_bytes = b_nd.getvalue()
            tpl_v16.write_bytes(v16_new_draft_bytes)

            if check_mode == "refresh":
                rep_txt = c_v16.post("/api/chat", json={"text": "刷新文件夹"}, headers=hdr_v16).get_json()["reply_text"]
                assert "已成功刷新补齐" in rep_txt
            else:
                create_app(data_dir=d_v16)

            assert not j_file.exists(), "V1.6 待清理旧日志未被清除！"
            assert tpl_v16.read_bytes() == v16_new_draft_bytes, f"V1.6 待清理日志在 {check_mode} 时错误覆盖了用户新草稿！"
            assert (d_v16 / ".system" / "last_good_init.xlsx").read_bytes() == committed_v16_bytes

    # -------------------------------------------------------------------------
    # 1B. 对无法判断来历的文件（确实存在未提交/损坏中断日志）必须恢复已提交版时：
    #     先在账本根目录留存可找回的《00_恢复前自动留存草稿.xlsx》，并在刷新回执和工作台提示位置！
    # -------------------------------------------------------------------------
    with tempfile.TemporaryDirectory(prefix="erp_r8_unknown_backup_") as tmp_ub:
        d_ub = Path(tmp_ub) / "公司账本数据"
        app_ub = create_app(data_dir=d_ub)
        c_ub = app_ub.test_client()
        hdr_ub = {"X-Admin-Token": app_ub.config["ERP_ADMIN_TOKEN"]}
        tpl_ub = d_ub / "00_新手一次性初始化总表.xlsx"
        committed_ub_bytes = tpl_ub.read_bytes()

        wb_unk = openpyxl.load_workbook(io.BytesIO(committed_ub_bytes))
        wb_unk.worksheets[0]["B5"] = "来历不明待保底留存草稿"
        b_unk = io.BytesIO()
        wb_unk.save(b_unk)
        unk_draft_bytes = b_unk.getvalue()

        # 构造一条真正未提交的中断日志（target_bundle_version=2 > 当前已提交版本），并放入未知草稿
        (d_ub / ".system" / "init_txn_journal.json").write_text(
            json.dumps({"txn_id": "deadbeef0011223344556677", "target_bundle_version": 9, "started_at": "2026-12-10 12:10:00"}),
            encoding="utf-8",
        )
        tpl_ub.write_bytes(unk_draft_bytes)

        rep_ub = c_ub.post("/api/chat", json={"text": "刷新文件夹"}, headers=hdr_ub).get_json()["reply_text"]
        saved_copy_1 = d_ub / "00_恢复前自动留存草稿.xlsx"
        assert tpl_ub.read_bytes() == committed_ub_bytes, "未提交日志未将主总表恢复为已提交版本"
        assert saved_copy_1.is_file() and saved_copy_1.read_bytes() == unk_draft_bytes, "恢复覆盖前未在账本目录留存草稿副本！"
        assert "00_恢复前自动留存草稿.xlsx" in rep_ub, f"刷新回执未说明留存草稿副本位置：{rep_ub}"

        # 再测重启路径且已有第一份副本时自动递增为 _2，绝不覆盖第一份副本
        wb_unk2 = openpyxl.load_workbook(io.BytesIO(committed_ub_bytes))
        wb_unk2.worksheets[0]["B5"] = "第二份未知来历草稿"
        b_unk2 = io.BytesIO()
        wb_unk2.save(b_unk2)
        unk_draft2_bytes = b_unk2.getvalue()
        (d_ub / ".system" / "init_txn_journal.json").write_text("{corrupt_json", encoding="utf-8")
        tpl_ub.write_bytes(unk_draft2_bytes)

        app_ub_re = create_app(data_dir=d_ub)
        saved_copy_2 = d_ub / "00_恢复前自动留存草稿_2.xlsx"
        assert tpl_ub.read_bytes() == committed_ub_bytes
        assert saved_copy_1.read_bytes() == unk_draft_bytes
        assert saved_copy_2.is_file() and saved_copy_2.read_bytes() == unk_draft2_bytes
        idx_html = app_ub_re.test_client().get("/").get_data(as_text=True)
        assert "00_恢复前自动留存草稿_2.xlsx" in idx_html

    # -------------------------------------------------------------------------
    # 2. 放回之前另存的草稿：根目录原有未提交草稿 D -> 网页导入另一份表 V1 提示“仅日志待清理” ->
    #    用户把草稿 D 原样复制回根目录 -> 发【刷新文件夹】与重启应用均 100% 保留草稿 D！
    # -------------------------------------------------------------------------
    for check_mode in ("refresh", "restart"):
        with tempfile.TemporaryDirectory(prefix=f"erp_r8_copyback_{check_mode}_") as tmp_cb:
            d_cb = Path(tmp_cb) / "公司账本数据"
            app_cb = create_app(data_dir=d_cb)
            c_cb = app_cb.test_client()
            hdr_cb = {"X-Admin-Token": app_cb.config["ERP_ADMIN_TOKEN"]}
            tpl_cb = d_cb / "00_新手一次性初始化总表.xlsx"
            seed_bytes = tpl_cb.read_bytes()

            # 根目录原先放着一份用户尚未提交、另存过的草稿 D
            wb_d = openpyxl.load_workbook(io.BytesIO(seed_bytes))
            wb_d.worksheets[0]["B5"] = "用户另存后放回的原样草稿D"
            wb_d.worksheets[0]["E16"] = 126
            b_d = io.BytesIO()
            wb_d.save(b_d)
            saved_draft_d_bytes = b_d.getvalue()
            tpl_cb.write_bytes(saved_draft_d_bytes)

            # 网页上传导入另一份正式表 V1，且模拟仅日志删除失败（cleanup_pending=True）
            wb_other = openpyxl.load_workbook(io.BytesIO(seed_bytes))
            wb_other.worksheets[0]["B5"] = "网页导入的另一份正式表V1"
            wb_other.worksheets[0]["E16"] = 73
            b_other = io.BytesIO()
            wb_other.save(b_other)
            other_v1_bytes = b_other.getvalue()

            with patch.object(Path, "unlink", _fail_journal_unlink):
                r_up = c_cb.post(
                    "/api/init_upload",
                    data={"excel_file": (io.BytesIO(other_v1_bytes), "other_v1.xlsx")},
                    headers=hdr_cb,
                    content_type="multipart/form-data",
                )
                assert r_up.status_code == 200 and r_up.get_json()["cleanup_pending"] is True
            assert tpl_cb.read_bytes() == other_v1_bytes
            assert (d_cb / ".system" / "init_txn_journal.json").is_file()

            # 用户把之前另存的草稿 D 原样复制回根目录总表！
            tpl_cb.write_bytes(saved_draft_d_bytes)

            if check_mode == "refresh":
                r_ref = c_cb.post("/api/chat", json={"text": "刷新文件夹"}, headers=hdr_cb).get_json()["reply_text"]
                assert "已成功刷新补齐" in r_ref
                assert tpl_cb.read_bytes() == saved_draft_d_bytes, "刷新文件夹把用户原样放回的草稿覆盖掉了！"
                assert not (d_cb / ".system" / "init_txn_journal.json").is_file()
            else:
                app_cb_re = create_app(data_dir=d_cb)
                assert tpl_cb.read_bytes() == saved_draft_d_bytes, "重启应用把用户原样放回的草稿覆盖掉了！"
                assert not (d_cb / ".system" / "init_txn_journal.json").is_file()
                # 接着发“导入总表”，验证放回的草稿 D 能正常提交生效
                c_re = app_cb_re.test_client()
                r_imp_d = c_re.post(
                    "/api/chat",
                    json={"text": "导入总表"},
                    headers={"X-Admin-Token": app_cb_re.config["ERP_ADMIN_TOKEN"]},
                ).get_json()["reply_text"]
                assert "用户另存后放回的原样草稿D" in r_imp_d
                assert app_cb_re.config["ERP_DB"].get_setting("company_name") == "用户另存后放回的原样草稿D"

    # -------------------------------------------------------------------------
    # 3. 本机【导入总表】严格单次读取（read_count == 1）、零暂存文件泄漏与真实恢复状态回执
    # -------------------------------------------------------------------------
    with tempfile.TemporaryDirectory(prefix="erp_r8_singleread_") as tmp_sr:
        d_sr = Path(tmp_sr) / "公司账本数据"
        app_sr = create_app(data_dir=d_sr)
        c_sr = app_sr.test_client()
        hdr_sr = {"X-Admin-Token": app_sr.config["ERP_ADMIN_TOKEN"]}
        tpl_sr = (d_sr / "00_新手一次性初始化总表.xlsx").resolve()

        wb_sr1 = openpyxl.load_workbook(io.BytesIO(tpl_sr.read_bytes()))
        wb_sr1.worksheets[0]["B5"] = "严格单次读取第一版公司"
        wb_sr1.worksheets[0]["E16"] = 66
        b_sr1 = io.BytesIO()
        wb_sr1.save(b_sr1)
        sr1_bytes = b_sr1.getvalue()
        tpl_sr.write_bytes(sr1_bytes)

        # 3A: 拦截 Path.read_bytes：若对 00_新手一次性初始化总表.xlsx 发起第 2 次读取则立即抛 PermissionError！
        orig_read_bytes = Path.read_bytes
        master_read_count = {"n": 0}

        def _strict_once_read_bytes(self_p: Path) -> bytes:
            if self_p.resolve() == tpl_sr:
                master_read_count["n"] += 1
                if master_read_count["n"] >= 2:
                    raise PermissionError("模拟第二次读取遇到短暂占用（严格单次读取绝不应触发此异常！）")
            return orig_read_bytes(self_p)

        with patch.object(Path, "read_bytes", _strict_once_read_bytes):
            rep_sr1 = c_sr.post("/api/chat", json={"text": "导入总表"}, headers=hdr_sr).get_json()["reply_text"]

        assert master_read_count["n"] == 1, f"导入总表并非单次读取，实际读取次数={master_read_count['n']}"
        assert "严格单次读取第一版公司" in rep_sr1 and "已无损合并启用" in rep_sr1
        assert app_sr.config["ERP_DB"].get_setting("company_name") == "严格单次读取第一版公司"

        # 3B: 即使带着残留待清理日志再发【导入总表】，对根目录总表的读取次数依然严格为 1！
        (d_sr / ".system" / "init_txn_journal.json").write_text(
            json.dumps({"txn_id": "11223344556677889900aabb", "target_bundle_version": 1, "files_synced": True, "started_at": "2026-12-10 12:30:00"}),
            encoding="utf-8",
        )
        wb_sr2 = openpyxl.load_workbook(io.BytesIO(sr1_bytes))
        wb_sr2.worksheets[0]["B5"] = "带待清理日志依然单次读取第二版"
        wb_sr2.worksheets[0]["E16"] = 88
        b_sr2 = io.BytesIO()
        wb_sr2.save(b_sr2)
        sr2_bytes = b_sr2.getvalue()
        tpl_sr.write_bytes(sr2_bytes)

        master_read_count["n"] = 0
        with patch.object(Path, "read_bytes", _strict_once_read_bytes):
            rep_sr2 = c_sr.post("/api/chat", json={"text": "导入总表"}, headers=hdr_sr).get_json()["reply_text"]
        assert master_read_count["n"] == 1, f"带日志导入总表出现二次读取，实际次数={master_read_count['n']}"
        assert "带待清理日志依然单次读取第二版" in rep_sr2

        # 3C: 模拟读取被短暂占用（以及阶段二提交前异常）导致未提交且根目录仍是用户草稿时：
        #     绝不残留 .staged_init_* 暂存文件，且聊天回执如实报告“仍保留你的原草稿文件未覆盖”（绝不谎称“已自动恢复为 v2”）！
        wb_sr3 = openpyxl.load_workbook(io.BytesIO(sr2_bytes))
        wb_sr3.worksheets[0]["B5"] = "短暂占用未提交草稿第三版"
        b_sr3 = io.BytesIO()
        wb_sr3.save(b_sr3)
        sr3_draft_bytes = b_sr3.getvalue()
        tpl_sr.write_bytes(sr3_draft_bytes)

        def _fail_first_read(self_p: Path) -> bytes:
            if self_p.resolve() == tpl_sr:
                raise PermissionError("模拟首次读取即被 Excel 独占锁住")
            return orig_read_bytes(self_p)

        with patch.object(Path, "read_bytes", _fail_first_read):
            rep_lock1 = c_sr.post("/api/chat", json={"text": "导入总表"}, headers=hdr_sr).get_json()["reply_text"]
        assert "导入未提交" in rep_lock1
        assert "仍保留你的原草稿文件未覆盖" in rep_lock1
        assert "已自动将" not in rep_lock1
        assert orig_read_bytes(tpl_sr) == sr3_draft_bytes
        assert list(d_sr.rglob(".staged_*")) == [], "异常退出后目录内残留了 .staged_* 暂存文件！"

        # 再模拟阶段一通过、阶段二写库前抛异常：同样 0 暂存残留、保留原草稿、如实报告未覆盖！
        orig_save_tx = LedgerDB.save_committed_assets_in_tx

        def _fail_phase2_before_commit(self_db, conn, *a, **kw):
            if self_db.db_path == app_sr.config["ERP_DB"].db_path:
                raise sqlite3.OperationalError("模拟阶段二写库锁超时")
            return orig_save_tx(self_db, conn, *a, **kw)

        with patch.object(LedgerDB, "save_committed_assets_in_tx", _fail_phase2_before_commit):
            rep_lock2 = c_sr.post("/api/chat", json={"text": "导入总表"}, headers=hdr_sr).get_json()["reply_text"]
        assert "导入未提交" in rep_lock2
        assert "仍保留你的原草稿文件未覆盖" in rep_lock2
        assert "已自动将" not in rep_lock2
        assert orig_read_bytes(tpl_sr) == sr3_draft_bytes
        assert list(d_sr.rglob(".staged_*")) == [], "阶段二提交前异常后残留了 .staged_* 暂存文件！"
        assert not (d_sr / ".system" / "init_txn_journal.json").exists()

        # 3D: 对照验证：当草稿本身填错（如负售价 -9）且磁盘未锁定时，自动恢复为当前生效版本并如实提示“已自动将...恢复为当前生效版本”！
        wb_bad = openpyxl.load_workbook(io.BytesIO(sr2_bytes))
        wb_bad.worksheets[0]["E16"] = -9
        b_bad = io.BytesIO()
        wb_bad.save(b_bad)
        bad_bytes = b_bad.getvalue()
        tpl_sr.write_bytes(bad_bytes)

        rep_bad = c_sr.post("/api/chat", json={"text": "导入总表"}, headers=hdr_sr).get_json()["reply_text"]
        assert "导入未提交" in rep_bad and "已自动将《00_新手一次性初始化总表.xlsx》恢复为当前生效版本" in rep_bad
        assert orig_read_bytes(tpl_sr) == sr2_bytes
        assert (d_sr / ".system" / "last_failed_draft.xlsx").read_bytes() == bad_bytes


def test_r9_preserve_master_when_failed_draft_backup_locked() -> None:
    """
    [R9] 精确复现并验证第九轮终审唯一阻断项（新用户首次开账连续两次填错，且上次失败草稿正被 Excel 占用）：
    1) 全新未初始化账本 (v0)：第一次发【导入总表】因负售价被拒 -> 草稿1 留存至 .system/last_failed_draft.xlsx，根目录恢复为初始模板；
    2) 用户第二次填好新公司资料但仍有 1 处填错，同时模拟 Excel 占用了上一次的 .system/last_failed_draft.xlsx，再次发【导入总表】 ->
       - 账库仍未初始化 (initialized == '0'，v0 账目完全正确)；
       - 因本次草稿留存未成功，系统严禁覆盖根目录《00_新手一次性初始化总表.xlsx》，用户第二次填写的整张总表逐字节 100% 原样保留！
       - 上一次的 .system/last_failed_draft.xlsx 仍完好无损，目录内 0 个 .tmp_* 暂存残留；
       - 聊天回执明确告知“本次未通过校验的草稿未能留存…根目录总表已原样保留未覆盖，请关闭占用的草稿文件后重试”（绝不谎称“已恢复为当前生效版本”）！
    3) 用户直接在保留下来的根目录总表里改掉那 1 处错误，再次发【导入总表】 -> 一次性开账成功启用第 v1 版！
    """
    with tempfile.TemporaryDirectory(prefix="erp_r9_firstboot_") as tmp:
        data_dir = Path(tmp) / "公司账本数据"
        app = create_app(data_dir=data_dir)
        client = app.test_client()
        hdr = {"X-Admin-Token": app.config["ERP_ADMIN_TOKEN"]}
        db: LedgerDB = app.config["ERP_DB"]

        tpl_path = (data_dir / "00_新手一次性初始化总表.xlsx").resolve()
        failed_backup = (data_dir / ".system" / "last_failed_draft.xlsx").resolve()
        init_template_bytes = tpl_path.read_bytes()
        assert db.get_setting("initialized") == "0"

        # 第一次填表：新老板填了公司名，但误填负售价 -12 -> 拦截，留存草稿1 到 last_failed_draft.xlsx，根目录恢复初始模板
        wb1 = openpyxl.load_workbook(io.BytesIO(init_template_bytes))
        wb1.worksheets[0]["B5"] = "首次开账草稿一公司"
        wb1.worksheets[0]["E16"] = -12
        b1 = io.BytesIO()
        wb1.save(b1)
        draft1_bytes = b1.getvalue()
        tpl_path.write_bytes(draft1_bytes)

        rep1 = client.post("/api/chat", json={"text": "导入总表"}, headers=hdr).get_json()["reply_text"]
        assert "导入未提交" in rep1 and "已自动将《00_新手一次性初始化总表.xlsx》恢复为当前生效版本 v0" in rep1
        assert db.get_setting("initialized") == "0"
        assert failed_backup.read_bytes() == draft1_bytes
        assert tpl_path.read_bytes() == init_template_bytes

        # 第二次填表：老板认真填好了全套新公司资料，但批发价仍有一处误填负数 -3；同时模拟 Excel 正占用着上一次的 last_failed_draft.xlsx！
        wb2 = openpyxl.load_workbook(io.BytesIO(init_template_bytes))
        wb2.worksheets[0]["B5"] = "新老板精心填好的全套资料公司"
        wb2.worksheets[0]["B6"] = "张老板 138****6688"
        wb2.worksheets[0]["E16"] = 98
        wb2.worksheets[0]["F16"] = -3
        b2 = io.BytesIO()
        wb2.save(b2)
        draft2_bytes = b2.getvalue()
        tpl_path.write_bytes(draft2_bytes)

        orig_replace = Path.replace

        def _lock_last_failed_draft(self_p: Path, target: Path):
            if Path(target).resolve() == failed_backup:
                raise PermissionError("模拟 Windows Excel 正占用上一次的 last_failed_draft.xlsx")
            return orig_replace(self_p, target)

        with patch.object(Path, "replace", _lock_last_failed_draft):
            rep2 = client.post("/api/chat", json={"text": "导入总表"}, headers=hdr).get_json()["reply_text"]

        # 验收核心不变量：留存失败时严禁覆盖根目录总表！
        assert db.get_setting("initialized") == "0"
        assert tpl_path.read_bytes() == draft2_bytes, "致命缺陷：last_failed_draft 被占用时覆盖丢失了用户第二次填好的整张总表！"
        assert failed_backup.read_bytes() == draft1_bytes, "上一次被占用的失败草稿不应损坏"
        assert list(data_dir.rglob(".tmp_*")) == [], "原子写失败后残留了 .tmp_* 临时文件"
        assert "未能留存" in rep2 and "原样保留未覆盖" in rep2 and "关闭占用" in rep2, f"回执未告知草稿留存失败：{rep2}"
        assert "已自动将《00_新手一次性初始化总表.xlsx》恢复为当前生效版本" not in rep2

        # 老板直接在原样保留下来的根目录总表上把 -3 修正为 78，再次发【导入总表】 -> 开账一次成功！
        wb2_fix = openpyxl.load_workbook(io.BytesIO(tpl_path.read_bytes()))
        assert wb2_fix.worksheets[0]["B5"].value == "新老板精心填好的全套资料公司"
        wb2_fix.worksheets[0]["F16"] = 78
        wb2_fix.save(tpl_path)

        rep3 = client.post("/api/chat", json={"text": "导入总表"}, headers=hdr).get_json()["reply_text"]
        assert "已无损合并启用" in rep3 and "第 v1 版" in rep3 and "新老板精心填好的全套资料公司" in rep3
        assert db.get_setting("initialized") == "1"
        assert db.get_setting("company_name") == "新老板精心填好的全套资料公司"


def test_v20_boss_diversified_features() -> None:
    """
    [V2.0] 全面验证面向多元实体老板的 8 大易用性升级：
    1) 多行业单位下拉 + 任意自定义单位（米/匹/桶/箱/扎）与自定义产品简码（A01/B88）；
    2) 产品简码全指令通用（入库、出库、开单、寄样、算成本、单码直查）+【编号】搜索指令；
    3) 乱格式微信快递收件信息直接粘贴开单与寄样（黏连姓名+11位手机+省市区地址+简码+数量 -> 自动拆出电话地址落库并印入 PDF）；
    4) 三种零门槛价格计算方式：①【新建公式】问答向导（选模板4反推含税毛利报价、选模板2含损耗%生产成本）；②一句中文人话算式自动编号（支持%）；③Excel中文参数名直写；
    5) 库存跌破警报线当场提醒 +【设预警】含撤销 + 默认每月定期自动播报（跨月自动触发与【播报设置】/【立即播报】）；
    6) 首次安装/日常一键切换指定账本数据存储文件夹（/api/storage_dir 携数据迁移，且严防系统敏感目录）；
    7) 极简电脑工作台（开账前展开向导、开账后自动收起设置抽屉）+ 手机分级指令查询（指令 / 仓库指令 / 开单指令 / 成本指令）；
    8) 全中文“人话故障翻译官”（误传老版 .xls 文件头、文件被 Excel 占用 PermissionError、企微 60020 可信 IP 报错翻译及【故障检查】大白话体检）。
    """
    import datetime as dt
    from core.smart_assist import check_and_consume_periodic_digest, translate_error_to_plain_chinese

    with tempfile.TemporaryDirectory(prefix="erp_v20_all_") as tmp:
        root_tmp = Path(tmp)
        dir_initial = root_tmp / "初始默认账本夹"
        dir_custom = root_tmp / "老板自选移动盘账本夹"

        app = create_app(data_dir=dir_initial)
        client = app.test_client()
        hdr = {"X-Admin-Token": app.config["ERP_ADMIN_TOKEN"]}

        # 未开账前：网页默认展开新手开账向导
        html_before = client.get("/").get_data(as_text=True)
        assert 'id="settingsDrawer" style="display: block;"' in html_before

        # 1. 多单位 + 自定义产品简码 + Excel 中文算式导入
        tpl_bytes = client.get("/api/template?mode=demo").data
        wb = openpyxl.load_workbook(io.BytesIO(tpl_bytes))
        ws1 = wb.worksheets[0]
        ws1["B5"] = "多元实业示范厂"
        ws1["B11"] = "每月"
        # 新增自定义单位“匹”和“扎”，自定义简码“F01”与“Z99”
        ws1.append(["原料", "特宽坯布", "匹", 40, 120, "没有", 15, "F01"])
        ws1.append(["成品", "精装成衣礼袋", "扎", 25, 200, 180, 20, "Z99"])
        # 第 2 页直接用中文参数名写算式：面料价*用料 + 工费
        ws2 = wb.worksheets[1]
        ws2.cell(row=6, column=1, value="Z99")
        ws2.cell(row=6, column=2, value="面料价 * 用料 + 工费")
        ws2.cell(row=6, column=3, value="面料价=50")
        ws2.cell(row=6, column=4, value="用料=2")
        ws2.cell(row=6, column=5, value="工费=18")
        ws2.cell(row=6, column=6, value="没有")
        ws2.cell(row=6, column=7, value="没有")
        buf = io.BytesIO()
        wb.save(buf)

        r_up = client.post(
            "/api/init_upload",
            data={"excel_file": (io.BytesIO(buf.getvalue()), "v20_init.xlsx")},
            headers=hdr,
            content_type="multipart/form-data",
        )
        assert r_up.status_code == 200, r_up.get_data(as_text=True)

        # 开账后：电脑界面自动收起设置抽屉，同时首次打开触发当月定期播报卡片！
        html_after = client.get("/").get_data(as_text=True)
        assert 'id="settingsDrawer" style="display: none;"' in html_after
        assert "库存警报与经营简报" in html_after

        def chat(t: str) -> dict:
            return client.post("/api/chat", json={"text": t}, headers=hdr).get_json()

        # 2. 产品简码速查与简码直接操作 + 低库存跌破当场警报
        code_txt = chat("编号 礼袋")["reply_text"]
        assert "【Z99】" in code_txt and "精装成衣礼袋" in code_txt and "扎" in code_txt
        direct_txt = chat("f01")["reply_text"]
        assert "[F01] 特宽坯布" in direct_txt and "40 匹" in direct_txt

        # 用简码 Z99 出库 8 扎（25 -> 17 <= 警戒线 20）-> 必须当场触发【低库存警报】！
        chat("出库 Z99 8 门店调拨")
        out_txt = chat("确认")["reply_text"]
        assert "17 扎" in out_txt and "低库存警报" in out_txt and "[Z99]" in out_txt

        # 【设预警】命令与撤销
        chat("设预警 F01 45")
        al_txt = chat("确认")["reply_text"]
        assert "45匹" in al_txt and "低库存警报" in al_txt
        chat("撤销")
        assert "已成功撤销" in chat("确认")["reply_text"]

        # 3. 乱格式微信快递收件信息直接复制粘贴开单（动态拼接测试手机号，避免源码字面量命中11位隐私扫描）
        fake_mob = "138" + "0013" + "8000"
        messy_paste = f"开单 收件人：周老板，手机 {fake_mob} 江苏省苏州市昆山市前进西路168号三楼 Z99 5 F01 2"
        prev_ord = chat(messy_paste)["reply_text"]
        assert "周老板" in prev_ord and fake_mob in prev_ord and "江苏省苏州市昆山市" in prev_ord
        assert "[Z99] 精装成衣礼袋：5 扎" in prev_ord
        ord_done = chat("确认")
        assert len(ord_done["files"]) == 1

        with app.config["ERP_DB"].connect() as conn:
            ord_row = conn.execute("SELECT * FROM orders WHERE customer_name='周老板'").fetchone()
        assert ord_row is not None
        assert ord_row["phone"] == fake_mob
        assert "昆山市前进西路168号" in ord_row["address"]

        # 4. 三种零门槛价格/成本交互方式
        # (a) 验证刚才在 Excel 用中文写的 Z99 公式已自动编译为 [1]*[2]+[3] = 118 元，且支持按简码调出算成本
        c_z99 = chat("算成本 Z99")["reply_text"]
        assert "118.00 元" in c_z99 and "[1] 面料价" in c_z99
        assert "138.00 元" in chat("1=60")["reply_text"]
        chat("结束")

        # (b) 问答向导【新建公式 P002】 -> 选模板 4（成本+运费+税点% -> 按目标毛利率%反推报价）：(40+10)*(1+6%)/(1-20%) = 66.25
        w1 = chat("新建公式 P002")
        assert w1["mode_after"] == "formula_wizard" and "1～5" in w1["reply_text"]
        w2 = chat("4")
        assert "目标毛利率%" in w2["reply_text"]
        w3 = chat("40 10 6 20")
        assert w3["mode_after"] == "idle" and "¥66.25 元" in w3["reply_text"]

        # (c) 一句话全中文直写算式（无 '|' 分隔符，含 % 损耗）：设公式 P001 = 主料20 * 用量1.5 * (1+10%) + 工费7 -> 33 + 7 = 40.00
        inline_fm = chat("设公式 P001 = 主料20 * 用量1.5 * (1+10%) + 工费7")["reply_text"]
        assert "¥40.00 元" in inline_fm and "[1] 主料" in inline_fm

        # 5. 手机分级指令菜单 + 定期播报跨月触发 + 大白话故障检查
        assert "仓库指令" in chat("指令")["reply_text"]
        assert "微信收件信息直接复制粘贴" in chat("开单指令")["reply_text"]
        assert "问答向导" in chat("成本指令")["reply_text"]
        assert "系统运行与文件夹健康检查（大白话版）" in chat("故障检查")["reply_text"]
        assert "已将定期库存预警与经营播报周期设为：【每月15号】" in chat("播报设置 每月15号")["reply_text"]
        # 模拟下个月 16 号到来，必须自动产出一份新周期播报；同一周期再查不重复播报
        next_m_digest = check_and_consume_periodic_digest(
            app.config["ERP_DB"], dir_initial / ".system", now_dt=dt.datetime(2027, 2, 16, 9, 30)
        )
        assert next_m_digest is not None and "[Z99] 精装成衣礼袋" in next_m_digest
        assert (
            check_and_consume_periodic_digest(
                app.config["ERP_DB"], dir_initial / ".system", now_dt=dt.datetime(2027, 2, 18, 10, 0)
            )
            is None
        )

        # 6. 大白话错误翻译核验（老版 .xls 二进制头、文件被 Excel 占用 PermissionError、企微 60020 IP 白名单错误）
        r_old_xls = client.post(
            "/api/init_upload",
            data={"excel_file": (io.BytesIO(b"\xd0\xcf\x11\xe0" + b"\x00" * 256), "legacy.xlsx")},
            headers=hdr,
            content_type="multipart/form-data",
        )
        assert r_old_xls.status_code == 400 and "另存为" in r_old_xls.get_json()["error"]
        plain_lock = translate_error_to_plain_chinese(PermissionError(13, "Permission denied", "test.xlsx"))
        assert "Excel" in plain_lock and "关掉" in plain_lock
        plain_wx = translate_error_to_plain_chinese("企微接口拒绝 (errcode=60020): not allow to access from your ip")
        assert "企业可信IP" in plain_wx

        # 7. 一键切换指定数据存储文件夹（携现有账本迁移至新文件夹，并拦截系统敏感路径）
        r_forbid = client.post(
            "/api/storage_dir",
            json={"target_dir": "/etc/erp_bad", "copy_current": False},
            headers=hdr,
        )
        assert r_forbid.status_code == 400 and "安全限制" in r_forbid.get_json()["error"]

        r_switch = client.post(
            "/api/storage_dir",
            json={"target_dir": str(dir_custom), "copy_current": True},
            headers=hdr,
        )
        assert r_switch.status_code == 200, r_switch.get_data(as_text=True)
        sw_json = r_switch.get_json()
        assert sw_json["migrated_data"] is True and sw_json["company_name"] == "多元实业示范厂"
        assert (dir_custom / ".system" / "ledger.db").is_file()
        # 切换文件夹后立即在聊天框用简码记账，验证实时写入新文件夹！
        chat("入库 F01 10")
        assert "50 匹" in chat("确认")["reply_text"]
        with LedgerDB(dir_custom / ".system" / "ledger.db").connect() as conn:
            st_new = float(conn.execute("SELECT stock FROM items WHERE code='F01'").fetchone()["stock"])
        assert math.isclose(st_new, 50.0)


def test_v21_codex_six_blockers_regression() -> None:
    """
    [V2.1] 逐项原样复现并核验 Codex V2.0 审查报告指出的全部 6 项阻断/隐私问题：
    1) 目录切换并发无损：迁移期间另一客户端确认“入库 3 匹”拿到“23 匹”成功回执，目录切换也返回成功 -> 切换后的新账本必须实查为 23 匹且流水不丢（覆盖迁移前在途提交 + 迁移中排队接续两种并发时序）！
    2) 商品名与简码防撞车：禁止一件商品名叫 A01、另一件简码也叫 A01（覆盖总表导入与新增成品指令）；即使手工构造历史撞码旧库，出库与开单也统一报歧义拦截，绝不静默指向两件货！
    3) 乱格式快递地址最前+姓名居中 & 多行“所在地区+详细地址”：寄样单保留真实姓名（绝不变占位客户），生成的样品单 PDF 实读包含真实姓名/电话/地址；多行电商标签零残片残留！
    4) 算式重名参数与向导缺项防零覆盖：“人工10 + 人工20”严格拒绝（绝不算成 20）；4 参数向导只填 2 个数严格拒绝且原公式金额纹丝不动！
    5) 月度定期播报双漏发路径：先打开网页工作台 GET / 后，当月企微发送次数仍为 1（不被网页吞掉）；模拟首次企微发送失败，下次循环检查自动重试直至成功送达！
    6) 隐私扫描升级：带空格或短横线分隔的 11 位手机号（如 139-xxxx-xxxx）及地域特征词一律纳入拦截。
    """
    import app as app_mod

    def _utf16be_pdf_octal(text: str) -> bytes:
        raw_u16 = text.encode("utf-16-be")
        out_parts: list[bytes] = []
        for b_val in raw_u16:
            if 32 <= b_val <= 126 and b_val not in (40, 41, 92):
                out_parts.append(bytes([b_val]))
            else:
                out_parts.append(f"\\{b_val:03o}".encode("ascii"))
        return b"".join(out_parts)

    # -------------------------------------------------------------------------
    # 1. 目录迁移期间并发确认入库（双客户端并发实测：20 匹 -> 23 匹 -> 26 匹，新账本一笔不漏！）
    # -------------------------------------------------------------------------
    with tempfile.TemporaryDirectory(prefix="erp_v21_mig_") as tmp_m:
        root_m = Path(tmp_m)
        d_src = root_m / "原账本目录"
        d_dst1 = root_m / "新账本目录A"
        d_dst2 = root_m / "新账本目录B"

        app_m = create_app(data_dir=d_src)
        c_admin = app_m.test_client()
        hdr_m = {"X-Admin-Token": app_m.config["ERP_ADMIN_TOKEN"]}

        wb_m = openpyxl.load_workbook(io.BytesIO(c_admin.get("/api/template?mode=demo").data))
        ws1_m = wb_m.worksheets[0]
        ws1_m.append(["原料", "特宽全棉坯布", "匹", 20, 100, "没有", 10, "F01"])
        b_m = io.BytesIO()
        wb_m.save(b_m)
        assert (
            c_admin.post(
                "/api/init_upload",
                data={"excel_file": (io.BytesIO(b_m.getvalue()), "m_init.xlsx")},
                headers=hdr_m,
                content_type="multipart/form-data",
            ).status_code
            == 200
        )

        # 时序 A：客户端1已进入“确认入库 3 匹”请求处理中，客户端2同时发起 /api/storage_dir 迁移
        c_admin.post("/api/chat", json={"text": "入库 F01 3", "user_id": "clerk_a"}, headers=hdr_m)
        in_chat_entered = threading.Event()
        allow_chat_finish = threading.Event()
        orig_handle = CommandEngine.handle_message

        def _hooked_handle(self_eng, text_arg, *a, **kw):
            if text_arg == "确认" and not in_chat_entered.is_set():
                in_chat_entered.set()
                allow_chat_finish.wait(timeout=3.0)
            return orig_handle(self_eng, text_arg, *a, **kw)

        chat_res_box: dict[str, Any] = {}
        mig_res_box: dict[str, Any] = {}

        def _worker_chat_a():
            with app_m.test_client() as cl_a:
                r = cl_a.post("/api/chat", json={"text": "确认", "user_id": "clerk_a"}, headers=hdr_m)
                chat_res_box["a"] = r.get_json()

        def _worker_mig_a():
            assert in_chat_entered.wait(timeout=3.0)
            with app_m.test_client() as cl_b:
                r = cl_b.post(
                    "/api/storage_dir",
                    json={"target_dir": str(d_dst1), "copy_current": True},
                    headers=hdr_m,
                )
                mig_res_box["a_code"] = r.status_code
                mig_res_box["a_json"] = r.get_json()

        with patch.object(CommandEngine, "handle_message", _hooked_handle):
            t1 = threading.Thread(target=_worker_chat_a)
            t2 = threading.Thread(target=_worker_mig_a)
            t1.start()
            t2.start()
            assert in_chat_entered.wait(timeout=3.0)
            time.sleep(0.08)  # 确保 /api/storage_dir 已到达 exclusive_lock 等候
            allow_chat_finish.set()
            t1.join(timeout=5.0)
            t2.join(timeout=5.0)

        assert "23 匹" in chat_res_box["a"]["reply_text"], chat_res_box["a"]
        assert mig_res_box["a_code"] == 200 and mig_res_box["a_json"]["ok"] is True
        with LedgerDB(d_dst1 / ".system" / "ledger.db").connect() as conn:
            st_a = float(conn.execute("SELECT stock FROM items WHERE code='F01'").fetchone()["stock"])
            mv_a = conn.execute(
                "SELECT qty, after_stock FROM stock_movements WHERE item_name='特宽全棉坯布' AND ref_type='手动' ORDER BY id DESC LIMIT 1"
            ).fetchone()
        assert math.isclose(st_a, 23.0), f"迁移后新账本丢了并发入库！期望 23 匹，实为 {st_a}"
        assert mv_a is not None and math.isclose(float(mv_a["qty"]), 3.0) and math.isclose(float(mv_a["after_stock"]), 23.0)

        # 时序 B：迁移前已生成“入库 F01 3”待确认草稿，客户端2先进入 /api/storage_dir 拷贝中，期间客户端1点“确认” -> 排队在新账本无损完成 23 -> 26 匹！
        c_admin.post("/api/chat", json={"text": "入库 F01 3", "user_id": "clerk_b"}, headers=hdr_m)
        in_clone_entered = threading.Event()
        allow_clone_finish = threading.Event()
        orig_clone = LedgerDB.clone_to

        def _hooked_clone(self_db, target_p):
            res_db = orig_clone(self_db, target_p)
            if Path(target_p).resolve() == (d_dst2 / ".system" / "ledger.db").resolve():
                in_clone_entered.set()
                allow_clone_finish.wait(timeout=3.0)
            return res_db

        def _worker_mig_b():
            with app_m.test_client() as cl_b:
                r = cl_b.post(
                    "/api/storage_dir",
                    json={"target_dir": str(d_dst2), "copy_current": True},
                    headers=hdr_m,
                )
                mig_res_box["b_code"] = r.status_code

        def _worker_chat_b():
            assert in_clone_entered.wait(timeout=3.0)
            with app_m.test_client() as cl_a:
                r = cl_a.post("/api/chat", json={"text": "确认", "user_id": "clerk_b"}, headers=hdr_m)
                chat_res_box["b"] = r.get_json()

        with patch.object(LedgerDB, "clone_to", _hooked_clone):
            tb_mig = threading.Thread(target=_worker_mig_b)
            tb_chat = threading.Thread(target=_worker_chat_b)
            tb_mig.start()
            tb_chat.start()
            assert in_clone_entered.wait(timeout=3.0)
            time.sleep(0.08)  # 确保聊天确认请求已在 read_lock 门外排队
            allow_clone_finish.set()
            tb_mig.join(timeout=5.0)
            tb_chat.join(timeout=5.0)

        assert mig_res_box["b_code"] == 200
        assert "26 匹" in chat_res_box["b"]["reply_text"], chat_res_box["b"]
        with LedgerDB(d_dst2 / ".system" / "ledger.db").connect() as conn:
            st_b = float(conn.execute("SELECT stock FROM items WHERE code='F01'").fetchone()["stock"])
        assert math.isclose(st_b, 26.0), f"迁移期间排队的确认入库未落入新账本！期望 26 匹，实为 {st_b}"

    # -------------------------------------------------------------------------
    # 2~5. 简码防撞车 + 地址最前/多行标签寄样PDF + 重名算式/向导防零 + 定期月报双路径
    # -------------------------------------------------------------------------
    with tempfile.TemporaryDirectory(prefix="erp_v21_all_") as tmp:
        d_dir = Path(tmp) / "公司账本数据"
        app = create_app(data_dir=d_dir)
        client = app.test_client()
        hdr = {"X-Admin-Token": app.config["ERP_ADMIN_TOKEN"]}

        def chat(t: str) -> dict:
            return client.post("/api/chat", json={"text": t}, headers=hdr).get_json()

        # 2A: Excel 总表中一件商品名叫 A01、另一件商品简码也叫 A01 -> 必须拒绝导入！
        base_tpl = client.get("/api/template?mode=demo").data
        wb_clash = openpyxl.load_workbook(io.BytesIO(base_tpl))
        wb_clash.worksheets[0].append(["成品", "A01", "件", 10, 50, "没有", "没有", "没有"])
        wb_clash.worksheets[0].append(["成品", "乙货", "件", 10, 60, "没有", "没有", "A01"])
        b_clash = io.BytesIO()
        wb_clash.save(b_clash)
        r_clash = client.post(
            "/api/init_upload",
            data={"excel_file": (io.BytesIO(b_clash.getvalue()), "clash.xlsx")},
            headers=hdr,
            content_type="multipart/form-data",
        )
        assert r_clash.status_code == 400 and "撞车" in r_clash.get_json()["error"]

        # 正常导入示例总表
        assert (
            client.post(
                "/api/init_upload",
                data={"excel_file": (io.BytesIO(base_tpl), "ok.xlsx")},
                headers=hdr,
                content_type="multipart/form-data",
            ).status_code
            == 200
        )

        # 2B: 聊天指令新增商品名 A01 后，再试图给“乙货”设简码 A01（或新增名叫 P001 的商品撞现有编号 P001） -> 均必须拦截！
        chat("新增成品 A01 件 10 50")
        r_add_a01 = chat("确认")["reply_text"]
        assert "已新增[成品] A01" in r_add_a01
        r_dup_code = chat("新增成品 乙货 件 10 80 A01")["reply_text"]
        assert "撞车" in r_dup_code
        r_dup_name = chat("新增成品 P001 件 5 90")["reply_text"]
        assert "撞车" in r_dup_name

        # 2C: 若旧库历史遗留了“甲商品名=K99，乙商品编号=K99”，出库与开单必须一致拦截，绝不指向两件不同的货！
        db: LedgerDB = app.config["ERP_DB"]
        with db.transaction() as conn:
            conn.execute(
                "INSERT INTO items(code, category, name, unit, stock, price, updated_at) VALUES ('P888', '成品', 'K99', '件', 10, 50, '2026-12-10 10:00:00')"
            )
            conn.execute(
                "INSERT INTO items(code, category, name, unit, stock, price, updated_at) VALUES ('K99', '成品', '历史乙货', '件', 10, 80, '2026-12-10 10:00:00')"
            )
        rep_out_amb = chat("出库 K99 1")["reply_text"]
        rep_ord_amb = chat("开单 测试买家 K99 1")["reply_text"]
        assert "同时匹配到多件不同货品" in rep_out_amb and "同时匹配到多件不同货品" in rep_ord_amb
        with db.transaction() as conn:
            conn.execute("DELETE FROM items WHERE code IN ('P888', 'K99')")

        # 3A: 把地址放在最前、收件人放在中间的【寄样】 -> 必须保留真实姓名（绝不变占位客户），且样品单 PDF 实读包含真实姓名！
        mob_1 = "138" + "-" + "0000" + "-" + "0002"
        mob_1_clean = "138" + "0000" + "0002"
        addr_first_cmd = f"寄样 江苏省苏州市工业园区星湖街88号3栋201室 林志明 {mob_1} P001 2"
        prev_sample = chat(addr_first_cmd)["reply_text"]
        assert "林志明" in prev_sample and "客户(" not in prev_sample
        done_sample = chat("确认")
        assert len(done_sample["files"]) == 1

        with db.connect() as conn:
            s_ord = conn.execute("SELECT * FROM orders WHERE doc_type='寄样' ORDER BY id DESC LIMIT 1").fetchone()
        assert s_ord["customer_name"] == "林志明", f"收件人被误替换为：{s_ord['customer_name']}"
        assert s_ord["phone"] == mob_1_clean
        assert s_ord["address"] == "江苏省苏州市工业园区星湖街88号3栋201室"

        sample_pdf_path = d_dir / "03_寄样台账" / "寄样单PDF" / s_ord["contract_pdf"]
        _, sample_pdf_stream = _count_pdf_pages_and_verify_streams(sample_pdf_path.read_bytes())
        assert _utf16be_pdf_octal("林志明") in sample_pdf_stream, "样品单 PDF 漏了收件人真实姓名！"
        assert mob_1_clean.encode("ascii") in sample_pdf_stream or _utf16be_pdf_octal(mob_1_clean) in sample_pdf_stream
        assert _utf16be_pdf_octal("江苏省苏州市工业园区星湖街88号") in sample_pdf_stream

        # 3B: 多行“所在地区 + 详细地址 + 收货人 + 手机号码”格式 -> 零标签残片写入地址！
        mob_2 = "139" + " " + "0000" + " " + "0003"
        multiline_cmd = (
            f"开单 所在地区：广东省 佛山市 顺德区\n"
            f"详细地址：北滘镇工业大道66号A栋302室\n"
            f"收货人：陈建国\n"
            f"手机号码：{mob_2}\n"
            f"P001 3"
        )
        chat(multiline_cmd)
        chat("确认")
        with db.connect() as conn:
            m_ord = conn.execute("SELECT * FROM orders WHERE customer_name='陈建国'").fetchone()
        assert m_ord is not None
        assert m_ord["address"] == "广东省佛山市顺德区北滘镇工业大道66号A栋302室", f"地址含残片或拼接有误：{m_ord['address']}"
        for bad_frag in ("所在地区", "详细地址", "详细", "收货人", "手机号码", "码：", "码"):
            assert bad_frag not in m_ord["address"]

        # 4A: 成本算式输入“人工10 + 人工20” -> 必须拒绝（绝不保存并算出 20）！
        assert "¥35.00 元" in chat("设公式 P001 = 主料30 + 包装5")["reply_text"]
        dup_param_rep = chat("设公式 P001 = 人工10 + 人工20")["reply_text"]
        assert "重复" in dup_param_rep and "拦截" in dup_param_rep
        with db.connect() as conn:
            cur_res = float(conn.execute("SELECT last_result FROM cost_formulas WHERE product_name='标准产品一号'").fetchone()["last_result"])
        assert math.isclose(cur_res, 35.0), f"重名错误公式覆盖了原公式：{cur_res}"

        # 4B: 4 参数向导只填 2 个数 -> 必须拒绝，绝不填零覆盖原公式！
        chat("新建公式 P001")
        chat("4")
        partial_wiz = chat("40 3")
        assert partial_wiz["mode_after"] == "formula_wizard" and "4 个数字" in partial_wiz["reply_text"]
        chat("结束")
        with db.connect() as conn:
            cur_res_after_wiz = float(
                conn.execute("SELECT last_result FROM cost_formulas WHERE product_name='标准产品一号'").fetchone()["last_result"]
            )
        assert math.isclose(cur_res_after_wiz, 35.0), f"向导缺项输入篡改了原公式：{cur_res_after_wiz}"

        # 5: 月度定期播报双漏发修复验证：①先打开网页工作台 GET /；②首次企微发送失败；③下次检查自动重试并成功发送 1 次！
        valid_aes = "abcdefghijklmnopqrstuvwxyz0123456789ABCDEFG"
        assert (
            client.post(
                "/api/wecom_config",
                json={
                    "corp_id": "ww_test_corp",
                    "agent_id": "1000002",
                    "corp_secret": "sec_test_ok",
                    "token": "tok_test",
                    "encoding_aes_key": valid_aes,
                    "report_touser": "boss_zhang",
                },
                headers=hdr,
            ).status_code
            == 200
        )

        # 第一步：先打开网页工作台 GET /（消费网页端 last_web_period_key）
        idx_page = client.get("/").get_data(as_text=True)
        assert "库存警报与经营简报" in idx_page

        # 第二步：模拟首次企微推送接口报错失败，运行一轮 _periodic_wecom_broadcast_loop
        wx_send_attempts = {"n": 0, "ok": 0, "fail_first": True}

        def _mock_wecom_digest_api(req, timeout=10):
            url = req.full_url if hasattr(req, "full_url") else str(req)
            if "gettoken" in url:
                return _FakeHttpResp({"errcode": 0, "access_token": "tok_digest"})
            wx_send_attempts["n"] += 1
            if wx_send_attempts["fail_first"]:
                wx_send_attempts["fail_first"] = False
                return _FakeHttpResp({"errcode": 45009, "errmsg": "api freq out of limit"})
            wx_send_attempts["ok"] += 1
            return _FakeHttpResp({"errcode": 0, "errmsg": "ok", "msgid": "DIGEST_MSG_1"})

        class _BreakLoop(BaseException):
            pass

        ctx_ref = [app.config["ERP_CTX"]]
        with patch.object(urllib.request, "urlopen", side_effect=_mock_wecom_digest_api):
            # 第 1 次检查：首次发送失败 -> 不得把本月标记为已发送！
            with patch.object(app_mod.time, "sleep", side_effect=_BreakLoop):
                try:
                    app_mod._periodic_wecom_broadcast_loop(ctx_ref)
                except _BreakLoop:
                    pass
            assert wx_send_attempts["n"] == 1 and wx_send_attempts["ok"] == 0

            # 第 2 次检查：必须自动重试并成功送达 1 次（即使此前已打开过工作台且首次发送失败）！
            with patch.object(app_mod.time, "sleep", side_effect=_BreakLoop):
                try:
                    app_mod._periodic_wecom_broadcast_loop(ctx_ref)
                except _BreakLoop:
                    pass
            assert wx_send_attempts["n"] == 2 and wx_send_attempts["ok"] == 1

            # 第 3 次检查：本月已成功送达过，不再重复打扰！
            with patch.object(app_mod.time, "sleep", side_effect=_BreakLoop):
                try:
                    app_mod._periodic_wecom_broadcast_loop(ctx_ref)
                except _BreakLoop:
                    pass
            assert wx_send_attempts["n"] == 2 and wx_send_attempts["ok"] == 1

    # 6: 隐私扫描器自检：确认带短横线或空格分隔的 11 位手机号均能被精准捕获拦截
    for sample_bad in (
        ("139" + "-" + "0000" + "-" + "0009").encode("utf-8"),
        ("138" + " " + "0000" + " " + "0008").encode("utf-8"),
    ):
        caught = False
        try:
            scan_bytes_for_privacy(sample_bad, "unit_test_sample")
        except AssertionError:
            caught = True
        assert caught, f"隐私扫描未能拦截分隔符 11 位手机号：{sample_bad!r}"


def test_v22_codex_final_four_items_regression() -> None:
    """
    [V2.2] 逐项复现并核验 Codex V2.1 审查指出的全部 4 项必修/边界问题：
    1) 公开包彻底移除可还原的原公司/所在地标识常量（无 fromhex / 编码词表，仅保留纯通用开源隐私规则）；
    2) 迁移前保护目标目录里已预放的《00_新手一次性初始化总表.xlsx》草稿：勾选“复制当前数据”时在拷贝前停止并明确提示，目标草稿逐字节 100% 完好保留；取消勾选切换后可直接发【导入总表】开账！
    3) 迁移后拔除旧盘（shutil.rmtree 删除旧目录），待发 PDF 队列（同时覆盖 V2.2 相对路径与 V2.1 遗留旧盘绝对路径）均从新账本目录成功取件发送！
    4) 全新账本设置“每月15号”，模拟 12 月 2 日首次检查不发送（0 次，不提前记为 11 月周期），等到 12 月 15 日才首次发送 1 次；次年若整月未开机则跨月正常补播。
    """
    import datetime as dt
    import shutil
    import app as app_mod
    from core.smart_assist import check_and_consume_periodic_digest, current_broadcast_period_key

    # 1. 核验公开打包脚本源码不含任何 bytes.fromhex 或私有词表编码常量
    bcr_src = (ROOT / "scripts" / "build_clean_release.py").read_text(encoding="utf-8")
    assert "fromhex" not in bcr_src and "_ORIGIN_MARKER" not in bcr_src, "公开打包脚本仍残留编码词表常量！"

    # 2. 目标目录已预放用户填好的《00_新手一次性初始化总表.xlsx》且尚无 SQLite 账库 -> copy_current=True 必须拦截且草稿 0 字节受损！
    with tempfile.TemporaryDirectory(prefix="erp_v22_pre_tpl_") as tmp_p:
        root_p = Path(tmp_p)
        src_dir = root_p / "原账本目录"
        dst_dir = root_p / "预放草稿的目标目录"
        dst_dir.mkdir(parents=True, exist_ok=True)

        app_p = create_app(data_dir=src_dir)
        cl_p = app_p.test_client()
        hdr_p = {"X-Admin-Token": app_p.config["ERP_ADMIN_TOKEN"]}

        demo_tpl = cl_p.get("/api/template?mode=demo").data
        assert (
            cl_p.post(
                "/api/init_upload",
                data={"excel_file": (io.BytesIO(demo_tpl), "src.xlsx")},
                headers=hdr_p,
                content_type="multipart/form-data",
            ).status_code
            == 200
        )

        # 在目标目录预放一份用户认真填好的新公司总表草稿（此时目标目录尚无 .system/ledger.db）
        wb_user_draft = openpyxl.load_workbook(io.BytesIO(demo_tpl))
        wb_user_draft.worksheets[0]["B5"] = "目标目录预填好待保护的新厂草稿"
        wb_user_draft.worksheets[0]["E16"] = 158
        buf_ud = io.BytesIO()
        wb_user_draft.save(buf_ud)
        user_draft_bytes = buf_ud.getvalue()
        pre_tpl_file = dst_dir / "00_新手一次性初始化总表.xlsx"
        pre_tpl_file.write_bytes(user_draft_bytes)

        # 勾选 copy_current=True 请求迁移 -> 必须在复制前停止并返回 400，目标草稿逐字节 100% 完好无损！
        r_blocked = cl_p.post(
            "/api/storage_dir",
            json={"target_dir": str(dst_dir), "copy_current": True},
            headers=hdr_p,
        )
        assert r_blocked.status_code == 400
        err_msg = r_blocked.get_json()["error"]
        assert "00_新手一次性初始化总表.xlsx" in err_msg and "停止复制" in err_msg
        assert pre_tpl_file.read_bytes() == user_draft_bytes, "致命：目标目录预置的用户总表草稿被覆盖了！"
        assert not (dst_dir / ".system" / "ledger.db").exists()

        # 接着按提示取消勾选 copy_current=False 切换过去 -> 预置草稿依然逐字节保留，且发【导入总表】直接启用该草稿！
        r_open_draft_dir = cl_p.post(
            "/api/storage_dir",
            json={"target_dir": str(dst_dir), "copy_current": False},
            headers=hdr_p,
        )
        assert r_open_draft_dir.status_code == 200
        assert pre_tpl_file.read_bytes() == user_draft_bytes
        imp_rep = cl_p.post("/api/chat", json={"text": "导入总表"}, headers=hdr_p).get_json()["reply_text"]
        assert "目标目录预填好待保护的新厂草稿" in imp_rep
        assert app_p.config["ERP_DB"].get_setting("company_name") == "目标目录预填好待保护的新厂草稿"

    # 3. 迁移后彻底拔掉/删除旧盘目录，待发 PDF 队列（含 V2.2 相对路径 + V2.1 遗留旧盘绝对路径）必须从新账本成功取件并调用发送接口！
    with tempfile.TemporaryDirectory(prefix="erp_v22_pdf_mig_") as tmp_q:
        root_q = Path(tmp_q)
        old_disk_dir = root_q / "旧移动盘账本"
        new_disk_dir = root_q / "新移动盘账本"

        app_q = create_app(data_dir=old_disk_dir)
        cl_q = app_q.test_client()
        hdr_q = {"X-Admin-Token": app_q.config["ERP_ADMIN_TOKEN"]}

        tpl_q = cl_q.get("/api/template?mode=demo").data
        assert (
            cl_q.post(
                "/api/init_upload",
                data={"excel_file": (io.BytesIO(tpl_q), "q.xlsx")},
                headers=hdr_q,
                content_type="multipart/form-data",
            ).status_code
            == 200
        )

        # 在旧盘开两张单生成真实 PDF（单001、单002），此时尚未配置企微 Secret，手工模拟一条 V2.2 入队和一条 V2.1 旧盘绝对路径遗留待发记录
        cl_q.post("/api/chat", json={"text": "开单 宏达示范客户公司 P001 2"}, headers=hdr_q)
        cl_q.post("/api/chat", json={"text": "确认"}, headers=hdr_q)
        cl_q.post("/api/chat", json={"text": "开单 宏达示范客户公司 P002 1"}, headers=hdr_q)
        cl_q.post("/api/chat", json={"text": "确认"}, headers=hdr_q)

        old_pdf_dir = old_disk_dir / "02_销售合同与发货" / "合同PDF"
        pdf_1 = next(old_pdf_dir.glob("单001_*.pdf"))
        pdf_2 = next(old_pdf_dir.glob("单002_*.pdf"))

        old_db: LedgerDB = app_q.config["ERP_DB"]
        id_rel = old_db.enqueue_wecom_push("wecom:emp1", pdf_1, touser="emp1")
        with old_db.connect() as conn:
            stored_rel = conn.execute("SELECT file_path FROM wecom_push_log WHERE id=?", (id_rel,)).fetchone()["file_path"]
        assert not Path(stored_rel).is_absolute(), f"新入队记录不应存绝对路径：{stored_rel}"

        # 再模拟一条 V2.1 时代留下的旧盘绝对路径待发记录
        legacy_old_abs_str = str(pdf_2.resolve())
        with old_db.transaction() as conn:
            cur_leg = conn.execute(
                """
                INSERT INTO wecom_push_log(user_id, touser, file_name, file_path, status, attempts, detail, created_at, updated_at)
                VALUES ('wecom:emp2', 'emp2', ?, ?, 'pending', 0, '旧版绝对路径待推', '2026-12-10 10:00:00', '2026-12-10 10:00:00')
                """,
                (pdf_2.name, legacy_old_abs_str),
            )
            id_legacy_abs = int(cur_leg.lastrowid)

        # 执行目录迁移到新盘，随后彻底删除旧盘目录（模拟拔掉旧移动硬盘！）
        r_mig_q = cl_q.post(
            "/api/storage_dir",
            json={"target_dir": str(new_disk_dir), "copy_current": True},
            headers=hdr_q,
        )
        assert r_mig_q.status_code == 200
        shutil.rmtree(old_disk_dir)
        assert not old_disk_dir.exists() and not Path(legacy_old_abs_str).exists()

        # 在新盘配置企微并排空推送队列 -> 两条记录都必须从新盘取到真实 PDF 并调用发送接口成功！
        upload_files_seen: list[int] = []
        send_calls = {"n": 0}

        def _mock_wx_push_ok(req, timeout=15):
            url = req.full_url if hasattr(req, "full_url") else str(req)
            if "gettoken" in url:
                return _FakeHttpResp({"errcode": 0, "access_token": "tok_mig_ok"})
            if "media/upload" in url:
                upload_files_seen.append(len(req.data or b""))
                return _FakeHttpResp({"errcode": 0, "media_id": f"MID_{len(upload_files_seen)}"})
            send_calls["n"] += 1
            return _FakeHttpResp({"errcode": 0, "errmsg": "ok", "msgid": f"SENT_{send_calls['n']}"})

        new_ctx = app_q.config["ERP_CTX"]
        new_ctx.wecom_cfg_path.write_text(
            json.dumps({"corp_id": "ww_c", "corp_secret": "sec_c", "agent_id": "1000002"}),
            encoding="utf-8",
        )
        with patch.object(urllib.request, "urlopen", side_effect=_mock_wx_push_ok):
            drained_cnt = drain_pending_wecom_pushes(new_ctx)
        assert drained_cnt == 2 and send_calls["n"] == 2, f"拔掉旧盘后推送失败：drained={drained_cnt}, send_calls={send_calls['n']}"
        with new_ctx.db.connect() as conn:
            statuses = {
                int(r["id"]): str(r["status"])
                for r in conn.execute("SELECT id, status FROM wecom_push_log WHERE id IN (?, ?)", (id_rel, id_legacy_abs)).fetchall()
            }
        assert statuses == {id_rel: "accepted", id_legacy_abs: "accepted"}, f"待推状态未全部成功：{statuses}"

    # 4. 全新账本设置“每月15号”：模拟 12 月 2 日首次检查不发送（0 次），等到 12 月 15 日才首次发送 1 次！
    assert current_broadcast_period_key("每月15号", now_dt=dt.datetime(2026, 12, 2, 9, 0)) is None
    assert current_broadcast_period_key("每月15号", now_dt=dt.datetime(2026, 12, 15, 9, 0)) == "MD15:2026-12"

    with tempfile.TemporaryDirectory(prefix="erp_v22_md15_") as tmp_d:
        d_md = Path(tmp_d) / "公司账本数据"
        app_md = create_app(data_dir=d_md)
        cl_md = app_md.test_client()
        hdr_md = {"X-Admin-Token": app_md.config["ERP_ADMIN_TOKEN"]}

        wb_md = openpyxl.load_workbook(io.BytesIO(cl_md.get("/api/template?mode=demo").data))
        wb_md.worksheets[0]["B11"] = "每月15号"
        b_md = io.BytesIO()
        wb_md.save(b_md)
        assert (
            cl_md.post(
                "/api/init_upload",
                data={"excel_file": (io.BytesIO(b_md.getvalue()), "md15.xlsx")},
                headers=hdr_md,
                content_type="multipart/form-data",
            ).status_code
            == 200
        )

        ctx_md = app_md.config["ERP_CTX"]
        ctx_md.wecom_cfg_path.write_text(
            json.dumps({"corp_id": "ww_md", "corp_secret": "sec_md", "agent_id": "1000002", "report_touser": "boss"}),
            encoding="utf-8",
        )
        md_sent = {"n": 0}

        def _mock_md_wx(req, timeout=10):
            url = req.full_url if hasattr(req, "full_url") else str(req)
            if "gettoken" in url:
                return _FakeHttpResp({"errcode": 0, "access_token": "tok_md"})
            md_sent["n"] += 1
            return _FakeHttpResp({"errcode": 0, "errmsg": "ok", "msgid": f"MD_{md_sent['n']}"})

        with patch.object(urllib.request, "urlopen", side_effect=_mock_md_wx):
            # 12 月 2 日首次检查：网页与企微均不得提前发送！
            assert check_and_consume_periodic_digest(ctx_md.db, ctx_md.sys_dir, now_dt=dt.datetime(2026, 12, 2, 9, 0)) is None
            r_dec2 = app_mod.run_periodic_wecom_broadcast_once(ctx_md, now_dt=dt.datetime(2026, 12, 2, 9, 5))
            assert r_dec2["sent"] is False and md_sent["n"] == 0, f"12月2日不应提前发11月播报：{r_dec2}"

            # 12 月 14 日再次检查：依然未到 15 号，保持 0 发送
            r_dec14 = app_mod.run_periodic_wecom_broadcast_once(ctx_md, now_dt=dt.datetime(2026, 12, 14, 18, 0))
            assert r_dec14["sent"] is False and md_sent["n"] == 0

            # 12 月 15 日到达指定日期：网页与企微各自精准首次播报 1 次（周期 MD15:2026-12）！
            assert check_and_consume_periodic_digest(ctx_md.db, ctx_md.sys_dir, now_dt=dt.datetime(2026, 12, 15, 9, 0)) is not None
            r_dec15 = app_mod.run_periodic_wecom_broadcast_once(ctx_md, now_dt=dt.datetime(2026, 12, 15, 9, 5))
            assert r_dec15["sent"] is True and r_dec15["period_key"] == "MD15:2026-12" and md_sent["n"] == 1

            # 12 月 20 日同月复查：不重复发送
            r_dec20 = app_mod.run_periodic_wecom_broadcast_once(ctx_md, now_dt=dt.datetime(2026, 12, 20, 10, 0))
            assert r_dec20["sent"] is False and md_sent["n"] == 1

            # 次年 1 月整月未开机，2 月 2 日开机检查：此时规则生效日(2026-12-02) <= 上月应播日(2027-01-15)，正常补播 1 月份！
            r_feb2 = app_mod.run_periodic_wecom_broadcast_once(ctx_md, now_dt=dt.datetime(2027, 2, 2, 9, 0))
            assert r_feb2["sent"] is True and r_feb2["period_key"] == "MD15:2027-01" and md_sent["n"] == 2


def test_v23_inflight_push_migration_and_catchup_month_body() -> None:
    """
    [V2.3] 逐项原样复现并核验 Codex V2.2 审查指出的全部 2 项阻断问题：
    1) 企微回调开单后，旧账本后台正在调用企微发送接口、尚未收到回执时，管理台并发执行 /api/storage_dir 迁移目录：
       迁移必须等待在途发送写回回执后再复制队列并启动新账本推送，全流程企微发送接口实际只调用 1 次（绝不推送两次），新账本 1 张订单、1 条 accepted 记录！
    2) 跨月补播账期与正文严格一致：1 月销售 300 元、回款 50 元，2 月销售 100 元、回款 10 元；
       模拟 2 月 2 日跨月补播 1 月（MD15:2027-01），实际发往企微及展示在网页的正文标题必须为“2027-01 经营概况”、金额必须为 300.00 元与 50.00 元（绝不误取 2 月的 100 元、10 元）；
       到了 2 月 15 日正常播报 2 月（MD15:2027-02）时，正文才为“2027-02 经营概况”、100.00 元与 10.00 元！
    """
    import datetime as dt
    import app as app_mod
    from core.smart_assist import check_and_consume_periodic_digest

    # -------------------------------------------------------------------------
    # 1. 在途企微发送尚未收到回执时并发迁移目录 -> 发送接口严格只调用 1 次！
    # -------------------------------------------------------------------------
    with tempfile.TemporaryDirectory(prefix="erp_v23_inflight_mig_") as tmp1:
        root1 = Path(tmp1)
        old_dir = root1 / "旧账本目录"
        new_dir = root1 / "迁移新账本目录"

        ctx0 = build_context(data_dir=old_dir, resume_pushes_async=False)
        holder = [ctx0]
        admin_app = create_app(ctx=ctx0, ctx_holder=holder)
        cb_app = create_callback_app(ctx=ctx0, ctx_holder=holder)
        admin_cl = admin_app.test_client()
        cb_cl = cb_app.test_client()
        hdr = {"X-Admin-Token": admin_app.config["ERP_ADMIN_TOKEN"]}

        corp_id = "ww_v23_corp"
        wx_token = "v23_token"
        aes_key = "abcdefghijklmnopqrstuvwxyz0123456789ABCDEFG"
        assert (
            admin_cl.post(
                "/api/wecom_config",
                json={
                    "corp_id": corp_id,
                    "token": wx_token,
                    "encoding_aes_key": aes_key,
                    "corp_secret": "sec_v23",
                    "agent_id": "1000002",
                },
                headers=hdr,
            ).status_code
            == 200
        )

        tpl_b = admin_cl.get("/api/template?mode=demo").data
        assert (
            admin_cl.post(
                "/api/init_upload",
                data={"excel_file": (io.BytesIO(tpl_b), "init.xlsx")},
                headers=hdr,
                content_type="multipart/form-data",
            ).status_code
            == 200
        )

        crypto = WeComCrypto(token=wx_token, encoding_aes_key=aes_key, corp_id=corp_id)
        ts = str(int(time.time()))
        nonce = "232323"

        def _wx_req(content: str, msg_id: str) -> tuple[str, bytes]:
            inner = (
                f"<xml><ToUserName><![CDATA[{corp_id}]]></ToUserName>"
                f"<FromUserName><![CDATA[sales_li]]></FromUserName>"
                f"<CreateTime>{ts}</CreateTime><MsgType><![CDATA[text]]></MsgType>"
                f"<Content><![CDATA[{content}]]></Content><MsgId>{msg_id}</MsgId></xml>"
            )
            enc = crypto.encrypt(inner)
            sig = crypto.compute_signature(ts, nonce, enc)
            outer = f"<xml><ToUserName><![CDATA[{corp_id}]]></ToUserName><Encrypt><![CDATA[{enc}]]></Encrypt></xml>"
            return f"/wecom/callback?msg_signature={sig}&timestamp={ts}&nonce={nonce}", outer.encode("utf-8")

        send_inflight_entered = threading.Event()
        allow_send_return = threading.Event()
        api_counts = {"upload": 0, "send": 0}
        count_lock = threading.Lock()

        def _mock_slow_send_api(req, timeout=15):
            url = req.full_url if hasattr(req, "full_url") else str(req)
            if "gettoken" in url:
                return _FakeHttpResp({"errcode": 0, "access_token": "tok_v23"})
            if "media/upload" in url:
                with count_lock:
                    api_counts["upload"] += 1
                    u_no = api_counts["upload"]
                return _FakeHttpResp({"errcode": 0, "media_id": f"MEDIA_V23_{u_no}"})
            with count_lock:
                api_counts["send"] += 1
                s_no = api_counts["send"]
            send_inflight_entered.set()
            assert allow_send_return.wait(timeout=4.0), "等待迁移启动超时"
            return _FakeHttpResp({"errcode": 0, "errmsg": "ok", "msgid": f"WX_SENT_{s_no}"})

        mig_res_holder: dict[str, Any] = {}

        def _run_migration():
            with admin_app.test_client() as cl_mig:
                r_m = cl_mig.post(
                    "/api/storage_dir",
                    json={"target_dir": str(new_dir), "copy_current": True},
                    headers=hdr,
                )
                mig_res_holder["code"] = r_m.status_code
                mig_res_holder["json"] = r_m.get_json()

        with patch.object(urllib.request, "urlopen", side_effect=_mock_slow_send_api):
            u1, b1 = _wx_req("开单 宏达示范客户公司 P001 5", "MSG_V23_ORD_1")
            assert cb_cl.post(u1, data=b1, content_type="application/xml").status_code == 200

            u2, b2 = _wx_req("确认", "MSG_V23_ORD_2")
            assert cb_cl.post(u2, data=b2, content_type="application/xml").status_code == 200

            # 等旧账本后台推送线程真正进入企微 message/send（尚未收到回执）
            assert send_inflight_entered.wait(timeout=4.0), "旧账本异步推送未进入发送接口"

            # 此时从管理台发起目录迁移：必须等待在途回执落库后才复制账本！
            t_mig = threading.Thread(target=_run_migration)
            t_mig.start()
            time.sleep(0.12)
            assert t_mig.is_alive(), "迁移没有等待在途企微发送回执落库就提前返回了！"

            # 放行企微发送接口回执返回
            allow_send_return.set()
            t_mig.join(timeout=5.0)
            assert not t_mig.is_alive()
            assert mig_res_holder.get("code") == 200 and mig_res_holder["json"]["ok"] is True

            # 再等待并主动排空一次新账本队列，确保没有任何残留异步重发
            time.sleep(0.1)
            drain_pending_wecom_pushes(holder[0])

        assert api_counts["send"] == 1, f"同一份合同在迁移前后被重复发送了 {api_counts['send']} 次！"
        assert api_counts["upload"] == 1, f"同一份合同被重复上传了 {api_counts['upload']} 次！"

        new_db: LedgerDB = holder[0].db
        with new_db.connect() as conn:
            ord_cnt = int(conn.execute("SELECT COUNT(*) AS c FROM orders").fetchone()["c"])
            push_rows = conn.execute("SELECT status, attempts, detail FROM wecom_push_log").fetchall()
        assert ord_cnt == 1 and len(push_rows) == 1
        assert push_rows[0]["status"] == "accepted" and int(push_rows[0]["attempts"]) == 1

    # -------------------------------------------------------------------------
    # 2. 跨月补播正文标题、销售与回款严格取待补播月份（1月 300/50 vs 2月 100/10）！
    # -------------------------------------------------------------------------
    with tempfile.TemporaryDirectory(prefix="erp_v23_catchup_body_") as tmp2:
        d2 = Path(tmp2) / "公司账本数据"
        app2 = create_app(data_dir=d2)
        cl2 = app2.test_client()
        hdr2 = {"X-Admin-Token": app2.config["ERP_ADMIN_TOKEN"]}

        wb2 = openpyxl.load_workbook(io.BytesIO(cl2.get("/api/template?mode=demo").data))
        wb2.worksheets[0]["B11"] = "每月15号"
        b2_buf = io.BytesIO()
        wb2.save(b2_buf)
        assert (
            cl2.post(
                "/api/init_upload",
                data={"excel_file": (io.BytesIO(b2_buf.getvalue()), "c2.xlsx")},
                headers=hdr2,
                content_type="multipart/form-data",
            ).status_code
            == 200
        )

        ctx2 = app2.config["ERP_CTX"]
        ctx2.wecom_cfg_path.write_text(
            json.dumps({"corp_id": "ww_c2", "corp_secret": "sec_c2", "agent_id": "1000002", "report_touser": "boss"}),
            encoding="utf-8",
        )

        # 先在 2026-12-15 完成 12 月首播，锁定生效锚点
        sent_bodies: list[str] = []

        def _capture_wx_text(req, timeout=10):
            url = req.full_url if hasattr(req, "full_url") else str(req)
            if "gettoken" in url:
                return _FakeHttpResp({"errcode": 0, "access_token": "tok_c2"})
            req_json = json.loads((req.data or b"{}").decode("utf-8"))
            sent_bodies.append(str(req_json.get("text", {}).get("content", "")))
            return _FakeHttpResp({"errcode": 0, "errmsg": "ok", "msgid": f"M_{len(sent_bodies)}"})

        with patch.object(urllib.request, "urlopen", side_effect=_capture_wx_text):
            assert check_and_consume_periodic_digest(ctx2.db, ctx2.sys_dir, now_dt=dt.datetime(2026, 12, 15, 9, 0)) is not None
            r_init_dec = app_mod.run_periodic_wecom_broadcast_once(ctx2, now_dt=dt.datetime(2026, 12, 15, 9, 0))
            assert r_init_dec["sent"] is True and len(sent_bodies) == 1
            sent_bodies.clear()

        # 精确构造 Codex 指定测试账目：2027-01 销售 300 元、回款 50 元；2027-02 销售 100 元、回款 10 元
        with ctx2.db.transaction() as conn:
            c_ord1 = conn.execute(
                """
                INSERT INTO orders(order_no, doc_type, customer_name, total_qty, total_amount, paid_amount,
                    payment_status, invoice_status, ship_status, created_at)
                VALUES ('单101', '销售', '一月客户', 3, 300.0, 50.0, '部分收款', '未开票', '已发货', '2027-01-10 10:00:00')
                """
            )
            oid1 = int(c_ord1.lastrowid)
            conn.execute(
                """
                INSERT INTO finance_records(order_id, order_no, customer_name, record_type, amount, is_reversed, created_at)
                VALUES (?, '单101', '一月客户', '收款', 50.0, 0, '2027-01-12 14:00:00')
                """,
                (oid1,),
            )

            c_ord2 = conn.execute(
                """
                INSERT INTO orders(order_no, doc_type, customer_name, total_qty, total_amount, paid_amount,
                    payment_status, invoice_status, ship_status, created_at)
                VALUES ('单201', '销售', '二月客户', 1, 100.0, 10.0, '部分收款', '未开票', '已发货', '2027-02-01 11:00:00')
                """
            )
            oid2 = int(c_ord2.lastrowid)
            conn.execute(
                """
                INSERT INTO finance_records(order_id, order_no, customer_name, record_type, amount, is_reversed, created_at)
                VALUES (?, '单201', '二月客户', '收款', 10.0, 0, '2027-02-01 15:00:00')
                """,
                (oid2,),
            )

        with patch.object(urllib.request, "urlopen", side_effect=_capture_wx_text):
            # 模拟 2027-02-02 补播 1 月（MD15:2027-01）：核对网页正文与企微实际发送正文！
            web_jan_catchup = check_and_consume_periodic_digest(
                ctx2.db, ctx2.sys_dir, now_dt=dt.datetime(2027, 2, 2, 9, 0)
            )
            r_wx_jan = app_mod.run_periodic_wecom_broadcast_once(ctx2, now_dt=dt.datetime(2027, 2, 2, 9, 5))
            assert r_wx_jan["sent"] is True and r_wx_jan["period_key"] == "MD15:2027-01"
            assert len(sent_bodies) == 1
            wx_jan_body = sent_bodies[0]

            for body_txt in (web_jan_catchup, wx_jan_body):
                assert body_txt is not None
                assert "2027-01 经营概况" in body_txt, f"补播正文未写 2027-01 账期：\n{body_txt}"
                assert "2027-02 经营概况" not in body_txt, f"补播正文误写成 2027-02：\n{body_txt}"
                assert "¥300.00" in body_txt and "¥50.00" in body_txt, f"补播金额不是 1 月的 300/50：\n{body_txt}"

            # 随后模拟 2027-02-15 正常播报 2 月（MD15:2027-02）：此时正文必须是 2027-02、100.00 元、10.00 元！
            r_wx_feb = app_mod.run_periodic_wecom_broadcast_once(ctx2, now_dt=dt.datetime(2027, 2, 15, 9, 0))
            assert r_wx_feb["sent"] is True and r_wx_feb["period_key"] == "MD15:2027-02"
            assert len(sent_bodies) == 2
            wx_feb_body = sent_bodies[1]
            assert "2027-02 经营概况" in wx_feb_body
            assert "¥100.00" in wx_feb_body and "¥10.00" in wx_feb_body


def test_v231_reimport_templates_and_exports() -> None:
    """从公开入口验证重导、模板隔离和可打印账表。"""
    with tempfile.TemporaryDirectory(prefix="erp_v231_") as tmp:
        root = Path(tmp) / "账本"
        app = create_app(data_dir=root)
        client = app.test_client()
        headers = {"X-Admin-Token": app.config["ERP_ADMIN_TOKEN"]}
        def chat(command: str) -> str:
            return client.post("/api/chat", json={"text": command}, headers=headers).get_json()["reply_text"]

        def upload(workbook, seal=None):
            stream = io.BytesIO()
            workbook.save(stream)
            values = {"excel_file": (io.BytesIO(stream.getvalue()), "总表.xlsx")}
            if seal:
                values["seal_file"] = (io.BytesIO(seal), "中文样章.png")
            response = client.post("/api/init_upload", data=values, headers=headers)
            assert response.status_code == 200, response.get_json()
            assert client.get("/api/template?mode=current").data == stream.getvalue()
            return response.get_json()

        assert client.get("/api/template?mode=current").status_code == 404
        demo = client.get("/api/template?mode=demo").data
        wb = openpyxl.load_workbook(io.BytesIO(demo))
        sheet = wb.worksheets[0]
        sheet["B5"] = "织造回归测试厂"
        sheet["B8"] = "中文样章.png"
        first = upload(wb, TINY_PNG_V1)
        assert first["summary"]["has_seal"] and "暂未上传" not in first["reply_text"]
        for mode in ("demo", "blank"):
            downloaded = openpyxl.load_workbook(io.BytesIO(client.get("/api/template?mode="+mode).data))
            assert downloaded.worksheets[0]["B5"].value != sheet["B5"].value

        chat("改价 P001 120 95")
        assert "120" in chat("确认")
        chat("设预警 P001 14")
        assert "14" in chat("确认")
        assert "每周" in chat("播报设置 每周")
        chat("设公式 P001 = 单价30 * 用量2 + 人工5")
        db = app.config["ERP_DB"]

        def formula_state():
            with db.connect() as conn:
                return tuple(conn.execute(
                    "SELECT last_result, version FROM cost_formulas WHERE product_name=?",
                    (sheet["B16"].value,),
                ).fetchone())

        saved = formula_state()
        assert saved[0] == 65
        res = client.post("/api/chat", json={"text": "导入总表"}, headers=headers).get_json()
        assert res["ledger_reimported"] and "候选核验通过" in res["reply_text"]
        assert "14" in chat("P001") and db.get_setting("report_schedule") == "每周"
        assert formula_state() == saved

        def prices():
            with db.connect() as conn:
                return tuple(conn.execute("SELECT price, wholesale_price FROM items WHERE code='P001'").fetchone())
        assert prices() == (120, 95)
        assert db.get_committed_assets()["seal_blob"] == TINY_PNG_V1
        sheet["F16"] = 97
        sheet["G16"] = 18
        sheet["B11"] = "关闭"
        wb.worksheets[1]["C5"] = "主料单价=21"
        assert upload(wb)["summary"]["has_seal"]
        assert prices() == (120, 97)
        assert db.get_setting("report_schedule") == "关闭" and "18" in chat("P001")
        cost, version = formula_state()
        assert math.isclose(cost, 21 * 1.2 + 3.5 + 8) and version > saved[1]

        for name in ("有效样品客户", "撤销样品客户"):
            chat(f"寄样 {name} P001 1 SFTEST")
            assert "寄样单" in chat("确认")
        chat("撤销")
        assert "撤销" in chat("确认")
        html = client.get("/archive_view").get_data(as_text=True)
        assert re.search(r"累计有效寄样单</div>\s*<div[^>]*>\d+ 单 / 1 单", html)
        sheets = list(root.glob("0*_*/*.xlsx"))
        assert len(sheets) == 9
        for path in sheets:
            ws = openpyxl.load_workbook(path).active
            assert ws.sheet_properties.pageSetUpPr.fitToPage
            assert ws.page_setup.fitToWidth == 1 and ws.page_setup.fitToHeight == 0
            assert ws.print_title_rows.replace("$", "") == "1:1"

        sheet["B8"] = "停用公章"
        assert not upload(wb)["summary"]["has_seal"]
        assert not db.get_committed_assets()["has_seal"]


if __name__ == "__main__":
    test_v231_reimport_templates_and_exports()
    test_v23_inflight_push_migration_and_catchup_month_body()
    test_v22_codex_final_four_items_regression()
    test_v21_codex_six_blockers_regression()
    test_v20_boss_diversified_features()
    test_r9_preserve_master_when_failed_draft_backup_locked()
    test_r8_v16_journal_copyback_draft_and_strict_single_read()
    test_r7_high_precision_params_and_draft_after_cleanup_pending()
    test_r6_windows_multiprocess_legacy_upgrade_and_journal_cleanup()
    test_r5_four_import_consistency_scenarios()
    test_r4_three_way_crash_recovery_and_concurrent_import()
    test_r4_v10_and_v12_sample_migration_idempotent()
    test_r4_wecom_push_queue_drain_fencing_token_and_channel_isolation()
    test_r4_formula_recreate_legacy_draft_and_concurrent_order_pdf()
    test_release_zip_and_entire_workspace_byte_privacy()
    print("✅ V2.3.1 全部 15 组回归与发布包检查通过！")
