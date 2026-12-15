"""
零AI · 通用企微指令进销存系统 - 核心数据库底座 (SQLite V1.4)
四审加固：
1. 三方同源崩溃恢复底座 (committed_assets)：在同一 SQLite 写事务内持久化已提交的初始化总表与公章字节流及 SHA-256 指纹；进程在提交前或提交后任意时刻中断，重启后均可自动将账库、根目录总表、公章三者精确对齐至同一已提交版本！
2. 跨版本幂等寄样扣库校准：不再仅在首次新增列时回填，每次打开账库均按 stock_movements 未冲正有效出库流水幂等校准 orders.stock_deducted=1，同时覆盖 V1.0 直升与经过 V1.2 的历史账库，重复执行幂等不改库存！
3. MsgId 栅栏令牌 (claim_token)：租约超时接管生成新 claim_token；所有业务写入与完成标记在同一事务内核验 claim_token，慢请求失去执行权后提交时立即触发 StaleWeComClaimError 整事务回滚，彻底消除慢请求重复记账！
4. 单调递增公式版本序列 (formula_version_seq) + 单据 PDF 版本号 (orders.pdf_version) 与库级发布锁，杜绝同名公式删后重建绕过版本锁及慢开单 PDF 覆盖快发货 PDF！
"""
from __future__ import annotations

import hashlib
import json
import secrets
import sqlite3
import threading
import time
from contextlib import contextmanager
from datetime import datetime
from pathlib import Path
from typing import Any, Iterator


class BusinessAbortError(Exception):
    """业务规则校验未通过，触发当前事务完整回滚。"""


class StaleWeComClaimError(RuntimeError):
    """当前执行者的企微消息租约已被新执行者接管，必须回滚当前事务并中止提交。"""

    def __init__(self, cached_reply: str = "") -> None:
        super().__init__("WeCom message lease lost to newer executor")
        self.cached_reply = cached_reply


PROCESS_BOOT_ID = secrets.token_hex(8)
MSG_LEASE_SECONDS = 15.0

_PDF_LOCKS_GUARD = threading.Lock()
_PDF_LOCKS_BY_DB: dict[str, threading.RLock] = {}

_IMPORT_LOCKS_GUARD = threading.Lock()
_IMPORT_LOCKS_BY_DB: dict[str, threading.RLock] = {}


def get_db_pdf_lock(db_path: Path) -> threading.RLock:
    key = str(db_path.resolve())
    with _PDF_LOCKS_GUARD:
        lock = _PDF_LOCKS_BY_DB.get(key)
        if lock is None:
            lock = threading.RLock()
            _PDF_LOCKS_BY_DB[key] = lock
        return lock


def get_db_import_lock(db_path: Path) -> threading.RLock:
    key = str(db_path.resolve())
    with _IMPORT_LOCKS_GUARD:
        lock = _IMPORT_LOCKS_BY_DB.get(key)
        if lock is None:
            lock = threading.RLock()
            _IMPORT_LOCKS_BY_DB[key] = lock
        return lock


SCHEMA_SQL = """
PRAGMA journal_mode=WAL;
PRAGMA foreign_keys=ON;

CREATE TABLE IF NOT EXISTS company_settings (
    key TEXT PRIMARY KEY,
    value TEXT NOT NULL DEFAULT ''
);

CREATE TABLE IF NOT EXISTS committed_assets (
    id INTEGER PRIMARY KEY CHECK (id = 1),
    bundle_version INTEGER NOT NULL DEFAULT 0,
    excel_sha256 TEXT NOT NULL DEFAULT '',
    excel_blob BLOB NOT NULL,
    has_seal INTEGER NOT NULL DEFAULT 0,
    seal_ext TEXT NOT NULL DEFAULT '',
    seal_sha256 TEXT NOT NULL DEFAULT '',
    seal_blob BLOB NOT NULL DEFAULT X'',
    updated_at TEXT NOT NULL
);

CREATE TABLE IF NOT EXISTS committed_asset_history (
    bundle_version INTEGER PRIMARY KEY,
    excel_sha256 TEXT NOT NULL,
    updated_at TEXT NOT NULL
);

CREATE TABLE IF NOT EXISTS items (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    code TEXT UNIQUE NOT NULL,
    category TEXT NOT NULL CHECK(category IN ('原料', '成品')),
    name TEXT UNIQUE NOT NULL,
    unit TEXT NOT NULL DEFAULT '公斤',
    stock REAL NOT NULL DEFAULT 0,
    price REAL,
    wholesale_price REAL,
    low_stock_alert REAL,
    updated_at TEXT NOT NULL
);

CREATE TABLE IF NOT EXISTS stock_movements (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    item_id INTEGER NOT NULL REFERENCES items(id),
    item_name TEXT NOT NULL,
    category TEXT NOT NULL,
    unit TEXT NOT NULL,
    direction TEXT NOT NULL CHECK(direction IN ('入库', '出库', '冲正', '盘点校准')),
    qty REAL NOT NULL,
    before_stock REAL NOT NULL,
    after_stock REAL NOT NULL,
    unit_price REAL,
    ref_type TEXT NOT NULL DEFAULT '手动',
    ref_no TEXT NOT NULL DEFAULT '',
    operator_id TEXT NOT NULL DEFAULT 'boss',
    note TEXT NOT NULL DEFAULT '',
    is_reversed INTEGER NOT NULL DEFAULT 0,
    created_at TEXT NOT NULL
);

CREATE TABLE IF NOT EXISTS customers (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    code TEXT UNIQUE NOT NULL,
    name TEXT UNIQUE NOT NULL,
    contact TEXT NOT NULL DEFAULT '',
    phone TEXT NOT NULL DEFAULT '',
    address TEXT NOT NULL DEFAULT '',
    price_tier TEXT NOT NULL DEFAULT '标准价' CHECK(price_tier IN ('标准价', '批发价')),
    note TEXT NOT NULL DEFAULT '',
    created_at TEXT NOT NULL
);

CREATE TABLE IF NOT EXISTS orders (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    order_no TEXT UNIQUE NOT NULL,
    doc_type TEXT NOT NULL CHECK(doc_type IN ('销售', '寄样')),
    customer_id INTEGER REFERENCES customers(id),
    customer_name TEXT NOT NULL,
    phone TEXT NOT NULL DEFAULT '',
    address TEXT NOT NULL DEFAULT '',
    total_qty REAL NOT NULL DEFAULT 0,
    total_amount REAL NOT NULL DEFAULT 0,
    paid_amount REAL NOT NULL DEFAULT 0,
    payment_status TEXT NOT NULL DEFAULT '未收款',
    invoice_status TEXT NOT NULL DEFAULT '未开票',
    invoice_no TEXT NOT NULL DEFAULT '',
    ship_status TEXT NOT NULL DEFAULT '待发货',
    stock_deducted INTEGER NOT NULL DEFAULT 0,
    pdf_dirty INTEGER NOT NULL DEFAULT 0,
    pdf_version INTEGER NOT NULL DEFAULT 1,
    tracking_no TEXT NOT NULL DEFAULT '',
    contract_pdf TEXT NOT NULL DEFAULT '',
    operator_id TEXT NOT NULL DEFAULT 'boss',
    note TEXT NOT NULL DEFAULT '',
    created_at TEXT NOT NULL,
    shipped_at TEXT NOT NULL DEFAULT ''
);

CREATE TABLE IF NOT EXISTS order_lines (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    order_id INTEGER NOT NULL REFERENCES orders(id) ON DELETE CASCADE,
    item_id INTEGER NOT NULL REFERENCES items(id),
    item_name TEXT NOT NULL,
    unit TEXT NOT NULL,
    qty REAL NOT NULL,
    unit_price REAL NOT NULL DEFAULT 0,
    line_amount REAL NOT NULL DEFAULT 0
);

CREATE TABLE IF NOT EXISTS finance_records (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    order_id INTEGER NOT NULL REFERENCES orders(id),
    order_no TEXT NOT NULL,
    customer_name TEXT NOT NULL,
    record_type TEXT NOT NULL CHECK(record_type IN ('收款', '开票', '冲正')),
    amount REAL NOT NULL DEFAULT 0,
    invoice_no TEXT NOT NULL DEFAULT '',
    operator_id TEXT NOT NULL DEFAULT 'boss',
    note TEXT NOT NULL DEFAULT '',
    is_reversed INTEGER NOT NULL DEFAULT 0,
    created_at TEXT NOT NULL
);

CREATE TABLE IF NOT EXISTS cost_formulas (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    product_name TEXT UNIQUE NOT NULL,
    formula_expr TEXT NOT NULL,
    params_json TEXT NOT NULL,
    last_result REAL,
    version INTEGER NOT NULL DEFAULT 1,
    note TEXT NOT NULL DEFAULT '',
    updated_at TEXT NOT NULL
);

CREATE TABLE IF NOT EXISTS undo_log (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    user_id TEXT NOT NULL DEFAULT 'boss',
    ref_no TEXT NOT NULL DEFAULT '',
    action_type TEXT NOT NULL,
    summary TEXT NOT NULL,
    payload_json TEXT NOT NULL,
    is_undone INTEGER NOT NULL DEFAULT 0,
    created_at TEXT NOT NULL
);

CREATE TABLE IF NOT EXISTS session_state (
    user_id TEXT PRIMARY KEY,
    mode TEXT NOT NULL DEFAULT 'idle',
    state_json TEXT NOT NULL DEFAULT '{}',
    updated_at TEXT NOT NULL
);

CREATE TABLE IF NOT EXISTS wecom_msg_dedup (
    msg_id TEXT PRIMARY KEY,
    status TEXT NOT NULL DEFAULT 'processing',
    boot_id TEXT NOT NULL DEFAULT '',
    claim_token TEXT NOT NULL DEFAULT '',
    lease_until REAL NOT NULL DEFAULT 0,
    reply_cache TEXT NOT NULL DEFAULT '',
    created_at TEXT NOT NULL,
    updated_at TEXT NOT NULL DEFAULT ''
);

CREATE TABLE IF NOT EXISTS wecom_push_log (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    user_id TEXT NOT NULL,
    touser TEXT NOT NULL DEFAULT '',
    file_name TEXT NOT NULL,
    file_path TEXT NOT NULL DEFAULT '',
    status TEXT NOT NULL, -- pending / accepted / failed (legacy: sent)
    attempts INTEGER NOT NULL DEFAULT 0,
    detail TEXT NOT NULL DEFAULT '',
    created_at TEXT NOT NULL,
    updated_at TEXT NOT NULL DEFAULT ''
);
"""


DEFAULT_SETTINGS: dict[str, str] = {
    "company_name": "未命名商贸/工厂（请导入初始化总表）",
    "company_contact": "",
    "company_phone": "",
    "bank_info": "",
    "seal_image_path": "",
    "contract_terms": "1. 质量按双方确认标准执行；2. 货到验收无误后按约结算；3. 本合同一式两份，双方盖章或签字生效。",
    "sample_deduct_stock": "否",
    "default_low_stock": "",
    "report_schedule": "每月",
    "initialized": "0",
    "archive_dirty": "0",
    "formula_version_seq": "0",
}


def now_str() -> str:
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


class LedgerDB:
    """轻量级业务数据库封装，支持跨版本幂等迁移、栅栏令牌防慢请求重入与三方同源资产恢复。"""

    def __init__(self, db_path: Path | str, boot_id: str | None = None):
        self.db_path = Path(db_path)
        self.boot_id = boot_id or PROCESS_BOOT_ID
        self.db_path.parent.mkdir(parents=True, exist_ok=True)
        self.pdf_publish_lock = get_db_pdf_lock(self.db_path)
        self.import_publish_lock = get_db_import_lock(self.db_path)
        self._init_and_migrate_db()
        self.last_reconciled_draft: Path | None = None
        if self.db_path.parent.name == ".system":
            from .init_excel import reconcile_committed_assets

            self.last_reconciled_draft = reconcile_committed_assets(
                self,
                self.db_path.parent.parent / "00_新手一次性初始化总表.xlsx",
                self.db_path.parent / "seals",
            )

    def connect(self) -> sqlite3.Connection:
        conn = sqlite3.connect(str(self.db_path), timeout=20.0, isolation_level=None)
        conn.row_factory = sqlite3.Row
        conn.execute("PRAGMA foreign_keys=ON;")
        conn.execute("PRAGMA busy_timeout=15000;")
        return conn

    @contextmanager
    def transaction(self) -> Iterator[sqlite3.Connection]:
        conn = self.connect()
        try:
            conn.execute("BEGIN IMMEDIATE;")
            yield conn
            conn.execute("COMMIT;")
        except BaseException:
            try:
                conn.execute("ROLLBACK;")
            except sqlite3.Error:
                pass
            raise
        finally:
            conn.close()

    def _init_and_migrate_db(self) -> None:
        conn = sqlite3.connect(str(self.db_path), timeout=20.0)
        conn.row_factory = sqlite3.Row
        try:
            conn.executescript(SCHEMA_SQL)
            for k, v in DEFAULT_SETTINGS.items():
                conn.execute(
                    "INSERT OR IGNORE INTO company_settings(key, value) VALUES (?, ?)",
                    (k, v),
                )
            self._migrate_legacy_columns(conn)
            conn.commit()
        finally:
            conn.close()

    @staticmethod
    def _table_columns(conn: sqlite3.Connection, table: str) -> set[str]:
        rows = conn.execute(f"PRAGMA table_info({table})").fetchall()
        return {str(r["name"]) for r in rows}

    def _migrate_legacy_columns(self, conn: sqlite3.Connection) -> None:
        # 1. stock_movements
        sm_cols = self._table_columns(conn, "stock_movements")
        if "operator_id" not in sm_cols:
            conn.execute("ALTER TABLE stock_movements ADD COLUMN operator_id TEXT NOT NULL DEFAULT 'boss'")
        sm_sql_row = conn.execute(
            "SELECT sql FROM sqlite_master WHERE type='table' AND name='stock_movements'"
        ).fetchone()
        if sm_sql_row and "盘点校准" not in str(sm_sql_row["sql"] or ""):
            conn.execute("PRAGMA foreign_keys=OFF;")
            conn.execute(
                """
                CREATE TABLE stock_movements_new (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    item_id INTEGER NOT NULL REFERENCES items(id),
                    item_name TEXT NOT NULL,
                    category TEXT NOT NULL,
                    unit TEXT NOT NULL,
                    direction TEXT NOT NULL CHECK(direction IN ('入库', '出库', '冲正', '盘点校准')),
                    qty REAL NOT NULL,
                    before_stock REAL NOT NULL,
                    after_stock REAL NOT NULL,
                    unit_price REAL,
                    ref_type TEXT NOT NULL DEFAULT '手动',
                    ref_no TEXT NOT NULL DEFAULT '',
                    operator_id TEXT NOT NULL DEFAULT 'boss',
                    note TEXT NOT NULL DEFAULT '',
                    is_reversed INTEGER NOT NULL DEFAULT 0,
                    created_at TEXT NOT NULL
                )
                """
            )
            conn.execute(
                """
                INSERT INTO stock_movements_new(id, item_id, item_name, category, unit, direction, qty,
                    before_stock, after_stock, unit_price, ref_type, ref_no, operator_id, note, is_reversed, created_at)
                SELECT id, item_id, item_name, category, unit, direction, qty,
                    before_stock, after_stock, unit_price, ref_type, ref_no, operator_id, note, is_reversed, created_at
                FROM stock_movements
                """
            )
            conn.execute("DROP TABLE stock_movements")
            conn.execute("ALTER TABLE stock_movements_new RENAME TO stock_movements")
            conn.execute("PRAGMA foreign_keys=ON;")

        # 2. orders: 补列并【每次幂等核对历史有效出库流水】，同时覆盖 V1.0 直升与经过 V1.2 的账库！
        ord_cols = self._table_columns(conn, "orders")
        if "stock_deducted" not in ord_cols:
            conn.execute("ALTER TABLE orders ADD COLUMN stock_deducted INTEGER NOT NULL DEFAULT 0")
        conn.execute(
            """
            UPDATE orders
            SET stock_deducted = 1
            WHERE stock_deducted = 0
              AND (
                  (doc_type = '销售' AND ship_status = '已发货')
                  OR EXISTS (
                      SELECT 1 FROM stock_movements sm
                      WHERE sm.ref_no = orders.order_no
                        AND sm.direction = '出库'
                        AND sm.is_reversed = 0
                  )
              )
            """
        )
        if "pdf_dirty" not in ord_cols:
            conn.execute("ALTER TABLE orders ADD COLUMN pdf_dirty INTEGER NOT NULL DEFAULT 0")
        if "pdf_version" not in ord_cols:
            conn.execute("ALTER TABLE orders ADD COLUMN pdf_version INTEGER NOT NULL DEFAULT 1")
        if "operator_id" not in ord_cols:
            conn.execute("ALTER TABLE orders ADD COLUMN operator_id TEXT NOT NULL DEFAULT 'boss'")

        # 3. finance_records
        fin_cols = self._table_columns(conn, "finance_records")
        if "operator_id" not in fin_cols:
            conn.execute("ALTER TABLE finance_records ADD COLUMN operator_id TEXT NOT NULL DEFAULT 'boss'")

        # 4. cost_formulas & 单调递增公式序列
        cf_cols = self._table_columns(conn, "cost_formulas")
        if "version" not in cf_cols:
            conn.execute("ALTER TABLE cost_formulas ADD COLUMN version INTEGER NOT NULL DEFAULT 1")
        max_fm_ver = int(conn.execute("SELECT COALESCE(MAX(version), 0) AS m FROM cost_formulas").fetchone()["m"])
        seq_row = conn.execute("SELECT value FROM company_settings WHERE key='formula_version_seq'").fetchone()
        cur_seq = int(seq_row["value"]) if (seq_row and str(seq_row["value"]).isdigit()) else 0
        if max_fm_ver > cur_seq:
            conn.execute(
                "INSERT INTO company_settings(key, value) VALUES ('formula_version_seq', ?) "
                "ON CONFLICT(key) DO UPDATE SET value=excluded.value",
                (str(max_fm_ver),),
            )

        # 5. undo_log
        ul_cols = self._table_columns(conn, "undo_log")
        if "user_id" not in ul_cols:
            conn.execute("ALTER TABLE undo_log ADD COLUMN user_id TEXT NOT NULL DEFAULT 'boss'")
        if "ref_no" not in ul_cols:
            conn.execute("ALTER TABLE undo_log ADD COLUMN ref_no TEXT NOT NULL DEFAULT ''")

        # 6. wecom_msg_dedup
        ded_cols = self._table_columns(conn, "wecom_msg_dedup")
        if "status" not in ded_cols:
            conn.execute("ALTER TABLE wecom_msg_dedup ADD COLUMN status TEXT NOT NULL DEFAULT 'done'")
        if "boot_id" not in ded_cols:
            conn.execute("ALTER TABLE wecom_msg_dedup ADD COLUMN boot_id TEXT NOT NULL DEFAULT ''")
        if "claim_token" not in ded_cols:
            conn.execute("ALTER TABLE wecom_msg_dedup ADD COLUMN claim_token TEXT NOT NULL DEFAULT ''")
        if "lease_until" not in ded_cols:
            conn.execute("ALTER TABLE wecom_msg_dedup ADD COLUMN lease_until REAL NOT NULL DEFAULT 0")
        if "updated_at" not in ded_cols:
            conn.execute("ALTER TABLE wecom_msg_dedup ADD COLUMN updated_at TEXT NOT NULL DEFAULT ''")

        # 7. wecom_push_log
        pl_cols = self._table_columns(conn, "wecom_push_log")
        if "touser" not in pl_cols:
            conn.execute("ALTER TABLE wecom_push_log ADD COLUMN touser TEXT NOT NULL DEFAULT ''")
        conn.execute(
            """
            UPDATE wecom_push_log
            SET touser = CASE WHEN user_id LIKE 'wecom:%' THEN SUBSTR(user_id, 7) ELSE user_id END
            WHERE touser = ''
            """
        )
        if "file_path" not in pl_cols:
            conn.execute("ALTER TABLE wecom_push_log ADD COLUMN file_path TEXT NOT NULL DEFAULT ''")
        if "attempts" not in pl_cols:
            conn.execute("ALTER TABLE wecom_push_log ADD COLUMN attempts INTEGER NOT NULL DEFAULT 0")
        if "updated_at" not in pl_cols:
            conn.execute("ALTER TABLE wecom_push_log ADD COLUMN updated_at TEXT NOT NULL DEFAULT ''")

        # 8. committed_asset_history 回填当前 committed_assets 记录
        ca_row = conn.execute("SELECT bundle_version, excel_sha256, updated_at FROM committed_assets WHERE id=1").fetchone()
        if ca_row:
            conn.execute(
                "INSERT OR IGNORE INTO committed_asset_history(bundle_version, excel_sha256, updated_at) VALUES (?, ?, ?)",
                (int(ca_row["bundle_version"]), str(ca_row["excel_sha256"]), str(ca_row["updated_at"])),
            )

    def next_formula_version(self, conn: sqlite3.Connection, current_ver: int = 0) -> int:
        """在同一写事务内分配全局单调递增的公式版本号（即使公式被撤销删除后重建，版本号也绝不回退到 1！）。"""
        row = conn.execute("SELECT value FROM company_settings WHERE key='formula_version_seq'").fetchone()
        seq = int(row["value"]) if (row and str(row["value"]).isdigit()) else 0
        max_db = int(conn.execute("SELECT COALESCE(MAX(version), 0) AS m FROM cost_formulas").fetchone()["m"])
        new_ver = max(seq, max_db, int(current_ver)) + 1
        conn.execute(
            "INSERT INTO company_settings(key, value) VALUES ('formula_version_seq', ?) "
            "ON CONFLICT(key) DO UPDATE SET value=excluded.value",
            (str(new_ver),),
        )
        return new_ver

    def save_committed_assets_in_tx(
        self,
        conn: sqlite3.Connection,
        excel_bytes: bytes,
        has_seal: bool,
        seal_ext: str = "",
        seal_bytes: bytes = b"",
        is_initial_seed: bool = False,
    ) -> int:
        """在同一个 BEGIN IMMEDIATE 事务内原子写入已提交的总表与公章快照，作为重启三方对齐的唯一真源。"""
        prev = conn.execute("SELECT bundle_version FROM committed_assets WHERE id=1").fetchone()
        if is_initial_seed and prev is not None:
            return int(prev["bundle_version"])
        next_ver = 0 if (is_initial_seed and prev is None) else ((int(prev["bundle_version"]) if prev else 0) + 1)
        ex_sha = hashlib.sha256(excel_bytes).hexdigest()
        s_sha = hashlib.sha256(seal_bytes).hexdigest() if (has_seal and seal_bytes) else ""
        use_seal = 1 if (has_seal and seal_bytes) else 0
        ts_now = now_str()
        conn.execute(
            """
            INSERT INTO committed_assets(id, bundle_version, excel_sha256, excel_blob, has_seal, seal_ext, seal_sha256, seal_blob, updated_at)
            VALUES (1, ?, ?, ?, ?, ?, ?, ?, ?)
            ON CONFLICT(id) DO UPDATE SET
                bundle_version=excluded.bundle_version,
                excel_sha256=excluded.excel_sha256,
                excel_blob=excluded.excel_blob,
                has_seal=excluded.has_seal,
                seal_ext=excluded.seal_ext,
                seal_sha256=excluded.seal_sha256,
                seal_blob=excluded.seal_blob,
                updated_at=excluded.updated_at
            """,
            (
                next_ver,
                ex_sha,
                sqlite3.Binary(excel_bytes),
                use_seal,
                seal_ext if use_seal else "",
                s_sha,
                sqlite3.Binary(seal_bytes if use_seal else b""),
                ts_now,
            ),
        )
        conn.execute(
            """
            INSERT INTO committed_asset_history(bundle_version, excel_sha256, updated_at)
            VALUES (?, ?, ?)
            ON CONFLICT(bundle_version) DO UPDATE SET
                excel_sha256=excluded.excel_sha256,
                updated_at=excluded.updated_at
            """,
            (next_ver, ex_sha, ts_now),
        )
        return next_ver

    def is_superseded_committed_excel_sha(self, sha_hex: str) -> bool:
        """判断磁盘总表是否为早于当前已提交版本的旧提交快照（用于区分“旧提交残留”与“用户新编辑未导入草稿”）。"""
        with self.connect() as conn:
            cur = conn.execute("SELECT bundle_version, excel_sha256 FROM committed_assets WHERE id=1").fetchone()
            if not cur or str(cur["excel_sha256"]) == sha_hex:
                return False
            old_hit = conn.execute(
                "SELECT 1 FROM committed_asset_history WHERE excel_sha256=? AND bundle_version < ? LIMIT 1",
                (sha_hex, int(cur["bundle_version"])),
            ).fetchone()
            return old_hit is not None

    def get_committed_assets(self) -> dict[str, Any] | None:
        with self.connect() as conn:
            row = conn.execute("SELECT * FROM committed_assets WHERE id=1").fetchone()
            if not row:
                return None
            return {
                "bundle_version": int(row["bundle_version"]),
                "excel_sha256": str(row["excel_sha256"]),
                "excel_blob": bytes(row["excel_blob"]),
                "has_seal": bool(row["has_seal"]),
                "seal_ext": str(row["seal_ext"]),
                "seal_sha256": str(row["seal_sha256"]),
                "seal_blob": bytes(row["seal_blob"]),
                "updated_at": str(row["updated_at"]),
            }

    def clone_to(self, target_path: Path | str) -> "LedgerDB":
        """仅用于隔离沙盒自检只读克隆（绝不反向整库覆盖正式库）。"""
        dst_p = Path(target_path)
        dst_p.parent.mkdir(parents=True, exist_ok=True)
        src_conn = self.connect()
        dst_conn = sqlite3.connect(str(dst_p))
        try:
            src_conn.backup(dst_conn)
        finally:
            dst_conn.close()
            src_conn.close()
        return LedgerDB(dst_p)

    def get_setting(self, key: str, default: str = "") -> str:
        with self.connect() as conn:
            row = conn.execute("SELECT value FROM company_settings WHERE key = ?", (key,)).fetchone()
            return str(row["value"]) if row else default

    def get_all_settings(self) -> dict[str, str]:
        with self.connect() as conn:
            rows = conn.execute("SELECT key, value FROM company_settings").fetchall()
            res = dict(DEFAULT_SETTINGS)
            for r in rows:
                res[str(r["key"])] = str(r["value"])
            return res

    def set_settings(self, updates: dict[str, str], conn: sqlite3.Connection | None = None) -> None:
        if conn is not None:
            for k, v in updates.items():
                conn.execute(
                    "INSERT INTO company_settings(key, value) VALUES (?, ?) "
                    "ON CONFLICT(key) DO UPDATE SET value = excluded.value",
                    (k, v),
                )
            return
        with self.transaction() as c:
            self.set_settings(updates, conn=c)

    def get_session(self, user_id: str) -> tuple[str, dict[str, Any]]:
        with self.connect() as conn:
            row = conn.execute(
                "SELECT mode, state_json FROM session_state WHERE user_id = ?",
                (user_id,),
            ).fetchone()
            if not row:
                return "idle", {}
            try:
                data = json.loads(row["state_json"] or "{}")
            except json.JSONDecodeError:
                data = {}
            return str(row["mode"]), data

    def set_session(
        self,
        user_id: str,
        mode: str,
        state: dict[str, Any],
        conn: sqlite3.Connection | None = None,
    ) -> None:
        ts = now_str()
        payload = json.dumps(state, ensure_ascii=False)
        if conn is not None:
            conn.execute(
                "INSERT INTO session_state(user_id, mode, state_json, updated_at) "
                "VALUES (?, ?, ?, ?) "
                "ON CONFLICT(user_id) DO UPDATE SET "
                "mode = excluded.mode, state_json = excluded.state_json, updated_at = excluded.updated_at",
                (user_id, mode, payload, ts),
            )
            return
        with self.transaction() as c:
            self.set_session(user_id, mode, state, conn=c)

    def clear_session(self, user_id: str, conn: sqlite3.Connection | None = None) -> str:
        prev_mode, prev_data = self.get_session(user_id)
        prev_desc = prev_data.get("title", prev_mode)
        self.set_session(user_id, "idle", {}, conn=conn)
        return str(prev_desc) if prev_mode != "idle" else ""

    # =========================================================================
    # 企业微信 MsgId 栅栏令牌抢占锁 (claim_token) + 崩溃重启安全接管 + 同事务栅栏核验
    # =========================================================================
    def acquire_wecom_msg_claim(self, msg_id: str, wait_seconds: float = 3.5) -> tuple[str, str, str]:
        """
        返回值：(action, cached_reply, claim_token)
        - ('execute', '', token) : 当前请求唯一持有该 token 租约（含接管旧崩溃进程或已过期未提交租约）
        - ('cached', reply, '')  : 已完成记账/处理，直接重放一致结果
        - ('inflight', '', '')   : 同进程另一活跃请求仍在租约期内处理中，上层返回 HTTP 503
        """
        if not msg_id:
            return "execute", "", ""
        now_ts = time.time()
        lease_exp = now_ts + MSG_LEASE_SECONDS
        ts_str = now_str()
        token = secrets.token_hex(16)

        with self.transaction() as conn:
            cur = conn.execute(
                """
                INSERT OR IGNORE INTO wecom_msg_dedup(msg_id, status, boot_id, claim_token, lease_until, reply_cache, created_at, updated_at)
                VALUES (?, 'processing', ?, ?, ?, '', ?, ?)
                """,
                (msg_id, self.boot_id, token, lease_exp, ts_str, ts_str),
            )
            if cur.rowcount == 1:
                return "execute", "", token

            row = conn.execute(
                "SELECT status, boot_id, lease_until, reply_cache FROM wecom_msg_dedup WHERE msg_id=?",
                (msg_id,),
            ).fetchone()
            if row and row["status"] == "done":
                return "cached", str(row["reply_cache"]), ""

            if row and (row["boot_id"] != self.boot_id or float(row["lease_until"] or 0) < now_ts):
                upd = conn.execute(
                    """
                    UPDATE wecom_msg_dedup
                    SET boot_id=?, claim_token=?, lease_until=?, updated_at=?
                    WHERE msg_id=? AND status='processing'
                    """,
                    (self.boot_id, token, lease_exp, ts_str, msg_id),
                )
                if upd.rowcount == 1:
                    return "execute", "", token

        deadline = time.monotonic() + wait_seconds
        while time.monotonic() < deadline:
            time.sleep(0.1)
            now_poll = time.time()
            with self.transaction() as conn:
                row = conn.execute(
                    "SELECT status, boot_id, lease_until, reply_cache FROM wecom_msg_dedup WHERE msg_id=?",
                    (msg_id,),
                ).fetchone()
                if row and row["status"] == "done":
                    return "cached", str(row["reply_cache"]), ""
                if row and (row["boot_id"] != self.boot_id or float(row["lease_until"] or 0) < now_poll):
                    upd = conn.execute(
                        """
                        UPDATE wecom_msg_dedup
                        SET boot_id=?, claim_token=?, lease_until=?, updated_at=?
                        WHERE msg_id=? AND status='processing'
                        """,
                        (self.boot_id, token, now_poll + MSG_LEASE_SECONDS, now_str(), msg_id),
                    )
                    if upd.rowcount == 1:
                        return "execute", "", token
        return "inflight", "", ""

    def assert_wecom_claim_active(self, msg_id: str, claim_token: str, conn: sqlite3.Connection) -> None:
        """在写事务内强制核验当前执行者是否仍持有有效 claim_token；若已过期被他人接管则抛 StaleWeComClaimError 回滚！"""
        if not msg_id or not claim_token:
            return
        row = conn.execute(
            "SELECT status, claim_token, reply_cache FROM wecom_msg_dedup WHERE msg_id=?",
            (msg_id,),
        ).fetchone()
        if (not row) or row["status"] != "processing" or str(row["claim_token"]) != claim_token:
            cached = str(row["reply_cache"]) if (row and row["status"] == "done") else ""
            raise StaleWeComClaimError(cached)

    def complete_wecom_msg_claim(
        self,
        msg_id: str,
        reply_text: str,
        claim_token: str = "",
        conn: sqlite3.Connection | None = None,
    ) -> None:
        if not msg_id:
            return
        ts = now_str()
        if conn is not None:
            if claim_token:
                self.assert_wecom_claim_active(msg_id, claim_token, conn)
                upd = conn.execute(
                    """
                    UPDATE wecom_msg_dedup
                    SET status='done', boot_id=?, lease_until=0, reply_cache=?, updated_at=?
                    WHERE msg_id=? AND status='processing' AND claim_token=?
                    """,
                    (self.boot_id, reply_text, ts, msg_id, claim_token),
                )
                if upd.rowcount != 1:
                    raise StaleWeComClaimError("")
            else:
                conn.execute(
                    """
                    INSERT INTO wecom_msg_dedup(msg_id, status, boot_id, claim_token, lease_until, reply_cache, created_at, updated_at)
                    VALUES (?, 'done', ?, '', 0, ?, ?, ?)
                    ON CONFLICT(msg_id) DO UPDATE SET
                        status='done', boot_id=excluded.boot_id, lease_until=0,
                        reply_cache=excluded.reply_cache, updated_at=excluded.updated_at
                    """,
                    (msg_id, self.boot_id, reply_text, ts, ts),
                )
            return
        with self.transaction() as c:
            self.complete_wecom_msg_claim(msg_id, reply_text, claim_token=claim_token, conn=c)

    # =========================================================================
    # 持久化企微单据推送任务队列（支持全量排空与处理期间新任务接续）
    # =========================================================================
    def enqueue_wecom_push(
        self,
        user_id: str,
        file_path: Path,
        touser: str = "",
        conn: sqlite3.Connection | None = None,
    ) -> int:
        """
        将待推送单据持久化入队：
        优先保存相对于当前账本根目录 (data_dir) 的相对路径（如 '02_销售合同与发货/合同PDF/单001_...pdf'），
        确保切换或迁移账本到新移动硬盘并拔掉旧盘后，推送队列依然能从新账本无缝定位文件（且不在数据库残留本机绝对路径）！
        """
        ts = now_str()
        raw_to = touser or (user_id[6:] if user_id.startswith("wecom:") else user_id)
        fp_obj = Path(file_path)
        data_root = self.db_path.resolve().parent.parent
        stored_path = fp_obj.as_posix()
        if fp_obj.is_absolute():
            try:
                stored_path = fp_obj.resolve().relative_to(data_root).as_posix()
            except ValueError:
                stored_path = str(fp_obj)
        if conn is not None:
            cur = conn.execute(
                """
                INSERT INTO wecom_push_log(user_id, touser, file_name, file_path, status, attempts, detail, created_at, updated_at)
                VALUES (?, ?, ?, ?, 'pending', 0, '已持久入队等待推送', ?, ?)
                """,
                (user_id, raw_to, fp_obj.name, stored_path, ts, ts),
            )
            return int(cur.lastrowid)
        with self.transaction() as c:
            return self.enqueue_wecom_push(user_id, fp_obj, touser=raw_to, conn=c)

    def fetch_pending_pushes(self, limit: int = 50) -> list[dict[str, Any]]:
        with self.connect() as conn:
            rows = conn.execute(
                "SELECT * FROM wecom_push_log WHERE status='pending' ORDER BY id ASC LIMIT ?",
                (int(limit),),
            ).fetchall()
            return [dict(r) for r in rows]

    def update_wecom_push(self, log_id: int, status: str, detail: str = "") -> None:
        with self.transaction() as conn:
            conn.execute(
                "UPDATE wecom_push_log SET status=?, attempts=attempts+1, detail=?, updated_at=? WHERE id=?",
                (status, detail, now_str(), log_id),
            )
