"""
零AI · 通用企微指令进销存系统 - 双端口物理隔离服务端 (V2.0 多行业增强版)
核心特性：
1. 双端口物理隔离：8790 本机极简管理工作台（严禁穿透公网） vs 8791 纯企微加密回调（static_folder=None，严格仅 /wecom/callback 与 /wecom/health 两个路由）。
2. 自由指定数据存储文件夹：首次安装或日常使用均可一键选择/切换账本数据存放文件夹（本地磁盘、D 盘或外接移动硬盘），支持携数据平滑迁移。
3. 定期低库存预警与经营自动播报：默认每月自动播报一次（支持 每月 / 每月X号 / 每15天 / 每周 / 关闭），电脑打开自动展示，配齐企微可自动推送到手机。
4. 全中文“人话故障翻译”：文件被 Excel 占用、误传老版 .xls、移动硬盘未插好或企微后台缺 IP 白名单，一律用大白话提示原因与解决办法。
"""
from __future__ import annotations

import contextlib
import datetime as dt
import hmac
import io
import json
import os
import re
import secrets
import shutil
import subprocess
import sys
import tempfile
import threading
import time
import webbrowser
from dataclasses import dataclass, field
from pathlib import Path
from threading import Timer
from typing import Any

from flask import Flask, Response, abort, jsonify, render_template_string, request, send_file
from werkzeug.serving import make_server

from core.command_engine import CommandEngine
from core.db import LedgerDB, StaleWeComClaimError
from core.human_archive import sync_human_folders_safe
from core.init_excel import (
    ImportCommittedFileSyncWarning,
    _acquire_import_publish_lock,
    generate_template_bytes,
    import_via_candidate_and_selftest,
    reconcile_committed_assets,
)
from core.smart_assist import (
    check_and_consume_periodic_digest,
    detect_xls_binary_hint,
    mark_periodic_digest_delivered,
    normalize_broadcast_schedule,
    peek_periodic_digest,
    record_periodic_digest_error,
    translate_error_to_plain_chinese,
)
from core.wecom_crypto import WeComApiClient, WeComCrypto, WeComCryptoError


APP_VERSION = "2.3.1"
BASE_DIR = Path(__file__).resolve().parent
STORAGE_POINTER_FILE = BASE_DIR / ".erp_storage_path.json"

ALLOWED_PUBLIC_SUBDIRS = (
    "01_仓库出入库",
    "02_销售合同与发货",
    "03_寄样台账",
    "04_客户与成本价格档案",
    "05_财务收款与发票",
)

PROXY_HEADERS = (
    "X-Forwarded-For",
    "X-Real-IP",
    "Forwarded",
    "CF-Connecting-IP",
    "True-Client-IP",
    "X-Forwarded-Host",
    "X-Original-Forwarded-For",
)


def resolve_default_data_dir() -> Path:
    env_dir = os.environ.get("ERP_DATA_DIR", "").strip()
    if env_dir:
        return Path(env_dir).expanduser().resolve()
    if STORAGE_POINTER_FILE.is_file():
        try:
            obj = json.loads(STORAGE_POINTER_FILE.read_text(encoding="utf-8"))
            saved = str(obj.get("data_dir") or "").strip()
            if saved:
                return Path(saved).expanduser().resolve()
        except Exception:
            pass
    return (BASE_DIR / "公司账本数据").resolve()


class ContextSwitchGate:
    """
    跨双端口（8790 管理台 + 8791 企微回调）共享的读写门闩（写优先）：
    - 所有读写当前账本的请求持 read_lock() 并发运行；
    - 切换/迁移账本存储文件夹 (/api/storage_dir) 时持 exclusive_lock()：
      1) 等待所有正在执行的入库/开单/导入请求完整提交并回执完毕；
      2) 阻塞后续新请求直至 SQLite 在线事务级备份 (sqlite3 backup) 与目录切换完成；
      3) 唤醒后的后续请求直接在新账本上执行！
    彻底保证“只要任何入口已回执成功，切换后的账本就 100% 查得到同一笔流水”。
    """

    def __init__(self) -> None:
        self._cond = threading.Condition(threading.Lock())
        self._active_readers = 0
        self._writer_active = False
        self._waiting_writers = 0

    @contextlib.contextmanager
    def read_lock(self):
        with self._cond:
            while self._writer_active or self._waiting_writers > 0:
                self._cond.wait()
            self._active_readers += 1
        try:
            yield
        finally:
            with self._cond:
                self._active_readers -= 1
                if self._active_readers == 0:
                    self._cond.notify_all()

    @contextlib.contextmanager
    def exclusive_lock(self):
        with self._cond:
            self._waiting_writers += 1
            try:
                while self._writer_active or self._active_readers > 0:
                    self._cond.wait()
                self._writer_active = True
            finally:
                self._waiting_writers -= 1
        try:
            yield
        finally:
            with self._cond:
                self._writer_active = False
                self._cond.notify_all()


@dataclass
class ERPContext:
    data_dir: Path
    sys_dir: Path
    db_path: Path
    seal_dir: Path
    tpl_path: Path
    wecom_cfg_path: Path
    db: LedgerDB
    engine: CommandEngine
    admin_token: str
    startup_saved_draft: Path | None = None
    switch_gate: ContextSwitchGate = field(default_factory=ContextSwitchGate)
    push_signal_lock: threading.Lock = field(default_factory=threading.Lock)
    push_cond: threading.Condition = field(init=False)
    push_running: bool = False
    push_requested: bool = False
    push_retired: bool = False

    def __post_init__(self) -> None:
        self.push_cond = threading.Condition(self.push_signal_lock)

    def retire_and_wait_pushes(self) -> None:
        """
        迁移或切换账本目录前调用：
        1) 立即置 push_retired=True，阻止旧上下文继续取下一份待发单据或响应延迟启动的异步推送线程；
        2) 若当前恰有一份单据已经调用了企微发送接口、尚在等待 HTTP 回执，阻塞等待其收到回执并写回旧账库 (accepted/failed) 后再返回，
           确保随后 clone_to 复制到新账本的队列状态已包含该回执，绝不在新账本上把同一份合同重复推送第二次！
        """
        with self.push_cond:
            self.push_retired = True
            self.push_requested = False
            while self.push_running:
                self.push_cond.wait()

    def unretire_pushes(self) -> None:
        """若迁移在正式切换生效前异常中止，恢复原上下文推送队列活性。"""
        with self.push_cond:
            self.push_retired = False

    def load_wecom_cfg(self) -> dict[str, str]:
        if not self.wecom_cfg_path.is_file():
            return {}
        try:
            return json.loads(self.wecom_cfg_path.read_text(encoding="utf-8"))
        except Exception:
            return {}

    def build_api_client(self) -> WeComApiClient:
        wcfg = self.load_wecom_cfg()
        return WeComApiClient(
            corp_id=wcfg.get("corp_id", ""),
            corp_secret=wcfg.get("corp_secret", ""),
            agent_id=wcfg.get("agent_id", ""),
        )


def _resolve_push_target_file(ctx: ERPContext, row: dict[str, Any]) -> Path | None:
    """
    按当前生效账本目录 (ctx.data_dir) 定位待推送单据文件，并 100% 兼容历史绝对路径记录：
    1) 若 file_path 为相对路径（V2.2+ 标准），直接在 ctx.data_dir 下解析；
    2) 若 file_path 为迁移前旧盘留下的绝对路径（如 /OldDisk/账本/02_销售合同与发货/合同PDF/单001_...pdf），
       自动提取公开归档子目录相对后缀映射至当前 ctx.data_dir，即使旧盘已拔除也能从新账本无缝取件发送！
    3) 按 file_name 在当前账本的合同 PDF 与寄样单 PDF 目录兜底定位；
    4) 最后才回退检查原始绝对路径（兼容自定义测试路径）。
    """
    data_root = ctx.data_dir.resolve()
    raw_fp = str(row.get("file_path") or "").strip()
    fname = Path(str(row.get("file_name") or "").strip()).name

    if raw_fp:
        is_win_abs = bool(re.match(r"^[A-Za-z]:[\\/]", raw_fp))
        p_obj = Path(raw_fp)
        if not p_obj.is_absolute() and not is_win_abs:
            cand = (data_root / raw_fp).resolve()
            if cand.is_relative_to(data_root) and cand.is_file():
                return cand
        else:
            norm_fp = raw_fp.replace("\\", "/")
            for sub in ALLOWED_PUBLIC_SUBDIRS:
                marker = f"/{sub}/"
                if marker in norm_fp:
                    rel_tail = f"{sub}/{norm_fp.split(marker, 1)[1]}"
                    cand = (data_root / rel_tail).resolve()
                    if cand.is_relative_to(data_root) and cand.is_file():
                        return cand

    if fname:
        for pdf_cand in (
            data_root / "02_销售合同与发货" / "合同PDF" / fname,
            data_root / "03_寄样台账" / "寄样单PDF" / fname,
        ):
            if pdf_cand.is_file():
                return pdf_cand.resolve()

    if raw_fp:
        p_abs = Path(raw_fp)
        if p_abs.is_file():
            return p_abs.resolve()

    return None


def drain_pending_wecom_pushes(ctx: ERPContext) -> int:
    """
    持续排空持久化推送队列（直到队列彻底为空，绝不遗漏第 51+ 份或并发新入队单据！）：
    - 并发期间若有新开单调用，仅置 ctx.push_requested = True，当前消费者在队空退出前原子复查信号无缝接续下一轮。
    - 迁移协同：每次取件前核对 ctx.push_retired；已在途的单据必定在写完回执后通知 push_cond，杜绝迁移前后双发同一份合同！
    - 优先从当前活跃账本目录定位 PDF（兼容迁移后旧盘拔除的历史绝对路径记录）。
    - 推送失败详情自动经过 translate_error_to_plain_chinese 转为大白话保存。
    """
    with ctx.push_cond:
        if ctx.push_retired:
            return 0
        ctx.push_requested = True
        if ctx.push_running:
            return 0
        ctx.push_running = True

    processed = 0
    try:
        while True:
            with ctx.push_cond:
                if ctx.push_retired:
                    ctx.push_running = False
                    ctx.push_cond.notify_all()
                    return processed
                ctx.push_requested = False

            client = ctx.build_api_client()
            if not client.is_configured():
                with ctx.push_cond:
                    ctx.push_running = False
                    ctx.push_cond.notify_all()
                return processed

            pending = ctx.db.fetch_pending_pushes(limit=50)
            if not pending:
                with ctx.push_cond:
                    if ctx.push_requested and not ctx.push_retired:
                        continue
                    ctx.push_running = False
                    ctx.push_cond.notify_all()
                    return processed

            for row in pending:
                with ctx.push_cond:
                    if ctx.push_retired:
                        ctx.push_running = False
                        ctx.push_cond.notify_all()
                        return processed

                log_id = int(row["id"])
                fpath = _resolve_push_target_file(ctx, row)
                if fpath is None:
                    sync_human_folders_safe(ctx.db, ctx.data_dir)
                    fpath = _resolve_push_target_file(ctx, row)
                try:
                    if fpath is None or not fpath.is_file():
                        raise FileNotFoundError(f"本地单据文件尚未就绪：{row['file_name']}")
                    touser = str(row.get("touser") or row["user_id"])
                    detail = client.send_file_to_user(touser, fpath)
                    ctx.db.update_wecom_push(log_id, "accepted", detail)
                except Exception as exc:
                    plain_detail = translate_error_to_plain_chinese(exc)[:240]
                    ctx.db.update_wecom_push(log_id, "failed", plain_detail)
                processed += 1
    except BaseException:
        with ctx.push_cond:
            ctx.push_running = False
            ctx.push_cond.notify_all()
        raise


def trigger_async_push_drain(ctx: ERPContext) -> None:
    threading.Thread(target=drain_pending_wecom_pushes, args=(ctx,), daemon=True).start()


def build_context(
    data_dir: Path | None = None,
    resume_pushes_async: bool = True,
    preserve_admin_token: str = "",
    switch_gate: ContextSwitchGate | None = None,
) -> ERPContext:
    actual_data_dir = (Path(data_dir).expanduser() if data_dir else resolve_default_data_dir()).resolve()
    sys_dir = actual_data_dir / ".system"
    actual_db_path = sys_dir / "ledger.db"
    actual_seal_dir = sys_dir / "seals"
    actual_tpl_path = actual_data_dir / "00_新手一次性初始化总表.xlsx"
    actual_wecom_cfg = sys_dir / "wecom_config.json"

    actual_seal_dir.mkdir(parents=True, exist_ok=True)
    db = LedgerDB(actual_db_path)
    second_saved_draft = reconcile_committed_assets(db, actual_tpl_path, actual_seal_dir)
    startup_saved_draft = second_saved_draft or db.last_reconciled_draft
    if startup_saved_draft is not None:
        print(f"💡 [恢复保护] 启动恢复已提交总表前检测到未入账文件，已自动留存草稿副本：{startup_saved_draft}")
    engine = CommandEngine(db, actual_data_dir, auto_sync_folders=True)
    if startup_saved_draft is not None:
        engine.pending_recovery_draft_name = startup_saved_draft.name
    sync_human_folders_safe(db, actual_data_dir)

    ctx = ERPContext(
        data_dir=actual_data_dir,
        sys_dir=sys_dir,
        db_path=actual_db_path,
        seal_dir=actual_seal_dir,
        tpl_path=actual_tpl_path,
        wecom_cfg_path=actual_wecom_cfg,
        db=db,
        engine=engine,
        admin_token=preserve_admin_token or secrets.token_urlsafe(32),
        startup_saved_draft=startup_saved_draft,
        switch_gate=switch_gate or ContextSwitchGate(),
    )
    if resume_pushes_async and ctx.build_api_client().is_configured():
        trigger_async_push_drain(ctx)
    return ctx


def _is_direct_loopback_request() -> bool:
    remote = (request.remote_addr or "").strip()
    if remote not in {"127.0.0.1", "::1"}:
        return False
    for h in PROXY_HEADERS:
        if request.headers.get(h):
            return False
    host_only = (request.host or "").split(":", 1)[0].strip().lower()
    if host_only not in {"127.0.0.1", "localhost", "[::1]", "::1"}:
        return False
    return True


def create_callback_app(ctx: ERPContext, ctx_holder: list[ERPContext] | None = None) -> Flask:
    """
    独立纯回调 Flask 应用（默认运行在 8791 端口）：
    static_folder=None 关闭默认静态路由，整个实例物理上【严格只有 /wecom/callback 与 /wecom/health 两个路由】！
    """
    cb_app = Flask("erp_wecom_callback", static_folder=None)
    cb_app.config["MAX_CONTENT_LENGTH"] = 16 * 1024 * 1024
    cb_app.config["ERP_CTX"] = ctx

    def _cur_ctx() -> ERPContext:
        return ctx_holder[0] if ctx_holder else cb_app.config["ERP_CTX"]

    @cb_app.get("/wecom/health")
    def wecom_health():
        return jsonify({"ok": True, "role": "wecom-callback-only", "version": APP_VERSION})

    @cb_app.route("/wecom/callback", methods=["GET", "POST"])
    def wecom_callback():
        gate = _cur_ctx().switch_gate
        with gate.read_lock():
            return _handle_wecom_callback(_cur_ctx())

    return cb_app


def _handle_wecom_callback(ctx: ERPContext):
    wcfg = ctx.load_wecom_cfg()
    if not (wcfg.get("corp_id") and wcfg.get("token") and wcfg.get("encoding_aes_key")):
        return "WeCom callback not configured yet", 503

    try:
        crypto = WeComCrypto(
            token=wcfg["token"],
            encoding_aes_key=wcfg["encoding_aes_key"],
            corp_id=wcfg["corp_id"],
        )
    except WeComCryptoError as exc:
        return f"Invalid WeCom config: {exc}", 500

    msg_sig = request.args.get("msg_signature", "")
    timestamp = request.args.get("timestamp", "")
    nonce = request.args.get("nonce", "")

    if request.method == "GET":
        echostr = request.args.get("echostr", "")
        try:
            plain_echo = crypto.verify_url(msg_sig, timestamp, nonce, echostr)
            return plain_echo, 200, {"Content-Type": "text/plain; charset=utf-8"}
        except WeComCryptoError:
            return "Signature or decrypt failed", 403

    raw_xml = request.data.decode("utf-8", errors="ignore")
    try:
        msg_dict = crypto.decrypt_callback_xml(msg_sig, timestamp, nonce, raw_xml)
    except WeComCryptoError:
        return "Invalid encrypted callback", 403

    msg_id = msg_dict.get("MsgId", "").strip()
    from_user = msg_dict.get("FromUserName", "").strip() or "wecom_user"
    to_user = msg_dict.get("ToUserName", "").strip() or wcfg["corp_id"]
    msg_type = msg_dict.get("MsgType", "").strip().lower()

    claim_token = ""
    if msg_id:
        claim_action, cached_reply, claim_token = ctx.db.acquire_wecom_msg_claim(msg_id)
        if claim_action == "cached":
            enc_resp = crypto.build_encrypted_reply_xml(
                cached_reply or "（消息已处理）", from_user, to_user, nonce=nonce
            )
            return enc_resp, 200, {"Content-Type": "application/xml; charset=utf-8"}
        if claim_action == "inflight":
            return "Message currently processing", 503

    api_client = ctx.build_api_client()
    push_enabled = api_client.is_configured()
    reply_text = ""
    push_queued = False

    try:
        if msg_type == "text":
            content = msg_dict.get("Content", "").strip()
            rep = ctx.engine.handle_message(
                content,
                user_id=from_user,
                wecom_msg_id=msg_id,
                wecom_claim_token=claim_token,
                is_local_admin=False,
                wecom_push_enabled=push_enabled,
                channel="wecom",
            )
            reply_text = rep.text
            push_queued = rep.push_queued
        elif msg_type == "file":
            media_id = msg_dict.get("MediaId", "").strip()
            file_name = msg_dict.get("FileName", "upload.xlsx").strip()
            imported_in_tx = False
            if file_name.lower().endswith(".xls"):
                reply_text = "⚠️ 你发送的是老版 .xls 表格，请用 Excel 或 WPS 打开后点【另存为 → Excel 工作簿 (.xlsx)】再发。"
            elif not file_name.lower().endswith(".xlsx"):
                reply_text = "⚠️ 目前仅支持发送 .xlsx 格式的《新手一次性初始化总表.xlsx》。"
            elif not push_enabled:
                reply_text = "⚠️ 收到 Excel 文件，但尚未在本机工作台填写 Secret 与 AgentId，暂无法拉取媒体文件。请在本机网页上传或补齐配置。"
            else:
                try:
                    x_bytes = api_client.download_media(media_id)
                    fd, tmp_p = tempfile.mkstemp(prefix=".wecom_xlsx_", suffix=".xlsx", dir=str(ctx.sys_dir))
                    os.close(fd)
                    tmp_path = Path(tmp_p)
                    try:
                        tmp_path.write_bytes(x_bytes)
                        summary, report = import_via_candidate_and_selftest(
                            target_db=ctx.db,
                            candidate_excel=tmp_path,
                            master_tpl_path=ctx.tpl_path,
                            seal_dir=ctx.seal_dir,
                            wecom_msg_id=msg_id,
                            wecom_claim_token=claim_token,
                        )
                        imported_in_tx = True
                        sync_human_folders_safe(ctx.db, ctx.data_dir)
                        b_ver = int(summary.get("bundle_version") or 1)
                        reply_text = (
                            f"🎉 【候选核验通过 · 已无损合并启用新总表（第 v{b_ver} 版）！】\n"
                            f"公司：{summary['company_name']} | 原料 {summary['raw_materials_count']} 种、成品 {summary['products_count']} 种\n\n"
                            f"{report['report_text']}"
                        )
                    finally:
                        tmp_path.unlink(missing_ok=True)
                except StaleWeComClaimError:
                    raise
                except ImportCommittedFileSyncWarning as warn_exc:
                    imported_in_tx = True
                    sync_human_folders_safe(ctx.db, ctx.data_dir)
                    s = warn_exc.summary
                    stage_tip = "本地文件已同步、仅恢复日志待清理" if warn_exc.files_all_synced else "本地总表/备份文件待恢复"
                    reply_text = (
                        f"⚠️ 【正式账库已提交启用新版（第 v{warn_exc.bundle_version} 版），{stage_tip}】\n"
                        f"已生效版本：v{warn_exc.bundle_version}（公司：{s['company_name']} | 原料 {s['raw_materials_count']} 种、成品 {s['products_count']} 种）\n"
                        f"说明：账库已正式生效无需重传（{warn_exc.file_error}），发【刷新文件夹】或重启即可自动补齐清理。"
                    )
                except Exception as exc:
                    cur_assets = ctx.db.get_committed_assets()
                    cur_ver = int(cur_assets["bundle_version"]) if cur_assets else 0
                    cur_comp = ctx.db.get_setting("company_name", "")
                    plain_exc = translate_error_to_plain_chinese(exc)
                    reply_text = f"❌ 导入未提交（原账本未受影响，当前已生效版本仍为第 v{cur_ver} 版【{cur_comp}】）：\n{plain_exc}"
            if msg_id and not imported_in_tx:
                ctx.db.complete_wecom_msg_claim(msg_id, reply_text, claim_token=claim_token)
        else:
            reply_text = "💡 本系统为纯文字指令版（零AI），请直接发送中文指令（发【指令】看菜单，发【编号】查产品简码，发【结束】重置状态）。"
            if msg_id:
                ctx.db.complete_wecom_msg_claim(msg_id, reply_text, claim_token=claim_token)
    except StaleWeComClaimError as stale:
        if stale.cached_reply:
            enc_cached = crypto.build_encrypted_reply_xml(stale.cached_reply, from_user, to_user, nonce=nonce)
            return enc_cached, 200, {"Content-Type": "application/xml; charset=utf-8"}
        return "Lease superseded by newer retry", 503
    except Exception as exc:
        reply_text = f"❌ 操作遇到问题：{translate_error_to_plain_chinese(exc)}"
        if msg_id:
            try:
                ctx.db.complete_wecom_msg_claim(msg_id, reply_text, claim_token=claim_token)
            except StaleWeComClaimError as stale:
                if stale.cached_reply:
                    enc_cached = crypto.build_encrypted_reply_xml(stale.cached_reply, from_user, to_user, nonce=nonce)
                    return enc_cached, 200, {"Content-Type": "application/xml; charset=utf-8"}
                return "Lease superseded by newer retry", 503

    if push_queued and push_enabled:
        trigger_async_push_drain(ctx)

    enc_xml = crypto.build_encrypted_reply_xml(reply_text, from_user, to_user, nonce=nonce)
    return enc_xml, 200, {"Content-Type": "application/xml; charset=utf-8"}


def _validate_safe_storage_target(raw_target: str) -> Path:
    cleaned = (raw_target or "").strip()
    if not cleaned:
        raise ValueError("请填写或选择要存放账本数据的文件夹路径")
    target = Path(cleaned).expanduser().resolve()

    # 拦截系统核心目录、敏感凭据目录或项目源码自身目录
    forbidden_exact = {
        Path("/").resolve(),
        BASE_DIR.resolve(),
        (BASE_DIR / "core").resolve(),
        (BASE_DIR / "scripts").resolve(),
        (BASE_DIR / "tests").resolve(),
        (BASE_DIR / "dist").resolve(),
    }
    if target in forbidden_exact:
        raise ValueError("不能直接选择程序源码根目录本身作为账本文件夹，请选择其下的子文件夹或移动硬盘上的独立文件夹")

    parts_low = {p.lower() for p in target.parts}
    if parts_low & {".ssh", ".aws", ".gnupg"}:
        raise ValueError("安全限制：不能将账本存放在系统密钥或敏感配置目录中")

    for sys_prefix in ("/System", "/etc", "/private/etc", "/bin", "/sbin", "/usr", "C:\\Windows", "C:\\Program Files"):
        sp = Path(sys_prefix)
        if str(target).lower().startswith(str(sp).lower()):
            raise ValueError("安全限制：不能选择操作系统核心目录存放账本，请选择桌面、D盘或移动硬盘中的普通文件夹")

    return target


def create_app(
    data_dir: Path | None = None,
    ctx: ERPContext | None = None,
    ctx_holder: list[ERPContext] | None = None,
) -> Flask:
    """本机管理工作台 Flask 应用（默认仅绑定 127.0.0.1:8790，严禁穿透至公网）。"""
    initial_ctx = ctx or build_context(data_dir=data_dir)
    holder = ctx_holder if ctx_holder is not None else [initial_ctx]
    holder[0] = initial_ctx
    pointer_file = (
        (Path(data_dir).resolve().parent / ".erp_storage_path.json")
        if (data_dir is not None and ctx is None)
        else STORAGE_POINTER_FILE
    )

    admin_token = initial_ctx.admin_token
    admin_password = os.environ.get("ERP_ADMIN_PASSWORD", "").strip()
    callback_port = int(os.environ.get("ERP_CALLBACK_PORT", "8791"))

    app = Flask(__name__)
    app.config["MAX_CONTENT_LENGTH"] = 16 * 1024 * 1024
    app.config["ERP_ADMIN_TOKEN"] = admin_token

    def _sync_app_cfg(c: ERPContext) -> None:
        holder[0] = c
        app.config["ERP_CTX"] = c
        app.config["ERP_DB"] = c.db
        app.config["ERP_ENGINE"] = c.engine
        app.config["ERP_DATA_DIR"] = c.data_dir

    _sync_app_cfg(initial_ctx)

    def _cur() -> ERPContext:
        return holder[0]

    switch_gate = initial_ctx.switch_gate

    def _require_local_admin(require_csrf: bool = False) -> None:
        if not _is_direct_loopback_request():
            abort(403, description="安全限制：本地管理工作台仅允许在本机访问；企业微信公网穿透请仅转发独立的 8791 纯回调端口。")
        if admin_password:
            auth = request.authorization
            if not auth or not hmac.compare_digest(auth.password or "", admin_password):
                abort(
                    Response(
                        "请输入本地管理台访问密码",
                        401,
                        {"WWW-Authenticate": 'Basic realm="WeCom-Simple-ERP-Local-Admin"'},
                    )
                )
        if require_csrf:
            sent = request.headers.get("X-Admin-Token", "")
            if not sent or not hmac.compare_digest(sent, admin_token):
                abort(403, description="安全限制：缺少或无效的本机管理令牌，请刷新页面后重试。")

    @app.get("/api/health")
    def health():
        return jsonify({"ok": True, "service": "wecom-simple-erp", "role": "local-admin", "version": APP_VERSION})

    @app.get("/")
    def index():
        _require_local_admin(require_csrf=False)
        with switch_gate.read_lock():
            c = _cur()
            settings = c.db.get_all_settings()
            wcfg = c.load_wecom_cfg()
            is_init = settings.get("initialized") == "1"
            auto_digest = check_and_consume_periodic_digest(c.db, c.sys_dir, channel="web") if is_init else None
            data_dir_str = str(c.data_dir)
            saved_draft_name = c.startup_saved_draft.name if c.startup_saved_draft else ""
            with c.db.connect() as conn:
                codes = dict(conn.execute("SELECT category, MIN(code) FROM items GROUP BY category"))
        return render_template_string(
            INDEX_HTML,
            company_name=settings.get("company_name", ""),
            initialized=is_init,
            material_code=codes.get("原料") or codes.get("成品") or "物品编号",
            product_code=codes.get("成品") or codes.get("原料") or "产品编号",
            report_schedule=settings.get("report_schedule", "每月") or "每月",
            data_dir=data_dir_str,
            admin_token=admin_token,
            callback_port=callback_port,
            wecom_corp_id=wcfg.get("corp_id", ""),
            wecom_agent_id=wcfg.get("agent_id", ""),
            wecom_report_touser=wcfg.get("report_touser", ""),
            wecom_configured=bool(wcfg.get("corp_id") and wcfg.get("token") and wcfg.get("encoding_aes_key")),
            startup_saved_draft=saved_draft_name,
            auto_digest=(auto_digest or ""),
        )

    @app.get("/api/template")
    def download_template():
        _require_local_admin(require_csrf=False)
        mode = request.args.get("mode", "demo")
        if mode == "current":
            with switch_gate.read_lock():
                c = _cur()
                if c.db.get_setting("initialized") != "1":
                    abort(404)
                assets = c.db.get_committed_assets()
                content = bytes(assets["excel_blob"]) if assets else c.tpl_path.read_bytes()
            filename = "本厂初始化总表.xlsx"
        elif mode in ("blank", "demo"):
            content = generate_template_bytes(with_demo_data=mode == "demo")
            filename = "00_新手一次性初始化总表(" + ("空白版" if mode == "blank" else "演示版") + ").xlsx"
        else:
            abort(400, description="请选择演示版、空白版或本厂总表")
        response = send_file(io.BytesIO(content), as_attachment=True, download_name=filename)
        response.cache_control.no_store = True
        return response

    @app.post("/api/pick_folder_dialog")
    def pick_folder_dialog():
        """在本机桌面弹出系统原生“选择文件夹”窗口（无头环境优雅回退手动输入）。"""
        _require_local_admin(require_csrf=True)
        try:
            if sys.platform == "darwin":
                res = subprocess.run(
                    [
                        "/usr/bin/osascript",
                        "-e",
                        'POSIX path of (choose folder with prompt "请选择进销存账本数据的存放文件夹（如桌面或移动硬盘）：")',
                    ],
                    capture_output=True,
                    text=True,
                    timeout=60,
                )
                if res.returncode == 0 and res.stdout.strip():
                    return jsonify({"ok": True, "path": res.stdout.strip()})
                return jsonify({"ok": False, "cancelled": True})
            if sys.platform == "win32":
                ps_cmd = (
                    "Add-Type -AssemblyName System.Windows.Forms; "
                    "$f = New-Object System.Windows.Forms.FolderBrowserDialog; "
                    "$f.Description = '请选择进销存账本数据的存放文件夹'; "
                    "if ($f.ShowDialog() -eq 'OK') { Write-Output $f.SelectedPath }"
                )
                res = subprocess.run(["powershell", "-NoProfile", "-Command", ps_cmd], capture_output=True, text=True, timeout=60)
                if res.returncode == 0 and res.stdout.strip():
                    return jsonify({"ok": True, "path": res.stdout.strip()})
                return jsonify({"ok": False, "cancelled": True})
        except Exception:
            pass
        return jsonify({"ok": False, "cancelled": True, "hint": "未能唤起系统弹窗，请直接在输入框中填写或粘贴文件夹路径。"})

    @app.post("/api/open_local_folder")
    def open_local_folder():
        _require_local_admin(require_csrf=True)
        c = _cur()
        try:
            if sys.platform == "darwin":
                subprocess.Popen(["/usr/bin/open", str(c.data_dir)])
            elif sys.platform == "win32":
                os.startfile(str(c.data_dir))  # type: ignore[attr-defined]
            return jsonify({"ok": True, "path": str(c.data_dir)})
        except Exception as exc:
            return jsonify({"ok": False, "error": translate_error_to_plain_chinese(exc, "打开本地账本文件夹")}), 400

    @app.post("/api/storage_dir")
    def switch_storage_dir():
        """
        事务级无损切换或初始化数据存放文件夹：
        - 独占持有 switch_gate.exclusive_lock()，等待所有在途入库/开单/导入请求完整提交后再开始快照，
          且迁移期间新到的请求在门闩外排队等候，切换完成后直接写入新账本；
        - 使用 sqlite3 在线 backup (c.db.clone_to) 原子复制含 WAL 未刷页在内的完整最新账库，杜绝 raw copytree 漏掉并发已回执流水！
        """
        _require_local_admin(require_csrf=True)
        body = request.get_json(silent=True) or {}
        raw_target = str(body.get("target_dir") or "").strip()
        copy_current = bool(body.get("copy_current", False))

        try:
            target_path = _validate_safe_storage_target(raw_target)
            with switch_gate.exclusive_lock():
                c = _cur()
                if copy_current and target_path != c.data_dir and target_path.is_relative_to(c.data_dir):
                    raise ValueError("目标文件夹不能放在当前账本文件夹的内部子目录中，请选并列的其他文件夹或移动硬盘目录")

                target_path.mkdir(parents=True, exist_ok=True)
                probe = target_path / ".write_probe_erp"
                probe.write_text("ok", encoding="utf-8")
                probe.unlink(missing_ok=True)

                migrated_data = False
                switching_dir = target_path != c.data_dir
                if copy_current and switching_dir:
                    dst_db = target_path / ".system" / "ledger.db"
                    if dst_db.is_file():
                        raise ValueError(
                            f"目标文件夹“{target_path}”里已经有一套现成账本了！为防覆盖旧账，请取消勾选“复制当前数据”直接切换打开它，或选一个空文件夹。"
                        )
                    # 迁移复制前保护目标目录中用户已放置的任何总表草稿或其他既有文件，绝不静默覆盖！
                    benign_os_files = {".DS_Store", "Thumbs.db", "desktop.ini", ".write_probe_erp"}
                    preexisting_files = [
                        p
                        for p in target_path.rglob("*")
                        if p.is_file() and p.name not in benign_os_files
                    ]
                    if preexisting_files:
                        has_pre_tpl = (target_path / "00_新手一次性初始化总表.xlsx").is_file()
                        if has_pre_tpl:
                            raise ValueError(
                                f"目标文件夹“{target_path}”里已经有一份《00_新手一次性初始化总表.xlsx》（可能是你提前填好的总表草稿）！"
                                f"为防覆盖丢失你填好的内容，本次已停止复制。\n"
                                f"👉 若要将当前账本迁移过去，请新建一个全新的空文件夹；"
                                f"若要用该文件夹里填好的总表开新账，请取消勾选“复制当前数据”后再点保存！"
                            )
                        sample_rel = preexisting_files[0].relative_to(target_path).as_posix()
                        raise ValueError(
                            f"目标文件夹“{target_path}”不是空文件夹（已存在《{sample_rel}》等文件）！"
                            f"为防覆盖原有文件，迁移当前账本请选择一个空文件夹。"
                        )

                if not switching_dir:
                    default_dir = (BASE_DIR / "公司账本数据").resolve()
                    if target_path == default_dir and pointer_file == STORAGE_POINTER_FILE:
                        pointer_file.unlink(missing_ok=True)
                    else:
                        pointer_file.write_text(
                            json.dumps({"data_dir": str(target_path)}, ensure_ascii=False, indent=2),
                            encoding="utf-8",
                        )
                    st = c.db.get_all_settings()
                    new_dir_str = str(c.data_dir)
                else:
                    # 关键防重推屏障：先冻结旧上下文后续取件，并等待已在途发送的那份合同写完回执落库后，再复制账库并启动新上下文推送！
                    c.retire_and_wait_pushes()
                    switched_ok = False
                    try:
                        if copy_current:
                            dst_db = target_path / ".system" / "ledger.db"
                            skip_names = {
                                "ledger.db",
                                "ledger.db-wal",
                                "ledger.db-shm",
                                "ledger.db-journal",
                                ".import_lock.sqlite",
                                ".import_lock.sqlite-wal",
                                ".import_lock.sqlite-shm",
                                ".import_publish.lock",
                                ".write_probe_erp",
                            }

                            def _ignore_ephemeral(_src_dir: str, names: list[str]) -> set[str]:
                                return {
                                    n
                                    for n in names
                                    if n in skip_names
                                    or n.startswith((".tmp_", ".staged_", ".candidate_", ".wecom_xlsx_"))
                                }

                            with _acquire_import_publish_lock(c.db, c.sys_dir):
                                sync_human_folders_safe(c.db, c.data_dir)
                                shutil.copytree(c.data_dir, target_path, dirs_exist_ok=True, ignore=_ignore_ephemeral)
                                c.db.clone_to(dst_db)
                            migrated_data = True

                        new_ctx = build_context(
                            data_dir=target_path,
                            resume_pushes_async=False,
                            preserve_admin_token=admin_token,
                            switch_gate=switch_gate,
                        )
                        default_dir = (BASE_DIR / "公司账本数据").resolve()
                        if target_path == default_dir and pointer_file == STORAGE_POINTER_FILE:
                            pointer_file.unlink(missing_ok=True)
                        else:
                            pointer_file.write_text(
                                json.dumps({"data_dir": str(target_path)}, ensure_ascii=False, indent=2),
                                encoding="utf-8",
                            )
                        _sync_app_cfg(new_ctx)
                        switched_ok = True
                        st = new_ctx.db.get_all_settings()
                        new_dir_str = str(new_ctx.data_dir)
                    finally:
                        if not switched_ok:
                            c.unretire_pushes()
                            if c.build_api_client().is_configured():
                                trigger_async_push_drain(c)

                    if new_ctx.build_api_client().is_configured():
                        trigger_async_push_drain(new_ctx)
        except Exception as exc:
            return jsonify({"ok": False, "error": translate_error_to_plain_chinese(exc, "设置账本存储文件夹")}), 400

        action_desc = "已把现有账本完整复制过去并切换生效" if migrated_data else "已切换并打开该位置的账本"
        return jsonify(
            {
                "ok": True,
                "data_dir": new_dir_str,
                "migrated_data": migrated_data,
                "company_name": st.get("company_name", ""),
                "initialized": st.get("initialized") == "1",
                "message": f"✅ 账本存放文件夹设置成功（{action_desc}）：\n{new_dir_str}\n以后每次打开软件都会自动保存在这里！",
            }
        )

    @app.post("/api/init_upload")
    def upload_init_excel():
        _require_local_admin(require_csrf=True)
        with switch_gate.read_lock():
            c = _cur()
            if "excel_file" not in request.files:
                return jsonify({"ok": False, "error": "请先点击选择填好的《00_新手一次性初始化总表.xlsx》文件"}), 400
            excel_file = request.files["excel_file"]
            fname = (excel_file.filename or "").strip()
            if fname.lower().endswith(".xls"):
                return (
                    jsonify(
                        {
                            "ok": False,
                            "error": "你选择的是老版本 .xls 表格！请用 Excel 或 WPS 打开它，点击左上角【另存为 → Excel 工作簿 (*.xlsx)】保存后再上传。",
                        }
                    ),
                    400,
                )
            if not fname or not fname.lower().endswith(".xlsx"):
                return jsonify({"ok": False, "error": "请上传 .xlsx 格式的《00_新手一次性初始化总表.xlsx》文件"}), 400

            excel_bytes = excel_file.read()
            if len(excel_bytes) < 100:
                return jsonify({"ok": False, "error": "上传的表格文件为空或已损坏，请重新保存后再上传"}), 400
            xls_hint = detect_xls_binary_hint(excel_bytes)
            if xls_hint:
                return jsonify({"ok": False, "error": xls_hint}), 400

            seal_file = request.files.get("seal_file")
            pending_seal_bytes: bytes | None = None
            pending_seal_ext = ".png"
            if seal_file and seal_file.filename:
                sb = seal_file.read()
                if sb.startswith(b"\x89PNG\r\n\x1a\n"):
                    pending_seal_bytes = sb
                    pending_seal_ext = ".png"
                elif sb.startswith(b"\xff\xd8\xff"):
                    pending_seal_bytes = sb
                    pending_seal_ext = ".jpg"
                else:
                    return jsonify({"ok": False, "error": "公章图片仅支持标准的 PNG 或 JPG 格式（建议透明底 PNG）"}), 400

            fd, tmp_xlsx_str = tempfile.mkstemp(prefix=".candidate_init_", suffix=".xlsx", dir=str(c.sys_dir))
            os.close(fd)
            tmp_xlsx = Path(tmp_xlsx_str)
            file_sync_pending = False
            cleanup_only_pending = False
            file_sync_err_msg = ""
            try:
                tmp_xlsx.write_bytes(excel_bytes)
                summary, test_report = import_via_candidate_and_selftest(
                    target_db=c.db,
                    candidate_excel=tmp_xlsx,
                    master_tpl_path=c.tpl_path,
                    seal_dir=c.seal_dir,
                    pending_seal_bytes=pending_seal_bytes,
                    pending_seal_ext=pending_seal_ext,
                )
                sync_ok, sync_warn = sync_human_folders_safe(c.db, c.data_dir)
            except ImportCommittedFileSyncWarning as warn_exc:
                file_sync_pending = not warn_exc.files_all_synced
                cleanup_only_pending = warn_exc.files_all_synced
                file_sync_err_msg = str(warn_exc)
                summary = warn_exc.summary
                test_report = warn_exc.test_report
                sync_ok, sync_warn = sync_human_folders_safe(c.db, c.data_dir)
            except Exception as exc:
                cur_assets = c.db.get_committed_assets()
                cur_ver = int(cur_assets["bundle_version"]) if cur_assets else 0
                cur_comp = c.db.get_setting("company_name", "")
                plain_exc = translate_error_to_plain_chinese(exc)
                return (
                    jsonify(
                        {
                            "ok": False,
                            "committed": False,
                            "active_bundle_version": cur_ver,
                            "error": f"导入未提交（正式账本未改动，当前生效版本仍为第 v{cur_ver} 版【{cur_comp}】）：{plain_exc}",
                        }
                    ),
                    400,
                )
            finally:
                try:
                    tmp_xlsx.unlink(missing_ok=True)
                except OSError:
                    pass

        warn_lines = list(summary["warnings"])
        if (file_sync_pending or cleanup_only_pending) and file_sync_err_msg:
            warn_lines.insert(
                0,
                f"账库已提交生效（请勿重复导入）：{file_sync_err_msg}（关闭占用文件后发【刷新文件夹】或重启即可自动处理）",
            )
        if not sync_ok and sync_warn:
            warn_lines.append(sync_warn)
        warn_block = ("\n⚠️ 提醒：\n" + "\n".join(f"• {w}" for w in warn_lines) + "\n") if warn_lines else ""

        b_ver = int(summary.get("bundle_version") or 1)
        if file_sync_pending:
            head_banner = f"⚠️ 【正式账库已提交启用第 v{b_ver} 版，本地总表/备份文件待恢复】"
        elif cleanup_only_pending:
            head_banner = f"⚠️ 【正式账库与本地总表均已启用第 v{b_ver} 版，仅恢复日志待清理】"
        else:
            head_banner = f"🎉 【候选核验通过 · 已无损合并启用（第 v{b_ver} 版）！】"
        welcome_msg = (
            f"{head_banner}\n"
            f"• 已生效版本：第 v{b_ver} 版（公司名称：{summary['company_name']}）\n"
            f"• 电子公章：{'已启用自动盖章' if summary['has_seal'] else '未上传（已自动启用免公章签字版合同）'}\n"
            f"• 本表物料：原料 {summary['raw_materials_count']} 种、成品 {summary['products_count']} 种"
            f"（新增 {summary['new_item_count']} 种，更新属性 {summary['updated_item_count']} 种） | "
            f"成本公式 {summary['formulas_count']} 条\n"
            f"{warn_block}\n"
            f"{test_report['report_text']}"
        )
        return jsonify(
            {
                "ok": True,
                "committed": True,
                "file_sync_pending": file_sync_pending,
                "cleanup_pending": cleanup_only_pending,
                "bundle_version": b_ver,
                "all_checks_passed": test_report["all_ok"],
                "company_name": summary["company_name"],
                "summary": summary,
                "self_test": test_report,
                "reply_text": welcome_msg,
            }
        )

    @app.post("/api/chat")
    def chat_api():
        _require_local_admin(require_csrf=True)
        with switch_gate.read_lock():
            c = _cur()
            payload = request.get_json(silent=True) or {}
            text = str(payload.get("text", "")).strip()
            raw_uid = payload.get("user_id")
            if raw_uid is None:
                user_id = "admin"
                is_admin_call = True
            else:
                user_id = str(raw_uid).strip() or "staff"
                is_admin_call = False
            try:
                rep = c.engine.handle_message(text, user_id=user_id, is_local_admin=is_admin_call, channel="local")
            except Exception as exc:
                return jsonify(
                    {
                        "ok": True,
                        "reply_text": f"❌ 操作遇到问题：{translate_error_to_plain_chinese(exc)}",
                        "mode_after": "idle",
                        "files": [],
                    }
                )
            file_links = []
            for fp in rep.files:
                try:
                    rel = fp.resolve().relative_to(c.data_dir)
                    if rel.parts and rel.parts[0] in ALLOWED_PUBLIC_SUBDIRS:
                        file_links.append({"name": fp.name, "url": f"/api/files/{rel.as_posix()}"})
                except ValueError:
                    pass
            return jsonify(
                {
                    "ok": True,
                    "reply_text": rep.text,
                    "mode_after": rep.mode_after,
                    "ledger_reimported": rep.ledger_reimported,
                    "files": file_links,
                }
            )

    @app.get("/api/files/<path:rel_path>")
    def serve_archive_file(rel_path: str):
        _require_local_admin(require_csrf=False)
        with switch_gate.read_lock():
            c = _cur()
            target = (c.data_dir / rel_path).resolve()
            allowed = any(target.is_relative_to((c.data_dir / sub).resolve()) for sub in ALLOWED_PUBLIC_SUBDIRS)
            if not allowed or not target.is_file() or target.suffix.lower() not in {".xlsx", ".pdf"}:
                abort(403, description="仅允许访问公开归档目录中的 Excel 或 PDF 单据文件。")
            return send_file(target)

    @app.get("/archive_view")
    def view_human_html():
        _require_local_admin(require_csrf=False)
        with switch_gate.read_lock():
            c = _cur()
            html_index = c.data_dir / "00_双击查看总目录.html"
            if not html_index.exists():
                sync_human_folders_safe(c.db, c.data_dir)
            return send_file(html_index)

    @app.post("/api/wecom_config")
    def save_wecom_config():
        _require_local_admin(require_csrf=True)
        with switch_gate.read_lock():
            c = _cur()
            data = request.get_json(silent=True) or {}
            corp_id = str(data.get("corp_id", "")).strip()
            token = str(data.get("token", "")).strip()
            aes_key = str(data.get("encoding_aes_key", "")).strip()
            corp_secret = str(data.get("corp_secret", "")).strip()
            agent_id = str(data.get("agent_id", "")).strip()
            report_touser = str(data.get("report_touser", "")).strip()
            report_schedule = str(data.get("report_schedule", "")).strip()

            if corp_id or token or aes_key:
                try:
                    WeComCrypto(token=token, encoding_aes_key=aes_key, corp_id=corp_id)
                except WeComCryptoError as exc:
                    return jsonify({"ok": False, "error": f"企业微信密钥格式没填对：{exc}（EncodingAESKey 应为 43 位字符）"}), 400

            if report_schedule:
                try:
                    norm_sched = normalize_broadcast_schedule(report_schedule)
                    c.db.set_settings({"report_schedule": norm_sched})
                except ValueError as exc:
                    return jsonify({"ok": False, "error": str(exc)}), 400

            cfg_obj = {
                "corp_id": corp_id,
                "token": token,
                "encoding_aes_key": aes_key,
                "corp_secret": corp_secret,
                "agent_id": agent_id,
                "report_touser": report_touser,
            }
            c.wecom_cfg_path.parent.mkdir(parents=True, exist_ok=True)
            c.wecom_cfg_path.write_text(json.dumps(cfg_obj, ensure_ascii=False, indent=2), encoding="utf-8")
            try:
                os.chmod(c.wecom_cfg_path, 0o600)
            except OSError:
                pass
            if c.build_api_client().is_configured():
                trigger_async_push_drain(c)
        return jsonify(
            {
                "ok": True,
                "message": f"✅ 设置已保存！若需手机企微发指令，请仅将独立纯回调端口 127.0.0.1:{callback_port}/wecom/callback 映射至公网（切勿转发 8790 端口）。",
            }
        )

    @app.post("/api/shutdown")
    def shutdown_server():
        _require_local_admin(require_csrf=True)
        Timer(0.2, lambda: os._exit(0)).start()
        return jsonify({"ok": True, "message": "后台服务正在安全关闭"})

    return app


INDEX_HTML = """<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>零AI · 通用企微指令进销存工作台</title>
<link rel="icon" href="data:,">
<style>
  :root {
    --bg: #f6f7f9;
    --surface: #ffffff;
    --surface-subtle: #f9fafb;
    --border: rgba(15, 23, 42, 0.08);
    --border-strong: rgba(15, 23, 42, 0.14);
    --text: #0f172a;
    --text-secondary: #475569;
    --text-muted: #94a3b8;
    --accent: #2563eb;
    --accent-hover: #1d4ed8;
    --accent-soft: rgba(37, 99, 235, 0.08);
    --success: #059669;
    --success-soft: rgba(5, 150, 105, 0.10);
    --danger: #dc2626;
    --danger-soft: rgba(220, 38, 38, 0.08);
    --shadow-sm: 0 1px 2px rgba(15, 23, 42, 0.04);
    --shadow-md: 0 12px 32px rgba(15, 23, 42, 0.06), 0 2px 6px rgba(15, 23, 42, 0.03);
  }
  * { box-sizing: border-box; }
  body {
    font-family: -apple-system, BlinkMacSystemFont, "SF Pro Text", "PingFang SC", "Helvetica Neue", "Microsoft YaHei", sans-serif;
    margin: 0;
    background: var(--bg);
    color: var(--text);
    height: 100vh;
    display: flex;
    flex-direction: column;
    -webkit-font-smoothing: antialiased;
  }
  header {
    background: rgba(255, 255, 255, 0.92);
    backdrop-filter: blur(14px);
    -webkit-backdrop-filter: blur(14px);
    border-bottom: 1px solid var(--border);
    padding: 12px 24px;
    display: flex;
    justify-content: space-between;
    align-items: center;
    flex-wrap: wrap;
    gap: 12px;
    z-index: 20;
  }
  .brand {
    display: flex;
    align-items: center;
    gap: 12px;
  }
  .brand-mark {
    width: 34px;
    height: 34px;
    border-radius: 10px;
    background: linear-gradient(145deg, #0f172a 0%, #1e3a8a 100%);
    display: flex;
    align-items: center;
    justify-content: center;
    box-shadow: 0 4px 12px rgba(15, 23, 42, 0.16);
    flex-shrink: 0;
  }
  header h1 {
    margin: 0;
    font-size: 15.5px;
    font-weight: 700;
    color: var(--text);
    letter-spacing: -0.01em;
    display: flex;
    align-items: center;
    gap: 8px;
  }
  .comp-pill {
    font-size: 12.5px;
    font-weight: 600;
    color: var(--text-secondary);
    background: var(--bg);
    border: 1px solid var(--border);
    padding: 3px 10px;
    border-radius: 999px;
  }
  .local-tag {
    display: inline-flex;
    align-items: center;
    gap: 5px;
    font-size: 11.5px;
    font-weight: 600;
    color: var(--success);
    background: var(--success-soft);
    padding: 3px 9px;
    border-radius: 999px;
  }
  .local-dot {
    width: 6px;
    height: 6px;
    border-radius: 50%;
    background: var(--success);
  }
  .top-actions {
    display: flex;
    align-items: center;
    gap: 8px;
    flex-wrap: wrap;
  }
  .top-btn {
    display: inline-flex;
    align-items: center;
    gap: 6px;
    background: var(--surface);
    color: var(--text-secondary);
    border: 1px solid var(--border-strong);
    padding: 7px 12px;
    border-radius: 9px;
    cursor: pointer;
    font-size: 12.5px;
    font-weight: 600;
    text-decoration: none;
    transition: all 0.15s ease;
    box-shadow: var(--shadow-sm);
  }
  .top-btn:hover {
    background: var(--surface-subtle);
    color: var(--text);
    border-color: rgba(15, 23, 42, 0.24);
  }
  .top-btn.warn {
    color: var(--danger);
    border-color: rgba(220, 38, 38, 0.22);
    background: rgba(254, 242, 242, 0.65);
  }
  .top-btn.warn:hover {
    background: #fee2e2;
    border-color: rgba(220, 38, 38, 0.36);
  }
  .ic {
    width: 14px;
    height: 14px;
    stroke: currentColor;
    fill: none;
    stroke-width: 1.9;
    stroke-linecap: round;
    stroke-linejoin: round;
    flex-shrink: 0;
  }
  .wrap {
    flex: 1;
    display: flex;
    flex-direction: column;
    max-width: 1120px;
    width: 100%;
    margin: 0 auto;
    padding: 16px 20px 18px;
    gap: 14px;
    overflow: hidden;
  }
  .drawer {
    background: var(--surface);
    border-radius: 16px;
    padding: 18px 20px;
    box-shadow: var(--shadow-md);
    border: 1px solid var(--border);
    overflow-y: auto;
    max-height: 52vh;
  }
  .drawer-head {
    display: flex;
    justify-content: space-between;
    align-items: center;
    margin-bottom: 14px;
  }
  .drawer-title {
    color: var(--text);
    font-size: 14.5px;
    font-weight: 700;
    letter-spacing: -0.01em;
  }
  .drawer-grid {
    display: grid;
    grid-template-columns: repeat(auto-fit, minmax(300px, 1fr));
    gap: 14px;
  }
  .box {
    background: var(--surface-subtle);
    border: 1px solid var(--border);
    border-radius: 12px;
    padding: 15px;
  }
  .box-step {
    font-size: 11px;
    font-weight: 700;
    letter-spacing: 0.06em;
    color: var(--accent);
    text-transform: uppercase;
    margin-bottom: 4px;
  }
  .box h3 {
    margin: 0 0 8px 0;
    font-size: 14px;
    font-weight: 700;
    color: var(--text);
  }
  .btn {
    display: inline-flex;
    align-items: center;
    justify-content: center;
    gap: 6px;
    background: #0f172a;
    color: #fff;
    border: 1px solid #0f172a;
    padding: 8px 14px;
    border-radius: 9px;
    cursor: pointer;
    font-size: 12.5px;
    font-weight: 600;
    text-decoration: none;
    margin: 3px 4px 3px 0;
    transition: all 0.15s ease;
  }
  .btn:hover { background: #1e293b; }
  .btn.secondary {
    background: var(--surface);
    color: var(--text-secondary);
    border: 1px solid var(--border-strong);
  }
  .btn.secondary:hover { background: var(--bg); color: var(--text); }
  .btn.success {
    background: var(--accent);
    border-color: var(--accent);
    color: #fff;
  }
  .btn.success:hover { background: var(--accent-hover); }
  .hint { font-size: 12px; color: var(--text-secondary); line-height: 1.55; }
  input[type="file"], .cfg-in {
    font-size: 12.5px;
    margin: 4px 0;
    width: 100%;
    padding: 8px 10px;
    border: 1px solid var(--border-strong);
    border-radius: 8px;
    background: var(--surface);
    color: var(--text);
    outline: none;
  }
  .cfg-in:focus { border-color: var(--accent); box-shadow: 0 0 0 3px var(--accent-soft); }
  .chat-panel {
    flex: 1;
    background: var(--surface);
    border-radius: 16px;
    box-shadow: var(--shadow-md);
    display: flex;
    flex-direction: column;
    overflow: hidden;
    border: 1px solid var(--border);
  }
  .chat-top {
    background: var(--surface);
    padding: 12px 20px;
    border-bottom: 1px solid var(--border);
    display: flex;
    justify-content: space-between;
    align-items: center;
    font-size: 13px;
    color: var(--text-secondary);
  }
  .chat-top-left {
    display: flex;
    align-items: center;
    gap: 8px;
  }
  .chat-top-left b { color: var(--text); font-weight: 700; }
  #modeBadge {
    display: inline-flex;
    align-items: center;
    gap: 6px;
    font-size: 12px;
    font-weight: 600;
    color: var(--success);
    background: var(--success-soft);
    padding: 4px 11px;
    border-radius: 999px;
  }
  .chat-box {
    flex: 1;
    padding: 20px 22px;
    overflow-y: auto;
    display: flex;
    flex-direction: column;
    gap: 14px;
    background: linear-gradient(180deg, #fafbfc 0%, #f6f7f9 100%);
  }
  .msg {
    max-width: 82%;
    padding: 13px 16px;
    border-radius: 14px;
    line-height: 1.62;
    font-size: 13.5px;
    white-space: pre-wrap;
    word-break: break-word;
    font-variant-numeric: tabular-nums;
  }
  .msg.bot {
    align-self: flex-start;
    background: var(--surface);
    color: var(--text);
    border: 1px solid var(--border);
    box-shadow: 0 2px 8px rgba(15, 23, 42, 0.04);
    border-top-left-radius: 4px;
  }
  .msg.user {
    align-self: flex-end;
    background: linear-gradient(135deg, #2563eb 0%, #1d4ed8 100%);
    color: #ffffff;
    box-shadow: 0 6px 16px rgba(37, 99, 235, 0.22);
    border-top-right-radius: 4px;
    font-weight: 500;
  }
  .msg code {
    font-family: "SF Mono", Menlo, Monaco, Consolas, monospace;
    font-size: 12px;
    background: rgba(15, 23, 42, 0.06);
    padding: 2px 6px;
    border-radius: 5px;
    color: #1d4ed8;
  }
  .pdf-link {
    display: inline-flex;
    align-items: center;
    gap: 8px;
    margin-top: 10px;
    padding: 8px 13px;
    border-radius: 10px;
    background: #fef2f2;
    border: 1px solid #fecaca;
    color: #be123c;
    font-size: 12.5px;
    font-weight: 600;
    text-decoration: none;
  }
  .pdf-link:hover { background: #fee2e2; }
  .chat-quick {
    background: var(--surface);
    padding: 10px 16px;
    border-top: 1px solid var(--border);
    display: flex;
    flex-wrap: wrap;
    gap: 7px;
    align-items: center;
  }
  .chip {
    display: inline-flex;
    align-items: center;
    gap: 5px;
    background: var(--surface-subtle);
    color: var(--text-secondary);
    border: 1px solid var(--border);
    border-radius: 8px;
    padding: 5px 11px;
    font-size: 12px;
    font-weight: 600;
    cursor: pointer;
    transition: all 0.14s ease;
    user-select: none;
  }
  .chip:hover {
    background: #f1f5f9;
    color: var(--text);
    border-color: var(--border-strong);
  }
  .chip.fill {
    background: rgba(37, 99, 235, 0.05);
    border-color: rgba(37, 99, 235, 0.18);
    color: #1d4ed8;
  }
  .chip.fill:hover {
    background: rgba(37, 99, 235, 0.11);
    border-color: rgba(37, 99, 235, 0.34);
  }
  .chip.stop {
    background: rgba(220, 38, 38, 0.05);
    border-color: rgba(220, 38, 38, 0.22);
    color: #dc2626;
  }
  .chip.ok {
    background: rgba(5, 150, 105, 0.07);
    border-color: rgba(5, 150, 105, 0.25);
    color: #059669;
  }
  .chat-input-wrap {
    padding: 12px 16px 14px;
    background: var(--surface);
    border-top: 1px solid var(--border);
  }
  .chat-input {
    display: flex;
    align-items: center;
    padding: 5px 6px 5px 14px;
    background: var(--surface-subtle);
    border: 1.5px solid var(--border-strong);
    border-radius: 12px;
    gap: 8px;
    transition: all 0.15s ease;
  }
  .chat-input:focus-within {
    background: var(--surface);
    border-color: var(--accent);
    box-shadow: 0 0 0 3px var(--accent-soft);
  }
  .chat-input input {
    flex: 1;
    padding: 7px 4px;
    font-size: 13.5px;
    border: none;
    background: transparent;
    color: var(--text);
    outline: none;
  }
  .chat-input input::placeholder { color: var(--text-muted); }
  .send-btn {
    display: inline-flex;
    align-items: center;
    gap: 5px;
    background: #0f172a;
    color: #fff;
    border: none;
    padding: 8px 16px;
    border-radius: 9px;
    font-size: 13px;
    font-weight: 600;
    cursor: pointer;
    transition: background 0.15s ease;
  }
  .send-btn:hover { background: var(--accent); }
</style>
</head>
<body>
<header>
  <div class="brand">
    <div class="brand-mark">
      <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="#ffffff" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">
        <path d="M21 8a2 2 0 0 0-1-1.73l-7-4a2 2 0 0 0-2 0l-7 4A2 2 0 0 0 3 8v8a2 2 0 0 0 1 1.73l7 4a2 2 0 0 0 2 0l7-4A2 2 0 0 0 21 16Z"/>
        <path d="m3.3 7 8.7 5 8.7-5"/><path d="M12 22V12"/>
      </svg>
    </div>
    <h1>
      <span>零AI 进销存工作台</span>
      <span class="comp-pill" id="compTitle">{{ company_name }}</span>
      <span class="local-tag"><span class="local-dot"></span>本地引擎 · 0 API</span>
    </h1>
  </div>
  <div class="top-actions">
    <button class="top-btn" onclick="openLocalFolder()" title="直接打开电脑里存放 5 大分类 Excel 和合同 PDF 的文件夹">
      <svg class="ic" viewBox="0 0 24 24"><path d="M20 20a2 2 0 0 0 2-2V8a2 2 0 0 0-2-2h-7.9a2 2 0 0 1-1.69-.9L9.6 3.9A2 2 0 0 0 7.93 3H4a2 2 0 0 0-2 2v13a2 2 0 0 0 2 2Z"/></svg>
      <span>打开账本文件夹</span>
    </button>
    <a class="top-btn" href="/archive_view" target="_blank">
      <svg class="ic" viewBox="0 0 24 24"><rect width="18" height="18" x="3" y="3" rx="2"/><path d="M3 9h18"/><path d="M9 21V9"/></svg>
      <span>网页总目录</span>
    </a>
    <button class="top-btn" onclick="toggleDrawer()" id="drawerBtn" data-initialized="{{ 1 if initialized else 0 }}">
      <svg class="ic" viewBox="0 0 24 24"><circle cx="12" cy="12" r="3"/><path d="M19.4 15a1.65 1.65 0 0 0 .33 1.82l.06.06a2 2 0 1 1-2.83 2.83l-.06-.06a1.65 1.65 0 0 0-1.82-.33 1.65 1.65 0 0 0-1 1.51V21a2 2 0 1 1-4 0v-.09A1.65 1.65 0 0 0 9 19.4a1.65 1.65 0 0 0-1.82.33l-.06.06a2 2 0 1 1-2.83-2.83l.06-.06a1.65 1.65 0 0 0 .33-1.82 1.65 1.65 0 0 0-1.51-1H3a2 2 0 1 1 0-4h.09A1.65 1.65 0 0 0 4.6 9a1.65 1.65 0 0 0-.33-1.82l-.06-.06a2 2 0 1 1 2.83-2.83l.06.06a1.65 1.65 0 0 0 1.82.33H9a1.65 1.65 0 0 0 1-1.51V3a2 2 0 1 1 4 0v.09a1.65 1.65 0 0 0 1 1.51 1.65 1.65 0 0 0 1.82-.33l.06-.06a2 2 0 1 1 2.83 2.83l-.06.06a1.65 1.65 0 0 0-.33 1.82V9c.26.6.85 1 1.51 1H21a2 2 0 1 1 0 4h-.09a1.65 1.65 0 0 0-1.51 1Z"/></svg>
      <span>{% if initialized %}设置与重导总表{% else %}收起新手开账向导{% endif %}</span>
    </button>
    <button class="top-btn warn" onclick="stopServer()">
      <svg class="ic" viewBox="0 0 24 24"><path d="M18.36 6.64a9 9 0 1 1-12.73 0"/><line x1="12" x2="12" y1="2" y2="12"/></svg>
      <span>关闭后台</span>
    </button>
  </div>
</header>

<div class="wrap">
  <div class="drawer" id="settingsDrawer" style="display: {% if initialized %}none{% else %}block{% endif %};">
    <div class="drawer-head">
      <div class="drawer-title">{% if initialized %}账本存储位置、重新导入总表与企业微信设置{% else %}新手开账向导 · 两步完成初始化（开账后自动收起）{% endif %}</div>
      <button class="btn secondary" style="padding:5px 11px;margin:0;" onclick="toggleDrawer()">收起面板</button>
    </div>
    <div class="drawer-grid">
      <div class="box">
        <div class="box-step">Step 01 · Optional</div>
        <h3>选择账本数据存放文件夹</h3>
        <div class="hint">当前账本与 5 大 Excel / PDF 文件夹存放位置：</div>
        <div style="display:flex;gap:6px;margin-top:6px;">
          <input class="cfg-in" type="text" id="storageDirInput" value="{{ data_dir }}" placeholder="例如：D:\\公司账本数据 或 移动硬盘文件夹">
          <button type="button" class="btn secondary" style="white-space:nowrap;margin:4px 0;" onclick="browseFolder()">浏览…</button>
        </div>
        <label style="font-size:12px;color:#475569;display:flex;align-items:center;gap:6px;margin:6px 0 8px;">
          <input type="checkbox" id="copyCurrentChk" checked> 若目标是新空文件夹，携当前账本一并迁移
        </label>
        <button type="button" class="btn" onclick="saveStorageDir()">保存存储位置</button>
      </div>

      <div class="box">
        <div class="box-step">Step 02 · Required</div>
        <h3>{{ "重新导入本厂总表" if initialized else "填写唯一一张 Excel 总表开账" }}</h3>
        <div class="hint">内置 21 种跨行业单位下拉与产品简码；<b>没有单价、没有公章直接填“没有”或留空</b>。</div>
        <div style="margin:8px 0;">
          <a class="btn secondary" href="/api/template?mode=demo">下载带例子总表</a>
          {% if initialized %}<a class="btn secondary" href="/api/template?mode=current">下载本厂总表</a>{% endif %}
          <a class="btn secondary" href="/api/template?mode=blank">下载空白总表</a>
        </div>
        <form id="uploadForm" onsubmit="uploadInit(event)">
          <div class="hint"><b>选择填好的总表 (.xlsx)：</b></div>
          <input type="file" id="excelFile" accept=".xlsx,.xls" required>
          <div class="hint"><b>电子公章图（选填，重导沿用；停用请在总表 B8 填“停用公章”）：</b></div>
          <input type="file" id="sealFile" accept=".png,.jpg,.jpeg">
          <button type="submit" class="btn success" style="width:100%;margin-top:8px;">上传总表并自动体检开账</button>
        </form>
      </div>

      <div class="box">
        <div class="box-step">Step 03 · Mobile Sync</div>
        <h3>手机企业微信与定期库存播报</h3>
        <div class="hint">不配置也可单机完整使用。当前定期播报：<b>{{ report_schedule }}</b>（聊天发 <code>播报设置 每周</code> 可改）。</div>
        <details style="margin-top:8px;">
          <summary style="cursor:pointer;font-size:12.5px;color:#2563eb;font-weight:600;">展开填写企业微信自建应用密钥（仅转发 {{ callback_port }} 端口）</summary>
          <form id="wecomForm" onsubmit="saveWecomConfig(event)" style="margin-top:8px;">
            <input class="cfg-in" type="text" id="wxCorpId" placeholder="企业 ID (CorpID)" value="{{ wecom_corp_id }}">
            <input class="cfg-in" type="text" id="wxAgentId" placeholder="应用 AgentId (如 1000002)" value="{{ wecom_agent_id }}">
            <input class="cfg-in" type="password" id="wxSecret" placeholder="应用 Secret（主动推合同PDF与月度播报用）">
            <input class="cfg-in" type="text" id="wxToken" placeholder="接收消息 Token">
            <input class="cfg-in" type="text" id="wxAesKey" placeholder="接收消息 EncodingAESKey (43位)">
            <input class="cfg-in" type="text" id="wxReportUser" placeholder="定期播报接收人企微账号（选填，不填发 @all）" value="{{ wecom_report_touser }}">
            <button type="submit" class="btn" style="width:100%;margin-top:6px;">保存企业微信配置</button>
          </form>
        </details>
      </div>
    </div>
  </div>

  <div class="chat-panel">
    <div class="chat-top">
      <div class="chat-top-left">
        <svg class="ic" viewBox="0 0 24 24" style="color:#2563eb;"><polyline points="4 17 10 11 4 5"/><line x1="12" x2="20" y1="19" y2="19"/></svg>
        <b>中文指令记账终端</b>
        <span style="color:#94a3b8;">· 支持产品简码与乱格式微信地址直接粘贴</span>
      </div>
      <span id="modeBadge">状态：初始待命</span>
    </div>
    <div class="chat-box" id="chatBox">
      <div class="msg bot"><b>工作台已就绪</b> · 在下方输入中文短句或点击快捷指令即可记账：
• <b>乱格式快递直接粘</b>：<code>开单 张三 138****0000 江苏省苏州市XX路88号 {{ product_code }} 10</code>
• <b>向导式成本核算</b>：点击「向导设公式」按 1～5 填空，原料变价发 <code>1=28</code> 秒算毛利
• <b>安全容错保障</b>：输错随时发 <code>结束</code> 清空重来；记错发 <code>撤销</code> 原路冲回并给 PDF 盖作废红章{% if startup_saved_draft %}
• <b>草稿自动保护</b>：启动恢复前检测到一份未入账表格，已为你留存在账本目录：<b>《{{ startup_saved_draft }}》</b>{% endif %}</div>{% if auto_digest %}
      <div class="msg bot">{{ auto_digest }}</div>{% endif %}
    </div>
    <div class="chat-quick">
      <span class="chip stop" onclick="sendCmd('结束')">结束重来</span>
      <span class="chip ok" onclick="sendCmd('确认')">确认</span>
      <span class="chip" onclick="sendCmd('编号')">查编号</span>
      <span class="chip" onclick="sendCmd('库存')">库存</span>
      <span class="chip" onclick="sendCmd('低库存')">低库存</span>
      <span class="chip fill" data-command="入库 {{ material_code }} 50" onclick="prefill(this.dataset.command)">+ 入库</span>
      <span class="chip fill" data-command="出库 {{ material_code }} 20 车间领料" onclick="prefill(this.dataset.command)">- 出库</span>
      <span class="chip fill" data-command="开单 客户或粘贴微信收件地址 {{ product_code }} 10" onclick="prefill(this.dataset.command)">开单</span>
      <span class="chip fill" data-command="寄样 客户或粘贴收件地址 {{ product_code }} 1 顺丰单号" onclick="prefill(this.dataset.command)">寄样</span>
      <span class="chip fill" onclick="prefill('发货 单001 顺丰SF123456')">发货</span>
      <span class="chip fill" onclick="prefill('收款 单001 ')">收款</span>
      <span class="chip" onclick="sendCmd('新建公式')">向导设公式</span>
      <span class="chip" onclick="sendCmd('算成本')">算成本</span>
      <span class="chip" onclick="sendCmd('立即播报')">立即播报</span>
      <span class="chip" onclick="sendCmd('撤销')">撤销</span>
      <span class="chip" onclick="sendCmd('故障检查')">故障检查</span>
      <span class="chip" onclick="sendCmd('指令')">全部指令</span>
    </div>
    <div class="chat-input-wrap">
      <form class="chat-input" id="chatForm">
        <input type="text" id="cmdInput" placeholder="输入中文指令或编号（如 {{ product_code }} / 入库 {{ material_code }} 50 / 开单 / 算成本 / 结束）" autocomplete="off">
        <button type="submit" class="send-btn">
          <span>发送</span>
          <svg class="ic" viewBox="0 0 24 24"><path d="m22 2-7 20-4-9-9-4Z"/><path d="M22 2 11 13"/></svg>
        </button>
      </form>
    </div>
  </div>
</div>

<script>
const ADMIN_TOKEN = {{ admin_token | tojson }};
const chatBox = document.getElementById('chatBox');
const cmdInput = document.getElementById('cmdInput');
const modeBadge = document.getElementById('modeBadge');
const drawer = document.getElementById('settingsDrawer');

function toggleDrawer() {
  const hidden = drawer.style.display === 'none';
  drawer.style.display = hidden ? 'block' : 'none';
  const btn = document.getElementById('drawerBtn');
  const lbl = btn.querySelector('span');
  const txt = hidden ? '收起面板'
    : (btn.dataset.initialized === '1' ? '设置与重导总表' : '打开新手开账向导');
  if (lbl) lbl.textContent = txt; else btn.textContent = txt;
}

function prefill(tpl) {
  cmdInput.value = tpl;
  cmdInput.focus();
}

function addMsg(text, who, files) {
  const div = document.createElement('div');
  div.className = 'msg ' + who;
  div.textContent = text;
  if (files && files.length) {
    files.forEach(f => {
      const a = document.createElement('a');
      a.href = f.url;
      a.target = '_blank';
      a.className = 'pdf-link';
      a.textContent = '查看生成的单据 PDF · ' + f.name;
      div.appendChild(document.createElement('br'));
      div.appendChild(a);
    });
  }
  chatBox.appendChild(div);
  chatBox.scrollTop = chatBox.scrollHeight;
}

function updateBadge(mode) {
  const map = {
    'idle': ['状态：初始待命', '#059669', 'rgba(5,150,105,0.10)'],
    'confirm_draft': ['请核对并回复「确认」或「结束」', '#d97706', 'rgba(217,119,6,0.12)'],
    'cost_edit': ['算成本改数中（发 1=数字 / 保存 / 结束）', '#7c3aed', 'rgba(124,58,237,0.11)'],
    'formula_wizard': ['价格公式向导中（填空或发结束退出）', '#2563eb', 'rgba(37,99,235,0.10)'],
    'prompt_fill': ['等待补充信息（发结束可跳出）', '#0284c7', 'rgba(2,132,199,0.10)']
  };
  const info = map[mode] || ['状态：' + mode, '#475569', '#f1f5f9'];
  modeBadge.textContent = info[0];
  modeBadge.style.color = info[1];
  modeBadge.style.background = info[2];
}

async function sendCmd(text) {
  if (!text || !text.trim()) return;
  addMsg(text, 'user');
  cmdInput.value = '';
  try {
    const res = await fetch('/api/chat', {
      method: 'POST',
      headers: {'Content-Type': 'application/json', 'X-Admin-Token': ADMIN_TOKEN},
      body: JSON.stringify({text: text.trim()})
    });
    const data = await res.json();
    if (data.ledger_reimported) {
      await refreshWorkbench(data.reply_text);
    } else {
      addMsg(data.reply_text || data.error || '操作异常', 'bot', data.files);
    }
    if (data.mode_after) updateBadge(data.mode_after);
  } catch (err) {
    addMsg('❌ 后台服务连接不上（可能已关闭），请重新双击启动文件打开软件。', 'bot');
  }
}

document.getElementById('chatForm').addEventListener('submit', e => {
  e.preventDefault();
  sendCmd(cmdInput.value);
});

async function openLocalFolder() {
  const res = await fetch('/api/open_local_folder', {method: 'POST', headers: {'X-Admin-Token': ADMIN_TOKEN}});
  const data = await res.json();
  if (!data.ok) {
    addMsg('当前账本文件夹路径：' + document.getElementById('storageDirInput').value + '\\n' + (data.error || ''), 'bot');
  }
}

async function browseFolder() {
  const res = await fetch('/api/pick_folder_dialog', {method: 'POST', headers: {'X-Admin-Token': ADMIN_TOKEN}});
  const data = await res.json();
  if (data.ok && data.path) {
    document.getElementById('storageDirInput').value = data.path;
  } else if (data.hint) {
    alert(data.hint);
  }
}

async function refreshWorkbench(message, switched = false) {
  let fresh;
  try {
    const response = await fetch('/', {cache: 'no-store'});
    if (!response.ok) throw new Error();
    fresh = new DOMParser().parseFromString(await response.text(), 'text/html');
    if (!fresh.getElementById('settingsDrawer')) throw new Error();
  } catch {
    addMsg(message + '\\n页面状态更新失败，请刷新页面查看。', 'bot');
    return;
  }
  for (const id of ['compTitle', 'drawerBtn']) {
    document.getElementById(id).replaceWith(fresh.getElementById(id));
  }
  const newDrawer = fresh.getElementById('settingsDrawer');
  drawer.replaceChildren(...newDrawer.childNodes);
  drawer.style.display = newDrawer.style.display;
  document.querySelector('.chat-quick').replaceWith(fresh.querySelector('.chat-quick'));
  cmdInput.placeholder = fresh.getElementById('cmdInput').placeholder;
  const messages = [...fresh.getElementById('chatBox').children];
  if (switched) {
    chatBox.replaceChildren(messages.shift());
    cmdInput.value = '';
    updateBadge('idle');
  } else {
    chatBox.firstElementChild.replaceWith(messages.shift());
  }
  addMsg(message, 'bot');
  chatBox.append(...messages);
  chatBox.scrollTop = chatBox.scrollHeight;
}

async function saveStorageDir() {
  const targetDir = document.getElementById('storageDirInput').value.trim();
  const copyCurrent = document.getElementById('copyCurrentChk').checked;
  const res = await fetch('/api/storage_dir', {
    method: 'POST',
    headers: {'Content-Type': 'application/json', 'X-Admin-Token': ADMIN_TOKEN},
    body: JSON.stringify({target_dir: targetDir, copy_current: copyCurrent})
  });
  const data = await res.json();
  if (!data.ok) {
    addMsg('❌ ' + data.error, 'bot');
    return;
  }
  await refreshWorkbench(data.message, true);
}

async function uploadInit(e) {
  e.preventDefault();
  const ef = document.getElementById('excelFile').files[0];
  if (!ef) return;
  const fd = new FormData();
  fd.append('excel_file', ef);
  const sf = document.getElementById('sealFile').files[0];
  if (sf) fd.append('seal_file', sf);

  addMsg('正在隔离沙盒中检查表格并运行 8 项防错账体检，请稍候…', 'bot');
  try {
    const res = await fetch('/api/init_upload', {
      method: 'POST',
      headers: {'X-Admin-Token': ADMIN_TOKEN},
      body: fd
    });
    const data = await res.json();
    if (!data.ok) {
      addMsg('❌ ' + data.error, 'bot');
      return;
    }
    await refreshWorkbench(data.reply_text);
  } catch (err) {
    addMsg('❌ 上传时连接中断，请检查后台窗口是否仍在运行。', 'bot');
  }
}

async function saveWecomConfig(e) {
  e.preventDefault();
  const payload = {
    corp_id: document.getElementById('wxCorpId').value,
    agent_id: document.getElementById('wxAgentId').value,
    corp_secret: document.getElementById('wxSecret').value,
    token: document.getElementById('wxToken').value,
    encoding_aes_key: document.getElementById('wxAesKey').value,
    report_touser: document.getElementById('wxReportUser').value
  };
  const res = await fetch('/api/wecom_config', {
    method: 'POST',
    headers: {'Content-Type': 'application/json', 'X-Admin-Token': ADMIN_TOKEN},
    body: JSON.stringify(payload)
  });
  const data = await res.json();
  addMsg(data.message || ('❌ ' + data.error), 'bot');
}

async function stopServer() {
  if (!confirm('确定要关闭本地进销存后台服务吗？（所有账目和 Excel 表格均已自动保存）')) return;
  try {
    await fetch('/api/shutdown', {method: 'POST', headers: {'X-Admin-Token': ADMIN_TOKEN}});
  } catch (e) {}
  document.body.innerHTML = '<div style="padding:80px 24px;text-align:center;font-family:-apple-system,sans-serif;color:#0f172a;"><h2 style="margin:0 0 8px;">后台服务已安全关闭</h2><p style="color:#64748b;font-size:14px;">所有账目与 Excel / PDF 单据均已保存在你的账本文件夹中，下次双击启动即可继续使用。</p></div>';
}
</script>
</body>
</html>
"""


def run_periodic_wecom_broadcast_once(
    ctx: ERPContext,
    now_dt: dt.datetime | None = None,
) -> dict[str, Any]:
    """
    执行单轮企业微信定期库存预警与经营简报检查与发送：
    - 使用独立的 last_wecom_period_key 游标，先打开网页工作台绝不占用本月企微推送配额；
    - 严格先调用 client.send_text_to_user 并收到 errcode==0 成功后，才调用 mark_periodic_digest_delivered 落盘游标；
    - 发送失败时不推进游标，记录大白话错误原因，下次检查自动重试直至送达！
    """
    client = ctx.build_api_client()
    if not client.is_configured() or ctx.db.get_setting("initialized") != "1":
        return {"sent": False, "status": "not_configured_or_uninitialized"}

    pending = peek_periodic_digest(ctx.db, ctx.sys_dir, now_dt=now_dt, channel="wecom")
    if pending is None:
        return {"sent": False, "status": "already_sent_or_closed"}

    period_key, sched, digest_txt = pending
    wcfg = ctx.load_wecom_cfg()
    touser = str(wcfg.get("report_touser") or "").strip() or "@all"
    try:
        detail = client.send_text_to_user(touser, digest_txt)
        mark_periodic_digest_delivered(ctx.sys_dir, period_key, sched, now_dt=now_dt, channel="wecom")
        return {"sent": True, "status": "sent", "period_key": period_key, "detail": detail}
    except Exception as exc:
        record_periodic_digest_error(ctx.sys_dir, str(exc), now_dt=now_dt, channel="wecom")
        return {"sent": False, "status": "failed", "period_key": period_key, "error": str(exc)}


def _periodic_wecom_broadcast_loop(ctx_holder: list[ERPContext]) -> None:
    """后台定时检查是否到达定期播报周期；首次发送失败时缩短间隔自动重试，直至企微接口确认接受。"""
    while True:
        sleep_sec = 3600
        try:
            gate = ctx_holder[0].switch_gate
            with gate.read_lock():
                c = ctx_holder[0]
                res = run_periodic_wecom_broadcast_once(c)
                if res.get("status") == "failed":
                    sleep_sec = 60
        except Exception:
            sleep_sec = 60
        time.sleep(sleep_sec)


def start_dual_port_servers(admin_port: int = 8790, callback_port: int = 8791) -> None:
    ctx = build_context()
    ctx_holder = [ctx]
    admin_app = create_app(ctx=ctx, ctx_holder=ctx_holder)
    cb_app = create_callback_app(ctx=ctx, ctx_holder=ctx_holder)

    cb_server = make_server("127.0.0.1", callback_port, cb_app, threaded=True)
    cb_thread = threading.Thread(target=cb_server.serve_forever, daemon=True)
    cb_thread.start()

    digest_thread = threading.Thread(target=_periodic_wecom_broadcast_loop, args=(ctx_holder,), daemon=True)
    digest_thread.start()

    if os.environ.get("ERP_NO_BROWSER") != "1":
        Timer(0.8, lambda: webbrowser.open(f"http://127.0.0.1:{admin_port}")).start()

    print(f"✅ [本机极简工作台 - 严禁穿透公网] http://127.0.0.1:{admin_port}")
    print(f"✅ [企微纯加密回调 - 仅此端口可转发公网] http://127.0.0.1:{callback_port}/wecom/callback")
    admin_app.run(host="127.0.0.1", port=admin_port, debug=False, threaded=True)


if __name__ == "__main__":
    a_port = int(os.environ.get("ERP_PORT", "8790"))
    c_port = int(os.environ.get("ERP_CALLBACK_PORT", str(a_port + 1)))
    start_dual_port_servers(admin_port=a_port, callback_port=c_port)
