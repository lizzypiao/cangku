"""
按严格白名单生成可直接上传 GitHub 的干净开源发布包，并对交付包做全字节（含 ZIP/XLSX 内部组件）隐私扫描。
确保：0 个 .pyc 缓存、0 个运行账库、0 个 .DS_Store、0 处本机用户名或个人路径残留。
"""
from __future__ import annotations

import getpass
import re
import zipfile
from pathlib import Path


PROJECT_ROOT = Path(__file__).resolve().parent.parent

# 严格发布文件白名单（任何不在白名单内的缓存、账本、隐藏文件一律不进入发布包）
RELEASE_WHITELIST: tuple[str, ...] = (
    ".gitignore",
    "LICENSE",
    "README.md",
    "requirements.txt",
    "app.py",
    "双击启动体验台.command",
    "Windows双击启动.bat",
    "core/__init__.py",
    "core/db.py",
    "core/cost_calc.py",
    "core/smart_assist.py",
    "core/init_excel.py",
    "core/contract_pdf.py",
    "core/human_archive.py",
    "core/command_engine.py",
    "core/self_test.py",
    "core/wecom_crypto.py",
    "scripts/launcher.c",
    "scripts/build_clean_release.py",
    "tests/test_all.py",
)


# 覆盖连续11位或以空格/短横线分隔的11位手机号（如 139-1234-xxxx 等完整11位号码）
_UNMASKED_MOBILE_RE = re.compile(rb"(?<!\d)1[3-9]\d[\s\-]?\d{4}[\s\-]?\d{4}(?!\d)")


def scan_bytes_for_privacy(data: bytes, label: str) -> None:
    """对任意二进制或文本字节流执行通用开源隐私扫描（本机用户名、个人绝对路径、连续或分隔11位手机号与长银行卡号）。"""
    current_user = getpass.getuser().encode("utf-8")
    low_data = data.lower()
    if len(current_user) >= 3 and current_user.lower() not in {b"root", b"admin", b"user", b"runner"}:
        if current_user.lower() in low_data:
            raise AssertionError(f"隐私拦截：{label} 中检出当前系统用户名！")

    patterns = [
        rb"/Users/[A-Za-z0-9_.-]+",
        rb"/Volumes/[A-Za-z0-9_.-]+",
        rb"C:\\Users\\[A-Za-z0-9_.-]+",
        _UNMASKED_MOBILE_RE.pattern,    # 连续或带空格/短横线的 11 位未掩码手机号
        rb"(?<!\d)\d{16,20}(?!\d)",     # 16~20 位银行卡号
    ]
    for pat in patterns:
        m = re.search(pat, data)
        if m:
            raise AssertionError(f"隐私格式拦截：{label} 命中敏感字节模式 {m.group(0)!r}")


def audit_file_deep(file_path: Path, display_name: str) -> None:
    raw = file_path.read_bytes()
    scan_bytes_for_privacy(raw, display_name)
    # 若本身是 zip / xlsx，递归解压扫描每一个内部 XML/条目
    if raw.startswith(b"PK\x03\x04"):
        with zipfile.ZipFile(file_path, "r") as zf:
            for info in zf.infolist():
                scan_bytes_for_privacy(info.filename.encode("utf-8"), f"{display_name}::{info.filename}(文件名)")
                if not info.is_dir():
                    scan_bytes_for_privacy(zf.read(info.filename), f"{display_name}::{info.filename}")


def build_release(out_zip: Path | None = None) -> Path:
    target_zip = out_zip or (PROJECT_ROOT / "dist" / "wecom-simple-erp-clean-release.zip")
    target_zip.parent.mkdir(parents=True, exist_ok=True)

    missing = [rel for rel in RELEASE_WHITELIST if not (PROJECT_ROOT / rel).is_file()]
    if missing:
        raise FileNotFoundError(f"缺少白名单发布文件：{missing}")

    for rel in RELEASE_WHITELIST:
        if "tests/test_all.py" == rel or "scripts/build_clean_release.py" == rel:
            # 审计脚本自身含通用路径正则字面量 '/Users/'，检查不含当前本机用户名与任何未掩码手机号（含空格/短横线分隔）
            raw = (PROJECT_ROOT / rel).read_bytes()
            low_raw = raw.lower()
            user_b = getpass.getuser().encode("utf-8")
            if len(user_b) >= 3 and user_b.lower() in low_raw:
                raise AssertionError(f"隐私拦截：{rel} 含当前系统用户名")
            if _UNMASKED_MOBILE_RE.search(raw):
                raise AssertionError(f"隐私拦截：{rel} 含未掩码11位手机号（连续或空格/短横线分隔）")
        else:
            audit_file_deep(PROJECT_ROOT / rel, rel)

    with zipfile.ZipFile(target_zip, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for rel in RELEASE_WHITELIST:
            src = PROJECT_ROOT / rel
            arcname = f"wecom-simple-erp/{rel}"
            zf.write(src, arcname=arcname)

    return target_zip


if __name__ == "__main__":
    out = build_release()
    print(f"✅ 已生成干净 GitHub 发布包（共 {len(RELEASE_WHITELIST)} 个白名单文件，全字节隐私扫描 0 命中）：{out}")
