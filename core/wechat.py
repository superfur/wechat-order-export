"""
WeChat database discovery, memory key extraction, and AES-CBC decryption.

Supports WeChat 4.x (Windows). Requires Administrator privileges for memory scanning.
References: github.com/ylytdeng/wechat-decrypt
"""

from __future__ import annotations

import ctypes
import ctypes.wintypes
import glob
import hashlib
import hmac as hmac_mod
import os
import re
import struct
import subprocess
import tempfile
from pathlib import Path
from typing import Callable, Optional

from Crypto.Cipher import AES


# ─── SQLCipher 4 constants ────────────────────────────────────────────────────
PAGE_SZ    = 4096
RESERVE_SZ = 80          # last 80 bytes: IV(16) + HMAC(64)
IV_SZ      = 16
SQLITE_HDR = b"SQLite format 3\x00"

# ─── Win32 constants ─────────────────────────────────────────────────────────
PROCESS_VM_READ          = 0x0010
PROCESS_QUERY_INFORMATION = 0x0400
MEM_COMMIT               = 0x1000
# Readable page protection flags
READABLE_PROTECT = {0x02, 0x04, 0x20, 0x40, 0x80}

# Maximum region size to read in one pass (128 MB)
MAX_REGION = 128 * 1024 * 1024


class MEMORY_BASIC_INFORMATION(ctypes.Structure):
    """64-bit MEMORY_BASIC_INFORMATION structure."""
    _fields_ = [
        ("BaseAddress",       ctypes.c_ulonglong),
        ("AllocationBase",    ctypes.c_ulonglong),
        ("AllocationProtect", ctypes.wintypes.DWORD),
        ("_pad1",             ctypes.wintypes.DWORD),   # alignment
        ("RegionSize",        ctypes.c_ulonglong),
        ("State",             ctypes.wintypes.DWORD),
        ("Protect",           ctypes.wintypes.DWORD),
        ("Type",              ctypes.wintypes.DWORD),
        ("_pad2",             ctypes.wintypes.DWORD),   # alignment
    ]


# ─── WeChat path discovery ────────────────────────────────────────────────────

def find_wechat_data_dirs() -> list[Path]:
    """
    Locate WeChat 4.x db_storage directories via WeChat's own INI files.
    Falls back to common default paths if the INI is absent.
    """
    dirs: list[Path] = []

    # 1. Read from WeChat INI config (most reliable for 4.x)
    appdata = os.environ.get("APPDATA", "")
    ini_glob = os.path.join(appdata, "Tencent", "xwechat", "config", "*.ini")
    for ini_path in glob.glob(ini_glob):
        try:
            root = Path(open(ini_path, encoding="utf-8", errors="ignore").read().strip())
            for db_dir in root.glob("xwechat_files/*/db_storage"):
                if db_dir.is_dir():
                    dirs.append(db_dir)
        except Exception:
            continue

    # 2. Scan common default locations
    common_roots = [
        Path(os.environ.get("USERPROFILE", "")) / "Documents" / "xwechat_files",
        Path("D:/xwechat_files"),
        Path("C:/xwechat_files"),
    ]
    for root in common_roots:
        for db_dir in root.glob("*/db_storage"):
            if db_dir.is_dir() and db_dir not in dirs:
                dirs.append(db_dir)

    return dirs


def find_message_dbs(db_storage_dir: str | Path) -> list[Path]:
    """Return all message_*.db files under a db_storage directory."""
    base = Path(db_storage_dir)
    dbs = sorted(base.glob("message/message_*.db"))
    return dbs


# ─── Process memory scanning ─────────────────────────────────────────────────

def get_wechat_pids() -> list[int]:
    """Return a list of Weixin.exe PIDs (supports multiple logged-in accounts)."""
    result = subprocess.run(
        ["tasklist", "/FI", "IMAGENAME eq Weixin.exe", "/FO", "CSV", "/NH"],
        capture_output=True, text=True, timeout=10
    )
    pids = []
    for line in result.stdout.splitlines():
        if "Weixin.exe" in line:
            parts = line.split(",")
            if len(parts) >= 2:
                try:
                    pids.append(int(parts[1].strip('"')))
                except ValueError:
                    pass
    return pids


def _scan_pid_for_keys(pid: int) -> list[bytes]:
    """
    Scan a WeChat process's committed memory regions for SQLCipher key blobs.

    The pattern WeChat/WCDB caches in memory:  x'<64-hex enc_key><32-hex salt>'
    We extract enc_key (32 bytes) from the 64-hex prefix.

    Returns a deduplicated list of candidate enc_key bytes.
    """
    kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)

    h_process = kernel32.OpenProcess(
        PROCESS_VM_READ | PROCESS_QUERY_INFORMATION, False, pid
    )
    if not h_process:
        err = ctypes.get_last_error()
        raise PermissionError(
            f"无法打开微信进程 (PID {pid})，错误码 {err}。请以管理员权限运行本程序。"
        )

    hex_re = re.compile(rb"x'([0-9a-fA-F]{64,192})'")
    candidates: set[bytes] = set()

    try:
        address = 0
        mbi = MEMORY_BASIC_INFORMATION()
        sizeof_mbi = ctypes.sizeof(mbi)

        while True:
            ret = kernel32.VirtualQueryEx(
                h_process, ctypes.c_ulonglong(address),
                ctypes.byref(mbi), sizeof_mbi
            )
            if not ret:
                break

            next_address = mbi.BaseAddress + mbi.RegionSize
            protect = mbi.Protect & 0xFF

            if (mbi.State == MEM_COMMIT
                    and protect in READABLE_PROTECT
                    and 0 < mbi.RegionSize <= MAX_REGION):

                buf = ctypes.create_string_buffer(mbi.RegionSize)
                bytes_read = ctypes.c_ulonglong(0)

                if kernel32.ReadProcessMemory(
                    h_process, ctypes.c_ulonglong(mbi.BaseAddress),
                    buf, mbi.RegionSize, ctypes.byref(bytes_read)
                ):
                    data = buf.raw[: bytes_read.value]
                    for m in hex_re.finditer(data):
                        hex_str = m.group(1).decode()
                        enc_key = bytes.fromhex(hex_str[:64])
                        candidates.add(enc_key)

            address = next_address
            if address >= 0x00007FFFFFFFFFFF:
                break
    finally:
        kernel32.CloseHandle(h_process)

    return list(candidates)


# ─── Key verification ─────────────────────────────────────────────────────────

def _verify_key(enc_key: bytes, db_path: Path) -> bool:
    """
    Verify enc_key against the HMAC stored in page 1 of the database.
    Returns True only when the key is correct.
    """
    try:
        with open(db_path, "rb") as f:
            page1 = f.read(PAGE_SZ)
        if len(page1) < PAGE_SZ:
            return False

        salt = page1[:16]
        mac_salt = bytes(b ^ 0x3A for b in salt)
        mac_key = hashlib.pbkdf2_hmac("sha512", enc_key, mac_salt, 2, dklen=32)

        hmac_data = page1[16: PAGE_SZ - RESERVE_SZ + 16]
        stored_hmac = page1[PAGE_SZ - 64: PAGE_SZ]

        hm = hmac_mod.new(mac_key, hmac_data, hashlib.sha512)
        hm.update(struct.pack("<I", 1))
        return hm.digest() == stored_hmac
    except OSError:
        return False


# ─── Database decryption ─────────────────────────────────────────────────────

def _decrypt_page(enc_key: bytes, page_data: bytes, pgno: int) -> bytes:
    iv = page_data[PAGE_SZ - RESERVE_SZ: PAGE_SZ - RESERVE_SZ + IV_SZ]

    if pgno == 1:
        encrypted = page_data[16: PAGE_SZ - RESERVE_SZ]
        plain = AES.new(enc_key, AES.MODE_CBC, iv).decrypt(encrypted)
        return SQLITE_HDR + plain + b"\x00" * RESERVE_SZ
    else:
        encrypted = page_data[: PAGE_SZ - RESERVE_SZ]
        plain = AES.new(enc_key, AES.MODE_CBC, iv).decrypt(encrypted)
        return plain + b"\x00" * RESERVE_SZ


def decrypt_to_bytes(enc_key: bytes, db_path: Path) -> Optional[bytes]:
    """Decrypt an entire WeChat database file and return the plain SQLite bytes."""
    try:
        data = db_path.read_bytes()
    except OSError as e:
        raise OSError(f"无法读取数据库文件 {db_path.name}: {e}") from e

    if len(data) == 0 or len(data) % PAGE_SZ != 0:
        return None

    total_pages = len(data) // PAGE_SZ
    result = bytearray()
    for i in range(total_pages):
        page_raw = data[i * PAGE_SZ: (i + 1) * PAGE_SZ]
        result.extend(_decrypt_page(enc_key, page_raw, i + 1))
    return bytes(result)


# ─── Public API ───────────────────────────────────────────────────────────────

def get_all_keys(
    pids: list[int],
    db_files: list[Path],
    log: Callable[[str, str], None] | None = None,
) -> dict[str, bytes]:
    """
    Scan WeChat process memory and match each key to the DB files it decrypts.

    Returns: {db_path_str: enc_key}
    """
    def _log(msg: str, level: str = "normal") -> None:
        if log:
            log(msg, level)

    # Collect all candidate keys from all WeChat PIDs
    all_candidates: set[bytes] = set()
    for pid in pids:
        _log(f"扫描进程 PID {pid} 的内存...")
        try:
            keys = _scan_pid_for_keys(pid)
            all_candidates.update(keys)
            _log(f"  PID {pid}: 找到 {len(keys)} 个候选密钥")
        except PermissionError as e:
            raise
        except Exception as e:
            _log(f"  PID {pid}: 扫描出错 – {e}", "error")

    if not all_candidates:
        return {}

    _log(f"共 {len(all_candidates)} 个候选密钥，开始与数据库匹配...")

    result: dict[str, bytes] = {}
    for db_path in db_files:
        matched = False
        for enc_key in all_candidates:
            if _verify_key(enc_key, db_path):
                result[str(db_path)] = enc_key
                matched = True
                break
        if not matched:
            _log(f"  ⚠ 未能匹配密钥: {db_path.name}", "error")

    return result
