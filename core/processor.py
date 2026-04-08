"""
Order number extraction from decrypted WeChat message databases,
and Excel export via openpyxl.
"""

from __future__ import annotations

import re
import sqlite3
import tempfile
import os
from datetime import datetime
from pathlib import Path
from typing import Callable, Optional

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

from .wechat import decrypt_to_bytes


# ─── Order extraction ─────────────────────────────────────────────────────────

def _open_from_bytes(data: bytes) -> sqlite3.Connection:
    """
    Write decrypted bytes to a temp file, backup into an in-memory connection,
    then delete the temp file.  More reliable than deserialize() on Windows.
    """
    fd, tmp_path = tempfile.mkstemp(suffix=".db")
    try:
        os.write(fd, data)
        os.close(fd)
        src = sqlite3.connect(tmp_path)
        try:
            dest = sqlite3.connect(":memory:")
            src.backup(dest)
            return dest
        finally:
            src.close()
    finally:
        try:
            os.unlink(tmp_path)
        except OSError:
            pass


def _get_message_tables(conn: sqlite3.Connection) -> list[str]:
    """Return all user-data table names in the database (any table with rows)."""
    cur = conn.execute(
        "SELECT name FROM sqlite_master WHERE type='table' AND name NOT LIKE 'sqlite_%'"
    )
    return [row[0] for row in cur.fetchall()]


def _detect_content_column(conn: sqlite3.Connection, table: str) -> Optional[str]:
    """Detect the message-content column (Content or Message)."""
    cur = conn.execute(f"PRAGMA table_info('{table}')")
    cols = {row[1].lower(): row[1] for row in cur.fetchall()}
    for candidate in ("message_content", "content", "message", "msg", "text"):
        if candidate in cols:
            return cols[candidate]
    return None


def _detect_time_column(conn: sqlite3.Connection, table: str) -> Optional[str]:
    """Detect the timestamp column."""
    cur = conn.execute(f"PRAGMA table_info('{table}')")
    cols = {row[1].lower(): row[1] for row in cur.fetchall()}
    for candidate in ("create_time", "createtime", "timestamp", "msgcreatetime"):
        if candidate in cols:
            return cols[candidate]
    return None


def _detect_sender_column(conn: sqlite3.Connection, table: str) -> Optional[str]:
    """Detect the sender column."""
    cur = conn.execute(f"PRAGMA table_info('{table}')")
    cols = {row[1].lower(): row[1] for row in cur.fetchall()}
    for candidate in ("real_sender_id", "talker", "sender", "from", "fromusername"):
        if candidate in cols:
            return cols[candidate]
    return None


def extract_orders_from_db(
    enc_key: bytes,
    db_path: str | Path,
    pattern: str,
    log: Callable[[str, str], None] | None = None,
) -> list[dict]:
    """
    Decrypt a message database and extract all messages containing order numbers.

    Each returned dict has keys:
      - order_number (str)
      - message (str)       full message context
      - sender (str)
      - time (str)          formatted timestamp
      - source_db (str)     filename
    """
    def _log(msg: str, level: str = "normal") -> None:
        if log:
            log(msg, level)

    db_path = Path(db_path)
    orders: list[dict] = []

    try:
        compiled = re.compile(pattern)
    except re.error as e:
        _log(f"正则表达式错误: {e}", "error")
        return []

    # Decrypt
    try:
        raw = decrypt_to_bytes(enc_key, db_path)
    except OSError as e:
        _log(f"  读取失败: {e}", "error")
        return []

    if raw is None:
        _log(f"  解密失败（文件大小异常）: {db_path.name}", "error")
        return []

    try:
        conn = _open_from_bytes(raw)
    except Exception as e:
        _log(f"  打开数据库失败: {e}", "error")
        return []

    try:
        tables = _get_message_tables(conn)
        _log(f"    表列表: {tables}", "dim")
        if not tables:
            _log(f"    {db_path.name} 未找到任何数据表，跳过", "warn")
            return []

        for table in tables:
            content_col = _detect_content_column(conn, table)
            if not content_col:
                # 诊断：列出该表所有列名，帮助发现内容列
                cur_info = conn.execute(f"PRAGMA table_info('{table}')")
                col_names = [r[1] for r in cur_info.fetchall()]
                _log(f"    [{table}] 未识别内容列，全部列: {col_names}", "dim")
                continue
            time_col    = _detect_time_column(conn, table)
            sender_col  = _detect_sender_column(conn, table)

            # 诊断：行数 + 内容列类型样本
            try:
                row_count = conn.execute(f"SELECT COUNT(*) FROM [{table}]").fetchone()[0]
                sample_row = conn.execute(
                    f"SELECT {content_col} FROM [{table}] WHERE {content_col} IS NOT NULL LIMIT 1"
                ).fetchone()
                sample_type = type(sample_row[0]).__name__ if sample_row else "empty"
                sample_val  = repr(sample_row[0])[:80] if sample_row else ""
                _log(
                    f"    [{table}] 行数={row_count}  内容列={content_col}"
                    f"  类型={sample_type}  样本={sample_val}",
                    "dim"
                )
            except Exception:
                pass

            cols_select = [content_col]
            if time_col:
                cols_select.append(time_col)
            if sender_col:
                cols_select.append(sender_col)

            try:
                cur = conn.execute(
                    f"SELECT {', '.join(cols_select)} FROM [{table}]"
                )
            except sqlite3.OperationalError as e:
                _log(f"    查询表 {table} 失败: {e}", "error")
                continue

            for row in cur:
                content = row[0]
                # 兼容 bytes 存储：尝试 UTF-8 解码
                if isinstance(content, (bytes, bytearray)):
                    try:
                        content = content.decode("utf-8", errors="ignore")
                    except Exception:
                        continue
                if not content or not isinstance(content, str):
                    continue

                matches = compiled.findall(content)
                if not matches:
                    continue

                # Parse timestamp
                time_str = ""
                if time_col and len(row) > 1:
                    try:
                        ts = int(row[1])
                        time_str = datetime.fromtimestamp(ts).strftime("%Y-%m-%d %H:%M:%S")
                    except (ValueError, TypeError, OSError):
                        time_str = str(row[1]) if row[1] else ""

                sender_str = ""
                if sender_col:
                    idx = 2 if time_col else 1
                    if len(row) > idx:
                        sender_str = str(row[idx]) if row[idx] else ""

                for order_no in matches:
                    orders.append({
                        "order_number": order_no,
                        "message":      content[:500],   # truncate for display
                        "sender":       sender_str,
                        "time":         time_str,
                        "source_db":    db_path.name,
                    })
    finally:
        conn.close()

    return orders


# ─── Excel export ─────────────────────────────────────────────────────────────

_HEADER_FILL   = PatternFill("solid", fgColor="2B6CB0")
_HEADER_FONT   = Font(bold=True, color="FFFFFF", size=11)
_EVEN_FILL     = PatternFill("solid", fgColor="EBF4FF")
_CENTER        = Alignment(horizontal="center", vertical="center", wrap_text=False)
_LEFT          = Alignment(horizontal="left",   vertical="center", wrap_text=True)
_THIN_BORDER   = Border(
    left   = Side(style="thin", color="C0C0C0"),
    right  = Side(style="thin", color="C0C0C0"),
    top    = Side(style="thin", color="C0C0C0"),
    bottom = Side(style="thin", color="C0C0C0"),
)

FIXED_WEIGHT = 0.1


def export_to_excel(orders: list[dict], output_path: str | Path) -> None:
    """
    Write orders to Excel with two columns: 运单号码 and 重量 (fixed 0.1).

    Raises PermissionError if the file is locked by another process.
    """
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "运单列表"

    # Header row
    for col_idx, header in enumerate(("运单号码", "重量"), start=1):
        cell = ws.cell(row=1, column=col_idx, value=header)
        cell.font      = _HEADER_FONT
        cell.fill      = _HEADER_FILL
        cell.alignment = _CENTER
        cell.border    = _THIN_BORDER

    ws.column_dimensions["A"].width = 28
    ws.column_dimensions["B"].width = 12
    ws.row_dimensions[1].height = 22
    ws.freeze_panes = "A2"

    # Data rows
    for row_idx, order in enumerate(orders, start=2):
        fill = _EVEN_FILL if row_idx % 2 == 0 else None

        c_no = ws.cell(row=row_idx, column=1, value=order.get("order_number", ""))
        c_no.alignment = _CENTER
        c_no.border    = _THIN_BORDER
        if fill:
            c_no.fill = fill

        c_wt = ws.cell(row=row_idx, column=2, value=FIXED_WEIGHT)
        c_wt.alignment = _CENTER
        c_wt.border    = _THIN_BORDER
        if fill:
            c_wt.fill = fill

    ws.auto_filter.ref = ws.dimensions

    wb.save(output_path)
