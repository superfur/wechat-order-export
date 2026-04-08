"""
诊断脚本：打印微信消息数据库的真实表结构与样本内容
用法: python diagnose.py
"""
import sys
import os
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from pathlib import Path
from core.wechat import (
    find_wechat_data_dirs, find_message_dbs,
    get_wechat_pids, get_all_keys
)
from core.processor import _open_from_bytes, decrypt_to_bytes

SEARCH_KEYWORD = "YT"   # 在所有文本列中搜索这个关键词


def diagnose(db_storage_dir: str) -> None:
    db_dir = Path(db_storage_dir)
    print(f"\n{'='*60}")
    print(f"数据库目录: {db_dir}")

    # ── 获取密钥 ──────────────────────────────────────────────────
    pids = get_wechat_pids()
    if not pids:
        print("错误: 未找到微信进程，请确保微信已登录")
        return
    print(f"微信 PID: {pids}")

    db_files = find_message_dbs(db_dir)
    if not db_files:
        print(f"错误: 在 {db_dir}/message/ 下未找到 message_*.db")
        return
    print(f"找到数据库: {[f.name for f in db_files]}")

    def nolog(msg, level="normal"):
        pass

    key_map = get_all_keys(pids, db_files, nolog)
    if not key_map:
        print("错误: 无法提取密钥（请以管理员权限运行）")
        return
    print(f"成功匹配密钥: {len(key_map)} 个数据库\n")

    # ── 逐库诊断 ──────────────────────────────────────────────────
    for db_path_str, enc_key in key_map.items():
        db_name = Path(db_path_str).name
        print(f"\n{'─'*60}")
        print(f"▶ {db_name}")

        raw = decrypt_to_bytes(enc_key, Path(db_path_str))
        if raw is None:
            print("  解密失败（文件大小异常）")
            continue

        try:
            conn = _open_from_bytes(raw)
        except Exception as e:
            print(f"  打开失败: {e}")
            continue

        # 所有表
        tables = conn.execute(
            "SELECT name FROM sqlite_master WHERE type='table' AND name NOT LIKE 'sqlite_%'"
        ).fetchall()
        table_names = [r[0] for r in tables]
        print(f"  表列表 ({len(table_names)} 个): {table_names}")

        for tname in table_names:
            # 列信息
            cols = conn.execute(f"PRAGMA table_info('{tname}')").fetchall()
            col_names = [c[1] for c in cols]
            col_types = {c[1]: c[2] for c in cols}

            # 行数
            try:
                count = conn.execute(f"SELECT COUNT(*) FROM [{tname}]").fetchone()[0]
            except Exception:
                count = "?"

            print(f"\n  [{tname}]  行数={count}")
            print(f"    列: {col_names}")

            # 每列打印一个样本值
            for col in col_names:
                try:
                    row = conn.execute(
                        f"SELECT [{col}] FROM [{tname}] WHERE [{col}] IS NOT NULL LIMIT 1"
                    ).fetchone()
                    if row:
                        val = row[0]
                        if isinstance(val, (bytes, bytearray)):
                            sample = f"<bytes len={len(val)}> {val[:40]!r}"
                        else:
                            sample = repr(str(val))[:100]
                        print(f"    {col} ({col_types.get(col,'')}) = {sample}")
                except Exception as e:
                    print(f"    {col}: 读取失败 {e}")

            # 搜索关键词
            for col in col_names:
                try:
                    rows = conn.execute(
                        f"SELECT [{col}] FROM [{tname}] WHERE [{col}] LIKE ? LIMIT 5",
                        (f"%{SEARCH_KEYWORD}%",)
                    ).fetchall()
                    if rows:
                        print(f"\n  ★ 在 [{tname}].{col} 中找到含 '{SEARCH_KEYWORD}' 的行:")
                        for r in rows:
                            print(f"    → {repr(str(r[0]))[:120]}")
                except Exception:
                    pass

        conn.close()

    print(f"\n{'='*60}")
    print("诊断完成")


if __name__ == "__main__":
    dirs = find_wechat_data_dirs()
    if not dirs:
        target = input("未自动检测到目录，请手动输入 db_storage 路径: ").strip()
    else:
        print("检测到以下账号目录:")
        for i, d in enumerate(dirs):
            print(f"  [{i+1}] {d}")
        choice = input(f"请选择编号 (直接回车选1): ").strip()
        idx = int(choice) - 1 if choice.isdigit() else 0
        target = str(dirs[idx])

    diagnose(target)
