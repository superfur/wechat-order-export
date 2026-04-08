"""
微信订单号提取工具
================
从微信本地加密数据库中提取订单号并导出 Excel。

运行方式:
  python main.py              — 图形界面
  python main.py --help       — 查看命令行参数

依赖: pip install -r requirements.txt
注意: 需要以管理员权限运行（读取微信进程内存）
"""

from __future__ import annotations

import argparse
import queue
import sys
import threading
from datetime import datetime
from pathlib import Path

# ── tkinter import with friendly error ────────────────────────────────────────
try:
    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk
except ImportError:
    print("错误: 未找到 tkinter，请安装完整版 Python (https://python.org)")
    sys.exit(1)


# ─── Helpers ──────────────────────────────────────────────────────────────────

def _check_dependencies() -> bool:
    missing = []
    for pkg, imp in [("pycryptodome", "Crypto"), ("openpyxl", "openpyxl")]:
        try:
            __import__(imp)
        except ImportError:
            missing.append(pkg)
    if missing:
        messagebox.showerror(
            "缺少依赖",
            f"请先执行以下命令安装依赖:\n\npip install {' '.join(missing)}"
        )
        return False
    return True


# ─── DateTimePicker widget ────────────────────────────────────────────────────

class DateTimePicker:
    """
    按钮式日期时间选择器。
    · 点击按钮弹出 Toplevel，内含 tkcalendar.Calendar + 时/分 Spinbox。
    · 弹窗完全独立，年月导航不会意外关闭。
    · 支持清除（恢复"不限"状态）和约束验证（min_dt / max_dt）。
    """

    BTN_W = 17   # 按钮宽度（字符数）

    def __init__(
        self,
        parent,
        label: str,
        on_change=None,
    ):
        self._dt: datetime | None = None
        self._on_change = on_change

        outer = ttk.Frame(parent)
        outer.pack(side=tk.LEFT, padx=(0, 8))

        ttk.Label(outer, text=label, width=2, anchor="e").pack(side=tk.LEFT)

        self._btn = ttk.Button(
            outer, text="不限", width=self.BTN_W,
            command=self._open_popup
        )
        self._btn.pack(side=tk.LEFT, padx=(4, 2))

        self._clear_btn = ttk.Button(
            outer, text="✕", width=2, command=self.clear
        )
        self._clear_btn.pack(side=tk.LEFT)
        self._clear_btn.configure(state=tk.DISABLED)   # 无选择时禁用

    # ── Public ────────────────────────────────────────────────────────────────

    @property
    def value(self) -> float | None:
        """返回 Unix 时间戳，未选择时返回 None。"""
        return self._dt.timestamp() if self._dt else None

    @property
    def dt(self) -> datetime | None:
        return self._dt

    def clear(self):
        self._dt = None
        self._btn.configure(text="不限")
        self._clear_btn.configure(state=tk.DISABLED)
        if self._on_change:
            self._on_change()

    # ── Popup ─────────────────────────────────────────────────────────────────

    def _open_popup(self):
        try:
            from tkcalendar import Calendar as TkCalendar
        except ImportError:
            messagebox.showerror("缺少依赖", "请先执行: pip install tkcalendar")
            return

        root = self._btn.winfo_toplevel()
        popup = tk.Toplevel(root)
        popup.title("选择日期时间")
        popup.resizable(False, False)
        popup.grab_set()   # 模态，保证焦点不会飘走

        # 定位在按钮附近
        bx = self._btn.winfo_rootx()
        by = self._btn.winfo_rooty() + self._btn.winfo_height() + 4
        popup.geometry(f"+{bx}+{by}")

        # ── Calendar ──────────────────────────────────────────────────────────
        init_date = self._dt.date() if self._dt else datetime.today().date()
        cal = TkCalendar(
            popup,
            selectmode="day",
            date_pattern="yyyy-mm-dd",
            locale="zh_CN",
            showweeknumbers=False,
            firstweekday="sunday",
            year=init_date.year,
            month=init_date.month,
            day=init_date.day,
        )
        cal.pack(padx=10, pady=(10, 4))

        # ── Time spinboxes ────────────────────────────────────────────────────
        time_frm = ttk.Frame(popup)
        time_frm.pack(pady=(0, 6))

        ttk.Label(time_frm, text="时间：").pack(side=tk.LEFT)

        h_var = tk.StringVar(value=f"{self._dt.hour:02d}" if self._dt else "00")
        m_var = tk.StringVar(value=f"{self._dt.minute:02d}" if self._dt else "00")

        h_spin = ttk.Spinbox(
            time_frm, from_=0, to=23, width=4,
            format="%02.0f", textvariable=h_var, wrap=True
        )
        h_spin.pack(side=tk.LEFT)
        ttk.Label(time_frm, text=" : ").pack(side=tk.LEFT)
        m_spin = ttk.Spinbox(
            time_frm, from_=0, to=59, width=4,
            format="%02.0f", textvariable=m_var, wrap=True
        )
        m_spin.pack(side=tk.LEFT)

        # ── Confirm / Cancel ──────────────────────────────────────────────────
        btn_frm = ttk.Frame(popup)
        btn_frm.pack(pady=(0, 10))

        err_var = tk.StringVar()
        ttk.Label(popup, textvariable=err_var, foreground="red").pack()

        def confirm():
            date_str = cal.get_date()
            try:
                h = max(0, min(23, int(h_var.get())))
                m = max(0, min(59, int(m_var.get())))
                selected = datetime.strptime(f"{date_str} {h:02d}:{m:02d}", "%Y-%m-%d %H:%M")
            except ValueError:
                err_var.set("日期格式错误，请重新选择")
                return

            self._dt = selected
            self._btn.configure(text=selected.strftime("%Y-%m-%d  %H:%M"))
            self._clear_btn.configure(state=tk.NORMAL)
            popup.destroy()
            if self._on_change:
                self._on_change()

        ttk.Button(btn_frm, text="确 定", width=8, command=confirm).pack(side=tk.LEFT, padx=4)
        ttk.Button(btn_frm, text="取 消", width=8, command=popup.destroy).pack(side=tk.LEFT, padx=4)

        popup.wait_window()


# ─── GUI Application ──────────────────────────────────────────────────────────

class App(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title("微信订单号提取工具 v1.0")
        self.geometry("860x640")
        self.minsize(700, 500)
        self.configure(bg="#f5f5f5")

        self._log_queue: queue.Queue[tuple[str, str]] = queue.Queue()
        self._running = False

        self._build_ui()
        self._poll_log()
        self.after(300, self._auto_detect_silent)  # auto-detect after window opens

    # ── UI Construction ───────────────────────────────────────────────────────

    def _build_ui(self) -> None:
        style = ttk.Style(self)
        style.theme_use("clam")
        style.configure("TLabelframe.Label", font=("Microsoft YaHei UI", 10, "bold"))
        style.configure("Accent.TButton", font=("Microsoft YaHei UI", 10, "bold"))

        outer = ttk.Frame(self, padding=12)
        outer.pack(fill=tk.BOTH, expand=True)

        self._build_config(outer)
        self._build_actions(outer)
        self._build_log(outer)

    def _build_config(self, parent: ttk.Frame) -> None:
        frm = ttk.LabelFrame(parent, text=" 配置 ", padding=(10, 6))
        frm.pack(fill=tk.X, pady=(0, 8))
        frm.columnconfigure(1, weight=1)

        # ── WeChat data dir ──
        ttk.Label(frm, text="微信数据目录 (db_storage):").grid(
            row=0, column=0, sticky="w", pady=4)
        self.db_dir_var = tk.StringVar()
        ttk.Entry(frm, textvariable=self.db_dir_var).grid(
            row=0, column=1, sticky="ew", padx=6)
        btn_f = ttk.Frame(frm)
        btn_f.grid(row=0, column=2)
        ttk.Button(btn_f, text="自动检测", width=9,
                   command=self._auto_detect).pack(side=tk.LEFT, padx=2)
        ttk.Button(btn_f, text="浏览…", width=7,
                   command=self._browse_db_dir).pack(side=tk.LEFT, padx=2)

        # ── Output file ──
        ttk.Label(frm, text="输出 Excel 文件:").grid(
            row=1, column=0, sticky="w", pady=4)
        default_output = str(Path.home() / "Desktop" / "微信订单号.xlsx")
        self.output_var = tk.StringVar(value=default_output)
        ttk.Entry(frm, textvariable=self.output_var).grid(
            row=1, column=1, sticky="ew", padx=6)
        ttk.Button(frm, text="浏览…", width=7,
                   command=self._browse_output).grid(row=1, column=2, padx=5)

        # ── Order number regex ──
        ttk.Label(frm, text="订单号正则规则:").grid(
            row=2, column=0, sticky="w", pady=4)
        self.pattern_var = tk.StringVar(value=r"YT\d{13}")
        ttk.Entry(frm, textvariable=self.pattern_var).grid(
            row=2, column=1, sticky="ew", padx=6)

        # preset picker — default to 圆通 (index 0)
        PRESETS = [
            ("圆通  (YT + 13位数字)",  r"YT\d{13}"),
            ("通用  (15-28位纯数字)",  r"\b\d{15,28}\b"),
            ("微信支付订单",            r"4200\d{24}"),
            ("淘宝/天猫  (17-22位)",   r"\b\d{17,22}\b"),
            ("京东  (约19位)",          r"\b\d{18,20}\b"),
            ("拼多多  (约18位)",        r"\b\d{18}\b"),
        ]
        self._presets = PRESETS
        cmb = ttk.Combobox(frm, values=[p[0] for p in PRESETS],
                           width=20, state="readonly")
        cmb.current(0)   # 默认选中圆通
        cmb.grid(row=2, column=2, padx=5)
        cmb.bind("<<ComboboxSelected>>",
                 lambda e: self.pattern_var.set(PRESETS[cmb.current()][1]))

        # ── Date range — 日期时间选择组件 ──
        ttk.Label(frm, text="时间范围 (可选):").grid(
            row=3, column=0, sticky="w", pady=4)
        date_frm = ttk.Frame(frm)
        date_frm.grid(row=3, column=1, columnspan=2, sticky="w", padx=6)

        self._dt_from_picker = DateTimePicker(
            date_frm, "从", on_change=self._on_dt_from_change
        )
        self._dt_to_picker = DateTimePicker(
            date_frm, "至", on_change=self._on_dt_to_change
        )

    def _on_dt_from_change(self) -> None:
        from_dt = self._dt_from_picker.dt
        to_dt   = self._dt_to_picker.dt
        if from_dt and to_dt and from_dt > to_dt:
            self._dt_to_picker.clear()
            messagebox.showwarning("时间范围", "开始时间晚于结束时间，已自动清除结束时间。")

    def _on_dt_to_change(self) -> None:
        from_dt = self._dt_from_picker.dt
        to_dt   = self._dt_to_picker.dt
        if from_dt and to_dt and to_dt < from_dt:
            self._dt_from_picker.clear()
            messagebox.showwarning("时间范围", "结束时间早于开始时间，已自动清除开始时间。")

    def _build_actions(self, parent: ttk.Frame) -> None:
        frm = ttk.Frame(parent)
        frm.pack(fill=tk.X, pady=(0, 8))

        self.start_btn = ttk.Button(
            frm, text="▶  开始提取并导出", style="Accent.TButton",
            command=self._start, width=20)
        self.start_btn.pack(side=tk.LEFT, padx=(0, 10))

        self.progress = ttk.Progressbar(frm, mode="indeterminate", length=1)
        self.progress.pack(side=tk.LEFT, fill=tk.X, expand=True)

        self.status_var = tk.StringVar(value="就绪")
        ttk.Label(frm, textvariable=self.status_var, width=18,
                  anchor="e").pack(side=tk.RIGHT)

    def _build_log(self, parent: ttk.Frame) -> None:
        frm = ttk.LabelFrame(parent, text=" 运行日志 ", padding=(6, 4))
        frm.pack(fill=tk.BOTH, expand=True)

        self.log_text = tk.Text(
            frm, wrap=tk.WORD, state=tk.DISABLED,
            bg="#1e1e2e", fg="#cdd6f4",
            font=("Consolas", 9), relief=tk.FLAT,
            insertbackground="#cdd6f4"
        )
        sb = ttk.Scrollbar(frm, command=self.log_text.yview)
        self.log_text.configure(yscrollcommand=sb.set)
        sb.pack(side=tk.RIGHT, fill=tk.Y)
        self.log_text.pack(fill=tk.BOTH, expand=True)

        self.log_text.tag_configure("error",   foreground="#f38ba8")
        self.log_text.tag_configure("success", foreground="#a6e3a1")
        self.log_text.tag_configure("info",    foreground="#89dceb")
        self.log_text.tag_configure("warn",    foreground="#fab387")
        self.log_text.tag_configure("dim",     foreground="#6c7086")

    # ── Logging ───────────────────────────────────────────────────────────────

    def _log(self, msg: str, level: str = "normal") -> None:
        self._log_queue.put((msg, level))

    def _poll_log(self) -> None:
        try:
            while True:
                msg, level = self._log_queue.get_nowait()
                ts = datetime.now().strftime("%H:%M:%S")
                self.log_text.configure(state=tk.NORMAL)
                self.log_text.insert(tk.END, f"[{ts}] ", "dim")
                self.log_text.insert(tk.END, msg + "\n", level)
                self.log_text.see(tk.END)
                self.log_text.configure(state=tk.DISABLED)
        except queue.Empty:
            pass
        self.after(80, self._poll_log)

    # ── Path helpers ──────────────────────────────────────────────────────────

    def _auto_detect_silent(self) -> None:
        """Auto-detect without showing error dialogs (called on startup)."""
        from core.wechat import find_wechat_data_dirs
        dirs = find_wechat_data_dirs()
        if dirs:
            self.db_dir_var.set(str(dirs[0]))
            self._log(f"自动检测到微信数据目录: {dirs[0]}", "info")
            if len(dirs) > 1:
                self._log(f"  (共检测到 {len(dirs)} 个账号目录，已选第一个)", "dim")
                for i, d in enumerate(dirs):
                    self._log(f"  [{i+1}] {d}", "dim")
                self._log("  如消息在其他账号中，请手动「浏览」选择对应目录", "warn")
        else:
            self._log("未能自动检测到微信数据目录，请手动选择 db_storage 文件夹", "warn")

    def _auto_detect(self) -> None:
        from core.wechat import find_wechat_data_dirs
        dirs = find_wechat_data_dirs()
        if dirs:
            self.db_dir_var.set(str(dirs[0]))
            self._log(f"自动检测: {dirs[0]}", "info")
        else:
            messagebox.showwarning(
                "未检测到",
                "未能自动找到微信数据目录。\n\n"
                "请在微信 → 设置 → 文件管理 中查看数据存储路径，\n"
                "然后手动选择对应账号下的 db_storage 文件夹。"
            )

    def _browse_db_dir(self) -> None:
        path = filedialog.askdirectory(
            title="选择微信 db_storage 目录",
            initialdir=self.db_dir_var.get() or str(Path.home())
        )
        if path:
            self.db_dir_var.set(path)

    def _browse_output(self) -> None:
        path = filedialog.asksaveasfilename(
            title="选择输出文件路径",
            defaultextension=".xlsx",
            initialfile="微信订单号.xlsx",
            initialdir=str(Path.home() / "Desktop"),
            filetypes=[("Excel 工作簿", "*.xlsx"), ("所有文件", "*.*")]
        )
        if path:
            self.output_var.set(path)

    # ── Extraction workflow ───────────────────────────────────────────────────

    def _validate_inputs(self) -> bool:
        if not self.db_dir_var.get().strip():
            messagebox.showerror("缺少配置", "请先选择微信数据目录 (db_storage)")
            return False
        if not Path(self.db_dir_var.get().strip()).is_dir():
            messagebox.showerror("路径错误", "所选微信数据目录不存在，请重新选择")
            return False
        if not self.output_var.get().strip():
            messagebox.showerror("缺少配置", "请选择输出文件路径")
            return False
        if not self.pattern_var.get().strip():
            messagebox.showerror("缺少配置", "请输入订单号正则规则")
            return False
        return True

    def _start(self) -> None:
        if self._running:
            return
        if not _check_dependencies():
            return
        if not self._validate_inputs():
            return

        date_from_ts = self._dt_from_picker.value
        date_to_ts   = self._dt_to_picker.value
        # 结束时间包含到所选分钟的最后一秒
        if date_to_ts is not None:
            date_to_ts += 59

        self._running = True
        self.start_btn.configure(state=tk.DISABLED)
        self.progress.start(12)
        self.status_var.set("运行中…")

        thread = threading.Thread(
            target=self._run_worker,
            args=(
                self.db_dir_var.get().strip(),
                self.output_var.get().strip(),
                self.pattern_var.get().strip(),
                date_from_ts,
                date_to_ts,
            ),
            daemon=True,
        )
        thread.start()

    def _run_worker(
        self,
        db_dir: str,
        output: str,
        pattern: str,
        date_from: float | None,
        date_to: float | None,
    ) -> None:
        try:
            self._do_extraction(db_dir, output, pattern, date_from, date_to)
        except Exception as exc:
            self._log(f"未预期的错误: {exc}", "error")
            import traceback
            self._log(traceback.format_exc(), "dim")
        finally:
            self._running = False
            self.after(0, self._on_done)

    def _on_done(self) -> None:
        self.progress.stop()
        self.start_btn.configure(state=tk.NORMAL)
        self.status_var.set("完成")

    def _do_extraction(
        self,
        db_dir: str,
        output: str,
        pattern: str,
        date_from: float | None,
        date_to: float | None,
    ) -> None:
        from core.wechat import find_message_dbs, get_wechat_pids, get_all_keys
        from core.processor import extract_orders_from_db, export_to_excel

        # 1. Find WeChat PIDs
        pids = get_wechat_pids()
        if not pids:
            self._log(
                "错误: 未检测到微信 (Weixin.exe) 进程，请确保微信已登录并运行。", "error"
            )
            return

        # 2. Locate message databases
        db_files = find_message_dbs(db_dir)
        if not db_files:
            self._log(
                f"错误: 在 {db_dir}/message/ 下未找到 message_*.db 文件，"
                "请确认所选目录为正确的 db_storage 文件夹。", "error"
            )
            return

        # 3. Extract encryption keys from process memory
        def _nolog(msg, level="normal"):
            pass

        try:
            key_map = get_all_keys(pids, db_files, _nolog)
        except PermissionError as exc:
            self._log(f"权限错误: {exc}", "error")
            self._log("解决方案: 右键本程序图标 → 「以管理员身份运行」", "warn")
            return

        if not key_map:
            self._log(
                "错误: 无法提取加密密钥，可能原因：微信版本不受支持、未登录、或权限不足。",
                "error"
            )
            return

        # 4. Extract orders
        all_orders: list[dict] = []

        for db_path_str, enc_key in key_map.items():
            orders = extract_orders_from_db(enc_key, db_path_str, pattern, _nolog)

            # Apply date filter
            if (date_from or date_to) and orders:
                filtered = []
                for o in orders:
                    t = o.get("time", "")
                    if not t:
                        filtered.append(o)
                        continue
                    try:
                        ts = datetime.strptime(t, "%Y-%m-%d %H:%M:%S").timestamp()
                        if date_from and ts < date_from:
                            continue
                        if date_to and ts > date_to:
                            continue
                        filtered.append(o)
                    except ValueError:
                        filtered.append(o)
                orders = filtered

            all_orders.extend(orders)

        # 5. Deduplicate (by order number)
        seen: set[str] = set()
        unique_orders: list[dict] = []
        for o in all_orders:
            on = o.get("order_number", "")
            if on not in seen:
                seen.add(on)
                unique_orders.append(o)

        if not unique_orders:
            self._log(
                "未匹配到任何订单号，请检查正则规则或确认聊天记录中包含该格式的单号。",
                "warn"
            )
            return

        # 6. Export — 在文件名中插入时间戳
        ts_str = datetime.now().strftime("%Y%m%d_%H%M%S")
        out_path = Path(output)
        stamped_output = str(out_path.with_stem(f"{out_path.stem}_{ts_str}"))

        try:
            export_to_excel(unique_orders, stamped_output)
        except PermissionError:
            self._log(
                f"导出失败: 文件已被 Excel 打开，请关闭后重试。", "error"
            )
            return
        except Exception as exc:
            self._log(f"导出失败: {exc}", "error")
            return

        self._log(
            f"✓ 提取完成：共 {len(unique_orders)} 条唯一单号 → {stamped_output}",
            "success"
        )

        import subprocess
        try:
            subprocess.Popen(["explorer", "/select,", str(Path(stamped_output).resolve())])
        except Exception:
            pass
        return


# ─── CLI mode ─────────────────────────────────────────────────────────────────

def _cli_main() -> None:
    parser = argparse.ArgumentParser(description="微信订单号提取工具 (命令行模式)")
    parser.add_argument("--db-dir",  required=True, help="微信 db_storage 目录路径")
    parser.add_argument("--output",  default="订单号.xlsx", help="输出 Excel 文件路径")
    parser.add_argument("--pattern", default=r"\b\d{15,28}\b", help="订单号正则表达式")
    args = parser.parse_args()

    from core.wechat import find_message_dbs, get_wechat_pids, get_all_keys
    from core.processor import extract_orders_from_db, export_to_excel

    def log(msg: str, level: str = "normal") -> None:
        print(msg)

    pids = get_wechat_pids()
    if not pids:
        print("错误: 未检测到微信进程")
        sys.exit(1)

    db_files = find_message_dbs(args.db_dir)
    if not db_files:
        print(f"错误: 未找到数据库文件")
        sys.exit(1)

    key_map = get_all_keys(pids, db_files, log)
    if not key_map:
        print("错误: 无法提取密钥")
        sys.exit(1)

    all_orders = []
    for db_path_str, enc_key in key_map.items():
        orders = extract_orders_from_db(enc_key, db_path_str, args.pattern, log)
        all_orders.extend(orders)

    seen: set[str] = set()
    unique_orders = []
    for o in all_orders:
        if o["order_number"] not in seen:
            seen.add(o["order_number"])
            unique_orders.append(o)

    export_to_excel(unique_orders, args.output)
    print(f"导出完成: {len(unique_orders)} 条订单号 → {args.output}")


# ─── Entry point ──────────────────────────────────────────────────────────────

if __name__ == "__main__":
    if len(sys.argv) > 1 and sys.argv[1] not in ("-h", "--help"):
        _cli_main()
    else:
        # Check for --help before launching GUI
        if "--help" in sys.argv or "-h" in sys.argv:
            _cli_main()
        else:
            app = App()
            app.mainloop()
