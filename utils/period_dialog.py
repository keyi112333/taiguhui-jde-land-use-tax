"""程序运行前的运行参数弹窗：会计期间 + 运行模式；默认当月、完整运行。"""
import re
from datetime import date

from log.loggingConfig import logger


DEFAULT_TIMEOUT_SECONDS = 60
MODE_FULL = "完整运行"
MODE_REPORT_ONLY = "只生成运行表"
MODE_ENTRY_ONLY = "只分录录入"
RUN_MODES = (MODE_FULL, MODE_REPORT_ONLY, MODE_ENTRY_ONLY)


def default_period():
    """默认会计期间：当月（YYYY-MM）。"""
    return date.today().strftime("%Y-%m")


def _valid_period(text):
    match = re.fullmatch(r"(\d{4})[-/年]?(\d{1,2})月?", text)
    if not match:
        return False
    return 1 <= int(match.group(2)) <= 12


def ask_run_options(timeout=DEFAULT_TIMEOUT_SECONDS):
    """弹出运行参数窗口，返回 (会计期间, 运行模式)；无法弹窗时返回默认值。"""
    try:
        return _show_dialog(timeout)
    except Exception as exc:
        logger.warning(f"无法显示运行参数弹窗，按默认参数运行：{exc}")
        return default_period(), MODE_FULL


def _show_dialog(timeout):
    import tkinter as tk

    root = tk.Tk()
    root.title("运行参数")
    root.resizable(False, False)
    root.attributes("-topmost", True)
    result = {"period": default_period(), "mode": MODE_FULL, "closed": False}
    remaining = {"value": max(1, int(timeout))}
    timer = {"id": None}

    frame = tk.Frame(root, padx=20, pady=16)
    frame.pack(fill="both", expand=True)
    tk.Label(frame, text="会计期间（如 2026-10 或 202610）：").pack(anchor="w")
    entry = tk.Entry(frame, width=30)
    entry.insert(0, default_period())
    entry.pack(fill="x", pady=(8, 4))

    mode_var = tk.StringVar(value=MODE_FULL)
    mode_frame = tk.LabelFrame(frame, text="运行模式", padx=8, pady=6)
    mode_frame.pack(fill="x", pady=(8, 4))
    for option in RUN_MODES:
        tk.Radiobutton(
            mode_frame, text=option, value=option, variable=mode_var, anchor="w"
        ).pack(fill="x")

    tk.Label(
        frame,
        text="默认当月、完整运行；60 秒无操作或直接关闭，按当前选择执行",
        fg="#666666",
        wraplength=320,
        justify="left",
    ).pack(anchor="w")
    countdown = tk.Label(frame, text="", fg="#cc0000")
    countdown.pack(anchor="e", pady=(6, 0))
    error_label = tk.Label(frame, text="", fg="#cc0000")
    error_label.pack(anchor="w")

    def resolve():
        text = entry.get().strip() or default_period()
        if not _valid_period(text):
            text = default_period()
        return text, mode_var.get()

    def finish(period, mode):
        if result["closed"]:
            return
        result["closed"] = True
        result["period"], result["mode"] = period, mode
        if timer["id"] is not None:
            root.after_cancel(timer["id"])
            timer["id"] = None
        root.destroy()

    def tick():
        if result["closed"]:
            return
        remaining["value"] -= 1
        if remaining["value"] <= 0:
            finish(*resolve())
            return
        countdown.config(text=f"{remaining['value']} 秒无操作将按当前选择执行")
        timer["id"] = root.after(1000, tick)

    def reset(event=None):
        if result["closed"]:
            return
        remaining["value"] = max(1, int(timeout))
        countdown.config(text=f"{remaining['value']} 秒无操作将按当前选择执行")
        if timer["id"] is not None:
            root.after_cancel(timer["id"])
        timer["id"] = root.after(1000, tick)

    def confirm(event=None):
        text = entry.get().strip() or default_period()
        if not _valid_period(text):
            error_label.config(text="格式不正确，请输入 YYYY-MM 或 YYYYMM，例如 2026-10")
            reset()
            return
        finish(text, mode_var.get())

    buttons = tk.Frame(frame)
    buttons.pack(pady=(10, 0))
    tk.Button(buttons, text="确定", width=10, command=confirm).pack()

    root.bind("<KeyPress>", reset)
    root.bind("<ButtonPress>", reset)
    root.bind("<Return>", confirm)
    root.bind("<Escape>", lambda event: finish(*resolve()))
    root.protocol("WM_DELETE_WINDOW", lambda: finish(*resolve()))

    root.update_idletasks()
    width, height = root.winfo_width(), root.winfo_height()
    x = (root.winfo_screenwidth() - width) // 2
    y = (root.winfo_screenheight() - height) // 2
    root.geometry(f"+{max(x, 0)}+{max(y, 0)}")

    reset()
    entry.focus_set()
    entry.selection_range(0, tk.END)
    root.mainloop()
    return result["period"], result["mode"]
