# -*- coding: utf-8 -*-
"""启动开屏子进程：在独立进程里运行 Tk，避免与主进程后台线程的 Tk 根窗口冲突。

用法：pythonw _splash.py <状态文件路径>
主进程把启动阶段/日志逐行写入状态文件（仅保留最近若干行，不含时间和级别），
本进程轮询刷新并显示；主进程加载完成后 terminate 本进程。
"""
import sys
import tkinter as tk

STATUS_FILE = sys.argv[1] if len(sys.argv) > 1 else None


def read_lines():
    if not STATUS_FILE:
        return []
    try:
        with open(STATUS_FILE, "r", encoding="utf-8") as fh:
            return [ln for ln in fh.read().splitlines() if ln.strip()]
    except Exception:
        return []


def main():
    root = tk.Tk()
    root.overrideredirect(True)
    root.configure(bg="#0f172a")
    try:
        root.attributes("-alpha", 0.98)
        root.attributes("-topmost", True)
    except Exception:
        pass

    w, h = 400, 270
    sw = root.winfo_screenwidth()
    sh = root.winfo_screenheight()
    root.geometry("%dx%d+%d+%d" % (w, h, (sw - w) // 2, (sh - h) // 2))

    tk.Label(
        root, text="R", bg="#3b82f6", fg="#ffffff",
        font=("Microsoft YaHei UI", 22, "bold"), width=3, height=1,
    ).pack(pady=(26, 8))
    tk.Label(
        root, text="角色状态管理器", bg="#0f172a", fg="#e2e8f0",
        font=("Microsoft YaHei UI", 15, "bold"),
    ).pack()

    # 只显示当前这条状态：一行显示完再切到下一条，避免多行堆叠造成跳动。
    log_label = tk.Label(
        root, text="", bg="#0f172a", fg="#cbd5e1",
        font=("Segoe UI", 9), justify=tk.LEFT, anchor="w",
        wraplength=360, height=2,
    )
    log_label.pack(pady=(14, 0), padx=20, fill="x")

    canvas = tk.Canvas(root, width=220, height=6, bg="#0f172a", highlightthickness=0)
    canvas.pack(pady=(14, 0))
    bar = canvas.create_rectangle(0, 0, 0, 6, fill="#3b82f6", outline="")

    state = {"offset": 0}

    def animate():
        state["offset"] = (state["offset"] + 6) % 260
        x0 = state["offset"] - 40
        canvas.coords(bar, x0, 0, x0 + 40, 6)
        root.after(28, animate)

    # 新消息先入队，再按固定节奏逐行显示：一行显示完只显示下一行。
    pending = []
    seen = [""]

    def poll():
        lines = read_lines()
        if "__CLOSE__" in lines:
            try:
                root.destroy()
            except Exception:
                pass
            return
        latest = lines[-1] if lines else ""
        if latest and latest != seen[0]:
            seen[0] = latest
            pending.append(latest)
        root.after(80, poll)

    def show_next():
        if pending:
            text = pending.pop(0)
            try:
                log_label.config(text=text)
            except Exception:
                pass
        root.after(320, show_next)

    # 安全兜底：主进程异常退出后，开屏最多残留 120 秒即自动关闭。
    root.after(120000, root.destroy)
    animate()
    poll()
    show_next()
    root.mainloop()


if __name__ == "__main__":
    try:
        main()
    except Exception:
        pass
