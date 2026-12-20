import tkinter as tk
from tkinter import ttk, messagebox, filedialog, simpledialog
import sqlite3
import datetime
from datetime import timezone
import logging
import webbrowser
import sys
import os
import json
import calendar
import time
import threading
import re
import math
import subprocess
import shutil
import csv
from abc import ABC, abstractmethod
from contextlib import contextmanager
from typing import Optional, Dict, List, Tuple, Any, Set
import urllib.request
from win32com.client import Dispatch


# 尝试导入坐标测量工具依赖
try:
    import pyautogui
    import pygetwindow as gw
    from PIL import Image, ImageTk, ImageDraw
    COORD_TOOL_AVAILABLE = True
except ImportError:
    COORD_TOOL_AVAILABLE = False

# 尝试导入win32相关模块
try:
    import win32gui
    import win32con
    import win32process
    import win32api
    WIN32_AVAILABLE = True
except ImportError:
    WIN32_AVAILABLE = False


def get_window_client_rect(win):
    """返回窗口客户区（去掉标题栏/边框）在屏幕上的 (left, top, width, height)。

    OCR 区域按客户区归一化后，换分辨率或标题栏高度变化时不会整体偏移。
    取不到客户区时退回整个窗口矩形。
    """
    if win is None:
        return 0, 0, 0, 0
    if WIN32_AVAILABLE:
        hwnd = getattr(win, '_hWnd', 0)
        if hwnd:
            try:
                _, _, cw, ch = win32gui.GetClientRect(hwnd)
                if cw > 2 and ch > 2:
                    sx, sy = win32gui.ClientToScreen(hwnd, (0, 0))
                    return sx, sy, cw, ch
            except Exception:
                pass
    return win.left, win.top, win.width, win.height


GAME_RENDER_ASPECT = 16 / 9


def get_game_render_rect(client_w, client_h, aspect=None):
    """游戏按固定宽高比渲染并居中留黑边，返回渲染区在客户区内的 (x, y, w, h)。

    窗口比例变化时游戏内容不会拉伸，而是居中留黑边；OCR 比例必须以
    渲染区为基准，否则窗口一大一小坐标就整体偏移。
    """
    if client_w <= 0 or client_h <= 0:
        return 0, 0, 0, 0
    aspect = aspect or GAME_RENDER_ASPECT
    if aspect <= 0:
        aspect = GAME_RENDER_ASPECT
    if client_w / client_h > aspect:
        rh = client_h
        rw = int(round(client_h * aspect))
        return (client_w - rw) // 2, 0, rw, rh
    rw = client_w
    rh = int(round(client_w / aspect))
    return 0, (client_h - rh) // 2, rw, rh


def get_window_render_rect(win, aspect=None):
    """返回窗口渲染区在屏幕上的 (left, top, width, height)。"""
    left, top, cw, ch = get_window_client_rect(win)
    rx, ry, rw, rh = get_game_render_rect(cw, ch, aspect)
    return left + rx, top + ry, rw, rh


# EasyOCR 依赖检测（动态导入：打包时不再捆绑 torch/easyocr，体积更小）
EASYOCR_AVAILABLE = False
easyocr = None
try:
    import importlib
    import cv2
    import numpy as np
    if importlib.util.find_spec('easyocr') is not None:
        easyocr = importlib.import_module('easyocr')
        EASYOCR_AVAILABLE = True
except ImportError:
    EASYOCR_AVAILABLE = False

# 全局热键依赖
KEYBOARD_AVAILABLE = False
try:
    import keyboard
    KEYBOARD_AVAILABLE = True
except ImportError:
    KEYBOARD_AVAILABLE = False

# 托盘图标依赖（pystray）
try:
    import pystray
    from PIL import Image, ImageDraw
    TRAY_AVAILABLE = True
except ImportError:
    TRAY_AVAILABLE = False



# ------------------------ 当前程序版本 ------------------------
CURRENT_VERSION = "v5.4"

# ------------------------ 副本日历 URL（仅 Gitee）--------------------
DUNGEON_CONFIG_URL = "https://gitee.com/yiyi12341/fuben-rili/raw/master/dungeon-config.json"



# ------------------------ 依赖检测与自动安装 ------------------------
def check_and_install_dependencies():
    """检测并自动安装缺失的依赖库（仅当以源码运行时）"""
    if getattr(sys, 'frozen', False):
        return True
    dependencies = {
        "pyautogui": "pyautogui",
        "pygetwindow": "pygetwindow",
        "PIL": "pillow",
        "cv2": "opencv-python",
        "numpy": "numpy",
        "onnxruntime": "onnxruntime",
        "keyboard": "keyboard",
    }
    if sys.platform == 'win32':
        dependencies["win32gui"] = "pywin32"
        dependencies["win32con"] = "pywin32"
        dependencies["win32process"] = "pywin32"
        dependencies["win32api"] = "pywin32"
    missing = []
    for module, pkg in dependencies.items():
        try:
            __import__(module)
        except ImportError:
            missing.append(pkg)
    missing = list(set(missing))
    if not missing:
        return True
    root = tk.Tk()
    root.withdraw()
    msg = f"检测到缺少以下依赖库：\n\n{', '.join(missing)}\n\n是否自动安装？"
    if not messagebox.askyesno("缺少依赖", msg, parent=None):
        root.destroy()
        return False
    install_win = tk.Toplevel(root)
    install_win.title("安装依赖")
    install_win.geometry("500x200")
    install_win.resizable(False, False)
    install_win.transient(root)
    install_win.grab_set()
    ttk.Label(install_win, text="正在安装缺失的依赖库，请稍候...", font=('Segoe UI', 12)).pack(pady=20)
    progress = ttk.Progressbar(install_win, mode='determinate', length=400)
    progress.pack(pady=10)
    status_label = ttk.Label(install_win, text="", font=('Segoe UI', 10))
    status_label.pack(pady=5)
    def install_thread():
        total = len(missing)
        for i, pkg in enumerate(missing):
            status_label.config(text=f"正在安装 {pkg} ...")
            progress['value'] = (i / total) * 100
            install_win.update()
            try:
                subprocess.check_call([sys.executable, "-m", "pip", "install", pkg, "--quiet"])
            except Exception as e:
                status_label.config(text=f"安装 {pkg} 失败: {e}")
                install_win.update()
                time.sleep(1)
        progress['value'] = 100
        status_label.config(text="安装完成！请重启程序。")
        install_win.update()
        time.sleep(2)
        install_win.destroy()
        root.destroy()
        sys.exit(0)
    threading.Thread(target=install_thread, daemon=True).start()
    root.mainloop()
    return False

def install_ocr_dependencies():
    """尝试安装 ONNX OCR 所需库"""
    try:
        subprocess.check_call([sys.executable, "-m", "pip", "install", "onnxruntime", "opencv-python", "numpy"])
        messagebox.showinfo("安装成功", "ONNX Runtime 及依赖安装成功。\n提示：还需确保 models 目录下有 ch_PP-OCRv5_rec_mobile.onnx 与 ppocr_keys_v1.txt。")
    except Exception as e:
        messagebox.showerror("安装失败", f"自动安装失败：{e}\n请手动安装：pip install onnxruntime opencv-python numpy")

# ------------------------ 初始化配置 ------------------------
def get_app_data_dir():
    if sys.platform == 'win32':
        base_dir = os.path.expanduser('~\\AppData\\Local\\RoleManager')
    elif sys.platform == 'darwin':
        base_dir = os.path.expanduser('~/Library/Application Support/RoleManager')
    else:
        base_dir = os.path.expanduser('~/.local/share/rolemanager')
    os.makedirs(base_dir, exist_ok=True)
    return base_dir

APP_DATA_DIR = get_app_data_dir()

log_file = os.path.join(APP_DATA_DIR, 'role_manager.log')
logging.basicConfig(
    level=logging.DEBUG,
    format='%(asctime)s - %(levelname)s - %(message)s',
    handlers=[
        logging.FileHandler(log_file, encoding='utf-8'),
        logging.StreamHandler()
    ]
)

# ------------------------ 全局修复函数：禁用所有按钮焦点 ------------------------
def disable_all_buttons_focus(widget):
    """递归禁用 widget 及其所有子控件中所有按钮的键盘焦点"""
    if isinstance(widget, (tk.Button, ttk.Button)):
        try:
            widget.configure(takefocus=False)
        except tk.TclError:
            pass
    for child in widget.winfo_children():
        disable_all_buttons_focus(child)

# ------------------------ 启动画面窗口 ------------------------
class SplashScreen(tk.Toplevel):
    def __init__(self, parent):
        super().__init__(parent)
        self.parent = parent
        self.title("初始化")
        self.geometry("400x200")
        self.resizable(False, False)
        self.transient(parent)
        self.grab_set()
        self.update_idletasks()
        x = (self.winfo_screenwidth() // 2) - (self.winfo_width() // 2)
        y = (self.winfo_screenheight() // 2) - (self.winfo_height() // 2)
        self.geometry(f"+{x}+{y}")
        main_frame = ttk.Frame(self, padding=20)
        main_frame.pack(fill=tk.BOTH, expand=True)
        ttk.Label(main_frame, text="角色状态管理器", font=('Segoe UI', 16, 'bold')).pack(pady=10)
        self.status_label = ttk.Label(main_frame, text="正在初始化...", font=('Segoe UI', 10))
        self.status_label.pack(pady=5)
        self.progress = ttk.Progressbar(main_frame, mode='indeterminate', length=300)
        self.progress.pack(pady=10)
        self.progress.start(10)
    def update_status(self, message):
        self.status_label.config(text=message)
        self.update()
    def close(self):
        self.progress.stop()
        self.destroy()

# ------------------------ 常量定义 ------------------------
class Mode:
    NORMAL = "正常模式"
    REGRESSION = "（7天）卡回归模式"
    REGRESSION_6 = "（6天）卡回归模式"
    PATTERN = "规律回归"
    # 已废弃：仅保留常量以兼容历史数据/代码，不再出现在可选模式列表
    UNFIXED = "不固定卡回归模式"
    BANNED = "封号模式"
    SPROUT = "萌芽计划"
    PURCHASED = "已购"          # 新增
    ALL = [NORMAL, REGRESSION, REGRESSION_6, PATTERN, BANNED, SPROUT, PURCHASED]

# 三种回归模式共用离线15天的基础周期；登录期分别为7天、6天和周周期对齐。
REGRESSION_MODES = (Mode.REGRESSION, Mode.REGRESSION_6, Mode.PATTERN)


def next_weekday_start(value: datetime.datetime, weekday: int) -> datetime.datetime:
    """返回 value 之后（不含当前时刻）指定星期几的 00:00:00。"""
    days = (weekday - value.weekday()) % 7
    candidate = (value + datetime.timedelta(days=days)).replace(
        hour=0, minute=0, second=0, microsecond=0
    )
    if candidate <= value:
        candidate += datetime.timedelta(days=7)
    return candidate


def regression_state_end(mode: str, status: str, start_time: datetime.datetime):
    """计算回归模式某状态的结束时间；规律回归登录期截止下周三 00:00。"""
    if mode not in REGRESSION_MODES:
        return None
    if status == Status.OFFLINE:
        end_time = start_time + datetime.timedelta(days=15)
        if mode == Mode.PATTERN and end_time.weekday() not in (3, 4, 5):
            # 周日至周三到期不能登录，离线时间本身顺延至周四 00:00。
            return next_weekday_start(end_time, 3)
        return end_time
    if status == Status.LOGIN:
        if mode == Mode.PATTERN:
            return next_weekday_start(start_time, 2)  # 下周三 00:00
        days = 6 if mode == Mode.REGRESSION_6 else 7
        return start_time + datetime.timedelta(days=days)
    return None


def get_status_max_days(mode: str, status: str) -> int:
    """变更状态时的可回填天数；规律回归的登录期最长也是周四至下周三共6天。"""
    if status == Status.LOGIN and mode in (Mode.REGRESSION_6, Mode.PATTERN):
        return 6
    return STATUS_MAX_DAYS.get(status, 0)
    
class Status:
    NONE = "无状态"
    OFFLINE = "离线状态"
    # 已废弃：仅保留常量以兼容历史代码，数据在启动时迁移为登录状态
    STANDBY = "待命状态"
    LOGIN = "登录状态"
    BANNED = "封号状态"
    BAN_COUNTDOWN = "封号倒计时"
    SPROUT = "萌芽计划"
    ALL = [NONE, OFFLINE, LOGIN, BANNED, BAN_COUNTDOWN, SPROUT]

STATUS_MAX_DAYS = {
    Status.OFFLINE: 15,
    Status.LOGIN: 7,
    Status.SPROUT: 15,
    Status.BAN_COUNTDOWN: 15,
}

STATUS_COLORS = {
    Status.NONE: ("#f5f5f5", "#333333"),
    Status.OFFLINE: ("#a8c8ff", "#333333"),   # 较深蓝
    Status.STANDBY: ("#fff8e1", "#333333"),
    Status.LOGIN: ("#8cb4ff", "#333333"),     # 较深蓝
    Status.BANNED: ("#ffebee", "#c62828"),
    Status.BAN_COUNTDOWN: ("#fff3cd", "#8a6d3b"),
    Status.SPROUT: ("#e0ffe0", "#333333"),
}
# ------------------------ 会员甄选服配置 ------------------------
VIP_SERVER_NAME = "会员甄选服"  # 固定服务器名称
VIP_ALLOWED_MODES = [Mode.NORMAL, Mode.PURCHASED, Mode.BANNED]
# ------------------------ 文件名清理辅助函数 ------------------------
def sanitize_filename(filename: str) -> str:
    invalid_chars = '<>:"/\\|?*'
    for ch in invalid_chars:
        filename = filename.replace(ch, '_')
    filename = filename.strip('. ')
    return filename or "unknown"

# ------------------------ 日程配置管理器（单例，用于主界面显示，从 Gitee 获取）--------------------
class DungeonCalendarWindow(tk.Toplevel):
    def __init__(self, parent, update_main_callback=None):
        super().__init__(parent)
        self.parent = parent
        self.update_main_callback = update_main_callback
        self.title("副本轮换日历 · ")
        self.geometry("950x750")
        self.minsize(850, 650)
        self.configure(bg="#fef9e8")

        # 每日副本数据
        self.dungeon_list = []
        self.base_date = datetime.date(2026, 6, 1)

        # 周本数据（默认值，会被云端覆盖）
        self.weekly_boss_list = ["迷失乐园", "修道院", "鸳鸯鬼戏", "英雄公园", "深渊禁区", "供电厂"]
        self.weekly_base_date = datetime.date(2026, 5, 31)
        self.weekly_duration_days = 21

        # 联盟数据（默认值，确保不为空且周期有效）
        self.alliance_list = ["荒寂戈壁", "遗迹岛屿", "祸起蛛巢"]
        self.alliance_base_date = datetime.date(2026, 5, 10)
        self.alliance_duration_days = 28  # 4周轮换

        self.selected_markers = []
        self.current_year = 2026
        self.current_month = 6
        self.loading = False

        self._create_widgets()
        self.reload_config()

    # ------------------------- UI 创建 -------------------------
    def _create_widgets(self):
        # 顶部导航栏
        nav_frame = tk.Frame(self, bg="#2c3e2f", height=70)
        nav_frame.pack(fill="x", pady=(0, 0))

        title_label = tk.Label(nav_frame, text="📅 副本轮换日历 ·",
                               font=("微软雅黑", 16, "bold"), fg="#ffefcf", bg="#2c3e2f")
        title_label.pack(side="left", padx=20, pady=15)

        nav_controls = tk.Frame(nav_frame, bg="#2c3e2f")
        nav_controls.pack(side="right", padx=20)
        self.prev_btn = tk.Button(nav_controls, text="◀", command=self.prev_month,
                                  font=("Segoe UI", 12), bg="#ecd67a", width=3)
        self.prev_btn.pack(side="left", padx=3)
        self.month_label = tk.Label(nav_controls, text="", font=("微软雅黑", 14, "bold"),
                                    fg="#ffefcf", bg="#2c3e2f", width=12)
        self.month_label.pack(side="left", padx=10)
        self.next_btn = tk.Button(nav_controls, text="▶", command=self.next_month,
                                  font=("Segoe UI", 12), bg="#ecd67a", width=3)
        self.next_btn.pack(side="left", padx=3)
        self.today_btn = tk.Button(nav_controls, text="🗓️ 今日", command=self.go_today,
                                   font=("微软雅黑", 10), bg="#b87c2e", fg="white", padx=12)
        self.today_btn.pack(side="left", padx=10)

        # 状态栏 + 操作栏
        info_frame = tk.Frame(self, bg="#fff5e4", height=45)
        info_frame.pack(fill="x")
        self.source_label = tk.Label(info_frame, text="📡 配置源：加载中...",
                                     font=("微软雅黑", 9), bg="#fff5e4", fg="#8b764c")
        self.source_label.pack(side="left", padx=15, pady=8)

        btn_frame = tk.Frame(info_frame, bg="#fff5e4")
        btn_frame.pack(side="right", padx=10)
        self.marker_btn = tk.Button(btn_frame, text="🏷️ 标记副本 (多选)", command=self.open_marker_window,
                                    bg="#4f7a3f", fg="white", font=("微软雅黑", 9))
        self.marker_btn.pack(side="left", padx=5)
        self.clear_btn = tk.Button(btn_frame, text="🗑️ 清除所有标记", command=self.clear_all_markers,
                                   bg="#e2d5ba", font=("微软雅黑", 9))
        self.clear_btn.pack(side="left", padx=5)
        self.reload_btn = tk.Button(btn_frame, text="🔄 重新拉取配置", command=self.reload_config,
                                    bg="#f0e9d6", font=("微软雅黑", 9))
        self.reload_btn.pack(side="left", padx=5)

        # 星期栏（周日居左）
        weekday_frame = tk.Frame(self, bg="#f3ebd2")
        weekday_frame.pack(fill="x", padx=20, pady=(10, 5))
        weekdays = ["周日", "周一", "周二", "周三", "周四", "周五", "周六"]
        for i, wd in enumerate(weekdays):
            label = tk.Label(weekday_frame, text=wd, width=10, font=("微软雅黑", 11, "bold"),
                             bg="#f3ebd2", fg="#6b4c2c")
            label.grid(row=0, column=i, sticky="nsew", padx=2)
            weekday_frame.columnconfigure(i, weight=1)

        # 日历容器
        self.calendar_frame = tk.Frame(self, bg="#fef9e8")
        self.calendar_frame.pack(fill="both", expand=True, padx=20, pady=10)

        footer = tk.Label(self, text="✅ 每日副本 + 周本(3周轮换) + 联盟(4周轮换) | 均由 | 多选标记高亮",
                          font=("微软雅黑", 8), bg="#e5d9bd", fg="#3a2c1b", height=2)
        footer.pack(fill="x", side="bottom")

    # ------------------------- 轮换计算函数（增强版）-------------------------
    def get_weekly_boss_for_date(self, target_date):
        if not self.weekly_boss_list:
            return ""
        delta = (target_date - self.weekly_base_date).days
        n = len(self.weekly_boss_list)
        idx = (delta // self.weekly_duration_days) % n
        idx = (idx + n) % n
        return self.weekly_boss_list[idx]

    def get_alliance_for_date(self, target_date):
        """增强版联盟计算：防御空列表、无效周期、索引越界，并支持无限循环"""
        if not self.alliance_list:
            logging.warning("alliance_list 为空，无法获取联盟信息")
            return ""
        try:
            delta = (target_date - self.alliance_base_date).days
            n = len(self.alliance_list)
            duration = self.alliance_duration_days
            if duration <= 0:
                logging.error(f"alliance_duration_days 无效: {duration}，使用默认 28")
                duration = 28
            idx = (delta // duration) % n
            # 防御：确保索引在有效范围内
            idx = max(0, min(idx, n-1))
            result = self.alliance_list[idx]
            logging.debug(f"联盟计算: {target_date} delta={delta} duration={duration} idx={idx} -> {result}")
            return result
        except Exception as e:
            logging.error(f"计算联盟失败: {e}")
            return self.alliance_list[0] if self.alliance_list else ""

    def get_dungeon_index(self, target_date):
        if not self.dungeon_list:
            return -1
        delta = (target_date - self.base_date).days
        idx = delta % len(self.dungeon_list)
        return idx

    # ------------------------- 日历渲染 -------------------------
    def render_calendar(self):
        for widget in self.calendar_frame.winfo_children():
            widget.destroy()

        if not self.dungeon_list:
            empty_label = tk.Label(self.calendar_frame, text="正在加载配置或配置为空，请稍后或点击「重新拉取配置」",
                                   font=("微软雅黑", 12), bg="#fef9e8", fg="#aa8866")
            empty_label.pack(expand=True)
            return

        first_day = datetime.date(self.current_year, self.current_month, 1)
        if self.current_month == 12:
            last_day = datetime.date(self.current_year, 12, 31)
        else:
            last_day = datetime.date(self.current_year, self.current_month + 1, 1) - datetime.timedelta(days=1)
        days_in_month = last_day.day
        today = get_beijing_today()

        first_weekday = (first_day.weekday() + 1) % 7  # 0=周日

        row = 0
        col = first_weekday
        for day in range(1, days_in_month + 1):
            cur_date = datetime.date(self.current_year, self.current_month, day)
            dungeon_idx = self.get_dungeon_index(cur_date)
            dungeon_name = self.dungeon_list[dungeon_idx] if dungeon_idx != -1 else "?"
            weekly_name = self.get_weekly_boss_for_date(cur_date)
            alliance_name = self.get_alliance_for_date(cur_date)

            cell = tk.Frame(self.calendar_frame, bg="#fffbf0", relief="ridge", bd=1, highlightthickness=1)
            cell.grid(row=row, column=col, padx=4, pady=4, sticky="nsew")
            self.calendar_frame.columnconfigure(col, weight=1)
            self.calendar_frame.rowconfigure(row, weight=1)

            # 日期标签
            day_label = tk.Label(cell, text=str(day), font=("微软雅黑", 12, "bold"),
                                 bg="#fffbf0", fg="#4e3a22", anchor="e")
            day_label.pack(fill="x", padx=6, pady=(6, 2))

            # 每日副本标签
            dungeon_label = tk.Label(cell, text=dungeon_name, font=("微软雅黑", 8),
                                     bg="#f5e5cf", fg="#4c3518", relief="flat", padx=4, pady=2)
            dungeon_label.pack(fill="x", padx=6, pady=(0, 2))

            # 周本标签
            weekly_label = None
            if weekly_name:
                weekly_label = tk.Label(cell, text=f"周本：{weekly_name}", font=("微软雅黑", 7),
                                        bg="#fffbf0", fg="#7a5a3a", relief="flat", padx=4, pady=1)
                weekly_label.pack(fill="x", padx=6, pady=(0, 1))

            # 联盟标签
            alliance_label = None
            if alliance_name:
                alliance_label = tk.Label(cell, text=f"联盟：{alliance_name}", font=("微软雅黑", 7),
                                          bg="#fffbf0", fg="#9b6e4e", relief="flat", padx=4, pady=1)
                alliance_label.pack(fill="x", padx=6, pady=(0, 4))

            # 默认背景色
            default_bg = "#fffbf0"
            default_dungeon_bg = "#f5e5cf"

            cell.configure(bg=default_bg, highlightbackground="#f3e5c9", highlightthickness=1)
            day_label.configure(bg=default_bg)
            dungeon_label.configure(bg=default_dungeon_bg)
            if weekly_label:
                weekly_label.configure(bg=default_bg)
            if alliance_label:
                alliance_label.configure(bg=default_bg)

            # 今日高亮（优先级低于标记）
            if cur_date == today:
                today_bg = "#ffefbf"
                cell.configure(bg=today_bg, highlightbackground="#e5a137", highlightthickness=2)
                day_label.configure(bg=today_bg)
                dungeon_label.configure(bg=today_bg)
                if weekly_label:
                    weekly_label.configure(bg=today_bg)
                if alliance_label:
                    alliance_label.configure(bg=today_bg)

            # 标记高亮（覆盖今日或默认）
            if dungeon_idx != -1 and self.selected_markers and self.selected_markers[dungeon_idx]:
                marker_color = MARKER_COLORS[dungeon_idx % len(MARKER_COLORS)]
                cell.configure(bg=marker_color, highlightbackground="#7bb85a", highlightthickness=2)
                day_label.configure(bg=marker_color)
                dungeon_label.configure(bg=marker_color)
                if weekly_label:
                    weekly_label.configure(bg=marker_color)
                if alliance_label:
                    alliance_label.configure(bg=marker_color)

            cell.grid_propagate(False)
            cell.configure(width=110, height=105)

            col += 1
            if col > 6:
                col = 0
                row += 1

        self.month_label.config(text=f"{self.current_year}年{self.current_month}月")

    # ------------------------- 月份控制 -------------------------
    def prev_month(self):
        if self.loading:
            return
        if self.current_month == 1:
            self.current_year -= 1
            self.current_month = 12
        else:
            self.current_month -= 1
        self.render_calendar()

    def next_month(self):
        if self.loading:
            return
        if self.current_month == 12:
            self.current_year += 1
            self.current_month = 1
        else:
            self.current_month += 1
        self.render_calendar()

    def go_today(self):
        if self.loading:
            return
        today = get_beijing_today()
        self.current_year = today.year
        self.current_month = today.month
        self.render_calendar()

    # ------------------------- 标记管理 -------------------------
    def open_marker_window(self):
        if not self.dungeon_list:
            messagebox.showinfo("提示", "副本列表尚未加载，请稍后重试")
            return

        original_markers = self.selected_markers.copy()

        win = tk.Toplevel(self)
        win.title("多选标记副本 - 实时预览")
        win.geometry("500x500")
        win.configure(bg="#fffcf0")
        win.transient(self)
        win.grab_set()

        win.grid_rowconfigure(0, weight=0)
        win.grid_rowconfigure(1, weight=1)
        win.grid_rowconfigure(2, weight=0)
        win.grid_columnconfigure(0, weight=1)

        info_label = tk.Label(win, text="勾选需要高亮的副本，点击「确认标记」预览，完成后点击「确认并关闭」",
                              font=("微软雅黑", 9), bg="#fffcf0", fg="#7a5a3a", wraplength=460)
        info_label.grid(row=0, column=0, pady=(10, 5), padx=10, sticky="ew")

        canvas_frame = tk.Frame(win, bg="#fffcf0")
        canvas_frame.grid(row=1, column=0, sticky="nsew", padx=10, pady=5)
        canvas_frame.grid_rowconfigure(0, weight=1)
        canvas_frame.grid_columnconfigure(0, weight=1)

        canvas = tk.Canvas(canvas_frame, bg="#fffcf0", highlightthickness=0)
        scrollbar = tk.Scrollbar(canvas_frame, orient="vertical", command=canvas.yview)
        scrollable_frame = tk.Frame(canvas, bg="#fffcf0")
        scrollable_frame.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)

        canvas.grid(row=0, column=0, sticky="nsew")
        scrollbar.grid(row=0, column=1, sticky="ns")

        vars = []
        for idx, name in enumerate(self.dungeon_list):
            var = tk.BooleanVar(value=self.selected_markers[idx] if idx < len(self.selected_markers) else False)
            vars.append(var)
            cb = tk.Checkbutton(scrollable_frame, text=name, variable=var,
                                font=("微软雅黑", 10), bg="#fffcf0", anchor="w")
            cb.pack(fill="x", padx=10, pady=3)

        btn_frame = tk.Frame(win, bg="#fffcf0", height=50)
        btn_frame.grid(row=2, column=0, sticky="ew", pady=15, padx=20)
        btn_frame.grid_propagate(False)

        tk.Button(btn_frame, text="全不选", command=lambda: self._clear_all_checkboxes(vars, info_label),
                  bg="#e2d5ba", font=("微软雅黑", 9), width=10).pack(side="left", padx=5)

        right_btns = tk.Frame(btn_frame, bg="#fffcf0")
        right_btns.pack(side="right")

        tk.Button(right_btns, text="✅ 确认标记 (预览)",
                  command=lambda: self._apply_preview(vars, info_label),
                  bg="#6a9c5a", fg="white", font=("微软雅黑", 9), width=14).pack(side="left", padx=5)

        tk.Button(right_btns, text="💾 确认并关闭",
                  command=lambda: self._confirm_and_close(win, vars),
                  bg="#4f7a3f", fg="white", font=("微软雅黑", 9), width=12).pack(side="left", padx=5)

        tk.Button(right_btns, text="取消",
                  command=lambda: self._cancel_markers(win, original_markers),
                  bg="#c9b68b", font=("微软雅黑", 9), width=8).pack(side="left", padx=5)

    def _clear_all_checkboxes(self, vars, info_label):
        for var in vars:
            var.set(False)
        info_label.config(text="已全不选，点击「确认标记」后生效", fg="#b87c2e")
        self.after(1500, lambda: info_label.config(text="勾选需要高亮的副本，点击「确认标记」预览，完成后点击「确认并关闭」", fg="#7a5a3a"))

    def _apply_preview(self, vars, info_label):
        for idx, var in enumerate(vars):
            if idx < len(self.selected_markers):
                self.selected_markers[idx] = var.get()
        self.render_calendar()
        info_label.config(text="✅ 已应用标记高亮，可继续调整", fg="#4f7a3f")
        self.after(1500, lambda: info_label.config(text="勾选需要高亮的副本，点击「确认标记」预览，完成后点击「确认并关闭」", fg="#7a5a3a"))

    def _confirm_and_close(self, win, vars):
        for idx, var in enumerate(vars):
            if idx < len(self.selected_markers):
                self.selected_markers[idx] = var.get()
        self.render_calendar()
        win.destroy()

    def _cancel_markers(self, win, original_markers):
        for i in range(len(original_markers)):
            if i < len(self.selected_markers):
                self.selected_markers[i] = original_markers[i]
        self.render_calendar()
        win.destroy()

    def clear_all_markers(self):
        for i in range(len(self.selected_markers)):
            self.selected_markers[i] = False
        self.render_calendar()
        messagebox.showinfo("提示", "所有标记已清除")

    # ------------------------- 配置加载 -------------------------
    def reload_config(self):
        if self.loading:
            return
        self.loading = True
        self.source_label.config(text="📡 正在从 Gitee 拉取配置...", fg="#b87e2e")
        self.marker_btn.config(state="disabled")
        self.clear_btn.config(state="disabled")
        self.reload_btn.config(state="disabled")

        def fetch_task():
            success = self._fetch_config_sync()
            self.after(0, lambda: self._on_config_loaded(success))

        threading.Thread(target=fetch_task, daemon=True).start()

    def _fetch_config_sync(self):
        try:
            import requests
            resp = requests.get(DUNGEON_CONFIG_URL, timeout=8, headers={"User-Agent": "Mozilla/5.0"})
            if resp.status_code != 200:
                return False
            data = resp.json()

            # 1) 解析每日副本
            if "dungeonSequence" in data and isinstance(data["dungeonSequence"], list):
                new_list = data["dungeonSequence"]
                if new_list:
                    self.dungeon_list = new_list
                else:
                    return False
                if "baseDate" in data:
                    try:
                        self.base_date = datetime.datetime.strptime(data["baseDate"], "%Y-%m-%d").date()
                    except:
                        pass
            else:
                return False

            # 2) 解析周本配置
            if "weeklySequence" in data and isinstance(data["weeklySequence"], list) and data["weeklySequence"]:
                self.weekly_boss_list = data["weeklySequence"]
            if "weeklyBaseDate" in data:
                try:
                    self.weekly_base_date = datetime.datetime.strptime(data["weeklyBaseDate"], "%Y-%m-%d").date()
                except:
                    pass
            if "weeklyDurationDays" in data:
                try:
                    self.weekly_duration_days = int(data["weeklyDurationDays"])
                except:
                    pass

            # 3) 解析联盟配置（防御：如果缺失或无效，保留默认值）
            if "allianceSequence" in data and isinstance(data["allianceSequence"], list) and data["allianceSequence"]:
                self.alliance_list = data["allianceSequence"]
            if "allianceBaseDate" in data:
                try:
                    self.alliance_base_date = datetime.datetime.strptime(data["allianceBaseDate"], "%Y-%m-%d").date()
                except:
                    pass
            if "allianceDurationDays" in data:
                try:
                    duration = int(data["allianceDurationDays"])
                    if duration > 0:
                        self.alliance_duration_days = duration
                    else:
                        logging.warning(f"联盟周期天数无效: {duration}，使用默认28")
                except:
                    pass

            return True
        except Exception as e:
            logging.error(f"拉取配置失败: {e}")
            return False

    def _on_config_loaded(self, success):
        self.loading = False
        self.marker_btn.config(state="normal")
        self.clear_btn.config(state="normal")
        self.reload_btn.config(state="normal")
        if success:
            self.selected_markers = [False] * len(self.dungeon_list)
            self.source_label.config(text=f"✅ 配置源：Gitee | 每日副本 {len(self.dungeon_list)} 个 | 周本+联盟云端控制", fg="#4f7a3f")
            # 通知主界面刷新顶部信息
            if self.update_main_callback:
                self.update_main_callback()
        else:
            self.source_label.config(text="⚠️ 配置加载失败，使用本地默认副本/周本/联盟配置", fg="#b85c00")
            if not self.dungeon_list:
                self.dungeon_list = ["默认副本1", "默认副本2"]
                self.selected_markers = [False] * len(self.dungeon_list)

        # ====== 新增：自动跳转到今日 ======
        today = get_beijing_today()
        self.current_year = today.year
        self.current_month = today.month
        self.render_calendar()

# ------------------------ 游戏窗口标题解析 ------------------------
def parse_game_window_title(title: str):
    """解析游戏窗口标题，返回 (角色名, 服务器, 场景名)；无法解析时返回 (None, None, None)。

    标题固定为两种模板（结尾都是「明日之后」）：
        角色名--场景名称--服务器--明日之后        （双减号模板）
        角色名-场景名称-服务器-明日之后           （单减号模板）

    处理方式：先认「明日之后」，由它前面是 '--' 还是 '-' 判定模板；
    再用该模板的分隔符从右往左固定切两刀（最后一刀取服务器，往前一刀取场景），
    剩下整段就是角色名——多出来的减号（属于角色名末尾）会自然保留。
    """
    if not title or "明日之后" not in title:
        return None, None, None

    head = title[:title.rfind("明日之后")].rstrip()
    # 由结尾分隔符判定当前是哪种模板
    if head.endswith("--"):
        sep = "--"
    elif head.endswith("-"):
        sep = "-"
    else:
        return None, None, None

    body = head[: -len(sep)].rstrip()

    # 最后一刀：服务器
    pos_server = body.rfind(sep)
    if pos_server < 0:
        return None, None, None
    server = body[pos_server + len(sep):].strip()

    # 往前一刀：场景
    body2 = body[:pos_server]
    pos_scene = body2.rfind(sep)
    if pos_scene < 0:
        return None, None, None
    scene = body2[pos_scene + len(sep):].strip()

    # 剩下整段=角色名（末尾多余的减号原样保留）
    role = body2[:pos_scene].strip()

    if not role or not server:
        return None, None, None
    return role, server, scene


# ------------------------ 数据库管理 ------------------------
class DatabaseManager:
    def __init__(self, db_name: str = None):
        if db_name is None:
            db_name = os.path.join(APP_DATA_DIR, 'game_roles_v3.db')
        self.db_name = os.path.abspath(db_name)
        self._init_db()
        self._ensure_trade_tables()
        self._upgrade_trade_tables()
        self._ensure_server_meta_table()

    def ensure_server_groups_table(self, conn=None):
        def _do_ensure(c):
            try:
                c.execute("SELECT 1 FROM server_groups LIMIT 1")
            except sqlite3.OperationalError:
                c.execute('''CREATE TABLE IF NOT EXISTS server_groups (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    group_name TEXT NOT NULL,
                    server TEXT NOT NULL,
                    group_type TEXT DEFAULT 'classic',
                    UNIQUE(group_name, server)
                )''')
                c.execute("CREATE INDEX IF NOT EXISTS idx_server_groups_server ON server_groups(server)")
                logging.info("已创建 server_groups 表（含 group_type）")
                return
            cursor = c.execute("PRAGMA table_info(server_groups)")
            columns = [col[1] for col in cursor.fetchall()]
            if 'group_type' not in columns:
                c.execute("ALTER TABLE server_groups ADD COLUMN group_type TEXT DEFAULT 'classic'")
                logging.info("已为 server_groups 表添加 group_type 字段")
        if conn is not None:
            _do_ensure(conn)
        else:
            with self._get_connection() as c:
                _do_ensure(c)

    def _init_db(self) -> None:
        with self._get_connection() as conn:
            conn.execute('''CREATE TABLE IF NOT EXISTS today_login
                        (id INTEGER PRIMARY KEY AUTOINCREMENT,
                        name TEXT NOT NULL,
                        server TEXT NOT NULL,
                        last_login_time TEXT NOT NULL,
                        login_date TEXT NOT NULL,
                        UNIQUE(name, server))''')
            conn.execute('''CREATE TABLE IF NOT EXISTS login_history
                        (id INTEGER PRIMARY KEY AUTOINCREMENT,
                        name TEXT NOT NULL,
                        server TEXT NOT NULL,
                        login_date TEXT NOT NULL,
                        last_login_time TEXT NOT NULL,
                        UNIQUE(name, server, login_date))''')
            conn.execute("CREATE INDEX IF NOT EXISTS idx_login_history_date ON login_history(login_date)")
            conn.execute('''CREATE TABLE IF NOT EXISTS roles
                        (id INTEGER PRIMARY KEY AUTOINCREMENT,
                        name TEXT NOT NULL,
                        mode TEXT NOT NULL,
                        status TEXT NOT NULL,
                        start_time TEXT,
                        is_group INTEGER DEFAULT 0,
                        parent_group_id INTEGER DEFAULT 0,
                        trade_banned INTEGER DEFAULT 0,
                        sprout_used INTEGER DEFAULT 0,
                        trade_banned_time TEXT,
                        gold INTEGER DEFAULT 0,
                        weekly_score INTEGER DEFAULT 0,
                        server TEXT DEFAULT '',
                        original_name TEXT DEFAULT '',
                        weekly_limit INTEGER DEFAULT 600,
                        weekly_raid_completed INTEGER DEFAULT 0,
                        alliance_completed INTEGER DEFAULT 0,
                        remark TEXT DEFAULT '',
                        iron_hand_completed INTEGER DEFAULT 0,
                        mentor TEXT DEFAULT '',
                        manor_level INTEGER DEFAULT 0,
                        daily_completed INTEGER DEFAULT 0,
                        vip_package INTEGER DEFAULT 0,
                        vip_expire TEXT)''')
            cursor = conn.execute("PRAGMA table_info(roles)")
            columns = [col[1] for col in cursor.fetchall()]

            # 字段类型与默认值定义（新增删号相关字段）
            field_defs = {
                'weekly_limit': ('INTEGER', '600'),
                'weekly_raid_completed': ('INTEGER', '0'),
                'alliance_completed': ('INTEGER', '0'),
                'remark': ('TEXT', "''"),
                'iron_hand_completed': ('INTEGER', '0'),
                'mentor': ('TEXT', "''"),
                'manor_level': ('INTEGER', '0'),
                'daily_completed': ('INTEGER', '0'),
                'vip_package': ('INTEGER', '0'),
                'vip_expire': ('TEXT', 'NULL'),
                'snapshot_gold': ('INTEGER', '0'),
                'order_index': ('INTEGER', '0'),
                # 萌芽计划进度（当前阶段序号 0-4）与已勾选任务（JSON 数组字符串）
                'sprout_progress': ('INTEGER', '0'),
                'sprout_tasks': ('TEXT', "''"),
                # ========== 新增：删号相关字段 ==========
                'delete_start_time': ('TEXT', 'NULL'),
                'delete_days': ('INTEGER', '15'),
                'delete_completed': ('INTEGER', '0'),
            }
            for field, (typ, default) in field_defs.items():
                if field not in columns:
                    if default == 'NULL':
                        conn.execute(f"ALTER TABLE roles ADD COLUMN {field} {typ}")
                    else:
                        conn.execute(f"ALTER TABLE roles ADD COLUMN {field} {typ} DEFAULT {default}")
                    logging.info(f"已添加缺失字段 {field}")

            conn.execute('''CREATE TABLE IF NOT EXISTS gold_history
                        (id INTEGER PRIMARY KEY AUTOINCREMENT,
                        role_id INTEGER NOT NULL,
                        gold INTEGER NOT NULL,
                        record_date TEXT NOT NULL,
                        FOREIGN KEY(role_id) REFERENCES roles(id))''')
            conn.execute("CREATE INDEX IF NOT EXISTS idx_gold_history_date ON gold_history(record_date)")

            cur = conn.execute("SELECT COUNT(*) FROM sqlite_master WHERE type='table' AND name='roles_old'")
            if cur.fetchone()[0] > 0:
                conn.execute('''
                    INSERT OR IGNORE INTO roles (name, mode, status, start_time, is_group, parent_group_id, 
                                                trade_banned, sprout_used, trade_banned_time, gold, weekly_score, server, original_name, weekly_limit,
                                                weekly_raid_completed, alliance_completed, remark, iron_hand_completed, mentor, manor_level,
                                                daily_completed, vip_package, vip_expire)
                    SELECT name, mode, status, start_time, is_group, parent_group_id,
                        trade_banned, sprout_used, trade_banned_time, gold, weekly_score, server, original_name, 600, 0, 0, '', 0, '', 0, 0, 0, NULL
                    FROM roles_old
                ''')
                conn.execute("DROP TABLE roles_old")

            conn.execute("CREATE INDEX IF NOT EXISTS idx_status ON roles(status)")
            conn.execute("CREATE INDEX IF NOT EXISTS idx_name ON roles(name)")
            conn.execute("CREATE INDEX IF NOT EXISTS idx_group ON roles(is_group, parent_group_id)")
            conn.execute("CREATE INDEX IF NOT EXISTS idx_login_date ON today_login(login_date)")

            conn.execute('''CREATE TABLE IF NOT EXISTS last_reset
                        (id INTEGER PRIMARY KEY, last_reset_time TEXT)''')
            cur = conn.execute("SELECT last_reset_time FROM last_reset WHERE id=1")
            if not cur.fetchone():
                conn.execute("INSERT INTO last_reset (id, last_reset_time) VALUES (1, '2026-01-01 00:00:00')")

            conn.execute('''CREATE TABLE IF NOT EXISTS weekly_task_reset
                        (id INTEGER PRIMARY KEY, last_reset_time TEXT)''')
            cur = conn.execute("SELECT last_reset_time FROM weekly_task_reset WHERE id=1")
            if not cur.fetchone():
                conn.execute("INSERT INTO weekly_task_reset (id, last_reset_time) VALUES (1, '2026-01-01 00:00:00')")

            conn.execute('''CREATE TABLE IF NOT EXISTS version
                        (id INTEGER PRIMARY KEY, version INTEGER)''')
            cur = conn.execute("SELECT version FROM version WHERE id=1")
            if not cur.fetchone():
                conn.execute("INSERT INTO version (id, version) VALUES (1, 2)")

            self.ensure_server_groups_table(conn)
            self._ensure_server_rates_table(conn)

            conn.execute('''CREATE TABLE IF NOT EXISTS trade_selected_roles (
                role_id INTEGER PRIMARY KEY,
                added_time TEXT DEFAULT CURRENT_TIMESTAMP,
                equip_announce INTEGER DEFAULT 0,
                normal_buy INTEGER DEFAULT 0,
                FOREIGN KEY(role_id) REFERENCES roles(id)
            )''')
            conn.execute('''CREATE TABLE IF NOT EXISTS trade_items (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                role_id INTEGER NOT NULL,
                item_name TEXT NOT NULL,
                price INTEGER NOT NULL,
                quantity INTEGER NOT NULL,
                total_price INTEGER,
                shelf_time TEXT,
                expire_time TEXT,
                status TEXT DEFAULT 'selling',
                note TEXT,
                item_type TEXT DEFAULT 'normal',
                announce_end_time TEXT,
                announce_reminded INTEGER DEFAULT 0,
                buy_reminded INTEGER DEFAULT 0,
                FOREIGN KEY(role_id) REFERENCES roles(id)
            )''')
            conn.execute("CREATE INDEX IF NOT EXISTS idx_trade_items_role ON trade_items(role_id)")
            self._ensure_server_meta_table(conn)

    def _ensure_server_rates_table(self, conn=None):
        if conn is None:
            with self._get_connection() as c:
                c.execute('''CREATE TABLE IF NOT EXISTS server_rates (
                    server TEXT PRIMARY KEY,
                    rate REAL NOT NULL,
                    update_time TEXT
                )''')
                c.execute("CREATE INDEX IF NOT EXISTS idx_server_rates ON server_rates(server)")
        else:
            conn.execute('''CREATE TABLE IF NOT EXISTS server_rates (
                server TEXT PRIMARY KEY,
                rate REAL NOT NULL,
                update_time TEXT
            )''')
            conn.execute("CREATE INDEX IF NOT EXISTS idx_server_rates ON server_rates(server)")

    def _ensure_server_meta_table(self, conn=None):
        if conn is None:
            with self._get_connection() as c:
                c.execute('''CREATE TABLE IF NOT EXISTS server_meta (
                    server TEXT PRIMARY KEY,
                    is_coop INTEGER DEFAULT 0,
                    remark TEXT,
                    update_time TEXT
                )''')
        else:
            conn.execute('''CREATE TABLE IF NOT EXISTS server_meta (
                server TEXT PRIMARY KEY,
                is_coop INTEGER DEFAULT 0,
                remark TEXT,
                update_time TEXT
            )''')

    def _ensure_trade_tables(self) -> None:
        with self._get_connection() as conn:
            conn.execute('''CREATE TABLE IF NOT EXISTS trade_selected_roles (
                role_id INTEGER PRIMARY KEY,
                added_time TEXT DEFAULT CURRENT_TIMESTAMP,
                equip_announce INTEGER DEFAULT 0,
                normal_buy INTEGER DEFAULT 0,
                FOREIGN KEY(role_id) REFERENCES roles(id)
            )''')
            conn.execute('''CREATE TABLE IF NOT EXISTS trade_items (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                role_id INTEGER NOT NULL,
                item_name TEXT NOT NULL,
                price INTEGER NOT NULL,
                quantity INTEGER NOT NULL,
                total_price INTEGER,
                shelf_time TEXT,
                expire_time TEXT,
                status TEXT DEFAULT 'selling',
                note TEXT,
                item_type TEXT DEFAULT 'normal',
                announce_end_time TEXT,
                announce_reminded INTEGER DEFAULT 0,
                buy_reminded INTEGER DEFAULT 0,
                FOREIGN KEY(role_id) REFERENCES roles(id)
            )''')
            conn.execute("CREATE INDEX IF NOT EXISTS idx_trade_items_role ON trade_items(role_id)")
            conn.execute("CREATE INDEX IF NOT EXISTS idx_trade_items_expire ON trade_items(expire_time)")
            conn.execute("CREATE INDEX IF NOT EXISTS idx_trade_items_announce ON trade_items(announce_end_time)")

    def _upgrade_trade_tables(self) -> None:
        with self._get_connection() as conn:
            cursor = conn.execute("PRAGMA table_info(trade_items)")
            columns = [col[1] for col in cursor.fetchall()]
            if 'item_type' not in columns:
                conn.execute("ALTER TABLE trade_items ADD COLUMN item_type TEXT DEFAULT 'normal'")
            if 'announce_end_time' not in columns:
                conn.execute("ALTER TABLE trade_items ADD COLUMN announce_end_time TEXT")
            if 'announce_reminded' not in columns:
                conn.execute("ALTER TABLE trade_items ADD COLUMN announce_reminded INTEGER DEFAULT 0")
            if 'buy_reminded' not in columns:
                conn.execute("ALTER TABLE trade_items ADD COLUMN buy_reminded INTEGER DEFAULT 0")
            cursor = conn.execute("PRAGMA table_info(trade_selected_roles)")
            cols = [c[1] for c in cursor.fetchall()]
            if 'equip_announce' not in cols:
                conn.execute("ALTER TABLE trade_selected_roles ADD COLUMN equip_announce INTEGER DEFAULT 0")
            if 'normal_buy' not in cols:
                conn.execute("ALTER TABLE trade_selected_roles ADD COLUMN normal_buy INTEGER DEFAULT 0")
            conn.execute("CREATE INDEX IF NOT EXISTS idx_trade_items_expire ON trade_items(expire_time)")
            conn.execute("CREATE INDEX IF NOT EXISTS idx_trade_items_announce ON trade_items(announce_end_time)")

    @contextmanager
    def _get_connection(self) -> sqlite3.Connection:
        conn = sqlite3.connect(self.db_name)
        try:
            yield conn
        except sqlite3.Error as e:
            logging.error(f"数据库错误: {e}")
            raise
        finally:
            conn.close()

    def execute(self, query: str, params: Tuple = ()) -> None:
        with self._get_connection() as conn:
            conn.execute(query, params)
            conn.commit()

    def fetch_all(self, query: str, params: Tuple = ()) -> List[Tuple]:
        with self._get_connection() as conn:
            cursor = conn.cursor()
            cursor.execute(query, params)
            return cursor.fetchall()

    def fetch_one(self, query: str, params: Tuple = ()) -> Optional[Tuple]:
        with self._get_connection() as conn:
            cursor = conn.cursor()
            cursor.execute(query, params)
            return cursor.fetchone()

    def get_role_by_original_server(self, original_name: str, server: str) -> Optional[Tuple]:
        return self.fetch_one("SELECT * FROM roles WHERE original_name=? AND server=?", (original_name, server))

    def insert_or_update_role(self, data: Dict[str, Any]) -> Optional[int]:
        # 更新 columns 列表，包含新增的删号字段
        columns = ['name', 'mode', 'status', 'start_time', 'is_group', 'parent_group_id',
                   'trade_banned', 'sprout_used', 'trade_banned_time', 'gold', 'weekly_score',
                   'server', 'original_name', 'weekly_limit', 'weekly_raid_completed',
                   'alliance_completed', 'remark', 'iron_hand_completed', 'mentor', 'manor_level',
                   'daily_completed', 'vip_package', 'vip_expire', 'snapshot_gold',
                   'delete_start_time', 'delete_days', 'delete_completed']  # 新增
        placeholders = ','.join(['?'] * len(columns))
        query = f"INSERT OR REPLACE INTO roles ({','.join(columns)}) VALUES ({placeholders})"
        params = [data.get(col, None) for col in columns]
        self.execute(query, tuple(params))
        row = self.fetch_one("SELECT id FROM roles WHERE original_name=? AND server=?", (data['original_name'], data['server']))
        return row[0] if row else None

    def clean_expired_trade_banned(self) -> int:
        now = datetime.datetime.now()
        expire_time = now - datetime.timedelta(days=3)
        expire_str = expire_time.strftime('%Y-%m-%d %H:%M:%S')
        try:
            with self._get_connection() as conn:
                rows = conn.execute(
                    "SELECT id FROM roles WHERE trade_banned=1 AND trade_banned_time IS NOT NULL AND trade_banned_time <= ?",
                    (expire_str,)
                ).fetchall()
                if not rows:
                    return 0
                ids = [row[0] for row in rows]
                placeholders = ','.join('?' * len(ids))
                conn.execute(
                    f"UPDATE roles SET trade_banned=0, trade_banned_time=NULL WHERE id IN ({placeholders})",
                    ids
                )
                conn.commit()
                return len(ids)
        except Exception as e:
            logging.error(f"清理过期封交易标记失败: {e}")
            return 0

    def reset_weekly_scores(self) -> bool:
        now = datetime.datetime.now()
        row = self.fetch_one("SELECT last_reset_time FROM last_reset WHERE id=1")
        if not row:
            return False
        last_reset = datetime.datetime.strptime(row[0], '%Y-%m-%d %H:%M:%S')
        if (now - last_reset).days >= 7:
            try:
                with self._get_connection() as conn:
                    conn.execute("UPDATE roles SET weekly_score=0")
                    conn.execute("UPDATE last_reset SET last_reset_time=? WHERE id=1", (now.strftime('%Y-%m-%d %H:%M:%S'),))
                    conn.commit()
                logging.info(f"周积分已重置，上次重置时间: {last_reset}, 当前时间: {now}")
                return True
            except Exception as e:
                logging.error(f"重置周积分失败: {e}")
                return False
        return False

    def update_today_login(self, name: str, server: str) -> None:
        now = datetime.datetime.now()
        today = now.date().isoformat()
        now_str = now.strftime('%Y-%m-%d %H:%M:%S')
        try:
            self.execute("DELETE FROM today_login WHERE login_date != ?", (today,))
            self.execute(
                "INSERT OR REPLACE INTO today_login (name, server, last_login_time, login_date) VALUES (?, ?, ?, ?)",
                (name, server, now_str, today)
            )
            self._record_login_history(name, server, today, now_str)
        except sqlite3.OperationalError as e:
            if "no such table" in str(e):
                with self._get_connection() as conn:
                    conn.execute('''CREATE TABLE IF NOT EXISTS today_login
                                 (id INTEGER PRIMARY KEY AUTOINCREMENT,
                                 name TEXT NOT NULL,
                                 server TEXT NOT NULL,
                                 last_login_time TEXT NOT NULL,
                                 login_date TEXT NOT NULL,
                                 UNIQUE(name, server))''')
                self.execute("DELETE FROM today_login WHERE login_date != ?", (today,))
                self.execute(
                    "INSERT OR REPLACE INTO today_login (name, server, last_login_time, login_date) VALUES (?, ?, ?, ?)",
                    (name, server, now_str, today)
                )
                self._record_login_history(name, server, today, now_str)
            else:
                logging.error(f"更新今日上线记录失败: {e}")

    def _record_login_history(self, name: str, server: str, login_date: str, login_time: str) -> None:
        """写入登录历史（按 角色+服务器+日期 去重，保留最后一次在线时间）"""
        sql = ("INSERT OR REPLACE INTO login_history "
               "(name, server, login_date, last_login_time) VALUES (?, ?, ?, ?)")
        args = (name, server, login_date, login_time)
        try:
            self.execute(sql, args)
        except sqlite3.OperationalError as e:
            if "no such table" not in str(e):
                logging.error(f"记录登录历史失败: {e}")
                return
            try:
                with self._get_connection() as conn:
                    conn.execute('''CREATE TABLE IF NOT EXISTS login_history
                                 (id INTEGER PRIMARY KEY AUTOINCREMENT,
                                 name TEXT NOT NULL,
                                 server TEXT NOT NULL,
                                 login_date TEXT NOT NULL,
                                 last_login_time TEXT NOT NULL,
                                 UNIQUE(name, server, login_date))''')
                    conn.execute("CREATE INDEX IF NOT EXISTS idx_login_history_date ON login_history(login_date)")
                self.execute(sql, args)
            except Exception as ex:
                logging.error(f"记录登录历史失败: {ex}")

    def get_login_history(self, date_str: str) -> List[Tuple[str, str, str]]:
        """获取指定日期的登录历史（角色名, 服务器, 最后在线时间）"""
        try:
            return self.fetch_all(
                "SELECT name, server, last_login_time FROM login_history "
                "WHERE login_date = ? AND COALESCE(server, '') NOT IN ('明日之后', '未知', '未知服务器') "
                "ORDER BY last_login_time DESC",
                (date_str,)
            )
        except sqlite3.OperationalError:
            return []

    def get_login_history_counts(self, start_date: str, end_date: str) -> Dict[str, int]:
        """获取日期区间内每天的登录人数"""
        try:
            rows = self.fetch_all(
                "SELECT login_date, COUNT(*) FROM login_history "
                "WHERE login_date BETWEEN ? AND ? "
                "AND COALESCE(server, '') NOT IN ('明日之后', '未知', '未知服务器') "
                "GROUP BY login_date",
                (start_date, end_date)
            )
        except sqlite3.OperationalError:
            return {}
        return {str(d): int(c) for d, c in rows}

    def get_today_login_list(self) -> List[Tuple[str, str, str]]:
        today = datetime.date.today().isoformat()
        try:
            rows = self.fetch_all(
                "SELECT name, server, last_login_time FROM today_login WHERE login_date=? "
                "AND COALESCE(server, '') NOT IN ('明日之后', '未知', '未知服务器') "
                "ORDER BY last_login_time DESC",
                (today,)
            )
            return rows
        except sqlite3.OperationalError as e:
            if "no such table" in str(e):
                with self._get_connection() as conn:
                    conn.execute('''CREATE TABLE IF NOT EXISTS today_login
                                 (id INTEGER PRIMARY KEY AUTOINCREMENT,
                                 name TEXT NOT NULL,
                                 server TEXT NOT NULL,
                                 last_login_time TEXT NOT NULL,
                                 login_date TEXT NOT NULL,
                                 UNIQUE(name, server))''')
                rows = self.fetch_all(
                    "SELECT name, server, last_login_time FROM today_login WHERE login_date=? "
                    "AND COALESCE(server, '') NOT IN ('明日之后', '未知', '未知服务器') "
                    "ORDER BY last_login_time DESC",
                    (today,)
                )
                return rows
            else:
                logging.error(f"获取今日上线列表失败: {e}")
                return []

    def clear_today_login(self) -> None:
        self.execute("DELETE FROM today_login")

    def record_daily_gold_snapshot(self):
        """每日快照：冻结“前一天”的金条（按前一天日期写入），保证历史流水不再变动。

        在零点（新的一天开始）调用时，当前金条即为前一天的收盘金条；写入前一天日期后，
        流水日历中前一天的变化量就被固定，不会再随当天金条波动而减少。
        当天的流水仍由当前金条实时计算。
        """
        yesterday = (datetime.date.today() - datetime.timedelta(days=1)).isoformat()
        roles = self.fetch_all("SELECT id, gold FROM roles WHERE is_group=0")
        for rid, gold in roles:
            # upsert：同一天只保留一条，避免重复插入导致历史漂移
            self.execute("DELETE FROM gold_history WHERE role_id=? AND record_date=?", (rid, yesterday))
            self.execute("INSERT INTO gold_history (role_id, gold, record_date) VALUES (?, ?, ?)",
                         (rid, gold, yesterday))

    def get_gold_on_date(self, role_id: int, date: str) -> Optional[int]:
        row = self.fetch_one("SELECT gold FROM gold_history WHERE role_id=? AND record_date=?", (role_id, date))
        return row[0] if row else None

    def get_all_servers(self) -> List[str]:
        rows = self.fetch_all("SELECT DISTINCT server FROM roles WHERE server != ''")
        return sorted([row[0] for row in rows])

    def get_server_groups(self) -> List[Tuple[int, str, str]]:
        return self.fetch_all("SELECT id, group_name, server FROM server_groups ORDER BY group_name, server")

    def get_group_for_server(self, server: str) -> Optional[str]:
        self.ensure_server_groups_table()
        row = self.fetch_one("SELECT group_name FROM server_groups WHERE server=?", (server,))
        return row[0] if row else None

    def get_servers_in_group(self, group_name: str) -> List[str]:
        rows = self.fetch_all("SELECT server FROM server_groups WHERE group_name=?", (group_name,))
        return [row[0] for row in rows]

    def get_all_group_names(self) -> List[str]:
        self.ensure_server_groups_table()
        rows = self.fetch_all("SELECT DISTINCT group_name FROM server_groups ORDER BY group_name")
        return [row[0] for row in rows]

    def add_server_to_group(self, group_name: str, server: str) -> bool:
        try:
            self.execute("INSERT OR IGNORE INTO server_groups (group_name, server) VALUES (?, ?)", (group_name, server))
            return True
        except Exception as e:
            logging.error(f"添加服务器到组合失败: {e}")
            return False

    def remove_server_from_group(self, server: str) -> None:
        self.execute("DELETE FROM server_groups WHERE server=?", (server,))

    def delete_group(self, group_name: str) -> None:
        self.execute("DELETE FROM server_groups WHERE group_name=?", (group_name,))

    def update_group(self, old_name: str, new_name: str, servers: List[str]) -> bool:
        try:
            with self._get_connection() as conn:
                conn.execute("DELETE FROM server_groups WHERE group_name=?", (old_name,))
                for srv in servers:
                    conn.execute("INSERT INTO server_groups (group_name, server) VALUES (?, ?)", (new_name, srv))
                conn.commit()
            return True
        except Exception as e:
            logging.error(f"更新组合失败: {e}")
            return False

    def cleanup_invalid_server(self, server_keyword: str) -> int:
        self.ensure_server_groups_table()
        rows = self.fetch_all(
            "SELECT DISTINCT server FROM roles WHERE server LIKE ? AND is_group=0",
            (f"%{server_keyword}%",)
        )
        invalid_servers = [row[0] for row in rows]
        if not invalid_servers:
            logging.info(f"未发现包含 '{server_keyword}' 的无效服务器，无需清理。")
            return 0
        total_deleted_roles = 0
        for server in invalid_servers:
            count_row = self.fetch_one("SELECT COUNT(*) FROM roles WHERE server = ? AND is_group = 0", (server,))
            role_count = count_row[0] if count_row else 0
            self.execute("DELETE FROM roles WHERE server = ? AND is_group = 0", (server,))
            self.execute("DELETE FROM server_groups WHERE server = ?", (server,))
            total_deleted_roles += role_count
            logging.info(f"已清理无效服务器 '{server}'，删除角色 {role_count} 个，并移除组合记录。")
        return total_deleted_roles

    # ==================== 会员甄选服辅助方法 ====================
    def is_vip_server(self, server: str) -> bool:
        return server == VIP_SERVER_NAME

    def is_vip_group(self, group_id: int) -> bool:
        members = self.fetch_all("SELECT server FROM roles WHERE parent_group_id=? AND is_group=0", (group_id,))
        if not members:
            return False
        return all(self.is_vip_server(srv) for srv, in members)

    # -------------------- 服务器汇率管理 --------------------
    def get_server_rate(self, server: str) -> Optional[float]:
        self._ensure_server_rates_table()
        row = self.fetch_one("SELECT rate FROM server_rates WHERE server=?", (server,))
        return row[0] if row else None

    def set_server_rate(self, server: str, rate: float) -> None:
        self._ensure_server_rates_table()
        now = datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')
        self.execute(
            "INSERT OR REPLACE INTO server_rates (server, rate, update_time) VALUES (?, ?, ?)",
            (server, rate, now)
        )

    def get_all_server_rates(self) -> Dict[str, float]:
        self._ensure_server_rates_table()
        rows = self.fetch_all("SELECT server, rate FROM server_rates")
        return {row[0]: row[1] for row in rows}

    # -------------------- 共创服标记管理 --------------------
    def mark_server_coop(self, server: str, coop: bool) -> None:
        now = datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')
        self.execute(
            "INSERT OR REPLACE INTO server_meta (server, is_coop, update_time) VALUES (?, ?, ?)",
            (server, 1 if coop else 0, now)
        )

    def is_server_coop(self, server: str) -> bool:
        row = self.fetch_one("SELECT is_coop FROM server_meta WHERE server=?", (server,))
        return bool(row[0]) if row else False

    def get_all_servers_with_coop_flag(self) -> List[Tuple[str, bool]]:
        servers = self.fetch_all(
            "SELECT DISTINCT server FROM roles WHERE server != '' AND server IS NOT NULL AND server != ?",
            (VIP_SERVER_NAME,)
        )
        result = []
        for (srv,) in servers:
            coop = self.is_server_coop(srv)
            result.append((srv, coop))
        return result

    # -------------------- 组合类型管理 --------------------
    def get_group_type(self, group_name: str) -> str:
        row = self.fetch_one("SELECT group_type FROM server_groups WHERE group_name=? LIMIT 1", (group_name,))
        return row[0] if row else None

    def set_group_type(self, group_name: str, group_type: str) -> None:
        self.execute("UPDATE server_groups SET group_type=? WHERE group_name=?", (group_type, group_name))

    # -------------------- 交易之城管理 --------------------
    def get_trade_selected_roles(self) -> List[Tuple[int]]:
        return self.fetch_all("SELECT role_id FROM trade_selected_roles")

    def add_trade_selected_role(self, role_id: int) -> None:
        self.execute("INSERT OR IGNORE INTO trade_selected_roles (role_id) VALUES (?)", (role_id,))

    def remove_trade_selected_role(self, role_id: int) -> None:
        self.execute("DELETE FROM trade_selected_roles WHERE role_id=?", (role_id,))

    def get_trade_items(self, role_id: int) -> List[Tuple]:
        return self.fetch_all(
            """SELECT id, item_name, price, quantity, status, note, item_type, 
                      announce_end_time, expire_time, shelf_time
               FROM trade_items WHERE role_id=? ORDER BY id DESC""",
            (role_id,)
        )

    # -------------------- 角色提醒设置 --------------------
    def get_role_reminder_settings(self, role_id: int) -> Tuple[bool, bool]:
        row = self.fetch_one("SELECT equip_announce, normal_buy FROM trade_selected_roles WHERE role_id=?", (role_id,))
        if row:
            return bool(row[0]), bool(row[1])
        return False, False

    def set_role_reminder_settings(self, role_id: int, equip_announce: bool = None, normal_buy: bool = None) -> None:
        updates = []
        params = []
        if equip_announce is not None:
            updates.append("equip_announce=?")
            params.append(1 if equip_announce else 0)
        if normal_buy is not None:
            updates.append("normal_buy=?")
            params.append(1 if normal_buy else 0)
        if updates:
            params.append(role_id)
            self.execute(f"UPDATE trade_selected_roles SET {','.join(updates)} WHERE role_id=?", tuple(params))

    # -------------------- 商品添加 --------------------
    def add_trade_item(self, role_id: int, name: str, price: int, quantity: int,
                       item_type: str = 'normal', note: str = '',
                       announce_hours: int = None, announce_minutes: int = None,
                       trade_hours: int = None, trade_minutes: int = None) -> None:
        now = datetime.datetime.now()
        shelf_time = now.isoformat(timespec='seconds')
        total = price * quantity

        if announce_minutes is None:
            announce_minutes = 0
        if trade_minutes is None:
            trade_minutes = 0

        if item_type == 'equipment':
            ann_h = announce_hours if announce_hours is not None else 8
            trade_h = trade_hours if trade_hours is not None else 24
            announce_end = now + datetime.timedelta(hours=ann_h, minutes=announce_minutes)
            expire = announce_end + datetime.timedelta(hours=trade_h, minutes=trade_minutes)
            announce_end_str = announce_end.isoformat(timespec='seconds')
        else:
            trade_h = trade_hours if trade_hours is not None else 24
            announce_end_str = None
            expire = now + datetime.timedelta(hours=trade_h, minutes=trade_minutes)

        expire_str = expire.isoformat(timespec='seconds')
        self.execute(
            """INSERT INTO trade_items 
               (role_id, item_name, price, quantity, total_price, shelf_time, expire_time, 
                announce_end_time, item_type, status, note, announce_reminded, buy_reminded) 
               VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 0, 0)""",
            (role_id, name, price, quantity, total, shelf_time, expire_str,
             announce_end_str, item_type, 'selling', note)
        )

    def delete_trade_item(self, item_id: int) -> None:
        self.execute("DELETE FROM trade_items WHERE id=?", (item_id,))

    def update_trade_item_status(self, item_id: int, status: str) -> None:
        self.execute("UPDATE trade_items SET status=? WHERE id=?", (status, item_id))

    def update_trade_item(self, item_id: int, name: str, price: int, quantity: int,
                          item_type: str, note: str,
                          announce_hours: int = None, announce_minutes: int = None,
                          trade_hours: int = None, trade_minutes: int = None) -> None:
        now = datetime.datetime.now()
        if announce_minutes is None:
            announce_minutes = 0
        if trade_minutes is None:
            trade_minutes = 0

        if item_type == 'equipment':
            if announce_hours is None or trade_hours is None:
                raise ValueError("装备必须提供公示期和交易期剩余时间")
            announce_end = now + datetime.timedelta(hours=announce_hours, minutes=announce_minutes)
            expire = announce_end + datetime.timedelta(hours=trade_hours, minutes=trade_minutes)
            announce_str = announce_end.isoformat(timespec='seconds')
            expire_str = expire.isoformat(timespec='seconds')
        else:
            if trade_hours is None:
                raise ValueError("非装备必须提供交易期剩余时间")
            expire = now + datetime.timedelta(hours=trade_hours, minutes=trade_minutes)
            announce_str = None
            expire_str = expire.isoformat(timespec='seconds')

        self.execute(
            """UPDATE trade_items SET
               item_name=?, price=?, quantity=?, item_type=?, note=?,
               announce_end_time=?, expire_time=?
               WHERE id=?""",
            (name, price, quantity, item_type, note, announce_str, expire_str, item_id)
        )

    def get_items_to_remove(self) -> List[int]:
        now = datetime.datetime.now().isoformat(timespec='seconds')
        rows = self.fetch_all(
            "SELECT id FROM trade_items WHERE status='selling' AND expire_time <= ?",
            (now,)
        )
        return [row[0] for row in rows]

    def get_items_for_announce_reminder(self, role_id: int = None) -> List[Tuple]:
        now = datetime.datetime.now().isoformat(timespec='seconds')
        near_end = (datetime.datetime.now() + datetime.timedelta(minutes=5)).isoformat(timespec='seconds')
        sql = """SELECT t.id, r.original_name, t.item_name, t.quantity, t.announce_end_time
                 FROM trade_items t JOIN roles r ON t.role_id = r.id
                 WHERE t.item_type='equipment' 
                   AND t.status='selling' 
                   AND t.announce_end_time BETWEEN ? AND ?"""
        params = [now, near_end]
        if role_id is not None:
            sql += " AND t.role_id = ?"
            params.append(role_id)
        return self.fetch_all(sql, tuple(params))

    def get_items_for_buy_reminder(self, role_id: int = None) -> List[Tuple]:
        now = datetime.datetime.now().isoformat(timespec='seconds')
        near_end = (datetime.datetime.now() + datetime.timedelta(minutes=30)).isoformat(timespec='seconds')
        sql = """SELECT t.id, r.original_name, t.item_name, t.quantity, t.expire_time
                 FROM trade_items t JOIN roles r ON t.role_id = r.id
                 WHERE t.item_type='normal' 
                   AND t.status='selling' 
                   AND t.expire_time BETWEEN ? AND ?"""
        params = [now, near_end]
        if role_id is not None:
            sql += " AND t.role_id = ?"
            params.append(role_id)
        return self.fetch_all(sql, tuple(params))

    def mark_reminded(self, item_id: int, remind_type: str) -> None:
        pass

    def remove_item(self, item_id: int) -> None:
        self.execute("DELETE FROM trade_items WHERE id=?", (item_id,))

    def initialize_yesterday_gold_for_all(self):
        yesterday = (datetime.date.today() - datetime.timedelta(days=1)).isoformat()
        roles = self.fetch_all("SELECT id, gold FROM roles WHERE is_group=0")
        inserted = 0
        for rid, gold in roles:
            existing = self.fetch_one("SELECT 1 FROM gold_history WHERE role_id=? AND record_date=?", (rid, yesterday))
            if not existing:
                previous = self.fetch_one(
                    "SELECT gold FROM gold_history WHERE role_id=? AND record_date<? ORDER BY record_date DESC LIMIT 1",
                    (rid, yesterday)
                )
                # 新电脑/新角色没有历史时以 0 为基线，让当前金条显示为今日初始流水；
                # 有历史时，当前金条即为“昨天”的收盘（应用未跨午夜运行、零点快照未触发时），
                # 必须写入当前金条。若仍写旧基线，昨天的变化会被累计到今天，
                # 表现为“流水日历增量一直变成今天”。
                if previous:
                    baseline = int(gold or 0)
                else:
                    baseline = 0
                self.execute("INSERT INTO gold_history (role_id, gold, record_date) VALUES (?, ?, ?)",
                             (rid, baseline, yesterday))
                inserted += 1
        logging.info(f"初始化昨日金条记录：为 {inserted} 个角色插入了昨日金条记录")

    def get_role_daily_gold_changes(self, role_id, year, month):
        """
        获取指定角色在指定月份内每日金条变化。
        仅使用实际记录的数据，无记录日期变化为0（今天除外，今天无记录则用当前金条）。
        """
        start_date = datetime.date(year, month, 1)
        if month == 12:
            end_date = datetime.date(year, 12, 31)
        else:
            end_date = datetime.date(year, month + 1, 1) - datetime.timedelta(days=1)

        prev_date = start_date - datetime.timedelta(days=1)
        rows = self.fetch_all(
            "SELECT record_date, gold FROM gold_history WHERE role_id=? AND record_date BETWEEN ? AND ? ORDER BY record_date",
            (role_id, prev_date.isoformat(), end_date.isoformat())
        )

        gold_map = {}
        for date_str, gold in rows:
            dt = datetime.datetime.strptime(date_str, '%Y-%m-%d').date()
            gold_map[dt] = gold

        current_row = self.fetch_one("SELECT gold FROM roles WHERE id=?", (role_id,))
        current_gold = (current_row[0] if current_row else 0) or 0
        today = datetime.date.today()

        # 如果今天没有记录，补一条（用于计算今天变化）
        if today not in gold_map and today >= start_date and today <= end_date:
            gold_map[today] = current_gold

        date_list = [start_date + datetime.timedelta(days=i) for i in range((end_date - start_date).days + 1)]

        result = {}
        prev_gold = None
        has_prior_today = any(d < today for d in gold_map)
        for dt in date_list:
            if dt in gold_map:
                gold_today = gold_map[dt]
                if dt == today and not has_prior_today:
                    delta = gold_today
                elif prev_gold is not None:
                    delta = gold_today - prev_gold
                else:
                    delta = 0
                result[dt] = delta
                prev_gold = gold_today
            else:
                result[dt] = 0

        return result
    

    def get_daily_gold_changes(self, year, month, server_filter=None, group_filter=None):
        """
        获取指定月份内各类型服务器的每日金条变化汇总。
        缺失日期沿用最近快照；首个快照只建立基线，不产生反向增量。
        """
        roles_query = "SELECT id, server, gold FROM roles WHERE is_group=0"
        params = []
        if server_filter:
            roles_query += " AND server = ?"
            params.append(server_filter)
        elif group_filter:
            servers = self.get_servers_in_group(group_filter)
            if not servers:
                return {}
            placeholders = ','.join(['?'] * len(servers))
            roles_query += f" AND server IN ({placeholders})"
            params.extend(servers)
        roles = self.fetch_all(roles_query, tuple(params))
        if not roles:
            return {}
        role_ids = [r[0] for r in roles]
        server_map = {r[0]: r[1] for r in roles}
        current_gold_map = {r[0]: (r[2] or 0) for r in roles}

        start_date = datetime.date(year, month, 1)
        if month == 12:
            end_date = datetime.date(year, 12, 31)
        else:
            end_date = datetime.date(year, month + 1, 1) - datetime.timedelta(days=1)
        placeholders = ','.join(['?'] * len(role_ids))
        query = f"""
            SELECT role_id, record_date, gold FROM gold_history
            WHERE role_id IN ({placeholders}) AND record_date <= ?
            ORDER BY role_id, record_date
        """
        records = self.fetch_all(query, tuple(role_ids + [end_date.isoformat()]))

        role_data = {rid: {} for rid in role_ids}
        for rid, date_str, gold in records:
            try:
                dt = datetime.datetime.strptime(date_str, '%Y-%m-%d').date()
            except (TypeError, ValueError):
                continue
            role_data[rid][dt] = gold or 0

        date_list = [start_date + datetime.timedelta(days=i) for i in range((end_date - start_date).days + 1)]
        result = {d: {'classic': 0, 'coop': 0, 'vip': 0} for d in date_list}
        today = datetime.date.today()

        for rid, data in role_data.items():
            cur_gold = current_gold_map.get(rid, 0)
            known_dates = sorted(data)
            first_gold = data[known_dates[0]] if known_dates else cur_gold
            has_prior_today = any(d < today for d in known_dates)
            prev_gold = None
            for known_date in known_dates:
                if known_date >= start_date:
                    break
                prev_gold = data[known_date]

            for dt in date_list:
                if dt in data:
                    gold_today = data[dt]
                elif dt == today:
                    gold_today = cur_gold
                elif prev_gold is not None:
                    gold_today = prev_gold
                else:
                    # 首个记录之前仅用于对齐基线，不能倒填当前金条制造变化。
                    gold_today = first_gold

                if dt == today and not has_prior_today:
                    # 从未有过历史快照时，当前金条就是本日初始流水。
                    delta = gold_today
                elif prev_gold is not None:
                    delta = gold_today - prev_gold
                else:
                    delta = 0

                server = server_map.get(rid)
                if server == VIP_SERVER_NAME:
                    result[dt]['vip'] += delta
                elif self.is_server_coop(server):
                    result[dt]['coop'] += delta
                else:
                    result[dt]['classic'] += delta
                prev_gold = gold_today

        return result
    
  
    
    

# ------------------------ 状态管理类 ------------------------
class State(ABC):
    display_name: str
    color: str = "#ffffff"
    def __init__(self, role_id: int, db: DatabaseManager):
        self.role_id = role_id
        self.db = db
    @abstractmethod
    def check_expiry(self) -> Optional['State']:
        pass
    @abstractmethod
    def get_remaining_time(self) -> Tuple[str, float]:
        pass
    def _format_remaining_time(self, total_seconds: float) -> Tuple[str, float]:
        if total_seconds <= 0:
            return "已过期", -1
        days = int(total_seconds // 86400)
        hours = int((total_seconds % 86400) // 3600)
        minutes = int((total_seconds % 3600) // 60)
        if days > 0:
            return f"剩余{days}天{hours}小时", total_seconds
        elif hours > 0:
            return f"剩余{hours}小时{minutes}分钟", total_seconds
        else:
            return f"剩余{minutes}分钟", total_seconds

class NoState(State):
    display_name = Status.NONE
    color = "#f5f5f5"
    def check_expiry(self) -> None:
        return None
    def get_remaining_time(self) -> Tuple[str, float]:
        return "∞", float('inf')

class OfflineState(State):
    EXPIRE_DAYS = 15
    EXPIRE_MINUTES = EXPIRE_DAYS * 24 * 60
    display_name = Status.OFFLINE
    color = "#d9e6ff"
    def check_expiry(self) -> Optional[State]:
        result = self.db.fetch_all("SELECT mode, start_time FROM roles WHERE id=?", (self.role_id,))
        if not result:
            return None
        mode, start_time_str = result[0]
        if not start_time_str:
            return None
        start_time = datetime.datetime.strptime(start_time_str, '%Y-%m-%d %H:%M:%S')
        now = datetime.datetime.now()
        offline_end = regression_state_end(mode, Status.OFFLINE, start_time)
        if offline_end is None:
            offline_end = start_time + datetime.timedelta(minutes=self.EXPIRE_MINUTES)
        if now > offline_end:
            if mode == Mode.PATTERN:
                # 离线期在周四/周五/周六结束则进入登录；否则顺延到周四 00:00。
                if offline_end.weekday() in (3, 4, 5):
                    new_status = Status.LOGIN
                    new_state_time = offline_end
                else:
                    next_login = next_weekday_start(offline_end, 3)
                    new_status = Status.OFFLINE
                    new_state_time = next_login - datetime.timedelta(minutes=self.EXPIRE_MINUTES)
            elif mode in (Mode.REGRESSION, Mode.REGRESSION_6):
                new_status = Status.LOGIN
                new_state_time = now
            elif mode == Mode.UNFIXED:
                new_status = Status.STANDBY
                new_state_time = now
            else:
                new_status = Status.NONE
                new_state_time = now
            new_time = new_state_time.strftime('%Y-%m-%d %H:%M:%S')
            self.db.execute(
                "UPDATE roles SET status=?, start_time=? WHERE id=?",
                (new_status, new_time, self.role_id)
            )
            self._update_group_members(new_status, new_time)
            if new_status == Status.LOGIN:
                return LoginState(self.role_id, self.db)
            elif new_status == Status.STANDBY:
                return StandbyState(self.role_id, self.db)
            elif new_status == Status.OFFLINE:
                return OfflineState(self.role_id, self.db)
        return None
    def _update_group_members(self, new_status: str, new_time: str) -> None:
        is_group = self.db.fetch_one("SELECT is_group FROM roles WHERE id=?", (self.role_id,))
        if is_group and is_group[0] == 1:
            self.db.execute(
                "UPDATE roles SET status=?, start_time=? WHERE parent_group_id=?",
                (new_status, new_time, self.role_id)
            )
    def get_remaining_time(self) -> Tuple[str, float]:
        result = self.db.fetch_one("SELECT mode, start_time FROM roles WHERE id=?", (self.role_id,))
        if not result:
            return "N/A", float('inf')
        mode, start_time_str = result
        if not start_time_str:
            return "N/A", float('inf')
        start_time = datetime.datetime.strptime(start_time_str, '%Y-%m-%d %H:%M:%S')
        end_time = regression_state_end(mode, Status.OFFLINE, start_time)
        if end_time is None:
            end_time = start_time + datetime.timedelta(minutes=self.EXPIRE_MINUTES)
        remaining = end_time - datetime.datetime.now()
        return self._format_remaining_time(remaining.total_seconds())

class StandbyState(State):
    display_name = Status.STANDBY
    color = "#fff8e1"
    def check_expiry(self) -> None:
        return None
    def get_remaining_time(self) -> Tuple[str, float]:
        return "请登录", -2

class LoginState(State):
    EXPIRE_DAYS = 7
    EXPIRE_MINUTES = EXPIRE_DAYS * 24 * 60
    display_name = Status.LOGIN
    color = "#d4e0ff"
    def check_expiry(self) -> Optional[State]:
        result = self.db.fetch_all("SELECT mode, start_time FROM roles WHERE id=?", (self.role_id,))
        if not result:
            return None
        mode, start_time_str = result[0]
        if not start_time_str:
            return None
        start_time = datetime.datetime.strptime(start_time_str, '%Y-%m-%d %H:%M:%S')
        now = datetime.datetime.now()
        end_time = regression_state_end(mode, Status.LOGIN, start_time)
        if end_time is None:
            end_time = start_time + datetime.timedelta(minutes=self.EXPIRE_MINUTES)
        expired = now >= end_time if mode == Mode.PATTERN else now > end_time
        if expired:
            new_status = Status.OFFLINE
            # 规律回归从下周三 00:00 准确进入下一个15天离线期。
            new_state_time = end_time if mode == Mode.PATTERN else now
            new_time = new_state_time.strftime('%Y-%m-%d %H:%M:%S')
            self.db.execute(
                "UPDATE roles SET status=?, start_time=? WHERE id=?",
                (new_status, new_time, self.role_id)
            )
            self._update_group_members(new_status, new_time)
            return OfflineState(self.role_id, self.db)
        return None
    def _update_group_members(self, new_status: str, new_time: str) -> None:
        is_group = self.db.fetch_one("SELECT is_group FROM roles WHERE id=?", (self.role_id,))
        if is_group and is_group[0] == 1:
            self.db.execute(
                "UPDATE roles SET status=?, start_time=? WHERE parent_group_id=?",
                (new_status, new_time, self.role_id)
            )
    def get_remaining_time(self) -> Tuple[str, float]:
        result = self.db.fetch_one("SELECT mode, start_time FROM roles WHERE id=?", (self.role_id,))
        if not result:
            return "N/A", float('inf')
        mode, start_time_str = result
        if not start_time_str:
            return "N/A", float('inf')
        start_time = datetime.datetime.strptime(start_time_str, '%Y-%m-%d %H:%M:%S')
        end_time = regression_state_end(mode, Status.LOGIN, start_time)
        if end_time is None:
            end_time = start_time + datetime.timedelta(minutes=self.EXPIRE_MINUTES)
        remaining = end_time - datetime.datetime.now()
        return self._format_remaining_time(remaining.total_seconds())

class BanCountdownState(State):
    """封号倒计时：15 天倒计时，超时显示“已超时”（不自动切换状态）。"""
    EXPIRE_DAYS = 15
    EXPIRE_MINUTES = EXPIRE_DAYS * 24 * 60
    display_name = Status.BAN_COUNTDOWN
    color = "#fff3cd"

    def _start_time(self):
        result = self.db.fetch_one("SELECT start_time FROM roles WHERE id=?", (self.role_id,))
        if not result or not result[0]:
            return None
        try:
            return datetime.datetime.strptime(result[0], '%Y-%m-%d %H:%M:%S')
        except Exception:
            return None

    def check_expiry(self) -> None:
        return None

    def get_remaining_time(self) -> Tuple[str, float]:
        start_time = self._start_time()
        if start_time is None:
            return f"封号倒计时 {self.EXPIRE_DAYS}天", self.EXPIRE_DAYS * 86400
        end_time = start_time + datetime.timedelta(minutes=self.EXPIRE_MINUTES)
        remaining = (end_time - datetime.datetime.now()).total_seconds()
        if remaining <= 0:
            return "已超时", -1
        days = int(remaining // 86400)
        hours = int((remaining % 86400) // 3600)
        return f"封号倒计时 {days}天{hours}小时", remaining


class BannedState(State):
    display_name = Status.BANNED
    color = "#ffebee"
    def check_expiry(self) -> None:
        return None
    def get_remaining_time(self) -> Tuple[str, float]:
        return "永久", -1

class SproutState(State):
    display_name = Status.SPROUT
    color = "#e0ffe0"
    def check_expiry(self) -> Optional[State]:
        return None
    def get_remaining_time(self) -> Tuple[str, float]:
        return "无限制", float('inf')

def create_state(role_id: int, status: str, db: DatabaseManager) -> State:
    mapping = {
        Status.NONE: NoState,
        Status.OFFLINE: OfflineState,
        Status.STANDBY: StandbyState,
        Status.LOGIN: LoginState,
        Status.BANNED: BannedState,
        Status.BAN_COUNTDOWN: BanCountdownState,
        Status.SPROUT: SproutState,
    }
    cls = mapping.get(status, NoState)
    return cls(role_id, db)

# ------------------------ 金条换算对话框（非模态，允许主界面操作，带角色暂存）--------------------
class GoldConverterDialog(tk.Toplevel):
    def __init__(self, parent):
        super().__init__(parent)
        self.parent = parent
        self.title("金条换算")
        self.geometry("480x520")          # 增高以容纳新行
        self.resizable(False, False)
        self.transient(parent)

        # 暂存当前选中的角色信息（保留原有功能）
        self.stored_role_id = None
        self.stored_role_name = None
        self.stored_is_group = None
        self.stored_server = None

        self._create_widgets()
        disable_all_buttons_focus(self)

    def _create_widgets(self):
        main_frame = ttk.Frame(self, padding=20)
        main_frame.pack(fill=tk.BOTH, expand=True)

        ttk.Label(main_frame, text="金条汇率换算", font=('Segoe UI', 12, 'bold')).pack(pady=(0, 15))

        # 汇率输入
        rate_frame = ttk.Frame(main_frame)
        rate_frame.pack(fill=tk.X, pady=5)
        ttk.Label(rate_frame, text="汇率（1元 = ? 金条）:", width=18).pack(side=tk.LEFT)
        self.rate_var = tk.StringVar(value="1000")
        self.rate_entry = ttk.Entry(rate_frame, textvariable=self.rate_var, width=12)
        self.rate_entry.pack(side=tk.LEFT, padx=5)
        ttk.Label(rate_frame, text="金条", foreground="gray").pack(side=tk.LEFT)

        # 金条输入
        gold_frame = ttk.Frame(main_frame)
        gold_frame.pack(fill=tk.X, pady=5)
        ttk.Label(gold_frame, text="金条数量:", width=18).pack(side=tk.LEFT)
        self.gold_var = tk.StringVar(value="0")
        self.gold_entry = ttk.Entry(gold_frame, textvariable=self.gold_var, width=12)
        self.gold_entry.pack(side=tk.LEFT, padx=5)
        ttk.Label(gold_frame, text="金条", foreground="gray").pack(side=tk.LEFT)

        # 换算结果
        result_frame = ttk.LabelFrame(main_frame, text="换算结果", padding=10)
        result_frame.pack(fill=tk.BOTH, expand=True, pady=10)
        self.result_label = ttk.Label(result_frame, text="", font=('Segoe UI', 14, 'bold'), foreground="#2c6b2c")
        self.result_label.pack(anchor=tk.CENTER, pady=10)

        # 实时换算绑定
        self.rate_var.trace("w", lambda *args: self.convert())
        self.gold_var.trace("w", lambda *args: self.convert())

        # ---------- 第一行按钮：从选中角色获取金条、标记汇率 ----------
        btn_row1 = ttk.Frame(main_frame)
        btn_row1.pack(fill=tk.X, pady=5)
        ttk.Button(btn_row1, text="从选中角色获取金条", command=self.get_gold_from_selected, style="Accent.TButton").pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_row1, text="🏷️ 标记汇率到服务器/合区", command=self.mark_rate_to_server, style="Accent.TButton").pack(side=tk.LEFT, padx=5)

        # ---------- 第二行按钮：从角色列表选择 ----------
        btn_row2 = ttk.Frame(main_frame)
        btn_row2.pack(fill=tk.X, pady=5)
        ttk.Button(btn_row2, text="📋 从角色列表选择", command=self.select_role_from_list, style="Success.TButton").pack(side=tk.LEFT, padx=5)

        # ---------- 第三行：从服务器选择 ----------
        btn_row3 = ttk.Frame(main_frame)
        btn_row3.pack(fill=tk.X, pady=5)
        ttk.Label(btn_row3, text="选择服务器:").pack(side=tk.LEFT, padx=5)
        self.server_var = tk.StringVar()
        self.server_combo = ttk.Combobox(btn_row3, textvariable=self.server_var, state="readonly", width=20)
        self.server_combo.pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_row3, text="📥 获取服务器总金条", command=self.get_gold_from_server, style="Accent.TButton").pack(side=tk.LEFT, padx=5)

        # 填充服务器列表
        self._refresh_server_list()

        # ---------- 第四行：关闭按钮 ----------
        btn_row4 = ttk.Frame(main_frame)
        btn_row4.pack(fill=tk.X, pady=10)
        ttk.Button(btn_row4, text="关闭", command=self.destroy, style="Accent.TButton").pack(side=tk.RIGHT)

        # 状态标签显示当前暂存角色
        self.status_label = ttk.Label(main_frame, text="未选中角色", foreground="gray", font=('Segoe UI', 9))
        self.status_label.pack(fill=tk.X, pady=(5,0))

        # 初始化转换
        self.convert()

    def _refresh_server_list(self):
        """刷新服务器下拉列表（排除会员甄选服？可根据需要保留）"""
        servers = self.parent.db.get_all_servers()
        # 可选：排除会员甄选服
        # servers = [s for s in servers if s != VIP_SERVER_NAME]
        self.server_combo['values'] = servers
        if servers:
            self.server_combo.current(0)

    def convert(self):
        """执行换算并更新结果"""
        try:
            rate = float(self.rate_var.get())
            gold = float(self.gold_var.get())
            if rate <= 0:
                self.result_label.config(text="汇率必须大于0", foreground="red")
                return
            rmb = gold / rate
            self.result_label.config(text=f"{rmb:,.2f} 元", foreground="#2c6b2c")
        except ValueError:
            self.result_label.config(text="请输入有效数字", foreground="red")

    # ---------- 原有方法：从选中角色获取金条 ----------
    def get_gold_from_selected(self):
        info = self.parent._get_selected_role_info()
        if not info:
            messagebox.showwarning("提示", "请先在主界面选中一个角色（单击角色主行）", parent=self)
            return
        role_id, role_name, is_group = info
        self._store_role_info(role_id, role_name, is_group)
        self._fill_gold_from_role(role_id, is_group)

    # ---------- 原有方法：从角色列表选择 ----------
    def select_role_from_list(self):
        roles = self.parent.db.fetch_all(
            "SELECT id, original_name, server FROM roles WHERE is_group=0 ORDER BY original_name"
        )
        if not roles:
            messagebox.showinfo("提示", "当前没有任何角色", parent=self)
            return

        dialog = tk.Toplevel(self)
        dialog.title("选择角色")
        dialog.geometry("500x450")
        dialog.transient(self)
        dialog.grab_set()

        search_frame = ttk.Frame(dialog)
        search_frame.pack(fill=tk.X, padx=10, pady=10)
        ttk.Label(search_frame, text="搜索:").pack(side=tk.LEFT)
        search_var = tk.StringVar()
        search_entry = ttk.Entry(search_frame, textvariable=search_var)
        search_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=5)
        search_entry.focus_set()

        list_frame = ttk.Frame(dialog)
        list_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)
        scrollbar = ttk.Scrollbar(list_frame)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        listbox = tk.Listbox(list_frame, yscrollcommand=scrollbar.set, font=('Segoe UI', 11))
        listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.config(command=listbox.yview)

        role_items = [(rid, name, server) for rid, name, server in roles]
        current_items = role_items[:]

        def refresh_list():
            keyword = search_var.get().strip().lower()
            listbox.delete(0, tk.END)
            nonlocal current_items
            if keyword:
                current_items = [(rid, name, srv) for rid, name, srv in role_items if keyword in name.lower() or keyword in srv.lower()]
            else:
                current_items = role_items[:]
            for rid, name, srv in current_items:
                listbox.insert(tk.END, f"{name} ({srv})")

        refresh_list()
        search_var.trace("w", lambda *args: refresh_list())

        def on_select():
            sel = listbox.curselection()
            if not sel:
                messagebox.showwarning("提示", "请先选择一个角色", parent=dialog)
                return
            idx = sel[0]
            if idx >= len(current_items):
                return
            rid, name, srv = current_items[idx]
            row = self.parent.db.fetch_one("SELECT gold, is_group FROM roles WHERE id=?", (rid,))
            if not row:
                messagebox.showerror("错误", "角色信息不存在", parent=dialog)
                return
            gold, is_group = row
            self._store_role_info(rid, name, bool(is_group))
            self.gold_var.set(str(gold))
            self.status_label.config(text=f"当前暂存角色: {name} {'(组)' if is_group else ''}", foreground="green")
            dialog.destroy()
            self.convert()

        listbox.bind("<Double-1>", lambda e: on_select())

        btn_frame = ttk.Frame(dialog)
        btn_frame.pack(fill=tk.X, pady=10)
        ttk.Button(btn_frame, text="确认选择", command=on_select, style="Accent.TButton").pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="取消", command=dialog.destroy).pack(side=tk.RIGHT, padx=5)

    # ---------- 新增：从服务器获取总金条 ----------
    def get_gold_from_server(self):
        server = self.server_var.get()
        if not server:
            messagebox.showwarning("提示", "请先选择一个服务器", parent=self)
            return

        # 计算该服务器的总可用金条（排除封号、封交易）
        roles = self.parent.db.fetch_all(
            "SELECT gold, status, trade_banned FROM roles WHERE server=? AND is_group=0",
            (server,)
        )
        total_gold = sum(gold for gold, status, trade_banned in roles 
                         if status != Status.BANNED and not trade_banned)

        if total_gold == 0 and not roles:
            messagebox.showinfo("提示", f"服务器 {server} 没有可用角色", parent=self)
            return

        # 填充金条数量
        self.gold_var.set(str(total_gold))

        # 自动填充汇率（如果有）
        rate = self.parent.db.get_server_rate(server)
        if rate is not None:
            self.rate_var.set(str(rate))
            self.status_label.config(text=f"已获取 {server} 总金条 {total_gold}，汇率 {rate}", foreground="green")
        else:
            self.status_label.config(text=f"已获取 {server} 总金条 {total_gold}，未设置汇率", foreground="orange")

        self._store_server_info(server)
        self.convert()

    def _store_server_info(self, server):
        """暂存服务器信息（用于标记汇率等）"""
        self.stored_server = server
        self.stored_role_id = None
        self.stored_role_name = None
        self.stored_is_group = False

    # ---------- 原有辅助方法 ----------
    def _store_role_info(self, role_id, role_name, is_group):
        self.stored_role_id = role_id
        self.stored_role_name = role_name
        self.stored_is_group = is_group
        if not is_group:
            row = self.parent.db.fetch_one("SELECT server FROM roles WHERE id=?", (role_id,))
            self.stored_server = row[0] if row else None
        else:
            self.stored_server = None

    def _fill_gold_from_role(self, role_id, is_group):
        if is_group:
            total_gold = self.parent._get_group_total_gold(role_id)
            self.gold_var.set(str(total_gold))
            messagebox.showinfo("已填充", f"已填充组「{self.stored_role_name}」的总金条：{total_gold}", parent=self)
        else:
            row = self.parent.db.fetch_one("SELECT gold FROM roles WHERE id=?", (role_id,))
            if row:
                gold = row[0]
                self.gold_var.set(str(gold))
                messagebox.showinfo("已填充", f"已填充角色「{self.stored_role_name}」的金条：{gold}", parent=self)
            else:
                messagebox.showerror("错误", "未找到角色金条数据", parent=self)
        self.status_label.config(text=f"当前暂存角色: {self.stored_role_name} {'(组)' if is_group else ''}", foreground="green")

    def mark_rate_to_server(self):
        if self.stored_role_id is None and self.stored_server is None:
            messagebox.showwarning("提示", "请先选择一个角色或服务器", parent=self)
            return

        if self.stored_is_group:
            messagebox.showwarning("提示", "暂存的是组，请选中具体角色或服务器（组不能标记汇率）", parent=self)
            return

        server = self.stored_server
        if not server:
            # 尝试从角色获取
            if self.stored_role_id:
                row = self.parent.db.fetch_one("SELECT server FROM roles WHERE id=?", (self.stored_role_id,))
                if row and row[0]:
                    server = row[0]
            if not server:
                messagebox.showerror("错误", "无法确定服务器", parent=self)
                return

        try:
            rate = float(self.rate_var.get())
            if rate <= 0:
                raise ValueError
        except ValueError:
            messagebox.showerror("错误", "请输入有效的汇率（大于0）", parent=self)
            return

        group_name = self.parent.db.get_group_for_server(server)
        if group_name:
            choice = messagebox.askyesno("标记范围",
                f"服务器「{server}」属于组合「{group_name}」\n\n"
                f"是否将汇率 {rate} 同时标记到整个组合？\n"
                "「是」→ 标记到组合内所有服务器\n「否」→ 仅标记到当前服务器",
                parent=self)
            if choice:
                servers_in_group = self.parent.db.get_servers_in_group(group_name)
                for srv in servers_in_group:
                    self.parent.db.set_server_rate(srv, rate)
                messagebox.showinfo("标记成功", f"已将汇率 {rate} 标记到组合「{group_name}」下的 {len(servers_in_group)} 个服务器", parent=self)
            else:
                self.parent.db.set_server_rate(server, rate)
                messagebox.showinfo("标记成功", f"已将汇率 {rate} 标记到服务器「{server}」", parent=self)
        else:
            self.parent.db.set_server_rate(server, rate)
            messagebox.showinfo("标记成功", f"已将汇率 {rate} 标记到服务器「{server}」", parent=self)

        self.parent.refresh_visible_panels()

# ------------------------ 组操作混入类 ------------------------
class GroupOperationsMixin:
    def _show_group_details(self, group_id: int, group_name: str, parent_window, highlight_member_id: int = None):
        """显示组的详细信息窗口（成员列表、金条、周积分等）"""
        details = self.db.fetch_one("SELECT mode, status, start_time FROM roles WHERE id=?", (group_id,))
        if not details:
            return
        mode, status, start_time = details

        total_gold = self._get_group_total_gold(group_id)
        avg_score = self._get_group_avg_weekly_score(group_id)
        total_weekly = self._get_group_total_weekly_score(group_id)

        dialog = tk.Toplevel(parent_window)
        dialog.title(f"组详情 - {group_name}")
        dialog.geometry("1000x720")
        dialog.minsize(900, 620)
        dialog.transient(parent_window)
        dialog.grab_set()

        # ========== 新增：窗口关闭时刷新主界面 ==========
        def on_group_close():
            # 尝试获取主界面实例（优先使用 parent_window 的顶层，或 self.parent）
            main = None
            if hasattr(self, 'parent') and hasattr(self.parent, 'refresh_visible_panels'):
                main = self.parent
            elif hasattr(self, 'refresh_visible_panels'):
                main = self
            else:
                # 向上递归查找
                obj = parent_window
                while obj:
                    if hasattr(obj, 'refresh_visible_panels'):
                        main = obj
                        break
                    obj = getattr(obj, 'parent', None) or getattr(obj, 'master', None)
            if main:
                main.refresh_visible_panels()
            dialog.destroy()

        dialog.protocol("WM_DELETE_WINDOW", on_group_close)
        # ================================================

        main_frame = ttk.Frame(dialog, padding=15)
        main_frame.pack(fill=tk.BOTH, expand=True)

        # 组信息框架
        info_frame = ttk.LabelFrame(main_frame, text="组信息", padding=10)
        info_frame.pack(fill=tk.X, pady=(0, 15))
        info_frame.columnconfigure(1, weight=1)
        ttk.Label(info_frame, text="组名称:", font=('Segoe UI', 10, 'bold')).grid(row=0, column=0, sticky=tk.W, pady=2)
        ttk.Label(info_frame, text=group_name, font=('Segoe UI', 10)).grid(row=0, column=1, sticky=tk.W, pady=2, padx=(10,0))
        ttk.Label(info_frame, text="当前模式:").grid(row=1, column=0, sticky=tk.W, pady=2)
        ttk.Label(info_frame, text=mode).grid(row=1, column=1, sticky=tk.W, pady=2, padx=(10,0))
        ttk.Label(info_frame, text="当前状态:").grid(row=2, column=0, sticky=tk.W, pady=2)
        ttk.Label(info_frame, text=status).grid(row=2, column=1, sticky=tk.W, pady=2, padx=(10,0))
        if start_time:
            ttk.Label(info_frame, text="状态开始时间:").grid(row=3, column=0, sticky=tk.W, pady=2)
            ttk.Label(info_frame, text=start_time).grid(row=3, column=1, sticky=tk.W, pady=2, padx=(10,0))
            state_obj = create_state(group_id, status, self.db)
            remaining, _ = state_obj.get_remaining_time()
            ttk.Label(info_frame, text="状态剩余时间:").grid(row=4, column=0, sticky=tk.W, pady=2)
            ttk.Label(info_frame, text=remaining).grid(row=4, column=1, sticky=tk.W, pady=2, padx=(10,0))
        ttk.Label(info_frame, text="金条总量:").grid(row=5, column=0, sticky=tk.W, pady=2)
        ttk.Label(info_frame, text=str(total_gold)).grid(row=5, column=1, sticky=tk.W, pady=2, padx=(10,0))
        ttk.Label(info_frame, text="平均周积分:").grid(row=6, column=0, sticky=tk.W, pady=2)
        ttk.Label(info_frame, text=str(avg_score)).grid(row=6, column=1, sticky=tk.W, pady=2, padx=(10,0))
        ttk.Label(info_frame, text="周积分总量:").grid(row=7, column=0, sticky=tk.W, pady=2)
        ttk.Label(info_frame, text=str(total_weekly)).grid(row=7, column=1, sticky=tk.W, pady=2, padx=(10,0))

        # 成员列表框架
        member_frame = ttk.LabelFrame(main_frame, text="组成员（单击周常列切换状态）", padding=10)
        member_frame.pack(fill=tk.BOTH, expand=True, pady=(0, 15))

        # 排序框架
        sort_frame = ttk.Frame(member_frame)
        sort_frame.pack(fill=tk.X, pady=(0, 5))
        ttk.Label(sort_frame, text="排序方式：").pack(side=tk.LEFT)
        sort_var = tk.StringVar(value="按名称")
        sort_combo = ttk.Combobox(sort_frame, textvariable=sort_var,
                                values=["按名称", "金条升序", "金条降序"],
                                state="readonly", width=12)
        sort_combo.pack(side=tk.LEFT, padx=5)

        # 创建表格
        columns = ("name", "manor", "status", "gold", "weekly_raid", "alliance", "iron_hand", "remark")
        tree = ttk.Treeview(member_frame, columns=columns, show="headings", height=15)
        tree.heading("name", text="角色名")
        tree.heading("manor", text="庄园")
        tree.heading("status", text="状态")
        tree.heading("gold", text="金条")
        tree.heading("weekly_raid", text="周本")
        tree.heading("alliance", text="联盟")
        tree.heading("iron_hand", text="铁手")
        tree.heading("remark", text="备注")
        tree.column("name", width=140)
        tree.column("manor", width=60, anchor="center")
        tree.column("status", width=90, anchor="center")
        tree.column("gold", width=80, anchor="center")
        tree.column("weekly_raid", width=90, anchor="center")
        tree.column("alliance", width=90, anchor="center")
        tree.column("iron_hand", width=90, anchor="center")
        tree.column("remark", width=200)

        scroll_y = ttk.Scrollbar(member_frame, orient=tk.VERTICAL, command=tree.yview)
        tree.configure(yscrollcommand=scroll_y.set)

        tree.tag_configure('banned', foreground='red')
        tree.tag_configure('highlight', background='#FFFACD')

        # ========== 按钮区域 ==========
        btn_frame = ttk.Frame(member_frame)
        btn_frame.pack(fill=tk.X, pady=(0, 8))

        ttk.Button(btn_frame, text="🔄 刷新",
                command=lambda: refresh_member_display(),
                style="Accent.TButton").pack(side=tk.LEFT, padx=2)

        ttk.Button(btn_frame, text="📋 组内周常完成情况",
                command=lambda: self._open_group_weekly_task(dialog, group_id),
                style="Accent.TButton").pack(side=tk.LEFT, padx=2)

        ttk.Button(btn_frame, text="📥 成员导入",
                command=lambda: self._import_members_to_group(group_id, group_name, dialog),
                style="Accent.TButton").pack(side=tk.LEFT, padx=2)

        ttk.Button(btn_frame, text="🔄 角色转移",
                command=lambda: self._transfer_members(group_id, group_name, dialog),
                style="Accent.TButton").pack(side=tk.LEFT, padx=2)

        ttk.Button(btn_frame, text="🔒 封交易标记",
                command=lambda: self._toggle_member_trade_banned(dialog, True),
                style="Danger.TButton").pack(side=tk.LEFT, padx=2)

        ttk.Button(btn_frame, text="✅ 取消封交易标记",
                command=lambda: self._toggle_member_trade_banned(dialog, False),
                style="Success.TButton").pack(side=tk.LEFT, padx=2)

        ttk.Button(btn_frame, text="🗑️ 删除选中",
                command=lambda: self._delete_group_members(group_id, group_name, tree),
                style="Danger.TButton").pack(side=tk.LEFT, padx=2)

        ttk.Button(btn_frame, text="关闭", command=on_group_close,
                style="Accent.TButton").pack(side=tk.RIGHT, padx=2)

        # 表格 pack
        tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scroll_y.pack(side=tk.RIGHT, fill=tk.Y)

        # 查询并填充数据
        members = self.db.fetch_all("""
            SELECT id, name, status, trade_banned, gold, weekly_raid_completed, alliance_completed, iron_hand_completed, remark, weekly_limit, manor_level
            FROM roles WHERE parent_group_id=? ORDER BY name
        """, (group_id,))
        dialog.raw_members = members

        def refresh_member_display():
            for item in tree.get_children():
                tree.delete(item)
            sort_key = sort_var.get()
            data = dialog.raw_members[:]
            if sort_key == "按名称":
                data.sort(key=lambda x: x[1])
            elif sort_key == "金条升序":
                data.sort(key=lambda x: x[4])
            else:
                data.sort(key=lambda x: x[4], reverse=True)
            for member_id, name, sts, tb, gold, raid, alliance, iron, remark, limit, manor in data:
                raid_str = "✅ 完成" if raid else "❌ 未完成"
                if limit == 600:
                    alliance_str = "✅ 完成" if alliance else "❌ 未完成"
                else:
                    alliance_str = "-"
                iron_str = "✅ 完成" if iron else "❌ 未完成"
                manor_display = str(manor) if manor is not None else "0"
                values = (name, manor_display, sts, gold, raid_str, alliance_str, iron_str, remark)
                tags = ('banned',) if tb else ()
                tree.insert("", tk.END, iid=str(member_id), values=values, tags=tags)

        sort_combo.bind("<<ComboboxSelected>>", lambda e: refresh_member_display())
        refresh_member_display()

        # 高亮定位
        if highlight_member_id:
            target_iid = str(highlight_member_id)
            for child in tree.get_children():
                if child == target_iid:
                    tree.selection_set(child)
                    tree.see(child)
                    tree.item(child, tags=('highlight',))
                    def reset_highlight():
                        current_tags = tree.item(child, 'tags')
                        new_tags = tuple(t for t in current_tags if t != 'highlight')
                        tree.item(child, tags=new_tags)
                    dialog.after(3000, reset_highlight)
                    break

        # 单击切换周常状态
        def on_tree_click(event):
            region = tree.identify_region(event.x, event.y)
            if region != "cell":
                return
            column = tree.identify_column(event.x)
            if column not in ("#5", "#6", "#7"):
                return
            item = tree.identify_row(event.y)
            if not item:
                return
            role_id = int(item)
            values = tree.item(item, "values")
            col_index = {"#5": 4, "#6": 5, "#7": 6}[column]
            current_text = values[col_index]
            if current_text == "-":
                return
            field_map = {
                "#5": "weekly_raid_completed",
                "#6": "alliance_completed",
                "#7": "iron_hand_completed"
            }
            field = field_map[column]
            row = self.db.fetch_one(f"SELECT {field} FROM roles WHERE id=?", (role_id,))
            if not row:
                return
            new_val = 1 if row[0] == 0 else 0
            self.db.execute(f"UPDATE roles SET {field}=? WHERE id=?", (new_val, role_id))
            refresh_member_display()
            if hasattr(self, 'parent') and hasattr(self.parent, 'update_status_lists'):
                self.parent.update_status_lists()
            if hasattr(self, '_refresh_list'):
                self._refresh_list()

        tree.bind("<Button-1>", on_tree_click)

        # 双击打开详情
        tree.bind("<Double-1>", lambda e: self._on_member_double_click(tree))

        disable_all_buttons_focus(dialog)

    # ========== 新增辅助方法：打开组内周常完成情况窗口 ==========
    def _open_group_weekly_task(self, parent, group_id):
        """打开只显示当前组内角色的周常完成情况窗口"""
        WeeklyTaskWindow(parent, group_id=group_id)
    
    def _get_main_interface(self):
        """向上递归查找拥有 refresh_visible_panels 方法的父级对象"""
        obj = self
        while obj:
            if hasattr(obj, 'refresh_visible_panels'):
                return obj
            # 尝试常见的父级属性名
            parent = getattr(obj, 'parent', None) or getattr(obj, 'master', None)
            if parent is obj:  # 防止死循环
                break
            obj = parent
        return None

    # ========== 以下方法保持不变（仅 _on_member_double_click 使用 iid） ==========
    def _on_member_double_click(self, tree):
        selection = tree.selection()
        if not selection:
            return
        item = selection[0]
        member_id = int(item)
        self._show_role_details_by_id(member_id)

    def _toggle_member_trade_banned(self, dialog: tk.Toplevel, set_banned: bool):
        tree = None
        for child in dialog.winfo_children():
            if isinstance(child, ttk.Frame):
                for sub in child.winfo_children():
                    if isinstance(sub, ttk.LabelFrame):
                        for sub2 in sub.winfo_children():
                            if isinstance(sub2, ttk.Treeview):
                                tree = sub2
                                break
        if not tree:
            return

        selected = tree.selection()
        if not selected:
            messagebox.showwarning("提示", "请选择要操作的角色", parent=dialog)
            return

        now_str = datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')
        group_id = None
        for item in selected:
            member_id = int(item)
            row = self.db.fetch_one("SELECT parent_group_id FROM roles WHERE id=?", (member_id,))
            if not row:
                messagebox.showerror("错误", f"角色 ID {member_id} 不存在，可能已被删除。", parent=dialog)
                continue
            if set_banned:
                self.db.execute("UPDATE roles SET trade_banned=1, trade_banned_time=? WHERE id=?", (now_str, member_id))
            else:
                self.db.execute("UPDATE roles SET trade_banned=0, trade_banned_time=NULL WHERE id=?", (member_id,))
            group_id = row[0]

        if group_id is None:
            messagebox.showwarning("提示", "没有有效角色被处理。", parent=dialog)
            return

        members = self.db.fetch_all("""
            SELECT id, name, status, trade_banned, gold, weekly_raid_completed, alliance_completed, iron_hand_completed, remark, weekly_limit, manor_level
            FROM roles WHERE parent_group_id=? ORDER BY name
        """, (group_id,))
        tree.delete(*tree.get_children())
        tree.tag_configure('banned', foreground='red')
        for mid, name, sts, tb, gold, raid, alliance, iron, remark, limit, manor in members:
            raid_str = "✅ 完成" if raid else "❌ 未完成"
            if limit == 600:
                alliance_str = "✅ 完成" if alliance else "❌ 未完成"
            else:
                alliance_str = "-"
            iron_str = "✅ 完成" if iron else "❌ 未完成"
            manor_display = str(manor) if manor is not None else "0"
            values = (name, manor_display, sts, gold, raid_str, alliance_str, iron_str, remark)
            tags = ('banned',) if tb else ()
            tree.insert("", tk.END, iid=str(mid), values=values, tags=tags)

        messagebox.showinfo("操作成功", f"已{'标记' if set_banned else '取消标记'} {len(selected)} 个角色", parent=dialog)

    def _delete_group_members(self, group_id: int, group_name: str, tree):
        selected = tree.selection()
        if not selected:
            messagebox.showwarning("提示", "请选择要删除的成员", parent=tree)
            return
        member_ids = [int(item) for item in selected]
        member_names = [self._get_display_name(None, rid) for rid in member_ids]
        confirm = messagebox.askyesno("确认删除",
                                      f"确定要永久删除以下 {len(selected)} 个成员吗？\n" +
                                      "\n".join([f"• {name}" for name in member_names]),
                                      parent=tree)
        if not confirm:
            return
        for rid in member_ids:
            self.db.execute("DELETE FROM roles WHERE id=?", (rid,))
        tree.delete(*selected)
        messagebox.showinfo("删除完成", f"已成功删除 {len(selected)} 个成员", parent=tree)

    def _import_members_to_group(self, group_id: int, group_name: str, parent_dialog: tk.Toplevel):
        external_roles = self.db.fetch_all("SELECT id, original_name, server FROM roles WHERE is_group=0 AND parent_group_id=0 ORDER BY original_name")
        if not external_roles:
            messagebox.showinfo("提示", "当前没有组外角色可导入", parent=parent_dialog)
            return

        # 获取目标组的当前类型
        group_type = self._get_group_server_type(group_id)
        if group_type is not None:
            # 如果组已有成员，过滤掉类型不匹配的角色
            filtered = []
            for rid, name, server in external_roles:
                is_coop = self.db.is_server_coop(server)
                if group_type == 'coop' and not is_coop:
                    continue
                if group_type == 'classic' and is_coop:
                    continue
                filtered.append((rid, name, server))
            if not filtered:
                type_display = "共创服" if group_type == 'coop' else "经典服"
                messagebox.showinfo("提示", f"该组是{type_display}组，没有可导入的匹配类型角色", parent=parent_dialog)
                return
            external_roles = filtered

        dialog = tk.Toplevel(parent_dialog)
        dialog.title(f"选择要导入到 {group_name} 的角色")
        dialog.geometry("500x400")
        dialog.transient(parent_dialog)
        dialog.grab_set()
        main_frame = ttk.Frame(dialog, padding=15)
        main_frame.pack(fill=tk.BOTH, expand=True)
        ttk.Label(main_frame, text="请选择要导入的角色（可多选）:", font=('Segoe UI', 10, 'bold')).pack(anchor=tk.W, pady=(0,10))
        listbox = tk.Listbox(main_frame, selectmode=tk.MULTIPLE, font=('Segoe UI', 11), height=15)
        scrollbar = ttk.Scrollbar(main_frame, orient=tk.VERTICAL, command=listbox.yview)
        listbox.configure(yscrollcommand=scrollbar.set)
        listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        role_items = []
        for rid, name, server in external_roles:
            display = f"{name} ({server})"
            listbox.insert(tk.END, display)
            role_items.append((rid, name, server))

        btn_frame = ttk.Frame(main_frame)
        btn_frame.pack(fill=tk.X, pady=10)
        def confirm():
            selections = listbox.curselection()
            if not selections:
                messagebox.showwarning("提示", "请至少选择一个角色", parent=dialog)
                return
            selected_roles = [role_items[i] for i in selections]

            # 再次检查类型（防止用户在打开对话框后改变组类型）
            current_group_type = self._get_group_server_type(group_id)
            if current_group_type is not None:
                for rid, name, server in selected_roles:
                    is_coop = self.db.is_server_coop(server)
                    if current_group_type == 'coop' and not is_coop:
                        messagebox.showerror("错误", f"角色 {name} 是经典服，不能加入共创服组", parent=dialog)
                        return
                    if current_group_type == 'classic' and is_coop:
                        messagebox.showerror("错误", f"角色 {name} 是共创服，不能加入经典服组", parent=dialog)
                        return

            success = 0
            for rid, name, server in selected_roles:
                try:
                    self.db.execute("UPDATE roles SET parent_group_id=? WHERE id=?", (group_id, rid))
                    success += 1
                except Exception as e:
                    logging.error(f"导入成员 {name} 失败: {e}")
            dialog.destroy()
            parent_dialog.destroy()
            self._show_group_details(group_id, group_name, self)
            if hasattr(self, 'update_status_lists'):
                self.update_status_lists()
            if hasattr(self, '_refresh_list'):
                self._refresh_list()
            messagebox.showinfo("导入完成", f"成功导入 {success}/{len(selected_roles)} 个成员", parent=self)
        ttk.Button(btn_frame, text="确认导入", command=confirm, style="Accent.TButton").pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="取消", command=dialog.destroy).pack(side=tk.RIGHT, padx=5)
        disable_all_buttons_focus(dialog)
    

    def _transfer_members(self, group_id: int, group_name: str, parent_dialog: tk.Toplevel):
        tree = getattr(parent_dialog, 'tree', None)
        if tree is None:
            def find_tree(widget):
                for child in widget.winfo_children():
                    if isinstance(child, ttk.Treeview):
                        return child
                    result = find_tree(child)
                    if result:
                        return result
                return None
            tree = find_tree(parent_dialog)
            if tree:
                parent_dialog.tree = tree
            else:
                messagebox.showerror("错误", "无法找到成员列表，请关闭窗口后重试。", parent=parent_dialog)
                return

        selected_indices = tree.selection()
        if not selected_indices:
            messagebox.showwarning("提示", "请先选择要转移的角色", parent=parent_dialog)
            return

        selected_members = []
        for item in selected_indices:
            member_id = int(item)
            member_name = self._get_display_name(None, member_id)
            selected_members.append((member_id, member_name))

        if not selected_members:
            messagebox.showwarning("提示", "所选角色无效", parent=parent_dialog)
            return

        other_groups = self.db.fetch_all(
            "SELECT id, original_name, name FROM roles WHERE is_group=1 AND id != ? ORDER BY original_name",
            (group_id,)
        )
        group_options = ["（移出组）"]
        group_ids = [0]
        for gid, oname, name in other_groups:
            display = oname if oname else name
            group_options.append(display)
            group_ids.append(gid)

        dialog = tk.Toplevel(parent_dialog)
        dialog.title("角色转移")
        dialog.geometry("450x400")
        dialog.transient(parent_dialog)
        dialog.grab_set()

        main_frame = ttk.Frame(dialog, padding=15)
        main_frame.pack(fill=tk.BOTH, expand=True)

        ttk.Label(main_frame, text=f"将以下 {len(selected_members)} 个角色转移或移出组:", font=('Segoe UI', 10, 'bold')).pack(anchor=tk.W, pady=(0,10))
        member_text = "\n".join([f"• {name}" for _, name in selected_members])
        ttk.Label(main_frame, text=member_text, font=('Segoe UI', 10), justify=tk.LEFT).pack(anchor=tk.W, pady=(0,15))

        ttk.Label(main_frame, text="选择目标组（或移出组）:").pack(anchor=tk.W, pady=5)
        group_var = tk.StringVar()
        group_combo = ttk.Combobox(main_frame, textvariable=group_var, state="readonly", font=('Segoe UI', 11))
        group_combo['values'] = group_options
        group_combo.pack(fill=tk.X, pady=5)
        group_combo.current(0)

        btn_frame = ttk.Frame(main_frame)
        btn_frame.pack(fill=tk.X, pady=10)

        def confirm():
            selected_index = group_combo.current()
            if selected_index < 0:
                messagebox.showwarning("提示", "请选择一个目标", parent=dialog)
                return
            target_group_id = group_ids[selected_index]
            target_desc = "移出组" if target_group_id == 0 else group_options[selected_index]

            # 如果目标不是移出组，检查类型兼容性
            if target_group_id != 0:
                # 获取目标组的类型
                target_type = self._get_group_server_type(target_group_id)
                if target_type is not None:
                    for mid, _ in selected_members:
                        row = self.db.fetch_one("SELECT server FROM roles WHERE id=?", (mid,))
                        if row:
                            is_coop = self.db.is_server_coop(row[0])
                            if target_type == 'coop' and not is_coop:
                                messagebox.showerror("错误", f"角色 {self._get_display_name(None, mid)} 是经典服，不能加入共创服组", parent=dialog)
                                return
                            if target_type == 'classic' and is_coop:
                                messagebox.showerror("错误", f"角色 {self._get_display_name(None, mid)} 是共创服，不能加入经典服组", parent=dialog)
                                return

            action = "移出组" if target_group_id == 0 else "转移到组"
            if not messagebox.askyesno("确认操作",
                                        f"确定要将选中的 {len(selected_members)} 个角色{action}到“{target_desc}”吗？",
                                        parent=dialog):
                return

            success = 0
            for mid, _ in selected_members:
                try:
                    self.db.execute("UPDATE roles SET parent_group_id=? WHERE id=?", (target_group_id, mid))
                    success += 1
                except Exception as e:
                    logging.error(f"转移/移出成员失败: {e}")
                    messagebox.showerror("错误", f"处理角色 ID {mid} 时出错：{str(e)}", parent=dialog)
                    return

            dialog.destroy()
            parent_dialog.destroy()

            main_win = self.parent if hasattr(self, 'parent') else self.winfo_toplevel()
            self._show_group_details(group_id, group_name, main_win)

            if hasattr(self, 'parent') and hasattr(self.parent, 'update_status_lists'):
                self.parent.update_status_lists()
            if hasattr(self, '_refresh_list'):
                self._refresh_list()

            messagebox.showinfo("操作完成", f"成功处理 {success}/{len(selected_members)} 个角色", parent=main_win)

        ttk.Button(btn_frame, text="确认", command=confirm, style="Accent.TButton").pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="取消", command=dialog.destroy).pack(side=tk.RIGHT, padx=5)
        disable_all_buttons_focus(dialog)
    

    def _get_display_name(self, db_name: str, role_id: int = None) -> str:
        if role_id:
            row = self.db.fetch_one("SELECT original_name FROM roles WHERE id=?", (role_id,))
            if row and row[0]:
                return row[0]
        if db_name is None:
            return ""
        if "(" in db_name and ")" in db_name:
            return db_name.split("(")[0]
        return db_name

    def _get_group_total_gold(self, group_id: int) -> int:
        members = self.db.fetch_all("SELECT gold FROM roles WHERE parent_group_id=?", (group_id,))
        if not members:
            return 0
        return sum(m[0] for m in members)

    def _get_group_avg_weekly_score(self, group_id: int) -> int:
        members = self.db.fetch_all("SELECT weekly_score FROM roles WHERE parent_group_id=? AND is_group=0", (group_id,))
        if not members:
            return 0
        total = sum(raw_score or 0 for raw_score, in members)
        return total // len(members)

    def _get_group_total_weekly_score(self, group_id: int) -> int:
        members = self.db.fetch_all("SELECT weekly_score FROM roles WHERE parent_group_id=? AND is_group=0", (group_id,))
        if not members:
            return 0
        return sum(raw_score or 0 for raw_score, in members)
    def _get_group_server_type(self, group_id: int) -> Optional[str]:
        """
        获取组的服务器类型：'classic' 表示纯经典服，'coop' 表示纯共创服，
        如果组内无成员或无法判断则返回 None。
        """
        members = self.db.fetch_all("SELECT server FROM roles WHERE parent_group_id=? AND is_group=0", (group_id,))
        if not members:
            return None
        # 检查所有成员是否都是共创服（忽略空服务器）
        has_classic = False
        has_coop = False
        for (srv,) in members:
            if not srv:
                continue
            if self.db.is_server_coop(srv):
                has_coop = True
            else:
                has_classic = True
        if has_coop and not has_classic:
            return 'coop'
        elif has_classic and not has_coop:
            return 'classic'
        else:
            # 混合或无法判断
            return None


# ------------------------ 窗口导入对话框 ------------------------
class ImportWindowsDialog(tk.Toplevel):
    """从窗口导入角色对话框 - 支持覆盖/添加到组/萌芽计划，组选择支持新建组（下拉列表第一位）"""

    def __init__(self, parent):
        super().__init__(parent)
        self.parent = parent
        self.title("从窗口导入角色")
        self.geometry("700x500")
        self.minsize(600, 400)
        self.transient(parent)
        self.grab_set()

        if not WIN32_AVAILABLE:
            ttk.Label(self, text="错误：未安装 pywin32 库或当前系统不是 Windows，无法使用在线导入功能。\n请运行: pip install pywin32 (仅Windows)",
                      foreground="red", font=('微软雅黑', 12)).pack(expand=True)
            ttk.Button(self, text="关闭", command=self.destroy).pack(pady=10)
            return

        self.current_pid = os.getpid()
        self.window_list = []
        self.selected = {}

        self._create_widgets()
        self._refresh_window_list()

    # -------------------- UI 构建 --------------------
    def _create_widgets(self):
        main_frame = ttk.Frame(self, padding=10)
        main_frame.pack(fill=tk.BOTH, expand=True)

        left_frame = ttk.Frame(main_frame)
        left_frame.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(0, 10))

        btn_refresh = ttk.Button(left_frame, text="🔄 刷新", command=self._refresh_window_list,
                                 style="Accent.TButton")
        btn_refresh.pack(anchor="w", pady=(0, 5))

        # 修改：show="headings" 移除空列
        columns = ("select", "window")
        self.tree = ttk.Treeview(left_frame, columns=columns, show="headings", height=20)
        self.tree.heading("select", text="选择", anchor="center")
        self.tree.heading("window", text="窗口标题", anchor="w")
        self.tree.column("select", width=50, anchor="center")
        self.tree.column("window", width=300, anchor="w")

        scrollbar = ttk.Scrollbar(left_frame, orient=tk.VERTICAL, command=self.tree.yview)
        self.tree.configure(yscrollcommand=scrollbar.set)
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        self.tree.bind("<Button-1>", self._on_tree_click)

        right_frame = ttk.Frame(main_frame)
        right_frame.pack(side=tk.RIGHT, fill=tk.Y, padx=(10, 0))

        ttk.Button(right_frame, text="取消", command=self.destroy,
                style="Accent.TButton").pack(pady=5, fill=tk.X)
        ttk.Button(right_frame, text="重置", command=self._reset_selection,
                style="Accent.TButton").pack(pady=5, fill=tk.X)
        ttk.Button(right_frame, text="全选", command=self._select_all_windows,
                style="Accent.TButton").pack(pady=5, fill=tk.X)

        # 覆盖角色（与添加到组、萌芽计划互斥）
        self.overwrite_var = tk.BooleanVar(value=False)
        self.overwrite_cb = ttk.Checkbutton(right_frame, text="覆盖角色", variable=self.overwrite_var,
                                            command=self._on_overwrite_toggle)
        self.overwrite_cb.pack(pady=5, fill=tk.X)

        # 添加到组
        self.add_to_group_var = tk.BooleanVar(value=False)
        self.add_to_group_cb = ttk.Checkbutton(right_frame, text="添加到组", variable=self.add_to_group_var,
                                            command=self._on_add_to_group_toggle)
        self.add_to_group_cb.pack(pady=5, fill=tk.X)

        # 导入为萌芽计划
        self.as_sprout_var = tk.BooleanVar(value=False)
        self.as_sprout_cb = ttk.Checkbutton(right_frame, text="🌱 导入为萌芽计划", variable=self.as_sprout_var,
                                            command=self._on_as_sprout_toggle)
        self.as_sprout_cb.pack(pady=5, fill=tk.X)

        add_frame = ttk.Frame(right_frame)
        add_frame.pack(pady=5, fill=tk.X)
        ttk.Button(add_frame, text="添加", command=self._on_add,
                style="Success.TButton").pack(fill=tk.X)

    # -------------------- 窗口列表操作 --------------------
    def _refresh_window_list(self):
        for item in self.tree.get_children():
            self.tree.delete(item)
        self.window_list.clear()
        self.selected.clear()

        def enum_callback(hwnd, windows):
            if not win32gui.IsWindowVisible(hwnd):
                return
            length = win32gui.GetWindowTextLength(hwnd)
            if length == 0:
                return
            window_text = win32gui.GetWindowText(hwnd)
            if ".crdownload" in window_text.lower():
                return
            _, pid = win32process.GetWindowThreadProcessId(hwnd)
            if pid == self.current_pid:
                return
            ex_style = win32gui.GetWindowLong(hwnd, win32con.GWL_EXSTYLE)
            if ex_style & win32con.WS_EX_TOOLWINDOW:
                return
            windows.append((hwnd, window_text))

        windows = []
        win32gui.EnumWindows(enum_callback, windows)
        windows.sort(key=lambda x: x[1])

        for hwnd, title in windows:
            if "明日之后" in title:
                self.window_list.append((hwnd, title))
                self.selected[hwnd] = False
                self.tree.insert("", "end", iid=str(hwnd), values=("□", f"🪟 {title}"))

        self._update_overwrite_checkbox_state()

    def _on_tree_click(self, event):
        region = self.tree.identify_region(event.x, event.y)
        if region != "cell":
            return
        item = self.tree.identify_row(event.y)
        if not item:
            return
        hwnd = int(item)
        self.selected[hwnd] = not self.selected.get(hwnd, False)
        new_symbol = "☑" if self.selected[hwnd] else "□"
        self.tree.set(item, column="select", value=new_symbol)
        self._update_overwrite_checkbox_state()

    def _reset_selection(self):
        for hwnd, sel in self.selected.items():
            if sel:
                self.selected[hwnd] = False
                self.tree.set(str(hwnd), column="select", value="□")
        self._update_overwrite_checkbox_state()

    def _select_all_windows(self):
        any_selected = any(self.selected.values())
        if any_selected:
            for hwnd in self.selected:
                self.selected[hwnd] = False
                self.tree.set(str(hwnd), column="select", value="□")
        else:
            for hwnd in self.selected:
                self.selected[hwnd] = True
                self.tree.set(str(hwnd), column="select", value="☑")
        self._update_overwrite_checkbox_state()

    # -------------------- 复选框互斥逻辑 --------------------
    def _update_overwrite_checkbox_state(self):
        selected_count = sum(1 for sel in self.selected.values() if sel)
        if selected_count != 1:
            self.overwrite_var.set(False)
            self.overwrite_cb.config(state=tk.DISABLED)
            if self.add_to_group_cb.instate(['disabled']):
                self.add_to_group_cb.config(state=tk.NORMAL)
        else:
            self.overwrite_cb.config(state=tk.NORMAL)

    def _on_overwrite_toggle(self):
        if self.overwrite_var.get():
            self.add_to_group_var.set(False)
            self.add_to_group_cb.config(state=tk.DISABLED)
            self.as_sprout_var.set(False)
            self.as_sprout_cb.config(state=tk.DISABLED)
        else:
            if self.add_to_group_cb.instate(['disabled']):
                self.add_to_group_cb.config(state=tk.NORMAL)
            self.as_sprout_cb.config(state=tk.NORMAL)

    def _on_add_to_group_toggle(self):
        if self.add_to_group_var.get():
            self.overwrite_var.set(False)
            self.overwrite_cb.config(state=tk.DISABLED)
        else:
            selected_count = sum(1 for sel in self.selected.values() if sel)
            if selected_count == 1:
                self.overwrite_cb.config(state=tk.NORMAL)

    def _on_as_sprout_toggle(self):
        if self.as_sprout_var.get():
            self.overwrite_var.set(False)
            self.overwrite_cb.config(state=tk.DISABLED)
        else:
            selected_count = sum(1 for sel in self.selected.values() if sel)
            if selected_count == 1:
                self.overwrite_cb.config(state=tk.NORMAL)

    # -------------------- 辅助功能 --------------------
    def _parse_title(self, title: str) -> Tuple[str, str]:
        role_name, server, _scene = parse_game_window_title(title)
        if role_name and server:
            return role_name, server
        if "明日之后" not in title:
            return title, "未知"
        base = title[:title.rfind("明日之后")].rstrip().rstrip("-").rstrip()
        return (base or title), "未知"

    # -------------------- 覆盖角色相关 --------------------
    def _overwrite_role(self, hwnd, role_name, server):
        target_id = self._select_target_role(server, role_name)
        if target_id is None:
            return False

        target_info = self.parent.db.fetch_one(
            "SELECT id, parent_group_id FROM roles WHERE id=?", (target_id,)
        )
        if not target_info:
            messagebox.showerror("错误", "目标角色不存在！", parent=self)
            return False

        target_id, target_parent_group_id = target_info
        target_name = self.parent._get_display_name(None, target_id)
        confirm_msg = f"确定要用窗口角色 '{role_name}' 覆盖角色 '{target_name}' 吗？\n\n"
        confirm_msg += "覆盖后，目标角色的所有数据（模式、状态、金条等）将被替换为窗口角色的数据，"
        confirm_msg += "但保留其所属组关系。此操作不可撤销！"
        if not messagebox.askyesno("确认覆盖", confirm_msg, parent=self):
            return False

        data = {
            'name': f"{role_name}({server})",
            'mode': Mode.NORMAL,
            'status': Status.NONE,
            'start_time': None,
            'is_group': 0,
            'parent_group_id': target_parent_group_id,
            'trade_banned': 0,
            'sprout_used': 0,
            'trade_banned_time': None,
            'gold': 0,
            'weekly_score': 0,
            'server': server,
            'original_name': role_name,
            'weekly_limit': 600
        }

        try:
            self.parent.db.execute(
                """UPDATE roles SET name=?, mode=?, status=?, start_time=?, is_group=?,
                   parent_group_id=?, trade_banned=?, sprout_used=?, trade_banned_time=?,
                   gold=?, weekly_score=?, server=?, original_name=?, weekly_limit=? WHERE id=?""",
                (data['name'], data['mode'], data['status'], data['start_time'],
                 data['is_group'], data['parent_group_id'], data['trade_banned'],
                 data['sprout_used'], data['trade_banned_time'], data['gold'],
                 data['weekly_score'], data['server'], data['original_name'], data['weekly_limit'], target_id)
            )
            self.parent.update_status_lists()
            self.parent.refresh_visible_panels()
            messagebox.showinfo("覆盖成功", f"角色 '{role_name}' 已成功覆盖到 '{target_name}'", parent=self)
            return True
        except Exception as e:
            messagebox.showerror("覆盖失败", f"覆盖角色时出错：{str(e)}", parent=self)
            logging.error(f"覆盖角色失败: {e}")
            return False

    def _select_target_role(self, server: str, exclude_name: str = None):
        roles = self.parent.db.fetch_all(
            "SELECT id, original_name, server, parent_group_id FROM roles WHERE server=? AND is_group=0",
            (server,)
        )
        if exclude_name:
            roles = [r for r in roles if r[1] != exclude_name]
        if not roles:
            messagebox.showinfo("提示", f"服务器 '{server}' 下没有可覆盖的角色", parent=self)
            return None

        dialog = tk.Toplevel(self)
        dialog.title("选择要覆盖的角色")
        dialog.geometry("500x400")
        dialog.transient(self)
        dialog.grab_set()

        main_frame = ttk.Frame(dialog, padding=10)
        main_frame.pack(fill=tk.BOTH, expand=True)

        search_frame = ttk.Frame(main_frame)
        search_frame.pack(fill=tk.X, pady=(0, 10))
        ttk.Label(search_frame, text="搜索角色:").pack(side=tk.LEFT, padx=5)
        search_var = tk.StringVar()
        search_entry = ttk.Entry(search_frame, textvariable=search_var)
        search_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=5)
        search_entry.focus_set()

        listbox_frame = ttk.Frame(main_frame)
        listbox_frame.pack(fill=tk.BOTH, expand=True)
        scrollbar = ttk.Scrollbar(listbox_frame)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        listbox = tk.Listbox(listbox_frame, yscrollcommand=scrollbar.set, font=('Segoe UI', 11))
        listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.config(command=listbox.yview)

        role_items = []
        for rid, name, srv, parent_gid in roles:
            display = name
            if parent_gid != 0:
                group_info = self.parent.db.fetch_one("SELECT original_name FROM roles WHERE id=?", (parent_gid,))
                if group_info and group_info[0]:
                    display = f"{name} (组: {group_info[0]})"
                else:
                    display = f"{name} (组内)"
            role_items.append((rid, display, parent_gid))

        def refresh_list():
            keyword = search_var.get().strip().lower()
            listbox.delete(0, tk.END)
            nonlocal current_items
            current_items = [(rid, display) for rid, display, _ in role_items if keyword in display.lower()]
            for rid, display in current_items:
                listbox.insert(tk.END, display)

        current_items = []
        refresh_list()

        def on_search(*args):
            refresh_list()
        search_var.trace("w", on_search)

        def on_double_click(event):
            selection = listbox.curselection()
            if selection:
                idx = selection[0]
                if idx < len(current_items):
                    rid = current_items[idx][0]
                    dialog.destroy()
                    self._selected_target_id = rid
        listbox.bind("<Double-1>", on_double_click)

        btn_frame = ttk.Frame(main_frame)
        btn_frame.pack(fill=tk.X, pady=10)
        ttk.Button(btn_frame, text="确认", command=lambda: self._confirm_target(dialog, listbox, current_items),
                   style="Accent.TButton").pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="取消", command=dialog.destroy).pack(side=tk.RIGHT, padx=5)

        self._selected_target_id = None
        self.wait_window(dialog)
        return self._selected_target_id

    def _confirm_target(self, dialog, listbox, current_items):
        selection = listbox.curselection()
        if not selection:
            messagebox.showwarning("提示", "请选择要覆盖的角色", parent=dialog)
            return
        idx = selection[0]
        if idx >= len(current_items):
            messagebox.showerror("错误", "无效选择", parent=dialog)
            return
        rid = current_items[idx][0]
        self._selected_target_id = rid
        dialog.destroy()

    # -------------------- 组选择核心（新建组在下拉列表第一位）--------------------
    def _select_or_create_group(self):
        """让用户选择现有组或创建新组，返回 (group_id, group_name, mode, status, start_time)"""
        all_groups = self.parent.db.fetch_all("SELECT id, name FROM roles WHERE is_group=1 ORDER BY name")
        # 构建选项列表，第一项为“➕ 新建组”
        group_names = ["➕ 新建组"] + [g[1] for g in all_groups]

        dialog = tk.Toplevel(self)
        dialog.title("选择或创建组")
        dialog.geometry("400x180")
        dialog.transient(self)
        dialog.grab_set()

        main_frame = ttk.Frame(dialog, padding=15)
        main_frame.pack(fill=tk.BOTH, expand=True)

        ttk.Label(main_frame, text="请选择要加入的组，或选择「新建组」创建新组：").pack(anchor=tk.W, pady=5)

        group_var = tk.StringVar()
        group_combo = ttk.Combobox(main_frame, textvariable=group_var, state="readonly", width=30)
        group_combo['values'] = group_names
        group_combo.current(0)   # 默认选中“新建组”
        group_combo.pack(fill=tk.X, pady=5)

        btn_frame = ttk.Frame(main_frame)
        btn_frame.pack(fill=tk.X, pady=10)

        result = [None, None, None, None, None]  # id, name, mode, status, start_time

        def confirm():
            selected = group_var.get()
            if not selected:
                messagebox.showwarning("提示", "请选择一个选项", parent=dialog)
                return

            # 处理“新建组”
            if selected == "➕ 新建组":
                new_name = simpledialog.askstring("新建组", "请输入新组的名称：", parent=dialog)
                if not new_name:
                    return
                # 检查是否已存在同名组
                existing = self.parent.db.fetch_one("SELECT id FROM roles WHERE name=? AND is_group=1", (new_name,))
                if existing:
                    messagebox.showerror("错误", f"组 '{new_name}' 已存在，请直接选择。", parent=dialog)
                    return
                # 默认模式为正常模式，状态无状态
                mode = Mode.NORMAL
                status = Status.NONE
                start_time = None
                data = {
                    'name': new_name,
                    'mode': mode,
                    'status': status,
                    'start_time': start_time,
                    'is_group': 1,
                    'parent_group_id': 0,
                    'trade_banned': 0,
                    'sprout_used': 0,
                    'trade_banned_time': None,
                    'gold': 0,
                    'weekly_score': 0,
                    'server': "",
                    'original_name': new_name,
                    'weekly_limit': 600
                }
                try:
                    new_id = self.parent.db.insert_or_update_role(data)
                    result[0] = new_id
                    result[1] = new_name
                    result[2] = mode
                    result[3] = status
                    result[4] = start_time
                    dialog.destroy()
                    messagebox.showinfo("成功", f"组 '{new_name}' 已创建。", parent=self)
                except Exception as e:
                    messagebox.showerror("错误", f"创建组失败: {e}", parent=dialog)
                return

            # 处理现有组
            for gid, gname in all_groups:
                if gname == selected:
                    group_info = self.parent.db.fetch_one("SELECT mode, status, start_time FROM roles WHERE id=?", (gid,))
                    if group_info:
                        result[0] = gid
                        result[1] = gname
                        result[2], result[3], result[4] = group_info
                    dialog.destroy()
                    break

        ttk.Button(btn_frame, text="确认", command=confirm, style="Accent.TButton").pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="取消", command=dialog.destroy).pack(side=tk.RIGHT, padx=5)

        self.wait_window(dialog)
        if result[0] is None:
            return None, None, None, None, None
        return result[0], result[1], result[2], result[3], result[4]

    # -------------------- 添加角色主逻辑 --------------------
    def _on_add(self):
        selected_hwnds = [hwnd for hwnd, sel in self.selected.items() if sel]
        if not selected_hwnds:
            messagebox.showwarning("提示", "请至少选择一个窗口", parent=self)
            return

        # 覆盖模式单独处理
        if self.overwrite_var.get():
            if len(selected_hwnds) != 1:
                messagebox.showerror("错误", "覆盖模式只能选择一个窗口！", parent=self)
                return
            hwnd = selected_hwnds[0]
            for h, t in self.window_list:
                if h == hwnd:
                    role_name, server = self._parse_title(t)
                    break
            else:
                messagebox.showerror("错误", "无法解析窗口角色信息", parent=self)
                return
            
            # 检查目标角色是否存在，且若为VIP则不允许覆盖成回归/萌芽（覆盖时只保留原数据，但覆盖后角色服务器由窗口决定）
            # 但覆盖操作本质上是用窗口角色信息覆盖目标角色，目标角色的服务器将被更新为窗口的服务器。
            # 如果目标角色是VIP，则覆盖后的模式应该是正常或封号（因为窗口角色模式可能不是），但窗口角色模式未知。
            # 这里简单处理：如果窗口角色来自VIP服务器，则强制模式为正常；如果不是VIP，则保持原逻辑。
            if self.parent.db.is_vip_server(server):
                # 如果解析出的服务器是VIP，则覆盖后只能为正常模式
                # 但由于我们不知道目标角色是谁，我们将在覆盖函数中处理
                pass
            self._overwrite_role(hwnd, role_name, server)
            self.destroy()
            return

        # 解析所有选中窗口
        parsed = []
        for hwnd in selected_hwnds:
            for h, t in self.window_list:
                if h == hwnd:
                    role_name, server = self._parse_title(t)
                    if not role_name or role_name == "未知":
                        messagebox.showwarning("解析错误", f"窗口 '{t}' 的角色信息无法解析，已跳过", parent=self)
                        continue
                    parsed.append((role_name, server))
                    break
        if not parsed:
            messagebox.showwarning("提示", "没有可用的角色信息，请检查窗口标题", parent=self)
            return

        # 检查是否有VIP角色
        vip_roles = [(r, s) for r, s in parsed if self.parent.db.is_vip_server(s)]
        if vip_roles and self.as_sprout_var.get():
            messagebox.showerror("不允许", "会员甄选服角色不能使用萌芽计划！", parent=self)
            return

        success_list = []
        fail_list = []

        # 处理添加到组的情况
        if self.add_to_group_var.get():
            # 获取目标组（可选择现有或创建新组）
            group_id, group_name, mode, status, start_time = self._select_or_create_group()
            if group_id is None:
                return

            # 检查组模式是否允许VIP角色加入（必须是正常或封号）
            if vip_roles and mode not in VIP_ALLOWED_MODES:
                messagebox.showerror("不允许", f"目标组模式为 '{mode}'，会员甄选服角色不能加入非正常/封号模式的组！", parent=self)
                return

            is_sprout = self.as_sprout_var.get()
            confirm_msg = f"确定要将以下 {len(parsed)} 个窗口添加到组 '{group_name}' 吗？\n\n"
            confirm_msg += "\n".join([f"{role} ({server})" for role, server in parsed])
            if is_sprout:
                confirm_msg += "\n\n注意：这些角色将被设为萌芽计划模式（持续15天）。"
            # 若包含VIP，提示将被强制正常模式
            if vip_roles:
                confirm_msg += "\n\n注意：会员甄选服角色将被强制设为正常模式（无法使用回归或萌芽）。"
            if not messagebox.askyesno("确认添加", confirm_msg, parent=self):
                return

            for role_name, server in parsed:
                existing = self.parent.db.get_role_by_original_server(role_name, server)
                is_vip = self.parent.db.is_vip_server(server)

                # 确定最终模式、状态、时间
                if is_vip:
                    # VIP 强制正常模式，无状态，无开始时间，且 sprout_used=0
                    final_mode = Mode.NORMAL
                    final_status = Status.NONE
                    final_start_time = None
                    final_sprout_used = 0
                else:
                    final_mode = mode
                    final_status = status
                    final_start_time = start_time
                    final_sprout_used = 0
                    if is_sprout:
                        final_mode = Mode.SPROUT
                        final_status = Status.SPROUT
                        final_start_time = datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')
                        final_sprout_used = 1

                if existing:
                    role_id = existing[0]
                    # 检查原有角色是否为VIP，若为VIP且试图改成非正常/封号，则禁止（但现有逻辑已避免）
                    if self.parent.db.is_vip_server(server) and final_mode not in VIP_ALLOWED_MODES:
                        fail_list.append((role_name, "VIP角色只能设为正常或封号模式"))
                        continue
                    try:
                        self.parent.db.execute(
                            "UPDATE roles SET mode=?, status=?, start_time=?, parent_group_id=?, sprout_used=? WHERE id=?",
                            (final_mode, final_status, final_start_time, group_id, final_sprout_used, role_id))
                        success_list.append(role_name)
                    except Exception as e:
                        fail_list.append((role_name, str(e)))
                else:
                    data = {
                        'name': f"{role_name}({server})",
                        'mode': final_mode,
                        'status': final_status,
                        'start_time': final_start_time,
                        'is_group': 0,
                        'parent_group_id': group_id,
                        'trade_banned': 0,
                        'sprout_used': final_sprout_used,
                        'trade_banned_time': None,
                        'gold': 0,
                        'weekly_score': 0,
                        'server': server,
                        'original_name': role_name,
                        'weekly_limit': 600,
                        'vip_expire': (datetime.datetime.now() + datetime.timedelta(days=5)).strftime('%Y-%m-%d %H:%M:%S') if is_vip else None
                    }
                    try:
                        self.parent.db.insert_or_update_role(data)
                        success_list.append(role_name)
                    except Exception as e:
                        fail_list.append((role_name, str(e)))
        else:
            # 普通添加（不添加到组）
            is_sprout = self.as_sprout_var.get()
            # 若包含VIP且勾选了萌芽，上面已拦截，此处可放心
            for role_name, server in parsed:
                existing = self.parent.db.get_role_by_original_server(role_name, server)
                is_vip = self.parent.db.is_vip_server(server)

                if is_vip:
                    final_mode = Mode.NORMAL
                    final_status = Status.NONE
                    final_start_time = None
                    final_sprout_used = 0
                else:
                    final_mode = Mode.NORMAL
                    final_status = Status.NONE
                    final_start_time = None
                    final_sprout_used = 0
                    if is_sprout:
                        final_mode = Mode.SPROUT
                        final_status = Status.SPROUT
                        final_start_time = datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')
                        final_sprout_used = 1

                if existing:
                    # 检查是否存在冲突（但不太可能）
                    if self.parent.db.is_vip_server(server) and final_mode not in VIP_ALLOWED_MODES:
                        fail_list.append((role_name, "VIP角色只能设为正常或封号模式"))
                        continue
                    if messagebox.askyesno("角色已存在", f"角色 '{role_name}' 已存在，是否覆盖其信息？", parent=self):
                        role_id = existing[0]
                        try:
                            self.parent.db.execute(
                                "UPDATE roles SET mode=?, status=?, start_time=?, parent_group_id=0, sprout_used=? WHERE id=?",
                                (final_mode, final_status, final_start_time, final_sprout_used, role_id))
                            success_list.append(role_name)
                        except Exception as e:
                            fail_list.append((role_name, str(e)))
                    else:
                        fail_list.append((role_name, "已存在，用户取消覆盖"))
                else:
                    data = {
                        'name': f"{role_name}({server})",
                        'mode': final_mode,
                        'status': final_status,
                        'start_time': final_start_time,
                        'is_group': 0,
                        'parent_group_id': 0,
                        'trade_banned': 0,
                        'sprout_used': final_sprout_used,
                        'trade_banned_time': None,
                        'gold': 0,
                        'weekly_score': 0,
                        'server': server,
                        'original_name': role_name,
                        'weekly_limit': 600,
                        'vip_expire': (datetime.datetime.now() + datetime.timedelta(days=5)).strftime('%Y-%m-%d %H:%M:%S') if is_vip else None
                    }
                    try:
                        self.parent.db.insert_or_update_role(data)
                        success_list.append(role_name)
                    except Exception as e:
                        fail_list.append((role_name, str(e)))

        # 刷新主界面
        self.parent.update_status_lists()
        self.parent.refresh_visible_panels()

        if success_list:
            msg = f"成功添加 {len(success_list)} 个角色"
            if self.add_to_group_var.get():
                msg += f"到组 '{group_name}'"
            if self.as_sprout_var.get():
                msg += "（萌芽计划模式）"
            if any(self.parent.db.is_vip_server(s) for _, s in parsed):
                msg += "（VIP角色已设为正常模式）"
            messagebox.showinfo("操作结果", msg, parent=self)
        if fail_list:
            fail_detail = "\n".join([f"• {name}: {err}" for name, err in fail_list])
            messagebox.showwarning("部分失败", f"以下角色添加失败：\n{fail_detail}", parent=self)

        if success_list:
            self.destroy()

# 定义允许的VIP模式
class VipManagerFrame(ttk.Frame, GroupOperationsMixin):
    """会员甄选服专用管理面板，仅显示该服务器的角色和组，周积分不设上限"""
    def __init__(self, parent, main_interface):
        super().__init__(parent)
        self.parent = main_interface
        self.db = main_interface.db
        self.sort_by = tk.StringVar(value="按名称")
        self._setup_ui()
        disable_all_buttons_focus(self)

    def _setup_ui(self):
        # ---------- 顶部：服务器金条总额 ----------
        self.vip_total_frame = ttk.Frame(self)
        self.vip_total_frame.pack(fill=tk.X, pady=(5, 0))
        self.vip_total_label = ttk.Label(
            self.vip_total_frame,
            text="可用金条总额: 计算中...",
            font=('Segoe UI', 12, 'bold'),
            foreground="#2c6b2c"
        )
        self.vip_total_label.pack(side=tk.LEFT, padx=5)
        ttk.Label(
            self.vip_total_frame,
            text="（仅统计非封号、非封交易角色）",
            font=('Segoe UI', 8),
            foreground="gray"
        ).pack(side=tk.LEFT, padx=5)

        # ---------- 第一行工具栏 ----------
        toolbar_row1 = ttk.Frame(self)
        toolbar_row1.pack(fill=tk.X, pady=(0, 5))
        ttk.Button(toolbar_row1, text="🔍 搜索", command=self.parent.open_search_dialog, style="Accent.TButton").pack(side=tk.LEFT, padx=5)
        ttk.Button(toolbar_row1, text="📥 导入在线角色", command=self.parent.open_import_windows_dialog, style="Accent.TButton").pack(side=tk.LEFT, padx=5)
        ttk.Button(toolbar_row1, text="➕ 添加组", command=self._show_add_group_dialog, style="Accent.TButton").pack(side=tk.LEFT, padx=5)
        ttk.Button(toolbar_row1, text="🗑️ 一键删除", command=self._show_delete_dialog, style="Danger.TButton").pack(side=tk.LEFT, padx=5)
        ttk.Button(toolbar_row1, text="🔄 重置状态", command=self._refresh_selected_status, style="Accent.TButton").pack(side=tk.LEFT, padx=5)
        ttk.Button(toolbar_row1, text="🛠 科技", command=self._show_technology_window, style="Accent.TButton").pack(side=tk.LEFT, padx=5)
        ttk.Button(toolbar_row1, text="📋 副本情况", command=self._show_vip_task_status, style="Accent.TButton").pack(side=tk.LEFT, padx=5)
        # 删号列表按钮
        ttk.Button(toolbar_row1, text="🗑️ 删号列表", command=self._show_delete_account_list, style="Danger.TButton").pack(side=tk.LEFT, padx=5)

        ttk.Button(toolbar_row1, text="🔄 刷新列表", command=self._refresh_list, style="Accent.TButton").pack(side=tk.RIGHT, padx=5)

        # ---------- 第二行工具栏：左侧模式转换 + 右侧排序 ----------
        toolbar_row2 = ttk.Frame(self)
        toolbar_row2.pack(fill=tk.X, pady=(0, 10))

        left_part = ttk.Frame(toolbar_row2)
        left_part.pack(side=tk.LEFT)
        ttk.Label(left_part, text="模式转换：").pack(side=tk.LEFT, padx=5)
        self._add_mode_buttons(left_part)

        right_part = ttk.Frame(toolbar_row2)
        right_part.pack(side=tk.RIGHT, padx=5)
        ttk.Label(right_part, text="排序：").pack(side=tk.LEFT, padx=(5,2))
        self.sort_combo = ttk.Combobox(right_part, textvariable=self.sort_by,
                                values=["按名称", "金条升序", "金条降序", "周分升序", "周分降序",
                                        "按状态升序", "按状态降序"],
                                state="readonly", width=14)
        self.sort_combo.pack(side=tk.LEFT, padx=2)
        self.sort_combo.bind("<<ComboboxSelected>>", lambda e: self._refresh_list())

        # ---------- 表格和右键菜单 ----------
        self._setup_role_table(self)
        self._configure_styles()
        self._refresh_list()
        self.right_click_menu = tk.Menu(self, tearoff=0)
        self.right_click_menu.add_command(label="状态变更", command=self._tree_status_change)
        self.right_click_menu.add_command(label="重命名", command=self._tree_rename)
        self.right_click_menu.add_command(label="删除", command=self._tree_delete)
        self.right_click_menu.add_command(label="详情", command=self._tree_show_detail)
        self.right_click_menu.add_separator()
        self.right_click_menu.add_command(label="加入组...", command=self._tree_join_group)
        self.right_click_menu.add_command(label="封交易标记", command=self._tree_toggle_trade_banned)
        self.tree.bind("<Button-3>", self._on_tree_right_click)

    # ---------- 副本情况窗口 ----------
    def _show_vip_task_status(self):
        roles = self.db.fetch_all("""
            SELECT r.id, r.original_name, r.daily_completed, r.weekly_raid_completed,
                   r.alliance_completed, r.iron_hand_completed, r.weekly_limit
            FROM roles r
            WHERE r.server = ? AND r.is_group = 0
            UNION
            SELECT r.id, r.original_name, r.daily_completed, r.weekly_raid_completed,
                   r.alliance_completed, r.iron_hand_completed, r.weekly_limit
            FROM roles r
            WHERE r.is_group = 0 AND r.parent_group_id IN (
                SELECT id FROM roles WHERE server = ? AND is_group = 1
            )
            ORDER BY original_name
        """, (VIP_SERVER_NAME, VIP_SERVER_NAME))
        if not roles:
            messagebox.showinfo("提示", "会员服暂无角色数据", parent=self)
            return
        dialog = tk.Toplevel(self)
        dialog.title("会员服副本完成情况")
        dialog.geometry("700x550")
        dialog.minsize(600, 450)
        dialog.transient(self)
        dialog.grab_set()
        main_frame = ttk.Frame(dialog, padding=10)
        main_frame.pack(fill=tk.BOTH, expand=True)
        ttk.Label(main_frame, text="双击数字可修改（输入0~99）", font=('Segoe UI', 9, 'italic'), foreground="gray").pack(anchor=tk.W, pady=(0,5))
        columns = ("角色名", "日常", "周本", "联盟", "铁手")
        tree = ttk.Treeview(main_frame, columns=columns, show="headings", height=18)
        tree.heading("角色名", text="角色名")
        tree.heading("日常", text="日常")
        tree.heading("周本", text="周本")
        tree.heading("联盟", text="联盟")
        tree.heading("铁手", text="铁手")
        tree.column("角色名", width=150, anchor="w")
        tree.column("日常", width=80, anchor="center")
        tree.column("周本", width=80, anchor="center")
        tree.column("联盟", width=80, anchor="center")
        tree.column("铁手", width=80, anchor="center")
        scroll_y = ttk.Scrollbar(main_frame, orient=tk.VERTICAL, command=tree.yview)
        tree.configure(yscrollcommand=scroll_y.set)
        tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scroll_y.pack(side=tk.RIGHT, fill=tk.Y)
        role_data = {}
        for rid, name, daily, raid, alliance, iron, limit in roles:
            role_data[rid] = [name, daily, raid, alliance, iron, limit]
        for rid, data in role_data.items():
            name, daily, raid, alliance, iron, limit = data
            alliance_display = str(alliance) if limit == 600 else "-"
            tree.insert("", tk.END, iid=str(rid), values=(name, daily, raid, alliance_display, iron))
        def on_double_click(event):
            region = tree.identify_region(event.x, event.y)
            if region != "cell":
                return
            column = tree.identify_column(event.x)
            if column == "#1":
                return
            item = tree.identify_row(event.y)
            if not item:
                return
            rid = int(item)
            if rid not in role_data:
                return
            field_map = {
                "#2": ("daily_completed", 1),
                "#3": ("weekly_raid_completed", 2),
                "#4": ("alliance_completed", 3),
                "#5": ("iron_hand_completed", 4),
            }
            if column not in field_map:
                return
            field, idx = field_map[column]
            name, daily, raid, alliance, iron, limit = role_data[rid]
            if column == "#4" and limit != 600:
                messagebox.showinfo("提示", "该角色周积分目标非600，不统计联盟", parent=dialog)
                return
            current_val = role_data[rid][idx]
            new_val = simpledialog.askinteger("修改计数", f"请输入 {field} 的新值（0~99）：",
                                              initialvalue=current_val, minvalue=0, maxvalue=99, parent=dialog)
            if new_val is None:
                return
            self.db.execute(f"UPDATE roles SET {field}=? WHERE id=?", (new_val, rid))
            role_data[rid][idx] = new_val
            values = list(tree.item(item, "values"))
            if column == "#4":
                values[3] = str(new_val)
            else:
                values[{"#2":1, "#3":2, "#5":4}[column]] = new_val
            tree.item(item, values=values)
            self.parent.refresh_visible_panels()
        tree.bind("<Double-1>", on_double_click)
        btn_frame = ttk.Frame(main_frame)
        btn_frame.pack(fill=tk.X, pady=10)
        ttk.Button(btn_frame, text="关闭", command=dialog.destroy, style="Accent.TButton").pack(side=tk.RIGHT)
        disable_all_buttons_focus(dialog)

    # ---------- 更新金条总额 ----------
    def _update_vip_total_gold(self):
        roles = self.db.fetch_all(
            "SELECT gold, status, trade_banned FROM roles WHERE server = ? AND is_group = 0",
            (VIP_SERVER_NAME,)
        )
        total = sum(gold for gold, status, trade_banned in roles if status != Status.BANNED and not trade_banned)
        self.vip_total_label.config(text=f"可用金条总额: {total:,}")

    # ---------- 组统计方法 ----------
    def _get_group_avg_weekly_score(self, group_id: int) -> int:
        members = self.db.fetch_all("SELECT id, weekly_score FROM roles WHERE parent_group_id=? AND is_group=0", (group_id,))
        if not members:
            return 0
        total = sum(score for _, score in members)
        return total // len(members)

    def _get_group_total_weekly_score(self, group_id: int) -> int:
        members = self.db.fetch_all("SELECT weekly_score FROM roles WHERE parent_group_id=? AND is_group=0", (group_id,))
        if not members:
            return 0
        return sum(score for score, in members)

    # ---------- 表格定义 ----------
    def _setup_role_table(self, parent: ttk.Frame):
        scroll_y = ttk.Scrollbar(parent)
        scroll_y.pack(side=tk.RIGHT, fill=tk.Y)
        scroll_x = ttk.Scrollbar(parent, orient=tk.HORIZONTAL)
        scroll_x.pack(side=tk.BOTTOM, fill=tk.X)
        columns = {
            "name": {"text": "角色名称", "width": 180},
            "manor": {"text": "庄园/等级", "width": 60},
            "mode": {"text": "状态", "width": 100},
            "remaining": {"text": "剩余时间", "width": 120},
            "type": {"text": "类型", "width": 70},
            "gold": {"text": "金条", "width": 110},
            "weekly": {"text": "周分", "width": 110},
            "remark": {"text": "备注", "width": 200}
        }
        self.tree = ttk.Treeview(parent, columns=list(columns.keys()), show="headings",
                                 yscrollcommand=scroll_y.set, xscrollcommand=scroll_x.set,
                                 selectmode="extended", height=20, style="Custom.Treeview")
        self.tree.pack(fill=tk.BOTH, expand=True)
        scroll_y.config(command=self.tree.yview)
        scroll_x.config(command=self.tree.xview)
        for col, config in columns.items():
            self.tree.heading(col, text=config["text"])
            self.tree.column(col, width=config["width"], anchor=config.get("anchor", "w"))
        self.tree.tag_configure('mode_banned', background='#ffcccc')
        self.tree.tag_configure('mode_sprout', background='#ccffcc')
        self.tree.tag_configure('mode_regression', background='#ccccff')
        self.tree.tag_configure('mode_purchased', background='#cce5ff')
        self.tree.tag_configure('mode_delete', background='#FFFACD')  # 删号黄色背景
        self.tree.tag_configure('trade_banned', foreground='red')
        self.tree.bind("<Double-1>", self._on_item_double_click)

    def _configure_styles(self):
        style = ttk.Style()
        style.configure("Mode.normal.TButton", foreground="white", background="#4CAF50",
                        font=('Segoe UI', 9, 'bold'))
        style.configure("Mode.purchased.TButton", foreground="white", background="#2196F3",
                        font=('Segoe UI', 9, 'bold'))
        style.configure("Mode.banned.TButton", foreground="white", background="#F44336",
                        font=('Segoe UI', 9, 'bold'))
        style.configure("Mode.delete.TButton", foreground="black", background="#FFD700",
                        font=('Segoe UI', 9, 'bold'))
        style.configure("Danger.TButton", foreground="white", background="#F44336",
                        font=('Segoe UI', 9, 'bold'))
        style.configure("Success.TButton", foreground="white", background="#4CAF50",
                        font=('Segoe UI', 9, 'bold'))
        style.configure("Custom.Treeview", font=('Segoe UI', 10), rowheight=25)
        style.map("Custom.Treeview", background=[('selected', '#4a6987')],
                  foreground=[('selected', 'white')])

    # ---------- 刷新列表（核心方法） ----------
    def _refresh_list(self):
        self._update_delete_completed()
        for item in self.tree.get_children():
            self.tree.delete(item)

        roles = self.db.fetch_all("""
            SELECT id, name, mode, status, start_time, is_group, trade_banned,
                weekly_raid_completed, alliance_completed, iron_hand_completed, weekly_limit, manor_level, remark,
                vip_package, vip_expire, delete_start_time, delete_days, delete_completed
            FROM roles
            WHERE parent_group_id=0
              AND (
                  is_group = 0 AND server = ?
                  OR is_group = 1 
                  AND EXISTS (
                      SELECT 1 FROM roles AS child 
                      WHERE child.parent_group_id = roles.id 
                        AND child.is_group = 0 
                        AND child.server = ?
                  )
                  AND NOT EXISTS (
                      SELECT 1 FROM roles AS child 
                      WHERE child.parent_group_id = roles.id 
                        AND child.is_group = 0 
                        AND child.server != ?
                  )
              )
            ORDER BY is_group DESC, name
        """, (VIP_SERVER_NAME, VIP_SERVER_NAME, VIP_SERVER_NAME))

        PACKAGE_DAYS = {0: 30, 1: 90, 2: 180}
        now = datetime.datetime.now()
        role_items = []
        for role_id, name, mode, status, start_time, is_group, trade_banned, raid, alliance, iron_hand, limit, manor_level, remark, vip_package, vip_expire, delete_start, delete_days, delete_completed in roles:
            display_name = self._get_display_name(name, role_id)
            if is_group:
                total_gold = self._get_group_total_gold(role_id)
                avg_score = self._get_group_avg_weekly_score(role_id)
                gold_display = f"💰{total_gold}"
                weekly_display = f"📊{avg_score}"
                gold_value = total_gold
                weekly_value = avg_score
                manor_display = "-"
            else:
                row = self.db.fetch_one("SELECT gold, weekly_score FROM roles WHERE id=?", (role_id,))
                gold = row[0] if row else 0
                weekly_raw = row[1] if row else 0
                gold_display = f"💰{gold}"
                weekly_display = f"📊{weekly_raw}"
                gold_value = gold
                weekly_value = weekly_raw
                manor_display = str(manor_level) if manor_level is not None else "0"

            role_type = "组" if is_group else "角色"
            remark_display = remark if remark else ""

            # 剩余时间
            if mode == Mode.NORMAL:
                remaining_text = "0"
            elif mode == Mode.PURCHASED:
                total_days = PACKAGE_DAYS.get(vip_package, 30)
                if vip_expire:
                    try:
                        expire = datetime.datetime.strptime(vip_expire, '%Y-%m-%d %H:%M:%S')
                        remaining_days = max(0, (expire - now).days)
                        remaining_text = f"剩余{remaining_days}天"
                    except:
                        remaining_text = "未知"
                else:
                    if start_time:
                        try:
                            start = datetime.datetime.strptime(start_time, '%Y-%m-%d %H:%M:%S')
                            purchased_days = (now - start).days
                            remaining_days = max(0, total_days - purchased_days)
                            remaining_text = f"剩余{remaining_days}天"
                        except:
                            remaining_text = "未知"
                    else:
                        remaining_text = "未知"
            elif mode == Mode.BANNED:
                remaining_text = "永久"
            else:
                remaining_text = "-"

            # 删号状态
            is_delete = False
            if not is_group and delete_start is not None:
                if delete_completed == 0:
                    try:
                        start_dt = datetime.datetime.strptime(delete_start, '%Y-%m-%d %H:%M:%S')
                        elapsed = (now - start_dt).days
                        left = max(0, delete_days - elapsed)
                        remaining_text = f"删号倒计时{left}天"
                        is_delete = True
                    except:
                        pass
                else:
                    remaining_text = "已到期"
                    is_delete = True

            # 模式显示
            if is_delete and delete_completed == 0:
                mode_display = "删号中"
            elif is_delete and delete_completed == 1:
                mode_display = "已删号"
            elif mode == Mode.NORMAL:
                mode_display = "未购"
            elif mode == Mode.PURCHASED:
                mode_display = "已购"
            elif mode == Mode.BANNED:
                mode_display = "封号"
            else:
                mode_display = mode

            role_items.append((role_id, display_name, mode_display, remaining_text, role_type,
                               gold_display, weekly_display, remark_display,
                               gold_value, weekly_value,
                               is_group, trade_banned, manor_display, mode, vip_package, vip_expire,
                               delete_completed, is_delete))

        # 排序
        sort_key = self.sort_by.get()
        if sort_key == "按名称":
            role_items.sort(key=lambda x: x[1])
        elif sort_key == "金条升序":
            role_items.sort(key=lambda x: x[8])
        elif sort_key == "金条降序":
            role_items.sort(key=lambda x: x[8], reverse=True)
        elif sort_key == "周分升序":
            role_items.sort(key=lambda x: x[9])
        elif sort_key == "周分降序":
            role_items.sort(key=lambda x: x[9], reverse=True)
        elif sort_key == "按状态升序":
            status_order = {"未购": 0, "已购": 1, "封号": 2, "删号中": 3, "已删号": 4}
            role_items.sort(key=lambda x: status_order.get(x[2], 999))
        elif sort_key == "按状态降序":
            status_order = {"未购": 4, "已购": 3, "封号": 2, "删号中": 1, "已删号": 0}
            role_items.sort(key=lambda x: status_order.get(x[2], 999))

        # 插入
        for (role_id, display_name, mode_display, remaining_text, role_type,
             gold_display, weekly_display, remark_display,
             _, _, is_group, trade_banned, manor_display, mode, vip_package, vip_expire,
             delete_completed, is_delete) in role_items:
            display_name_with_icon = f"📁 {display_name}" if is_group else display_name
            if not is_group and delete_completed == 1:
                display_name_with_icon += " ⚠️"
            item_id = self.tree.insert("", "end", text=str(role_id),
                                    values=(display_name_with_icon,
                                            manor_display,
                                            mode_display,
                                            remaining_text,
                                            role_type,
                                            gold_display,
                                            weekly_display,
                                            remark_display))
            tags = []
            if mode == Mode.BANNED:
                tags.append('mode_banned')
            elif mode == Mode.PURCHASED:
                tags.append('mode_purchased')
            elif mode in (Mode.REGRESSION, Mode.REGRESSION_6, Mode.PATTERN, Mode.UNFIXED):
                tags.append('mode_regression')
            if trade_banned:
                tags.append('trade_banned')
            if is_delete:
                tags.append('mode_delete')
            if tags:
                self.tree.item(item_id, tags=tuple(tags))

        self._update_vip_total_gold()

    # ---------- 模式按钮 ----------
    def _add_mode_buttons(self, parent: ttk.Frame):
        mode_frame = ttk.Frame(parent)
        mode_frame.pack(side=tk.LEFT, padx=10)
        ttk.Button(mode_frame, text="未购", command=lambda: self._open_batch_status_dialog("未购"),
                   style="Mode.normal.TButton").pack(side=tk.LEFT, padx=2)
        ttk.Button(mode_frame, text="已购", command=lambda: self._open_batch_status_dialog("已购"),
                   style="Mode.purchased.TButton").pack(side=tk.LEFT, padx=2)
        ttk.Button(mode_frame, text="封号", command=lambda: self._open_batch_status_dialog("封号"),
                   style="Mode.banned.TButton").pack(side=tk.LEFT, padx=2)
        ttk.Button(mode_frame, text="删号", command=lambda: self._open_batch_status_dialog("删号"),
                   style="Mode.delete.TButton").pack(side=tk.LEFT, padx=2)

    # ---------- 批量状态变更 ----------
    def _open_batch_status_dialog(self, preset_mode=None):
        selected = self.tree.selection()
        if not selected:
            messagebox.showwarning("提示", "请先选择角色", parent=self)
            return
        role_ids = []
        role_names = []
        current_data = []
        for item in selected:
            role_id = int(self.tree.item(item, "text"))
            is_group = "📁" in self.tree.item(item, "values")[0]
            if is_group:
                messagebox.showwarning("提示", "不能对组进行批量状态变更，请选择具体角色", parent=self)
                return
            row = self.db.fetch_one("SELECT mode, vip_package, vip_expire, delete_start_time, delete_days, delete_completed FROM roles WHERE id=?", (role_id,))
            if row:
                current_data.append((role_id, row[0], row[1], row[2], row[3], row[4], row[5]))
            role_names.append(self._get_display_name(None, role_id))
            role_ids.append(role_id)
        self._show_batch_status_change_dialog(role_ids, role_names, preset_mode, current_data)

    def _show_batch_status_change_dialog(self, role_ids, role_names, preset_mode=None, current_data=None):
        dialog = tk.Toplevel(self)
        dialog.title(f"批量状态变更 - {len(role_ids)} 个角色")
        dialog.geometry("450x520")
        dialog.transient(self)
        dialog.grab_set()
        main_frame = ttk.Frame(dialog, padding=15)
        main_frame.pack(fill=tk.BOTH, expand=True)
        ttk.Label(main_frame, text=f"将修改以下 {len(role_ids)} 个角色的状态：", font=('Segoe UI', 10, 'bold')).pack(anchor=tk.W, pady=(0,5))
        names_text = "\n".join([f"• {name}" for name in role_names[:10]])
        if len(role_names) > 10:
            names_text += f"\n... 等 {len(role_names)} 个角色"
        ttk.Label(main_frame, text=names_text, font=('Segoe UI', 9), justify=tk.LEFT).pack(anchor=tk.W, pady=(0,10))
        ttk.Label(main_frame, text="模式:").pack(anchor=tk.W, pady=5)
        mode_var = tk.StringVar(value="未购")
        mode_combo = ttk.Combobox(main_frame, textvariable=mode_var,
                                  values=["未购", "已购", "封号", "删号"],
                                  state="readonly")
        mode_combo.pack(fill=tk.X, pady=5)

        package_frame = ttk.Frame(main_frame)
        package_frame.pack(fill=tk.X, pady=5)
        ttk.Label(package_frame, text="套餐类型:").pack(side=tk.LEFT)
        package_var = tk.IntVar(value=0)
        package_frame_inner = ttk.Frame(package_frame)
        package_frame_inner.pack(side=tk.LEFT, padx=10)
        ttk.Radiobutton(package_frame_inner, text="月卡", variable=package_var, value=0).pack(side=tk.LEFT, padx=5)
        ttk.Radiobutton(package_frame_inner, text="季卡", variable=package_var, value=1).pack(side=tk.LEFT, padx=5)
        ttk.Radiobutton(package_frame_inner, text="半年卡", variable=package_var, value=2).pack(side=tk.LEFT, padx=5)
        package_frame.pack_forget()

        renew_frame = ttk.Frame(main_frame)
        renew_frame.pack(fill=tk.X, pady=5)
        renew_var = tk.BooleanVar(value=False)
        renew_cb = ttk.Checkbutton(renew_frame, text="续费（延长当前有效期）", variable=renew_var)
        renew_cb.pack(anchor=tk.W)
        renew_frame.pack_forget()

        days_frame = ttk.Frame(main_frame)
        days_frame.pack(fill=tk.X, pady=5)
        ttk.Label(days_frame, text="已购天数:").pack(side=tk.LEFT)
        days_var = tk.IntVar(value=1)
        days_spin = ttk.Spinbox(days_frame, from_=1, to=30, textvariable=days_var, width=5)
        days_spin.pack(side=tk.LEFT, padx=5)
        days_frame.pack_forget()

        delete_days_frame = ttk.Frame(main_frame)
        delete_days_frame.pack(fill=tk.X, pady=5)
        ttk.Label(delete_days_frame, text="删号倒计时天数:").pack(side=tk.LEFT)
        delete_days_var = tk.IntVar(value=15)
        delete_days_spin = ttk.Spinbox(delete_days_frame, from_=1, to=999, textvariable=delete_days_var, width=5)
        delete_days_spin.pack(side=tk.LEFT, padx=5)
        delete_days_frame.pack_forget()

        def update_days_limit(*args):
            package = package_var.get()
            total_days = {0: 30, 1: 90, 2: 180}[package]
            days_spin.config(to=total_days)
            if days_var.get() > total_days:
                days_var.set(total_days)
        package_var.trace("w", update_days_limit)
        update_days_limit()

        def on_mode_change(*args):
            mode = mode_var.get()
            if mode == "已购":
                package_frame.pack(fill=tk.X, pady=5)
                renew_frame.pack(fill=tk.X, pady=5)
                if not renew_var.get():
                    days_frame.pack(fill=tk.X, pady=5)
                    days_spin.focus_set()
                else:
                    days_frame.pack_forget()
            elif mode == "删号":
                delete_days_frame.pack(fill=tk.X, pady=5)
                delete_days_spin.focus_set()
            else:
                package_frame.pack_forget()
                renew_frame.pack_forget()
                days_frame.pack_forget()
                delete_days_frame.pack_forget()
        mode_var.trace("w", on_mode_change)

        def on_renew_toggle():
            if mode_var.get() == "已购":
                if renew_var.get():
                    days_frame.pack_forget()
                else:
                    days_frame.pack(fill=tk.X, pady=5)
                    days_spin.focus_set()
        renew_var.trace("w", lambda *args: on_renew_toggle())

        if preset_mode in ["未购", "已购", "封号", "删号"]:
            mode_var.set(preset_mode)
            on_mode_change()

        def confirm():
            mode_display = mode_var.get()
            if mode_display == "未购":
                new_mode = Mode.NORMAL
                new_status = Status.NONE
                new_package = 0
                new_expire = None
                delete_start = None
                delete_days_val = None
                delete_completed = 0
            elif mode_display == "已购":
                new_mode = Mode.PURCHASED
                new_status = Status.NONE
                package = package_var.get()
                total_days = {0: 30, 1: 90, 2: 180}[package]
                if renew_var.get():
                    new_package = package
                    for idx, rid in enumerate(role_ids):
                        cur_mode, cur_package, cur_expire, _, _, _ = current_data[idx][1], current_data[idx][2], current_data[idx][3], current_data[idx][4], current_data[idx][5], current_data[idx][6]
                        if cur_mode == Mode.PURCHASED and cur_expire:
                            try:
                                old_expire = datetime.datetime.strptime(cur_expire, '%Y-%m-%d %H:%M:%S')
                                new_expire_dt = old_expire + datetime.timedelta(days=total_days)
                            except:
                                new_expire_dt = datetime.datetime.now() + datetime.timedelta(days=total_days)
                        else:
                            new_expire_dt = datetime.datetime.now() + datetime.timedelta(days=total_days)
                        new_expire_str = new_expire_dt.strftime('%Y-%m-%d %H:%M:%S')
                        self.db.execute("UPDATE roles SET mode=?, status=?, vip_package=?, vip_expire=? WHERE id=?",
                                        (new_mode, new_status, new_package, new_expire_str, rid))
                    messagebox.showinfo("续费成功", f"已为 {len(role_ids)} 个角色续费", parent=self)
                    dialog.destroy()
                    self._refresh_list()
                    self.parent.update_status_lists()
                    return
                else:
                    purchased_days = days_var.get()
                    if purchased_days < 1 or purchased_days > total_days:
                        messagebox.showerror("输入错误", f"已购天数必须在1~{total_days}之间", parent=dialog)
                        return
                    new_package = package
                    new_expire_dt = datetime.datetime.now() + datetime.timedelta(days=total_days - purchased_days)
                    new_expire = new_expire_dt.strftime('%Y-%m-%d %H:%M:%S')
                    delete_start = None
                    delete_days_val = None
                    delete_completed = 0
            elif mode_display == "封号":
                new_mode = Mode.BANNED
                new_status = Status.BANNED
                new_package = 0
                new_expire = None
                delete_start = None
                delete_days_val = None
                delete_completed = 0
            else:  # 删号
                new_mode = Mode.NORMAL
                new_status = Status.NONE
                new_package = 0
                new_expire = None
                delete_days_val = delete_days_var.get()
                delete_start = datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')
                delete_completed = 0

            for rid in role_ids:
                if mode_display == "删号":
                    self.db.execute("UPDATE roles SET mode=?, status=?, vip_package=?, vip_expire=?, delete_start_time=?, delete_days=?, delete_completed=? WHERE id=?",
                                    (new_mode, new_status, new_package, new_expire, delete_start, delete_days_val, delete_completed, rid))
                else:
                    self.db.execute("UPDATE roles SET mode=?, status=?, vip_package=?, vip_expire=?, delete_start_time=NULL, delete_days=NULL, delete_completed=0 WHERE id=?",
                                    (new_mode, new_status, new_package, new_expire, rid))
            messagebox.showinfo("变更成功", f"已成功更新 {len(role_ids)} 个角色的状态", parent=self)
            dialog.destroy()
            self._refresh_list()
            self.parent.update_status_lists()

        btn_frame = ttk.Frame(main_frame)
        btn_frame.pack(fill=tk.X, pady=10)
        ttk.Button(btn_frame, text="确认变更", command=confirm, style="Accent.TButton").pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="取消", command=dialog.destroy).pack(side=tk.RIGHT, padx=5)
        disable_all_buttons_focus(dialog)

    # ---------- 删号相关 ----------
    def _update_delete_completed(self):
        now = datetime.datetime.now()
        roles = self.db.fetch_all("""
            SELECT id, delete_start_time, delete_days
            FROM roles
            WHERE server=? AND is_group=0 AND delete_start_time IS NOT NULL AND delete_completed=0
        """, (VIP_SERVER_NAME,))
        for rid, start_str, days in roles:
            if start_str and days:
                try:
                    start = datetime.datetime.strptime(start_str, '%Y-%m-%d %H:%M:%S')
                    if (now - start).days >= days:
                        self.db.execute("UPDATE roles SET delete_completed=1 WHERE id=?", (rid,))
                except:
                    pass

    def _show_delete_account_list(self):
        """弹出删号列表窗口，即使没有角色也显示空窗口"""
        # 先检查哪些角色的倒计时已到期，更新状态
        self._update_delete_completed()

        roles = self.db.fetch_all("""
            SELECT id, original_name, server, delete_start_time, delete_days
            FROM roles
            WHERE is_group=0 AND server=? AND delete_completed=1
            ORDER BY original_name
        """, (VIP_SERVER_NAME,))

        # 始终创建窗口
        win = tk.Toplevel(self)
        win.title("删号列表（不可恢复）")
        win.geometry("600x400")
        win.transient(self)
        win.grab_set()

        main_frame = ttk.Frame(win, padding=10)
        main_frame.pack(fill=tk.BOTH, expand=True)

        ttk.Label(main_frame, text="以下角色已到达删号倒计时，可右键删除（不可恢复）", font=('Segoe UI', 10, 'bold')).pack(anchor=tk.W, pady=5)

        if not roles:
            # 没有角色时显示提示
            ttk.Label(main_frame, text="当前没有已到期的删号角色", font=('Segoe UI', 11), foreground="gray").pack(expand=True, pady=50)
        else:
            columns = ("角色名", "服务器", "开始时间", "天数")
            tree = ttk.Treeview(main_frame, columns=columns, show="headings", height=15)
            tree.heading("角色名", text="角色名")
            tree.heading("服务器", text="服务器")
            tree.heading("开始时间", text="开始时间")
            tree.heading("天数", text="倒计时天数")
            tree.column("角色名", width=150)
            tree.column("服务器", width=120)
            tree.column("开始时间", width=180)
            tree.column("天数", width=80)

            scroll_y = ttk.Scrollbar(main_frame, orient=tk.VERTICAL, command=tree.yview)
            tree.configure(yscrollcommand=scroll_y.set)
            tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
            scroll_y.pack(side=tk.RIGHT, fill=tk.Y)

            for rid, name, server, start_time, days in roles:
                tree.insert("", tk.END, iid=str(rid), values=(name, server, start_time, days))

            # 右键菜单（删除）
            def on_right_click(event):
                item = tree.identify_row(event.y)
                if item:
                    tree.selection_set(item)
                    menu = tk.Menu(win, tearoff=0)
                    menu.add_command(label="删除（不可恢复）", command=lambda: self._delete_account_permanently(tree))
                    menu.tk_popup(event.x_root, event.y_root)

            tree.bind("<Button-3>", on_right_click)

        btn_frame = ttk.Frame(main_frame)
        btn_frame.pack(fill=tk.X, pady=10)
        ttk.Button(btn_frame, text="关闭", command=win.destroy, style="Accent.TButton").pack(side=tk.RIGHT)

        disable_all_buttons_focus(win)
   
    def _delete_account_permanently(self, tree):
        selected = tree.selection()
        if not selected:
            return
        if not messagebox.askyesno("确认删除", "确定要永久删除选中的角色吗？此操作不可恢复！", parent=tree):
            return
        for item in selected:
            role_id = int(item)
            self.db.execute("DELETE FROM roles WHERE id=?", (role_id,))
        tree.delete(*selected)
        self._refresh_list()
        self.parent.update_status_lists()

    # ---------- 以下为原有方法（未修改） ----------
    def _show_technology_window(self):
        TechnologyWindow(self)

    def _tree_status_change(self):
        self._open_batch_status_dialog(preset_mode=None)

    def _tree_rename(self):
        selected = self.tree.selection()
        if not selected:
            return
        item = selected[0]
        role_id = int(self.tree.item(item, "text"))
        old_name = self._get_display_name(None, role_id)
        is_group = "📁" in self.tree.item(item, "values")[0]
        self._show_rename_dialog_for_role(role_id, old_name, is_group)

    def _show_rename_dialog_for_role(self, role_id, old_name, is_group):
        dialog = tk.Toplevel(self)
        dialog.title(f"重命名 - {old_name}")
        dialog.geometry("400x200")
        dialog.transient(self)
        dialog.grab_set()
        main_frame = ttk.Frame(dialog, padding=15)
        main_frame.pack(fill=tk.BOTH, expand=True)
        ttk.Label(main_frame, text="新名称:").pack(anchor="w", pady=5)
        new_name_entry = ttk.Entry(main_frame)
        new_name_entry.pack(fill=tk.X, pady=5)
        new_name_entry.insert(0, old_name)
        new_name_entry.select_range(0, tk.END)
        new_name_entry.focus_set()
        btn_frame = ttk.Frame(main_frame)
        btn_frame.pack(fill=tk.X, pady=10)
        def confirm():
            new_name = new_name_entry.get().strip()
            if not new_name:
                messagebox.showwarning("输入错误", "名称不能为空", parent=dialog)
                return
            if new_name == old_name:
                dialog.destroy()
                return
            try:
                exists = self.db.fetch_one("SELECT 1 FROM roles WHERE name=?", (new_name,))
                if exists:
                    messagebox.showerror("错误", f"名称 '{new_name}' 已存在", parent=dialog)
                    return
                self.db.execute("UPDATE roles SET name=? WHERE id=?", (new_name, role_id))
                dialog.destroy()
                self._refresh_list()
                self.parent.update_status_lists()
                messagebox.showinfo("重命名成功", f"名称已从 '{old_name}' 更改为 '{new_name}'", parent=self)
                logging.info(f"重命名: {old_name} -> {new_name}")
            except Exception as e:
                messagebox.showerror("重命名失败", f"重命名出错: {str(e)}", parent=dialog)
                logging.error(f"重命名失败: {e}")
        ttk.Button(btn_frame, text="确认", command=confirm, style="Accent.TButton").pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="取消", command=dialog.destroy).pack(side=tk.RIGHT, padx=5)
        disable_all_buttons_focus(dialog)

    def _tree_delete(self):
        selected = self.tree.selection()
        if not selected:
            return
        item = selected[0]
        role_id = int(self.tree.item(item, "text"))
        role_name = self._get_display_name(None, role_id)
        is_group = "📁" in self.tree.item(item, "values")[0]
        if is_group:
            member_count = self.db.fetch_one("SELECT COUNT(*) FROM roles WHERE parent_group_id=?", (role_id,))[0]
            confirm = messagebox.askyesno("确认删除",
                                          f"确定要删除组 '{role_name}' 及其所有成员 ({member_count} 个角色)吗？",
                                          parent=self)
        else:
            confirm = messagebox.askyesno("确认删除", f"确定要删除角色 '{role_name}' 吗？", parent=self)
        if not confirm:
            return
        try:
            if is_group:
                self.db.execute("DELETE FROM roles WHERE parent_group_id=?", (role_id,))
            self.db.execute("DELETE FROM roles WHERE id=?", (role_id,))
            self._refresh_list()
            self.parent.update_status_lists()
            messagebox.showinfo("删除成功", f"{'组' if is_group else '角色'} '{role_name}' 已删除", parent=self)
            logging.info(f"删除{'组' if is_group else '角色'}: {role_name}")
        except Exception as e:
            messagebox.showerror("删除失败", f"删除出错: {str(e)}", parent=self)
            logging.error(f"删除失败: {e}")

    def _tree_show_detail(self):
        selected = self.tree.selection()
        if not selected:
            messagebox.showwarning("提示", "请先选择一个角色或组", parent=self)
            return
        item = selected[0]
        role_id = int(self.tree.item(item, "text"))
        is_group = "📁" in self.tree.item(item, "values")[0]
        if is_group:
            self._show_group_details_by_id(role_id)
        else:
            self._show_role_details_by_id(role_id)

    def _tree_join_group(self):
        selected = self.tree.selection()
        if not selected:
            return
        if len(selected) > 1:
            messagebox.showwarning("提示", "一次只能选择一个角色加入组", parent=self)
            return
        item = selected[0]
        role_id = int(self.tree.item(item, "text"))
        role_name = self._get_display_name(None, role_id)
        is_group = "📁" in self.tree.item(item, "values")[0]
        if is_group:
            messagebox.showwarning("提示", "组不能加入另一个组，请选择角色", parent=self)
            return
        groups = self.db.fetch_all("SELECT id, name FROM roles WHERE is_group=1 ORDER BY name")
        if not groups:
            messagebox.showinfo("提示", "当前没有可用的组", parent=self)
            return
        dialog = tk.Toplevel(self)
        dialog.title("选择目标组")
        dialog.geometry("400x250")
        dialog.transient(self)
        dialog.grab_set()
        main_frame = ttk.Frame(dialog, padding=15)
        main_frame.pack(fill=tk.BOTH, expand=True)
        ttk.Label(main_frame, text=f"将角色 '{role_name}' 加入：").pack(anchor="w", pady=5)
        group_var = tk.StringVar()
        group_combo = ttk.Combobox(main_frame, textvariable=group_var, state="readonly")
        group_combo['values'] = [g[1] for g in groups]
        group_combo.pack(fill=tk.X, pady=5)
        if groups:
            group_combo.current(0)
        btn_frame = ttk.Frame(main_frame)
        btn_frame.pack(fill=tk.X, pady=10)
        def confirm():
            selected_group_name = group_var.get()
            if not selected_group_name:
                messagebox.showwarning("提示", "请选择一个组", parent=dialog)
                return
            group_id = [g[0] for g in groups if g[1] == selected_group_name][0]
            try:
                self.db.execute("UPDATE roles SET parent_group_id=? WHERE id=?", (group_id, role_id))
                dialog.destroy()
                self._refresh_list()
                self.parent.update_status_lists()
                messagebox.showinfo("加入成功", f"角色 {role_name} 已加入组 {selected_group_name}", parent=self)
                logging.info(f"角色 {role_name} 加入组 {selected_group_name}")
            except Exception as e:
                messagebox.showerror("加入失败", f"发生错误: {str(e)}", parent=dialog)
                logging.error(f"加入组失败: {e}")
        ttk.Button(btn_frame, text="确认", command=confirm, style="Accent.TButton").pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="取消", command=dialog.destroy).pack(side=tk.RIGHT, padx=5)
        disable_all_buttons_focus(dialog)

    def _tree_toggle_trade_banned(self):
        selected = self.tree.selection()
        if not selected:
            return
        item = selected[0]
        role_id = int(self.tree.item(item, "text"))
        current = self.db.fetch_one("SELECT trade_banned FROM roles WHERE id=?", (role_id,))[0]
        new_val = 0 if current else 1
        now_str = datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')
        if new_val:
            self.db.execute("UPDATE roles SET trade_banned=1, trade_banned_time=? WHERE id=?", (now_str, role_id))
        else:
            self.db.execute("UPDATE roles SET trade_banned=0, trade_banned_time=NULL WHERE id=?", (role_id,))
        self._refresh_list()
        self.parent.update_status_lists()
        messagebox.showinfo("标记成功", f"已{'标记' if new_val else '取消标记'}封交易", parent=self)

    def _show_delete_dialog(self):
        roles = self.db.fetch_all("""
            SELECT id, name, status, is_group FROM roles
            WHERE parent_group_id=0
              AND (
                  is_group = 0 AND server = ?
                  OR is_group = 1 
                  AND EXISTS (
                      SELECT 1 FROM roles AS child 
                      WHERE child.parent_group_id = roles.id 
                        AND child.is_group = 0 
                        AND child.server = ?
                  )
                  AND NOT EXISTS (
                      SELECT 1 FROM roles AS child 
                      WHERE child.parent_group_id = roles.id 
                        AND child.is_group = 0 
                        AND child.server != ?
                  )
              )
            ORDER BY is_group DESC, name
        """, (VIP_SERVER_NAME, VIP_SERVER_NAME, VIP_SERVER_NAME))
        if not roles:
            messagebox.showinfo("提示", "当前没有可删除的VIP角色或组", parent=self)
            return
        delete_win = tk.Toplevel(self)
        delete_win.title("删除角色/组确认")
        delete_win.geometry("600x400")
        delete_win.transient(self)
        delete_win.grab_set()
        main_frame = ttk.Frame(delete_win, padding=10)
        main_frame.pack(fill=tk.BOTH, expand=True)
        ttk.Label(main_frame, text="请选择要删除的角色或组（可多选）：",
                  font=('Segoe UI', 10, 'bold')).pack(anchor="w", pady=(0, 10))
        scroll_frame = ttk.Frame(main_frame)
        scroll_frame.pack(fill=tk.BOTH, expand=True)
        scroll_y = ttk.Scrollbar(scroll_frame)
        scroll_y.pack(side=tk.RIGHT, fill=tk.Y)
        delete_listbox = tk.Listbox(scroll_frame, selectmode=tk.MULTIPLE,
                                    yscrollcommand=scroll_y.set, font=('Segoe UI', 11),
                                    height=15, bg="#f5f5f5", relief=tk.FLAT, borderwidth=1)
        delete_listbox.pack(fill=tk.BOTH, expand=True)
        scroll_y.config(command=delete_listbox.yview)
        delete_role_items = []
        for role_id, name, status, is_group in roles:
            display_name = self._get_display_name(name, role_id)
            prefix = "📁 " if is_group else ""
            display_text = f"{prefix}{display_name} - {status}"
            delete_listbox.insert(tk.END, display_text)
            delete_role_items.append((role_id, name, is_group))
        btn_frame = ttk.Frame(main_frame)
        btn_frame.pack(fill=tk.X, pady=(10, 0))
        ttk.Button(btn_frame, text="确认删除",
                   command=lambda: self._execute_deletion(delete_win, delete_listbox, delete_role_items),
                   style="Danger.TButton").pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="取消", command=delete_win.destroy).pack(side=tk.RIGHT, padx=5)
        disable_all_buttons_focus(delete_win)

    def _execute_deletion(self, window, listbox, items):
        selected_indices = listbox.curselection()
        if not selected_indices:
            messagebox.showwarning("提示", "请选择要删除的角色或组", parent=window)
            return
        selected_items = [items[i] for i in selected_indices]
        groups = [it for it in selected_items if it[2]]
        roles = [it for it in selected_items if not it[2]]
        if groups:
            group_names = [self._get_display_name(name, id) for id, name, _ in groups]
            if not messagebox.askyesno("确认删除组",
                                       f"确定要删除以下 {len(groups)} 个组及其所有成员吗？\n" +
                                       "\n".join([f"• {name}" for name in group_names]) +
                                       "\n\n此操作将同时删除组内所有角色！", parent=window):
                return
        if roles:
            role_names = [self._get_display_name(name, id) for id, name, _ in roles]
            if not messagebox.askyesno("确认删除角色",
                                       f"确定要删除以下 {len(roles)} 个角色吗？\n" +
                                       "\n".join([f"• {name}" for name in role_names]), parent=window):
                return
        success = 0
        for role_id, name, is_group in selected_items:
            try:
                if is_group:
                    self.db.execute("DELETE FROM roles WHERE parent_group_id=?", (role_id,))
                self.db.execute("DELETE FROM roles WHERE id=?", (role_id,))
                success += 1
                logging.info(f"删除{'组' if is_group else '角色'}: {name}")
            except Exception as e:
                logging.error(f"删除{'组' if is_group else '角色'}失败 {name}: {e}")
        window.destroy()
        self._refresh_list()
        self.parent.update_status_lists()
        messagebox.showinfo("删除完成", f"已成功删除 {success}/{len(selected_items)} 项", parent=self)

    def _show_add_group_dialog(self):
        dialog = tk.Toplevel(self)
        dialog.title("添加新组（会员甄选服）")
        dialog.geometry("400x250")
        dialog.resizable(False, False)
        dialog.transient(self)
        dialog.grab_set()
        form = ttk.Frame(dialog, padding=15)
        form.pack(fill=tk.BOTH, expand=True)
        ttk.Label(form, text="组名称:").grid(row=0, column=0, sticky="e", pady=5)
        name_entry = ttk.Entry(form)
        name_entry.grid(row=0, column=1, sticky="ew", pady=5, padx=5)
        name_entry.focus_set()
        ttk.Label(form, text="初始模式:").grid(row=1, column=0, sticky="e", pady=5)
        mode_combo = ttk.Combobox(form, values=Mode.ALL, state="readonly")
        mode_combo.current(0)
        mode_combo.grid(row=1, column=1, sticky="ew", pady=5, padx=5)
        button_frame = ttk.Frame(form)
        button_frame.grid(row=2, column=0, columnspan=2, pady=15)
        def confirm():
            name = name_entry.get().strip()
            mode = mode_combo.get()
            if not name:
                messagebox.showwarning("输入错误", "组名称不能为空！", parent=dialog)
                return
            existing = self.db.fetch_one("SELECT id FROM roles WHERE name=? AND is_group=1", (name,))
            if existing:
                if not messagebox.askyesno("组已存在", f"组 '{name}' 已存在，是否更新其信息？", parent=dialog):
                    return
                role_id = existing[0]
                if mode == Mode.BANNED:
                    status = Status.BANNED
                    start_time = None
                elif mode == Mode.SPROUT:
                    status = Status.SPROUT
                    start_time = datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')
                elif mode in (Mode.REGRESSION, Mode.REGRESSION_6, Mode.PATTERN, Mode.UNFIXED):
                    status = Status.OFFLINE
                    start_time = datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')
                else:
                    status = Status.NONE
                    start_time = None
                self.db.execute("UPDATE roles SET mode=?, status=?, start_time=? WHERE id=?",
                                (mode, status, start_time, role_id))
            else:
                if mode == Mode.BANNED:
                    status = Status.BANNED
                    start_time = None
                elif mode == Mode.SPROUT:
                    status = Status.SPROUT
                    start_time = datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')
                elif mode in (Mode.REGRESSION, Mode.REGRESSION_6, Mode.PATTERN, Mode.UNFIXED):
                    status = Status.OFFLINE
                    start_time = datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')
                else:
                    status = Status.NONE
                    start_time = None
                data = {
                    'name': name,
                    'mode': mode,
                    'status': status,
                    'start_time': start_time,
                    'is_group': 1,
                    'parent_group_id': 0,
                    'trade_banned': 0,
                    'sprout_used': 0,
                    'trade_banned_time': None,
                    'gold': 0,
                    'weekly_score': 0,
                    'server': "",
                    'original_name': name,
                    'weekly_limit': 600
                }
                self.db.insert_or_update_role(data)
            dialog.destroy()
            self._refresh_list()
            self.parent.update_status_lists()
            messagebox.showinfo("添加成功", f"组 '{name}' 已成功添加为 {mode} 模式", parent=self)
        ttk.Button(button_frame, text="确认添加", command=confirm, style="Accent.TButton").pack(side=tk.LEFT, padx=10)
        ttk.Button(button_frame, text="取消", command=dialog.destroy).pack(side=tk.LEFT)
        name_entry.bind("<Return>", lambda e: confirm())
        disable_all_buttons_focus(dialog)

    def _refresh_selected_status(self):
        selected = self.tree.selection()
        if not selected:
            messagebox.showwarning("提示", "请先选择要刷新的角色或组", parent=self)
            return
        if not messagebox.askyesno("确认刷新",
                                   f"确定要将选中的 {len(selected)} 个角色/组的状态重置为当前模式的初始状态吗？",
                                   parent=self):
            return
        try:
            count = 0
            for item in selected:
                role_id = int(self.tree.item(item, "text"))
                is_group = "📁" in self.tree.item(item, "values")[0]
                mode = self.db.fetch_one("SELECT mode FROM roles WHERE id=?", (role_id,))[0]
                if mode == Mode.BANNED:
                    new_status = Status.BANNED
                    new_time = None
                elif mode == Mode.SPROUT:
                    new_status = Status.SPROUT
                    new_time = datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')
                elif mode == Mode.UNFIXED:
                    new_status = Status.OFFLINE
                    new_time = datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')
                elif mode in REGRESSION_MODES:
                    new_status = Status.OFFLINE
                    new_time = datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')
                else:
                    new_status = Status.NONE
                    new_time = None
                self.db.execute("UPDATE roles SET status=?, start_time=? WHERE id=?", (new_status, new_time, role_id))
                if is_group:
                    self.db.execute("UPDATE roles SET status=?, start_time=? WHERE parent_group_id=?",
                                    (new_status, new_time, role_id))
                count += 1
            self._refresh_list()
            self.parent.update_status_lists()
            messagebox.showinfo("刷新成功", f"已成功刷新 {count}/{len(selected)} 个角色/组的状态", parent=self)
            logging.info(f"刷新角色/组状态: {count}项 -> 初始状态")
        except Exception as e:
            messagebox.showerror("刷新失败", f"状态刷新出错: {str(e)}", parent=self)
            logging.error(f"刷新角色/组状态失败: {e}")

    def _on_item_double_click(self, event):
        item = self.tree.identify_row(event.y)
        if item:
            role_id = int(self.tree.item(item, "text"))
            is_group = "📁" in self.tree.item(item, "values")[0]
            if is_group:
                self._show_group_details_by_id(role_id)
            else:
                self._show_role_details_by_id(role_id)

    def _show_group_details_by_id(self, group_id: int, highlight_member_id: int = None):
        row = self.db.fetch_one("SELECT original_name, name FROM roles WHERE id=?", (group_id,))
        if not row:
            return
        group_name = row[0] if row[0] else row[1]
        self._show_group_details(group_id, group_name, self, highlight_member_id)

    def _show_role_details_by_id(self, role_id: int):
        self.parent._show_role_details_by_id(role_id)

    def _on_tree_right_click(self, event):
        item = self.tree.identify_row(event.y)
        if item:
            self.tree.selection_set(item)
            self.tree.focus(item)
            try:
                self.right_click_menu.tk_popup(event.x_root, event.y_root)
            finally:
                self.right_click_menu.grab_release()


# 科技窗口类
class TechnologyWindow(tk.Toplevel):
    """科技列表窗口，按庄园等级分组，支持分类筛选，父节点行交替颜色"""
    def __init__(self, parent):
        super().__init__(parent)
        self.parent = parent
        self.title("庄园科技")
        self.geometry("850x550")
        self.minsize(750, 450)
        self.transient(parent)
        self.grab_set()

        # 原始数据（等级已改为“X庄”格式，长文本分行书写）
        self.raw_data = [
            ("1庄", 1, "高效浇水", "解锁高级浇水壶，一次可以完成 2×2 农田浇水", "农业"),
            ("1庄", 2, "高效施肥", "解锁高级施肥机，一次可以完成 2×2 农田施肥", "农业"),
            ("1庄", 3, "种子采集 I", "在庄园收获种植植物时，有 1% 的概率获得该作物的种子", "农业"),
            ("2庄", 4, "土地开垦 I", "庄园可开拓更多地基了", "开垦"),
            ("2庄", 5, "高效种植", "解锁批量种植，一次可以完成 2×2 农田种植", "农业"),
            ("2庄", 6, "高效收割", "解锁收割机，一次可以完成 2×2 农田收割", "农业"),
            ("3庄", 7, "高效除草", "解锁高级除草剂，一次可以完成 2×2 农田除草", "农业"),
            ("3庄", 8, "高效杀虫", "解锁高级杀虫剂，一次可以完成 2×2 农田杀虫", "农业"),
            ("3庄", 9, "精细采集 I",
             ("庄园内采集树木与矿石时有 1% 的概率获得双倍副资源产出，"
              "收获麻类与养殖物时获得 2% 的额外产出"), "农业"),
            ("4庄", 10, "土地开垦 II", "庄园可开拓更多地基了", "开垦"),
            ("4庄", 11, "烹饪大师 I", "在庄园内烹饪食物时有 1% 的概率获得双倍产出", "厨艺"),
            ("5庄", 12, "种子采集 II", "在庄园收获种植植物时，有 2% 的概率获得该作物的种子", "农业"),
            ("6庄", 13, "土地开垦 III", "庄园可开拓更多地基了", "开垦"),
            ("7庄", 14, "精细采集 II",
             ("庄园内采集树木与矿石时有 2% 的概率获得双倍副资源产出，"
              "收获麻类与养殖物时获得 4% 的额外产出"), "农业"),
            ("8庄", 15, "土地开垦 IV", "庄园可开拓更多地基了", "开垦"),
            ("8庄", 16, "烹饪大师 II", "在庄园内烹饪食物时有 2% 的概率获得双倍产出", "厨艺"),
            ("9庄", 17, "种子采集 III", "在庄园收获种植植物时，有 3% 的概率获得该作物的种子", "农业"),
            ("10庄", 18, "土地开垦 V", "庄园可开拓更多地基了", "开垦"),
            ("11庄", 19, "精细采集 III",
             ("庄园内采集树木与矿石时有 3% 的概率获得双倍副资源产出，"
              "收获麻类与养殖物时获得 6% 的额外产出"), "农业"),
            ("12庄", 20, "土地开垦 VI", "庄园可开拓更多地基了", "开垦"),
            ("12庄", 21, "烹饪大师 III", "在庄园内烹饪食物时有 3% 的概率获得双倍产出", "厨艺"),
            ("13庄", 22, "种子采集 IV", "在庄园收获种植植物时，有 4% 的概率获得该作物的种子", "农业"),
            ("14庄", 23, "土地开垦 VII", "庄园可开拓更多地基了", "开垦"),
            ("15庄", 24, "精细采集 IV",
             ("庄园内采集树木与矿石时有 4% 的概率获得双倍副资源产出，"
              "收获麻类与养殖物时获得 8% 的额外产出"), "农业"),
            ("16庄", 25, "土地开垦 VIII", "庄园可开拓更多地基了", "开垦"),
            ("17庄", 26, "种子采集 V", "在庄园收获种植植物时，有 5% 的概率获得该作物的种子", "农业"),
            ("18庄", 27, "烹饪大师 IV", "在庄园内烹饪食物时有 4% 的概率获得双倍产出", "厨艺"),
            ("19庄", 28, "精细采集 V",
             ("庄园内采集树木与矿石时有 5% 的概率获得双倍副资源产出，"
              "收获麻类与养殖物时获得 10% 的额外产出"), "农业"),
            ("20庄", 29, "烹饪大师 V", "在庄园内烹饪食物时有 5% 的概率获得双倍产出", "厨艺"),
        ]

        # 按等级分组
        self.groups = {}
        for level, seq, name, desc, category in self.raw_data:
            self.groups.setdefault(level, []).append((seq, name, desc, category))

        self.current_category = "全部"
        self._create_widgets()
        self._rebuild_tree("全部")

    def _create_widgets(self):
        main_frame = ttk.Frame(self, padding=10)
        main_frame.pack(fill=tk.BOTH, expand=True)

        ttk.Label(main_frame, text="庄园科技一览", font=('Segoe UI', 14, 'bold')).pack(anchor=tk.W, pady=(0, 10))

        # 筛选按钮
        filter_frame = ttk.Frame(main_frame)
        filter_frame.pack(fill=tk.X, pady=(0, 10))
        ttk.Label(filter_frame, text="筛选：").pack(side=tk.LEFT)
        ttk.Button(filter_frame, text="全部", command=lambda: self._rebuild_tree("全部"),
                   style="Accent.TButton").pack(side=tk.LEFT, padx=2)
        ttk.Button(filter_frame, text="🌾 仅采集", command=lambda: self._rebuild_tree("农业"),
                   style="Accent.TButton").pack(side=tk.LEFT, padx=2)
        ttk.Button(filter_frame, text="🏗️ 仅开垦", command=lambda: self._rebuild_tree("开垦"),
                   style="Accent.TButton").pack(side=tk.LEFT, padx=2)
        ttk.Button(filter_frame, text="🍳 仅厨艺", command=lambda: self._rebuild_tree("厨艺"),
                   style="Accent.TButton").pack(side=tk.LEFT, padx=2)

        # 树形表格：只显示两列数据（科技名称、效果说明）
        columns = ("科技名称", "效果说明")
        self.tree = ttk.Treeview(main_frame, columns=columns, show="tree headings", height=18)
        self.tree.heading("#0", text="庄园/等级")
        self.tree.heading("科技名称", text="科技名称")
        self.tree.heading("效果说明", text="效果说明")

        # 调整列宽：等级列80，科技名称140，效果说明480（充分利用窗口宽度）
        self.tree.column("#0", width=80, anchor="center")
        self.tree.column("科技名称", width=140, anchor="w")
        self.tree.column("效果说明", width=480, anchor="w")

        # 配置父节点交替颜色标签
        self.tree.tag_configure('level_even', background='#d4e6f1')   # 偶数庄：淡蓝
        self.tree.tag_configure('level_odd', background='#fff9e0')   # 奇数庄：淡灰

        scroll_y = ttk.Scrollbar(main_frame, orient=tk.VERTICAL, command=self.tree.yview)
        self.tree.configure(yscrollcommand=scroll_y.set)

        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scroll_y.pack(side=tk.RIGHT, fill=tk.Y)

        # 关闭按钮
        btn_frame = ttk.Frame(main_frame)
        btn_frame.pack(fill=tk.X, pady=10)
        ttk.Button(btn_frame, text="关闭", command=self.destroy, style="Accent.TButton").pack(side=tk.RIGHT)

        disable_all_buttons_focus(self)

    def _rebuild_tree(self, category):
        """根据分类重建树，并为父节点行设置交替颜色"""
        self.current_category = category
        # 清空树
        for item in self.tree.get_children():
            self.tree.delete(item)

        # 按等级排序（按数字）
        for level in sorted(self.groups.keys(), key=lambda x: int(x.replace("庄", ""))):
            children = self.groups[level]
            if category != "全部":
                children = [child for child in children if child[3] == category]
            if not children:
                continue

            # 根据等级数字决定tag（奇偶交替）
            level_num = int(level.replace("庄", ""))
            tag = 'level_even' if level_num % 2 == 0 else 'level_odd'

            # 插入父节点，应用tag
            parent_id = self.tree.insert("", tk.END, text=level, open=True, tags=(tag,))
            for _, name, desc, _ in children:
                self.tree.insert(parent_id, tk.END, text="", values=(name, desc))
# ------------------------ 萌芽计划管理框架 ------------------------
class SproutPlanFrame(ttk.Frame):
    """萌芽计划管理面板 - 导师列实际为备注字段"""
    def __init__(self, parent, main_interface):
        super().__init__(parent)
        self.parent = main_interface
        self.db = main_interface.db
        self._setup_ui()
        self._refresh_list()
        disable_all_buttons_focus(self)

    def _setup_ui(self):
        toolbar = ttk.Frame(self)
        toolbar.pack(fill=tk.X, pady=(0, 10))
        ttk.Button(toolbar, text="🔄 刷新", command=self._refresh_list, style="Accent.TButton").pack(side=tk.LEFT, padx=5)
        ttk.Button(toolbar, text="📖 萌芽计划流程", command=self._show_process_window, style="Accent.TButton").pack(side=tk.LEFT, padx=5)
        self._setup_role_table(self)
        self._configure_styles()

    def _setup_role_table(self, parent):
        scroll_y = ttk.Scrollbar(parent)
        scroll_y.pack(side=tk.RIGHT, fill=tk.Y)
        scroll_x = ttk.Scrollbar(parent, orient=tk.HORIZONTAL)
        scroll_x.pack(side=tk.BOTTOM, fill=tk.X)

        columns = {
            "name": {"text": "角色名称", "width": 200},
            "server": {"text": "服务器", "width": 120},
            "status": {"text": "状态", "width": 100},
            "time": {"text": "萌芽时间", "width": 120},
            "mentor": {"text": "导师", "width": 120}   # 实际显示备注(remark)
        }
        self.tree = ttk.Treeview(parent, columns=list(columns.keys()), show="headings",
                                 yscrollcommand=scroll_y.set, xscrollcommand=scroll_x.set,
                                 selectmode="extended", height=20, style="Custom.Treeview")
        self.tree.pack(fill=tk.BOTH, expand=True)
        scroll_y.config(command=self.tree.yview)
        scroll_x.config(command=self.tree.xview)

        for col, config in columns.items():
            self.tree.heading(col, text=config["text"])
            self.tree.column(col, width=config["width"], anchor=config.get("anchor", "w"))

        # 绑定单击和双击事件
        self.tree.bind("<Button-1>", self._on_tree_click)
        self.tree.bind("<Double-1>", self._on_tree_double_click)

        # 右键菜单
        self.right_click_menu = tk.Menu(self, tearoff=0)
        self.right_click_menu.add_command(label="状态变更", command=self._status_change)
        self.right_click_menu.add_command(label="重命名", command=self._rename)
        self.right_click_menu.add_command(label="删除", command=self._delete)
        self.right_click_menu.add_command(label="详情", command=self._tree_show_detail)
        self.tree.bind("<Button-3>", self._on_right_click)

    def _configure_styles(self):
        style = ttk.Style()
        style.configure("Custom.Treeview", font=('Segoe UI', 10), rowheight=25)
        style.map("Custom.Treeview", background=[('selected', '#4a6987')],
                  foreground=[('selected', 'white')])

    def _refresh_list(self):
        """刷新列表：显示服务器、萌芽时间（已过时长）、导师（备注）"""
        try:
            for item in self.tree.get_children():
                self.tree.delete(item)

            # 修改：排除会员甄选服的角色（server = VIP_SERVER_NAME）
            roles = self.db.fetch_all("""
                SELECT id, name, server, status, start_time, remark
                FROM roles
                WHERE status=? AND is_group=0 AND server != ?
                ORDER BY name
            """, (Status.SPROUT, VIP_SERVER_NAME))

            for role_id, name, server, status, start_time, remark in roles:
                display_name = self._get_display_name(name, role_id)
                server_display = server if server else "未知"

                # 计算已过时间（萌芽时间）
                elapsed_str = "未知"
                if start_time:
                    try:
                        start = datetime.datetime.strptime(start_time, '%Y-%m-%d %H:%M:%S')
                        now = datetime.datetime.now()
                        elapsed = now - start
                        days = elapsed.days
                        hours = elapsed.seconds // 3600
                        if days > 0:
                            elapsed_str = f"已过{days}天{hours}小时"
                        else:
                            elapsed_str = f"已过{hours}小时"
                    except Exception:
                        elapsed_str = "格式错误"
                else:
                    elapsed_str = "未开始"

                mentor_display = remark if remark else ""   # 备注作为导师显示

                self.tree.insert("", "end", iid=str(role_id),
                                values=(display_name, server_display, status, elapsed_str, mentor_display))
        except Exception as e:
            logging.error(f"刷新萌芽计划列表失败: {e}")
            messagebox.showerror("错误", "加载萌芽计划列表失败，请检查数据库", parent=self)
 

    def _get_display_name(self, db_name: str, role_id: int = None) -> str:
        if role_id:
            row = self.db.fetch_one("SELECT original_name FROM roles WHERE id=?", (role_id,))
            if row and row[0]:
                return row[0]
        if db_name is None:
            return ""
        if "(" in db_name and ")" in db_name:
            return db_name.split("(")[0]
        return db_name

    # ---------------- 单击 / 双击事件 ----------------
    def _on_tree_click(self, event):
        """单击事件：如果是导师列则弹出编辑框（编辑备注）"""
        region = self.tree.identify_region(event.x, event.y)
        if region != "cell":
            return
        column = self.tree.identify_column(event.x)
        if column == "#5":  # 导师列（第5列）
            item = self.tree.identify_row(event.y)
            if item:
                self.tree.selection_set(item)
                self.tree.focus(item)
                self._edit_mentor()
                return "break"

    def _on_tree_double_click(self, event):
        """双击事件：非导师列显示角色详情"""
        region = self.tree.identify_region(event.x, event.y)
        if region != "cell":
            return
        column = self.tree.identify_column(event.x)
        if column == "#5":
            return
        item = self.tree.identify_row(event.y)
        if item:
            role_id = int(item)
            self.parent._show_role_details_by_id(role_id)

    # ---------------- 编辑导师（实际编辑备注） ----------------
    def _edit_mentor(self):
        selected = self.tree.selection()
        if not selected:
            messagebox.showwarning("提示", "请先选择一个角色", parent=self)
            return
        item = selected[0]
        role_id = int(item)
        current_remark = self.tree.item(item, "values")[4]  # 第5列是导师（实际是备注）
        new_remark = simpledialog.askstring("编辑导师", "请输入导师名称（可为空）:",
                                            initialvalue=current_remark, parent=self)
        if new_remark is None:
            return
        try:
            # 更新备注字段
            self.db.execute("UPDATE roles SET remark=? WHERE id=?", (new_remark, role_id))
            # 更新界面显示
            values = list(self.tree.item(item, "values"))
            values[4] = new_remark
            self.tree.item(item, values=values)
            messagebox.showinfo("成功", f"导师已更新为: {new_remark if new_remark else '（空）'}", parent=self)
        except Exception as e:
            messagebox.showerror("错误", f"更新导师失败: {e}", parent=self)

    # ---------------- 右键菜单功能 ----------------
    def _on_right_click(self, event):
        item = self.tree.identify_row(event.y)
        if item:
            self.tree.selection_set(item)
            self.tree.focus(item)
            try:
                self.right_click_menu.tk_popup(event.x_root, event.y_root)
            finally:
                self.right_click_menu.grab_release()

    def _tree_show_detail(self):
        selected = self.tree.selection()
        if not selected:
            messagebox.showwarning("提示", "请先选择一个角色", parent=self)
            return
        item = selected[0]
        role_id = int(item)
        self.parent._show_role_details_by_id(role_id)

    def _status_change(self):
        selected = self.tree.selection()
        if not selected:
            return
        item = selected[0]
        role_id = int(item)
        role_name = self._get_display_name(None, role_id)
        current_mode = self.db.fetch_one("SELECT mode FROM roles WHERE id=?", (role_id,))[0]
        current_status = self.tree.item(item, "values")[2]
        self._show_status_change_dialog(role_id, role_name, current_mode, current_status)

    def _show_status_change_dialog(self, role_id, role_name, current_mode, current_status):
        sprout_used = self.db.fetch_one("SELECT sprout_used FROM roles WHERE id=?", (role_id,))[0]
        dialog = tk.Toplevel(self)
        dialog.title(f"状态变更 - {role_name}")
        dialog.geometry("400x330")
        dialog.transient(self)
        dialog.grab_set()
        main_frame = ttk.Frame(dialog, padding=15)
        main_frame.pack(fill=tk.BOTH, expand=True)

        ttk.Label(main_frame, text="模式:").pack(anchor="w", pady=5)
        mode_var = tk.StringVar(value=current_mode)
        mode_combo = ttk.Combobox(main_frame, textvariable=mode_var, values=Mode.ALL, state="readonly")
        mode_combo.pack(fill=tk.X, pady=5)

        ttk.Label(main_frame, text="状态:").pack(anchor="w", pady=5)
        status_var = tk.StringVar(value=current_status)
        status_combo = ttk.Combobox(main_frame, textvariable=status_var, values=Status.ALL, state="readonly")
        status_combo.pack(fill=tk.X, pady=5)

        def on_mode_change(*args):
            new_mode = mode_var.get()
            if new_mode == Mode.NORMAL:
                status_var.set(Status.NONE)
            elif new_mode in REGRESSION_MODES:
                status_var.set(Status.OFFLINE)
            elif new_mode == Mode.UNFIXED:
                status_var.set(Status.OFFLINE)
            elif new_mode == Mode.BANNED:
                status_var.set(Status.BANNED)
            elif new_mode == Mode.SPROUT:
                if sprout_used:
                    messagebox.showerror("禁止", "该角色已使用过萌芽计划且已过期，不能再选择萌芽计划模式", parent=dialog)
                    mode_var.set(current_mode)
                    return
                status_var.set(Status.SPROUT)
        mode_var.trace("w", on_mode_change)

        ttk.Label(main_frame, text="已经进入该状态天数:").pack(anchor="w", pady=5)
        days_frame = ttk.Frame(main_frame)
        days_frame.pack(fill=tk.X, pady=5)
        ttk.Label(days_frame, text="天数:").pack(side=tk.LEFT)
        days_var = tk.IntVar(value=0)
        days_spin = ttk.Spinbox(days_frame, from_=0, to=30, textvariable=days_var, width=5)
        days_spin.pack(side=tk.LEFT, padx=5)
        days_limit_label = ttk.Label(days_frame, text="", foreground="red")
        days_limit_label.pack(side=tk.LEFT, padx=5)

        def update_days_limit(*args):
            st = status_var.get()
            max_days = get_status_max_days(mode_var.get(), st)
            if max_days > 0:
                days_limit_label.config(text=f"(最大{max_days}天)")
                days_spin.config(to=max_days)
            else:
                days_limit_label.config(text="")
                days_spin.config(to=30)
        status_var.trace("w", update_days_limit)
        update_days_limit()

        btn_frame = ttk.Frame(main_frame)
        btn_frame.pack(fill=tk.X, pady=10)

        def confirm():
            new_mode = mode_var.get()
            new_status = status_var.get()
            days = days_var.get()
            max_days = get_status_max_days(mode_var.get(), new_status)
            if max_days > 0 and days > max_days:
                messagebox.showerror("天数错误", f"{new_status}的最大天数为{max_days}天", parent=dialog)
                return
            if new_status in (Status.OFFLINE, Status.LOGIN, Status.SPROUT):
                start_time = datetime.datetime.now() - datetime.timedelta(days=days)
                start_time_str = start_time.strftime('%Y-%m-%d %H:%M:%S')
            else:
                start_time_str = None
            try:
                self.db.execute("UPDATE roles SET mode=?, status=?, start_time=? WHERE id=?",
                                (new_mode, new_status, start_time_str, role_id))
                dialog.destroy()
                self._refresh_list()
                self.parent.update_status_lists()
                messagebox.showinfo("变更成功", f"角色 {role_name} 的状态已更新", parent=self)
                logging.info(f"变更状态: {role_name} -> {new_mode}/{new_status} (days: {days})")
            except Exception as e:
                messagebox.showerror("变更失败", f"状态变更出错: {str(e)}", parent=dialog)
                logging.error(f"状态变更失败: {e}")

        ttk.Button(btn_frame, text="确认变更", command=confirm, style="Accent.TButton").pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="取消", command=dialog.destroy).pack(side=tk.RIGHT, padx=5)
        disable_all_buttons_focus(dialog)

    def _rename(self):
        selected = self.tree.selection()
        if not selected:
            return
        item = selected[0]
        role_id = int(item)
        old_name = self._get_display_name(None, role_id)
        dialog = tk.Toplevel(self)
        dialog.title(f"重命名 - {old_name}")
        dialog.geometry("400x200")
        dialog.transient(self)
        dialog.grab_set()
        main_frame = ttk.Frame(dialog, padding=15)
        main_frame.pack(fill=tk.BOTH, expand=True)

        ttk.Label(main_frame, text="新名称:").pack(anchor="w", pady=5)
        new_name_entry = ttk.Entry(main_frame)
        new_name_entry.pack(fill=tk.X, pady=5)
        new_name_entry.insert(0, old_name)
        new_name_entry.select_range(0, tk.END)
        new_name_entry.focus_set()

        btn_frame = ttk.Frame(main_frame)
        btn_frame.pack(fill=tk.X, pady=10)

        def confirm():
            new_name = new_name_entry.get().strip()
            if not new_name:
                messagebox.showwarning("输入错误", "名称不能为空", parent=dialog)
                return
            if new_name == old_name:
                dialog.destroy()
                return
            try:
                exists = self.db.fetch_one("SELECT 1 FROM roles WHERE name=?", (new_name,))
                if exists:
                    messagebox.showerror("错误", f"名称 '{new_name}' 已存在", parent=dialog)
                    return
                self.db.execute("UPDATE roles SET name=? WHERE id=?", (new_name, role_id))
                dialog.destroy()
                self._refresh_list()
                self.parent.update_status_lists()
                messagebox.showinfo("重命名成功", f"名称已从 '{old_name}' 更改为 '{new_name}'", parent=self)
                logging.info(f"重命名: {old_name} -> {new_name}")
            except Exception as e:
                messagebox.showerror("重命名失败", f"重命名出错: {str(e)}", parent=dialog)
                logging.error(f"重命名失败: {e}")

        ttk.Button(btn_frame, text="确认", command=confirm, style="Accent.TButton").pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="取消", command=dialog.destroy).pack(side=tk.RIGHT, padx=5)
        disable_all_buttons_focus(dialog)

    def _delete(self):
        selected = self.tree.selection()
        if not selected:
            return
        item = selected[0]
        role_id = int(item)
        role_name = self._get_display_name(None, role_id)
        confirm = messagebox.askyesno("确认删除", f"确定要删除角色 '{role_name}' 吗？", parent=self)
        if not confirm:
            return
        try:
            self.db.execute("DELETE FROM roles WHERE id=?", (role_id,))
            self._refresh_list()
            self.parent.update_status_lists()
            messagebox.showinfo("删除成功", f"角色 '{role_name}' 已删除", parent=self)
            logging.info(f"删除角色: {role_name}")
        except Exception as e:
            messagebox.showerror("删除失败", f"删除出错: {str(e)}", parent=self)
            logging.error(f"删除失败: {e}")

    # ---------------- 萌芽计划流程窗口 ----------------
    def _show_process_window(self):
        process_text = """【种子阶段】
1. 庄园等级达到4级
2. 完成职业认证
3. 累计通关2次每日行动-普通模式
4. 装备战斗等级10级以上的武器或护甲

【萌芽阶段】
1. 庄园等级达到7级
2. 职业进阶为中级职业
3. 累计通关3次每日行动-普通模式
4. 装备战斗等级20级以上的武器或护甲

【幼苗阶段】
1. 庄园等级达到10级
2. 任一异变核心升至3星
3. 累计通关1次每日行动-讨伐模式
4. 30-70级任一护甲专研等级达到10级

【成熟阶段】
1. 庄园等级达到13级
2. 通关1次每周行动-雪线围猎
3. 48-70级任一护甲专研等级达到10级
4. 潜能养成度达到500分

【结果阶段】
1. 庄园等级达到14级
2. 通关3次每周行动-讨伐模式
3. 通关2次每周行动-雪线围猎
4. 60至70级任一护甲专研等级达到15级"""

        dialog = tk.Toplevel(self)
        dialog.title("萌芽计划流程说明")
        dialog.geometry("500x500")
        dialog.transient(self)
        dialog.grab_set()

        main_frame = ttk.Frame(dialog, padding=10)
        main_frame.pack(fill=tk.BOTH, expand=True)

        text_widget = tk.Text(main_frame, wrap=tk.WORD, font=('Segoe UI', 10), bg='#f5f5f5', relief=tk.FLAT)
        text_widget.insert(tk.END, process_text)
        text_widget.config(state=tk.DISABLED)

        scrollbar = ttk.Scrollbar(main_frame, orient=tk.VERTICAL, command=text_widget.yview)
        text_widget.configure(yscrollcommand=scrollbar.set)
        text_widget.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        btn_frame = ttk.Frame(main_frame)
        btn_frame.pack(fill=tk.X, pady=(10, 0))
        ttk.Button(btn_frame, text="关闭", command=dialog.destroy, style="Accent.TButton").pack(side=tk.RIGHT)
        disable_all_buttons_focus(dialog)

# ------------------------ 萌芽计划管理窗口（保留独立窗口入口）--------------------
class SproutPlanWindow(tk.Toplevel):
    def __init__(self, parent):
        super().__init__(parent)
        self.title("萌芽计划管理")
        self.geometry("1000x600")
        self.frame = SproutPlanFrame(self, parent)
        self.frame.pack(fill=tk.BOTH, expand=True)



# ------------------------ 角色管理器框架（内嵌版本，新增搜索框）--------------------
class RoleManagerFrame(ttk.Frame, GroupOperationsMixin):
    def __init__(self, parent, main_interface):
        super().__init__(parent)
        self.parent = main_interface
        self.db = main_interface.db
        self.sort_by = tk.StringVar(value="按名称")

        # 搜索相关
        self.search_var = tk.StringVar()
        self.suggestion_window = None
        self.suggestion_listbox = None
        self.suggestion_map = {}          # display_path -> (type, role_id)
        self.id_to_item = {}              # role_id -> iid (用于快速跳转)

        self._setup_ui()
        disable_all_buttons_focus(self)

    def _setup_ui(self):
        # ---------- 搜索框 ----------
        search_frame = ttk.Frame(self)
        search_frame.pack(fill=tk.X, pady=(0, 5), padx=5)

        ttk.Label(search_frame, text="🔍 搜索:").pack(side=tk.LEFT)
        self.search_entry = ttk.Entry(search_frame, textvariable=self.search_var, width=40)
        self.search_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=5)
        ttk.Button(search_frame, text="清除", command=self.clear_search, style="Accent.TButton").pack(side=tk.LEFT, padx=2)
        ttk.Label(search_frame, text="💡 输入关键词搜索角色/服务器/组/备注，点击跳转", font=('Segoe UI', 8), foreground="gray").pack(side=tk.LEFT, padx=10)

        self.search_var.trace("w", self._on_search_input)
        self._create_suggestion_window()

        # ---------- 第一行工具栏 ----------
        toolbar_row1 = ttk.Frame(self)
        toolbar_row1.pack(fill=tk.X, pady=(0, 5))
        ttk.Button(toolbar_row1, text="🔍 搜索", command=self.parent.open_search_dialog, style="Accent.TButton").pack(side=tk.LEFT, padx=5)
        ttk.Button(toolbar_row1, text="📥 导入在线角色", command=self.parent.open_import_windows_dialog, style="Accent.TButton").pack(side=tk.LEFT, padx=5)
        ttk.Button(toolbar_row1, text="➕ 添加组", command=self._show_add_group_dialog, style="Accent.TButton").pack(side=tk.LEFT, padx=5)
        ttk.Button(toolbar_row1, text="🗑️ 一键删除", command=self._show_delete_dialog, style="Danger.TButton").pack(side=tk.LEFT, padx=5)
        ttk.Button(toolbar_row1, text="🔄 重置状态", command=self._refresh_selected_status, style="Accent.TButton").pack(side=tk.LEFT, padx=5)

        ttk.Label(toolbar_row1, text="排序：").pack(side=tk.LEFT, padx=(20,5))
        self.sort_combo = ttk.Combobox(toolbar_row1, textvariable=self.sort_by,
                                    values=["按名称", "金条升序", "金条降序", "按服类型（经典服在前）", "按服类型（共创服在前）"],
                                    state="readonly", width=18)
        self.sort_combo.pack(side=tk.LEFT, padx=5)
        self.sort_combo.bind("<<ComboboxSelected>>", lambda e: self._refresh_list())
        ttk.Button(toolbar_row1, text="🔄 刷新列表", command=self._refresh_list).pack(side=tk.RIGHT, padx=5)

        # ---------- 第二行工具栏 ----------
        toolbar_row2 = ttk.Frame(self)
        toolbar_row2.pack(fill=tk.X, pady=(0, 10))
        ttk.Label(toolbar_row2, text="模式转换：").pack(side=tk.LEFT, padx=5)
        self._add_mode_buttons(toolbar_row2)

        # ---------- 表格 ----------
        self._setup_role_table(self)
        self._configure_styles()
        self._refresh_list()

        # ---------- 右键菜单 ----------
        self.right_click_menu = tk.Menu(self, tearoff=0)
        self.right_click_menu.add_command(label="状态变更", command=self._tree_status_change)
        self.right_click_menu.add_command(label="重命名", command=self._tree_rename)
        self.right_click_menu.add_command(label="删除", command=self._tree_delete)
        self.right_click_menu.add_command(label="详情", command=self._tree_show_detail)
        self.right_click_menu.add_separator()
        self.right_click_menu.add_command(label="加入组...", command=self._tree_join_group)
        self.right_click_menu.add_command(label="封交易标记", command=self._tree_toggle_trade_banned)
        self.tree.bind("<Button-3>", self._on_tree_right_click)

    # ===================== 搜索相关方法 =====================
    def _create_suggestion_window(self):
        self.suggestion_window = tk.Toplevel(self.winfo_toplevel())
        self.suggestion_window.withdraw()
        self.suggestion_window.overrideredirect(True)
        self.suggestion_window.configure(bg='white')

        self.suggestion_listbox = tk.Listbox(
            self.suggestion_window,
            height=12,
            font=('Segoe UI', 10),
            relief=tk.SUNKEN,
            borderwidth=1,
            activestyle='dotbox',
            selectmode=tk.SINGLE,
            bg='white',
            fg='black'
        )
        self.suggestion_listbox.pack(fill=tk.BOTH, expand=True)

        self.suggestion_listbox.bind("<<ListboxSelect>>", self._on_suggestion_select)
        self.suggestion_listbox.bind("<Button-1>", self._on_suggestion_click)

        self.suggestion_window.bind("<FocusOut>", lambda e: self._hide_suggestions())
        self.suggestion_window.bind("<Escape>", lambda e: self._hide_suggestions())

    def _on_search_input(self, *args):
        keyword = self.search_var.get().strip()
        if not keyword:
            self._hide_suggestions()
            return

        # 查询角色（匹配角色名、服务器、备注）
        roles = self.db.fetch_all("""
            SELECT id, original_name, server, remark
            FROM roles
            WHERE is_group=0
              AND (original_name LIKE ? OR server LIKE ? OR remark LIKE ?)
            ORDER BY original_name
            LIMIT 30
        """, (f"%{keyword}%", f"%{keyword}%", f"%{keyword}%"))

        # 查询组（匹配组名）
        groups = self.db.fetch_all("""
            SELECT id, original_name
            FROM roles
            WHERE is_group=1
              AND original_name LIKE ?
            ORDER BY original_name
            LIMIT 10
        """, (f"%{keyword}%",))

        if not roles and not groups:
            self._hide_suggestions()
            return

        self.suggestion_map.clear()
        self.suggestion_listbox.delete(0, tk.END)

        for rid, name, server, remark in roles:
            server = server or "未知服务器"
            display = f"{name} → {server}"
            if remark:
                display += f" (备注:{remark[:20]})"
            self.suggestion_listbox.insert(tk.END, display)
            self.suggestion_map[display] = ('role', rid)

        for gid, name in groups:
            display = f"📁 {name} (组)"
            self.suggestion_listbox.insert(tk.END, display)
            self.suggestion_map[display] = ('group', gid)

        self._show_suggestions()

    def _show_suggestions(self):
        if not self.suggestion_window.winfo_exists():
            return
        x = self.search_entry.winfo_rootx()
        y = self.search_entry.winfo_rooty() + self.search_entry.winfo_height() + 2
        width = self.search_entry.winfo_width()
        height = min(self.suggestion_listbox.winfo_reqheight(), 300)
        self.suggestion_window.geometry(f"{width}x{height}+{x}+{y}")
        self.suggestion_window.deiconify()
        self.suggestion_window.lift()
        self.suggestion_window.focus_force()
        self.suggestion_window.update_idletasks()

    def _hide_suggestions(self):
        if self.suggestion_window and self.suggestion_window.winfo_exists():
            self.suggestion_window.withdraw()

    def _on_suggestion_select(self, event):
        selection = self.suggestion_listbox.curselection()
        if selection:
            idx = selection[0]
            display = self.suggestion_listbox.get(idx)
            item = self.suggestion_map.get(display)
            if item:
                obj_type, obj_id = item
                self._jump_to_node(obj_type, obj_id)
                self._hide_suggestions()

    def _on_suggestion_click(self, event):
        self._on_suggestion_select(event)

    def _jump_to_node(self, obj_type, obj_id):
        # 清除现有高亮
        for item in self.tree.get_children():
            self._remove_highlight(item)
            for child in self.tree.get_children(item):
                self._remove_highlight(child)

        if obj_type == 'role':
            iid = self.id_to_item.get(obj_id)
            if iid:
                # 展开父节点
                parent = self.tree.parent(iid)
                while parent:
                    self.tree.item(parent, open=True)
                    parent = self.tree.parent(parent)
                self.tree.see(iid)
                self.tree.selection_set(iid)
                self._add_highlight(iid)
            else:
                messagebox.showinfo("提示", "该角色可能已被删除或不在当前视图中", parent=self)

        elif obj_type == 'group':
            iid = self.id_to_item.get(obj_id)
            if iid:
                self.tree.see(iid)
                self.tree.selection_set(iid)
                self._add_highlight(iid)
            else:
                messagebox.showinfo("提示", "该组可能已被删除", parent=self)

    def _add_highlight(self, item):
        current = self.tree.item(item, 'tags')
        if isinstance(current, str):
            tags = current.split()
        else:
            tags = list(current) if current else []
        if 'highlight' not in tags:
            tags.append('highlight')
            self.tree.item(item, tags=' '.join(tags))
        self.tree.tag_configure('highlight', background='#FFFACD')

    def _remove_highlight(self, item):
        current = self.tree.item(item, 'tags')
        if isinstance(current, str):
            tags = current.split()
        else:
            tags = list(current) if current else []
        if 'highlight' in tags:
            tags.remove('highlight')
            self.tree.item(item, tags=' '.join(tags) if tags else '')

    def clear_search(self):
        self.search_var.set("")
        self._hide_suggestions()
        for item in self.tree.get_children():
            self._remove_highlight(item)
            for child in self.tree.get_children(item):
                self._remove_highlight(child)

    # ===================== 原有方法 =====================
    def _on_tree_right_click(self, event):
        item = self.tree.identify_row(event.y)
        if item:
            self.tree.selection_set(item)
            self.tree.focus(item)
            try:
                self.right_click_menu.tk_popup(event.x_root, event.y_root)
            finally:
                self.right_click_menu.grab_release()

    def _tree_show_detail(self):
        selected = self.tree.selection()
        if not selected:
            messagebox.showwarning("提示", "请先选择一个角色或组", parent=self)
            return
        item = selected[0]
        role_id = int(self.tree.item(item, "text"))
        is_group = "📁" in self.tree.item(item, "values")[0]
        if is_group:
            self._show_group_details_by_id(role_id)
        else:
            self._show_role_details_by_id(role_id)

    def _tree_status_change(self):
        selected = self.tree.selection()
        if not selected:
            return
        item = selected[0]
        role_id = int(self.tree.item(item, "text"))
        role_name = self._get_display_name(None, role_id)
        is_group = "📁" in self.tree.item(item, "values")[0]
        current_mode = self.db.fetch_one("SELECT mode FROM roles WHERE id=?", (role_id,))[0]
        current_status = self.tree.item(item, "values")[3]
        self._show_status_change_dialog_for_role(role_id, role_name, is_group, current_mode, current_status)

    def _show_status_change_dialog_for_role(self, role_id, role_name, is_group, current_mode, current_status):
        row = self.db.fetch_one("SELECT server, sprout_used FROM roles WHERE id=?", (role_id,))
        if not row:
            messagebox.showerror("错误", "未找到角色数据", parent=self)
            return
        server, sprout_used = row
        is_vip = self.db.is_vip_server(server) if server else False

        dialog = tk.Toplevel(self)
        dialog.title(f"状态变更 - {role_name}")
        dialog.geometry("400x330")
        dialog.transient(self)
        dialog.grab_set()

        main_frame = ttk.Frame(dialog, padding=15)
        main_frame.pack(fill=tk.BOTH, expand=True)

        ttk.Label(main_frame, text="模式:").pack(anchor="w", pady=5)
        mode_var = tk.StringVar(value=current_mode)
        mode_values = VIP_ALLOWED_MODES if is_vip else Mode.ALL
        mode_combo = ttk.Combobox(main_frame, textvariable=mode_var, values=mode_values, state="readonly")
        mode_combo.pack(fill=tk.X, pady=5)

        ttk.Label(main_frame, text="状态:").pack(anchor="w", pady=5)
        status_var = tk.StringVar(value=current_status)
        status_combo = ttk.Combobox(main_frame, textvariable=status_var, values=Status.ALL, state="readonly")
        status_combo.pack(fill=tk.X, pady=5)

        def on_mode_change(*args):
            new_mode = mode_var.get()
            if new_mode == Mode.NORMAL:
                status_var.set(Status.NONE)
            elif new_mode in REGRESSION_MODES:
                status_var.set(Status.OFFLINE)
            elif new_mode == Mode.UNFIXED:
                status_var.set(Status.OFFLINE)
            elif new_mode == Mode.BANNED:
                status_var.set(Status.BANNED)
            elif new_mode == Mode.SPROUT:
                if sprout_used:
                    messagebox.showerror("禁止", "该角色已使用过萌芽计划且已过期，不能再选择萌芽计划模式", parent=dialog)
                    mode_var.set(current_mode)
                    return
                status_var.set(Status.SPROUT)
        mode_var.trace("w", on_mode_change)

        ttk.Label(main_frame, text="已经进入该状态天数:").pack(anchor="w", pady=5)
        days_frame = ttk.Frame(main_frame)
        days_frame.pack(fill=tk.X, pady=5)
        ttk.Label(days_frame, text="天数:").pack(side=tk.LEFT)
        days_var = tk.IntVar(value=0)
        days_spin = ttk.Spinbox(days_frame, from_=0, to=30, textvariable=days_var, width=5)
        days_spin.pack(side=tk.LEFT, padx=5)
        days_limit_label = ttk.Label(days_frame, text="", foreground="red")
        days_limit_label.pack(side=tk.LEFT, padx=5)

        def update_days_limit(*args):
            st = status_var.get()
            max_days = get_status_max_days(mode_var.get(), st)
            if max_days > 0:
                days_limit_label.config(text=f"(最大{max_days}天)")
                days_spin.config(to=max_days)
            else:
                days_limit_label.config(text="")
                days_spin.config(to=30)
        status_var.trace("w", update_days_limit)
        update_days_limit()

        btn_frame = ttk.Frame(main_frame)
        btn_frame.pack(fill=tk.X, pady=10)

        def confirm():
            new_mode = mode_var.get()
            new_status = status_var.get()
            days = days_var.get()
            max_days = get_status_max_days(mode_var.get(), new_status)
            if max_days > 0 and days > max_days:
                messagebox.showerror("天数错误", f"{new_status}的最大天数为{max_days}天", parent=dialog)
                return
            if new_status in (Status.OFFLINE, Status.LOGIN, Status.SPROUT):
                start_time = datetime.datetime.now() - datetime.timedelta(days=days)
                start_time_str = start_time.strftime('%Y-%m-%d %H:%M:%S')
            else:
                start_time_str = None
            try:
                self.db.execute("UPDATE roles SET mode=?, status=?, start_time=? WHERE id=?",
                                (new_mode, new_status, start_time_str, role_id))
                if is_group:
                    self.db.execute("UPDATE roles SET mode=?, status=?, start_time=? WHERE parent_group_id=?",
                                    (new_mode, new_status, start_time_str, role_id))
                dialog.destroy()
                self._refresh_list()
                self.parent.update_status_lists()
                messagebox.showinfo("变更成功", f"{'组' if is_group else '角色'} {role_name} 的状态已更新", parent=self)
                logging.info(f"变更状态: {role_name} -> {new_mode}/{new_status} (days: {days})")
            except Exception as e:
                messagebox.showerror("变更失败", f"状态变更出错: {str(e)}", parent=dialog)
                logging.error(f"状态变更失败: {e}")

        ttk.Button(btn_frame, text="确认变更", command=confirm, style="Accent.TButton").pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="取消", command=dialog.destroy).pack(side=tk.RIGHT, padx=5)
        disable_all_buttons_focus(dialog)

    def _tree_rename(self):
        selected = self.tree.selection()
        if not selected:
            return
        item = selected[0]
        role_id = int(self.tree.item(item, "text"))
        old_name = self._get_display_name(None, role_id)
        is_group = "📁" in self.tree.item(item, "values")[0]
        self._show_rename_dialog_for_role(role_id, old_name, is_group)

    def _show_rename_dialog_for_role(self, role_id, old_name, is_group):
        dialog = tk.Toplevel(self)
        dialog.title(f"重命名 - {old_name}")
        dialog.geometry("400x200")
        dialog.transient(self)
        dialog.grab_set()
        main_frame = ttk.Frame(dialog, padding=15)
        main_frame.pack(fill=tk.BOTH, expand=True)
        ttk.Label(main_frame, text="新名称:").pack(anchor="w", pady=5)
        new_name_entry = ttk.Entry(main_frame)
        new_name_entry.pack(fill=tk.X, pady=5)
        new_name_entry.insert(0, old_name)
        new_name_entry.select_range(0, tk.END)
        new_name_entry.focus_set()
        btn_frame = ttk.Frame(main_frame)
        btn_frame.pack(fill=tk.X, pady=10)
        def confirm():
            new_name = new_name_entry.get().strip()
            if not new_name:
                messagebox.showwarning("输入错误", "名称不能为空", parent=dialog)
                return
            if new_name == old_name:
                dialog.destroy()
                return
            try:
                exists = self.db.fetch_one("SELECT 1 FROM roles WHERE name=?", (new_name,))
                if exists:
                    messagebox.showerror("错误", f"名称 '{new_name}' 已存在", parent=dialog)
                    return
                self.db.execute("UPDATE roles SET name=? WHERE id=?", (new_name, role_id))
                dialog.destroy()
                self._refresh_list()
                self.parent.update_status_lists()
                messagebox.showinfo("重命名成功", f"名称已从 '{old_name}' 更改为 '{new_name}'", parent=self)
                logging.info(f"重命名: {old_name} -> {new_name}")
            except Exception as e:
                messagebox.showerror("重命名失败", f"重命名出错: {str(e)}", parent=dialog)
                logging.error(f"重命名失败: {e}")
        ttk.Button(btn_frame, text="确认", command=confirm, style="Accent.TButton").pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="取消", command=dialog.destroy).pack(side=tk.RIGHT, padx=5)
        disable_all_buttons_focus(dialog)

    def _tree_delete(self):
        selected = self.tree.selection()
        if not selected:
            return
        item = selected[0]
        role_id = int(self.tree.item(item, "text"))
        role_name = self._get_display_name(None, role_id)
        is_group = "📁" in self.tree.item(item, "values")[0]
        if is_group:
            member_count = self.db.fetch_one("SELECT COUNT(*) FROM roles WHERE parent_group_id=?", (role_id,))[0]
            confirm = messagebox.askyesno("确认删除",
                                          f"确定要删除组 '{role_name}' 及其所有成员 ({member_count} 个角色)吗？",
                                          parent=self)
        else:
            confirm = messagebox.askyesno("确认删除", f"确定要删除角色 '{role_name}' 吗？", parent=self)
        if not confirm:
            return
        try:
            if is_group:
                self.db.execute("DELETE FROM roles WHERE parent_group_id=?", (role_id,))
            self.db.execute("DELETE FROM roles WHERE id=?", (role_id,))
            self._refresh_list()
            self.parent.update_status_lists()
            messagebox.showinfo("删除成功", f"{'组' if is_group else '角色'} '{role_name}' 已删除", parent=self)
            logging.info(f"删除{'组' if is_group else '角色'}: {role_name}")
        except Exception as e:
            messagebox.showerror("删除失败", f"删除出错: {str(e)}", parent=self)
            logging.error(f"删除失败: {e}")

    def _tree_join_group(self):
        selected = self.tree.selection()
        if not selected:
            return
        if len(selected) > 1:
            messagebox.showwarning("提示", "一次只能选择一个角色加入组", parent=self)
            return
        item = selected[0]
        role_id = int(self.tree.item(item, "text"))
        role_name = self._get_display_name(None, role_id)
        is_group = "📁" in self.tree.item(item, "values")[0]
        if is_group:
            messagebox.showwarning("提示", "组不能加入另一个组，请选择角色", parent=self)
            return
        groups = self.db.fetch_all("SELECT id, name FROM roles WHERE is_group=1 ORDER BY name")
        if not groups:
            messagebox.showinfo("提示", "当前没有可用的组", parent=self)
            return
        dialog = tk.Toplevel(self)
        dialog.title("选择目标组")
        dialog.geometry("400x250")
        dialog.transient(self)
        dialog.grab_set()
        main_frame = ttk.Frame(dialog, padding=15)
        main_frame.pack(fill=tk.BOTH, expand=True)
        ttk.Label(main_frame, text=f"将角色 '{role_name}' 加入：").pack(anchor="w", pady=5)
        group_var = tk.StringVar()
        group_combo = ttk.Combobox(main_frame, textvariable=group_var, state="readonly")
        group_combo['values'] = [g[1] for g in groups]
        group_combo.pack(fill=tk.X, pady=5)
        if groups:
            group_combo.current(0)
        btn_frame = ttk.Frame(main_frame)
        btn_frame.pack(fill=tk.X, pady=10)
        def confirm():
            selected_group_name = group_var.get()
            if not selected_group_name:
                messagebox.showwarning("提示", "请选择一个组", parent=dialog)
                return
            group_id = [g[0] for g in groups if g[1] == selected_group_name][0]
            try:
                self.db.execute("UPDATE roles SET parent_group_id=? WHERE id=?", (group_id, role_id))
                dialog.destroy()
                self._refresh_list()
                self.parent.update_status_lists()
                messagebox.showinfo("加入成功", f"角色 {role_name} 已加入组 {selected_group_name}", parent=self)
                logging.info(f"角色 {role_name} 加入组 {selected_group_name}")
            except Exception as e:
                messagebox.showerror("加入失败", f"发生错误: {str(e)}", parent=dialog)
                logging.error(f"加入组失败: {e}")
        ttk.Button(btn_frame, text="确认", command=confirm, style="Accent.TButton").pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="取消", command=dialog.destroy).pack(side=tk.RIGHT, padx=5)
        disable_all_buttons_focus(dialog)

    def _tree_toggle_trade_banned(self):
        selected = self.tree.selection()
        if not selected:
            return
        item = selected[0]
        role_id = int(self.tree.item(item, "text"))
        current = self.db.fetch_one("SELECT trade_banned FROM roles WHERE id=?", (role_id,))[0]
        new_val = 0 if current else 1
        now_str = datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')
        if new_val:
            self.db.execute("UPDATE roles SET trade_banned=1, trade_banned_time=? WHERE id=?", (now_str, role_id))
        else:
            self.db.execute("UPDATE roles SET trade_banned=0, trade_banned_time=NULL WHERE id=?", (role_id,))
        self._refresh_list()
        self.parent.update_status_lists()
        messagebox.showinfo("标记成功", f"已{'标记' if new_val else '取消标记'}封交易", parent=self)

    def _add_mode_buttons(self, parent: ttk.Frame):
        mode_frame = ttk.Frame(parent)
        mode_frame.pack(side=tk.LEFT, padx=10)
        mode_buttons = [
            ("正常模式", "normal", self._convert_to_normal),
            ("卡回归", "regression", self._convert_to_regression),
            ("封号", "banned", self._convert_to_banned),
            ("萌芽计划", "sprout", self._convert_to_sprout)
        ]
        for text, style_suffix, command in mode_buttons:
            btn = ttk.Button(mode_frame, text=text, command=command, style=f"Mode.{style_suffix}.TButton")
            btn.pack(side=tk.LEFT, padx=2)

    def _setup_role_table(self, parent: ttk.Frame):
        scroll_y = ttk.Scrollbar(parent)
        scroll_y.pack(side=tk.RIGHT, fill=tk.Y)
        scroll_x = ttk.Scrollbar(parent, orient=tk.HORIZONTAL)
        scroll_x.pack(side=tk.BOTTOM, fill=tk.X)
        columns = {
            "name": {"text": "角色名称", "width": 200},
            "manor": {"text": "庄园/等级", "width": 60},
            "server_type": {"text": "服类型", "width": 80},
            "mode": {"text": "模式", "width": 120},
            "status": {"text": "状态", "width": 100},
            "time": {"text": "剩余时间", "width": 120},
            "type": {"text": "类型", "width": 80},
            "gold": {"text": "金条/周分", "width": 150}
        }
        self.tree = ttk.Treeview(parent, columns=list(columns.keys()), show="headings",
                                 yscrollcommand=scroll_y.set, xscrollcommand=scroll_x.set,
                                 selectmode="extended", height=20, style="Custom.Treeview")
        self.tree.pack(fill=tk.BOTH, expand=True)
        scroll_y.config(command=self.tree.yview)
        scroll_x.config(command=self.tree.xview)
        for col, config in columns.items():
            self.tree.heading(col, text=config["text"])
            self.tree.column(col, width=config["width"], anchor=config.get("anchor", "w"))

        self.tree.tag_configure('mode_banned', background='#ffcccc')
        self.tree.tag_configure('mode_sprout', background='#ccffcc')
        self.tree.tag_configure('mode_regression', background='#ccccff')
        self.tree.tag_configure('trade_banned', foreground='red')
        self.tree.tag_configure('coop', foreground='blue')

        self.tree.bind("<Double-1>", self._on_item_double_click)

    def _configure_styles(self):
        style = ttk.Style()
        style.configure("Mode.normal.TButton", foreground="white", background="#4CAF50",
                        font=('Segoe UI', 9, 'bold'))
        style.configure("Mode.regression.TButton", foreground="black", background="#FFC107",
                        font=('Segoe UI', 9, 'bold'))
        style.configure("Mode.unfixed.TButton", foreground="white", background="#FF9800",
                        font=('Segoe UI', 9, 'bold'))
        style.configure("Mode.banned.TButton", foreground="white", background="#F44336",
                        font=('Segoe UI', 9, 'bold'))
        style.configure("Mode.sprout.TButton", foreground="white", background="#4caf50",
                        font=('Segoe UI', 9, 'bold'))
        style.configure("Danger.TButton", foreground="white", background="#F44336",
                        font=('Segoe UI', 9, 'bold'))
        style.configure("Success.TButton", foreground="white", background="#4CAF50",
                        font=('Segoe UI', 9, 'bold'))
        style.configure("Custom.Treeview", font=('Segoe UI', 10), rowheight=25)
        style.map("Custom.Treeview", background=[('selected', '#4a6987')],
                  foreground=[('selected', 'white')])

    def _refresh_list(self):
        # 隐藏建议窗口并清除高亮
        self._hide_suggestions()
        for item in self.tree.get_children():
            self._remove_highlight(item)
            for child in self.tree.get_children(item):
                self._remove_highlight(child)

        # 清空树和映射
        for item in self.tree.get_children():
            self.tree.delete(item)
        self.id_to_item.clear()

        roles = self.db.fetch_all("""
            SELECT id, name, mode, status, start_time, is_group, trade_banned,
                weekly_raid_completed, alliance_completed, iron_hand_completed, weekly_limit, manor_level, server
            FROM roles
            WHERE parent_group_id=0
            AND (
                is_group = 0 
                AND server != ?
                OR is_group = 1 
                AND NOT EXISTS (
                    SELECT 1 FROM roles AS child 
                    WHERE child.parent_group_id = roles.id 
                        AND child.is_group = 0 
                        AND child.server = ?
                )
            )
            ORDER BY is_group DESC, name
        """, (VIP_SERVER_NAME, VIP_SERVER_NAME))

        role_items = []
        for (role_id, name, mode, status, start_time, is_group, trade_banned,
            raid, alliance, iron_hand, limit, manor_level, server) in roles:
            display_name = self._get_display_name(name, role_id)

            if is_group:
                server_type = "组"
            else:
                is_coop = (server and self.db.is_server_coop(server))
                server_type = "共创服" if is_coop else "经典服"

            if is_group:
                total_gold = self._get_group_total_gold(role_id)
                avg_score = self._get_group_avg_weekly_score(role_id)
                gold_display = f"💰{total_gold}  📊{avg_score}"
                gold_value = total_gold
                manor_display = "-"
            else:
                row = self.db.fetch_one("SELECT gold, weekly_score, weekly_limit FROM roles WHERE id=?", (role_id,))
                gold = row[0] if row else 0
                weekly_raw = row[1] if row else 0
                limit_val = row[2] if row else 600
                is_coop = (server and self.db.is_server_coop(server))
                if is_coop:
                    weekly_display = "--"
                else:
                    weekly_display = weekly_raw
                gold_display = f"💰{gold}  📊{weekly_display}"
                gold_value = gold
                manor_display = str(manor_level) if manor_level is not None else "0"

            state = create_state(role_id, status, self.db)
            remaining, _ = state.get_remaining_time()
            role_type = "组" if is_group else "角色"

            role_items.append((role_id, display_name, mode, status, remaining, role_type,
                            gold_display, gold_value, is_group, trade_banned, manor_display, server_type, server))

        sort_key = self.sort_by.get()
        if sort_key == "按名称":
            role_items.sort(key=lambda x: x[1])
        elif sort_key == "金条升序":
            role_items.sort(key=lambda x: x[7])
        elif sort_key == "金条降序":
            role_items.sort(key=lambda x: x[7], reverse=True)
        elif sort_key == "按服类型（经典服在前）":
            type_order = {"经典服": 0, "共创服": 1, "组": 2}
            role_items.sort(key=lambda x: (type_order.get(x[11], 2), x[1]))
        elif sort_key == "按服类型（共创服在前）":
            type_order = {"共创服": 0, "经典服": 1, "组": 2}
            role_items.sort(key=lambda x: (type_order.get(x[11], 2), x[1]))
        else:
            role_items.sort(key=lambda x: x[1])

        for (role_id, display_name, mode, status, remaining, role_type,
            gold_display, _, is_group, trade_banned, manor_display, server_type, server) in role_items:
            display_name_with_icon = f"📁 {display_name}" if is_group else display_name
            item_id = self.tree.insert("", "end", text=str(role_id),
                                    values=(display_name_with_icon,
                                            manor_display,
                                            server_type,
                                            mode,
                                            status,
                                            remaining,
                                            role_type,
                                            gold_display))
            self.id_to_item[role_id] = item_id

            tags = []
            if mode == Mode.BANNED:
                tags.append('mode_banned')
            elif mode == Mode.SPROUT:
                tags.append('mode_sprout')
            elif mode in (Mode.REGRESSION, Mode.REGRESSION_6, Mode.PATTERN, Mode.UNFIXED):
                tags.append('mode_regression')
            if trade_banned:
                tags.append('trade_banned')

            if is_group:
                coop_count = self.db.fetch_one("""
                    SELECT COUNT(*) FROM roles 
                    WHERE parent_group_id=? AND is_group=0 
                    AND server IN (SELECT server FROM server_meta WHERE is_coop=1)
                """, (role_id,))[0]
                if coop_count > 0:
                    tags.append('coop_group')
            else:
                if server and self.db.is_server_coop(server):
                    tags.append('coop_group')

            if tags:
                self.tree.item(item_id, tags=tuple(tags))

    def _show_delete_dialog(self):
        roles = self.db.fetch_all("""
            SELECT id, name, status, is_group FROM roles
            WHERE parent_group_id=0
            ORDER BY is_group DESC, name
        """)
        if not roles:
            messagebox.showinfo("提示", "当前没有可删除的角色或组", parent=self)
            return
        delete_win = tk.Toplevel(self)
        delete_win.title("删除角色/组确认")
        delete_win.geometry("600x400")
        delete_win.transient(self)
        delete_win.grab_set()
        main_frame = ttk.Frame(delete_win, padding=10)
        main_frame.pack(fill=tk.BOTH, expand=True)
        ttk.Label(main_frame, text="请选择要删除的角色或组（可多选）：",
                  font=('Segoe UI', 10, 'bold')).pack(anchor="w", pady=(0, 10))
        scroll_frame = ttk.Frame(main_frame)
        scroll_frame.pack(fill=tk.BOTH, expand=True)
        scroll_y = ttk.Scrollbar(scroll_frame)
        scroll_y.pack(side=tk.RIGHT, fill=tk.Y)
        delete_listbox = tk.Listbox(scroll_frame, selectmode=tk.MULTIPLE,
                                    yscrollcommand=scroll_y.set, font=('Segoe UI', 11),
                                    height=15, bg="#f5f5f5", relief=tk.FLAT, borderwidth=1)
        delete_listbox.pack(fill=tk.BOTH, expand=True)
        scroll_y.config(command=delete_listbox.yview)
        delete_role_items = []
        for role_id, name, status, is_group in roles:
            display_name = self._get_display_name(name, role_id)
            prefix = "📁 " if is_group else ""
            display_text = f"{prefix}{display_name} - {status}"
            delete_listbox.insert(tk.END, display_text)
            delete_role_items.append((role_id, name, is_group))
        btn_frame = ttk.Frame(main_frame)
        btn_frame.pack(fill=tk.X, pady=(10, 0))
        ttk.Button(btn_frame, text="确认删除",
                   command=lambda: self._execute_deletion(delete_win, delete_listbox, delete_role_items),
                   style="Danger.TButton").pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="取消", command=delete_win.destroy).pack(side=tk.RIGHT, padx=5)
        disable_all_buttons_focus(delete_win)

    def _execute_deletion(self, window, listbox, items):
        selected_indices = listbox.curselection()
        if not selected_indices:
            messagebox.showwarning("提示", "请选择要删除的角色或组", parent=window)
            return
        selected_items = [items[i] for i in selected_indices]
        groups = [it for it in selected_items if it[2]]
        roles = [it for it in selected_items if not it[2]]
        if groups:
            group_names = [self._get_display_name(name, id) for id, name, _ in groups]
            if not messagebox.askyesno("确认删除组",
                                       f"确定要删除以下 {len(groups)} 个组及其所有成员吗？\n" +
                                       "\n".join([f"• {name}" for name in group_names]) +
                                       "\n\n此操作将同时删除组内所有角色！", parent=window):
                return
        if roles:
            role_names = [self._get_display_name(name, id) for id, name, _ in roles]
            if not messagebox.askyesno("确认删除角色",
                                       f"确定要删除以下 {len(roles)} 个角色吗？\n" +
                                       "\n".join([f"• {name}" for name in role_names]), parent=window):
                return
        success = 0
        for role_id, name, is_group in selected_items:
            try:
                if is_group:
                    self.db.execute("DELETE FROM roles WHERE parent_group_id=?", (role_id,))
                self.db.execute("DELETE FROM roles WHERE id=?", (role_id,))
                success += 1
                logging.info(f"删除{'组' if is_group else '角色'}: {name}")
            except Exception as e:
                logging.error(f"删除{'组' if is_group else '角色'}失败 {name}: {e}")
        window.destroy()
        self._refresh_list()
        self.parent.update_status_lists()
        messagebox.showinfo("删除完成", f"已成功删除 {success}/{len(selected_items)} 项", parent=self)

    def _show_add_group_dialog(self):
        dialog = tk.Toplevel(self)
        dialog.title("添加新组")
        dialog.geometry("400x250")
        dialog.resizable(False, False)
        dialog.transient(self)
        dialog.grab_set()
        form = ttk.Frame(dialog, padding=15)
        form.pack(fill=tk.BOTH, expand=True)
        ttk.Label(form, text="组名称:").grid(row=0, column=0, sticky="e", pady=5)
        name_entry = ttk.Entry(form)
        name_entry.grid(row=0, column=1, sticky="ew", pady=5, padx=5)
        name_entry.focus_set()
        ttk.Label(form, text="初始模式:").grid(row=1, column=0, sticky="e", pady=5)
        mode_combo = ttk.Combobox(form, values=Mode.ALL, state="readonly")
        mode_combo.current(0)
        mode_combo.grid(row=1, column=1, sticky="ew", pady=5, padx=5)
        button_frame = ttk.Frame(form)
        button_frame.grid(row=2, column=0, columnspan=2, pady=15)
        def confirm():
            name = name_entry.get().strip()
            mode = mode_combo.get()
            if not name:
                messagebox.showwarning("输入错误", "组名称不能为空！", parent=dialog)
                return
            existing = self.db.fetch_one("SELECT id FROM roles WHERE name=? AND is_group=1", (name,))
            if existing:
                if not messagebox.askyesno("组已存在", f"组 '{name}' 已存在，是否更新其信息？", parent=dialog):
                    return
                role_id = existing[0]
                if mode == Mode.BANNED:
                    status = Status.BANNED
                    start_time = None
                elif mode == Mode.SPROUT:
                    status = Status.SPROUT
                    start_time = datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')
                elif mode in (Mode.REGRESSION, Mode.REGRESSION_6, Mode.PATTERN, Mode.UNFIXED):
                    status = Status.OFFLINE
                    start_time = datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')
                else:
                    status = Status.NONE
                    start_time = None
                self.db.execute("UPDATE roles SET mode=?, status=?, start_time=? WHERE id=?",
                                (mode, status, start_time, role_id))
            else:
                if mode == Mode.BANNED:
                    status = Status.BANNED
                    start_time = None
                elif mode == Mode.SPROUT:
                    status = Status.SPROUT
                    start_time = datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')
                elif mode in (Mode.REGRESSION, Mode.REGRESSION_6, Mode.PATTERN, Mode.UNFIXED):
                    status = Status.OFFLINE
                    start_time = datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')
                else:
                    status = Status.NONE
                    start_time = None
                data = {
                    'name': name,
                    'mode': mode,
                    'status': status,
                    'start_time': start_time,
                    'is_group': 1,
                    'parent_group_id': 0,
                    'trade_banned': 0,
                    'sprout_used': 0,
                    'trade_banned_time': None,
                    'gold': 0,
                    'weekly_score': 0,
                    'server': "",
                    'original_name': name,
                    'weekly_limit': 600
                }
                self.db.insert_or_update_role(data)
            dialog.destroy()
            self._refresh_list()
            self.parent.update_status_lists()
            messagebox.showinfo("添加成功", f"组 '{name}' 已成功添加为 {mode} 模式", parent=self)
        ttk.Button(button_frame, text="确认添加", command=confirm, style="Accent.TButton").pack(side=tk.LEFT, padx=10)
        ttk.Button(button_frame, text="取消", command=dialog.destroy).pack(side=tk.LEFT)
        name_entry.bind("<Return>", lambda e: confirm())
        disable_all_buttons_focus(dialog)

    def _refresh_selected_status(self):
        selected = self.tree.selection()
        if not selected:
            messagebox.showwarning("提示", "请先选择要刷新的角色或组", parent=self)
            return
        if not messagebox.askyesno("确认刷新",
                                   f"确定要将选中的 {len(selected)} 个角色/组的状态重置为当前模式的初始状态吗？",
                                   parent=self):
            return
        try:
            count = 0
            for item in selected:
                role_id = int(self.tree.item(item, "text"))
                is_group = "📁" in self.tree.item(item, "values")[0]
                mode = self.db.fetch_one("SELECT mode FROM roles WHERE id=?", (role_id,))[0]
                if mode == Mode.BANNED:
                    new_status = Status.BANNED
                    new_time = None
                elif mode == Mode.SPROUT:
                    new_status = Status.SPROUT
                    new_time = datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')
                elif mode == Mode.UNFIXED:
                    new_status = Status.OFFLINE
                    new_time = datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')
                elif mode in REGRESSION_MODES:
                    new_status = Status.OFFLINE
                    new_time = datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')
                else:
                    new_status = Status.NONE
                    new_time = None
                self.db.execute("UPDATE roles SET status=?, start_time=? WHERE id=?", (new_status, new_time, role_id))
                if is_group:
                    self.db.execute("UPDATE roles SET status=?, start_time=? WHERE parent_group_id=?",
                                    (new_status, new_time, role_id))
                count += 1
            self._refresh_list()
            self.parent.update_status_lists()
            messagebox.showinfo("刷新成功", f"已成功刷新 {count}/{len(selected)} 个角色/组的状态", parent=self)
            logging.info(f"刷新角色/组状态: {count}项 -> 初始状态")
        except Exception as e:
            messagebox.showerror("刷新失败", f"状态刷新出错: {str(e)}", parent=self)
            logging.error(f"刷新角色/组状态失败: {e}")

    def _convert_to_normal(self):
        self._convert_mode(Mode.NORMAL, Status.NONE)

    def _convert_to_regression(self):
        selected = self.tree.selection()
        if not selected:
            messagebox.showwarning("提示", "请先选择角色或组", parent=self)
            return
        if not messagebox.askyesno("确认转换",
                                   f"确定要将选中的 {len(selected)} 个角色/组转为卡回归模式吗？\n"
                                   "注意：\n- 离线/登录状态将保持原状态时间\n- 待命状态将转为登录状态并重置时间",
                                   parent=self):
            return
        self._convert_mode(Mode.REGRESSION, Status.OFFLINE)

    def _convert_to_unfixed(self):
        selected = self.tree.selection()
        if not selected:
            messagebox.showwarning("提示", "请先选择角色或组", parent=self)
            return
        if not messagebox.askyesno("确认转换",
                                   f"确定要将选中的 {len(selected)} 个角色/组转为不固定卡回归模式吗？\n"
                                   "状态顺序将为：离线 → 待命 → 登录 → 离线\n"
                                   "注意：\n- 离线/登录状态将保持原状态时间\n- 待命状态将转为离线状态并重置时间",
                                   parent=self):
            return
        self._convert_mode(Mode.UNFIXED, Status.OFFLINE)

    def _convert_to_banned(self):
        selected = self.tree.selection()
        if not selected:
            messagebox.showwarning("提示", "请先选择角色或组", parent=self)
            return
        if not messagebox.askyesno("确认封号",
                                   f"确定要将选中的 {len(selected)} 个角色/组设为封号状态吗？\n封号后将无法自动恢复！",
                                   parent=self):
            return
        self._convert_mode(Mode.BANNED, Status.BANNED)

    def _convert_to_sprout(self):
        selected = self.tree.selection()
        if not selected:
            messagebox.showwarning("提示", "请先选择角色或组", parent=self)
            return
        for item in selected:
            role_id = int(self.tree.item(item, "text"))
            sprout_used = self.db.fetch_one("SELECT sprout_used FROM roles WHERE id=?", (role_id,))[0]
            if sprout_used:
                messagebox.showerror("禁止转换", "选中的角色中有已使用过萌芽计划且已过期的，无法再次转为萌芽计划模式", parent=self)
                return
        if not messagebox.askyesno("确认转换",
                                   f"确定要将选中的 {len(selected)} 个角色/组转为萌芽计划模式吗？\n"
                                   "该模式持续15天，过期后角色将永久无法再进入萌芽计划模式。",
                                   parent=self):
            return
        self._convert_mode(Mode.SPROUT, Status.SPROUT)

    def _convert_mode(self, target_mode: str, target_status: str):
        selected = self.tree.selection()
        if not selected:
            return
        count = 0
        for item in selected:
            role_id = int(self.tree.item(item, "text"))
            is_group = "📁" in self.tree.item(item, "values")[0]
            cur_mode, cur_status, cur_time = self.db.fetch_one(
                "SELECT mode, status, start_time FROM roles WHERE id=?", (role_id,)
            )
            if target_mode == Mode.SPROUT:
                new_status = Status.SPROUT
                new_time = datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')
            elif target_mode in (Mode.REGRESSION, Mode.REGRESSION_6, Mode.PATTERN, Mode.UNFIXED) and cur_status in (Status.OFFLINE, Status.LOGIN):
                new_status = cur_status
                new_time = cur_time
            elif target_mode in REGRESSION_MODES and cur_status == Status.STANDBY:
                new_status = Status.LOGIN
                new_time = datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')
            elif target_mode == Mode.UNFIXED and cur_status == Status.STANDBY:
                new_status = Status.OFFLINE
                new_time = datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')
            else:
                new_status = target_status
                new_time = datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S') if target_status != Status.NONE else None
            self.db.execute("UPDATE roles SET mode=?, status=?, start_time=? WHERE id=?",
                            (target_mode, new_status, new_time, role_id))
            if is_group:
                self.db.execute("UPDATE roles SET mode=?, status=?, start_time=? WHERE parent_group_id=?",
                                (target_mode, new_status, new_time, role_id))
            count += 1
        self._refresh_list()
        self.parent.update_status_lists()
        messagebox.showinfo("转换成功", f"已成功将 {count}/{len(selected)} 个角色/组转为 {target_mode}", parent=self)
        logging.info(f"批量转换模式: {count}项 -> {target_mode}")

    def _on_item_double_click(self, event):
        item = self.tree.identify_row(event.y)
        if item:
            role_id = int(self.tree.item(item, "text"))
            is_group = "📁" in self.tree.item(item, "values")[0]
            if is_group:
                self._show_group_details_by_id(role_id)
            else:
                self._show_role_details_by_id(role_id)

    def _show_group_details_by_id(self, group_id: int, highlight_member_id: int = None):
        row = self.db.fetch_one("SELECT original_name, name FROM roles WHERE id=?", (group_id,))
        if not row:
            return
        group_name = row[0] if row[0] else row[1]
        self._show_group_details(group_id, group_name, self, highlight_member_id)

    def _show_role_details_by_id(self, role_id: int):
        self.parent._show_role_details_by_id(role_id)





# ------------------------ 今日上线角色管理 ------------------------
class TodayLoginManager:
    def __init__(self, db: DatabaseManager):
        self.db = db
        self.scan_interval = 30000
        self.schedule_next_cleanup()

    def scan_windows(self):
        if not WIN32_AVAILABLE:
            return
        windows = gw.getAllWindows()
        for win in windows:
            if "明日之后" in win.title and win.visible and win.width > 100 and win.height > 100:
                title = win.title
                if ".crdownload" in title.lower():
                    continue
                if "明日之后" in title:
                    role_name, server, _scene = parse_game_window_title(title)
                    if role_name and server:
                        self.db.update_today_login(role_name, server)

    def schedule_next_cleanup(self):
        now = datetime.datetime.now()
        next_cleanup = now.replace(hour=3, minute=0, second=0, microsecond=0)
        if now >= next_cleanup:
            next_cleanup += datetime.timedelta(days=1)
        delay = (next_cleanup - now).total_seconds()
        self.cleanup_timer = threading.Timer(delay, self.cleanup_and_reschedule)
        self.cleanup_timer.daemon = True
        self.cleanup_timer.start()

    def cleanup_and_reschedule(self):
        self.db.clear_today_login()
        logging.info("已清空今日上线角色列表")
        self.schedule_next_cleanup()

    def start_scanning(self, update_callback):
        def scan_loop():
            while True:
                self.scan_windows()
                if update_callback:
                    update_callback()
                time.sleep(self.scan_interval / 1000)
        threading.Thread(target=scan_loop, daemon=True).start()


# ------------------------ 坐标测量工具 - 全屏框选窗口 ------------------------
class FullscreenSelector(tk.Toplevel):
    def __init__(self, parent, img, region_type, callback):
        super().__init__(parent)
        self.title(f"{'金条' if region_type=='gold' else '周积分'}区域 - 全屏框选")
        self.parent = parent
        self.img = img
        self.region_type = region_type
        self.callback = callback
        self.start = None
        self.end = None
        screen_width = self.winfo_screenwidth()
        screen_height = self.winfo_screenheight()
        width = int(screen_width * 0.9)
        height = int(screen_height * 0.9)
        x = (screen_width - width) // 2
        y = (screen_height - height) // 2
        self.geometry(f"{width}x{height}+{x}+{y}")
        self.minsize(600, 400)
        self.transient(parent)
        self.grab_set()
        self._create_widgets()
        self._display_image()
        disable_all_buttons_focus(self)

    def _create_widgets(self):
        main_frame = ttk.Frame(self, padding=5)
        main_frame.pack(fill=tk.BOTH, expand=True)
        canvas_frame = ttk.Frame(main_frame)
        canvas_frame.pack(fill=tk.BOTH, expand=True)
        self.canvas = tk.Canvas(canvas_frame, bg="lightgray", highlightthickness=0)
        v_scroll = ttk.Scrollbar(canvas_frame, orient=tk.VERTICAL, command=self.canvas.yview)
        h_scroll = ttk.Scrollbar(canvas_frame, orient=tk.HORIZONTAL, command=self.canvas.xview)
        self.canvas.configure(yscrollcommand=v_scroll.set, xscrollcommand=h_scroll.set)
        self.canvas.grid(row=0, column=0, sticky="nsew")
        v_scroll.grid(row=0, column=1, sticky="ns")
        h_scroll.grid(row=1, column=0, sticky="ew")
        canvas_frame.grid_rowconfigure(0, weight=1)
        canvas_frame.grid_columnconfigure(0, weight=1)
        self.canvas.bind("<Button-1>", self.on_click)
        self.canvas.bind("<B1-Motion>", self.on_drag)
        self.canvas.bind("<ButtonRelease-1>", self.on_release)
        btn_frame = ttk.Frame(main_frame)
        btn_frame.pack(fill=tk.X, pady=(10, 0))
        ttk.Button(btn_frame, text="确认", command=self.confirm, style="Accent.TButton").pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="取消", command=self.destroy).pack(side=tk.RIGHT, padx=5)
        self.status = ttk.Label(main_frame, text="按住鼠标左键拖拽选择区域", relief=tk.SUNKEN, anchor=tk.W)
        self.status.pack(fill=tk.X, pady=(5, 0))

    def _display_image(self):
        canvas_width = self.canvas.winfo_width()
        canvas_height = self.canvas.winfo_height()
        if canvas_width <= 1 or canvas_height <= 1:
            self.after(100, self._display_image)
            return
        img_width, img_height = self.img.size
        aspect = img_width / img_height
        if canvas_width / aspect <= canvas_height:
            disp_w, disp_h = canvas_width, int(canvas_width / aspect)
        else:
            disp_w, disp_h = int(canvas_height * aspect), canvas_height
        resized = self.img.resize((disp_w, disp_h), Image.Resampling.LANCZOS)
        self.photo = ImageTk.PhotoImage(resized)
        self.canvas.delete("all")
        self.canvas.create_image(0, 0, anchor=tk.NW, image=self.photo)
        self.canvas.configure(scrollregion=self.canvas.bbox("all"))
        self.scale_x = disp_w / img_width
        self.scale_y = disp_h / img_height

    def _get_actual_coords(self, canvas_x, canvas_y):
        actual_x = int(self.canvas.canvasx(canvas_x) / self.scale_x)
        actual_y = int(self.canvas.canvasy(canvas_y) / self.scale_y)
        return actual_x, actual_y

    def on_click(self, event):
        ax, ay = self._get_actual_coords(event.x, event.y)
        self.start = (ax, ay)
        self.end = None
        self.status.config(text="正在选择区域...")

    def on_drag(self, event):
        if self.start is None:
            return
        ax, ay = self._get_actual_coords(event.x, event.y)
        self.end = (ax, ay)
        self._draw_selection()

    def on_release(self, event):
        if self.start is None:
            return
        self.on_drag(event)
        self.status.config(text="区域选择完成，点击确认保存")

    def _draw_selection(self):
        self.canvas.delete("selection")
        if self.start and self.end:
            x1 = min(self.start[0], self.end[0]) * self.scale_x
            y1 = min(self.start[1], self.end[1]) * self.scale_y
            x2 = max(self.start[0], self.end[0]) * self.scale_x
            y2 = max(self.start[1], self.end[1]) * self.scale_y
            self.canvas.create_rectangle(x1, y1, x2, y2, outline="red", width=2, tags="selection")

    def confirm(self):
        if not self.start or not self.end:
            messagebox.showwarning("提示", "请先拖拽选择一个区域！", parent=self)
            return
        x1, y1 = self.start
        x2, y2 = self.end
        if x1 > x2:
            x1, x2 = x2, x1
        if y1 > y2:
            y1, y2 = y2, y1
        start_final = (x1, y1)
        end_final = (x2, y2)
        self.callback(self.region_type, start_final, end_final)
        self.destroy()

# ------------------------ 坐标测量工具 - 判定子图裁切窗口 ------------------------
class JudgeSelector(tk.Toplevel):
    def __init__(self, parent, img, region_type, callback):
        super().__init__(parent)
        self.title(f"{'金条' if region_type=='gold' else '周积分'}区域 - 裁切判定截图")
        self.parent = parent
        self.img = img
        self.region_type = region_type
        self.callback = callback
        self.start = None
        self.end = None
        screen_width = self.winfo_screenwidth()
        screen_height = self.winfo_screenheight()
        width = int(screen_width * 0.9)
        height = int(screen_height * 0.9)
        x = (screen_width - width) // 2
        y = (screen_height - height) // 2
        self.geometry(f"{width}x{height}+{x}+{y}")
        self.minsize(600, 400)
        self.transient(parent)
        self.grab_set()
        self._create_widgets()
        self._display_image()
        disable_all_buttons_focus(self)

    def _create_widgets(self):
        main_frame = ttk.Frame(self, padding=5)
        main_frame.pack(fill=tk.BOTH, expand=True)
        canvas_frame = ttk.Frame(main_frame)
        canvas_frame.pack(fill=tk.BOTH, expand=True)
        self.canvas = tk.Canvas(canvas_frame, bg="lightgray", highlightthickness=0)
        v_scroll = ttk.Scrollbar(canvas_frame, orient=tk.VERTICAL, command=self.canvas.yview)
        h_scroll = ttk.Scrollbar(canvas_frame, orient=tk.HORIZONTAL, command=self.canvas.xview)
        self.canvas.configure(yscrollcommand=v_scroll.set, xscrollcommand=h_scroll.set)
        self.canvas.grid(row=0, column=0, sticky="nsew")
        v_scroll.grid(row=0, column=1, sticky="ns")
        h_scroll.grid(row=1, column=0, sticky="ew")
        canvas_frame.grid_rowconfigure(0, weight=1)
        canvas_frame.grid_columnconfigure(0, weight=1)
        self.canvas.bind("<Button-1>", self.on_click)
        self.canvas.bind("<B1-Motion>", self.on_drag)
        self.canvas.bind("<ButtonRelease-1>", self.on_release)
        btn_frame = ttk.Frame(main_frame)
        btn_frame.pack(fill=tk.X, pady=(10, 0))
        ttk.Button(btn_frame, text="确认", command=self.confirm, style="Accent.TButton").pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="取消", command=self.destroy).pack(side=tk.RIGHT, padx=5)
        self.status = ttk.Label(main_frame, text="按住鼠标左键拖拽选择判定区域", relief=tk.SUNKEN, anchor=tk.W)
        self.status.pack(fill=tk.X, pady=(5, 0))

    def _display_image(self):
        canvas_width = self.canvas.winfo_width()
        canvas_height = self.canvas.winfo_height()
        if canvas_width <= 1 or canvas_height <= 1:
            self.after(100, self._display_image)
            return
        img_width, img_height = self.img.size
        aspect = img_width / img_height
        if canvas_width / aspect <= canvas_height:
            disp_w, disp_h = canvas_width, int(canvas_width / aspect)
        else:
            disp_w, disp_h = int(canvas_height * aspect), canvas_height
        resized = self.img.resize((disp_w, disp_h), Image.Resampling.LANCZOS)
        self.photo = ImageTk.PhotoImage(resized)
        self.canvas.delete("all")
        self.canvas.create_image(0, 0, anchor=tk.NW, image=self.photo)
        self.canvas.configure(scrollregion=self.canvas.bbox("all"))
        self.scale_x = disp_w / img_width
        self.scale_y = disp_h / img_height

    def _get_actual_coords(self, canvas_x, canvas_y):
        actual_x = int(self.canvas.canvasx(canvas_x) / self.scale_x)
        actual_y = int(self.canvas.canvasy(canvas_y) / self.scale_y)
        return actual_x, actual_y

    def on_click(self, event):
        ax, ay = self._get_actual_coords(event.x, event.y)
        self.start = (ax, ay)
        self.end = None
        self.status.config(text="正在选择区域...")

    def on_drag(self, event):
        if self.start is None:
            return
        ax, ay = self._get_actual_coords(event.x, event.y)
        self.end = (ax, ay)
        self._draw_selection()

    def on_release(self, event):
        if self.start is None:
            return
        self.on_drag(event)
        self.status.config(text="区域选择完成，点击确认保存")

    def _draw_selection(self):
        self.canvas.delete("selection")
        if self.start and self.end:
            x1 = min(self.start[0], self.end[0]) * self.scale_x
            y1 = min(self.start[1], self.end[1]) * self.scale_y
            x2 = max(self.start[0], self.end[0]) * self.scale_x
            y2 = max(self.start[1], self.end[1]) * self.scale_y
            self.canvas.create_rectangle(x1, y1, x2, y2, outline="red", width=2, tags="selection")

    def confirm(self):
        if not self.start or not self.end:
            messagebox.showwarning("提示", "请先拖拽选择一个区域！", parent=self)
            return
        x1, y1 = self.start
        x2, y2 = self.end
        if x1 > x2:
            x1, x2 = x2, x1
        if y1 > y2:
            y1, y2 = y2, y1
        sub_img = self.img.crop((x1, y1, x2, y2))
        self.callback(self.region_type, sub_img)
        self.destroy()

# ------------------------ 坐标测量工具主窗口 ------------------------
class EnhancedCoordinateSelector:
    def __init__(self, parent):
        self.root = tk.Toplevel(parent)
        self.root.title("🎯 坐标测量工具 v3.0")
        self.parent = parent
        self.running = True
        screen_width = self.root.winfo_screenwidth()
        screen_height = self.root.winfo_screenheight()
        window_width = int(screen_width * 0.8)
        window_height = int(screen_height * 0.8)
        x = (screen_width - window_width) // 2
        y = (screen_height - window_height) // 2
        self.root.geometry(f"{window_width}x{window_height}+{x}+{y}")
        self.root.minsize(1000, 700)
        self.root.resizable(True, True)
        self.game_window = None
        self.is_monitoring = False
        self.config_path = os.path.join(APP_DATA_DIR, 'config.json')
        self.config = self.load_config()
        self.gold_screenshot = None
        self.gold_photo = None
        self.score_screenshot = None
        self.score_photo = None
        self.gold_start = None
        self.gold_end = None
        self.score_start = None
        self.score_end = None
        self.gold_judge_img = None
        self.gold_judge_photo = None
        self.score_judge_img = None
        self.score_judge_photo = None
        self.current_resolution = None
        self.current_profile_name = None
        self.profile_combobox = None
        self._create_widgets()
        self.start_coordinate_monitoring()
        self.root.protocol("WM_DELETE_WINDOW", self.on_closing)
        disable_all_buttons_focus(self.root)

    def load_config(self):
        if not os.path.exists(self.config_path):
            default_config = {"resolutions": {}, "current_profiles": {}}
            with open(self.config_path, 'w', encoding='utf-8') as f:
                json.dump(default_config, f, indent=2, ensure_ascii=False)
            return default_config
        with open(self.config_path, 'r', encoding='utf-8') as f:
            return json.load(f)

    def _create_widgets(self):
        main_paned = ttk.PanedWindow(self.root, orient=tk.HORIZONTAL)
        main_paned.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)
        left_frame = ttk.Frame(main_paned, width=400)
        main_paned.add(left_frame, weight=1)
        left_canvas = tk.Canvas(left_frame, borderwidth=0, highlightthickness=0)
        left_scrollbar = ttk.Scrollbar(left_frame, orient=tk.VERTICAL, command=left_canvas.yview)
        left_canvas.configure(yscrollcommand=left_scrollbar.set)
        left_scrollable = ttk.Frame(left_canvas)
        left_canvas.create_window((0, 0), window=left_scrollable, anchor="nw")
        left_canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        left_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        left_scrollable.bind("<Configure>", lambda e: left_canvas.configure(scrollregion=left_canvas.bbox("all")))
        self._build_control_panel(left_scrollable)
        right_frame = ttk.Frame(main_paned)
        main_paned.add(right_frame, weight=3)
        gold_frame = ttk.LabelFrame(right_frame, text="💰 金条截取区域", padding=5)
        gold_frame.pack(fill=tk.BOTH, expand=True, pady=(0, 5))
        gold_toolbar = ttk.Frame(gold_frame)
        gold_toolbar.pack(fill=tk.X, pady=(0, 5))
        ttk.Button(gold_toolbar, text="🔄 刷新", command=self.refresh_gold_screenshot).pack(side=tk.LEFT, padx=2)
        ttk.Button(gold_toolbar, text="🔍 全屏", command=lambda: self.open_fullscreen_selector('gold')).pack(side=tk.LEFT, padx=2)
        judge_frame = ttk.Frame(gold_frame)
        judge_frame.pack(fill=tk.X, pady=(5, 0))
        gold_canvas_frame = ttk.Frame(gold_frame)
        gold_canvas_frame.pack(fill=tk.BOTH, expand=True)
        self.gold_canvas = tk.Canvas(gold_canvas_frame, bg="lightgray", highlightthickness=0)
        gold_v_scroll = ttk.Scrollbar(gold_canvas_frame, orient=tk.VERTICAL, command=self.gold_canvas.yview)
        gold_h_scroll = ttk.Scrollbar(gold_canvas_frame, orient=tk.HORIZONTAL, command=self.gold_canvas.xview)
        self.gold_canvas.configure(yscrollcommand=gold_v_scroll.set, xscrollcommand=gold_h_scroll.set)
        self.gold_canvas.grid(row=0, column=0, sticky="nsew")
        gold_v_scroll.grid(row=0, column=1, sticky="ns")
        gold_h_scroll.grid(row=1, column=0, sticky="ew")
        gold_canvas_frame.grid_rowconfigure(0, weight=1)
        gold_canvas_frame.grid_columnconfigure(0, weight=1)
        score_frame = ttk.LabelFrame(right_frame, text="📊 周积分截取区域", padding=5)
        score_frame.pack(fill=tk.BOTH, expand=True, pady=(5, 0))
        score_toolbar = ttk.Frame(score_frame)
        score_toolbar.pack(fill=tk.X, pady=(0, 5))
        ttk.Button(score_toolbar, text="🔄 刷新", command=self.refresh_score_screenshot).pack(side=tk.LEFT, padx=2)
        ttk.Button(score_toolbar, text="🔍 全屏", command=lambda: self.open_fullscreen_selector('score')).pack(side=tk.LEFT, padx=2)
        judge_frame2 = ttk.Frame(score_frame)
        judge_frame2.pack(fill=tk.X, pady=(5, 0))
        score_canvas_frame = ttk.Frame(score_frame)
        score_canvas_frame.pack(fill=tk.BOTH, expand=True)
        self.score_canvas = tk.Canvas(score_canvas_frame, bg="lightgray", highlightthickness=0)
        score_v_scroll = ttk.Scrollbar(score_canvas_frame, orient=tk.VERTICAL, command=self.score_canvas.yview)
        score_h_scroll = ttk.Scrollbar(score_canvas_frame, orient=tk.HORIZONTAL, command=self.score_canvas.xview)
        self.score_canvas.configure(yscrollcommand=score_v_scroll.set, xscrollcommand=score_h_scroll.set)
        self.score_canvas.grid(row=0, column=0, sticky="nsew")
        score_v_scroll.grid(row=0, column=1, sticky="ns")
        score_h_scroll.grid(row=1, column=0, sticky="ew")
        score_canvas_frame.grid_rowconfigure(0, weight=1)
        score_canvas_frame.grid_columnconfigure(0, weight=1)
        self.gold_canvas.bind("<Button-1>", self.on_gold_canvas_click)
        self.gold_canvas.bind("<B1-Motion>", self.on_gold_canvas_drag)
        self.gold_canvas.bind("<ButtonRelease-1>", self.on_gold_canvas_release)
        self.score_canvas.bind("<Button-1>", self.on_score_canvas_click)
        self.score_canvas.bind("<B1-Motion>", self.on_score_canvas_drag)
        self.score_canvas.bind("<ButtonRelease-1>", self.on_score_canvas_release)
        self.statusbar = ttk.Label(self.root, text="就绪", relief=tk.SUNKEN, anchor=tk.W)
        self.statusbar.pack(side=tk.BOTTOM, fill=tk.X)
        self.refresh_windows()

    def _build_control_panel(self, parent):
        win_frame = ttk.LabelFrame(parent, text="游戏窗口", padding=10)
        win_frame.pack(fill=tk.X, pady=(0, 10))
        ttk.Label(win_frame, text="选择窗口:").grid(row=0, column=0, sticky=tk.W, padx=5, pady=2)
        self.window_var = tk.StringVar()
        self.window_combo = ttk.Combobox(win_frame, textvariable=self.window_var, state="readonly", width=40)
        self.window_combo.grid(row=0, column=1, sticky=tk.W+tk.E, padx=5, pady=2)
        self.window_combo.bind('<<ComboboxSelected>>', self.on_window_selected)
        ttk.Button(win_frame, text="刷新", command=self.refresh_windows).grid(row=0, column=2, padx=5, pady=2)
        self.window_info = ttk.Label(win_frame, text="未选择", foreground="gray")
        self.window_info.grid(row=1, column=0, columnspan=3, sticky=tk.W, padx=5, pady=2)
        win_frame.columnconfigure(1, weight=1)
        profile_frame = ttk.LabelFrame(parent, text="扫描方案（旧版按分辨率记录，可忽略）", padding=10)
        profile_frame.pack(fill=tk.X, pady=(0, 10))
        self.resolution_label = ttk.Label(profile_frame, text="当前分辨率: 未选择", font=('Segoe UI', 9, 'bold'))
        self.resolution_label.grid(row=0, column=0, columnspan=3, sticky=tk.W, padx=5, pady=2)
        ttk.Label(profile_frame, text="选择方案:").grid(row=1, column=0, sticky=tk.W, padx=5, pady=2)
        self.profile_var = tk.StringVar()
        self.profile_combobox = ttk.Combobox(profile_frame, textvariable=self.profile_var, state="readonly", width=30)
        self.profile_combobox.grid(row=1, column=1, sticky=tk.W+tk.E, padx=5, pady=2)
        self.profile_combobox.bind('<<ComboboxSelected>>', self.on_profile_selected)
        btn_frame = ttk.Frame(profile_frame)
        btn_frame.grid(row=2, column=0, columnspan=3, pady=5)
        ttk.Button(btn_frame, text="➕ 新建方案", command=self.new_profile, style="Accent.TButton").pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="🗑️ 删除当前方案", command=self.delete_current_profile, style="Danger.TButton").pack(side=tk.LEFT, padx=5)
        profile_frame.columnconfigure(1, weight=1)
        coord_frame = ttk.LabelFrame(parent, text="实时坐标", padding=10)
        coord_frame.pack(fill=tk.X, pady=(0, 10))
        self.screen_coord = ttk.Label(coord_frame, text="屏幕坐标: (0, 0)", font=("Consolas", 12))
        self.screen_coord.pack(anchor=tk.W)
        self.relative_coord = ttk.Label(coord_frame, text="相对坐标: (0, 0)", font=("Consolas", 12))
        self.relative_coord.pack(anchor=tk.W, pady=(5, 0))
        gold_info_frame = ttk.LabelFrame(parent, text="金条区域", padding=10)
        gold_info_frame.pack(fill=tk.X, pady=(0, 10))
        self.gold_start_label = ttk.Label(gold_info_frame, text="左上角: 未选择", font=("Consolas", 11))
        self.gold_start_label.pack(anchor=tk.W)
        self.gold_end_label = ttk.Label(gold_info_frame, text="右下角: 未选择", font=("Consolas", 11))
        self.gold_end_label.pack(anchor=tk.W, pady=(5, 0))
        self.gold_size_label = ttk.Label(gold_info_frame, text="大小: 0 x 0", font=("Consolas", 11))
        self.gold_size_label.pack(anchor=tk.W, pady=(5, 0))
        score_info_frame = ttk.LabelFrame(parent, text="周积分区域", padding=10)
        score_info_frame.pack(fill=tk.X, pady=(0, 10))
        self.score_start_label = ttk.Label(score_info_frame, text="左上角: 未选择", font=("Consolas", 11))
        self.score_start_label.pack(anchor=tk.W)
        self.score_end_label = ttk.Label(score_info_frame, text="右下角: 未选择", font=("Consolas", 11))
        self.score_end_label.pack(anchor=tk.W, pady=(5, 0))
        self.score_size_label = ttk.Label(score_info_frame, text="大小: 0 x 0", font=("Consolas", 11))
        self.score_size_label.pack(anchor=tk.W, pady=(5, 0))
        btn_frame = ttk.Frame(parent)
        btn_frame.pack(fill=tk.X, pady=(10, 0))
        self.save_btn = ttk.Button(btn_frame, text="💾 保存当前区域（按窗口比例）", command=self.save_config)
        self.save_btn.pack(fill=tk.X, pady=5)
        self.clear_btn = ttk.Button(btn_frame, text="🗑️ 清除所有选区", command=self.clear_all_selections)
        self.clear_btn.pack(fill=tk.X, pady=5)

    def refresh_windows(self):
        windows = gw.getAllWindows()
        game_windows = [w for w in windows 
                        if "明日之后" in w.title 
                        and w.visible 
                        and w.width > 100 
                        and w.height > 100]
        game_windows.sort(key=lambda w: w.width * w.height, reverse=True)
        self.game_windows = game_windows
        if game_windows:
            self.window_combo['values'] = [f"{w.title} ({w.width}x{w.height})" for w in game_windows]
            self.window_combo.current(0)
            self.on_window_selected()
            self.statusbar.config(text=f"找到 {len(game_windows)} 个游戏窗口")
        else:
            self.window_combo['values'] = []
            self.window_info.config(text="⚠️ 未找到明日之后游戏窗口", foreground="red")
            self.resolution_label.config(text="当前分辨率: 未选择")
            self.statusbar.config(text="未找到游戏窗口，请确保游戏已启动且窗口未最小化")
            self.game_window = None
            self.current_resolution = None

    def on_window_selected(self, event=None):
        if not self.game_windows:
            self.statusbar.config(text="没有可用的游戏窗口，请刷新或启动游戏")
            return
        selected = self.window_combo.current()
        if selected < 0 or selected >= len(self.game_windows):
            self.statusbar.config(text="选择的窗口无效，请重新选择")
            return
        self.game_window = self.game_windows[selected]
        res_key = f"{self.game_window.width}x{self.game_window.height}"
        self.current_resolution = res_key
        self.window_info.config(text=f"✅ {self.game_window.title}\n   {self.game_window.width}x{self.game_window.height}", 
                                foreground="black")
        self.resolution_label.config(text=f"当前分辨率: {res_key}")
        self.refresh_profile_list()
        self.refresh_gold_screenshot()
        self.refresh_score_screenshot()
        self.statusbar.config(text=f"已选择窗口: {self.game_window.title[:50]}")

    def refresh_profile_list(self):
        if not self.current_resolution:
            return
        res_data = self.config.get('resolutions', {}).get(self.current_resolution, {})
        profiles = res_data.get('scan_profiles', [])
        profile_names = [p.get('name', '') for p in profiles if p.get('name')]
        self.profile_combobox['values'] = profile_names
        current_name = self.config.get('current_profiles', {}).get(self.current_resolution)
        if current_name in profile_names:
            self.profile_var.set(current_name)
            self.current_profile_name = current_name
            self.load_profile_regions(current_name)
        else:
            if profile_names:
                self.profile_var.set(profile_names[0])
                self.current_profile_name = profile_names[0]
                self.load_profile_regions(profile_names[0])
                if 'current_profiles' not in self.config:
                    self.config['current_profiles'] = {}
                self.config['current_profiles'][self.current_resolution] = profile_names[0]
                self.save_config_to_file()
            else:
                self.profile_var.set('')
                self.current_profile_name = None
                self.clear_selection_display()

    def on_profile_selected(self, event):
        selected = self.profile_var.get()
        if not selected:
            return
        self.current_profile_name = selected
        self.load_profile_regions(selected)
        if 'current_profiles' not in self.config:
            self.config['current_profiles'] = {}
        self.config['current_profiles'][self.current_resolution] = selected
        self.save_config_to_file()
        self.statusbar.config(text=f"已切换到方案: {selected}")

    def load_profile_regions(self, profile_name):
        if not self.current_resolution:
            return
        # 坐标基准已改为客户区，旧方案的像素区域不再直接套用（会整体偏移）。
        # 这里只显示已保存的归一化区域；没有则留空，提示用户重新框选一次。
        self.gold_start = self.gold_end = None
        self.score_start = self.score_end = None
        self._apply_relative_region('gold')
        self._apply_relative_region('score')
        self._update_gold_labels()
        self._update_score_labels()
        self._draw_gold_selection()
        self._draw_score_selection()

    def clear_selection_display(self):
        self.gold_start = self.gold_end = None
        self.score_start = self.score_end = None
        self._update_gold_labels()
        self._update_score_labels()
        self._draw_gold_selection()
        self._draw_score_selection()

    def new_profile(self):
        if not self.current_resolution:
            messagebox.showwarning("警告", "请先选择一个游戏窗口！", parent=self.root)
            return
        res_data = self.config.get('resolutions', {}).get(self.current_resolution, {})
        profiles = res_data.get('scan_profiles', [])
        if len(profiles) >= 8:
            messagebox.showwarning("限制", "当前分辨率下最多只能保存8个方案！", parent=self.root)
            return
        existing_names = [p.get('name', '') for p in profiles if p.get('name')]
        new_index = 1
        while f"方案{new_index}" in existing_names:
            new_index += 1
        default_name = f"方案{new_index}"
        name = simpledialog.askstring("新建方案", "请输入方案名称:", initialvalue=default_name, parent=self.root)
        if not name:
            return
        if name in existing_names:
            messagebox.showerror("错误", f"方案名称 '{name}' 已存在，请使用其他名称", parent=self.root)
            return
        new_profile = {"name": name, "context_check": None, "gold_region": None, "score_region": None}
        profiles.append(new_profile)
        if 'resolutions' not in self.config:
            self.config['resolutions'] = {}
        if self.current_resolution not in self.config['resolutions']:
            self.config['resolutions'][self.current_resolution] = {}
        self.config['resolutions'][self.current_resolution]['scan_profiles'] = profiles
        self.profile_var.set(name)
        self.current_profile_name = name
        self.config['current_profiles'][self.current_resolution] = name
        self.save_config_to_file()
        self.refresh_profile_list()
        self.statusbar.config(text=f"已创建方案: {name}")

    def delete_current_profile(self):
        if not self.current_profile_name:
            messagebox.showwarning("提示", "没有选中任何方案", parent=self.root)
            return
        target = self.current_profile_name
        confirm = messagebox.askyesno(
            "确认删除",
            f"确定要删除方案 '{target}' 吗？\n"
            "同名方案会从所有分辨率中一并删除。",
            parent=self.root)
        if not confirm:
            return
        # 删除前从磁盘重载，避免用打开工具时的旧配置覆盖磁盘上的最新数据。
        self.config = self.load_config()
        resolutions = self.config.get('resolutions') or {}
        current_profiles = self.config.setdefault('current_profiles', {})
        removed = 0
        # 方案名称不带分辨率信息，同名方案可能存在于多个分辨率下；
        # 只删当前分辨率会导致“删了还在”，因此按名称彻底删除。
        for res_key, res_data in resolutions.items():
            profiles = res_data.get('scan_profiles') or []
            new_profiles = [p for p in profiles if p.get('name') != target]
            if len(new_profiles) != len(profiles):
                res_data['scan_profiles'] = new_profiles
                removed += len(profiles) - len(new_profiles)
            if current_profiles.get(res_key) == target:
                current_profiles.pop(res_key, None)
        if removed:
            self.save_config_to_file()
            self.statusbar.config(text=f"已删除方案: {target}（共 {removed} 处）")
        else:
            self.statusbar.config(text=f"方案 '{target}' 不存在，已刷新列表")
        self.current_profile_name = None
        self.refresh_profile_list()
        self.clear_selection_display()

    def save_config_to_file(self):
        try:
            with open(self.config_path, 'w', encoding='utf-8') as f:
                json.dump(self.config, f, indent=2, ensure_ascii=False)
        except Exception as e:
            logging.error(f"保存配置失败: {e}")
            messagebox.showerror("错误", f"保存配置失败: {str(e)}", parent=self.root)

    def start_coordinate_monitoring(self):
        self.is_monitoring = True
        threading.Thread(target=self._monitor_loop, daemon=True).start()

    def _monitor_loop(self):
        while self.is_monitoring:
            try:
                if self.game_window and self.game_window.visible:
                    mx, my = pyautogui.position()
                    rx, ry = mx - self.game_window.left, my - self.game_window.top
                    if self.running and self.root.winfo_exists():
                        self.root.after(0, self._update_coord_display, mx, my, rx, ry)
                elif self.game_window and not self.game_window.visible:
                    if self.running and self.root.winfo_exists():
                        self.root.after(0, self._update_coord_display, 0, 0, 0, 0, 
                                        extra="窗口不可见")
                time.sleep(0.1)
            except Exception:
                time.sleep(1)

    def _update_coord_display(self, sx, sy, rx, ry, extra=""):
        if not self.running or not self.root.winfo_exists():
            return
        try:
            self.screen_coord.config(text=f"屏幕坐标: ({sx:4d}, {sy:4d})")
            if self.game_window and 0 <= rx <= self.game_window.width and 0 <= ry <= self.game_window.height:
                color = "green"
                status = f"坐标在窗口内{extra}"
            elif self.game_window:
                color = "red"
                status = "坐标超出窗口范围"
            else:
                color = "gray"
                status = "未选择窗口"
            self.relative_coord.config(text=f"相对坐标: ({rx:4d}, {ry:4d})", foreground=color)
            self.statusbar.config(text=status)
        except Exception:
            pass

    def refresh_gold_screenshot(self):
        if not self.game_window:
            messagebox.showwarning("警告", "请先选择游戏窗口！", parent=self.root)
            return
        try:
            self.game_window.activate()
            time.sleep(0.2)
            # 只截游戏渲染区（16:9 居中），与扫描时保持一致，
            # 相对坐标才不会因标题栏/边框/黑边偏移。
            aspect = self.config.get('render_aspect', GAME_RENDER_ASPECT)
            left, top, cw, ch = get_window_render_rect(self.game_window, aspect)
            self.gold_screenshot = pyautogui.screenshot(region=(left, top, cw, ch))
            self._apply_relative_region('gold')
            self._display_on_canvas(self.gold_canvas, self.gold_screenshot, 'gold')
            self._draw_gold_selection()
        except Exception as e:
            messagebox.showerror("错误", f"金条区域截图失败: {str(e)}", parent=self.root)

    def refresh_score_screenshot(self):
        if not self.game_window:
            messagebox.showwarning("警告", "请先选择游戏窗口！", parent=self.root)
            return
        try:
            self.game_window.activate()
            time.sleep(0.2)
            aspect = self.config.get('render_aspect', GAME_RENDER_ASPECT)
            left, top, cw, ch = get_window_render_rect(self.game_window, aspect)
            self.score_screenshot = pyautogui.screenshot(region=(left, top, cw, ch))
            self._apply_relative_region('score')
            self._display_on_canvas(self.score_canvas, self.score_screenshot, 'score')
            self._draw_score_selection()
        except Exception as e:
            messagebox.showerror("错误", f"周积分区域截图失败: {str(e)}", parent=self.root)

    def _display_on_canvas(self, canvas, img, region_type):
        if img is None:
            return
        canvas_width = canvas.winfo_width()
        canvas_height = canvas.winfo_height()
        if canvas_width <= 1 or canvas_height <= 1:
            self.root.after(100, lambda: self._display_on_canvas(canvas, img, region_type))
            return
        img_width, img_height = img.size
        aspect = img_width / img_height
        if canvas_width / aspect <= canvas_height:
            disp_w, disp_h = canvas_width, int(canvas_width / aspect)
        else:
            disp_w, disp_h = int(canvas_height * aspect), canvas_height
        resized = img.resize((disp_w, disp_h), Image.Resampling.LANCZOS)
        photo = ImageTk.PhotoImage(resized)
        if region_type == 'gold':
            self.gold_photo = photo
        else:
            self.score_photo = photo
        canvas.delete("all")
        canvas.create_image(0, 0, anchor=tk.NW, image=photo)
        canvas.configure(scrollregion=canvas.bbox("all"))

    def on_gold_canvas_click(self, event):
        if self.gold_screenshot is None:
            return
        ax, ay = self._get_actual_coords(self.gold_canvas, self.gold_screenshot, event.x, event.y)
        self.gold_start = (ax, ay)
        self.gold_end = None
        self._update_gold_labels()
        self._draw_gold_selection()
        self.statusbar.config(text="在金条区域按住拖动选择")

    def on_gold_canvas_drag(self, event):
        if not self.gold_start or self.gold_screenshot is None:
            return
        ax, ay = self._get_actual_coords(self.gold_canvas, self.gold_screenshot, event.x, event.y)
        self.gold_end = (ax, ay)
        self._update_gold_labels()
        self._draw_gold_selection()

    def on_gold_canvas_release(self, event):
        if not self.gold_start:
            return
        self.on_gold_canvas_drag(event)
        self.statusbar.config(text="金条区域选择完成")

    def on_score_canvas_click(self, event):
        if self.score_screenshot is None:
            return
        ax, ay = self._get_actual_coords(self.score_canvas, self.score_screenshot, event.x, event.y)
        self.score_start = (ax, ay)
        self.score_end = None
        self._update_score_labels()
        self._draw_score_selection()
        self.statusbar.config(text="在周积分区域按住拖动选择")

    def on_score_canvas_drag(self, event):
        if not self.score_start or self.score_screenshot is None:
            return
        ax, ay = self._get_actual_coords(self.score_canvas, self.score_screenshot, event.x, event.y)
        self.score_end = (ax, ay)
        self._update_score_labels()
        self._draw_score_selection()

    def on_score_canvas_release(self, event):
        if not self.score_start:
            return
        self.on_score_canvas_drag(event)
        self.statusbar.config(text="周积分区域选择完成")

    def _get_actual_coords(self, canvas, img, canvas_x, canvas_y):
        if img is None:
            return 0, 0
        canvas_width = canvas.winfo_width()
        canvas_height = canvas.winfo_height()
        img_width, img_height = img.size
        aspect = img_width / img_height
        if canvas_width / aspect <= canvas_height:
            disp_w, disp_h = canvas_width, int(canvas_width / aspect)
        else:
            disp_w, disp_h = int(canvas_height * aspect), canvas_height
        scale_x = img_width / disp_w
        scale_y = img_height / disp_h
        return int(canvas.canvasx(canvas_x) * scale_x), int(canvas.canvasy(canvas_y) * scale_y)

    def _get_canvas_scale(self, canvas, img):
        if img is None:
            return 1.0, 1.0
        canvas_width = canvas.winfo_width()
        canvas_height = canvas.winfo_height()
        img_width, img_height = img.size
        aspect = img_width / img_height
        if canvas_width / aspect <= canvas_height:
            disp_w, disp_h = canvas_width, int(canvas_width / aspect)
        else:
            disp_w, disp_h = int(canvas_height * aspect), canvas_height
        return disp_w / img_width, disp_h / img_height

    def _apply_relative_region(self, region_type):
        """把已保存的归一化区域换算成当前截图上的像素选区并显示。"""
        img = self.gold_screenshot if region_type == 'gold' else self.score_screenshot
        rel = (self.config.get('relative_regions') or {}).get(region_type)
        if img is None or not rel or len(rel) != 4:
            return
        iw, ih = img.size
        x1, y1, x2, y2 = rel
        start = (int(round(x1 * iw)), int(round(y1 * ih)))
        end = (int(round(x2 * iw)), int(round(y2 * ih)))
        if region_type == 'gold':
            self.gold_start, self.gold_end = start, end
            self._update_gold_labels()
        else:
            self.score_start, self.score_end = start, end
            self._update_score_labels()

    def _update_gold_labels(self):
        if self.gold_start and self.gold_end:
            w = abs(self.gold_end[0] - self.gold_start[0])
            h = abs(self.gold_end[1] - self.gold_start[1])
            self.gold_start_label.config(text=f"左上角: ({self.gold_start[0]}, {self.gold_start[1]})", foreground="green")
            self.gold_end_label.config(text=f"右下角: ({self.gold_end[0]}, {self.gold_end[1]})", foreground="green")
            self.gold_size_label.config(text=f"大小: {w} x {h}", foreground="blue")
        else:
            self.gold_start_label.config(text="左上角: 未选择", foreground="gray")
            self.gold_end_label.config(text="右下角: 未选择", foreground="gray")
            self.gold_size_label.config(text="大小: 0 x 0", foreground="gray")

    def _update_score_labels(self):
        if self.score_start and self.score_end:
            w = abs(self.score_end[0] - self.score_start[0])
            h = abs(self.score_end[1] - self.score_start[1])
            self.score_start_label.config(text=f"左上角: ({self.score_start[0]}, {self.score_start[1]})", foreground="green")
            self.score_end_label.config(text=f"右下角: ({self.score_end[0]}, {self.score_end[1]})", foreground="green")
            self.score_size_label.config(text=f"大小: {w} x {h}", foreground="blue")
        else:
            self.score_start_label.config(text="左上角: 未选择", foreground="gray")
            self.score_end_label.config(text="右下角: 未选择", foreground="gray")
            self.score_size_label.config(text="大小: 0 x 0", foreground="gray")

    def _draw_gold_selection(self):
        self.gold_canvas.delete("gold_selection")
        if self.gold_start and self.gold_end and self.gold_screenshot is not None:
            scale_x, scale_y = self._get_canvas_scale(self.gold_canvas, self.gold_screenshot)
            x1 = min(self.gold_start[0], self.gold_end[0]) * scale_x
            y1 = min(self.gold_start[1], self.gold_end[1]) * scale_y
            x2 = max(self.gold_start[0], self.gold_end[0]) * scale_x
            y2 = max(self.gold_start[1], self.gold_end[1]) * scale_y
            self.gold_canvas.create_rectangle(x1, y1, x2, y2, outline="red", width=2, tags="gold_selection")

    def _draw_score_selection(self):
        self.score_canvas.delete("score_selection")
        if self.score_start and self.score_end and self.score_screenshot is not None:
            scale_x, scale_y = self._get_canvas_scale(self.score_canvas, self.score_screenshot)
            x1 = min(self.score_start[0], self.score_end[0]) * scale_x
            y1 = min(self.score_start[1], self.score_end[1]) * scale_y
            x2 = max(self.score_start[0], self.score_end[0]) * scale_x
            y2 = max(self.score_start[1], self.score_end[1]) * scale_y
            self.score_canvas.create_rectangle(x1, y1, x2, y2, outline="red", width=2, tags="score_selection")

    def clear_all_selections(self):
        self.gold_start = self.gold_end = None
        self.score_start = self.score_end = None
        self._update_gold_labels()
        self._update_score_labels()
        self._draw_gold_selection()
        self._draw_score_selection()
        self.statusbar.config(text="所有选区已清除")

    def open_judge_selector(self, region_type):
        if region_type == 'gold':
            img = self.gold_screenshot
        else:
            img = self.score_screenshot
        if img is None:
            messagebox.showwarning("警告", "请先刷新截图！", parent=self.root)
            return
        JudgeSelector(self.root, img, region_type, self.set_judge_image)

    def set_judge_image(self, region_type, img):
        if region_type == 'gold':
            self.gold_judge_img = img
            self._display_judge_thumbnail(self.gold_judge_label, img, 'gold')
        else:
            self.score_judge_img = img
            self._display_judge_thumbnail(self.score_judge_label, img, 'score')
        self.statusbar.config(text=f"{'金条' if region_type=='gold' else '周积分'}判定截图已设置")

    def _display_judge_thumbnail(self, label, img, region_type):
        if img is None:
            label.config(text="未设置", image='')
            return
        w, h = img.size
        scale = min(80 / w, 80 / h, 1)
        new_w, new_h = int(w * scale), int(h * scale)
        if new_w > 0 and new_h > 0:
            thumb = img.resize((new_w, new_h), Image.Resampling.LANCZOS)
            photo = ImageTk.PhotoImage(thumb)
            label.config(image=photo, text='')
            if region_type == 'gold':
                self.gold_judge_photo = photo
            else:
                self.score_judge_photo = photo
        else:
            label.config(text="无效图片")

    def open_fullscreen_selector(self, region_type):
        if region_type == 'gold':
            img = self.gold_screenshot
        else:
            img = self.score_screenshot
        if img is None:
            messagebox.showwarning("警告", "请先刷新截图！", parent=self.root)
            return
        FullscreenSelector(self.root, img, region_type, self.set_region_selection)

    def set_region_selection(self, region_type, start, end):
        if region_type == 'gold':
            self.gold_start = start
            self.gold_end = end
            self._update_gold_labels()
            self._draw_gold_selection()
        else:
            self.score_start = start
            self.score_end = end
            self._update_score_labels()
            self._draw_score_selection()
        self.save_current_region(region_type, start, end)
        self.statusbar.config(text=f"{'金条' if region_type=='gold' else '周积分'}区域已保存（按窗口比例，所有分辨率通用）")

    def save_current_region(self, region_type, start, end):
        img = self.gold_screenshot if region_type == 'gold' else self.score_screenshot
        if img is None:
            messagebox.showwarning("提示", "请先刷新截图！", parent=self.root)
            return
        # 保存前重载配置，避免工具打开期间的扫描结果被旧内存配置覆盖。
        self.config = self.load_config()
        iw, ih = img.size
        if iw <= 2 or ih <= 2:
            return
        x1, y1 = start
        x2, y2 = end
        # 归一化到客户区（0~1），格式与裁剪函数一致：x1, y1, x2, y2。
        rel = [round(min(x1, x2) / iw, 6), round(min(y1, y2) / ih, 6),
               round(max(x1, x2) / iw, 6), round(max(y1, y2) / ih, 6)]
        self.config.setdefault('relative_regions', {})[region_type] = rel
        # 兼容旧方案结构：同步写入当前分辨率像素区域（扫描不再依赖它）。
        field = "gold_region" if region_type == 'gold' else "score_region"
        if self.current_resolution and self.current_profile_name:
            res_data = self.config.setdefault('resolutions', {}).setdefault(
                self.current_resolution, {'scan_profiles': []})
            profiles = res_data.setdefault('scan_profiles', [])
            new_region = [min(x1, x2), min(y1, y2), abs(x2 - x1), abs(y2 - y1)]
            target = next((p for p in profiles if p.get('name') == self.current_profile_name), None)
            if target is None:
                target = {"name": self.current_profile_name, "context_check": None,
                          "gold_region": None, "score_region": None}
                profiles.append(target)
            target[field] = new_region
        self.save_config_to_file()

    def save_config(self):
        if not self.game_window:
            messagebox.showwarning("警告", "请先选择游戏窗口！", parent=self.root)
            return
        if not self.gold_start and not self.score_start:
            messagebox.showwarning("警告", "请先在金条或周积分区域框选一个区域！", parent=self.root)
            return
        if not messagebox.askokcancel("保存区域", "确认保存当前金条 / 周积分区域？\n\n确定 → 保存\n取消 → 放弃", parent=self.root):
            return
        saved = []
        if self.gold_start and self.gold_end:
            self.save_current_region('gold', self.gold_start, self.gold_end)
            saved.append("金条区域")
        if self.score_start and self.score_end:
            self.save_current_region('score', self.score_start, self.score_end)
            saved.append("周积分区域")
        messagebox.showinfo("成功", f"✅ 已保存：{'、'.join(saved)}\n\n已按窗口比例保存，所有分辨率通用。", parent=self.root)
        self.statusbar.config(text=f"{'、'.join(saved)} 保存成功（按窗口比例）")

    def on_closing(self):
        self.is_monitoring = False
        self.running = False
        try:
            self.root.destroy()
        except:
            pass

# ------------------------ OCR 识别类 ------------------------
def parse_number_text(text: str, strict: bool = False):
    """从 OCR 文本中提取数值，兼容千分位、万/亿与常见字符混淆。

    strict=True（周积分）时，若文本混入标签等非数值字符则直接判为无效，
    避免把 “1积分数” 这类噪声当成数值写入。
    """
    if not text:
        return None
    logging.debug(f"OCR 原始文本: '{text}'")
    char_map = {
        'O': '0', 'o': '0', '〇': '0', '○': '0',
        'I': '1', 'l': '1', '|': '1', '!': '1',
        'B': '8', 'G': '6', 'S': '5', 'Z': '2',
        'q': '9', 'g': '9', '€': '6', '£': '1',
        ' ': '', '\t': '', '\n': '', '\r': ''
    }
    corrected = text
    for wrong, right in char_map.items():
        corrected = corrected.replace(wrong, right)
    # 周积分区域裁剪正确时文本应只含数字/千分位/万/亿；出现其他字符说明截到了
    # 标签（如“1积分数”）或 UI 噪声，直接判为无效，避免把错误数字写进周积分。
    if strict and re.search(r'[^\d.,\s万亿]', corrected):
        logging.warning(f"OCR 文本含非数值字符，判定无效: '{corrected}'")
        return None
    # 去掉数字之间的千分位逗号，否则 “1,234” 会被拆成 1 和 234 而取错值。
    corrected = re.sub(r'(?<=\d)[,，](?=\d)', '', corrected)
    pattern = r'(\d+(?:\.\d+)?)([万亿]?)'
    matches = re.findall(pattern, corrected)
    if not matches:
        logging.warning(f"未提取到数字: '{corrected}'")
        return None
    num_str, unit = matches[-1]
    try:
        num = float(num_str)
    except ValueError:
        return None
    if unit == '万':
        num *= 10000
    elif unit == '亿':
        num *= 100000000
    return int(num)


class OnnxRecOCR:
    """PP-OCRv5 rec ONNX 轻量识别器：单次约 7ms，无需 torch/easyocr。"""

    REC_HEIGHT = 48
    MAX_WIDTH = 320

    def __init__(self, model_dir=None):
        self.available = False
        self.session = None
        self.input_name = None
        self.output_name = None
        self.char_list = []
        self.backend = 'onnx'
        try:
            import onnxruntime as ort
        except Exception as e:
            logging.warning(f"onnxruntime 不可用，回退 EasyOCR: {e}")
            return
        if model_dir is None:
            model_dir = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'models')
        model_path = os.path.join(model_dir, 'ch_PP-OCRv5_rec_mobile.onnx')
        dict_path = os.path.join(model_dir, 'ppocr_keys_v1.txt')
        if not os.path.exists(model_path) or not os.path.exists(dict_path):
            logging.warning(f"ONNX 识别模型缺失: {model_path}")
            return
        try:
            self.session = ort.InferenceSession(model_path, providers=['CPUExecutionProvider'])
            self.input_name = self.session.get_inputs()[0].name
            self.output_name = self.session.get_outputs()[0].name
            with open(dict_path, 'r', encoding='utf-8') as f:
                lines = f.read().splitlines()
            # PaddleOCR 索引 0 为 blank，字典从索引 1 开始；末尾追加空格字符
            self.char_list = [c for c in lines if c != ''] + [' ']
            self.available = True
            logging.info(f"ONNX PP-OCRv5 识别器就绪: {model_path}")
        except Exception as e:
            logging.error(f"ONNX 识别器初始化失败: {e}")

    def _to_tensor(self, image, mode='raw'):
        img = np.array(image.convert('RGB'), dtype=np.float32) / 255.0
        if mode == 'invert':
            img = 1.0 - img
        h, w = img.shape[:2]
        new_w = max(1, min(self.MAX_WIDTH, int(round(w * self.REC_HEIGHT / float(h)))))
        interp = cv2.INTER_CUBIC if new_w >= w else cv2.INTER_AREA
        resized = cv2.resize(img, (new_w, self.REC_HEIGHT), interpolation=interp)
        resized = (resized - 0.5) / 0.5
        return np.transpose(resized, (2, 0, 1))[None]

    def recognize(self, image):
        """返回 (文本, 平均置信度)；raw 失败时自动尝试反色。"""
        if not self.available or image is None:
            return '', 0.0
        best_text, best_conf = '', 0.0
        for mode in ('raw', 'invert'):
            try:
                tensor = self._to_tensor(image, mode)
                output = self.session.run([self.output_name], {self.input_name: tensor})[0][0]
            except Exception as e:
                logging.warning(f"ONNX 识别异常({mode}): {e}")
                continue
            indices = output.argmax(axis=1)
            conf = float(output.max(axis=1).mean())
            chars, prev = [], 0
            for idx in indices:
                idx = int(idx)
                if idx != 0 and idx != prev and 0 < idx <= len(self.char_list):
                    chars.append(self.char_list[idx - 1])
                prev = idx
            text = ''.join(chars).strip()
            if conf > best_conf:
                best_text, best_conf = text, conf
            if text:
                break
        return best_text, best_conf

    def read_number(self, image, strict=False):
        text, conf = self.recognize(image)
        if not text:
            return None, '', conf
        return parse_number_text(text, strict=strict), text, conf


class OCRReader:
    def __init__(self, model_dir=None, enable_preprocess=True):
        self.enable_preprocess = enable_preprocess
        self.reader = None
        self.last_text = ''
        self.last_conf = 0.0
        self.backend = 'none'
        resolved_dir = self._resolve_model_dir(model_dir)
        # 优先使用轻量 ONNX rec 模型（毫秒级），不可用时再回退 EasyOCR
        self.fast = OnnxRecOCR(resolved_dir)
        if self.fast.available:
            self.available = True
            self.backend = 'onnx'
            return
        self.available = EASYOCR_AVAILABLE
        if not self.available:
            logging.warning("ONNX 与 EasyOCR 均不可用，无法进行 OCR 识别")
            return
        try:
            self.reader = easyocr.Reader(['ch_sim', 'en'], gpu=False,
                                         model_storage_directory=resolved_dir,
                                         recog_network='zh_sim_g2')
            self.available = True
            self.backend = 'easyocr'
            logging.info(f"EasyOCR 初始化成功，模型目录: {resolved_dir}")
        except Exception as e:
            logging.error(f"EasyOCR 初始化失败: {e}")
            self.available = False

    @staticmethod
    def _resolve_model_dir(model_dir=None):
        """统一解析模型目录：打包版复制到用户目录，源码版使用同级 models。"""
        if model_dir:
            return model_dir
        if getattr(sys, 'frozen', False):
            user_models = os.path.join(APP_DATA_DIR, 'models')
            meipass_models = os.path.join(getattr(sys, '_MEIPASS', ''), 'models')
            if not os.path.exists(user_models):
                if os.path.exists(meipass_models):
                    try:
                        shutil.copytree(meipass_models, user_models, dirs_exist_ok=True)
                        logging.info(f"模型已复制到: {user_models}")
                    except Exception as e:
                        logging.error(f"复制模型失败: {e}")
                        return meipass_models
                else:
                    os.makedirs(user_models, exist_ok=True)
            else:
                # 老用户目录可能只含 EasyOCR 模型，补齐 ONNX 所需文件
                for fn in ('ch_PP-OCRv5_rec_mobile.onnx', 'ppocr_keys_v1.txt'):
                    dst = os.path.join(user_models, fn)
                    src = os.path.join(meipass_models, fn)
                    if not os.path.exists(dst) and os.path.exists(src):
                        try:
                            shutil.copy2(src, dst)
                            logging.info(f"补齐模型文件: {fn}")
                        except Exception as e:
                            logging.error(f"补齐模型失败 {fn}: {e}")
            return user_models
        return os.path.join(os.path.dirname(os.path.abspath(__file__)), 'models')

    def _preprocess_image(self, image: Image.Image):
        try:
            img_array = np.array(image.convert('L'))
            # ---- 新增：根据图像尺寸动态调整放大倍数 ----
            w, h = image.size
            if w < 60 and h < 30:        # 区域过小时加大放大倍率
                scale = 5.0
            else:
                scale = 2.5              # 常规情况
            # --------------------------------------------
            enlarged = cv2.resize(img_array, (0, 0), fx=scale, fy=scale,
                                interpolation=cv2.INTER_LINEAR)
            denoised = cv2.medianBlur(enlarged, 3)
            clahe = cv2.createCLAHE(clipLimit=2.0, tileGridSize=(8, 8))
            enhanced = clahe.apply(denoised)
            _, binarized = cv2.threshold(enhanced, 0, 255, cv2.THRESH_BINARY_INV + cv2.THRESH_OTSU)
            return binarized
        except Exception as e:
            logging.error(f"图像预处理失败: {e}")
            return np.array(image.convert('L'))

    def _extract_number_from_text(self, text: str, strict: bool = False) -> int:
        return parse_number_text(text, strict=strict)

    def read_number(self, image: Image.Image, strict: bool = False) -> int:
        if image is None:
            return None
        if getattr(self, 'fast', None) is not None and self.fast.available:
            try:
                value, text, conf = self.fast.read_number(image, strict=strict)
            except Exception as e:
                logging.warning(f"ONNX 识别失败: {e}")
                return None
            self.last_text, self.last_conf, self.backend = text, conf, 'onnx'
            if value is not None:
                # 周积分置信度过低时按失败处理：宁可本次不更新，也不写入错误数字。
                if strict and conf < 0.5:
                    logging.warning(f"OCR 置信度过低({conf:.2f})，丢弃结果: '{text}'")
                    return None
                logging.debug(f"OCR 识别结果: {value}")
            return value
        if not self.available or self.reader is None:
            logging.warning("OCR 不可用")
            return None
        if self.enable_preprocess:
            processed = self._preprocess_image(image)
        else:
            processed = np.array(image.convert('L'))
        try:
            results = self.reader.readtext(processed, allowlist='0123456789.万亿', detail=0)
        except Exception as e:
            logging.warning(f"OCR 识别异常: {e}")
            results = []
        if not results:
            try:
                results = self.reader.readtext(processed, detail=0)
            except Exception as e:
                logging.warning(f"OCR 识别异常（无限制）: {e}")
                results = []
        if not results:
            self.last_text, self.last_conf = '', 0.0
            logging.warning("OCR 未识别到任何文本")
            return None
        all_text = "".join(results)
        self.last_text, self.last_conf, self.backend = all_text, 0.0, 'easyocr'
        value = self._extract_number_from_text(all_text, strict=strict)
        if value is not None:
            logging.debug(f"OCR 识别结果: {value}")
        return value

# ------------------------ 数据收集器 ------------------------
# 默认相对坐标（窗口比例 x1, y1, x2, y2）：无需按分辨率框选，按窗口大小自动换算
DEFAULT_RELATIVE_REGIONS = {
    'gold': (0.3375, 0.8092, 0.4096, 0.8507),
    # 方案0：1280x720 下 [288,130,39,18] 的归一化比例（x1,y1,x2,y2）
    'score': (0.225, 0.180556, 0.255469, 0.205556),
}
# 各区域识别结果的合理范围，越界视为识别失败，避免把金条写进周积分
VALUE_LIMITS = {
    'gold': (100, 2000000000),
    'score': (1, 500000),
}


class DataCollector:
    def __init__(self, db: DatabaseManager, debug_save=False):
        self.db = db
        self.debug_save = debug_save
        self.ocr = OCRReader(enable_preprocess=True)
        self.config_path = os.path.join(APP_DATA_DIR, 'config.json')
        self.config = self.load_config()
        logging.info("DataCollector 初始化完成")

    def load_config(self):
        if not os.path.exists(self.config_path):
            logging.warning(f"配置文件不存在: {self.config_path}")
            return {}
        with open(self.config_path, 'r', encoding='utf-8') as f:
            return json.load(f)

    def _save_config_immediately(self):
        try:
            with open(self.config_path, 'w', encoding='utf-8') as f:
                json.dump(self.config, f, indent=2, ensure_ascii=False)
        except Exception as e:
            logging.error(f"保存配置失败: {e}")

    def _get_relative_region(self, region_type):
        """读取相对坐标，支持 config.json 的 relative_regions 覆盖默认值。"""
        custom = {}
        if isinstance(self.config, dict):
            custom = self.config.get('relative_regions') or {}
        rect = custom.get(region_type) or DEFAULT_RELATIVE_REGIONS.get(region_type)
        if rect and len(rect) == 4:
            return tuple(float(v) for v in rect)
        return None

    @staticmethod
    def _pixel_to_relative(pixel_region, win, client_rect):
        """把旧方案里的像素区域（以整窗截图左上角为原点）换算成客户区比例。"""
        if not pixel_region or len(pixel_region) != 4:
            return None
        left, top, cw, ch = client_rect
        if cw <= 2 or ch <= 2:
            return None
        px, py, pw, ph = pixel_region
        ax, ay = win.left + px, win.top + py
        clamp = lambda v: max(0.0, min(1.0, v))
        x1 = clamp((ax - left) / cw)
        y1 = clamp((ay - top) / ch)
        x2 = clamp((ax + pw - left) / cw)
        y2 = clamp((ay + ph - top) / ch)
        if x2 - x1 < 0.002 or y2 - y1 < 0.002:
            return None
        return [round(x1, 6), round(y1, 6), round(x2, 6), round(y2, 6)]

    @staticmethod
    def _crop_region(screenshot, mode, rect):
        """按相对/像素两种模式裁剪，返回 (图像, 绝对像素矩形)。"""
        sw, sh = screenshot.size
        if mode == 'relative':
            x1, y1, x2, y2 = rect
            # 用 round 避免浮点截断少切 1px（例如 0.025*720=17.9999）
            x, y = int(round(x1 * sw)), int(round(y1 * sh))
            w, h = int(round((x2 - x1) * sw)), int(round((y2 - y1) * sh))
        else:
            x, y, w, h = rect
        if w <= 2 or h <= 2 or x < 0 or y < 0 or x + w > sw or y + h > sh:
            logging.warning(f"区域超出截图范围: mode={mode} rect={[x, y, w, h]} size={sw}x{sh}")
            return None, None
        return screenshot.crop((x, y, x + w, y + h)), [x, y, w, h]

    @staticmethod
    def _value_in_range(region_type, value):
        if value is None:
            return False
        lo, hi = VALUE_LIMITS.get(region_type, (0, 2000000000))
        return lo <= value <= hi

    def _save_debug_crop(self, region_type, role_name, server, res_key, mode, img):
        try:
            debug_dir = os.path.join(APP_DATA_DIR, 'debug')
            os.makedirs(debug_dir, exist_ok=True)
            filename = (f"debug_{region_type}_{sanitize_filename(role_name)}_"
                        f"{sanitize_filename(server)}_{sanitize_filename(res_key)}_{mode}.png")
            img.save(os.path.join(debug_dir, filename))
        except Exception as e:
            logging.error(f"保存调试截图失败: {e}")

    def _save_ocr_info(self, region_type, role_name, server, res_key,
                       mode, rect, value, ok):
        """记录每次识别的文本/置信度，方便远程排查。"""
        try:
            debug_dir = os.path.join(APP_DATA_DIR, 'debug')
            os.makedirs(debug_dir, exist_ok=True)
            filename = (f"ocr_{region_type}_{sanitize_filename(role_name)}_"
                        f"{sanitize_filename(server)}_{sanitize_filename(res_key)}.json")
            data = {
                'time': time.strftime('%Y-%m-%d %H:%M:%S'),
                'region_type': region_type,
                'mode': mode,
                'rect': rect,
                'backend': getattr(self.ocr, 'backend', ''),
                'text': getattr(self.ocr, 'last_text', ''),
                'confidence': round(float(getattr(self.ocr, 'last_conf', 0.0)), 4),
                'value': value,
                'ok': ok,
            }
            with open(os.path.join(debug_dir, filename), 'w', encoding='utf-8') as f:
                json.dump(data, f, ensure_ascii=False, indent=2)
        except Exception as e:
            logging.error(f"保存 OCR 诊断信息失败: {e}")


    def get_current_profile_for_resolution(self, res_key: str, need_region: str = None) -> Optional[Dict]:
        """获取某分辨率下当前使用的识别方案。

        need_region: 'gold_region' / 'score_region'。指定后，若当前方案未配置该区域，
        会自动切换到同一分辨率下任一已配置该区域的方案，避免金条与周积分区域混用
        （例如只配了金条区域的方案被拿去识别周积分，导致“未识别到区域”）。
        """
        self.config = self.load_config()
        if 'current_profiles' not in self.config:
            self.config['current_profiles'] = {}
        current_name = self.config['current_profiles'].get(res_key)
        res_data = self.config.get('resolutions', {}).get(res_key, {})
        profiles = res_data.get('scan_profiles', [])
        # 1) 当前方案优先：存在且包含所需区域时直接使用
        if current_name:
            for p in profiles:
                if p.get('name') == current_name:
                    if not need_region or p.get(need_region):
                        return p
                    break
        # 2) 指定了所需区域时，自动选择一个已配置该区域的方案
        if need_region:
            for p in profiles:
                if p.get(need_region):
                    self.config['current_profiles'][res_key] = p.get('name')
                    self._save_config_immediately()
                    logging.info(
                        f"分辨率 {res_key} 当前方案缺少 {need_region}，自动切换到方案: {p.get('name')}"
                    )
                    return p
        # 3) 回退到第一个方案
        if profiles:
            first_profile = profiles[0]
            self.config['current_profiles'][res_key] = first_profile.get('name')
            self._save_config_immediately()
            logging.info(f"分辨率 {res_key} 未设置当前方案，自动选择第一个方案: {first_profile.get('name')}")
            return first_profile
        return None

    def parse_window_title(self, title: str) -> Tuple[Optional[str], Optional[str]]:
        role_name, server, _scene = parse_game_window_title(title)
        if role_name and server:
            return role_name, server
        return None, None

    def _force_foreground(self, win, max_wait=2.5):
        """可靠地将游戏窗口切到前台。

        处理三件事：
        1. 窗口被最小化时用 PostMessage WM_SYSCOMMAND SC_RESTORE 恢复
           （ShowWindow(SW_RESTORE) 对 G66Win32Window 等游戏引擎窗口无效，
           因为引擎拦截了 ShowWindow 但不处理，而 WM_SYSCOMMAND 它会响应）
        2. 用 Win32 API 绕过 Windows 前台锁定（SetForegroundWindow 常被系统拒绝）
        3. 等待 IsIconic 变为 False（真正从最小化恢复）+ 前台确认 + 渲染周期

        Args:
            win: pygetwindow.Window 实例
            max_wait: 最多等待秒数

        Returns:
            bool: True 表示窗口已成功切到前台，False 表示超时或 win32 不可用
        """
        # === 诊断日志（写文件，不依赖控制台）===
        if not WIN32_AVAILABLE:
            try:
                win.restore()
                win.activate()
                time.sleep(1.0)
            except Exception:
                pass
            return True

        hwnd = getattr(win, '_hWnd', 0)
        if not hwnd:
            try:
                win.restore()
                win.activate()
                time.sleep(1.0)
            except Exception:
                pass
            return True

        # --- 第一步：恢复最小化窗口 ---
        # G66Win32Window（明日之后引擎）不吃 ShowWindow(SW_RESTORE)，
        # 但会真正响应 WM_SYSCOMMAND SC_RESTORE —— 这是窗口管理器系统级消息
        try:
            if win32gui.IsIconic(hwnd):
                win32gui.PostMessage(hwnd, win32con.WM_SYSCOMMAND, win32con.SC_RESTORE, 0)
        except Exception:
            pass

        # 兜底：PostMessage 没生效时再同步发送一次
        if win32gui.IsIconic(hwnd):
            try:
                win32gui.SendMessage(hwnd, win32con.WM_SYSCOMMAND, win32con.SC_RESTORE, 0)
            except Exception:
                pass

        # --- 第二步：轮询等待 IsIconic 变为 False（窗口真正从 (-32000,-32000) 回到屏幕）---
        # 这里必须等 WM_SYSCOMMAND 被引擎处理完，否则 rect 还在屏幕外
        deadline = time.time() + max_wait
        iconic_false = 0
        while time.time() < deadline:
            try:
                if not win32gui.IsIconic(hwnd):
                    iconic_false += 1
                    if iconic_false >= 2:  # 连续两次确认
                        break
                else:
                    iconic_false = 0
            except Exception:
                pass
            time.sleep(0.1)
        else:
            logging.warning(f"等待窗口从最小化恢复超时: {win.title} (IsIconic 仍为 True)。"
                            f"若游戏以管理员权限运行，请以管理员身份运行本程序")

        # --- 第三步：切到前台 ---
        try:
            current_fg = win32gui.GetForegroundWindow()
            if current_fg and current_fg != hwnd:
                # Alt 键欺骗：让目标窗口"看起来像被用户主动点击"，绕过 Windows 前台锁定
                win32api.keybd_event(win32con.VK_MENU, 0, 0, 0)
                win32gui.SetForegroundWindow(hwnd)
                win32api.keybd_event(win32con.VK_MENU, 0, win32con.KEYEVENTF_KEYUP, 0)
            else:
                win32gui.SetForegroundWindow(hwnd)
        except Exception as e:
            logging.warning(f"Win32 前台切换失败，退化为 activate: {win.title} - {e}")
            try:
                win.activate()
            except Exception:
                pass

        # --- 第四步：确认前台 + 等渲染 ---
        fg_ok = False
        deadline = time.time() + max_wait
        fg_matches = 0
        while time.time() < deadline:
            try:
                if win32gui.GetForegroundWindow() == hwnd:
                    fg_matches += 1
                    if fg_matches >= 2:
                        fg_ok = True
                        break
                else:
                    fg_matches = 0
            except Exception:
                pass
            time.sleep(0.1)

        if not fg_ok:
            logging.warning(f"等待窗口进入前台超时，继续尝试截图: {win.title}")

        # 最后等一个 DWM 渲染周期（游戏可能需要几百ms 来渲染画面）
        time.sleep(0.5)
        return fg_ok

    def _collect_data_for_region(self, region_type, db_field, progress_callback=None):
        self.config = self.load_config()
        if not self.ocr.available:
            if progress_callback:
                progress_callback("OCR 引擎不可用，无法识别")
            return 0
        windows = gw.getAllWindows()
        updated_count = 0
        for win in windows:
            if "明日之后" not in win.title or not win.visible:
                continue
            # 先从最小化恢复——最小化时 win.height 只有 28 左右，
            # 放在后面 filter 会直接被跳过，永远走不到唤醒逻辑
            self._force_foreground(win, max_wait=2.5)
            # 恢复后再判断尺寸是否合理
            if win.width <= 100 or win.height <= 100:
                if progress_callback:
                    progress_callback(f"窗口尺寸异常 {win.width}x{win.height}: {win.title}")
                continue
            role_name, server = self.parse_window_title(win.title)
            if not role_name or not server:
                continue
            role = self.db.get_role_by_original_server(role_name, server)
            if not role:
                continue
            role_id = role[0]
            # 只截游戏渲染区（16:9 居中）：窗口比例变化时游戏是留黑边而不是
            # 拉伸内容，按渲染区归一化才能真正做到“一个方案适配所有窗口大小”。
            client_left, client_top, client_w, client_h = get_window_client_rect(win)
            if client_w <= 100 or client_h <= 100:
                if progress_callback:
                    progress_callback(f"客户区尺寸异常 {client_w}x{client_h}: {win.title}")
                continue
            aspect = self.config.get('render_aspect', GAME_RENDER_ASPECT)
            rx, ry, rw, rh = get_game_render_rect(client_w, client_h, aspect)
            if rw <= 100 or rh <= 100:
                continue
            render_left, render_top = client_left + rx, client_top + ry
            try:
                screenshot = pyautogui.screenshot(
                    region=(render_left, render_top, rw, rh))
            except Exception as e:
                logging.error(f"截图失败 {win.title}: {e}")
                continue
            # 日志/诊断文件名仍用客户区尺寸，便于和窗口对照。
            res_key = f"{client_w}x{client_h}"
            # 统一使用配置里的归一化相对区域（坐标工具保存），所有分辨率通用。
            rel_region = self._get_relative_region(region_type)
            custom_rel = (self.config.get('relative_regions') or {}).get(region_type)
            pixel_region = None
            if not custom_rel and region_type == 'score':
                # 首次升级：把旧方案里周积分的像素区域换算成相对区域，
                # 保留用户已经调好的位置，避免重新框选（金条的默认相对区域已可用）。
                win_key = f"{win.width}x{win.height}"
                profile = self.get_current_profile_for_resolution(
                    win_key, need_region=region_type + '_region')
                pixel_region = profile.get(region_type + '_region') if profile else None
                migrated = self._pixel_to_relative(
                    pixel_region, win, (render_left, render_top, rw, rh))
                if migrated:
                    self.config.setdefault('relative_regions', {})[region_type] = migrated
                    self._save_config_immediately()
                    rel_region = migrated
                    logging.info(f"已将 {region_type} 像素区域迁移为相对坐标: {migrated}")
            candidates = []
            if rel_region:
                candidates.append(('relative', rel_region))
            elif pixel_region:
                candidates.append(('pixel', pixel_region))
            if not candidates:
                if progress_callback:
                    progress_callback(f"未配置{region_type}区域，且无默认相对坐标")
                continue
            value = None
            used_mode = None
            used_rect = None
            for mode, rect in candidates:
                img, rect_abs = self._crop_region(screenshot, mode, rect)
                if img is None:
                    continue
                if self.debug_save:
                    self._save_debug_crop(region_type, role_name, server, res_key, mode, img)
                got = self.ocr.read_number(img, strict=(region_type == 'score'))
                ok = self._value_in_range(region_type, got)
                self._save_ocr_info(region_type, role_name, server, res_key,
                                    mode, rect_abs, got, ok)
                if ok:
                    value, used_mode, used_rect = got, mode, rect_abs
                    break
                logging.warning(
                    f"{region_type} 识别无效（{mode}）: {role_name}({server}) "
                    f"文本='{getattr(self.ocr, 'last_text', '')}' 值={got}"
                )
            if value is not None:
                try:
                    self.db.execute(f"UPDATE roles SET {db_field}=? WHERE id=?", (value, role_id))
                    updated_count += 1
                    logging.info(
                        f"已更新 {role_name}({server}) {db_field}: {value} "
                        f"({used_mode} {used_rect})"
                    )
                    if progress_callback:
                        progress_callback(f"已更新 {role_name} {db_field}: {value}")
                except Exception as e:
                    logging.error(f"更新数据库失败 {role_name}: {e}")
            else:
                logging.warning(
                    f"OCR 未识别到有效数字: {role_name}({server}) 分辨率{res_key} "
                    f"文本='{getattr(self.ocr, 'last_text', '')}'"
                )
                if progress_callback:
                    progress_callback(
                        f"未识别 {role_name} {db_field}（OCR: '{getattr(self.ocr, 'last_text', '')}'）"
                    )
        return updated_count

    def collect_gold_data(self, progress_callback=None):
        return self._collect_data_for_region('gold', 'gold', progress_callback)

    def collect_weekly_score_data(self, progress_callback=None):
        return self._collect_data_for_region('score', 'weekly_score', progress_callback)

# ------------------------ 新副本日历窗口（基于 Gitee 配置）--------------------
# 标记高亮颜色（每个副本一种柔和背景色）
MARKER_COLORS = [
    "#c8e6c9", "#bbdefb", "#b2ebf2", "#ffe0b2",
    "#f8bbd0", "#ffecb3", "#d1c4e9", "#d7ccc8"
]

def get_beijing_today():
    # utc_now = datetime.datetime.utcnow()   # 旧写法
    utc_now = datetime.datetime.now(datetime.UTC)   # 新写法
    beijing_now = utc_now + datetime.timedelta(hours=8)
    return beijing_now.date()
# ------------------------ 窗口布局管理器（增强版：支持自定义尺寸与间距 + 还原功能）--------------------
# ------------------------ 独立窗口布局管理器（新版，含布局计算器）--------------------
class LayoutCalculator(tk.Toplevel):
    """布局计算器：根据屏幕分辨率和窗口数量计算最佳窗口尺寸及间距，支持应用并保存为方案"""
    def __init__(self, parent, main_app):
        super().__init__(parent)
        self.parent = parent
        self.main_app = main_app
        self.title("布局计算器")
        self.geometry("480x480")
        self.resizable(False, False)
        if parent:
            self.transient(parent)

        self.result = None
        self._create_widgets()
        self._load_current_screen_resolution()
        disable_all_buttons_focus(self)

    def _create_widgets(self):
        main_frame = ttk.Frame(self, padding=20)
        main_frame.pack(fill=tk.BOTH, expand=True)

        ttk.Label(main_frame, text="布局计算器", font=('Segoe UI', 14, 'bold')).pack(pady=(0, 15))

        # 输入区域
        input_frame = ttk.LabelFrame(main_frame, text="输入参数", padding=10)
        input_frame.pack(fill=tk.X, pady=5)

        row1 = ttk.Frame(input_frame)
        row1.pack(fill=tk.X, pady=3)
        ttk.Label(row1, text="屏幕宽度 (px):", width=15).pack(side=tk.LEFT)
        self.screen_width_var = tk.IntVar(value=1920)
        self.screen_width_entry = ttk.Entry(row1, textvariable=self.screen_width_var, width=10)
        self.screen_width_entry.pack(side=tk.LEFT, padx=5)

        row2 = ttk.Frame(input_frame)
        row2.pack(fill=tk.X, pady=3)
        ttk.Label(row2, text="屏幕高度 (px):", width=15).pack(side=tk.LEFT)
        self.screen_height_var = tk.IntVar(value=1080)
        self.screen_height_entry = ttk.Entry(row2, textvariable=self.screen_height_var, width=10)
        self.screen_height_entry.pack(side=tk.LEFT, padx=5)

        row3 = ttk.Frame(input_frame)
        row3.pack(fill=tk.X, pady=3)
        ttk.Label(row3, text="窗口数量:", width=15).pack(side=tk.LEFT)
        self.window_count_var = tk.IntVar(value=4)
        self.window_count_entry = ttk.Entry(row3, textvariable=self.window_count_var, width=10)
        self.window_count_entry.pack(side=tk.LEFT, padx=5)

        ttk.Button(input_frame, text="计算", command=self.calculate, style="Accent.TButton").pack(pady=10)

        # 结果显示区域（简洁）
        result_frame = ttk.LabelFrame(main_frame, text="计算结果", padding=10)
        result_frame.pack(fill=tk.BOTH, expand=True, pady=10)

        self.result_text = tk.Text(result_frame, height=8, font=('Consolas', 11), bg='#f5f5f5', relief=tk.FLAT)
        self.result_text.pack(fill=tk.BOTH, expand=True)
        self.result_text.config(state=tk.DISABLED)

        # 底部按钮
        btn_frame = ttk.Frame(main_frame)
        btn_frame.pack(fill=tk.X, pady=10)

        self.apply_btn = ttk.Button(btn_frame, text="✅ 应用到主界面", command=self.apply_to_main,
                                    style="Accent.TButton", state=tk.DISABLED)
        self.apply_btn.pack(side=tk.LEFT, padx=5)

        self.save_btn = ttk.Button(btn_frame, text="💾 应用并保存为方案", command=self.apply_and_save,
                                   style="Success.TButton", state=tk.DISABLED)
        self.save_btn.pack(side=tk.LEFT, padx=5)

        ttk.Button(btn_frame, text="关闭", command=self.destroy).pack(side=tk.RIGHT, padx=5)

    def _load_current_screen_resolution(self):
        try:
            import pyautogui
            w, h = pyautogui.size()
            self.screen_width_var.set(w)
            self.screen_height_var.set(h)
        except:
            pass

    def calculate(self):
        try:
            sw = self.screen_width_var.get()
            sh = self.screen_height_var.get()
            n = self.window_count_var.get()
            if sw <= 0 or sh <= 0 or n <= 0:
                messagebox.showerror("输入错误", "所有参数必须为正整数", parent=self)
                return
        except:
            messagebox.showerror("输入错误", "请输入有效的数字", parent=self)
            return

        # 计算行列数（尽量接近正方形）
        cols = max(1, int(math.ceil(math.sqrt(n * sw / sh))))
        rows = max(1, int(math.ceil(n / cols)))
        while rows * cols < n:
            cols += 1
            rows = max(1, int(math.ceil(n / cols)))

        # 优化行列组合，选择乘积最小且最接近n的
        candidates = []
        for c in range(max(1, int(math.sqrt(n))-2), int(math.sqrt(n))+3):
            r = (n + c - 1) // c
            if r >= 1:
                candidates.append((r, c, r*c))
        best = None
        best_extra = None
        for r, c, prod in candidates:
            extra = prod - n
            if extra < 0:
                continue
            if best is None or extra < best_extra or (extra == best_extra and abs(r-c) < abs(best[0]-best[1])):
                best = (r, c)
                best_extra = extra
        if best:
            rows, cols = best

        # 计算间距（推荐值：窗口尺寸的6%，至少10px）
        spacing = 20
        win_w = (sw - (cols - 1) * spacing) / cols
        win_h = (sh - (rows - 1) * spacing) / rows
        # 如果窗口太小，减小间距
        max_iter = 20
        while (win_w < 100 or win_h < 100) and spacing > 5 and max_iter > 0:
            spacing -= 2
            win_w = (sw - (cols - 1) * spacing) / cols
            win_h = (sh - (rows - 1) * spacing) / rows
            max_iter -= 1
        if win_w < 80 or win_h < 80:
            spacing = 10
            win_w = (sw - (cols - 1) * spacing) / cols
            win_h = (sh - (rows - 1) * spacing) / rows

        win_w = max(1, int(win_w))
        win_h = max(1, int(win_h))
        spacing = max(0, int(spacing))

        self.result = {
            'rows': rows,
            'cols': cols,
            'win_w': win_w,
            'win_h': win_h,
            'h_spacing': spacing,
            'v_spacing': spacing
        }

        # 简洁显示
        self.result_text.config(state=tk.NORMAL)
        self.result_text.delete(1.0, tk.END)
        result_str = f"""
    推荐行列：{rows} 行 × {cols} 列（容纳 {n} 个窗口）
    窗口宽度：{win_w} px
    窗口高度：{win_h} px
    水平间距：{spacing} px
    垂直间距：{spacing} px
        """
        self.result_text.insert(tk.END, result_str)
        self.result_text.config(state=tk.DISABLED)

        self.apply_btn.config(state=tk.NORMAL)
        self.save_btn.config(state=tk.NORMAL)

    def apply_to_main(self):
        """仅将计算结果填入主界面的自定义输入框"""
        if self.result is None:
            return
        self.main_app.apply_calculated_layout(self.result)
        self.destroy()

    def apply_and_save(self):
        """应用计算结果到主界面，排列窗口，并保存为新的布局方案"""
        if self.result is None:
            return

        # 1. 应用尺寸到主界面
        self.main_app.apply_calculated_layout(self.result)

        # 2. 检查是否有明日之后窗口
        if gw is None:
            messagebox.showerror("错误", "未安装 pygetwindow，无法操作窗口", parent=self)
            return
        windows = [w for w in gw.getAllWindows() if "明日之后" in w.title and w.visible]
        if not windows:
            messagebox.showwarning("提示", "没有找到任何明日之后窗口，无法排列", parent=self)
            return

        # 3. 弹出方案名称输入（默认“方案x”）
        existing_names = list(self.main_app.layouts.keys())
        # 找到下一个可用的“方案x”
        scheme_index = 1
        while f"方案{scheme_index}" in existing_names:
            scheme_index += 1
        default_name = f"方案{scheme_index}"
        name = simpledialog.askstring("保存方案", "请输入方案名称：", initialvalue=default_name, parent=self)
        if not name:
            return  # 用户取消

        # 4. 执行排列（调用主界面的自定义排列方法）
        self.main_app._apply_custom_arrangement()

        # 5. 保存布局方案（使用当前窗口位置）
        if self.main_app.save_layout_as(name):
            messagebox.showinfo("成功", f"方案 '{name}' 已保存并应用", parent=self)
        else:
            messagebox.showerror("错误", "保存方案失败，请重试", parent=self)

        self.destroy()

CONFIG_PATH = os.path.join(APP_DATA_DIR, 'config.json')

class WindowLayoutManager(tk.Toplevel):
    """独立窗口布局管理器（新版），包含搜索、取消选中、布局计算器、方案管理、历史还原等"""
    def __init__(self, parent=None):
        super().__init__(parent)
        self.parent = parent
        self.title("窗口布局管理器")
        self.geometry("600x850")
        self.minsize(800, 950)
        if parent:
            self.transient(parent)
            self.grab_set()

        self.layouts = self._load_layouts()

        self.current_layout_name = tk.StringVar()
        self.force_resize_var = tk.BooleanVar(value=False)

        self.custom_width_var = tk.IntVar(value=800)
        self.custom_height_var = tk.IntVar(value=600)
        self.custom_h_spacing_var = tk.IntVar(value=20)
        self.custom_v_spacing_var = tk.IntVar(value=20)
        self.custom_direction_var = tk.StringVar(value="先水平后垂直")

        self.layout_history = []
        self.max_history = 10

        self.search_var = tk.StringVar()
        self.windows = []

        self._configure_styles()
        self._create_widgets()
        self._refresh_window_list()
        self._load_layout_list()
        disable_all_buttons_focus(self)

    # ---------- 样式配置 ----------
    def _configure_styles(self):
        style = ttk.Style()
        style.theme_use('clam')

        style.configure("Accent.TButton",
                        foreground="white",
                        background="#4a6ea9",
                        font=('Segoe UI', 9, 'bold'),
                        padding=4)
        style.map("Accent.TButton",
                  background=[('active', '#3a5a8a'), ('disabled', '#cccccc')],
                  foreground=[('disabled', '#eeeeee')])

        style.configure("Danger.TButton",
                        foreground="white",
                        background="#d32f2f",
                        font=('Segoe UI', 9, 'bold'),
                        padding=4)
        style.map("Danger.TButton",
                  background=[('active', '#b71c1c'), ('disabled', '#cccccc')],
                  foreground=[('disabled', '#eeeeee')])

        style.configure("Success.TButton",
                        foreground="white",
                        background="#2e7d32",
                        font=('Segoe UI', 9, 'bold'),
                        padding=4)
        style.map("Success.TButton",
                  background=[('active', '#1b5e20'), ('disabled', '#cccccc')],
                  foreground=[('disabled', '#eeeeee')])

    # ---------- 配置加载与保存 ----------
    def _load_layouts(self):
        if not os.path.exists(CONFIG_PATH):
            return {}
        try:
            with open(CONFIG_PATH, 'r', encoding='utf-8') as f:
                config = json.load(f)
                return config.get('window_layouts', {})
        except:
            return {}

    def _save_layouts(self):
        config = {}
        if os.path.exists(CONFIG_PATH):
            try:
                with open(CONFIG_PATH, 'r', encoding='utf-8') as f:
                    config = json.load(f)
            except:
                pass
        config['window_layouts'] = self.layouts
        try:
            with open(CONFIG_PATH, 'w', encoding='utf-8') as f:
                json.dump(config, f, indent=2, ensure_ascii=False)
        except Exception as e:
            logging.error(f"保存窗口布局配置失败: {e}")

    # ---------- 新增：保存指定名称的布局 ----------
    def save_layout_as(self, name):
        """保存当前窗口布局为指定名称，返回是否成功"""
        positions = self._get_current_window_positions()
        if not positions:
            return False
        self.layouts[name] = positions
        self._save_layouts()
        self._load_layout_list()
        return True

    # ---------- 应用计算结果 ----------
    def apply_calculated_layout(self, result):
        self.custom_width_var.set(result['win_w'])
        self.custom_height_var.set(result['win_h'])
        self.custom_h_spacing_var.set(result['h_spacing'])
        self.custom_v_spacing_var.set(result['v_spacing'])
        self.status_label.config(text=f"已应用计算布局：{result['win_w']}x{result['win_h']}，间距{result['h_spacing']}")

    # ---------- UI 构建 ----------
    def _create_widgets(self):
        main_frame = ttk.Frame(self, padding=10)
        main_frame.pack(fill=tk.BOTH, expand=True)

        # 左侧：窗口列表（带搜索栏）
        left_frame = ttk.LabelFrame(main_frame, text="明日之后窗口", padding=5)
        left_frame.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(0,5))

        # 搜索栏
        search_frame = ttk.Frame(left_frame)
        search_frame.pack(fill=tk.X, padx=2, pady=(0, 5))
        ttk.Label(search_frame, text="搜索:").pack(side=tk.LEFT)
        search_entry = ttk.Entry(search_frame, textvariable=self.search_var)
        search_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=5)
        search_entry.bind('<KeyRelease>', self._on_search_keyrelease)
        ttk.Button(search_frame, text="✕", width=2, command=self._clear_search,
                   style="Accent.TButton").pack(side=tk.RIGHT)

        self.window_listbox = tk.Listbox(left_frame, selectmode=tk.MULTIPLE, height=15)
        self.window_listbox.pack(fill=tk.BOTH, expand=True)

        # 按钮行：刷新 + 取消选中
        btn_frame = ttk.Frame(left_frame)
        btn_frame.pack(fill=tk.X, pady=5)
        ttk.Button(btn_frame, text="🔄 刷新列表", command=self._refresh_window_list,
                   style="Accent.TButton").pack(side=tk.LEFT, padx=2)
        ttk.Button(btn_frame, text="✕ 取消选中", command=self._clear_selection,
                   style="Danger.TButton").pack(side=tk.LEFT, padx=2)

        # 右侧：布局设置（带滚动条）
        right_frame = ttk.LabelFrame(main_frame, text="布局操作", padding=10)
        right_frame.pack(side=tk.RIGHT, fill=tk.Y, padx=(5,0))

        right_canvas = tk.Canvas(right_frame, borderwidth=0, highlightthickness=0)
        right_scrollbar = ttk.Scrollbar(right_frame, orient=tk.VERTICAL, command=right_canvas.yview)
        right_canvas.configure(yscrollcommand=right_scrollbar.set)
        right_canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        right_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        right_inner = ttk.Frame(right_canvas)
        right_canvas.create_window((0, 0), window=right_inner, anchor="nw")
        right_inner.bind("<Configure>", lambda e: right_canvas.configure(scrollregion=right_canvas.bbox("all")))

        # 预设布局
        ttk.Label(right_inner, text="预设布局", font=('Segoe UI', 10, 'bold')).pack(anchor=tk.W, pady=(0,5))
        preset_frame = ttk.Frame(right_inner)
        preset_frame.pack(fill=tk.X, pady=5)
        ttk.Button(preset_frame, text="2×2 网格", command=lambda: self._apply_preset_grid(2,2),
                   style="Accent.TButton").pack(side=tk.LEFT, padx=2)
        ttk.Button(preset_frame, text="3×3 网格", command=lambda: self._apply_preset_grid(3,3),
                   style="Accent.TButton").pack(side=tk.LEFT, padx=2)
        ttk.Button(preset_frame, text="水平平铺", command=self._apply_preset_horizontal,
                   style="Accent.TButton").pack(side=tk.LEFT, padx=2)
        ttk.Button(preset_frame, text="垂直平铺", command=self._apply_preset_vertical,
                   style="Accent.TButton").pack(side=tk.LEFT, padx=2)

        force_frame = ttk.Frame(right_inner)
        force_frame.pack(fill=tk.X, pady=5)
        self.force_check = ttk.Checkbutton(force_frame, text="强制调整尺寸（实验性）", variable=self.force_resize_var)
        self.force_check.pack(anchor=tk.W)

        ttk.Separator(right_inner, orient='horizontal').pack(fill=tk.X, pady=10)

        # 自定义尺寸与间距
        custom_frame = ttk.LabelFrame(right_inner, text="自定义尺寸与间距", padding=10)
        custom_frame.pack(fill=tk.X, pady=5)

        w_frame = ttk.Frame(custom_frame)
        w_frame.pack(fill=tk.X, pady=2)
        ttk.Label(w_frame, text="窗口宽度:", width=12).pack(side=tk.LEFT)
        self.custom_width_spin = ttk.Spinbox(w_frame, from_=200, to=3000, textvariable=self.custom_width_var, width=8)
        self.custom_width_spin.pack(side=tk.LEFT, padx=5)

        h_frame = ttk.Frame(custom_frame)
        h_frame.pack(fill=tk.X, pady=2)
        ttk.Label(h_frame, text="窗口高度:", width=12).pack(side=tk.LEFT)
        self.custom_height_spin = ttk.Spinbox(h_frame, from_=200, to=3000, textvariable=self.custom_height_var, width=8)
        self.custom_height_spin.pack(side=tk.LEFT, padx=5)

        hs_frame = ttk.Frame(custom_frame)
        hs_frame.pack(fill=tk.X, pady=2)
        ttk.Label(hs_frame, text="水平间距:", width=12).pack(side=tk.LEFT)
        self.custom_h_spacing_spin = ttk.Spinbox(hs_frame, from_=0, to=500, textvariable=self.custom_h_spacing_var, width=8)
        self.custom_h_spacing_spin.pack(side=tk.LEFT, padx=5)

        vs_frame = ttk.Frame(custom_frame)
        vs_frame.pack(fill=tk.X, pady=2)
        ttk.Label(vs_frame, text="垂直间距:", width=12).pack(side=tk.LEFT)
        self.custom_v_spacing_spin = ttk.Spinbox(vs_frame, from_=0, to=500, textvariable=self.custom_v_spacing_var, width=8)
        self.custom_v_spacing_spin.pack(side=tk.LEFT, padx=5)

        dir_frame = ttk.Frame(custom_frame)
        dir_frame.pack(fill=tk.X, pady=5)
        ttk.Label(dir_frame, text="排列方向:", width=12).pack(side=tk.LEFT)
        self.custom_direction_combo = ttk.Combobox(dir_frame, textvariable=self.custom_direction_var,
                                                   values=["先水平后垂直", "先垂直后水平"], state="readonly", width=15)
        self.custom_direction_combo.pack(side=tk.LEFT, padx=5)

        ttk.Button(custom_frame, text="▶ 按自定义尺寸与间距排列", command=self._apply_custom_arrangement,
                   style="Accent.TButton").pack(fill=tk.X, pady=5)

        # 布局计算器按钮
        ttk.Button(custom_frame, text="🧮 布局计算器", command=self.open_layout_calculator,
                   style="Success.TButton").pack(fill=tk.X, pady=5)

        ttk.Separator(right_inner, orient='horizontal').pack(fill=tk.X, pady=10)

        # 自定义布局方案
        ttk.Label(right_inner, text="自定义布局方案", font=('Segoe UI', 10, 'bold')).pack(anchor=tk.W, pady=(0,5))
        scheme_frame = ttk.Frame(right_inner)
        scheme_frame.pack(fill=tk.X, pady=5)
        ttk.Label(scheme_frame, text="方案名称:").pack(side=tk.LEFT)
        self.scheme_name_entry = ttk.Entry(scheme_frame)
        self.scheme_name_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=5)

        ttk.Button(right_inner, text="💾 保存当前窗口布局", command=self._save_current_layout,
                   style="Success.TButton").pack(fill=tk.X, pady=5)

        # 已保存方案下拉框（替换原来的Listbox）
        ttk.Label(right_inner, text="已保存的方案", font=('Segoe UI', 10, 'bold')).pack(anchor=tk.W, pady=(0,5))
        self.layout_combobox = ttk.Combobox(right_inner, state="readonly")
        self.layout_combobox.pack(fill=tk.X, pady=5)
        self.layout_combobox.bind('<<ComboboxSelected>>', self._on_layout_select)

        # 操作按钮（加载/删除）
        btn_row = ttk.Frame(right_inner)
        btn_row.pack(fill=tk.X, pady=5)
        ttk.Button(btn_row, text="📋 加载选中的布局", command=self._load_selected_layout,
                   style="Accent.TButton").pack(side=tk.LEFT, padx=2)
        ttk.Button(btn_row, text="🗑️ 删除选中的布局", command=self._delete_selected_layout,
                   style="Danger.TButton").pack(side=tk.LEFT, padx=2)

        ttk.Separator(right_inner, orient='horizontal').pack(fill=tk.X, pady=10)

        # 应用与还原
        ttk.Button(right_inner, text="✓ 应用当前选中布局", command=self._apply_layout,
                   style="Success.TButton").pack(fill=tk.X, pady=5)
        ttk.Button(right_inner, text="↩️ 还原上一步", command=self._undo_layout,
                   style="Accent.TButton").pack(fill=tk.X, pady=5)

        # 状态栏
        self.status_label = ttk.Label(self, text="就绪", relief=tk.SUNKEN, anchor=tk.W)
        self.status_label.pack(side=tk.BOTTOM, fill=tk.X)

    # ---------- 打开布局计算器 ----------
    def open_layout_calculator(self):
        LayoutCalculator(self, self)

    # ---------- 窗口列表与搜索 ----------
    def _refresh_window_list(self):
        if gw is None:
            self.window_listbox.delete(0, tk.END)
            self.window_listbox.insert(tk.END, "错误：未安装 pygetwindow")
            self.status_label.config(text="请安装 pygetwindow: pip install pygetwindow")
            self.windows = []
            return
        self.window_listbox.delete(0, tk.END)
        windows = [w for w in gw.getAllWindows() if "明日之后" in w.title and w.visible]
        self.windows = windows
        for win in windows:
            title = win.title
            if len(title) > 60:
                title = title[:57] + "..."
            self.window_listbox.insert(tk.END, f"{title} ({win.width}x{win.height})")
        self.status_label.config(text=f"找到 {len(windows)} 个明日之后窗口")
        self._perform_search()

    def _clear_selection(self):
        self.window_listbox.selection_clear(0, tk.END)
        self.status_label.config(text="已取消所有选中")

    def _on_search_keyrelease(self, event):
        self._perform_search()

    def _clear_search(self):
        self.search_var.set("")
        self._perform_search()

    def _perform_search(self):
        keyword = self.search_var.get().strip()
        if not keyword:
            self.window_listbox.selection_clear(0, tk.END)
            return
        keyword_lower = keyword.lower()
        for idx, win in enumerate(self.windows):
            if keyword_lower in win.title.lower():
                self.window_listbox.selection_clear(0, tk.END)
                self.window_listbox.selection_set(idx)
                self.window_listbox.activate(idx)
                self.window_listbox.see(idx)
                self.status_label.config(text=f"已跳转至匹配项: {win.title}")
                return
        self.window_listbox.selection_clear(0, tk.END)
        self.status_label.config(text="无匹配窗口")

    # ---------- 屏幕工作区 ----------
    def _get_screen_workarea(self):
        try:
            import ctypes
            user32 = ctypes.windll.user32
            rect = ctypes.wintypes.RECT()
            user32.SystemParametersInfoW(0x30, 0, ctypes.byref(rect), 0)
            return rect.left, rect.top, rect.right, rect.bottom
        except:
            try:
                import pyautogui
                w, h = pyautogui.size()
                return 0, 0, w, h
            except:
                return 0, 0, 1920, 1080

    # ---------- 窗口移动核心 ----------
    def _move_window(self, win, x, y, width, height, force=None):
        if force is None:
            force = self.force_resize_var.get()
        try:
            if win.isMinimized:
                win.restore()
        except:
            pass
        try:
            win.moveTo(x, y)
            win.resizeTo(width, height)
            return True
        except Exception as e:
            logging.debug(f"常规调整失败 {win.title}: {e}")

        if not force or not WIN32_AVAILABLE:
            return False

        try:
            hwnd = win._hWnd
            style = win32gui.GetWindowLong(hwnd, win32con.GWL_STYLE)
            style |= win32con.WS_THICKFRAME
            style &= ~win32con.WS_MAXIMIZEBOX
            style &= ~win32con.WS_MINIMIZEBOX
            win32gui.SetWindowLong(hwnd, win32con.GWL_STYLE, style)
            ex_style = win32gui.GetWindowLong(hwnd, win32con.GWL_EXSTYLE)
            ex_style &= ~win32con.WS_EX_TOOLWINDOW
            win32gui.SetWindowLong(hwnd, win32con.GWL_EXSTYLE, ex_style)
            win32gui.SetWindowPos(hwnd, None, x, y, width, height,
                                  win32con.SWP_NOZORDER | win32con.SWP_FRAMECHANGED)
            win32gui.RedrawWindow(hwnd, None, None, win32con.RDW_ERASE | win32con.RDW_INVALIDATE)
            logging.info(f"强制调整窗口 {win.title} 到 ({x},{y},{width},{height})")
            return True
        except Exception as e:
            logging.error(f"强制调整失败 {win.title}: {e}")
            return False

    # ---------- 历史快照与还原 ----------
    def _save_current_state(self, description=""):
        if gw is None:
            return
        windows = [w for w in gw.getAllWindows() if "明日之后" in w.title and w.visible]
        snapshot = []
        for win in windows:
            try:
                hwnd = win._hWnd if hasattr(win, '_hWnd') else None
                snapshot.append({
                    'hwnd': hwnd,
                    'title': win.title,
                    'x': win.left,
                    'y': win.top,
                    'width': win.width,
                    'height': win.height
                })
            except Exception as e:
                logging.warning(f"保存窗口状态失败 {win.title}: {e}")
        self.layout_history.append((snapshot, description))
        if len(self.layout_history) > self.max_history:
            self.layout_history.pop(0)

    def _apply_state(self, snapshot):
        if gw is None:
            return
        current_windows = {}
        for w in gw.getAllWindows():
            if "明日之后" in w.title and w.visible:
                if hasattr(w, '_hWnd'):
                    current_windows[w._hWnd] = w
                else:
                    current_windows[w.title] = w
        applied = 0
        for record in snapshot:
            target_win = None
            if record['hwnd'] and record['hwnd'] in current_windows:
                target_win = current_windows[record['hwnd']]
            else:
                for title, win in current_windows.items():
                    if record['title'] in title or title in record['title']:
                        target_win = win
                        break
            if target_win:
                if self._move_window(target_win, record['x'], record['y'], record['width'], record['height']):
                    applied += 1
        self.status_label.config(text=f"还原完成，成功恢复 {applied}/{len(snapshot)} 个窗口")
        if applied < len(snapshot):
            logging.warning(f"还原时 {len(snapshot)-applied} 个窗口未匹配成功")

    def _undo_layout(self):
        if len(self.layout_history) < 2:
            messagebox.showinfo("提示", "没有可以还原的上一步操作", parent=self)
            return
        self.layout_history.pop()
        prev_snapshot, desc = self.layout_history[-1]
        self._apply_state(prev_snapshot)
        self.status_label.config(text=f"已还原到「{desc}」之前的状态")

    # ---------- 预设布局 ----------
    def _apply_preset_grid(self, rows, cols):
        if gw is None:
            messagebox.showerror("错误", "未安装 pygetwindow", parent=self)
            return
        self._save_current_state(f"网格 {rows}x{cols}")
        windows = [w for w in gw.getAllWindows() if "明日之后" in w.title and w.visible]
        if not windows:
            messagebox.showinfo("提示", "没有找到任何明日之后窗口", parent=self)
            return
        max_count = rows * cols
        if len(windows) > max_count:
            if not messagebox.askyesno("窗口过多",
                f"当前有 {len(windows)} 个窗口，网格最多支持 {max_count} 个，是否只排列前 {max_count} 个？",
                parent=self):
                return
            windows = windows[:max_count]

        left, top, right, bottom = self._get_screen_workarea()
        work_width = right - left
        work_height = bottom - top
        cell_w = work_width // cols
        cell_h = work_height // rows
        success = 0
        for idx, win in enumerate(windows):
            row = idx // cols
            col = idx % cols
            x = left + col * cell_w
            y = top + row * cell_h
            if self._move_window(win, x, y, cell_w, cell_h):
                success += 1
        self.status_label.config(text=f"已应用 {success}/{len(windows)} 个窗口的网格布局 ({rows}x{cols})")

    def _apply_preset_horizontal(self):
        if gw is None:
            messagebox.showerror("错误", "未安装 pygetwindow", parent=self)
            return
        self._save_current_state("水平平铺")
        windows = [w for w in gw.getAllWindows() if "明日之后" in w.title and w.visible]
        if not windows:
            messagebox.showinfo("提示", "没有找到任何明日之后窗口", parent=self)
            return
        left, top, right, bottom = self._get_screen_workarea()
        total_width = right - left
        total_height = bottom - top
        n = len(windows)
        width_per = total_width // n
        success = 0
        for idx, win in enumerate(windows):
            x = left + idx * width_per
            y = top
            if self._move_window(win, x, y, width_per, total_height):
                success += 1
        self.status_label.config(text=f"已应用水平平铺 ({success}/{n}个窗口)")

    def _apply_preset_vertical(self):
        if gw is None:
            messagebox.showerror("错误", "未安装 pygetwindow", parent=self)
            return
        self._save_current_state("垂直平铺")
        windows = [w for w in gw.getAllWindows() if "明日之后" in w.title and w.visible]
        if not windows:
            messagebox.showinfo("提示", "没有找到任何明日之后窗口", parent=self)
            return
        left, top, right, bottom = self._get_screen_workarea()
        total_width = right - left
        total_height = bottom - top
        n = len(windows)
        height_per = total_height // n
        success = 0
        for idx, win in enumerate(windows):
            x = left
            y = top + idx * height_per
            if self._move_window(win, x, y, total_width, height_per):
                success += 1
        self.status_label.config(text=f"已应用垂直平铺 ({success}/{n}个窗口)")

    # ---------- 自定义排列 ----------
    def _apply_custom_arrangement(self):
        if gw is None:
            messagebox.showerror("错误", "未安装 pygetwindow", parent=self)
            return
        self._save_current_state("自定义尺寸排列")
        windows = [w for w in gw.getAllWindows() if "明日之后" in w.title and w.visible]
        if not windows:
            messagebox.showinfo("提示", "没有找到任何明日之后窗口", parent=self)
            return

        target_w = self.custom_width_var.get()
        target_h = self.custom_height_var.get()
        h_spacing = self.custom_h_spacing_var.get()
        v_spacing = self.custom_v_spacing_var.get()
        direction = self.custom_direction_var.get()

        if target_w <= 0 or target_h <= 0:
            messagebox.showerror("错误", "窗口宽度和高度必须大于0", parent=self)
            return

        left, top, right, bottom = self._get_screen_workarea()
        work_width = right - left
        work_height = bottom - top

        cols = max(1, (work_width + h_spacing) // (target_w + h_spacing))
        rows = max(1, (work_height + v_spacing) // (target_h + v_spacing))
        max_windows = cols * rows

        if len(windows) > max_windows:
            if not messagebox.askyesno("窗口过多",
                f"根据当前屏幕和设置的尺寸，最多只能排列 {max_windows} 个窗口（{cols}列×{rows}行）。\n"
                f"当前有 {len(windows)} 个窗口，是否只排列前 {max_windows} 个？",
                parent=self):
                return
            windows = windows[:max_windows]

        success = 0
        if direction == "先水平后垂直":
            for idx, win in enumerate(windows):
                col = idx % cols
                row = idx // cols
                x = left + col * (target_w + h_spacing)
                y = top + row * (target_h + v_spacing)
                if x + target_w > right:
                    x = right - target_w
                if y + target_h > bottom:
                    y = bottom - target_h
                if self._move_window(win, x, y, target_w, target_h):
                    success += 1
        else:  # 先垂直后水平
            for idx, win in enumerate(windows):
                row = idx % rows
                col = idx // rows
                x = left + col * (target_w + h_spacing)
                y = top + row * (target_h + v_spacing)
                if x + target_w > right:
                    x = right - target_w
                if y + target_h > bottom:
                    y = bottom - target_h
                if self._move_window(win, x, y, target_w, target_h):
                    success += 1

        self.status_label.config(text=f"自定义排列完成，成功 {success}/{len(windows)} 个窗口")

    # ---------- 自定义布局方案管理 ----------
    def _get_current_window_positions(self):
        if gw is None:
            return []
        windows = [w for w in gw.getAllWindows() if "明日之后" in w.title and w.visible]
        positions = []
        for win in windows:
            positions.append({
                'title': win.title,
                'x': win.left,
                'y': win.top,
                'width': win.width,
                'height': win.height
            })
        return positions

    def _save_current_layout(self):
        name = self.scheme_name_entry.get().strip()
        if not name:
            messagebox.showwarning("提示", "请输入方案名称", parent=self)
            return
        if name in self.layouts:
            if not messagebox.askyesno("覆盖方案", f"方案 '{name}' 已存在，是否覆盖？", parent=self):
                return
        positions = self._get_current_window_positions()
        if not positions:
            messagebox.showwarning("提示", "没有找到任何明日之后窗口", parent=self)
            return
        self.layouts[name] = positions
        self._save_layouts()
        self._load_layout_list()
        # 设置下拉框当前值为刚保存的名称
        self.layout_combobox.set(name)
        self.current_layout_name.set(name)
        self.status_label.config(text=f"已保存布局方案 '{name}'，包含 {len(positions)} 个窗口")

    def _load_layout_list(self):
        # 更新下拉框选项
        names = sorted(self.layouts.keys())
        self.layout_combobox['values'] = names
        # 如果当前选中的名称还在列表中，保留选中
        current = self.current_layout_name.get()
        if current in names:
            self.layout_combobox.set(current)
        elif names:
            # 否则默认选中第一个
            self.layout_combobox.set(names[0])
            self.current_layout_name.set(names[0])
        else:
            self.layout_combobox.set('')
            self.current_layout_name.set('')

    def _on_layout_select(self, event):
        """下拉框选择事件"""
        selected = self.layout_combobox.get()
        if selected:
            self.current_layout_name.set(selected)
            self.scheme_name_entry.delete(0, tk.END)
            self.scheme_name_entry.insert(0, selected)
            self.status_label.config(text=f"已选中方案 '{selected}'，点击「加载」或「应用」生效")

    def _load_selected_layout(self):
        """加载选中的方案到当前窗口布局（不自动应用）"""
        selected = self.layout_combobox.get()
        if not selected:
            messagebox.showwarning("提示", "请先选择一个方案", parent=self)
            return
        self.scheme_name_entry.delete(0, tk.END)
        self.scheme_name_entry.insert(0, selected)
        self.status_label.config(text=f"已选中方案 '{selected}'，点击「应用」生效")

    def _delete_selected_layout(self):
        selected = self.layout_combobox.get()
        if not selected:
            messagebox.showwarning("提示", "请先选择一个方案", parent=self)
            return
        if messagebox.askyesno("删除方案", f"确定要删除布局方案 '{selected}' 吗？", parent=self):
            del self.layouts[selected]
            self._save_layouts()
            self._load_layout_list()
            if self.layout_combobox.get() == selected:  # 如果删除的是当前选中的，清空
                self.layout_combobox.set('')
                self.current_layout_name.set('')
            self.status_label.config(text=f"已删除方案 '{selected}'")

    def _apply_layout(self):
        selected = self.layout_combobox.get()
        if not selected:
            messagebox.showwarning("提示", "请先选择一个布局方案", parent=self)
            return
        positions = self.layouts.get(selected, [])
        if not positions:
            messagebox.showerror("错误", f"方案 '{selected}' 没有有效数据", parent=self)
            return

        self._save_current_state(f"加载方案「{selected}」")
        if gw is None:
            messagebox.showerror("错误", "未安装 pygetwindow", parent=self)
            return
        current_windows = {w.title: w for w in gw.getAllWindows() if "明日之后" in w.title}
        applied = 0
        for pos in positions:
            title = pos['title']
            matched_win = None
            if title in current_windows:
                matched_win = current_windows[title]
            else:
                for cur_title, cur_win in current_windows.items():
                    if pos['title'] in cur_title or cur_title in pos['title']:
                        matched_win = cur_win
                        break
            if matched_win:
                if self._move_window(matched_win, pos['x'], pos['y'], pos['width'], pos['height']):
                    applied += 1
        self.status_label.config(text=f"已应用布局 '{selected}'，成功调整 {applied}/{len(positions)} 个窗口")


# 副本日历窗口
class DungeonCalendarWindow(tk.Toplevel):
    def __init__(self, parent, update_main_callback=None):
        super().__init__(parent)
        self.parent = parent
        self.update_main_callback = update_main_callback  # 配置更新后回调主界面刷新
        self.title("副本轮换日历 · ")
        self.geometry("950x750")
        self.minsize(850, 650)
        self.configure(bg="#fef9e8")

        # 每日副本数据
        self.dungeon_list = []
        self.base_date = datetime.date(2026, 6, 1)

        # 周本数据（默认值，会被云端覆盖）
        self.weekly_boss_list = ["迷失乐园", "修道院", "鸳鸯鬼戏", "英雄公园", "深渊禁区", "供电厂"]
        self.weekly_base_date = datetime.date(2026, 5, 31)
        self.weekly_duration_days = 21

        # 联盟数据
        self.alliance_list = ["荒寂戈壁", "遗迹岛屿", "祸起蛛巢"]
        self.alliance_base_date = datetime.date(2026, 5, 10)
        self.alliance_duration_days = 28

        self.selected_markers = []
        self.current_year = 2026
        self.current_month = 6
        self.loading = False

        self._create_widgets()
        self.reload_config()

    def _create_widgets(self):
        # 顶部导航栏
        nav_frame = tk.Frame(self, bg="#2c3e2f", height=70)
        nav_frame.pack(fill="x", pady=(0, 0))

        title_label = tk.Label(nav_frame, text="📅 副本轮换日历 ·",
                               font=("微软雅黑", 16, "bold"), fg="#ffefcf", bg="#2c3e2f")
        title_label.pack(side="left", padx=20, pady=15)

        nav_controls = tk.Frame(nav_frame, bg="#2c3e2f")
        nav_controls.pack(side="right", padx=20)
        self.prev_btn = tk.Button(nav_controls, text="◀", command=self.prev_month,
                                  font=("Segoe UI", 12), bg="#ecd67a", width=3)
        self.prev_btn.pack(side="left", padx=3)
        self.month_label = tk.Label(nav_controls, text="", font=("微软雅黑", 14, "bold"),
                                    fg="#ffefcf", bg="#2c3e2f", width=12)
        self.month_label.pack(side="left", padx=10)
        self.next_btn = tk.Button(nav_controls, text="▶", command=self.next_month,
                                  font=("Segoe UI", 12), bg="#ecd67a", width=3)
        self.next_btn.pack(side="left", padx=3)
        self.today_btn = tk.Button(nav_controls, text="🗓️ 今日", command=self.go_today,
                                   font=("微软雅黑", 10), bg="#b87c2e", fg="white", padx=12)
        self.today_btn.pack(side="left", padx=10)

        # 状态栏 + 操作栏
        info_frame = tk.Frame(self, bg="#fff5e4", height=45)
        info_frame.pack(fill="x")
        self.source_label = tk.Label(info_frame, text="📡 配置源：加载中...",
                                     font=("微软雅黑", 9), bg="#fff5e4", fg="#8b764c")
        self.source_label.pack(side="left", padx=15, pady=8)

        btn_frame = tk.Frame(info_frame, bg="#fff5e4")
        btn_frame.pack(side="right", padx=10)
        self.marker_btn = tk.Button(btn_frame, text="🏷️ 标记副本 (多选)", command=self.open_marker_window,
                                    bg="#4f7a3f", fg="white", font=("微软雅黑", 9))
        self.marker_btn.pack(side="left", padx=5)
        self.clear_btn = tk.Button(btn_frame, text="🗑️ 清除所有标记", command=self.clear_all_markers,
                                   bg="#e2d5ba", font=("微软雅黑", 9))
        self.clear_btn.pack(side="left", padx=5)
        self.reload_btn = tk.Button(btn_frame, text="🔄 重新拉取配置", command=self.reload_config,
                                    bg="#f0e9d6", font=("微软雅黑", 9))
        self.reload_btn.pack(side="left", padx=5)

        # 星期栏（周日居左）
        weekday_frame = tk.Frame(self, bg="#f3ebd2")
        weekday_frame.pack(fill="x", padx=20, pady=(10, 5))
        weekdays = ["周日", "周一", "周二", "周三", "周四", "周五", "周六"]
        for i, wd in enumerate(weekdays):
            label = tk.Label(weekday_frame, text=wd, width=10, font=("微软雅黑", 11, "bold"),
                             bg="#f3ebd2", fg="#6b4c2c")
            label.grid(row=0, column=i, sticky="nsew", padx=2)
            weekday_frame.columnconfigure(i, weight=1)

        # 日历容器
        self.calendar_frame = tk.Frame(self, bg="#fef9e8")
        self.calendar_frame.pack(fill="both", expand=True, padx=20, pady=10)

        footer = tk.Label(self, text="✅ 每日副本 + 周本(3周轮换) + 联盟(4周轮换) | 均由 | 多选标记高亮",
                          font=("微软雅黑", 8), bg="#e5d9bd", fg="#3a2c1b", height=2)
        footer.pack(fill="x", side="bottom")

    # ------------------------- 轮换计算函数 -------------------------
    def get_weekly_boss_for_date(self, target_date):
        if not self.weekly_boss_list:
            return ""
        delta = (target_date - self.weekly_base_date).days
        n = len(self.weekly_boss_list)
        idx = (delta // self.weekly_duration_days) % n
        idx = (idx + n) % n
        return self.weekly_boss_list[idx]

    def get_alliance_for_date(self, target_date):
        if not self.alliance_list:
            return ""
        delta = (target_date - self.alliance_base_date).days
        n = len(self.alliance_list)
        idx = (delta // self.alliance_duration_days) % n
        idx = (idx + n) % n
        return self.alliance_list[idx]

    def get_dungeon_index(self, target_date):
        if not self.dungeon_list:
            return -1
        delta = (target_date - self.base_date).days
        idx = delta % len(self.dungeon_list)
        return idx

    # ------------------------- 日历渲染 -------------------------
    def render_calendar(self):
        for widget in self.calendar_frame.winfo_children():
            widget.destroy()

        if not self.dungeon_list:
            empty_label = tk.Label(self.calendar_frame, text="正在加载配置或配置为空，请稍后或点击「重新拉取配置」",
                                   font=("微软雅黑", 12), bg="#fef9e8", fg="#aa8866")
            empty_label.pack(expand=True)
            return

        first_day = datetime.date(self.current_year, self.current_month, 1)
        if self.current_month == 12:
            last_day = datetime.date(self.current_year, 12, 31)
        else:
            last_day = datetime.date(self.current_year, self.current_month + 1, 1) - datetime.timedelta(days=1)
        days_in_month = last_day.day
        today = get_beijing_today()

        first_weekday = (first_day.weekday() + 1) % 7  # 0=周日

        row = 0
        col = first_weekday
        for day in range(1, days_in_month + 1):
            cur_date = datetime.date(self.current_year, self.current_month, day)
            dungeon_idx = self.get_dungeon_index(cur_date)
            dungeon_name = self.dungeon_list[dungeon_idx] if dungeon_idx != -1 else "?"
            weekly_name = self.get_weekly_boss_for_date(cur_date)
            alliance_name = self.get_alliance_for_date(cur_date)

            cell = tk.Frame(self.calendar_frame, bg="#fffbf0", relief="ridge", bd=1, highlightthickness=1)
            cell.grid(row=row, column=col, padx=4, pady=4, sticky="nsew")
            self.calendar_frame.columnconfigure(col, weight=1)
            self.calendar_frame.rowconfigure(row, weight=1)

            # 日期标签
            day_label = tk.Label(cell, text=str(day), font=("微软雅黑", 12, "bold"),
                                 bg="#fffbf0", fg="#4e3a22", anchor="e")
            day_label.pack(fill="x", padx=6, pady=(6, 2))

            # 每日副本标签
            dungeon_label = tk.Label(cell, text=dungeon_name, font=("微软雅黑", 8),
                                     bg="#f5e5cf", fg="#4c3518", relief="flat", padx=4, pady=2)
            dungeon_label.pack(fill="x", padx=6, pady=(0, 2))

            # 周本标签
            weekly_label = None
            if weekly_name:
                weekly_label = tk.Label(cell, text=f"周本：{weekly_name}", font=("微软雅黑", 7),
                                        bg="#fffbf0", fg="#7a5a3a", relief="flat", padx=4, pady=1)
                weekly_label.pack(fill="x", padx=6, pady=(0, 1))

            # 联盟标签
            alliance_label = None
            if alliance_name:
                alliance_label = tk.Label(cell, text=f"联盟：{alliance_name}", font=("微软雅黑", 7),
                                          bg="#fffbf0", fg="#9b6e4e", relief="flat", padx=4, pady=1)
                alliance_label.pack(fill="x", padx=6, pady=(0, 4))

            # 默认背景色
            default_bg = "#fffbf0"
            default_dungeon_bg = "#f5e5cf"

            cell.configure(bg=default_bg, highlightbackground="#f3e5c9", highlightthickness=1)
            day_label.configure(bg=default_bg)
            dungeon_label.configure(bg=default_dungeon_bg)
            if weekly_label:
                weekly_label.configure(bg=default_bg)
            if alliance_label:
                alliance_label.configure(bg=default_bg)

            # 今日高亮（优先级低于标记）
            if cur_date == today:
                today_bg = "#ffefbf"
                cell.configure(bg=today_bg, highlightbackground="#e5a137", highlightthickness=2)
                day_label.configure(bg=today_bg)
                dungeon_label.configure(bg=today_bg)
                if weekly_label:
                    weekly_label.configure(bg=today_bg)
                if alliance_label:
                    alliance_label.configure(bg=today_bg)

            # 标记高亮（覆盖今日或默认）
            if dungeon_idx != -1 and self.selected_markers and self.selected_markers[dungeon_idx]:
                marker_color = MARKER_COLORS[dungeon_idx % len(MARKER_COLORS)]
                cell.configure(bg=marker_color, highlightbackground="#7bb85a", highlightthickness=2)
                day_label.configure(bg=marker_color)
                dungeon_label.configure(bg=marker_color)
                if weekly_label:
                    weekly_label.configure(bg=marker_color)
                if alliance_label:
                    alliance_label.configure(bg=marker_color)

            cell.grid_propagate(False)
            cell.configure(width=110, height=105)

            col += 1
            if col > 6:
                col = 0
                row += 1

        self.month_label.config(text=f"{self.current_year}年{self.current_month}月")

    # ------------------------- 月份控制 -------------------------
    def prev_month(self):
        if self.loading:
            return
        if self.current_month == 1:
            self.current_year -= 1
            self.current_month = 12
        else:
            self.current_month -= 1
        self.render_calendar()

    def next_month(self):
        if self.loading:
            return
        if self.current_month == 12:
            self.current_year += 1
            self.current_month = 1
        else:
            self.current_month += 1
        self.render_calendar()

    def go_today(self):
        if self.loading:
            return
        today = get_beijing_today()
        self.current_year = today.year
        self.current_month = today.month
        self.render_calendar()

    # ------------------------- 标记管理 -------------------------
    def open_marker_window(self):
        if not self.dungeon_list:
            messagebox.showinfo("提示", "副本列表尚未加载，请稍后重试")
            return

        original_markers = self.selected_markers.copy()

        win = tk.Toplevel(self)
        win.title("多选标记副本 - 实时预览")
        win.geometry("500x500")
        win.configure(bg="#fffcf0")
        win.transient(self)
        win.grab_set()

        win.grid_rowconfigure(0, weight=0)
        win.grid_rowconfigure(1, weight=1)
        win.grid_rowconfigure(2, weight=0)
        win.grid_columnconfigure(0, weight=1)

        info_label = tk.Label(win, text="勾选需要高亮的副本，点击「确认标记」预览，完成后点击「确认并关闭」",
                              font=("微软雅黑", 9), bg="#fffcf0", fg="#7a5a3a", wraplength=460)
        info_label.grid(row=0, column=0, pady=(10, 5), padx=10, sticky="ew")

        canvas_frame = tk.Frame(win, bg="#fffcf0")
        canvas_frame.grid(row=1, column=0, sticky="nsew", padx=10, pady=5)
        canvas_frame.grid_rowconfigure(0, weight=1)
        canvas_frame.grid_columnconfigure(0, weight=1)

        canvas = tk.Canvas(canvas_frame, bg="#fffcf0", highlightthickness=0)
        scrollbar = tk.Scrollbar(canvas_frame, orient="vertical", command=canvas.yview)
        scrollable_frame = tk.Frame(canvas, bg="#fffcf0")
        scrollable_frame.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=scrollable_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)

        canvas.grid(row=0, column=0, sticky="nsew")
        scrollbar.grid(row=0, column=1, sticky="ns")

        vars = []
        for idx, name in enumerate(self.dungeon_list):
            var = tk.BooleanVar(value=self.selected_markers[idx] if idx < len(self.selected_markers) else False)
            vars.append(var)
            cb = tk.Checkbutton(scrollable_frame, text=name, variable=var,
                                font=("微软雅黑", 10), bg="#fffcf0", anchor="w")
            cb.pack(fill="x", padx=10, pady=3)

        btn_frame = tk.Frame(win, bg="#fffcf0", height=50)
        btn_frame.grid(row=2, column=0, sticky="ew", pady=15, padx=20)
        btn_frame.grid_propagate(False)

        tk.Button(btn_frame, text="全不选", command=lambda: self._clear_all_checkboxes(vars, info_label),
                  bg="#e2d5ba", font=("微软雅黑", 9), width=10).pack(side="left", padx=5)

        right_btns = tk.Frame(btn_frame, bg="#fffcf0")
        right_btns.pack(side="right")

        tk.Button(right_btns, text="✅ 确认标记 (预览)",
                  command=lambda: self._apply_preview(vars, info_label),
                  bg="#6a9c5a", fg="white", font=("微软雅黑", 9), width=14).pack(side="left", padx=5)

        tk.Button(right_btns, text="💾 确认并关闭",
                  command=lambda: self._confirm_and_close(win, vars),
                  bg="#4f7a3f", fg="white", font=("微软雅黑", 9), width=12).pack(side="left", padx=5)

        tk.Button(right_btns, text="取消",
                  command=lambda: self._cancel_markers(win, original_markers),
                  bg="#c9b68b", font=("微软雅黑", 9), width=8).pack(side="left", padx=5)

    def _clear_all_checkboxes(self, vars, info_label):
        for var in vars:
            var.set(False)
        info_label.config(text="已全不选，点击「确认标记」后生效", fg="#b87c2e")
        self.after(1500, lambda: info_label.config(text="勾选需要高亮的副本，点击「确认标记」预览，完成后点击「确认并关闭」", fg="#7a5a3a"))

    def _apply_preview(self, vars, info_label):
        for idx, var in enumerate(vars):
            if idx < len(self.selected_markers):
                self.selected_markers[idx] = var.get()
        self.render_calendar()
        info_label.config(text="✅ 已应用标记高亮，可继续调整", fg="#4f7a3f")
        self.after(1500, lambda: info_label.config(text="勾选需要高亮的副本，点击「确认标记」预览，完成后点击「确认并关闭」", fg="#7a5a3a"))

    def _confirm_and_close(self, win, vars):
        for idx, var in enumerate(vars):
            if idx < len(self.selected_markers):
                self.selected_markers[idx] = var.get()
        self.render_calendar()
        win.destroy()

    def _cancel_markers(self, win, original_markers):
        for i in range(len(original_markers)):
            if i < len(self.selected_markers):
                self.selected_markers[i] = original_markers[i]
        self.render_calendar()
        win.destroy()

    def clear_all_markers(self):
        for i in range(len(self.selected_markers)):
            self.selected_markers[i] = False
        self.render_calendar()
        messagebox.showinfo("提示", "所有标记已清除")

    # ------------------------- 配置加载 -------------------------
    def reload_config(self):
        if self.loading:
            return
        self.loading = True
        self.source_label.config(text="📡 正在从 Gitee 拉取配置...", fg="#b87e2e")
        self.marker_btn.config(state="disabled")
        self.clear_btn.config(state="disabled")
        self.reload_btn.config(state="disabled")

        def fetch_task():
            success = self._fetch_config_sync()
            self.after(0, lambda: self._on_config_loaded(success))

        threading.Thread(target=fetch_task, daemon=True).start()

    def _fetch_config_sync(self):
        try:
            import requests
            resp = requests.get(DUNGEON_CONFIG_URL, timeout=8, headers={"User-Agent": "Mozilla/5.0"})
            if resp.status_code != 200:
                return False
            data = resp.json()

            # 1) 解析每日副本
            if "dungeonSequence" in data and isinstance(data["dungeonSequence"], list):
                new_list = data["dungeonSequence"]
                if new_list:
                    self.dungeon_list = new_list
                else:
                    return False
                if "baseDate" in data:
                    try:
                        self.base_date = datetime.datetime.strptime(data["baseDate"], "%Y-%m-%d").date()
                    except:
                        pass
            else:
                return False

            # 2) 解析周本配置
            if "weeklySequence" in data and isinstance(data["weeklySequence"], list) and data["weeklySequence"]:
                self.weekly_boss_list = data["weeklySequence"]
            if "weeklyBaseDate" in data:
                try:
                    self.weekly_base_date = datetime.datetime.strptime(data["weeklyBaseDate"], "%Y-%m-%d").date()
                except:
                    pass
            if "weeklyDurationDays" in data:
                try:
                    self.weekly_duration_days = int(data["weeklyDurationDays"])
                except:
                    pass

            # 3) 解析联盟配置
            if "allianceSequence" in data and isinstance(data["allianceSequence"], list) and data["allianceSequence"]:
                self.alliance_list = data["allianceSequence"]
            if "allianceBaseDate" in data:
                try:
                    self.alliance_base_date = datetime.datetime.strptime(data["allianceBaseDate"], "%Y-%m-%d").date()
                except:
                    pass
            if "allianceDurationDays" in data:
                try:
                    self.alliance_duration_days = int(data["allianceDurationDays"])
                except:
                    pass

            return True
        except Exception as e:
            logging.error(f"拉取配置失败: {e}")
            return False

    def _on_config_loaded(self, success):
        self.loading = False
        self.marker_btn.config(state="normal")
        self.clear_btn.config(state="normal")
        self.reload_btn.config(state="normal")
        if success:
            self.selected_markers = [False] * len(self.dungeon_list)
            self.source_label.config(text=f"✅ 配置源：Gitee | 每日副本 {len(self.dungeon_list)} 个 | 周本+联盟云端控制", fg="#4f7a3f")
            # 通知主界面刷新顶部信息
            if self.update_main_callback:
                self.update_main_callback()
        else:
            self.source_label.config(text="⚠️ 配置加载失败，使用本地默认副本/周本/联盟配置", fg="#b85c00")
            if not self.dungeon_list:
                self.dungeon_list = ["默认副本1", "默认副本2"]
                self.selected_markers = [False] * len(self.dungeon_list)

        # ====== 新增：自动跳转到今日 ======
        today = get_beijing_today()
        self.current_year = today.year
        self.current_month = today.month
        self.render_calendar()
    

# ------------------------ 设置面板（内嵌于主界面，含“唤出主窗口”快捷键，修正布局） ------------------------
class SettingsPanel(ttk.Frame):
    def __init__(self, parent, main_interface):
        super().__init__(parent)
        self.master = main_interface
        self.parent = parent

        # 读取当前设置
        self.autostart_var = tk.BooleanVar(value=self.master.is_autostart_enabled())
        self.autostart_prompt_var = tk.BooleanVar(value=self.master.settings.get("autostart_show_prompt", True))
        self.confirm_on_close_var = tk.BooleanVar(value=self.master.settings.get("confirm_on_close", True))
        self.default_close_action_var = tk.StringVar(value=self.master.settings.get("default_close_action", "minimize"))
        self.hide_console_var = tk.BooleanVar(value=self.master.settings.get("hide_console", False))
        self.auto_check_update_var = tk.BooleanVar(value=self.master.settings.get("auto_check_update", True))

        # ---- 关键修改：所有设置变更自动保存 ----
        self.autostart_var.trace('w', lambda *args: self._save())
        self.autostart_prompt_var.trace('w', lambda *args: self._save())
        self.confirm_on_close_var.trace('w', lambda *args: self._save())
        self.default_close_action_var.trace('w', lambda *args: self._save())
        self.hide_console_var.trace('w', lambda *args: self._save())
        self.auto_check_update_var.trace('w', lambda *args: self._save())

        # 保存原始快捷键（用于取消操作）
        self._original_hotkeys = dict(self.master.hotkey_manager.hotkeys)

        # 捕获状态标志
        self._capture_active = False
        self._capture_window = None

        self._create_widgets()
        self._update_toggle_console_button_state()
        disable_all_buttons_focus(self)

    def _create_widgets(self):
        # 主容器：三行两列（顶部按钮行、中间左右列、底部三列）
        main_frame = ttk.Frame(self, padding=20)
        main_frame.pack(fill=tk.BOTH, expand=True)
        main_frame.columnconfigure(0, weight=1)
        main_frame.columnconfigure(1, weight=1)
        main_frame.rowconfigure(0, weight=0)      # 顶部按钮行
        main_frame.rowconfigure(1, weight=1)      # 中间内容行
        main_frame.rowconfigure(2, weight=0)      # 底部区域

        # ========== 顶部按钮行（鸣谢 + 游戏下载） ==========
        top_btn_frame = ttk.Frame(main_frame)
        top_btn_frame.grid(row=0, column=0, columnspan=2, sticky="w", pady=(0, 10))

        # 鸣谢按钮
        thanks_btn = ttk.Button(top_btn_frame, text="🙏 鸣谢", command=self.master.open_acknowledgement,
                                style="Thanks.TButton")
        thanks_btn.pack(side=tk.LEFT, padx=2)

        # 游戏下载按钮（恢复）
        game_btn = ttk.Button(top_btn_frame, text="🎮 游戏下载", command=self.master.open_game_download_dialog,
                            style="Accent.TButton")
        game_btn.pack(side=tk.LEFT, padx=2)

        # ========== 中间行：左侧（自启动 + 关闭行为） ==========
        left_frame = ttk.Frame(main_frame)
        left_frame.grid(row=1, column=0, sticky="nsew", padx=(0, 10))
        left_frame.columnconfigure(0, weight=1)

        # ---- 开机自启动 ----
        autostart_frame = ttk.LabelFrame(left_frame, text="开机自启动", padding=10)
        autostart_frame.pack(fill=tk.X, pady=2)
        self.autostart_cb = ttk.Checkbutton(
            autostart_frame, text="开启开机自启动", variable=self.autostart_var,
            command=self._on_autostart_toggle
        )
        self.autostart_cb.pack(anchor=tk.W, pady=5)

        self.prompt_frame = ttk.Frame(autostart_frame)
        self.prompt_frame.pack(anchor=tk.W, padx=20, pady=5)
        self.prompt_cb = ttk.Checkbutton(
            self.prompt_frame, text="自启动操作时显示提示消息", variable=self.autostart_prompt_var
        )
        self.prompt_cb.pack(anchor=tk.W)

        # ---- 关闭窗口行为 ----
        self.close_frame = ttk.LabelFrame(left_frame, text="关闭窗口行为", padding=10)
        self.close_frame.pack(fill=tk.X, pady=2)
        self.confirm_cb = ttk.Checkbutton(
            self.close_frame, text="关闭窗口时询问", variable=self.confirm_on_close_var,
            command=self._on_confirm_toggle
        )
        self.confirm_cb.pack(anchor=tk.W, pady=5)

        self.action_frame = ttk.Frame(self.close_frame)
        self.action_frame.pack(anchor=tk.W, padx=20, pady=5)
        self.minimize_rb = ttk.Radiobutton(
            self.action_frame, text="最小化到系统托盘", variable=self.default_close_action_var,
            value="minimize", state=tk.DISABLED
        )
        self.minimize_rb.pack(anchor=tk.W)
        self.exit_rb = ttk.Radiobutton(
            self.action_frame, text="退出程序", variable=self.default_close_action_var,
            value="exit", state=tk.DISABLED
        )
        self.exit_rb.pack(anchor=tk.W)

        self._update_action_frame_state()
        self._update_prompt_state()

        # ========== 中间行：右侧（快捷键设置） ==========
        right_frame = ttk.Frame(main_frame)
        right_frame.grid(row=1, column=1, sticky="nsew", padx=(10, 0))
        right_frame.columnconfigure(0, weight=1)
        right_frame.rowconfigure(0, weight=1)

        hotkey_frame = ttk.LabelFrame(right_frame, text="快捷键设置", padding=10)
        hotkey_frame.grid(row=0, column=0, sticky="nsew")
        for i in range(5):   # 5个快捷键条目
            hotkey_frame.rowconfigure(i, weight=1)
        hotkey_frame.rowconfigure(5, weight=0)  # 按钮行
        hotkey_frame.columnconfigure(0, weight=1)

        self.hotkey_entries = {}
        actions = [
            ("gold", "获取金条数据"),
            ("weekly", "获取周积分数据"),
            ("import", "导入角色"),
            ("layout", "打开窗口排布"),
            ("show_window", "唤出主窗口")
        ]
        for idx, (action, label) in enumerate(actions):
            row = ttk.Frame(hotkey_frame)
            row.grid(row=idx, column=0, sticky="ew", padx=5, pady=2)
            row.columnconfigure(1, weight=1)
            ttk.Label(row, text=label, width=15).grid(row=0, column=0, sticky="w")
            entry = ttk.Entry(row, width=18, state="readonly")
            entry.grid(row=0, column=1, sticky="ew", padx=5)
            current = self.master.hotkey_manager.hotkeys.get(action, "")
            entry.config(state="normal")
            entry.delete(0, tk.END)
            entry.insert(0, current)
            entry.config(state="readonly")
            self.hotkey_entries[action] = entry
            capture_btn = ttk.Button(row, text="捕获", command=lambda a=action: self.capture_hotkey(a))
            capture_btn.grid(row=0, column=2, padx=5)

        # ---- 快捷键操作按钮（保留“保存快捷键”“取消更改”“清空所有”） ----
        btn_row = ttk.Frame(hotkey_frame)
        btn_row.grid(row=5, column=0, pady=5, sticky="ew")
        btn_row.columnconfigure(0, weight=1)
        btn_row.columnconfigure(1, weight=1)
        btn_row.columnconfigure(2, weight=1)

        ttk.Button(btn_row, text="💾 保存快捷键", command=self._save_hotkeys_only).grid(row=0, column=0, padx=5, sticky="ew")
        ttk.Button(btn_row, text="↩️ 取消更改", command=self._cancel_hotkey_changes).grid(row=0, column=1, padx=5, sticky="ew")
        ttk.Button(btn_row, text="🗑️ 清空所有", command=self.clear_all_hotkeys).grid(row=0, column=2, padx=5, sticky="ew")

        # ========== 底部区域：控制台、检查更新、数据迁移（三列并排） ==========
        bottom_frame = ttk.Frame(main_frame)
        bottom_frame.grid(row=2, column=0, columnspan=2, sticky="ew", pady=10)
        bottom_frame.columnconfigure(0, weight=1)
        bottom_frame.columnconfigure(1, weight=1)
        bottom_frame.columnconfigure(2, weight=1)

        # ---- 控制台 ----
        console_frame = ttk.LabelFrame(bottom_frame, text="控制台", padding=10)
        console_frame.grid(row=0, column=0, sticky="nsew", padx=(0, 5))
        console_frame.columnconfigure(0, weight=1)
        self.hide_console_cb = ttk.Checkbutton(
            console_frame, text="启动后自动隐藏", variable=self.hide_console_var
        )
        self.hide_console_cb.pack(anchor=tk.W, pady=5)
        self.toggle_console_btn = ttk.Button(
            console_frame, text="", command=self._toggle_console_visibility,
            style="Accent.TButton"
        )
        self.toggle_console_btn.pack(fill=tk.X, pady=5)

        # ---- 检查更新 ----
        update_frame = ttk.LabelFrame(bottom_frame, text="检查更新", padding=10)
        update_frame.grid(row=0, column=1, sticky="nsew", padx=5)
        update_frame.columnconfigure(0, weight=1)
        check_update_btn = ttk.Button(
            update_frame, text="🔍 立即检查更新", command=self._manual_check_update,
            style="Accent.TButton"
        )
        check_update_btn.pack(fill=tk.X, pady=5)
        self.auto_check_cb = ttk.Checkbutton(
            update_frame, text="启动时自动检查更新", variable=self.auto_check_update_var
        )
        self.auto_check_cb.pack(anchor=tk.W, pady=5)

        # ---- 数据迁移 ----
        migrate_frame = ttk.LabelFrame(bottom_frame, text="数据迁移", padding=10)
        migrate_frame.grid(row=0, column=2, sticky="nsew", padx=(5, 0))
        migrate_frame.columnconfigure(0, weight=1)
        ttk.Button(migrate_frame, text="📤 导出数据", command=self.master.export_data,
                   style="Accent.TButton").pack(fill=tk.X, pady=5)
        ttk.Button(migrate_frame, text="📥 导入数据", command=self.master.import_data,
                   style="Accent.TButton").pack(fill=tk.X, pady=5)

        # ---- 分割线 ----
        ttk.Separator(bottom_frame, orient='horizontal').grid(row=1, column=0, columnspan=3, sticky="ew", pady=10)

        # ---- 底部按钮行（仅保留“还原默认”，已删除“保存设置”） ----
        btn_frame = ttk.Frame(bottom_frame)
        btn_frame.grid(row=2, column=0, columnspan=3, sticky="ew", pady=10)
        btn_frame.columnconfigure(0, weight=1)
        # 只保留“还原默认”按钮，居中显示
        ttk.Button(btn_frame, text="还原默认", command=self._reset_to_default, style="Danger.TButton").grid(row=0, column=0, padx=5, sticky="ew")

    # ---------- 以下辅助方法保持不变 ----------
    def _on_autostart_toggle(self):
        self._update_prompt_state()

    def _update_prompt_state(self):
        if self.autostart_var.get():
            self.prompt_cb.config(state=tk.NORMAL)
        else:
            self.prompt_cb.config(state=tk.DISABLED)

    def _on_confirm_toggle(self):
        self._update_action_frame_state()

    def _update_action_frame_state(self):
        if self.confirm_on_close_var.get():
            self.minimize_rb.config(state=tk.DISABLED)
            self.exit_rb.config(state=tk.DISABLED)
        else:
            self.minimize_rb.config(state=tk.NORMAL)
            self.exit_rb.config(state=tk.NORMAL)

    def _get_console_visibility(self):
        if not sys.platform.startswith('win'):
            return None
        try:
            import ctypes
            user32 = ctypes.windll.user32
            kernel32 = ctypes.windll.kernel32
            hwnd = kernel32.GetConsoleWindow()
            if not hwnd:
                return None
            return user32.IsWindowVisible(hwnd) != 0
        except:
            return None

    def _set_console_visibility(self, visible):
        if not sys.platform.startswith('win'):
            return
        try:
            import ctypes
            user32 = ctypes.windll.user32
            kernel32 = ctypes.windll.kernel32
            hwnd = kernel32.GetConsoleWindow()
            if not hwnd:
                return
            if visible:
                user32.ShowWindow(hwnd, 5)
            else:
                user32.ShowWindow(hwnd, 0)
        except Exception as e:
            logging.error(f"设置控制台可见性失败: {e}")

    def _update_toggle_console_button_state(self):
        visible = self._get_console_visibility()
        if visible is None:
            self.toggle_console_btn.config(state=tk.DISABLED, text="控制台不可用")
        elif visible:
            self.toggle_console_btn.config(state=tk.NORMAL, text="🙈 隐藏控制台窗口")
        else:
            self.toggle_console_btn.config(state=tk.NORMAL, text="👀 显示控制台窗口")

    def _toggle_console_visibility(self):
        visible = self._get_console_visibility()
        if visible is None:
            messagebox.showinfo("提示", "无法获取控制台窗口状态。", parent=self)
            return
        self._set_console_visibility(not visible)
        self._update_toggle_console_button_state()
        new_visible = self._get_console_visibility()
        if new_visible:
            messagebox.showinfo("提示", "控制台窗口已显示。", parent=self)
        else:
            messagebox.showinfo("提示", "控制台窗口已隐藏。\n如需再次显示，请点击「显示控制台窗口」按钮。", parent=self)

    def _manual_check_update(self):
        self.master.manual_check_updates()

    # ---------- 快捷键操作 ----------
    def _refresh_hotkey_entries(self):
        for action, entry in self.hotkey_entries.items():
            current = self.master.hotkey_manager.hotkeys.get(action, "")
            entry.config(state="normal")
            entry.delete(0, tk.END)
            entry.insert(0, current)
            entry.config(state="readonly")

    def _save_hotkeys_only(self):
        self.master.hotkey_manager.save_hotkeys()
        self.master.hotkey_manager.register_hotkeys()
        self._original_hotkeys = dict(self.master.hotkey_manager.hotkeys)
        messagebox.showinfo("保存成功", "快捷键已保存。", parent=self)

    def _cancel_hotkey_changes(self):
        self.master.hotkey_manager.hotkeys = dict(self._original_hotkeys)
        self.master.hotkey_manager.save_hotkeys()
        self.master.hotkey_manager.register_hotkeys()
        self._refresh_hotkey_entries()
        messagebox.showinfo("已取消", "快捷键已恢复为上次保存的值。", parent=self)

    def capture_hotkey(self, action):
        if self._capture_active:
            messagebox.showwarning("提示", "正在捕获中，请先完成当前捕获操作。", parent=self)
            return

        self.master.hotkey_manager.unregister_hotkeys()

        capture_win = tk.Toplevel(self)
        self._capture_window = capture_win
        self._capture_active = True

        capture_win.title("设置快捷键")
        capture_win.geometry("300x150")
        capture_win.resizable(False, False)
        capture_win.transient(self)
        capture_win.grab_set()

        def on_capture_close():
            self._cancel_capture()
            capture_win.destroy()

        capture_win.protocol("WM_DELETE_WINDOW", on_capture_close)

        ttk.Label(capture_win, text="请按下组合键（如 Ctrl+Shift+F）", font=('Segoe UI', 11)).pack(pady=30)
        label = ttk.Label(capture_win, text="", font=('Segoe UI', 12, 'bold'))
        label.pack(pady=10)

        if not KEYBOARD_AVAILABLE:
            messagebox.showerror("错误", "keyboard 库未安装，无法捕获热键", parent=self)
            self._cancel_capture()
            capture_win.destroy()
            return

        def wait_hotkey():
            try:
                hotkey = keyboard.read_hotkey(suppress=False)
                if self._capture_active and capture_win.winfo_exists():
                    capture_win.after(0, lambda: self._hotkey_captured(action, hotkey, capture_win))
            except Exception as e:
                logging.error(f"捕获热键异常: {e}")
                if capture_win.winfo_exists():
                    capture_win.after(0, lambda: self._cancel_capture())

        threading.Thread(target=wait_hotkey, daemon=True).start()

    def _hotkey_captured(self, action, hotkey, capture_win):
        try:
            if not capture_win.winfo_exists():
                self._cancel_capture()
                return

            current_hotkeys = self.master.hotkey_manager.hotkeys
            conflict_action = None
            for act, hk in current_hotkeys.items():
                if hk == hotkey and act != action:
                    conflict_action = act
                    break

            if conflict_action:
                messagebox.showerror("快捷键冲突", f"快捷键 {hotkey} 已被用于“{conflict_action}”，请选择其他组合键。", parent=self)
                capture_win.destroy()
                self._cancel_capture()
                self.capture_hotkey(action)
                return

            entry = self.hotkey_entries.get(action)
            if entry:
                entry.config(state="normal")
                entry.delete(0, tk.END)
                entry.insert(0, hotkey)
                entry.config(state="readonly")

            self.master.hotkey_manager.set_hotkey(action, hotkey)
            self._original_hotkeys = dict(self.master.hotkey_manager.hotkeys)
            messagebox.showinfo("成功", f"已设置快捷键：{hotkey}", parent=self)

            capture_win.destroy()
            self._cancel_capture()
        except Exception as e:
            logging.error(f"热键捕获完成处理异常: {e}")
            self._cancel_capture()
            if capture_win.winfo_exists():
                capture_win.destroy()

    def _cancel_capture(self):
        if self._capture_active:
            self._capture_active = False
            self._capture_window = None
            self.master.hotkey_manager.register_hotkeys()
            logging.debug("捕获已取消，热键已恢复")

    def clear_all_hotkeys(self):
        for action in self.hotkey_entries:
            entry = self.hotkey_entries[action]
            entry.config(state="normal")
            entry.delete(0, tk.END)
            entry.config(state="readonly")
            self.master.hotkey_manager.set_hotkey(action, "")
        self._original_hotkeys = dict(self.master.hotkey_manager.hotkeys)
        messagebox.showinfo("已清空", "所有快捷键已清空。", parent=self)

    # ---------- 整体保存与重置 ----------
    def _save(self):
        """将当前设置持久化到文件（自动保存）"""
        self.master.settings["autostart"] = self.autostart_var.get()
        self.master.settings["autostart_show_prompt"] = self.autostart_prompt_var.get()
        self.master.settings["confirm_on_close"] = self.confirm_on_close_var.get()
        self.master.settings["default_close_action"] = self.default_close_action_var.get()
        self.master.settings["hide_console"] = self.hide_console_var.get()
        self.master.settings["auto_check_update"] = self.auto_check_update_var.get()
        self.master.save_settings(self.master.settings)

        # 处理自启动同步
        current_system = self.master.is_autostart_enabled()
        target = self.autostart_var.get()
        if current_system != target:
            self.master.set_autostart(target, show_message=self.autostart_prompt_var.get())

        # 处理控制台隐藏
        if self.hide_console_var.get():
            current_visible = self._get_console_visibility()
            if current_visible is True:
                if messagebox.askyesno("立即隐藏", "您已启用“启动后自动隐藏控制台”，是否立即隐藏当前控制台窗口？", parent=self):
                    self._set_console_visibility(False)
                    self._update_toggle_console_button_state()
        else:
            current_visible = self._get_console_visibility()
            if current_visible is False:
                if messagebox.askyesno("立即显示", "您已禁用“启动后自动隐藏控制台”，是否立即显示当前控制台窗口？", parent=self):
                    self._set_console_visibility(True)
                    self._update_toggle_console_button_state()

        # 更新原始热键快照（但热键本身由独立保存控制）
        self._original_hotkeys = dict(self.master.hotkey_manager.hotkeys)
        # 注意：此处不显示消息框，因为自动保存，静默执行

    def _reset_to_default(self):
        if not messagebox.askyesno("确认还原", "将重置所有设置为默认值，确定继续？", parent=self):
            return
        self.autostart_var.set(False)
        self.autostart_prompt_var.set(True)
        self.confirm_on_close_var.set(True)
        self.default_close_action_var.set("minimize")
        self.hide_console_var.set(False)
        self.auto_check_update_var.set(True)
        self._update_prompt_state()
        self._update_action_frame_state()
        self._update_toggle_console_button_state()

        # 重置快捷键（清空）
        for action in self.hotkey_entries:
            self.master.hotkey_manager.set_hotkey(action, "")
        self._original_hotkeys = dict(self.master.hotkey_manager.hotkeys)
        self._refresh_hotkey_entries()

        # 自动保存（trace 会触发，但显式调用确保同步）
        self._save()

        messagebox.showinfo("已重置", "设置已恢复默认值并自动保存。", parent=self)

# ------------------------ 服务器信息统计窗口 ------------------------
class ServerInfoWindow(tk.Toplevel):
    def __init__(self, parent):
        super().__init__(parent)
        self.parent = parent
        self.db = parent.db
        self.title("服务器信息")
        self.geometry("1000x600")
        self.minsize(800, 500)
        self.grab_set()
        self.search_var = tk.StringVar()
        self.search_var.trace("w", self.on_search)
        self.group_by_group = tk.BooleanVar(value=False)
        self._create_widgets()
        self._refresh_data()
        disable_all_buttons_focus(self)

    def _create_widgets(self):
        top_frame = ttk.Frame(self, padding=10)
        top_frame.pack(fill=tk.X, padx=10, pady=(10, 0))
        search_frame = ttk.Frame(top_frame)
        search_frame.pack(side=tk.LEFT, fill=tk.X, expand=True)
        ttk.Label(search_frame, text="🔍 服务器:").pack(side=tk.LEFT, padx=(0, 5))
        self.search_entry = ttk.Entry(search_frame, textvariable=self.search_var, width=30)
        self.search_entry.pack(side=tk.LEFT, fill=tk.X, expand=True)
        self.clear_btn = ttk.Button(search_frame, text="清除", command=self.clear_search)
        self.clear_btn.pack(side=tk.LEFT, padx=5)
        self.group_cb = ttk.Checkbutton(top_frame, text="按合区显示", variable=self.group_by_group,
                                        command=self._refresh_data)
        self.group_cb.pack(side=tk.LEFT, padx=10)
        total_gold_frame = ttk.Frame(top_frame)
        total_gold_frame.pack(side=tk.RIGHT)
        ttk.Label(total_gold_frame, text="总可用金条:", font=('Segoe UI', 10, 'bold')).pack(side=tk.LEFT, padx=5)
        self.total_available_gold_label = ttk.Label(total_gold_frame, text="0", font=('Segoe UI', 12, 'bold'), foreground='green')
        self.total_available_gold_label.pack(side=tk.LEFT)

        list_frame = ttk.Frame(self, padding=10)
        list_frame.pack(fill=tk.BOTH, expand=True)

        columns = ("server", "total_roles", "trade_banned_count", "banned_count", "total_gold", "available_gold", "rate")
        self.tree = ttk.Treeview(list_frame, columns=columns, show="headings", height=20, selectmode="browse")
        self.tree.heading("server", text="服务器")
        self.tree.heading("total_roles", text="角色数量")
        self.tree.heading("trade_banned_count", text="禁交易角色数")
        self.tree.heading("banned_count", text="封禁角色数")
        self.tree.heading("total_gold", text="金条总量")
        self.tree.heading("available_gold", text="可用金条总量")
        self.tree.heading("rate", text="金条比例\n(1元=?金条)")

        self.tree.column("server", width=200, anchor="w")
        self.tree.column("total_roles", width=100, anchor="center")
        self.tree.column("trade_banned_count", width=120, anchor="center")
        self.tree.column("banned_count", width=100, anchor="center")
        self.tree.column("total_gold", width=120, anchor="center")
        self.tree.column("available_gold", width=120, anchor="center")
        self.tree.column("rate", width=120, anchor="center")

        scroll_y = ttk.Scrollbar(list_frame, orient=tk.VERTICAL, command=self.tree.yview)
        self.tree.configure(yscrollcommand=scroll_y.set)
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scroll_y.pack(side=tk.RIGHT, fill=tk.Y)

        bottom_frame = ttk.Frame(self, padding=10)
        bottom_frame.pack(fill=tk.X, side=tk.BOTTOM)
        ttk.Label(bottom_frame, text="※ 查询完成后到合区功能进行合并", font=('Segoe UI', 9, 'italic'), foreground="gray").pack(side=tk.RIGHT)
        ttk.Label(bottom_frame, text="※ 合区信息需查询网络", font=('Segoe UI', 9, 'italic'), foreground="gray").pack(side=tk.RIGHT)
        self.tree.bind("<Double-1>", self._on_item_double_click)

    def _refresh_data(self):
        roles = self.db.fetch_all("""
            SELECT server, gold, trade_banned, status
            FROM roles
            WHERE is_group = 0
        """)
        if self.group_by_group.get():
            group_stats = {}
            for server, gold, trade_banned, status in roles:
                server = server or "未知服务器"
                group_name = self.db.get_group_for_server(server)
                key = group_name if group_name else server
                if key not in group_stats:
                    group_stats[key] = {
                        "total_roles": 0,
                        "trade_banned_count": 0,
                        "banned_count": 0,
                        "total_gold": 0,
                        "available_gold": 0,
                        "is_group": group_name is not None
                    }
                s = group_stats[key]
                s["total_roles"] += 1
                if trade_banned:
                    s["trade_banned_count"] += 1
                if status == Status.BANNED:
                    s["banned_count"] += 1
                s["total_gold"] += gold
                if status != Status.BANNED and not trade_banned:
                    s["available_gold"] += gold
            items = []
            total_available_gold = 0
            for key, data in group_stats.items():
                display_name = key if not data["is_group"] else f"【组合】{key}"
                if data["is_group"]:
                    servers_in_group = self.db.get_servers_in_group(key)
                    rate_parts = []
                    for srv in servers_in_group:
                        r = self.db.get_server_rate(srv)
                        if r is not None:
                            rate_parts.append(f"{srv}:1:{r}")
                    if rate_parts:
                        rate_display = ", ".join(rate_parts[:3]) + ("..." if len(rate_parts) > 3 else "")
                    else:
                        rate_display = "-"
                else:
                    rate = self.db.get_server_rate(key)
                    rate_display = f"1:{rate}" if rate else "-"
                items.append((
                    display_name,
                    data["total_roles"],
                    data["trade_banned_count"],
                    data["banned_count"],
                    data["total_gold"],
                    data["available_gold"],
                    rate_display
                ))
                total_available_gold += data["available_gold"]
            items.sort(key=lambda x: x[0])
            self.items = items
            self.total_available_gold_label.config(text=f"{total_available_gold:,}")
            for row in self.tree.get_children():
                self.tree.delete(row)
            for row_data in items:
                self.tree.insert("", tk.END, values=row_data)
        else:
            stats = {}
            for server, gold, trade_banned, status in roles:
                server = server or "未知服务器"
                if server not in stats:
                    stats[server] = {
                        "total_roles": 0,
                        "trade_banned_count": 0,
                        "banned_count": 0,
                        "total_gold": 0,
                        "available_gold": 0
                    }
                s = stats[server]
                s["total_roles"] += 1
                if trade_banned:
                    s["trade_banned_count"] += 1
                if status == Status.BANNED:
                    s["banned_count"] += 1
                s["total_gold"] += gold
                if status != Status.BANNED and not trade_banned:
                    s["available_gold"] += gold
            items = []
            total_available_gold = 0
            for server, data in stats.items():
                rate = self.db.get_server_rate(server)
                rate_display = f"1:{rate}" if rate else "-"
                items.append((
                    server,
                    data["total_roles"],
                    data["trade_banned_count"],
                    data["banned_count"],
                    data["total_gold"],
                    data["available_gold"],
                    rate_display
                ))
                total_available_gold += data["available_gold"]
            items.sort(key=lambda x: x[0])
            self.items = items
            self.total_available_gold_label.config(text=f"{total_available_gold:,}")
            for row in self.tree.get_children():
                self.tree.delete(row)
            for row_data in items:
                self.tree.insert("", tk.END, values=row_data)
        self.on_search()

    def on_search(self, *args):
        keyword = self.search_var.get().strip()
        if not keyword:
            self.clear_search()
            return
        for idx, row_data in enumerate(self.items):
            if keyword.lower() in row_data[0].lower():
                item_id = self.tree.get_children()[idx]
                self.tree.selection_set(item_id)
                self.tree.see(item_id)
                self._highlight_item(item_id)
                break

    def clear_search(self):
        self.search_var.set("")
        self.tree.selection_remove(self.tree.selection())
        for item in self.tree.get_children():
            self.tree.item(item, tags=())
        if self.tree.get_children():
            self.tree.see(self.tree.get_children()[0])

    def _highlight_item(self, item_id, duration=1500):
        for item in self.tree.get_children():
            self.tree.item(item, tags=())
        self.tree.item(item_id, tags=("highlight",))
        self.tree.tag_configure("highlight", background="#FFFACD")
        self.after(duration, lambda: self.tree.item(item_id, tags=()))

    def _on_item_double_click(self, event):
        item = self.tree.selection()[0] if self.tree.selection() else None
        if not item:
            return
        value = self.tree.item(item, "values")[0]
        if self.group_by_group.get() and value.startswith("【组合】"):
            group_name = value.replace("【组合】", "")
            servers = self.db.get_servers_in_group(group_name)
            if servers:
                GroupServerDetailWindow(self, group_name, servers)
            else:
                messagebox.showinfo("提示", "该组合没有包含任何服务器", parent=self)
        else:
            server = value
            ServerRoleDetailWindow(self, server)


# ------------------------ 服务器角色详情窗口 ------------------------
class ServerRoleDetailWindow(tk.Toplevel):
    def __init__(self, parent, server, highlight_role=None):
        super().__init__(parent)
        self.parent = parent
        self.db = parent.db
        self.server = server
        self.highlight_role = highlight_role
        self.title(f"服务器角色详情 - {server}")
        self.geometry("900x500")
        self.transient(parent)
        self.grab_set()

        # 计算总可用金条和日增量
        self.total_available_gold = 0
        self.daily_change_sum = 0
        yesterday = (datetime.date.today() - datetime.timedelta(days=1)).isoformat()
        rows = self.db.fetch_all(
            "SELECT id, gold FROM roles WHERE server=? AND is_group=0 AND status != ? AND trade_banned=0",
            (server, Status.BANNED)
        )
        for rid, gold in rows:
            self.total_available_gold += gold
            yesterday_gold = self.db.get_gold_on_date(rid, yesterday)
            if yesterday_gold is None:
                yesterday_gold = 0
            self.daily_change_sum += gold - yesterday_gold

        self.roles_data = []
        self.sort_by = tk.StringVar(value="name")
        self._create_widgets()
        self._load_data()
        disable_all_buttons_focus(self)

    def _create_widgets(self):
        main_frame = ttk.Frame(self)
        main_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=(5, 0))

        # ---------- 顶部信息栏 ----------
        top_frame = ttk.Frame(main_frame)
        top_frame.pack(fill=tk.X, pady=(5, 10))
        ttk.Label(top_frame, text=f"服务器：{self.server}", font=('Segoe UI', 12, 'bold')).pack(side=tk.LEFT)

        # 总可用金条
        gold_label = ttk.Label(
            top_frame,
            text=f"💰 总可用金条：{self.total_available_gold:,}",
            font=('Segoe UI', 12, 'bold'),
            foreground="#2c6b2c"
        )
        gold_label.pack(side=tk.RIGHT)

        # 日增量（新增）
        self.daily_change_label = ttk.Label(
            top_frame,
            text=f"日增量: {self.daily_change_sum:+,d}",
            font=('Segoe UI', 11),
            foreground="#b85c00"
        )
        self.daily_change_label.pack(side=tk.RIGHT, padx=10)

        # ---------- 排序控件 ----------
        control_frame = ttk.Frame(main_frame)
        control_frame.pack(fill=tk.X, pady=(0, 5))
        ttk.Label(control_frame, text="排序方式：").pack(side=tk.LEFT)
        sort_combo = ttk.Combobox(control_frame, textvariable=self.sort_by,
                                  values=["按名称", "金条升序", "金条降序"],
                                  state="readonly", width=12)
        sort_combo.pack(side=tk.LEFT, padx=5)
        sort_combo.bind("<<ComboboxSelected>>", lambda e: self._refresh_display())

        # ---------- 表格 ----------
        columns = ("role", "gold", "yesterday_gold", "daily_change", "trade_banned", "banned")
        self.tree = ttk.Treeview(main_frame, columns=columns, show="headings")
        self.tree.heading("role", text="角色名")
        self.tree.heading("gold", text="金条")
        self.tree.heading("yesterday_gold", text="昨日金条")
        self.tree.heading("daily_change", text="日变化")
        self.tree.heading("trade_banned", text="封交易")
        self.tree.heading("banned", text="封号")
        self.tree.column("role", width=150)
        self.tree.column("gold", width=100)
        self.tree.column("yesterday_gold", width=100)
        self.tree.column("daily_change", width=100)
        self.tree.column("trade_banned", width=80)
        self.tree.column("banned", width=80)

        scroll_y = ttk.Scrollbar(main_frame, orient=tk.VERTICAL, command=self.tree.yview)
        self.tree.configure(yscrollcommand=scroll_y.set)
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=10, pady=10)
        scroll_y.pack(side=tk.RIGHT, fill=tk.Y)

        self.tree.tag_configure('positive', foreground='green')
        self.tree.tag_configure('negative', foreground='red')
        self.tree.tag_configure('zero', foreground='gray')
        self.tree.tag_configure('highlight', background='#FFFACD')

        ttk.Button(self, text="关闭", command=self.destroy, style="Accent.TButton").pack(pady=10)

    def _load_data(self):
        yesterday = (datetime.date.today() - datetime.timedelta(days=1)).isoformat()
        roles = self.db.fetch_all("""
            SELECT id, original_name, gold, trade_banned, status
            FROM roles WHERE server=? AND is_group=0
        """, (self.server,))

        self.roles_data.clear()
        for rid, name, gold, trade_banned, status in roles:
            yesterday_gold = self.db.get_gold_on_date(rid, yesterday)
            if yesterday_gold is None:
                yesterday_gold = 0
            daily_change = gold - yesterday_gold
            daily_change_str = f"+{daily_change}" if daily_change >= 0 else str(daily_change)
            banned_mark = "是" if status == Status.BANNED else ""
            trade_mark = "是" if trade_banned else ""
            self.roles_data.append((name, gold, yesterday_gold, daily_change_str, daily_change,
                                    trade_mark, banned_mark))

        self._refresh_display()

        if self.highlight_role:
            for item in self.tree.get_children():
                values = self.tree.item(item, 'values')
                if values and values[0] == self.highlight_role:
                    self.tree.selection_set(item)
                    self.tree.see(item)
                    self.tree.item(item, tags=('highlight',))
                    self.after(3000, lambda i=item: self.tree.item(i, tags=()))
                    break

    def _refresh_display(self):
        for item in self.tree.get_children():
            self.tree.delete(item)
        sort_key = self.sort_by.get()
        if sort_key == "按名称":
            sorted_data = sorted(self.roles_data, key=lambda x: x[0])
        elif sort_key == "金条升序":
            sorted_data = sorted(self.roles_data, key=lambda x: x[1])
        else:
            sorted_data = sorted(self.roles_data, key=lambda x: x[1], reverse=True)
        for row in sorted_data:
            values = (row[0], row[1], row[2], row[3], row[5], row[6])
            item = self.tree.insert("", tk.END, values=values)
            dc = row[4]
            if dc > 0:
                self.tree.item(item, tags=('positive',))
            elif dc < 0:
                self.tree.item(item, tags=('negative',))
            else:
                self.tree.item(item, tags=('zero',))


# ------------------------ 组合服务器详情窗口 ------------------------
class GroupServerDetailWindow(tk.Toplevel):
    def __init__(self, parent, group_name, servers, highlight_role=None):
        super().__init__(parent)
        self.parent = parent
        self.db = parent.db
        self.group_name = group_name
        self.servers = servers
        self.highlight_role = highlight_role
        self.title(f"组合详情 - {group_name}")
        self.geometry("1000x600")
        self.minsize(800, 500)
        self.transient(parent)
        self.grab_set()
        
        self.total_available_gold = 0
        for server in self.servers:
            rows = self.db.fetch_all(
                "SELECT gold FROM roles WHERE server=? AND is_group=0 AND status != ? AND trade_banned=0",
                (server, Status.BANNED)
            )
            self.total_available_gold += sum(row[0] for row in rows)

        self.roles_data = []
        self.sort_by = tk.StringVar(value="name")
        self._create_widgets()
        self._load_data()
        disable_all_buttons_focus(self)

    def _create_widgets(self):
        main_frame = ttk.Frame(self, padding=10)
        main_frame.pack(fill=tk.BOTH, expand=True)

        top_frame = ttk.Frame(main_frame)
        top_frame.pack(fill=tk.X, pady=(0, 10))
        
        ttk.Label(top_frame, text=f"组合：{self.group_name}", font=('Segoe UI', 12, 'bold')).pack(side=tk.LEFT)
        gold_label = ttk.Label(
            top_frame,
            text=f"💰 总可用金条：{self.total_available_gold:,}",
            font=('Segoe UI', 12, 'bold'),
            foreground="#2c6b2c"
        )
        gold_label.pack(side=tk.RIGHT)
        # 新增日增量标签
        self.daily_change_label = ttk.Label(
            top_frame,
            text="日增量: 计算中...",
            font=('Segoe UI', 11),
            foreground="#b85c00"
        )
        self.daily_change_label.pack(side=tk.RIGHT, padx=10)

        ttk.Label(main_frame, text=f"包含服务器：{', '.join(self.servers)}", font=('Segoe UI', 9), foreground="gray").pack(anchor=tk.W, pady=(0, 15))

        control_frame = ttk.Frame(main_frame)
        control_frame.pack(fill=tk.X, pady=(0, 5))
        ttk.Label(control_frame, text="排序方式：").pack(side=tk.LEFT)
        sort_combo = ttk.Combobox(control_frame, textvariable=self.sort_by,
                                  values=["按名称", "金条升序", "金条降序"],
                                  state="readonly", width=12)
        sort_combo.pack(side=tk.LEFT, padx=5)
        sort_combo.bind("<<ComboboxSelected>>", lambda e: self._refresh_display())

        columns = ("server", "role", "gold", "yesterday_gold", "daily_change", "trade_banned", "banned")
        self.tree = ttk.Treeview(main_frame, columns=columns, show="headings")
        self.tree.heading("server", text="服务器")
        self.tree.heading("role", text="角色名")
        self.tree.heading("gold", text="金条")
        self.tree.heading("yesterday_gold", text="昨日金条")
        self.tree.heading("daily_change", text="日变化")
        self.tree.heading("trade_banned", text="封交易")
        self.tree.heading("banned", text="封号")
        self.tree.column("server", width=120)
        self.tree.column("role", width=150)
        self.tree.column("gold", width=100)
        self.tree.column("yesterday_gold", width=100)
        self.tree.column("daily_change", width=100)
        self.tree.column("trade_banned", width=80)
        self.tree.column("banned", width=80)

        scroll_y = ttk.Scrollbar(main_frame, orient=tk.VERTICAL, command=self.tree.yview)
        self.tree.configure(yscrollcommand=scroll_y.set)
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scroll_y.pack(side=tk.RIGHT, fill=tk.Y)

        self.tree.tag_configure('positive', foreground='green')
        self.tree.tag_configure('negative', foreground='red')
        self.tree.tag_configure('zero', foreground='gray')
        self.tree.tag_configure('highlight', background='#FFFACD')

        btn_frame = ttk.Frame(main_frame)
        btn_frame.pack(fill=tk.X, pady=10)
        ttk.Button(btn_frame, text="关闭", command=self.destroy, style="Accent.TButton").pack(side=tk.RIGHT)

    def _load_data(self):
        yesterday = (datetime.date.today() - datetime.timedelta(days=1)).isoformat()
        daily_change_sum = 0
        total_available_gold = 0
        self.roles_data.clear()
        for server in self.servers:
            roles = self.db.fetch_all("""
                SELECT id, original_name, gold, trade_banned, status
                FROM roles WHERE server=? AND is_group=0
            """, (server,))
            for rid, name, gold, trade_banned, status in roles:
                yesterday_gold = self.db.get_gold_on_date(rid, yesterday)
                if yesterday_gold is None:
                    yesterday_gold = 0
                daily_change = gold - yesterday_gold
                daily_change_str = f"+{daily_change}" if daily_change >= 0 else str(daily_change)
                banned_mark = "是" if status == Status.BANNED else ""
                trade_mark = "是" if trade_banned else ""
                self.roles_data.append((server, name, gold, yesterday_gold, daily_change_str, daily_change,
                                        trade_mark, banned_mark))
                if status != Status.BANNED and not trade_banned:
                    total_available_gold += gold
                    daily_change_sum += daily_change

        # 更新日增量标签
        self.daily_change_label.config(text=f"日增量: {daily_change_sum:+,d}")

        self._refresh_display()

        if self.highlight_role:
            for item in self.tree.get_children():
                values = self.tree.item(item, 'values')
                if values and values[1] == self.highlight_role:
                    self.tree.selection_set(item)
                    self.tree.see(item)
                    self.tree.item(item, tags=('highlight',))
                    self.after(3000, lambda i=item: self.tree.item(i, tags=()))
                    break

    def _refresh_display(self):
        for item in self.tree.get_children():
            self.tree.delete(item)
        sort_key = self.sort_by.get()
        if sort_key == "按名称":
            sorted_data = sorted(self.roles_data, key=lambda x: x[1])
        elif sort_key == "金条升序":
            sorted_data = sorted(self.roles_data, key=lambda x: x[2])
        else:
            sorted_data = sorted(self.roles_data, key=lambda x: x[2], reverse=True)
        for row in sorted_data:
            values = (row[0], row[1], row[2], row[3], row[4], row[6], row[7])
            item = self.tree.insert("", tk.END, values=values)
            dc = row[5]
            if dc > 0:
                self.tree.item(item, tags=('positive',))
            elif dc < 0:
                self.tree.item(item, tags=('negative',))
            else:
                self.tree.item(item, tags=('zero',))
 

# ------------------------ 完成情况窗口 ------------------------
class CompletionWindow(tk.Toplevel):
    def __init__(self, parent):
        super().__init__(parent)
        self.parent = parent
        self.db = parent.db
        self.title("完成情况统计")
        self.geometry("800x500")
        self.minsize(700, 400)
        self.transient(parent)
        self.grab_set()
        self._create_widgets()
        self._refresh_data()
        disable_all_buttons_focus(self)

    def _create_widgets(self):
        main_frame = ttk.Frame(self, padding=10)
        main_frame.pack(fill=tk.BOTH, expand=True)
        columns = ("server", "online_count", "incomplete_count")
        self.tree = ttk.Treeview(main_frame, columns=columns, show="headings", height=20)
        self.tree.heading("server", text="服务器")
        self.tree.heading("online_count", text="可在线人数")
        self.tree.heading("incomplete_count", text="未完成人数")
        self.tree.column("server", width=250, anchor="w")
        self.tree.column("online_count", width=120, anchor="center")
        self.tree.column("incomplete_count", width=120, anchor="center")
        scroll_y = ttk.Scrollbar(main_frame, orient=tk.VERTICAL, command=self.tree.yview)
        self.tree.configure(yscrollcommand=scroll_y.set)
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scroll_y.pack(side=tk.RIGHT, fill=tk.Y)
        self.tree.bind("<Double-1>", self._on_double_click)
        bottom_frame = ttk.Frame(main_frame)
        bottom_frame.pack(fill=tk.X, pady=(10, 0))
        ttk.Button(bottom_frame, text="周常完成情况", command=self.open_weekly_task, style="Accent.TButton").pack(side=tk.LEFT, padx=5)
        ttk.Label(bottom_frame, text="提示：双击服务器可查看详细完成情况（仅统计可上线角色）", 
                  font=('Segoe UI', 9), foreground="gray").pack(side=tk.RIGHT)

    def _refresh_data(self):
        roles = self.db.fetch_all("""
            SELECT server, status, weekly_score, weekly_limit
            FROM roles
            WHERE is_group = 0
        """)
        stats = {}
        for server, status, weekly_score, weekly_limit in roles:
            server = server or "未知服务器"
            if server not in stats:
                stats[server] = {"online": 0, "incomplete": 0}
            if status in (Status.NONE, Status.LOGIN, Status.SPROUT):
                stats[server]["online"] += 1
                if weekly_score < (weekly_limit or 600):
                    stats[server]["incomplete"] += 1
        for item in self.tree.get_children():
            self.tree.delete(item)
        for server in sorted(stats.keys()):
            online = stats[server]["online"]
            incomplete = stats[server]["incomplete"]
            self.tree.insert("", tk.END, values=(server, online, incomplete))

    def _on_double_click(self, event):
        item = self.tree.selection()[0] if self.tree.selection() else None
        if not item:
            return
        server = self.tree.item(item, "values")[0]
        ServerDetailWindow(self, server)

    def open_weekly_task(self):
        WeeklyTaskWindow(self)

# ------------------------ 服务器详情窗口（完成情况明细）--------------------
class ServerDetailWindow(tk.Toplevel):
    def __init__(self, parent, server):
        super().__init__(parent)
        self.parent = parent
        self.db = parent.db
        self.server = server
        self.highlight_role = highlight_role  # 新增
        self.title(f"服务器完成情况 - {server}")
        self.geometry("900x600")
        self.minsize(800, 500)
        self.transient(parent)
        self.grab_set()
        self._create_widgets()
        self._load_data()
        disable_all_buttons_focus(self)

    def _create_widgets(self):
        main_frame = ttk.Frame(self, padding=10)
        main_frame.pack(fill=tk.BOTH, expand=True)
        left_frame = ttk.LabelFrame(main_frame, text="未完成（周积分未达目标）", padding=10)
        left_frame.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(0, 5))
        left_scroll = ttk.Scrollbar(left_frame)
        left_scroll.pack(side=tk.RIGHT, fill=tk.Y)
        self.left_listbox = tk.Listbox(left_frame, yscrollcommand=left_scroll.set,
                                       font=('Segoe UI', 11), bg="#ffe6e6")
        self.left_listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        left_scroll.config(command=self.left_listbox.yview)
        right_frame = ttk.LabelFrame(main_frame, text="已完成（周积分已达目标）", padding=10)
        right_frame.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True, padx=(5, 0))
        right_scroll = ttk.Scrollbar(right_frame)
        right_scroll.pack(side=tk.RIGHT, fill=tk.Y)
        self.right_listbox = tk.Listbox(right_frame, yscrollcommand=right_scroll.set,
                                        font=('Segoe UI', 11), bg="#e6ffe6")
        self.right_listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        right_scroll.config(command=self.right_listbox.yview)
        self.left_listbox.bind("<Double-1>", lambda e: self._on_role_double_click(self.left_listbox))
        self.right_listbox.bind("<Double-1>", lambda e: self._on_role_double_click(self.right_listbox))
        btn_frame = ttk.Frame(main_frame)
        btn_frame.pack(fill=tk.X, pady=10)
        ttk.Button(btn_frame, text="关闭", command=self.destroy).pack()

    def _load_data(self):
        roles = self.db.fetch_all("""
            SELECT id, original_name, server, weekly_score, weekly_limit, status
            FROM roles
            WHERE is_group = 0 AND server = ? AND status IN (?, ?, ?)
            ORDER BY original_name
        """, (self.server, Status.NONE, Status.LOGIN, Status.SPROUT))
        self.left_listbox.delete(0, tk.END)
        self.right_listbox.delete(0, tk.END)
        for role_id, name, srv, weekly_score, weekly_limit, status in roles:
            display = f"{name}（{status}） - 周分: {weekly_score}/{weekly_limit or 600}"
            if weekly_score < (weekly_limit or 600):
                self.left_listbox.insert(tk.END, display)
                self.left_listbox.itemconfig(tk.END, {'bg': '#ffe6e6', 'fg': '#a00'})
                self._store_role_id(self.left_listbox, tk.END, role_id)
            else:
                self.right_listbox.insert(tk.END, display)
                self.right_listbox.itemconfig(tk.END, {'bg': '#e6ffe6', 'fg': '#0a0'})
                self._store_role_id(self.right_listbox, tk.END, role_id)

    def _store_role_id(self, listbox, index, role_id):
        if not hasattr(listbox, 'role_ids'):
            listbox.role_ids = {}
        listbox.role_ids[index] = role_id

    def _on_role_double_click(self, listbox):
        selection = listbox.curselection()
        if not selection:
            return
        idx = selection[0]
        role_id = getattr(listbox, 'role_ids', {}).get(idx)
        if role_id:
            self.parent.parent._show_role_details_by_id(role_id)
        else:
            messagebox.showinfo("提示", "无法获取角色详情", parent=self)


class CoopServerManagerWindow(tk.Toplevel):
    def __init__(self, parent, db: DatabaseManager):
        super().__init__(parent)
        self.parent = parent
        self.db = db
        self.title("共创服标记管理")
        self.geometry("600x500")
        self.transient(parent)
        self.grab_set()

        self.search_var = tk.StringVar()
        self.search_var.trace("w", self.filter_list)

        self._create_widgets()
        self.load_data()

    def _create_widgets(self):
        main_frame = ttk.Frame(self, padding=10)
        main_frame.pack(fill=tk.BOTH, expand=True)

        # 搜索框
        search_frame = ttk.Frame(main_frame)
        search_frame.pack(fill=tk.X, pady=(0, 10))
        ttk.Label(search_frame, text="搜索服务器:").pack(side=tk.LEFT)
        ttk.Entry(search_frame, textvariable=self.search_var).pack(side=tk.LEFT, fill=tk.X, expand=True, padx=5)

        # 列表框架（带滚动条）
        list_frame = ttk.Frame(main_frame)
        list_frame.pack(fill=tk.BOTH, expand=True)
        scrollbar = ttk.Scrollbar(list_frame)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        self.tree = ttk.Treeview(list_frame, columns=("server", "coop"), show="headings", 
                                 yscrollcommand=scrollbar.set, selectmode="none")
        self.tree.heading("server", text="服务器名称")
        self.tree.heading("coop", text="共创服")
        self.tree.column("server", width=300, anchor="w")
        self.tree.column("coop", width=80, anchor="center")
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.config(command=self.tree.yview)

        # 绑定单击复选框切换
        self.tree.bind("<Button-1>", self.on_tree_click)

        # 底部的操作按钮
        btn_frame = ttk.Frame(main_frame)
        btn_frame.pack(fill=tk.X, pady=10)
        ttk.Button(btn_frame, text="全选", command=self.select_all).pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="全不选", command=self.deselect_all).pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="保存标记", command=self.save_markers, style="Accent.TButton").pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="关闭", command=self.destroy).pack(side=tk.RIGHT, padx=5)

        self.status_label = ttk.Label(main_frame, text="", foreground="green")
        self.status_label.pack(pady=5)

    def load_data(self):
        """加载所有服务器及其共创标记状态"""
        self.all_servers = self.db.get_all_servers_with_coop_flag()
        self.display_list(self.all_servers)

    def display_list(self, server_list):
        """清空树并显示给定的服务器列表（每个元素为 (server, coop_bool)）"""
        for item in self.tree.get_children():
            self.tree.delete(item)
        for server, coop in server_list:
            # 在每行插入一个复选框图标，使用 "☑" 或 "☐"
            coop_display = "☑" if coop else "☐"
            self.tree.insert("", tk.END, values=(server, coop_display), tags=(server,))

    def filter_list(self, *args):
        """根据搜索词过滤"""
        keyword = self.search_var.get().strip().lower()
        if not keyword:
            self.display_list(self.all_servers)
            return
        filtered = [(s, c) for s, c in self.all_servers if keyword in s.lower()]
        self.display_list(filtered)

    def on_tree_click(self, event):
        """单击树单元格切换复选框状态"""
        region = self.tree.identify_region(event.x, event.y)
        if region != "cell":
            return
        column = self.tree.identify_column(event.x)
        if column != "#2":  # 只处理第二列（共创列）
            return
        item = self.tree.identify_row(event.y)
        if not item:
            return
        # 获取当前值
        values = list(self.tree.item(item, "values"))
        server = values[0]
        current = values[1] == "☑"
        new_state = not current
        values[1] = "☑" if new_state else "☐"
        self.tree.item(item, values=values)
        # 更新 all_servers 中的状态（以便保存时正确）
        for idx, (s, c) in enumerate(self.all_servers):
            if s == server:
                self.all_servers[idx] = (s, new_state)
                break

    def select_all(self):
        for item in self.tree.get_children():
            server = self.tree.item(item, "values")[0]
            self.tree.item(item, values=(server, "☑"))
            # 更新 all_servers
            for idx, (s, c) in enumerate(self.all_servers):
                if s == server:
                    self.all_servers[idx] = (s, True)
                    break

    def deselect_all(self):
        for item in self.tree.get_children():
            server = self.tree.item(item, "values")[0]
            self.tree.item(item, values=(server, "☐"))
            for idx, (s, c) in enumerate(self.all_servers):
                if s == server:
                    self.all_servers[idx] = (s, False)
                    break

    def save_markers(self):
        """保存当前所有服务器的共创标记到数据库"""
        # 由于 all_servers 包含所有服务器（包括未显示的），我们只更新那些可能被修改的
        # 但为了简单，我们全部更新
        count = 0
        for server, coop in self.all_servers:
            self.db.mark_server_coop(server, coop)
            count += 1
        self.status_label.config(text=f"已保存 {count} 个服务器的共创标记状态", foreground="green")
        self.after(3000, lambda: self.status_label.config(text=""))

# ------------------------ 周常完成情况窗口 ------------------------
class WeeklyTaskPanel(ttk.Frame):
    def __init__(self, parent, main_interface):
        super().__init__(parent)
        self.main_interface = main_interface
        self.db = main_interface.db

        self.search_var = tk.StringVar()
        self.search_var.trace("w", self._on_search_input)

        self.suggestion_window = None
        self.suggestion_listbox = None
        self.suggestion_map = {}

        self._create_widgets()
        self._load_roles()

    def _create_widgets(self):
        main_frame = ttk.Frame(self, padding=10)
        main_frame.pack(fill=tk.BOTH, expand=True)

        # ---------- 搜索栏 ----------
        search_frame = ttk.Frame(main_frame)
        search_frame.pack(fill=tk.X, pady=(0, 5))

        ttk.Label(search_frame, text="🔍 搜索:").pack(side=tk.LEFT)
        self.search_entry = ttk.Entry(search_frame, textvariable=self.search_var, width=30)
        self.search_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=5)
        ttk.Button(search_frame, text="清除", command=self.clear_search, style="Accent.TButton").pack(side=tk.LEFT, padx=2)

        # 搜索说明
        ttk.Label(main_frame, text="💡 输入关键词自动弹出匹配项（服务器/角色），点击跳转", font=('Segoe UI', 8), foreground="gray").pack(anchor=tk.W, pady=(0, 5))

        # ---------- 统计区域 ----------
        stats_frame = ttk.LabelFrame(main_frame, text="完成统计", padding=10)
        stats_frame.pack(fill=tk.X, pady=(0, 10))
        self.stats_labels = {}
        for key, label in (("raid", "周本"), ("alliance", "联盟"), ("iron", "铁手")):
            frame = ttk.Frame(stats_frame)
            frame.pack(side=tk.LEFT, padx=20, pady=5)
            ttk.Label(frame, text=f"{label}：").pack(side=tk.LEFT)
            lbl = ttk.Label(frame, text="0 / 0", font=('Segoe UI', 10, 'bold'), foreground="#2c6b2c")
            lbl.pack(side=tk.LEFT)
            self.stats_labels[key] = lbl

        # ---------- 树状表格 ----------
        columns = ("raid", "alliance", "iron")
        self.tree = ttk.Treeview(main_frame, columns=columns, show="tree headings", selectmode="none")
        self.tree.heading("#0", text="服务器")
        self.tree.heading("raid", text="周本")
        self.tree.heading("alliance", text="联盟")
        self.tree.heading("iron", text="铁手")
        self.tree.column("#0", width=200, anchor="w")
        self.tree.column("raid", width=80, anchor="center")
        self.tree.column("alliance", width=80, anchor="center")
        self.tree.column("iron", width=80, anchor="center")

        self.tree.tag_configure('server_classic', background='#ffe6cc')

        scroll_y = ttk.Scrollbar(main_frame, orient=tk.VERTICAL, command=self.tree.yview)
        self.tree.configure(yscrollcommand=scroll_y.set)
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scroll_y.pack(side=tk.RIGHT, fill=tk.Y)

        self.tree.bind("<Button-1>", self._on_tree_click)

        # ---------- 建议窗口（Toplevel，无边框） ----------
        self.suggestion_window = tk.Toplevel(self)
        self.suggestion_window.withdraw()
        self.suggestion_window.overrideredirect(True)
        self.suggestion_window.configure(bg='white')
        self.suggestion_listbox = tk.Listbox(self.suggestion_window, height=12, font=('Segoe UI', 10),
                                             relief=tk.SUNKEN, borderwidth=1,
                                             activestyle='dotbox', selectmode=tk.SINGLE,
                                             bg='white', fg='black')
        self.suggestion_listbox.pack(fill=tk.BOTH, expand=True)
        self.suggestion_listbox.bind("<<ListboxSelect>>", self._on_suggestion_select)
        self.suggestion_listbox.bind("<Button-1>", self._on_suggestion_click)
        self.suggestion_window.bind("<FocusOut>", lambda e: self._hide_suggestions())
        self.suggestion_window.bind("<Escape>", lambda e: self._hide_suggestions())

        # ---------- 右侧操作面板 ----------
        right_frame = ttk.Frame(main_frame, width=220)
        right_frame.pack(side=tk.RIGHT, fill=tk.Y, padx=10)

        ttk.Label(right_frame, text="💡 单击服务器行 → 展开/折叠", font=('Segoe UI', 9, 'italic'), foreground="blue").pack(anchor=tk.W, pady=(0, 5))
        ttk.Label(right_frame, text="💡 单击角色周常列 → 切换状态", font=('Segoe UI', 9, 'italic'), foreground="green").pack(anchor=tk.W, pady=(0, 10))

        ttk.Label(right_frame, text="选择要完成的任务:", font=('Segoe UI', 10, 'bold')).pack(anchor=tk.W, pady=5)
        self.raid_var = tk.BooleanVar(value=False)
        self.alliance_var = tk.BooleanVar(value=False)
        self.iron_var = tk.BooleanVar(value=False)
        for var, text in ((self.raid_var, "周本"), (self.alliance_var, "联盟"), (self.iron_var, "铁手")):
            ttk.Checkbutton(right_frame, text=text, variable=var).pack(anchor=tk.W, pady=2)

        btn_frame = ttk.Frame(right_frame)
        btn_frame.pack(pady=20)
        ttk.Button(btn_frame, text="确认完成", command=self.confirm_complete, style="Accent.TButton").pack(fill=tk.X, pady=2)
        ttk.Button(btn_frame, text="取消选中", command=self.cancel_selection).pack(fill=tk.X, pady=2)

        ttk.Button(right_frame, text="🌱 共创服周常",
                   command=self.open_coop_weekly_window,
                   style="Success.TButton").pack(fill=tk.X, pady=(10, 2))

    # ---------- 搜索相关方法 ----------
    def _on_search_input(self, *args):
        keyword = self.search_var.get().strip()
        if not keyword:
            self._hide_suggestions()
            return

        all_nodes = []
        def collect(parent=''):
            for child in self.tree.get_children(parent):
                text = self.tree.item(child, 'text')
                path = text
                if parent:
                    parent_text = self.tree.item(parent, 'text')
                    path = f"{parent_text} → {text}"
                all_nodes.append((child, text, path))
                collect(child)
        collect()

        matches = []
        for iid, text, path in all_nodes:
            if keyword.lower() in text.lower():
                matches.append((iid, path))

        if not matches:
            self._hide_suggestions()
            return

        matches = matches[:20]
        self.suggestion_map.clear()
        self.suggestion_listbox.delete(0, tk.END)
        for iid, path in matches:
            self.suggestion_listbox.insert(tk.END, path)
            self.suggestion_map[path] = iid

        self._show_suggestions()

    def _show_suggestions(self):
        if not self.suggestion_window.winfo_exists():
            return
        x = self.search_entry.winfo_rootx() - self.winfo_rootx()
        y = self.search_entry.winfo_rooty() - self.winfo_rooty() + self.search_entry.winfo_height() + 2
        width = self.search_entry.winfo_width()
        height = min(self.suggestion_listbox.winfo_reqheight(), 300)
        self.suggestion_window.geometry(f"{width}x{height}+{self.winfo_rootx()+x}+{self.winfo_rooty()+y}")
        self.suggestion_window.deiconify()
        self.suggestion_window.lift()

    def _hide_suggestions(self):
        if self.suggestion_window and self.suggestion_window.winfo_exists():
            self.suggestion_window.withdraw()

    def _on_suggestion_select(self, event):
        selection = self.suggestion_listbox.curselection()
        if selection:
            idx = selection[0]
            path = self.suggestion_listbox.get(idx)
            iid = self.suggestion_map.get(path)
            if iid:
                self._jump_to_node(iid)
                self._hide_suggestions()

    def _on_suggestion_click(self, event):
        self._on_suggestion_select(event)

    def _jump_to_node(self, iid):
        # 清除已有高亮
        for item in self.tree.get_children():
            self._remove_highlight(item)
            for child in self.tree.get_children(item):
                self._remove_highlight(child)

        # 展开路径
        parent = self.tree.parent(iid)
        while parent:
            self.tree.item(parent, open=True)
            parent = self.tree.parent(parent)

        self.tree.see(iid)
        self.tree.selection_set(iid)
        self._add_highlight(iid)

    def _add_highlight(self, item):
        current = self.tree.item(item, 'tags')
        if isinstance(current, str):
            tags = current.split()
        else:
            tags = list(current) if current else []
        if 'highlight' not in tags:
            tags.append('highlight')
            self.tree.item(item, tags=' '.join(tags))
        self.tree.tag_configure('highlight', background='#FFFACD')

    def _remove_highlight(self, item):
        current = self.tree.item(item, 'tags')
        if isinstance(current, str):
            tags = current.split()
        else:
            tags = list(current) if current else []
        if 'highlight' in tags:
            tags.remove('highlight')
            self.tree.item(item, tags=' '.join(tags) if tags else '')

    def clear_search(self):
        self.search_var.set("")
        self._hide_suggestions()
        for item in self.tree.get_children():
            self._remove_highlight(item)
            for child in self.tree.get_children(item):
                self._remove_highlight(child)

    # ---------- 数据加载与统计 ----------
    def _load_roles(self):
        expanded_servers = {item for item in self.tree.get_children() if self.tree.item(item, 'open')}

        for item in self.tree.get_children():
            self.tree.delete(item)

        query = """
            SELECT r.id, r.original_name, r.server, r.weekly_raid_completed, r.alliance_completed, r.iron_hand_completed, r.weekly_limit
            FROM roles r
            WHERE r.is_group=0 
            AND r.status IN (?, ?)
            AND r.server != ?
            AND r.server NOT IN (SELECT server FROM server_meta WHERE is_coop = 1)
            ORDER BY r.server, r.original_name
        """
        roles = self.db.fetch_all(query, (Status.NONE, Status.LOGIN, VIP_SERVER_NAME))

        server_data = {}
        for rid, name, server, raid, alliance, iron, limit in roles:
            server = server or "未知服务器"
            server_data.setdefault(server, []).append((rid, name, raid, alliance, iron, limit))

        for server, members in server_data.items():
            parent_iid = server
            is_open = parent_iid in expanded_servers or not expanded_servers
            parent = self.tree.insert("", tk.END, iid=parent_iid, text=server,
                                      open=is_open, tags=('server_classic',))
            for rid, name, raid, alliance, iron, limit in members:
                raid_text = "✅ 完成" if raid else "❌ 未完成"
                alliance_text = "✅ 完成" if (alliance and limit == 600) else ("-" if limit != 600 else "❌ 未完成")
                iron_text = "✅ 完成" if iron else "❌ 未完成"
                self.tree.insert(parent, tk.END, iid=str(rid), text=name,
                                 values=(raid_text, alliance_text, iron_text),
                                 tags=(str(rid),))

        self._update_stats(roles)

    def _update_stats(self, roles):
        total = len(roles)
        raid_done = sum(1 for r in roles if r[3] == 1)
        alliance_done = sum(1 for r in roles if r[4] == 1 and r[6] == 600)
        iron_done = sum(1 for r in roles if r[5] == 1)
        self.stats_labels["raid"].config(text=f"{raid_done} / {total}")
        self.stats_labels["alliance"].config(text=f"{alliance_done} / {total}")
        self.stats_labels["iron"].config(text=f"{iron_done} / {total}")

    # ---------- 事件处理 ----------
    def _on_tree_click(self, event):
        region = self.tree.identify_region(event.x, event.y)
        if region != "cell":
            return

        item = self.tree.identify_row(event.y)
        if not item:
            return

        tags = self.tree.item(item, "tags")
        if 'server_classic' in tags:
            current = self.tree.item(item, 'open')
            self.tree.item(item, open=not current)
            return

        column = self.tree.identify_column(event.x)
        if column == "#0" or not tags:
            return

        col_map = {"#1": "weekly_raid", "#2": "weekly_alliance", "#3": "weekly_iron"}
        row_type = col_map.get(column)
        if not row_type:
            return

        try:
            role_id = int(tags[0])
        except ValueError:
            return

        values = self.tree.item(item, "values")
        col_index = {"#1": 0, "#2": 1, "#3": 2}[column]
        if values[col_index] == "-":
            return

        if hasattr(self.main_interface, '_toggle_weekly_status'):
            self.main_interface._toggle_weekly_status(role_id, row_type)
            self._load_roles()
        else:
            messagebox.showerror("错误", "主界面缺少 _toggle_weekly_status 方法。", parent=self)

    def confirm_complete(self):
        selected = self.tree.selection()
        if not selected:
            messagebox.showwarning("提示", "请先在树中选择角色（可多选）", parent=self)
            return

        do_raid = self.raid_var.get()
        do_alliance = self.alliance_var.get()
        do_iron = self.iron_var.get()
        if not any((do_raid, do_alliance, do_iron)):
            messagebox.showwarning("提示", "请至少选择一个任务类型", parent=self)
            return

        count = 0
        for item in selected:
            tags = self.tree.item(item, "tags")
            if not tags:
                continue
            try:
                rid = int(tags[0])
            except ValueError:
                continue
            row = self.db.fetch_one("SELECT weekly_raid_completed, alliance_completed, iron_hand_completed, weekly_limit FROM roles WHERE id=?", (rid,))
            if not row:
                continue
            raid_cur, alliance_cur, iron_cur, limit = row
            updates = []
            if do_raid and not raid_cur:
                updates.append("weekly_raid_completed=1")
            if do_alliance and limit == 600 and not alliance_cur:
                updates.append("alliance_completed=1")
            if do_iron and not iron_cur:
                updates.append("iron_hand_completed=1")
            if updates:
                self.db.execute(f"UPDATE roles SET {','.join(updates)} WHERE id=?", (rid,))
                count += 1
        self.main_interface.update_status_lists()
        self._load_roles()
        messagebox.showinfo("完成", f"已标记 {count} 个角色的任务为完成", parent=self)

    def cancel_selection(self):
        self.tree.selection_remove(self.tree.selection())

    def open_coop_weekly_window(self):
        CoopWeeklyTaskWindow(self, main_interface=self.main_interface)


class CoopWeeklyTaskWindow(tk.Toplevel):
    def __init__(self, parent, main_interface=None):
        super().__init__(parent)
        self.parent = parent
        self.main_interface = main_interface or self._find_main_interface(parent)
        if not self.main_interface:
            raise AttributeError("无法找到主界面实例，请传入 main_interface 参数")
        self.db = self.main_interface.db

        self.search_var = tk.StringVar()
        self.search_var.trace("w", self._on_search_input)

        self.suggestion_window = None
        self.suggestion_listbox = None
        self.suggestion_map = {}

        self.title("共创服周常完成情况")
        self.geometry("1000x550")
        self.transient(parent)
        self.grab_set()
        self._create_widgets()
        self._load_roles()
        disable_all_buttons_focus(self)

    def _find_main_interface(self, widget):
        while widget:
            if hasattr(widget, 'db') and hasattr(widget, 'update_status_lists'):
                return widget
            widget = getattr(widget, 'master', None) or getattr(widget, 'parent', None)
        return None

    def _create_widgets(self):
        main_frame = ttk.Frame(self, padding=10)
        main_frame.pack(fill=tk.BOTH, expand=True)

        # ---------- 搜索栏 ----------
        search_frame = ttk.Frame(main_frame)
        search_frame.pack(fill=tk.X, pady=(0, 5))

        ttk.Label(search_frame, text="🔍 搜索:").pack(side=tk.LEFT)
        self.search_entry = ttk.Entry(search_frame, textvariable=self.search_var, width=30)
        self.search_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=5)
        ttk.Button(search_frame, text="清除", command=self.clear_search, style="Accent.TButton").pack(side=tk.LEFT, padx=2)

        ttk.Label(main_frame, text="💡 输入关键词自动弹出匹配项（服务器/角色），点击跳转", font=('Segoe UI', 8), foreground="gray").pack(anchor=tk.W, pady=(0, 5))

        # ---------- 统计区域 ----------
        stats_frame = ttk.LabelFrame(main_frame, text="完成统计（共创服）", padding=10)
        stats_frame.pack(fill=tk.X, pady=(0, 10))
        self.stats_labels = {}
        for key, label in (("raid", "周本"), ("alliance", "联盟"), ("iron", "铁手")):
            frame = ttk.Frame(stats_frame)
            frame.pack(side=tk.LEFT, padx=20, pady=5)
            ttk.Label(frame, text=f"{label}：").pack(side=tk.LEFT)
            lbl = ttk.Label(frame, text="0 / 0", font=('Segoe UI', 10, 'bold'), foreground="#2c6b2c")
            lbl.pack(side=tk.LEFT)
            self.stats_labels[key] = lbl

        # ---------- 树状表格 ----------
        columns = ("raid", "alliance", "iron")
        self.tree = ttk.Treeview(main_frame, columns=columns, show="tree headings", selectmode="none")
        self.tree.heading("#0", text="服务器")
        self.tree.heading("raid", text="周本")
        self.tree.heading("alliance", text="联盟")
        self.tree.heading("iron", text="铁手")
        self.tree.column("#0", width=200, anchor="w")
        self.tree.column("raid", width=80, anchor="center")
        self.tree.column("alliance", width=80, anchor="center")
        self.tree.column("iron", width=80, anchor="center")

        self.tree.tag_configure('server_coop', background='#d4e6f1')

        scroll_y = ttk.Scrollbar(main_frame, orient=tk.VERTICAL, command=self.tree.yview)
        self.tree.configure(yscrollcommand=scroll_y.set)
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scroll_y.pack(side=tk.RIGHT, fill=tk.Y)

        self.tree.bind("<Button-1>", self._on_tree_click)

        # ---------- 建议窗口 ----------
        self.suggestion_window = tk.Toplevel(self)
        self.suggestion_window.withdraw()
        self.suggestion_window.overrideredirect(True)
        self.suggestion_window.configure(bg='white')
        self.suggestion_listbox = tk.Listbox(self.suggestion_window, height=12, font=('Segoe UI', 10),
                                             relief=tk.SUNKEN, borderwidth=1,
                                             activestyle='dotbox', selectmode=tk.SINGLE,
                                             bg='white', fg='black')
        self.suggestion_listbox.pack(fill=tk.BOTH, expand=True)
        self.suggestion_listbox.bind("<<ListboxSelect>>", self._on_suggestion_select)
        self.suggestion_listbox.bind("<Button-1>", self._on_suggestion_click)
        self.suggestion_window.bind("<FocusOut>", lambda e: self._hide_suggestions())
        self.suggestion_window.bind("<Escape>", lambda e: self._hide_suggestions())

        # ---------- 右侧操作面板 ----------
        right_frame = ttk.Frame(main_frame, width=200)
        right_frame.pack(side=tk.RIGHT, fill=tk.Y, padx=10)

        ttk.Label(right_frame, text="💡 单击服务器行 → 展开/折叠", font=('Segoe UI', 9, 'italic'), foreground="blue").pack(anchor=tk.W, pady=(0, 5))
        ttk.Label(right_frame, text="💡 单击角色周常列 → 切换状态", font=('Segoe UI', 9, 'italic'), foreground="green").pack(anchor=tk.W, pady=(0, 10))

        ttk.Label(right_frame, text="选择要完成的任务:", font=('Segoe UI', 10, 'bold')).pack(anchor=tk.W, pady=5)
        self.raid_var = tk.BooleanVar(value=False)
        self.alliance_var = tk.BooleanVar(value=False)
        self.iron_var = tk.BooleanVar(value=False)
        for var, text in ((self.raid_var, "周本"), (self.alliance_var, "联盟"), (self.iron_var, "铁手")):
            ttk.Checkbutton(right_frame, text=text, variable=var).pack(anchor=tk.W, pady=2)

        btn_frame = ttk.Frame(right_frame)
        btn_frame.pack(pady=20)
        ttk.Button(btn_frame, text="确认完成", command=self.confirm_complete, style="Accent.TButton").pack(fill=tk.X, pady=2)
        ttk.Button(btn_frame, text="取消选中", command=self.cancel_selection).pack(fill=tk.X, pady=2)

        ttk.Button(right_frame, text="关闭", command=self.destroy, style="Accent.TButton").pack(pady=10)

    # ---------- 搜索相关方法（与 WeeklyTaskPanel 相同） ----------
    def _on_search_input(self, *args):
        keyword = self.search_var.get().strip()
        if not keyword:
            self._hide_suggestions()
            return

        all_nodes = []
        def collect(parent=''):
            for child in self.tree.get_children(parent):
                text = self.tree.item(child, 'text')
                path = text
                if parent:
                    parent_text = self.tree.item(parent, 'text')
                    path = f"{parent_text} → {text}"
                all_nodes.append((child, text, path))
                collect(child)
        collect()

        matches = []
        for iid, text, path in all_nodes:
            if keyword.lower() in text.lower():
                matches.append((iid, path))

        if not matches:
            self._hide_suggestions()
            return

        matches = matches[:20]
        self.suggestion_map.clear()
        self.suggestion_listbox.delete(0, tk.END)
        for iid, path in matches:
            self.suggestion_listbox.insert(tk.END, path)
            self.suggestion_map[path] = iid

        self._show_suggestions()

    def _show_suggestions(self):
        if not self.suggestion_window.winfo_exists():
            return
        x = self.search_entry.winfo_rootx() - self.winfo_rootx()
        y = self.search_entry.winfo_rooty() - self.winfo_rooty() + self.search_entry.winfo_height() + 2
        width = self.search_entry.winfo_width()
        height = min(self.suggestion_listbox.winfo_reqheight(), 300)
        self.suggestion_window.geometry(f"{width}x{height}+{self.winfo_rootx()+x}+{self.winfo_rooty()+y}")
        self.suggestion_window.deiconify()
        self.suggestion_window.lift()

    def _hide_suggestions(self):
        if self.suggestion_window and self.suggestion_window.winfo_exists():
            self.suggestion_window.withdraw()

    def _on_suggestion_select(self, event):
        selection = self.suggestion_listbox.curselection()
        if selection:
            idx = selection[0]
            path = self.suggestion_listbox.get(idx)
            iid = self.suggestion_map.get(path)
            if iid:
                self._jump_to_node(iid)
                self._hide_suggestions()

    def _on_suggestion_click(self, event):
        self._on_suggestion_select(event)

    def _jump_to_node(self, iid):
        for item in self.tree.get_children():
            self._remove_highlight(item)
            for child in self.tree.get_children(item):
                self._remove_highlight(child)

        parent = self.tree.parent(iid)
        while parent:
            self.tree.item(parent, open=True)
            parent = self.tree.parent(parent)

        self.tree.see(iid)
        self.tree.selection_set(iid)
        self._add_highlight(iid)

    def _add_highlight(self, item):
        current = self.tree.item(item, 'tags')
        if isinstance(current, str):
            tags = current.split()
        else:
            tags = list(current) if current else []
        if 'highlight' not in tags:
            tags.append('highlight')
            self.tree.item(item, tags=' '.join(tags))
        self.tree.tag_configure('highlight', background='#FFFACD')

    def _remove_highlight(self, item):
        current = self.tree.item(item, 'tags')
        if isinstance(current, str):
            tags = current.split()
        else:
            tags = list(current) if current else []
        if 'highlight' in tags:
            tags.remove('highlight')
            self.tree.item(item, tags=' '.join(tags) if tags else '')

    def clear_search(self):
        self.search_var.set("")
        self._hide_suggestions()
        for item in self.tree.get_children():
            self._remove_highlight(item)
            for child in self.tree.get_children(item):
                self._remove_highlight(child)

    # ---------- 数据加载与事件 ----------
    def _load_roles(self):
        expanded_servers = {item for item in self.tree.get_children() if self.tree.item(item, 'open')}

        for item in self.tree.get_children():
            self.tree.delete(item)

        query = """
            SELECT r.id, r.original_name, r.server, r.weekly_raid_completed, r.alliance_completed, r.iron_hand_completed, r.weekly_limit
            FROM roles r
            WHERE r.is_group=0 
            AND r.status IN (?, ?)
            AND r.server != ?
            AND r.server IN (SELECT server FROM server_meta WHERE is_coop = 1)
            ORDER BY r.server, r.original_name
        """
        roles = self.db.fetch_all(query, (Status.NONE, Status.LOGIN, VIP_SERVER_NAME))

        server_data = {}
        for rid, name, server, raid, alliance, iron, limit in roles:
            server = server or "未知服务器"
            server_data.setdefault(server, []).append((rid, name, raid, alliance, iron, limit))

        for server, members in server_data.items():
            parent_iid = server
            is_open = parent_iid in expanded_servers or not expanded_servers
            parent = self.tree.insert("", tk.END, iid=parent_iid, text=server,
                                      open=is_open, tags=('server_coop',))
            for rid, name, raid, alliance, iron, limit in members:
                raid_text = "✅ 完成" if raid else "❌ 未完成"
                alliance_text = "✅ 完成" if (alliance and limit == 600) else ("-" if limit != 600 else "❌ 未完成")
                iron_text = "✅ 完成" if iron else "❌ 未完成"
                self.tree.insert(parent, tk.END, iid=str(rid), text=name,
                                 values=(raid_text, alliance_text, iron_text),
                                 tags=(str(rid),))

        self._update_stats(roles)

    def _update_stats(self, roles):
        total = len(roles)
        raid_done = sum(1 for r in roles if r[3] == 1)
        alliance_done = sum(1 for r in roles if r[4] == 1 and r[6] == 600)
        iron_done = sum(1 for r in roles if r[5] == 1)
        self.stats_labels["raid"].config(text=f"{raid_done} / {total}")
        self.stats_labels["alliance"].config(text=f"{alliance_done} / {total}")
        self.stats_labels["iron"].config(text=f"{iron_done} / {total}")

    def _on_tree_click(self, event):
        region = self.tree.identify_region(event.x, event.y)
        if region != "cell":
            return

        item = self.tree.identify_row(event.y)
        if not item:
            return

        tags = self.tree.item(item, "tags")
        if 'server_coop' in tags:
            current = self.tree.item(item, 'open')
            self.tree.item(item, open=not current)
            return

        column = self.tree.identify_column(event.x)
        if column == "#0" or not tags:
            return

        col_map = {"#1": "weekly_raid", "#2": "weekly_alliance", "#3": "weekly_iron"}
        row_type = col_map.get(column)
        if not row_type:
            return

        try:
            role_id = int(tags[0])
        except ValueError:
            return

        values = self.tree.item(item, "values")
        col_index = {"#1": 0, "#2": 1, "#3": 2}[column]
        if values[col_index] == "-":
            return

        if hasattr(self.main_interface, '_toggle_weekly_status'):
            self.main_interface._toggle_weekly_status(role_id, row_type)
            self._load_roles()
        else:
            messagebox.showerror("错误", "主界面缺少 _toggle_weekly_status 方法。", parent=self)

    def confirm_complete(self):
        selected = self.tree.selection()
        if not selected:
            messagebox.showwarning("提示", "请先在树中选择角色（可多选）", parent=self)
            return

        do_raid = self.raid_var.get()
        do_alliance = self.alliance_var.get()
        do_iron = self.iron_var.get()
        if not any((do_raid, do_alliance, do_iron)):
            messagebox.showwarning("提示", "请至少选择一个任务类型", parent=self)
            return

        count = 0
        for item in selected:
            tags = self.tree.item(item, "tags")
            if not tags:
                continue
            try:
                rid = int(tags[0])
            except ValueError:
                continue
            row = self.db.fetch_one("SELECT weekly_raid_completed, alliance_completed, iron_hand_completed, weekly_limit FROM roles WHERE id=?", (rid,))
            if not row:
                continue
            raid_cur, alliance_cur, iron_cur, limit = row
            updates = []
            if do_raid and not raid_cur:
                updates.append("weekly_raid_completed=1")
            if do_alliance and limit == 600 and not alliance_cur:
                updates.append("alliance_completed=1")
            if do_iron and not iron_cur:
                updates.append("iron_hand_completed=1")
            if updates:
                self.db.execute(f"UPDATE roles SET {','.join(updates)} WHERE id=?", (rid,))
                count += 1
        self.main_interface.update_status_lists()
        self._load_roles()
        messagebox.showinfo("完成", f"已标记 {count} 个共创服角色的任务为完成", parent=self)

    def cancel_selection(self):
        self.tree.selection_remove(self.tree.selection())


# ------------------------ 周常完成情况管理窗口（支持单击切换）--------------------
class WeeklyTaskWindow(tk.Toplevel):
    def __init__(self, parent, group_id=None, main_interface=None):
        """
        :param parent: 父窗口（通常为 Tk 或 Toplevel）
        :param group_id: 若提供，则只显示该组内的角色
        :param main_interface: 主界面实例，若不提供则自动从 parent 向上查找
        """
        super().__init__(parent)
        self.parent = parent
        self.group_id = group_id

        # 获取主界面实例
        if main_interface is not None:
            self.main_interface = main_interface
        else:
            # 尝试从 parent 自身或其父级中查找
            obj = parent
            while obj:
                if hasattr(obj, 'db') and hasattr(obj, 'update_status_lists'):
                    self.main_interface = obj
                    break
                obj = getattr(obj, 'master', None) or getattr(obj, 'parent', None)
            if not hasattr(self, 'main_interface'):
                # 兜底：尝试使用 parent.parent（兼容旧调用）
                try:
                    self.main_interface = parent.parent
                except AttributeError:
                    raise AttributeError("无法找到主界面实例，请传入 main_interface 参数")

        self.db = self.main_interface.db
        self.title("情况管理" + (f" - 组内" if group_id else ""))
        self.geometry("1000x500")
        self.transient(parent)
        self.grab_set()
        self._create_widgets()
        self._load_roles()
        disable_all_buttons_focus(self)

    def _create_widgets(self):
        # ===== 完全不变，保持原样 =====
        main_frame = ttk.Frame(self, padding=10)
        main_frame.pack(fill=tk.BOTH, expand=True)

        left_frame = ttk.Frame(main_frame)
        left_frame.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        columns = ("role", "server", "raid", "alliance", "iron")
        self.tree = ttk.Treeview(left_frame, columns=columns, show="headings", selectmode="extended")
        self.tree.heading("role", text="角色")
        self.tree.heading("server", text="服务器")
        self.tree.heading("raid", text="周本")
        self.tree.heading("alliance", text="联盟")
        self.tree.heading("iron", text="铁手")
        self.tree.column("role", width=150)
        self.tree.column("server", width=120)
        self.tree.column("raid", width=80)
        self.tree.column("alliance", width=80)
        self.tree.column("iron", width=80)

        scroll_y = ttk.Scrollbar(left_frame, orient=tk.VERTICAL, command=self.tree.yview)
        self.tree.configure(yscrollcommand=scroll_y.set)
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scroll_y.pack(side=tk.RIGHT, fill=tk.Y)

        self.tree.bind("<Button-1>", self._on_tree_click)

        right_frame = ttk.Frame(main_frame, width=200)
        right_frame.pack(side=tk.RIGHT, fill=tk.Y, padx=10)

        ttk.Label(right_frame, text="💡 按住 Ctrl 键并单击可多选角色",
                  font=('Segoe UI', 9, 'italic'), foreground="blue").pack(anchor=tk.W, pady=(0, 10))

        ttk.Label(right_frame, text="选择要完成的任务:", font=('Segoe UI', 10, 'bold')).pack(anchor=tk.W, pady=5)

        self.raid_var = tk.BooleanVar(value=False)
        self.alliance_var = tk.BooleanVar(value=False)
        self.iron_var = tk.BooleanVar(value=False)

        ttk.Checkbutton(right_frame, text="周本", variable=self.raid_var).pack(anchor=tk.W, pady=2)
        ttk.Checkbutton(right_frame, text="联盟", variable=self.alliance_var).pack(anchor=tk.W, pady=2)
        ttk.Checkbutton(right_frame, text="铁手", variable=self.iron_var).pack(anchor=tk.W, pady=2)

        btn_frame = ttk.Frame(right_frame)
        btn_frame.pack(pady=20)
        ttk.Button(btn_frame, text="确认完成", command=self.confirm_complete, style="Accent.TButton").pack(fill=tk.X, pady=2)
        ttk.Button(btn_frame, text="取消选中", command=self.cancel_selection).pack(fill=tk.X, pady=2)

    def _load_roles(self):
        # ===== 完全不变 =====
        query = """
            SELECT r.id, r.original_name, r.server, r.weekly_raid_completed, r.alliance_completed, r.iron_hand_completed, r.weekly_limit
            FROM roles r
            WHERE r.is_group=0 AND r.status IN (?, ?)
        """
        params = [Status.NONE, Status.LOGIN]
        if self.group_id is not None:
            query += " AND r.parent_group_id = ?"
            params.append(self.group_id)

        roles = self.db.fetch_all(query, tuple(params))

        self.tree.delete(*self.tree.get_children())
        for rid, name, server, raid, alliance, iron, limit in roles:
            raid_str = "✅ 完成" if raid else "❌ 未完成"
            if limit == 600:
                alliance_str = "✅ 完成" if alliance else "❌ 未完成"
            else:
                alliance_str = "-"
            iron_str = "✅ 完成" if iron else "❌ 未完成"
            self.tree.insert("", tk.END, values=(name, server, raid_str, alliance_str, iron_str), tags=(rid,))

    def _on_tree_click(self, event):
        # ===== 完全不变 =====
        region = self.tree.identify_region(event.x, event.y)
        if region != "cell":
            return
        column = self.tree.identify_column(event.x)
        if column not in ("#3", "#4", "#5"):
            return
        item = self.tree.identify_row(event.y)
        if not item:
            return
        role_id = self.tree.item(item, "tags")[0]
        values = self.tree.item(item, "values")
        col_map = {"#3": "weekly_raid", "#4": "weekly_alliance", "#5": "weekly_iron"}
        row_type = col_map[column]
        col_index = {"#3": 2, "#4": 3, "#5": 4}[column]
        text = values[col_index]
        if text == "-":
            return
        if hasattr(self.main_interface, '_toggle_weekly_status'):
            self.main_interface._toggle_weekly_status(role_id, row_type)
            self._load_roles()
        else:
            messagebox.showerror("错误", "主界面缺少 _toggle_weekly_status 方法，请更新程序。", parent=self)

    def confirm_complete(self):
        # ===== 完全不变 =====
        selected = self.tree.selection()
        if not selected:
            messagebox.showwarning("提示", "请先选择角色", parent=self)
            return
        do_raid = self.raid_var.get()
        do_alliance = self.alliance_var.get()
        do_iron = self.iron_var.get()
        if not do_raid and not do_alliance and not do_iron:
            messagebox.showwarning("提示", "请至少选择一个任务类型", parent=self)
            return
        count = 0
        for item in selected:
            rid = self.tree.item(item, "tags")[0]
            row = self.db.fetch_one("SELECT weekly_raid_completed, alliance_completed, iron_hand_completed, weekly_limit FROM roles WHERE id=?", (rid,))
            if not row:
                continue
            raid_cur, alliance_cur, iron_cur, limit = row
            updates = []
            if do_raid and not raid_cur:
                updates.append("weekly_raid_completed=1")
            if do_alliance and limit == 600 and not alliance_cur:
                updates.append("alliance_completed=1")
            if do_iron and not iron_cur:
                updates.append("iron_hand_completed=1")
            if updates:
                self.db.execute(f"UPDATE roles SET {','.join(updates)} WHERE id=?", (rid,))
                count += 1
        self.main_interface.update_status_lists()
        self._load_roles()
        messagebox.showinfo("完成", f"已标记 {count} 个角色的任务为完成", parent=self)

    def cancel_selection(self):
        self.tree.selection_remove(self.tree.selection())

    def close_all(self):
        self.destroy()
        if hasattr(self.parent, 'destroy'):
            self.parent.destroy()


# ------------------------ 服务器组合管理对话框 ------------------------
class ServerGroupDialog(tk.Toplevel):
    """服务器组合管理（重构版：树形视图 + 操作面板，合并组合使用下拉列表）"""

    def __init__(self, parent, db: DatabaseManager):
        super().__init__(parent)
        self.parent = parent
        self.db = db
        self.title("服务器组合管理")
        self.geometry("750x650")
        self.minsize(700, 550)
        self.transient(parent)
        self.grab_set()

        self._current_group = None   # 当前选中的组合名称
        self._current_server = None  # 当前选中的服务器名称
        self._group_type_cache = {}  # 缓存组合类型，避免频繁查询

        self._create_widgets()
        self.refresh_tree()
        disable_all_buttons_focus(self)

    # ---------------------- UI 构建 ----------------------
    def _create_widgets(self):
        main_frame = ttk.Frame(self, padding=10)
        main_frame.pack(fill=tk.BOTH, expand=True)

        # 左侧：树形视图
        left_frame = ttk.Frame(main_frame)
        left_frame.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        ttk.Label(left_frame, text="自主合区", font=('Segoe UI', 10, 'bold')).pack(anchor=tk.W, pady=(0, 5))

        self.tree = ttk.Treeview(left_frame, show='tree', selectmode='browse')
        scrollbar = ttk.Scrollbar(left_frame, orient=tk.VERTICAL, command=self.tree.yview)
        self.tree.configure(yscrollcommand=scrollbar.set)
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        self.tree.bind('<<TreeviewSelect>>', self.on_tree_select)

        # 右键菜单
        self.tree_menu = tk.Menu(self, tearoff=0)
        self.tree_menu.add_command(label="添加服务器到组合", command=self.add_servers_to_current_group)
        self.tree_menu.add_command(label="移出服务器", command=self.remove_selected_server)
        self.tree_menu.add_command(label="合并组合到当前组合", command=self.merge_group)
        self.tree_menu.add_command(label="删除组合", command=self.delete_group)
        self.tree.bind("<Button-3>", self.show_tree_menu)

        # 右侧：操作面板
        right_frame = ttk.LabelFrame(main_frame, text="操作", padding=10)
        right_frame.pack(side=tk.RIGHT, fill=tk.Y, padx=10, ipadx=10)

        # 组合名称
        ttk.Label(right_frame, text="组合名称:").pack(anchor=tk.W, pady=(0, 2))
        self.name_entry = ttk.Entry(right_frame, width=25)
        self.name_entry.pack(fill=tk.X, pady=(0, 10))

        # 组合类型（显示/选择）
        type_frame = ttk.Frame(right_frame)
        type_frame.pack(fill=tk.X, pady=5)
        ttk.Label(type_frame, text="组合类型:").pack(side=tk.LEFT)
        self.type_label = ttk.Label(type_frame, text="", foreground="blue", font=('Segoe UI', 10, 'bold'))
        self.type_label.pack(side=tk.LEFT, padx=5)

        # 操作按钮
        btn_frame = ttk.Frame(right_frame)
        btn_frame.pack(fill=tk.X)

        ttk.Button(btn_frame, text="新建组合", command=self.add_group, style="Accent.TButton").pack(fill=tk.X, pady=2)
        ttk.Button(btn_frame, text="更新组合名称", command=self.update_group_name, style="Accent.TButton").pack(fill=tk.X, pady=2)
        ttk.Button(btn_frame, text="删除组合", command=self.delete_group, style="Danger.TButton").pack(fill=tk.X, pady=2)
        ttk.Button(btn_frame, text="添加服务器到组合", command=self.add_servers_to_current_group, style="Accent.TButton").pack(fill=tk.X, pady=2)
        ttk.Button(btn_frame, text="移出选中服务器", command=self.remove_selected_server, style="Danger.TButton").pack(fill=tk.X, pady=2)
        ttk.Button(btn_frame, text="合并组合到当前组合", command=self.merge_group, style="Accent.TButton").pack(fill=tk.X, pady=2)

        ttk.Separator(right_frame, orient='horizontal').pack(fill=tk.X, pady=10)

        ttk.Button(right_frame, text="🔍 合区查询", command=self.open_hequ_query, style="Accent.TButton").pack(fill=tk.X, pady=2)
        ttk.Button(right_frame, text="🔄 刷新", command=self.refresh_tree, style="Accent.TButton").pack(fill=tk.X, pady=2)
        ttk.Button(right_frame, text="关闭", command=self.destroy).pack(fill=tk.X, pady=10)

        self.status_label = ttk.Label(right_frame, text="", foreground="green")
        self.status_label.pack(pady=5)

    # ---------------------- 数据填充 ----------------------
    def refresh_tree(self):
        self.tree.delete(*self.tree.get_children())
        groups = self.db.get_all_group_names()
        if not groups:
            self.tree.insert("", tk.END, text="（暂无组合）", values=())
            self._current_group = None
            self.name_entry.delete(0, tk.END)
            self.type_label.config(text="")
            return

        # 获取每个组合的类型
        for group in groups:
            group_type = self.db.get_group_type(group) or "classic"
            type_display = "经典服" if group_type == "classic" else "共创服"
            group_id = f"group_{group}"
            self.tree.insert("", tk.END, iid=group_id, text=f"📁 {group} [{type_display}]", open=True)
            servers = self.db.get_servers_in_group(group)
            for srv in servers:
                self.tree.insert(group_id, tk.END, text=f"🖥️ {srv}")

        self.tree.selection_remove(self.tree.selection())
        self.name_entry.delete(0, tk.END)
        self.type_label.config(text="")
        self._current_group = None
        self._current_server = None

    # ---------------------- 选择事件 ----------------------
    def on_tree_select(self, event):
        selected = self.tree.selection()
        if not selected:
            self.name_entry.delete(0, tk.END)
            self.type_label.config(text="")
            self._current_group = None
            self._current_server = None
            return

        item = selected[0]
        if item.startswith("group_"):
            group_name = item.replace("group_", "")
            # 去除显示中的类型标签
            if " [" in group_name:
                group_name = group_name.split(" [")[0]
            self._current_group = group_name
            self._current_server = None
            self.name_entry.delete(0, tk.END)
            self.name_entry.insert(0, group_name)
            # 显示类型
            group_type = self.db.get_group_type(group_name) or "classic"
            type_display = "经典服" if group_type == "classic" else "共创服"
            self.type_label.config(text=type_display, foreground="blue" if group_type == "classic" else "green")
        else:
            parent = self.tree.parent(item)
            if parent.startswith("group_"):
                group_name = parent.replace("group_", "")
                if " [" in group_name:
                    group_name = group_name.split(" [")[0]
                self._current_group = group_name
                self._current_server = self.tree.item(item, "text").replace("🖥️ ", "")
                self.name_entry.delete(0, tk.END)
                self.name_entry.insert(0, group_name)
                group_type = self.db.get_group_type(group_name) or "classic"
                type_display = "经典服" if group_type == "classic" else "共创服"
                self.type_label.config(text=type_display, foreground="blue" if group_type == "classic" else "green")
            else:
                self.name_entry.delete(0, tk.END)
                self.type_label.config(text="")
                self._current_group = None
                self._current_server = None

    # ---------------------- 右键菜单 ----------------------
    def show_tree_menu(self, event):
        item = self.tree.identify_row(event.y)
        if not item:
            return
        self.tree.selection_set(item)
        if item.startswith("group_"):
            self.tree_menu.entryconfig("添加服务器到组合", state=tk.NORMAL)
            self.tree_menu.entryconfig("移出服务器", state=tk.DISABLED)
            self.tree_menu.entryconfig("合并组合到当前组合", state=tk.NORMAL)
            self.tree_menu.entryconfig("删除组合", state=tk.NORMAL)
        else:
            parent = self.tree.parent(item)
            if parent.startswith("group_"):
                self.tree_menu.entryconfig("添加服务器到组合", state=tk.DISABLED)
                self.tree_menu.entryconfig("移出服务器", state=tk.NORMAL)
                self.tree_menu.entryconfig("合并组合到当前组合", state=tk.DISABLED)
                self.tree_menu.entryconfig("删除组合", state=tk.DISABLED)
            else:
                return
        self.tree_menu.tk_popup(event.x_root, event.y_root)

    # ---------------------- 辅助方法 ----------------------
    def get_unassigned_servers(self) -> List[str]:
        """获取所有未分配组合的服务器（排除会员甄选服，且根据当前组合类型过滤）"""
        all_servers = self.db.get_all_servers()
        # 排除会员甄选服
        all_servers = [s for s in all_servers if s != VIP_SERVER_NAME]
        assigned = set()
        for group in self.db.get_all_group_names():
            assigned.update(self.db.get_servers_in_group(group))
        unassigned = [s for s in all_servers if s not in assigned]
        return unassigned

    def get_servers_by_type(self, server_list: List[str], group_type: str) -> List[str]:
        """根据组合类型过滤服务器列表：classic -> 非共创服，coop -> 共创服"""
        if group_type == "classic":
            return [s for s in server_list if not self.db.is_server_coop(s)]
        else:  # coop
            return [s for s in server_list if self.db.is_server_coop(s)]

    def select_servers_dialog(self, servers: List[str], title: str) -> List[str]:
        if not servers:
            return []
        win = tk.Toplevel(self)
        win.title(title)
        win.geometry("400x400")
        win.transient(self)
        win.grab_set()

        ttk.Label(win, text="选择服务器（可多选）:", padding=10).pack()
        listbox = tk.Listbox(win, selectmode=tk.MULTIPLE, height=15)
        listbox.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)
        for srv in servers:
            listbox.insert(tk.END, srv)

        result = []

        def confirm():
            indices = listbox.curselection()
            if not indices:
                messagebox.showwarning("提示", "请至少选择一个服务器", parent=win)
                return
            result.extend([listbox.get(i) for i in indices])
            win.destroy()

        btn_frame = ttk.Frame(win)
        btn_frame.pack(pady=10)
        ttk.Button(btn_frame, text="确认", command=confirm, style="Accent.TButton").pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="取消", command=win.destroy).pack(side=tk.LEFT, padx=5)

        win.wait_window()
        return result

    # ---------------------- 核心操作 ----------------------
    def add_group(self):
        """新建组合，需要选择类型"""
        # 弹出类型选择对话框
        type_dialog = tk.Toplevel(self)
        type_dialog.title("选择组合类型")
        type_dialog.geometry("300x150")
        type_dialog.transient(self)
        type_dialog.grab_set()

        ttk.Label(type_dialog, text="请选择组合类型:", font=('Segoe UI', 10, 'bold')).pack(pady=10)
        type_var = tk.StringVar(value="classic")
        frame = ttk.Frame(type_dialog)
        frame.pack(pady=5)
        ttk.Radiobutton(frame, text="经典服组合", variable=type_var, value="classic").pack(side=tk.LEFT, padx=10)
        ttk.Radiobutton(frame, text="共创服组合", variable=type_var, value="coop").pack(side=tk.LEFT, padx=10)

        def type_confirm():
            group_type = type_var.get()
            type_dialog.destroy()
            # 继续创建组合
            name = simpledialog.askstring("新建组合", f"请输入{('经典服' if group_type=='classic' else '共创服')}组合名称:", parent=self)
            if not name:
                return
            if name in self.db.get_all_group_names():
                messagebox.showerror("错误", f"组合 '{name}' 已存在", parent=self)
                return

            unassigned = self.get_unassigned_servers()
            # 根据类型过滤服务器
            available = self.get_servers_by_type(unassigned, group_type)
            if not available:
                messagebox.showinfo("提示", f"没有可用的{'经典服' if group_type=='classic' else '共创服'}服务器，无法创建空组合", parent=self)
                return

            selected = self.select_servers_dialog(available, f"为组合 '{name}' 选择服务器")
            if not selected:
                return

            # 插入组合，设置类型
            for srv in selected:
                self.db.add_server_to_group(name, srv)
            self.db.set_group_type(name, group_type)

            self.refresh_tree()
            self.status_label.config(text=f"组合 '{name}' 已创建（{group_type}），包含 {len(selected)} 个服务器")
            self.after(3000, lambda: self.status_label.config(text=""))

        ttk.Button(type_dialog, text="确认", command=type_confirm, style="Accent.TButton").pack(pady=10)
        type_dialog.bind("<Return>", lambda e: type_confirm())

    def update_group_name(self):
        if not self._current_group:
            messagebox.showwarning("提示", "请先在树中选中一个组合", parent=self)
            return

        new_name = self.name_entry.get().strip()
        if not new_name:
            messagebox.showwarning("输入错误", "名称不能为空", parent=self)
            return
        if new_name == self._current_group:
            return
        if new_name in self.db.get_all_group_names():
            messagebox.showerror("错误", f"名称 '{new_name}' 已存在", parent=self)
            return

        servers = self.db.get_servers_in_group(self._current_group)
        if not servers:
            messagebox.showerror("错误", "组合不能为空，无法重命名", parent=self)
            return

        group_type = self.db.get_group_type(self._current_group) or "classic"
        for srv in servers:
            self.db.remove_server_from_group(srv)
            self.db.add_server_to_group(new_name, srv)
        self.db.set_group_type(new_name, group_type)
        # 删除旧组合名称的记录（已经通过 remove 清空，但可能有残留）
        self.db.delete_group(self._current_group)

        self.refresh_tree()
        self.status_label.config(text=f"组合已重命名为 '{new_name}'")
        self.after(3000, lambda: self.status_label.config(text=""))

    def delete_group(self):
        if not self._current_group:
            messagebox.showwarning("提示", "请先在树中选中一个组合", parent=self)
            return

        if not messagebox.askyesno("确认删除", f"确定要删除组合 '{self._current_group}' 吗？\n其下的服务器将恢复为未分配状态。", parent=self):
            return

        self.db.delete_group(self._current_group)
        self.refresh_tree()
        self.status_label.config(text=f"组合 '{self._current_group}' 已删除")
        self.after(3000, lambda: self.status_label.config(text=""))

    def add_servers_to_current_group(self):
        if not self._current_group:
            messagebox.showwarning("提示", "请先在树中选中一个组合", parent=self)
            return

        group_type = self.db.get_group_type(self._current_group)
        if not group_type:
            messagebox.showerror("错误", "无法获取组合类型", parent=self)
            return

        unassigned = self.get_unassigned_servers()
        # 根据组合类型过滤可用服务器
        available = self.get_servers_by_type(unassigned, group_type)
        if not available:
            type_display = "经典服" if group_type == "classic" else "共创服"
            messagebox.showinfo("提示", f"没有可用的{type_display}服务器可添加", parent=self)
            return

        selected = self.select_servers_dialog(available, f"添加服务器到 '{self._current_group}'")
        if not selected:
            return

        for srv in selected:
            self.db.add_server_to_group(self._current_group, srv)

        self.refresh_tree()
        self.status_label.config(text=f"已添加 {len(selected)} 个服务器到组合 '{self._current_group}'")
        self.after(3000, lambda: self.status_label.config(text=""))

    def remove_selected_server(self):
        if not self._current_server or not self._current_group:
            messagebox.showwarning("提示", "请先在树中选中一个服务器", parent=self)
            return

        if not messagebox.askyesno("确认移出", f"确定将服务器 '{self._current_server}' 从组合 '{self._current_group}' 中移出吗？", parent=self):
            return

        self.db.remove_server_from_group(self._current_server)
        self.refresh_tree()
        self.status_label.config(text=f"已移出服务器 '{self._current_server}'")
        self.after(3000, lambda: self.status_label.config(text=""))

    def merge_group(self):
        """合并另一个组合到当前选中的组合，要求类型相同"""
        if not self._current_group:
            messagebox.showwarning("提示", "请先在树中选中目标组合", parent=self)
            return

        target_type = self.db.get_group_type(self._current_group)
        if not target_type:
            messagebox.showerror("错误", "无法获取目标组合类型", parent=self)
            return

        all_groups = self.db.get_all_group_names()
        other_groups = [g for g in all_groups if g != self._current_group]
        if not other_groups:
            messagebox.showinfo("提示", "没有其他组合可合并", parent=self)
            return

        # 过滤出类型相同的组合
        compatible_groups = []
        for g in other_groups:
            g_type = self.db.get_group_type(g)
            if g_type == target_type:
                compatible_groups.append(g)
        if not compatible_groups:
            type_display = "经典服" if target_type == "classic" else "共创服"
            messagebox.showinfo("提示", f"没有其他{type_display}组合可合并", parent=self)
            return

        # 创建下拉选择对话框
        dialog = tk.Toplevel(self)
        dialog.title("合并组合")
        dialog.geometry("400x150")
        dialog.resizable(False, False)
        dialog.transient(self)
        dialog.grab_set()

        ttk.Label(dialog, text=f"选择要合并到 '{self._current_group}' 的组合:", padding=10).pack()
        selected_var = tk.StringVar()
        combo = ttk.Combobox(dialog, textvariable=selected_var, values=compatible_groups, state="readonly", width=30)
        combo.pack(pady=5)
        combo.current(0)

        result = [None]

        def confirm():
            if not selected_var.get():
                messagebox.showwarning("提示", "请选择一个组合", parent=dialog)
                return
            if not messagebox.askyesno("确认合并",
                                       f"确定将组合 '{selected_var.get()}' 的所有服务器移动到 '{self._current_group}' 并删除 '{selected_var.get()}'？",
                                       parent=dialog):
                return
            result[0] = selected_var.get()
            dialog.destroy()

        btn_frame = ttk.Frame(dialog)
        btn_frame.pack(pady=10)
        ttk.Button(btn_frame, text="确认", command=confirm, style="Accent.TButton").pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="取消", command=dialog.destroy).pack(side=tk.LEFT, padx=5)

        dialog.wait_window()

        source = result[0]
        if not source:
            return

        # 执行合并
        servers = self.db.get_servers_in_group(source)
        for srv in servers:
            self.db.remove_server_from_group(srv)
            self.db.add_server_to_group(self._current_group, srv)
        self.db.delete_group(source)

        self.refresh_tree()
        self.status_label.config(text=f"已合并 '{source}' 到 '{self._current_group}'")
        self.after(3000, lambda: self.status_label.config(text=""))

    # ---------------------- 合区查询 ----------------------
    def open_hequ_query(self):
        query_win = tk.Toplevel(self)
        query_win.title("合区查询")
        query_win.geometry("500x200")
        query_win.resizable(False, False)
        query_win.transient(self)
        query_win.grab_set()

        main_frame = ttk.Frame(query_win, padding=20)
        main_frame.pack(fill=tk.BOTH, expand=True)

        row1 = ttk.Frame(main_frame)
        row1.pack(fill=tk.X, pady=8)
        ttk.Label(row1, text="线路一：稀月地摊", font=('Segoe UI', 11)).pack(side=tk.LEFT)
        url1 = "https://xy.herta3.icu/gameserver"
        ttk.Button(row1, text="打开", command=lambda: self._open_url_and_close(url1, query_win),
                   style="Accent.TButton").pack(side=tk.RIGHT, padx=5)

        row2 = ttk.Frame(main_frame)
        row2.pack(fill=tk.X, pady=8)
        ttk.Label(row2, text="线路二：梦羽AI", font=('Segoe UI', 11)).pack(side=tk.LEFT)
        url2 = "http://www.mengyugame.top/tools/server_merge_lookup.html"
        ttk.Button(row2, text="打开", command=lambda: self._open_url_and_close(url2, query_win),
                   style="Accent.TButton").pack(side=tk.RIGHT, padx=5)

        ttk.Button(main_frame, text="关闭", command=query_win.destroy, style="Accent.TButton").pack(pady=15)

    def _open_url_and_close(self, url, window):
        import webbrowser
        webbrowser.open(url)
        window.destroy()

# ------------------------ 服务器信息内嵌框架 ------------------------
class ServerInfoFrame(ttk.Frame):
    def __init__(self, parent, main_interface):
        super().__init__(parent)
        self.parent = main_interface
        self.db = main_interface.db

        self.search_var = tk.StringVar()
        self.search_var.trace("w", self._on_search_input)
        self.suggestion_window = None
        self.suggestion_listbox = None
        self.suggestion_map = {}

        self.group_by_group = tk.BooleanVar(value=False)
        self.items = []
        self._create_widgets()
        self._refresh_data()
        disable_all_buttons_focus(self)

    def _create_widgets(self):
        top_frame = ttk.Frame(self, padding=10)
        top_frame.pack(fill=tk.X, padx=10, pady=(10, 0))

        search_frame = ttk.Frame(top_frame)
        search_frame.pack(side=tk.LEFT, fill=tk.X, expand=True)
        ttk.Label(search_frame, text="🔍 搜索:").pack(side=tk.LEFT, padx=(0, 5))
        self.search_entry = ttk.Entry(search_frame, textvariable=self.search_var, width=30)
        self.search_entry.pack(side=tk.LEFT, fill=tk.X, expand=True)
        self.clear_btn = ttk.Button(search_frame, text="清除", command=self.clear_search, style="Accent.TButton")
        self.clear_btn.pack(side=tk.LEFT, padx=5)

        self.group_cb = ttk.Checkbutton(top_frame, text="按合区显示", variable=self.group_by_group,
                                        command=self._refresh_data)
        self.group_cb.pack(side=tk.LEFT, padx=10)

        total_gold_frame = ttk.Frame(top_frame)
        total_gold_frame.pack(side=tk.RIGHT)
        ttk.Label(total_gold_frame, text="总可用金条:", font=('Segoe UI', 10, 'bold')).pack(side=tk.LEFT, padx=5)
        self.total_available_gold_label = ttk.Label(total_gold_frame, text="0", font=('Segoe UI', 12, 'bold'), foreground='green')
        self.total_available_gold_label.pack(side=tk.LEFT)
        # 新增日增量标签
        self.daily_change_label = ttk.Label(total_gold_frame, text="日增量: 计算中...", font=('Segoe UI', 11), foreground="#b85c00")
        self.daily_change_label.pack(side=tk.LEFT, padx=10)

        ttk.Label(top_frame, text="💡 输入关键词自动弹出匹配项（服务器/角色），点击跳转", font=('Segoe UI', 8), foreground="gray").pack(anchor=tk.W, pady=(2, 0))

        list_frame = ttk.Frame(self, padding=10)
        list_frame.pack(fill=tk.BOTH, expand=True)

        columns = ("server", "total_roles", "trade_banned_count", "banned_count", "total_gold", "available_gold", "rate")
        self.tree = ttk.Treeview(list_frame, columns=columns, show="headings", height=20, selectmode="browse")
        self.tree.heading("server", text="服务器")
        self.tree.heading("total_roles", text="角色数量")
        self.tree.heading("trade_banned_count", text="禁交易角色数")
        self.tree.heading("banned_count", text="封禁角色数")
        self.tree.heading("total_gold", text="金条总量")
        self.tree.heading("available_gold", text="可用金条总量")
        self.tree.heading("rate", text="金条比例\n(1元=?金条)")
        self.tree.column("server", width=200, anchor="w")
        self.tree.column("total_roles", width=100, anchor="center")
        self.tree.column("trade_banned_count", width=120, anchor="center")
        self.tree.column("banned_count", width=100, anchor="center")
        self.tree.column("total_gold", width=120, anchor="center")
        self.tree.column("available_gold", width=120, anchor="center")
        self.tree.column("rate", width=120, anchor="center")

        scroll_y = ttk.Scrollbar(list_frame, orient=tk.VERTICAL, command=self.tree.yview)
        self.tree.configure(yscrollcommand=scroll_y.set)
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scroll_y.pack(side=tk.RIGHT, fill=tk.Y)

        self.tree.bind("<Double-1>", self._on_item_double_click)

        self.suggestion_window = tk.Toplevel(self)
        self.suggestion_window.withdraw()
        self.suggestion_window.overrideredirect(True)
        self.suggestion_window.configure(bg='white')
        self.suggestion_listbox = tk.Listbox(self.suggestion_window, height=12, font=('Segoe UI', 10),
                                             relief=tk.SUNKEN, borderwidth=1,
                                             activestyle='dotbox', selectmode=tk.SINGLE,
                                             bg='white', fg='black')
        self.suggestion_listbox.pack(fill=tk.BOTH, expand=True)
        self.suggestion_listbox.bind("<<ListboxSelect>>", self._on_suggestion_select)
        self.suggestion_listbox.bind("<Button-1>", self._on_suggestion_click)
        self.suggestion_window.bind("<FocusOut>", lambda e: self._hide_suggestions())
        self.suggestion_window.bind("<Escape>", lambda e: self._hide_suggestions())

        bottom_frame = ttk.Frame(self, padding=10)
        bottom_frame.pack(fill=tk.X, side=tk.BOTTOM)
        left_frame = ttk.Frame(bottom_frame)
        left_frame.pack(side=tk.LEFT, fill=tk.X, expand=True)
        ttk.Label(left_frame, text="※ 查询完成后到合区功能进行合并",
                  font=('Segoe UI', 9, 'italic'), foreground="gray").pack(anchor=tk.W)
        ttk.Label(left_frame, text="※ 合区信息需查询网络",
                  font=('Segoe UI', 9, 'italic'), foreground="gray").pack(anchor=tk.W)
        right_frame = ttk.Frame(bottom_frame)
        right_frame.pack(side=tk.RIGHT, padx=5)
        ttk.Button(right_frame, text="🔍 合区查询",
                   command=self.parent.open_hequ_query,
                   style="Accent.TButton").pack()

    # ---------- 搜索（数据库直接查询，支持合区模式） ----------
    def _on_search_input(self, *args):
        keyword = self.search_var.get().strip()
        if not keyword:
            self._hide_suggestions()
            return

        roles = self.db.fetch_all("""
            SELECT original_name, server
            FROM roles
            WHERE is_group=0 
              AND server != ?
              AND server NOT IN (SELECT server FROM server_meta WHERE is_coop = 1)
              AND (original_name LIKE ? OR name LIKE ?)
            ORDER BY original_name
            LIMIT 50
        """, (VIP_SERVER_NAME, f"%{keyword}%", f"%{keyword}%"))

        servers = self.db.fetch_all("""
            SELECT DISTINCT server
            FROM roles
            WHERE is_group=0 
              AND server != ?
              AND server NOT IN (SELECT server FROM server_meta WHERE is_coop = 1)
              AND server LIKE ?
            ORDER BY server
            LIMIT 20
        """, (VIP_SERVER_NAME, f"%{keyword}%"))

        if not roles and not servers:
            self._hide_suggestions()
            return

        self.suggestion_map.clear()
        self.suggestion_listbox.delete(0, tk.END)

        for name, server in roles:
            display = f"{name} → {server}"
            iid = f"role_{name}_{server}"
            self.suggestion_map[display] = iid
            self.suggestion_listbox.insert(tk.END, display)

        for (server,) in servers:
            display = server
            iid = f"server_{server}"
            self.suggestion_map[display] = iid
            self.suggestion_listbox.insert(tk.END, display)

        if self.suggestion_listbox.size() > 20:
            for i in range(self.suggestion_listbox.size()-1, 19, -1):
                self.suggestion_listbox.delete(i)

        self._show_suggestions()

    def _show_suggestions(self):
        if not self.suggestion_window.winfo_exists():
            return
        x = self.search_entry.winfo_rootx() - self.winfo_rootx()
        y = self.search_entry.winfo_rooty() - self.winfo_rooty() + self.search_entry.winfo_height() + 2
        width = self.search_entry.winfo_width()
        height = min(self.suggestion_listbox.winfo_reqheight(), 300)
        self.suggestion_window.geometry(f"{width}x{height}+{self.winfo_rootx()+x}+{self.winfo_rooty()+y}")
        self.suggestion_window.deiconify()
        self.suggestion_window.lift()

    def _hide_suggestions(self):
        if self.suggestion_window and self.suggestion_window.winfo_exists():
            self.suggestion_window.withdraw()

    def _on_suggestion_select(self, event):
        selection = self.suggestion_listbox.curselection()
        if selection:
            idx = selection[0]
            display = self.suggestion_listbox.get(idx)
            iid = self.suggestion_map.get(display)
            if iid:
                self._jump_to_item(iid)
                self._hide_suggestions()

    def _on_suggestion_click(self, event):
        self._on_suggestion_select(event)

    def _jump_to_item(self, iid):
        if iid.startswith("role_"):
            parts = iid.split("_", 2)
            if len(parts) == 3:
                role_name = parts[1]
                server = parts[2]
                self._open_server_detail_and_highlight(server, role_name)
                return
        elif iid.startswith("server_"):
            server = iid.split("_", 1)[1]
            self._open_server_detail(server)
            return
        else:
            try:
                values = self.tree.item(iid, 'values')
                if values:
                    server = values[0]
                    if server.startswith("【组合】"):
                        self._highlight_item(iid)
                    else:
                        self._open_server_detail(server)
            except:
                pass

    def _open_server_detail(self, server):
        ServerRoleDetailWindow(self, server)

    def _open_server_detail_and_highlight(self, server, role_name):
        ServerRoleDetailWindow(self, server, highlight_role=role_name)

    def _highlight_item(self, item_id, duration=2000):
        for item in self.tree.get_children():
            self.tree.item(item, tags=())
        self.tree.item(item_id, tags=("highlight",))
        self.tree.tag_configure("highlight", background="#FFFACD")
        self.tree.see(item_id)
        self.after(duration, lambda: self.tree.item(item_id, tags=()))

    # ---------- 原有数据刷新与事件 ----------
    def _refresh_data(self):
        yesterday = (datetime.date.today() - datetime.timedelta(days=1)).isoformat()
        roles = self.db.fetch_all("""
            SELECT id, original_name, server, gold, trade_banned, status
            FROM roles
            WHERE is_group = 0 
              AND server != ?
              AND server NOT IN (SELECT server FROM server_meta WHERE is_coop = 1)
        """, (VIP_SERVER_NAME,))

        if self.group_by_group.get():
            group_stats = {}
            daily_change_sum = 0
            total_available_gold = 0
            for rid, original_name, server, gold, trade_banned, status in roles:
                server = server or "未知服务器"
                group_name = self.db.get_group_for_server(server)
                key = group_name if group_name else server
                if key not in group_stats:
                    group_stats[key] = {
                        "total_roles": 0, "trade_banned_count": 0, "banned_count": 0,
                        "total_gold": 0, "available_gold": 0, "is_group": group_name is not None
                    }
                s = group_stats[key]
                s["total_roles"] += 1
                if trade_banned:
                    s["trade_banned_count"] += 1
                if status == Status.BANNED:
                    s["banned_count"] += 1
                s["total_gold"] += gold
                if status != Status.BANNED and not trade_banned:
                    s["available_gold"] += gold
                    total_available_gold += gold
                    yesterday_gold = self.db.get_gold_on_date(rid, yesterday)
                    if yesterday_gold is None:
                        yesterday_gold = 0
                    daily_change_sum += gold - yesterday_gold

            items = []
            total_available_gold = 0
            for key, data in group_stats.items():
                display_name = key if not data["is_group"] else f"【组合】{key}"
                if data["is_group"]:
                    servers_in_group = self.db.get_servers_in_group(key)
                    rate_parts = []
                    for srv in servers_in_group:
                        r = self.db.get_server_rate(srv)
                        if r is not None:
                            rate_parts.append(f"{srv}:1:{r}")
                    if rate_parts:
                        rate_display = ", ".join(rate_parts[:3]) + ("..." if len(rate_parts) > 3 else "")
                    else:
                        rate_display = "-"
                else:
                    rate = self.db.get_server_rate(key)
                    rate_display = f"1:{rate}" if rate else "-"
                items.append((
                    display_name,
                    data["total_roles"],
                    data["trade_banned_count"],
                    data["banned_count"],
                    data["total_gold"],
                    data["available_gold"],
                    rate_display
                ))
                total_available_gold += data["available_gold"]
            items.sort(key=lambda x: x[0])
            self.items = items
            self.total_available_gold_label.config(text=f"{total_available_gold:,}")
            self.daily_change_label.config(text=f"日增量: {daily_change_sum:+,d}")
            for row in self.tree.get_children():
                self.tree.delete(row)
            for row_data in items:
                self.tree.insert("", tk.END, values=row_data)
        else:
            stats = {}
            daily_change_sum = 0
            total_available_gold = 0
            for rid, original_name, server, gold, trade_banned, status in roles:
                server = server or "未知服务器"
                if server not in stats:
                    stats[server] = {
                        "total_roles": 0, "trade_banned_count": 0, "banned_count": 0,
                        "total_gold": 0, "available_gold": 0
                    }
                s = stats[server]
                s["total_roles"] += 1
                if trade_banned:
                    s["trade_banned_count"] += 1
                if status == Status.BANNED:
                    s["banned_count"] += 1
                s["total_gold"] += gold
                if status != Status.BANNED and not trade_banned:
                    s["available_gold"] += gold
                    total_available_gold += gold
                    yesterday_gold = self.db.get_gold_on_date(rid, yesterday)
                    if yesterday_gold is None:
                        yesterday_gold = 0
                    daily_change_sum += gold - yesterday_gold

            items = []
            total_available_gold = 0
            for server, data in stats.items():
                rate = self.db.get_server_rate(server)
                rate_display = f"1:{rate}" if rate else "-"
                items.append((
                    server,
                    data["total_roles"],
                    data["trade_banned_count"],
                    data["banned_count"],
                    data["total_gold"],
                    data["available_gold"],
                    rate_display
                ))
                total_available_gold += data["available_gold"]
            items.sort(key=lambda x: x[0])
            self.items = items
            self.total_available_gold_label.config(text=f"{total_available_gold:,}")
            self.daily_change_label.config(text=f"日增量: {daily_change_sum:+,d}")
            for row in self.tree.get_children():
                self.tree.delete(row)
            for row_data in items:
                self.tree.insert("", tk.END, values=row_data)

        for item in self.tree.get_children():
            self.tree.item(item, tags=())

    def clear_search(self):
        self.search_var.set("")
        self._hide_suggestions()
        for item in self.tree.get_children():
            self.tree.item(item, tags=())

    def _on_item_double_click(self, event):
        item = self.tree.selection()[0] if self.tree.selection() else None
        if not item:
            return
        value = self.tree.item(item, "values")[0]
        if self.group_by_group.get() and value.startswith("【组合】"):
            group_name = value.replace("【组合】", "")
            servers = self.db.get_servers_in_group(group_name)
            if servers:
                GroupServerDetailWindow(self, group_name, servers)
            else:
                messagebox.showinfo("提示", "该组合没有包含任何服务器", parent=self)
        else:
            server = value
            ServerRoleDetailWindow(self, server)

# ------------------------ 共创服角色内嵌框架 ------------------------
class CoopServerInfoFrame(ttk.Frame):
    def __init__(self, parent, main_interface):
        super().__init__(parent)
        self.parent = main_interface
        self.db = main_interface.db

        self.search_var = tk.StringVar()
        self.search_var.trace("w", self._on_search_input)
        self.suggestion_window = None
        self.suggestion_listbox = None
        self.suggestion_map = {}

        self.group_by_group = tk.BooleanVar(value=False)
        self.items = []
        self._create_widgets()
        self._refresh_data()
        disable_all_buttons_focus(self)

    def _create_widgets(self):
        top_frame = ttk.Frame(self, padding=10)
        top_frame.pack(fill=tk.X, padx=10, pady=(10, 0))

        search_frame = ttk.Frame(top_frame)
        search_frame.pack(side=tk.LEFT, fill=tk.X, expand=True)
        ttk.Label(search_frame, text="🔍 搜索:").pack(side=tk.LEFT, padx=(0, 5))
        self.search_entry = ttk.Entry(search_frame, textvariable=self.search_var, width=30)
        self.search_entry.pack(side=tk.LEFT, fill=tk.X, expand=True)
        self.clear_btn = ttk.Button(search_frame, text="清除", command=self.clear_search, style="Accent.TButton")
        self.clear_btn.pack(side=tk.LEFT, padx=5)

        self.group_cb = ttk.Checkbutton(top_frame, text="按合区显示", variable=self.group_by_group,
                                        command=self._refresh_data)
        self.group_cb.pack(side=tk.LEFT, padx=10)

        total_gold_frame = ttk.Frame(top_frame)
        total_gold_frame.pack(side=tk.RIGHT)
        ttk.Label(total_gold_frame, text="总可用金条:", font=('Segoe UI', 10, 'bold')).pack(side=tk.LEFT, padx=5)
        self.total_available_gold_label = ttk.Label(total_gold_frame, text="0", font=('Segoe UI', 12, 'bold'), foreground='green')
        self.total_available_gold_label.pack(side=tk.LEFT)
        self.daily_change_label = ttk.Label(total_gold_frame, text="日增量: 计算中...", font=('Segoe UI', 11), foreground="#b85c00")
        self.daily_change_label.pack(side=tk.LEFT, padx=10)

        ttk.Label(top_frame, text="💡 输入关键词自动弹出匹配项（服务器/角色），点击跳转", font=('Segoe UI', 8), foreground="gray").pack(anchor=tk.W, pady=(2, 0))

        list_frame = ttk.Frame(self, padding=10)
        list_frame.pack(fill=tk.BOTH, expand=True)

        columns = ("server", "total_roles", "trade_banned_count", "banned_count", "total_gold", "available_gold", "rate")
        self.tree = ttk.Treeview(list_frame, columns=columns, show="headings", height=20, selectmode="browse")
        self.tree.heading("server", text="服务器")
        self.tree.heading("total_roles", text="角色数量")
        self.tree.heading("trade_banned_count", text="禁交易角色数")
        self.tree.heading("banned_count", text="封禁角色数")
        self.tree.heading("total_gold", text="金条总量")
        self.tree.heading("available_gold", text="可用金条总量")
        self.tree.heading("rate", text="金条比例\n(1元=?金条)")
        self.tree.column("server", width=200, anchor="w")
        self.tree.column("total_roles", width=100, anchor="center")
        self.tree.column("trade_banned_count", width=120, anchor="center")
        self.tree.column("banned_count", width=100, anchor="center")
        self.tree.column("total_gold", width=120, anchor="center")
        self.tree.column("available_gold", width=120, anchor="center")
        self.tree.column("rate", width=120, anchor="center")

        scroll_y = ttk.Scrollbar(list_frame, orient=tk.VERTICAL, command=self.tree.yview)
        self.tree.configure(yscrollcommand=scroll_y.set)
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scroll_y.pack(side=tk.RIGHT, fill=tk.Y)

        self.tree.bind("<Double-1>", self._on_item_double_click)

        self.suggestion_window = tk.Toplevel(self)
        self.suggestion_window.withdraw()
        self.suggestion_window.overrideredirect(True)
        self.suggestion_window.configure(bg='white')
        self.suggestion_listbox = tk.Listbox(self.suggestion_window, height=12, font=('Segoe UI', 10),
                                             relief=tk.SUNKEN, borderwidth=1,
                                             activestyle='dotbox', selectmode=tk.SINGLE,
                                             bg='white', fg='black')
        self.suggestion_listbox.pack(fill=tk.BOTH, expand=True)
        self.suggestion_listbox.bind("<<ListboxSelect>>", self._on_suggestion_select)
        self.suggestion_listbox.bind("<Button-1>", self._on_suggestion_click)
        self.suggestion_window.bind("<FocusOut>", lambda e: self._hide_suggestions())
        self.suggestion_window.bind("<Escape>", lambda e: self._hide_suggestions())

        bottom_frame = ttk.Frame(self, padding=10)
        bottom_frame.pack(fill=tk.X, side=tk.BOTTOM)
        left_frame = ttk.Frame(bottom_frame)
        left_frame.pack(side=tk.LEFT, fill=tk.X, expand=True)
        ttk.Label(left_frame, text="※ 查询完成后到合区功能进行合并",
                  font=('Segoe UI', 9, 'italic'), foreground="gray").pack(anchor=tk.W)
        ttk.Label(left_frame, text="※ 合区信息需查询网络",
                  font=('Segoe UI', 9, 'italic'), foreground="gray").pack(anchor=tk.W)
        right_frame = ttk.Frame(bottom_frame)
        right_frame.pack(side=tk.RIGHT, padx=5)
        ttk.Button(right_frame, text="🔍 合区查询",
                   command=self.parent.open_hequ_query,
                   style="Accent.TButton").pack()

    # ---------- 搜索（仅查询共创服） ----------
    def _on_search_input(self, *args):
        keyword = self.search_var.get().strip()
        if not keyword:
            self._hide_suggestions()
            return

        roles = self.db.fetch_all("""
            SELECT original_name, server
            FROM roles
            WHERE is_group=0 
              AND server != ?
              AND server IN (SELECT server FROM server_meta WHERE is_coop = 1)
              AND (original_name LIKE ? OR name LIKE ?)
            ORDER BY original_name
            LIMIT 50
        """, (VIP_SERVER_NAME, f"%{keyword}%", f"%{keyword}%"))

        servers = self.db.fetch_all("""
            SELECT DISTINCT server
            FROM roles
            WHERE is_group=0 
              AND server != ?
              AND server IN (SELECT server FROM server_meta WHERE is_coop = 1)
              AND server LIKE ?
            ORDER BY server
            LIMIT 20
        """, (VIP_SERVER_NAME, f"%{keyword}%"))

        if not roles and not servers:
            self._hide_suggestions()
            return

        self.suggestion_map.clear()
        self.suggestion_listbox.delete(0, tk.END)

        for name, server in roles:
            display = f"{name} → {server}"
            iid = f"role_{name}_{server}"
            self.suggestion_map[display] = iid
            self.suggestion_listbox.insert(tk.END, display)

        for (server,) in servers:
            display = server
            iid = f"server_{server}"
            self.suggestion_map[display] = iid
            self.suggestion_listbox.insert(tk.END, display)

        if self.suggestion_listbox.size() > 20:
            for i in range(self.suggestion_listbox.size()-1, 19, -1):
                self.suggestion_listbox.delete(i)

        self._show_suggestions()

    def _show_suggestions(self):
        if not self.suggestion_window.winfo_exists():
            return
        x = self.search_entry.winfo_rootx() - self.winfo_rootx()
        y = self.search_entry.winfo_rooty() - self.winfo_rooty() + self.search_entry.winfo_height() + 2
        width = self.search_entry.winfo_width()
        height = min(self.suggestion_listbox.winfo_reqheight(), 300)
        self.suggestion_window.geometry(f"{width}x{height}+{self.winfo_rootx()+x}+{self.winfo_rooty()+y}")
        self.suggestion_window.deiconify()
        self.suggestion_window.lift()

    def _hide_suggestions(self):
        if self.suggestion_window and self.suggestion_window.winfo_exists():
            self.suggestion_window.withdraw()

    def _on_suggestion_select(self, event):
        selection = self.suggestion_listbox.curselection()
        if selection:
            idx = selection[0]
            display = self.suggestion_listbox.get(idx)
            iid = self.suggestion_map.get(display)
            if iid:
                self._jump_to_item(iid)
                self._hide_suggestions()

    def _on_suggestion_click(self, event):
        self._on_suggestion_select(event)

    def _jump_to_item(self, iid):
        if iid.startswith("role_"):
            parts = iid.split("_", 2)
            if len(parts) == 3:
                role_name = parts[1]
                server = parts[2]
                self._open_server_detail_and_highlight(server, role_name)
                return
        elif iid.startswith("server_"):
            server = iid.split("_", 1)[1]
            self._open_server_detail(server)
            return
        else:
            try:
                values = self.tree.item(iid, 'values')
                if values:
                    server = values[0]
                    if server.startswith("【组合】"):
                        self._highlight_item(iid)
                    else:
                        self._open_server_detail(server)
            except:
                pass

    def _open_server_detail(self, server):
        ServerRoleDetailWindow(self, server)

    def _open_server_detail_and_highlight(self, server, role_name):
        ServerRoleDetailWindow(self, server, highlight_role=role_name)

    def _highlight_item(self, item_id, duration=2000):
        for item in self.tree.get_children():
            self.tree.item(item, tags=())
        self.tree.item(item_id, tags=("highlight",))
        self.tree.tag_configure("highlight", background="#FFFACD")
        self.tree.see(item_id)
        self.after(duration, lambda: self.tree.item(item_id, tags=()))

    # ---------- 数据刷新 ----------
    def _refresh_data(self):
        yesterday = (datetime.date.today() - datetime.timedelta(days=1)).isoformat()
        roles = self.db.fetch_all("""
            SELECT id, original_name, server, gold, trade_banned, status
            FROM roles
            WHERE is_group = 0 
              AND server != ?
              AND server IN (SELECT server FROM server_meta WHERE is_coop = 1)
        """, (VIP_SERVER_NAME,))

        if self.group_by_group.get():
            group_stats = {}
            daily_change_sum = 0
            total_available_gold = 0
            for rid, original_name, server, gold, trade_banned, status in roles:
                server = server or "未知服务器"
                group_name = self.db.get_group_for_server(server)
                key = group_name if group_name else server
                if key not in group_stats:
                    group_stats[key] = {
                        "total_roles": 0, "trade_banned_count": 0, "banned_count": 0,
                        "total_gold": 0, "available_gold": 0, "is_group": group_name is not None
                    }
                s = group_stats[key]
                s["total_roles"] += 1
                if trade_banned:
                    s["trade_banned_count"] += 1
                if status == Status.BANNED:
                    s["banned_count"] += 1
                s["total_gold"] += gold
                if status != Status.BANNED and not trade_banned:
                    s["available_gold"] += gold
                    total_available_gold += gold
                    yesterday_gold = self.db.get_gold_on_date(rid, yesterday)
                    if yesterday_gold is None:
                        yesterday_gold = 0
                    daily_change_sum += gold - yesterday_gold

            items = []
            total_available_gold = 0
            for key, data in group_stats.items():
                display_name = key if not data["is_group"] else f"【组合】{key}"
                if data["is_group"]:
                    servers_in_group = self.db.get_servers_in_group(key)
                    rate_parts = []
                    for srv in servers_in_group:
                        r = self.db.get_server_rate(srv)
                        if r is not None:
                            rate_parts.append(f"{srv}:1:{r}")
                    if rate_parts:
                        rate_display = ", ".join(rate_parts[:3]) + ("..." if len(rate_parts) > 3 else "")
                    else:
                        rate_display = "-"
                else:
                    rate = self.db.get_server_rate(key)
                    rate_display = f"1:{rate}" if rate else "-"
                items.append((
                    display_name,
                    data["total_roles"],
                    data["trade_banned_count"],
                    data["banned_count"],
                    data["total_gold"],
                    data["available_gold"],
                    rate_display
                ))
                total_available_gold += data["available_gold"]
            items.sort(key=lambda x: x[0])
            self.items = items
            self.total_available_gold_label.config(text=f"{total_available_gold:,}")
            self.daily_change_label.config(text=f"日增量: {daily_change_sum:+,d}")
            for row in self.tree.get_children():
                self.tree.delete(row)
            for row_data in items:
                self.tree.insert("", tk.END, values=row_data)
        else:
            stats = {}
            daily_change_sum = 0
            total_available_gold = 0
            for rid, original_name, server, gold, trade_banned, status in roles:
                server = server or "未知服务器"
                if server not in stats:
                    stats[server] = {
                        "total_roles": 0, "trade_banned_count": 0, "banned_count": 0,
                        "total_gold": 0, "available_gold": 0
                    }
                s = stats[server]
                s["total_roles"] += 1
                if trade_banned:
                    s["trade_banned_count"] += 1
                if status == Status.BANNED:
                    s["banned_count"] += 1
                s["total_gold"] += gold
                if status != Status.BANNED and not trade_banned:
                    s["available_gold"] += gold
                    total_available_gold += gold
                    yesterday_gold = self.db.get_gold_on_date(rid, yesterday)
                    if yesterday_gold is None:
                        yesterday_gold = 0
                    daily_change_sum += gold - yesterday_gold

            items = []
            total_available_gold = 0
            for server, data in stats.items():
                rate = self.db.get_server_rate(server)
                rate_display = f"1:{rate}" if rate else "-"
                items.append((
                    server,
                    data["total_roles"],
                    data["trade_banned_count"],
                    data["banned_count"],
                    data["total_gold"],
                    data["available_gold"],
                    rate_display
                ))
                total_available_gold += data["available_gold"]
            items.sort(key=lambda x: x[0])
            self.items = items
            self.total_available_gold_label.config(text=f"{total_available_gold:,}")
            self.daily_change_label.config(text=f"日增量: {daily_change_sum:+,d}")
            for row in self.tree.get_children():
                self.tree.delete(row)
            for row_data in items:
                self.tree.insert("", tk.END, values=row_data)

        for item in self.tree.get_children():
            self.tree.item(item, tags=())

    def clear_search(self):
        self.search_var.set("")
        self._hide_suggestions()
        for item in self.tree.get_children():
            self.tree.item(item, tags=())

    def _on_item_double_click(self, event):
        item = self.tree.selection()[0] if self.tree.selection() else None
        if not item:
            return
        value = self.tree.item(item, "values")[0]
        if self.group_by_group.get() and value.startswith("【组合】"):
            group_name = value.replace("【组合】", "")
            servers = self.db.get_servers_in_group(group_name)
            if servers:
                GroupServerDetailWindow(self, group_name, servers)
            else:
                messagebox.showinfo("提示", "该组合没有包含任何服务器", parent=self)
        else:
            server = value
            ServerRoleDetailWindow(self, server)




# ------------------------ 完成情况面板（内嵌）--------------------
class CompletionPanel(ttk.Frame):
    """周积分完成情况面板（树状图展示：服务器/组合 → 角色，支持按组合查看，差值列在最右侧）"""
    def __init__(self, parent, main_interface):
        super().__init__(parent)
        self.parent = main_interface
        self.db = main_interface.db
        self.search_var = tk.StringVar()
        self.search_var.trace("w", self._on_search_input)
        self.group_by_group = tk.BooleanVar(value=False)
        self._create_widgets()
        self._refresh_data()
        disable_all_buttons_focus(self)

    def _create_widgets(self):
        top_frame = ttk.Frame(self, padding=10)
        top_frame.pack(fill=tk.X)

        # 第一行：搜索框 + 按钮 + 复选框
        row1 = ttk.Frame(top_frame)
        row1.pack(fill=tk.X)
        ttk.Label(row1, text="🔍 搜索:").pack(side=tk.LEFT)
        self.search_entry = ttk.Entry(row1, textvariable=self.search_var, width=30)
        self.search_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=5)

        ttk.Button(row1, text="搜索", command=self._search_first, style="Accent.TButton").pack(side=tk.LEFT, padx=2)
        ttk.Button(row1, text="清除", command=self.clear_search).pack(side=tk.LEFT, padx=2)

        self.group_cb = ttk.Checkbutton(row1, text="按合区显示",
                                        variable=self.group_by_group,
                                        command=self._refresh_data)
        self.group_cb.pack(side=tk.RIGHT, padx=10)

        # 第二行：搜索说明小字
        hint_label = ttk.Label(top_frame,
                               text="💡 输入关键词自动弹出匹配项列表（组合/服务器/角色），点击跳转；「搜索」跳转第一个匹配项",
                               font=('Segoe UI', 8), foreground="gray")
        hint_label.pack(anchor=tk.W, pady=(2, 5))

        # ---------- 下拉建议窗口（Toplevel 独立窗口，避免被覆盖） ----------
        self.suggestion_window = tk.Toplevel(self)
        self.suggestion_window.withdraw()  # 默认隐藏
        self.suggestion_window.overrideredirect(True)  # 去掉边框
        self.suggestion_window.configure(bg='white')

        # Listbox 放在 Toplevel 内
        self.suggestion_listbox = tk.Listbox(self.suggestion_window, height=15, font=('Segoe UI', 10),
                                             relief=tk.SUNKEN, borderwidth=1,
                                             activestyle='dotbox', selectmode=tk.SINGLE,
                                             bg='white', fg='black')
        self.suggestion_listbox.pack(fill=tk.BOTH, expand=True)
        self.suggestion_listbox.bind("<<ListboxSelect>>", self._on_suggestion_select)
        self.suggestion_listbox.bind("<Button-1>", self._on_suggestion_click)

        # 点击窗口外部自动隐藏（绑定主窗口的点击事件）
        self.suggestion_window.bind("<FocusOut>", lambda e: self._hide_suggestions())
        # 按 ESC 键隐藏
        self.suggestion_window.bind("<Escape>", lambda e: self._hide_suggestions())

        self.suggestion_map = {}

        # 树状视图
        container = ttk.Frame(self)
        container.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)

        self.tree = ttk.Treeview(container, show="tree headings", selectmode="browse")
        self.tree.heading("#0", text="服务器 / 角色")
        self.tree.column("#0", width=200, anchor="w")

        columns = ("status", "score", "limit", "completed", "diff")
        self.tree["columns"] = columns
        self.tree.heading("status", text="状态")
        self.tree.heading("score", text="周积分")
        self.tree.heading("limit", text="目标")
        self.tree.heading("completed", text="是否达标")
        self.tree.heading("diff", text="还差")
        self.tree.column("status", width=100, anchor="center")
        self.tree.column("score", width=80, anchor="center")
        self.tree.column("limit", width=80, anchor="center")
        self.tree.column("completed", width=80, anchor="center")
        self.tree.column("diff", width=80, anchor="center")

        scroll_y = ttk.Scrollbar(container, orient=tk.VERTICAL, command=self.tree.yview)
        self.tree.configure(yscrollcommand=scroll_y.set)
        scroll_x = ttk.Scrollbar(container, orient=tk.HORIZONTAL, command=self.tree.xview)
        self.tree.configure(xscrollcommand=scroll_x.set)

        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scroll_y.pack(side=tk.RIGHT, fill=tk.Y)
        scroll_x.pack(side=tk.BOTTOM, fill=tk.X)

        # 颜色标签配置
        self.tree.tag_configure('diff_positive', background='#ffcccc')
        self.tree.tag_configure('diff_nonpositive', background='#ccffcc')
        self.tree.tag_configure('diff_warning', background='#ffff99')
        # ========== 修改点 1：新增橙色标签 ==========
        self.tree.tag_configure('diff_orange', background='#FFB347')   # 橙色背景
        # ============================================
        self.tree.tag_configure('group_gray', background='#555555', foreground='white')
        self.tree.tag_configure('highlight', foreground='red')

        self.tree.bind("<Double-1>", self._on_double_click)

        bottom_frame = ttk.Frame(self)
        bottom_frame.pack(fill=tk.X, pady=5)
        ttk.Label(bottom_frame, text="💡 双击角色查看详情 | 差值>0红色背景，≤0绿色背景，黄色预警（≥2/3目标），橙色预警（≥1/2目标）",
                  font=('Segoe UI', 9), foreground="gray").pack(side=tk.RIGHT)

    def _on_search_input(self, *args):
        keyword = self.search_var.get().strip()
        if not keyword:
            self._hide_suggestions()
            return

        all_nodes = []
        def collect(parent=''):
            for child in self.tree.get_children(parent):
                text = self.tree.item(child, 'text')
                path = text
                if parent:
                    parent_text = self.tree.item(parent, 'text')
                    path = f"{parent_text} → {text}"
                all_nodes.append((child, text, path))
                collect(child)
        collect()

        matches = []
        for iid, text, path in all_nodes:
            if keyword.lower() in text.lower():
                matches.append((iid, path))

        if not matches:
            self._hide_suggestions()
            return

        matches = matches[:20]
        self.suggestion_map.clear()
        self.suggestion_listbox.delete(0, tk.END)
        for iid, path in matches:
            self.suggestion_listbox.insert(tk.END, path)
            self.suggestion_map[path] = iid

        self._show_suggestions()

    def _show_suggestions(self):
        if self.suggestion_window.winfo_exists() and not self.suggestion_window.winfo_ismapped():
            # 计算位置：搜索框下方
            x = self.search_entry.winfo_rootx() - self.winfo_rootx()
            y = self.search_entry.winfo_rooty() - self.winfo_rooty() + self.search_entry.winfo_height() + 2
            width = self.search_entry.winfo_width()
            # 设置 Toplevel 位置和大小
            self.suggestion_window.geometry(f"{width}x{self.suggestion_listbox.winfo_reqheight()}+{self.winfo_rootx()+x}+{self.winfo_rooty()+y}")
            self.suggestion_window.deiconify()
            self.suggestion_window.lift()  # 确保置于最前

    def _hide_suggestions(self):
        if self.suggestion_window.winfo_exists():
            self.suggestion_window.withdraw()

    def _on_suggestion_select(self, event):
        selection = self.suggestion_listbox.curselection()
        if selection:
            idx = selection[0]
            path = self.suggestion_listbox.get(idx)
            iid = self.suggestion_map.get(path)
            if iid:
                self._jump_to_node(iid)
                self._hide_suggestions()

    def _on_suggestion_click(self, event):
        self._on_suggestion_select(event)

    def _jump_to_node(self, iid):
        # 清除所有已存在的高亮
        for item in self.tree.get_children():
            self._remove_highlight(item)
            for child in self.tree.get_children(item):
                self._remove_highlight(child)
                for grandchild in self.tree.get_children(child):
                    self._remove_highlight(grandchild)

        parent = self.tree.parent(iid)
        while parent:
            self.tree.item(parent, open=True)
            parent = self.tree.parent(parent)

        self.tree.see(iid)
        self.tree.selection_set(iid)
        self._add_highlight(iid)

    def _search_first(self):
        keyword = self.search_var.get().strip()
        if not keyword:
            return
        def find_first(node):
            text = self.tree.item(node, 'text')
            if keyword.lower() in text.lower():
                return node
            for child in self.tree.get_children(node):
                result = find_first(child)
                if result:
                    return result
            return None

        for top in self.tree.get_children():
            found = find_first(top)
            if found:
                self._jump_to_node(found)
                break

    def _add_highlight(self, item):
        current = self.tree.item(item, 'tags')
        if isinstance(current, str):
            tags = current.split()
        else:
            tags = list(current) if current else []
        if 'highlight' not in tags:
            tags.append('highlight')
            self.tree.item(item, tags=' '.join(tags))

    def _remove_highlight(self, item):
        current = self.tree.item(item, 'tags')
        if isinstance(current, str):
            tags = current.split()
        else:
            tags = list(current) if current else []
        if 'highlight' in tags:
            tags.remove('highlight')
            self.tree.item(item, tags=' '.join(tags) if tags else '')

    def clear_search(self):
        self.search_var.set("")
        self._hide_suggestions()
        for item in self.tree.get_children():
            self._remove_highlight(item)
            for child in self.tree.get_children(item):
                self._remove_highlight(child)
                for grandchild in self.tree.get_children(child):
                    self._remove_highlight(grandchild)

    def _refresh_data(self):
        for item in self.tree.get_children():
            self.tree.delete(item)

        roles = self.db.fetch_all("""
            SELECT id, original_name, server, status, weekly_score, weekly_limit
            FROM roles
            WHERE is_group=0
              AND status IN (?, ?, ?)
              AND server != ?
              AND server NOT IN (SELECT server FROM server_meta WHERE is_coop = 1)
            ORDER BY server, original_name
        """, (Status.NONE, Status.LOGIN, Status.SPROUT, VIP_SERVER_NAME))

        server_data = {}
        for rid, name, server, status, score, limit in roles:
            server = server or "未知服务器"
            if server not in server_data:
                server_data[server] = []
            limit_val = limit if limit else 600
            score_val = score if score else 0
            diff = max(0, limit_val - score_val)
            completed = score_val >= limit_val
            server_data[server].append((rid, name, status, score_val, limit_val, diff, completed))

        if self.group_by_group.get():
            groups = self.db.get_all_group_names()
            group_servers = {}
            for group in groups:
                servers = self.db.get_servers_in_group(group)
                group_servers[group] = servers
            assigned_servers = set()
            for servers in group_servers.values():
                assigned_servers.update(servers)
            unassigned = [s for s in server_data.keys() if s not in assigned_servers and s != "未知服务器"]

            for group in groups:
                servers_in_group = group_servers.get(group, [])
                total = 0
                incomplete = 0
                for srv in servers_in_group:
                    if srv in server_data:
                        members = server_data[srv]
                        total += len(members)
                        incomplete += sum(1 for _, _, _, _, _, diff, _ in members if diff > 0)
                group_node = self.tree.insert("", "end",
                                              text=f"【组合】{group}  (总{total}人 未完成{incomplete}人)",
                                              open=True, values=("", "", "", "", ""),
                                              tags='group_gray')
                for srv in sorted(servers_in_group):
                    if srv in server_data:
                        members = server_data[srv]
                        total_srv = len(members)
                        incomplete_srv = sum(1 for _, _, _, _, _, diff, _ in members if diff > 0)
                        server_text = f"📁 {srv}  (总{total_srv}人 未完成{incomplete_srv}人)"
                        server_node = self.tree.insert(group_node, "end", text=server_text,
                                                       open=True, values=("", "", "", "", ""))
                        for rid, name, status, score_val, limit_val, diff, completed in members:
                            status_display = status
                            score_display = str(score_val)
                            limit_display = str(limit_val)
                            completed_display = "✅ 是" if completed else "❌ 否"
                            diff_display = str(diff)
                            # ========== 修改点 2：增加橙色条件 ==========
                            if completed:
                                diff_tag = 'diff_nonpositive'
                            elif limit_val > 0 and score_val >= limit_val * 2 / 3:
                                diff_tag = 'diff_warning'
                            elif limit_val > 0 and score_val >= limit_val * 1 / 2:
                                diff_tag = 'diff_orange'      # 新增橙色
                            else:
                                diff_tag = 'diff_positive'
                            # ============================================
                            self.tree.insert(server_node, "end", text=name,
                                             values=(status_display, score_display, limit_display,
                                                     completed_display, diff_display),
                                             tags=f"{rid} {diff_tag}")

            if unassigned:
                total_unassigned = 0
                incomplete_unassigned = 0
                for srv in unassigned:
                    if srv in server_data:
                        members = server_data[srv]
                        total_unassigned += len(members)
                        incomplete_unassigned += sum(1 for _, _, _, _, _, diff, _ in members if diff > 0)
                unassigned_node = self.tree.insert("", "end",
                                                   text=f"【未分组】 (总{total_unassigned}人 未完成{incomplete_unassigned}人)",
                                                   open=True, values=("", "", "", "", ""),
                                                   tags='group_gray')
                for srv in sorted(unassigned):
                    if srv in server_data:
                        members = server_data[srv]
                        total_srv = len(members)
                        incomplete_srv = sum(1 for _, _, _, _, _, diff, _ in members if diff > 0)
                        server_text = f"📁 {srv}  (总{total_srv}人 未完成{incomplete_srv}人)"
                        server_node = self.tree.insert(unassigned_node, "end", text=server_text,
                                                       open=True, values=("", "", "", "", ""))
                        for rid, name, status, score_val, limit_val, diff, completed in members:
                            status_display = status
                            score_display = str(score_val)
                            limit_display = str(limit_val)
                            completed_display = "✅ 是" if completed else "❌ 否"
                            diff_display = str(diff)
                            # ========== 修改点 3：增加橙色条件（与上面相同） ==========
                            if completed:
                                diff_tag = 'diff_nonpositive'
                            elif limit_val > 0 and score_val >= limit_val * 2 / 3:
                                diff_tag = 'diff_warning'
                            elif limit_val > 0 and score_val >= limit_val * 1 / 2:
                                diff_tag = 'diff_orange'
                            else:
                                diff_tag = 'diff_positive'
                            # ========================================================
                            self.tree.insert(server_node, "end", text=name,
                                             values=(status_display, score_display, limit_display,
                                                     completed_display, diff_display),
                                             tags=f"{rid} {diff_tag}")
        else:
            for server, members in server_data.items():
                total = len(members)
                incomplete = sum(1 for _, _, _, _, _, diff, _ in members if diff > 0)
                parent_text = f"📁 {server}  (总{total}人 未完成{incomplete}人)"
                parent_id = self.tree.insert("", tk.END, text=parent_text, open=True,
                                             values=("", "", "", "", ""))
                for rid, name, status, score_val, limit_val, diff, completed in members:
                    status_display = status
                    score_display = str(score_val)
                    limit_display = str(limit_val)
                    completed_display = "✅ 是" if completed else "❌ 否"
                    diff_display = str(diff)
                    # ========== 修改点 4：增加橙色条件（与上面相同） ==========
                    if completed:
                        diff_tag = 'diff_nonpositive'
                    elif limit_val > 0 and score_val >= limit_val * 2 / 3:
                        diff_tag = 'diff_warning'
                    elif limit_val > 0 and score_val >= limit_val * 1 / 2:
                        diff_tag = 'diff_orange'
                    else:
                        diff_tag = 'diff_positive'
                    # ========================================================
                    self.tree.insert(parent_id, tk.END, text=name,
                                     values=(status_display, score_display, limit_display,
                                             completed_display, diff_display),
                                     tags=f"{rid} {diff_tag}")

        for child in self.tree.get_children():
            self.tree.item(child, open=True)

        if self.search_var.get().strip():
            self._on_search_input()

    def _on_double_click(self, event):
        item = self.tree.identify_row(event.y)
        if not item:
            return
        if self.tree.get_children(item):
            return
        tags = self.tree.item(item, 'tags')
        if isinstance(tags, str):
            tags_list = tags.split()
        else:
            tags_list = list(tags) if tags else []
        role_id = None
        for t in tags_list:
            if t.isdigit():
                role_id = int(t)
                break
        if role_id:
            self.parent._show_role_details_by_id(role_id)



# ------------------------ 全局热键管理 ------------------------
class HotkeyManager:
    def __init__(self, parent):
        self.parent = parent
        self.config_path = os.path.join(APP_DATA_DIR, 'hotkeys.json')
        self.hotkeys = self.load_hotkeys()
        self.active = False
        self.listener_thread = None

    def load_hotkeys(self):
        default = {
            "gold": "",
            "weekly": "",
            "import": "",
            "layout": "",
            "show_window": ""      # 新增：唤出主窗口
        }
        if not os.path.exists(self.config_path):
            with open(self.config_path, 'w', encoding='utf-8') as f:
                json.dump(default, f, indent=2, ensure_ascii=False)
            return default
        with open(self.config_path, 'r', encoding='utf-8') as f:
            return json.load(f)

    def save_hotkeys(self):
        with open(self.config_path, 'w', encoding='utf-8') as f:
            json.dump(self.hotkeys, f, indent=2, ensure_ascii=False)

    def register_hotkeys(self):
        if not KEYBOARD_AVAILABLE:
            logging.warning("keyboard 库未安装，无法使用全局热键")
            return
        try:
            keyboard.unhook_all()
            for action, hotkey in self.hotkeys.items():
                if hotkey:
                    if action == "gold":
                        keyboard.add_hotkey(hotkey, self.parent.fetch_gold_data_from_hotkey)
                    elif action == "weekly":
                        keyboard.add_hotkey(hotkey, self.parent.fetch_weekly_score_data_from_hotkey)
                    elif action == "import":
                        keyboard.add_hotkey(hotkey, self.parent.open_import_windows_dialog_from_hotkey)
                    elif action == "layout":
                        keyboard.add_hotkey(hotkey, self.parent.open_window_layout_manager_from_hotkey)
                    elif action == "show_window":   # 新增分支
                        keyboard.add_hotkey(hotkey, self.parent.show_window_from_hotkey)
            logging.info(f"全局热键注册成功: {self.hotkeys}")
        except Exception as e:
            logging.error(f"注册热键失败: {e}")

    def unregister_hotkeys(self):
        if KEYBOARD_AVAILABLE:
            keyboard.unhook_all()

    def set_hotkey(self, action, hotkey):
        self.hotkeys[action] = hotkey
        self.save_hotkeys()
        self.register_hotkeys()

    def start(self):
        if KEYBOARD_AVAILABLE and not self.active:
            self.active = True
            self.register_hotkeys()

    def stop(self):
        if self.active:
            self.active = False
            self.unregister_hotkeys()


# ------------------------ 快捷键设置窗口 ------------------------
class HotkeySettingsWindow(tk.Toplevel):
    def __init__(self, parent, hotkey_manager):
        super().__init__(parent)
        self.parent = parent
        self.hotkey_manager = hotkey_manager
        self.title("快捷键设置")
        self.geometry("550x350")
        self.resizable(False, False)
        self.transient(parent)
        self.grab_set()
        self._create_widgets()
        self._load_current()
        disable_all_buttons_focus(self)

    def _create_widgets(self):
        main_frame = ttk.Frame(self, padding=20)
        main_frame.pack(fill=tk.BOTH, expand=True)
        ttk.Label(main_frame, text="设置全局快捷键（组合键如 Ctrl+Shift+G 等）", font=('Segoe UI', 10, 'bold')).pack(pady=(0,15))

        # 金条
        gold_frame = ttk.Frame(main_frame)
        gold_frame.pack(fill=tk.X, pady=5)
        ttk.Label(gold_frame, text="获取金条数据:", width=15).pack(side=tk.LEFT)
        self.gold_entry = ttk.Entry(gold_frame, width=20)
        self.gold_entry.pack(side=tk.LEFT, padx=5)
        self.gold_entry.bind("<Button-1>", lambda e: self.capture_hotkey("gold"))
        ttk.Label(gold_frame, text="点击文本框后按下组合键", foreground="gray").pack(side=tk.LEFT, padx=5)

        # 周积分
        weekly_frame = ttk.Frame(main_frame)
        weekly_frame.pack(fill=tk.X, pady=5)
        ttk.Label(weekly_frame, text="获取周积分数据:", width=15).pack(side=tk.LEFT)
        self.weekly_entry = ttk.Entry(weekly_frame, width=20)
        self.weekly_entry.pack(side=tk.LEFT, padx=5)
        self.weekly_entry.bind("<Button-1>", lambda e: self.capture_hotkey("weekly"))
        ttk.Label(weekly_frame, text="点击文本框后按下组合键", foreground="gray").pack(side=tk.LEFT, padx=5)

        # 导入角色
        import_frame = ttk.Frame(main_frame)
        import_frame.pack(fill=tk.X, pady=5)
        ttk.Label(import_frame, text="导入角色:", width=15).pack(side=tk.LEFT)
        self.import_entry = ttk.Entry(import_frame, width=20)
        self.import_entry.pack(side=tk.LEFT, padx=5)
        self.import_entry.bind("<Button-1>", lambda e: self.capture_hotkey("import"))
        ttk.Label(import_frame, text="点击文本框后按下组合键", foreground="gray").pack(side=tk.LEFT, padx=5)

        # 新增：打开窗口排布
        layout_frame = ttk.Frame(main_frame)
        layout_frame.pack(fill=tk.X, pady=5)
        ttk.Label(layout_frame, text="打开窗口排布:", width=15).pack(side=tk.LEFT)
        self.layout_entry = ttk.Entry(layout_frame, width=20)
        self.layout_entry.pack(side=tk.LEFT, padx=5)
        self.layout_entry.bind("<Button-1>", lambda e: self.capture_hotkey("layout"))
        ttk.Label(layout_frame, text="点击文本框后按下组合键", foreground="gray").pack(side=tk.LEFT, padx=5)

        # 操作按钮
        btn_frame = ttk.Frame(main_frame)
        btn_frame.pack(fill=tk.X, pady=20)
        ttk.Button(btn_frame, text="保存", command=self.save_settings, style="Accent.TButton").pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="清空", command=self.clear_all_hotkeys, style="Danger.TButton").pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="取消", command=self.destroy).pack(side=tk.LEFT, padx=5)

        self.status_label = ttk.Label(main_frame, text="", foreground="green")
        self.status_label.pack(pady=5)

    def clear_all_hotkeys(self):
        self.gold_entry.delete(0, tk.END)
        self.weekly_entry.delete(0, tk.END)
        self.import_entry.delete(0, tk.END)
        self.layout_entry.delete(0, tk.END)
        self.hotkey_manager.set_hotkey("gold", "")
        self.hotkey_manager.set_hotkey("weekly", "")
        self.hotkey_manager.set_hotkey("import", "")
        self.hotkey_manager.set_hotkey("layout", "")
        self.status_label.config(text="所有快捷键已清空")
        self.after(1500, lambda: self.status_label.config(text=""))

    def _load_current(self):
        hotkeys = self.hotkey_manager.hotkeys
        self.gold_entry.delete(0, tk.END)
        self.gold_entry.insert(0, hotkeys.get("gold", ""))
        self.weekly_entry.delete(0, tk.END)
        self.weekly_entry.insert(0, hotkeys.get("weekly", ""))
        self.import_entry.delete(0, tk.END)
        self.import_entry.insert(0, hotkeys.get("import", ""))
        self.layout_entry.delete(0, tk.END)
        self.layout_entry.insert(0, hotkeys.get("layout", ""))

    def capture_hotkey(self, action):
        self.hotkey_manager.unregister_hotkeys()
        capture_win = tk.Toplevel(self)
        capture_win.title("设置快捷键")
        capture_win.geometry("300x150")
        capture_win.transient(self)
        capture_win.grab_set()
        ttk.Label(capture_win, text="请按下组合键（如 Ctrl+Shift+F）", font=('Segoe UI', 11)).pack(pady=30)
        label = ttk.Label(capture_win, text="", font=('Segoe UI', 12, 'bold'))
        label.pack(pady=10)
        if not KEYBOARD_AVAILABLE:
            messagebox.showerror("错误", "keyboard 库未安装，无法捕获热键", parent=self)
            capture_win.destroy()
            self.hotkey_manager.register_hotkeys()
            return
        def wait_hotkey():
            hotkey = keyboard.read_hotkey(suppress=False)
            capture_win.after(0, lambda: self._hotkey_captured(action, hotkey, capture_win))
        threading.Thread(target=wait_hotkey, daemon=True).start()

    def _hotkey_captured(self, action, hotkey, capture_win):
        capture_win.destroy()
        current_hotkeys = self.hotkey_manager.hotkeys
        conflict_action = None
        for act, hk in current_hotkeys.items():
            if hk == hotkey and act != action:
                conflict_action = act
                break
        if conflict_action:
            messagebox.showerror("快捷键冲突", f"快捷键 {hotkey} 已被用于“{conflict_action}”，请选择其他组合键。", parent=self)
            self.hotkey_manager.register_hotkeys()
            return
        if action == "gold":
            self.gold_entry.delete(0, tk.END)
            self.gold_entry.insert(0, hotkey)
        elif action == "weekly":
            self.weekly_entry.delete(0, tk.END)
            self.weekly_entry.insert(0, hotkey)
        elif action == "import":
            self.import_entry.delete(0, tk.END)
            self.import_entry.insert(0, hotkey)
        elif action == "layout":
            self.layout_entry.delete(0, tk.END)
            self.layout_entry.insert(0, hotkey)
        self.status_label.config(text=f"已设置 {hotkey}")
        self.hotkey_manager.register_hotkeys()

    def save_settings(self):
        gold = self.gold_entry.get().strip()
        weekly = self.weekly_entry.get().strip()
        import_hk = self.import_entry.get().strip()
        layout_hk = self.layout_entry.get().strip()
        non_empty = [h for h in (gold, weekly, import_hk, layout_hk) if h]
        if len(non_empty) != len(set(non_empty)):
            messagebox.showerror("错误", "快捷键不能重复！", parent=self)
            return
        self.hotkey_manager.set_hotkey("gold", gold)
        self.hotkey_manager.set_hotkey("weekly", weekly)
        self.hotkey_manager.set_hotkey("import", import_hk)
        self.hotkey_manager.set_hotkey("layout", layout_hk)
        self.status_label.config(text="设置已保存")
        self.after(1500, self.destroy)


# ------------------------ 更新检查窗口 ------------------------
class UpdateCheckWindow(tk.Toplevel):
    def __init__(self, parent, current_version, check_callback):
        super().__init__(parent)
        self.parent = parent
        self.current_version = current_version
        self.check_callback = check_callback
        self.title("检查更新")
        self.geometry("500x400")
        self.resizable(False, False)
        self.transient(parent)
        self.grab_set()
        self._create_widgets()
        self._start_check()
        disable_all_buttons_focus(self)

    def _create_widgets(self):
        main_frame = ttk.Frame(self, padding=20)
        main_frame.pack(fill=tk.BOTH, expand=True)
        ttk.Label(main_frame, text="版本更新检查", font=('Segoe UI', 14, 'bold')).pack(pady=(0, 10))
        info_frame = ttk.Frame(main_frame)
        info_frame.pack(fill=tk.X, pady=5)
        ttk.Label(info_frame, text=f"当前版本：{self.current_version}", font=('Segoe UI', 11)).pack(side=tk.LEFT)
        self.status_label = ttk.Label(main_frame, text="正在检查更新...", font=('Segoe UI', 10), foreground="blue")
        self.status_label.pack(pady=10)
        self.progress = ttk.Progressbar(main_frame, mode='indeterminate', length=300)
        self.progress.pack(pady=10)
        self.progress.start(10)
        self.result_frame = ttk.Frame(main_frame)
        self.result_frame.pack(fill=tk.BOTH, expand=True, pady=10)
        self.close_btn = ttk.Button(main_frame, text="关闭", command=self.destroy, state=tk.DISABLED)
        self.close_btn.pack(pady=10)

    def _start_check(self):
        def do_check():
            try:
                url = "https://raw.githubusercontent.com/ITANA11/-/main/version.json"
                req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.2"})
                with urllib.request.urlopen(req, timeout=5) as resp:
                    data = json.loads(resp.read().decode('utf-8'))
                    latest = data.get("version", "")
                    changelog = data.get("update_info", data.get("changelog", "无更新说明"))
                    download_url = data.get("download_url", "")
                self.after(0, lambda: self._show_result(latest, changelog, download_url))
            except Exception as e:
                self.after(0, self._show_error, f"检查失败：{str(e)}")
        threading.Thread(target=do_check, daemon=True).start()

    def _show_result(self, latest_version, changelog, download_url):
        self.progress.stop()
        self.progress.pack_forget()
        for widget in self.result_frame.winfo_children():
            widget.destroy()
        if latest_version and latest_version > self.current_version:
            self.status_label.config(text=f"发现新版本 {latest_version}！", foreground="green")
            ttk.Label(self.result_frame, text=f"最新版本：{latest_version}", font=('Segoe UI', 11, 'bold')).pack(anchor=tk.W, pady=2)
            ttk.Label(self.result_frame, text="更新内容：", font=('Segoe UI', 10, 'bold')).pack(anchor=tk.W, pady=(10, 2))
            changelog_text = tk.Text(self.result_frame, height=8, width=50, wrap=tk.WORD, font=('Segoe UI', 10))
            changelog_text.insert(tk.END, changelog)
            changelog_text.config(state=tk.DISABLED)
            changelog_text.pack(fill=tk.BOTH, expand=True, pady=5)
            btn_frame = ttk.Frame(self.result_frame)
            btn_frame.pack(fill=tk.X, pady=10)
            def download():
                import webbrowser
                if download_url:
                    webbrowser.open(download_url)
                else:
                    webbrowser.open("https://github.com/ITANA11/-/releases")
            ttk.Button(btn_frame, text="前往下载", command=download, style="Accent.TButton").pack(side=tk.LEFT, padx=5)
            ttk.Button(btn_frame, text="关闭", command=self.destroy).pack(side=tk.RIGHT, padx=5)
            self.close_btn.config(state=tk.NORMAL)
        else:
            self.status_label.config(text="当前已是最新版本", foreground="green")
            ttk.Label(self.result_frame, text=f"您使用的版本 {self.current_version} 已是最新。", font=('Segoe UI', 11)).pack(pady=20)
            self.close_btn.config(state=tk.NORMAL)

    def _show_error(self, err_msg):
        self.progress.stop()
        self.progress.pack_forget()
        self.status_label.config(text="检查失败", foreground="red")
        ttk.Label(self.result_frame, text=err_msg, foreground="red", wraplength=400).pack(pady=20)
        self.close_btn.config(state=tk.NORMAL)

# ------------------------ 角色详情窗口 ------------------------
class ScheduleConfigManager:
    _instance = None
    def __new__(cls):
        if cls._instance is None:
            cls._instance = super().__new__(cls)
            cls._instance._initialized = False
        return cls._instance

    def __init__(self):
        if self._initialized:
            return
        self._initialized = True
        self.dungeon_list = []
        self.base_date = datetime.date(2026, 6, 1)
        self.weekly_list = ["迷失乐园", "修道院", "鸳鸯鬼戏", "英雄公园", "深渊禁区", "供电厂"]
        self.weekly_base_date = datetime.date(2026, 5, 31)
        self.weekly_duration = 21
        self.alliance_list = ["荒寂戈壁", "遗迹岛屿", "祸起蛛巢"]
        self.alliance_base_date = datetime.date(2026, 5, 10)
        self.alliance_duration = 28
        self._loaded = False
        self._callbacks = []
        self.load_config()

    def register_callback(self, callback):
        if callback not in self._callbacks:
            self._callbacks.append(callback)
        # 如果配置已经加载完成，立即调用回调
        if self._loaded:
            if tk._default_root and tk._default_root.winfo_exists():
                tk._default_root.after(0, callback)
            else:
                callback()

    def load_config(self):
        def fetch():
            try:
                req = urllib.request.Request(DUNGEON_CONFIG_URL, headers={"User-Agent": "Mozilla/5.0"})
                with urllib.request.urlopen(req, timeout=8) as resp:
                    if resp.status != 200:
                        self._loaded = False
                    else:
                        data = json.loads(resp.read().decode('utf-8'))
                        if "dungeonSequence" in data and isinstance(data["dungeonSequence"], list):
                            self.dungeon_list = data["dungeonSequence"]
                            if "baseDate" in data:
                                self.base_date = datetime.datetime.strptime(data["baseDate"], "%Y-%m-%d").date()
                        if "weeklySequence" in data and isinstance(data["weeklySequence"], list):
                            self.weekly_list = data["weeklySequence"]
                            if "weeklyBaseDate" in data:
                                self.weekly_base_date = datetime.datetime.strptime(data["weeklyBaseDate"], "%Y-%m-%d").date()
                            if "weeklyDurationDays" in data:
                                self.weekly_duration = int(data["weeklyDurationDays"])
                        if "allianceSequence" in data and isinstance(data["allianceSequence"], list):
                            self.alliance_list = data["allianceSequence"]
                            if "allianceBaseDate" in data:
                                self.alliance_base_date = datetime.datetime.strptime(data["allianceBaseDate"], "%Y-%m-%d").date()
                            if "allianceDurationDays" in data:
                                self.alliance_duration = int(data["allianceDurationDays"])
                        self._loaded = True
                        if self._callbacks:
                            for cb in self._callbacks:
                                if tk._default_root and tk._default_root.winfo_exists():
                                    tk._default_root.after(0, cb)
                                else:
                                    cb()
            except Exception as e:
                logging.error(f"加载日程配置失败: {e}")
                self._loaded = False
                if self._callbacks:
                    for cb in self._callbacks:
                        if tk._default_root and tk._default_root.winfo_exists():
                            tk._default_root.after(0, cb)
                        else:
                            cb()
        threading.Thread(target=fetch, daemon=True).start()

    def get_dungeon(self, dt: datetime.date) -> str:
        if not self.dungeon_list:
            return "待加载"
        delta = (dt - self.base_date).days
        idx = delta % len(self.dungeon_list)
        return self.dungeon_list[idx]

    def get_weekly(self, dt: datetime.date) -> str:
        if not self.weekly_list:
            return "待加载"
        delta = (dt - self.weekly_base_date).days
        n = len(self.weekly_list)
        idx = (delta // self.weekly_duration) % n
        return self.weekly_list[idx]

    def get_alliance(self, dt: datetime.date) -> str:
        if not self.alliance_list:
            return "待加载"
        delta = (dt - self.alliance_base_date).days
        n = len(self.alliance_list)
        idx = (delta // self.alliance_duration) % n
        return self.alliance_list[idx]

    def is_loaded(self):
        return self._loaded

# 流水日历窗口
class FlowCalendarFrame(ttk.Frame):
    """流水日历面板（嵌入主界面）"""
    def __init__(self, parent, db):
        super().__init__(parent)
        self.master = parent          # 主界面引用
        self.db = db

        self.current_year = datetime.date.today().year
        self.current_month = datetime.date.today().month
        self.selected_date = datetime.date.today()

        self.daily_data = {}
        self.role_daily_data = {}

        self.selected_role_id = None
        self.selected_role_name = None
        self.selected_role_server = None

        self.show_classic = tk.BooleanVar(value=True)
        self.show_coop = tk.BooleanVar(value=True)
        self.show_vip = tk.BooleanVar(value=True)
        self.filter_var = tk.StringVar(value="全部")

        self._create_widgets()
        self._refresh_data()

    def _create_widgets(self):
        # 顶部信息栏
        top_frame = ttk.Frame(self, padding=10)
        top_frame.pack(fill=tk.X)
        self.date_label = ttk.Label(top_frame, font=('Segoe UI', 14, 'bold'))
        self.date_label.pack(side=tk.LEFT)
        self.gold_summary_label = ttk.Label(top_frame, font=('Segoe UI', 12), foreground="#2c6b2c")
        self.gold_summary_label.pack(side=tk.RIGHT)

        main_paned = ttk.PanedWindow(self, orient=tk.HORIZONTAL)
        main_paned.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

        # 左侧日历
        left_frame = ttk.Frame(main_paned)
        main_paned.add(left_frame, weight=3)

        nav_frame = ttk.Frame(left_frame)
        nav_frame.pack(fill=tk.X, pady=5)
        ttk.Button(nav_frame, text="◀", command=self._prev_month, width=3).pack(side=tk.LEFT)
        self.month_label = ttk.Label(nav_frame, font=('Segoe UI', 12, 'bold'), width=15)
        self.month_label.pack(side=tk.LEFT, expand=True)
        ttk.Button(nav_frame, text="▶", command=self._next_month, width=3).pack(side=tk.LEFT)
        ttk.Button(nav_frame, text="今日", command=self._go_today).pack(side=tk.LEFT, padx=5)
        self.clear_role_btn = ttk.Button(nav_frame, text="✕ 清除角色筛选", command=self._clear_role_filter,
                                         style="Danger.TButton")
        self.clear_role_btn.pack(side=tk.RIGHT, padx=5)
        self.clear_role_btn.config(state=tk.DISABLED)

        calendar_container = ttk.Frame(left_frame)
        calendar_container.pack(fill=tk.BOTH, expand=True)
        self.calendar_canvas = tk.Canvas(calendar_container, highlightthickness=0)
        scroll_y = ttk.Scrollbar(calendar_container, orient=tk.VERTICAL, command=self.calendar_canvas.yview)
        self.calendar_canvas.configure(yscrollcommand=scroll_y.set)
        self.calendar_canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scroll_y.pack(side=tk.RIGHT, fill=tk.Y)

        self.calendar_inner = ttk.Frame(self.calendar_canvas)
        self.calendar_canvas.create_window((0, 0), window=self.calendar_inner, anchor="nw")
        self.calendar_inner.bind("<Configure>", self._on_canvas_configure)

        # 右侧控制面板
        right_frame = ttk.Frame(main_paned, width=350)
        main_paned.add(right_frame, weight=1)

        detail_frame = ttk.LabelFrame(right_frame, text="选中日期流水详情", padding=10)
        detail_frame.pack(fill=tk.X, pady=5)
        self.detail_text = tk.Text(detail_frame, height=6, width=30, font=('Segoe UI', 10), state=tk.DISABLED)
        self.detail_text.pack(fill=tk.BOTH, expand=True)

        # 角色流水查询已迁移到 HTML 流水日历主界面。

        # 汇总控制
        control_frame = ttk.LabelFrame(right_frame, text="汇总显示控制", padding=10)
        control_frame.pack(fill=tk.X, pady=10)

        ttk.Checkbutton(control_frame, text="经典服", variable=self.show_classic,
                        command=self._on_filter_change).pack(anchor=tk.W)
        ttk.Checkbutton(control_frame, text="共创服", variable=self.show_coop,
                        command=self._on_filter_change).pack(anchor=tk.W)
        ttk.Checkbutton(control_frame, text="会员服", variable=self.show_vip,
                        command=self._on_filter_change).pack(anchor=tk.W)

        ttk.Label(control_frame, text="筛选（服务器/组合）：").pack(anchor=tk.W, pady=(10,5))
        self.filter_combo = ttk.Combobox(control_frame, textvariable=self.filter_var,
                                         state="readonly", width=25)
        self.filter_combo.pack(fill=tk.X, pady=5)
        self.filter_combo.bind('<<ComboboxSelected>>', self._on_filter_change)

        ttk.Button(control_frame, text="刷新汇总数据", command=self._refresh_data,
                   style="Accent.TButton").pack(fill=tk.X, pady=5)

        # 近30天流水导出已迁移到 HTML 流水日历主界面底部。

        self.status_label = ttk.Label(self, text="就绪", relief=tk.SUNKEN, anchor=tk.W)
        self.status_label.pack(side=tk.BOTTOM, fill=tk.X)

    # ---------- 以下所有方法与原 FlowCalendarWindow 完全一致（仅移除窗口相关设置） ----------
    def _on_canvas_configure(self, event):
        self.calendar_canvas.configure(scrollregion=self.calendar_canvas.bbox("all"))

    def _update_suggestions(self, *args):
        keyword = self.role_search_var.get().strip()
        if not keyword:
            self.suggestion_combobox['values'] = []
            self.suggestions = []
            return
        roles = self.db.fetch_all(
            "SELECT id, original_name, server FROM roles WHERE is_group=0 AND original_name LIKE ? LIMIT 30",
            (f"%{keyword}%",)
        )
        if not roles:
            self.suggestion_combobox['values'] = []
            self.suggestions = []
            return
        self.suggestions = [(rid, name, server) for rid, name, server in roles]
        display_names = [f"{name} ({server})" for _, name, server in roles]
        self.suggestion_combobox['values'] = display_names
        if display_names:
            self.suggestion_combobox.current(0)

    def _on_suggestion_select(self, event):
        self._search_role()

    def _search_role(self):
        selected = self.suggestion_combobox.get()
        if not selected:
            keyword = self.role_search_var.get().strip()
            if not keyword:
                messagebox.showinfo("提示", "请输入角色名或从下拉列表选择", parent=self)
                return
            role = self.db.fetch_one(
                "SELECT id, original_name, server FROM roles WHERE is_group=0 AND original_name=?", (keyword,)
            )
            if not role:
                roles = self.db.fetch_all(
                    "SELECT id, original_name, server FROM roles WHERE is_group=0 AND original_name LIKE ? LIMIT 1",
                    (f"%{keyword}%",)
                )
                if roles:
                    role = roles[0]
                else:
                    messagebox.showinfo("提示", f"未找到角色 '{keyword}'", parent=self)
                    return
            role_id, role_name, server = role
        else:
            display = selected
            for rid, name, server in self.suggestions:
                if f"{name} ({server})" == display:
                    role_id = rid
                    role_name = name
                    break
            else:
                name_part = display.split(" (")[0] if " (" in display else display
                role = self.db.fetch_one(
                    "SELECT id, original_name, server FROM roles WHERE is_group=0 AND original_name=?",
                    (name_part,)
                )
                if role:
                    role_id, role_name, server = role
                else:
                    messagebox.showinfo("提示", "未找到对应的角色", parent=self)
                    return

        self.selected_role_id = role_id
        self.selected_role_name = role_name
        self.selected_role_server = server
        self.clear_role_btn.config(state=tk.NORMAL)
        self.role_info_label.config(text=f"当前筛选: {role_name} ({server})", foreground="blue")

        self._load_role_data()
        self._update_display()

    def _load_role_data(self):
        if self.selected_role_id is None:
            return
        try:
            self.role_daily_data = self.db.get_role_daily_gold_changes(self.selected_role_id, self.current_year, self.current_month)
            if not self.role_daily_data:
                self.status_label.config(text=f"角色 '{self.selected_role_name}' 无历史金条记录")
            else:
                self.status_label.config(text=f"角色 '{self.selected_role_name}' 流水已加载（共 {len(self.role_daily_data)} 天）")
        except Exception as e:
            self.status_label.config(text=f"加载角色流水失败: {str(e)}")
            self.role_daily_data = {}

    def _clear_role_filter(self):
        self.selected_role_id = None
        self.selected_role_name = None
        self.selected_role_server = None
        self.role_daily_data = {}
        self.clear_role_btn.config(state=tk.DISABLED)
        self.role_info_label.config(text="当前筛选: 无", foreground="gray")
        self.role_search_var.set("")
        self.suggestion_combobox.set("")
        self.status_label.config(text="已清除角色筛选")
        self._refresh_data()

    def _refresh_data(self):
        if self.selected_role_id is not None:
            self._load_role_data()
            self._update_display()
            return

        self.status_label.config(text="正在加载汇总数据...")
        self.update_idletasks()

        filter_val = self.filter_var.get()
        server_filter = None
        group_filter = None
        if filter_val and filter_val != "全部":
            if filter_val in self.db.get_all_group_names():
                group_filter = filter_val
            else:
                server_filter = filter_val

        try:
            self.daily_data = self.db.get_daily_gold_changes(
                self.current_year, self.current_month,
                server_filter=server_filter, group_filter=group_filter
            )
            if not self.daily_data:
                self.status_label.config(text="暂无汇总数据（金条历史记录为空）")
            else:
                self.status_label.config(text=f"已加载 {len(self.daily_data)} 天的汇总数据")
        except Exception as e:
            self.status_label.config(text=f"加载汇总数据失败: {str(e)}")
            self.daily_data = {}
            import traceback
            traceback.print_exc()

        self._update_filter_options()
        self._update_display()

    def _update_filter_options(self):
        groups = self.db.get_all_group_names()
        assigned_servers = set()
        for group in groups:
            assigned_servers.update(self.db.get_servers_in_group(group))
        all_servers = set(self.db.get_all_servers())
        unassigned_servers = sorted(all_servers - assigned_servers)
        options = ["全部"] + groups + unassigned_servers
        current = self.filter_var.get()
        self.filter_combo['values'] = options
        if current not in options:
            self.filter_var.set("全部")

    def _update_display(self):
        for widget in self.calendar_inner.winfo_children():
            widget.destroy()

        self.month_label.config(text=f"{self.current_year}年{self.current_month}月")

        today = datetime.date.today()
        if self.selected_role_id is not None:
            gold = self.db.fetch_one("SELECT gold FROM roles WHERE id=?", (self.selected_role_id,))[0]
            self.date_label.config(text=f"📅 {today.strftime('%Y年%m月%d日')}  角色：{self.selected_role_name} ({self.selected_role_server})  金条：{gold:,}")
            self.gold_summary_label.config(text="")
        else:
            self.date_label.config(text=f"📅 {today.strftime('%Y年%m月%d日')}")
            total_gold = self._get_total_gold_by_type()
            self.gold_summary_label.config(
                text=f"经典服：{total_gold['classic']:,}  共创服：{total_gold['coop']:,}  会员服：{total_gold['vip']:,}"
            )

        first_day = datetime.date(self.current_year, self.current_month, 1)
        if self.current_month == 12:
            last_day = datetime.date(self.current_year, 12, 31)
        else:
            last_day = datetime.date(self.current_year, self.current_month + 1, 1) - datetime.timedelta(days=1)
        days_in_month = last_day.day
        first_weekday = (first_day.weekday() + 1) % 7

        weekdays = ["周日", "周一", "周二", "周三", "周四", "周五", "周六"]
        for i, wd in enumerate(weekdays):
            label = ttk.Label(self.calendar_inner, text=wd, font=('Segoe UI', 10, 'bold'))
            label.grid(row=0, column=i, sticky="nsew", padx=2, pady=2)
            self.calendar_inner.columnconfigure(i, weight=1)

        row, col = 1, first_weekday
        for day in range(1, days_in_month + 1):
            cur_date = datetime.date(self.current_year, self.current_month, day)
            cell_frame = ttk.Frame(self.calendar_inner, relief=tk.GROOVE, borderwidth=1)
            cell_frame.grid(row=row, column=col, sticky="nsew", padx=3, pady=3)
            self.calendar_inner.rowconfigure(row, weight=1)

            day_label = ttk.Label(cell_frame, text=str(day), font=('Segoe UI', 10, 'bold'))
            day_label.pack(anchor=tk.NW, padx=3, pady=2)
            if cur_date == today:
                day_label.config(foreground='red')

            if cur_date > today:
                flow_label = ttk.Label(cell_frame, text="", font=('Segoe UI', 8))
                flow_label.pack(anchor=tk.W, padx=3, pady=2)
            else:
                if self.selected_role_id is not None:
                    delta = self.role_daily_data.get(cur_date, 0)
                    text = f"变化: {delta:+,d}"
                    flow_label = ttk.Label(cell_frame, text=text, font=('Segoe UI', 8), foreground="blue")
                    flow_label.pack(anchor=tk.W, padx=3, pady=2)
                else:
                    data = self.daily_data.get(cur_date, {'classic':0, 'coop':0, 'vip':0})
                    lines = []
                    if self.show_classic.get():
                        lines.append(f"经典: {data['classic']:+,d}")
                    if self.show_coop.get():
                        lines.append(f"共创: {data['coop']:+,d}")
                    if self.show_vip.get():
                        lines.append(f"会员: {data['vip']:+,d}")
                    text = "\n".join(lines) if lines else "无显示"
                    flow_label = ttk.Label(cell_frame, text=text, font=('Segoe UI', 8), justify=tk.LEFT)
                    flow_label.pack(anchor=tk.W, padx=3, pady=2)

            cell_frame.bind("<Button-1>", lambda e, d=cur_date: self._on_date_click(d))
            day_label.bind("<Button-1>", lambda e, d=cur_date: self._on_date_click(d))

            col += 1
            if col > 6:
                col = 0
                row += 1

        self.calendar_canvas.update_idletasks()
        self.calendar_canvas.configure(scrollregion=self.calendar_canvas.bbox("all"))

        if today.year == self.current_year and today.month == self.current_month:
            self._on_date_click(today)

    def _on_date_click(self, date):
        self.selected_date = date
        if self.selected_role_id is not None:
            delta = self.role_daily_data.get(date, 0)
            record = self.db.fetch_one(
                "SELECT gold FROM gold_history WHERE role_id=? AND record_date=?",
                (self.selected_role_id, date.isoformat())
            )
            gold_val = record[0] if record else "无记录"
            detail = f"日期：{date.strftime('%Y-%m-%d')}\n"
            detail += f"角色：{self.selected_role_name}\n"
            detail += f"金条变化：{delta:+,d}\n"
            detail += f"当日金条：{gold_val}"
        else:
            data = self.daily_data.get(date, {'classic':0, 'coop':0, 'vip':0})
            detail = f"日期：{date.strftime('%Y-%m-%d')}\n"
            detail += f"经典服变化：{data['classic']:+,d}\n"
            detail += f"共创服变化：{data['coop']:+,d}\n"
            detail += f"会员服变化：{data['vip']:+,d}"
        self.detail_text.config(state=tk.NORMAL)
        self.detail_text.delete(1.0, tk.END)
        self.detail_text.insert(tk.END, detail)
        self.detail_text.config(state=tk.DISABLED)

    def _get_total_gold_by_type(self):
        roles = self.db.fetch_all("SELECT server, gold, status, trade_banned FROM roles WHERE is_group=0")
        total = {'classic':0, 'coop':0, 'vip':0}
        for server, gold, status, trade_banned in roles:
            if status == Status.BANNED or trade_banned:
                continue
            if server == VIP_SERVER_NAME:
                total['vip'] += gold
            elif self.db.is_server_coop(server):
                total['coop'] += gold
            else:
                total['classic'] += gold
        return total

    def _prev_month(self):
        if self.current_month == 1:
            self.current_year -= 1
            self.current_month = 12
        else:
            self.current_month -= 1
        self._refresh_data()

    def _next_month(self):
        if self.current_month == 12:
            self.current_year += 1
            self.current_month = 1
        else:
            self.current_month += 1
        self._refresh_data()

    def _go_today(self):
        today = datetime.date.today()
        self.current_year = today.year
        self.current_month = today.month
        self._refresh_data()

    def _on_filter_change(self):
        if self.selected_role_id is None:
            self._refresh_data()

    # ==================== 导出功能（增强版） ====================
    def _export_csv(self, data_type):
        today = datetime.date.today()
        start_date = today - datetime.timedelta(days=29)
        end_date = today

        # ---- 处理 data_type == 'filter' ----
        if data_type == 'filter':
            filter_val = self.filter_var.get()
            if not filter_val or filter_val == "全部":
                messagebox.showerror("错误", "请先在筛选框中选择一个具体的服务器或组合。", parent=self)
                return

            # 判断是组合还是服务器
            group_names = self.db.get_all_group_names()
            if filter_val in group_names:
                # 组合
                servers_in_group = self.db.get_servers_in_group(filter_val)
                if not servers_in_group:
                    messagebox.showerror("错误", f"组合 '{filter_val}' 下没有服务器。", parent=self)
                    return
                daily_changes, extra_info = self._get_group_daily_changes(filter_val, start_date, end_date)
                type_display = f"组合_{filter_val}"
                include_servers = servers_in_group
            else:
                # 单个服务器
                daily_changes, extra_info = self._get_server_daily_changes(filter_val, start_date, end_date)
                type_display = f"服务器_{filter_val}"
                include_servers = None

            if not daily_changes:
                messagebox.showinfo("提示", f"没有可导出的{type_display}流水数据。", parent=self)
                return

            # 生成CSV并保存（传入 extra_info 用于标注包含服务器）
            self._save_csv(type_display, daily_changes, start_date, end_date, include_servers)
            return

        # ---- 原有导出逻辑（classic, coop, vip, role）----
        if data_type == 'role':
            if self.selected_role_id is None:
                messagebox.showerror("错误", "当前未选中任何角色，请先在搜索框选择角色。", parent=self)
                return
            daily_changes = self._get_role_daily_changes(self.selected_role_id, start_date, end_date)
            type_display = f"角色_{self.selected_role_name}"
        else:
            daily_changes = self._get_type_daily_changes(data_type, start_date, end_date)
            type_map = {'classic': '经典服', 'coop': '共创服', 'vip': '会员服'}
            type_display = type_map.get(data_type, data_type)

        if not daily_changes:
            messagebox.showinfo("提示", f"没有可导出的{type_display}流水数据。", parent=self)
            return

        self._save_csv(type_display, daily_changes, start_date, end_date, include_servers=None)

    def _save_csv(self, type_display, daily_changes, start_date, end_date, include_servers=None):
        """将数据保存为CSV文件，若 include_servers 非空则添加备注行"""
        today = datetime.date.today()

        # 按周组织数据（周一为一周开始）
        days_since_monday = start_date.weekday()  # 0=周一
        week_start = start_date - datetime.timedelta(days=days_since_monday)

        weeks = []
        current_week_start = week_start
        week_num = 1
        while current_week_start <= end_date:
            week_dates = []
            week_values = []
            for i in range(7):
                d = current_week_start + datetime.timedelta(days=i)
                if start_date <= d <= end_date:
                    week_dates.append(d.strftime("%m/%d"))
                    week_values.append(str(daily_changes.get(d, 0)))
                else:
                    week_dates.append("")
                    week_values.append("")
            weeks.append((week_num, week_dates, week_values))
            current_week_start += datetime.timedelta(days=7)
            week_num += 1

        headers = ["周数", "周一", "周二", "周三", "周四", "周五", "周六", "周日"]
        rows = []
        for week_num, dates, values in weeks:
            date_row = [f"第{week_num}周"] + dates
            rows.append(date_row)
            value_row = [""] + values
            rows.append(value_row)

        default_name = f"{type_display}_近30天流水_{today.strftime('%Y%m%d')}.csv"
        file_path = filedialog.asksaveasfilename(
            defaultextension=".csv",
            filetypes=[("CSV文件", "*.csv"), ("所有文件", "*.*")],
            title="保存流水数据",
            initialfile=default_name
        )
        if not file_path:
            return

        try:
            import csv
            with open(file_path, 'w', newline='', encoding='utf-8-sig') as f:
                writer = csv.writer(f)
                writer.writerow(["导出日期", today.strftime("%Y-%m-%d")])
                writer.writerow(["数据范围", f"{start_date.strftime('%Y-%m-%d')} 至 {end_date.strftime('%Y-%m-%d')}"])
                # 如果是组合，添加包含服务器列表
                if include_servers is not None:
                    writer.writerow(["包含服务器", ", ".join(include_servers)])
                writer.writerow([])
                writer.writerow(headers)
                writer.writerows(rows)
            messagebox.showinfo("导出成功", f"已保存到:\n{file_path}", parent=self)
            self.status_label.config(text=f"导出成功: {file_path}")
        except Exception as e:
            messagebox.showerror("导出失败", f"导出出错:\n{str(e)}", parent=self)
            self.status_label.config(text="导出失败")
            logging.error(f"导出CSV失败: {e}")

    def _get_type_daily_changes(self, data_type, start_date, end_date):
        """获取指定类型（classic/coop/vip）在日期范围内的每日变化（汇总）"""
        months = []
        cur = start_date
        while cur <= end_date:
            if (cur.year, cur.month) not in months:
                months.append((cur.year, cur.month))
            cur += datetime.timedelta(days=1)

        all_data = {}
        for year, month in months:
            month_data = self.db.get_daily_gold_changes(year, month)
            for d, changes in month_data.items():
                all_data[d] = changes

        result = {}
        for d, changes in all_data.items():
            if start_date <= d <= end_date:
                if data_type == 'classic':
                    result[d] = changes['classic']
                elif data_type == 'coop':
                    result[d] = changes['coop']
                elif data_type == 'vip':
                    result[d] = changes['vip']
        return result

    def _get_role_daily_changes(self, role_id, start_date, end_date):
        """获取单个角色在日期范围内的每日金条变化"""
        prev_day = start_date - datetime.timedelta(days=1)
        records = self.db.fetch_all(
            "SELECT record_date, gold FROM gold_history WHERE role_id=? AND record_date BETWEEN ? AND ? ORDER BY record_date",
            (role_id, prev_day.isoformat(), end_date.isoformat())
        )
        gold_map = {}
        for date_str, gold in records:
            dt = datetime.datetime.strptime(date_str, '%Y-%m-%d').date()
            gold_map[dt] = gold

        current_gold = self.db.fetch_one("SELECT gold FROM roles WHERE id=?", (role_id,))
        if current_gold:
            gold_map[end_date] = current_gold[0]

        result = {}
        prev_gold = None
        cur = start_date
        while cur <= end_date:
            if cur in gold_map:
                gold_today = gold_map[cur]
                if prev_gold is not None:
                    result[cur] = gold_today - prev_gold
                else:
                    result[cur] = 0
                prev_gold = gold_today
            else:
                result[cur] = 0
            cur += datetime.timedelta(days=1)
        return result

    # ========== 新增：服务器/组合导出辅助方法 ==========
    def _get_server_daily_changes(self, server, start_date, end_date):
        """获取单个服务器的每日变化汇总"""
        months = []
        cur = start_date
        while cur <= end_date:
            if (cur.year, cur.month) not in months:
                months.append((cur.year, cur.month))
            cur += datetime.timedelta(days=1)

        all_data = {}
        for year, month in months:
            month_data = self.db.get_daily_gold_changes(year, month, server_filter=server)
            for d, changes in month_data.items():
                all_data[d] = changes

        # 合并（因为传了 server_filter，返回的只有对应的服务器，但其分类可能是 classic/coop/vip，我们直接取所有变化的总和）
        result = {}
        for d, changes in all_data.items():
            if start_date <= d <= end_date:
                # 计算总和（经典+共创+会员），但该服务器只属于一种类型
                total = changes.get('classic', 0) + changes.get('coop', 0) + changes.get('vip', 0)
                result[d] = total
        return result, None

    def _get_group_daily_changes(self, group_name, start_date, end_date):
        """获取组合的每日变化汇总，并返回包含的服务器列表"""
        servers_in_group = self.db.get_servers_in_group(group_name)
        if not servers_in_group:
            return {}, []

        months = []
        cur = start_date
        while cur <= end_date:
            if (cur.year, cur.month) not in months:
                months.append((cur.year, cur.month))
            cur += datetime.timedelta(days=1)

        all_data = {}
        for year, month in months:
            month_data = self.db.get_daily_gold_changes(year, month, group_filter=group_name)
            for d, changes in month_data.items():
                all_data[d] = changes

        result = {}
        for d, changes in all_data.items():
            if start_date <= d <= end_date:
                total = changes.get('classic', 0) + changes.get('coop', 0) + changes.get('vip', 0)
                result[d] = total
        return result, servers_in_group

    # 外部调用刷新（例如全局刷新时）
    def refresh(self):
        self._refresh_data()


# ---------- 交易之城内嵌面板（替代独立窗口）----------
class TradeCityPanel(ttk.Frame):
    """交易之城内嵌面板（替代独立窗口）"""
    def __init__(self, parent, main_interface):
        super().__init__(parent)
        self.main_interface = main_interface
        self.db = main_interface.db
        self.role_expanded = {}
        self.running = True

        self._create_widgets()
        self._refresh_roles()

        # 启动定时任务
        self._start_timer_thread()
        self._start_auto_refresh()

        # 面板销毁时停止线程
        self.bind("<Destroy>", self._on_destroy)

    # ---------- 定时提醒检查 ----------
    def _start_timer_thread(self):
        def timer_loop():
            while self.running:
                try:
                    self.after(0, self._process_reminders)
                except Exception as e:
                    logging.error(f"定时检查交易提醒失败: {e}")
                time.sleep(60)
        threading.Thread(target=timer_loop, daemon=True).start()

    def _process_reminders(self):
        if not self.running:
            return
        expired_ids = self.db.get_items_to_remove()
        for item_id in expired_ids:
            self.db.remove_item(item_id)
        if expired_ids:
            logging.info(f"自动下架了 {len(expired_ids)} 个过期商品")

        selected = self.db.get_trade_selected_roles()
        for (role_id,) in selected:
            equip_announce, normal_buy = self.db.get_role_reminder_settings(role_id)
            if equip_announce:
                items = self.db.get_items_for_announce_reminder(role_id)
                if items:
                    logging.info(f"角色 {role_id} 有 {len(items)} 个装备需公示提醒，将弹窗")
                for item_id, role_name, item_name, quantity, announce_end in items:
                    try:
                        end_time = datetime.datetime.fromisoformat(announce_end)
                        remaining = int((end_time - datetime.datetime.now()).total_seconds() / 60)
                        if remaining < 0:
                            remaining = 0
                        msg = f"【公示提醒】\n角色「{role_name}」的装备「{item_name}」（数量 {quantity}）\n将在 {remaining} 分钟后结束公示期，可开始购买。"
                        self._show_reminder("公示提醒", msg)
                        logging.info(f"已发送公示提醒: {role_name} - {item_name}")
                    except Exception as e:
                        logging.error(f"公示提醒处理失败: {e}")
            if normal_buy:
                items = self.db.get_items_for_buy_reminder(role_id)
                if items:
                    logging.info(f"角色 {role_id} 有 {len(items)} 个非装备需购买提醒，将弹窗")
                for item_id, role_name, item_name, quantity, expire_time in items:
                    try:
                        end_time = datetime.datetime.fromisoformat(expire_time)
                        remaining = int((end_time - datetime.datetime.now()).total_seconds() / 60)
                        if remaining < 0:
                            remaining = 0
                        msg = f"【购买提醒】\n角色「{role_name}」的非装备商品「{item_name}」（数量 {quantity}）\n将在 {remaining} 分钟后下架，请及时购买！"
                        self._show_reminder("购买提醒", msg)
                        logging.info(f"已发送购买提醒: {role_name} - {item_name}")
                    except Exception as e:
                        logging.error(f"购买提醒处理失败: {e}")

        if expired_ids:
            self._auto_refresh()

    def _show_reminder(self, title, message):
        win = tk.Toplevel(self)
        win.title(title)
        win.geometry("400x200")
        win.transient(self)
        win.grab_set()
        win.resizable(False, False)
        main = ttk.Frame(win, padding=20)
        main.pack(fill=tk.BOTH, expand=True)
        ttk.Label(main, text=message, font=('Segoe UI', 11), wraplength=350, justify=tk.CENTER).pack(expand=True, pady=10)
        btn_frame = ttk.Frame(main)
        btn_frame.pack(pady=10)
        ttk.Button(btn_frame, text="我知道了", command=win.destroy, style="Accent.TButton").pack()
        win.after(5000, win.destroy)

    # ---------- 自动刷新 ----------
    def _start_auto_refresh(self):
        self._auto_refresh()

    def _auto_refresh(self):
        if not self.running:
            return
        for child in self.inner_frame.winfo_children():
            if hasattr(child, 'role_id') and hasattr(child, 'tree'):
                if child.list_frame.winfo_ismapped():
                    self._load_items(child.role_id, child.tree)
        self.after(30000, self._auto_refresh)

    # ---------- UI 构建 ----------
    def _create_widgets(self):
        toolbar = ttk.Frame(self, padding=5)
        toolbar.pack(fill=tk.X, side=tk.TOP)

        left_btn = ttk.Frame(toolbar)
        left_btn.pack(side=tk.LEFT)
        ttk.Button(left_btn, text="➕ 添加在线角色", command=self._add_online_roles, style="Accent.TButton").pack(side=tk.LEFT, padx=5)
        ttk.Button(left_btn, text="🔄 刷新", command=self._refresh_roles, style="Accent.TButton").pack(side=tk.LEFT, padx=5)
        ttk.Button(left_btn, text="🗑️ 移除所有角色", command=self._clear_all_roles, style="Danger.TButton").pack(side=tk.LEFT, padx=5)

        reminder_frame = ttk.Frame(toolbar)
        reminder_frame.pack(side=tk.RIGHT, padx=10)
        ttk.Button(reminder_frame, text="🔔 装备公示提醒角色", command=self._open_equip_reminder_selector,
                   style="Accent.TButton").pack(side=tk.LEFT, padx=5)
        ttk.Button(reminder_frame, text="🔔 非装备购买提醒角色", command=self._open_normal_buy_reminder_selector,
                   style="Accent.TButton").pack(side=tk.LEFT, padx=5)

        self.canvas = tk.Canvas(self, borderwidth=0, highlightthickness=0)
        scrollbar = ttk.Scrollbar(self, orient=tk.VERTICAL, command=self.canvas.yview)
        self.canvas.configure(yscrollcommand=scrollbar.set)
        self.inner_frame = ttk.Frame(self.canvas)
        self.inner_frame.bind("<Configure>", lambda e: self.canvas.configure(scrollregion=self.canvas.bbox("all")))
        self.canvas.create_window((0, 0), window=self.inner_frame, anchor="nw")
        self.canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        self.status_label = ttk.Label(self, text="就绪", relief=tk.SUNKEN, anchor=tk.W)
        self.status_label.pack(side=tk.BOTTOM, fill=tk.X)

    # ---------- 角色卡片 ----------
    def _refresh_roles(self):
        for widget in self.inner_frame.winfo_children():
            widget.destroy()

        selected = self.db.get_trade_selected_roles()
        if not selected:
            ttk.Label(self.inner_frame, text="尚未添加任何角色，点击「添加在线角色」选择。",
                      font=('Segoe UI', 12), foreground="gray").pack(pady=50)
            return

        for (role_id,) in selected:
            role = self.db.fetch_one("SELECT id, original_name, server FROM roles WHERE id=?", (role_id,))
            if not role:
                continue
            rid, name, server = role
            card = self._create_role_card(rid, name, server)
            card.pack(fill=tk.X, padx=10, pady=5)

        self.status_label.config(text=f"共 {len(selected)} 个角色")

    def _create_role_card(self, role_id, role_name, server):
        card = ttk.Frame(self.inner_frame, relief=tk.GROOVE, borderwidth=2, padding=5)
        card.role_id = role_id

        # 标题行
        title_frame = ttk.Frame(card)
        title_frame.pack(fill=tk.X)
        expand_icon = "▼" if self.role_expanded.get(role_id, True) else "▶"
        title_label = ttk.Label(title_frame, text=f"{expand_icon} {role_name} ({server})",
                                font=('Segoe UI', 10, 'bold'), cursor="hand2")
        title_label.pack(side=tk.LEFT)
        title_label.bind("<Button-1>", lambda e, rid=role_id: self._toggle_expand(rid))

        btn_frame = ttk.Frame(title_frame)
        btn_frame.pack(side=tk.RIGHT)

        equip_ann, normal_buy = self.db.get_role_reminder_settings(role_id)
        equip_var = tk.BooleanVar(value=equip_ann)
        normal_var = tk.BooleanVar(value=normal_buy)

        def save_equip():
            self.db.set_role_reminder_settings(role_id, equip_announce=equip_var.get())
        def save_normal():
            self.db.set_role_reminder_settings(role_id, normal_buy=normal_var.get())

        ttk.Checkbutton(btn_frame, text="🔔装备公示", variable=equip_var, command=save_equip).pack(side=tk.LEFT, padx=5)
        ttk.Checkbutton(btn_frame, text="🔔非装备购买", variable=normal_var, command=save_normal).pack(side=tk.LEFT, padx=5)

        ttk.Button(btn_frame, text="➕ 添加商品", command=lambda: self._add_item_dialog(role_id),
                   style="Accent.TButton").pack(side=tk.LEFT, padx=2)
        ttk.Button(btn_frame, text="🗑️ 移除角色", command=lambda: self._remove_role(role_id),
                   style="Danger.TButton").pack(side=tk.LEFT, padx=2)

        list_frame = ttk.Frame(card)
        list_frame.pack(fill=tk.BOTH, expand=True, pady=(5,0))
        card.list_frame = list_frame

        columns = ("item", "type", "price", "quantity", "total", "announce_left", "trade_left", "status", "note")
        tree = ttk.Treeview(list_frame, columns=columns, show="headings", height=5)
        tree.heading("item", text="物品名")
        tree.heading("type", text="类型")
        tree.heading("price", text="单价")
        tree.heading("quantity", text="数量")
        tree.heading("total", text="总价")
        tree.heading("announce_left", text="公示期剩余")
        tree.heading("trade_left", text="交易期剩余")
        tree.heading("status", text="状态")
        tree.heading("note", text="备注")
        tree.column("item", width=140)
        tree.column("type", width=60)
        tree.column("price", width=70)
        tree.column("quantity", width=50)
        tree.column("total", width=80)
        tree.column("announce_left", width=100)
        tree.column("trade_left", width=100)
        tree.column("status", width=70)
        tree.column("note", width=130)

        scroll_y = ttk.Scrollbar(list_frame, orient=tk.VERTICAL, command=tree.yview)
        tree.configure(yscrollcommand=scroll_y.set)
        tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scroll_y.pack(side=tk.RIGHT, fill=tk.Y)

        tree.bind("<Button-3>", lambda e, tree=tree: self._show_item_context_menu(e, tree))
        tree.bind("<Double-1>", lambda e, tree=tree: self._on_item_double_click(e, tree))

        card.tree = tree
        self._load_items(role_id, tree)

        if not self.role_expanded.get(role_id, True):
            list_frame.pack_forget()

        return card

    def _toggle_expand(self, role_id):
        current = self.role_expanded.get(role_id, True)
        self.role_expanded[role_id] = not current
        for child in self.inner_frame.winfo_children():
            if hasattr(child, 'role_id') and child.role_id == role_id:
                if self.role_expanded[role_id]:
                    child.list_frame.pack(fill=tk.BOTH, expand=True, pady=(5,0))
                    self._load_items(role_id, child.tree)
                else:
                    child.list_frame.pack_forget()
                break

    def _load_items(self, role_id, tree):
        for item in tree.get_children():
            tree.delete(item)
        items = self.db.get_trade_items(role_id)
        now = datetime.datetime.now()
        for row in items:
            item_id, name, price, quantity, status, note, item_type, announce_end, expire, shelf = row
            total = price * quantity
            type_display = "装备" if item_type == "equipment" else "普通"

            ann_left = ""
            trade_left = ""
            current_status = status
            if status == "selling":
                if item_type == "equipment" and announce_end:
                    try:
                        ann_end = datetime.datetime.fromisoformat(announce_end)
                        if now < ann_end:
                            ann_sec = (ann_end - now).total_seconds()
                            ann_left = self._format_time(ann_sec)
                            current_status = "公示中"
                        else:
                            ann_left = "已结束"
                            if now < datetime.datetime.fromisoformat(expire):
                                trade_sec = (datetime.datetime.fromisoformat(expire) - now).total_seconds()
                                trade_left = self._format_time(trade_sec)
                                current_status = "交易中"
                            else:
                                trade_left = "已过期"
                                current_status = "已过期"
                    except:
                        ann_left = "错误"
                else:
                    try:
                        exp = datetime.datetime.fromisoformat(expire)
                        if now < exp:
                            trade_sec = (exp - now).total_seconds()
                            trade_left = self._format_time(trade_sec)
                            current_status = "交易中"
                        else:
                            trade_left = "已过期"
                            current_status = "已过期"
                    except:
                        trade_left = "错误"

                if item_type == "equipment" and announce_end:
                    try:
                        if now >= datetime.datetime.fromisoformat(announce_end) and now < datetime.datetime.fromisoformat(expire):
                            trade_sec = (datetime.datetime.fromisoformat(expire) - now).total_seconds()
                            trade_left = self._format_time(trade_sec)
                            current_status = "交易中"
                    except:
                        pass
                if current_status == "已过期":
                    pass
            else:
                current_status = status

            if item_type != "equipment":
                ann_left = "-"

            tree.insert("", tk.END, iid=str(item_id),
                        values=(name, type_display, price, quantity, total, ann_left, trade_left, current_status, note or ""))

    @staticmethod
    def _format_time(seconds):
        if seconds < 0:
            return "已过期"
        days = int(seconds // 86400)
        hours = int((seconds % 86400) // 3600)
        minutes = int((seconds % 3600) // 60)
        if days > 0:
            return f"{days}天{hours}时"
        elif hours > 0:
            return f"{hours}时{minutes}分"
        else:
            return f"{minutes}分"

    # ---------- 右键菜单 ----------
    def _show_item_context_menu(self, event, tree):
        item = tree.identify_row(event.y)
        if not item:
            return
        menu = tk.Menu(self, tearoff=0)
        menu.add_command(label="删除商品", command=lambda: self._delete_item(item, tree))
        menu.tk_popup(event.x_root, event.y_root)

    def _delete_item(self, item_iid, tree):
        item_id = int(item_iid)
        if messagebox.askyesno("确认删除", "确定要删除此商品吗？", parent=self):
            self.db.delete_trade_item(item_id)
            role_id = None
            for child in self.inner_frame.winfo_children():
                if hasattr(child, 'tree') and child.tree == tree:
                    role_id = child.role_id
                    break
            if role_id is not None:
                self._load_items(role_id, tree)
            self.status_label.config(text="商品已删除")

    # ---------- 双击编辑 ----------
    def _on_item_double_click(self, event, tree):
        item_iid = tree.identify_row(event.y)
        if not item_iid:
            return
        item_id = int(item_iid)
        self._edit_item_dialog(item_id, tree)

    # ---------- 添加商品对话框 ----------
    def _add_item_dialog(self, role_id):
        dialog = tk.Toplevel(self)
        dialog.title("添加商品")
        dialog.geometry("550x500")
        dialog.transient(self)
        dialog.grab_set()

        main = ttk.Frame(dialog, padding=20)
        main.pack(fill=tk.BOTH, expand=True)

        ttk.Label(main, text="物品名称:").grid(row=0, column=0, sticky=tk.W, pady=5)
        name_entry = ttk.Entry(main, width=30)
        name_entry.grid(row=0, column=1, pady=5, columnspan=2)

        ttk.Label(main, text="类型:").grid(row=1, column=0, sticky=tk.W, pady=5)
        type_var = tk.StringVar(value="normal")
        equip_btn = ttk.Radiobutton(main, text="装备", variable=type_var, value="equipment")
        equip_btn.grid(row=1, column=1, sticky=tk.W, padx=5)
        normal_btn = ttk.Radiobutton(main, text="非装备", variable=type_var, value="normal")
        normal_btn.grid(row=1, column=2, sticky=tk.W, padx=5)

        ttk.Label(main, text="单价 (金条):").grid(row=2, column=0, sticky=tk.W, pady=5)
        price_entry = ttk.Entry(main, width=30)
        price_entry.grid(row=2, column=1, pady=5, columnspan=2)

        ttk.Label(main, text="数量:").grid(row=3, column=0, sticky=tk.W, pady=5)
        qty_entry = ttk.Entry(main, width=30)
        qty_entry.grid(row=3, column=1, pady=5, columnspan=2)

        time_frame = ttk.LabelFrame(main, text="剩余时间设置", padding=10)
        time_frame.grid(row=4, column=0, columnspan=3, sticky=tk.W+tk.E, pady=10)

        time_widgets = {}

        def build_time_ui(item_type):
            for child in time_frame.winfo_children():
                child.destroy()
            if item_type == "equipment":
                ttk.Label(time_frame, text="公示期剩余:", font=('Segoe UI', 9, 'bold')).grid(row=0, column=0, sticky=tk.W, padx=5, pady=5)
                ttk.Label(time_frame, text="小时:").grid(row=1, column=0, sticky=tk.W, padx=5)
                ann_h_spin = ttk.Spinbox(time_frame, from_=0, to=999, width=6)
                ann_h_spin.grid(row=1, column=1, sticky=tk.W, padx=5)
                ann_h_spin.delete(0, tk.END)
                ann_h_spin.insert(0, "8")
                ttk.Label(time_frame, text="分钟:").grid(row=2, column=0, sticky=tk.W, padx=5)
                ann_m_spin = ttk.Spinbox(time_frame, from_=0, to=59, width=6)
                ann_m_spin.grid(row=2, column=1, sticky=tk.W, padx=5)
                ann_m_spin.delete(0, tk.END)
                ann_m_spin.insert(0, "0")

                ttk.Label(time_frame, text="交易期剩余:", font=('Segoe UI', 9, 'bold')).grid(row=0, column=2, sticky=tk.W, padx=5, pady=5)
                ttk.Label(time_frame, text="小时:").grid(row=1, column=2, sticky=tk.W, padx=5)
                trade_h_spin = ttk.Spinbox(time_frame, from_=0, to=999, width=6)
                trade_h_spin.grid(row=1, column=3, sticky=tk.W, padx=5)
                trade_h_spin.delete(0, tk.END)
                trade_h_spin.insert(0, "24")
                ttk.Label(time_frame, text="分钟:").grid(row=2, column=2, sticky=tk.W, padx=5)
                trade_m_spin = ttk.Spinbox(time_frame, from_=0, to=59, width=6)
                trade_m_spin.grid(row=2, column=3, sticky=tk.W, padx=5)
                trade_m_spin.delete(0, tk.END)
                trade_m_spin.insert(0, "0")

                time_widgets['ann_h'] = ann_h_spin
                time_widgets['ann_m'] = ann_m_spin
                time_widgets['trade_h'] = trade_h_spin
                time_widgets['trade_m'] = trade_m_spin
            else:
                ttk.Label(time_frame, text="交易期剩余:", font=('Segoe UI', 9, 'bold')).grid(row=0, column=0, sticky=tk.W, padx=5, pady=5)
                ttk.Label(time_frame, text="小时:").grid(row=1, column=0, sticky=tk.W, padx=5)
                trade_h_spin = ttk.Spinbox(time_frame, from_=0, to=999, width=6)
                trade_h_spin.grid(row=1, column=1, sticky=tk.W, padx=5)
                trade_h_spin.delete(0, tk.END)
                trade_h_spin.insert(0, "24")
                ttk.Label(time_frame, text="分钟:").grid(row=2, column=0, sticky=tk.W, padx=5)
                trade_m_spin = ttk.Spinbox(time_frame, from_=0, to=59, width=6)
                trade_m_spin.grid(row=2, column=1, sticky=tk.W, padx=5)
                trade_m_spin.delete(0, tk.END)
                trade_m_spin.insert(0, "0")
                time_widgets['trade_h'] = trade_h_spin
                time_widgets['trade_m'] = trade_m_spin

        build_time_ui(type_var.get())

        def on_type_change(*args):
            build_time_ui(type_var.get())
        type_var.trace("w", on_type_change)

        ttk.Label(main, text="备注:").grid(row=5, column=0, sticky=tk.W, pady=5)
        note_entry = ttk.Entry(main, width=30)
        note_entry.grid(row=5, column=1, pady=5, columnspan=2)

        def save():
            name = name_entry.get().strip()
            price = price_entry.get().strip()
            qty = qty_entry.get().strip()
            note = note_entry.get().strip()
            item_type = type_var.get()

            if not name or not price or not qty:
                messagebox.showwarning("输入错误", "请填写完整信息", parent=dialog)
                return
            try:
                price = int(price)
                qty = int(qty)
            except ValueError:
                messagebox.showwarning("输入错误", "价格和数量必须是整数", parent=dialog)
                return

            if item_type == "equipment":
                try:
                    ann_h = int(time_widgets['ann_h'].get() or 0)
                    ann_m = int(time_widgets['ann_m'].get() or 0)
                    trade_h = int(time_widgets['trade_h'].get() or 0)
                    trade_m = int(time_widgets['trade_m'].get() or 0)
                except ValueError:
                    messagebox.showwarning("输入错误", "请输入有效的时间数字", parent=dialog)
                    return
                self.db.add_trade_item(role_id, name, price, qty, item_type, note,
                                       announce_hours=ann_h, announce_minutes=ann_m,
                                       trade_hours=trade_h, trade_minutes=trade_m)
            else:
                try:
                    trade_h = int(time_widgets['trade_h'].get() or 0)
                    trade_m = int(time_widgets['trade_m'].get() or 0)
                except ValueError:
                    messagebox.showwarning("输入错误", "请输入有效的时间数字", parent=dialog)
                    return
                self.db.add_trade_item(role_id, name, price, qty, item_type, note,
                                       trade_hours=trade_h, trade_minutes=trade_m)

            dialog.destroy()
            self._refresh_roles()
            self.status_label.config(text=f"已添加商品 '{name}' ({'装备' if item_type=='equipment' else '非装备'})")

        btn_frame = ttk.Frame(main)
        btn_frame.grid(row=6, column=0, columnspan=3, pady=20)
        ttk.Button(btn_frame, text="保存", command=save, style="Accent.TButton").pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="取消", command=dialog.destroy).pack(side=tk.LEFT, padx=5)

    # ---------- 编辑商品对话框 ----------
    def _edit_item_dialog(self, item_id, tree):
        row = self.db.fetch_one(
            "SELECT id, item_name, price, quantity, item_type, note, announce_end_time, expire_time FROM trade_items WHERE id=?",
            (item_id,)
        )
        if not row:
            return
        item_id, name, price, quantity, item_type, note, announce_end, expire = row
        price = int(price)
        quantity = int(quantity)

        dialog = tk.Toplevel(self)
        dialog.title("编辑商品")
        dialog.geometry("550x500")
        dialog.transient(self)
        dialog.grab_set()

        main = ttk.Frame(dialog, padding=20)
        main.pack(fill=tk.BOTH, expand=True)

        ttk.Label(main, text="物品名称:").grid(row=0, column=0, sticky=tk.W, pady=5)
        name_entry = ttk.Entry(main, width=30)
        name_entry.grid(row=0, column=1, pady=5, columnspan=2)
        name_entry.insert(0, name)

        ttk.Label(main, text="类型:").grid(row=1, column=0, sticky=tk.W, pady=5)
        type_var = tk.StringVar(value=item_type)
        equip_btn = ttk.Radiobutton(main, text="装备", variable=type_var, value="equipment")
        equip_btn.grid(row=1, column=1, sticky=tk.W, padx=5)
        normal_btn = ttk.Radiobutton(main, text="非装备", variable=type_var, value="normal")
        normal_btn.grid(row=1, column=2, sticky=tk.W, padx=5)

        ttk.Label(main, text="单价 (金条):").grid(row=2, column=0, sticky=tk.W, pady=5)
        price_entry = ttk.Entry(main, width=30)
        price_entry.grid(row=2, column=1, pady=5, columnspan=2)
        price_entry.insert(0, str(price))

        ttk.Label(main, text="数量:").grid(row=3, column=0, sticky=tk.W, pady=5)
        qty_entry = ttk.Entry(main, width=30)
        qty_entry.grid(row=3, column=1, pady=5, columnspan=2)
        qty_entry.insert(0, str(quantity))

        time_frame = ttk.LabelFrame(main, text="剩余时间设置", padding=10)
        time_frame.grid(row=4, column=0, columnspan=3, sticky=tk.W+tk.E, pady=10)

        time_widgets = {}

        def build_time_ui(item_type):
            for child in time_frame.winfo_children():
                child.destroy()
            now = datetime.datetime.now()

            if item_type == "equipment":
                ann_remain_h, ann_remain_m = 0, 0
                trade_remain_h, trade_remain_m = 0, 0
                if announce_end:
                    try:
                        end = datetime.datetime.fromisoformat(announce_end)
                        if end > now:
                            delta = end - now
                            ann_remain_h = int(delta.total_seconds() // 3600)
                            ann_remain_m = int((delta.total_seconds() % 3600) // 60)
                    except:
                        pass
                if expire:
                    try:
                        end = datetime.datetime.fromisoformat(expire)
                        if end > now:
                            delta = end - now
                            trade_remain_h = int(delta.total_seconds() // 3600)
                            trade_remain_m = int((delta.total_seconds() % 3600) // 60)
                    except:
                        pass

                ttk.Label(time_frame, text="公示期剩余:", font=('Segoe UI', 9, 'bold')).grid(row=0, column=0, sticky=tk.W, padx=5, pady=5)
                ttk.Label(time_frame, text="小时:").grid(row=1, column=0, sticky=tk.W, padx=5)
                ann_h_spin = ttk.Spinbox(time_frame, from_=0, to=999, width=6)
                ann_h_spin.grid(row=1, column=1, sticky=tk.W, padx=5)
                ann_h_spin.delete(0, tk.END)
                ann_h_spin.insert(0, str(ann_remain_h))
                ttk.Label(time_frame, text="分钟:").grid(row=2, column=0, sticky=tk.W, padx=5)
                ann_m_spin = ttk.Spinbox(time_frame, from_=0, to=59, width=6)
                ann_m_spin.grid(row=2, column=1, sticky=tk.W, padx=5)
                ann_m_spin.delete(0, tk.END)
                ann_m_spin.insert(0, str(ann_remain_m))

                ttk.Label(time_frame, text="交易期剩余:", font=('Segoe UI', 9, 'bold')).grid(row=0, column=2, sticky=tk.W, padx=5, pady=5)
                ttk.Label(time_frame, text="小时:").grid(row=1, column=2, sticky=tk.W, padx=5)
                trade_h_spin = ttk.Spinbox(time_frame, from_=0, to=999, width=6)
                trade_h_spin.grid(row=1, column=3, sticky=tk.W, padx=5)
                trade_h_spin.delete(0, tk.END)
                trade_h_spin.insert(0, str(trade_remain_h))
                ttk.Label(time_frame, text="分钟:").grid(row=2, column=2, sticky=tk.W, padx=5)
                trade_m_spin = ttk.Spinbox(time_frame, from_=0, to=59, width=6)
                trade_m_spin.grid(row=2, column=3, sticky=tk.W, padx=5)
                trade_m_spin.delete(0, tk.END)
                trade_m_spin.insert(0, str(trade_remain_m))

                time_widgets['ann_h'] = ann_h_spin
                time_widgets['ann_m'] = ann_m_spin
                time_widgets['trade_h'] = trade_h_spin
                time_widgets['trade_m'] = trade_m_spin
            else:
                trade_remain_h, trade_remain_m = 0, 0
                if expire:
                    try:
                        end = datetime.datetime.fromisoformat(expire)
                        if end > now:
                            delta = end - now
                            trade_remain_h = int(delta.total_seconds() // 3600)
                            trade_remain_m = int((delta.total_seconds() % 3600) // 60)
                    except:
                        pass
                ttk.Label(time_frame, text="交易期剩余:", font=('Segoe UI', 9, 'bold')).grid(row=0, column=0, sticky=tk.W, padx=5, pady=5)
                ttk.Label(time_frame, text="小时:").grid(row=1, column=0, sticky=tk.W, padx=5)
                trade_h_spin = ttk.Spinbox(time_frame, from_=0, to=999, width=6)
                trade_h_spin.grid(row=1, column=1, sticky=tk.W, padx=5)
                trade_h_spin.delete(0, tk.END)
                trade_h_spin.insert(0, str(trade_remain_h))
                ttk.Label(time_frame, text="分钟:").grid(row=2, column=0, sticky=tk.W, padx=5)
                trade_m_spin = ttk.Spinbox(time_frame, from_=0, to=59, width=6)
                trade_m_spin.grid(row=2, column=1, sticky=tk.W, padx=5)
                trade_m_spin.delete(0, tk.END)
                trade_m_spin.insert(0, str(trade_remain_m))
                time_widgets['trade_h'] = trade_h_spin
                time_widgets['trade_m'] = trade_m_spin

        build_time_ui(item_type)

        def on_type_change(*args):
            build_time_ui(type_var.get())
        type_var.trace("w", on_type_change)

        ttk.Label(main, text="备注:").grid(row=5, column=0, sticky=tk.W, pady=5)
        note_entry = ttk.Entry(main, width=30)
        note_entry.grid(row=5, column=1, pady=5, columnspan=2)
        if note:
            note_entry.insert(0, note)

        def save():
            new_name = name_entry.get().strip()
            new_price = price_entry.get().strip()
            new_qty = qty_entry.get().strip()
            new_note = note_entry.get().strip()
            new_type = type_var.get()

            if not new_name or not new_price or not new_qty:
                messagebox.showwarning("输入错误", "请填写完整信息", parent=dialog)
                return
            try:
                new_price = int(new_price)
                new_qty = int(new_qty)
            except ValueError:
                messagebox.showwarning("输入错误", "价格和数量必须是整数", parent=dialog)
                return

            if new_type == "equipment":
                try:
                    ann_h = int(time_widgets['ann_h'].get() or 0)
                    ann_m = int(time_widgets['ann_m'].get() or 0)
                    trade_h = int(time_widgets['trade_h'].get() or 0)
                    trade_m = int(time_widgets['trade_m'].get() or 0)
                except ValueError:
                    messagebox.showwarning("输入错误", "请输入有效的时间数字", parent=dialog)
                    return
                self.db.update_trade_item(item_id, new_name, new_price, new_qty, new_type, new_note,
                                          announce_hours=ann_h, announce_minutes=ann_m,
                                          trade_hours=trade_h, trade_minutes=trade_m)
            else:
                try:
                    trade_h = int(time_widgets['trade_h'].get() or 0)
                    trade_m = int(time_widgets['trade_m'].get() or 0)
                except ValueError:
                    messagebox.showwarning("输入错误", "请输入有效的时间数字", parent=dialog)
                    return
                self.db.update_trade_item(item_id, new_name, new_price, new_qty, new_type, new_note,
                                          trade_hours=trade_h, trade_minutes=trade_m)

            dialog.destroy()
            # 更新该卡片的数据
            role_id = None
            for child in self.inner_frame.winfo_children():
                if hasattr(child, 'tree') and child.tree == tree:
                    role_id = child.role_id
                    break
            if role_id is not None:
                self._load_items(role_id, tree)
            self.status_label.config(text=f"商品 '{new_name}' 已更新")

        btn_frame = ttk.Frame(main)
        btn_frame.grid(row=6, column=0, columnspan=3, pady=20)
        ttk.Button(btn_frame, text="保存", command=save, style="Accent.TButton").pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="取消", command=dialog.destroy).pack(side=tk.LEFT, padx=5)

    # ---------- 角色管理 ----------
    def _add_online_roles(self):
        if not WIN32_AVAILABLE:
            messagebox.showerror("功能不可用", "需要 Windows 系统和 pywin32", parent=self)
            return
        windows = gw.getAllWindows()
        online_roles = []
        for win in windows:
            if "明日之后" in win.title and win.visible:
                title = win.title
                if ".crdownload" in title.lower():
                    continue
                role_name, server, _scene = parse_game_window_title(title)
                if role_name and server:
                    online_roles.append((role_name, server))
        if not online_roles:
            messagebox.showinfo("提示", "没有找到任何在线角色", parent=self)
            return
        available = []
        for rname, srv in online_roles:
            row = self.db.fetch_one("SELECT id FROM roles WHERE original_name=? AND server=? AND is_group=0", (rname, srv))
            if row:
                rid = row[0]
                exist = self.db.fetch_one("SELECT 1 FROM trade_selected_roles WHERE role_id=?", (rid,))
                if not exist:
                    available.append((rid, rname, srv))
        if not available:
            messagebox.showinfo("提示", "所有在线角色都已添加到交易之城", parent=self)
            return
        select_dialog = tk.Toplevel(self)
        select_dialog.title("选择要添加的角色")
        select_dialog.geometry("400x400")
        select_dialog.transient(self)
        select_dialog.grab_set()
        ttk.Label(select_dialog, text="请选择要添加的角色（可多选）:", padding=10).pack()
        listbox = tk.Listbox(select_dialog, selectmode=tk.MULTIPLE, font=('Segoe UI', 11))
        listbox.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)
        for rid, name, srv in available:
            listbox.insert(tk.END, f"{name} ({srv})")
        def confirm():
            selected_indices = listbox.curselection()
            if not selected_indices:
                messagebox.showwarning("提示", "请至少选择一个角色", parent=select_dialog)
                return
            count = 0
            for idx in selected_indices:
                rid, name, srv = available[idx]
                self.db.add_trade_selected_role(rid)
                count += 1
            select_dialog.destroy()
            self._refresh_roles()
            self.status_label.config(text=f"成功添加 {count} 个角色")
        btn_frame = ttk.Frame(select_dialog)
        btn_frame.pack(pady=10)
        ttk.Button(btn_frame, text="确认添加", command=confirm, style="Accent.TButton").pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="取消", command=select_dialog.destroy).pack(side=tk.LEFT, padx=5)

    def _remove_role(self, role_id):
        if messagebox.askyesno("确认移除", "确定将此角色从交易之城中移除吗？\n（商品数据将保留，但不再显示）", parent=self):
            self.db.remove_trade_selected_role(role_id)
            self._refresh_roles()
            self.status_label.config(text="角色已移除")

    def _clear_all_roles(self):
        if messagebox.askyesno("确认清空", "确定移除所有角色吗？", parent=self):
            selected = self.db.get_trade_selected_roles()
            for (rid,) in selected:
                self.db.remove_trade_selected_role(rid)
            self._refresh_roles()
            self.status_label.config(text="已清空所有角色")

    # ---------- 多选提醒设置 ----------
    def _open_equip_reminder_selector(self):
        self._open_reminder_selector("equip_announce", "装备公示提醒角色选择")
    def _open_normal_buy_reminder_selector(self):
        self._open_reminder_selector("normal_buy", "非装备购买提醒角色选择")

    def _open_reminder_selector(self, remind_type, title):
        selected_roles = self.db.get_trade_selected_roles()
        if not selected_roles:
            messagebox.showinfo("提示", "请先添加角色到交易之城", parent=self)
            return
        role_info = []
        for (rid,) in selected_roles:
            role = self.db.fetch_one("SELECT original_name, server FROM roles WHERE id=?", (rid,))
            if role:
                name, server = role
                equip, normal = self.db.get_role_reminder_settings(rid)
                current = equip if remind_type == "equip_announce" else normal
                role_info.append((rid, name, server, current))
        win = tk.Toplevel(self)
        win.title(title)
        win.geometry("500x500")
        win.transient(self)
        win.grab_set()
        win.resizable(False, False)
        main = ttk.Frame(win, padding=10)
        main.pack(fill=tk.BOTH, expand=True)
        ttk.Label(main, text="勾选需要接收提醒的角色：", font=('Segoe UI', 10, 'bold')).pack(anchor=tk.W, pady=5)
        tree_frame = ttk.Frame(main)
        tree_frame.pack(fill=tk.BOTH, expand=True, pady=5)
        columns = ("select", "role", "server")
        tree = ttk.Treeview(tree_frame, columns=columns, show="headings", height=12)
        tree.heading("select", text="选择", anchor="center")
        tree.heading("role", text="角色名", anchor="w")
        tree.heading("server", text="服务器", anchor="w")
        tree.column("select", width=60, anchor="center")
        tree.column("role", width=200, anchor="w")
        tree.column("server", width=150, anchor="w")
        scroll_y = ttk.Scrollbar(tree_frame, orient=tk.VERTICAL, command=tree.yview)
        tree.configure(yscrollcommand=scroll_y.set)
        tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scroll_y.pack(side=tk.RIGHT, fill=tk.Y)
        vars_dict = {}
        for rid, name, server, current in role_info:
            var = tk.BooleanVar(value=current)
            vars_dict[rid] = var
            tree.insert("", tk.END, iid=str(rid), values=("☑" if current else "☐", name, server))
            tree.tag_bind(str(rid), "<Button-1>", lambda e, rid=rid, tree=tree: self._toggle_checkbox(e, rid, tree, vars_dict))
        btn_frame = ttk.Frame(main)
        btn_frame.pack(fill=tk.X, pady=10)
        left_btn_frame = ttk.Frame(btn_frame)
        left_btn_frame.pack(side=tk.LEFT)
        ttk.Button(left_btn_frame, text="全选", command=lambda: self._select_all(tree, vars_dict, True), style="Accent.TButton").pack(side=tk.LEFT, padx=5)
        ttk.Button(left_btn_frame, text="全不选", command=lambda: self._select_all(tree, vars_dict, False), style="Accent.TButton").pack(side=tk.LEFT, padx=5)
        right_btn_frame = ttk.Frame(btn_frame)
        right_btn_frame.pack(side=tk.RIGHT)
        ttk.Button(right_btn_frame, text="确认", command=lambda: self._confirm_reminder_selection(win, remind_type, vars_dict), style="Success.TButton").pack(side=tk.RIGHT, padx=5)
        ttk.Button(right_btn_frame, text="取消", command=win.destroy, style="Accent.TButton").pack(side=tk.RIGHT, padx=5)

    def _select_all(self, tree, vars_dict, value):
        for rid, var in vars_dict.items():
            var.set(value)
            tree.set(str(rid), "select", "☑" if value else "☐")

    def _confirm_reminder_selection(self, win, remind_type, vars_dict):
        for rid, var in vars_dict.items():
            if remind_type == "equip_announce":
                self.db.set_role_reminder_settings(rid, equip_announce=var.get())
            else:
                self.db.set_role_reminder_settings(rid, normal_buy=var.get())
        win.destroy()
        self._refresh_roles()
        self.status_label.config(text="提醒设置已更新")

    def _toggle_checkbox(self, event, rid, tree, vars_dict):
        item = tree.identify_row(event.y)
        if not item:
            return
        col = tree.identify_column(event.x)
        if col == "#1":
            var = vars_dict[rid]
            var.set(not var.get())
            tree.set(item, "select", "☑" if var.get() else "☐")

    # ---------- 面板销毁 ----------
    def _on_destroy(self, event):
        self.running = False


class ServerManagerSelector(tk.Toplevel):
    """服务器管理选择窗口：提供合区和共创服标记入口"""
    def __init__(self, parent):
        super().__init__(parent)
        self.parent = parent
        self.title("服务器管理")
        self.geometry("300x180")
        self.resizable(False, False)
        self.transient(parent)
        self.grab_set()

        main_frame = ttk.Frame(self, padding=20)
        main_frame.pack(fill=tk.BOTH, expand=True)

        ttk.Label(main_frame, text="请选择要执行的操作：", font=('Segoe UI', 11, 'bold')).pack(pady=(0, 15))

        ttk.Button(main_frame, text="🗂️ 合区（组合管理）", 
                   command=self._open_hequ,
                   style="Accent.TButton").pack(fill=tk.X, pady=5)

        ttk.Button(main_frame, text="🏷️ 共创服标记", 
                   command=self._open_coop,
                   style="Accent.TButton").pack(fill=tk.X, pady=5)

        ttk.Button(main_frame, text="取消", command=self.destroy).pack(pady=15)

        disable_all_buttons_focus(self)

    def _open_hequ(self):
        """打开合区（服务器组合管理）窗口"""
        self.destroy()  # 先关闭选择窗口
        self.parent.open_server_group_manager()

    def _open_coop(self):
        """打开共创服标记窗口"""
        self.destroy()  # 先关闭选择窗口
        self.parent.open_coop_manager()
# ------------------------ 主界面类（MainInterface）--------------------
class MainInterface(tk.Tk, GroupOperationsMixin):
    def __init__(self, db: DatabaseManager, data_collector):
        super().__init__()
        self.db = db
        self.data_collector = data_collector

        self.db.initialize_yesterday_gold_for_all()

        try:
            self.db.execute("UPDATE roles SET snapshot_gold = gold")
            logging.info("金条快照初始化完成（snapshot_gold = gold）")
        except Exception as e:
            logging.error(f"金条快照初始化失败: {e}")
        # ============================================================

        self._status_frames: Dict[str, tk.Listbox] = {}
        self._row_mapping = {}
        self._highlight_after = None
        self.today_login_manager = TodayLoginManager(self.db)
        self.hotkey_manager = HotkeyManager(self)
        # 用于跟踪所有打开的流水日历窗口
        self.flow_calendar_windows = [] 

        # 折叠状态集合
        self.collapsed_roles = set()

        # 排序方式变量
        self.sort_by = tk.StringVar(value="按名称")

        # 新增：导航按钮存储（用于高亮当前页面对应按钮）
        self.nav_buttons = {}

        self.weekly_task_panel = None  # 新增：用于管理周常任务面板

        self.settings_frame = None   # 新增

        # ========== 新增：回归布局搜索相关变量 ==========
        self.regression_search_var = tk.StringVar()
        self.regression_suggestion_window = None
        self.regression_suggestion_listbox = None
        self.regression_suggestion_map = {}
        # ===============================================

        # 日程配置管理器（用于主界面顶部显示）
        self.schedule_manager = ScheduleConfigManager()
        self.schedule_manager.register_callback(self._update_top_right_info)

        # 加载用户设置（包括关闭行为设置）
        self.settings = self.load_settings()
        
        # 新增：根据设置隐藏控制台窗口
        self._apply_auto_hide_console()

        try:
            icon_path = self.get_icon_path()
            if icon_path and os.path.exists(icon_path):
                self.iconbitmap(icon_path)
        except Exception as e:
            logging.error(f"设置图标失败: {e}")

        self._setup_ui()
        self.update_status_lists()
        self.today_login_manager.start_scanning(lambda: self.after(0, self.update_today_login_list))
        self.update_today_login_list()
        self._check_and_perform_weekly_reset_on_startup()
        self.schedule_daily_gold_snapshot()
        if KEYBOARD_AVAILABLE:
            self.hotkey_manager.start()

        self.bind_all("<Return>", self._on_enter_key)

        # 自动检查更新
        if self.settings.get("auto_check_update", True):
            self.after(1000, self.check_for_updates)
        self.after(1500, self._show_version30_notice)



        # 设置任务栏图标独立（避免多个 Python 程序共用图标）
        try:
            import ctypes
            ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID('RoleManager.App')
        except:
            pass

        # 启动后稍等，激活窗口（确保任务栏图标响应点击）
        self.after(500, self._activate_window)

        # 设置关闭按钮行为：弹窗询问最小化或退出（根据设置）
        self.protocol("WM_DELETE_WINDOW", self._on_close)

        disable_all_buttons_focus(self)

        # 同步自启动状态（可选）
        if self.settings.get("autostart", False) != self.is_autostart_enabled():
            self.set_autostart(self.settings["autostart"], show_message=False)

        # 启动后自查清理
        self.after(1000, self._auto_cleanup_invalid_servers)

        # 创建系统托盘图标（仅 Windows，且 win32 可用）
        if sys.platform == 'win32' and WIN32_AVAILABLE:
            self.create_tray_icon()
    
    
    # ==================== 初始化辅助方法 ====================
    def _apply_auto_hide_console(self):
        """启动时根据设置自动隐藏控制台（不关闭）"""
        if not sys.platform.startswith('win'):
            return
        if self.settings.get("hide_console", False):
            try:
                import ctypes
                user32 = ctypes.windll.user32
                kernel32 = ctypes.windll.kernel32
                hwnd = kernel32.GetConsoleWindow()
                if hwnd:
                    user32.ShowWindow(hwnd, 0)  # SW_HIDE
                    logging.info("根据用户设置已隐藏控制台窗口")
            except Exception as e:
                logging.warning(f"隐藏控制台失败: {e}")

    def _auto_cleanup_invalid_servers(self):
        try:
            keyword = "明日之后的服务器"
            deleted = self.db.cleanup_invalid_server(keyword)
            if deleted > 0:
                self.update_status_lists()
                messagebox.showinfo("自查清理", f"已自动删除 {deleted} 个属于无效服务器（{keyword}）的角色。\n这些服务器已被移除。", parent=self)
                logging.warning(f"自动清理了 {deleted} 个角色，服务器包含 '{keyword}'")
            else:
                logging.info("自动自查无需清理。")
        except Exception as e:
            logging.error(f"自动自查清理失败: {e}")

    def _calculate_total_available_gold(self) -> int:
        total = 0
        roles = self.db.fetch_all("""
            SELECT id, is_group, status, trade_banned
            FROM roles WHERE parent_group_id = 0
        """)
        for role_id, is_group, status, trade_banned in roles:
            if is_group:
                members = self.db.fetch_all(
                    "SELECT gold, status, trade_banned FROM roles WHERE parent_group_id = ? AND is_group = 0",
                    (role_id,)
                )
                for gold, mstatus, mtrade in members:
                    if mstatus != Status.BANNED and not mtrade:
                        total += gold
            else:
                if status != Status.BANNED and not trade_banned:
                    row = self.db.fetch_one("SELECT gold FROM roles WHERE id = ?", (role_id,))
                    if row:
                        total += row[0]
        return total

    def close_console(self):
        """关闭当前程序的控制台窗口（Windows）"""
        if not sys.platform.startswith('win'):
            return
        try:
            import ctypes
            kernel32 = ctypes.windll.kernel32
            if kernel32.GetConsoleWindow():
                kernel32.FreeConsole()
                logging.info("用户手动关闭控制台窗口")
                return True
            else:
                logging.info("没有发现控制台窗口，可能已经关闭")
                return False
        except Exception as e:
            logging.error(f"关闭控制台失败：{e}")
            return False


    def _show_version30_notice(self):
        notice_file = os.path.join(APP_DATA_DIR, 'notice_v56_shown')
        if not os.path.exists(notice_file):
            messagebox.showinfo("提示", "新版本集成了云端副本日历，副本信息将自动从 Gitee 更新。", parent=self)
            try:
                with open(notice_file, 'w') as f:
                    f.write('1')
            except Exception as e:
                logging.error(f"无法创建提示标记文件: {e}")

    def get_icon_path(self):
        current_dir = os.path.dirname(os.path.abspath(__file__))
        icon_path = os.path.join(current_dir, 'app_icon.ico')
        if os.path.exists(icon_path):
            return icon_path
        app_data_icon = os.path.join(APP_DATA_DIR, 'app_icon.ico')
        if os.path.exists(app_data_icon):
            return app_data_icon
        if hasattr(sys, '_MEIPASS'):
            meipass_icon = os.path.join(sys._MEIPASS, 'app_icon.ico')
            if os.path.exists(meipass_icon):
                return meipass_icon
        return None

    def _on_enter_key(self, event):
        focus = self.focus_get()
        if focus and isinstance(focus, tk.Button):
            focus.invoke()

    def manual_check_updates(self):
        UpdateCheckWindow(self, CURRENT_VERSION, self.check_for_updates)

    def open_free_scan_download(self):
        import webbrowser
        webbrowser.open("https://gitee.com/opguess/idv-login/releases#release")

    def check_for_updates(self):
        def _check():
            try:
                url = "https://raw.githubusercontent.com/ITANA11/-/main/version.json"
                req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.2"})
                with urllib.request.urlopen(req, timeout=5) as resp:
                    data = json.loads(resp.read().decode('utf-8'))
                    latest = data.get("version", "")
                    changelog = data.get("update_info", data.get("changelog", "无更新说明"))
                    download_url = data.get("download_url", "")
                if latest and latest > CURRENT_VERSION:
                    self.after(0, lambda: self._show_update_dialog(latest, changelog, download_url))
            except Exception as e:
                logging.debug(f"检查更新失败: {e}")
        threading.Thread(target=_check, daemon=True).start()

    def _show_update_dialog(self, latest_version, changelog, download_url):
        import webbrowser
        msg = f"发现新版本 {latest_version}（当前版本 {CURRENT_VERSION}）\n\n更新内容：\n{changelog}\n\n是否立即前往下载？"
        if messagebox.askyesno("发现新版本", msg, parent=self):
            if download_url:
                webbrowser.open(download_url)
            else:
                webbrowser.open("https://pan.baidu.com/s/19eYhr2cEEVpAZX7iDQubsw?pwd=e4v6")

    # ==================== UI 构建 ====================
    def _setup_ui(self):
        self.title("游戏角色状态管理器 v5.6")
        self.geometry("1200x900")
        self.minsize(1000, 900)

        # 免责声明和顶部信息（浮动）
        disclaimer = ttk.Label(self, text="本程序免费使用！！不予售卖！",
                            foreground="red", font=('微软雅黑', 10, 'bold'))
        disclaimer.place(relx=1.0, rely=0.0, anchor='ne', x=-10, y=10)

        self.top_info_label = ttk.Label(self, font=('Segoe UI', 10, 'bold'), foreground="#4a6ea9")
        self.top_info_label.place(relx=1.0, rely=0.0, anchor='ne', x=-10, y=70)
        self._update_top_right_info()

        help_btn = ttk.Button(self, text="❓ 无法检测金条？", command=self.open_help_dialog, style="Accent.TButton")
        help_btn.place(relx=1.0, rely=0.0, anchor='ne', x=-10, y=40)

        # 顶部工具栏
        control_panel = ttk.Frame(self)
        control_panel.pack(fill=tk.X, pady=(5, 0), padx=5)

        row1 = ttk.Frame(control_panel)
        row1.pack(fill=tk.X, pady=1)
        ttk.Button(row1, text="🔍 搜索", command=self.open_search_dialog, style="Accent.TButton").pack(side=tk.LEFT, padx=5)
        ttk.Button(row1, text="🔄 全局刷新", command=self.refresh_all_panels, style="Accent.TButton").pack(side=tk.LEFT, padx=5)
        ttk.Button(row1, text="💰 金条换算", command=self.open_gold_converter, style="Gold.TButton").pack(side=tk.LEFT, padx=5)
        ttk.Button(row1, text="💰 获取金条数据", command=self.fetch_gold_data, style="Accent.TButton").pack(side=tk.LEFT, padx=5)
        ttk.Button(row1, text="📊 获取周积分数据", command=self.fetch_weekly_score_data, style="Accent.TButton").pack(side=tk.LEFT, padx=5)
        self.top_info_label = ttk.Label(row1, font=('Segoe UI', 10, 'bold'), foreground="#4a6ea9")
        self.top_info_label.pack(side=tk.RIGHT, padx=5)

        row2 = ttk.Frame(control_panel)
        row2.pack(fill=tk.X, pady=1)

        left_buttons = ttk.Frame(row2)
        left_buttons.pack(side=tk.LEFT)
        ttk.Button(left_buttons, text="📏 框选金条/周积分区域", command=self.open_coordinate_tool, style="Success.TButton").pack(side=tk.LEFT, padx=5)
        ttk.Button(left_buttons, text="📄 导出表格", command=self.open_export_dialog, style="Accent.TButton").pack(side=tk.LEFT, padx=5)
        ttk.Button(left_buttons, text="🔄 手动清空周常/周分", command=self._manual_reset_weekly, style="Danger.TButton").pack(side=tk.LEFT, padx=5)




        # 右侧按钮（副本日历）
        ttk.Button(row2, text="📅 副本日历", command=self.open_new_calendar, style="Success.TButton").pack(side=tk.RIGHT, padx=5)
        ttk.Button(row2, text="🎮 游戏下载", command=self.open_game_download_dialog, style="Accent.TButton").pack(side=tk.RIGHT, padx=5)
        ttk.Button(row2, text="📱 免扫码下载", command=self.open_free_scan_download, style="Accent.TButton").pack(side=tk.RIGHT, padx=5)
        ttk.Button(row2, text="📘 教学", command=self.open_teaching_dialog, style="Teaching.TButton").pack(side=tk.RIGHT, padx=5)

        if not WIN32_AVAILABLE:
            for child in row2.winfo_children():
                if child.cget('text') == "📥 导入在线角色":
                    child.config(state=tk.DISABLED)
                    child.bind("<Enter>", lambda e: self._show_tooltip(e, "该功能仅支持Windows系统"))

        # 中间区域：左侧导航 + 右侧内容
        main_container = ttk.Frame(self)
        main_container.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)

        nav_frame = ttk.Frame(main_container, width=130)
        nav_frame.pack(side=tk.LEFT, fill=tk.Y, padx=(0,5))
        nav_frame.pack_propagate(False)

        

        top_buttons_frame = ttk.Frame(nav_frame)
        top_buttons_frame.pack(side=tk.TOP, fill=tk.BOTH, expand=True)

        # 在 top_buttons_frame 内，增加：
        btn_flow = ttk.Button(top_buttons_frame, text="流水日历", command=lambda: self.switch_panel("flow_calendar"), style="Nav.TButton")
        btn_flow.pack(pady=5, fill=tk.X)
        self.nav_buttons["flow_calendar"] = btn_flow

        # ========== 导航按钮（均存储到 self.nav_buttons 以便高亮）==========
        btn_role = ttk.Button(top_buttons_frame, text="角色管理", command=lambda: self.switch_panel("role"), style="Nav.TButton")
        btn_role.pack(pady=5, fill=tk.X)
        self.nav_buttons["role"] = btn_role

        btn_normal = ttk.Button(top_buttons_frame, text="回归布局", command=lambda: self.switch_panel("normal"), style="Nav.TButton")
        btn_normal.pack(pady=5, fill=tk.X)
        self.nav_buttons["normal"] = btn_normal

        btn_sprout = ttk.Button(top_buttons_frame, text="萌芽计划", command=lambda: self.switch_panel("sprout"), style="Nav.TButton")
        btn_sprout.pack(pady=5, fill=tk.X)
        self.nav_buttons["sprout"] = btn_sprout

        btn_server = ttk.Button(top_buttons_frame, text="经典服金条信息", command=lambda: self.switch_panel("server"), style="Nav.TButton")
        btn_server.pack(pady=5, fill=tk.X)
        self.nav_buttons["server"] = btn_server

        btn_coop_server = ttk.Button(top_buttons_frame, text="共创服金条信息", command=lambda: self.switch_panel("coop_server"), style="Nav.TButton")
        btn_coop_server.pack(pady=5, fill=tk.X)
        self.nav_buttons["coop_server"] = btn_coop_server

        btn_weekly = ttk.Button(top_buttons_frame, text="周常完成情况", command=lambda: self.switch_panel("weekly"), style="Nav.TButton")
        btn_weekly.pack(pady=5, fill=tk.X)
        self.nav_buttons["weekly"] = btn_weekly

        btn_completion = ttk.Button(top_buttons_frame, text="周积分完成情况", command=lambda: self.switch_panel("completion"), style="Nav.TButton")
        btn_completion.pack(pady=5, fill=tk.X)
        self.nav_buttons["completion"] = btn_completion

        btn_trade = ttk.Button(top_buttons_frame, text="交易之城", command=lambda: self.switch_panel("trade"), style="Nav.TButton")
        btn_trade.pack(pady=5, fill=tk.X)
        self.nav_buttons["trade"] = btn_trade

        btn_vip = ttk.Button(top_buttons_frame, text="会员甄选服", command=lambda: self.switch_panel("vip"), style="Nav.TButton")
        btn_vip.pack(pady=5, fill=tk.X)
        self.nav_buttons["vip"] = btn_vip

        btn_settings = ttk.Button(top_buttons_frame, text="⚙️ 设置", command=lambda: self.switch_panel("settings"), style="Nav.TButton")
        btn_settings.pack(pady=5, fill=tk.X)
        self.nav_buttons["settings"] = btn_settings

        # ========== 底部非导航按钮（不参与高亮）==========
        bottom_buttons_frame = ttk.Frame(nav_frame)
        bottom_buttons_frame.pack(side=tk.BOTTOM, fill=tk.X, pady=(0, 10))
        ttk.Button(bottom_buttons_frame, text="🗂️ 服务器管理", command=self.open_server_manager_selector, style="Accent.TButton").pack(pady=5, fill=tk.X)
        ttk.Button(bottom_buttons_frame, text="📥 导入在线角色", command=self.open_import_windows_dialog, style="Success.TButton").pack(pady=5, fill=tk.X)
        ttk.Button(bottom_buttons_frame, text="🪟 窗口布局", command=self.open_window_layout_manager, style="Accent.TButton").pack(pady=5, fill=tk.X)

        self.content_frame = ttk.Frame(main_container)
        self.content_frame.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        # 底部状态栏
        status_bar = ttk.Frame(self)
        status_bar.pack(side=tk.BOTTOM, fill=tk.X, pady=(5, 0))

        login_frame = ttk.Frame(status_bar)
        login_frame.pack(fill=tk.X, side=tk.TOP)
        self.login_count_label = ttk.Label(login_frame, text="卡好回归: 0 人", font=('Segoe UI', 10))
        self.login_count_label.pack(side=tk.LEFT, padx=5)
        ttk.Button(login_frame, text="查看", command=self.show_login_status_list).pack(side=tk.LEFT)

        sprout_frame = ttk.Frame(status_bar)
        sprout_frame.pack(fill=tk.X, side=tk.TOP)
        self.sprout_expire_label = ttk.Label(sprout_frame, text="萌芽计划到期: 0 人", font=('Segoe UI', 10))
        self.sprout_expire_label.pack(side=tk.LEFT, padx=5)
        ttk.Button(sprout_frame, text="查看", command=self.show_sprout_expired_list).pack(side=tk.LEFT)

        # 构建面板
        self.normal_frame = None
        self.role_manager_frame = None
        self.sprout_plan_frame = None
        self.server_info_frame = None
        self.completion_frame = None
        self.switch_panel("normal")

        self.right_click_menu = tk.Menu(self, tearoff=0)
        self.right_click_menu.add_command(label="状态变更", command=self._show_status_change_dialog)
        self.right_click_menu.add_command(label="重命名", command=self._show_rename_dialog)
        self.right_click_menu.add_command(label="删除", command=self._delete_selected_items)
        self.right_click_menu.add_command(label="详情", command=self._show_detail)
        self.right_click_menu.add_separator()
        self.right_click_menu.add_command(label="加入组...", command=self._show_join_group_dialog)
        self.right_click_menu.add_command(label="封交易标记", command=self._toggle_trade_banned)

        self._configure_styles()


    def open_new_calendar(self):
        DungeonCalendarWindow(self, update_main_callback=self._update_top_right_info)
  
    def open_gold_converter(self):
        GoldConverterDialog(self)

    def open_coop_manager(self):
        CoopServerManagerWindow(self, self.db)

    def refresh_flow_calendars(self):
        """遍历所有Toplevel窗口，找到FlowCalendarWindow实例并刷新"""
        for win in self.winfo_children():
            if isinstance(win, FlowCalendarWindow):
                win._refresh_data()

    
    def open_server_manager_selector(self):
        """打开服务器管理选择窗口"""
        ServerManagerSelector(self)

    def _configure_styles(self):
        style = ttk.Style()
        style.theme_use('clam')
        
        # ========== 原有按钮样式（保持不变）==========
        style.configure("Accent.TButton", foreground="white", background="#4a6ea9",
                        font=('Segoe UI', 9, 'bold'), padding=4)
        style.configure("Live.TButton", foreground="white", background="#FF0050",
                        font=('Segoe UI', 9, 'bold'), padding=4)
        style.configure("Success.TButton", foreground="white", background="#4CAF50",
                        font=('Segoe UI', 9, 'bold'), padding=4)
        style.configure("Danger.TButton", foreground="white", background="#F44336",
                        font=('Segoe UI', 9, 'bold'), padding=4)
        style.configure("Teaching.TButton", foreground="black", background="#FFC107",
                        font=('Segoe UI', 9, 'bold'), padding=4)
        style.configure("Thanks.TButton", foreground="white", background="#FF69B4",
                        font=('Segoe UI', 9, 'bold'), padding=4)
        style.configure("Gold.TButton", foreground="black", background="#FFD700",
                        font=('Segoe UI', 9, 'bold'), padding=4)
        
        # ========== 原有样式映射（保持不变）==========
        style.map("Accent.TButton", background=[('active', '#3a5a8a'), ('disabled', '#cccccc')])
        style.map("Live.TButton", background=[('active', '#CC0040'), ('disabled', '#cccccc')])
        style.map("Success.TButton", background=[('active', '#3e8e41'), ('disabled', '#cccccc')])
        style.map("Teaching.TButton", background=[('active', '#FFB300')])
        style.map("Thanks.TButton", background=[('active', '#FF1493')])
        style.map("Gold.TButton",
                background=[('active', '#FFC000'), ('disabled', '#cccccc')],
                foreground=[('active', 'black'), ('disabled', 'gray')])
        
        # ========== 导航按钮样式 ==========
        # 普通导航按钮（未选中状态）- 灰色
        style.configure("Nav.TButton", 
                        foreground="white", 
                        background="#8c8c8c",  # 灰色
                        font=('Segoe UI', 9, 'bold'), 
                        padding=4)
        style.map("Nav.TButton", 
                background=[('active', '#6e6e6e'), ('disabled', '#cccccc')],
                foreground=[('disabled', '#eeeeee')])

        # 高亮导航按钮（选中状态）- 金色
        style.configure("Nav.Active.TButton", 
                        foreground="black", 
                        background="#FFD700",  # 金色高亮
                        font=('Segoe UI', 9, 'bold'), 
                        padding=4)
        style.map("Nav.Active.TButton", 
                background=[('active', '#FFC000'), ('disabled', '#cccccc')],
                foreground=[('active', 'black'), ('disabled', 'gray')])

    def refresh_all_panels(self):
        """强制刷新所有主界面面板的数据（无论是否可见）"""
        logging.info("执行全局刷新...")

        # 刷新回归布局
        if self.normal_frame and self.normal_frame.winfo_exists():
            self.update_status_lists()

        # 刷新角色管理
        if self.role_manager_frame and self.role_manager_frame.winfo_exists():
            self.role_manager_frame._refresh_list()

        # 刷新萌芽计划
        if self.sprout_plan_frame and self.sprout_plan_frame.winfo_exists():
            self.sprout_plan_frame._refresh_list()

        # 刷新经典服金条信息
        if self.server_info_frame and self.server_info_frame.winfo_exists():
            self.server_info_frame._refresh_data()

        # 刷新共创服金条信息
        if hasattr(self, 'coop_server_info_frame') and self.coop_server_info_frame and self.coop_server_info_frame.winfo_exists():
            self.coop_server_info_frame._refresh_data()

        # 刷新周积分完成情况
        if self.completion_frame and self.completion_frame.winfo_exists():
            self.completion_frame._refresh_data()

        # 刷新周常完成情况
        if self.weekly_task_panel and self.weekly_task_panel.winfo_exists():
            self.weekly_task_panel._load_roles()

        # 刷新交易之城
        if hasattr(self, 'trade_panel') and self.trade_panel and self.trade_panel.winfo_exists():
            self.trade_panel._refresh_roles()

        # 刷新会员甄选服
        if hasattr(self, 'vip_frame') and self.vip_frame and self.vip_frame.winfo_exists():
            self.vip_frame._refresh_list()

        # ========== 新增：刷新流水日历 ==========
        if hasattr(self, 'flow_calendar_frame') and self.flow_calendar_frame and self.flow_calendar_frame.winfo_exists():
            self.flow_calendar_frame._refresh_data()

        # 更新顶部总金条
        total_available = self._calculate_total_available_gold()
        if hasattr(self, 'total_gold_label'):
            self.total_gold_label.config(text=f"总可用金条: {total_available:,}")

        # 更新底部状态栏
        if self.normal_frame and self.normal_frame.winfo_exists():
            self.update_status_lists()

        logging.info("全局刷新完成")
    

    def switch_panel(self, panel):
        # 隐藏所有面板
        if self.normal_frame:
            self.normal_frame.pack_forget()
        if self.role_manager_frame:
            self.role_manager_frame.pack_forget()
        if self.sprout_plan_frame:
            self.sprout_plan_frame.pack_forget()
        if self.server_info_frame:
            self.server_info_frame.pack_forget()
        if self.completion_frame:
            self.completion_frame.pack_forget()
        if self.weekly_task_panel:
            self.weekly_task_panel.pack_forget()
        if hasattr(self, 'trade_panel') and self.trade_panel:
            self.trade_panel.pack_forget()
        if hasattr(self, 'vip_frame') and self.vip_frame:
            self.vip_frame.pack_forget()
        if hasattr(self, 'coop_server_info_frame') and self.coop_server_info_frame:
            self.coop_server_info_frame.pack_forget()
        if hasattr(self, 'settings_frame') and self.settings_frame:
            self.settings_frame.pack_forget()
        if hasattr(self, 'flow_calendar_frame') and self.flow_calendar_frame:
            self.flow_calendar_frame.pack_forget()

        # 显示目标面板
        if panel == "vip":
            if not hasattr(self, 'vip_frame') or self.vip_frame is None:
                self.vip_frame = VipManagerFrame(self.content_frame, self)
            self.vip_frame.pack(fill=tk.BOTH, expand=True)
            self.vip_frame._refresh_list()

        elif panel == "normal":
            if self.normal_frame is None:
                self.build_normal_panel()
            self.normal_frame.pack(fill=tk.BOTH, expand=True)
            self.update_status_lists()

        elif panel == "role":
            if self.role_manager_frame is None:
                self.role_manager_frame = RoleManagerFrame(self.content_frame, self)
            else:
                self.role_manager_frame._refresh_list()
            self.role_manager_frame.pack(fill=tk.BOTH, expand=True)

        elif panel == "sprout":
            if self.sprout_plan_frame is None:
                self.sprout_plan_frame = SproutPlanFrame(self.content_frame, self)
            else:
                self.sprout_plan_frame._refresh_list()
            self.sprout_plan_frame.pack(fill=tk.BOTH, expand=True)

        elif panel == "server":
            if self.server_info_frame is None:
                self.server_info_frame = ServerInfoFrame(self.content_frame, self)
            else:
                self.server_info_frame._refresh_data()
            self.server_info_frame.pack(fill=tk.BOTH, expand=True)

        elif panel == "coop_server":
            if not hasattr(self, 'coop_server_info_frame') or self.coop_server_info_frame is None:
                self.coop_server_info_frame = CoopServerInfoFrame(self.content_frame, self)
            else:
                self.coop_server_info_frame._refresh_data()
            self.coop_server_info_frame.pack(fill=tk.BOTH, expand=True)

        elif panel == "completion":
            if self.completion_frame is None:
                self.completion_frame = CompletionPanel(self.content_frame, self)
            else:
                self.completion_frame._refresh_data()
            self.completion_frame.pack(fill=tk.BOTH, expand=True)

        elif panel == "weekly":
            if self.weekly_task_panel is None:
                self.weekly_task_panel = WeeklyTaskPanel(self.content_frame, self)
            else:
                self.weekly_task_panel._load_roles()
            self.weekly_task_panel.pack(fill=tk.BOTH, expand=True)

        elif panel == "trade":
            if not hasattr(self, 'trade_panel') or self.trade_panel is None:
                self.trade_panel = TradeCityPanel(self.content_frame, self)
            self.trade_panel.pack(fill=tk.BOTH, expand=True)

        elif panel == "settings":
            if not hasattr(self, 'settings_frame') or self.settings_frame is None:
                # 假设 SettingsPanel 已定义，若未定义则需导入
                self.settings_frame = SettingsPanel(self.content_frame, self)
            self.settings_frame.pack(fill=tk.BOTH, expand=True)

        elif panel == "flow_calendar":
            if not hasattr(self, 'flow_calendar_frame') or self.flow_calendar_frame is None:
                # 导入 FlowCalendarFrame（需确保已定义）
                self.flow_calendar_frame = FlowCalendarFrame(self.content_frame, self.db)
            self.flow_calendar_frame.pack(fill=tk.BOTH, expand=True)
            self.flow_calendar_frame._refresh_data()

        # ---- 更新导航按钮样式 ----
        for p, btn in self.nav_buttons.items():
            if p == panel:
                btn.config(style="Nav.Active.TButton")
            else:
                btn.config(style="Nav.TButton")
    

    def open_trade_city(self):
        TradeCityWindow(self, self.db)

    def build_normal_panel(self):
        """构建回归布局面板，新增搜索框"""
        self.normal_frame = ttk.Frame(self.content_frame)

        # 总金条和排序
        gold_summary_frame = ttk.Frame(self.normal_frame)
        gold_summary_frame.pack(fill=tk.X, pady=(5, 0))

        self.total_gold_label = ttk.Label(
            gold_summary_frame,
            text="总可用金条: 计算中...",
            font=('Segoe UI', 12, 'bold'),
            foreground="#2c6b2c"
        )
        self.total_gold_label.pack(side=tk.LEFT, padx=5)
        ttk.Label(
            gold_summary_frame,
            text="服务器金条总量请到服务器管理/单击列表周常可以标记完成",
            font=('Segoe UI', 8),
            foreground="gray"
        ).pack(side=tk.LEFT, padx=5)

        right_frame = ttk.Frame(gold_summary_frame)
        right_frame.pack(side=tk.RIGHT, padx=5)
        refresh_btn = ttk.Button(right_frame, text="🔄 刷新",
                                command=self.update_status_lists,
                                style="Accent.TButton")
        refresh_btn.pack(side=tk.LEFT, padx=5)
        ttk.Label(right_frame, text="排序：").pack(side=tk.LEFT)
        self.sort_combo = ttk.Combobox(right_frame, textvariable=self.sort_by,
                                    values=["按名称", "金条升序", "金条降序", "剩余时间升序", "剩余时间降序"],
                                    state="readonly", width=14)
        self.sort_combo.pack(side=tk.LEFT, padx=5)
        self.sort_combo.bind("<<ComboboxSelected>>", lambda e: self.update_status_lists())

        # ========== 新增：搜索框 ==========
        search_frame = ttk.Frame(self.normal_frame)
        search_frame.pack(fill=tk.X, pady=(5, 5), padx=5)

        ttk.Label(search_frame, text="🔍 搜索:").pack(side=tk.LEFT)
        self.regression_search_var = tk.StringVar()
        self.regression_search_entry = ttk.Entry(search_frame, textvariable=self.regression_search_var, width=40)
        self.regression_search_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=5)
        ttk.Button(search_frame, text="清除", command=self.clear_regression_search, style="Accent.TButton").pack(side=tk.LEFT, padx=2)
        ttk.Label(search_frame, text="💡 输入关键词自动弹出匹配项（角色/组/服务器），点击跳转", font=('Segoe UI', 8), foreground="gray").pack(side=tk.LEFT, padx=10)

        # 绑定输入事件
        self.regression_search_var.trace("w", self._on_regression_search)

        # ========== 状态列表容器 ==========
        container = ttk.Frame(self.normal_frame)
        container.pack(fill=tk.BOTH, expand=True, pady=(2, 0))
        self._create_status_frames(container)

        # 今日上线面板
        self._create_today_login_frame(self.normal_frame)

        # 绑定单击和双击事件
        for listbox in self._status_frames.values():
            listbox.bind("<Button-1>", self._on_listbox_click)
            listbox.bind("<Double-1>", self._on_listbox_double_click)
            listbox.bind("<Button-3>", self._on_right_click)

        # ========== 建议窗口（浮窗） ==========
        self._create_regression_suggestion_window()
        
    def _create_regression_suggestion_window(self):
        """创建用于回归布局搜索的建议窗口（浮窗）"""
        self.regression_suggestion_window = tk.Toplevel(self)
        self.regression_suggestion_window.withdraw()
        self.regression_suggestion_window.overrideredirect(True)
        self.regression_suggestion_window.configure(bg='white')
        self.regression_suggestion_listbox = tk.Listbox(
            self.regression_suggestion_window,
            height=12,
            font=('Segoe UI', 10),
            relief=tk.SUNKEN,
            borderwidth=1,
            activestyle='dotbox',
            selectmode=tk.SINGLE,
            bg='white',
            fg='black'
        )
        self.regression_suggestion_listbox.pack(fill=tk.BOTH, expand=True)
        self.regression_suggestion_listbox.bind("<<ListboxSelect>>", self._on_regression_suggestion_select)
        self.regression_suggestion_listbox.bind("<Button-1>", self._on_regression_suggestion_click)
        self.regression_suggestion_window.bind("<FocusOut>", lambda e: self._hide_regression_suggestions())
        self.regression_suggestion_window.bind("<Escape>", lambda e: self._hide_regression_suggestions())
        self.regression_suggestion_map = {}

    def clear_regression_search(self):
        """清除回归布局搜索框内容"""
        self.regression_search_var.set("")
        self._hide_regression_suggestions()

    def open_flow_calendar(self):
        # 改为直接切换到流水日历面板
        self.switch_panel("flow_calendar")  

    def _close_flow_calendar(self, win):
        """关闭流水日历窗口并从跟踪列表中移除"""
        if win in self.flow_calendar_windows:
            self.flow_calendar_windows.remove(win)
        try:
            win.destroy()
        except Exception as e:
            logging.error(f"关闭流水日历窗口时出错: {e}")

    def refresh_flow_calendars(self):
        """刷新所有打开的流水日历窗口"""
        for win in self.flow_calendar_windows[:]:  # 遍历副本
            try:
                if win.winfo_exists():
                    win._refresh_data()
                else:
                    # 如果窗口已被销毁但未从列表移除，则清理
                    if win in self.flow_calendar_windows:
                        self.flow_calendar_windows.remove(win)
            except Exception as e:
                logging.error(f"刷新流水日历窗口失败: {e}")
                # 出错时移除该窗口
                if win in self.flow_calendar_windows:
                    self.flow_calendar_windows.remove(win)

    def _on_regression_search(self, *args):
        """回归布局搜索输入回调"""
        keyword = self.regression_search_var.get().strip()
        if not keyword:
            self._hide_regression_suggestions()
            return

        # 收集所有角色/组信息
        matches = []
        for status, listbox in self._status_frames.items():
            for idx in range(listbox.size()):
                if (listbox, idx) not in self._row_mapping:
                    continue
                role_id, is_group, row_type = self._row_mapping[(listbox, idx)]
                if row_type != 'main':  # 只搜索主行
                    continue
                display_name = self._get_display_name(None, role_id)
                # 查询服务器
                if is_group:
                    server = "组"
                else:
                    row = self.db.fetch_one("SELECT server FROM roles WHERE id=?", (role_id,))
                    server = row[0] if row else "未知"
                # 匹配：角色名或服务器包含关键词
                if keyword.lower() in display_name.lower() or keyword.lower() in server.lower():
                    matches.append((role_id, display_name, server, is_group, listbox, idx))

        if not matches:
            self._hide_regression_suggestions()
            return

        # 限制显示数量
        matches = matches[:20]
        self.regression_suggestion_map.clear()
        self.regression_suggestion_listbox.delete(0, tk.END)
        for role_id, name, server, is_group, listbox, idx in matches:
            display = f"{name} → {server}" + (" (组)" if is_group else "")
            self.regression_suggestion_listbox.insert(tk.END, display)
            self.regression_suggestion_map[display] = (role_id, listbox, idx)

        self._show_regression_suggestions()

    def _show_regression_suggestions(self):
        """显示回归布局搜索建议窗口"""
        if not hasattr(self, 'regression_suggestion_window') or not self.regression_suggestion_window.winfo_exists():
            return
        entry = self.regression_search_entry
        x = entry.winfo_rootx() - self.winfo_rootx()
        y = entry.winfo_rooty() - self.winfo_rooty() + entry.winfo_height() + 2
        width = entry.winfo_width()
        height = min(self.regression_suggestion_listbox.winfo_reqheight(), 300)
        self.regression_suggestion_window.geometry(f"{width}x{height}+{self.winfo_rootx()+x}+{self.winfo_rooty()+y}")
        self.regression_suggestion_window.deiconify()
        self.regression_suggestion_window.lift()

    def _hide_regression_suggestions(self):
        """隐藏回归布局搜索建议窗口"""
        if hasattr(self, 'regression_suggestion_window') and self.regression_suggestion_window.winfo_exists():
            self.regression_suggestion_window.withdraw()

    def _on_regression_suggestion_select(self, event):
        """从建议列表中选择一项"""
        selection = self.regression_suggestion_listbox.curselection()
        if selection:
            idx = selection[0]
            display = self.regression_suggestion_listbox.get(idx)
            if display in self.regression_suggestion_map:
                role_id, listbox, list_idx = self.regression_suggestion_map[display]
                self._jump_to_regression_item(listbox, list_idx)
                self._hide_regression_suggestions()

    def _on_regression_suggestion_click(self, event):
        """单击建议列表项"""
        self._on_regression_suggestion_select(event)

    def _jump_to_regression_item(self, listbox, idx):
        """跳转到回归布局的指定行并高亮"""
        # 清除其他高亮
        for status, lb in self._status_frames.items():
            for i in range(lb.size()):
                if (lb, i) in self._row_mapping:
                    # 恢复背景色（使用默认）
                    if status in STATUS_COLORS:
                        bg, _ = STATUS_COLORS[status]
                        lb.itemconfig(i, {'bg': bg})
                    else:
                        lb.itemconfig(i, {'bg': '#f5f5f5'})

        # 高亮选中行
        listbox.selection_clear(0, tk.END)
        listbox.selection_set(idx)
        listbox.activate(idx)
        listbox.see(idx)
        # 临时高亮背景色
        if (listbox, idx) in self._row_mapping:
            listbox.itemconfig(idx, {'bg': '#FFFACD'})
            # 3秒后恢复
            if hasattr(self, '_highlight_after') and self._highlight_after:
                self.after_cancel(self._highlight_after)
            orig_bg = listbox.cget('bg')
            self._highlight_after = self.after(3000, lambda: listbox.itemconfig(idx, {'bg': orig_bg}))

    def _create_status_frames(self, parent: ttk.Frame):
        container = ttk.Frame(parent)
        container.pack(fill=tk.BOTH, expand=True, pady=(2, 0))
        for status in Status.ALL:
            if status == Status.SPROUT:
                continue
            bg_color, fg_color = STATUS_COLORS[status]
            frame = ttk.Frame(container)
            frame.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=5)

            title_frame = ttk.Frame(frame)
            title_frame.pack(fill=tk.X)
            ttk.Label(title_frame, text=status, font=('Segoe UI', 10, 'bold'),
                      background=bg_color, foreground=fg_color).pack(pady=5)

            scrollbar = ttk.Scrollbar(frame)
            scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

            listbox = tk.Listbox(frame, yscrollcommand=scrollbar.set,
                                 bg=bg_color, fg=fg_color,
                                 selectbackground="#4a6987", selectforeground="#ffffff",
                                 font=('Segoe UI', 11), relief=tk.FLAT, borderwidth=0,
                                 height=20)
            listbox.pack(fill=tk.BOTH, expand=True)
            scrollbar.config(command=listbox.yview)

            self._status_frames[status] = listbox
        
    def _on_listbox_click(self, event):
        """统一处理 Listbox 单击事件：折叠/展开 + 周常切换"""
        listbox = event.widget
        idx = listbox.nearest(event.y)
        if idx < 0:
            return

        # 检查是否点击了分隔符（折叠行）
        if (listbox, idx) in self.separator_map:
            role_id = self.separator_map[(listbox, idx)]
            if role_id in self.collapsed_roles:
                self.collapsed_roles.remove(role_id)
            else:
                self.collapsed_roles.add(role_id)
            self.update_status_lists()
            return

        # 检查是否是周常行
        if (listbox, idx) not in self._row_mapping:
            return
        role_id, is_group, row_type = self._row_mapping[(listbox, idx)]
        # 只处理非组角色的周常行
        if is_group or row_type not in ('weekly_raid', 'weekly_alliance', 'weekly_iron'):
            return

        # 切换周常状态
        self._toggle_weekly_status(role_id, row_type)


    def _toggle_weekly_status(self, role_id, row_type):
        """切换周常完成状态（周本/联盟/铁手）"""
        # 映射行类型到数据库字段
        field_map = {
            'weekly_raid': 'weekly_raid_completed',
            'weekly_alliance': 'alliance_completed',
            'weekly_iron': 'iron_hand_completed'
        }
        field = field_map.get(row_type)
        if not field:
            return

        # 查询当前值
        row = self.db.fetch_one(f"SELECT {field} FROM roles WHERE id=?", (role_id,))
        if not row:
            return
        current = row[0]
        new_val = 1 if current == 0 else 0  # 翻转

        # 更新数据库
        self.db.execute(f"UPDATE roles SET {field}=? WHERE id=?", (new_val, role_id))

        # 刷新所有可见面板（回归布局、角色管理、萌芽计划等）
        self.refresh_visible_panels()

    def _create_today_login_frame(self, parent):
        frame = ttk.LabelFrame(parent, text="今日上线角色", padding=10)
        frame.pack(side=tk.LEFT, fill=tk.Y, expand=False, padx=5)

        top_row = ttk.Frame(frame)
        top_row.pack(fill=tk.X, pady=(0, 5))
        ttk.Label(top_row, text="").pack(side=tk.LEFT, expand=True)
        # 新增导出按钮，放在回归上线按钮左侧
        ttk.Button(top_row, text="📤 导出表格", command=self.export_today_login, style="Accent.TButton").pack(side=tk.RIGHT, padx=2)
        ttk.Button(top_row, text="⬆️ 回归上线", command=self.activate_standby_roles, style="Accent.TButton").pack(side=tk.RIGHT)

        list_frame = ttk.Frame(frame)
        list_frame.pack(fill=tk.BOTH, expand=True)

        scrollbar = ttk.Scrollbar(list_frame)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        self.today_listbox = tk.Listbox(list_frame, yscrollcommand=scrollbar.set,
                                        bg="#ffffff", fg="#333333",
                                        selectbackground="#4a6987", selectforeground="#ffffff",
                                        font=('Segoe UI', 11), relief=tk.FLAT, borderwidth=0,
                                        height=10, width=55)
        self.today_listbox.pack(fill=tk.BOTH, expand=True)
        scrollbar.config(command=self.today_listbox.yview)
        self.today_listbox.bind("<Double-1>", self._on_today_login_double_click)

    def export_today_login(self):
        """导出今日上线角色列表为CSV"""
        today_logins = self.db.get_today_login_list()
        if not today_logins:
            messagebox.showinfo("提示", "今日暂无上线角色", parent=self)
            return

        rows = []
        for name, server, last_time in today_logins:
            row = self.db.fetch_one("SELECT remark FROM roles WHERE original_name=? AND server=?", (name, server))
            remark = row[0] if row else ""
            rows.append([last_time, name, server, remark])

        today = datetime.date.today()
        filename = f"{today.month}月{today.day}日的上线角色.csv"

        file_path = filedialog.asksaveasfilename(
            defaultextension=".csv",
            filetypes=[("CSV 文件", "*.csv"), ("所有文件", "*.*")],
            title="保存今日上线角色列表",
            initialfile=filename
        )
        if not file_path:
            return

        try:
            import csv
            with open(file_path, 'w', newline='', encoding='utf-8-sig') as f:
                writer = csv.writer(f)
                # 插入日期行
                writer.writerow(["日期", today.isoformat()])
                # 写入表头
                writer.writerow(["最后上线时间", "角色名", "服务器", "备注"])
                # 写入数据
                writer.writerows(rows)
            messagebox.showinfo("导出成功", f"已保存到:\n{file_path}", parent=self)
            logging.info(f"导出今日上线角色: {file_path}, 共 {len(rows)} 条")
        except Exception as e:
            messagebox.showerror("导出失败", f"导出出错:\n{str(e)}", parent=self)
            logging.error(f"导出今日上线角色失败: {e}")
    

    # ==================== 刷新和更新方法 ====================
    def refresh_visible_panels(self):
        """刷新所有当前可见面板的数据"""
        logging.info("refresh_visible_panels 被调用")

        # 刷新回归布局（正常模式）
        if self.normal_frame and self.normal_frame.winfo_ismapped():
            self.update_status_lists()
        # 刷新角色管理
        if self.role_manager_frame and self.role_manager_frame.winfo_ismapped():
            self.role_manager_frame._refresh_list()
        # 刷新萌芽计划
        if self.sprout_plan_frame and self.sprout_plan_frame.winfo_ismapped():
            self.sprout_plan_frame._refresh_list()
        # 刷新服务器信息
        if self.server_info_frame and self.server_info_frame.winfo_ismapped():
            self.server_info_frame._refresh_data()
        # 刷新完成情况
        if self.completion_frame and self.completion_frame.winfo_ismapped():
            self.completion_frame._refresh_data()
        # 刷新周常完成情况
        if self.weekly_task_panel and self.weekly_task_panel.winfo_ismapped():
            self.weekly_task_panel._load_roles()
        # 刷新交易之城
        if hasattr(self, 'trade_panel') and self.trade_panel and self.trade_panel.winfo_ismapped():
            self.trade_panel._refresh_roles()
        # 刷新会员甄选服
        if hasattr(self, 'vip_frame') and self.vip_frame and self.vip_frame.winfo_ismapped():
            self.vip_frame._refresh_list()
        # 刷新共创服信息
        if hasattr(self, 'coop_server_info_frame') and self.coop_server_info_frame and self.coop_server_info_frame.winfo_ismapped():
            self.coop_server_info_frame._refresh_data()
        # ========== 新增：刷新流水日历 ==========
        if hasattr(self, 'flow_calendar_frame') and self.flow_calendar_frame and self.flow_calendar_frame.winfo_ismapped():
            self.flow_calendar_frame._refresh_data()
    

    def _update_top_right_info(self):
        today = datetime.date.today()
        weekday_names = ["周一", "周二", "周三", "周四", "周五", "周六", "周日"]
        weekday_str = weekday_names[today.weekday()]
        dungeon = self.schedule_manager.get_dungeon(today) if self.schedule_manager.dungeon_list else "加载中..."
        raid = self.schedule_manager.get_weekly(today) if self.schedule_manager.weekly_list else "加载中..."
        alliance = self.schedule_manager.get_alliance(today) if self.schedule_manager.alliance_list else "加载中..."
        self.top_info_label.config(text=f"{today} {weekday_str}  |  副本:{dungeon}  周本:{raid}  联盟:{alliance}")
        now = datetime.datetime.now()
        next_midnight = now.replace(hour=0, minute=0, second=0, microsecond=0) + datetime.timedelta(days=1)
        delay = (next_midnight - now).total_seconds()
        self.after(int(delay * 1000), self._update_top_right_info)

    def update_today_login_list(self):
        self.today_listbox.delete(0, tk.END)
        today_logins = self.db.get_today_login_list()
        for name, server, last_time in today_logins:
            display = f"{name} ({server}) - {last_time}"
            self.today_listbox.insert(tk.END, display)

    def _on_today_login_double_click(self, event):
        selection = self.today_listbox.curselection()
        if not selection:
            return
        item_text = self.today_listbox.get(selection[0])
        if " (" in item_text and ") - " in item_text:
            name_server = item_text.split(" (")[0]
            server_part = item_text.split(" (")[1].split(")")[0]
            row = self.db.fetch_one("SELECT id FROM roles WHERE original_name=? AND server=?", (name_server, server_part))
            if row:
                role_id = row[0]
                self._show_role_details_by_id(role_id)
            else:
                messagebox.showinfo("提示", "未找到该角色，可能已被删除", parent=self)

    def _show_tooltip(self, event, text):
        self.statusbar = ttk.Label(self, text=text, relief=tk.SUNKEN)
        self.statusbar.pack(side=tk.BOTTOM, fill=tk.X)
        self.after(3000, self.statusbar.destroy)

    def update_status_lists(self) -> None:
        # 1. 清理过期封交易标记
        cleaned = self.db.clean_expired_trade_banned()
        if cleaned > 0:
            logging.info(f"自动清理了 {cleaned} 个过期的封交易标记")

        # 2. 更新顶部总金条
        total_available = self._calculate_total_available_gold()
        self.total_gold_label.config(text=f"总可用金条: {total_available:,}")

        # 3. 更新底部状态栏
        login_cnt = self.db.fetch_one(
            "SELECT COUNT(*) FROM roles WHERE status IN (?, ?) AND is_group=0",
            (Status.STANDBY, Status.LOGIN)
        )[0]
        self.login_count_label.config(text=f"卡好回归: {login_cnt} 人")

        now = datetime.datetime.now()
        cutoff = now - datetime.timedelta(days=15)
        sprout_roles = self.db.fetch_all(
            "SELECT id, start_time FROM roles WHERE status=? AND is_group=0 AND start_time IS NOT NULL",
            (Status.SPROUT,)
        )
        expired_count = 0
        for rid, start_str in sprout_roles:
            try:
                st = datetime.datetime.strptime(start_str, '%Y-%m-%d %H:%M:%S')
                if st < cutoff:
                    expired_count += 1
            except:
                pass
        self.sprout_expire_label.config(text=f"萌芽计划到期: {expired_count} 人")

        # 4. 如果没有显示回归布局，只更新数据不操作列表
        if self.normal_frame is None or not self.normal_frame.winfo_exists():
            self.after(30000, self.update_status_lists)
            return

        # 5. 保存滚动位置和选中项
        scroll_positions = {}
        selections = {}
        for status, listbox in self._status_frames.items():
            if listbox.winfo_exists():
                scroll_positions[status] = listbox.yview()
                sel = listbox.curselection()
                if sel:
                    idx = sel[0]
                    if (listbox, idx) in self._row_mapping:
                        role_id, is_group, row_type = self._row_mapping[(listbox, idx)]
                        if row_type == 'main':
                            selections[status] = idx

        for listbox in self._status_frames.values():
            if listbox.winfo_exists():
                listbox.delete(0, tk.END)
        self._row_mapping.clear()
        self.separator_map = {}

        # ========== 查询所有顶层角色（排除会员甄选服） ==========
        roles = self.db.fetch_all("""
            SELECT id, name, mode, status, start_time, is_group, trade_banned,
                weekly_raid_completed, alliance_completed, iron_hand_completed, remark, weekly_limit, manor_level, server
            FROM roles
            WHERE parent_group_id=0
            AND (
                is_group = 0 
                AND server != ?
                OR is_group = 1 
                AND NOT EXISTS (
                    SELECT 1 FROM roles AS child 
                    WHERE child.parent_group_id = roles.id 
                        AND child.is_group = 0 
                        AND child.server = ?
                )
            )
            ORDER BY is_group DESC, name
        """, (VIP_SERVER_NAME, VIP_SERVER_NAME))

        # ========== 定义背景色 ==========
        COOP_BG = "#d4e6f1"      # 淡蓝
        CLASSIC_BG = "#d4f1d9"   # 浅绿

        items_by_status = {status: [] for status in Status.ALL if status != Status.SPROUT}
        for role_id, name, mode, status, start_time, is_group, trade_banned, raid, alliance, iron_hand, remark, limit, manor_level, server in roles:
            if status == Status.SPROUT:
                continue

            # 计算金条
            if is_group:
                members = self.db.fetch_all(
                    "SELECT gold FROM roles WHERE parent_group_id=? AND is_group=0",
                    (role_id,)
                )
                gold_val = sum(m[0] for m in members) if members else 0
            else:
                row = self.db.fetch_one("SELECT gold FROM roles WHERE id=?", (role_id,))
                gold_val = row[0] if row else 0

            state = create_state(role_id, status, self.db)
            new_state = state.check_expiry()
            if new_state:
                state = new_state
                status = state.display_name

            remaining_text, remaining_seconds = state.get_remaining_time()   # ← 获取剩余秒数
            display_name = self._get_display_name(name, role_id)

            # 判断是否共创服（仅角色）
            is_coop = False
            if not is_group and server:
                is_coop = self.db.is_server_coop(server)

            # ---- 确定该角色所有行的背景色 ----
            bg_color = None
            if not is_group:
                bg_color = COOP_BG if is_coop else CLASSIC_BG

            line1 = f"{'📁 ' if is_group else ''}{display_name} ({remaining_text})"
            gold_line = f"💰 金条: {gold_val}"
            manor_line = f"🏠 庄园/等级: {manor_level if manor_level is not None else 0}" if not is_group else "🏠 庄园/等级: -"

            if is_group:
                avg_score = self._get_group_avg_weekly_score(role_id)
                score_line = f"📊 周积分: {avg_score}"
                weekly_lines = []  # 组不显示周常明细
            else:
                if is_coop:
                    score_line = "📊 周积分: --"
                else:
                    row = self.db.fetch_one("SELECT weekly_score, weekly_limit FROM roles WHERE id=?", (role_id,))
                    weekly_raw = row[0] if row else 0
                    score_line = f"📊 周积分: {weekly_raw}"

                # 周常行
                weekly_lines = []
                raid_status = "完成" if raid else "未完成"
                raid_text = f"周本: {raid_status}"
                raid_color = "green" if raid_status == "完成" else "red"
                weekly_lines.append((raid_text, raid_color, "weekly_raid"))

                if limit == 600:
                    alliance_status = "完成" if alliance else "未完成"
                    alliance_text = f"联盟: {alliance_status}"
                    alliance_color = "green" if alliance_status == "完成" else "red"
                    weekly_lines.append((alliance_text, alliance_color, "weekly_alliance"))

                iron_status = "完成" if iron_hand else "未完成"
                iron_text = f"铁手: {iron_status}"
                iron_color = "green" if iron_status == "完成" else "red"
                weekly_lines.append((iron_text, iron_color, "weekly_iron"))

            remark_line = remark if remark else "无备注"

            # 追加剩余秒数到元组末尾（索引位置将变为12）
            items_by_status[status].append((
                line1, gold_line, manor_line, score_line, weekly_lines, remark_line,
                trade_banned, role_id, is_group, gold_val, display_name, bg_color,
                remaining_seconds   # ← 新增
            ))

        sort_mode = self.sort_by.get()
        for status, items in items_by_status.items():
            if sort_mode == "按名称":
                items.sort(key=lambda x: x[10])          # display_name
            elif sort_mode == "金条升序":
                items.sort(key=lambda x: x[9])           # gold_val
            elif sort_mode == "金条降序":
                items.sort(key=lambda x: -x[9])
            elif sort_mode == "剩余时间升序":            # ← 新增分支
                # 有效正秒数升序，无效值（≤0 或 inf）视为极大值排在末尾
                items.sort(key=lambda item: item[-1] if (item[-1] > 0 and item[-1] != float('inf')) else 10**9)
            elif sort_mode == "剩余时间降序":            # ← 新增分支
                # 有效正秒数降序，无效值排在末尾
                items.sort(key=lambda item: -item[-1] if (item[-1] > 0 and item[-1] != float('inf')) else 10**9)
            else:
                items.sort(key=lambda x: x[10])          # 默认按名称

        for status, listbox in self._status_frames.items():
            if not listbox.winfo_exists():
                continue
            items = items_by_status.get(status, [])
            for (line1, gold_line, manor_line, score_line, weekly_lines, remark_line,
                trade_banned, role_id, is_group, gold_val, display_name, bg_color, _) in items:
                # 注意最后一项 _ 是剩余秒数，已用于排序，此处无需使用

                is_collapsed = role_id in self.collapsed_roles

                # ---- 分隔行 ----
                sep_text = "﹀" + "─" * 19 if not is_collapsed else "︿" + "─" * 19
                sep_idx = listbox.size()
                listbox.insert(tk.END, sep_text)
                self.separator_map[(listbox, sep_idx)] = role_id

                # ---- 主行 ----
                name_idx = listbox.size()
                listbox.insert(tk.END, line1)
                if bg_color:
                    listbox.itemconfig(name_idx, {'bg': bg_color})
                if not is_group and server:
                    is_coop_row = self.db.is_server_coop(server)
                    if is_coop_row:
                        listbox.itemconfig(name_idx, {'fg': 'blue'})
                    elif trade_banned:
                        listbox.itemconfig(name_idx, {'fg': 'red'})
                elif is_group:
                    coop_count = self.db.fetch_one("""
                        SELECT COUNT(*) FROM roles 
                        WHERE parent_group_id=? AND is_group=0 
                        AND server IN (SELECT server FROM server_meta WHERE is_coop=1)
                    """, (role_id,))[0]
                    if coop_count > 0:
                        listbox.itemconfig(name_idx, {'fg': 'blue'})
                self._row_mapping[(listbox, name_idx)] = (role_id, is_group, 'main')

                if is_collapsed:
                    continue

                # ---- 金条行 ----
                idx = listbox.size()
                listbox.insert(tk.END, gold_line)
                if bg_color:
                    listbox.itemconfig(idx, {'bg': bg_color})
                self._row_mapping[(listbox, idx)] = (role_id, is_group, 'gold')

                # ---- 庄园行 ----
                idx = listbox.size()
                listbox.insert(tk.END, manor_line)
                if bg_color:
                    listbox.itemconfig(idx, {'bg': bg_color})
                self._row_mapping[(listbox, idx)] = (role_id, is_group, 'manor')

                # ---- 周分 ----
                idx = listbox.size()
                listbox.insert(tk.END, score_line)
                if bg_color:
                    listbox.itemconfig(idx, {'bg': bg_color})
                self._row_mapping[(listbox, idx)] = (role_id, is_group, 'score')

                # ---- 周常行 ----
                for weekly_text, weekly_color, row_type in weekly_lines:
                    idx = listbox.size()
                    listbox.insert(tk.END, weekly_text)
                    if bg_color:
                        listbox.itemconfig(idx, {'bg': bg_color})
                    listbox.itemconfig(idx, {'fg': weekly_color})
                    self._row_mapping[(listbox, idx)] = (role_id, is_group, row_type)

                # ---- 备注行 ----
                idx = listbox.size()
                listbox.insert(tk.END, remark_line)
                if bg_color:
                    listbox.itemconfig(idx, {'bg': bg_color})
                self._row_mapping[(listbox, idx)] = (role_id, is_group, 'remark')

        # 恢复滚动和选中
        for status, listbox in self._status_frames.items():
            if not listbox.winfo_exists():
                continue
            if status in scroll_positions:
                offset, _ = scroll_positions[status]
                offset = max(0.0, min(1.0, offset))
                listbox.yview_moveto(offset)
            if status in selections:
                old_idx = selections[status]
                if old_idx < listbox.size() and (listbox, old_idx) in self._row_mapping:
                    rid, isg, row_type = self._row_mapping[(listbox, old_idx)]
                    if row_type == 'main':
                        listbox.selection_clear(0, tk.END)
                        listbox.selection_set(old_idx)
                        listbox.activate(old_idx)
                        listbox.see(old_idx)

        # 定时刷新
        self.after(30000, self.update_status_lists)

    
    def open_game_download_dialog(self):
        """弹出游戏下载站窗口，显示主域名和备用域名"""
        dialog = tk.Toplevel(self)
        dialog.title("🎮 游戏下载站")
        dialog.geometry("450x250")
        dialog.resizable(False, False)
        dialog.transient(self)
        dialog.grab_set()

        main_frame = ttk.Frame(dialog, padding=30)
        main_frame.pack(fill=tk.BOTH, expand=True)

        # 主域名
        row1 = ttk.Frame(main_frame)
        row1.pack(fill=tk.X, pady=8)
        ttk.Label(row1, text="主域名：", font=('Segoe UI', 11, 'bold')).pack(side=tk.LEFT)
        ttk.Label(row1, text="20070622.xyz", font=('Segoe UI', 11)).pack(side=tk.LEFT, padx=5)
        ttk.Button(row1, text="打开", command=lambda: self._open_game_url("http://20070622.xyz", dialog),
                style="Accent.TButton").pack(side=tk.RIGHT, padx=5)

        # 备用域名
        row2 = ttk.Frame(main_frame)
        row2.pack(fill=tk.X, pady=8)
        ttk.Label(row2, text="备用域名：", font=('Segoe UI', 11, 'bold')).pack(side=tk.LEFT)
        ttk.Label(row2, text="20070622.de5.net", font=('Segoe UI', 11)).pack(side=tk.LEFT, padx=5)
        ttk.Button(row2, text="打开", command=lambda: self._open_game_url("http://20070622.de5.net", dialog),
                style="Accent.TButton").pack(side=tk.RIGHT, padx=5)

        # 关闭按钮（可选）
        ttk.Button(main_frame, text="关闭", command=dialog.destroy, 
                style="Accent.TButton").pack(pady=15)

        disable_all_buttons_focus(dialog)

    def _open_game_url(self, url, dialog):
        """打开浏览器并关闭当前对话框"""
        import webbrowser
        webbrowser.open(url)
        dialog.destroy()

    # ==================== 右键菜单和事件处理 ====================
    def _on_separator_click(self, event):
        listbox = event.widget
        idx = listbox.nearest(event.y)
        role_id = getattr(self, 'separator_map', {}).get((listbox, idx))
        if role_id is None:
            return
        if role_id in self.collapsed_roles:
            self.collapsed_roles.remove(role_id)
        else:
            self.collapsed_roles.add(role_id)
        self.update_status_lists()

    def _on_right_click(self, event):
        listbox = event.widget
        index = listbox.nearest(event.y)
        if index >= 0 and (listbox, index) in self._row_mapping:
            role_id, is_group, is_main = self._row_mapping[(listbox, index)]
            if is_main:
                listbox.selection_clear(0, tk.END)
                listbox.selection_set(index)
                listbox.activate(index)
                try:
                    self.right_click_menu.tk_popup(event.x_root, event.y_root)
                finally:
                    self.right_click_menu.grab_release()

    def _on_listbox_double_click(self, event):
        listbox = event.widget
        selection = listbox.curselection()
        if not selection:
            return
        idx = selection[0]
        if (listbox, idx) not in self._row_mapping:
            return
        role_id, is_group, row_type = self._row_mapping[(listbox, idx)]

        # 定义允许打开详情的行类型
        allowed_types = ('main', 'gold', 'score', 'remark')
        if row_type not in allowed_types:
            # 周常行（weekly_raid, weekly_alliance, weekly_iron）不打开详情
            return

        # 打开详情：组或角色
        if is_group:
            self._show_group_details_by_id(role_id)
        else:
            self._show_role_details_by_id(role_id)

    def _get_selected_role_info(self) -> Optional[Tuple[int, str, bool]]:
        for listbox in self._status_frames.values():
            sel = listbox.curselection()
            if sel:
                idx = sel[0]
                if (listbox, idx) in self._row_mapping:
                    role_id, is_group, is_main = self._row_mapping[(listbox, idx)]
                    if is_main:
                        role_name = self._get_display_name(None, role_id)
                        return role_id, role_name, is_group
        return None

    def _show_detail(self):
        info = self._get_selected_role_info()
        if not info:
            messagebox.showwarning("提示", "请先选择一个角色或组", parent=self)
            return
        role_id, role_name, is_group = info
        if is_group:
            self._show_group_details_by_id(role_id)
        else:
            self._show_role_details_by_id(role_id)

    def _show_group_details_by_id(self, group_id: int, highlight_member_id: int = None):
        row = self.db.fetch_one("SELECT original_name, name FROM roles WHERE id=?", (group_id,))
        if not row:
            return
        group_name = row[0] if row[0] else row[1]
        self._show_group_details(group_id, group_name, self, highlight_member_id)

    # ==================== 角色详情和组操作 ====================
    def _show_role_details_by_id(self, role_id: int):
        row = self.db.fetch_one("""
            SELECT original_name, name, mode, status, start_time, trade_banned, gold,
                weekly_score, weekly_limit, server, remark, weekly_raid_completed, alliance_completed, iron_hand_completed, manor_level
            FROM roles WHERE id=?
        """, (role_id,))
        if not row:
            return
        original_name, db_name, mode, status, start_time, trade_banned, gold, weekly_score, weekly_limit, server, remark, raid, alliance, iron_hand, manor_level = row
        display_name = original_name if original_name else db_name

        is_vip = self.db.is_vip_server(server) if server else False
        is_coop = self.db.is_server_coop(server) if server else False   # 新增

        dialog = tk.Toplevel(self)
        dialog.title(f"角色详情 - {display_name}")
        dialog.geometry("750x600")
        dialog.transient(self)
        dialog.grab_set()

        def on_close():
            try:
                self.refresh_visible_panels()
                logging.info("角色详情关闭，已刷新主界面")
            except Exception as e:
                logging.error(f"刷新主界面时出错: {e}")
            dialog.destroy()

        dialog.protocol("WM_DELETE_WINDOW", on_close)

        # 主容器：左右两列
        main_frame = ttk.Frame(dialog, padding=15)
        main_frame.pack(fill=tk.BOTH, expand=True)

        # 左侧列
        left_frame = ttk.Frame(main_frame)
        left_frame.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(0, 10))

        # 右侧列
        right_frame = ttk.Frame(main_frame)
        right_frame.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        # ---------- 左侧内容 ----------
        ttk.Label(left_frame, text=f"角色名称: {display_name}", font=('Segoe UI', 10, 'bold')).pack(anchor="w", pady=2)
        ttk.Label(left_frame, text=f"服务器: {server if server else '未知'}").pack(anchor="w", pady=2)

        # 模式与状态一行两个
        mode_status_frame = ttk.Frame(left_frame)
        mode_status_frame.pack(fill=tk.X, pady=2)
        ttk.Label(mode_status_frame, text=f"当前模式: {mode}").pack(side=tk.LEFT)
        ttk.Label(mode_status_frame, text=f"当前状态: {status}").pack(side=tk.RIGHT)

        # 状态开始时间与剩余时间一行两个
        time_frame = ttk.Frame(left_frame)
        time_frame.pack(fill=tk.X, pady=2)
        if start_time:
            ttk.Label(time_frame, text=f"状态开始时间: {start_time}").pack(side=tk.LEFT)
            state = create_state(role_id, status, self.db)
            remaining, _ = state.get_remaining_time()
            ttk.Label(time_frame, text=f"状态剩余时间: {remaining}").pack(side=tk.RIGHT)
        else:
            ttk.Label(time_frame, text="状态开始时间: 无").pack(side=tk.LEFT)
            ttk.Label(time_frame, text="状态剩余时间: 无").pack(side=tk.RIGHT)

        # 计算并显示结束时间（三种回归模式下的离线或登录状态）
        end_time_str = None
        if (mode in REGRESSION_MODES and status in (Status.OFFLINE, Status.LOGIN) and start_time):
            try:
                start_dt = datetime.datetime.strptime(start_time, '%Y-%m-%d %H:%M:%S')
                end_dt = regression_state_end(mode, status, start_dt)
                if end_dt:
                    end_time_str = end_dt.strftime('%Y-%m-%d %H:%M:%S')
            except Exception:
                pass
        if end_time_str:
            ttk.Label(left_frame, text=f"当前状态结束时间: {end_time_str}", foreground="blue").pack(anchor="w", pady=2)

        # 金条与周积分一行两个
        gold_frame = ttk.Frame(left_frame)
        gold_frame.pack(fill=tk.X, pady=2)
        ttk.Label(gold_frame, text=f"金条: {gold}").pack(side=tk.LEFT)
        ttk.Label(gold_frame, text=f"周积分（实际）: {weekly_score}").pack(side=tk.RIGHT)

        # ---- 封交易标记（放在等级上侧） ----
        trade_var = tk.BooleanVar(value=bool(trade_banned))
        ttk.Checkbutton(left_frame, text="封交易标记", variable=trade_var,
                        command=lambda: self._update_trade_banned(role_id, trade_var.get())).pack(anchor="w", pady=5)

        # ---- 庄园/等级 ----
        manor_frame = ttk.LabelFrame(left_frame, text="庄园/等级", padding=5)
        manor_frame.pack(fill=tk.X, pady=5)
        manor_var = tk.IntVar(value=manor_level if manor_level is not None else 0)
        manor_entry = ttk.Entry(manor_frame, textvariable=manor_var, width=10)
        manor_entry.pack(side=tk.LEFT, padx=5)

        def save_manor():
            new_level = manor_var.get()
            if new_level < 0:
                messagebox.showerror("错误", "庄园/等级不能为负数", parent=dialog)
                return
            self.db.execute("UPDATE roles SET manor_level=? WHERE id=?", (new_level, role_id))
            self.update_status_lists()
            self.refresh_visible_panels()
            messagebox.showinfo("保存成功", f"庄园/等级已更新为 {new_level}", parent=dialog)

        ttk.Button(manor_frame, text="保存", command=save_manor, style="Accent.TButton").pack(side=tk.LEFT, padx=5)

        # ---- 周积分目标设置（非VIP且非共创服） ----
        if is_vip:
            ttk.Label(left_frame, text="（会员甄选服不参与周积分达标统计）", foreground="blue").pack(anchor="w", pady=5)
        elif is_coop:   # 新增：共创服不显示目标设置
            ttk.Label(left_frame, text="（共创服不参与周积分）", foreground="blue").pack(anchor="w", pady=5)
        else:
            limit_frame = ttk.LabelFrame(left_frame, text="周积分目标设置", padding=5)
            limit_frame.pack(fill=tk.X, pady=5)
            limit_var = tk.IntVar(value=weekly_limit)
            ttk.Radiobutton(limit_frame, text="360", variable=limit_var, value=360).pack(anchor="w")
            ttk.Radiobutton(limit_frame, text="430", variable=limit_var, value=430).pack(anchor="w")
            ttk.Radiobutton(limit_frame, text="480", variable=limit_var, value=480).pack(anchor="w")
            ttk.Radiobutton(limit_frame, text="510", variable=limit_var, value=510).pack(anchor="w")
            ttk.Radiobutton(limit_frame, text="600", variable=limit_var, value=600).pack(anchor="w")

            def update_limit():
                new_limit = limit_var.get()
                self.db.execute("UPDATE roles SET weekly_limit=? WHERE id=?", (new_limit, role_id))
                self.update_status_lists()
                self.refresh_visible_panels()
                messagebox.showinfo("设置成功", f"周积分目标已更新为 {new_limit}", parent=dialog)

            ttk.Button(limit_frame, text="应用目标", command=update_limit, style="Accent.TButton").pack(pady=5)

        # ---------- 右侧内容 ----------
        # ---- 周常完成情况 ----
        weekly_frame = ttk.LabelFrame(right_frame, text="周常完成情况", padding=10)
        weekly_frame.pack(fill=tk.X, pady=5)

        raid_var = tk.BooleanVar(value=bool(raid))
        ttk.Checkbutton(weekly_frame, text="周本完成", variable=raid_var,
                        command=lambda: self.db.execute("UPDATE roles SET weekly_raid_completed=? WHERE id=?", (1 if raid_var.get() else 0, role_id))).pack(anchor="w")

        if weekly_limit == 600:
            alliance_var = tk.BooleanVar(value=bool(alliance))
            ttk.Checkbutton(weekly_frame, text="联盟完成", variable=alliance_var,
                            command=lambda: self.db.execute("UPDATE roles SET alliance_completed=? WHERE id=?", (1 if alliance_var.get() else 0, role_id))).pack(anchor="w")
        else:
            ttk.Label(weekly_frame, text="（周积分目标非600，不统计联盟）", foreground="gray").pack(anchor="w")

        iron_var = tk.BooleanVar(value=bool(iron_hand))
        ttk.Checkbutton(weekly_frame, text="铁手完成", variable=iron_var,
                        command=lambda: self.db.execute("UPDATE roles SET iron_hand_completed=? WHERE id=?", (1 if iron_var.get() else 0, role_id))).pack(anchor="w")

        # ---- 备注 ----
        remark_frame = ttk.LabelFrame(right_frame, text="备注", padding=10)
        remark_frame.pack(fill=tk.BOTH, expand=True, pady=5)

        remark_text = tk.Text(remark_frame, height=6, width=30, wrap=tk.WORD)
        remark_text.pack(fill=tk.BOTH, expand=True)
        if remark is None:
            remark = ""
        remark_text.insert(tk.END, remark)

        def save_remark():
            new_remark = remark_text.get("1.0", tk.END).strip()
            self.db.execute("UPDATE roles SET remark=? WHERE id=?", (new_remark, role_id))
            self.update_status_lists()
            self.refresh_visible_panels()
            messagebox.showinfo("保存成功", "备注已保存", parent=dialog)

        ttk.Button(remark_frame, text="保存备注", command=save_remark, style="Accent.TButton").pack(pady=5)

        # ---- 底部关闭按钮（放在整个窗口底部） ----
        btn_frame = ttk.Frame(dialog)
        btn_frame.pack(fill=tk.X, pady=10)
        ttk.Button(btn_frame, text="关闭", command=on_close, style="Accent.TButton").pack(side=tk.RIGHT, padx=5)

        disable_all_buttons_focus(dialog)
    

    def _update_trade_banned(self, role_id: int, value: bool):
        now_str = datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')
        if value:
            self.db.execute("UPDATE roles SET trade_banned=1, trade_banned_time=? WHERE id=?", (now_str, role_id))
        else:
            self.db.execute("UPDATE roles SET trade_banned=0, trade_banned_time=NULL WHERE id=?", (role_id,))
        self.update_status_lists()

    def _toggle_trade_banned(self):
        info = self._get_selected_role_info()
        if not info:
            messagebox.showwarning("提示", "请先选择一个角色或组", parent=self)
            return
        role_id, role_name, is_group = info
        current = self.db.fetch_one("SELECT trade_banned FROM roles WHERE id=?", (role_id,))[0]
        new_val = 0 if current else 1
        now_str = datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')
        if new_val:
            self.db.execute("UPDATE roles SET trade_banned=1, trade_banned_time=? WHERE id=?", (now_str, role_id))
            if is_group:
                self.db.execute("UPDATE roles SET trade_banned=1, trade_banned_time=? WHERE parent_group_id=?", (now_str, role_id))
        else:
            self.db.execute("UPDATE roles SET trade_banned=0, trade_banned_time=NULL WHERE id=?", (role_id,))
            if is_group:
                self.db.execute("UPDATE roles SET trade_banned=0, trade_banned_time=NULL WHERE parent_group_id=?", (role_id,))
        self.update_status_lists()
        messagebox.showinfo("标记成功", f"已{'标记' if new_val else '取消标记'}封交易", parent=self)

    def _show_status_change_dialog(self):
        info = self._get_selected_role_info()
        if not info:
            messagebox.showwarning("提示", "请先选择一个角色或组", parent=self)
            return
        role_id, role_name, is_group = info

        # 查询当前数据和服务器
        row = self.db.fetch_one("SELECT mode, status, server, sprout_used FROM roles WHERE id=?", (role_id,))
        if not row:
            messagebox.showerror("错误", "未找到角色数据", parent=self)
            return
        current_mode, current_status, server, sprout_used = row

        # 判断是否为会员甄选服
        is_vip = self.db.is_vip_server(server) if server else False

        dialog = tk.Toplevel(self)
        dialog.title(f"状态变更 - {role_name}")
        dialog.geometry("400x330")
        dialog.transient(self)
        dialog.grab_set()

        main_frame = ttk.Frame(dialog, padding=15)
        main_frame.pack(fill=tk.BOTH, expand=True)

        # 模式选择
        ttk.Label(main_frame, text="模式:").pack(anchor="w", pady=5)
        mode_var = tk.StringVar(value=current_mode)
        # 根据是否 VIP 决定可用的模式列表
        if is_vip:
            mode_values = VIP_ALLOWED_MODES   # 仅 ["正常模式", "封号模式"]
        else:
            mode_values = Mode.ALL            # 所有模式
        mode_combo = ttk.Combobox(main_frame, textvariable=mode_var, values=mode_values, state="readonly")
        mode_combo.pack(fill=tk.X, pady=5)

        # 状态选择
        ttk.Label(main_frame, text="状态:").pack(anchor="w", pady=5)
        status_var = tk.StringVar(value=current_status)
        status_combo = ttk.Combobox(main_frame, textvariable=status_var, values=Status.ALL, state="readonly")
        status_combo.pack(fill=tk.X, pady=5)

        # 模式变更联动状态
        def on_mode_change(*args):
            new_mode = mode_var.get()
            if new_mode == Mode.NORMAL:
                status_var.set(Status.NONE)
            elif new_mode in REGRESSION_MODES:
                status_var.set(Status.OFFLINE)
            elif new_mode == Mode.UNFIXED:
                status_var.set(Status.OFFLINE)
            elif new_mode == Mode.BANNED:
                status_var.set(Status.BANNED)
            elif new_mode == Mode.SPROUT:
                if sprout_used:
                    messagebox.showerror("禁止", "该角色已使用过萌芽计划且已过期，不能再选择萌芽计划模式", parent=dialog)
                    mode_var.set(current_mode)
                    return
                status_var.set(Status.SPROUT)
        mode_var.trace("w", on_mode_change)

        # 天数输入
        ttk.Label(main_frame, text="已经进入该状态天数:").pack(anchor="w", pady=5)
        days_frame = ttk.Frame(main_frame)
        days_frame.pack(fill=tk.X, pady=5)
        ttk.Label(days_frame, text="天数:").pack(side=tk.LEFT)
        days_var = tk.IntVar(value=0)
        days_spin = ttk.Spinbox(days_frame, from_=0, to=30, textvariable=days_var, width=5)
        days_spin.pack(side=tk.LEFT, padx=5)
        days_limit_label = ttk.Label(days_frame, text="", foreground="red")
        days_limit_label.pack(side=tk.LEFT, padx=5)

        # 状态变更时更新最大天数限制
        def update_days_limit(*args):
            st = status_var.get()
            max_days = get_status_max_days(mode_var.get(), st)
            if max_days > 0:
                days_limit_label.config(text=f"(最大{max_days}天)")
                days_spin.config(to=max_days)
            else:
                days_limit_label.config(text="")
                days_spin.config(to=30)
        status_var.trace("w", update_days_limit)
        update_days_limit()

        # 按钮
        btn_frame = ttk.Frame(main_frame)
        btn_frame.pack(fill=tk.X, pady=10)

        def confirm():
            new_mode = mode_var.get()
            new_status = status_var.get()
            days = days_var.get()

            max_days = get_status_max_days(mode_var.get(), new_status)
            if max_days > 0 and days > max_days:
                messagebox.showerror("天数错误", f"{new_status}的最大天数为{max_days}天", parent=dialog)
                return

            if new_status in (Status.OFFLINE, Status.LOGIN, Status.SPROUT):
                start_time = datetime.datetime.now() - datetime.timedelta(days=days)
                start_time_str = start_time.strftime('%Y-%m-%d %H:%M:%S')
            else:
                start_time_str = None

            try:
                self.db.execute("UPDATE roles SET mode=?, status=?, start_time=? WHERE id=?",
                                (new_mode, new_status, start_time_str, role_id))
                if is_group:
                    self.db.execute("UPDATE roles SET mode=?, status=?, start_time=? WHERE parent_group_id=?",
                                    (new_mode, new_status, start_time_str, role_id))
                dialog.destroy()
                self.update_status_lists()
                messagebox.showinfo("变更成功", f"{'组' if is_group else '角色'} {role_name} 的状态已更新", parent=self)
                logging.info(f"变更状态: {role_name} -> {new_mode}/{new_status} (days: {days})")
            except Exception as e:
                messagebox.showerror("变更失败", f"状态变更出错: {str(e)}", parent=dialog)
                logging.error(f"状态变更失败: {e}")

        ttk.Button(btn_frame, text="确认变更", command=confirm, style="Accent.TButton").pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="取消", command=dialog.destroy).pack(side=tk.RIGHT, padx=5)

        disable_all_buttons_focus(dialog)


    def _show_rename_dialog(self):
        info = self._get_selected_role_info()
        if not info:
            messagebox.showwarning("提示", "请先选择一个角色或组", parent=self)
            return
        role_id, old_name, is_group = info

        dialog = tk.Toplevel(self)
        dialog.title(f"重命名 - {old_name}")
        dialog.geometry("400x200")
        dialog.transient(self)
        dialog.grab_set()

        main_frame = ttk.Frame(dialog, padding=15)
        main_frame.pack(fill=tk.BOTH, expand=True)

        ttk.Label(main_frame, text="新名称:").pack(anchor="w", pady=5)
        new_name_entry = ttk.Entry(main_frame)
        new_name_entry.pack(fill=tk.X, pady=5)
        new_name_entry.insert(0, old_name)
        new_name_entry.select_range(0, tk.END)
        new_name_entry.focus_set()

        btn_frame = ttk.Frame(main_frame)
        btn_frame.pack(fill=tk.X, pady=10)

        def confirm():
            new_name = new_name_entry.get().strip()
            if not new_name:
                messagebox.showwarning("输入错误", "名称不能为空", parent=dialog)
                return
            if new_name == old_name:
                dialog.destroy()
                return
            try:
                exists = self.db.fetch_one("SELECT 1 FROM roles WHERE name=?", (new_name,))
                if exists:
                    messagebox.showerror("错误", f"名称 '{new_name}' 已存在", parent=dialog)
                    return
                self.db.execute("UPDATE roles SET name=? WHERE id=?", (new_name, role_id))
                dialog.destroy()
                self.update_status_lists()
                messagebox.showinfo("重命名成功", f"名称已从 '{old_name}' 更改为 '{new_name}'", parent=self)
                logging.info(f"重命名: {old_name} -> {new_name}")
            except Exception as e:
                messagebox.showerror("重命名失败", f"重命名出错: {str(e)}", parent=dialog)
                logging.error(f"重命名失败: {e}")

        ttk.Button(btn_frame, text="确认", command=confirm, style="Accent.TButton").pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="取消", command=dialog.destroy).pack(side=tk.RIGHT, padx=5)
        disable_all_buttons_focus(dialog)

    def _delete_selected_items(self):
        info = self._get_selected_role_info()
        if not info:
            messagebox.showwarning("提示", "请先选择一个角色或组", parent=self)
            return
        role_id, role_name, is_group = info

        if is_group:
            member_count = self.db.fetch_one("SELECT COUNT(*) FROM roles WHERE parent_group_id=?", (role_id,))[0]
            confirm = messagebox.askyesno("确认删除",
                                          f"确定要删除组 '{role_name}' 及其所有成员 ({member_count} 个角色)吗？",
                                          parent=self)
        else:
            confirm = messagebox.askyesno("确认删除", f"确定要删除角色 '{role_name}' 吗？", parent=self)

        if not confirm:
            return

        try:
            if is_group:
                self.db.execute("DELETE FROM roles WHERE parent_group_id=?", (role_id,))
            self.db.execute("DELETE FROM roles WHERE id=?", (role_id,))
            self.update_status_lists()
            messagebox.showinfo("删除成功", f"{'组' if is_group else '角色'} '{role_name}' 已删除", parent=self)
            logging.info(f"删除{'组' if is_group else '角色'}: {role_name}")
        except Exception as e:
            messagebox.showerror("删除失败", f"删除出错: {str(e)}", parent=self)
            logging.error(f"删除失败: {e}")

    def _show_join_group_dialog(self):
        info = self._get_selected_role_info()
        if not info:
            messagebox.showwarning("提示", "请先选择一个角色", parent=self)
            return
        role_id, role_name, is_group = info
        if is_group:
            messagebox.showwarning("提示", "组不能加入另一个组，请选择角色", parent=self)
            return

        groups = self.db.fetch_all("SELECT id, name FROM roles WHERE is_group=1 ORDER BY name")
        if not groups:
            messagebox.showinfo("提示", "当前没有可用的组", parent=self)
            return

        dialog = tk.Toplevel(self)
        dialog.title("选择目标组")
        dialog.geometry("400x250")
        dialog.transient(self)
        dialog.grab_set()

        main_frame = ttk.Frame(dialog, padding=15)
        main_frame.pack(fill=tk.BOTH, expand=True)

        ttk.Label(main_frame, text=f"将角色 '{role_name}' 加入：").pack(anchor="w", pady=5)

        group_var = tk.StringVar()
        group_combo = ttk.Combobox(main_frame, textvariable=group_var, state="readonly")
        group_combo['values'] = [g[1] for g in groups]
        group_combo.pack(fill=tk.X, pady=5)
        if groups:
            group_combo.current(0)

        btn_frame = ttk.Frame(main_frame)
        btn_frame.pack(fill=tk.X, pady=10)

        def confirm():
            selected_group_name = group_var.get()
            if not selected_group_name:
                messagebox.showwarning("提示", "请选择一个组", parent=dialog)
                return
            group_id = [g[0] for g in groups if g[1] == selected_group_name][0]
            try:
                self.db.execute("UPDATE roles SET parent_group_id=? WHERE id=?", (group_id, role_id))
                dialog.destroy()
                self.update_status_lists()
                for child in self.winfo_children():
                    if isinstance(child, RoleManagerWindow):
                        child.frame._refresh_list()
                messagebox.showinfo("加入成功", f"角色 {role_name} 已加入组 {selected_group_name}", parent=self)
                logging.info(f"角色 {role_name} 加入组 {selected_group_name}")
            except Exception as e:
                messagebox.showerror("加入失败", f"发生错误: {str(e)}", parent=dialog)
                logging.error(f"加入组失败: {e}")

        ttk.Button(btn_frame, text="确认", command=confirm, style="Accent.TButton").pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="取消", command=dialog.destroy).pack(side=tk.RIGHT, padx=5)
        disable_all_buttons_focus(dialog)

    # ==================== 搜索功能 ====================
    def open_search_dialog(self):
        dialog = tk.Toplevel(self)
        dialog.title("搜索角色")
        dialog.geometry("600x500")
        dialog.transient(self)
        dialog.resizable(False, False)

        ttk.Label(dialog, text="输入角色名称或服务器:", font=('Segoe UI', 10)).pack(pady=5)
        search_entry = ttk.Entry(dialog, font=('Segoe UI', 10))
        search_entry.pack(fill=tk.X, padx=20, pady=5)
        search_entry.focus_set()

        result_frame = ttk.LabelFrame(dialog, text="搜索结果", padding=10)
        result_frame.pack(fill=tk.BOTH, expand=True, padx=20, pady=10)

        columns = ("server", "role")
        result_tree = ttk.Treeview(result_frame, columns=columns, show="headings", height=15)
        result_tree.heading("server", text="服务器")
        result_tree.heading("role", text="角色名")
        result_tree.column("server", width=150, anchor="center")
        result_tree.column("role", width=300, anchor="w")
        scrollbar = ttk.Scrollbar(result_frame, orient=tk.VERTICAL, command=result_tree.yview)
        result_tree.configure(yscrollcommand=scrollbar.set)
        result_tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        btn_frame = ttk.Frame(dialog)
        btn_frame.pack(pady=10)

        def search():
            keyword = search_entry.get().strip()
            if not keyword:
                messagebox.showwarning("提示", "请输入搜索关键词", parent=dialog)
                return
            for item in result_tree.get_children():
                result_tree.delete(item)
            roles = self.db.fetch_all("""
                SELECT id, original_name, server, parent_group_id
                FROM roles
                WHERE is_group=0 AND (original_name LIKE ? OR server LIKE ?)
                ORDER BY original_name, server
            """, (f"%{keyword}%", f"%{keyword}%"))
            if not roles:
                result_tree.insert("", "end", values=("", "无匹配结果"))
                return
            for role_id, original_name, server, parent_group_id in roles:
                result_tree.insert("", "end", values=(server, original_name), tags=(role_id, parent_group_id))

        def on_select(event):
            selected = result_tree.selection()
            if not selected:
                return
            item = selected[0]
            tags = result_tree.item(item, "tags")
            if not tags or len(tags) < 2:
                return
            role_id, parent_group_id = int(tags[0]), int(tags[1])
            self._goto_role(role_id, False, parent_group_id)
            dialog.destroy()

        result_tree.bind("<Double-1>", on_select)

        ttk.Button(btn_frame, text="搜索", command=search, style="Accent.TButton").pack(side=tk.LEFT, padx=10)
        ttk.Button(btn_frame, text="取消", command=dialog.destroy).pack(side=tk.RIGHT)

        search_entry.bind("<Return>", lambda e: search())
        disable_all_buttons_focus(dialog)

    def _goto_role(self, role_id: int, is_group: bool, parent_group_id: int = 0):
        if is_group:
            self._show_group_details_by_id(role_id)
            return
        if parent_group_id != 0:
            self._show_group_details_by_id(parent_group_id, highlight_member_id=role_id)
            return
        for status, listbox in self._status_frames.items():
            for idx in range(listbox.size()):
                if (listbox, idx) in self._row_mapping:
                    rid, isg, is_main = self._row_mapping[(listbox, idx)]
                    if rid == role_id and is_main:
                        listbox.selection_clear(0, tk.END)
                        listbox.selection_set(idx)
                        listbox.activate(idx)
                        listbox.see(idx)
                        listbox.itemconfig(idx, {'bg': 'yellow'})
                        if self._highlight_after:
                            self.after_cancel(self._highlight_after)
                        orig_bg = listbox.cget('bg')
                        self._highlight_after = self.after(3000, lambda: listbox.itemconfig(idx, {'bg': orig_bg}))
                        return
        messagebox.showinfo("提示", "角色未在主界面显示（可能属于组内），请通过组详情查看")

    # ==================== 各种操作按钮回调 ====================
    def open_server_group_manager(self):
        ServerGroupDialog(self, self.db)

    def open_role_interface(self) -> None:
        RoleManagerWindow(self)

    def open_import_windows_dialog(self) -> None:
        if not WIN32_AVAILABLE:
            messagebox.showerror("功能不可用", "窗口导入功能需要 Windows 系统并安装 pywin32 库。\n请运行: pip install pywin32 (仅Windows)", parent=self)
            return
        ImportWindowsDialog(self)

    def open_import_windows_dialog_from_hotkey(self):
        self.deiconify()
        self.lift()
        self.focus_force()
        self.open_import_windows_dialog()

    def open_hequ_query(self):
        """打开合区查询窗口，显示两条线路及跳转按钮"""
        query_win = tk.Toplevel(self)
        query_win.title("合区查询")
        query_win.geometry("500x200")
        query_win.resizable(False, False)
        query_win.transient(self)
        query_win.grab_set()

        main_frame = ttk.Frame(query_win, padding=20)
        main_frame.pack(fill=tk.BOTH, expand=True)

        # 线路一
        row1 = ttk.Frame(main_frame)
        row1.pack(fill=tk.X, pady=8)
        ttk.Label(row1, text="线路一：稀月地摊", font=('Segoe UI', 11)).pack(side=tk.LEFT)
        url1 = "https://xy.herta3.icu/gameserver"
        ttk.Button(row1, text="打开", 
                command=lambda: self._open_url_and_close(url1, query_win),
                style="Accent.TButton").pack(side=tk.RIGHT, padx=5)

        # 线路二
        row2 = ttk.Frame(main_frame)
        row2.pack(fill=tk.X, pady=8)
        ttk.Label(row2, text="线路二：梦羽AI", font=('Segoe UI', 11)).pack(side=tk.LEFT)
        url2 = "http://www.mengyugame.top/tools/server_merge_lookup.html"
        ttk.Button(row2, text="打开", 
                command=lambda: self._open_url_and_close(url2, query_win),
                style="Accent.TButton").pack(side=tk.RIGHT, padx=5)

        # 关闭按钮
        ttk.Button(main_frame, text="关闭", command=query_win.destroy, style="Accent.TButton").pack(pady=15)

    def _open_url_and_close(self, url, window):
        """用浏览器打开网址并关闭当前窗口"""
        import webbrowser
        webbrowser.open(url)
        window.destroy()


    def open_coordinate_tool(self):
        if not COORD_TOOL_AVAILABLE:
            messagebox.showerror("缺少依赖", "坐标测量工具需要安装 pyautogui、pygetwindow、Pillow 库。\n请运行：pip install pyautogui pygetwindow Pillow", parent=self)
            return
        EnhancedCoordinateSelector(self)

    def open_teaching_dialog(self) -> None:
        try:
            webbrowser.open_new("https://pan.baidu.com/s/1pVar6YhL19tpFYVBjpi7TQ?pwd=4rvw")
        except Exception as e:
            messagebox.showerror("打开失败", f"无法打开教学链接:\n{str(e)}", parent=self)

    def open_acknowledgement(self):
        dialog = tk.Toplevel(self)
        dialog.title("鸣谢")
        dialog.geometry("400x200")
        dialog.transient(self)
        dialog.grab_set()
        dialog.resizable(False, False)

        main_frame = ttk.Frame(dialog, padding=20)
        main_frame.pack(fill=tk.BOTH, expand=True)

        frame_a = ttk.Frame(main_frame)
        frame_a.pack(fill=tk.X, pady=10)
        ttk.Label(frame_a, text="角色管理器框架、角色管理制作：", font=('Segoe UI', 11, 'bold')).pack(side=tk.LEFT)
        ttk.Label(frame_a, text="幽灵~小依", font=('Segoe UI', 10)).pack(side=tk.LEFT, padx=5)
        ttk.Button(frame_a, text="详情", command=lambda: webbrowser.open_new("https://v.douyin.com/8mKYS917BCw/"),
                   style="Accent.TButton").pack(side=tk.RIGHT)

        frame_b = ttk.Frame(main_frame)
        frame_b.pack(fill=tk.X, pady=10)
        ttk.Label(frame_b, text="金条管家提供、扫描器提供：", font=('Segoe UI', 11, 'bold')).pack(side=tk.LEFT)
        ttk.Label(frame_b, text="SunnyMelor", font=('Segoe UI', 10)).pack(side=tk.LEFT, padx=5)
        ttk.Button(frame_b, text="详情", command=lambda: webbrowser.open_new("https://b23.tv/HU4zcYb"),
                   style="Accent.TButton").pack(side=tk.RIGHT)

        ttk.Button(main_frame, text="关闭", command=dialog.destroy).pack(pady=10)
        disable_all_buttons_focus(dialog)

    def open_help_dialog(self):
        dialog = tk.Toplevel(self)
        dialog.title("帮助 - 金条检测")
        dialog.geometry("500x280")
        dialog.transient(self)
        dialog.grab_set()
        dialog.resizable(False, False)

        main_frame = ttk.Frame(dialog, padding=20)
        main_frame.pack(fill=tk.BOTH, expand=True)

        ttk.Label(main_frame, text="若显示未安装依赖，请按以下步骤操作：", font=('Segoe UI', 11)).pack(anchor=tk.W, pady=5)
        ttk.Label(main_frame, text="1. 按 Win 键，输入 cmd，打开命令提示符", font=('Segoe UI', 10)).pack(anchor=tk.W, pady=2)
        ttk.Label(main_frame, text="2. 复制以下命令并粘贴到 cmd 中，按回车执行：", font=('Segoe UI', 10)).pack(anchor=tk.W, pady=5)

        copy_frame = ttk.Frame(main_frame)
        copy_frame.pack(fill=tk.X, pady=5)
        cmd_text = tk.Text(copy_frame, height=2, font=('Consolas', 10), wrap=tk.WORD, bg="#f0f0f0", relief=tk.SUNKEN, borderwidth=1)
        cmd_text.insert(tk.END, "pip install pyautogui pygetwindow pillow pywin32 onnxruntime opencv-python numpy")
        cmd_text.config(state=tk.DISABLED)
        cmd_text.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        def copy_to_clipboard():
            self.clipboard_clear()
            self.clipboard_append("pip install pyautogui pygetwindow pillow pywin32 onnxruntime opencv-python numpy")
            messagebox.showinfo("复制成功", "命令已复制到剪贴板", parent=dialog)

        copy_btn = ttk.Button(copy_frame, text="复制命令", command=copy_to_clipboard, style="Accent.TButton")
        copy_btn.pack(side=tk.RIGHT, padx=5)

        def auto_install():
            if sys.platform != 'win32':
                messagebox.showinfo("提示", "自动安装功能仅支持 Windows 系统。\n请手动打开命令提示符并执行上述命令。", parent=dialog)
                return
            cmd = "pip install pyautogui pygetwindow pillow pywin32 onnxruntime opencv-python numpy"
            try:
                subprocess.Popen(["cmd", "/k", cmd], creationflags=subprocess.CREATE_NEW_CONSOLE)
                messagebox.showinfo("提示", "已打开命令提示符窗口，请等待安装完成。\n安装完成后关闭窗口即可。", parent=dialog)
            except Exception as e:
                messagebox.showerror("错误", f"无法启动命令提示符：{e}", parent=dialog)

        install_btn = ttk.Button(main_frame, text="🔧 自动安装", command=auto_install, style="Success.TButton")
        install_btn.pack(pady=5)

        ttk.Label(main_frame, text="3. 等待安装完成，然后重新启动程序。", font=('Segoe UI', 10)).pack(anchor=tk.W, pady=5)
        disable_all_buttons_focus(dialog)

    def open_hotkey_settings(self):
        HotkeySettingsWindow(self, self.hotkey_manager)

    # ==================== 数据获取（OCR） ====================
    def fetch_gold_data_from_hotkey(self):
        self.deiconify()
        self.lift()
        self.focus_force()
        self.fetch_gold_data()

    def fetch_weekly_score_data_from_hotkey(self):
        self.deiconify()
        self.lift()
        self.focus_force()
        self.fetch_weekly_score_data()

    def _ocr_ready(self):
        """OCR 是否可用：ONNX 轻量模型或 EasyOCR 任一就绪即可。"""
        try:
            return bool(getattr(self.data_collector.ocr, 'available', False))
        except Exception as e:
            logging.error(f"检测 OCR 状态失败: {e}")
            return False

    def fetch_gold_data(self):
        if not self._ocr_ready():
            if messagebox.askyesno("缺少依赖", "OCR 引擎不可用，是否自动安装 onnxruntime？", parent=self):
                install_ocr_dependencies()
                messagebox.showinfo("提示", "安装完成后请重启程序", parent=self)
            else:
                messagebox.showwarning("提示", "请手动安装：pip install onnxruntime opencv-python numpy", parent=self)
            return

        progress_win = tk.Toplevel(self)
        progress_win.title("数据收集")
        progress_win.geometry("400x200")
        progress_win.transient(self)
        progress_win.grab_set()

        ttk.Label(progress_win, text="正在获取金条数据...", font=('Segoe UI', 12)).pack(pady=20)
        progress_bar = ttk.Progressbar(progress_win, mode='indeterminate')
        progress_bar.pack(fill=tk.X, padx=20, pady=10)
        progress_bar.start()

        status_label = ttk.Label(progress_win, text="", font=('Segoe UI', 10))
        status_label.pack(pady=10)

        def _set_status(msg):
            # 采集在后台线程执行，Tk 控件必须在主线程更新
            try:
                self.after(0, lambda: status_label.config(text=msg))
            except Exception:
                pass

        def collect():
            try:
                count = self.data_collector.collect_gold_data(_set_status)
            except Exception:
                logging.exception("获取金条数据失败")
                count = 0

            def done():
                try:
                    progress_win.destroy()
                except Exception:
                    pass
                messagebox.showinfo("完成", f"已成功更新 {count} 个角色的金条数据", parent=self)
                self.refresh_visible_panels()
                self.refresh_flow_calendars()   # 新增：刷新流水日历

            try:
                self.after(0, done)
            except Exception:
                logging.exception("关闭数据收集窗口失败")

        threading.Thread(target=collect, daemon=True).start()
        disable_all_buttons_focus(progress_win)

 
    def fetch_weekly_score_data(self):
        if not self._ocr_ready():
            if messagebox.askyesno("缺少依赖", "OCR 引擎不可用，是否自动安装 onnxruntime？", parent=self):
                install_ocr_dependencies()
                messagebox.showinfo("提示", "安装完成后请重启程序", parent=self)
            else:
                messagebox.showwarning("提示", "请手动安装：pip install onnxruntime opencv-python numpy", parent=self)
            return

        # 每次都从磁盘重新读取配置：刚用坐标工具保存的周积分区域必须能被立刻识别，
        # 否则会出现“明明配置对了仍提示未检测到周积分区域”的问题。
        config = self.data_collector.load_config()
        # 优先看全局归一化区域；旧版逐分辨率像素区域仅作兼容。
        has_score_region = bool((config.get('relative_regions') or {}).get('score'))
        for res_data in (config.get('resolutions') or {}).values():
            for p in (res_data.get('scan_profiles') or []):
                if p.get('score_region'):
                    has_score_region = True
                    break
            if has_score_region:
                break
        if not has_score_region:
            if not messagebox.askyesno("提示", "未检测到周积分区域配置，是否现在打开坐标工具进行配置？", parent=self):
                return
            self.open_coordinate_tool()
            return

        progress_win = tk.Toplevel(self)
        progress_win.title("数据收集")
        progress_win.geometry("400x200")
        progress_win.transient(self)
        progress_win.grab_set()

        ttk.Label(progress_win, text="正在获取周积分数据...", font=('Segoe UI', 12)).pack(pady=20)
        progress_bar = ttk.Progressbar(progress_win, mode='indeterminate')
        progress_bar.pack(fill=tk.X, padx=20, pady=10)
        progress_bar.start()

        status_label = ttk.Label(progress_win, text="", font=('Segoe UI', 10))
        status_label.pack(pady=10)

        def _set_status(msg):
            # 采集在后台线程执行，Tk 控件必须在主线程更新
            try:
                self.after(0, lambda: status_label.config(text=msg))
            except Exception:
                pass

        def collect():
            try:
                count = self.data_collector.collect_weekly_score_data(_set_status)
            except Exception:
                logging.exception("获取周积分数据失败")
                count = 0

            def done():
                try:
                    progress_win.destroy()
                except Exception:
                    pass
                messagebox.showinfo("完成", f"已成功更新 {count} 个角色的周积分数据", parent=self)
                # 刷新所有可见面板（回归布局、角色管理、萌芽计划、服务器信息、完成情况、周常面板等）
                self.refresh_visible_panels()

            try:
                self.after(0, done)
            except Exception:
                logging.exception("关闭数据收集窗口失败")

        threading.Thread(target=collect, daemon=True).start()
        disable_all_buttons_focus(progress_win)
        
    # ==================== 回归上线 ====================
    def activate_standby_roles(self) -> None:
        standby_roles = []
        listbox = self._status_frames.get(Status.STANDBY)
        if listbox is None:
            messagebox.showinfo("提示", "当前没有待命状态的角色")
            return
        for i in range(listbox.size()):
            if (listbox, i) in self._row_mapping:
                role_id, is_group, is_main = self._row_mapping[(listbox, i)]
                if is_main:
                    role_name = self._get_display_name(None, role_id)
                    standby_roles.append((i, role_name, is_group))
        if not standby_roles:
            messagebox.showinfo("提示", "当前没有待命状态的角色")
            return

        select_win = tk.Toplevel(self)
        select_win.title("选择待命角色")
        select_win.geometry("400x500")

        select_listbox = tk.Listbox(select_win, selectmode=tk.MULTIPLE, font=('Segoe UI', 11))
        select_listbox.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

        for _, name, is_group in standby_roles:
            display = f"📁 {name}" if is_group else name
            select_listbox.insert(tk.END, display)

        def confirm_selection():
            selected_indices = select_listbox.curselection()
            if not selected_indices:
                messagebox.showwarning("提示", "请选择至少一个角色", parent=select_win)
                return
            selected = [standby_roles[i] for i in selected_indices]
            success_count = 0
            for _, name, is_group in selected:
                if is_group:
                    result = self.db.fetch_one("SELECT id FROM roles WHERE original_name=? AND is_group=1 AND status=?", (name, Status.STANDBY))
                else:
                    result = self.db.fetch_one("SELECT id FROM roles WHERE original_name=? AND is_group=0 AND status=?", (name, Status.STANDBY))
                if result:
                    role_id = result[0]
                    try:
                        self.db.execute("UPDATE roles SET status=?, start_time=? WHERE id=?",
                                        (Status.LOGIN, datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S'), role_id))
                        if is_group:
                            self.db.execute("UPDATE roles SET status=?, start_time=? WHERE parent_group_id=?",
                                            (Status.LOGIN, datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S'), role_id))
                        success_count += 1
                    except Exception as e:
                        logging.error(f"上号失败 {name}: {e}")
            select_win.destroy()
            self.update_status_lists()
            messagebox.showinfo("上号完成", f"成功激活 {success_count}/{len(selected)} 个角色", parent=self)

        btn_frame = ttk.Frame(select_win)
        btn_frame.pack(fill=tk.X, padx=10, pady=10)
        ttk.Button(btn_frame, text="确认上号", command=confirm_selection, style="Accent.TButton").pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="取消", command=select_win.destroy).pack(side=tk.RIGHT, padx=5)
        disable_all_buttons_focus(select_win)

    # ==================== 周常重置和定时任务 ====================
    def _check_and_perform_weekly_reset_on_startup(self):
        row = self.db.fetch_one("SELECT last_reset_time FROM last_reset WHERE id=1")
        if not row:
            return
        try:
            last_reset = datetime.datetime.strptime(row[0], '%Y-%m-%d %H:%M:%S')
        except:
            last_reset = datetime.datetime(2000, 1, 1)
        now = datetime.datetime.now()
        if (now - last_reset).days >= 7:
            logging.info("检测到超过7天未重置，立即执行周积分和周常重置")
            self.db.reset_weekly_scores()
            self.db.execute("UPDATE roles SET weekly_raid_completed=0, alliance_completed=0, iron_hand_completed=0")
            now_str = now.strftime('%Y-%m-%d %H:%M:%S')
            self.db.execute("UPDATE last_reset SET last_reset_time=? WHERE id=1", (now_str,))
            self.update_status_lists()
            logging.info("启动补偿重置完成")

    def _manual_reset_weekly(self):
        """手动清空所有角色的周积分、周本、联盟、铁手完成状态"""
        # 确保 weekly_task_reset 表存在
        try:
            self.db.execute("SELECT 1 FROM weekly_task_reset LIMIT 1")
        except sqlite3.OperationalError:
            self.db.execute('''CREATE TABLE IF NOT EXISTS weekly_task_reset
                            (id INTEGER PRIMARY KEY, last_reset_time TEXT)''')
            self.db.execute("INSERT OR IGNORE INTO weekly_task_reset (id, last_reset_time) VALUES (1, '2026-01-01 00:00:00')")

        if not messagebox.askyesno("确认清空", "确定要清空所有角色的周积分和周常状态吗？\n此操作不可撤销！", parent=self):
            return

        try:
            # 清空周积分
            self.db.execute("UPDATE roles SET weekly_score=0")
            # 清空周常完成标记
            self.db.execute("UPDATE roles SET weekly_raid_completed=0, alliance_completed=0, iron_hand_completed=0")
            # 更新重置时间
            now_str = datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')
            self.db.execute("UPDATE last_reset SET last_reset_time=? WHERE id=1", (now_str,))
            self.db.execute("UPDATE weekly_task_reset SET last_reset_time=? WHERE id=1", (now_str,))

            # 刷新所有可见面板（回归布局、角色管理、萌芽计划、服务器信息、完成情况、周常面板等）
            self.refresh_visible_panels()

            messagebox.showinfo("清空成功", "所有角色的周积分和周常状态已重置为0", parent=self)
            logging.info("手动清空周积分和周常状态")
        except Exception as e:
            messagebox.showerror("清空失败", f"发生错误：{str(e)}", parent=self)
            logging.error(f"手动清空失败: {e}")

    def schedule_daily_gold_snapshot(self):
        now = datetime.datetime.now()
        next_midnight = now.replace(hour=0, minute=0, second=0, microsecond=0) + datetime.timedelta(days=1)
        delay = (next_midnight - now).total_seconds()
        self.after(int(delay * 1000), self._do_daily_gold_snapshot)

    def _do_daily_gold_snapshot(self):
        self.db.record_daily_gold_snapshot()
        logging.info(f"金条快照已记录，日期 {datetime.date.today().isoformat()}")
        self.refresh_flow_calendars()   # 新增：刷新流水日历
        self.schedule_daily_gold_snapshot()

    # ==================== 导出导入 ====================
    def open_export_dialog(self):
        dialog = tk.Toplevel(self)
        dialog.title("选择导出内容")
        dialog.geometry("300x360")  # 高度从 250 调整为 320，容纳新按钮
        dialog.resizable(False, False)
        dialog.transient(self)
        dialog.grab_set()

        ttk.Label(dialog, text="请选择要导出的数据类型：", font=('Segoe UI', 10, 'bold')).pack(pady=15)
        ttk.Button(dialog, text="💰 导出所有服务器金条", command=lambda: self.export_gold_csv(dialog),
                style="Accent.TButton").pack(fill=tk.X, padx=30, pady=8)
        ttk.Button(dialog, text="🚫 导出封号/封交易角色", command=lambda: self.export_banned_csv(dialog),
                style="Danger.TButton").pack(fill=tk.X, padx=30, pady=8)
        ttk.Button(dialog, text="🌱 导出萌芽计划", command=lambda: self.export_sprout_csv(dialog),
                style="Success.TButton").pack(fill=tk.X, padx=30, pady=8)
        # 新增：导出会员服
        ttk.Button(dialog, text="⭐ 导出会员服", command=lambda: self.export_vip_csv(dialog),
                style="Gold.TButton").pack(fill=tk.X, padx=30, pady=8)
        ttk.Button(dialog, text="📘 导出经典服金条", command=lambda: self.export_gold_classic(dialog),
                style="Accent.TButton").pack(fill=tk.X, padx=30, pady=5)
        ttk.Button(dialog, text="📗 导出共创服金条", command=lambda: self.export_gold_coop(dialog),
                style="Success.TButton").pack(fill=tk.X, padx=30, pady=5)

        ttk.Button(dialog, text="关闭", command=dialog.destroy).pack(pady=10)
        disable_all_buttons_focus(dialog)

    def _do_csv_export(self, headers, rows, default_name):
        file_path = filedialog.asksaveasfilename(
            defaultextension=".csv",
            filetypes=[("CSV 文件", "*.csv"), ("所有文件", "*.*")],
            title="保存导出文件",
            initialfile=default_name
        )
        if not file_path:
            return
        try:
            with open(file_path, 'w', newline='', encoding='utf-8-sig') as f:
                writer = csv.writer(f)
                # 插入日期行
                writer.writerow(["日期", datetime.date.today().isoformat()])
                # 写入表头
                writer.writerow(headers)
                # 写入数据
                writer.writerows(rows)
            messagebox.showinfo("导出成功", f"已保存到:\n{file_path}", parent=self)
            logging.info(f"导出CSV: {file_path}, 记录数: {len(rows)}")
        except Exception as e:
            messagebox.showerror("导出失败", f"导出出错:\n{str(e)}", parent=self)
            logging.error(f"导出CSV失败: {e}")
    

    def export_gold_csv(self, dialog=None):
        roles = self.db.fetch_all("""
            SELECT original_name, server, gold
            FROM roles
            WHERE is_group = 0
            ORDER BY server, original_name
        """)
        if not roles:
            messagebox.showinfo("提示", "没有可导出的角色数据", parent=self)
            return

        rows = []
        for original_name, server, gold in roles:
            server = server or "未知服务器"
            # 判断服务器类型
            if self.db.is_server_coop(server):
                server_type = "共创服"
            else:
                server_type = "经典服"
            group_name = self.db.get_group_for_server(server) or ""
            # 新顺序：服务器类型、角色名、合区名、服务器、金条
            rows.append([server_type, original_name, group_name, server, str(gold)])

        if dialog:
            dialog.destroy()
        self._do_csv_export(
            ["服务器类型", "角色名", "合区名", "服务器", "金条"],
            rows,
            "角色金条导出.csv"
        )
    
    def export_gold_classic(self, dialog=None):
        """导出经典服金条（非共创服）"""
        self._export_gold_by_type("经典服", dialog)

    def export_gold_coop(self, dialog=None):
        """导出共创服金条"""
        self._export_gold_by_type("共创服", dialog)

    def _export_gold_by_type(self, server_type, dialog=None):
        """
        按服务器类型导出金条
        server_type: "经典服" 或 "共创服"
        """
        # 查询所有非组角色
        roles = self.db.fetch_all("""
            SELECT original_name, server, gold
            FROM roles
            WHERE is_group = 0
            ORDER BY server, original_name
        """)
        if not roles:
            messagebox.showinfo("提示", "没有可导出的角色数据", parent=self)
            return

        rows = []
        for original_name, server, gold in roles:
            server = server or "未知服务器"
            # 判断服务器类型
            is_coop = self.db.is_server_coop(server)
            if server_type == "经典服" and is_coop:
                continue
            if server_type == "共创服" and not is_coop:
                continue

            # 获取合区名
            group_name = self.db.get_group_for_server(server) or ""
            # 行顺序：服务器类型、角色名、合区名、服务器、金条
            rows.append([server_type, original_name, group_name, server, str(gold)])

        if not rows:
            messagebox.showinfo("提示", f"没有 {server_type} 角色数据", parent=self)
            return

        if dialog:
            dialog.destroy()
        self._do_csv_export(
            ["服务器类型", "角色名", "合区名", "服务器", "金条"],
            rows,
            f"{server_type}角色金条导出.csv"
        )

    def export_banned_csv(self, dialog=None):
        roles = self.db.fetch_all("""
            SELECT original_name, server, status, trade_banned
            FROM roles
            WHERE is_group = 0 AND (status = ? OR trade_banned = 1)
            ORDER BY server, original_name
        """, (Status.BANNED,))
        if not roles:
            messagebox.showinfo("提示", "没有被封号或封交易的角色", parent=self)
            return

        rows = []
        for original_name, server, status, trade_banned in roles:
            server = server or "未知服务器"
            banned = "是" if status == Status.BANNED else "否"
            trade = "是" if trade_banned else "否"
            rows.append([original_name, server, banned, trade])

        if dialog:
            dialog.destroy()
        self._do_csv_export(["角色名", "服务器", "是否封号", "是否封交易"], rows, "封号封交易角色.csv")

    def export_sprout_csv(self, dialog=None):
        roles = self.db.fetch_all("""
            SELECT id, original_name, server, status, start_time
            FROM roles
            WHERE is_group = 0 AND status = ?
            ORDER BY original_name
        """, (Status.SPROUT,))
        if not roles:
            messagebox.showinfo("提示", "没有萌芽计划中的角色", parent=self)
            return

        rows = []
        for role_id, original_name, server, status, start_time in roles:
            server = server or "未知服务器"
            remaining = "N/A"
            if start_time:
                state = create_state(role_id, status, self.db)
                remaining, _ = state.get_remaining_time()
            rows.append([original_name, server, status, remaining])

        if dialog:
            dialog.destroy()
        self._do_csv_export(["角色名", "服务器", "状态", "剩余时间"], rows, "萌芽计划角色.csv")

    def export_to_csv(self):
        self.open_export_dialog()

    def export_vip_csv(self, dialog=None):
        """导出会员甄选服所有普通角色的角色名、金条、状态、备注"""
        roles = self.db.fetch_all("""
            SELECT original_name, gold, remark, mode
            FROM roles
            WHERE server = ? AND is_group = 0
            ORDER BY original_name
        """, (VIP_SERVER_NAME,))
        
        if not roles:
            messagebox.showinfo("提示", "当前没有会员服角色可导出", parent=self)
            return

        # 模式显示名称映射
        mode_display_map = {
            Mode.NORMAL: "未购",
            Mode.PURCHASED: "已购",
            Mode.BANNED: "封号",
        }

        rows = []
        for original_name, gold, remark, mode in roles:
            status_display = mode_display_map.get(mode, mode)  # 若未映射则显示原值
            rows.append([original_name, str(gold), status_display, remark if remark else ""])

        if dialog:
            dialog.destroy()
        self._do_csv_export(["角色名", "金条", "状态", "备注"], rows, "会员服角色.csv")

    def export_data(self):
        roles = self.db.fetch_all("SELECT name, mode, status, start_time, is_group, parent_group_id, trade_banned, sprout_used, gold, weekly_score, weekly_limit, server, original_name, weekly_raid_completed, alliance_completed, iron_hand_completed, remark FROM roles")
        data = []
        for row in roles:
            data.append({
                "name": row[0], "mode": row[1], "status": row[2], "start_time": row[3],
                "is_group": row[4], "parent_group_id": row[5], "trade_banned": row[6],
                "sprout_used": row[7], "gold": row[8], "weekly_score": row[9],
                "weekly_limit": row[10], "server": row[11], "original_name": row[12],
                "weekly_raid_completed": row[13], "alliance_completed": row[14], "iron_hand_completed": row[15], "remark": row[16]
            })
        file_path = filedialog.asksaveasfilename(defaultextension=".json", filetypes=[("JSON文件", "*.json")],
                                                title="保存数据", initialfile="角色数据备份.json")
        if not file_path:
            return
        try:
            with open(file_path, 'w', encoding='utf-8') as f:
                json.dump(data, f, ensure_ascii=False, indent=2)
            messagebox.showinfo("导出成功", f"数据已成功导出到:\n{file_path}", parent=self)
            logging.info(f"数据导出到: {file_path}")
        except Exception as e:
            messagebox.showerror("导出失败", f"导出数据时出错:\n{str(e)}", parent=self)
            logging.error(f"导出失败: {e}")

    def open_data_migration_dialog(self):
        dialog = tk.Toplevel(self)
        dialog.title("数据迁移")
        dialog.geometry("600x700")
        dialog.resizable(False, False)
        dialog.transient(self)
        dialog.grab_set()

        main_frame = ttk.Frame(dialog, padding=20)
        main_frame.pack(fill=tk.BOTH, expand=True)

        ttk.Label(main_frame, text="请选择要执行的操作：", font=('Segoe UI', 10, 'bold')).pack(pady=(0, 15))

        btn_frame = ttk.Frame(main_frame)
        btn_frame.pack(fill=tk.X)

        ttk.Button(btn_frame, text="📤 导出数据", command=lambda: self._perform_migration(dialog, self.export_data),
                   style="Accent.TButton").pack(side=tk.LEFT, padx=10, expand=True, fill=tk.X)

        ttk.Button(btn_frame, text="📥 导入数据", command=lambda: self._perform_migration(dialog, self.import_data),
                   style="Accent.TButton").pack(side=tk.LEFT, padx=10, expand=True, fill=tk.X)

        ttk.Button(btn_frame, text="取消", command=dialog.destroy).pack(side=tk.LEFT, padx=10, expand=True, fill=tk.X)
        disable_all_buttons_focus(dialog)

    def _perform_migration(self, dialog: tk.Toplevel, action):
        dialog.destroy()
        action()

    def import_data(self):
        file_path = filedialog.askopenfilename(
            filetypes=[("JSON/CSV文件", "*.json *.csv"), ("JSON文件", "*.json"), ("CSV文件", "*.csv")],
            title="选择导入文件"
        )
        if not file_path:
            return

        data = None
        try:
            with open(file_path, 'r', encoding='utf-8-sig') as f:
                content = f.read().strip()
                if not content:
                    raise ValueError("文件为空")
                data = json.loads(content)
        except (json.JSONDecodeError, ValueError) as e:
            try:
                data = self._parse_csv(file_path)
            except Exception as csv_err:
                messagebox.showerror("读取失败",
                                    f"无法读取文件（不是有效的 JSON 或 CSV 格式）:\nJSON错误: {e}\nCSV错误: {csv_err}",
                                    parent=self)
                return

        is_old_format = not any('original_name' in item or 'server' in item for item in data)
        if is_old_format:
            self._import_old_format(data)
        else:
            self._import_new_format(data)

    def _parse_csv(self, file_path):
        with open(file_path, 'r', encoding='utf-8-sig', newline='') as f:
            reader = csv.DictReader(f)
            fields = [c.strip() for c in (reader.fieldnames or []) if c]
            rows = list(reader)
        if not fields:
            raise ValueError("CSV 文件为空或缺少表头")

        # 旧版导出的标准格式
        if all(c in fields for c in ['角色名称', '模式', '状态', '是否组', '父组ID']):
            data = []
            for row in rows:
                row = {str(k).strip(): (v or '').strip() for k, v in row.items() if k}
                if not row.get('角色名称'):
                    continue
                data.append({
                    "name": row['角色名称'],
                    "mode": row['模式'],
                    "status": row['状态'],
                    "start_time": row.get('开始时间') or None,
                    "is_group": 1 if row['是否组'] == '是' else 0,
                    "parent_group_id": int(row['父组ID']) if row['父组ID'].isdigit() else 0,
                })
            return data

        # 通用角色表：兼容「角色名/服务器/金条…」等导出表
        def pick(row, names):
            for n in names:
                if n in row and row[n]:
                    return row[n].strip()
            return ''

        def to_int(value, default=0):
            digits = re.sub(r'[^\d-]', '', value or '')
            try:
                return int(digits)
            except ValueError:
                return default

        data = []
        for raw in rows:
            row = {str(k).strip(): (v or '').strip() for k, v in raw.items() if k}
            name = pick(row, ['角色名', '角色名称', '名称', 'name'])
            if not name:
                continue
            data.append({
                "name": name,
                "original_name": name,
                "server": pick(row, ['服务器', 'server']),
                "mode": pick(row, ['模式', 'mode']) or Mode.NORMAL,
                "status": pick(row, ['状态', 'status']) or Status.NONE,
                "start_time": pick(row, ['开始时间', 'start_time']) or None,
                "is_group": 1 if pick(row, ['是否组', 'is_group']) in ('是', '1', 'true', 'True') else 0,
                "parent_group_id": 0,
                "trade_banned": 1 if pick(row, ['是否封交易', '封交易', 'trade_banned']) in ('是', '1', 'true', 'True') else 0,
                "sprout_used": to_int(pick(row, ['是否用萌芽', 'sprout_used'])),
                "gold": to_int(pick(row, ['金条', 'gold'])),
                "weekly_score": to_int(pick(row, ['周积分', '积分', 'weekly_score'])),
                "weekly_limit": to_int(pick(row, ['周积分上限', '周上限', 'weekly_limit']), 600) or 600,
                "weekly_raid_completed": to_int(pick(row, ['周本', '周本完成', 'weekly_raid_completed'])),
                "alliance_completed": to_int(pick(row, ['联盟', '联盟完成', 'alliance_completed'])),
                "iron_hand_completed": to_int(pick(row, ['铁手', '铁手完成', 'iron_hand_completed'])),
                "remark": pick(row, ['备注', 'remark']),
            })
        if not data:
            raise ValueError("CSV 中未识别到角色列（需要 角色名/服务器 等表头）")
        return data

    def _import_old_format(self, data):
        groups = [item for item in data if item.get("is_group") == 1]
        members = [item for item in data if item.get("is_group") == 0]

        used_names = set()
        used_keys = set()
        existing_roles = self.db.fetch_all("SELECT name, original_name, server FROM roles")
        for name, original_name, server in existing_roles:
            used_names.add(name)
            used_keys.add((original_name, server))

        old_group_id_to_new_id = {}

        for item in groups:
            old_id = item.get("id")
            old_name = item["name"]
            original_name = old_name
            server = ""

            key = (original_name, server)
            final_original = original_name
            suffix = 1
            while key in used_keys:
                final_original = f"{original_name}({suffix})"
                key = (final_original, server)
                suffix += 1
            used_keys.add(key)

            final_name = final_original
            name_suffix = 1
            while final_name in used_names:
                final_name = f"{final_original}({name_suffix})"
                name_suffix += 1
            used_names.add(final_name)

            mode = item.get("mode", Mode.NORMAL)
            status = item.get("status", Status.NONE)
            start_time = item.get("start_time")
            try:
                self.db.execute(
                    """INSERT INTO roles
                    (name, mode, status, start_time, is_group, parent_group_id,
                        trade_banned, sprout_used, gold, weekly_score, weekly_limit, server, original_name,
                        weekly_raid_completed, alliance_completed, remark)
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)""",
                    (final_name, mode, status, start_time, 1, 0, 0, 0, 0, 0, 600, server, final_original, 0, 0, '')
                )
                new_id = self.db.fetch_one("SELECT id FROM roles WHERE original_name=? AND server=?", (final_original, server))[0]
                if old_id:
                    old_group_id_to_new_id[old_id] = new_id
            except Exception as e:
                logging.error(f"导入组失败 {old_name}: {e}")

        imported_count = 0
        renamed_count = 0
        for item in members:
            old_name = item["name"]
            match = re.match(r'^(.+)\((.+)\)$', old_name)
            if match:
                original_name = match.group(1)
                server = match.group(2)
            else:
                original_name = old_name
                server = ""

            old_parent = item.get("parent_group_id", 0)
            parent_id = old_group_id_to_new_id.get(old_parent, 0)

            key = (original_name, server)
            final_original = original_name
            suffix = 1
            while key in used_keys:
                final_original = f"{original_name}({suffix})"
                key = (final_original, server)
                suffix += 1
            used_keys.add(key)
            if final_original != original_name:
                renamed_count += 1

            final_name = final_original
            name_suffix = 1
            while final_name in used_names:
                final_name = f"{final_original}({name_suffix})"
                name_suffix += 1
            used_names.add(final_name)

            mode = item.get("mode", Mode.NORMAL)
            status = item.get("status", Status.NONE)
            start_time = item.get("start_time")
            try:
                self.db.execute(
                    """INSERT INTO roles
                    (name, mode, status, start_time, is_group, parent_group_id,
                        trade_banned, sprout_used, gold, weekly_score, weekly_limit, server, original_name,
                        weekly_raid_completed, alliance_completed, remark)
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)""",
                    (final_name, mode, status, start_time, 0, parent_id, 0, 0, 0, 0, 600, server, final_original, 0, 0, '')
                )
                imported_count += 1
            except Exception as e:
                logging.error(f"导入成员失败 {old_name}: {e}")

        self.update_status_lists()
        msg = f"导入完成!\n成功导入: {imported_count} 项"
        if renamed_count > 0:
            msg += f"\n重命名导入: {renamed_count} 项"
        messagebox.showinfo("导入成功", msg, parent=self)
        logging.info(f"导入完成: {imported_count}项, 重命名: {renamed_count}项")

    def _import_new_format(self, data):
        groups = [item for item in data if item["is_group"] == 1]
        members = [item for item in data if item["is_group"] == 0]

        existing_names = {name[0] for name in self.db.fetch_all("SELECT name FROM roles")}
        name_mapping = {}
        imported_count = 0
        renamed_count = 0

        for item in groups:
            original_name = item.get("original_name", item["name"])
            new_name = self._unique_name(item["name"], existing_names)
            if new_name != item["name"]:
                renamed_count += 1
            name_mapping[item["name"]] = new_name
            existing_names.add(new_name)
            try:
                self.db.execute(
                    "INSERT INTO roles (name, mode, status, start_time, is_group, parent_group_id, trade_banned, sprout_used, gold, weekly_score, weekly_limit, server, original_name, weekly_raid_completed, alliance_completed, iron_hand_completed, remark) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)",
                    (new_name, item["mode"], item["status"], item["start_time"], 1, 0, item.get("trade_banned", 0), item.get("sprout_used", 0), item.get("gold", 0), item.get("weekly_score", 0), item.get("weekly_limit", 600), item.get("server", ""), original_name, item.get("weekly_raid_completed", 0), item.get("alliance_completed", 0), item.get("iron_hand_completed", 0), item.get("remark", ""))
                )
                imported_count += 1
            except Exception as e:
                logging.error(f"导入组失败 {original_name}: {e}")

        for item in members:
            original_name = item.get("original_name", item["name"])
            new_name = self._unique_name(item["name"], existing_names)
            if new_name != item["name"]:
                renamed_count += 1
            existing_names.add(new_name)

            parent_original = item["parent_group_id"]
            parent_id = 0
            if parent_original:
                new_group_name = name_mapping.get(parent_original)
                if new_group_name:
                    result = self.db.fetch_one("SELECT id FROM roles WHERE name=?", (new_group_name,))
                    if result:
                        parent_id = result[0]

            try:
                self.db.execute(
                    "INSERT INTO roles (name, mode, status, start_time, is_group, parent_group_id, trade_banned, sprout_used, gold, weekly_score, weekly_limit, server, original_name, weekly_raid_completed, alliance_completed, remark) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)",
                    (new_name, item["mode"], item["status"], item["start_time"], 0, parent_id, item.get("trade_banned", 0), item.get("sprout_used", 0), item.get("gold", 0), item.get("weekly_score", 0), item.get("weekly_limit", 600), item.get("server", ""), original_name, item.get("weekly_raid_completed", 0), item.get("alliance_completed", 0), item.get("remark", ""))
                )
                imported_count += 1
            except Exception as e:
                logging.error(f"导入成员失败 {original_name}: {e}")

        self.update_status_lists()
        msg = f"导入完成!\n成功导入: {imported_count} 项"
        if renamed_count > 0:
            msg += f"\n重命名导入: {renamed_count} 项"
        messagebox.showinfo("导入成功", msg, parent=self)
        logging.info(f"导入完成: {imported_count}项, 重命名: {renamed_count}项")

    def _unique_name(self, name: str, existing: Set[str]) -> str:
        if name not in existing:
            return name
        counter = 1
        while True:
            new_name = f"{name}({counter})"
            if new_name not in existing:
                return new_name
            counter += 1

    def create_tray_icon(self):
        """使用 win32gui 创建系统托盘图标（左键显示窗口，右键弹出退出菜单）"""
        try:
            # 注册窗口类
            wc = win32gui.WNDCLASS()
            wc.hInstance = win32api.GetModuleHandle(None)
            wc.lpszClassName = "RoleManagerTrayWindowClass"
            wc.lpfnWndProc = self._tray_wnd_proc
            class_atom = win32gui.RegisterClass(wc)

            # 创建隐藏窗口
            self._tray_hwnd = win32gui.CreateWindow(
                class_atom, "TrayWindow", 0, 0, 0, 0, 0, 0, 0,
                win32api.GetModuleHandle(None), None
            )

            # 加载图标
            icon_path = self.get_icon_path()
            if icon_path and os.path.exists(icon_path):
                hicon = win32gui.LoadImage(0, icon_path, win32con.IMAGE_ICON, 0, 0,
                                        win32con.LR_LOADFROMFILE | win32con.LR_DEFAULTSIZE)
            else:
                hicon = win32gui.LoadIcon(0, win32con.IDI_APPLICATION)

            # 添加托盘图标
            self._tray_nid = (self._tray_hwnd, 0,
                            win32gui.NIF_ICON | win32gui.NIF_MESSAGE | win32gui.NIF_TIP,
                            win32con.WM_USER + 20, hicon, "角色状态管理器")
            win32gui.Shell_NotifyIcon(win32gui.NIM_ADD, self._tray_nid)
            self._tray_hicon = hicon
            self._tray_menu_created = False
            self._tray_created = True   # 标记托盘已成功创建
            logging.info("系统托盘图标创建成功")
        except Exception as e:
            logging.error(f"创建系统托盘图标失败: {e}")
            self._tray_created = False
            # 清理可能的部分资源
            if hasattr(self, '_tray_hwnd'):
                try:
                    win32gui.DestroyWindow(self._tray_hwnd)
                except:
                    pass
            self._tray_hwnd = None
            self._tray_nid = None

    def _tray_wnd_proc(self, hwnd, msg, wparam, lparam):
        """托盘隐藏窗口的消息处理函数"""
        if msg == win32con.WM_USER + 20:   # 自定义托盘消息
            if lparam == win32con.WM_LBUTTONUP:
                # 左键点击：显示主窗口
                self.show_window_from_tray()
            elif lparam == win32con.WM_RBUTTONUP:
                # 右键点击：弹出菜单
                self._show_tray_menu()
        elif msg == win32con.WM_COMMAND:
            # 菜单命令处理
            cmd = wparam & 0xFFFF
            if cmd == 1:      # 退出
                self._quit_from_tray()
        elif msg == win32con.WM_DESTROY:
            win32gui.PostQuitMessage(0)
        return win32gui.DefWindowProc(hwnd, msg, wparam, lparam)

    def open_window_layout_manager(self):
        WindowLayoutManager(self)

    def _show_tray_menu(self):
        """创建并显示托盘右键菜单"""
        if not self._tray_menu_created:
            self._tray_menu = win32gui.CreatePopupMenu()
            win32gui.AppendMenu(self._tray_menu, win32con.MF_STRING, 1, "退出(&X)")
            self._tray_menu_created = True
        # 获取鼠标位置
        cursor_pos = win32gui.GetCursorPos()
        # 显示菜单（需要暂时将主窗口置为前台，否则菜单可能不响应）
        win32gui.SetForegroundWindow(self._tray_hwnd)
        win32gui.TrackPopupMenu(self._tray_menu, win32con.TPM_LEFTALIGN | win32con.TPM_RIGHTBUTTON,
                                cursor_pos[0], cursor_pos[1], 0, self._tray_hwnd, None)
        win32gui.PostMessage(self._tray_hwnd, win32con.WM_NULL, 0, 0)

    def show_window_from_tray(self):
        """从托盘恢复并显示主窗口"""
        self.deiconify()      # 如果窗口是隐藏状态（withdrawn），恢复
        self.lift()
        self.focus_force()
        # 确保窗口不在最小化状态
        if self.state() == 'iconic':
            self.state('normal')

    def _quit_from_tray(self):
        """从托盘菜单退出程序"""
        # 删除托盘图标
        if hasattr(self, '_tray_nid'):
            win32gui.Shell_NotifyIcon(win32gui.NIM_DELETE, self._tray_nid)
        # 销毁隐藏窗口
        if hasattr(self, '_tray_hwnd'):
            win32gui.DestroyWindow(self._tray_hwnd)
        # 退出程序
        self.quit()
        self.destroy()

    def _cleanup_tray(self):
        """安全地删除托盘图标（如果存在）"""
        if not hasattr(self, '_tray_created') or not self._tray_created:
            return
        try:
            if hasattr(self, '_tray_nid'):
                win32gui.Shell_NotifyIcon(win32gui.NIM_DELETE, self._tray_nid)
        except Exception as e:
            logging.error(f"删除托盘图标时出错: {e}")
        try:
            if hasattr(self, '_tray_hwnd'):
                win32gui.DestroyWindow(self._tray_hwnd)
        except:
            pass
        # 清除标志
        self._tray_created = False
        self._tray_nid = None
        self._tray_hwnd = None

    # ==================== 底部状态栏查看列表 ====================
    class LoginStatusListWindow(tk.Toplevel):
        def __init__(self, parent, db):
            super().__init__(parent)
            self.db = db
            self.parent = parent
            self.title("卡好回归角色列表")
            self.geometry("700x500")
            self.transient(parent)
            self.grab_set()

            columns = ("角色名", "服务器", "状态", "剩余时间", "备注")
            self.tree = ttk.Treeview(self, columns=columns, show="headings")
            self.tree.heading("角色名", text="角色名")
            self.tree.heading("服务器", text="服务器")
            self.tree.heading("状态", text="状态")
            self.tree.heading("剩余时间", text="剩余时间")
            self.tree.heading("备注", text="备注")
            self.tree.column("角色名", width=150)
            self.tree.column("服务器", width=120)
            self.tree.column("状态", width=80)
            self.tree.column("剩余时间", width=120)
            self.tree.column("备注", width=200)

            scrollbar = ttk.Scrollbar(self, orient=tk.VERTICAL, command=self.tree.yview)
            self.tree.configure(yscrollcommand=scrollbar.set)
            self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
            scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

            self._load_data()
            self.tree.bind("<Double-1>", self._on_double_click)

        def _load_data(self):
            roles = self.db.fetch_all(
                "SELECT id, original_name, server, start_time, remark, status "
                "FROM roles WHERE status IN (?, ?) AND is_group=0",
                (Status.STANDBY, Status.LOGIN)
            )
            for rid, name, server, start_time, remark, status in roles:
                state = create_state(rid, status, self.db)
                remaining, _ = state.get_remaining_time()
                self.tree.insert("", tk.END, values=(name, server, status, remaining, remark or ""), tags=(rid,))

        def _on_double_click(self, event):
            item = self.tree.selection()[0] if self.tree.selection() else None
            if not item:
                return
            role_id = self.tree.item(item, "tags")[0]
            self.parent._show_role_details_by_id(role_id)

    class SproutExpiredListWindow(tk.Toplevel):
        def __init__(self, parent, db):
            super().__init__(parent)
            self.db = db
            self.parent = parent
            self.title("萌芽计划≥15天角色")
            self.geometry("700x500")
            self.transient(parent)
            self.grab_set()

            columns = ("角色名", "导师", "备注")
            self.tree = ttk.Treeview(self, columns=columns, show="headings")
            self.tree.heading("角色名", text="角色名")
            self.tree.heading("导师", text="导师（萌芽计划组）")
            self.tree.heading("备注", text="备注")
            self.tree.column("角色名", width=150)
            self.tree.column("导师", width=200)
            self.tree.column("备注", width=300)
            scrollbar = ttk.Scrollbar(self, orient=tk.VERTICAL, command=self.tree.yview)
            self.tree.configure(yscrollcommand=scrollbar.set)
            self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
            scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

            self._load_data()
            self.tree.bind("<Double-1>", self._on_double_click)

        def _load_data(self):
            now = datetime.datetime.now()
            cutoff = now - datetime.timedelta(days=15)
            roles = self.db.fetch_all(
                "SELECT id, original_name, server, start_time, remark, parent_group_id FROM roles WHERE status=? AND is_group=0 AND start_time IS NOT NULL",
                (Status.SPROUT,)
            )
            for rid, name, server, start_str, remark, parent_group_id in roles:
                try:
                    start = datetime.datetime.strptime(start_str, '%Y-%m-%d %H:%M:%S')
                except:
                    continue
                if start < cutoff:
                    mentor = "无"
                    if parent_group_id != 0:
                        group = self.db.fetch_one("SELECT original_name FROM roles WHERE id=?", (parent_group_id,))
                        if group:
                            mentor = group[0]
                    self.tree.insert("", tk.END, values=(name, mentor, remark or ""), tags=(rid,))

        def _on_double_click(self, event):
            item = self.tree.selection()[0] if self.tree.selection() else None
            if not item:
                return
            role_id = self.tree.item(item, "tags")[0]
            self.parent._show_role_details_by_id(role_id)

    def show_login_status_list(self):
        self.LoginStatusListWindow(self, self.db)

    def show_sprout_expired_list(self):
        self.SproutExpiredListWindow(self, self.db)

    # ==================== 设置持久化 ====================
    def load_settings(self):
        """从 config.json 加载用户设置"""
        default = {
            "autostart": False,
            "autostart_show_prompt": True,
            "confirm_on_close": True,
            "default_close_action": "minimize",
            "hide_console": False,
            "auto_check_update": True   # 新增


        }
        config_path = os.path.join(APP_DATA_DIR, 'config.json')
        if os.path.exists(config_path):
            try:
                with open(config_path, 'r', encoding='utf-8') as f:
                    config = json.load(f)
                    saved = config.get("settings", {})
                    # 合并默认值
                    for key, val in default.items():
                        if key not in saved:
                            saved[key] = val
                    return saved
            except Exception:
                pass
        return default

    def save_settings(self, settings):
        """保存用户设置到 config.json"""
        config_path = os.path.join(APP_DATA_DIR, 'config.json')
        config = {}
        if os.path.exists(config_path):
            try:
                with open(config_path, 'r', encoding='utf-8') as f:
                    config = json.load(f)
            except Exception:
                pass
        config["settings"] = settings
        try:
            with open(config_path, 'w', encoding='utf-8') as f:
                json.dump(config, f, indent=2, ensure_ascii=False)
        except Exception as e:
            logging.error(f"保存设置失败: {e}")

    # ==================== 开机自启动 ====================
    def _get_startup_folder(self):
        """获取当前用户的启动文件夹路径（Windows）"""
        return os.path.join(os.environ['APPDATA'],
                            'Microsoft\\Windows\\Start Menu\\Programs\\Startup')

    def _get_shortcut_path(self):
        """返回自启动快捷方式的完整路径"""
        return os.path.join(self._get_startup_folder(), 'RoleManager.lnk')

    def is_autostart_enabled(self):
        """检查是否已设置开机自启动（快捷方式是否存在）"""
        return os.path.exists(self._get_shortcut_path())

    def set_autostart(self, enable, show_message=True):
        """
        设置开机自启动
        :param enable: True 启用，False 禁用
        :param show_message: 是否显示提示消息框
        """
        shortcut_path = self._get_shortcut_path()
        if enable:
            if os.path.exists(shortcut_path):
                if show_message:
                    messagebox.showinfo("提示", "开机自启动已启用，无需重复操作。", parent=self)
                return
            # 获取当前程序的可执行文件路径
            if getattr(sys, 'frozen', False):
                target = sys.executable
                work_dir = os.path.dirname(target)
            else:
                if show_message:
                    messagebox.showwarning(
                        "温馨提示",
                        "您正在以脚本方式运行，开机自启动功能仅对打包后的 exe 有效。\n请先使用 PyInstaller 等工具打包程序。",
                        parent=self
                    )
                return
            try:
                shell = Dispatch('WScript.Shell')
                shortcut = shell.CreateShortCut(shortcut_path)
                shortcut.Targetpath = target
                shortcut.WorkingDirectory = work_dir
                shortcut.IconLocation = target
                shortcut.save()
                if show_message:
                    messagebox.showinfo("设置成功", "已启用开机自启动，下次开机时程序将自动运行。", parent=self)
            except Exception as e:
                if show_message:
                    messagebox.showerror("设置失败", f"创建快捷方式失败：{e}", parent=self)
        else:
            if os.path.exists(shortcut_path):
                try:
                    os.remove(shortcut_path)
                    if show_message:
                        messagebox.showinfo("设置成功", "已禁用开机自启动。", parent=self)
                except Exception as e:
                    if show_message:
                        messagebox.showerror("设置失败", f"删除快捷方式失败：{e}", parent=self)
            else:
                if show_message:
                    messagebox.showinfo("提示", "开机自启动尚未启用，无需操作。", parent=self)

    def toggle_autostart(self):
        """切换开机自启动状态（按钮点击回调）"""
        if self.is_autostart_enabled():
            if messagebox.askyesno("确认", "当前已启用开机自启动，是否关闭？", parent=self):
                self.set_autostart(False, show_message=self.settings.get("autostart_show_prompt", True))
        else:
            if messagebox.askyesno("确认", "是否启用开机自启动？\n启用后，每次开机都会自动运行本程序。", parent=self):
                self.set_autostart(True, show_message=self.settings.get("autostart_show_prompt", True))
        # 同步设置中的 autostart 状态
        self.settings["autostart"] = self.is_autostart_enabled()
        self.save_settings(self.settings)

    def open_settings(self):
        """打开设置窗口"""
        SettingsWindow(self)

    def open_window_layout_manager_from_hotkey(self):
        """全局热键触发时打开窗口布局管理器"""
        self.deiconify()
        self.lift()
        self.focus_force()
        self.open_window_layout_manager()

    def show_window_from_hotkey(self):
        """全局热键：将主窗口唤出并置于最前端"""
        try:
            self.deiconify()          # 如果窗口被隐藏（withdraw），恢复显示
            self.lift()               # 提升到所有窗口之上
            self.focus_force()        # 强制获取焦点
            # 短暂置顶（1秒后取消），避免长期霸屏
            self.attributes('-topmost', True)
            self.after(1000, lambda: self.attributes('-topmost', False))
            logging.info("通过热键唤出主窗口")
        except Exception as e:
            logging.error(f"唤出主窗口失败: {e}")
        
    # ==================== 激活窗口（确保任务栏响应） ====================
    def _activate_window(self):
        """激活窗口并临时置顶，确保任务栏图标响应点击"""
        self.deiconify()          # 如果窗口最小化，恢复
        self.lift()               # 提升到最前
        self.focus_force()        # 强制获取焦点
        # 短暂置顶（1秒后取消），避免长期霸屏
        self.attributes('-topmost', True)
        self.after(1000, lambda: self.attributes('-topmost', False))

    # ==================== 关闭按钮处理 ====================
    def _on_close(self):
        """根据设置决定关闭窗口时的行为，增加「取消」选项"""
        confirm = self.settings.get("confirm_on_close", True)
        if confirm:
            # 使用 askyesnocancel，返回值：True=是，False=否，None=取消
            result = messagebox.askyesnocancel(
                "提示",
                "请选择操作：\n\n「是」   → 最小化到系统托盘\n「否」   → 直接退出程序\n「取消」 → 不做任何操作",
                icon='question',
                parent=self
            )
            if result is None:   # 用户点击取消
                return
            action = "minimize" if result else "exit"
        else:
            action = self.settings.get("default_close_action", "minimize")

        if action == "minimize":
            # 最小化到托盘或任务栏
            if hasattr(self, '_tray_created') and self._tray_created:
                self.withdraw()   # 隐藏主窗口，托盘图标保留
            else:
                self.iconify()    # 最小化到任务栏
        else:
            # 完全退出：清理托盘资源并关闭程序
            self._cleanup_tray()
            if TRAY_AVAILABLE and hasattr(self, 'tray_icon'):
                try:
                    self.tray_icon.stop()
                except:
                    pass
            self.quit()
            self.destroy()




# ------------------------ 程序入口 ------------------------
if __name__ == "__main__":
    print("正在打开程序，加载时间较长，请稍后...")
    root = tk.Tk()
    root.withdraw()

    splash = SplashScreen(root)
    splash.update_status("正在检查依赖...")

    def init_and_start():
        if not check_and_install_dependencies():
            splash.close()
            root.destroy()
            sys.exit(1)

        splash.update_status("正在初始化数据库...")
        db = DatabaseManager()
        splash.update_status("数据库初始化完成")

        splash.update_status("正在加载配置...")
        time.sleep(0.3)

        splash.update_status("正在加载 OCR 引擎...")
        data_collector = DataCollector(db, debug_save=True)
        splash.update_status("OCR 引擎加载完成")

        splash.update_status("初始化完成，正在启动主程序...")
        time.sleep(0.5)

        splash.after(0, splash.close)

        def show_main():
            root.destroy()
            app = MainInterface(db, data_collector)
            if not hasattr(app, 'open_server_group_manager'):
                app.open_server_group_manager = lambda: ServerGroupDialog(app, app.db)
            app.mainloop()

        root.after(0, show_main)

    threading.Thread(target=init_and_start, daemon=True).start()
    root.mainloop()