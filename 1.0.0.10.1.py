# -*- coding: utf-8 -*-
"""
1.0.0.10.1 - HTML UI 版本

主界面完全改为 pywebview + HTML/CSS/JS（浅色极简风格），
数据层、状态逻辑以及复杂的 tkinter 工具窗口直接复用 1.0.0.9.81。

启动方式：python 1.0.0.10.1.py
依赖：pip install pywebview
"""

import os
import sys
import json
import time
import base64
import shutil
import queue
import logging
import datetime
import threading
import importlib.util
from pathlib import Path
from typing import Any

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
LEGACY_FILE = os.path.join(BASE_DIR, "1.0.0.9.81.py")
WEBUI_DIR = os.path.join(BASE_DIR, "webui")
INDEX_FILE = os.path.join(WEBUI_DIR, "index.html")

# 打包后开屏以子进程方式启动本 exe：--splash-child <状态文件>
if len(sys.argv) >= 3 and sys.argv[1] == "--splash-child":
    try:
        _splash_child_path = os.path.join(BASE_DIR, "_splash.py")
        if os.path.exists(_splash_child_path):
            import runpy
            sys.argv = [_splash_child_path, sys.argv[2]]
            runpy.run_path(_splash_child_path, run_name="__main__")
    except Exception:
        pass
    os._exit(0)

# 回归剩余时间的"无穷大"哨兵：用很大的有限值代替 float("inf")。
# 因为 Infinity / NaN 不是合法 JSON，pywebview 回传时 JS 的 JSON.parse 会抛
# SyntaxError，导致整页数据加载失败（见报错 "seconds": Infinity）。
_REMAINING_INF = 10 ** 30


def _finite_seconds(value):
    """把 inf / nan / 非法值转成可序列化的有限大数，排序语义与 inf 一致。"""
    try:
        v = float(value)
    except (TypeError, ValueError):
        return _REMAINING_INF
    if v != v or v > 1e29 or v < -1e29:  # nan 或 ±inf
        return _REMAINING_INF
    return v


def _is_admin():
    """当前进程是否以管理员身份运行。"""
    try:
        import ctypes
        return bool(ctypes.windll.shell32.IsUserAnAdmin())
    except Exception:
        return False


def _migrate_legacy_modes(db):
    """启动时迁移旧模式名称，并修复回归状态所需的起始时间。

    正常卡回归模式 / 不固定卡回归模式 / 卡回归模式统一迁移为
    （7天）卡回归模式；待命状态迁移为登录状态。
    """
    try:
        now = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        db.execute(
            "UPDATE roles SET mode=? WHERE mode IN (?, ?, ?)",
            ("（7天）卡回归模式", "卡回归模式", "正常卡回归模式", "不固定卡回归模式"),
        )
        db.execute(
            "UPDATE roles SET status=?, start_time=? WHERE status=?",
            ("登录状态", now, "待命状态"),
        )
        # 回归模式下处于离线/登录但缺少起始时间的角色，补为当前时间
        db.execute(
            "UPDATE roles SET start_time=? WHERE mode IN (?, ?, ?) AND status IN (?, ?) "
            "AND (start_time IS NULL OR start_time='')",
            (now, "（7天）卡回归模式", "（6天）卡回归模式", "规律回归", "离线状态", "登录状态"),
        )
        # 再兜底：任何离线/登录状态缺起始时间都补齐，旧版状态机依赖该字段
        db.execute(
            "UPDATE roles SET start_time=? WHERE status IN (?, ?) "
            "AND (start_time IS NULL OR start_time='')",
            (now, "离线状态", "登录状态"),
        )
    except Exception:
        logger.exception("迁移旧模式/状态失败")


def _ensure_account_column(db):
    """确保 roles 表存在账号 / 密码 / 渠道字段（用于「一键备注」系列按钮）。"""
    try:
        columns = [row[1] for row in db.fetch_all("PRAGMA table_info(roles)")]
        if not columns:
            return
        if "account" not in columns:
            db.execute("ALTER TABLE roles ADD COLUMN account TEXT DEFAULT ''")
        if "password" not in columns:
            db.execute("ALTER TABLE roles ADD COLUMN password TEXT DEFAULT ''")
        if "channel" not in columns:
            db.execute("ALTER TABLE roles ADD COLUMN channel TEXT DEFAULT ''")
    except Exception:
        logger.exception("初始化账号/密码/渠道字段失败")


def load_legacy() -> Any:
    """动态加载旧版本模块，复用其中的数据库、状态与业务类。"""
    if not os.path.exists(LEGACY_FILE):
        raise RuntimeError("未找到旧版本文件: %s" % LEGACY_FILE)
    spec = importlib.util.spec_from_file_location("legacy_role_manager_981", LEGACY_FILE)
    if spec is None or spec.loader is None:
        raise RuntimeError("无法加载旧版本模块: %s" % LEGACY_FILE)
    module = importlib.util.module_from_spec(spec)
    sys.modules["legacy_role_manager_981"] = module
    spec.loader.exec_module(module)
    return module


_splash_proc = None
SPLASH_PY = os.path.join(BASE_DIR, "_splash.py")


def _launch_splash():
    """在独立子进程里显示开屏，避免与主进程后台线程的 Tk 根窗口冲突。"""
    if not os.path.exists(SPLASH_PY):
        return None
    try:
        import subprocess
        import tempfile
        status_file = os.path.join(
            tempfile.gettempdir(), "trae_role_splash_%d.txt" % os.getpid()
        )
        with open(status_file, "w", encoding="utf-8") as fh:
            fh.write("正在加载核心模块…")
        if getattr(sys, "frozen", False):
            # 打包后 sys.executable 是主程序本身，用专用参数让它运行开屏界面
            exe = sys.executable
            cmd = [exe, "--splash-child", status_file]
        else:
            pythonw = os.path.join(os.path.dirname(sys.executable), "pythonw.exe")
            exe = pythonw if os.path.exists(pythonw) else sys.executable
            cmd = [exe, SPLASH_PY, status_file]
        proc = subprocess.Popen(
            cmd,
            cwd=BASE_DIR,
            creationflags=0x08000000,  # CREATE_NO_WINDOW，避免闪现控制台
        )
        return {"proc": proc, "status_file": status_file}
    except Exception:
        return None


_splash_lock = threading.Lock()


def _append_splash_line(text):
    """向开屏状态文件追加一行（保留最近若干行），供开屏子进程实时显示。"""
    if _splash_proc is None or not text:
        return
    try:
        path = _splash_proc["status_file"]
        with _splash_lock:
            lines = []
            try:
                with open(path, "r", encoding="utf-8") as fh:
                    lines = fh.read().splitlines()
            except Exception:
                lines = []
            lines.append(text)
            lines = lines[-6:]
            with open(path, "w", encoding="utf-8") as fh:
                fh.write("\n".join(lines))
    except Exception:
        pass


class _SplashLogHandler(logging.Handler):
    """把启动日志（仅消息内容，去掉时间和级别）流式显示到开屏。"""

    def emit(self, record):
        try:
            _append_splash_line(record.getMessage())
        except Exception:
            pass


def _install_splash_log_handler():
    """在根 logger 上挂一个 handler，把启动期日志实时喂给开屏。

    必须在 load_legacy() 之后调用：旧模块的 basicConfig 只在根 logger
    尚无 handler 时才生效，提前挂 handler 会让它失效。"""
    if _splash_proc is None:
        return
    handler = _SplashLogHandler()
    handler.setLevel(logging.INFO)
    logging.getLogger().addHandler(handler)


def _close_splash():
    global _splash_proc
    if _splash_proc is None:
        return
    status_file = _splash_proc["status_file"]
    try:
        # 先写关闭标记让开屏子进程自行退出（打包后的子进程可正常清理临时目录）
        with open(status_file, "a", encoding="utf-8") as fh:
            fh.write("\n__CLOSE__\n")
    except Exception:
        pass
    try:
        _splash_proc["proc"].wait(timeout=2)
    except Exception:
        try:
            _splash_proc["proc"].terminate()
        except Exception:
            pass
    try:
        if os.path.exists(status_file):
            os.remove(status_file)
    except Exception:
        pass
    _splash_proc = None


# ------------------------------------------------------------------
# Windows 集成：开机自启动 / 控制台显示 / 关闭确认
# ------------------------------------------------------------------
STARTUP_SHORTCUT_NAME = "RoleManager.lnk"


def _startup_shortcut_path():
    """开机启动文件夹里的快捷方式路径（与旧版同名，便于互相识别）。"""
    appdata = os.environ.get("APPDATA")
    if not appdata:
        return None
    return os.path.join(
        appdata, "Microsoft", "Windows", "Start Menu", "Programs", "Startup",
        STARTUP_SHORTCUT_NAME,
    )


def _is_autostart_enabled():
    path = _startup_shortcut_path()
    return bool(path and os.path.exists(path))


def _set_autostart(enable):
    """创建或删除开机启动快捷方式；返回 (是否成功, 错误信息)。"""
    path = _startup_shortcut_path()
    if not path:
        return False, "无法定位开机启动目录"
    if not enable:
        try:
            if os.path.exists(path):
                os.remove(path)
            return True, ""
        except Exception as exc:
            logger.exception("删除开机自启动快捷方式失败")
            return False, str(exc)

    if getattr(sys, "frozen", False):
        target = sys.executable
        arguments = ""
        work_dir = os.path.dirname(target)
        icon = target
    else:
        script = os.path.abspath(sys.argv[0])
        if not script.lower().endswith(".py"):
            return False, "当前启动方式不支持开机自启动"
        # 脚本模式用 pythonw 启动，避免每次开机闪出命令行窗口
        pythonw = os.path.join(os.path.dirname(sys.executable), "pythonw.exe")
        target = pythonw if os.path.exists(pythonw) else sys.executable
        arguments = '"%s"' % script
        work_dir = BASE_DIR
        icon = os.path.join(BASE_DIR, "app_icon.ico")
        if not os.path.exists(icon):
            icon = target
    try:
        import pythoncom
        from win32com.client import Dispatch

        # pywebview 的 JS API 线程没有初始化 COM，这里显式初始化后再创建快捷方式
        pythoncom.CoInitialize()
        try:
            shell = Dispatch("WScript.Shell")
            shortcut = shell.CreateShortCut(path)
            shortcut.Targetpath = target
            shortcut.Arguments = arguments
            shortcut.WorkingDirectory = work_dir
            shortcut.IconLocation = icon
            shortcut.save()
            del shortcut, shell
        finally:
            pythoncom.CoUninitialize()
        if not os.path.exists(path):
            return False, "快捷方式创建失败"
        logger.info("已设置开机自启动: %s", path)
        return True, ""
    except Exception as exc:
        logger.exception("设置开机自启动失败")
        return False, str(exc)


def _sync_autostart_from_config():
    """启动时按配置同步快捷方式，顺带修正程序移动后失效的旧快捷方式。"""
    try:
        cfg_path = os.path.join(legacy.APP_DATA_DIR, "config.json")
        want = False
        if os.path.exists(cfg_path):
            with open(cfg_path, "r", encoding="utf-8") as fh:
                want = bool((json.load(fh).get("settings") or {}).get("autostart"))
        if want:
            _set_autostart(True)
        elif _is_autostart_enabled():
            _set_autostart(False)
    except Exception:
        logger.exception("同步开机自启动设置失败")


def _set_console_visible(visible):
    """显示/隐藏当前进程的控制台窗口（没有控制台时直接返回 False）。"""
    if not sys.platform.startswith("win"):
        return False
    try:
        import ctypes

        hwnd = ctypes.windll.kernel32.GetConsoleWindow()
        if not hwnd:
            return False
        ctypes.windll.user32.ShowWindow(hwnd, 5 if visible else 0)
        return True
    except Exception:
        logger.exception("设置控制台显示状态失败")
        return False


def _apply_hide_console_setting():
    """启动早期按配置隐藏控制台，不再依赖旧版 Tk 宿主。"""
    try:
        cfg_path = os.path.join(legacy.APP_DATA_DIR, "config.json")
        if not os.path.exists(cfg_path):
            return
        with open(cfg_path, "r", encoding="utf-8") as fh:
            settings = json.load(fh).get("settings") or {}
        if settings.get("hide_console"):
            _set_console_visible(False)
    except Exception:
        logger.exception("启动时隐藏控制台失败")


def _ask_close_action():
    """关闭确认弹窗：返回 minimize / exit / None（不做任何操作）。"""
    try:
        import ctypes

        mb_yesnocancel = 0x00000003
        mb_iconquestion = 0x00000020
        mb_topmost = 0x00040000
        mb_setforeground = 0x00010000
        text = (
            "请选择关闭方式：\n\n"
            "「是」  → 直接退出程序\n"
            "「否」  → 最小化到系统托盘\n"
            "「取消」→ 不做任何操作"
        )
        result = ctypes.windll.user32.MessageBoxW(
            None, text, "角色状态管理器",
            mb_yesnocancel | mb_iconquestion | mb_topmost | mb_setforeground,
        )
        if result == 6:      # IDYES
            return "exit"
        if result == 7:      # IDNO
            return "minimize"
        return None
    except Exception:
        logger.exception("关闭确认弹窗失败")
        return "exit"


def _maybe_elevate():
    """按需以管理员权限重启。

    默认启动不再自动提权：开机自启动时弹 UAC 会被用户取消或被安全软件拦截，
    导致程序看起来「没有自启动」。只有显式传入 --elevate 时才提权；
    界面里仍保留「以管理员身份重启」入口。
    """
    if _is_admin() or "--elevated" in sys.argv or "--no-elevate" in sys.argv:
        return
    # 仅处理常规启动（脚本或打包后的 exe），避免 python -c 等场景被误重启
    if not getattr(sys, "frozen", False) and not str(sys.argv[0]).lower().endswith(".py"):
        return
    try:
        import ctypes

        extra = [a for a in sys.argv[1:] if a not in ("--no-elevate", "--elevated", "--elevate")]
        if getattr(sys, "frozen", False):
            exe = sys.executable
            args = " ".join(['"%s"' % a if " " in a else a for a in extra] + ["--elevated"])
        else:
            exe = sys.executable
            parts = ['"%s"' % sys.argv[0]] + [
                '"%s"' % a if " " in a else a for a in extra
            ]
            args = " ".join(parts + ["--elevated"])
        rc = ctypes.windll.shell32.ShellExecuteW(None, "runas", exe, args, BASE_DIR, 1)
        if rc > 32:
            # 已拉起提权实例，当前进程立即退出，避免双开
            os._exit(0)
        # rc <= 32：用户取消了 UAC，继续以普通权限运行
    except Exception:
        pass


if __name__ == "__main__":
    if "--elevate" in sys.argv:
        _maybe_elevate()
    # 先立刻弹出开屏子进程，再加载耗时的旧模块，避免用户盯着空白等待。
    _splash_proc = _launch_splash()

# 动态模块类型交给类型检查器按 Any 处理，避免其分析动态基类时崩溃。
legacy: Any = load_legacy()
# 旧模块 basicConfig 已配置根 logger，此刻再挂自定义 handler 才不会覆盖它。
_install_splash_log_handler()

Status = legacy.Status
Mode = legacy.Mode
VIP_SERVER_NAME = legacy.VIP_SERVER_NAME

logger = logging.getLogger("html_ui")

# 快捷键动作（与旧版设置面板保持一致）
HOTKEY_LABELS = [
    ["gold", "获取金条数据"],
    ["weekly", "获取周积分数据"],
    ["import", "导入角色"],
    ["layout", "打开窗口排布"],
    ["show_window", "唤出主窗口"],
]


def _fuzzy_text_match(text, keyword):
    """模糊匹配：忽略大小写与空格，关键字按字符顺序出现即可命中。"""
    text = str(text or "").lower()
    keyword = "".join(str(keyword or "").lower().split())
    if not keyword:
        return True
    if keyword in text:
        return True
    pos = 0
    for ch in text:
        if ch == keyword[pos]:
            pos += 1
            if pos == len(keyword):
                return True
    return False


# ------------------------------------------------------------------
# 懒加载的 OCR 采集器：只有点击“获取金条/周积分数据”时才初始化
# ------------------------------------------------------------------
class LazyCollector:
    def __init__(self, module, db):
        self._module = module
        self._db = db
        self._obj = None
        self._lock = threading.Lock()

    def _get(self):
        with self._lock:
            if self._obj is None:
                self._obj = self._module.DataCollector(self._db, debug_save=True)
        return self._obj

    def __getattr__(self, name):
        return getattr(self._get(), name)


# ------------------------------------------------------------------
# 隐藏的 Tk 宿主：复用旧版 MainInterface 的全部业务方法
# ------------------------------------------------------------------
class LegacyHost(legacy.MainInterface):
    def _show_version30_notice(self):
        pass

    def check_for_updates(self):
        pass

    def create_tray_icon(self):
        pass

    def _auto_cleanup_invalid_servers(self):
        try:
            self.db.cleanup_invalid_server("明日之后的服务器")
        except Exception:
            pass

    def _lift_dialogs(self):
        """把旧版刚创建的弹窗置顶，否则可能被 pywebview 窗口挡住。"""
        import tkinter as tk
        for child in self.winfo_children():
            if isinstance(child, tk.Toplevel):
                try:
                    child.deiconify()
                    child.lift()
                    child.focus_force()
                except Exception:
                    pass

    def _open_frame_window(self, frame_cls, title, size="1200x800", args=None):
        """把旧版内嵌面板放进独立的 Tk 窗口，保留其完整功能。"""
        import tkinter as tk
        window = tk.Toplevel(self)
        window.title(title)
        window.geometry(size)
        frame = frame_cls(window, *(args if args is not None else [self]))
        frame.pack(fill=tk.BOTH, expand=True)
        return window

    def open_trade_window(self):
        return self._open_frame_window(legacy.TradeCityPanel, "交易之城", "1240x820")

    def open_vip_window(self):
        return self._open_frame_window(legacy.VipManagerFrame, "会员甄选服", "1240x820")

    def open_sprout_window(self):
        return self._open_frame_window(legacy.SproutPlanFrame, "萌芽计划", "1200x800")

    def open_technology_window(self):
        return legacy.TechnologyWindow(self)

    def open_new_calendar(self):
        """副本日历已迁移到 HTML 主界面，不再创建 Tk 窗口。"""
        return None

    def _select_region_profile(self, region_field):
        """识别前按区域类型校正当前方案，避免金条与周积分区域混用。

        每个分辨率独立处理：当前方案已配置所需区域则保持不变；否则切换到
        同一分辨率下第一个配置了该区域的方案，并立即写回 config.json。
        """
        collector = self.data_collector
        config = collector.load_config()
        # 已经改用全局归一化区域时，不能再按“方案”切换：这条路径会写回
        # config.json，而 LazyCollector 代理上的 config 赋值不会同步到内部
        # 采集器，导致用旧配置覆盖用户刚保存的方案/比例。
        region_key = "gold" if region_field.startswith("gold") else "score"
        if (config.get("relative_regions") or {}).get(region_key):
            return
        current_profiles = config.setdefault("current_profiles", {})
        changed = False
        for res_key, res_data in (config.get("resolutions") or {}).items():
            profiles = res_data.get("scan_profiles") or []
            if not profiles:
                continue
            current_name = current_profiles.get(res_key)
            current = next((p for p in profiles if p.get("name") == current_name), None)
            if current and current.get(region_field):
                continue
            matched = next((p for p in profiles if p.get(region_field)), None)
            if matched:
                current_profiles[res_key] = matched.get("name")
                changed = True
                logger.info(
                    "分辨率 %s 为 %s 自动选择识别方案: %s",
                    res_key, region_field, matched.get("name"),
                )
        # 同步内存配置：LazyCollector 上的属性赋值不会传到内部采集器，
        # 必须写到真正的 DataCollector 实例，否则会用它启动时的旧配置覆盖磁盘。
        target = collector
        get_inner = getattr(collector, "_get", None)
        if callable(get_inner):
            try:
                target = get_inner()
            except Exception:
                target = collector
        target.config = config
        if changed:
            target._save_config_immediately()

    def fetch_gold_data(self):
        self._select_region_profile("gold_region")
        # 基类由动态模块提供，这里显式调用以避免类型检查器解析动态 super() 时崩溃。
        return legacy.MainInterface.fetch_gold_data(self)

    def fetch_weekly_score_data(self):
        self._select_region_profile("score_region")
        return legacy.MainInterface.fetch_weekly_score_data(self)


class TkRuntime:
    """在后台线程中运行隐藏的 Tk 主循环，供旧版弹窗使用。"""

    def __init__(self, db, collector):
        self._db = db
        self.collector = collector
        self.host = None
        self.ready = threading.Event()
        self.tasks = queue.Queue()

    def start(self):
        threading.Thread(target=self._run, daemon=True).start()
        self.ready.wait(60)

    def _run(self):
        host = None
        try:
            legacy.KEYBOARD_AVAILABLE = False
            legacy.TRAY_AVAILABLE = False
            # 日程配置由后台线程加载并在回调里调用 Tk，主循环启动前会失败，
            # 因此先禁用自动加载，等 mainloop 跑起来后再手动加载一次。
            original_load = legacy.ScheduleConfigManager.load_config
            legacy.ScheduleConfigManager.load_config = lambda self: None
            try:
                host = LegacyHost(self._db, self.collector)
            finally:
                legacy.ScheduleConfigManager.load_config = original_load
            host.withdraw()
            # 禁止任何旧版逻辑把 tkinter 窗口重新显示出来
            host.deiconify = lambda *a, **k: None
            # 旧版弹窗会 transient(隐藏主窗)，Windows 下会被一起隐藏，这里跳过该调用
            import tkinter as tk
            original_transient = tk.Wm.transient

            def _safe_transient(self, master=None):
                if master is host:
                    return None
                return original_transient(self, master)

            tk.Wm.transient = _safe_transient
            self.host = host
            logger.info("旧版 Tk 宿主初始化完成")
        except Exception:
            logger.exception("初始化旧版 Tk 宿主失败")
            try:
                import tkinter as tk
                root = tk.Tk()
                root.withdraw()
                self.host = root
            except Exception:
                logger.exception("创建隐藏 Tk 根窗口失败")
        self.ready.set()
        if self.host is not None:
            try:
                if host is not None:
                    try:
                        self.host.after(1200, self.host.schedule_manager.load_config)
                    except Exception:
                        pass
                self.host.after(60, self._pump)
                self.host.mainloop()
            except Exception:
                logger.exception("Tk 主循环异常退出")

    def _pump(self):
        while True:
            try:
                fn, args = self.tasks.get_nowait()
            except queue.Empty:
                break
            try:
                fn(*args)
            except Exception:
                logger.exception("Tk 线程任务执行失败")
        try:
            self.host.after(60, self._pump)
        except Exception:
            pass

    def post(self, fn, *args):
        self.tasks.put((fn, args))

    def call(self, fn, *args):
        """投递到 Tk 线程执行（不等待结果）。"""
        if self.host is None:
            return False
        self.post(fn, *args)
        return True


# ------------------------------------------------------------------
# 暴露给前端的 API
def _ensure_server_catalog_schema(db):
    """查区数据导入使用的服务器档案表（长期保留，支持重复导入覆盖）。"""
    try:
        db.execute(
            """
            CREATE TABLE IF NOT EXISTS server_catalog (
                name TEXT PRIMARY KEY,
                server_type TEXT NOT NULL DEFAULT '',
                open_date TEXT DEFAULT '',
                merge_date TEXT DEFAULT '',
                raw_type TEXT DEFAULT '',
                imported_at TEXT DEFAULT ''
            )
            """
        )
        db.execute(
            """
            CREATE TABLE IF NOT EXISTS server_merge_batch (
                batch_id TEXT PRIMARY KEY,
                merge_date TEXT DEFAULT '',
                sort_index INTEGER DEFAULT 0,
                imported_at TEXT DEFAULT ''
            )
            """
        )
        db.execute(
            """
            CREATE TABLE IF NOT EXISTS server_merge_member (
                batch_id TEXT NOT NULL,
                server_name TEXT NOT NULL,
                PRIMARY KEY (batch_id, server_name)
            )
            """
        )
    except Exception:
        logger.exception("初始化查区服务器档案表失败")


# ------------------------------------------------------------------
class Api:
    def __init__(self, db, runtime):
        self._db = db
        self._runtime = runtime
        self._window = None
        self._tray = None
        self._quitting = False
        _ensure_account_column(db)
        _ensure_server_catalog_schema(db)
        self._dungeon_config_ready = threading.Event()
        self._dungeon_reloading = False
        self._dungeon_reload_lock = threading.Lock()
        # 最近一次窗口调整是否因权限不足（UIPI）被拒绝
        self._move_denied = False
        manager = getattr(runtime.host, "schedule_manager", None)
        if manager is not None:
            manager.register_callback(self._on_dungeon_config_ready)
            if manager.is_loaded():
                self._dungeon_config_ready.set()
        # HTML 版新增关闭询问，旧配置里的该项来自 Tk 面板，升级时重置为开启一次
        self._migrate_close_prompt()

    # ---------------- 主窗口 / 托盘 / 关闭行为 ----------------
    def _window_setting(self, key, default):
        try:
            return self._read_settings().get(key, default)
        except Exception:
            return default

    def _restore_window(self):
        """从托盘恢复主窗口（供托盘线程调用）。"""
        window = getattr(self, "_window", None)
        if window is None:
            return
        try:
            window.show()
            window.restore()
        except Exception:
            logger.exception("显示主窗口失败")

    def _hide_to_tray(self):
        window = getattr(self, "_window", None)
        if window is None:
            return
        try:
            window.hide()
        except Exception:
            logger.exception("隐藏主窗口失败")

    def _minimize_window(self):
        window = getattr(self, "_window", None)
        if window is None:
            return
        try:
            window.minimize()
        except Exception:
            logger.exception("最小化主窗口失败")

    def quit_from_tray(self):
        """托盘菜单「退出」：按设置询问后再决定是否退出。"""
        if self._window_setting("confirm_on_close", True):
            action = _ask_close_action()
            if action is None:
                return
            if action == "minimize":
                self._hide_to_tray()
                return
        self._quitting = True
        window = getattr(self, "_window", None)
        try:
            if window is not None:
                window.destroy()
        except Exception:
            logger.exception("退出程序失败")

    def _on_window_closing(self):
        """窗口关闭事件（运行在 UI 线程）：返回 False 取消关闭。"""
        if self._quitting:
            return True
        action = self._window_setting("default_close_action", "minimize")
        if self._window_setting("confirm_on_close", True):
            action = _ask_close_action()
            if action is None:
                return False
        if action == "minimize":
            tray_ok = bool(self._tray is not None and getattr(self._tray, "available", False))
            threading.Timer(0.15, self._hide_to_tray if tray_ok else self._minimize_window).start()
            return False
        self._quitting = True
        return True

    # ---------------- 基础工具 ----------------
    @staticmethod
    def _now_str():
        return datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    @staticmethod
    def _display_name(name, original):
        if original:
            return original
        if name and "(" in name and ")" in name:
            return name.split("(")[0]
        return name or ""

    def _remaining(self, role_id, status):
        try:
            state = legacy.create_state(role_id, status, self._db)
            return state.get_remaining_time()[0]
        except Exception:
            return "-"

    def _remaining_value(self, role_id, status):
        """回归剩余时间的数值（秒），用于按时间升/降序排序；无意义时返回有限大数哨兵。"""
        try:
            state = legacy.create_state(role_id, status, self._db)
            return _finite_seconds(state.get_remaining_time()[1])
        except Exception:
            return _REMAINING_INF

    def _group_total_gold(self, group_id):
        row = self._db.fetch_one(
            "SELECT COALESCE(SUM(gold), 0) FROM roles WHERE parent_group_id=? AND is_group=0",
            (group_id,),
        )
        return int(row[0]) if row and row[0] is not None else 0

    def _group_avg_score(self, group_id):
        row = self._db.fetch_one(
            "SELECT AVG(weekly_score) FROM roles WHERE parent_group_id=? AND is_group=0",
            (group_id,),
        )
        if row and row[0] is not None:
            return int(round(row[0]))
        return 0

    def _is_coop(self, server):
        if not server:
            return False
        try:
            return bool(self._db.is_server_coop(server))
        except Exception:
            return False

    @staticmethod
    def _classify_server_type(raw_type):
        """查区服类型归一化：硬核 / 会员 / 共创 / 经典。"""
        text = str(raw_type or "")
        if "硬核" in text:
            return "硬核"
        if "会员" in text:
            return "会员"
        # 含「简单生存」或「共创」的服务器都归为共创服
        if "简单生存" in text or "共创" in text:
            return "共创"
        # 渠道服、直升服、经典各类型及官方互通等默认归为经典服
        return "经典"

    @staticmethod
    def _server_type_label(category):
        return {
            "共创": "共创服",
            "会员": "会员服",
            "硬核": "硬核服",
            "经典": "经典服",
        }.get(category or "", "经典服")

    def _catalog_exists(self):
        try:
            row = self._db.fetch_one("SELECT COUNT(*) FROM server_catalog")
            return bool(row and int(row[0]) > 0)
        except Exception:
            return False

    def _catalog_servers(self):
        """导入后的服务器清单；未导入时回退到角色中已有的服务器。"""
        try:
            rows = self._db.fetch_all("SELECT name FROM server_catalog ORDER BY name")
        except Exception:
            rows = []
        if rows:
            return [r[0] for r in rows if r[0] and r[0] != VIP_SERVER_NAME]
        try:
            return [s for s in self._db.get_all_servers() if s != VIP_SERVER_NAME]
        except Exception:
            return []

    def _catalog_server_type(self, server):
        if not server:
            return ""
        try:
            row = self._db.fetch_one(
                "SELECT server_type FROM server_catalog WHERE name=?", (server,)
            )
        except Exception:
            row = None
        if row and row[0]:
            return row[0]
        return "共创" if self._is_coop(server) else "经典"

    def _catalog_coop_servers(self):
        """共创服标记列表：导入后以档案为准，未导入时沿用原逻辑。"""
        if not self._catalog_exists():
            try:
                return [
                    {"name": srv, "coop": bool(coop)}
                    for srv, coop in self._db.get_all_servers_with_coop_flag()
                ]
            except Exception:
                return []
        try:
            rows = self._db.fetch_all(
                "SELECT name, server_type FROM server_catalog ORDER BY name"
            )
        except Exception:
            rows = []
        return [
            {"name": name, "coop": stype == "共创"}
            for name, stype in rows
            if name and name != VIP_SERVER_NAME
        ]

    def _role_servers(self):
        """角色数据库中实际存在的服务器（排除会员服）。"""
        try:
            return {
                s for s in self._db.get_all_servers()
                if s and s != VIP_SERVER_NAME
            }
        except Exception:
            return set()

    def _display_servers(self):
        """服务器管理与各页服务器筛选：角色库中实际存在的服务器（排除会员服）。

        导入档案仅用于提供排序参考，不再用交集裁剪角色服——避免角色库中存在、
        但查区档案未收录的服务器从筛选器与服务器管理中消失。全部档案服务器
        统一在「合区批次」新页展示。
        """
        role_servers = self._role_servers()
        if not self._catalog_exists():
            return sorted(role_servers)
        ordered = [s for s in self._catalog_servers() if s in role_servers]
        seen = set(ordered)
        extras = sorted(s for s in role_servers if s not in seen)
        return ordered + extras

    def _display_coop_servers(self):
        servers = self._catalog_coop_servers()
        if not self._catalog_exists():
            return servers
        role_servers = self._role_servers()
        result = [s for s in servers if s["name"] in role_servers]
        seen = {s["name"] for s in result}
        # 角色库中存在但查区档案未收录的服务器，补回共创标记列表，类型回退到旧标记
        for srv in sorted(s for s in role_servers if s not in seen):
            result.append({"name": srv, "coop": self._is_coop(srv)})
        return result

    def _catalog_merge_batches(self, include_history=False):
        """按导入的合区批次返回服务器分组（按日期倒序），并附带批次服类型。

        默认只返回"最新且无重复"的合区；完整历史用 include_history=True 获取。
        化简在读取时计算，导入仍是全量覆盖，因此每次重新导入都会自动按新数据化简。
        """
        try:
            batches = self._db.fetch_all(
                "SELECT batch_id, merge_date FROM server_merge_batch "
                "ORDER BY merge_date DESC, sort_index DESC"
            )
            members = self._db.fetch_all(
                "SELECT batch_id, server_name FROM server_merge_member "
                "ORDER BY server_name"
            )
            type_rows = self._db.fetch_all(
                "SELECT name, server_type FROM server_catalog"
            )
        except Exception:
            return []
        type_map = {name: (stype or "经典") for name, stype in type_rows}
        by_batch = {}
        for batch_id, server_name in members:
            by_batch.setdefault(batch_id, []).append(server_name)
        result = []
        for batch_id, merge_date in batches:
            names = by_batch.get(batch_id, [])
            if not names:
                continue
            types = []
            for name in names:
                stype = type_map.get(name, "经典")
                if stype not in types:
                    types.append(stype)
            # 主类型与应用规则一致：全部为共创服时归为共创，否则经典
            batch_type = "共创" if types and all(t == "共创" for t in types) else "经典"
            result.append({
                "batch_id": batch_id,
                "date": merge_date,
                "servers": names,
                "types": sorted(types),
                "type": batch_type,
            })
        if include_history:
            return result
        return self._simplify_merge_batches(result)

    @staticmethod
    def _simplify_merge_batches(batches):
        """把批次列表化简为"最新且无重复"的合区组合。

        规则：每个服务器只归属它最近一次合区所在的批次（同日期取成员更多的批次），
        没有服务器的批次自动隐藏。这样既不会让同一服务器挂在多个组合里，也不会把
        两条不同的合区链错误地并成一条（旧数据里出现过改名导致的串链）。

        返回顺序保持传入顺序（日期倒序），只折叠展示，不落库、不删除数据。
        """
        best = {}
        for i, batch in enumerate(batches):
            key = (batch.get("date") or "", len(batch.get("servers") or []))
            for name in batch.get("servers") or []:
                cur = best.get(name)
                if cur is None or key > cur[0]:
                    best[name] = (key, i)

        keep = {}
        for name, (_, i) in best.items():
            keep.setdefault(i, []).append(name)

        result = []
        for i, batch in enumerate(batches):
            names = keep.get(i)
            if not names:
                continue
            item = dict(batch)
            item["servers"] = sorted(names)
            result.append(item)
        return result

    def _page_merge_batch(self, params):
        """合区批次页：默认展示化简后的最新合区，可切换查看完整历史。"""
        params = params or {}
        include_history = bool(params.get("include_history"))
        all_batches = self._catalog_merge_batches(include_history=True)
        batches = (
            all_batches if include_history else self._simplify_merge_batches(all_batches)
        )
        history_count = len(all_batches) - len(batches)
        # 已存在的组合（按服务器集合精确匹配）
        existing = {}
        try:
            for gname in self._db.get_all_group_names():
                key = tuple(sorted(self._db.get_servers_in_group(gname)))
                existing.setdefault(key, gname)
        except Exception:
            existing = {}
        for batch in batches:
            key = tuple(sorted(batch["servers"]))
            batch["group"] = existing.get(key, "")

        try:
            meta = self._db.fetch_one(
                "SELECT COUNT(*), MAX(imported_at) FROM server_catalog"
            )
        except Exception:
            meta = None
        server_count = int(meta[0] or 0) if meta else 0
        imported_at = (meta[1] or "") if meta else ""
        type_counts = {}
        try:
            for stype, count in self._db.fetch_all(
                "SELECT server_type, COUNT(*) FROM server_catalog GROUP BY server_type"
            ):
                type_counts[stype or "经典"] = int(count or 0)
        except Exception:
            type_counts = {}
        try:
            unmerged = [
                {"name": row[0], "type": row[1] or "经典"}
                for row in self._db.fetch_all(
                    "SELECT name, server_type FROM server_catalog "
                    "WHERE COALESCE(merge_date, '') = '' ORDER BY name"
                )
            ]
        except Exception:
            unmerged = []
        return {
            "imported": self._catalog_exists(),
            "importedAt": imported_at,
            "serverCount": server_count,
            "typeCounts": type_counts,
            "batches": batches,
            "unmerged": unmerged,
            "historyCount": history_count,
            "includeHistory": include_history,
        }

    def apply_merge_batch(self, batch_id):
        """把某个查区合区批次应用为服务器组合；已存在则直接返回。"""
        try:
            batch_id = str(batch_id or "")
            row = self._db.fetch_one(
                "SELECT merge_date FROM server_merge_batch WHERE batch_id=?",
                (batch_id,),
            )
            if row is None:
                return {"ok": False, "error": "合区批次不存在"}
            merge_date = row[0] or ""
            # 与列表页保持一致：只取该批次里"仍归属它"的服务器，
            # 避免把已被后续合区接管的旧服务器再塞进新组合。
            members = []
            for batch in self._simplify_merge_batches(
                self._catalog_merge_batches(include_history=True)
            ):
                if batch.get("batch_id") == batch_id:
                    members = list(batch.get("servers") or [])
                    break
            if not members:
                return {"ok": False, "error": "该批次没有服务器"}
            # 已经存在完全相同的组合时直接返回
            for gname in self._db.get_all_group_names():
                if set(self._db.get_servers_in_group(gname)) == set(members):
                    return {"ok": True, "group": gname, "existed": True,
                            "count": len(members)}
            # 组合类型：全部为共创服时归为共创，否则经典
            categories = [self._catalog_server_type(s) for s in members]
            group_type = "coop" if categories and all(c == "共创" for c in categories) else "classic"
            base_name = "合区%s" % (merge_date or "未合区")
            group_name = base_name
            index = 2
            existing_names = set(self._db.get_all_group_names())
            while group_name in existing_names:
                group_name = "%s-%d" % (base_name, index)
                index += 1
            for server in members:
                self._db.add_server_to_group(group_name, server)
            self._db.set_group_type(group_name, group_type)
            return {"ok": True, "group": group_name, "existed": False,
                    "count": len(members)}
        except Exception as exc:
            logger.exception("应用合区批次失败")
            return {"ok": False, "error": str(exc)}

    def import_server_catalog(self, payload):
        """导入查区 JSON（长期支持同类文件），完全覆盖服务器档案。"""
        try:
            data = json.loads(payload) if isinstance(payload, str) else payload
            if not isinstance(data, dict) or not isinstance(data.get("数据"), list):
                return {"ok": False, "error": "JSON 结构不正确：缺少「数据」数组"}
            records = data.get("数据") or []
            now_str = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            catalog = {}
            batch_rows = []
            batch_members = {}
            skipped_hardcore = 0

            for index, batch in enumerate(records):
                if not isinstance(batch, dict):
                    continue
                merge_date = str(batch.get("合区日期") or "").strip()
                batch_id = "%s#%d" % (merge_date or "none", index)
                member_names = []
                for item in batch.get("区服列表") or []:
                    if not isinstance(item, dict):
                        continue
                    name = str(item.get("区服名称") or "").strip()
                    if not name or name == VIP_SERVER_NAME:
                        continue
                    raw_type = str(item.get("服类型") or "").strip()
                    category = self._classify_server_type(raw_type)
                    if category == "硬核":
                        skipped_hardcore += 1
                        continue
                    open_date = str(item.get("开服日期") or "").strip()
                    info = catalog.get(name)
                    if info is None:
                        catalog[name] = {
                            "type": category,
                            "open_date": open_date,
                            "raw_type": raw_type,
                            "merge_date": merge_date,
                        }
                    else:
                        if open_date and not info["open_date"]:
                            info["open_date"] = open_date
                        priority = {"经典": 0, "共创": 1, "会员": 2}
                        if priority.get(category, 0) > priority.get(info["type"], 0):
                            # 同一服务器出现多次时，会员/共创优先于经典
                            info["type"] = category
                            info["raw_type"] = raw_type or info["raw_type"]
                        elif not info["raw_type"]:
                            info["raw_type"] = raw_type
                        if merge_date and merge_date > (info["merge_date"] or ""):
                            info["merge_date"] = merge_date
                    member_names.append(name)
                if merge_date and member_names:
                    batch_rows.append((batch_id, merge_date, index))
                    batch_members[batch_id] = member_names

            # 完全覆盖旧档案
            self._db.execute("DELETE FROM server_merge_member")
            self._db.execute("DELETE FROM server_merge_batch")
            self._db.execute("DELETE FROM server_catalog")

            type_counts = {}
            for name, info in catalog.items():
                self._db.execute(
                    "INSERT INTO server_catalog "
                    "(name, server_type, open_date, merge_date, raw_type, imported_at) "
                    "VALUES (?,?,?,?,?,?)",
                    (
                        name,
                        info["type"],
                        info["open_date"],
                        info["merge_date"],
                        info["raw_type"],
                        now_str,
                    ),
                )
                type_counts[info["type"]] = type_counts.get(info["type"], 0) + 1
                try:
                    # 共创服自动标记，其余类型取消自动标记
                    self._db.mark_server_coop(name, info["type"] == "共创")
                except Exception:
                    pass

            for batch_id, merge_date, sort_index in batch_rows:
                self._db.execute(
                    "INSERT INTO server_merge_batch "
                    "(batch_id, merge_date, sort_index, imported_at) VALUES (?,?,?,?)",
                    (batch_id, merge_date, sort_index, now_str),
                )
                for name in batch_members.get(batch_id, []):
                    self._db.execute(
                        "INSERT OR IGNORE INTO server_merge_member "
                        "(batch_id, server_name) VALUES (?,?)",
                        (batch_id, name),
                    )

            return {
                "ok": True,
                "servers": len(catalog),
                "batches": len(batch_rows),
                "skipped_hardcore": skipped_hardcore,
                "types": type_counts,
            }
        except Exception as exc:
            logger.exception("导入查区数据失败")
            return {"ok": False, "error": str(exc)}

    @staticmethod
    def _allowed_statuses_for_mode(mode):
        """每种模式下允许选择的状态（与前端保持一致）。"""
        mapping = {
            Mode.NORMAL: [Status.NONE],
            Mode.REGRESSION: [Status.LOGIN, Status.OFFLINE],
            Mode.REGRESSION_6: [Status.LOGIN, Status.OFFLINE],
            Mode.PATTERN: [Status.LOGIN, Status.OFFLINE],
            Mode.BANNED: [Status.BANNED, Status.BAN_COUNTDOWN],
            Mode.SPROUT: [Status.SPROUT],
            Mode.PURCHASED: [Status.NONE],
        }
        return mapping.get(mode, list(Status.ALL))

    # ---------------- 启动数据 ----------------
    def get_bootstrap(self):
        try:
            today = datetime.date.today().isoformat()
            login_cnt = self._db.fetch_one(
                "SELECT COUNT(*) FROM roles WHERE status = ? AND is_group=0",
                (Status.LOGIN,),
            )[0]

            cutoff = datetime.datetime.now() - datetime.timedelta(days=15)
            sprout_cnt = 0
            for (start_str,) in self._db.fetch_all(
                "SELECT start_time FROM roles WHERE status=? AND is_group=0 AND start_time IS NOT NULL",
                (Status.SPROUT,),
            ):
                try:
                    if datetime.datetime.strptime(start_str, "%Y-%m-%d %H:%M:%S") < cutoff:
                        sprout_cnt += 1
                except Exception:
                    pass

            today_rows = self._db.fetch_all(
                "SELECT name, server, last_login_time FROM today_login WHERE login_date=? ORDER BY last_login_time DESC",
                (today,),
            )

            total = self._db.fetch_one("SELECT COUNT(*) FROM roles WHERE is_group=0")[0]
            coop = self._db.fetch_one(
                "SELECT COUNT(*) FROM roles WHERE is_group=0 AND server IN (SELECT server FROM server_meta WHERE is_coop=1)"
            )[0]
            vip = self._db.fetch_one(
                "SELECT COUNT(*) FROM roles WHERE is_group=0 AND server=?", (VIP_SERVER_NAME,)
            )[0]

            try:
                startup_page = (self._read_settings().get("startup_page") or "").strip()
            except Exception:
                startup_page = ""

            return {
                "ok": True,
                "title": "角色状态管理器",
                "version": "1.0.0.10.11",
                "startup_page": startup_page,
                "counts": {
                    "total": total,
                    "classic": max(0, total - coop - vip),
                    "coop": coop,
                    "vip": vip,
                },
                "status": {
                    "login": login_cnt,
                    "sprout": sprout_cnt,
                    "today": [
                        {"name": n, "server": s, "time": t} for n, s, t in today_rows
                    ],
                },
            }
        except Exception as exc:
            logger.exception("get_bootstrap 失败")
            return {"ok": False, "error": str(exc)}

    # ---------------- 页面分发 ----------------
    def get_page(self, page, params=None):
        params = params or {}
        try:
            handler = getattr(self, "_page_" + str(page), None)
            if handler is None:
                return {"ok": False, "error": "未知页面: %s" % page}
            data = handler(params)
            data["ok"] = True
            return data
        except Exception as exc:
            logger.exception("加载页面 %s 失败", page)
            return {"ok": False, "error": str(exc)}

    # ---------------- 回归布局 ----------------
    def _normal_columns(self, params):
        rows = self._db.fetch_all(
            """
            SELECT id, name, mode, status, start_time, is_group, trade_banned,
                   weekly_raid_completed, alliance_completed, iron_hand_completed,
                   remark, weekly_limit, manor_level, server, original_name,
                   weekly_score, gold, parent_group_id, account, channel
            FROM roles
            WHERE is_group = 0 AND COALESCE(server, '') != ?
            ORDER BY name
            """,
            (VIP_SERVER_NAME,),
        )

        # 分组统一控制模式/状态：分组成员按所属分组的状态参与统计与展示，
        # 避免成员自身状态未同步时在「回归时间」中丢失。
        group_info = {}
        try:
            for gid, gmode, gstatus, gstart in self._db.fetch_all(
                "SELECT id, mode, status, start_time FROM roles WHERE is_group=1"
            ):
                group_info[int(gid)] = (gmode, gstatus, gstart)
        except Exception:
            group_info = {}

        server_filter = params.get("server") or ""
        allowed_servers = None
        if server_filter.startswith("group:"):
            allowed_servers = set(self._db.get_servers_in_group(server_filter[6:]))
        elif server_filter.startswith("server:"):
            allowed_servers = {server_filter[7:]}
        if allowed_servers is not None:
            rows = [row for row in rows if (row[13] or "") in allowed_servers]

        columns = []
        for status in Status.ALL:
            if status == Status.SPROUT:
                continue  # 萌芽计划单独成页
            bg, fg = legacy.STATUS_COLORS.get(status, ("#f5f5f5", "#333333"))
            columns.append(
                {"status": status, "color": bg, "textColor": fg, "items": []}
            )
        column_map = {c["status"]: c for c in columns}

        for (role_id, name, mode, status, start_time, is_group, trade_banned,
             raid, alliance, iron_hand, remark, limit, manor_level, server,
             original_name, weekly_score, gold, parent_group_id,
             account, channel) in rows:
            # 分组成员跟随所属分组的模式与状态（分组统一控制）
            state_role_id = role_id
            if parent_group_id:
                info = group_info.get(int(parent_group_id))
                if info:
                    mode, status, start_time = info
                    state_role_id = int(parent_group_id)
            if status == Status.SPROUT:
                continue

            if is_group:
                gold_val = self._group_total_gold(role_id)
                weekly_val = self._group_avg_score(role_id)
            else:
                gold_val = int(gold or 0)
                weekly_val = int(weekly_score or 0)

            # 与旧版一致：自动处理过期状态
            remaining_val = _REMAINING_INF
            try:
                state = legacy.create_state(state_role_id, status, self._db)
                new_state = state.check_expiry()
                if new_state:
                    state = new_state
                    status = state.display_name
                rem = state.get_remaining_time()
                remaining = rem[0]
                remaining_val = _finite_seconds(rem[1])
            except Exception:
                remaining = self._remaining(state_role_id, status)
                remaining_val = self._remaining_value(state_role_id, status)

            if status not in column_map:
                continue

            coop = (not is_group) and self._is_coop(server)
            weekly_lines = []
            if not is_group:
                weekly_lines.append(
                    {"key": "weekly_raid", "label": "周本", "done": bool(raid)}
                )
                if int(limit or 600) == 600:
                    weekly_lines.append(
                        {"key": "weekly_alliance", "label": "联盟", "done": bool(alliance)}
                    )
                weekly_lines.append(
                    {"key": "weekly_iron", "label": "铁手", "done": bool(iron_hand)}
                )

            column_map[status]["items"].append({
                "id": role_id,
                "name": self._display_name(name, original_name),
                "is_group": bool(is_group),
                "server": server or "",
                "is_coop": coop,
                "mode": mode,
                "status": status,
                "remaining": remaining,
                "remaining_seconds": remaining_val,
                "gold": gold_val,
                "manor": int(manor_level or 0),
                "weekly": weekly_val,
                "weekly_lines": weekly_lines,
                "remark": remark or "",
                "trade_banned": bool(trade_banned),
                "group_id": int(parent_group_id or 0),
                "account": account or "",
                "channel": channel or "",
                "raid": bool(raid),
                "alliance": bool(alliance),
                "iron": bool(iron_hand),
                "weekly_limit": int(limit or 600),
            })

        sort_by = params.get("sort") or "name"
        for col in columns:
            if sort_by == "gold":
                col["items"].sort(key=lambda x: -x["gold"])
            elif sort_by == "time_asc":
                col["items"].sort(key=lambda x: (x.get("remaining_seconds", float("inf")), x.get("name", "")))
            elif sort_by == "time_desc":
                col["items"].sort(key=lambda x: (-x.get("remaining_seconds", float("inf")), x.get("name", "")))
            else:
                col["items"].sort(key=lambda x: x["name"])

        total_available = sum(
            int(row[16] or 0) for row in rows
            if row[3] != Status.BANNED and not row[6]
        )

        return {
            "columns": columns,
            "totalAvailable": int(total_available or 0),
            "statuses": Status.ALL,
        }

    def _page_normal(self, params):
        # 兼容旧入口：返回全部分栏
        return self._normal_columns(params)

    def _page_regression_role(self, params):
        """回归角色页：展示当前处于“登录状态”的分组与角色，分组可折叠展开成员。"""
        try:
            group_rows = self._db.fetch_all(
                """
                SELECT id, name, mode, status, start_time, original_name, remark, account, channel
                FROM roles
                WHERE is_group = 1
                  AND COALESCE(server, '') != ?
                  AND NOT (
                      EXISTS (SELECT 1 FROM roles AS child
                              WHERE child.parent_group_id = roles.id
                                AND child.is_group = 0 AND child.server = ?)
                      AND NOT EXISTS (SELECT 1 FROM roles AS child
                              WHERE child.parent_group_id = roles.id
                                AND child.is_group = 0 AND child.server != ?)
                  )
                ORDER BY name
                """,
                (VIP_SERVER_NAME, VIP_SERVER_NAME, VIP_SERVER_NAME),
            )
            role_rows = self._db.fetch_all(
                """
                SELECT id, name, mode, status, start_time, trade_banned,
                       weekly_raid_completed, alliance_completed, iron_hand_completed,
                       remark, weekly_limit, server, original_name, weekly_score,
                       gold, parent_group_id, account, channel
                FROM roles
                WHERE is_group = 0 AND COALESCE(server, '') != ?
                ORDER BY name
                """,
                (VIP_SERVER_NAME,),
            )
            group_info = {
                int(gid): (gmode, gstatus, gstart)
                for (gid, gname, gmode, gstatus, gstart, gorig, gremark, gaccount, gchannel) in group_rows
            }

            server_filter = params.get("server") or ""
            allowed_servers = None
            if server_filter.startswith("group:"):
                allowed_servers = set(self._db.get_servers_in_group(server_filter[6:]))
            elif server_filter.startswith("server:"):
                allowed_servers = {server_filter[7:]}

            def build_item(row):
                (role_id, name, mode, status, start_time, trade_banned,
                 raid, alliance, iron_hand, remark, limit, server, original_name,
                 weekly_score, gold, parent_group_id, account, channel) = row
                state_role_id = role_id
                if parent_group_id and int(parent_group_id) in group_info:
                    mode, status, start_time = group_info[int(parent_group_id)]
                    state_role_id = int(parent_group_id)
                remaining_val = _REMAINING_INF
                try:
                    state = legacy.create_state(state_role_id, status, self._db)
                    new_state = state.check_expiry()
                    if new_state:
                        state = new_state
                        status = state.display_name
                    rem = state.get_remaining_time()
                    remaining = rem[0]
                    remaining_val = _finite_seconds(rem[1])
                except Exception:
                    remaining = self._remaining(state_role_id, status)
                    remaining_val = self._remaining_value(state_role_id, status)
                return {
                    "id": role_id,
                    "name": self._display_name(name, original_name),
                    "is_group": False,
                    "server": server or "",
                    "mode": mode,
                    "status": status,
                    "remaining": remaining,
                    "remaining_seconds": remaining_val,
                    "gold": int(gold or 0),
                    "weekly": int(weekly_score or 0),
                    "remark": remark or "",
                    "trade_banned": bool(trade_banned),
                    "group_id": int(parent_group_id or 0),
                    "account": account or "",
                    "channel": channel or "",
                    "raid": bool(raid),
                    "alliance": bool(alliance),
                    "iron": bool(iron_hand),
                    "weekly_limit": int(limit or 600),
                }

            all_roles = [build_item(r) for r in role_rows]
            if allowed_servers is not None:
                all_roles = [it for it in all_roles if (it.get("server") or "") in allowed_servers]

            members_by_group = {}
            standalone = []
            for it in all_roles:
                gid = it.get("group_id") or 0
                if gid and gid in group_info:
                    members_by_group.setdefault(gid, []).append(it)
                elif not gid:
                    standalone.append(it)
            standalone = [it for it in standalone if it.get("status") == Status.LOGIN]

            group_items = []
            for (gid, gname, gmode, gstatus, gstart, gorig, gremark, gaccount, gchannel) in group_rows:
                gid = int(gid)
                members = members_by_group.get(gid, [])
                if allowed_servers is not None and not members:
                    continue
                remaining_val = _REMAINING_INF
                try:
                    state = legacy.create_state(gid, gstatus, self._db)
                    new_state = state.check_expiry()
                    if new_state:
                        state = new_state
                        gstatus = state.display_name
                    rem = state.get_remaining_time()
                    remaining = rem[0]
                    remaining_val = _finite_seconds(rem[1])
                except Exception:
                    remaining = self._remaining(gid, gstatus)
                    remaining_val = self._remaining_value(gid, gstatus)
                if gstatus != Status.LOGIN:
                    continue
                member_accounts = [str(m.get("account") or "") for m in members]
                group_account = (
                    member_accounts[0]
                    if member_accounts and len(set(member_accounts)) == 1
                    else ""
                )
                member_channels = [str(m.get("channel") or "") for m in members]
                group_channel = (
                    member_channels[0]
                    if member_channels and len(set(member_channels)) == 1
                    else ""
                )
                group_items.append({
                    "id": gid,
                    "name": self._display_name(gname, gorig),
                    "is_group": True,
                    "server": "",
                    "mode": gmode,
                    "status": gstatus,
                    "remaining": remaining,
                    "remaining_seconds": remaining_val,
                    "gold": self._group_total_gold(gid),
                    "weekly": self._group_avg_score(gid),
                    "remark": gremark or "",
                    "trade_banned": False,
                    "group_id": 0,
                    "account": str(gaccount or "").strip() or group_account,
                    "channel": str(gchannel or "").strip() or group_channel,
                    "raid": False,
                    "alliance": False,
                    "iron": False,
                    "weekly_limit": 600,
                    "members": members,
                })

            sort_by = params.get("sort") or "name"

            # 组与独立角色混合排序：以剩余时间为锚点，不再固定把组置顶
            rows = group_items + standalone
            if sort_by == "time_asc":
                rows.sort(key=lambda x: (x.get("remaining_seconds", _REMAINING_INF), x.get("name", "")))
            elif sort_by == "time_desc":
                rows.sort(key=lambda x: (-x.get("remaining_seconds", _REMAINING_INF), x.get("name", "")))
            else:
                rows.sort(key=lambda x: x.get("name", ""))
            return {
                "rows": rows,
                "items": standalone,
                "total": len(rows),
                "servers": self._display_servers(),
                "serverGroups": self._db.get_all_group_names(),
            }
        except Exception as exc:
            logger.exception("加载回归角色失败")
            return {"ok": False, "error": str(exc)}

    # ---------------- 回归日历 ----------------
    @staticmethod
    def _predict_regression_state(mode, status, start_time_str, target_date):
        """预测角色在 target_date 的状态，返回 (预测状态, 当前状态结束日期)。

        （7天）/（6天）卡回归：离线15天 → 登录7/6天，循环。
        规律回归：离线15天；期末为周四至周六则登录至下周三 00:00，
        否则继续离线并顺延至周四 00:00；登录结束后重新离线15天。
        """
        if mode not in legacy.REGRESSION_MODES or status not in (Status.OFFLINE, Status.LOGIN):
            return status, None
        try:
            start_dt = datetime.datetime.strptime(start_time_str, "%Y-%m-%d %H:%M:%S")
        except Exception:
            return status, None

        if mode == Mode.PATTERN:
            probe = datetime.datetime.combine(target_date, datetime.time(12, 0))
            cur = status
            end = legacy.regression_state_end(mode, status, start_dt)
            while end is not None and end <= probe:
                if cur == Status.OFFLINE:
                    if end.weekday() in (3, 4, 5):  # 周四、周五、周六
                        cur = Status.LOGIN
                        end = legacy.regression_state_end(mode, Status.LOGIN, end)
                    else:
                        # 保持离线，结束时间顺延到下一个周四 00:00。
                        end = legacy.next_weekday_start(end, 3)
                else:
                    cur = Status.OFFLINE
                    end = end + datetime.timedelta(days=15)
            return cur, end.date() if end else None

        anchor = start_dt.date()
        offline_span = datetime.timedelta(days=15)
        login_span = datetime.timedelta(days=6 if mode == Mode.REGRESSION_6 else 7)
        cur = status
        end = anchor + (offline_span if status == Status.OFFLINE else login_span)
        while end <= target_date:
            cur = Status.LOGIN if cur == Status.OFFLINE else Status.OFFLINE
            end += offline_span if cur == Status.OFFLINE else login_span
        return cur, end

    def _page_regression_calendar(self, params):
        """回归日历：按天预测角色状态；右侧分「离线预测」与「登录预测」两块。"""
        today = datetime.date.today()
        try:
            year = int(params.get("year") or today.year)
            month = int(params.get("month") or today.month)
        except Exception:
            year, month = today.year, today.month
        if not (1 <= month <= 12):
            year, month = today.year, today.month

        first = datetime.date(year, month, 1)
        next_month = datetime.date(year + 1 if month == 12 else year, month % 12 + 1, 1)
        last = next_month - datetime.timedelta(days=1)

        selected = (params.get("date") or "").strip()
        try:
            selected_date = (
                datetime.datetime.strptime(selected, "%Y-%m-%d").date()
                if selected else (today if first <= today <= last else first)
            )
        except Exception:
            selected_date = first
        selected = selected_date.isoformat()

        rows = self._db.fetch_all(
            "SELECT id, name, original_name, server, mode, status, start_time, account, "
            "parent_group_id FROM roles WHERE is_group = 0 AND COALESCE(server, '') != ?",
            (VIP_SERVER_NAME,),
        )

        # 分组成员跟随所属分组的模式与状态
        group_info = {}
        try:
            for gid, gmode, gstatus, gstart in self._db.fetch_all(
                "SELECT id, mode, status, start_time FROM roles WHERE is_group=1"
            ):
                group_info[int(gid)] = (gmode, gstatus, gstart)
        except Exception:
            group_info = {}

        results = []
        for (role_id, name, original_name, server, mode, status,
             start_time, account, parent_group_id) in rows:
            if parent_group_id:
                info = group_info.get(int(parent_group_id))
                if info:
                    mode, status, start_time = info
            results.append({
                "id": role_id,
                "name": self._display_name(name, original_name),
                "server": server or "",
                "account": account or "",
                "mode": mode,
                "status": status,
                "start_time": start_time,
            })

        server_filter = params.get("server") or ""
        allowed_servers = None
        if server_filter.startswith("group:"):
            allowed_servers = set(self._db.get_servers_in_group(server_filter[6:]))
        elif server_filter.startswith("server:"):
            allowed_servers = {server_filter[7:]}
        if allowed_servers is not None:
            results = [r for r in results if r["server"] in allowed_servers]

        days = []
        cur = first
        while cur <= last:
            login_cnt = offline_cnt = 0
            for r in results:
                pred, _ = self._predict_regression_state(
                    r["mode"], r["status"], r["start_time"], cur
                )
                if pred == Status.LOGIN:
                    login_cnt += 1
                elif pred == Status.OFFLINE:
                    offline_cnt += 1
            days.append({
                "date": cur.isoformat(),
                "day": cur.day,
                "week": (cur.weekday() + 1) % 7,
                "login_count": login_cnt,
                "offline_count": offline_cnt,
                "is_today": cur == today,
                "is_selected": cur == selected_date,
            })
            cur += datetime.timedelta(days=1)

        login_items, offline_items = [], []
        for r in results:
            pred, end = self._predict_regression_state(
                r["mode"], r["status"], r["start_time"], selected_date
            )
            if pred == Status.LOGIN:
                login_items.append({
                    "name": r["name"], "server": r["server"], "account": r["account"],
                    "until": end.strftime("%Y-%m-%d") if end else "-",
                    "remaining_days": max(0, (end - selected_date).days) if end else None,
                })
            elif pred == Status.OFFLINE:
                offline_items.append({
                    "name": r["name"], "server": r["server"], "account": r["account"],
                    "until": end.strftime("%Y-%m-%d") if end else "-",
                    "remaining_days": max(0, (end - selected_date).days) if end else None,
                })
        login_items.sort(key=lambda x: (x["until"], x["name"]))
        offline_items.sort(key=lambda x: (x["until"], x["name"]))

        return {
            "year": year,
            "month": month,
            "days": days,
            "selected": selected,
            "is_today": selected == today.isoformat(),
            "login_items": login_items,
            "offline_items": offline_items,
            "login_total": len(login_items),
            "offline_total": len(offline_items),
        }

    def _page_banned(self, params):
        """封号角色：存放“封号状态”与“封号倒计时”的角色，横向排布。"""
        data = self._normal_columns(params)
        keep = {Status.BANNED, Status.BAN_COUNTDOWN}
        items = []
        for col in data.get("columns", []):
            if col.get("status") in keep:
                items.extend(col.get("items", []))
        items.sort(key=lambda x: x.get("name", ""))
        return {"items": items, "total": len(items)}

    # ---------------- 角色管理 ----------------
    def _page_role(self, params):
        rows = self._db.fetch_all(
            """
            SELECT id, name, mode, status, start_time, is_group, trade_banned,
                   weekly_raid_completed, alliance_completed, iron_hand_completed,
                   weekly_limit, manor_level, server, original_name, weekly_score, gold, remark,
                   parent_group_id, account, channel
            FROM roles
            WHERE is_group = 0 AND server != ?
            ORDER BY name
            """,
            (VIP_SERVER_NAME,),
        )

        keyword = (params.get("search") or "").strip().lower()
        status_filter = params.get("status") or ""
        server_filter = params.get("server") or ""

        items = []
        for (role_id, name, mode, status, start_time, is_group, trade_banned,
             raid, alliance, iron_hand, limit, manor_level, server,
             original_name, weekly_score, gold, remark, parent_group_id,
             account, channel) in rows:
            display = self._display_name(name, original_name)
            if is_group:
                server_type = "组"
                gold_val = self._group_total_gold(role_id)
                weekly_val = self._group_avg_score(role_id)
            else:
                server_type = self._server_type_label(self._catalog_server_type(server))
                gold_val = int(gold or 0)
                weekly_val = int(weekly_score or 0)

            if keyword:
                if not any(_fuzzy_text_match(v, keyword) for v in (
                    display, original_name or "", server or "", remark or "", account or "",
                    channel or "",
                )):
                    continue
            if status_filter and status != status_filter:
                continue
            if server_filter and (server or "") != server_filter:
                continue

            items.append({
                "id": role_id,
                "name": display,
                "is_group": bool(is_group),
                "server": server or "",
                "account": account or "",
                "channel": channel or "",
                "server_type": server_type,
                "mode": mode,
                "status": status,
                "remaining": self._remaining(role_id, status),
                "remaining_seconds": self._remaining_value(role_id, status),
                "gold": gold_val,
                "weekly": weekly_val,
                "weekly_limit": int(limit or 600),
                "manor": int(manor_level or 0),
                "trade_banned": bool(trade_banned),
                "remark": remark or "",
                "raid": bool(raid),
                "alliance": bool(alliance),
                "iron": bool(iron_hand),
                "group_id": int(parent_group_id or 0),
            })

        # 分组管理中创建的组合（is_group=1）也显示在角色管理中：默认收起，双击展开成员。
        # 金条 = 成员金条总和，周积分 = 成员周积分平均值，庄园不可修改。
        group_items = []
        group_rows = self._db.fetch_all(
            """
            SELECT id, name, mode, status, original_name, remark, account, channel
            FROM roles
            WHERE is_group = 1
              AND COALESCE(server, '') != ?
              AND NOT (
                  EXISTS (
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
            ORDER BY name
            """,
            (VIP_SERVER_NAME, VIP_SERVER_NAME, VIP_SERVER_NAME),
        )
        for (gid, gname, gmode, gstatus, goriginal, gremark, gaccount, gchannel) in group_rows:
            gdisplay = self._display_name(gname, goriginal)
            if keyword and not _fuzzy_text_match(gdisplay, keyword):
                continue
            if status_filter and gstatus != status_filter:
                continue
            members = self._db.fetch_all(
                """
                SELECT id, name, original_name, server, status, mode, gold,
                       weekly_score, weekly_limit, manor_level, remark, trade_banned,
                       weekly_raid_completed, alliance_completed, iron_hand_completed,
                       account, channel
                FROM roles
                WHERE parent_group_id = ? AND is_group = 0 AND server != ?
                ORDER BY order_index, name
                """,
                (gid, VIP_SERVER_NAME),
            )
            member_list = []
            for (mid, mname, moriginal, mserver, mstatus, mmode, mgold,
                 mweekly, mlimit, mmanor, mremark, mbanned,
                 mraid, malliance, miron, maccount, mchannel) in members:
                weekly_lines = [
                    {"key": "weekly_raid", "label": "周本", "done": bool(mraid)},
                ]
                if int(mlimit or 600) == 600:
                    weekly_lines.append(
                        {"key": "weekly_alliance", "label": "联盟", "done": bool(malliance)}
                    )
                weekly_lines.append(
                    {"key": "weekly_iron", "label": "铁手", "done": bool(miron)}
                )
                member_list.append({
                    "id": mid,
                    "name": self._display_name(mname, moriginal),
                    "server": mserver or "",
                    "account": maccount or "",
                    "channel": mchannel or "",
                    "server_type": self._server_type_label(self._catalog_server_type(mserver)),
                    "is_coop": self._catalog_server_type(mserver) == "共创",
                    "status": mstatus,
                    "mode": mmode,
                    "remaining": self._remaining(mid, mstatus),
                    "remaining_seconds": self._remaining_value(mid, mstatus),
                    "gold": int(mgold or 0),
                    "weekly": int(mweekly or 0),
                    "weekly_limit": int(mlimit or 600),
                    "manor": int(mmanor or 0),
                    "remark": mremark or "",
                    "trade_banned": bool(mbanned),
                    "weekly_lines": weekly_lines,
                    "group_id": gid,
                })
            group_accounts = [str(m.get("account") or "") for m in member_list]
            group_account = (
                group_accounts[0]
                if group_accounts and len(set(group_accounts)) == 1
                else ""
            )
            group_channels = [str(m.get("channel") or "") for m in member_list]
            group_channel = (
                group_channels[0]
                if group_channels and len(set(group_channels)) == 1
                else ""
            )
            group_items.append({
                "id": gid,
                "name": gdisplay,
                "is_group": True,
                "server": "",
                "account": str(gaccount or "").strip() or group_account,
                "channel": str(gchannel or "").strip() or group_channel,
                "server_type": "组",
                "mode": gmode,
                "status": gstatus,
                "remaining": self._remaining(gid, gstatus),
                "remaining_seconds": self._remaining_value(gid, gstatus),
                "gold": self._group_total_gold(gid),
                "weekly": self._group_avg_score(gid),
                "weekly_limit": 600,
                "manor": "-",
                "trade_banned": False,
                "remark": gremark or "",
                "raid": False,
                "alliance": False,
                "iron": False,
                "group_id": 0,
                "members": member_list,
            })

        rows = group_items + items
        sort_by = params.get("sort") or ""
        if sort_by == "time_asc":
            rows.sort(key=lambda x: (x.get("remaining_seconds", float("inf")), x.get("name", "")))
        elif sort_by == "time_desc":
            rows.sort(key=lambda x: (-x.get("remaining_seconds", float("inf")), x.get("name", "")))
        return {
            "rows": rows,
            "servers": self._display_servers(),
            "statuses": Status.ALL,
            "modes": Mode.ALL,
        }

    # ---------------- 萌芽计划 ----------------
    def _page_sprout(self, params):
        rows = self._db.fetch_all(
            """
            SELECT id, name, server, status, start_time, remark, original_name,
                   sprout_progress, sprout_tasks
            FROM roles
            WHERE status=? AND is_group=0 AND server != ?
            ORDER BY name
            """,
            (Status.SPROUT, VIP_SERVER_NAME),
        )
        now = datetime.datetime.now()
        age_filter = params.get("sprout_age") or ""
        items = []
        for (role_id, name, server, status, start_time, remark, original_name,
             progress, tasks_json) in rows:
            elapsed = "未开始"
            age_days = None
            if start_time:
                try:
                    start = datetime.datetime.strptime(start_time, "%Y-%m-%d %H:%M:%S")
                    age_days = (now - start).days
                    elapsed = "不足一天" if age_days < 1 else "%d天" % age_days
                except Exception:
                    elapsed = "格式错误"
            # 萌芽时间筛选：不足15天 / 15天以上（含15天）
            if age_filter == "lt15" and (age_days is None or age_days >= 15):
                continue
            if age_filter == "gte15" and (age_days is None or age_days < 15):
                continue
            try:
                tasks = json.loads(tasks_json) if tasks_json else []
            except Exception:
                tasks = []
            items.append({
                "id": role_id,
                "name": self._display_name(name, original_name),
                "server": server or "未知",
                "status": status,
                "elapsed": elapsed,
                "remark": remark or "",
                "start_time": start_time or "",
                "progress": int(progress or 0),
                "tasks": tasks if isinstance(tasks, list) else [],
            })
        return {"rows": items}

    def set_sprout_progress(self, role_id, progress):
        """保存萌芽计划当前进度阶段（0-4）。"""
        try:
            stage = max(0, min(4, int(progress or 0)))
            self._db.execute("UPDATE roles SET sprout_progress=? WHERE id=?", (stage, int(role_id)))
            return {"ok": True, "progress": stage}
        except Exception as exc:
            logger.exception("保存萌芽进度失败")
            return {"ok": False, "error": str(exc)}

    def save_sprout_tasks(self, role_id, tasks_json):
        """保存萌芽计划已勾选任务（JSON 数组字符串）。"""
        try:
            raw = str(tasks_json or "[]")
            try:
                parsed = json.loads(raw)
                if not isinstance(parsed, list):
                    parsed = []
            except Exception:
                parsed = []
            self._db.execute(
                "UPDATE roles SET sprout_tasks=? WHERE id=?",
                (json.dumps(parsed, ensure_ascii=False), int(role_id)),
            )
            return {"ok": True}
        except Exception as exc:
            logger.exception("保存萌芽任务失败")
            return {"ok": False, "error": str(exc)}

    # ---------------- 服务器金条信息 ----------------
    def _server_stats(self, coop):
        yesterday = (datetime.date.today() - datetime.timedelta(days=1)).isoformat()
        if coop:
            condition = "AND server IN (SELECT server FROM server_meta WHERE is_coop = 1)"
        else:
            condition = "AND server NOT IN (SELECT server FROM server_meta WHERE is_coop = 1)"
        rows = self._db.fetch_all(
            """
            SELECT id, original_name, name, server, gold, trade_banned, status
            FROM roles
            WHERE is_group = 0 AND server != ?
            """ + condition,
            (VIP_SERVER_NAME,),
        )
        return rows, yesterday

    def _page_server(self, params):
        return self._server_info(params, coop=False)

    def _page_coop_server(self, params):
        return self._server_info(params, coop=True)

    def _server_info(self, params, coop):
        rows, yesterday = self._server_stats(coop)
        group_by = bool(params.get("group_by"))

        buckets = {}
        daily_change = 0
        for rid, original_name, name, server, gold, trade_banned, status in rows:
            server = server or "未知服务器"
            if group_by:
                group_name = None
                try:
                    group_name = self._db.get_group_for_server(server)
                except Exception:
                    group_name = None
                key = group_name or server
                is_group = group_name is not None
            else:
                key = server
                is_group = False

            if key not in buckets:
                buckets[key] = {
                    "name": key,
                    "is_group": is_group,
                    "total_roles": 0,
                    "trade_banned": 0,
                    "banned": 0,
                    "total_gold": 0,
                    "available_gold": 0,
                    "roles": [],
                }
            bucket = buckets[key]
            bucket["roles"].append({
                "id": rid,
                "name": self._display_name(name, original_name),
                "server": server,
                "status": status,
                "gold": int(gold or 0),
                "trade_banned": bool(trade_banned),
            })
            bucket["total_roles"] += 1
            if trade_banned:
                bucket["trade_banned"] += 1
            if status == Status.BANNED:
                bucket["banned"] += 1
            bucket["total_gold"] += int(gold or 0)
            if status != Status.BANNED and not trade_banned:
                bucket["available_gold"] += int(gold or 0)
                yesterday_gold = self._db.get_gold_on_date(rid, yesterday)
                if yesterday_gold is None:
                    yesterday_gold = 0
                daily_change += int(gold or 0) - int(yesterday_gold or 0)

        result = []
        for key, bucket in buckets.items():
            if bucket["is_group"]:
                parts = []
                try:
                    for srv in self._db.get_servers_in_group(key):
                        rate = self._db.get_server_rate(srv)
                        if rate is not None:
                            parts.append("%s:1:%s" % (srv, rate))
                except Exception:
                    pass
                rate_display = ", ".join(parts[:3]) + ("..." if len(parts) > 3 else "") if parts else "-"
                display_name = "【组合】" + key
            else:
                rate = self._db.get_server_rate(key)
                rate_display = "1:%s" % rate if rate else "-"
                display_name = key

            result.append({
                "name": display_name,
                "key": key,
                "is_group": bucket["is_group"],
                "total_roles": bucket["total_roles"],
                "trade_banned": bucket["trade_banned"],
                "banned": bucket["banned"],
                "total_gold": bucket["total_gold"],
                "available_gold": bucket["available_gold"],
                "rate": rate_display,
                "roles": sorted(bucket["roles"], key=lambda x: (x["server"], x["name"])),
            })

        result.sort(key=lambda x: x["name"])
        total_available = sum(x["available_gold"] for x in result)
        return {
            "rows": result,
            "summary": {"available": total_available, "dailyChange": daily_change},
            "group_by": group_by,
        }

    # ---------------- 周常完成情况 ----------------
    def _page_weekly(self, params):
        # 同时包含经典服与共创服（仅排除会员服）；按服类型筛选由前端传入 server 参数。
        server_filter = (params.get("server") or "").strip()  # "" / "classic" / "coop"
        rows = self._db.fetch_all(
            """
            SELECT r.id, r.original_name, r.name, r.server,
                   r.weekly_raid_completed, r.alliance_completed,
                   r.iron_hand_completed, r.weekly_limit
            FROM roles r
            WHERE r.is_group=0
              AND r.status IN (?, ?)
              AND r.server != ?
            ORDER BY r.server, r.original_name
            """,
            (Status.NONE, Status.LOGIN, VIP_SERVER_NAME),
        )

        servers = {}
        total = 0
        raid_done = alliance_done = iron_done = 0
        for rid, original_name, name, server, raid, alliance, iron, limit in rows:
            server = server or "未知服务器"
            coop = self._is_coop(server)
            if server_filter == "classic" and coop:
                continue
            if server_filter == "coop" and not coop:
                continue
            limit = int(limit or 600)
            # 周积分上限决定可用项：360 不开放周本；非 600 不开放联盟。
            servers.setdefault(server, []).append({
                "id": rid,
                "name": self._display_name(name, original_name),
                "raid": bool(raid) if limit != 360 else None,
                "alliance": bool(alliance) if limit == 600 else None,
                "iron": bool(iron),
                "limit": limit,
                "is_coop": coop,
            })
            total += 1
            if limit != 360:
                raid_done += 1 if raid else 0
            iron_done += 1 if iron else 0
            if alliance and limit == 600:
                alliance_done += 1

        return {
            "servers": [{"name": k, "members": v} for k, v in sorted(servers.items())],
            "stats": {
                "total": total,
                "raid": raid_done,
                "alliance": alliance_done,
                "iron": iron_done,
            },
        }

    # ---------------- 周积分完成情况 ----------------
    def _page_completion(self, params):
        rows = self._db.fetch_all(
            """
            SELECT id, original_name, name, server, status, weekly_score, weekly_limit
            FROM roles
            WHERE is_group=0
              AND status IN (?, ?, ?)
              AND server != ?
              AND server NOT IN (SELECT server FROM server_meta WHERE is_coop = 1)
            ORDER BY server, original_name
            """,
            (Status.NONE, Status.LOGIN, Status.SPROUT, VIP_SERVER_NAME),
        )

        servers = {}
        for rid, original_name, name, server, status, score, limit in rows:
            server = server or "未知服务器"
            limit_val = int(limit or 600)
            score_val = int(score or 0)
            servers.setdefault(server, []).append({
                "id": rid,
                "name": self._display_name(name, original_name),
                "status": status,
                "score": score_val,
                "limit": limit_val,
                "diff": max(0, limit_val - score_val),
                "completed": score_val >= limit_val,
            })

        groups = []
        group_by = bool(params.get("group_by"))
        if group_by:
            assigned = set()
            for group in self._db.get_all_group_names():
                server_names = self._db.get_servers_in_group(group)
                members = []
                for srv in server_names:
                    if srv in servers:
                        members.extend(servers[srv])
                assigned.update(server_names)
                groups.append({
                    "name": group,
                    "servers": [
                        {"name": srv, "members": servers[srv]}
                        for srv in sorted(server_names) if srv in servers
                    ],
                    "total": len(members),
                    "incomplete": sum(1 for m in members if not m["completed"]),
                })
            unassigned = [
                {"name": srv, "members": servers[srv]}
                for srv in sorted(servers) if srv not in assigned
            ]
            if unassigned:
                total_unassigned = sum(len(s["members"]) for s in unassigned)
                incomplete_unassigned = sum(
                    1 for s in unassigned for m in s["members"] if not m["completed"]
                )
                groups.append({
                    "name": "未分组",
                    "servers": unassigned,
                    "total": total_unassigned,
                    "incomplete": incomplete_unassigned,
                })

        return {
            "servers": [{"name": k, "members": v} for k, v in sorted(servers.items())],
            "groups": groups,
            "group_by": group_by,
        }

    # ---------------- 副本日历 ----------------
    def _on_dungeon_config_ready(self):
        self._dungeon_config_ready.set()

    def _page_dungeon(self, params):
        manager = getattr(self._runtime.host, "schedule_manager", None)
        if manager is None:
            raise RuntimeError("副本日历配置尚未就绪")

        today = legacy.get_beijing_today()
        try:
            year = int(params.get("year") or today.year)
            month = int(params.get("month") or today.month)
        except Exception:
            year, month = today.year, today.month
        month = max(1, min(12, month))

        loaded = bool(manager.is_loaded())
        ready = self._dungeon_config_ready.is_set() or loaded
        loading = self._dungeon_reloading or not ready
        dungeons = list(manager.dungeon_list or [])
        if not dungeons and ready and not self._dungeon_reloading:
            # 与旧窗口一致：拉取失败且没有可用配置时显示本地默认副本。
            dungeons = ["默认副本1", "默认副本2"]

        config_key = json.dumps({
            "dungeonSequence": dungeons,
            "baseDate": manager.base_date.isoformat(),
            "weeklySequence": list(manager.weekly_list or []),
            "weeklyBaseDate": manager.weekly_base_date.isoformat(),
            "weeklyDurationDays": int(manager.weekly_duration),
            "allianceSequence": list(manager.alliance_list or []),
            "allianceBaseDate": manager.alliance_base_date.isoformat(),
            "allianceDurationDays": int(manager.alliance_duration),
        }, ensure_ascii=False)

        first_day = datetime.date(year, month, 1)
        if month == 12:
            last_day = datetime.date(year, 12, 31)
        else:
            last_day = datetime.date(year, month + 1, 1) - datetime.timedelta(days=1)

        days = []
        for i in range((last_day - first_day).days + 1):
            cur = first_day + datetime.timedelta(days=i)
            dungeon_index = (cur - manager.base_date).days % len(dungeons) if dungeons else -1
            days.append({
                "date": cur.isoformat(),
                "day": cur.day,
                "week": (cur.weekday() + 1) % 7,
                "dungeon": dungeons[dungeon_index] if dungeon_index >= 0 else "",
                "dungeonIndex": dungeon_index,
                "weekly": manager.get_weekly(cur) if manager.weekly_list else "",
                "alliance": manager.get_alliance(cur) if manager.alliance_list else "",
                "isToday": cur == today,
            })

        return {
            "year": year,
            "month": month,
            "days": days,
            "dungeons": dungeons,
            "loaded": loaded,
            "loading": loading,
            "configKey": config_key,
            "markerColors": list(legacy.MARKER_COLORS),
        }

    def reload_dungeon_config(self):
        manager = getattr(self._runtime.host, "schedule_manager", None)
        if manager is None:
            return {"ok": False, "error": "副本日历配置尚未就绪"}
        with self._dungeon_reload_lock:
            if self._dungeon_reloading:
                return {"ok": False, "error": "正在重新拉取配置"}
            self._dungeon_reloading = True
            self._dungeon_config_ready.clear()
        try:
            manager.load_config()
            if not self._dungeon_config_ready.wait(10):
                return {"ok": False, "error": "配置拉取超时，请稍后重试"}
            return {"ok": True, "loaded": bool(manager.is_loaded())}
        except Exception as exc:
            logger.exception("重新拉取副本日历配置失败")
            return {"ok": False, "error": str(exc)}
        finally:
            self._dungeon_reloading = False

    # ---------------- 流水日历 ----------------
    def _page_flow(self, params):
        today = datetime.date.today()
        try:
            year = int(params.get("year") or today.year)
            month = int(params.get("month") or today.month)
        except Exception:
            year, month = today.year, today.month
        month = max(1, min(12, month))

        filter_val = params.get("filter") or "全部"
        server_filter = None
        group_filter = None
        if filter_val and filter_val != "全部":
            try:
                if filter_val in self._db.get_all_group_names():
                    group_filter = filter_val
                else:
                    server_filter = filter_val
            except Exception:
                pass

        daily = {}
        try:
            daily = self._db.get_daily_gold_changes(
                year, month, server_filter=server_filter, group_filter=group_filter
            )
        except Exception:
            logger.exception("读取流水日历失败")

        role_id = params.get("role_id")
        try:
            role_id = int(role_id) if role_id else None
        except (TypeError, ValueError):
            role_id = None
        role_info = None
        role_daily = {}
        if role_id:
            row = self._db.fetch_one(
                "SELECT id, original_name, server FROM roles WHERE id=? AND is_group=0", (role_id,)
            )
            if row:
                role_info = {"id": row[0], "name": row[1], "server": row[2]}
                role_daily = self._db.get_role_daily_gold_changes(role_id, year, month)

        if year == today.year and month == today.month:
            today_totals = daily.get(today, {"classic": 0, "coop": 0, "vip": 0})
        else:
            current_daily = self._db.get_daily_gold_changes(
                today.year, today.month, server_filter=server_filter, group_filter=group_filter
            )
            today_totals = current_daily.get(today, {"classic": 0, "coop": 0, "vip": 0})

        days = []
        first_day = datetime.date(year, month, 1)
        if month == 12:
            last_day = datetime.date(year, 12, 31)
        else:
            last_day = datetime.date(year, month + 1, 1) - datetime.timedelta(days=1)
        for i in range((last_day - first_day).days + 1):
            cur = first_day + datetime.timedelta(days=i)
            data = daily.get(cur, {"classic": 0, "coop": 0, "vip": 0})
            days.append({
                "date": cur.isoformat(),
                "day": cur.day,
                "week": (cur.weekday() + 1) % 7,
                "classic": int(data.get("classic", 0)),
                "coop": int(data.get("coop", 0)),
                "vip": int(data.get("vip", 0)),
                "role": int(role_daily.get(cur, 0)),
                "isToday": cur == today,
                "isFuture": cur > today,
            })

        try:
            groups = self._db.get_all_group_names()
            assigned = set()
            for group in groups:
                assigned.update(self._db.get_servers_in_group(group))
            options = ["全部"] + groups + sorted(set(self._db.get_all_servers()) - assigned)
        except Exception:
            options = ["全部"]

        return {
            "year": year,
            "month": month,
            "days": days,
            "filter": filter_val,
            "filters": options,
            "role": role_info,
            "today_totals": {
                "classic": int(today_totals.get("classic", 0)),
                "coop": int(today_totals.get("coop", 0)),
                "vip": int(today_totals.get("vip", 0)),
            },
        }

    def search_flow_roles(self, keyword=""):
        keyword = (keyword or "").strip()
        if not keyword:
            return {"ok": True, "items": []}
        like = f"%{keyword}%"
        fuzzy = "%" + "%".join(keyword) + "%"
        rows = self._db.fetch_all(
            """
            SELECT id, original_name, server, gold FROM roles
            WHERE is_group=0 AND (
                original_name LIKE ? OR server LIKE ? OR original_name LIKE ?
            )
            ORDER BY CASE WHEN original_name=? THEN 0 WHEN original_name LIKE ? THEN 1 ELSE 2 END,
                     original_name
            LIMIT 30
            """,
            (like, like, fuzzy, keyword, like),
        )
        return {
            "ok": True,
            "items": [
                {"id": r[0], "name": r[1], "server": r[2], "gold": r[3] or 0}
                for r in rows
            ],
        }

    def export_flow_csv(self, data_type, role_id=None, filter_val=None):
        today = datetime.date.today()
        start_date = today - datetime.timedelta(days=29)
        months = []
        cursor = start_date
        while cursor <= today:
            key = (cursor.year, cursor.month)
            if key not in months:
                months.append(key)
            cursor += datetime.timedelta(days=1)

        server_filter = None
        group_filter = None
        role_name = None
        if data_type == "role":
            try:
                role_id = int(role_id)
            except (TypeError, ValueError):
                return {"ok": False, "error": "请先查询并选择角色"}
            row = self._db.fetch_one(
                "SELECT original_name FROM roles WHERE id=? AND is_group=0", (role_id,)
            )
            if not row:
                return {"ok": False, "error": "角色不存在"}
            role_name = row[0]
            type_display = f"角色_{role_name}"
        elif data_type == "filter":
            filter_val = (filter_val or "").strip()
            if not filter_val or filter_val == "全部":
                return {"ok": False, "error": "请先选择具体的服务器或组合"}
            if filter_val in self._db.get_all_group_names():
                group_filter = filter_val
                type_display = f"组合_{filter_val}"
            else:
                server_filter = filter_val
                type_display = f"服务器_{filter_val}"
        elif data_type in ("classic", "coop", "vip"):
            type_display = {"classic": "经典服", "coop": "共创服", "vip": "会员服"}[data_type]
        else:
            return {"ok": False, "error": "不支持的导出类型"}

        changes = {}
        for year, month in months:
            if data_type == "role":
                month_data = self._db.get_role_daily_gold_changes(role_id, year, month)
                changes.update(month_data)
            else:
                month_data = self._db.get_daily_gold_changes(
                    year, month, server_filter=server_filter, group_filter=group_filter
                )
                for day, values in month_data.items():
                    if data_type == "filter":
                        changes[day] = sum(values.get(k, 0) for k in ("classic", "coop", "vip"))
                    else:
                        changes[day] = values.get(data_type, 0)

        rows = []
        for i in range(30):
            day = start_date + datetime.timedelta(days=i)
            rows.append([day.isoformat(), int(changes.get(day, 0))])
        default_name = f"{type_display}_近30天流水_{today.strftime('%Y%m%d')}.csv"
        host = self._runtime.host
        if host is None:
            return {"ok": False, "error": "Tk 宿主未就绪"}

        def _run():
            try:
                host._do_csv_export(["日期", "金条流水"], rows, default_name)
            except Exception:
                logger.exception("导出近30天流水失败")

        self._runtime.post(_run)
        return {"ok": True}

    # ---------------- 会员甄选服 ----------------
    @staticmethod
    def _vip_state_view(mode, start_time, vip_expire, vip_package,
                        delete_start, delete_days, delete_completed, now,
                        is_group=False):
        """计算会员服角色的「剩余」文案与模式显示值（分组与成员共用）。"""
        package_days = {0: 30, 1: 90, 2: 180}
        remaining = "-"
        if mode == Mode.NORMAL:
            remaining = "0"
            if vip_expire:
                try:
                    expire = datetime.datetime.strptime(vip_expire, "%Y-%m-%d %H:%M:%S")
                    remaining = "剩余%d天" % max(0, (expire - now).days)
                except Exception:
                    remaining = "0"
        elif mode == Mode.PURCHASED:
            total_days = package_days.get(vip_package, 30)
            if vip_expire:
                try:
                    expire = datetime.datetime.strptime(vip_expire, "%Y-%m-%d %H:%M:%S")
                    remaining = "剩余%d天" % max(0, (expire - now).days)
                except Exception:
                    remaining = "未知"
            elif start_time:
                try:
                    start = datetime.datetime.strptime(start_time, "%Y-%m-%d %H:%M:%S")
                    remaining = "剩余%d天" % max(0, total_days - (now - start).days)
                except Exception:
                    remaining = "未知"
            else:
                remaining = "未知"
        elif mode == Mode.BANNED:
            remaining = "永久"

        is_delete = False
        if not is_group and delete_start:
            if delete_completed == 0:
                try:
                    start_dt = datetime.datetime.strptime(delete_start, "%Y-%m-%d %H:%M:%S")
                    remaining = "删号倒计时%d天" % max(0, int(delete_days or 15) - (now - start_dt).days)
                    is_delete = True
                except Exception:
                    pass
            else:
                remaining = "已到期"
                is_delete = True

        if is_delete and delete_completed == 0:
            mode_display = "删号中"
        elif is_delete:
            mode_display = "已删号"
        elif mode == Mode.NORMAL:
            mode_display = "未购"
        elif mode == Mode.PURCHASED:
            mode_display = "已购"
        elif mode == Mode.BANNED:
            mode_display = "封号"
        else:
            mode_display = mode
        return remaining, mode_display

    def _vip_group_members(self, group_id, now):
        """会员服分组的成员列表（仅会员服角色），供前端展开查看与编辑副本次数。"""
        rows = self._db.fetch_all(
            """
            SELECT id, name, original_name, server, mode, status, start_time,
                   vip_expire, vip_package, delete_start_time, delete_days,
                   delete_completed, manor_level, account, remark, gold,
                   weekly_score, weekly_limit, trade_banned,
                   daily_completed, weekly_raid_completed, alliance_completed,
                   iron_hand_completed, channel
            FROM roles
            WHERE parent_group_id=? AND is_group=0
            ORDER BY order_index, name
            """,
            (group_id,),
        )
        members = []
        for (mid, mname, moriginal, mserver, mmode, mstatus, mstart,
             mexpire, mpackage, mdelete_start, mdelete_days, mdelete_completed,
             mmanor, maccount, mremark, mgold, mweekly, mlimit, mbanned,
             mdaily, mraid, malliance, miron, mchannel) in rows:
            rem, mode_display = self._vip_state_view(
                mmode, mstart, mexpire, mpackage,
                mdelete_start, mdelete_days, mdelete_completed, now,
                is_group=False,
            )
            members.append({
                "id": mid,
                "name": self._display_name(mname, moriginal),
                "is_group": False,
                "mode": mode_display,
                "mode_code": mmode,
                "status": mstatus,
                "remaining": rem,
                "gold": int(mgold or 0),
                "weekly": int(mweekly or 0),
                "manor": str(int(mmanor or 0)),
                "account": maccount or "",
                "channel": mchannel or "",
                "remark": mremark or "",
                "trade_banned": bool(mbanned),
                "vip_package": mpackage,
                "counters": {
                    "daily": int(mdaily or 0),
                    "raid": int(mraid or 0),
                    "alliance": int(malliance or 0),
                    "iron": int(miron or 0),
                },
                "group_id": int(group_id),
            })
        return members

    def _page_vip(self, params):
        rows = self._db.fetch_all(
            """
            SELECT id, name, mode, status, start_time, is_group, trade_banned,
                   weekly_limit, manor_level, remark, original_name,
                   vip_package, vip_expire, delete_start_time, delete_days, delete_completed,
                   weekly_score, gold, account,
                   daily_completed, weekly_raid_completed, alliance_completed, iron_hand_completed,
                   server, channel
            FROM roles
            WHERE parent_group_id=0
              AND (
                  is_group = 0 AND server = ?
                  OR is_group = 1
                     AND (
                         server = ?
                         OR (
                             EXISTS (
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
                     )
              )
            ORDER BY is_group DESC, name
            """,
            (VIP_SERVER_NAME, VIP_SERVER_NAME, VIP_SERVER_NAME, VIP_SERVER_NAME),
        )

        now = datetime.datetime.now()
        status_filter = params.get("status") or ""
        items = []
        for (role_id, name, mode, status, start_time, is_group, trade_banned,
             limit, manor_level, remark, original_name, vip_package, vip_expire,
             delete_start, delete_days, delete_completed, weekly_score, gold,
             account, daily_completed, weekly_raid_completed, alliance_completed,
             iron_hand_completed, vserver, vchannel) in rows:
            if is_group:
                gold_val = self._group_total_gold(role_id)
                weekly_val = self._group_avg_score(role_id)
                manor = "-"
                account_val = str(account or "").strip()
                if not account_val:
                    member_accounts = [
                        str(row[0] or "")
                        for row in self._db.fetch_all(
                            "SELECT account FROM roles WHERE parent_group_id=? AND is_group=0",
                            (role_id,),
                        )
                    ]
                    account_val = (
                        member_accounts[0]
                        if member_accounts and len(set(member_accounts)) == 1
                        else ""
                    )
            else:
                gold_val = int(gold or 0)
                weekly_val = int(weekly_score or 0)
                manor = str(int(manor_level or 0))
                account_val = account or ""

            remaining, mode_display = self._vip_state_view(
                mode, start_time, vip_expire, vip_package,
                delete_start, delete_days, delete_completed, now,
                is_group=bool(is_group),
            )

            if status_filter == "删号":
                if mode_display not in ("删号中", "已删号"):
                    continue
            elif status_filter and mode_display != status_filter:
                continue

            item = {
                "id": role_id,
                "name": self._display_name(name, original_name),
                "is_group": bool(is_group),
                "mode": mode_display,
                "mode_code": mode,
                "status": status,
                "remaining": remaining,
                "gold": gold_val,
                "weekly": weekly_val,
                "manor": manor,
                "account": account_val,
                "channel": vchannel or "",
                "remark": remark or "",
                "trade_banned": bool(trade_banned),
                "vip_package": vip_package,
                "counters": {
                    "daily": int(daily_completed or 0),
                    "raid": int(weekly_raid_completed or 0),
                    "alliance": int(alliance_completed or 0),
                    "iron": int(iron_hand_completed or 0),
                },
            }
            if is_group:
                item["members"] = self._vip_group_members(role_id, now)
            items.append(item)
        vip_total = 0
        try:
            row = self._db.fetch_one(
                "SELECT COALESCE(SUM(gold), 0) FROM roles "
                "WHERE is_group = 0 AND server = ? AND mode = ? "
                "AND COALESCE(delete_completed, 0) = 0",
                (VIP_SERVER_NAME, Mode.PURCHASED),
            )
            vip_total = int(row[0] or 0) if row else 0
        except Exception:
            vip_total = 0
        # 会员服分组管理成员的可选角色：仅会员服角色
        candidates = self._db.fetch_all(
            """
            SELECT id, name, original_name, server, parent_group_id
            FROM roles
            WHERE is_group=0 AND server = ?
            ORDER BY parent_group_id, name
            """,
            (VIP_SERVER_NAME,),
        )
        return {"rows": items, "statuses": ["未购", "已购", "封号", "删号"],
                "vip_total_gold": vip_total,
                "candidates": [
                    {
                        "id": rid,
                        "name": self._display_name(cname, coriginal),
                        "server": cserver or "",
                        "group_id": int(cparent or 0),
                    }
                    for rid, cname, coriginal, cserver, cparent in candidates
                ]}

    # ---------------- 登录管理 ----------------
    def _login_rows_for_date(self, date_str):
        rows = {}
        for name, server, ts in self._db.get_login_history(date_str):
            rows[(name, server or "")] = ts or ""
        if date_str == datetime.date.today().isoformat():
            try:
                for name, server, ts in self._db.get_today_login_list():
                    key = (name, server or "")
                    if key not in rows or (ts or "") > rows[key]:
                        rows[key] = ts or ""
            except Exception:
                pass
        items = [{"name": n, "server": s, "time": t} for (n, s), t in rows.items()]
        items.sort(key=lambda x: x["time"], reverse=True)
        return items

    def _page_login(self, params):
        today = datetime.date.today()
        try:
            year = int(params.get("year") or today.year)
            month = int(params.get("month") or today.month)
        except Exception:
            year, month = today.year, today.month
        if not (1 <= month <= 12):
            year, month = today.year, today.month

        first = datetime.date(year, month, 1)
        next_month = datetime.date(year + 1 if month == 12 else year, month % 12 + 1, 1)
        last = next_month - datetime.timedelta(days=1)

        selected = (params.get("date") or "").strip()
        try:
            if selected:
                selected_date = datetime.datetime.strptime(selected, "%Y-%m-%d").date()
            else:
                selected_date = today if first <= today <= last else first
        except Exception:
            selected_date = first
        selected = selected_date.isoformat()

        counts = self._db.get_login_history_counts(first.isoformat(), last.isoformat())
        today_key = today.isoformat()
        if first <= today <= last:
            counts[today_key] = len(self._login_rows_for_date(today_key))

        days = []
        cur = first
        while cur <= last:
            key = cur.isoformat()
            days.append({
                "date": key,
                "day": cur.day,
                "week": (cur.weekday() + 1) % 7,
                "count": int(counts.get(key, 0)),
                "is_today": key == today_key,
                "is_selected": key == selected,
            })
            cur += datetime.timedelta(days=1)

        items = self._login_rows_for_date(selected)
        return {
            "year": year,
            "month": month,
            "days": days,
            "selected": selected,
            "is_today": selected == today_key,
            "items": items,
            "total": len(items),
        }

    def export_login_csv(self, date_str=None):
        date_str = (date_str or "").strip() or datetime.date.today().isoformat()
        items = self._login_rows_for_date(date_str)
        if not items:
            return {"ok": False, "error": "当天没有登录记录"}
        rows = [[it["name"], it["server"], it["time"]] for it in items]
        host = self._runtime.host
        if host is None:
            return {"ok": False, "error": "Tk 宿主未就绪"}

        def _run():
            try:
                host._do_csv_export(
                    ["角色名", "服务器", "最后在线时间"], rows,
                    "登录记录_%s.csv" % date_str,
                )
            except Exception:
                logger.exception("导出登录记录失败")

        self._runtime.post(_run)
        return {"ok": True}

    # ---------------- 自定义背景 ----------------
    def _background_dir(self):
        base = os.environ.get("LOCALAPPDATA") or BASE_DIR
        path = os.path.join(base, "RoleManager", "background")
        os.makedirs(path, exist_ok=True)
        return path

    def _find_background(self):
        folder = self._background_dir()
        for ext in (".png", ".jpg", ".jpeg", ".webp"):
            path = os.path.join(folder, "custom_bg" + ext)
            if os.path.exists(path):
                return path
        return None

    def _background_data_url(self, path):
        with open(path, "rb") as f:
            data = f.read()
        ext = os.path.splitext(path)[1].lower()
        mime = {".png": "image/png", ".webp": "image/webp"}.get(ext, "image/jpeg")
        # 图片过大时压缩，避免 base64 传输卡顿
        if len(data) > 800 * 1024:
            try:
                import io
                from PIL import Image
                img = Image.open(io.BytesIO(data))
                img.thumbnail((1920, 1920))
                buf = io.BytesIO()
                img.convert("RGB").save(buf, "JPEG", quality=82)
                data = buf.getvalue()
                mime = "image/jpeg"
            except Exception:
                logger.warning("背景图片压缩失败，使用原图")
        return "data:%s;base64,%s" % (mime, base64.b64encode(data).decode("ascii"))

    def get_background(self):
        try:
            path = self._find_background()
            if not path:
                return {"ok": True, "data_url": None}
            return {"ok": True, "data_url": self._background_data_url(path)}
        except Exception as e:
            logger.exception("读取背景图片失败")
            return {"ok": False, "error": str(e)}

    def _ask_image_via_tk(self):
        done = threading.Event()
        holder = {}

        def _run():
            try:
                from tkinter import filedialog
                holder["path"] = filedialog.askopenfilename(
                    title="选择背景图片",
                    filetypes=[("图片文件", "*.jpg *.jpeg *.png *.webp"), ("所有文件", "*.*")],
                )
            finally:
                done.set()

        self._runtime.post(_run)
        done.wait(timeout=300)
        return holder.get("path")

    def _ui_settings_path(self):
        base = os.environ.get("LOCALAPPDATA") or BASE_DIR
        folder = os.path.join(base, "RoleManager")
        os.makedirs(folder, exist_ok=True)
        return os.path.join(folder, "ui_settings.json")

    def get_ui_settings(self):
        try:
            with open(self._ui_settings_path(), "r", encoding="utf-8") as f:
                data = json.load(f)
            if not isinstance(data, dict):
                data = {}
            return {"ok": True, "theme": data.get("theme"), "opacity": data.get("opacity")}
        except FileNotFoundError:
            return {"ok": True}
        except Exception:
            logger.exception("读取界面设置失败")
            return {"ok": False}

    def save_ui_settings(self, theme=None, opacity=None):
        path = self._ui_settings_path()
        data = {}
        try:
            if os.path.exists(path):
                with open(path, "r", encoding="utf-8") as f:
                    loaded = json.load(f)
                    if isinstance(loaded, dict):
                        data = loaded
        except Exception:
            data = {}
        if theme:
            data["theme"] = str(theme)
        if opacity is not None:
            try:
                data["opacity"] = float(opacity)
            except (TypeError, ValueError):
                pass
        try:
            with open(path, "w", encoding="utf-8") as f:
                json.dump(data, f, ensure_ascii=False, indent=2)
            return {"ok": True}
        except Exception as e:
            logger.exception("保存界面设置失败")
            return {"ok": False, "error": str(e)}

    def choose_background_image(self):
        path = None
        try:
            import webview
            if webview.windows:
                dialog_type = 10
                try:
                    dialog_type = webview.FileDialog.OPEN
                except Exception:
                    pass
                result = webview.windows[0].create_file_dialog(
                    dialog_type,
                    allow_multiple=False,
                    file_types=("图片文件 (*.jpg;*.jpeg;*.png;*.webp)", "所有文件 (*.*)"),
                )
                if not result:
                    return {"ok": False, "canceled": True}
                path = result[0]
            else:
                path = self._ask_image_via_tk()
        except Exception:
            logger.exception("文件对话框调用失败，改用 Tk 对话框")
            path = self._ask_image_via_tk()

        if not path:
            return {"ok": False, "canceled": True}
        ext = os.path.splitext(path)[1].lower()
        if ext not in (".jpg", ".jpeg", ".png", ".webp"):
            return {"ok": False, "error": "仅支持 jpg / png / webp 图片"}
        try:
            folder = self._background_dir()
            for name in os.listdir(folder):
                if name.startswith("custom_bg."):
                    try:
                        os.remove(os.path.join(folder, name))
                    except OSError:
                        pass
            target = os.path.join(folder, "custom_bg" + (".jpg" if ext == ".jpeg" else ext))
            shutil.copyfile(path, target)
            return {"ok": True, "data_url": self._background_data_url(target)}
        except Exception as e:
            logger.exception("导入背景图片失败")
            return {"ok": False, "error": str(e)}

    # ---------------- 数据迁移 ----------------
    def migrate_export(self):
        host = self._runtime.host
        if host is None:
            return {"ok": False, "error": "Tk 宿主未就绪"}

        def _run():
            try:
                host.export_data()
            except Exception:
                logger.exception("导出数据失败")

        self._runtime.post(_run)
        return {"ok": True}

    def migrate_import(self):
        host = self._runtime.host
        if host is None:
            return {"ok": False, "error": "Tk 宿主未就绪"}
        done = threading.Event()

        def _run():
            try:
                host.import_data()
            except Exception:
                logger.exception("导入数据失败")
            finally:
                done.set()

        self._runtime.post(_run)
        done.wait(timeout=600)
        return {"ok": True}

    # ---------------- 金条换算 ----------------
    def _page_gold_convert(self, params):
        # 金条换算需支持会员服：包含会员甄选服及会员服角色（与旧版对话框一致）
        servers = self._db.get_all_servers()
        groups = self._db.get_all_group_names()
        rows = self._db.fetch_all(
            "SELECT id, name, original_name, server, gold FROM roles "
            "WHERE is_group=0 ORDER BY server, name"
        )
        roles = [
            {"id": rid, "name": self._display_name(name, original), "server": server, "gold": int(gold or 0)}
            for (rid, name, original, server, gold) in rows
        ]
        rates = {}
        for srv in servers:
            r = self._db.get_server_rate(srv)
            if r is not None:
                rates[srv] = r
        # 服务器组合汇率：组合内所有服务器汇率一致时回显该汇率
        for name in groups:
            srv_list = self._db.get_servers_in_group(name)
            group_rates = [self._db.get_server_rate(srv) for srv in srv_list]
            if group_rates and all(r is not None for r in group_rates) and len(set(group_rates)) == 1:
                rates["group:" + name] = group_rates[0]
        return {"servers": servers, "serverGroups": groups, "roles": roles, "rates": rates}

    def get_role_gold(self, role_id):
        try:
            row = self._db.fetch_one("SELECT gold FROM roles WHERE id=?", (int(role_id),))
            return {"ok": True, "gold": int(row[0] or 0) if row else 0}
        except Exception as exc:
            logger.exception("获取角色金条失败")
            return {"ok": False, "error": str(exc)}

    def get_server_gold(self, server):
        try:
            server = str(server or "")
            if server.startswith("group:"):
                group_name = server[6:]
                servers = [s for s in self._db.get_servers_in_group(group_name) if s]
                if not servers:
                    return {"ok": False, "error": "服务器组合不存在"}
                total = 0
                for srv in servers:
                    row = self._db.fetch_one(
                        "SELECT COALESCE(SUM(gold), 0) FROM roles "
                        "WHERE is_group=0 AND server=? AND status != ? AND (trade_banned IS NULL OR trade_banned = 0)",
                        (srv, legacy.Status.BANNED),
                    )
                    total += int(row[0] or 0) if row else 0
                return {"ok": True, "gold": total, "servers": servers, "group": group_name}
            row = self._db.fetch_one(
                "SELECT COALESCE(SUM(gold), 0) FROM roles "
                "WHERE is_group=0 AND server=? AND status != ? AND (trade_banned IS NULL OR trade_banned = 0)",
                (server, legacy.Status.BANNED),
            )
            return {"ok": True, "gold": int(row[0] or 0) if row else 0}
        except Exception as exc:
            logger.exception("获取服务器金条失败")
            return {"ok": False, "error": str(exc)}

    def mark_server_rate(self, server, rate):
        try:
            rate = float(rate)
            if rate <= 0:
                return {"ok": False, "error": "汇率必须大于 0"}
            server = str(server or "")
            if server.startswith("group:"):
                group_name = server[6:]
                servers = [s for s in self._db.get_servers_in_group(group_name) if s]
                if not servers:
                    return {"ok": False, "error": "服务器组合不存在"}
                for srv in servers:
                    self._db.set_server_rate(srv, rate)
                return {"ok": True, "count": len(servers)}
            self._db.set_server_rate(server, rate)
            return {"ok": True}
        except Exception as exc:
            logger.exception("标记汇率失败")
            return {"ok": False, "error": str(exc)}

    # ---------------- 交易之城 ----------------
    def _page_trade(self, params):
        def fmt_left(iso_str):
            if not iso_str:
                return ""
            try:
                expire = datetime.datetime.fromisoformat(iso_str)
                seconds = (expire - datetime.datetime.now()).total_seconds()
                if seconds <= 0:
                    return "已到期"
                hours = int(seconds // 3600)
                minutes = int((seconds % 3600) // 60)
                if hours >= 24:
                    return "%d天%d小时" % (hours // 24, hours % 24)
                return "%d小时%d分钟" % (hours, minutes)
            except Exception:
                return "-"

        status_map = {
            "selling": "在售", "sold": "已售出", "expired": "已过期",
            "announcing": "公示中", "canceled": "已下架",
        }

        selected = self._db.get_trade_selected_roles()
        roles = []
        for (role_id,) in selected:
            role = self._db.fetch_one(
                "SELECT id, original_name, name, server, gold FROM roles WHERE id=?", (role_id,)
            )
            if not role:
                continue
            rid, original_name, name, server, gold = role
            try:
                equip_ann, normal_buy = self._db.get_role_reminder_settings(rid)
            except Exception:
                equip_ann, normal_buy = False, False
            items = []
            for item in self._db.get_trade_items(rid):
                (item_id, item_name, price, quantity, status, note, item_type,
                 announce_end, expire, shelf_time) = item
                items.append({
                    "id": item_id,
                    "name": item_name,
                    "price": int(price or 0),
                    "quantity": int(quantity or 0),
                    "total": int(price or 0) * int(quantity or 0),
                    "status": status_map.get(status, status or "-"),
                    "type": "装备" if item_type == "equipment" else "普通",
                    "note": note or "",
                    "announceLeft": fmt_left(announce_end),
                    "tradeLeft": fmt_left(expire),
                })
            roles.append({
                "id": rid,
                "name": self._display_name(name, original_name),
                "server": server or "",
                "gold": int(gold or 0),
                "equipAnnounce": bool(equip_ann),
                "normalBuy": bool(normal_buy),
                "items": items,
            })
        return {"roles": roles}

    # ---------------- 设置 ----------------
    def _migrate_close_prompt(self):
        """旧版关闭询问开关迁移：HTML 版首次启动时默认开启。"""
        try:
            settings = self._read_settings()
            if settings.get("close_prompt_migrated"):
                return
            self.save_settings({
                "confirm_on_close": True,
                "close_prompt_migrated": True,
            })
        except Exception:
            logger.exception("迁移关闭询问设置失败")

    def _default_settings(self):
        return {
            "autostart": False,
            "autostart_show_prompt": True,
            "confirm_on_close": True,
            "default_close_action": "minimize",
            "hide_console": False,
            "auto_check_update": True,
            "close_prompt_migrated": False,
            "startup_page": "",
        }

    def _read_settings(self):
        host = self._runtime.host
        if host is not None:
            try:
                return host.load_settings()
            except Exception:
                pass
        settings = self._default_settings()
        path = os.path.join(legacy.APP_DATA_DIR, "config.json")
        try:
            if os.path.exists(path):
                with open(path, "r", encoding="utf-8") as f:
                    saved = json.load(f).get("settings", {})
                settings.update(saved)
        except Exception:
            pass
        return settings

    def _page_settings(self, params):
        settings = self._read_settings()
        autostart = _is_autostart_enabled()
        hotkeys = {}
        host = self._runtime.host
        if host is not None:
            try:
                hotkeys = dict(host.hotkey_manager.hotkeys)
            except Exception:
                hotkeys = {}
        return {
            "settings": settings,
            "autostart": autostart,
            "hotkeys": hotkeys,
            "hotkeyLabels": HOTKEY_LABELS,
        }

    # ---------------- 服务器组合 / 共创服标记 ----------------
    def _page_server_group(self, params):
        groups = []
        assigned = set()
        for name in self._db.get_all_group_names():
            servers = sorted(self._db.get_servers_in_group(name))
            assigned.update(servers)
            groups.append({
                "name": name,
                "type": self._db.get_group_type(name) or "classic",
                "servers": servers,
            })

        unassigned = [
            srv for srv in self._display_servers()
            if srv not in assigned
        ]
        return {
            "groups": groups,
            "unassigned": unassigned,
            "coopServers": self._display_coop_servers(),
            "vipServer": VIP_SERVER_NAME,
            "stats": {
                "groups": len(groups),
                "assigned": len(assigned),
                "unassigned": len(unassigned),
            },
        }

    @staticmethod
    def _normalize_group_type(value):
        return "coop" if value == "coop" else "classic"

    def _group_type_mismatch(self, group_type, servers):
        """返回第一个与组合类型不匹配的服务器名；全部匹配返回 None。"""
        want_coop = group_type == "coop"
        for srv in servers:
            if bool(self._db.is_server_coop(srv)) != want_coop:
                return srv
        return None

    def create_server_group(self, name, group_type="classic", servers=None):
        try:
            name = (name or "").strip()
            group_type = self._normalize_group_type(group_type)
            servers = [s for s in (servers or []) if s]
            if not name:
                return {"ok": False, "error": "组合名称不能为空"}
            if name in self._db.get_all_group_names():
                return {"ok": False, "error": "组合「%s」已存在" % name}
            if not servers:
                return {"ok": False, "error": "请至少选择一个服务器"}
            bad = self._group_type_mismatch(group_type, servers)
            if bad:
                return {"ok": False, "error": "服务器「%s」与组合类型不匹配" % bad}
            for srv in servers:
                self._db.add_server_to_group(name, srv)
            self._db.set_group_type(name, group_type)
            return {"ok": True, "count": len(servers)}
        except Exception as exc:
            logger.exception("创建组合失败")
            return {"ok": False, "error": str(exc)}

    def rename_server_group(self, old_name, new_name):
        try:
            new_name = (new_name or "").strip()
            groups = self._db.get_all_group_names()
            if old_name not in groups:
                return {"ok": False, "error": "组合不存在"}
            if not new_name:
                return {"ok": False, "error": "组合名称不能为空"}
            if new_name == old_name:
                return {"ok": True}
            if new_name in groups:
                return {"ok": False, "error": "组合「%s」已存在" % new_name}

            servers = self._db.get_servers_in_group(old_name)
            group_type = self._db.get_group_type(old_name) or "classic"
            for srv in servers:
                self._db.add_server_to_group(new_name, srv)
            self._db.set_group_type(new_name, group_type)
            self._db.delete_group(old_name)
            return {"ok": True}
        except Exception as exc:
            logger.exception("重命名组合失败")
            return {"ok": False, "error": str(exc)}

    def delete_server_group(self, name):
        try:
            if name not in self._db.get_all_group_names():
                return {"ok": False, "error": "组合不存在"}
            self._db.delete_group(name)
            return {"ok": True}
        except Exception as exc:
            logger.exception("删除组合失败")
            return {"ok": False, "error": str(exc)}

    def add_server_group_members(self, name, servers):
        try:
            groups = self._db.get_all_group_names()
            if name not in groups:
                return {"ok": False, "error": "组合不存在"}
            servers = [s for s in (servers or []) if s]
            if not servers:
                return {"ok": False, "error": "请至少选择一个服务器"}
            group_type = self._db.get_group_type(name) or "classic"
            bad = self._group_type_mismatch(group_type, servers)
            if bad:
                return {"ok": False, "error": "服务器「%s」与组合类型不匹配" % bad}
            for srv in servers:
                self._db.remove_server_from_group(srv)
                self._db.add_server_to_group(name, srv)
            return {"ok": True, "count": len(servers)}
        except Exception as exc:
            logger.exception("添加服务器到组合失败")
            return {"ok": False, "error": str(exc)}

    def remove_server_group_member(self, server):
        try:
            self._db.remove_server_from_group(server)
            return {"ok": True}
        except Exception as exc:
            logger.exception("移出服务器失败")
            return {"ok": False, "error": str(exc)}

    def merge_server_group(self, source, target):
        try:
            groups = self._db.get_all_group_names()
            if source not in groups or target not in groups:
                return {"ok": False, "error": "组合不存在"}
            if source == target:
                return {"ok": False, "error": "不能合并到自身"}
            if (self._db.get_group_type(source) or "classic") != (self._db.get_group_type(target) or "classic"):
                return {"ok": False, "error": "只能合并同一类型的组合"}
            servers = self._db.get_servers_in_group(source)
            for srv in servers:
                self._db.add_server_to_group(target, srv)
            self._db.delete_group(source)
            return {"ok": True, "count": len(servers)}
        except Exception as exc:
            logger.exception("合并组合失败")
            return {"ok": False, "error": str(exc)}

    def save_coop_markers(self, markers):
        try:
            if not isinstance(markers, dict):
                return {"ok": False, "error": "参数格式错误"}
            count = 0
            for srv, coop in markers.items():
                if not srv or srv == VIP_SERVER_NAME:
                    continue
                self._db.mark_server_coop(srv, bool(coop))
                count += 1
            return {"ok": True, "count": count}
        except Exception as exc:
            logger.exception("保存共创服标记失败")
            return {"ok": False, "error": str(exc)}

    def save_settings(self, settings):
        try:
            current = self._read_settings()
            allowed = set(self._default_settings().keys())
            merged = dict(current)
            for key, value in (settings or {}).items():
                if key in allowed:
                    merged[key] = value
            path = os.path.join(legacy.APP_DATA_DIR, "config.json")
            config = {}
            if os.path.exists(path):
                try:
                    with open(path, "r", encoding="utf-8") as f:
                        config = json.load(f)
                except Exception:
                    config = {}
            config["settings"] = merged
            with open(path, "w", encoding="utf-8") as f:
                json.dump(config, f, indent=2, ensure_ascii=False)

            host = self._runtime.host
            if host is not None:
                try:
                    host.settings = merged
                except Exception:
                    pass
            # 隐藏控制台立即生效，不必等下次启动
            if settings and "hide_console" in settings:
                _set_console_visible(bool(merged.get("hide_console")))
            return {"ok": True}
        except Exception as exc:
            logger.exception("保存设置失败")
            return {"ok": False, "error": str(exc)}

    def set_autostart(self, enable):
        ok, error = _set_autostart(bool(enable))
        if not ok:
            return {"ok": False, "error": error}
        self.save_settings({"autostart": bool(enable)})
        return {"ok": True}

    # ---------------- 快捷键 ----------------
    def save_hotkeys(self, hotkeys):
        host = self._runtime.host
        manager = getattr(host, "hotkey_manager", None)
        if manager is None:
            return {"ok": False, "error": "快捷键管理器未就绪"}
        if not isinstance(hotkeys, dict):
            return {"ok": False, "error": "参数错误"}
        cleaned = {}
        for action, _label in HOTKEY_LABELS:
            cleaned[action] = str(hotkeys.get(action, "") or "").strip()
        manager.hotkeys = cleaned
        try:
            manager.save_hotkeys()
        except Exception as exc:
            logger.exception("保存快捷键失败")
            return {"ok": False, "error": str(exc)}
        result = self._apply_hotkeys()
        payload = {"ok": True, "hotkeys": cleaned}
        if result:
            payload["warning"] = result
        return payload

    def clear_hotkeys(self):
        return self.save_hotkeys({action: "" for action, _label in HOTKEY_LABELS})

    def _apply_hotkeys(self):
        """重新注册全局热键；返回错误提示（无错误则为空字符串）。"""
        host = self._runtime.host
        manager = getattr(host, "hotkey_manager", None)
        if manager is None:
            return "快捷键管理器未就绪"
        keyboard_module = getattr(legacy, "keyboard", None)
        if keyboard_module is None:
            return "keyboard 库未安装，无法使用全局快捷键"
        try:
            keyboard_module.unhook_all()
        except Exception:
            pass

        host_callbacks = {
            "gold": "fetch_gold_data_from_hotkey",
            "weekly": "fetch_weekly_score_data_from_hotkey",
            "import": "open_import_windows_dialog_from_hotkey",
            "layout": "open_window_layout_manager_from_hotkey",
        }
        failed = []
        for action, hotkey in dict(manager.hotkeys or {}).items():
            if not hotkey:
                continue
            if action == "show_window":
                callback = self._focus_webview
            elif action == "layout":
                callback = self._open_window_layout_from_hotkey
            else:
                name = host_callbacks.get(action)
                callback = getattr(host, name, None) if name else None
                if callback is not None:
                    callback = self._wrap_tk(callback)
            if callback is None:
                continue
            try:
                keyboard_module.add_hotkey(hotkey, callback)
            except Exception:
                logger.exception("注册快捷键失败: %s=%s", action, hotkey)
                failed.append("%s(%s)" % (hotkey, action))
        if failed:
            return "以下快捷键注册失败: " + ", ".join(failed)
        logger.info("快捷键注册完成: %s", manager.hotkeys)
        return ""

    def _wrap_tk(self, callback):
        def runner():
            try:
                self._runtime.post(callback)
            except Exception:
                logger.exception("快捷键回调投递失败")
        return runner

    def _focus_webview(self):
        window = getattr(self, "_window", None)
        if window is None:
            return
        try:
            window.show()
            window.restore()
        except Exception:
            pass
        try:
            window.on_top = True
            threading.Timer(0.6, lambda: setattr(window, "on_top", False)).start()
        except Exception:
            pass

    def _open_window_layout_from_hotkey(self):
        """打开窗口排布：唤出主窗口并跳转到「项目窗口布局」页。"""
        self._focus_webview()
        window = getattr(self, "_window", None)
        if window is None:
            return
        try:
            window.evaluate_js(
                "window.App && App.switchPage && App.switchPage('window_layout')"
            )
        except Exception:
            logger.exception("快捷键跳转窗口排布失败")

    # ---------------- 角色操作 ----------------
    def set_status(self, role_id, status):
        if status not in Status.ALL:
            return {"ok": False, "error": "非法状态"}
        try:
            role_id = int(role_id)
            row = self._db.fetch_one("SELECT is_group, mode FROM roles WHERE id=?", (role_id,))
            if not row:
                return {"ok": False, "error": "角色不存在"}
            is_group, role_mode = bool(row[0]), row[1]
            if status not in self._allowed_statuses_for_mode(role_mode):
                return {"ok": False, "error": "当前模式不允许选择该状态"}
            now = self._now_str()
            start_time = None
            if status in (Status.OFFLINE, Status.LOGIN, Status.SPROUT, Status.BAN_COUNTDOWN):
                start_time = now
            self._db.execute(
                "UPDATE roles SET status=?, start_time=? WHERE id=?", (status, start_time, role_id)
            )
            if is_group:
                self._db.execute(
                    "UPDATE roles SET status=?, start_time=? WHERE parent_group_id=?",
                    (status, start_time, role_id),
                )
            return {"ok": True}
        except Exception as exc:
            logger.exception("修改状态失败")
            return {"ok": False, "error": str(exc)}

    def change_status(self, role_id, mode, status, days):
        """与 1.0.0.9.81 的“变更状态”对话框一致：支持设置已进入状态的天数。"""
        if status not in Status.ALL:
            return {"ok": False, "error": "非法状态"}
        if mode not in Mode.ALL:
            return {"ok": False, "error": "非法模式"}
        try:
            days = max(0, int(days or 0))
        except Exception:
            days = 0
        max_days = legacy.get_status_max_days(mode, status)
        if max_days > 0 and days > max_days:
            return {"ok": False, "error": "%s 的最大天数为 %d 天" % (status, max_days)}
        try:
            role_id = int(role_id)
            row = self._db.fetch_one(
                "SELECT is_group, sprout_used, server FROM roles WHERE id=?", (role_id,)
            )
            if not row:
                return {"ok": False, "error": "角色不存在"}
            is_group, sprout_used, server = bool(row[0]), bool(row[1]), (row[2] or "")
            # 已购模式仅限会员服角色，普通角色管理不允许变更为已购。
            if mode == Mode.PURCHASED and (is_group or server != VIP_SERVER_NAME):
                return {"ok": False, "error": "已购模式仅适用于会员服角色，请在「会员服角色」页面操作"}
            if mode == Mode.SPROUT and sprout_used:
                return {
                    "ok": False,
                    "error": "该角色已使用过萌芽计划且已过期，不能再选择萌芽计划模式",
                }
            if status not in self._allowed_statuses_for_mode(mode):
                return {"ok": False, "error": "当前模式不允许选择该状态"}
            if status in (Status.OFFLINE, Status.LOGIN, Status.SPROUT, Status.BAN_COUNTDOWN):
                start_time = (
                    datetime.datetime.now() - datetime.timedelta(days=days)
                ).strftime("%Y-%m-%d %H:%M:%S")
            else:
                start_time = None

            self._db.execute(
                "UPDATE roles SET mode=?, status=?, start_time=? WHERE id=?",
                (mode, status, start_time, role_id),
            )
            if is_group:
                self._db.execute(
                    "UPDATE roles SET mode=?, status=?, start_time=? WHERE parent_group_id=?",
                    (mode, status, start_time, role_id),
                )
            return {"ok": True}
        except Exception as exc:
            logger.exception("变更状态失败")
            return {"ok": False, "error": str(exc)}

    def set_mode(self, role_id, mode):
        if mode not in Mode.ALL:
            return {"ok": False, "error": "非法模式"}
        try:
            role_id = int(role_id)
            row = self._db.fetch_one(
                "SELECT is_group, server FROM roles WHERE id=?", (role_id,)
            )
            if not row:
                return {"ok": False, "error": "角色不存在"}
            is_group, server = bool(row[0]), (row[1] or "")
            # 已购模式仅限会员服角色，且必须走会员服页面（change_vip_mode）写入有效期。
            if mode == Mode.PURCHASED and (is_group or server != VIP_SERVER_NAME):
                return {"ok": False, "error": "已购模式仅适用于会员服角色，请在「会员服角色」页面操作"}
            now = self._now_str()
            if mode == Mode.NORMAL:
                status, start_time = Status.NONE, None
            elif mode in legacy.REGRESSION_MODES:
                status, start_time = Status.OFFLINE, now
            elif mode == Mode.BANNED:
                status, start_time = Status.BANNED, None
            elif mode == Mode.SPROUT:
                status, start_time = Status.SPROUT, now
            else:
                status, start_time = Status.NONE, None
            self._db.execute(
                "UPDATE roles SET mode=?, status=?, start_time=? WHERE id=?",
                (mode, status, start_time, role_id),
            )
            if is_group:
                self._db.execute(
                    "UPDATE roles SET mode=?, status=?, start_time=? WHERE parent_group_id=?",
                    (mode, status, start_time, role_id),
                )
            return {"ok": True}
        except Exception as exc:
            logger.exception("修改模式失败")
            return {"ok": False, "error": str(exc)}

    # ---------------- 导入在线角色（HTML 版，替代旧版 ImportWindowsDialog） ----------------
    def import_enum_windows(self):
        """枚举含「明日之后」的可见顶层窗口（排除自身进程与工具窗口）。"""
        if not getattr(legacy, "WIN32_AVAILABLE", False):
            return {"ok": False, "error": "在线导入需要 Windows 系统并安装 pywin32 库"}
        try:
            import win32gui
            import win32process
            import win32con
            current_pid = os.getpid()
            windows = []

            def _cb(hwnd, _):
                if not win32gui.IsWindowVisible(hwnd):
                    return
                if win32gui.GetWindowTextLength(hwnd) == 0:
                    return
                title = win32gui.GetWindowText(hwnd)
                if ".crdownload" in title.lower():
                    return
                _, pid = win32process.GetWindowThreadProcessId(hwnd)
                if pid == current_pid:
                    return
                ex_style = win32gui.GetWindowLong(hwnd, win32con.GWL_EXSTYLE)
                if ex_style & win32con.WS_EX_TOOLWINDOW:
                    return
                if "明日之后" in title:
                    windows.append({"hwnd": int(hwnd), "title": title})

            win32gui.EnumWindows(_cb, None)
            windows.sort(key=lambda w: w["title"])
            return {"ok": True, "windows": windows}
        except Exception as exc:
            logger.exception("枚举窗口失败")
            return {"ok": False, "error": str(exc)}

    def import_list_override_roles(self, server, exclude_name=""):
        """覆盖模式：列出指定服务器下可被覆盖的目标角色。"""
        try:
            rows = self._db.fetch_all(
                "SELECT id, original_name, parent_group_id FROM roles "
                "WHERE server=? AND is_group=0",
                (server,),
            )
            items = []
            for rid, name, parent_gid in rows:
                if exclude_name and name == exclude_name:
                    continue
                display = name or ""
                if parent_gid:
                    g = self._db.fetch_one(
                        "SELECT original_name FROM roles WHERE id=?", (parent_gid,)
                    )
                    gname = (g[0] if g and g[0] else "")
                    display = "%s (组: %s)" % (name, gname) if gname else "%s (组内)" % name
                items.append({"id": rid, "name": name or "", "display": display})
            return {"ok": True, "roles": items}
        except Exception as exc:
            logger.exception("获取覆盖目标角色失败")
            return {"ok": False, "error": str(exc)}

    def import_list_groups(self):
        rows = self._db.fetch_all(
            "SELECT id, name FROM roles WHERE is_group=1 ORDER BY name"
        )
        return {"ok": True, "groups": [{"id": r[0], "name": r[1]} for r in rows]}

    def import_create_group(self, name):
        name = (name or "").strip()
        if not name:
            return {"ok": False, "error": "组名不能为空"}
        try:
            if self._db.fetch_one(
                "SELECT id FROM roles WHERE name=? AND is_group=1", (name,)
            ):
                return {"ok": False, "error": "组「%s」已存在" % name}
            data = {
                "name": name, "mode": Mode.NORMAL, "status": Status.NONE,
                "start_time": None, "is_group": 1, "parent_group_id": 0,
                "trade_banned": 0, "sprout_used": 0, "trade_banned_time": None,
                "gold": 0, "weekly_score": 0, "server": "", "original_name": name,
                "weekly_limit": 600,
            }
            new_id = self._db.insert_or_update_role(data)
            return {"ok": True, "id": new_id, "name": name}
        except Exception as exc:
            logger.exception("创建组失败")
            return {"ok": False, "error": str(exc)}

    def import_parse_title(self, title):
        """解析窗口标题为 {role, server, scene}，供前端覆盖/校验使用。"""
        role, server, scene = legacy.parse_game_window_title(title or "")
        return {"ok": True, "role": role or "", "server": server or "",
                "scene": scene or ""}

    def import_do(self, params):
        """执行导入：覆盖 / 加组 / 普通添加 / 萌芽计划。

        params: {hwnds:[int], titles:{hwnd:title}, overwrite:bool, add_to_group:bool,
                 as_sprout:bool, target_role_id:int, group_id:int, overwrite_existing:bool}
        返回 {ok, success:[name], fail:[{name,error}], message}；
        若普通添加遇到已存在角色且未确认覆盖，返回 {ok:False, need_confirm:[name]}。
        """
        try:
            params = params or {}
            hwnds = [int(h) for h in (params.get("hwnds") or [])]
            titles = params.get("titles") or {}
            overwrite = bool(params.get("overwrite"))
            add_to_group = bool(params.get("add_to_group"))
            as_sprout = bool(params.get("as_sprout"))

            parsed = []
            for hwnd in hwnds:
                title = titles.get(str(hwnd)) or titles.get(hwnd)
                if not title:
                    continue
                role, server, _scene = legacy.parse_game_window_title(title)
                if not role:
                    return {"ok": False, "error": "窗口「%s」的角色信息无法解析" % title}
                parsed.append((role, server))
            if not parsed:
                return {"ok": False, "error": "没有可用的角色信息，请检查窗口标题"}

            vip_roles = [(r, s) for r, s in parsed if self._db.is_vip_server(s)]

            # ---------- 覆盖模式 ----------
            if overwrite:
                if len(parsed) != 1:
                    return {"ok": False, "error": "覆盖模式只能选择一个窗口"}
                role_name, server = parsed[0]
                target_id = params.get("target_role_id")
                if not target_id:
                    return {"ok": False, "error": "请选择要覆盖的目标角色"}
                target_id = int(target_id)
                target_info = self._db.fetch_one(
                    "SELECT id, parent_group_id FROM roles WHERE id=?", (target_id,)
                )
                if not target_info:
                    return {"ok": False, "error": "目标角色不存在"}
                _, target_parent_group_id = target_info
                self._db.execute(
                    "UPDATE roles SET name=?, mode=?, status=?, start_time=?, is_group=?, "
                    "parent_group_id=?, trade_banned=?, sprout_used=?, trade_banned_time=?, "
                    "gold=?, weekly_score=?, server=?, original_name=?, weekly_limit=? WHERE id=?",
                    ("%s(%s)" % (role_name, server), Mode.NORMAL, Status.NONE, None,
                     0, target_parent_group_id, 0, 0, None, 0, 0, server, role_name, 600,
                     target_id),
                )
                return {"ok": True, "success": [role_name], "fail": [],
                        "message": "角色「%s」已覆盖" % role_name}

            # ---------- 加组 / 普通添加 ----------
            if vip_roles and as_sprout:
                return {"ok": False, "error": "会员甄选服角色不能使用萌芽计划"}

            group_id = group_name = group_mode = None
            group_status = group_start = None
            if add_to_group:
                group_id = params.get("group_id")
                if not group_id:
                    return {"ok": False, "error": "请选择或创建一个组"}
                group_id = int(group_id)
                ginfo = self._db.fetch_one(
                    "SELECT name, mode, status, start_time FROM roles "
                    "WHERE id=? AND is_group=1", (group_id,),
                )
                if not ginfo:
                    return {"ok": False, "error": "目标组不存在"}
                group_name, group_mode, group_status, group_start = ginfo
                if vip_roles and group_mode not in legacy.VIP_ALLOWED_MODES:
                    return {"ok": False,
                            "error": "目标组模式为「%s」，会员甄选服角色不能加入该组" % group_mode}

            now = datetime.datetime.now()
            success_list, fail_list = [], []
            need_confirm = []
            for role_name, server in parsed:
                is_vip = self._db.is_vip_server(server)
                if is_vip:
                    final_mode, final_status, final_start, final_sprout = (
                        Mode.NORMAL, Status.NONE, None, 0)
                elif add_to_group:
                    final_mode, final_status, final_start = (
                        group_mode, group_status, group_start)
                    final_sprout = 0
                    if as_sprout:
                        final_mode, final_status = Mode.SPROUT, Status.SPROUT
                        final_start = now.strftime("%Y-%m-%d %H:%M:%S")
                        final_sprout = 1
                else:
                    final_mode, final_status, final_start, final_sprout = (
                        Mode.NORMAL, Status.NONE, None, 0)
                    if as_sprout:
                        final_mode, final_status = Mode.SPROUT, Status.SPROUT
                        final_start = now.strftime("%Y-%m-%d %H:%M:%S")
                        final_sprout = 1

                existing = self._db.get_role_by_original_server(role_name, server)
                if existing:
                    # 普通添加（非加组）遇到已存在角色：先请求用户确认是否覆盖，
                    # 与旧版逐个 askyesno 的语义保持一致，但合并为一次确认。
                    if not add_to_group and not params.get("overwrite_existing"):
                        need_confirm.append(role_name)
                        continue
                    role_id = existing[0]
                    if is_vip and final_mode not in legacy.VIP_ALLOWED_MODES:
                        fail_list.append({"name": role_name,
                                          "error": "VIP角色只能设为正常或封号模式"})
                        continue
                    try:
                        self._db.execute(
                            "UPDATE roles SET mode=?, status=?, start_time=?, "
                            "parent_group_id=?, sprout_used=? WHERE id=?",
                            (final_mode, final_status, final_start,
                             group_id if add_to_group else 0, final_sprout, role_id),
                        )
                        success_list.append(role_name)
                    except Exception as exc:
                        fail_list.append({"name": role_name, "error": str(exc)})
                else:
                    data = {
                        "name": "%s(%s)" % (role_name, server),
                        "mode": final_mode, "status": final_status,
                        "start_time": final_start, "is_group": 0,
                        "parent_group_id": group_id if add_to_group else 0,
                        "trade_banned": 0, "sprout_used": final_sprout,
                        "trade_banned_time": None, "gold": 0, "weekly_score": 0,
                        "server": server, "original_name": role_name,
                        "weekly_limit": 600,
                        "vip_expire": (now + datetime.timedelta(days=5)).strftime(
                            "%Y-%m-%d %H:%M:%S") if is_vip else None,
                    }
                    try:
                        self._db.insert_or_update_role(data)
                        success_list.append(role_name)
                    except Exception as exc:
                        fail_list.append({"name": role_name, "error": str(exc)})

            if need_confirm and not success_list and not fail_list:
                return {"ok": False, "need_confirm": need_confirm}

            msg = "成功添加 %d 个角色" % len(success_list)
            if add_to_group and group_name:
                msg += "到组「%s」" % group_name
            if as_sprout:
                msg += "（萌芽计划模式）"
            if vip_roles:
                msg += "（VIP角色已设为正常模式）"
            return {"ok": True, "success": success_list, "fail": fail_list,
                    "message": msg, "need_confirm": need_confirm}
        except Exception as exc:
            logger.exception("导入在线角色失败")
            return {"ok": False, "error": str(exc)}

    def update_field(self, role_id, field, value):
        # 与 1.0.0.9.81 保持一致：金条只读，庄园等级可改
        allowed = {
            "weekly_score": int, "weekly_limit": int,
            "manor_level": int, "remark": str, "server": str,
        }
        if field not in allowed:
            return {"ok": False, "error": "不允许修改该字段"}
        try:
            if allowed[field] is int:
                value = int(value or 0)
            else:
                value = str(value or "").strip()
            self._db.execute(
                "UPDATE roles SET %s=? WHERE id=?" % field, (value, int(role_id))
            )
            return {"ok": True}
        except Exception as exc:
            logger.exception("修改字段失败")
            return {"ok": False, "error": str(exc)}

    def list_account_roles(self, scope="role"):
        """一键备注列表：scope=role 为普通角色+分组，vip 为会员服角色+分组。"""
        try:
            if scope == "vip":
                rows = self._db.fetch_all(
                    """
                    SELECT id, name, original_name, server, account, password, channel, is_group
                    FROM roles
                    WHERE (is_group = 0 AND server = ?)
                       OR (is_group = 1 AND (
                            server = ?
                            OR (
                                EXISTS (SELECT 1 FROM roles AS child
                                        WHERE child.parent_group_id = roles.id
                                          AND child.is_group = 0 AND child.server = ?)
                                AND NOT EXISTS (SELECT 1 FROM roles AS child
                                        WHERE child.parent_group_id = roles.id
                                          AND child.is_group = 0 AND child.server != ?)
                            )
                       ))
                    ORDER BY is_group DESC, name
                    """,
                    (VIP_SERVER_NAME, VIP_SERVER_NAME, VIP_SERVER_NAME, VIP_SERVER_NAME),
                )
            else:
                rows = self._db.fetch_all(
                    """
                    SELECT id, name, original_name, server, account, password, channel, is_group
                    FROM roles
                    WHERE (is_group = 0 AND server != ?)
                       OR (is_group = 1 AND COALESCE(server, '') != ?
                           AND NOT (
                               EXISTS (SELECT 1 FROM roles AS child
                                       WHERE child.parent_group_id = roles.id
                                         AND child.is_group = 0 AND child.server = ?)
                               AND NOT EXISTS (SELECT 1 FROM roles AS child
                                       WHERE child.parent_group_id = roles.id
                                         AND child.is_group = 0 AND child.server != ?)
                           ))
                    ORDER BY is_group DESC, name
                    """,
                    (VIP_SERVER_NAME, VIP_SERVER_NAME, VIP_SERVER_NAME, VIP_SERVER_NAME),
                )
            roles = [
                {
                    "id": role_id,
                    "name": self._display_name(name, original_name),
                    "server": server or "",
                    "account": account or "",
                    "password": password or "",
                    "channel": channel or "",
                    "is_group": bool(is_group),
                }
                for (role_id, name, original_name, server, account, password, channel, is_group) in rows
            ]
            return {"ok": True, "roles": roles}
        except Exception as exc:
            logger.exception("读取账号列表失败")
            return {"ok": False, "error": str(exc)}

    def get_role_detail(self, role_id):
        """「更多」窗口使用的角色详情（含账号、密码、合区等）。"""
        try:
            row = self._db.fetch_one(
                "SELECT id, name, original_name, mode, status, is_group, server, "
                "account, password, gold, weekly_score, weekly_limit, remark, trade_banned "
                "FROM roles WHERE id=?",
                (int(role_id),),
            )
            if not row:
                return {"ok": False, "error": "角色不存在"}
            (rid, name, original_name, mode, status, is_group, server,
             account, password, gold, weekly_score, weekly_limit, remark,
             trade_banned) = row
            is_group = bool(is_group)

            if is_group:
                member_rows = self._db.fetch_all(
                    "SELECT server, account FROM roles WHERE parent_group_id=? AND is_group=0",
                    (rid,),
                )
                if not account:
                    member_accounts = [str(r[1] or "") for r in member_rows]
                    if member_accounts and len(set(member_accounts)) == 1:
                        account = member_accounts[0]
                servers = sorted({str(r[0] or "") for r in member_rows if r[0]})
                group_names = sorted({
                    g for g in (self._db.get_group_for_server(s) for s in servers) if g
                })
                server_text = "、".join(servers) or "-"
                group_text = "、".join(group_names) or "-"
                member_count = len(member_rows)
                gold_val = self._group_total_gold(rid)
                weekly_val = self._group_avg_score(rid)
            else:
                server_text = server or "-"
                group_text = self._db.get_group_for_server(server) or "-"
                member_count = 0
                gold_val = int(gold or 0)
                weekly_val = int(weekly_score or 0)

            return {
                "ok": True,
                "role": {
                    "id": rid,
                    "name": self._display_name(name, original_name),
                    "is_group": is_group,
                    "account": account or "",
                    "password": password or "",
                    "server": server_text,
                    "server_group": group_text,
                    "status": status,
                    "remaining": self._remaining(rid, status),
                    "gold": gold_val,
                    "weekly": weekly_val,
                    "weekly_limit": int(weekly_limit or 600),
                    "remark": remark or "",
                    "trade_banned": bool(trade_banned),
                    "member_count": member_count,
                },
            }
        except Exception as exc:
            logger.exception("读取角色详情失败")
            return {"ok": False, "error": str(exc)}

    def set_role_accounts(self, ids, account):
        """一键为选中的角色写入账号（空值表示清除）。"""
        try:
            id_list = [int(i) for i in (ids or [])]
            if not id_list:
                return {"ok": False, "error": "没有选中角色"}
            account = str(account or "").strip()
            placeholders = ",".join("?" for _ in id_list)
            self._db.execute(
                "UPDATE roles SET account=? WHERE id IN (%s)" % placeholders,
                [account] + id_list,
            )
            return {"ok": True, "count": len(id_list), "account": account}
        except Exception as exc:
            logger.exception("批量备注账号失败")
            return {"ok": False, "error": str(exc)}

    def set_role_passwords(self, ids, password):
        """一键为选中的角色写入密码（空值表示清除）。"""
        try:
            id_list = [int(i) for i in (ids or [])]
            if not id_list:
                return {"ok": False, "error": "没有选中角色"}
            password = str(password or "").strip()
            placeholders = ",".join("?" for _ in id_list)
            self._db.execute(
                "UPDATE roles SET password=? WHERE id IN (%s)" % placeholders,
                [password] + id_list,
            )
            return {"ok": True, "count": len(id_list), "password": password}
        except Exception as exc:
            logger.exception("批量备注密码失败")
            return {"ok": False, "error": str(exc)}

    def set_role_channels(self, ids, channel):
        """一键为选中的角色写入渠道（空值表示清除）。"""
        try:
            id_list = [int(i) for i in (ids or [])]
            if not id_list:
                return {"ok": False, "error": "没有选中角色"}
            channel = str(channel or "").strip()
            placeholders = ",".join("?" for _ in id_list)
            self._db.execute(
                "UPDATE roles SET channel=? WHERE id IN (%s)" % placeholders,
                [channel] + id_list,
            )
            return {"ok": True, "count": len(id_list), "channel": channel}
        except Exception as exc:
            logger.exception("批量备注渠道失败")
            return {"ok": False, "error": str(exc)}

    # ---------------- 会员服角色操作 ----------------
    @staticmethod
    def _vip_package_days(package):
        return {0: 30, 1: 90, 2: 180}.get(int(package or 0), 30)

    @staticmethod
    def _parse_dt(value):
        if not value:
            return None
        try:
            return datetime.datetime.strptime(str(value), "%Y-%m-%d %H:%M:%S")
        except Exception:
            try:
                return datetime.datetime.fromisoformat(str(value))
            except Exception:
                return None

    def change_vip_mode(self, role_id, mode_display, package=0, purchased_days=1, delete_days=15):
        """与 1.0.0.9.81 会员管理窗口的“变更状态”逻辑一致（单角色）。"""
        try:
            role_id = int(role_id)
            now = datetime.datetime.now()
            now_str = now.strftime("%Y-%m-%d %H:%M:%S")
            mode_display = (mode_display or "").strip()
            package = int(package or 0)

            if mode_display == "未购":
                self._db.execute(
                    "UPDATE roles SET mode=?, status=?, vip_expire=NULL, vip_package=NULL, "
                    "delete_start_time=NULL, delete_days=NULL, delete_completed=NULL, start_time=NULL WHERE id=?",
                    (Mode.NORMAL, Status.NONE, role_id),
                )
            elif mode_display == "已购":
                total_days = self._vip_package_days(package)
                purchased = max(0, int(purchased_days or 0))
                if purchased >= total_days:
                    return {"ok": False, "error": "已购天数必须小于套餐总天数"}
                new_expire = (now + datetime.timedelta(days=total_days - purchased)).strftime("%Y-%m-%d %H:%M:%S")
                self._db.execute(
                    "UPDATE roles SET mode=?, status=?, vip_package=?, vip_expire=?, "
                    "delete_start_time=NULL, delete_days=NULL, delete_completed=NULL, start_time=? WHERE id=?",
                    (Mode.PURCHASED, Status.NONE, package, new_expire, now_str, role_id),
                )
            elif mode_display == "封号":
                self._db.execute(
                    "UPDATE roles SET mode=?, status=?, vip_expire=NULL, vip_package=NULL, "
                    "delete_start_time=NULL, delete_days=NULL, delete_completed=NULL, start_time=NULL WHERE id=?",
                    (Mode.BANNED, Status.BANNED, role_id),
                )
            elif mode_display == "删号":
                days = max(1, int(delete_days or 15))
                self._db.execute(
                    "UPDATE roles SET mode=?, status=?, delete_start_time=?, delete_days=?, delete_completed=0, "
                    "vip_expire=NULL, vip_package=NULL, start_time=NULL WHERE id=?",
                    (Mode.NORMAL, Status.NONE, now_str, days, role_id),
                )
            else:
                return {"ok": False, "error": "未知的模式"}
            return {"ok": True}
        except Exception as exc:
            logger.exception("变更会员模式失败")
            return {"ok": False, "error": str(exc)}

    def renew_vip(self, role_id, package=0):
        try:
            role_id = int(role_id)
            total_days = self._vip_package_days(package)
            row = self._db.fetch_one("SELECT vip_expire, mode FROM roles WHERE id=?", (role_id,))
            if not row:
                return {"ok": False, "error": "角色不存在"}
            vip_expire, mode = row
            if mode != Mode.PURCHASED:
                return {"ok": False, "error": "只有已购角色才能续费"}
            base = self._parse_dt(vip_expire) or datetime.datetime.now()
            if base < datetime.datetime.now():
                base = datetime.datetime.now()
            new_expire = (base + datetime.timedelta(days=total_days)).strftime("%Y-%m-%d %H:%M:%S")
            self._db.execute(
                "UPDATE roles SET vip_expire=?, vip_package=? WHERE id=?",
                (new_expire, package, role_id),
            )
            return {"ok": True, "expire": new_expire}
        except Exception as exc:
            logger.exception("会员续费失败")
            return {"ok": False, "error": str(exc)}

    def update_vip_counter(self, role_id, field, value):
        allowed = {
            "daily": "daily_completed",
            "raid": "weekly_raid_completed",
            "alliance": "alliance_completed",
            "iron": "iron_hand_completed",
        }
        if field not in allowed:
            return {"ok": False, "error": "不允许修改该字段"}
        try:
            value = max(0, int(value or 0))
            self._db.execute(
                "UPDATE roles SET %s=? WHERE id=?" % allowed[field], (value, int(role_id))
            )
            return {"ok": True}
        except Exception as exc:
            logger.exception("修改副本情况失败")
            return {"ok": False, "error": str(exc)}

    def rename_role(self, role_id, new_name):
        new_name = (new_name or "").strip()
        if not new_name:
            return {"ok": False, "error": "名称不能为空"}
        try:
            self._db.execute(
                "UPDATE roles SET name=?, original_name=? WHERE id=?",
                (new_name, new_name, int(role_id)),
            )
            return {"ok": True}
        except Exception as exc:
            logger.exception("重命名失败")
            return {"ok": False, "error": str(exc)}

    def delete_roles(self, ids):
        try:
            id_list = [int(i) for i in (ids or [])]
            if not id_list:
                return {"ok": False, "error": "没有选中角色"}
            for role_id in id_list:
                self._db.execute(
                    "DELETE FROM gold_history WHERE role_id IN "
                    "(SELECT id FROM roles WHERE id=? OR parent_group_id=?)",
                    (role_id, role_id),
                )
                try:
                    self._db.execute(
                        "DELETE FROM trade_items WHERE role_id IN "
                        "(SELECT id FROM roles WHERE id=? OR parent_group_id=?)",
                        (role_id, role_id),
                    )
                    self._db.execute(
                        "DELETE FROM trade_selected_roles WHERE role_id IN "
                        "(SELECT id FROM roles WHERE id=? OR parent_group_id=?)",
                        (role_id, role_id),
                    )
                except Exception:
                    pass
                self._db.execute(
                    "DELETE FROM roles WHERE id=? OR parent_group_id=?", (role_id, role_id)
                )
            return {"ok": True, "count": len(id_list)}
        except Exception as exc:
            logger.exception("删除失败")
            return {"ok": False, "error": str(exc)}

    def toggle_trade_ban(self, role_id):
        try:
            role_id = int(role_id)
            row = self._db.fetch_one(
                "SELECT trade_banned FROM roles WHERE id=?", (role_id,)
            )
            if not row:
                return {"ok": False, "error": "角色不存在"}
            new_val = 0 if row[0] else 1
            if new_val:
                self._db.execute(
                    "UPDATE roles SET trade_banned=1, trade_banned_time=? WHERE id=?",
                    (self._now_str(), role_id),
                )
            else:
                self._db.execute(
                    "UPDATE roles SET trade_banned=0, trade_banned_time=NULL WHERE id=?",
                    (role_id,),
                )
            return {"ok": True, "value": bool(new_val)}
        except Exception as exc:
            logger.exception("切换封交易失败")
            return {"ok": False, "error": str(exc)}

    def toggle_weekly(self, role_id, row_type):
        field_map = {
            "weekly_raid": "weekly_raid_completed",
            "weekly_alliance": "alliance_completed",
            "weekly_iron": "iron_hand_completed",
        }
        field = field_map.get(row_type)
        if not field:
            return {"ok": False, "error": "未知周常类型"}
        try:
            role_id = int(role_id)
            row = self._db.fetch_one("SELECT %s FROM roles WHERE id=?" % field, (role_id,))
            if not row:
                return {"ok": False, "error": "角色不存在"}
            new_val = 0 if row[0] else 1
            self._db.execute(
                "UPDATE roles SET %s=? WHERE id=?" % field, (new_val, role_id)
            )
            return {"ok": True, "value": bool(new_val)}
        except Exception as exc:
            logger.exception("切换周常失败")
            return {"ok": False, "error": str(exc)}

    def _clear_weekly_data(self):
        """仅清空周积分与周常状态（不触碰 last_reset，供自动/手动共用底层的清空动作）。"""
        self._db.execute("UPDATE roles SET weekly_score=0")
        self._db.execute(
            "UPDATE roles SET weekly_raid_completed=0, alliance_completed=0, iron_hand_completed=0"
        )

    def reset_weekly(self):
        """清空所有角色的周积分与周常状态（不弹确认框，由前端确认）。手动按钮逻辑保持不变。"""
        try:
            # 直接清空周积分。不能调用 reset_weekly_scores()：它带“距上次重置满 7 天”的
            # 条件判断，手动清空时通常未满 7 天会被跳过，导致周积分清不掉。
            db_path = getattr(self._db, "db_name", "?")
            before = self._db.fetch_one("SELECT COUNT(*) FROM roles") or (0,)
            self._clear_weekly_data()
            left = self._db.fetch_one(
                "SELECT COUNT(*) FROM roles WHERE COALESCE(weekly_score,0)<>0 "
                "OR COALESCE(weekly_raid_completed,0)<>0 OR COALESCE(alliance_completed,0)<>0 "
                "OR COALESCE(iron_hand_completed,0)<>0"
            ) or (0,)
            logger.info(
                "清空周常：数据库=%s 角色总数=%s 清空后仍未清零=%s", db_path, before[0], left[0]
            )
            try:
                self._db.execute(
                    "UPDATE last_reset SET last_reset_time=? WHERE id=1", (self._now_str(),)
                )
            except Exception:
                logger.exception("刷新周重置时间失败")
            return {"ok": True, "total": before[0], "remaining": left[0], "db": db_path}
        except Exception as exc:
            logger.exception("清空周常失败")
            return {"ok": False, "error": str(exc)}

    # ---------------- 每周日凌晨三点自动清空周常 ----------------
    def start_weekly_auto_reset(self):
        """启动后台线程：每周日 03:00 自动清空周常与周积分（不影响手动按钮）。"""
        threading.Thread(target=self._weekly_auto_loop, daemon=True).start()

    @staticmethod
    def _next_sunday_3am(now=None):
        """返回严格晚于 now 的下一个“周日 03:00”（now 默认当前时间）。"""
        now = now or datetime.datetime.now()
        days_ahead = (6 - now.weekday()) % 7  # 到本周日的天数（周日=0）
        candidate = (now + datetime.timedelta(days=days_ahead)).replace(
            hour=3, minute=0, second=0, microsecond=0
        )
        if candidate <= now:
            candidate += datetime.timedelta(days=7)
        return candidate

    def _weekly_auto_loop(self):
        """运行期调度：只在程序运行期间“跨过周日 03:00”时才清空，启动不补清历史。"""
        next_run = self._next_sunday_3am()
        logger.info("下次自动清空周常时间: %s",
                    next_run.strftime("%Y-%m-%d %H:%M:%S"))
        while True:
            time.sleep(30)
            try:
                now = datetime.datetime.now()
                if now < next_run:
                    continue
                self._clear_weekly_data()
                logger.info("已自动清空周常与周积分（每周日 03:00）")
                # 推进到下一个周日 03:00，避免同一周期重复触发
                next_run = self._next_sunday_3am(now)
            except Exception:
                # 清空失败：10 分钟后再重试，避免每 30 秒刷屏；不影响启动。
                logger.exception("自动清空周常失败，将于稍后重试")
                next_run = datetime.datetime.now() + datetime.timedelta(minutes=10)

    # ---------------- 项目窗口布局（HTML 版） ----------------
    def _game_windows(self):
        gw = getattr(legacy, "gw", None)
        if gw is None:
            return []
        try:
            return [w for w in gw.getAllWindows()
                    if w.title and "明日之后" in w.title and w.visible]
        except Exception:
            return []

    @staticmethod
    def _screen_workarea():
        try:
            import ctypes
            from ctypes import wintypes
            rect = wintypes.RECT()
            ctypes.windll.user32.SystemParametersInfoW(0x30, 0, ctypes.byref(rect), 0)
            if rect.right > rect.left and rect.bottom > rect.top:
                return rect.left, rect.top, rect.right, rect.bottom
        except Exception:
            pass
        try:
            import ctypes
            u = ctypes.windll.user32
            return 0, 0, u.GetSystemMetrics(0), u.GetSystemMetrics(1)
        except Exception:
            return 0, 0, 1920, 1080

    @staticmethod
    def _window_normal_rect(hwnd):
        """读取窗口「正常状态」的区域。

        最小化的窗口 GetWindowRect 返回的是 (-32000,-32000,160,28) 这种
        任务栏缩略尺寸，不能当真实尺寸用；必须读 GetWindowPlacement 的
        rcNormalPosition。
        """
        if not hwnd:
            return None
        try:
            import ctypes
            from ctypes import wintypes

            class _WINDOWPLACEMENT(ctypes.Structure):
                _fields_ = [
                    ("length", wintypes.UINT),
                    ("flags", wintypes.UINT),
                    ("showCmd", wintypes.UINT),
                    ("ptMinPosition", wintypes.POINT),
                    ("ptMaxPosition", wintypes.POINT),
                    ("rcNormalPosition", wintypes.RECT),
                ]

            wp = _WINDOWPLACEMENT()
            wp.length = ctypes.sizeof(_WINDOWPLACEMENT)
            if not ctypes.windll.user32.GetWindowPlacement(hwnd, ctypes.byref(wp)):
                return None
            r = wp.rcNormalPosition
            w, h = r.right - r.left, r.bottom - r.top
            if w <= 0 or h <= 0:
                return None
            return r.left, r.top, w, h
        except Exception:
            return None

    @staticmethod
    def _is_window_elevated(hwnd):
        """窗口所属进程是否以管理员（高完整性）权限运行。
        高完整性窗口受 UIPI 保护，低权限进程无法移动/调整它。"""
        if not hwnd:
            return None
        try:
            import ctypes
            from ctypes import wintypes

            pid = wintypes.DWORD()
            ctypes.windll.user32.GetWindowThreadProcessId(hwnd, ctypes.byref(pid))
            PROCESS_QUERY_LIMITED_INFORMATION = 0x1000
            TOKEN_QUERY = 0x0008
            h = ctypes.windll.kernel32.OpenProcess(
                PROCESS_QUERY_LIMITED_INFORMATION, False, pid.value)
            if not h:
                return None
            try:
                tok = wintypes.HANDLE()
                if not ctypes.windll.advapi32.OpenProcessToken(
                        h, TOKEN_QUERY, ctypes.byref(tok)):
                    return None
                try:
                    class _TOKEN_ELEVATION(ctypes.Structure):
                        _fields_ = [("TokenIsElevated", wintypes.DWORD)]

                    te = _TOKEN_ELEVATION()
                    ret = wintypes.DWORD()
                    ok = ctypes.windll.advapi32.GetTokenInformation(
                        tok, 20, ctypes.byref(te), ctypes.sizeof(te), ctypes.byref(ret))
                    return bool(te.TokenIsElevated) if ok else None
                finally:
                    ctypes.windll.kernel32.CloseHandle(tok)
            finally:
                ctypes.windll.kernel32.CloseHandle(h)
        except Exception:
            return None

    @staticmethod
    def _is_access_denied(exc):
        try:
            if getattr(exc, "winerror", None) == 5:
                return True
            return bool(exc.args) and exc.args[0] == 5
        except Exception:
            return False

    def _restore_window(self, win, timeout=2.5):
        """把最小化的游戏窗口真正还原出来。

        明日之后的引擎窗口（G66Win32Window）忽略 ShowWindow(SW_RESTORE)，
        只有 WM_SYSCOMMAND/SC_RESTORE 系统消息能让它还原。
        返回 True 表示窗口当前不是最小化状态。
        """
        hwnd = getattr(win, "_hWnd", 0)
        if not hwnd or not getattr(legacy, "WIN32_AVAILABLE", False):
            return False
        win32gui = legacy.win32gui
        win32con = legacy.win32con
        try:
            if not win32gui.IsIconic(hwnd):
                return True
            win32gui.PostMessage(hwnd, win32con.WM_SYSCOMMAND, win32con.SC_RESTORE, 0)
            deadline = time.time() + timeout
            while time.time() < deadline:
                if not win32gui.IsIconic(hwnd):
                    time.sleep(0.15)  # 等引擎完成还原后的布局
                    return True
                time.sleep(0.1)
            # 兜底：同步发送一次（PostMessage 偶尔在后台线程来不及处理）
            try:
                win32gui.SendMessage(hwnd, win32con.WM_SYSCOMMAND, win32con.SC_RESTORE, 0)
            except Exception:
                pass
            deadline = time.time() + 1.0
            while time.time() < deadline:
                if not win32gui.IsIconic(hwnd):
                    time.sleep(0.15)
                    return True
                time.sleep(0.1)
            logger.warning("恢复窗口失败（仍处于最小化）: %s", getattr(win, "title", "?"))
        except Exception:
            logger.exception("恢复窗口异常: %s", getattr(win, "title", "?"))
        return False

    @staticmethod
    def _rect_matches(hwnd, x, y, width, height, tol=12):
        try:
            left, top, right, bottom = legacy.win32gui.GetWindowRect(hwnd)
        except Exception:
            return False
        return (abs(left - x) <= tol and abs(top - y) <= tol
                and abs((right - left) - width) <= tol * 2
                and abs((bottom - top) - height) <= tol * 2)

    def _move_window(self, win, x, y, width, height):
        """移动并调整窗口位置/尺寸。

        关键：最小化的窗口上 SetWindowPos 会直接失败（返回 0），必须先
        还原再移动——否则就会出现「已应用方案，恢复 0/N 个窗口」。
        """
        try:
            x, y, width, height = int(x), int(y), int(width), int(height)
        except Exception:
            return False
        if width <= 0 or height <= 0:
            return False
        hwnd = getattr(win, "_hWnd", 0)
        if not hwnd or not getattr(legacy, "WIN32_AVAILABLE", False):
            # 无 win32 时退回 pygetwindow（对普通窗口有效）
            try:
                if getattr(win, "isMinimized", False):
                    win.restore()
                win.moveTo(x, y)
                win.resizeTo(width, height)
                return True
            except Exception:
                return False
        # 游戏以管理员权限运行时，普通权限进程会被 UIPI 拒绝（错误码 5）
        if not _is_admin() and self._is_window_elevated(hwnd):
            self._move_denied = True
            logger.warning("窗口以管理员权限运行，当前进程权限不足，无法调整: %s",
                           getattr(win, "title", "?"))
            return False
        if not self._restore_window(win):
            return False

        win32gui = legacy.win32gui
        win32con = legacy.win32con
        # 常规设置，失败或未生效时重试几次（引擎还原后布局可能略有延迟）
        for _ in range(3):
            try:
                win32gui.SetWindowPos(hwnd, None, x, y, width, height,
                                      win32con.SWP_NOZORDER | win32con.SWP_NOACTIVATE)
            except Exception as e:
                if self._is_access_denied(e):
                    self._move_denied = True
                    logger.warning("SetWindowPos 被拒绝（权限不足）: %s",
                                   getattr(win, "title", "?"))
                    return False
            if self._rect_matches(hwnd, x, y, width, height):
                return True
            time.sleep(0.15)
        # 兜底：放开窗口尺寸限制后再设置一次
        try:
            style = win32gui.GetWindowLong(hwnd, win32con.GWL_STYLE)
            style |= win32con.WS_THICKFRAME
            style &= ~win32con.WS_MAXIMIZEBOX
            style &= ~win32con.WS_MINIMIZEBOX
            win32gui.SetWindowLong(hwnd, win32con.GWL_STYLE, style)
            win32gui.SetWindowPos(hwnd, None, x, y, width, height,
                                  win32con.SWP_NOZORDER | win32con.SWP_NOACTIVATE
                                  | win32con.SWP_FRAMECHANGED)
            time.sleep(0.1)
            return self._rect_matches(hwnd, x, y, width, height)
        except Exception as e:
            if self._is_access_denied(e):
                self._move_denied = True
            logger.exception("强制调整窗口失败: %s", getattr(win, "title", "?"))
            return False

    def _select_windows(self, indices):
        wins = self._game_windows()
        if not indices:
            return wins, None
        try:
            return [wins[int(i)] for i in indices if 0 <= int(i) < len(wins)], None
        except Exception:
            return [], "窗口索引无效，请刷新列表"

    def _layouts_path(self):
        return getattr(legacy, "CONFIG_PATH", os.path.join(BASE_DIR, "config.json"))

    def _load_window_layouts(self):
        try:
            with open(self._layouts_path(), "r", encoding="utf-8") as f:
                cfg = json.load(f)
            data = cfg.get("window_layouts", {}) if isinstance(cfg, dict) else {}
            return data if isinstance(data, dict) else {}
        except Exception:
            return {}

    def _save_window_layouts(self, layouts):
        path = self._layouts_path()
        cfg = {}
        try:
            with open(path, "r", encoding="utf-8") as f:
                cfg = json.load(f)
            if not isinstance(cfg, dict):
                cfg = {}
        except Exception:
            cfg = {}
        cfg["window_layouts"] = layouts
        try:
            folder = os.path.dirname(path)
            if folder:
                os.makedirs(folder, exist_ok=True)
            with open(path, "w", encoding="utf-8") as f:
                json.dump(cfg, f, indent=2, ensure_ascii=False)
            return True
        except Exception:
            logger.exception("保存窗口布局方案失败")
            return False

    def _page_window_layout(self, params):
        wins = []
        for i, w in enumerate(self._game_windows()):
            try:
                hwnd = getattr(w, "_hWnd", 0)
                minimized = bool(getattr(w, "isMinimized", False))
                rect = self._window_normal_rect(hwnd)
                if minimized and rect:
                    # 最小化时不能展示 (-32000,-32000,160,28)，改展示还原后的真实区域
                    x, y, width, height = rect
                else:
                    x, y = int(w.left), int(w.top)
                    width, height = int(w.width), int(w.height)
                wins.append({
                    "index": i, "title": w.title,
                    "x": x, "y": y, "width": width, "height": height,
                    "minimized": minimized,
                })
            except Exception:
                continue
        layouts = self._load_window_layouts()
        return {
            "windows": wins,
            "available": getattr(legacy, "gw", None) is not None,
            "isAdmin": _is_admin(),
            "layoutNames": sorted(layouts.keys()),
            "layouts": layouts,
            "screen": list(self._screen_workarea()),
        }

    def restart_as_admin(self):
        """以管理员身份重启签到器（调整管理员权限运行的游戏窗口所必需）。"""
        if _is_admin():
            return {"ok": True, "already": True}
        try:
            import ctypes

            if getattr(sys, "frozen", False):
                exe = sys.executable
                args = " ".join('"%s"' % a if " " in a else a for a in sys.argv[1:])
            else:
                exe = sys.executable
                parts = ['"%s"' % sys.argv[0]] + [
                    '"%s"' % a if " " in a else a for a in sys.argv[1:]
                ]
                args = " ".join(parts)
            rc = ctypes.windll.shell32.ShellExecuteW(None, "runas", exe, args, BASE_DIR, 1)
            if rc <= 32:
                return {"ok": False, "error": "提权被取消或失败（代码 %s）" % rc}
        except Exception as e:
            return {"ok": False, "error": str(e)}
        # 先让前端收到返回结果，再退出当前实例
        threading.Timer(0.8, lambda: os._exit(0)).start()
        return {"ok": True}

    def preset_windows(self, indices, preset, rows=2, cols=2):
        sel, err = self._select_windows(indices)
        if err:
            return {"ok": False, "error": err}
        if not sel:
            return {"ok": False, "error": "没有可排列的窗口"}
        self._move_denied = False
        left, top, right, bottom = self._screen_workarea()
        work_w, work_h = right - left, bottom - top
        if preset == "grid":
            rows = max(1, int(rows or 2))
            cols = max(1, int(cols or 2))
            cell_w, cell_h = work_w // cols, work_h // rows
            sel = sel[: rows * cols]
            for idx, win in enumerate(sel):
                r, c = idx // cols, idx % cols
                self._move_window(win, left + c * cell_w, top + r * cell_h, cell_w, cell_h)
        elif preset == "horizontal":
            n = max(1, len(sel))
            w = work_w // n
            for idx, win in enumerate(sel):
                self._move_window(win, left + idx * w, top, w, work_h)
        elif preset == "vertical":
            n = max(1, len(sel))
            h = work_h // n
            for idx, win in enumerate(sel):
                self._move_window(win, left, top + idx * h, work_w, h)
        else:
            return {"ok": False, "error": "未知预设: %s" % preset}
        if self._move_denied:
            return {"ok": False, "needAdmin": True,
                    "error": "游戏窗口以管理员权限运行，签到器权限不足无法调整。请以管理员身份重启签到器。"}
        return {"ok": True, "total": len(sel)}

    def arrange_windows(self, indices, width, height, h_spacing, v_spacing,
                        direction="先水平后垂直"):
        width, height = int(width or 0), int(height or 0)
        h_spacing = max(0, int(h_spacing or 0))
        v_spacing = max(0, int(v_spacing or 0))
        if width <= 0 or height <= 0:
            return {"ok": False, "error": "窗口宽高必须大于 0"}
        sel, err = self._select_windows(indices)
        if err:
            return {"ok": False, "error": err}
        if not sel:
            return {"ok": False, "error": "没有可排列的窗口"}
        self._move_denied = False
        left, top, right, bottom = self._screen_workarea()
        cols = max(1, (right - left + h_spacing) // (width + h_spacing))
        rows = max(1, (bottom - top + v_spacing) // (height + v_spacing))
        max_windows = cols * rows
        trimmed = len(sel) > max_windows
        if trimmed:
            sel = sel[:max_windows]
        success = 0
        for idx, win in enumerate(sel):
            if direction == "先垂直后水平":
                row, col = idx % max(1, rows), idx // max(1, rows)
            else:
                col, row = idx % cols, idx // cols
            x = left + col * (width + h_spacing)
            y = top + row * (height + v_spacing)
            if x + width > right:
                x = right - width
            if y + height > bottom:
                y = bottom - height
            if self._move_window(win, x, y, width, height):
                success += 1
        if success == 0 and self._move_denied:
            return {"ok": False, "needAdmin": True,
                    "error": "游戏窗口以管理员权限运行，签到器权限不足无法调整。请以管理员身份重启签到器。"}
        return {"ok": True, "success": success, "total": len(sel), "trimmed": trimmed}

    def get_window_layouts(self):
        layouts = self._load_window_layouts()
        return {"ok": True, "names": sorted(layouts.keys()), "layouts": layouts}

    def save_window_layout(self, name):
        name = (name or "").strip()
        if not name:
            return {"ok": False, "error": "请输入方案名称"}
        wins = self._game_windows()
        if not wins:
            return {"ok": False, "error": "没有找到明日之后窗口"}
        positions = []
        skipped = 0
        for w in wins:
            # 最小化窗口先还原，否则会把 160×28 / (-32000,-32000) 存进方案
            if getattr(w, "isMinimized", False):
                self._restore_window(w)
            if getattr(w, "isMinimized", False):
                skipped += 1
                continue
            rect = self._window_normal_rect(getattr(w, "_hWnd", 0))
            if rect:
                x, y, width, height = rect
            else:
                try:
                    x, y = int(w.left), int(w.top)
                    width, height = int(w.width), int(w.height)
                except Exception:
                    skipped += 1
                    continue
            if x <= -30000 or y <= -30000 or width <= 100 or height <= 100:
                skipped += 1
                continue
            try:
                positions.append({
                    "title": w.title, "x": x, "y": y,
                    "width": width, "height": height,
                })
            except Exception:
                skipped += 1
                continue
        if not positions:
            if not _is_admin() and any(
                    self._is_window_elevated(getattr(w, "_hWnd", 0)) for w in wins):
                return {"ok": False, "needAdmin": True,
                        "error": "游戏窗口以管理员权限运行且处于最小化，签到器权限不足无法还原窗口。"
                                 "请以管理员身份重启签到器后重试。"}
            return {"ok": False, "error": "窗口处于最小化状态，无法保存布局，请先还原窗口后重试"}
        layouts = self._load_window_layouts()
        layouts[name] = positions
        if not self._save_window_layouts(layouts):
            return {"ok": False, "error": "保存失败"}
        return {"ok": True, "count": len(positions), "skipped": skipped}

    def apply_window_layout(self, name):
        positions = self._load_window_layouts().get(name)
        if not positions:
            return {"ok": False, "error": "方案不存在或为空"}
        valid = []
        skipped = 0
        for rec in positions:
            try:
                x, y = int(rec.get("x", 0)), int(rec.get("y", 0))
                width, height = int(rec.get("width", 0)), int(rec.get("height", 0))
            except Exception:
                skipped += 1
                continue
            # -32000 是最小化坐标、百来像素是任务栏缩略尺寸，这类记录无意义
            if x <= -30000 or y <= -30000 or width <= 100 or height <= 100:
                skipped += 1
                continue
            valid.append((rec.get("title", ""), x, y, width, height))
        if not valid:
            return {"ok": False,
                    "error": "方案记录无效（保存时窗口处于最小化），请还原窗口后重新保存方案"}
        self._move_denied = False
        by_title = {w.title: w for w in self._game_windows()}
        success = 0
        for title, x, y, width, height in valid:
            win = by_title.get(title)
            if win is None:
                for t, cw in by_title.items():
                    if title and (title in t or t in title):
                        win = cw
                        break
            if win and self._move_window(win, x, y, width, height):
                success += 1
        if success == 0 and self._move_denied:
            return {"ok": False, "needAdmin": True,
                    "error": "游戏窗口以管理员权限运行，签到器权限不足无法调整。请以管理员身份重启签到器。"}
        return {"ok": True, "success": success, "total": len(valid), "skipped": skipped}

    def delete_window_layout(self, name):
        layouts = self._load_window_layouts()
        if name in layouts:
            del layouts[name]
            self._save_window_layouts(layouts)
        return {"ok": True}

    # ---------------- 旧版弹窗桥接 ----------------
    LEGACY_ACTIONS = {
        "technology": "open_technology_window",
        "fetch_gold": "fetch_gold_data",
        "fetch_weekly": "fetch_weekly_score_data",
        "coordinate": "open_coordinate_tool",
        "reset_weekly": "_manual_reset_weekly",
        "game_download": "open_game_download_dialog",
        "free_scan": "open_free_scan_download",
        "teaching": "open_teaching_dialog",
        "server_manager": "open_server_manager_selector",
        "import_windows": "open_import_windows_dialog",
        "window_layout": "open_window_layout_manager",
        "search": "open_search_dialog",
        "trade": "open_trade_window",
        "vip": "open_vip_window",
        # 各页面标题旁的导出按钮：直接调用旧版导出方法（dialog 不传，不会关闭任何窗口）
        "export_all_gold": "export_gold_csv",
        "export_banned": "export_banned_csv",
        "export_sprout": "export_sprout_csv",
        "export_vip": "export_vip_csv",
        "export_classic_gold": "export_gold_classic",
        "export_coop_gold": "export_gold_coop",
    }

    def open_external(self, url):
        """用系统默认浏览器打开外部链接。"""
        try:
            if not isinstance(url, str) or not url.lower().startswith(("http://", "https://")):
                return {"ok": False, "error": "无效链接"}
            import webbrowser
            webbrowser.open(url)
            return {"ok": True}
        except Exception as exc:
            logger.exception("打开外部链接失败")
            return {"ok": False, "error": str(exc)}

    def open_legacy(self, name):
        method_name = self.LEGACY_ACTIONS.get(name)
        if not method_name:
            return {"ok": False, "error": "未知功能: %s" % name}
        host = self._runtime.host
        if host is None:
            return {"ok": False, "error": "Tk 宿主未就绪"}
        method = getattr(host, method_name, None)
        if method is None:
            return {"ok": False, "error": "旧版缺少方法: %s" % method_name}

        def _run():
            try:
                method()
            except Exception:
                logger.exception("执行旧版功能 %s 失败", name)
            finally:
                try:
                    host.after(350, host._lift_dialogs)
                except Exception:
                    pass

        self._runtime.post(_run)
        return {"ok": True}

    # ---------------- 萌芽计划流程窗口 ----------------
    def open_sprout_process(self):
        """打开旧版“萌芽计划流程”说明窗口（不打开萌芽管理窗口）。"""
        host = self._runtime.host
        if host is None:
            return {"ok": False, "error": "Tk 宿主未就绪"}

        def _run():
            try:
                frame = getattr(host, "sprout_plan_frame", None)
                if frame is None:
                    frame = legacy.SproutPlanFrame(host.content_frame, host)
                    host.sprout_plan_frame = frame
                frame._show_process_window()
            except Exception:
                logger.exception("打开萌芽计划流程失败")
            finally:
                try:
                    host.after(350, host._lift_dialogs)
                except Exception:
                    pass

        self._runtime.post(_run)
        return {"ok": True}

    # ---------------- 服务器详情（双击服务器） ----------------
    def open_server_detail(self, name, is_group=False):
        host = self._runtime.host
        if host is None:
            return {"ok": False, "error": "Tk 宿主未就绪"}
        name = str(name or "")
        is_group = bool(is_group)

        def _run():
            try:
                if is_group:
                    servers = self._db.get_servers_in_group(name)
                    legacy.GroupServerDetailWindow(host, name, servers)
                else:
                    legacy.ServerRoleDetailWindow(host, name)
            except Exception:
                logger.exception("打开服务器详情失败")
            finally:
                try:
                    host.after(350, host._lift_dialogs)
                except Exception:
                    pass

        self._runtime.post(_run)
        return {"ok": True}

    # ---------------- 分组管理 ----------------
    def _page_group(self, params):
        sort_by = params.get("sort") or ""
        status_filter = (params.get("status") or "").strip()
        groups = self._db.fetch_all(
            """
            SELECT id, name, original_name, mode, status
            FROM roles
            WHERE is_group=1
              AND COALESCE(server, '') != ?
              AND NOT (
                  EXISTS (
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
            ORDER BY name
            """,
            (VIP_SERVER_NAME, VIP_SERVER_NAME, VIP_SERVER_NAME),
        )
        items = []
        for gid, name, original_name, mode, status in groups:
            # 与旧版一致：自动处理组的过期状态并计算剩余时间
            remaining = "-"
            remaining_val = _REMAINING_INF
            try:
                state = legacy.create_state(gid, status, self._db)
                new_state = state.check_expiry()
                if new_state:
                    state = new_state
                    status = state.display_name
                rem = state.get_remaining_time()
                remaining = rem[0]
                remaining_val = _finite_seconds(rem[1])
            except Exception:
                remaining = self._remaining(gid, status)
                remaining_val = self._remaining_value(gid, status)
            # 状态筛选：仅按常规状态（Status.ALL）过滤，天然排除会员服（VIP_MODES）的状态
            if status_filter and status != status_filter:
                continue
            members = self._db.fetch_all(
                """
                SELECT id, name, original_name, server, status, mode, gold,
                       weekly_score, weekly_limit, manor_level, remark, trade_banned
                FROM roles WHERE parent_group_id=? AND is_group=0
                ORDER BY order_index, name
                """,
                (gid,),
            )
            items.append({
                "id": gid,
                "name": self._display_name(name, original_name),
                "mode": mode,
                "status": status,
                "remaining": remaining,
                "remaining_seconds": remaining_val,
                "members": [
                    {
                        "id": mid,
                        "name": self._display_name(mname, moriginal),
                        "server": mserver or "",
                        "server_type": "共创服" if self._is_coop(mserver) else "经典服",
                        "is_coop": self._is_coop(mserver),
                        "status": mstatus,
                        "mode": mmode,
                        "remaining": self._remaining(mid, mstatus),
                        "remaining_seconds": self._remaining_value(mid, mstatus),
                        "gold": int(mgold or 0),
                        "weekly": int(mweekly or 0),
                        "weekly_limit": int(mlimit or 600),
                        "manor": int(mmanor or 0),
                        "remark": mremark or "",
                        "trade_banned": bool(mbanned),
                        "group_id": gid,
                    }
                    for (mid, mname, moriginal, mserver, mstatus, mmode, mgold,
                         mweekly, mlimit, mmanor, mremark, mbanned) in members
                ],
            })

        if sort_by == "time_asc":
            items.sort(key=lambda x: (x.get("remaining_seconds", float("inf")), x.get("name", "")))
        elif sort_by == "time_desc":
            items.sort(key=lambda x: (-x.get("remaining_seconds", float("inf")), x.get("name", "")))

        candidates = self._db.fetch_all(
            """
            SELECT id, name, original_name, server, parent_group_id
            FROM roles
            WHERE is_group=0 AND COALESCE(server, '') != ?
            ORDER BY parent_group_id, server, name
            """,
            (VIP_SERVER_NAME,),
        )
        return {
            "groups": items,
            "statuses": Status.ALL,
            "candidates": [
                {
                    "id": rid,
                    "name": self._display_name(name, original_name),
                    "server": server or "",
                    "group_id": int(parent_group_id or 0),
                }
                for rid, name, original_name, server, parent_group_id in candidates
            ],
        }

    def create_group(self, name, vip=False):
        name = (name or "").strip()
        if not name:
            return {"ok": False, "error": "组名不能为空"}
        try:
            exists = self._db.fetch_one(
                "SELECT id FROM roles WHERE name=? AND is_group=1", (name,)
            )
            if exists:
                return {"ok": False, "error": "组「%s」已存在" % name}
            data = {
                "name": name,
                "mode": Mode.NORMAL,
                "status": Status.NONE,
                "start_time": None,
                "is_group": 1,
                "parent_group_id": 0,
                "trade_banned": 0,
                "sprout_used": 0,
                "trade_banned_time": None,
                "gold": 0,
                "weekly_score": 0,
                "server": VIP_SERVER_NAME if vip else "",
                "original_name": name,
                "weekly_limit": 600,
            }
            new_id = self._db.insert_or_update_role(data)
            return {"ok": True, "id": new_id}
        except Exception as exc:
            logger.exception("创建分组失败")
            return {"ok": False, "error": str(exc)}

    def rename_group(self, group_id, new_name):
        new_name = (new_name or "").strip()
        if not new_name:
            return {"ok": False, "error": "组名不能为空"}
        try:
            exists = self._db.fetch_one(
                "SELECT id FROM roles WHERE name=? AND is_group=1 AND id != ?",
                (new_name, int(group_id)),
            )
            if exists:
                return {"ok": False, "error": "组「%s」已存在" % new_name}
            self._db.execute(
                "UPDATE roles SET name=?, original_name=? WHERE id=? AND is_group=1",
                (new_name, new_name, int(group_id)),
            )
            return {"ok": True}
        except Exception as exc:
            logger.exception("重命名分组失败")
            return {"ok": False, "error": str(exc)}

    def set_group_members(self, group_id, ids):
        """把勾选的角色设置为该组的全部成员，其余原成员移出组。"""
        try:
            group_id = int(group_id)
            row = self._db.fetch_one("SELECT is_group FROM roles WHERE id=?", (group_id,))
            if not row or not row[0]:
                return {"ok": False, "error": "分组不存在"}
            id_list = sorted({int(i) for i in (ids or [])})
            # 分组统一控制模式：新加入的成员同步分组当前的模式/状态/起始时间
            grow = self._db.fetch_one(
                "SELECT mode, status, start_time FROM roles WHERE id=?", (group_id,)
            )
            gmode, gstatus, gstart = grow if grow else (None, None, None)
            # 保留原有成员的排序，新增成员追加到末尾。
            old_rows = self._db.fetch_all(
                "SELECT id, order_index FROM roles WHERE parent_group_id=? AND is_group=0",
                (group_id,),
            )
            old_order = {int(rid): int(idx or 0) for rid, idx in old_rows}
            next_order = max(old_order.values()) + 1 if old_order else 0
            self._db.execute(
                "UPDATE roles SET parent_group_id=0 WHERE parent_group_id=?", (group_id,)
            )
            for rid in id_list:
                if rid in old_order:
                    order = old_order[rid]
                else:
                    order = next_order
                    next_order += 1
                self._db.execute(
                    "UPDATE roles SET parent_group_id=?, order_index=?, mode=?, status=?, start_time=? "
                    "WHERE id=? AND is_group=0",
                    (group_id, order, gmode, gstatus, gstart, rid),
                )
            return {"ok": True, "count": len(id_list)}
        except Exception as exc:
            logger.exception("保存分组成员失败")
            return {"ok": False, "error": str(exc)}

    def reorder_group_members(self, group_id, role_ids):
        """按给定顺序保存分组内角色的排序（仅限同一分组内的角色）。"""
        try:
            group_id = int(group_id)
            row = self._db.fetch_one("SELECT is_group FROM roles WHERE id=?", (group_id,))
            if not row or not row[0]:
                return {"ok": False, "error": "分组不存在"}
            for index, rid in enumerate(role_ids or []):
                self._db.execute(
                    "UPDATE roles SET order_index=? "
                    "WHERE id=? AND parent_group_id=? AND is_group=0",
                    (index, int(rid), group_id),
                )
            return {"ok": True, "count": len(role_ids or [])}
        except Exception as exc:
            logger.exception("保存分组成员排序失败")
            return {"ok": False, "error": str(exc)}

    def remove_from_group(self, role_id):
        try:
            self._db.execute(
                "UPDATE roles SET parent_group_id=0 WHERE id=? AND is_group=0",
                (int(role_id),),
            )
            return {"ok": True}
        except Exception as exc:
            logger.exception("移出分组失败")
            return {"ok": False, "error": str(exc)}

    def delete_group(self, group_id, with_members=False):
        """删除分组；with_members=False 时只删除分组本身，成员回到未分组。"""
        try:
            group_id = int(group_id)
            row = self._db.fetch_one(
                "SELECT is_group FROM roles WHERE id=?", (group_id,)
            )
            if not row or not row[0]:
                return {"ok": False, "error": "分组不存在"}
            if with_members:
                return self.delete_roles([group_id])
            self._db.execute(
                "UPDATE roles SET parent_group_id=0 WHERE parent_group_id=?", (group_id,)
            )
            self._db.execute("DELETE FROM roles WHERE id=? AND is_group=1", (group_id,))
            return {"ok": True}
        except Exception as exc:
            logger.exception("删除分组失败")
            return {"ok": False, "error": str(exc)}

    def open_url(self, url):
        try:
            import webbrowser
            webbrowser.open(url)
            return {"ok": True}
        except Exception as exc:
            return {"ok": False, "error": str(exc)}

    def refresh_all(self):
        Bootstrap = getattr(self, "get_bootstrap")
        return Bootstrap()


# ------------------------------------------------------------------
# 程序入口
# ------------------------------------------------------------------
def _prepare_runtime_webui():
    """生成一份带唯一文件名的前端副本，规避 WebView2 的持久化缓存。

    页面以 file:// 方式加载，路径固定，WebView2 仍可能缓存 index.html/app.js。
    这里每次启动使用新的文件名，让浏览器必须重新读取磁盘上的前端文件。
    """
    cache_root = os.path.join(
        os.environ.get("LOCALAPPDATA") or BASE_DIR, "RoleManager", "webui_runtime"
    )
    os.makedirs(cache_root, exist_ok=True)
    # 清理一天前的旧文件，避免运行时目录无限增长（不影响本次启动）。
    try:
        now = time.time()
        for name in os.listdir(cache_root):
            path = os.path.join(cache_root, name)
            try:
                if now - os.path.getmtime(path) <= 86400:
                    continue
                if os.path.isdir(path):
                    shutil.rmtree(path, ignore_errors=True)
                else:
                    os.remove(path)
            except OSError:
                pass
    except OSError:
        pass

    token = str(int(time.time() * 1000))
    app_name = "app_%s.js" % token
    css_name = "style_%s.css" % token
    shutil.copy2(os.path.join(WEBUI_DIR, "app.js"), os.path.join(cache_root, app_name))
    shutil.copy2(os.path.join(WEBUI_DIR, "style.css"), os.path.join(cache_root, css_name))

    # 教程页与截图：同样用本次启动专属的名字，避免 WebView2 缓存旧内容
    assets_name = "assets_%s" % token
    src_assets = os.path.join(WEBUI_DIR, "assets", "tutorial")
    if os.path.isdir(src_assets):
        shutil.copytree(src_assets, os.path.join(cache_root, assets_name), dirs_exist_ok=True)
    tutorial_page = None
    src_tutorial = os.path.join(WEBUI_DIR, "tutorial.html")
    if os.path.exists(src_tutorial):
        with open(src_tutorial, encoding="utf-8") as fp:
            tutorial_html = fp.read().replace("{{ASSET_BASE}}", assets_name + "/")
        tutorial_page = "tutorial_%s.html" % token
        with open(os.path.join(cache_root, tutorial_page), "w", encoding="utf-8") as fp:
            fp.write(tutorial_html)

    with open(os.path.join(WEBUI_DIR, "index.html"), encoding="utf-8") as fp:
        html = fp.read()
    html = html.replace('href="style.css"', 'href="%s"' % css_name)
    html = html.replace('src="app.js"', 'src="%s"' % app_name)
    if tutorial_page:
        inject = '<script>window.__TUTORIAL_PAGE__="%s";</script>' % tutorial_page
        html = html.replace("</head>", inject + "</head>", 1)
    index_name = "index_%s.html" % token
    with open(os.path.join(cache_root, index_name), "w", encoding="utf-8") as fp:
        fp.write(html)
    return os.path.join(cache_root, index_name)


def _merge_default_config():
    """启动时把程序目录的 default_config.json 合并进用户 config.json。

    保守合并策略：
    - 顶层键用户完全没有：用默认值补上（dict 走 deepcopy，避免运行态污染默认）。
    - 顶层键两边都是 dict：只递归补用户缺失的子键（例如 relative_regions.gold/.score）。
    - resoultions / current_profiles / settings / window_layouts 等运行时会增长或用户
      可编辑的顶层键**不**做深度合并，避免覆盖用户已有数据。
    合并后原子写回（同目录 .tmp + os.replace），避免写一半中断留下半截 JSON。
    """
    default_path = os.path.join(BASE_DIR, "default_config.json")
    if not os.path.exists(default_path):
        return  # 打包或开发时忘了带，不阻塞启动
    try:
        with open(default_path, "r", encoding="utf-8") as f:
            defaults = json.load(f)
    except Exception:
        logger.exception("读取 default_config.json 失败")
        return

    user_path = legacy.CONFIG_PATH
    user_cfg = {}
    user_exists = os.path.exists(user_path)
    if user_exists:
        try:
            with open(user_path, "r", encoding="utf-8") as f:
                user_cfg = json.load(f)
            if not isinstance(user_cfg, dict):
                logger.warning("config.json 顶层不是 dict，回退为空后合并默认值")
                user_cfg = {}
        except json.JSONDecodeError:
            logger.warning("config.json 损坏，回退空配置后合并默认值")
            user_cfg = {}
        except Exception:
            logger.exception("读取 config.json 失败")
            user_cfg = {}

    import copy

    changed = False
    for key, default_val in defaults.items():
        if key not in user_cfg:
            user_cfg[key] = copy.deepcopy(default_val)
            changed = True
        elif isinstance(default_val, dict) and isinstance(user_cfg.get(key), dict):
            for subkey, subval in default_val.items():
                if subkey not in user_cfg[key]:
                    user_cfg[key][subkey] = copy.deepcopy(subval)
                    changed = True

    if not changed:
        return

    tmp_path = user_path + ".tmp"
    try:
        with open(tmp_path, "w", encoding="utf-8") as f:
            json.dump(user_cfg, f, indent=2, ensure_ascii=False)
        os.replace(tmp_path, user_path)
        logger.info("已合并 default_config.json 进用户配置: %s", user_path)
    except Exception:
        logger.exception("合并 default_config.json 写回失败")
        try:
            if os.path.exists(tmp_path):
                os.remove(tmp_path)
        except Exception:
            pass


class TrayController:
    """系统托盘：左键/双击显示主窗口，右键菜单可显示或退出。"""

    def __init__(self, api):
        self._api = api
        self._icon = None
        self.available = False

    def start(self):
        try:
            import pystray
            from PIL import Image
        except Exception:
            logger.warning("pystray/Pillow 不可用，系统托盘功能已跳过")
            return False
        icon_path = os.path.join(BASE_DIR, "app_icon.ico")
        if getattr(sys, "frozen", False):
            meipass_icon = os.path.join(getattr(sys, "_MEIPASS", BASE_DIR), "app_icon.ico")
            if os.path.exists(meipass_icon):
                icon_path = meipass_icon
        try:
            if os.path.exists(icon_path):
                image = Image.open(icon_path)
            else:
                image = Image.new("RGBA", (64, 64), (59, 130, 246, 255))
            menu = pystray.Menu(
                pystray.MenuItem("显示主窗口", self._on_show, default=True),
                pystray.MenuItem("退出", self._on_quit),
            )
            self._icon = pystray.Icon("role_manager", image, "角色状态管理器", menu)
            # pystray 的 Windows 消息循环放到后台线程，主线程留给 pywebview
            self._icon.run_detached()
            self.available = True
            logger.info("系统托盘图标创建成功")
            return True
        except Exception:
            logger.exception("创建系统托盘图标失败")
            self._icon = None
            self.available = False
            return False

    def _on_show(self, icon=None, item=None):
        self._api._restore_window()

    def _on_quit(self, icon=None, item=None):
        self._api.quit_from_tray()

    def stop(self):
        if self._icon is not None:
            try:
                self._icon.stop()
            except Exception:
                pass
            self._icon = None
        self.available = False


def main():
    # 先合并默认配置，再创建 DatabaseManager / DataCollector 等会读 config 的对象
    _merge_default_config()
    # 按配置同步开机自启动（含程序移动后修正旧快捷方式）
    _sync_autostart_from_config()

    try:
        import webview
    except ImportError:
        print("缺少 pywebview，请先执行: pip install pywebview")
        input("按回车退出...")
        _close_splash()
        return

    if not os.path.exists(INDEX_FILE):
        print("未找到前端文件: %s" % INDEX_FILE)
        input("按回车退出...")
        _close_splash()
        return

    # 依赖检查通过后再隐藏控制台，避免错误提示被隐藏后看不到
    _apply_hide_console_setting()

    _append_splash_line("正在初始化数据库…")
    db = legacy.DatabaseManager()
    _migrate_legacy_modes(db)
    _append_splash_line("正在启动后台服务…")
    collector = LazyCollector(legacy, db)
    runtime = TkRuntime(db, collector)
    runtime.start()
    _append_splash_line("正在初始化接口…")
    api = Api(db, runtime)
    try:
        api.start_weekly_auto_reset()
    except Exception:
        logger.exception("启动每周自动清空周常失败")

    try:
        import ctypes
        screen_width = ctypes.windll.user32.GetSystemMetrics(0)
        screen_height = ctypes.windll.user32.GetSystemMetrics(1)
    except Exception:
        screen_width, screen_height = 1360, 880
    window_width = max(1, min(1360, screen_width - 40))
    window_height = max(1, min(880, screen_height - 80))

    _append_splash_line("正在打开主窗口…")
    # 以 file:// 加载，避免 pywebview 为本地路径启动内置 HTTP 服务
    # （该服务会监听 127.0.0.1:42001，触发防火墙/安全软件的端口提示，双开时还会撞端口）
    page_url = Path(_prepare_runtime_webui()).resolve().as_uri()
    window = webview.create_window(
        "角色状态管理器",
        url=page_url,
        js_api=api,
        width=window_width,
        height=window_height,
        min_size=(min(900, window_width), min(600, window_height)),
        background_color="#ffffff",
    )
    api._window = window
    try:
        window.events.closing += api._on_window_closing
    except Exception:
        logger.exception("注册窗口关闭事件失败")
    # 创建系统托盘：关闭窗口最小化后仍可从托盘唤回
    tray = TrayController(api)
    api._tray = tray
    tray.start()
    try:
        api._apply_hotkeys()
    except Exception:
        logger.exception("初始化全局快捷键失败")

    # 主窗口页面加载完成后再关闭开屏，避免出现空白过渡。
    try:
        window.events.loaded += _close_splash
    except Exception:
        _close_splash()
    webview.start(
        debug=False,
        http_server=False,
        private_mode=False,
        storage_path=os.path.join(os.environ.get("LOCALAPPDATA") or BASE_DIR, "RoleManager", "webview"),
    )

    # 窗口关闭后退出整个进程，避免旧版后台线程阻止退出
    _close_splash()
    try:
        tray.stop()
    except Exception:
        pass
    try:
        if runtime.host is not None:
            runtime.post(runtime.host.quit)
    except Exception:
        pass
    os._exit(0)


if __name__ == "__main__":
    main()
