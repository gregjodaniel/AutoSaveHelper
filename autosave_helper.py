# -*- coding: utf-8 -*-
r"""
CAD & Office 智能自动保存助手
Version: v1.1.0
Copyright © 2026 glq. All Rights Reserved.

支持软件：
    - CAD 制图平台：Autodesk AutoCAD、中望CAD (ZWCAD)、浩辰CAD (GstarCAD)
    - WPS Office：WPS文字 / WPS表格 / WPS演示 独立微调控制
    - Microsoft Office：Word / Excel / PowerPoint 独立微调控制

依赖库安装：
    pip install psutil pywin32 pystray pillow

打包为 exe：
    使用 Universal_Build_EXE.bat 打包（推荐选 1 目录模式，无 (2) 单进程）
"""

import sys
import time
import os
import re
import json
import threading
import traceback
import tempfile
import ctypes
import logging
from logging.handlers import RotatingFileHandler

APP_NAME = "CAD & Office 自动保存助手"
APP_VERSION = "v1.1.0"
APP_COPYRIGHT = "Copyright © 2026 glq. All Rights Reserved."

# 1. 开启 Windows 原生高 DPI 缩放支持，确保高分屏文字锐利清晰
try:
    ctypes.windll.shcore.SetProcessDpiAwareness(1)
except Exception:
    try:
        ctypes.windll.user32.SetProcessDPIAware()
    except Exception:
        pass

# 2. 注入独立 Windows AppID，确保任务栏图标独立且不被系统默认图标覆盖
try:
    APP_ID = 'glq.tools.autosave_helper.v1'
    ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID(APP_ID)
except Exception:
    pass

# 3. 通用图标路径定位函数（兼容 PyInstaller 运行态与源码态）
def get_app_icon(icon_name="app_icon.ico"):
    base_dir = getattr(sys, '_MEIPASS', os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base_dir, icon_name)

import psutil

try:
    import win32com.client
    import pythoncom
except ImportError:
    crash_path = os.path.join(tempfile.gettempdir(), "AutoSaveHelper_crash.log")
    with open(crash_path, "a", encoding="utf-8") as f:
        f.write("缺少 pywin32 库，请安装: pip install pywin32\n")
    sys.exit(1)

try:
    import winreg
    _WINREG_AVAILABLE = True
except ImportError:
    _WINREG_AVAILABLE = False

import tkinter as tk
from tkinter import ttk, scrolledtext

EXE_DIR = os.path.dirname(os.path.abspath(sys.argv[0]))
LOG_FILE = os.path.join(EXE_DIR, "autosave_helper.log")
CONFIG_FILE = os.path.join(EXE_DIR, "autosave_config.json")
CRASH_LOG = os.path.join(tempfile.gettempdir(), "AutoSaveHelper_crash.log")

REG_RUN_PATH = r"Software\Microsoft\Windows\CurrentVersion\Run"
REG_APP_NAME = "AutoSaveHelper"


def write_crash_log(context, exc):
    try:
        with open(CRASH_LOG, "a", encoding="utf-8") as f:
            f.write(f"\n=== {time.strftime('%Y-%m-%d %H:%M:%S')} | {context} ===\n")
            f.write(traceback.format_exc())
    except Exception:
        pass


# ========== 日志滚动配置（限制最大 1MB，保留 1 个备份，防止磁盘膨胀） ==========
try:
    logger = logging.getLogger()
    logger.setLevel(logging.INFO)
    rf_handler = RotatingFileHandler(LOG_FILE, maxBytes=1024 * 1024, backupCount=1, encoding="utf-8")
    rf_handler.setFormatter(logging.Formatter("%(asctime)s [%(levelname)s] %(message)s"))
    logger.addHandler(rf_handler)
except Exception as e:
    LOG_FILE = os.path.join(tempfile.gettempdir(), "autosave_helper_fallback.log")
    logging.basicConfig(filename=LOG_FILE, level=logging.INFO, format="%(asctime)s [%(levelname)s] %(message)s", encoding="utf-8")

_TRAY_AVAILABLE = False
try:
    import pystray
    from PIL import Image, ImageDraw
    _TRAY_AVAILABLE = True
except Exception:
    pass


# ========== 全软件家族基础前缀嗅探定义表 ==========
ALL_APP_BASE_PREFIXES = {
    # CAD 家族
    "cad_autocad": ["AutoCAD.Application"],
    "cad_zwcad": ["ZWCAD.Application", "ZwCAD.Application"],
    "cad_gstarcad": ["GstarCAD.Application", "GrxCAD.Application", "Gcad.Application"],

    # WPS Office 家族
    "wps_word": ["KWPS.Application", "WPS.Application"],
    "wps_excel": ["KET.Application", "ET.Application"],
    "wps_ppt": ["KWPP.Application", "WPP.Application"],

    # Microsoft Office 家族
    "ms_word": ["Word.Application"],
    "ms_excel": ["Excel.Application"],
    "ms_ppt": ["PowerPoint.Application"],
}

# ========== 3大类 + 子项详细映射表 ==========
APP_GROUPS = [
    {
        "id": "cad",
        "name": "CAD 制图平台",
        "desc": "涵盖各版本工程图纸 (.dwg / .dxf)，支持天正、探索者等插件",
        "apps": [
            {
                "id": "cad_autocad",
                "name": "AutoCAD",
                "short_name": "AutoCAD",
                "type": "cad",
                "process_names": ["acad.exe"],
                "prog_ids": ["AutoCAD.Application"]
            },
            {
                "id": "cad_zwcad",
                "name": "中望CAD",
                "short_name": "中望CAD",
                "type": "cad",
                "process_names": ["zwcad.exe"],
                "prog_ids": ["ZWCAD.Application"]
            },
            {
                "id": "cad_gstarcad",
                "name": "浩辰CAD",
                "short_name": "浩辰CAD",
                "type": "cad",
                "process_names": ["gcad.exe"],
                "prog_ids": ["GstarCAD.Application"]
            },
        ]
    },
    {
        "id": "wps",
        "name": "WPS Office",
        "desc": "包含 WPS 文字文档、WPS 表格工作簿、WPS 演示幻灯片",
        "apps": [
            {
                "id": "wps_word",
                "name": "WPS 文字",
                "short_name": "WPS文字",
                "type": "word",
                "process_names": ["wps.exe"],
                "prog_ids": ["KWPS.Application"]
            },
            {
                "id": "wps_excel",
                "name": "WPS 表格",
                "short_name": "WPS表格",
                "type": "excel",
                "process_names": ["wps.exe", "et.exe"],
                "prog_ids": ["KET.Application"]
            },
            {
                "id": "wps_ppt",
                "name": "WPS 演示",
                "short_name": "WPS演示",
                "type": "ppt",
                "process_names": ["wps.exe", "wpp.exe"],
                "prog_ids": ["KWPP.Application"]
            },
        ]
    },
    {
        "id": "microsoft",
        "name": "Microsoft Office",
        "desc": "包含 Word 文档、Excel 工作簿、PowerPoint 幻灯片",
        "apps": [
            {
                "id": "ms_word",
                "name": "Word (.docx)",
                "short_name": "Word",
                "type": "word",
                "process_names": ["winword.exe"],
                "prog_ids": ["Word.Application"]
            },
            {
                "id": "ms_excel",
                "name": "Excel (.xlsx)",
                "short_name": "Excel",
                "type": "excel",
                "process_names": ["excel.exe"],
                "prog_ids": ["Excel.Application"]
            },
            {
                "id": "ms_ppt",
                "name": "PowerPoint (.pptx)",
                "short_name": "PPT",
                "type": "ppt",
                "process_names": ["powerpnt.exe"],
                "prog_ids": ["PowerPoint.Application"]
            },
        ]
    }
]

ALL_APPS = []
for group in APP_GROUPS:
    for app_item in group["apps"]:
        item = dict(app_item)
        item["group_id"] = group["id"]
        item["group_name"] = group["name"]
        ALL_APPS.append(item)


# ========== 注册表动态嗅探与全局语义版本排序引擎 ==========
def _extract_version_score(prog_id: str) -> int:
    match = re.search(r'\.(\d+)$', prog_id)
    if not match:
        return 999999
    ver_num = int(match.group(1))
    if 10 <= ver_num <= 99:
        ver_num += 2000
    return ver_num


def init_all_app_prog_ids(all_apps):
    prefix_to_app_ids = {}
    all_prefixes = []
    for app_id, prefixes in ALL_APP_BASE_PREFIXES.items():
        for p in prefixes:
            p_lower = p.lower()
            all_prefixes.append((p, p_lower))
            if p_lower not in prefix_to_app_ids:
                prefix_to_app_ids[p_lower] = []
            prefix_to_app_ids[p_lower].append(app_id)

    app_buckets = {app_id: list(ALL_APP_BASE_PREFIXES[app_id]) for app_id in ALL_APP_BASE_PREFIXES}

    if _WINREG_AVAILABLE:
        try:
            with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, "") as hkcr:
                i = 0
                while True:
                    try:
                        key_name = winreg.EnumKey(hkcr, i)
                        key_lower = key_name.lower()
                        for orig_p, p_lower in all_prefixes:
                            if key_lower == p_lower or key_lower.startswith(p_lower + "."):
                                for target_app_id in prefix_to_app_ids[p_lower]:
                                    app_buckets[target_app_id].append(key_name)
                        i += 1
                    except OSError:
                        break
        except Exception as e:
            logging.debug("注册表单遍扫描异常: %s", e)

    for app in all_apps:
        aid = app["id"]
        if aid in app_buckets:
            candidates = list(dict.fromkeys(app_buckets[aid]))
            candidates.sort(key=_extract_version_score, reverse=True)
            app["prog_ids"] = list(dict.fromkeys(candidates))
            logging.info("[%s] 动态嗅探就绪，ProgID 优先链: %s", app["name"], app["prog_ids"])


CHECK_INTERVAL = 5
STARTUP_WAIT = 3
IDLE_WAIT = 10
DEFAULT_SAVE_INTERVAL = 60

_status_lock = threading.Lock()
_current_status = {"connected_groups": {}, "last_save": "尚未保存"}
_tray_icon = None
_should_exit = threading.Event()
_root = None

_config_lock = threading.Lock()
_config = {
    "save_interval": DEFAULT_SAVE_INTERVAL,
    "enabled_groups": {"cad": True, "wps": True, "microsoft": True},
    "enabled_apps": {
        "cad_autocad": True, "cad_zwcad": True, "cad_gstarcad": True,
        "wps_word": True, "wps_excel": True, "wps_ppt": True,
        "ms_word": True, "ms_excel": True, "ms_ppt": True
    }
}
_MUTEX_HANDLE = None


def ensure_single_instance(mutex_name="Local\\AutoSaveHelper_SingleInstance_Mutex"):
    global _MUTEX_HANDLE
    kernel32 = ctypes.windll.kernel32
    _MUTEX_HANDLE = kernel32.CreateMutexW(None, False, mutex_name)
    ERROR_ALREADY_EXISTS = 183
    if kernel32.GetLastError() == ERROR_ALREADY_EXISTS:
        logging.info("检测到已有实例正在运行，本次启动退出")
        sys.exit(0)


def is_autostart_enabled() -> bool:
    if not _WINREG_AVAILABLE:
        return False
    try:
        key = winreg.OpenKey(winreg.HKEY_CURRENT_USER, REG_RUN_PATH, 0, winreg.KEY_READ)
        val, _ = winreg.QueryValueEx(key, REG_APP_NAME)
        winreg.CloseKey(key)
        return bool(val)
    except Exception:
        return False


def set_autostart_enabled(enabled: bool):
    if not _WINREG_AVAILABLE:
        return
    try:
        key = winreg.OpenKey(winreg.HKEY_CURRENT_USER, REG_RUN_PATH, 0, winreg.KEY_WRITE)
        if enabled:
            if getattr(sys, "frozen", False):
                target_cmd = f'"{os.path.abspath(sys.executable)}"'
            else:
                target_cmd = f'"{sys.executable}" "{os.path.abspath(sys.argv[0])}"'
            winreg.SetValueEx(key, REG_APP_NAME, 0, winreg.REG_SZ, target_cmd)
            logging.info("已启用开机自启: %s", target_cmd)
        else:
            try:
                winreg.DeleteValue(key, REG_APP_NAME)
                logging.info("已关闭开机自启")
            except FileNotFoundError:
                pass
        winreg.CloseKey(key)
    except Exception as e:
        logging.error("设置开机自启异常: %s", e)


def init_default_autostart():
    if _WINREG_AVAILABLE and not is_autostart_enabled():
        set_autostart_enabled(True)


def load_config():
    global _config
    try:
        if os.path.exists(CONFIG_FILE):
            with open(CONFIG_FILE, "r", encoding="utf-8") as f:
                data = json.load(f)
                with _config_lock:
                    if "save_interval" in data:
                        _config["save_interval"] = int(data["save_interval"])
                    if "enabled_groups" in data and isinstance(data["enabled_groups"], dict):
                        _config["enabled_groups"].update(data["enabled_groups"])
                    if "enabled_apps" in data and isinstance(data["enabled_apps"], dict):
                        _config["enabled_apps"].update(data["enabled_apps"])
    except Exception as e:
        logging.debug("配置读取失败，使用默认值: %s", e)


def save_config():
    try:
        with _config_lock:
            data = dict(_config)
        with open(CONFIG_FILE, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
    except Exception as e:
        logging.debug("配置保存失败: %s", e)


def get_save_interval() -> int:
    with _config_lock:
        return int(_config.get("save_interval", DEFAULT_SAVE_INTERVAL))


def set_save_interval(seconds: int):
    with _config_lock:
        _config["save_interval"] = int(seconds)
    save_config()
    logging.info("保存间隔已更新为 %s 秒", seconds)


def is_group_enabled(group_id: str) -> bool:
    with _config_lock:
        return bool(_config.get("enabled_groups", {}).get(group_id, True))


def set_group_enabled(group_id: str, enabled: bool):
    with _config_lock:
        if "enabled_groups" not in _config:
            _config["enabled_groups"] = {}
        _config["enabled_groups"][group_id] = enabled
    save_config()
    logging.info("大类使能切换: [%s] -> %s", group_id, "启用" if enabled else "暂停")


def is_app_enabled(app_id: str) -> bool:
    with _config_lock:
        return bool(_config.get("enabled_apps", {}).get(app_id, True))


def set_app_enabled(app_id: str, enabled: bool):
    with _config_lock:
        if "enabled_apps" not in _config:
            _config["enabled_apps"] = {}
        _config["enabled_apps"][app_id] = enabled
    save_config()
    logging.info("软件子项开关调整: [%s] -> %s", app_id, "开启" if enabled else "关闭")


def is_effective_enabled(profile) -> bool:
    return is_group_enabled(profile["group_id"]) and is_app_enabled(profile["id"])


def get_running_process_names():
    names = set()
    for proc in psutil.process_iter(["name"]):
        try:
            if proc.info["name"]:
                names.add(proc.info["name"].lower())
        except (psutil.NoSuchProcess, psutil.AccessDenied):
            continue
    return names


def is_app_running(app_profile, running_names=None) -> bool:
    if running_names is None:
        running_names = get_running_process_names()
    return any(p.lower() in running_names for p in app_profile["process_names"])


def detect_active_enabled_apps():
    running_names = get_running_process_names()
    return [p for p in ALL_APPS if is_effective_enabled(p) and is_app_running(p, running_names)]


def try_get_app(profile):
    pythoncom.CoInitialize()
    for prog_id in profile.get("prog_ids", []):
        try:
            return win32com.client.GetActiveObject(prog_id)
        except Exception:
            continue
    return None


def is_idle(app, profile) -> bool:
    try:
        ptype = profile["type"]
        if ptype == "cad":
            if getattr(app, "Documents", None) and app.Documents.Count > 0:
                doc = app.ActiveDocument
                return bool(doc and doc.GetVariable("CMDACTIVE") == 0)
            return True
        elif ptype == "excel":
            return bool(getattr(app, "Ready", True))
        elif ptype in ("word", "ppt"):
            return True
        return True
    except Exception:
        return False


def get_documents_collection(app, profile):
    try:
        ptype = profile["type"]
        if ptype == "cad":
            return app.Documents
        elif ptype == "word":
            return app.Documents
        elif ptype == "excel":
            return app.Workbooks
        elif ptype == "ppt":
            return app.Presentations
    except Exception:
        pass
    return None


def truncate_filename(filename: str, max_len: int = 38) -> str:
    if not filename or len(filename) <= max_len:
        return filename
    half = (max_len - 3) // 2
    return f"{filename[:half]}...{filename[-half:]}"


def silent_save(app, profile):
    try:
        docs = get_documents_collection(app, profile)
        if not docs or docs.Count == 0:
            return

        for i in range(docs.Count):
            doc = None
            try:
                doc = docs.Item(i)
            except Exception:
                try:
                    doc = docs.Item(i + 1)
                except Exception:
                    continue

            if not doc:
                continue

            try:
                doc_path = getattr(doc, "Path", "")
                doc_saved = getattr(doc, "Saved", True)
                full_name = getattr(doc, "FullName", "")

                if not doc_saved and doc_path:
                    doc.Save()
                    base_name = os.path.basename(full_name)
                    display_name = truncate_filename(base_name, 38)
                    logging.info("[%s] 已静默保存: %s", profile["short_name"], full_name)
                    with _status_lock:
                        _current_status["last_save"] = f"{time.strftime('%H:%M:%S')} [{profile['short_name']}] {display_name}"
                    update_tray_tooltip()
            except Exception as e:
                logging.debug("[%s] 单个文档保存跳过: %s", profile["short_name"], e)
    except Exception as e:
        logging.debug("[%s] 保存任务跳过: %s", profile["short_name"], e)


def update_tray_tooltip():
    if not _TRAY_AVAILABLE or _tray_icon is None:
        return
    with _status_lock:
        active_apps_text = []
        for a in ALL_APPS:
            if is_effective_enabled(a):
                gid = a["group_id"]
                sub_dict = _current_status["connected_groups"].get(gid, {})
                if sub_dict.get(a["short_name"]) == "ok":
                    active_apps_text.append(a["short_name"])
        last_save = _current_status["last_save"]

    text = f"守护中: {', '.join(active_apps_text)}" if active_apps_text else "后台待命中"
    try:
        _tray_icon.title = f"{APP_NAME} {APP_VERSION} - {text}\n最近保存: {last_save}"[:127]
    except Exception:
        pass


def set_sub_app_status(group_id: str, short_name: str, status: str):
    with _status_lock:
        if group_id not in _current_status["connected_groups"]:
            _current_status["connected_groups"][group_id] = {}
        if status is None:
            _current_status["connected_groups"][group_id].pop(short_name, None)
        else:
            _current_status["connected_groups"][group_id][short_name] = status
    update_tray_tooltip()


def monitor_session(profile):
    group_id = profile["group_id"]
    short_name = profile["short_name"]
    try:
        time.sleep(STARTUP_WAIT)

        if not is_effective_enabled(profile):
            return

        app = try_get_app(profile)
        if app is None:
            set_sub_app_status(group_id, short_name, "com_fail")
            return

        set_sub_app_status(group_id, short_name, "ok")
        last_save_time = 0
        logging.info("%s 已建立连接，进入后台自动保存守护", profile["name"])

        while True:
            if not is_app_running(profile):
                logging.info("检测到 %s 已关闭，退出监控线程", profile["name"])
                set_sub_app_status(group_id, short_name, None)
                break

            if not is_effective_enabled(profile):
                logging.info("用户已暂停对 %s 的守护，主动断开连接", profile["name"])
                set_sub_app_status(group_id, short_name, None)
                break

            now = time.time()
            interval = get_save_interval()
            if now - last_save_time >= interval:
                if is_idle(app, profile):
                    silent_save(app, profile)
                    last_save_time = now
                else:
                    last_save_time = now

            time.sleep(CHECK_INTERVAL)
    except Exception as e:
        write_crash_log(f"monitor_session({profile['name']}) 异常", e)
        logging.error("[%s] 监控线程异常退出: %s", profile["name"], e)
        set_sub_app_status(group_id, short_name, None)
    finally:
        try:
            pythoncom.CoUninitialize()
        except Exception:
            pass


def background_loop():
    logging.info("=== %s %s 守护引擎就绪 ===", APP_NAME, APP_VERSION)
    active_threads = {}
    while not _should_exit.is_set():
        try:
            enabled_apps_running = detect_active_enabled_apps()
            for profile in enabled_apps_running:
                name = profile["name"]
                thread = active_threads.get(name)
                if thread is None or not thread.is_alive():
                    t = threading.Thread(target=monitor_session, args=(profile,), daemon=True)
                    t.start()
                    active_threads[name] = t
            time.sleep(IDLE_WAIT)
        except Exception as e:
            write_crash_log("background_loop 主循环异常", e)
            time.sleep(IDLE_WAIT)


def make_icon_image(color="#1d4ed8"):
    ico_path = get_app_icon("app_icon.ico")
    if os.path.exists(ico_path):
        try:
            return Image.open(ico_path)
        except Exception:
            pass
    img = Image.new("RGBA", (64, 64), (0, 0, 0, 0))
    draw = ImageDraw.Draw(img)
    draw.ellipse((6, 6, 58, 58), fill=color)
    return img


# ========== 现代高级感 UI 面板 ==========
class Panel:
    COLOR_PRIMARY = "#1d4ed8"
    COLOR_BG = "#f8fafc"
    COLOR_CARD = "#ffffff"
    COLOR_CARD_SUB = "#f1f5f9"      # 微调子槽浅底色
    COLOR_BORDER = "#e2e8f0"
    COLOR_TEXT_MAIN = "#0f172a"
    COLOR_TEXT_MUTED = "#64748b"
    COLOR_TEXT_DISABLED = "#94a3b8"  # 禁用置灰文字
    
    BADGE_BG_RUNNING = "#dcfce7"
    BADGE_FG_RUNNING = "#15803d"
    BADGE_BG_PAUSED = "#fef3c7"
    BADGE_FG_PAUSED = "#b45309"
    BADGE_BG_IDLE = "#f1f5f9"
    BADGE_FG_IDLE = "#64748b"

    def __init__(self, root):
        self.root = root
        self.win = tk.Toplevel(root)
        
        # 核心 1：创建瞬间立刻隐藏，杜绝白屏/黑框与窗口撕裂
        self.win.withdraw()
        
        # 核心 2：绑定高清应用图标
        ico = get_app_icon("app_icon.ico")
        if os.path.exists(ico):
            try:
                self.win.iconbitmap(ico)
            except Exception:
                pass
                
        # 核心 3：强制刷新底层 Windows 消息泵（关键！防止任务栏图标羽毛闪烁跳变）
        self.win.update_idletasks()
        
        self.win.title(APP_NAME)
        self.win.geometry("780x600")
        self.win.minsize(700, 520)
        self.win.configure(bg=self.COLOR_BG)
        self.win.protocol("WM_DELETE_WINDOW", self.hide)

        # 严格遵循 Windows 国际标准字阶
        self.font_title = ("Microsoft YaHei UI", 12, "bold")
        self.font_card_title = ("Microsoft YaHei UI", 11, "bold")
        self.font_body = ("Microsoft YaHei UI", 10)
        self.font_sub = ("Microsoft YaHei UI", 9)
        self.font_badge = ("Microsoft YaHei UI", 9, "bold")
        self.font_copyright = ("Microsoft YaHei UI", 9)

        self.last_log_seek = 0
        self.is_manual_saving = False

        style = ttk.Style()
        try:
            style.theme_use("vista")
        except Exception:
            try:
                style.theme_use("clam")
            except Exception:
                pass

        style.configure("Card.TFrame", background=self.COLOR_CARD)
        style.configure("TNotebook.Tab", font=("Microsoft YaHei UI", 10, "bold"), padding=(18, 7))

        self.group_ui_map = {}
        self.app_vars = {}

        self._build_header()
        self._build_tabs()
        self._build_footer()
        self.refresh()
        self.win.withdraw()

    def _build_header(self):
        header = tk.Frame(self.win, bg=self.COLOR_CARD, height=54)
        header.pack(fill=tk.X, padx=0, pady=0)
        header.pack_propagate(False)

        sep_line = tk.Frame(self.win, bg=self.COLOR_BORDER, height=1)
        sep_line.pack(fill=tk.X)

        title_box = tk.Frame(header, bg=self.COLOR_CARD)
        title_box.pack(side=tk.LEFT, padx=18, fill=tk.Y)

        lbl_icon = tk.Label(title_box, text="🛡", font=("Segoe UI Emoji", 14), bg=self.COLOR_CARD, fg=self.COLOR_PRIMARY)
        lbl_icon.pack(side=tk.LEFT, padx=(0, 8))

        lbl_title = tk.Label(title_box, text=APP_NAME, font=self.font_title, bg=self.COLOR_CARD, fg=self.COLOR_PRIMARY)
        lbl_title.pack(side=tk.LEFT)

        lbl_ver = tk.Label(
            title_box, text=APP_VERSION, font=self.font_badge,
            bg="#eff6ff", fg=self.COLOR_PRIMARY, padx=7, pady=2
        )
        lbl_ver.pack(side=tk.LEFT, padx=(10, 0))

        self.lbl_summary = tk.Label(
            header, text="后台待命中", font=self.font_badge,
            bg=self.BADGE_BG_IDLE, fg=self.BADGE_FG_IDLE, padx=12, pady=4
        )
        self.lbl_summary.pack(side=tk.RIGHT, padx=18, pady=10)

    def _build_tabs(self):
        notebook = ttk.Notebook(self.win)
        notebook.pack(fill=tk.BOTH, expand=True, padx=16, pady=(10, 2))

        self.tab_status = tk.Frame(notebook, bg=self.COLOR_BG, padx=14, pady=12)
        self.tab_log = tk.Frame(notebook, bg=self.COLOR_BG, padx=14, pady=12)
        self.tab_settings = tk.Frame(notebook, bg=self.COLOR_BG, padx=16, pady=16)
        self.tab_about = tk.Frame(notebook, bg=self.COLOR_BG, padx=16, pady=16)

        notebook.add(self.tab_status, text=" 监控与状态 ")
        notebook.add(self.tab_log, text=" 活动日志 ")
        notebook.add(self.tab_settings, text=" 偏好设置 ")
        notebook.add(self.tab_about, text=" 关于与支持 ")

        self._build_status_tab()
        self._build_log_tab()
        self._build_settings_tab()
        self._build_about_tab()

    def _build_status_tab(self):
        tip_frame = tk.Frame(self.tab_status, bg=self.COLOR_BG)
        tip_frame.pack(fill=tk.X, pady=(0, 8))
        tk.Label(
            tip_frame,
            text="勾选大类可开启对应软件的自动保存，卡片内支持对单个组件进行独立微调：",
            font=self.font_sub, bg=self.COLOR_BG, fg=self.COLOR_TEXT_MUTED,
            wraplength=700, justify=tk.LEFT
        ).pack(side=tk.LEFT)

        cards_container = tk.Frame(self.tab_status, bg=self.COLOR_BG)
        cards_container.pack(fill=tk.BOTH, expand=True)

        for g in APP_GROUPS:
            gid = g["id"]
            border_frame = tk.Frame(cards_container, bg=self.COLOR_BORDER, padx=1, pady=1)
            border_frame.pack(fill=tk.X, pady=5)

            card = tk.Frame(border_frame, bg=self.COLOR_CARD, padx=16, pady=10)
            card.pack(fill=tk.X)

            top_line = tk.Frame(card, bg=self.COLOR_CARD)
            top_line.pack(fill=tk.X)

            group_var = tk.BooleanVar(value=is_group_enabled(gid))
            group_chk = ttk.Checkbutton(
                top_line,
                text=g["name"],
                variable=group_var,
                command=lambda g_id=gid, g_v=group_var: self.on_master_toggle(g_id, g_v)
            )
            group_chk.pack(side=tk.LEFT)

            badge_lbl = tk.Label(
                top_line, text="○ 未运行", font=self.font_badge,
                bg=self.BADGE_BG_IDLE, fg=self.BADGE_FG_IDLE, padx=10, pady=3
            )
            badge_lbl.pack(side=tk.RIGHT)

            # 内嵌子槽
            sub_slot = tk.Frame(card, bg=self.COLOR_CARD_SUB, padx=12, pady=6)
            sub_slot.pack(fill=tk.X, pady=(8, 2), padx=(22, 0))

            lbl_sub_tip = tk.Label(
                sub_slot, text="微调控制:", font=self.font_sub,
                bg=self.COLOR_CARD_SUB, fg=self.COLOR_TEXT_MUTED
            )
            lbl_sub_tip.pack(side=tk.LEFT, padx=(0, 12))

            sub_vars = []
            sub_checks = []
            for app_info in g["apps"]:
                aid = app_info["id"]
                a_var = tk.BooleanVar(value=is_app_enabled(aid))
                self.app_vars[aid] = a_var
                sub_vars.append((aid, a_var))

                sub_chk = ttk.Checkbutton(
                    sub_slot,
                    text=app_info["name"],
                    variable=a_var,
                    command=lambda a_id=aid, a_v=a_var, g_id=gid: self.on_sub_toggle(a_id, a_v, g_id)
                )
                sub_chk.pack(side=tk.LEFT, padx=10)
                sub_checks.append(sub_chk)

            self.group_ui_map[gid] = {
                "group_var": group_var,
                "badge": badge_lbl,
                "sub_vars": sub_vars,
                "sub_checks": sub_checks,
                "sub_tip": lbl_sub_tip,
                "name": g["name"]
            }

        bottom_bar = tk.Frame(self.tab_status, bg=self.COLOR_BG)
        bottom_bar.pack(fill=tk.X, pady=(10, 0))

        # 1. 优先固定右侧操作按钮，确保 100% 完整显示，绝不被超长文件名挤压
        self.btn_manual_save = ttk.Button(bottom_bar, text="⚡ 立即保存全部 (已勾选)", command=self.manual_save_all)
        self.btn_manual_save.pack(side=tk.RIGHT, padx=(10, 0))

        # 2. 左侧状态文字自适应填充剩余空间
        self.lbl_last_save = tk.Label(
            bottom_bar, text="最近保存: 尚未保存",
            font=self.font_sub, bg=self.COLOR_BG, fg=self.COLOR_TEXT_MUTED,
            anchor="w"
        )
        self.lbl_last_save.pack(side=tk.LEFT, fill=tk.X, expand=True)

    def _build_log_tab(self):
        log_border = tk.Frame(self.tab_log, bg=self.COLOR_BORDER, padx=1, pady=1)
        log_border.pack(fill=tk.BOTH, expand=True)

        self.log_text = scrolledtext.ScrolledText(
            log_border, wrap=tk.WORD, font=("Consolas", 9),
            bg=self.COLOR_CARD, fg=self.COLOR_TEXT_MAIN,
            insertbackground="black", relief="flat", padx=12, pady=12
        )
        self.log_text.pack(fill=tk.BOTH, expand=True)

        btn_bar = tk.Frame(self.tab_log, bg=self.COLOR_BG)
        btn_bar.pack(fill=tk.X, pady=(8, 0))
        btn_clear = ttk.Button(btn_bar, text="清空显示", command=self.on_clear_log_display)
        btn_clear.pack(side=tk.RIGHT)

    def on_clear_log_display(self):
        self.log_text.delete(1.0, tk.END)
        if os.path.exists(LOG_FILE):
            self.last_log_seek = os.path.getsize(LOG_FILE)

    def _build_settings_tab(self):
        settings_card_border = tk.Frame(self.tab_settings, bg=self.COLOR_BORDER, padx=1, pady=1)
        settings_card_border.pack(fill=tk.X)

        card = tk.Frame(settings_card_border, bg=self.COLOR_CARD, padx=18, pady=16)
        card.pack(fill=tk.X)

        tk.Label(card, text="自动保存与运行策略", font=self.font_card_title, bg=self.COLOR_CARD, fg=self.COLOR_TEXT_MAIN).pack(anchor="w", pady=(0, 4))
        
        tk.Label(card, text="程序会在检测到已勾选的软件处于空闲待命状态时，按此时间周期自动静默保存。",
                 font=self.font_sub, bg=self.COLOR_CARD, fg=self.COLOR_TEXT_MUTED,
                 wraplength=700, justify=tk.LEFT).pack(anchor="w", pady=(0, 14))

        interval_row = tk.Frame(card, bg=self.COLOR_CARD)
        interval_row.pack(fill=tk.X, pady=(0, 12))

        tk.Label(interval_row, text="保存周期:", font=self.font_body, bg=self.COLOR_CARD, fg=self.COLOR_TEXT_MAIN).pack(side=tk.LEFT, padx=(0, 8))
        self.interval_var = tk.StringVar(value=str(get_save_interval()))
        options = ["15", "30", "60", "120", "300", "600"]
        combo = ttk.Combobox(interval_row, textvariable=self.interval_var, values=options,
                              width=8, state="readonly", font=self.font_body)
        combo.pack(side=tk.LEFT)
        tk.Label(interval_row, text="秒", font=self.font_body, bg=self.COLOR_CARD, fg=self.COLOR_TEXT_MAIN).pack(side=tk.LEFT, padx=(6, 0))
        combo.bind("<<ComboboxSelected>>", self.on_interval_change)

        self.lbl_interval_status = tk.Label(card, text="", font=self.font_sub, bg=self.COLOR_CARD, fg="#15803d")
        self.lbl_interval_status.pack(anchor="w", pady=(0, 8))

        autostart_row = tk.Frame(card, bg=self.COLOR_CARD)
        autostart_row.pack(fill=tk.X, pady=(4, 0))

        self.autostart_var = tk.BooleanVar(value=is_autostart_enabled())
        autostart_chk = ttk.Checkbutton(
            autostart_row,
            text="随 Windows 开机自动启动并在后台静默守护",
            variable=self.autostart_var,
            command=self.on_autostart_toggle
        )
        autostart_chk.pack(side=tk.LEFT)

    def _build_about_tab(self):
        info_border = tk.Frame(self.tab_about, bg=self.COLOR_BORDER, padx=1, pady=1)
        info_border.pack(fill=tk.X)

        info_card = tk.Frame(info_border, bg=self.COLOR_CARD, padx=18, pady=14)
        info_card.pack(fill=tk.X)

        tk.Label(info_card, text="关于本程序", font=self.font_card_title, bg=self.COLOR_CARD, fg=self.COLOR_TEXT_MAIN).pack(anchor="w", pady=(0, 6))
        about_text = (
            f"• 软件名称：{APP_NAME} ({APP_VERSION})\n"
            f"• 运行架构：CAD / Office / WPS 多进程自适应静默守护引擎\n"
            f"• 核心机制：全注册表单遍嗅探 (Single-Pass HKCR) + OLE ROT 纯净挂载\n"
            f"• 版权归属：{APP_COPYRIGHT}"
        )
        tk.Label(info_card, text=about_text, font=self.font_sub, bg=self.COLOR_CARD, fg=self.COLOR_TEXT_MUTED,
                 wraplength=700, justify=tk.LEFT).pack(anchor="w")

        path_border = tk.Frame(self.tab_about, bg=self.COLOR_BORDER, padx=1, pady=1)
        path_border.pack(fill=tk.X, pady=(12, 0))

        path_card = tk.Frame(path_border, bg=self.COLOR_CARD, padx=18, pady=14)
        path_card.pack(fill=tk.X)

        tk.Label(path_card, text="配置与运行诊断", font=self.font_card_title, bg=self.COLOR_CARD, fg=self.COLOR_TEXT_MAIN).pack(anchor="w", pady=(0, 4))
        tk.Label(path_card, text="如遇软件未自动保存或需要备份配置，可通过下方快捷通道进行快速诊断：",
                 font=self.font_sub, bg=self.COLOR_CARD, fg=self.COLOR_TEXT_MUTED,
                 wraplength=700, justify=tk.LEFT).pack(anchor="w", pady=(0, 10))

        btn_row = tk.Frame(path_card, bg=self.COLOR_CARD)
        btn_row.pack(fill=tk.X)

        btn_open_dir = ttk.Button(btn_row, text="📁 打开配置与日志所在目录", command=self.on_open_app_dir)
        btn_open_dir.pack(side=tk.LEFT, padx=(0, 12))

        btn_open_log = ttk.Button(btn_row, text="📝 快速查看本地日志文件", command=self.on_open_log_file)
        btn_open_log.pack(side=tk.LEFT)

    def _build_footer(self):
        footer = tk.Frame(self.win, bg=self.COLOR_BG, height=24)
        footer.pack(fill=tk.X, side=tk.BOTTOM, padx=20, pady=(0, 6))
        
        footer_text = f"{APP_VERSION}  ·  {APP_COPYRIGHT}"
        lbl_copy = tk.Label(
            footer, text=footer_text,
            font=self.font_copyright, bg=self.COLOR_BG, fg="#94a3b8"
        )
        lbl_copy.pack(side=tk.RIGHT)

    def on_open_app_dir(self):
        try:
            os.startfile(EXE_DIR)
        except Exception as e:
            logging.error("打开程序目录失败: %s", e)

    def on_open_log_file(self):
        try:
            if os.path.exists(LOG_FILE):
                os.startfile(LOG_FILE)
        except Exception as e:
            logging.error("打开日志文件失败: %s", e)

    def on_autostart_toggle(self):
        enabled = self.autostart_var.get()
        set_autostart_enabled(enabled)
        msg = "已开启开机自启" if enabled else "已关闭开机自启"
        self.lbl_interval_status.config(text=f"✓ {msg}")

    def on_master_toggle(self, group_id, group_var):
        is_checked = group_var.get()
        set_group_enabled(group_id, is_checked)
        self.refresh()

    def on_sub_toggle(self, app_id, app_var, group_id):
        is_checked = app_var.get()
        set_app_enabled(app_id, is_checked)
        if is_checked and not is_group_enabled(group_id):
            set_group_enabled(group_id, True)
        self.refresh()

    def on_interval_change(self, event=None):
        try:
            val = int(self.interval_var.get())
            set_save_interval(val)
            self.lbl_interval_status.config(text=f"✓ 保存周期已更新为 {val} 秒，已持久化")
        except ValueError:
            pass

    def show(self):
        self.win.deiconify()
        self.win.lift()
        self.win.focus_force()
        self.refresh()

    def hide(self):
        self.win.withdraw()

    def manual_save_all(self):
        if self.is_manual_saving:
            return
        self.is_manual_saving = True
        self.btn_manual_save.config(text="⏳ 正在保存中...", state="disabled")

        def _do():
            try:
                running_apps = detect_active_enabled_apps()
                saved_count = 0
                for profile in running_apps:
                    app = try_get_app(profile)
                    if app:
                        silent_save(app, profile)
                        saved_count += 1
            finally:
                def _reset_btn():
                    self.btn_manual_save.config(text="⚡ 立即保存全部 (已勾选)", state="normal")
                    self.is_manual_saving = False
                self.root.after(0, _reset_btn)

        threading.Thread(target=_do, daemon=True).start()

    def refresh(self):
        with _status_lock:
            connected_groups = dict(_current_status["connected_groups"])
            last_save = _current_status["last_save"]

        running_names = get_running_process_names()
        active_count = 0

        for gid, g_info in self.group_ui_map.items():
            g_enabled = is_group_enabled(gid)
            g_info["group_var"].set(g_enabled)

            # 大类开关与子项置灰禁用联动
            sub_state = "normal" if g_enabled else "disabled"
            for chk in g_info["sub_checks"]:
                chk.config(state=sub_state)
            
            # 子槽提示文字颜色随之淡化/恢复
            g_info["sub_tip"].config(fg=self.COLOR_TEXT_MUTED if g_enabled else self.COLOR_TEXT_DISABLED)

            for aid, avar in g_info["sub_vars"]:
                avar.set(is_app_enabled(aid))

            connected_sub_dict = connected_groups.get(gid, {})
            active_str_list = []
            has_running_apps = False

            group_apps = [a for a in ALL_APPS if a["group_id"] == gid]
            for a in group_apps:
                is_run = is_app_running(a, running_names)
                if is_run:
                    has_running_apps = True
                    s_name = a["short_name"]
                    if is_effective_enabled(a):
                        if connected_sub_dict.get(s_name) == "com_fail":
                            active_str_list.append(f"{s_name}(未就绪)")
                        else:
                            active_str_list.append(s_name)
                    else:
                        active_str_list.append(f"{s_name}(已暂停)")

            badge = g_info["badge"]
            if has_running_apps:
                active_count += 1
                text_desc = ", ".join(active_str_list)
                if g_enabled and any(not x.endswith("(已暂停)") for x in active_str_list):
                    badge.config(text=f"● 运行中 ({text_desc})", bg=self.BADGE_BG_RUNNING, fg=self.BADGE_FG_RUNNING)
                else:
                    badge.config(text=f"● 运行中 ({text_desc})", bg=self.BADGE_BG_PAUSED, fg=self.BADGE_FG_PAUSED)
            else:
                badge.config(text="○ 未运行", bg=self.BADGE_BG_IDLE, fg=self.BADGE_FG_IDLE)

        self.lbl_last_save.config(text=f"最近保存: {last_save}")
        if active_count > 0:
            self.lbl_summary.config(
                text=f"● 守护中 {active_count} 类软件", bg=self.BADGE_BG_RUNNING, fg=self.BADGE_FG_RUNNING
            )
        else:
            self.lbl_summary.config(
                text="○ 后台待命中", bg=self.BADGE_BG_IDLE, fg=self.BADGE_FG_IDLE
            )

        try:
            if os.path.exists(LOG_FILE):
                file_size = os.path.getsize(LOG_FILE)
                if file_size < self.last_log_seek:
                    self.last_log_seek = 0
                    self.log_text.delete(1.0, tk.END)

                if file_size > self.last_log_seek:
                    with open(LOG_FILE, "r", encoding="utf-8", errors="ignore") as f:
                        f.seek(self.last_log_seek)
                        new_content = f.read()
                        self.last_log_seek = f.tell()
                    if new_content:
                        self.log_text.insert(tk.END, new_content)
                        self.log_text.see(tk.END)
        except Exception:
            pass

        if self.win.winfo_viewable():
            self.win.after(2000, self.refresh)


_panel = None


def show_panel():
    global _panel
    if _panel is None:
        _panel = Panel(_root)
    _panel.show()


def on_tray_open_panel(icon=None, item=None):
    _root.after(0, show_panel)


def on_tray_manual_save(icon=None, item=None):
    def _do():
        running_apps = detect_active_enabled_apps()
        for profile in running_apps:
            app = try_get_app(profile)
            if app:
                silent_save(app, profile)
    threading.Thread(target=_do, daemon=True).start()


def on_tray_exit(icon=None, item=None):
    _should_exit.set()
    if icon:
        icon.stop()
    if _root:
        _root.after(0, _root.quit)


def run_tray():
    global _tray_icon
    menu = pystray.Menu(
        pystray.MenuItem("打开面板", on_tray_open_panel, default=True),
        pystray.MenuItem("立即保存全部", on_tray_manual_save),
        pystray.MenuItem("退出程序", on_tray_exit),
    )
    _tray_icon = pystray.Icon("AutoSaveHelper", make_icon_image(), f"{APP_NAME} {APP_VERSION} - 后台待命中", menu)
    update_tray_tooltip()
    _tray_icon.run()


if __name__ == "__main__":
    try:
        ensure_single_instance()
        load_config()
        init_default_autostart()
        
        # 启动时执行一次单遍全表注册表动态嗅探
        init_all_app_prog_ids(ALL_APPS)

        _root = tk.Tk()
        _root.withdraw()
        ico = get_app_icon("app_icon.ico")
        if os.path.exists(ico):
            try:
                _root.iconbitmap(default=ico)
            except Exception:
                pass
        _root.update_idletasks()

        bg_thread = threading.Thread(target=background_loop, daemon=True)
        bg_thread.start()

        if _TRAY_AVAILABLE:
            tray_thread = threading.Thread(target=run_tray, daemon=True)
            tray_thread.start()
        else:
            logging.warning("pystray 不可用，将没有托盘图标，仅后台运行")

        _root.mainloop()
    except SystemExit:
        raise
    except Exception as e:
        write_crash_log("程序顶层崩溃", e)


