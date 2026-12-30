#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Mail Island, a small Win11 desktop email widget.

It connects to IMAP servers in a worker thread, while Tkinter handles the
visual widget on the UI thread. Pillow draws the smooth rounded surfaces and
icons; network, OAuth and the Windows tray integration use the standard
library. Credentials are stored in %APPDATA%/MailIsland/config.json and should
ideally be an app password, authorization code or renewable OAuth token.
"""
from __future__ import annotations

import ctypes
import base64
import email
import email.header
import email.policy
import email.utils
import html as html_module
import imaplib
import json
import math
import os
import queue
import re
import socket
import ssl
import sys
import threading
import time
import traceback
import urllib.error
import urllib.parse
import urllib.request
import uuid
import webbrowser

try:
    import winreg
except ImportError:  # pragma: no cover - Windows is the primary target
    winreg = None  # type: ignore[assignment]

from dataclasses import asdict, dataclass, field
from datetime import datetime
from email.message import Message
from html.parser import HTMLParser
from typing import Any, Callable, Optional


def _enable_high_dpi() -> float:
    """Enable crisp native rendering and return the primary display scale."""
    if sys.platform != "win32":
        return 1.0
    try:
        try:
            result = ctypes.windll.shcore.SetProcessDpiAwareness(2)
            if result != 0:
                ctypes.windll.user32.SetProcessDPIAware()
        except (AttributeError, OSError):
            ctypes.windll.user32.SetProcessDPIAware()
        dpi = int(ctypes.windll.user32.GetDpiForSystem())
        if dpi > 0:
            return max(1.0, min(4.0, dpi / 96.0))
    except Exception:
        pass
    return 1.0


# Must run before Tk creates a window, otherwise Windows bitmap-stretches the UI.
UI_SCALE = _enable_high_dpi()


def px(value: float) -> int:
    """Convert a 96-DPI design pixel to a physical pixel at the current DPI."""
    return int(value * UI_SCALE + 0.5)


def _work_area() -> tuple[int, int, int, int]:
    """Return the usable desktop rectangle, excluding the Windows taskbar."""
    if sys.platform == "win32":
        try:
            class _Rect(ctypes.Structure):
                _fields_ = [("left", ctypes.c_long), ("top", ctypes.c_long), ("right", ctypes.c_long), ("bottom", ctypes.c_long)]
            rect = _Rect()
            if ctypes.windll.user32.SystemParametersInfoW(0x0030, 0, ctypes.byref(rect), 0) and rect.right > rect.left and rect.bottom > rect.top:
                return rect.left, rect.top, rect.right, rect.bottom
        except Exception:
            pass
    return 0, 0, 1920, 1080


import tkinter as tk
from tkinter import messagebox, ttk

try:
    # Pillow is only used to draw anti-aliased surfaces and icons.  Keeping
    # the fallback means the source still starts if Pillow is unavailable in
    # a development environment; the packaged app includes it.
    from PIL import Image, ImageDraw, ImageTk

    _PIL_OK = True
except Exception:  # pragma: no cover - development fallback
    Image = ImageDraw = ImageTk = None  # type: ignore[assignment]
    _PIL_OK = False

# Tk variables call into Tcl when finalized. Python's garbage collector may
# run in the IMAP worker thread, so an unreferenced variable must never be
# finalized there. Keeping these tiny objects for the process lifetime avoids
# a rare cross-thread Tcl stall; the count grows only with pages the user opens.
_TK_VARIABLE_KEEPALIVE: list[Any] = []


def keep_tk_variable(variable: tk.Variable) -> tk.Variable:
    _TK_VARIABLE_KEEPALIVE.append(variable)
    return variable


APP_NAME = "Mail Island"
APP_DIR = os.path.join(os.environ.get("APPDATA", os.path.expanduser("~/.config")), "MailIsland")
CONFIG_PATH = os.path.join(APP_DIR, "config.json")
CONFIG_LOCK = threading.RLock()
AUTOSTART_RUN_KEY = r"Software\Microsoft\Windows\CurrentVersion\Run"
AUTOSTART_VALUE_NAME = "Mail Island"
AUTOSTART_ARG = "--autostart"


def app_resource_path(name: str) -> str:
    """Locate a bundled asset both in source runs and PyInstaller one-file runs."""
    base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base, name)


APP_ICON_PATH = app_resource_path("mail_island.ico")

# Personal Microsoft accounts only. The application (client) ID is a public
# identifier, not a secret; no client secret is stored in this desktop app.
OUTLOOK_CLIENT_ID = os.environ.get("MAIL_ISLAND_OUTLOOK_CLIENT_ID", "").strip()
OUTLOOK_SCOPE = "offline_access openid profile email https://outlook.office.com/IMAP.AccessAsUser.All"
OUTLOOK_AUTHORIZE_URL = "https://login.microsoftonline.com/consumers/oauth2/v2.0/devicecode"
OUTLOOK_TOKEN_URL = "https://login.microsoftonline.com/consumers/oauth2/v2.0/token"
OUTLOOK_PROVIDER = "Outlook.com（微软登录）"

# Midnight palette.  Surfaces are deliberately layered (window → card → inset)
# instead of drawing every rectangle in the same near-black colour.
BG = "#0a1020"
PANEL = "#121c31"
PANEL_2 = "#18253e"
PANEL_3 = "#20304d"
BORDER = "#263754"
DIVIDER = "#1a2942"
TEXT = "#f3f6ff"
MUTED = "#93a2bd"
SUBTLE = "#637392"
ACCENT = "#7f8cff"
ACCENT_HOVER = "#929dff"
ACCENT_2 = "#5eead4"
DANGER = "#ff8191"
WARNING_BG = "#2d1f2b"
CODE_BG = "#102c36"

# Window material (Windows 11).  The foreground stays opaque; the native
# Acrylic backdrop supplies the soft blur behind the rounded window.
GLASS_DEFAULT_ENABLED = True
GLASS_DEFAULT_OPACITY = 98
GLASS_MIN_OPACITY = 90
GLASS_MAX_OPACITY = 100
GLASS_TINT_RGB = (8, 18, 34)

PROVIDER_STYLE: dict[str, dict[str, str]] = {
    "gmail": {"label": "Gmail", "color": "#ff8c82"},
    "qq": {"label": "QQ 邮箱", "color": "#62ccff"},
    "outlook": {"label": "Outlook.com", "color": "#88a8ff"},
    "other": {"label": "其他邮箱", "color": "#b7a3ff"},
}
MAIN_WIDTH = 460
CARD_WIDTH = 418
MAIN_MIN_WIDTH = 420
MAIN_MAX_WIDTH = 900
MAIN_MIN_HEIGHT = 420
RESIZE_GRIP = 22
RECENT_LIMIT = 20

PROVIDERS: dict[str, dict[str, Any]] = {
    "Gmail": {"host": "imap.gmail.com", "port": 993, "folder": "INBOX"},
    OUTLOOK_PROVIDER: {"host": "outlook.office365.com", "port": 993, "folder": "INBOX", "oauth": True},
    "QQ 邮箱": {"host": "imap.qq.com", "port": 993, "folder": "INBOX"},
    "163 邮箱": {"host": "imap.163.com", "port": 993, "folder": "INBOX"},
    "自定义 IMAP": {"host": "", "port": 993, "folder": "INBOX"},
}


def _native_set_rounded(hwnd: int) -> bool:
    """Use DWM's anti-aliased rounded clip on an undecorated Win11 window."""
    if sys.platform != "win32":
        return False
    try:
        preference = ctypes.c_int(2)  # DWMWCP_ROUND
        setter = ctypes.windll.dwmapi.DwmSetWindowAttribute
        setter.argtypes = [ctypes.c_void_p, ctypes.c_uint, ctypes.c_void_p, ctypes.c_uint]
        setter.restype = ctypes.c_long
        return int(setter(hwnd, 33, ctypes.byref(preference), ctypes.sizeof(preference))) == 0
    except (AttributeError, OSError, ValueError):
        return False


def _native_set_acrylic(hwnd: int, enabled: bool, tint_rgb: tuple[int, int, int] = GLASS_TINT_RGB) -> bool:
    """Enable/disable the native Acrylic material on one native window."""
    if sys.platform != "win32":
        return False
    try:
        class AccentPolicy(ctypes.Structure):
            _fields_ = [("accent_state", ctypes.c_int), ("accent_flags", ctypes.c_int), ("gradient_color", ctypes.c_uint), ("animation_id", ctypes.c_int)]

        class CompositionData(ctypes.Structure):
            _fields_ = [("attribute", ctypes.c_int), ("data", ctypes.c_void_p), ("size_of_data", ctypes.c_size_t)]

        if enabled:
            red, green, blue = tint_rgb
            # GradientColor is 0xAABBGGRR for ACCENT_ENABLE_ACRYLICBLURBEHIND.
            tint = 0xFF000000 | (blue << 16) | (green << 8) | red
            policy = AccentPolicy(4, 2, tint, 0)
        else:
            policy = AccentPolicy(0, 0, 0, 0)
        data = CompositionData(19, ctypes.cast(ctypes.byref(policy), ctypes.c_void_p), ctypes.sizeof(policy))
        setter = ctypes.windll.user32.SetWindowCompositionAttribute
        setter.argtypes = [ctypes.c_void_p, ctypes.POINTER(CompositionData)]
        setter.restype = ctypes.c_int
        return bool(setter(hwnd, ctypes.byref(data)))
    except (AttributeError, OSError, ValueError):
        return False


def _native_dark_titlebar(hwnd: int) -> bool:
    """Ask DWM to draw a standard caption in dark mode when supported."""
    if sys.platform != "win32":
        return False
    try:
        enabled = ctypes.c_int(1)
        setter = ctypes.windll.dwmapi.DwmSetWindowAttribute
        setter.argtypes = [ctypes.c_void_p, ctypes.c_uint, ctypes.c_void_p, ctypes.c_uint]
        setter.restype = ctypes.c_long
        return int(setter(hwnd, 20, ctypes.byref(enabled), ctypes.sizeof(enabled))) == 0
    except (AttributeError, OSError, ValueError):
        return False


class TrayIcon:
    """Native Windows notification-area icon with no third-party dependency.

    A hidden native top-level window receives clicks while Tk keeps pumping the
    UI loop.  It is intentionally not HWND_MESSAGE: Windows broadcasts the
    TaskbarCreated notification to top-level windows, so Explorer restarts can
    re-register the icon.  Closing the widget therefore hides it instead of
    ending the process; the tray menu can show it again or explicitly quit.
    """

    _WM_TRAY = 0x8000 + 0x21
    _WM_LBUTTONUP = 0x0202
    _WM_LBUTTONDBLCLK = 0x0203
    _WM_RBUTTONUP = 0x0205
    _WM_CONTEXTMENU = 0x007B
    _NIF_MESSAGE = 0x01
    _NIF_ICON = 0x02
    _NIF_TIP = 0x04
    _NIM_ADD = 0
    _NIM_DELETE = 2

    def __init__(self, root: tk.Tk, tooltip: str, on_show: Callable[[], None], on_menu: Callable[[], None]) -> None:
        self.root = root
        self.on_show = on_show
        self.on_menu = on_menu
        self.hwnd: Optional[int] = None
        self.visible = False
        self._pending: queue.SimpleQueue[Callable[[], None]] = queue.SimpleQueue()
        self._alive = True
        self._poll_job: Optional[str] = None
        self._nid: Any = None
        self._hwnd_proc: Any = None
        self._h_instance: Any = None
        self._taskbar_created = 0
        self._class_name = f"MailIslandTrayMessage_{os.getpid()}"
        if sys.platform != "win32":
            return
        try:
            from ctypes import wintypes

            self._user32 = ctypes.windll.user32
            self._shell32 = ctypes.windll.shell32
            self._kernel32 = ctypes.windll.kernel32
            user32 = self._user32

            class GUID(ctypes.Structure):
                _fields_ = [("Data1", wintypes.DWORD), ("Data2", wintypes.WORD), ("Data3", wintypes.WORD), ("Data4", ctypes.c_ubyte * 8)]

            class NOTIFYICONDATAW(ctypes.Structure):
                _fields_ = [
                    ("cbSize", wintypes.DWORD),
                    ("hWnd", wintypes.HWND),
                    ("uID", wintypes.UINT),
                    ("uFlags", wintypes.UINT),
                    ("uCallbackMessage", wintypes.UINT),
                    ("hIcon", wintypes.HICON),
                    ("szTip", wintypes.WCHAR * 128),
                    ("dwState", wintypes.DWORD),
                    ("dwStateMask", wintypes.DWORD),
                    ("szInfo", wintypes.WCHAR * 256),
                    ("uVersion", wintypes.UINT),
                    ("szInfoTitle", wintypes.WCHAR * 64),
                    ("dwInfoFlags", wintypes.DWORD),
                    ("guidItem", GUID),
                    ("hBalloonIcon", wintypes.HICON),
                ]

            class WNDCLASSEXW(ctypes.Structure):
                _fields_ = [
                    ("cbSize", wintypes.UINT),
                    ("style", wintypes.UINT),
                    ("lpfnWndProc", ctypes.c_void_p),
                    ("cbClsExtra", ctypes.c_int),
                    ("cbWndExtra", ctypes.c_int),
                    ("hInstance", wintypes.HINSTANCE),
                    ("hIcon", wintypes.HICON),
                    ("hCursor", wintypes.HICON),
                    ("hbrBackground", ctypes.c_void_p),
                    ("lpszMenuName", wintypes.LPCWSTR),
                    ("lpszClassName", wintypes.LPCWSTR),
                    ("hIconSm", wintypes.HICON),
                ]

            self._nid_type = NOTIFYICONDATAW
            kernel32 = self._kernel32
            kernel32.GetModuleHandleW.argtypes = [wintypes.LPCWSTR]
            kernel32.GetModuleHandleW.restype = ctypes.c_void_p
            self._h_instance = kernel32.GetModuleHandleW(None)
            self._use_user32_function = ctypes.WINFUNCTYPE(ctypes.c_ssize_t, ctypes.c_void_p, wintypes.UINT, ctypes.c_size_t, ctypes.c_ssize_t)

            user32.DefWindowProcW.argtypes = [ctypes.c_void_p, wintypes.UINT, ctypes.c_size_t, ctypes.c_ssize_t]
            user32.DefWindowProcW.restype = ctypes.c_ssize_t
            user32.RegisterWindowMessageW.argtypes = [wintypes.LPCWSTR]
            user32.RegisterWindowMessageW.restype = wintypes.UINT

            def window_proc(hwnd: int, message: int, wparam: int, lparam: int) -> int:
                try:
                    if message == self._WM_TRAY:
                        event = int(lparam) & 0xFFFF
                        if event in (self._WM_LBUTTONUP, self._WM_LBUTTONDBLCLK):
                            self._dispatch(self.on_show)
                            return 0
                        if event in (self._WM_RBUTTONUP, self._WM_CONTEXTMENU):
                            self._dispatch(self.on_menu)
                            return 0
                    elif self._taskbar_created and message == self._taskbar_created:
                        # Explorer was restarted; register the icon again.
                        if self.visible and self._nid is not None:
                            self._shell32.Shell_NotifyIconW(self._NIM_ADD, ctypes.byref(self._nid))
                        return 0
                    elif message == 0x0002:  # WM_DESTROY
                        return 0
                except Exception:
                    pass
                return int(user32.DefWindowProcW(hwnd, message, wparam, lparam))

            self._hwnd_proc = self._use_user32_function(window_proc)
            self._taskbar_created = user32.RegisterWindowMessageW("TaskbarCreated")
            wndclass = WNDCLASSEXW()
            wndclass.cbSize = ctypes.sizeof(WNDCLASSEXW)
            wndclass.style = 0
            wndclass.lpfnWndProc = ctypes.cast(self._hwnd_proc, ctypes.c_void_p)
            wndclass.hInstance = self._h_instance
            wndclass.lpszClassName = self._class_name
            user32.RegisterClassExW.argtypes = [ctypes.POINTER(WNDCLASSEXW)]
            user32.RegisterClassExW.restype = wintypes.ATOM
            atom = user32.RegisterClassExW(ctypes.byref(wndclass))
            if not atom:
                return
            user32.CreateWindowExW.argtypes = [wintypes.DWORD, wintypes.LPCWSTR, wintypes.LPCWSTR, wintypes.DWORD, ctypes.c_int, ctypes.c_int, ctypes.c_int, ctypes.c_int, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p]
            user32.CreateWindowExW.restype = ctypes.c_void_p
            # A hidden top-level helper (no WS_VISIBLE, WS_EX_TOOLWINDOW) stays
            # out of the taskbar and Alt+Tab but can receive the broadcast
            # TaskbarCreated notification; message-only windows cannot.
            self.hwnd = user32.CreateWindowExW(0x00000080, self._class_name, "MailIslandTray", 0, 0, 0, 0, 0, None, None, self._h_instance, None)
            if not self.hwnd:
                return
            user32.LoadImageW.argtypes = [ctypes.c_void_p, wintypes.LPCWSTR, wintypes.UINT, ctypes.c_int, ctypes.c_int, wintypes.UINT]
            user32.LoadImageW.restype = wintypes.HICON
            hicon = user32.LoadImageW(None, APP_ICON_PATH, 1, 0, 0, 0x0010)
            if not hicon:
                hicon = user32.LoadIconW(None, ctypes.c_void_p(32512))
            self._h_icon = hicon
            nid = NOTIFYICONDATAW()
            nid.cbSize = ctypes.sizeof(NOTIFYICONDATAW)
            nid.hWnd = self.hwnd
            nid.uID = 1
            nid.uFlags = self._NIF_MESSAGE | self._NIF_ICON | self._NIF_TIP
            nid.uCallbackMessage = self._WM_TRAY
            nid.hIcon = hicon
            nid.szTip = tooltip[:127]
            self._nid = nid
            self._shell32.Shell_NotifyIconW.argtypes = [wintypes.DWORD, ctypes.c_void_p]
            self._shell32.Shell_NotifyIconW.restype = wintypes.BOOL
            self.visible = bool(self._shell32.Shell_NotifyIconW(self._NIM_ADD, ctypes.byref(nid)))
            if not self.visible:
                self.hwnd = None
            else:
                self._poll_job = root.after(80, self._drain)
        except Exception:
            self.visible = False

    def _dispatch(self, callback: Callable[[], None]) -> None:
        # Called by our Win32 window procedure while Tk's event loop is active.
        # Do not re-enter Tcl from this ctypes callback.  Only enqueue here;
        # the Tk thread runs the user action from _drain on its next tick.
        self._pending.put(callback)

    def _drain(self) -> None:
        self._poll_job = None
        if not self._alive:
            return
        try:
            while True:
                try:
                    callback = self._pending.get_nowait()
                except queue.Empty:
                    break
                try:
                    callback()
                except Exception:
                    pass
            if self._alive:
                self._poll_job = self.root.after(80, self._drain)
        except (tk.TclError, RuntimeError):
            pass

    def destroy(self) -> None:
        self._alive = False
        if self._poll_job:
            try:
                self.root.after_cancel(self._poll_job)
            except tk.TclError:
                pass
            self._poll_job = None
        if self.visible and self._nid is not None:
            try:
                self._shell32.Shell_NotifyIconW(self._NIM_DELETE, ctypes.byref(self._nid))
            except Exception:
                pass
        self.visible = False
        if self.hwnd and sys.platform == "win32":
            try:
                self._user32.DestroyWindow(self.hwnd)
                self._user32.UnregisterClassW(self._class_name, self._h_instance)
            except Exception:
                pass
        self.hwnd = None


def mailbox_kind(provider: str, auth_type: str = "") -> str:
    """Group configured accounts into the three main mailbox families."""
    if auth_type == "outlook_oauth" or provider in (OUTLOOK_PROVIDER, "Outlook / Microsoft 365"):
        return "outlook"
    if provider == "Gmail":
        return "gmail"
    if provider.startswith("QQ"):
        return "qq"
    return "other"


def account_key(provider: str, email: str) -> str:
    return f"{provider}|{email.strip().lower()}"


def ellipsize(text: str, limit: int) -> str:
    """Keep a single line inside its allocated cell regardless of server text."""
    value = re.sub(r"\s+", " ", str(text or "")).strip()
    return value if len(value) <= limit else value[: max(1, limit - 1)].rstrip() + "…"


_INVISIBLE = re.compile(r"[\s\u00a0\u200b-\u200f\u202a-\u202e\u2060\ufeff]+")


def cleaned_secret(value: str) -> str:
    """Remove pasted grouping spaces/invisible characters from app passwords."""
    return _INVISIBLE.sub("", str(value or ""))


def normalize_mail_credentials(provider: str, email: str, password: str) -> tuple[str, str]:
    """Validate local credential shape before IMAP sends fragile LOGIN syntax.

    Gmail and QQ both issue machine-generated ASCII app credentials.  Copying
    them from a browser often introduces grouping spaces, newlines or NBSPs;
    those caused Gmail's ``BAD Failed to parse your command`` response.  We
    normalise only those known formats and give actionable local guidance for
    other input instead of passing raw Unicode/control characters to IMAP.
    """
    address = str(email or "").strip()
    if not address or any(ord(ch) > 126 or ord(ch) < 33 for ch in address) or address.count("@") != 1:
        raise ValueError("邮箱地址格式不正确：请填写完整的半角英文邮箱地址，前后不要带空格或引号。")
    if provider == "Gmail":
        secret = cleaned_secret(password)
        if not re.fullmatch(r"[A-Za-z0-9]{16}", secret):
            raise ValueError(
                "Gmail 应用专用密码格式不正确：应为 16 位英文字母（通常为小写）。\n"
                "请到 Google 账号的“应用专用密码”页面生成；不要填 Google 登录密码、邮箱地址或带汉字的文本。"
            )
        return address, secret
    if provider.startswith("QQ"):
        secret = cleaned_secret(password)
        if not re.fullmatch(r"[A-Za-z0-9]{16}", secret):
            raise ValueError("QQ 邮箱授权码格式不正确：应为 16 位字母或数字。请先在 QQ 邮箱网页版开启 IMAP 并生成授权码，不要填 QQ 密码。")
        return address, secret
    secret = str(password or "").strip()
    if any(ord(ch) < 32 or ord(ch) == 127 for ch in secret):
        raise ValueError("应用密码中包含不可见的换行或控制字符，请重新复制粘贴。")
    if not secret:
        raise ValueError("请输入应用密码或授权码。")
    return address, secret


@dataclass
class Account:
    name: str
    provider: str
    email: str
    password: str
    host: str
    port: int = 993
    folder: str = "INBOX"
    enabled: bool = True
    auth_type: str = "password"
    refresh_token: str = ""
    access_token: str = ""
    token_expires_at: float = 0.0
    client_id: str = ""


@dataclass
class MailItem:
    uid: str
    account: str
    provider: str
    sender: str
    subject: str
    preview: str
    received: str
    code: str = ""
    link: str = ""
    is_demo: bool = False
    received_ts: float = 0.0
    body: str = ""
    links: list[str] = field(default_factory=list)


def ensure_app_dir() -> None:
    os.makedirs(APP_DIR, exist_ok=True)


def load_config() -> dict[str, Any]:
    with CONFIG_LOCK:
        ensure_app_dir()
        if not os.path.exists(CONFIG_PATH):
            return {"poll_seconds": 60, "accounts": [], "first_run": True}
        try:
            with open(CONFIG_PATH, "r", encoding="utf-8") as f:
                data = json.load(f)
            data.setdefault("poll_seconds", 60)
            data.setdefault("accounts", [])
            return data
        except (OSError, json.JSONDecodeError):
            return {"poll_seconds": 60, "accounts": [], "first_run": True}


def save_config(config: dict[str, Any]) -> None:
    with CONFIG_LOCK:
        ensure_app_dir()
        tmp = CONFIG_PATH + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(config, f, ensure_ascii=False, indent=2)
        os.replace(tmp, CONFIG_PATH)


def autostart_command() -> str:
    """Return the per-user Run command for this exact copy of the app.

    The registry value is intentionally kept outside config.json: Windows is
    the source of truth for whether the login entry actually exists.  Frozen
    builds register their own exe; source runs register pythonw + this script.
    """
    if getattr(sys, "frozen", False):
        executable = os.path.abspath(sys.executable)
    else:
        executable = os.path.abspath(sys.executable)
        if os.name == "nt":
            pythonw = os.path.join(os.path.dirname(executable), "pythonw.exe")
            if os.path.isfile(pythonw):
                executable = pythonw
        script = os.path.abspath(__file__)
        return f'"{executable}" "{script}" {AUTOSTART_ARG}'
    return f'"{executable}" {AUTOSTART_ARG}'


def read_autostart_command() -> str:
    """Read the current user's login command; an absent value means disabled."""
    if winreg is None:
        return ""
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, AUTOSTART_RUN_KEY, 0, winreg.KEY_QUERY_VALUE) as key:
            value, _kind = winreg.QueryValueEx(key, AUTOSTART_VALUE_NAME)
            return value.strip() if isinstance(value, str) else ""
    except FileNotFoundError:
        return ""


def set_autostart_enabled(enabled: bool) -> None:
    """Create or remove only Mail Island's own HKCU login entry."""
    if winreg is None:
        raise OSError("此功能仅支持 Windows。")
    if enabled:
        with winreg.CreateKeyEx(winreg.HKEY_CURRENT_USER, AUTOSTART_RUN_KEY, 0, winreg.KEY_SET_VALUE) as key:
            winreg.SetValueEx(key, AUTOSTART_VALUE_NAME, 0, winreg.REG_SZ, autostart_command())
        return
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, AUTOSTART_RUN_KEY, 0, winreg.KEY_SET_VALUE) as key:
            winreg.DeleteValue(key, AUTOSTART_VALUE_NAME)
    except FileNotFoundError:
        pass


def sync_autostart_executable() -> None:
    """Keep an enabled entry pointing at the copy that is running now.

    This makes moving a portable exe recoverable: launch the moved copy once
    and its next login entry is updated.  A disabled entry is never created.
    """
    existing = read_autostart_command()
    if existing and existing != autostart_command():
        set_autostart_enabled(True)


class OAuthError(Exception):
    """An OAuth failure whose text is safe to display (never contains tokens)."""

    def __init__(self, message: str, code: str = ""):
        super().__init__(message)
        self.code = code


def _oauth_error_message(code: str, aadsts_code: str = "") -> str:
    configuration_messages = {
        "AADSTS700016": "Microsoft 找不到这个应用：请检查 Client ID 是否复制正确，且应用支持个人 Microsoft 账户。",
        "AADSTS7000218": "微软应用未允许公共客户端登录：请在应用注册的“身份验证 → 高级设置”中开启“允许公共客户端流”并保存后重试。",
    }
    if aadsts_code in configuration_messages:
        return configuration_messages[aadsts_code]
    messages = {
        "authorization_declined": "你已取消微软授权。",
        "expired_token": "登录代码已过期，请重新点击“使用 Microsoft 登录”。",
        "bad_verification_code": "登录代码无效或已过期，请重新获取。",
        "invalid_grant": "Microsoft 登录已失效或授权被撤销，请在设置中重新登录。",
        "invalid_client": "微软应用配置无效：请检查 Client ID，并确认该应用是面向个人 Microsoft 账户的公共客户端。",
        "unauthorized_client": "微软未允许此应用完成登录：请确认 Client ID 正确、应用支持个人微软账户，并开启“允许公共客户端流”。",
        "invalid_scope": "微软应用未获 IMAP 权限：请在应用注册中为 Office 365 Exchange Online 添加委派的 IMAP.AccessAsUser.All 权限。",
        "consent_required": "需要重新同意 Microsoft 授权，请重新点击登录。",
        "interaction_required": "Microsoft 需要你再次确认登录，请重新点击登录。",
        "access_denied": "Microsoft 授权被拒绝，请重新登录并同意读取邮件。",
    }
    if code in messages:
        return messages[code]
    return "Microsoft 登录未完成，请检查网络、应用注册权限后重试。"


def _oauth_post(url: str, fields: dict[str, str], timeout: int = 20) -> dict[str, Any]:
    """POST to Microsoft's fixed HTTPS endpoints; return the small JSON reply."""
    request = urllib.request.Request(
        url,
        data=urllib.parse.urlencode(fields).encode("utf-8"),
        headers={"Accept": "application/json", "Content-Type": "application/x-www-form-urlencoded", "User-Agent": "MailIsland/5.0"},
        method="POST",
    )
    try:
        with urllib.request.urlopen(request, timeout=timeout) as response:
            raw = response.read(262144)
    except urllib.error.HTTPError as exc:
        try:
            payload = json.loads(exc.read(262144).decode("utf-8", errors="replace"))
        except (OSError, ValueError):
            payload = {}
        code = str(payload.get("error", "")) if isinstance(payload, dict) else ""
        aadsts_code = ""
        if isinstance(payload, dict):
            match = re.search(r"AADSTS\d+", str(payload.get("error_description", "")))
            if match:
                aadsts_code = match.group(0)
            elif isinstance(payload.get("error_codes"), list) and payload["error_codes"]:
                aadsts_code = "AADSTS" + str(payload["error_codes"][0])
        raise OAuthError(_oauth_error_message(code, aadsts_code), code=code or f"http_{exc.code}") from None
    except (urllib.error.URLError, TimeoutError, OSError):
        raise OAuthError("无法连接 Microsoft 登录服务，请检查网络后重试。", code="network") from None
    try:
        payload = json.loads(raw.decode("utf-8"))
    except (UnicodeDecodeError, ValueError):
        raise OAuthError("Microsoft 登录服务返回了无法识别的响应。", code="invalid_response") from None
    if not isinstance(payload, dict):
        raise OAuthError("Microsoft 登录服务返回了无法识别的响应。", code="invalid_response")
    if payload.get("error"):
        code = str(payload["error"])
        raise OAuthError(_oauth_error_message(code), code=code)
    return payload


def request_outlook_device_code(email: str = "", client_id: Optional[str] = None) -> dict[str, Any]:
    """Start Microsoft's official device-code login for a personal account."""
    cid = (client_id or OUTLOOK_CLIENT_ID).strip()
    if not cid:
        raise OAuthError("此安装未配置 Microsoft 应用 Client ID，暂时无法登录 Outlook.com。", code="missing_client_id")
    fields = {"client_id": cid, "scope": OUTLOOK_SCOPE}
    if email.strip():
        fields["login_hint"] = email.strip()
    data = _oauth_post(OUTLOOK_AUTHORIZE_URL, fields)
    if not all(isinstance(data.get(key), str) and data.get(key) for key in ("device_code", "user_code", "verification_uri")):
        raise OAuthError("Microsoft 登录服务返回了不完整的设备代码响应。", code="invalid_response")
    return data


def poll_outlook_device_token(device: dict[str, Any], client_id: Optional[str] = None, cancel_event: Optional[threading.Event] = None) -> dict[str, Any]:
    """Wait for the user to finish the browser sign-in and return OAuth tokens."""
    cid = (client_id or OUTLOOK_CLIENT_ID).strip()
    interval = max(1, int(device.get("interval", 5)))
    deadline = time.monotonic() + max(1, int(device.get("expires_in", 900)))
    fields = {"grant_type": "urn:ietf:params:oauth:grant-type:device_code", "client_id": cid, "device_code": device["device_code"]}
    while True:
        if cancel_event is not None:
            if cancel_event.wait(interval):
                raise OAuthError("已取消 Microsoft 登录。", code="cancelled")
        else:
            time.sleep(interval)
        try:
            tokens = _oauth_post(OUTLOOK_TOKEN_URL, fields)
        except OAuthError as exc:
            if exc.code == "authorization_pending":
                if time.monotonic() >= deadline:
                    raise OAuthError(_oauth_error_message("expired_token"), code="expired_token") from None
                continue
            if exc.code == "slow_down":
                interval += 5
                continue
            raise
        if not isinstance(tokens.get("access_token"), str) or not tokens["access_token"]:
            raise OAuthError("Microsoft 没有返回访问令牌，请重新登录。", code="invalid_response")
        if not isinstance(tokens.get("refresh_token"), str) or not tokens["refresh_token"]:
            raise OAuthError("Microsoft 没有返回离线访问令牌，请重新登录并同意授权。", code="invalid_response")
        return tokens


def refresh_outlook_tokens(refresh_token: str, client_id: Optional[str] = None) -> dict[str, Any]:
    """Exchange a stored refresh token for a fresh IMAP access token."""
    cid = (client_id or OUTLOOK_CLIENT_ID).strip()
    if not cid:
        raise OAuthError("此安装未配置 Microsoft 应用 Client ID，请在设置中重新登录 Outlook.com。", code="missing_client_id")
    if not refresh_token:
        raise OAuthError("Outlook.com 尚未登录，请在设置中使用“Microsoft 登录”。", code="login_required")
    tokens = _oauth_post(OUTLOOK_TOKEN_URL, {"grant_type": "refresh_token", "client_id": cid, "refresh_token": refresh_token, "scope": OUTLOOK_SCOPE})
    if not isinstance(tokens.get("access_token"), str) or not tokens["access_token"]:
        raise OAuthError("Microsoft 没有返回访问令牌，请在设置中重新登录 Outlook.com。", code="invalid_response")
    return tokens


def outlook_identity(tokens: dict[str, Any], fallback_email: str) -> str:
    """Read the signed-in account name from the ID token; never persist the token."""
    try:
        payload = str(tokens.get("id_token", "")).split(".")[1]
        claims = json.loads(base64.urlsafe_b64decode(payload + "=" * (-len(payload) % 4)).decode("utf-8"))
        for key in ("preferred_username", "email", "upn"):
            value = claims.get(key)
            if isinstance(value, str) and "@" in value:
                return value
    except (IndexError, ValueError, UnicodeDecodeError, AttributeError, TypeError):
        pass
    return fallback_email.strip()


def decode_header(value: str | None) -> str:
    if not value:
        return ""
    parts = email.header.decode_header(value)
    out: list[str] = []
    for chunk, charset in parts:
        if isinstance(chunk, bytes):
            try:
                out.append(chunk.decode(charset or "utf-8", errors="replace"))
            except LookupError:
                out.append(chunk.decode("utf-8", errors="replace"))
        else:
            out.append(chunk)
    return "".join(out).strip()


def plain_text(message: Message) -> str:
    chunks: list[str] = []
    parts = message.walk() if message.is_multipart() else [message]
    for part in parts:
        content_type = part.get_content_type()
        disposition = str(part.get("Content-Disposition", ""))
        if content_type != "text/plain" or "attachment" in disposition.lower():
            continue
        payload = part.get_payload(decode=True)
        if payload is None:
            raw = part.get_payload()
            if isinstance(raw, str):
                chunks.append(raw)
            continue
        charset = part.get_content_charset() or "utf-8"
        chunks.append(payload.decode(charset, errors="replace"))
    if chunks:
        return "\n".join(chunks)
    # HTML-only messages still get a useful short preview.
    payload = message.get_payload(decode=True)
    if isinstance(payload, bytes):
        return re.sub(r"<[^>]+>", " ", payload.decode("utf-8", errors="replace"))
    return ""


def _safe_mail_link(raw: str) -> str:
    """Return a browser-safe absolute link, or an empty string.

    Message bodies are untrusted input.  Only web and mail links are exposed
    to the detail window; local files, scripts and custom URI handlers are
    deliberately ignored.
    """
    value = html_module.unescape(str(raw or "")).strip().replace("\r", "").replace("\n", "")
    if not value:
        return ""
    if value.startswith("//"):
        value = "https:" + value
    elif value.lower().startswith("www."):
        value = "https://" + value
    while value:
        before = value
        value = value.rstrip(".,;:!?，。；：！？、")
        closing = {"(": ")", "[": "]", "{": "}", "）": "（", "】": "【", "》": "《", "」": "「", "』": "『"}
        if value and value[-1] in closing.values():
            closer = value[-1]
            opener = next(k for k, v in closing.items() if v == closer)
            if value.count(closer) > value.count(opener):
                value = value[:-1]
        if value == before:
            break
    try:
        parsed = urllib.parse.urlsplit(value)
    except ValueError:
        return ""
    scheme = parsed.scheme.lower()
    if scheme == "mailto":
        return value if len(value) > len("mailto:") else ""
    if scheme not in ("http", "https") or not parsed.netloc:
        return ""
    return value


_PLAIN_LINK_RE = re.compile(r"(?i)(?:https?://|www\.)[^\s<>\"']+")
_INLINE_LINK_RE = re.compile(r"(?i)(?:https?://|www\.|mailto:)[^\s<>\"']+")


class _HTMLMailTextParser(HTMLParser):
    """Extract readable mail text and anchor targets without rendering HTML."""

    _SKIP = {"head", "script", "style", "template"}
    _BLOCKS = {"p", "div", "section", "article", "header", "footer", "table", "tr", "blockquote", "pre", "h1", "h2", "h3", "h4", "h5", "h6"}

    def __init__(self) -> None:
        super().__init__(convert_charrefs=True)
        self.chunks: list[str] = []
        self.links: list[str] = []
        self._skip_depth = 0

    def handle_starttag(self, tag: str, attrs: list[tuple[str, Optional[str]]]) -> None:
        tag = tag.lower()
        if tag in self._SKIP:
            self._skip_depth += 1
            return
        if self._skip_depth:
            return
        values = {str(k).lower(): str(v or "") for k, v in attrs}
        if tag == "a":
            link = _safe_mail_link(values.get("href", ""))
            if link:
                self.links.append(link)
        elif tag == "br":
            self.chunks.append("\n")
        elif tag == "li":
            self.chunks.append("\n• ")
        elif tag in self._BLOCKS:
            self.chunks.append("\n")
        elif tag in ("td", "th"):
            self.chunks.append(" ")
        elif tag == "img" and values.get("alt", "").strip():
            self.chunks.append(values["alt"].strip() + " ")

    def handle_startendtag(self, tag: str, attrs: list[tuple[str, Optional[str]]]) -> None:
        self.handle_starttag(tag, attrs)

    def handle_endtag(self, tag: str) -> None:
        tag = tag.lower()
        if tag in self._SKIP:
            self._skip_depth = max(0, self._skip_depth - 1)
            return
        if self._skip_depth:
            return
        if tag in self._BLOCKS:
            self.chunks.append("\n")

    def handle_data(self, data: str) -> None:
        if not self._skip_depth and data:
            self.chunks.append(data)


def _html_mail_text(raw_html: str) -> tuple[str, list[str]]:
    parser = _HTMLMailTextParser()
    try:
        parser.feed(raw_html)
        parser.close()
    except Exception:
        pass
    normalised = "".join(parser.chunks).replace("\r\n", "\n").replace("\r", "\n").replace("\xa0", " ")
    lines: list[str] = []
    for raw_line in normalised.split("\n"):
        line = re.sub(r"[ \t\f\v]+", " ", raw_line).strip()
        if not line:
            if lines and lines[-1] != "":
                lines.append("")
            continue
        lines.append(line)
    while lines and not lines[-1]:
        lines.pop()
    return "\n".join(lines), parser.links


def _decode_mail_part(part: Message) -> str:
    try:
        payload = part.get_payload(decode=True)
    except Exception:
        payload = None
    if payload is None:
        try:
            raw = part.get_payload()
        except Exception:
            raw = ""
        return raw if isinstance(raw, str) else ""
    charset = part.get_content_charset() or "utf-8"
    try:
        return payload.decode(charset, errors="replace")
    except (LookupError, TypeError):
        return payload.decode("utf-8", errors="replace")


def extract_mail_content(message: Message) -> tuple[str, list[str]]:
    """Return the complete readable body and safe links for the detail view.

    Both MIME alternatives are inspected for links.  Plain text is preferred
    for display when available; HTML-only messages are converted to readable
    text without executing or fetching any of their markup.
    """
    plain: list[str] = []
    markup: list[str] = []
    parts = message.walk() if message.is_multipart() else [message]
    for part in parts:
        try:
            ctype = part.get_content_type()
            if ctype not in ("text/plain", "text/html"):
                continue
            if str(part.get("Content-Disposition", "")).lower().startswith("attachment") or part.get_filename():
                continue
            decoded = _decode_mail_part(part)
        except Exception:
            continue
        if ctype == "text/plain":
            if decoded.strip():
                plain.append(decoded)
        elif decoded.strip():
            markup.append(decoded)
    html_text = ""
    links: list[str] = []
    for raw_html in markup:
        text, found = _html_mail_text(raw_html)
        if text and not html_text:
            html_text = text
        links.extend(found)
    display = "\n\n".join(chunk.strip() for chunk in plain if chunk.strip()).strip()
    if not display:
        display = html_text.strip()
    # Plain-text mail commonly contains inline URLs; include those too.
    for match in _PLAIN_LINK_RE.finditer(display):
        links.append(match.group(0))
    unique: list[str] = []
    seen: set[str] = set()
    for raw in links:
        link = _safe_mail_link(raw)
        if link and link not in seen:
            seen.add(link)
            unique.append(link)
    return display[:200000], unique[:32]


def find_code(subject: str, body: str) -> str:
    text = f"{subject}\n{body}"
    keyword = r"(?:验证码|校验码|verification\s*code|security\s*code|otp|code)"
    numeric = re.search(keyword + r"\D{0,16}(\d{4,8})(?!\d)", text, re.I)
    if numeric:
        return numeric.group(1)
    alpha = re.search(keyword + r"\D{0,16}([A-Z0-9]{4,8}(?:[- ][A-Z0-9]{2,8})?)\b", text, re.I)
    if alpha:
        candidate = re.sub(r"\s+", "", alpha.group(1)).strip("- ")
        if 4 <= len(candidate) <= 10:
            return candidate
    for match in re.finditer(r"(?<![\dA-Z])\d{4,8}(?![\dA-Z])", text, re.I):
        candidate = match.group(0)
        # Avoid common years, dates and long order numbers.
        if candidate in {"2024", "2025", "2026", "2027", "123456", "654321"}:
            continue
        return candidate
    return ""


def normalized_accounts(raw: list[dict[str, Any]]) -> list[Account]:
    accounts: list[Account] = []
    for item in raw:
        try:
            provider = item.get("provider", "自定义 IMAP")
            # Migrate the old display name if an early version saved it.
            if provider == "Outlook / Microsoft 365":
                provider = OUTLOOK_PROVIDER
            email = str(item.get("email", "")).strip()
            password = str(item.get("password", "") or "")
            if provider in ("Gmail", "QQ 邮箱"):
                # Repair grouping whitespace in credentials saved by older
                # versions without altering any other kind of password.
                password = cleaned_secret(password)
            accounts.append(Account(
                name=item.get("name") or item.get("email", "邮箱"),
                provider=provider,
                email=email,
                password=password,
                host=item.get("host") or PROVIDERS.get(provider, {}).get("host", ""),
                port=int(item.get("port", 993)),
                folder=item.get("folder", "INBOX"),
                enabled=bool(item.get("enabled", True)),
                auth_type="outlook_oauth" if provider == OUTLOOK_PROVIDER else item.get("auth_type", "password"),
                refresh_token=item.get("refresh_token", "") if provider == OUTLOOK_PROVIDER else "",
                client_id=str(item.get("client_id") or "") if provider == OUTLOOK_PROVIDER else "",
            ))
        except (TypeError, ValueError):
            continue
    return accounts


def friendly_mail_error(account: Account, exc: BaseException) -> str:
    """Translate IMAP transport failures into short, non-secret UI guidance."""
    if isinstance(exc, ValueError):
        return str(exc)
    raw = str(exc).lower()
    if isinstance(exc, (socket.gaierror, ssl.SSLError, TimeoutError, socket.timeout)) or "timed out" in raw or "getaddrinfo" in raw or "certificate" in raw:
        if "timed out" in raw or isinstance(exc, (TimeoutError, socket.timeout)):
            return "连接邮箱服务器超时，请检查网络后重试。"
        if isinstance(exc, ssl.SSLError) or "certificate" in raw or "ssl" in raw:
            return "安全连接失败：请检查系统时间、服务器地址和端口（通常为 993）。"
        return "找不到邮箱服务器，请检查网络连接或 IMAP 服务器地址。"
    if is_transient_mail_error(exc):
        if isinstance(exc, OAuthError):
            return str(exc)
        return "连接邮箱服务器暂时中断，请检查网络；恢复后会自动重连。"
    kind = mailbox_kind(account.provider, account.auth_type)
    auth_failed = isinstance(exc, imaplib.IMAP4.error) or any(part in raw for part in ("auth", "login", "credential", "password"))
    if kind == "gmail":
        if auth_failed:
            return "Gmail 登录失败：请重新生成 16 位 Google 应用专用密码，并确认该账号已开启两步验证。填写应用专用密码，不是 Google 登录密码。"
        return "暂时无法读取 Gmail：请检查网络、文件夹名称以及该账号的 IMAP 是否可用。"
    if kind == "qq":
        if auth_failed:
            return "QQ 邮箱登录失败：请先在网页邮箱开启 IMAP，再填写 16 位授权码，不要填 QQ 密码。"
        return "暂时无法读取 QQ 邮箱：请检查网络、IMAP 服务器地址和文件夹名称。"
    if kind == "outlook":
        if isinstance(exc, OAuthError):
            return str(exc)
        if auth_failed:
            return "Outlook.com 邮箱验证未通过，请在设置中重新登录 Microsoft 账户。"
        return "暂时无法读取 Outlook.com：请检查网络和文件夹名称后重试。"
    if auth_failed:
        return "邮箱登录失败：请确认填写的是应用专用密码或授权码，而不是网页登录密码。"
    return "暂时无法读取该邮箱：请检查服务器地址、端口、网络和文件夹名称。"


def is_transient_mail_error(exc: BaseException) -> bool:
    """Whether a failure is a network hiccup that is worth retrying by itself.

    Authentication rejections need the user's attention.  Dropped sockets,
    TLS handshake timeouts and IMAP server shutdowns, on the other hand, are
    routinely seen on long-lived Gmail sessions and usually recover on the
    next connection.  Keep those separate so the worker can retry quickly
    without flashing a red "check your password" warning.
    """
    if isinstance(exc, (socket.timeout, TimeoutError, ConnectionError, ssl.SSLError, socket.gaierror, EOFError)):
        return True
    if isinstance(exc, imaplib.IMAP4.abort):
        return True
    if isinstance(exc, OAuthError):
        return exc.code in ("network", "invalid_response", "temporarily_unavailable", "server_error") or exc.code.startswith("http_5") or exc.code == "http_429"
    raw = str(exc).lower()
    markers = (
        "timed out", "timeout", "temporarily unavailable", "too many simultaneous",
        "try again", "rate limit", "rate exceeded", "server busy", "service unavailable", "connection reset",
        "connection closed", "socket error", "eof occurred", "unexpected eof", "broken pipe",
    )
    if any(marker in raw for marker in markers):
        return True
    return isinstance(exc, OSError) and not isinstance(exc, ValueError)


class ImapLiveMonitor:
    """Low-latency, read-only mailbox monitor used beside the normal fetcher.

    It keeps one authenticated IMAP connection alive and sends a tiny STATUS
    heartbeat every two seconds.  When the server reports that MESSAGES grew,
    the fetcher is woken immediately to download and display the new mail.

    This is intentionally independent of optional IMAP extensions: some
    servers advertise IDLE but do not reliably push new mail to this client.
    A persistent, read-only heartbeat is broadly supported.  Only the normal
    fetcher downloads messages; this monitor never changes flags or content.
    """

    HEARTBEAT_SECONDS = 2.0
    MAX_RECONNECT_SECONDS = 12.0

    def __init__(self, account: Account, on_change: Callable[[], None], stop_event: threading.Event) -> None:
        self.account = account
        self.on_change = on_change
        self.stop_event = stop_event
        self.thread: Optional[threading.Thread] = None
        self.connected = False
        self.events = 0
        self.last_error = ""
        self.last_change_at = 0.0
        self._client: Optional[imaplib.IMAP4_SSL] = None
        self._client_lock = threading.Lock()

    def start(self) -> None:
        self.thread = threading.Thread(target=self._run, name="Mail-Island-Live", daemon=True)
        self.thread.start()

    def close(self) -> None:
        self.stop_event.set()
        with self._client_lock:
            client = self._client
        sock = getattr(client, "sock", None) if client is not None else None
        if sock is not None:
            try:
                sock.shutdown(socket.SHUT_RDWR)
            except OSError:
                pass

    def _set_client(self, client: Optional[imaplib.IMAP4_SSL]) -> None:
        with self._client_lock:
            self._client = client

    @staticmethod
    def _close_client(client: Optional[imaplib.IMAP4_SSL]) -> None:
        if client is None:
            return
        try:
            client.logout()
        except Exception:
            try:
                client.shutdown()
            except Exception:
                pass

    def _connect(self) -> tuple[imaplib.IMAP4_SSL, int]:
        account = self.account
        timeout = self.HEARTBEAT_SECONDS * 5 + 3.0
        client = imaplib.IMAP4_SSL(account.host, account.port, timeout=timeout)
        try:
            login_email, login_password = normalize_mail_credentials(account.provider, account.email, account.password)
            client.login(login_email, login_password)
            status, data = client.select(account.folder or "INBOX", readonly=True)
            if status != "OK":
                raise imaplib.IMAP4.error("cannot select mailbox")
            exists = int(data[0]) if data and data[0] else 0
            return client, exists
        except Exception:
            try:
                client.shutdown()
            except Exception:
                pass
            raise

    @staticmethod
    def _message_count_from(client: imaplib.IMAP4_SSL, folder: str) -> int:
        status, data = client.status(client._quote(folder), "(MESSAGES UIDNEXT)")
        if status != "OK":
            raise imaplib.IMAP4.abort("STATUS heartbeat was rejected")
        raw = b" ".join(item for item in (data or []) if isinstance(item, bytes))
        match = re.search(rb"\bMESSAGES\s+(\d+)", raw, re.IGNORECASE)
        if not match:
            raise imaplib.IMAP4.abort("STATUS heartbeat had no message count")
        return int(match.group(1))

    def _run(self) -> None:
        failures = 0
        while not self.stop_event.is_set():
            client: Optional[imaplib.IMAP4_SSL] = None
            error = False
            try:
                client, baseline = self._connect()
                self._set_client(client)
                self.connected = True
                self.last_error = ""
                failures = 0
                while not self.stop_event.is_set():
                    current = self._message_count_from(client, self.account.folder or "INBOX")
                    if current > baseline:
                        self.events += 1
                        self.last_change_at = time.monotonic()
                        self.on_change()
                    baseline = current
                    if self.stop_event.wait(self.HEARTBEAT_SECONDS):
                        break
            except Exception as exc:
                error = True
                if not self.stop_event.is_set():
                    self.last_error = type(exc).__name__
                    failures += 1
            finally:
                self.connected = False
                self._set_client(None)
                self._close_client(client)
            if self.stop_event.is_set():
                return
            if error:
                self.stop_event.wait(min(self.MAX_RECONNECT_SECONDS, 0.6 * (2 ** min(failures - 1, 5))))


class MailFetcher:
    RETRY_INITIAL_SECONDS = 3.0
    RETRY_MAX_SECONDS = 30.0
    MIN_POLL_SECONDS = 20.0

    def __init__(self, accounts: list[Account], result_queue: queue.Queue[dict[str, Any]], token_updated: Optional[Callable[[str, str], None]] = None, recent_limit: int = RECENT_LIMIT):
        self.accounts = accounts
        self.result_queue = result_queue
        self.token_updated = token_updated
        self.recent_limit = recent_limit
        self.stop_event = threading.Event()
        self._idle_wake = threading.Event()
        self.idle_watchers: list[ImapLiveMonitor] = []
        self.thread: Optional[threading.Thread] = None
        self._failures: dict[str, int] = {}
        self._next_due: dict[str, float] = {}
        self._cached_items: dict[str, list[MailItem]] = {}

    def start(self, poll_seconds: int) -> None:
        self.thread = threading.Thread(target=self._loop, args=(poll_seconds,), daemon=True)
        self.thread.start()
        # Password-based QQ / Gmail / IMAP accounts get a lightweight live
        # monitor so changes are picked up within seconds.  OAuth accounts
        # still use normal scheduled polling as before.
        for account in self.accounts:
            if not account.enabled or account.auth_type == "outlook_oauth":
                continue
            watcher = ImapLiveMonitor(account, self._idle_wake.set, self.stop_event)
            self.idle_watchers.append(watcher)
            watcher.start()

    def stop(self) -> None:
        self.stop_event.set()
        self._idle_wake.set()
        for watcher in self.idle_watchers:
            watcher.close()

    def _loop(self, poll_seconds: int) -> None:
        first = True
        while not self.stop_event.is_set():
            interval = max(self.MIN_POLL_SECONDS, float(poll_seconds))
            forced = False
            if not first and self._idle_wake.is_set():
                self._idle_wake.clear()
                forced = True
            self._poll(first, interval, force=forced)
            first = False
            now = time.monotonic()
            enabled = [account_key(a.provider, a.email) for a in self.accounts if a.enabled]
            if enabled:
                wait = min(self._next_due.get(key, now + interval) for key in enabled) - now
                wait = max(0.05, min(wait, interval))
            else:
                wait = max(self.MIN_POLL_SECONDS, interval)
            deadline = time.monotonic() + wait
            while not self.stop_event.is_set() and not self._idle_wake.is_set():
                remaining = deadline - time.monotonic()
                if remaining <= 0:
                    break
                self.stop_event.wait(min(0.2, remaining))

    def _poll(self, first: bool, poll_interval: float = 60.0, force: bool = False) -> None:
        if not self.accounts:
            self.result_queue.put({"type": "status", "text": "尚未添加邮箱，设置后即可开始收取"})
            return
        errors: list[dict[str, str]] = []
        total = sum(1 for a in self.accounts if a.enabled)
        for account in self.accounts:
            if not account.enabled:
                continue
            if self.stop_event.is_set():
                return
            key = account_key(account.provider, account.email)
            now = time.monotonic()
            if not first and not force and self._next_due.get(key, now) > now + 0.01:
                continue
            cached = list(self._cached_items.get(key, []))
            snapshot: dict[str, Any] = {
                "type": "account", "key": key, "first": first, "error": "", "items": cached,
                "notice": "", "retrying": False, "attempt": 0, "retry_seconds": 0,
            }
            try:
                items = self._fetch_account(account)
                self._cached_items[key] = list(items)
                self._failures[key] = 0
                self._next_due[key] = time.monotonic() + poll_interval
                snapshot.update(items=items, notice="", retrying=False, attempt=0, retry_seconds=0)
            except Exception as exc:  # network/auth failures should not kill the widget
                message = friendly_mail_error(account, exc)
                if is_transient_mail_error(exc):
                    attempt = self._failures.get(key, 0) + 1
                    self._failures[key] = attempt
                    delay = min(self.RETRY_MAX_SECONDS, self.RETRY_INITIAL_SECONDS * (2 ** min(attempt - 1, 8)))
                    self._next_due[key] = time.monotonic() + delay
                    snapshot.update(items=cached, notice=message, retrying=True, attempt=attempt, retry_seconds=max(1, int(round(delay))))
                else:
                    # Keep the last successful list visible under a real error
                    # card.  A configuration problem should not erase mail
                    # that was already fetched locally.
                    self._failures[key] = 0
                    self._next_due[key] = time.monotonic() + poll_interval
                    snapshot["error"] = message
                    errors.append({"key": key, "message": message})
            self.result_queue.put(snapshot)
        if not self.stop_event.is_set():
            self.result_queue.put({"type": "batch_done", "first": first, "errors": errors, "total": total, "at": time.time()})

    def _fetch_account(self, account: Account) -> list[MailItem]:
        oauth = account.auth_type == "outlook_oauth"
        host = account.host or PROVIDERS.get(account.provider, {}).get("host", "")
        port = account.port or int(PROVIDERS.get(account.provider, {}).get("port", 993))
        if not host or not account.email or (not oauth and not account.password):
            raise ValueError("账号参数不完整")
        if oauth and not account.refresh_token:
            raise OAuthError("Outlook.com 尚未登录，请在设置中点击“使用 Microsoft 登录”。", code="login_required")
        login_email, login_password = account.email, ""
        if not oauth:
            # Reject/correct fragile characters before they reach the server's
            # LOGIN parser (Gmail returns a raw "Failed to parse your command").
            login_email, login_password = normalize_mail_credentials(account.provider, account.email, account.password)
        client = imaplib.IMAP4_SSL(host, port, timeout=15)
        try:
            if oauth:
                token = self._outlook_access_token(account)
                auth_string = f"user={account.email}\x01auth=Bearer {token}\x01\x01".encode("utf-8")
                try:
                    client.authenticate("XOAUTH2", lambda _response: auth_string)
                except imaplib.IMAP4.abort:
                    # A dropped socket is not a rejected token.  Let it reach
                    # the automatic retry path instead of asking for a login.
                    raise
                except imaplib.IMAP4.error:
                    raise OAuthError("Outlook.com 邮箱验证未通过，请在设置中重新登录 Microsoft 账户。", code="imap_auth") from None
            else:
                client.login(login_email, login_password)
            client.select(account.folder or "INBOX", readonly=True)
            # Recent mail is requested with ALL; BODY.PEEK[] keeps every
            # message's read state untouched on the server.
            status, data = client.search(None, "ALL")
            if status != "OK" or not data:
                return []
            uids = data[0].split()[-max(1, self.recent_limit):]
            items: list[MailItem] = []
            account_id = account_key(account.provider, account.email)
            for uid_bytes in reversed(uids):
                uid = uid_bytes.decode("ascii", errors="ignore")
                status, fetched = client.fetch(uid_bytes, "(BODY.PEEK[])")
                if status != "OK" or not fetched:
                    continue
                raw = next((part[1] for part in fetched if isinstance(part, tuple) and isinstance(part[1], bytes)), None)
                if not raw:
                    continue
                message = email.message_from_bytes(raw, policy=email.policy.default)
                subject = decode_header(message.get("Subject")) or "无主题"
                sender = decode_header(message.get("From")) or account.email
                body, links = extract_mail_content(message)
                preview = re.sub(r"\s+", " ", body).strip()[:180] or "这封邮件没有可显示的文字内容"
                date_text = decode_header(message.get("Date"))
                received_ts = 0.0
                try:
                    parsed_date = email.utils.parsedate_to_datetime(date_text)
                    received_ts = parsed_date.timestamp() if parsed_date else 0.0
                except (TypeError, ValueError, OverflowError):
                    pass
                items.append(MailItem(
                    uid=f"{account_id}:{uid}",
                    account=account.name,
                    provider=account.provider,
                    sender=sender,
                    subject=subject,
                    preview=preview,
                    received=date_text,
                    code=find_code(subject, body),
                    received_ts=received_ts,
                    body=body,
                    links=links,
                ))
            items.sort(key=lambda item: item.received_ts, reverse=True)
            return items
        finally:
            try:
                client.logout()
            except Exception:
                pass

    def _outlook_access_token(self, account: Account) -> str:
        now = time.time()
        if account.access_token and now < account.token_expires_at - 120:
            return account.access_token
        tokens = refresh_outlook_tokens(account.refresh_token, account.client_id or None)
        account.access_token = tokens["access_token"]
        account.token_expires_at = now + max(60, int(tokens.get("expires_in", 3600)))
        new_refresh = tokens.get("refresh_token")
        if isinstance(new_refresh, str) and new_refresh and new_refresh != account.refresh_token:
            account.refresh_token = new_refresh
            if self.token_updated:
                self.token_updated(account.email, new_refresh)
        return account.access_token


def _round_points(x1: float, y1: float, x2: float, y2: float, radius: float) -> list[float]:
    """Points approximating a rounded rectangle for a Tk canvas polygon."""
    r = max(0.0, min(float(radius), (x2 - x1) / 2.0, (y2 - y1) / 2.0))
    points: list[float] = []
    for cx, cy, start in ((x2 - r, y1 + r, -90), (x2 - r, y2 - r, 0), (x1 + r, y2 - r, 90), (x1 + r, y1 + r, 180)):
        for step in range(7):
            angle = math.radians(start + step * 15)
            points.extend((cx + r * math.cos(angle), cy + r * math.sin(angle)))
    return points


_PHOTO_CACHE: dict[tuple[Any, ...], Any] = {}
_PHOTO_CACHE_ROOT: Any = None


def _photo_cache_key(key: tuple[Any, ...]) -> tuple[Any, ...]:
    global _PHOTO_CACHE_ROOT
    root = tk._default_root
    if root is not _PHOTO_CACHE_ROOT:
        _PHOTO_CACHE.clear()
        _PHOTO_CACHE_ROOT = root
    return (id(root),) + key


def _cached_photo(key: tuple[Any, ...], builder: Callable[[], Any]) -> Any:
    full_key = _photo_cache_key(key)
    photo = _PHOTO_CACHE.get(full_key)
    if photo is None:
        photo = builder()
        _PHOTO_CACHE[full_key] = photo
    return photo


def _rounded_photo(width: int, height: int, radius: float, fill: str, outline: str, stroke: int) -> Any:
    def build() -> Any:
        # Render large, then filter down.  Tk's polygon canvas has no
        # anti-aliasing on Windows; this gives curves real partial-coverage
        # edge pixels instead of visible stair-steps.
        quality = 4
        image = Image.new("RGBA", (width * quality, height * quality), (0, 0, 0, 0))
        draw = ImageDraw.Draw(image)
        box = (0, 0, width * quality - 1, height * quality - 1)
        r = max(0.0, min(float(radius), min(width, height) / 2.0)) * quality
        if outline and stroke > 0:
            draw.rounded_rectangle(box, radius=r, fill=fill, outline=outline, width=max(1, stroke * quality))
        else:
            draw.rounded_rectangle(box, radius=r, fill=fill)
        image = image.resize((width, height), Image.Resampling.LANCZOS)
        return ImageTk.PhotoImage(image)

    return _cached_photo(("rounded", width, height, round(float(radius), 2), fill, outline, stroke), build)


def _oval_photo(width: int, height: int, fill: str) -> Any:
    def build() -> Any:
        quality = 6
        image = Image.new("RGBA", (width * quality, height * quality), (0, 0, 0, 0))
        ImageDraw.Draw(image).ellipse((0, 0, width * quality - 1, height * quality - 1), fill=fill)
        image = image.resize((width, height), Image.Resampling.LANCZOS)
        return ImageTk.PhotoImage(image)

    return _cached_photo(("oval", width, height, fill), build)


def _stroke_round(draw: Any, points: list[tuple[float, float]], fill: str, width: int) -> None:
    """Polyline with round joins and round caps on a high-resolution image."""
    if not points:
        return
    draw.line(points, fill=fill, width=width, joint="curve")
    radius = width / 2.0
    for x, y in points:
        draw.ellipse((x - radius, y - radius, x + radius, y + radius), fill=fill)


def _icon_photo(name: str, size: int, color: str) -> Any:
    def build() -> Any:
        quality = 4
        side = max(8, int(size))
        canvas_size = side * quality
        image = Image.new("RGBA", (canvas_size, canvas_size), (0, 0, 0, 0))
        draw = ImageDraw.Draw(image)
        s = float(side)
        if name in ("chevron-down", "chevron-up"):
            ys = (0.415, 0.585) if name == "chevron-down" else (0.585, 0.415)
            pts = [((0.335 + 0.165 * i) * s * quality, ys[i % 2] * s * quality) for i in range(3)]
            _stroke_round(draw, pts, color, max(4, int(round(s * 0.060 * quality))))
        elif name == "close":
            stroke = max(4, int(round(s * 0.060 * quality)))
            for x0, y0, x1, y1 in ((0.345, 0.345, 0.655, 0.655), (0.655, 0.345, 0.345, 0.655)):
                _stroke_round(draw, [(x0 * s * quality, y0 * s * quality), (x1 * s * quality, y1 * s * quality)], color, stroke)
        elif name == "refresh":
            cx = cy = s * quality / 2.0
            radius = 0.275 * s * quality
            stroke = max(4, int(round(s * 0.058 * quality)))
            box = (cx - radius, cy - radius, cx + radius, cy + radius)
            draw.arc(box, start=48, end=328, fill=color, width=stroke)
            end_angle = math.radians(328)
            tangent_x, tangent_y = -math.sin(end_angle), math.cos(end_angle)
            px0 = cx + radius * math.cos(end_angle)
            py0 = cy + radius * math.sin(end_angle)
            normal_x, normal_y = math.cos(end_angle), math.sin(end_angle)
            arrow_len = s * 0.155 * quality
            half_base = s * 0.095 * quality
            tip = (px0 + tangent_x * arrow_len * 0.72, py0 + tangent_y * arrow_len * 0.72)
            back_x, back_y = px0 - tangent_x * arrow_len * 0.34, py0 - tangent_y * arrow_len * 0.34
            draw.polygon(
                [
                    tip,
                    (back_x + normal_x * half_base, back_y + normal_y * half_base),
                    (back_x - normal_x * half_base, back_y - normal_y * half_base),
                ],
                fill=color,
            )
        elif name == "gear":
            c = s * quality / 2.0
            outer_polygon: list[tuple[float, float]] = []
            for tooth in range(8):
                angle = tooth * math.pi / 4.0 - math.pi / 2.0
                ux, uy = math.cos(angle), math.sin(angle)
                vx, vy = -uy, ux
                for radial, spread in ((0.23, 0.082), (0.355, 0.058)):
                    for sign in (-1, 1):
                        rr = radial * s * quality
                        ss = sign * spread * s * quality
                        outer_polygon.append((c + rr * ux + ss * vx, c + rr * uy + ss * vy))
            draw.ellipse((c - 0.29 * s * quality, c - 0.29 * s * quality, c + 0.29 * s * quality, c + 0.29 * s * quality), fill=color)
            for tooth in range(8):
                angle = tooth * math.pi / 4.0 - math.pi / 2.0
                ux, uy = math.cos(angle), math.sin(angle)
                vx, vy = -uy, ux
                corners = []
                for radial, spread in ((0.22, 0.082), (0.365, 0.054)):
                    rr, ss = radial * s * quality, spread * s * quality
                    for sign in (-1, 1):
                        corners.append((c + rr * ux + sign * ss * vx, c + rr * uy + sign * ss * vy))
                # corners: inner-left, inner-right, outer-left, outer-right
                draw.polygon([corners[0], corners[1], corners[3], corners[2]], fill=color)
            hole = 0.105 * s * quality
            draw.ellipse((c - hole, c - hole, c + hole, c + hole), fill=(0, 0, 0, 0))
        image = image.resize((side, side), Image.Resampling.LANCZOS)
        return ImageTk.PhotoImage(image)

    return _cached_photo(("icon", name, int(size), color), build)


def _logo_photo(size: int) -> Any:
    def build() -> Any:
        quality = 4
        side = size * quality
        # Smooth diagonal gradient clipped to the same rounded-square mark.
        gradient = Image.new("RGBA", (side, side), (0, 0, 0, 0))
        pixels = gradient.load()
        top = (124, 137, 255)
        bottom = (73, 190, 240)
        for yy in range(side):
            mix = yy / max(1, side - 1)
            color_rgba = tuple(int(round(top[i] * (1.0 - mix) + bottom[i] * mix)) for i in range(3)) + (255,)
            for xx in range(side):
                pixels[xx, yy] = color_rgba
        mask = Image.new("L", (side, side), 0)
        design_to_pixels = quality * size / 48.0
        md = ImageDraw.Draw(mask)
        md.rounded_rectangle((2 * design_to_pixels, 2 * design_to_pixels, 46 * design_to_pixels, 46 * design_to_pixels), radius=15 * design_to_pixels, fill=255)
        image = Image.new("RGBA", (side, side), (0, 0, 0, 0))
        image.paste(gradient, (0, 0), mask)
        draw = ImageDraw.Draw(image)
        # Soft highlight toward the upper-left gives the tile depth without blur.
        glow = Image.new("RGBA", (side, side), (0, 0, 0, 0))
        gd = ImageDraw.Draw(glow)
        gd.ellipse((3 * design_to_pixels, -6 * design_to_pixels, 35 * design_to_pixels, 25 * design_to_pixels), fill=(255, 255, 255, 27))
        glow.putalpha(Image.composite(glow.getchannel("A"), Image.new("L", (side, side), 0), mask))
        image = Image.alpha_composite(image, glow)
        draw = ImageDraw.Draw(image)
        def q(value: float) -> float:
            return value * design_to_pixels
        draw.rounded_rectangle((q(12), q(16), q(36), q(33)), radius=q(4), fill=(255, 255, 255, 255))
        flap_width = max(2, int(round(q(2.35))))
        _stroke_round(draw, [(q(14.5), q(18.3)), (q(24), q(25.0)), (q(33.5), q(18.3))], "#6576ef", flap_width)
        image = image.resize((size, size), Image.Resampling.LANCZOS)
        return ImageTk.PhotoImage(image)

    return _cached_photo(("logo", int(size)), build)


def _empty_art_photo(size: int, tint: str) -> Any:
    def build() -> Any:
        quality = 4
        side = size * quality
        factor = size * quality / 76.0
        image = Image.new("RGBA", (side, side), (0, 0, 0, 0))
        draw = ImageDraw.Draw(image)
        def q(value: float) -> float:
            return value * factor
        draw.rounded_rectangle((q(4), q(4), q(72), q(72)), radius=q(24), fill="#111d34", outline=DIVIDER, width=max(1, int(round(q(1)))))
        draw.rounded_rectangle((q(20), q(25), q(56), q(49)), radius=q(7), fill=PANEL_2, outline=tint, width=max(1, int(round(q(1.5)))))
        _stroke_round(draw, [(q(23), q(29)), (q(38), q(40)), (q(53), q(29))], tint, max(2, int(round(q(2)))))
        image = image.resize((size, size), Image.Resampling.LANCZOS)
        return ImageTk.PhotoImage(image)

    return _cached_photo(("empty-art", int(size), tint), build)


def draw_oval(canvas: tk.Canvas, x1: float, y1: float, x2: float, y2: float, *, fill: str) -> int:
    if not _PIL_OK:
        return canvas.create_oval(x1, y1, x2, y2, fill=fill, outline="")
    width, height = max(1, int(round(x2 - x1))), max(1, int(round(y2 - y1)))
    photo = _oval_photo(width + 1, height + 1, fill)
    return canvas.create_image(int(round(x1)), int(round(y1)), anchor="nw", image=photo)


def draw_round_rect(canvas: tk.Canvas, x1: float, y1: float, x2: float, y2: float, radius: float, *, fill: str, outline: str = "", width: int = 0) -> int:
    width_px = int(round(x2 - x1)) + 1
    height_px = int(round(y2 - y1)) + 1
    if _PIL_OK and width_px >= 7 and height_px >= 7:
        photo = _rounded_photo(width_px, height_px, radius, fill, outline, int(width) if outline else 0)
        return canvas.create_image(int(round(x1)), int(round(y1)), anchor="nw", image=photo)
    return canvas.create_polygon(_round_points(x1, y1, x2, y2, radius), fill=fill, outline=outline or fill, width=max(1, width) if outline else 0, joinstyle="round")


_UNSET = object()


class SoftButton(tk.Canvas):
    """Small rounded, hover-aware button with anti-aliased surfaces and icons."""

    def __init__(self, master: tk.Misc, text: str, command: Optional[Callable[[], None]] = None, *, width: int = 32, height: int = 30, fill: str = PANEL, fg: str = TEXT, hover_fill: Optional[str] = None, hover_fg: Optional[str] = None, outline: str = "", font: tuple[Any, ...] = ("Microsoft YaHei UI", 9), radius: Optional[float] = None, parent_bg: Optional[str] = None, icon: Optional[str] = None, icon_size: Optional[int] = None):
        self._parent_bg = parent_bg or str(master.cget("bg"))
        self._bw, self._bh = px(width), px(height)
        self._brad = radius if radius is not None else min(width, height) / 2
        self._text = text
        self._icon = icon
        self._icon_size = icon_size
        self._command = command
        self._fill, self._fg, self._outline = fill, fg, outline
        self._hover_fill = hover_fill or PANEL_2
        self._hover_fg = hover_fg or fg
        self._font = font
        self._hover = False
        super().__init__(master, width=self._bw, height=self._bh, bg=self._parent_bg, highlightthickness=0, bd=0, relief="flat", cursor="hand2" if command else "arrow")
        self.bind("<Enter>", self._enter)
        self.bind("<Leave>", self._leave)
        if command:
            self.bind("<Button-1>", self._invoke)
        self._paint()

    def _paint(self) -> None:
        self.delete("all")
        draw_round_rect(self, 0, 0, self._bw - 1, self._bh - 1, px(self._brad), fill=self._hover_fill if self._hover else self._fill, outline=self._outline, width=px(1) if self._outline else 0)
        color = self._hover_fg if self._hover else self._fg
        if self._icon and _PIL_OK:
            icon_size = self._icon_size or min(self._bw, self._bh)
            photo = _icon_photo(self._icon, icon_size, color)
            if self._text:
                item = self.create_text(self._bw / 2 + icon_size * 0.36, self._bh / 2 - px(0.5), text=self._text, fill=color, font=self._font, anchor="center")
                bounds = self.bbox(item)
                if bounds:
                    icon_x = bounds[0] - px(4) - photo.width() * 0.37
                    self.create_image(icon_x, self._bh / 2, image=photo)
            else:
                self.create_image(self._bw / 2, self._bh / 2, image=photo)
        else:
            self.create_text(self._bw / 2, self._bh / 2 - px(0.5), text=self._text, fill=color, font=self._font, anchor="center")

    def _enter(self, _event: tk.Event) -> None:
        if self._command:
            self._hover = True
            self._paint()

    def _leave(self, _event: tk.Event) -> None:
        self._hover = False
        self._paint()

    def _invoke(self, _event: tk.Event) -> None:
        if self._command:
            self._command()

    def update_style(self, *, text: Any = _UNSET, fill: Any = _UNSET, fg: Any = _UNSET, hover_fill: Any = _UNSET, hover_fg: Any = _UNSET, outline: Any = _UNSET, font: Any = _UNSET, icon: Any = _UNSET) -> None:
        if text is not _UNSET:
            self._text = str(text)
        if fill is not _UNSET:
            self._fill = fill
        if fg is not _UNSET:
            self._fg = fg
        if hover_fill is not _UNSET:
            self._hover_fill = hover_fill
        if hover_fg is not _UNSET:
            self._hover_fg = hover_fg
        if outline is not _UNSET:
            self._outline = outline
        if font is not _UNSET:
            self._font = font
        if icon is not _UNSET:
            self._icon = icon
        self._paint()


class MailboxTabs(tk.Canvas):
    def __init__(self, master: tk.Misc, command: Callable[[str], None], *, width: int = 428, height: int = 42):
        self._design_w, self._design_h = width, height
        self._pixel_width = px(width)
        super().__init__(master, width=px(width), height=px(height), bg=BG, highlightthickness=0, bd=0, cursor="hand2")
        self._command = command
        self.tabs = [("all", "全部", ACCENT), ("gmail", "Gmail", PROVIDER_STYLE["gmail"]["color"]), ("qq", "QQ", PROVIDER_STYLE["qq"]["color"]), ("outlook", "Outlook", PROVIDER_STYLE["outlook"]["color"])]
        self.selected = "all"
        self._hover: Optional[str] = None
        self.bind("<Motion>", self._motion)
        self.bind("<Leave>", lambda _e: self._set_hover(None))
        self.bind("<Button-1>", self._click)
        self._draw()

    def _tab_geometry(self) -> tuple[float, float, float]:
        gap = float(px(6))
        usable = self._pixel_width - 2 * px(1) - gap * (len(self.tabs) - 1)
        return gap, usable / len(self.tabs), px(1)

    def set_width_px(self, width: int) -> None:
        """Reflow the four tabs to a physical pixel width while resizing."""
        width = max(px(280), int(width))
        if width != self._pixel_width:
            self._pixel_width = width
            super().configure(width=width)
            self._draw()

    def _draw(self) -> None:
        self.delete("all")
        gap, tab_w, pad = self._tab_geometry()
        for index, (key, label, color) in enumerate(self.tabs):
            x1 = pad + index * (tab_w + gap)
            x2 = x1 + tab_w
            active = key == self.selected
            hovered = key == self._hover
            fill = "#1b2d4b" if active else ("#14223a" if hovered else "#101a2e")
            outline = color if active else (BORDER if hovered else "")
            draw_round_rect(self, x1, px(1), x2, px(self._design_h) - px(1), px(12), fill=fill, outline=outline, width=px(1) if outline else 0)
            cy = px(self._design_h) / 2
            dot_x = x1 + px(16)
            dot_color = color if active else (("#9aa8c0") if hovered else "#6d7c97")
            draw_oval(self, dot_x - px(3), cy - px(3), dot_x + px(3), cy + px(3), fill=dot_color)
            self.create_text(dot_x + px(10), cy - px(0.5), text=label, anchor="w", fill=TEXT if active else MUTED, font=("Segoe UI", 9, "bold" if active else "normal"))

    def _key_at(self, x: float) -> Optional[str]:
        gap, tab_w, pad = self._tab_geometry()
        for index, (key, _label, _color) in enumerate(self.tabs):
            x1 = pad + index * (tab_w + gap)
            if x1 <= x <= x1 + tab_w:
                return key
        return None

    def _set_hover(self, key: Optional[str]) -> None:
        if key != self._hover:
            self._hover = key
            self._draw()

    def _motion(self, event: tk.Event) -> None:
        self._set_hover(self._key_at(event.x))

    def _click(self, event: tk.Event) -> None:
        key = self._key_at(event.x)
        if key:
            self.set_selected(key)
            self._command(key)

    def set_selected(self, key: str) -> None:
        self.selected = key if any(item[0] == key for item in self.tabs) else "all"
        self._draw()


class OpacitySlider(tk.Canvas):
    """Small rounded slider matching the widget's dark visual language."""

    def __init__(self, parent: tk.Misc, value: int, minimum: int, maximum: int, on_change: Callable[[int], None], width: int = 385, height: int = 30):
        super().__init__(parent, width=px(width), height=px(height), bg=parent.cget("bg"), highlightthickness=0, bd=0, cursor="hand2", takefocus=0)
        self.minimum = int(minimum)
        self.maximum = int(maximum)
        self.value = max(self.minimum, min(self.maximum, int(value)))
        self.on_change = on_change
        self.enabled = True
        self._dragging = False
        self.bind("<Configure>", lambda _e: self._draw())
        self.bind("<Button-1>", self._on_press)
        self.bind("<B1-Motion>", self._on_drag)
        self.bind("<ButtonRelease-1>", self._on_release)
        self.bind("<MouseWheel>", self._on_wheel)
        self._draw()

    def _draw(self) -> None:
        try:
            self.delete("all")
            width = max(px(40), self.winfo_width() if self.winfo_width() > 1 else px(385))
            height = max(px(20), self.winfo_height() if self.winfo_height() > 1 else px(30))
            pad = px(9)
            cy = height / 2
            track_left, track_right = pad, width - pad
            radius = px(3.5)
            draw_round_rect(self, track_left, cy - radius, track_right, cy + radius, radius, fill="#1b2a45" if self.enabled else "#172033")
            frac = (self.value - self.minimum) / max(1, self.maximum - self.minimum)
            knob_x = track_left + frac * (track_right - track_left)
            if self.enabled and knob_x > track_left + px(1):
                draw_round_rect(self, track_left, cy - radius, knob_x, cy + radius, radius, fill=ACCENT)
            r = px(8)
            if self.enabled:
                draw_oval(self, knob_x - r - px(1.5), cy - r - px(1.5), knob_x + r + px(1.5), cy + r + px(1.5), fill="#172742")
                draw_oval(self, knob_x - r, cy - r, knob_x + r, cy + r, fill=ACCENT_HOVER)
                draw_oval(self, knob_x - px(2), cy - px(2), knob_x + px(2), cy + px(2), fill="#ffffff")
            else:
                draw_oval(self, knob_x - r, cy - r, knob_x + r, cy + r, fill=SUBTLE)
        except tk.TclError:
            pass

    def get(self) -> int:
        return int(self.value)

    def set_value(self, value: int) -> None:
        self.value = max(self.minimum, min(self.maximum, int(value)))
        self._draw()

    def set_enabled(self, enabled: bool) -> None:
        self.enabled = bool(enabled)
        self.configure(cursor="hand2" if self.enabled else "arrow")
        self._draw()

    def _from_x(self, x: float, notify: bool = True) -> None:
        if not self.enabled:
            return
        width = max(px(40), self.winfo_width())
        pad = px(9)
        frac = max(0.0, min(1.0, (x - pad) / max(1, width - 2 * pad)))
        value = int(round(self.minimum + frac * (self.maximum - self.minimum)))
        if value != self.value:
            self.value = value
            self._draw()
            if notify:
                self.on_change(self.value)

    def _on_press(self, event: tk.Event) -> None:
        self._dragging = True
        self._from_x(event.x)

    def _on_drag(self, event: tk.Event) -> None:
        if self._dragging:
            self._from_x(event.x)

    def _on_release(self, _event: tk.Event) -> None:
        self._dragging = False

    def _on_wheel(self, event: tk.Event) -> None:
        if self.enabled:
            value = max(self.minimum, min(self.maximum, self.value + (3 if event.delta > 0 else -3)))
            if value != self.value:
                self.value = value
                self._draw()
                self.on_change(self.value)


class SettingsWindow(tk.Toplevel):
    def __init__(self, parent: "MailIsland", config: dict[str, Any], provider_hint: Optional[str] = None, edit_account_key: Optional[str] = None):
        super().__init__(parent)
        # Build and measure the form while hidden.  Showing a Toplevel first
        # makes Windows paint it at its default origin before _fit_window can
        # centre it.
        self.withdraw()
        self.parent = parent
        self.config_data = config
        self.title("Mail Island 设置")
        self.configure(bg=BG)
        self.transient(parent)
        self.grab_set()
        self.protocol("WM_DELETE_WINDOW", self.destroy)
        self.bind("<Destroy>", self._on_window_destroyed, add="+")
        self.editing_key: Optional[str] = None
        self._build()
        accounts = [a for a in normalized_accounts(config.get("accounts", []))]
        initial = next((a for a in accounts if account_key(a.provider, a.email) == edit_account_key), None)
        initial_provider = provider_hint or (initial.provider if initial else "Gmail")
        if initial_provider not in PROVIDERS:
            initial_provider = "Gmail"
        if initial is not None:
            self._populate_from_account(initial)
        else:
            self.provider_var.set(initial_provider)
            self._provider_changed(update_server=True)
        self._fit_window()
        self.deiconify()
        self.update_idletasks()

    def _on_window_destroyed(self, event: tk.Event) -> None:
        if event.widget is self and getattr(self.parent, "_settings_window", None) is self:
            self.parent._settings_window = None

    def _fit_window(self) -> None:
        if not self.winfo_exists():
            return
        self.update_idletasks()
        work_left, work_top, work_right, work_bottom = _work_area()
        # The native title bar is outside Tk's client geometry on Windows.
        # Measure that offset once while the window is still hidden (or at
        # its very first layout).  Never move the dialog back to the origin
        # for measuring again: doing so on every provider change made the
        # whole settings window visibly flash toward the top-left.
        if not hasattr(self, "_frame_dx"):
            self.geometry("+0+0")
            self.update_idletasks()
            self._frame_dx = max(0, self.winfo_rootx())
            self._frame_dy = max(0, self.winfo_rooty())
        frame_dx, frame_dy = self._frame_dx, self._frame_dy
        content_width = max(px(560), self.content.winfo_reqwidth())
        content_height = max(px(280), self.content.winfo_reqheight())
        available_height = work_bottom - work_top
        max_height = max(px(240), available_height - frame_dy - px(12))
        needs_scroll = content_height > max_height
        width = content_width + (px(11) if needs_scroll else 0)
        height = min(content_height, max_height)
        if getattr(self, "_placed", False) and self.winfo_viewable():
            # Keep the dialog anchored while its contents grow/shrink.  Only
            # clamp it if the newly required height would leave the desktop.
            x, y = self._geometry_xy
            # rooty = geometry y + title-bar offset.  Keep the existing y
            # whenever the resized dialog still fits above the taskbar.
            y = max(work_top, min(y, max(work_top, work_bottom - height - frame_dy)))
        else:
            x = work_left + max(0, (work_right - work_left - width - frame_dx) // 2)
            y = work_top + max(0, (available_height - height - frame_dy) // 2)
            self._placed = True
        self._geometry_xy = (x, y)
        self.geometry(f"{width}x{height}+{x}+{y}")
        self.resizable(False, False)
        if needs_scroll:
            self.vscroll.grid()
        else:
            self.vscroll.grid_remove()
        self.update_idletasks()
        canvas_width = max(1, self.shell.winfo_width())
        self.shell.itemconfigure(self._content_item, width=canvas_width, height=content_height)
        self.shell.configure(scrollregion=(0, 0, canvas_width, content_height), yscrollincrement=px(34))
        self.shell.yview_moveto(0.0)
        self._on_settings_scroll(*self.shell.yview())

    def _on_settings_shell_configure(self, event: tk.Event) -> None:
        try:
            self.shell.itemconfigure(self._content_item, width=max(1, event.width))
            self.shell.configure(scrollregion=(0, 0, max(1, event.width), max(self.content.winfo_reqheight(), self.shell.winfo_reqheight())))
            self._on_settings_scroll(*self.shell.yview())
        except tk.TclError:
            pass

    def _on_settings_content_configure(self, _event: Any = None) -> None:
        try:
            self.shell.configure(scrollregion=(0, 0, max(1, self.shell.winfo_width()), max(1, self.content.winfo_reqheight())))
        except tk.TclError:
            pass

    def _on_settings_scroll(self, first: str, last: str) -> None:
        if not hasattr(self, "vscroll"):
            return
        self.vscroll.delete("all")
        if not self.vscroll.winfo_ismapped():
            return
        height = max(1, self.vscroll.winfo_height())
        try:
            lo, hi = float(first), float(last)
        except ValueError:
            return
        if lo <= 0.0001 and hi >= 0.9999:
            return
        track_x = px(5)
        draw_round_rect(self.vscroll, track_x - px(2), px(4), track_x + px(2), height - px(8), px(2), fill=DIVIDER)
        thumb_h = max(px(32), (hi - lo) * (height - px(8)))
        top = px(4) + lo * max(0, height - px(8) - thumb_h)
        draw_round_rect(self.vscroll, track_x - px(2), top, track_x + px(2), top + thumb_h, px(2), fill="#6179b8")

    def _on_settings_wheel(self, event: tk.Event) -> None:
        try:
            if not self.vscroll.winfo_ismapped():
                return
            delta = -1 if event.delta > 0 else 1
            self.shell.yview_scroll(delta * 2, "units")
        except tk.TclError:
            pass

    def _scroll_settings_from_pointer(self, event: tk.Event) -> None:
        try:
            if not self.vscroll.winfo_ismapped():
                return
            height = max(1, self.vscroll.winfo_height())
            lo, hi = self.shell.yview()
            thumb_h = min(height, max(px(32), (hi - lo) * (height - px(8))))
            span = max(1, height - px(8) - thumb_h)
            self.shell.yview_moveto(max(0.0, min(1.0, (event.y - px(4) - thumb_h / 2) / span)))
        except tk.TclError:
            pass

    def _label(self, parent: tk.Misc, text: str, row: int, col: int = 0) -> tk.Label:
        label = tk.Label(parent, text=text, bg=BG, fg=MUTED, font=("Microsoft YaHei UI", 9), anchor="w")
        label.grid(row=row, column=col, sticky="w", padx=(px(22) if col == 0 else px(8), px(8) if col == 0 else px(22)), pady=(px(9), px(3)))
        return label

    def _build(self) -> None:
        self.viewport = tk.Frame(self, bg=BG)
        self.viewport.pack(fill="both", expand=True)
        self.viewport.grid_columnconfigure(0, weight=1)
        self.viewport.grid_rowconfigure(0, weight=1)
        self.vscroll = tk.Canvas(self.viewport, bg=BG, width=px(11), highlightthickness=0, bd=0, cursor="hand2")
        self.vscroll.grid(row=0, column=1, sticky="ns")
        self.vscroll.grid_remove()
        self.vscroll.bind("<Button-1>", self._scroll_settings_from_pointer)
        self.vscroll.bind("<B1-Motion>", self._scroll_settings_from_pointer)
        self.shell = tk.Canvas(self.viewport, bg=BG, highlightthickness=0, bd=0, yscrollincrement=px(34))
        self.shell.grid(row=0, column=0, sticky="nsew")
        self.content = tk.Frame(self.shell, bg=BG)
        self._content_item = self.shell.create_window((0, 0), window=self.content, anchor="nw")
        self.shell.configure(yscrollcommand=self._on_settings_scroll)
        self.shell.bind("<Configure>", self._on_settings_shell_configure)
        self.content.bind("<Configure>", self._on_settings_content_configure)
        self.bind("<MouseWheel>", self._on_settings_wheel, add="+")

        heading = tk.Frame(self.content, bg=BG)
        heading.pack(fill="x", padx=px(24), pady=(px(22), 0))
        mark = tk.Canvas(heading, width=px(6), height=px(38), bg=BG, highlightthickness=0)
        draw_round_rect(mark, 0, px(3), px(6), px(35), px(3), fill=ACCENT)
        mark.pack(side="left", padx=(0, px(10)))
        titles = tk.Frame(heading, bg=BG)
        titles.pack(side="left")
        tk.Label(titles, text="邮箱管理", bg=BG, fg=TEXT, font=("Microsoft YaHei UI", 18, "bold")).pack(anchor="w")
        tk.Label(self.content, text="连接 QQ、Gmail 或 Outlook.com，随时切换查看各账号的近期邮件。", bg=BG, fg=MUTED, font=("Microsoft YaHei UI", 9)).pack(anchor="w", padx=px(24), pady=(px(6), px(8)))

        existing = self.config_data.get("accounts", [])
        if existing:
            section = tk.Frame(self.content, bg=BG)
            section.pack(fill="x", padx=px(24), pady=(px(4), px(6)))
            tk.Label(section, text=f"已配置账号  {len(existing)}", bg=BG, fg=ACCENT_2, font=("Microsoft YaHei UI", 9, "bold")).pack(anchor="w", pady=(0, px(5)))
            for raw in normalized_accounts(existing):
                self._account_row(section, raw)

        form_card = tk.Frame(self.content, bg=BG, highlightthickness=px(1), highlightbackground=BORDER)
        form_card.pack(fill="x", padx=px(24), pady=(px(8), px(4)))
        self.form_title = tk.Label(form_card, text="添加邮箱账号", bg=BG, fg=TEXT, font=("Microsoft YaHei UI", 11, "bold"))
        self.form_title.pack(anchor="w", padx=px(16), pady=(px(12), px(2)))
        form = tk.Frame(form_card, bg=BG)
        form.pack(fill="x", pady=(px(2), px(8)))
        form.columnconfigure(1, weight=1)
        self._label(form, "账户名称", 0)
        self.name_var = keep_tk_variable(tk.StringVar(value="我的邮箱"))
        self.name_entry = self._entry(form, self.name_var, 0)
        self._label(form, "邮箱类型", 1)
        self.provider_var = keep_tk_variable(tk.StringVar(value="Gmail"))
        self.provider = ttk.Combobox(form, textvariable=self.provider_var, values=["Gmail", "QQ 邮箱", OUTLOOK_PROVIDER, "163 邮箱", "自定义 IMAP"], state="readonly", style="Island.TCombobox", font=("Microsoft YaHei UI", 10))
        self.provider.grid(row=1, column=1, sticky="ew", padx=(px(8), px(20)), pady=(px(8), px(2)), ipady=px(3))
        self.provider.bind("<<ComboboxSelected>>", self._provider_changed)
        self._label(form, "邮箱地址", 2)
        self.email_var = keep_tk_variable(tk.StringVar())
        self._entry(form, self.email_var, 2)
        # The form deliberately keeps one stable layout for every provider.
        # Showing/hiding rows or changing labels here made Tk repaint the
        # complete settings canvas after a combobox selection, which appeared
        # as a flash even though the window never actually moved or resized.
        self.password_label = self._label(form, "应用密码 / 授权码", 3)
        self.password_var = keep_tk_variable(tk.StringVar())
        self.password_entry = self._entry(form, self.password_var, 3)
        self.password_entry.configure(show="•", disabledbackground=PANEL_2, disabledforeground=MUTED)
        self.credential_note = tk.Label(form, text="Gmail 填 16 位应用专用密码；QQ / 163 填授权码；Outlook 使用微软官方登录，无需填写。", bg=BG, fg=SUBTLE, font=("Microsoft YaHei UI", 8), justify="left", anchor="w", wraplength=px(315))
        self.credential_note.grid(row=4, column=1, sticky="w", padx=(px(8), px(20)), pady=(0, px(1)))
        self._label(form, "IMAP 服务器", 5)
        self.host_var = keep_tk_variable(tk.StringVar(value=PROVIDERS["Gmail"]["host"]))
        self._entry(form, self.host_var, 5)
        self._label(form, "端口", 6)
        self.port_var = keep_tk_variable(tk.StringVar(value="993"))
        self._entry(form, self.port_var, 6)
        self._label(form, "读取文件夹", 7)
        self.folder_var = keep_tk_variable(tk.StringVar(value="INBOX"))
        self._entry(form, self.folder_var, 7)
        self.ms_client_id_var = keep_tk_variable(tk.StringVar(value=str(self.config_data.get("outlook_client_id") or OUTLOOK_CLIENT_ID).strip()))
        self.client_id_label = self._label(form, "Microsoft Client ID", 8)
        self.client_id_entry = self._entry(form, self.ms_client_id_var, 8)
        self.client_id_note = tk.Label(form, text="仅 Outlook 微软登录需要；公开的应用标识，不是密码或密钥。", bg=BG, fg=SUBTLE, font=("Microsoft YaHei UI", 8), anchor="w")
        self.client_id_note.grid(row=9, column=1, sticky="w", padx=(px(8), px(20)), pady=(0, px(1)))

        options = tk.Frame(self.content, bg=BG)
        options.pack(fill="x", padx=px(24), pady=(px(8), px(2)))
        tk.Label(options, text="窗口行为", bg=BG, fg=MUTED, font=("Microsoft YaHei UI", 8)).pack(anchor="w")
        self.topmost_var = keep_tk_variable(tk.BooleanVar(value=self.parent.always_on_top))
        self.topmost_check = tk.Checkbutton(options, text="窗口始终置顶", variable=self.topmost_var, command=self._topmost_changed, bg=BG, fg=TEXT, activebackground=BG, activeforeground=TEXT, selectcolor=PANEL_2, font=("Microsoft YaHei UI", 9), highlightthickness=0, bd=0, cursor="hand2")
        self.topmost_check.pack(anchor="w", pady=(px(3), 0))
        tk.Label(options, text="关闭后，挂件可被其他窗口遮挡，并会在任务栏显示按钮，方便随时找回；也可点击标题栏的“置顶”恢复。", bg=BG, fg=SUBTLE, font=("Microsoft YaHei UI", 8), wraplength=px(490), justify="left").pack(anchor="w", pady=(px(1), 0))
        self.autostart_var = keep_tk_variable(tk.BooleanVar(value=bool(self.parent.auto_start)))
        self.autostart_check = tk.Checkbutton(options, text="开机自动启动（登录后静默驻留系统托盘）", variable=self.autostart_var, command=self._autostart_changed, bg=BG, fg=TEXT, activebackground=BG, activeforeground=TEXT, selectcolor=PANEL_2, font=("Microsoft YaHei UI", 9), highlightthickness=0, bd=0, cursor="hand2")
        self.autostart_check.pack(anchor="w", pady=(px(9), 0))
        tk.Label(options, text="开启后，登录系统时会自动在后台收信并弹出新邮件通知，不主动显示主窗口；关闭后立即移除本软件的启动项。", bg=BG, fg=SUBTLE, font=("Microsoft YaHei UI", 8), wraplength=px(490), justify="left").pack(anchor="w", pady=(px(1), 0))

        appearance = tk.Frame(self.content, bg=BG)
        appearance.pack(fill="x", padx=px(24), pady=(px(10), px(0)))
        tk.Label(appearance, text="窗口外观", bg=BG, fg=MUTED, font=("Microsoft YaHei UI", 8)).pack(anchor="w")
        glass_row = tk.Frame(appearance, bg=BG)
        glass_row.pack(fill="x", pady=(px(4), 0))
        self.glass_var = keep_tk_variable(tk.BooleanVar(value=self.parent.glass_enabled))
        self.glass_check = tk.Checkbutton(
            glass_row, text="圆角磨砂玻璃（半透明）", variable=self.glass_var, command=self._glass_toggled,
            bg=BG, fg=TEXT, activebackground=BG, activeforeground=TEXT, selectcolor=PANEL_2,
            font=("Microsoft YaHei UI", 9), highlightthickness=0, bd=0, cursor="hand2",
        )
        self.glass_check.pack(side="left")
        self.opacity_value = tk.Label(glass_row, text="", bg=BG, fg=ACCENT_2, font=("Microsoft YaHei UI", 9, "bold"))
        self.opacity_value.pack(side="right", padx=(px(8), 0))
        slider_row = tk.Frame(appearance, bg=BG)
        slider_row.pack(fill="x", pady=(px(3), 0))
        tk.Label(slider_row, text="不透明度", bg=BG, fg=MUTED, font=("Microsoft YaHei UI", 8)).pack(side="left", padx=(0, px(10)))
        self.opacity_slider = OpacitySlider(slider_row, self.parent.glass_opacity, GLASS_MIN_OPACITY, GLASS_MAX_OPACITY, self._glass_opacity_changed)
        self.opacity_slider.pack(side="left", fill="x", expand=True)
        tk.Label(appearance, text="磨砂玻璃仅影响挂件外观；调低不透明度会透出更多桌面背景。更改会立即生效并保存。", bg=BG, fg=SUBTLE, font=("Microsoft YaHei UI", 8), wraplength=px(490), justify="left").pack(anchor="w", pady=(px(2), 0))
        self._update_glass_controls()

        tk.Label(self.content, text="支持多个账号；默认只读取最近邮件，不会删除、改动或标记已读。凭据仅保存在本机。", bg=BG, fg=MUTED, justify="left", wraplength=px(505), font=("Microsoft YaHei UI", 8)).pack(anchor="w", padx=px(24), pady=(px(8), px(6)))
        button_row = tk.Frame(self.content, bg=BG)
        button_row.pack(fill="x", padx=px(24), pady=(px(2), px(16)))
        SoftButton(button_row, "取消", self.destroy, width=82, height=36, fill=PANEL, fg=TEXT, hover_fill=PANEL_2, outline=BORDER, font=("Microsoft YaHei UI", 9), parent_bg=BG).pack(side="right")
        self.save_button = SoftButton(button_row, "保存并连接", self._save, width=158, height=36, fill=ACCENT, fg="#091120", hover_fill=ACCENT_HOVER, hover_fg="#091120", font=("Microsoft YaHei UI", 9, "bold"), parent_bg=BG)
        self.save_button.pack(side="right", padx=(0, px(10)))

    def _account_row(self, parent: tk.Misc, account: Account) -> None:
        kind = mailbox_kind(account.provider, account.auth_type)
        color = PROVIDER_STYLE[kind]["color"]
        row = tk.Frame(parent, bg=PANEL, highlightthickness=px(1), highlightbackground=BORDER)
        row.pack(fill="x", pady=px(3))
        dot = tk.Canvas(row, width=px(8), height=px(8), bg=PANEL, highlightthickness=0)
        draw_oval(dot, 0, 0, px(7), px(7), fill=color)
        dot.pack(side="left", padx=(px(12), px(9)), pady=px(11))
        titles = tk.Frame(row, bg=PANEL)
        titles.pack(side="left", fill="x", expand=True, pady=px(5))
        tk.Label(titles, text=ellipsize(account.name or "未命名账号", 24), bg=PANEL, fg=TEXT, font=("Microsoft YaHei UI", 9, "bold"), anchor="w").pack(anchor="w")
        tk.Label(titles, text=ellipsize(f"{PROVIDER_STYLE[kind]['label']} · {account.email}", 44), bg=PANEL, fg=MUTED, font=("Microsoft YaHei UI", 8), anchor="w").pack(anchor="w")
        key = account_key(account.provider, account.email)
        SoftButton(row, "删除", lambda k=key: self._delete_account(k), width=54, height=27, fill=PANEL, fg=DANGER, hover_fill="#3a2230", hover_fg=DANGER, font=("Microsoft YaHei UI", 8), parent_bg=PANEL).pack(side="right", padx=(px(5), px(8)), pady=px(8))
        SoftButton(row, "编辑", lambda k=key: self._begin_edit(k), width=54, height=27, fill=PANEL_2, fg=TEXT, hover_fill=PANEL_3, font=("Microsoft YaHei UI", 8), parent_bg=PANEL).pack(side="right", pady=px(8))

    def _entry(self, parent: tk.Misc, variable: tk.StringVar, row: int) -> tk.Entry:
        entry = tk.Entry(parent, textvariable=variable, bg=PANEL_2, fg=TEXT, insertbackground=TEXT, relief="flat", bd=0, highlightthickness=px(1), highlightbackground=BORDER, highlightcolor=ACCENT, font=("Microsoft YaHei UI", 10))
        entry.grid(row=row, column=1, sticky="ew", padx=(px(8), px(20)), pady=(px(8), px(2)), ipady=px(6))
        return entry

    def _begin_edit(self, key: str) -> None:
        account = next((a for a in normalized_accounts(self.config_data.get("accounts", [])) if account_key(a.provider, a.email) == key), None)
        if account is not None:
            self._populate_from_account(account)

    def _populate_from_account(self, account: Account) -> None:
        self.editing_key = account_key(account.provider, account.email)
        self.form_title.configure(text="编辑邮箱账号")
        self.name_var.set(account.name)
        self.provider_var.set(account.provider if account.provider in PROVIDERS else OUTLOOK_PROVIDER)
        self.email_var.set(account.email)
        self.password_var.set(account.password)
        self.host_var.set(account.host)
        self.port_var.set(str(account.port))
        self.folder_var.set(account.folder)
        if account.client_id:
            self.ms_client_id_var.set(account.client_id)
        self._provider_changed(update_server=False)
        self.save_button.update_style(text="保存修改")
        self._fit_window()

    def _provider_changed(self, _event: Any = None, *, update_server: bool = True) -> None:
        # This is intentionally only a small in-place value update.  All rows
        # exist for every provider and the labels/notes never change, so Tk
        # does not rebuild the form or resize the window when the selection
        # changes.  In particular, do not call update(), update_idletasks()
        # or _fit_window() here: doing that from a real combobox callback
        # repainted the whole native window white for a few frames.
        self._apply_provider_fields(update_server=update_server)
        # All provider-dependent values are already committed above.  Flush
        # those few in-place edits together before returning to the native
        # message loop, so the next presented frame is the complete form.
        self.update_idletasks()

    def _apply_provider_fields(self, *, update_server: bool = True) -> None:
        info = PROVIDERS.get(self.provider_var.get(), {})
        if update_server:
            self.host_var.set(info.get("host", ""))
            self.port_var.set(str(info.get("port", 993)))
            self.folder_var.set(info.get("folder", "INBOX"))
        if info.get("oauth"):
            # Outlook uses the official device-code flow.  The credential row
            # stays in place (keeping the layout stable) but is disabled and
            # cleared because no password is ever requested or stored.
            self.password_var.set("")
            self.password_entry.configure(state="disabled")
            self.save_button.update_style(text="使用 Microsoft 登录")
        else:
            self.password_entry.configure(state="normal")
            self.save_button.update_style(text="保存修改" if self.editing_key else "保存并连接")

    def _topmost_changed(self) -> None:
        self.parent.set_topmost(self.topmost_var.get(), save=True)

    def _autostart_changed(self) -> None:
        wanted = bool(self.autostart_var.get())
        if not self.parent.set_autostart(wanted):
            self.autostart_var.set(bool(self.parent.auto_start))
        else:
            self.autostart_var.set(bool(self.parent.auto_start))

    def _update_glass_controls(self) -> None:
        enabled = bool(self.parent.glass_enabled)
        value = int(self.parent.glass_opacity)
        self.opacity_value.configure(text=f"{value}%" if enabled else "已关闭", fg=ACCENT_2 if enabled else MUTED)
        self.opacity_slider.set_value(value)
        self.opacity_slider.set_enabled(enabled)

    def _glass_toggled(self) -> None:
        self.parent.set_appearance(glass=bool(self.glass_var.get()), opacity=self.opacity_slider.get(), save=True)
        self._update_glass_controls()

    def _glass_opacity_changed(self, value: int) -> None:
        opacity = max(GLASS_MIN_OPACITY, min(GLASS_MAX_OPACITY, int(value)))
        self.parent.set_appearance(opacity=opacity, save=True)
        self._update_glass_controls()

    def _delete_account(self, key: str) -> None:
        account = next((a for a in normalized_accounts(self.config_data.get("accounts", [])) if account_key(a.provider, a.email) == key), None)
        if account is None:
            return
        if not messagebox.askyesno("移除邮箱账号", f"确定从本机移除“{account.name}”\n{account.email} 吗？\n\n只会删除挂件保存的本机配置，不会删除邮箱里的邮件。", parent=self):
            return
        with CONFIG_LOCK:
            accounts = self.config_data.get("accounts", [])
            self.config_data["accounts"] = [item for item in accounts if account_key(str(item.get("provider", "")), str(item.get("email", ""))) != key]
            save_config(self.config_data)
        self.destroy()
        self.parent.reload_accounts()

    def _save(self) -> None:
        provider = self.provider_var.get()
        if PROVIDERS.get(provider, {}).get("oauth"):
            self._start_outlook_login()
            return
        try:
            port = int(self.port_var.get() or 993)
            if not (1 <= port <= 65535):
                raise ValueError
        except ValueError:
            messagebox.showwarning("端口错误", "端口必须是 1～65535 之间的数字。", parent=self)
            return
        host = self.host_var.get().strip()
        if not host:
            messagebox.showwarning("信息不完整", "请输入 IMAP 服务器地址。", parent=self)
            return
        try:
            email, password = normalize_mail_credentials(provider, self.email_var.get(), self.password_var.get())
        except ValueError as exc:
            messagebox.showwarning("凭据格式需要检查", str(exc), parent=self)
            return
        item = asdict(Account(
            name=self.name_var.get().strip() or email,
            provider=provider,
            email=email,
            password=password,
            host=host,
            port=port,
            folder=self.folder_var.get().strip() or "INBOX",
        ))
        new_key = account_key(provider, email)
        with CONFIG_LOCK:
            accounts = self.config_data.setdefault("accounts", [])
            if self.editing_key:
                replaced = False
                for index, old in enumerate(accounts):
                    if account_key(str(old.get("provider", "")), str(old.get("email", ""))) == self.editing_key:
                        accounts[index] = item
                        replaced = True
                        break
                if not replaced:
                    accounts.append(item)
            else:
                existing_index = next((i for i, old in enumerate(accounts) if account_key(str(old.get("provider", "")), str(old.get("email", ""))) == new_key), None)
                if existing_index is None:
                    accounts.append(item)
                else:
                    accounts[existing_index] = item
            save_config(self.config_data)
        self.parent.reload_accounts()
        self.destroy()

    def _start_outlook_login(self) -> None:
        email = self.email_var.get().strip()
        if "@" not in email:
            messagebox.showwarning("邮箱地址不完整", "请输入完整的个人 Outlook.com 邮箱地址（例如 name@outlook.com）。", parent=self)
            return
        try:
            port = int(self.port_var.get() or 993)
            if not (1 <= port <= 65535):
                raise ValueError
        except ValueError:
            messagebox.showwarning("端口错误", "端口必须是 1～65535 之间的数字。", parent=self)
            return
        entered_client_id = self.ms_client_id_var.get().strip()
        if entered_client_id:
            try:
                self.ms_client_id_var.set(str(uuid.UUID(entered_client_id)))
            except (ValueError, AttributeError, TypeError):
                messagebox.showwarning("应用 ID 格式不正确", "Microsoft Client ID 是公开的应用标识，格式应为 8-4-4-4-12 的字符。\n请不要在这里填写密码或客户端密钥。", parent=self)
                self.client_id_entry.focus_set()
                return
        self.save_button.update_style(text="等待 Microsoft 登录…", fill=PANEL_2, fg=MUTED, hover_fill=PANEL_2)
        OutlookLoginDialog(self, email, self.ms_client_id_var.get().strip(), self._finish_outlook_login, self._outlook_login_cancelled)

    def _restore_save_button(self) -> None:
        if self.winfo_exists():
            self.save_button.update_style(text="使用 Microsoft 登录", fill=ACCENT, fg="#091120", hover_fill=ACCENT_HOVER)

    def _outlook_login_cancelled(self) -> None:
        self._restore_save_button()

    def _finish_outlook_login(self, tokens: dict[str, Any]) -> None:
        """Save only the long-lived refresh token locally after Microsoft approves."""
        try:
            email = outlook_identity(tokens, self.email_var.get())
            item = {
                "name": self.name_var.get().strip() or email,
                "provider": OUTLOOK_PROVIDER,
                "email": email,
                "password": "",
                "host": self.host_var.get().strip() or "outlook.office365.com",
                "port": int(self.port_var.get() or 993),
                "folder": self.folder_var.get().strip() or "INBOX",
                "enabled": True,
                "auth_type": "outlook_oauth",
                "refresh_token": tokens["refresh_token"],
                "client_id": self.ms_client_id_var.get().strip() or OUTLOOK_CLIENT_ID,
            }
            with CONFIG_LOCK:
                self.config_data["outlook_client_id"] = item["client_id"]
                accounts = self.config_data.setdefault("accounts", [])
                previous = next((a for a in accounts if a.get("auth_type") == "outlook_oauth" and a.get("email", "").lower() == email.lower()), None)
                if previous is None:
                    accounts.append(item)
                else:
                    previous.update(item)
                save_config(self.config_data)
            self.parent.reload_accounts()
            self.destroy()
        except Exception:
            if self.winfo_exists():
                self._restore_save_button()
                messagebox.showerror("保存失败", "无法保存 Outlook.com 登录信息，请检查本机配置目录权限后重试。", parent=self)


class OutlookLoginDialog(tk.Toplevel):
    """Non-blocking device-code login guidance; the user signs in in their browser."""

    def __init__(self, parent: SettingsWindow, email: str, client_id: str, on_success: Callable[[dict[str, Any]], None], on_cancel: Callable[[], None]):
        super().__init__(parent)
        self.email = email
        self.client_id = client_id
        self.on_success = on_success
        self.on_cancel = on_cancel
        self.events: queue.Queue[tuple[str, Any]] = queue.Queue()
        self.stop_event = threading.Event()
        self.finished = False
        self.user_code = ""
        self.verification_uri = ""
        self.title("Mail Island · Microsoft 登录")
        self.configure(bg=BG)
        self.transient(parent)
        self.protocol("WM_DELETE_WINDOW", self.cancel)
        self._build()
        self.update_idletasks()
        width = px(490)
        height = max(px(320), self.winfo_reqheight())
        x = max(0, (self.winfo_screenwidth() - width) // 2)
        self.geometry(f"{width}x{height}+{x}+{px(126)}")
        self.resizable(False, False)
        self.grab_set()
        threading.Thread(target=self._worker, daemon=True).start()
        self.after(100, self._process_events)

    def _build(self) -> None:
        tk.Label(self, text="连接 Outlook.com", bg=BG, fg=TEXT, font=("Microsoft YaHei UI", 17, "bold")).pack(anchor="w", padx=px(24), pady=(px(22), px(4)))
        tk.Label(self, text="使用 Microsoft 官方登录。你的密码只在微软页面输入，挂件不会接触或保存它。", bg=BG, fg=MUTED, font=("Microsoft YaHei UI", 9), justify="left", wraplength=px(440)).pack(anchor="w", padx=px(24), pady=(0, px(12)))
        card = tk.Frame(self, bg=PANEL, highlightthickness=px(1), highlightbackground=BORDER)
        card.pack(fill="x", padx=px(24))
        tk.Label(card, text="一次性登录代码", bg=PANEL, fg=MUTED, font=("Microsoft YaHei UI", 9)).pack(pady=(px(12), px(2)))
        self.code_var = keep_tk_variable(tk.StringVar(value="正在获取…"))
        tk.Label(card, textvariable=self.code_var, bg=PANEL, fg=ACCENT_2, font=("Consolas", 23, "bold")).pack(pady=(0, px(12)))
        self.status_var = keep_tk_variable(tk.StringVar(value="正在向 Microsoft 请求登录代码，请稍候。"))
        self.status_label = tk.Label(self, textvariable=self.status_var, bg=BG, fg=MUTED, font=("Microsoft YaHei UI", 9), justify="left", wraplength=px(440))
        self.status_label.pack(anchor="w", padx=px(24), pady=(px(14), px(4)))
        self.hint_label = tk.Label(self, text="点击下方按钮后，在微软页面粘贴代码并登录、同意读取邮件；完成后本窗口会自动关闭。", bg=BG, fg=SUBTLE, font=("Microsoft YaHei UI", 8), justify="left", wraplength=px(440))
        self.hint_label.pack(anchor="w", padx=px(24))
        row = tk.Frame(self, bg=BG)
        row.pack(fill="x", padx=px(24), pady=(px(14), px(18)))
        self.close_button = tk.Button(row, text="取消", command=self.cancel, bg=PANEL_2, fg=TEXT, activebackground=PANEL_3, activeforeground=TEXT, relief="flat", bd=0, padx=px(16), pady=px(9), cursor="hand2", font=("Microsoft YaHei UI", 9))
        self.close_button.pack(side="right", padx=(px(8), 0))
        self.open_button = tk.Button(row, text="复制代码并打开微软登录页", command=self._copy_and_open, bg=ACCENT, fg="#091120", activebackground=ACCENT_HOVER, activeforeground="#091120", disabledforeground=SUBTLE, relief="flat", bd=0, padx=px(16), pady=px(9), cursor="hand2", font=("Microsoft YaHei UI", 9, "bold"), state="disabled")
        self.open_button.pack(side="right")

    def _worker(self) -> None:
        try:
            device = request_outlook_device_code(self.email, client_id=self.client_id)
            if self.stop_event.is_set():
                return
            self.events.put(("code", device))
            tokens = poll_outlook_device_token(device, client_id=self.client_id, cancel_event=self.stop_event)
            if not self.stop_event.is_set():
                self.events.put(("tokens", tokens))
        except OAuthError as exc:
            if not self.stop_event.is_set():
                self.events.put(("error", str(exc)))
        except Exception:
            if not self.stop_event.is_set():
                self.events.put(("error", "Microsoft 登录未完成，请检查网络后重试。"))

    def _process_events(self) -> None:
        if self.finished or not self.winfo_exists():
            return
        try:
            while True:
                kind, payload = self.events.get_nowait()
                if kind == "code":
                    self._show_code(payload)
                elif kind == "tokens":
                    self.finished = True
                    self.stop_event.set()
                    try:
                        self.grab_release()
                    except tk.TclError:
                        pass
                    self.destroy()
                    self.on_success(payload)
                    return
                elif kind == "error":
                    self.code_var.set("—")
                    self.open_button.configure(state="disabled")
                    self.status_var.set(payload)
                    self.status_label.configure(fg=DANGER)
                    self.hint_label.configure(text="请关闭本窗口，检查上方提示后重试。")
                    self.close_button.configure(text="关闭")
        except queue.Empty:
            pass
        if not self.finished:
            self.after(100, self._process_events)

    def _show_code(self, device: dict[str, Any]) -> None:
        self.user_code = str(device["user_code"])
        uri = str(device["verification_uri"])
        parsed = urllib.parse.urlsplit(uri)
        host = (parsed.hostname or "").lower()
        if parsed.scheme == "https" and (host == "microsoft.com" or host.endswith(".microsoft.com") or host.endswith(".microsoftonline.com")):
            self.verification_uri = uri
        self.code_var.set(self.user_code)
        if self.verification_uri:
            self.open_button.configure(state="normal")
            self.status_var.set("等待你在 Microsoft 页面完成登录并同意授权…")
        else:
            self.status_var.set("微软返回了无法识别的登录地址，请取消后重试。")
            self.status_label.configure(fg=DANGER)

    def _copy_and_open(self) -> None:
        if not self.user_code or not self.verification_uri or self.finished:
            return
        try:
            self.clipboard_clear()
            self.clipboard_append(self.user_code)
            self.update()
        except tk.TclError:
            pass
        webbrowser.open(self.verification_uri)
        self.status_var.set("已复制代码并打开浏览器。请在微软页面粘贴代码、登录并同意授权。")

    def cancel(self) -> None:
        if self.finished:
            return
        self.finished = True
        self.stop_event.set()
        try:
            self.grab_release()
        except tk.TclError:
            pass
        self.destroy()
        self.on_cancel()


class MailToast(tk.Toplevel):
    """Bottom-right new-mail card shown while the widget lives in the tray.

    It is a normal Tk popup rather than a Shell_NotifyIcon balloon so mail
    containing a verification code can offer a real, directly-clickable copy
    button.  The code stays in memory only for the lifetime of this popup.
    """

    WIDTH = 374
    NORMAL_TTL_MS = 6500
    CODE_TTL_MS = 18000
    COPIED_TTL_MS = 2200
    BG = "#0d192e"
    CODE_BG = "#10313c"

    def __init__(
        self,
        parent: "MailIsland",
        item: MailItem,
        *,
        on_copy: Callable[[str, "MailToast"], None],
        on_open: Callable[["MailToast"], None],
        on_closed: Callable[["MailToast"], None],
    ) -> None:
        super().__init__(parent)
        self.withdraw()
        self.app = parent
        self.item = item
        self._on_copy = on_copy
        self._on_open = on_open
        self._on_closed = on_closed
        self._closed = False
        self._copied = False
        self._timer_job: Optional[str] = None
        self._glass_native_ok = False
        self.ttl_ms = self.CODE_TTL_MS if item.code else self.NORMAL_TTL_MS
        self.overrideredirect(True)
        self.configure(bg=self.BG)
        self.attributes("-topmost", True)
        try:
            self.iconbitmap(default=APP_ICON_PATH)
        except (tk.TclError, OSError):
            pass
        self._build()
        self.update_idletasks()
        width = px(self.WIDTH)
        height = max(px(150), self.winfo_reqheight())
        work_left, work_top, work_right, work_bottom = _work_area()
        x = max(work_left, work_right - width - px(20))
        y = max(work_top, work_bottom - height - px(16))
        self._geometry = (width, height, x, y)
        self.geometry(f"{width}x{height}+{x}+{y}")
        self._apply_material()
        self.deiconify()
        self.update_idletasks()
        self.geometry(f"{width}x{height}+{x}+{y}")
        self.bind("<Enter>", self._pause_timer)
        self.bind("<Leave>", self._resume_timer)
        self._arm_timer(self.ttl_ms)

    def _build(self) -> None:
        item = self.item
        kind = mailbox_kind(item.provider)
        style = PROVIDER_STYLE.get(kind, PROVIDER_STYLE["other"])
        accent = ACCENT_2 if item.code else style["color"]
        bg = self.BG
        self.card = tk.Frame(self, bg=bg)
        self.card.pack(fill="both", expand=True)
        tk.Frame(self.card, bg=accent, height=px(3)).pack(fill="x")
        inner = tk.Frame(self.card, bg=bg)
        inner.pack(fill="both", expand=True, padx=px(16), pady=(px(11), px(11)))

        top = tk.Frame(inner, bg=bg)
        top.pack(fill="x")
        logo = tk.Canvas(top, width=px(34), height=px(34), bg=bg, highlightthickness=0, bd=0)
        if _PIL_OK:
            logo.create_image(0, 0, anchor="nw", image=_logo_photo(px(34)))
        else:
            draw_round_rect(logo, 0, 0, px(33), px(33), px(11), fill=ACCENT)
        logo.pack(side="left", padx=(0, px(9)))
        heading = tk.Frame(top, bg=bg)
        heading.pack(side="left", fill="x", expand=True)
        kicker = tk.Label(heading, text="Mail Island  ·  新邮件通知", bg=bg, fg=accent, font=("Microsoft YaHei UI", 8, "bold"), anchor="w")
        kicker.pack(anchor="w")
        source = tk.Label(heading, text=ellipsize(f"{style['label']}  ·  {item.account}", 38), bg=bg, fg=MUTED, font=("Microsoft YaHei UI", 8), anchor="w")
        source.pack(anchor="w", pady=(px(2), 0))
        self.close_button = SoftButton(
            top, "", self.close, width=26, height=26, fill=bg, fg=MUTED,
            hover_fill="#243957", hover_fg=TEXT, radius=13, parent_bg=bg,
            icon="close", icon_size=px(17),
        )
        self.close_button.pack(side="right", padx=(px(6), 0), pady=(px(1), 0))

        self.subject_label = tk.Label(
            inner, text=ellipsize(item.subject, 52), bg=bg, fg=TEXT,
            font=("Microsoft YaHei UI", 11, "bold"), anchor="w", justify="left", wraplength=px(self.WIDTH - 32),
        )
        self.subject_label.pack(fill="x", pady=(px(10), px(2)))
        self.sender_label = tk.Label(inner, text=ellipsize(item.sender, 56), bg=bg, fg=MUTED, font=("Microsoft YaHei UI", 8), anchor="w")
        self.sender_label.pack(fill="x")
        self.preview_label = tk.Label(
            inner, text=ellipsize(item.preview, 120), bg=bg, fg="#c1cfe6",
            font=("Microsoft YaHei UI", 9), anchor="w", justify="left", wraplength=px(self.WIDTH - 32),
        )
        self.preview_label.pack(fill="x", pady=(px(6), 0))
        clickable: list[tk.Misc] = [logo, kicker, source, self.subject_label, self.sender_label, self.preview_label]

        self.copy_button: Optional[SoftButton] = None
        self.code_label: Optional[tk.Label] = None
        if item.code:
            code_box = tk.Frame(inner, bg=self.CODE_BG, highlightthickness=px(1), highlightbackground="#245160", highlightcolor="#245160")
            code_box.pack(fill="x", pady=(px(10), 0))
            code_left = tk.Frame(code_box, bg=self.CODE_BG)
            code_left.pack(side="left", padx=(px(12), px(4)), pady=(px(7), px(7)))
            code_caption = tk.Label(code_left, text="验证码", bg=self.CODE_BG, fg=ACCENT_2, font=("Microsoft YaHei UI", 8, "bold"), anchor="w")
            code_caption.pack(anchor="w")
            self.code_label = tk.Label(code_left, text=item.code, bg=self.CODE_BG, fg=TEXT, font=("Consolas", 18, "bold"), anchor="w")
            self.code_label.pack(anchor="w")
            self.copy_button = SoftButton(
                code_box, "复制验证码", self._copy_clicked, width=108, height=36,
                fill=ACCENT_2, fg="#06201d", hover_fill="#8cf4e2", hover_fg="#06201d",
                font=("Microsoft YaHei UI", 9, "bold"), radius=11, parent_bg=self.CODE_BG,
            )
            self.copy_button.pack(side="right", padx=px(9), pady=px(9))
            clickable.extend((code_box, code_left, code_caption, self.code_label))

        self.hint_label = tk.Label(
            inner, text="可直接复制验证码 · 点击通知打开 Mail Island" if item.code else "点击通知打开 Mail Island",
            bg=bg, fg="#7ccdc3" if item.code else SUBTLE, font=("Microsoft YaHei UI", 7), anchor="w",
        )
        self.hint_label.pack(fill="x", pady=(px(9), 0))
        clickable.append(self.hint_label)
        for widget in clickable:
            try:
                widget.configure(cursor="hand2")
                widget.bind("<Button-1>", self._request_open)
            except tk.TclError:
                pass

    def _apply_material(self) -> None:
        """Match the widget's rounded frosted surface when Acrylic is enabled."""
        try:
            hwnd = int(self.wm_frame(), 0)
            _native_set_rounded(hwnd)
            if self.app.glass_enabled:
                self._glass_native_ok = _native_set_acrylic(hwnd, True, GLASS_TINT_RGB)
                self.attributes("-alpha", max(0.55, self.app.glass_opacity / 100.0))
            else:
                _native_set_acrylic(hwnd, False, GLASS_TINT_RGB)
                self.attributes("-alpha", 1.0)
        except (tk.TclError, ValueError):
            pass

    def _request_open(self, _event: Any = None) -> None:
        if not self._closed:
            self._on_open(self)

    def _copy_clicked(self) -> None:
        if not self._closed and self.item.code:
            self._on_copy(self.item.code, self)

    def mark_copied(self) -> None:
        """Give instant visual feedback and leave time to paste the code."""
        if self._closed:
            return
        self._copied = True
        if self.copy_button is not None:
            self.copy_button.update_style(text="已复制 ✓", fill="#8cf4e2", fg="#06201d", hover_fill=ACCENT_2, hover_fg="#06201d")
        if self.code_label is not None:
            self.code_label.configure(fg=ACCENT_2)
        self.hint_label.configure(text="验证码已复制到剪贴板 · 可以直接粘贴使用", fg=ACCENT_2)
        self._arm_timer(self.COPIED_TTL_MS)

    def _cancel_timer(self) -> None:
        if self._timer_job:
            try:
                self.after_cancel(self._timer_job)
            except tk.TclError:
                pass
            self._timer_job = None

    def _arm_timer(self, milliseconds: int) -> None:
        if self._closed:
            return
        self._cancel_timer()
        try:
            self._timer_job = self.after(max(100, int(milliseconds)), self.close)
        except tk.TclError:
            self._timer_job = None

    def _pause_timer(self, _event: Any = None) -> None:
        if not self._closed and not self._copied:
            self._cancel_timer()

    def _resume_timer(self, _event: Any = None) -> None:
        if self._closed or self._copied or self._timer_job:
            return
        try:
            pointer_x, pointer_y = self.winfo_pointerxy()
            left, top = self.winfo_rootx(), self.winfo_rooty()
            inside = left <= pointer_x < left + self.winfo_width() and top <= pointer_y < top + self.winfo_height()
            if not inside:
                self._arm_timer(self.ttl_ms)
        except tk.TclError:
            pass

    def close(self, *, notify: bool = True) -> None:
        if self._closed:
            return
        self._closed = True
        self._cancel_timer()
        try:
            self.destroy()
        except tk.TclError:
            pass
        if notify:
            try:
                self._on_closed(self)
            except Exception:
                pass


class DetailScrollbar(tk.Canvas):
    """Slim scrollbar for the mail reader, drawn in the widget palette."""

    def __init__(self, parent: tk.Misc, command: Callable[..., Any]) -> None:
        super().__init__(parent, width=px(8), height=px(24), bg=PANEL, highlightthickness=0, bd=0, cursor="hand2")
        self._command = command
        self._first, self._last = 0.0, 1.0
        self.bind("<Configure>", lambda _e: self._draw())
        self.bind("<Button-1>", self._scroll_pointer)
        self.bind("<B1-Motion>", self._scroll_pointer)

    def set(self, first: str, last: str) -> None:
        try:
            self._first, self._last = float(first), float(last)
        except (TypeError, ValueError):
            self._first, self._last = 0.0, 1.0
        self._draw()

    def _draw(self) -> None:
        self.delete("all")
        w, h = max(1, self.winfo_width()), max(1, self.winfo_height())
        if self._last - self._first >= 0.9995:
            return
        cx = w / 2
        try:
            draw_round_rect(self, cx - px(2), px(2), cx + px(2), h - px(3), px(2), fill=DIVIDER)
            thumb = max(px(28), (self._last - self._first) * (h - px(4)))
            top = px(2) + self._first * max(0, h - px(4) - thumb)
            draw_round_rect(self, cx - px(2.5), top, cx + px(2.5), top + thumb, px(2.5), fill="#5878ac")
        except tk.TclError:
            pass

    def _scroll_pointer(self, event: tk.Event) -> None:
        h = max(1, self.winfo_height())
        fraction = max(0.0, min(1.0, (event.y - px(14)) / max(1, h)))
        try:
            self._command("moveto", f"{fraction:.5f}")
        except tk.TclError:
            pass


class MailDetailWindow(tk.Toplevel):
    """Readable, read-only mail reader with safe browser links and code copy."""

    WIDTH = 560
    HEIGHT = 610
    READER_BG = "#0e1a2e"

    def __init__(self, app: "MailIsland", item: MailItem) -> None:
        super().__init__(app)
        self.withdraw()
        self.app = app
        self.item = item
        self._closed = False
        self._link_tag_serial = 0
        self.link_widgets: list[tuple[str, tk.Label]] = []
        self.inline_links: dict[str, str] = {}
        self.title("Mail Island · 邮件详情")
        self.configure(bg=BG)
        self.protocol("WM_DELETE_WINDOW", self.close)
        self.bind("<Escape>", lambda _e: self.close())
        try:
            self.iconbitmap(default=APP_ICON_PATH)
        except (tk.TclError, OSError):
            pass
        self._build()
        self.update_idletasks()
        width, height = px(self.WIDTH), px(self.HEIGHT)
        work_left, work_top, work_right, work_bottom = _work_area()
        parent_x, parent_y = app.winfo_x(), app.winfo_y()
        parent_w, parent_h = max(1, app.winfo_width()), max(1, app.winfo_height())
        x = parent_x + (parent_w - width) // 2
        y = parent_y + (parent_h - height) // 2
        x = max(work_left + px(16), min(x, work_right - width - px(24)))
        y = max(work_top + px(16), min(y, work_bottom - height - px(28)))
        self.geometry(f"{px(self.WIDTH)}x{px(self.HEIGHT)}+{x}+{y}")
        self.minsize(px(440), px(430))
        try:
            if app.always_on_top:
                self.attributes("-topmost", True)
        except tk.TclError:
            pass
        self.deiconify()
        self.update_idletasks()
        try:
            _native_dark_titlebar(int(self.wm_frame(), 0))
        except (tk.TclError, ValueError):
            pass
        self.geometry(f"{px(self.WIDTH)}x{px(self.HEIGHT)}+{x}+{y}")
        self.lift()
        try:
            self.focus_force()
        except tk.TclError:
            pass

    def _build(self) -> None:
        item = self.item
        kind = mailbox_kind(item.provider)
        style = PROVIDER_STYLE.get(kind, PROVIDER_STYLE["other"])
        accent = style["color"]
        tk.Frame(self, bg=accent, height=px(4)).pack(fill="x")
        self.container = tk.Frame(self, bg=BG)
        self.container.pack(fill="both", expand=True, padx=px(22), pady=(px(15), px(14)))

        top = tk.Frame(self.container, bg=BG)
        top.pack(fill="x")
        tk.Label(top, text=f"●  {style['label']}   ·   {item.account}", bg=BG, fg=accent, font=("Microsoft YaHei UI", 8, "bold"), anchor="w").pack(side="left")
        tk.Label(top, text=self.app.short_date(item.received), bg=BG, fg=SUBTLE, font=("Microsoft YaHei UI", 8), anchor="e").pack(side="right")

        self.subject_label = tk.Label(self.container, text=item.subject, bg=BG, fg=TEXT, font=("Microsoft YaHei UI", 14, "bold"), anchor="w", justify="left", wraplength=px(self.WIDTH - 48))
        self.subject_label.pack(fill="x", anchor="w", pady=(px(9), px(4)))
        self.sender_label = tk.Label(self.container, text=f"发件人  {item.sender}", bg=BG, fg=MUTED, font=("Microsoft YaHei UI", 8), anchor="w", justify="left", wraplength=px(self.WIDTH - 48))
        self.sender_label.pack(fill="x", anchor="w")

        self.copy_button: Optional[SoftButton] = None
        self.copy_status: Optional[tk.Label] = None
        if item.code:
            code_box = tk.Frame(self.container, bg=CODE_BG, highlightthickness=px(1), highlightbackground="#245160", highlightcolor="#245160")
            code_box.pack(fill="x", pady=(px(11), 0))
            code_left = tk.Frame(code_box, bg=CODE_BG)
            code_left.pack(side="left", padx=(px(12), 0), pady=px(8))
            tk.Label(code_left, text="邮件中的验证码", bg=CODE_BG, fg=ACCENT_2, font=("Microsoft YaHei UI", 8, "bold"), anchor="w").pack(anchor="w")
            self.code_label = tk.Label(code_left, text=item.code, bg=CODE_BG, fg=TEXT, font=("Consolas", 18, "bold"), anchor="w")
            self.code_label.pack(anchor="w")
            self.copy_button = SoftButton(code_box, "复制验证码", self._copy_clicked, width=108, height=36, fill=ACCENT_2, fg="#06201d", hover_fill="#8cf4e2", hover_fg="#06201d", font=("Microsoft YaHei UI", 9, "bold"), radius=11, parent_bg=CODE_BG)
            self.copy_button.pack(side="right", padx=px(10), pady=px(11))

        tk.Frame(self.container, bg=DIVIDER, height=px(1)).pack(fill="x", pady=(px(12), px(10)))

        body_host = tk.Frame(self.container, bg=self.READER_BG, highlightthickness=px(1), highlightbackground=BORDER, highlightcolor=BORDER)
        body_host.pack(fill="both", expand=True)
        self.body_host = body_host
        self.reader = tk.Text(
            body_host, bg=self.READER_BG, fg="#dbe5f6", font=("Microsoft YaHei UI", 10),
            wrap="word", relief="flat", bd=0, highlightthickness=0, padx=px(14), pady=px(12),
            spacing1=px(3), spacing2=px(2), spacing3=px(6), insertwidth=1,
            selectbackground="#31568a", selectforeground=TEXT, inactiveselectbackground="#31568a",
            exportselection=False, cursor="arrow", width=1, height=1,
        )
        self.scroll = DetailScrollbar(body_host, self.reader.yview)
        self.scroll.pack(side="right", fill="y", padx=(px(2), px(3)), pady=px(5))
        self.reader.pack(side="left", fill="both", expand=True)
        self.reader.configure(yscrollcommand=self.scroll.set)
        # On Windows Tk delivers the wheel to the focused widget rather than
        # the pointer, so bind at the dialog as well as on the text surface.
        self.bind("<MouseWheel>", self._on_reader_wheel)
        self.reader.bind("<MouseWheel>", self._on_reader_wheel)
        self._fill_reader()

        footer = tk.Frame(self.container, bg=BG)
        footer.pack(fill="x", pady=(px(10), 0))
        close_button = SoftButton(footer, "关闭", self.close, width=82, height=32, fill=PANEL_2, fg=TEXT, hover_fill=PANEL_3, hover_fg=TEXT, outline=BORDER, font=("Microsoft YaHei UI", 9), radius=10, parent_bg=BG)
        close_button.pack(side="right")
        valid_links = self._valid_links()
        hint = f"发现 {len(valid_links)} 个链接 · 点击蓝色文字即可在浏览器打开" if valid_links else "只读正文 · 原邮件内容与已读状态均不作修改"
        self.link_status = tk.Label(footer, text=hint, bg=BG, fg=SUBTLE if not valid_links else "#83b8d7", font=("Microsoft YaHei UI", 7), anchor="w")
        self.link_status.pack(side="left", fill="x", expand=True, padx=(0, px(8)))

    def _valid_links(self) -> list[str]:
        links: list[str] = []
        for raw in self.item.links:
            safe = _safe_mail_link(raw)
            if safe and safe not in links:
                links.append(safe)
        return links

    def _on_reader_wheel(self, event: tk.Event) -> str:
        delta = int(getattr(event, "delta", 0) or 0)
        if delta:
            try:
                # One wheel notch moves three text lines; higher-resolution
                # touchpads still move at least one line in the right direction.
                steps = int(delta / 120 * 3)
                if steps == 0:
                    steps = 1 if delta > 0 else -1
                self.reader.yview_scroll(-steps, "units")
            except tk.TclError:
                pass
        return "break"

    def _fill_reader(self) -> None:
        body = (self.item.body or self.item.preview or "这封邮件没有可显示的正文内容。").strip()
        self.reader.configure(state="normal")
        self.reader.delete("1.0", "end")
        self.reader.tag_configure("section", foreground=ACCENT_2, font=("Microsoft YaHei UI", 9, "bold"), spacing1=px(8), spacing3=px(5))
        position = 0
        for match in _INLINE_LINK_RE.finditer(body):
            self.reader.insert("end", body[position:match.start()])
            raw = match.group(0)
            safe = _safe_mail_link(raw)
            if safe:
                trimmed = raw
                if raw.startswith(safe):
                    trimmed = safe
                elif raw.lower().startswith("www.") and safe.startswith("https://"):
                    candidate = safe[len("https://"):]
                    if raw.startswith(candidate):
                        trimmed = candidate
                trailing = raw[len(trimmed):]
                tag = f"inline_link_{self._link_tag_serial}"
                self._link_tag_serial += 1
                self.reader.insert("end", trimmed, (tag,))
                self.reader.tag_configure(tag, foreground="#8bdcff", underline=True)
                self.reader.tag_bind(tag, "<Button-1>", lambda _e, url=safe: self._open_link(url))
                self.reader.tag_bind(tag, "<Enter>", lambda _e: self.reader.configure(cursor="hand2"))
                self.reader.tag_bind(tag, "<Leave>", lambda _e: self.reader.configure(cursor="arrow"))
                self.inline_links[tag] = safe
                if trailing:
                    self.reader.insert("end", trailing)
            else:
                self.reader.insert("end", raw)
            position = match.end()
        self.reader.insert("end", body[position:])

        links = self._valid_links()
        if links:
            self.reader.insert("end", "\n\n")
            self.reader.insert("end", f"邮件中的链接  ·  {len(links)}\n", ("section",))
            for raw in links:
                safe = _safe_mail_link(raw)
                if not safe:
                    continue
                display = safe if len(safe) <= 110 else safe[:76] + "…" + safe[-30:]
                label = tk.Label(
                    self.reader, text="↗   " + display, bg="#112943", fg="#8bdcff",
                    activebackground="#173957", activeforeground="#b9efff", cursor="hand2",
                    font=("Microsoft YaHei UI", 9), anchor="w", justify="left",
                    padx=px(11), pady=px(7), wraplength=px(self.WIDTH - 94),
                    highlightthickness=px(1), highlightbackground="#274365", highlightcolor="#274365",
                )
                label.bind("<Button-1>", lambda _e, url=safe: self._open_link(url))
                label.bind("<Enter>", lambda _e, w=label: w.configure(bg="#173957", fg="#c0f1ff"))
                label.bind("<Leave>", lambda _e, w=label: w.configure(bg="#112943", fg="#8bdcff"))
                self.link_widgets.append((safe, label))
                self.reader.window_create("end", window=label, pady=px(3))
                self.reader.insert("end", "\n")
        else:
            self.reader.insert("end", "\n")
        self.reader.configure(state="disabled")

    def _open_link(self, url: str) -> None:
        safe = _safe_mail_link(url)
        if not safe:
            self._set_link_status("该链接不受支持，未打开。", DANGER)
            return
        try:
            opened = webbrowser.open(safe, new=2)
        except Exception:
            opened = False
        if opened:
            self._set_link_status("已交给默认浏览器打开  ·  " + ellipsize(safe, 56), ACCENT_2)
        else:
            self._set_link_status("无法调用默认浏览器，请复制链接后重试。", WARNING)

    def _set_link_status(self, text: str, color: str) -> None:
        try:
            self.link_status.configure(text=ellipsize(text, 78), fg=color)
        except tk.TclError:
            pass

    def _copy_clicked(self) -> None:
        if not self.item.code or self._closed:
            return
        try:
            self.clipboard_clear()
            self.clipboard_append(self.item.code)
            self.update_idletasks()
        except tk.TclError:
            return
        if self.copy_button is not None:
            self.copy_button.update_style(text="已复制 ✓", fill="#8cf4e2", fg="#06201d", hover_fill=ACCENT_2, hover_fg="#06201d")
        try:
            self.code_label.configure(fg=ACCENT_2)
            self._set_link_status("验证码已复制到剪贴板，可以直接粘贴使用。", ACCENT_2)
        except tk.TclError:
            pass

    def close(self) -> None:
        if self._closed:
            return
        self._closed = True
        try:
            self.destroy()
        except tk.TclError:
            pass
        if getattr(self.app, "_detail_window", None) is self:
            self.app._detail_window = None


class ResizeGrip(tk.Canvas):
    """A visible bottom-right grip that calls back with live pointer events."""

    def __init__(self, parent: tk.Misc, background: str, on_press: Callable[[tk.Event], None], on_motion: Callable[[tk.Event], None], on_release: Callable[[tk.Event], None], cursor: str = "size_nw_se") -> None:
        super().__init__(parent, width=px(RESIZE_GRIP), height=px(RESIZE_GRIP), bg=background, highlightthickness=0, bd=0, cursor=cursor)
        self._bg = background
        self._hover = False
        self._on_press = on_press
        self._on_motion = on_motion
        self._on_release = on_release
        self.bind("<Configure>", lambda _e: self._draw())
        self.bind("<Enter>", lambda _e: self._set_hover(True))
        self.bind("<Leave>", lambda _e: self._set_hover(False))
        self.bind("<ButtonPress-1>", self._press)
        self.bind("<B1-Motion>", self._motion)
        self.bind("<ButtonRelease-1>", self._release)

    def _draw(self) -> None:
        self.delete("all")
        w, h = max(1, self.winfo_width()), max(1, self.winfo_height())
        if w < px(6) or h < px(6):
            return
        color = "#9ab0d4" if self._hover else "#637ba4"
        line_w = max(1, round(px(1.7)))
        # Three short anti-clockwise diagonal strokes are the familiar resize
        # affordance without needing a native border or title-bar buttons.
        for index, span in enumerate((px(15), px(9), px(4))):
            right = w - px(5) - index * px(1)
            bottom = h - px(4)
            self.create_line(right - span, bottom + index * px(1), right, bottom - span + index * px(1), fill=color, width=line_w, capstyle="round")

    def _set_hover(self, active: bool) -> None:
        self._hover = active
        self._draw()

    def _press(self, event: tk.Event) -> None:
        self._on_press(event)

    def _motion(self, event: tk.Event) -> None:
        self._on_motion(event)

    def _release(self, event: tk.Event) -> None:
        self._on_release(event)


class MailIsland(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        # Keep the native window completely unmapped while the initial
        # geometry is calculated.  A normally-created Tk root is painted at
        # (0, 0) before __init__ reaches position_window(), which produced a
        # visible top-left flash on every launch.
        self.withdraw()
        self._initial_reveal_job: Optional[str] = None
        self._hidden_in_tray = False
        self._launch_hidden = AUTOSTART_ARG in sys.argv[1:]
        self._notification_queue: list[MailItem] = []
        self._active_notification: Optional["MailToast"] = None
        self._notification_next_job: Optional[str] = None
        self.config_data = load_config()
        self.auto_start = False
        try:
            self.auto_start = bool(read_autostart_command())
            if self.auto_start:
                # Moving a portable exe should not leave the entry pointing at
                # the old location.  Only an already-enabled entry is updated.
                sync_autostart_executable()
        except OSError:
            self.auto_start = False
        self.always_on_top = bool(self.config_data.get("always_on_top", True))
        self.glass_enabled = bool(self.config_data.get("glass_enabled", GLASS_DEFAULT_ENABLED))
        try:
            self.glass_opacity = max(GLASS_MIN_OPACITY, min(GLASS_MAX_OPACITY, int(self.config_data.get("glass_opacity", GLASS_DEFAULT_OPACITY))))
        except (TypeError, ValueError):
            self.glass_opacity = GLASS_DEFAULT_OPACITY
        self._glass_native_ok = False
        self.result_queue: queue.Queue[dict[str, Any]] = queue.Queue()
        self.fetcher: Optional[MailFetcher] = None
        self.items: list[MailItem] = []
        self.accounts: list[Account] = []
        self.snapshots: dict[str, dict[str, Any]] = {}
        self.choice_by_kind: dict[str, str] = {}
        self.selected_kind = "all"
        configured = self.config_data.get("selected_mailbox", "all")
        if configured in ("all", "gmail", "qq", "outlook"):
            self.selected_kind = configured
        self.expanded = False
        self.drag_start: Optional[tuple[int, int]] = None
        self._drag_origin: Optional[tuple[int, int]] = None
        self._drag_moved = False
        self._resize_start: Optional[tuple[int, int, int, int]] = None
        self._resize_side = "right"
        self._resize_right = 0
        self._resize_top = 0
        self._resize_redraw_job: Optional[str] = None
        self._size_job: Optional[str] = None
        self._window_xy: Optional[tuple[int, int]] = None
        self._display_xy: Optional[tuple[int, int]] = None
        self._saved_width: Optional[int] = None
        self._user_height: Optional[int] = None
        saved_size = self.config_data.get("window_size")
        if isinstance(saved_size, dict):
            try:
                saved_w = int(saved_size["width"])
                if px(MAIN_MIN_WIDTH) <= saved_w <= px(MAIN_MAX_WIDTH):
                    self._saved_width = saved_w
                saved_h = int(saved_size["height"])
                if px(MAIN_MIN_HEIGHT) <= saved_h <= px(1800):
                    self._user_height = saved_h
            except (KeyError, TypeError, ValueError):
                pass
        saved_position = self.config_data.get("window_position")
        if isinstance(saved_position, dict):
            try:
                saved_x, saved_y = int(saved_position["x"]), int(saved_position["y"])
                if -100000 < saved_x < 100000 and -100000 < saved_y < 100000:
                    self._window_xy = (saved_x, saved_y)
            except (KeyError, TypeError, ValueError):
                pass
        self._user_moved = self._window_xy is not None
        self._persisted_xy: Optional[tuple[int, int]] = self._window_xy if self._user_moved else None
        self._position_job: Optional[str] = None
        self._settings_window: Optional[SettingsWindow] = None
        self._detail_window: Optional[MailDetailWindow] = None
        self._tray: Optional[TrayIcon] = None
        self._exiting = False
        self._loading = bool(self.config_data.get("accounts"))
        self._last_refresh = 0.0
        self._dismissed_errors: set[str] = set()
        self._account_option_keys: list[str] = []
        self._toast: Optional[tuple[str, str]] = None
        self._toast_job: Optional[str] = None
        self._boot_demo = not bool(self.config_data.get("accounts"))
        self.demo_mode = self._boot_demo
        self.title(APP_NAME)
        self.overrideredirect(True)
        try:
            # Also gives the taskbar button Explorer creates when unpinned the
            # Mail Island icon instead of Tk's default feather.
            self.iconbitmap(default=APP_ICON_PATH)
        except (tk.TclError, OSError):
            pass
        # Keep the palette fully opaque: even 1% transparency lets text from
        # bright windows behind the widget bleed through and look like blur.
        self.attributes("-alpha", 1.0)
        self.configure(bg=BG)
        self.protocol("WM_DELETE_WINDOW", self.hide_to_tray)
        self._install_ttk_style()
        self._build()
        self.update_idletasks()
        self._main_width = self._saved_width or px(MAIN_WIDTH)
        self._expanded_height: Optional[int] = None
        self._apply_responsive_layout()
        if self._user_moved and self._window_xy is not None:
            work_left, work_top, work_right, work_bottom = _work_area()
            anchor_x, anchor_y = self._window_xy
            self._window_xy = (
                max(work_left, min(anchor_x, max(work_left, work_right - self._main_width))),
                max(work_top, min(anchor_y, max(work_top, work_bottom - px(420)))),
            )
        self.position_window(self._main_width, px(82))
        self.set_topmost(self.always_on_top, save=False)
        self._apply_window_effects()
        self._build_tray()
        self.bind("<MouseWheel>", self._on_mousewheel, add="+")
        self._queue_job: Optional[str] = self.after(180, self.process_queue)
        self._start_job: Optional[str] = self.after(360, self.start_fetcher)
        if self._launch_hidden and self.auto_start and self._tray is not None and self._tray.visible:
            # A login launch stays withdrawn: no root window is ever mapped,
            # but the tray helper, live polling and notification toasts run.
            self._hidden_in_tray = True
            self._initial_reveal_job = None
        else:
            self._initial_reveal_job = self.after(0, self._reveal_initial_window)

    # ------------------------------------------------------------------ theme
    def _install_ttk_style(self) -> None:
        style = ttk.Style(self)
        try:
            style.theme_use("clam")
        except tk.TclError:
            pass
        base = dict(fieldbackground=PANEL, background=PANEL, foreground=TEXT, arrowcolor=ACCENT, bordercolor=BORDER, lightcolor=PANEL, darkcolor=PANEL, foreground_readonly=TEXT, selectbackground=PANEL, selectforeground=TEXT, insertcolor=TEXT, padding=(10, 6))
        try:
            style.configure("Island.TCombobox", **base)
            style.map("Island.TCombobox", fieldbackground=[("readonly", PANEL), ("disabled", BG)], foreground=[("readonly", TEXT), ("disabled", SUBTLE)], background=[("active", PANEL_2), ("pressed", PANEL_2)], arrowcolor=[("disabled", SUBTLE)], bordercolor=[("focus", ACCENT)])
        except tk.TclError:
            style.configure("Island.TCombobox", fieldbackground=PANEL, foreground=TEXT, arrowcolor=ACCENT)
        for option, value in {
            "*TCombobox*Listbox.background": PANEL,
            "*TCombobox*Listbox.foreground": TEXT,
            "*TCombobox*Listbox.selectBackground": ACCENT,
            "*TCombobox*Listbox.selectForeground": "#091120",
            "*TCombobox*Listbox.borderWidth": 0,
        }.items():
            self.option_add(option, value)
        # option_add turns a plain string into a Tcl list.  A font whose family
        # contains spaces must therefore be a two-element list; otherwise the
        # combobox popdown receives three bogus font elements and Tk raises an
        # error as soon as the arrow is clicked, leaving the dropdown unusable.
        try:
            self.tk.call("option", "add", "*TCombobox*Listbox.font", ("Microsoft YaHei UI", 10))
        except tk.TclError:
            pass

    # ------------------------------------------------------------------ layout
    def _build(self) -> None:
        self.root_frame = tk.Frame(self, bg=BG, highlightthickness=px(1), highlightbackground=BORDER)
        self.root_frame.pack(fill="both", expand=True)
        hbg = "#0d172b"
        self.header = tk.Frame(self.root_frame, bg=hbg, height=px(80))
        self.header.pack(fill="x")
        self.header.pack_propagate(False)
        self.header.grid_propagate(False)
        self.header.grid_columnconfigure(1, weight=1, minsize=px(80))
        self.header.grid_rowconfigure(0, weight=1)

        self.logo = tk.Canvas(self.header, width=px(48), height=px(48), bg=hbg, highlightthickness=0, bd=0)
        self.logo.grid(row=0, column=0, padx=(px(15), px(10)), pady=px(16), sticky="w")
        if _PIL_OK:
            self.logo.create_image(0, 0, anchor="nw", image=_logo_photo(px(48)))
        else:
            draw_round_rect(self.logo, px(2), px(2), px(46), px(46), px(15), fill="#7485ff")
            draw_round_rect(self.logo, px(12), px(16), px(36), px(33), px(4), fill="#ffffff")
            self.logo.create_line(px(14), px(18), px(24), px(25), px(34), px(18), fill="#6474ee", width=px(2.4), capstyle="round", joinstyle="round")

        title_frame = tk.Frame(self.header, bg=hbg)
        title_frame.grid(row=0, column=1, sticky="w")
        self.title_label = tk.Label(title_frame, text="Mail Island", bg=hbg, fg=TEXT, font=("Segoe UI", 12, "bold"), anchor="w")
        self.title_label.pack(anchor="w")
        self.status_label = tk.Label(title_frame, text="准备就绪", bg=hbg, fg=MUTED, font=("Microsoft YaHei UI", 8), anchor="w", width=27)
        self.status_label.pack(anchor="w", pady=(px(1), 0))
        self.status_label.bind("<Button-1>", lambda _e: self._show_errors())

        self.actions = tk.Frame(self.header, bg=hbg)
        self.actions.grid(row=0, column=2, padx=(0, px(10)), sticky="e")
        self.count_badge = SoftButton(self.actions, "0", None, width=34, height=26, fill=ACCENT, fg="#091120", font=("Segoe UI", 9, "bold"), parent_bg=hbg)
        self.count_badge.pack(side="left", padx=(0, px(6)))
        self.pin_button = SoftButton(self.actions, "置顶", self.toggle_topmost, width=46, height=28, fill=PANEL_2, fg=MUTED, hover_fill=PANEL_3, hover_fg=TEXT, outline=BORDER, font=("Microsoft YaHei UI", 8), radius=14, parent_bg=hbg)
        self.pin_button.pack(side="left", padx=(0, px(3)))
        self.expand_button = SoftButton(self.actions, "", self.toggle_expanded, width=28, height=28, fill=PANEL, fg=MUTED, hover_fill=PANEL_2, hover_fg=TEXT, radius=14, parent_bg=hbg, icon="chevron-up" if self.expanded else "chevron-down", icon_size=px(18))
        self.expand_button.pack(side="left")
        self.close_button = SoftButton(self.actions, "", self.hide_to_tray, width=28, height=28, fill=PANEL, fg=MUTED, hover_fill="#3a2230", hover_fg=DANGER, radius=14, parent_bg=hbg, icon="close", icon_size=px(18))
        self.close_button.pack(side="left", padx=(px(2), 0))
        self.header_grip = ResizeGrip(self.actions, hbg, self.resize_begin, self.resize_move, self.resize_end)
        self.header_grip.pack(side="left", padx=(px(2), 0))

        self.body = tk.Frame(self.root_frame, bg=BG)
        self.tabs = MailboxTabs(self.body, self._select_kind, width=MAIN_WIDTH - 32)
        self.tabs.pack(anchor="w", padx=px(16), pady=(px(12), 0))
        self.tabs.set_selected(self.selected_kind)

        self.account_row = tk.Frame(self.body, bg=BG)
        self.account_row.pack(fill="x", padx=(px(18), px(12)), pady=(px(9), px(4)))
        tk.Label(self.account_row, text="查看账号", bg=BG, fg=MUTED, font=("Microsoft YaHei UI", 8)).pack(side="left", padx=(0, px(8)))
        self.refresh_button = SoftButton(self.account_row, "", self.manual_refresh, width=28, height=28, fill=PANEL, fg=MUTED, hover_fill=PANEL_2, hover_fg=TEXT, radius=14, parent_bg=BG, icon="refresh", icon_size=px(18))
        self.refresh_button.pack(side="right")
        self.account_display_var = keep_tk_variable(tk.StringVar(value="演示预览 · 示例数据"))
        self.account_box = ttk.Combobox(self.account_row, textvariable=self.account_display_var, values=[], state="disabled", style="Island.TCombobox", font=("Microsoft YaHei UI", 9))
        self.account_box.pack(side="left", fill="x", expand=True, padx=(0, px(5)))
        self.account_box.bind("<<ComboboxSelected>>", self._account_selected)

        self.list_host = tk.Frame(self.body, bg=BG)
        self.list_host.pack(fill="both", expand=True, padx=(px(16), px(8)), pady=(px(3), 0))
        # The scrollbar must fill the full inbox height.  Packing a 12px-tall
        # canvas without fill="y" clipped the painted track and thumb to a tiny
        # fragment at the middle of the list.
        self._scroll_range: Optional[tuple[float, float]] = None
        self._scroll_thumb: Optional[tuple[int, int]] = None
        self._scrollbar_hover = False
        self.scrollbar = tk.Canvas(self.list_host, bg=BG, width=px(8), height=px(12), highlightthickness=0, bd=0, cursor="hand2")
        self.scrollbar.pack(side="right", fill="y", padx=(px(4), 0))
        self.scrollbar.bind("<Button-1>", self._scroll_from_pointer)
        self.scrollbar.bind("<B1-Motion>", self._scroll_from_pointer)
        self.scrollbar.bind("<Configure>", lambda _e: self._draw_scrollbar(), add="+")
        self.scrollbar.bind("<Enter>", lambda _e: self._set_scrollbar_hover(True), add="+")
        self.scrollbar.bind("<Leave>", lambda _e: self._set_scrollbar_hover(False), add="+")
        self.list_canvas = tk.Canvas(self.list_host, bg=BG, width=px(CARD_WIDTH), height=px(12), highlightthickness=0, bd=0, yscrollincrement=px(26))
        self.list_canvas.pack(side="left", fill="both", expand=True)
        self.list_inner = tk.Frame(self.list_canvas, bg=BG)
        self._list_window = self.list_canvas.create_window((0, 0), window=self.list_inner, anchor="nw", width=px(CARD_WIDTH))
        self.list_canvas.configure(yscrollcommand=self._on_list_scroll)
        self.list_inner.bind("<Configure>", self._on_inner_configure)

        self.footer = tk.Frame(self.body, bg=BG)
        self.footer.pack(fill="x", padx=px(16), pady=(px(9), 0))
        # Primary grip for the right-docked widget: drag left to grow wider
        # and down to grow taller.  The right-hand grip remains available too.
        self.footer_grip_left = ResizeGrip(self.footer, BG, lambda e: self.resize_begin(e, "left"), self.resize_move, self.resize_end, cursor="size_ne_sw")
        self.footer_grip_left.pack(side="left", padx=(0, px(5)))
        self.settings_button = SoftButton(self.footer, "邮箱管理", self.open_settings, width=166, height=36, fill=PANEL, fg=TEXT, hover_fill=PANEL_2, hover_fg=TEXT, outline=BORDER, font=("Microsoft YaHei UI", 9), radius=12, parent_bg=BG, icon="gear", icon_size=px(18))
        self.settings_button.pack(side="left")
        self.demo_button = SoftButton(self.footer, "演示预览", self.show_demo, width=102, height=36, fill=PANEL, fg=MUTED, hover_fill=PANEL_2, hover_fg=TEXT, font=("Microsoft YaHei UI", 9), radius=12, parent_bg=BG)
        self.demo_button.pack(side="left", padx=(px(8), 0))
        self.footer_note = tk.Label(self.footer, text="●  IMAP 安全连接 · 凭据仅存本机", bg=BG, fg="#66bdaa", font=("Microsoft YaHei UI", 7), anchor="e")
        self.footer_grip = ResizeGrip(self.footer, BG, self.resize_begin, self.resize_move, self.resize_end)
        self.footer_grip.pack(side="right", padx=(px(4), 0))
        self.footer_note.pack(side="right", padx=(0, px(2)))
        self.enable_drag_targets(self.header)

    def enable_drag_targets(self, widget: tk.Misc) -> None:
        """Make passive header/card areas draggable without stealing clicks from controls."""
        if isinstance(widget, (tk.Button, tk.Entry, ttk.Entry, ttk.Combobox, SoftButton, MailboxTabs, ResizeGrip)):
            return
        if not getattr(widget, "_mailisland_drag_enabled", False):
            widget.bind("<ButtonPress-1>", self.drag_begin, add="+")
            widget.bind("<B1-Motion>", self.drag_move, add="+")
            widget.bind("<ButtonRelease-1>", self.drag_end, add="+")
            widget._mailisland_drag_enabled = True
        for child in widget.winfo_children():
            self.enable_drag_targets(child)

    # --------------------------------------------------------------- providers
    def _accounts_for_kind(self, kind: str) -> list[Account]:
        if kind == "all":
            return list(self.accounts)
        return [a for a in self.accounts if mailbox_kind(a.provider, a.auth_type) == kind]

    def _ensure_choice(self, kind: str, accounts: list[Account]) -> str:
        keys = [account_key(a.provider, a.email) for a in accounts]
        choice = self.choice_by_kind.get(kind)
        if kind == "all":
            valid = choice == "__all__" or choice in keys
            if len(accounts) <= 1:
                valid = choice in keys
            if not valid:
                choice = "__all__" if len(accounts) > 1 else (keys[0] if keys else "__none__")
        else:
            if len(accounts) <= 1 and choice == "__all__":
                choice = keys[0] if keys else "__none__"
            if choice not in keys and choice != "__all__":
                choice = "__all__" if len(accounts) > 1 else (keys[0] if keys else "__none__")
        self.choice_by_kind[kind] = choice
        return choice

    def _scope_accounts(self) -> list[Account]:
        candidates = self._accounts_for_kind(self.selected_kind)
        choice = self._ensure_choice(self.selected_kind, candidates)
        if choice in ("__all__", "__none__", "__demo__"):
            return candidates
        return [a for a in candidates if account_key(a.provider, a.email) == choice]

    def _refresh_account_control(self) -> None:
        if self.demo_mode and not self.accounts:
            self._account_option_keys = ["__demo__"]
            self.account_box.configure(values=["演示预览 · 示例数据"], state="disabled")
            self.account_display_var.set("演示预览 · 示例数据")
            return
        candidates = self._accounts_for_kind(self.selected_kind)
        key = self._ensure_choice(self.selected_kind, candidates)
        keys: list[str] = []
        values: list[str] = []
        if len(candidates) > 1:
            style = PROVIDER_STYLE[self.selected_kind] if self.selected_kind in PROVIDER_STYLE else {"label": "全部"}
            values.append("全部账号" if self.selected_kind == "all" else f"全部 {style['label']} 账号")
            keys.append("__all__")
        for account in candidates:
            keys.append(account_key(account.provider, account.email))
            values.append(ellipsize(f"{account.name}  ·  {account.email}", 38))
        self._account_option_keys = keys
        if key in keys:
            index = keys.index(key)
        else:
            index = 0 if keys else -1
        self.account_box.configure(values=values, state="readonly" if values else "disabled")
        self.account_display_var.set(values[index] if index >= 0 else "暂无已配置账号")

    def _select_kind(self, kind: str) -> None:
        if kind not in ("all", "gmail", "qq", "outlook"):
            return
        self.selected_kind = kind
        self.config_data["selected_mailbox"] = kind
        try:
            save_config(self.config_data)
        except OSError:
            pass
        self._toast = None
        if not self.expanded:
            self.toggle_expanded()
        else:
            self.render_body()

    def _account_selected(self, _event: Any = None) -> None:
        index = self.account_box.current()
        if 0 <= index < len(self._account_option_keys):
            self.choice_by_kind[self.selected_kind] = self._account_option_keys[index]
        self._toast = None
        self.render_body()

    # --------------------------------------------------------------- lifecycle
    def start_fetcher(self) -> None:
        if self.fetcher:
            self.fetcher.stop()
        # A stopped worker may still be finishing one network request. Give
        # the new snapshot its own inbox so a late reply from the old account
        # list can never overwrite or finish the refreshed view.
        self.result_queue = queue.Queue()
        raw = self.config_data.get("accounts", [])
        self.accounts = [a for a in normalized_accounts(raw) if a.enabled]
        self.fetcher = MailFetcher(self.accounts, self.result_queue, self._persist_outlook_refresh_token, recent_limit=RECENT_LIMIT)
        self._loading = bool(self.accounts)
        self._update_header_status()
        self.fetcher.start(int(self.config_data.get("poll_seconds", 60)))
        if self.demo_mode and not self.accounts:
            self.show_demo()

    def _persist_outlook_refresh_token(self, email: str, refresh_token: str) -> None:
        """Microsoft may rotate refresh tokens; keep our local copy current."""
        with CONFIG_LOCK:
            for item in self.config_data.get("accounts", []):
                if item.get("auth_type") == "outlook_oauth" and item.get("email", "").lower() == email.lower():
                    item["refresh_token"] = refresh_token
                    break
            save_config(self.config_data)

    def reload_accounts(self) -> None:
        if self.fetcher:
            self.fetcher.stop()
        raw = self.config_data.get("accounts", [])
        self.accounts = [a for a in normalized_accounts(raw) if a.enabled]
        self.snapshots = {}
        self._dismissed_errors.clear()
        self._toast = None
        self._loading = bool(self.accounts)
        self.demo_mode = not bool(self.accounts)
        self.render_body() if self.expanded else self.toggle_expanded()
        self.start_fetcher()

    def manual_refresh(self) -> None:
        if not self.accounts:
            self.show_demo()
            return
        self.demo_mode = False
        self.reload_accounts()

    # ------------------------------------------------------- glass appearance
    def _native_window_handle(self) -> int:
        return int(self.wm_frame(), 0)

    def _apply_rounded_window(self) -> None:
        """Ask DWM for native rounded corners in both compact and open forms."""
        try:
            _native_set_rounded(self._native_window_handle())
        except (tk.TclError, ValueError):
            pass

    def _apply_native_acrylic(self, enabled: bool) -> None:
        """Enable/disable Windows' native Acrylic material on the top-level HWND."""
        try:
            self._glass_native_ok = _native_set_acrylic(self._native_window_handle(), enabled, GLASS_TINT_RGB)
        except (tk.TclError, ValueError):
            self._glass_native_ok = False

    def _apply_window_effects(self) -> None:
        """Apply border radius and the configured frosted-glass strength."""
        self._apply_rounded_window()
        try:
            if self.glass_enabled:
                self._apply_native_acrylic(True)
                self.attributes("-alpha", max(0.55, self.glass_opacity / 100.0))
            else:
                self._apply_native_acrylic(False)
                self.attributes("-alpha", 1.0)
        except tk.TclError:
            pass

    def set_appearance(self, *, glass: Optional[bool] = None, opacity: Optional[int] = None, save: bool = False) -> None:
        if glass is not None:
            self.glass_enabled = bool(glass)
        if opacity is not None:
            try:
                self.glass_opacity = max(GLASS_MIN_OPACITY, min(GLASS_MAX_OPACITY, int(opacity)))
            except (TypeError, ValueError):
                pass
        self._apply_window_effects()
        if save:
            self.config_data["glass_enabled"] = self.glass_enabled
            self.config_data["glass_opacity"] = self.glass_opacity
            try:
                save_config(self.config_data)
            except OSError:
                pass

    # --------------------------------------------------------------- topmost
    def set_topmost(self, enabled: bool, *, save: bool = False) -> None:
        self.always_on_top = bool(enabled)
        try:
            self.attributes("-topmost", self.always_on_top)
        except tk.TclError:
            pass
        self._sync_taskbar_presence()
        if hasattr(self, "pin_button"):
            if self.always_on_top:
                self.pin_button.update_style(fill=ACCENT, fg="#091120", hover_fill=ACCENT_HOVER, hover_fg="#091120", outline="")
            else:
                self.pin_button.update_style(fill=PANEL_2, fg=MUTED, hover_fill=PANEL_3, hover_fg=TEXT, outline=BORDER)
        if save:
            self.config_data["always_on_top"] = self.always_on_top
            try:
                save_config(self.config_data)
            except OSError:
                pass
        if hasattr(self, "_tray_pin_var"):
            self._tray_pin_var.set(self.always_on_top)
        self._apply_window_effects()

    def set_autostart(self, enabled: bool) -> bool:
        """Enable/disable the real HKCU Run entry, rolling back on failure."""
        wanted = bool(enabled)
        if self._exiting:
            return False
        try:
            set_autostart_enabled(wanted)
        except OSError as exc:
            try:
                messagebox.showerror("无法更新开机自启", f"未能修改 Windows 开机启动项：\n{exc}", parent=self._settings_window or self)
            except tk.TclError:
                pass
            return False
        self.auto_start = wanted
        return True

    def _sync_taskbar_presence(self) -> None:
        """Make an unpinned widget recoverable from the Windows taskbar.

        A pinned borderless widget stays out of the taskbar. Once the user
        turns pinning off, giving it a normal app-button lets them restore it
        even after a maximized window has covered it completely.
        """
        if sys.platform != "win32":
            return
        try:
            self.update_idletasks()
            # On Windows, winfo_id() is Tk's child drawing window. Explorer
            # only creates taskbar buttons for the native top-level wrapper
            # returned by wm_frame(). Styling the child alone has no effect on
            # the taskbar (and leaves a stale button behind after re-pinning).
            hwnd = int(self.wm_frame(), 0)
            user32 = ctypes.windll.user32
            getter = user32.GetWindowLongPtrW
            setter = user32.SetWindowLongPtrW
            getter.argtypes = [ctypes.c_void_p, ctypes.c_int]
            getter.restype = ctypes.c_ssize_t
            setter.argtypes = [ctypes.c_void_p, ctypes.c_int, ctypes.c_ssize_t]
            setter.restype = ctypes.c_ssize_t
            ex_style = getter(hwnd, -20)
            if self.always_on_top:
                wanted = (ex_style & ~0x00040000) | 0x00000080  # tool window, no taskbar button
            else:
                wanted = (ex_style & ~0x00000080) | 0x00040000  # normal app window, with taskbar button
            if wanted != ex_style:
                setter(hwnd, -20, wanted)
                # Explorer only re-evaluates the button when visibility changes.
                if self.state() == "normal":
                    user32.ShowWindow(hwnd, 0)
                    user32.ShowWindow(hwnd, 4)  # SW_SHOWNOACTIVATE
                    self.attributes("-topmost", self.always_on_top)
        except (AttributeError, OSError, tk.TclError):
            pass

    def toggle_topmost(self) -> None:
        self.set_topmost(not self.always_on_top, save=True)

    # ------------------------------------------------------------------ window
    def _apply_responsive_layout(self) -> None:
        """Resize horizontal building blocks while keeping text line lengths sensible."""
        if not hasattr(self, "tabs"):
            return
        delta = self._main_width - px(MAIN_WIDTH)
        self._card_w = max(px(260), px(CARD_WIDTH) + delta)
        self.tabs.set_width_px(max(px(280), px(MAIN_WIDTH - 32) + delta))
        self.list_canvas.configure(width=self._card_w)
        try:
            self.list_canvas.itemconfigure(self._list_window, width=self._card_w)
        except tk.TclError:
            pass
        if hasattr(self, "footer_note"):
            if self._main_width >= px(520):
                note = "●  IMAP 安全连接 · 凭据仅存本机"
            elif self._main_width >= px(448):
                note = "●  IMAP 安全连接"
            else:
                # The narrow layout has two resize corners plus both action
                # buttons; hiding the decorative badge avoids clipping them.
                note = ""
            self.footer_note.configure(text=note)

    def position_window(self, width: int, height: int) -> None:
        self.update_idletasks()
        # Width belongs to the user once resized.  Expanding must never alter
        # it or the top-left anchor; all horizontal layout is derived from it.
        width = self._main_width
        if self.expanded and self._user_height is not None:
            height = self._user_height
        work_left, work_top, work_right, work_bottom = _work_area()
        work_w, work_h = max(1, work_right - work_left), max(1, work_bottom - work_top)
        width = min(width, work_w)
        height = min(height, work_h)
        if self._user_moved:
            if self._window_xy is None:
                self._window_xy = (self.winfo_x(), self.winfo_y())
            current_x, current_y = self._window_xy
            # Keep the whole widget on the current desktop.  Both expanded and
            # collapsed states share this top-left anchor.
            x = max(work_left, min(current_x, max(work_left, work_right - width)))
            y = max(work_top, min(current_y, max(work_top, work_bottom - height)))
        else:
            x = max(work_left, work_right - width - px(24))
            y = min(work_top + px(36), max(work_top, work_bottom - height))
        self._display_xy = (x, y)
        if not self._user_moved:
            self._window_xy = (x, y)
        self.geometry(f"{width}x{height}+{x}+{y}")
        # An overrideredirect Tk window can discard the first geometry
        # request on Windows while its native acrylic surface is created.
        # Re-apply the calculated anchor once the window is mapped so a
        # restored/remembered position sticks even in the collapsed state.
        self.after(180, self._commit_initial_geometry)
        if self._user_moved and self._window_xy != self._persisted_xy:
            self._schedule_position_save()

    def _schedule_size_save(self) -> None:
        if self._exiting:
            return
        if self._size_job:
            try:
                self.after_cancel(self._size_job)
            except tk.TclError:
                pass
        self._size_job = self.after(280, self._persist_window_size)

    def _persist_window_size(self) -> None:
        self._size_job = None
        if self._exiting:
            return
        size: dict[str, int] = {"width": int(self._main_width)}
        if self._user_height is not None:
            size["height"] = int(self._user_height)
        with CONFIG_LOCK:
            self.config_data["window_size"] = size
            try:
                save_config(self.config_data)
            except OSError:
                return

    def resize_begin(self, event: tk.Event, side: str = "right") -> None:
        if self._exiting:
            return
        try:
            self.update_idletasks()
            self._resize_start = (int(event.x_root), int(event.y_root), int(self._main_width), int(self._expanded_height or self.winfo_height()))
            self._resize_side = "left" if side == "left" else "right"
            self._resize_right = int(self.winfo_x()) + int(self.winfo_width())
            self._resize_top = int(self.winfo_y())
            self.drag_start = None
        except (tk.TclError, TypeError, ValueError):
            self._resize_start = None

    def resize_move(self, event: tk.Event) -> None:
        if self._resize_start is None or self._exiting:
            return
        sx, sy, start_w, start_h = self._resize_start
        work_left, work_top, work_right, work_bottom = _work_area()
        dx = int(event.x_root) - sx
        dy = int(event.y_root) - sy
        # Two grips share one geometry engine.  The right grip behaves like
        # a classic bottom-right border.  The left grip keeps the right edge
        # fixed, so a widget docked near the right screen edge can still grow
        # leftwards; the pointer stays on the visible corner while doing so.
        if self._resize_side == "left":
            right_edge = self._resize_right
            available_w = max(px(260), right_edge - work_left)
            min_w = min(px(MAIN_MIN_WIDTH), available_w)
            max_w = max(min_w, min(px(MAIN_MAX_WIDTH), available_w))
            new_w = max(min_w, min(start_w - dx, max_w))
            x = right_edge - new_w
            y = self._resize_top
        else:
            x, y = int(self.winfo_x()), int(self.winfo_y())
            available_w = max(px(260), work_right - x)
            min_w = min(px(MAIN_MIN_WIDTH), available_w)
            max_w = max(min_w, min(px(MAIN_MAX_WIDTH), available_w))
            new_w = max(min_w, min(start_w + dx, max_w))
        self._main_width = int(new_w)
        if self.expanded:
            available_h = max(px(280), work_bottom - y - px(8))
            min_h = min(px(MAIN_MIN_HEIGHT), available_h)
            max_h = max(min_h, min(px(1600), available_h))
            new_h = max(min_h, min(start_h + dy, max_h))
            self._user_height = int(new_h)
            self._expanded_height = int(new_h)
        else:
            new_h = int(self.winfo_height())
        self._user_moved = True
        self._window_xy = (int(x), int(y))
        self._display_xy = (int(x), int(y))
        try:
            self.geometry(f"{self._main_width}x{new_h}+{x}+{y}")
        except tk.TclError:
            return
        self._apply_responsive_layout()
        if self._resize_redraw_job is None:
            try:
                self._resize_redraw_job = self.after(24, self._redraw_after_resize)
            except tk.TclError:
                self._resize_redraw_job = None

    def _redraw_after_resize(self) -> None:
        self._resize_redraw_job = None
        if self._exiting or self._resize_start is None:
            return
        if self.expanded:
            try:
                fraction = self.list_canvas.yview()[0]
            except tk.TclError:
                fraction = 0.0
            self.render_body()
            try:
                self.list_canvas.yview_moveto(fraction)
            except tk.TclError:
                pass

    def resize_end(self, _event: Optional[tk.Event] = None) -> None:
        if self._resize_start is None:
            return
        self._resize_start = None
        if self._resize_redraw_job:
            try:
                self.after_cancel(self._resize_redraw_job)
            except tk.TclError:
                pass
            self._resize_redraw_job = None
        if self.expanded:
            self.render_body()
        else:
            self.position_window(self._main_width, px(82))
        self._schedule_size_save()

    def _reveal_initial_window(self) -> None:
        """Map the root for the first time at its final remembered anchor."""
        self._initial_reveal_job = None
        if self._exiting:
            return
        try:
            self.update_idletasks()
            self._commit_initial_geometry()
            self.deiconify()
            self.update_idletasks()
            self._commit_initial_geometry()
            self.set_topmost(self.always_on_top, save=False)
            self.lift()
        except tk.TclError:
            pass

    def _commit_initial_geometry(self) -> None:
        if self._exiting or self._display_xy is None:
            return
        x, y = self._display_xy
        self.update_idletasks()
        self.geometry(f"{self._main_width}x{self.winfo_height()}+{x}+{y}")

    def _schedule_position_save(self) -> None:
        if not self._user_moved or self._exiting:
            return
        if self._position_job:
            try:
                self.after_cancel(self._position_job)
            except tk.TclError:
                pass
        self._position_job = self.after(320, self._persist_window_position)

    def _persist_window_position(self) -> None:
        self._position_job = None
        if not self._user_moved or self._window_xy is None or self._exiting:
            return
        position = {"x": int(self._window_xy[0]), "y": int(self._window_xy[1])}
        with CONFIG_LOCK:
            self.config_data["window_position"] = position
            try:
                save_config(self.config_data)
            except OSError:
                return
        self._persisted_xy = self._window_xy

    def toggle_expanded(self) -> None:
        self.expanded = not self.expanded
        if self.expanded:
            self.expand_button.update_style(text="", icon="chevron-up")
            self.render_body()
        else:
            self._toast = None
            self.body.pack_forget()
            self._expanded_height = None
            self.expand_button.update_style(text="", icon="chevron-down")
            self.position_window(self._main_width, px(82))
            self._update_header_status()

    def _visible_items(self) -> list[MailItem]:
        if self.demo_mode:
            items = list(self.items)
            if self.selected_kind != "all":
                items = [i for i in items if mailbox_kind(i.provider) == self.selected_kind]
            return items
        items: list[MailItem] = []
        for account in self._scope_accounts():
            items.extend(self.snapshots.get(account_key(account.provider, account.email), {}).get("items", []))
        items.sort(key=lambda i: (i.received_ts, i.uid), reverse=True)
        return items

    def _scope_errors(self) -> list[tuple[Account, str]]:
        result: list[tuple[Account, str]] = []
        if self.demo_mode:
            return result
        for account in self._scope_accounts():
            message = self.snapshots.get(account_key(account.provider, account.email), {}).get("error", "")
            if message:
                result.append((account, message))
        return result

    def _scope_notices(self) -> list[tuple[Account, dict[str, Any]]]:
        """Temporary failures which the fetcher is already recovering from."""
        result: list[tuple[Account, dict[str, Any]]] = []
        if self.demo_mode:
            return result
        for account in self._scope_accounts():
            snapshot = self.snapshots.get(account_key(account.provider, account.email), {})
            if snapshot.get("retrying") and snapshot.get("notice"):
                result.append((account, snapshot))
        return result

    def _update_header_status(self) -> None:
        if not hasattr(self, "status_label"):
            return
        recent_count = len(self._visible_items())
        color = MUTED
        clickable = False
        if self._toast:
            status, color = self._toast
        elif self.demo_mode:
            status = "演示预览 · 设置后连接真实邮箱"
            color = ACCENT_2
        elif not self.accounts:
            status = "尚未添加邮箱"
        elif not self._accounts_for_kind(self.selected_kind):
            label = PROVIDER_STYLE.get(self.selected_kind, {}).get("label", "该类型")
            status = f"还没有 {label} 账号"
        elif self._loading:
            status = "正在连接邮箱…"
            color = ACCENT_2
        else:
            errors = self._scope_errors()
            if errors:
                if len(errors) == 1:
                    kind = mailbox_kind(errors[0][0].provider, errors[0][0].auth_type)
                    status = f"{PROVIDER_STYLE[kind]['label']} 连接异常 · 点此查看"
                else:
                    status = f"{len(errors)} 个账号连接异常 · 点此查看"
                color = DANGER
                clickable = True
            elif self._scope_notices():
                retrying = self._scope_notices()
                if len(retrying) == 1:
                    kind = mailbox_kind(retrying[0][0].provider, retrying[0][0].auth_type)
                    status = f"{PROVIDER_STYLE[kind]['label']} 自动重连中…"
                else:
                    status = f"{len(retrying)} 个账号自动重连中…"
                color = "#ffd187"
            elif any(account_key(a.provider, a.email) in self.snapshots for a in self._scope_accounts()):
                stamp = datetime.fromtimestamp(self._last_refresh).strftime("%H:%M") if self._last_refresh else "刚刚"
                status = f"已同步 · {stamp} 更新"
                color = "#7fe3cf"
            else:
                status = "等待收取近期邮件…"
        # At narrow widths keep the status text short enough for the action
        # buttons to stay visible; the full message is still in the card.
        status_width = 32 if self._main_width >= px(448) else 24
        self.status_label.configure(text=ellipsize(status, status_width), width=status_width, fg=color, cursor="hand2" if clickable else "arrow")
        self.count_badge.update_style(text=str(recent_count), fill=ACCENT if recent_count else PANEL_2, fg="#091120" if recent_count else MUTED, font=("Segoe UI", 9, "bold"))

    def _show_errors(self) -> None:
        if self.demo_mode or not (self._scope_errors() or self._scope_notices()):
            return
        self._dismissed_errors.difference_update(account_key(a.provider, a.email) for a, _ in self._scope_errors())
        if not self.expanded:
            self.toggle_expanded()
        else:
            self.render_body()
        self.list_canvas.yview_moveto(0)

    # ------------------------------------------------------------- rendering
    def _clear_list(self) -> None:
        for child in self.list_inner.winfo_children():
            child.destroy()

    def _on_inner_configure(self, _event: Any = None) -> None:
        self.list_canvas.configure(scrollregion=(0, 0, self._card_w, max(1, self.list_inner.winfo_reqheight())))

    def _on_list_scroll(self, first: str, last: str) -> None:
        try:
            lo, hi = float(first), float(last)
        except ValueError:
            return
        self._scroll_range = (max(0.0, lo), min(1.0, hi))
        self._draw_scrollbar()

    def _draw_scrollbar(self) -> None:
        """Paint a full-height rounded scrollbar in proportion to the viewport."""
        try:
            self.scrollbar.delete("all")
            height = max(1, int(self.scrollbar.winfo_height()))
        except tk.TclError:
            return
        self._scroll_thumb = None
        if self._scroll_range is None:
            return
        lo, hi = self._scroll_range
        visible = hi - lo
        if visible >= 0.9999 or height <= px(10):
            return
        width = max(px(6), int(self.scrollbar.winfo_width()))
        center = width / 2.0
        half = max(px(2), px(2.5))
        # A visible track tells the user that the inbox can scroll; the thumb
        # size reflects how much of the list is currently visible.
        draw_round_rect(self.scrollbar, center - half, 0, center + half - 1, height - 1, half, fill="#22324b")
        thumb_h = int(max(px(32), visible * height))
        thumb_h = max(px(20), min(height, thumb_h))
        # Tk reports ``lo`` in [0, 1 - visible], not [0, 1].  Normalize it so
        # the thumb reaches the real bottom of the track together with the
        # last message instead of stopping partway down.
        scrollable = max(1e-9, 1.0 - visible)
        progress = max(0.0, min(1.0, lo / scrollable))
        top = int(round(progress * (height - thumb_h)))
        self._scroll_thumb = (top, thumb_h)
        color = "#8ba7dc" if self._scrollbar_hover else "#536fa3"
        draw_round_rect(self.scrollbar, center - half, top, center + half - 1, top + thumb_h - 1, half, fill=color)

    def _set_scrollbar_hover(self, hover: bool) -> None:
        if self._scrollbar_hover != hover:
            self._scrollbar_hover = hover
            self._draw_scrollbar()

    def _on_mousewheel(self, event: tk.Event) -> None:
        if not self.expanded:
            return
        try:
            delta = -1 if event.delta > 0 else 1
            if self.list_canvas.bbox("all") is None:
                return
            self.list_canvas.yview_scroll(delta * 2, "units")
        except tk.TclError:
            pass

    def _scroll_from_pointer(self, event: tk.Event) -> None:
        try:
            height = max(1, int(self.scrollbar.winfo_height()))
            if self._scroll_thumb is None:
                return
            _top, thumb_h = self._scroll_thumb
            travel = height - thumb_h
            if travel <= 0:
                return
            # Drag the thumb under the pointer instead of using a fixed offset;
            # reaching either end scrolls cleanly to the first/last item.
            top = max(0.0, min(float(travel), float(event.y) - thumb_h / 2.0))
            self.list_canvas.yview_moveto(top / travel)
        except tk.TclError:
            pass

    def render_body(self) -> None:
        if not self.expanded:
            return
        self._apply_responsive_layout()
        self._clear_list()
        self._refresh_account_control()
        self._update_header_status()
        self.body.pack(fill="both", expand=True)
        visible = self._visible_items()
        self.items = self.items if self.demo_mode else visible
        errors = self._scope_errors()
        shown_error = False
        for account, message in errors:
            key = account_key(account.provider, account.email)
            if key not in self._dismissed_errors:
                self._error_card(account, message)
                shown_error = True
        # A recovered/transient connection should not wipe the inbox or show
        # the red "check your credentials" card.  Keep the cached cards and
        # add a compact amber status banner while the worker retries itself.
        notices = self._scope_notices()
        for account, snapshot in notices:
            self._retry_card(account, snapshot)
        shown_error = shown_error or bool(notices)
        for item in visible:
            self._mail_card(item)
        if not visible and not shown_error:
            if self.demo_mode:
                self._empty_state("演示预览", "这里会显示当前邮箱类型的近期邮件。", None, None, ACCENT)
            elif self._loading and self._scope_accounts():
                self._empty_state("正在同步近期邮件…", "正在通过加密 IMAP 连接邮箱，请稍候。", None, None, ACCENT)
            elif self.selected_kind != "all" and not self._accounts_for_kind(self.selected_kind):
                label = PROVIDER_STYLE[self.selected_kind]["label"]
                provider = {"gmail": "Gmail", "qq": "QQ 邮箱", "outlook": OUTLOOK_PROVIDER}.get(self.selected_kind)
                self._empty_state(f"连接你的 {label} 邮箱", "添加账号后，可在这里浏览该邮箱的近期邮件。", f"添加 {label.split(' ')[0]} 账号", lambda p=provider: self.open_settings(provider_hint=p), PROVIDER_STYLE[self.selected_kind]["color"])
            elif not shown_error:
                self._empty_state("收件箱很安静", "所选账号暂时没有可显示的近期邮件。", None, None, ACCENT_2)
        self.enable_drag_targets(self.list_inner)
        self.update_idletasks()
        self._on_inner_configure()
        content_height = max(1, self.list_inner.winfo_reqheight())
        self.list_canvas.configure(height=content_height)
        self.update_idletasks()
        # The header/tabs/account row/footer stay fixed.  Only the mail
        # viewport grows with the user's chosen window height; all other rows
        # re-wrap to the chosen width.
        work_left, work_top, work_right, work_bottom = _work_area()
        if self._user_moved and self._window_xy is not None:
            anchor_y = max(work_top, self._window_xy[1])
        else:
            anchor_y = work_top + px(36)
        natural_height = max(1, self.root_frame.winfo_reqheight())
        chrome_height = max(0, natural_height - content_height)
        max_window_height = max(px(MAIN_MIN_HEIGHT), work_bottom - anchor_y - px(8))
        if self._user_height is not None:
            desired_height = max(self._user_height, px(MAIN_MIN_HEIGHT))
        else:
            desired_height = natural_height
        target_height = min(desired_height, max_window_height)
        list_height = max(px(120), target_height - chrome_height)
        target_height = chrome_height + list_height
        self._expanded_height = int(target_height)
        self.list_canvas.configure(height=list_height)
        self.update_idletasks()
        self.position_window(self._main_width, target_height)
        self.after_idle(self._on_inner_configure)

    def _empty_state(self, title: str, description: str, button_text: Optional[str], command: Optional[Callable[[], None]], tint: str) -> None:
        holder = tk.Frame(self.list_inner, bg=BG)
        holder.pack(fill="x", pady=(px(18), px(20)))
        art = tk.Canvas(holder, width=px(76), height=px(76), bg=BG, highlightthickness=0, bd=0)
        art.pack()
        if _PIL_OK:
            art.create_image(0, 0, anchor="nw", image=_empty_art_photo(px(76), tint))
        else:
            draw_round_rect(art, px(4), px(4), px(72), px(72), px(24), fill="#111d34", outline=DIVIDER)
            draw_round_rect(art, px(20), px(25), px(56), px(49), px(7), fill=PANEL_2, outline=tint, width=px(1.5))
            art.create_line(px(23), px(29), px(38), px(40), px(53), px(29), fill=tint, width=px(2), capstyle="round", joinstyle="round")
        tk.Label(holder, text=title, bg=BG, fg=TEXT, font=("Microsoft YaHei UI", 12, "bold")).pack(pady=(px(12), px(4)))
        tk.Label(holder, text=description, bg=BG, fg=MUTED, font=("Microsoft YaHei UI", 9), justify="center", wraplength=max(px(220), self._card_w - px(92))).pack()
        if button_text and command:
            SoftButton(holder, button_text, command, width=154, height=35, fill=ACCENT, fg="#091120", hover_fill=ACCENT_HOVER, hover_fg="#091120", font=("Microsoft YaHei UI", 9, "bold"), parent_bg=BG).pack(pady=(px(14), 0))

    def _rounded_card(self, fill: str, outline: str) -> tuple[tk.Canvas, tk.Frame, int]:
        outer = tk.Canvas(self.list_inner, bg=BG, width=self._card_w, height=px(8), highlightthickness=0, bd=0)
        outer.pack(pady=(0, px(8)))
        holder = tk.Frame(outer, bg=fill)
        return outer, holder, px(16)

    def _finish_card(self, outer: tk.Canvas, holder: tk.Frame, fill: str, outline: str) -> tk.Canvas:
        holder.update_idletasks()
        pad_x, pad_y = px(16), px(12)
        inner_w = self._card_w - 2 * pad_x
        req_h = holder.winfo_reqheight()
        total_h = req_h + 2 * pad_y
        outer.configure(height=total_h)
        draw_round_rect(outer, 0, 0, self._card_w - 1, total_h - 1, px(17), fill=fill, outline=outline, width=px(1))
        outer.create_window(pad_x, pad_y, anchor="nw", window=holder, width=inner_w)
        return outer

    def _mail_card(self, item: MailItem) -> tk.Canvas:
        kind = mailbox_kind(item.provider)
        style = PROVIDER_STYLE[kind]
        accent = style["color"]
        outer, holder, _ = self._rounded_card(PANEL, BORDER)
        inner_w = self._card_w - px(32)
        width_ratio = max(0.75, min(1.9, self._card_w / max(1, px(CARD_WIDTH))))
        top = tk.Frame(holder, bg=PANEL)
        top.pack(fill="x")
        dot = tk.Canvas(top, width=px(8), height=px(8), bg=PANEL, highlightthickness=0, bd=0)
        draw_oval(dot, 0, 0, px(7), px(7), fill=accent)
        dot.pack(side="left", padx=(0, px(6)))
        tk.Label(top, text=style["label"], bg=PANEL, fg=accent, font=("Segoe UI", 8, "bold")).pack(side="left")
        tk.Label(top, text="·  " + ellipsize(item.account, int(22 * width_ratio)), bg=PANEL, fg=SUBTLE, font=("Microsoft YaHei UI", 8)).pack(side="left", padx=(px(3), 0))
        tk.Label(top, text="›", bg=PANEL, fg="#8bdcff", font=("Segoe UI", 13, "bold")).pack(side="right", padx=(px(4), 0))
        tk.Label(top, text=self.short_date(item.received), bg=PANEL, fg=SUBTLE, font=("Microsoft YaHei UI", 8)).pack(side="right")
        subject = ellipsize(item.subject, int(64 * width_ratio))
        tk.Label(holder, text=subject, bg=PANEL, fg=TEXT, font=("Microsoft YaHei UI", (11 if width_ratio < 1.45 else 12), "bold"), anchor="w", justify="left", wraplength=inner_w).pack(fill="x", pady=(px(7), px(2)))
        tk.Label(holder, text=ellipsize(item.sender, int(52 * width_ratio)), bg=PANEL, fg=MUTED, font=("Microsoft YaHei UI", 8), anchor="w").pack(fill="x")
        preview = ellipsize(item.preview, int(94 * width_ratio))
        tk.Label(holder, text=preview, bg=PANEL, fg="#bdcbe2", font=("Microsoft YaHei UI", 9), anchor="w", justify="left", wraplength=inner_w).pack(fill="x", pady=(px(5), 0))
        if item.code:
            row = tk.Frame(holder, bg=CODE_BG)
            row.pack(fill="x", pady=(px(10), 0))
            tk.Label(row, text="验证码", bg=CODE_BG, fg=ACCENT_2, font=("Microsoft YaHei UI", 8, "bold")).pack(side="left", padx=(px(11), px(7)), pady=px(8))
            tk.Label(row, text=item.code, bg=CODE_BG, fg=TEXT, font=("Consolas", 12, "bold")).pack(side="left", pady=px(5))
            SoftButton(row, "复制", lambda code=item.code: self.copy_code(code), width=58, height=27, fill=ACCENT, fg="#091120", hover_fill=ACCENT_HOVER, hover_fg="#091120", font=("Microsoft YaHei UI", 8, "bold"), radius=9, parent_bg=CODE_BG).pack(side="right", padx=px(6), pady=px(5))
        else:
            tk.Label(holder, text="查看全文  ›", bg=PANEL, fg="#8bdcff", font=("Microsoft YaHei UI", 8, "bold"), anchor="e").pack(fill="x", pady=(px(6), 0))
        card = self._finish_card(outer, holder, PANEL, BORDER)
        self._bind_mail_card(card, item)
        return card

    def _bind_mail_card(self, widget: tk.Misc, item: MailItem) -> None:
        """Make every non-button pixel of a mail card open the full message."""
        if isinstance(widget, (SoftButton, ResizeGrip)):
            return
        try:
            widget.configure(cursor="hand2")
        except tk.TclError:
            pass
        widget.bind("<ButtonRelease-1>", lambda _e, mail=item: self._mail_card_clicked(mail), add="+")
        for child in widget.winfo_children():
            self._bind_mail_card(child, item)

    def _mail_card_clicked(self, item: MailItem) -> None:
        if self._drag_moved or self._resize_start is not None or self._exiting:
            return
        self.open_mail_detail(item)

    def _error_card(self, account: Account, message: str) -> tk.Canvas:
        kind = mailbox_kind(account.provider, account.auth_type)
        style = PROVIDER_STYLE[kind]
        bg, border = "#251b2d", "#57364a"
        outer, holder, _ = self._rounded_card(bg, border)
        inner_w = self._card_w - px(32)
        top = tk.Frame(holder, bg=bg)
        top.pack(fill="x")
        tk.Label(top, text="!", bg=bg, fg=DANGER, font=("Segoe UI", 10, "bold")).pack(side="left", padx=(0, px(7)))
        tk.Label(top, text=f"{style['label']} · 需要检查", bg=bg, fg=DANGER, font=("Microsoft YaHei UI", 9, "bold")).pack(side="left")
        key = account_key(account.provider, account.email)
        SoftButton(top, "", lambda k=key: self._dismiss_error(k), width=23, height=23, fill=bg, fg=MUTED, hover_fill="#3d293b", hover_fg=TEXT, parent_bg=bg, icon="close", icon_size=px(18)).pack(side="right")
        tk.Label(holder, text=ellipsize(f"{account.name} · {account.email}", 52), bg=bg, fg="#d6a8b7", font=("Microsoft YaHei UI", 8), anchor="w").pack(fill="x", pady=(px(5), 0))
        tk.Label(holder, text=message, bg=bg, fg="#ffe1e5", font=("Microsoft YaHei UI", 9), justify="left", anchor="w", wraplength=inner_w).pack(fill="x", pady=(px(5), px(9)))
        actions = tk.Frame(holder, bg=bg)
        actions.pack(fill="x")
        SoftButton(actions, "检查或编辑账号", lambda k=key: self.open_settings(edit_account_key=k), width=128, height=28, fill="#402838", fg="#ffd4db", hover_fill="#523248", hover_fg=TEXT, font=("Microsoft YaHei UI", 8), radius=9, parent_bg=bg).pack(side="left")
        SoftButton(actions, "重新连接", self.manual_refresh, width=92, height=28, fill=bg, fg="#d6a8b7", hover_fill="#3d293b", hover_fg=TEXT, outline="#57364a", font=("Microsoft YaHei UI", 8), radius=9, parent_bg=bg).pack(side="left", padx=(px(7), 0))
        return self._finish_card(outer, holder, bg, border)

    def _retry_card(self, account: Account, snapshot: dict[str, Any]) -> tk.Canvas:
        """Non-blocking amber banner for a connection the worker retries itself."""
        kind = mailbox_kind(account.provider, account.auth_type)
        style = PROVIDER_STYLE[kind]
        bg, border, amber = "#29263a", "#66543c", "#ffd187"
        outer, holder, _ = self._rounded_card(bg, border)
        inner_w = self._card_w - px(32)
        top = tk.Frame(holder, bg=bg)
        top.pack(fill="x")
        tk.Label(top, text="↻", bg=bg, fg=amber, font=("Segoe UI Symbol", 10, "bold")).pack(side="left", padx=(0, px(7)))
        tk.Label(top, text=f"{style['label']} · 正在自动重连", bg=bg, fg=amber, font=("Microsoft YaHei UI", 9, "bold")).pack(side="left")
        attempt = int(snapshot.get("attempt", 1) or 1)
        wait_s = int(snapshot.get("retry_seconds", 0) or 0)
        cached_n = len(snapshot.get("items", []))
        tk.Label(top, text=f"第 {attempt} 次", bg=bg, fg="#c1aa8c", font=("Microsoft YaHei UI", 8)).pack(side="right")
        tk.Label(holder, text=ellipsize(f"{account.name} · {account.email}", 52), bg=bg, fg="#d8c3a4", font=("Microsoft YaHei UI", 8), anchor="w").pack(fill="x", pady=(px(5), 0))
        message = str(snapshot.get("notice", "")).replace("，请检查网络后重试。", "，正在后台自动恢复。")
        tk.Label(holder, text=message, bg=bg, fg="#fff0d4", font=("Microsoft YaHei UI", 9), justify="left", anchor="w", wraplength=inner_w).pack(fill="x", pady=(px(5), px(3)))
        suffix = f"约 {wait_s} 秒后自动重试" if wait_s else "即将自动重试"
        kept = f" · 已保留 {cached_n} 封邮件" if cached_n else " · 无需重新填写账号"
        tk.Label(holder, text=f"{suffix}{kept}，无需手动操作。", bg=bg, fg="#c1aa8c", font=("Microsoft YaHei UI", 8), justify="left", anchor="w", wraplength=inner_w).pack(fill="x", pady=(0, px(5)))
        return self._finish_card(outer, holder, bg, border)

    def _dismiss_error(self, key: str) -> None:
        self._dismissed_errors.add(key)
        self.render_body()

    @staticmethod
    def short_date(value: str) -> str:
        if not value:
            return "刚刚"
        try:
            parsed = email.utils.parsedate_to_datetime(value)
            if parsed is None:
                return "刚刚"
            if parsed.tzinfo is not None:
                parsed = parsed.astimezone()
            now = datetime.now(parsed.tzinfo) if parsed.tzinfo else datetime.now()
            if parsed.date() == now.date():
                return parsed.strftime("%H:%M")
            if abs((now.date() - parsed.date()).days) == 1:
                return "昨天 " + parsed.strftime("%H:%M")
            return parsed.strftime("%m月%d日")
        except Exception:
            return "刚刚"

    def copy_code(self, code: str) -> None:
        try:
            self.clipboard_clear()
            self.clipboard_append(code)
            self.update()
            self._show_toast(f"已复制验证码 {code}", ACCENT_2)
        except tk.TclError:
            pass

    def open_mail_detail(self, item: MailItem) -> None:
        if self._exiting:
            return
        existing = self._detail_window
        if existing is not None:
            try:
                if existing.winfo_exists():
                    existing.lift()
                    try:
                        existing.focus_force()
                    except tk.TclError:
                        pass
                    return
            except tk.TclError:
                pass
            self._detail_window = None
        try:
            self._detail_window = MailDetailWindow(self, item)
        except Exception:
            traceback.print_exc()
            self._detail_window = None
            self._show_toast("无法打开邮件详情，请稍后重试", DANGER)

    def _show_toast(self, text: str, color: str = ACCENT_2) -> None:
        self._toast = (text, color)
        self._update_header_status()
        if self._toast_job:
            try:
                self.after_cancel(self._toast_job)
            except tk.TclError:
                pass
        self._toast_job = self.after(2400, self._clear_toast)

    def _clear_toast(self) -> None:
        self._toast = None
        self._toast_job = None
        try:
            self._update_header_status()
        except tk.TclError:
            pass

    def show_demo(self) -> None:
        now = datetime.now().astimezone()
        stamp = now.strftime("%a, %d %b %Y %H:%M:%S %z")
        ts = time.time()
        code_body = (
            "你的 Google 登录验证码\n\n"
            "验证码：638241\n\n"
            "验证码仅用于本次登录，请勿向他人透露。\n"
            "如果这不是你本人操作，请前往账号安全中心检查登录活动。\n"
            "https://myaccount.google.com/security"
        )
        digest_body = (
            "团队通知\n\n"
            "本周版本进度与下周安排已经整理完毕，请查收。\n\n"
            "本周更新\n"
            "1. 完成消息卡片与磨砂窗口优化\n"
            "2. 提高多账号收取的稳定性\n"
            "3. 改进邮件阅读体验\n\n"
            "项目看板：https://example.com/roadmap\n"
            "会议纪要：https://example.com/notes/202612"
        )
        outlook_body = (
            "Microsoft 账户安全提醒\n\n"
            "我们检测到你的 Microsoft 账户有新的登录活动。\n\n"
            "如果这是你的操作，可以忽略这封邮件；如有疑问，请前往微软账号安全中心查看，并确认最近的活动记录。\n\n"
            "微软账号安全中心：https://account.microsoft.com/security"
        )
        self.items = [
            MailItem("demo-1", "演示账号", "Gmail", "Cloud Service <no-reply@example.com>", "你的 Google 登录验证码", "验证码仅用于本次登录，请勿向他人透露。", stamp, "638241", is_demo=True, received_ts=ts, body=code_body, links=["https://myaccount.google.com/security"]),
            MailItem("demo-2", "演示账号", "QQ 邮箱", "团队通知 <team@example.com>", "本周项目进展已更新", "本周版本进度与下周安排已经整理完毕，请查收附件。", stamp, "", is_demo=True, received_ts=ts - 480, body=digest_body, links=["https://example.com/roadmap", "https://example.com/notes/202612"]),
            MailItem("demo-3", "演示账号", OUTLOOK_PROVIDER, "Microsoft <account@example.com>", "检测到新的登录活动", "如果这是你的操作，可以忽略这封邮件；如有疑问，请前往微软账号安全中心查看。", stamp, "", is_demo=True, received_ts=ts - 960, body=outlook_body, links=["https://account.microsoft.com/security"]),
        ]
        self.demo_mode = True
        if not self.expanded:
            self.toggle_expanded()
        else:
            self.render_body()

    # ------------------------------------------------------------------- queue
    def process_queue(self) -> None:
        try:
            while True:
                result = self.result_queue.get_nowait()
                try:
                    self._handle_queue_result(result)
                except Exception:
                    # One malformed message or a transient Tk error must not
                    # stop the timer that drains all future account updates.
                    traceback.print_exc()
                    self._loading = False
                    self._last_refresh = time.time()
                    self._toast = ("界面刷新出现异常，请点击刷新重试", DANGER)
                    try:
                        self._update_header_status()
                    except tk.TclError:
                        pass
        except queue.Empty:
            pass
        finally:
            # Always keep the drain loop alive, even after an unexpected error.
            try:
                self._queue_job = self.after(220, self.process_queue)
            except tk.TclError:
                self._queue_job = None

    def _handle_queue_result(self, result: dict[str, Any]) -> None:
        kind = result.get("type")
        if kind == "status":
            if not self.accounts and not self.demo_mode:
                self.status_label.configure(text=ellipsize(result.get("text", "尚未添加邮箱"), 32), fg=MUTED)
        elif kind == "account":
            self._accept_account_result(result)
        elif kind == "batch_done":
            self._loading = False
            self._last_refresh = float(result.get("at", time.time()))
            self._update_header_status()
            if self.expanded and not self.demo_mode:
                self.render_body()

    def _accept_account_result(self, result: dict[str, Any]) -> None:
        key = str(result.get("key", ""))
        first = bool(result.get("first", False))
        items: list[MailItem] = list(result.get("items", []))
        error = str(result.get("error", "") or "")
        notice = str(result.get("notice", "") or "")
        retrying = bool(result.get("retrying", False)) and bool(notice)
        previous = self.snapshots.get(key, {})
        old = previous.get("items", [])
        recovered = bool(previous.get("retrying")) and not error and not retrying
        self.snapshots[key] = {
            "items": items, "error": error, "notice": notice, "retrying": retrying,
            "attempt": int(result.get("attempt", 0) or 0), "retry_seconds": int(result.get("retry_seconds", 0) or 0),
        }
        if not error:
            self._dismissed_errors.discard(key)
        if not first and not self.demo_mode:
            known = {item.uid for item in old}
            # UID is the stable per-account identity.  A newly observed UID is
            # a new message regardless of read flags (the UI deliberately has
            # no unread badge); MailItem has no ``unread`` attribute, and
            # referring to one here used to abort every automatic poll.  The
            # first poll only establishes the baseline, so old mail is quiet.
            fresh = [item for item in items if item.uid not in known]
            if fresh:
                if self._hidden_in_tray:
                    # Keep the inbox quiet and the main widget withdrawn;
                    # each new message gets a bottom-right, actionable popup.
                    self._enqueue_notifications(fresh)
                else:
                    try:
                        self.bell()
                    except tk.TclError:
                        pass
                    self._show_toast(f"收到 {len(fresh)} 封新邮件", ACCENT_2)
                    if not self.expanded:
                        self.toggle_expanded()
                    else:
                        self.render_body()
            elif recovered:
                self._show_toast("连接已自动恢复，邮件已同步", ACCENT_2)
        self._update_header_status()
        if self.expanded and not self.demo_mode:
            self.render_body()

    # ------------------------------------------------------- tray notifications
    def _enqueue_notifications(self, items: list[MailItem]) -> None:
        if not self._hidden_in_tray or self._exiting:
            return
        self._notification_queue.extend(items)
        if self._active_notification is None and self._notification_next_job is None:
            self._present_next_notification()

    def _present_next_notification(self) -> None:
        self._notification_next_job = None
        if self._exiting or not self._hidden_in_tray or self._active_notification is not None:
            return
        if not self._notification_queue:
            return
        item = self._notification_queue.pop(0)
        try:
            self._active_notification = MailToast(
                self, item,
                on_copy=self._copy_notification_code,
                on_open=self._open_from_notification,
                on_closed=self._notification_closed,
            )
        except Exception:
            # A notification failure must never interrupt IMAP polling.
            traceback.print_exc()
            self._active_notification = None
            if self._notification_queue:
                self._notification_next_job = self.after(600, self._present_next_notification)

    def _notification_closed(self, toast: MailToast) -> None:
        if self._active_notification is not toast:
            return
        self._active_notification = None
        if not self._exiting and self._hidden_in_tray and self._notification_queue and self._notification_next_job is None:
            # Brief breathing room between consecutive notifications so the
            # freshly copied code is never hidden in the same frame.
            self._notification_next_job = self.after(480, self._present_next_notification)

    def _copy_notification_code(self, code: str, toast: MailToast) -> None:
        if self._active_notification is not toast or self._exiting:
            return
        try:
            self.clipboard_clear()
            self.clipboard_append(code)
            self.update()
            toast.mark_copied()
        except tk.TclError:
            pass

    def _open_from_notification(self, toast: MailToast) -> None:
        if self._active_notification is not toast:
            return
        self._active_notification = None
        toast.close(notify=False)
        self.show_from_tray()

    def _clear_notifications(self) -> None:
        """Close any actionable popup when returning to the widget or quitting."""
        if self._notification_next_job:
            try:
                self.after_cancel(self._notification_next_job)
            except tk.TclError:
                pass
            self._notification_next_job = None
        self._notification_queue.clear()
        toast = self._active_notification
        self._active_notification = None
        if toast is not None:
            toast.close(notify=False)

    # ------------------------------------------------------------------ actions
    def open_settings(self, provider_hint: Optional[str] = None, edit_account_key: Optional[str] = None) -> None:
        existing = self._settings_window
        if existing is not None:
            try:
                if existing.winfo_exists():
                    existing.deiconify()
                    existing.lift()
                    existing.focus_force()
                    return
            except tk.TclError:
                pass
            self._settings_window = None
        self._settings_window = SettingsWindow(self, self.config_data, provider_hint=provider_hint, edit_account_key=edit_account_key)

    def drag_begin(self, event: tk.Event) -> None:
        self.drag_start = (event.x_root - self.winfo_x(), event.y_root - self.winfo_y())
        self._drag_origin = (int(event.x_root), int(event.y_root))
        self._drag_moved = False

    def drag_move(self, event: tk.Event) -> None:
        if not self.drag_start or self._drag_origin is None:
            return
        if not self._drag_moved:
            ox, oy = self._drag_origin
            if abs(event.x_root - ox) < px(3) and abs(event.y_root - oy) < px(3):
                return
            self._drag_moved = True
        work_left, work_top, work_right, work_bottom = _work_area()
        width, height = max(1, self.winfo_width()), max(1, self.winfo_height())
        x = event.x_root - self.drag_start[0]
        y = event.y_root - self.drag_start[1]
        max_x = max(work_left, work_right - width)
        if self.expanded:
            # A tall open window must remain fully reachable while moved.
            max_y = max(work_top, work_bottom - height)
        else:
            # Leave enough room below the compact bar for the expanded form.
            # On short screens render_body shortens the scrolling list instead
            # of moving the window, so both states share one top-left anchor.
            max_y = max(work_top, work_bottom - px(420))
        x = max(work_left, min(int(x), max_x))
        y = max(work_top, min(int(y), max_y))
        self._user_moved = True
        self._window_xy = (x, y)
        self._display_xy = (x, y)
        self.geometry(f"+{x}+{y}")

    def drag_end(self, _event: Optional[tk.Event] = None) -> None:
        if self.drag_start is None:
            return
        self.drag_start = None
        self._drag_origin = None
        if self._drag_moved and self._user_moved:
            self._window_xy = (int(self.winfo_x()), int(self.winfo_y()))
            self._schedule_position_save()
        # A completed title drag must not disable later mail-card clicks.
        self._drag_moved = False

    # ------------------------------------------------------------- tray/close
    def _build_tray(self) -> None:
        try:
            menu = tk.Menu(
                self, tearoff=0, bg=PANEL, fg=TEXT, activebackground=ACCENT,
                activeforeground="#091120", disabledforeground=SUBTLE,
                selectcolor=ACCENT_2, bd=0, relief="flat", font=("Microsoft YaHei UI", 9),
            )
            self._tray_menu = menu
            self._tray_pin_var = keep_tk_variable(tk.BooleanVar(value=self.always_on_top))
            menu.add_command(label="显示 Mail Island", command=self.show_from_tray)
            menu.add_command(label="立即刷新邮件", command=self.manual_refresh)
            menu.add_command(label="邮箱管理…", command=self._tray_open_settings)
            menu.add_separator()
            menu.add_checkbutton(label="窗口始终置顶", variable=self._tray_pin_var, command=self._tray_toggle_pin)
            menu.add_separator()
            menu.add_command(label="退出 Mail Island", command=self.quit_app)
            self._tray = TrayIcon(self, "Mail Island · 点击显示，右键菜单", self.show_from_tray, self._show_tray_menu)
        except Exception:
            self._tray = None

    def _show_tray_menu(self) -> None:
        if self._exiting or self._tray_menu is None:
            return
        self._tray_pin_var.set(self.always_on_top)
        try:
            x, y = self.winfo_pointerxy()
            self._tray_menu.tk_popup(x, y)
        finally:
            try:
                self._tray_menu.grab_release()
            except tk.TclError:
                pass

    def _tray_toggle_pin(self) -> None:
        if self._exiting:
            return
        self.set_topmost(bool(self._tray_pin_var.get()), save=True)

    def _tray_open_settings(self) -> None:
        if self._exiting:
            return
        self.show_from_tray()
        self.open_settings()

    def hide_to_tray(self) -> None:
        """The main window's X button hides the widget without stopping IMAP sync."""
        if self._exiting:
            return
        if self._tray is None or not self._tray.visible:
            # Never leave the user with an unreachable hidden process.
            self.quit_app()
            return
        if self.state() == "withdrawn":
            return
        try:
            self.drag_start = None
            self._drag_moved = False
            self._resize_start = None
            for job_name in ("_position_job", "_size_job", "_resize_redraw_job"):
                job = getattr(self, job_name, None)
                if job:
                    try:
                        self.after_cancel(job)
                    except tk.TclError:
                        pass
                setattr(self, job_name, None)
            self._persist_window_position()
            self._persist_window_size()
            detail = self._detail_window
            if detail is not None:
                try:
                    detail.close()
                except tk.TclError:
                    self._detail_window = None
            settings = self._settings_window
            if settings is not None:
                try:
                    if settings.winfo_exists():
                        settings.withdraw()
                except tk.TclError:
                    self._settings_window = None
            self.withdraw()
            self._hidden_in_tray = True
            self._clear_notifications()
        except tk.TclError:
            pass

    def show_from_tray(self) -> None:
        if self._exiting:
            return
        try:
            self._hidden_in_tray = False
            self._clear_notifications()
            self.deiconify()
            self.update_idletasks()
            if self.expanded:
                shown_height = self._expanded_height or self._user_height or self.root_frame.winfo_reqheight()
            else:
                shown_height = px(82)
            self.position_window(self._main_width, shown_height)
            self.set_topmost(self.always_on_top, save=False)
            self.lift()
            try:
                self.focus_force()
            except tk.TclError:
                pass
            settings = self._settings_window
            if settings is not None:
                try:
                    if settings.winfo_exists() and settings.state() == "withdrawn":
                        settings.deiconify()
                        settings.lift()
                        settings.focus_force()
                        settings.grab_set()
                except tk.TclError:
                    self._settings_window = None
        except tk.TclError:
            pass

    def quit_app(self) -> None:
        if self._exiting:
            return
        self._clear_notifications()
        try:
            for job_name in ("_position_job", "_size_job", "_resize_redraw_job"):
                job = getattr(self, job_name, None)
                if job:
                    try:
                        self.after_cancel(job)
                    except tk.TclError:
                        pass
                setattr(self, job_name, None)
            self._persist_window_position()
            self._persist_window_size()
        except tk.TclError:
            pass
        self._exiting = True
        detail = self._detail_window
        if detail is not None:
            try:
                detail.close()
            except tk.TclError:
                pass
        for job in (getattr(self, "_queue_job", None), getattr(self, "_start_job", None), getattr(self, "_toast_job", None), getattr(self, "_initial_reveal_job", None), getattr(self, "_notification_next_job", None)):
            if job:
                try:
                    self.after_cancel(job)
                except tk.TclError:
                    pass
        if self.fetcher:
            self.fetcher.stop()
        tray = self._tray
        self._tray = None
        if tray is not None:
            tray.destroy()
        self.destroy()


def main() -> None:
    app = MailIsland()
    app.mainloop()


if __name__ == "__main__":
    main()
