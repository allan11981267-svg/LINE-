"""Win32 helper functions using pure Python ctypes (no third-party packages required)."""

from __future__ import annotations

import ctypes
from ctypes import wintypes
import os
import subprocess
import time
from dataclasses import dataclass
from typing import List, Optional, Tuple

user32 = ctypes.WinDLL("user32", use_last_error=True)
kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)

# DPI awareness constants
PROCESS_PER_MONITOR_DPI_AWARE = 2

# ShowWindow constants
SW_RESTORE = 9
SW_SHOW = 5

# Process access
PROCESS_QUERY_LIMITED_INFORMATION = 0x1000

# Clipboard constants
CF_UNICODETEXT = 13
GMEM_MOVEABLE = 0x0002

# SendInput constants
INPUT_MOUSE = 0
INPUT_KEYBOARD = 1

MOUSEEVENTF_LEFTDOWN = 0x0002
MOUSEEVENTF_LEFTUP = 0x0004
MOUSEEVENTF_MOVE = 0x0001
MOUSEEVENTF_ABSOLUTE = 0x8000

KEYEVENTF_KEYUP = 0x0002

# Window messages
WM_CLOSE = 0x0010

# Virtual key codes
VK_BACK = 0x08
VK_RETURN = 0x0D
VK_CONTROL = 0x11
VK_MENU = 0x12  # Alt
VK_ESCAPE = 0x1B
VK_F8 = 0x77
VK_A = 0x41
VK_V = 0x56

ULONG_PTR = ctypes.c_uint64 if ctypes.sizeof(ctypes.c_void_p) == 8 else ctypes.c_uint32


class RECT(ctypes.Structure):
    _fields_ = [
        ("left", wintypes.LONG),
        ("top", wintypes.LONG),
        ("right", wintypes.LONG),
        ("bottom", wintypes.LONG),
    ]


class POINT(ctypes.Structure):
    _fields_ = [
        ("x", wintypes.LONG),
        ("y", wintypes.LONG),
    ]


class MOUSEINPUT(ctypes.Structure):
    _fields_ = [
        ("dx", wintypes.LONG),
        ("dy", wintypes.LONG),
        ("mouseData", wintypes.DWORD),
        ("dwFlags", wintypes.DWORD),
        ("time", wintypes.DWORD),
        ("dwExtraInfo", ULONG_PTR),
    ]


class KEYBDINPUT(ctypes.Structure):
    _fields_ = [
        ("wVk", wintypes.WORD),
        ("wScan", wintypes.WORD),
        ("dwFlags", wintypes.DWORD),
        ("time", wintypes.DWORD),
        ("dwExtraInfo", ULONG_PTR),
    ]


class HARDWAREINPUT(ctypes.Structure):
    _fields_ = [
        ("uMsg", wintypes.DWORD),
        ("wParamL", wintypes.WORD),
        ("wParamH", wintypes.WORD),
    ]


class _INPUT_UNION(ctypes.Union):
    _fields_ = [
        ("mi", MOUSEINPUT),
        ("ki", KEYBDINPUT),
        ("hi", HARDWAREINPUT),
    ]


class INPUT(ctypes.Structure):
    _anonymous_ = ("u",)
    _fields_ = [
        ("type", wintypes.DWORD),
        ("u", _INPUT_UNION),
    ]


# Configure Win32 function prototypes for 64-bit safety
kernel32.GlobalAlloc.argtypes = [wintypes.UINT, ctypes.c_size_t]
kernel32.GlobalAlloc.restype = wintypes.HGLOBAL
kernel32.GlobalLock.argtypes = [wintypes.HGLOBAL]
kernel32.GlobalLock.restype = ctypes.c_void_p
kernel32.GlobalUnlock.argtypes = [wintypes.HGLOBAL]
kernel32.GlobalUnlock.restype = wintypes.BOOL
kernel32.GlobalFree.argtypes = [wintypes.HGLOBAL]
kernel32.GlobalFree.restype = wintypes.HGLOBAL

kernel32.OpenProcess.argtypes = [wintypes.DWORD, wintypes.BOOL, wintypes.DWORD]
kernel32.OpenProcess.restype = wintypes.HANDLE
kernel32.CloseHandle.argtypes = [wintypes.HANDLE]
kernel32.CloseHandle.restype = wintypes.BOOL
kernel32.QueryFullProcessImageNameW.argtypes = [
    wintypes.HANDLE,
    wintypes.DWORD,
    wintypes.LPWSTR,
    ctypes.POINTER(wintypes.DWORD),
]
kernel32.QueryFullProcessImageNameW.restype = wintypes.BOOL

user32.OpenClipboard.argtypes = [wintypes.HWND]
user32.OpenClipboard.restype = wintypes.BOOL
user32.CloseClipboard.argtypes = []
user32.CloseClipboard.restype = wintypes.BOOL
user32.EmptyClipboard.argtypes = []
user32.EmptyClipboard.restype = wintypes.BOOL
user32.GetClipboardData.argtypes = [wintypes.UINT]
user32.GetClipboardData.restype = wintypes.HANDLE
user32.SetClipboardData.argtypes = [wintypes.UINT, wintypes.HANDLE]
user32.SetClipboardData.restype = wintypes.HANDLE

user32.SendInput.argtypes = [wintypes.UINT, ctypes.POINTER(INPUT), ctypes.c_int]
user32.SendInput.restype = wintypes.UINT

user32.GetWindowRect.argtypes = [wintypes.HWND, ctypes.POINTER(RECT)]
user32.GetWindowRect.restype = wintypes.BOOL
user32.GetWindowTextLengthW.argtypes = [wintypes.HWND]
user32.GetWindowTextLengthW.restype = ctypes.c_int
user32.GetWindowTextW.argtypes = [wintypes.HWND, wintypes.LPWSTR, ctypes.c_int]
user32.GetWindowTextW.restype = ctypes.c_int
user32.GetClassNameW.argtypes = [wintypes.HWND, wintypes.LPWSTR, ctypes.c_int]
user32.GetClassNameW.restype = ctypes.c_int
user32.IsWindowVisible.argtypes = [wintypes.HWND]
user32.IsWindowVisible.restype = wintypes.BOOL
user32.IsWindow.argtypes = [wintypes.HWND]
user32.IsWindow.restype = wintypes.BOOL
user32.IsIconic.argtypes = [wintypes.HWND]
user32.IsIconic.restype = wintypes.BOOL
user32.ShowWindow.argtypes = [wintypes.HWND, ctypes.c_int]
user32.ShowWindow.restype = wintypes.BOOL
user32.GetForegroundWindow.argtypes = []
user32.GetForegroundWindow.restype = wintypes.HWND
user32.SetForegroundWindow.argtypes = [wintypes.HWND]
user32.SetForegroundWindow.restype = wintypes.BOOL
user32.BringWindowToTop.argtypes = [wintypes.HWND]
user32.BringWindowToTop.restype = wintypes.BOOL
user32.SetFocus.argtypes = [wintypes.HWND]
user32.SetFocus.restype = wintypes.HWND
user32.GetWindowThreadProcessId.argtypes = [wintypes.HWND, ctypes.POINTER(wintypes.DWORD)]
user32.GetWindowThreadProcessId.restype = wintypes.DWORD
user32.AttachThreadInput.argtypes = [wintypes.DWORD, wintypes.DWORD, wintypes.BOOL]
user32.AttachThreadInput.restype = wintypes.BOOL
user32.GetCursorPos.argtypes = [ctypes.POINTER(POINT)]
user32.GetCursorPos.restype = wintypes.BOOL
user32.SetCursorPos.argtypes = [ctypes.c_int, ctypes.c_int]
user32.SetCursorPos.restype = wintypes.BOOL
user32.GetAsyncKeyState.argtypes = [ctypes.c_int]
user32.GetAsyncKeyState.restype = wintypes.SHORT
user32.PostMessageW.argtypes = [wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM]
user32.PostMessageW.restype = wintypes.BOOL
kernel32.GetCurrentThreadId.argtypes = []
kernel32.GetCurrentThreadId.restype = wintypes.DWORD


@dataclass
class WindowInfo:
    hwnd: int
    title: str
    class_name: str
    pid: int
    exe_name: str
    rect: Tuple[int, int, int, int]  # left, top, right, bottom

    @property
    def width(self) -> int:
        return self.rect[2] - self.rect[0]

    @property
    def height(self) -> int:
        return self.rect[3] - self.rect[1]


def enable_dpi_awareness() -> None:
    """Enable per-monitor DPI awareness so pixel coordinates match physical pixels."""
    try:
        shcore = ctypes.WinDLL("shcore", use_last_error=True)
        shcore.SetProcessDpiAwareness(PROCESS_PER_MONITOR_DPI_AWARE)
    except Exception:
        try:
            user32.SetProcessDPIAware()
        except Exception:
            pass


def _get_exe_name(pid: int) -> str:
    handle = kernel32.OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION, False, pid)
    if not handle:
        return ""
    try:
        buf_len = wintypes.DWORD(1024)
        buf = ctypes.create_unicode_buffer(buf_len.value)
        if kernel32.QueryFullProcessImageNameW(handle, 0, buf, ctypes.byref(buf_len)):
            return os.path.basename(buf.value)
        return ""
    finally:
        kernel32.CloseHandle(handle)


def get_window_rect(hwnd: int) -> Optional[Tuple[int, int, int, int]]:
    rect = RECT()
    if user32.GetWindowRect(hwnd, ctypes.byref(rect)):
        return (rect.left, rect.top, rect.right, rect.bottom)
    return None


def get_window_title(hwnd: int) -> str:
    length = user32.GetWindowTextLengthW(hwnd)
    if length <= 0:
        return ""
    buf = ctypes.create_unicode_buffer(length + 1)
    user32.GetWindowTextW(hwnd, buf, length + 1)
    return buf.value


def get_window_class(hwnd: int) -> str:
    buf = ctypes.create_unicode_buffer(256)
    user32.GetClassNameW(hwnd, buf, 256)
    return buf.value


_IGNORED_CLASS_PREFIXES = (
    "shadow_",
    "MSCTFIME",
    "IME",
    "Static",
)
_IGNORED_CLASS_SUBSTRINGS = (
    "ToolTip",
    "TrayIcon",
    "ScreenChange",
    "Popup",
)


def _is_helper_window(class_name: str, title: str) -> bool:
    for prefix in _IGNORED_CLASS_PREFIXES:
        if class_name.startswith(prefix):
            return True
    for sub in _IGNORED_CLASS_SUBSTRINGS:
        if sub in class_name:
            return True
    if title in ("QTrayIconMessageWindow", "LineWebViewPool", "MSCTFIME UI", "Default IME"):
        return True
    return False


def enum_line_windows(include_invisible: bool = False) -> List[WindowInfo]:
    """Return real top-level LINE main/chat windows (including minimized ones)."""
    results: List[WindowInfo] = []

    @ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)
    def callback(hwnd: int, _lparam: int) -> bool:
        if not include_invisible and not user32.IsWindowVisible(hwnd):
            return True

        pid = wintypes.DWORD(0)
        user32.GetWindowThreadProcessId(hwnd, ctypes.byref(pid))
        if pid.value == 0:
            return True

        exe = _get_exe_name(pid.value)
        if exe.lower() != "line.exe":
            return True

        title = get_window_title(hwnd)
        cls = get_window_class(hwnd)
        if _is_helper_window(cls, title):
            return True

        rect = get_window_rect(hwnd)
        if not rect:
            return True

        iconic = bool(user32.IsIconic(hwnd))
        width = rect[2] - rect[0]
        height = rect[3] - rect[1]
        # Keep minimized (iconic) LINE windows even though their rect is (-32000, -32000)
        if not iconic and (width < 180 or height < 120):
            return True

        results.append(
            WindowInfo(
                hwnd=hwnd,
                title=title,
                class_name=cls,
                pid=pid.value,
                exe_name=exe,
                rect=rect,
            )
        )
        return True

    user32.EnumWindows(callback, 0)
    return results


def find_line_main_window() -> Optional[WindowInfo]:
    """Find the primary LINE window."""
    windows = enum_line_windows(include_invisible=False)
    if not windows:
        return None
    # Prefer exact "LINE" title
    for w in windows:
        if w.title.strip().upper() == "LINE":
            return w
    # Otherwise pick the largest LINE window
    windows.sort(key=lambda w: w.width * w.height, reverse=True)
    return windows[0]


def find_line_chat_window(contact_name: str) -> Optional[WindowInfo]:
    """Find a popped-out LINE chat window whose title matches the contact name."""
    target = contact_name.strip().lower()
    if not target:
        return None
    windows = enum_line_windows(include_invisible=False)
    # Exact match first
    for w in windows:
        if w.title.strip().lower() == target:
            return w
    # Partial match excluding main "LINE" window
    for w in windows:
        title = w.title.strip().lower()
        if title and title != "line" and target in title:
            return w
    return None


def get_line_launcher_path() -> Optional[str]:
    local_app_data = os.environ.get("LOCALAPPDATA", "")
    candidates = [
        os.path.join(local_app_data, "LINE", "bin", "LineLauncher.exe"),
        os.path.join(local_app_data, "LINE", "bin", "current", "LINE.exe"),
    ]
    for path in candidates:
        if path and os.path.isfile(path):
            return path
    return None


def launch_or_show_line(timeout_sec: float = 8.0) -> Optional[WindowInfo]:
    """Ensure LINE main window is visible; triggers LineLauncher if minimized to tray."""
    win = find_line_main_window()
    if win:
        return win

    launcher = get_line_launcher_path()
    if not launcher:
        return None

    try:
        subprocess.Popen([launcher], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    except Exception:
        return None

    deadline = time.time() + timeout_sec
    while time.time() < deadline:
        win = find_line_main_window()
        if win:
            return win
        time.sleep(0.25)
    return None


def focus_window(hwnd: int) -> bool:
    """Reliably restore and focus a Windows window."""
    if not user32.IsWindow(hwnd):
        return False

    was_iconic = bool(user32.IsIconic(hwnd))
    if was_iconic:
        user32.ShowWindow(hwnd, SW_RESTORE)
    else:
        user32.ShowWindow(hwnd, SW_SHOW)

    # Tap Alt key briefly to allow SetForegroundWindow from background thread
    send_key_tap(VK_MENU)
    time.sleep(0.05)

    fg_hwnd = user32.GetForegroundWindow()
    fg_tid = user32.GetWindowThreadProcessId(fg_hwnd, None) if fg_hwnd else 0
    cur_tid = kernel32.GetCurrentThreadId()
    target_tid = user32.GetWindowThreadProcessId(hwnd, None)

    attached_fg = False
    attached_target = False
    try:
        if fg_tid and fg_tid != cur_tid:
            attached_fg = bool(user32.AttachThreadInput(cur_tid, fg_tid, True))
        if target_tid and target_tid != cur_tid:
            attached_target = bool(user32.AttachThreadInput(cur_tid, target_tid, True))

        user32.BringWindowToTop(hwnd)
        ok = bool(user32.SetForegroundWindow(hwnd))
        user32.SetFocus(hwnd)
    finally:
        if attached_target:
            user32.AttachThreadInput(cur_tid, target_tid, False)
        if attached_fg:
            user32.AttachThreadInput(cur_tid, fg_tid, False)

    # Wait until minimized window finishes animating back onto screen
    if was_iconic:
        deadline = time.time() + 1.2
        while time.time() < deadline:
            rect = get_window_rect(hwnd)
            if rect and rect[0] > -10000 and (rect[2] - rect[0]) >= 220:
                break
            time.sleep(0.05)
    return ok


def get_cursor_pos() -> Tuple[int, int]:
    pt = POINT()
    user32.GetCursorPos(ctypes.byref(pt))
    return (pt.x, pt.y)


def is_key_pressed(vk_code: int) -> bool:
    return bool(user32.GetAsyncKeyState(vk_code) & 0x8000)


def move_cursor(x: int, y: int) -> None:
    user32.SetCursorPos(int(x), int(y))


def smooth_move_cursor(x: int, y: int, duration: float = 0.2, steps: int = 12) -> None:
    """Move cursor smoothly so the user can visually track what is happening."""
    sx, sy = get_cursor_pos()
    if duration <= 0 or steps <= 1:
        move_cursor(x, y)
        return
    step_delay = duration / steps
    for i in range(1, steps + 1):
        nx = int(round(sx + (x - sx) * (i / steps)))
        ny = int(round(sy + (y - sy) * (i / steps)))
        move_cursor(nx, ny)
        time.sleep(step_delay)


def click_at(x: int, y: int, smooth: bool = True) -> None:
    if smooth:
        smooth_move_cursor(x, y, duration=0.18, steps=10)
    else:
        move_cursor(x, y)
    time.sleep(0.05)

    down = INPUT(type=INPUT_MOUSE, mi=MOUSEINPUT(dwFlags=MOUSEEVENTF_LEFTDOWN))
    up = INPUT(type=INPUT_MOUSE, mi=MOUSEINPUT(dwFlags=MOUSEEVENTF_LEFTUP))
    arr = (INPUT * 2)(down, up)
    user32.SendInput(2, arr, ctypes.sizeof(INPUT))


def send_key_tap(vk_code: int) -> None:
    down = INPUT(type=INPUT_KEYBOARD, ki=KEYBDINPUT(wVk=vk_code, dwFlags=0))
    up = INPUT(type=INPUT_KEYBOARD, ki=KEYBDINPUT(wVk=vk_code, dwFlags=KEYEVENTF_KEYUP))
    arr = (INPUT * 2)(down, up)
    user32.SendInput(2, arr, ctypes.sizeof(INPUT))


def send_hotkey(modifier_vk: int, key_vk: int) -> None:
    inputs = (INPUT * 4)(
        INPUT(type=INPUT_KEYBOARD, ki=KEYBDINPUT(wVk=modifier_vk, dwFlags=0)),
        INPUT(type=INPUT_KEYBOARD, ki=KEYBDINPUT(wVk=key_vk, dwFlags=0)),
        INPUT(type=INPUT_KEYBOARD, ki=KEYBDINPUT(wVk=key_vk, dwFlags=KEYEVENTF_KEYUP)),
        INPUT(type=INPUT_KEYBOARD, ki=KEYBDINPUT(wVk=modifier_vk, dwFlags=KEYEVENTF_KEYUP)),
    )
    user32.SendInput(4, inputs, ctypes.sizeof(INPUT))


def get_clipboard_text() -> Optional[str]:
    if not user32.OpenClipboard(None):
        return None
    try:
        handle = user32.GetClipboardData(CF_UNICODETEXT)
        if not handle:
            return None
        ptr = kernel32.GlobalLock(handle)
        if not ptr:
            return None
        try:
            return ctypes.wstring_at(ptr)
        finally:
            kernel32.GlobalUnlock(handle)
    finally:
        user32.CloseClipboard()


def set_clipboard_text(text: str) -> bool:
    for _ in range(5):
        if user32.OpenClipboard(None):
            break
        time.sleep(0.05)
    else:
        return False

    try:
        user32.EmptyClipboard()
        data = text.encode("utf-16-le") + b"\x00\x00"
        h_global = kernel32.GlobalAlloc(GMEM_MOVEABLE, len(data))
        if not h_global:
            return False
        ptr = kernel32.GlobalLock(h_global)
        if not ptr:
            kernel32.GlobalFree(h_global)
            return False
        try:
            ctypes.memmove(ptr, data, len(data))
        finally:
            kernel32.GlobalUnlock(h_global)

        if not user32.SetClipboardData(CF_UNICODETEXT, h_global):
            kernel32.GlobalFree(h_global)
            return False
        return True
    finally:
        user32.CloseClipboard()


def paste_text(text: str) -> bool:
    """Paste Unicode text reliably via clipboard Ctrl+V, preserving previous clipboard."""
    prev = get_clipboard_text()
    if not set_clipboard_text(text):
        return False
    time.sleep(0.06)
    send_hotkey(VK_CONTROL, VK_A)
    time.sleep(0.05)
    send_key_tap(VK_BACK)
    time.sleep(0.05)
    send_hotkey(VK_CONTROL, VK_V)
    time.sleep(0.12)
    if prev is not None:
        set_clipboard_text(prev)
    return True


def beep_alert() -> None:
    try:
        import winsound

        winsound.MessageBeep(winsound.MB_ICONEXCLAMATION)
    except Exception:
        pass


def get_line_window_hwnds() -> set[int]:
    """Return a set of currently visible LINE window handles."""
    return {w.hwnd for w in enum_line_windows(include_invisible=False)}


def is_window_open(hwnd: int) -> bool:
    """Return True if the given window handle still exists and is visible."""
    return bool(user32.IsWindow(hwnd) and user32.IsWindowVisible(hwnd))


def close_window(hwnd: int) -> bool:
    """Request a window to close politely via WM_CLOSE."""
    if not user32.IsWindow(hwnd):
        return False
    return bool(user32.PostMessageW(hwnd, WM_CLOSE, 0, 0))

