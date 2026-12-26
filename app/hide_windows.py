"""Keep the app's off-screen browser windows out of the Windows taskbar and Alt+Tab.

Only windows that are (a) Chrome windows, (b) placed off-screen by this app and (c) owned by
Playwright's own Chromium (path contains "ms-playwright") are touched, so the user's regular
Chrome is never affected. Each match gets WS_EX_TOOLWINDOW, which Windows leaves out of the taskbar.
"""
from __future__ import annotations

import os
import threading

if os.name == "nt":
    import ctypes
    import ctypes.wintypes as wt

    user32 = ctypes.WinDLL("user32", use_last_error=True)
    kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)

    GWL_EXSTYLE = -20
    WS_EX_TOOLWINDOW = 0x00000080
    WS_EX_APPWINDOW = 0x00040000
    SW_HIDE, SW_SHOWNOACTIVATE = 0, 4
    PROCESS_QUERY_LIMITED_INFORMATION = 0x1000
    OFFSCREEN_X = -20000  # app windows sit at -32000; anything left of this is ours

    EnumWindowsProc = ctypes.WINFUNCTYPE(wt.BOOL, wt.HWND, wt.LPARAM)
    user32.EnumWindows.argtypes = [EnumWindowsProc, wt.LPARAM]
    user32.IsWindowVisible.argtypes = [wt.HWND]
    user32.GetClassNameW.argtypes = [wt.HWND, wt.LPWSTR, ctypes.c_int]
    user32.GetWindowRect.argtypes = [wt.HWND, ctypes.POINTER(wt.RECT)]
    user32.GetWindowThreadProcessId.argtypes = [wt.HWND, ctypes.POINTER(wt.DWORD)]
    user32.GetWindowLongW.argtypes = [wt.HWND, ctypes.c_int]
    user32.GetWindowLongW.restype = ctypes.c_long
    user32.SetWindowLongW.argtypes = [wt.HWND, ctypes.c_int, ctypes.c_long]
    user32.SetWindowLongW.restype = ctypes.c_long
    user32.ShowWindow.argtypes = [wt.HWND, ctypes.c_int]
    kernel32.OpenProcess.restype = wt.HANDLE
    kernel32.OpenProcess.argtypes = [wt.DWORD, wt.BOOL, wt.DWORD]
    kernel32.QueryFullProcessImageNameW.argtypes = [wt.HANDLE, wt.DWORD, wt.LPWSTR, ctypes.POINTER(wt.DWORD)]
    kernel32.CloseHandle.argtypes = [wt.HANDLE]


def _process_path(pid: int) -> str:
    h = kernel32.OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION, False, pid)
    if not h:
        return ""
    try:
        buf = ctypes.create_unicode_buffer(1024)
        n = wt.DWORD(1024)
        return buf.value if kernel32.QueryFullProcessImageNameW(h, 0, buf, ctypes.byref(n)) else ""
    finally:
        kernel32.CloseHandle(h)


def hide_app_windows(_cache: dict[int, bool] = {}) -> int:
    """One pass: move matching windows out of the taskbar. Returns how many were changed."""
    if os.name != "nt":
        return 0
    changed = 0

    def visit(hwnd, _lparam):
        nonlocal changed
        try:
            if not user32.IsWindowVisible(hwnd):
                return True
            cls = ctypes.create_unicode_buffer(64)
            user32.GetClassNameW(hwnd, cls, 64)
            if not cls.value.startswith("Chrome_WidgetWin"):
                return True
            r = wt.RECT()
            user32.GetWindowRect(hwnd, ctypes.byref(r))
            if r.left > OFFSCREEN_X:
                return True
            ex = user32.GetWindowLongW(hwnd, GWL_EXSTYLE)
            if ex & WS_EX_TOOLWINDOW:
                return True
            pid = wt.DWORD()
            user32.GetWindowThreadProcessId(hwnd, ctypes.byref(pid))
            if pid.value not in _cache:
                _cache[pid.value] = "ms-playwright" in _process_path(pid.value).lower()
            if not _cache[pid.value]:
                return True
            # The taskbar only re-reads the style when the window is re-shown.
            user32.ShowWindow(hwnd, SW_HIDE)
            user32.SetWindowLongW(hwnd, GWL_EXSTYLE, (ex | WS_EX_TOOLWINDOW) & ~WS_EX_APPWINDOW)
            user32.ShowWindow(hwnd, SW_SHOWNOACTIVATE)
            changed += 1
        except Exception:
            pass
        return True

    user32.EnumWindows(EnumWindowsProc(visit), 0)
    return changed


class TaskbarHider:
    """Background watcher that hides new browser windows as they appear (every ~50 ms)."""

    def __init__(self, interval: float = 0.05):
        self.interval = interval
        self._stop = threading.Event()
        self._thread = threading.Thread(target=self._loop, daemon=True)

    def _loop(self):
        while not self._stop.is_set():
            hide_app_windows()
            self._stop.wait(self.interval)

    def __enter__(self):
        if os.name == "nt":
            self._thread.start()
        return self

    def __exit__(self, *exc):
        self._stop.set()
        if self._thread.is_alive():
            self._thread.join(timeout=2)
