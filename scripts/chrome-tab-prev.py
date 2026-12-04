"""
Chrome tab → previous (Ctrl+Shift+Tab), only when Chrome is the foreground window.

Invoked by Paul Hibbert's HTTP launcher when HA hits /launch-chrome-tab-prev.
If the foreground window is not chrome.exe, the script exits silently (0) so
the dial doesn't hijack tab-nav in VS Code, terminals, Slack, etc.
"""
import ctypes
from ctypes import wintypes
import os
import sys

user32 = ctypes.WinDLL("user32", use_last_error=True)
kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)

VK_CONTROL = 0x11
VK_SHIFT = 0x10
VK_TAB = 0x09
KEYEVENTF_KEYUP = 0x0002

PROCESS_QUERY_LIMITED_INFORMATION = 0x1000


def foreground_exe_path():
    hwnd = user32.GetForegroundWindow()
    if not hwnd:
        return None
    pid = wintypes.DWORD()
    user32.GetWindowThreadProcessId(hwnd, ctypes.byref(pid))
    if not pid.value:
        return None
    handle = kernel32.OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION, False, pid.value)
    if not handle:
        return None
    try:
        buf = ctypes.create_unicode_buffer(1024)
        size = wintypes.DWORD(len(buf))
        if not kernel32.QueryFullProcessImageNameW(handle, 0, buf, ctypes.byref(size)):
            return None
        return buf.value
    finally:
        kernel32.CloseHandle(handle)


def send_ctrl_shift_tab():
    user32.keybd_event(VK_CONTROL, 0, 0, 0)
    user32.keybd_event(VK_SHIFT, 0, 0, 0)
    user32.keybd_event(VK_TAB, 0, 0, 0)
    user32.keybd_event(VK_TAB, 0, KEYEVENTF_KEYUP, 0)
    user32.keybd_event(VK_SHIFT, 0, KEYEVENTF_KEYUP, 0)
    user32.keybd_event(VK_CONTROL, 0, KEYEVENTF_KEYUP, 0)


if __name__ == "__main__":
    exe = foreground_exe_path()
    exe_name = os.path.basename(exe).lower() if exe else None
    if exe_name != "chrome.exe":
        print(f"[chrome-tab-prev] foreground={exe_name!r} — not Chrome, skipping")
        sys.exit(0)
    send_ctrl_shift_tab()
    print("[chrome-tab-prev] sent Ctrl+Shift+Tab")
