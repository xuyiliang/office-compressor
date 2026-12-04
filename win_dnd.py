"""Native Windows WM_DROPFILES drag-and-drop hook for Tkinter top-level windows."""

from __future__ import annotations

import ctypes
import queue
import tkinter as tk
from ctypes import wintypes
from typing import Callable

GWLP_WNDPROC = -4
WM_DROPFILES = 0x0233
WM_NCDESTROY = 0x0082
WM_COPYDATA = 0x004A
WM_COPYGLOBALDATA = 0x0049
MSGFLT_ALLOW = 1

_WNDPROC = ctypes.WINFUNCTYPE(
    ctypes.c_ssize_t,
    wintypes.HWND,
    wintypes.UINT,
    wintypes.WPARAM,
    wintypes.LPARAM,
)


def _setup_win32_apis():
    user32 = ctypes.windll.user32
    shell32 = ctypes.windll.shell32

    get_wnd_proc = getattr(user32, "GetWindowLongPtrW", None) or user32.GetWindowLongW
    get_wnd_proc.argtypes = [wintypes.HWND, ctypes.c_int]
    get_wnd_proc.restype = ctypes.c_void_p

    set_wnd_proc = getattr(user32, "SetWindowLongPtrW", None) or user32.SetWindowLongW
    set_wnd_proc.argtypes = [wintypes.HWND, ctypes.c_int, ctypes.c_void_p]
    set_wnd_proc.restype = ctypes.c_void_p

    user32.CallWindowProcW.argtypes = [
        ctypes.c_void_p,
        wintypes.HWND,
        wintypes.UINT,
        wintypes.WPARAM,
        wintypes.LPARAM,
    ]
    user32.CallWindowProcW.restype = ctypes.c_ssize_t

    user32.GetParent.argtypes = [wintypes.HWND]
    user32.GetParent.restype = wintypes.HWND

    if hasattr(user32, "ChangeWindowMessageFilterEx"):
        user32.ChangeWindowMessageFilterEx.argtypes = [
            wintypes.HWND,
            wintypes.UINT,
            wintypes.DWORD,
            ctypes.c_void_p,
        ]
        user32.ChangeWindowMessageFilterEx.restype = wintypes.BOOL

    shell32.DragAcceptFiles.argtypes = [wintypes.HWND, wintypes.BOOL]
    shell32.DragQueryFileW.argtypes = [
        ctypes.c_void_p,
        wintypes.UINT,
        wintypes.LPWSTR,
        wintypes.UINT,
    ]
    shell32.DragQueryFileW.restype = wintypes.UINT
    shell32.DragFinish.argtypes = [ctypes.c_void_p]

    return user32, shell32, get_wnd_proc, set_wnd_proc


def attach_win32_drop(
    root: tk.Tk,
    on_files: Callable[[list[str]], None],
) -> Callable[[], None]:
    """Enable native Windows file/folder drag-and-drop across the entire `root` window.

    Uses a thread-safe queue drained by Tk's regular `after()` loop so `_wndproc`
    never re-enters `_tkinter` during `DispatchMessageW`.
    Returns an idempotent `detach()` function to restore the original WndProc cleanly.
    """
    root.update_idletasks()
    user32, shell32, get_wnd_proc, set_wnd_proc = _setup_win32_apis()
    top_hwnd = user32.GetParent(root.winfo_id()) or root.winfo_id()

    drop_queue: queue.Queue[list[str]] = queue.Queue()
    state: dict[str, object] = {
        "old_proc": get_wnd_proc(top_hwnd, GWLP_WNDPROC),
        "detached": False,
        "after_id": None,
    }

    def _restore_proc() -> None:
        if state["detached"]:
            return
        state["detached"] = True
        after_id = state["after_id"]
        if after_id is not None:
            try:
                root.after_cancel(after_id)
            except Exception:
                pass
            state["after_id"] = None
        try:
            shell32.DragAcceptFiles(top_hwnd, False)
        except Exception:
            pass
        old = state["old_proc"]
        if old:
            try:
                set_wnd_proc(top_hwnd, GWLP_WNDPROC, old)
            except Exception:
                pass
            state["old_proc"] = None
        if hasattr(root, "_win32_dnd_ref"):
            try:
                delattr(root, "_win32_dnd_ref")
            except Exception:
                pass

    def _wndproc(hwnd: int, msg: int, wparam: int, lparam: int) -> int:
        old_proc = state["old_proc"]
        if msg == WM_DROPFILES:
            hdrop = ctypes.c_void_p(wparam)
            paths: list[str] = []
            try:
                count = shell32.DragQueryFileW(hdrop, 0xFFFFFFFF, None, 0)
                for i in range(count):
                    length = shell32.DragQueryFileW(hdrop, i, None, 0)
                    buf = ctypes.create_unicode_buffer(length + 1)
                    shell32.DragQueryFileW(hdrop, i, buf, length + 1)
                    if buf.value:
                        paths.append(buf.value)
            finally:
                shell32.DragFinish(hdrop)
            if paths:
                drop_queue.put(paths)
            return 0

        if msg == WM_NCDESTROY:
            if old_proc:
                try:
                    set_wnd_proc(hwnd, GWLP_WNDPROC, old_proc)
                except Exception:
                    pass
                state["old_proc"] = None
            state["detached"] = True
            return user32.CallWindowProcW(old_proc, hwnd, msg, wparam, lparam)

        return user32.CallWindowProcW(old_proc, hwnd, msg, wparam, lparam)

    def _drain() -> None:
        if state["detached"]:
            return
        try:
            while True:
                paths = drop_queue.get_nowait()
                on_files(paths)
        except queue.Empty:
            pass
        if not state["detached"]:
            try:
                state["after_id"] = root.after(50, _drain)
            except Exception:
                state["after_id"] = None

    cb = _WNDPROC(_wndproc)
    cb_ptr = ctypes.cast(cb, ctypes.c_void_p).value
    old_proc = set_wnd_proc(top_hwnd, GWLP_WNDPROC, cb_ptr)
    if old_proc:
        state["old_proc"] = old_proc

    # Keep ctypes callback alive on root until detached
    setattr(root, "_win32_dnd_ref", cb)

    shell32.DragAcceptFiles(top_hwnd, True)
    if hasattr(user32, "ChangeWindowMessageFilterEx"):
        for allowed_msg in (WM_DROPFILES, WM_COPYDATA, WM_COPYGLOBALDATA):
            try:
                user32.ChangeWindowMessageFilterEx(top_hwnd, allowed_msg, MSGFLT_ALLOW, None)
            except Exception:
                pass

    state["after_id"] = root.after(50, _drain)
    return _restore_proc
