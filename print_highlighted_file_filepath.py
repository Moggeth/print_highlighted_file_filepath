#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
F8 → Print selected file path from the active Windows Explorer window.

Behavior
--------
- On F8: print the first selected item's absolute path from the active
  Explorer window.
- If nothing is selected: print nothing.
- On error: print the error message to stderr.

Dependencies
------------
Install at least ONE of the following:
    pip install pywin32
or  pip install comtypes

Notes
-----
- No output is printed at startup; only on F8 or on errors.
- Works with File Explorer windows (not third-party file managers).
"""

import sys
import ctypes
from ctypes import wintypes

# ---- Optional deps (we import lazily inside helper functions) ----
_HAVE_PYWIN32 = None
_HAVE_COMTYPES = None

def _try_import_pywin32():
    global _HAVE_PYWIN32
    if _HAVE_PYWIN32 is not None:
        return _HAVE_PYWIN32
    try:
        import win32gui  # noqa: F401
        import win32com.client  # noqa: F401
        _HAVE_PYWIN32 = True
    except Exception:
        _HAVE_PYWIN32 = False
    return _HAVE_PYWIN32

def _try_import_comtypes():
    global _HAVE_COMTYPES
    if _HAVE_COMTYPES is not None:
        return _HAVE_COMTYPES
    try:
        import comtypes.client  # noqa: F401
        _HAVE_COMTYPES = True
    except Exception:
        _HAVE_COMTYPES = False
    return _HAVE_COMTYPES

# ---- Foreground window (usable in both paths) ----
_user32 = ctypes.WinDLL("user32", use_last_error=True)
_GetForegroundWindow = _user32.GetForegroundWindow
_GetForegroundWindow.restype = wintypes.HWND

# ---- Hotkey setup via Win32 (no extra packages needed) ----
WM_HOTKEY = 0x0312
MOD_NOREPEAT = 0x4000
VK_F8 = 0x77

class MSG(ctypes.Structure):
    _fields_ = [
        ("hwnd",     wintypes.HWND),
        ("message",  wintypes.UINT),
        ("wParam",   wintypes.WPARAM),
        ("lParam",   wintypes.LPARAM),
        ("time",     wintypes.DWORD),
        ("pt",       wintypes.POINT),
        ("lPrivate", wintypes.DWORD),
    ]

def register_hotkey():
    if not _user32.RegisterHotKey(None, 1, MOD_NOREPEAT, VK_F8):
        raise OSError("Failed to register F8 hotkey")

def message_loop(on_hotkey):
    msg = MSG()
    while True:
        ret = _user32.GetMessageW(ctypes.byref(msg), None, 0, 0)
        if ret == 0:   # WM_QUIT
            break
        if ret == -1:
            # Real error: propagate
            raise OSError("GetMessageW failed")
        if msg.message == WM_HOTKEY:
            try:
                on_hotkey()
            except KeyboardInterrupt:
                raise
            except Exception as e:
                # Print errors to stderr per the requirement
                print(f"{e}", file=sys.stderr, flush=True)
        _user32.TranslateMessage(ctypes.byref(msg))
        _user32.DispatchMessageW(ctypes.byref(msg))

# ---- Retrieval via pywin32 ---------------------------------------------------
def get_selected_path_pywin32():
    import win32gui
    import win32com.client

    fg = _GetForegroundWindow()
    if not fg:
        return None

    shell = win32com.client.Dispatch("Shell.Application")
    # Enumerate open shell windows; find the one matching the foreground hwnd
    for w in list(shell.Windows()):
        try:
            if int(w.HWND) == int(fg):
                doc = w.Document
                try:
                    sel = doc.SelectedItems()
                except Exception:
                    sel = None

                # If something is selected, return the first path
                if sel and sel.Count > 0:
                    return sel.Item(0).Path

                # Fallback: FocusedItem (sometimes "highlighted" but not selected)
                try:
                    fi = doc.FocusedItem
                    if fi is not None:
                        return fi.Path
                except Exception:
                    pass

                return None
        except Exception:
            # Ignore windows we can't query; continue
            continue
    return None

# ---- Retrieval via comtypes --------------------------------------------------
def get_selected_path_comtypes():
    import comtypes.client

    fg = _GetForegroundWindow()
    if not fg:
        return None

    shell = comtypes.client.CreateObject("Shell.Application")
    windows = shell.Windows()

    # comtypes collections sometimes need explicit indexing
    count = int(windows.Count)
    for i in range(count):
        try:
            w = windows.Item(i)
            if int(w.HWND) == int(fg):
                doc = w.Document
                # SelectedItems may be None depending on view state
                try:
                    sel = doc.SelectedItems()
                except Exception:
                    sel = None

                if sel is not None:
                    scount = int(sel.Count)
                    if scount > 0:
                        return sel.Item(0).Path

                # Fallback: FocusedItem
                try:
                    fi = doc.FocusedItem
                    if fi is not None:
                        return fi.Path
                except Exception:
                    pass

                return None
        except Exception:
            continue
    return None

def get_selected_path():
    """
    Return the path of the first selected (or focused) item in the active
    Explorer window, or None if nothing is selected. Raises on fatal errors.
    """
    if _try_import_pywin32():
        return get_selected_path_pywin32()
    if _try_import_comtypes():
        return get_selected_path_comtypes()
    raise RuntimeError(
        "Neither 'pywin32' nor 'comtypes' is installed. "
        "Install one of them: pip install pywin32  (or)  pip install comtypes"
    )

# ---- Main hotkey handler -----------------------------------------------------
def on_f8():
    try:
        path = get_selected_path()
        if path:
            # Only print the path when we have one
            print(path, flush=True)
        # If no selection: print nothing
    except Exception as e:
        # Print only the error string
        print(f"{e}", file=sys.stderr, flush=True)

def main():
    try:
        register_hotkey()
        message_loop(on_f8)
    except KeyboardInterrupt:
        # Silent exit on Ctrl+C
        pass
    except Exception as e:
        # Any setup/runtime errors
        print(f"{e}", file=sys.stderr)

if __name__ == "__main__":
    main()
