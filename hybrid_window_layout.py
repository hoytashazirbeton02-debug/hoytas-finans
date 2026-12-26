"""Screen-work-area sizing and scrollable form layout (no accounting changes)."""
import os
import tkinter as tk
from tkinter import ttk


def windows_work_area(window):
    """Return physical work-area rectangle and outer HWND, excluding Windows taskbars."""
    import ctypes
    from ctypes import wintypes

    class MONITORINFO(ctypes.Structure):
        _fields_ = [("cbSize", wintypes.DWORD), ("rcMonitor", wintypes.RECT),
                    ("rcWork", wintypes.RECT), ("dwFlags", wintypes.DWORD)]
    user32 = ctypes.WinDLL("user32", use_last_error=True)
    user32.GetAncestor.argtypes = (wintypes.HWND, wintypes.UINT)
    user32.GetAncestor.restype = wintypes.HWND
    user32.MonitorFromWindow.argtypes = (wintypes.HWND, wintypes.DWORD)
    user32.MonitorFromWindow.restype = wintypes.HANDLE
    user32.GetMonitorInfoW.argtypes = (wintypes.HANDLE, ctypes.POINTER(MONITORINFO))
    user32.GetMonitorInfoW.restype = wintypes.BOOL
    hwnd = user32.GetAncestor(window.winfo_id(), 2) or window.winfo_id()
    monitor = user32.MonitorFromWindow(hwnd, 2)
    info = MONITORINFO()
    info.cbSize = ctypes.sizeof(info)
    if not monitor or not user32.GetMonitorInfoW(monitor, ctypes.byref(info)):
        raise OSError("Windows çalışma alanı okunamadı")
    r = info.rcWork
    return user32, hwnd, (r.left, r.top, r.right, r.bottom)


def safe_outer_rect(work, margin=6):
    left, top, right, bottom = work
    # Keep an explicit margin for native borders and taskbars; never use screen height.
    margin = max(0, min(margin, (right-left-1)//2, (bottom-top-1)//2))
    return left+margin, top+margin, right-margin, bottom-margin


def client_work_area(window):
    """Client bounds, in Tk/Win32 screen coordinates (not invisible resize borders)."""
    _, _, work = windows_work_area(window)
    x, y = window.winfo_rootx(), window.winfo_rooty()
    return work, (x, y, x+window.winfo_width(), y+window.winfo_height())


def client_fills_work_area(window):
    work, client = client_work_area(window)
    l,t,r,b = work
    cl,ct,cr,cb = client
    # Native maximized windows have invisible outer resizing borders. Their
    # visible client is what must fit, with no desktop showing at the sides.
    return (window.state() == "zoomed" and abs(cl-l) <= 2 and abs(cr-r) <= 2
            and ct >= t-2 and abs(cb-b) <= 2 and cb-ct >= (b-t)*.82)


def fit_work_area(window, parent=None):
    """Prefer true Windows maximize; use the safe work-area fallback only if needed."""
    if not window.winfo_exists():
        return
    if os.name == "nt":
        try:
            # Let Windows/DWM maximize to the monitor work area, including the
            # correct hidden border and titlebar. Do not create artificial gaps.
            # Tk/Windows gives transient (owned tool) windows a restricted
            # native frame that cannot truly maximize. Work windows use an
            # ordinary resizable frame. Tk's grab remains the modal guard.
            if parent is not None:
                if window.transient():
                    window.transient("")
                window.resizable(True, True)
                window.update_idletasks()
                window.lift()
            window.state("zoomed")
            window.update_idletasks()
            if window.state() == "zoomed":
                return
        except (OSError, AttributeError, tk.TclError, ValueError):
            pass
        try:
            import ctypes
            from ctypes import wintypes
            window.state("normal")
            window.update_idletasks()
            _u, _h, work = windows_work_area(parent.winfo_toplevel() if parent is not None else window)
            user32, hwnd, _ = windows_work_area(window)
            left, top, right, bottom = safe_outer_rect(work, margin=14)
            user32.SetWindowPos.argtypes = (wintypes.HWND, wintypes.HWND, ctypes.c_int, ctypes.c_int,
                                           ctypes.c_int, ctypes.c_int, wintypes.UINT)
            user32.SetWindowPos.restype = wintypes.BOOL
            # Set Tk's requested client size as well as the Win32 outer size.
            # Otherwise a late Tk geometry negotiation can overwrite SetWindowPos.
            for method in (user32.GetWindowRect, user32.GetClientRect):
                method.argtypes = (wintypes.HWND, ctypes.POINTER(wintypes.RECT))
                method.restype = wintypes.BOOL
            outer, client = wintypes.RECT(), wintypes.RECT()
            if user32.GetWindowRect(hwnd, ctypes.byref(outer)) and user32.GetClientRect(hwnd, ctypes.byref(client)):
                border_w = max(0, (outer.right-outer.left)-(client.right-client.left))
                border_h = max(0, (outer.bottom-outer.top)-(client.bottom-client.top))
            else:
                border_w, border_h = 24, 60
            # Tk can report the inner HWND's client rectangle during first mapping.
            # Use conservative non-client allowances, including high-DPI system metrics.
            user32.GetSystemMetrics.argtypes = (ctypes.c_int,)
            user32.GetSystemMetrics.restype = ctypes.c_int
            frame_x = user32.GetSystemMetrics(32)
            frame_y = user32.GetSystemMetrics(33)
            caption = user32.GetSystemMetrics(4)
            padding = user32.GetSystemMetrics(92)
            border_w = max(border_w, 24, 2*(frame_x+padding)+8)
            border_h = max(border_h, 64, caption+2*(frame_y+padding)+12)
            width = max(1, right-left-border_w)
            height = max(1, bottom-top-border_h)
            old_min_w, old_min_h = window.minsize()
            window.minsize(min(old_min_w,width), min(old_min_h,height))
            # Explicit Tk coordinates prevent the initial window-manager placement
            # from relocating the just-sized window to the monitor edge.
            position = f"+{left}+{top}" if left >= 0 and top >= 0 else ""
            window.geometry(f"{width}x{height}{position}")
            window.update_idletasks()
            # Actual Win32 outer dimensions include title bar and frame, unlike Tk geometry.
            if user32.SetWindowPos(hwnd, None, left, top, right-left, bottom-top, 0x0014):
                window.update_idletasks()
                return
        except (OSError, AttributeError, tk.TclError, ValueError):
            pass
    # Fallback: leave generous space for window decorations and an unknown taskbar.
    width = max(320, window.winfo_screenwidth()-36)
    height = max(240, window.winfo_screenheight()-110)
    window.geometry(f"{width}x{height}+12+12")


def scrollable_form(window):
    """A fixed action bar outside this viewport stays visible even with long forms."""
    outer = ttk.Frame(window)
    outer.pack(fill="both", expand=True)
    outer.columnconfigure(0, weight=1)
    outer.rowconfigure(0, weight=1)
    canvas = tk.Canvas(outer, highlightthickness=0, borderwidth=0, background="#F4F7ED")
    canvas.grid(row=0, column=0, sticky="nsew")
    vertical = ttk.Scrollbar(outer, orient="vertical", command=canvas.yview)
    vertical.grid(row=0, column=1, sticky="ns")
    horizontal = ttk.Scrollbar(outer, orient="horizontal", command=canvas.xview)
    horizontal.grid(row=1, column=0, sticky="ew")
    canvas.configure(yscrollcommand=vertical.set, xscrollcommand=horizontal.set)
    body = ttk.Frame(canvas, padding=16)
    item = canvas.create_window((0, 0), window=body, anchor="nw")

    def size(_event=None):
        width = max(canvas.winfo_width(), body.winfo_reqwidth())
        if int(float(canvas.itemcget(item, "width"))) != width:
            canvas.itemconfigure(item, width=width)
        canvas.configure(scrollregion=canvas.bbox("all"))
    body.bind("<Configure>", size, add="+")
    canvas.bind("<Configure>", size, add="+")
    window.bind("<MouseWheel>", lambda e: canvas.yview_scroll(-int(e.delta/120), "units"), add="+")
    window.bind("<Button-4>", lambda e: canvas.yview_scroll(-1, "units"), add="+")
    window.bind("<Button-5>", lambda e: canvas.yview_scroll(1, "units"), add="+")

    def focus_visible(event):
        widget = event.widget
        if getattr(widget, "master", None) is not body or not widget.winfo_ismapped():
            return
        canvas.update_idletasks()
        y = widget.winfo_y()
        bottom = y + widget.winfo_height()
        total = max(body.winfo_height(), 1)
        top_visible = canvas.canvasy(0)
        if y < top_visible:
            canvas.yview_moveto(max(0, y-10)/total)
        elif bottom > top_visible + canvas.winfo_height():
            canvas.yview_moveto(max(0,bottom-canvas.winfo_height()+10)/total)
    window.bind("<FocusIn>", focus_visible, add="+")
    window._form_canvas = canvas
    window._form_body = body
    return body


def reserve_window_rows(window):
    """Use the app's established toolbar adjustment for new workspace windows, too."""
    app = window._root()
    adapt = getattr(app, "_adapt_action_rows", None)
    if adapt is not None:
        adapt(window)
