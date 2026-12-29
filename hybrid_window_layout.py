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


def scrollable_form(window, *, max_width=1100):
    """A fixed action bar outside this viewport stays visible even with long forms."""
    outer = ttk.Frame(window)
    outer.pack(fill="both", expand=True)
    outer.columnconfigure(0, weight=1)
    outer.rowconfigure(0, weight=1)
    canvas = tk.Canvas(outer, highlightthickness=0, borderwidth=0, background=WORKSPACE)
    canvas.grid(row=0, column=0, sticky="nsew")
    vertical = ttk.Scrollbar(outer, orient="vertical", command=canvas.yview)
    vertical.grid(row=0, column=1, sticky="ns")
    horizontal = ttk.Scrollbar(outer, orient="horizontal", command=canvas.xview)
    horizontal.grid(row=1, column=0, sticky="ew")
    canvas.configure(yscrollcommand=vertical.set, xscrollcommand=horizontal.set)
    body = ttk.Frame(canvas, padding=(24, 18), style="FormCard.TFrame")
    item = canvas.create_window((0, 16), window=body, anchor="nw")

    def size(_event=None):
        viewport = max(1, canvas.winfo_width())
        scale = max(1.0, float(window.tk.call("tk", "scaling"))/(96/72))
        margin = round(18*scale)
        width = max(1, min(round(max_width*scale), viewport-2*margin))
        # Let extreme narrow windows scroll rather than collapse the input controls.
        width = max(round(380*scale), width)
        if int(float(canvas.itemcget(item, "width"))) != width:
            canvas.itemconfigure(item, width=width)
        canvas.coords(item, max(margin,(viewport-width)//2), margin)
        canvas.configure(scrollregion=(0,0,max(viewport,width+2*margin),max(canvas.winfo_height(),body.winfo_height()+2*margin)))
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

# Shared HOYTAŞ visual language. These helpers only change presentation.
SURFACE = "#FFFFFF"
WORKSPACE = "#EDF2EE"
INK = "#20352B"
DARK = "#174D30"
GREEN = "#24643D"
BORDER = "#D3DED5"
GOLD = "#D7AF32"


def configure_workspace_styles(style):
    style.configure("TFrame", background=WORKSPACE)
    style.configure("TLabel", background=WORKSPACE, foreground=INK, font=("Segoe UI", 10))
    style.configure("TButton", background=SURFACE, foreground=DARK, bordercolor=BORDER,
                    lightcolor=BORDER, darkcolor=BORDER, borderwidth=1, relief="flat",
                    padding=(12, 7), font=("Segoe UI", 9, "bold"))
    style.map("TButton", background=[("disabled", "#E2E8E3"), ("pressed", "#D9E8DD"), ("active", "#E5F0E8")],
              foreground=[("disabled", "#829087")])
    style.configure("Primary.TButton", background=GREEN, foreground=SURFACE, bordercolor=GREEN)
    style.map("Primary.TButton", background=[("disabled", "#D3DED5"), ("pressed", "#103C25"), ("active", DARK)],
              foreground=[("disabled", "#829087"), ("!disabled", SURFACE)])
    style.configure("Danger.TButton", background=SURFACE, foreground="#A12628", bordercolor="#E5CACE")
    style.map("Danger.TButton", background=[("disabled", "#E2E8E3"), ("pressed", "#F2DCDD"), ("active", "#FBEDEE")],
              foreground=[("disabled", "#829087"), ("!disabled", "#A12628")])
    style.configure("Report.TButton", foreground="#315C49", background="#F1F7F2", bordercolor=BORDER)
    style.configure("TMenubutton", background=SURFACE, foreground=DARK, bordercolor=BORDER)
    style.configure("TRadiobutton", background=WORKSPACE, foreground=INK, padding=(4, 5),
                    font=("Segoe UI", 10))
    style.configure("TCheckbutton", background=WORKSPACE, foreground=INK, font=("Segoe UI", 9))
    style.configure("ModuleHeader.TFrame", background=SURFACE, bordercolor=BORDER, borderwidth=1, relief="solid")
    style.configure("ModuleTitle.TLabel", background=SURFACE, foreground=DARK, font=("Segoe UI", 16, "bold"))
    style.configure("Header.TCheckbutton", background=SURFACE, foreground=INK)
    style.configure("Search.TFrame", background=SURFACE, bordercolor=BORDER, borderwidth=1, relief="solid", padding=(10, 6))
    style.configure("Search.TLabel", background=SURFACE, foreground="#44594C", font=("Segoe UI", 10, "bold"))
    style.configure("TableCard.TFrame", background=SURFACE, bordercolor=BORDER, borderwidth=1, relief="solid")
    style.configure("Treeview", background=SURFACE, fieldbackground=SURFACE, foreground=INK, rowheight=34,
                    font=("Segoe UI", 10))
    style.configure("Treeview.Heading", background=DARK, foreground=SURFACE, bordercolor=DARK,
                    font=("Segoe UI", 10, "bold"), padding=(9, 9))
    style.map("Treeview.Heading", background=[("active", GREEN)])
    style.map("Treeview", background=[("selected", "#D2E9D9")], foreground=[("selected", "#163F29")])
    style.configure("FormCard.TFrame", background=SURFACE, bordercolor=BORDER, borderwidth=1, relief="solid")
    style.configure("FormField.TLabel", background=SURFACE, foreground=INK, font=("Segoe UI", 10, "bold"))
    style.configure("FormHint.TLabel", background=SURFACE, foreground="#52675A", font=("Segoe UI", 10))
    style.configure("Form.TEntry", padding=(10, 8), font=("Segoe UI", 11), fieldbackground=SURFACE,
                    foreground=INK, bordercolor=BORDER)
    style.configure("Form.TCombobox", padding=(9, 7), font=("Segoe UI", 11), fieldbackground=SURFACE,
                    foreground=INK, bordercolor=BORDER)
    style.map("Form.TEntry", bordercolor=[("focus", GREEN)])
    style.map("Form.TCombobox", bordercolor=[("focus", GREEN)])
    style.configure("FormFooter.TFrame", background=SURFACE, bordercolor=BORDER, borderwidth=1, relief="solid")


def action_style(text):
    label = str(text).casefold().strip()
    if label == "sil" or label.endswith(" sil") or label.startswith("kalıcı sil") or label == "sil / iptal":
        return "Danger.TButton"
    if ("pdf" in label or "excel" in label or "yazdır" in label or "döküm" in label):
        return "Report.TButton"
    if (label.startswith(("yeni ", "+ ", "kaydet", "tahsilat al", "tahsilat gir", "çek girişi", "kendi çekimizi", "maaş öde", "avans ver"))
            or label.endswith((" ekle", " kaydet", " gir", " ödeme yap", " ödeme gir"))):
        return "Primary.TButton"
    return "TButton"


def style_actions(root):
    for widget in root.winfo_children():
        if isinstance(widget, ttk.Button) and widget.cget("style") in ("", "TButton"):
            widget.configure(style=action_style(widget.cget("text")))
        if isinstance(widget, (ttk.Frame, ttk.LabelFrame, ttk.Notebook, tk.Frame)):
            style_actions(widget)


def style_module_header(page):
    """Turn the existing title/actions into a responsive card; preserve widget commands."""
    for bar in page.winfo_children():
        if not isinstance(bar, ttk.Frame) or bar.winfo_manager() != "pack":
            continue
        controls = bar.winfo_children()
        title = next((w for w in controls if isinstance(w, ttk.Label) and
                      "bold" in str(w.cget("font")) and
                      any(n in str(w.cget("font")) for n in ("15", "16", "18", "20"))), None)
        if not title or any(not isinstance(w, (ttk.Button, ttk.Menubutton, ttk.Checkbutton, ttk.Label))
                            or w.winfo_manager() != "pack" for w in controls):
            continue
        bar.configure(style="ModuleHeader.TFrame", height=55)
        bar.pack_configure(pady=(0, 8))
        title.configure(style="ModuleTitle.TLabel", font=("Segoe UI", 16, "bold"), foreground=DARK)
        extras = [w for w in controls if w is not title]
        for w in extras:
            if isinstance(w, ttk.Checkbutton):
                w.configure(style="Header.TCheckbutton")
            elif isinstance(w, ttk.Label):
                w.configure(style="Search.TLabel")
        for w in controls:
            w.pack_forget()
        bar.pack_propagate(False)

        def arrange(_event=None, panel=bar, heading=title, actions=tuple(extras)):
            width = panel.winfo_width()
            if width < 80:
                return
            margin = 12
            available = max(1, width - 2*margin)
            heading.configure(wraplength=available)
            title_w = min(heading.winfo_reqwidth(), available)
            sizes = [(w, min(w.winfo_reqwidth(), available), w.winfo_reqheight()) for w in actions]
            need = sum(w+6 for _,w,_ in sizes)
            height = max([heading.winfo_reqheight(), *(h for _,_,h in sizes)]) + 16
            if title_w + need + 12 <= available:
                heading.place(x=margin, y=(height-heading.winfo_reqheight())//2, width=title_w)
                x = width-margin-need+6
                for w, item_w, item_h in sizes:
                    w.place(x=x, y=(height-item_h)//2, width=item_w)
                    x += item_w+6
            else:
                heading.place(x=margin,y=8,width=title_w)
                y = 8+heading.winfo_reqheight()+8
                x = margin
                row_height = max((h for _,_,h in sizes), default=0)+6
                for w, item_w, item_h in sizes:
                    if x > margin and x+item_w > width-margin:
                        x=margin
                        y+=row_height
                    w.place(x=x,y=y,width=item_w)
                    x+=item_w+6
                height=y+(row_height if sizes else 0)+6
            if int(panel.cget("height")) != height:
                panel.configure(height=height)
        bar.bind("<Configure>", arrange, add="+")
        bar.after_idle(arrange)
        page._hoytas_module_header = bar
        return bar
    return None


def form_title(title):
    prefix = "Kayıt Düzenle | "
    if title.startswith(prefix):
        name = title[len(prefix):]
        names = {"cek":"Çek", "cari":"Cari kartı", "hareket":"Gelir / gider kaydı",
                 "stok":"Stok kartı", "personel":"Personel kartı", "beton_satis":"Beton satışı",
                 "fatura":"Fatura taslağı", "nakit_kasa":"Kasa işlemi", "santiye":"Şantiye",
                 "stok_hareket":"Stok hareketi", "maas_odeme":"Maaş / avans işlemi",
                 "banka_hareket":"Banka işlemi"}
        return names.get(name, "Kayıt") + " düzenle"
    return title


def form_header(window, title, logo_loader=None):
    head = tk.Frame(window, bg=DARK, padx=24, pady=12)
    head.pack(side="top", fill="x")
    if logo_loader:
        logo = tk.Label(head, bg=DARK)
        try:
            logo_loader(logo, max_size=42)
            if getattr(logo, "brand_image", None):
                logo.pack(side="left", padx=(0, 12))
        except (OSError, tk.TclError, ImportError):
            pass
    tk.Label(head, text="HOYTAŞ Finans", bg=DARK, fg=SURFACE,
             font=("Segoe UI", 11, "bold")).pack(anchor="w")
    tk.Label(head, text=form_title(title), bg=DARK, fg=SURFACE,
             font=("Segoe UI", 19, "bold")).pack(anchor="w")
    tk.Frame(window, background=GOLD, height=3).pack(side="top", fill="x")
    return head
