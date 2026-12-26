"""Regression: buttons stay in the visible client area with long forms, high DPI and small windows."""
import os
import sys
import tkinter as tk
from tkinter import ttk
from hybrid_window_layout import safe_outer_rect, windows_work_area, client_fills_work_area, fit_work_area, client_work_area
import hoytas as h


def verify_work_area(window):
    if os.name == "nt":
        if window.state() == "zoomed":
            assert client_fills_work_area(window), client_work_area(window)
            return
        import ctypes
        from ctypes import wintypes
        user32, hwnd, work = windows_work_area(window)
        user32.GetWindowRect.argtypes = (wintypes.HWND, ctypes.POINTER(wintypes.RECT))
        user32.GetWindowRect.restype = wintypes.BOOL
        rect = wintypes.RECT()
        assert user32.GetWindowRect(hwnd, ctypes.byref(rect))
        left, top, right, bottom = work
        # Outer Win32 bounds, including non-client borders, must fit the usable monitor.
        assert left <= rect.left < rect.right <= right, (rect.left, rect.right, work)
        assert top <= rect.top < rect.bottom <= bottom, (rect.top, rect.bottom, work)
        assert rect.right-rect.left >= (right-left)*.9
        assert rect.bottom-rect.top >= (bottom-top)*.9


def assert_visible(widget, window):
    window.update_idletasks()
    assert widget.winfo_ismapped() and widget.winfo_width() > 10 and widget.winfo_height() > 10
    x, y = widget.winfo_rootx()-window.winfo_rootx(), widget.winfo_rooty()-window.winfo_rooty()
    assert 0 <= x and x+widget.winfo_width() <= window.winfo_width(), (x, widget.winfo_width(), window.winfo_width())
    assert 0 <= y and y+widget.winfo_height() <= window.winfo_height(), (y, widget.winfo_height(), window.winfo_height())
    assert y < 160, (y, "Actions must be near the top, not at the bottom")


def desktop():
    root = tk.Tk()
    root.tk.call("tk","scaling",2.0)
    # The main window must be genuinely maximized, not a smaller normal window.
    if os.name == "nt":
        fit_work_area(root)
        root.update()
        assert root.state() == "zoomed", (root.state(), client_work_area(root))
        assert client_fills_work_area(root), client_work_area(root)
        root.state("normal")
        root.geometry("900x600+20+20")
        root.update()
    errors = []
    root.report_callback_exception = lambda *error: errors.append(error)
    fields = [(f"field{i}", f"Alan {i+1}", "entry", None) for i in range(28)]
    def inspect():
        win = next(w for w in root.winfo_children() if isinstance(w,tk.Toplevel))
        try:
            verify_work_area(win)
            win.state("normal")
            win.geometry("800x500+20+20")
            win.update()
            assert win.winfo_height() <= 520
            save, cancel = [w for w in win._form_actions.winfo_children() if isinstance(w,ttk.Button)]
            assert_visible(save,win)
            assert_visible(cancel,win)
            assert win._form_canvas.yview()[1] < 1
            win._form_canvas.yview_moveto(1)
            win.update_idletasks()
            assert_visible(save,win)
            assert_visible(cancel,win)
            first = win._form_body.grid_slaves(row=1,column=1)[0]
            first.insert(0,"Kayıt")
            save.invoke()
        except Exception as e:
            errors.append(e)
            win.destroy()
    try:
        root.after(300,inspect)
        result = h.HoytasApp.prompt(root,"Uzun Kayıt Formu",fields)
        assert not errors, errors
        assert result["field0"] == "Kayıt" and len(result)==28
    finally:
        root.destroy()


if __name__ == "__main__":
    assert safe_outer_rect((0,0,1366,728)) == (6,6,1360,722)
    assert safe_outer_rect((-1920,0,0,1040)) == (-1914,6,-6,1034)
    if "--desktop" in sys.argv:
        desktop()
    print("Window work-area and pinned action regression passed")
