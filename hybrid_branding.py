"""Load the packaged HOYTAŞ brand image for Tk labels."""
from pathlib import Path
import tkinter as tk


def set_brand_logo(label, max_size=96, *, compound="none"):
    path = Path(__file__).with_name("hoytas_logo.png")
    if not path.is_file():
        return
    from PIL import Image, ImageTk

    scale = float(label.tk.call("tk", "scaling")) / (96 / 72)
    pixels = max(1, round(max_size * scale))
    with Image.open(path) as source:
        logo = source.convert("RGBA")
    logo.thumbnail((pixels, pixels), Image.Resampling.LANCZOS)
    label.brand_image = ImageTk.PhotoImage(logo, master=label)
    label.configure(image=label.brand_image, compound=compound)


def set_app_identity():
    """Match Windows' process identity to the HOYTAŞ Shell Link."""
    import os
    if os.name == "nt":
        from hybrid_windows_icon import set_process_identity
        try:
            set_process_identity()
        except OSError:
            # A shell integration failure must never prevent financial work.
            pass


def set_app_window_icon(root):
    import os
    ico = Path(__file__).with_name("HOYTAS.ico")
    logo = Path(__file__).with_name("hoytas_logo.png")
    if os.name == "nt" and ico.is_file():
        try:
            # Only one Tk icon mechanism on Windows; DIB ICO works with older Tk.
            root.iconbitmap(default=str(ico))
        except tk.TclError:
            pass
        from hybrid_windows_icon import native_window_icons
        def apply_native():
            try:
                if root.winfo_exists() and root.winfo_ismapped():
                    root._hoytas_icon_verified = native_window_icons(root, ico)
            except (OSError, tk.TclError) as error:
                root._hoytas_icon_error = str(error)
                try:
                    import sys
                    print("HOYTAŞ görev çubuğu:", error, file=sys.stderr)
                except Exception:
                    pass
        def mapped(event):
            if event.widget is root:
                root.after_idle(apply_native)
                root.after(500, apply_native)
        root.bind("<Map>", mapped, add="+")
        root.after_idle(apply_native)
        return
    if logo.is_file():
        try:
            from PIL import Image, ImageTk
            with Image.open(logo) as source:
                icon = source.convert("RGBA")
            icon.thumbnail((64, 64), Image.Resampling.LANCZOS)
            root._hoytas_icon = ImageTk.PhotoImage(icon, master=root)
            root.iconphoto(True, root._hoytas_icon)
        except (OSError, tk.TclError, ImportError):
            pass
