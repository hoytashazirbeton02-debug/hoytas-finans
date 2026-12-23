"""Windows integration check: actual wrapper HWND icons and Shell Link AppID."""
import os
from pathlib import Path
import struct
import subprocess
import sys
import tempfile
import unittest
from PIL import Image

HERE=Path(__file__).resolve().parent

class IconEncoding(unittest.TestCase):
    def test_original_icon_sizes_are_classic_dib(self):
        p=(HERE/"HOYTAS.ico").read_bytes()
        self.assertEqual(struct.unpack_from("<HH",p),(0,1))
        count=struct.unpack_from("<H",p,4)[0]
        self.assertEqual(count,7)
        for i in range(count):
            w,h,_,_,planes,bits,size,offset=struct.unpack_from("<BBBBHHII",p,6+i*16)
            self.assertEqual((planes,bits),(1,32))
            self.assertEqual(struct.unpack_from("<I",p,offset)[0],40)
            self.assertEqual(struct.unpack_from("<i",p,offset+8)[0],(h or 256)*2)
            self.assertLessEqual(offset+size,len(p))
        with Image.open(HERE/"HOYTAS.ico") as icon:
            self.assertEqual(icon.ico.sizes(),{(s,s) for s in (16,24,32,48,64,128,256)})
            for size in icon.ico.sizes():
                alpha=icon.ico.getimage(size).convert("RGBA").getchannel("A")
                self.assertEqual(alpha.getextrema(),(0,255))

@unittest.skipUnless(os.name=="nt","Windows only")
class NativeWindows(unittest.TestCase):
    def test_native_outer_hwnd_has_both_icons_after_mapping(self):
        import tkinter as tk
        from hybrid_branding import set_app_identity,set_app_window_icon
        from hybrid_windows_icon import native_window_icons
        set_app_identity()
        root=tk.Tk()
        try:
            root.withdraw()
            set_app_window_icon(root)
            root.deiconify()
            root.update()
            icons=native_window_icons(root,HERE/"HOYTAS.ico")
            self.assertTrue(all(icons))
            self.assertEqual(icons,root._hoytas_native_icons)
            root.withdraw()
            root.update()
            root.deiconify()
            root.update()
            self.assertEqual(native_window_icons(root,HERE/"HOYTAS.ico"),icons)
        finally:
            root.destroy()

    def test_shell_link_appid_persists(self):
        from hybrid_windows_icon import APP_ID,shortcut_app_id
        with tempfile.TemporaryDirectory() as temp:
            temp=Path(temp)
            script=temp/"create.vbs"
            shortcut=temp/"HOYTAS.lnk"
            script.write_text('Set W = CreateObject("WScript.Shell")\nSet L = W.CreateShortcut(WScript.Arguments(0))\nL.TargetPath = WScript.Arguments(1)\nL.IconLocation = WScript.Arguments(2) & ",0"\nL.Save\n',encoding="ascii")
            subprocess.run(["cscript.exe","//nologo",str(script),str(shortcut),sys.executable,str(HERE/"HOYTAS.ico")],check=True)
            shortcut_app_id(shortcut)
            self.assertEqual(shortcut_app_id(shortcut,read=True),APP_ID)

if __name__=="__main__":
    unittest.main()
