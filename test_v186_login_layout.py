"""Exercise real Windows dialog controls with isolated fake membership credentials."""
import os
import unittest
from pathlib import Path
from tempfile import TemporaryDirectory
from types import SimpleNamespace
from unittest.mock import patch
import tkinter as tk
from tkinter import ttk

from hybrid_desktop_membership import sign_in

class LoginLayoutTests(unittest.TestCase):
    def test_login_and_account_menu(self):
        try:
            root=tk.Tk()
        except tk.TclError:
            self.skipTest("No desktop display")
        self.addCleanup(root.destroy)
        root.withdraw()
        calls=[]
        errors=[]
        client=SimpleNamespace(warm_up=lambda:None, login=lambda n,p: calls.append((n,p)) or
                               {"username":n,"session":"fake-session","role":"admin"})
        def walk(widget):
            yield widget
            for child in widget.winfo_children():
                yield from walk(child)
        with TemporaryDirectory() as tmp, patch.dict(os.environ,{"LOCALAPPDATA":tmp}):
            def input_login():
                try:
                    window=next(w for w in root.winfo_children() if isinstance(w,tk.Toplevel))
                    fields=window._login_fields
                    menu=window._login_account_menu
                    labels=[menu.entrycget(i,"label") for i in range(menu.index("end")+1)
                            if menu.type(i)=="command"]
                    self.assertEqual(labels,["Şifre Değiştir","Güvenlik Sorumu Belirle","İlk Yönetici Hesabını Oluştur"])
                    fields.username.set("deneme")
                    fields.password.focus_set()
                    fields.password.insert(0,"test-example-password")
                    self.assertEqual(fields.password.cget("show"),"*")
                    widgets=list(walk(window))
                    reveal=next(w for w in widgets if isinstance(w,ttk.Button) and w.cget("text")=="Göster / Gizle")
                    reveal.invoke()
                    self.assertEqual(fields.password.cget("show"),"")
                    reveal.invoke()
                    self.assertEqual(fields.password.cget("show"),"*")
                    window.update_idletasks()
                    self.assertGreaterEqual(window.winfo_width(),550)
                    self.assertLessEqual(window.winfo_width(),window.winfo_screenwidth())
                    self.assertLessEqual(window.winfo_height(),window.winfo_screenheight())
                    next(w for w in widgets if isinstance(w,ttk.Button) and w.cget("text")=="Giriş Yap").invoke()
                except Exception as exc:
                    errors.append(exc)
                    for w in root.winfo_children():
                        if isinstance(w,tk.Toplevel): w.destroy()
            root.after(150,input_login)
            def timeout():
                for w in root.winfo_children():
                    if isinstance(w,tk.Toplevel):
                        errors.append(AssertionError("Login UI timed out"))
                        w.destroy()
            timer=root.after(5000,timeout)
            result=sign_in(root,client,setup_admin=True)
            root.after_cancel(timer)
            if errors: raise errors[0]
            self.assertEqual(calls,[("deneme","test-example-password")])
            self.assertEqual(result["username"],"deneme")
            # An established profile keeps offline access, but the bootstrap command is hidden.
            path=Path(tmp)/"offline.json"
            path.write_text("{}")
            def established():
                try:
                    window=next(w for w in root.winfo_children() if isinstance(w,tk.Toplevel))
                    menu=window._login_account_menu
                    labels=[menu.entrycget(i,"label") for i in range(menu.index("end")+1)
                            if menu.type(i)=="command"]
                    self.assertEqual(labels,["Şifre Değiştir","Güvenlik Sorumu Belirle"])
                    self.assertTrue(any(isinstance(w,ttk.Button) and w.cget("text")=="Çevrimdışı Giriş" for w in walk(window)))
                    self.assertTrue(any(isinstance(w,ttk.Button) and w.cget("text")=="Şifremi Unuttum" for w in walk(window)))
                except Exception as exc:
                    errors.append(exc)
                finally:
                    for w in root.winfo_children():
                        if isinstance(w,tk.Toplevel): w.destroy()
            root.after(150,established)
            self.assertIsNone(sign_in(root,client,setup_admin=True,offline=SimpleNamespace(path=path)))
            if errors: raise errors[0]

if __name__=="__main__":
    unittest.main()
