import unittest
from types import SimpleNamespace
import tkinter as tk
from hybrid_cari_form import form_values, pack_notes, unpack_notes, show_cari_form

class CariFormTests(unittest.TestCase):
    def test_minimum(self):
        result=form_values(dict(unvan="  Örnek Müşteri  ",group="Beton Müşterisi",classification="Şahıs"))
        self.assertEqual(result,dict(tur="Müşteri",unvan="Örnek Müşteri",telefon="",vergi_no="",notlar="[Borç raporu: Şahıs]"))

    def test_optional_fields_round_trip(self):
        original=dict(unvan="Örnek Firma",group="Tedarikçi",classification="Firma",telefon="0555",vergi_no="123",
                      notlar="İlk not\nİkinci not",vergi_dairesi="Besni",yetkili="Yetkili",il="Adıyaman",ilce="Besni",adres="Örnek adres")
        result=form_values(original)
        self.assertEqual(result["tur"],"Tedarikçi")
        notes, classification, details=unpack_notes(result["notlar"])
        self.assertEqual(notes,original["notlar"])
        self.assertEqual(classification,"Firma")
        self.assertEqual(details["il"],"Adıyaman")
        self.assertEqual(details["vergi_dairesi"],"Besni")
        self.assertEqual(details["adres"],"Örnek adres")
        self.assertEqual(pack_notes(dict(details,notlar=notes,classification=classification)),result["notlar"])

    def test_required_values(self):
        for data in (dict(unvan=" ",group="Beton Müşterisi",classification="Şahıs"),
                     dict(unvan="A",group="Bilinmeyen",classification="Şahıs"),
                     dict(unvan="A",group="Diğer",classification="Bilinmeyen")):
            with self.assertRaises(ValueError):
                form_values(data)

    def test_existing_notes(self):
        self.assertEqual(unpack_notes("Eski not\n[ Borç notu ]"),("Eski not\n[ Borç notu ]","",{}))
        self.assertEqual(unpack_notes("Not\n[ Borç raporu: Firma ]"),("Not\n[ Borç raporu: Firma ]","",{}))

    def test_classification_is_explicit(self):
        self.assertEqual(unpack_notes(pack_notes(dict(notlar="[Borç raporu: Firma]\nNot",classification="Şahıs"))),("Not","Şahıs",{}))

    def test_insert_preserves_existing_cari_and_group(self):
        from pathlib import Path
        from tempfile import TemporaryDirectory
        from unittest.mock import patch
        import hoytas as h
        with TemporaryDirectory() as tmp, patch.object(h, "DB_PATH", str(Path(tmp)/"test.db")):
            with h.connect() as c:
                c.insert_shared("INSERT INTO cari(tur,unvan,telefon,vergi_no,notlar,created_at) VALUES(?,?,?,?,?,?)",
                                ("Müşteri","Mevcut Cari","", "", "Eski not","2026-01-01"))
                before=c.execute("SELECT * FROM cari").fetchall()
            result=form_values(dict(unvan="Yeni Örnek",group="Beton Müşterisi",classification="Firma",il="Adıyaman"))
            refreshed=[]
            fake=SimpleNamespace(prompt=lambda *a,**k:result,_refresh_selected_module=lambda:refreshed.append(True))
            h.HoytasApp.add_cari(fake)
            with h.connect() as c:
                self.assertEqual(c.execute("SELECT * FROM cari WHERE unvan='Mevcut Cari'").fetchall(),before)
                new=c.execute("SELECT tur,unvan,vergi_no,notlar FROM cari WHERE unvan='Yeni Örnek'").fetchone()
                self.assertEqual(new[:3],("Müşteri","Yeni Örnek",""))
                self.assertEqual(h.debt_customer_group(new[1],new[2],new[3]),"Firmalar")
                self.assertEqual(c.execute("SELECT COUNT(*) FROM hareket").fetchone()[0],0)
                self.assertEqual(c.execute("PRAGMA user_version").fetchone()[0],63)
            self.assertEqual(refreshed,[True])

    def test_actual_form_save_cancel(self):
        try:
            root=tk.Tk()
        except tk.TclError:
            self.skipTest("No desktop display")
        self.addCleanup(root.destroy)
        root.geometry("1000x650")
        api=SimpleNamespace(workspace_window=tk.Toplevel,set_app_window_icon=lambda w:None,
                            set_brand_logo=lambda *a,**k:None,debt_customer_group=lambda *a:"Firmalar")
        errors=[]
        def walk(w):
            yield w
            for ch in w.winfo_children():
                yield from walk(ch)
        def fill():
            try:
                popup=next(w for w in root.winfo_children() if isinstance(w,tk.Toplevel))
                popup.geometry("1000x650")
                popup.update_idletasks()
                popup.update_idletasks()
                save=next(w for w in walk(popup) if isinstance(w,tk.Button) and w.cget("text")=="Cariyi Kaydet")
                self.assertTrue(save.winfo_ismapped())
                self.assertLessEqual(save.winfo_rooty()+save.winfo_height(),popup.winfo_rooty()+popup.winfo_height())
                save.invoke()
                self.assertTrue(popup.winfo_exists())
                # Locate the blank title field (first actual ttk entry).
                entry=next(w for w in walk(popup) if isinstance(w,tk.ttk.Entry) and not isinstance(w,tk.ttk.Combobox))
                # First entry is title, before the tax office/number.
                entry.insert(0,"Örnek Cari")
                save.invoke()
                self.assertFalse(popup.winfo_exists())
            except Exception as exc:
                errors.append(exc)
                for w in root.winfo_children():
                    if isinstance(w,tk.Toplevel): w.destroy()
        root.after(150,fill)
        result=show_cari_form(root,"Yeni Cari",{},api)
        if errors: raise errors[0]
        self.assertEqual(result["unvan"],"Örnek Cari")
        def cancel():
            popup=next(w for w in root.winfo_children() if isinstance(w,tk.Toplevel))
            next(w for w in walk(popup) if isinstance(w,tk.Button) and w.cget("text")=="İptal").invoke()
        root.after(150,cancel)
        self.assertIsNone(show_cari_form(root,"Yeni Cari",{},api))
