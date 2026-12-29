"""Regression coverage for common workspace design and responsive record forms."""
import tkinter as tk
from tkinter import ttk
import unittest
from unittest.mock import patch
from hybrid_window_layout import action_style, form_title
import hoytas as h


class SharedDesign(unittest.TestCase):
    def test_button_hierarchy_and_names(self):
        self.assertEqual(action_style("Yeni Cari Ekle"), "Primary.TButton")
        self.assertEqual(action_style("Seçili Çeki Sil"), "Danger.TButton")
        self.assertEqual(action_style("PDF Dökümü"), "Report.TButton")
        self.assertEqual(action_style("Seçili Çeki Düzenle"), "TButton")
        self.assertEqual(form_title("Kayıt Düzenle | cek"), "Çek düzenle")
        self.assertEqual(form_title("Kayıt Düzenle | banka_hareket"), "Banka işlemi düzenle")
        self.assertEqual(form_title("Yeni Personel"), "Yeni Personel")

    def test_all_main_modules_and_responsive_edit_form(self):
        try:
            probe=tk.Tk()
        except tk.TclError:
            self.skipTest("Desktop display required")
        probe.destroy()
        with patch.object(h.HoytasApp,"_ensure_admin_and_login",
                          lambda app:setattr(app,"current_user",{"username":"Test","role":"Yönetici"})), \
             patch.object(h.HoytasApp,"check_for_updates_silent"):
            app=h.HoytasApp()
        self.addCleanup(app.destroy)
        errors=[]
        app.report_callback_exception=lambda *error: errors.append(error)
        app.update()
        if h.os.name=="nt":
            app.state("normal")
        app.maxsize(2200,1400)
        app.tk.call("tk","scaling",96/72)
        for width in (1366,800):
            app.geometry(f"{width}x650")
            app.update()
            pages=(app.dashboard,app.cari_tab,app.borc_takip_tab,app.alisveris_cari_tab,
                   app.hareket_tab,app.cek_tab,app.stok_tab,app.personel_tab,app.beton_tab,
                   app.mastarci_tab,app.fatura_tab,app.gelen_fatura_tab,app.kasa_tab,
                   app.stok_hareket_tab,app.maas_tab,app.banka_tab,app.debt_report_tab)
            for page in pages:
                app._open_module(page)
                app.update_idletasks()
                self.assertTrue(page.winfo_ismapped(),str(page))
                if page is not app.dashboard:
                    header=getattr(page,"_hoytas_module_header",None)
                    self.assertIsNotNone(header,str(page))
                    header.update_idletasks()
                    for item in header.winfo_children():
                        self.assertTrue(item.winfo_ismapped(),str(item))
                        self.assertLessEqual(item.winfo_x()+item.winfo_width(),header.winfo_width()+1)
                        self.assertLessEqual(item.winfo_y()+item.winfo_height(),header.winfo_height()+1)
                    app._close_module(page=page)
        fields=[("yon","Yön","combo",("Alınan","Verilen")),("banka","Banka adı","entry",None),
                ("banka_kodu","Banka kodu","entry",None),("cari_id","Cari hesap","combo_search",("1 - Örnek",)),
                ("cek_no","Çek No","entry",None),("kesideci_lehtar","Keşideci / Lehtar","entry",None),
                ("vade","Vade (GG.AA.YYYY)","entry",None),("tutar","Tutar (TL)","entry",None),
                ("durum","Durum","combo",("Portföyde",)),("notlar","Notlar","entry",None)]
        initial={"yon":"Alınan","banka":"Halk","banka_kodu":"012","cari_id":"1 - Örnek",
                 "cek_no":"123","kesideci_lehtar":"Örnek","vade":"2027-04-30","tutar":100,
                 "durum":"Portföyde","notlar":"Bordro notu"}
        def inspect():
            popup=next(w for w in app.winfo_children() if isinstance(w,tk.Toplevel))
            try:
                if h.os.name=="nt":
                    popup.state("normal")
                popup.maxsize(2200,1400)
                popup.geometry("1300x700+0+0")
                popup.update()
                self.assertEqual(popup.title(),"Çek düzenle")
                body=popup._form_body
                widgets=[w for w in body.winfo_children() if isinstance(w,(ttk.Entry,tk.Text))]
                self.assertEqual(len(widgets),10)
                self.assertTrue(any(int(w.grid_info()["column"])==3 for w in widgets))
                popup.geometry("800x500+0+0")
                popup.update()
                self.assertTrue(all(int(w.grid_info()["column"])==1 for w in widgets))
                due=next(w for w in widgets if isinstance(w,h.DateEntry))
                due.delete(0,"end");due.insert(0,"01.05.2027")
                save=next(w for w in popup._form_actions.winfo_children() if isinstance(w,ttk.Button) and w.cget("text")=="Kaydet")
                self.assertTrue(save.winfo_ismapped())
                self.assertLessEqual(save.winfo_rooty()+save.winfo_height(),popup.winfo_rooty()+popup.winfo_height())
                save.invoke()
            except Exception as error:
                errors.append(error)
                popup.destroy()
        app.after(200,inspect)
        result=h.HoytasApp.prompt(app,"Kayıt Düzenle | cek",fields,initial)
        self.assertFalse(errors,errors)
        self.assertEqual(result["vade"],"2027-05-01")
        self.assertEqual(result["tutar"],"100")
        self.assertEqual(result["notlar"],"Bordro notu")

if __name__=="__main__":
    unittest.main()
