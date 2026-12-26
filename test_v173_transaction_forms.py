"""Read-only previews and real posting regression; Windows desktop workflow also exercises widgets."""
from decimal import Decimal
from types import SimpleNamespace, MethodType
from unittest.mock import patch
import sys
import hoytas as h
from hybrid_transaction_forms import (customer_snapshot, projected_balance, whole_payment, balance_text, tr_money)


def verify():
    assert h.ISOLATED_PROFILE_DIR
    with h.connect() as db:
        cid = db.execute("INSERT INTO cari(tur,unvan,created_at) VALUES('Müşteri','Test Yapı','2026-12-25')").lastrowid
        db.execute("""INSERT INTO hareket(tarih,cari_id,tur,kategori,aciklama,tutar)
                      VALUES('2026-12-25',?,'Borç','Satış','Önceki satış',208500)""",(cid,))
        before = db.execute("SELECT * FROM hareket ORDER BY id").fetchall()
    balance, recent, invoices = customer_snapshot(h,cid,sale=False)
    assert balance == Decimal("208500.00") and len(recent) == 1 and not invoices
    total = h.concrete_sale_totals("108","3170","0","0")[-1]
    assert total == 342360
    assert projected_balance(balance,total,sale=True) == Decimal("550860.00")
    assert projected_balance(balance,total,sale=True,paid=True) == balance
    assert projected_balance(balance,100000,sale=False) == Decimal("108500.00")
    assert balance_text(projected_balance(balance,250000,sale=False)) == ("41.500,00 TL","Fazla ödeme")
    assert whole_payment(balance) == balance and whole_payment(balance,1234.56) == Decimal("1234.56")
    assert whole_payment(-1000) == 0 and tr_money(total) == "342.360,00 TL"
    assert customer_snapshot(h,None,sale=True) == (None,(),{})
    with h.connect() as db:
        assert db.execute("SELECT * FROM hareket ORDER BY id").fetchall() == before
    if "--desktop" in sys.argv:
        desktop(cid)
    sale = {"tarih":"2026-12-26","cari":f"{cid} - Test Yapı","santiye":"","beton_cinsi":"C30",
            "m3":"108","fiyat":"3170","pompa_ucreti":"0","mikser_nakliye_ucreti":"0",
            "durum":"Vadeli / Tahsil Edilmedi","odeme_yontemi":"","banka":"","cek_no":"","vade":"","aciklama":"Temel beton"}
    app = SimpleNamespace(prompt=lambda *_: sale, _resolve_site=lambda _: None, _refresh_selected_module=lambda:None,current_user={})
    app._prompt_for_cari = MethodType(h.HoytasApp._prompt_for_cari, app)
    with patch.object(h.messagebox,"showerror") as error:
        h.HoytasApp.add_beton(app, (cid,"Test Yapı"))
        error.assert_not_called()
    assert customer_snapshot(h,cid,sale=True)[0] == Decimal("550860.00")
    def pay_form(title, fields, initial):
        assert initial == {"_cari_id":cid,"_cari_name":"Test Yapı"}
        return dict(tarih="2026-12-26",tutar="100.000,00",yontem="Nakit",banka="",cek_no="",vade="",aciklama="Kısmi tahsilat",fatura="Faturaya bağlama")
    app.prompt = pay_form
    with patch.object(h.messagebox,"showinfo"),patch.object(h.messagebox,"showerror") as error:
        payment_id = h.HoytasApp.cari_tahsilat(app,(cid,"Test Yapı"))
        error.assert_not_called()
    assert payment_id is not None
    assert customer_snapshot(h,cid,sale=False)[0] == Decimal("450860.00")
    with h.connect() as db:
        assert db.execute("SELECT COUNT(*) FROM hareket WHERE cari_id=? AND tur='Alacak'",(cid,)).fetchone()[0] == 1
        assert db.execute("SELECT SUM(tutar) FROM nakit_kasa WHERE kaynak='Cari Tahsilat'").fetchone()[0] == 100000
    print("Transaction previews, posting and balance regression passed")


def desktop(cid):
    import tkinter as tk
    from hybrid_transaction_forms import show_transaction_form
    from test_v174_window_layout import assert_visible, verify_work_area
    root = tk.Tk()
    root.geometry("1000x700")
    root.tk.call("tk", "scaling", 2.0)
    choice = f"{cid} - Test Yapı"
    fields = [(key,key,kind,options) for key,kind,options in (
        ("cari","combo_search",[h.NO_CUSTOMER_SELECTION,choice]),("tarih","entry",None),
        ("santiye","combo_edit",["Besni"]),("beton_cinsi","combo",["C30"]),("m3","entry",None),
        ("fiyat","entry",None),("pompa_ucreti","entry",None),("mikser_nakliye_ucreti","entry",None),
        ("durum","combo",["Vadeli / Tahsil Edilmedi","Tahsil Edildi"]),("odeme_yontemi","combo",["Nakit","Banka Havalesi / EFT","Çek"]),
        ("banka","entry",None),("cek_no","entry",None),("vade","entry",None),("aciklama","entry",None))]
    errors = []
    def interact_sale():
        win = next(w for w in root.winfo_children() if isinstance(w,tk.Toplevel))
        form = win._transaction_form
        try:
            verify_work_area(win)
            win.state("normal")
            win.geometry("800x500+20+20")
            win.update()
            assert_visible(form.save_button,win)
            assert_visible(form.cancel_button,win)
            form.canvas.yview_moveto(1)
            assert_visible(form.save_button,win)
            assert_visible(form.cancel_button,win)
            form.variables["cari"].set(choice)
            form.refresh_customer()
            form.variables["m3"].set("108")
            form.variables["fiyat"].set("3170")
            assert "342.360,00" in form.values["total"].cget("text")
            assert "550.860,00" in form.values["after"].cget("text")
            form.variables["durum"].set("Tahsil Edildi")
            assert "208.500,00" in form.values["after"].cget("text")
            form.variables["odeme_yontemi"].set("Çek")
            assert form.field_frames["vade"].winfo_manager() == "grid"
            form.variables["durum"].set("Vadeli / Tahsil Edilmedi")
            assert not form.field_frames["vade"].winfo_manager()
            form.widgets["aciklama"].insert("1.0","Temel\nikinci satır")
            form.save()
        except Exception as error:
            errors.append(error)
            form.close()
    try:
        root.after(200,interact_sale)
        result = h.HoytasApp.prompt(root,"Yeni Beton Satışı",fields)
        assert not errors, errors
        assert result["aciklama"] == "Temel\nikinci satır" and result["vade"] == ""
        fields = [(key,key,kind,opts) for key,kind,opts in (
            ("tarih","entry",None),("tutar","entry",None),("yontem","combo",["Nakit","Banka Havalesi / EFT","Çek"]),
            ("fatura","combo",["Faturaya bağlama"]),("banka","entry",None),("cek_no","entry",None),
            ("vade","entry",None),("aciklama","entry",None))]
        def interact_payment():
            win = next(w for w in root.winfo_children() if isinstance(w,tk.Toplevel))
            form = win._transaction_form
            try:
                verify_work_area(win)
                assert form.customer_display.get() == "Test Yapı"
                assert win.grab_current() == win
                win.state("normal")
                win.geometry("800x500+20+20")
                win.update()
                assert_visible(form.save_button,win)
                assert_visible(form.cancel_button,win)
                form.canvas.yview_moveto(1)
                assert_visible(form.save_button,win)
                assert_visible(form.cancel_button,win)
                form.variables["tutar"].set("100000")
                assert "108.500,00" in form.values["after"].cget("text")
                form.full_button.invoke()
                assert "Hesap kapalı" in form.values["after"].cget("text")
                form.variables["yontem"].set("Çek")
                assert form.field_frames["vade"].winfo_manager() == "grid"
                form.variables["yontem"].set("Nakit")
                assert not form.field_frames["vade"].winfo_manager()
                form.close()
            except Exception as error:
                errors.append(error)
                form.close()
        root.after(200,interact_payment)
        result = h.HoytasApp.prompt(root,"Cari Tahsilat - Test Yapı",fields,
                                    {"_cari_id":cid,"_cari_name":"Test Yapı"})
        assert not errors, errors
        assert result is None
    finally:
        root.destroy()


if __name__ == "__main__":
    verify()
