"""Approved statement design: real widgets, real linked documents, no fake account code."""
from unittest.mock import patch
import hoytas as h


def descendants(widget):
    for child in widget.winfo_children():
        yield child
        yield from descendants(child)


def verify():
    assert h.ISOLATED_PROFILE_DIR
    with h.connect() as db:
        cid=db.execute("INSERT INTO cari(tur,unvan,telefon,created_at) VALUES('Müşteri','Örnek Yapı Ltd. Şti.','0500 000 00 00','2026-12-01')").lastrowid
        sale=db.execute("INSERT INTO hareket(tarih,cari_id,tur,kategori,aciklama,tutar) VALUES('2026-12-01',?,'Borç','Satış','Beton satışı',250)",(cid,)).lastrowid
        pay=db.execute("INSERT INTO hareket(tarih,cari_id,tur,kategori,aciklama,tutar,odeme_yontemi) VALUES('2026-12-02',?,'Alacak','Tahsilat','Beton satış tahsilat #1069 (Excel)',100,'Banka')",(cid,)).lastrowid
        chk=db.execute("INSERT INTO cek(yon,cari_id,cek_no,vade,tutar,durum) VALUES('Alınan',?,'TEST-0007','2026-12-31',50,'Portföyde')",(cid,)).lastrowid
        db.execute("INSERT INTO hareket(tarih,cari_id,tur,kategori,aciklama,tutar,odeme_yontemi) VALUES('2026-12-03',?,'Alacak','Çek',?,50,'Çek')",(cid,h.cheque_movement_description(chk,'Alınan','TEST-0007','')))
    with patch.object(h.HoytasApp,"_ensure_admin_and_login",lambda app:setattr(app,"current_user",{"username":"Test","role":"Yönetici"})), patch.object(h.HoytasApp,"check_for_updates_silent"):
        app=h.HoytasApp()
    errors=[]
    app.report_callback_exception=lambda *args:errors.append(args)
    try:
        app.update();app.state("normal");app.update()
        app.tk.call("tk","scaling",96/72);app.maxsize(2000,1200);app.geometry("1440x900+0+0");app.update()
        app.show_cari_hareketleri((cid,"Örnek Yapı Ltd. Şti."));app.update()
        card=app.cari_card_page
        def widgets(): return list(descendants(card))
        def notebook(): return next(w for w in widgets() if isinstance(w,h.ttk.Notebook))
        def active_tree(): return next(w for w in descendants(card.nametowidget(notebook().select())) if isinstance(w,h.ttk.Treeview))
        labels=[w.cget("text") for w in widgets() if isinstance(w,(h.ttk.Label,h.tk.Label))]
        assert "Cari Bilgileri" in labels and "Örnek Yapı Ltd. Şti." in labels and "100,00 TL" in labels
        assert not any("BRN" in label for label in labels)
        nb=notebook()
        assert [nb.tab(t,"text") for t in nb.tabs()]==["Tüm Hareketler (3)","Beton Satışları (0)","Tahsilatlar (2)","Çekler (1)","Faturalar (0)"]
        tree=active_tree()
        assert tuple(tree["displaycolumns"])==("tarih","id","islem","belge","aciklama","borc","alacak","bakiye")
        rows={int(tree.set(item,"id")):item for item in tree.get_children()}
        assert tree.set(rows[sale],"belge")=="—"
        assert "Beton satışı tahsilatı (Satış No: 1069)" in tree.set(rows[pay],"aciklama")
        assert any(tree.set(i,"belge")=="TEST-0007" for i in tree.get_children())
        for text in ("PDF Al","Excel Al","Yazdır"):
            button=next(w for w in widgets() if isinstance(w,h.ttk.Button) and w.cget("text")==text)
            assert button.winfo_ismapped()
        with patch.object(app,"export_single_cari_pdf") as pdf:
            next(w for w in widgets() if isinstance(w,h.ttk.Button) and w.cget("text")=="PDF Al").invoke()
            pdf.assert_called_once_with(cid)
            pdf.reset_mock()
            next(w for w in widgets() if isinstance(w,h.ttk.Button) and w.cget("text")=="Yazdır").invoke()
            pdf.assert_called_once_with(cid,print_dialog=True)
        with patch.object(app,"export_single_cari_excel") as excel:
            next(w for w in widgets() if isinstance(w,h.ttk.Button) and w.cget("text")=="Excel Al").invoke()
            excel.assert_called_once_with(cid,"Örnek Yapı Ltd. Şti.",preview=True)
        nb.select(2);app.update();assert len(active_tree().get_children())==2
        app._refresh_from_button();app.update()
        assert notebook().tab(notebook().select(),"text")=="Tahsilatlar (2)"
        nb=notebook();nb.select(3);app.update();assert len(active_tree().get_children())==1
        nb.select(4);app.update();assert not active_tree().get_children()
        nb.select(0);app.geometry("1080x720");app.update()
        assert active_tree().winfo_ismapped(), (app.geometry(),card.winfo_height(),notebook().winfo_height(),active_tree().winfo_height(),errors)
        assert not errors,errors
        with h.connect() as db:
            assert db.execute("SELECT bakiye FROM cari_bakiye WHERE cari_id=?",(cid,)).fetchone()==(100,)
    finally:
        app.destroy()

if __name__=="__main__":
    verify()
