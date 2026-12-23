"""Regression: detailed live debt report, accounting reconciliation and printable exports."""
import tempfile
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch
from openpyxl import load_workbook
from pypdf import PdfReader
import hoytas as h
import sys

def verify():
    assert h.ISOLATED_PROFILE_DIR
    with h.connect() as db:
        def customer(name,kind="Müşteri",tax="",notes=""):
            return db.execute("INSERT INTO cari(tur,unvan,vergi_no,notlar,created_at) VALUES(?,?,?,?,?)",(kind,name,tax,notes,"2026-12-01")).lastrowid
        firm=customer("Hika")
        person=customer("İbrahim Tepedibi")
        unknown=customer("Mavi")
        prepaid=customer("Örnek İnşaat")
        pending=customer("Test Yapı")
        supplier=customer("Tedarikçi Ltd",kind="Tedarikçi")
        def move(cid,direction,category,amount,method=""):
            db.execute("INSERT INTO hareket(tarih,cari_id,tur,kategori,tutar,odeme_yontemi) VALUES('2026-12-01',?,?,?,?,?)",(cid,direction,category,amount,method))
        def sale(cid,kind,qty,price,pump=0,transport=0):
            total=qty*price+pump+transport
            sid=db.execute("""INSERT INTO beton_satis(tarih,cari_id,beton_cinsi,miktar_m3,birim_fiyat,pompa_ucreti,mikser_nakliye_ucreti,toplam,odeme_durumu)
                VALUES('2026-12-01',?,?,?,?,?,?,?,'Vadeli')""",(cid,kind,qty,price,pump,transport,total)).lastrowid
            h.sync_beton_sale_cari_movement(db,sid)
        sale(firm,"C30",10,3000,100,200)
        sale(firm,"C30",1.5,3170)
        sale(firm,"C30",2,3000)
        sale(firm,"C16",2,0)
        move(firm,"Borç","Diğer",75)
        move(firm,"Alacak","Tahsilat",1000,"Nakit")
        move(firm,"Gelir","Tahsilat",1000,"Nakit")
        move(firm,"Alacak","Çek",2000,"Çek")
        move(firm,"Alacak","Fatura Farkı",50,"Nakit")
        db.execute("INSERT INTO cek(yon,cari_id,vade,tutar,durum) VALUES('Alınan',?,'2027-01-01',2000,'Bekliyor')",(firm,))
        move(person,"Borç","Satış",500)
        move(unknown,"Borç","Satış",100)
        sale(prepaid,"C25",1,1000)
        move(prepaid,"Alacak","Tahsilat",2000,"Nakit")
        sale(pending,"C25",3,0)
        move(pending,"Alacak","Tahsilat",500,"Nakit")
        move(supplier,"Borç","Alış",400)
        before=db.execute("SELECT * FROM hareket ORDER BY id").fetchall()
        data=h.detailed_debt_report(db)
        assert db.execute("SELECT * FROM hareket ORDER BY id").fetchall()==before
        assert [r[0] for r in data["Firmalar"]]==[firm,pending]
        assert [r[0] for r in data["Şahıslar"]]==[person]
        assert [r[0] for r in data["Sınıflandırılacak"]]==[unknown]
        r=data["Firmalar"][0]
        assert r[2]==3808000 and r[3]==15.5,r
        assert ("C30",12.0,3000.0,36000.0) in r[4]
        assert ("C30",1.5,3170.0,4755.0) in r[4]
        assert ("C16",2.0,"Fiyat girilmemiş",None) in r[4]
        assert ("Pompa ücreti",None,None,100.0) in r[4]
        assert ("Mikser nakliye",None,None,200.0) in r[4]
        assert ("Tahsilatı bekleyen çek",None,None,2000.0) in r[4]
        assert h.customer_payment_breakdown(db,firm)==(100000,200000,0)
        assert data["Firmalar"][1][2]==0
        db.execute("UPDATE cek SET durum='Tahsil Edildi' WHERE cari_id=?",(firm,))
        assert h.customer_payment_breakdown(db,firm)==(300000,0,0)
        db.execute("UPDATE cari SET notlar='Özel not\n[Borç raporu: Firma]' WHERE id=?",(unknown,))
        move(person,"Alacak","Tahsilat",100,"Banka Havalesi / EFT")
        changed=h.detailed_debt_report(db)
        assert changed["Şahıslar"][0][2]==40000
        assert not changed["Sınıflandırılacak"]
    with tempfile.TemporaryDirectory() as tmp:
        path=Path(tmp)/"report.xlsx"
        wb=h.debt_report_workbook(data, str(Path(tmp)/"no_logo.png"))
        wb.save(path)
        loaded=load_workbook(path)
        assert loaded.sheetnames==["Genel Özet", *h.DEBT_REPORT_GROUPS]
        assert loaded["Genel Özet"]["B10"].value==4
        assert loaded["Genel Özet"]["D10"].value==38680
        assert {r[0] for r in loaded["Genel Özet"].iter_rows(min_row=12, values_only=True)}=={"Hika","İbrahim Tepedibi","Mavi","Test Yapı"}
        assert loaded["Firmalar"]["D4"].value==38080
        assert loaded["Firmalar"].page_setup.fitToHeight==0
        assert all(x.data_type!="f" for row in loaded["Firmalar"] for x in row)
        loaded.close()
        assert wb["Firmalar"].max_row>10
        captured=[]
        fake=SimpleNamespace(_debt_report_snapshot=lambda:data, _preview_then_save_pdf=lambda title, **kw: captured.append((title,kw["rows"])))
        h.HoytasApp._export_detailed_debt_pdf(fake)
        assert "Tüm Cariler" in captured[0][0]
        assert "4 cari" in captured[0][1][1][0]
        assert all(any(row[0]==name for row in captured[0][1]) for name in ("Hika","İbrahim Tepedibi","Mavi","Test Yapı"))
        assert len(h.debt_report_records(data))==4
        pdf=Path(tmp)/"report.pdf"
        rows=[h.DEBT_REPORT_HEADERS]+[tuple("" if x is None else str(x) for x in row) for row in h.debt_report_rows(data["Firmalar"])]
        h.HoytasApp.generate_pdf(SimpleNamespace(),"Güncel Borç Dökümü - Firmalar",str(pdf),display_rows=rows)
        assert "Hika" in " ".join(page.extract_text() for page in PdfReader(pdf).pages)
    return firm

def desktop(firm):
    with patch.object(h.HoytasApp,"_ensure_admin_and_login",lambda app:setattr(app,"current_user",{"username":"Test","role":"Yönetici"})), patch.object(h.HoytasApp,"check_for_updates_silent"):
        app=h.HoytasApp()
    errors=[]
    app.report_callback_exception=lambda *args:errors.append(args)
    try:
        app._open_module(app.debt_report_tab)
        app.refresh_debt_report()
        app.update()
        tree=app.debt_report_tree
        assert any(tree.item(x,"values")[1]=="Hika" for x in tree.get_children())
        tree._search_var.set("Hika")
        assert any(tree.item(x,"values")[1]=="C30" for x in tree.get_children())
        assert not any(tree.item(x,"values")[1]=="Test Yapı" for x in tree.get_children())
        with h.connect() as db:
            db.execute("INSERT INTO hareket(tarih,cari_id,tur,kategori,tutar) VALUES('2026-12-01',?,'Alacak','Tahsilat',80)",(firm,))
        app.refresh_all()
        assert "38.000,00" in app.debt_report_summary.cget("text")
        assert not errors, errors
    finally:
        app.destroy()

if __name__=="__main__":
    firm=verify()
    if "--desktop" in sys.argv:
        desktop(firm)
