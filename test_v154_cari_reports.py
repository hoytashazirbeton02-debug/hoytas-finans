"""Regression: customer balances and readable exports without changing stored records."""
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch
from decimal import Decimal
from pypdf import PdfReader
from openpyxl import load_workbook
import hoytas as h

def verify():
    assert h.ISOLATED_PROFILE_DIR
    with h.connect() as db:
        customer = db.execute("INSERT INTO cari(tur,unvan,created_at) VALUES('Müşteri','Örnek Yapı ve İnşaat','2026-12-01')").lastrowid
        site = db.execute("INSERT INTO santiye(ad) VALUES('Merkez Şantiyesi')").lastrowid
        sale = db.execute("""INSERT INTO beton_satis(tarih,cari_id,santiye_id,beton_cinsi,miktar_m3,birim_fiyat,pompa_ucreti,mikser_nakliye_ucreti,toplam,odeme_durumu,aciklama)
        VALUES('2026-12-02',?,?, 'C30',30.5,3000,1500,500,93500,'Vadeli','Temel beton dökümü')""",(customer,site)).lastrowid
        db.execute("INSERT INTO hareket(tarih,tur,kategori,cari_id,tutar,aciklama,odeme_yontemi) VALUES('2026-12-01','Alacak','Tahsilat',?,10000,'Ön ödeme','Banka')",(customer,))
        h.sync_beton_sale_cari_movement(db,sale)
        for i in range(35):
            db.execute("INSERT INTO hareket(tarih,tur,kategori,cari_id,tutar,aciklama,odeme_yontemi) VALUES('2026-12-03','Alacak','Tahsilat',?,100,'Kısmi ödeme - açıklaması uzun olan örnek işlem','Nakit')",(customer,))
        db.execute("INSERT INTO hareket(tarih,tur,kategori,cari_id,tutar,aciklama) VALUES('2026-12-04','Borç','Diğer',?,75,'=1+1')",(customer,))
        before=db.execute("SELECT toplam_borc,toplam_alacak,bakiye FROM cari_bakiye WHERE cari_id=?",(customer,)).fetchone()
        movements_before = db.execute("SELECT * FROM hareket WHERE cari_id=? ORDER BY id",(customer,)).fetchall()
    assert before==(93575,13500,80075),before
    out=Path(h.ISOLATED_PROFILE_DIR)
    for title in ("Cari Hesap Ekstresi","Cari Hareket Dökümü","Açık Borç Listesi"):
        path=out/(title+".pdf")
        h.HoytasApp.generate_pdf(SimpleNamespace(),title,str(path),customer)
        reader=PdfReader(path)
        page_text=[page.extract_text() for page in reader.pages]
        text=" ".join(" ".join(page_text).split())
        assert "80.075,00" in text, text
        assert all("Sayfa "+str(i+1) in page for i,page in enumerate(page_text))
        if title!="Açık Borç Listesi":
            assert all(word in text for word in ("C30","30,5 m³","Merkez Şantiyesi","Pompa","Mikser nakliye","Fiş No","Banka")),text
            assert len(reader.pages)>1
    excel=out/"cari.xlsx"
    with patch.object(h.filedialog,"asksaveasfilename",return_value=str(excel)),patch.object(h.messagebox,"showinfo"),patch.object(h.messagebox,"showerror") as error:
        h.HoytasApp.export_single_cari_excel(SimpleNamespace(_report_filename=lambda *_: "Cari.xlsx"), customer, "Örnek Yapı")
        error.assert_not_called()
    wb=load_workbook(excel)
    sh=wb["Cari Hareketleri"]
    assert sh.cell(sh.max_row,8).value==80075
    assert sh["H2"].value==-10000
    assert "(Fazla Ödeme)" in sh["H2"].number_format
    assert "Merkez Şantiyesi" in sh["D3"].value and "Mikser nakliye" in sh["D3"].value
    assert sh.cell(sh.max_row-1,4).data_type=="s"
    assert sh.auto_filter.ref==f"A1:H{sh.max_row-1}"
    wb.close()
    with h.connect() as db:
        assert db.execute("SELECT toplam_borc,toplam_alacak,bakiye FROM cari_bakiye WHERE cari_id=?",(customer,)).fetchone()==before
        assert db.execute("SELECT * FROM hareket WHERE cari_id=? ORDER BY id",(customer,)).fetchall()==movements_before
    assert h.cari_balance_label(Decimal("-1200.50"),short=True)=="1.200,50 (Fazla Ödeme)"
    assert h.cari_balance_label(Decimal("0"))=="0,00 (Hesap Kapalı)"

if __name__=="__main__":
    verify()
