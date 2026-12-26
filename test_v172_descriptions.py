"""Regression for readable descriptions, unchanged source records, and long PDF/Excel notes."""
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch
from pypdf import PdfReader
from openpyxl import Workbook, load_workbook
import hoytas as h


def verify():
    assert h.ISOLATED_PROFILE_DIR
    assert h.concrete_note("", price=0) == "Birim fiyat bekliyor"
    assert h.concrete_note("Temel dökümü", invoice="F-1", price=2500) == "Fatura: F-1 · Temel dökümü"
    note = "İlk satır: temel & <kontrol>\n" + "Uzun açıklama için ayrıntılı saha bilgisi. " * 14 + "\nSONNOT"
    with h.connect() as db:
        customer = db.execute("INSERT INTO cari(tur,unvan,created_at) VALUES('Müşteri','Test Cari','2026-12-01')").lastrowid
        site = db.execute("INSERT INTO santiye(ad) VALUES('Örnek Şantiye')").lastrowid
        sale = db.execute("""INSERT INTO beton_satis(tarih,cari_id,santiye_id,beton_cinsi,miktar_m3,birim_fiyat,pompa_ucreti,mikser_nakliye_ucreti,toplam,odeme_durumu,aciklama)
            VALUES('2026-12-02',?,?, 'C30',10,2500,1000,500,26500,'Vadeli',?)""", (customer,site,note)).lastrowid
        h.sync_beton_sale_cari_movement(db,sale)
        before = db.execute("SELECT * FROM hareket WHERE cari_id=?", (customer,)).fetchall()
    output = Path(h.ISOLATED_PROFILE_DIR)
    for report in ("Cari Hesap Ekstresi","Cari Hareket Dökümü","Cari Beton Satış Dökümü","Beton Satış Raporu"):
        path = output / (report + ".pdf")
        h.HoytasApp.generate_pdf(SimpleNamespace(),report,str(path),customer)
        pages = PdfReader(path).pages
        content = " ".join(" ".join(p.extract_text() for p in pages).split())
        assert "SONNOT" in content and "İlk satır: temel & <kontrol>" in content, (report,content)
    longnote = "Uzun açıklama satırı. " * 400 + "TAMAMLANDI"
    path = output / "long.pdf"
    h.HoytasApp.generate_pdf(SimpleNamespace(),"Filtreli İşlem Listesi",str(path),display_rows=[["Tarih","Açıklama","Tutar"],["26.12.2026",longnote,"100"]])
    pages = PdfReader(path).pages
    assert len(pages)>1 and "TAMAMLANDI" in "".join(p.extract_text() for p in pages)
    excel = output / "cari.xlsx"
    with patch.object(h.filedialog,"asksaveasfilename",return_value=str(excel)),patch.object(h.messagebox,"showinfo"),patch.object(h.messagebox,"showerror") as error:
        h.HoytasApp.export_single_cari_excel(SimpleNamespace(_report_filename=lambda *_:"Cari.xlsx"),customer,"Test Cari")
        error.assert_not_called()
    wb = load_workbook(excel)
    sheet = wb["Beton Satışları"]
    assert note in sheet["I2"].value and "Şantiye: Örnek Şantiye" in sheet["I2"].value
    assert "TL/m³" not in sheet["I2"].value and sheet["I2"].alignment.wrap_text
    assert sheet.row_dimensions[2].height > 100
    wb.close()
    wb = Workbook(); sheet = wb.active
    sheet.append(["Açıklama"]); sheet.append(["ilk\nikinci\nüçüncü"])
    h.fit_description_columns(sheet)
    assert sheet.row_dimensions[2].height >= 54 and sheet["A2"].alignment.wrap_text
    with h.connect() as db:
        assert db.execute("SELECT * FROM hareket WHERE cari_id=?", (customer,)).fetchall() == before
        assert db.execute("SELECT aciklama FROM beton_satis WHERE id=?", (sale,)).fetchone()[0] == note
    print("Description PDF/Excel and data preservation tests passed")


if __name__ == "__main__":
    verify()
