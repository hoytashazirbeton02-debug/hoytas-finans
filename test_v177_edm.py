import io, unittest
from reportlab.pdfgen import canvas
from edm_import import parse_pdf, archive, original_pdf, STATUS
from invoice_matching import invoice_quote, customer_invoice_totals

def fixture():
    stream=io.BytesIO()
    pdf=canvas.Canvas(stream, pagesize=(850,900))
    # Text extraction from the sample EDM layout requires line separation; use a synthetic invoice.
    text=pdf.beginText(25,865)
    text.setFont("Helvetica",11)
    text.setLeading(16)
    # Unicode Turkish labels require a font that covers them; use the application's bundled fonts if present.
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    from pathlib import Path
    import os
    candidates=[Path(os.environ.get("WINDIR","C:/Windows"))/"Fonts"/"arial.ttf",
                Path("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf")]
    font=next((p for p in candidates if p.is_file()),None)
    if font is None: raise RuntimeError("Test PDF font missing")
    pdfmetrics.registerFont(TTFont("EDMTest",str(font)))
    text.setFont("EDMTest",11)
    for line in ["HOYTAŞ TEST", "VKN: 1111111111", "SAYIN", "TEST CARİ", "VKN: 2222222222",
      "Fatura No: TST2026000000001", "Fatura Tarihi: 01-12-2026", "Fatura Tipi: TEVKIFAT",
      "ETTN: 00000000-0000-4000-8000-000000000001", "Mal Hizmet Toplam Tutarı 1.000,00 TL",
      "Vergiler Dahil Toplam Tutar 1.200,00 TL", "Ödenecek Tutar 1.120,00 TL",
      "Hesaplanan KDV Tevkifat(%40) 80,00 TL", "Tevkifat Sebebi: 601-Test"]:
        text.textLine(line)
    pdf.drawText(text);pdf.save();return stream.getvalue()

class TestEdm(unittest.TestCase):
    def test_archive(self):
        import tempfile
        import hoytas as h
        from pathlib import Path
        raw=fixture(); data=parse_pdf(raw)
        self.assertEqual(data["net"],"1120.00")
        with tempfile.TemporaryDirectory() as d:
            with h.connect(str(Path(d)/"test.db")) as db:
                cid=db.execute("INSERT INTO cari(tur,unvan,vergi_no,created_at) VALUES('Müşteri','Test','2222222222','2026-12-01')").lastrowid
                other=db.execute("INSERT INTO cari(tur,unvan,vergi_no,created_at) VALUES('Müşteri','Other','3333333333','2026-12-01')").lastrowid
                db.execute("INSERT INTO hareket(tarih,cari_id,tur,kategori,tutar) VALUES('2026-12-01',?,'Borç','Test',1120)",(cid,))
                tables=["cari","hareket","beton_satis","cek","cari_bakiye","fatura_tahsilat"]
                snapshot=lambda: [db.execute("SELECT * FROM "+t).fetchall() for t in tables]
                before=snapshot()
                with self.assertRaises(ValueError): archive(db,other,data,raw)
                fid=archive(db,cid,data,raw)
                self.assertEqual(before,snapshot())
                self.assertEqual(customer_invoice_totals(db,cid),(0,0,0))
                self.assertEqual(original_pdf(db.execute("SELECT belge_bilgileri FROM fatura WHERE id=?",(fid,)).fetchone()[0]),raw)
                self.assertEqual(db.execute("SELECT durum,tahsil_edilecek,miktar_m3 FROM fatura").fetchone(),(STATUS,1120,0))
                with self.assertRaises(ValueError): archive(db,cid,data,raw)
                with self.assertRaises(ValueError): invoice_quote(db,cid,fid)
                self.assertEqual(before,snapshot())

if __name__=="__main__": unittest.main()
