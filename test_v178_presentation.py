"""Presentation regressions: calculated preview, immutable data, and readable exports."""
import tempfile
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch
import unittest
import sys

import hoytas as h
from hybrid_invoice_form import invoice_preview, InvoiceForm
from hybrid_report_style import report_sheet,document_summary
from invoice_matching import WITHHOLDING_LABELS
from pypdf import PdfReader
from openpyxl import Workbook, load_workbook
from test_v177_edm import fixture
from edm_import import parse_pdf,archive

def fields():
    return [
        ("cari","Cari","combo_search",["1 - Test","2 - İkinci"]),
        ("tarih","Tarih","entry",None),("belge","Belge","entry",None),
        ("aciklama","Açıklama","entry",None),("miktar","m³","entry",None),
        ("fiyat","Fiyat","entry",None),("kdv","KDV","combo",["20","10","1","0"]),
        ("tur","Tür","combo",["Normal","Tevkifatlı"]),
        ("kod","Kod","withholding_code",list(WITHHOLDING_LABELS))]

class ReportTest(unittest.TestCase):
    def test_preview_matches_accounting(self):
        code=next(k for k in WITHHOLDING_LABELS if k.startswith("601 "))
        data=dict(kdv="20",tur="Tevkifatlı",kod=code,miktar="1.777,6",fiyat="190")
        self.assertEqual(invoice_preview(data,(),h.parse_amount),(33774400,6754880,40529280,2701952,37827328))
        self.assertEqual(invoice_preview(dict(data,tur="Normal"),(),h.parse_amount)[-1],40529280)
        self.assertEqual(invoice_preview(data,[{"tutar_kurus":100000}],h.parse_amount)[-1],112000)
    def test_excel_style_and_archive(self):
        wb=Workbook(); ws=wb.active
        ws.append(["Cari","Tutar (TL)","Açıklama"])
        ws.append(["Test",12345.67,"Uzun açıklama "*20])
        ws.append(["GENEL TOPLAM",12345.67,None])
        ws.column_dimensions["C"].width=48; ws.auto_filter.ref="A1:C3"
        report_sheet(ws)
        self.assertEqual(ws["B2"].value,12345.67)
        self.assertEqual(ws["B2"].number_format,"#,##0.00")
        self.assertEqual(ws.print_title_rows,"$1:$1")
        self.assertEqual(ws.auto_filter.ref,"A1:C2")
        self.assertGreater(ws.row_dimensions[2].height,45)
        self.assertTrue(ws["A3"].font.bold)
        self.assertNotIn("SECRET",document_summary('{"edm":{"ettn":"TEST","pdf":"SECRET"}}'))
    def test_generated_pdf_and_excel(self):
        with tempfile.TemporaryDirectory() as folder:
            folder=Path(folder)
            with patch.object(h,"DB_PATH",str(folder/"tmp.db")):
                with h.connect() as db:
                    cid=db.execute("INSERT INTO cari(tur,unvan,vergi_no,created_at) VALUES('Müşteri','Deneme Beton','2222222222','2026-12-01')").lastrowid
                    db.execute("INSERT INTO hareket(tarih,cari_id,tur,kategori,aciklama,tutar) VALUES('2026-12-01',?,'Borç','Satış','Uzun açıklama: şantiye teslimi',1120)",(cid,))
                    raw=fixture(); archive(db,cid,parse_pdf(raw),raw)
                    fid=db.execute("INSERT INTO fatura(tarih,cari_id,belge_no,aciklama,miktar_m3,birim_fiyat,ara_toplam,kdv_tutar,genel_toplam,tahsil_edilecek) VALUES('2026-12-01',?,'TEST-TASLAK','Beton şantiye teslimi',10,100,1000,200,1200,1200)",(cid,)).lastrowid
                    tables=["cari","hareket","fatura","beton_satis","cek","cari_bakiye"]
                    before={t:db.execute("SELECT * FROM "+t).fetchall() for t in tables}
                app=SimpleNamespace()
                for name,record,expected in [("Cari Hesap Ekstresi",cid,"1.120,00"),("Fatura Taslağı PDF",fid,"1.200,00"),("Çek Listesi",None,"TOPLAM"),("Beton Satışları Dökümü",None,"GENEL TOPLAM")]:
                    pdf=folder/"report.pdf"; h.HoytasApp.generate_pdf(app,name,str(pdf),record)
                    text=" ".join(page.extract_text() for page in PdfReader(pdf).pages)
                    self.assertIn(expected,text)
                xlsx=folder/"report.xlsx"
                with patch.object(h.filedialog,"asksaveasfilename",return_value=str(xlsx)),patch.object(h.messagebox,"showinfo"),patch.object(h.messagebox,"showerror") as err:
                    h.HoytasApp.export_excel(app)
                    err.assert_not_called()
                wb=load_workbook(xlsx)
                self.assertEqual(wb["Fatura Taslakları"].freeze_panes,"A9")
                self.assertTrue(any("EDM arşiv" in str(cell.value) for row in wb["Fatura Taslakları"] for cell in row))
                self.assertFalse(any("JVBER" in str(cell.value) for row in wb["Fatura Taslakları"] for cell in row))
                wb.close()
                with h.connect() as db:
                    self.assertEqual(before,{t:db.execute("SELECT * FROM "+t).fetchall() for t in tables})

def desktop():
    import tkinter as tk
    root=tk.Tk()
    root.geometry("1024x700")
    form=InvoiceForm(root,"Yeni Satış Faturası Taslağı",fields(),{},h)
    root.update()
    assert form.save_button.winfo_viewable() and form.cancel_button.winfo_viewable()
    assert form.get("cari")==""
    form.variables["cari"].set("1 - Test")
    form.variables["belge"].set("TEST")
    form.variables["miktar"].set("30,5")
    form.variables["fiyat"].set("1000")
    root.update()
    assert form.values["net"].cget("text")=="36.600,00 TL"
    form.variables["tur"].set("Tevkifatlı")
    form.variables["kod"].set(next(k for k in WITHHOLDING_LABELS if k.startswith("601 ")))
    root.update()
    assert form.values["net"].cget("text")=="34.160,00 TL"
    assert form.field_frames["kod"].winfo_viewable()
    form.save()
    assert form.result["belge"]=="TEST"
    root.destroy()

if __name__=="__main__":
    if "--desktop" in sys.argv: desktop()
    else: unittest.main()
