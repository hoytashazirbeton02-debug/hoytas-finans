"""Regression: readable report, current values, independent customer blocks."""
from decimal import Decimal
from pathlib import Path
import tempfile
import unittest
from unittest.mock import patch
import os
from openpyxl import load_workbook
import hoytas as h
from hybrid_debt_report_layout import build_debt_workbook, debt_display_block, HEADER, DARK_TEXT

def groups(*records):
    return {"Firmalar":list(records),"Şahıslar":[],"Sınıflandırılacak":[]}

class DebtLayout(unittest.TestCase):
    def test_fresh_receipt_and_price(self):
        # Use our own DB even when unittest discovery already imported
        # hoytas against a shared profile; keep real data entirely untouched.
        folder = self.enterContext(tempfile.TemporaryDirectory())
        self.enterContext(patch.object(h, "DB_PATH", str(Path(folder) / "debts.db")))
        self.enterContext(patch.dict(os.environ, {"HOYTAS_HYBRID_CAPTURE": "0"}))
        with h.connect() as db:
            cid=db.execute("INSERT INTO cari(tur,unvan,created_at) VALUES('Müşteri','Canlı Test İnşaat','2026-12-01')").lastrowid
            sid=db.execute("""INSERT INTO beton_satis(tarih,cari_id,beton_cinsi,miktar_m3,birim_fiyat,toplam,odeme_durumu)
              VALUES('2026-12-01',?,'C30',10,3000,30000,'Vadeli')""",(cid,)).lastrowid
            h.sync_beton_sale_cari_movement(db,sid)
            pending=db.execute("""INSERT INTO beton_satis(tarih,cari_id,beton_cinsi,miktar_m3,birim_fiyat,toplam,odeme_durumu)
              VALUES('2026-12-01',?,'C25',2,0,0,'Vadeli')""",(cid,)).lastrowid
            h.sync_beton_sale_cari_movement(db,pending)
        first=h.HoytasApp._debt_report_snapshot(None)
        self.assertEqual(first["Firmalar"][0][2],3000000)
        self.assertEqual(build_debt_workbook(first,"missing")["Firmalar"]["D5"].value,2)
        with h.connect() as db:
            db.execute("INSERT INTO hareket(tarih,cari_id,tur,kategori,tutar,odeme_yontemi) VALUES('2026-12-01',?,'Alacak','Tahsilat',5000,'Nakit')",(cid,))
            db.execute("UPDATE beton_satis SET birim_fiyat=3500,toplam=7000 WHERE id=?",(pending,))
            h.sync_beton_sale_cari_movement(db,pending)
        second=h.HoytasApp._debt_report_snapshot(None)
        self.assertEqual(second["Firmalar"][0][2],3200000)
        self.assertEqual(first["Firmalar"][0][2],3000000)
        with tempfile.TemporaryDirectory() as d:
            dst=Path(d)/"new.xlsx"
            build_debt_workbook(second,str(Path(__file__).with_name("hoytas_logo.png"))).save(dst)
            wb=load_workbook(dst)
            sheet=wb["Firmalar"]
            self.assertEqual(sheet["D4"].value,32000)
            self.assertEqual(sheet["D5"].value,0)
            self.assertEqual(wb.sheetnames,["Genel Özet","Firmalar","Şahıslar","Sınıflandırılacak"])
            self.assertEqual(wb["Genel Özet"]["B10"].value,1)
            self.assertEqual(wb["Genel Özet"]["D10"].value,32000)
            self.assertTrue(any(r[0]=="C25" and r[2]==3500 and r[3]==7000 for r in sheet.values))
            self.assertTrue(any(r[0]=="Kalan borç" and r[3]==32000 for r in sheet.values))
            self.assertFalse(any(r[2]=="Fiyat girilmemiş" for r in sheet.values))
            self.assertTrue(sheet.sheet_properties.pageSetUpPr.fitToPage)
            self.assertEqual(sheet.page_setup.orientation,"landscape")
            self.assertEqual(sheet.page_setup.fitToWidth,1)
            self.assertEqual(sheet.page_setup.fitToHeight,0)
            self.assertEqual(wb.active.title,"Firmalar")
            self.assertEqual(wb["Sınıflandırılacak"].sheet_state,"hidden")
            self.assertEqual(str(wb["Genel Özet"].print_area),"\'Genel Özet\'!$A$1:$D$10")
            self.assertEqual(len(sheet.row_breaks.brk),0)
            self.assertTrue(sheet.print_title_rows)
            wb.close()

    def test_compact_blocks_and_print_fit(self):
        def rec(i, n=3):
            name=f"Firma {i}"
            rows=[(name,None,None,None)]+[("C30",1,100+j,100+j) for j in range(n)]
            rows += [("Toplam beton",n,None,None),("Toplam borç",None,None,500),
                     ("Alınan ödeme / mahsup",None,None,100),
                     ("Tahsil edilen (nakit/banka/tahsil çek)",None,None,0),
                     ("Tahsilatı bekleyen çek",None,None,0),
                     ("Kalan borç",None,None,400)]
            return i,name,40000,Decimal(n),rows
        recordlist=[rec(i) for i in range(1,22)]
        sheet=build_debt_workbook(groups(*recordlist),"missing")["Firmalar"]
        names=[r for r in range(1,sheet.max_row+1) if str(sheet.cell(r,1).value or "").startswith("Firma ")]
        for r in names:
            cell=sheet.cell(r,1)
            self.assertEqual(cell.fill.fgColor.rgb[-6:], HEADER)
            self.assertEqual(cell.font.color.rgb[-6:], DARK_TEXT)
            self.assertTrue(cell.font.bold)
        self.assertEqual(len(names),len(recordlist))
        for r in names:
            self.assertEqual(sheet.cell(r+1,1).value,"Beton cinsi / İşlem")
        self.assertFalse(sheet.row_breaks.brk)
        self.assertTrue(sheet.sheet_properties.pageSetUpPr.fitToPage)
        self.assertEqual(sheet.page_setup.fitToWidth,1)
        self.assertEqual(sheet.page_setup.orientation,"landscape")
        self.assertEqual([sheet.column_dimensions[c].width for c in "ABCD"],[48,12,22,24])
        self.assertTrue(all(sheet.row_dimensions[r].height <= 19 for r in names))
        long=build_debt_workbook(groups(rec(99,90)),"missing")["Firmalar"]
        self.assertFalse(long.row_breaks.brk)
        self.assertEqual(long.page_setup.fitToHeight,0)
        self.assertEqual(sum(1 for r in long.values if r[0]=="C30"),90)
        # Potential unpriced credit is not treated as a positive debt.
        p=(700,"Fiyat Bekliyor",0,Decimal(2),[("Fiyat Bekliyor",None,None,None),
           ("C30",2,"Fiyat girilmemiş",None),("Fiyat bekleyen beton",2,None,None),
           ("Kalan borç",None,None,0),("Fazla Ödeme Bakiyesi",None,None,1000)])
        styled=list(debt_display_block(p))
        self.assertIn(("warning",("Kalan borç",None,None,"Fiyat bekliyor")),styled)
        self.assertIn(("warning",("Fazla ödeme (fiyat öncesi)",None,None,1000)),styled)

if __name__=="__main__":
    unittest.main()
