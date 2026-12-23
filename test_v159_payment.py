"""Regression for excess payments, payment methods and unambiguous cheque details."""
from decimal import Decimal
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch
from openpyxl import load_workbook
from pypdf import PdfReader
import hoytas as h

def verify():
    assert h.ISOLATED_PROFILE_DIR
    with h.connect() as db:
        cid = db.execute("INSERT INTO cari(tur,unvan,created_at) VALUES('Müşteri','Test Firma','2026-12-23')").lastrowid
        db.executemany("INSERT INTO hareket(tarih,cari_id,tur,kategori,tutar,odeme_yontemi,aciklama) VALUES(?,?,?,?,?,?,?)",
            [('2026-10-01',cid,'Borç','Satış',181100,'Vadeli','Satış'),
             ('2026-10-27',cid,'Alacak','Tahsilat',500000,'Çek','Test çek'),
             ('2026-11-15',cid,'Borç','Satış',27200,'Vadeli','Satış')])
        db.execute("INSERT INTO cek(yon,cari_id,tutar,durum,vade,cek_no,banka,notlar) VALUES('Alınan',?,500000,'Bekliyor','2027-01-01','T-001','Test Banka','Test çek')",(cid,))
        before=db.execute("SELECT * FROM hareket ORDER BY id").fetchall()
        assert db.execute("SELECT toplam_borc,toplam_alacak,bakiye FROM cari_bakiye WHERE cari_id=?",(cid,)).fetchone()==(208300,500000,-291700)
        assert h.cari_balance_label(Decimal('-291700')) == "291.700,00 (Fazla Ödeme)"
        assert h.customer_payment_breakdown(db,cid)==(0,50000000,0)
        assert 'T-001' in h.cheque_detail_for_movement(db,cid,'Alacak','Test çek','Çek',500000)
        assert 'doğrulanamadı' in h.cheque_detail_for_movement(db,cid,'Alacak','Unknown','Çek',500000)
    out=Path(h.ISOLATED_PROFILE_DIR)
    for report in ('Cari Hesap Ekstresi','Cari Hareket Dökümü'):
        path=out/(report+'.pdf')
        h.HoytasApp.generate_pdf(SimpleNamespace(),report,str(path),cid)
        text=' '.join(' '.join(p.extract_text() for p in PdfReader(path).pages).split())
        assert '291.700,00' in text and 'Fazla Ödeme' in text and 'T-001' in text and 'Bekliyor' in text, text
    path=out/'test.xlsx'
    with patch.object(h.filedialog,'asksaveasfilename',return_value=str(path)),patch.object(h.messagebox,'showinfo'),patch.object(h.messagebox,'showerror') as err:
        h.HoytasApp.export_single_cari_excel(SimpleNamespace(_report_filename=lambda *_:'test.xlsx'),cid,'Test Firma')
        err.assert_not_called()
    wb=load_workbook(path)
    summary={r[0]:r[1] for r in wb['Cari Özeti'].values if len(r)>1}
    assert summary['Kalan Borç (TL)']==0 and summary['Fazla Ödeme Bakiyesi (TL)']==291700
    assert summary['Tahsilatı Bekleyen Çek (TL)']==500000 and summary['Tahsil Edilen (TL)']==0
    assert 'T-001' in wb['Cari Hareketleri']['D3'].value
    wb.close()
    with h.connect() as db:
        assert db.execute("SELECT * FROM hareket ORDER BY id").fetchall()==before
        db.execute("UPDATE cek SET durum='Tahsil Edildi' WHERE cari_id=?",(cid,))
        assert h.customer_payment_breakdown(db,cid)==(50000000,0,0)

if __name__=='__main__':
    verify()
