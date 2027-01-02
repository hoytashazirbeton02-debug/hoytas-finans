import tempfile
import unittest
from pathlib import Path
from datetime import date
import hoytas as h
import hybrid_management as m
from hybrid_cheque_bordro import verify_legacy_bordro, transition

class ManagementTests(unittest.TestCase):
    def setUp(self):
        tmp=tempfile.TemporaryDirectory();self.addCleanup(tmp.cleanup)
        self.path=str(Path(tmp.name)/"test.db")
        with self.db() as db:
            db.execute("INSERT INTO cari(id,tur,unvan,created_at) VALUES(1,'Müşteri','Örnek','2026-12-01')")
            db.execute("INSERT INTO cari(id,tur,unvan,created_at) VALUES(2,'Müşteri','Diğer','2026-12-01')")
            db.execute("INSERT INTO cari(id,tur,unvan,created_at) VALUES(3,'Tedarikçi','Tedarikçi','2026-12-01')")
            for sid,cid,day,qty,price,fee in ((1,1,"2026-12-01",10.5,0,100),(2,1,"2027-01-01",12,0,0),(3,1,"2026-12-02",1,1000,0),(4,2,"2026-12-01",5,0,0),(5,1,"2026-12-05",3,0,0)):
                db.execute("""INSERT INTO beton_satis(id,cari_id,tarih,miktar_m3,birim_fiyat,pompa_ucreti,toplam,odeme_durumu,beton_cinsi)
                    VALUES(?,?,?,?,?,?,?,'Vadeli','C30')""",(sid,cid,day,qty,price,fee,qty*price+fee))
                h.sync_beton_sale_cari_movement(db,sid)
    def db(self):return h.connect(self.path)
    def quote(self):
        with self.db() as db:return m.pending_sales(db,1)
    def price(self,rows,prices):
        with self.db() as db:
            db.execute("BEGIN IMMEDIATE")
            return m.save_prices(db,h,1,rows,prices)
    def test_individual_prices_partial_save_and_ledger(self):
        self.assertEqual([r[0] for r in self.quote()],[1,5,2])
        result=self.price(self.quote(),{1:"2.800,00",2:"3100"})
        self.assertEqual(result,(2,6670000))
        with self.db() as db:
            self.assertEqual(db.execute("SELECT id,birim_fiyat,toplam FROM beton_satis ORDER BY id").fetchall(),
                [(1,2800,29500),(2,3100,37200),(3,1000,1000),(4,0,0),(5,0,0)])
            self.assertEqual(db.execute("SELECT bakiye FROM cari_bakiye WHERE cari_id=1").fetchone(),(67700,))
            self.assertEqual(db.execute("SELECT COUNT(*) FROM hareket").fetchone(),(5,))
            self.assertEqual(sum(r[2] for group in h.detailed_debt_report(db).values() for r in group),6770000)
    def test_stale_and_invalid_atomic(self):
        quote=self.quote()
        with self.assertRaises(ValueError):self.price(quote,{1:"100",2:"-10"})
        with self.db() as db:self.assertEqual(db.execute("SELECT SUM(birim_fiyat) FROM beton_satis").fetchone(),(1000,))
        self.price(quote,{2:"3100"})
        with self.assertRaises(ValueError):self.price(quote,{1:"100",2:"3100"})
        with self.db() as db:self.assertEqual(db.execute("SELECT birim_fiyat FROM beton_satis WHERE id=1").fetchone(),(0,))
    def test_mismatched_and_invoiced_excluded(self):
        rows=self.quote()
        with self.db() as db:
            db.execute("UPDATE hareket SET tutar=42 WHERE aciklama LIKE '%[SATIŞ:1]'")
        with self.assertRaises(ValueError):self.price(rows,{1:"100",2:"200"})
        with self.db() as db:self.assertEqual(db.execute("SELECT birim_fiyat FROM beton_satis WHERE id=2").fetchone(),(0,))
    def test_summary_separates_customer_checks_cash_and_bank(self):
        with self.db() as db:
            for yon,amount,state in (("Alınan",500,"Portföyde"),("Verilen",100,"Bekliyor"),("Alınan",700,"Tahsil Edildi")):
                db.execute("INSERT INTO cek(yon,vade,tutar,durum) VALUES(?,'2027-02-01',?,?)",(yon,amount,state))
            db.execute("INSERT INTO hareket(tarih,cari_id,tur,kategori,tutar,odeme_yontemi) VALUES('2027-01-01',1,'Alacak','Tahsilat',100,'Nakit')")
            db.execute("INSERT INTO hareket(tarih,cari_id,tur,kategori,tutar,odeme_yontemi) VALUES('2027-01-01',3,'Borç','Ödeme',900,'Nakit')")
            db.execute("INSERT INTO nakit_kasa(tarih,yon,kaynak,tutar) VALUES('2027-01-01','Para Girişi','Test',100)")
            db.execute("INSERT INTO banka_hareket(tarih,banka,yon,tutar) VALUES('2027-01-01','Test','Para Çıkışı',200)")
            data=m.summary(db,date(2027,1,2),"2027-01-01","2027-12-31")
            self.assertEqual((data["received"],data["issued"],data["cash"],data["bank"],data["month_m3"],data["debt"],data["cash_receipt"]),(500,100,100,-200,12,1000,100))
    def test_legacy_exact_transition_and_retry(self):
        with self.db() as db:
            db.execute("INSERT INTO cek(id,yon,cari_id,banka,cek_no,vade,tutar,durum,notlar) VALUES(1,'Alınan',1,'Ziraat','A','2027-02-01',100,'Bekliyor','Eski')")
            db.execute("INSERT INTO hareket(tarih,cari_id,tur,kategori,aciklama,tutar,odeme_yontemi) VALUES('2026-12-01',1,'Alacak','Çek','Alınan çek #A - Ziraat',100,'Çek')")
        with self.db() as db:
            db.execute("BEGIN IMMEDIATE")
            verify_legacy_bordro(db,1)
            self.assertEqual(db.execute("SELECT bakiye FROM cari_bakiye WHERE cari_id=1").fetchone(),(1000,))
        with self.db() as db:
            db.execute("BEGIN IMMEDIATE");transition(db,1,"Bekliyor","Karşılıksız","2027-02-01")
        with self.assertRaises(ValueError):
            with self.db() as db:
                db.execute("BEGIN IMMEDIATE");transition(db,1,"Bekliyor","Karşılıksız","2027-02-01")
        with self.db() as db:self.assertEqual(db.execute("SELECT bakiye FROM cari_bakiye WHERE cari_id=1").fetchone(),(1100,))
    def test_legacy_unverifiable_no_mutation(self):
        with self.db() as db:
            db.execute("INSERT INTO cek(id,yon,cari_id,banka,cek_no,vade,tutar,durum,notlar) VALUES(1,'Alınan',1,'Ziraat','A','2027-02-01',100,'Bekliyor','Eski')")
        with self.assertRaises(ValueError):
            with self.db() as db:
                db.execute("BEGIN IMMEDIATE");verify_legacy_bordro(db,1)
        with self.db() as db:self.assertEqual(db.execute("SELECT notlar FROM cek WHERE id=1").fetchone(),("Eski",))
    def test_tracking_preserves_notes_and_conflict(self):
        old="Müşteri notu\n[Borç raporu: Firma]"
        with self.db() as db:
            db.execute("UPDATE cari SET notlar=? WHERE id=1",(old,))
            m.save_tracking(db,h,1,old,{"takip_vade":"2027-01-03","takip_not":"Ödeme sözü","C30":"2.800,50"})
        with self.db() as db:
            notes=db.execute("SELECT notlar FROM cari WHERE id=1").fetchone()[0]
            self.assertIn(old,notes)
            self.assertEqual(m.tracking_data(notes)["prices"]["C30"],"2800.5")
            self.assertEqual(m.reminders(db,date(2027,1,2))[0][0:4],(1,"Örnek","2027-01-03","Ödeme sözü"))
            with self.assertRaises(ValueError):m.save_tracking(db,h,1,old,{})
    def test_replica_pricing_single_batch_and_conflict(self):
        from unittest.mock import patch
        import os,sqlite3
        from contextlib import closing
        from hybrid_audit_bridge import pending_batches
        from hybrid_inbound import apply_batch,ReplicaConflict
        other=self.path+".other"
        stale=self.path+".stale"
        with closing(sqlite3.connect(self.path)) as src:
            for target in (other,stale):
                with closing(sqlite3.connect(target)) as dest:src.backup(dest)
        with patch.dict(os.environ,{"HOYTAS_HYBRID_CAPTURE":"1"}):
            rows=self.quote()
            self.price(rows,{1:"2800",2:"3100"})
            with self.db() as db:
                batches=pending_batches(db)
                self.assertEqual(len(batches),1)
                self.assertEqual(len(batches[0][1]),4)
            connect=lambda: h.connect(other)
            with connect():pass
            self.assertEqual(apply_batch(connect,*batches[0]),"applied")
            self.assertEqual(apply_batch(connect,*batches[0]),"duplicate")
            with connect() as db:self.assertEqual(db.execute("SELECT bakiye FROM cari_bakiye WHERE cari_id=1").fetchone(),(67700,))
            bad=lambda:h.connect(stale)
            with bad() as db:db.execute("UPDATE beton_satis SET birim_fiyat=2900 WHERE id=2")
            with self.assertRaises(ReplicaConflict):apply_batch(bad,*batches[0])
            with bad() as db:self.assertEqual(db.execute("SELECT birim_fiyat FROM beton_satis WHERE id=1").fetchone(),(0,))

    def test_pricing_desktop(self):
        from unittest.mock import patch
        import tkinter as tk
        from tkinter import ttk
        from types import SimpleNamespace
        try:root=tk.Tk()
        except tk.TclError:self.skipTest("Desktop display required")
        self.addCleanup(root.destroy)
        root.withdraw()
        root._refresh_selected_module=lambda:None
        root.tabs=SimpleNamespace(select=lambda:"other")
        root.cari_card_page="card"
        errors=[]
        def drive():
            try:
                win=next(w for w in root.winfo_children() if isinstance(w,tk.Toplevel))
                def children(widget):
                    for child in widget.winfo_children():
                        yield child
                        yield from children(child)
                items=list(children(win))
                fields=[w for w in items if isinstance(w,ttk.Entry)]
                self.assertEqual(len(fields),3)
                fields[0].insert(0,"2800");fields[2].insert(0,"3100")
                next(w for w in items if isinstance(w,ttk.Button) and w.cget("text")=="Fiyatları Kaydet").invoke()
            except Exception as e:
                errors.append(e)
                for w in root.winfo_children():
                    if isinstance(w,tk.Toplevel):w.destroy()
        original=h.connect
        with patch.object(h,"connect",lambda:original(self.path)),patch.object(h.messagebox,"askyesno",return_value=True),patch.object(h.messagebox,"showinfo"),patch.object(h.messagebox,"showerror",side_effect=lambda *a,**k:errors.append(a)):
            root.after(300,drive)
            root.after(5000,lambda:[w.destroy() for w in root.winfo_children() if isinstance(w,tk.Toplevel)])
            m.show_pricing(root,h,(1,"Örnek"))
        self.assertFalse(errors,errors)
        with self.db() as db:self.assertEqual(db.execute("SELECT bakiye FROM cari_bakiye WHERE cari_id=1").fetchone(),(67700,))

    def test_history_and_calendar_status(self):
        with self.db() as db:
            db.execute("INSERT INTO cek(id,yon,vade,tutar,durum) VALUES(1,'Alınan','2027-01-01',100,'Bekliyor')")
            db.execute("UPDATE cek SET durum='Tahsilde' WHERE id=1")
            rows=m.cheque_history_rows(db,h,1)
            self.assertEqual(len(rows),2)
            self.assertIn("Bekliyor → Tahsilde",rows[-1][-1])
    def test_reconciliation_rows(self):
        with self.db() as db:
            rows=dict(m.reconciliation_rows(db,h,(1,"Örnek"),"2026-12-31"))
            self.assertEqual(rows["Toplam borç"],"1.100,00 TL")
            from types import SimpleNamespace
            from pypdf import PdfReader
            path=self.path+".pdf"
            pdf_rows=m.reconciliation_rows(db,h,(1,"Örnek"),"2026-12-31")
        h.HoytasApp.generate_pdf(SimpleNamespace(),"Cari Mutabakat Belgesi",path,display_rows=pdf_rows)
        text=" ".join(page.extract_text() for page in PdfReader(path).pages)
        self.assertIn("1.100,00 TL",text)
        self.assertIn("Mutabakat",text)

if __name__=="__main__":unittest.main()
