import json
import tempfile
import unittest
from unittest.mock import patch
from pathlib import Path
import hoytas as h
from hybrid_cheque_bordro import save_bordro,transition
from hybrid_inbound import apply_batch,ReplicaConflict

class Bordro(unittest.TestCase):
    def setUp(self):
        temp=tempfile.TemporaryDirectory();self.addCleanup(temp.cleanup)
        self.path=str(Path(temp.name)/"test.db")
        with self.db() as db:
            for name in ("Müşteri","Tedarikçi"):
                db.execute("INSERT INTO cari(tur,unvan,created_at) VALUES(?,?,?)",(name,name,"2026-12-29"))
            db.execute("INSERT INTO hareket(tarih,cari_id,tur,kategori,tutar) VALUES('2026-12-29',1,'Borç','Satış',600000)")
            db.execute("INSERT INTO hareket(tarih,cari_id,tur,kategori,tutar) VALUES('2026-12-29',2,'Alacak','Alış',500000)")
    def db(self):return h.connect(self.path)
    def row(self,no,amount=441120,bank="Ziraat Bankası",code="010"):
        return (bank,code,no,"Deneme","2027-01-31",amount,"")
    def entry(self,*rows,customer=1,purpose="Borç",direction="Alınan"):
        with self.db() as db:
            db.execute("BEGIN IMMEDIATE")
            return save_bordro(db,customer=customer,day="2026-12-29",direction=direction,purpose=purpose,rows=rows)
    def state(self,rid,old,new,**kw):
        with self.db() as db:
            db.execute("BEGIN IMMEDIATE")
            transition(db,rid,old,new,"2027-01-31",**kw)
    def balance(self):
        with self.db() as db:return [x[0] for x in db.execute("SELECT bakiye FROM cari_bakiye ORDER BY cari_id")]
    def test_edit_due_date_preserves_bordro_and_financial_records(self):
        from types import SimpleNamespace
        rid,=self.entry(self.row("DUE"))
        def snapshot():
            with self.db() as db:
                return {table:db.execute(f"SELECT * FROM {table} ORDER BY id").fetchall()
                        for table in ("cek","hareket","banka_hareket","nakit_kasa")}
        before=snapshot()
        tree=SimpleNamespace(selection=lambda:("selected",),item=lambda *args:(rid,))
        def form(title,fields,initial):
            values={key:str(initial[key] if initial[key] is not None else "").strip()
                    for key,*_ in fields}
            values["vade"]="2027-04-30"
            return values
        refresh=[]
        app=SimpleNamespace(prompt=form,_refresh_selected_module=lambda:refresh.append(True))
        original_connect=h.connect
        with patch.object(h,"connect",lambda:original_connect(self.path)),patch.object(h.messagebox,"showerror") as error:
            h.HoytasApp.edit_selected(app,tree,"cek")
            error.assert_not_called()
        self.assertEqual(refresh,[True])
        after=snapshot()
        self.assertEqual(self.balance(),[158880,-500000])
        for table in ("hareket","banka_hareket","nakit_kasa"):
            self.assertEqual(after[table],before[table],table)
        with self.db() as db:
            columns=[r[1] for r in db.execute("PRAGMA table_info(cek)")]
        expected=list(before["cek"][0]);expected[columns.index("vade")]="2027-04-30"
        self.assertEqual(after["cek"],[tuple(expected)])
        self.state(rid,"Portföyde","Tahsilde")

    def test_collection_and_retry(self):
        rid,=self.entry(self.row("123"));self.assertEqual(self.balance(),[158880,-500000])
        self.state(rid,"Portföyde","Tahsilde")
        self.state(rid,"Tahsilde","Tahsil Edildi",bank="Ziraat")
        self.assertEqual(self.balance(),[158880,-500000])
        with self.assertRaises(ValueError):self.state(rid,"Tahsilde","Tahsil Edildi",bank="Ziraat")
        with self.db() as db:self.assertEqual(db.execute("SELECT COUNT(*),SUM(tutar) FROM banka_hareket").fetchone(),(1,441120))
    def test_duplicate_atomic_batch(self):
        self.entry(self.row("123"))
        with self.assertRaises(ValueError):self.entry(self.row("234"),self.row("00123",bank="T.C. Ziraat Bankası",code=""))
        self.assertEqual(self.balance(),[158880,-500000])
        with self.db() as db:self.assertEqual(db.execute("SELECT COUNT(*) FROM cek").fetchone()[0],1)
    def test_return_collateral_and_endorsement(self):
        a,b=self.entry(self.row("A",100),self.row("B",200))
        self.state(a,"Portföyde","Karşılıksız")
        self.state(b,"Portföyde","Ciro Edildi",target=2)
        self.assertEqual(self.balance(),[599800,-499800])
        c,=self.entry(self.row("C",300),purpose="Teminat")
        self.state(c,"Teminat","İade")
        self.assertEqual(self.balance(),[599800,-499800])
    def test_own_payment(self):
        a,=self.entry(self.row("X",250),customer=2,direction="Verilen")
        self.state(a,"Bekliyor","Ödendi",bank="Ziraat")
        self.assertEqual(self.balance(),[600000,-499750])
        with self.db() as db:self.assertEqual(db.execute("SELECT yon,tutar FROM banka_hareket").fetchone(),("Para Çıkışı",250))
    def test_bordro_form_opens_and_saves(self):
        import tkinter as tk
        from tkinter import ttk
        from hybrid_cheque_bordro import show_bordro
        try:
            root=tk.Tk()
        except tk.TclError:
            self.skipTest("Desktop display required")
        self.addCleanup(root.destroy)
        root.withdraw()
        root._refresh_selected_module=lambda:None
        errors=[]
        def drive():
            try:
                win=next(w for w in root.winfo_children() if isinstance(w,tk.Toplevel))
                def descendants(w):
                    for c in w.winfo_children():
                        yield c
                        yield from descendants(c)
                widgets=list(descendants(win))
                entries=[w for w in widgets if isinstance(w,(ttk.Entry,ttk.Combobox))]
                # Cari, date, purpose, then bank, serial, drawer, due, amount, note.
                for w,val in zip(entries[3:],("010 - T.C. Ziraat Bankası","UI123","Deneme","31.01.2027","100","Test")):
                    w.delete(0,"end");w.insert(0,val)
                next(w for w in widgets if isinstance(w,ttk.Button) and w.cget("text")=="+ Çek Satırı Ekle").invoke()
                next(w for w in widgets if isinstance(w,ttk.Button) and w.cget("text")=="Bordroyu Kaydet").invoke()
            except Exception as e:
                errors.append(e)
                for w in root.winfo_children():
                    if isinstance(w,tk.Toplevel):w.destroy()
        original_connect=h.connect
        with patch.object(h,"connect",lambda:original_connect(self.path)),patch.object(h.messagebox,"showerror",side_effect=lambda *a,**kw:errors.append(a)):
            root.after(100,drive)
            root.after(5000,lambda:[w.destroy() for w in root.winfo_children() if isinstance(w,tk.Toplevel)])
            show_bordro(root,h,"Alınan",(1,"Müşteri"))
        self.assertFalse(errors,errors)
        self.assertEqual(self.balance(),[599900,-500000])

    def test_remote_duplicate_rolls_back_other_effects(self):
        rid,=self.entry(self.row("123"))
        with self.db() as db:
            cur=db.execute("SELECT * FROM cek WHERE id=?",(rid,)); data=dict(zip([d[0] for d in cur.description],cur.fetchone()))
            data["id"]=9999
            movement=dict(id=9999,tarih="2026-12-29",cari_id=1,tur="Alacak",kategori="Çek",aciklama="Çek",tutar=441120,odeme_yontemi="Çek")
        with self.assertRaises(ReplicaConflict):
            apply_batch(self.db,"duplicate",[(1,"hareket",9999,"INSERT",None,json.dumps(movement)),(2,"cek",9999,"INSERT",None,json.dumps(data))])
        self.assertEqual(self.balance(),[158880,-500000])

if __name__=="__main__":unittest.main()
