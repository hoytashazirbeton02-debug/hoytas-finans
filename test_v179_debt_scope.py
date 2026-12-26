"""Read-only screen / print / workbook scope regression."""
import unittest
import sys
from copy import deepcopy
from decimal import Decimal
from pathlib import Path
from tempfile import TemporaryDirectory
from types import SimpleNamespace
from unittest.mock import patch

import hoytas as h
from openpyxl import load_workbook

def record(cid, name, cents):
    return (cid, name, cents, Decimal("1"), [
        (name, None, None, None), ("C30", 1, cents/100, cents/100),
        ("Kalan borç", None, None, cents/100)])

class ScopeTests(unittest.TestCase):
    def setUp(self):
        self.groups = {"Firmalar":[record(1,"Deneme Asfalt",25000), record(2,"Örnek Ltd",9000)],
                       "Şahıslar":[record(3,"İbrahim Örnek",12500)],
                       "Sınıflandırılacak":[]}

    def test_groups_and_turkish_search(self):
        original=deepcopy(self.groups)
        self.assertEqual(len(h.debt_report_records(h.scoped_debt_report(self.groups))),3)
        selected=h.scoped_debt_report(self.groups,"Şahıslar","ibrahim")
        self.assertEqual(h.debt_report_records(selected), self.groups["Şahıslar"])
        self.assertEqual(h.debt_report_records(h.scoped_debt_report(self.groups,"Firmalar","ibrahim")),[])
        self.assertEqual(self.groups,original)

    def test_pdf_excel_same_scope(self):
        selected=h.scoped_debt_report(self.groups,"Firmalar","deneme asfalt")
        with TemporaryDirectory() as tmp:
            path=Path(tmp)/"borc.xlsx"
            wb=h.debt_report_workbook(selected,str(Path(tmp)/"missing.png"))
            wb.save(path)
            loaded=load_workbook(path)
            self.assertEqual(loaded.sheetnames,["Genel Özet","Firmalar"])
            self.assertEqual(loaded.active.title,"Firmalar")
            self.assertEqual(loaded["Firmalar"]["D4"].value,250)
            names=[r[0] for r in loaded["Firmalar"].values]
            self.assertIn("Deneme Asfalt",names)
            self.assertNotIn("Örnek Ltd",names)
            loaded.close()
        output=[]
        fake=SimpleNamespace(_debt_report_snapshot=lambda:self.groups,
            debt_report_group=SimpleNamespace(get=lambda:"Firmalar"),
            debt_report_tree=SimpleNamespace(_search_var=SimpleNamespace(get=lambda:"deneme asfalt")),
            _preview_then_save_pdf=lambda title,**kw:output.append((title,kw["rows"])))
        h.HoytasApp._export_detailed_debt_pdf(fake)
        self.assertEqual(output[0][1][1][-1],"250,00")
        self.assertIn("Deneme Asfalt",[r[0] for r in output[0][1]])
        self.assertNotIn("Örnek Ltd",[r[0] for r in output[0][1]])
        self.assertNotIn("İbrahim Örnek",[r[0] for r in output[0][1]])

    def test_simple_debt_list_visible_and_all(self):
        rows=[(1,"Örnek İnşaat",100,0,100,"Açık"),(2,"Deneme Beton",200,0,200,"Açık")]
        output=[]
        fake=SimpleNamespace(borc_tree=SimpleNamespace(_search_var=SimpleNamespace(get=lambda:"ornek")),
            _preview_then_save_pdf=lambda title,**kw:output.append(kw["rows"]))
        with TemporaryDirectory() as tmp, patch.object(h,"DB_PATH",str(Path(tmp)/"test.db")), \
             patch.object(h,"debt_list_rows",return_value=rows):
            h.HoytasApp._export_debt_list(fake)
            h.HoytasApp._export_debt_list(fake,all_records=True)
        self.assertEqual([r[0] for r in output[0][1:-1]],["Örnek İnşaat"])
        self.assertEqual(output[0][-1][3:],("100,00","1 cari"))
        self.assertEqual({r[0] for r in output[1][1:-1]},{"Örnek İnşaat","Deneme Beton"})
        self.assertEqual(output[1][-1][3:],("300,00","2 cari"))

    def test_empty_group_workbook(self):
        wb=h.debt_report_workbook(h.scoped_debt_report(self.groups,"Sınıflandırılacak"),"")
        self.assertEqual(wb.active.title,"Sınıflandırılacak")
        self.assertEqual(wb.active.sheet_state,"visible")
        self.assertEqual(wb.active["D4"].value,0)

def desktop():
    assert h.ISOLATED_PROFILE_DIR, "Disposable profile required"
    with h.connect() as db:
        cid=db.execute("INSERT INTO cari(tur,unvan,created_at) VALUES('Müşteri','Deneme Cari','2026-12-01')").lastrowid
        for day, kind, category, amount in (("2026-12-01","Borç","Satış",250),
                                            ("2026-12-08","Alacak","Tahsilat",100)):
            db.execute("INSERT INTO hareket(tarih,cari_id,tur,kategori,tutar) VALUES(?,?,?,?,?)",
                       (day,cid,kind,category,amount))
    with patch.object(h.HoytasApp,"_ensure_admin_and_login",
                      lambda app:setattr(app,"current_user",{"username":"Test","role":"Yönetici"})), \
         patch.object(h.HoytasApp,"check_for_updates_silent"):
        app=h.HoytasApp()
    errors=[]
    app.report_callback_exception=lambda *args:errors.append(args)
    def descendants(widget):
        for child in widget.winfo_children():
            yield child
            yield from descendants(child)
    try:
        app.update()
        app.show_cari_hareketleri((cid,"Deneme Cari"))
        app.update()
        card=app.cari_card_page
        nb=next(w for w in descendants(card) if isinstance(w,h.ttk.Notebook))
        page=card.nametowidget(nb.select())
        def controls():
            page=card.nametowidget(next(w for w in descendants(card) if isinstance(w,h.ttk.Notebook)).select())
            widgets=list(descendants(page))
            entries=[w for w in widgets if isinstance(w,h.DateEntry)]
            table=next(w for w in widgets if isinstance(w,h.ttk.Treeview))
            apply=next(w for w in widgets if isinstance(w,h.ttk.Button) and w.cget("text")=="Uygula")
            reset=next(w for w in widgets if isinstance(w,h.ttk.Button) and w.cget("text")=="Tümü")
            return entries,table,apply,reset
        entries,table,apply,reset=controls()
        assert len(entries)==2 and len(table.get_children())==2
        entries[0].insert(0,"05.12.2026")
        entries[1].insert(0,"08.12.2026")
        apply.invoke()
        app.update()
        assert len(table.get_children())==1
        assert table.set(table.get_children()[0],"tur")=="Alacak"
        app._refresh_from_button()
        app.update()
        entries,table,apply,reset=controls()
        assert len(table.get_children())==1 and entries[0].get()=="05.12.2026"
        reset.invoke()
        app.update()
        assert len(table.get_children())==2
        assert not errors, errors
        with h.connect() as db:
            assert db.execute("SELECT bakiye FROM cari_bakiye WHERE cari_id=?",(cid,)).fetchone()==(150,)
    finally:
        app.destroy()

if __name__=="__main__":
    if "--desktop" in sys.argv:
        desktop()
    else:
        unittest.main()
