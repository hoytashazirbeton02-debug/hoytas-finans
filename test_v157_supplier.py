"""v157 supplier ledger regression; --desktop additionally exercises real Tk and exports."""
import ast
import re
import sys
import unittest
from pathlib import Path
from datetime import datetime
from decimal import Decimal

def pure_functions():
    source = Path(__file__).with_name("hoytas.py").read_text(encoding="utf-8")
    wanted = {"supplier_history_rows", "normalize_date", "format_date_digits", "invoice_money", "normalize_amount_text"}
    nodes = [node for node in ast.parse(source).body if isinstance(node, ast.FunctionDef) and node.name in wanted]
    scope = {"Decimal": Decimal, "datetime": datetime, "re": re}
    exec(compile(ast.Module(body=nodes, type_ignores=[]), "supplier_history", "exec"), scope)
    return scope

RECORDS = [
    (3, "2026-12-03", "Borç", "Sanayi Alışverişi", "Lastik tamiri", "Vadeli", 250.50),
    (1, "2026-12-01", "Borç", "Çarşı-Pazar Alışverişi", "Market", "Vadeli", 1000),
    (5, "2026-12-04", "Gider", "Alışveriş Ödemesi", "Ödeme", "Nakit", 300),
    (4, "2026-12-04", "Alacak", "Tedarikçi Ödemesi", "Ödeme", "Nakit", 300),
    (2, "2026-12-01", "Borç", "Çarşı-Pazar Alışverişi", "Market", "Vadeli", 100),
    (6, "2026-12-05", "Borç", "Diğer", "", "", 20),
]

class TestSupplierHistory(unittest.TestCase):
    def test_all_rows_chronological_no_duplicate_expense(self):
        f = pure_functions()["supplier_history_rows"]
        result = f(RECORDS)
        self.assertEqual([row[0] for row in result], [1, 2, 3, 4, 6])
        self.assertEqual([row[-1] for row in result], list(map(Decimal, ("1000", "1100", "1350.50", "1050.50", "1070.50"))))
        self.assertEqual([r[4] for r in result[:2]], ["Market", "Market"])
        self.assertEqual(result[-1][4], "Diğer")

    def test_filters_do_not_reset_balance(self):
        f = pure_functions()["supplier_history_rows"]
        self.assertEqual(f(RECORDS, "2026-12-03", "2026-12-04", "Tümü")[-1][-1], Decimal("1050.50"))
        self.assertEqual(f(RECORDS, category="Ödeme / Alacak")[0][-1], Decimal("1050.50"))
        self.assertEqual(f(RECORDS, category="Sanayi")[0][-1], Decimal("1350.50"))
        self.assertEqual(f(RECORDS, "2026-12-10"), [])

    def test_cents_and_turkish_money(self):
        p = pure_functions()
        rows = p["supplier_history_rows"]([(1,"2026-12-01","Borç","Diğer","x","",0.1),
                                           (2,"2026-12-01","Borç","Diğer","y","",0.2)])
        self.assertEqual(rows[-1][-1], Decimal("0.3"))
        self.assertEqual(p["invoice_money"](Decimal("8612.53")), "8.612,53")
        self.assertEqual(p["normalize_amount_text"]("8.612,53"), "8612.53")

def desktop():
    import hoytas as h
    from unittest.mock import patch
    from openpyxl import load_workbook
    from pypdf import PdfReader
    assert h.ISOLATED_PROFILE_DIR
    with h.connect() as db:
        cid = db.execute("INSERT INTO cari(tur,unvan,created_at) VALUES('Tedarikçi','Deneme Tedarikçi','2026-12-01')").lastrowid
        for _, day, kind, category, desc, method, amount in RECORDS:
            db.execute("INSERT INTO hareket(tarih,cari_id,tur,kategori,aciklama,odeme_yontemi,tutar) VALUES(?,?,?,?,?,?,?)",
                       (day,cid,kind,category,desc,method,amount))
        before = db.execute("SELECT * FROM hareket WHERE cari_id=? ORDER BY id",(cid,)).fetchall()
        balance = db.execute("SELECT bakiye FROM cari_bakiye WHERE cari_id=?",(cid,)).fetchone()[0]
    with patch.object(h.HoytasApp, "_ensure_admin_and_login", lambda app: setattr(app,"current_user",{"username":"Test","role":"Yönetici"})), \
         patch.object(h.HoytasApp, "check_for_updates_silent"):
        app = h.HoytasApp()
    errors = []
    app.report_callback_exception = lambda *error: errors.append(error)
    try:
        app.tabs.add(app.alisveris_cari_tab, text="Tedarikçi Cari")
        app.tabs.select(app.alisveris_cari_tab)
        app.refresh_alisveris_cari()
        app.update()
        tree = app.alisveris_tree
        row = next(item for item in tree.get_children() if int(tree.item(item,"values")[0]) == cid)
        tree.selection_set(row)
        app._show_supplier_purchase_descriptions()
        details = app.supplier_detail_tree
        assert len(details.get_children()) == 5
        assert details.item(details.get_children()[-1],"values")[-1] == h.invoice_money(balance)
        app.supplier_filter.set("Ödeme / Alacak")
        app._show_supplier_purchase_descriptions()
        assert len(details.get_children()) == 1
        assert details.item(details.get_children()[0],"values")[-1] == "1.050,50"
        app._reset_supplier_filters()
        with patch.object(app, "_print_report_rows") as report:
            app._export_supplier_pdf()
            title, rows = report.call_args.args
        assert "Deneme Tedarikçi" in title
        assert rows[-1][3] == "LİSTELENEN İŞLEM TOPLAMI"
        pdf = Path(h.ISOLATED_PROFILE_DIR) / "supplier.pdf"
        app.generate_pdf(title, str(pdf), display_rows=rows)
        text = " ".join(page.extract_text() for page in PdfReader(pdf).pages)
        assert "Lastik tamiri" in text and "1.070,50" in text
        excel = Path(h.ISOLATED_PROFILE_DIR) / "supplier.xlsx"
        with patch.object(app,"_preview_excel",return_value=True), patch.object(h.filedialog,"asksaveasfilename",return_value=str(excel)), patch.object(h.messagebox,"showerror") as error:
            app._export_supplier_excel()
            error.assert_not_called()
        wb=load_workbook(excel)
        sh=wb.active
        assert sh["H7"].value == 1070.5
        assert sh["G8"].value == 300
        wb.close()
        with h.connect() as db:
            assert db.execute("SELECT * FROM hareket WHERE cari_id=? ORDER BY id",(cid,)).fetchall() == before
        assert not errors, errors
    finally:
        app.destroy()

if __name__ == "__main__":
    if "--desktop" in sys.argv:
        desktop()
    else:
        unittest.main()
