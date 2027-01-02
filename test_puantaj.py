from datetime import date
from decimal import Decimal
from pathlib import Path
import sqlite3
import tempfile
import unittest

from hoytas import (
    PAZAR_CALISMASI, connect, puantaj_manuel_mesai, puantaj_mesai_saat_ucreti, puantaj_mesai_tutari,
    puantaj_sureleri, puantaj_ucret_bol, save_puantaj_approval,
)


class PuantajTests(unittest.TestCase):
    def test_work_time_and_pay(self):
        self.assertEqual(puantaj_sureleri("Çalıştı", "08:00", "19:00", "60", "8"), (60, 480, 600, 120))
        self.assertEqual(puantaj_sureleri("Çalıştı", "22:00", "06:30", "30", "7,5"), (30, 450, 480, 30))
        self.assertEqual(puantaj_sureleri("İzin", "", "", "", ""), (0, 0, 0, 0))
        with self.assertRaises(ValueError):
            puantaj_sureleri("Çalıştı", "08:00", "09:00", "60", "8")
        self.assertEqual(puantaj_mesai_tutari(30000, 150, "225", "1,5"), Decimal("500.00"))
        with self.assertRaises(ValueError):
            puantaj_mesai_tutari(30000, 150, "0", "1,5")

    def test_daily_and_hourly_rates_are_independent_of_overtime_multiplier(self):
        self.assertEqual(puantaj_ucret_bol("30000", "30"), Decimal("1000"))
        self.assertEqual(puantaj_ucret_bol("30000", "225").quantize(Decimal(".01")), Decimal("133.33"))
        self.assertEqual(puantaj_ucret_bol("30000", "23,5"), Decimal("30000") / Decimal("23.5"))
        with self.assertRaises(ValueError):
            puantaj_ucret_bol("30000", "0")

    def test_manual_overtime_replaces_automatic_and_drives_monthly_pay(self):
        with tempfile.TemporaryDirectory() as folder, connect(Path(folder) / "puantaj.db") as db:
            employee = db.execute("INSERT INTO personel(ad,maas) VALUES('Örnek Personel',70000)").lastrowid
            for day, value in enumerate(("2", "3", "4", "6", "0"), start=1):
                override = puantaj_manuel_mesai(value)
                durations = puantaj_sureleri("Çalıştı", "08:00", "18:00", "60", "8", override)
                self.assertEqual(durations, (60, 480, 480 + override, override))
                db.execute("""INSERT INTO personel_puantaj
                    (personel_id,tarih,durum,baslangic,bitis,mola,normal_dakika,net_dakika,
                     mesai_dakika,manuel_mesai_dakika)
                    VALUES(?,?,'Çalıştı','08:00','18:00',?,?,?,?,?)""",
                    (employee, f"2026-11-{day:02}", *durations, override))
            self.assertEqual(puantaj_mesai_saat_ucreti(36000, "225", "1,5"), Decimal("240"))
            with self.assertRaises(ValueError):
                save_puantaj_approval(db, employee, date(2026, 11, 1), hourly="")
            save_puantaj_approval(db, employee, date(2026, 11, 1), hourly="240")
            self.assertEqual(db.execute("SELECT saatlik_mesai_ucreti FROM puantaj_onay").fetchone(), ("240",))
            self.assertEqual(db.execute("SELECT tutar FROM maas_odeme").fetchone(), (3600,))

        self.assertIsNone(puantaj_manuel_mesai(" "))
        self.assertEqual(puantaj_manuel_mesai("2,5"), 150)
        for value in ("-1", "25", "nan", "saat"):
            with self.subTest(value=value), self.assertRaises(ValueError):
                puantaj_manuel_mesai(value)

    def test_approval_is_monthly_and_does_not_duplicate_payment(self):
        with tempfile.TemporaryDirectory() as folder, connect(Path(folder) / "puantaj.db") as db:
            employee = db.execute("INSERT INTO personel(ad,maas) VALUES('Örnek Personel',30000)").lastrowid
            for day, overtime in (("2026-11-01", 120), ("2026-11-30", 30), ("2026-12-01", 60)):
                db.execute("""INSERT INTO personel_puantaj
                    (personel_id,tarih,durum,baslangic,bitis,mola,normal_dakika,net_dakika,mesai_dakika)
                    VALUES(?,?,'Çalıştı','08:00','19:00',60,480,?,?)""",
                    (employee, day, 480 + overtime, overtime))
            month = date(2026, 11, 1)
            save_puantaj_approval(db, employee, month, "225", "1,5")
            save_puantaj_approval(db, employee, month, "200", "2")
            self.assertEqual(db.execute("SELECT donem,tutar,islem_turu FROM maas_odeme").fetchall(),
                             [("2026-11", 500, "Mesai")])
            with self.assertRaises(sqlite3.IntegrityError):
                db.execute("UPDATE maas_odeme SET tutar=1")
            with self.assertRaises(sqlite3.IntegrityError):
                db.execute("DELETE FROM maas_odeme")
            save_puantaj_approval(db, employee, month, "", "", revoke=True)
            self.assertEqual(db.execute("SELECT COUNT(*) FROM maas_odeme").fetchone(), (0,))
            self.assertEqual(db.execute("SELECT COUNT(*) FROM personel_puantaj").fetchone(), (3,))
            self.assertIsNone(db.execute("PRAGMA foreign_key_check").fetchone())

    def test_sunday_attendance_does_not_generate_overtime_pay(self):
        with tempfile.TemporaryDirectory() as folder, connect(Path(folder) / "puantaj.db") as db:
            employee = db.execute("INSERT INTO personel(ad,maas) VALUES('Örnek Personel',30000)").lastrowid
            sunday = puantaj_sureleri(PAZAR_CALISMASI, "", "", "", "")
            self.assertEqual(sunday, (0, 0, 0, 0))
            insert_day = """INSERT INTO personel_puantaj
                (personel_id,tarih,durum,baslangic,bitis,mola,normal_dakika,net_dakika,mesai_dakika)
                VALUES(?,?,?,'08:00','18:00',?,?,?,?)"""
            db.execute(insert_day, (employee, "2026-12-06", PAZAR_CALISMASI, *sunday))
            month = date(2026, 12, 1)
            with self.assertRaisesRegex(ValueError, "pozitif"):
                save_puantaj_approval(db, employee, month, hourly="240")
            self.assertEqual(db.execute("SELECT COUNT(*) FROM maas_odeme").fetchone(), (0,))
            db.execute(insert_day, (employee, "2026-12-07", "Çalıştı", 0, 600, 720, 120))
            save_puantaj_approval(db, employee, month, hourly="240")
            save_puantaj_approval(db, employee, month, hourly="240")
            self.assertEqual(db.execute("SELECT tutar FROM maas_odeme").fetchall(), [(480,)])
            self.assertEqual(db.execute("SELECT mesai_dakika FROM puantaj_onay").fetchone(), (120,))


    def test_monthly_report_rows_and_pdf(self):
        import hoytas as h
        from pypdf import PdfReader

        month = date(2026, 12, 1)
        roster = {i: (f"Örnek Personel {i}", 30000) for i in range(1, 13)}
        work = ("Çalıştı", "08:00", "18:00", 0, 600, 690, 90, 90)
        sunday = (PAZAR_CALISMASI, "", "", 0, 0, 0, 0, None)
        daily = {(i, day): work for i in roster for day in range(1, 32)}
        for i in roster:
            for day in (6, 13, 20, 27):
                daily[i, day] = sunday
            for day, state in ((2, "İzin"), (3, "Devamsız"), (4, "Tatil")):
                daily[i, day] = (state, "", "", 0, 0, 0, 0, None)
        daily[999, 1] = work
        approved = {1: (30000, "", "", 5400, "150")}
        rates = {2: "150"}
        summary = h.puantaj_rapor_satirlari(month, roster, daily, approved, rates)
        detail = h.puantaj_rapor_satirlari(month, roster, daily, approved, rates, detailed=True)
        self.assertEqual(len(summary), 13)
        self.assertEqual(len(detail), 1 + 12 * 31 + 12)
        self.assertEqual(summary[1][1:], (28, 4, 1, 1, 1, "276 sa", "36 sa", "Onaylı 5.400,00"))
        self.assertEqual(summary[2][-1], "Taslak 5.400,00")
        self.assertEqual(summary[3][-1], "Ücret girilmedi")
        self.assertTrue(any(row[2] == "Pazar çalışması" for row in detail))
        self.assertEqual(h.puantaj_rapor_satirlari(month, {1: roster[1]}, {}, {}, {})[1][1:],
                         (0, 0, 0, 0, 0, "0 sa", "0 sa", "0,00"))
        self.assertEqual(len(h.puantaj_rapor_satirlari(month, {}, daily, approved, rates)), 1)
        with tempfile.TemporaryDirectory() as folder:
            compact_path = str(Path(folder) / "summary.pdf")
            detail_path = str(Path(folder) / "detail.pdf")
            h.HoytasApp.generate_pdf(None, "Personel Puantajı - Ay Sonu Toplamları - 2026-12",
                                     compact_path, display_rows=summary)
            h.HoytasApp.generate_pdf(None, "Personel Puantajı - Detaylı Döküm - 2026-12",
                                     detail_path, display_rows=detail)
            compact = PdfReader(compact_path)
            self.assertEqual(len(compact.pages), 1)
            self.assertGreater(len(PdfReader(detail_path).pages), 1)
            text = compact.pages[0].extract_text()
            self.assertIn("Örnek Personel 12", text)
            self.assertIn("5.400,00", text)

def verify_desktop():
    from unittest.mock import patch

    import hoytas as h

    class TestDate(date):
        @classmethod
        def today(cls):
            return cls(2026, 12, 6)

    def descendants(widget):
        for child in widget.winfo_children():
            yield child
            yield from descendants(child)

    assert h.ISOLATED_PROFILE_DIR
    with h.connect() as db:
        employee = db.execute("INSERT INTO personel(ad,maas) VALUES('Puantaj Test',30000)").lastrowid
    app = h.tk.Tk()
    errors = []
    app.report_callback_exception = lambda *error: errors.append(error)
    try:
        with patch.object(h, "date", TestDate):
            h.HoytasApp.show_puantaj(app, employee)
            app.update()
            window = next(child for child in app.winfo_children() if isinstance(child, h.tk.Toplevel))
            from test_v174_window_layout import verify_work_area
            verify_work_area(window)
            widgets = list(descendants(window))
            header = next(widget for widget in widgets if isinstance(widget, h.tk.Label)
                          and widget.cget("text") == "06 Paz")
            assert header.cget("bg") == "#653A91"
            statuses = next(widget for widget in widgets if isinstance(widget, h.ttk.Combobox)
                            and "Çalıştı" in widget.cget("values"))
            statuses.set("Çalıştı")
            for label in ("Başlangıç (SS:DD)", "Bitiş (SS:DD)", "Manuel mesai (saat)"):
                assert not next(widget for widget in widgets if isinstance(widget, h.ttk.Label)
                                and widget.cget("text") == label).winfo_ismapped()
            next(widget for widget in widgets if isinstance(widget, h.ttk.Button)
                 and widget.cget("text") == "Kaydet").invoke()
            app.update()
            with h.connect() as db:
                assert db.execute("SELECT tarih,durum,baslangic,bitis,net_dakika,mesai_dakika FROM personel_puantaj").fetchall() == [
                    ("2026-12-06", PAZAR_CALISMASI, "", "", 0, 0)
                ]
            assert not errors, errors
            cell = next(widget for widget in descendants(window) if isinstance(widget, h.tk.Button)
                        and widget.cget("text") == "Çalıştı")
            assert cell.cget("bg") == "#EDE1FA"
            reports = []
            app._preview_then_save_pdf = lambda title, **kw: reports.append((title, kw["rows"]))
            menu_button = next(widget for widget in descendants(window) if isinstance(widget, h.ttk.Menubutton)
                               and widget.cget("text") == "Döküm Al")
            menu = menu_button.nametowidget(menu_button.cget("menu"))
            for index in (0, 1):
                sub = menu.nametowidget(menu.entrycget(index, "menu"))
                sub.invoke(0)
            assert len(reports) == 2 and len(reports[0][1]) == 2 and len(reports[1][1]) == 3
            assert "Ay Sonu Toplamları" in reports[0][0]
            assert "Detaylı Döküm" in reports[1][0]
            from openpyxl import load_workbook
            app._export_success = lambda _kind: None
            with tempfile.TemporaryDirectory() as folder:
                for index, expected in ((0, 2), (1, 3)):
                    path = str(Path(folder) / f"report-{index}.xlsx")
                    with patch.object(h.filedialog, "asksaveasfilename", return_value=path):
                        menu.nametowidget(menu.entrycget(index, "menu")).invoke(1)
                    book = load_workbook(path)
                    try:
                        assert book.active.max_row == expected
                        assert book.active.page_setup.fitToWidth == 1
                        assert book.active.print_title_rows == "$1:$1"
                    finally:
                        book.close()
            assert not errors, errors
    finally:
        app.destroy()


if __name__ == "__main__":
    import sys

    if "--desktop" in sys.argv:
        verify_desktop()
    else:
        unittest.main()
