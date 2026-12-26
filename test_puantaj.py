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
    finally:
        app.destroy()


if __name__ == "__main__":
    import sys

    if "--desktop" in sys.argv:
        verify_desktop()
    else:
        unittest.main()
