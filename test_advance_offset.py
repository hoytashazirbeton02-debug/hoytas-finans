from contextlib import closing
import sqlite3
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

import hoytas
from operation_undo import reverse_operation, selected_operation


class AdvanceOffsetTests(unittest.TestCase):
    def test_migration_partial_offset_conflicts_and_undo(self):
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "payroll.db"
            with hoytas.connect(path) as db:
                db.execute("INSERT INTO personel(id,ad) VALUES(1,'Test'),(2,'Başka Personel')")
                db.execute("""INSERT INTO maas_odeme(id,tarih,personel_id,donem,tutar,islem_turu)
                    VALUES(1,'2026-12-01',1,'2026-12',1000,'Nakit Avans'),
                          (2,'2026-12-01',1,'2026-12',50,'Kesinti')""")
            with closing(sqlite3.connect(path)) as db, db:
                for trigger, in db.execute("""SELECT name FROM sqlite_master WHERE type='trigger' AND
                    (name LIKE 'maas_avans_%' OR name LIKE 'audit_maas_odeme_%')""").fetchall():
                    db.execute(f"DROP TRIGGER {trigger}")
                db.execute("DROP INDEX idx_maas_odeme_avans")
                db.execute("ALTER TABLE maas_odeme DROP COLUMN avans_id")
                db.execute("UPDATE audit_log SET new_values=json_remove(new_values,'$.avans_id') "
                           "WHERE table_name='maas_odeme'")
                db.execute("PRAGMA user_version=62")
            with patch.object(hoytas, "BACKUP_DIR", folder), hoytas.connect(path) as db:
                self.assertEqual(db.execute("SELECT tutar,avans_id FROM maas_odeme ORDER BY id").fetchall(),
                                 [(1000, None), (50, None)])
                self.assertTrue(list(Path(folder).glob("hoytas_v62_v63_oncesi*.db")))

            insert = """INSERT INTO maas_odeme(tarih,personel_id,donem,tutar,islem_turu,avans_id)
                VALUES(?,?,'2026-12',?,'Avans Mahsubu',1)"""
            with hoytas.connect(path) as db:
                offset = db.execute(insert, ("2026-12-15", 1, 350.25)).lastrowid
            with hoytas.connect(path) as db:
                self.assertEqual(db.execute(hoytas.ADVANCE_BALANCES + " GROUP BY a.id").fetchone()[3], 64975)
                summary = hoytas.advance_summary(db.execute(hoytas.ADVANCE_BALANCES + " GROUP BY a.id").fetchall())
                self.assertIn("Verilen avans: 1.000,00 TL", summary)
                self.assertIn("Maaştan düşülen: 350,25 TL", summary)
                self.assertIn("Kalan avans: 649,75 TL", summary)
                for invalid in (("2026-12-15", 1, 649.76), ("2026-12-15", 2, 10),
                                ("2026-11-30", 1, 10), ("2026-12-15", 1, 0.001)):
                    with self.assertRaises(sqlite3.IntegrityError):
                        db.execute(insert, invalid)
                with self.assertRaises(sqlite3.IntegrityError):
                    db.execute("UPDATE maas_odeme SET tutar=10 WHERE id=1")
                with self.assertRaises(sqlite3.IntegrityError):
                    db.execute("DELETE FROM maas_odeme WHERE id=1")
                db.execute(insert, ("2026-12-15", 1, 649.75))
                self.assertEqual(db.execute(hoytas.ADVANCE_BALANCES + " GROUP BY a.id").fetchone()[3], 0)
            with hoytas.connect(path) as db:
                reverse_operation(db, selected_operation(db, "maas_odeme", offset, "", admin=True))
                self.assertEqual(db.execute(hoytas.ADVANCE_BALANCES + " GROUP BY a.id").fetchone()[3], 35025)
                self.assertFalse(db.execute("PRAGMA foreign_key_check").fetchall())


def verify_desktop():
    h = hoytas
    assert h.ISOLATED_PROFILE_DIR

    def descendants(parent):
        for child in parent.winfo_children():
            yield child
            yield from descendants(child)

    def button(parent, caption):
        return next(w for w in descendants(parent) if isinstance(w, h.ttk.Button)
                    and w.cget("text") == caption)

    with h.connect() as db:
        employee = db.execute("INSERT INTO personel(ad) VALUES('Avans Test')").lastrowid
        db.execute("""INSERT INTO maas_odeme(tarih,personel_id,donem,tutar,islem_turu)
            VALUES('2026-01-01',?,'2026-01',1000,'Nakit Avans')""", (employee,))
    with patch.object(h.HoytasApp, "_ensure_admin_and_login",
                      lambda app: setattr(app, "current_user", {"username": "Test", "role": "Yönetici"})), \
            patch.object(h.HoytasApp, "check_for_updates_silent"):
        app = h.HoytasApp()
    errors = []
    app.report_callback_exception = lambda *error: errors.append(error)

    def submit(amount):
        modal = next(w for w in app.winfo_children() if isinstance(w, h.tk.Toplevel)
                     and w.title() == "Avans Mahsup Et")
        try:
            form = next(w for w in modal.winfo_children() if isinstance(w, h.ttk.Frame))
            entry, = form.grid_slaves(row=4, column=1)
            entry.insert(0, amount)
            button(modal, "Kaydet").invoke()
        finally:
            if modal.winfo_exists():
                modal.destroy()

    try:
        app.update()
        with patch.object(h.messagebox, "showerror") as showerror:
            app._open_module(app.maas_tab)
            app.update()
            app.after(25, submit, "350,25")
            button(app.maas_tab, "Avansı Maaştan Düş").invoke()
            app._refresh_from_button()
            assert any(app.maas_tree.set(row, "islem_turu") == "Avans Mahsubu"
                       for row in app.maas_tree.get_children())

            app._open_module(app.personel_tab)
            app.update()
            app._refresh_from_button()
            app.personel_tree.selection_set(app.personel_tree.get_children()[0])
            app.show_personel_karti()
            card = next(w for w in app.winfo_children() if isinstance(w, h.tk.Toplevel)
                        and w.title() == "Personel Kartı - Avans Test")
            assert any("649,75 TL" in w.cget("text") for w in descendants(card)
                       if isinstance(w, h.ttk.Label))
            app.after(25, submit, "649,75")
            button(card, "Avansı Maaştan Düş").invoke()
            assert any("0,00 TL" in w.cget("text") for w in descendants(card)
                       if isinstance(w, h.ttk.Label))
            showerror.assert_not_called()
        assert not errors, errors
        with h.connect() as db:
            assert db.execute("SELECT tutar FROM maas_odeme WHERE avans_id IS NOT NULL ORDER BY id").fetchall() == [
                (350.25,), (649.75,)
            ]
    finally:
        app.destroy()


if __name__ == "__main__":
    import sys

    if "--desktop" in sys.argv:
        verify_desktop()
    else:
        unittest.main()
