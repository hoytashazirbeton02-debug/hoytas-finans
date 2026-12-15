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
            with sqlite3.connect(path) as db:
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
