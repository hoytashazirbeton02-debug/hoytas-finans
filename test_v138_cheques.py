"""Regression coverage for cheque edits and deletions in an isolated profile."""
import unittest
from types import SimpleNamespace
from unittest.mock import patch

import hoytas as h


def tree_for(record_id):
    return SimpleNamespace(selection=lambda: ["row"], item=lambda *_: (record_id,))


class ChequeOperations(unittest.TestCase):
    def setUp(self):
        self.profile = h.tempfile.TemporaryDirectory()
        self.addCleanup(self.profile.cleanup)
        self.path = self.profile.name + "/test.db"
        original_connect = h.connect
        connect = patch.object(h, "connect", lambda: original_connect(self.path))
        connect.start()
        self.addCleanup(connect.stop)
        self.app = SimpleNamespace(_refresh_selected_module=lambda: None)
        self.app._prompt_for_cari = lambda *_: self.cheque_form
        with h.connect() as db:
            self.customers = [
                db.execute("INSERT INTO cari(tur,unvan,created_at) VALUES('Müşteri',?,'2026-11-30')", (name,)).lastrowid
                for name in ("Deneme A", "Deneme B")
            ]

    def add_cheque(self, customer, number, bank="Banka A", *, legacy=False):
        self.cheque_form = dict(
            yon="Alınan", banka=bank, cari=f"{customer} - Deneme", cek_no=number,
            taraf="", vade="2026-12-15", tutar="100", durum="Portföyde", notlar="",
        )
        h.HoytasApp.add_cek(self.app)
        with h.connect() as db:
            cheque_id = db.execute("SELECT MAX(id) FROM cek").fetchone()[0]
            if legacy:
                marker = f" [ÇEK:{cheque_id}]"
                db.execute("UPDATE hareket SET aciklama=? WHERE substr(aciklama, -?)=?",
                           (f"Alınan çek #{number} - {bank}", len(marker), marker))
        return cheque_id

    def delete_cheque(self, cheque_id):
        with patch.object(h.messagebox, "askyesno", return_value=True):
            h.HoytasApp.delete_selected(self.app, tree_for(cheque_id), "cek")

    def test_legacy_delete_keeps_other_cheque_movements(self):
        first, second = self.customers
        target = self.add_cheque(first, "123", legacy=True)
        self.add_cheque(second, "1234", legacy=True)
        self.add_cheque(first, "123", "Banka B", legacy=True)
        self.delete_cheque(target)
        with h.connect() as db:
            self.assertEqual(db.execute("SELECT cari_id,aciklama FROM hareket ORDER BY id").fetchall(),
                             [(second, "Alınan çek #1234 - Banka A"), (first, "Alınan çek #123 - Banka B")])

    def test_ambiguous_legacy_link_is_preserved(self):
        first = self.customers[0]
        target = self.add_cheque(first, "123", legacy=True)
        # Create pre-upgrade duplicate directly: new entry prevents this condition.
        with h.connect() as db:
            db.execute("""INSERT INTO cek(yon,banka,cari_id,cek_no,vade,tutar,durum)
                    VALUES('Alınan','Banka A',?,'123','2026-12-15',100,'Portföyde')""",(first,))
            db.execute("""INSERT INTO hareket(tarih,cari_id,tur,kategori,aciklama,tutar,odeme_yontemi)
                    VALUES('2026-11-30',?,'Alacak','Çek','Alınan çek #123 - Banka A',100,'Çek')""",(first,))
        with patch.object(h.messagebox, "showerror") as error:
            self.delete_cheque(target)
        error.assert_called_once()
        with h.connect() as db:
            self.assertEqual(db.execute("SELECT COUNT(*) FROM cek").fetchone(), (2,))
            self.assertEqual(db.execute("SELECT COUNT(*) FROM hareket").fetchone(), (2,))

    def test_edit_then_delete_updates_only_linked_movement(self):
        first, second = self.customers
        target = self.add_cheque(first, "123", legacy=True)
        other = self.add_cheque(first, "1234")
        self.app.prompt = lambda _, fields, initial: dict(
            initial, cari_id=f"{second} - Deneme B", cek_no="1234", banka="Banka B", tutar="350", yon="Verilen",
        )
        with patch.object(h.messagebox, "showerror") as error:
            h.HoytasApp.edit_selected(self.app, tree_for(target), "cek")
        error.assert_not_called()
        with h.connect() as db:
            self.assertEqual(db.execute("SELECT cari_id,yon,tutar FROM cek WHERE id=?", (target,)).fetchone(),
                             (second, "Verilen", 350))
            self.assertEqual(db.execute("SELECT cari_id,tur,tutar FROM hareket ORDER BY id").fetchall(),
                             [(second, "Borç", 350), (first, "Alacak", 100)])
        self.delete_cheque(target)
        with h.connect() as db:
            self.assertEqual(db.execute("SELECT id FROM cek").fetchall(), [(other,)])
            self.assertEqual(db.execute("SELECT cari_id,tutar FROM hareket").fetchall(), [(first, 100)])


if __name__ == "__main__":
    unittest.main()
