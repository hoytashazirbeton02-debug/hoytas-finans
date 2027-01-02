"""Two legacy devices, primary backfill, later two-way changes and conflict safety."""
from datetime import date
import os
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch

import hoytas as h
from hybrid_identity import configure_identity, ADDED_TABLES, BLOCK
from hybrid_audit_bridge import pending_batches
from hybrid_inbound import apply_batch, ReplicaConflict
from hybrid_exchange import exchange_once
from hybrid_relay_server import validate_batch


class Relay:
    def __init__(self):
        self.batches = []
    def pull(self, after, limit):
        return [item for item in self.batches if item[0] > after][:limit]
    def push(self, batch, events):
        validate_batch({"batch_id": batch, "events": events})
        if not any(item[1] == batch for item in self.batches):
            self.batches.append((len(self.batches)+1, batch, events))
        return batch


class PersonnelSyncTest(unittest.TestCase):
    def test_legacy_seed_and_bidirectional_attendance(self):
        with TemporaryDirectory() as folder, patch.dict(os.environ, {"HOYTAS_HYBRID_CAPTURE":"0"}):
            main, other = (Path(folder)/name for name in ("main.db","other.db"))
            for path in (main, other):
                with h.connect(path) as db:
                    db.execute("INSERT INTO personel(id,ad,maas) VALUES(1,'Örnek',30000)")
                    if path == main:
                        db.execute("""INSERT INTO personel_puantaj
                            (id,personel_id,tarih,durum,baslangic,bitis,mola,normal_dakika,net_dakika,mesai_dakika,manuel_mesai_dakika)
                            VALUES(1,1,'2026-12-07','Çalıştı','08:00','18:00',0,600,720,120,120)""")
                        h.save_puantaj_approval(db,1,date(2026,12,1),hourly="150")
                        db.execute("INSERT INTO stok(id,ad,miktar) VALUES(1,'Test',5)")
                        db.execute("INSERT INTO stok_hareket(id,tarih,stok_id,yon,miktar) VALUES(1,'2026-12-07',1,'Giriş',5)")
                    configure_identity(db, 1 if path == main else 3)
            os.environ["HOYTAS_HYBRID_CAPTURE"]="1"
            a, b = lambda:h.connect(main), lambda:h.connect(other)
            relay=Relay()
            for i in range(8):
                exchange_once(a,relay,limit=5)
                exchange_once(b,relay,limit=5)
            # Primary data remains identical; secondary received history, hours,
            # linked payment and stock without re-queuing or duplicate payments.
            for table in ADDED_TABLES:
                with a() as x, b() as y:
                    self.assertEqual(x.execute(f"SELECT * FROM {table} ORDER BY id").fetchall(),
                                     y.execute(f"SELECT * FROM {table} ORDER BY id").fetchall(), table)
            with b() as db:
                self.assertEqual(db.execute("SELECT mesai_dakika FROM personel_puantaj").fetchone(),(120,))
                self.assertEqual(db.execute("SELECT tutar FROM maas_odeme").fetchone(),(300,))
                self.assertEqual(pending_batches(db),[])
                new = db.insert_shared("""INSERT INTO personel_puantaj
                    (personel_id,tarih,durum,baslangic,bitis,mola,normal_dakika,net_dakika,mesai_dakika,manuel_mesai_dakika)
                    VALUES(1,'2027-01-02','Çalıştı','08:00','18:00',0,600,690,90,90)""",()).lastrowid
                self.assertEqual(new, 3*BLOCK+1)
            exchange_once(b,relay)
            exchange_once(a,relay)
            with a() as db:
                self.assertEqual(db.execute("SELECT mesai_dakika FROM personel_puantaj WHERE id=?",(new,)).fetchone(),(90,))
                db.execute("UPDATE personel_puantaj SET mesai_dakika=60, manuel_mesai_dakika=60,net_dakika=660 WHERE id=?",(new,))
            exchange_once(a,relay)
            exchange_once(b,relay)
            with b() as db:
                self.assertEqual(db.execute("SELECT mesai_dakika FROM personel_puantaj WHERE id=?",(new,)).fetchone(),(60,))
                db.execute("DELETE FROM personel_puantaj WHERE id=?",(new,))
            exchange_once(b,relay)
            exchange_once(a,relay)
            with a() as db:
                self.assertIsNone(db.execute("SELECT id FROM personel_puantaj WHERE id=?",(new,)).fetchone())
                self.assertEqual(db.execute("SELECT count(*) FROM hybrid_extended_seed").fetchone(),(1,))
                h.save_puantaj_approval(db,1,date(2026,12,1),revoke=True)
            exchange_once(a,relay)
            exchange_once(b,relay)
            with b() as db:
                self.assertEqual(db.execute("SELECT count(*) FROM puantaj_onay").fetchone(),(0,))
                self.assertEqual(db.execute("SELECT count(*) FROM maas_odeme").fetchone(),(0,))

    def test_different_existing_row_is_not_overwritten(self):
        with TemporaryDirectory() as folder, patch.dict(os.environ,{"HOYTAS_HYBRID_CAPTURE":"0"}):
            a,b=(Path(folder)/name for name in ("a.db","b.db"))
            for slot,path,amount in [(1,a,30000),(3,b,40000)]:
                with h.connect(path) as db:
                    db.execute("INSERT INTO personel(id,ad,maas) VALUES(1,'Örnek',?)",(amount,))
                    configure_identity(db,slot)
            os.environ["HOYTAS_HYBRID_CAPTURE"]="1"
            with h.connect(a) as db:
                [seed]=pending_batches(db)
            with self.assertRaises(ReplicaConflict):
                apply_batch(lambda:h.connect(b),*seed)
            with h.connect(b) as db:
                self.assertEqual(db.execute("SELECT maas FROM personel").fetchone(),(40000,))


class LegacySeedRepairTest(unittest.TestCase):
    def test_verified_primary_snapshot_repairs_stale_staff_and_sync_continues(self):
        import json
        with TemporaryDirectory() as folder, patch.dict(os.environ,{"HOYTAS_HYBRID_CAPTURE":"0"}):
            a,b=(Path(folder)/name for name in ("a.db","b.db"))
            for slot,path,amount in [(1,a,30000),(3,b,40000)]:
                with h.connect(path) as db:
                    db.execute("INSERT INTO personel(id,ad,maas) VALUES(1,'Örnek',?)",(amount,))
                    if slot==1:
                        db.execute("""INSERT INTO personel_puantaj VALUES
                           (1,1,'2027-01-02','Çalıştı','08:00','18:00',0,600,690,90,90)""")
                    configure_identity(db,slot)
            os.environ["HOYTAS_HYBRID_CAPTURE"]="1"
            relay=Relay()
            exchange_once(lambda:h.connect(a),relay)
            history={}
            for _,_,events in relay.batches:
                for _,table,_,_,_,new in events:
                    history.setdefault(table,[]).append(json.loads(new))
            with self.assertRaises(ReplicaConflict):
                exchange_once(lambda:h.connect(b),relay)
            exchange_once(lambda:h.connect(b),relay,legacy_baseline=lambda seq:history)
            with h.connect(b) as db:
                self.assertEqual(db.execute("SELECT maas FROM personel").fetchone(),(30000,))
                self.assertEqual(db.execute("SELECT mesai_dakika FROM personel_puantaj").fetchone(),(90,))
                old=db.execute("SELECT previous_json FROM hybrid_legacy_recovery").fetchone()[0]
                self.assertEqual(json.loads(old)["maas"],40000)
                self.assertEqual(pending_batches(db),[])

    def test_wrong_identity_or_unverified_primary_stays_blocked(self):
        import json
        for name,verified in (("Başka kişi",True),("Örnek",False)):
            with TemporaryDirectory() as folder, patch.dict(os.environ,{"HOYTAS_HYBRID_CAPTURE":"0"}):
                a,b=(Path(folder)/n for n in ("a.db","b.db"))
                for slot,path,amount,person in [(1,a,30000,"Örnek"),(3,b,40000,name)]:
                    with h.connect(path) as db:
                        db.execute("INSERT INTO personel(id,ad,maas) VALUES(1,?,?)",(person,amount))
                        configure_identity(db,slot)
                os.environ["HOYTAS_HYBRID_CAPTURE"]="1"
                relay=Relay()
                exchange_once(lambda:h.connect(a),relay)
                history={"personel":[json.loads(relay.batches[0][2][0][-1])]}
                if not verified:
                    history["personel"][0]["maas"]=123
                with self.assertRaises(ReplicaConflict):
                    exchange_once(lambda:h.connect(b),relay,legacy_baseline=lambda seq:history)
                with h.connect(b) as db:
                    self.assertEqual(db.execute("SELECT ad,maas FROM personel").fetchone(),(name,40000))
                    self.assertEqual(db.execute("SELECT sequence FROM hybrid_exchange_cursor").fetchone(),(0,))

    def test_pending_local_edit_is_never_replaced(self):
        import json
        with TemporaryDirectory() as folder, patch.dict(os.environ,{"HOYTAS_HYBRID_CAPTURE":"0"}):
            a,b=(Path(folder)/n for n in ("a.db","b.db"))
            for slot,path in ((1,a),(3,b)):
                with h.connect(path) as db:
                    db.execute("INSERT INTO personel(id,ad,maas) VALUES(1,'Örnek',30000)")
                    configure_identity(db,slot)
            os.environ["HOYTAS_HYBRID_CAPTURE"]="1"
            with h.connect(b) as db:
                db.execute("UPDATE personel SET maas=50000 WHERE id=1")
            relay=Relay()
            exchange_once(lambda:h.connect(a),relay)
            history={"personel":[json.loads(relay.batches[0][2][0][-1])]}
            # Existing replay proof may acknowledge an exact pending overlay;
            # regardless, the pending edit must never be overwritten.
            try:
                exchange_once(lambda:h.connect(b),relay,legacy_baseline=lambda seq:history)
            except ReplicaConflict:
                pass
            with h.connect(b) as db:
                self.assertEqual(db.execute("SELECT maas FROM personel").fetchone(),(50000,))
                self.assertEqual(len(pending_batches(db)),1)

if __name__=="__main__":
    unittest.main()
