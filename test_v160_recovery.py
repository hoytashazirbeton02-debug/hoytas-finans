"""Safe historical replay, genuine conflicts, automatic downloads and installation package validation."""
import hashlib
import io
import json
import os
from pathlib import Path
import sqlite3
import tempfile
import unittest
import urllib.request
import zipfile
from unittest.mock import patch

from hybrid_exchange import exchange_once
from hybrid_inbound import ReplicaConflict
from hybrid_auto_update import fetch_live_update
from HOYTAS_Kurulum import extract_verified_package, REQUIRED

class DB(sqlite3.Connection):
    def __exit__(self,*args):
        try:
            return super().__exit__(*args)
        finally:
            self.close()

class Relay:
    def __init__(self,batches):
        self.batches=batches
        self.pushed=[]
    def pull(self,cursor,limit):
        return [x for x in self.batches if x[0]>cursor][:limit]
    def push(self,batch,events):
        self.pushed.append((batch,events))
        return batch

def event(eid,id,before,after):
    def snapshot(value):
        return json.dumps({"id":id,"unvan":value,"arsivli":0}) if value is not None else None
    return (eid,"cari",id,"INSERT" if before is None else "DELETE" if after is None else "UPDATE",snapshot(before),snapshot(after))

class Recovery(unittest.TestCase):
    def setUp(self):
        self.tmp=tempfile.TemporaryDirectory()
        self.path=Path(self.tmp.name)/"test.db"
        with self.connect() as db:
            db.executescript("""
                CREATE TABLE cari(id INTEGER PRIMARY KEY,unvan TEXT,arsivli INTEGER);
                CREATE TABLE hybrid_capture_batch(audit_id INTEGER PRIMARY KEY,batch_id TEXT);
                CREATE TABLE hybrid_audit_queue(event_id TEXT,audit_id INTEGER,table_name TEXT,record_id INTEGER,action TEXT,old_values TEXT,new_values TEXT);
                INSERT INTO cari VALUES(1,'B',0);
                INSERT INTO cari VALUES(2,'Yerel',0);
            """)
    def tearDown(self):
        self.tmp.cleanup()
    def connect(self):
        return sqlite3.connect(self.path,factory=DB)
    def queue(self,id,before,after):
        e=event("local",id,before,after)
        with self.connect() as db:
            db.execute("INSERT INTO hybrid_capture_batch VALUES(1,'localbatch')")
            db.execute("INSERT INTO hybrid_audit_queue VALUES(?,1,?,?,?,?,?)",e)
    def test_replay_with_later_local_edit(self):
        self.queue(1,'B','C')
        with self.connect() as db:
            db.execute("UPDATE cari SET unvan='C' WHERE id=1")
        relay=Relay([(260,'one',[event('a',1,None,'A')]),(271,'two',[event('b',1,'A','B')])])
        self.assertEqual(exchange_once(self.connect,relay), (2,0))
        with self.connect() as db:
            self.assertEqual(db.execute("SELECT sequence FROM hybrid_exchange_cursor").fetchone(),(271,))
            self.assertEqual(db.execute("SELECT unvan FROM cari WHERE id=1").fetchone(),('C',))
            self.assertEqual(db.execute("SELECT count(*) FROM hybrid_received_batch").fetchone(),(2,))
            self.assertEqual(db.execute("SELECT count(*) FROM hybrid_sent_batch").fetchone(),(0,))
        self.assertEqual(exchange_once(self.connect,relay),(0,1))
        self.assertEqual(relay.pushed[0][0],"localbatch")
    def test_real_conflict_never_advances_or_discards(self):
        self.queue(1,'Original','B')
        relay=Relay([(260,'one',[event('a',1,None,'A')]),(271,'two',[event('b',1,'A','Server')])])
        with self.assertRaises(ReplicaConflict):
            exchange_once(self.connect,relay)
        with self.connect() as db:
            self.assertEqual(db.execute("SELECT sequence FROM hybrid_exchange_cursor").fetchone(),(0,))
            self.assertEqual(db.execute("SELECT unvan FROM cari WHERE id=1").fetchone(),('B',))
            self.assertEqual(db.execute("SELECT count(*) FROM hybrid_sent_batch").fetchone(),(0,))
            self.assertEqual(db.execute("SELECT count(*) FROM hybrid_capture_batch").fetchone(),(1,))
        self.assertEqual(relay.pushed,[])
    def test_replay_unrelated_pending_is_preserved(self):
        self.queue(2,None,'Yerel')
        relay=Relay([(260,'one',[event('a',1,None,'A')]),(271,'two',[event('b',1,'A','B')])])
        self.assertEqual(exchange_once(self.connect,relay),(2,0))
        self.assertEqual(exchange_once(self.connect,relay),(0,1))

class AutoUpdate(unittest.TestCase):
    def test_checksum_and_version(self):
        payload=b"package"
        m={"channel":"hoytas-canli","version":160,"package_url":"https://github.com/hoytashazirbeton02-debug/hoytas-finans/archive/"+"a"*40+".zip","sha256":hashlib.sha256(payload).hexdigest()}
        with tempfile.TemporaryDirectory() as tmp:
            def opener(req,timeout):
                return io.BytesIO(json.dumps(m).encode() if req.full_url.endswith("manifest") else payload)
            request=urllib.request.Request("https://example.com/manifest")
            version,path=fetch_live_update(request,tmp,159,opener=opener)
            self.assertEqual((version,path.read_bytes()),(160,payload))
            path.unlink()
            self.assertIsNone(fetch_live_update(request,tmp,160,opener=opener))
            m["sha256"]="0"*64
            with self.assertRaises(ValueError):
                fetch_live_update(request,tmp,159,opener=opener)
            self.assertEqual(list(Path(tmp).iterdir()),[])
    def test_installer_rejects_database_and_traversal(self):
        with tempfile.TemporaryDirectory() as tmp:
            path=Path(tmp)/"p.zip"
            for bad in ("root/hoytas.db","root/../bad"):
                with zipfile.ZipFile(path,"w") as z:
                    for name in REQUIRED:
                        z.writestr("root/"+name,"test")
                    z.writestr(bad,"test")
                with self.assertRaises(ValueError):
                    extract_verified_package(path,Path(tmp)/"stage",160)
if __name__=="__main__":
    unittest.main()
