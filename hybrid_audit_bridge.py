"""Capture opt-in desktop changes in the same SQLite transaction."""


from collections import defaultdict

from hybrid_identity import TABLES, ADDED_TABLES
import json
from uuid import uuid4


def install_capture(db, batch_id=None):
    db.execute("""CREATE TABLE IF NOT EXISTS hybrid_audit_queue (
        event_id TEXT PRIMARY KEY,
        audit_id INTEGER UNIQUE NOT NULL,
        table_name TEXT NOT NULL,
        record_id INTEGER,
        action TEXT NOT NULL,
        old_values TEXT,
        new_values TEXT
    )""")
    if batch_id is not None:
        db.create_function("hoytas_capture_batch", 0, batch_id)
        db.execute("""CREATE TABLE IF NOT EXISTS hybrid_capture_batch (
            audit_id INTEGER PRIMARY KEY,
            batch_id TEXT NOT NULL
        )""")
    capture_batch = "" if batch_id is None else """
        INSERT INTO hybrid_capture_batch(audit_id, batch_id)
        VALUES (NEW.id, hoytas_capture_batch());
    """
    tracked = ", ".join(f"'{table}'" for table in TABLES)
    # A temporary trigger keeps capture scoped to explicitly enabled connections.
    db.execute(f"""CREATE TEMP TRIGGER IF NOT EXISTS hybrid_capture
        AFTER INSERT ON main.audit_log
        WHEN NEW.table_name IN ({tracked})
        BEGIN
            INSERT INTO hybrid_audit_queue
                (event_id, audit_id, table_name, record_id, action, old_values, new_values)
            VALUES
                (lower(hex(randomblob(16))), NEW.id, NEW.table_name, NEW.record_id,
                 NEW.action,
                 CASE WHEN NEW.table_name='cari' AND json_extract(NEW.old_values,'$.arsivli')=0
                      THEN json_remove(NEW.old_values,'$.arsivli')
                      WHEN NEW.table_name='beton_satis' AND json_extract(NEW.old_values,'$.mikser_nakliye_ucreti')=0
                      THEN CASE WHEN json_type(NEW.old_values,'$.fatura_id')='null'
                                THEN json_remove(NEW.old_values,'$.mikser_nakliye_ucreti','$.fatura_id')
                                ELSE json_remove(NEW.old_values,'$.mikser_nakliye_ucreti') END
                      WHEN NEW.table_name='beton_satis' AND json_type(NEW.old_values,'$.fatura_id')='null'
                      THEN json_remove(NEW.old_values,'$.fatura_id') ELSE NEW.old_values END,
                 CASE WHEN NEW.table_name='cari' AND json_extract(NEW.new_values,'$.arsivli')=0
                      THEN json_remove(NEW.new_values,'$.arsivli')
                      WHEN NEW.table_name='beton_satis' AND json_extract(NEW.new_values,'$.mikser_nakliye_ucreti')=0
                      THEN CASE WHEN json_type(NEW.new_values,'$.fatura_id')='null'
                                THEN json_remove(NEW.new_values,'$.mikser_nakliye_ucreti','$.fatura_id')
                                ELSE json_remove(NEW.new_values,'$.mikser_nakliye_ucreti') END
                      WHEN NEW.table_name='beton_satis' AND json_type(NEW.new_values,'$.fatura_id')='null'
                      THEN json_remove(NEW.new_values,'$.fatura_id') ELSE NEW.new_values END);
            {capture_batch}
        END""")


def pending_batches(db, limit=20, *, unsent_only=False):
    """Return complete committed batches from a separate reader connection."""
    if db.in_transaction:
        raise RuntimeError("Read pending batches outside a write transaction")
    exclusion = (
        "WHERE batch_id NOT IN (SELECT batch_id FROM hybrid_sent_batch)"
        if unsent_only else ""
    )
    rows = db.execute(f"""
        WITH selected AS (
            SELECT batch_id FROM hybrid_capture_batch {exclusion}
            GROUP BY batch_id ORDER BY MIN(audit_id) LIMIT ?
        )
        SELECT b.batch_id, q.event_id, q.table_name, q.record_id,
               q.action, q.old_values, q.new_values
        FROM selected s
        JOIN hybrid_capture_batch b ON b.batch_id = s.batch_id
        JOIN hybrid_audit_queue q ON q.audit_id = b.audit_id
        ORDER BY q.audit_id
    """, (limit,))
    batches = defaultdict(list)
    for batch_id, *event in rows:
        batches[batch_id].append(tuple(event))
    return list(batches.items())

def seed_extended_tables(db):
    """Queue one read-only snapshot of previously local-only rows on the primary.
    Commit the marker and outbox together; never delete or rewrite a business row.
    """
    if db.hybrid_slot != 1:
        return
    if db.execute("SELECT 1 FROM sqlite_master WHERE type='table' AND name='hybrid_extended_seed'").fetchone():
        if db.execute("SELECT 1 FROM hybrid_extended_seed WHERE version=1").fetchone():
            return
    db.execute("BEGIN IMMEDIATE")
    try:
        db.execute("CREATE TABLE IF NOT EXISTS hybrid_extended_seed (version INTEGER PRIMARY KEY)")
        if db.execute("SELECT 1 FROM hybrid_extended_seed WHERE version=1").fetchone():
            db.commit()
            return
        # Capture is installed, but an initial snapshot must not become an undoable
        # business operation. Insert queue entries directly, with their audit provenance.
        db.execute("DROP TRIGGER IF EXISTS temp.hybrid_capture")
        for table in ADDED_TABLES:
            cursor = db.execute(f"SELECT * FROM {table} ORDER BY id")
            columns = [item[0] for item in cursor.description]
            batch = None
            for index, values in enumerate(cursor.fetchall()):
                if index % 200 == 0:
                    batch = uuid4().hex
                record = dict(zip(columns, values))
                snapshot = json.dumps(record, ensure_ascii=False, allow_nan=False)
                audit = db.execute("""INSERT INTO audit_log(actor,table_name,record_id,action,new_values)
                    VALUES('Başlangıç eşitlemesi',?,?,'INSERT',?)""",
                    (table,record["id"],snapshot)).lastrowid
                db.execute("""INSERT INTO hybrid_audit_queue
                    (event_id,audit_id,table_name,record_id,action,old_values,new_values)
                    VALUES(?,?,?,?,'INSERT',NULL,?)""",
                    (uuid4().hex,audit,table,record["id"],snapshot))
                db.execute("INSERT INTO hybrid_capture_batch VALUES(?,?)",(audit,batch))
        db.execute("INSERT INTO hybrid_extended_seed VALUES(1)")
        db.commit()
    except BaseException:
        db.rollback()
        raise
    finally:
        install_capture(db, db.capture_batch_id)
