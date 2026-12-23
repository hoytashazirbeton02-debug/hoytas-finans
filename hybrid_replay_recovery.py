"""Prove already-integrated server history before moving a stale replica cursor.

No business row is changed. An exact, continuous chain of local unsent edits
may overlay the server's latest snapshot; those edits remain in the outbox.
If any row cannot be proved, abort without advancing or acknowledging anything.
"""
import hashlib
import json
from hybrid_inbound import _snapshot, ReplicaConflict, TRACKED_TABLES


def _digest(events):
    return hashlib.sha256(json.dumps(events, ensure_ascii=False, allow_nan=False,
                                     separators=(",", ":")).encode()).hexdigest()


def recover_replayed_prefix(connect, relay, cursor, *, max_batches=100):
    pull = getattr(relay, "pull_with_actors", relay.pull)
    pages = []
    previous = cursor
    while len(pages) < max_batches:
        size = min(5, max_batches-len(pages))
        page = pull(previous, size)
        if len(page) > size:
            raise ValueError("Invalid relay page")
        for item in page:
            sequence, batch_id, events, *_ = item
            if type(sequence) is not int or sequence <= previous or not events:
                raise ValueError("Invalid relay recovery order")
            previous = sequence
            pages.append((sequence, batch_id, events))
        if len(page) < size:
            break
    else:
        return 0  # no proven server head
    if not pages:
        return 0
    with connect() as db:
        db.execute("BEGIN IMMEDIATE")
        if db.execute("SELECT sequence FROM hybrid_exchange_cursor WHERE singleton=1").fetchone() != (cursor,):
            return 0
        db.execute("""CREATE TABLE IF NOT EXISTS hybrid_received_batch
                      (batch_id TEXT PRIMARY KEY,digest TEXT NOT NULL)""")
        states = {}
        columns_cache = {}
        for _, batch_id, events in pages:
            if db.execute("SELECT 1 FROM hybrid_capture_batch WHERE batch_id=? LIMIT 1",(batch_id,)).fetchone():
                return 0  # existing own-batch acknowledgement must take its normal path
            receipt = db.execute("SELECT digest FROM hybrid_received_batch WHERE batch_id=?",(batch_id,)).fetchone()
            if receipt and receipt[0] != _digest(events):
                raise ReplicaConflict("Batch identifier reused with different content")
            for _, table, record_id, action, old, new in events:
                if table not in TRACKED_TABLES or type(record_id) is not int or record_id <= 0:
                    raise ValueError("Invalid relay record")
                if table not in columns_cache:
                    columns_cache[table] = [r[1] for r in db.execute(f"PRAGMA table_info({table})")]
                columns = columns_cache[table]
                before = _snapshot(old, columns,record_id,table)
                after = _snapshot(new, columns,record_id,table)
                if {"INSERT":(False,True),"UPDATE":(True,True),"DELETE":(True,False)}.get(action) != (before is not None,after is not None):
                    raise ValueError("Invalid relay event")
                key = (table,record_id)
                # Inconsistent server history can never justify fast-forwarding.
                if key in states and states[key] != before:
                    return 0
                states[key] = after
        for (table, record_id), server_final in states.items():
            columns = columns_cache[table]
            row = db.execute(f"SELECT * FROM {table} WHERE id=?",(record_id,)).fetchone()
            current = dict(zip(columns,row)) if row is not None else None
            expected = server_final
            pending = db.execute("""SELECT q.old_values,q.new_values,q.action
                FROM hybrid_audit_queue q JOIN hybrid_capture_batch b ON b.audit_id=q.audit_id
                WHERE q.table_name=? AND q.record_id=? AND NOT EXISTS
                    (SELECT 1 FROM hybrid_sent_batch s WHERE s.batch_id=b.batch_id)
                ORDER BY q.audit_id""",(table,record_id))
            for old,new,action in pending:
                before = _snapshot(old,columns,record_id,table)
                after = _snapshot(new,columns,record_id,table)
                if before != expected or {"INSERT":(False,True),"UPDATE":(True,True),"DELETE":(True,False)}.get(action) != (before is not None,after is not None):
                    return 0
                expected = after
            if current != expected:
                return 0
        # Receipt and cursor are committed together, with no business edits/outbox deletes.
        for _,batch_id,events in pages:
            db.execute("INSERT OR IGNORE INTO hybrid_received_batch VALUES (?,?)",(batch_id,_digest(events)))
        db.execute("UPDATE hybrid_exchange_cursor SET sequence=? WHERE singleton=1",(previous,))
    return len(pages)
