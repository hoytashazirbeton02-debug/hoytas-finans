"""Apply one received business batch to a replica SQLite database."""
import hashlib
import json


from hybrid_identity import TABLES, ADDED_TABLES, BLOCK, replica_slot

TRACKED_TABLES = frozenset(TABLES)


class ReplicaConflict(RuntimeError):
    """The recipient has a different state for a row in the batch."""


def apply_batch(connect, batch_id, events, *, actor=None, seed_history=None):
    """Accept a full batch or roll it back, preserving local edits on conflict."""
    if not isinstance(batch_id, str) or not batch_id or not events:
        raise ValueError("Batch ID and events required")
    encoded = json.dumps(events, ensure_ascii=False, allow_nan=False, separators=(",", ":"))
    digest = hashlib.sha256(encoded.encode()).hexdigest()
    with connect() as db:
        db.execute("BEGIN IMMEDIATE")
        db.execute("""CREATE TABLE IF NOT EXISTS hybrid_received_batch (
            batch_id TEXT PRIMARY KEY,
            digest TEXT NOT NULL
        )""")
        receipt = db.execute("SELECT digest FROM hybrid_received_batch WHERE batch_id=?", (batch_id,)).fetchone()
        if receipt is not None:
            if receipt[0] != digest:
                raise ReplicaConflict("Batch identifier reused with different content")
            return "duplicate"

        # Capture is connection-local. Keep the application audit history without re-queuing remote changes.
        db.execute("DROP TRIGGER IF EXISTS temp.hybrid_capture")
        db.execute("DROP TRIGGER IF EXISTS temp.hoytas_operation_capture")
        if actor is not None:
            db.create_function("hoytas_actor", 0, lambda: actor)
        seed = _verified_legacy_seed(db, events, seed_history) if seed_history is not None else False
        for _, table, record_id, action, old_values, new_values in events:
            _apply_event(db, table, record_id, action, old_values, new_values,
                         seed_batch=batch_id if seed else None)
        db.execute("INSERT INTO hybrid_received_batch VALUES (?,?)", (batch_id, digest))
    return "applied"


def _verified_legacy_seed(db, events, history):
    """Only admin-published, unchanged, legacy initial snapshots may reconcile.
    Never resolve ordinary updates or pending edits by replacing local rows.
    """
    if replica_slot(db) in (None, 1) or not isinstance(history, dict):
        return False
    tables = {event[1] for event in events}
    if len(tables) != 1:
        return False
    table = next(iter(tables))
    if table not in ("personel", "maas_odeme", "personel_puantaj"):
        return False
    records = history.get(table)
    if not isinstance(records, list):
        return False
    reference = {row["id"]: row for row in records}
    for _, _, record_id, action, old, new in events:
        if (type(record_id) is not int or not 0 < record_id < BLOCK
                or action != "INSERT" or old is not None
                or record_id not in reference or json.loads(new) != reference[record_id]):
            return False
    # Any outstanding local edit in these linked tables requires manual review.
    if db.execute("""SELECT 1 FROM hybrid_audit_queue q
        JOIN hybrid_capture_batch b ON b.audit_id=q.audit_id
        WHERE q.table_name IN ('personel','maas_odeme','personel_puantaj','puantaj_onay')
        AND NOT EXISTS (SELECT 1 FROM hybrid_sent_batch s WHERE s.batch_id=b.batch_id)
        LIMIT 1""").fetchone():
        return False
    return True


def _reconcile_legacy_row(db, batch_id, table, record_id, current, after, columns):
    if current is None or after is None:
        return False
    # Do not attach another person's financial history to a reused local ID.
    if table == "personel":
        def normalized(name):
            return " ".join(str(name or "").casefold().replace("i\u0307", "i").replace("ı", "i").split())
        if not normalized(current["ad"]) or normalized(current["ad"]) != normalized(after["ad"]):
            return False
        if any(normalized(name) == normalized(after["ad"]) for (name,) in
               db.execute("SELECT ad FROM personel WHERE id<>?", (record_id,))):
            return False
    else:
        keys = ("personel_id", "tarih", "donem", "islem_turu") if table == "maas_odeme" else ("personel_id", "tarih")
        if any(current.get(key) != after.get(key) for key in keys):
            return False
    # Keep the prior, exact local record in a local-only recovery archive.
    # The archive and row update commit with the received-batch receipt.
    db.execute("""CREATE TABLE IF NOT EXISTS hybrid_legacy_recovery (
        batch_id TEXT NOT NULL, table_name TEXT NOT NULL, record_id INTEGER NOT NULL,
        previous_json TEXT NOT NULL, primary_json TEXT NOT NULL,
        PRIMARY KEY(batch_id,table_name,record_id))""")
    db.execute("INSERT INTO hybrid_legacy_recovery VALUES (?,?,?,?,?)",
               (batch_id, table, record_id, json.dumps(current,ensure_ascii=False),
                json.dumps(after,ensure_ascii=False)))
    edited = [column for column in columns if column != "id"]
    db.execute(f"UPDATE {table} SET " + ",".join(f'"{column}"=?' for column in edited) + " WHERE id=?",
               [after[column] for column in edited] + [record_id])
    return True


def _apply_event(db, table, record_id, action, old_values, new_values, *, seed_batch=None):
    if table not in TRACKED_TABLES or type(record_id) is not int or record_id <= 0:
        raise ValueError("Invalid table or record ID")
    columns = [row[1] for row in db.execute(f"PRAGMA table_info({table})")]
    before = _snapshot(old_values, columns, record_id, table)
    after = _snapshot(new_values, columns, record_id, table)
    states = {"INSERT": (False, True), "UPDATE": (True, True), "DELETE": (True, False)}
    if states.get(action) != (before is not None, after is not None):
        raise ValueError("Invalid operation snapshots")

    row = db.execute(f"SELECT * FROM {table} WHERE id=?", (record_id,)).fetchone()
    current = dict(zip(columns, row)) if row is not None else None
    # Legacy baseline history can already contain exactly the primary's row.
    # Identical initial inserts are no-ops; differing data remains a conflict.
    if table in ADDED_TABLES and action == "INSERT" and current == after:
        return
    if current != before:
        if seed_batch and _reconcile_legacy_row(db, seed_batch, table, record_id, current, after, columns):
            return
        raise ReplicaConflict(f"Local record differs: {table}/{record_id}")

    if action == "INSERT" and table in ("personel_puantaj", "puantaj_onay"):
        period = "tarih" if table == "personel_puantaj" else "donem"
        match = db.execute(f"SELECT id FROM {table} WHERE personel_id=? AND {period}=?",
                           (after["personel_id"], after[period])).fetchone()
        if match is not None:
            raise ReplicaConflict(f"Local record differs: {table}/{match[0]}")

    if table == "cek" and after and (before is None or any(
            before.get(k) != after.get(k) for k in ("cek_no","banka","banka_kodu"))):
        # Offline replicas may independently enter the same cheque with different IDs.
        # Reject the entire incoming batch rather than duplicate its cari movement.
        from hybrid_cheque_bordro import check_duplicate
        if (after.get("cek_no") or "").strip():
            try:
                check_duplicate(db,after["cek_no"],after.get("banka"),after.get("banka_kodu"),exclude=record_id)
            except ValueError as exc:
                raise ReplicaConflict(str(exc)) from exc

    if action == "INSERT":
        names = ", ".join(f'"{column}"' for column in columns)
        placeholders = ", ".join("?" for _ in columns)
        db.execute(f"INSERT INTO {table} ({names}) VALUES ({placeholders})",
                   [after[column] for column in columns])
    elif action == "UPDATE":
        edited_columns = [column for column in columns if column != "id"]
        assignments = ", ".join(f'"{column}"=?' for column in edited_columns)
        db.execute(f"UPDATE {table} SET {assignments} WHERE id=?",
                   [after[column] for column in edited_columns] + [record_id])
    else:
        db.execute(f"DELETE FROM {table} WHERE id=?", (record_id,))


def _snapshot(value, columns, record_id, table):
    if value is None:
        return None
    snapshot = json.loads(value)
    if (table == "banka_hareket" and isinstance(snapshot, dict) and "karsi_taraf" in columns
            and snapshot.keys() == set(columns) - {"karsi_taraf"}):
        snapshot["karsi_taraf"] = ""
    if (table == "fatura" and isinstance(snapshot, dict) and "belge_bilgileri" in columns
            and snapshot.keys() == set(columns) - {"belge_bilgileri"}):
        snapshot["belge_bilgileri"] = "{}"
    if (table == "cari" and isinstance(snapshot, dict) and "arsivli" in columns
            and snapshot.keys() == set(columns) - {"arsivli"}):
        snapshot["arsivli"] = 0
    if table == "beton_satis" and isinstance(snapshot, dict):
        for column, default in (("mikser_nakliye_ucreti", 0), ("fatura_id", None)):
            if column in columns:
                snapshot.setdefault(column, default)
    if not isinstance(snapshot, dict) or snapshot.keys() != set(columns) or snapshot["id"] != record_id:
        raise ValueError("Invalid row snapshot")
    return snapshot
