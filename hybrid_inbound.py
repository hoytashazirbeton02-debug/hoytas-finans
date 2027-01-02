"""Apply one received business batch to a replica SQLite database."""
import hashlib
import json


from hybrid_identity import TABLES, ADDED_TABLES

TRACKED_TABLES = frozenset(TABLES)


class ReplicaConflict(RuntimeError):
    """The recipient has a different state for a row in the batch."""


def apply_batch(connect, batch_id, events, *, actor=None):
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
        for _, table, record_id, action, old_values, new_values in events:
            _apply_event(db, table, record_id, action, old_values, new_values)
        db.execute("INSERT INTO hybrid_received_batch VALUES (?,?)", (batch_id, digest))
    return "applied"


def _apply_event(db, table, record_id, action, old_values, new_values):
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
