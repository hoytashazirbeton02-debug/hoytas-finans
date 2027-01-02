"""Start the optional desktop sync worker after an authenticated local login."""
from datetime import datetime
import os
import re
from pathlib import Path
from queue import Empty, Queue
from threading import Thread
from tkinter import ttk
from time import monotonic
from urllib.error import HTTPError
from urllib.parse import urlsplit

from hybrid_exchange import exchange_once
from hybrid_http_relay import HTTPRelay
from hybrid_identity import replica_slot
from hybrid_inbound import ReplicaConflict

TEST_HOSTS = {"hoytas-aktarim-pilot.onrender.com", "hoytas-hibrit-api-test.onrender.com"}


def production_relay(connect, endpoint, token):
    if os.environ.get("HOYTAS_HYBRID_CAPTURE") != "1":
        raise RuntimeError("Hibrit oturum ayarı kapalı.")
    if urlsplit(endpoint).hostname in TEST_HOSTS:
        raise ValueError("İşletme kayıtları deneme sunucusuna gönderilemez.")
    relay = HTTPRelay(endpoint, token)
    with connect() as db:
        if replica_slot(db) is None:
            raise RuntimeError("Bu veritabanı için hibrit oturum kimliği oluşturulmamış.")
    return relay


def start_background_sync(app, connect, data_directory):
    endpoint = os.environ.get("HOYTAS_SYNC_URL", "").strip()
    if not endpoint:
        return
    session = getattr(app, "membership_session", None)
    offline = getattr(app, "membership_offline", False)
    token = session or os.environ.get("HOYTAS_SYNC_TOKEN", "")
    relay = None if offline else production_relay(connect, endpoint, token)
    results = Queue()
    status = ttk.Label(app, anchor="w", padding=(8, 3))
    # Reserve space before the main layout distributes the remaining height.
    packed = app.pack_slaves()
    status.pack(side="bottom", fill="x", **({"before": packed[0]} if packed else {}))
    last_sync = "—"
    pending = None

    def show_status(state):
        count = "—" if pending is None else str(pending)
        status.configure(text=f"{state}  |  Son eşitleme: {last_sync}  |  Gönderilmeyi bekleyen hareket: {count}")

    if offline:
        status.configure(text="Çevrimdışı çalışma | Merkezi giriş yapıldığında bekleyen kayıtlar eşitlenir.")
        return
    show_status("Sunucuya bağlanıyor")
    client = getattr(app, "membership_client", None)
    with connect() as db:
        primary = replica_slot(db) == 1
    publish_pending = session and client is not None and app.current_user["role"] == "Yönetici" and primary
    restore_pending = session and client is not None and not primary
    publish_retry_at = 0

    def legacy_baseline(sequence):
        if primary or client is None or not session:
            return None
        device_file = Path(data_directory) / "ortak-cihaz.txt"
        if not device_file.is_file():
            return None
        try:
            baseline = client.enroll(session, device_file.read_text(encoding="ascii"))
            with connect() as db:
                slot = replica_slot(db)
            if baseline["slot"] != slot or type(baseline["cursor"]) is not int or baseline["cursor"] < sequence:
                return None
            return baseline.get("history")
        except Exception as error:
            app._log_update_error(error)
            return None

    def run():
        nonlocal publish_pending, publish_retry_at, restore_pending
        restored = False
        if restore_pending:
            restore_pending = False
            from hybrid_enrollment import restore_enrolled_history

            try:
                restored = restore_enrolled_history(Path(data_directory) / "hoytas.db", client, session, connect)
            except Exception as error:
                app._log_update_error(error)
        try:
            result = exchange_once(connect, relay, limit=5, legacy_baseline=legacy_baseline)
            if publish_pending and result == (0, 0) and monotonic() >= publish_retry_at:
                from hybrid_enrollment import read_baseline

                try:
                    baseline = read_baseline(Path(data_directory) / "hoytas.db")
                    client.publish_baseline(token, baseline)
                    publish_pending = False
                except (OSError, ValueError, RuntimeError) as error:
                    app._log_update_error(error)
                    publish_retry_at = monotonic() + 60
        except Exception as error:
            result, sync_error = None, error
        else:
            sync_error = None

        try:
            with connect() as db:
                count = db.execute("""
                    SELECT COUNT(*) FROM hybrid_capture_batch b
                    WHERE NOT EXISTS (SELECT 1 FROM hybrid_sent_batch s WHERE s.batch_id=b.batch_id)
                """).fetchone()[0]
        except Exception:
            count = None
        results.put((result, sync_error, restored, count))

    def poll():
        nonlocal last_sync, pending
        try:
            result, error, restored, pending = results.get_nowait()
        except Empty:
            app.after(250, poll)
            return

        app._sync_worker_busy = False
        if restored or (result is not None and result[0]):
            app.refresh_all()
        if error is not None:
            try:
                with (Path(data_directory) / "senkronizasyon.log").open("a", encoding="utf-8") as handle:
                    detail = re.fullmatch(r"Local record differs: ([a-z_]+)/(\d+)", str(error)) if isinstance(error, ReplicaConflict) else None
                    safe_detail = f" {detail[1]}/{detail[2]}" if detail else ""
                    handle.write(f"{datetime.now().isoformat(timespec='seconds')} {type(error).__name__}{safe_detail}\n")
            except OSError:
                pass
            if isinstance(error, HTTPError) and error.code == 401 and getattr(app, "membership_session", None):
                show_status("Oturum sona erdi. Yeniden giriş yapın.")
                return
            if isinstance(error, HTTPError) and error.code == 403:
                show_status("Eşitleme yetki onayı bekliyor")
                return
            if isinstance(error, ReplicaConflict):
                show_status("Eşitleme çakışması — kayıtlar korundu, inceleme gerekli")
                app.after(60000, launch)
                return
            show_status("Sunucu bağlantısı bekleniyor")
            app.after(30000, launch)
            return

        received, sent = result
        last_sync = datetime.now().strftime("%H:%M:%S")
        show_status("Eşitleme sürüyor" if received >= 5 or sent >= 5 else "Bağlı")
        app.after(250 if received >= 5 or sent >= 5 else 5000, launch)

    def launch():
        if getattr(app, "_auto_update_installing", False) or getattr(app, "_update_restart_pending", False):
            app.after(1000, launch)
            return
        app._sync_worker_busy = True
        Thread(target=run, name="HOYTAS-Sync", daemon=True).start()
        app.after(250, poll)

    app.after(100, launch)
