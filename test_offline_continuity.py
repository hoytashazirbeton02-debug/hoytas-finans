"""Rehearse offline access, financial writes, replay and backup on test data."""
from contextlib import nullcontext
from datetime import datetime, timedelta, timezone
import json
import os
from pathlib import Path
import sqlite3
import sys
from tkinter import ttk

from types import MethodType, SimpleNamespace
from unittest.mock import patch

import hoytas as h
from hybrid_audit_bridge import pending_batches
from hybrid_exchange import exchange_once
from hybrid_desktop_membership import sign_in
from hybrid_membership_client import MembershipClient
from hybrid_runtime import start_background_sync
from hybrid_identity import configure_identity
from hybrid_inbound import apply_batch
from hybrid_offline_login import OfflineLogin
from login_memory import protect


def verify(*, desktop=False):
    assert h.ISOLATED_PROFILE_DIR
    primary = Path(h.DB_PATH)
    secondary = primary.with_name("secondary.db")
    with patch.dict(os.environ, {"HOYTAS_HYBRID_CAPTURE": "0"}):
        for path, slot in ((primary, 1), (secondary, 2)):
            with h.connect(path) as db:
                db.execute("INSERT INTO cari(id,tur,unvan,created_at) VALUES(1,'Müşteri','Deneme','2026-12-02')")
                configure_identity(db, slot)

    admin = {"username": "deneme-admin", "role": "admin", "session": "central-session"}
    endpoint = "https://offline-test.invalid"
    offline = OfflineLogin(primary, endpoint)

    def fake_protect(data, *, decrypt=False):
        # Windows DPAPI is supplied by the OS in production.
        return bytes(byte ^ 0xA5 for byte in data)

    def rejects(cache, username, password):
        try:
            cache.login(username, password)
        except RuntimeError:
            return
        raise AssertionError("Invalid offline credentials accepted")

    cipher = protect if os.name == "nt" else fake_protect
    protection = nullcontext() if os.name == "nt" else patch("hybrid_offline_login.protect", cipher)
    with protection:
        rejects(offline, admin["username"], "test-password")
        offline.remember({"username": "member", "role": "member", "session": None}, "test-password")
        assert not offline.path.exists()
        offline.remember(admin, "test-password")
        payload = json.loads(cipher(offline.path.read_bytes(), decrypt=True))
        assert "central-session" not in repr(payload) and "test-password" not in repr(payload)
        rejects(offline, admin["username"], "wrong-password")
        rejects(OfflineLogin(primary, "https://other.invalid"), admin["username"], "test-password")
        payload["time"] = (datetime.now(timezone.utc) - timedelta(days=29)).isoformat()
        offline.path.write_bytes(cipher(json.dumps(payload).encode()))
        assert offline.login(admin["username"], "test-password")["role"] == "admin"
        payload["time"] = (datetime.now(timezone.utc) - timedelta(days=31)).isoformat()
        offline.path.write_bytes(cipher(json.dumps(payload).encode()))
        rejects(offline, admin["username"], "test-password")
        member = {"username": "deneme-member", "role": "member", "session": "central-session"}
        second_offline = OfflineLogin(secondary, endpoint)
        second_offline.remember(member, "test-password")
        assert second_offline.login(member["username"], "test-password") == {"username": member["username"], "role": "member", "session": None}
        rejects(second_offline, admin["username"], "test-password")
        entry = json.loads(cipher(second_offline.path.read_bytes(), decrypt=True))
        for bad_role in ("owner", "", None):
            entry["role"] = bad_role
            second_offline.path.write_bytes(cipher(json.dumps(entry).encode()))
            rejects(second_offline, member["username"], "test-password")
        offline.remember(admin, "test-password")
        account = OfflineLogin(primary, endpoint).login(admin["username"], "test-password")
        assert account == {"username": admin["username"], "role": "admin", "session": None}

    if desktop:
        verify_desktop(account, endpoint)

    h.APP_CURRENT_USER = account["username"]
    app = SimpleNamespace(_resolve_site=lambda _: None, _refresh_selected_module=lambda: None,
                          current_user=account)
    app._prompt_for_cari = MethodType(h.HoytasApp._prompt_for_cari, app)
    app.prompt = lambda *_: dict(
        tarih="2026-12-02", cari="1 - Deneme", santiye="", beton_cinsi="C30", m3="10", fiyat="100",
        pompa_ucreti="0", mikser_nakliye_ucreti="0", durum="Vadeli", aciklama="Prova")
    with patch.object(h.messagebox, "showerror") as errors, patch.object(h.messagebox, "showinfo"):
        h.HoytasApp.add_beton(app)
        app.prompt = lambda *_: dict(tarih="2026-12-02", tutar="250", yontem="Nakit", aciklama="Prova")
        h.HoytasApp.cari_tahsilat(app, (1, "Deneme"))
        errors.assert_not_called()
    with h.connect() as db:
        batches = pending_batches(db)
    assert len(batches) == 2
    uploaded = {}

    def pull(after, limit):
        return [(seq, batch_id, events) for seq, (batch_id, events)
                in enumerate(uploaded.items(), 1) if seq > after][:limit]

    def push(batch_id, events):
        assert uploaded.setdefault(batch_id, events) == events
        return batch_id

    relay = SimpleNamespace(pull=pull, push=push)
    assert exchange_once(h.connect, relay) == (0, 2)
    connect_secondary = lambda: h.connect(secondary)
    assert exchange_once(connect_secondary, relay) == (2, 0)
    assert exchange_once(h.connect, relay) == (2, 0)
    assert exchange_once(connect_secondary, relay) == (0, 0)
    for batch in batches:
        assert apply_batch(connect_secondary, *batch) == "duplicate"

    backup = Path(h.HoytasApp._create_backup_file(app))
    restored = backup.with_name("restore.db")
    with sqlite3.connect(backup.as_uri() + "?mode=ro", uri=True) as source, sqlite3.connect(restored) as copy:
        source.backup(copy)
    for path in (primary, secondary, restored):
        with sqlite3.connect(path.as_uri() + "?mode=ro", uri=True) as db:
            assert db.execute("PRAGMA integrity_check").fetchone() == ("ok",)
            assert not db.execute("PRAGMA foreign_key_check").fetchall()
            assert db.execute("SELECT miktar_m3, toplam FROM beton_satis").fetchall() == [(10, 1000)]
            assert db.execute("SELECT tutar FROM nakit_kasa").fetchall() == [(250,)]
            assert db.execute("SELECT bakiye FROM cari_bakiye").fetchall() == [(750,)]


def verify_desktop(account, endpoint):
    state = {}

    def sign_in_with_input(parent, client, **kwargs):
        def enter_credentials():
            window = next(child for child in parent.winfo_children()
                          if isinstance(child, h.tk.Toplevel))
            def walk(widget):
                for child in widget.winfo_children():
                    yield child
                    yield from walk(child)
            controls = list(walk(window))
            username = next(widget for widget in controls if isinstance(widget, ttk.Combobox))
            password = next(widget for widget in controls if isinstance(widget, ttk.Entry)
                            and not isinstance(widget, ttk.Combobox))
            username.set(account["username"])
            password.delete(0, "end")
            password.insert(0, "test-password")
            next(widget for widget in controls if isinstance(widget, ttk.Button)
                 and widget.cget("text") == "Çevrimdışı Giriş").invoke()

        parent.after(100, enter_credentials)
        return sign_in(parent, client, **kwargs)

    with patch.dict(os.environ, {"HOYTAS_MEMBERSHIP_URL": endpoint, "HOYTAS_SYNC_URL": endpoint,
                                 "LOCALAPPDATA": h.ISOLATED_PROFILE_DIR}), \
            patch.object(MembershipClient, "warm_up"), \
            patch.object(MembershipClient, "login", side_effect=AssertionError("Unexpected central login")) as online, \
            patch("hybrid_desktop_membership.sign_in", sign_in_with_input), \
            patch.object(h.messagebox, "askyesno", return_value=True), \
            patch.object(h.HoytasApp, "check_for_updates_silent"):
        def timeout(parent):
            for child in parent.winfo_children():
                if isinstance(child, h.tk.Toplevel):
                    child.destroy()
            state["timeout"] = True

        original = h.HoytasApp._central_login
        def central_login(parent):
            timer = parent.after(8000, lambda: timeout(parent))
            try:
                return original(parent)
            finally:
                parent.after_cancel(timer)

        with patch.object(h.HoytasApp, "_central_login", central_login):
            app = h.HoytasApp()
        try:
            assert not state
            assert app.membership_offline and app.membership_session is None
            assert app.current_user == {"username": account["username"], "role": "Yönetici"}
            start_background_sync(app, h.connect, h.USER_DATA_DIR)
            assert any(isinstance(widget, ttk.Label) and "Çevrimdışı çalışma" in widget.cget("text")
                       for widget in app.pack_slaves())
            online.assert_not_called()
        finally:
            app.destroy()


if __name__ == "__main__":
    verify(desktop="--desktop" in sys.argv)
