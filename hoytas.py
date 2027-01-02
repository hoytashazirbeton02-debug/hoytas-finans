import sqlite3
import tkinter as tk
from tkinter import ttk, messagebox, filedialog
from calendar import monthrange
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from datetime import datetime, date, timedelta
from contextlib import nullcontext
import csv
import os
import sys
import shutil
import subprocess
import tempfile
import zipfile
import re
import hashlib
import json
import urllib.request
import urllib.parse
import urllib.error
import hmac
import secrets
import traceback
import threading
import queue
import time
from xml.sax.saxutils import escape

import hybrid_management as management

from hybrid_branding import set_brand_logo, set_app_window_icon, set_app_identity
from edm_import import STATUS as EDM_STATUS, parse_pdf as parse_edm_pdf, choices as edm_choices, archive as archive_edm, original_pdf as original_edm_pdf
from invoice_matching import (GIB_TEBLIG, WITHHOLDING_LABELS, cents, concrete_invoice_lines, invoice_quote,
                              post_invoice, record_is_posted, selected_sales, stored_details,
                              customer_invoice_totals, sales_in_period, uninvoiced_sales,
                              manual_invoice_debits, manual_invoice_debit)

APP_DIR = os.path.dirname(os.path.abspath(__file__))
APP_CURRENT_USER = "Sistem"
CARI_STATEMENT_REPORTS = (
    "Cari Hesap Ekstresi",
    "Faturalı Cari Ekstresi",
    "Faturasız Cari Ekstresi",
)
TARGET_SCHEMA_VERSION = 63
APP_VERSION = 193
# Veritabanini uygulamanin acildigi konumdan bagimsiz, kalici kullanici klasorunde tut.
ISOLATED_PROFILE_DIR = os.environ.get("HOYTAS_PROFILE_DIR", "").strip()
USER_DATA_DIR = ISOLATED_PROFILE_DIR or os.path.join(os.environ.get("LOCALAPPDATA", os.path.expanduser("~")), "HOYTASFinans")
os.makedirs(USER_DATA_DIR, exist_ok=True)
DB_PATH = os.path.join(USER_DATA_DIR, "hoytas.db")
LEGACY_DB_PATH = os.path.join(APP_DIR, "hoytas.db")
# Onceki surumdeki veritabanini ilk acilista bir defa aktar; var olan kayitlari ezme.
if not ISOLATED_PROFILE_DIR and not os.path.exists(DB_PATH) and os.path.isfile(LEGACY_DB_PATH):
    shutil.copy2(LEGACY_DB_PATH, DB_PATH)
BACKUP_DIR = os.path.join(USER_DATA_DIR, "yedekler")
UPDATE_CONFIG_PATH = os.path.join(USER_DATA_DIR, "guncelleme_ayarlari.json")
# Canlı yayın adresi doğrulanmış, anonim HTTPS erişimli bir manifest olmalıdır.
# Önceki OneDrive bağlantısı 401 verdiği için hatalı adres varsayılan olmaktan çıkarıldı.
DEFAULT_UPDATE_MANIFEST_URL = ""
LIVE_UPDATE_MANIFEST_URL = "https://raw.githubusercontent.com/hoytashazirbeton02-debug/hoytas-finans/refs/heads/v91-hibrit-entegrasyon/canli-manifest.json"
LIVE_UPDATE_FILES = {"Windows_Canli_Baslat.cmd", "hybrid_start_live.py", "hybrid_runtime.py",
                     "hybrid_http_relay.py", "hybrid_exchange.py", "hybrid_inbound.py",
                     "hybrid_identity.py", "hybrid_audit_bridge.py", "HOYTAS.pyw",
                     "hybrid_membership_client.py", "hybrid_desktop_membership.py", "hybrid_enrollment.py",
                     "hybrid_offline_login.py", "hybrid_replay_recovery.py", "hybrid_auto_update.py", "hybrid_windows_icon.py", "hybrid_debt_report_layout.py", "hybrid_transaction_forms.py", "hybrid_window_layout.py", "edm_import.py", "hybrid_invoice_form.py", "hybrid_report_style.py", "hybrid_cari_form.py", "login_memory.py", "hybrid_management.py"}
DEFAULT_GITHUB_REPO = "hoytashazirbeton02-debug/hoytas-finans"
# pythonw.exe kullanıldığında konsol olmadığı için beklenmeyen hataları kalıcı loga yaz.
if sys.stderr is None:
    try:
        _startup_log = open(os.path.join(USER_DATA_DIR, "program_hatalari.log"), "a", encoding="utf-8")
        sys.stderr = _startup_log
        sys.stdout = _startup_log
    except OSError:
        pass


def live_update_manifest_request():
    """Request fresh metadata from the fixed shared-use channel."""
    query = urllib.parse.urlencode({"check": time.time_ns()})
    return urllib.request.Request(
        f"{LIVE_UPDATE_MANIFEST_URL}?{query}",
        headers={"User-Agent": "HOYTAS-Updater/1.0", "Cache-Control": "no-cache"},
    )


def normalize_dropbox_download_url(url):
    """Convert a public Dropbox share URL into its direct-download form."""
    url = str(url or "").strip()
    parsed = urllib.parse.urlparse(url)
    host = (parsed.hostname or "").lower()
    if host == "dropbox.com" or host.endswith(".dropbox.com"):
        query = urllib.parse.parse_qs(parsed.query, keep_blank_values=True)
        query.pop("raw", None)
        query["dl"] = ["1"]
        return urllib.parse.urlunparse((parsed.scheme, parsed.netloc, parsed.path, parsed.params,
                                         urllib.parse.urlencode(query, doseq=True), parsed.fragment))
    return url


def prepare_cari_excel_print_layout(workbook, logo_path):
    """Fit each report to A4 width and place one printable logo inside its bounds."""
    from io import BytesIO
    from openpyxl.drawing.image import Image as XLImage
    from openpyxl.drawing.spreadsheet_drawing import AbsoluteAnchor
    from openpyxl.drawing.xdr import XDRPoint2D, XDRPositiveSize2D
    from openpyxl.utils import get_column_letter
    from openpyxl.utils.units import pixels_to_EMU
    from PIL import Image

    summary = workbook.active
    logo = None
    if os.path.isfile(logo_path):
        with Image.open(logo_path) as source:
            logo = source.convert("RGBA")
        logo.putalpha(logo.getchannel("A").point(lambda alpha: round(alpha * 0.14)))

    for sheet in workbook.worksheets:
        is_summary = sheet is summary
        last_row = sheet.max_row if logo is None else max(sheet.max_row, 10)
        sheet.print_area = f"A1:{get_column_letter(sheet.max_column)}{last_row}"
        sheet.print_options.horizontalCentered = True
        sheet.sheet_view.showGridLines = False
        sheet.sheet_properties.pageSetUpPr.fitToPage = True
        sheet.sheet_properties.pageSetUpPr.autoPageBreaks = False
        sheet.page_setup.paperSize = sheet.PAPERSIZE_A4
        sheet.page_setup.orientation = sheet.ORIENTATION_PORTRAIT if is_summary else sheet.ORIENTATION_LANDSCAPE
        sheet.page_setup.fitToWidth = 1
        sheet.page_setup.fitToHeight = 1 if is_summary else 0
        if not is_summary:
            sheet.print_title_rows = "1:1"
        if logo is None:
            continue

        width = sum(round(column.width * 7 + 5) for column in sheet.column_dimensions.values())
        header_height = sheet.row_dimensions[1].height * 96 / 72
        row_height = sheet.sheet_format.defaultRowHeight * 96 / 72
        height = min((last_row - 1) * row_height - 12, 190)
        scale = min(height / logo.height, width * 0.45 / logo.width)
        image_width, image_height = logo.width * scale, logo.height * scale
        png = BytesIO()
        logo.save(png, format="PNG")
        watermark = XLImage(png)
        watermark.anchor = AbsoluteAnchor(
            pos=XDRPoint2D(pixels_to_EMU((width - image_width) / 2), pixels_to_EMU(header_height + 6)),
            ext=XDRPositiveSize2D(pixels_to_EMU(image_width), pixels_to_EMU(image_height)),
        )
        sheet.add_image(watermark)


def workspace_window(parent):
    """Open a resizable work window inside the monitor area, excluding the taskbar."""
    from hybrid_window_layout import fit_work_area, reserve_window_rows, style_actions, style_module_header
    window = tk.Toplevel(parent)

    def arrange():
        if not window.winfo_exists():
            return
        style_actions(window)
        if not hasattr(window, "_form_actions"):
            style_module_header(window)
        reserve_window_rows(window)
        fit_work_area(window, parent)

    window.after_idle(arrange)
    return window


def open_pdf_in_viewer(path, *, print_dialog=False):
    """PDF'yi Edge'e veya tarayıcıya yönlendirmeden Adobe Acrobat/Reader ile aç."""
    path = os.path.abspath(path)
    if not os.path.isfile(path) or not path.lower().endswith(".pdf"):
        raise RuntimeError("PDF dosyası bulunamadı veya uzantısı .pdf değil.")
    if os.name == "nt":
        pf = os.environ.get("ProgramFiles", r"C:\Program Files")
        pfx86 = os.environ.get("ProgramFiles(x86)", r"C:\Program Files (x86)")
        local = os.environ.get("LOCALAPPDATA", "")
        candidates = [
            os.path.join(pf, "Adobe", "Acrobat", "Acrobat", "Acrobat.exe"),
            os.path.join(pf, "Adobe", "Acrobat", "Acrobat.exe"),
            os.path.join(pf, "Adobe", "Acrobat DC", "Acrobat", "Acrobat.exe"),
            os.path.join(pf, "Adobe", "Acrobat Reader", "Reader", "AcroRd32.exe"),
            os.path.join(pf, "Adobe", "Acrobat Reader DC", "Reader", "AcroRd32.exe"),
            os.path.join(pfx86, "Adobe", "Acrobat Reader", "Reader", "AcroRd32.exe"),
            os.path.join(pfx86, "Adobe", "Acrobat Reader DC", "Reader", "AcroRd32.exe"),
        ]
        if local:
            candidates.extend([
                os.path.join(local, "Programs", "Adobe", "Acrobat", "Acrobat.exe"),
                os.path.join(local, "Programs", "Adobe", "Acrobat DC", "Acrobat", "Acrobat.exe"),
                os.path.join(local, "Programs", "Adobe", "Acrobat Reader", "Reader", "AcroRd32.exe"),
            ])
        # Adobe'nin kayıt defterindeki App Paths kayıtları bazı kurulumlarda tek güvenilir kaynaktır.
        try:
            import winreg
            keys = (
                r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\Acrobat.exe",
                r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\AcroRd32.exe",
                r"SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\App Paths\Acrobat.exe",
                r"SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\App Paths\AcroRd32.exe",
            )
            for hive in (winreg.HKEY_CURRENT_USER, winreg.HKEY_LOCAL_MACHINE):
                for key_path in keys:
                    try:
                        with winreg.OpenKey(hive, key_path) as key:
                            exe = winreg.QueryValue(key, None)
                            if exe:
                                candidates.insert(0, exe.strip('"'))
                    except OSError:
                        pass
        except Exception:
            pass
        seen = set()
        for exe in candidates:
            if exe and exe not in seen and os.path.isfile(exe):
                seen.add(exe)
                try:
                    arguments = [exe, "/p", path] if print_dialog else [exe, path]
                    subprocess.Popen(arguments, close_fds=True)
                    return "Adobe Acrobat / Reader"
                except OSError:
                    continue
        # Bilerek Edge veya varsayılan tarayıcıya düşme: kullanıcıyı yanlış uygulamaya göndermeyelim.
        raise RuntimeError(
            "Adobe Acrobat/Reader uygulaması bulunamadı. PDF dosyası oluşturuldu ancak otomatik açılmadı. "
            "Adobe Acrobat Reader kurulumunu onarın veya kurulu uygulamanın konumunu kontrol edin. "
            "Edge ile açılmayacak."
        )
    raise RuntimeError("PDF otomatik açma bu sistemde desteklenmiyor; oluşturulan PDF dosyasını dosya yöneticisinden açın.")

SCHEMA = """
CREATE TABLE IF NOT EXISTS cari (
 id INTEGER PRIMARY KEY AUTOINCREMENT, tur TEXT NOT NULL, unvan TEXT NOT NULL,
 telefon TEXT, vergi_no TEXT, notlar TEXT, created_at TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS hareket (
 id INTEGER PRIMARY KEY AUTOINCREMENT, tarih TEXT NOT NULL, cari_id INTEGER,
 tur TEXT NOT NULL, kategori TEXT NOT NULL, aciklama TEXT,
 tutar REAL NOT NULL, odeme_yontemi TEXT,
 FOREIGN KEY(cari_id) REFERENCES cari(id)
);
CREATE TABLE IF NOT EXISTS cek (
 id INTEGER PRIMARY KEY AUTOINCREMENT, yon TEXT NOT NULL, banka TEXT, banka_kodu TEXT, cari_id INTEGER,
 cek_no TEXT, kesideci_lehtar TEXT, vade TEXT NOT NULL, tutar REAL NOT NULL,
 durum TEXT NOT NULL DEFAULT 'Bekliyor', notlar TEXT, FOREIGN KEY(cari_id) REFERENCES cari(id)
);
CREATE TABLE IF NOT EXISTS stok (
 id INTEGER PRIMARY KEY AUTOINCREMENT, kod TEXT, ad TEXT NOT NULL,
 birim TEXT NOT NULL DEFAULT 'Adet', miktar REAL NOT NULL DEFAULT 0,
 birim_fiyat REAL NOT NULL DEFAULT 0
);
CREATE TABLE IF NOT EXISTS personel (
 id INTEGER PRIMARY KEY AUTOINCREMENT, ad TEXT NOT NULL, gorev TEXT,
 telefon TEXT, maas REAL NOT NULL DEFAULT 0, notlar TEXT
);
CREATE TABLE IF NOT EXISTS personel_odeme_bilgisi (
 personel_id INTEGER PRIMARY KEY REFERENCES personel(id) ON DELETE CASCADE,
 iban TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS beton_satis (
 id INTEGER PRIMARY KEY AUTOINCREMENT, tarih TEXT NOT NULL, cari_id INTEGER, santiye_id INTEGER,
 miktar_m3 REAL NOT NULL, birim_fiyat REAL NOT NULL, toplam REAL NOT NULL,
 pompa_ucreti REAL NOT NULL DEFAULT 0,
 mikser_nakliye_ucreti REAL NOT NULL DEFAULT 0,
 fatura_id INTEGER REFERENCES fatura(id) ON DELETE RESTRICT,
 beton_cinsi TEXT NOT NULL DEFAULT '', odeme_durumu TEXT NOT NULL, aciklama TEXT,
 FOREIGN KEY(cari_id) REFERENCES cari(id), FOREIGN KEY(santiye_id) REFERENCES santiye(id)
);
CREATE TABLE IF NOT EXISTS santiye (id INTEGER PRIMARY KEY AUTOINCREMENT, ad TEXT NOT NULL, adres TEXT, yetkili TEXT, telefon TEXT, notlar TEXT);
CREATE TABLE IF NOT EXISTS kullanici (id INTEGER PRIMARY KEY AUTOINCREMENT, kullanici_adi TEXT UNIQUE NOT NULL, parola_hash TEXT NOT NULL, salt TEXT NOT NULL, rol TEXT NOT NULL DEFAULT 'Kullanıcı', aktif INTEGER NOT NULL DEFAULT 1, kurtarma_hash TEXT, kurtarma_salt TEXT);
CREATE TABLE IF NOT EXISTS fatura (id INTEGER PRIMARY KEY AUTOINCREMENT, tarih TEXT NOT NULL, cari_id INTEGER, belge_no TEXT, aciklama TEXT, miktar_m3 REAL NOT NULL DEFAULT 0, birim_fiyat REAL NOT NULL DEFAULT 0, ara_toplam REAL NOT NULL DEFAULT 0, kdv_oran REAL NOT NULL DEFAULT 20, kdv_tutar REAL NOT NULL DEFAULT 0, genel_toplam REAL NOT NULL DEFAULT 0, durum TEXT NOT NULL DEFAULT 'Taslak', FOREIGN KEY(cari_id) REFERENCES cari(id));
CREATE TABLE IF NOT EXISTS gelen_fatura (id INTEGER PRIMARY KEY AUTOINCREMENT, tarih TEXT NOT NULL, vade TEXT, cari_id INTEGER NOT NULL, belge_no TEXT NOT NULL, aciklama TEXT, ara_toplam REAL NOT NULL DEFAULT 0, kdv_oran REAL NOT NULL DEFAULT 20, kdv_tutar REAL NOT NULL DEFAULT 0, genel_toplam REAL NOT NULL DEFAULT 0, odenen REAL NOT NULL DEFAULT 0, durum TEXT NOT NULL DEFAULT 'Ödenmedi', FOREIGN KEY(cari_id) REFERENCES cari(id));
CREATE TABLE IF NOT EXISTS gelen_fatura_odeme (id INTEGER PRIMARY KEY AUTOINCREMENT, fatura_id INTEGER NOT NULL, tarih TEXT NOT NULL, tutar REAL NOT NULL CHECK(tutar>0), yontem TEXT NOT NULL, aciklama TEXT, FOREIGN KEY(fatura_id) REFERENCES gelen_fatura(id) ON DELETE CASCADE);
CREATE TABLE IF NOT EXISTS nakit_kasa (id INTEGER PRIMARY KEY AUTOINCREMENT, tarih TEXT NOT NULL, yon TEXT NOT NULL, kaynak TEXT NOT NULL, aciklama TEXT, tutar REAL NOT NULL CHECK(tutar > 0), kullanici TEXT);
CREATE TABLE IF NOT EXISTS stok_hareket (id INTEGER PRIMARY KEY AUTOINCREMENT, tarih TEXT NOT NULL, stok_id INTEGER NOT NULL, yon TEXT NOT NULL, miktar REAL NOT NULL CHECK(miktar>0), aciklama TEXT, FOREIGN KEY(stok_id) REFERENCES stok(id));
CREATE TABLE IF NOT EXISTS maas_odeme (id INTEGER PRIMARY KEY AUTOINCREMENT, tarih TEXT NOT NULL, personel_id INTEGER NOT NULL, donem TEXT NOT NULL, tutar REAL NOT NULL CHECK(tutar>0), yontem TEXT, aciklama TEXT, FOREIGN KEY(personel_id) REFERENCES personel(id));
CREATE TABLE IF NOT EXISTS mastarci_hesap (
    id INTEGER PRIMARY KEY AUTOINCREMENT, tarih TEXT NOT NULL, mastarci TEXT NOT NULL,
    santiye TEXT NOT NULL, miktar_m3 TEXT NOT NULL, birim_fiyat TEXT NOT NULL,
    hakedis_kurus INTEGER NOT NULL CHECK(hakedis_kurus>0),
    odenen_kurus INTEGER NOT NULL DEFAULT 0 CHECK(odenen_kurus BETWEEN 0 AND hakedis_kurus),
    aciklama TEXT NOT NULL, musteri TEXT NOT NULL DEFAULT ''
);
CREATE TABLE IF NOT EXISTS personel_puantaj (
    id INTEGER PRIMARY KEY, personel_id INTEGER NOT NULL REFERENCES personel(id),
    tarih TEXT NOT NULL, durum TEXT NOT NULL, baslangic TEXT NOT NULL,
    bitis TEXT NOT NULL, mola INTEGER NOT NULL, normal_dakika INTEGER NOT NULL,
    net_dakika INTEGER NOT NULL, mesai_dakika INTEGER NOT NULL,
    manuel_mesai_dakika INTEGER,
    UNIQUE(personel_id,tarih)
);
CREATE INDEX IF NOT EXISTS idx_puantaj_tarih ON personel_puantaj(tarih,personel_id);
CREATE TABLE IF NOT EXISTS puantaj_onay (
    id INTEGER PRIMARY KEY, personel_id INTEGER NOT NULL REFERENCES personel(id),
    donem TEXT NOT NULL, odeme_id INTEGER NOT NULL UNIQUE REFERENCES maas_odeme(id),
    maas TEXT NOT NULL, bolen TEXT NOT NULL, katsayi TEXT NOT NULL, mesai_dakika INTEGER NOT NULL,
    saatlik_mesai_ucreti TEXT,
    UNIQUE(personel_id,donem)
);
CREATE TRIGGER IF NOT EXISTS puantaj_cift_mesai_ekleme BEFORE INSERT ON maas_odeme
WHEN NEW.islem_turu='Mesai' AND EXISTS (
    SELECT 1 FROM puantaj_onay WHERE personel_id=NEW.personel_id AND donem=NEW.donem)
BEGIN SELECT RAISE(ABORT, 'Bu donemin mesaisi Puantaj ekraninda onaylandi.'); END;
CREATE TRIGGER IF NOT EXISTS puantaj_cift_mesai_degistirme BEFORE UPDATE ON maas_odeme
WHEN NEW.islem_turu='Mesai' AND EXISTS (
    SELECT 1 FROM puantaj_onay WHERE personel_id=NEW.personel_id AND donem=NEW.donem AND odeme_id<>OLD.id)
BEGIN SELECT RAISE(ABORT, 'Bu donemin mesaisi Puantaj ekraninda onaylandi.'); END;
CREATE TRIGGER IF NOT EXISTS puantaj_odeme_koru BEFORE UPDATE ON maas_odeme
WHEN EXISTS (SELECT 1 FROM puantaj_onay WHERE odeme_id=OLD.id)
BEGIN SELECT RAISE(ABORT, 'Bu mesai kaydini Puantaj ekranindan duzenleyin.'); END;

CREATE TABLE IF NOT EXISTS banka_hareket (id INTEGER PRIMARY KEY AUTOINCREMENT, tarih TEXT NOT NULL, banka TEXT NOT NULL, hesap TEXT, yon TEXT NOT NULL, aciklama TEXT, tutar REAL NOT NULL CHECK(tutar>0), karsi_taraf TEXT NOT NULL DEFAULT '');
"""

def _verified_sqlite_backup(source_connection, prefix="hoytas_guvenlik"):
    """Create a uniquely named, verified SQLite snapshot (Windows-lock safe)."""
    import time

    os.makedirs(BACKUP_DIR, exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
    # tempfile creates an exclusive, process-unique file in the same directory;
    # this prevents two program instances from writing to the same .tmp file.
    fd, temp_target = tempfile.mkstemp(prefix=f"{prefix}_{stamp}_", suffix=".tmp", dir=BACKUP_DIR)
    os.close(fd)
    target = os.path.join(BACKUP_DIR, f"{prefix}_{stamp}_{secrets.token_hex(4)}.db")
    try:
        dest = sqlite3.connect(temp_target, timeout=30)
        try:
            dest.execute("PRAGMA busy_timeout = 30000")
            source_connection.backup(dest, pages=256, sleep=0.1)
            result = dest.execute("PRAGMA integrity_check").fetchone()
            if not result or result[0] != "ok":
                raise RuntimeError(f"Yedek bütünlük kontrolünden geçmedi: {result}")
        finally:
            dest.close()

        if not os.path.isfile(temp_target) or os.path.getsize(temp_target) < 4096:
            raise RuntimeError("Yedek dosyası beklenen boyutta oluşturulamadı.")

        # Antivirus/indexing software may briefly hold a just-written file on
        # Windows. Retry the atomic rename instead of failing immediately.
        last_error = None
        for attempt in range(8):
            try:
                os.replace(temp_target, target)
                return target
            except PermissionError as exc:
                last_error = exc
                time.sleep(0.35 * (attempt + 1))
        raise PermissionError(
            "Windows yedek dosyasını başka bir işlem kullandığı için henüz taşıyamadı. "
            f"Geçici yedek korunuyor: {temp_target}. Program veritabanı değiştirilmedi. "
            f"Ayrıntı: {last_error}"
        )
    except Exception:
        # Do not delete a temp file after a sharing violation: another process
        # may still hold it. A complete verified temp backup is safer retained.
        try:
            if os.path.exists(temp_target) and os.path.getsize(temp_target) < 4096:
                os.remove(temp_target)
        except OSError:
            pass
        raise


def _install_audit_triggers(con):
    """Track business-record changes without ever logging password material."""
    con.execute("""CREATE TABLE IF NOT EXISTS audit_log (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        changed_at TEXT NOT NULL DEFAULT (datetime('now','localtime')),
        actor TEXT NOT NULL DEFAULT 'Sistem',
        table_name TEXT NOT NULL,
        record_id INTEGER,
        action TEXT NOT NULL CHECK(action IN ('INSERT','UPDATE','DELETE')),
        old_values TEXT,
        new_values TEXT
    )""")
    con.execute("CREATE INDEX IF NOT EXISTS idx_audit_log_time ON audit_log(changed_at DESC, id DESC)")
    con.execute("CREATE INDEX IF NOT EXISTS idx_audit_log_table ON audit_log(table_name, record_id)")
    from operation_undo import AUDITED_TABLES

    for table in (*AUDITED_TABLES, "personel_puantaj", "puantaj_onay", "mastarci_hesap"):
        columns = [row[1] for row in con.execute(f"PRAGMA table_info({table})")]
        if not columns or "id" not in columns:
            continue
        old_json = ",".join(f"'{col}', OLD.{col}" for col in columns)
        new_json = ",".join(f"'{col}', NEW.{col}" for col in columns)
        statements = {
            "insert": f"""CREATE TRIGGER IF NOT EXISTS audit_{table}_insert AFTER INSERT ON {table}
                BEGIN INSERT INTO audit_log(actor,table_name,record_id,action,new_values)
                VALUES(hoytas_actor(),'{table}',NEW.id,'INSERT',json_object({new_json})); END""",
            "update": f"""CREATE TRIGGER IF NOT EXISTS audit_{table}_update AFTER UPDATE ON {table}
                BEGIN INSERT INTO audit_log(actor,table_name,record_id,action,old_values,new_values)
                VALUES(hoytas_actor(),'{table}',NEW.id,'UPDATE',json_object({old_json}),json_object({new_json})); END""",
            "delete": f"""CREATE TRIGGER IF NOT EXISTS audit_{table}_delete AFTER DELETE ON {table}
                BEGIN INSERT INTO audit_log(actor,table_name,record_id,action,old_values)
                VALUES(hoytas_actor(),'{table}',OLD.id,'DELETE',json_object({old_json})); END"""
        }
        for sql in statements.values():
            con.execute(sql)


class ClosingSQLiteConnection(sqlite3.Connection):
    """Commit/rollback and always release the database handle on context exit."""
    hybrid_batch_id = None
    hybrid_slot = None

    def insert_shared(self, sql, values):
        if self.hybrid_slot is None:
            return self.execute(sql, values)
        from hybrid_identity import insert_shared

        return insert_shared(self, self.hybrid_slot, sql, values)

    def capture_batch_id(self):
        if self.hybrid_batch_id is None:
            self.hybrid_batch_id = secrets.token_hex(16)
        return self.hybrid_batch_id

    def commit(self):
        super().commit()
        self.hybrid_batch_id = None

    def rollback(self):
        super().rollback()
        self.hybrid_batch_id = None

    def __exit__(self, exc_type, exc_value, traceback):
        try:
            return super().__exit__(exc_type, exc_value, traceback)
        finally:
            self.close()


def _enable_hybrid_capture(con):
    if os.environ.get("HOYTAS_HYBRID_CAPTURE") == "1":
        try:
            from hybrid_audit_bridge import install_capture, seed_extended_tables
            from hybrid_identity import replica_slot

            con.hybrid_slot = replica_slot(con)
            install_capture(con, con.capture_batch_id)
            seed_extended_tables(con)
        except Exception:
            con.close()
            raise
    elif con.execute("SELECT 1 FROM sqlite_master WHERE name='hybrid_replica_identity'").fetchone():
        con.close()
        raise RuntimeError("Bu veritabanı hibrit oturum ayarıyla açılmalıdır.")
    from operation_undo import enable_journal

    enable_journal(con)
    return con


def puantaj_manuel_mesai(saat):
    if not saat.strip():
        return None
    try:
        hours = Decimal(saat.strip().replace(",", "."))
    except ArithmeticError as error:
        raise ValueError("Mesai saatini sayı olarak girin.") from error
    if not hours.is_finite() or not 0 <= hours <= 24:
        raise ValueError("Mesai saati 0 ile 24 arasında olmalı.")
    return int((hours * 60).quantize(Decimal("1"), rounding=ROUND_HALF_UP))


PAZAR_CALISMASI = "Pazar çalışması"


def puantaj_sureleri(durum, baslangic, bitis, mola, normal, manuel_mesai=None):
    if durum in ("İzin", "Devamsız", "Tatil", PAZAR_CALISMASI):
        return 0, 0, 0, 0
    if durum != "Çalıştı":
        raise ValueError("Bir çalışma durumu seçin.")
    start, end = (datetime.strptime(value, "%H:%M") for value in (baslangic, bitis))
    duration = int((end - start).total_seconds() // 60)
    if duration < 0:
        duration += 24 * 60
    pause = int(mola)
    regular = int((Decimal(normal.replace(",", ".")) * 60).quantize(Decimal("1"), rounding=ROUND_HALF_UP))
    if not 0 <= pause < duration or not 0 <= regular <= 24 * 60:
        raise ValueError("Saatleri, molayı ve normal çalışma süresini kontrol edin.")
    net = duration - pause
    if manuel_mesai is not None:
        regular_worked = min(net, regular)
        if regular_worked + manuel_mesai + pause > 24 * 60:
            raise ValueError("Normal çalışma, mola ve mesai toplamı 24 saati aşamaz.")
        return pause, regular, regular_worked + manuel_mesai, manuel_mesai
    return pause, regular, net, max(0, net - regular)


def _puantaj_ucret_degerleri(maas, bolen):
    salary, divisor = (Decimal(str(value).strip().replace(",", ".")) for value in (maas, bolen))
    if any(not value.is_finite() or value <= 0 for value in (salary, divisor)):
        raise ValueError("Maaş ve ücret böleni sıfırdan büyük olmalı.")
    return salary, divisor


def puantaj_ucret_bol(maas, bolen):
    salary, divisor = _puantaj_ucret_degerleri(maas, bolen)
    return salary / divisor


def _puantaj_mesai_katsayisi(katsayi):
    factor = Decimal(str(katsayi).strip().replace(",", "."))
    if not factor.is_finite() or factor <= 0:
        raise ValueError("Mesai katsayısı sıfırdan büyük olmalı.")
    return factor


def puantaj_mesai_saat_ucreti(maas, bolen, katsayi):
    return puantaj_ucret_bol(maas, bolen) * _puantaj_mesai_katsayisi(katsayi)


def puantaj_mesai_tutari(maas, dakika, bolen, katsayi):
    salary, divisor = _puantaj_ucret_degerleri(maas, bolen)
    factor = _puantaj_mesai_katsayisi(katsayi)
    return (salary * dakika * factor / (divisor * 60)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def puantaj_girilen_saat_ucreti(value):
    try:
        rate = Decimal(str(value).strip().replace(",", "."))
        if rate.is_finite() and rate > 0 and rate == rate.quantize(Decimal("0.01")):
            return rate
    except ArithmeticError:
        pass
    raise ValueError("Saatlik mesai ücretini TL olarak girin (ör. 240 veya 240,50).")


def puantaj_girilen_mesai_tutari(saatlik, dakika):
    return (puantaj_girilen_saat_ucreti(saatlik) * dakika / 60).quantize(
        Decimal("0.01"), rounding=ROUND_HALF_UP)


def puantaj_aylik_toplamlar(rows):
    """Ekran ve döküm için ortak, kayıtlı ay toplamları."""
    return (sum(row[0] in ("Çalıştı", PAZAR_CALISMASI) for row in rows),
            sum(row[0] == "İzin" for row in rows),
            sum(row[0] == "Devamsız" for row in rows),
            sum(row[5] for row in rows if row[0] != PAZAR_CALISMASI),
            sum(row[6] for row in rows if row[0] != PAZAR_CALISMASI),
            sum(row[0] == PAZAR_CALISMASI for row in rows))


def puantaj_rapor_satirlari(first, roster, daily, approved, rates, *, detailed=False):
    """Seçili ay ve personel kapsamındaki kayıtları salt okunur biçimde özetle."""
    def minutes(value):
        hours, remainder = divmod(value, 60)
        if not remainder:
            return f"{hours} sa"
        return f"{hours} sa {remainder} dk" if hours else f"{remainder} dk"

    if detailed:
        rows = [("Personel", "Tarih", "Durum", "Başlangıç", "Bitiş", "Net", "Fazla mesai")]
        for (pid, day), row in sorted(daily.items(), key=lambda item: (item[0][1], item[0][0])):
            if pid in roster:
                details = ("Pazar çalışması", "", "", "", "") if row[0] == PAZAR_CALISMASI else (
                    *row[:3], minutes(row[5]), minutes(row[6]))
                rows.append((roster[pid][0], f"{first.replace(day=day):%d.%m.%Y}", *details))
    else:
        rows = [("Personel", "Çalışılan gün (Pazar dahil)", "Pazar çalışması (gün)",
                 "İzin (gün)", "Devamsızlık (gün)", "Tatil (gün)", "Net çalışma",
                 "Fazla mesai", "Mesai tutarı (TL)")]
    for pid, (name, _) in roster.items():
        entries = [row for (employee, _), row in daily.items() if employee == pid]
        worked, leave, absent, net, overtime, sundays = puantaj_aylik_toplamlar(entries)
        holidays = sum(row[0] == "Tatil" for row in entries)
        known = approved.get(pid)
        if known:
            amount = f"Onaylı {invoice_money(known[3])}"
        elif overtime:
            try:
                calculated = puantaj_girilen_mesai_tutari(rates.get(pid, ""), overtime)
                amount = f"Taslak {invoice_money(calculated)}"
            except (ValueError, ArithmeticError):
                amount = "Ücret girilmedi"
        else:
            amount = "0,00"
        if detailed:
            rows.append((name, "Aylık toplam", f"{worked} çalışma / {leave} izin / {sundays} Pazar çalışması",
                         f"{absent} devamsız / {holidays} tatil", amount + " TL" if amount != "Ücret girilmedi" else amount,
                         minutes(net), minutes(overtime)))
        else:
            rows.append((name, worked, sundays, leave, absent, holidays, minutes(net), minutes(overtime), amount))
    return rows


def save_puantaj_approval(db, personel_id, first, divisor="", factor="", *, hourly=None, revoke=False):
    period = first.strftime("%Y-%m")
    existing = db.execute("SELECT odeme_id FROM puantaj_onay WHERE personel_id=? AND donem=?",
                          (personel_id, period)).fetchone()
    if revoke:
        if existing:
            db.execute("DELETE FROM puantaj_onay WHERE personel_id=? AND donem=?", (personel_id, period))
            db.execute("DELETE FROM maas_odeme WHERE id=?", existing)
        return
    if existing:
        return
    if db.execute("""SELECT 1 FROM maas_odeme WHERE personel_id=? AND donem=? AND islem_turu='Mesai'""",
                  (personel_id, period)).fetchone():
        raise ValueError("Bu dönem için mevcut bir mesai hareketi var. Önce o kaydı kontrol edin.")
    last = first.replace(day=monthrange(first.year, first.month)[1])
    overtime = db.execute("""SELECT COALESCE(SUM(mesai_dakika),0) FROM personel_puantaj
        WHERE personel_id=? AND tarih BETWEEN ? AND ? AND durum<>?""",
        (personel_id, first.isoformat(), last.isoformat(), PAZAR_CALISMASI)).fetchone()[0]
    employee = db.execute("SELECT maas FROM personel WHERE id=?", (personel_id,)).fetchone()
    if employee is None:
        raise ValueError("Personel kaydı bulunamadı.")
    salary = employee[0]
    if hourly is None:
        amount = puantaj_mesai_tutari(salary, overtime, divisor, factor)
    else:
        hourly = str(puantaj_girilen_saat_ucreti(hourly))
        amount = puantaj_girilen_mesai_tutari(hourly, overtime)
    if amount <= 0:
        raise ValueError("Onay için pozitif bir mesai tutarı olmalı.")
    payment_id = db.insert_shared("""INSERT INTO maas_odeme
        (tarih,personel_id,donem,tutar,yontem,aciklama,islem_turu)
        VALUES(?,?,?,?,'',?,'Mesai')""",
        (date.today().isoformat(), personel_id, period, str(amount),
         f"Puantaj · {overtime // 60} sa {overtime % 60} dk")).lastrowid
    db.insert_shared("""INSERT INTO puantaj_onay
        (personel_id,donem,odeme_id,maas,bolen,katsayi,mesai_dakika,saatlik_mesai_ucreti)
        VALUES(?,?,?,?,?,?,?,?)""", (personel_id, period, payment_id, str(salary), divisor, factor, overtime, hourly))


ADVANCE_OFFSET = "Avans Mahsubu"
ADVANCE_BALANCES = """SELECT a.id,a.tarih,p.ad,
    CAST(ROUND(a.tutar * 100) AS INTEGER) - COALESCE(SUM(CAST(ROUND(m.tutar * 100) AS INTEGER)),0)
    AS kalan_kurus, CAST(ROUND(a.tutar * 100) AS INTEGER) AS verilen_kurus
    FROM maas_odeme a JOIN personel p ON p.id=a.personel_id
    LEFT JOIN maas_odeme m ON m.avans_id=a.id
    WHERE a.islem_turu='Nakit Avans'"""


def display_advance(cents):
    return f"{Decimal(cents) / 100:,.2f}".translate(str.maketrans(",.", ".,"))


def advance_summary(advances):
    remaining = sum(row[3] for row in advances)
    given = sum(row[4] for row in advances)
    return (f"Verilen avans: {display_advance(given)} TL   |   "
            f"Maaştan düşülen: {display_advance(given - remaining)} TL   |   "
            f"Kalan avans: {display_advance(remaining)} TL")


def install_advance_rules(db):
    db.execute("CREATE INDEX IF NOT EXISTS idx_maas_odeme_avans ON maas_odeme(avans_id)")
    for action in ("INSERT", "UPDATE"):
        omit_current = "AND m.id<>OLD.id" if action == "UPDATE" else ""
        db.execute(f"""CREATE TRIGGER IF NOT EXISTS maas_avans_{action.lower()}
            BEFORE {action} ON maas_odeme
            WHEN NEW.avans_id IS NOT NULL OR NEW.islem_turu='Avans Mahsubu'
            BEGIN
                SELECT RAISE(ABORT, 'Avans, tarih veya mahsup tutari gecersiz ya da kalan avansi asiyor.')
                WHERE NEW.islem_turu<>'Avans Mahsubu' OR NOT EXISTS (
                    SELECT 1 FROM maas_odeme a
                    WHERE a.id=NEW.avans_id AND a.islem_turu='Nakit Avans'
                        AND a.personel_id=NEW.personel_id AND a.tarih<=NEW.tarih
                        AND COALESCE(NEW.yontem,'')='' AND length(NEW.donem)=7
                        AND ROUND(NEW.tutar * 100)>=1
                        AND ABS(NEW.tutar * 100 - ROUND(NEW.tutar * 100))<0.00001
                        AND ROUND(NEW.tutar * 100)<=ROUND(a.tutar * 100) - COALESCE((
                            SELECT SUM(ROUND(m.tutar * 100)) FROM maas_odeme m
                            WHERE m.avans_id=a.id {omit_current}
                        ),0)
                );
            END""")
    db.execute("""CREATE TRIGGER IF NOT EXISTS maas_avans_koru
        BEFORE UPDATE OF personel_id,islem_turu,tarih,tutar ON maas_odeme
        WHEN (NEW.personel_id IS NOT OLD.personel_id OR NEW.islem_turu IS NOT OLD.islem_turu
          OR NEW.tarih IS NOT OLD.tarih OR NEW.tutar IS NOT OLD.tutar)
          AND EXISTS (SELECT 1 FROM maas_odeme WHERE avans_id=OLD.id)
        BEGIN SELECT RAISE(ABORT, 'Bagli mahsup kaydi olan avans degistirilemez.'); END""")


def connect(path=None):
    path = DB_PATH if path is None else path
    existed = os.path.isfile(path) and os.path.getsize(path) > 0
    con = sqlite3.connect(path, timeout=3, factory=ClosingSQLiteConnection)
    con.row_factory = None
    con.create_function("hoytas_actor", 0, lambda: APP_CURRENT_USER)
    con.execute("PRAGMA busy_timeout = 3000")
    con.execute("PRAGMA foreign_keys = ON")
    con.execute("PRAGMA synchronous = FULL")
    journal_mode = con.execute("PRAGMA journal_mode = WAL").fetchone()[0]
    if str(journal_mode).lower() != "wal":
        con.close()
        raise RuntimeError("Veritabanı güvenli WAL kipine geçirilemedi; mevcut kayıtlar korunarak işlem durduruldu.")
    if con.execute("PRAGMA foreign_keys").fetchone()[0] != 1:
        con.close()
        raise RuntimeError("Veritabanı ilişki kontrolleri etkinleştirilemedi.")
    current_version = con.execute("PRAGMA user_version").fetchone()[0]
    if existed and current_version == TARGET_SCHEMA_VERSION:
        return _enable_hybrid_capture(con)
    if current_version > TARGET_SCHEMA_VERSION:
        con.close()
        raise RuntimeError("Veritabanı daha yeni bir sürüme ait.")
    # Her yapısal yükseltmeden önce doğrulanmış ve ayrı isimli yedek alınır.
    if existed and current_version < TARGET_SCHEMA_VERSION:
        _verified_sqlite_backup(con, f"hoytas_v{current_version}_v{TARGET_SCHEMA_VERSION}_oncesi")
    con.executescript(SCHEMA)
    con.execute("BEGIN IMMEDIATE")
    current_version = con.execute("PRAGMA user_version").fetchone()[0]
    if current_version >= TARGET_SCHEMA_VERSION:
        con.rollback()
        if current_version == TARGET_SCHEMA_VERSION:
            return _enable_hybrid_capture(con)
        con.close()
        raise RuntimeError("Veritabanı daha yeni bir sürüme ait.")
    con.execute("""CREATE VIEW IF NOT EXISTS cari_bakiye AS
        SELECT c.id AS cari_id, c.unvan, c.tur,
          COALESCE((SELECT SUM(h.tutar) FROM hareket h WHERE h.cari_id=c.id AND h.tur='Borç'),0) AS toplam_borc,
          COALESCE((SELECT SUM(h.tutar) FROM hareket h WHERE h.cari_id=c.id AND h.tur='Alacak'),0) AS toplam_alacak,
          COALESCE((SELECT SUM(CASE WHEN h.tur='Borç' THEN h.tutar WHEN h.tur='Alacak' THEN -h.tutar ELSE 0 END)
                    FROM hareket h WHERE h.cari_id=c.id),0) AS bakiye
        FROM cari c""")
    # Mevcut veritabanlarını kayıtları silmeden yeni alanlara taşır.
    migrations = {
        "cari": [("arsivli", "INTEGER NOT NULL DEFAULT 0 CHECK(arsivli IN (0,1))")],
        "cek": [("banka_kodu", "TEXT"), ("cari_id", "INTEGER")],
        "beton_satis": [("santiye_id", "INTEGER"), ("beton_cinsi", "TEXT NOT NULL DEFAULT ''"), ("pompa_ucreti", "REAL NOT NULL DEFAULT 0"), ("mikser_nakliye_ucreti", "REAL NOT NULL DEFAULT 0"), ("fatura_id", "INTEGER REFERENCES fatura(id) ON DELETE RESTRICT")],
        "kullanici": [("kurtarma_hash", "TEXT"), ("kurtarma_salt", "TEXT")],
        "banka_hareket": [("karsi_taraf", "TEXT NOT NULL DEFAULT ''")],
        "maas_odeme": [("islem_turu", "TEXT NOT NULL DEFAULT 'Maaş'"),
                       ("avans_id", "INTEGER REFERENCES maas_odeme(id) ON DELETE RESTRICT")],
        "mastarci_hesap": [("musteri", "TEXT NOT NULL DEFAULT ''")],
        "personel_puantaj": [("manuel_mesai_dakika", "INTEGER")],
        "puantaj_onay": [("saatlik_mesai_ucreti", "TEXT")],
        "fatura": [("belge_bilgileri", "TEXT NOT NULL DEFAULT '{}'"), ("fatura_turu", "TEXT NOT NULL DEFAULT 'Normal'"), ("tevkifat_oran", "REAL NOT NULL DEFAULT 0"), ("tevkifat_tutar", "REAL NOT NULL DEFAULT 0"), ("tahsil_edilecek", "REAL NOT NULL DEFAULT 0"), ("odenen", "REAL NOT NULL DEFAULT 0")],
    }
    for table, columns in migrations.items():
        existing = {row[1] for row in con.execute(f"PRAGMA table_info({table})")}
        for col, typ in columns:
            if col not in existing:
                con.execute(f"ALTER TABLE {table} ADD COLUMN {col} {typ}")

    install_advance_rules(con)

    con.execute("""CREATE TABLE IF NOT EXISTS fatura_tahsilat (id INTEGER PRIMARY KEY AUTOINCREMENT, fatura_id INTEGER NOT NULL, tarih TEXT NOT NULL, tutar REAL NOT NULL CHECK(tutar > 0), yontem TEXT NOT NULL, aciklama TEXT, FOREIGN KEY(fatura_id) REFERENCES fatura(id) ON DELETE RESTRICT)""")
    con.execute("UPDATE fatura SET tahsil_edilecek=genel_toplam WHERE tahsil_edilecek=0 AND tevkifat_oran=0 AND genel_toplam>0")
    # Eski sürümlerde tarihler GG.AA.YYYY / GG-AA-YYYY olarak kaydedilmiş
    # olabilir. Metin sıralaması bu biçimlerde kronolojik değildir; mevcut
    # kayıtları silmeden ISO YYYY-MM-DD biçimine dönüştür.
    date_columns = {
        "hareket": ("tarih",), "beton_satis": ("tarih",), "cek": ("vade",),
        "fatura": ("tarih",), "fatura_tahsilat": ("tarih",), "gelen_fatura": ("tarih", "vade"),
        "gelen_fatura_odeme": ("tarih",), "nakit_kasa": ("tarih",),
        "stok_hareket": ("tarih",), "maas_odeme": ("tarih",),
        "banka_hareket": ("tarih",),
    }
    for table, cols in date_columns.items():
        existing = {row[1] for row in con.execute(f"PRAGMA table_info({table})")}
        for col in cols:
            if col not in existing:
                continue
            rows = con.execute(f"SELECT id, {col} FROM {table} WHERE {col} IS NOT NULL AND TRIM({col})<>'' AND SUBSTR({col},5,1)<>'-' ").fetchall()
            for row_id, raw_date in rows:
                normalized = None
                for fmt in ("%d.%m.%Y", "%d-%m-%Y", "%Y-%m-%d"):
                    try:
                        normalized = datetime.strptime(str(raw_date).strip()[:10], fmt).strftime("%Y-%m-%d")
                        break
                    except ValueError:
                        pass
                if normalized and normalized != raw_date:
                    con.execute(f"UPDATE {table} SET {col}=? WHERE id=?", (normalized, row_id))
    # İşlem geçmişi ve tetikleyiciler tüm temel kayıt tablolarına kurulur.
    if current_version < 52:
        for action in ("insert", "update", "delete"):
            con.execute(f"DROP TRIGGER IF EXISTS audit_banka_hareket_{action}")
    if current_version < 56:
        for action in ("insert", "update", "delete"):
            con.execute(f"DROP TRIGGER IF EXISTS audit_mastarci_hesap_{action}")
    if current_version < 57:
        for action in ("insert", "update", "delete"):
            con.execute(f"DROP TRIGGER IF EXISTS audit_personel_puantaj_{action}")
    if current_version < 58:
        for action in ("insert", "update", "delete"):
            con.execute(f"DROP TRIGGER IF EXISTS audit_puantaj_onay_{action}")
    if current_version < 59:
        for action in ("insert", "update", "delete"):
            con.execute(f"DROP TRIGGER IF EXISTS audit_fatura_{action}")
    if current_version < 60:
        for action in ("insert", "update", "delete"):
            con.execute(f"DROP TRIGGER IF EXISTS audit_cari_{action}")
    con.execute("CREATE INDEX IF NOT EXISTS idx_beton_fatura ON beton_satis(fatura_id)")
    if current_version < 62:
        for action in ("insert", "update", "delete"):
            con.execute(f"DROP TRIGGER IF EXISTS audit_beton_satis_{action}")
    if current_version < 63:
        for action in ("insert", "update", "delete"):
            con.execute(f"DROP TRIGGER IF EXISTS audit_maas_odeme_{action}")
    _install_audit_triggers(con)
    from operation_undo import create_journal

    create_journal(con)
    # Şema sürümünü ilan etmeden önce veritabanının fiziksel bütünlüğünü doğrula.
    integrity = con.execute("PRAGMA integrity_check").fetchone()
    if not integrity or integrity[0] != "ok":
        con.close()
        raise RuntimeError(f"HOYTAŞ veritabanı bütünlük kontrolünden geçemedi: {integrity}")
    # Sürüm numarası ancak bütün yükseltmeler ve bütünlük kontrolü başarıyla tamamlandıktan sonra yazılır.
    con.execute(f"PRAGMA user_version = {TARGET_SCHEMA_VERSION}")
    con.commit()
    return _enable_hybrid_capture(con)

CHEQUE_STATES = ("Bekliyor", "Portföyde", "Teminat", "Tahsilde", "Ciro Edildi", "Tahsil Edildi", "Ödendi", "İade", "Karşılıksız")


CHEQUE_STATUS_REPORTS = {
    "Tahsildeki Çekler Dökümü": "collection",
    "Kendi Çeklerimiz Dökümü": "own",
    "Ciro Edilen Çekler Dökümü": "endorsed",
    "Portföydeki Çekler Dökümü": "portfolio",
}


def cheque_matches_view(direction, status, view):
    if view == "endorsed":
        return status == "Ciro Edildi"
    if view in ("received", "own"):
        return direction == ("Alınan" if view == "received" else "Verilen")
    if view == "collection":
        return direction == "Alınan" and status == "Tahsilde"
    if view == "portfolio":
        return direction == "Alınan" and status in ("Bekliyor", "Portföyde")
    return True


def normalize_personel_iban(value):
    iban = "".join(value.split()).upper()
    if not iban:
        return ""
    if not re.fullmatch(r"TR[0-9]{24}", iban):
        raise ValueError("IBAN, TR ile başlamalı ve toplam 26 karakter olmalıdır.")
    if int(iban[4:] + "2927" + iban[2:4]) % 97 != 1:
        raise ValueError("IBAN kontrolü başarısız. Bankadaki IBAN'ı kontrol edin.")
    return iban


def save_personel_iban(db, personel_id, iban):
    if iban:
        db.execute("""INSERT INTO personel_odeme_bilgisi(personel_id,iban) VALUES (?,?)
            ON CONFLICT(personel_id) DO UPDATE SET iban=excluded.iban""", (personel_id, iban))
    else:
        db.execute("DELETE FROM personel_odeme_bilgisi WHERE personel_id=?", (personel_id,))


def normalize_amount_text(value):
    """Normalize Turkish and international numeric formats."""
    raw = str(value if value is not None else "").replace("₺", "").replace("TL", "").replace("tl", "")
    raw = "".join(raw.split()).replace("\u200b", "")
    if not raw:
        raise ValueError("Tutar boş bırakılamaz.")
    if not re.fullmatch(r"[+-]?[0-9.,]+", raw):
        raise ValueError(f"Geçersiz tutar: {value!r}")
    sign = ""
    if raw[0] in "+-":
        sign, raw = raw[0], raw[1:]
    if not raw or not any(ch.isdigit() for ch in raw):
        raise ValueError("Geçersiz tutar.")
    if "," in raw and "." in raw:
        decimal = "," if raw.rfind(",") > raw.rfind(".") else "."
        thousands = "." if decimal == "," else ","
        whole, fraction = raw.rsplit(decimal, 1)
        if not fraction.isdigit() or not re.fullmatch(r"[0-9]{1,3}(?:" + re.escape(thousands) + r"[0-9]{3})*|[0-9]+", whole):
            raise ValueError(f"Geçersiz tutar: {value!r}")
        normalized = whole.replace(thousands, "") + "." + fraction
    elif raw.count(".") > 1 or raw.count(",") > 1:
        sep = "." if "." in raw else ","
        chunks = raw.split(sep)
        if not chunks[0].isdigit() or any(len(c) != 3 or not c.isdigit() for c in chunks[1:]):
            raise ValueError(f"Geçersiz tutar: {value!r}")
        normalized = "".join(chunks)
    elif "," in raw:
        normalized = raw.replace(",", ".")
    else:
        normalized = raw
    return sign + normalized


def parse_amount(value):
    import math
    amount = float(normalize_amount_text(value))
    if not math.isfinite(amount):
        raise ValueError("Geçersiz tutar.")
    return amount


def mastarci_hakedis(quantity, price):
    quantity, price = (Decimal(normalize_amount_text(value)) for value in (quantity, price))
    total = int((quantity * price * 100).quantize(Decimal("1"), rounding=ROUND_HALF_UP))
    if quantity <= 0 or price <= 0 or not 0 < total < 2**63:
        raise ValueError("Metreküp, birim fiyat ve hakediş tutarını kontrol edin.")
    return quantity, price, total


def mastarci_odeme_kurus(value):
    amount = Decimal(normalize_amount_text(value)) * 100
    if not 0 < amount < 2**63 or amount != amount.to_integral_value():
        raise ValueError("Ödemeyi sıfırdan büyük ve en fazla iki ondalık hane ile girin.")
    return int(amount)


def safe_float(value, default=0.0):
    """Convert database/UI numeric values including Turkish and spaced formats.

    Examples: 8524130.00, 8 524 130.00, 8.524.130,00 and 8,5.
    Empty optional values become default; malformed values raise a clear ValueError.
    """
    if value is None or (isinstance(value, str) and not value.strip()):
        return default
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return float(value)
    try:
        return parse_amount(value)
    except (TypeError, ValueError, OverflowError) as exc:
        raise ValueError(f"Geçersiz sayısal değer: {value!r}") from exc


def normalize_search_text(value):
    """Normalize Turkish text for forgiving, case-insensitive customer search."""
    import unicodedata
    text = str(value or "").strip().replace("ı", "i").replace("İ", "i").casefold()
    return "".join(ch for ch in unicodedata.normalize("NFKD", text)
                   if not unicodedata.combining(ch))


NO_CUSTOMER_SELECTION = "(Cari seçilmedi)"


def filter_customer_options(options, typed):
    """Return matching suggestions without changing or selecting the user's text."""
    query = normalize_search_text(typed)
    if not query or typed == NO_CUSTOMER_SELECTION or typed in options:
        return list(options)
    return [item for item in options if query in normalize_search_text(item)]


def resolve_customer_id(connection, value, allowed_types=("Müşteri", "Diğer")):
    """Resolve a selected 'ID - title' or an exact manually typed customer title."""
    value = str(value or "").strip()
    if not value or value == NO_CUSTOMER_SELECTION:
        return None
    match = re.match(r"^(\d+)\s+-\s+", value)
    if match:
        row = connection.execute("SELECT id,tur FROM cari WHERE id=?", (int(match.group(1)),)).fetchone()
        if not row or (allowed_types and row[1] not in allowed_types):
            raise ValueError("Seçilen cari hesap bulunamadı veya bu işlem için uygun değil.")
        return row[0]
    sql = "SELECT id,unvan FROM cari"
    if allowed_types:
        sql += " WHERE tur IN (" + ",".join("?" for _ in allowed_types) + ")"
    rows = connection.execute(sql + " ORDER BY id", allowed_types or ()).fetchall()
    query = normalize_search_text(value)
    exact = [row[0] for row in rows if normalize_search_text(row[1]) == query]
    if len(exact) == 1:
        return exact[0]
    if len(exact) > 1:
        raise ValueError("Aynı ünvanla birden fazla cari var. Lütfen listeden ID'li kaydı seçin.")
    raise ValueError("Yazdığınız cari bulunamadı. Lütfen açılan önerilerden bir cari seçin.")


def linked_beton_sale_id(description):
    """Return the source sale ID for an automatically generated Cari movement."""
    match = re.search(r"\[SATIŞ:(\d+)\]", str(description or ""), flags=re.IGNORECASE)
    if not match:
        match = re.match(r"Beton satış #(\d+)(?!\d)", str(description or ""), flags=re.IGNORECASE)
    return int(match.group(1)) if match else None


AUDIT_SECTIONS = {
    "cari": "Cari kartı", "hareket": "Cari hareketi", "beton_satis": "Beton satışı",
    "cek": "Çek", "stok": "Stok kartı", "stok_hareket": "Stok hareketi",
    "personel": "Personel", "maas_odeme": "Maaş ödemesi", "santiye": "Şantiye",
    "fatura": "Satış faturası", "fatura_tahsilat": "Fatura tahsilatı",
    "gelen_fatura": "Alış faturası", "gelen_fatura_odeme": "Alış faturası ödemesi",
    "nakit_kasa": "Nakit kasa", "banka_hareket": "Banka hareketi",
    "personel_puantaj": "Puantaj", "puantaj_onay": "Puantaj onayı",
    "mastarci_hesap": "Mastarcı hesabı",
}
AUDIT_ACTIONS = {"INSERT": "Eklendi", "UPDATE": "Düzenlendi", "DELETE": "Silindi"}
AUDIT_FIELDS = {
    "id": "Kayıt no", "cari_id": "Cari", "tarih": "Belge tarihi",
    "miktar_m3": "Miktar (m³)", "birim_fiyat": "Birim fiyat",
    "beton_cinsi": "Beton cinsi", "pompa_ucreti": "Pompa ücreti",
    "mikser_nakliye_ucreti": "Mikser nakliye ücreti", "odeme_durumu": "Ödeme durumu",
    "santiye_id": "Şantiye no", "cek_no": "Çek no", "aciklama": "Açıklama",
    "tutar": "Tutar", "toplam": "Toplam", "unvan": "Ünvan", "avans_id": "Bağlı avans",
}


def audit_display_groups(rows):
    """Match only unambiguous audit entries carrying the concrete sale's explicit link."""
    entries = []
    sales = {}
    for audit_id, timestamp, actor, table, action, record_id, old, new, operation in rows:
        before, after = stored_details(old), stored_details(new)
        values = after or before
        entry = (audit_id, timestamp, actor, table, action, record_id, before, after)
        entries.append((entry, operation))
        if table == "beton_satis":
            key = (operation, timestamp, actor, action, record_id,
                   values.get("cari_id"), values.get("tarih"))
            sales.setdefault(key, []).append(audit_id)
    linked = {}
    hidden = set()
    for entry, operation in entries:
        audit_id, timestamp, actor, table, action, _, before, after = entry
        if table != "hareket":
            continue
        values = after or before
        sale_id = linked_beton_sale_id(values.get("aciklama"))
        if sale_id is None or values.get("kategori") != "Satış" or values.get("tur") != "Borç":
            continue
        key = (operation, timestamp, actor, action, sale_id,
               values.get("cari_id"), values.get("tarih"))
        matches = sales.get(key, ())
        if len(matches) == 1:
            linked.setdefault(matches[0], []).append(entry)
            hidden.add(audit_id)
    return [(entry, *linked.get(entry[0], ())) for entry, _ in entries if entry[0] not in hidden]


def concrete_sale_totals(m3_value, price_value="", pump_value="0", transport_value="0"):
    """M³ is mandatory; an omitted unit price means a zero-value cari sale."""
    miktar = parse_amount(m3_value)
    fiyat = parse_amount(price_value or "0")
    pompa = parse_amount(pump_value or "0")
    nakliye = parse_amount(transport_value or "0")
    if miktar <= 0 or min(fiyat, pompa, nakliye) < 0:
        raise ValueError("Metreküp sıfırdan büyük; fiyat, pompa ve mikser nakliye ücreti geçerli ve negatif olmayan değerler olmalı.")
    return miktar, fiyat, pompa, nakliye, round(miktar * fiyat + pompa + nakliye, 2)


def display_date(value):
    """ISO date from database -> Turkish DD.MM.YYYY for the interface."""
    if not value:
        return value
    try:
        return datetime.strptime(str(value)[:10], "%Y-%m-%d").strftime("%d.%m.%Y")
    except (ValueError, TypeError):
        return value

def format_m3(value):
    """Metreküp miktarını küsuratı kaybetmeden, gereksiz sıfırları göstermeden yaz."""
    try:
        number = safe_float(value or 0)
    except (TypeError, ValueError):
        number = 0.0
    return f"{number:,.3f}".rstrip("0").rstrip(".")


def payment_receipt(db, source, record_id):
    """Read one canonical payment. Mirrored cash, bank and income rows never issue a second receipt."""
    if source == "invoice":
        row = db.execute("""SELECT p.tarih,c.unvan,p.tutar,p.yontem,p.aciklama,f.belge_no,f.cari_id
            FROM gelen_fatura_odeme p JOIN gelen_fatura f ON f.id=p.fatura_id
            JOIN cari c ON c.id=f.cari_id WHERE p.id=?""", (record_id,)).fetchone()
        title, prefix = "Ödeme Makbuzu", "ODM-F"
        extra = [("Alış faturası", row[5])] if row and row[5] else []
    elif source == "movement":
        row = db.execute("""SELECT h.tarih,c.unvan,h.tutar,h.odeme_yontemi,h.aciklama,h.kategori,h.cari_id
            FROM hareket h JOIN cari c ON c.id=h.cari_id
            WHERE h.id=? AND h.tur='Alacak' AND h.kategori IN ('Tahsilat','Tedarikçi Ödemesi')""",
            (record_id,)).fetchone()
        collection = row and row[5] == "Tahsilat"
        title, prefix = ("Tahsilat Makbuzu", "THS") if collection else ("Ödeme Makbuzu", "ODM")
        extra = []
        if collection:
            # The journal links exact entries from the same write. Older records may lack a link.
            linked = db.execute("""SELECT f.belge_no, k.cek_no, k.vade, k.banka
                FROM audit_log a JOIN operation_audit o ON o.audit_id=a.id
                JOIN operation_audit related ON related.operation_id=o.operation_id
                JOIN audit_log r ON r.id=related.audit_id AND r.action='INSERT'
                LEFT JOIN fatura_tahsilat p ON r.table_name='fatura_tahsilat' AND p.id=r.record_id
                LEFT JOIN fatura f ON f.id=p.fatura_id AND f.cari_id=?
                LEFT JOIN cek k ON r.table_name='cek' AND k.id=r.record_id AND k.cari_id=?
                WHERE a.table_name='hareket' AND a.record_id=? AND a.action='INSERT'
                    AND (f.id IS NOT NULL OR k.id IS NOT NULL)""", (row[6], row[6], record_id)).fetchall()
            for index, label in enumerate(("Satış faturası", "Çek no", "Çek vadesi", "Banka")):
                candidates = {item[index] for item in linked if item[index]}
                if len(candidates) == 1:
                    value = candidates.pop()
                    extra.append((label, display_date(value) if index == 2 else value))
    else:
        raise ValueError("Makbuz kaynağı geçersiz.")
    if not row or cents(row[2]) <= 0:
        raise ValueError("Bu kayıt için geçerli bir tahsilat veya ödeme bulunamadı.")
    return title, f"{prefix}-{record_id}", row[:5], extra


def dashboard_attention_rows(db, today, kind):
    if kind == "Fiyat Bekleyen Beton":
        return db.execute("""SELECT b.tarih, COALESCE(c.unvan,'—'),
                COALESCE(NULLIF(s.ad,''),'—'), b.beton_cinsi, b.miktar_m3
            FROM beton_satis b LEFT JOIN cari c ON c.id=b.cari_id
            LEFT JOIN santiye s ON s.id=b.santiye_id
            WHERE b.miktar_m3>0 AND COALESCE(b.birim_fiyat,0)=0
                AND TRIM(COALESCE(b.odeme_durumu,''))<>'Tahsil Edildi'
            ORDER BY b.tarih,b.id""").fetchall()
    cutoff = (today + timedelta(days=7)).isoformat()
    return db.execute("""SELECT 'Çek', k.vade, COALESCE(c.unvan,k.kesideci_lehtar,'—'),
                k.cek_no, k.yon, k.tutar
            FROM cek k LEFT JOIN cari c ON c.id=k.cari_id
            WHERE k.durum IN ('Bekliyor','Portföyde','Tahsilde')
                AND date(k.vade)<=?
            UNION ALL
            SELECT 'Alış faturası', f.vade, c.unvan, f.belge_no, 'Ödenecek',
                ROUND(f.genel_toplam-f.odenen,2)
            FROM gelen_fatura f JOIN cari c ON c.id=f.cari_id
            WHERE ROUND(f.genel_toplam-f.odenen,2)>0
                AND date(f.vade)<=?
            ORDER BY 2,1,3,4""", (cutoff,cutoff)).fetchall()


def debt_list_rows(db):
    rows = db.execute("""WITH pending AS (
            SELECT cari_id, SUM(miktar_m3) AS quantity
            FROM beton_satis
            WHERE cari_id IS NOT NULL AND miktar_m3 > 0
              AND COALESCE(birim_fiyat, 0) = 0
              AND TRIM(COALESCE(odeme_durumu, '')) <> 'Tahsil Edildi'
            GROUP BY cari_id
        )
        SELECT b.cari_id,b.unvan,b.toplam_borc,b.toplam_alacak,b.bakiye,p.quantity
        FROM cari_bakiye b
        JOIN cari c ON c.id=b.cari_id
        LEFT JOIN pending p ON p.cari_id=b.cari_id
        WHERE (b.bakiye > 0.005 OR p.quantity > 0)
          AND (c.tur='Müşteri' OR (c.tur='Diğer' AND EXISTS (
              SELECT 1 FROM beton_satis s WHERE s.cari_id=c.id AND s.miktar_m3 > 0
          )))
        ORDER BY MAX(b.bakiye, 0) DESC,b.unvan COLLATE NOCASE""")
    for cid, name, debt, credit, balance, pending_m3 in rows:
        remaining = balance if balance > 0.005 else 0
        status = "Ödeme / mahsup kaydı var" if credit > 0.005 else "Ödeme / mahsup kaydı yok"
        if pending_m3:
            status = f"{format_m3(pending_m3).translate(str.maketrans(",.", ".,"))} m³ · Fiyat bekliyor"
        yield cid, name, debt, credit, remaining, status


DEBT_REPORT_GROUPS = ("Firmalar", "Şahıslar", "Sınıflandırılacak")
DEBT_REPORT_ALL = "Tüm Cariler"
DEBT_REPORT_HEADERS = ("Cari / Beton cinsi / İşlem", "m³", "Birim fiyat (TL)", "Tutar (TL)")

def scoped_debt_report(groups, group=DEBT_REPORT_ALL, search=""):
    """Use one read-only scope for screen, PDF and XLSX; retain whole customer blocks."""
    if group not in (DEBT_REPORT_ALL, *DEBT_REPORT_GROUPS):
        raise ValueError("Geçersiz cari grubu seçimi.")
    term = normalize_search_text(search)
    return {g: [r for r in groups[g] if not term or term in normalize_search_text(r[1])]
            for g in DEBT_REPORT_GROUPS if group == DEBT_REPORT_ALL or g == group}

def debt_report_scope(app):
    group = app.debt_report_group.get() if hasattr(app, "debt_report_group") else DEBT_REPORT_ALL
    search = app.debt_report_tree._search_var.get() if hasattr(app, "debt_report_tree") else ""
    return group, search

DEBT_CLASS_PATTERN = r"(?m)^\[Borç raporu: (Firma|Şahıs)\]\s*$"

def debt_customer_group(name, tax_id="", notes=""):
    """Prefer a user's explicit classification, then tax ID and recognizable trade names."""
    # Explicit user-approved company names take precedence over heuristic rules.
    import unicodedata
    normalized_name = "".join(
        ch for ch in unicodedata.normalize("NFKD", str(name or "").casefold().replace("ı", "i"))
        if not unicodedata.combining(ch)
    )
    normalized_name = re.sub(r"[^a-z0-9]+", " ", normalized_name).strip()
    company_names = (
        "golbasi prefabrik", "hoytas", "karar otelcilik",
        "or cim", "yil sun", "hikmet yildirim",
    )
    if any(company in normalized_name for company in company_names):
        return "Firmalar"
    marker = re.search(DEBT_CLASS_PATTERN, notes or "")
    if marker:
        return "Firmalar" if marker.group(1) == "Firma" else "Şahıslar"
    tax = re.sub(r"\D", "", str(tax_id or ""))
    if len(tax) == 10:
        return "Firmalar"
    if len(tax) == 11:
        return "Şahıslar"
    import unicodedata
    normalized = "".join(c for c in unicodedata.normalize("NFKD", str(name).casefold().replace("ı", "i")) if not unicodedata.combining(c))
    words = re.findall(r"[a-z]+", normalized)
    if set(words) & {"hika","insaat","asfalt","beton","yapi","ltd","limited","sti","sanayi","ticaret","muhendislik","harita","taahhut","nakliyat","lojistik","enerji","orman","madencilik","turizm","anonim","sirketi","yol","belediyesi","kooperatif"} or re.search(r"\ba\s*\.\s*s\b", normalized):
        return "Firmalar"
    # A business-like name cannot safely be classified based on word count alone.
    # Common Turkish personal names give a useful initial grouping; uncertain names remain visible.
    first_names = {"ahmet","mehmet","ali","veli","mustafa","ibrahim","hasan","huseyin","halil","omer","osman","murat","kaan","eren","yusuf","emre","fatih","ismail","mahmut","ramazan","abdullah","habib","hakan","serkan","burak","huseyin","recep","salih","suleyman","bekir","kemal","metin","ayse","fatma","emine","zeynep","hatice","merve","erkan","adem","enes","oguz","yasin","yilmaz","yakup","ismail","ismail","tuncay","orhan","sinan","ferhat","sezai","kadir","saban","seyit","selim","mehmetcan","yunus"}
    if len(words) >= 2 and words[0] in first_names:
        return "Şahıslar"
    # User confirmed that remaining unclassified debtors are individuals.
    return "Şahıslar"

def customer_payment_details(db, cid):
    """Separate payment methods from ledger offsets."""
    result = dict(nakit=0, banka=0, diger=0, cek_tahsil=0, cek_bekleyen=0, cek_ciro=0, cek_diger=0)
    for method, amount in db.execute("""SELECT odeme_yontemi,tutar FROM hareket
        WHERE cari_id=? AND tur='Alacak' AND kategori IN ('Tahsilat','Satış')
        AND odeme_yontemi IN ('Nakit','Banka Havalesi / EFT','Banka','Havale','EFT','Kredi Kartı')""", (cid,)):
        key = "nakit" if method == "Nakit" else "diger" if method == "Kredi Kartı" else "banka"
        result[key] += cents(amount)
    for status, amount in db.execute("SELECT durum,tutar FROM cek WHERE cari_id=? AND yon='Alınan'", (cid,)):
        key = ("cek_tahsil" if status == "Tahsil Edildi" else
               "cek_bekleyen" if status in ("Bekliyor","Portföyde","Tahsilde") else
               "cek_ciro" if status == "Ciro Edildi" else "cek_diger")
        result[key] += cents(amount)
    return result


def customer_payment_breakdown(db, cid):
    p = customer_payment_details(db, cid)
    return p["nakit"] + p["banka"] + p["diger"] + p["cek_tahsil"], p["cek_bekleyen"], p["cek_ciro"]


def customer_payment_lines(p):
    return [("Nakit", p["nakit"]), ("Banka / Havale", p["banka"]),
            ("Diğer tahsilat", p["diger"]), ("Tahsil edilen çek", p["cek_tahsil"]),
            ("Tahsilatı bekleyen çek", p["cek_bekleyen"]), ("Ciro edilmiş çek", p["cek_ciro"]),
            ("Diğer durumdaki çek", p["cek_diger"])]


def cheque_detail_for_movement(db, cid, kind, description, method, amount):
    if method != "Çek" or kind != "Alacak":
        return ""
    marker = re.search(r"\[ÇEK:(\d+)\]", description or "")
    params = (cid, int(marker[1])) if marker else (cid, amount, description or "")
    condition = "id=?" if marker else "tutar=? AND COALESCE(notlar,'')=?"
    matches = db.execute(
        f"SELECT cek_no,banka,vade,durum FROM cek WHERE cari_id=? AND yon='Alınan' AND {condition}", params
    ).fetchall()
    if len(matches) != 1:
        return "Çek bağlantısı doğrulanamadı; Bağlı Çekler sekmesini kontrol edin."
    no, bank, due, status = matches[0]
    return f"Çek no: {no or '—'} · Banka: {bank or '—'} · Vade: {display_date(due) if due else '—'} · Durum: {status or '—'}"


STATEMENT_HEADINGS = ("Tarih", "Fiş No", "İşlem Türü", "Belge No", "Açıklama", "Borç (TL)", "Tahsilat (TL)", "Bakiye (TL)")

def statement_report_rows(db, cari_id):
    """Authoritative ledger rows, with verified linked document numbers and exact cents."""
    sales = {r[0]: r[1:] for r in db.execute("""SELECT b.id,b.beton_cinsi,b.miktar_m3,b.birim_fiyat,
        b.pompa_ucreti,b.toplam,COALESCE(s.ad,''),b.aciklama,b.odeme_durumu,
        b.mikser_nakliye_ucreti,f.belge_no FROM beton_satis b
        LEFT JOIN santiye s ON s.id=b.santiye_id LEFT JOIN fatura f ON f.id=b.fatura_id
        WHERE b.cari_id=?""", (cari_id,))}
    invoices = dict(db.execute("SELECT id,belge_no FROM fatura WHERE cari_id=?", (cari_id,)))
    checks = dict(db.execute("SELECT id,cek_no FROM cek WHERE cari_id=?", (cari_id,)))
    rows = []
    balance = 0
    for mid, day, kind, cat, note, method, amount in db.execute("""SELECT id,tarih,tur,kategori,
        COALESCE(aciklama,''),COALESCE(odeme_yontemi,''),tutar FROM hareket
        WHERE cari_id=? AND tur IN ('Borç','Alacak') ORDER BY tarih,id""", (cari_id,)):
        sale = sales.get(linked_beton_sale_id(note))
        cheque = re.search(r"\[ÇEK:(\d+)\]",note)
        invoice = re.search(r"\[FATURA:(\d+)\]",note)
        document = (checks.get(int(cheque[1])) if cheque else None) or (invoices.get(int(invoice[1])) if invoice else None) or (sale[-1] if sale else None)
        description = cari_movement_description(kind,cat,note,method,sale[:-1] if sale and kind=="Borç" else None)
        detail = cheque_detail_for_movement(db,cari_id,kind,note,method,amount)
        if detail:
            if cat=="Çek" or method=="Çek":
                description = detail if cheque else description + " · " + detail
            else:
                description += " · " + detail
            if not document:
                match = re.search(r"Çek no: (.*?) · Banka:",detail)
                document = match[1] if match else None
        if method and method not in description:
            description += " · Ödeme: " + method
        operation = ("Beton satışı" if sale and kind=="Borç" else
                     ("Çek girişi" if kind=="Alacak" else "Çek çıkışı") if cat=="Çek" or method=="Çek" else
                     "Tahsilat" if cat=="Tahsilat" and kind=="Alacak" else f"{cat} ({kind})")
        debit, credit = (cents(amount),0) if kind=="Borç" else (0,cents(amount))
        balance += debit-credit
        rows.append((display_date(day),mid,operation,document or "—",description,debit,credit,balance))
    return rows


def add_statement_excel(wb, customer, rows, logo_path):
    """First printable worksheet mirrors the PDF ledger; other detail tabs are retained."""
    from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
    from openpyxl.utils import get_column_letter
    from openpyxl.drawing.image import Image as XLImage
    from openpyxl.worksheet.page import PageMargins
    import math
    ws=wb.create_sheet("Cari Hesap Ekstresi",0)
    wb.active=0
    ws.merge_cells("B1:H1"); ws["B1"]="HOYTAŞ HAZIR BETON | CARİ HESAP EKSTRESİ"
    ws["B1"].font=Font(name="Aptos",size=16,bold=True,color="174D30")
    ws["B1"].alignment=Alignment(vertical="center",wrap_text=True)
    ws.row_dimensions[1].height=40
    if os.path.isfile(logo_path):
        logo=XLImage(logo_path); scale=min(48/logo.width,48/logo.height)
        logo.width*=scale; logo.height*=scale; ws.add_image(logo,"A1")
    ws.merge_cells("A2:H2"); ws["A2"]="Hesap Adı: "+customer[0]
    ws["A2"].font=Font(name="Aptos",bold=True,size=12,color="174D30")
    ws.merge_cells("A3:D3"); ws["A3"]="Telefon: "+(customer[1] or "—")
    ws.merge_cells("E3:H3"); ws["E3"]="Dönem: "+(rows[0][0]+" – "+rows[-1][0] if rows else "Hareket yok")
    ws.merge_cells("A4:H4"); ws["A4"]="Tutarlar TL • Tüm hesap hareketleri • Borç ve tahsilat / mahsup"
    ws.append(list(STATEMENT_HEADINGS))
    for row in rows:
        ws.append([*row[:5],*(v/100 for v in row[5:])])
    total_debit=sum(r[5] for r in rows); total_credit=sum(r[6] for r in rows)
    if not rows: ws.append(["Hareket yok"])
    ws.append(["","","","","RAPOR TOPLAMI",total_debit/100,total_credit/100,(total_debit-total_credit)/100])
    last=ws.max_row
    widths=(12,7,13,13,29,15,15,19)
    for i,width in enumerate(widths,1): ws.column_dimensions[get_column_letter(i)].width=width
    for rr in range(5,last+1):
        for cc in range(1,9):
            cell=ws.cell(rr,cc)
            cell.font=Font(name="Aptos",size=10,bold=rr in (5,last),color="FFFFFF" if rr==5 else "15251B")
            cell.fill=PatternFill("solid",fgColor="174D30" if rr==5 else "DDECE0" if rr==last else "F2F7F3" if rr%2==0 else "FFFFFF")
            cell.alignment=Alignment(vertical="top",wrap_text=True,horizontal="right" if cc>=6 else "left")
            cell.border=Border(bottom=Side(style="hair",color="CEDBD1"))
            if rr>5 and cc>=6: cell.number_format='#,##0.00'
            if rr>5 and cc==8: cell.number_format='#,##0.00" (Borçlu)";#,##0.00" (Fazla Ödeme)";0.00" (Hesap Kapalı)"'
            if cell.data_type=="f": cell.data_type="s"
        ws.row_dimensions[rr].height=25 if rr in (5,last) else min(409,max(30,14*max(sum(max(1,math.ceil(len(line)/max(1,widths[cc-1]-3))) for line in str(ws.cell(rr,cc).value or "").split("\n")) for cc in (3,4,5))))
    ws._hoytas_header_row=5
    ws.freeze_panes="A6"
    ws.sheet_view.showGridLines=False
    ws.print_area=f"A1:H{last}"
    ws.print_title_rows="1:5"
    ws.page_setup.paperSize=ws.PAPERSIZE_A4
    ws.page_setup.orientation=ws.ORIENTATION_PORTRAIT
    ws.page_setup.fitToWidth=1; ws.page_setup.fitToHeight=0
    ws.sheet_properties.pageSetUpPr.fitToPage=True
    ws.page_margins=PageMargins(left=.25,right=.25,top=.35,bottom=.35,header=.15,footer=.15)
    ws.oddFooter.center.text="Sayfa &P"
    return ws

def detailed_debt_report(db):
    """Read-only single-snapshot report. Ledger balance is authoritative, never inferred from sales."""
    result = {group: [] for group in DEBT_REPORT_GROUPS}
    base_rows = list(debt_list_rows(db))
    for cid, name, debt, credit, remaining, status in base_rows:
        tax, notes = db.execute("SELECT vergi_no,notlar FROM cari WHERE id=?", (cid,)).fetchone()
        group = debt_customer_group(name, tax, notes)
        items = {}
        pump = transport = recorded = calculated = 0
        total_quantity = Decimal(0)
        pending_qty = Decimal(0)
        for kind, qty, price, p, t, total, payment in db.execute("""SELECT beton_cinsi,miktar_m3,birim_fiyat,
            COALESCE(pompa_ucreti,0),COALESCE(mikser_nakliye_ucreti,0),toplam,odeme_durumu
            FROM beton_satis WHERE cari_id=? ORDER BY tarih,id""", (cid,)):
            qty, price = Decimal(str(qty or 0)), Decimal(str(price or 0))
            key = (kind or "Belirtilmemiş", price)
            q, amount = items.get(key, (Decimal(0), 0))
            line = cents(qty*price)
            items[key] = q+qty, amount+line
            total_quantity += qty
            calculated += line
            pump += cents(p or 0)
            transport += cents(t or 0)
            recorded += cents(total or 0)
            if not price and str(payment or '').strip() != "Tahsil Edildi":
                pending_qty += qty
        debt, credit = cents(debt), cents(credit)
        collected, pending, endorsed = customer_payment_breakdown(db, cid)
        rows = [(name, None, None, None)]
        rows.extend((kind, float(q), float(price) if price else "Fiyat girilmemiş", amount/100 if price else None)
                    for (kind, price), (q, amount) in sorted(items.items()))
        rows.append(("Toplam beton", float(total_quantity), None, None))
        if pending_qty:
            rows.append(("Fiyat bekleyen beton", float(pending_qty), None, None))
        if pump:
            rows.append(("Pompa ücreti", None, None, pump/100))
        if transport:
            rows.append(("Mikser nakliye", None, None, transport/100))
        if recorded-calculated-pump-transport:
            rows.append(("Kayıtlı satış tutarı farkı", None, None, (recorded-calculated-pump-transport)/100))
        if debt-recorded:
            rows.append(("Diğer cari borç / satış farkı", None, None, (debt-recorded)/100))
        rows.extend([("Toplam borç",None,None,debt/100),
                     ("Alınan ödeme / mahsup",None,None,credit/100),
                     ("Tahsil edilen (nakit/banka/tahsil çek)",None,None,collected/100),
                     ("Tahsilatı bekleyen çek",None,None,pending/100)])
        if endorsed:
            rows.append(("Ciro edilmiş çek",None,None,endorsed/100))
        remaining_cents = max(cents(remaining), 0)
        rows.append(("Kalan borç",None,None,remaining_cents/100))
        # A prepaid customer can still have unpriced m³; never show their advance as debt.
        if credit > debt:
            rows.append(("Fazla Ödeme Bakiyesi",None,None,(credit-debt)/100))
        result[group].append((cid, name, remaining_cents, total_quantity, rows))
    for records in result.values():
        records.sort(key=lambda r: r[1].casefold())
    validate_debt_report(base_rows, result)
    return result


def validate_debt_report(base_rows, groups):
    """Require an exact one-to-one match of source cari IDs and open balances."""
    expected = {r[0]: max(cents(r[4]), 0) for r in base_rows}
    records = [r for group in DEBT_REPORT_GROUPS for r in groups[group]]
    actual = {r[0]: r[2] for r in records}
    if len(expected) != len(base_rows) or len(actual) != len(records) or actual != expected:
        raise ValueError("Borç dökümü kontrolü başarısız: cari sayısı veya kalan borç tutarı uyuşmuyor.")


def debt_report_records(groups):
    return [r for group in DEBT_REPORT_GROUPS for r in groups.get(group, ())]


def debt_report_rows(records):
    remaining = sum(r[2] for r in records)
    quantity = sum((r[3] for r in records), Decimal(0))
    rows = [("GENEL TOPLAM KALAN BORÇ", float(quantity), None, remaining/100)]
    for _, _, _, _, block in records:
        rows.extend(block)
    if not records:
        rows.append(("Bu grupta açık borç veya fiyat bekleyen beton yok.",None,None,None))
    return rows

def debt_report_workbook(groups, logo_path):
    from hybrid_debt_report_layout import build_debt_workbook
    return build_debt_workbook(groups, logo_path)


def format_beton_aciklama(cinsi, miktar, birim_fiyat, pompa_ucreti=0, toplam=None,
                          santiye="", notlar="", odeme_durumu="", mikser_nakliye_ucreti=0):
    """Beton satışını her ekranda aynı, eksiksiz ve okunaklı dille açıkla."""
    m3 = safe_float(miktar or 0)
    fiyat = safe_float(birim_fiyat or 0)
    pompa = safe_float(pompa_ucreti or 0)
    nakliye = safe_float(mikser_nakliye_ucreti or 0)
    genel = safe_float(toplam) if toplam is not None else round(m3 * fiyat + pompa + nakliye, 2)
    parts = [f"{(cinsi or 'Hazır beton').strip()} beton",
             f"{format_m3(m3)} m³",
             f"{fiyat:,.2f} TL/m³"]
    parts.append(f"Pompa: {pompa:,.2f} TL (Var)" if pompa > 0.005 else "Pompa: Yok")
    if nakliye:
        parts.append(f"Mikser nakliye: {nakliye:,.2f} TL")
    parts.append(f"Toplam: {genel:,.2f} TL")
    if santiye and str(santiye).strip():
        parts.append(f"Şantiye: {str(santiye).strip()}")
    if odeme_durumu and str(odeme_durumu).strip():
        parts.append(f"Ödeme: {str(odeme_durumu).strip()}")
    if notlar and str(notlar).strip():
        parts.append(f"Not: {str(notlar).strip()}")
    return " • ".join(parts)


def concrete_note(notlar="", santiye="", *, invoice="", price=None):
    """Only information not already displayed in separate concrete columns."""
    parts = []
    if price is not None and safe_float(price or 0) <= 0:
        parts.append("Birim fiyat bekliyor")
    if str(invoice or "").strip():
        parts.append(f"Fatura: {invoice}")
    if str(santiye or "").strip():
        parts.append(f"Şantiye: {santiye}")
    if str(notlar or "").strip():
        parts.append(str(notlar).strip())
    return " · ".join(parts) or "—"


def fit_description_columns(sheet, header_row=1):
    """Wrap descriptive cells and reserve a conservative height for every line."""
    from copy import copy
    from textwrap import wrap
    from openpyxl.utils import get_column_letter
    for cell in sheet[header_row]:
        heading = str(cell.value or "").casefold()
        if not any(word in heading for word in ("açıklama", "aciklama", "notlar", "not /", "malzeme / hizmet")):
            continue
        col = cell.column
        dim = sheet.column_dimensions[get_column_letter(col)]
        dim.width = max(dim.width or 0, 48)
        # A conservative width also accounts for proportional font glyphs.
        chars = max(12, int(dim.width * 0.78))
        for row in range(header_row + 1, sheet.max_row + 1):
            target = sheet.cell(row, col)
            alignment = copy(target.alignment)
            alignment.wrap_text = True
            alignment.vertical = "top"
            target.alignment = alignment
            lines = sum(max(1, len(wrap(line, width=chars))) for line in str(target.value or "").split("\n"))
            height = min(409, max(24, 16 * lines + 6))
            sheet.row_dimensions[row].height = max(sheet.row_dimensions[row].height or 0, height)


def cari_movement_description(kind, category, description, payment, sale=None):
    """A readable presentation of the stored movement; never changes its accounting value."""
    note = str(description or "").strip()
    if sale is not None and kind == "Borç":
        concrete, m3, price, pump, _total, site, sale_note, _status, transport = sale
        parts = [f"{(concrete + ' beton') if concrete and concrete.upper().startswith('C') else concrete or 'Hazır beton'} · {format_m3(m3).translate(str.maketrans(',.', '.,'))} m³",
                 f"{invoice_money(price)} TL/m³" if price else "Birim fiyat bekliyor"]
        if site:
            parts.append(f"Şantiye: {site}")
        if pump:
            parts.append(f"Pompa: {invoice_money(pump)} TL")
        if transport:
            parts.append(f"Mikser nakliye: {invoice_money(transport)} TL")
        if sale_note:
            parts.append(f"Not: {sale_note}")
        note = " · ".join(parts)
    else:
        # Internal machine markers remain in the database; the linked record number
        # is shown as a friendly reference instead of technical syntax.
        reference_names = {"SATIŞ":"Satış", "ÇEK":"Çek", "FATURA":"Fatura"}
        note = re.sub(r"\[(SATIŞ|ÇEK|FATURA):(\d+)\]", lambda m: f"({reference_names[m[1]]} Kayıt No: {m[2]})", note)
    note = re.sub(r"^Beton satış tahsilat(?:ı)?\s*#(\d+)", r"Beton satışı tahsilatı (Satış No: \1)", note, flags=re.IGNORECASE)
    note = re.sub(r"^Beton satış #(\d+)", r"Beton satışı (Satış No: \1)", note, flags=re.IGNORECASE)
    if not note:
        note = str(category or "").strip() or "Açıklama girilmemiş"
    return note


def cari_balance_label(value, *, short=False, currency=False):
    amount = invoice_money(abs(value)) + (" TL" if currency else "")
    if value > 0.005:
        return amount + " (Borçlu)"
    if value < -0.005:
        return amount + " (Fazla Ödeme)"
    return amount + " (Hesap Kapalı)"


def cari_pdf_details(category, note, method, movement_id):
    details = str(category or "").strip()
    if note and note != details:
        details += (" · " if details else "") + note
    if method:
        details += f" · Ödeme: {method}"
    return f"{details}\nFiş No {movement_id}"


def cheque_movement_description(cheque_id, direction, number, bank):
    return f"{direction} çek #{number or ''} - {bank or ''} [ÇEK:{cheque_id}]"


def is_managed_cheque_movement(db, movement_id):
    row = db.execute(
        "SELECT aciklama FROM hareket WHERE id=? AND kategori IN ('Çek','Çek Ciro','Çek İade') AND odeme_yontemi='Çek'",
        (movement_id,),
    ).fetchone()
    return bool(row and ((row[0] or "").startswith(("Alınan çek #", "Verilen çek #")) or re.search(r"\[ÇEK:\d+\]$",row[0] or "")))


def is_concrete_cheque(notes):
    return bool(re.fullmatch(r"Beton satış tahsilatı #[0-9]+", notes or ""))


def cheque_movement_id(db, cheque_id, cheque):
    direction, bank, customer, number, amount, notes = cheque
    if is_concrete_cheque(notes):
        raise ValueError("Bu çek beton satışına bağlı. Düzeltmeyi Beton Satışları ekranından yapın.")
    marker = f" [ÇEK:{cheque_id}]"
    matches = db.execute(
        "SELECT id FROM hareket WHERE kategori='Çek' AND substr(aciklama, -?)=?",
        (len(marker), marker),
    ).fetchall()
    from hybrid_cheque_bordro import is_collateral
    if not matches and is_collateral(notes):
        return None
    if not matches and customer is not None:
        description = f"{direction} çek #{number or ''} - {bank or ''}"
        kind = "Alacak" if direction == "Alınan" else "Borç"
        matches = db.execute(
            """SELECT id FROM hareket WHERE kategori='Çek' AND odeme_yontemi='Çek'
               AND cari_id=? AND aciklama=? AND tutar=? AND tur=?""",
            (customer, description, amount, kind),
        ).fetchall()
        if matches:
            duplicates = db.execute(
                """SELECT COUNT(*) FROM cek WHERE yon=? AND COALESCE(banka,'')=?
                   AND cari_id=? AND COALESCE(cek_no,'')=? AND tutar=?""",
                (direction, bank or "", customer, number or "", amount),
            ).fetchone()[0]
            if duplicates != 1:
                raise ValueError("Eski çekin cari bağlantısı belirsiz. Çek ve cari dökümünü karşılaştırın.")
        else:
            raise ValueError("Çekin cari hareketi bulunamadı. Çek ve cari dökümünü karşılaştırın.")
    if len(matches) > 1:
        raise ValueError("Çeke birden fazla cari hareketi bağlı. Çek ve cari dökümünü karşılaştırın.")
    return matches[0][0] if matches else None


def sync_beton_sale_cari_movement(db, sale_id):
    """Keep exactly one sale-originated debit movement in sync with its beton sale.

    Uses the immutable sale ID marker, repairs legacy rows, and never touches
    receipts/payments or unrelated manual cari movements.
    """
    sale = db.execute("""SELECT tarih,cari_id,beton_cinsi,miktar_m3,birim_fiyat,
        COALESCE(pompa_ucreti,0),toplam,COALESCE(aciklama,''),COALESCE(odeme_durumu,''),mikser_nakliye_ucreti
        FROM beton_satis WHERE id=?""", (sale_id,)).fetchone()
    if not sale:
        raise ValueError(f"Beton satış kaydı bulunamadı: {sale_id}")
    tarih,cari_id,cinsi,m3,fiyat,pompa,toplam,notlar,durum,nakliye = sale
    linked = [(mid,) for mid, desc in db.execute(
        "SELECT id,aciklama FROM hareket WHERE kategori='Satış' AND tur='Borç' ORDER BY id")
        if linked_beton_sale_id(desc) == sale_id]
    if not cari_id:
        for (movement_id,) in linked:
            db.execute("DELETE FROM hareket WHERE id=?", (movement_id,))
        return None
    description = format_beton_aciklama(cinsi,m3,fiyat,pompa,toplam,notlar=notlar,odeme_durumu=durum,mikser_nakliye_ucreti=nakliye)
    description = f"{description} [SATIŞ:{sale_id}]"
    if linked:
        keep_id = linked[0][0]
        db.execute("""UPDATE hareket SET tarih=?,cari_id=?,tur='Borç',kategori='Satış',
            aciklama=?,tutar=?,odeme_yontemi='Vadeli' WHERE id=?""",
            (tarih,cari_id,description,toplam,keep_id))
        # Remove only duplicate rows carrying the same explicit legacy/immutable link.
        for (duplicate_id,) in linked[1:]:
            db.execute("DELETE FROM hareket WHERE id=?", (duplicate_id,))
        return keep_id
    cur = db.insert_shared("""INSERT INTO hareket(tarih,cari_id,tur,kategori,aciklama,tutar,odeme_yontemi)
        VALUES(?,?,?,?,?,?,?)""", (tarih,cari_id,"Borç","Satış",description,toplam,"Vadeli"))
    return cur.lastrowid



def index_beton_movements(db):
    linked, legacy = {}, set()
    for row in db.execute("""SELECT id,cari_id,tarih,tutar,COALESCE(aciklama,'')
        FROM hareket WHERE tur='Borç' AND kategori='Satış' ORDER BY id"""):
        sale_id = linked_beton_sale_id(row[4])
        if sale_id is None:
            legacy.add(row[1])
        else:
            linked.setdefault(sale_id, []).append(row)
    return linked, legacy


def audit_beton_cari_amounts(db, cari_id, movement_index=None):
    """Read-only reconciliation: distinguish absent, mismatched and ambiguous links.

    A sale with a linked zero-amount movement is NOT a missing sale.
    Never infer that an unrelated manual debit belongs to a sale.
    """
    sales = db.execute("SELECT id,tarih,toplam FROM beton_satis WHERE cari_id=? ORDER BY tarih,id", (cari_id,)).fetchall()
    linked, legacy = index_beton_movements(db) if movement_index is None else movement_index
    missing, mismatched, ambiguous = [], [], []
    for sale_id, date, amount in sales:
        matches = linked.get(sale_id, ())
        if len(matches) == 1:
            m = matches[0]
            if m[1] != cari_id or m[2] != date or abs(safe_float(m[3])-safe_float(amount)) > .009:
                mismatched.append((sale_id, date, safe_float(amount), m[0], safe_float(m[3]), m[1]))
        elif len(matches) > 1:
            ambiguous.append((sale_id, date, safe_float(amount), 'Çoklu bağlantı'))
        else:
            if cari_id in legacy:
                ambiguous.append((sale_id, date, safe_float(amount), 'Kimliği belirsiz eski hareket'))
            else:
                missing.append((sale_id, date, safe_float(amount)))
    return missing, mismatched, ambiguous


def find_missing_beton_movements(db, cari_id):
    """Return unlinked sales; avoid creating a duplicate for plausible legacy entries."""
    missing, _, ambiguous = audit_beton_cari_amounts(db, cari_id)
    return missing, [row[:3] for row in ambiguous]


def audit_cari(db, cid, name, movement_index=None):
    missing, wrong, ambiguous = audit_beton_cari_amounts(db, cid, movement_index)
    debt, credit = db.execute("""SELECT COALESCE(SUM(CASE WHEN tur='Borç' THEN tutar ELSE 0 END),0),
        COALESCE(SUM(CASE WHEN tur='Alacak' THEN tutar ELSE 0 END),0)
        FROM hareket WHERE cari_id=?""", (cid,)).fetchone()
    view = db.execute("SELECT toplam_borc,toplam_alacak,bakiye FROM cari_bakiye WHERE cari_id=?", (cid,)).fetchone()
    balance_error = not view or any(abs(safe_float(a)-safe_float(b)) > .009
        for a,b in zip(view or (), (debt,credit,debt-credit)))
    delta = round(sum(x[2] for x in missing)+sum(x[2]-x[4] for x in wrong), 2)
    return cid, name, missing, wrong, ambiguous, balance_error, delta


def audit_all_cari(db):
    """Read-only bulk audit, including closed and credit-balance accounts."""
    movement_index = index_beton_movements(db)
    return [audit_cari(db, cid, name, movement_index)
            for cid, name in db.execute("SELECT id,unvan FROM cari ORDER BY unvan,id")]


def repairable_cari_movements(audit):
    cid, _, _, wrong, _, balance_error, _ = audit
    return [movement for movement in wrong if movement[5] == cid and not balance_error]


def normalize_date(value):
    """Accept Turkish or ISO dates and store them consistently as ISO."""
    value = (value or "").strip()
    if not value:
        return value
    if re.fullmatch(r"[0-9]{8}", value):
        value = format_date_digits(value)
    for fmt in ("%d.%m.%Y", "%d-%m-%Y", "%Y-%m-%d"):
        try:
            return datetime.strptime(value, fmt).strftime("%Y-%m-%d")
        except ValueError:
            pass
    raise ValueError("Tarih GG.AA.YYYY biçiminde olmalıdır (ör. 26.10.2026).")


def format_date_digits(digits):
    return ".".join(part for part in (digits[:2], digits[2:4], digits[4:]) if part)


class DateEntry(ttk.Entry):
    """Add separators as the user types day, month and year."""

    def __init__(self, master, **kwargs):
        super().__init__(master, **kwargs)
        self.bind("<KeyRelease>", self._format_input, add="+")
        self.bind("<<Paste>>", self._format_after_paste, add="+")

    def _format_after_paste(self, _event):
        self.after_idle(self._format_input)

    def _format_input(self, _event=None):
        value = self.get()
        if not re.fullmatch(r"[0-9.]+", value):
            return
        digits = value.replace(".", "")
        if len(digits) > 8:
            return
        formatted = format_date_digits(digits)
        # Keep deliberately entered separators and already valid short dates.
        if value == formatted or re.fullmatch(r"[0-9]{1,2}\.[0-9]{0,2}(?:\.[0-9]{0,4})?", value):
            return
        position = self.index("insert")
        digits_before_cursor = len(value[:position].replace(".", ""))
        self.delete(0, "end")
        self.insert(0, formatted)
        self.icursor(len(format_date_digits(digits[:digits_before_cursor])))


class DateTreeview(ttk.Treeview):
    """Format date columns for display without changing database values."""
    def insert(self, parent, index, iid=None, **kw):
        values = kw.get("values")
        if values is not None:
            cols = list(self.cget("columns"))
            cooked = list(values)
            for i, col in enumerate(cols):
                if i < len(cooked) and col.lower() in ("tarih", "vade"):
                    cooked[i] = display_date(cooked[i])
            kw["values"] = cooked
        return super().insert(parent, index, iid=iid, **kw)

def _restore_desktop_shortcut_after_update(program_dir):
    """Restore the stable desktop shortcut after a successful Windows ZIP update."""
    if os.name != "nt":
        return
    script = os.path.join(program_dir, "MASAUSTU_KISAYOLU_OLUSTUR.vbs")
    if not os.path.isfile(script):
        raise RuntimeError("Masaüstü kısayolunu yeniden oluşturacak dosya pakette bulunamadı.")
    system_root = os.environ.get("SystemRoot", r"C:\Windows")
    wscript = os.path.join(system_root, "System32", "wscript.exe")
    if not os.path.isfile(wscript):
        wscript = "wscript.exe"
    # /silent argümanı başarı mesajını bastırır; kısayol yine oluşturulur.
    subprocess.Popen([wscript, script, "/silent"], cwd=program_dir, close_fds=True,
                     creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))


def supplier_history_rows(records, start="", end="", category="Tümü"):
    """Compute balance across all postings before applying display filters."""
    def day_key(record):
        text = str(record[1] or "")
        try:
            return normalize_date(text[:10])
        except ValueError:
            return text
    balance = Decimal(0)
    result = []
    for rid, day, kind, group, description, method, amount in sorted(records, key=lambda r: (day_key(r), r[0])):
        if kind not in ("Borç", "Alacak"):
            continue
        value = Decimal(str(amount or 0))
        debt, paid = (value, Decimal(0)) if kind == "Borç" else (Decimal(0), value)
        balance += debt - paid
        key = day_key((rid, day))
        if (start and key < start) or (end and key > end):
            continue
        classification = ("Çarşı-Pazar" if group == "Çarşı-Pazar Alışverişi" and kind == "Borç"
                          else "Sanayi" if group == "Sanayi Alışverişi" and kind == "Borç"
                          else "Ödeme / Alacak" if kind == "Alacak" else "Diğer")
        if category != "Tümü" and category != classification:
            continue
        result.append((rid, day, kind, group, description or group or "Açıklama girilmemiş", method, debt, paid, balance))
    return result


class HoytasApp(tk.Tk):
    def __init__(self):
        if os.name == "nt":
            import ctypes

            ctypes.windll.user32.SetProcessDPIAware()
        set_app_identity()
        super().__init__()
        self.title(f"HOYTAŞ Hazır Beton | Finans ve İşletme Yönetimi v{APP_VERSION}")
        set_app_window_icon(self)
        self.geometry(f"{min(1440,self.winfo_screenwidth()-32)}x{min(900,self.winfo_screenheight()-80)}")
        self.minsize(800, 550)
        self.configure(bg="#F3F5F4")
        self.membership_client = None
        endpoint = os.environ.get("HOYTAS_MEMBERSHIP_URL", "").strip()
        if endpoint and ISOLATED_PROFILE_DIR:
            from hybrid_membership_client import MembershipClient
            self.membership_client = MembershipClient(endpoint)
            self.withdraw()
            self._central_login()
        else:
            self._ensure_admin_and_login()
        self.style = ttk.Style(self)
        try: self.style.theme_use("clam")
        except tk.TclError: pass
        # Kurumsal HOYTAŞ arayüzü: sakin gri zemin, koyu yeşil ve kontrollü sarı vurgu.
        self.style.configure("Brand.TLabel", background="#F7FAF1", foreground="#19220E")
        self.style.configure("TFrame", background="#F4F7ED")
        self.style.configure("TLabel", background="#F4F7ED", foreground="#24352C", font=("Segoe UI", 10))
        self.style.configure("TButton", padding=(12, 8), font=("Segoe UI", 9, "bold"),
                             background="#315C16", foreground="#FFFFFF", borderwidth=0, focusthickness=2)
        self.style.map("TButton", background=[("active", "#264810"), ("pressed", "#1F3412"), ("disabled", "#D5DCD7")],
                       foreground=[("disabled", "#7C8780")])
        self.style.configure("TMenubutton", padding=(10, 7), font=("Segoe UI", 9, "bold"))
        self.style.configure("Selected.TMenubutton", background="#DEF2C4", foreground="#1F3412")
        self.style.configure("Selected.TButton", background="#DEF2C4", foreground="#1F3412")
        self.style.configure("TEntry", padding=7, fieldbackground="#FFFFFF", foreground="#24352C", bordercolor="#C9D5CD")
        self.style.configure("TCombobox", padding=7, fieldbackground="#FFFFFF", foreground="#24352C", arrowsize=14)
        self.style.map("TCombobox", fieldbackground=[("readonly", "#FFFFFF")], foreground=[("readonly", "#24352C")])
        self.style.configure("TNotebook", background="#E8EEEA", borderwidth=0, tabmargins=(3, 7, 3, 0))
        self.style.configure("TNotebook.Tab", padding=(7, 8), font=("Segoe UI", 9, "bold"),
                             background="#E5EEDB", foreground="#40564A", borderwidth=0)
        self.style.map("TNotebook.Tab", background=[("selected", "#FFFFFF"), ("active", "#D6EAC5")],
                       foreground=[("selected", "#1D5B39"), ("active", "#1F3028")], padding=[("selected", (7, 8))])
        self.style.configure("Treeview", rowheight=34, font=("Segoe UI", 9), background="#FFFFFF",
                             fieldbackground="#FFFFFF", foreground="#24352C", borderwidth=0)
        self.style.configure("Treeview.Heading", font=("Segoe UI", 9, "bold"),
                             background="#DCE8E0", foreground="#214B35", padding=(9, 11), relief="flat")
        self.style.map("Treeview", background=[("selected", "#DEF2C4")], foreground=[("selected", "#1F3412")])
        self.style.configure("TLabelframe", background="#FFFFFF", bordercolor="#D5E0D8", relief="solid", padding=8)
        self.style.configure("TLabelframe.Label", background="#FFFFFF", foreground="#315C16", font=("Segoe UI", 9, "bold"))
        self.style.configure("TLabelframe", background="#FFFFFF", bordercolor="#D8E0DB", relief="solid")
        self.style.configure("TLabelframe.Label", background="#FFFFFF", foreground="#315B46", font=("Segoe UI", 9, "bold"))
        self.style.configure("Metric.TLabelframe", background="#FFFFFF", bordercolor="#D8E0DB", relief="solid")
        self.style.configure("Metric.TLabel", background="#FFFFFF", foreground="#1F3028", font=("Segoe UI", 18, "bold"))
        self.style.map("CariCard.TNotebook.Tab", background=[("selected", "#DCEBDB")],
                       foreground=[("selected", "#174D30")])
        self.style.configure("Statement.Treeview", rowheight=36, font=("Segoe UI", 10))
        self.style.configure("Statement.Treeview.Heading", background="#174D30", foreground="#FFFFFF",
                             font=("Segoe UI", 10, "bold"), padding=(8,10))
        self.style.map("Statement.Treeview.Heading", background=[("active","#326C40")])
        self.style.configure("Statement.TFrame", background="#F5F8F6")
        self.style.configure("Statement.TLabel", background="#F5F8F6", foreground="#203D30")
        self.style.configure("StatementTitle.TLabel", background="#F5F8F6", foreground="#174D30", font=("Segoe UI",19,"bold"))
        self.style.configure("StatementPDF.TButton", background="#B4232B", foreground="#FFFFFF")
        self.style.map("StatementPDF.TButton", background=[("active","#941C24")])
        self.style.configure("StatementExcel.TButton", background="#217346", foreground="#FFFFFF")
        self.style.map("StatementExcel.TButton", background=[("active","#185637")])
        self.style.configure("CariCard.TNotebook", background="#F5F8F6", borderwidth=1)
        self.style.configure("CariCard.TNotebook.Tab", background="#E8EEE9", foreground="#203D30",
                             font=("Segoe UI",10,"bold"), padding=(12,9))
        self.style.map("CariCard.TNotebook.Tab", background=[("selected","#174D30")],
                       foreground=[("selected","#FFFFFF")])
        self.style.configure("CariSummary.TFrame", background="#E9F0E5")
        self.style.configure("CariSummary.TLabel", background="#E9F0E5", foreground="#174D30")
        from hybrid_window_layout import configure_workspace_styles
        configure_workspace_styles(self.style)
        self._build()
        self._adapt_action_rows(self)
        # Other modules load when opened. Avoid repeating the initial dashboard refresh.
        self._last_selected_tab = self.tabs.select()
        self.tabs.bind("<<NotebookTabChanged>>", self._refresh_on_tab_change, add="+")
        # Klavye kısayolları: sekmeler, cari arama ve kayıt formları.
        self.bind_all("<Control-f>", self._shortcut_cari_search)
        self.bind_all("<Control-F>", self._shortcut_cari_search)
        self.bind_all("<F5>", self._refresh_from_button)
        self.bind_all("<Control-r>", self._refresh_from_button)
        self.bind_all("<Control-R>", self._refresh_from_button)
        for _i in range(1, 10):
            self.bind_all(f"<Alt-{_i}>", lambda e, i=_i: self._shortcut_tab(i))
        self._refresh_selected_module()
        if self.membership_client is not None:
            self.deiconify()
        if os.name == "nt":
            from hybrid_window_layout import fit_work_area
            fit_work_area(self)
        # Sunucu tanımlıysa açılışta sessizce yeni sürüm kontrolü yap.
        self._last_user_activity = time.monotonic()
        for event in ("<KeyPress>", "<ButtonPress>", "<MouseWheel>"):
            self.bind_all(event, self._record_update_activity, add="+")
        self.after(1800, self.check_for_updates_silent)

    def _adapt_action_rows(self, root):
        """Wrap button-only packed toolbars without altering their commands."""
        # Reserve all fixed-height controls before allocating remaining space to tables.
        packed = root.pack_slaves()
        first = next((w for w in packed if w.pack_info()["expand"] and
                      w.pack_info()["fill"] == "both"), None)
        if first is not None:
            for widget in reversed(packed[packed.index(first) + 1:]):
                info = widget.pack_info()
                if not info["expand"] and info["side"] in ("top", "bottom"):
                    widget.pack_configure(side="bottom", before=first)
        for frame in root.winfo_children():
            if isinstance(frame, ttk.Frame):
                children = frame.winfo_children()
                if len(children) >= 2 and all(isinstance(w, (ttk.Button, ttk.Menubutton)) and
                                              w.winfo_manager() == "pack" for w in children):
                    for button in children:
                        button.pack_forget()

                    def arrange(event=None, bar=frame, buttons=tuple(children)):
                        width = bar.winfo_width()
                        if width <= 1:
                            return
                        row_height = max(button.winfo_reqheight() for button in buttons) + 4
                        x = y = 0
                        for button in buttons:
                            need = button.winfo_reqwidth() + 6
                            if x and x + need > width:
                                x = 0
                                y += row_height
                            button.place(x=x + 3, y=y + 2)
                            x += need
                        height = y + row_height
                        if int(bar.cget("height")) != height:
                            bar.configure(height=height)

                    frame.configure(height=max(w.winfo_reqheight() for w in children) + 4)
                    frame.bind("<Configure>", arrange, add="+")
                    frame.after_idle(arrange)
                else:
                    self._adapt_action_rows(frame)
            elif isinstance(frame, ttk.Notebook):
                self._adapt_action_rows(frame)

    def _refresh_on_tab_change(self, event=None):
        """Açılan modülü güncel veritabanı kayıtlarıyla doldur."""
        selected = self.tabs.select()
        if selected == self._last_selected_tab:
            return
        self._last_selected_tab = selected
        pending = getattr(self, "_tab_refresh_job", None)
        if pending is not None:
            self.after_cancel(pending)
        self._tab_refresh_job = self.after(180, self._run_tab_refresh)

    def destroy(self):
        pending = getattr(self, "_tab_refresh_job", None)
        if pending is not None:
            self.after_cancel(pending)
            self._tab_refresh_job = None
        super().destroy()

    def _run_tab_refresh(self):
        self._tab_refresh_job = None
        if getattr(self, "_refreshing_tab_change", False):
            return
        self._refreshing_tab_change = True
        try:
            self._refresh_selected_module()
        except Exception as exc:
            messagebox.showerror("Senkronizasyon yapılamadı", f"Sekmeler yenilenirken hata oluştu:\n{exc}", parent=self)
        finally:
            self._refreshing_tab_change = False

    def _refresh_from_button(self, event=None):
        """Tüm modüllerin tablolarını ve özetlerini veritabanından yeniden yükle."""
        try:
            self.refresh_all()
            if hasattr(self, "notice_var"):
                self.notice_var.set("Ekranlar güncellendi.")
            else:
                # Küçük bilgi penceresi açmadan, pencere başlığını kısa süreli değiştirmeden sessiz yenile.
                pass
        except Exception as exc:
            messagebox.showerror("Yenileme yapılamadı", f"Ekranlar yenilenirken hata oluştu:\n{exc}", parent=self)
        return "break"

    def _shortcut_cari_search(self, event=None):
        if hasattr(self, "cari_search"):
            try:
                self._open_module(self.cari_tab)
                self.cari_search_entry.focus_set()
                self.cari_search_entry.selection_range(0, "end")
                return "break"
            except tk.TclError:
                pass

    def _shortcut_tab(self, number):
        if hasattr(self, "tabs") and number <= len(self.tabs.tabs()):
            self._open_module(self.tabs.tabs()[number - 1])
            return "break"

    def _hash_password(self, password, salt):
        return hashlib.pbkdf2_hmac("sha256", password.encode("utf-8"), salt.encode("utf-8"), 180000).hex()

    def _central_login(self):
        global APP_CURRENT_USER
        from hybrid_desktop_membership import sign_in

        from pathlib import Path
        from hybrid_enrollment import install_baseline
        from hybrid_identity import replica_slot
        from hybrid_start_live import readonly

        database = Path(DB_PATH)
        setup_admin = False
        if database.is_file():
            with readonly(database) as db:
                setup_admin = replica_slot(db) == 1
        def prepare(account):
            from hybrid_http_relay import HTTPRelay

            if not database.is_file():
                legacy = database.parent.parent / "hoytas.db"
                session = account["session"]
                relay = HTTPRelay(self.membership_client.url, session)
                install_baseline(database, legacy, self.membership_client, session, connect, relay)
            with connect() as db:
                if replica_slot(db) is None:
                    raise RuntimeError("Canlı profil kimliği bulunamadı.")

        from hybrid_offline_login import OfflineLogin

        offline = OfflineLogin(database, self.membership_client.url) if os.name == "nt" else None
        account = sign_in(self, self.membership_client, setup_admin=setup_admin, prepare=prepare, offline=offline)
        if account is None:
            self.destroy()
            raise SystemExit
        self.membership_session = account["session"]
        self.membership_offline = self.membership_session is None
        role = "Yönetici" if account["role"] == "admin" else "Kullanıcı"
        self.current_user = {"username": account["username"], "role": role}
        APP_CURRENT_USER = account["username"]

    def _ensure_admin_and_login(self):
        from login_memory import LoginFields

        with connect() as c:
            count = c.execute("SELECT COUNT(*) FROM kullanici").fetchone()[0]
        if count == 0:
            while True:
                win = tk.Toplevel(self); win.title("HOYTAŞ Hazır Beton - İlk Kurulum"); win.transient(self); win.grab_set(); win.resizable(False, False)
                frm = ttk.Frame(win, padding=22); frm.pack()
                brand = ttk.Label(frm, text="Yönetici Hesabı", font=("Segoe UI", 15, "bold"))
                set_brand_logo(brand, compound="top")
                brand.grid(row=0, column=0, columnspan=2, pady=(0, 12))
                ttk.Label(frm,text="Kullanıcı adı").grid(row=1,column=0,sticky="w",pady=5); user=ttk.Entry(frm,width=28); user.insert(0,"admin"); user.grid(row=1,column=1,pady=5)
                ttk.Label(frm,text="Yeni şifre (en az 8 karakter)").grid(row=2,column=0,sticky="w",pady=5); pw=ttk.Entry(frm,width=28,show="*"); pw.grid(row=2,column=1,pady=5)
                ttk.Label(frm,text="Şifreyi tekrar yazın").grid(row=3,column=0,sticky="w",pady=5); pw2=ttk.Entry(frm,width=28,show="*"); pw2.grid(row=3,column=1,pady=5)
                result={"ok":False}
                def create_user():
                    u=user.get().strip(); a=pw.get(); b=pw2.get()
                    if not u or len(a)<8 or a!=b:
                        messagebox.showerror("Kontrol edin","Kullanıcı adı gerekli; şifre en az 8 karakter olmalı ve iki şifre aynı olmalı.",parent=win); return
                    salt=secrets.token_hex(16)
                    with connect() as c: c.execute("INSERT INTO kullanici(kullanici_adi,parola_hash,salt,rol) VALUES(?,?,?,?)",(u,self._hash_password(a,salt),salt,"Yönetici"))
                    result["ok"]=True; win.destroy()
                ttk.Button(frm,text="Yönetici hesabını oluştur",command=create_user).grid(row=4,column=0,columnspan=2,pady=(14,0))
                self.wait_window(win)
                if not result["ok"]:
                    messagebox.showwarning("Giriş gerekli","Programı kullanmak için yönetici hesabı oluşturulmalı.")
                    self.destroy(); raise SystemExit
                break
        failed_attempts = 0
        locked_until = 0.0
        while True:
            win=tk.Toplevel(self); win.title("HOYTAŞ Hazır Beton - Giriş"); win.transient(self); win.grab_set(); win.resizable(False,False)
            frm=ttk.Frame(win,padding=24); frm.pack()
            brand = ttk.Label(frm, text="HOYTAŞ Hazır Beton", font=("Segoe UI", 22, "bold"))
            set_brand_logo(brand)
            brand.grid(row=0, column=0, columnspan=2, pady=(0, 3))
            ttk.Label(frm,text="Finans Yönetimi - Güvenli Giriş").grid(row=1,column=0,columnspan=2,pady=(0,14))
            ttk.Label(frm,text="Kullanıcı adı").grid(row=2,column=0,sticky="w",pady=5)
            ttk.Label(frm,text="Şifre").grid(row=3,column=0,sticky="w",pady=5)
            fields = LoginFields(frm, 2, "yerel")
            user, pw = fields.username, fields.password
            result={"ok":False}
            def login():
                global APP_CURRENT_USER
                nonlocal failed_attempts, locked_until
                pw.configure(show="*")
                if time.monotonic() < locked_until:
                    messagebox.showwarning("Biraz bekleyin", "Çok fazla başarısız giriş oldu. 30 saniye sonra tekrar deneyin.", parent=win)
                    return
                try:
                    with connect() as c:
                        row=c.execute("SELECT id,kullanici_adi,parola_hash,salt,rol,aktif FROM kullanici WHERE kullanici_adi=?",(user.get().strip(),)).fetchone()
                    if row and hmac.compare_digest(self._hash_password(pw.get(),row[3]),row[2]):
                        if row[5] != 1:
                            status = "Üyeliğiniz yönetici onayı bekliyor." if row[5] == -1 else "Hesabınız devre dışı."
                            messagebox.showwarning("Giriş yapılamadı", status, parent=win)
                            return
                        self.current_user={"id":row[0],"username":row[1],"role":row[4]}
                        APP_CURRENT_USER = row[1]
                        fields.save(row[1], pw.get(), fields.remember.get())
                        result["ok"]=True
                        win.destroy()
                    else:
                        failed_attempts += 1
                        if failed_attempts == 5:
                            failed_attempts = 0
                            locked_until = time.monotonic() + 30
                        messagebox.showerror("Giriş başarısız","Kullanıcı adı veya şifre yanlış.",parent=win)
                except Exception:
                    detail = traceback.format_exc()
                    try:
                        with open(os.path.join(USER_DATA_DIR, "program_hatalari.log"), "a", encoding="utf-8") as log:
                            log.write("\n--- GIRIS ISLEMI HATASI ---\n" + detail + "\n")
                    except OSError:
                        pass
                    messagebox.showerror("Giriş sırasında hata", "Giriş işlemi tamamlanamadı. Verileriniz silinmedi.\nAyrıntı: " + str(detail.splitlines()[-1] if detail.splitlines() else "Bilinmeyen hata"), parent=win)
            ttk.Button(frm,text="Giriş Yap",command=login).grid(row=5,column=0,columnspan=2,pady=(14,0))
            links=ttk.Frame(frm); links.grid(row=6,column=0,columnspan=2,pady=(8,0))
            ttk.Button(links,text="Yeni Üye Ol",command=self.signup_dialog).pack(side="left",padx=4)
            ttk.Button(links,text="Şifremi Unuttum",command=self.forgot_password_dialog).pack(side="left",padx=4)
            pw.bind("<Return>",lambda e:login()); user.focus_set(); self.wait_window(win)
            if result["ok"]: break
            messagebox.showwarning("Giriş gerekli","Giriş yapmadan program açılamaz."); self.destroy(); raise SystemExit

    def signup_dialog(self):
        d=self.prompt("HOYTAŞ Üyelik Oluştur",[("user","Kullanıcı adı","entry",None),("password","Şifre (en az 12 karakter)","secret",None),("recovery","Kurtarma kelimesi (en az 12 karakter)","secret",None)])
        if not d: return
        if not d["user"].strip() or len(d["password"])<12 or len(d["recovery"].strip())<12:
            return messagebox.showerror("Eksik bilgi","Kullanıcı adı, en az 12 karakter şifre ve en az 12 karakter kurtarma bilgisi gerekli.")
        salt=secrets.token_hex(16); rs=secrets.token_hex(16)
        try:
            with connect() as c: c.execute("INSERT INTO kullanici(kullanici_adi,parola_hash,salt,rol,kurtarma_hash,kurtarma_salt,aktif) VALUES(?,?,?,?,?,?,-1)",(d["user"].strip(),self._hash_password(d["password"],salt),salt,"Kullanıcı",self._hash_password(d["recovery"].strip().casefold(),rs),rs))
        except sqlite3.IntegrityError: return messagebox.showerror("Kullanıcı mevcut","Bu kullanıcı adı zaten kayıtlı.")
        messagebox.showinfo("Üyelik oluşturuldu","Üyelik isteği kaydedildi. Yönetici onayından sonra giriş yapabilirsiniz.")

    def forgot_password_dialog(self):
        d=self.prompt("Şifre Kurtarma",[("user","Kullanıcı adı","entry",None),("recovery","Kurtarma kelimesi","entry",None),("password","Yeni şifre (en az 8 karakter)","entry",None)])
        if not d:return
        with connect() as c: row=c.execute("SELECT id,kurtarma_hash,kurtarma_salt FROM kullanici WHERE kullanici_adi=? AND aktif=1",(d["user"].strip(),)).fetchone()
        if not row or not row[1] or not hmac.compare_digest(self._hash_password(d["recovery"].strip().casefold(),row[2]),row[1]):
            return messagebox.showerror("Kurtarma başarısız","Kullanıcı adı veya kurtarma kelimesi yanlış. Kurtarma bilgisi tanımlı değilse yöneticiye başvurun.")
        if len(d["password"])<8:return messagebox.showerror("Geçersiz şifre","Yeni şifre en az 8 karakter olmalı.")
        salt=secrets.token_hex(16)
        with connect() as c:c.execute("UPDATE kullanici SET parola_hash=?,salt=? WHERE id=?",(self._hash_password(d["password"],salt),salt,row[0]))
        messagebox.showinfo("Şifre yenilendi","Yeni şifreniz kaydedildi. Giriş yapabilirsiniz.")

    def change_password_dialog(self):
        d=self.prompt("Şifre Değiştir",[("old","Mevcut şifre","entry",None),("new","Yeni şifre (en az 8 karakter)","entry",None),("recovery","Kurtarma kelimesi (isteğe bağlı)","entry",None)])
        if not d:return
        with connect() as c: row=c.execute("SELECT parola_hash,salt FROM kullanici WHERE id=?",(self.current_user["id"],)).fetchone()
        if not hmac.compare_digest(self._hash_password(d["old"],row[1]),row[0]):return messagebox.showerror("Hata","Mevcut şifre yanlış.")
        if len(d["new"])<8:return messagebox.showerror("Hata","Yeni şifre en az 8 karakter olmalı.")
        salt=secrets.token_hex(16)
        with connect() as c:
            if d["recovery"].strip():
                rs=secrets.token_hex(16); c.execute("UPDATE kullanici SET parola_hash=?,salt=?,kurtarma_hash=?,kurtarma_salt=? WHERE id=?",(self._hash_password(d["new"],salt),salt,self._hash_password(d["recovery"].strip().casefold(),rs),rs,self.current_user["id"]))
            else:c.execute("UPDATE kullanici SET parola_hash=?,salt=? WHERE id=?",(self._hash_password(d["new"],salt),salt,self.current_user["id"]))
        messagebox.showinfo("Başarılı","Şifreniz değiştirildi."+(" Kurtarma kelimesi de güncellendi." if d["recovery"].strip() else ""))

    def _build_santiye(self):
        # Şantiye yönetimi ayrı ana sekme değildir; Beton Satış içinden açılır.
        if getattr(self, "santiye_window", None) is not None and self.santiye_window.winfo_exists():
            self.santiye_window.lift()
            self.refresh_santiye_tree()
            return
        self.santiye_window = workspace_window(self)
        self.santiye_window.title("HOYTAŞ | Şantiye Kayıtları")
        self.santiye_window.geometry("900x440")
        self.santiye_window.transient(self)
        bar = ttk.Frame(self.santiye_window, padding=12); bar.pack(fill="x")
        ttk.Label(bar, text="Şantiye Kayıtları", font=("Segoe UI", 16, "bold")).pack(side="left")
        ttk.Button(bar, text="+ Yeni Şantiye Ekle", command=self.add_santiye).pack(side="right")
        self.santiye_tree = self._tree(self.santiye_window, ("id","ad","adres","yetkili","telefon","notlar"),
            ("ID","Şantiye Adı","Adres","Yetkili","Telefon","Notlar"),(50,190,250,140,120,180))
        row=ttk.Frame(self.santiye_window); row.pack(fill="x",padx=12,pady=8)
        ttk.Button(row,text="Seçili Şantiyeyi Düzenle",command=lambda:self.edit_selected(self.santiye_tree,"santiye")).pack(side="left")
        ttk.Button(row, text="Seçili Şantiyeyi Sil", command=lambda:self.delete_selected(self.santiye_tree,"santiye")).pack(side="right")
        self.refresh_santiye_tree()

    def refresh_santiye_tree(self):
        if not hasattr(self, "santiye_tree"):
            return
        try:
            if not self.santiye_tree.winfo_exists(): return
            with connect() as c:
                rows=c.execute("SELECT id,ad,COALESCE(adres,''),COALESCE(yetkili,''),COALESCE(telefon,''),COALESCE(notlar,'') FROM santiye ORDER BY ad").fetchall()
            self.fill_tree(self.santiye_tree, rows)
        except tk.TclError:
            pass

    def _build_gelen_faturalar(self):
        bar=ttk.Frame(self.gelen_fatura_tab); bar.pack(fill="x")
        ttk.Label(bar,text="Gelen Alış Faturaları",font=("Segoe UI",16,"bold")).pack(side="left")
        ttk.Button(bar,text="+ Gelen Fatura Gir",command=self.add_gelen_fatura).pack(side="right")
        ttk.Label(self.gelen_fatura_tab,text="Tedarikçi faturalarını, vadesini ve kısmi/tam ödemelerini takip edin. Bu kayıt resmi e-belge portalına gönderim yapmaz.",foreground="#7a4b00",wraplength=1100).pack(anchor="w",pady=(7,8))
        self.gelen_fatura_tree=self._tree(self.gelen_fatura_tab,("id","tarih","vade","cari","belge","ara","kdv","toplam","odenen","kalan","durum","aciklama"),("ID","Fatura Tarihi","Vade","Tedarikçi","Fatura No","Ara Toplam","KDV","Genel Toplam","Ödenen","Kalan","Durum","Açıklama"),(42,95,95,180,120,105,85,115,105,105,100,250))
        row=ttk.Frame(self.gelen_fatura_tab); row.pack(fill="x",pady=8)
        ttk.Button(row,text="Seçili Faturaya Ödeme Gir",command=lambda: self._offer_payment_receipt("invoice", self.odeme_gelen_fatura())).pack(side="left")
        ttk.Button(row, text="Ödeme Makbuzları", command=self._invoice_payment_receipts).pack(side="left", padx=6)
        ttk.Button(row,text="Seçili Faturayı Düzenle",command=self.edit_gelen_fatura).pack(side="left",padx=8)
        ttk.Button(row,text="Seçili Faturayı Sil",command=lambda:self.delete_selected(self.gelen_fatura_tree,"gelen_fatura")).pack(side="right")

    def add_gelen_fatura(self, cari_context=None):
        with connect() as c: cariler=c.execute("SELECT id,unvan FROM cari WHERE tur IN ('Tedarikçi','Diğer') OR tur='Müşteri' ORDER BY unvan").fetchall()
        if not cariler: return messagebox.showinfo("Tedarikçi gerekli","Önce Cari Hesaplar bölümünden tedarikçi ekleyin.",parent=self)
        names=[f"{i} - {n}" for i,n in cariler]
        d=self._prompt_for_cari(cari_context, "Gelen Alış Faturası",[("tarih","Fatura tarihi (GG.AA.YYYY)","entry",None),("vade","Ödeme vadesi (GG.AA.YYYY)","entry",None),("cari","Tedarikçi","combo",names),("belge","Fatura numarası","entry",None),("aciklama","Açıklama / ürün-hizmet","entry",None),("ara","KDV hariç tutar (TL)","entry",None),("kdv","KDV oranı (%)","combo",["0","1","10","20"])])
        if not d:return
        try:
            tarih=d["tarih"] or date.today().isoformat(); datetime.strptime(tarih,"%Y-%m-%d")
            vade=d["vade"].strip() or None
            if vade: datetime.strptime(vade,"%Y-%m-%d")
            if not d["belge"].strip(): raise ValueError("Fatura numarası zorunludur.")
            ara=parse_amount(d["ara"]); oran=parse_amount(d["kdv"])
            if ara<0 or oran<0 or oran>100: raise ValueError("Tutar veya KDV oranı geçersiz.")
            cid=int(d["cari"].split(" - ",1)[0]); kdv=round(ara*oran/100,2); toplam=round(ara+kdv,2)
            with connect() as c:
                dup=c.execute("SELECT 1 FROM gelen_fatura WHERE cari_id=? AND belge_no=?",(cid,d["belge"].strip())).fetchone()
                if dup: raise ValueError("Bu tedarikçi ve fatura numarası zaten kayıtlı.")
                c.insert_shared("INSERT INTO gelen_fatura(tarih,vade,cari_id,belge_no,aciklama,ara_toplam,kdv_oran,kdv_tutar,genel_toplam,odenen,durum) VALUES(?,?,?,?,?,?,?,?,?,0,'Ödenmedi')",(tarih,vade,cid,d["belge"].strip(),d["aciklama"],ara,oran,kdv,toplam))
            self._refresh_selected_module(); messagebox.showinfo("Kaydedildi",f"Gelen fatura kaydedildi.\\nGenel toplam: {toplam:,.2f} TL\\nÖdeme durumu: Ödenmedi",parent=self)
        except Exception as e: messagebox.showerror("Fatura kaydedilemedi",str(e),parent=self)

    def odeme_gelen_fatura(self):
        sel=self.gelen_fatura_tree.selection()
        if not sel:return messagebox.showinfo("Fatura seçin","Önce ödeme yapılacak faturayı seçin.",parent=self)
        rid=int(self.gelen_fatura_tree.item(sel[0],"values")[0])
        with connect() as c: row=c.execute("SELECT cari_id,belge_no,genel_toplam,odenen FROM gelen_fatura WHERE id=?",(rid,)).fetchone()
        if not row:return
        kalan=round(row[2]-row[3],2)
        if kalan<=0:return messagebox.showinfo("Ödendi","Bu fatura tamamen ödenmiş.",parent=self)
        d=self.prompt("Gelen Fatura Ödemesi",[("tarih","Ödeme tarihi (GG.AA.YYYY)","entry",None),("tutar",f"Ödeme tutarı (kalan {kalan:,.2f} TL)","entry",None),("yontem","Ödeme yöntemi","combo",["Banka","Nakit","Çek","Diğer"]),("aciklama","Açıklama","entry",None)])
        if not d:return
        try:
            dt=d["tarih"] or date.today().isoformat(); datetime.strptime(dt,"%Y-%m-%d"); amount=parse_amount(d["tutar"])
            if amount<=0 or amount>kalan: raise ValueError("Ödeme tutarı sıfırdan büyük ve kalan tutardan fazla olmamalı.")
            newpaid=round(row[3]+amount,2); status="Ödendi" if newpaid>=row[2] else "Kısmen Ödendi"; ref=f"Gelen fatura #{rid} ödeme - {row[1]}"
            with connect() as c:
                payment_id = c.insert_shared("INSERT INTO gelen_fatura_odeme(fatura_id,tarih,tutar,yontem,aciklama) VALUES(?,?,?,?,?)",(rid,dt,amount,d["yontem"],d["aciklama"])).lastrowid
                c.execute("UPDATE gelen_fatura SET odenen=?,durum=? WHERE id=?",(newpaid,status,rid))
                c.insert_shared("INSERT INTO hareket(tarih,cari_id,tur,kategori,aciklama,tutar,odeme_yontemi) VALUES(?,?,?,?,?,?,?)",(dt,row[0],"Gider","Alış Faturası Ödemesi",ref,amount,d["yontem"]))
                if d["yontem"]=="Nakit": c.insert_shared("INSERT INTO nakit_kasa(tarih,yon,kaynak,aciklama,tutar,kullanici) VALUES(?,?,?,?,?,?)",(dt,"Para Çıkışı","Gelen Fatura",ref,amount,getattr(self,"current_user",{}).get("username","")))
                elif d["yontem"]=="Banka": c.insert_shared("INSERT INTO banka_hareket(tarih,banka,hesap,yon,aciklama,tutar) VALUES(?,?,?,?,?,?)",(dt,"Banka","", "Para Çıkışı",ref,amount))
            self._refresh_selected_module(); messagebox.showinfo("Ödeme kaydedildi",f"Ödeme: {amount:,.2f} TL\\nKalan: {round(kalan-amount,2):,.2f} TL\\nDurum: {status}",parent=self)
            return payment_id
        except Exception as e:messagebox.showerror("Ödeme kaydedilemedi",str(e),parent=self)

    def edit_gelen_fatura(self):
        sel=self.gelen_fatura_tree.selection()
        if not sel:return messagebox.showinfo("Fatura seçin","Düzenlemek için fatura seçin.",parent=self)
        rid=int(self.gelen_fatura_tree.item(sel[0],"values")[0])
        with connect() as c: old=c.execute("SELECT tarih,vade,cari_id,belge_no,aciklama,ara_toplam,kdv_oran,odenen FROM gelen_fatura WHERE id=?",(rid,)).fetchone(); cariler=c.execute("SELECT id,unvan FROM cari ORDER BY unvan").fetchall()
        if not old:return
        if old[7]>0:return messagebox.showwarning("Düzenleme kısıtlı","Ödemesi bulunan faturanın tutar/tedarikçi bilgisi değiştirilemez. Önce ödeme kayıtlarını kontrol edin.",parent=self)
        names=[f"{i} - {n}" for i,n in cariler]; init={"tarih":old[0],"vade":old[1] or "","cari":next((n for n in names if n.startswith(f"{old[2]} - ")),""),"belge":old[3],"aciklama":old[4] or "","ara":str(old[5]),"kdv":str(old[6])}
        d=self.prompt("Gelen Faturayı Düzenle",[("tarih","Fatura tarihi","entry",None),("vade","Vade (boş olabilir)","entry",None),("cari","Tedarikçi","combo",names),("belge","Fatura numarası","entry",None),("aciklama","Açıklama","entry",None),("ara","KDV hariç tutar","entry",None),("kdv","KDV oranı (%)","combo",["0","1","10","20"])],init)
        if not d:return
        try:
            datetime.strptime(d["tarih"],"%Y-%m-%d"); vade=d["vade"].strip() or None
            if vade:datetime.strptime(vade,"%Y-%m-%d")
            ara=parse_amount(d["ara"]); oran=parse_amount(d["kdv"]); kdv=round(ara*oran/100,2); total=round(ara+kdv,2); cid=int(d["cari"].split(" - ",1)[0])
            with connect() as c:c.execute("UPDATE gelen_fatura SET tarih=?,vade=?,cari_id=?,belge_no=?,aciklama=?,ara_toplam=?,kdv_oran=?,kdv_tutar=?,genel_toplam=?,durum='Ödenmedi' WHERE id=?",(d["tarih"],vade,cid,d["belge"],d["aciklama"],ara,oran,kdv,total,rid))
            self._refresh_selected_module()
        except Exception as e:messagebox.showerror("Düzenleme başarısız",str(e),parent=self)

    def _build_fatura(self):
        bar=ttk.Frame(self.fatura_tab); bar.pack(fill="x")
        ttk.Label(bar,text="Satış Faturaları ve EDM Arşivi",font=("Segoe UI",16,"bold")).pack(side="left")
        ttk.Button(bar,text="Yeni Fatura Taslağı",command=self.add_fatura).pack(side="right")
        ttk.Button(bar,text="EDM PDF Yükle",command=self.import_edm_invoice).pack(side="right", padx=6)
        ttk.Button(bar, text="Fatura Türleri ve Mevzuat", command=self.show_invoice_tax_options).pack(side="right", padx=6)
        ttk.Label(self.fatura_tab, text="Taslak ve EDM arşiv belgeleri cari karta bağlıdır. EDM arşivi cari borcu değiştirmez.",
                  foreground="#7a4b00", wraplength=900).pack(anchor="w", pady=(8, 0))
        row = ttk.Frame(self.fatura_tab)
        row.pack(fill="x", pady=8)
        self.fatura_tree=self._tree(self.fatura_tab,("id","tarih","cari","belge","miktar","ara","kdv","toplam","tevkifat","net","odenen","kalan","durum","aciklama"),("ID","Tarih","Cari","Belge No","m³","Ara Toplam TL","KDV TL","Genel Toplam TL","Tevkifat TL","Net TL","Tahsil TL","Kalan TL","Durum","Açıklama"),(45,100,200,120,70,120,100,120,110,110,110,110,125,250))
        ttk.Button(row, text="Cari Kontrolü",
                   command=lambda: self.selected_invoice_document(self.fatura_tree, review=True)).pack(side="left", padx=(0, 8))
        ttk.Button(row, text="Fatura PDF", command=lambda: self.selected_invoice_document(self.fatura_tree)).pack(side="left", padx=(0, 8))
        ttk.Button(row, text="Belge Bilgileri", command=lambda: self.selected_invoice_document(self.fatura_tree, edit=True)).pack(side="left", padx=(0, 8))
        ttk.Button(row, text="Taslağı Düzenle", command=lambda: self.edit_selected(self.fatura_tree, "fatura")).pack(side="left", padx=(0, 8))
        ttk.Button(row, text="Tahsilat Al", command=self.tahsilat_fatura).pack(side="left")
        ttk.Button(row, text="Taslağı Sil", command=lambda: self.delete_selected(self.fatura_tree, "fatura")).pack(side="right")

    def _build(self):
        header = tk.Frame(self, bg="#174D30")
        header.pack(fill="x")
        logo = ttk.Label(header, text="HOYTAŞ", style="Brand.TLabel")
        set_brand_logo(logo, max_size=42)
        logo.pack(side="left", padx=(20, 14), pady=6)
        tk.Label(header, text="HOYTAŞ | Finans ve İşletme", bg="#174D30", fg="#FFFFFF",
                 font=("Segoe UI", 13, "bold")).pack(side="left", pady=8)
        who = getattr(self, "current_user", {})
        user_text = f"KULLANICI  {who.get('username', '—')}   |   {who.get('role', '')}"
        tk.Label(header, text=user_text, bg="#174D30", fg="#FFFFFF",
                 font=("Segoe UI", 9)).pack(side="right", padx=24)
        tk.Frame(self, bg="#56BA00", height=3).pack(fill="x")
        self.style.layout("Workspace.TNotebook.Tab", [])
        body = ttk.Frame(self)
        body.pack(fill="both", expand=True)
        self.workspace_body = body
        self.sidebar = tk.Frame(body, bg="#183C29", width=max(216,int(self.winfo_fpixels("2.25i"))))
        self.sidebar.pack(side="left", fill="y")
        self.sidebar.pack_propagate(False)
        self.workspace = ttk.Frame(body)
        self.workspace.pack(side="left", fill="both", expand=True)
        self.tabs = ttk.Notebook(self.workspace, style="Workspace.TNotebook")
        self.tabs.pack(fill="both", expand=True, padx=10, pady=(0, 6))
        self.dashboard = ttk.Frame(self.tabs, padding=18)
        self.cari_tab = ttk.Frame(self.tabs, padding=12)
        self.borc_takip_tab = ttk.Frame(self.tabs, padding=12)
        self.alisveris_cari_tab = ttk.Frame(self.tabs, padding=12)
        self.hareket_tab = ttk.Frame(self.tabs, padding=12)
        self.cek_tab = ttk.Frame(self.tabs, padding=12)
        self.stok_tab = ttk.Frame(self.tabs, padding=12)
        self.personel_tab = ttk.Frame(self.tabs, padding=12)
        self.beton_tab = ttk.Frame(self.tabs, padding=12)
        self.mastarci_tab = ttk.Frame(self.tabs, padding=12)
        self.fatura_tab = ttk.Frame(self.tabs, padding=12)
        self.gelen_fatura_tab = ttk.Frame(self.tabs, padding=12)
        self.kasa_tab = ttk.Frame(self.tabs, padding=12)
        self.stok_hareket_tab = ttk.Frame(self.tabs, padding=12)
        self.maas_tab = ttk.Frame(self.tabs, padding=12)
        self.banka_tab = ttk.Frame(self.tabs, padding=12)
        self.cari_card_page = ttk.Frame(self.tabs)
        self.debt_report_tab = ttk.Frame(self.tabs, padding=12)
        # Keep tab indices stable for the existing keyboard shortcuts.
        modules = {
            self.dashboard: "Genel Bakış", self.cari_tab: "Cari Hesaplar",
            self.borc_takip_tab: "Borç Takip", self.alisveris_cari_tab: "Tedarikçi Cari",
            self.hareket_tab: "Gelir / Gider", self.cek_tab: "Çek İşlemleri",
            self.stok_tab: "Stok / Depo", self.personel_tab: "Personel",
            self.beton_tab: "Beton Satışları", self.mastarci_tab: "Mastarcı Hesabı",
            self.fatura_tab: "Satış Faturaları", self.gelen_fatura_tab: "Alış Faturaları",
            self.kasa_tab: "Nakit Kasa", self.stok_hareket_tab: "Stok Hareketleri",
            self.maas_tab: "Maaş Ödemeleri", self.banka_tab: "Banka İşlemleri",
            self.cari_card_page: "Cari Hesap Ekstresi",
            self.debt_report_tab: "Güncel Borç Dökümü",
        }
        for frame, title in modules.items():
            self.tabs.add(frame, text=title)
            if frame != self.dashboard:
                self.tabs.hide(frame)
        nav = ttk.Frame(self.workspace)
        nav.pack(fill="x", before=self.tabs, padx=10, pady=(8, 0))
        self.style.configure("Navigation.TButton", padding=(8, 4))
        self.style.configure("Selected.Navigation.TButton", background="#DEF2C4", foreground="#1F3412")
        self.style.configure("Navigation.TMenubutton", padding=(8, 4), arrowsize=9)
        self.style.configure("Selected.Navigation.TMenubutton", background="#DEF2C4", foreground="#1F3412")
        overview = ttk.Button(nav, text="Ana Sayfa", style="Navigation.TButton",
                              command=lambda: self._open_module(self.dashboard))
        self.module_navigation = nav
        nav_items = [overview]
        nav_groups = {str(self.dashboard): overview}
        for label, frames in (
            ("Cari", (self.cari_tab, self.borc_takip_tab, self.debt_report_tab, self.alisveris_cari_tab, self.cari_card_page)),
            ("Beton", (self.beton_tab, self.mastarci_tab)),
            ("Çekler", (self.cek_tab,)),
            ("Kasa ve Banka", (self.kasa_tab, self.banka_tab, self.hareket_tab)),
            ("Faturalar", (self.fatura_tab, self.gelen_fatura_tab)),
            ("Personel", (self.personel_tab, self.maas_tab)),
            ("Diğer", (self.stok_tab, self.stok_hareket_tab)),
        ):
            button = self._action_menu(nav, label, [
                (modules[frame], self._sidebar_open_statement if frame is self.cari_card_page else
                 lambda page=frame: self._open_module(page)) for frame in frames
            ])
            button.configure(direction="below", style="Navigation.TMenubutton", width=0,
                             takefocus=True)
            nav_items.append(button)
            nav_groups.update((str(frame), button) for frame in frames)

        nav_groups[str(self.cari_card_page)] = nav_groups[str(self.cari_tab)]
        nav.configure(height=overview.winfo_reqheight() + 4)
        nav.bind("<Configure>", lambda _event: self._layout_module_navigation(nav, nav_items))

        self.module_strip = ttk.Frame(self.workspace)
        self.module_strip.pack(fill="x", before=self.tabs, padx=10, pady=(8, 0))
        self.module_controls = {}
        for frame, title in modules.items():
            tab = ttk.Frame(self.module_strip)
            select = ttk.Button(tab, text=title, style="Workspace.TButton",
                                command=lambda page=frame: self._open_module(page))
            select.grid(row=0, column=0, sticky="ns")
            close = None
            if frame != self.dashboard:
                close = ttk.Button(tab, text="×", width=1, style="Close.Workspace.TButton",
                                   command=lambda page=frame: self._close_module(page=page))
                close.grid(row=0, column=1, sticky="ns")
            self.module_controls[str(frame)] = (tab, select, close)
        self.style.configure("Workspace.TButton", padding=(8, 5), background="#E5EEDB", foreground="#263519")
        self.style.configure("Current.Workspace.TButton", padding=(8, 5), background="#315C16", foreground="#FFFFFF")
        self.style.map("Workspace.TButton", background=[("active", "#D6EAC5")])
        self.style.map("Current.Workspace.TButton", background=[("active", "#264810")])
        self.style.configure("Close.Workspace.TButton", font=("Segoe UI", 10, "bold"),
                             padding=(5, 0), background="#E5EEDB", foreground="#263519")
        self.style.configure("Current.Close.Workspace.TButton", font=("Segoe UI", 10, "bold"),
                             padding=(5, 0), background="#315C16", foreground="#FFFFFF")
        self.style.map("Close.Workspace.TButton", background=[("active", "#D6EAC5")])
        self.style.map("Current.Close.Workspace.TButton", background=[("active", "#264810")])
        self.module_strip.bind("<Configure>", self._layout_workspace_tabs)
        self.bind("<Control-w>", self._close_module, add="+")

        def highlight_module(_event=None):
            current_group = nav_groups.get(self.tabs.select())
            self._layout_workspace_tabs()
            for button in set(nav_groups.values()):
                prefix = "Selected." if button is current_group else ""
                button.configure(style=f"{prefix}Navigation.{button.winfo_class()}")
            if hasattr(self, "_sidebar_buttons"):
                self._highlight_sidebar()

        self.tabs.bind("<<NotebookTabChanged>>", highlight_module, add="+")
        highlight_module()
        self._build_dashboard()
        self._build_cari()
        self._build_borc_takip()
        self._build_debt_report()
        self._build_alisveris_cari()
        self._build_hareket()
        self._build_cek()
        self._build_stok()
        self._build_personel()
        self._build_beton()
        self._build_mastarci()
        self._build_fatura()
        self._build_gelen_faturalar()
        self._build_kasa()
        self._build_extra_tabs()
        from hybrid_window_layout import style_module_header, style_actions
        for page in modules:
            style_actions(page)
            if page is not self.dashboard:
                style_module_header(page)
        bottom = ttk.Frame(self.workspace, padding=(18, 4, 18, 12))
        bottom.pack(side="bottom",fill="x",before=self.tabs)
        ttk.Button(bottom, text="Yenile (F5)", command=self._refresh_from_button).pack(side="left", padx=(0, 6))
        other = nav_groups[str(self.stok_tab)]
        other_menu = other.nametowidget(other.cget("menu"))
        reports = tk.Menu(other_menu, tearoff=False)
        for label, action in (
            ("Güncel Borç Dökümü", lambda: self._open_module(self.debt_report_tab)),
            ("PDF Raporları", self.pdf_menu),
            ("Excel Raporu", self.export_excel),
            ("CSV Dışa Aktar", self.export_csv),
        ):
            reports.add_command(label=label, command=action)
        other_menu.add_separator()
        other_menu.add_cascade(label="Raporlar", menu=reports)
        settings = [
            ("Şimdi Yedekle", self.backup),
            ("Veritabanı Kontrolü", self.database_health_check),
            ("Veritabanı Konumu", self.show_db_path),
            ("Güncellemeleri Denetle", self.check_for_updates),
            ("Güncelleme URL Ayarları", self.configure_update_url),
            ("ZIP ile Güncelle", self.install_update_package),
        ]
        if self.membership_client is None:
            settings.append(("Şifre Değiştir", self.change_password_dialog))
        if getattr(self, "current_user", {}).get("role") == "Yönetici":
            settings.extend([("Kullanıcı Yönetimi", self.manage_users),
                             ("İşlem Geçmişi", self.show_audit_log)])
        system_menu = tk.Menu(other_menu, tearoff=False)
        for label, action in settings:
            system_menu.add_command(label=label, command=action)
        other_menu.add_cascade(label="Sistem", menu=system_menu)
        self._build_sidebar(modules, reports, system_menu)
        self.workspace_body.bind("<Configure>", self._responsive_navigation, add="+")
        self.after_idle(self._responsive_navigation)

    def _build_sidebar(self, modules, reports, system_menu):
        """Full-height navigation using the same real pages and actions as the compact menu."""
        bg, panel, active = "#183C29", "#214B35", "#326C40"
        self._sidebar_buttons = {}
        self._sidebar_groups = {}
        self._sidebar_group_for_page = {}
        self._sidebar_expanded = None
        self._sidebar_colors = (bg, panel, active)
        title = tk.Label(self.sidebar, text="HOYTAŞ", fg="#FFFFFF", bg=bg,
                         font=("Segoe UI", 15, "bold"), anchor="w")
        set_brand_logo(title,max_size=36,compound="left")
        title.pack(fill="x", padx=15, pady=(12, 0))
        tk.Label(self.sidebar, text="Hazır Beton · Finans", fg="#DCEBDD", bg=bg,
                 font=("Segoe UI", 9), anchor="w").pack(fill="x", padx=15, pady=(0, 12))
        footer = tk.Frame(self.sidebar, bg=bg)
        footer.pack(side="bottom", fill="x", padx=10, pady=8)
        tk.Label(footer, text=f"v{APP_VERSION}", fg="#DCEBDD", bg=bg,
                 font=("Segoe UI", 9, "bold"), anchor="w").pack(fill="x", padx=4)
        wrap = tk.Frame(self.sidebar, bg=bg)
        wrap.pack(fill="both", expand=True)
        canvas = tk.Canvas(wrap, bg=bg, highlightthickness=0, borderwidth=0)
        scroll = ttk.Scrollbar(wrap, orient="vertical", command=canvas.yview)
        scroll.pack(side="right", fill="y")
        canvas.pack(side="left", fill="both", expand=True)
        canvas.configure(yscrollcommand=scroll.set)
        navigation = tk.Frame(canvas, bg=bg)
        body_id = canvas.create_window((0, 0), window=navigation, anchor="nw")
        navigation.bind("<Configure>", lambda _e:canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.bind("<Configure>", lambda event:canvas.itemconfigure(body_id,width=event.width))
        def wheel(event):
            canvas.yview_scroll(-1 if event.delta > 0 else 1,"units")
        canvas.bind("<MouseWheel>", wheel)
        navigation.bind("<MouseWheel>", wheel)
        def nav_button(parent, label, command, *, sub=False):
            button = tk.Button(parent,text=label,command=command,bg=panel if sub else bg,
                fg="#F8FBF8",activebackground=active,activeforeground="#FFFFFF",
                font=("Segoe UI", 9 if sub else 10, "normal" if sub else "bold"),
                anchor="w",padx=20 if sub else 12,pady=6,relief="flat",
                highlightthickness=0,borderwidth=0,cursor="hand2")
            button.pack(fill="x",padx=5,pady=1)
            button.bind("<MouseWheel>", wheel)
            return button
        self._sidebar_buttons[str(self.dashboard)] = nav_button(navigation,"Ana Sayfa",lambda:self._open_module(self.dashboard))
        groups = (
            ("Cari Hesaplar", ((self.cari_tab,"Cari Hesaplar"),(self.cari_card_page,"Cari Hesap Ekstresi"),
                              (self.borc_takip_tab,"Borçları Kalan Cariler"),(self.debt_report_tab,"Güncel Borç Dökümü"),
                              (self.alisveris_cari_tab,"Tedarikçi Cari"))),
            ("Beton Satışları", ((self.beton_tab,"Beton Satışları"),(self.mastarci_tab,"Mastarcı Hesabı"))),
            ("Faturalar", ((self.fatura_tab,"Satış Faturaları"),(self.gelen_fatura_tab,"Alış Faturaları"))),
            ("Çekler", ((self.cek_tab,"Çek İşlemleri"),)),
            ("Kasa / Banka", ((self.kasa_tab,"Nakit Kasa"),(self.banka_tab,"Banka İşlemleri"),(self.hareket_tab,"Gelir / Gider"))),
            ("Personel", ((self.personel_tab,"Personel"),(self.maas_tab,"Maaş ve Avans"))),
            ("Stok / Depo", ((self.stok_tab,"Stok / Depo"),(self.stok_hareket_tab,"Stok Hareketleri"))),
        )
        for group, pages in groups:
            holder = tk.Frame(navigation,bg=bg)
            holder.pack(fill="x")
            heading = nav_button(holder,group+"  ▸",lambda key=group:self._toggle_sidebar_group(key))
            children = tk.Frame(holder,bg=panel)
            self._sidebar_groups[group]=(heading,children)
            for page,label in pages:
                # The customer statement requires an existing selected cari; never open an empty card.
                action = self._sidebar_open_statement if page is self.cari_card_page else lambda p=page:self._open_module(p)
                self._sidebar_buttons[str(page)] = nav_button(children,label,action,sub=True)
                self._sidebar_group_for_page[str(page)] = group
        def post_menu(menu, button):
            try:
                menu.tk_popup(button.winfo_rootx()+button.winfo_width(),button.winfo_rooty())
            finally:
                menu.grab_release()
        report_button = nav_button(navigation,"Raporlar  ▸",lambda:post_menu(reports,report_button))
        settings_button = nav_button(navigation,"Ayarlar / Yönetim  ▸",lambda:post_menu(system_menu,settings_button))
        self._highlight_sidebar()

    def _sidebar_open_statement(self):
        # Only use an explicitly selected row on the currently visible customer list.
        # Otherwise open the statement's own customer chooser, never silently return
        # to the same list or reopen a stale customer from another module.
        if self.tabs.select() == str(self.cari_tab) and self.cari_tree.selection():
            self.show_cari_hareketleri()
        elif self.tabs.select() == str(self.cari_card_page) and getattr(self.cari_card_page, "_customer_id", None) is None:
            self._statement_picker_tree._search_entry.focus_set()
        else:
            self._show_statement_picker()

    def _show_statement_picker(self):
        card = self.cari_card_page
        for child in card.winfo_children():
            child.destroy()
        card._customer_id = None
        top = ttk.Frame(card, padding=(12,12,12,4))
        top.pack(fill="x")
        ttk.Button(top, text="‹ Carilere Dön", command=self._return_from_cari_card).pack(side="right")
        title = ttk.Label(top, text="Cari Hesap Ekstresi", font=("Segoe UI",21,"bold"), foreground="#174D30")
        set_brand_logo(title, max_size=34, compound="left")
        title.pack(anchor="w")
        ttk.Label(top, text="Cari adını yazıp arayın veya listeden seçin. Ekstreyi Aç ile tüm hareketleri ve dökümleri görüntüleyin.",
                  foreground="#315B46", wraplength=760, padding=(0,6)).pack(anchor="w")
        body = ttk.Frame(card, padding=(12,0,12,12))
        body.pack(fill="both", expand=True)
        actions = ttk.Frame(body)
        actions.pack(fill="x", side="top")
        count = ttk.Label(actions, style="CariSummary.TLabel", padding=(8,6))
        count.pack(side="left")
        open_button = ttk.Button(actions, text="Ekstreyi Aç", state="disabled")
        open_button.pack(side="right")
        tree = self._tree(body, ("id","unvan","tur","borc","alacak","bakiye"),
                          ("ID","Cari Adı / Ünvanı","Tür","Toplam Borç (TL)","Ödeme / Mahsup (TL)","Net Bakiye (TL)"),
                          (1,300,100,140,155,145), show_id=False, search_label="Cari Ara:", print_button=False)
        tree.configure(style="Statement.Treeview", selectmode="browse")
        self._statement_picker_tree = tree
        def update_action(_event=None):
            if tree.selection() or len(tree.get_children()) == 1:
                open_button.state(["!disabled"])
            else:
                open_button.state(["disabled"])
        def open_selected(_event=None):
            selected = tree.selection() or tree.get_children()
            if not selected or (not tree.selection() and len(selected) != 1):
                return
            customer_id = int(tree.set(selected[0],"id"))
            with connect() as db:
                row = db.execute("SELECT unvan FROM cari WHERE id=? AND arsivli=0",(customer_id,)).fetchone()
            if row is None:
                self._refresh_statement_picker()
                return messagebox.showinfo("Cari bulunamadı","Cari artık aktif listede değil.", parent=self)
            self.show_cari_hareketleri((customer_id,row[0]))
            return "break"
        def open_row(event):
            row = tree.identify_row(event.y)
            if row:
                tree.selection_set(row)
                return open_selected()
        open_button.configure(command=open_selected)
        tree.bind("<<TreeviewSelect>>", update_action)
        tree.bind("<Double-1>",open_row)
        tree.bind("<Return>",open_selected)
        tree._search_entry.bind("<Return>",open_selected)
        # Read-only chooser: no edit/delete menu on right click.
        tree.bind("<Button-3>",lambda _event:"break")
        tree.bind("<Control-Button-1>",lambda _event:"break")
        def update_count(rows):
            count.configure(text=f"{len(rows)} cari listeleniyor")
            # The search callback runs before rows are redrawn.
            self.after_idle(lambda: update_action() if tree.winfo_exists() else None)
        tree._on_search = update_count
        self._refresh_open_cari_card = self._refresh_statement_picker
        self._refresh_statement_picker()
        self._open_module(card)
        tree._search_entry.focus_set()

    def _refresh_statement_picker(self):
        tree = getattr(self,"_statement_picker_tree",None)
        if tree is None or not tree.winfo_exists():
            return
        with connect() as db:
            rows = db.execute("""SELECT c.id,c.unvan,c.tur,b.toplam_borc,b.toplam_alacak,b.bakiye
                FROM cari c JOIN cari_bakiye b ON b.cari_id=c.id
                WHERE c.arsivli=0 ORDER BY c.unvan COLLATE NOCASE""").fetchall()
        self.fill_tree(tree,[(cid,name,kind,invoice_money(debt or 0),invoice_money(paid or 0),invoice_money(balance or 0))
                             for cid,name,kind,debt,paid,balance in rows])

    def _toggle_sidebar_group(self, group, *, keep=False):
        wanted = group if keep or self._sidebar_expanded != group else None
        for name,(heading,children) in self._sidebar_groups.items():
            if name == wanted:
                children.pack(fill="x",padx=4,pady=(0,4))
            else:
                children.pack_forget()
            heading.configure(text=name+("  ▾" if name==wanted else "  ▸"))
        self._sidebar_expanded = wanted

    def _highlight_sidebar(self):
        selected = self.tabs.select()
        group = self._sidebar_group_for_page.get(selected)
        if group and self._sidebar_expanded != group:
            self._toggle_sidebar_group(group,keep=True)
        bg,panel,active=self._sidebar_colors
        for key,button in self._sidebar_buttons.items():
            color=active if key==selected else (panel if key in self._sidebar_group_for_page else bg)
            button.configure(bg=color)

    def _responsive_navigation(self, event=None):
        """Sidebar on ordinary desktop widths; retain compact top menu for narrow/high-DPI windows."""
        width = self.workspace_body.winfo_width()
        if width <= 1:
            return
        normal = width >= max(1080,self.winfo_fpixels("10i"))
        if getattr(self,"_wide_navigation",None)==normal:
            return
        self._wide_navigation=normal
        if normal:
            self.sidebar.pack(side="left",fill="y",before=self.workspace)
            self.module_navigation.pack_forget()
        else:
            self.sidebar.pack_forget()
            self.module_navigation.pack(fill="x",before=self.module_strip,padx=10,pady=(8,0))

    def _layout_workspace_tabs(self, _event=None):
        width = self.module_strip.winfo_width()
        if width <= 1:
            return
        selected = self.tabs.select()
        x = y = row_height = 0
        for page, (tab, select, close) in self.module_controls.items():
            if self.tabs.tab(page, "state") == "hidden":
                tab.place_forget()
                continue
            style = "Current.Workspace.TButton" if page == selected else "Workspace.TButton"
            select.configure(style=style)
            tab_width = select.winfo_reqwidth()
            tab_height = select.winfo_reqheight()
            if close is not None:
                close.configure(style="Current.Close.Workspace.TButton" if page == selected else "Close.Workspace.TButton")
                tab_width += close.winfo_reqwidth()
                tab_height = max(tab_height, close.winfo_reqheight())
            if x and x + tab_width > width:
                y += row_height + 4
                x = row_height = 0
            tab.place(x=x, y=y, width=tab_width, height=tab_height)
            x += tab_width + 5
            row_height = max(row_height, tab_height)
        height = y + row_height + 4
        if int(self.module_strip.cget("height")) != height:
            self.module_strip.configure(height=height)

    def _open_module(self, page):
        self.tabs.add(page)
        self.tabs.select(page)
        self._layout_workspace_tabs()

    def _close_module(self, _event=None, *, page=None):
        page = str(page) if page is not None else self.tabs.select()
        if page == str(self.cari_card_page) and self.tabs.select() == page:
            self._return_from_cari_card()
        elif page and page != str(self.dashboard):
            self.tabs.hide(page)
            self._layout_workspace_tabs()
        return "break"

    def _layout_module_navigation(self, nav, items):
        width = nav.winfo_width()
        if width <= 1:
            return
        row_height = max(item.winfo_reqheight() for item in items) + 4
        x = y = 0
        for item in items:
            item_width = item.winfo_reqwidth()
            if x and x + item_width > width:
                x = 0
                y += row_height
            item.place(x=width - item_width if item is items[-1] else x,
                       y=y, width=item_width, height=row_height - 4)
            x += item_width + 6
        height = y + row_height
        if int(nav.cget("height")) != height:
            nav.configure(height=height)

    def _action_menu(self, parent, text, actions):
        button = ttk.Menubutton(parent, text=text)
        menu = tk.Menu(button, tearoff=False)
        for label, command in actions:
            menu.add_command(label=label, command=command)
        button.configure(menu=menu)
        return button

    def configure_update_url(self):
        """Otomatik güncelleme manifest URL'sini program içinden düzenle."""
        try:
            os.makedirs(USER_DATA_DIR, exist_ok=True)
            config = {}
            if os.path.isfile(UPDATE_CONFIG_PATH):
                with open(UPDATE_CONFIG_PATH, "r", encoding="utf-8") as f:
                    loaded = json.load(f)
                    if isinstance(loaded, dict):
                        config = loaded
            current_url = str(config.get("manifest_url", "")).strip()
        except (OSError, ValueError):
            config = {}
            current_url = ""

        win = tk.Toplevel(self)
        win.title("HOYTAŞ - Otomatik Güncelleme URL Ayarı")
        win.transient(self)
        win.grab_set()
        win.resizable(False, False)
        frame = ttk.Frame(win, padding=18)
        frame.pack(fill="both", expand=True)
        ttk.Label(frame, text="Yayın sunucusu (manifest) HTTPS adresi", font=("Segoe UI", 10, "bold")).pack(anchor="w")
        ttk.Label(frame, text="Buraya ZIP adresi değil, manifest.json dosyasının doğrudan HTTPS adresi yazılır.", wraplength=540).pack(anchor="w", pady=(5, 10))
        source = "HOYTAŞ Canlı" if ISOLATED_PROFILE_DIR else ("HTTPS manifesti" if current_url or DEFAULT_UPDATE_MANIFEST_URL else "GitHub Releases")
        ttk.Label(frame, text=f"Kanal: {source}   |   Kurulu sürüm: v{APP_VERSION}").pack(anchor="w", pady=(0, 8))
        if ISOLATED_PROFILE_DIR:
            ttk.Label(frame, text=LIVE_UPDATE_MANIFEST_URL, wraplength=540).pack(anchor="w", pady=(0, 8))
            def check_updates():
                win.destroy()
                self.check_for_updates()

            ttk.Button(frame, text="Güncellemeleri Denetle", command=check_updates).pack(anchor="w")
            return
        url_var = tk.StringVar(value=current_url)
        entry = ttk.Entry(frame, textvariable=url_var, width=82)
        entry.pack(fill="x", pady=(0, 12))
        entry.focus_set()
        entry.selection_range(0, "end")
        status = ttk.Label(frame, text="Adres kaydedildiğinde program bu adres üzerinden sürüm kontrolü yapar.", foreground="#52645A", wraplength=540)
        status.pack(anchor="w", pady=(0, 12))

        def save_url():
            url = url_var.get().strip()
            parsed = urllib.parse.urlparse(url)
            if url and (parsed.scheme != "https" or not parsed.netloc):
                messagebox.showwarning("Geçersiz adres", "Manifest adresi https:// ile başlamalı ve geçerli bir alan adı içermelidir.", parent=win)
                return
            config["github_repo"] = str(config.get("github_repo", ""))
            config["manifest_url"] = url
            config["channel"] = str(config.get("channel", "stable"))
            try:
                os.makedirs(USER_DATA_DIR, exist_ok=True)
                fd, temp_path = tempfile.mkstemp(prefix="guncelleme_ayarlari_", suffix=".tmp", dir=USER_DATA_DIR)
                try:
                    with os.fdopen(fd, "w", encoding="utf-8") as f:
                        json.dump(config, f, ensure_ascii=False, indent=2)
                        f.flush()
                        os.fsync(f.fileno())
                    os.replace(temp_path, UPDATE_CONFIG_PATH)
                finally:
                    if os.path.exists(temp_path):
                        os.remove(temp_path)
            except OSError as exc:
                messagebox.showerror("Ayar kaydedilemedi", str(exc), parent=win)
                return
            messagebox.showinfo("HOYTAŞ", "Güncelleme URL adresi kaydedildi.", parent=win)
            win.destroy()

        buttons = ttk.Frame(frame)
        buttons.pack(fill="x")
        ttk.Button(buttons, text="Kaydet", command=save_url).pack(side="right")
        ttk.Button(buttons, text="Vazgeç", command=win.destroy).pack(side="right", padx=(0, 8))
        win.bind("<Return>", lambda _event: save_url())
        win.bind("<Escape>", lambda _event: win.destroy())
        win.update_idletasks()
        win.geometry(f"{max(600, win.winfo_reqwidth())}x{win.winfo_reqheight()}")

    def _update_config(self):
        """Eski GitHub ayarını geriye dönük uyumluluk için oku."""
        if not os.path.isfile(UPDATE_CONFIG_PATH):
            os.makedirs(USER_DATA_DIR, exist_ok=True)
            with open(UPDATE_CONFIG_PATH, "w", encoding="utf-8") as f:
                json.dump({"github_repo": DEFAULT_GITHUB_REPO, "manifest_url": DEFAULT_UPDATE_MANIFEST_URL, "channel": "stable"}, f, ensure_ascii=False, indent=2)
        with open(UPDATE_CONFIG_PATH, "r", encoding="utf-8") as f:
            config = json.load(f)
        repo = str(config.get("github_repo", "")).strip() or DEFAULT_GITHUB_REPO
        if re.fullmatch(r"[A-Za-z0-9_.-]+/[A-Za-z0-9_.-]+", repo):
            return repo
        return None

    def _record_update_activity(self, _event=None):
        self._last_user_activity = time.monotonic()

    def _start_live_auto_update(self):
        if getattr(self, "_auto_update_running", False) or getattr(self, "_update_restart_pending", False):
            return
        from hybrid_auto_update import fetch_live_update
        self._auto_update_running = True
        results = queue.Queue()
        def worker():
            try:
                result = fetch_live_update(live_update_manifest_request(), USER_DATA_DIR, APP_VERSION)
                results.put((result, None))
            except Exception as error:
                results.put((None, error))
        def finish():
            self._auto_update_running = False
            self._auto_update_installing = False
            if not getattr(self, "_update_restart_pending", False):
                self._schedule_daily_update()
        def apply_when_idle(version, path):
            if getattr(self, "_update_restart_pending", False):
                path.unlink(missing_ok=True)
                finish()
                return
            if self.grab_current() is not None or time.monotonic()-self._last_user_activity < 120:
                self._auto_update_installing = False
                self.after(5000, apply_when_idle, version, path)
                return
            # Pause the next sync launch and wait for the current transaction to finish.
            self._auto_update_installing = True
            if getattr(self, "_sync_worker_busy", False):
                self.after(1000, apply_when_idle, version, path)
                return
            try:
                self.install_update_package(package=str(path), source="auto")
            finally:
                path.unlink(missing_ok=True)
                finish()
        def poll():
            try:
                result, error = results.get_nowait()
            except queue.Empty:
                self.after(250, poll)
                return
            if error is not None:
                self._log_update_error(error)
            if result is None:
                finish()
            else:
                apply_when_idle(*result)
        threading.Thread(target=worker, name="HOYTAS-AutoUpdate", daemon=True).start()
        self.after(250, poll)

    def _schedule_daily_update(self):
        from hybrid_auto_update import next_daily_update_delay_ms
        try:
            delay = next_daily_update_delay_ms(USER_DATA_DIR)
        except OSError as error:
            self._log_update_error(error)
            delay = 3600000
        self.after(delay, self.check_for_updates_silent)

    def check_for_updates_silent(self):
        """Check automatically in the live profile; leave legacy installations unchanged."""
        if ISOLATED_PROFILE_DIR and getattr(self, "membership_client", None) is not None:
            from hybrid_auto_update import claim_daily_update
            if getattr(self, "_auto_update_running", False) or getattr(self, "_update_restart_pending", False):
                return
            try:
                due = claim_daily_update(USER_DATA_DIR)
            except OSError as error:
                self._log_update_error(error)
                self.after(3600000, self.check_for_updates_silent)
                return
            if due:
                self._start_live_auto_update()
            else:
                self._schedule_daily_update()
            return
        results = queue.Queue()
        def worker():
            try:
                repo = None
                if ISOLATED_PROFILE_DIR:
                    url = LIVE_UPDATE_MANIFEST_URL
                else:
                    repo = self._update_config()
                    with open(UPDATE_CONFIG_PATH, "r", encoding="utf-8") as f:
                        config = json.load(f)
                    url = str(config.get("manifest_url", "")).strip() or DEFAULT_UPDATE_MANIFEST_URL
                use_manifest = bool(url)
                if url:
                    url = normalize_dropbox_download_url(url)
                    if urllib.parse.urlparse(url).scheme != "https":
                        raise ValueError("Manifest HTTPS olmalıdır.")
                elif repo:
                    url = f"https://api.github.com/repos/{repo}/releases/latest"
                else:
                    results.put(None)
                    return
                req = (live_update_manifest_request() if ISOLATED_PROFILE_DIR else
                       urllib.request.Request(url, headers={"User-Agent": "HOYTAS-Updater/1.0"}))
                with urllib.request.urlopen(req, timeout=10) as response:
                    raw = response.read(2 * 1024 * 1024 + 1)
                if len(raw) > 2 * 1024 * 1024:
                    raise ValueError("Güncelleme bilgisi çok büyük.")
                data = json.loads(raw.decode("utf-8"))
                if ISOLATED_PROFILE_DIR and data.get("channel") != "hoytas-canli":
                    raise RuntimeError("Canlı güncelleme kanalı doğrulanamadı.")
                version = int(data["version"]) if use_manifest else int(re.fullmatch(r"v?(\d+)", str(data["tag_name"])).group(1))
                results.put(version)
            except Exception as exc:
                self._log_update_error(exc)
                results.put(None)
        def poll():
            try:
                version = results.get_nowait()
            except queue.Empty:
                self.after(200, poll)
                return
            if version is not None and version > APP_VERSION:
                messagebox.showinfo("HOYTAŞ güncellemesi", f"Yeni sürüm v{version} mevcut. Güncellemeleri Denetle düğmesinden kurabilirsiniz.", parent=self)
        threading.Thread(target=worker, daemon=True).start()
        self.after(200, poll)

    def _fetch_release_with_retry(self, request):
        """Geçici bağlantı kopmalarında sınırlı yeniden deneme."""
        import time
        last_error = None
        for attempt in range(3):
            try:
                with urllib.request.urlopen(request, timeout=20) as response:
                    return json.loads(response.read(2 * 1024 * 1024).decode("utf-8"))
            except (urllib.error.URLError, ConnectionError, TimeoutError, OSError) as exc:
                last_error = exc
                if attempt < 2:
                    time.sleep(attempt + 1)
        raise last_error

    def _update_status_text(self, source, version):
        return f"Kanal: {source}\nKurulu sürüm: v{APP_VERSION}\nSunucudaki sürüm: v{version}"

    def check_for_updates(self, silent=False):
        """Önce bağımsız HTTPS manifestini, gerekirse eski GitHub kaynağını denetle."""
        try:
            if ISOLATED_PROFILE_DIR:
                self._check_manifest_update(LIVE_UPDATE_MANIFEST_URL, silent=silent)
                return
            repo = self._update_config()
            try:
                with open(UPDATE_CONFIG_PATH, "r", encoding="utf-8") as config_file:
                    config = json.load(config_file)
            except (OSError, ValueError):
                config = {}
            manifest_url = str(config.get("manifest_url", "")).strip() or DEFAULT_UPDATE_MANIFEST_URL
            if manifest_url:
                self._check_manifest_update(manifest_url, silent=silent)
                return
            if not repo:
                if not silent:
                    messagebox.showinfo(
                        "HOYTAŞ otomatik güncelleme",
                        "Güncelleme istemcisi hazır; ancak yayın adresi henüz tanımlanmadı.\n\n"
                        "GitHub kullanmadan da çalışması için güvenli HTTPS manifest adresi tanımlanabilir.\n"
                        f"Ayar dosyası: {UPDATE_CONFIG_PATH}", parent=self)
                return
            api = f"https://api.github.com/repos/{repo}/releases/latest"
            request = urllib.request.Request(api, headers={"Accept": "application/vnd.github+json", "User-Agent": "HOYTAS-Updater/1.0"})
            release = self._fetch_release_with_retry(request)
            tag = str(release.get("tag_name", ""))
            match = re.search(r"(\d+)", tag)
            if not match:
                raise RuntimeError("Yayın etiketinde sürüm numarası bulunamadı.")
            version = int(match.group(1))
            status = self._update_status_text(f"GitHub Releases ({repo})", version)
            if version <= APP_VERSION:
                if not silent:
                    messagebox.showinfo("HOYTAŞ güncelleme durumu", f"{status}\n\nDaha yeni bir sürüm bulunamadı.", parent=self)
                return
            assets = release.get("assets", [])
            package_asset = next((a for a in assets if str(a.get("name", "")).lower().endswith(".zip") and "hoytas" in str(a.get("name", "")).lower()), None)
            if not package_asset:
                raise RuntimeError("Yayında HOYTAŞ ZIP güncelleme paketi bulunamadı.")
            digest = str(package_asset.get("digest") or "")
            if not digest.startswith("sha256:"):
                checksum_asset = next((a for a in assets if str(a.get("name", "")).lower() in ("sha256sums.txt", "hoytas.sha256")), None)
                if checksum_asset:
                    req = urllib.request.Request(checksum_asset["browser_download_url"], headers={"User-Agent": "HOYTAS-Updater/1.0"})
                    with urllib.request.urlopen(req, timeout=15) as response:
                        checksum_text = response.read(65536).decode("utf-8", "replace")
                    for line in checksum_text.splitlines():
                        parts = line.strip().split()
                        if len(parts) >= 2 and parts[-1].lstrip("*") == package_asset.get("name"):
                            digest = "sha256:" + parts[0].lower()
                            break
            if not digest.startswith("sha256:") or not re.fullmatch(r"sha256:[0-9a-fA-F]{64}", digest):
                raise RuntimeError("Yayın paketi SHA-256 doğrulama bilgisi taşımıyor; güvenlik için indirme durduruldu.")
            if not messagebox.askyesno("HOYTAŞ güncellemesi bulundu", f"{status}\n\nŞimdi indirip güvenli şekilde kurayım mı?", parent=self):
                return
            fd, package_path = tempfile.mkstemp(prefix=f"hoytas_v{version}_", suffix=".zip", dir=USER_DATA_DIR)
            os.close(fd)
            try:
                req = urllib.request.Request(package_asset["browser_download_url"], headers={"User-Agent": "HOYTAS-Updater/1.0"})
                hasher = hashlib.sha256()
                total = 0
                with urllib.request.urlopen(req, timeout=60) as response, open(package_path, "wb") as target:
                    while True:
                        chunk = response.read(1024 * 1024)
                        if not chunk:
                            break
                        total += len(chunk)
                        if total > 500 * 1024 * 1024:
                            raise RuntimeError("Güncelleme paketi 500 MB sınırını aşıyor.")
                        hasher.update(chunk)
                        target.write(chunk)
                if hasher.hexdigest().lower() != digest.split(":", 1)[1].lower():
                    raise RuntimeError("İndirilen dosyanın SHA-256 doğrulaması başarısız. Dosya kurulmadı.")
                self.install_update_package(package=package_path, source="internet")
            finally:
                try:
                    os.remove(package_path)
                except OSError:
                    pass
        except urllib.error.URLError as exc:
            if silent:
                self._log_update_error(exc)
            else:
                messagebox.showerror("Güncelleme kontrol edilemedi", f"İnternet veya yayın sunucusu bağlantısı kurulamadı:\n{exc}", parent=self)
        except Exception as exc:
            if silent:
                self._log_update_error(exc)
            else:
                messagebox.showerror("Güncelleme kontrol edilemedi", str(exc), parent=self)

    def _check_manifest_update(self, manifest_url, silent=False):
        """GitHub gerektirmeyen HTTPS JSON manifest kaynağından güvenli güncelleme al."""
        manifest_url = normalize_dropbox_download_url(manifest_url)
        parsed = urllib.parse.urlparse(manifest_url)
        if parsed.scheme != "https" or not parsed.netloc:
            raise RuntimeError("Güncelleme manifest adresi HTTPS olmalıdır.")
        request = (live_update_manifest_request() if manifest_url == LIVE_UPDATE_MANIFEST_URL else
                   urllib.request.Request(manifest_url, headers={"User-Agent": "HOYTAS-Updater/1.0", "Cache-Control": "no-cache"}))
        with urllib.request.urlopen(request, timeout=20) as response:
            manifest_bytes = response.read(256 * 1024 + 1)
        if len(manifest_bytes) > 256 * 1024:
            raise RuntimeError("Güncelleme manifest dosyası izin verilen boyutu aşıyor.")
        manifest = json.loads(manifest_bytes.decode("utf-8"))
        if not isinstance(manifest, dict):
            raise RuntimeError("Güncelleme manifest biçimi geçersiz.")
        if ISOLATED_PROFILE_DIR and manifest.get("channel") != "hoytas-canli":
            raise RuntimeError("Canlı güncelleme kanalı doğrulanamadı.")
        raw_version = manifest.get("version")
        if isinstance(raw_version, bool):
            raise RuntimeError("Manifest sürüm numarası geçersiz.")
        try:
            version = int(raw_version)
        except (TypeError, ValueError):
            raise RuntimeError("Manifest sürüm numarası geçersiz.")
        if version < 1 or version > 9999:
            raise RuntimeError("Manifest sürüm numarası izin verilen aralıkta değil.")
        package_url = normalize_dropbox_download_url(str(manifest.get("package_url", "")).strip())
        if ISOLATED_PROFILE_DIR and not re.fullmatch(
            r"https://github\.com/hoytashazirbeton02-debug/hoytas-finans/archive/[0-9a-f]{40}\.zip", package_url
        ):
            raise RuntimeError("Canlı güncelleme paketi HOYTAŞ yayın deposuna ait olmalıdır.")
        digest = str(manifest.get("sha256", "")).strip().lower()
        package_parsed = urllib.parse.urlparse(package_url)
        # Kaynağın güvenliğini sürüm karşılaştırmasından önce doğrula.
        if package_parsed.scheme != "https" or not package_parsed.netloc or package_parsed.username or package_parsed.password:
            raise RuntimeError("Paket adresi kullanıcı bilgisi içermeyen geçerli bir HTTPS adresi olmalıdır.")
        if not re.fullmatch(r"[0-9a-f]{64}", digest):
            raise RuntimeError("Manifest içinde geçerli SHA-256 bilgisi bulunamadı.")
        channel = "HOYTAŞ ortak kullanım" if ISOLATED_PROFILE_DIR else f"Yerel yayın ({parsed.hostname})"
        status = self._update_status_text(channel, version)
        if version <= APP_VERSION:
            if not silent:
                messagebox.showinfo("HOYTAŞ güncelleme durumu", f"{status}\n\nDaha yeni bir sürüm bulunamadı.", parent=self)
            return
        # Sessiz kontrol yalnızca "güncel" ve ağ hatası bildirimlerini gizler;
        # yeni sürüm bulunduğunda kullanıcı onayı olmadan kurulum başlatılmaz.
        if not messagebox.askyesno("HOYTAŞ güncellemesi bulundu", f"{status}\n\nŞimdi indirip güvenli şekilde kurayım mı?", parent=self):
            return
        os.makedirs(USER_DATA_DIR, exist_ok=True)
        fd, package_path = tempfile.mkstemp(prefix=f"hoytas_v{version}_", suffix=".zip", dir=USER_DATA_DIR)
        os.close(fd)
        try:
            req = urllib.request.Request(package_url, headers={"User-Agent": "HOYTAS-Updater/1.0"})
            hasher = hashlib.sha256()
            total = 0
            with urllib.request.urlopen(req, timeout=60) as response, open(package_path, "wb") as target:
                while True:
                    chunk = response.read(1024 * 1024)
                    if not chunk:
                        break
                    total += len(chunk)
                    if total > 500 * 1024 * 1024:
                        raise RuntimeError("Güncelleme paketi 500 MB sınırını aşıyor.")
                    hasher.update(chunk)
                    target.write(chunk)
            if total == 0:
                raise RuntimeError("Yayın sunucusu boş güncelleme paketi gönderdi.")
            if not hmac.compare_digest(hasher.hexdigest(), digest):
                raise RuntimeError("İndirilen dosyanın SHA-256 doğrulaması başarısız; kurulum iptal edildi.")
            self.install_update_package(package=package_path, source="internet")
        finally:
            try:
                os.remove(package_path)
            except OSError:
                pass

    def _log_update_error(self, exc):
        try:
            os.makedirs(USER_DATA_DIR, exist_ok=True)
            with open(os.path.join(USER_DATA_DIR, "guncelleme.log"), "a", encoding="utf-8") as log:
                log.write(f"{datetime.now().isoformat(timespec='seconds')} | {exc}\n")
        except OSError:
            pass

    def _activate_installed_version(self, destination, version):
        """Doğrulanmış kurulu sürümü veri kaybı olmadan etkinleştir."""
        pointer = os.path.join(USER_DATA_DIR, "aktif_program_yolu.txt")
        pointer_tmp = pointer + ".tmp"
        with open(pointer_tmp, "w", encoding="utf-16") as f:
            f.write(destination)
        os.replace(pointer_tmp, pointer)
        try:
            if not ISOLATED_PROFILE_DIR:
                _restore_desktop_shortcut_after_update(destination)
        except Exception as exc:
            self._log_update_error(exc)
        self._update_restart_pending = True
        self.after_idle(self._restart_after_update, destination, version)

    def _restart_after_update(self, destination, version):
        # A modal form must finish and commit before its window can be closed.
        if self.grab_current() is not None:
            self.after(250, self._restart_after_update, destination, version)
            return
        try:
            python = sys.executable
            creationflags = 0
            if os.name == "nt":
                windowless = os.path.join(os.path.dirname(python), "pythonw.exe")
                if os.path.isfile(windowless):
                    python = windowless
                else:
                    creationflags = subprocess.CREATE_NO_WINDOW
            subprocess.Popen(
                [python, os.path.join(destination, "hoytas.py")],
                cwd=destination, close_fds=True, creationflags=creationflags,
            )
        except OSError as error:
            self._update_restart_pending = False
            self._log_update_error(error)
            messagebox.showwarning(
                "Yeni sürüm kuruldu",
                f"v{version} kuruldu ancak otomatik açılış başarısız oldu.\n"
                "Programı kapatıp HOYTAŞ kısayolundan yeniden açabilirsiniz.",
                parent=self,
            )
            return
        self.destroy()

    def install_update_package(self, package=None, source="manual"):
        """ZIP güncellemesini ayrı sürüm klasörüne güvenli biçimde kur; mevcut sürüme dokunma."""
        if getattr(self, "_update_restart_pending", False):
            return
        if not package:
            package = filedialog.askopenfilename(
                parent=self, title="HOYTAŞ güncelleme ZIP dosyasını seçin",
                filetypes=[("HOYTAŞ güncelleme paketi", "*.zip"), ("Tüm dosyalar", "*.*")]
            )
        if not package:
            return
        try:
            with zipfile.ZipFile(package, "r") as zf:
                bad = zf.testzip()
                if bad:
                    raise RuntimeError(f"ZIP doğrulaması başarısız: {bad}")
                members = zf.infolist()
                if not members or len(members) > 5000:
                    raise RuntimeError("Güncelleme paketi boş veya beklenenden fazla dosya içeriyor.")
                total_uncompressed = 0
                for info in members:
                    name = info.filename.replace("\\", "/")
                    clean_name = name.rstrip("/")
                    parts = clean_name.split("/") if clean_name else []
                    if name.startswith("/") or re.match(r"^[A-Za-z]:", name) or any(part in ("..", "") or ":" in part for part in parts):
                        raise RuntimeError("Güvenlik nedeniyle ZIP içindeki geçersiz dosya yolu reddedildi.")
                    # Unix symlink dosyaları Windows dışında ZIP yol sınırını aşabilir.
                    unix_mode = (info.external_attr >> 16) & 0xFFFF
                    if (unix_mode & 0o170000) == 0o120000:
                        raise RuntimeError("Güvenlik: ZIP içindeki sembolik bağlantı reddedildi.")
                    if ISOLATED_PROFILE_DIR and clean_name.lower().endswith((".db", ".sqlite", ".sqlite3")):
                        raise RuntimeError("Canlı güncelleme paketi veritabanı dosyası içeremez.")
                    if info.file_size > 150 * 1024 * 1024:
                        raise RuntimeError("ZIP içinde izin verilen boyutu aşan dosya var.")
                    total_uncompressed += info.file_size
                    if total_uncompressed > 500 * 1024 * 1024:
                        raise RuntimeError("Güncelleme paketi açıldığında 500 MB sınırını aşıyor.")
                py_candidates = [i.filename for i in members if i.filename.replace("\\", "/").endswith("/hoytas.py") or i.filename == "hoytas.py"]
                if len(py_candidates) != 1:
                    raise RuntimeError("Paketin içinde tek bir ana hoytas.py dosyası bulunamadı.")
                main_member = py_candidates[0].replace("\\", "/")
                prefix = main_member.rsplit("/", 1)[0] if "/" in main_member else ""
                change_files = [i.filename for i in members if re.search(r"DEGISIKLIKLER_v(\d+)\.txt$", i.filename, re.I)]
                versions = [int(re.search(r"_v(\d+)\.txt$", n, re.I).group(1)) for n in change_files]
                if not versions:
                    raise RuntimeError("Paket sürüm numarası bulunamadı (DEGISIKLIKLER_vNN.txt eksik).")
                version = max(versions)
                if version <= APP_VERSION:
                    raise RuntimeError(f"Seçilen paket v{version}. Bu program v{APP_VERSION}; daha yeni bir sürüm seçin.")

                if ISOLATED_PROFILE_DIR:
                    package_root = prefix + "/" if prefix else ""
                    members_by_path = {i.filename.replace("\\", "/") for i in members}
                    if not {package_root + name for name in LIVE_UPDATE_FILES}.issubset(members_by_path):
                        raise RuntimeError("Canlı HOYTAŞ paketi eksik.")
                    try:
                        marker = json.loads(zf.read(package_root + "CANLI_GUNCELLEME.json"))
                    except (KeyError, ValueError) as error:
                        raise RuntimeError("Bu paket canlı HOYTAŞ kanalına ait değil.") from error
                    if marker != {"channel": "hoytas-canli", "version": version}:
                        raise RuntimeError("Canlı HOYTAŞ paket kimliği doğrulanamadı.")

                root = USER_DATA_DIR
                versions_dir = os.path.join(root, "surumler")
                os.makedirs(versions_dir, exist_ok=True)
                destination = os.path.join(versions_dir, f"v{version}")
                if os.path.exists(destination):
                    # Önceki kurulum tamamlanmışsa aynı paketi yeniden açma.
                    existing_main = os.path.join(destination, "hoytas.py")
                    existing_launcher = os.path.join(destination, "Baslat.vbs")
                    if not (os.path.isfile(existing_main) and os.path.isfile(existing_launcher)):
                        raise RuntimeError(
                            f"v{version} klasörü eksik veya yarım kurulmuş görünüyor. "
                            "Kayıpları önlemek için üzerine yazılmadı; klasörü silmeyin."
                        )
                    with open(existing_main, "r", encoding="utf-8") as installed_file:
                        installed_source = installed_file.read(4096)
                    if not re.search(r"^APP_VERSION\s*=\s*" + str(version) + r"\s*$",
                                     installed_source, re.MULTILINE):
                        raise RuntimeError(f"v{version} klasörünün içeriği sürümle uyuşmuyor; üzerine yazılmadı.")
                    self._activate_installed_version(destination, version)
                    return
                temp_dir = tempfile.mkdtemp(prefix=f"hoytas_v{version}_", dir=versions_dir)
                try:
                    zf.extractall(temp_dir)
                    source_dir = os.path.join(temp_dir, prefix) if prefix else temp_dir
                    if not os.path.isfile(os.path.join(source_dir, "hoytas.py")):
                        raise RuntimeError("ZIP açıldı ancak programın ana dosyası bulunamadı.")
                    if not os.path.isfile(os.path.join(source_dir, "Baslat.vbs")):
                        raise RuntimeError("Paketin doğrudan açılış dosyası (Baslat.vbs) eksik.")
                    with open(os.path.join(source_dir, "hoytas.py"), encoding="utf-8") as app_file:
                        if not re.search(r"^APP_VERSION\s*=\s*" + str(version) + r"\s*$",
                                         app_file.read(4096), re.MULTILINE):
                            raise RuntimeError("Paketin uygulama dosyasındaki sürüm numarası uyuşmuyor.")
                    source_db = sqlite3.connect(DB_PATH, timeout=30)
                    try:
                        _verified_sqlite_backup(source_db, f"guncelleme_oncesi_v{version}")
                    finally:
                        source_db.close()
                    os.rename(source_dir, destination)
                finally:
                    shutil.rmtree(temp_dir, ignore_errors=True)

            self._activate_installed_version(destination, version)
        except Exception as exc:
            if source == "auto":
                self._log_update_error(exc)
            else:
                messagebox.showerror("Güncelleme yapılamadı", str(exc), parent=self)

    def _build_dashboard(self):
        ttk.Label(self.dashboard, text="Ana Sayfa  /  Genel Bakış", font=("Segoe UI", 10), foreground="#315B46").pack(anchor="w")
        ttk.Label(self.dashboard, text="Genel Bakış", font=("Segoe UI", 24, "bold"), foreground="#174D30").pack(anchor="w",pady=(1,8))
        actions = ttk.Frame(self.dashboard)
        actions.pack(fill="x", pady=(8, 4))
        for label, command in (
            ("Beton Satışı Gir", self.add_beton),
            ("Toplu Fiyatlandırma", self.open_bulk_pricing),
            ("Tahsilat Gir", self._dashboard_collect_payment),
            ("Cari Bul", self._shortcut_cari_search),
            ("Borç Dökümü", lambda: self._open_module(self.debt_report_tab)),
        ):
            ttk.Button(actions, text=label, command=command).pack(side="left", padx=(0, 6))
        report_actions = [("PDF Raporları", self.pdf_menu), ("Excel Raporu", self.export_excel)]
        if os.name == "nt":
            report_actions.append(("Genel Bakışı Yazdır", self._print_dashboard))
        self._action_menu(actions, "Dökümler", report_actions).pack(side="left")
        self.dashboard_dates = (date.today().replace(day=1).isoformat(),date.today().replace(day=monthrange(date.today().year,date.today().month)[1]).isoformat())
        self.dashboard_period = tk.StringVar(value="Bu Ay")
        filters = ttk.Frame(self.dashboard)
        filters.pack(fill="x", pady=(8, 4))
        self._action_menu(filters, "Gelir / Gider Dönemi", [
            (label, lambda period=label: self._set_dashboard_period(period))
            for label in ("Bugün", "Bu Ay", "Bu Yıl", "Geçen Yıl", "Tarih Aralığı", "Tüm zamanlar")
        ]).pack(side="left")
        ttk.Label(filters, textvariable=self.dashboard_period).pack(side="left", padx=8)
        self.metrics = ttk.Frame(self.dashboard)
        self.metrics.pack(fill="x", pady=4)
        self.metric_labels = {}
        for column in range(3):
            self.metrics.columnconfigure(column, weight=1)
        for index, (key, label) in enumerate([
            ("bugun_m3", "Bugünkü beton"), ("ay_m3", "Bu ay beton"), ("acik_borc", "Müşterilerden alacak"),
            ("cek", "Alınan bekleyen çek"), ("verilen_cek", "Verilen bekleyen çek"), ("stok", "Stok kalemi"),
            ("nakit", "Kasa net hareketi"), ("banka", "Banka net hareketi"), ("nakit_tahsil", "Dönem nakit tahsilat"),
            ("banka_tahsil", "Dönem banka tahsilat"), ("gelir", "Dönem gelir kaydı"), ("gider", "Dönem gider kaydı"),
        ]):
            card = ttk.LabelFrame(self.metrics, text=label, padding=(10,5), style="Metric.TLabelframe")
            card.grid(row=index // 3, column=index % 3, sticky="nsew", padx=(0, 10), pady=3)
            value_colors={"gelir":"#216438","gider":"#9B1C1C","acik_borc":"#8B2020","cek":"#315C80"}
            val = ttk.Label(card, text="—", style="Metric.TLabel", foreground=value_colors.get(key,"#174D30"))
            val.pack(anchor="w",pady=(2,3))
            self.metric_labels[key] = val
        attention = ttk.Frame(self.dashboard)
        attention.pack(fill="x", pady=(10, 4))
        self.dashboard_attention = {}
        for kind in ("Vade Takibi", "Fiyat Bekleyen Beton"):
            button = ttk.Button(attention, text=kind, command=lambda name=kind: self._show_dashboard_attention(name))
            button.pack(side="left", padx=(0, 6))
            self.dashboard_attention[kind] = button
        self.reminder_button=ttk.Button(attention,text="Tahsilat Hatırlatmaları",command=lambda: management.show_reminders(self,sys.modules[__name__]))
        self.reminder_button.pack(side="left",padx=(0,6))
        ttk.Button(attention,text="Aylık Gelir / Gider Grafiği",command=self.show_monthly_management).pack(side="left",padx=(0,6))
        self.debt_alert_label = ttk.Label(self.dashboard, font=("Segoe UI", 10))
        self.debt_alert_label.configure(style="CariSummary.TLabel",padding=(12,8))
        self.debt_alert_label.pack(fill="x", pady=(8, 4))
        self.dashboard.bind("<Configure>", lambda event: self.debt_alert_label.configure(
            wraplength=max(event.width - 36, 1)))

    def show_monthly_management(self):
        management.show_monthly(self,sys.modules[__name__])

    def open_bulk_pricing(self, cari_context=None):
        management.show_pricing(self, sys.modules[__name__], cari_context)

    def _dashboard_collect_payment(self):
        with connect() as db:
            customers = dict(db.execute("SELECT id,unvan FROM cari ORDER BY unvan"))
        if not customers:
            return messagebox.showinfo("Tahsilat", "Önce bir cari hesap ekleyin.", parent=self)
        options = [f"{customer_id} - {name}" for customer_id, name in customers.items()]
        selected = self.prompt("Tahsilat Alınacak Cari", [("cari", "Cari bul", "combo_search", options)])
        if selected is None:
            return
        try:
            with connect() as db:
                customer_id = resolve_customer_id(db, selected["cari"], allowed_types=None)
                customer = db.execute("SELECT id,unvan FROM cari WHERE id=?", (customer_id,)).fetchone()
        except ValueError as exc:
            return messagebox.showwarning("Cari seçin", str(exc), parent=self)
        if customer:
            self._offer_payment_receipt("movement", self.cari_tahsilat(customer))

    def _export_dashboard_debt(self):
        self._open_module(self.borc_takip_tab)
        self.refresh_borc_takip()
        self._export_debt_list()

    def _show_dashboard_attention(self, kind):
        today = date.today()
        with connect() as db:
            records = dashboard_attention_rows(db, today, kind)
        win = workspace_window(self)
        win.title(f"HOYTAŞ | {kind}")
        win.geometry("790x420")
        win.transient(self)
        frame = ttk.Frame(win, padding=12)
        frame.pack(fill="both", expand=True)
        ttk.Label(frame, text=kind, font=("Segoe UI", 15, "bold")).pack(anchor="w")
        if kind == "Fiyat Bekleyen Beton":
            headers = ("Tarih", "Cari", "Şantiye", "Beton", "Miktar")
            rows = [(display_date(day), customer, site, concrete, format_m3(quantity).translate(str.maketrans(",.", ".,")) + " m³")
                    for day, customer, site, concrete, quantity in records]
            target = self.beton_tab
        else:
            headers = ("Bölüm", "Vade", "Cari / Taraf", "Belge No", "Yön", "Tutar (TL)", "Durum")
            rows = [(section, display_date(due), customer, number, direction, invoice_money(amount),
                     "Gecikti" if due < today.isoformat() else "Bugün" if due == today.isoformat() else "Yaklaşıyor")
                    for section, due, customer, number, direction, amount in records]
            target = None
        if target is not None:
            ttk.Button(frame,text="Toplu Fiyatlandırma",command=lambda: (win.destroy(),self.open_bulk_pricing())).pack(anchor="w",pady=4)
            ttk.Button(frame, text="Beton Satışlarını Aç",
                       command=lambda: (self._open_module(target), win.destroy())).pack(anchor="w", pady=4)
        else:
            links = ttk.Frame(frame)
            links.pack(fill="x", pady=4)
            for label, page in (("Çekleri Aç", self.cek_tab), ("Alış Faturalarını Aç", self.gelen_fatura_tab)):
                ttk.Button(links, text=label,
                           command=lambda tab=page: (self._open_module(tab), win.destroy())).pack(side="left", padx=(0, 6))
        cols = tuple(f"c{i}" for i in range(len(headers)))
        tree = self._tree(frame, cols, headers, tuple(150 if i in (1, 2) else 90
                          for i in range(len(cols))), show_id=True, print_button=False)
        for binding in ("<Double-1>", "<Button-3>", "<Control-Button-1>"):
            tree.unbind(binding)
        self.fill_tree(tree, rows)
        if not rows:
            ttk.Label(frame, text="Gösterilecek kayıt yok.").pack(anchor="w", pady=5)

    def _tree(self, parent, columns, headings, widths=None, *, show_id=True, search_label="Listede Ara:", print_button=True, print_title=None):
        is_module = str(parent) in self.tabs.tabs()
        searchbar = ttk.Frame(parent, style="Search.TFrame" if is_module else "TFrame")
        searchbar.pack(fill="x", pady=(8 if is_module else 6, 0))
        ttk.Label(searchbar, text=search_label, style="Search.TLabel" if is_module else "TLabel").pack(side="left")
        search_var = tk.StringVar()
        search_entry = ttk.Entry(searchbar, textvariable=search_var, width=18 if is_module else 32)
        search_entry.pack(side="left", padx=(6, 4), fill="x" if is_module else "none", expand=is_module)
        ttk.Button(searchbar, text="Temizle", command=lambda v=search_var: v.set("")).pack(side="left")
        frame = ttk.Frame(parent, style="TableCard.TFrame" if is_module else "TFrame", padding=1 if is_module else 0)
        frame.pack(fill="both", expand=True, pady=(5 if is_module else 4, 0))
        tree = DateTreeview(frame, columns=columns, show="headings", height=6)
        if not show_id:
            tree.configure(displaycolumns=tuple(col for col in columns if col != "id"))
        numeric = {"borc", "alacak", "bakiye", "tutar", "toplam", "kalan", "odenen",
                   "pompa", "nakliye", "fiyat", "m3", "miktar", "maas", "ara", "kdv", "tevkifat", "net"}
        for i, (col, head) in enumerate(zip(columns, headings)):
            anchor = "e" if col in numeric else "w"
            tree.heading(col, text=head, anchor=anchor)
            tree.column(col, width=(widths[i] if widths else 130), anchor=anchor)
        vs = ttk.Scrollbar(frame, orient="vertical", command=tree.yview)
        hs = ttk.Scrollbar(frame, orient="horizontal", command=tree.xview)
        tree.configure(yscrollcommand=vs.set, xscrollcommand=hs.set)
        tree.grid(row=0, column=0, sticky="nsew")
        vs.grid(row=0, column=1, sticky="ns")
        hs.grid(row=1, column=0, sticky="ew")
        frame.rowconfigure(0, weight=1); frame.columnconfigure(0, weight=1)
        tree.tag_configure("even", background="#FFFFFF")
        tree.tag_configure("odd", background="#F5F8F6")
        tree.tag_configure("debt_unpaid", background="#FCE4E4", foreground="#9B1C1C")
        tree.tag_configure("debt_partial", background="#FFF0D6", foreground="#8A4B08")
        tree.tag_configure("debt_closed", background="#E5F4E8", foreground="#216438")
        tree._search_entry = search_entry
        tree._search_var = search_var
        search_var.trace_add("write", lambda *_args, w=tree: self._apply_tree_search(w))
        tree.bind("<Double-1>", lambda event, w=tree: self._double_click_edit(w))
        # Sağ tık bağlam menüsü; sol tık ve çift tık davranışları korunur.
        tree.bind("<Button-3>", lambda event, w=tree: self._tree_context_menu(event, w))
        tree.bind("<Control-Button-1>", lambda event, w=tree: self._tree_context_menu(event, w))
        is_module = str(parent) in self.tabs.tabs()
        if print_button and (is_module or os.name == "nt"):
            if print_title:
                title = print_title
            elif is_module:
                title = self.tabs.tab(parent, "text").replace("\n", " ")
            else:
                title = parent.winfo_toplevel().title()
            if is_module and parent not in (self.cari_tab, self.beton_tab, self.cek_tab, self.fatura_tab, self.borc_takip_tab):
                pdf_button = ttk.Button(searchbar, text="PDF",
                                        command=lambda: self._print_tree(tree, title, print_dialog=False))
                tree._pdf_button = pdf_button
            if os.name == "nt":
                ttk.Button(searchbar, text="Yazdır", command=lambda: self._print_tree(tree, title)).pack(
                    side="left", padx=(8, 0))
        detail_columns = [col for col, heading in zip(columns, headings)
                          if col in ("aciklama", "notlar") or
                          any(word in str(heading).casefold() for word in ("açıklama", "notlar"))]
        if detail_columns:
            ttk.Button(searchbar, text="Açıklamayı Gör",
                       command=lambda: self._show_full_row_text(tree, detail_columns)).pack(side="left", padx=4)
        return tree

    def _show_full_row_text(self, tree, columns):
        selected = tree.selection()
        if not selected:
            return messagebox.showinfo("Açıklama", "Önce bir kayıt seçin.", parent=tree)
        parent = tree.winfo_toplevel()
        window = tk.Toplevel(parent)
        window.title("Kayıt Açıklaması")
        window.geometry("720x380")
        window.minsize(400, 240)
        window.transient(parent)
        body = ttk.Frame(window, padding=12)
        body.pack(fill="both", expand=True)
        view = tk.Text(body, wrap="word", font=("Segoe UI", 11), padx=10, pady=10)
        scroll = ttk.Scrollbar(body, command=view.yview)
        view.configure(yscrollcommand=scroll.set)
        scroll.pack(side="right", fill="y")
        view.pack(side="left", fill="both", expand=True)
        value = "\n\n".join(f"{tree.heading(col, 'text')}:\n{tree.set(selected[0], col) or '—'}" for col in columns)
        view.insert("1.0", value)
        view.configure(state="disabled")
        buttons = ttk.Frame(window, padding=(12, 6, 12, 6))
        buttons.pack(fill="x", before=body)
        def copy_note():
            window.clipboard_clear()
            window.clipboard_append(value)
        ttk.Button(buttons, text="Kopyala", command=copy_note).pack(side="left")
        ttk.Button(buttons, text="Kapat", command=window.destroy).pack(side="right")
        window.bind("<Escape>", lambda _event: window.destroy())

    def _print_dashboard(self):
        rows = [("Gösterge", "Değer"), ("Gelir / Gider Dönemi", self.dashboard_period.get())]
        rows.extend((label.master.cget("text"), label.cget("text"))
                    for label in self.metric_labels.values())
        self._print_report_rows("Genel Bakış", rows)

    def _print_tree(self, tree, title, *, print_dialog=True):
        items = tree.get_children()
        if not items:
            return messagebox.showinfo("Yazdır", "Bu listede yazdırılacak kayıt yok.", parent=tree)
        columns = tree["columns"]
        visible = tree["displaycolumns"]
        visible = columns if visible == ("#all",) else visible
        indices = [columns.index(column) for column in visible]
        rows = [tuple(tree.heading(column, "text") for column in visible)]
        values = [tree.item(item, "values") for item in items]
        rows.extend(tuple(row[index] for index in indices) for row in values)
        if "m3" in visible and "nakliye" in visible:
            totals = {column: sum(float(str(row[columns.index(column)]).replace(",", "")) for row in values
                                  if row[columns.index(column)] not in ("-", "Yok", ""))
                      for column in ("m3", "nakliye", "toplam")}
            footer = {"tarih": "GENEL TOPLAM", "m3": f"{format_m3(totals['m3'])} m³",
                      "nakliye": f"{totals['nakliye']:,.2f}", "toplam": f"{totals['toplam']:,.2f}"}
            rows.append(tuple(footer.get(column, "") for column in visible))
        self._print_report_rows(title, rows, print_dialog=print_dialog)

    def _print_report_rows(self, title, rows, *, print_dialog=True):
        try:
            self._preview_then_save_pdf(title + " Listesi", rows=rows, print_dialog=print_dialog)
        except (OSError, ValueError, RuntimeError, ImportError) as error:
            messagebox.showerror("Yazdırma açılamadı", str(error), parent=self)

    def _tree_context_menu(self, event, tree):
        """Tablolarda sağ tıkla görüntüle/düzenle/sil işlemlerini aç."""
        row = tree.identify_row(event.y)
        if row:
            tree.selection_set(row)
            tree.focus(row)
        else:
            return "break"
        mapping={getattr(self,n,None):t for n,t in [
            ("cari_tree","cari"),("hareket_tree","hareket"),("cek_tree","cek"),
            ("stok_tree","stok"),("personel_tree","personel"),("beton_tree","beton_satis"),
            ("fatura_tree","fatura"),("kasa_tree","nakit_kasa"),("santiye_tree","santiye"),
            ("stok_hareket_tree","stok_hareket"),("maas_tree","maas_odeme"),("banka_tree","banka_hareket"),
            ("gelen_fatura_tree","gelen_fatura") ]}
        table=mapping.get(tree)
        undo_table = getattr(tree, "_undo_table", None) or table
        menu=tk.Menu(self, tearoff=0)
        if tree is getattr(self,"cari_tree",None):
            menu.add_command(label="Cari hareketlerini görüntüle", command=self.show_cari_hareketleri)
            menu.add_separator()
        if table:
            edit_command = self.edit_gelen_fatura if table == "gelen_fatura" else (lambda:self.edit_selected(tree,table))
            menu.add_command(label="Düzenle", command=edit_command)
            menu.add_command(label="Sil", command=lambda:self.delete_selected(tree,table))
        if undo_table:
            menu.add_command(label="Seçili İşlemi Geri Al", command=lambda:self.undo_selected_operation(tree, undo_table))
        try:
            menu.tk_popup(event.x_root, event.y_root)
        finally:
            menu.grab_release()
        return "break"

    def undo_selected_operation(self, tree, table):
        from operation_undo import UndoUnavailable, reverse_operation, selected_operation

        picked = tree.selection()
        if not picked:
            return
        values = tree.item(picked[0], "values")
        record_id = int(values[0])
        if table == "cari_invoice":
            table = "fatura" if values[1] == "Satış" else "gelen_fatura"
        parent = tree.winfo_toplevel()
        account = self.current_user
        username = account["username"]
        admin = account["role"] == "Yönetici"
        try:
            with connect() as db:
                operation_id = selected_operation(db, table, record_id, username, admin=admin)
            if not self.confirm_undo(parent):
                return
            with connect() as db:
                db.execute("BEGIN IMMEDIATE")
                if selected_operation(db, table, record_id, username, admin=admin) != operation_id:
                    raise UndoUnavailable("Seçilen kayıt onay sırasında değişmiş.")
                reverse_operation(db, operation_id)
        except (UndoUnavailable, sqlite3.Error, ValueError) as error:
            messagebox.showwarning("İşlem geri alınamadı", str(error), parent=parent)
            return
        self._refresh_selected_module()
        refresh = getattr(tree, "_after_undo", None)
        if refresh:
            refresh()
        messagebox.showinfo("İşlem geri alındı", "Seçili işlem ve bağlı kayıtları geri alındı.", parent=parent)

    def confirm_undo(self, parent):
        window = tk.Toplevel(parent)
        window.title("İşlemi geri al")
        window.transient(parent)
        window.resizable(False, False)
        previous_grab = parent.grab_current()
        window.grab_set()
        frame = ttk.Frame(window, padding=16)
        frame.pack()
        ttk.Label(frame, text="Seçili işlem ve aynı işlemde kaydedilen bağlı hareketler geri alınacak.",
                  wraplength=390).pack(pady=(0, 12))
        confirmed = False

        def approve():
            nonlocal confirmed
            confirmed = True
            window.destroy()

        buttons = ttk.Frame(frame)
        buttons.pack(anchor="e")
        ttk.Button(buttons, text="Geri Al", command=approve).pack(side="left", padx=4)
        cancel = ttk.Button(buttons, text="Vazgeç", command=window.destroy)
        cancel.pack(side="left")
        cancel.focus_set()
        window.bind("<Escape>", lambda _: window.destroy())
        parent.wait_window(window)
        if previous_grab is not None and previous_grab.winfo_exists():
            previous_grab.grab_set()
        return confirmed

    def _prompt_for_cari(self, cari_context, title, fields, initial=None):
        if cari_context is not None:
            cari_id, _ = cari_context
            with connect() as db:
                current = db.execute("SELECT unvan, tur FROM cari WHERE id=?", (cari_id,)).fetchone()
            if current is None:
                messagebox.showwarning("Cari bulunamadı", "Bu cari artık kayıtlı değil.", parent=self)
                return None
            if title == "Yeni Beton Satışı" and current[1] not in ("Müşteri", "Diğer"):
                messagebox.showwarning("Cari türü", "Beton satışı için müşteri veya diğer türünde cari seçin.", parent=self)
                return None
            fields = [(key, "Cari", "combo", [f"{cari_id} - {current[0]}"]) if key == "cari"
                      else (key, label, kind, options) for key, label, kind, options in fields]
        return self.prompt(title, fields, initial) if initial else self.prompt(title, fields)

    def _return_from_cari_card(self):
        self._open_module(self.cari_tab)
        self.tabs.hide(self.cari_card_page)
        self._layout_workspace_tabs()
        self.cari_tree.focus_set()

    def show_cari_hareketleri(self, cari_context=None, selected_tab=0):
        """Open the customer card in the main workspace."""
        if cari_context is None:
            sel = self.cari_tree.selection()
            if not sel:
                return messagebox.showinfo("Cari seçin", "Önce bir cari seçin.", parent=self)
            vals = self.cari_tree.item(sel[0], "values")
            cari_context = int(vals[0]), str(vals[2])
        self._render_cari_card(cari_context, selected_tab)
        self._open_module(self.cari_card_page)

    def _render_cari_card(self, cari_context, selected_tab):
        cari_id, unvan = cari_context
        card = self.cari_card_page
        sales_search = ""
        selected_site = "Tüm şantiyeler"
        movement_search, movement_kind = "", "Tüm hareketler"
        movement_period = ("", "")
        if getattr(card, "_customer_id", None) == cari_id and hasattr(card, "_movement_filter"):
            movement_search, movement_kind = (variable.get() for variable in card._movement_filter)
            movement_period = getattr(card, "_movement_period", ("", ""))
        if getattr(card, "_customer_id", None) == cari_id and hasattr(card, "_sales_filter"):
            sales_search, selected_site = (variable.get() for variable in card._sales_filter)
        for child in card.winfo_children():
            child.destroy()
        card._customer_id = cari_id
        top = ttk.Frame(card, padding=(12, 8, 12, 6), style="Statement.TFrame")
        top.pack(fill="x")
        header_actions = ttk.Frame(top, style="Statement.TFrame")
        header_actions.pack(fill="x", pady=(0, 8))
        statement_title = ttk.Label(header_actions, text="Cari Hesap Ekstresi", style="StatementTitle.TLabel")
        set_brand_logo(statement_title, max_size=32, compound="left")
        statement_title.pack(side="left", padx=(0,8))
        header_tools = ttk.Frame(header_actions, style="Statement.TFrame")
        header_tools.pack(side="right")
        def arrange_header(event):
            narrow = event.width < statement_title.winfo_reqwidth() + header_tools.winfo_reqwidth() + 16
            if getattr(header_actions,"_narrow",None)==narrow:
                return
            header_actions._narrow=narrow
            statement_title.pack_forget();header_tools.pack_forget()
            if narrow:
                statement_title.pack(anchor="w",pady=(0,4))
                header_tools.pack(anchor="w")
            else:
                statement_title.pack(side="left",padx=(0,8))
                header_tools.pack(side="right")
        header_actions.bind("<Configure>",arrange_header)
        with connect() as c:
            customer_info = c.execute("SELECT unvan,telefon,tur FROM cari WHERE id=?", (cari_id,)).fetchone() or (unvan,"","")
            open_invoice, unbilled_count, unbilled_amount = customer_invoice_totals(c, cari_id)
            totals=c.execute("SELECT toplam_borc,toplam_alacak FROM cari_bakiye WHERE cari_id=?",(cari_id,)).fetchone() or (0,0)
            moves = c.execute("""
                SELECT h.id, h.tarih, h.tur, h.kategori, COALESCE(h.aciklama, ''),
                       COALESCE(h.odeme_yontemi, ''), h.tutar
                FROM hareket h
                WHERE h.cari_id = ?
                  AND NOT (
                      h.tur = 'Gelir' AND h.kategori = 'Tahsilat'
                      AND COALESCE(h.odeme_yontemi, '') = 'Çek'
                      AND EXISTS (
                          SELECT 1 FROM hareket a
                          WHERE a.cari_id = h.cari_id AND a.tarih = h.tarih
                            AND a.tur = 'Alacak' AND a.kategori = h.kategori
                            AND a.odeme_yontemi = h.odeme_yontemi AND a.tutar = h.tutar
                            AND a.aciklama IS h.aciklama
                      )
                  )
                ORDER BY h.tarih ASC, h.id ASC
            """, (cari_id,)).fetchall()
            sales=c.execute("SELECT b.id,b.tarih,COALESCE(b.beton_cinsi,''),b.miktar_m3,b.birim_fiyat,COALESCE(b.pompa_ucreti,0),b.toplam,COALESCE(b.odeme_durumu,''),COALESCE(b.aciklama,''),COALESCE(s.ad,''),b.mikser_nakliye_ucreti,f.belge_no FROM beton_satis b LEFT JOIN santiye s ON s.id=b.santiye_id LEFT JOIN fatura f ON f.id=b.fatura_id WHERE b.cari_id=? ORDER BY b.tarih ASC,b.id ASC",(cari_id,)).fetchall()
            checks=c.execute("SELECT id,yon,COALESCE(banka,''),COALESCE(cek_no,''),vade,tutar,durum,COALESCE(notlar,'') FROM cek WHERE cari_id=? ORDER BY vade ASC,id ASC",(cari_id,)).fetchall()
        balance=totals[0]-totals[1]
        total_m3 = sum(safe_float(r[3] or 0) for r in sales)
        # Same information hierarchy as the approved proposal: customer identity on
        # the left, four equal summary cards on the right. No fabricated account code.
        hero = ttk.Frame(top, style="Statement.TFrame")
        hero.pack(fill="x")
        hero.columnconfigure(0,weight=34,uniform="statement")
        hero.columnconfigure(1,weight=66,uniform="statement")
        info = tk.Frame(hero,bg="#FFFFFF",highlightbackground="#CEDBD1",highlightthickness=1,padx=12,pady=8)
        info.grid(row=0,column=0,sticky="nsew",padx=(0,6))
        tk.Label(info,text="Cari Bilgileri",bg="#FFFFFF",fg="#174D30",font=("Segoe UI",12,"bold")).pack(anchor="w")
        info_name = tk.Label(info,text=customer_info[0],bg="#FFFFFF",fg="#203D30",font=("Segoe UI",11,"bold"),justify="left",anchor="w",wraplength=280)
        info_name.pack(fill="x",pady=(4,0))
        info.bind("<Configure>",lambda e:info_name.configure(wraplength=max(100,e.width-26)))
        tk.Label(info,text=f"Telefon: {customer_info[1] or '—'}   |   {customer_info[2] or '—'}",bg="#FFFFFF",fg="#435C4D",font=("Segoe UI",9),anchor="w").pack(fill="x",pady=(4,4))
        info_actions = ttk.Frame(info,style="Statement.TFrame")
        info_actions.pack(fill="x")
        ttk.Button(info_actions,text="‹ Carilere Dön",command=self._return_from_cari_card).pack(side="left")
        ttk.Button(info_actions,text="Cari Değiştir",command=self._show_statement_picker).pack(side="left",padx=5)
        summary = tk.Frame(hero,bg="#FFFFFF",highlightthickness=1,highlightbackground="#CEDBD1",padx=6,pady=6)
        summary.grid(row=0,column=1,sticky="nsew")
        with connect() as payment_db:
            payment_details = customer_payment_details(payment_db, cari_id)
            cheque_details = {r[0]: cheque_detail_for_movement(payment_db, cari_id, r[2], r[4], r[5], r[6]) for r in moves}
            last_receipt = payment_db.execute("SELECT MAX(tarih) FROM hareket WHERE cari_id=? AND tur='Alacak' AND kategori IN ('Tahsilat','Satış') AND odeme_yontemi IN ('Nakit','Banka Havalesi / EFT','Banka','Havale','EFT')",(cari_id,)).fetchone()[0]
            invoice_numbers = dict(payment_db.execute("SELECT id,belge_no FROM fatura WHERE cari_id=?", (cari_id,)).fetchall())
        last_activity = max((row[1] for row in (*moves, *sales)), default="")
        metrics = [
            ("Toplam Borç", f"{invoice_money(totals[0])} TL", "#FCEAEA", "#9B1C1C"),
            ("Tahsilat / Mahsup", f"{invoice_money(totals[1])} TL", "#E3F5E9", "#216438"),
            ("Kalan Borç" if balance >= 0 else "Fazla Ödeme", f"{invoice_money(abs(balance))} TL", "#E5EDF9", "#17354A"),
            ("İşlem", str(len(moves)), "#EFF3F0", "#203D30"),
        ]
        for column,(label,value,bg,fg) in enumerate(metrics):
            summary.columnconfigure(column,weight=1,uniform="cari")
            metric=tk.Frame(summary,bg=bg,padx=6,pady=6,highlightbackground="#D8E0DB",highlightthickness=1)
            metric.grid(row=0,column=column,sticky="nsew",padx=3)
            summary.rowconfigure(0,weight=1)
            tk.Label(metric,text=label,bg=bg,fg=fg,font=("Segoe UI",10,"bold")).pack(expand=True,anchor="center")
            amount=tk.Label(metric,text=value,bg=bg,fg=fg,font=("Segoe UI",14,"bold"),justify="center",wraplength=165)
            amount.pack(expand=True,fill="x")
            def fit_amount(e,widget=amount):
                widget.configure(wraplength=max(65,e.width-12),font=("Segoe UI",14 if e.width>=160 else 11,"bold"))
            metric.bind("<Configure>",fit_amount)
        def arrange_hero(e):
            # Use two rows on narrow screens rather than clipping amounts.
            if e.width < 650:
                info.grid_configure(row=0,column=0,columnspan=2,padx=0,pady=(0,4))
                summary.grid_configure(row=1,column=0,columnspan=2)
            else:
                info.grid_configure(row=0,column=0,columnspan=1,padx=(0,6),pady=0)
                summary.grid_configure(row=0,column=1,columnspan=1)
        hero.bind("<Configure>",arrange_hero)
        if sales or last_activity:
            ttk.Label(top,text=f"Toplam beton: {format_m3(total_m3)} m³   |   Son hareket: {display_date(last_activity) if last_activity else '—'}",
                      style="Statement.TLabel",padding=(2,2)).pack(anchor="w")
        payment_labels = customer_payment_lines(payment_details)
        if open_invoice:
            ttk.Label(top, text=(f"Faturalı kalan: {invoice_money(open_invoice / 100)} TL   |   "
                  f"Faturaya bağlanmamış: {unbilled_count} satış · {invoice_money(unbilled_amount / 100)} TL"),
                  style="CariSummary.TLabel", padding=(10, 4)).pack(fill="x", pady=(3, 0))
        nb = ttk.Notebook(card, style="CariCard.TNotebook")
        nb.pack(fill="both", expand=True, padx=12, pady=(0, 6))
        mf = ttk.Frame(nb, padding=6)
        nb.add(mf, text=f"Tüm Hareketler ({len(moves)})")
        movement_actions = ttk.Frame(mf)
        movement_actions.pack(fill="x", pady=(0, 4))
        mt = self._tree(mf, ("id", "tarih", "tur", "kategori", "aciklama", "odeme", "borc", "alacak", "bakiye", "belge", "islem"),
                        ("Fiş No", "Tarih", "Tür", "Kategori", "Açıklama", "Ödeme", "Borç (TL)", "Tahsilat (TL)", "Bakiye (TL)", "Belge No", "İşlem Türü"),
                        (75, 100, 65, 90, 265, 90, 105, 110, 155, 120, 140), show_id=False,
                        print_button=False)
        mt.configure(style="Statement.Treeview",displaycolumns=("tarih","id","islem","belge","aciklama","borc","alacak","bakiye"))
        mt.column("id",width=72,anchor="center",stretch=False)
        mt.column("tarih",width=92,stretch=False)
        mt.column("islem",width=114,minwidth=90)
        mt.column("belge",width=108,minwidth=70)
        mt.column("aciklama",width=355,minwidth=200)
        mt.column("bakiye",width=156,minwidth=125)

        edit_movement = ttk.Button(movement_actions, text="Hareketi Düzenle",
                                   command=lambda: refresh_card(lambda _cari: self.edit_selected(mt, "hareket")))
        mt.bind("<<TreeviewSelect>>", lambda _event:
                edit_movement.pack(side="left") if mt.selection() else edit_movement.pack_forget())
        ttk.Button(movement_actions, text="Tahsilat Al",
                   command=lambda: refresh_card(lambda customer: self._offer_payment_receipt(
                       "movement", self.cari_tahsilat(customer)), 0)).pack(side="left", padx=6)
        receipt_button = ttk.Button(movement_actions, text="Makbuz Al", command=lambda: self._movement_receipt(mt))
        def show_receipt_action(_event=None):
            selected = mt.selection()
            if selected and mt.set(selected[0], "tur") == "Alacak" and mt.set(selected[0], "kategori") in (
                    "Tahsilat", "Tedarikçi Ödemesi"):
                receipt_button.pack(side="left", padx=6)
            else:
                receipt_button.pack_forget()
        mt.bind("<<TreeviewSelect>>", show_receipt_action, add="+")
        movement_output = self._action_menu(movement_actions, "Döküm Al", [
            ("Hesap Ekstresi PDF (Tümü)", lambda: self.export_single_cari_pdf(cari_id)),
            ("Hesap Ekstresi Excel (Tümü)", lambda: self.export_single_cari_excel(cari_id, unvan, preview=True)),
            ("Ayrıntılı Hareket PDF (Tümü)", lambda: self.export_single_cari_pdf(cari_id, "Cari Hareket Dökümü")),
            ("Cari Hesap Ekstresi Yazdır (Tümü)", lambda: self.export_single_cari_pdf(cari_id, print_dialog=True)),
            ("Görünen Listeyi Yazdır", lambda: self._print_tree(mt, f"{unvan} – Cari Hareketleri")),
        ])
        if moves:
            movement_output.pack(side="right")
        bal = Decimal("0")
        sales_by_id = {int(r[0]): (r[2],r[3],r[4],r[5],r[6],r[9],r[8],r[7],r[10]) for r in sales}
        movement_rows = []
        amounts = {}
        sale_documents={int(r[0]):r[11] for r in sales if r[11]}
        cheque_documents={int(r[0]):r[3] for r in checks if r[3]}
        linked_checks={int(r[0]):r for r in checks}
        for r in moves:
            amount = Decimal(str(r[6] or 0))
            debt = amount if r[2] == "Borç" else Decimal("0")
            credit = amount if r[2] == "Alacak" else Decimal("0")
            bal += debt-credit
            sale = sales_by_id.get(linked_beton_sale_id(r[4]))
            description = cari_movement_description(r[2], r[3], r[4], r[5], sale)
            check_marker = re.search(r"\[ÇEK:(\d+)\]",r[4] or "")
            linked_check = linked_checks.get(int(check_marker[1])) if check_marker else None
            if linked_check is not None and r[3]=="Çek":
                _,direction,bank,number,due,_amount,status,notes=linked_check
                detail=[f"{direction} çek",f"Banka: {bank or '—'}",
                        f"Vade: {display_date(due) if due else '—'}",f"Durum: {status or '—'}"]
                if notes:
                    detail.append(f"Not: {notes}")
                description=" · ".join(detail)
            elif cheque_details[r[0]]:
                description += " · " + cheque_details[r[0]]
            amounts[r[0]] = (debt, credit)
            mt._row_tags = getattr(mt, "_row_tags", {})
            mt._row_tags[str(r[0])] = "even" if len(movement_rows) % 2 == 0 else "odd"
            marker = re.search(r"\[ÇEK:(\d+)\]",r[4] or "")
            invoice_marker = re.search(r"\[FATURA:(\d+)\]",r[4] or "")
            document = (cheque_documents.get(int(marker[1])) if marker else None) or (
                invoice_numbers.get(int(invoice_marker[1])) if invoice_marker else None) or sale_documents.get(linked_beton_sale_id(r[4])) or "—"
            operation = ("Beton satışı" if sale is not None and debt else
                         ("Çek girişi" if credit else "Çek çıkışı") if r[3]=="Çek" else
                         "Tahsilat" if credit and r[3]=="Tahsilat" else f"{r[3]} ({r[2]})")
            movement_rows.append((r[0],r[1],r[2],r[3],description,r[5] or "—",
                                  invoice_money(debt) if debt else "—",invoice_money(credit) if credit else "—",
                                  cari_balance_label(bal, short=True),document,operation))
        toolbar = mt._search_entry.master
        mt._search_entry.configure(width=15)
        for control in toolbar.winfo_children():
            if isinstance(control,ttk.Button) and control.cget("text")=="Açıklamayı Gör":
                control.pack_forget()
                ttk.Button(movement_actions,text="Açıklamayı Gör",
                           command=lambda:self._show_full_row_text(mt,("aciklama",))).pack(side="left",padx=4)
            elif isinstance(control,ttk.Label):
                control.configure(text="Ara:")
        filter_value = tk.StringVar(mf, value=movement_kind)
        card._movement_filter = (mt._search_var, filter_value)
        mt._search_var.set(movement_search)
        picker = ttk.Combobox(toolbar, state="readonly", width=14, textvariable=filter_value,
                             values=("Tüm hareketler", "Borç", "Alacak", "Diğer kayıtlar"))
        picker.pack(side="left", padx=(8, 3))
        mt._row_filter = lambda r: (filter_value.get() == "Tüm hareketler" or
            r[2] == filter_value.get() or
            (filter_value.get() == "Diğer kayıtlar" and r[2] not in ("Borç", "Alacak")))
        picker.bind("<<ComboboxSelected>>", lambda _event: self._apply_tree_search(mt))
        dates = ttk.Frame(mf)
        dates.pack(fill="x", before=toolbar, pady=(0, 3))
        start_date = tk.StringVar(mf, value=display_date(movement_period[0]) if movement_period[0] else "")
        end_date = tk.StringVar(mf, value=display_date(movement_period[1]) if movement_period[1] else "")
        card._movement_period = movement_period
        ttk.Label(dates, text="Tarih aralığı:").pack(side="left")
        DateEntry(dates, textvariable=start_date, width=10).pack(side="left", padx=4)
        ttk.Label(dates, text="–").pack(side="left")
        DateEntry(dates, textvariable=end_date, width=10).pack(side="left", padx=4)
        def apply_dates():
            try:
                start = normalize_date(start_date.get()) if start_date.get().strip() else ""
                end = normalize_date(end_date.get()) if end_date.get().strip() else ""
                if start and end and start > end:
                    raise ValueError("Başlangıç bitişten sonra olamaz.")
            except ValueError:
                return messagebox.showerror("Tarih aralığı", "Geçerli GG.AA.YYYY tarihleri girin.", parent=self)
            card._movement_period = (start, end)
            self._apply_tree_search(mt)
        def reset_dates():
            start_date.set(""); end_date.set("")
            apply_dates()
        ttk.Button(dates, text="Uygula", command=apply_dates).pack(side="left", padx=4)
        ttk.Button(dates, text="Tümü", command=reset_dates).pack(side="left")
        def arrange_filters(event, toolbar=toolbar, dates=dates):
            # At wide widths the reference has a single filter line. On smaller
            # displays leave the date controls above the search line.
            visible=[w for w in toolbar.winfo_children() if w.winfo_manager()=="pack"]
            available=event.width
            required=dates.winfo_reqwidth()+sum(w.winfo_reqwidth()+10 for w in visible)+20
            one_line=available>=required
            if getattr(dates,"_one_line",None)==one_line:
                return
            dates._one_line=one_line
            dates.pack_forget()
            if one_line:
                dates.pack(in_=toolbar,side="left",before=visible[0],padx=(0,8))
            else:
                dates.pack(fill="x",before=toolbar,pady=(0,3))
        toolbar.bind("<Configure>",arrange_filters,add="+")
        kind_filter = mt._row_filter
        mt._row_filter = lambda r: kind_filter(r) and (
            not card._movement_period[0] or r[1] >= card._movement_period[0]) and (
            not card._movement_period[1] or r[1] <= card._movement_period[1])
        movement_detail_label = ttk.Label(mf, text="Bir hareket seçerek açıklamanın tamamını görebilirsiniz.",
                           wraplength=900, padding=(8, 5))
        mf.bind("<Configure>", lambda event: movement_detail_label.configure(wraplength=max(250, event.width - 24)), add="+")
        def selected_detail(_event=None):
            ids = mt.selection()
            if not ids:
                movement_detail_label.pack_forget()
                return
            row = mt.item(ids[0], "values")
            movement_detail_label.pack(side="bottom",fill="x",pady=(3,0),before=mt.master)
            movement_detail_label.configure(text=f"Fiş No: {row[0]} | {row[3]} | Belge No: {row[9]} | {row[4]} | Ödeme: {row[5]}")
        mt.bind("<<TreeviewSelect>>", selected_detail, add="+")
        movement_summary = ttk.Label(mf, style="CariSummary.TLabel", font=("Segoe UI",10,"bold"), padding=(8, 6))
        movement_summary.pack(side="bottom", fill="x", pady=(3, 0), before=mt.master)
        def update_movement_summary(rows):
            debit = sum((amounts[r[0]][0] for r in rows), Decimal("0"))
            credit = sum((amounts[r[0]][1] for r in rows), Decimal("0"))
            movement_summary.configure(text=f"Listelenen {len(rows)}/{len(moves)} işlem  |  "
                f"Borç {invoice_money(debit)} TL  |  Ödeme / Mahsup {invoice_money(credit)} TL  |  "
                f"Genel bakiye {cari_balance_label(balance, currency=True)}")
        mt._on_search = update_movement_summary
        self.fill_tree(mt, movement_rows)
        if not moves:
            mt._search_entry.master.pack_forget()
        sf = ttk.Frame(nb, padding=6)
        nb.add(sf, text=f"Beton Satışları ({len(sales)})")
        sales_total = ttk.Label(sf, font=("Segoe UI", 10, "bold"), style="CariSummary.TLabel", padding=(10, 6))
        if sales:
            sales_total.pack(side="bottom", fill="x", pady=(5, 0))
        sales_status = ttk.Label(sf, font=("Segoe UI", 9, "bold"))
        st = self._tree(sf, ("id", "tarih", "santiye", "cinsi", "m3", "fiyat", "pompa", "nakliye", "toplam", "durum", "aciklama"),
                        ("ID", "Tarih", "Şantiye", "Beton", "Miktar (m³)", "Birim Fiyat", "Pompa", "Mikser Nakliye", "Toplam", "Ödeme Durumu", "Açıklama"),
                        (42, 88, 135, 90, 85, 97, 85, 110, 100, 135, 250), show_id=False,
                        search_label="Satışlarda Ara", print_button=False)
        toolbar = st._search_entry.master
        if not sales:
            for widget in toolbar.winfo_children():
                widget.pack_forget()
        sites = ("Tüm şantiyeler", *sorted({r[9] for r in sales if r[9]}))
        site = tk.StringVar(card, value=selected_site if selected_site in sites else sites[0])
        card._sales_filter = (st._search_var, site)
        st._search_var.set(sales_search)
        site_picker = ttk.Combobox(toolbar, textvariable=site, state="readonly", width=15,
                                   values=sites)
        if len(sites) > 1:
            site_picker.pack(side="left", padx=5)
        ttk.Button(toolbar, text="Yeni Beton Satışı",
                   command=lambda: refresh_card(self.add_beton, 1)).pack(side="left", padx=4)

        def visible_sales():
            return [st.item(item, "values") for item in st.get_children()]

        def sales_pdf():
            ids = tuple(int(row[0]) for row in visible_sales())
            self.export_single_cari_pdf(cari_id, "Cari Beton Satış Dökümü", sale_ids=ids)

        sales_output = self._action_menu(toolbar, "Çıktı Al", [
            ("Beton Satışları PDF", sales_pdf),
            ("Beton Satışları Excel", lambda: self.export_concrete_rows_excel(st, unvan)),
            ("Yazdır", lambda: self._print_tree(st, f"{unvan} – Beton Satışları")),
        ])
        st._search_entry.configure(width=13)
        st._row_filter = lambda row: site.get() == "Tüm şantiyeler" or row[2] == site.get()
        def update_sales_summary(rows):
            sales_total.configure(text=(
                f"{len(rows)} satış   |   Toplam {format_m3(sum(float(str(row[4]).replace(',', '')) for row in rows))} m³"
                f"   |   {sum(safe_float(row[8]) for row in rows):,.2f} TL"))
            if rows:
                sales_output.pack(side="right", padx=(4, 0))
            else:
                sales_output.pack_forget()

        st._on_search = update_sales_summary
        site_picker.bind("<<ComboboxSelected>>", lambda _event: self._apply_tree_search(st))
        sales_rows = []
        for r in sales:
            detail = concrete_note(r[8], invoice=r[11], price=r[4])
            sales_rows.append((r[0],r[1],r[9] or "-",r[2],format_m3(r[3]),f"{r[4]:,.2f}",f"{r[5]:,.2f}" if r[5] else "Yok",f"{r[10]:,.2f}" if r[10] else "-",f"{r[6]:,.2f}",r[7],detail))
        self.fill_tree(st, sales_rows)
        cf = ttk.Frame(nb, padding=6)
        nb.add(cf, text=f"Çekler ({len(checks)})")
        ct = self._tree(cf, ("id", "yon", "banka", "no", "vade", "tutar", "durum", "notlar"),
                        ("ID", "Yön", "Banka", "Çek No", "Vade", "Tutar TL", "Durum", "Notlar"),
                        (45, 100, 160, 140, 110, 140, 150, 250), show_id=False)
        self.fill_tree(ct, [(cid, direction, bank, number, due, f"{amount:,.2f}", status, notes)
                            for cid, direction, bank, number, due, amount, status, notes in checks])
        if checks:
            ttk.Button(ct._search_entry.master, text="PDF",
                       command=lambda: self._print_tree(ct, f"{unvan} – Bağlı Çekler",
                                                        print_dialog=False)).pack(side="right")
        with connect() as db:
            invoices = db.execute("""SELECT id, 'Satış', tarih, belge_no, genel_toplam, tahsil_edilecek,
                odenen, tahsil_edilecek-odenen, durum,
                CASE WHEN json_valid(belge_bilgileri) AND json_extract(belge_bilgileri,'$.cari_isleme') IS NOT NULL
                     THEN 'Cariye işlendi · ' || COALESCE(aciklama,'') ELSE aciklama END
                FROM fatura WHERE cari_id=?
                UNION ALL
                SELECT id, 'Alış', tarih, belge_no, genel_toplam, genel_toplam, odenen,
                genel_toplam-odenen, durum, aciklama FROM gelen_fatura WHERE cari_id=?
                ORDER BY 3, 2, 4""", (cari_id, cari_id)).fetchall()
        invoice_frame = ttk.Frame(nb, padding=6)
        nb.add(invoice_frame, text=f"Faturalar ({len(invoices)})")
        ttk.Label(invoice_frame,text=f"Faturalı kalan: {invoice_money(open_invoice / 100)} TL  |  Faturaya bağlanmamış: {unbilled_count} satış · {invoice_money(unbilled_amount / 100)} TL",style="CariSummary.TLabel",padding=6).pack(fill="x",pady=(0,4))
        invoice_actions = ttk.Frame(invoice_frame)
        invoice_actions.pack(fill="x", pady=(0, 6))
        new_invoice_actions = [
            ("Yeni Satış Faturası Taslağı", lambda: refresh_card(self.add_fatura, 3)),
            ("Cariye Yeni Fatura Borcu İşle", lambda: refresh_card(lambda customer: self.add_fatura(customer, post=True), 3)),
            ("Alış Faturası", lambda: refresh_card(self.add_gelen_fatura, 3)),
        ]
        if unbilled_count:
            new_invoice_actions.insert(0, ("Beton Satışını Faturaya Bağla",
                                          lambda: refresh_card(self.match_concrete_invoice, 3)))
        self._action_menu(invoice_actions, "Fatura İşlemleri", new_invoice_actions).pack(side="left", padx=(0, 8))
        invoice_documents = self._action_menu(invoice_actions, "Seçili Satış Faturası", [
            ("Satış Taslağı PDF", lambda: self.selected_invoice_document(invoice_tree)),
            ("Belge Bilgileri", lambda: self.selected_invoice_document(invoice_tree, edit=True)),
            ("Cari Kontrolü", lambda: self.selected_invoice_document(invoice_tree, review=True)),
        ])
        collect_invoice = ttk.Button(invoice_actions, text="Seçili Faturadan Tahsilat Al",
                                     command=lambda: refresh_card(lambda _: self._collect_selected_invoice(invoice_tree), 3))
        invoice_tree = self._tree(invoice_frame,
            ("id", "tur", "tarih", "belge", "toplam", "net", "odenen", "kalan", "durum", "aciklama"),
            ("ID", "Tür", "Tarih", "Belge No", "Fatura Toplamı", "Tahsil Edilecek", "Ödenen", "Kalan", "Durum", "Açıklama"),
            (55, 65, 90, 100, 115, 120, 100, 100, 105, 170), show_id=False)
        self.fill_tree(invoice_tree, [
            (invoice_id, kind, day, number or "", f"{safe_float(total):,.2f}", f"{safe_float(net):,.2f}",
             f"{safe_float(paid):,.2f}", f"{safe_float(remaining):,.2f}", status, detail or "")
            for invoice_id, kind, day, number, total, net, paid, remaining, status, detail in invoices
        ])

        def update_invoice_actions(_event):
            selection = invoice_tree.selection()
            if selection and invoice_tree.set(selection[0], "tur") == "Satış":
                invoice_documents.pack(side="left", padx=(0, 8))
                if (invoice_tree.set(selection[0], "durum") not in ("İptal edildi", EDM_STATUS)
                        and safe_float(invoice_tree.set(selection[0], "kalan")) > 0.005):
                    collect_invoice.pack(side="left")
                    return
            else:
                invoice_documents.pack_forget()
            collect_invoice.pack_forget()

        invoice_tree.bind("<<TreeviewSelect>>", update_invoice_actions)
        if invoices:
            ttk.Button(invoice_actions, text="Fatura Listesi PDF",
                       command=lambda: self._print_tree(invoice_tree, f"{unvan} – Faturalar",
                                                        print_dialog=False)).pack(side="right")
        else:
            invoice_tree._search_entry.master.pack_forget()
        payment_rows = [row for row in movement_rows if row[2] == "Alacak"]
        payment_frame = ttk.Frame(nb,padding=6)
        nb.insert(2,payment_frame,text=f"Tahsilatlar ({len(payment_rows)})")
        pay_actions=ttk.Frame(payment_frame)
        pay_actions.pack(fill="x")
        ttk.Label(payment_frame,text=f"Son nakit / banka tahsilatı: {display_date(last_receipt) if last_receipt else '—'}",style="Statement.TLabel").pack(anchor="w")
        for items in (payment_labels[:3],payment_labels[3:]):
            ttk.Label(payment_frame,text="   |   ".join(f"{label}: {invoice_money(amount / 100)} TL" for label,amount in items),
                      style="CariSummary.TLabel",padding=(8,4)).pack(fill="x",pady=(2,0))
        pt=self._tree(payment_frame,tuple(mt["columns"]),tuple(mt.heading(col,"text") for col in mt["columns"]),
                      (75,100,65,90,265,90,105,110,155,120,140),show_id=False,print_button=False)
        pt.configure(style="Statement.Treeview",displaycolumns=("tarih","id","islem","belge","aciklama","odeme","alacak"))
        self.fill_tree(pt,payment_rows)
        ttk.Button(pay_actions,text="Tahsilat Al",command=lambda:refresh_card(lambda customer:self._offer_payment_receipt("movement",self.cari_tahsilat(customer)),4)).pack(side="left")
        pay_receipt=ttk.Button(pay_actions,text="Makbuz Al",state="disabled",command=lambda:self._movement_receipt(pt))
        pay_receipt.pack(side="left",padx=6)
        def payment_select(_event=None):
            sel=pt.selection()
            pay_receipt.configure(state="normal" if sel and pt.set(sel[0],"kategori") in ("Tahsilat","Tedarikçi Ödemesi") else "disabled")
        pt.bind("<<TreeviewSelect>>",payment_select)
        ttk.Button(pay_actions,text="PDF / Yazdır",command=lambda:self._print_tree(pt,f"{unvan} – Tahsilatlar")).pack(side="right")
        ttk.Label(payment_frame,text=f"Toplam ödeme / mahsup: {invoice_money(totals[1])} TL",style="CariSummary.TLabel",padding=8).pack(side="bottom",fill="x",before=pt.master)
        pages=(mf,sf,cf,invoice_frame,payment_frame)
        nb.select(pages[selected_tab] if 0<=selected_tab<len(pages) else mf)

        def refresh_card(operation=None, tab=None):
            current_tab = tuple(map(str,pages)).index(nb.select()) if tab is None else tab
            if operation is not None:
                operation(cari_context)
            self._render_cari_card(cari_context, current_tab)

        self._refresh_open_cari_card = refresh_card

        for tree, table in ((mt, "hareket"), (st, "beton_satis"), (ct, "cek"), (invoice_tree, "cari_invoice")):
            tree._undo_table = table
            tree._after_undo = refresh_card
            tree.bind("<Button-3>", lambda event, widget=tree: self._tree_context_menu(event, widget))

        def edit_sale(event):
            if self._edit_tree_row(event, st, "beton_satis"):
                refresh_card(tab=1)
                return "break"

        st.bind("<Double-1>", edit_sale)

        self._action_menu(header_tools, "Cari İşlemleri", [
            ("Toplu Fiyatlandırma",lambda: self.open_bulk_pricing(cari_context)),
            ("Tahsilat Takibi / Özel Fiyatlar",lambda: management.edit_tracking(self,sys.modules[__name__],cari_context)),
            ("Mutabakat Belgesi",lambda: management.reconciliation(self,sys.modules[__name__],cari_context)),
            ("WhatsApp için Özet Kopyala",lambda: management.copy_summary(self,sys.modules[__name__],cari_context)),
            ("Çek Girişi",lambda: refresh_card(lambda ctx:self.open_cheque_bordro("Alınan",ctx),2)),
            ("Cari Hareket Ekle",lambda: refresh_card(self.add_hareket,0)),
        ]).pack(side="left",padx=3)
        ttk.Button(header_tools,text="Yenile",command=refresh_card).pack(side="left")
        self._action_menu(header_tools,"Döküm Al",[
            ("Cari Hesap Ekstresi PDF",lambda:self.export_single_cari_pdf(cari_id)),
            ("Diğer Ekstre Türleri",lambda:self.choose_cari_statement_pdf(cari_id)),
            ("Cari Hesap Ekstresi Excel",lambda:self.export_single_cari_excel(cari_id,unvan,preview=True)),
            ("Ayrıntılı Hareket PDF",lambda:self.export_single_cari_pdf(cari_id,"Cari Hareket Dökümü")),
            ("Cari Hesap Ekstresi Yazdır",lambda:self.export_single_cari_pdf(cari_id,print_dialog=True)),
            ("Görünen Hareketleri Yazdır",lambda:self._print_tree(mt,f"{unvan} – Cari Hareketleri")),
        ]).pack(side="left",padx=4)
        ttk.Button(header_tools,text="PDF Al",style="StatementPDF.TButton",command=lambda:self.export_single_cari_pdf(cari_id)).pack(side="left",padx=(0,4))
        ttk.Button(header_tools,text="Excel Al",style="StatementExcel.TButton",command=lambda:self.export_single_cari_excel(cari_id,unvan,preview=True)).pack(side="left")
        ttk.Button(header_tools,text="Yazdır",command=lambda:self.export_single_cari_pdf(cari_id,print_dialog=True)).pack(side="left",padx=(4,0))
        with connect() as audit_db:
            missing_sales, wrong_sales, ambiguous_sales = audit_beton_cari_amounts(audit_db, cari_id)
        if missing_sales or wrong_sales or ambiguous_sales:
            ttk.Button(toolbar, text="Cari Bağlantısını İncele",
                       command=lambda: self.repair_cari_beton_links(cari_id, refreshed=refresh_card)).pack(side="left")
            sales_status.configure(text=f"Cari bağlantısı: {len(missing_sales)} eksik, "
                                   f"{len(wrong_sales)} tutar hatası, {len(ambiguous_sales)} belirsiz.")
            sales_status.pack(side="bottom", anchor="w", before=st.master, pady=(6, 0))

    def repair_cari_beton_links(self, cari_id, *, refreshed):
        """Backed-up, explicit correction of identifiable movements only."""
        with connect() as db:
            missing, mismatched, ambiguous = audit_beton_cari_amounts(db, cari_id)
            if not missing and not mismatched and not ambiguous:
                return messagebox.showinfo("Cari bağlantısı", "Satış bağlantıları ve tutarları uyumlu görünüyor.", parent=self)
            summary = (f"Eksik bağlantı: {len(missing)}\n"
                       f"Yanlış tutarlı/bağlantılı hareket: {len(mismatched)}\n"
                       f"Belirsiz kayıt (otomatik değişmez): {len(ambiguous)}\n\n"
                       f"Eksik borç toplamı: {sum(x[2] for x in missing):,.2f} TL\n"
                       f"Bağlı tutar farkı: {sum(x[2]-x[4] for x in mismatched):,.2f} TL")
            if not missing and not mismatched:
                return messagebox.showwarning("Cari bağlantısı inceleme", summary + "\n\nBelirsiz kayıtlar elle incelenmelidir.", parent=self)
            if not messagebox.askyesno("Cari bağlantısı onarımı", summary +
                    "\n\nÖNEMLİ: Bu işlem cari bakiyesini değiştirebilir."
                    "\nÖnce veritabanı yedeği alınarak yalnızca kesin eşleşen"
                    " kayıtlar düzeltilecek. Onaylıyor musunuz?", parent=self):
                return
            backup = _verified_sqlite_backup(db, "beton_cari_v77_onarim_oncesi")
            db.execute("BEGIN IMMEDIATE")
            try:
                again_missing, again_mismatch, again_ambiguous = audit_beton_cari_amounts(db, cari_id)
                for sale_id, _, _ in again_missing:
                    sync_beton_sale_cari_movement(db, sale_id)
                for sale_id, _, _, _, _, _ in again_mismatch:
                    sync_beton_sale_cari_movement(db, sale_id)
                db.commit()
            except Exception:
                db.rollback()
                raise
        refreshed()
        messagebox.showinfo("Cari bağlantısı", f"{len(again_missing)} eksik, {len(again_mismatch)} hatalı hareket onarıldı.\n"
                            f"Belirsiz kayıt: {len(again_ambiguous)}\nYedek: {backup}", parent=self)

    def _safe_export_name(self, value):
        cleaned = "".join(ch if ch.isalnum() or ch in " -_" else "_" for ch in str(value)).strip()
        return (cleaned[:60] or "Cari")

    def _report_filename(self, report_type, extension, customer=None):
        parts = ["HOYTAS", self._safe_export_name(report_type)]
        if customer:
            parts.append(self._safe_export_name(customer))
        parts.append(datetime.now().strftime("%Y%m%d"))
        return "_".join(parts).replace(" ", "_") + extension

    def _pdf_preview_action(self, report_type, viewer, preview_path):
        """Keep the preview available while the user prints or chooses to save."""
        window = tk.Toplevel(self)
        window.title("PDF Önizleme")
        window.transient(self)
        window.resizable(False, False)
        header=tk.Frame(window,bg="#174D30",padx=18,pady=12)
        header.pack(fill="x")
        tk.Label(header,text="HOYTAŞ  |  PDF Önizleme",bg="#174D30",fg="white",font=("Segoe UI",12,"bold")).pack(anchor="w")
        frame = ttk.Frame(window, padding=18)
        frame.pack(fill="both", expand=True)
        ttk.Label(frame,text=report_type,font=("Segoe UI",14,"bold"),wraplength=450).pack(anchor="w",pady=(0,8))
        ttk.Label(frame,text=f"Önizleme {viewer} ile açıldı. Kontrol ettikten sonra kaydedebilir veya yazdırabilirsiniz.",
                  wraplength=450).pack(anchor="w", pady=(0, 12))
        status = tk.StringVar(window)
        ttk.Label(frame, textvariable=status, wraplength=450).pack(anchor="w")
        buttons = ttk.Frame(frame)
        buttons.pack(fill="x", pady=(8, 0))
        save = False

        def choose_save():
            nonlocal save
            save = True
            window.destroy()

        def print_pdf():
            try:
                open_pdf_in_viewer(preview_path, print_dialog=True)
            except (OSError, RuntimeError) as error:
                messagebox.showerror("Yazdırma açılamadı", str(error), parent=window)
            else:
                status.set("Acrobat'ta yazıcıyı ve kopya sayısını seçin. İşiniz bitince bu pencereyi kapatın.")

        if os.name == "nt":
            ttk.Button(buttons, text="Yazdır", command=print_pdf).pack(side="left", padx=(0, 8))
        ttk.Button(buttons, text="Kapat", command=window.destroy).pack(side="right")
        ttk.Button(buttons, text="PDF Kaydet", command=choose_save).pack(side="right", padx=(0,8))
        window.bind("<Escape>", lambda event: window.destroy())
        previous_grab = self.grab_current()
        window.grab_set()
        try:
            self.wait_window(window)
        finally:
            if previous_grab is not None and previous_grab.winfo_exists():
                previous_grab.grab_set()
        return save

    def _offer_payment_receipt(self, source, record_id):
        if type(record_id) is int and record_id > 0 and messagebox.askyesno("Makbuz", "Kaydedilen işlem için makbuzu açalım mı?", parent=self):
            self._export_payment_receipt(source, record_id)

    def _movement_receipt(self, tree):
        selected = tree.selection()
        if selected:
            self._export_payment_receipt("movement", int(tree.set(selected[0], "id")))

    def _invoice_payment_receipts(self):
        selected = self.gelen_fatura_tree.selection()
        if not selected:
            return messagebox.showinfo("Ödeme Makbuzu", "Önce alış faturasını seçin.", parent=self)
        invoice_id = int(self.gelen_fatura_tree.set(selected[0], "id"))
        with connect() as db:
            rows = db.execute("""SELECT id,tarih,tutar,yontem FROM gelen_fatura_odeme
                WHERE fatura_id=? ORDER BY tarih DESC,id DESC""", (invoice_id,)).fetchall()
        self._choose_payment_receipt("invoice", rows)

    def _supplier_payment_receipts(self):
        selected = self.alisveris_tree.selection()
        if not selected:
            return messagebox.showinfo("Ödeme Makbuzu", "Önce tedarikçiyi seçin.", parent=self)
        customer_id = int(self.alisveris_tree.set(selected[0], "id"))
        with connect() as db:
            rows = db.execute("""SELECT id,tarih,tutar,odeme_yontemi FROM hareket
                WHERE cari_id=? AND tur='Alacak' AND kategori='Tedarikçi Ödemesi'
                ORDER BY tarih DESC,id DESC""", (customer_id,)).fetchall()
        self._choose_payment_receipt("movement", rows)

    def _choose_payment_receipt(self, source, rows):
        if not rows:
            return messagebox.showinfo("Ödeme Makbuzu", "Bu seçimde kayıtlı ödeme yok.", parent=self)
        choices = {f"{rid} - {display_date(day)} · {invoice_money(amount)} TL · {method or '—'}": rid
                   for rid, day, amount, method in rows}
        selected = self.prompt("Makbuz Al", [("payment", "Ödeme", "combo", list(choices))])
        if selected and selected.get("payment") in choices:
            self._export_payment_receipt(source, choices[selected["payment"]])

    def _export_payment_receipt(self, source, record_id):
        try:
            with connect() as db:
                receipt = payment_receipt(db, source, record_id)
            self._preview_then_save_pdf(receipt[0], receipt=receipt)
        except (sqlite3.Error, OSError, ValueError, RuntimeError, ImportError) as error:
            messagebox.showerror("Makbuz açılamadı", str(error), parent=self)

    def _export_success(self, kind):
        """Brief, non-blocking confirmation for saved reports."""
        try:
            old = getattr(self, "_export_notice", None)
            if old is not None and old.winfo_exists():
                old.destroy()
            notice = tk.Toplevel(self)
            self._export_notice = notice
            notice.overrideredirect(True)
            notice.configure(bg="#174D30")
            tk.Label(notice, text=f"✓ {kind} başarıyla kaydedildi", bg="#174D30",
                     fg="white", font=("Segoe UI", 11, "bold"), padx=20, pady=12).pack()
            notice.update_idletasks()
            x = self.winfo_rootx() + max(0, (self.winfo_width() - notice.winfo_width()) // 2)
            y = self.winfo_rooty() + max(0, self.winfo_height() - notice.winfo_height() - 65)
            notice.geometry(f"+{x}+{y}")
            notice.after(2500, lambda: notice.destroy() if notice.winfo_exists() else None)
        except (tk.TclError, RuntimeError):
            pass

    def _preview_then_save_pdf(self, report_type, final_path=None, cari_id=None, *, rows=None, print_dialog=False, sale_ids=None, receipt=None):
        """Önce tek önizleme göster; kullanıcı onaylarsa bir kez hedef dosyayı seçtirip kaydet."""
        preview_path = None
        try:
            fd, preview_path = tempfile.mkstemp(prefix="HOYTAS_PDF_ONIZLEME_", suffix=".pdf")
            os.close(fd)
            if receipt is not None:
                self.generate_pdf(report_type, preview_path, receipt=receipt)
            elif sale_ids is not None:
                self.generate_pdf(report_type, preview_path, cari_id, sale_ids=sale_ids)
            elif rows is None:
                self.generate_pdf(report_type, preview_path, cari_id)
            else:
                self.generate_pdf(report_type, preview_path, cari_id, display_rows=rows)
            with open(preview_path, "rb") as stream:
                data = stream.read()
            if not data.startswith(b"%PDF-") or b"%%EOF" not in data[-2048:] or len(data) < 500:
                raise RuntimeError("Önizleme PDF'si doğrulanamadı; hiçbir dosya kaydedilmedi.")
            try:
                viewer = open_pdf_in_viewer(preview_path, print_dialog=print_dialog)
            except RuntimeError as exc:
                messagebox.showerror("PDF önizlemesi açılamadı", f"PDF kaydedilmedi. Önce Adobe Acrobat/Reader ile önizleme açılmalıdır.\n\n{exc}", parent=self)
                return False
            customer = receipt[2][1] if receipt is not None else None
            if cari_id is not None and report_type in (
                *CARI_STATEMENT_REPORTS, "Cari Hareket Dökümü", "Cari Beton Satış Dökümü"
            ):
                with connect() as db:
                    record = db.execute("SELECT unvan FROM cari WHERE id=?", (cari_id,)).fetchone()
                if record:
                    customer = record[0]
            if cari_id is not None and report_type == "Fatura Taslağı PDF":
                with connect() as db:
                    record = db.execute("""SELECT c.unvan FROM fatura f JOIN cari c ON c.id=f.cari_id
                        WHERE f.id=?""", (cari_id,)).fetchone()
                if record:
                    customer = record[0]
            title = f"{report_type} – {customer}" if customer else report_type
            if not self._pdf_preview_action(title, viewer, preview_path):
                return False
            if not final_path:
                final_path = filedialog.asksaveasfilename(
                    parent=self, title=f"{title} – PDF Kaydet", defaultextension=".pdf",
                    filetypes=[("PDF dosyası", "*.pdf")],
                    initialfile=self._report_filename(receipt[1] if receipt is not None else report_type, ".pdf", customer))
            if not final_path:
                return False
            os.makedirs(os.path.dirname(os.path.abspath(final_path)), exist_ok=True)
            # Repeated exports of the same report must not silently create duplicates.
            # If identical, keep the existing PDF and report its exact location.
            if os.path.isfile(final_path):
                with open(final_path, "rb") as existing:
                    if existing.read() == data:
                        messagebox.showinfo("PDF zaten kayıtlı",
                            "Aynı PDF zaten bu konumda mevcut. Yeni bir kopya oluşturulmadı.\\n\\n" +
                            os.path.abspath(final_path), parent=self)
                        return True
                if not messagebox.askyesno("PDF dosyası mevcut",
                    "Bu isimde farklı içerikli bir PDF zaten var. Üzerine yazılsın mı?\\n\\n" +
                    os.path.abspath(final_path), parent=self):
                    return False
            shutil.copy2(preview_path, final_path)
            with open(final_path, "rb") as stream:
                saved = stream.read()
            if not saved.startswith(b"%PDF-") or b"%%EOF" not in saved[-2048:] or len(saved) < 500:
                try: os.remove(final_path)
                except OSError: pass
                raise RuntimeError("Kaydedilen PDF doğrulamadan geçmedi; hatalı dosya kaldırıldı.")
            getattr(self, "_export_success", lambda _kind: None)("PDF")
            return True
        finally:
            if preview_path and os.path.exists(preview_path):
                try: os.remove(preview_path)
                except OSError: pass

    def export_selected_cari_pdf(self, report_type):
        sel = self.cari_tree.selection()
        if not sel:
            return messagebox.showinfo("Cari seçin", "PDF dökümü almak için önce cari hesap seçin.", parent=self)
        values = self.cari_tree.item(sel[0], "values")
        cari_id = int(values[0])
        if report_type == CARI_STATEMENT_REPORTS[0]:
            return self.export_single_cari_pdf(cari_id)
        try:
            self._preview_then_save_pdf(report_type, None, cari_id)
        except Exception as exc:
            messagebox.showerror("PDF oluşturulamadı", str(exc), parent=self)

    def export_selected_cari_excel(self):
        selection = self.cari_tree.selection()
        if not selection:
            return messagebox.showinfo("Cari seçin", "Excel dökümü almak için önce cari hesap seçin.", parent=self)
        values = self.cari_tree.item(selection[0], "values")
        self.export_single_cari_excel(int(values[0]), str(values[2]))

    def export_selected_beton_cari_pdf(self):
        """Export only the customer's sales for the selected concrete-sale row."""
        selection = self.beton_tree.selection()
        if not selection:
            return messagebox.showinfo("Beton satışı seçin", "Önce listeden bir beton satışı seçin.", parent=self)
        sale_id = int(self.beton_tree.item(selection[0], "values")[0])
        with connect() as c:
            record = c.execute("SELECT cari_id FROM beton_satis WHERE id=?", (sale_id,)).fetchone()
        if not record or record[0] is None:
            return messagebox.showerror("Cari bulunamadı", "Seçilen satışın bağlı olduğu cari bulunamadı.", parent=self)
        try:
            self._preview_then_save_pdf("Cari Beton Satış Dökümü", None, int(record[0]))
        except Exception as exc:
            messagebox.showerror("Beton Cari PDF", str(exc), parent=self)

    def export_beton_cari_sec_pdf(self):
        """Beton ekranından yalnızca seçilen müşterinin satışlarını dışa aktar."""
        with connect() as c:
            cariler = c.execute("SELECT DISTINCT c.id,c.unvan FROM cari c JOIN beton_satis b ON b.cari_id=c.id ORDER BY c.unvan COLLATE NOCASE").fetchall()
        if not cariler:
            return messagebox.showinfo("Beton satışları", "PDF alınabilecek beton satışı bulunamadı.", parent=self)
        options = [f"{cid} - {name}" for cid,name in cariler]
        choice = self.prompt("Beton Cari PDF - Müşteri Seç", [("cari", "Müşteri / Cari", "combo", options)])
        if not choice:
            return
        cari_id = int(choice["cari"].split(" - ",1)[0])
        try:
            self._preview_then_save_pdf("Cari Beton Satış Dökümü", None, cari_id)
        except Exception as exc:
            messagebox.showerror("Beton Cari PDF", str(exc), parent=self)

    def export_pdf_report(self, report_type):
        """Önce önizleme aç; kaydetme onayından sonra dosya konumunu sor."""
        try:
            self._preview_then_save_pdf(report_type, None)
        except Exception as exc:
            messagebox.showerror("PDF oluşturulamadı", str(exc), parent=self)

    def choose_cari_statement_pdf(self, cari_id):
        choice = self.prompt("Cari Ekstresi PDF", [
            ("rapor", "Ekstre Türü", "combo", CARI_STATEMENT_REPORTS),
        ])
        if choice:
            self.export_single_cari_pdf(cari_id, choice["rapor"])

    def export_single_cari_pdf(self, cari_id, report_type="Cari Hesap Ekstresi", *, sale_ids=None, print_dialog=False):
        """Cari hareket penceresindeki cari için doğrudan doğrulanmış PDF ekstresi üret."""
        try:
            self._preview_then_save_pdf(report_type, None, cari_id, sale_ids=sale_ids, print_dialog=print_dialog)
        except ImportError:
            messagebox.showerror("Eksik bileşen", "PDF oluşturmak için kurulum.bat dosyasını çalıştırın veya reportlab paketini kurun.", parent=self)
        except Exception as exc:
            messagebox.showerror("PDF oluşturulamadı", str(exc), parent=self)

    def _preview_excel(self, workbook, parent):
        """Show the export's worksheets before choosing a destination."""
        window = workspace_window(parent)
        window.title("Excel Önizleme")
        window.geometry("880x540")
        window.transient(parent)
        notebook = ttk.Notebook(window)
        notebook.pack(fill="both", expand=True, padx=10, pady=10)
        for sheet in workbook.worksheets:
            page = ttk.Frame(notebook, padding=4)
            notebook.add(page, text=sheet.title)
            if getattr(workbook,"_hoytas_debt_report",False):
                from hybrid_debt_report_layout import HEADERS, NAVY, HEADER, GREEN, AMBER, PALE
                table=self._tree(page,("id","label","m3","fiyat","tutar"),("ID",*HEADERS),
                                 (1,380,120,170,170),show_id=False,print_button=False)
                table._search_entry.configure(state="disabled")
                for event in ("<Double-1>","<Button-3>","<Control-Button-1>"):
                    table.unbind(event)
                palette={NAVY:("customer","#FFFFFF"),HEADER:("header","#17354A"),
                         GREEN:("total","#174D30"),AMBER:("warning","#925C10"),PALE:("summary","#17354A")}
                for color,(tag,foreground) in palette.items():
                    table.tag_configure(tag,background="#"+color,foreground=foreground,font=("Segoe UI",10,"bold"))
                displayed=[]
                table._row_tags={}
                for i,cells in enumerate(sheet.iter_rows(),1):
                    values=tuple("" if c.value is None else invoice_money(c.value) if isinstance(c.value,(int,float)) else str(c.value) for c in cells)
                    displayed.append((str(i),*values))
                    color=str(cells[0].fill.fgColor.rgb)[-6:]
                    if cells[0].fill.patternType=="solid" and color in palette:
                        table._row_tags[str(i)]=palette[color][0]
                self.fill_tree(table,displayed)
            else:
                header_row = getattr(sheet,"_hoytas_header_row",1)
                titles = [str(cell.value or "") for cell in sheet[header_row]]
                columns = tuple(f"col{i}" for i in range(len(titles)))
                if sheet.title=="Cari Hesap Ekstresi":
                    ttk.Label(page,text=sheet["A2"].value,font=("Segoe UI",12,"bold")).pack(anchor="w",pady=4)
                    table=self._tree(page,columns,titles,(90,70,130,120,340,120,120,160),print_button=False)
                else:
                    table = self._tree(page, columns, titles, print_button=False)
                self.fill_tree(table, [tuple("" if value is None else value for value in row)
                                       for row in sheet.iter_rows(min_row=header_row+1, values_only=True)])
        if getattr(workbook, "_hoytas_debt_report", False):
            notebook.select(workbook.index(workbook.active))
        approved = False

        def approve():
            nonlocal approved
            approved = True
            window.destroy()

        buttons = ttk.Frame(window, padding=(10, 6, 10, 6))
        buttons.pack(side="bottom", fill="x", before=notebook)
        ttk.Button(buttons, text="Vazgeç", command=window.destroy).pack(side="right", padx=6)
        ttk.Button(buttons, text="Excel Kaydet", command=approve).pack(side="right")
        window.bind("<Escape>", lambda _event: window.destroy())
        previous = self.grab_current()
        window.grab_set()
        try:
            self.wait_window(window)
        finally:
            if previous is not None and previous.winfo_exists():
                previous.grab_set()
        return approved

    def export_concrete_rows_excel(self, tree, customer):
        """Export the concrete rows currently displayed in the customer card."""
        parent = tree.winfo_toplevel()
        try:
            from openpyxl import Workbook

            workbook = Workbook()
            sheet = workbook.active
            sheet.title = "Beton Satışları"
            columns = tree["displaycolumns"]
            indices = [tree["columns"].index(column) for column in columns]
            numeric = {"m3", "fiyat", "pompa", "nakliye", "toplam"}
            sheet.append([tree.heading(column, "text") for column in columns])
            for item in tree.get_children():
                row = tree.item(item, "values")
                values = [row[index] for index in indices]
                sheet.append([(float(str(value).replace(",", "")) if value not in ("-", "Yok", "") else 0)
                              if column in numeric else value for column, value in zip(columns, values)])
            totals = {"tarih": "GENEL TOPLAM"}
            for column in ("m3", "pompa", "nakliye", "toplam"):
                index = columns.index(column) + 1
                totals[column] = sum(sheet.cell(row, index).value for row in range(2, sheet.max_row + 1))
            sheet.append([totals.get(column, "") for column in columns])
            for row in sheet.iter_rows(min_row=2):
                for cell in row:
                    if cell.data_type == "f":
                        cell.data_type = "s"
            sheet.freeze_panes = "A2"
            for cells in sheet.columns:
                sheet.column_dimensions[cells[0].column_letter].width = max(14, min(45, max(
                    len(str(cell.value or "")) + 2 for cell in cells)))
            fit_description_columns(sheet)
            from hybrid_report_style import report_sheet
            report_sheet(sheet)
            if not self._preview_excel(workbook, parent):
                return
            path = filedialog.asksaveasfilename(parent=parent, title="Beton Satışları Excel Kaydet",
                defaultextension=".xlsx", filetypes=[("Excel çalışma kitabı", "*.xlsx")],
                initialfile=self._report_filename("Beton Satışları", ".xlsx", customer))
            if path:
                workbook.save(path)
        except (ImportError, OSError, ValueError) as exc:
            messagebox.showerror("Excel oluşturulamadı", str(exc), parent=parent)

    def export_single_cari_excel(self, cari_id, unvan, *, preview=False):
        """Cari hareketleri, beton satışları ve bağlı çekleri tek XLSX dosyasına aktar."""
        initial = self._report_filename("Cari Hesap Ekstresi", ".xlsx", unvan)
        try:
            from openpyxl import Workbook, load_workbook
            from openpyxl.drawing.image import Image as XLImage
            from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, OneCellAnchor
            from openpyxl.drawing.xdr import XDRPositiveSize2D
            from openpyxl.utils.units import pixels_to_EMU
            from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
            from openpyxl.utils import get_column_letter
            with connect() as c:
                c.execute("BEGIN")
                cari = c.execute("SELECT unvan,COALESCE(telefon,''),COALESCE(vergi_no,'') FROM cari WHERE id=?", (cari_id,)).fetchone()
                if not cari:
                    raise ValueError("Cari hesap bulunamadı.")
                statement_rows = statement_report_rows(c,cari_id)
                moves = c.execute("SELECT tarih,tur,kategori,COALESCE(aciklama,''),COALESCE(odeme_yontemi,''),tutar,id FROM hareket WHERE cari_id=? AND tur IN ('Borç','Alacak') ORDER BY tarih ASC,id ASC", (cari_id,)).fetchall()
                sales = c.execute("SELECT b.tarih,COALESCE(b.beton_cinsi,''),b.miktar_m3,b.birim_fiyat,COALESCE(b.pompa_ucreti,0),b.toplam,COALESCE(b.odeme_durumu,''),COALESCE(b.aciklama,''),COALESCE(s.ad,''),b.mikser_nakliye_ucreti FROM beton_satis b LEFT JOIN santiye s ON s.id=b.santiye_id WHERE b.cari_id=? ORDER BY b.tarih ASC,b.id ASC", (cari_id,)).fetchall()
                checks = c.execute("SELECT yon,COALESCE(banka,''),COALESCE(banka_kodu,''),COALESCE(cek_no,''),vade,tutar,durum,COALESCE(notlar,'') FROM cek WHERE cari_id=? ORDER BY vade ASC,id ASC", (cari_id,)).fetchall()
                sale_details = {r[0]: r[1:] for r in c.execute("""SELECT b.id, b.beton_cinsi, b.miktar_m3,
                    b.birim_fiyat, b.pompa_ucreti, b.toplam, COALESCE(s.ad,''), b.aciklama, b.odeme_durumu,
                    b.mikser_nakliye_ucreti FROM beton_satis b LEFT JOIN santiye s ON s.id=b.santiye_id
                    WHERE b.cari_id=?""", (cari_id,))}
            wb = Workbook()
            summary = wb.active; summary.title = "Cari Özeti"
            logo_path = os.path.join(APP_DIR, "hoytas_logo.png")
            has_logo = os.path.isfile(logo_path)
            if has_logo:
                logo = XLImage(logo_path)
                scale = min(54 / logo.width, 48 / logo.height)
                logo.anchor = OneCellAnchor(
                    _from=AnchorMarker(col=0, row=0, colOff=pixels_to_EMU(8), rowOff=pixels_to_EMU(5)),
                    ext=XDRPositiveSize2D(pixels_to_EMU(logo.width * scale),
                                          pixels_to_EMU(logo.height * scale)),
                )
                summary.add_image(logo)
            summary.append(["HOYTAŞ HAZIR BETON | CARİ HESAP EKSTRESİ"])
            summary.append(["Cari Ünvanı", cari[0]])
            summary.append(["Telefon", cari[1] or "-"])
            summary.append(["Vergi No", cari[2] or "-"])
            debt = sum(safe_float(r[5] or 0) for r in moves if r[1] == "Borç")
            credit = sum(safe_float(r[5] or 0) for r in moves if r[1] == "Alacak")
            with connect() as payment_db:
                payment_details = customer_payment_details(payment_db, cari_id)
                actual_collected, pending_cheques, endorsed_cheques = customer_payment_breakdown(payment_db, cari_id)
                cheque_details = {r[6]: cheque_detail_for_movement(payment_db, cari_id, r[1], r[3], r[4], r[5]) for r in moves}
            summary.append(["Toplam Borç (TL)", debt])
            summary.append(["Ödeme / Mahsup (TL)", credit])
            summary.append(["Net Bakiye (TL)", debt-credit])
            summary.append(["Kalan Borç (TL)", max(debt-credit,0)])
            summary.append(["Fazla Ödeme Bakiyesi (TL)", max(credit-debt,0)])
            quantities_and_prices = [(safe_float(row[2] or 0), safe_float(row[3] or 0)) for row in sales]
            total_m3 = sum(quantity for quantity, _ in quantities_and_prices)
            prices = {price for _, price in quantities_and_prices}
            unit_price = (sum(quantity * price for quantity, price in quantities_and_prices) / total_m3
                          if total_m3 > 0 and prices and min(prices) > 0 else None)
            price_label = ("Ort. Birim Fiyat (pompa ve nakliye hariç)" if len(prices) > 1
                           else "Birim Fiyat (pompa ve nakliye hariç)")
            total_pump = sum(safe_float(row[4] or 0) for row in sales)
            total_sales_amount = sum(safe_float(r[5] or 0) for r in sales)
            summary.append(["Toplam Beton Satışı (m³)", total_m3])
            quantity_format = '#,##0' if '.' not in format_m3(total_m3) else '#,##0.###'
            summary.cell(summary.max_row, 2).number_format = quantity_format + ' "m³"'
            summary.append([price_label, unit_price if unit_price is not None else "—"])
            summary.cell(summary.max_row, 2).number_format = '#,##0.00 "TL/m³"'
            money_rows = [("Toplam Satış Tutarı (TL)", total_sales_amount),
                          ("Tahsil Edilen (TL)", actual_collected / 100),
                          ("Tahsilatı Bekleyen Çek (TL)", pending_cheques / 100),
                          ("Ciro Edilmiş Çek (TL)", endorsed_cheques / 100)]
            money_rows.extend((label + " (TL)", amount / 100) for label, amount in customer_payment_lines(payment_details)
                              if label not in ("Tahsilatı bekleyen çek","Ciro edilmiş çek"))
            total_transport = sum(row[9] for row in sales)
            if total_transport:
                money_rows.insert(0, ("Toplam Mikser Nakliye (TL)", total_transport))
            if total_pump:
                money_rows.insert(0, ("Toplam Pompa Ücreti (TL)", total_pump))
            for label, amount in money_rows:
                summary.append([label, amount])
                summary.cell(summary.max_row, 2).number_format = '#,##0.00 "TL"'
            summary.append(["Rapor Tarihi", datetime.now().strftime("%d.%m.%Y %H:%M")])
            sh = wb.create_sheet("Cari Hareketleri")
            sh.append(["Tarih", "Tür", "Kategori", "Açıklama", "Ödeme Yöntemi", "Borç (TL)", "Ödeme / Mahsup (TL)", "Bakiye (TL)"])
            balance = 0
            for r in moves:
                movement_id = r[6]
                balance += safe_float(r[5] or 0) if r[1] == "Borç" else -safe_float(r[5] or 0)
                description = cari_movement_description(r[1], r[2], r[3], r[4], sale_details.get(linked_beton_sale_id(r[3])))
                if cheque_details[movement_id]:
                    description += " · " + cheque_details[movement_id]
                sh.append([display_date(r[0]), r[1], r[2], f"{description} | Fiş No {movement_id}", r[4],
                           safe_float(r[5] or 0) if r[1] == "Borç" else 0,
                           safe_float(r[5] or 0) if r[1] == "Alacak" else 0, round(balance, 2)])
            sh.append(["", "", "", "", "TOPLAM", debt, credit, balance])
            ss = wb.create_sheet("Beton Satışları")
            ss.append(["Tarih", "Beton Cinsi", "Miktar (m³)", "Birim Fiyat (TL/m³)", "Pompa Ücreti (TL)", "Mikser Nakliye (TL)", "Toplam (TL)", "Ödeme Durumu", "Açıklama"])
            for r in sales: ss.append([display_date(r[0]), r[1], safe_float(r[2] or 0), r[3], r[4], r[9], r[5], r[6], concrete_note(r[7], r[8], price=r[3])])
            ss.append(["", "TOPLAM BETON (m³)", total_m3,
                       "", "", sum(row[9] for row in sales), total_sales_amount, "", ""])
            sc = wb.create_sheet("Bağlı Çekler")
            sc.append(["Yön", "Banka", "Banka Kodu", "Çek No", "Vade", "Tutar (TL)", "Durum", "Notlar"])
            for r in checks: sc.append([r[0], r[1], r[2], r[3], display_date(r[4]), r[5], r[6], r[7]])
            header_fill = PatternFill("solid", fgColor="24583D")
            accent_fill = PatternFill("solid", fgColor="F2F7EF")
            yellow_fill = PatternFill("solid", fgColor="F6E8A8")
            white_bold = Font(name="Aptos", bold=True, color="FFFFFF")
            title_font = Font(name="Aptos Display", bold=True, size=15, color="24583D")
            label_font = Font(name="Aptos", bold=True, color="24583D")
            thin = Side(style="thin", color="D6DFD2")
            for ws in wb.worksheets:
                ws.freeze_panes = "A2"
                ws.sheet_view.showGridLines = False
                for row in ws.iter_rows():
                    for cell in row:
                        cell.border = Border(bottom=thin)
                        cell.alignment = Alignment(vertical="center", wrap_text=True)
                if ws.title == "Cari Özeti":
                    ws.merge_cells("A1:B1")
                    ws["A1"].font = title_font
                    ws["A1"].fill = accent_fill
                    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
                    ws.row_dimensions[1].height = 43 if has_logo else 30
                    for rr in range(2, ws.max_row + 1):
                        ws.cell(rr, 1).font = label_font
                        if not has_logo:
                            ws.cell(rr, 1).fill = accent_fill
                    ws.column_dimensions["A"].width = 34
                    ws.column_dimensions["B"].width = 48
                else:
                    for cell in ws[1]:
                        cell.fill = header_fill
                        cell.font = white_bold
                        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                    ws.row_dimensions[1].height = 32
                    ws.auto_filter.ref = ws.dimensions
                    for rr in range(2, ws.max_row + 1):
                        if not has_logo and rr % 2 == 0:
                            for cell in ws[rr]:
                                cell.fill = accent_fill
                    if ws.max_row >= 2 and str(ws.cell(ws.max_row, 5).value or "").startswith("TOPLAM"):
                        for cell in ws[ws.max_row]:
                            cell.fill = yellow_fill
                            cell.font = Font(name="Aptos", bold=True, color="24583D")
                if ws is summary:
                    continue
                for col in ws.columns:
                    letter = get_column_letter(col[0].column)
                    max_len = max((len(str(cell.value or "")) for cell in col), default=10)
                    ws.column_dimensions[letter].width = min(max(max_len + 2, 13), 46)
            for row in (5, 6, 7): summary.cell(row, 2).number_format = '#,##0.00 "TL"'
            for ws in (sh, ss, sc):
                for row in ws.iter_rows(min_row=2):
                    for cell in row:
                        if cell.column in (6, 7, 8) and ws.title == "Cari Hareketleri": cell.number_format = '#,##0.00'
                        if ws.title == "Beton Satışları" and cell.column in (4, 5, 6, 7): cell.number_format = '#,##0.00'
                        if ws.title == "Bağlı Çekler" and cell.column == 6: cell.number_format = '#,##0.00'
            sh.auto_filter.ref = f"A1:H{max(1, sh.max_row - 1)}"
            sh.column_dimensions["D"].width = 54
            for rr in range(2, sh.max_row):
                sh.row_dimensions[rr].height = max(26, 15 * (1 + len(str(sh.cell(rr, 4).value or "")) // 50))
                for cc, fill in ((6, "FFF2ED"), (7, "EAF5EC"), (8, "E6EEE7")):
                    sh.cell(rr, cc).fill = PatternFill("solid", fgColor=fill)
                sh.cell(rr, 8).number_format = '#,##0.00" (Borçlu)";#,##0.00" (Fazla Ödeme)";0.00" (Hesap Kapalı)"'
            sh.cell(sh.max_row, 8).number_format = '#,##0.00" (Borçlu)";#,##0.00" (Fazla Ödeme)";0.00" (Hesap Kapalı)"'
            sh.column_dimensions["H"].width = 34
            for idx in (8,9): summary.cell(idx, 2).number_format = '#,##0.00 "TL"'
            summary.cell(7, 2).number_format = '#,##0.00" TL (Borçlu)";#,##0.00" TL (Fazla Ödeme)";0.00" TL (Hesap Kapalı)"'
            for ws in wb.worksheets:
                for row in ws.iter_rows():
                    for cell in row:
                        if cell.data_type == "f":
                            # Descriptions are data, not executable spreadsheet formulas.
                            cell.data_type = "s"
            for sheet in (sh, ss, sc):
                fit_description_columns(sheet)
            prepare_cari_excel_print_layout(wb, logo_path)
            from hybrid_report_style import report_sheet
            for report_ws in wb.worksheets:
                report_sheet(report_ws, summary=report_ws is summary)
            add_statement_excel(wb,cari,statement_rows,logo_path)
            if preview and not self._preview_excel(wb, self):
                return
            path = filedialog.asksaveasfilename(parent=self, title=f"Cari Hesap Ekstresi – {unvan} – Excel Kaydet",
                defaultextension=".xlsx", filetypes=[("Excel çalışma kitabı", "*.xlsx")], initialfile=initial)
            if not path:
                return
            wb.save(path)
            check = load_workbook(path, read_only=True, data_only=True)
            expected = {"Cari Hesap Ekstresi", "Cari Özeti", "Cari Hareketleri", "Beton Satışları", "Bağlı Çekler"}
            if not expected.issubset(set(check.sheetnames)):
                raise RuntimeError("Excel dosyasının sayfaları doğrulanamadı.")
            check.close()
            with open(path, "rb") as stream:
                if stream.read(2) != b"PK": raise RuntimeError("Dosya geçerli XLSX biçiminde değil.")
            getattr(self, "_export_success", lambda _kind: None)("Excel")
        except ImportError:
            messagebox.showerror("Eksik bileşen", "Excel oluşturmak için openpyxl paketini kurun veya kurulum.bat dosyasını çalıştırın.", parent=self)
        except Exception as exc:
            messagebox.showerror("Excel oluşturulamadı", str(exc), parent=self)

    def bulk_cari_audit(self):
        try:
            with connect() as db:
                db.execute("BEGIN")
                rows = audit_all_cari(db)
                db.rollback()
            issues = [r for r in rows if r[2] or r[3] or r[4] or r[5]]
            if not issues:
                return messagebox.showinfo("Toplu cari kontrol", f"{len(rows)} cari kontrol edildi. Beton bağlantısı veya bakiye hesap hatası bulunmadı.", parent=self)
            win = workspace_window(self)
            win.title("Toplu cari kontrol")
            win.geometry("920x480")
            win.minsize(650,360)
            footer=ttk.Frame(win,padding=8); footer.pack(side="bottom",fill="x")
            ttk.Label(win,text=f"{len(rows)} cari kontrol edildi; {len(issues)} inceleme gerekli.").pack(anchor="w",padx=12,pady=8)
            frame=ttk.Frame(win); frame.pack(fill="both",expand=True,padx=12)
            cols=("name","missing","wrong","ambiguous","balance","delta")
            tree=ttk.Treeview(frame,columns=cols,show="headings",selectmode="browse")
            for col,label,width in zip(cols,("Cari","Eksik","Tutar hatası","Belirsiz","Bakiye hatası","Olası fark TL"),(260,80,100,85,100,130)):
                tree.heading(col,text=label); tree.column(col,width=width)
            scroll=ttk.Scrollbar(frame,orient="vertical",command=tree.yview)
            tree.configure(yscrollcommand=scroll.set)
            scroll.pack(side="right",fill="y"); tree.pack(fill="both",expand=True)
            by_id = {str(row[0]): row for row in issues}
            for cid, name, missing, wrong, ambiguous, err, delta in issues:
                tree.insert("", "end", iid=str(cid),
                            values=(name, len(missing), len(wrong), len(ambiguous),
                                    "Var" if err else "Yok", f"{delta:,.2f}"))
            ttk.Label(footer, text="Bir cari seçin. Kesin tutar ve tarih hataları seçili cari için onarılır. "
                      "Eksik, belirsiz ve diğer hatalar elle incelenir.",
                      wraplength=620).pack(anchor="w", pady=4)

            def repair():
                selection = tree.selection()
                if not selection:
                    return
                selected = by_id[selection[0]]
                cid, name = selected[:2]
                planned = repairable_cari_movements(selected)
                if not planned:
                    return
                difference = sum(row[2] - row[4] for row in planned)
                if not messagebox.askyesno(
                    "Seçili cari için yedekli onarım",
                    f"{name}\n\nDüzeltilecek hareket: {len(planned)}\n"
                    f"Net borç farkı: {difference:,.2f} TL\n\nOnaylıyor musunuz?",
                    parent=win,
                ):
                    return
                try:
                    with connect() as db:
                        backup = _verified_sqlite_backup(db, "cari_onarim_v107")
                        db.execute("BEGIN IMMEDIATE")
                        current = db.execute("SELECT unvan FROM cari WHERE id=?", (cid,)).fetchone()
                        if current != (name,) or repairable_cari_movements(audit_cari(db, cid, name)) != planned:
                            raise RuntimeError("Seçilen carinin kayıtları değişti. Kontrolü yeniden çalıştırın.")
                        for _, date, amount, movement_id, _ in planned:
                            db.execute("UPDATE hareket SET tutar=?,tarih=? WHERE id=? AND cari_id=?",
                                       (amount, date, movement_id, cid))
                    win.destroy()
                    self._refresh_selected_module()
                    messagebox.showinfo("Onarım", f"{name} için {len(planned)} hareket düzeltildi.\nYedek: {backup}",
                                        parent=self)
                    self.bulk_cari_audit()
                except Exception as exc:
                    messagebox.showerror("Onarım hatası", str(exc), parent=self)

            def update_repair_button(_event):
                selection = tree.selection()
                enabled = selection and repairable_cari_movements(by_id[selection[0]])
                repair_button.state(["!disabled" if enabled else "disabled"])

            repair_button = ttk.Button(footer, text="Seçili Cariyi Onar", command=repair, state="disabled")
            repair_button.pack(side="left", padx=12, pady=8)
            tree.bind("<<TreeviewSelect>>", update_repair_button)
            ttk.Button(footer,text="Kapat",command=win.destroy).pack(side="right",padx=12,pady=8)
        except Exception as exc:
            messagebox.showerror("Cari kontrol hatası",str(exc),parent=self)

    def _build_cari(self):
        bar = ttk.Frame(self.cari_tab); bar.pack(fill="x")
        ttk.Label(bar, text="Cari Hesaplar", font=("Segoe UI", 16, "bold")).pack(side="left")
        ttk.Button(bar, text="Yeni Cari Ekle", command=self.add_cari).pack(side="right")
        ttk.Button(bar,text="Borç Takip",command=lambda:self._open_module(self.borc_takip_tab)).pack(side="right",padx=6)
        ttk.Button(bar,text="Borç Dökümü",command=lambda:self._open_module(self.debt_report_tab)).pack(side="right",padx=6)
        legend=ttk.Frame(self.cari_tab); legend.pack(fill="x",pady=(6,0))
        ttk.Label(legend,text="● Ödeme / mahsup kaydı olmayan borç",foreground="#9B1C1C",font=("Segoe UI",9,"bold")).pack(side="left",padx=(0,14))
        ttk.Label(legend,text="● Ödeme / mahsup kaydı olan açık borç",foreground="#8A4B08",font=("Segoe UI",9,"bold")).pack(side="left",padx=(0,14))
        ttk.Label(legend,text="● Borç kapalı",foreground="#216438",font=("Segoe UI",9,"bold")).pack(side="left")
        self.cari_tree = self._tree(self.cari_tab, ("id","tur","unvan","telefon","vergi_no","borc","alacak","bakiye"),
                                    ("ID","Tür","Ünvan","Telefon","Vergi No","Borç (TL)","Ödeme / Mahsup (TL)","Net Bakiye (TL)"),
                                    (45,85,255,120,110,115,130,125), show_id=False, print_button=False)
        self.cari_tree.configure(style="Statement.Treeview")
        self.cari_search = self.cari_tree._search_var
        self.cari_search_entry = self.cari_tree._search_entry
        self.cari_arsiv_goster = tk.BooleanVar(value=False)
        ttk.Checkbutton(bar, text="Arşivdekiler", variable=self.cari_arsiv_goster,
                        command=self.refresh_cari).pack(side="left", padx=10)
        self.cari_tree.bind("<Double-1>", lambda event: self.show_cari_hareketleri()
                            if self.cari_tree.identify_row(event.y) else None)
        row=ttk.Frame(self.cari_tab); row.pack(fill="x",pady=8)
        ttk.Button(row,text="Seçili Kaydı Düzenle",command=lambda:self.edit_selected(self.cari_tree,"cari")).pack(side="left")
        ttk.Button(row,text="Cari Kartını Aç",command=self.show_cari_hareketleri).pack(side="left",padx=(0,8))
        self._action_menu(row, "Cari Ekstresi", [
            ("PDF", lambda: self.export_selected_cari_pdf("Cari Hesap Ekstresi")),
            ("Excel", self.export_selected_cari_excel),
        ]).pack(side="left", padx=(0, 8))
        ttk.Button(row,text="Tahsilat Al / Cari Borcunu Düş",command=lambda: self._offer_payment_receipt("movement", self.cari_tahsilat())).pack(side="left",padx=8)
        self._action_menu(row, "Cari İşlemleri", [
            ("Tüm Cari Borçları Kontrol Et", self.bulk_cari_audit),
            ("Arşivle / Arşivden Çıkar", self.toggle_cari_archive),
            ("Kalıcı Sil (Yönetici)", lambda: self.delete_selected(self.cari_tree, "cari")),
        ]).pack(side="right")

    def _build_debt_report(self):
        page = self.debt_report_tab
        bar = ttk.Frame(page); bar.pack(fill="x")
        ttk.Label(bar, text="Güncel Borç Dökümü", font=("Segoe UI",16,"bold")).pack(side="left")
        self._action_menu(bar, "Döküm Al", [
            ("PDF", self._export_detailed_debt_pdf),
            ("Excel", self._export_detailed_debt_excel),
            ("Yazdır", lambda:self._export_detailed_debt_pdf(print_dialog=True)),
        ]).pack(side="right")
        ttk.Button(bar,text="Borç Takip",command=lambda:self._open_module(self.borc_takip_tab)).pack(side="right",padx=6)
        filters=ttk.Frame(page); filters.pack(fill="x",pady=6)
        self.debt_report_group=tk.StringVar(value=DEBT_REPORT_ALL)
        for group in (DEBT_REPORT_ALL, *DEBT_REPORT_GROUPS):
            ttk.Radiobutton(filters,text=group,value=group,variable=self.debt_report_group,
                            command=self.refresh_debt_report).pack(side="left",padx=5)
        ttk.Button(filters,text="Firma / Şahıs olarak sınıflandır",command=self._classify_debt_report_customer).pack(side="left",padx=7)
        ttk.Button(filters,text="Yenile",command=self.refresh_debt_report).pack(side="right")
        self.debt_report_summary=ttk.Label(page,foreground="#174D30",font=("Segoe UI",11,"bold"))
        self.debt_report_summary.pack(anchor="w")
        self.debt_report_tree=self._tree(page,("id","label","m3","fiyat","tutar"),("ID",*DEBT_REPORT_HEADERS),
                                        (1,380,120,170,170),show_id=False,print_button=False)
        tree=self.debt_report_tree
        # The report is read-only; prevent generic edit/context-menu actions.
        for event in ("<Double-1>","<Button-3>","<Control-Button-1>"):
            tree.unbind(event)
        tree.tag_configure("customer",background="#17354A",foreground="#FFFFFF",font=("Segoe UI",10,"bold"))
        tree.tag_configure("header",background="#EAF0F3",foreground="#17354A",font=("Segoe UI",10,"bold"))
        tree.tag_configure("subtotal",background="#EAF0F3",foreground="#17354A",font=("Segoe UI",10,"bold"))
        tree.tag_configure("warning",background="#FFF1DA",foreground="#925C10")
        tree.tag_configure("balance",background="#E3F1E7",foreground="#174D30",font=("Segoe UI",10,"bold"))
        tree.tag_configure("gap",background="#FFFFFF")
        tree.tag_configure("total",background="#DCEBDD",foreground="#174D30",font=("Segoe UI",10,"bold"))
        tree.bind("<Double-1>",lambda e:self._classify_debt_report_customer() if tree.identify_row(e.y) else None)
        tree._search_var.trace_add("write",lambda *_:self.refresh_debt_report())
        ttk.Label(page,text="PDF ve Excel seçili grubu ve cari aramasını kullanır. Fiyat bekleyen beton, parasal borca eklenmez.",
                  wraplength=900).pack(anchor="w",pady=6)

    def _debt_report_snapshot(self):
        with connect() as db:
            db.execute("BEGIN")
            return detailed_debt_report(db)

    def refresh_debt_report(self):
        if not hasattr(self,"debt_report_tree"):
            return
        groups=self._debt_report_snapshot()
        group=self.debt_report_group.get()
        all_records=debt_report_records(groups)
        tree=self.debt_report_tree
        records=debt_report_records(scoped_debt_report(groups, group, tree._search_var.get()))
        def display(row):
            label,qty,price,amount=row
            numeric=(int,float,Decimal)
            return (label,
                    format_m3(qty).translate(str.maketrans(",.",".,")) if isinstance(qty,numeric) else qty or "",
                    invoice_money(price) if isinstance(price,numeric) else price or "",
                    invoice_money(amount) if isinstance(amount,numeric) else amount or "")
        # Preserve the entire customer block when searching, not just the title row.
        first=debt_report_rows(records)[0]
        rows=[("total",*display(first))]
        tags={"total":"total"}
        self._debt_report_names={}
        from hybrid_debt_report_layout import debt_display_block, report_pending_quantity
        group_by_id={r[0]:g for g in DEBT_REPORT_GROUPS for r in groups[g]}
        last_group=None
        for record in records:
            cid,name=record[:2]
            current_group=group_by_id[cid]
            if group == DEBT_REPORT_ALL and current_group != last_group:
                key="group:"+current_group
                rows.append((key,current_group,"","",""))
                tags[key]="subtotal"
                last_group=current_group
            for i,(style,row) in enumerate(debt_display_block(record)):
                if style=="note":
                    continue
                key=f"{cid}:{i}"
                rows.append((key,*display(row)))
                tags[key]=style
                if style=="customer":
                    self._debt_report_names[key]=(cid,name)
            key=f"{cid}:gap"
            rows.append((key,"","","",""))
            tags[key]="gap"
        if not records:
            rows.append(("empty",*display(("Bu grupta kayıt yok.",None,None,None))))
        tree._row_tags=tags
        tree._report_block_search=True
        self.fill_tree(tree,rows)
        self.debt_report_summary.configure(text=(
            f"GENEL: {len(all_records)} cari · Kalan borç: {invoice_money(sum(r[2] for r in all_records)/100)} TL"
            f" · Fiyat bekleyen: {format_m3(report_pending_quantity(all_records)).translate(str.maketrans(',.','.,'))} m³\n"
            f"Firmalar: {len(groups['Firmalar'])}  |  Şahıslar: {len(groups['Şahıslar'])}  |  Sınıflandırılacak: {len(groups['Sınıflandırılacak'])}"
            f"  |  Gösterilen: {len(records)} cari · {invoice_money(sum(r[2] for r in records)/100)} TL  |  Güncel: {datetime.now():%H:%M}"))

    def _classify_debt_report_customer(self):
        tree=self.debt_report_tree
        selected=tree.selection()
        key=tree.item(selected[0],"values")[0] if selected else ""
        selected_customer=getattr(self,"_debt_report_names",{}).get(key)
        if not selected_customer:
            return messagebox.showinfo("Cari seçin","Sınıflandırmak için cari adının bulunduğu başlık satırını seçin.",parent=self)
        cid,name=selected_customer
        answer=self.prompt("Cari sınıflandırması - "+name, [("group","Cari türü","combo",["Firma","Şahıs"])])
        if not answer or answer.get("group") not in ("Firma","Şahıs"):
            return
        with connect() as db:
            record=db.execute("SELECT notlar FROM cari WHERE id=?",(cid,)).fetchone()
            if not record:
                return
            notes=re.sub(DEBT_CLASS_PATTERN,"",record[0] or "").rstrip()
            notes=(notes+"\n" if notes else "")+"[Borç raporu: "+answer["group"]+"]"
            db.execute("UPDATE cari SET notlar=? WHERE id=?",(notes,cid))
        self.refresh_debt_report()

    def _export_detailed_debt_excel(self):
        try:
            group, search = debt_report_scope(self)
            groups=scoped_debt_report(self._debt_report_snapshot(), group, search)
            wb=debt_report_workbook(groups,os.path.join(APP_DIR,"hoytas_logo.png"))
            if not self._preview_excel(wb,self):
                return
            path=filedialog.asksaveasfilename(parent=self,title="Güncel Borç Dökümü Excel",
                defaultextension=".xlsx",filetypes=[("Excel çalışma kitabı","*.xlsx")],
                initialfile=self._report_filename("Güncel Borç Dökümü",".xlsx"))
            if path:
                latest=scoped_debt_report(self._debt_report_snapshot(), group, search)
                if latest != groups:
                    wb=debt_report_workbook(latest,os.path.join(APP_DIR,"hoytas_logo.png"))
                    if not self._preview_excel(wb,self):
                        return
                wb.save(path)
                getattr(self, "_export_success", lambda _kind: None)("Excel")
        except Exception as exc:
            messagebox.showerror("Borç dökümü Excel",str(exc),parent=self)

    def _export_detailed_debt_pdf(self, *, print_dialog=False):
        """Print selected customer group using compact Excel-style blocks."""
        try:
            from hybrid_debt_report_layout import debt_display_block, report_pending_quantity
            selected_group, search = debt_report_scope(self)
            groups = scoped_debt_report(self._debt_report_snapshot(), selected_group, search)
            selected_groups = tuple(groups)
            records = [r for group in selected_groups for r in groups[group]]
            rows = [("Cari / Beton cinsi / İşlem", "m³", "Birim fiyat (TL)", "Tutar (TL)")]
            rows.append((f"GENEL TOPLAM · {len(records)} cari",
                         format_m3(report_pending_quantity(records)).translate(str.maketrans(",.", ".,")),
                         "Fiyat bekleyen m³", invoice_money(sum(r[2] for r in records) / 100)))
            for group in selected_groups:
                block = groups[group]
                if not block:
                    continue
                rows.append((f"{group} · {len(block)} cari", "", "", ""))
                for record in block:
                    for style, row in debt_display_block(record):
                        # Excel print layout omits note and gap rows.  A single
                        # report-wide column header also replaces the repeated
                        # four-column header for every customer.
                        if style in ("note", "header"):
                            continue
                        label, qty, price, amount = row
                        rows.append((
                            label,
                            "" if qty is None else format_m3(qty).translate(str.maketrans(",.", ".,")),
                            invoice_money(price) if isinstance(price, (int, float, Decimal)) else price or "",
                            "" if amount is None else
                            invoice_money(amount) if isinstance(amount, (int, float, Decimal)) else str(amount),
                        ))
            self._preview_then_save_pdf(f"Güncel Borç Dökümü - {selected_group}",
                                        rows=rows, print_dialog=print_dialog)
        except Exception as exc:
            messagebox.showerror("Borç dökümü PDF", str(exc), parent=self)

    def _build_borc_takip(self):
        """Borçlu carileri tek listede göster; tutarlar hareketlerden hesaplanır."""
        bar = ttk.Frame(self.borc_takip_tab); bar.pack(fill="x")
        ttk.Label(bar, text="Borç Takip", font=("Segoe UI", 16, "bold")).pack(side="left")
        ttk.Button(bar,text="Ayrıntılı Borç Dökümü",command=lambda:self._open_module(self.debt_report_tab)).pack(side="right")
        ttk.Button(bar,text="Yenile",command=self._refresh_from_button).pack(side="right",padx=6)
        summary = ttk.Frame(self.borc_takip_tab, style="CariSummary.TFrame", padding=(10,8))
        summary.pack(fill="x", pady=(8,4))
        self.borc_total_label = ttk.Label(summary, text="Toplam kalan borç: 0,00 TL",
                                          font=("Segoe UI", 12, "bold"), style="CariSummary.TLabel",
                                          foreground="#9B1C1C")
        self.borc_total_label.pack(side="left")
        self.borc_tree = self._tree(self.borc_takip_tab,
            ("id", "unvan", "borc", "odenen", "kalan", "durum"),
            ("ID", "Cari Ünvanı", "Toplam Borç (TL)", "Ödeme / Mahsup (TL)", "Kalan Borç (TL)", "Durum"),
            (50, 250, 130, 115, 135, 185), show_id=False, search_label="Cari ara:", print_button=False)
        self.borc_tree.bind("<Double-1>", self._open_debt_row)
        self.borc_tree.bind("<Return>", lambda _event: self._open_selected_debt_cari())
        self.borc_tree.tag_configure("debt_unpaid", foreground="#9B1C1C")
        self.borc_tree.tag_configure("debt_partial", foreground="#8A4B08")
        self.borc_tree.tag_configure("debt_pending_price", foreground="#315C80")
        actions = ttk.Frame(self.borc_takip_tab); actions.pack(fill="x", pady=(2, 0))
        ttk.Button(actions, text="Cari Kartını Aç", command=self._open_selected_debt_cari).pack(side="left")
        self._action_menu(actions, "Döküm Al", [
            ("Görünen Borç Listesi PDF", self._export_debt_list),
            ("Tüm Borçlar PDF", lambda:self._export_debt_list(all_records=True)),
            ("Görünen Listeyi Yazdır", lambda:self._export_debt_list(print_dialog=True)),
        ]).pack(side="right")

    def _open_debt_row(self, event):
        item = self.borc_tree.identify_row(event.y)
        if item and self.borc_tree.identify_region(event.x, event.y) == "cell":
            self.borc_tree.selection_set(item)
            self._open_selected_debt_cari()

    def _export_debt_list(self, *, print_dialog=False, all_records=False):
        with connect() as db:
            db.execute("BEGIN")
            records = list(debt_list_rows(db))
        if not all_records and hasattr(self, "borc_tree"):
            term = normalize_search_text(self.borc_tree._search_var.get())
            if term:
                records = [r for r in records if term in normalize_search_text(r[1])]
        if not records:
            return messagebox.showinfo("Borç Takip", "Listede döküm alınacak kayıt yok.", parent=self)
        amounts = [sum(cents(r[index]) for r in records)/100 for index in (2,3,4)]
        headings = ("Cari Ünvanı", "Toplam Borç (TL)", "Ödeme / Mahsup (TL)", "Kalan Borç (TL)", "Durum")
        summary = ("TOPLAM", *(invoice_money(amount) for amount in amounts), f"{len(records)} cari")
        formatted = [(name, invoice_money(debt), invoice_money(credit), invoice_money(remaining), status)
                     for cid,name,debt,credit,remaining,status in records]
        try:
            self._preview_then_save_pdf("Açık Borç Listesi", rows=[headings, *formatted, summary],
                                        print_dialog=print_dialog)
        except (OSError, ValueError, RuntimeError, ImportError) as error:
            messagebox.showerror("Borç Takip Raporu", str(error), parent=self)

    def refresh_borc_takip(self):
        if not hasattr(self, "borc_tree"):
            return
        visible = []
        tags = {}
        with connect() as db:
            for cid, name, debt, credit, remaining, status in debt_list_rows(db):
                if remaining <= 0.005:
                    tags[str(cid)] = "debt_pending_price"
                else:
                    tags[str(cid)] = "debt_partial" if credit > 0.005 else "debt_unpaid"
                visible.append((cid, name, f"{debt:,.2f}", f"{credit:,.2f}", f"{remaining:,.2f}", status))
        self.borc_tree._row_tags = tags
        self.fill_tree(self.borc_tree, visible)

    def _open_selected_debt_cari(self):
        sel = self.borc_tree.selection()
        if not sel:
            return messagebox.showinfo("Cari seçin", "Hareketlerini görmek için borç listesinden bir cari seçin.", parent=self)
        values = self.borc_tree.item(sel[0], "values")
        self._open_module(self.cari_tab)
        if hasattr(self, "cari_search"):
            self.cari_search.set("")
            with connect() as db:
                archived = db.execute("SELECT arsivli FROM cari WHERE id=?", (int(values[0]),)).fetchone()
            self.cari_arsiv_goster.set(bool(archived and archived[0]))
        self.refresh_cari()
        for item in self.cari_tree.get_children():
            if int(self.cari_tree.item(item, "values")[0]) == int(values[0]):
                self.cari_tree.selection_set(item); self.cari_tree.focus(item)
                self.show_cari_hareketleri()
                break

    def _build_alisveris_cari(self):
        page = self.alisveris_cari_tab
        bar = ttk.Frame(page); bar.pack(fill="x")
        ttk.Label(bar, text="Tedarikçi Cari | Alışveriş ve Ödemeler", font=("Segoe UI",16,"bold")).pack(side="left")
        ttk.Button(bar, text="Yeni Tedarikçi Cari", command=self.add_tedarikci_cari).pack(side="right")
        actions = ttk.Frame(page); actions.pack(fill="x", pady=(6, 2))
        ttk.Button(actions, text="Çarşı-Pazar Alışverişi Ekle", command=lambda: self.add_supplier_purchase("Çarşı-Pazar Alışverişi")).pack(side="left")
        ttk.Button(actions, text="Sanayi Alışverişi Ekle", command=lambda: self.add_supplier_purchase("Sanayi Alışverişi")).pack(side="left", padx=6)
        ttk.Button(actions, text="Tedarikçiye Ödeme Yap", command=lambda: self._offer_payment_receipt("movement", self.pay_supplier())).pack(side="left")
        ttk.Button(actions, text="Ödeme Makbuzları", command=self._supplier_payment_receipts).pack(side="left", padx=6)
        ttk.Button(actions, text="Listeyi Yenile", command=self.refresh_alisveris_cari).pack(side="right")
        summary = ttk.LabelFrame(page, text="Tedarikçiler", padding=5)
        summary.pack(fill="both", expand=True, pady=(5, 3))
        self.alisveris_tree = self._tree(
            summary, ("id", "cari", "aciklama", "borc", "alacak", "bakiye", "tarih"),
            ("ID", "Tedarikçi Cari", "Arama Açıklaması", "Toplam Alışveriş / Borç (TL)", "Yapılan Ödeme / Mahsup (TL)", "Kalan Borç (TL)", "Son İşlem"),
            (45, 300, 200, 175, 150, 150, 115), show_id=False,
            search_label="Tedarikçi veya malzeme ara:", print_button=False)
        self.alisveris_tree.configure(displaycolumns=("cari", "tarih", "borc", "alacak", "bakiye"), height=4)
        self.alisveris_tree.bind("<<TreeviewSelect>>", self._show_supplier_purchase_descriptions)
        details = ttk.LabelFrame(page, text="Tedarikçi işlem geçmişi", padding=5)
        details.pack(fill="both", expand=True, pady=(3, 5))
        self.supplier_detail_label = ttk.Label(details, text="İşlemleri görmek için bir tedarikçi seçin.", font=("Segoe UI",11,"bold"))
        self.supplier_detail_label.pack(anchor="w")
        filters = ttk.Frame(details); filters.pack(fill="x", pady=(5, 2))
        self.supplier_date_start = tk.StringVar(value="")
        self.supplier_date_end = tk.StringVar(value="")
        self.supplier_filter = tk.StringVar(value="Tümü")
        ttk.Label(filters, text="Başlangıç").pack(side="left")
        DateEntry(filters, textvariable=self.supplier_date_start, width=12).pack(side="left", padx=3)
        ttk.Label(filters, text="Bitiş").pack(side="left")
        DateEntry(filters, textvariable=self.supplier_date_end, width=12).pack(side="left", padx=3)
        kind = ttk.Combobox(filters, textvariable=self.supplier_filter, values=("Tümü", "Çarşı-Pazar", "Sanayi", "Ödeme / Alacak", "Diğer"), width=14, state="readonly")
        kind.pack(side="left", padx=3)
        kind.bind("<<ComboboxSelected>>", self._show_supplier_purchase_descriptions)
        ttk.Button(filters, text="Filtrele", command=self._show_supplier_purchase_descriptions).pack(side="left")
        ttk.Button(filters, text="Sıfırla", command=self._reset_supplier_filters).pack(side="left", padx=4)
        reports = ttk.Frame(details); reports.pack(fill="x", pady=3)
        ttk.Button(reports, text="Seçili Alışverişi Düzenle", command=self._edit_supplier_purchase).pack(side="left")
        ttk.Button(reports, text="PDF Dökümü", command=self._export_supplier_pdf).pack(side="left", padx=5)
        ttk.Button(reports, text="Excel Dökümü", command=self._export_supplier_excel).pack(side="left")
        ttk.Button(reports, text="Yazdır", command=lambda: self._export_supplier_pdf(print_dialog=True)).pack(side="left", padx=5)
        self.supplier_filter_label = ttk.Label(details, text="", foreground="#53645A")
        self.supplier_filter_label.pack(anchor="w", pady=2)
        self.supplier_detail_tree = self._tree(details,
            ("id", "tarih", "tur", "kategori", "aciklama", "odeme", "borc", "alacak", "bakiye"),
            ("ID", "İşlem Tarihi", "İşlem", "Kategori", "Alınan Malzeme / Hizmet ve Açıklama",
             "Ödeme Şekli", "Borç (TL)", "Yapılan Ödeme / Mahsup (TL)", "İşlem Sonrası Bakiye (TL)"),
            (45, 100, 80, 140, 285, 115, 100, 125, 140), show_id=False,
            search_label="İşlem açıklaması ara:", print_button=False)
        self.supplier_detail_tree.configure(height=7)
        self.supplier_detail_tree.bind("<Double-1>", self._edit_supplier_purchase)
        self.supplier_detail_tree.tag_configure("supplier_credit", background="#E5F4E8", foreground="#216438")
        self.supplier_detail_tree._on_search = self._supplier_detail_totals
        self._supplier_records = {}
        self._supplier_summaries = {}

    def add_tedarikci_cari(self):
        d=self.prompt("Yeni Tedarikçi Cari",[("unvan","Tedarikçi / Esnaf Ünvanı","entry",None),
            ("telefon","Telefon","entry",None),("notlar","Notlar","entry",None)])
        if not d:return
        unvan=(d["unvan"] or "").strip()
        if not unvan:return messagebox.showwarning("Eksik bilgi","Tedarikçi adı boş bırakılamaz.",parent=self)
        with connect() as c:
            if c.execute("SELECT id FROM cari WHERE unvan=? COLLATE NOCASE",(unvan,)).fetchone():
                return messagebox.showwarning("Kayıt mevcut","Bu ünvanla cari zaten kayıtlı.",parent=self)
            c.insert_shared("INSERT INTO cari(tur,unvan,telefon,vergi_no,notlar,created_at) VALUES(?,?,?,?,?,?)",
                ("Tedarikçi",unvan,d["telefon"],"",d["notlar"],datetime.now().strftime("%Y-%m-%d %H:%M:%S")))
        self._refresh_selected_module()
        messagebox.showinfo("Kaydedildi",f"{unvan} tedarikçi carisi oluşturuldu.",parent=self)

    def _supplier_choices(self):
        with connect() as c:
            rows=c.execute("SELECT id,unvan FROM cari WHERE tur='Tedarikçi' AND arsivli=0 ORDER BY unvan COLLATE NOCASE").fetchall()
        return [f"{r[0]} - {r[1]}" for r in rows]

    def add_supplier_purchase(self, category):
        choices=self._supplier_choices()
        if not choices:return messagebox.showinfo("Tedarikçi gerekli","Önce Yeni Tedarikçi Cari düğmesiyle tedarikçi oluşturun.",parent=self)
        d=self.prompt(category,[("tarih","Alışveriş tarihi (GG.AA.YYYY)","entry",None),
            ("cari","Tedarikçi cari","combo_search",choices),("aciklama","Mal / hizmet açıklaması","entry",None),
            ("belge","Fiş / fatura no (isteğe bağlı)","entry",None),("tutar","Toplam tutar (TL)","entry",None)], initial={"cari": next((x for x in choices if x.split(" - ",1)[0] == str(self._selected_supplier())), "")})
        if not d:return
        try:
            tarih=d["tarih"] or datetime.now().strftime("%Y-%m-%d"); datetime.strptime(tarih,"%Y-%m-%d")
            if d["cari"] not in choices:
                raise ValueError("Listeden tedarikçi seçin.")
            cari_id=int(d["cari"].split(" - ",1)[0]); tutar=parse_amount(d["tutar"])
            if tutar<=0:raise ValueError()
        except Exception:return messagebox.showerror("Hatalı bilgi","Tarih, tedarikçi ve tutarı kontrol edin.",parent=self)
        acik=(d["aciklama"] or "").strip()
        if not acik:
            return messagebox.showwarning("Açıklama gerekli", "Alınan malzemeyi veya hizmeti açıklayın.", parent=self)
        if str(d.get("belge") or "").strip():
            acik += " | Fiş/Fatura: " + d["belge"].strip()
        with connect() as c:
            if not c.execute("SELECT 1 FROM cari WHERE id=? AND tur='Tedarikçi' AND arsivli=0",(cari_id,)).fetchone():
                return messagebox.showerror("Cari bulunamadı","Seçilen tedarikçi bulunamadı.",parent=self)
            c.insert_shared("INSERT INTO hareket(tarih,cari_id,tur,kategori,aciklama,tutar,odeme_yontemi) VALUES(?,?,?,?,?,?,?)",
                (tarih,cari_id,"Borç",category,acik,tutar,"Vadeli"))
        self._refresh_selected_module()
        messagebox.showinfo("Alışveriş kaydedildi",f"{tutar:,.2f} TL alışveriş tedarikçi borcuna eklendi.",parent=self)

    def pay_supplier(self):
        choices=self._supplier_choices()
        if not choices:return messagebox.showinfo("Tedarikçi yok","Önce tedarikçi cari oluşturun.",parent=self)
        d=self.prompt("Tedarikçi Ödemesi",[("tarih","Ödeme tarihi (GG.AA.YYYY)","entry",None),
            ("cari","Tedarikçi cari","combo_search",choices),("tutar","Ödeme tutarı (TL)","entry",None),
            ("yontem","Ödeme yöntemi","combo",["Nakit","Banka Havalesi / EFT","Kredi Kartı"]),
            ("banka","Banka adı (banka ise)","entry",None),("aciklama","Açıklama","entry",None)], initial={"cari": next((x for x in choices if x.split(" - ",1)[0] == str(self._selected_supplier())), "")})
        if not d:return
        try:
            tarih=d["tarih"] or datetime.now().strftime("%Y-%m-%d"); datetime.strptime(tarih,"%Y-%m-%d")
            if d["cari"] not in choices:
                raise ValueError("Listeden tedarikçi seçin.")
            cari_id=int(d["cari"].split(" - ",1)[0]); tutar=parse_amount(d["tutar"])
            if tutar<=0:raise ValueError()
        except Exception:return messagebox.showerror("Hatalı bilgi","Tarih, cari ve ödeme tutarını kontrol edin.",parent=self)
        with connect() as c:
            bal=c.execute("""SELECT b.bakiye, b.unvan FROM cari_bakiye b
                JOIN cari c ON c.id=b.cari_id
                WHERE c.id=? AND c.tur='Tedarikçi' AND c.arsivli=0""",(cari_id,)).fetchone()
            if not bal or safe_float(bal[0])<=0.005:
                return messagebox.showwarning("Açık borç yok","Bu tedarikçinin ödenecek açık borcu bulunmuyor.",parent=self)
            if tutar>safe_float(bal[0])+0.005:
                return messagebox.showwarning("Tutar fazla",f"Ödeme kalan borcu aşamaz. Kalan borç: {safe_float(bal[0]):,.2f} TL",parent=self)
            name=bal[1]
            acik=(d["aciklama"] or f"{name} tedarikçi ödemesi").strip()
            payment_id = c.insert_shared("INSERT INTO hareket(tarih,cari_id,tur,kategori,aciklama,tutar,odeme_yontemi) VALUES(?,?,?,?,?,?,?)",
                (tarih,cari_id,"Alacak","Tedarikçi Ödemesi",acik,tutar,d["yontem"])).lastrowid
            c.insert_shared("INSERT INTO hareket(tarih,cari_id,tur,kategori,aciklama,tutar,odeme_yontemi) VALUES(?,?,?,?,?,?,?)",
                (tarih,cari_id,"Gider","Alışveriş Ödemesi",acik,tutar,d["yontem"]))
            if d["yontem"]=="Nakit":
                c.insert_shared("INSERT INTO nakit_kasa(tarih,yon,kaynak,aciklama,tutar,kullanici) VALUES(?,?,?,?,?,?)",
                    (tarih,"Para Çıkışı","Tedarikçi Ödemesi",acik,tutar,getattr(self,"current_user",{}).get("username","")))
            else:
                c.insert_shared("INSERT INTO banka_hareket(tarih,banka,hesap,yon,aciklama,tutar) VALUES(?,?,?,?,?,?)",
                    (tarih,d["banka"] or "Banka","", "Para Çıkışı",acik,tutar))
        self._refresh_selected_module()
        messagebox.showinfo("Ödeme kaydedildi",f"{tutar:,.2f} TL ödeme kaydedildi; tedarikçi cari borcu düşürüldü.",parent=self)
        return payment_id

    def _selected_supplier(self):
        selection = self.alisveris_tree.selection()
        if not selection:
            return None
        values = self.alisveris_tree.item(selection[0], "values")
        return int(values[0]) if values else None

    def _reset_supplier_filters(self):
        self.supplier_date_start.set("")
        self.supplier_date_end.set("")
        self.supplier_filter.set("Tümü")
        self.supplier_detail_tree._search_var.set("")
        self._show_supplier_purchase_descriptions()

    def _supplier_detail_totals(self, rows):
        debt = sum((Decimal(normalize_amount_text(r[6])) for r in rows), Decimal(0))
        paid = sum((Decimal(normalize_amount_text(r[7])) for r in rows), Decimal(0))
        self.supplier_filter_label.configure(text=(
            f"Listelenen: {len(rows)} işlem  |  Borç: {invoice_money(debt)} TL  |  "
            f"Ödeme / Alacak: {invoice_money(paid)} TL  |  Bakiye: her işlem sonrası tüm cari hareketleri içerir."))

    def _show_supplier_purchase_descriptions(self, _event=None):
        if not hasattr(self, "supplier_detail_tree"):
            return
        supplier_id = self._selected_supplier()
        summary = self._supplier_summaries.get(supplier_id)
        if not summary:
            self.supplier_detail_label.configure(text="İşlemleri görmek için bir tedarikçi seçin.")
            self.fill_tree(self.supplier_detail_tree, [])
            return
        name, debt, paid, balance = summary
        self.supplier_detail_label.configure(text=(
            f"{name}  |  Toplam Borç: {invoice_money(debt)} TL  |  "
            f"Ödenen / Alacak: {invoice_money(paid)} TL  |  Kalan Borç: {invoice_money(balance)} TL"))
        try:
            start = normalize_date(self.supplier_date_start.get())
            end = normalize_date(self.supplier_date_end.get())
            if start and end and start > end:
                raise ValueError("Başlangıç bitişten sonra olamaz.")
        except ValueError as exc:
            self.fill_tree(self.supplier_detail_tree, [])
            if _event is None:
                messagebox.showwarning("Tarih aralığı", str(exc), parent=self)
            return
        records = supplier_history_rows(self._supplier_records.get(supplier_id, ()), start, end, self.supplier_filter.get())
        self.supplier_detail_tree._row_tags = {str(r[0]): "supplier_credit" for r in records if r[2] == "Alacak"}
        self.fill_tree(self.supplier_detail_tree, [
            (*r[:2], "Ödeme" if r[2] == "Alacak" and r[3] == "Tedarikçi Ödemesi" else r[2], *r[3:6],
             *(invoice_money(v) for v in r[6:])) for r in records])

    def _supplier_export_rows(self):
        supplier_id = self._selected_supplier()
        if supplier_id not in self._supplier_summaries:
            messagebox.showinfo("Tedarikçi seçin", "Önce bir tedarikçi seçin.", parent=self)
            return None
        tree = self.supplier_detail_tree
        rows = [tuple(tree.item(item, "values")[1:]) for item in tree.get_children()]
        if not rows:
            messagebox.showinfo("Kayıt yok", "Listelenen işlem bulunmuyor.", parent=self)
            return None
        name = self._supplier_summaries[supplier_id][0]
        headings = tuple(tree.heading(col, "text") for col in tree["columns"][1:])
        return name, headings, rows

    def _export_supplier_pdf(self, *, print_dialog=False):
        result = self._supplier_export_rows()
        if result is None:
            return
        name, headings, rows = result
        totals = tuple(invoice_money(sum((Decimal(normalize_amount_text(r[i])) for r in rows), Decimal(0))) for i in (5, 6))
        footer = ("", "", "", "LİSTELENEN İŞLEM TOPLAMI", "", *totals, "")
        self._print_report_rows("Tedarikçi Ekstresi - " + name, [headings, *rows, footer], print_dialog=print_dialog)

    def _export_supplier_excel(self):
        result = self._supplier_export_rows()
        if result is None:
            return
        name, headings, rows = result
        try:
            from openpyxl import Workbook
            from openpyxl.styles import Font, PatternFill, Alignment
            workbook = Workbook()
            sheet = workbook.active
            sheet.title = "Tedarikçi Ekstresi"
            sheet.append(["HOYTAŞ | " + name])
            sheet.row_dimensions[1].height = 24
            sheet.append(list(headings))
            for row in rows:
                sheet.append([*row[:5], *(float(Decimal(normalize_amount_text(v))) for v in row[5:])])
            for record in sheet.iter_rows():
                for cell in record:
                    if cell.data_type == "f":
                        cell.data_type = "s"
                    if cell.row == 2:
                        cell.fill = PatternFill("solid", fgColor="174D30")
                        cell.font = Font(bold=True, color="FFFFFF")
                    if cell.row >= 3 and cell.column >= 6:
                        cell.number_format = "#,##0.00"
                    if cell.row >= 3 and cell.column == 4:
                        cell.alignment = Alignment(wrap_text=True, vertical="top")
            for col, width in zip("ABCDEFGH", (15, 13, 27, 65, 24, 18, 18, 23)):
                sheet.column_dimensions[col].width = width
            sheet.freeze_panes = "A3"
            sheet.auto_filter.ref = f"A2:H{sheet.max_row}"
            sheet.append(["", "", "", "LİSTELENEN İŞLEM TOPLAMI", "",
                          *[sum(float(Decimal(normalize_amount_text(r[i]))) for r in rows) for i in (5, 6)], ""])
            for cell in sheet[sheet.max_row]:
                cell.font = Font(bold=True, color="174D30")
                if cell.column in (6, 7):
                    cell.number_format = "#,##0.00"
            fit_description_columns(sheet, header_row=2)
            prepare_cari_excel_print_layout(workbook, os.path.join(APP_DIR, "hoytas_logo.png"))
            sheet.page_setup.orientation = sheet.ORIENTATION_LANDSCAPE
            sheet.page_setup.fitToHeight = 0
            sheet.print_title_rows = "1:2"
            from hybrid_report_style import report_sheet
            report_sheet(sheet, header_row=2)
            if not self._preview_excel(workbook, self):
                return
            path = filedialog.asksaveasfilename(parent=self, title="Tedarikçi Ekstresi Excel Kaydet",
                defaultextension=".xlsx", filetypes=[("Excel çalışma kitabı", "*.xlsx")],
                initialfile=self._report_filename("Tedarikçi Ekstresi", ".xlsx", name))
            if path:
                workbook.save(path)
        except (ImportError, OSError, ValueError) as exc:
            messagebox.showerror("Excel oluşturulamadı", str(exc), parent=self)

    def _edit_supplier_purchase(self, event=None):
        tree = self.supplier_detail_tree
        if event is not None:
            item = tree.identify_row(event.y)
            if not item or tree.identify_region(event.x, event.y) != "cell":
                return "break"
            tree.selection_set(item)
        selected = tree.selection()
        if not selected:
            return messagebox.showinfo("İşlem seçin", "Önce düzenlenecek alışverişi seçin.", parent=self)
        rid = int(tree.item(selected[0], "values")[0])
        supplier_id = self._selected_supplier()
        categories = ("Çarşı-Pazar Alışverişi", "Sanayi Alışverişi")
        with connect() as db:
            old = db.execute("SELECT tarih,kategori,aciklama,tutar FROM hareket WHERE id=? AND cari_id=? AND tur='Borç' AND kategori IN (?,?)",
                             (rid, supplier_id, *categories)).fetchone()
        if old is None:
            messagebox.showinfo("Bağlı işlem", "Ödeme ve diğer bağlı hareketler kendi kayıt ekranlarından düzeltilmelidir; kasa/banka kayıtları korunur.", parent=self)
            return "break"
        fields = [("tarih", "Alışveriş tarihi (GG.AA.YYYY)", "entry", None),
                  ("kategori", "Alışveriş türü", "combo", list(categories)),
                  ("aciklama", "Malzeme / hizmet açıklaması", "entry", None),
                  ("tutar", "Toplam tutar (TL)", "entry", None)]
        data = self.prompt("Tedarikçi alışverişini düzenle", fields, initial=dict(zip(("tarih", "kategori", "aciklama", "tutar"), old)))
        if not data:
            return "break"
        try:
            day = normalize_date(data["tarih"])
            amount = parse_amount(data["tutar"])
            description = data["aciklama"].strip()
            if not day or not description or amount <= 0 or data["kategori"] not in categories:
                raise ValueError("Tarih, açıklama, alışveriş türü ve pozitif tutar gereklidir.")
            with connect() as db:
                db.execute("BEGIN IMMEDIATE")
                current = db.execute("SELECT tarih,kategori,aciklama,tutar FROM hareket WHERE id=? AND cari_id=? AND tur='Borç'", (rid, supplier_id)).fetchone()
                if current != old or record_is_posted(db, "hareket", rid) or is_managed_cheque_movement(db, rid):
                    raise ValueError("Kayıt değişmiş veya başka bir işleme bağlı. Ekranı yenileyin.")
                db.execute("UPDATE hareket SET tarih=?, kategori=?, aciklama=?, tutar=? WHERE id=?",
                           (day, data["kategori"], description, amount, rid))
            self.refresh_alisveris_cari()
        except (ValueError, sqlite3.Error) as exc:
            messagebox.showerror("Alışveriş düzenlenemedi", str(exc), parent=self)
        return "break"

    def refresh_alisveris_cari(self):
        if not hasattr(self, "supplier_detail_tree"):
            return
        with connect() as db:
            suppliers = db.execute("""SELECT b.cari_id,b.unvan,b.toplam_borc,b.toplam_alacak,b.bakiye
                FROM cari_bakiye b JOIN cari c ON c.id=b.cari_id
                WHERE b.tur='Tedarikçi' AND c.arsivli=0 ORDER BY b.unvan COLLATE NOCASE,b.cari_id""").fetchall()
            rows = db.execute("""SELECT h.cari_id,h.id,h.tarih,h.tur,COALESCE(h.kategori,''),
                COALESCE(h.aciklama,''),COALESCE(h.odeme_yontemi,''),h.tutar
                FROM hareket h JOIN cari c ON c.id=h.cari_id
                WHERE c.tur='Tedarikçi' AND c.arsivli=0 AND h.tur IN ('Borç','Alacak')
                ORDER BY h.cari_id,h.tarih,h.id""").fetchall()
        records = {}
        for supplier_id, *record in rows:
            records.setdefault(supplier_id, []).append(record)
        self._supplier_records = records
        self._supplier_summaries = {sid: (name, debt, paid, balance) for sid,name,debt,paid,balance in suppliers}
        self.fill_tree(self.alisveris_tree, [
            (sid, name, " ".join(str(r[4]) for r in records.get(sid, ())),
             invoice_money(debt), invoice_money(paid), invoice_money(balance),
             records[sid][-1][1] if records.get(sid) else "")
            for sid,name,debt,paid,balance in suppliers])
        self._show_supplier_purchase_descriptions()

    def _build_hareket(self):
        bar = ttk.Frame(self.hareket_tab); bar.pack(fill="x")
        ttk.Label(bar, text="Gelir / Gider Kayıtları", font=("Segoe UI", 16, "bold")).pack(side="left")
        ttk.Button(bar, text="Yeni Hareket Ekle", command=self.add_hareket).pack(side="right")
        self.hareket_tree = self._tree(self.hareket_tab, ("id","tarih","tur","kategori","cari","aciklama","tutar","odeme"),
            ("ID","Tarih","Tür","Kategori","Cari","Açıklama","Tutar (TL)","Ödeme"), (50,95,80,105,155,300,105,90), show_id=False)
        row=ttk.Frame(self.hareket_tab); row.pack(fill="x",pady=8)
        ttk.Button(row,text="Seçili Kaydı Düzenle",command=lambda:self.edit_selected(self.hareket_tree,"hareket")).pack(side="left")
        ttk.Button(row, text="Seçili Kaydı Sil", command=lambda: self.delete_selected(self.hareket_tree,"hareket")).pack(side="right")

    def _build_cek(self):
        bar = ttk.Frame(self.cek_tab); bar.pack(fill="x")
        ttk.Label(bar, text="Alınan / Verilen Çekler", font=("Segoe UI", 16, "bold")).pack(side="left")
        ttk.Button(bar, text="Çek Girişi", command=lambda:self.open_cheque_bordro("Alınan")).pack(side="right")
        ttk.Button(bar, text="Kendi Çekimizi Ver", command=lambda:self.open_cheque_bordro("Verilen")).pack(side="right",padx=8)
        filters = ttk.Frame(self.cek_tab)
        filters.pack(fill="x", pady=(4, 8))
        self.cheque_view = tk.StringVar(self.cek_tab, "all")
        for label, value in (("Tüm Çekler", "all"), ("Kendi Çeklerimiz", "own"),
                             ("Tahsildeki Çekler", "collection"), ("Portföydeki Çekler", "portfolio")):
            ttk.Radiobutton(filters, text=label, value=value, variable=self.cheque_view,
                            command=self._change_cheque_view).pack(side="left", padx=(0, 12))
        reports = ttk.Frame(self.cek_tab)
        reports.pack(fill="x", pady=(0, 8))
        for title in CHEQUE_STATUS_REPORTS:
            ttk.Button(reports, text=title.removesuffix(" Dökümü") + " PDF",
                       command=lambda report=title: self.export_pdf_report(report)).pack(side="left", padx=(0, 6))
        self.cek_tree = self._tree(self.cek_tab, ("id","yon","banka","cek_no","taraf","vade","tutar","durum","notlar"),
            ("ID","Yön","Banka","Çek No","Keşideci / Lehtar","Vade","Tutar (TL)","Durum","Notlar"), (50,100,130,120,220,110,120,110,250))
        row=ttk.Frame(self.cek_tab); row.pack(fill="x",pady=8)
        ttk.Button(row,text="Seçili Çeki Düzenle",command=lambda:self.edit_selected(self.cek_tree,"cek")).pack(side="left")
        ttk.Button(row,text="Çek İşlemi",command=self.cheque_status_action).pack(side="left",padx=8)
        self._action_menu(row,"Çek Takibi",[("Vade Takvimi",lambda:management.cheque_calendar(self,sys.modules[__name__])),("Çek Geçmişi",lambda:management.cheque_history(self,sys.modules[__name__]))]).pack(side="left",padx=5)
        ttk.Button(row,text="Alınan Çekler PDF",command=lambda:self.export_pdf_report("Alınan Çekler Dökümü")).pack(side="left",padx=(8,0))
        ttk.Button(row,text="Verilen Çekler PDF",command=lambda:self.export_pdf_report("Verilen Çekler Dökümü")).pack(side="left",padx=(8,0))
        ttk.Button(row, text="Seçili Çeki Sil", command=lambda: self.delete_selected(self.cek_tree,"cek")).pack(side="right")

    def open_cheque_bordro(self, direction, cari_context=None):
        from hybrid_cheque_bordro import show_bordro
        return show_bordro(self,sys.modules[__name__],direction,cari_context)

    def cheque_status_action(self):
        from hybrid_cheque_bordro import allowed_actions, is_bordro, transition, verify_legacy_bordro
        selected=self.cek_tree.selection()
        if not selected:
            return messagebox.showinfo("Çek seçin","Önce bir çek seçin.",parent=self)
        rid=int(self.cek_tree.item(selected[0],"values")[0])
        with connect() as db:
            row=db.execute("SELECT yon,durum,notlar FROM cek WHERE id=?",(rid,)).fetchone()
            names=[f"{i} - {n}" for i,n in db.execute("SELECT id,unvan FROM cari WHERE COALESCE(arsivli,0)=0 ORDER BY unvan")]
        if not row:
            return messagebox.showinfo("Çek bulunamadı","Listeyi yenileyin.",parent=self)
        if not is_bordro(row[2]):
            if not messagebox.askyesno("Eski çek bağlantısı","Cari bağlantısı doğrulanabiliyorsa çek yeni işlem sistemine bağlanır. Tutarlar değişmez. Devam edilsin mi?",parent=self):
                return
            try:
                with connect() as db:
                    db.execute("BEGIN IMMEDIATE")
                    verify_legacy_bordro(db,rid)
                    row=db.execute("SELECT yon,durum,notlar FROM cek WHERE id=?",(rid,)).fetchone()
            except (ValueError,sqlite3.Error) as error:
                return messagebox.showwarning("Çek bağlantısı doğrulanamadı",str(error),parent=self)
            self._refresh_selected_module()
        options=allowed_actions(row[0],row[1])
        if not options:
            return messagebox.showinfo("Tamamlanmış çek","Bu çekin işlemi tamamlandı.",parent=self)
        d=self.prompt("Çek İşlemi",[
            ("durum","İşlem","combo",list(options)),("tarih","İşlem tarihi (GG.AA.YYYY)","entry",None),
            ("banka","Banka (tahsilat/ödeme için)","entry",None),("hesap","Banka hesabı","entry",None),
            ("cari","Ciro edilecek cari (sadece ciro)","combo_search",[NO_CUSTOMER_SELECTION]+names)])
        if not d: return
        try:
            with connect() as db:
                db.execute("BEGIN IMMEDIATE")
                target=resolve_customer_id(db,d["cari"],allowed_types=None) if d["durum"]=="Ciro Edildi" else None
                transition(db,rid,row[1],d["durum"],normalize_date(d["tarih"] or date.today().isoformat()),
                           bank=d["banka"],account=d["hesap"],target=target)
        except (ValueError,sqlite3.Error) as error:
            return messagebox.showerror("Çek işlemi yapılamadı",str(error),parent=self)
        self._refresh_selected_module()

    def _change_cheque_view(self):
        with connect() as db:
            self._refresh_cheque_view(db)

    def _refresh_cheque_view(self, db):
        rows = db.execute("""SELECT id,yon,COALESCE(banka,'') ||
            CASE WHEN COALESCE(banka_kodu,'')='' THEN '' ELSE ' (' || banka_kodu || ')' END,
            cek_no,COALESCE((SELECT unvan FROM cari WHERE cari.id=cek.cari_id),kesideci_lehtar),
            vade,printf('%.2f',tutar),durum,COALESCE(notlar,'') FROM cek ORDER BY vade,id""")
        view = self.cheque_view.get()
        self.fill_tree(self.cek_tree, (row for row in rows if cheque_matches_view(row[1], row[7], view)))

    def _build_stok(self):
        bar = ttk.Frame(self.stok_tab); bar.pack(fill="x")
        ttk.Label(bar, text="Stok / Depo", font=("Segoe UI", 16, "bold")).pack(side="left")
        ttk.Button(bar, text="Stok Kalemi Ekle", command=self.add_stok).pack(side="right")
        self.stok_tree = self._tree(self.stok_tab, ("id","kod","ad","birim","miktar","fiyat","deger"),
            ("ID","Kod","Malzeme","Birim","Miktar","Birim Fiyat","Stok Değeri (TL)"), (50,100,260,90,110,130,150))
        row=ttk.Frame(self.stok_tab); row.pack(fill="x",pady=8)
        ttk.Button(row,text="Seçili Kalemi Düzenle",command=lambda:self.edit_selected(self.stok_tree,"stok")).pack(side="left")
        ttk.Button(row, text="Seçili Kalemi Sil", command=lambda: self.delete_selected(self.stok_tree,"stok")).pack(side="right")

    def show_personel_karti(self, event=None):
        selected = self.personel_tree.selection()
        if not selected:
            return messagebox.showinfo("Personel seçin", "Önce bir personel seçin.", parent=self)
        personel_id, name = self.personel_tree.item(selected[0], "values")[:2]
        personel_id = int(personel_id)
        win = workspace_window(self)
        win.title(f"Personel Kartı - {name}")
        win.geometry("940x460")
        win.transient(self)
        bar = ttk.Frame(win, padding=8)
        bar.pack(fill="x")
        payment = ttk.Frame(win, padding=(8, 0, 8, 8))
        payment.pack(fill="x")
        iban_value = tk.StringVar(win)
        ttk.Label(payment, text="IBAN").pack(side="left", padx=(0, 6))
        ttk.Entry(payment, textvariable=iban_value, width=30, state="readonly").pack(side="left")
        def copy_payment_iban():
            win.clipboard_clear()
            win.clipboard_append(iban_value.get())

        copy_iban = ttk.Button(payment, text="IBAN'ı Kopyala", command=copy_payment_iban)
        copy_iban.pack(side="left", padx=6)
        balance = ttk.Label(win, wraplength=720)
        balance.pack(fill="x", padx=8, pady=(0, 8))
        tree = self._tree(win, ("id", "tarih", "tur", "donem", "tutar", "yontem", "aciklama"),
                          ("ID", "Tarih", "İşlem Türü", "Dönem", "Tutar TL", "Ödeme Yöntemi", "Açıklama"),
                          (55, 95, 115, 95, 100, 120, 240))

        def refresh():
            with connect() as db:
                advances = db.execute(ADVANCE_BALANCES +
                    " AND a.personel_id=? GROUP BY a.id", (personel_id,)).fetchall()
                account = db.execute("""SELECT p.ad, COALESCE(o.iban,'') FROM personel p
                    LEFT JOIN personel_odeme_bilgisi o ON o.personel_id=p.id WHERE p.id=?""",
                    (personel_id,)).fetchone()
                rows = db.execute("""SELECT id,tarih,COALESCE(islem_turu,'Maaş'),donem,
                    printf('%.2f',tutar),COALESCE(yontem,''),
                    CASE WHEN avans_id IS NULL THEN COALESCE(aciklama,'')
                         ELSE 'Avans #' || avans_id || ' · ' || COALESCE(aciklama,'') END
                    FROM maas_odeme WHERE personel_id=? ORDER BY tarih,id""", (personel_id,)).fetchall()
            if account:
                win.title(f"Personel Kartı - {account[0]}")
                iban_value.set(account[1])
            copy_iban.state(["!disabled"] if iban_value.get() else ["disabled"])
            balance.configure(text=advance_summary(advances))
            offset_button.state(["!disabled"] if any(row[3] > 0 for row in advances) else ["disabled"])
            self.fill_tree(tree, rows)

        def edit_payment():
            self.edit_personel_payment(personel_id)
            refresh()

        ttk.Button(payment, text="Ad Soyad / IBAN Düzenle", command=edit_payment).pack(side="left")

        def add(kind):
            self.add_maas_odeme(personel_id, kind)
            refresh()

        for label, kind in (("Maaş Öde", "Maaş"), ("Avans Ver", "Nakit Avans"), ("Mesai", "Mesai"), ("Kesinti", "Kesinti")):
            ttk.Button(bar, text=label, command=lambda selected_kind=kind: add(selected_kind)).pack(side="left", padx=(0, 6))
        def offset_advance():
            self.add_advance_offset(personel_id)
            refresh()

        offset_button = ttk.Button(bar, text="Avansı Maaştan Düş", command=offset_advance)
        offset_button.pack(side="left", padx=(0, 6))
        ttk.Button(bar, text="Puantaj", command=lambda: self.show_puantaj(personel_id, refresh)).pack(side="left")
        ttk.Button(bar, text="Yenile", command=refresh).pack(side="right")
        tree._undo_table = "maas_odeme"
        tree._after_undo = refresh
        self._adapt_action_rows(win)
        refresh()

    def show_puantaj(self, personel_id=None, after_change=None):
        win = workspace_window(self)
        win.title("HOYTAŞ Finans | Personel Puantajı")
        win.geometry("1150x620")
        win.minsize(900, 530)
        first = date.today().replace(day=1)
        week = 0
        selected = None
        loaded_form = None
        roster = {}
        daily = {}
        approved = {}
        draft_rates = {}
        rate = tk.StringVar(win)
        paid_days = tk.StringVar(win, "30")
        status = tk.StringVar(win, "Çalıştı")
        schedules = {"Kış 08.00–18.00": ("08:00", "18:00"),
                     "Yaz 07.00–17.00": ("07:00", "17:00")}
        schedule = tk.StringVar(win, next(iter(schedules)))
        default_start, default_end = schedules[schedule.get()]
        start = tk.StringVar(win, default_start)
        end = tk.StringVar(win, default_end)
        pause = tk.StringVar(win, "0")
        normal_hours = "10"
        manual = tk.StringVar(win)
        current_day = tk.StringVar(win, "Tablodan bir gün seçin")
        inline_entry = None
        period_label = tk.StringVar(win)
        summary = tk.StringVar(win)
        sync_notice = tk.StringVar(win)
        preview = tk.StringVar(win)
        statuses = ("Çalıştı", "İzin", "Devamsız", "Tatil")
        sunday_header, sunday_cell = "#653A91", "#EDE1FA"
        colors = {"Çalıştı": "#E2F3E5", "İzin": "#FFF0C6", "Devamsız": "#FADEE1", "Tatil": "#E9EDF3"}

        root = ttk.Frame(win, padding=14)
        root.pack(fill="both", expand=True)
        toolbar = ttk.Frame(root)
        toolbar.pack(fill="x", pady=(0, 12))
        ttk.Label(toolbar, text="Personel Puantajı", font=("Segoe UI", 19, "bold")).pack(side="left")
        schedule_box = ttk.Combobox(toolbar, textvariable=schedule, values=tuple(schedules),
                                    state="readonly", width=19)
        schedule_box.pack(side="right")
        ttk.Label(toolbar, text="Çalışma düzeni").pack(side="right", padx=8)
        body = ttk.Frame(root)
        body.pack(fill="both", expand=True)
        panel = ttk.LabelFrame(body, text="Günlük Puantaj", padding=12)
        panel.pack(side="right", fill="y", padx=(12, 0))
        left = ttk.Frame(body)
        left.pack(side="left", fill="both", expand=True)
        navigation = ttk.Frame(left)
        navigation.pack(fill="x", pady=(0, 6))
        grid_area = ttk.Frame(left)
        grid_area.pack(fill="both", expand=True)
        ttk.Label(left, text="Mesai saatini yazıp Enter’a basın. Pazar günü Durum’dan Çalıştı’yı seçip kaydedin.").pack(
            before=grid_area, anchor="w", pady=(0, 5))
        canvas = tk.Canvas(grid_area, highlightthickness=0, background="white")
        scroll = ttk.Scrollbar(grid_area, orient="vertical", command=canvas.yview)
        scroll.pack(side="right", fill="y")
        canvas.pack(side="left", fill="both", expand=True)
        canvas.configure(yscrollcommand=scroll.set)
        grid = tk.Frame(canvas, background="white")
        grid_window = canvas.create_window(0, 0, window=grid, anchor="nw")
        grid.bind("<Configure>", lambda event: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.bind("<Configure>", lambda event: canvas.itemconfigure(grid_window, width=event.width))

        monthly = ttk.LabelFrame(left, text="Aylık Özet", padding=10)
        monthly.pack(fill="x", pady=(10, 0))
        ttk.Label(monthly, textvariable=summary, wraplength=620, justify="left").pack(anchor="w")
        ttk.Label(monthly, textvariable=sync_notice, foreground="#815500").pack(anchor="w")
        settings = ttk.Frame(monthly)
        settings.pack(fill="x", pady=(8, 0))
        ttk.Label(settings, text="Saatlik mesai ücreti (TL)").pack(side="left")
        rate_entry = ttk.Entry(settings, textvariable=rate, width=7)
        rate_entry.pack(side="left", padx=5)
        daily_settings = ttk.Frame(monthly)
        daily_settings.pack(fill="x", pady=(5, 0))
        ttk.Label(daily_settings, text="Günlük ücret için maaş gün böleni").pack(side="left")
        paid_days_entry = ttk.Entry(daily_settings, textvariable=paid_days, width=7)
        paid_days_entry.pack(side="left", padx=5)

        ttk.Label(panel, textvariable=current_day, font=("Segoe UI", 11, "bold"),
                  wraplength=210).pack(anchor="w", pady=(0, 10))
        fields = ttk.Frame(panel)
        fields.pack(fill="x")
        time_fields = []
        for row, (title, variable) in enumerate((
            ("Durum", status), ("Başlangıç (SS:DD)", start), ("Bitiş (SS:DD)", end),
            ("Mola (dk)", pause),
            ("Manuel mesai (saat)", manual),
        )):
            field_label = ttk.Label(fields, text=title)
            field_label.grid(row=row, column=0, sticky="w", pady=5)
            if variable is status:
                widget = ttk.Combobox(fields, textvariable=variable, values=statuses, state="readonly", width=17)
            else:
                widget = ttk.Entry(fields, textvariable=variable, width=13)
            widget.grid(row=row, column=1, padx=(6, 0), sticky="ew")
            if variable is status:
                status_box = widget
            if variable is not status:
                time_fields.extend((field_label, widget))
            if variable is manual:
                manual_entry = widget
        time_hint = ttk.Label(fields, text="Normal çalışma süresi 10 saat.\nMesai yoksa boş bırakın.")
        time_hint.grid(row=5, column=0, columnspan=2, sticky="w", pady=(4, 0))
        time_fields.append(time_hint)
        ttk.Label(panel, textvariable=preview, wraplength=210).pack(anchor="w", pady=12)

        def minutes(value):
            hours, remainder = divmod(value, 60)
            if not remainder:
                return f"{hours} sa"
            return f"{hours} sa {remainder} dk" if hours else f"{remainder} dk"

        def day_range():
            return monthrange(first.year, first.month)[1]

        def month_key():
            return first.strftime("%Y-%m")

        def totals(pid):
            return puantaj_aylik_toplamlar([row for (employee, _), row in daily.items() if employee == pid])

        def show_summary(*_):
            if not selected:
                summary.set("Aylık özeti görmek için bir personel seçin.")
                return
            pid = selected[0]
            worked, leave, absent, net, overtime, sundays = totals(pid)
            name, salary = roster[pid]
            known = approved.get(pid)
            hourly = None
            if known:
                salary, divisor, multiplier, amount, saved_hourly = known
                amount = Decimal(str(amount))
                try:
                    hourly = (Decimal(saved_hourly) if saved_hourly is not None
                              else puantaj_mesai_saat_ucreti(salary, divisor, multiplier))
                except (ValueError, ArithmeticError):
                    pass
            else:
                try:
                    hourly = puantaj_girilen_saat_ucreti(rate.get())
                    amount = puantaj_girilen_mesai_tutari(hourly, overtime)
                except (ValueError, ArithmeticError):
                    amount = None

            def tl(value):
                rounded = Decimal(str(value)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
                return f"{rounded:,.2f}".translate(str.maketrans(",.", ".,")) + " TL"

            def rate_label(divisor, unit):
                try:
                    return tl(puantaj_ucret_bol(salary, divisor)) + f" / {unit}"
                except (ValueError, ArithmeticError):
                    return "—"

            if amount is None and overtime:
                payment = "Aylık mesai tutarı için saatlik mesai ücretini girin."
            else:
                amount = amount if amount is not None else Decimal(0)
                label = "Onaylı fazla mesai" if known else "Aylık fazla mesai ücreti"
                formula = ""
                if hourly is not None and overtime:
                    displayed_rate = hourly.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
                    displayed_total = (displayed_rate * overtime / 60).quantize(
                        Decimal("0.01"), rounding=ROUND_HALF_UP)
                    equals = "=" if displayed_total == amount else "≈"
                    formula = f"{tl(hourly)} / sa × {minutes(overtime)} {equals} "
                payment = f"{label}: {formula}{tl(amount)}\nMaaş + mesai {tl(Decimal(str(salary)) + amount)}"
            summary.set(
                f"{name}  ·  Aylık maaş {tl(salary)}\n"
                f"Toplam çalışma {minutes(net)}  ·  Fazla mesai {minutes(overtime)}\n"
                f"Çalışma {worked} gün  ·  İzin {leave} gün  ·  Devamsızlık {absent} gün\n"
                f"Günlük ücret {rate_label(paid_days.get(), 'gün')}  ·  Pazar çalışması {sundays} gün\n"
                f"{payment}"
            )
            approve_button.configure(state="disabled" if known or not overtime or amount is None else "normal")
            revoke_button.configure(state="normal" if known else "disabled")

        def sunday_selected():
            return selected is not None and first.replace(day=selected[1]).weekday() == 6

        def daily_status():
            if sunday_selected() and status.get() == "Çalıştı":
                return PAZAR_CALISMASI
            return status.get()

        def daily_durations():
            state = daily_status()
            override = puantaj_manuel_mesai(manual.get()) if state == "Çalıştı" else None
            durations = puantaj_sureleri(state, start.get(), end.get(), pause.get(), normal_hours, override or 0)
            return durations, override

        def daily_preview(*_):
            locked = selected and selected[0] in approved
            is_sunday = sunday_selected()
            for widget in time_fields:
                if is_sunday:
                    widget.grid_remove()
                else:
                    widget.grid()
            state = "disabled" if locked or daily_status() != "Çalıştı" else "normal"
            manual_entry.configure(state=state)
            if inline_entry is not None:
                inline_entry.configure(state=state)
            if is_sunday:
                preview.set("Pazar çalışması" if daily_status() == PAZAR_CALISMASI else "")
                return
            try:
                (_, _, net, overtime), _ = daily_durations()
                preview.set(f"Net çalışma {minutes(net)}\nFazla mesai {minutes(overtime)}")
            except ValueError as error:
                preview.set(str(error))
            except ArithmeticError:
                preview.set("Saatleri ve mola süresini kontrol edin.")

        def form_state():
            return tuple(v.get() for v in (status, start, end, pause, manual, rate, paid_days))

        def choose(pid, day, *, focus_cell=False):
            nonlocal selected, loaded_form
            previous_pid = selected[0] if selected else None
            if previous_pid is not None and previous_pid != pid:
                if previous_pid not in approved:
                    draft_rates[previous_pid] = rate.get()
            selected = (pid, day)
            if previous_pid != pid:
                rate.set(draft_rates.get(pid, ""))
            current_day.set(f"{roster[pid][0]} · {first.replace(day=day):%d.%m.%Y}")
            row = daily.get(selected)
            default_start, default_end = schedules[schedule.get()]
            is_sunday = first.replace(day=day).weekday() == 6
            if row and row[0] == "Çalıştı" and not is_sunday:
                values = (*row[:3], str(row[3]))
            else:
                chosen_status = row[0] if row and row[0] != PAZAR_CALISMASI else "Çalıştı"
                values = (chosen_status, default_start, default_end, "0")
            for variable, value in zip((status, start, end, pause), values):
                variable.set(value)
            stored_minutes = (row[7] if row[7] is not None else row[6]) if row else 0
            manual.set(str(Decimal(stored_minutes) / 60).replace(".", ",") if stored_minutes else "")
            locked = pid in approved
            if locked:
                rate.set(approved[pid][4] or "")
            rate_entry.configure(state="readonly" if locked else "normal")
            paid_days_entry.configure(state="readonly" if locked else "normal")
            status_box.configure(state="disabled" if locked else "readonly")
            save_button.configure(state="disabled" if locked else "normal")
            delete_button.configure(state="normal" if row and not locked else "disabled")
            show_summary()
            render()
            loaded_form = form_state()
            if focus_cell and is_sunday and not locked:
                status_box.focus_set()
            elif focus_cell and inline_entry is not None:
                inline_entry.focus_set()
                inline_entry.selection_range(0, "end")

        def render():
            nonlocal inline_entry
            inline_entry = None
            for child in grid.winfo_children():
                child.destroy()
            days = list(range(week * 7 + 1, min(week * 7 + 7, day_range()) + 1))
            months = ("Ocak", "Şubat", "Mart", "Nisan", "Mayıs", "Haziran",
                      "Temmuz", "Ağustos", "Eylül", "Ekim", "Kasım", "Aralık")
            period_label.set(f"{days[0]}–{days[-1]} {months[first.month - 1]} {first.year}")
            for col in range(9):
                grid.columnconfigure(col, weight=0, minsize=0)
            sundays = {day for day in days if first.replace(day=day).weekday() == 6}
            headings = ["Personel", *(f"{day:02} Paz" if day in sundays else f"{day:02}" for day in days),
                        "Aylık Mesai"]
            for col, title in enumerate(headings):
                grid.columnconfigure(col, weight=2 if col == 0 else 1, minsize=64 if col else 146)
                is_sunday = 1 <= col <= len(days) and days[col - 1] in sundays
                tk.Label(grid, text=title, bg=sunday_header if is_sunday else "#102D53",
                         fg="white", pady=8).grid(
                    row=0, column=col, sticky="nsew", padx=1, pady=1)
            for index, (pid, (name, _)) in enumerate(roster.items(), 1):
                tk.Label(grid, text=name, anchor="w", padx=7, bg="#ECF1F8", wraplength=145).grid(
                    row=index, column=0, sticky="nsew", pady=1)
                for col, day in enumerate(days, 1):
                    row = daily.get((pid, day))
                    label, bg = "—", "#F3F6FA"
                    if row and row[0] == PAZAR_CALISMASI:
                        label = "Çalıştı"
                    elif row:
                        label = row[0] if row[0] != "Çalıştı" else minutes(row[5] - row[6])
                        if row[6]:
                            label += f" + {minutes(row[6])}"
                        if row[0] != PAZAR_CALISMASI:
                            bg = "#DCEAFF" if row[6] else colors[row[0]]
                    if day in sundays:
                        bg = sunday_cell
                    active = (pid, day) == selected
                    if active and day not in sundays and pid not in approved and (not row or row[0] == "Çalıştı"):
                        inline_entry = tk.Entry(grid, textvariable=manual, width=6, justify="center",
                                                bg=bg, disabledbackground=bg)
                        inline_entry.bind("<Return>", lambda event: record())
                        inline_entry.bind("<KP_Enter>", lambda event: record())
                        cell = inline_entry
                    else:
                        cell = tk.Button(grid, text=label, wraplength=85, bg=bg,
                                         relief="solid" if active else "flat", bd=int(active),
                                         command=lambda p=pid, d=day: choose(p, d, focus_cell=True))
                    cell.grid(row=index, column=col, sticky="nsew", padx=1, pady=1, ipady=6)
                tk.Label(grid, text=minutes(totals(pid)[4]), bg="#ECF1F8").grid(
                    row=index, column=len(days) + 1, sticky="nsew", pady=1)

        def refresh():
            nonlocal roster, daily, approved, selected
            sync_notice.set("")
            until = first.replace(day=day_range()).isoformat()
            with connect() as db:
                roster = {pid: (name, salary) for pid, name, salary in db.execute(
                    "SELECT id,ad,maas FROM personel WHERE ? IS NULL OR id=? ORDER BY ad",
                    (personel_id, personel_id))}
                daily = {(pid, date.fromisoformat(day).day): tuple(values)
                         for pid, day, *values in db.execute("""SELECT personel_id,tarih,durum,baslangic,bitis,mola,
                             normal_dakika,net_dakika,mesai_dakika,manuel_mesai_dakika FROM personel_puantaj
                             WHERE tarih BETWEEN ? AND ?""", (first.isoformat(), until))}
                approved = {pid: tuple(values) for pid, *values in db.execute("""
                    SELECT a.personel_id,a.maas,a.bolen,a.katsayi,m.tutar,a.saatlik_mesai_ucreti
                    FROM puantaj_onay a JOIN maas_odeme m ON m.id=a.odeme_id WHERE a.donem=?""", (month_key(),))}
            if roster:
                pid = selected[0] if selected and selected[0] in roster else next(iter(roster))
                day = min(week * 7 + 7, day_range(), max(week * 7 + 1, selected[1] if selected else date.today().day))
                choose(pid, day)
            else:
                selected = None
                current_day.set("Personel kaydı bulunamadı")
                for button in (save_button, delete_button, approve_button, revoke_button):
                    button.configure(state="disabled")
                render()
                show_summary()

        def move_month(delta):
            nonlocal first, week, selected
            target = first + timedelta(days=day_range() if delta > 0 else -1)
            first, week, selected = target.replace(day=1), 0, None
            draft_rates.clear()
            refresh()

        def move_week(delta):
            nonlocal week
            week = max(0, min((day_range() - 1) // 7, week + delta))
            refresh()

        def record(remove=False):
            if not selected:
                return
            pid, day = selected
            day_key = first.replace(day=day).isoformat()
            try:
                with connect() as db:
                    db.execute("BEGIN IMMEDIATE")
                    if db.execute("SELECT 1 FROM puantaj_onay WHERE personel_id=? AND donem=?",
                                  (pid, month_key())).fetchone():
                        raise ValueError("Dönem onaylandı. Düzenlemek için önce mesai onayını kaldırın.")
                    if remove:
                        db.execute("DELETE FROM personel_puantaj WHERE personel_id=? AND tarih=?", (pid, day_key))
                    else:
                        durations, override = daily_durations()
                        times = (start.get(), end.get()) if daily_status() == "Çalıştı" else ("", "")
                        db.insert_shared("""INSERT INTO personel_puantaj
                            (personel_id,tarih,durum,baslangic,bitis,mola,normal_dakika,net_dakika,mesai_dakika,manuel_mesai_dakika)
                            VALUES(?,?,?,?,?,?,?,?,?,?) ON CONFLICT(personel_id,tarih) DO UPDATE SET
                            durum=excluded.durum,baslangic=excluded.baslangic,bitis=excluded.bitis,
                            mola=excluded.mola,normal_dakika=excluded.normal_dakika,net_dakika=excluded.net_dakika,
                            mesai_dakika=excluded.mesai_dakika, manuel_mesai_dakika=excluded.manuel_mesai_dakika""",
                            (pid, day_key, daily_status(), *times, *durations, override))
                refresh()
            except (ValueError, ArithmeticError, sqlite3.Error) as error:
                messagebox.showerror("Puantaj kaydedilemedi", str(error), parent=win)

        def approve(revoke=False):
            if not selected:
                return
            pid = selected[0]
            if not messagebox.askyesno("Mesai onayı", "Onay ve bağlı maaş mesai kaydı kaldırılsın mı?" if revoke
                                      else "Hesaplanan mesai maaş işlemlerine eklensin mi?", parent=win):
                return
            try:
                with connect() as db:
                    db.execute("BEGIN IMMEDIATE")
                    save_puantaj_approval(db, pid, first, hourly=rate.get(), revoke=revoke)
                refresh()
                self._refresh_selected_module()
                if after_change:
                    after_change()
            except (ValueError, ArithmeticError, sqlite3.Error) as error:
                messagebox.showerror("Mesai onayı tamamlanamadı", str(error), parent=win)

        def report(kind, detailed=False):
            rates = dict(draft_rates)
            if selected:
                rates[selected[0]] = rate.get()
            rows = puantaj_rapor_satirlari(first, roster, daily, approved, rates, detailed=detailed)
            mode = "Detaylı Döküm" if detailed else "Ay Sonu Toplamları"
            title = f"Personel Puantajı - {mode} - {month_key()}"
            try:
                if kind == "Yazdır":
                    self._print_report_rows(title, rows)
                elif kind == "PDF":
                    self._preview_then_save_pdf(title, rows=rows)
                else:
                    from openpyxl import Workbook
                    from openpyxl.styles import Alignment, Font, PatternFill
                    from openpyxl.utils import get_column_letter
                    path = filedialog.asksaveasfilename(parent=win, defaultextension=".xlsx",
                                                        filetypes=[("Excel", "*.xlsx")],
                                                        initialfile=f"HOYTAS_Puantaj_{'Detay' if detailed else 'Ay_Sonu'}_{month_key()}.xlsx")
                    if path:
                        book = Workbook()
                        sheet = book.active
                        sheet.title = "Detaylı Puantaj" if detailed else "Ay Sonu Toplamları"
                        sheet.freeze_panes = "B2"
                        for values in rows:
                            sheet.append(values)
                            for cell in sheet[sheet.max_row]:
                                if cell.data_type == "f":
                                    cell.data_type = "s"
                                cell.alignment = Alignment(vertical="center", wrap_text=True)
                                if sheet.max_row == 1:
                                    cell.font = Font(bold=True, color="FFFFFF")
                                    cell.fill = PatternFill("solid", fgColor="174D30")
                        widths = (28, 18, 34, 25, 25, 15, 18) if detailed else (28, 18, 18, 13, 18, 13, 17, 17, 23)
                        for column, width in enumerate(widths, 1):
                            sheet.column_dimensions[get_column_letter(column)].width = width
                        sheet.row_dimensions[1].height = 32
                        if detailed:
                            for idx, values in enumerate(rows[1:], 2):
                                if values[1] == "Aylık toplam":
                                    sheet.row_dimensions[idx].height = 42
                        sheet.print_title_rows = "1:1"
                        sheet.oddHeader.center.text = title
                        sheet.page_setup.orientation = "landscape"
                        sheet.page_setup.paperSize = sheet.PAPERSIZE_A4
                        sheet.sheet_properties.pageSetUpPr.fitToPage = True
                        sheet.page_setup.fitToWidth = 1
                        sheet.page_setup.fitToHeight = 0
                        book.save(path)
                        book.close()
                        self._export_success("Excel")
            except (OSError, ValueError, RuntimeError, ImportError) as error:
                messagebox.showerror("Puantaj raporu oluşturulamadı", str(error), parent=win)

        for label, command in (("Önceki Ay", lambda: move_month(-1)), ("Sonraki Ay", lambda: move_month(1)),
                               ("Yenile", refresh)):
            ttk.Button(toolbar, text=label, command=command).pack(side="left", padx=(8, 0))
        report_button = ttk.Menubutton(toolbar, text="Döküm Al")
        report_menu = tk.Menu(report_button, tearoff=False)
        for label, detailed in (("Ay Sonu Toplamları", False), ("Detaylı Döküm", True)):
            submenu = tk.Menu(report_menu, tearoff=False)
            for kind in ("PDF", "Excel", "Yazdır"):
                submenu.add_command(label=kind, command=lambda output=kind, detail=detailed: report(output, detail))
            report_menu.add_cascade(label=label, menu=submenu)
        report_button.configure(menu=report_menu)
        report_button.pack(side="right", padx=3)
        ttk.Button(navigation, text="‹ Önceki Hafta", command=lambda: move_week(-1)).pack(side="left")
        ttk.Button(navigation, text="Sonraki Hafta ›", command=lambda: move_week(1)).pack(side="right")
        ttk.Label(navigation, textvariable=period_label, font=("Segoe UI", 12, "bold")).pack()
        save_button = ttk.Button(panel, text="Kaydet", command=record)
        save_button.pack(fill="x", before=fields)
        delete_button = ttk.Button(panel, text="Günü Sil", command=lambda: (
            messagebox.askyesno("Puantaj", "Günlük kayıt silinsin mi?", parent=win) and record(True)))
        delete_button.pack(fill="x", pady=5, before=fields)
        ttk.Button(panel, text="İptal", command=lambda: selected and choose(*selected)).pack(fill="x", before=fields)
        approve_button = ttk.Button(settings, text="Mesaiyi Onayla", command=approve)
        approve_button.pack(side="right")
        revoke_button = ttk.Button(settings, text="Onayı Kaldır", command=lambda: approve(True))
        revoke_button.pack(side="right", padx=5)
        def apply_schedule(_event):
            if selected and selected[0] in approved:
                return
            shift_start, shift_end = schedules[schedule.get()]
            start.set(shift_start)
            end.set(shift_end)

        schedule_box.bind("<<ComboboxSelected>>", apply_schedule)
        for variable in (status, start, end, pause, manual):
            variable.trace_add("write", daily_preview)
        for variable in (rate, paid_days):
            variable.trace_add("write", show_summary)
        def remote_refresh():
            if loaded_form is None or form_state() == loaded_form:
                refresh()
            else:
                sync_notice.set("Yeni ortak kayıtlar var. Girişinizi tamamlayıp Yenile'ye basın.")

        if not hasattr(self, "_puantaj_refreshers"):
            self._puantaj_refreshers = []
        self._puantaj_refreshers.append(remote_refresh)
        def detach(event):
            if event.widget is win and remote_refresh in self._puantaj_refreshers:
                self._puantaj_refreshers.remove(remote_refresh)
        win.bind("<Destroy>", detach, add="+")
        week = (date.today().day - 1) // 7
        refresh()

    def _build_personel(self):
        bar = ttk.Frame(self.personel_tab); bar.pack(fill="x")
        ttk.Label(bar, text="Personel", font=("Segoe UI", 16, "bold")).pack(side="left")
        ttk.Button(bar, text="Puantaj", command=self.show_puantaj).pack(side="left", padx=12)
        ttk.Button(bar, text="Personel Ekle", command=self.add_personel).pack(side="right")
        self.personel_tree = self._tree(self.personel_tab, ("id","ad","gorev","telefon","maas","notlar"),
            ("ID","Ad Soyad","Görev","Telefon","Aylık Maaş (TL)","Notlar"), (50,220,180,140,150,300))
        row=ttk.Frame(self.personel_tab); row.pack(fill="x",pady=8)
        self.personel_tree.bind("<Double-1>", self.show_personel_karti)
        ttk.Button(row, text="Personel Kartını Aç", command=self.show_personel_karti).pack(side="left", padx=(0, 8))
        ttk.Button(row,text="Seçili Personeli Düzenle",command=lambda:self.edit_selected(self.personel_tree,"personel")).pack(side="left")
        ttk.Button(row, text="Seçili Personeli Sil", command=lambda: self.delete_selected(self.personel_tree,"personel")).pack(side="right")

    def _build_mastarci(self):
        bar = ttk.Frame(self.mastarci_tab)
        bar.pack(fill="x")
        ttk.Label(bar, text="Mastarcı Hesabı", font=("Segoe UI", 16, "bold")).pack(side="left")
        ttk.Button(bar, text="Yeni Mastar İşi", command=self._edit_mastarci).pack(side="right")
        ttk.Label(self.mastarci_tab, text="Dışarıdan alınan mastar işleri, hakediş ve ödemeler",
                  foreground="#315B46").pack(anchor="w", pady=(2, 8))
        self.mastarci_total = ttk.Label(self.mastarci_tab, font=("Segoe UI", 11, "bold"))
        self.mastarci_total.pack(anchor="w", pady=6)
        actions = ttk.Frame(self.mastarci_tab)
        actions.pack(fill="x", side="bottom", pady=(8, 0))
        ttk.Button(actions, text="Düzenle", command=lambda: self._edit_mastarci("edit")).pack(side="left")
        ttk.Button(actions, text="Ödeme Ekle", command=lambda: self._edit_mastarci("pay")).pack(side="left", padx=6)
        ttk.Button(actions, text="Yenile", command=self.refresh_all).pack(side="left")
        ttk.Button(actions, text="Sil", command=lambda: self._edit_mastarci("delete")).pack(side="right")
        self.mastarci_tree = self._tree(self.mastarci_tab,
            ("id", "tarih", "mastarci", "musteri", "santiye", "m3", "fiyat", "hakedis", "odenen", "kalan", "aciklama"),
            ("ID", "İş Tarihi", "Mastarcı / Ekip", "Müşteri", "Şantiye", "Miktar (m³)", "TL / m³",
             "Hakediş (TL)", "Ödenen (TL)", "Kalan (TL)", "Açıklama"),
            (38, 96, 144, 147, 125, 90, 90, 106, 102, 102, 136))
        self.mastarci_tree.bind("<Double-1>", lambda _event: self._edit_mastarci("edit"))
        self.mastarci_tree.unbind("<Button-3>")
        self.mastarci_tree.unbind("<Control-Button-1>")

    def _edit_mastarci(self, action="add"):
        tree = self.mastarci_tree
        record_id = None
        try:
            if action != "add":
                selected = tree.selection()
                if not selected:
                    return messagebox.showinfo("İş seçin", "Önce listeden bir mastar işi seçin.", parent=self)
                record_id = int(tree.item(selected[0], "values")[0])
                with connect() as db:
                    row = db.execute("""SELECT tarih,mastarci,santiye,miktar_m3,birim_fiyat,hakedis_kurus,
                        odenen_kurus,aciklama,musteri FROM mastarci_hesap WHERE id=?""", (record_id,)).fetchone()
                if row is None:
                    return self._refresh_selected_module()
            if action == "delete":
                if not messagebox.askyesno("Mastar işini sil", "Seçili iş ve ödeme bilgisi silinsin mi?", parent=self):
                    return
                with connect() as db:
                    db.execute("DELETE FROM mastarci_hesap WHERE id=?", (record_id,))
            elif action == "pay":
                remaining = Decimal(row[5] - row[6]) / 100
                if remaining <= 0:
                    return messagebox.showinfo("Ödeme tamamlandı", "Bu işin kalan bakiyesi yok.", parent=self)
                data = self.prompt(f"Mastarcı Ödemesi · Kalan {remaining:.2f} TL",
                                   [("tutar", "Ödeme (TL)", "entry", None)])
                if not data:
                    return
                amount = mastarci_odeme_kurus(data["tutar"])
                with connect() as db:
                    changed = db.execute("""UPDATE mastarci_hesap SET odenen_kurus=odenen_kurus+?
                        WHERE id=? AND odenen_kurus+?<=hakedis_kurus""", (amount, record_id, amount))
                    if changed.rowcount != 1:
                        raise ValueError("Ödeme güncel kalan bakiyeyi aşamaz.")
            else:
                with connect() as db:
                    names = [name for name, in db.execute(
                        "SELECT DISTINCT mastarci FROM mastarci_hesap ORDER BY mastarci")]
                    customers = [name for name, in db.execute("""SELECT unvan FROM cari
                        WHERE tur='Müşteri' AND TRIM(unvan)<>''
                        UNION SELECT musteri FROM mastarci_hesap WHERE TRIM(musteri)<>''
                        ORDER BY 1""")]
                fields = [
                    ("tarih", "İş tarihi (GG.AA.YYYY)", "entry", None),
                    ("mastarci", "Mastarcı / Ekip", "combo_edit", names),
                    ("musteri", "Müşteri", "combo_edit", customers),
                    ("santiye", "Şantiye", "entry", None),
                    ("m3", "Miktar (m³)", "entry", None),
                    ("fiyat", "Birim fiyat (TL/m³)", "entry", None),
                    ("aciklama", "Açıklama", "entry", None),
                ]
                initial = {"tarih": date.today().isoformat()}
                if record_id is not None:
                    initial = dict(zip(("tarih", "mastarci", "santiye", "m3", "fiyat", "aciklama", "musteri"),
                                       (*row[:5], row[7], row[8])))
                data = self.prompt("Mastarcı İşi", fields, initial)
                if not data:
                    return
                if not data["mastarci"]:
                    raise ValueError("Mastarcı veya ekip adı girin.")
                if not data["musteri"] or not data["tarih"]:
                    raise ValueError("Müşteri adı ve iş tarihi girin.")
                quantity, price, total = mastarci_hakedis(data["m3"], data["fiyat"])
                values = (data["tarih"], data["mastarci"], data["santiye"], str(quantity), str(price),
                          total, data["aciklama"], data["musteri"])
                with connect() as db:
                    if record_id is None:
                        db.insert_shared("""INSERT INTO mastarci_hesap
                            (tarih,mastarci,santiye,miktar_m3,birim_fiyat,hakedis_kurus,aciklama,musteri)
                            VALUES(?,?,?,?,?,?,?,?)""", values)
                    else:
                        changed = db.execute("""UPDATE mastarci_hesap SET tarih=?,mastarci=?,santiye=?,
                            miktar_m3=?,birim_fiyat=?,hakedis_kurus=?,aciklama=?,musteri=?
                            WHERE id=? AND odenen_kurus<=?""", (*values, record_id, total))
                        if changed.rowcount != 1:
                            raise ValueError("Hakediş güncel ödenen tutarın altına inemez.")
            self._refresh_selected_module()
        except (ValueError, ArithmeticError, sqlite3.Error) as error:
            messagebox.showerror("Mastarcı işlemi kaydedilemedi", str(error), parent=self)

    def _build_beton(self):
        bar = ttk.Frame(self.beton_tab); bar.pack(fill="x")
        ttk.Label(bar, text="Beton Satış ve Metreküp Takibi", font=("Segoe UI", 16, "bold")).pack(side="left")
        ttk.Button(bar, text="Yeni Beton Satışı", command=self.add_beton).pack(side="right")
        ttk.Button(bar, text="Toplu Fiyatlandırma", command=self.open_bulk_pricing).pack(side="right",padx=6)
        self.beton_tree = self._tree(self.beton_tab, ("id","tarih","cari","cinsi","m3","fiyat","pompa","nakliye","toplam","durum","aciklama"),
            ("ID","Tarih","Müşteri","Beton Cinsi","Miktar (m³)","Birim Fiyat (TL)","Pompa Ücreti (TL)","Nakliye (TL)","Toplam (TL)","Ödeme Durumu","Açıklama"),
            (45,100,190,100,95,125,125,110,120,125,200))
        self.beton_tree.bind("<Double-1>", lambda event: self._edit_tree_row(event, self.beton_tree, "beton_satis"))
        row=ttk.Frame(self.beton_tab); row.pack(fill="x",pady=8)
        ttk.Button(row,text="Seçili Satışı Düzenle",command=lambda:self.edit_selected(self.beton_tree,"beton_satis")).pack(side="left")
        self._action_menu(row, "Beton Satış Dökümü", [
            ("Tüm Beton Satışları PDF", lambda: self.export_pdf_report("Beton Satışları Dökümü")),
            ("Seçili Satışın Müşterisi PDF", self.export_selected_beton_cari_pdf),
            ("Müşteri Seçerek PDF", self.export_beton_cari_sec_pdf),
        ]).pack(side="left", padx=(8, 0))
        ttk.Button(row,text="Listeyi Yenile",command=self.refresh_all).pack(side="left",padx=(8,0))
        ttk.Button(row, text="Seçili Satışı Sil", command=lambda: self.delete_selected(self.beton_tree,"beton_satis")).pack(side="right")

    def _build_kasa(self):
        bar = ttk.Frame(self.kasa_tab); bar.pack(fill="x")
        ttk.Label(bar, text="Nakit Kasa | Elden Gelen ve Çıkan Paralar", font=("Segoe UI", 16, "bold")).pack(side="left")
        ttk.Button(bar, text="+ Para Girişi / Çıkışı Ekle", command=self.add_kasa).pack(side="right")
        self.kasa_ozet = ttk.Label(self.kasa_tab, text="Kasa bakiyesi: 0,00 TL", font=("Segoe UI", 12, "bold"))
        self.kasa_ozet.pack(anchor="w", pady=(10, 0))
        self.kasa_tree = self._tree(self.kasa_tab, ("id","tarih","yon","kaynak","aciklama","tutar","kullanici"),
            ("ID","Tarih","İşlem","Kaynak","Açıklama","Tutar (TL)","Kaydeden"), (45,110,100,160,330,130,140))
        row = ttk.Frame(self.kasa_tab); row.pack(fill="x", pady=8)
        ttk.Button(row, text="Seçili Kasa Kaydını Düzenle", command=lambda:self.edit_selected(self.kasa_tree,"nakit_kasa")).pack(side="left")
        ttk.Button(row, text="Seçili Kasa Kaydını Sil", command=lambda:self.delete_selected(self.kasa_tree,"nakit_kasa")).pack(side="right")

    def add_kasa(self):
        d = self.prompt("Nakit Kasa İşlemi", [("tarih","Tarih (GG.AA.YYYY)","entry",None),
            ("yon","İşlem yönü","combo",["Para Girişi","Para Çıkışı"]),
            ("kaynak","Para nereden / kime","combo",["Elden Tahsilat","Müşteri Ödemesi","Ortak / Sermaye","Banka Çekimi","Diğer"]),
            ("aciklama","Açıklama","entry",None),("tutar","Tutar (TL)","entry",None)])
        if not d: return
        try:
            tarih=d["tarih"] or datetime.now().strftime("%Y-%m-%d")
            datetime.strptime(tarih,"%Y-%m-%d")
            raw_tutar = d["tutar"].strip().replace("₺", "").replace(" ", "")
            # Türkçe 1.234,56 ve standart 1234.56 biçimlerini doğru yorumla.
            if "," in raw_tutar:
                raw_tutar = raw_tutar.replace(".", "").replace(",", ".")
            tutar = safe_float(raw_tutar)
            if not (tutar > 0 and tutar < 1_000_000_000_000): raise ValueError()
        except ValueError:
            return messagebox.showerror("Hatalı bilgi","Tarih GG.AA.YYYY biçiminde ve tutar sıfırdan büyük olmalı.", parent=self)
        with connect() as c:
            c.insert_shared("INSERT INTO nakit_kasa(tarih,yon,kaynak,aciklama,tutar,kullanici) VALUES(?,?,?,?,?,?)",
                (tarih,d["yon"],d["kaynak"],d["aciklama"],tutar,self.current_user.get("username","")))
        self._refresh_selected_module()

    def prompt(self, title, fields, initial=None):
        initial = initial or {}
        field_keys = {key for key, *_ in fields}
        if title in ("Yeni Cari", "Kayıt Düzenle | cari") and {"tur", "unvan", "telefon", "vergi_no", "notlar"} <= field_keys:
            from hybrid_cari_form import show_cari_form
            return show_cari_form(self, title, initial, sys.modules[__name__])
        if title == "Yeni Satış Faturası Taslağı" and {"cari","belge","kdv","tur"} <= field_keys:
            from hybrid_invoice_form import show_invoice_form
            return show_invoice_form(self, title, fields, initial, sys.modules[__name__])
        if ((title == "Yeni Beton Satışı" and {"cari", "m3", "fiyat"} <= field_keys)
                or (title.startswith("Cari Tahsilat - ") and "_cari_id" in initial)):
            from hybrid_transaction_forms import show_transaction_form
            return show_transaction_form(self, title, fields, initial, sys.modules[__name__],
                                         sale=title == "Yeni Beton Satışı")
        previous_grab = self.grab_current()
        win = workspace_window(self); win.title(title); win.transient(self); win.grab_set()
        entries = {}
        withholding_widgets = None
        payment_fields = {}
        from hybrid_window_layout import scrollable_form, configure_workspace_styles, form_header, form_title
        # App styles already exist in production; plain Tk test harnesses also use this prompt.
        if not hasattr(self, "style"):
            configure_workspace_styles(ttk.Style(win))
        win.title(form_title(title))
        form_header(win, title, set_brand_logo)
        btns = ttk.Frame(win, padding=(20, 10), style="FormFooter.TFrame")
        btns.pack(side="bottom", fill="x")
        win._form_actions = btns
        body = scrollable_form(win, max_width=1100 if len(fields) >= 6 else 760)
        body.columnconfigure(1, weight=1)
        field_controls = []
        if title == "Avans Mahsup Et":
            ttk.Label(body, text="Buraya maaştan düşülen tutarı girin. Personele ödediğiniz net tutarı Maaş Öde ile kaydedin.",
                      style="FormHint.TLabel", wraplength=590).grid(row=0, column=0, columnspan=4, sticky="w", pady=(0, 10))
        elif any(key in ("cari", "cari_id") and kind == "combo_search" for key, _, kind, _ in fields):
            ttk.Label(body, text="Cari hesabı yazarak arayın veya listeden seçin.",
                      style="FormHint.TLabel", wraplength=500).grid(row=0, column=0, columnspan=4, sticky="w", pady=(0, 10))
        for r, (key, label, kind, options) in enumerate(fields):
            r += 1
            field_label = ttk.Label(body, text=label, style="FormField.TLabel", wraplength=170)
            field_label.grid(row=r, column=0, sticky="w", padx=(0,12), pady=7)
            if kind == "combo_search":
                # Tek alanda arama + seçim: kullanıcı cari ünvanını yazar, eşleşmeler açılır.
                widget = ttk.Combobox(body, values=options, state="normal", width=15, style="Form.TCombobox", font=("Segoe UI", 11))
                widget.grid(row=r, column=1, columnspan=3, pady=7, sticky="ew")
                first_option = options[0] if options else ""
                widget.set("" if first_option == NO_CUSTOMER_SELECTION else first_option)
                if key in initial and initial[key] is not None:
                    widget.set(str(initial[key]))
                # Kullanıcı metni serbestçe yazar. Açılır pencereyi her tuşta
                # zorla açmak Windows ttk Combobox üzerinde odağı çalıyordu.
                # İpuçları filtrelenir, açılır liste kullanıcı isteğiyle açılır.
                all_customer_options = list(options or [])
                def suggest_customer(event=None, combo=widget, original=all_customer_options):
                    if event is not None and event.keysym in {
                        "Up", "Down", "Left", "Right", "Return", "Escape", "Tab",
                        "Shift_L", "Shift_R", "Control_L", "Control_R", "Alt_L", "Alt_R"
                    }:
                        return
                    typed = combo.get()
                    matches = filter_customer_options(original, typed)
                    combo.configure(values=matches)
                    # combo.set(), selection_set(), Post() çağrısı YOK:
                    # klavye odağı ve kullanıcının yazdığı harfler korunur.
                widget.bind("<KeyRelease>", suggest_customer)
                widget.configure(postcommand=lambda combo=widget, original=all_customer_options:
                                 combo.configure(values=filter_customer_options(original, combo.get())))
                entries[key] = widget
                field_controls.append((key, field_label, widget, True))
                continue
            if kind in ("combo", "combo_edit", "withholding_code"):
                widget = ttk.Combobox(body, values=options, state=("readonly" if kind == "combo" else "normal"), width=15, style="Form.TCombobox", font=("Segoe UI", 11))
                widget.set(options[0] if options and kind != "combo_edit" else "")
                if kind in ("combo_edit", "withholding_code"):
                    all_options = list(options or [])
                    def suggest_values(_event=None, combo=widget, original=all_options):
                        typed = combo.get()
                        query = typed.split(" - ", 1)[-1].strip().casefold()
                        if not query:
                            combo.configure(values=original)
                            return
                        matches = [item for item in original if query in item.casefold()]
                        combo.configure(values=matches if matches else original)
                    widget.bind("<KeyRelease>", suggest_values)
            elif kind == "entry" and key in ("aciklama", "notlar"):
                widget = tk.Text(body, width=16, height=3, wrap="word", font=("Segoe UI", 11),
                                 relief="flat", padx=9, pady=7, highlightthickness=1,
                                 highlightbackground="#D3DED5", highlightcolor="#24643D", foreground="#20352B")
                def newline(event):
                    event.widget.insert("insert", "\n")
                    return "break"
                widget.bind("<Return>", newline)
                widget.bind("<Tab>", lambda event: (event.widget.tk_focusNext().focus_set(), "break")[1])
                widget.bind("<Shift-Tab>", lambda event: (event.widget.tk_focusPrev().focus_set(), "break")[1])
            elif key.lower() in ("tarih", "vade") or "GG.AA.YYYY" in label:
                widget = DateEntry(body, width=15, style="Form.TEntry", font=("Segoe UI", 11))
            else:
                widget = ttk.Entry(body, width=15, show="*" if kind == "secret" else "", style="Form.TEntry", font=("Segoe UI", 11))
            if key in initial and initial[key] is not None:
                try:
                    initial_value = display_date(initial[key]) if key.lower() in ("tarih", "vade") else str(initial[key])
                    if isinstance(widget, ttk.Combobox): widget.set(initial_value)
                    elif isinstance(widget, tk.Text): widget.insert("1.0", initial_value)
                    else: widget.insert(0, initial_value)
                except tk.TclError: pass
            widget.grid(row=r, column=1, columnspan=3, pady=7, sticky="ew")
            entries[key] = widget
            field_controls.append((key, field_label, widget, isinstance(widget, tk.Text)))
            if title == "Yeni Beton Satışı" and key in ("odeme_yontemi", "banka", "cek_no", "vade"):
                payment_fields[key] = (field_label, widget)
            if kind == "withholding_code":
                basis = ttk.Label(body, wraplength=430, style="FormHint.TLabel")
                basis.grid(row=r + 1, column=1, columnspan=3, sticky="w", pady=(0, 5))
                withholding_widgets = (field_label, widget, basis)
        if withholding_widgets is not None:
            code_label, code_picker, basis = withholding_widgets

            def update_code(_event=None):
                selected = WITHHOLDING_LABELS.get(code_picker.get())
                basis.configure(text=(f"Tebliğ I/C-{selected[2]} · KDV tevkifat oranı {selected[1]}/10"
                                      if selected else "İşlem kodunu listeden seçin."))

            def update_invoice_type(_event=None):
                for control in withholding_widgets:
                    if entries["tur"].get() == "Tevkifatlı":
                        control.grid()
                    else:
                        control.grid_remove()
                update_code()

            entries["tur"].bind("<<ComboboxSelected>>", update_invoice_type)
            code_picker.bind("<<ComboboxSelected>>", update_code)
            code_picker.bind("<KeyRelease>", update_code, add="+")
            update_invoice_type()

        visible_payment_fields = set()
        if payment_fields:
            def update_payment_fields(_event=None):
                visible_payment_fields.clear()
                if entries["durum"].get() == "Tahsil Edildi":
                    visible_payment_fields.add("odeme_yontemi")
                    method = entries["odeme_yontemi"].get()
                    if method in ("Banka Havalesi / EFT", "Çek"):
                        visible_payment_fields.add("banka")
                    if method == "Çek":
                        visible_payment_fields.update(("cek_no", "vade"))
                for key, controls in payment_fields.items():
                    for control in controls:
                        if key in visible_payment_fields:
                            control.grid()
                        else:
                            control.grid_remove()

            entries["durum"].bind("<<ComboboxSelected>>", update_payment_fields)
            entries["odeme_yontemi"].bind("<<ComboboxSelected>>", update_payment_fields)
            update_payment_fields()

        if len(field_controls) >= 6 and not withholding_widgets and not payment_fields:
            current_layout = [None]
            def arrange_fields(_event=None):
                scale = max(1.0, float(win.tk.call("tk","scaling"))/(96/72))
                two_columns = body.winfo_width() >= round(830*scale)
                if current_layout[0] == two_columns:
                    return
                current_layout[0] = two_columns
                for index in range(4):
                    body.columnconfigure(index, weight=int(index == 1 or (two_columns and index == 3)))
                row, side = 1, 0
                for key, label_widget, field_widget, wide in field_controls:
                    if not two_columns or wide:
                        if side:
                            row += 1
                            side = 0
                        label_widget.grid_configure(row=row,column=0,columnspan=1,padx=(0,12))
                        field_widget.grid_configure(row=row,column=1,columnspan=3,padx=0)
                        row += 1
                    else:
                        label_widget.grid_configure(row=row,column=side*2,columnspan=1,padx=(14 if side else 0,10))
                        field_widget.grid_configure(row=row,column=side*2+1,columnspan=1,padx=(0,8 if not side else 0))
                        side += 1
                        if side == 2:
                            row += 1
                            side = 0
            body.bind("<Configure>", arrange_fields, add="+")
            body.after_idle(arrange_fields)

        result = {}
        def save():
            values = {}
            for key, widget in entries.items():
                if key in payment_fields and key not in visible_payment_fields:
                    values[key] = ""
                    continue
                values[key] = ("" if withholding_widgets is not None and key == "kod"
                               and entries["tur"].get() == "Normal" else
                               (widget.get("1.0", "end-1c") if isinstance(widget, tk.Text) else widget.get()).strip())
                if key.lower() in ("tarih", "vade") and values[key]:
                    try: values[key] = normalize_date(values[key])
                    except ValueError:
                        return messagebox.showerror("Hatalı tarih", "Tarihi GG.AA.YYYY biçiminde yazın. Örnek: 26.10.2026", parent=win)
            result.update(values)
            win.destroy()
        # Eylemler kaydırılan formun DIŞINDA, sağ altta sabittir.
        win.bind("<Return>", lambda _e: save())
        win.bind("<Control-Return>", lambda _e: save())
        win.bind("<Escape>", lambda _e: win.destroy())
        save_button = ttk.Button(btns, text="Kaydet", command=save, style="Primary.TButton")
        cancel_button = ttk.Button(btns, text="İptal", command=win.destroy)
        cancel_button.pack(side="right", padx=(4, 0))
        save_button.pack(side="right", padx=4)
        ttk.Label(btns, text="Ctrl+Enter: Kaydet   ·   Esc: İptal", style="FormHint.TLabel").pack(side="left", padx=4)
        self.wait_window(win)
        if previous_grab is not None and previous_grab.winfo_exists():
            previous_grab.grab_set()
            previous_grab.lift()
        return result if result else None

    def _double_click_edit(self, tree):
        mapping={getattr(self,n,None):t for n,t in [("cari_tree","cari"),("hareket_tree","hareket"),("cek_tree","cek"),("stok_tree","stok"),("personel_tree","personel"),("beton_tree","beton_satis"),("fatura_tree","fatura"),("kasa_tree","nakit_kasa"),("santiye_tree","santiye"),("stok_hareket_tree","stok_hareket"),("maas_tree","maas_odeme"),("banka_tree","banka_hareket")]}
        table=mapping.get(tree)
        if table:self.edit_selected(tree,table)

    def _edit_tree_row(self, event, tree, table):
        item = tree.identify_row(event.y)
        if item and tree.identify_region(event.x, event.y) in ("cell", "tree"):
            tree.selection_set(item)
            self.edit_selected(tree, table)
            return "break"

    def _resolve_site(self, value):
        value=(value or "").strip()
        if not value: return None
        if " - " in value and value.split(" - ",1)[0].isdigit():
            return int(value.split(" - ",1)[0])
        with connect() as c:
            row=c.execute("SELECT id FROM santiye WHERE lower(ad)=lower(?)",(value,)).fetchone()
            if row: return row[0]
            cur=c.insert_shared("INSERT INTO santiye(ad) VALUES(?)",(value,))
            return cur.lastrowid

    def edit_selected(self, tree, table):
        sel=tree.selection()
        if not sel: return messagebox.showinfo("Kayıt seçin","Düzenlemek için önce bir satır seçin.",parent=self)
        rid=int(tree.item(sel[0],"values")[0])
        if table == "banka_hareket":
            with connect() as db:
                value=db.execute("SELECT aciklama FROM banka_hareket WHERE id=?",(rid,)).fetchone()
            if value and re.search(r"\[ÇEK:\d+\]$",value[0] or ""):
                return messagebox.showinfo("Bağlı çek işlemi","Bu banka hareketi çek işlemine bağlıdır.",parent=self)
        if table == "maas_odeme":
            with connect() as db:
                offset = db.execute("SELECT avans_id FROM maas_odeme WHERE id=?", (rid,)).fetchone()
            if offset and offset[0] is not None:
                return messagebox.showinfo("Avans mahsubu",
                    "Düzeltmek için İşlemi Geri Al seçeneğini kullanıp yeni mahsup girin.", parent=self)
        if table in ("fatura", "beton_satis", "hareket"):
            with connect() as db:
                protected = record_is_posted(db, table, rid)
        else:
            protected = False
        if protected:
            return messagebox.showinfo("Bağlı fatura kaydı", "Faturaya bağlanmış tutar doğrudan düzenlenemez. "
                "Tahsilat yoksa eşleştirme işlemini İşlem Geri Al ile geri alabilirsiniz.", parent=self)
        if table == "fatura":
            with connect() as check_c:
                invoice = check_c.execute("SELECT odenen,tevkifat_oran,durum FROM fatura WHERE id=?", (rid,)).fetchone()
            if invoice and (invoice[0] > 0.005 or invoice[1] > 0.005 or invoice[2] == EDM_STATUS):
                return messagebox.showinfo("Fatura koruması",
                    "Tahsilat yapılmış veya tevkifatlı faturalar bu genel düzenleme ekranından değiştirilemez. "
                    "Finansal hesapları korumak için düzeltme işlemi ayrı bir fatura revizyonuyla yapılmalıdır.",parent=self)
        if table == "hareket":
            with connect() as c:
                linked = c.execute("SELECT aciklama FROM hareket WHERE id=?", (rid,)).fetchone()
            sale_id = linked_beton_sale_id(linked[0] if linked else "")
            if sale_id:
                return messagebox.showinfo(
                    "Beton satışına bağlı cari hareket",
                    f"Bu cari hareketi Beton Satış #{sale_id} kaydından otomatik oluşuyor. "
                    "Tutar, tarih veya cari değişikliğini Beton Satış sayfasından yapın; "
                    "cari hareketi ve ilgili özetler birlikte güncellenecektir.", parent=self)
        # Formlar doğrudan veritabanındaki kayıt alanlarını düzenler; ID değişmez.
        specs={
          "cari":[("tur","Tür","combo",["Müşteri","Tedarikçi","Diğer"]),("unvan","Ünvan / Ad Soyad","entry",None),("telefon","Telefon","entry",None),("vergi_no","Vergi / T.C. No","entry",None),("notlar","Notlar","entry",None)],
          "hareket":[("tarih","Tarih (GG.AA.YYYY)","entry",None),("tur","Tür","combo",["Gelir","Gider","Borç","Alacak"]),("kategori","Kategori","entry",None),("cari_id","Cari hesap ara / seçin","combo_search",None),("aciklama","Açıklama","entry",None),("tutar","Tutar (TL)","entry",None),("odeme_yontemi","Ödeme yöntemi","entry",None)],
          "cek":[("yon","Yön","combo",["Alınan","Verilen"]),("banka","Banka adı","entry",None),("banka_kodu","Banka kodu","entry",None),("cari_id","Cari hesap ara / seçin","combo_search",None),("cek_no","Çek No","entry",None),("kesideci_lehtar","Keşideci / Lehtar","entry",None),("vade","Vade (GG.AA.YYYY)","entry",None),("tutar","Tutar (TL)","entry",None),("durum","Durum","combo",list(CHEQUE_STATES)),("notlar","Notlar","entry",None)],
          "stok":[("kod","Stok Kodu","entry",None),("ad","Malzeme Adı","entry",None),("birim","Birim","combo",["Adet","Kg","Ton","m³","Litre","Metre","Paket"]),("miktar","Miktar","entry",None),("birim_fiyat","Birim Fiyat (TL)","entry",None)],
          "personel":[("ad","Ad Soyad","entry",None),("gorev","Görev","entry",None),("telefon","Telefon","entry",None),("maas","Aylık Maaş (TL)","entry",None),("notlar","Notlar","entry",None)],
          "beton_satis":[("tarih","Tarih (GG.AA.YYYY)","entry",None),("cari_id","Cari hesap ara / seçin","combo_search",None),("santiye_id","Gideceği şantiye (boş bırakılabilir, elle yazılabilir)","combo_edit",[]),("beton_cinsi","Beton Cinsi","combo",["C16","C20","C25","C30","C35","C40","Şap"]),("miktar_m3","Miktar (m³; ör. 30,5)","entry",None),("birim_fiyat","Birim Fiyat (TL/m³)","entry",None),("pompa_ucreti","Pompa Ücreti (TL)","entry",None),("mikser_nakliye_ucreti","Mikser Nakliye Ücreti (TL)","entry",None),("odeme_durumu","Ödeme Durumu","combo",["Vadeli / Tahsil Edilmedi","Tahsil Edildi"]),("aciklama","Açıklama","entry",None)],
          "fatura":[("tarih","Tarih (GG.AA.YYYY)","entry",None),("cari_id","Cari hesap ara / seçin","combo_search",None),("belge_no","Belge No","entry",None),("aciklama","Açıklama","entry",None),("miktar_m3","Miktar (m³)","entry",None),("birim_fiyat","Birim Fiyat","entry",None),("kdv_oran","KDV (%)","entry",None),("durum","Durum","combo",["Taslak","Hazır","İptal edildi"])],
          "nakit_kasa":[("tarih","Tarih (GG.AA.YYYY)","entry",None),("yon","İşlem","combo",["Para Girişi","Para Çıkışı"]),("kaynak","Kaynak","entry",None),("aciklama","Açıklama","entry",None),("tutar","Tutar (TL)","entry",None)],
          "santiye":[("ad","Şantiye adı","entry",None),("adres","Adres","entry",None),("yetkili","Yetkili","entry",None),("telefon","Telefon","entry",None),("notlar","Notlar","entry",None)],
          "stok_hareket":[("tarih","Tarih","entry",None),("stok_id","Stok ID","entry",None),("yon","Yön","combo",["Giriş","Çıkış"]),("miktar","Miktar","entry",None),("aciklama","Açıklama","entry",None)],
          "maas_odeme":[("tarih","Tarih","entry",None),("personel_id","Personel ID","entry",None),("islem_turu","İşlem Türü","combo",["Maaş","Nakit Avans","Mesai","Kesinti"]),("donem","Dönem (YYYY-AA)","entry",None),("tutar","Tutar","entry",None),("yontem","Ödeme yöntemi","entry",None),("aciklama","Açıklama","entry",None)],
          "banka_hareket":[("tarih","Tarih","entry",None),("banka","Banka","entry",None),("hesap","Hesap / IBAN sonu","entry",None),("yon","İşlem","combo",["Para Girişi","Para Çıkışı"]),("karsi_taraf","Gönderici / Alıcı Ad Soyad veya Ünvan","entry",None),("aciklama","Açıklama","entry",None),("tutar","Tutar","entry",None)]}
        if table not in specs: return messagebox.showinfo("Bilgi","Bu listedeki düzenleme henüz desteklenmiyor.",parent=self)
        cols=[f[0] for f in specs[table]]
        with connect() as c: row=c.execute("SELECT "+",".join(cols)+f" FROM {table} WHERE id=?",(rid,)).fetchone()
        if not row: return messagebox.showerror("Kayıt bulunamadı","Seçilen kayıt artık mevcut değil.",parent=self)
        fields=[]
        initial=dict(zip(cols,row))
        for spec,val in zip(specs[table],row):
            key,label,kind,opts=spec
            if key == "cari_id":
                with connect() as c:
                    customers = c.execute("SELECT id,unvan FROM cari ORDER BY unvan COLLATE NOCASE,id").fetchall()
                choices = {cid: f"{cid} - {name}" for cid, name in customers}
                empty = NO_CUSTOMER_SELECTION
                opts = [empty, *choices.values()]
                initial[key] = choices.get(val, empty)
            if table=="beton_satis" and key=="santiye_id":
                with connect() as c: sites=c.execute("SELECT id,ad FROM santiye ORDER BY ad").fetchall()
                opts=[f"{sid} - {name}" for sid,name in sites]
                initial[key]="" if val is None else next((f"{sid} - {name}" for sid,name in sites if sid==val), "")
            if kind=="combo" and val not in (opts or []): opts=(opts or [])+[str(val or "")]
            fields.append((key,label,kind,opts))
        # Fatura toplamları alanları kullanıcı girişinden yeniden hesaplanır.
        d=self.prompt("Kayıt Düzenle | "+table,fields,initial)
        if not d: return
        try:
            vals=[]
            for key,_,_,_ in specs[table]:
                v=d[key]
                if table=="beton_satis" and key=="santiye_id":
                    v=self._resolve_site(v)
                elif key == "cari_id":
                    with connect() as c:
                        v = resolve_customer_id(c, v, allowed_types=None)
                elif key in ("santiye_id","stok_id","personel_id"):
                    v=int(v) if str(v).strip() else None
                elif key in ("tutar","miktar","miktar_m3","birim_fiyat","pompa_ucreti","mikser_nakliye_ucreti","maas","kdv_oran"):
                    v=parse_amount(v) if str(v).strip() else 0
                vals.append(v)
            data=dict(zip(cols,vals))
            if table == "cek":
                # The prompt trims text. Preserve unchanged stored metadata (in
                # particular the trailing space in a bordro with no note).
                original = dict(zip(cols, row))
                for key in ("yon", "banka", "banka_kodu", "cek_no", "kesideci_lehtar", "durum", "notlar"):
                    if data[key] == str(original[key] or "").strip():
                        data[key] = original[key]
                data["vade"] = normalize_date(data["vade"])
                if not data["vade"]:
                    raise ValueError("Vade tarihi zorunludur.")
                vals = [data[key] for key in cols]
                if all(data[key] == original[key] for key in cols if key != "vade"):
                    # A date correction is not a new collection or payment.
                    # Never recreate, update or delete linked financial movements.
                    from hybrid_cheque_bordro import is_bordro, TERMINAL
                    with connect() as c:
                        c.execute("BEGIN IMMEDIATE")
                        latest = c.execute("SELECT " + ",".join(cols) + " FROM cek WHERE id=?", (rid,)).fetchone()
                        if latest != tuple(row):
                            raise ValueError("Çek değişti. Ekranı yenileyip tekrar deneyin.")
                        if is_bordro(original["notlar"]) and (original["durum"] in TERMINAL or original["durum"] == "Tahsilde"):
                            raise ValueError("İşlem görmüş çek düzenlenemez. Çek İşlemi ekranını kullanın.")
                        if data["vade"] != original["vade"]:
                            c.execute("UPDATE cek SET vade=? WHERE id=?", (data["vade"], rid))
                    self._refresh_selected_module()
                    return
            if "tarih" in data and data["tarih"]: datetime.strptime(data["tarih"],"%Y-%m-%d")
            if table=="beton_satis":
                *_, data["toplam"] = concrete_sale_totals(
                    data["miktar_m3"], data["birim_fiyat"], data["pompa_ucreti"], data["mikser_nakliye_ucreti"])
                if data["cari_id"] is not None:
                    with connect() as check_c: 
                        if not check_c.execute("SELECT 1 FROM cari WHERE id=?",(data["cari_id"],)).fetchone(): raise ValueError("Seçilen cari hesap bulunamadı.")
            if table=="fatura":
                data["miktar_m3"]=parse_amount(data["miktar_m3"]); data["ara_toplam"]=round(data["miktar_m3"]*data["birim_fiyat"],2); data["kdv_tutar"]=round(data["ara_toplam"]*data["kdv_oran"]/100,2); data["genel_toplam"]=round(data["ara_toplam"]+data["kdv_tutar"],2); data["tahsil_edilecek"]=data["genel_toplam"]
            if table in ("stok","personel") and any(v is None for v in vals): raise ValueError("Zorunlu alanları kontrol edin.")
            for key in ("tutar","miktar","miktar_m3","birim_fiyat","maas"):
                if key in data and data[key] is not None and data[key] < 0: raise ValueError("Tutar, miktar ve fiyat negatif olamaz.")
            with connect() as c:
                if table == "cari":
                    c.execute("BEGIN IMMEDIATE")
                    latest = c.execute("SELECT "+",".join(cols)+" FROM cari WHERE id=?",(rid,)).fetchone()
                    if latest != tuple(row):
                        raise ValueError("Cari bilgileri değişti. Kayıt ekranını yeniden açın.")
                if table in ("fatura", "beton_satis", "hareket"):
                    c.execute("BEGIN IMMEDIATE")
                    if table == "hareket" and is_managed_cheque_movement(c, rid):
                        raise ValueError("Bu hareketi Çek İşlemleri ekranından düzenleyin.")
                    if record_is_posted(c, table, rid):
                        raise ValueError("Kayıt bu sırada faturaya bağlandı. Ekranı yenileyin.")
                if table == "cek":
                    c.execute("BEGIN IMMEDIATE")
                    old_cheque = c.execute(
                        "SELECT yon,banka,cari_id,cek_no,tutar,notlar FROM cek WHERE id=?", (rid,)
                    ).fetchone()
                    if old_cheque is None:
                        raise ValueError("Çek bulunamadı. Ekranı yenileyin.")
                    if tuple(row) != c.execute(
                        "SELECT " + ",".join(cols) + " FROM cek WHERE id=?", (rid,)
                    ).fetchone():
                        raise ValueError("Çek değişti. Ekranı yenileyip tekrar deneyin.")
                    if data["tutar"] <= 0:
                        raise ValueError("Çek tutarı sıfırdan büyük olmalıdır.")
                    from hybrid_cheque_bordro import check_duplicate,is_bordro,is_collateral,TERMINAL
                    if any(data[key] != row[cols.index(key)] for key in ("cek_no","banka","banka_kodu")):
                        check_duplicate(c,data["cek_no"],data["banka"],data["banka_kodu"],exclude=rid)
                    if is_bordro(old_cheque[-1]):
                        if row[cols.index("durum")] in TERMINAL or row[cols.index("durum")] == "Tahsilde":
                            raise ValueError("İşlem görmüş çek düzenlenemez. Çek İşlemi ekranını kullanın.")
                        if any(data[key] != row[cols.index(key)] for key in ("durum","notlar","yon","cari_id")):
                            raise ValueError("Bordro, cari, yön ve durum değişikliği için Çek İşlemi ekranını kullanın.")
                    if is_concrete_cheque(old_cheque[-1]):
                        protected_fields = ("yon", "cari_id", "tutar", "notlar")
                        if any(data[key] != row[cols.index(key)] for key in protected_fields):
                            raise ValueError("Bağlı çekin cari, yön ve tutar değişikliğini Beton Satışları ekranından yapın.")
                        movement_id = None
                    else:
                        movement_id = cheque_movement_id(c, rid, old_cheque)
                    if data["cari_id"] is not None and not is_concrete_cheque(old_cheque[-1]) and not is_collateral(old_cheque[-1]):
                        kind = "Alacak" if data["yon"] == "Alınan" else "Borç"
                        description = cheque_movement_description(rid, data["yon"], data["cek_no"], data["banka"])
                        values = (data["cari_id"], kind, description, data["tutar"])
                        if movement_id is None:
                            c.insert_shared(
                                """INSERT INTO hareket(tarih,cari_id,tur,kategori,aciklama,tutar,odeme_yontemi)
                                   VALUES(?,?,?,'Çek',?,?,'Çek')""", (date.today().isoformat(), *values)
                            )
                        else:
                            c.execute(
                                "UPDATE hareket SET cari_id=?,tur=?,aciklama=?,tutar=? WHERE id=?",
                                (*values, movement_id),
                            )
                    elif movement_id is not None:
                        c.execute("DELETE FROM hareket WHERE id=?", (movement_id,))
                if table=="stok_hareket":
                    old=c.execute("SELECT stok_id,yon,miktar FROM stok_hareket WHERE id=?",(rid,)).fetchone()
                    # Once the old movement is reversed, apply the edited movement to the new stock balance.
                    old_delta=old[2] if old[1]=="Giriş" else -old[2]
                    c.execute("UPDATE stok SET miktar=miktar-? WHERE id=?",(old_delta,old[0]))
                    current=c.execute("SELECT miktar FROM stok WHERE id=?",(data["stok_id"],)).fetchone()
                    if not current: raise ValueError("Stok kalemi bulunamadı.")
                    new_delta=data["miktar"] if data["yon"]=="Giriş" else -data["miktar"]
                    if current[0]+new_delta<0: raise ValueError("Bu düzenleme stok miktarını negatife düşürür.")
                    c.execute("UPDATE stok SET miktar=miktar+? WHERE id=?",(new_delta,data["stok_id"]))
                assignments=",".join(f"{col}=?" for col in cols)
                c.execute(f"UPDATE {table} SET {assignments} WHERE id=?",tuple(vals)+(rid,))
                if table=="fatura":
                    c.execute("UPDATE fatura SET ara_toplam=?,kdv_tutar=?,genel_toplam=?,tahsil_edilecek=? WHERE id=?", (data["ara_toplam"],data["kdv_tutar"],data["genel_toplam"],data["tahsil_edilecek"],rid))
                if table=="beton_satis":
                    c.execute("UPDATE beton_satis SET toplam=? WHERE id=?",(data["toplam"],rid))
                    # Cari borç satırını satışın değişmez ID'sine göre tekilleştirip senkronla.
                    sync_beton_sale_cari_movement(c, rid)
                    ref=f"Beton satış tahsilatı #{rid}"
                    paid=c.execute("SELECT id FROM hareket WHERE aciklama=? AND kategori='Tahsilat' LIMIT 1",(ref,)).fetchone()
                    if data["odeme_durumu"]=="Tahsil Edildi" and data["cari_id"] and not paid:
                        c.insert_shared("INSERT INTO hareket(tarih,cari_id,tur,kategori,aciklama,tutar,odeme_yontemi) VALUES(?,?,?,?,?,?,?)",(data["tarih"],data["cari_id"],"Alacak","Tahsilat",ref,data["toplam"],"Nakit"))
                        c.insert_shared("INSERT INTO hareket(tarih,cari_id,tur,kategori,aciklama,tutar,odeme_yontemi) VALUES(?,?,?,?,?,?,?)",(data["tarih"],data["cari_id"],"Gelir","Satış",ref,data["toplam"],"Nakit"))
                        c.insert_shared("INSERT INTO nakit_kasa(tarih,yon,kaynak,aciklama,tutar,kullanici) VALUES(?,?,?,?,?,?)",(data["tarih"],"Para Girişi","Beton Satışı",ref,data["toplam"],getattr(self,"current_user",{}).get("username","")))
                    elif data["odeme_durumu"]!="Tahsil Edildi" and paid:
                        c.execute("DELETE FROM hareket WHERE aciklama=? AND kategori IN ('Tahsilat','Satış')",(ref,))
                        c.execute("DELETE FROM nakit_kasa WHERE aciklama=?",(ref,))
                        c.execute("DELETE FROM banka_hareket WHERE aciklama=?",(ref,))
                        c.execute("DELETE FROM cek WHERE notlar=?",(ref,))
                    elif paid:
                        c.execute("UPDATE hareket SET tarih=?,cari_id=?,tutar=? WHERE aciklama=? AND kategori IN ('Tahsilat','Satış')",(data["tarih"],data["cari_id"],data["toplam"],ref))
                        c.execute("UPDATE nakit_kasa SET tarih=?,tutar=? WHERE aciklama=?",(data["tarih"],data["toplam"],ref))
                        c.execute("UPDATE banka_hareket SET tarih=?,tutar=? WHERE aciklama=?",(data["tarih"],data["toplam"],ref))
                        c.execute("UPDATE cek SET cari_id=?,tutar=? WHERE notlar=? AND yon='Alınan'",
                                  (data["cari_id"],data["toplam"],ref))
                if table=="fatura": c.execute("UPDATE fatura SET ara_toplam=?,kdv_tutar=?,genel_toplam=? WHERE id=?",(data["ara_toplam"],data["kdv_tutar"],data["genel_toplam"],rid))
            self._refresh_selected_module()
        except Exception as e: messagebox.showerror("Düzenleme başarısız",f"Kayıt güncellenemedi. Bilgileri kontrol edin.\n\n{e}",parent=self)

    def _build_extra_tabs(self):
        # Stok hareketleri
        bar=ttk.Frame(self.stok_hareket_tab); bar.pack(fill="x")
        ttk.Label(bar,text="Stok Giriş / Çıkış Hareketleri",font=("Segoe UI",15,"bold")).pack(side="left")
        ttk.Button(bar,text="Yeni Hareket",command=self.add_stok_hareket).pack(side="right")
        self.stok_hareket_tree=self._tree(self.stok_hareket_tab,("id","tarih","stok","yon","miktar","aciklama"),("ID","Tarih","Stok","Yön","Miktar","Açıklama"),(45,110,220,100,120,300))
        row=ttk.Frame(self.stok_hareket_tab); row.pack(fill="x",pady=6)
        ttk.Button(row,text="Düzenle",command=lambda:self.edit_selected(self.stok_hareket_tree,"stok_hareket")).pack(side="left")
        ttk.Button(row,text="Sil",command=lambda:self.delete_selected(self.stok_hareket_tree,"stok_hareket")).pack(side="right")
        # Maaş ödemeleri
        bar=ttk.Frame(self.maas_tab); bar.pack(fill="x")
        ttk.Label(bar,text="Personel Maaş ve Avans",font=("Segoe UI",15,"bold")).pack(side="left")
        ttk.Button(bar,text="Maaş Öde",command=lambda: self.add_maas_odeme(kind="Maaş")).pack(side="right")
        ttk.Button(bar,text="Avansı Maaştan Düş",command=self.add_advance_offset).pack(side="right", padx=6)
        ttk.Button(bar,text="Avans Ver",command=lambda: self.add_maas_odeme(kind="Nakit Avans")).pack(side="right")
        self.maas_avans_ozet = ttk.Label(self.maas_tab, wraplength=720)
        self.maas_avans_ozet.pack(fill="x", pady=6)
        if os.environ.get("HOYTAS_HYBRID_CAPTURE") == "1":
            ttk.Label(self.maas_tab, text="Maaş ve avans kayıtları bu bilgisayarda tutulur.").pack(anchor="w")
        self.maas_tree=self._tree(self.maas_tab,("id","tarih","personel","islem_turu","donem","tutar","yontem","aciklama"),("ID","Tarih","Personel","İşlem Türü","Dönem","Tutar TL","Yöntem","Açıklama"),(45,110,200,120,100,120,120,280))
        row=ttk.Frame(self.maas_tab); row.pack(fill="x",pady=6)
        ttk.Button(row,text="Düzenle",command=lambda:self.edit_selected(self.maas_tree,"maas_odeme")).pack(side="left")
        ttk.Button(row,text="Diğer Personel İşlemleri",command=self.add_maas_odeme).pack(side="left", padx=6)
        ttk.Button(row,text="Sil",command=lambda:self.delete_selected(self.maas_tree,"maas_odeme")).pack(side="right")
        # Banka hareketleri
        bar=ttk.Frame(self.banka_tab); bar.pack(fill="x")
        ttk.Label(bar,text="Banka Giriş / Çıkış İşlemleri",font=("Segoe UI",15,"bold")).pack(side="left")
        ttk.Button(bar,text="Yeni Banka İşlemi",command=self.add_banka_hareket).pack(side="right")
        self.banka_tree=self._tree(self.banka_tab,("id","tarih","banka","hesap","yon","karsi_taraf","aciklama","tutar"),("ID","Tarih","Banka","Hesap","İşlem","Gönderici / Alıcı","Açıklama","Tutar TL"),(45,100,130,100,105,200,175,110))
        self.banka_ozet=ttk.Label(self.banka_tab,text="Banka net hareketi: 0,00 TL",font=("Segoe UI",11,"bold")); self.banka_ozet.pack(anchor="w",pady=5)
        row=ttk.Frame(self.banka_tab); row.pack(fill="x",pady=6)
        ttk.Button(row,text="Düzenle",command=lambda:self.edit_selected(self.banka_tree,"banka_hareket")).pack(side="left")
        ttk.Button(row,text="Sil",command=lambda:self.delete_selected(self.banka_tree,"banka_hareket")).pack(side="right")

    def add_stok_hareket(self):
        with connect() as c: items=c.execute("SELECT id,ad FROM stok ORDER BY ad").fetchall()
        if not items: return messagebox.showinfo("Stok yok","Önce Stok / Depo sekmesinden stok kalemi ekleyin.",parent=self)
        d=self.prompt("Stok Hareketi",[("tarih","Tarih (GG.AA.YYYY)","entry",None),("stok","Stok kalemi","combo",[f"{i} - {n}" for i,n in items]),("yon","Yön","combo",["Giriş","Çıkış"]),("miktar","Miktar","entry",None),("aciklama","Açıklama","entry",None)])
        if not d:return
        try:
            dt=d["tarih"] or date.today().isoformat(); datetime.strptime(dt,"%Y-%m-%d"); sid=int(d["stok"].split(" - ",1)[0]); qty=parse_amount(d["miktar"])
            if qty<=0: raise ValueError("Miktar sıfırdan büyük olmalı.")
            with connect() as c:
                current=c.execute("SELECT miktar FROM stok WHERE id=?",(sid,)).fetchone()[0]
                new=current+qty if d["yon"]=="Giriş" else current-qty
                if new<0: raise ValueError("Çıkış miktarı mevcut stoktan fazla olamaz.")
                c.insert_shared("INSERT INTO stok_hareket(tarih,stok_id,yon,miktar,aciklama) VALUES(?,?,?,?,?)",(dt,sid,d["yon"],qty,d["aciklama"]))
                c.execute("UPDATE stok SET miktar=? WHERE id=?",(new,sid))
            self._refresh_selected_module()
        except Exception as e: messagebox.showerror("Stok hareketi kaydedilemedi",str(e),parent=self)

    def add_advance_offset(self, personel_id=None):
        query = ADVANCE_BALANCES
        params = ()
        if personel_id is not None:
            query += " AND a.personel_id=?"
            params = (personel_id,)
        with connect() as db:
            advances = db.execute(query + " GROUP BY a.id HAVING kalan_kurus>0 ORDER BY a.tarih,a.id",
                                  params).fetchall()
        if not advances:
            return messagebox.showinfo("Avans mahsubu", "Mahsup edilecek açık avans yok.", parent=self)
        choices = {f"#{aid} | {name} | {display_date(day)} | Kalan {display_advance(cents)} TL": aid
                   for aid, day, name, cents, _ in advances}
        data = self.prompt("Avans Mahsup Et", [
            ("avans", "Açık avans", "combo", list(choices)),
            ("tarih", "Mahsup tarihi", "entry", None),
            ("donem", "Maaş dönemi (YYYY-AA)", "entry", None),
            ("tutar", "Maaştan düşülen tutar (TL)", "entry", None),
            ("aciklama", "Açıklama", "entry", None),
        ], {"donem": date.today().strftime("%Y-%m")})
        if not data:
            return
        try:
            day = date.fromisoformat(data["tarih"] or date.today().isoformat()).isoformat()
            period = date.fromisoformat(data["donem"] + "-01").strftime("%Y-%m")
            cents = mastarci_odeme_kurus(data["tutar"])
            with connect() as db:
                inserted = db.insert_shared("""INSERT INTO maas_odeme
                    (tarih,personel_id,donem,tutar,yontem,aciklama,islem_turu,avans_id)
                    SELECT ?,personel_id,?,?,'',?,?,id FROM maas_odeme WHERE id=?""",
                    (day, period, cents / 100, data["aciklama"], ADVANCE_OFFSET, choices[data["avans"]]))
                if inserted.rowcount != 1:
                    raise ValueError("Seçilen avans artık mevcut değil.")
            self._refresh_selected_module()
        except (ValueError, sqlite3.Error) as error:
            messagebox.showerror("Avans mahsubu kaydedilemedi", str(error), parent=self)

    def add_maas_odeme(self, personel_id=None, kind=None):
        with connect() as db:
            if personel_id is None:
                items = db.execute("SELECT id,ad FROM personel ORDER BY ad").fetchall()
            else:
                items = db.execute("SELECT id,ad FROM personel WHERE id=?", (personel_id,)).fetchall()
        if not items:
            return messagebox.showinfo("Personel yok", "Kayıtlı bir personel seçin.", parent=self)
        fields = [
            ("tarih", "İşlem tarihi", "entry", None),
            ("personel", "Personel", "combo", [f"{i} - {n}" for i, n in items]),
            ("islem_turu", "İşlem türü", "combo", [kind] if kind else list(("Maaş", "Nakit Avans", "Mesai", "Kesinti"))),
            ("donem", "Dönem (YYYY-AA)", "entry", None),
            ("tutar", "Tutar (TL)", "entry", None),
        ]
        if kind not in ("Mesai", "Kesinti"):
            fields.append(("yontem", "Ödeme yöntemi (maaş/avans)", "combo", ["Banka", "Nakit", "Diğer"]))
        fields.append(("aciklama", "Açıklama", "entry", None))
        data = self.prompt(f"Personel İşlemi - {kind}" if kind else "Personel İşlemi", fields)
        if not data:
            return
        try:
            day = data["tarih"] or date.today().isoformat()
            datetime.strptime(day, "%Y-%m-%d")
            pid = int(data["personel"].split(" - ", 1)[0])
            amount = parse_amount(data["tutar"])
            if amount <= 0:
                raise ValueError("Tutar sıfırdan büyük olmalı.")
            if data["donem"]:
                datetime.strptime(data["donem"] + "-01", "%Y-%m-%d")
            method = data.get("yontem", "") if data["islem_turu"] in ("Maaş", "Nakit Avans") else ""
            with connect() as db:
                db.insert_shared("""INSERT INTO maas_odeme(tarih,personel_id,donem,tutar,yontem,aciklama,islem_turu)
                    VALUES(?,?,?,?,?,?,?)""", (day, pid, data["donem"], amount,
                    method, data["aciklama"], data["islem_turu"]))
            self._refresh_selected_module()
        except (ValueError, sqlite3.Error) as error:
            messagebox.showerror("Personel işlemi kaydedilemedi", str(error), parent=self)

    def add_banka_hareket(self):
        d=self.prompt("Banka İşlemi",[("tarih","Tarih (GG.AA.YYYY)","entry",None),("banka","Banka adı","entry",None),("hesap","Hesap / IBAN sonu","entry",None),("yon","İşlem","combo",["Para Girişi","Para Çıkışı"]),("karsi_taraf","Gönderici / Alıcı Ad Soyad veya Ünvan","entry",None),("aciklama","Açıklama","entry",None),("tutar","Tutar (TL)","entry",None)])
        if not d:return
        try:
            dt=d["tarih"] or date.today().isoformat(); datetime.strptime(dt,"%Y-%m-%d"); amount=parse_amount(d["tutar"])
            if not d["banka"].strip() or amount<=0:raise ValueError("Banka adı gerekli, tutar sıfırdan büyük olmalı.")
            with connect() as c:c.insert_shared("INSERT INTO banka_hareket(tarih,banka,hesap,yon,aciklama,tutar,karsi_taraf) VALUES(?,?,?,?,?,?,?)",(dt,d["banka"],d["hesap"],d["yon"],d["aciklama"],amount,d["karsi_taraf"]))
            self._refresh_selected_module()
        except Exception as e:messagebox.showerror("Banka işlemi kaydedilemedi",str(e),parent=self)

    def add_cari(self):
        d = self.prompt("Yeni Cari", [("tur","Tür","combo",["Müşteri","Tedarikçi","Diğer"]),
            ("unvan","Ünvan / Ad Soyad","entry",None),("telefon","Telefon","entry",None),
            ("vergi_no","Vergi / T.C. No","entry",None),("notlar","Notlar","entry",None)])
        if not d: return
        if not d["unvan"]: return messagebox.showwarning("Eksik bilgi","Ünvan zorunludur.")
        try:
            with connect() as c:
                c.insert_shared("INSERT INTO cari(tur,unvan,telefon,vergi_no,notlar,created_at) VALUES(?,?,?,?,?,?)",
                    (d["tur"],d["unvan"],d["telefon"],d["vergi_no"],d["notlar"],datetime.now().isoformat(timespec="seconds")))
        except (ValueError, sqlite3.Error) as error:
            return messagebox.showerror("Cari kaydedilemedi", str(error), parent=self)
        self._refresh_selected_module()

    def show_audit_log(self):
        if getattr(self, "current_user", {}).get("role") != "Yönetici":
            return messagebox.showwarning("Yetki gerekli", "İşlem geçmişini yalnızca yönetici görüntüleyebilir.", parent=self)
        win = workspace_window(self)
        win.title("HOYTAŞ | İşlem Geçmişi")
        win.geometry(f"{min(1100, win.winfo_screenwidth() - 48)}x560")
        win.transient(self)
        frm = ttk.Frame(win, padding=14)
        frm.pack(fill="both", expand=True)
        ttk.Label(frm, text="İşlem Geçmişi", font=("Segoe UI", 15, "bold")).pack(anchor="w")
        bar = ttk.Frame(frm)
        bar.pack(fill="x", pady=8)
        ttk.Label(bar, text="Ara").pack(side="left")
        query = tk.StringVar(master=win)
        ttk.Entry(bar, textvariable=query, width=29).pack(side="left", padx=6)
        action = tk.StringVar(master=win, value="Tüm işlemler")
        ttk.Combobox(bar, textvariable=action, values=("Tüm işlemler", *AUDIT_ACTIONS.values()),
                     state="readonly", width=14).pack(side="left")
        ttk.Button(bar, text="Yenile", command=lambda: reload_rows()).pack(side="right")
        ttk.Button(bar, text="Ayrıntı", command=lambda: show_details()).pack(side="right", padx=6)

        grid = ttk.Frame(frm)
        grid.pack(fill="both", expand=True)
        grid.columnconfigure(0, weight=1)
        grid.rowconfigure(0, weight=1)
        columns = ("when", "actor", "section", "action", "customer", "summary")
        tree = ttk.Treeview(grid, columns=columns, show="headings", selectmode="browse")
        for col, label, width in zip(columns,
                ("Kayıt zamanı", "Kullanıcı", "Bölüm", "İşlem", "Cari", "Özet"),
                (140, 115, 120, 90, 160, 325)):
            tree.heading(col, text=label)
            tree.column(col, width=width, minwidth=width, anchor="w")
        tree.tag_configure("alternate", background="#F4F8EF")
        for orient, row, column, sticky in (("vertical", 0, 1, "ns"), ("horizontal", 1, 0, "ew")):
            axis = "y" if orient == "vertical" else "x"
            scroll = ttk.Scrollbar(grid, orient=orient, command=getattr(tree, axis + "view"))
            tree.configure(**{axis + "scrollcommand": scroll.set})
            scroll.grid(row=row, column=column, sticky=sticky)
        tree.grid(row=0, column=0, sticky="nsew")
        status = ttk.Label(frm)
        status.pack(anchor="w", pady=(7, 0))

        groups = {}
        customers = {}

        def customer_name(table, values, record_id):
            if table == "cari":
                return values.get("unvan") or customers.get(record_id, f"Cari #{record_id}")
            customer_id = values.get("cari_id")
            return customers.get(customer_id, f"Cari #{customer_id}") if customer_id else ""

        def field_value(table, field, value):
            if value is None or value == "":
                return "—"
            if field == "cari_id":
                return customer_name(table, {"cari_id": value}, None)
            if field == "tarih":
                return display_date(value)
            if field in ("tutar", "toplam", "birim_fiyat", "pompa_ucreti", "mikser_nakliye_ucreti"):
                try:
                    number = safe_float(value)
                except ValueError:
                    return str(value)
                return f"{number:,.2f}".translate(str.maketrans(",.", ".,")) + " TL"
            return str(value)

        def show_details():
            selection = tree.selection()
            if not selection:
                return
            detail = workspace_window(win)
            detail.title("HOYTAŞ | İşlem Ayrıntısı")
            detail.transient(win)
            detail.geometry("650x460")
            content = tk.Text(detail, wrap="word", padx=14, pady=10, font=("Segoe UI", 10))
            scroll = ttk.Scrollbar(detail, command=content.yview)
            content.configure(yscrollcommand=scroll.set)
            scroll.pack(side="right", fill="y")
            content.pack(fill="both", expand=True)
            for _, timestamp, actor, table, change, record_id, before, after in groups[selection[0]]:
                content.insert("end", f"{AUDIT_SECTIONS.get(table, table)} · {AUDIT_ACTIONS[change]}"
                               f" · Kayıt no {record_id}\n{display_date(timestamp)} {timestamp[11:]} · {actor}\n")
                for field in dict.fromkeys((*before, *after)):
                    if field == "id" or (change == "UPDATE" and before.get(field) == after.get(field)):
                        continue
                    label = AUDIT_FIELDS.get(field, field.replace("_", " ").capitalize())
                    if change == "UPDATE":
                        value = (f"{field_value(table, field, before.get(field))} → "
                                 f"{field_value(table, field, after.get(field))}")
                    else:
                        value = field_value(table, field, (after or before).get(field))
                    content.insert("end", f"{label}   {value}\n")
                content.insert("end", "\n")
            content.configure(state="disabled")

        def display_rows(*_):
            tree.delete(*tree.get_children())
            term = normalize_search_text(query.get())
            count = 0
            for key, group in groups.items():
                _, timestamp, actor, table, change, record_id, before, after = group[0]
                label = AUDIT_ACTIONS[change]
                if action.get() not in ("Tüm işlemler", label):
                    continue
                values = after or before
                customer = customer_name(table, values, record_id)
                if table == "beton_satis":
                    summary = " · ".join(str(item) for item in (
                        display_date(values.get("tarih")), values.get("beton_cinsi"),
                        f"{format_m3(values['miktar_m3'])} m³" if "miktar_m3" in values else "",
                        field_value(table, "toplam", values.get("toplam")),
                        "Cari hareketi bağlı" if len(group) > 1 else "",
                    ) if item)
                else:
                    summary = " · ".join(str(item) for item in (
                        display_date(values.get("tarih")), values.get("kategori") or values.get("belge_no"),
                        values.get("aciklama") or values.get("mastarci")
                        or values.get("ad") or values.get("cek_no"),
                        field_value(table, "tutar", values["tutar"]) if "tutar" in values else "",
                    ) if item)
                shown = (f"{display_date(timestamp)} {timestamp[11:]}", actor,
                         AUDIT_SECTIONS.get(table, table), label, customer or "—",
                         " ".join(summary.split()) or "Ayrıntıda görüntüle")
                searchable = [*shown]
                for _, _, _, source_table, _, source_id, old, new in group:
                    searchable.extend((source_id, old, new, customer_name(source_table, old, source_id),
                                       customer_name(source_table, new, source_id)))
                if term and term not in normalize_search_text(" ".join(map(str, searchable))):
                    continue
                tree.insert("", "end", iid=key, values=shown, tags=("alternate",) if count % 2 else ())
                count += 1
            status.configure(text=f"{count} işlem gösteriliyor · Son 1.000 geçmiş kaydı içinde")

        def reload_rows():
            try:
                with connect() as c:
                    rows = c.execute("""SELECT a.id,a.changed_at,a.actor,a.table_name,a.action,a.record_id,
                        a.old_values,a.new_values,o.operation_id
                        FROM audit_log a LEFT JOIN operation_audit o ON o.audit_id=a.id
                        ORDER BY a.id DESC LIMIT 1000""").fetchall()
                    names = c.execute("SELECT id,unvan FROM cari").fetchall()
            except sqlite3.Error as exc:
                messagebox.showerror("İşlem Geçmişi", f"Kayıtlar okunamadı.\n{exc}", parent=win)
                return
            customers.clear()
            customers.update(names)
            groups.clear()
            groups.update((str(group[0][0]), group) for group in audit_display_groups(rows))
            display_rows()

        query.trace_add("write", display_rows)
        action.trace_add("write", display_rows)
        tree.bind("<Double-1>", lambda event: show_details() if tree.identify_row(event.y) else None)
        tree.bind("<Return>", lambda _event: show_details())
        reload_rows()

    def manage_users(self):
        if getattr(self, "current_user", {}).get("role") != "Yönetici":
            return messagebox.showwarning("Yetki gerekli", "Üyelikleri yalnızca yönetici yönetebilir.", parent=self)
        if self.membership_client is not None:
            if self.membership_offline:
                return messagebox.showwarning("Çevrimdışı çalışma", "Üyelik yönetimi için merkezi giriş yapın.", parent=self)
            from hybrid_desktop_membership import manage_pending
            from pathlib import Path
            from hybrid_enrollment import read_baseline

            def publish():
                return self.membership_client.publish_baseline(
                    self.membership_session, read_baseline(Path(DB_PATH)))

            with connect() as db:
                publish_available = db.hybrid_slot == 1
            return manage_pending(self, self.membership_client, self.membership_session,
                                  publish if publish_available else None)
        win=workspace_window(self); win.title("Kullanıcı Yönetimi"); win.transient(self); win.grab_set(); win.geometry("520x390")
        frm=ttk.Frame(win,padding=16); frm.pack(fill="both",expand=True)
        ttk.Label(frm,text="Kullanıcı Hesapları",font=("Segoe UI",15,"bold")).pack(anchor="w")
        tree=ttk.Treeview(frm,columns=("id","user","role","active"),show="headings",height=7)
        for col,label,width in [("id","ID",45),("user","Kullanıcı adı",190),("role","Rol",120),("active","Durum",90)]: tree.heading(col,text=label); tree.column(col,width=width)
        tree.pack(fill="both",expand=True,pady=8)
        def reload_users():
            tree.delete(*tree.get_children())
            with connect() as c: rows=c.execute("SELECT id,kullanici_adi,rol,aktif FROM kullanici ORDER BY id").fetchall()
            for row in rows: tree.insert("","end",values=(row[0],row[1],row[2],{1: "Aktif", -1: "Onay bekliyor"}.get(row[3], "Pasif")))
        def add_user():
            d=self.prompt("Yeni Kullanıcı",[("user","Kullanıcı adı","entry",None),("password","Şifre (en az 8 karakter)","entry",None),("role","Rol","combo",["Kullanıcı","Yönetici"])])
            if not d:return
            if not d["user"] or len(d["password"])<8:return messagebox.showerror("Eksik bilgi","Kullanıcı adı gerekli; şifre en az 8 karakter olmalı.",parent=win)
            salt=secrets.token_hex(16)
            try:
                with connect() as c: c.execute("INSERT INTO kullanici(kullanici_adi,parola_hash,salt,rol) VALUES(?,?,?,?)",(d["user"],self._hash_password(d["password"],salt),salt,d["role"]))
            except sqlite3.IntegrityError:return messagebox.showerror("Kullanıcı mevcut","Bu kullanıcı adı zaten kayıtlı.",parent=win)
            reload_users()
        def toggle_user():
            sel=tree.selection()
            if not sel:return messagebox.showinfo("Kayıt seçin","Önce kullanıcı seçin.",parent=win)
            vals=tree.item(sel[0],"values"); uid=int(vals[0])
            if uid==getattr(self,"current_user",{}).get("id"):return messagebox.showwarning("İşlem engellendi","Kendi hesabınızı bu ekrandan devre dışı bırakamazsınız.",parent=win)
            new_active=0 if vals[3]=="Aktif" else 1
            with connect() as c:c.execute("UPDATE kullanici SET aktif=? WHERE id=?",(new_active,uid))
            reload_users()
        row=ttk.Frame(frm); row.pack(fill="x")
        ttk.Button(row,text="Yeni Kullanıcı Ekle",command=add_user).pack(side="left")
        ttk.Button(row,text="Onayla / Aktif-Pasif Yap",command=toggle_user).pack(side="left",padx=8)
        reload_users()

    def add_santiye(self):
        d=self.prompt("Yeni Şantiye",[("ad","Şantiye adı","entry",None),("adres","Adres","entry",None),("yetkili","Yetkili kişi","entry",None),("telefon","Telefon","entry",None),("notlar","Notlar","entry",None)])
        if not d: return
        if not d["ad"]: return messagebox.showwarning("Eksik bilgi","Şantiye adı zorunludur.")
        with connect() as c: c.insert_shared("INSERT INTO santiye(ad,adres,yetkili,telefon,notlar) VALUES(?,?,?,?,?)",(d["ad"],d["adres"],d["yetkili"],d["telefon"],d["notlar"]))
        self._refresh_selected_module()

    def import_edm_invoice(self):
        path = filedialog.askopenfilename(parent=self, title="EDM satış faturası", filetypes=[("PDF", "*.pdf")])
        if not path:
            return
        try:
            with open(path, "rb") as source:
                raw = source.read(500001)
            data = parse_edm_pdf(raw)
            with connect() as db:
                options = edm_choices(db, data)
            if not options:
                raise ValueError("Alıcı vergi numarasına uygun kayıtlı cari yok. Cari değişikliği yapılmadı.")
            labels = {f"{i} - {name} ({vkn or 'VKN kayıtsız'})": i for i, name, vkn in options}
            initial = {"cari": next(iter(labels))} if len(labels) == 1 else {}
            summary = (f"{data['number']} | {data['name']} | VKN {data['recipient']} | "
                       f"Ödenecek: {invoice_money(float(data['net']))} TL")
            selected = self.prompt("EDM Fatura Arşivi", [
                ("cari", summary + " · Cari seç (borç değişmez)", "combo_search", list(labels))
            ], initial)
            if not selected or selected.get("cari") not in labels:
                return
            if not messagebox.askyesno("EDM PDF Arşivle", summary +
                    "\n\nOrijinal PDF seçilen cariye kaydedilecek. Cari borç, satış ve tahsilat değişmeyecek. Onaylıyor musunuz?", parent=self):
                return
            with connect() as db:
                db.execute("BEGIN IMMEDIATE")
                archive_edm(db, labels[selected["cari"]], data, raw)
            self._refresh_selected_module()
            messagebox.showinfo("EDM Fatura", "Fatura arşivlendi. Cari bakiyesi değişmedi.", parent=self)
        except (ImportError, OSError, RuntimeError, ValueError, TypeError, sqlite3.Error) as exc:
            messagebox.showerror("EDM PDF yüklenemedi", str(exc), parent=self)

    def selected_invoice_document(self, tree, *, edit=False, review=False):
        selection = tree.selection()
        if not selection:
            return messagebox.showinfo("Fatura seçin", "Önce bir satış faturası taslağı seçin.", parent=tree)
        values = tree.item(selection[0], "values")
        if tree["columns"][1] == "tur" and values[1] != "Satış":
            return messagebox.showinfo("Satış taslağı", "Bu işlem için bir satış faturası taslağı seçin.", parent=tree)
        invoice_id = int(values[0])
        with connect() as db:
            edm_row = db.execute("SELECT belge_no,belge_bilgileri,durum FROM fatura WHERE id=?", (invoice_id,)).fetchone()
        if edm_row and edm_row[2] == EDM_STATUS:
            if edit:
                return messagebox.showinfo("EDM Arşiv", "Orijinal EDM belgesi düzenlenemez.", parent=tree)
            if not review:
                try:
                    raw = original_edm_pdf(edm_row[1])
                    if raw is None:
                        raise ValueError("Orijinal PDF bulunamadı.")
                    path = filedialog.asksaveasfilename(parent=tree, defaultextension=".pdf",
                        initialfile=edm_row[0] + ".pdf", filetypes=[("PDF", "*.pdf")])
                    if path:
                        with open(path, "wb") as target:
                            target.write(raw)
                    return
                except (OSError, ValueError, KeyError) as exc:
                    return messagebox.showerror("EDM PDF", str(exc), parent=tree)
        if review:
            return self._review_invoice_customer(invoice_id, tree)
        if not edit:
            try:
                return self._preview_then_save_pdf("Fatura Taslağı PDF", cari_id=invoice_id)
            except (OSError, ValueError, RuntimeError, ImportError) as exc:
                return messagebox.showerror("Fatura PDF açılamadı", str(exc), parent=tree)

        with connect() as db:
            invoice = db.execute("""SELECT f.cari_id, f.belge_bilgileri, c.unvan FROM fatura f
                LEFT JOIN cari c ON c.id=f.cari_id WHERE f.id=?""", (invoice_id,)).fetchone()
        if not invoice:
            return messagebox.showinfo("Fatura bulunamadı", "Seçili taslak artık kayıtlı değil.", parent=tree)
        customer_id, stored, customer = invoice
        fields = [
            ("satici_unvan", "Satıcı ticaret unvanı", "entry", None),
            ("satici_adres", "Satıcı iş adresi", "entry", None),
            ("satici_daire", "Satıcı vergi dairesi", "entry", None),
            ("satici_vkn", "Satıcı VKN / TCKN", "entry", None),
            ("alici_adres", "Alıcı fatura adresi", "entry", None),
            ("alici_daire", "Alıcı vergi dairesi (varsa)", "entry", None),
            ("teslim", "Teslim tarihi (GG.AA.YYYY)", "entry", None),
            ("irsaliye", "İrsaliye numarası", "entry", None),
            ("senaryo", "Taslak senaryosu", "combo", list(INVOICE_DRAFT_PROFILES)),
            ("tevkifat_kodu", "Tevkifat kodu ve işlem adı (varsa)", "entry", None),
        ]
        initial = invoice_document_details(stored, customer_id)
        if initial.get("tevkifat_islem_kodu"):
            fields = [field for field in fields if field[0] != "tevkifat_kodu"]
        initial.setdefault("satici_unvan", "HOYTAŞ Hazır Beton")
        values = self.prompt(f"Fatura Belge Bilgileri | {customer or 'Cari seçilmemiş'}", fields, initial)
        if not values:
            return
        try:
            if values["teslim"]:
                values["teslim"] = normalize_fatura_tarihi(values["teslim"])
            tax_id = values["satici_vkn"]
            if tax_id and not re.fullmatch(r"[0-9]{10,11}", tax_id):
                raise ValueError("Satıcı VKN 10, TCKN 11 rakam olmalıdır.")
        except ValueError as exc:
            return messagebox.showerror("Belge bilgileri", str(exc), parent=tree)
        values = {**initial, **values, "cari_id": customer_id}
        with connect() as db:
            result = db.execute("""UPDATE fatura SET belge_bilgileri=?
                WHERE id=? AND cari_id IS ? AND belge_bilgileri=?""",
                (json.dumps(values, ensure_ascii=False), invoice_id, customer_id, stored))
        if not result.rowcount:
            return messagebox.showwarning("Taslak değişti", "Faturayı yenileyin ve belge bilgilerini tekrar açın.", parent=tree)
        messagebox.showinfo("Belge bilgileri", "Fatura belge bilgileri kaydedildi.", parent=tree)

    def _review_invoice_customer(self, invoice_id, parent):
        with connect() as db:
            row = db.execute("""SELECT f.cari_id, f.belge_no, f.belge_bilgileri, c.unvan,
                c.vergi_no, c.telefon FROM fatura f LEFT JOIN cari c ON c.id=f.cari_id
                WHERE f.id=?""", (invoice_id,)).fetchone()
        if not row:
            return messagebox.showinfo("Fatura bulunamadı", "Taslağı yenileyip tekrar seçin.", parent=parent)
        customer_id, number, stored, name, tax_id, phone = row
        details = invoice_document_details(stored, customer_id)
        fields = (
            ("Cari unvanı", name),
            ("VKN / TCKN", tax_id),
            ("Fatura adresi", details.get("alici_adres")),
            ("Vergi dairesi", details.get("alici_daire")),
            ("Telefon", phone),
            ("Taslak senaryosu", details.get("senaryo") or "Seçilmedi"),
        )
        issues = []
        if not name:
            issues.append("Cari unvanı eksik.")
        if not re.fullmatch(r"[0-9]{10,11}", tax_id or ""):
            issues.append("VKN / TCKN biçimini kontrol edin.")
        if not details.get("alici_adres"):
            issues.append("Fatura adresi eksik.")
        if not details.get("senaryo"):
            issues.append("Belge senaryosu seçilmemiş.")
        window = workspace_window(self)
        window.title("Fatura Cari Kontrolü")
        window.transient(self)
        body = ttk.Frame(window, padding=20)
        body.pack(fill="both", expand=True)
        ttk.Label(body, text=f"Cari kontrolü · {number or 'Fatura taslağı'}",
                  font=("Segoe UI", 14, "bold")).grid(row=0, columnspan=2, sticky="w", pady=(0, 12))
        for index, (label, value) in enumerate(fields, start=1):
            ttk.Label(body, text=label).grid(row=index, column=0, sticky="nw", padx=(0, 18), pady=4)
            ttk.Label(body, text=value or "—", wraplength=410).grid(row=index, column=1, sticky="w", pady=4)
        ttk.Label(body, text=" ".join(issues) if issues else "Cari alanları yerel kontrolden geçti.",
                  foreground="#815224" if issues else "#315B46", wraplength=550).grid(
                      row=7, columnspan=2, sticky="w", pady=(12, 4))
        ttk.Label(body, text="GİB mükellef durumu sorgulanmadı.").grid(row=8, columnspan=2, sticky="w")
        ttk.Button(body, text="Kapat", command=window.destroy).grid(row=9, column=1, sticky="e", pady=(14, 0))
        return window

    def match_concrete_invoice(self, cari_context):
        customer, name = cari_context
        with connect() as db:
            available = uninvoiced_sales(db, customer)
            invoices = db.execute("""SELECT id,belge_no,tahsil_edilecek,belge_bilgileri FROM fatura
                WHERE cari_id=? AND durum NOT IN ('İptal edildi','EDM Arşiv') ORDER BY tarih,id""", (customer,)).fetchall()
        if not available:
            return messagebox.showinfo("Satış bulunamadı", "Bu caride eşleştirilebilir beton satışı yok.", parent=self)
        window = workspace_window(self)
        window.title("Beton Satışını Faturaya Bağla")
        window.geometry("980x480")
        window.transient(self)
        body = ttk.Frame(window, padding=14)
        body.pack(fill="both", expand=True)
        ttk.Label(body, text=f"Cari: {name}", font=("Segoe UI", 15, "bold")).pack(anchor="w", pady=(0, 8))
        options = ttk.LabelFrame(body, text="Fatura", padding=10)
        options.pack(side="right", fill="y", padx=(10, 0))
        mode = tk.StringVar(window, "new")
        for label, option in (("Yeni Fatura Taslağı", "new"), ("Mevcut Faturayı Seç", "existing")):
            ttk.Radiobutton(options, text=label, value=option, variable=mode).pack(anchor="w", pady=4)
        invoice_choices = {f"{number} · {amount:,.2f} TL · #{fid}": fid
                           for fid, number, amount, details in invoices
                           if not stored_details(details).get("cari_isleme")}
        picker = ttk.Combobox(options, values=list(invoice_choices), width=30, state="readonly")
        picker.pack(fill="x", pady=6)
        ttk.Label(options, text="Normal ve tevkifatlı satış faturaları.\nİşlem kodu ve dayanak yeni taslak formunda.",
                  wraplength=240).pack(anchor="w", pady=6)
        dates = ttk.Frame(body)
        dates.pack(fill="x", pady=(0, 6))
        start = tk.StringVar(window)
        end = tk.StringVar(window)
        for label, variable in (("Başlangıç", start), ("Bitiş", end)):
            ttk.Label(dates, text=label).pack(side="left", padx=(0, 4))
            entry = DateEntry(dates, width=12, textvariable=variable)
            entry.pack(side="left", padx=(0, 8))
            entry.bind("<Return>", lambda _event: apply_period())
        ttk.Button(dates, text="Uygula", command=lambda: apply_period()).pack(side="left")
        ttk.Label(body, text="Tarih biçimi GG.AA.YYYY · Boş tarih sınır koymaz.").pack(anchor="w")
        status = ttk.Label(body, style="CariSummary.TLabel", padding=(8, 5))
        status.pack(side="bottom", fill="x", pady=(6, 0))
        table = self._tree(body, ("id", "tarih", "santiye", "m3", "borc"),
                           ("ID", "Tarih", "Şantiye", "Miktar (m³)", "Satış Borcu"),
                           (50, 90, 175, 100, 100), show_id=False, print_button=False)
        table.unbind("<Double-1>")
        table.unbind("<Button-3>")
        table.unbind("<Control-Button-1>")
        table._search_entry.configure(width=18)
        totals_by_id = {row[0]: (row[3], row[4]) for row in available}

        def update_selection(_event=None):
            amounts = [totals_by_id[int(table.set(item, "id"))] for item in table.selection()]
            status.configure(text=f"{len(amounts)} satış seçili · "
                             f"{format_m3(sum(row[0] for row in amounts))} m³ · "
                             f"{invoice_money(sum(cents(row[1]) for row in amounts) / 100)} TL")

        def apply_period():
            try:
                lower = normalize_fatura_tarihi(start.get()) if start.get().strip() else None
                upper = normalize_fatura_tarihi(end.get()) if end.get().strip() else None
                rows = sales_in_period(available, lower, upper)
            except ValueError as exc:
                messagebox.showinfo("Tarih aralığı", str(exc), parent=window)
                return False
            self.fill_tree(table, [(sid, day, site, format_m3(qty), f"{value:,.2f}")
                                   for sid, day, site, qty, value in rows])
            update_selection()
            return True

        def select_period():
            if apply_period():
                table.selection_set(table.get_children())
                update_selection()

        ttk.Button(table._search_entry.master, text="Listelenenleri Seç",
                   command=select_period).pack(side="right", padx=(6, 0))
        table.bind("<<TreeviewSelect>>", update_selection)
        apply_period()
        selection = None

        def choose():
            nonlocal selection
            if not apply_period():
                return
            sales = tuple(int(table.set(item, "id")) for item in table.selection())
            invoice = invoice_choices.get(picker.get())
            if not sales or (mode.get() == "existing" and invoice is None):
                return messagebox.showinfo("Seçim gerekli", "Satışları ve gerekiyorsa faturayı seçin.", parent=window)
            selection = sales, invoice if mode.get() == "existing" else None
            window.destroy()

        ttk.Button(options, text="Devam Et", command=choose).pack(fill="x", pady=(12, 4))
        ttk.Button(options, text="Vazgeç", command=window.destroy).pack(fill="x")
        window.bind("<Escape>", lambda _event: window.destroy())
        window.grab_set()
        self.wait_window(window)
        if selection is None:
            return
        sale_ids, invoice_id = selection
        if invoice_id is None:
            return self.add_fatura(cari_context, sale_ids=sale_ids, post=True)
        try:
            with connect() as db:
                sales = selected_sales(db, customer, sale_ids, index_beton_movements(db)[0])
                invoice = invoice_quote(db, customer, invoice_id)
            if abs(invoice[5] - sum(row[2] for row in sales)) > 0.000001:
                raise ValueError("Faturanın miktarı seçili beton satışlarının toplamına eşit olmalıdır.")
            approved, manual = choose_manual_invoice_debit(self.prompt, customer, invoice[2])
            if not approved or not self._confirm_invoice_posting(cari_context, sales, invoice[2], invoice[3], manual=manual):
                return
            with connect() as db:
                db.execute("BEGIN IMMEDIATE")
                if (invoice_quote(db, customer, invoice_id) != invoice or
                        selected_sales(db, customer, sale_ids, index_beton_movements(db)[0]) != sales):
                    raise ValueError("Satış veya fatura değişti. İşlemi yeniden açın.")
                post_invoice(db, customer, invoice_id, invoice, sales, manual)
            messagebox.showinfo("Fatura eşleştirildi", "Fatura bağlantısı ve cari farkı kaydedildi.", parent=self)
        except (ValueError, sqlite3.Error) as exc:
            messagebox.showerror("Fatura eşleştirilemedi", str(exc), parent=self)

    def _confirm_invoice_posting(self, customer, sales, payable, paid=0, operation="", taxes=None, lines=(), manual=None):
        sale_debt = sum(cents(row[3]) for row in sales)
        manual_amount = cents(manual[4]) if manual else 0
        delta = cents(payable) - sale_debt - manual_amount
        message = (f"{customer[1]}\n\n"
                   f"Mevcut satış borcu: {invoice_money(sale_debt / 100)} TL\n"
                   f"Seçilen manuel fatura borcu: {invoice_money(manual_amount / 100)} TL\n"
                   f"Fatura tahsil edilecek: {invoice_money(payable)} TL\n"
                   f"Faturaya kaydedilmiş tahsilat: {invoice_money(paid)} TL\n"
                   f"Cariye işlenecek fark: {'+' if delta > 0 else ''}{invoice_money(delta / 100)} TL")
        if sales:
            days = sorted(row[1] for row in sales)
            message += f"\nSatış dönemi: {display_date(days[0])} – {display_date(days[-1])}"
        if lines:
            totals = {}
            for line in lines:
                label = "Hazır Beton" if line["birim"] == "m³" else line["ad"]
                totals[label] = totals.get(label, 0) + line["tutar_kurus"]
            message += "\n\nSatıştan aktarılan KDV hariç kalemler:"
            for label, amount in totals.items():
                message += f"\n{label}: {invoice_money(amount / 100)} TL"
        if taxes is not None:
            base, vat, withheld = taxes
            message += (f"\n\nMatrah: {invoice_money(base)} TL · KDV: {invoice_money(vat)} TL"
                        f"\nTevkifat: {invoice_money(withheld)} TL")
        if operation:
            message += f"\n{operation}"
        if manual:
            message += f"\nBağlanacak cari hareket: #{manual[0]} · {manual[3]}"
        else:
            message += "\n\nBu fatura için ayrıca borç kaydı girdiyseniz önce cari hareketleri kontrol edin."
        return messagebox.askyesno("Fatura ve Cari Farkı Önizleme", message, parent=self)

    def show_invoice_tax_options(self):
        import webbrowser
        window = workspace_window(self)
        window.title("Fatura Türleri ve GİB İşlem Kodları")
        window.geometry("860x560")
        window.transient(self)
        body = ttk.Frame(window, padding=12)
        body.pack(fill="both", expand=True)
        ttk.Label(body, text="Normal (SATIŞ) · Tevkifatlı (TEVKIFAT)",
                  font=("Segoe UI", 12, "bold")).pack(anchor="w")
        ttk.Label(body, text=("4/10 hesaplanan KDV'nin kesinti oranıdır. Tebliğ I/C-2.1.3.1/b, belirlenmiş alıcılar bölümüdür. "
                              "İşlem ve alıcı koşullarını dayanak metinden kontrol edin."),
                  wraplength=810).pack(anchor="w", pady=6)
        table = self._tree(body, ("kod", "islem", "oran", "dayanak"),
                           ("Kod", "İşlem", "Oran", "Tebliğ I/C"), (60, 480, 65, 120), print_button=False)
        self.fill_tree(table, [(code, label.split(" · ")[1], f"{rate}/10", basis)
                               for label, (code, rate, basis) in WITHHOLDING_LABELS.items()])
        ttk.Button(body, text="GİB Tebliğini Aç", command=lambda: webbrowser.open(GIB_TEBLIG)).pack(anchor="e", pady=6)

    def add_fatura(self, cari_context=None, *, sale_ids=(), post=False):
        """Yerel taslak: m³, KDV ve seçilen tevkifat oranından net tahsilatı hesapla."""
        with connect() as c:
            cariler = c.execute("SELECT id,unvan FROM cari ORDER BY unvan").fetchall()
        if not cariler:
            return messagebox.showinfo("Cari gerekli", "Önce cari hesap ekleyin.", parent=self)
        names = [f"{i} - {n}" for i,n in cariler]
        sales = ()
        if sale_ids:
            try:
                with connect() as db:
                    sales = selected_sales(db, cari_context[0], sale_ids, index_beton_movements(db)[0])
            except (ValueError, sqlite3.Error) as exc:
                return messagebox.showerror("Satış seçimi", str(exc), parent=self)
        lines = concrete_invoice_lines(sales)
        d = self._prompt_for_cari(cari_context, "Yeni Satış Faturası Taslağı", [
            ("tarih", "Fatura tarihi (GG.AA.YYYY)", "entry", None),
            ("cari", "Faturanın kesileceği cari", "combo_search", names),
            ("belge", "Fatura / belge numarası", "entry", None),
            ("aciklama", "Mal/hizmet, şantiye ve teslim açıklaması", "entry", None),
            *([] if lines else [
                ("miktar", "Teslim edilen beton (m³; ör. 30,5)", "entry", None),
                ("fiyat", "KDV hariç birim fiyat (TL/m³)", "entry", None),
            ]),
            ("kdv", "KDV oranı (%)", "combo", ["20","10","1","0"]),
            ("tur", "Fatura türü", "combo", ["Normal", "Tevkifatlı"]),
            ("kod", "GİB işlem kodu · işlem adı · oran", "withholding_code", list(WITHHOLDING_LABELS))
        ], {"_invoice_lines": lines, "_invoice_post": post})
        if not d:
            return
        try:
            tarih = d["tarih"] or date.today().isoformat()
            tarih = normalize_fatura_tarihi(tarih)
            if lines:
                miktar = float(sum(Decimal(line["miktar"]) for line in lines if line["birim"] == "m³"))
                beton_kurus = sum(line["tutar_kurus"] for line in lines if line["birim"] == "m³")
                fiyat = (beton_kurus / 100) / miktar if miktar else 0
            else:
                miktar = parse_amount(d["miktar"])
                fiyat = parse_amount(d["fiyat"])
            kdv_oran = parse_amount(d["kdv"])
            if miktar <= 0 or fiyat < 0 or not 0 <= kdv_oran <= 100:
                raise ValueError("Miktar, fiyat veya KDV oranı geçersiz.")
            tur = d["tur"]
            operation = WITHHOLDING_LABELS.get(d.get("kod", ""))
            if d.get("kod") not in ("", "Seçiniz", None) and operation is None:
                raise ValueError("GİB işlem kodunu açıklamalı listeden seçin.")
            if tur == "Normal" and operation:
                raise ValueError("GİB tevkifat kodu için fatura türünü Tevkifatlı seçin.")
            if tur == "Tevkifatlı" and operation is None:
                raise ValueError("Tevkifatlı fatura için GİB işlem kodunu listeden seçin.")
            tevkifat_oran = operation[1] / 10 if operation else 0.0
            if cari_context is None and d["cari"] not in names:
                raise ValueError("Listeden kayıtlı bir cari hesap seçin.")
            cari_id = cari_context[0] if cari_context is not None else int(d["cari"].split(" - ", 1)[0])
            base_cents = (sum(line["tutar_kurus"] for line in lines) if lines else
                          cents(Decimal(str(miktar)) * Decimal(str(fiyat))))
            vat_cents = cents(Decimal(base_cents) * Decimal(str(kdv_oran)) / 10000)
            withholding_cents = cents(Decimal(vat_cents) * Decimal(str(tevkifat_oran)) / 100)
            ara, kdv_tutar, toplam, tevkifat_tutar, net = (
                value / 100 for value in (base_cents, vat_cents, base_cents + vat_cents,
                                         withholding_cents, base_cents + vat_cents - withholding_cents))
            if sales and abs(miktar - sum(row[2] for row in sales)) > 0.000001:
                raise ValueError("Fatura miktarı seçili beton satışlarının toplamına eşit olmalıdır.")
            if not d["belge"].strip():
                raise ValueError("Belge numarası boş bırakılamaz.")
            operation_label = f"{d['kod']} · KDVGUT I/C-{operation[2]}" if operation else ""
            details = ({"cari_id": cari_id, "tevkifat_kodu": operation_label,
                        "tevkifat_islem_kodu": operation[0]} if operation else {})
            if lines:
                details["kalemler"] = lines
            manual = None
            if post:
                if net <= 0:
                    raise ValueError("Cariye işlenecek faturanın tahsil edilecek tutarı pozitif olmalıdır.")
                approved, manual = choose_manual_invoice_debit(self.prompt, cari_id, net)
                if not approved or not self._confirm_invoice_posting(cari_context, sales, net, operation=operation_label,
                                                     taxes=(ara, kdv_tutar, tevkifat_tutar), lines=lines, manual=manual):
                    return
            with connect() as c:
                c.execute("BEGIN IMMEDIATE")
                if sales and selected_sales(c, cari_id, sale_ids, index_beton_movements(c)[0]) != sales:
                    raise ValueError("Satış değişti. İşlemi yeniden açın.")
                if not c.execute("SELECT 1 FROM cari WHERE id=?", (cari_id,)).fetchone():
                    raise ValueError("Seçilen cari hesap bulunamadı.")
                if c.execute("SELECT 1 FROM fatura WHERE cari_id=? AND belge_no=?",
                             (cari_id, d["belge"].strip())).fetchone():
                    raise ValueError("Bu cariye ait aynı belge numarası zaten kayıtlı.")
                cur = c.insert_shared("""INSERT INTO fatura
                    (tarih,cari_id,belge_no,aciklama,miktar_m3,birim_fiyat,ara_toplam,kdv_oran,kdv_tutar,
                     genel_toplam,durum,fatura_turu,tevkifat_oran,tevkifat_tutar,tahsil_edilecek,odenen,belge_bilgileri)
                    VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,0,?)""",
                    (tarih,cari_id,d["belge"].strip(),d["aciklama"],miktar,fiyat,ara,kdv_oran,
                     kdv_tutar,toplam,"Taslak",tur,tevkifat_oran,tevkifat_tutar,net, json.dumps(details, ensure_ascii=False)))
                if post:
                    posted = invoice_quote(c, cari_id, cur.lastrowid)
                    post_invoice(c, cari_id, cur.lastrowid, posted, sales, manual)
            self._refresh_selected_module()
            messagebox.showinfo("Fatura taslağı kaydedildi",
                f"Ara toplam: {ara:,.2f} TL\nKDV: {kdv_tutar:,.2f} TL\n"
                f"Genel toplam: {toplam:,.2f} TL\nTevkifat: {tevkifat_tutar:,.2f} TL\n"
                f"Tahsil edilecek: {net:,.2f} TL\n\nBu kayıt resmî e-Fatura gönderimi değildir.",
                parent=self)
        except (ValueError, TypeError, sqlite3.Error) as exc:
            messagebox.showerror("Fatura kaydedilemedi", str(exc), parent=self)

    def tahsilat_fatura(self):
        selected = self.fatura_tree.selection()
        if not selected:
            return messagebox.showinfo("Fatura seçin", "Önce bir fatura seçin.", parent=self)
        invoice_id = int(self.fatura_tree.item(selected[0], "values")[0])
        return self._collect_sales_invoice(invoice_id)

    def _collect_selected_invoice(self, tree):
        selection = tree.selection()
        if not selection or tree.set(selection[0], "tur") != "Satış":
            return messagebox.showinfo("Fatura seçin", "Önce tahsilat alınacak satış faturasını seçin.", parent=self)
        return self._collect_sales_invoice(int(tree.set(selection[0], "id")))

    def _collect_sales_invoice(self, invoice_id):
        with connect() as db:
            customer = db.execute("""SELECT c.id,c.unvan FROM fatura f JOIN cari c ON c.id=f.cari_id
                WHERE f.id=? AND f.durum NOT IN ('İptal edildi','EDM Arşiv') AND f.tahsil_edilecek-f.odenen>0.005""", (invoice_id,)).fetchone()
        if not customer:
            return messagebox.showinfo("Tahsilat", "Bu faturanın açık tahsilatı bulunmuyor.", parent=self)
        payment_id = self.cari_tahsilat(customer, invoice_id=invoice_id)
        if payment_id is not None:
            self._offer_payment_receipt("movement", payment_id)

    def cari_tahsilat(self, cari_context=None, *, invoice_id=None):
        """Seçili müşteriden alınan kısmi/tam ödemeyi cari ve para hareketlerine işler."""
        if cari_context is None:
            sel = self.cari_tree.selection()
            if not sel:
                return messagebox.showinfo("Cari seçin", "Önce tahsilat alınacak müşteriyi seçin.", parent=self)
            vals = self.cari_tree.item(sel[0], "values")
            cari_context = int(vals[0]), str(vals[2])
        cari_id, cari_unvan = cari_context
        with connect() as c:
            open_invoices = c.execute("""SELECT id, COALESCE(belge_no,''), tahsil_edilecek-odenen
                FROM fatura WHERE cari_id=? AND durum NOT IN ('İptal edildi','EDM Arşiv') AND tahsil_edilecek-odenen>0.005
                ORDER BY tarih,id""", (cari_id,)).fetchall()
        invoice_options = [f"{fid} - {belge} (Kalan {kalan:.2f} TL)"
                           for fid, belge, kalan in open_invoices if invoice_id is None or fid == invoice_id]
        if invoice_id is None:
            invoice_options.insert(0, "Faturaya bağlama")
        elif not invoice_options:
            return messagebox.showinfo("Tahsilat", "Faturanın açık tahsilatı kalmadı.", parent=self)
        d = self.prompt(f"Cari Tahsilat - {cari_unvan}", [
            ("fatura", "Tahsilatın bağlanacağı fatura (isteğe bağlı)", "combo", invoice_options),
            ("tarih", "Tahsilat tarihi (GG.AA.YYYY)", "entry", None),
            ("tutar", "Alınan tutar (TL)", "entry", None),
            ("yontem", "Ödeme şekli", "combo", ["Nakit", "Banka Havalesi / EFT", "Çek"]),
            ("banka", "Banka adı (banka/çek için)", "entry", None),
            ("cek_no", "Çek numarası (çek ise)", "entry", None),
            ("vade", "Çek vadesi GG.AA.YYYY (çek ise)", "entry", None),
            ("aciklama", "Açıklama", "entry", None)],
            {"_cari_id": cari_id, "_cari_name": cari_unvan})
        if not d: return
        try:
            tarih = normalize_fatura_tarihi(d["tarih"])
            amount = Decimal(str(parse_amount(d["tutar"]))).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
            if not amount.is_finite() or amount <= 0:
                raise ValueError("Tutar sıfırdan büyük olmalı.")
            tutar = float(amount)
            if d["yontem"] == "Çek":
                vade = d["vade"] or tarih
                vade = normalize_fatura_tarihi(vade)
        except (ValueError, InvalidOperation):
            return messagebox.showerror("Hatalı bilgi", "Tarih/vade GG.AA.YYYY biçiminde, tutar sıfırdan büyük olmalıdır.", parent=self)
        aciklama = (d["aciklama"] or f"{cari_unvan} cari tahsilatı")
        selected_id = d.get("fatura", "").split(" - ", 1)[0]
        fatura_id = invoice_id if invoice_id is not None else (int(selected_id) if selected_id.isdigit() else None)
        with connect() as c:
            if d["yontem"] == "Çek":
                c.execute("BEGIN IMMEDIATE")
                from hybrid_cheque_bordro import check_duplicate
                try:
                    check_duplicate(c,d["cek_no"],d["banka"])
                except ValueError as error:
                    return messagebox.showerror("Çek kaydedilemedi",str(error),parent=self)
            if fatura_id is not None:
                updated = c.execute("""UPDATE fatura SET odenen=odenen+?
                    WHERE id=? AND cari_id=? AND durum NOT IN ('İptal edildi','EDM Arşiv')
                      AND ? <= ROUND(tahsil_edilecek-odenen, 2)+0.005
                      AND ? <= COALESCE((SELECT ROUND(bakiye,2) FROM cari_bakiye WHERE cari_id=?),0)+0.005""",
                    (tutar, fatura_id, cari_id, tutar, tutar, cari_id))
                if updated.rowcount != 1:
                    return messagebox.showerror("Fatura tutarı", "Tutar, açık fatura tutarını veya cari borç bakiyesini aşıyor ya da fatura tahsilata kapalı.", parent=self)
                c.insert_shared("INSERT INTO fatura_tahsilat(fatura_id,tarih,tutar,yontem,aciklama) VALUES(?,?,?,?,?)",
                          (fatura_id,tarih,tutar,d["yontem"],aciklama))
            # Tahsilat, cari borcunu yalnızca alınan tutar kadar azaltır.
            payment_id = c.insert_shared("INSERT INTO hareket(tarih,cari_id,tur,kategori,aciklama,tutar,odeme_yontemi) VALUES(?,?,?,?,?,?,?)",
                      (tarih, cari_id, "Alacak", "Tahsilat", aciklama, tutar, d["yontem"])).lastrowid
            # Tahsilat gelir hareketi olarak raporlanır; satış borcu ayrıca korunur.
            c.insert_shared("INSERT INTO hareket(tarih,cari_id,tur,kategori,aciklama,tutar,odeme_yontemi) VALUES(?,?,?,?,?,?,?)",
                      (tarih, cari_id, "Gelir", "Tahsilat", aciklama, tutar, d["yontem"]))
            if d["yontem"] == "Nakit":
                c.insert_shared("INSERT INTO nakit_kasa(tarih,yon,kaynak,aciklama,tutar,kullanici) VALUES(?,?,?,?,?,?)",
                          (tarih, "Para Girişi", "Cari Tahsilat", f"{cari_unvan} - {aciklama}", tutar, getattr(self, "current_user", {}).get("username", "")))
            elif d["yontem"] == "Banka Havalesi / EFT":
                c.insert_shared("INSERT INTO banka_hareket(tarih,banka,hesap,yon,aciklama,tutar) VALUES(?,?,?,?,?,?)",
                          (tarih, d["banka"] or "Banka", "", "Para Girişi", f"{cari_unvan} - {aciklama}", tutar))
            else:
                cek_no = d["cek_no"] or f"TAH-{datetime.now().strftime('%Y%m%d%H%M%S')}"
                c.insert_shared("INSERT INTO cek(yon,banka,banka_kodu,cari_id,cek_no,kesideci_lehtar,vade,tutar,durum,notlar) VALUES(?,?,?,?,?,?,?,?,?,?)",
                          ("Alınan", d["banka"] or "", "", cari_id, cek_no, cari_unvan, vade, tutar, "Bekliyor", aciklama))
        self._refresh_selected_module()
        messagebox.showinfo("Tahsilat kaydedildi", f"{tutar:,.2f} TL tahsilat kaydedildi. Cari bakiye alınan tutar kadar düşürüldü.", parent=self)
        return payment_id

    def toggle_cari_archive(self):
        selected = self.cari_tree.selection()
        if not selected:
            return messagebox.showinfo("Cari seçin", "Önce bir cari hesap seçin.", parent=self)
        values = self.cari_tree.item(selected[0], "values")
        cari_id = int(values[0])
        archived = int(self.cari_arsiv_goster.get())
        action = "arşivden çıkarılsın" if archived else "arşive alınsın"
        if not messagebox.askyesno("Cari arşivi", f"{values[2]} {action} mı? Cari geçmişi korunur.", parent=self):
            return
        with connect() as db:
            db.execute("UPDATE cari SET arsivli=? WHERE id=? AND arsivli=?", (1-archived, cari_id, archived))
        self.refresh_cari()

    def refresh_cari(self):
        if not hasattr(self,"cari_tree"): return
        with connect() as c:
            raw=c.execute("""SELECT c.id,c.tur,c.unvan,c.telefon,c.vergi_no,
                b.toplam_borc,b.toplam_alacak,b.bakiye
                FROM cari c JOIN cari_bakiye b ON b.cari_id=c.id
                WHERE c.arsivli=? ORDER BY c.unvan COLLATE NOCASE""",
                (int(self.cari_arsiv_goster.get()),)).fetchall()
        rows=[]; row_tags={}
        for r in raw:
            borc, alacak, bakiye = safe_float(r[5] or 0), safe_float(r[6] or 0), safe_float(r[7] or 0)
            rows.append((r[0],r[1],r[2],r[3],r[4],f"{borc:.2f}",f"{alacak:.2f}",f"{bakiye:.2f}"))
            row_tags[str(r[0])] = ("debt_partial" if alacak > 0.005 else "debt_unpaid") if bakiye > 0.005 else "debt_closed"
        self.cari_tree._row_tags=row_tags
        self.fill_tree(self.cari_tree,rows)

    def add_hareket(self, cari_context=None):
        with connect() as c: cariler = c.execute("SELECT id,unvan FROM cari ORDER BY unvan").fetchall()
        names = [NO_CUSTOMER_SELECTION] + [f"{i} - {n}" for i,n in cariler]
        d = self._prompt_for_cari(cari_context, "Yeni Gelir / Gider", [("tarih","Tarih (GG.AA.YYYY)","entry",None),
            ("tur","Tür","combo",["Gelir","Gider","Borç","Alacak"]),("kategori","Kategori","combo",["Satış","Alış","Tahsilat","Ödeme","Maaş","Yakıt","Kira","Diğer"]),
            ("cari","Cari","combo",names),("aciklama","Açıklama","entry",None),("tutar","Tutar (TL)","entry",None),
            ("odeme","Ödeme yöntemi","combo",["Nakit","Banka","Kredi Kartı","Çek","Diğer"])])
        if not d: return
        try:
            tarih = d["tarih"] or datetime.now().strftime("%Y-%m-%d")
            datetime.strptime(tarih,"%Y-%m-%d")
            tutar = parse_amount(d["tutar"])
            if tutar <= 0: raise ValueError()
            cari_id = int(d["cari"].split(" - ",1)[0]) if " - " in d["cari"] else None
        except ValueError:
            return messagebox.showerror("Hatalı bilgi","Tarih GG.AA.YYYY biçiminde, tutar ise sıfırdan büyük sayı olmalıdır.")
        if cari_id and d["odeme"]=="Çek":
            return messagebox.showinfo("Çek işlemi","Cari çekleri Çek Girişi ekranından kaydedin; cari hareket otomatik oluşur.",parent=self)
        with connect() as c:
            c.insert_shared("INSERT INTO hareket(tarih,cari_id,tur,kategori,aciklama,tutar,odeme_yontemi) VALUES(?,?,?,?,?,?,?)",
                (tarih,cari_id,d["tur"],d["kategori"],d["aciklama"],tutar,d["odeme"]))
        self._refresh_selected_module()

    def add_cek(self, cari_context=None):
        with connect() as c: cariler=c.execute("SELECT id,unvan FROM cari ORDER BY unvan").fetchall()
        names=[NO_CUSTOMER_SELECTION]+[f"{i} - {n}" for i,n in cariler]
        banks=["010 - T.C. Ziraat Bankası","012 - Türkiye Halk Bankası","015 - Türkiye Vakıflar Bankası","032 - Türk Ekonomi Bankası","046 - Akbank","062 - Türkiye Garanti Bankası","064 - Türkiye İş Bankası","067 - Yapı ve Kredi Bankası","111 - QNB Bank","134 - DenizBank","203 - Albaraka Türk","206 - Türkiye Finans","208 - Kuveyt Türk","210 - Vakıf Katılım","211 - Türkiye Emlak Katılım","214 - Şekerbank","223 - Alternatif Bank","999 - Diğer / listede yok"]
        d=self._prompt_for_cari(cari_context, "Yeni Çek",[("yon","Yön","combo",["Alınan","Verilen"]),("banka","Banka adı ve kodu","combo",banks), ("cari","İlgili cari hesap","combo",names),
            ("cek_no","Çek No","entry",None),("taraf","Keşideci / Lehtar","entry",None),("vade","Vade (GG.AA.YYYY)","entry",None),("tutar","Tutar (TL)","entry",None),
            ("durum","Durum","combo",list(CHEQUE_STATES)),("notlar","Notlar","entry",None)])
        if not d:return
        try:
            datetime.strptime(d["vade"],"%Y-%m-%d"); tutar=parse_amount(d["tutar"]);
            if tutar<=0: raise ValueError
            cari_id=int(d["cari"].split(" - ",1)[0]) if " - " in d["cari"] else None
            banka_kodu,banka=(d["banka"].split(" - ",1)+[""])[:2] if " - " in d["banka"] else ("",d["banka"])
        except ValueError:return messagebox.showerror("Hatalı bilgi","Vade GG.AA.YYYY biçiminde ve tutar sıfırdan büyük olmalıdır.")
        try:
            with connect() as c:
                c.execute("BEGIN IMMEDIATE")
                from hybrid_cheque_bordro import check_duplicate
                check_duplicate(c,d["cek_no"],banka,banka_kodu)
                cheque = c.insert_shared("INSERT INTO cek(yon,banka,banka_kodu,cari_id,cek_no,kesideci_lehtar,vade,tutar,durum,notlar) VALUES(?,?,?,?,?,?,?,?,?,?)",(d["yon"],banka,banka_kodu,cari_id,d["cek_no"],d["taraf"],d["vade"],tutar,d["durum"],d["notlar"]))
                if cari_id:
                    # Alınan çek müşteri alacağını tahsilat gibi azaltır; verilen çek
                    # ise cari borcu/alacak yönünde ters etki oluşturur.
                    move_type = "Alacak" if d["yon"] == "Alınan" else "Borç"
                    c.insert_shared("INSERT INTO hareket(tarih,cari_id,tur,kategori,aciklama,tutar,odeme_yontemi) VALUES(?,?,?,?,?,?,?)",(datetime.now().strftime("%Y-%m-%d"),cari_id,move_type,"Çek",cheque_movement_description(cheque.lastrowid, d["yon"], d["cek_no"], banka),tutar,"Çek"))
        except (ValueError,sqlite3.Error) as error:
            return messagebox.showerror("Çek kaydedilemedi",str(error),parent=self)
        self._refresh_selected_module()

    def add_stok(self):
        d = self.prompt("Stok Kalemi", [("kod","Stok Kodu","entry",None),("ad","Malzeme Adı","entry",None),
            ("birim","Birim","combo",["Adet","Kg","Ton","m³","Litre","Metre","Paket"]),
            ("miktar","Miktar","entry",None),("fiyat","Birim Fiyat (TL)","entry",None)])
        if not d: return
        try:
            miktar=parse_amount(d["miktar"] or "0")
            fiyat=parse_amount(d["fiyat"] or "0")
            if not d["ad"] or miktar < 0 or fiyat < 0: raise ValueError()
        except ValueError:
            return messagebox.showerror("Hatalı bilgi","Malzeme adı gerekli; miktar ve fiyat negatif olamaz.")
        with connect() as c:
            c.insert_shared("INSERT INTO stok(kod,ad,birim,miktar,birim_fiyat) VALUES(?,?,?,?,?)",
                      (d["kod"],d["ad"],d["birim"],miktar,fiyat))
        self._refresh_selected_module()

    def edit_personel_payment(self, personel_id):
        with connect() as db:
            row = db.execute("""SELECT p.ad, COALESCE(o.iban,'') FROM personel p
                LEFT JOIN personel_odeme_bilgisi o ON o.personel_id=p.id WHERE p.id=?""",
                (personel_id,)).fetchone()
        if row is None:
            return
        data = self.prompt("Personel Ödeme Bilgileri",
            [("ad", "Ad Soyad", "entry", None), ("iban", "IBAN", "entry", None)],
            {"ad": row[0], "iban": row[1]})
        if not data:
            return
        try:
            if not data["ad"]:
                raise ValueError("Ad soyad zorunludur.")
            iban = normalize_personel_iban(data["iban"])
            with connect() as db:
                if data["ad"] != row[0]:
                    db.execute("UPDATE personel SET ad=? WHERE id=?", (data["ad"], personel_id))
                save_personel_iban(db, personel_id, iban)
            self._refresh_selected_module()
        except (ValueError, sqlite3.Error) as error:
            messagebox.showerror("Ödeme bilgileri kaydedilemedi", str(error), parent=self)

    def add_personel(self):
        d = self.prompt("Personel Ekle", [("ad","Ad Soyad","entry",None),("gorev","Görev","entry",None),
            ("telefon","Telefon","entry",None),("iban","IBAN","entry",None),("maas","Aylık Maaş (TL)","entry",None),("notlar","Notlar","entry",None)])
        if not d: return
        try:
            maas=parse_amount(d["maas"] or "0")
            if not d["ad"] or maas < 0:
                raise ValueError("Ad soyad gerekli; maaş negatif olamaz.")
            iban = normalize_personel_iban(d["iban"])
        except ValueError as error:
            return messagebox.showerror("Hatalı bilgi", str(error), parent=self)
        with connect() as c:
            personel = c.insert_shared("INSERT INTO personel(ad,gorev,telefon,maas,notlar) VALUES(?,?,?,?,?)",
                      (d["ad"],d["gorev"],d["telefon"],maas,d["notlar"])).lastrowid
            save_personel_iban(c, personel, iban)
        self._refresh_selected_module()

    def add_beton(self, cari_context=None):
        with connect() as c: cariler = c.execute("SELECT id,unvan FROM cari WHERE tur='Müşteri' OR tur='Diğer' ORDER BY unvan").fetchall()
        names = [NO_CUSTOMER_SELECTION] + [f"{i} - {n}" for i,n in cariler]
        with connect() as c: sites=c.execute("SELECT id,ad FROM santiye ORDER BY ad").fetchall()
        site_names=[f"{i} - {n}" for i,n in sites]
        site_names += [n for n in ["Adıyaman", "Besni", "Tut", "Gölbaşı", "Erkenek", "Erkenek Köyü"] if n.casefold() not in [x.casefold() for x in site_names]]
        d = self._prompt_for_cari(cari_context, "Yeni Beton Satışı", [("tarih","Tarih (GG.AA.YYYY)","entry",None),
            ("cari","Cari ara / seçin","combo_search",names),("santiye","Gideceği şantiye (elle yazabilirsiniz)","combo_edit",site_names),("beton_cinsi","Beton Cinsi","combo",["C16","C20","C25","C30","C35","C40","Şap"]),("m3","Miktar (m³; ör. 30,5)","entry",None),
            ("fiyat","Birim Fiyat (TL/m³)","entry",None),
            ("pompa_ucreti","Pompa Ücreti (TL, yoksa 0)","entry",None),
            ("mikser_nakliye_ucreti","Mikser Nakliye Ücreti (TL, isteğe bağlı)","entry",None),
            ("durum","Ödeme Durumu","combo",["Vadeli / Tahsil Edilmedi","Tahsil Edildi"]),
            ("odeme_yontemi","Tahsilat yöntemi (ödendiyse)","combo",["Nakit","Banka Havalesi / EFT","Çek"]),
            ("banka","Banka adı (banka/çek ise)","entry",None),
            ("cek_no","Çek numarası (çek ise)","entry",None),
            ("vade","Çek vadesi GG.AA.YYYY (çek ise)","entry",None),
            ("aciklama","Açıklama","entry",None)])
        if not d: return
        try:
            tarih=d["tarih"] or datetime.now().strftime("%Y-%m-%d")
            datetime.strptime(tarih,"%Y-%m-%d")
            miktar,fiyat,pompa_ucreti,nakliye,toplam=concrete_sale_totals(
                d["m3"],d.get("fiyat"),d.get("pompa_ucreti"),d.get("mikser_nakliye_ucreti"))
            cari_value = (d.get("cari") or "").strip()
            with connect() as lookup_db:
                cari_id = resolve_customer_id(lookup_db, cari_value)
            santiye_id=self._resolve_site(d["santiye"])
            if d["durum"] == "Tahsil Edildi" and d.get("odeme_yontemi") == "Çek":
                datetime.strptime(d.get("vade") or tarih,"%Y-%m-%d")
        except ValueError:
            return messagebox.showerror("Hatalı bilgi","Tarih GG.AA.YYYY olmalı; metreküp sıfırdan büyük olmalı. Fiyatı boş bırakabilirsiniz (0 TL kaydedilir); fiyat, pompa ve mikser nakliye ücreti negatif olamaz. 30,5 gibi küsurat girebilirsiniz.")
        with connect() as c:
            if cari_id and d["durum"] == "Tahsil Edildi" and d.get("odeme_yontemi") == "Çek":
                c.execute("BEGIN IMMEDIATE")
                from hybrid_cheque_bordro import check_duplicate
                try:
                    check_duplicate(c,d.get("cek_no"),d.get("banka"))
                except ValueError as error:
                    return messagebox.showerror("Çek kaydedilemedi",str(error),parent=self)
            cur=c.insert_shared("INSERT INTO beton_satis(tarih,cari_id,santiye_id,beton_cinsi,miktar_m3,birim_fiyat,pompa_ucreti,mikser_nakliye_ucreti,toplam,odeme_durumu,aciklama) VALUES(?,?,?,?,?,?,?,?,?,?,?)",
                (tarih,cari_id,santiye_id,d["beton_cinsi"],miktar,fiyat,pompa_ucreti,nakliye,toplam,d["durum"],d["aciklama"]))
            sale_id=cur.lastrowid
            # Her satış için cari bağlantısını tek ortak fonksiyon üzerinden oluştur.
            sync_beton_sale_cari_movement(c, sale_id)
            if cari_id and d["durum"] == "Tahsil Edildi":
                method=d.get("odeme_yontemi") or "Nakit"
                ref=f"Beton satış tahsilatı #{sale_id}"
                c.insert_shared("INSERT INTO hareket(tarih,cari_id,tur,kategori,aciklama,tutar,odeme_yontemi) VALUES(?,?,?,?,?,?,?)",
                    (tarih,cari_id,"Alacak","Tahsilat",ref,toplam,method))
                c.insert_shared("INSERT INTO hareket(tarih,cari_id,tur,kategori,aciklama,tutar,odeme_yontemi) VALUES(?,?,?,?,?,?,?)",
                    (tarih,cari_id,"Gelir","Satış",ref,toplam,method))
                if method == "Nakit":
                    c.insert_shared("INSERT INTO nakit_kasa(tarih,yon,kaynak,aciklama,tutar,kullanici) VALUES(?,?,?,?,?,?)",
                        (tarih,"Para Girişi","Beton Satışı",ref,toplam,getattr(self,"current_user",{}).get("username","")))
                elif method == "Banka Havalesi / EFT":
                    c.insert_shared("INSERT INTO banka_hareket(tarih,banka,hesap,yon,aciklama,tutar) VALUES(?,?,?,?,?,?)",
                        (tarih,d.get("banka") or "Banka","","Para Girişi",ref,toplam))
                else:
                    vade=d.get("vade") or tarih
                    datetime.strptime(vade,"%Y-%m-%d")
                    cek_no=d.get("cek_no") or f"SAT-{sale_id}"
                    c.insert_shared("INSERT INTO cek(yon,banka,banka_kodu,cari_id,cek_no,kesideci_lehtar,vade,tutar,durum,notlar) VALUES(?,?,?,?,?,?,?,?,?,?)",
                        ("Alınan",d.get("banka") or "","",cari_id,cek_no,"",vade,toplam,"Bekliyor",ref))
        self._refresh_selected_module()

    def delete_selected(self, tree, table):
        sel = tree.selection()
        if not sel: return messagebox.showinfo("Kayıt seçin","Önce silmek istediğiniz satırı seçin.", parent=self)
        row_id = int(tree.item(sel[0],"values")[0])
        if table in ("fatura", "beton_satis", "hareket"):
            with connect() as db:
                protected = record_is_posted(db, table, row_id)
        else:
            protected = False
        if protected:
            return messagebox.showinfo("Bağlı fatura kaydı", "Fatura, satış ve cari farkı birlikte korunur. "
                "Tahsilat yoksa eşleştirme işlemini İşlem Geri Al ile geri alabilirsiniz.", parent=self)
        if table == "banka_hareket":
            with connect() as db:
                value=db.execute("SELECT aciklama FROM banka_hareket WHERE id=?",(row_id,)).fetchone()
            if value and re.search(r"\[ÇEK:\d+\]$",value[0] or ""):
                return messagebox.showinfo("Bağlı çek işlemi","Bu banka hareketi çek işlemine bağlıdır.",parent=self)
        if table == "fatura":
            with connect() as check_c:
                paid = check_c.execute("SELECT COUNT(*) FROM fatura_tahsilat WHERE fatura_id=?", (row_id,)).fetchone()[0]
            if paid:
                return messagebox.showerror("Tahsilatlı fatura korunuyor",
                    "Bu faturaya ait tahsilat kaydı var. Muhasebe geçmişini korumak için silme engellendi.",parent=self)
        if table == "hareket":
            with connect() as c:
                linked = c.execute("SELECT aciklama FROM hareket WHERE id=?", (row_id,)).fetchone()
            sale_id = linked_beton_sale_id(linked[0] if linked else "")
            if sale_id:
                return messagebox.showinfo(
                    "Bağlı kayıt korunuyor",
                    f"Bu cari hareketi Beton Satış #{sale_id} kaydının parçasıdır. "
                    "Bağlantının bozulmaması için buradan silinemez. Satışı Beton Satış sayfasından silin.", parent=self)
        if table == "cari":
            if getattr(self, "current_user", {}).get("role") != "Yönetici":
                return messagebox.showinfo("Yetki gerekli", "Kalıcı cari silme işlemi yöneticiye açıktır.", parent=self)
            with connect() as c:
                if c.execute("SELECT 1 FROM cek WHERE cari_id=? AND notlar LIKE 'Bordro %' UNION SELECT 1 FROM hareket WHERE cari_id=? AND kategori='Çek Ciro'",(row_id,row_id)).fetchone():
                    return messagebox.showerror("Bağlı çek bordrosu","Cari silinemez; çek bordrosu veya ciro kaydı var. Arşive alın.",parent=self)
                receipt_count = c.execute("""SELECT COUNT(*) FROM fatura_tahsilat ft
                    JOIN fatura f ON f.id=ft.fatura_id WHERE f.cari_id=?""", (row_id,)).fetchone()[0]
            if receipt_count:
                return messagebox.showerror("Finansal kayıt koruması",
                    "Bu cariye bağlı fatura tahsilatları var. İşlem geçmişini ve tahsilat kayıtlarını "
                    "korumak için cari silinemez. Önce kayıtları muhasebe yetkilisiyle mutabık hâle getirin.",
                    parent=self)
            with connect() as c:
                cari = c.execute("SELECT unvan FROM cari WHERE id=?", (row_id,)).fetchone()
                if not cari: return messagebox.showinfo("Bulunamadı", "Cari hesap zaten silinmiş.", parent=self)
                counts = {t:c.execute(f"SELECT COUNT(*) FROM {t} WHERE cari_id=?",(row_id,)).fetchone()[0] for t in ("hareket","cek","beton_satis","fatura","gelen_fatura")}
            summary = ", ".join(f"{k}: {v}" for k,v in counts.items() if v)
            if not messagebox.askyesno("Cari ve tüm kayıtları sil", f"'{cari[0]}' cari hesabı ve bu hesaba bağlı TÜM hareketler, çekler, beton satışları ve faturalar silinecek.\n\n{summary or 'Bağlı kayıt bulunamadı.'}\n\nİşlem öncesi otomatik yedek alınacak. Devam edilsin mi?", parent=self): return
            try:
                with connect() as src:
                    backup_path = _verified_sqlite_backup(src, "cari_silme_oncesi")
                with connect() as c:
                    # Satış kaynaklı kasa/banka/çek kayıtlarını da referanslarından temizle.
                    sales=c.execute("SELECT id FROM beton_satis WHERE cari_id=?",(row_id,)).fetchall()
                    for (sid,) in sales:
                        refs=(f"Beton satış tahsilatı #{sid}", f"Beton satış #{sid}")
                        c.execute("DELETE FROM nakit_kasa WHERE aciklama IN (?,?)",refs)
                        c.execute("DELETE FROM banka_hareket WHERE aciklama IN (?,?)",refs)
                        c.execute("DELETE FROM cek WHERE cari_id=? AND notlar=?",(row_id,refs[0]))
                    # Cariyle ilişkili gelen fatura ödeme kayıtları, hareketleri ve finans yansımaları.
                    invoices=c.execute("SELECT id FROM gelen_fatura WHERE cari_id=?",(row_id,)).fetchall()
                    for (fid,) in invoices:
                        ref=f"Gelen fatura #{fid} ödeme - %"
                        c.execute("DELETE FROM hareket WHERE cari_id=? AND aciklama LIKE ?",(row_id,ref))
                        c.execute("DELETE FROM nakit_kasa WHERE aciklama LIKE ?",(ref,))
                        c.execute("DELETE FROM banka_hareket WHERE aciklama LIKE ?",(ref,))
                    c.execute("DELETE FROM hareket WHERE cari_id=?",(row_id,))
                    c.execute("DELETE FROM cek WHERE cari_id=?",(row_id,))
                    c.execute("DELETE FROM beton_satis WHERE cari_id=?",(row_id,))
                    c.execute("DELETE FROM fatura WHERE cari_id=?",(row_id,))
                    c.execute("DELETE FROM gelen_fatura WHERE cari_id=?",(row_id,))
                    c.execute("DELETE FROM cari WHERE id=?",(row_id,))
                self._refresh_selected_module()
                messagebox.showinfo("Cari silindi", f"Cari ve bağlı kayıtları silindi.\nGeri dönüş yedeği: {backup_path}", parent=self)
            except Exception as e:
                messagebox.showerror("Silme başarısız", f"Cari silinemedi; işlem geri alındı.\n{e}", parent=self)
            return
        if not messagebox.askyesno("Onay","Seçili kayıt silinsin mi?", parent=self): return
        with connect() as c:
            if table in ("fatura", "beton_satis", "hareket"):
                c.execute("BEGIN IMMEDIATE")
                if table == "hareket" and is_managed_cheque_movement(c, row_id):
                    return messagebox.showinfo("Bağlı çek hareketi", "Bu hareketi Çek İşlemleri ekranından yönetin.", parent=self)
                if record_is_posted(c, table, row_id):
                    return messagebox.showinfo("Bağlı fatura kaydı", "Kayıt bu sırada faturaya bağlandı.", parent=self)
            if table == "stok_hareket":
                movement=c.execute("SELECT stok_id,yon,miktar FROM stok_hareket WHERE id=?",(row_id,)).fetchone()
                if movement:
                    delta=movement[2] if movement[1]=="Giriş" else -movement[2]
                    c.execute("UPDATE stok SET miktar=miktar-? WHERE id=?",(delta,movement[0]))
            if table == "beton_satis":
                sale_ref=f"Beton satış tahsilatı #{row_id}"
                c.execute("DELETE FROM hareket WHERE aciklama=? OR aciklama LIKE ?",(sale_ref,f"%[SATIŞ:{row_id}]%"))
                c.execute("DELETE FROM nakit_kasa WHERE aciklama=?",(sale_ref,))
                c.execute("DELETE FROM banka_hareket WHERE aciklama=?",(sale_ref,))
                c.execute("DELETE FROM cek WHERE notlar=?",(sale_ref,))
            if table == "cek":
                c.execute("BEGIN IMMEDIATE")
                cheque = c.execute(
                    "SELECT yon,banka,cari_id,cek_no,tutar,notlar FROM cek WHERE id=?", (row_id,)
                ).fetchone()
                if cheque is None:
                    return
                from hybrid_cheque_bordro import is_bordro,TERMINAL
                status=c.execute("SELECT durum FROM cek WHERE id=?",(row_id,)).fetchone()[0]
                if is_bordro(cheque[-1]) and status in (*TERMINAL,"Tahsilde"):
                    return messagebox.showerror("Çek korunuyor","İşlem görmüş çek silinemez.",parent=self)
                try:
                    movement_id = cheque_movement_id(c, row_id, cheque)
                except ValueError as error:
                    return messagebox.showerror("Çek silinemedi", str(error), parent=self)
                if movement_id is not None:
                    c.execute("DELETE FROM hareket WHERE id=?", (movement_id,))
            if table == "gelen_fatura":
                ref=f"Gelen fatura #{row_id} ödeme - %"
                c.execute("DELETE FROM hareket WHERE aciklama LIKE ?",(ref,))
                c.execute("DELETE FROM nakit_kasa WHERE aciklama LIKE ?",(ref,))
                c.execute("DELETE FROM banka_hareket WHERE aciklama LIKE ?",(ref,))
            try: c.execute(f"DELETE FROM {table} WHERE id=?",(row_id,))
            except sqlite3.IntegrityError:
                c.rollback()
                return messagebox.showerror("Kayıt silinemedi", "Bu kayıt başka işlemlere bağlı. Veri kaybını önlemek için silme durduruldu.", parent=self)
        self._refresh_selected_module()

    def _apply_tree_search(self, tree):
        rows = getattr(tree, "_all_rows", [])
        term = normalize_search_text(tree._search_var.get()) if hasattr(tree, "_search_var") else ""
        shown = [r for r in rows if term in normalize_search_text(" ".join(str(v or "") for v in r))] if term and not getattr(tree,"_report_block_search",False) else rows
        if hasattr(tree, "_row_filter"):
            shown = [row for row in shown if tree._row_filter(row)]
        if hasattr(tree, "_on_search"):
            tree._on_search(shown)
        if tree is getattr(self, "borc_tree", None):
            shown = [row for row in rows if term in normalize_search_text(row[1])] if term else rows
            total = sum(Decimal(row[4].replace(",", "")) for row in shown)
            self.borc_total_label.config(text=f"Listelenen: {len(shown)} cari · Kalan borç: {invoice_money(total)} TL"
                                            + (f"   |   Genel: {len(rows)} cari · {invoice_money(sum(Decimal(row[4].replace(',', '')) for row in rows))} TL" if term else ""))
        if tree is getattr(self, "mastarci_tree", None):
            volume, earned, paid = (sum(Decimal(row[index].replace(",", ".")) for row in shown)
                                    for index in (5, 7, 8))
            self.mastarci_total.configure(text=(
                f"Listelenen işler {len(shown)}   |   Toplam {volume:f} m³   |   "
                f"Hakediş {earned:.2f} TL   |   Ödenen {paid:.2f} TL   |   Kalan {earned - paid:.2f} TL"
            ).replace(".", ","))
        row_tags = getattr(tree, "_row_tags", {})
        pdf_button = getattr(tree, "_pdf_button", None)
        if pdf_button is not None:
            if shown:
                pdf_button.pack(side="left", padx=(8, 0))
            else:
                pdf_button.pack_forget()
        signature = (tuple(tuple(r) for r in shown), tuple(sorted(row_tags.items())))
        children = tree.get_children()
        if getattr(tree, "_render_signature", None) == signature and len(children) == len(shown):
            return
        selected_ids = {str(tree.item(i,"values")[0]) for i in tree.selection() if tree.item(i,"values")}
        scroll_position = tree.yview()[0] if children else 0
        tree.delete(*children)
        for idx, row in enumerate(shown):
            tag = row_tags.get(str(row[0]))
            if not tag:
                tag = "even" if idx % 2 == 0 else "odd"
            item = tree.insert("", "end", values=row, tags=(tag,))
            if str(row[0]) in selected_ids:
                tree.selection_add(item)
        tree.yview_moveto(scroll_position)
        tree._render_signature = signature

    def fill_tree(self, tree, rows):
        tree._all_rows = list(rows)
        self._apply_tree_search(tree)

    def _set_dashboard_period(self, period):
        today = date.today()
        if period == "Tarih Aralığı":
            last_start, last_end = self.dashboard_dates
            fields = [("start", "Başlangıç (GG.AA.YYYY)", "entry", None),
                      ("end", "Bitiş (GG.AA.YYYY)", "entry", None)]
            initial = {"start": display_date(last_start) if last_start != "0001-01-01" else display_date(today.replace(day=1)),
                       "end": display_date(last_end) if last_end != "9999-12-31" else display_date(today)}
            values = self.prompt("Gelir / Gider Tarih Aralığı", fields, initial)
            if not values:
                return
            try:
                start = normalize_date(values["start"])
                end = normalize_date(values["end"])
                if not start or not end or start > end:
                    raise ValueError()
            except ValueError:
                return messagebox.showerror("Tarih aralığı", "Başlangıç ve bitiş tarihlerini GG.AA.YYYY biçiminde ve sırasıyla girin.", parent=self)
        elif period == "Bugün":
            start = end = today.isoformat()
        elif period == "Bu Ay":
            start = today.replace(day=1).isoformat()
            end = today.replace(day=monthrange(today.year, today.month)[1]).isoformat()
        elif period in ("Bu Yıl", "Geçen Yıl"):
            year = today.year - (period == "Geçen Yıl")
            start, end = date(year,1,1).isoformat(), date(year,12,31).isoformat()
        else:
            start, end = "0001-01-01", "9999-12-31"
        self.dashboard_dates = (start, end)
        label = period if period != "Tarih Aralığı" else f"{display_date(start)} – {display_date(end)}"
        self.dashboard_period.set(label)
        self.refresh_dashboard()

    def refresh_dashboard(self):
        today = date.today()
        with connect() as c:
            today_m3 = c.execute("SELECT COALESCE(SUM(miktar_m3),0) FROM beton_satis WHERE tarih=?",
                                (today.isoformat(),)).fetchone()[0]
            due = dashboard_attention_rows(c, today, "Vade Takibi")
            pending = dashboard_attention_rows(c, today, "Fiyat Bekleyen Beton")
            gelir, gider = c.execute("""SELECT
                COALESCE(SUM(CASE WHEN tur='Gelir' THEN tutar END),0),
                COALESCE(SUM(CASE WHEN tur='Gider' THEN tutar END),0)
                FROM hareket WHERE tarih BETWEEN ? AND ? AND tur IN ('Gelir','Gider')""",
                self.dashboard_dates).fetchone()
            overview = management.summary(c, today, *self.dashboard_dates)
            reminder_count=len(management.reminders(c,today))
            stok = c.execute("SELECT COUNT(*) FROM stok").fetchone()[0]
            debt_rows = list(debt_list_rows(c))
            odemesiz = sum(1 for r in debt_rows if r[4]>0.005 and safe_float(r[3])<=0)
        self.reminder_button.configure(text=f"Tahsilat Hatırlatmaları ({reminder_count})")
        self.metric_labels["bugun_m3"].config(text=format_m3(today_m3).translate(str.maketrans(",.", ".,")) + " m³")
        self.dashboard_attention["Vade Takibi"].configure(text=f"Vade Takibi ({len(due)})")
        self.dashboard_attention["Fiyat Bekleyen Beton"].configure(text=f"Fiyat Bekleyen Beton ({len(pending)})")
        self.metric_labels["gelir"].config(text=f"{invoice_money(gelir)} TL")
        self.metric_labels["gider"].config(text=f"{invoice_money(gider)} TL")
        for key,field in (("cek","received"),("verilen_cek","issued"),("nakit","cash"),("banka","bank"),("nakit_tahsil","cash_receipt"),("banka_tahsil","bank_receipt")):
            self.metric_labels[key].config(text=f"{invoice_money(overview[field])} TL")
        self.metric_labels["ay_m3"].config(text=format_m3(overview["month_m3"]).translate(str.maketrans(",.", ".,")) + " m³")
        self.metric_labels["stok"].config(text=str(stok))
        self.metric_labels["acik_borc"].config(text=f"{invoice_money(overview['debt'])} TL")
        if hasattr(self, "debt_alert_label"):
            self.debt_alert_label.config(text=f"{overview['debtor_count']} açık borçlu cari · {odemesiz} ödeme / mahsup kaydı olmayan cari")

    def _refresh_selected_module(self):
        page = self.tabs.select()
        if page == str(self.cari_tab):
            self.refresh_cari()
        elif page == str(self.borc_takip_tab):
            self.refresh_borc_takip()
        elif page == str(self.debt_report_tab):
            self.refresh_debt_report()
        elif page == str(self.cari_card_page):
            if getattr(self.cari_card_page,"_customer_id",None) is None:
                self._refresh_statement_picker()
        elif page == str(self.dashboard):
            self.refresh_dashboard()
        elif page == str(self.alisveris_cari_tab):
            self.refresh_alisveris_cari()
        else:
            with connect() as c:
                self._refresh_module_tables(c, page)

    def _refresh_module_tables(self, c, page=None):
        if page is None or page == str(self.hareket_tab):
            self.fill_tree(self.hareket_tree, c.execute("""SELECT h.id,h.tarih,h.tur,h.kategori,COALESCE(c.unvan,''),h.aciklama,printf('%.2f',h.tutar),h.odeme_yontemi FROM hareket h LEFT JOIN cari c ON c.id=h.cari_id ORDER BY h.tarih ASC,h.id ASC""").fetchall())
        if page is None or page == str(self.cek_tab):
            self._refresh_cheque_view(c)
        if page is None or page == str(self.mastarci_tab):
            mastar_rows = c.execute("""SELECT id,tarih,mastarci,musteri,santiye,miktar_m3,birim_fiyat,
                hakedis_kurus,odenen_kurus,aciklama FROM mastarci_hesap ORDER BY tarih,id""")
            self.fill_tree(self.mastarci_tree, [
                (rid, day, name, customer, site, format(Decimal(qty).normalize(), "f").replace(".", ","),
                 format(Decimal(price).normalize(), "f").replace(".", ","),
                 *(f"{Decimal(cents) / 100:.2f}".replace(".", ",") for cents in (total, paid, total - paid)), note)
                for rid, day, name, customer, site, qty, price, total, paid, note in mastar_rows
            ])
        if page is None or page == str(self.stok_tab):
            self.fill_tree(self.stok_tree, c.execute("SELECT id,kod,ad,birim,printf('%.2f',miktar),printf('%.2f',birim_fiyat),printf('%.2f',miktar*birim_fiyat) FROM stok ORDER BY ad").fetchall())
        if page is None or page == str(self.personel_tab):
            self.fill_tree(self.personel_tree, c.execute("SELECT id,ad,gorev,telefon,printf('%.2f',maas),notlar FROM personel ORDER BY ad").fetchall())
        if page is None or page == str(self.beton_tab):
            beton_rows = c.execute("""SELECT b.id,b.tarih,COALESCE(c.unvan,''),COALESCE(b.beton_cinsi,''),b.miktar_m3,
                b.birim_fiyat,COALESCE(b.pompa_ucreti,0),b.toplam,b.odeme_durumu,COALESCE(b.aciklama,''),COALESCE(s.ad,''),b.mikser_nakliye_ucreti
                FROM beton_satis b LEFT JOIN cari c ON c.id=b.cari_id LEFT JOIN santiye s ON s.id=b.santiye_id ORDER BY b.tarih ASC,b.id ASC""").fetchall()
            beton_display = []
            for b in beton_rows:
                detail = concrete_note(b[9], price=b[5])
                beton_display.append((b[0],b[1],(b[2] + (" / " + b[10] if b[10] else "")),b[3],format_m3(b[4]),f"{safe_float(b[5]):,.2f}",f"{safe_float(b[6]):,.2f}" if safe_float(b[6]) else "Yok",f"{b[11]:,.2f}" if b[11] else "-",f"{safe_float(b[7]):,.2f}",b[8],detail))
            self.fill_tree(self.beton_tree, beton_display)
            if hasattr(self, "santiye_tree"):
                try:
                    if self.santiye_tree.winfo_exists():
                        self.fill_tree(self.santiye_tree,c.execute("SELECT id,ad,COALESCE(adres,''),COALESCE(yetkili,''),COALESCE(telefon,''),COALESCE(notlar,'') FROM santiye ORDER BY ad").fetchall())
                except tk.TclError:
                    pass
        if page is None or page == str(self.fatura_tab):
            self.fill_tree(self.fatura_tree,c.execute("""SELECT f.id,f.tarih,COALESCE(c.unvan,''),COALESCE(f.belge_no,''),f.miktar_m3,
                printf('%.2f',f.ara_toplam),printf('%.2f',f.kdv_tutar),printf('%.2f',f.genel_toplam),
                printf('%.2f',f.tevkifat_tutar),printf('%.2f',f.tahsil_edilecek),
                printf('%.2f',f.odenen),printf('%.2f',f.tahsil_edilecek-f.odenen),
                CASE WHEN f.durum='EDM Arşiv' THEN 'EDM Arşiv' WHEN f.tahsil_edilecek-f.odenen<=0.005 THEN 'Tahsil edildi'
                     WHEN f.odenen>0 THEN 'Kısmi tahsilat' ELSE 'Tahsil edilmedi' END,COALESCE(f.aciklama,'')
                FROM fatura f LEFT JOIN cari c ON c.id=f.cari_id ORDER BY f.tarih ASC,f.id ASC""").fetchall())
        if page is None or page == str(self.gelen_fatura_tab):
            if hasattr(self,"gelen_fatura_tree"):
                self.fill_tree(self.gelen_fatura_tree,c.execute("SELECT gf.id,gf.tarih,COALESCE(gf.vade,''),COALESCE(c.unvan,''),gf.belge_no,printf('%.2f',gf.ara_toplam),printf('%.2f',gf.kdv_tutar),printf('%.2f',gf.genel_toplam),printf('%.2f',gf.odenen),printf('%.2f',gf.genel_toplam-gf.odenen),gf.durum,COALESCE(gf.aciklama,'') FROM gelen_fatura gf LEFT JOIN cari c ON c.id=gf.cari_id ORDER BY CASE WHEN gf.vade IS NULL OR gf.vade='' THEN gf.tarih ELSE gf.vade END ASC,gf.id ASC").fetchall())
        if page is None or page == str(self.kasa_tab):
            if hasattr(self, "kasa_tree"):
                self.fill_tree(self.kasa_tree,c.execute("SELECT id,tarih,yon,kaynak,COALESCE(aciklama,''),printf('%.2f',tutar),COALESCE(kullanici,'') FROM nakit_kasa ORDER BY tarih ASC,id ASC").fetchall())
            kasa_bakiye = c.execute("SELECT COALESCE(SUM(CASE WHEN yon='Para Girişi' THEN tutar ELSE -tutar END),0) FROM nakit_kasa").fetchone()[0]
            if hasattr(self, "kasa_ozet"):
                self.kasa_ozet.config(text=f"Kasa bakiyesi: {safe_float(kasa_bakiye):,.2f} TL")
        if page is None or page == str(self.stok_hareket_tab):
            if hasattr(self,"stok_hareket_tree"):
                self.fill_tree(self.stok_hareket_tree,c.execute("SELECT sh.id,sh.tarih,COALESCE(s.ad,''),sh.yon,printf('%.2f',sh.miktar),COALESCE(sh.aciklama,'') FROM stok_hareket sh LEFT JOIN stok s ON s.id=sh.stok_id ORDER BY sh.tarih ASC,sh.id ASC").fetchall())
        if page is None or page == str(self.maas_tab):
            if hasattr(self,"maas_tree"):
                self.fill_tree(self.maas_tree,c.execute("SELECT m.id,m.tarih,COALESCE(p.ad,''),COALESCE(m.islem_turu,'Maaş'),m.donem,printf('%.2f',m.tutar),COALESCE(m.yontem,''),CASE WHEN m.avans_id IS NULL THEN COALESCE(m.aciklama,'') ELSE 'Avans #' || m.avans_id || ' · ' || COALESCE(m.aciklama,'') END FROM maas_odeme m LEFT JOIN personel p ON p.id=m.personel_id ORDER BY m.tarih ASC,m.id ASC").fetchall())
                advances = c.execute(ADVANCE_BALANCES + " GROUP BY a.id").fetchall()
                self.maas_avans_ozet.configure(text=advance_summary(advances))
        if page is None or page == str(self.banka_tab):
            if hasattr(self,"banka_tree"):
                self.fill_tree(self.banka_tree,c.execute("SELECT id,tarih,banka,COALESCE(hesap,''),yon,karsi_taraf,COALESCE(aciklama,''),printf('%.2f',tutar) FROM banka_hareket ORDER BY tarih ASC,id ASC").fetchall())
                banka_net=c.execute("SELECT COALESCE(SUM(CASE WHEN yon='Para Girişi' THEN tutar ELSE -tutar END),0) FROM banka_hareket").fetchone()[0]
                self.banka_ozet.config(text=f"Banka net hareketi: {safe_float(banka_net):,.2f} TL")

    def refresh_all(self):
        started = time.monotonic()
        with connect() as c:
            self._refresh_module_tables(c)
        self.refresh_cari()
        self.refresh_borc_takip()
        if self.tabs.select() == str(self.debt_report_tab):
            self.refresh_debt_report()
        self.refresh_dashboard()
        if self.tabs.select() == str(self.cari_card_page):
            self._refresh_open_cari_card()

        if hasattr(self, 'alisveris_tree'):
            self.refresh_alisveris_cari()
        for refresh_puantaj in tuple(getattr(self, '_puantaj_refreshers', ())):
            refresh_puantaj()
        elapsed = time.monotonic() - started
        if elapsed > 1.0:
            try:
                with open(os.path.join(USER_DATA_DIR, "performans.log"), "a", encoding="utf-8") as log:
                    log.write(f"{datetime.now().isoformat(timespec='seconds')} | refresh_all | {elapsed:.3f}s\n")
            except OSError:
                pass

    def pdf_menu(self):
        with connect() as c: cariler=c.execute("SELECT id,unvan FROM cari ORDER BY unvan").fetchall()
        choices=[*CARI_STATEMENT_REPORTS,"Beton Satışları Dökümü","Gelir-Gider Raporu","Çek Listesi","Alınan Çekler Dökümü","Verilen Çekler Dökümü",*CHEQUE_STATUS_REPORTS,"Fatura Taslağı PDF","Gelen Alış Faturaları","Kasa ve Banka Raporu"]
        d=self.prompt("PDF Raporu Oluştur",[("rapor","Rapor Türü","combo",choices)])
        if not d: return
        cari_id=None
        if d["rapor"]=="Fatura Taslağı PDF":
            with connect() as c: invoices=c.execute("SELECT id,COALESCE(belge_no,'Belgesiz'),tarih FROM fatura WHERE durum<>'EDM Arşiv' ORDER BY id DESC").fetchall()
            if not invoices: return messagebox.showinfo("Bilgi","Önce Fatura / Belge bölümünden bir taslak oluşturun.")
            q=self.prompt("Fatura Taslağı Seç",[("fatura","Taslak","combo",[f"{i} - {no} ({tarih})" for i,no,tarih in invoices])])
            if not q:return
            cari_id=int(q["fatura"].split(" - ",1)[0])
        if d["rapor"] in CARI_STATEMENT_REPORTS:
            names=[f"{i} - {n}" for i,n in cariler]
            if not names: return messagebox.showinfo("Bilgi","Cari ekstresi için önce cari hesap ekleyin.")
            q=self.prompt("Cari Seç",[("cari","Cari Hesap","combo",names)])
            if not q: return
            cari_id=int(q["cari"].split(" - ",1)[0])
        try:
            self._preview_then_save_pdf(d["rapor"], None, cari_id)
        except ImportError:
            messagebox.showerror("Eksik bileşen","PDF oluşturmak için paket klasöründeki exe_olustur.bat dosyasını çalıştırın veya Komut İstemi'nde: python -m pip install reportlab")
        except Exception as e:
            messagebox.showerror("PDF hatası",str(e))

    def generate_pdf(self, report_type, path, cari_id=None, *, display_rows=None, sale_ids=None, receipt=None):
        from reportlab.lib import colors
        from reportlab.lib.pagesizes import A4, A5, landscape
        from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
        from reportlab.lib.enums import TA_CENTER, TA_RIGHT
        from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, Image as RLImage
        from reportlab.pdfbase import pdfmetrics
        from reportlab.pdfbase.ttfonts import TTFont
        # Türkçe karakterleri destekleyen Windows yazı tipini bul; Helvetica son çare.
        font_name="Helvetica"
        font_paths=[os.path.join(APP_DIR,"fonts","DejaVuSans.ttf"),
                    "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
                    r"C:\Windows\Fonts\arial.ttf",r"C:\Windows\Fonts\Arial.ttf",
                    r"C:\Windows\Fonts\calibri.ttf",r"C:\Windows\Fonts\tahoma.ttf",
                    r"C:\Windows\Fonts\segoeui.ttf"]
        for fp in font_paths:
            if os.path.isfile(fp):
                try:
                    pdfmetrics.registerFont(TTFont("HoytasTurkish",fp))
                    # Use a Unicode bold font; Helvetica-Bold loses Turkish glyphs.
                    bold_candidates = ([os.path.join(APP_DIR,"fonts","DejaVuSans-Bold.ttf"),
                                        "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"]
                                       if "DejaVuSans.ttf" in fp else
                                       [os.path.join(os.path.dirname(fp),name) for name in
                                        ("arialbd.ttf","Arialbd.ttf","calibrib.ttf",
                                         "tahomabd.ttf","segoeuib.ttf")])
                    bold_fp=next((candidate for candidate in bold_candidates
                                  if os.path.isfile(candidate)),None)
                    if bold_fp:
                        pdfmetrics.registerFont(TTFont("HoytasTurkish-Bold",bold_fp))
                    pdfmetrics.registerFontFamily("HoytasTurkish",normal="HoytasTurkish",
                        bold="HoytasTurkish-Bold" if bold_fp else "HoytasTurkish",
                        italic="HoytasTurkish",
                        boldItalic="HoytasTurkish-Bold" if bold_fp else "HoytasTurkish")
                    font_name="HoytasTurkish"
                    break
                except Exception:
                    continue
        if receipt is not None:
            title, number, (day, party, amount, method, description), extra = receipt
            green = colors.HexColor("#174D30")
            shade = colors.HexColor("#F4F8EF")
            doc = SimpleDocTemplate(path, pagesize=landscape(A5), leftMargin=28, rightMargin=28,
                                    topMargin=22, bottomMargin=22, title=f"HOYTAŞ · {title} · {number}",
                                    author="HOYTAŞ Hazır Beton")
            style = ParagraphStyle("Receipt", fontName=font_name, fontSize=9, leading=12)
            heading = ParagraphStyle("ReceiptTitle", parent=style, fontSize=17, leading=21, textColor=green)
            logo_path = os.path.join(APP_DIR, "hoytas_logo.png")
            brand = (RLImage(logo_path, width=43, height=43, kind="proportional", mask="auto")
                     if os.path.isfile(logo_path) else Paragraph("HOYTAŞ HAZIR BETON", heading))
            identity = Table([[brand, Paragraph(title, heading)],
                              ["", Paragraph(f"{escape(display_date(day))} · {escape(number)}", style)]],
                             colWidths=[195, 330], hAlign="LEFT")
            identity.setStyle(TableStyle([("VALIGN", (0,0),(-1,-1), "MIDDLE"),
                                          ("LINEBELOW", (0,-1),(-1,-1), 1, green)]))
            info = [("Cari", party), ("Tutar", invoice_money(amount) + " TL"),
                    ("Yalnız", invoice_amount_in_words(amount)), ("Ödeme şekli", method or "—"),
                    *extra]
            if description:
                info.append(("Açıklama", description))
            details = Table([[Paragraph(escape(label), style), Paragraph(escape(str(value)), style)]
                             for label, value in info], colWidths=[110, 415], hAlign="LEFT")
            details.setStyle(TableStyle([("ROWBACKGROUNDS", (0,0),(-1,-1), [shade, colors.white]),
                                         ("VALIGN", (0,0),(-1,-1), "TOP")]))
            signatures = Table([["Ödeme Yapan", "Tahsil Eden"]], colWidths=[262.5, 262.5], hAlign="LEFT")
            signatures.setStyle(TableStyle([("FONTNAME", (0,0),(-1,-1), font_name),
                                            ("LINEABOVE", (0,0),(-1,0), 0.6, green)]))
            doc.build([identity, Spacer(1,8), details, Spacer(1,24), signatures])
            return
        doc=SimpleDocTemplate(path,pagesize=A4 if report_type in ("Cari Hesap Ekstresi","Fatura Taslağı PDF") else landscape(A4),
            rightMargin=18 if report_type=="Cari Hesap Ekstresi" else 28,leftMargin=18 if report_type=="Cari Hesap Ekstresi" else 28,topMargin=30,bottomMargin=30,
            title=f"HOYTAŞ - {report_type}", author="HOYTAŞ Hazır Beton", subject="Finans ve İşletme Yönetimi Raporu", pageCompression=1)
        styles=getSampleStyleSheet()
        title_style=ParagraphStyle("HoytasTitle",parent=styles["Title"],fontName=font_name,textColor=colors.HexColor("#174D30"),alignment=TA_CENTER)
        cari_title_style=ParagraphStyle("HoytasCariTitle",parent=styles["Title"],fontName=font_name,fontSize=14,textColor=colors.HexColor("#30363b"),alignment=TA_CENTER)
        normal=ParagraphStyle("HoytasNormal",parent=styles["BodyText"],fontName=font_name,fontSize=8,leading=10)
        logo_path=os.path.join(APP_DIR, "hoytas_logo.png")
        story=[]
        invoice_footer = []
        invoice_totals = []
        beton_summary_rows=None
        cari_summary_rows=None
        has_logo = os.path.isfile(logo_path)
        cari_watermark = has_logo and (report_type in (*CARI_STATEMENT_REPORTS, "Cari Hareket Dökümü") or report_type.startswith("Tedarikçi Ekstresi - "))
        if has_logo and report_type not in ("Fatura Taslağı PDF","Cari Hesap Ekstresi"):
            logo=RLImage(logo_path, width=64, height=64, kind="proportional", mask="auto")
            logo.hAlign="CENTER"
            story.extend([logo, Spacer(1,4)])
        if report_type == "Cari Hesap Ekstresi":
            head = Table([[RLImage(logo_path,width=32,height=32,kind="proportional") if has_logo else "",
                Paragraph("HOYTAŞ HAZIR BETON", title_style)]],colWidths=[40,doc.width-52],hAlign="LEFT")
            story.extend([head, Spacer(1, 2)])
        elif report_type != "Fatura Taslağı PDF":
            story.extend([Paragraph("HOYTAŞ HAZIR BETON - Finans ve İşletme Yönetimi",title_style),
                          Paragraph(escape(report_type), title_style), Spacer(1,8),
                          Paragraph("Rapor tarihi: "+datetime.now().strftime("%d.%m.%Y %H:%M"),normal),Spacer(1,12)])
        with (nullcontext() if display_rows is not None else connect()) as c:
            if report_type=="Cari Hesap Ekstresi" and c is not None:
                c.execute("BEGIN")
            if display_rows is not None:
                rows = [[str(cell) for cell in row] for row in display_rows]
                if report_type == "Açık Borç Listesi" and len(rows) > 1 and rows[-1][0] == "TOPLAM":
                    story.extend([Paragraph(f"Listelenen: {escape(rows[-1][4])} · Toplam kalan borç: {escape(rows[-1][3])} TL", normal),
                                  Paragraph("Fiyat bekleyen miktarlar, fiyat girilene kadar borç tutarına eklenmez.", normal),
                                  Spacer(1,8)])
            elif report_type in CARI_STATEMENT_REPORTS[1:]:
                customer = c.execute("SELECT unvan FROM cari WHERE id=?", (cari_id,)).fetchone()
                if not customer:
                    raise ValueError("Cari hesap bulunamadı.")
                story.append(Paragraph(f"<b>Cari:</b> {escape(customer[0])}", normal))
                story.append(Spacer(1, 8))
                if report_type == CARI_STATEMENT_REPORTS[1]:
                    invoices = c.execute("""SELECT tarih, belge_no, tahsil_edilecek, odenen, belge_bilgileri
                        FROM fatura WHERE cari_id=? AND durum<>'İptal edildi' ORDER BY tarih,id""",
                        (cari_id,))
                    records = [(day, number, cents(net), cents(paid))
                               for day, number, net, paid, details in invoices
                               if stored_details(details).get("cari_isleme")]
                    if not records:
                        raise ValueError("Bu carinin hesabına işlenmiş satış faturası yok.")
                    rows = [["Tarih", "Fatura No", "Tahsil Edilecek (TL)", "Tahsilat (TL)", "Kalan (TL)"]]
                    rows.extend([display_date(day), number or "-", invoice_money(net / 100),
                                 invoice_money(paid / 100), invoice_money((net - paid) / 100)]
                                for day, number, net, paid in records)
                    net_total = sum(row[2] for row in records)
                    paid_total = sum(row[3] for row in records)
                    rows.append(["", "Toplam", invoice_money(net_total / 100),
                                 invoice_money(paid_total / 100), invoice_money((net_total - paid_total) / 100)])
                else:
                    records = c.execute("""SELECT tarih, beton_cinsi, miktar_m3, birim_fiyat, toplam
                        FROM beton_satis WHERE cari_id=? AND fatura_id IS NULL ORDER BY tarih,id""",
                        (cari_id,)).fetchall()
                    if not records:
                        raise ValueError("Bu carinin faturaya bağlanmamış beton satışı yok.")
                    rows = [["Tarih", "Beton Cinsi", "Miktar (m³)", "Birim Fiyat (TL)", "Satış Tutarı (TL)"]]
                    rows.extend([display_date(day), kind or "-", format_m3(m3),
                                 invoice_money(price), invoice_money(amount)]
                                for day, kind, m3, price, amount in records)
                    rows.append(["", "Toplam", format_m3(sum(row[2] for row in records)), "",
                                 invoice_money(sum(cents(row[4]) for row in records) / 100)])
                    story.append(Paragraph("Faturaya bağlanmamış beton satışları", normal))
            elif report_type=="Cari Hesap Ekstresi":
                cari=c.execute("SELECT unvan,telefon,vergi_no FROM cari WHERE id=?",(cari_id,)).fetchone()
                if not cari: raise ValueError("Cari hesap bulunamadı.")
                moves=c.execute("SELECT id,tarih,tur,kategori,COALESCE(aciklama,''),COALESCE(odeme_yontemi,''),tutar FROM hareket WHERE cari_id=? AND tur IN ('Borç','Alacak') ORDER BY tarih ASC,id ASC",(cari_id,)).fetchall()
                first_date=display_date(moves[0][1]) if moves else "-"
                last_date=display_date(moves[-1][1]) if moves else "-"
                story.append(Paragraph("Cari Hesap Ekstresi", cari_title_style))
                story.append(Paragraph("Düzenleme tarihi: " + datetime.now().strftime("%d.%m.%Y %H:%M"), normal))
                story.append(Spacer(1, 8))
                info_data = [
                    [Paragraph(f"<b>Cari:</b> {escape(cari[0])}", normal),
                     Paragraph(f"<b>Telefon:</b> {escape(cari[1] or '—')}", normal)],
                    [Paragraph(f"<b>Döküm Dönemi:</b> {first_date} – {last_date}", normal),
                     Paragraph("<b>Para Birimi:</b> TL", normal)],
                ]
                if cari[2]:
                    info_data.append([Paragraph(f"<b>Vergi No:</b> {escape(cari[2])}", normal), ""])
                info = Table(info_data, colWidths=[(doc.width-12)*0.65, (doc.width-12)*0.35], hAlign="LEFT")
                info.setStyle(TableStyle([
                    ("BACKGROUND", (0,0), (-1,-1), colors.HexColor("#F4F8EF")),
                    ("LINEABOVE", (0,0), (-1,0), 1, colors.HexColor("#56BA00")),
                    ("VALIGN", (0,0), (-1,-1), "TOP"),
                    ("TOPPADDING", (0,0), (-1,-1), 6),
                    ("BOTTOMPADDING", (0,0), (-1,-1), 6),
                ]))
                story.extend([info, Spacer(1, 10)])
                ledger = statement_report_rows(c,cari_id)
                rows = [list(STATEMENT_HEADINGS)]
                sales_for_pdf = {r[0]: r[1:] for r in c.execute("SELECT id,beton_cinsi,miktar_m3 FROM beton_satis WHERE cari_id=?", (cari_id,))}
                total_debit=sum(r[5] for r in ledger)
                total_credit=sum(r[6] for r in ledger)
                balance=total_debit-total_credit
                for row in ledger:
                    rows.append([*row[:1],str(row[1]),*row[2:5],
                                 invoice_money(Decimal(row[5])/100) if row[5] else "—",
                                 invoice_money(Decimal(row[6])/100) if row[6] else "—",
                                 cari_balance_label(Decimal(row[7])/100)])
                if not ledger: rows.append(["","","","","Hareket yok","","",""])
                rows.append(["","","","","RAPOR TOPLAMI",invoice_money(Decimal(total_debit)/100),
                             invoice_money(Decimal(total_credit)/100),cari_balance_label(Decimal(balance)/100)])
                story.extend([Paragraph(f"Listelenen: {len(ledger)} hesap hareketi · Tüm dönem · Tutarlar TL · Tahsilat / mahsup çekleri de içerir.",normal),Spacer(1,5)])
                invoiced, unbilled_count, unbilled = customer_invoice_totals(c, cari_id)
                actual_collected, pending_cheques, endorsed_cheques = customer_payment_breakdown(c, cari_id)
                cari_summary_rows=[
                    ["CARİ HESAP ÖZETİ", "TOPLAM"],
                    ["Toplam Borç", invoice_money(Decimal(total_debit) / 100) + " TL"],
                    ["Ödeme / Mahsup", invoice_money(Decimal(total_credit) / 100) + " TL"],
                    ["Tahsil Edilen", invoice_money(actual_collected / 100) + " TL"],
                    ["Tahsilatı Bekleyen Çek", invoice_money(pending_cheques / 100) + " TL"],
                    ["Ciro Edilmiş Çek", invoice_money(endorsed_cheques / 100) + " TL"],
                ]
                if sales_for_pdf:
                    m3 = sum(safe_float(sale[1] or 0) for sale in sales_for_pdf.values())
                    cari_summary_rows.append(["Toplam Beton Miktarı", f"{format_m3(m3).replace(chr(46),chr(44))} m³"])
                invoice_details = c.execute(
                    "SELECT belge_bilgileri FROM fatura WHERE cari_id=? AND durum<>'İptal edildi'", (cari_id,))
                if any(stored_details(details).get("cari_isleme") for (details,) in invoice_details):
                    cari_summary_rows.extend([
                        ["Faturalı Kalan Borç", invoice_money(Decimal(invoiced) / 100) + " TL"],
                        ["Faturaya Bağlanmamış Satış Tutarı",
                         invoice_money(Decimal(unbilled) / 100) + f" TL ({unbilled_count} satış)"],
                    ])
                cari_summary_rows.extend([
                    ["Kalan Borç", invoice_money(max(balance,0)/100) + " TL"],
                    ["Fazla Ödeme Bakiyesi", invoice_money(max(-balance,0)/100) + " TL"],
                    ["Genel Cari Bakiye", cari_balance_label(Decimal(balance)/100, currency=True)]])
                cari_summary_rows.extend([label, invoice_money(amount/100) + " TL"] for label, amount in customer_payment_lines(customer_payment_details(c,cari_id))
                                         if amount and label not in ("Tahsilatı bekleyen çek","Ciro edilmiş çek"))
            elif report_type=="Cari Beton Satış Dökümü":
                cari=c.execute("SELECT unvan,telefon,vergi_no FROM cari WHERE id=?",(cari_id,)).fetchone()
                if not cari: raise ValueError("Cari hesap bulunamadı.")
                sales=c.execute("SELECT b.id,b.tarih,COALESCE(b.beton_cinsi,''),b.miktar_m3,b.birim_fiyat,COALESCE(b.pompa_ucreti,0),b.toplam,COALESCE(b.odeme_durumu,''),COALESCE(s.ad,''),COALESCE(b.aciklama,''),b.mikser_nakliye_ucreti FROM beton_satis b LEFT JOIN santiye s ON s.id=b.santiye_id WHERE b.cari_id=? ORDER BY b.tarih ASC,b.id ASC",(cari_id,)).fetchall()
                selected = set(sale_ids) if sale_ids is not None else None
                sales = [row[1:] for row in sales if selected is None or row[0] in selected]
                story.append(Paragraph(f"<b>Cari:</b> {escape(cari[0])} &nbsp;&nbsp; <b>Telefon:</b> {escape(cari[1] or '-')}",normal))
                rows=[["Tarih","Beton Cinsi","Miktar (m³)","Birim Fiyat (TL)","Pompa (TL)","Mikser Nakliye (TL)","Toplam (TL)","Ödeme Durumu","Şantiye","Açıklama"]]
                for r in sales:
                    rows.append([display_date(r[0]),r[1],format_m3(r[2]),f"{r[3]:,.2f}",f"{r[4]:,.2f}" if r[4] else "-",f"{r[9]:,.2f}" if r[9] else "-",f"{r[5]:,.2f}",r[6],Paragraph(escape(r[7] or '-'),normal),concrete_note(r[8], price=r[3])])
                total_m3=sum(safe_float(r[2] or 0) for r in sales); total_amount=sum(safe_float(r[5] or 0) for r in sales)
                rows.append(["GENEL TOPLAM","",f"{format_m3(total_m3)} m³","",f"{sum(r[4] for r in sales):,.2f}",
                             f"{sum(r[9] for r in sales):,.2f}",f"{total_amount:,.2f}","","",f"{len(sales)} satış"])
                story.append(Paragraph(f"Toplam beton miktarı: <b>{format_m3(total_m3)} m³</b> &nbsp;&nbsp; | &nbsp;&nbsp; Toplam satış: <b>{total_amount:,.2f} TL</b>",normal))
            elif report_type=="Cari Hareket Dökümü":
                cari=c.execute("SELECT unvan FROM cari WHERE id=?",(cari_id,)).fetchone()
                if not cari: raise ValueError("Cari hesap bulunamadı.")
                story.extend([Paragraph(escape(cari[0]), cari_title_style), Spacer(1, 6)])
                moves=c.execute("SELECT id,tarih,tur,kategori,COALESCE(aciklama,''),COALESCE(odeme_yontemi,''),tutar FROM hareket WHERE cari_id=? AND tur IN ('Borç','Alacak') ORDER BY tarih ASC,id ASC",(cari_id,)).fetchall()
                sale_details = {r[0]:r[1:] for r in c.execute("""SELECT b.id,b.beton_cinsi,b.miktar_m3,b.birim_fiyat,
                    b.pompa_ucreti,b.toplam,COALESCE(s.ad,''),b.aciklama,b.odeme_durumu,b.mikser_nakliye_ucreti
                    FROM beton_satis b LEFT JOIN santiye s ON s.id=b.santiye_id WHERE b.cari_id=?""", (cari_id,))}
                story.append(Paragraph(f"Cari No: {cari_id} · {len(moves)} hesap hareketi", normal))
                story.append(Spacer(1,6))
                rows=[["Tarih","Tür","İşlem","Açıklama / Belge","Ödeme Yöntemi","Borç (TL)","Ödeme / Mahsup (TL)","Bakiye (TL)"]]
                balance=Decimal("0")
                debit=credit=Decimal("0")
                for movement_id,tarih,tur,kategori,acik,odeme,tutar in moves:
                    amount=Decimal(str(tutar or 0))
                    if tur == "Borç": debit += amount
                    else: credit += amount
                    balance=debit-credit
                    detail = cari_movement_description(tur,kategori,acik,odeme,sale_details.get(linked_beton_sale_id(acik)))
                    cheque_detail = cheque_detail_for_movement(c, cari_id, tur, acik, odeme, tutar)
                    if cheque_detail:
                        detail += " · " + cheque_detail
                    rows.append([display_date(tarih),tur,kategori,f"{detail}\nFiş No {movement_id}",odeme,
                                 invoice_money(amount) if tur == "Borç" else "",invoice_money(amount) if tur == "Alacak" else "",
                                 cari_balance_label(balance, short=True)])
                rows.append(["","","","GENEL TOPLAM","",invoice_money(debit),invoice_money(credit),cari_balance_label(balance, short=True)])
            elif report_type=="Açık Borç Listesi":
                rows=[["Cari Ünvanı", "Toplam Borç (TL)", "Ödeme / Mahsup (TL)", "Kalan Borç (TL)", "Durum"]]
                debt_rows = list(debt_list_rows(c))
                total_debt=total_credit=total_remaining=0.0
                for _, name, debt, credit, remaining, status in debt_rows:
                    rows.append([Paragraph(escape(name),normal),invoice_money(debt),invoice_money(credit),invoice_money(remaining),status])
                    total_debt += safe_float(debt or 0); total_credit += safe_float(credit or 0); total_remaining += safe_float(remaining or 0)
                rows.append(["TOPLAM",invoice_money(total_debt),invoice_money(total_credit),invoice_money(total_remaining),f"{len(debt_rows)} cari"])
                story.extend([Paragraph(f"Listelenen cari: <b>{len(debt_rows)}</b> · Toplam kalan borç: <b>{invoice_money(total_remaining)} TL</b>", normal),
                              Paragraph("Fiyat bekleyen miktarlar, fiyat girilene kadar borç tutarına eklenmez.", normal),
                              Spacer(1,8)])
                if not debt_rows:
                    rows.append(["Borç bakiyesi bulunan cari hesap yok.","","","",""])
            elif report_type=="Gelir-Gider Raporu":
                rows=[["Tarih","Tür","Kategori","Cari","Açıklama","Ödeme","Tutar (TL)"]]
                for r in c.execute("SELECT h.tarih,h.tur,h.kategori,COALESCE(c.unvan,''),COALESCE(h.aciklama,''),COALESCE(h.odeme_yontemi,''),h.tutar FROM hareket h LEFT JOIN cari c ON c.id=h.cari_id WHERE h.tur IN ('Gelir','Gider') ORDER BY h.tarih ASC,h.id ASC"):
                    rows.append([display_date(r[0]),r[1],r[2],Paragraph(escape(r[3]),normal),r[4],r[5],f"{r[6]:,.2f}"])
                income=c.execute("SELECT COALESCE(SUM(tutar),0) FROM hareket WHERE tur='Gelir'").fetchone()[0]
                expense=c.execute("SELECT COALESCE(SUM(tutar),0) FROM hareket WHERE tur='Gider'").fetchone()[0]
                rows.extend([["","","","","Toplam gelir","",f"{income:,.2f}"],["","","","","Toplam gider","",f"{expense:,.2f}"],["","","","","Net","",f"{income-expense:,.2f}"]])
            elif report_type in ("Çek Listesi", "Alınan Çekler Dökümü", "Verilen Çekler Dökümü", *CHEQUE_STATUS_REPORTS):
                rows = [["Yön","Banka","Banka Kodu","Çek No","Keşideci/Lehtar","Vade","Tutar (TL)","Durum","Notlar"]]
                view = CHEQUE_STATUS_REPORTS.get(report_type, {
                    "Alınan Çekler Dökümü": "received", "Verilen Çekler Dökümü": "own",
                }.get(report_type, "all"))
                checks = [row for row in c.execute("""SELECT yon,COALESCE(banka,''),COALESCE(banka_kodu,''),
                    COALESCE(cek_no,''),COALESCE(kesideci_lehtar,''),vade,tutar,durum,COALESCE(notlar,'')
                    FROM cek ORDER BY vade,id""") if cheque_matches_view(row[0], row[7], view)]
                for r in checks:
                    rows.append([r[0],r[1],r[2],r[3],r[4],display_date(r[5]),f"{r[6]:,.2f}",r[7],r[8]])
                rows.append(["","","","","TOPLAM",f"{len(checks)} adet",f"{sum(r[6] for r in checks):,.2f}","",""])
            elif report_type == "Fatura Taslağı PDF":
                invoice = c.execute("""SELECT f.tarih, f.belge_no, f.aciklama, f.miktar_m3, f.birim_fiyat,
                    f.ara_toplam, f.kdv_oran, f.kdv_tutar, f.genel_toplam, f.fatura_turu,
                    f.tevkifat_oran, f.tevkifat_tutar, f.tahsil_edilecek, f.belge_bilgileri,
                    f.cari_id, c.unvan, c.vergi_no FROM fatura f LEFT JOIN cari c ON c.id=f.cari_id
                    WHERE f.id=?""", (cari_id,)).fetchone()
                if not invoice:
                    raise ValueError("Fatura taslağı bulunamadı.")
                (day, number, description, quantity, price, base, vat_rate, vat, gross,
                 kind, withholding_rate, withholding, payable, stored, customer_id, customer, tax_id) = invoice
                info = invoice_document_details(stored, customer_id)
                def invoice_paragraph(value, style=normal):
                    return Paragraph(escape(str(value or "—")).replace("\n", "<br/>"), style)

                block_title = ParagraphStyle("InvoiceSection", parent=normal, fontSize=10,
                                             leading=14, textColor=colors.HexColor("#315C16"))
                columns = (A4[0] - 68) / 2
                def detail_block(left, right):
                    block = Table([[left, right]], colWidths=[columns, columns], hAlign="LEFT")
                    block.setStyle(TableStyle([
                        ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#F4F7F5")),
                        ("BOX", (0, 0), (-1, -1), 0.5, colors.HexColor("#D0DAD4")),
                        ("INNERGRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#D0DAD4")),
                        ("VALIGN", (0, 0), (-1, -1), "TOP"),
                        ("LEFTPADDING", (0, 0), (-1, -1), 12),
                        ("TOPPADDING", (0, 0), (-1, -1), 10),
                        ("BOTTOMPADDING", (0, 0), (-1, -1), 10),
                    ]))
                    return block

                brand_style = ParagraphStyle("InvoiceBrand", parent=normal, fontSize=14, leading=18,
                                             textColor=colors.HexColor("#1F3412"))
                heading_style = ParagraphStyle("InvoiceHeading", parent=brand_style, fontSize=13,
                                               alignment=TA_RIGHT)
                draft_style = ParagraphStyle("InvoiceDraftNotice", parent=normal, alignment=TA_RIGHT)
                brand = [invoice_paragraph("HOYTAŞ", brand_style), invoice_paragraph("HAZIR BETON")]
                heading = [invoice_paragraph("SATIŞ FATURASI TASLAĞI", heading_style),
                           invoice_paragraph("Resmî belge yerine kullanılamaz.", draft_style)]
                icon = RLImage(logo_path, width=60, height=60, kind="proportional", mask="auto") if os.path.isfile(logo_path) else ""
                header = Table([[icon, brand, heading]], colWidths=[72, 124, columns * 2 - 196],
                               hAlign="LEFT")
                header.setStyle(TableStyle([
                    ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                    ("LINEBELOW", (0, 0), (-1, -1), 1.2, colors.HexColor("#FFB800")),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 10),
                ]))
                story.extend([
                    header, Spacer(1, 14),
                    detail_block(
                        [invoice_paragraph("SATICI", block_title), invoice_paragraph(info.get("satici_unvan") or "HOYTAŞ Hazır Beton"),
                         invoice_paragraph(info.get("satici_adres")),
                         invoice_paragraph(f"Vergi dairesi: {info.get('satici_daire') or '—'}"),
                         invoice_paragraph(f"VKN / TCKN: {info.get('satici_vkn') or '—'}")],
                        [invoice_paragraph("ALICI", block_title), invoice_paragraph(customer), invoice_paragraph(info.get("alici_adres")),
                         invoice_paragraph(f"Vergi dairesi: {info.get('alici_daire') or '—'}"),
                         invoice_paragraph(f"VKN / TCKN: {tax_id or '—'}")],
                    ),
                    Spacer(1, 10),
                    detail_block(
                        [invoice_paragraph("BELGE BİLGİLERİ", block_title),
                         invoice_paragraph(f"Taslak numarası: {number or '—'}"),
                         invoice_paragraph(f"Düzenleme tarihi: {display_date(day)}"),
                         invoice_paragraph(f"Senaryo: {info.get('senaryo') or 'Seçilmedi'}"),
                         invoice_paragraph(f"Fatura tipi: {'TEVKIFAT' if kind == 'Tevkifatlı' else 'SATIS'}")],
                        [invoice_paragraph("TESLİMAT BİLGİLERİ", block_title),
                         invoice_paragraph(f"Teslim tarihi: {display_date(info['teslim']) if info.get('teslim') else '—'}"),
                         invoice_paragraph(f"İrsaliye numarası: {info.get('irsaliye') or '—'}"),
                         *([invoice_paragraph(f"Tevkifat işlemi: {info.get('tevkifat_kodu') or '—'}")]
                           if withholding_rate else [])],
                    ),
                    Spacer(1, 14),
                ])
                rows = [["Sıra", "Mal / Hizmet", "Miktar", "Birim fiyat (TL)", "KDV oranı", "Mal / hizmet tutarı (TL)"],
                        ["1", f"Hazır beton\n{description}" if description else "Hazır beton",
                         format_m3(quantity).translate(str.maketrans(",.", ".,")) + " m³", invoice_money(price), f"%{vat_rate:g}", invoice_money(base)]]
                if info.get("kalemler"):
                    rows[1:] = [
                        [str(index), line["ad"], line["miktar"].replace(".", ",") + " " + line["birim"],
                         invoice_money(Decimal(line["fiyat"])), f"%{vat_rate:g}",
                         invoice_money(line["tutar_kurus"] / 100)]
                        for index, line in enumerate(info["kalemler"], 1)
                    ]
                    if description:
                        story.append(invoice_paragraph(description))
                invoice_totals = [("Mal / hizmet toplamı", base), ("KDV matrahı", base),
                                  (f"Hesaplanan KDV (%{vat_rate:g})", vat), ("Vergiler dahil toplam", gross)]
                if withholding_rate:
                    invoice_totals.append((f"KDV tevkifatı ({withholding_rate * 10:.0f}/10)", withholding))
                invoice_totals.append(("Ödenecek tutar", payable))
                invoice_footer = [
                    f"Yalnız {invoice_amount_in_words(payable)}",
                    "Fatura bilgileri: 213 sayılı Vergi Usul Kanunu, madde 230.",
                    "Elektronik belge düzenleme: 509 Sıra No.lu Vergi Usul Kanunu Genel Tebliği.",
                ]
            elif report_type=="Gelen Alış Faturaları":
                rows=[["Fatura Tarihi","Vade","Tedarikçi","Belge No","Açıklama","Genel Toplam (TL)","Ödenen (TL)","Kalan (TL)","Durum"]]
                for r in c.execute("SELECT gf.tarih,COALESCE(gf.vade,''),COALESCE(c.unvan,''),gf.belge_no,COALESCE(gf.aciklama,''),gf.genel_toplam,gf.odenen,gf.genel_toplam-gf.odenen,gf.durum FROM gelen_fatura gf LEFT JOIN cari c ON c.id=gf.cari_id ORDER BY COALESCE(NULLIF(gf.vade,''),gf.tarih) ASC,gf.id ASC"):
                    rows.append([display_date(r[0]),display_date(r[1]) if r[1] else "-",Paragraph(escape(r[2]),normal),r[3],r[4],f"{r[5]:,.2f}",f"{r[6]:,.2f}",f"{r[7]:,.2f}",r[8]])
                totals=c.execute("SELECT COALESCE(SUM(genel_toplam),0),COALESCE(SUM(odenen),0),COALESCE(SUM(genel_toplam-odenen),0) FROM gelen_fatura").fetchone()
                rows.append(["","","","","TOPLAM",f"{totals[0]:,.2f}",f"{totals[1]:,.2f}",f"{totals[2]:,.2f}",""])
            elif report_type=="Kasa ve Banka Raporu":
                rows=[["Tarih","Hesap Türü","Banka/Kaynak","İşlem","Açıklama","Giriş (TL)","Çıkış (TL)"]]
                for r in c.execute("SELECT tarih,'Nakit Kasa',kaynak,yon,COALESCE(aciklama,''),tutar FROM nakit_kasa ORDER BY tarih ASC,id ASC"):
                    rows.append([display_date(r[0]),r[1],r[2],r[3],r[4],f"{r[5]:,.2f}" if r[3]=="Para Girişi" else "-",f"{r[5]:,.2f}" if r[3]!="Para Girişi" else "-"])
                for r in c.execute("SELECT tarih,'Banka',banka,yon,COALESCE(aciklama,''),tutar FROM banka_hareket ORDER BY tarih ASC,id ASC"):
                    rows.append([display_date(r[0]),r[1],r[2],r[3],r[4],f"{r[5]:,.2f}" if r[3]=="Para Girişi" else "-",f"{r[5]:,.2f}" if r[3]!="Para Girişi" else "-"])
                totals=c.execute("SELECT COALESCE(SUM(CASE WHEN yon='Para Girişi' THEN tutar ELSE 0 END),0),COALESCE(SUM(CASE WHEN yon='Para Çıkışı' THEN tutar ELSE 0 END),0) FROM nakit_kasa").fetchone()
                bt=c.execute("SELECT COALESCE(SUM(CASE WHEN yon='Para Girişi' THEN tutar ELSE 0 END),0),COALESCE(SUM(CASE WHEN yon='Para Çıkışı' THEN tutar ELSE 0 END),0) FROM banka_hareket").fetchone()
                rows.append(["","","","","TOPLAM GİRİŞ",f"{totals[0]+bt[0]:,.2f}",""])
                rows.append(["","","","","TOPLAM ÇIKIŞ","",f"{totals[1]+bt[1]:,.2f}"])
            elif report_type in ("Beton Satış Raporu", "Beton Satışları Dökümü"):
                rows=[["Tarih","Müşteri","Beton Cinsi","Miktar (m³)","Birim Fiyat","Pompa Ücreti","Mikser Nakliye (TL)","Toplam (TL)","Ödeme Durumu","Açıklama"]]
                for r in c.execute("SELECT b.tarih,COALESCE(c.unvan,''),COALESCE(b.beton_cinsi,''),b.miktar_m3,b.birim_fiyat,COALESCE(b.pompa_ucreti,0),b.toplam,b.odeme_durumu,COALESCE(b.aciklama,''),COALESCE(s.ad,''),b.mikser_nakliye_ucreti FROM beton_satis b LEFT JOIN cari c ON c.id=b.cari_id LEFT JOIN santiye s ON s.id=b.santiye_id ORDER BY b.tarih ASC,b.id ASC"):
                    detail = concrete_note(r[8], r[9], price=r[4])
                    rows.append([display_date(r[0]),Paragraph(escape(r[1]),normal),r[2],format_m3(r[3]),f"{r[4]:,.2f}",f"{r[5]:,.2f}" if r[5] else "Yok",f"{r[10]:,.2f}" if r[10] else "-",f"{r[6]:,.2f}",r[7],detail])
                total=c.execute("SELECT COALESCE(SUM(miktar_m3),0),COALESCE(SUM(toplam),0),COUNT(*),COALESCE(SUM(pompa_ucreti),0),COALESCE(SUM(mikser_nakliye_ucreti),0) FROM beton_satis").fetchone()
                rows.append(["","GENEL TOPLAM","",f"{format_m3(total[0])} m³","",f"{total[3]:,.2f}",
                             f"{total[4]:,.2f}",f"{total[1]:,.2f}","",""])
                story.append(Paragraph(f"Toplam beton miktarı: <b>{format_m3(total[0])} m³</b>"
                                       f" &nbsp;&nbsp; | &nbsp;&nbsp; Toplam satış: <b>{total[1]:,.2f} TL</b>",normal))
                # Ana listeyi başka modüllerle karıştırmadan beton türü özeti ekle.
                beton_summary_rows=[["Beton Cinsi","Satış Adedi","Toplam Miktar (m³)","Toplam Tutar (TL)"]]
                by_type=c.execute("SELECT CASE WHEN TRIM(COALESCE(beton_cinsi,''))='' THEN 'Belirtilmemiş' ELSE beton_cinsi END, COUNT(*), COALESCE(SUM(miktar_m3),0), COALESCE(SUM(toplam),0) FROM beton_satis GROUP BY CASE WHEN TRIM(COALESCE(beton_cinsi,''))='' THEN 'Belirtilmemiş' ELSE beton_cinsi END ORDER BY 1 COLLATE NOCASE").fetchall()
                for kind,count,m3,amount in by_type:
                    beton_summary_rows.append([kind,str(count),format_m3(m3),f"{amount:,.2f}"])
                beton_summary_rows.append(["GENEL TOPLAM",str(total[2]),format_m3(total[0]),f"{total[1]:,.2f}"])
            else:
                raise ValueError(f"Bilinmeyen PDF raporu: {report_type}")
        # Uzun açıklama/unvanların sayfa dışına taşmasını engelle: tüm hücreleri
        # Paragraph yaparak satır kaydır ve tabloyu kullanılabilir sayfa genişliğine sığdır.
        from reportlab.platypus import Paragraph as RLParagraph
        wrapped_rows=[]
        from hybrid_report_style import numeric_heading
        bold_name = "HoytasTurkish-Bold" if font_name == "HoytasTurkish" and "HoytasTurkish-Bold" in pdfmetrics.getRegisteredFontNames() else font_name
        invoice_header = ParagraphStyle("InvoiceTableHeader", parent=normal, fontName=bold_name, textColor=colors.white)
        compact_report = report_type.startswith("Güncel Borç Dökümü - ")
        total_style = ParagraphStyle("ReportTotal", parent=normal, fontName=bold_name, textColor=colors.HexColor("#174D30"))
        for row_index, row in enumerate(rows):
            is_total = row_index > 0 and not compact_report and any(re.match(r"^(GENEL TOPLAM|RAPOR TOPLAMI|TOPLAM(?:\s|$)|LİSTELENEN İŞLEM TOPLAMI)", str(cell), re.I) for cell in row if isinstance(cell,str))
            row_style = invoice_header if row_index == 0 else total_style if is_total else normal
            wrapped=[]
            for column, cell in enumerate(row):
                if isinstance(cell, RLParagraph):
                    wrapped.append(cell)
                elif isinstance(cell, str):
                    safe = escape(cell).replace("\n", "<br/>")
                    if (report_type.startswith("Güncel Borç Dökümü - ") and row_index > 0
                            and (str(row[0]).startswith("GENEL TOPLAM ·") or str(row[0]).startswith("Kalan borç")
                                 or (row[0] and not any(row[1:]) and not str(row[0]).startswith("Bu grupta")))):
                        safe = "<font color=\"#111111\"><b>" + safe + "</b></font>"
                    style = row_style
                    if report_type.startswith("Güncel Borç Dökümü - ") and row_index > 0:
                        debt_label = str(row[0])
                        emphasized = (debt_label.startswith("GENEL TOPLAM ·") or
                                      debt_label.startswith("Kalan borç") or
                                      (debt_label and not any(row[1:]) and
                                       not debt_label.startswith("Bu grupta")))
                        if emphasized:
                            style = ParagraphStyle("DebtEmphasis", parent=row_style,
                                                   fontName=("HoytasTurkish-Bold" if font_name == "HoytasTurkish" and
                                                             "HoytasTurkish-Bold" in pdfmetrics.getRegisteredFontNames()
                                                             else font_name), fontSize=9.5,
                                                   leading=12, textColor=colors.HexColor("#111111"))
                    if ((report_type == "Cari Hesap Ekstresi" and column >= 5)
                            or (report_type == "Cari Hareket Dökümü" and column >= 5)
                            or (report_type == "Açık Borç Listesi" and 1 <= column <= 3)):
                        style = ParagraphStyle("StatementAmount", parent=style, alignment=TA_RIGHT)
                    elif not compact_report and column < len(rows[0]) and numeric_heading(rows[0][column]):
                        style = ParagraphStyle("ReportAmount", parent=style, alignment=TA_RIGHT)
                    wrapped.append(RLParagraph(safe, style))
                else:
                    wrapped.append(cell)
            wrapped_rows.append(wrapped)
        page_width = doc.width - 12
        # Her rapor türüne uygun sütun genişlikleri: tarih/tür gibi kısa alanlar
        # açıklama ve cari unvanı gibi uzun alanları ezmesin.
        width_ratios = {
            "Cari Hesap Ekstresi": [55, 30, 51, 50, 142, 68, 68, 83],
            "Gelir-Gider Raporu": [0.78, 0.72, 0.95, 1.55, 2.20, 0.90, 1.00],
            "Çek Listesi": [0.65, 0.90, 0.85, 0.95, 1.45, 0.85, 0.95, 0.85, 1.35],
            "Alınan Çekler Dökümü": [0.65, 0.90, 0.85, 0.95, 1.45, 0.85, 0.95, 0.85, 1.35],
            "Verilen Çekler Dökümü": [0.65, 0.90, 0.85, 0.95, 1.45, 0.85, 0.95, 0.85, 1.35],
            **{title: [0.65, 0.90, 0.85, 0.95, 1.45, 0.85, 0.95, 0.85, 1.35] for title in CHEQUE_STATUS_REPORTS},
            "Cari Hareket Dökümü": [0.8, 0.7, 0.9, 3.0, 0.9, 1.0, 1.15, 1.2],
            "Cari Beton Satış Dökümü": [0.8, 0.75, 0.75, 0.9, 0.8, 0.85, 0.95, 0.9, 1.15, 2.1],
            "Beton Satış Raporu": [0.8, 1.4, 0.75, 0.75, 0.9, 0.85, 0.85, 1.0, 0.95, 2.1],
            "Beton Satışları Dökümü": [0.8, 1.4, 0.75, 0.75, 0.9, 0.85, 0.85, 1.0, 0.95, 2.1],
            "Fatura Taslağı PDF": [0.45, 2.20, 0.85, 1.20, 0.80, 1.35],
            "Gelen Alış Faturaları": [0.85, 0.85, 1.45, 1.05, 1.55, 1.00, 1.00, 1.00, 0.95],
            "Kasa ve Banka Raporu": [0.85, 1.00, 1.15, 1.05, 2.10, 1.00, 1.00],
            "Açık Borç Listesi": [2.00, 1.05, 1.05, 1.15, 1.60],
        }.get(report_type)
        if report_type.startswith("Güncel Borç Dökümü - "):
            width_ratios=[2.5,0.75,1.25,1.25]
        if report_type.startswith("Tedarikçi Ekstresi - "):
            width_ratios = [1.0, 0.8, 1.3, 3.0, 1.2, 1.0, 1.0, 1.35]
        if report_type.startswith("Personel Puantajı - Ay Sonu Toplamları"):
            width_ratios = [2.2, 1.12, 1.12, 0.85, 1.1, 0.8, 1.0, 1.0, 1.5]
        elif report_type.startswith("Personel Puantajı - Detaylı Döküm"):
            width_ratios = [1.65, 1.1, 2.5, 1.7, 1.5, 1.0, 1.0]
        col_count = max(1, max(len(r) for r in wrapped_rows))
        if not width_ratios or len(width_ratios) != col_count:
            # Printed filtered lists derive widths from visible headings, not equal columns.
            width_ratios = []
            for heading in rows[0]:
                label = str(heading).casefold()
                width_ratios.append(2.8 if any(word in label for word in ("açıklama", "notlar"))
                                    else 1.55 if any(word in label for word in ("cari", "müşteri", "tedarikçi", "şantiye"))
                                    else 1.0)
        width_ratios = (width_ratios + [1.0] * col_count)[:col_count]
        ratio_sum = sum(width_ratios)
        col_widths = [page_width * ratio / ratio_sum for ratio in width_ratios]
        # Başlık satırı yalnızca ilk sayfada görünür; her sayfada tarih/tür satırı
        # tekrar etmez ve tablo sütunları sayfa genişliğinin dışına taşmaz.
        compact_debt_pdf = report_type.startswith("Güncel Borç Dökümü - ")
        table=Table(wrapped_rows, colWidths=col_widths, repeatRows=1, hAlign="LEFT", splitByRow=1, splitInRow=1)
        header_bg=colors.HexColor("#174D30")
        header_fg=colors.white
        alternate=colors.HexColor("#F4F8EF")
        body_backgrounds = [None, colors.Color(244 / 255, 248 / 255, 239 / 255, alpha=0.35)] if cari_watermark else [colors.white, alternate]
        table.setStyle(TableStyle([("BACKGROUND",(0,0),(-1,0),header_bg),("TEXTCOLOR",(0,0),(-1,0),header_fg),
            ("FONTNAME",(0,0),(-1,-1),font_name),("FONTSIZE",(0,0),(-1,-1),7),("GRID",(0,0),(-1,-1),0.35,colors.HexColor("#cbd0d4")),
            ("VALIGN",(0,0),(-1,-1),"TOP"),("ROWBACKGROUNDS",(0,1),(-1,-1),body_backgrounds),
            ("LEFTPADDING",(0,0),(-1,-1),4),("RIGHTPADDING",(0,0),(-1,-1),4),("TOPPADDING",(0,0),(-1,-1),4),("BOTTOMPADDING",(0,0),(-1,-1),4)]))
        if report_type == "Cari Hesap Ekstresi":
            table.setStyle(TableStyle([("BACKGROUND",(0,-1),(-1,-1),colors.HexColor("#DDECE0")),("LINEABOVE",(0,-1),(-1,-1),1,colors.HexColor("#174D30"))]))
        if (report_type in ("Cari Hareket Dökümü", "Açık Borç Listesi") or report_type.startswith("Tedarikçi Ekstresi - ")) and len(rows) > 1:
            if any("TOPLAM" in str(cell) for cell in rows[-1]):
                table.setStyle(TableStyle([
                    ("BACKGROUND", (0,-1), (-1,-1), colors.HexColor("#DCEBDD")),
                    ("LINEABOVE", (0,-1), (-1,-1), 1, colors.HexColor("#174D30")),
                    ("TOPPADDING", (0,-1), (-1,-1), 7),("BOTTOMPADDING", (0,-1), (-1,-1), 7),
                ]))
        if compact_debt_pdf:
            # Keep the complete list; reduce excessive whitespace in the PDF path.
            table.setStyle(TableStyle([
                ("FONTSIZE", (0,0), (-1,-1), 7),
                ("LEADING", (0,0), (-1,-1), 8),
                ("LEFTPADDING", (0,0), (-1,-1), 3),
                ("RIGHTPADDING", (0,0), (-1,-1), 3),
                ("TOPPADDING", (0,0), (-1,-1), 1),
                ("BOTTOMPADDING", (0,0), (-1,-1), 1),
            ]))
        if report_type.startswith("Güncel Borç Dökümü - "):
            for idx, row in enumerate(rows[1:],1):
                if row[0] in ("Kalan borç","GENEL TOPLAM KALAN BORÇ","Grup toplam kalan borç") or str(row[0]).startswith("GENEL TOPLAM ·"):
                    table.setStyle(TableStyle([("BACKGROUND",(0,idx),(-1,idx),colors.HexColor("#E1E9E5")),
                                               ("TOPPADDING",(0,idx),(-1,idx),4),
                                               ("BOTTOMPADDING",(0,idx),(-1,idx),4),
                                               ("LINEABOVE",(0,idx),(-1,idx),0.7,colors.HexColor("#80968A"))]))
                elif not any(row[1:]) and row[0] and not row[0].startswith("Bu grupta"):
                    table.setStyle(TableStyle([("BACKGROUND",(0,idx),(-1,idx),colors.HexColor("#E1E9E5")),
                                               ("SPAN",(0,idx),(-1,idx)),
                                               ("TOPPADDING",(0,idx),(-1,idx),5),
                                               ("BOTTOMPADDING",(0,idx),(-1,idx),5),
                                               ("LINEABOVE",(0,idx),(-1,idx),0.8,colors.HexColor("#80968A"))]))
        if not compact_debt_pdf:
            for idx,row in enumerate(rows[1:],1):
                if any(re.match(r"^(GENEL TOPLAM|RAPOR TOPLAMI|TOPLAM(?:\s|$)|LİSTELENEN İŞLEM TOPLAMI)",str(cell),re.I) for cell in row if isinstance(cell,str)):
                    table.setStyle(TableStyle([("BACKGROUND",(0,idx),(-1,idx),colors.HexColor("#DDECE0")),
                        ("LINEABOVE",(0,idx),(-1,idx),0.8,colors.HexColor("#174D30"))]))
        story.append(table)
        if invoice_totals:
            total_amount_style = ParagraphStyle("InvoiceTotalAmount",parent=normal,alignment=TA_RIGHT,fontName=bold_name)
            totals_table = Table([[invoice_paragraph(label,total_style if idx==len(invoice_totals)-1 else normal), invoice_paragraph(invoice_money(amount),total_amount_style)]
                                  for idx,(label, amount) in enumerate(invoice_totals)],
                                 colWidths=[178, 93], hAlign="RIGHT")
            totals_table.setStyle(TableStyle([
                ("LINEABOVE", (0, 0), (-1, -1), 0.4, colors.HexColor("#D0DAD4")),
                ("BACKGROUND", (0, -1), (-1, -1), colors.HexColor("#DFEDE4")),
                ("TOPPADDING", (0, 0), (-1, -1), 6),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
            ]))
            story.extend([Spacer(1, 12), totals_table])
        if invoice_footer:
            story.append(Spacer(1, 10))
            story.extend(Paragraph(escape(line), normal) for line in invoice_footer)
        if cari_summary_rows:
            story.append(Spacer(1,8))
            if report_type=="Cari Hesap Ekstresi":
                items=cari_summary_rows[1:]
                pairs=[]
                for pos in range(0,len(items),2):
                    part=items[pos:pos+2]
                    cells=[]
                    for label,value in part:
                        cells.extend([Paragraph(escape(label),normal),Paragraph(escape(value),total_style)])
                    pairs.append(cells+[""]*(4-len(cells)))
                summary_table=Table(pairs,colWidths=[page_width*.29,page_width*.21]*2,hAlign="LEFT")
                summary_table.setStyle(TableStyle([("VALIGN",(0,0),(-1,-1),"TOP"),("ROWBACKGROUNDS",(0,0),(-1,-1),[colors.white,colors.HexColor("#F4F8EF")]),("LINEABOVE",(0,0),(-1,0),.8,colors.HexColor("#174D30")),("TOPPADDING",(0,0),(-1,-1),3),("BOTTOMPADDING",(0,0),(-1,-1),3)]))
                story.append(summary_table)
            else:
                summary_table=Table(cari_summary_rows,colWidths=[page_width*0.58,page_width*0.42],hAlign="LEFT")
                summary_table.setStyle(TableStyle([("BACKGROUND",(0,0),(-1,0),colors.HexColor("#315C16")),("TEXTCOLOR",(0,0),(-1,0),colors.white),("FONTNAME",(0,0),(-1,-1),font_name),("FONTSIZE",(0,0),(-1,-1),8),("GRID",(0,0),(-1,-1),0.35,colors.HexColor("#cbd0d4")),("ROWBACKGROUNDS",(0,1),(-1,-1),body_backgrounds),("ALIGN",(1,1),(1,-1),"RIGHT"),("TOPPADDING",(0,0),(-1,-1),6),("BOTTOMPADDING",(0,0),(-1,-1),6)]))
                summary_table.setStyle(TableStyle([
                ("BACKGROUND", (0,-1), (-1,-1), colors.HexColor("#DEF2C4")),
                ("TEXTCOLOR", (0,-1), (-1,-1), colors.HexColor("#174D30")),
            ]))
                story.append(summary_table)
        if beton_summary_rows:
            story.extend([Spacer(1,12), Paragraph("BETON M³ ÖZETİ", title_style), Spacer(1,5)])
            summary_table=Table(beton_summary_rows,colWidths=[page_width*0.38,page_width*0.16,page_width*0.22,page_width*0.24],repeatRows=1)
            summary_table.setStyle(TableStyle([("BACKGROUND",(0,0),(-1,0),colors.HexColor("#315C16")),("TEXTCOLOR",(0,0),(-1,0),colors.white),("FONTNAME",(0,0),(-1,-1),font_name),("FONTSIZE",(0,0),(-1,-1),8),("GRID",(0,0),(-1,-1),0.35,colors.HexColor("#cbd0d4")),("ROWBACKGROUNDS",(0,1),(-1,-1),[colors.white,colors.HexColor("#F4F8EF")]),("ALIGN",(1,1),(-1,-1),"RIGHT"),("TOPPADDING",(0,0),(-1,-1),5),("BOTTOMPADDING",(0,0),(-1,-1),5)]))
            story.append(summary_table)
        def draw_cari_watermark(canvas, document):
            page_width, page_height = document.pagesize
            width = page_width * 0.48
            canvas.saveState()
            canvas.setFillAlpha(0.09)
            canvas.drawImage(logo_path, (page_width - width) / 2, (page_height - width) / 2,
                             width, width, preserveAspectRatio=True, anchor="c", mask="auto")
            canvas.restoreState()

        def report_page(canvas, document):
            if cari_watermark:
                draw_cari_watermark(canvas, document)
            width, height = document.pagesize
            canvas.saveState()
            canvas.setStrokeColor(colors.HexColor("#C9D9CD"))
            canvas.line(28,24,width-28,24)
            canvas.setFillColor(colors.HexColor("#365442"))
            canvas.setFont(font_name, 7)
            canvas.drawString(28,14,"HOYTAŞ Hazır Beton  |  " + (report_type[:65] + "…" if len(report_type)>65 else report_type))
            canvas.drawRightString(width-28,14,f"Sayfa {document.page}")
            canvas.restoreState()
        doc.build(story, onFirstPage=report_page, onLaterPages=report_page)

    def check_due_cheques(self):
        today=date.today(); soon=(today+timedelta(days=7)).isoformat(); today_s=today.isoformat()
        with connect() as c:
            rows=c.execute("SELECT yon,COALESCE(cek_no,''),COALESCE(kesideci_lehtar,''),vade,tutar FROM cek WHERE durum IN ('Bekliyor','Portföyde','Tahsilde') AND vade<=? ORDER BY vade ASC,id ASC",(soon,)).fetchall()
        if rows:
            lines=[]
            for yon,no,taraf,vade,tutar in rows[:15]:
                try: delta=(datetime.strptime(vade,"%Y-%m-%d").date()-today).days
                except ValueError: delta=0
                state="GECİKMİŞ" if delta<0 else ("BUGÜN" if delta==0 else f"{delta} gün kaldı")
                lines.append(f"{state}: {yon} çek {no} | {taraf} | Vade {vade} | {tutar:,.2f} TL")
            messagebox.showwarning("Çek vade hatırlatması","Yaklaşan veya geciken çekler:\n\n"+"\n".join(lines))

    def export_excel(self):
        path = filedialog.asksaveasfilename(title="HOYTAŞ Excel raporunu kaydet", defaultextension=".xlsx",
            filetypes=[("Excel çalışma kitabı", "*.xlsx")], initialfile="HOYTAS_Hazir_Beton_Rapor_" + datetime.now().strftime("%Y%m%d") + ".xlsx")
        if not path:
            return
        try:
            from openpyxl import Workbook, load_workbook
            from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
            from openpyxl.utils import get_column_letter
            from openpyxl.drawing.image import Image as XLImage
            tables = [
                ("Cari Hesaplar", "cari"), ("Gelir Gider", "hareket"), ("Çekler", "cek"),
                ("Stok Depo", "stok"), ("Personel", "personel"), ("Beton Satışları", "beton_satis"),
                ("Şantiyeler", "santiye"), ("Fatura Taslakları", "fatura"), ("Gelen Alış Faturaları", "gelen_fatura"), ("Gelen Fatura Ödemeleri", "gelen_fatura_odeme"), ("Nakit Kasa", "nakit_kasa"), ("Stok Hareketleri", "stok_hareket"), ("Maaş Ödemeleri", "maas_odeme"), ("Banka İşlemleri", "banka_hareket")]
            from hybrid_report_style import document_summary, report_sheet
            wb = Workbook()
            wb.remove(wb.active)
            with connect() as c:
                for sheet_name, table in tables:
                    ws = wb.create_sheet(sheet_name[:31])
                    # Her Excel sayfasında kurumsal logo ve başlık
                    logo_path = os.path.join(APP_DIR, "hoytas_logo.png")
                    if os.path.exists(logo_path):
                        logo = XLImage(logo_path)
                        scale = 85 / max(logo.width, logo.height)
                        logo.width *= scale
                        logo.height *= scale
                        ws.add_image(logo, "A1")
                    ws.merge_cells(start_row=6, start_column=1, end_row=6, end_column=5)
                    title_cell = ws.cell(row=6, column=1, value=f"HOYTAŞ HAZIR BETON | FİNANS VE İŞLETME YÖNETİMİ — {sheet_name.upper()}")
                    title_cell.font = Font(name="Calibri", size=14, bold=True, color="315C16")
                    title_cell.alignment = Alignment(vertical="center")
                    ws.row_dimensions[6].height = 28
                    columns_info = c.execute(f"PRAGMA table_info({table})").fetchall()
                    column_names = [info[1] for info in columns_info]
                    date_col = next((name for name in ("tarih", "vade") if name in column_names), None)
                    order_sql = f" ORDER BY {date_col} ASC" if date_col else ""
                    if "id" in column_names:
                        order_sql += (", id ASC" if order_sql else " ORDER BY id ASC")
                    cur = c.execute(f"SELECT * FROM {table}{order_sql}")
                    headers = [d[0] for d in cur.description]
                    for idx, value in enumerate(headers, 1):
                        ws.cell(row=8, column=idx, value=("Belge bilgileri" if value == "belge_bilgileri" else value.replace("_"," ").capitalize()))
                    for ridx, row in enumerate(cur.fetchall(), 9):
                        for cidx, value in enumerate(row, 1):
                            cell = ws.cell(row=ridx, column=cidx, value=document_summary(value) if headers[cidx-1] == "belge_bilgileri" else value)
                            if cell.data_type == "f":
                                cell.data_type = "s"
                    ws.freeze_panes = "A9"
                    ws.auto_filter.ref = f"A8:{get_column_letter(max(1,len(headers)))}{max(8,ws.max_row)}"
                    for cell in ws[8]:
                        cell.font = Font(bold=True, color="FFFFFF")
                        cell.fill = PatternFill("solid", fgColor="315C16")
                        cell.alignment = Alignment(vertical="center", wrap_text=True)
                    ws.row_dimensions[8].height = 28
                    for col in ws.iter_cols(min_row=8, max_row=ws.max_row):
                        letter = get_column_letter(col[0].column)
                        max_len = max((len(str(cell.value or "")) for cell in col[:300]), default=10)
                        ws.column_dimensions[letter].width = min(max(max_len + 2, 12), 38)
                    fit_description_columns(ws, header_row=8)
                    report_sheet(ws, header_row=8)
            # Cari bazında toplam beton m³: Excel raporunda ayrı, kolay bulunur özet.
            ws_m3 = wb.create_sheet("Cari Beton m3 Özeti")
            ws_m3.append(["Cari Ünvan", "Toplam Beton Satışı (m³)", "Satış Tutarı (TL)"])
            with connect() as c:
                m3_rows = c.execute("SELECT COALESCE(c.unvan,'Cariye Bağlanmamış'), COALESCE(SUM(b.miktar_m3),0), COALESCE(SUM(b.toplam),0) FROM beton_satis b LEFT JOIN cari c ON c.id=b.cari_id GROUP BY b.cari_id, c.unvan ORDER BY c.unvan ASC").fetchall()
            for row in m3_rows:
                ws_m3.append([row[0], safe_float(row[1] or 0), safe_float(row[2] or 0)])
            m3_total_row = ws_m3.max_row + 1
            ws_m3.append(["GENEL TOPLAM", f"=SUM(B2:B{m3_total_row-1})", f"=SUM(C2:C{m3_total_row-1})"])
            for cell in ws_m3[1]:
                cell.font = Font(bold=True, color="FFFFFF")
                cell.fill = PatternFill("solid", fgColor="477B35")
                cell.alignment = Alignment(vertical="center", wrap_text=True)
            for col in ws_m3.columns:
                letter = get_column_letter(col[0].column)
                ws_m3.column_dimensions[letter].width = min(max(max(len(str(cell.value or "")) for cell in col) + 2, 16), 42)
            ws_m3.freeze_panes = "A2"
            ws_m3.auto_filter.ref = ws_m3.dimensions
            # Beton cinsine göre ayrı m³ ve satış tutarı özeti.
            ws_type = wb.create_sheet("Beton Cinsi m3 Özeti")
            ws_type.append(["Beton Cinsi", "Satış Adedi", "Toplam Miktar (m³)", "Toplam Tutar (TL)"])
            with connect() as c:
                type_rows = c.execute("SELECT CASE WHEN TRIM(COALESCE(beton_cinsi,''))='' THEN 'Belirtilmemiş' ELSE beton_cinsi END, COUNT(*), COALESCE(SUM(miktar_m3),0), COALESCE(SUM(toplam),0) FROM beton_satis GROUP BY CASE WHEN TRIM(COALESCE(beton_cinsi,''))='' THEN 'Belirtilmemiş' ELSE beton_cinsi END ORDER BY 1 COLLATE NOCASE").fetchall()
                type_totals = c.execute("SELECT COUNT(*), COALESCE(SUM(miktar_m3),0), COALESCE(SUM(toplam),0) FROM beton_satis").fetchone()
            for row in type_rows:
                ws_type.append([row[0], int(row[1]), safe_float(row[2] or 0), safe_float(row[3] or 0)])
            ws_type.append(["GENEL TOPLAM", int(type_totals[0]), safe_float(type_totals[1]), safe_float(type_totals[2])])
            for cell in ws_type[1]:
                cell.font = Font(bold=True, color="FFFFFF")
                cell.fill = PatternFill("solid", fgColor="24583D")
                cell.alignment = Alignment(vertical="center", wrap_text=True)
            for col in ws_type.columns:
                letter = get_column_letter(col[0].column)
                ws_type.column_dimensions[letter].width = min(max(max(len(str(cell.value or "")) for cell in col) + 2, 16), 42)
            ws_type.freeze_panes = "A2"
            ws_type.auto_filter.ref = ws_type.dimensions
            report_sheet(ws_m3)
            report_sheet(ws_type)
            wb.save(path)
            # Kaydedilen xlsx dosyasini yeniden acarak dosya butunlugunu dogrula.
            from openpyxl import load_workbook
            check_wb = load_workbook(path, read_only=True, data_only=True)
            expected_sheets = [name[:31] for name, _ in tables] + ["Cari Beton m3 Özeti", "Beton Cinsi m3 Özeti"]
            actual_sheets = list(check_wb.sheetnames)
            check_wb.close()
            if actual_sheets != expected_sheets:
                raise RuntimeError("Excel dosyasının sayfa listesi beklenen raporla eşleşmiyor.")
            with open(path, "rb") as xlsx_file:
                if xlsx_file.read(2) != b"PK":
                    raise RuntimeError("Dosya geçerli bir XLSX/ZIP dosyası değil.")
            getattr(self, "_export_success", lambda _kind: None)("Excel")
        except ImportError:
            messagebox.showerror("Eksik bileşen", "Excel çıktısı için requirements.txt içindeki paketleri kurun veya kurulum.bat dosyasını yeniden çalıştırın.")
        except Exception as e:
            messagebox.showerror("Excel dışa aktarma hatası", str(e))

    def export_csv(self):
        folder = filedialog.askdirectory(title="CSV dosyalarının kaydedileceği klasörü seçin")
        if not folder: return
        tables = {"cari":"cari_hesaplar.csv","hareket":"gelir_gider.csv","cek":"cekler.csv","stok":"stok.csv","personel":"personel.csv","beton_satis":"beton_satislari.csv","santiye":"santiyeler.csv","fatura":"fatura_taslaklari.csv","gelen_fatura":"gelen_alis_faturalari.csv","gelen_fatura_odeme":"gelen_fatura_odemeleri.csv","nakit_kasa":"nakit_kasa.csv","stok_hareket":"stok_hareketleri.csv","maas_odeme":"maas_odemeleri.csv","banka_hareket":"banka_islemleri.csv"}
        try:
            with connect() as c:
                for table, filename in tables.items():
                    cur = c.execute(f"SELECT * FROM {table}")
                    rows = cur.fetchall()
                    headers = [d[0] for d in cur.description]
                    with open(os.path.join(folder,filename),"w",newline="",encoding="utf-8-sig") as f:
                        w=csv.writer(f,delimiter=";"); w.writerow(headers); w.writerows(rows)
            messagebox.showinfo("Tamamlandı",f"CSV dosyaları kaydedildi:\n{folder}")
        except Exception as e:
            messagebox.showerror("Hata",str(e))

    def _create_backup_file(self):
        os.makedirs(BACKUP_DIR, exist_ok=True)
        target = os.path.join(BACKUP_DIR, "hoytas_" + datetime.now().strftime("%Y%m%d_%H%M%S_%f") + ".db")
        with connect() as c:
            target = _verified_sqlite_backup(c, "hoytas")
        # Kullanıcının geçmiş yedekleri otomatik silinmez; saklama kararı kullanıcıdadır.
        return target

    def backup(self):
        try:
            target = self._create_backup_file()
            messagebox.showinfo("Yedek alındı", f"Yedek dosyası oluşturuldu:\n{target}")
        except Exception as e:
            messagebox.showerror("Yedekleme hatası", str(e))

    def automatic_backup(self):
        """Run daily verified backup outside the Tk event loop."""
        results = queue.Queue()
        def worker():
            try:
                os.makedirs(BACKUP_DIR, exist_ok=True)
                today = datetime.now().strftime("%Y%m%d")
                if not any(name.startswith("hoytas_" + today) and name.endswith(".db") for name in os.listdir(BACKUP_DIR)):
                    self._create_backup_file()
                results.put(None)
            except Exception as exc:
                results.put(str(exc))
        def poll():
            try:
                error = results.get_nowait()
            except queue.Empty:
                self.after(250, poll)
                return
            self.after(60 * 60 * 1000, self.automatic_backup)
            if error:
                messagebox.showwarning("Otomatik yedekleme", "Otomatik yedek alınamadı. Lütfen Şimdi Yedekle seçeneğini kullanın.\n\n" + error, parent=self)
        threading.Thread(target=worker, daemon=True).start()
        self.after(250, poll)

    def database_health_check(self):
        """Run non-destructive SQLite and FK checks, then create a verified snapshot."""
        try:
            with connect() as c:
                integrity = c.execute("PRAGMA integrity_check").fetchall()
                fk_errors = c.execute("PRAGMA foreign_key_check").fetchall()
                schema_version = c.execute("PRAGMA user_version").fetchone()[0]
                cheque_mismatches = c.execute("""
                    SELECT COUNT(*) FROM beton_satis b JOIN cek k
                    ON k.notlar = 'Beton satış tahsilatı #' || b.id AND k.yon = 'Alınan'
                    WHERE k.cari_id IS NOT b.cari_id
                """).fetchone()[0]
                advance_mismatches = c.execute("""SELECT COUNT(*) FROM maas_odeme m
                    LEFT JOIN maas_odeme a ON a.id=m.avans_id
                    WHERE (m.avans_id IS NOT NULL OR m.islem_turu='Avans Mahsubu') AND
                        (a.id IS NULL OR a.islem_turu<>'Nakit Avans' OR
                         m.islem_turu<>'Avans Mahsubu' OR m.personel_id<>a.personel_id OR m.tarih<a.tarih)
                    """).fetchone()[0]
                exceeded_advances = c.execute("SELECT COUNT(*) FROM (" + ADVANCE_BALANCES +
                    " GROUP BY a.id HAVING kalan_kurus<0)").fetchone()[0]
                record_counts = {}
                for table in ("cari", "hareket", "cek", "beton_satis", "fatura", "gelen_fatura", "maas_odeme"):
                    record_counts[table] = c.execute(f"SELECT COUNT(*) FROM {table}").fetchone()[0]
            backup_path = self._create_backup_file()
            integrity_ok = len(integrity) == 1 and integrity[0][0] == "ok"
            has_errors = fk_errors or cheque_mismatches or advance_mismatches or exceeded_advances
            status = "BAŞARILI" if integrity_ok and not has_errors else "İNCELEME GEREKİYOR"
            details = "\n".join(f"• {k}: {v:,} kayıt" for k,v in record_counts.items())
            fk_text = "Yabancı anahtar kontrolü: Sorun bulunmadı." if not fk_errors else f"Yabancı anahtar uyarısı: {len(fk_errors)} ilişki kaydı incelenmeli."
            report = (f"Sonuç: {status}\nŞema sürümü: {schema_version}\n"
                      f"SQLite bütünlük kontrolü: {'OK' if integrity_ok else integrity}\n{fk_text}\n"
                      f"Satışla carisi uyuşmayan bağlı çek: {cheque_mismatches}\n"
                      f"Bağlantısı tutarsız avans mahsubu: {advance_mismatches}\n"
                      f"Tutarı aşılmış avans: {exceeded_advances}\n\n"
                      f"Kayıt özeti:\n{details}\n\nDoğrulanmış yedek:\n{backup_path}")
            messagebox.showinfo("Veritabanı Sağlık Kontrolü", report, parent=self)
        except Exception as exc:
            messagebox.showerror("Veritabanı kontrolü başarısız",f"Kontrol tamamlanamadı. Mevcut veriler üzerinde onarım/silme yapılmadı.\n\n{exc}",parent=self)

    def show_db_path(self):
        messagebox.showinfo("Veritabanı",f"Veriler burada saklanıyor:\n{DB_PATH}\n\nEski veriler ilk açılışta bu konuma kopyalanır; yedekleri düzenli alın.")



INVOICE_DRAFT_PROFILES = ("", "TEMELFATURA", "TICARIFATURA", "EARSIVFATURA")


def choose_manual_invoice_debit(prompt, customer, payable):
    with connect() as db:
        rows = manual_invoice_debits(db, customer, payable)
    if not rows:
        return True, None
    choices = {
        f"#{row[0]} · {display_date(row[1])} · {invoice_money(row[4])} TL · {row[3] or row[2]}": row
        for row in rows
    }
    values = prompt("Daha Önce Cariye Yazılmış Fatura Borcu", [
        ("hareket", "Bu faturaya ait borç", "combo",
         ["Manuel borç bağlama", *choices]),
    ])
    if not values:
        return False, None
    return True, choices.get(values["hareket"])


def invoice_document_details(stored, customer_id):
    details = json.loads(stored or "{}")
    if details.get("cari_id") != customer_id:
        details.pop("alici_adres", None)
        details.pop("alici_daire", None)
    return details


def invoice_money(value):
    return f"{value:,.2f}".translate(str.maketrans(",.", ".,"))


def invoice_amount_in_words(value):
    units = ("", "Bir", "İki", "Üç", "Dört", "Beş", "Altı", "Yedi", "Sekiz", "Dokuz")
    tens = ("", "On", "Yirmi", "Otuz", "Kırk", "Elli", "Altmış", "Yetmiş", "Seksen", "Doksan")
    scales = ("", "Bin", "Milyon", "Milyar", "Trilyon", "Katrilyon")

    def words(number):
        if number >= 1000 ** len(scales):
            return f"{number:,}".replace(",", ".")
        groups = []
        for scale in scales:
            number, group = divmod(number, 1000)
            if not group:
                continue
            hundreds, remainder = divmod(group, 100)
            prefix = (units[hundreds] if hundreds > 1 else "") + ("Yüz" if hundreds else "")
            triplet = prefix + tens[remainder // 10] + units[remainder % 10]
            groups.append("Bin" if scale == "Bin" and group == 1 else triplet + scale)
        return "".join(reversed(groups)) or "Sıfır"

    cents = int((Decimal(str(value)) * 100).quantize(Decimal("1"), rounding=ROUND_HALF_UP))
    lira, kurus = divmod(abs(cents), 100)
    return f"{'Eksi ' if cents < 0 else ''}{words(lira)} Türk Lirası {words(kurus)} Kuruş"


def normalize_fatura_tarihi(value):
    """Accept Turkish dotted date or ISO; store ISO consistently."""
    value = (value or "").strip()
    if not value:
        return date.today().isoformat()
    if len(value) == 8 and value.isascii() and value.isdigit():
        value = f"{value[:2]}.{value[2:4]}.{value[4:]}"
    for fmt in ("%d.%m.%Y", "%Y-%m-%d"):
        try:
            return datetime.strptime(value, fmt).date().isoformat()
        except ValueError:
            pass
    raise ValueError("Fatura tarihi GG.AA.YYYY biçiminde olmalıdır.")


if __name__ == "__main__":
    app = None
    if os.name == "nt" and sys.version_info[:2] == (3, 14):
        bundled = os.path.join(os.environ["LOCALAPPDATA"], "HOYTASFinans", "Python314-Kitaplik")
        if os.path.isdir(bundled):
            sys.path.append(bundled)
    if (os.path.basename(os.path.normpath(ISOLATED_PROFILE_DIR)) == "canli-kullanim"
            and os.environ.get("HOYTAS_HYBRID_CAPTURE") == "1"):
        from hybrid_windows_profile import ENDPOINT

        os.environ["HOYTAS_MEMBERSHIP_URL"] = ENDPOINT
        os.environ["HOYTAS_SYNC_URL"] = ENDPOINT
    try:
        os.makedirs(BACKUP_DIR, exist_ok=True)
        # If the desktop icon was lost during an earlier update, recreate it on first launch.
        try:
            if not ISOLATED_PROFILE_DIR:
                _restore_desktop_shortcut_after_update(APP_DIR)
        except Exception as shortcut_exc:
            try:
                with open(os.path.join(USER_DATA_DIR, "guncelleme.log"), "a", encoding="utf-8") as log:
                    log.write(f"{datetime.now().isoformat(timespec='seconds')} | Kısayol: {shortcut_exc}\n")
            except OSError:
                pass
        import faulthandler
        _hang_log = open(os.path.join(USER_DATA_DIR, "donma_teshis.log"), "a", encoding="utf-8")
        faulthandler.enable(file=_hang_log)
        faulthandler.dump_traceback_later(20, repeat=True, file=_hang_log)
        app = HoytasApp()
        if ISOLATED_PROFILE_DIR and os.name == "nt":
            try:
                from hybrid_shortcut_setup import install_after_update

                install_after_update(ISOLATED_PROFILE_DIR, APP_VERSION, app.membership_client is not None)
            except Exception as shortcut_exc:
                app._log_update_error(shortcut_exc)
                messagebox.showwarning("HOYTAŞ kısayolu", f"v{APP_VERSION} açıldı, ancak masaüstü simgesi yenilenemedi. Ayrıntı güncelleme kaydına yazıldı.", parent=app)
        if os.environ.get("HOYTAS_SYNC_URL", "").strip():
            from hybrid_runtime import start_background_sync

            start_background_sync(app, connect, USER_DATA_DIR)
        # HoytasApp.__init__ already performs the initial refresh; avoid a duplicate startup pass.
        app.after(500, app.automatic_backup)
        app.after(900, app.check_due_cheques)
        def heartbeat():
            faulthandler.cancel_dump_traceback_later()
            faulthandler.dump_traceback_later(20, repeat=True, file=_hang_log)
            app.after(1000, heartbeat)
        app.after(1000, heartbeat)
        app.mainloop()
        faulthandler.cancel_dump_traceback_later()
    except SystemExit:
        raise
    except Exception:
        detail = traceback.format_exc()
        log_path = os.path.join(USER_DATA_DIR, "program_hatalari.log")
        try:
            with open(log_path, "a", encoding="utf-8") as log:
                log.write("\n--- UYGULAMA ACILIS HATASI ---\n" + detail + "\n")
        except OSError:
            pass
        try:
            messagebox.showerror("HOYTAŞ açılış hatası", "Program açılırken bir hata oluştu. Veritabanınızdaki kayıtlar silinmedi.\n\nHata kaydı: " + log_path + "\n\n" + str(detail.splitlines()[-1] if detail.splitlines() else "Bilinmeyen hata"))
        except Exception:
            pass
        try:
            if app is not None:
                app.destroy()
        except Exception:
            pass

