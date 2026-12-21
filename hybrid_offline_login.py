"""Time-limited Windows emergency access for an authenticated replica."""
from datetime import datetime, timedelta, timezone
from hashlib import pbkdf2_hmac
from hmac import compare_digest
import json
import os
from secrets import token_bytes
from tempfile import NamedTemporaryFile

from login_memory import protect


class OfflineLogin:
    def __init__(self, database, endpoint):
        self.database = database
        self.path = database.with_name("cevrimdisi-giris.bin")
        self.endpoint = endpoint

    def remember(self, account, password):
        if account.get("role") not in ("admin", "member") or not account.get("session") or not self.database.is_file():
            return
        salt = token_bytes(32)
        entry = {
            "name": account["username"], "role": account["role"], "endpoint": self.endpoint,
            "database": str(self.database.resolve()),
            "time": datetime.now(timezone.utc).isoformat(),
            "salt": salt.hex(), "digest": self.digest(password, salt).hex(),
        }
        encrypted = protect(json.dumps(entry).encode("utf-8"))
        with NamedTemporaryFile(dir=self.path.parent, delete=False) as stream:
            try:
                stream.write(encrypted)
                stream.close()
                os.replace(stream.name, self.path)
            finally:
                if os.path.exists(stream.name):
                    os.unlink(stream.name)

    def login(self, username, password):
        try:
            with self.path.open("rb") as stream:
                encrypted = stream.read(8193)
            if len(encrypted) > 8192:
                raise ValueError("Geçersiz kayıt")
            entry = json.loads(protect(encrypted, decrypt=True))
            age = datetime.now(timezone.utc) - datetime.fromisoformat(entry["time"])
            if not timedelta(0) <= age < timedelta(days=30):
                raise ValueError("Süre doldu")
            if (not self.database.is_file() or entry["role"] not in ("admin", "member")
                    or entry["endpoint"] != self.endpoint or entry["database"] != str(self.database.resolve())
                    or entry["name"].casefold() != username.casefold()
                    or not compare_digest(self.digest(password, bytes.fromhex(entry["salt"])),
                                          bytes.fromhex(entry["digest"]))):
                raise ValueError("Bilgiler uyuşmadı")
        except (OSError, ValueError, TypeError, KeyError, AttributeError):
            raise RuntimeError("Çevrimdışı giriş doğrulanamadı. Bu bilgisayarda son 30 gün içinde güncel sürümle onaylı merkezi giriş yapmış olmanız gerekir.") from None
        return {"username": entry["name"], "role": entry["role"], "session": None}

    @staticmethod
    def digest(password, salt):
        return pbkdf2_hmac("sha256", password.encode("utf-8"), salt, 600_000)
