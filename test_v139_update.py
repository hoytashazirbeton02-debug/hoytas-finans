"""Verify the installer and replacement process with a disposable profile."""
import json
import os
from pathlib import Path
from tempfile import TemporaryDirectory
from types import SimpleNamespace
import unittest
from unittest.mock import patch
import zipfile

import hoytas as h


class UpdateRestartTest(unittest.TestCase):
    def test_install_activates_and_restarts_after_modal_form(self):
        with TemporaryDirectory(prefix="HOYTAŞ deneme ") as temp:
            profile = Path(temp)
            db = profile / "hoytas.db"
            backups = profile / "yedekler"
            with h.connect(db) as connection:
                connection.execute("INSERT INTO cari(tur,unvan,created_at) VALUES('Müşteri','Deneme','2026-11-30')")
            version = h.APP_VERSION + 1
            package = profile / "update.zip"
            with zipfile.ZipFile(package, "w") as archive:
                archive.writestr("hoytas.py", f"""APP_VERSION = {version}
import os
from pathlib import Path
Path('started.txt').write_text(os.environ['HOYTAS_PROFILE_DIR'], encoding='utf-8')
""")
                archive.writestr("DEGISIKLIKLER_v%d.txt" % version, "Test")
                archive.writestr("Baslat.vbs", "Test")
                archive.writestr("CANLI_GUNCELLEME.json", json.dumps({"channel": "hoytas-canli", "version": version}))
                for name in h.LIVE_UPDATE_FILES:
                    archive.writestr(name, "Test")

            scheduled = []
            closed = []
            app = SimpleNamespace(
                after_idle=lambda fn, *args: scheduled.append((fn, args)),
                after=lambda _, fn, *args: scheduled.append((fn, args)),
                destroy=lambda: closed.append(True),
                grab_current=lambda: "open form",
                _log_update_error=lambda error: self.fail(str(error)),
            )
            app._activate_installed_version = h.HoytasApp._activate_installed_version.__get__(app)
            app._restart_after_update = h.HoytasApp._restart_after_update.__get__(app)

            def run_scheduled():
                fn, args = scheduled.pop(0)
                fn(*args)

            children = []
            popen = h.subprocess.Popen

            def start(*args, **kwargs):
                process = popen(*args, **kwargs)
                children.append(process)
                return process

            with patch.multiple(h, USER_DATA_DIR=str(profile), DB_PATH=str(db),
                                BACKUP_DIR=str(backups), ISOLATED_PROFILE_DIR=str(profile)), \
                    patch.dict(os.environ, {"HOYTAS_PROFILE_DIR": str(profile)}), \
                    patch.object(h.subprocess, "Popen", side_effect=start), \
                    patch.object(h.messagebox, "showerror") as error:
                h.HoytasApp.install_update_package(app, package)
                error.assert_not_called()
                destination = profile / "surumler" / f"v{version}"
                self.assertEqual((profile / "aktif_program_yolu.txt").read_text(encoding="utf-16"), str(destination))
                self.assertEqual(len(list(backups.glob("*.db"))), 1)
                run_scheduled()
                self.assertEqual(children, [])
                self.assertEqual(closed, [])

                app.grab_current = lambda: None
                run_scheduled()
                self.assertEqual(closed, [True])
                self.assertEqual(children[0].wait(timeout=15), 0)
                self.assertEqual((destination / "started.txt").read_text(encoding="utf-8"), str(profile))

                app._update_restart_pending = False
                h.HoytasApp.install_update_package(app, package)
                run_scheduled()
                self.assertEqual(children[1].wait(timeout=15), 0)
                self.assertEqual(closed, [True, True])
                self.assertEqual(len(list(backups.glob("*.db"))), 1)
                error.assert_not_called()


if __name__ == "__main__":
    unittest.main()
