"""Register a direct, windowless launch for the existing live profile."""
import os
from pathlib import Path
import subprocess
import shutil
import sys

from hybrid_identity import replica_slot
from hybrid_start_live import readonly


def install_shortcut(*, existing_only=False):
    folder = Path(__file__).resolve().parent
    pythonw = Path(sys.executable).with_name("pythonw.exe")
    for path in (pythonw, folder / "HOYTAS.pyw", folder / "HOYTAS.ico"):
        if not path.is_file():
            raise FileNotFoundError(path)
    command = ["cscript.exe", "//nologo", "//U", "HOYTAS_Dogrudan_Kisayol.vbs", str(pythonw)]
    if existing_only:
        command.append("existing-only")
    result = subprocess.run(command, cwd=folder, check=True,
                            stdout=subprocess.PIPE, encoding="utf-16-le",
                            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    selected = result.stdout.strip().lstrip("\ufeff")
    if selected:
        from hybrid_windows_icon import APP_ID, shortcut_app_id
        shortcut = Path(selected)
        shortcut_app_id(shortcut)
        if shortcut_app_id(shortcut, read=True) != APP_ID:
            raise RuntimeError("HOYTAŞ masaüstü kısayolu kimliği doğrulanamadı")
        appdata = os.environ.get("APPDATA")
        if appdata:
            programs = Path(appdata) / "Microsoft" / "Windows" / "Start Menu" / "Programs"
            programs.mkdir(parents=True, exist_ok=True)
            start = programs / "HOYTAS Finans ve Isletme.lnk"
            if not start.exists() or shortcut_app_id(start, read=True) == APP_ID:
                shutil.copy2(shortcut, start)
    return pythonw, folder


def install_after_update(profile, version, central):
    if not central:
        return
    completed = Path(profile) / f"masaustu-kisayolu-v{version}.ok"
    if not completed.is_file():
        install_shortcut(existing_only=False)
        completed.touch()


def main():
    profile = Path(os.environ["LOCALAPPDATA"]) / "HOYTASFinans" / "canli-kullanim"
    with readonly(profile / "hoytas.db") as db:
        if replica_slot(db) != 1:
            raise RuntimeError("Canlı HOYTAŞ profili bulunamadı.")
    pythonw, folder = install_shortcut()
    subprocess.Popen([str(pythonw), str(folder / "HOYTAS.pyw")], cwd=folder)
    return 0


if __name__ == "__main__":
    sys.exit(main())
