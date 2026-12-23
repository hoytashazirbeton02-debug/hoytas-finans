"""Install the current verified live client on a new Windows workstation."""
import json
import os
from pathlib import Path
import re
import shutil
import subprocess
import sys
import tempfile
import urllib.request
import zipfile
from hybrid_auto_update import fetch_live_update

MANIFEST="https://raw.githubusercontent.com/hoytashazirbeton02-debug/hoytas-finans/refs/heads/v91-hibrit-entegrasyon/canli-manifest.json"
REQUIRED={"hoytas.py","HOYTAS.pyw","HOYTAS.ico","hoytas_logo.png","CANLI_GUNCELLEME.json","requirements.txt",
          "HOYTAS_Dogrudan_Kisayol.vbs","hybrid_shortcut_setup.py","hybrid_auto_update.py","hybrid_replay_recovery.py","hybrid_windows_icon.py"}


def extract_verified_package(package, staging, version):
    with zipfile.ZipFile(package) as archive:
        names=archive.infolist()
        if not names or len(names)>5000 or sum(x.file_size for x in names)>1024**3:
            raise ValueError("Paket boyutu geçersiz")
        roots=set()
        files=set()
        for x in names:
            name=x.filename.replace("\\","/")
            parts=name.rstrip("/").split("/")
            if name.startswith("/") or any(p in ("",".","..") or ":" in p for p in parts):
                raise ValueError("Paket yolu geçersiz")
            if (x.external_attr>>16)&0o170000 == 0o120000:
                raise ValueError("Paket sembolik bağlantı içeriyor")
            if name.lower().endswith((".db",".sqlite",".sqlite3")):
                raise ValueError("Kurulum paketinde işletme verisi olamaz")
            roots.add(parts[0])
            if len(parts)>1 and not x.is_dir():
                files.add("/".join(parts[1:]))
        if len(roots)!=1 or not REQUIRED<=files or archive.testzip():
            raise ValueError("Canlı paket bütünlüğü geçersiz")
        archive.extractall(staging)
    source=staging/next(iter(roots))
    if json.loads((source/"CANLI_GUNCELLEME.json").read_text(encoding="utf-8"))!={"channel":"hoytas-canli","version":version}:
        raise ValueError("Sürüm kimliği uyuşmuyor")
    if not re.search(rf"^APP_VERSION\s*=\s*{version}$",(source/"hoytas.py").read_text(encoding="utf-8"),re.M):
        raise ValueError("Program sürümü uyuşmuyor")
    return source


def main():
    if os.name!="nt":
        raise RuntimeError("Bu kurulum Windows içindir")
    profile=Path(os.environ["LOCALAPPDATA"])/"HOYTASFinans"/"canli-kullanim"
    profile.mkdir(parents=True,exist_ok=True)
    if (profile/"hoytas.db").exists() or (profile/"aktif_program_yolu.txt").exists():
        raise RuntimeError("Bu bilgisayarda HOYTAŞ zaten kurulu. Mevcut programın güncelleme özelliğini kullanın.")
    print("Doğrulanmış güncel sürüm indiriliyor...")
    version,package=fetch_live_update(urllib.request.Request(MANIFEST,headers={"User-Agent":"HOYTAS-Installer/1.0","Cache-Control":"no-cache"}),profile,0)
    try:
        # Stage on the destination filesystem; never overwrite an existing version.
        versions=profile/"surumler";versions.mkdir(exist_ok=True)
        dest=versions/f"v{version}"
        with tempfile.TemporaryDirectory(dir=versions) as tmp:
            source=extract_verified_package(package,Path(tmp),version)
            if dest.exists():
                if not all((dest / name).is_file() and (dest / name).read_bytes() == (source / name).read_bytes()
                           for name in REQUIRED):
                    raise RuntimeError("Var olan sürüm klasörü doğrulanamadı; üzerine yazılmadı.")
            subprocess.run([sys.executable,"-m","pip","install","--user","-r",str(source/"requirements.txt"),"pillow"],check=True)
            if not dest.exists():
                source.rename(dest)
        subprocess.run([sys.executable,"-c","from hybrid_shortcut_setup import install_shortcut; install_shortcut()"],cwd=dest,check=True)
        pythonw=Path(sys.executable).with_name("pythonw.exe")
        subprocess.Popen([str(pythonw),str(dest/"HOYTAS.pyw")],cwd=dest)
        print(f"HOYTAS v{version} kuruldu. Kullanıcı hesabıyla giriş yapın.")
    finally:
        package.unlink(missing_ok=True)

if __name__=="__main__":
    try:
        main()
    except Exception as error:
        print("Kurulum:",error,file=sys.stderr)
        sys.exit(1)
