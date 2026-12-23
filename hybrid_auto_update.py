"""Unattended, hash-verified downloads for the fixed HOYTAŞ live channel."""
from datetime import datetime, timedelta
import hashlib
import hmac
import json
import os
import re
import tempfile
import urllib.request
from pathlib import Path



# One automatic network check per local calendar day, shared by restarts.
DAILY_UPDATE_HOUR = 8


def _daily_marker(data_dir, day):
    return Path(data_dir) / "guncelleme_kontrolu" / day.isoformat()


def claim_daily_update(data_dir, now=None):
    """Reserve today's check atomically even if two app instances start."""
    now = now or datetime.now()
    if now.hour < DAILY_UPDATE_HOUR:
        return False
    marker = _daily_marker(data_dir, now.date())
    marker.parent.mkdir(parents=True, exist_ok=True)
    try:
        with marker.open("x", encoding="ascii"):
            pass
    except FileExistsError:
        return False
    return True


def next_daily_update_delay_ms(data_dir, now=None):
    """Return time until today's or tomorrow's 08:00 local check."""
    now = now or datetime.now()
    today = now.replace(hour=DAILY_UPDATE_HOUR, minute=0, second=0, microsecond=0)
    if _daily_marker(data_dir, now.date()).exists():
        target = today + timedelta(days=1)
    else:
        target = max(today, now)
    # Bound local-only timer to an hour to catch sleep or clock adjustments.
    return min(3600000, max(1000, int((target - now).total_seconds() * 1000)))


def fetch_live_update(manifest_request, data_dir, current_version, *, opener=None):
    opener = opener or urllib.request.urlopen
    with opener(manifest_request, timeout=20) as response:
        raw = response.read(256*1024+1)
    if len(raw)>256*1024:
        raise ValueError("Manifest çok büyük")
    m=json.loads(raw)
    if not isinstance(m,dict) or m.get("channel")!="hoytas-canli":
        raise ValueError("Canlı güncelleme kanalı doğrulanamadı")
    version=m.get("version")
    url=m.get("package_url","")
    digest=m.get("sha256","")
    if type(version) is not int or not 1<=version<=9999 or not isinstance(url,str) or not re.fullmatch(
        r"https://github\.com/hoytashazirbeton02-debug/hoytas-finans/archive/[0-9a-f]{40}\.zip",url
    ) or not isinstance(digest,str) or not re.fullmatch(r"[0-9a-f]{64}",digest):
        raise ValueError("Güncelleme manifesti geçersiz")
    if version<=current_version:
        return None
    fd,path=tempfile.mkstemp(prefix=f"hoytas_auto_v{version}_",suffix=".zip",dir=data_dir)
    os.close(fd)
    try:
        sha=hashlib.sha256()
        size=0
        req=urllib.request.Request(url,headers={"User-Agent":"HOYTAS-Updater/1.0"})
        with opener(req,timeout=60) as response,open(path,"wb") as out:
            while True:
                chunk=response.read(1024*1024)
                if not chunk:
                    break
                size+=len(chunk)
                if size>500*1024*1024:
                    raise ValueError("Güncelleme paketi çok büyük")
                sha.update(chunk)
                out.write(chunk)
        if not size or not hmac.compare_digest(sha.hexdigest(),digest):
            raise ValueError("Güncelleme SHA-256 doğrulanamadı")
        return version,Path(path)
    except BaseException:
        Path(path).unlink(missing_ok=True)
        raise
