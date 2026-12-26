"""Conservative EDM PDF import. Archive only: never post a ledger movement."""
import base64
import hashlib
import io
import json
import re
from datetime import datetime
from decimal import Decimal

STATUS = "EDM Arşiv"
MAX_PDF = 500_000
NUM = r"(?:\d{1,3}(?:\.\d{3})+|\d+)(?:,\d+)?"

def parse_pdf(raw):
    from pypdf import PdfReader
    if len(raw)>MAX_PDF or not raw.startswith(b"%PDF-"):
        raise ValueError("PDF biçimi veya boyutu desteklenmiyor (en çok 500 KB).")
    reader = PdfReader(io.BytesIO(raw))
    if reader.is_encrypted or not 1 <= len(reader.pages) <= 5:
        raise ValueError("Şifreli veya beş sayfadan uzun PDF desteklenmiyor.")
    text = "\n".join(p.extract_text(extraction_mode="layout") for p in reader.pages)
    return parse_text(text)

def parse_text(text):
    def field(pattern):
        found = re.findall(pattern, text, re.I|re.M)
        if len(found)!=1:
            raise ValueError("EDM PDF alanı eksik veya belirsiz; arşivleme yapılmadı.")
        return found[0]
    def dec(v): return Decimal(v.replace(".","").replace(",","."))
    def amount(label): return dec(field(label + r"\s+(" + NUM + r")\s*TL\b"))
    seller = field(r"\bVKN:\s*(\d{10})\b(?=[^\n]*\n[\s\S]*?\bSAYIN\b)")
    ids = re.findall(r"\b(?:VKN|TCKN):\s*(\d{10,11})\b",text)
    if len(ids)!=2 or ids[0]!=seller or seller==ids[1] or not re.search(r"^HOYTAŞ\b",text,re.M|re.I):
        raise ValueError("PDF, HOYTAŞ tarafından düzenlenen satış faturası olarak doğrulanamadı.")
    number = field(r"Fatura No:\s*([A-Z0-9]{16})\b")
    ettn=field(r"ETTN:\s*([0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12})\b").lower()
    day=datetime.strptime(field(r"Fatura Tarihi:\s*(\d{2}-\d{2}-\d{4})"),"%d-%m-%Y").date().isoformat()
    kind=field(r"Fatura Tipi:\s*(TEVKIFAT|SATIS)\b").upper()
    base=amount("Mal Hizmet Toplam Tutarı")
    gross=amount("Vergiler Dahil Toplam Tutar")
    net=amount("Ödenecek Tutar")
    vat=gross-base
    wh=gross-net
    if base<=0 or vat<0 or wh<0 or net<=0 or wh>vat:
        raise ValueError("Fatura toplamları geçersiz.")
    if kind=="TEVKIFAT":
        rate=dec(field(r"Hesaplanan KDV Tevkifat\s*\(\s*%("+NUM+r")\s*\)"))
        if amount(r"Hesaplanan KDV Tevkifat\s*\(%"+NUM+r"\)")!=wh or abs(vat*rate/100-wh)>Decimal("0.01"):
            raise ValueError("Tevkifat toplamı uyuşmuyor.")
        code=field(r"Tevkifat Sebebi:\s*(\d{3})-")
    else:
        if wh: raise ValueError("Normal fatura tevkifat içeriyor.")
        rate=Decimal(0); code=""
    # Only recognized rows are recorded as informational details; no guessing or adding beton m³.
    items=[]
    for line in text.splitlines():
        parts=re.split(r"\s{2,}",line.strip())
        if len(parts)<5 or not parts[0].isdigit():
            continue
        for i, part in enumerate(parts[1:],1):
            m=re.fullmatch(r"("+NUM+r")\s+(ton|m³|m3|adet|kg|hizmet)",part,re.I)
            if m and i>=2 and i+1<len(parts):
                price=re.fullmatch(r"("+NUM+r")\s*TL",parts[i+1])
                if price:
                    items.append(dict(name=parts[i-1],quantity=str(dec(m[1])),
                                      unit=m[2],price=str(dec(price[1]))))
                break
    recipient=ids[1]
    name=field(r"^SAYIN\s*\n([^\n]+)").split("  ")[0].strip()
    return dict(number=number,ettn=ettn,date=day,recipient=recipient,name=name,
                base=str(base),gross=str(gross),net=str(net),vat=str(vat),withholding=str(wh),
                rate=str(rate),code=code,kind=kind,items=items)

def choices(db, invoice):
    rows=db.execute("SELECT id,unvan,COALESCE(vergi_no,'') FROM cari WHERE COALESCE(arsivli,0)=0 ORDER BY unvan").fetchall()
    def digits(v): return re.sub(r"\D","",v)
    exact=[r for r in rows if digits(r[2])==invoice["recipient"]]
    return exact or [r for r in rows if not digits(r[2])]

def archive(db, customer, data, raw):
    if parse_pdf(raw)!=data:
        raise ValueError("Kaynak fatura değişti.")
    if customer not in [r[0] for r in choices(db,data)]:
        raise ValueError("Cari vergi numarası uyuşmuyor.")
    digest=hashlib.sha256(raw).hexdigest()
    for number, stored in db.execute("SELECT belge_no,belge_bilgileri FROM fatura"):
        details=json.loads(stored or "{}")
        edm=details.get("edm",{}) if isinstance(details,dict) else {}
        if str(number or "").strip().upper()==data["number"].upper() or edm.get("ettn")==data["ettn"] or edm.get("sha256")==digest:
            raise ValueError("Bu fatura zaten kayıtlı.")
    details={"cari_id":customer,"edm":{**data,"sha256":digest,
              "pdf":base64.b64encode(raw).decode("ascii")}}
    real=lambda k:float(data[k])
    vat_rate=round(real("vat")/real("base")*100,4)
    return db.insert_shared("""INSERT INTO fatura(tarih,cari_id,belge_no,aciklama,miktar_m3,birim_fiyat,
       ara_toplam,kdv_oran,kdv_tutar,genel_toplam,durum,fatura_turu,tevkifat_oran,tevkifat_tutar,
       tahsil_edilecek,odenen,belge_bilgileri) VALUES(?,?,?,?,0,0,?,?,?,?,?,?,?,?,?,0,?)""",
       (data["date"],customer,data["number"],("EDM PDF · Borca işlenmedi" + (" · " + "; ".join(f"{i['name']} {i['quantity']} {i['unit']}" for i in data["items"]) if data["items"] else "")),real("base"),vat_rate,
        real("vat"),real("gross"),STATUS,"Tevkifatlı" if data["kind"]=="TEVKIFAT" else "Normal",
        real("rate")/100,real("withholding"),real("net"),json.dumps(details,ensure_ascii=False))).lastrowid

def original_pdf(stored):
    item=json.loads(stored or "{}").get("edm")
    if not item: return None
    raw=base64.b64decode(item["pdf"],validate=True)
    if hashlib.sha256(raw).hexdigest()!=item["sha256"]:
        raise ValueError("Arşiv PDF bütünlüğü doğrulanamadı.")
    return raw
