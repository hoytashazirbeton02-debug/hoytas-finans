"""HOYTAŞ local UBL sales invoice import. No EDM credentials or remote writes."""
from dataclasses import dataclass
from datetime import date
from decimal import Decimal, InvalidOperation
from hashlib import sha256
from pathlib import Path
from uuid import UUID
import json
import re
import xml.etree.ElementTree as ET
from invoice_matching import cents, stored_details, invoice_quote, post_invoice, selected_sales

PENDING = "EDM eşleşme bekliyor"
POSTED = "EDM cariye işlendi"
NS = {"i":"urn:oasis:names:specification:ubl:schema:xsd:Invoice-2",
      "a":"urn:oasis:names:specification:ubl:schema:xsd:CommonAggregateComponents-2",
      "b":"urn:oasis:names:specification:ubl:schema:xsd:CommonBasicComponents-2"}
MAX_BYTES = 8 * 1024 * 1024

def val(node, path, default=""):
    element = node.find(path, NS)
    return (element.text or "").strip() if element is not None else default

def number(value):
    try:
        n = Decimal(value)
        if not n.is_finite() or n < 0 or n > Decimal("1000000000000"):
            raise ValueError()
        return n
    except (InvalidOperation, ValueError):
        raise ValueError("Faturada geçersiz veya desteklenmeyen sayısal alan var.") from None

def amount(node, path, *, optional=False):
    element = node.find(path, NS)
    if element is None and optional:
        return 0
    if element is None or element.get("currencyID","TRY") != "TRY":
        raise ValueError("Eksik tutar veya TRY dışı para birimi.")
    return cents(number((element.text or "").strip()))

def identity(root, party):
    p = root.find("a:" + party + "/a:Party", NS)
    if p is None:
        raise ValueError("Satıcı veya alıcı bilgisi eksik.")
    tax = [el.text.strip() for el in p.findall("a:PartyIdentification/b:ID",NS)
           if el.get("schemeID","").upper() in ("VKN","TCKN") and el.text]
    if len(set(tax)) != 1 or not re.fullmatch(r"[0-9]{10,11}",tax[0]):
        raise ValueError("Faturada tek ve geçerli satıcı/alıcı VKN veya TCKN gerekli.")
    name = val(p,"a:PartyName/b:Name") or " ".join(filter(None,[val(p,"a:Person/b:FirstName"),val(p,"a:Person/b:FamilyName")]))
    addr = ", ".join(filter(None,[val(p,"a:PostalAddress/b:StreetName"),val(p,"a:PostalAddress/b:BuildingNumber"),val(p,"a:PostalAddress/b:CitySubdivisionName"),val(p,"a:PostalAddress/b:CityName")]))
    return {"tax":tax[0],"name":name,"address":addr,"office":val(p,"a:PartyTaxScheme/a:TaxScheme/b:Name")}

@dataclass(frozen=True)
class Invoice:
    number: str
    uuid: str
    day: str
    profile: str
    kind: str
    seller: dict
    buyer: dict
    base: int
    vat: int
    gross: int
    withheld: int
    payable: int
    lines: tuple
    digest: str
    note: str
    @property
    def m3(self):
        return sum((Decimal(x["miktar"]) for x in self.lines if x["birim"]=="m³"),Decimal(0))

def parse_xml(data):
    if not data or len(data) > MAX_BYTES:
        raise ValueError("XML boyutu 8 MB sınırını aşıyor veya dosya boş.")
    # Reject DTD/ENTITY and non-UTF-8 before parsing untrusted local documents.
    try: decoded = data.decode("utf-8-sig")
    except UnicodeDecodeError: raise ValueError("UTF-8 UBL/XML dosyası gerekli.") from None
    if "\x00" in decoded or re.search(r"<!\s*(DOCTYPE|ENTITY)",decoded,re.I):
        raise ValueError("DTD veya harici varlık içeren XML kabul edilmez.")
    try: root = ET.fromstring(decoded)
    except ET.ParseError: raise ValueError("Geçerli bir UBL/XML fatura dosyası değil.") from None
    if root.tag != "{"+NS["i"]+"}Invoice":
        raise ValueError("Yalnızca UBL satış faturası XML dosyası kabul edilir.")
    number_id = val(root,"b:ID")
    if not number_id or len(number_id)>80:
        raise ValueError("Fatura numarası eksik/geçersiz.")
    try: uuid = str(UUID(val(root,"b:UUID"))); day = date.fromisoformat(val(root,"b:IssueDate")).isoformat()
    except ValueError: raise ValueError("ETTN veya fatura tarihi geçersiz.") from None
    kind = val(root,"b:InvoiceTypeCode")
    if kind not in ("SATIS","TEVKIFAT") or val(root,"b:DocumentCurrencyCode") != "TRY":
        raise ValueError("İlk sürüm yalnızca TRY normal ve tevkifatlı satış faturalarını destekler; iade/istisna aktarılmaz.")
    seller,buyer=identity(root,"AccountingSupplierParty"),identity(root,"AccountingCustomerParty")
    if seller["tax"] == buyer["tax"]: raise ValueError("Satıcı ile alıcı aynı olamaz.")
    total = root.find("a:LegalMonetaryTotal",NS)
    if total is None: raise ValueError("Fatura toplamları eksik.")
    base=amount(total,"b:TaxExclusiveAmount")
    gross=amount(total,"b:TaxInclusiveAmount")
    payable=amount(total,"b:PayableAmount")
    if amount(total,"b:PrepaidAmount",optional=True) or amount(total,"b:PayableRoundingAmount",optional=True):
        raise ValueError("Ön ödeme veya yuvarlama içeren faturalar ilk sürümde desteklenmiyor.")
    vat = 0
    for tax in root.findall("a:TaxTotal",NS):
        subtax=tax.findall("a:TaxSubtotal",NS)
        if not subtax or any(val(s,"a:TaxCategory/a:TaxScheme/b:TaxTypeCode") != "0015" for s in subtax):
            raise ValueError("KDV dışındaki vergiler bu aktarımda desteklenmiyor.")
        vat += amount(tax,"b:TaxAmount")
        if sum(amount(s,"b:TaxAmount") for s in subtax)!=amount(tax,"b:TaxAmount"):
            raise ValueError("KDV alt toplamları uyuşmuyor.")
    withheld = sum(amount(t,"b:TaxAmount") for t in root.findall("a:WithholdingTaxTotal",NS))
    if not base or not payable or gross != base+vat or payable != gross-withheld or withheld>vat or (kind=="SATIS" and withheld) or (kind=="TEVKIFAT" and not withheld):
        raise ValueError("Matrah/KDV/tevkifat/ödenecek toplamları uyuşmuyor.")
    lines=[]
    for item in root.findall("a:InvoiceLine",NS):
        if len(lines)>=500: raise ValueError("En fazla 500 fatura kalemi desteklenir.")
        name=val(item,"a:Item/b:Name") or val(item,"a:Item/b:Description")
        qty=item.find("b:InvoicedQuantity",NS)
        if not name or qty is None: raise ValueError("Fatura kalemi adı veya miktarı eksik.")
        q=number((qty.text or "").strip()); price=number(val(item,"a:Price/b:PriceAmount"))
        line_base=amount(item,"b:LineExtensionAmount")
        unit=qty.get("unitCode","")
        rate=val(item,"a:TaxTotal/a:TaxSubtotal/b:Percent","0")
        if not q: raise ValueError("Sıfır miktarlı kalem desteklenmiyor.")
        lines.append({"ad":name,"miktar":str(q),"birim":"m³" if unit=="MTQ" else unit or "birim",
                      "fiyat":str(price),"tutar_kurus":line_base,"kdv_oran":str(number(rate))})
    if not lines or sum(l["tutar_kurus"] for l in lines)!=base:
        raise ValueError("Kalem toplamı matrahla uyuşmuyor. Genel iskonto/ek masraf olan belgeler manuel kontrol gerektirir.")
    return Invoice(number_id,uuid,day,val(root,"b:ProfileID"),kind,seller,buyer,base,vat,gross,withheld,payable,tuple(lines),sha256(data).hexdigest(), "\n".join((e.text or "").strip() for e in root.findall("b:Note",NS))[:4000])

def read_xml(path):
    with Path(path).open("rb") as f: return parse_xml(f.read(MAX_BYTES+1))

def matching_customers(db, invoice):
    return db.execute("SELECT id,unvan FROM cari WHERE TRIM(COALESCE(vergi_no,''))=? AND tur IN ('Müşteri','Diğer') ORDER BY id",(invoice.buyer["tax"],)).fetchall()

def import_invoice(db, invoice, own_tax, customer):
    """Caller holds a write transaction. Import only, not a new debit."""
    if str(own_tax).strip()!=invoice.seller["tax"]:
        raise ValueError("HOYTAŞ VKN/TCKN ile XML satıcısı uyuşmuyor.")
    matches=matching_customers(db,invoice)
    if len(matches)!=1 or matches[0][0]!=customer:
        raise ValueError("Alıcı VKN/TCKN tek bir cariyle eşleşmelidir. Cari kartını kontrol edin.")
    for cid,num,raw in db.execute("SELECT cari_id,belge_no,belge_bilgileri FROM fatura"):
        edm=stored_details(raw).get("edm") or {}
        if edm.get("uuid")==invoice.uuid or (edm.get("satici_vkn")==invoice.seller["tax"] and str(num).casefold()==invoice.number.casefold()) or (cid==customer and str(num).casefold()==invoice.number.casefold()):
            raise ValueError("Bu ETTN veya fatura numarası zaten kayıtlı. Mevcut faturayı kontrol edin.")
    details={"cari_id":customer,"satici_unvan":invoice.seller["name"],"satici_vkn":invoice.seller["tax"],
             "satici_adres":invoice.seller["address"],"satici_daire":invoice.seller["office"],
             "alici_adres":invoice.buyer["address"],"alici_daire":invoice.buyer["office"],
             "senaryo":invoice.profile,"kalemler":list(invoice.lines),
             "edm":{"uuid":invoice.uuid,"sha256":invoice.digest,"satici_vkn":invoice.seller["tax"],
                    "alici_vkn":invoice.buyer["tax"],"alici_unvan":invoice.buyer["name"],"tur":invoice.kind}}
    m3=invoice.m3
    concrete=sum(l["tutar_kurus"] for l in invoice.lines if l["birim"]=="m³")
    price=float(Decimal(concrete)/100/m3) if m3 else 0
    return db.insert_shared("""INSERT INTO fatura(tarih,cari_id,belge_no,aciklama,miktar_m3,birim_fiyat,
        ara_toplam,kdv_oran,kdv_tutar,genel_toplam,durum,fatura_turu,tevkifat_oran,tevkifat_tutar,tahsil_edilecek,odenen,belge_bilgileri)
        VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,0,?)""",
        (invoice.day,customer,invoice.number,invoice.note,float(m3),price,invoice.base/100,
         100*invoice.vat/invoice.base,invoice.vat/100,invoice.gross/100,PENDING,
         "Tevkifatlı" if invoice.withheld else "Normal",100*invoice.withheld/invoice.vat if invoice.vat else 0,
         invoice.withheld/100,invoice.payable/100,json.dumps(details,ensure_ascii=False))).lastrowid
