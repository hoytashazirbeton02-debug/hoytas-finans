"""Synthetic UBL test; no real company/customer data."""
from unittest.mock import patch
from types import SimpleNamespace,MethodType
from decimal import Decimal
import hoytas as h
from hybrid_edm_invoice import parse_xml, import_invoice, PENDING, POSTED, matching_customers
from hybrid_invoice_ui import totals
from invoice_matching import invoice_quote, selected_sales, post_invoice, stored_details, record_is_posted

XML=b'''<?xml version="1.0" encoding="UTF-8"?>
<Invoice xmlns="urn:oasis:names:specification:ubl:schema:xsd:Invoice-2" xmlns:cac="urn:oasis:names:specification:ubl:schema:xsd:CommonAggregateComponents-2" xmlns:cbc="urn:oasis:names:specification:ubl:schema:xsd:CommonBasicComponents-2">
<cbc:ID>TEST2026000000001</cbc:ID><cbc:UUID>c26f09ce-54d2-4569-9ffc-2cafda1fed01</cbc:UUID><cbc:IssueDate>2026-12-26</cbc:IssueDate><cbc:ProfileID>TEMELFATURA</cbc:ProfileID><cbc:InvoiceTypeCode>SATIS</cbc:InvoiceTypeCode><cbc:DocumentCurrencyCode>TRY</cbc:DocumentCurrencyCode>
<cac:AccountingSupplierParty><cac:Party><cac:PartyIdentification><cbc:ID schemeID="VKN">1234567890</cbc:ID></cac:PartyIdentification><cac:PartyName><cbc:Name>Test Satici</cbc:Name></cac:PartyName></cac:Party></cac:AccountingSupplierParty>
<cac:AccountingCustomerParty><cac:Party><cac:PartyIdentification><cbc:ID schemeID="VKN">1234567891</cbc:ID></cac:PartyIdentification><cac:PartyName><cbc:Name>Test Alici</cbc:Name></cac:PartyName></cac:Party></cac:AccountingCustomerParty>
<cac:TaxTotal><cbc:TaxAmount currencyID="TRY">6000</cbc:TaxAmount><cac:TaxSubtotal><cbc:TaxAmount currencyID="TRY">6000</cbc:TaxAmount><cac:TaxCategory><cac:TaxScheme><cbc:TaxTypeCode>0015</cbc:TaxTypeCode></cac:TaxScheme></cac:TaxCategory></cac:TaxSubtotal></cac:TaxTotal>
<cac:LegalMonetaryTotal><cbc:TaxExclusiveAmount currencyID="TRY">30000</cbc:TaxExclusiveAmount><cbc:TaxInclusiveAmount currencyID="TRY">36000</cbc:TaxInclusiveAmount><cbc:PayableAmount currencyID="TRY">36000</cbc:PayableAmount></cac:LegalMonetaryTotal>
<cac:InvoiceLine><cbc:InvoicedQuantity unitCode="MTQ">10</cbc:InvoicedQuantity><cbc:LineExtensionAmount currencyID="TRY">30000</cbc:LineExtensionAmount><cac:TaxTotal><cac:TaxSubtotal><cbc:Percent>20</cbc:Percent></cac:TaxSubtotal></cac:TaxTotal><cac:Item><cbc:Name>C30 beton</cbc:Name></cac:Item><cac:Price><cbc:PriceAmount currencyID="TRY">3000</cbc:PriceAmount></cac:Price></cac:InvoiceLine>
</Invoice>'''

def fails(fn):
    try:fn()
    except ValueError:return
    raise AssertionError("Expected ValueError")

def verify():
    assert h.ISOLATED_PROFILE_DIR
    inv=parse_xml(XML)
    assert (inv.m3,inv.base,inv.payable)==(Decimal(10),3000000,3600000)
    assert totals(30000,20,Decimal(".4"))==(3000000,600000,3600000,240000,3360000)
    # Arithmetic reproduced from an example invoice photo; synthetic XML, not original EDM document.
    example_xml=XML.replace(b'>10</cbc:InvoicedQuantity>',b'>20</cbc:InvoicedQuantity>').replace(b'>3000</cbc:PriceAmount>',b'>3541.67</cbc:PriceAmount>').replace(b'>30000</cbc:',b'>70833.40</cbc:').replace(b'>6000</cbc:TaxAmount>',b'>14166.68</cbc:TaxAmount>').replace(b'>36000</cbc:',b'>85000.08</cbc:')
    example=parse_xml(example_xml)
    assert (example.m3,example.base,example.vat,example.payable)==(Decimal(20),7083340,1416668,8500008)
    assert totals(Decimal(20)*Decimal("3541.67"),20)==(7083340,1416668,8500008,0,8500008)
    xml2=XML.replace(b">SATIS<",b">TEVKIFAT<").replace(b">36000</cbc:PayableAmount>",b">33600</cbc:PayableAmount>").replace(b"<cac:LegalMonetaryTotal>",b'<cac:WithholdingTaxTotal><cbc:TaxAmount currencyID="TRY">2400</cbc:TaxAmount></cac:WithholdingTaxTotal><cac:LegalMonetaryTotal>')
    assert parse_xml(xml2).withheld==240000
    fails(lambda:parse_xml(XML.replace(b"36000</cbc:PayableAmount>",b"36001</cbc:PayableAmount>")))
    fails(lambda:parse_xml(XML.replace(b">SATIS<",b">IADE<")))
    fails(lambda:parse_xml(b'<!DOCTYPE a [<!ENTITY x SYSTEM "file:///etc/passwd">]>'+XML))
    fails(lambda:parse_xml(XML.replace(b'currencyID="TRY"',b'currencyID="USD"')))
    with h.connect() as db:
        cid=db.insert_shared("INSERT INTO cari(tur,unvan,vergi_no,created_at) VALUES('Müşteri','Test Alici','1234567891','2026-12-26')",()).lastrowid
        assert matching_customers(db,inv)==[(cid,"Test Alici")]
        fails(lambda:import_invoice(db,inv,"0000000000",cid))
    sale={"tarih":"2026-12-26","cari":f"{cid} - Test Alici","santiye":"","beton_cinsi":"C30","m3":"10","fiyat":"3000","pompa_ucreti":"0","mikser_nakliye_ucreti":"0","durum":"Vadeli / Tahsil Edilmedi","odeme_yontemi":"","banka":"","cek_no":"","vade":"","aciklama":"Test"}
    app=SimpleNamespace(prompt=lambda *_:sale,_resolve_site=lambda _:None,_refresh_selected_module=lambda:None,current_user={})
    app._prompt_for_cari=MethodType(h.HoytasApp._prompt_for_cari,app)
    with patch.object(h.messagebox,"showerror") as err:
        h.HoytasApp.add_beton(app,(cid,"Test Alici"))
        err.assert_not_called()
    with h.connect() as db:
        db.execute("BEGIN IMMEDIATE")
        sid=db.execute("SELECT id FROM beton_satis WHERE cari_id=?",(cid,)).fetchone()[0]
        before=db.execute("SELECT bakiye FROM cari_bakiye WHERE cari_id=?",(cid,)).fetchone()[0]
        fid=import_invoice(db,inv,"1234567890",cid)
        assert db.execute("SELECT bakiye FROM cari_bakiye WHERE cari_id=?",(cid,)).fetchone()[0]==before==30000
        assert db.execute("SELECT durum FROM fatura WHERE id=?",(fid,)).fetchone()[0]==PENDING
        assert record_is_posted(db,"fatura",fid)
        fails(lambda:import_invoice(db,inv,"1234567890",cid))
        quote=invoice_quote(db,cid,fid)
        sales=selected_sales(db,cid,[sid],h.index_beton_movements(db)[0])
        post_invoice(db,cid,fid,quote,sales)
        assert db.execute("SELECT bakiye FROM cari_bakiye WHERE cari_id=?",(cid,)).fetchone()[0]==36000
        assert db.execute("SELECT durum FROM fatura WHERE id=?",(fid,)).fetchone()[0]==POSTED
        assert db.execute("SELECT fatura_id FROM beton_satis WHERE id=?",(sid,)).fetchone()[0]==fid
        fails(lambda:invoice_quote(db,cid,fid))
        assert db.execute("PRAGMA integrity_check").fetchone()==("ok",)
    print("EDM XML parsing, validation, duplicate prevention and net-only cari posting passed")

def desktop():
    import tkinter as tk
    from tkinter import ttk
    from hybrid_invoice_ui import draft_summary
    from test_v174_window_layout import assert_visible
    root=tk.Tk()
    fields=[("tarih","Fatura tarihi","entry",None),("cari","Cari","combo",["1 - Test"]),
            ("belge","Belge no","entry",None),("aciklama","Açıklama","entry",None),
            ("miktar","Miktar","entry",None),("fiyat","Birim fiyat","entry",None),
            ("kdv","KDV","combo",["20","10"]),("tur","Fatura türü","combo",["Normal","Tevkifatlı"]),
            ("kod","Tevkifat","withholding_code",list(h.WITHHOLDING_LABELS))]
    errors=[]
    def inspect():
        win=next(w for w in root.winfo_children() if isinstance(w,tk.Toplevel))
        try:
            panel=win._invoice_summary
            texts=[w.cget("text") for w in panel.winfo_children() if isinstance(w,ttk.Label)]
            assert "36.000,00 TL" in texts,texts
            buttons={w.cget("text"):w for w in win._form_actions.winfo_children() if isinstance(w,ttk.Button)}
            assert_visible(buttons["Kaydet"],win);assert_visible(buttons["İptal"],win)
        except Exception as e:errors.append(e)
        finally:win.destroy()
    try:
        root.after(350,inspect)
        result=h.HoytasApp.prompt(root,"Yeni Satış Faturası Taslağı",fields,{"miktar":"10","fiyat":"3000"})
        assert result is None and not errors,errors
    finally:root.destroy()

if __name__=="__main__":
    import sys
    verify()
    if "--desktop" in sys.argv:desktop()

