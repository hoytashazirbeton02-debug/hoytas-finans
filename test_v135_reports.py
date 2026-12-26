"""Verify report routing and PDF content with mixed invoice states."""
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import Mock, patch

from pypdf import PdfReader

import hoytas as h
from test_v133_invoice_period import verify as verify_period


def verify():
    with patch.dict(h.os.environ, {"HOYTAS_HYBRID_CAPTURE": "1"}):
        customer, _ = verify_period()
    with h.connect() as db:
        plain = db.execute("INSERT INTO cari(tur,unvan,created_at) VALUES('Müşteri','Peşin','2026-11-01')").lastrowid
        invoice = db.execute("SELECT id FROM fatura WHERE belge_no='DÖNEM-1'").fetchone()[0]
        db.execute("UPDATE beton_satis SET beton_cinsi='C35' WHERE cari_id=? AND fatura_id IS NULL", (customer,))
        sale = db.execute("SELECT id FROM beton_satis WHERE cari_id=? AND fatura_id IS NULL", (customer,)).fetchone()[0]

    app = SimpleNamespace()
    output = Path(h.ISOLATED_PROFILE_DIR) / "report.pdf"

    def read(report, record=None, **kwargs):
        h.HoytasApp.generate_pdf(app, report, str(output), record, **kwargs)
        pdf = PdfReader(output)
        assert pdf.metadata.title == f"HOYTAŞ - {report}"
        return "\n".join(page.extract_text() for page in pdf.pages)

    general, billed, unbilled = h.CARI_STATEMENT_REPORTS
    full = read(general, customer)
    assert "Genel Cari Bakiye" in full and "Faturalı Kalan Borç" in full and "15 m³" in full
    assert "Faturalı Kalan Borç" not in read(general, plain)
    with h.connect() as db:
        db.executemany("""INSERT INTO hareket(tarih,cari_id,tur,kategori,tutar)
            VALUES(?,?,?,?,?)""", (
            ("2026-12-09", plain, "Alacak", "Tahsilat", 50000),
            ("2026-12-10", plain, "Borç", "Satış", 108000),
            ("2026-12-10", plain, "Borç", "Satış", 137250),
        ))
    statement = read(general, plain)
    assert all(value in " ".join(statement.split()) for value in (
        "Cari: Peşin", "Fiş No", "Belge No", "Döküm Dönemi", "50.000,00 (Fazla Ödeme)", "58.000,00 (Borçlu)",
        "195.250,00 (Borçlu)", "245.250,00 TL", "195.250,00 TL (Borçlu)",
    )), statement
    assert "Cari No" not in statement and "BRN" not in statement
    billed_pdf = read(billed, customer)
    assert all(value in billed_pdf for value in ("DÖNEM-1", "DÖNEM-2", "10.000,00", "2.000,00"))
    assert "C35" not in billed_pdf
    unbilled_pdf = read(unbilled, customer)
    assert all(value in unbilled_pdf for value in ("C35", "5.000,00", "03.12.2026"))
    assert "DÖNEM-1" not in unbilled_pdf and "10.000,00" not in unbilled_pdf
    assert "C35" in read("Cari Beton Satış Dökümü", customer, sale_ids=(sale,))
    assert "Cari Hareket Dökümü" in read("Cari Hareket Dökümü", customer)
    assert "DÖNEM-1" in read("Fatura Taslağı PDF", invoice)
    for report in ("Beton Satışları Dökümü", "Gelir-Gider Raporu", "Açık Borç Listesi",
                   "Çek Listesi", "Alınan Çekler Dökümü", "Verilen Çekler Dökümü",
                   *h.CHEQUE_STATUS_REPORTS, "Gelen Alış Faturaları", "Kasa ve Banka Raporu"):
        assert report in read(report), report

    for module in ("Banka İşlemleri", "Nakit Kasa", "Personel", "Maaş Ödemeleri",
                   "Mastarcı Hesabı", "Stok / Depo", "Stok Hareketleri", "Alış Faturaları"):
        content = read(module + " Listesi", display_rows=[["Kayıt"], ["Görünür kayıt"]])
        assert module in content and "Görünür kayıt" in content
        assert "Beton Cinsi" not in content

    app.prompt = Mock(return_value={"rapor": unbilled})
    app.export_single_cari_pdf = Mock()
    h.HoytasApp.choose_cari_statement_pdf(app, customer)
    app.export_single_cari_pdf.assert_called_once_with(customer, unbilled)
    for report, record in ((billed, plain), (unbilled, plain), ("Geçersiz rapor", None)):
        try:
            read(report, record)
        except ValueError:
            continue
        raise AssertionError(f"An empty or unknown report was accepted: {report}")


def verify_pending_debt():
    names = ("Fiyat Bekleyen Cari", "Karma Borçlu Cari", "Tahsil Edilen Cari")
    with h.connect() as db:
        pending, mixed, paid = [
            db.execute("INSERT INTO cari(tur,unvan,created_at) VALUES('Müşteri',?,'2026-11-30')",
                       (name,)).lastrowid for name in names
        ]
        sales = ((pending, 20, 0, 0, "Vadeli"), (pending, 10.5, 0, 0, "Vadeli"),
                 (mixed, 4, 0, 500, "Vadeli"), (mixed, 8, 100, 800, "Vadeli"),
                 (paid, 7, 0, 0, "Tahsil Edildi"))
        for values in sales:
            sale = db.execute("""INSERT INTO beton_satis
                (tarih,cari_id,miktar_m3,birim_fiyat,toplam,odeme_durumu)
                VALUES('2026-11-30',?,?,?,?,?)""", values).lastrowid
            h.sync_beton_sale_cari_movement(db, sale)

        supplier_names = ("Sanayi Tedarikçisi", "Eski Sanayi Carisi")
        for name, kind in zip(supplier_names, ("Tedarikçi", "Diğer")):
            supplier = db.execute(
                "INSERT INTO cari(tur,unvan,created_at) VALUES(?,?,'2026-11-30')",
                (kind, name),
            ).lastrowid
            db.execute("""INSERT INTO hareket(tarih,cari_id,tur,kategori,tutar)
                VALUES('2026-11-30',?,'Borç','Sanayi Alışverişi',1000)""", (supplier,))

        db.execute("UPDATE cari SET tur='Diğer' WHERE id=?", (pending,))

    app = SimpleNamespace(borc_tree=SimpleNamespace(), fill_tree=Mock())
    h.HoytasApp.refresh_borc_takip(app)
    shown = {row[0]: row for row in app.fill_tree.call_args.args[1]}
    assert shown[pending][4:] == ("0.00", "30,5 m³ · Fiyat bekliyor")
    assert shown[mixed][4:] == ("1,300.00", "4 m³ · Fiyat bekliyor")
    assert paid not in shown
    assert not set(supplier_names).intersection(row[1] for row in shown.values())

    output = Path(h.ISOLATED_PROFILE_DIR) / "pending-debt.pdf"
    h.HoytasApp.generate_pdf(app, "Açık Borç Listesi", str(output))
    content = "\n".join(page.extract_text() for page in PdfReader(output).pages)
    assert all(value in content for value in (*names[:2], "30,5 m³", "Fiyat bekliyor"))
    assert all(name not in content for name in (names[2], *supplier_names))

    with h.connect() as db:
        for (sale,) in db.execute("SELECT id FROM beton_satis WHERE cari_id=?", (pending,)).fetchall():
            db.execute("UPDATE beton_satis SET birim_fiyat=100,toplam=miktar_m3*100 WHERE id=?", (sale,))
            h.sync_beton_sale_cari_movement(db, sale)
    h.HoytasApp.refresh_borc_takip(app)
    shown = {row[0]: row for row in app.fill_tree.call_args.args[1]}
    assert shown[pending][4:] == ("3,050.00", "Ödeme / mahsup kaydı yok")


def verify_receipts():
    with h.connect() as db:
        customer = db.execute("""INSERT INTO cari(tur,unvan,created_at)
            VALUES('Müşteri','Örnek İnşaat','2026-12-10')""").lastrowid
        supplier = db.execute("""INSERT INTO cari(tur,unvan,created_at)
            VALUES('Tedarikçi','Çimento Ltd.','2026-12-10')""").lastrowid
        collection = db.insert_shared("""INSERT INTO hareket
            (tarih,cari_id,tur,kategori,tutar,odeme_yontemi)
            VALUES('2026-12-10',?,'Alacak','Tahsilat',400.25,'Çek')""", (customer,)).lastrowid
        mirror = db.insert_shared("""INSERT INTO hareket
            (tarih,cari_id,tur,kategori,tutar,odeme_yontemi)
            VALUES('2026-12-10',?,'Gelir','Tahsilat',400.25,'Çek')""", (customer,)).lastrowid
        supplier_payment = db.insert_shared("""INSERT INTO hareket
            (tarih,cari_id,tur,kategori,tutar,odeme_yontemi)
            VALUES('2026-12-10',?,'Alacak','Tedarikçi Ödemesi',100,'Nakit')""", (supplier,)).lastrowid
        bill = db.insert_shared("""INSERT INTO gelen_fatura(tarih,cari_id,belge_no,genel_toplam)
            VALUES('2026-12-10',?,'ALIŞ-001',950)""", (supplier,)).lastrowid
        invoice_payment = db.insert_shared("""INSERT INTO gelen_fatura_odeme
            (fatura_id,tarih,tutar,yontem,aciklama)
            VALUES(?,'2026-12-10',250,'Banka','Kısmi ödeme')""", (bill,)).lastrowid
        db.insert_shared("""INSERT INTO cek(yon,cari_id,cek_no,vade,tutar,banka)
            VALUES('Alınan',?,'CK-100','2026-12-17',400.25,'Örnek Banka')""", (customer,))
    for source, record_id, expected in (
        ("movement", collection, ("Tahsilat Makbuzu", "400,25", "CK-100", "17.12.2026")),
        ("movement", supplier_payment, ("Ödeme Makbuzu", "100,00", "Çimento Ltd.")),
        ("invoice", invoice_payment, ("Ödeme Makbuzu", "250,00", "ALIŞ-001")),
    ):
        with h.connect() as db:
            receipt = h.payment_receipt(db, source, record_id)
            assert receipt == h.payment_receipt(db, source, record_id)
            assert db.total_changes == 0
        output = Path(h.ISOLATED_PROFILE_DIR) / f"{receipt[1]}.pdf"
        h.HoytasApp.generate_pdf(SimpleNamespace(), receipt[0], str(output), receipt=receipt)
        pages = PdfReader(output).pages
        assert len(pages) == 1 and int(pages[0].mediabox.width) == 595
        assert all(text in pages[0].extract_text() for text in (*expected, receipt[1]))
    with h.connect() as db:
        try:
            h.payment_receipt(db, "movement", mirror)
        except ValueError:
            pass
        else:
            raise AssertionError("A receipt was issued for the mirrored income entry")



if __name__ == "__main__":
    verify()
    verify_pending_debt()
    verify_receipts()
