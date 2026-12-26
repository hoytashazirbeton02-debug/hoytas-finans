"""Direct statement exports share financial rows; no writes or fake document codes."""
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch
from pypdf import PdfReader
from openpyxl import load_workbook
import hoytas as h

def verify():
    assert h.ISOLATED_PROFILE_DIR
    with h.connect() as db:
        cid=db.execute("INSERT INTO cari(tur,unvan,created_at) VALUES('Müşteri','Örnek İnşaat','2026-12-01')").lastrowid
        db.executemany("INSERT INTO hareket(tarih,cari_id,tur,kategori,aciklama,tutar,odeme_yontemi) VALUES(?,?,?,?,?,?,?)",[
            ('2026-12-02',cid,'Borç','Satış','Beton satışı',1000.15,'Vadeli'),
            ('2026-12-01',cid,'Alacak','Tahsilat','=1+1',200.10,'Banka'),
            ('2026-12-02',cid,'Gelir','Satış','İç muhasebe kaydı',200.10,'Banka')])
        before=db.execute("SELECT * FROM hareket ORDER BY id").fetchall()
        rows=h.statement_report_rows(db,cid)
        assert len(rows)==2 and rows[0][7]==-20010 and rows[-1][7]==80005
        assert rows[0][0]=='01.12.2026' and rows[0][3]=='—'
    out=Path(h.ISOLATED_PROFILE_DIR)
    pdf=out/'statement.pdf'
    h.HoytasApp.generate_pdf(SimpleNamespace(),"Cari Hesap Ekstresi",str(pdf),cid)
    reader=PdfReader(pdf)
    assert all(page.mediabox.width < page.mediabox.height for page in reader.pages)
    report=" ".join(" ".join(p.extract_text() for p in reader.pages).split())
    for label in h.STATEMENT_HEADINGS: assert label in report,label
    assert "800,05" in report and "BRN" not in report
    xlsx=out/'statement.xlsx'
    with patch.object(h.filedialog,"asksaveasfilename",return_value=str(xlsx)),patch.object(h.messagebox,"showinfo"),patch.object(h.messagebox,"showerror") as err:
        h.HoytasApp.export_single_cari_excel(SimpleNamespace(_report_filename=lambda *_:'statement.xlsx'),cid,'Örnek İnşaat')
        err.assert_not_called()
    wb=load_workbook(xlsx);ws=wb.active
    assert ws.title=="Cari Hesap Ekstresi" and ws['E6'].data_type=="s"
    assert [ws.cell(ws.max_row,i).value for i in (6,7,8)]==[1000.15,200.1,800.05]
    assert ws.page_setup.orientation=="portrait"
    assert ws.print_title_rows=="$1:$5" or ws.print_title_rows=="1:5"
    wb.close()
    # Print invokes the verified PDF preview (not the generic table or a new report prompt).
    app=SimpleNamespace(generate_pdf=lambda *args,**kwargs:h.HoytasApp.generate_pdf(None,*args,**kwargs),
                        _pdf_preview_action=lambda *_:False)
    with patch.object(h,"open_pdf_in_viewer",return_value="Adobe Acrobat / Reader") as viewer,patch.object(h.filedialog,"asksaveasfilename") as save:
        assert not h.HoytasApp._preview_then_save_pdf(app,"Cari Hesap Ekstresi",cari_id=cid,print_dialog=True)
        assert viewer.call_args.kwargs=={"print_dialog":True}
        save.assert_not_called()
    with h.connect() as db: assert db.execute("SELECT * FROM hareket ORDER BY id").fetchall()==before

if __name__=="__main__":
    verify()
