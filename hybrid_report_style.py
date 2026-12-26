"""Read-only report presentation for the existing HOYTAŞ export paths."""
from copy import copy
from math import ceil
import json
import re
from textwrap import wrap

def document_summary(value):
    try:
        info=json.loads(value or "{}")
    except (ValueError, TypeError):
        return "Belge bilgileri okunamadı"
    if not isinstance(info,dict): return ""
    edm=info.get("edm")
    if isinstance(edm,dict):
        return "EDM arşiv · ETTN: " + str(edm.get("ettn","")) + " · Orijinal PDF program arşivinde"
    items=[]
    for key,label in (("senaryo","Senaryo"),("tevkifat_kodu","Tevkifat"),("irsaliye","İrsaliye")):
        if info.get(key): items.append(label+": "+str(info[key]))
    return " · ".join(items)

def numeric_heading(value):
    label=str(value or "").casefold().replace("_"," ")
    return any(word in label for word in ("tutar","fiyat","ücret","ucret","bakiye","borç","borc","alacak","tahsil","ödenen","odenen","toplam","miktar","m³","m3","kdv","tevkifat","nakliye")) and not any(word in label for word in ("durum","türü","turu","kodu","not","açıklama","aciklama","tarih","yöntem","yontem"))

def report_sheet(sheet, header_row=1, *, summary=False):
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
    from openpyxl.worksheet.page import PageMargins
    sheet._hoytas_header_row=header_row
    sheet.sheet_view.showGridLines=False
    sheet.freeze_panes=f"A{header_row+1}"
    sheet.sheet_properties.pageSetUpPr.fitToPage=True
    sheet.sheet_properties.pageSetUpPr.autoPageBreaks=True
    sheet.page_setup.paperSize=sheet.PAPERSIZE_A4
    sheet.page_setup.orientation=sheet.ORIENTATION_PORTRAIT if summary else sheet.ORIENTATION_LANDSCAPE
    sheet.page_setup.fitToWidth=1
    sheet.page_setup.fitToHeight=1 if summary else 0
    sheet.page_margins=PageMargins(left=.3,right=.3,top=.35,bottom=.4,header=.12,footer=.15)
    sheet.print_options.horizontalCentered=True
    sheet.print_area=f"A1:{get_column_letter(sheet.max_column)}{sheet.max_row}"
    sheet.print_title_rows=f"1:{header_row}"
    sheet.oddFooter.left.text="HOYTAŞ Hazır Beton"
    sheet.oddFooter.right.text="Sayfa &P / &N"
    headings=[cell.value for cell in sheet[header_row]]
    thin=Side(style="hair",color="DCE4DD")
    if not summary:
        for cell in sheet[header_row]:
            if cell.__class__.__name__=="MergedCell": continue
            cell.font=Font(name="Calibri",size=11,bold=True,color="FFFFFF")
            cell.fill=PatternFill("solid",fgColor="174D30")
            cell.alignment=Alignment(horizontal="center",vertical="center",wrap_text=True)
        sheet.row_dimensions[header_row].height=max(31,sheet.row_dimensions[header_row].height or 0)
    last_total=None
    for row in sheet.iter_rows(min_row=header_row+1):
        total=any(re.match(r"^(GENEL TOPLAM|TOPLAM(?:\s|$)|LİSTELENEN İŞLEM TOPLAMI)",str(cell.value or ""),re.I) for cell in row)
        if total and row[0].row==sheet.max_row: last_total=row[0].row
        lines=1
        for cell in row:
            if cell.__class__.__name__=="MergedCell": continue
            value=cell.value
            numeric=isinstance(value,(int,float)) and not isinstance(value,bool)
            heading=headings[cell.column-1] if cell.column<=len(headings) else ""
            old=cell.font
            cell.font=Font(name="Calibri",size=10,bold=total or old.bold,color="174D30" if total else "172C22")
            if total: cell.fill=PatternFill("solid",fgColor="DDECE0")
            elif cell.fill.patternType is None and cell.row%2==0: cell.fill=PatternFill("solid",fgColor="F4F8F5")
            cell.border=Border(bottom=thin)
            cell.alignment=Alignment(horizontal="right" if numeric else "left",vertical="center",wrap_text=not numeric)
            if numeric and numeric_heading(heading) and cell.number_format=="General":
                cell.number_format="#,##0.00"
            if not numeric and value is not None:
                width=sheet.column_dimensions[cell.column_letter].width or 13
                chars=max(5,int(width*.78))
                lines=max(lines,sum(max(1,len(wrap(line,width=chars))) for line in str(value).splitlines()))
        sheet.row_dimensions[row[0].row].height=min(409,max(sheet.row_dimensions[row[0].row].height or 0,20,lines*15+5))
    if sheet.auto_filter.ref and last_total is not None:
        sheet.auto_filter.ref=f"A{header_row}:{get_column_letter(sheet.max_column)}{max(header_row,last_total-1)}"
