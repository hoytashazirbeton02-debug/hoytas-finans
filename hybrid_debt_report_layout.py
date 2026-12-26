"""Read-only presentation of the current ledger debt report (Excel and preview)."""
from datetime import datetime
from decimal import Decimal
from pathlib import Path

NAVY = "17354A"
DARK_TEXT = "111111"
HEADER = "EAF0F3"
GREEN = "E3F1E7"
AMBER = "FFF1DA"
PALE = "F5F8FA"
WHITE = "FFFFFF"
HEADERS = ("Beton cinsi / İşlem", "m³", "Birim fiyat (TL)", "Tutar (TL)")


def report_pending_quantity(records):
    return sum((Decimal(str(row[1] or 0)) for record in records for row in record[4]
                if row[0] == "Fiyat bekleyen beton"), Decimal(0))


def debt_display_block(record):
    """Return (style, row) pairs without changing any ledger values."""
    _, name, remaining, _, source = record
    pending = any(label == "Fiyat bekleyen beton" and qty for label, qty, _, _ in source)
    yield "customer", (name, None, None, None)
    yield "header", HEADERS
    for label, qty, price, amount in source[1:]:
        style = "normal"
        if label == "Toplam beton":
            label, style = "Toplam m³", "subtotal"
        elif label == "Fiyat bekleyen beton":
            style = "warning"
        elif label == "Mikser nakliye":
            label = "Mikser nakliye ücreti"
        elif label == "Toplam borç":
            style = "subtotal"
        elif label == "Alınan ödeme / mahsup":
            label = "Kayda alınan ödeme / mahsup"
        elif label == "Tahsil edilen (nakit/banka/tahsil çek)":
            if not amount:
                continue
            label = "Bilgi: Tahsil edilen"
        elif label == "Tahsilatı bekleyen çek":
            if not amount:
                continue
            label, style = "Bilgi: Tahsili bekleyen çek", "warning"
        elif label == "Ciro edilmiş çek":
            label, style = "Bilgi: Ciro edilmiş çek", "warning"
        elif label == "Kalan borç":
            style = "balance"
            if pending:
                if not remaining:
                    label, amount, style = "Kalan borç", "Fiyat bekliyor", "warning"
                else:
                    label = "Kalan borç (kayıtlı tutar)"
        elif label == "Fazla Ödeme Bakiyesi":
            label, style = ("Fazla ödeme (fiyat öncesi)" if pending else "Fazla ödeme (borç değil)"), "warning"
        elif price == "Fiyat girilmemiş":
            style = "warning"
        yield style, (label, qty, price, amount)
    yield "note", ("Not:", None, None, None)


def build_debt_workbook(groups, logo_path):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.worksheet.page import PageMargins
    from openpyxl.drawing.image import Image
    from openpyxl.utils import get_column_letter

    heights = {"customer": 19, "header": 15, "normal": 15, "subtotal": 15,
               "balance": 15, "warning": 15, "note": 15, "gap": 6,
               "title": 27, "subtitle": 15, "summary": 15, "summary2": 15}
    fills = {"customer": HEADER, "header": HEADER, "subtotal": HEADER, "balance": GREEN,
             "warning": AMBER, "summary": GREEN, "summary2": PALE}
    wb = Workbook()
    wb.remove(wb.active)
    wb._hoytas_debt_report = True
    all_records = [r for records in groups.values() for r in records]
    for group, records in [("Genel Özet", all_records), *groups.items()]:
        sheet = wb.create_sheet(group)
        sheet.sheet_view.showGridLines = False
        # Match the compact 17 December report: landscape, one page wide,
        # unlimited pages tall. No forced page breaks or horizontal spill.
        for i, width in enumerate((48, 12, 22, 24), 1):
            sheet.column_dimensions[get_column_letter(i)].width = width
        sheet.page_setup.paperSize = sheet.PAPERSIZE_A4
        sheet.page_setup.orientation = sheet.ORIENTATION_LANDSCAPE
        sheet.sheet_properties.pageSetUpPr.fitToPage = True
        sheet.sheet_properties.pageSetUpPr.autoPageBreaks = True
        sheet.page_setup.fitToWidth = 1
        sheet.page_setup.fitToHeight = 0
        sheet.page_margins = PageMargins(left=.25, right=.25, top=.25, bottom=.25,
                                        header=0, footer=.1)
        sheet.print_options.horizontalCentered = True
        sheet.print_title_rows = "1:4"
        sheet.oddFooter.left.text = "HOYTAŞ Finans"
        sheet.oddFooter.right.text = "Sayfa &P / &N"
        sheet.freeze_panes = "A6"
        def add(style, values, *, height=None):
            sheet.append(values)
            r = sheet.max_row
            sheet.row_dimensions[r].height = height or heights[style]
            for cell in sheet[r]:
                if cell.data_type == "f":
                    cell.data_type = "s"
                color = DARK_TEXT if style in ("customer","balance","summary") else (
                            "925C10" if style == "warning" else NAVY)
                cell.font = Font(name="Calibri", size=16 if style == "title" else 10,
                                 color=color, bold=style in ("customer","header","title","subtotal","balance","summary","summary2"))
                if style in fills:
                    cell.fill = PatternFill("solid", fgColor=fills[style])
                cell.alignment = Alignment(horizontal="right" if cell.column > 1 else "left",
                                           vertical="center", wrap_text=True)
                if isinstance(cell.value,(int,float)):
                    cell.number_format = '#,##0.00' if cell.column >= 2 else 'General'
            if style in ("customer","title","subtitle"):
                sheet.merge_cells(start_row=r,start_column=1,end_row=r,end_column=4)
                if style == "customer":
                    sheet.cell(r,1).alignment=Alignment(horizontal="left",vertical="center",wrap_text=True,indent=1)
            if style == "note":
                sheet.merge_cells(start_row=r,start_column=2,end_row=r,end_column=4)
                sheet.cell(r,2).border=Border(bottom=Side(style="thin",color="CBD7DE"))
            return sheet.row_dimensions[r].height

        add("title",(f"HOYTAŞ  |  {group} - Borç Dökümü",None,None,None))
        if Path(logo_path).is_file():
            logo = Image(logo_path)
            logo.width, logo.height = 35, 32
            sheet.add_image(logo,"A1")
            sheet["A1"].alignment=Alignment(vertical="center",horizontal="left",indent=6)
        add("subtitle",(f"Güncel kayıtlar: {datetime.now():%d.%m.%Y %H:%M}   •   Beton cinsi ve birim fiyata göre",None,None,None))
        add("subtitle",("Fiyat bekleyen satışlar ayrı gösterilir. Bilgi satırları borçtan tekrar düşülmez.",None,None,None))
        total = sum((record[3] for record in records),Decimal(0))
        add("summary",(f"TOPLAM KALAN BORÇ · {len(records)} cari",None,None,sum(record[2] for record in records)/100))
        add("summary2",("Toplam beton (m³)",float(total),"Fiyat bekleyen (m³)",float(report_pending_quantity(records))))
        if group == "Genel Özet":
            add("header",("Cari grubu","Cari sayısı","Fiyat bekleyen m³","Kalan borç (TL)"))
            for name, block in groups.items():
                add("normal",(name,len(block),float(report_pending_quantity(block)),sum(r[2] for r in block)/100))
            add("summary",("GENEL TOPLAM",len(all_records),float(report_pending_quantity(all_records)),sum(r[2] for r in all_records)/100))
            # An index of every record makes the workbook's completeness easy to audit.
            add("header",("Cari ünvanı","", "Cari grubu","Kalan borç (TL)"))
            for name, block in groups.items():
                for record in block:
                    add("normal",(record[1],None,name,record[2]/100))
            # The full customer index stays on screen; do not print a duplicate list.
            sheet.print_area=f"A1:D{7+len(groups)}"
            continue
        # Compact customer blocks, as in the original report.
        for record in records:
            for style, row in debt_display_block(record):
                if style == "note":
                    continue  # one small separator replaces note + blank rows
                height = heights[style]
                if style == "customer" and len(str(row[0])) > 88:
                    height = 29
                elif style == "normal" and len(str(row[0])) > 52:
                    height = 27
                add(style,row,height=height)
            add("gap",(None,None,None,None))
        if not records:
            add("subtitle",("Bu grupta açık borç veya fiyat bekleyen beton yok.",None,None,None))
            if group == "Sınıflandırılacak" and len(groups) > 1:
                sheet.sheet_state = "hidden"  # avoid printing a redundant empty page
        sheet.print_area=f"A1:D{sheet.max_row}"
    # Open the actual report, not the index; Excel prints the active sheet by default.
    wb.active = next((wb.sheetnames.index(name) for name in groups if wb[name].sheet_state == 'visible'), 0)
    return wb
