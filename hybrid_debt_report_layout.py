"""Read-only presentation of the current ledger debt report (Excel and preview)."""
from datetime import datetime
from decimal import Decimal
from pathlib import Path

NAVY = "17354A"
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
    from openpyxl.worksheet.pagebreak import Break
    from openpyxl.worksheet.page import PageMargins
    from openpyxl.drawing.image import Image
    from openpyxl.utils import get_column_letter

    heights = {"customer": 23, "header": 19, "normal": 16, "subtotal": 19,
               "balance": 22, "warning": 19, "note": 16, "gap": 8,
               "title": 34, "subtitle": 19, "summary": 23, "summary2": 22}
    fills = {"customer": NAVY, "header": HEADER, "subtotal": HEADER, "balance": GREEN,
             "warning": AMBER, "summary": GREEN, "summary2": PALE}
    wb = Workbook()
    wb.remove(wb.active)
    wb._hoytas_debt_report = True
    all_records = [r for records in groups.values() for r in records]
    for group, records in [("Genel Özet", all_records), *groups.items()]:
        sheet = wb.create_sheet(group)
        sheet.sheet_view.showGridLines = False
        # A4 fixed-width print area; explicit row breaks rather than a fit-to-page
        # setting that can ignore manual page breaks in desktop Excel.
        for i, width in enumerate((38, 12, 22, 22), 1):
            sheet.column_dimensions[get_column_letter(i)].width = width
        sheet.page_setup.paperSize = sheet.PAPERSIZE_A4
        sheet.page_setup.orientation = sheet.ORIENTATION_PORTRAIT
        sheet.sheet_properties.pageSetUpPr.fitToPage = False
        sheet.sheet_properties.pageSetUpPr.autoPageBreaks = False
        sheet.page_setup.scale = 100
        sheet.page_setup.fitToWidth = 1
        sheet.page_setup.fitToHeight = 0
        sheet.page_margins = PageMargins(left=.27, right=.27, top=.32, bottom=.35,
                                        header=.12, footer=.15)
        sheet.print_options.horizontalCentered = True
        sheet.print_title_rows = "1:3"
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
                color = WHITE if style == "customer" else ("174D30" if style in ("balance","summary") else
                            "925C10" if style == "warning" else NAVY)
                cell.font = Font(name="Calibri", size=15 if style == "title" else 11 if style in ("customer","balance","summary") else 10,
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
            logo.width, logo.height = 42, 34
            sheet.add_image(logo,"A1")
            sheet["A1"].alignment=Alignment(vertical="center",horizontal="left",indent=6)
        add("subtitle",(f"Güncel kayıtlar: {datetime.now():%d.%m.%Y %H:%M}   •   Beton cinsi ve birim fiyata göre",None,None,None))
        add("subtitle",("Bilgi satırları borçtan ikinci kez düşülmez. Fiyatı girilmemiş satışlar ayrıca gösterilir.",None,None,None))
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
            sheet.print_area=f"A1:D{sheet.max_row}"
            continue
        # Conservative 760pt body height includes repeated 72pt header.
        repeat = heights["title"]+2*heights["subtitle"]
        used = repeat+heights["summary"]+heights["summary2"]
        budget = 760
        def break_page():
            nonlocal used
            sheet.row_breaks.append(Break(id=sheet.max_row))
            used = repeat
        for record in records:
            block=list(debt_display_block(record))
            # Height for long trade names is increased; all row heights feed the print budget.
            def row_height(style, row):
                return max(heights[style], 34 if style=="customer" and len(str(row[0]))>60
                           else 29 if style=="normal" and len(str(row[0]))>42 else 0)
            block_height=sum(row_height(style,row) for style,row in block)+heights["gap"]
            if used+block_height>budget and used>repeat and sheet.max_row>5:
                break_page()
            if used+block_height<=budget:
                for style, row in block:
                    used+=add(style,row,height=row_height(style,row))
            else:
                # An unusually long customer may span pages, but reprint its
                # own name and the table headings on each continuation page.
                for index,(style,row) in enumerate(block):
                    height=row_height(style,row)
                    if index>=2 and used+height>budget:
                        break_page()
                        continued=(str(record[1])+" (devam)",None,None,None)
                        used+=add("customer",continued,height=row_height("customer",continued))
                        used+=add("header",HEADERS)
                    used+=add(style,row,height=height)
            if used+heights["gap"]<=budget:
                used+=add("gap",(None,None,None,None))
        if not records:
            add("subtitle",("Bu grupta açık borç veya fiyat bekleyen beton yok.",None,None,None))
        sheet.print_area=f"A1:D{sheet.max_row}"
    return wb
