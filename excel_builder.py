import io
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

def build_excel(journals_data: dict) -> bytes:
    wb = Workbook()
    ws = wb.active
    date = journals_data.get("date", "")
    ws.title = f"قيود {date}"
    ws.sheet_view.rightToLeft = True

    HEADER_FILL = PatternFill("solid", fgColor="1A1F35")
    SALES_FILL  = PatternFill("solid", fgColor="E8F5E9")
    EXP_FILL    = PatternFill("solid", fgColor="FFF3E0")
    BANK_FILL   = PatternFill("solid", fgColor="E3F2FD")
    TOTAL_FILL  = PatternFill("solid", fgColor="F5F5F5")
    thin = Side(style="thin", color="CCCCCC")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    headers    = ["التاريخ","رقم القيد","البيان","الفرع/المسئول","رقم الحساب","اسم الحساب","مدين","دائن","ملاحظة"]
    col_widths = [12, 10, 35, 16, 14, 35, 14, 14, 25]

    for col, (h, w) in enumerate(zip(headers, col_widths), 1):
        cell = ws.cell(row=1, column=col, value=h)
        cell.fill = HEADER_FILL
        cell.font = Font(color="FFFFFF", bold=True, size=11)
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border
        ws.column_dimensions[get_column_letter(col)].width = w
    ws.row_dimensions[1].height = 24
    ws.freeze_panes = "A2"

    row = 2
    type_fills = {"مبيعات": SALES_FILL, "مصروفات": EXP_FILL, "بنك": BANK_FILL}

    for journal in journals_data.get("journals", []):
        fill = type_fills.get(journal.get("type", ""), TOTAL_FILL)
        lines = journal.get("lines", [])

        for i, line in enumerate(lines):
            is_first = i == 0
            vals = [
                date if is_first else "",
                journal.get("entry_num","") if is_first else "",
                journal.get("description","") if is_first else "",
                journal.get("branch_or_custodian","") if is_first else "",
                line["account_num"],
                line["account_name"],
                line["amount"] if line["type"] == "debit"  else "",
                line["amount"] if line["type"] == "credit" else "",
                (journal.get("note","") + (" ⚠" if journal.get("confidence") == "low" else "")) if is_first else ""
            ]
            for col, val in enumerate(vals, 1):
                cell = ws.cell(row=row, column=col, value=val)
                cell.fill = fill
                cell.alignment = Alignment(horizontal="right", vertical="center")
                cell.border = border
                if col == 7 and val != "":
                    cell.font = Font(color="1B5E20", bold=True)
                elif col == 8 and val != "":
                    cell.font = Font(color="BF360C", bold=True)
            row += 1

        # صف مجموع القيد
        total = journal.get("gross_amount", 0)
        for col, val in enumerate(["","","المجموع","","","",total,total,""], 1):
            cell = ws.cell(row=row, column=col, value=val)
            cell.fill = TOTAL_FILL
            cell.font = Font(bold=True, color="555555", size=10)
            cell.alignment = Alignment(horizontal="center")
            cell.border = border
        row += 2

    # الإجمالي الكلي
    all_d = sum(l["amount"] for j in journals_data.get("journals",[]) for l in j["lines"] if l["type"]=="debit")
    all_c = sum(l["amount"] for j in journals_data.get("journals",[]) for l in j["lines"] if l["type"]=="credit")
    for col, val in enumerate(["","","الإجمالي الكلي","","","",all_d,all_c,""], 1):
        cell = ws.cell(row=row, column=col, value=val)
        cell.fill = PatternFill("solid", fgColor="1A1F35")
        cell.font = Font(color="FFFFFF", bold=True)
        cell.alignment = Alignment(horizontal="center")

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.read()
