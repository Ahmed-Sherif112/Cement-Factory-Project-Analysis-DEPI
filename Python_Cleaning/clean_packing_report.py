import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

INPUT  = '/mnt/user-data/uploads/Packing_Report__2025_financial.xlsx'
OUTPUT = '/mnt/user-data/outputs/Packing_Report_2025_Cleaned.xlsx'

MONTH_SHEETS = ['Jan ', 'Feb', 'March', 'April', 'May', 'June',
                'July', 'Aug', 'Sep', 'October', 'November', 'December']

CLEAN_NAMES = {
    'Jan ': 'January', 'Feb': 'February', 'March': 'March',
    'April': 'April', 'May': 'May', 'June': 'June',
    'July': 'July', 'Aug': 'August', 'Sep': 'September',
    'October': 'October', 'November': 'November', 'December': 'December'
}

COLS = ['DATE','Type 1','Type 2','Type 3','Type 4','Type 5',
        'Type 6','Type 7','Type 8','Type 9','Type 10','Total','Packed','Bulk']

TITLE_FILL   = PatternFill("solid", fgColor="2E75B6")
TITLE_FONT   = Font(name="Arial", bold=True, color="FFFFFF", size=12)
SUMMARY_FONT = Font(name="Arial", bold=True, color="1F4E79", size=10)
TOTAL_FONT   = Font(name="Arial", bold=True, color="1F4E79", size=10)
CENTER       = Alignment(horizontal="center", vertical="center")
LEFT         = Alignment(horizontal="left",   vertical="center")
RIGHT_ALIGN  = Alignment(horizontal="right",  vertical="center")
DATE_FMT     = 'DD-MMM-YYYY'
NUM_FMT      = '#,##0.00'
MONEY_FMT    = '#,##0'


def add_table(ws, start_row, end_row, num_cols, name, style="TableStyleMedium2"):
    ref = f"A{start_row}:{get_column_letter(num_cols)}{end_row}"
    tbl = Table(displayName=name, ref=ref)
    tbl.tableStyleInfo = TableStyleInfo(
        name=style, showFirstColumn=False, showLastColumn=False,
        showRowStripes=True, showColumnStripes=False)
    ws.add_table(tbl)


def write_monthly_sheet(ws, month_name, daily_df, summary_df):
    N = len(COLS)

    # Title
    ws.merge_cells(f"A1:{get_column_letter(N)}1")
    c = ws["A1"]
    c.value, c.font, c.fill, c.alignment = (
        f"2025 Packing Production Report – {month_name}",
        TITLE_FONT, TITLE_FILL, CENTER)
    ws.row_dimensions[1].height = 22

    # Headers (row 2) — written by table, just set values
    for ci, h in enumerate(COLS, 1):
        cell = ws.cell(row=2, column=ci, value=h)
        cell.alignment = CENTER

    # Daily data rows
    for ri, row in enumerate(daily_df.itertuples(index=False), start=3):
        for ci, val in enumerate(row, 1):
            cell = ws.cell(row=ri, column=ci, value=val)
            cell.font = Font(name="Arial", size=10)
            if ci == 1:
                cell.number_format = DATE_FMT
                cell.alignment = CENTER
            else:
                cell.number_format = NUM_FMT
                cell.alignment = RIGHT_ALIGN

    data_end = 2 + len(daily_df)
    add_table(ws, 2, data_end, N, f"tbl_{month_name}_Daily")

    # Separator
    sep = data_end + 1
    ws.row_dimensions[sep].height = 10

    # Summary section label
    lbl = sep + 1
    ws.merge_cells(f"A{lbl}:{get_column_letter(N)}{lbl}")
    c = ws[f"A{lbl}"]
    c.value = "Monthly Summary"
    c.font  = Font(name="Arial", bold=True, color="FFFFFF", size=10)
    c.fill  = PatternFill("solid", fgColor="1F4E79")
    c.alignment = CENTER
    ws.row_dimensions[lbl].height = 16

    # Summary table header row
    shdr = lbl + 1
    sum_headers = ['Metric'] + COLS[1:]
    for ci, h in enumerate(sum_headers, 1):
        cell = ws.cell(row=shdr, column=ci, value=h)
        cell.alignment = CENTER

    # Summary data rows
    labels = ['Total', 'Cost/Ton', 'Price/Ton', 'Net Profit']
    for si, (label, row) in enumerate(zip(labels, summary_df.itertuples(index=False))):
        r = shdr + 1 + si
        for ci, val in enumerate(row, 1):
            cell = ws.cell(row=r, column=ci, value=val)
            cell.font = TOTAL_FONT if si == 0 else SUMMARY_FONT
            cell.alignment = LEFT if ci == 1 else RIGHT_ALIGN
            if ci == 1:
                cell.value = label
            else:
                cell.number_format = MONEY_FMT

    sum_end = shdr + len(labels)
    add_table(ws, shdr, sum_end, N, f"tbl_{month_name}_Summary", "TableStyleLight9")

    # Column widths
    for i, w in enumerate([14]+[9]*10+[11,11,11], 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "B3"


def write_yearly_sheet(ws, yearly_df):
    N = len(yearly_df.columns)
    ws.merge_cells(f"A1:{get_column_letter(N)}1")
    c = ws["A1"]
    c.value, c.font, c.fill, c.alignment = (
        "2025 Yearly Packing Production Summary",
        TITLE_FONT, TITLE_FILL, CENTER)
    ws.row_dimensions[1].height = 22

    for ci, h in enumerate(yearly_df.columns, 1):
        ws.cell(row=2, column=ci, value=h).alignment = CENTER

    labels = ['Yearly Total', 'Cost/Ton', 'Price/Ton', 'Net Profit']
    for ri, (label, row) in enumerate(zip(labels, yearly_df.itertuples(index=False)), start=3):
        for ci, val in enumerate(row, 1):
            cell = ws.cell(row=ri, column=ci, value=val)
            cell.font = TOTAL_FONT if ri == 3 else SUMMARY_FONT
            cell.alignment = LEFT if ci == 1 else RIGHT_ALIGN
            if ci == 1:
                cell.value = label
            else:
                cell.number_format = MONEY_FMT

    add_table(ws, 2, 2 + len(yearly_df), N, "tbl_Yearly")
    for i, w in enumerate([14]+[13]*13, 1):
        ws.column_dimensions[get_column_letter(i)].width = w


# ── Build ──────────────────────────────────────────────────────────────────────
wb = Workbook()
wb.remove(wb.active)

for orig_name in MONTH_SHEETS:
    raw = pd.read_excel(INPUT, sheet_name=orig_name, header=None)

    daily = raw.iloc[8:39].copy()
    daily.columns = range(len(daily.columns))
    daily = daily[list(range(14))]
    daily.columns = COLS
    daily = daily.reset_index(drop=True)
    daily['DATE'] = pd.to_datetime(daily['DATE']).dt.date
    daily['DATE'] = pd.to_datetime(daily['DATE'])
    daily[COLS[1:]] = daily[COLS[1:]].apply(pd.to_numeric, errors='coerce').round(2).fillna(0)

    summary_rows = []
    for _, row in raw.iloc[39:43].iterrows():
        vals = list(row.iloc[:14])
        numeric = [0] + [pd.to_numeric(v, errors='coerce') or 0 for v in vals[1:]]
        summary_rows.append(numeric)
    summary_df = pd.DataFrame(summary_rows, columns=COLS)

    ws = wb.create_sheet(title=CLEAN_NAMES[orig_name])
    write_monthly_sheet(ws, CLEAN_NAMES[orig_name], daily, summary_df)

raw_y = pd.read_excel(INPUT, sheet_name='Yearly', header=None)
y_cols = ['Metric','Type 1','Type 2','Type 3','Type 4','Type 5',
          'Type 6','Type 7','Type 8','Type 9','Type 10','Total','Packed','Bulk']
y_rows = []
for ri in [9, 11, 12, 13]:
    vals = list(raw_y.iloc[ri, 2:16])
    nums = [pd.to_numeric(str(v), errors='coerce') or 0 for v in vals]
    while len(nums) < 14: nums.append(0)
    y_rows.append(nums)

yearly_df = pd.DataFrame(y_rows, columns=y_cols)
ws_y = wb.create_sheet(title='Yearly Summary')
write_yearly_sheet(ws_y, yearly_df)

wb.save(OUTPUT)
print("Done!")
