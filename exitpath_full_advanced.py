import openpyxl
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from datetime import datetime
import calendar

# ========== Date and Label Params ==========
MONTHS = 60
QUARTERS = MONTHS // 3
START_DATE = datetime(2025, 6, 1)

def month_labels():
    out = []
    for i in range(MONTHS):
        year = START_DATE.year + (START_DATE.month - 1 + i) // 12
        month = (START_DATE.month - 1 + i) % 12 + 1
        out.append(f"{calendar.month_abbr[month]} {year}")
    return out

MONTH_LABELS = month_labels()

# ========== INPUT DEFINITION ==========
MODEL_INPUTS = [
    ["--- CUSTOMER VOLUMES ---", "", ""] + [""]*MONTHS,
    ["Customers", "New Firms",  "How many firms sign up this month?"] + [3] * MONTHS,
    ["Customers", "New Investors", "How many investors sign up this month?"] + [2] * MONTHS,

    ["--- FIRM BUNDLE MIX (all %'s sum to 1) ---", "", "Set each month for new Firms"] + [""]*MONTHS,
    ["FirmMix", "Only MF (Firm)",     "%New Firms: buy ONLY Market Fit"] + [0.40] * MONTHS,
    ["FirmMix", "MF+CF (Firm)",       "%New Firms: buy Market Fit + Company Fit"] + [0.30] * MONTHS,
    ["FirmMix", "MF+CF+CR (Firm)",    "%New Firms: buy 3 products"] + [0.20] * MONTHS,
    ["FirmMix", "Suite (Firm)",       "%New Firms: buy all 4 products"] + [0.10] * MONTHS,

    ["--- INVESTOR BUNDLE MIX (all %'s sum to 1) ---", "", "Set each month for new Investors"] + [""]*MONTHS,
    ["InvMix", "Only MF (Inv)",      "%New Investors: buy ONLY Market Fit"] + [0.70] * MONTHS,
    ["InvMix", "MF+CF (Inv)",        "%New Investors: buy Market Fit + Company Fit"] + [0.20] * MONTHS,
    ["InvMix", "MF+CF+CR (Inv)",     "%New Investors: buy 3 products"] + [0.10] * MONTHS,

    ["--- PRODUCT PRICING: by segment, by month ---", "", ""] + [""]*MONTHS,
    ["Price", "Firm Market Fit",     "FIRM: Market Fit product, $"]   + [500]   * MONTHS,
    ["Price", "Firm Company Fit",    "FIRM: Company Fit product, $"]  + [5000]  * MONTHS,
    ["Price", "Firm Company Ready",  "FIRM: Company Ready, $"]        + [10000] * MONTHS,
    ["Price", "Firm Company Go",     "FIRM: Company Go, $ (Firms only)"]  + [50000] * MONTHS,
    ["Price", "Inv Market Fit",      "INVESTOR: Market Fit, $"]       + [1500]  * MONTHS,
    ["Price", "Inv Company Fit",     "INVESTOR: Company Fit, $"]      + [6000]  * MONTHS,
    ["Price", "Inv Company Ready",   "INVESTOR: Company Ready, $"]    + [9000]  * MONTHS,
]

CATEGORY_COL = 1
ASSUMPTION_COL = 2
NOTES_COL = 3
DATA_START_COL = 4

def create_inputs_sheet(wb):
    ws = wb.create_sheet("Inputs")
    headers = ["Category", "Assumption", "Notes"] + MONTH_LABELS
    ws.append(headers)
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="305496")
        c.alignment = Alignment(wrap_text=True)
    for row_idx, row in enumerate(MODEL_INPUTS, 2):
        ws.append(row)
        if row[0].startswith("---"):
            for col in range(1, len(headers)+1):
                ws.cell(row=row_idx, column=col).fill = PatternFill("solid", fgColor="D9D9D9")
                ws.cell(row=row_idx, column=col).font = Font(bold=True, color="305496")
        else:
            ws.cell(row=row_idx, column=3).font = Font(italic=True, color="808080")
            for col in range(DATA_START_COL, DATA_START_COL+MONTHS):
                ws.cell(row=row_idx, column=col).font = Font(color="0445A7")
                ws.cell(row=row_idx, column=col).fill = PatternFill("solid", fgColor="C6EFCE")
    ws.freeze_panes = f"{get_column_letter(DATA_START_COL)}2"
    for i, label in enumerate(headers, 1):
        ws.column_dimensions[get_column_letter(i)].width = 11 if i >= DATA_START_COL else (26 if i==1 else 22)
    ws["A1"].comment = openpyxl.comments.Comment(
        "Forecast new Firms/Investors. Set bundle % of each segment (must sum to 1 per segment/month). "
        "Set product prices per segment. All months use calendar dates starting June 2025.",
        "System"
    )
    return ws

def inputs_cell_address(row_idx, month_idx):
    col = DATA_START_COL + month_idx - 1
    return f"'Inputs'!${get_column_letter(col)}${row_idx}"

def map_inputs():
    mapping = {}
    for row_idx, row in enumerate(MODEL_INPUTS, 2):
        if len(row) < 2 or not row[1]: continue
        mapping[row[1]] = (
            row_idx,
            [inputs_cell_address(row_idx, m) for m in range(1, MONTHS+1)]
        )
    return mapping

def fill_revenue_sheet(wb, input_map):
    ws = wb.create_sheet("Revenue Build")
    headers = ["Metric"] + MONTH_LABELS
    ws.append(headers)
    row = 2

    def fcol(m): return get_column_letter(m+2)

    # Bundles by count: Firms/Investors
    only_mf_f = [f"=({input_map['New Firms'][1][m]})*({input_map['Only MF (Firm)'][1][m]})" for m in range(MONTHS)]
    mf_cf_f   = [f"=({input_map['New Firms'][1][m]})*({input_map['MF+CF (Firm)'][1][m]})" for m in range(MONTHS)]
    mf_cf_cr_f= [f"=({input_map['New Firms'][1][m]})*({input_map['MF+CF+CR (Firm)'][1][m]})" for m in range(MONTHS)]
    suite_f   = [f"=({input_map['New Firms'][1][m]})*({input_map['Suite (Firm)'][1][m]})" for m in range(MONTHS)]

    only_mf_i = [f"=({input_map['New Investors'][1][m]})*({input_map['Only MF (Inv)'][1][m]})" for m in range(MONTHS)]
    mf_cf_i   = [f"=({input_map['New Investors'][1][m]})*({input_map['MF+CF (Inv)'][1][m]})" for m in range(MONTHS)]
    mf_cf_cr_i= [f"=({input_map['New Investors'][1][m]})*({input_map['MF+CF+CR (Inv)'][1][m]})" for m in range(MONTHS)]

    ws.cell(row=row, column=1, value="Firms: Only MF (Count)")
    for m in range(MONTHS): ws.cell(row=row, column=m+2, value=only_mf_f[m])
    row_mf = row; row += 1
    ws.cell(row=row, column=1, value="Firms: MF+CF");        [ws.cell(row=row, column=m+2, value=mf_cf_f[m]) for m in range(MONTHS)]
    row_mf_cf = row; row += 1
    ws.cell(row=row, column=1, value="Firms: MF+CF+CR");     [ws.cell(row=row, column=m+2, value=mf_cf_cr_f[m]) for m in range(MONTHS)]
    row_mf_cf_cr = row; row += 1
    ws.cell(row=row, column=1, value="Firms: Suite (All 4)"); [ws.cell(row=row, column=m+2, value=suite_f[m]) for m in range(MONTHS)]
    row_suite = row; row += 1

    ws.cell(row=row, column=1, value="Investors: Only MF (Count)"); [ws.cell(row=row, column=m+2, value=only_mf_i[m]) for m in range(MONTHS)]
    row_inv_mf = row; row += 1
    ws.cell(row=row, column=1, value="Investors: MF+CF");           [ws.cell(row=row, column=m+2, value=mf_cf_i[m]) for m in range(MONTHS)]
    row_inv_mf_cf = row; row += 1
    ws.cell(row=row, column=1, value="Investors: MF+CF+CR");        [ws.cell(row=row, column=m+2, value=mf_cf_cr_i[m]) for m in range(MONTHS)]
    row_inv_mf_cf_cr = row; row += 1

    # Product units per segment
    ws.cell(row=row, column=1, value="MF Units (Firm)")
    for m in range(MONTHS):
        ws.cell(row=row, column=m+2, value=f"={fcol(m)}{row_mf}+{fcol(m)}{row_mf_cf}+{fcol(m)}{row_mf_cf_cr}+{fcol(m)}{row_suite}")
    row_mf_firm = row; row += 1
    ws.cell(row=row, column=1, value="CF Units (Firm)")
    for m in range(MONTHS):
        ws.cell(row=row, column=m+2, value=f"={fcol(m)}{row_mf_cf}+{fcol(m)}{row_mf_cf_cr}+{fcol(m)}{row_suite}")
    row_cf_firm = row; row += 1
    ws.cell(row=row, column=1, value="CR Units (Firm)")
    for m in range(MONTHS):
        ws.cell(row=row, column=m+2, value=f"={fcol(m)}{row_mf_cf_cr}+{fcol(m)}{row_suite}")
    row_cr_firm = row; row += 1
    ws.cell(row=row, column=1, value="CG Units (Firm Only)"); [ws.cell(row=row, column=m+2, value=f"={fcol(m)}{row_suite}") for m in range(MONTHS)]
    row_cg_firm = row; row += 1
    ws.cell(row=row, column=1, value="MF Units (Investor)")
    for m in range(MONTHS):
        ws.cell(row=row, column=m+2, value=f"={fcol(m)}{row_inv_mf}+{fcol(m)}{row_inv_mf_cf}+{fcol(m)}{row_inv_mf_cf_cr}")
    row_mf_inv = row; row += 1
    ws.cell(row=row, column=1, value="CF Units (Investor)")
    for m in range(MONTHS):
        ws.cell(row=row, column=m+2, value=f"={fcol(m)}{row_inv_mf_cf}+{fcol(m)}{row_inv_mf_cf_cr}")
    row_cf_inv = row; row += 1
    ws.cell(row=row, column=1, value="CR Units (Investor)"); [ws.cell(row=row, column=m+2, value=f"={fcol(m)}{row_inv_mf_cf_cr}") for m in range(MONTHS)]
    row_cr_inv = row; row += 1

    # Dynamic revenue by product/segment
    names = [
        ("MF Revenue (Firm)", row_mf_firm, "Firm Market Fit"),
        ("CF Revenue (Firm)", row_cf_firm, "Firm Company Fit"),
        ("CR Revenue (Firm)", row_cr_firm, "Firm Company Ready"),
        ("CG Revenue (Firm)", row_cg_firm, "Firm Company Go"),
        ("MF Revenue (Investor)", row_mf_inv, "Inv Market Fit"),
        ("CF Revenue (Investor)", row_cf_inv, "Inv Company Fit"),
        ("CR Revenue (Investor)", row_cr_inv, "Inv Company Ready")
    ]
    for name, row_units, price_input in names:
        ws.cell(row=row, column=1, value=name)
        for m in range(MONTHS):
            ws.cell(row=row, column=m+2, value=f"={fcol(m)}{row_units}*{input_map[price_input][1][m]}")
        row += 1

    ws.cell(row=row, column=1, value="Total Product Revenue")
    for m in range(MONTHS):
        ws.cell(
            row=row, column=m+2,
            value=f"=SUM({fcol(m)}{row-7}:{fcol(m)}{row-1})"
        )
    ws.freeze_panes = "B2"

# ----------------- FINANCIAL STATEMENTS STUBS (add further modeling per your old script) --------------------------
def create_fin_statements(wb):
    for sheet in ["P&L", "Balance Sheet", "Cash Flow"]:
        ws = wb.create_sheet(sheet)
        headers = ["Metric"] + MONTH_LABELS
        ws.append(headers)
        for c in ws[1]:
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = PatternFill("solid", fgColor="373737")
        ws.freeze_panes = "B2"

    # For demo purposes, plug Total Product Revenue (from Revenue sheet) as Gross Revenue in P&L
    pl = wb['P&L']
    pl.append(["Gross Revenue"] + [f"='Revenue Build'!{get_column_letter(m+2)}22" for m in range(MONTHS)])
    # Add stubs for other metrics, as in your original script

def create_prose_summary(wb):
    ws = wb.create_sheet('Business Summary')
    # Read total customers, revenue, etc from Revenue Build
    rev_ws = wb['Revenue Build']
    # E.g., MF Firms in last month
    mf_firm = rev_ws.cell(row=10, column=MONTHS+1).value
    total_rev = rev_ws.cell(row=22, column=MONTHS+1).value
    ws['A1'] = "Business Performance Summary"
    ws['A1'].font = Font(bold=True, size=14)
    ws['A3'] = (f"Over 60 months (June 2025–May 2030), the company grows by acquiring "
        f"Firms and Investors who buy tailored combinations of Market Fit, Company Fit, Company Ready, and Company Go. "
        f"This dynamic segmentation strategy, with monthly bundle mix inputs and pricing, produced total product revenue "
        f"of =Revenue Build!{get_column_letter(MONTHS+1)}22 in the final month. "
        "Team members can edit all bundle and price assumptions in the Inputs tab for new real-time scenarios.")
    ws.column_dimensions['A'].width = 130

def main():
    wb = Workbook()
    wb.remove(wb.active)
    create_inputs_sheet(wb)
    input_map = map_inputs()
    fill_revenue_sheet(wb, input_map)
    create_fin_statements(wb)
    create_prose_summary(wb)
    wb.save("ExitPath_Full_Advanced.xlsx")
    print("Saved: ExitPath_Full_Advanced.xlsx (all tabs, narrative, linked revenue logic, June 2025 start)")

if __name__ == "__main__":
    main()
