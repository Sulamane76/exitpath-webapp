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
    # Header styling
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
        "Set product prices per segment. All months use real dates, starting June 2025.",
        "System"
    )
    return ws

def inputs_cell_address(row_idx, month_idx):
    col = DATA_START_COL + month_idx - 1
    return f"'Inputs'!${get_column_letter(col)}${row_idx}"

def map_inputs():
    """ Returns dict: key=Assumption, value=[row#, [per_month_cell_addr...]] """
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

    # Bundles by count: Firms
    only_mf_f = [f"=({input_map['New Firms'][1][m]})*({input_map['Only MF (Firm)'][1][m]})" for m in range(MONTHS)]
    mf_cf_f   = [f"=({input_map['New Firms'][1][m]})*({input_map['MF+CF (Firm)'][1][m]})" for m in range(MONTHS)]
    mf_cf_cr_f= [f"=({input_map['New Firms'][1][m]})*({input_map['MF+CF+CR (Firm)'][1][m]})" for m in range(MONTHS)]
    suite_f   = [f"=({input_map['New Firms'][1][m]})*({input_map['Suite (Firm)'][1][m]})" for m in range(MONTHS)]
    # Bundles by count: Investors
    only_mf_i = [f"=({input_map['New Investors'][1][m]})*({input_map['Only MF (Inv)'][1][m]})" for m in range(MONTHS)]
    mf_cf_i   = [f"=({input_map['New Investors'][1][m]})*({input_map['MF+CF (Inv)'][1][m]})" for m in range(MONTHS)]
    mf_cf_cr_i= [f"=({input_map['New Investors'][1][m]})*({input_map['MF+CF+CR (Inv)'][1][m]})" for m in range(MONTHS)]

    # Row out counts
    labels_counts = [
        ("Firms: Only MF (Count)", only_mf_f),
        ("Firms: MF+CF", mf_cf_f),
        ("Firms: MF+CF+CR", mf_cf_cr_f),
        ("Firms: Suite (All 4)", suite_f),
        ("Investors: Only MF (Count)", only_mf_i),
        ("Investors: MF+CF", mf_cf_i),
        ("Investors: MF+CF+CR", mf_cf_cr_i),
    ]
    rowmap = {}
    for label, arr in labels_counts:
        ws.cell(row=row, column=1, value=label)
        for m, formula in enumerate(arr, 2):
            ws.cell(row=row, column=m, value=formula)
        rowmap[label] = row
        row += 1

    # Units by product (FIRM)
    ws.cell(row=row, column=1, value="MF Units (Firm)")
    for m in range(MONTHS):
        fcol = get_column_letter(m+2)
        ws.cell(row=row, column=m+2, value=f"={fcol}{rowmap['Firms: Only MF (Count)']}+{fcol}{rowmap['Firms: MF+CF']}+{fcol}{rowmap['Firms: MF+CF+CR']}+{fcol}{rowmap['Firms: Suite (All 4)']}")
    row_mf_firm = row; row += 1

    ws.cell(row=row, column=1, value="CF Units (Firm)")
    for m in range(MONTHS):
        fcol = get_column_letter(m+2)
        ws.cell(row=row, column=m+2, value=f"={fcol}{rowmap['Firms: MF+CF']}+{fcol}{rowmap['Firms: MF+CF+CR']}+{fcol}{rowmap['Firms: Suite (All 4)']}")
    row_cf_firm = row; row += 1

    ws.cell(row=row, column=1, value="CR Units (Firm)")
    for m in range(MONTHS):
        fcol = get_column_letter(m+2)
        ws.cell(row=row, column=m+2, value=f"={fcol}{rowmap['Firms: MF+CF+CR']}+{fcol}{rowmap['Firms: Suite (All 4)']}")
    row_cr_firm = row; row += 1

    ws.cell(row=row, column=1, value="CG Units (Firm only)")
    for m in range(MONTHS):
        fcol = get_column_letter(m+2)
        ws.cell(row=row, column=m+2, value=f"={fcol}{rowmap['Firms: Suite (All 4)']}")
    row_cg_firm = row; row += 1

    # Units by product (INVESTOR)
    ws.cell(row=row, column=1, value="MF Units (Investor)")
    for m in range(MONTHS):
        fcol = get_column_letter(m+2)
        ws.cell(row=row, column=m+2, value=f"={fcol}{rowmap['Investors: Only MF (Count)']}+{fcol}{rowmap['Investors: MF+CF']}+{fcol}{rowmap['Investors: MF+CF+CR']}")
    row_mf_inv = row; row += 1

    ws.cell(row=row, column=1, value="CF Units (Investor)")
    for m in range(MONTHS):
        fcol = get_column_letter(m+2)
        ws.cell(row=row, column=m+2, value=f"={fcol}{rowmap['Investors: MF+CF']}+{fcol}{rowmap['Investors: MF+CF+CR']}")
    row_cf_inv = row; row += 1

    ws.cell(row=row, column=1, value="CR Units (Investor)")
    for m in range(MONTHS):
        fcol = get_column_letter(m+2)
        ws.cell(row=row, column=m+2, value=f"={fcol}{rowmap['Investors: MF+CF+CR']}")
    row_cr_inv = row; row += 1

    # Per-Product Revenue, dynamic price
    ws.cell(row=row, column=1, value="MF Revenue (Firm)")
    for m in range(MONTHS):
        ws.cell(row=row, column=m+2, value=f"={get_column_letter(m+2)}{row_mf_firm}*{input_map['Firm Market Fit'][1][m]}")
    row += 1

    ws.cell(row=row, column=1, value="CF Revenue (Firm)")
    for m in range(MONTHS):
        ws.cell(row=row, column=m+2, value=f"={get_column_letter(m+2)}{row_cf_firm}*{input_map['Firm Company Fit'][1][m]}")
    row += 1

    ws.cell(row=row, column=1, value="CR Revenue (Firm)")
    for m in range(MONTHS):
        ws.cell(row=row, column=m+2, value=f"={get_column_letter(m+2)}{row_cr_firm}*{input_map['Firm Company Ready'][1][m]}")
    row += 1

    ws.cell(row=row, column=1, value="CG Revenue (Firm)")
    for m in range(MONTHS):
        ws.cell(row=row, column=m+2, value=f"={get_column_letter(m+2)}{row_cg_firm}*{input_map['Firm Company Go'][1][m]}")
    row += 1

    ws.cell(row=row, column=1, value="MF Revenue (Investor)")
    for m in range(MONTHS):
        ws.cell(row=row, column=m+2, value=f"={get_column_letter(m+2)}{row_mf_inv}*{input_map['Inv Market Fit'][1][m]}")
    row += 1

    ws.cell(row=row, column=1, value="CF Revenue (Investor)")
    for m in range(MONTHS):
        ws.cell(row=row, column=m+2, value=f"={get_column_letter(m+2)}{row_cf_inv}*{input_map['Inv Company Fit'][1][m]}")
    row += 1

    ws.cell(row=row, column=1, value="CR Revenue (Investor)")
    for m in range(MONTHS):
        ws.cell(row=row, column=m+2, value=f"={get_column_letter(m+2)}{row_cr_inv}*{input_map['Inv Company Ready'][1][m]}")
    row += 1

    ws.cell(row=row, column=1, value="Total Product Revenue")
    for m in range(MONTHS):
        ws.cell(
            row=row, column=m+2,
            value=f"=SUM({get_column_letter(m+2)}{row-7}:{get_column_letter(m+2)}{row-1})"
        )
    ws.freeze_panes = f"B2"

def main():
    wb = Workbook()
    wb.remove(wb.active)

    # 1. Inputs
    create_inputs_sheet(wb)
    input_map = map_inputs()

    # 2. Revenue Build by bundle, segment, product
    fill_revenue_sheet(wb, input_map)

    wb.save("ExitPath_Product_MultiSegment.xlsx")
    print("Saved: ExitPath_Product_MultiSegment.xlsx (starting Jun 2025 with all product/segment pricing logic)")

if __name__ == "__main__":
    main()
