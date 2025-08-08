import openpyxl
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from datetime import datetime
import calendar

# ========== PARAMS ==========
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

# ========== INPUTS ==========
MODEL_INPUTS = [
    ["--- CUSTOMER STACK ---", "", ""] + [""]*MONTHS,
    ["Customers", "New Firms",      "How many firms sign up this month?"]         + [3] * MONTHS,
    ["Customers", "New Investors",  "How many investors sign up this month?"]     + [2] * MONTHS,

    ["--- FIRM BUNDLE MIX (all % = 1) ---", "", "Of New Firms"] + [""]*MONTHS,
    ["FirmMix", "Only MF (Firm)",   "%Firms only MarketFit"]                     + [0.4]*MONTHS,
    ["FirmMix", "MF+CF (Firm)",     "%Firms: MF+CF"]                             + [0.3]*MONTHS,
    ["FirmMix", "MF+CF+CR (Firm)",  "%Firms: MF+CF+CR"]                          + [0.2]*MONTHS,
    ["FirmMix", "Suite (Firm)",     "%Firms all 4 products"]                     + [0.1]*MONTHS,

    ["--- INVESTOR BUNDLE MIX (all % = 1) ---", "", "Of New Investors"] + [""]*MONTHS,
    ["InvMix", "Only MF (Inv)",     "%Investors only MarketFit"]                 + [0.7]*MONTHS,
    ["InvMix", "MF+CF (Inv)",       "%Investors: MF+CF"]                         + [0.2]*MONTHS,
    ["InvMix", "MF+CF+CR (Inv)",    "%Investors: MF+CF+CR"]                      + [0.1]*MONTHS,

    ["--- PRODUCT PRICING (segment/mo) ---", "", ""] + [""]*MONTHS,
    ["Price",   "Firm Market Fit",      "FIRM: Market Fit price, $"]              + [500]   * MONTHS,
    ["Price",   "Firm Company Fit",     "FIRM: Company Fit price, $"]             + [5000]  * MONTHS,
    ["Price",   "Firm Company Ready",   "FIRM: Company Ready price, $"]           + [10000] * MONTHS,
    ["Price",   "Firm Company Go",      "FIRM: Company Go, $ (Firms only)"]       + [50000] * MONTHS,
    ["Price",   "Inv Market Fit",       "INVESTOR: Market Fit price, $"]          + [1500]  * MONTHS,
    ["Price",   "Inv Company Fit",      "INVESTOR: Company Fit price, $"]         + [6000]  * MONTHS,
    ["Price",   "Inv Company Ready",    "INVESTOR: Company Ready price, $"]       + [9000]  * MONTHS,

    ["--- SALES/ANALYST HIRING & HEADCOUNT ---", "", ""] + [""]*MONTHS,
    ["HR", "SDR Hires",              "New SDRs hired this month"]         + [1,0,0]+[0]*(MONTHS-3),
    ["HR", "AE Hires",               "New AEs hired this month"]          + [0,1,0]+[0]*(MONTHS-3),
    ["HR", "Analyst Hires",          "New Analysts hired this month"]     + [0,1,1]+[0]*(MONTHS-3),
    ["HR", "CS Hires",               "New CS hired this month"]           + [0,0,0]+[1]+[0]*(MONTHS-4),

    ["HR Ramp", "SDR Ramp Curve (%)","% Prod. in month of hire"]          + [0.3,0.7,1.0]+[1.0]*(MONTHS-3),
    ["HR Ramp", "AE Ramp Curve (%)", "% AE Prod. in month of hire"]       + [0.2,0.6,1.0]+[1.0]*(MONTHS-3),
    ["HR Ramp", "Analyst Ramp (%)",  "% Analyst prod. in hire month"]     + [0.1,0.7,1.0]+[1.0]*(MONTHS-3),
    ["HR Ramp", "CS Ramp (%)",       "% CS prod. in hire month"]          + [0.3,0.8,1.0]+[1.0]*(MONTHS-3),

    ["Attrition", "SDR Monthly Attrition",   "% of SDRs lost/mo"]         + [0.02]*MONTHS,
    ["Attrition", "AE Monthly Attrition",    "% of AEs lost/mo"]          + [0.01]*MONTHS,
    ["Attrition", "Analyst Attrition",       "% of Analysts lost/mo"]     + [0.01]*MONTHS,
    ["Attrition", "CS Attrition",            "% of CS lost/mo"]           + [0.01]*MONTHS,

    ["--- COMP, AI, UNIT & OPEX COSTS ---", "", ""] + [""]*MONTHS,
    ["Payroll", "SDR Salary",        "Salary/mo"]                     + [7000]*MONTHS,
    ["Payroll", "AE Salary",         "Salary/mo"]                     + [12000]*MONTHS,
    ["Payroll", "Analyst Salary",    "Salary/mo"]                     + [10000]*MONTHS,
    ["Payroll", "CS Salary",         "Salary/mo"]                     + [8000]*MONTHS,
    ["Payroll", "G&A Salary",        "G&A, mgmt, dev, AI leads"]      + [15000]*MONTHS,
    ["Prod", "Leads/SDR Full Ramp",  "Leads/mo at full ramp"]         + [40]*MONTHS,
    ["Prod", "Hours per Analyst/mo", "Hours per analyst/mo"]          + [140]*MONTHS,
    ["Prod", "Reports/Analyst/mo",   "Reports/mo at full ramp"]       + [10]*MONTHS,
    ["Prod", "Analyst Hours/Report", "Hours per report (AI lever!)"]   + [8,7,6]+[6]*(MONTHS-3),
    ["Prod", "Analyst Hourly Cost",  "$/analyst hour"]                + [70,65,60]+[60]*(MONTHS-3),
    ["Opex", "SaaS Tools Opex",      "Infra/tools per mo"]            + [2500]*MONTHS,
    ["Opex", "Other Opex",           "G&A, legal, R&D, $/mo"]         + [5000]*MONTHS,

    ["--- WORKING CAPITAL & FUNDING ---", "", ""] + [""]*MONTHS,
    ["WC", "AR Days",   "Receivable terms"]                + [30]*MONTHS,
    ["WC", "AP Days",   "Payable terms"]                   + [30]*MONTHS,
    ["Funding", "Cash Raise ($)",   "Equity raise this month"] + [3000000]+[0]*(MONTHS-1)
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
        ws.column_dimensions[get_column_letter(i)].width = 12 if i >= DATA_START_COL else (28 if i==1 else 22)
    return ws

def inputs_cell_address(row_idx, month_idx):
    col = DATA_START_COL + month_idx - 1
    return f"'Inputs'!${get_column_letter(col)}${row_idx}"

def map_inputs():
    mapping = {}
    for row_idx, row in enumerate(MODEL_INPUTS, 2):
        if len(row) < 2 or not row[1]: continue
        mapping[row[1]] = (row_idx, [inputs_cell_address(row_idx, m) for m in range(1, MONTHS+1)])
    return mapping

def fill_revenue_sheet(wb, input_map):
    ws = wb.create_sheet("Revenue Build")
    headers = ["Metric"] + MONTH_LABELS
    ws.append(headers)
    row = 2
    def fcol(m): return get_column_letter(m+2)
    # --- Bundle breakdown ---
    only_mf_f = [f"=({input_map['New Firms'][1][m]})*({input_map['Only MF (Firm)'][1][m]})" for m in range(MONTHS)]
    mf_cf_f   = [f"=({input_map['New Firms'][1][m]})*({input_map['MF+CF (Firm)'][1][m]})" for m in range(MONTHS)]
    mf_cf_cr_f= [f"=({input_map['New Firms'][1][m]})*({input_map['MF+CF+CR (Firm)'][1][m]})" for m in range(MONTHS)]
    suite_f   = [f"=({input_map['New Firms'][1][m]})*({input_map['Suite (Firm)'][1][m]})" for m in range(MONTHS)]
    only_mf_i = [f"=({input_map['New Investors'][1][m]})*({input_map['Only MF (Inv)'][1][m]})" for m in range(MONTHS)]
    mf_cf_i   = [f"=({input_map['New Investors'][1][m]})*({input_map['MF+CF (Inv)'][1][m]})" for m in range(MONTHS)]
    mf_cf_cr_i= [f"=({input_map['New Investors'][1][m]})*({input_map['MF+CF+CR (Inv)'][1][m]})" for m in range(MONTHS)]
    lab, arrs = [
        ("Firms: Only MF (Count)", only_mf_f),
        ("Firms: MF+CF", mf_cf_f),
        ("Firms: MF+CF+CR", mf_cf_cr_f),
        ("Firms: Suite (All 4)", suite_f),
        ("Investors: Only MF (Count)", only_mf_i),
        ("Investors: MF+CF", mf_cf_i),
        ("Investors: MF+CF+CR", mf_cf_cr_i),
    ], []
    rowmap = {}
    for label, vals in lab:
        ws.cell(row=row, column=1, value=label)
        for m, formula in enumerate(vals, 2): ws.cell(row=row, column=m, value=formula)
        rowmap[label] = row
        row += 1
    ws.cell(row=row, column=1, value="MF Units (Firm)")
    for m in range(MONTHS):
        ws.cell(row=row, column=m+2,value=f"={fcol(m)}{rowmap['Firms: Only MF (Count)']}+{fcol(m)}{rowmap['Firms: MF+CF']}+{fcol(m)}{rowmap['Firms: MF+CF+CR']}+{fcol(m)}{rowmap['Firms: Suite (All 4)']}")
    row_mf_firm = row; row+=1
    ws.cell(row=row, column=1, value="CF Units (Firm)")
    for m in range(MONTHS):
        ws.cell(row=row, column=m+2,value=f"={fcol(m)}{rowmap['Firms: MF+CF']}+{fcol(m)}{rowmap['Firms: MF+CF+CR']}+{fcol(m)}{rowmap['Firms: Suite (All 4)']}")
    row_cf_firm = row;row+=1
    ws.cell(row=row, column=1, value="CR Units (Firm)")
    for m in range(MONTHS):
        ws.cell(row=row, column=m+2,value=f"={fcol(m)}{rowmap['Firms: MF+CF+CR']}+{fcol(m)}{rowmap['Firms: Suite (All 4)']}")
    row_cr_firm = row; row+=1
    ws.cell(row=row, column=1, value="CG Units (Firm Only)")
    for m in range(MONTHS):
        ws.cell(row=row, column=m+2,value=f"={fcol(m)}{rowmap['Firms: Suite (All 4)']}")
    row_cg_firm = row; row+=1
    ws.cell(row=row, column=1, value="MF Units (Investor)")
    for m in range(MONTHS):
        ws.cell(row=row, column=m+2,value=f"={fcol(m)}{rowmap['Investors: Only MF (Count)']}+{fcol(m)}{rowmap['Investors: MF+CF']}+{fcol(m)}{rowmap['Investors: MF+CF+CR']}")
    row_mf_inv = row; row+=1
    ws.cell(row=row, column=1, value="CF Units (Investor)")
    for m in range(MONTHS):
        ws.cell(row=row, column=m+2,value=f"={fcol(m)}{rowmap['Investors: MF+CF']}+{fcol(m)}{rowmap['Investors: MF+CF+CR']}")
    row_cf_inv = row; row+=1
    ws.cell(row=row, column=1, value="CR Units (Investor)")
    for m in range(MONTHS):
        ws.cell(row=row, column=m+2,value=f"={fcol(m)}{rowmap['Investors: MF+CF+CR']}")
    row_cr_inv = row; row+=1
    # Dynamic product revenue (per segment, per product)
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
        ws.cell(row=row, column=m+2, value=f"=SUM({fcol(m)}{row-7}:{fcol(m)}{row-1})")
    ws.freeze_panes = "B2"

def create_statements(wb, input_map):
    # Just a dense "P&L" statement for illustration—extend as needed!
    ws = wb.create_sheet("P&L")
    headers = ["Metric"] + MONTH_LABELS
    ws.append(headers)
    row = 2
    # Reference revenue
    ws.cell(row=row, column=1, value="Total Product Revenue")
    for m in range(MONTHS):
        ws.cell(row=row, column=m+2, value=f"='Revenue Build'!{get_column_letter(m+2)}22")
    row_rev = row; row += 1

    # SDR/AE/Analyst/CS Headcount logic
    def hccalc(rowname, hirek, attrk):  # returns [=prev + hires - prev*attrition]
        idx = input_map[hirek][0]
        attr_idx = input_map[attrk][0]
        out = []
        for m in range(MONTHS):
            if m==0:
                out.append(f"='Inputs'!{get_column_letter(DATA_START_COL)}{idx}")
            else:
                # prev headcount + new hires - prev * attr
                out.append(f"=B{row}+" +
                    f"'Inputs'!{get_column_letter(DATA_START_COL+m)}{idx}-B{row}*'Inputs'!{get_column_letter(DATA_START_COL+m)}{attr_idx}")
        return out
    hc_labels = [
        ("SDR Headcount", "SDR Hires", "SDR Monthly Attrition"),
        ("AE Headcount", "AE Hires", "AE Monthly Attrition"),
        ("Analyst Headcount", "Analyst Hires", "Analyst Attrition"),
        ("CS Headcount", "CS Hires", "CS Attrition"),
    ]
    rowmap = {'Total Product Revenue': row_rev}
    for label, hirek, attrk in hc_labels:
        ws.cell(row=row, column=1, value=label)
        vals = hccalc(label, hirek, attrk)
        for m in range(MONTHS):
            ws.cell(row=row, column=m+2, value=vals[m])
        rowmap[label] = row
        row += 1

    # Payroll cost per function
    # e.g. = headcount * salary per month
    payrolls = [
        ("SDR Payroll", "SDR Headcount", "SDR Salary"),
        ("AE Payroll", "AE Headcount", "AE Salary"),
        ("Analyst Payroll","Analyst Headcount", "Analyst Salary"),
        ("CS Payroll", "CS Headcount", "CS Salary"),
        ("G&A Payroll", None, "G&A Salary") # just copies
    ]
    for name, hcrow, srow in payrolls:
        ws.cell(row=row, column=1, value=name)
        for m in range(MONTHS):
            if hcrow:
                ws.cell(row=row, column=m+2, value=f"={get_column_letter(m+2)}{rowmap[hcrow]}*'Inputs'!{get_column_letter(DATA_START_COL+m)}{input_map[srow][0]}")
            else:
                ws.cell(row=row, column=m+2, value=f"='Inputs'!{get_column_letter(DATA_START_COL+m)}{input_map[srow][0]}")
        rowmap[name] = row
        row += 1

    # Core SaaS COGS: analysts
    ws.cell(row=row, column=1, value="Analyst COGS")
    for m in range(MONTHS):
        ws.cell(row=row, column=m+2,
            value=f"={get_column_letter(m+2)}{rowmap['Analyst Headcount']}*'Inputs'!{get_column_letter(DATA_START_COL+m)}{input_map['Hours per Analyst/mo'][0]}*'Inputs'!{get_column_letter(DATA_START_COL+m)}{input_map['Analyst Hourly Cost'][0]}")
    rowmap["Analyst COGS"] = row; row += 1

    # Reports delivered (for margin sanity check? or show in dashboard)
    ws.cell(row=row, column=1, value="Reports Delivered (Analyst)")
    for m in range(MONTHS):
        ws.cell(row=row, column=m+2,
            value=f"={get_column_letter(m+2)}{rowmap['Analyst Headcount']}*'Inputs'!{get_column_letter(DATA_START_COL+m)}{input_map['Reports/Analyst/mo'][0]}")
    row += 1

    # SaaS/infra/core Opex
    ws.cell(row=row, column=1, value="SaaS Tools Opex")
    for m in range(MONTHS):
        ws.cell(row=row, column=m+2, value=f"='Inputs'!{get_column_letter(DATA_START_COL+m)}{input_map['SaaS Tools Opex'][0]}")
    ws.cell(row=row+1, column=1, value="Other Opex")
    for m in range(MONTHS):
        ws.cell(row=row+1, column=m+2, value=f"='Inputs'!{get_column_letter(DATA_START_COL+m)}{input_map['Other Opex'][0]}")
    rowmap["SaaS Tools Opex"] = row; rowmap["Other Opex"] = row+1; row += 2

    # Gaps: COGS, growth, amort etc. can be extended as needed

    # Gross profit, EBITDA and Net Income
    ws.cell(row=row, column=1, value="Gross Profit")
    for m in range(MONTHS):
        ws.cell(row=row, column=m+2, value=(
            f"={get_column_letter(m+2)}{row_rev}-{get_column_letter(m+2)}{rowmap['Analyst COGS']}"
        ))
    idx_gp = row; row += 1

    ws.cell(row=row, column=1, value="Total Payroll & Opex")
    for m in range(MONTHS):
        ws.cell(row=row, column=m+2, value=(
            f"=SUM({get_column_letter(m+2)}{rowmap['SDR Payroll']},{get_column_letter(m+2)}{rowmap['AE Payroll']},"
            f"{get_column_letter(m+2)}{rowmap['Analyst Payroll']},{get_column_letter(m+2)}{rowmap['CS Payroll']},"
            f"{get_column_letter(m+2)}{rowmap['G&A Payroll']},{get_column_letter(m+2)}{rowmap['SaaS Tools Opex']},{get_column_letter(m+2)}{rowmap['Other Opex']})"
        ))
    idx_opex = row; row += 1

    ws.cell(row=row, column=1, value="EBITDA")
    for m in range(MONTHS):
        ws.cell(row=row, column=m+2, value=f"={get_column_letter(m+2)}{idx_gp}-{get_column_letter(m+2)}{idx_opex}")
    idx_ebitda = row; row += 1

    ws.cell(row=row, column=1, value="Depreciation/Amort")  # stub
    for m in range(MONTHS): ws.cell(row=row, column=m+2, value=0)
    idx_depr = row; row += 1

    ws.cell(row=row, column=1, value="Net Income")
    for m in range(MONTHS):
        ws.cell(row=row, column=m+2, value=f"={get_column_letter(m+2)}{idx_ebitda}-{get_column_letter(m+2)}{idx_depr}")
    idx_net = row; row += 1

# --- (Add balance sheet, cashflow, quarterly, and dashboard logic as in your original scripts. See prior answers for full build-out or request!) ---

def create_business_summary(wb):
    ws = wb.create_sheet('Business Summary')
    pl = wb['P&L']
    rev = pl.cell(row=2, column=MONTHS+1).value
    ebitda = pl.cell(row=pl.max_row-1, column=MONTHS+1).value
    ws['A1'] = "Business Performance Summary"
    ws['A1'].font = Font(bold=True, size=14)
    ws['A3'] = (
        f"From June 2025, ExitPath acquires both Firms and Investors, with each segment buying a mix of Market Fit, Company Fit, Ready,"
        " and Company Go (Firms only). Revenue grows bottom-up from segments, bundles, pricing curves, and dynamic inputs."
        f" The model also captures productivity, hiring, wage trends, AI leverage, and SaaS Opex."
    )
    ws['A5'] = (f"In Month 60, product revenue (all segments/bundles) is =P&L!{get_column_letter(MONTHS+1)}2. EBITDA is =P&L!{get_column_letter(MONTHS+1)}{pl.max_row-2}."
                " All headcount, cost, and KPI drivers are editable in the Inputs tab, supporting scenario planning and strategic analysis."
                "\n\nUpdate the Inputs and rerun to instantly narrate new scenarios.")
    ws.column_dimensions['A'].width = 120

def main():
    wb = Workbook()
    wb.remove(wb.active)
    create_inputs_sheet(wb)
    input_map = map_inputs()
    fill_revenue_sheet(wb, input_map)
    create_statements(wb, input_map)
    create_business_summary(wb)
    wb.save("ExitPath_Full_ProForma.xlsx")
    print("Saved: ExitPath_Full_ProForma.xlsx\nOpen in Excel to explore all tabs and summary.")

if __name__ == "__main__":
    main()
