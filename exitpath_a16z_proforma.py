import openpyxl
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from datetime import datetime
import calendar

# Dates and utility setup
MONTHS = 60
START_DATE = datetime(2025, 6, 1)
def month_labels():
    return [f"{calendar.month_abbr[(START_DATE.month - 1 + m)%12 +1]} {START_DATE.year + ((START_DATE.month-1+m)//12)}" for m in range(MONTHS)]
MONTH_LABELS = month_labels()

# INPUTS (expanded; see previous answer for more headcount or cost input lines)
MODEL_INPUTS = [
    ["--- CUSTOMER STACK ---", "", ""] + [""]*MONTHS,
    ["Customers", "New Firms",       "Signups/mo"]                    + [2]*MONTHS,
    ["Customers", "New Investors",   "Signups/mo"]                    + [1]*MONTHS,
    ["--- FIRM PRODUCT MIX (%) ---", "", "Must sum 1"] + [""]*MONTHS,
    ["FirmMix", "Only MF (Firm)",      "Only MarketFit"]              + [0.4]*MONTHS,
    ["FirmMix", "MF+CF (Firm)",        "MF+CompanyFit"]               + [0.3]*MONTHS,
    ["FirmMix", "MF+CF+CR (Firm)",     "Add CompanyReady"]            + [0.2]*MONTHS,
    ["FirmMix", "Suite (Firm)",        "All products"]                + [0.1]*MONTHS,
    ["--- INVESTOR PRODUCT MIX (%) ---", "", "Must sum 1"] + [""]*MONTHS,
    ["InvMix", "Only MF (Inv)",        "Only MarketFit"]              + [0.7]*MONTHS,
    ["InvMix", "MF+CF (Inv)",          "MF+CompanyFit"]               + [0.2]*MONTHS,
    ["InvMix", "MF+CF+CR (Inv)",       "Plus CompanyReady"]           + [0.1]*MONTHS,
    ["--- PRODUCT PRICING, SEGMENT ---", "", ""] + [""]*MONTHS,
    ["Price", "Firm Market Fit",       "$/month"] + [500]*MONTHS,
    ["Price", "Firm Company Fit",      "$/month"] + [5000]*MONTHS,
    ["Price", "Firm Company Ready",    "$/month"] + [10000]*MONTHS,
    ["Price", "Firm Company Go",       "$/month"] + [50000]*MONTHS,
    ["Price", "Inv Market Fit",        "$/month"] + [1500]*MONTHS,
    ["Price", "Inv Company Fit",       "$/month"] + [6000]*MONTHS,
    ["Price", "Inv Company Ready",     "$/month"] + [9000]*MONTHS,
    # Churn, expansion, upgrade
    ["Churn", "Firm Churn (%)",        "Customer churn/mo"]           + [0.02]*MONTHS,
    ["Churn", "Investor Churn (%)",    "Cust churn/mo"]               + [0.03]*MONTHS,
    ["Expansion", "Firm Upgrade (%)",   "% MF grad per mo"]           + [0.15]*MONTHS,
    ["Expansion", "Inv Upgrade (%)",    "% MF grad per mo"]           + [0.1]*MONTHS,
    # Headcount, Payroll, Ramp
    ["--- HIRING/PEOPLE/RAMP ---", "", ""] + [""]*MONTHS,
    ["HR", "SDR Hires",     "New SDRs hired/mo"]                + [1,0,0]+[0]*(MONTHS-3),
    ["HR", "AE Hires",      "New AEs hired/mo"]                 + [0,1,0]+[0]*(MONTHS-3),
    ["HR", "Analyst Hires", "New Analyst hired/mo"]             + [0,0,1]+[0]*(MONTHS-3),
    ["HR", "CS Hires",      "New CS hires"]                     + [0,0,1]+[0]*(MONTHS-3),
    # Attrition (these keys match code below)
    ["Attrition", "SDR Monthly Attrition",   "% of SDRs lost/mo"]         + [0.02]*MONTHS,
    ["Attrition", "AE Monthly Attrition",    "% of AEs lost/mo"]          + [0.01]*MONTHS,
    ["Attrition", "Analyst Monthly Attrition", "% of Analysts lost/mo"]   + [0.01]*MONTHS,
    ["Attrition", "CS Monthly Attrition",    "% of CS lost/mo"]           + [0.01]*MONTHS,
    # Payroll
    ["Payroll", "SDR Salary",     "per SDR/mo"]           + [7000]*MONTHS,
    ["Payroll", "AE Salary",      "per AE/mo"]            + [12000]*MONTHS,
    ["Payroll", "Analyst Salary", "per Analyst/mo"]       + [10000]*MONTHS,
    ["Payroll", "CS Salary",      "per CS/mo"]            + [10000]*MONTHS,
    ["Payroll", "G&A Salary",     "GA/Dev $/mo"]          + [15000]*MONTHS,
    # Ramp
    ["Ramp", "SDR Ramp (%)",        "% prod. on hire"]    + [0.6,1.0]+[1.0]*(MONTHS-2),
    ["Ramp", "AE Ramp (%)",         "% prod on hire"]     + [0.5,1.0]+[1.0]*(MONTHS-2),
    ["Ramp", "Analyst Ramp (%)",    "% prod on hire"]     + [0.25,0.7,1.0]+[1.0]*(MONTHS-3),
    ["Ramp", "CS Ramp (%)",         "% prod on hire"]     + [1.0]*MONTHS,
    # Productivity/Cost
    ["Prod", "Leads/SDR full ramp",     "per mo at full prod"]    + [35]*MONTHS,
    ["Prod", "Reports/Analyst full ramp","per analyst/mo prod"]   + [10]*MONTHS,
    ["Prod", "Hours/Report",            "AI improves, hours per"] + [8, 6, 5, 4]+[4]*(MONTHS-4),
    ["Prod", "Analyst Hourly Cost",     "$/hour"]                 + [70,65,60]+[60]*(MONTHS-3),
    ["Opex", "Tools SaaS Opex",         "Infra/tools per mo"]     + [2500]*MONTHS,
    ["Opex", "Other Opex",              "G&A, legal, R&D, $/mo"]  + [5000]*MONTHS,
    # Working Cap & Funding
    ["WC", "AR Days",          "Receivable terms"]                + [30]*MONTHS,
    ["WC", "AP Days",          "Payable terms"]                   + [30]*MONTHS,
    ["Funding", "Cash Raise ($)",  "Equity raise this month"]     + [3000000]+[0]*(MONTHS-1)
]

CATEGORY_COL, ASSUMPTION_COL, NOTES_COL, DATA_START_COL = 1, 2, 3, 4

def create_inputs_sheet(wb):
    ws = wb.create_sheet("Inputs")
    headers = ["Category", "Assumption", "Notes"] + MONTH_LABELS
    ws.append(headers)
    for c in ws[1]: c.font = Font(bold=True, color="FFFFFF"); c.fill = PatternFill("solid", fgColor="305496")
    for row_idx, row in enumerate(MODEL_INPUTS, 2):
        ws.append(row)
        if row[0].startswith("---"):
            for col in range(1, len(headers)+1): ws.cell(row=row_idx, column=col).fill = PatternFill("solid", fgColor="D9D9D9"); ws.cell(row=row_idx, column=col).font = Font(bold=True, color="305496")
        else:
            ws.cell(row=row_idx, column=3).font = Font(italic=True, color="808080")
            for col in range(DATA_START_COL, DATA_START_COL+MONTHS): ws.cell(row=row_idx, column=col).font = Font(color="0445A7"); ws.cell(row=row_idx, column=col).fill = PatternFill("solid", fgColor="C6EFCE")
    ws.freeze_panes = f"{get_column_letter(DATA_START_COL)}2"
    for i, label in enumerate(headers, 1): ws.column_dimensions[get_column_letter(i)].width = 13 if i >= DATA_START_COL else (28 if i==1 else 22)

def inputs_cell_address(row_idx, month_idx):
    col = DATA_START_COL + month_idx - 1
    return f"'Inputs'!${get_column_letter(col)}${row_idx}"

def map_inputs():
    mapping = {}
    for row_idx, row in enumerate(MODEL_INPUTS, 2):
        if len(row) < 2 or not row[1]: continue
        mapping[row[1]] = (row_idx, [inputs_cell_address(row_idx, m) for m in range(1, MONTHS+1)])
    return mapping

# Cohort Table (simple, illustrative)
def create_cohort_tables(wb, input_map):
    ws = wb.create_sheet("Cohorts")
    headers = ["Cohort Month"] + ["New Firms"] + ["MF-Only", "MF+CF", "MF+CF+CR", "Suite"] + ["Upgrades", "Churned MF", "Remain", "Cumulative"]
    ws.append(headers)
    for m in range(MONTHS):
        label = MONTH_LABELS[m]
        inp = lambda key: f"'Inputs'!{get_column_letter(DATA_START_COL+m)}{input_map[key][0]}"
        new_firms = inp('New Firms')
        mf_only = f"{new_firms}*{inp('Only MF (Firm)')}"
        mf_cf = f"{new_firms}*{inp('MF+CF (Firm)')}"
        mf_cf_cr = f"{new_firms}*{inp('MF+CF+CR (Firm)')}"
        suite = f"{new_firms}*{inp('Suite (Firm)')}"
        upgrades = f"={mf_only}*{inp('Firm Upgrade (%)')}"
        churned = f"={mf_only}*{inp('Firm Churn (%)')}"
        remain = f"={mf_only}-{upgrades}-{churned}"
        cumulative = f"=SUM(C{m+2}:F{m+2})"
        ws.append([label, new_firms, mf_only, mf_cf, mf_cf_cr, suite, upgrades, churned, remain, cumulative])
    ws.freeze_panes="B2"

# Revenue Sheet
def fill_revenue_sheet(wb, input_map):
    ws = wb.create_sheet("Revenue Build")
    headers = ["Metric"] + MONTH_LABELS
    ws.append(headers)
    row = 2
    def fcol(m): return get_column_letter(m+2)
    # Bundles
    only_mf_f = [f"=({input_map['New Firms'][1][m]})*({input_map['Only MF (Firm)'][1][m]})" for m in range(MONTHS)]
    mf_cf_f   = [f"=({input_map['New Firms'][1][m]})*({input_map['MF+CF (Firm)'][1][m]})" for m in range(MONTHS)]
    mf_cf_cr_f= [f"=({input_map['New Firms'][1][m]})*({input_map['MF+CF+CR (Firm)'][1][m]})" for m in range(MONTHS)]
    suite_f   = [f"=({input_map['New Firms'][1][m]})*({input_map['Suite (Firm)'][1][m]})" for m in range(MONTHS)]
    only_mf_i = [f"=({input_map['New Investors'][1][m]})*({input_map['Only MF (Inv)'][1][m]})" for m in range(MONTHS)]
    mf_cf_i   = [f"=({input_map['New Investors'][1][m]})*({input_map['MF+CF (Inv)'][1][m]})" for m in range(MONTHS)]
    mf_cf_cr_i= [f"=({input_map['New Investors'][1][m]})*({input_map['MF+CF+CR (Inv)'][1][m]})" for m in range(MONTHS)]
    bundle_labels = [
        ("Firms: Only MF (Count)", only_mf_f),("Firms: MF+CF", mf_cf_f),("Firms: MF+CF+CR", mf_cf_cr_f),("Firms: Suite (All 4)", suite_f),
        ("Investors: Only MF (Count)", only_mf_i),("Investors: MF+CF", mf_cf_i),("Investors: MF+CF+CR", mf_cf_cr_i)
    ]
    rowmap = {}
    for label, vals in bundle_labels:
        ws.cell(row=row,column=1,value=label)
        for m, formula in enumerate(vals, 2): ws.cell(row=row,column=m,value=formula)
        rowmap[label]=row;row+=1
    # MF/CF/CR/CG units and revenue (see previous answer/code)
    ws.cell(row=row,column=1,value="MF Units (Firm)")
    for m in range(MONTHS): ws.cell(row=row,column=m+2,value=f"={fcol(m)}{rowmap['Firms: Only MF (Count)']}+{fcol(m)}{rowmap['Firms: MF+CF']}+{fcol(m)}{rowmap['Firms: MF+CF+CR']}+{fcol(m)}{rowmap['Firms: Suite (All 4)']}")
    row_mf_firm=row;row+=1
    ws.cell(row=row,column=1,value="CF Units (Firm)")
    for m in range(MONTHS): ws.cell(row=row,column=m+2,value=f"={fcol(m)}{rowmap['Firms: MF+CF']}+{fcol(m)}{rowmap['Firms: MF+CF+CR']}+{fcol(m)}{rowmap['Firms: Suite (All 4)']}")
    row_cf_firm=row;row+=1
    ws.cell(row=row,column=1,value="CR Units (Firm)")
    for m in range(MONTHS): ws.cell(row=row,column=m+2,value=f"={fcol(m)}{rowmap['Firms: MF+CF+CR']}+{fcol(m)}{rowmap['Firms: Suite (All 4)']}")
    row_cr_firm=row;row+=1
    ws.cell(row=row,column=1,value="CG Units (Firm Only)")
    for m in range(MONTHS): ws.cell(row=row,column=m+2,value=f"={fcol(m)}{rowmap['Firms: Suite (All 4)']}")
    row_cg_firm=row;row+=1
    ws.cell(row=row,column=1,value="MF Units (Investor)")
    for m in range(MONTHS): ws.cell(row=row,column=m+2,value=f"={fcol(m)}{rowmap['Investors: Only MF (Count)']}+{fcol(m)}{rowmap['Investors: MF+CF']}+{fcol(m)}{rowmap['Investors: MF+CF+CR']}")
    row_mf_inv=row;row+=1
    ws.cell(row=row,column=1,value="CF Units (Investor)")
    for m in range(MONTHS): ws.cell(row=row,column=m+2,value=f"={fcol(m)}{rowmap['Investors: MF+CF']}+{fcol(m)}{rowmap['Investors: MF+CF+CR']}")
    row_cf_inv=row;row+=1
    ws.cell(row=row,column=1,value="CR Units (Investor)")
    for m in range(MONTHS): ws.cell(row=row,column=m+2,value=f"={fcol(m)}{rowmap['Investors: MF+CF+CR']}")
    row_cr_inv=row;row+=1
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
        ws.cell(row=row,column=1,value=name)
        for m in range(MONTHS):
            ws.cell(row=row, column=m+2, value=f"={fcol(m)}{row_units}*'Inputs'!{get_column_letter(DATA_START_COL+m)}{input_map[price_input][0]}")
        row+=1
    ws.cell(row=row,column=1,value="Total Product Revenue")
    for m in range(MONTHS):
        ws.cell(row=row, column=m+2, value=f"=SUM({fcol(m)}{row-7}:{fcol(m)}{row-1})")
    ws.freeze_panes="B2"

def fill_pnl_sheet(wb, input_map):
    ws = wb.create_sheet("P&L")
    headers = ["Metric"] + MONTH_LABELS
    ws.append(headers)
    row = 2
    ws.cell(row=row,column=1,value="Total Product Revenue")
    for m in range(MONTHS):
        ws.cell(row=row,column=m+2,value=f"='Revenue Build'!{get_column_letter(m+2)}22")
    rowmap = {"Total Product Revenue": row}; row += 1

    roles = [
        ("SDR Headcount", "SDR Hires", "SDR Monthly Attrition"),
        ("AE Headcount", "AE Hires", "AE Monthly Attrition"),
        ("Analyst Headcount", "Analyst Hires", "Analyst Monthly Attrition"),
        ("CS Headcount", "CS Hires", "CS Monthly Attrition")
    ]
    def headcount(hire, attr):
        idx_h = input_map[hire][0]
        idx_a = input_map[attr][0]
        hc = []
        for m in range(MONTHS):
            if m == 0:
                hc.append(f"='Inputs'!{get_column_letter(DATA_START_COL)}{idx_h}")
            else:
                # previous HC + new hires - prev HC * attrition (%)
                hc.append(f"={get_column_letter(m+1)}{row}+"
                          f"'Inputs'!{get_column_letter(DATA_START_COL+m)}{idx_h}-"
                          f"{get_column_letter(m+1)}{row}*'Inputs'!{get_column_letter(DATA_START_COL+m)}{idx_a}")
        return hc
    for label, hire, attr in roles:
        ws.cell(row=row,column=1,value=label)
        vals = headcount(hire, attr)
        for m in range(MONTHS):
            ws.cell(row=row, column=m+2, value=vals[m])
        rowmap[label]=row; row+=1

    # Payroll per function (HC * Salary)
    payrolls = [
        ("SDR Payroll","SDR Headcount","SDR Salary"),
        ("AE Payroll","AE Headcount","AE Salary"),
        ("Analyst Payroll","Analyst Headcount","Analyst Salary"),
        ("CS Payroll","CS Headcount","CS Salary"),
        ("G&A Payroll",None,"G&A Salary")
    ]
    for name, hcrow, srow in payrolls:
        ws.cell(row=row,column=1,value=name)
        for m in range(MONTHS):
            if hcrow:
                ws.cell(row=row, column=m+2, value=f"={get_column_letter(m+2)}{rowmap[hcrow]}*'Inputs'!{get_column_letter(DATA_START_COL+m)}{input_map[srow][0]}")
            else:
                ws.cell(row=row, column=m+2, value=f"='Inputs'!{get_column_letter(DATA_START_COL+m)}{input_map[srow][0]}")
        rowmap[name]=row; row+=1

    ws.cell(row=row,column=1,value="Analyst COGS")
    for m in range(MONTHS):
        ws.cell(row=row,column=m+2,value=f"={get_column_letter(m+2)}{rowmap['Analyst Headcount']}*'Inputs'!{get_column_letter(DATA_START_COL+m)}{input_map['Reports/Analyst full ramp'][0]}*'Inputs'!{get_column_letter(DATA_START_COL+m)}{input_map['Analyst Hourly Cost'][0]}")
    rowmap["Analyst COGS"]=row; row+=1

    ws.cell(row=row,column=1,value="SaaS Tools Opex")
    for m in range(MONTHS):
        ws.cell(row=row,column=m+2,value=f"='Inputs'!{get_column_letter(DATA_START_COL+m)}{input_map['Tools SaaS Opex'][0]}")
    ws.cell(row=row+1,column=1,value="Other Opex")
    for m in range(MONTHS):
        ws.cell(row=row+1,column=m+2,value=f"='Inputs'!{get_column_letter(DATA_START_COL+m)}{input_map['Other Opex'][0]}")
    rowmap["SaaS Tools Opex"]=row; rowmap["Other Opex"]=row+1; row+=2

    # Gross profit, Opex, EBITDA
    ws.cell(row=row,column=1,value="Gross Profit")
    for m in range(MONTHS):
        ws.cell(row=row,column=m+2,value=(
            f"={get_column_letter(m+2)}{rowmap['Total Product Revenue']}-{get_column_letter(m+2)}{rowmap['Analyst COGS']}"
        ))
    idx_gp = row; row += 1
    ws.cell(row=row,column=1,value="Total Payroll+Opex")
    ws.cell(row=row+1,column=1,value="EBITDA")
    for m in range(MONTHS):
        ws.cell(row=row,column=m+2, value=
          f"=SUM({get_column_letter(m+2)}{rowmap['SDR Payroll']},{get_column_letter(m+2)}{rowmap['AE Payroll']},{get_column_letter(m+2)}{rowmap['Analyst Payroll']},{get_column_letter(m+2)}{rowmap['CS Payroll']},{get_column_letter(m+2)}{rowmap['G&A Payroll']},{get_column_letter(m+2)}{rowmap['SaaS Tools Opex']},{get_column_letter(m+2)}{rowmap['Other Opex']})")
        ws.cell(row=row+1,column=m+2, value=f"={get_column_letter(m+2)}{idx_gp}-{get_column_letter(m+2)}{row}")
    row+=2

def create_business_summary(wb):
    ws = wb.create_sheet('Business Summary')
    pl = wb['P&L']
    ws['A1'] = "Business Performance Summary"
    ws['A1'].font = Font(bold=True, size=14)
    ARR = f"='P&L'!{get_column_letter(MONTHS+1)}2*12"
    EBITDA = f"='P&L'!{get_column_letter(MONTHS+1)}{pl.max_row-1}"
    ws['A3'] = (f"ExitPath's revenue starts June 2025, scaling via a multi-segment bottoms-up model. All hiring, ramp, payroll, churn, and product logic is scenario-driven. "
        f"In the final forecast month, ARR is {ARR}, EBITDA {EBITDA}. Change Inputs and rerun for new summaries.")
    ws.column_dimensions['A'].width=120

def main():
    wb = Workbook()
    wb.remove(wb.active)
    create_inputs_sheet(wb)
    input_map = map_inputs()
    fill_revenue_sheet(wb, input_map)
    fill_pnl_sheet(wb, input_map)
    create_cohort_tables(wb, input_map)
    create_business_summary(wb)
    wb.save("ExitPath_A16z_ProForma.xlsx")
    print("Saved: ExitPath_A16z_ProForma.xlsx\nOpen in Excel for all major pro tabs.")

if __name__ == "__main__":
    main()
