import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, NamedStyle
from openpyxl.utils import get_column_letter
from openpyxl.chart import BarChart, Reference, Series
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.drawing.line import LineProperties

# This dictionary defines the structure and default values of our model
MODEL_INPUTS = {
    "General": {
        "Funding Amount": 3000000,
        "Funding Month (1-48)": 1,
    },
    "Company Funnel - GTM": {
        "Hires SDR per Q": 2,
        "Hires AE per Q": 1,
        "Leads Generated per SDR per Month": 40
    },
    "Company Funnel - Pricing": {
        "Price Market Fit": 500,
        "Price Company Fit": 15000,
        "Price Ready": 50000,
        "Fee Pct Go": 0.015,
        "Average Deal Size Go": 75000000
    },
    "Company Funnel - Conversion": {
        "Lead to MarketFit Pct": 0.50,
        "MarketFit to CompanyFit Pct": 0.30,
        "CompanyFit to Ready Pct": 0.20,
        "Ready to Go Pct": 0.10
    },
    "Investor Platform (SaaS)": {
        "New Investor Licenses per Q": 5,
        "Investor License Price per Month": 2500
    },
    "AI and Delivery Costs": {
        "Analyst Hours per Report": 15,
        "Analyst Hourly Cost": 75
    },
    "Team and Scaling": {
        "Salary SDR": 7000,
        "Salary AE": 12000,
        "Salary CS": 10000,
        "Salary GA": 15000,
        "SaaS Customers Per CS": 25
    }
}

def create_interactive_model():
    """Generates a fully-interactive Excel model with live formulas."""
    
    wb = Workbook()
    wb.remove(wb.active)
    
    header_style = NamedStyle(name="header_style"); header_style.font = Font(bold=True, color="FFFFFF"); header_style.fill = PatternFill(start_color="0F4C81", end_color="0F4C81", fill_type="solid")
    wb.add_named_style(header_style)
    metric_style = NamedStyle(name="metric_style"); metric_style.font = Font(bold=True)
    wb.add_named_style(metric_style)
    
    # --- 1. Create and Format the Inputs Sheet ---
    ws_inputs = wb.create_sheet(title="Inputs", index=0)
    ws_inputs.append(["Category", "Assumption", "Value"])
    for cell in ws_inputs[1]: cell.style = header_style
    blue_font = Font(color="0000FF", bold=True)
    
    input_cell_map = {}
    row_num = 2
    for category, assumptions in MODEL_INPUTS.items():
        is_first = True
        for key, value in assumptions.items():
            if is_first: ws_inputs.cell(row=row_num, column=1, value=category); is_first = False
            ws_inputs.cell(row=row_num, column=2, value=key)
            value_cell = ws_inputs.cell(row=row_num, column=3, value=value); value_cell.font = blue_font
            clean_key = key.replace(" ", "_").replace("(", "").replace(")", "").replace("%", "Pct").replace("-", "_")
            input_cell_map[clean_key] = f"'Inputs'!$C${row_num}"
            row_num += 1
    
    ws_inputs.column_dimensions['A'].width = 30; ws_inputs.column_dimensions['B'].width = 35; ws_inputs.column_dimensions['C'].width = 20
    
    # --- 2. Create the Financials Sheet with Live Formulas ---
    ws_financials = wb.create_sheet(title="Financials", index=1)
    
    MONTHS = 48
    headers = ["Metric"] + [f"M{i+1}" for i in range(MONTHS)]
    ws_financials.append(headers)
    for cell in ws_financials[1]: cell.style = header_style

    formulas = {
        "Hiring": {}, "SDR Hires": f'=IF(MOD(COLUMN()-2,3)=0,{input_cell_map["Hires_SDR_per_Q"]},0)', "SDR Headcount": '=SUM($B$3:B3)',
        "AE Hires": f'=IF(MOD(COLUMN()-2,3)=0,{input_cell_map["Hires_AE_per_Q"]},0)', "AE Headcount": '=SUM($B$5:B5)',
        "Company Funnel": {}, "Leads Generated": f'=B4*{input_cell_map["Leads_Generated_per_SDR_per_Month"]}', "Market Fit Sold": f'=B8*{input_cell_map["Lead_to_MarketFit_Pct"]}',
        "Company Fit Sold": f'=A10*{input_cell_map["MarketFit_to_CompanyFit_Pct"]}', "Ready Sold": f'=A11*{input_cell_map["CompanyFit_to_Ready_Pct"]}', "Go Deals Sold": f'=A12*{input_cell_map["Ready_to_Go_Pct"]}',
        "Revenue": {}, "Rev: Market Fit": f'=B9*{input_cell_map["Price_Market_Fit"]}', "Rev: Company Fit": f'=B10*{input_cell_map["Price_Company_Fit"]}', "Rev: Ready": f'=B11*{input_cell_map["Price_Ready"]}', "Rev: Go": f'=B12*{input_cell_map["Average_Deal_Size_Go"]}*{input_cell_map["Fee_Pct_Go"]}',
        "Investor Licenses New": f'=IF(MOD(COLUMN()-2,3)=0,{input_cell_map["New_Investor_Licenses_per_Q"]},0)', "Investor Licenses Total": '=SUM($B$19:B19)', "Rev: Investor Platform": f'=B20*{input_cell_map["Investor_License_Price_per_Month"]}',
        "Total Revenue": '=SUM(B15:B18, B21)',
        "Costs": {}, "COGS": f'=(B9+B10+B11)*({input_cell_map["Analyst_Hours_per_Report"]}*{input_cell_map["Analyst_Hourly_Cost"]})',
        "SDR Payroll": f'=B4*{input_cell_map["Salary_SDR"]}', "AE Payroll": f'=B6*{input_cell_map["Salary_AE"]}',
        "CS Headcount": f'=CEILING(B20/{input_cell_map["SaaS_Customers_Per_CS"]},1)', "CS Payroll": f'=B28*{input_cell_map["Salary_CS"]}', "G&A Payroll": f'=2*{input_cell_map["Salary_GA"]}',
        "Total Opex": '=SUM(B26:B27, B29:B30)',
        "Financial Summary": {}, "EBITDA": '=B22-B24-B32', "Funding": f'=IF(COLUMN()-1={input_cell_map["Funding_Month_1_48"]},{input_cell_map["Funding_Amount"]},0)',
        "Cash Flow": '=B34+B35', "Ending Cash": '=A37+B36',
        "Cash Flow Waterfall": {}, "Starting Cash": '=A37', "Cash from Ops (EBITDA)": '=B34', "Cash from Financing": '=B35',
    }
    
    row_idx = 2
    for metric, formula in formulas.items():
        if not formula:
            ws_financials.cell(row=row_idx, column=1, value=metric).style = header_style; row_idx += 1; continue
        ws_financials.cell(row=row_idx, column=1, value=metric).style = metric_style
        for col_idx in range(2, MONTHS + 2):
            cell = ws_financials.cell(row=row_idx, column=col_idx)
            final_formula = formula.replace("A" + str(row_idx), get_column_letter(col_idx - 1) + str(row_idx))
            cell.value = final_formula
        row_idx += 1
    
    ws_financials['B4'].value = '=B3'; ws_financials['B6'].value = '=B5'; ws_financials['B20'].value = '=B19'; ws_financials['B37'].value = '=B36'; ws_financials['B39'].value = 0

    for row in ws_financials.iter_rows(min_row=2):
        for cell in row:
            if isinstance(cell.value, str) and cell.value.startswith('='):
                cell.number_format = '$#,##0'
    
    # <<< NEW: Add the Cash Flow Waterfall Chart >>>
    chart = BarChart(bar_chart_type="stacked")
    chart.title = "Monthly Cash Flow Waterfall"
    chart.y_axis.title = "Cash Balance ($)"
    chart.x_axis.title = "Months"
    
    # Select the first 24 months for the chart
    data_range = ws_financials['A39':get_column_letter(25) + '41']
    cats_range = ws_financials['B1':get_column_letter(25) + '1']
    
    chart.add_data(data_range, titles_from_data=True, from_rows=True)
    chart.set_categories(cats_range)
    
    # This is the trick for a waterfall: make the first series (Starting Cash) invisible
    series = chart.series[0]
    series.spPr = GraphicalProperties(noFill=True, ln=LineProperties(noFill=True))
    
    chart.upDownBars = True # Show bars connecting the series
    chart.width = 30; chart.height = 15
    ws_financials.add_chart(chart, "B43")
    
    # --- 3. Save the beautiful, interactive workbook ---
    output_filename = "ExitPath_Interactive_Model.xlsx"
    wb.save(output_filename)
    print(f"\n[SUCCESS] Your INTERACTIVE model has been generated: {output_filename}")

if __name__ == "__main__":
    create_interactive_model()
