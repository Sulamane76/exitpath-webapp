import numpy as np
import pandas as pd
from datetime import datetime
import calendar

def run_financial_model(inputs):
    MONTHS = 48
    start_date = datetime(2025, 6, 1)
    months = [f"{calendar.month_abbr[(start_date.month - 1 + i) % 12 + 1]}-{str(start_date.year + (start_date.month - 1 + i) // 12)[2:]}" for i in range(48)]
    
    # --- HEADCOUNT ---
    sdr_hires = np.zeros(MONTHS); sdr_hires[0::3] = inputs["SDR Hires per Quarter"]; sdr_headcount = np.cumsum(sdr_hires)
    ae_hires = np.zeros(MONTHS); ae_hires[0::3] = inputs["AE Hires per Quarter"]; ae_headcount = np.cumsum(ae_hires)
    licenses_new_investor = np.zeros(MONTHS); licenses_new_investor[0::3] = inputs["New Licenses per Quarter"]; licenses_total_investor = np.cumsum(licenses_new_investor)
    cs_headcount = np.ceil(licenses_total_investor / inputs["SaaS Customers Per CS"])

    # --- SALES FUNNEL ---
    leads = sdr_headcount * inputs["Leads per SDR per Month"]
    market_fit_sales = leads * (inputs["Lead to Market Fit (%)"] / 100)
    company_fit_sales = np.roll(market_fit_sales, 1) * (inputs["Market Fit to Company Fit (%)"] / 100); company_fit_sales[0] = 0
    ready_sales = np.roll(company_fit_sales, 1) * (inputs["Company Fit to Ready (%)"] / 100); ready_sales[0] = 0
    go_transactions = np.roll(ready_sales, 1) * (inputs["Ready to Go (%)"] / 100); go_transactions[0] = 0

    # --- REVENUE ---
    price_increase = (1 + (inputs["Annual Price Increase (%)"] / 100)) ** np.floor(np.arange(MONTHS) / 12)
    rev_market_fit = market_fit_sales * inputs["Market Fit Price ($)"] * price_increase
    rev_company_fit = company_fit_sales * inputs["Company Fit Price ($)"] * price_increase
    rev_ready = ready_sales * inputs["Company Ready Price ($)"] * price_increase
    rev_go = go_transactions * inputs["Average Go Deal Size ($)"] * (inputs["Go Transaction Fee (%)"] / 100)
    
    saas_mrr = np.zeros(MONTHS); churned_mrr = np.zeros(MONTHS); expansion_mrr = np.zeros(MONTHS)
    for t in range(1, MONTHS):
        starting_mrr = saas_mrr[t-1]
        new_mrr = licenses_new_investor[t] * inputs["License Price per Month ($)"]
        churned_mrr[t] = starting_mrr * (inputs["Platform Churn Rate (%)"] / 100)
        expansion_mrr[t] = starting_mrr * (inputs["Annual Expansion Rate (%)"] / 100 / 12)
        saas_mrr[t] = starting_mrr + new_mrr - churned_mrr[t] + expansion_mrr[t]
    
    rev_platform = saas_mrr * price_increase
    total_revenue = rev_market_fit + rev_company_fit + rev_ready + rev_go + rev_platform

    # --- COGS & OPEX ---
    cogs_research = (market_fit_sales + company_fit_sales + ready_sales) * inputs["Hours per Report"] * inputs["Cost per Hour ($)"]; total_cogs = cogs_research + inputs["AI Infrastructure Cost ($)"]
    payroll_sdr = sdr_headcount * inputs["SDR Monthly Salary ($)"]; payroll_ae = ae_headcount * inputs["AE Monthly Salary ($)"]; payroll_cs = cs_headcount * inputs["CS Monthly Salary ($)"]
    total_opex = payroll_sdr + payroll_ae + payroll_cs + inputs["G&A Monthly Cost ($)"] + inputs["Research Monthly Cost ($)"]
    
    # --- 3-STATEMENT MODEL ---
    pnl = pd.DataFrame(index=months); pnl["Revenue"] = total_revenue; pnl["COGS"] = total_cogs; pnl["Gross Profit"] = pnl["Revenue"] - pnl["COGS"]; pnl["Operating Expenses"] = total_opex; pnl["EBITDA"] = pnl["Gross Profit"] - pnl["Operating Expenses"]; pnl["Net Income"] = pnl["EBITDA"]
    bs = pd.DataFrame(index=months); cfs = pd.DataFrame(index=months)
    bs["AR"] = total_revenue * (inputs["AR Days"] / 90.0); bs["AP"] = total_opex * (inputs["AP Days"] / 90.0)
    cfs["Chg AR"] = -bs["AR"].diff().fillna(bs["AR"].iloc[0]); cfs["Chg AP"] = bs["AP"].diff().fillna(bs["AP"].iloc[0])
    cfs["Net Income"] = pnl["Net Income"]; cfs["CFO"] = cfs["Net Income"] + cfs["Chg AR"] + cfs["Chg AP"]
    funding = np.zeros(MONTHS)
    try:
        t1_month = max(np.where(saas_mrr >= inputs["Tranche 1 Revenue Gate ($)"])[0][0], np.where(np.cumsum(market_fit_sales) >= inputs["Tranche 1 Customer Gate"])[0][0])
        if t1_month < MONTHS: funding[t1_month] = inputs["Tranche 1 Amount ($)"]
    except IndexError: pass
    cfs["Funding"] = funding; cfs["CFF"] = cfs["Funding"]; cfs["Net Change in Cash"] = cfs["CFO"] + cfs["CFF"]
    bs["Cash"] = cfs["Net Change in Cash"].cumsum(); bs["Total Assets"] = bs["Cash"] + bs["AR"]; bs["Total Liabilities"] = bs["AP"]; bs["Equity"] = cfs["Funding"].cumsum() + pnl["Net Income"].cumsum(); bs["Liabilities & Equity"] = bs["Total Liabilities"] + bs["Equity"]
    
    # <<< FIX: Calculate and return the KPIs >>>
    sales_marketing_cost = payroll_sdr + payroll_ae
    new_customers = market_fit_sales
    cac = np.divide(sales_marketing_cost, new_customers, where=new_customers!=0, out=np.zeros_like(sales_marketing_cost))
    ltv = (inputs["Market Fit Price ($)"] - (inputs["Hours per Report"] * inputs["Cost per Hour ($)"])) * (1 / (inputs["Monthly Churn Rate (%)"]/100))
    ltv_cac_ratio = np.divide(ltv, cac, where=cac!=0, out=np.zeros_like(cac))
    payback_period = np.divide(cac, pnl["Gross Profit"] / np.maximum(1, new_customers), where=pnl["Gross Profit"]>0, out=np.zeros_like(cac))
    
    starting_mrr = np.roll(saas_mrr, 1); starting_mrr[0] = 0
    net_dollar_retention = np.divide(starting_mrr - churned_mrr + expansion_mrr, starting_mrr, where=starting_mrr > 0, out=np.zeros_like(saas_mrr))
    kpis = pd.DataFrame({"CAC": cac, "LTV": ltv, "LTV to CAC": ltv_cac_ratio, "Payback (Months)": payback_period, "Net Dollar Retention": net_dollar_retention}, index=months)

    pnl.fillna(0, inplace=True); bs.fillna(0, inplace=True); cfs.fillna(0, inplace=True); kpis.fillna(0, inplace=True)

    return { "pnl": pnl, "bs": bs, "cfs": cfs, "funnel": pd.DataFrame({"Leads": leads, "Market Fit": market_fit_sales, "Company Fit": company_fit_sales}, index=months), "kpis": kpis}
