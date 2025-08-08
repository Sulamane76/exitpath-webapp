import numpy as np
import pandas as pd
from datetime import datetime
from dateutil.relativedelta import relativedelta

def run_financial_model(inputs):
    MONTHS = 60
    start_date = datetime.strptime(inputs["Start Month"], "%Y-%m-%d")
    months = [(start_date + relativedelta(months=i)).strftime('%b-%y') for i in range(MONTHS)]
    
    # --- DYNAMIC HIRING ---
    sdr_headcount = np.zeros(MONTHS); ae_headcount = np.zeros(MONTHS); cs_headcount = np.zeros(MONTHS)
    ae_hires = np.zeros(MONTHS)
    new_arr_target_per_ae = inputs["New ARR Target per AE"]
    
    arr = np.zeros(MONTHS)
    productive_aes = np.zeros(MONTHS)
    ae_ramp_curve = np.linspace(1 / 6.0, 1.0, 6)

    for t in range(1, MONTHS):
        current_prod_aes = 0
        for hire_month in range(t):
            if ae_hires[hire_month] > 0:
                months_since_hire = t - hire_month
                productivity = ae_ramp_curve[months_since_hire-1] if months_since_hire <= len(ae_ramp_curve) else 1.0
                current_prod_aes += ae_hires[hire_month] * productivity
        productive_aes[t] = current_prod_aes

        total_quota_capacity = productive_aes[t] * new_arr_target_per_ae
        arr_achievement = arr[t-1]
        
        if arr_achievement > 0 and (total_quota_capacity - arr_achievement) >= new_arr_target_per_ae:
             if t % 3 == 0: ae_hires[t] = 1
        
        ae_headcount[t] = np.cumsum(ae_hires)[t]
        sdr_headcount[t] = ae_headcount[t] * inputs["SDRs per AE"]
        cs_headcount[t] = ae_headcount[t] * inputs["CS Reps per AE"]

        licenses_new_t = 0; 
        if t % 3 == 0: licenses_new_t = inputs["New Investor Licenses per Q"]
        starting_mrr_t = arr[t-1] / 12 if t > 0 else 0
        new_mrr_t = licenses_new_t * inputs["Investor License Price per Month"]
        churned_mrr_t = starting_mrr_t * (inputs["Platform Churn Rate (%)"] / 100)
        expansion_mrr_t = starting_mrr_t * (inputs["Annual Expansion Rate (%)"] / 100 / 12)
        arr[t] = (starting_mrr_t + new_mrr_t - churned_mrr_t + expansion_mrr_t) * 12
    
    # --- FUNNEL ---
    leads = sdr_headcount * inputs["Leads Generated per SDR per Month"]; market_fit_sales = leads * (inputs["Lead to MarketFit Pct"] / 100)
    company_fit_sales = np.roll(market_fit_sales, 1) * (inputs["MarketFit to CompanyFit Pct"] / 100); company_fit_sales[0] = 0
    ready_sales = np.roll(company_fit_sales, 1) * (inputs["CompanyFit to Ready Pct"] / 100); ready_sales[0] = 0
    go_transactions = np.roll(ready_sales, 1) * (inputs["Ready to Go Pct"] / 100); go_transactions[0] = 0

    # --- REVENUE ---
    rev_market_fit = market_fit_sales * inputs["Price Market Fit"]; rev_company_fit = company_fit_sales * inputs["Price Company Fit"]; rev_ready = ready_sales * inputs["Price Ready"]; rev_go = go_transactions * inputs["Average Deal Size Go"] * (inputs["Fee Pct Go"] / 100)
    rev_platform = arr / 12; total_revenue = rev_market_fit + rev_company_fit + rev_ready + rev_go + rev_platform

    # --- COSTS & OPEX (FULLY LOADED & DYNAMIC) ---
    quarters = np.floor(np.arange(MONTHS) / 3)
    efficiency_multiplier = (1 - (inputs["Analyst Hours Efficiency Gain per Quarter Pct"] / 100)) ** quarters
    dynamic_analyst_hours = inputs["Analyst Hours per Report Start"] * efficiency_multiplier
    cogs = (market_fit_sales + company_fit_sales) * dynamic_analyst_hours * inputs["Analyst Hourly Cost"] + \
           (ready_sales + go_transactions) * (dynamic_analyst_hours + inputs["Additional Hours for Ready and Go Products"]) * inputs["Analyst Hourly Cost"]

    base_payroll = (sdr_headcount * (inputs["AE OTE ($)"] * 0.5 / 12)) + (ae_headcount * inputs["AE OTE ($)"] / 12) + (cs_headcount * inputs["Salary CS"])
    benefits_and_taxes = base_payroll * (inputs["Benefits and Payroll Tax as Pct of Salary"] / 100); fully_loaded_payroll = base_payroll + benefits_and_taxes
    commissions = (rev_market_fit + rev_company_fit + rev_ready + rev_go) * (inputs["Sales Commission as Pct of Revenue"] / 100)
    g_and_a = total_revenue * (inputs["G and A as Pct of Revenue"] / 100)
    new_hires = np.diff(sdr_headcount + ae_headcount + cs_headcount, prepend=0); capex = new_hires * inputs["Capex per New Hire"]
    opex = fully_loaded_payroll + commissions + g_and_a

    # --- 3-STATEMENT MODEL ---
    pnl = pd.DataFrame(index=months); pnl["Revenue"] = total_revenue; pnl["COGS"] = cogs; pnl["Gross Profit"] = pnl["Revenue"] - pnl["COGS"]; pnl["Operating Expenses"] = opex; pnl["EBITDA"] = pnl["Gross Profit"] - pnl["Operating Expenses"]; pnl["Net Income"] = pnl["EBITDA"]
    bs = pd.DataFrame(index=months); cfs = pd.DataFrame(index=months)
    bs["AR"] = total_revenue * (inputs["Accounts Receivable Days"] / 90.0); bs["AP"] = opex * (inputs["Accounts Payable Days"] / 90.0)
    cfs["Chg AR"] = -bs["AR"].diff().fillna(bs["AR"].iloc[0]); cfs["Chg AP"] = bs["AP"].diff().fillna(bs["AP"].iloc[0])
    cfs["Net Income"] = pnl["Net Income"]; cfs["CFO"] = cfs["Net Income"] + cfs["Chg AR"] + cfs["Chg AP"]
    funding = np.zeros(MONTHS)
    if inputs["Funding Month (1-60)"] -1 < MONTHS: funding[inputs["Funding Month (1-60)"]-1] = inputs["Funding Amount"]
    cfs["Capex"] = -capex; cfs["CFI"] = cfs["Capex"]; cfs["Funding"] = funding; cfs["CFF"] = cfs["Funding"]; cfs["Net Change in Cash"] = cfs["CFO"] + cfs["CFI"] + cfs["CFF"]
    bs["Cash"] = cfs["Net Change in Cash"].cumsum(); bs["Total Assets"] = bs["Cash"] + bs["AR"]; bs["Total Liabilities"] = bs["AP"]; bs["Equity"] = cfs["Funding"].cumsum() + pnl["Net Income"].cumsum(); bs["Liabilities & Equity"] = bs["Total Liabilities"] + bs["Equity"]
    
    # --- KPIs ---
    sales_marketing_cost = (sdr_headcount * (inputs["AE OTE ($)"] * 0.5 / 12)) + (ae_headcount * inputs["AE OTE ($)"] / 12) + commissions
    new_customers = market_fit_sales
    cac = np.divide(sales_marketing_cost, new_customers, where=new_customers!=0, out=np.zeros_like(sales_marketing_cost))
    ltv_base = (inputs["Price Market Fit"] - (dynamic_analyst_hours * inputs["Analyst Hourly Cost"]))
    ltv_churn_rate = max(0.001, inputs["Monthly Churn Rate (%)"] / 100)
    ltv = ltv_base * (1 / ltv_churn_rate)
    ltv_cac_ratio = np.divide(ltv, cac, where=cac!=0, out=np.zeros_like(cac))
    payback_period = np.divide(cac, ltv_base, where=ltv_base>0, out=np.zeros_like(cac))
    
    starting_mrr = np.roll(arr / 12, 1); starting_mrr[0] = 0
    churned_mrr = starting_mrr * (inputs["Platform Churn Rate (%)"] / 100)
    expansion_mrr = starting_mrr * (inputs["Annual Expansion Rate (%)"] / 100 / 12)
    net_dollar_retention = np.divide(starting_mrr - churned_mrr + expansion_mrr, starting_mrr, where=starting_mrr > 0, out=np.zeros_like(starting_mrr))
    kpis = pd.DataFrame({"CAC": cac, "LTV": ltv, "LTV to CAC": ltv_cac_ratio, "Payback (Months)": payback_period, "Net Dollar Retention": net_dollar_retention}, index=months)

    pnl.fillna(0, inplace=True); bs.fillna(0, inplace=True); cfs.fillna(0, inplace=True); kpis.fillna(0, inplace=True)

    return { "pnl": pnl, "bs": bs, "cfs": cfs, "funnel": pd.DataFrame({"Leads": leads, "Market Fit": market_fit_sales, "Company Fit": company_fit_sales, "Ready": ready_sales, "Go": go_transactions}, index=months), "kpis": kpis, "churned_mrr": pd.Series(churned_mrr, index=months), "expansion_mrr": pd.Series(expansion_mrr, index=months)}
