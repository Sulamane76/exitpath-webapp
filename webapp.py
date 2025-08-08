import streamlit as st
import pandas as pd
import numpy as np
from financial_engine import run_financial_model
from io import BytesIO
import xlsxwriter
import json

st.set_page_config(layout="wide", page_title="ExitPath | Interactive Model")

# --- A++++ STYLING & FONT ---
st.markdown("""
<style>
    @import url('https://fonts.googleapis.com/css2?family=Poppins:wght@400;600;700&display=swap');
    
    html, body, [class*="st-"], [class*="css-"] {
        font-family: 'Poppins', sans-serif;
    }
    .stApp {
        background-color: #0D1117; /* Dark background */
        color: #FFFFFF; /* White text for the main app */
    }
    h1, h2, h3, h4, h5, h6 {
        color: #FFFFFF;
    }
    
    /* --- GUARANTEED WHITE TEXT IN SIDEBAR --- */
    [data-testid="stSidebar"] * {
        color: #FFFFFF !important;
    }
    
    .stMetric { border: 1px solid #30363d; border-radius: 0.5rem; padding: 1rem; background-color: #161b22; }
    .stMetric > label { color: #8b949e; }
    .prose-summary { border: 1px solid #30363d; border-radius: 0.5rem; padding: 1.5rem; background-color: #161b22; }
    .custom-divider { margin: 1rem 0; height: 1px; background-color: #30363d; border: 0; }
    .bowtie-stage { text-align: center; padding: 1rem; border: 1px solid #30363d; border-radius: 0.5rem; background-color: #161b22; margin-bottom: 10px;}
    .bowtie-center { text-align: center; padding: 1rem; border: 2px solid #58a6ff; border-radius: 0.5rem; background-color: #161b22; font-weight: 700; color: #58a6ff;}
    .bowtie-header { font-weight: 600; font-size: 1.2rem; color: #58a6ff; margin-bottom: 10px; }
    .conversion-rate { font-size: 0.9rem; color: #8b949e; margin-top: -5px; margin-bottom: 5px; }
</style>
""", unsafe_allow_html=True)

st.image("https://storage.googleapis.com/exitpath_assets/exitpath_logo_white.png", width=200)
st.title("Interactive Pro Forma Builder")

# --- SIDEBAR - The Control Panel ---
st.sidebar.header("Control Panel")
inputs = {}

# Load inputs from config file
with open('config.json', 'r') as f:
    config = json.load(f)

for expander_config in config:
    with st.sidebar.expander(expander_config["expander"], expanded=True):
        for section in expander_config["sections"]:
            st.subheader(section["subheader"])
            for input_config in section["inputs"]:
                key = input_config["key"]
                help_text = input_config.get("help", "")
                if input_config["type"] == "slider":
                    inputs[key] = st.slider(key, *input_config["args"], help=help_text)
                elif input_config["type"] == "number":
                    inputs[key] = st.number_input(key, *input_config["args"], help=help_text)
            st.markdown('<hr class="custom-divider">', unsafe_allow_html=True)

# --- Add hidden inputs ---
inputs["Start Month"] = "2025-06-01"; inputs["New ARR Target per AE"] = inputs["AE OTE ($)"] * inputs["AE Quota Multiplier (x OTE)"]; inputs["Salary SDR"] = inputs["AE OTE ($)"] * 0.5 / 12

# --- MAIN PAGE - The Dashboard ---
results = run_financial_model(inputs)
pnl = results["pnl"]; bs = results["bs"]; cfs = results["cfs"]; funnel = results["funnel"]; kpis = results["kpis"]

# --- DYNAMIC KEY METRICS ---
st.subheader("Key Projections")
projection_year = st.selectbox("Select Year for Projections:", [1, 2, 3, 4, 5], index=4)
end_month_index = (projection_year * 12) - 1
year_revenue = pnl["Revenue"].iloc[0:end_month_index+1].sum()
year_ebitda = pnl["EBITDA"].iloc[0:end_month_index+1].sum()
ending_cash = bs["Cash"].iloc[end_month_index]

col1, col2, col3 = st.columns(3)
col1.metric(f"Total Revenue (Year {projection_year})", f"${year_revenue:,.0f}")
col2.metric(f"Total EBITDA (Year {projection_year})", f"${year_ebitda:,.0f}")
col3.metric(f"Ending Cash (Year {projection_year})", f"${ending_cash:,.0f}")
st.markdown('<hr class="custom-divider">', unsafe_allow_html=True)

# --- SCENARIO GRADE ---
def get_grade_and_rationale(ltv_cac, payback, ndr):
    grades = {}; rationale = ""
    if ltv_cac >= 4: grades['LTV/CAC'] = 'A'
    elif ltv_cac >= 3: grades['LTV/CAC'] = 'B'
    else: grades['LTV/CAC'] = 'F'
    if payback <= 12 and payback > 0: grades['Payback'] = 'A'
    elif payback <= 18 and payback > 0: grades['Payback'] = 'B'
    else: grades['Payback'] = 'F'
    if ndr >= 1.1: grades['NDR'] = 'A'
    elif ndr >= 1.0: grades['NDR'] = 'B'
    else: grades['NDR'] = 'F'
    grade_map = {'A': 3, 'B': 2, 'F': 1}; final_grade_num = min(grade_map.get(g, 1) for g in grades.values()); final_grade = [k for k, v in grade_map.items() if v == final_grade_num][0]
    rationale = f'''**Grade Rationale (End of Forecast):**
- **Capital Efficiency (LTV/CAC):** {ltv_cac:.1f}x (Grade: {grades['LTV/CAC']})
- **Sales Velocity (Payback):** {payback:.1f} months (Grade: {grades['Payback']})
- **Customer Health (NDR):** {ndr:.1%} (Grade: {grades['NDR']})

*The final grade is the lowest of the component grades.*
'''
    return final_grade, rationale
final_ltv_cac = kpis['LTV to CAC'].iloc[-1]; final_payback = kpis['Payback (Months)'].iloc[-1]; final_ndr = kpis['Net Dollar Retention'].iloc[-1]
scenario_grade, grade_rationale = get_grade_and_rationale(final_ltv_cac, final_payback, final_ndr)
st.sidebar.markdown("---"); st.sidebar.metric("Scenario Grade", scenario_grade, help=grade_rationale);

# --- MONTE CARLO ---
if st.sidebar.button("Run 100 Simulations"):
    with st.spinner('Running 100 simulations...'):
        sim_results = []
        for i in range(100):
            sim_inputs = inputs.copy(); sim_inputs["Lead to MarketFit Pct"] *= np.random.uniform(0.85, 1.15); sim_inputs["MarketFit to CompanyFit Pct"] *= np.random.uniform(0.85, 1.15)
            sim_run = run_financial_model(sim_inputs); y1_rev_sim = sim_run["pnl"]["Revenue"].iloc[:12].sum(); final_cash_sim = sim_run["bs"]["Cash"].iloc[-1]
            sim_results.append({"y1_revenue": y1_rev_sim, "final_cash": final_cash_sim})
        st.session_state['sim_results'] = pd.DataFrame(sim_results).describe(percentiles=[.25, .5, .75])

st.subheader("Scenario Summary")
col1, col2 = st.columns([2, 1])
with col1:
    burn_rate = -cfs['CFO'].iloc[3:6].mean() if cfs['CFO'].iloc[3:6].mean() < 0 else 0
    cash_trough_month = bs['Cash'].idxmin(); cash_trough_value = bs['Cash'].min()
    breakeven_month = next((cfs.index[i] for i, v in enumerate(cfs['CFO']) if v > 0), "Not within forecast")
    prose = f'''<div class="prose-summary">
        <p><strong>The Flywheel:</strong> This scenario models a dynamic hiring plan where new AEs are hired based on achieving a <strong>${inputs['New ARR Target per AE']:,.0f}</strong> ARR target. This performance-based growth is the primary driver of the flywheel.</p>
        <p><strong>The Cash Engine (Brutal Facts):</strong> The operational cash burn in Q2 averages <strong>${burn_rate:,.0f} per month</strong>. The model projects a cash trough (lowest point) of <strong>${cash_trough_value:,.0f}</strong> in <strong>{cash_trough_month}</strong>. The business is projected to reach operational cash-flow breakeven in <strong>{breakeven_month}</strong>.</p>
        <p><strong>Strategic Outlook:</strong> The long-term health of this plan is graded as <strong>{scenario_grade}</strong>, driven by a projected LTV to CAC ratio of <strong>{final_ltv_cac:.1f}x</strong>.</p></div>'''
    st.markdown(prose, unsafe_allow_html=True)
with col2:
    if 'sim_results' in st.session_state:
        st.markdown("<strong>Monte Carlo Probability Analysis</strong>", unsafe_allow_html=True)
        st.metric("Median Y1 Revenue", f"${st.session_state['sim_results']['y1_revenue']['50%']:,.0f}", help="Based on 100 simulations, there is a 50% probability that Year 1 Revenue will exceed this value.")
        st.metric("Median Ending Cash", f"${st.session_state['sim_results']['final_cash']['50%']:,.0f}", help="There is a 50% probability that the final cash balance will exceed this value.")
st.markdown("---")

st.subheader("B2B Bowtie Funnel Visualization (Year 1 Totals)")
y1_leads = funnel['Leads'].iloc[:12].sum(); y1_market_fit = funnel['Market Fit'].iloc[:12].sum(); y1_company_fit = funnel['Company Fit'].iloc[:12].sum()
y1_ready = funnel['Ready'].iloc[:12].sum(); y1_go = funnel['Go'].iloc[:12].sum();
y1_expansion_mrr = results['expansion_mrr'].iloc[:12].sum(); y1_churned_mrr = results['churned_mrr'].iloc[:12].sum()

col1, col2, col3 = st.columns([2,1,2])
with col1:
    st.markdown("<div class='bowtie-header'>New Customer (Convert)</div>", unsafe_allow_html=True)
    st.markdown(f"<div class='bowtie-stage'><strong>Leads:</strong><br>{y1_leads:,.0f}</div>", unsafe_allow_html=True)
    st.markdown(f"<div class='conversion-rate'>▼ Lead to MF Conv: {inputs['Lead to MarketFit Pct']:.0f}%</div>", unsafe_allow_html=True)
    st.markdown(f"<div class='bowtie-stage'><strong>Market Fit Customers:</strong><br>{y1_market_fit:,.0f}</div>", unsafe_allow_html=True)
with col2:
    st.markdown("<div class='bowtie-header'>Commitment</div>", unsafe_allow_html=True)
    st.markdown(f"<div class='bowtie-center'><strong>Ready Deals:</strong><br>{y1_ready:,.0f}</div>", unsafe_allow_html=True)
with col3:
    st.markdown("<div class='bowtie-header'>Existing Customer (Expand)</div>", unsafe_allow_html=True)
    st.markdown(f"<div class='bowtie-stage'><strong>Expansion MRR (Y1):</strong><br>${y1_expansion_mrr:,.0f}</div>", unsafe_allow_html=True)
    st.markdown(f"<div class='bowtie-stage'><strong>Churned MRR (Y1):</strong><br>${y1_churned_mrr:,.0f}</div>", unsafe_allow_html=True)
    st.markdown(f"<div class='bowtie-stage'><strong>Net Dollar Retention:</strong><br>{final_ndr:.1%}</div>", unsafe_allow_html=True)

st.subheader("Financial & KPI Dashboards")
tab1, tab2, tab3, tab4, tab5 = st.tabs(["Income Statement", "Balance Sheet", "Cash Flow", "Unit Economics & KPIs", "Full Funnel Data"])
def format_df(df, is_currency=True):
    if is_currency: return df.style.format(lambda x: f"${x:,.0f}" if isinstance(x, (int, float)) else x, na_rep="-")
    else: return df.style.format("{:,.2f}", na_rep="-")
with tab1: st.dataframe(format_df(pnl.transpose()))
with tab2: st.dataframe(format_df(bs.transpose()))
with tab3: st.dataframe(format_df(cfs.transpose()))
with tab4: st.dataframe(format_df(kpis.transpose(), is_currency=False))
with tab5: st.dataframe(funnel.transpose().style.format("{:,.0f}", na_rep="-"))

@st.cache_data
def to_pro_forma_excel(pnl_df, bs_df, cfs_df, inputs_dict):
    output = BytesIO()
    with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
        pnl_df.to_excel(writer, sheet_name='Income Statement')
        bs_df.to_excel(writer, sheet_name='Balance Sheet')
        cfs_df.to_excel(writer, sheet_name='Cash Flow Statement')
    return output.getvalue()

excel_file = to_pro_forma_excel(pnl, bs, cfs, inputs)
st.sidebar.markdown("---"); st.sidebar.download_button(label="📥 Download Pro Forma", data=excel_file, file_name="ExitPath_Pro_Forma.xlsx", mime="application/vnd.ms-excel")
