import pandas as pd
import streamlit as st

from excel_builder import build_dcf_workbook
from market_data import fetch_company_financials
from parser_ai import extract_pdf_text, generate_ai_drivers

st.set_page_config(page_title="AI Financial Modeler & Excel DCF Engine", page_icon="📊", layout="wide")
st.title("📊 AI-Powered Financial Modeler & Dynamic Excel DCF Engine")
st.caption("Automated 3-Statement Operating Forecast, CAPM WACC, AI Guidance Extraction & Formula-Driven .xlsx Compiler")

with st.sidebar:
    st.header("1. Target Company")
    ticker = st.text_input("NSE / Global Stock Ticker", value="TCS.NS", help="Use .NS for NSE stocks (e.g., RELIANCE.NS, HDFCBANK.NS, INFY.NS) or US tickers (e.g., AAPL)")
    scenario_label = st.radio("Default Active Excel Scenario", ["Bull Case (1)", "Base Case (2)", "Bear Case (3)"], index=1)
    active_scen_idx = {"Bull Case (1)": 1, "Base Case (2)": 2, "Bear Case (3)": 3}[scenario_label]

    st.header("2. AI Earnings / Annual Report Parser")
    uploaded_pdf = st.file_uploader("Upload Earnings Release / Annual Report (PDF)", type=["pdf"])
    gemini_key = st.text_input("Gemini API Key (Optional)", type="password", help="Extracts Bull/Base/Bear drivers directly from uploaded PDF text")

if st.button("Build Financial Model & Compile Excel", type="primary") or "fin_data" not in st.session_state or st.session_state.get("last_ticker") != ticker.upper():
    with st.spinner(f"Fetching 3-statement financials & running 2Y weekly beta regression for {ticker.upper()}..."):
        try:
            fin = fetch_company_financials(ticker)
            pdf_txt = extract_pdf_text(uploaded_pdf) if uploaded_pdf else ""
            drivers = generate_ai_drivers(fin, pdf_txt, gemini_key)
            st.session_state["fin_data"] = fin
            st.session_state["drivers"] = drivers
            st.session_state["last_ticker"] = ticker.upper()
        except Exception as e:
            st.error(f"Error loading company data: {e}")
            st.stop()

fin = st.session_state["fin_data"]
drivers = st.session_state["drivers"]

# Top Valuation & WACC KPI Strip
k1, k2, k3, k4, k5 = st.columns(5)
k1.metric("Current Price", f"{fin['currency']} {fin['curr_price']:,.2f}")
k2.metric("Market Cap", f"{fin['currency']} {fin['mkt_cap_mn']:,.0f} Mn")
k3.metric("2Y Weekly Beta", f"{fin['beta']:.2f}")
k4.metric("CAPM WACC", f"{fin['wacc']:.2%}")
k5.metric("Net Debt", f"{fin['currency']} {fin['total_debt_mn'] - fin['cash_mn']:,.0f} Mn")

# Generate live formula-driven Excel workbook
xlsx_bytes = build_dcf_workbook(fin, drivers, active_scenario=active_scen_idx)

st.download_button(
    label=f"⬇️ Download Institutional DCF Model ({fin['ticker']}_DCF_Model.xlsx)",
    data=xlsx_bytes,
    file_name=f"{fin['ticker'].replace('.', '_')}_DCF_Model.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    type="primary",
)

st.divider()

col_l, col_r = st.columns([1.2, 1])

with col_l:
    st.subheader("AI-Calibrated Forecast Assumptions (Written to Control_Panel)")
    scen_df = pd.DataFrame({
        "Driver": ["Revenue Growth (%)", "EBITDA Margin (%)", "CapEx (% of Revenue)"],
        "Bull Case (1)": [f"{drivers['bull']['rev_growth']:.1%}", f"{drivers['bull']['ebitda_margin']:.1%}", f"{drivers['bull']['capex_pct_rev']:.1%}"],
        "Base Case (2)": [f"{drivers['base']['rev_growth']:.1%}", f"{drivers['base']['ebitda_margin']:.1%}", f"{drivers['base']['capex_pct_rev']:.1%}"],
        "Bear Case (3)": [f"{drivers['bear']['rev_growth']:.1%}", f"{drivers['bear']['ebitda_margin']:.1%}", f"{drivers['bear']['capex_pct_rev']:.1%}"],
    })
    st.dataframe(scen_df, width="stretch", hide_index=True)

    st.subheader("Historical Financials Anchoring the Model")
    hist_df = pd.DataFrame({
        "Fiscal Year": fin["years"],
        f"Revenue ({fin['currency']} Mn)": [round(x, 1) for x in fin["revenue"]],
        f"EBITDA ({fin['currency']} Mn)": [round(x, 1) for x in fin["ebitda"]],
        f"EBIT ({fin['currency']} Mn)": [round(x, 1) for x in fin["ebit"]],
        f"CapEx ({fin['currency']} Mn)": [round(x, 1) for x in fin["capex"]],
    })
    st.dataframe(hist_df, width="stretch", hide_index=True)

with col_r:
    st.subheader("Executive Deal Memo & Risk Factors")
    st.info(drivers["executive_summary"])
    st.markdown("**Key Upside Catalysts**")
    for c in drivers["key_catalysts"]:
        st.markdown(f"- {c}")
    st.markdown("**Key Downside Risks**")
    for r in drivers["key_risks"]:
        st.markdown(f"- {r}")