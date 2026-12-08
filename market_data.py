import numpy as np
import pandas as pd
import yfinance as yf


def _safe_series(df: pd.DataFrame, candidates: list[str], cols: list) -> list[float]:
    """Extract a row matching the first available line item name across sorted fiscal years."""
    if df is None or df.empty:
        return [0.0] * len(cols)
    for name in candidates:
        if name in df.index:
            vals = []
            for c in cols:
                v = df.loc[name, c]
                vals.append(float(v) if pd.notna(v) else 0.0)
            return vals
    return [0.0] * len(cols)


def fetch_company_financials(ticker: str) -> dict:
    """Fetch historical 3-statement metrics, market cap, net debt, and live CAPM WACC."""
    ticker = ticker.strip().upper()
    tk = yf.Ticker(ticker)
    info = tk.info or {}

    is_df = tk.financials
    bs_df = tk.balance_sheet
    cf_df = tk.cashflow

    if is_df is None or is_df.empty:
        raise ValueError(f"No financial statement data returned for '{ticker}'. Check the NSE/global symbol.")

    # Sort fiscal years ascending (oldest -> latest, up to 4 years)
    cols = sorted(list(is_df.columns))[-4:]
    years = [str(c.year) if hasattr(c, "year") else str(c)[:4] for c in cols]

    # Convert figures to Millions (₹ Cr / ₹ Mn or $ Mn) for institutional readability
    scale = 1e6
    revenue = [x / scale for x in _safe_series(is_df, ["Total Revenue", "Operating Revenue"], cols)]
    ebitda = [x / scale for x in _safe_series(is_df, ["EBITDA", "Normalized EBITDA"], cols)]
    ebit = [x / scale for x in _safe_series(is_df, ["EBIT", "Operating Income"], cols)]
    interest = [abs(x) / scale for x in _safe_series(is_df, ["Interest Expense", "Interest Expense Non Operating"], cols)]
    tax_prov = [max(0.0, x) / scale for x in _safe_series(is_df, ["Tax Provision"], cols)]
    pretax = [x / scale for x in _safe_series(is_df, ["Pretax Income"], cols)]
    net_income = [x / scale for x in _safe_series(is_df, ["Net Income", "Net Income Common Stockholders"], cols)]

    da = [abs(x) / scale for x in _safe_series(cf_df, ["Depreciation And Amortization", "Depreciation"], cols)]
    capex = [abs(x) / scale for x in _safe_series(cf_df, ["Capital Expenditure"], cols)]

    # Balance sheet latest & historical items
    bs_cols = [c for c in cols if c in bs_df.columns] if (bs_df is not None and not bs_df.empty) else []
    if bs_cols:
        cash_hist = [x / scale for x in _safe_series(bs_df, ["Cash And Cash Equivalents", "Cash Cash Equivalents And Short Term Investments"], bs_cols)]
        debt_hist = [x / scale for x in _safe_series(bs_df, ["Total Debt", "Long Term Debt"], bs_cols)]
        curr_assets = [x / scale for x in _safe_series(bs_df, ["Current Assets", "Total Current Assets"], bs_cols)]
        curr_liab = [x / scale for x in _safe_series(bs_df, ["Current Liabilities", "Total Current Liabilities"], bs_cols)]
        nwc_hist = [(ca - ch) - cl for ca, ch, cl in zip(curr_assets, cash_hist, curr_liab)]
    else:
        cash_hist = [0.0] * len(years)
        debt_hist = [0.0] * len(years)
        nwc_hist = [0.0] * len(years)

    # Backfill EBITDA if missing using EBIT + D&A
    for idx in range(len(years)):
        if ebitda[idx] == 0.0 and ebit[idx] != 0.0:
            ebitda[idx] = ebit[idx] + da[idx]

    # Market & Capital Structure inputs
    curr_price = float(info.get("currentPrice") or info.get("regularMarketPrice") or tk.history(period="5d")["Close"].iloc[-1])
    shares_out = float(info.get("sharesOutstanding") or 1e7) / scale  # in Millions
    mkt_cap = curr_price * shares_out
    latest_debt = debt_hist[-1] if debt_hist else 0.0
    latest_cash = cash_hist[-1] if cash_hist else 0.0

    # Effective tax rate (clamped between 15% and 35%)
    eff_tax = (tax_prov[-1] / pretax[-1]) if pretax[-1] > 0 else 0.2517
    eff_tax = float(np.clip(eff_tax, 0.15, 0.35))

    # Cost of Debt
    pre_tax_kd = (interest[-1] / latest_debt) if (latest_debt > 0 and interest[-1] > 0) else 0.085
    pre_tax_kd = float(np.clip(pre_tax_kd, 0.05, 0.14))

    # Live 2Y Weekly Beta vs Benchmark Index
    bench_ticker = "^NSEI" if ticker.endswith(".NS") or ticker.endswith(".BO") else "^GSPC"
    rf_rate = 0.068 if bench_ticker == "^NSEI" else 0.043
    erp = 0.065 if bench_ticker == "^NSEI" else 0.050

    try:
        px = yf.download([ticker, bench_ticker], period="2y", interval="1wk", auto_adjust=True, progress=False)["Close"].dropna()
        rets = px.pct_change().dropna()
        cov_mat = np.cov(rets[ticker], rets[bench_ticker])
        beta = float(np.clip(cov_mat[0, 1] / (cov_mat[1, 1] + 1e-9), 0.4, 2.2))
    except Exception:
        beta = float(info.get("beta") or 1.0)

    ke = rf_rate + beta * erp
    total_cap = max(mkt_cap + latest_debt, 1.0)
    we = mkt_cap / total_cap
    wd = latest_debt / total_cap
    wacc = we * ke + wd * pre_tax_kd * (1.0 - eff_tax)

    # Historical ratios to anchor Base-case drivers
    rev_growths = [(revenue[i] / revenue[i - 1] - 1.0) for i in range(1, len(revenue)) if revenue[i - 1] > 0]
    base_growth = float(np.clip(np.median(rev_growths) if rev_growths else 0.12, 0.03, 0.30))
    base_ebitda_margin = float(np.clip((ebitda[-1] / revenue[-1]) if revenue[-1] > 0 else 0.18, 0.05, 0.55))
    base_da_pct = float(np.clip((da[-1] / revenue[-1]) if revenue[-1] > 0 else 0.035, 0.01, 0.15))
    base_capex_pct = float(np.clip((capex[-1] / revenue[-1]) if revenue[-1] > 0 else 0.05, 0.01, 0.25))
    base_nwc_pct = float(np.clip((nwc_hist[-1] / revenue[-1]) if revenue[-1] > 0 else 0.08, -0.10, 0.30))

    return {
        "ticker": ticker,
        "name": info.get("longName") or ticker,
        "currency": "INR" if bench_ticker == "^NSEI" else info.get("currency", "USD"),
        "years": years,
        "revenue": revenue,
        "ebitda": ebitda,
        "da": da,
        "ebit": ebit,
        "net_income": net_income,
        "capex": capex,
        "nwc": nwc_hist,
        "curr_price": curr_price,
        "shares_mn": shares_out,
        "mkt_cap_mn": mkt_cap,
        "total_debt_mn": latest_debt,
        "cash_mn": latest_cash,
        "rf": rf_rate,
        "beta": beta,
        "erp": erp,
        "ke": ke,
        "pre_tax_kd": pre_tax_kd,
        "tax_rate": eff_tax,
        "wacc": wacc,
        "defaults": {
            "rev_growth": base_growth,
            "ebitda_margin": base_ebitda_margin,
            "da_pct": base_da_pct,
            "capex_pct": base_capex_pct,
            "nwc_pct": base_nwc_pct,
            "terminal_g": 0.05 if bench_ticker == "^NSEI" else 0.03,
            "exit_multiple": 14.0,
        },
    }