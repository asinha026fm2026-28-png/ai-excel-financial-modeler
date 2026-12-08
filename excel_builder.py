from io import BytesIO
import openpyxl
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


def build_dcf_workbook(fin: dict, drivers: dict, active_scenario: int = 2) -> BytesIO:
    """Compile a 5-tab institutional DCF & Operating Model with native dynamic Excel formulas."""
    wb = openpyxl.Workbook()

    # Wall Street Styling Palette
    NAVY_HEADER = PatternFill("solid", fgColor="1B365D")
    SUB_HEADER = PatternFill("solid", fgColor="D9E1F2")
    ACCENT_FILL = PatternFill("solid", fgColor="F2F4F8")
    HIGHLIGHT_FILL = PatternFill("solid", fgColor="FFF2CC")

    FONT_HEADER = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    FONT_SUB = Font(name="Calibri", size=10, bold=True, color="1B365D")
    FONT_LABEL = Font(name="Calibri", size=10, bold=False, color="000000")
    FONT_BOLD = Font(name="Calibri", size=10, bold=True, color="000000")
    FONT_INPUT = Font(name="Calibri", size=10, bold=False, color="0000FF")     # Blue = Hardcoded Input
    FONT_INPUT_B = Font(name="Calibri", size=10, bold=True, color="0000FF")
    FONT_FORMULA = Font(name="Calibri", size=10, bold=False, color="000000")   # Black = Formula
    FONT_FORMULA_B = Font(name="Calibri", size=10, bold=True, color="000000")
    FONT_LINK = Font(name="Calibri", size=10, bold=False, color="008000")      # Green = Cross-Sheet Link

    THIN_SIDE = Side(style="thin", color="D9D9D9")
    TOP_THIN = Border(top=Side(style="thin", color="000000"))
    DOUBLE_BOTTOM = Border(top=Side(style="thin", color="000000"), bottom=Side(style="double", color="000000"))
    BOX_BORDER = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)

    FMT_NUM = "#,##0.0"
    FMT_PCT = "0.0%"
    FMT_PRICE = "#,##0.00"

    # Create all 5 tabs
    ws_ctrl = wb.active
    ws_ctrl.title = "Control_Panel"
    ws_model = wb.create_sheet("Operating_DCF_Model")
    ws_val = wb.create_sheet("DCF_Valuation")
    ws_sens = wb.create_sheet("Sensitivity_Matrix")
    ws_memo = wb.create_sheet("AI_Deal_Memo")

    for ws in [ws_ctrl, ws_model, ws_val, ws_sens, ws_memo]:
        ws.views.sheetView[0].showGridLines = True

    # =========================================================================
    # TAB 1: CONTROL_PANEL (Scenario Switcher, WACC & Operating Assumptions)
    # =========================================================================
    ws_ctrl["B2"] = f"{fin['name']} ({fin['ticker']}) — Control Panel & Assumptions"
    ws_ctrl["B2"].font = Font(name="Calibri", size=14, bold=True, color="1B365D")
    ws_ctrl["B3"] = f"All monetary figures in {fin['currency']} Millions (except per-share prices) | Blue = Input, Black = Formula, Green = Link"
    ws_ctrl["B3"].font = Font(name="Calibri", size=9, italic=True, color="595959")

    # Active Scenario Switch Box
    ws_ctrl["B5"] = "Active Scenario Switch (1=Bull, 2=Base, 3=Bear)"
    ws_ctrl["B5"].font = FONT_BOLD
    ws_ctrl["C5"] = active_scenario
    ws_ctrl["C5"].font = FONT_INPUT_B
    ws_ctrl["C5"].fill = HIGHLIGHT_FILL
    ws_ctrl["C5"].alignment = Alignment(horizontal="center")
    ws_ctrl["D5"] = '=CHOOSE(C5, "Bull Case", "Base Case", "Bear Case")'
    ws_ctrl["D5"].font = FONT_FORMULA_B

    # Operating Drivers Table (Rows 7-12)
    headers_ctrl = ["Operating Forecast Driver", "Bull (1)", "Base (2)", "Bear (3)", "Active Case"]
    for idx, h in enumerate(headers_ctrl, start=2):
        cell = ws_ctrl.cell(row=7, column=idx, value=h)
        cell.font = FONT_HEADER
        cell.fill = NAVY_HEADER
        cell.alignment = Alignment(horizontal="center" if idx > 2 else "left")

    driver_rows = [
        ("Revenue Growth Rate (%)", drivers["bull"]["rev_growth"], drivers["base"]["rev_growth"], drivers["bear"]["rev_growth"], "=CHOOSE($C$5, C8, D8, E8)", FMT_PCT, True),
        ("EBITDA Margin (%)", drivers["bull"]["ebitda_margin"], drivers["base"]["ebitda_margin"], drivers["bear"]["ebitda_margin"], "=CHOOSE($C$5, C9, D9, E9)", FMT_PCT, True),
        ("D&A (% of Revenue)", fin["defaults"]["da_pct"], fin["defaults"]["da_pct"], fin["defaults"]["da_pct"], "=CHOOSE($C$5, C10, D10, E10)", FMT_PCT, False),
        ("CapEx (% of Revenue)", drivers["bull"]["capex_pct_rev"], drivers["base"]["capex_pct_rev"], drivers["bear"]["capex_pct_rev"], "=CHOOSE($C$5, C11, D11, E11)", FMT_PCT, True),
        ("Net Working Capital (% of Rev)", fin["defaults"]["nwc_pct"], fin["defaults"]["nwc_pct"], fin["defaults"]["nwc_pct"], "=CHOOSE($C$5, C12, D12, E12)", FMT_PCT, False),
    ]

    for r_offset, (label, v_bull, v_base, v_bear, f_active, num_fmt, add_note) in enumerate(driver_rows):
        r = 8 + r_offset
        ws_ctrl.cell(row=r, column=2, value=label).font = FONT_LABEL
        for c_idx, val in enumerate([v_bull, v_base, v_bear], start=3):
            c = ws_ctrl.cell(row=r, column=c_idx, value=val)
            c.font = FONT_INPUT
            c.number_format = num_fmt
            if add_note and r_offset == 0:
                scen_key = ["bull", "base", "bear"][c_idx - 3]
                c.comment = Comment(drivers[scen_key]["rationale"], "AI Deal Analyst")
        c_act = ws_ctrl.cell(row=r, column=6, value=f_active)
        c_act.font = FONT_FORMULA_B
        c_act.number_format = num_fmt
        c_act.fill = ACCENT_FILL

    # WACC & Valuation Parameters (Rows 15-26)
    ws_ctrl.cell(row=15, column=2, value="CAPM WACC & Terminal Valuation Inputs").font = FONT_HEADER
    ws_ctrl.cell(row=15, column=2).fill = NAVY_HEADER
    ws_ctrl.cell(row=15, column=3, value="Value").font = FONT_HEADER
    ws_ctrl.cell(row=15, column=3).fill = NAVY_HEADER

    wacc_items = [
        ("Risk-Free Rate (10Y G-Sec / Treasury)", fin["rf"], FONT_INPUT, FMT_PCT),
        ("Equity Beta (2Y Weekly OLS)", fin["beta"], FONT_INPUT, FMT_PRICE),
        ("Equity Risk Premium (ERP)", fin["erp"], FONT_INPUT, FMT_PCT),
        ("Cost of Equity (Ke = Rf + Beta * ERP)", "=C16+C17*C18", FONT_FORMULA_B, FMT_PCT),
        ("Pre-Tax Cost of Debt (Kd)", fin["pre_tax_kd"], FONT_INPUT, FMT_PCT),
        ("Effective Corporate Tax Rate", fin["tax_rate"], FONT_INPUT, FMT_PCT),
        ("Current Share Price", fin["curr_price"], FONT_INPUT, FMT_PRICE),
        ("Diluted Shares Outstanding (Mn)", fin["shares_mn"], FONT_INPUT, FMT_NUM),
        ("Total Debt (Mn)", fin["total_debt_mn"], FONT_INPUT, FMT_NUM),
        ("Cash & Equivalents (Mn)", fin["cash_mn"], FONT_INPUT, FMT_NUM),
        ("Computed WACC", "=(C22*C23/(C22*C23+C24))*C19 + (C24/(C22*C23+C24))*C20*(1-C21)", FONT_FORMULA_B, FMT_PCT),
        ("Terminal Growth Rate (g)", fin["defaults"]["terminal_g"], FONT_INPUT, FMT_PCT),
        ("Terminal Exit EV/EBITDA Multiple", fin["defaults"]["exit_multiple"], FONT_INPUT, FMT_PRICE),
    ]
    for idx, (lbl, val, fnt, fmt) in enumerate(wacc_items):
        r = 16 + idx
        ws_ctrl.cell(row=r, column=2, value=lbl).font = FONT_BOLD if fnt == FONT_FORMULA_B else FONT_LABEL
        c = ws_ctrl.cell(row=r, column=3, value=val)
        c.font = fnt
        c.number_format = fmt
        if fnt == FONT_FORMULA_B:
            c.fill = ACCENT_FILL

    # =========================================================================
    # TAB 2: OPERATING_DCF_MODEL (Historical + 5-Year Dynamic UFCF Schedule)
    # =========================================================================
    ws_model["B2"] = f"{fin['name']} ({fin['ticker']}) — Operating Forecast & Unlevered Free Cash Flow"
    ws_model["B2"].font = Font(name="Calibri", size=13, bold=True, color="1B365D")

    hist_n = len(fin["years"])
    last_hist_yr = int(fin["years"][-1])
    proj_years = [f"{last_hist_yr + i}E" for i in range(1, 6)]
    all_headers = ["Line Item (" + fin["currency"] + " Mn)"] + [f"{y}A" for y in fin["years"]] + proj_years

    for idx, h in enumerate(all_headers, start=2):
        cell = ws_model.cell(row=4, column=idx, value=h)
        cell.font = FONT_HEADER
        cell.fill = NAVY_HEADER
        cell.alignment = Alignment(horizontal="right" if idx > 2 else "left")

    row_labels = [
        (5, "Revenue", True),
        (6, "  YoY Growth (%)", False),
        (7, "EBITDA", True),
        (8, "  EBITDA Margin (%)", False),
        (9, "Less: Depreciation & Amortization (D&A)", False),
        (10, "EBIT (Operating Income)", True),
        (11, "Less: Cash Taxes on EBIT", False),
        (12, "NOPAT (Net Operating Profit After Tax)", True),
        (13, "Plus: D&A", False),
        (14, "Less: Capital Expenditures (CapEx)", False),
        (15, "Net Working Capital (NWC)", False),
        (16, "Less: Change in NWC", False),
        (17, "Unlevered Free Cash Flow (UFCF)", True),
    ]
    for r, lbl, is_bold in row_labels:
        cell = ws_model.cell(row=r, column=2, value=lbl)
        cell.font = FONT_BOLD if is_bold else FONT_LABEL

    # Populate Historical Columns (Columns C to C + hist_n - 1)
    for i in range(hist_n):
        col = 3 + i
        col_ltr = get_column_letter(col)
        prev_ltr = get_column_letter(col - 1)

        c_rev = ws_model.cell(row=5, column=col, value=fin["revenue"][i])
        c_rev.font = FONT_INPUT_B
        c_rev.number_format = FMT_NUM

        if i > 0:
            c_g = ws_model.cell(row=6, column=col, value=f"=({col_ltr}5-{prev_ltr}5)/{prev_ltr}5")
            c_g.font = FONT_FORMULA
            c_g.number_format = FMT_PCT

        c_ebitda = ws_model.cell(row=7, column=col, value=fin["ebitda"][i])
        c_ebitda.font = FONT_INPUT_B
        c_ebitda.number_format = FMT_NUM

        c_m = ws_model.cell(row=8, column=col, value=f"={col_ltr}7/{col_ltr}5")
        c_m.font = FONT_FORMULA
        c_m.number_format = FMT_PCT

        c_da = ws_model.cell(row=9, column=col, value=fin["da"][i])
        c_da.font = FONT_INPUT
        c_da.number_format = FMT_NUM

        c_ebit = ws_model.cell(row=10, column=col, value=f"={col_ltr}7-{col_ltr}9")
        c_ebit.font = FONT_FORMULA_B
        c_ebit.number_format = FMT_NUM

        c_tax = ws_model.cell(row=11, column=col, value=f"=MAX(0, {col_ltr}10*Control_Panel!$C$21)")
        c_tax.font = FONT_FORMULA
        c_tax.number_format = FMT_NUM

        c_nopat = ws_model.cell(row=12, column=col, value=f"={col_ltr}10-{col_ltr}11")
        c_nopat.font = FONT_FORMULA_B
        c_nopat.number_format = FMT_NUM

        c_da2 = ws_model.cell(row=13, column=col, value=f"={col_ltr}9")
        c_da2.font = FONT_FORMULA
        c_da2.number_format = FMT_NUM

        c_capex = ws_model.cell(row=14, column=col, value=fin["capex"][i])
        c_capex.font = FONT_INPUT
        c_capex.number_format = FMT_NUM

        c_nwc = ws_model.cell(row=15, column=col, value=fin["nwc"][i])
        c_nwc.font = FONT_INPUT
        c_nwc.number_format = FMT_NUM

        if i > 0:
            c_dnwc = ws_model.cell(row=16, column=col, value=f"={col_ltr}15-{prev_ltr}15")
            c_dnwc.font = FONT_FORMULA
            c_dnwc.number_format = FMT_NUM

            c_ufcf = ws_model.cell(row=17, column=col, value=f"={col_ltr}12+{col_ltr}13-{col_ltr}14-{col_ltr}16")
            c_ufcf.font = FONT_FORMULA_B
            c_ufcf.number_format = FMT_NUM
            c_ufcf.border = DOUBLE_BOTTOM

    # Populate 5 Projected Columns (Driven dynamically by Control_Panel!$F$8:$F$12)
    first_proj_col = 3 + hist_n
    last_proj_col = first_proj_col + 4

    for step in range(5):
        col = first_proj_col + step
        col_ltr = get_column_letter(col)
        prev_ltr = get_column_letter(col - 1)

        c_g = ws_model.cell(row=6, column=col, value="=Control_Panel!$F$8")
        c_g.font = FONT_LINK
        c_g.number_format = FMT_PCT

        c_rev = ws_model.cell(row=5, column=col, value=f"={prev_ltr}5*(1+{col_ltr}6)")
        c_rev.font = FONT_FORMULA_B
        c_rev.number_format = FMT_NUM

        c_m = ws_model.cell(row=8, column=col, value="=Control_Panel!$F$9")
        c_m.font = FONT_LINK
        c_m.number_format = FMT_PCT

        c_ebitda = ws_model.cell(row=7, column=col, value=f"={col_ltr}5*{col_ltr}8")
        c_ebitda.font = FONT_FORMULA_B
        c_ebitda.number_format = FMT_NUM

        c_da = ws_model.cell(row=9, column=col, value=f"={col_ltr}5*Control_Panel!$F$10")
        c_da.font = FONT_FORMULA
        c_da.number_format = FMT_NUM

        c_ebit = ws_model.cell(row=10, column=col, value=f"={col_ltr}7-{col_ltr}9")
        c_ebit.font = FONT_FORMULA_B
        c_ebit.number_format = FMT_NUM
        c_ebit.border = TOP_THIN

        c_tax = ws_model.cell(row=11, column=col, value=f"=MAX(0, {col_ltr}10*Control_Panel!$C$21)")
        c_tax.font = FONT_FORMULA
        c_tax.number_format = FMT_NUM

        c_nopat = ws_model.cell(row=12, column=col, value=f"={col_ltr}10-{col_ltr}11")
        c_nopat.font = FONT_FORMULA_B
        c_nopat.number_format = FMT_NUM
        c_nopat.border = TOP_THIN

        c_da2 = ws_model.cell(row=13, column=col, value=f"={col_ltr}9")
        c_da2.font = FONT_FORMULA
        c_da2.number_format = FMT_NUM

        c_capex = ws_model.cell(row=14, column=col, value=f"={col_ltr}5*Control_Panel!$F$11")
        c_capex.font = FONT_FORMULA
        c_capex.number_format = FMT_NUM

        c_nwc = ws_model.cell(row=15, column=col, value=f"={col_ltr}5*Control_Panel!$F$12")
        c_nwc.font = FONT_FORMULA
        c_nwc.number_format = FMT_NUM

        c_dnwc = ws_model.cell(row=16, column=col, value=f"={col_ltr}15-{prev_ltr}15")
        c_dnwc.font = FONT_FORMULA
        c_dnwc.number_format = FMT_NUM

        c_ufcf = ws_model.cell(row=17, column=col, value=f"={col_ltr}12+{col_ltr}13-{col_ltr}14-{col_ltr}16")
        c_ufcf.font = FONT_FORMULA_B
        c_ufcf.number_format = FMT_NUM
        c_ufcf.fill = ACCENT_FILL
        c_ufcf.border = DOUBLE_BOTTOM

    # =========================================================================
    # TAB 3: DCF_VALUATION (Perpetuity Growth & Exit Multiple Valuation Bridge)
    # =========================================================================
    ws_val["B2"] = f"{fin['name']} ({fin['ticker']}) — DCF Valuation Bridge"
    ws_val["B2"].font = Font(name="Calibri", size=13, bold=True, color="1B365D")

    p1_ltr = get_column_letter(first_proj_col)
    p5_ltr = get_column_letter(last_proj_col)

    val_headers = ["Valuation Component", "Perpetuity Growth Method", "Exit EV/EBITDA Method"]
    for idx, h in enumerate(val_headers, start=2):
        cell = ws_val.cell(row=4, column=idx, value=h)
        cell.font = FONT_HEADER
        cell.fill = NAVY_HEADER

    val_rows = [
        ("PV of 5-Year Explicit UFCF", f"=NPV(Control_Panel!C26, Operating_DCF_Model!{p1_ltr}17:{p5_ltr}17)", f"=NPV(Control_Panel!C26, Operating_DCF_Model!{p1_ltr}17:{p5_ltr}17)", FMT_NUM, False),
        ("Terminal Year UFCF / EBITDA", f"=Operating_DCF_Model!{p5_ltr}17*(1+Control_Panel!C27)", f"=Operating_DCF_Model!{p5_ltr}7", FMT_NUM, False),
        ("Undiscounted Terminal Value", "=C6/(Control_Panel!C26-Control_Panel!C27)", "=D6*Control_Panel!C28", FMT_NUM, False),
        ("PV of Terminal Value", "=C7/((1+Control_Panel!C26)^5)", "=D7/((1+Control_Panel!C26)^5)", FMT_NUM, False),
        ("Implied Enterprise Value (EV)", "=C5+C8", "=D5+D8", FMT_NUM, True),
        ("Less: Total Debt", "=-Control_Panel!C24", "=-Control_Panel!C24", FMT_NUM, False),
        ("Plus: Cash & Equivalents", "=Control_Panel!C25", "=Control_Panel!C25", FMT_NUM, False),
        ("Implied Equity Value", "=C9+C10+C11", "=D9+D10+D11", FMT_NUM, True),
        ("Diluted Shares Outstanding (Mn)", "=Control_Panel!C23", "=Control_Panel!C23", FMT_NUM, False),
        ("Implied Intrinsic Share Price", "=C12/C13", "=D12/D13", FMT_PRICE, True),
        ("Current Market Share Price", "=Control_Panel!C22", "=Control_Panel!C22", FMT_PRICE, False),
        ("Implied Upside / (Downside) %", "=(C14-C15)/C15", "=(D14-D15)/D15", FMT_PCT, True),
    ]

    for idx, (lbl, f_gordon, f_mult, fmt, is_bold) in enumerate(val_rows):
        r = 5 + idx
        ws_val.cell(row=r, column=2, value=lbl).font = FONT_BOLD if is_bold else FONT_LABEL
        for c_i, form in enumerate([f_gordon, f_mult], start=3):
            cell = ws_val.cell(row=r, column=c_i, value=form)
            cell.font = FONT_FORMULA_B if is_bold else FONT_FORMULA
            cell.number_format = fmt
            if is_bold:
                cell.fill = HIGHLIGHT_FILL if r in (14, 16) else ACCENT_FILL
                cell.border = DOUBLE_BOTTOM if r in (14, 16) else TOP_THIN

    # =========================================================================
    # TAB 4: SENSITIVITY_MATRIX (Live 2D Formula Grid: WACC vs Terminal Growth)
    # =========================================================================
    ws_sens["B2"] = f"{fin['name']} ({fin['ticker']}) — Implied Share Price Sensitivity (WACC vs. Terminal Growth)"
    ws_sens["B2"].font = Font(name="Calibri", size=13, bold=True, color="1B365D")

    ws_sens["B4"] = "WACC \\ Terminal g"
    ws_sens["B4"].font = FONT_HEADER
    ws_sens["B4"].fill = NAVY_HEADER

    g_offsets = [-0.010, -0.005, 0.0, 0.005, 0.010]
    wacc_offsets = [-0.015, -0.0075, 0.0, 0.0075, 0.015]

    for j, g_off in enumerate(g_offsets):
        col = 3 + j
        cell = ws_sens.cell(row=4, column=col, value=f"=Control_Panel!$C$27+({g_off})")
        cell.font = FONT_HEADER
        cell.fill = NAVY_HEADER
        cell.number_format = FMT_PCT

    for i, w_off in enumerate(wacc_offsets):
        r = 5 + i
        w_cell = ws_sens.cell(row=r, column=2, value=f"=Control_Panel!$C$26+({w_off})")
        w_cell.font = FONT_SUB
        w_cell.fill = SUB_HEADER
        w_cell.number_format = FMT_PCT

        for j in range(len(g_offsets)):
            col = 3 + j
            g_ltr = get_column_letter(col)
            # Dynamic closed-form DCF valuation cell referencing Operating_DCF_Model UFCF stream
            formula = (
                f"=((NPV($B{r}, Operating_DCF_Model!${p1_ltr}$17:${p5_ltr}$17) + "
                f"(Operating_DCF_Model!${p5_ltr}$17*(1+{g_ltr}$4)/($B{r}-{g_ltr}$4))/((1+$B{r})^5)) "
                f"- Control_Panel!$C$24 + Control_Panel!$C$25) / Control_Panel!$C$23"
            )
            c = ws_sens.cell(row=r, column=col, value=formula)
            c.font = FONT_FORMULA_B if (i == 2 and j == 2) else FONT_FORMULA
            c.number_format = FMT_PRICE
            c.border = BOX_BORDER
            if i == 2 and j == 2:
                c.fill = HIGHLIGHT_FILL

    # =========================================================================
    # TAB 5: AI_DEAL_MEMO (Executive Summary, Catalysts & Risks)
    # =========================================================================
    ws_memo["B2"] = f"Investment Banking Deal Memo — {fin['name']} ({fin['ticker']})"
    ws_memo["B2"].font = Font(name="Calibri", size=14, bold=True, color="1B365D")

    ws_memo["B4"] = "Executive Valuation & Operating Summary"
    ws_memo["B4"].font = FONT_HEADER
    ws_memo["B4"].fill = NAVY_HEADER
    ws_memo["B5"] = drivers["executive_summary"]
    ws_memo["B5"].font = FONT_LABEL
    ws_memo["B5"].alignment = Alignment(wrap_text=True, vertical="top")
    ws_memo.row_dimensions[5].height = 54

    ws_memo["B7"] = "Key Upside Catalysts"
    ws_memo["B7"].font = FONT_HEADER
    ws_memo["B7"].fill = NAVY_HEADER
    for idx, item in enumerate(drivers["key_catalysts"], start=8):
        ws_memo.cell(row=idx, column=2, value=f"• {item}").font = FONT_LABEL

    ws_memo["B12"] = "Key Downside Risks & Model Sensitivities"
    ws_memo["B12"].font = FONT_HEADER
    ws_memo["B12"].fill = NAVY_HEADER
    for idx, item in enumerate(drivers["key_risks"], start=13):
        ws_memo.cell(row=idx, column=2, value=f"• {item}").font = FONT_LABEL

    # Auto-adjust column widths cleanly across all sheets
    for ws in [ws_ctrl, ws_model, ws_val, ws_sens, ws_memo]:
        for col in ws.columns:
            col_ltr = get_column_letter(col[0].column)
            max_len = max((len(str(cell.value or "")) for cell in col if not str(cell.value or "").startswith("=")), default=12)
            ws.column_dimensions[col_ltr].width = min(max(max_len + 5, 14), 52)
    ws_memo.column_dimensions["B"].width = 95

    buf = BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf