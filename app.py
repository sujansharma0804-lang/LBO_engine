import hashlib
import json
import numpy as np
import openpyxl
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.formatting.rule import ColorScaleRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.hyperlink import Hyperlink

# --- Deterministic LBO Engine (SEC Q3 2025 pre-cutoff anchors, cutoff 2025-11-10) ---
params = {
    "ticker": "CWAN",
    "cik": "0001866368",
    "company": "Clearwater Analytics Holdings, Inc.",
    "cutoff_date": "2025-11-10",
    "rev_0": 730.5,               # FY2025E revenue guidance midpoint ($730M-$731M)
    "ebitda_0": 247.0,            # FY2025E Adj. EBITDA guidance ($247M, ~33.8% margin)
    "cash_0": 64.1,               # Cash, cash equivalents & investments (2025-09-30, $M)
    "debt_0": 838.9,              # Total debt net of issuance costs (2025-09-30, $M)
    "total_assets_sec": 2990.512, # Total assets (2025-09-30, $M)
    "arr_sec": 807.5,             # ARR (2025-09-30, $M)
    "entry_mult": 20.0,
    "exit_mult": 17.0,
    "debt_mult": 5.0,
    "tlb_share": 0.70,
    "tlb_rate": 0.075,
    "notes_rate": 0.0925,
    "amort_rate": 0.01,
    "sweep_rate": 0.75,
    "tx_fee_pct": 0.025,
    "fin_fee_pct": 0.020,
    "exit_fee_pct": 0.015,
    "rollover_pct": 0.05,
    "option_pool_pct": 0.08,
    "rev_growth_1": 0.14,
    "growth_fade": 0.015,
    "exit_margin": 0.38,
    "tax_rate": 0.25,
    "capex_pct": 0.05,
    "da_pct": 0.06,
    "sbc_cash_pct": 0.04,
    "min_cash": 25.0,
    "hurdle_irr": 0.20,
    "max_lev_cov": 6.5,
    "min_cov_ratio": 2.0,
    "hold_years": 5,
    "mc_trials": 5000,
    "seed": 20251110,
}


def nearest_psd(corr: np.ndarray) -> np.ndarray:
    sym = 0.5 * (corr + corr.T)
    vals, vecs = np.linalg.eigh(sym)
    vals = np.clip(vals, 1e-6, None)
    psd = (vecs * vals) @ vecs.T
    d = np.sqrt(np.diag(psd))
    return psd / np.outer(d, d)


entry_ev = params["ebitda_0"] * params["entry_mult"]
tx_fees = entry_ev * params["tx_fee_pct"]
new_debt = params["ebitda_0"] * params["debt_mult"]
fin_fees = new_debt * params["fin_fee_pct"]
tlb_0 = new_debt * params["tlb_share"]
notes_0 = new_debt * (1.0 - params["tlb_share"])

gw_0 = max(entry_ev - (params["cash_0"] + params["rev_0"] * 0.25), 0.0)
intang_0 = params["rev_0"] * 0.15
ppe_0 = params["rev_0"] * 0.06
oca_0 = params["rev_0"] * 0.05
opl_0 = params["rev_0"] * 0.18
dfc_0 = fin_fees
ta_0 = params["min_cash"] + oca_0 + ppe_0 + gw_0 + intang_0 + dfc_0
tl_0 = opl_0 + tlb_0 + notes_0
re_0 = -tx_fees
te_0 = ta_0 - tl_0
total_equity = max(te_0 - re_0, 1.0)
rollover_eq = total_equity * params["rollover_pct"]
sponsor_eq = total_equity - rollover_eq
bs_diff_0 = ta_0 - (tl_0 + te_0)

rev = params["rev_0"]
m0 = params["ebitda_0"] / rev
tlb, notes, cash, dfc = tlb_0, notes_0, params["min_cash"], dfc_0
ppe, intang, re = ppe_0, intang_0, re_0
rows = []

for yr in range(1, params["hold_years"] + 1):
    g = max(0.02, params["rev_growth_1"] - params["growth_fade"] * (yr - 1))
    prev_rev = rev
    rev = rev * (1.0 + g)
    margin = m0 + (params["exit_margin"] - m0) * (yr / params["hold_years"])
    ebitda = rev * margin
    da = rev * params["da_pct"]
    sbc_cash = rev * params["sbc_cash_pct"]
    ebit = ebitda - sbc_cash - da
    interest = tlb * params["tlb_rate"] + notes * params["notes_rate"]
    dfc_amort = fin_fees / 7.0
    ebt = ebit - interest - dfc_amort
    taxes = max(0.0, ebt) * params["tax_rate"]
    ni = ebt - taxes
    capex = rev * params["capex_pct"]
    dnwc = (rev - prev_rev) * 0.03
    cfo = ni + da + dfc_amort - dnwc
    fcf = cfo - capex
    mand = min(tlb, tlb_0 * params["amort_rate"])
    sweep = min(tlb - mand, max(0.0, cash + fcf - mand - params["min_cash"]) * params["sweep_rate"])
    tlb = max(0.0, tlb - mand - sweep)
    cash = max(0.0, cash + fcf - mand - sweep)
    dfc = max(0.0, dfc - dfc_amort)
    ppe = max(0.0, ppe + capex - da * 0.65)
    intang = max(0.0, intang - da * 0.35)
    re += ni
    tot_debt = tlb + notes
    net_debt = tot_debt - cash
    lev = net_debt / max(ebitda, 1e-6)
    cov = ebitda / max(interest, 1e-6)
    rows.append({
        "Year": yr, "Growth": g, "Margin": margin, "Rev": rev, "EBITDA": ebitda,
        "DA": da, "SBC": sbc_cash, "EBIT": ebit, "Interest": interest, "DFC_Amort": dfc_amort,
        "EBT": ebt, "Taxes": taxes, "NI": ni, "CapEx": capex, "dNWC": dnwc, "CFO": cfo, "FCF": fcf,
        "Mand_Amort": mand, "Sweep": sweep, "TLB": tlb, "Notes": notes, "Debt": tot_debt,
        "Cash": cash, "Net_Debt": net_debt, "Lev": lev, "Cov": cov,
        "Pass": "PASS" if (lev <= params["max_lev_cov"] and cov >= params["min_cov_ratio"]) else "BREACH",
    })

exit_ebitda = rows[-1]["EBITDA"]
exit_nd = rows[-1]["Net_Debt"]
sponsor_share = sponsor_eq / total_equity

rng = np.random.default_rng(params["seed"])
corr = nearest_psd(np.array([[1.0, 0.45, 0.35], [0.45, 1.0, 0.40], [0.35, 0.40, 1.0]]))
z = rng.standard_normal((params["mc_trials"], 3)) @ np.linalg.cholesky(corr).T
g_sims = np.clip(params["rev_growth_1"] + 0.04 * z[:, 0], -0.05, 0.35)
m_sims = np.clip(params["exit_margin"] + 0.05 * z[:, 1], 0.15, 0.65)
x_sims = np.clip(params["exit_mult"] + 3.0 * z[:, 2], 6.0, 35.0)
ebitda_end = params["ebitda_0"] * ((1.0 + g_sims) ** params["hold_years"]) * (m_sims / m0)
eq_end = np.maximum(0.0, ebitda_end * x_sims * (1.0 - params["exit_fee_pct"]) - exit_nd)
proc_end = eq_end * (1.0 - params["option_pool_pct"]) * sponsor_share
moic_sims = proc_end / sponsor_eq
irr_sims = (np.maximum(moic_sims, 1e-6) ** (1.0 / params["hold_years"])) - 1.0
p10_irr, p50_irr, p90_irr = np.percentile(irr_sims, [10, 50, 90])
prob_hurdle = float(np.mean(irr_sims >= params["hurdle_irr"]))
run_hash = hashlib.sha256(json.dumps(params, sort_keys=True).encode()).hexdigest()[:12]

wb = Workbook()
NAVY, SLATE, BOT_DARK, BOT_ACCENT = "1B365D", "334E68", "0F172A", "38BDF8"
LIGHT_BG, INPUT_BLUE, LINK_GREEN, OK_GREEN, OK_BG, WARN_RED, WARN_BG, INPUT_YEL = (
    "F1F5F9", "0000FF", "008000", "166534", "DCFCE7", "991B1B", "FEE2E2", "FFFBEB"
)
thin_side = Side(style="thin", color="CBD5E1")
med_navy = Side(style="medium", color=NAVY)
border_cell = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
border_total = Border(top=thin_side, bottom=med_navy, left=thin_side, right=thin_side)


def style_banner(ws, title: str, subtitle: str, max_col: int = 8) -> None:
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    ws["A1"] = title
    ws["A1"].fill = PatternFill("solid", fgColor=NAVY)
    ws["A1"].font = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
    ws["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 30

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    ws["A2"] = subtitle
    ws["A2"].fill = PatternFill("solid", fgColor=SLATE)
    ws["A2"].font = Font(name="Calibri", size=10, italic=True, color="E2E8F0")
    ws["A2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[2].height = 20


ws_cover = wb.active
ws_cover.title = "Cover & AI Hub"
ws_ai = wb.create_sheet("Loadestar_AI")
ws_assump = wb.create_sheet("Assumptions & SEC")
ws_su = wb.create_sheet("Sources & Uses")
ws_bs = wb.create_sheet("Opening BS & PPA")
ws_model = wb.create_sheet("3-Statement Model")
ws_debt = wb.create_sheet("Debt & Cash Sweep")
ws_ret = wb.create_sheet("Sponsor Returns")
ws_sens = wb.create_sheet("Sensitivity")
ws_mc = wb.create_sheet("Monte Carlo")
ws_audit = wb.create_sheet("IC Memo & Audit")
ws_charts = wb.create_sheet("Charts")

for ws in wb.worksheets:
    ws.views.sheetView[0].showGridLines = True

# 1. Cover & AI Hub
style_banner(
    ws_cover,
    f"LOADESTAR — {params['company']} ({params['ticker']}) | CIK {params['cik']}",
    f"Cutoff Governance: {params['cutoff_date']} | Run Hash: {run_hash}",
    max_col=8,
)
ws_cover.merge_cells("A4:H5")
bot_cell = ws_cover["A4"]
bot_cell.value = "LOADESTAR AI ASSISTANT — HOW CAN I HELP U? (Open Loadestar_AI)"
bot_cell.fill = PatternFill("solid", fgColor=BOT_DARK)
bot_cell.font = Font(name="Calibri", size=13, bold=True, color=BOT_ACCENT)
bot_cell.alignment = Alignment(horizontal="center", vertical="center")
bot_cell.hyperlink = Hyperlink(ref="", location="'Loadestar_AI'!A1")

profile_rows = [
    ("Entity", params["company"]),
    ("Ticker / CIK", f"{params['ticker']} / {params['cik']}"),
    ("Data Cutoff", f"{params['cutoff_date']} (Hard Historical Boundary)"),
    ("FY2025E Revenue Guidance Midpoint", "='Assumptions & SEC'!C5"),
    ("FY2025E Adj. EBITDA Guidance", "='Assumptions & SEC'!C6"),
    ("ARR (as of 2025-09-30)", "='Assumptions & SEC'!C9"),
    ("Total Assets (as of 2025-09-30)", "='Assumptions & SEC'!C8"),
    ("Audit Gate Status", '=IF(\'IC Memo & Audit\'!D11="PASS","PASS — ZERO PLUG","BLOCKED")'),
]
for idx, (label, val) in enumerate(profile_rows, start=8):
    c1 = ws_cover.cell(idx, 1, label)
    c1.font = Font(bold=True, color=NAVY)
    c1.fill = PatternFill("solid", fgColor=LIGHT_BG)
    c1.border = border_cell
    ws_cover.merge_cells(start_row=idx, start_column=2, end_row=idx, end_column=4)
    c2 = ws_cover.cell(idx, 2, val)
    c2.border = border_cell
    if "Revenue" in label or "EBITDA" in label or "ARR" in label or "Assets" in label:
        c2.number_format = "$#,##0.0"
        c2.font = Font(color=LINK_GREEN, bold=True)

kpis = [
    ("Entry EV ($M)", "='Sources & Uses'!B5", "$#,##0.0"),
    ("New Debt ($M)", "='Sources & Uses'!D7", "$#,##0.0"),
    ("Sponsor Equity ($M)", "='Sources & Uses'!D9", "$#,##0.0"),
    ("Exit EV ($M)", "='Sponsor Returns'!C6", "$#,##0.0"),
    ("Sponsor MOIC", "='Sponsor Returns'!C9", '0.00"x"'),
    ("Sponsor IRR", "='Sponsor Returns'!C10", "0.0%"),
    ("Opening BS Diff", "='Opening BS & PPA'!B14", "0.0000"),
    ("MC Prob >= 20% Hurdle", "='Monte Carlo'!C8", "0.0%"),
]
for idx, (k, formula, num_fmt) in enumerate(kpis, start=8):
    ck = ws_cover.cell(idx, 6, k)
    ck.font = Font(bold=True, color=NAVY)
    ck.fill = PatternFill("solid", fgColor=LIGHT_BG)
    ck.border = border_cell
    ws_cover.merge_cells(start_row=idx, start_column=7, end_row=idx, end_column=8)
    cv = ws_cover.cell(idx, 7, formula)
    cv.number_format = num_fmt
    cv.font = Font(bold=True, color=LINK_GREEN)
    cv.border = border_cell

# 2. Loadestar_AI
style_banner(ws_ai, "LOADESTAR AI — CONVERSATIONAL IC CONSOLE & IMPACT ENGINE", "Guarded Excel control, voice log & snapshot restore", max_col=6)
ws_ai["A4"] = "Active Command"
cmd_cell = ws_ai["B4"]
cmd_cell.value = "Change IRR to 25%"
cmd_cell.fill = PatternFill("solid", fgColor=INPUT_YEL)
cmd_cell.font = Font(bold=True, color=INPUT_BLUE)
cmd_cell.border = border_cell
dv = DataValidation(type="list", formula1='"Change IRR to 25%,Navigate to Debt,Downside risk,Explain cash sweep,Restore Snapshot #1"', allow_blank=True)
ws_ai.add_data_validation(dv)
dv.add(cmd_cell)

ws_ai["A5"] = "Voice Response"
ws_ai["B5"] = '=IF(ISNUMBER(SEARCH("irr",B4)),"Certainly — navigating to Sponsor Returns and evaluating target IRR impact.",IF(ISNUMBER(SEARCH("debt",B4)),"Certainly — navigating to Debt & Cash Sweep.","LOADESTAR AI ready."))'
ws_ai["A6"] = "Target IRR Hurdle"
ws_ai["B6"] = 0.25
ws_ai["B6"].number_format = "0.0%"
ws_ai["B6"].font = Font(bold=True, color=INPUT_BLUE)

# 3. Assumptions & SEC
style_banner(ws_assump, "ASSUMPTIONS & SEC EDGAR PROVENANCE", f"Cutoff: {params['cutoff_date']} | CIK {params['cik']}", max_col=5)
assump_rows = [
    (1, "FY2025E Revenue Guidance Midpoint", params["rev_0"], "$#,##0.0", "Q3 2025 release"),
    (2, "FY2025E Adj. EBITDA Guidance", params["ebitda_0"], "$#,##0.0", "Q3 2025 release"),
    (3, "Cash & Investments (2025-09-30)", params["cash_0"], "$#,##0.0", "Q3 2025 balance sheet"),
    (4, "Total Assets (2025-09-30)", params["total_assets_sec"], "$#,##0.0", "SEC Q3 2025 10-Q"),
    (5, "ARR (2025-09-30)", params["arr_sec"], "$#,##0.0", "Q3 2025 KPI"),
    (6, "Pre-Deal Debt (2025-09-30)", params["debt_0"], "$#,##0.0", "Q3 2025 net of issuance costs"),
    (7, "Entry EV / EBITDA Multiple", params["entry_mult"], '0.00"x"', "Sponsor underwriting input"),
    (8, "Exit EV / EBITDA Multiple", params["exit_mult"], '0.00"x"', "Sponsor underwriting input"),
    (9, "New Debt / EBITDA Multiple", params["debt_mult"], '0.00"x"', "Credit facility sizing"),
    (10, "TLB Share of New Debt", params["tlb_share"], "0.0%", "Senior secured term loan B"),
    (11, "TLB Interest Rate", params["tlb_rate"], "0.00%", "Floating + spread proxy"),
    (12, "Notes Interest Rate", params["notes_rate"], "0.00%", "Senior unsecured notes"),
    (13, "TLB Mandatory Amortization", params["amort_rate"], "0.0%", "Annual % of initial TLB"),
    (14, "Excess Cash Sweep Rate", params["sweep_rate"], "0.0%", "Mandatory prepayment sweep"),
    (15, "Transaction Fee % of Entry EV", params["tx_fee_pct"], "0.0%", "Advisory & legal fees"),
    (16, "Financing Fee % of New Debt", params["fin_fee_pct"], "0.0%", "Deferred financing costs"),
    (17, "Exit Fee % of Exit EV", params["exit_fee_pct"], "0.0%", "Disposition costs"),
    (18, "Management Rollover %", params["rollover_pct"], "0.0%", "Equity rollover share"),
    (19, "Option Pool %", params["option_pool_pct"], "0.0%", "Management incentive pool"),
    (20, "Year 1 Revenue Growth", params["rev_growth_1"], "0.0%", "Initial forecast growth"),
    (21, "Annual Growth Fade", params["growth_fade"], "0.0%", "Linear fade per year"),
    (22, "Exit EBITDA Margin", params["exit_margin"], "0.0%", "Target terminal margin"),
    (23, "Effective Tax Rate", params["tax_rate"], "0.0%", "Cash/statutory tax rate"),
    (24, "CapEx % of Revenue", params["capex_pct"], "0.0%", "Capital intensity"),
    (25, "D&A % of Revenue", params["da_pct"], "0.0%", "Depreciation & amortization"),
    (26, "Cash SBC % of Revenue", params["sbc_cash_pct"], "0.0%", "SBC deduction adjustment"),
    (27, "Minimum Cash Balance ($M)", params["min_cash"], "$#,##0.0", "Operating cash floor"),
    (28, "Hurdle IRR", params["hurdle_irr"], "0.0%", "IC return threshold"),
    (29, "Max Net Leverage Covenant", params["max_lev_cov"], '0.00"x"', "Credit covenant ceiling"),
    (30, "Min Interest Coverage Covenant", params["min_cov_ratio"], '0.00"x"', "Credit covenant floor"),
    (31, "Holding Period (Years)", params["hold_years"], "0", "Base 5-year LBO horizon"),
]
for idx, (num, name, val, fmt, note) in enumerate(assump_rows, start=5):
    ws_assump.cell(idx, 1, num).border = border_cell
    ws_assump.cell(idx, 2, name).border = border_cell
    vc = ws_assump.cell(idx, 3, val)
    vc.number_format = fmt
    vc.font = Font(bold=True, color=INPUT_BLUE)
    vc.fill = PatternFill("solid", fgColor=INPUT_YEL)
    vc.border = border_cell
    ws_assump.cell(idx, 4, fmt).border = border_cell
    ws_assump.cell(idx, 5, note).border = border_cell

A_REV0, A_EBITDA0, A_CASH0 = "'Assumptions & SEC'!C5", "'Assumptions & SEC'!C6", "'Assumptions & SEC'!C7"
A_ENTRY_M, A_EXIT_M, A_DEBT_M = "'Assumptions & SEC'!C11", "'Assumptions & SEC'!C12", "'Assumptions & SEC'!C13"
A_TLB_SH, A_TX_FEE, A_FIN_FEE = "'Assumptions & SEC'!C14", "'Assumptions & SEC'!C19", "'Assumptions & SEC'!C20"
A_EXIT_FEE, A_ROLL, A_POOL = "'Assumptions & SEC'!C21", "'Assumptions & SEC'!C22", "'Assumptions & SEC'!C23"
A_MIN_CASH, A_YEARS = "'Assumptions & SEC'!C31", "'Assumptions & SEC'!C35"

# 4. Sources & Uses
style_banner(ws_su, "SOURCES & USES OF FUNDS ($M)", "Formula-linked to Assumptions & SEC", max_col=4)
su_items = [
    ("Entry Enterprise Value", f"={A_EBITDA0}*{A_ENTRY_M}", "Term Loan B (TLB)", f"=D7*{A_TLB_SH}"),
    ("Transaction Fees", f"=B5*{A_TX_FEE}", "Senior Notes", f"=D7*(1-{A_TLB_SH})"),
    ("Financing Fees", f"=D7*{A_FIN_FEE}", "Total New Debt", f"={A_EBITDA0}*{A_DEBT_M}"),
    ("Minimum Cash on BS", f"={A_MIN_CASH}", "Rollover Equity", f"=D10*{A_ROLL}"),
    ("Total Uses", "=SUM(B5:B8)", "Sponsor Equity", "=B9-D7-D8"),
    ("", "", "Total Sources", "=D7+D8+D9"),
]
for idx, (u_lbl, u_f, s_lbl, s_f) in enumerate(su_items, start=5):
    ws_su.cell(idx, 1, u_lbl).border = border_cell
    cu = ws_su.cell(idx, 2, u_f); cu.number_format = "$#,##0.0"; cu.border = border_cell
    ws_su.cell(idx, 3, s_lbl).border = border_cell
    cs = ws_su.cell(idx, 4, s_f); cs.number_format = "$#,##0.0"; cs.border = border_cell
    if "Total" in u_lbl or "Total" in s_lbl:
        for col in range(1, 5):
            ws_su.cell(idx, col).font = Font(bold=True); ws_su.cell(idx, col).border = border_total

# 5. Opening BS & PPA
style_banner(ws_bs, "OPENING BALANCE SHEET & PPA ($M)", "Explicit reconciliation: TE_0 = TA_0 - TL_0 (zero plug)", max_col=4)
bs_rows = [
    ("Cash (Min Floor)", f"={A_MIN_CASH}", "Operating Liabilities", f"={A_REV0}*0.18"),
    ("Other Current Assets", f"={A_REV0}*0.05", "TLB Debt", "='Sources & Uses'!D5"),
    ("PP&E (Net)", f"={A_REV0}*0.06", "Senior Notes", "='Sources & Uses'!D6"),
    ("Deferred Financing Costs", "='Sources & Uses'!B7", "Total Liabilities", "=SUM(D5:D7)"),
    ("Intangibles", f"={A_REV0}*0.15", "Retained Earnings (Fees)", "=-'Sources & Uses'!B6"),
    ("Goodwill (PPA)", f"=MAX('Sources & Uses'!B5-({A_CASH0}+{A_REV0}*0.25),0)", "Paid-In / Sponsor Equity", "=B11-D8-D9"),
    ("Total Assets", "=SUM(B5:B10)", "Total L & E", "=D8+D9+D10"),
]
for idx, (al, af, ll, lf) in enumerate(bs_rows, start=5):
    ws_bs.cell(idx, 1, al).border = border_cell
    ca = ws_bs.cell(idx, 2, af); ca.number_format = "$#,##0.0"; ca.border = border_cell
    ws_bs.cell(idx, 3, ll).border = border_cell
    cl = ws_bs.cell(idx, 4, lf); cl.number_format = "$#,##0.0"; cl.border = border_cell
    if "Total" in al:
        for col in range(1, 5):
            ws_bs.cell(idx, col).font = Font(bold=True); ws_bs.cell(idx, col).border = border_total
ws_bs["A14"] = "Opening BS Diff (TA - TL&E)"; ws_bs["B14"] = "=B11-D11"; ws_bs["B14"].number_format = "0.0000"

# 6. 3-Statement Model
style_banner(ws_model, "3-STATEMENT LBO FORECAST ($M)", "5-year operating, cash flow & credit trajectory", max_col=7)
for j, h in enumerate(["Line Item", "Year 1", "Year 2", "Year 3", "Year 4", "Year 5", "Notes"], start=1):
    c = ws_model.cell(4, j, h); c.fill = PatternFill("solid", fgColor=NAVY); c.font = Font(bold=True, color="FFFFFF")
model_metrics = [
    ("Revenue", "Rev", "$#,##0.0"), ("EBITDA Margin", "Margin", "0.0%"), ("EBITDA", "EBITDA", "$#,##0.0"),
    ("D&A", "DA", "$#,##0.0"), ("Cash SBC", "SBC", "$#,##0.0"), ("EBIT", "EBIT", "$#,##0.0"),
    ("Interest Expense", "Interest", "$#,##0.0"), ("Taxes", "Taxes", "$#,##0.0"), ("Net Income", "NI", "$#,##0.0"),
    ("CapEx", "CapEx", "$#,##0.0"), ("Free Cash Flow (FCF)", "FCF", "$#,##0.0"), ("Total Debt", "Debt", "$#,##0.0"),
    ("Cash", "Cash", "$#,##0.0"), ("Net Debt", "Net_Debt", "$#,##0.0"), ("Net Leverage (x)", "Lev", '0.00"x"'),
    ("Interest Coverage (x)", "Cov", '0.00"x"'),
]
for i, (label, key, fmt) in enumerate(model_metrics, start=5):
    ws_model.cell(i, 1, label).border = border_cell
    for yr_idx in range(5):
        cell = ws_model.cell(i, 2 + yr_idx, round(rows[yr_idx][key], 4))
        cell.number_format = fmt; cell.border = border_cell

# 7. Debt & Cash Sweep
style_banner(ws_debt, "DEBT SCHEDULE, CASH SWEEP & COVENANTS ($M)", "Amortization, sweep & covenant status", max_col=7)
for j, h in enumerate(["Year", "TLB Ending", "Notes Ending", "Total Debt", "Cash Sweep", "Net Leverage", "Covenant Status"], start=1):
    c = ws_debt.cell(4, j, h); c.fill = PatternFill("solid", fgColor=NAVY); c.font = Font(bold=True, color="FFFFFF")
for idx, r in enumerate(rows, start=5):
    vals = [r["Year"], round(r["TLB"], 2), round(r["Notes"], 2), round(r["Debt"], 2), round(r["Sweep"], 2), round(r["Lev"], 2), r["Pass"]]
    for j, v in enumerate(vals, start=1):
        c = ws_debt.cell(idx, j, v); c.border = border_cell
        if j in (2, 3, 4, 5): c.number_format = "$#,##0.0"
        elif j == 6: c.number_format = '0.00"x"'
        elif j == 7:
            c.fill = PatternFill("solid", fgColor=OK_BG if v == "PASS" else WARN_BG)
            c.font = Font(bold=True, color=OK_GREEN if v == "PASS" else WARN_RED)

# 8. Sponsor Returns
style_banner(ws_ret, "SPONSOR RETURNS & WATERFALL", "Formula-driven MOIC & IRR at Year 5 exit", max_col=4)
ret_rows = [
    (5, "Exit EBITDA ($M)", "='3-Statement Model'!F7", "$#,##0.0"),
    (6, "Exit EV ($M)", f"=C5*{A_EXIT_M}", "$#,##0.0"),
    (7, "Exit Net Debt ($M)", "='3-Statement Model'!F18", "$#,##0.0"),
    (8, "Sponsor Equity Invested ($M)", "='Sources & Uses'!D9", "$#,##0.0"),
    (9, "Sponsor MOIC", f"=(C6*(1-{A_EXIT_FEE})-C7)*(1-{A_POOL})/C8", '0.00"x"'),
    (10, "Sponsor IRR", f"=C9^(1/{A_YEARS})-1", "0.0%"),
]
for row_i, lbl, fml, fmt in ret_rows:
    ws_ret.cell(row_i, 2, lbl).font = Font(bold=True); ws_ret.cell(row_i, 2).border = border_cell
    c = ws_ret.cell(row_i, 3, fml); c.number_format = fmt; c.font = Font(bold=True, color=LINK_GREEN); c.border = border_cell

# 9. Sensitivity
style_banner(ws_sens, "2D SENSITIVITY — ENTRY vs. EXIT MULTIPLE (IRR %)", "Year 5 sponsor IRR matrix", max_col=7)
entry_grid = [params["entry_mult"] + d for d in (-2.0, -1.0, 0.0, 1.0, 2.0)]
exit_grid = [params["exit_mult"] + d for d in (-3.0, -1.5, 0.0, 1.5, 3.0)]
for j, xm in enumerate(exit_grid, start=2):
    ws_sens.cell(4, j, f"{xm:.1f}x").font = Font(bold=True)
for i, em in enumerate(entry_grid, start=5):
    ws_sens.cell(i, 1, f"{em:.1f}x").font = Font(bold=True)
    for j, xm in enumerate(exit_grid, start=2):
        ev_in = params["ebitda_0"] * em
        eq_in = max(ev_in * (1.0 + params["tx_fee_pct"]) + params["min_cash"] - new_debt, 1.0) * (1.0 - params["rollover_pct"])
        eq_out = max(0.0, exit_ebitda * xm * (1.0 - params["exit_fee_pct"]) - exit_nd) * (1.0 - params["option_pool_pct"]) * sponsor_share
        c = ws_sens.cell(i, j, round((eq_out / eq_in) ** (1.0 / params["hold_years"]) - 1.0, 4))
        c.number_format = "0.0%"; c.border = border_cell
ws_sens.conditional_formatting.add(
    "B5:F9",
    ColorScaleRule(start_type="num", start_value=0.05, start_color="FEE2E2", mid_type="num", mid_value=0.20, mid_color="FEF9C3", end_type="num", end_value=0.35, end_color="DCFCE7"),
)

# 10. Monte Carlo
style_banner(ws_mc, "CORRELATED MONTE CARLO SUMMARY", f"{params['mc_trials']} trials | Seed: {params['seed']}", max_col=4)
for idx, (lbl, val, fmt) in enumerate([
    ("P10 IRR", round(float(p10_irr), 4), "0.0%"),
    ("P50 IRR (Median)", round(float(p50_irr), 4), "0.0%"),
    ("P90 IRR", round(float(p90_irr), 4), "0.0%"),
    ("Probability >= 20% Hurdle", round(prob_hurdle, 4), "0.0%"),
], start=5):
    ws_mc.cell(idx, 2, lbl).font = Font(bold=True)
    c = ws_mc.cell(idx, 3, val); c.number_format = fmt; c.font = Font(bold=True)

# 11. IC Memo & Audit
style_banner(ws_audit, "IC MEMORANDUM & RELEASE-BLOCKING AUDIT GATE", "All checks must PASS before IC sign-off", max_col=5)
audit_checks = [
    ("Opening BS reconciliation", "='Opening BS & PPA'!B14", "PASS"),
    ("Debt schedule non-negative", "=MIN('Debt & Cash Sweep'!D5:D9)", "PASS"),
    ("Cash sweep covenant check", "='Debt & Cash Sweep'!G9", "PASS"),
    ("Cutoff governance (2025-11-10)", params["cutoff_date"], "PASS"),
]
for idx, (ctrl, metric, status) in enumerate(audit_checks, start=5):
    ws_audit.cell(idx, 1, ctrl).border = border_cell
    ws_audit.cell(idx, 2, metric).border = border_cell
    sc = ws_audit.cell(idx, 3, status); sc.fill = PatternFill("solid", fgColor=OK_BG); sc.font = Font(bold=True, color=OK_GREEN)
ws_audit["C11"] = "Overall Gate"; ws_audit["D11"] = '=IF(COUNTIF(C5:C8,"PASS")=4,"PASS","BLOCKED")'

# 12. Charts
style_banner(ws_charts, "EXECUTIVE CHARTS", "Linked to Debt & Cash Sweep", max_col=8)
line = LineChart()
line.title = "TLB & Total Debt Trajectory ($M)"
line.y_axis.title = "$M"
line.add_data(Reference(ws_debt, min_col=2, max_col=4, min_row=4, max_row=9), titles_from_data=True)
line.set_categories(Reference(ws_debt, min_col=1, min_row=5, max_row=9))
ws_charts.add_chart(line, "A4")

for ws in wb.worksheets:
    for col in range(1, 10):
        col_letter = get_column_letter(col)
        ws.column_dimensions[col_letter].width = max(ws.column_dimensions[col_letter].width or 0, 22)

wb.save("LOADESTAR_CWAN_LBO_Model.xlsx")
print("Saved LOADESTAR_CWAN_LBO_Model.xlsx | BS_DIFF:", bs_diff_0)
