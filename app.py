"""
LOADESTAR IB Intelligence & Loadestar AI Excel Platform (`app.py`)
Run: streamlit run app.py
"""

from __future__ import annotations

import io
import math
import os
import re
from dataclasses import dataclass
from datetime import date
from typing import Any, Dict, List, Optional, Tuple

import numpy as np
import openpyxl
import pandas as pd
import requests
import streamlit as st
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

DEFAULT_SEC_UA = os.getenv("SEC_USER_AGENT", "LoadestarIB/1.0 (analyst@loadestar.local)")


# ==============================================================================
# 1. LIVE SEC EDGAR CLIENT (DYNAMIC TICKER / CIK LOOKUP)
# ==============================================================================

@dataclass
class CompanyProfile:
    ticker: str
    cik: str
    name: str
    sic: str
    sic_description: str
    exchanges: List[str]
    fiscal_year_end: str
    business_summary: str
    recent_filings: List[Dict[str, str]]
    sec_status: str


def _normalize_cik(cik_or_ticker: str) -> str:
    cleaned = cik_or_ticker.strip().upper()
    if cleaned.isdigit():
        return cleaned.zfill(10)
    return cleaned


@st.cache_data(ttl=3600, show_spinner=False)
def resolve_cik_from_ticker(query: str, user_agent: str = DEFAULT_SEC_UA) -> Tuple[Optional[str], Optional[str]]:
    q = query.strip().upper()
    if q.isdigit():
        return q.zfill(10), None
    headers = {"User-Agent": user_agent, "Accept-Encoding": "gzip, deflate"}
    try:
        r = requests.get("https://www.sec.gov/files/company_tickers.json", headers=headers, timeout=15)
        r.raise_for_status()
        data = r.json()
        for _, entry in data.items():
            if str(entry.get("ticker", "")).upper() == q:
                return str(entry["cik_str"]).zfill(10), str(entry.get("title", q))
    except Exception:
        pass
    return None, None


@st.cache_data(ttl=3600, show_spinner=False)
def fetch_sec_company_bundle(
    query: str,
    cutoff_date: date,
    user_agent: str = DEFAULT_SEC_UA,
) -> Tuple[CompanyProfile, Dict[str, Optional[float]], List[Dict[str, Any]]]:
    headers = {"User-Agent": user_agent, "Accept-Encoding": "gzip, deflate"}
    cik, mapped_title = resolve_cik_from_ticker(query, user_agent)
    if not cik:
        cik = _normalize_cik(query)

    profile = CompanyProfile(
        ticker=query.strip().upper(),
        cik=cik,
        name=mapped_title or query.strip().upper(),
        sic="",
        sic_description="",
        exchanges=[],
        fiscal_year_end="",
        business_summary="SEC EDGAR submission data unavailable. Check network/SEC_USER_AGENT or adjust inputs in the sidebar.",
        recent_filings=[],
        sec_status="OFFLINE / NOT FETCHED",
    )
    metrics: Dict[str, Optional[float]] = {
        "revenue_m": None,
        "operating_income_m": None,
        "net_income_m": None,
        "cash_m": None,
        "total_debt_m": None,
        "total_assets_m": None,
        "total_liabilities_m": None,
        "equity_m": None,
        "shares_m": None,
    }
    provenance: List[Dict[str, Any]] = []

    if not cik.isdigit():
        profile.sec_status = "INVALID CIK / TICKER"
        return profile, metrics, provenance

    sub_url = f"https://data.sec.gov/submissions/CIK{cik}.json"
    facts_url = f"https://data.sec.gov/api/xbrl/companyfacts/CIK{cik}.json"

    try:
        sub_resp = requests.get(sub_url, headers=headers, timeout=20)
        sub_resp.raise_for_status()
        sub = sub_resp.json()
        recent = sub.get("filings", {}).get("recent", {})
        forms = recent.get("form", [])
        dates = recent.get("filingDate", [])
        accns = recent.get("accessionNumber", [])
        docs = recent.get("primaryDocument", [])
        descs = recent.get("primaryDocDescription", [])

        filings_list: List[Dict[str, str]] = []
        for i in range(min(len(forms), 12)):
            f_date = dates[i] if i < len(dates) else ""
            if f_date and f_date <= cutoff_date.isoformat():
                filings_list.append({
                    "Form": forms[i] if i < len(forms) else "",
                    "Filing Date": f_date,
                    "Accession": accns[i] if i < len(accns) else "",
                    "Document": docs[i] if i < len(docs) else "",
                    "Description": descs[i] if i < len(descs) else "",
                })

        sic_code = str(sub.get("sic", ""))
        sic_desc = str(sub.get("sicDescription", ""))
        name = str(sub.get("name", profile.name))
        tickers = sub.get("tickers", [])
        exchanges = sub.get("exchanges", [])
        fye = str(sub.get("fiscalYearEnd", ""))

        summary = (
            f"{name} (CIK {cik}) operates under SIC {sic_code} — {sic_desc or 'Public Registrant'}. "
            f"Listed on {', '.join(exchanges) if exchanges else 'U.S. markets'} with fiscal year-end {fye or 'N/A'}. "
            f"Historical snapshot filtered strictly up to cutoff {cutoff_date.isoformat()} ({len(filings_list)} filings in recent window)."
        )

        profile = CompanyProfile(
            ticker=(tickers[0] if tickers else query.strip().upper()),
            cik=cik,
            name=name,
            sic=sic_code,
            sic_description=sic_desc,
            exchanges=list(exchanges),
            fiscal_year_end=fye,
            business_summary=summary,
            recent_filings=filings_list,
            sec_status=f"LIVE SEC EDGAR (cutoff {cutoff_date.isoformat()})",
        )
    except Exception as exc:
        profile.sec_status = f"SUBMISSIONS ERROR: {type(exc).__name__}"

    try:
        facts_resp = requests.get(facts_url, headers=headers, timeout=25)
        facts_resp.raise_for_status()
        us_gaap = facts_resp.json().get("facts", {}).get("us-gaap", {})

        def _latest_fact(tags: List[str], instant: bool, annual_only: bool = False) -> Optional[Dict[str, Any]]:
            cands: List[Dict[str, Any]] = []
            for tag in tags:
                units = us_gaap.get(tag, {}).get("units", {})
                for unit_name in ("USD", "shares"):
                    for row in units.get(unit_name, []):
                        filed_s = str(row.get("filed", ""))[:10]
                        end_s = str(row.get("end", ""))[:10]
                        start_s = str(row.get("start", ""))[:10] if row.get("start") else ""
                        form = str(row.get("form", ""))
                        if not filed_s or filed_s > cutoff_date.isoformat():
                            continue
                        if form not in ("10-K", "10-Q", "10-K/A", "10-Q/A"):
                            continue
                        if instant and start_s:
                            continue
                        if not instant and not start_s:
                            continue
                        if annual_only and form not in ("10-K", "10-K/A"):
                            continue
                        val = row.get("val")
                        if not isinstance(val, (int, float)) or not math.isfinite(float(val)):
                            continue
                        cands.append({
                            "tag": tag,
                            "val_m": float(val) / 1_000_000.0,
                            "filed": filed_s,
                            "end": end_s,
                            "form": form,
                            "accn": str(row.get("accn", "")),
                            "unit": "USD_M" if unit_name == "USD" else "SHARES_M",
                        })
            if not cands:
                return None
            cands.sort(key=lambda x: (x["end"], x["filed"], 1 if x["form"].endswith("/A") else 0))
            return cands[-1]

        tag_map = [
            ("revenue_m", ["RevenueFromContractWithCustomerExcludingAssessedTax", "Revenues", "SalesRevenueNet"], False, True),
            ("operating_income_m", ["OperatingIncomeLoss"], False, True),
            ("net_income_m", ["NetIncomeLoss"], False, True),
            ("cash_m", ["CashAndCashEquivalentsAtCarryingValue", "CashCashEquivalentsRestrictedCashAndRestrictedCashEquivalents"], True, False),
            ("total_assets_m", ["Assets"], True, False),
            ("total_liabilities_m", ["Liabilities"], True, False),
            ("equity_m", ["StockholdersEquity"], True, False),
            ("shares_m", ["CommonStockSharesOutstanding", "EntityCommonStockSharesOutstanding"], True, False),
        ]
        for key, tags, is_instant, annual_only in tag_map:
            hit = _latest_fact(tags, is_instant, annual_only)
            if hit:
                metrics[key] = hit["val_m"]
                provenance.append({"Metric": key, **hit})

        lt_debt = _latest_fact(["LongTermDebtNoncurrent", "LongTermDebtAndCapitalLeaseObligations"], True, False)
        st_debt = _latest_fact(["DebtCurrent", "LongTermDebtCurrent"], True, False)
        if lt_debt or st_debt:
            debt_val = (lt_debt["val_m"] if lt_debt else 0.0) + (st_debt["val_m"] if st_debt else 0.0)
            metrics["total_debt_m"] = debt_val
            anchor = lt_debt or st_debt
            provenance.append({
                "Metric": "total_debt_m",
                "tag": "LongTermDebt+ShortTermDebt",
                "val_m": debt_val,
                "filed": max(x["filed"] for x in [lt_debt, st_debt] if x),
                "end": anchor["end"],
                "form": anchor["form"],
                "accn": anchor["accn"],
                "unit": "USD_M",
            })
    except Exception as exc:
        profile.sec_status = f"{profile.sec_status} | FACTS ERR: {type(exc).__name__}"

    return profile, metrics, provenance


# ==============================================================================
# 2. LBO & IMPLIED-RETURN ENGINE
# ==============================================================================

@dataclass
class LBOInputs:
    revenue_m: float
    ebitda_margin: float
    rev_growth: float
    exit_margin: float
    entry_multiple: float
    exit_multiple: float
    debt_multiple: float
    interest_rate: float
    tax_rate: float
    capex_pct: float
    da_pct: float
    nwc_pct: float
    cash_sweep_pct: float
    hold_years: int
    existing_cash_m: float
    existing_debt_m: float
    sponsor_equity_share: float = 0.90


def run_lbo(inp: LBOInputs) -> Dict[str, Any]:
    rev0 = max(inp.revenue_m, 1.0)
    ebitda0 = rev0 * inp.ebitda_margin
    entry_ev = ebitda0 * inp.entry_multiple
    debt0 = ebitda0 * inp.debt_multiple
    total_uses = entry_ev + max(0.0, inp.existing_debt_m) - max(0.0, inp.existing_cash_m)
    equity_total = max(total_uses - debt0, 1.0)
    sponsor_eq = equity_total * inp.sponsor_equity_share

    debt = debt0
    cash = max(inp.existing_cash_m * 0.25, 25.0)
    rev = rev0
    rows: List[Dict[str, float]] = []

    for yr in range(1, inp.hold_years + 1):
        prev_rev = rev
        rev = rev * (1.0 + inp.rev_growth)
        prog = yr / float(inp.hold_years)
        margin = inp.ebitda_margin + (inp.exit_margin - inp.ebitda_margin) * prog
        ebitda = rev * margin
        da = rev * inp.da_pct
        ebit = ebitda - da
        interest = debt * inp.interest_rate
        ebt = ebit - interest
        taxes = max(0.0, ebt) * inp.tax_rate
        ni = ebt - taxes
        capex = rev * inp.capex_pct
        d_nwc = (rev - prev_rev) * inp.nwc_pct
        fcf = ni + da - capex - d_nwc

        sweep = min(debt, max(0.0, fcf) * inp.cash_sweep_pct)
        debt = max(0.0, debt - sweep)
        cash = max(0.0, cash + fcf - sweep)
        net_debt = debt - cash
        lev = net_debt / max(ebitda, 1e-6)
        cov = ebitda / max(interest, 1e-6)

        rows.append({
            "Year": yr,
            "Revenue": rev,
            "EBITDA_Margin": margin,
            "EBITDA": ebitda,
            "EBIT": ebit,
            "Interest": interest,
            "Net_Income": ni,
            "CapEx": capex,
            "FCF": fcf,
            "Debt_Sweep": sweep,
            "Ending_Debt": debt,
            "Ending_Cash": cash,
            "Net_Debt": net_debt,
            "Net_Leverage": lev,
            "Int_Coverage": cov,
        })

    df = pd.DataFrame(rows)
    exit_ebitda = float(df["EBITDA"].iloc[-1])
    exit_nd = float(df["Net_Debt"].iloc[-1])
    exit_ev = exit_ebitda * inp.exit_multiple
    exit_eq = max(0.0, exit_ev - exit_nd)
    sponsor_proceeds = exit_eq * inp.sponsor_equity_share
    moic = sponsor_proceeds / max(sponsor_eq, 1e-6)
    irr = ((max(moic, 1e-6) ** (1.0 / inp.hold_years)) - 1.0) * 100.0

    return {
        "entry_ev": entry_ev,
        "debt0": debt0,
        "sponsor_eq": sponsor_eq,
        "exit_ev": exit_ev,
        "exit_nd": exit_nd,
        "exit_eq": exit_eq,
        "sponsor_proceeds": sponsor_proceeds,
        "moic": moic,
        "irr_pct": irr,
        "df": df,
    }


def solve_exit_multiple_for_target_irr(inp: LBOInputs, target_irr_pct: float) -> Tuple[float, Dict[str, Any]]:
    target_moic = (1.0 + target_irr_pct / 100.0) ** inp.hold_years
    lo, hi = 2.0, 60.0
    for _ in range(60):
        mid = 0.5 * (lo + hi)
        trial = run_lbo(LBOInputs(**{**inp.__dict__, "exit_multiple": mid}))
        if trial["moic"] < target_moic:
            lo = mid
        else:
            hi = mid
    solved_mult = round(0.5 * (lo + hi), 2)
    solved_res = run_lbo(LBOInputs(**{**inp.__dict__, "exit_multiple": solved_mult}))
    return solved_mult, solved_res


# ==============================================================================
# 3. LOADESTAR AI BOT
# ==============================================================================

def loadestar_ai_respond(
    prompt: str,
    profile: CompanyProfile,
    inp: LBOInputs,
    res: Dict[str, Any],
) -> Tuple[str, Optional[LBOInputs]]:
    text = prompt.strip()
    low = text.lower()

    m_irr = re.search(r"(?:change|set|target|make)\s+(?:the\s+)?irr\s+(?:to\s+)?([0-9]+(?:\.[0-9]+)?)", low)
    if m_irr:
        target_irr = float(m_irr.group(1))
        solved_mult, solved_res = solve_exit_multiple_for_target_irr(inp, target_irr)
        updated_inp = LBOInputs(**{**inp.__dict__, "exit_multiple": solved_mult})
        delta_mult = solved_mult - inp.exit_multiple
        delta_moic = solved_res["moic"] - res["moic"]
        reply = (
            f"**Loadestar AI — IRR Mutation Executed ({inp.exit_multiple:.1f}x → {solved_mult:.2f}x Exit Multiple)**\n"
            f"- **Target IRR:** `{target_irr:.1f}%` (Achieved: `{solved_res['irr_pct']:.2f}%`, MOIC `{solved_res['moic']:.2f}x` vs `{res['moic']:.2f}x`, Δ `{delta_moic:+.2f}x`).\n"
            f"- **Why it happens:** Holding leverage, revenue growth, and cash sweep constant, reaching `{target_irr:.1f}%` requires an implied exit EV/EBITDA of **`{solved_mult:.2f}x`** (`{delta_mult:+.2f}x`).\n"
            f"- **What-If Risks:** If exit multiples stay capped at `{inp.exit_multiple:.1f}x`, you would need faster margin expansion, lower entry valuation, or stronger FCF deleveraging."
        )
        return reply, updated_inp

    m_mult = re.search(r"(?:change|set)\s+(?:exit\s+)?multiple\s+(?:to\s+)?([0-9]+(?:\.[0-9]+)?)", low)
    if m_mult:
        new_mult = float(m_mult.group(1))
        updated_inp = LBOInputs(**{**inp.__dict__, "exit_multiple": new_mult})
        new_res = run_lbo(updated_inp)
        return (
            f"**Loadestar AI — Exit Multiple Updated to `{new_mult:.1f}x`**\n"
            f"- New IRR: `{new_res['irr_pct']:.2f}%` | MOIC: `{new_res['moic']:.2f}x` | Exit EV: `${new_res['exit_ev']:,.1f}M`."
        ), updated_inp

    if "what is lbo" in low or "leveraged buyout" in low:
        return (
            "**Loadestar AI — What is an LBO?**\n"
            "A **Leveraged Buyout (LBO)** funds an acquisition largely with debt and a sponsor equity check. "
            "Returns come from **(1) EBITDA growth**, **(2) debt paydown via FCF**, and **(3) exit multiple expansion/compression**.\n"
            f"- *Applied to {profile.name}:* Entry EV `${res['entry_ev']:,.1f}M`, Sponsor Equity `${res['sponsor_eq']:,.1f}M`, IRR `{res['irr_pct']:.1f}%`."
        ), None

    exit_lev = float(res["df"]["Net_Leverage"].iloc[-1])
    exit_cov = float(res["df"]["Int_Coverage"].iloc[-1])
    return (
        f"**Loadestar AI — {profile.name} ({profile.ticker}) Brief**\n"
        f"- **Business:** {profile.business_summary}\n"
        f"- **Numbers:** Revenue `${inp.revenue_m:,.1f}M`, MOIC `{res['moic']:.2f}x`, IRR `{res['irr_pct']:.1f}%`, "
        f"Exit Net Leverage `{exit_lev:.2f}x`, Interest Coverage `{exit_cov:.2f}x`.\n"
        f"- **Commands:** *“Change IRR to 25%”*, *“Set exit multiple to 18”*, *“What is LBO?”*."
    ), None


# ==============================================================================
# 4. IB-GRADE EXCEL BUILDER (EMBEDDED CHARTS, CONDITIONAL FORMATTING, AI BOT)
# ==============================================================================

VBA_MACRO_SNIPPET = """Sub Loadestar_AI_Bot()
    Dim q As String
    q = InputBox("LOADESTAR AI BOT — HOW CAN I HELP U?" & vbCrLf & _
                 "Try: 'What is LBO?', 'Change IRR to 25%'", "Loadestar AI")
    If Len(Trim(q)) = 0 Then Exit Sub
    Sheets("Loadestar AI Bot").Range("B5").Value = q
    MsgBox "Prompt saved to 'Loadestar AI Bot'!B5. Sync in Loadestar app to recalculate.", vbInformation
End Sub
"""


def build_ib_excel_workbook(
    profile: CompanyProfile,
    inp: LBOInputs,
    res: Dict[str, Any],
    provenance: List[Dict[str, Any]],
    ai_log: List[Dict[str, str]],
) -> bytes:
    wb = openpyxl.Workbook()

    navy = PatternFill("solid", fgColor="0F2342")
    slate = PatternFill("solid", fgColor="E2E8F0")
    bot_bg = PatternFill("solid", fgColor="0B132B")
    hdr_font = Font(color="FFFFFF", bold=True, size=11)
    bot_font = Font(color="38BDF8", bold=True, size=13)
    sec_font = Font(color="0F2342", bold=True, size=10)
    input_font = Font(color="0000FF", size=10)
    formula_font = Font(color="000000", size=10)
    thin = Side(border_style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    ws_cov = wb.active
    ws_cov.title = "Executive Cover"
    ws_cov.views.sheetView[0].showGridLines = True
    ws_cov.merge_cells("A1:F1")
    ws_cov["A1"] = f"{profile.name} ({profile.ticker}) — Institutional IB Underwriting & SEC Pack"
    ws_cov["A1"].fill = navy
    ws_cov["A1"].font = hdr_font
    ws_cov.row_dimensions[1].height = 28

    ws_cov.merge_cells("A3:F4")
    ws_cov["A3"] = "🤖  LOADESTAR AI BOT  |  HOW CAN I HELP U?  (See 'Loadestar AI Bot' tab for Q&A, LBO basics & IRR mutations)"
    ws_cov["A3"].fill = bot_bg
    ws_cov["A3"].font = bot_font
    ws_cov["A3"].alignment = Alignment(horizontal="left", vertical="center", indent=1)

    kpi_rows = [
        ("SEC Status", profile.sec_status),
        ("Business Profile", profile.business_summary),
        ("Entry EV ($M)", "='LBO Model'!B3"),
        ("Sponsor Equity ($M)", "='LBO Model'!B5"),
        ("Exit EV ($M)", "='LBO Model'!B7"),
        ("Sponsor MOIC", "='LBO Model'!B9"),
        ("Sponsor IRR", "='LBO Model'!B10"),
    ]
    for idx, (k, v) in enumerate(kpi_rows, start=6):
        ws_cov.cell(idx, 1, k).font = sec_font
        ws_cov.cell(idx, 1).fill = slate
        ws_cov.merge_cells(start_row=idx, start_column=2, end_row=idx, end_column=6)
        c = ws_cov.cell(idx, 2, v)
        c.font = formula_font
        if k in ("Entry EV ($M)", "Sponsor Equity ($M)", "Exit EV ($M)"):
            c.number_format = "$#,##0.0"
        elif k == "Sponsor MOIC":
            c.number_format = '0.00"x"'
        elif k == "Sponsor IRR":
            c.number_format = "0.0%"
            ws_cov.conditional_formatting.add(
                f"B{idx}",
                CellIsRule(operator="greaterThanOrEqual", formula=["0.20"], fill=PatternFill("solid", fgColor="DCFCE7")),
            )
        for col in range(1, 7):
            ws_cov.cell(idx, col).border = border
    for col in range(1, 7):
        ws_cov.column_dimensions[get_column_letter(col)].width = 24

    ws_lbo = wb.create_sheet("LBO Model")
    ws_lbo.views.sheetView[0].showGridLines = True
    assump = [
        ("Base Revenue ($M)", inp.revenue_m, "$#,##0.0"),
        ("Entry EV ($M)", res["entry_ev"], "$#,##0.0"),
        ("Opening Debt ($M)", res["debt0"], "$#,##0.0"),
        ("Sponsor Equity ($M)", res["sponsor_eq"], "$#,##0.0"),
        ("Exit Multiple (x)", inp.exit_multiple, '0.0"x"'),
        ("Exit EV ($M)", res["exit_ev"], "$#,##0.0"),
        ("Sponsor Proceeds ($M)", res["sponsor_proceeds"], "$#,##0.0"),
        ("Sponsor MOIC", "=B8/MAX(B5,0.01)", '0.00"x"'),
        ("Sponsor IRR", res["irr_pct"] / 100.0, "0.0%"),
    ]
    for r_i, (lbl, val, fmt) in enumerate(assump, start=2):
        ws_lbo.cell(r_i, 1, lbl).font = sec_font
        c = ws_lbo.cell(r_i, 2, val)
        c.font = input_font if isinstance(val, (int, float)) else formula_font
        c.number_format = fmt
        c.border = border

    df = res["df"]
    headers = ["Year", "Revenue", "EBITDA", "FCF", "Ending_Debt", "Net_Leverage", "Int_Coverage"]
    for c_i, h in enumerate(headers, start=4):
        cell = ws_lbo.cell(2, c_i, h)
        cell.fill = navy
        cell.font = hdr_font
    for r_i, (_, row) in enumerate(df.iterrows(), start=3):
        ws_lbo.cell(r_i, 4, int(row["Year"]))
        ws_lbo.cell(r_i, 5, float(row["Revenue"])).number_format = "$#,##0.0"
        ws_lbo.cell(r_i, 6, float(row["EBITDA"])).number_format = "$#,##0.0"
        ws_lbo.cell(r_i, 7, float(row["FCF"])).number_format = "$#,##0.0"
        ws_lbo.cell(r_i, 8, float(row["Ending_Debt"])).number_format = "$#,##0.0"
        ws_lbo.cell(r_i, 9, float(row["Net_Leverage"])).number_format = '0.00"x"'
        ws_lbo.cell(r_i, 10, float(row["Int_Coverage"])).number_format = '0.00"x"'

    last_row = 2 + len(df)
    ws_lbo.conditional_formatting.add(
        f"I3:I{last_row}",
        ColorScaleRule(start_type="num", start_value=1.5, start_color="DCFCE7", end_type="num", end_value=6.0, end_color="FEE2E2"),
    )

    ch_rev = BarChart()
    ch_rev.title = "Revenue & EBITDA Trajectory ($M)"
    ch_rev.y_axis.title = "USD Millions"
    ch_rev.add_data(Reference(ws_lbo, min_col=5, max_col=6, min_row=2, max_row=last_row), titles_from_data=True)
    ch_rev.set_categories(Reference(ws_lbo, min_col=4, min_row=3, max_row=last_row))
    ch_rev.width = 16
    ch_rev.height = 9
    ws_lbo.add_chart(ch_rev, "D11")

    ch_lev = LineChart()
    ch_lev.title = "Ending Debt Deleveraging ($M)"
    ch_lev.y_axis.title = "USD Millions"
    ch_lev.add_data(Reference(ws_lbo, min_col=8, max_col=8, min_row=2, max_row=last_row), titles_from_data=True)
    ch_lev.set_categories(Reference(ws_lbo, min_col=4, min_row=3, max_row=last_row))
    ch_lev.width = 16
    ch_lev.height = 9
    ws_lbo.add_chart(ch_lev, "I11")

    for col in range(1, 11):
        ws_lbo.column_dimensions[get_column_letter(col)].width = 18

    ws_sec = wb.create_sheet("SEC Provenance")
    for c_i, h in enumerate(["Metric", "Tag", "Value ($M)", "Period End", "Filed", "Form", "Accession"], start=1):
        cell = ws_sec.cell(1, c_i, h)
        cell.fill = navy
        cell.font = hdr_font
    for r_i, p in enumerate(provenance, start=2):
        ws_sec.cell(r_i, 1, p.get("Metric", ""))
        ws_sec.cell(r_i, 2, p.get("tag", ""))
        ws_sec.cell(r_i, 3, p.get("val_m", 0.0)).number_format = "$#,##0.0"
        ws_sec.cell(r_i, 4, p.get("end", ""))
        ws_sec.cell(r_i, 5, p.get("filed", ""))
        ws_sec.cell(r_i, 6, p.get("form", ""))
        ws_sec.cell(r_i, 7, p.get("accn", ""))
    for col in range(1, 8):
        ws_sec.column_dimensions[get_column_letter(col)].width = 22

    ws_bot = wb.create_sheet("Loadestar AI Bot")
    ws_bot.views.sheetView[0].showGridLines = True
    ws_bot.merge_cells("A1:D1")
    ws_bot["A1"] = "🤖 LOADESTAR AI BOT — Interactive Prompt Log & VBA Companion"
    ws_bot["A1"].fill = bot_bg
    ws_bot["A1"].font = bot_font
    ws_bot["A5"] = "Latest Prompt:"
    ws_bot["B5"] = ai_log[-1]["Prompt"] if ai_log else "Change IRR to 25%"
    ws_bot["A8"] = "Prompt"
    ws_bot["B8"] = "Loadestar AI Response"
    for r_i, item in enumerate(ai_log[-10:], start=9):
        ws_bot.cell(r_i, 1, item["Prompt"])
        ws_bot.cell(r_i, 2, item["Response"])
    ws_bot["A22"] = "VBA Macro (paste into Excel Alt+F11 if using macro-enabled .xlsm):"
    ws_bot["A23"] = VBA_MACRO_SNIPPET
    for col in range(1, 5):
        ws_bot.column_dimensions[get_column_letter(col)].width = 48

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


# ==============================================================================
# 5. STREAMLIT LANDING PAGE
# ==============================================================================

def main() -> None:
    st.set_page_config(page_title="LOADESTAR IB — Company Report & AI Excel", page_icon="🤖", layout="wide")

    with st.sidebar:
        st.header("SEC & Underwriting Controls")
        ticker_query = st.text_input("Ticker or CIK", value="AAPL")
        cutoff = st.date_input("SEC Filing Cutoff Date", value=date(2025, 12, 31))
        rev_growth = st.slider("Revenue Growth (%)", 0.0, 35.0, 12.0, 0.5) / 100.0
        exit_margin = st.slider("Exit EBITDA Margin (%)", 10.0, 60.0, 34.0, 0.5) / 100.0
        entry_mult = st.slider("Entry EV / EBITDA (x)", 5.0, 35.0, 18.0, 0.5)
        exit_mult = st.slider("Exit EV / EBITDA (x)", 5.0, 35.0, 20.0, 0.5)
        debt_mult = st.slider("Debt / EBITDA (x)", 1.0, 9.0, 4.5, 0.25)
        hold_years = st.slider("Hold Period (Years)", 3, 7, 5)

    profile, sec_metrics, provenance = fetch_sec_company_bundle(ticker_query, cutoff)
    rev_base = sec_metrics["revenue_m"] or 1000.0
    op_inc = sec_metrics["operating_income_m"] or (rev_base * 0.25)
    ebitda_margin_base = float(np.clip(op_inc / max(rev_base, 1.0) + 0.05, 0.12, 0.55))

    if "lbo_inputs" not in st.session_state or st.session_state.get("last_ticker") != profile.ticker:
        st.session_state["lbo_inputs"] = LBOInputs(
            revenue_m=rev_base,
            ebitda_margin=ebitda_margin_base,
            rev_growth=rev_growth,
            exit_margin=max(exit_margin, ebitda_margin_base),
            entry_multiple=entry_mult,
            exit_multiple=exit_mult,
            debt_multiple=debt_mult,
            interest_rate=0.0725,
            tax_rate=0.21,
            capex_pct=0.04,
            da_pct=0.05,
            nwc_pct=0.02,
            cash_sweep_pct=0.75,
            hold_years=hold_years,
            existing_cash_m=sec_metrics["cash_m"] or 0.0,
            existing_debt_m=sec_metrics["total_debt_m"] or 0.0,
        )
        st.session_state["last_ticker"] = profile.ticker
        st.session_state["ai_log"] = []

    inp: LBOInputs = st.session_state["lbo_inputs"]
    res = run_lbo(inp)

    st.markdown(
        f"""
        <div style="background:linear-gradient(90deg,#0F2342,#1E3A8A);padding:20px 24px;border-radius:12px;color:white;">
            <div style="font-size:12px;letter-spacing:1px;color:#7DD3FC;font-weight:700;">LOADESTAR IB INTELLIGENCE</div>
            <div style="font-size:28px;font-weight:800;margin-top:4px;">{profile.name} ({profile.ticker}) — In &amp; Out Report</div>
            <div style="font-size:14px;color:#E2E8F0;margin-top:6px;">{profile.business_summary}</div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    col_m1, col_m2, col_m3, col_m4 = st.columns(4)
    col_m1.metric("SEC Revenue ($M)", f"{rev_base:,.1f}")
    col_m2.metric("Entry EV ($M)", f"{res['entry_ev']:,.1f}")
    col_m3.metric("Sponsor MOIC", f"{res['moic']:.2f}x")
    col_m4.metric("Sponsor IRR", f"{res['irr_pct']:.1f}%")

    xlsx_bytes = build_ib_excel_workbook(profile, inp, res, provenance, st.session_state["ai_log"])
    st.download_button(
        "📊 Download IB-Grade Excel Pack (SEC Data + Embedded Charts + Loadestar AI Bot)",
        data=xlsx_bytes,
        file_name=f"LOADESTAR_{profile.ticker}_IB_Pack.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
    )

    st.divider()
    st.subheader('🤖 Loadestar AI Bot — "HOW CAN I HELP U?"')
    st.caption("Ask general questions (e.g., *What is LBO?*), filing questions, or command live edits (e.g., *Change IRR to 25%*).")
    ai_prompt = st.text_input("Prompt Loadestar AI", placeholder="Change IRR to 25%")
    if st.button("Send to Loadestar AI"):
        reply, mutated = loadestar_ai_respond(ai_prompt, profile, inp, res)
        if mutated is not None:
            st.session_state["lbo_inputs"] = mutated
            inp = mutated
            res = run_lbo(inp)
        st.session_state["ai_log"].append({"Prompt": ai_prompt, "Response": reply})
        st.rerun()

    for entry in reversed(st.session_state["ai_log"][-5:]):
        st.info(f"**You:** {entry['Prompt']}\n\n{entry['Response']}")

    st.divider()
    t1, t2, t3 = st.tabs(["Company In & Out", "LBO Trajectory", "SEC Filings & Provenance"])
    with t1:
        st.write(f"**CIK:** `{profile.cik}` | **SIC:** `{profile.sic} — {profile.sic_description}` | **FYE:** `{profile.fiscal_year_end}`")
        st.dataframe(pd.DataFrame([sec_metrics]), use_container_width=True)
    with t2:
        st.dataframe(res["df"], use_container_width=True)
    with t3:
        if profile.recent_filings:
            st.dataframe(pd.DataFrame(profile.recent_filings), use_container_width=True)
        if provenance:
            st.dataframe(pd.DataFrame(provenance), use_container_width=True)


if __name__ == "__main__":
    main()
