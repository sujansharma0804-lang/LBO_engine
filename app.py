"""
LOADESTAR IB INTELLIGENCE  (app.py)
Run:  pip install streamlit pandas numpy openpyxl requests   |   streamlit run app.py
Optional: set SEC_USER_AGENT="YourName your@email.com" (SEC requires a contact in the User-Agent).

What it does
  1. Landing page: type a ticker -> what the company does (from its latest 10-K) + in & out numbers (SEC XBRL).
  2. Download an IB-style Excel pack with LIVE formulas: SEC data, assumptions, integrated 3-statement model
     (balance sheet balances), debt schedule, LBO returns, reverse-LBO, sensitivity heatmap, football field,
     value bridge, covenant checks, native Excel charts, conditional formatting.
  3. 'Loadestar_AI' sheet (click the bot button on the Cover): keyword Q&A over the live numbers + a Target-IRR
     command center that re-solves the exit multiple and explains why / what-if. No macro needed.
     A VBA module (.bas) is provided for a pop-up 'HOW CAN I HELP U?' box that also edits cells from free text.
Limits (honest): the bot is rule/formula based (no LLM inside Excel); no revolver; fees/PPA simplified;
  default assumptions are starting points, not forecasts. Stock price is not in SEC data, so entry is set by multiple.
"""
from __future__ import annotations

import io
import os
import re
from datetime import datetime
from typing import Any, Dict, List, Optional

import openpyxl
import pandas as pd
import requests
from openpyxl.chart import BarChart, LineChart, PieChart, Reference, Series
from openpyxl.chart.label import DataLabelList
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule, DataBarRule, FormulaRule, IconSetRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as CL
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.hyperlink import Hyperlink

try:
    import streamlit as st
except ImportError:  # lets the engine be imported/tested without streamlit
    st = None

UA = os.getenv("SEC_USER_AGENT", "LoadestarApp/1.0 (set SEC_USER_AGENT env var to your email)")
HDR = {"User-Agent": UA, "Accept-Encoding": "gzip, deflate"}

# ============================================================================ 1. SEC INGESTION
FLOW = {
    "rev": ["RevenueFromContractWithCustomerExcludingAssessedTax", "Revenues", "SalesRevenueNet"],
    "opinc": ["OperatingIncomeLoss"],
    "da": ["DepreciationDepletionAndAmortization", "DepreciationAndAmortization", "DepreciationAmortizationAndAccretionNet"],
    "sbc": ["ShareBasedCompensation", "AllocatedShareBasedCompensationExpense"],
    "interest": ["InterestExpense", "InterestExpenseNonoperating", "InterestExpenseDebt"],
    "ni": ["NetIncomeLoss", "ProfitLoss"],
    "cfo": ["NetCashProvidedByUsedInOperatingActivities"],
    "capex_ppe": ["PaymentsToAcquirePropertyPlantAndEquipment"],
    "capex_sw": ["PaymentsToDevelopSoftware", "PaymentsForSoftware"],
}
INST = {
    "cash": ["CashAndCashEquivalentsAtCarryingValue"],
    "ar": ["AccountsReceivableNetCurrent"],
    "assets_cur": ["AssetsCurrent"],
    "ppe": ["PropertyPlantAndEquipmentNet"],
    "gw": ["Goodwill"],
    "intang": ["IntangibleAssetsNetExcludingGoodwill"],
    "assets": ["Assets"],
    "liabilities": ["Liabilities"],
    "debt_total": ["LongTermDebt"],
    "debt_nc": ["LongTermDebtNoncurrent"],
    "debt_c": ["LongTermDebtCurrent", "DebtCurrent"],
}
SHARES = ["WeightedAverageNumberOfDilutedSharesOutstanding", "WeightedAverageNumberOfSharesOutstandingBasic"]


def _get(url: str) -> Dict[str, Any]:
    r = requests.get(url, headers=HDR, timeout=25)
    r.raise_for_status()
    return r.json()


def _series(gaap: Dict[str, Any], tags: List[str], flow: bool, unit: str = "USD") -> Dict[str, tuple]:
    """{period_end: (value, tag, accession, filed)} from 10-K facts. Higher-priority tag wins; newest filing wins."""
    best: Dict[str, tuple] = {}
    for idx, tag in enumerate(tags):
        for r in gaap.get(tag, {}).get("units", {}).get(unit, []):
            if r.get("form") not in ("10-K", "10-K/A") or r.get("val") is None or not r.get("end"):
                continue
            if flow:
                if not r.get("start"):
                    continue
                days = (datetime.fromisoformat(r["end"]) - datetime.fromisoformat(r["start"])).days
                if not 350 <= days <= 380:
                    continue
            elif r.get("start"):
                continue
            cand = (idx, r.get("filed", ""), float(r["val"]), tag, r.get("accn", ""))
            cur = best.get(r["end"])
            if cur is None or cand[0] < cur[0] or (cand[0] == cur[0] and cand[1] >= cur[1]):
                best[r["end"]] = cand
    return {k: (v[2], v[3], v[4], v[1]) for k, v in best.items()}


ILLUSTRATIVE = {  # used only if SEC is unreachable; clearly flagged in the app and the workbook
    "rev": [590, 690, 770], "opinc": [20, 55, 85], "da": [60, 62, 64], "sbc": [80, 95, 110],
    "interest": [10, 14, 16], "ni": [-5, 10, 35], "cfo": [150, 190, 230], "capex": [30, 35, 40],
    "cash": [450, 350, 300], "ar": [130, 150, 170], "assets_cur": [600, 520, 500], "ppe": [30, 32, 35],
    "gw": [450, 460, 470], "intang": [200, 190, 180], "assets": [1500, 1450, 1420],
    "liabilities": [700, 650, 620], "debt": [350, 380, 400], "shares": [250, 255, 260],
}


def _business_text(cik: str, accn: str, doc: str) -> str:
    try:
        url = f"https://www.sec.gov/Archives/edgar/data/{int(cik)}/{accn.replace('-', '')}/{doc}"
        html = requests.get(url, headers=HDR, timeout=30).text
        txt = re.sub(r"\s+", " ", re.sub(r"<[^>]+>", " ", html))
        hits = [m.end() for m in re.finditer(r"item\s*1\.?\s*business", txt, flags=re.I)]
        if not hits:
            return ""
        body = txt[hits[1] if len(hits) > 1 else hits[0]:][:2500]
        cut = body[:1100]
        return cut[: cut.rfind(".") + 1] if "." in cut else cut
    except Exception:
        return ""


def load_company(query: str) -> Dict[str, Any]:
    q = query.strip().upper()
    out: Dict[str, Any] = {"query": q, "status": "", "name": q, "cik": "", "sic": "", "exch": "", "fye": "",
                           "desc": "", "labels": [], "hist": {}, "prov": [], "filings": []}
    try:
        cik = q.zfill(10) if q.isdigit() else ""
        if not cik:
            for e in _get("https://www.sec.gov/files/company_tickers.json").values():
                if str(e["ticker"]).upper() == q:
                    cik, out["name"] = str(e["cik_str"]).zfill(10), e["title"]
                    break
        if not cik:
            raise ValueError("ticker not found")
        sub = _get(f"https://data.sec.gov/submissions/CIK{cik}.json")
        rec = sub.get("filings", {}).get("recent", {})
        out.update(cik=cik, name=sub.get("name", out["name"]), sic=f"{sub.get('sic','')} - {sub.get('sicDescription','')}",
                   exch=", ".join(sub.get("exchanges", []) or []), fye=str(sub.get("fiscalYearEnd", "")))
        for i, f in enumerate(rec.get("form", [])[:40]):
            if len(out["filings"]) < 8 and f in ("10-K", "10-Q", "8-K", "DEFM14A", "SC 13D"):
                out["filings"].append({"Form": f, "Filed": rec["filingDate"][i], "Accession": rec["accessionNumber"][i]})
            if f == "10-K" and not out["desc"]:
                out["desc"] = _business_text(cik, rec["accessionNumber"][i], rec["primaryDocument"][i])
        gaap = _get(f"https://data.sec.gov/api/xbrl/companyfacts/CIK{cik}.json").get("facts", {}).get("us-gaap", {})
        rev = _series(gaap, FLOW["rev"], True)
        ends = sorted(rev)[-3:]
        if len(ends) < 2:
            raise ValueError("insufficient annual revenue facts")
        out["labels"] = [f"FY{e[:4]}" for e in ends]
        raw: Dict[str, Dict[str, tuple]] = {k: _series(gaap, v, True) for k, v in FLOW.items()}
        raw.update({k: _series(gaap, v, False) for k, v in INST.items()})
        raw["shares"] = _series(gaap, SHARES, True, "shares")
        hist: Dict[str, List[Optional[float]]] = {}
        for k, d in raw.items():
            hist[k] = [(d[e][0] / (1.0 if k == "shares" else 1.0) / 1e6) if e in d else None for e in ends]
            if d and ends[-1] in d:
                out["prov"].append({"Metric": k, "Tag": d[ends[-1]][1], "Accession": d[ends[-1]][2],
                                    "Filed": d[ends[-1]][3], "Period": ends[-1]})
        hist["capex"] = [(a or 0.0) + (b or 0.0) if (a is not None or b is not None) else None
                         for a, b in zip(hist["capex_ppe"], hist["capex_sw"])]
        hist["debt"] = [t if t is not None else ((n or 0.0) + (c or 0.0) if (n is not None or c is not None) else None)
                        for t, n, c in zip(hist["debt_total"], hist["debt_nc"], hist["debt_c"])]
        if hist["rev"][-1] is None or hist["assets"][-1] is None:
            raise ValueError("core statements missing")
        out["hist"] = hist
        out["status"] = f"LIVE SEC EDGAR (CIK {cik}; latest 10-K period {ends[-1]})"
    except Exception as exc:
        out.update(status=f"ILLUSTRATIVE DATA - SEC fetch failed ({type(exc).__name__}: {exc})",
                   labels=["FY-2", "FY-1", "FY0"], hist={k: list(map(float, v)) for k, v in ILLUSTRATIVE.items()})
        out["desc"] = out["desc"] or "SEC data unavailable - showing illustrative placeholder numbers only."
    if not out["desc"]:
        out["desc"] = f"{out['name']} operates under SIC {out['sic']}. (Business description not found in the 10-K text.)"
    return out


def summarize(sec: Dict[str, Any]) -> Dict[str, float]:
    h = sec["hist"]
    g = lambda k, i=-1: float(h[k][i]) if h.get(k) and h[k][i] is not None else 0.0
    ebitda = g("opinc") + g("da") + g("sbc")
    prev_rev = g("rev", -2)
    return {
        "rev": g("rev"), "ebitda": ebitda, "margin": ebitda / max(g("rev"), 1e-9),
        "growth": g("rev") / prev_rev - 1 if prev_rev else 0.10, "sbc_pct": g("sbc") / max(g("rev"), 1e-9),
        "fcf": g("cfo") - g("capex"), "debt": g("debt"), "cash": g("cash"),
        "net_debt": g("debt") - g("cash"), "lev": (g("debt") - g("cash")) / max(ebitda, 1e-9),
        "da_pct": g("da") / max(g("rev"), 1e-9), "capex_pct": g("capex") / max(g("rev"), 1e-9),
        "ar": g("ar"), "shares": g("shares"),
    }


def insights(sec: Dict[str, Any]) -> List[str]:
    s = summarize(sec)
    out = [f"Revenue ${s['rev']:,.0f}M, growing {s['growth']*100:.1f}% last year; adjusted EBITDA margin {s['margin']*100:.1f}% (SBC added back)."]
    out.append(f"Stock comp is {s['sbc_pct']*100:.1f}% of revenue - an LBO must treat it as real cost after a take-private." if s["sbc_pct"] > 0.03
               else "Stock comp is small, so adjusted EBITDA is close to cash earnings.")
    out.append(f"Free cash flow ${s['fcf']:,.0f}M ({s['fcf']/max(s['ebitda'],1e-9)*100:.0f}% of adj. EBITDA); net debt ${s['net_debt']:,.0f}M ({s['lev']:.1f}x).")
    out.append("Low existing leverage leaves room for acquisition debt." if s["lev"] < 2 else "Existing leverage is already meaningful - new debt capacity is tighter.")
    return out


# ============================================================================ 2. EXCEL BUILDER
NAVY, TEAL, LIGHT, YEL = "0B1F3A", "0E7C86", "EEF3F8", "FFF8DC"
N1, PCT, XF = '#,##0.0;(#,##0.0);"-"', "0.0%", '0.0"x"'
F_H = Font(name="Calibri", bold=True, color="FFFFFF", size=11)
F_IN = Font(name="Calibri", color="0000FF", size=10)
F_N = Font(name="Calibri", size=10)
F_B = Font(name="Calibri", size=10, bold=True)
THIN = Side(style="thin", color="C8D0DA")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
WRAP = Alignment(wrap_text=True, vertical="top")
GREEN, RED, AMBER = PatternFill("solid", bgColor="C6EFCE", fgColor="C6EFCE"), PatternFill("solid", bgColor="FFC7CE", fgColor="FFC7CE"), PatternFill("solid", bgColor="FFEB9C", fgColor="FFEB9C")


def fill(c: str) -> PatternFill:
    return PatternFill("solid", fgColor=c)


def put(ws, ref, val, fmt=None, font=F_N, fl=None, al=None, box=True):
    c = ws[ref]
    c.value, c.font = val, font
    if fmt:
        c.number_format = fmt
    if fl:
        c.fill = fill(fl)
    if al:
        c.alignment = al
    if box:
        c.border = BOX
    return c


def banner(ws, text, cols=8):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=cols)
    put(ws, "A1", text, font=Font(bold=True, color="FFFFFF", size=14), fl=NAVY, box=False)
    ws.row_dimensions[1].height = 28
    c = ws.cell(2, 1, "\U0001F916 Ask Loadestar AI (click)")
    c.hyperlink = Hyperlink(ref="", location="'Loadestar_AI'!B5")
    c.font = Font(bold=True, color="0E7C86", underline="single")


def hdr_row(ws, row, labels, c0=1):
    for i, t in enumerate(labels):
        put(ws, f"{CL(c0 + i)}{row}", t, font=F_H, fl=NAVY, al=Alignment(horizontal="center", wrap_text=True))


def X(*parts) -> str:
    """Excel text formula builder: str = literal, tuple = (ref, fmt[, suffix]) -> TEXT()."""
    out = []
    for p in parts:
        if isinstance(p, tuple):
            out.append(f'TEXT({p[0]},"{p[1]}")' + (f'&"{p[2]}"' if len(p) > 2 else ""))
        else:
            out.append('"' + p.replace('"', '""') + '"')
    return "=" + "&".join(out)


def build_vba(a: Dict[str, str]) -> str:
    return f'''Attribute VB_Name = "LoadestarAI"
' Import: Excel > Alt+F11 > File > Import File. Save the workbook as .xlsm. Assign LoadestarBot to a shape/button.
Sub LoadestarBot()
    Dim q As String, lq As String, n As Double, ws As Worksheet
    q = InputBox("HOW CAN I HELP U?" & vbCrLf & "Try: change IRR to 25 | set exit multiple to 20 | set leverage to 4.5 | what is lbo", "Loadestar AI")
    If Len(Trim(q)) = 0 Then Exit Sub
    Set ws = ThisWorkbook.Worksheets("Loadestar_AI")
    lq = LCase(q): n = FirstNumber(q)
    ws.Range("B5").Value = q
    If InStr(lq, "irr") > 0 And n > 0 And (InStr(lq, "change") > 0 Or InStr(lq, "set") > 0 Or InStr(lq, "target") > 0 Or InStr(lq, "make") > 0) Then
        If n > 1 Then n = n / 100
        ws.Range("{a['target_cell']}").Value = n: ws.Range("{a['apply_cell']}").Value = 1
    ElseIf InStr(lq, "exit multiple") > 0 And n > 0 Then
        ThisWorkbook.Worksheets("Assumptions").Range("{a['exit_cell']}").Value = n: ws.Range("{a['apply_cell']}").Value = 0
    ElseIf InStr(lq, "leverage") > 0 And n > 0 Then
        ThisWorkbook.Worksheets("Assumptions").Range("{a['debt_cell']}").Value = n
    ElseIf InStr(lq, "growth") > 0 And n > 0 Then
        If n > 1 Then n = n / 100
        ThisWorkbook.Worksheets("Assumptions").Range("{a['growth_cell']}").Value = n
    End If
    Application.Calculate
    ws.Activate: ws.Range("B6").Select
End Sub
Function FirstNumber(s As String) As Double
    Dim i As Long, t As String
    For i = 1 To Len(s)
        If Mid(s, i, 1) Like "[0-9.]" Then t = t & Mid(s, i, 1) Else If Len(t) > 0 Then Exit For
    Next i
    If Len(t) > 0 Then FirstNumber = Val(t)
End Function
'''


def build_workbook(sec: Dict[str, Any]) -> tuple:
    s = summarize(sec)
    wb = openpyxl.Workbook()
    wsC = wb.active
    wsC.title = "Cover"
    names = ["Assumptions", "SEC_Data", "Model", "LBO", "Dashboard", "Loadestar_AI"]
    W = {n: wb.create_sheet(n) for n in names}
    for ws, col in zip([wsC] + list(W.values()), [NAVY, "7F8C9A", "7F8C9A", "1F77B4", "0E7C86", "C9A227", "8E44AD"]):
        ws.sheet_properties.tabColor = col

    # ---------------- SEC_Data
    wsS = W["SEC_Data"]
    banner(wsS, f"SEC DATA - {sec['name']} ($M unless stated) | {sec['status']}", 8)
    hdr_row(wsS, 5, ["Metric"] + sec["labels"] + ["XBRL tag", "Accession", "Filed"])
    base = [("rev", "Revenue"), ("opinc", "Operating income"), ("da", "D&A"), ("sbc", "Stock-based comp"), ("interest", "Interest expense"),
            ("ni", "Net income"), ("cfo", "Cash from operations"), ("capex", "Capex (PP&E + software)"), ("cash", "Cash"),
            ("ar", "Receivables"), ("assets_cur", "Current assets"), ("ppe", "Net PP&E"), ("gw", "Goodwill"), ("intang", "Intangibles"),
            ("assets", "Total assets"), ("liabilities", "Total liabilities"), ("debt", "Total debt"), ("shares", "Diluted shares (M)")]
    H: Dict[str, str] = {}
    HR: Dict[str, int] = {}
    nc = len(sec["labels"])
    last = CL(1 + nc)  # latest FY column
    prov = {p["Metric"]: p for p in sec["prov"]}
    for i, (k, lbl) in enumerate(base):
        r = 6 + i
        HR[k] = r
        put(wsS, f"A{r}", lbl, font=F_B)
        for j in range(nc):
            v = sec["hist"].get(k, [None] * nc)[j]
            put(wsS, f"{CL(2 + j)}{r}", v, N1, font=F_IN)
        p = prov.get(k) or prov.get({"capex": "capex_ppe", "debt": "debt_total"}.get(k, "-"), {})
        for j, f_ in enumerate(("Tag", "Accession", "Filed")):
            put(wsS, f"{CL(2 + nc + j)}{r}", p.get(f_, "derived/sum" if k in ("capex", "debt") else ""))
    r0 = 6 + len(base)
    derived = [("ebitda", "Adjusted EBITDA (EBIT + D&A + SBC)", "={c}%d+{c}%d+{c}%d" % (HR["opinc"], HR["da"], HR["sbc"]), N1),
               ("margin", "Adj. EBITDA margin", "=IFERROR({c}%d/{c}%d,0)" % (r0, HR["rev"]), PCT),
               ("oca", "Other current assets", "=MAX(0,{c}%d-{c}%d-{c}%d)" % (HR["assets_cur"], HR["cash"], HR["ar"]), N1),
               ("otha", "Other non-current assets (plug)", "={c}%d-{c}%d-{c}%d-{c}%d-{c}%d-{c}%d-{c}%d" % (
                   HR["assets"], HR["cash"], HR["ar"], r0 + 2, HR["ppe"], HR["gw"], HR["intang"]), N1),
               ("bookeq", "Book equity (assets - liabilities)", "={c}%d-{c}%d" % (HR["assets"], HR["liabilities"]), N1),
               ("opl", "Operating liabilities (liabilities - debt)", "={c}%d-{c}%d" % (HR["liabilities"], HR["debt"]), N1)]
    for i, (k, lbl, f, fmt) in enumerate(derived):
        r = r0 + i
        HR[k] = r
        put(wsS, f"A{r}", lbl, font=F_B, fl=LIGHT)
        for j in range(nc):
            put(wsS, f"{CL(2 + j)}{r}", f.format(c=CL(2 + j)), fmt, fl=LIGHT)
    for k, r in HR.items():
        H[k] = f"SEC_Data!${last}${r}"
    prev = CL(nc)
    wsS.column_dimensions["A"].width = 40
    for c in "BCDEFGH":
        wsS.column_dimensions[c].width = 16
    wsS.freeze_panes = "B6"

    # ---------------- Assumptions
    wsA = W["Assumptions"]
    banner(wsA, "ASSUMPTIONS - blue cells are inputs; everything else recalculates", 3)
    A: Dict[str, str] = {}
    hdr_row(wsA, 4, ["Driver", "Value", "Note"])
    opl_pct = (s["rev"] and 0) or 0
    spec = [
        ("entry", "Entry EV / LTM adj. EBITDA (x)", 20.0, XF, "Stock price is not in SEC data: set entry by multiple"),
        ("debt_mult", "New debt / LTM adj. EBITDA (x)", 5.0, XF, "Starting assumption; check lender appetite"),
        ("tlb_share", "Term loan B share of new debt", 0.70, PCT, "Rest is senior notes (bullet)"),
        ("tlb_rate", "Term loan B rate", 0.0750, "0.00%", "Floating, assumption"),
        ("notes_rate", "Senior notes rate", 0.0925, "0.00%", "Fixed, assumption"),
        ("amort", "TLB mandatory amortization (% of original)", 0.01, PCT, ""),
        ("sweep", "Cash sweep (% of excess cash)", 0.75, PCT, ""),
        ("tx", "Transaction fees (% of EV)", 0.025, PCT, "Expensed at close"),
        ("fin", "Financing fees (% of new debt)", 0.02, PCT, "Capitalized and amortized"),
        ("dfcy", "Financing fee amortization (years)", 7, "0", ""),
        ("mincash", "Minimum cash ($M)", round(max(0.04 * s["rev"], 10), 1), N1, "Funded at close; sweep keeps this floor"),
        ("roll", "Management rollover (% of equity)", 0.05, PCT, ""),
        ("pool", "Management option pool (% of gain)", 0.08, PCT, "On exit equity above invested equity"),
        ("g_start", "Revenue growth - year 1", round(min(max(s["growth"], 0.03), 0.25), 3), PCT, "Default = last reported growth, capped 3-25%"),
        ("g_fade", "Annual growth fade (pts per year)", 0.01, PCT, "Growth never below 2%"),
        ("m_exit", "Adj. EBITDA margin in year 5", round(min(s["margin"] + 0.04, 0.60), 3), PCT, "Default = LTM + 4 pts"),
        ("da", "D&A (% revenue)", round(s["da_pct"], 4), "0.0%", "From latest SEC year"),
        ("capex", "Capex incl. capitalized software (% revenue)", round(s["capex_pct"], 4), "0.0%", "From latest SEC year"),
        ("sbc", "Cash comp replacing SBC after deal (% revenue)", round(s["sbc_pct"] * 0.5, 4), "0.0%", "Assumption: half of SBC becomes cash"),
        ("tax", "Cash tax rate", 0.25, PCT, "No interest-deductibility cap modelled"),
        ("ar_days", "Receivable days", round(s["ar"] / max(s["rev"], 1e-9) * 365, 1), "0.0", "From latest SEC year"),
        ("oca", "Other current assets (% revenue)", f"=IFERROR({H['oca']}/{H['rev']},0)", PCT, "Linked to SEC"),
        ("opl", "Operating liabilities (% revenue)", f"=IFERROR({H['opl']}/{H['rev']},0)", PCT, "Linked to SEC"),
        ("exit", "Exit EV / EBITDA (x)", f"=ROUND({'$B$5'}-3,1)", XF, "Default = entry - 3x"),
        ("exit_fee", "Exit fees (% of EV)", 0.015, PCT, ""),
        ("hurdle", "Sponsor IRR hurdle", 0.20, PCT, ""),
        ("cov_lev", "Covenant: max net leverage (x)", 6.5, XF, "Assumption"),
        ("cov_int", "Covenant: min interest coverage (x)", 2.0, XF, "Assumption"),
        ("wacc", "WACC for DCF bar", 0.095, PCT, ""),
        ("comp_lo", "Trading multiple range - low (x)", 16.0, XF, "Football field input"),
        ("comp_hi", "Trading multiple range - high (x)", 24.0, XF, "Football field input"),
    ]
    for i, (k, lbl, v, fmt, note) in enumerate(spec):
        r = 5 + i
        A[k] = f"Assumptions!$B${r}"
        put(wsA, f"A{r}", lbl, font=F_B)
        put(wsA, f"B{r}", v, fmt, font=F_IN if not str(v).startswith("=") else F_N, fl=YEL if not str(v).startswith("=") else None)
        put(wsA, f"C{r}", note)
    assert A["entry"].endswith("$5")
    A["target"], A["apply"] = "Loadestar_AI!$B$13", "Loadestar_AI!$B$14"
    wsA.column_dimensions["A"].width = 48
    wsA.column_dimensions["B"].width = 14
    wsA.column_dimensions["C"].width = 52

    # ---------------- LBO addresses (fixed layout so Model and LBO can cross-reference)
    Ls = dict(ebitda0=5, entry=6, ev=7, nd_pre=8, price=9, pps=10, debt_pre=11, tx=12, newdebt=13, fin=14, mincash=15, uses=16,
              tlb0=17, notes0=18, cash_pre=19, eq=20, roll=21, spon=22, chk=23, eqpct=24,
              xeb=27, xm=28, xev=29, xfee=30, xnd=31, eqpre=32, pool=33, dist=34, share=35, proc=36, moic=37, irr=38, irrp=39, verd=40,
              cfh=41, cf=42, tgt=45, dreq=46, eqreq=47, xreq=48, dx=49, reason=50)
    L = {k: f"LBO!$B${v}" for k, v in Ls.items()}
    lb = lambda k: f"$B${Ls[k]}"

    # ---------------- Model rows (two-pass: assign rows, then write formulas)
    R: Dict[str, int] = {}
    layout = ["#INCOME STATEMENT", "g", "rev", "m", "ebitda", "sbc", "da", "ebit", "int", "dfc_am", "ebt", "tax", "ni",
              "#BALANCE SHEET (Y0 = pro forma at close)", "cash", "ar", "oca", "ppe", "gwi", "dfc", "otha", "ta", "opl", "tlb", "notes", "tl",
              "contrib", "re", "te", "chk",
              "#CASH FLOW & DEBT", "cf_ni", "cf_da", "cf_dfc", "cf_nwc", "cfo", "capex", "fcf", "dep", "iam", "mand", "sweep", "cashend", "gap",
              "#CREDIT STATS", "debt", "nd", "lev", "cov", "conv", "#UNLEVERED FCF", "dnwc", "ufcf"]
    for i, k in enumerate(layout):
        R[k] = 7 + i
    r_ = lambda k, c: f"{c}{R[k]}"
    sg = f"{H['rev']}/SEC_Data!${prev}${HR['rev']}-1"
    M = {  # key: (label, fmt, y0, proj(c,p))
        "g": ("Revenue growth", PCT, f"=IFERROR({sg},{A['g_start']})", lambda c, p: f"=MAX(0.02,{A['g_start']}-{A['g_fade']}*({c}$5-1))"),
        "rev": ("Revenue", N1, f"={H['rev']}", lambda c, p: f"={r_('rev', p)}*(1+{r_('g', c)})"),
        "m": ("Adj. EBITDA margin", PCT, f"={H['margin']}", lambda c, p: f"=$B{R['m']}+({A['m_exit']}-$B{R['m']})*{c}$5/5"),
        "ebitda": ("Adj. EBITDA", N1, f"={H['ebitda']}", lambda c, p: f"={r_('rev', c)}*{r_('m', c)}"),
        "sbc": ("Stock comp (Y0) / cash comp after deal", N1, f"={H['sbc']}", lambda c, p: f"={r_('rev', c)}*{A['sbc']}"),
        "da": ("D&A", N1, f"={H['da']}", lambda c, p: f"={r_('rev', c)}*{A['da']}"),
        "ebit": ("EBIT", N1, f"={H['opinc']}", lambda c, p: f"={r_('ebitda', c)}-{r_('sbc', c)}-{r_('da', c)}"),
        "int": ("Cash interest (opening balances)", N1, None, lambda c, p: f"={r_('tlb', p)}*{A['tlb_rate']}+{r_('notes', p)}*{A['notes_rate']}"),
        "dfc_am": ("Financing fee amortization", N1, None, lambda c, p: f"={L['fin']}/{A['dfcy']}"),
        "ebt": ("Pre-tax income", N1, None, lambda c, p: f"={r_('ebit', c)}-{r_('int', c)}-{r_('dfc_am', c)}"),
        "tax": ("Cash taxes", N1, None, lambda c, p: f"=MAX(0,{r_('ebt', c)})*{A['tax']}"),
        "ni": ("Net income", N1, None, lambda c, p: f"={r_('ebt', c)}-{r_('tax', c)}"),
        "cash": ("Cash", N1, f"={A['mincash']}", lambda c, p: f"={r_('cashend', c)}"),
        "ar": ("Receivables", N1, f"={H['ar']}", lambda c, p: f"={r_('rev', c)}*{A['ar_days']}/365"),
        "oca": ("Other current assets", N1, f"={H['oca']}", lambda c, p: f"={r_('rev', c)}*{A['oca']}"),
        "ppe": ("Net PP&E", N1, f"={H['ppe']}", lambda c, p: f"={r_('ppe', p)}+{r_('capex', c)}-{r_('dep', c)}"),
        "gwi": ("Goodwill & intangibles", N1, f"={H['gw']}+{H['intang']}+{L['price']}-{H['bookeq']}", lambda c, p: f"={r_('gwi', p)}-{r_('iam', c)}"),
        "dfc": ("Deferred financing costs", N1, f"={L['fin']}", lambda c, p: f"={r_('dfc', p)}-{r_('dfc_am', c)}"),
        "otha": ("Other non-current assets", N1, f"={H['otha']}", lambda c, p: f"={r_('otha', p)}"),
        "ta": ("TOTAL ASSETS", N1, "SUMA", "SUMA"),
        "opl": ("Operating liabilities", N1, f"={H['opl']}", lambda c, p: f"={r_('rev', c)}*{A['opl']}"),
        "tlb": ("Term loan B", N1, f"={L['tlb0']}", lambda c, p: f"={r_('tlb', p)}-{r_('mand', c)}-{r_('sweep', c)}"),
        "notes": ("Senior notes", N1, f"={L['notes0']}", lambda c, p: f"={r_('notes', p)}"),
        "tl": ("TOTAL LIABILITIES", N1, "SUML", "SUML"),
        "contrib": ("Contributed equity", N1, f"={L['eq']}", lambda c, p: f"={r_('contrib', p)}"),
        "re": ("Retained earnings", N1, f"=-{L['tx']}", lambda c, p: f"={r_('re', p)}+{r_('ni', c)}"),
        "te": ("TOTAL EQUITY", N1, "SUME", "SUME"),
        "chk": ("Balance check (must be 0)", '0.00;-0.00;0.00', "CHK", "CHK"),
        "cf_ni": ("Net income", N1, None, lambda c, p: f"={r_('ni', c)}"),
        "cf_da": ("+ D&A", N1, None, lambda c, p: f"={r_('da', c)}"),
        "cf_dfc": ("+ Financing fee amortization", N1, None, lambda c, p: f"={r_('dfc_am', c)}"),
        "cf_nwc": ("+/- Working capital", N1, None, lambda c, p: f"=-(({r_('ar', c)}+{r_('oca', c)})-({r_('ar', p)}+{r_('oca', p)}))+({r_('opl', c)}-{r_('opl', p)})"),
        "cfo": ("Cash from operations", N1, None, lambda c, p: f"=SUM({c}{R['cf_ni']}:{c}{R['cf_nwc']})"),
        "capex": ("Capex", N1, None, lambda c, p: f"={r_('rev', c)}*{A['capex']}"),
        "fcf": ("Free cash flow", N1, None, lambda c, p: f"={r_('cfo', c)}-{r_('capex', c)}"),
        "dep": ("  of which depreciation of PP&E", N1, None, lambda c, p: f"=MIN({r_('da', c)},{r_('ppe', p)}+{r_('capex', c)})"),
        "iam": ("  of which amortization of intangibles", N1, None, lambda c, p: f"={r_('da', c)}-{r_('dep', c)}"),
        "mand": ("Mandatory TLB amortization", N1, None, lambda c, p: f"=MIN({r_('tlb', p)},{L['tlb0']}*{A['amort']})"),
        "sweep": ("Cash sweep", N1, None, lambda c, p: f"=MIN({r_('tlb', p)}-{r_('mand', c)},MAX(0,{r_('cash', p)}+{r_('fcf', c)}-{r_('mand', c)}-{A['mincash']})*{A['sweep']})"),
        "cashend": ("Ending cash", N1, None, lambda c, p: f"={r_('cash', p)}+{r_('fcf', c)}-{r_('mand', c)}-{r_('sweep', c)}"),
        "gap": ("Liquidity shortfall (no revolver modelled)", N1, None, lambda c, p: f"=MAX(0,-{r_('cashend', c)})"),
        "debt": ("Total debt", N1, "D", "D"),
        "nd": ("Net debt", N1, "ND", "ND"),
        "lev": ("Net debt / adj. EBITDA", XF, "LEV", "LEV"),
        "cov": ("Adj. EBITDA / cash interest", XF, None, lambda c, p: f"={r_('ebitda', c)}/MAX({r_('int', c)},0.0001)"),
        "conv": ("FCF / adj. EBITDA", PCT, None, lambda c, p: f"={r_('fcf', c)}/{r_('ebitda', c)}"),
        "dnwc": ("Change in net working capital", N1, None, lambda c, p: f"=({r_('ar', c)}+{r_('oca', c)}-{r_('opl', c)})-({r_('ar', p)}+{r_('oca', p)}-{r_('opl', p)})"),
        "ufcf": ("Unlevered FCF (EBITDA - cash comp - tax on EBIT - capex - dNWC)", N1, None,
                 lambda c, p: f"={r_('ebitda', c)}-{r_('sbc', c)}-MAX(0,{r_('ebit', c)})*{A['tax']}-{r_('capex', c)}-{r_('dnwc', c)}"),
    }
    special = {"SUMA": lambda c: f"=SUM({c}{R['cash']}:{c}{R['otha']})", "SUML": lambda c: f"=SUM({c}{R['opl']}:{c}{R['notes']})",
               "SUME": lambda c: f"={c}{R['contrib']}+{c}{R['re']}", "CHK": lambda c: f"=ROUND({c}{R['ta']}-{c}{R['tl']}-{c}{R['te']},4)",
               "D": lambda c: f"={c}{R['tlb']}+{c}{R['notes']}", "ND": lambda c: f"={c}{R['debt']}-{c}{R['cash']}",
               "LEV": lambda c: f"={c}{R['nd']}/{c}{R['ebitda']}"}
    wsM = W["Model"]
    banner(wsM, f"INTEGRATED 3-STATEMENT MODEL - {sec['name']} ($M)", 8)
    hdr_row(wsM, 4, ["$M", "Year 0 (PF close)", "Year 1", "Year 2", "Year 3", "Year 4", "Year 5"])
    put(wsM, "A5", "Year index", font=Font(color="7F8C9A", size=9), box=False)
    for j in range(6):
        put(wsM, f"{CL(2 + j)}5", j, font=Font(color="7F8C9A", size=9), box=False)
    cols = [CL(2 + j) for j in range(6)]
    for k in layout:
        r = R[k]
        if k.startswith("#"):
            wsM.merge_cells(start_row=r, start_column=1, end_row=r, end_column=7)
            put(wsM, f"A{r}", k[1:], font=F_H, fl=TEAL, box=False)
            continue
        lbl, fmt, y0, proj = M[k]
        bold = k in ("ta", "tl", "te", "ebitda", "fcf", "ni", "rev", "chk")
        put(wsM, f"A{r}", lbl, font=F_B if bold else F_N)
        for j, c in enumerate(cols):
            p = cols[j - 1] if j else None
            src = y0 if j == 0 else proj
            if src is None:
                put(wsM, f"{c}{r}", None, fmt)
                continue
            f = special[src](c) if isinstance(src, str) and src in special else (src if j == 0 else src(c, p))
            put(wsM, f"{c}{r}", f, fmt, font=F_B if bold else F_N, fl=LIGHT if bold else None)
    wsM.column_dimensions["A"].width = 52
    for c in cols:
        wsM.column_dimensions[c].width = 15
    wsM.freeze_panes = "B6"
    wsM.conditional_formatting.add(f"B{R['chk']}:G{R['chk']}", FormulaRule(formula=[f"ABS(B{R['chk']})>0.01"], fill=RED))
    wsM.conditional_formatting.add(f"B{R['chk']}:G{R['chk']}", FormulaRule(formula=[f"ABS(B{R['chk']})<=0.01"], fill=GREEN))
    wsM.conditional_formatting.add(f"C{R['lev']}:G{R['lev']}", CellIsRule(operator="greaterThan", formula=[A["cov_lev"]], fill=RED))
    wsM.conditional_formatting.add(f"C{R['cov']}:G{R['cov']}", CellIsRule(operator="lessThan", formula=[A["cov_int"]], fill=RED))
    wsM.conditional_formatting.add(f"C{R['gap']}:G{R['gap']}", CellIsRule(operator="greaterThan", formula=["0"], fill=RED))
    wsM.conditional_formatting.add(f"C{R['fcf']}:G{R['fcf']}", DataBarRule(start_type="num", start_value=0, end_type="max", color="2E9E6B"))
    wsM.conditional_formatting.add(f"C{R['lev']}:G{R['lev']}", ColorScaleRule(start_type="min", start_color="C6EFCE", end_type="max", end_color="FFC7CE"))
    cM = lambda k, c: f"Model!${c}${R[k]}"

    # ---------------- LBO sheet
    wsL = W["LBO"]
    banner(wsL, f"LBO - SOURCES & USES, RETURNS, REVERSE LBO ({sec['name']})", 8)
    hdr_row(wsL, 4, ["Sources & uses ($M)", "Value", "Note"])
    su = [
        ("ebitda0", "LTM adjusted EBITDA", f"={H['ebitda']}", N1, "EBIT + D&A + SBC"),
        ("entry", "Entry EV / EBITDA (x)", f"={A['entry']}", XF, ""),
        ("ev", "Entry enterprise value", f"=B5*B6", N1, ""),
        ("nd_pre", "Less: existing net debt", f"={H['debt']}-{H['cash']}", N1, "SEC debt - cash"),
        ("price", "Equity purchase price", "=B7-B8", N1, ""),
        ("pps", "Implied price per share ($)", f"=IFERROR(B9/{H['shares']},0)", '$#,##0.00', "Uses SEC diluted shares; verify vs proxy"),
        ("debt_pre", "Existing debt refinanced", f"={H['debt']}", N1, ""),
        ("tx", "Transaction fees", f"=B7*{A['tx']}", N1, ""),
        ("newdebt", "New debt raised", f"=B5*{A['debt_mult']}", N1, ""),
        ("fin", "Financing fees", f"=B13*{A['fin']}", N1, ""),
        ("mincash", "Cash to balance sheet", f"={A['mincash']}", N1, ""),
        ("uses", "TOTAL USES", "=B9+B11+B12+B14+B15", N1, "Price + refi + fees + cash"),
        ("tlb0", "Term loan B", f"=B13*{A['tlb_share']}", N1, ""),
        ("notes0", "Senior notes", "=B13-B17", N1, ""),
        ("cash_pre", "Existing cash used", f"={H['cash']}", N1, ""),
        ("eq", "Total equity required", "=B16-B13-B19", N1, "Plug"),
        ("roll", "Management rollover", f"=B20*{A['roll']}", N1, ""),
        ("spon", "Sponsor equity", "=B20-B21", N1, ""),
        ("chk", "S&U check vs independent EV bridge (must be 0)", "=ROUND(B20-(B7+B12+B14+B15-B13),6)", '0.000000', "Catches cash/debt double counting"),
        ("eqpct", "Equity % of total capitalization", "=B20/(B20+B13)", PCT, ""),
    ]
    for k, lbl, f, fmt, note in su:
        r = Ls[k]
        put(wsL, f"A{r}", lbl, font=F_B if k in ("uses", "eq", "spon") else F_N)
        put(wsL, f"B{r}", f, fmt, font=F_B if k in ("uses", "eq", "spon") else F_N, fl=LIGHT if k in ("uses", "eq", "spon") else None)
        put(wsL, f"C{r}", note)
    hdr_row(wsL, 26, ["Exit & sponsor returns ($M)", "Value", "Note"])
    ret = [
        ("xeb", "Year-5 adj. EBITDA", f"={cM('ebitda', 'G')}", N1, ""),
        ("xm", "Exit multiple used (x)", f"=IF({A['apply']}=1,B{Ls['xreq']},{A['exit']})", XF, "Switches to the solved multiple when the AI target is applied"),
        ("xev", "Exit enterprise value", "=B27*B28", N1, ""),
        ("xfee", "Less: exit fees", f"=-B29*{A['exit_fee']}", N1, ""),
        ("xnd", "Less: year-5 net debt", f"=-{cM('nd', 'G')}", N1, ""),
        ("eqpre", "Exit equity before option pool", "=MAX(0,B29+B30+B31)", N1, ""),
        ("pool", "Management option pool", f"=MAX(0,B32-B20)*{A['pool']}", N1, ""),
        ("dist", "Distributable equity", "=B32-B33", N1, ""),
        ("share", "Sponsor share of equity", "=B22/B20", PCT, ""),
        ("proc", "Sponsor proceeds", "=B34*B35", N1, ""),
        ("moic", "Sponsor MOIC", "=B36/B22", '0.00"x"', ""),
        ("irr", "Sponsor IRR (cash-flow IRR)", f"=IRR(B{Ls['cf']}:G{Ls['cf']})", PCT, "Gross of fund fees and carry"),
        ("irrp", "Sponsor IRR (MOIC^(1/5)-1 cross-check)", "=B37^(1/5)-1", PCT, "Must equal the line above"),
        ("verd", "Verdict vs hurdle", f'=IF(B38>={A["hurdle"]},"CLEARS HURDLE","BELOW HURDLE")', None, ""),
    ]
    for k, lbl, f, fmt, note in ret:
        r = Ls[k]
        put(wsL, f"A{r}", lbl, font=F_B if k in ("irr", "moic", "verd") else F_N)
        put(wsL, f"B{r}", f, fmt, font=F_B if k in ("irr", "moic", "verd") else F_N)
        put(wsL, f"C{r}", note)
    hdr_row(wsL, Ls["cfh"], ["Sponsor cash flows", "Y0", "Y1", "Y2", "Y3", "Y4", "Y5"])
    put(wsL, f"A{Ls['cf']}", "Sponsor equity in / proceeds out")
    for j in range(6):
        put(wsL, f"{CL(2 + j)}{Ls['cf']}", "=-B22" if j == 0 else ("=B36" if j == 5 else 0), N1)
    wsL.conditional_formatting.add("B38", CellIsRule(operator="greaterThanOrEqual", formula=[A["hurdle"]], fill=GREEN))
    wsL.conditional_formatting.add("B38", CellIsRule(operator="lessThan", formula=[A["hurdle"]], fill=RED))
    wsL.conditional_formatting.add("B40", FormulaRule(formula=['LEFT(B40,1)="C"'], fill=GREEN))
    wsL.conditional_formatting.add("B40", FormulaRule(formula=['LEFT(B40,1)="B"'], fill=RED))
    wsL.conditional_formatting.add("B23", FormulaRule(formula=["ABS(B23)>0.001"], fill=RED))
    hdr_row(wsL, 44, ["Reverse LBO: what exit multiple earns the target IRR?", "Value", "Note"])
    sol = [
        ("tgt", "Target IRR (set in Loadestar_AI!B13)", f"={A['target']}", PCT, ""),
        ("dreq", "Distributable equity required", "=B20*(1+B45)^5", N1, "Sponsor and rollover earn the same IRR"),
        ("eqreq", "Exit equity before pool required", f"=IF(B46>B20,(B46-B20*{A['pool']})/(1-{A['pool']}),B46)", N1, "Pool only applies above invested equity"),
        ("xreq", "Required exit multiple (x)", f"=(B47-B31)/(1-{A['exit_fee']})/B27", XF, "Closed form: debt path does not depend on exit price"),
        ("dx", "Change vs base exit multiple input (x)", f"=B48-{A['exit']}", '+0.0"x";-0.0"x"', ""),
        ("reason", "Why / what it means", X("To earn ", ("B45", "0.0%"), " the exit must be ", ("B48", "0.0", "x"), " EBITDA vs base ", (A["exit"], "0.0", "x"),
                                          " (", ("B49", "+0.0;-0.0", "x"), "). "), None, ""),
    ]
    for k, lbl, f, fmt, note in sol:
        r = Ls[k]
        put(wsL, f"A{r}", lbl)
        put(wsL, f"B{r}", f, fmt, font=F_B if k == "xreq" else F_N)
        put(wsL, f"C{r}", note)
    wsL[f"B{Ls['reason']}"].value = X("To earn ", ("B45", "0.0%"), " the exit must be ", ("B48", "0.0", "x"), " EBITDA vs base ", (A["exit"], "0.0", "x"),
                                      " (", ("B49", "+0.0;-0.0", "x"), "). ") + '&IF(B49>0,"That needs more multiple expansion than your base case.","That is below your base exit multiple: the target has room to spare.")'
    # ability to pay
    hdr_row(wsL, 53, ["Ability to pay (reverse LBO)", "IRR", "Max total equity", "Max entry EV", "Implied EV/EBITDA", "Implied $/share"])
    for i, (lbl, d) in enumerate([("IRR hurdle + 5 pts", "+0.05"), ("IRR hurdle", ""), ("IRR hurdle - 5 pts", "-0.05")]):
        r = 54 + i
        put(wsL, f"A{r}", lbl)
        put(wsL, f"B{r}", f"={A['hurdle']}{d}", PCT)
        put(wsL, f"C{r}", f"=$B$32*(1-{A['pool']})/((1+B{r})^5-{A['pool']})", N1)
        put(wsL, f"D{r}", f"=(C{r}-$B$14-$B$15+$B$13)/(1+{A['tx']})", N1)
        put(wsL, f"E{r}", f"=D{r}/$B$5", XF)
        put(wsL, f"F{r}", f"=IFERROR((D{r}-$B$8)/{H['shares']},0)", '$#,##0.00')
    # bridge
    hdr_row(wsL, 60, ["Value bridge ($M)", "Value", "Base", "Total", "Up", "Down", "Cumulative"])
    br = [("Equity invested", "=B20", True), ("EBITDA growth", "=(B27-B5)*B6", False), ("Multiple change", "=B27*(B28-B6)", False),
          ("Net debt paydown", f"=(B13-B15)+B31", False), ("Entry fees", "=-(B12+B14)", False), ("Exit fees", "=B30", False), ("Exit equity (pre-pool)", "=B32", True)]
    for i, (lbl, f, tot) in enumerate(br):
        r = 61 + i
        put(wsL, f"A{r}", lbl)
        put(wsL, f"B{r}", f, N1)
        if tot:
            put(wsL, f"C{r}", 0, N1)
            put(wsL, f"D{r}", f"=B{r}", N1)
            put(wsL, f"E{r}", 0, N1)
            put(wsL, f"F{r}", 0, N1)
            put(wsL, f"G{r}", f"=B{r}" if i == 0 else f"=B{r}", N1)
        else:
            put(wsL, f"G{r}", f"=G{r-1}+B{r}", N1)
            put(wsL, f"C{r}", f"=MIN(G{r-1},G{r})", N1)
            put(wsL, f"D{r}", 0, N1)
            put(wsL, f"E{r}", f"=MAX(B{r},0)", N1)
            put(wsL, f"F{r}", f"=MAX(-B{r},0)", N1)
    put(wsL, "A68", "Bridge check (must be 0)")
    put(wsL, "B68", "=ROUND(G66-B67,4)", '0.0000')
    wsL.conditional_formatting.add("B68", FormulaRule(formula=["ABS(B68)>0.01"], fill=RED))
    # sensitivity heatmap
    hdr_row(wsL, 71, ["IRR sensitivity: entry multiple (down) x exit multiple (across)", "", "", "", "", ""])
    for j, d in enumerate([-3, -1.5, 0, 1.5, 3]):
        put(wsL, f"{CL(2 + j)}72", f"=$B$28+({d})", XF, font=F_H, fl=NAVY)
    put(wsL, "A72", "Entry x \\ Exit x", font=F_H, fl=NAVY)
    for i, d in enumerate([-2, -1, 0, 1, 2]):
        r = 73 + i
        put(wsL, f"A{r}", f"=$B$6+({d})", XF, font=F_H, fl=NAVY)
        for j in range(5):
            c = CL(2 + j)
            E = f"(($A{r}*$B$5)*(1+{A['tx']})+$B$14+$B$15-$B$13)"
            Q = f"MAX(0,{c}$72*$B$27*(1-{A['exit_fee']})+$B$31)"
            put(wsL, f"{c}{r}", f"=IFERROR((({Q})-{A['pool']}*MAX(0,{Q}-{E}))/{E},0)^(1/5)-1", PCT)
    wsL.conditional_formatting.add("B73:F77", ColorScaleRule(start_type="min", start_color="F8696B", mid_type="percentile", mid_value=50,
                                                             mid_color="FFEB84", end_type="max", end_color="63BE7B"))
    # football field
    hdr_row(wsL, 80, ["Football field - enterprise value ($M)", "Low", "High", "Range"])
    wacc = A["wacc"]
    dcf = lambda w: f"NPV({w},{cM('ufcf', 'C')}:{cM('ufcf', 'G')[7:]})+{cM('ebitda', 'G')}*B28/(1+{w})^5"
    ff = [("LBO ability to pay (hurdle +5 to -5 pts)", "=D54", "=D56"),
          ("Trading multiples range", f"={A['comp_lo']}*B5", f"={A['comp_hi']}*B5"),
          ("DCF (WACC +1% / -1%, exit multiple)", "=" + dcf(f"({wacc}+0.01)"), "=" + dcf(f"({wacc}-0.01)"))]
    for i, (lbl, lo, hi) in enumerate(ff):
        r = 81 + i
        put(wsL, f"A{r}", lbl)
        put(wsL, f"B{r}", lo, N1)
        put(wsL, f"C{r}", hi, N1)
        put(wsL, f"D{r}", f"=C{r}-B{r}", N1)
    put(wsL, "A84", "Entry EV (this deal)")
    put(wsL, "B84", "=B7", N1)
    hdr_row(wsL, 87, ["Capital structure", "$M"])
    for i, (lbl, ref) in enumerate([("Term loan B", "=B17"), ("Senior notes", "=B18"), ("Management rollover", "=B21"), ("Sponsor equity", "=B22")]):
        put(wsL, f"A{88 + i}", lbl)
        put(wsL, f"B{88 + i}", ref, N1)
    wsL.column_dimensions["A"].width = 52
    for c in "BCDEFG":
        wsL.column_dimensions[c].width = 17
    wsL.column_dimensions["C"].width = 30

    # ---------------- Dashboard charts
    wsD = W["Dashboard"]
    banner(wsD, "DASHBOARD - live charts (update when you change assumptions)", 20)
    cats = Reference(wsM, min_col=2, max_col=7, min_row=4)

    def mrow(k):
        return Reference(wsM, min_col=2, max_col=7, min_row=R[k])

    def chart(kind, title, anchor, specs, w=15.5, h=8.0):
        ch = BarChart() if kind in ("col", "stack") else LineChart()
        if kind in ("col", "stack"):
            ch.type = "col"
            if kind == "stack":
                ch.grouping, ch.overlap = "stacked", 100
        ch.title, ch.width, ch.height = title, w, h
        for k, lbl, color in specs:
            sr = Series(mrow(k), title=lbl)
            if kind == "line":
                sr.graphicalProperties.line.solidFill, sr.marker.symbol = color, "circle"
            else:
                sr.graphicalProperties.solidFill = color
            ch.series.append(sr)
        ch.set_categories(cats)
        wsD.add_chart(ch, anchor)

    chart("col", "Revenue & adj. EBITDA ($M)", "A4", [("rev", "Revenue", "1F4E79"), ("ebitda", "Adj. EBITDA", "0E7C86")])
    chart("col", "Free cash flow & net income ($M)", "K4", [("fcf", "FCF", "2E9E6B"), ("ni", "Net income", "C9A227")])
    chart("stack", "Debt paydown ($M)", "A21", [("tlb", "Term loan B", "1F4E79"), ("notes", "Senior notes", "8FA9C9")])
    chart("line", "Net leverage (x) vs covenant", "K21", [("lev", "Net debt / EBITDA", "C0392B")])
    wf = BarChart()
    wf.type, wf.grouping, wf.overlap, wf.title, wf.width, wf.height = "col", "stacked", 100, "Value creation bridge ($M)", 15.5, 8.0
    for col, color, nofill in [(3, None, True), (4, "0B1F3A", False), (5, "2E9E6B", False), (6, "C0392B", False)]:
        sr = Series(Reference(wsL, min_col=col, min_row=61, max_row=67), title=wsL.cell(60, col).value)
        if nofill:
            sr.graphicalProperties.noFill = True
            sr.graphicalProperties.line.noFill = True
        else:
            sr.graphicalProperties.solidFill = color
        wf.series.append(sr)
    wf.set_categories(Reference(wsL, min_col=1, min_row=61, max_row=67))
    wsD.add_chart(wf, "A38")
    ffc = BarChart()
    ffc.type, ffc.grouping, ffc.overlap, ffc.title, ffc.width, ffc.height = "bar", "stacked", 100, "Football field - EV ($M)", 15.5, 8.0
    lo = Series(Reference(wsL, min_col=2, min_row=81, max_row=83), title="Low")
    lo.graphicalProperties.noFill = True
    lo.graphicalProperties.line.noFill = True
    rg = Series(Reference(wsL, min_col=4, min_row=81, max_row=83), title="Range")
    rg.graphicalProperties.solidFill = "0E7C86"
    ffc.series.extend([lo, rg])
    ffc.set_categories(Reference(wsL, min_col=1, min_row=81, max_row=83))
    wsD.add_chart(ffc, "K38")
    pie = PieChart()
    pie.title, pie.width, pie.height = "Capital structure at close", 12, 8.0
    pie.add_data(Reference(wsL, min_col=2, min_row=88, max_row=91))
    pie.set_categories(Reference(wsL, min_col=1, min_row=88, max_row=91))
    pie.dataLabels = DataLabelList()
    pie.dataLabels.showPercent = True
    wsD.add_chart(pie, "A55")

    # ---------------- Loadestar_AI sheet
    wsB = W["Loadestar_AI"]
    banner(wsB, "\U0001F916 LOADESTAR AI - HOW CAN I HELP U?", 8)
    wsB.merge_cells("A3:H3")
    put(wsB, "A3", "Type a question in the yellow box (try the drop-down). Change the Target IRR below and I will re-solve the exit multiple and explain what it means.",
        font=Font(italic=True, color="555555"), box=False)
    put(wsB, "A5", "Ask anything:", font=F_B)
    wsB.merge_cells("B5:H5")
    put(wsB, "B5", "what is lbo", font=Font(color="0000FF", size=12, bold=True), fl=YEL)
    dv = DataValidation(type="list", formula1='"what is lbo,what is irr,what is moic,leverage,covenant,bid price,what if,balance sheet check,sbc,risk"', allow_blank=True, showErrorMessage=False)
    wsB.add_data_validation(dv)
    dv.add("B5")
    put(wsB, "A6", "Loadestar AI:", font=F_B)
    wsB.merge_cells("B6:H10")
    FAQ0, n_faq = 36, 19
    kr = f"$A${FAQ0}:$A${FAQ0 + n_faq - 1}"
    match = f"SUMPRODUCT(MAX(ISNUMBER(SEARCH({kr},$B$5))*(ROW({kr})-{FAQ0 - 1})))"
    put(wsB, "B6", f'=IF(TRIM($B$5)="","Ask me about the deal: lbo, irr, moic, leverage, covenant, bid price, what if, balance, sbc, risk, source.",'
                   f'IF({match}=0,"I could not match that. Try: lbo, irr, moic, ebitda, sbc, leverage, covenant, balance, growth, margin, exit, bid, risk, fcf, fee, what if, source, target.",'
                   f'INDEX($B${FAQ0}:$B${FAQ0 + n_faq - 1},{match})))', al=WRAP, font=Font(size=11, color="0B1F3A"), fl="E8F4F8")
    hdr_row(wsB, 12, ["COMMAND CENTER - change the IRR", "Value"])
    put(wsB, "A13", "Target IRR (edit me)", font=F_B)
    put(wsB, "B13", 0.25, PCT, font=Font(color="0000FF", bold=True), fl=YEL)
    put(wsB, "A14", "Apply target to the model? (1 = yes, 0 = no)", font=F_B)
    put(wsB, "B14", 0, "0", font=Font(color="0000FF", bold=True), fl=YEL)
    dv2 = DataValidation(type="list", formula1='"0,1"', allow_blank=False)
    wsB.add_data_validation(dv2)
    dv2.add("B14")
    cc = [("Required exit multiple for target", f"={L['xreq']}", XF), ("Base exit multiple (Assumptions)", f"={A['exit']}", XF),
          ("Model exit multiple in use", f"={L['xm']}", XF), ("Model IRR now", f"={L['irr']}", PCT), ("Model MOIC now", f"={L['moic']}", '0.00"x"')]
    for i, (lbl, f, fmt) in enumerate(cc):
        put(wsB, f"A{15 + i}", lbl)
        put(wsB, f"B{15 + i}", f, fmt, font=F_B)
    wsB.merge_cells("A21:H24")
    put(wsB, "A21", X("What happens: ") + "&" + X("To earn ", (L["tgt"], "0.0%"), " the exit multiple must be ", (L["xreq"], "0.0", "x"), " vs base ", (A["exit"], "0.0", "x"), ". ")[1:]
        + f'&IF({L["dx"]}>0,"That needs multiple expansion beyond your base case, so returns would depend on a richer exit than assumed. ","That is below your base exit multiple, so the target is reachable with room to spare. ")'
        + "&" + X("What if the exit multiple is 3.0x lower than the base? IRR becomes ", ("LBO!$B$73", "0.0%"), " at the entry multiple shown. ")[1:]
        + "&" + X("Net leverage peaks at ", (f"MAX(Model!$B${R['lev']}:$G${R['lev']})", "0.0", "x"), " vs covenant ", (A["cov_lev"], "0.0", "x"), ".")[1:],
        al=WRAP, font=Font(size=11), fl="F5F0FF")
    hdr_row(wsB, 26, ["What-if (entry multiple as modelled)", "Exit multiple", "IRR"])
    for j in range(5):
        put(wsB, f"A{27 + j}", ["Exit -3.0x", "Exit -1.5x", "Base exit", "Exit +1.5x", "Exit +3.0x"][j])
        put(wsB, f"B{27 + j}", f"=LBO!{CL(2 + j)}72", XF)
        put(wsB, f"C{27 + j}", f"=LBO!{CL(2 + j)}75", PCT)
    wsB.conditional_formatting.add("C27:C31", CellIsRule(operator="greaterThanOrEqual", formula=[A["hurdle"]], fill=GREEN))
    wsB.conditional_formatting.add("C27:C31", CellIsRule(operator="lessThan", formula=[A["hurdle"]], fill=RED))
    hdr_row(wsB, FAQ0 - 1, ["Keyword (bot knowledge base)", "Answer (live numbers)"])
    mx = f"MAX(Model!$B${R['lev']}:$G${R['lev']})"
    faq = [
        ("lbo", X("An LBO buys a company with mostly debt plus a sponsor equity check. Here: EV ", (L["ev"], "$#,##0"), "M, new debt ", (L["newdebt"], "$#,##0"), "M (",
                  (A["debt_mult"], "0.0", "x"), " EBITDA), sponsor equity ", (L["spon"], "$#,##0"), "M. Returns come from EBITDA growth, debt paydown and the exit multiple.")),
        ("irr", X("Sponsor IRR is ", (L["irr"], "0.0%"), " (MOIC ", (L["moic"], "0.00", "x"), ") vs hurdle ", (A["hurdle"], "0%"), ": ", (L["verd"], "@") if False else L["verd"][0:0] + "", "")),
        ("moic", X("MOIC is ", (L["moic"], "0.00", "x"), ": sponsor proceeds ", (L["proc"], "$#,##0"), "M on sponsor equity ", (L["spon"], "$#,##0"), "M over 5 years.")),
        ("ebitda", X("LTM adjusted EBITDA is ", (L["ebitda0"], "$#,##0"), "M (", (H["margin"], "0.0%"), " margin) = operating income + D&A + stock comp. Year-5 EBITDA: ", (cM("ebitda", "G"), "$#,##0"), "M.")),
        ("sbc", X("Stock comp was ", (H["sbc"], "$#,##0"), "M LTM. Adjusted EBITDA adds it back; after a take-private the model charges ", (A["sbc"], "0.0%"), " of revenue as cash comp.")),
        ("leverage", X("Net leverage is ", (cM("lev", "B"), "0.0", "x"), " at close, peaks at ", (mx, "0.0", "x"), ", and ends at ", (cM("lev", "G"), "0.0", "x"), " vs covenant ", (A["cov_lev"], "0.0", "x"), ".")),
        ("covenant", X("Covenants: max net leverage ", (A["cov_lev"], "0.0", "x"), ", min interest coverage ", (A["cov_int"], "0.0", "x"), ". Lowest coverage in the plan is ",
                       (f"MIN(Model!$C${R['cov']}:$G${R['cov']})", "0.0", "x"), ".")),
        ("balance", X("Balance sheet check (sum of absolute differences, must be 0): ", (f"SUMPRODUCT(ABS(Model!$B${R['chk']}:$G${R['chk']}))", "0.00"), ". Sources-vs-uses check: ", (L["chk"], "0.000"), ".")),
        ("growth", X("Revenue growth starts at ", (A["g_start"], "0.0%"), " and fades ", (A["g_fade"], "0.0%"), " per year. Year-5 revenue: ", (cM("rev", "G"), "$#,##0"), "M.")),
        ("margin", X("Adjusted EBITDA margin moves from ", (H["margin"], "0.0%"), " to ", (A["m_exit"], "0.0%"), " by year 5.")),
        ("exit", X("Exit multiple in use is ", (L["xm"], "0.0", "x"), " vs entry ", (A["entry"], "0.0", "x"), ". Exit equity before pool: ", (L["eqpre"], "$#,##0"), "M.")),
        ("bid", X("Ability to pay at the ", (A["hurdle"], "0%"), " hurdle: max EV ", ("LBO!$D$55", "$#,##0"), "M (", ("LBO!$E$55", "0.0", "x"), " EBITDA, about ", ("LBO!$F$55", "$#,##0.00"), " per share) vs entry EV ", (L["ev"], "$#,##0"), "M.")),
        ("risk", X("Main risks: exit multiple (", ("LBO!$B$73", "0.0%"), " IRR at the low-exit case), leverage vs covenant (peak ", (mx, "0.0", "x"), "), and stock comp turning into cash cost.")),
        ("fcf", X("Year-1 free cash flow ", (cM("fcf", "C"), "$#,##0"), "M (", (cM("conv", "C"), "0%"), " of EBITDA). Debt repaid over 5 years: ", (f"{cM('debt', 'B')}-{cM('debt', 'G')}", "$#,##0"), "M.")),
        ("fee", X("Fees: transaction ", (L["tx"], "$#,##0"), "M, financing ", (L["fin"], "$#,##0"), "M, exit ", (A["exit_fee"], "0.0%"), " of EV.")),
        ("what if", X("Exit multiple 3.0x lower gives IRR ", ("LBO!$B$75", "0.0%"), "; 3.0x higher gives ", ("LBO!$F$75", "0.0%"), ". See the what-if table above and the Dashboard heatmap.")),
        ("source", X("Data: ", sec["status"], ". Assumptions are editable (blue). Stock price is not in SEC data, so entry is set by multiple.")),
        ("target", X("Change B13 to your target IRR and set B14 = 1. I solve the exit multiple required (currently ", (L["xreq"], "0.0", "x"), ") and re-run the whole model.")),
        ("help", "I answer from the live numbers in this workbook. Keywords: lbo, irr, moic, ebitda, sbc, leverage, covenant, balance, growth, margin, exit, bid, risk, fcf, fee, what if, source, target."),
    ]
    faq[1] = ("irr", X("Sponsor IRR is ", (L["irr"], "0.0%"), " (MOIC ", (L["moic"], "0.00", "x"), ") vs hurdle ", (A["hurdle"], "0%"), ". It is gross of fund fees and carry.") + f'&" Verdict: "&{L["verd"]}')
    assert len(faq) == n_faq
    for i, (kw, f) in enumerate(faq):
        put(wsB, f"A{FAQ0 + i}", kw, font=F_B)
        put(wsB, f"B{FAQ0 + i}", f, al=WRAP)
        wsB.merge_cells(start_row=FAQ0 + i, start_column=2, end_row=FAQ0 + i, end_column=8)
        wsB.row_dimensions[FAQ0 + i].height = 32
    wsB.column_dimensions["A"].width = 44
    for c in "BCDEFGH":
        wsB.column_dimensions[c].width = 16

    # ---------------- Cover
    banner(wsC, f"{sec['name']} - INSTITUTIONAL LBO & SEC PACK", 8)
    wsC["A2"].value = None
    wsC.merge_cells("A3:H4")
    c = put(wsC, "A3", "\U0001F916  LOADESTAR AI  -  HOW CAN I HELP U?   (click to open the assistant)", font=Font(bold=True, color="38BDF8", size=14),
            fl="0B132B", al=Alignment(horizontal="center", vertical="center"), box=False)
    c.hyperlink = Hyperlink(ref="", location="'Loadestar_AI'!B5")
    put(wsC, "A6", "Data status", font=F_B)
    wsC.merge_cells("B6:H6")
    put(wsC, "B6", sec["status"], font=Font(bold=True, color="C0392B" if "ILLUSTRATIVE" in sec["status"] else "1E8449"))
    put(wsC, "A7", "Model integrity", font=F_B)
    wsC.merge_cells("B7:H7")
    put(wsC, "B7", f'=IF(AND(SUMPRODUCT(ABS(Model!B{R["chk"]}:G{R["chk"]}))<0.05,ABS(LBO!B23)<0.001,ABS(LBO!B68)<0.05),"\u2714 ALL CHECKS PASS (balance sheet, sources=uses, value bridge)","\u2716 CHECK FAILED - see Model, LBO")', font=F_B)
    wsC.conditional_formatting.add("B7", FormulaRule(formula=['LEFT(B7,1)="\u2714"'], fill=GREEN))
    wsC.conditional_formatting.add("B7", FormulaRule(formula=['LEFT(B7,1)="\u2716"'], fill=RED))
    kp = [("Entry EV ($M)", "=LBO!B7", N1), ("Sponsor equity ($M)", "=LBO!B22", N1), ("New debt / EBITDA", f"={A['debt_mult']}", XF),
          ("Year-5 adj. EBITDA ($M)", "=LBO!B27", N1), ("Exit multiple used", "=LBO!B28", XF), ("Sponsor MOIC", "=LBO!B37", '0.00"x"'),
          ("Sponsor IRR", "=LBO!B38", PCT), ("Verdict", "=LBO!B40", None), ("Peak net leverage", f"=MAX(Model!B{R['lev']}:G{R['lev']})", XF)]
    hdr_row(wsC, 9, ["Headline", "Value"])
    for i, (lbl, f, fmt) in enumerate(kp):
        put(wsC, f"A{10 + i}", lbl, font=F_B, fl=LIGHT)
        put(wsC, f"B{10 + i}", f, fmt, font=Font(bold=True, size=12))
    wsC.conditional_formatting.add("B16", IconSetRule("3TrafficLights1", "num", [0, 0.15, 0.20]))
    wsC.conditional_formatting.add("B16", CellIsRule(operator="greaterThanOrEqual", formula=[A["hurdle"]], fill=GREEN))
    wsC.conditional_formatting.add("B16", CellIsRule(operator="lessThan", formula=[A["hurdle"]], fill=RED))
    wsC.conditional_formatting.add("B18", CellIsRule(operator="greaterThan", formula=[A["cov_lev"]], fill=RED))
    hdr_row(wsC, 21, ["Contents (click)"])
    for i, n in enumerate(["Assumptions", "SEC_Data", "Model", "LBO", "Dashboard", "Loadestar_AI"]):
        cc_ = wsC.cell(22 + i, 1, n)
        cc_.hyperlink = Hyperlink(ref="", location=f"'{n}'!A1")
        cc_.font = Font(color="0563C1", underline="single")
    wsC.column_dimensions["A"].width = 30
    for c in "BCDEFGH":
        wsC.column_dimensions[c].width = 18
    for ws in wb.worksheets:
        ws.sheet_view.showGridLines = False

    a = {"target_cell": "B13", "apply_cell": "B14", "exit_cell": A["exit"].split("!")[1].replace("$", ""),
         "debt_cell": A["debt_mult"].split("!")[1].replace("$", ""), "growth_cell": A["g_start"].split("!")[1].replace("$", "")}
    # AI sheet tail: macro text
    put(wsB, f"A{FAQ0 + n_faq + 1}", "Optional VBA pop-up (import loadestar_ai.bas, save as .xlsm, assign to a button):", font=F_B, box=False)
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue(), build_vba(a)


# ============================================================================ 3. STREAMLIT LANDING PAGE
def ui() -> None:
    st.set_page_config(page_title="LOADESTAR IB", page_icon="\U0001F916", layout="wide")
    st.markdown("""<div style="background:linear-gradient(90deg,#0B1F3A,#0E7C86);padding:22px 26px;border-radius:12px;color:white">
      <div style="font-size:12px;letter-spacing:2px;color:#9BE7F0;font-weight:700">LOADESTAR IB INTELLIGENCE</div>
      <div style="font-size:30px;font-weight:800">Any listed company, in and out - plus an IB-grade Excel with a built-in AI bot</div></div>""",
                unsafe_allow_html=True)
    c1, c2 = st.columns([4, 1])
    ticker = c1.text_input("Company ticker (or CIK)", value="CWAN")
    c2.write("")
    if c2.button("Generate report", type="primary") or "sec" not in st.session_state:
        with st.spinner("Pulling filings from SEC EDGAR..."):
            st.session_state["sec"] = load_company(ticker)
    sec = st.session_state["sec"]
    (st.warning if "ILLUSTRATIVE" in sec["status"] else st.success)(sec["status"])
    st.header(f"{sec['name']}")
    st.caption(f"CIK {sec['cik'] or 'n/a'} | {sec['sic']} | {sec['exch']} | FYE {sec['fye']}")
    st.subheader("What the company does")
    st.write(sec["desc"])
    s = summarize(sec)
    k = st.columns(5)
    k[0].metric("Revenue ($M)", f"{s['rev']:,.0f}", f"{s['growth']*100:.1f}% YoY")
    k[1].metric("Adj. EBITDA ($M)", f"{s['ebitda']:,.0f}", f"{s['margin']*100:.1f}% margin")
    k[2].metric("Free cash flow ($M)", f"{s['fcf']:,.0f}")
    k[3].metric("Net debt ($M)", f"{s['net_debt']:,.0f}")
    k[4].metric("Net leverage", f"{s['lev']:.1f}x")
    st.subheader("In & out - what the numbers say")
    for line in insights(sec):
        st.markdown(f"- {line}")
    h = sec["hist"]
    df = pd.DataFrame({kk: h[kk] for kk in ["rev", "opinc", "da", "sbc", "ni", "cfo", "capex", "cash", "debt", "assets", "liabilities"] if kk in h}, index=sec["labels"]).T
    st.dataframe(df.round(1), use_container_width=True)
    st.bar_chart(df.loc[["rev", "opinc"]].T)
    st.divider()
    xlsx, vba = build_workbook(sec)
    d1, d2 = st.columns(2)
    d1.download_button("\U0001F4CA Download IB-grade Excel pack", xlsx, file_name=f"LOADESTAR_{sec['query']}_IB_Pack.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", type="primary")
    d2.download_button("\U0001F9E9 Download Loadestar AI pop-up macro (.bas)", vba, file_name="loadestar_ai.bas")
    st.info("In Excel: click the \U0001F916 bar on the Cover to open Loadestar AI. Type a question, or change the Target IRR and set Apply = 1 "
            "to re-solve the exit multiple with the reason and what-ifs. The bot answers from the live workbook numbers (formula/keyword based, no LLM).")


if __name__ == "__main__" and st is not None:
    ui()
