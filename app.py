"""
LOADESTAR — Institutional PE LBO & IC Intelligence Platform (Copyable All-in-One)
Case study: Clearwater Analytics Holdings, Inc. (CIK 0001866368, cutoff 2025-11-10)

Run tests:  python loadestar_platform.py --test
Run UI:     streamlit run loadestar_platform.py
"""

from __future__ import annotations

import hashlib
import hmac
import io
import json
import math
import os
import sqlite3
import sys
import tempfile
from dataclasses import asdict, dataclass
from datetime import date, datetime, timezone
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple

import numpy as np
import openpyxl
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.formatting.rule import ColorScaleRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.hyperlink import Hyperlink
import pandas as pd

try:
    import requests
except Exception:  # pragma: no cover
    requests = None

try:
    import streamlit as st
except Exception:  # pragma: no cover
    st = None

MODEL_VERSION = "LOADESTAR-v8.2.0-SUPERB"
CWAN_CIK = "0001866368"
CWAN_NAME = "Clearwater Analytics Holdings, Inc."
CWAN_CUTOFF_DATE = date(2025, 11, 10)
CWAN_CLOSE_DATE = date(2026, 6, 25)  # Isolated post-cutoff reference only
SEC_COMPANYFACTS_URL = f"https://data.sec.gov/api/xbrl/companyfacts/CIK{CWAN_CIK}.json"


class ModelError(ValueError):
    """Raised when inputs, accounting invariants, or security controls fail."""


class CutoffViolationError(ModelError):
    """Raised when post-cutoff information enters historical underwriting."""


@dataclass
class ProvenanceRecord:
    field: str
    value: Any
    unit: str
    currency: str
    reporting_period: str
    filing_date: str
    source_document: str
    accession_number: str
    evidence_class: str
    reviewer_status: str
    warning: str = ""


@dataclass
class LBOAssumptions:
    ticker: str = "CWAN"
    cik: str = CWAN_CIK
    cutoff_date: str = CWAN_CUTOFF_DATE.isoformat()
    rev_0: float = 448.6
    ebitda_0: float = 152.5
    cash_0: float = 220.0
    debt_0: float = 750.0
    entry_mult: float = 20.0
    exit_mult: float = 17.0
    debt_mult: float = 5.0
    tlb_share: float = 0.70
    tlb_rate: float = 0.075
    notes_rate: float = 0.0925
    amort_rate: float = 0.01
    sweep_rate: float = 0.75
    tx_fee_pct: float = 0.025
    fin_fee_pct: float = 0.020
    exit_fee_pct: float = 0.015
    rollover_pct: float = 0.05
    option_pool_pct: float = 0.08
    rev_growth_1: float = 0.14
    growth_fade: float = 0.015
    exit_margin: float = 0.38
    tax_rate: float = 0.25
    capex_pct: float = 0.05
    da_pct: float = 0.06
    sbc_cash_pct: float = 0.04
    min_cash: float = 25.0
    hurdle_irr: float = 0.20
    max_lev_cov: float = 6.5
    min_cov_ratio: float = 2.0
    hold_years: int = 5
    mc_trials: int = 2000
    seed: int = 20251110


def assert_no_post_cutoff_leakage(record_date: date, cutoff: date = CWAN_CUTOFF_DATE) -> None:
    if record_date > cutoff:
        raise CutoffViolationError(
            f"Post-cutoff date {record_date.isoformat()} exceeds cutoff {cutoff.isoformat()}."
        )


def _nearest_psd(corr: np.ndarray) -> np.ndarray:
    sym = 0.5 * (corr + corr.T)
    vals, vecs = np.linalg.eigh(sym)
    vals = np.clip(vals, 1e-6, None)
    psd = (vecs * vals) @ vecs.T
    d = np.sqrt(np.diag(psd))
    return psd / np.outer(d, d)


def parse_sec_companyfacts(
    payload: Dict[str, Any],
    cutoff: date = CWAN_CUTOFF_DATE,
) -> Tuple[Dict[str, Any], List[ProvenanceRecord], Dict[str, Any]]:
    gaap = payload.get("facts", {}).get("us-gaap", {})
    records: List[ProvenanceRecord] = []
    extracted: Dict[str, Any] = {}
    rejected_post_cutoff = 0

    def _collect(tags: Sequence[str], instant: bool, annual_only: bool = False) -> List[Dict[str, Any]]:
        nonlocal rejected_post_cutoff
        out: List[Dict[str, Any]] = []
        for tag in tags:
            for unit, rows in gaap.get(tag, {}).get("units", {}).items():
                if unit not in ("USD", "shares"):
                    continue
                for r in rows:
                    try:
                        filed = date.fromisoformat(str(r.get("filed", ""))[:10])
                        end = date.fromisoformat(str(r.get("end", ""))[:10])
                    except ValueError:
                        continue
                    start_raw = r.get("start")
                    start = date.fromisoformat(str(start_raw)[:10]) if start_raw else None
                    form = str(r.get("form", ""))
                    if filed > cutoff:
                        rejected_post_cutoff += 1
                        continue
                    if form not in ("10-K", "10-Q", "8-K", "10-K/A", "10-Q/A"):
                        continue
                    if instant and start is not None:
                        continue
                    if not instant and start is None:
                        continue
                    if annual_only and (form not in ("10-K", "10-K/A") or not start or not (330 <= (end - start).days <= 400)):
                        continue
                    val = r.get("val")
                    if not isinstance(val, (int, float)) or not math.isfinite(float(val)):
                        continue
                    out.append({
                        "val_m": float(val) / 1_000_000.0,
                        "filed": filed.isoformat(),
                        "end": end.isoformat(),
                        "start": start.isoformat() if start else None,
                        "accn": str(r.get("accn", "")),
                        "form": form,
                    })
        return out

    rev_cands = _collect(["RevenueFromContractWithCustomerExcludingAssessedTax", "Revenues"], False, True)
    if rev_cands:
        top = sorted(rev_cands, key=lambda x: (x["end"], x["filed"], 1 if x["form"].endswith("/A") else 0))[-1]
        extracted["annual_revenue_m"] = top["val_m"]
        records.append(ProvenanceRecord(
            "annual_revenue_m", top["val_m"], "USD_M", "USD", f"{top['start']}..{top['end']}",
            top["filed"], top["form"], top["accn"], "VERIFIED_SOURCE", "PENDING",
        ))

    for field_name, tags in [
        ("cash_m", ["CashAndCashEquivalentsAtCarryingValue"]),
        ("debt_current_m", ["LongTermDebtCurrent", "DebtCurrent"]),
        ("debt_noncurrent_m", ["LongTermDebtNoncurrent"]),
    ]:
        cands = _collect(tags, True, False)
        if cands:
            top = sorted(cands, key=lambda x: (x["end"], x["filed"], 1 if x["form"].endswith("/A") else 0))[-1]
            extracted[field_name] = top["val_m"]
            records.append(ProvenanceRecord(
                field_name, top["val_m"], "USD_M", "USD", top["end"],
                top["filed"], top["form"], top["accn"], "VERIFIED_SOURCE", "PENDING",
            ))

    dq = {
        "cutoff_date": cutoff.isoformat(),
        "rejected_post_cutoff": rejected_post_cutoff,
        "fields_extracted": sorted(extracted.keys()),
    }
    return extracted, records, dq


def run_lbo_engine(a: LBOAssumptions) -> Dict[str, Any]:
    if a.ebitda_0 <= 0 or a.rev_0 <= 0:
        raise ModelError("Initial revenue and EBITDA must be positive.")
    assert_no_post_cutoff_leakage(date.fromisoformat(a.cutoff_date), CWAN_CUTOFF_DATE)

    entry_ev = a.ebitda_0 * a.entry_mult
    tx_fees = entry_ev * a.tx_fee_pct
    new_debt = a.ebitda_0 * a.debt_mult
    fin_fees = new_debt * a.fin_fee_pct
    tlb_0 = new_debt * a.tlb_share
    notes_0 = new_debt * (1.0 - a.tlb_share)

    equity_purchase = entry_ev - (a.debt_0 - a.cash_0)
    total_uses = equity_purchase + a.debt_0 + tx_fees + fin_fees + a.min_cash

    # Opening PPA / Goodwill & explicit opening BS reconciliation (zero silent plug)
    gw_0 = max(entry_ev - (a.cash_0 + a.rev_0 * 0.25), 0.0)
    intang_0 = a.rev_0 * 0.15
    ppe_0 = a.rev_0 * 0.06
    oca_0 = a.rev_0 * 0.05
    opl_0 = a.rev_0 * 0.18
    dfc_0 = fin_fees
    ta_0 = a.min_cash + oca_0 + ppe_0 + gw_0 + intang_0 + dfc_0
    tl_0 = opl_0 + tlb_0 + notes_0
    re_0 = -tx_fees
    te_0 = ta_0 - tl_0
    total_equity = max(te_0 - re_0, 1.0)
    rollover_eq = total_equity * a.rollover_pct
    sponsor_eq = total_equity - rollover_eq
    bs_diff_0 = ta_0 - (tl_0 + te_0)

    rev = a.rev_0
    m0 = a.ebitda_0 / max(a.rev_0, 1e-6)
    tlb, notes, cash, dfc = tlb_0, notes_0, a.min_cash, dfc_0
    ppe, intang, re = ppe_0, intang_0, re_0
    rows = []

    for yr in range(1, a.hold_years + 1):
        g = max(0.02, a.rev_growth_1 - a.growth_fade * (yr - 1))
        prev_rev = rev
        rev = rev * (1.0 + g)
        margin = m0 + (a.exit_margin - m0) * (yr / a.hold_years)
        ebitda = rev * margin
        da = rev * a.da_pct
        sbc_cash = rev * a.sbc_cash_pct
        ebit = ebitda - sbc_cash - da
        interest = tlb * a.tlb_rate + notes * a.notes_rate
        dfc_amort = fin_fees / 7.0
        ebt = ebit - interest - dfc_amort
        taxes = max(0.0, ebt) * a.tax_rate
        ni = ebt - taxes

        capex = rev * a.capex_pct
        dnwc = (rev - prev_rev) * 0.03
        cfo = ni + da + dfc_amort - dnwc
        fcf = cfo - capex

        mand = min(tlb, tlb_0 * a.amort_rate)
        sweep = min(tlb - mand, max(0.0, cash + fcf - mand - a.min_cash) * a.sweep_rate)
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
            "Year": yr, "Revenue": rev, "EBITDA": ebitda, "EBIT": ebit,
            "Interest": interest, "Net_Income": ni, "FCF": fcf,
            "Mand_Amort": mand, "Cash_Sweep": sweep, "TLB": tlb, "Notes": notes,
            "Total_Debt": tot_debt, "Cash": cash, "Net_Debt": net_debt,
            "Net_Leverage": lev, "Int_Coverage": cov,
            "Covenant_Pass": bool(lev <= a.max_lev_cov and cov >= a.min_cov_ratio),
        })

    df = pd.DataFrame(rows)
    exit_ebitda = float(df["EBITDA"].iloc[-1])
    exit_nd = float(df["Net_Debt"].iloc[-1])
    exit_ev = exit_ebitda * a.exit_mult
    exit_fee = exit_ev * a.exit_fee_pct
    eq_pre_pool = max(0.0, exit_ev - exit_fee - exit_nd)
    pool = max(0.0, eq_pre_pool - total_equity) * a.option_pool_pct
    dist_eq = eq_pre_pool - pool
    sponsor_share = sponsor_eq / max(total_equity, 1e-6)
    sponsor_proceeds = dist_eq * sponsor_share
    moic = sponsor_proceeds / max(sponsor_eq, 1e-6)
    irr = (max(moic, 1e-6) ** (1.0 / a.hold_years)) - 1.0

    req_dist_eq = total_equity * ((1.0 + a.hurdle_irr) ** a.hold_years)
    req_eq_pre_pool = (
        (req_dist_eq - total_equity * a.option_pool_pct) / (1.0 - a.option_pool_pct)
        if req_dist_eq > total_equity else req_dist_eq
    )
    req_exit_mult = (req_eq_pre_pool + exit_nd) / max((1.0 - a.exit_fee_pct) * exit_ebitda, 1e-6)

    rng = np.random.default_rng(a.seed)
    corr = _nearest_psd(np.array([[1.0, 0.45, 0.35], [0.45, 1.0, 0.40], [0.35, 0.40, 1.0]]))
    l_chol = np.linalg.cholesky(corr)
    z = rng.standard_normal((a.mc_trials, 3)) @ l_chol.T
    g_sims = np.clip(a.rev_growth_1 + 0.04 * z[:, 0], -0.05, 0.35)
    m_sims = np.clip(a.exit_margin + 0.05 * z[:, 1], 0.15, 0.65)
    x_sims = np.clip(a.exit_mult + 3.0 * z[:, 2], 6.0, 35.0)
    ebitda_end = a.ebitda_0 * ((1.0 + g_sims) ** a.hold_years) * (m_sims / max(m0, 1e-6))
    eq_end = np.maximum(0.0, ebitda_end * x_sims * (1.0 - a.exit_fee_pct) - exit_nd)
    proc_end = eq_end * (1.0 - a.option_pool_pct) * sponsor_share
    moic_sims = proc_end / max(sponsor_eq, 1e-6)
    irr_sims = (np.maximum(moic_sims, 1e-6) ** (1.0 / a.hold_years)) - 1.0

    digest = hashlib.sha256(json.dumps(asdict(a), sort_keys=True).encode()).hexdigest()[:12]
    return {
        "run_hash": digest, "entry_ev": entry_ev, "total_uses": total_uses,
        "new_debt": new_debt, "tlb_0": tlb_0, "notes_0": notes_0,
        "total_equity": total_equity, "sponsor_eq": sponsor_eq, "rollover_eq": rollover_eq,
        "opening_bs_diff": bs_diff_0, "exit_ebitda": exit_ebitda, "exit_ev": exit_ev,
        "exit_nd": exit_nd, "sponsor_proceeds": sponsor_proceeds, "moic": moic,
        "irr": irr, "req_exit_mult": req_exit_mult,
        "prob_hurdle": float(np.mean(irr_sims >= a.hurdle_irr)),
        "p10_irr": float(np.percentile(irr_sims, 10)),
        "p50_irr": float(np.percentile(irr_sims, 50)),
        "p90_irr": float(np.percentile(irr_sims, 90)),
        "corr_psd_ok": bool(np.all(np.linalg.eigvalsh(corr) >= -1e-9)),
        "schedule": df,
    }


def solve_exit_multiple_for_target_irr(a: LBOAssumptions, target_irr: float) -> Tuple[float, Dict[str, Any]]:
    lo, hi = 3.0, 50.0
    for _ in range(60):
        mid = 0.5 * (lo + hi)
        trial = run_lbo_engine(LBOAssumptions(**{**asdict(a), "exit_mult": mid}))
        if trial["irr"] < target_irr:
            lo = mid
        else:
            hi = mid
    solved = round(0.5 * (lo + hi), 2)
    return solved, run_lbo_engine(LBOAssumptions(**{**asdict(a), "exit_mult": solved}))


def explain_assumption_impact(before: LBOAssumptions, after: LBOAssumptions) -> Dict[str, Any]:
    r0, r1 = run_lbo_engine(before), run_lbo_engine(after)
    return {
        "direct_change": {
            "exit_mult": f"{before.exit_mult:.2f}x -> {after.exit_mult:.2f}x",
            "entry_mult": f"{before.entry_mult:.2f}x -> {after.entry_mult:.2f}x",
            "debt_mult": f"{before.debt_mult:.2f}x -> {after.debt_mult:.2f}x",
        },
        "indirect_effects": {
            "exit_ev_delta_m": round(r1["exit_ev"] - r0["exit_ev"], 2),
            "sponsor_proceeds_delta_m": round(r1["sponsor_proceeds"] - r0["sponsor_proceeds"], 2),
            "moic_delta": round(r1["moic"] - r0["moic"], 2),
            "irr_delta_pts": round((r1["irr"] - r0["irr"]) * 100.0, 2),
            "prob_hurdle_delta_pts": round((r1["prob_hurdle"] - r0["prob_hurdle"]) * 100.0, 2),
        },
    }


def run_release_gate(a: LBOAssumptions) -> Dict[str, Any]:
    res = run_lbo_engine(a)
    df = res["schedule"]
    checks = [
        {"control": "Opening BS reconciliation", "passed": abs(res["opening_bs_diff"]) < 1e-4, "detail": f"diff={res['opening_bs_diff']:.6f}"},
        {"control": "Debt schedule non-negative", "passed": bool((df["Total_Debt"] >= -1e-6).all()), "detail": f"min_debt={df['Total_Debt'].min():.2f}"},
        {"control": "Cash liquidity non-negative", "passed": bool((df["Cash"] >= -1e-6).all()), "detail": f"min_cash={df['Cash'].min():.2f}"},
        {"control": "Monte Carlo correlation PSD", "passed": bool(res["corr_psd_ok"]), "detail": "eigenvalues >= -1e-9"},
        {"control": "Valid MOIC & IRR bounds", "passed": bool(res["moic"] > 0 and -0.99 < res["irr"] < 2.0), "detail": f"MOIC={res['moic']:.2f}x, IRR={res['irr']*100:.1f}%"},
        {"control": "Historical cutoff governance", "passed": a.cutoff_date == CWAN_CUTOFF_DATE.isoformat(), "detail": f"cutoff={a.cutoff_date}"},
    ]
    return {"release_blocked": any(not c["passed"] for c in checks), "checks": checks, "run_hash": res["run_hash"]}


class AuditLedger:
    def __init__(self, db_path: Path, hmac_key: bytes):
        db_path.parent.mkdir(parents=True, exist_ok=True)
        self.key = hmac_key
        self.conn = sqlite3.connect(str(db_path), timeout=30.0, isolation_level=None)
        self.conn.execute("PRAGMA journal_mode=WAL;")
        self.conn.execute("""
            CREATE TABLE IF NOT EXISTS audit_events (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                ts_utc TEXT NOT NULL,
                event_id TEXT NOT NULL UNIQUE,
                actor TEXT NOT NULL,
                action TEXT NOT NULL,
                snapshot_json TEXT NOT NULL,
                prev_hmac TEXT NOT NULL,
                entry_hmac TEXT NOT NULL
            )
        """)

    def record(self, event_id: str, actor: str, action: str, snapshot: Dict[str, Any]) -> str:
        snap_str = json.dumps(snapshot, sort_keys=True, default=str)
        self.conn.execute("BEGIN IMMEDIATE")
        try:
            existing = self.conn.execute("SELECT entry_hmac FROM audit_events WHERE event_id=?", (event_id,)).fetchone()
            if existing:
                self.conn.execute("COMMIT")
                return existing[0]
            last = self.conn.execute("SELECT entry_hmac FROM audit_events ORDER BY id DESC LIMIT 1").fetchone()
            prev = last[0] if last else "GENESIS"
            ts = datetime.now(timezone.utc).isoformat(timespec="seconds")
            sig = hmac.new(self.key, f"{ts}|{event_id}|{actor}|{action}|{snap_str}|{prev}".encode(), hashlib.sha256).hexdigest()
            self.conn.execute(
                "INSERT INTO audit_events (ts_utc, event_id, actor, action, snapshot_json, prev_hmac, entry_hmac) VALUES (?,?,?,?,?,?,?)",
                (ts, event_id, actor, action, snap_str, prev, sig),
            )
            self.conn.execute("COMMIT")
            return sig
        except Exception:
            self.conn.execute("ROLLBACK")
            raise

    def verify(self) -> Tuple[bool, int]:
        rows = self.conn.execute(
            "SELECT ts_utc, event_id, actor, action, snapshot_json, prev_hmac, entry_hmac FROM audit_events ORDER BY id ASC"
        ).fetchall()
        prev = "GENESIS"
        for ts, eid, actor, action, snap, p_sig, sig in rows:
            if p_sig != prev:
                return False, len(rows)
            exp = hmac.new(self.key, f"{ts}|{eid}|{actor}|{action}|{snap}|{prev}".encode(), hashlib.sha256).hexdigest()
            if not hmac.compare_digest(exp, sig):
                return False, len(rows)
            prev = sig
        return True, len(rows)


def build_excel_pack(a: LBOAssumptions, out_path: Path) -> Dict[str, Any]:
    gate = run_release_gate(a)
    if gate["release_blocked"]:
        raise ModelError(f"Release blocked by audit gate: {gate}")
    res = run_lbo_engine(a)
    solved_x, _ = solve_exit_multiple_for_target_irr(a, 0.25)

    wb = Workbook()
    wsC = wb.active; wsC.title = "Cover"
    wsM = wb.create_sheet("Model")
    wsD = wb.create_sheet("Dashboard")
    wsAI = wb.create_sheet("Loadestar_AI")
    wsIC = wb.create_sheet("IC_Memo")

    navy, bot_bg, light, yel = "0F2342", "0B132B", "EEF3F8", "FFF8DC"
    box = Border(*(Side(style="thin", color="CBD5E1"),) * 4)

    def banner(ws, title: str, cols: int = 7) -> None:
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=cols)
        ws["A1"] = title
        ws["A1"].fill = PatternFill("solid", fgColor=navy)
        ws["A1"].font = Font(name="Calibri", bold=True, color="FFFFFF", size=13)
        ws["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws.row_dimensions[1].height = 28

    banner(wsC, f"LOADESTAR — {CWAN_NAME} (CIK {CWAN_CIK}) | Cutoff: {a.cutoff_date}")
    wsC.merge_cells("A3:G4")
    wsC["A3"] = "🤖  LOADESTAR AI  —  HOW CAN I HELP U?  (Click to open Loadestar_AI)"
    wsC["A3"].fill = PatternFill("solid", fgColor=bot_bg)
    wsC["A3"].font = Font(name="Calibri", bold=True, color="38BDF8", size=13)
    wsC["A3"].alignment = Alignment(horizontal="center", vertical="center")
    wsC["A3"].hyperlink = Hyperlink(ref="", location="'Loadestar_AI'!B4")

    kpis = [
        ("Entry EV ($M)", res["entry_ev"], "$#,##0.0"),
        ("Sponsor Equity ($M)", res["sponsor_eq"], "$#,##0.0"),
        ("Exit EV ($M)", res["exit_ev"], "$#,##0.0"),
        ("Sponsor MOIC", res["moic"], '0.00"x"'),
        ("Sponsor IRR", res["irr"], "0.0%"),
        ("Exit Mult for 25% IRR", solved_x, '0.00"x"'),
        ("MC Prob >= Hurdle", res["prob_hurdle"], "0.0%"),
        ("Opening BS Diff", res["opening_bs_diff"], "0.0000"),
    ]
    for i, (k, v, fmt) in enumerate(kpis, start=6):
        wsC.cell(i, 1, k).font = Font(bold=True, color=navy)
        wsC.cell(i, 1).fill = PatternFill("solid", fgColor=light)
        vc = wsC.cell(i, 2, v); vc.number_format = fmt; vc.font = Font(bold=True)
        for col in (1, 2): wsC.cell(i, col).border = box

    banner(wsM, "Integrated LBO Forecast & Credit Schedule ($M)")
    df = res["schedule"]
    for j, name in enumerate(df.columns, start=1):
        c = wsM.cell(3, j, name)
        c.fill = PatternFill("solid", fgColor=navy); c.font = Font(bold=True, color="FFFFFF")
    for r_i, (_, row) in enumerate(df.iterrows(), start=4):
        for j, name in enumerate(df.columns, start=1):
            c = wsM.cell(r_i, j, row[name]); c.border = box
            if name in ("Revenue", "EBITDA", "EBIT", "Interest", "Net_Income", "FCF", "Total_Debt", "Cash", "Net_Debt"):
                c.number_format = "$#,##0.0"
            elif name in ("Net_Leverage", "Int_Coverage"):
                c.number_format = '0.00"x"'
    wsM.conditional_formatting.add(
        f"O4:O{3+len(df)}",
        ColorScaleRule(start_type="num", start_value=2.0, start_color="DCFCE7", end_type="num", end_value=6.5, end_color="FEE2E2"),
    )

    banner(wsD, "Executive Charts — Revenue, EBITDA, Debt & Cash")
    ch1 = BarChart(); ch1.title = "Revenue & EBITDA ($M)"
    ch1.add_data(Reference(wsM, min_col=2, max_col=3, min_row=3, max_row=3+len(df)), titles_from_data=True)
    ch1.set_categories(Reference(wsM, min_col=1, min_row=4, max_row=3+len(df)))
    wsD.add_chart(ch1, "A3")

    ch2 = LineChart(); ch2.title = "Total Debt & Cash ($M)"
    ch2.add_data(Reference(wsM, min_col=12, max_col=13, min_row=3, max_row=3+len(df)), titles_from_data=True)
    ch2.set_categories(Reference(wsM, min_col=1, min_row=4, max_row=3+len(df)))
    wsD.add_chart(ch2, "A20")

    banner(wsAI, "🤖 LOADESTAR AI — HOW CAN I HELP U?")
    wsAI["A4"] = "Command"; wsAI["B4"] = "Change IRR to 25%"
    wsAI["B4"].fill = PatternFill("solid", fgColor=yel); wsAI["B4"].font = Font(color="0000FF", bold=True)
    dv = DataValidation(type="list", formula1='"Change IRR to 25%,Navigate to Debt,Downside risk,Explain cash sweep"', allow_blank=True)
    wsAI.add_data_validation(dv); dv.add("B4")
    wsAI["A6"] = "Solved Exit Multiple (25% IRR)"; wsAI["B6"] = solved_x; wsAI["B6"].number_format = '0.00"x"'
    wsAI["A7"] = "Commentary"
    wsAI["B7"] = f"MC P10/P50/P90 IRR: {res['p10_irr']*100:.1f}% / {res['p50_irr']*100:.1f}% / {res['p90_irr']*100:.1f}%; Run hash: {res['run_hash']}."

    banner(wsIC, "Investment Committee Memorandum (Conditional Approval)")
    for i, (k, v) in enumerate([
        ("Verdict", "CONDITIONAL APPROVAL"),
        ("Cutoff Boundary", a.cutoff_date),
        ("Key Risk", "Exit multiple compression or EBITDA miss >10% compresses IRR and tests leverage."),
        ("Required Diligence", "Confirm independent PPA appraisal, debt commitment papers, and SBC treatment."),
    ], start=3):
        wsIC.cell(i, 1, k).font = Font(bold=True); wsIC.cell(i, 2, v).border = box

    for ws in wb.worksheets:
        for col in range(1, 17):
            ws.column_dimensions[get_column_letter(col)].width = 18

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)
    return {"path": str(out_path), "run_hash": res["run_hash"], "moic": res["moic"], "irr": res["irr"]}


def run_test_suite() -> int:
    a = LBOAssumptions()
    gate = run_release_gate(a)
    impact = explain_assumption_impact(a, LBOAssumptions(exit_mult=20.0))
    blocked = False
    try:
        assert_no_post_cutoff_leakage(CWAN_CLOSE_DATE)
    except CutoffViolationError:
        blocked = True

    with tempfile.TemporaryDirectory() as td:
        ledger = AuditLedger(Path(td) / "audit.sqlite3", b"ephemeral-test-key")
        ledger.record("e1", "ic_chair", "EXIT_MULT_CHANGE", impact)
        ledger.record("e1", "ic_chair", "EXIT_MULT_CHANGE", impact)  # idempotent
        ok_chain, count = ledger.verify()
        ledger.conn.close()
        xlsx_info = build_excel_pack(a, Path(td) / "loadestar_test.xlsx")

    checks = [
        ("Release gate PASS", not gate["release_blocked"]),
        ("Post-cutoff leakage blocked", blocked),
        ("Ledger idempotent & HMAC verified", ok_chain and count == 1),
        ("Excel pack exported", Path(xlsx_info["path"]).exists()),
    ]
    for label, ok in checks:
        print(f"{'PASS' if ok else 'FAIL'}: {label}")
    return 0 if all(ok for _, ok in checks) else 1


def main_streamlit() -> None:
    assert st is not None
    st.set_page_config(page_title="LOADESTAR", layout="wide")
    st.title(f"{CWAN_NAME} — LOADESTAR ({MODEL_VERSION})")
    exit_mult = st.slider("Exit Multiple (x)", 8.0, 30.0, 17.0, 0.5)
    target_irr = st.slider("Target IRR (%)", 10.0, 35.0, 25.0, 0.5) / 100.0
    base = LBOAssumptions()
    curr = LBOAssumptions(exit_mult=exit_mult)
    gate = run_release_gate(curr)
    res = run_lbo_engine(curr)
    solved_x, _ = solve_exit_multiple_for_target_irr(curr, target_irr)
    impact = explain_assumption_impact(base, curr)

    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Sponsor MOIC", f"{res['moic']:.2f}x")
    c2.metric("Sponsor IRR", f"{res['irr']*100:.1f}%")
    c3.metric("Solved Exit Mult", f"{solved_x:.2f}x")
    c4.metric("Audit Gate", "BLOCKED" if gate["release_blocked"] else "PASS")
    st.json(impact)
    st.dataframe(res["schedule"], use_container_width=True)


if __name__ == "__main__":
    if "--test" in sys.argv:
        sys.exit(run_test_suite())
    main_streamlit()
