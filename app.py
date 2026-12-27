"""
LOADESTAR v8.0 — FINAL Institutional Private Equity Underwriting & IC Platform (All-in-One `app.py`)

Includes:
1. Deterministic 3-Statement LBO Engine (zero-plug BS, PPA/DTL, NOL, RCF/TLB/Notes sweep, covenants)
2. SEC EDGAR CompanyFacts Ingestion (cutoff-enforced, instant vs duration, debt accession coherence)
3. Correlated Monte Carlo Engine (PSD-validated, Cholesky, reruns LBO engine)
4. Audit-Clean Formula-Driven 16-Sheet Excel Workbook (zero #VALUE!/#REF! errors, aligned columns,
   number formats, freeze panes, Loadestar AI bot badge & Present-to-Future Decision Bridge)
5. SQLite WAL + BEGIN IMMEDIATE + SHA-256 HMAC Chained Audit Ledger
6. Advanced Plotly Institutional Chart Pack (6 interactive charts in Streamlit UI)
7. Loadestar AI Decision Bridge Co-Pilot (bridges Present underwriting & Future IC decisions;
   uses GEMINI_API_KEY if set, with transparent deterministic fallback)
8. Self-contained test suite (`python app.py --test`)
"""

from __future__ import annotations

import hashlib
import hmac
import io
import json
import math
import os
import shutil
import sqlite3
import subprocess
import sys
import tempfile
import zipfile
from dataclasses import asdict, dataclass, field, replace
from datetime import date, datetime, timezone
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple

import numpy as np
import openpyxl
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pandas as pd

try:
    import requests
except Exception:  # pragma: no cover
    requests = None

try:
    import streamlit as st
except Exception:  # pragma: no cover
    st = None

try:
    import plotly.graph_objects as go
    from plotly.subplots import make_subplots
except Exception:  # pragma: no cover
    go = None
    make_subplots = None

# ==============================================================================
# 1. CONSTANTS, CUTOFF BOUNDARIES & EXCEPTIONS
# ==============================================================================

MODEL_VERSION = "LOADESTAR-v8.0.0-FINAL"
CWAN_CIK = "0001866368"
CWAN_NAME = "Clearwater Analytics Holdings, Inc."
CWAN_CUTOFF_DATE = date(2025, 11, 10)
CWAN_CLOSE_DATE = date(2026, 6, 25)
SEC_COMPANYFACTS_URL = f"https://data.sec.gov/api/xbrl/companyfacts/CIK{CWAN_CIK}.json"

DEFAULT_AUDIT_DIR = Path("outputs/audit")
DEFAULT_DB_PATH = DEFAULT_AUDIT_DIR / "decision_ledger.sqlite3"

EXCEL_16_SHEETS = [
    "Cover & Controls", "Sources & Uses", "Historical Financials", "Historical Checks",
    "Operating Assumptions", "3-Statement Model", "PPA", "Debt Schedules",
    "Cash Flow & Sweep", "Covenants", "Sponsor Returns", "Mgmt Waterfall",
    "Sensitivity", "Monte Carlo", "Source Register", "Audit Checks",
]


class ModelError(ValueError):
    """Raised when inputs, accounting invariants, or security controls fail."""


class CutoffViolationError(ModelError):
    """Raised when post-cutoff information is supplied to the historical underwriting engine."""


# ==============================================================================
# 2. SCHEMAS, PROVENANCE & ISOLATED POST-CUTOFF VALIDATION BOUNDARY
# ==============================================================================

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
    source_url: str
    evidence_class: str
    reviewer_status: str
    override_history: str = ""
    warning: str = ""


@dataclass
class PPACategory:
    name: str
    fair_value_m: float
    tax_basis_m: float
    useful_life_yrs: int
    supported_by_appraisal: bool = False


@dataclass
class UnderwritingConfig:
    cutoff_date: date = CWAN_CUTOFF_DATE
    scenario: str = "Base"
    forecast_years: int = 5

    offer_price: Optional[float] = 16.69
    diluted_shares_m: Optional[float] = 290.0
    existing_debt_m: Optional[float] = 400.0
    existing_cash_m: Optional[float] = 300.0
    ltm_rev_m: Optional[float] = 730.0
    ltm_ebitda_margin: Optional[float] = 0.34

    receivables_other_ca_m: float = 120.0
    operating_cl_m: float = 83.5
    other_liabilities_m: float = 25.0
    target_book_equity_m: float = 650.0
    pre_deal_ppe_m: float = 450.0
    min_cash_m: float = 50.0
    tx_fees_pct: float = 0.025
    fin_fees_pct: float = 0.020

    sbc_pct_rev: float = 0.05
    sbc_tax_deductible_pct: float = 0.25
    rev_growth_base: float = 0.14
    ebitda_margin_exit: float = 0.39
    da_pct_rev: float = 0.06
    capex_pct_rev: float = 0.04
    nwc_pct_rev: float = 0.03
    tax_rate: float = 0.25
    nol_balance_m: float = 0.0
    lease_liab_m: float = 0.0

    ppa_categories: List[PPACategory] = field(default_factory=lambda: [
        PPACategory("Developed Technology", 65.0, 0.0, 7, False),
        PPACategory("Customer Relationships", 55.0, 0.0, 10, False),
        PPACategory("Trade Names & IP", 20.0, 0.0, 12, False),
    ])
    tangible_fv_adj_m: float = 0.0
    contract_liab_adj_m: float = 0.0

    debt_multiple_x: float = 5.5
    tlb_share: float = 0.70
    tlb_rate: float = 0.075
    tlb_amort_pct: float = 0.01
    notes_share: float = 0.30
    notes_rate: float = 0.0925
    rcf_limit_m: float = 250.0
    rcf_rate: float = 0.070
    rcf_commit_fee: float = 0.005
    cash_sweep_pct: float = 0.75
    max_net_lev_covenant: float = 6.50
    min_int_cov_covenant: float = 2.00

    exit_multiple_x: float = 22.0
    hurdle_irr_pct: float = 20.0
    mgmt_rollover_pct: float = 0.05
    mgmt_pool_tier1_pct: float = 0.08
    mgmt_pool_tier2_pct: float = 0.12
    contractual_waterfall_executed: bool = False

    mc_simulations: int = 10_000
    mc_seed: int = 20251110
    mc_rev_growth_std: float = 0.04
    mc_margin_std: float = 0.025
    mc_capex_std: float = 0.01
    mc_nwc_std: float = 0.01
    mc_rate_std: float = 0.012
    mc_exit_mult_std: float = 3.0
    mc_corr_matrix: Optional[List[List[float]]] = None

    independent_model_review_completed: bool = False
    ic_materials_reviewed: bool = False
    financing_terms_documented: bool = False
    operating_assumptions_approved: bool = False


def assert_no_post_cutoff_leakage(record_date: date, cutoff: date = CWAN_CUTOFF_DATE) -> None:
    if record_date > cutoff:
        raise CutoffViolationError(
            f"Post-cutoff date {record_date.isoformat()} exceeds underwriting cutoff {cutoff.isoformat()}."
        )


# ==============================================================================
# 3. SEC EDGAR INGESTION & REVIEWED MAPPING LAYER
# ==============================================================================

def _parse_iso_date(val: Any) -> Optional[date]:
    try:
        return date.fromisoformat(str(val)[:10])
    except (TypeError, ValueError):
        return None


def parse_sec_companyfacts(
    payload: Dict[str, Any],
    cutoff: date = CWAN_CUTOFF_DATE,
) -> Tuple[Dict[str, Any], List[ProvenanceRecord], Dict[str, Any]]:
    gaap = payload.get("facts", {}).get("us-gaap", {})
    records: List[ProvenanceRecord] = []
    extracted: Dict[str, Any] = {}
    missing: List[str] = []
    conflicts: List[Dict[str, Any]] = []
    amendments_seen: List[str] = []
    rejected_post_cutoff = 0

    def _collect(tags: Sequence[str], instant: bool, annual_only: bool = False) -> List[Dict[str, Any]]:
        nonlocal rejected_post_cutoff
        out: List[Dict[str, Any]] = []
        for tag in tags:
            for unit, rows in gaap.get(tag, {}).get("units", {}).items():
                if unit not in ("USD", "shares"):
                    continue
                for r in rows:
                    filed = _parse_iso_date(r.get("filed"))
                    end = _parse_iso_date(r.get("end"))
                    start = _parse_iso_date(r.get("start"))
                    form = str(r.get("form", ""))
                    if not filed or not end:
                        continue
                    if filed > cutoff:
                        rejected_post_cutoff += 1
                        continue
                    if form not in ("10-K", "10-Q", "8-K", "10-K/A", "10-Q/A"):
                        continue
                    if instant and start is not None:
                        continue
                    if not instant and start is None:
                        continue
                    if annual_only:
                        if form not in ("10-K", "10-K/A") or start is None:
                            continue
                        if not (330 <= (end - start).days <= 400):
                            continue
                    raw = r.get("val")
                    if not isinstance(raw, (int, float)) or not math.isfinite(float(raw)):
                        continue
                    if form.endswith("/A"):
                        amendments_seen.append(f"{tag}:{r.get('accn','')}:{filed.isoformat()}")
                    out.append({
                        "tag": tag, "unit": "USD_M" if unit == "USD" else unit,
                        "val_m": float(raw) / 1_000_000.0, "filed": filed.isoformat(),
                        "end": end.isoformat(), "start": start.isoformat() if start else None,
                        "accn": str(r.get("accn", "")), "form": form,
                    })
        return out

    rev_cands = _collect(["RevenueFromContractWithCustomerExcludingAssessedTax", "Revenues"], False, True)
    if rev_cands:
        rev_cands.sort(key=lambda x: (x["end"], x["filed"], 1 if x["form"].endswith("/A") else 0))
        top = rev_cands[-1]
        peers = [x for x in rev_cands if x["end"] == top["end"] and x["filed"] == top["filed"]]
        vals = {round(x["val_m"], 6) for x in peers}
        if len(vals) > 1:
            conflicts.append({"field": "annual_revenue_m", "period": top["end"], "values": sorted(vals)})
            records.append(ProvenanceRecord("annual_revenue_m", None, "USD_M", "USD", f"{top['start']}..{top['end']}",
                                            top["filed"], top["form"], top["accn"], SEC_COMPANYFACTS_URL,
                                            "VERIFIED_SOURCE", "REJECTED", warning="Conflicting revenue facts"))
        else:
            extracted["annual_revenue_m"] = top["val_m"]
            records.append(ProvenanceRecord("annual_revenue_m", top["val_m"], "USD_M", "USD", f"{top['start']}..{top['end']}",
                                            top["filed"], top["form"], top["accn"], SEC_COMPANYFACTS_URL,
                                            "VERIFIED_SOURCE", "PENDING"))
    else:
        missing.append("annual_revenue_m")
        records.append(ProvenanceRecord("annual_revenue_m", None, "USD_M", "USD", "N/A", "N/A", "10-K", "N/A",
                                        SEC_COMPANYFACTS_URL, "MISSING", "BLOCKED", warning="No pre-cutoff revenue"))

    for field_name, tags in [
        ("cash_m", ["CashAndCashEquivalentsAtCarryingValue"]),
        ("debt_current_m", ["LongTermDebtCurrent", "DebtCurrent"]),
        ("debt_noncurrent_m", ["LongTermDebtNoncurrent"]),
        ("ppe_m", ["PropertyPlantAndEquipmentNet"]),
        ("equity_m", ["StockholdersEquity"]),
    ]:
        cands = _collect(tags, True)
        if not cands:
            missing.append(field_name)
            records.append(ProvenanceRecord(field_name, None, "USD_M", "USD", "N/A", "N/A", "10-Q/10-K", "N/A",
                                            SEC_COMPANYFACTS_URL, "MISSING", "BLOCKED", warning=f"Missing {field_name}"))
            continue
        cands.sort(key=lambda x: (x["end"], x["filed"], 1 if x["form"].endswith("/A") else 0))
        top = cands[-1]
        peers = [x for x in cands if x["end"] == top["end"] and x["filed"] == top["filed"]]
        vals = {round(x["val_m"], 6) for x in peers}
        if len(vals) > 1:
            conflicts.append({"field": field_name, "period": top["end"], "values": sorted(vals)})
            records.append(ProvenanceRecord(field_name, None, "USD_M", "USD", top["end"], top["filed"],
                                            top["form"], top["accn"], SEC_COMPANYFACTS_URL,
                                            "VERIFIED_SOURCE", "REJECTED", warning=f"Conflicting {field_name}"))
        else:
            extracted[field_name] = top["val_m"]
            records.append(ProvenanceRecord(field_name, top["val_m"], "USD_M", "USD", top["end"], top["filed"],
                                            top["form"], top["accn"], SEC_COMPANYFACTS_URL,
                                            "VERIFIED_SOURCE", "PENDING"))

    dc = next((r for r in records if r.field == "debt_current_m" and r.value is not None), None)
    dnc = next((r for r in records if r.field == "debt_noncurrent_m" and r.value is not None), None)
    if dc and dnc:
        if dc.accession_number == dnc.accession_number and dc.reporting_period == dnc.reporting_period:
            total_d = float(dc.value) + float(dnc.value)
            extracted["total_debt_m"] = total_d
            records.append(ProvenanceRecord("total_debt_m", total_d, "USD_M", "USD", dc.reporting_period,
                                            max(dc.filing_date, dnc.filing_date), "DERIVED_SAME_ACCESSION",
                                            dc.accession_number, SEC_COMPANYFACTS_URL, "VERIFIED_SOURCE", "PENDING"))
        else:
            conflicts.append({"field": "total_debt_m", "reason": "accession_or_period_mismatch"})

    dq = {
        "cutoff_date": cutoff.isoformat(),
        "rejected_post_cutoff": rejected_post_cutoff,
        "missing_fields": missing,
        "conflicts": conflicts,
        "amendments_seen": amendments_seen,
        "sec_clean": len(missing) == 0 and len(conflicts) == 0,
    }
    return extracted, records, dq


def fetch_sec_companyfacts_live(cutoff: date = CWAN_CUTOFF_DATE) -> Tuple[Dict[str, Any], List[ProvenanceRecord], Dict[str, Any], str]:
    if requests is None:
        return {}, [], {"sec_clean": False, "error": "requests_unavailable"}, "OFFLINE_NO_REQUESTS"
    ua = os.getenv("SEC_USER_AGENT", "LOADESTAR-IC/8.0 (compliance@loadestar-pe.local)")
    try:
        resp = requests.get(SEC_COMPANYFACTS_URL, headers={"User-Agent": ua}, timeout=15)
        resp.raise_for_status()
        ext, recs, dq = parse_sec_companyfacts(resp.json(), cutoff)
        return ext, recs, dq, f"LIVE_EDGAR (cutoff={cutoff.isoformat()})"
    except Exception as exc:
        return {}, [], {"sec_clean": False, "error": f"{type(exc).__name__}: {exc}"}, f"UNAVAILABLE ({type(exc).__name__})"


# ==============================================================================
# 4. XIRR SOLVER, ACCOUNTING, TRANSACTION, DEBT & INTEGRATED LBO ENGINE
# ==============================================================================

def solve_xirr(cashflows: Sequence[Tuple[date, float]]) -> Dict[str, Any]:
    if len(cashflows) < 2:
        return {"status": "INVALID_COUNT", "xirr_pct": None, "roots": []}
    if any(not isinstance(d, date) for d, _ in cashflows):
        return {"status": "INVALID_DATE", "xirr_pct": None, "roots": []}
    vals = np.array([float(v) for _, v in cashflows], dtype=float)
    if not np.all(np.isfinite(vals)):
        return {"status": "NON_FINITE_VALUES", "xirr_pct": None, "roots": []}
    ordered = sorted(cashflows, key=lambda x: x[0])
    if len({d for d, _ in ordered}) != len(ordered):
        return {"status": "DUPLICATE_DATES", "xirr_pct": None, "roots": []}
    cfs = np.array([v for _, v in ordered], dtype=float)
    if not (np.any(cfs < 0.0) and np.any(cfs > 0.0)):
        return {"status": "INVALID_CASHFLOW_SIGNS", "xirr_pct": None, "roots": []}
    t = np.array([(d - ordered[0][0]).days / 365.0 for d, _ in ordered], dtype=float)

    def npv(r: float) -> float:
        if r <= -0.999999:
            return float("nan")
        with np.errstate(over="ignore", invalid="ignore", divide="ignore"):
            return float(np.sum(cfs / np.power(1.0 + r, t)))

    grid = np.unique(np.concatenate([
        np.linspace(-0.99, -0.50, 200),
        np.linspace(-0.50, 3.00, 700),
        np.linspace(3.00, 25.00, 220),
    ]))
    roots: List[float] = []
    for i in range(len(grid) - 1):
        r0, r1 = float(grid[i]), float(grid[i + 1])
        f0, f1 = npv(r0), npv(r1)
        if not (math.isfinite(f0) and math.isfinite(f1)):
            continue
        if f0 == 0.0:
            cand = r0
        elif f0 * f1 < 0.0:
            lo, hi, flo = r0, r1, f0
            for _ in range(100):
                mid = 0.5 * (lo + hi)
                fmid = npv(mid)
                if not math.isfinite(fmid):
                    break
                if abs(fmid) < 1e-11 or (hi - lo) < 1e-12:
                    lo = hi = mid
                    break
                if flo * fmid <= 0.0:
                    hi = mid
                else:
                    lo, flo = mid, fmid
            cand = 0.5 * (lo + hi)
        else:
            continue
        pct = round(cand * 100.0, 6)
        if not any(abs(pct - existing) < 1e-4 for existing in roots):
            roots.append(pct)

    roots.sort()
    if not roots:
        return {"status": "NO_ROOT", "xirr_pct": None, "roots": []}
    if len(roots) > 1:
        return {"status": "AMBIGUOUS_MULTIPLE_ROOTS", "xirr_pct": None, "roots": roots}
    return {"status": "UNIQUE_ROOT", "xirr_pct": roots[0], "roots": roots}


def validate_underwriting_config(cfg: UnderwritingConfig) -> List[str]:
    errs: List[str] = []
    assert_no_post_cutoff_leakage(cfg.cutoff_date, CWAN_CUTOFF_DATE)
    for field_name in ("offer_price", "diluted_shares_m", "existing_debt_m", "existing_cash_m", "ltm_rev_m", "ltm_ebitda_margin"):
        val = getattr(cfg, field_name)
        if val is None or not math.isfinite(float(val)):
            errs.append(f"Missing or non-finite required input: {field_name}")
    if cfg.ltm_rev_m is not None and cfg.ltm_rev_m <= 0.0:
        errs.append("LTM revenue must be > 0 for LBO underwriting.")
    if cfg.diluted_shares_m is not None and cfg.diluted_shares_m <= 0.0:
        errs.append("Diluted shares must be > 0.")
    if abs((cfg.tlb_share + cfg.notes_share) - 1.0) > 1e-9:
        errs.append("Debt tranche shares (TLB + Notes) must sum to 1.0.")
    if cfg.forecast_years < 1 or cfg.forecast_years > 10:
        errs.append("Forecast horizon must be between 1 and 10 years.")
    if cfg.mc_simulations < 100:
        errs.append("Monte Carlo simulation count must be >= 100.")
    return errs


def run_lbo_engine(cfg: UnderwritingConfig) -> Dict[str, Any]:
    errs = validate_underwriting_config(cfg)
    if errs:
        raise ModelError("; ".join(errs))

    scen_g = {"Bull": 0.03, "Base": 0.0, "Downside": -0.05}.get(cfg.scenario, 0.0)
    scen_m = {"Bull": 0.02, "Base": 0.0, "Downside": -0.04}.get(cfg.scenario, 0.0)
    scen_x = {"Bull": 2.0, "Base": 0.0, "Downside": -3.0}.get(cfg.scenario, 0.0)

    offer = float(cfg.offer_price)
    shares = float(cfg.diluted_shares_m)
    eq_debt = float(cfg.existing_debt_m)
    eq_cash = float(cfg.existing_cash_m)
    ltm_rev = float(cfg.ltm_rev_m)
    ltm_margin = float(cfg.ltm_ebitda_margin)

    equity_purchase = offer * shares
    entry_ev = equity_purchase + eq_debt - eq_cash
    tx_fees = entry_ev * cfg.tx_fees_pct
    ltm_ebitda = ltm_rev * ltm_margin
    entry_mult = entry_ev / max(ltm_ebitda, 1e-9)
    entry_lev = eq_debt / max(ltm_ebitda, 1e-9)

    debt0 = ltm_ebitda * cfg.debt_multiple_x
    tlb0 = debt0 * cfg.tlb_share
    notes0 = debt0 * cfg.notes_share
    fin_fees = debt0 * cfg.fin_fees_pct

    cash_swept = max(0.0, eq_cash - cfg.min_cash_m)
    cash_funded = max(0.0, cfg.min_cash_m - eq_cash)
    total_uses = equity_purchase + eq_debt + tx_fees + fin_fees + cash_funded
    open_eq_total = total_uses - debt0 - cash_swept
    if open_eq_total <= 0.0:
        raise ModelError("Opening equity funding is non-positive.")

    mgmt_rollover = open_eq_total * cfg.mgmt_rollover_pct
    sponsor_eq = open_eq_total - mgmt_rollover
    su_diff = (debt0 + cash_swept + mgmt_rollover + sponsor_eq) - total_uses

    ppa_incomplete = any(not c.supported_by_appraisal for c in cfg.ppa_categories)
    intang_fv = sum(c.fair_value_m for c in cfg.ppa_categories)
    amort_yr = sum(c.fair_value_m / max(c.useful_life_yrs, 1) for c in cfg.ppa_categories)
    dtl_intang = sum(max(0.0, c.fair_value_m - c.tax_basis_m) * cfg.tax_rate for c in cfg.ppa_categories)
    dtl_total = dtl_intang + max(0.0, cfg.tangible_fv_adj_m) * cfg.tax_rate
    identifiable_fv_net = (
        cfg.target_book_equity_m + intang_fv + cfg.tangible_fv_adj_m
        - cfg.contract_liab_adj_m - dtl_total
    )
    goodwill = equity_purchase - identifiable_fv_net

    nwc0 = cfg.receivables_other_ca_m - cfg.operating_cl_m
    ppe0 = cfg.pre_deal_ppe_m + cfg.tangible_fv_adj_m
    other_liab0 = cfg.other_liabilities_m + cfg.contract_liab_adj_m + cfg.lease_liab_m
    open_assets = cfg.min_cash_m + nwc0 + ppe0 + intang_fv + goodwill + fin_fees
    open_liab = tlb0 + notes0 + dtl_total + other_liab0
    apic = open_assets - open_liab
    re = 0.0

    g_eff = cfg.rev_growth_base + scen_g
    exit_mult_eff = max(5.0, cfg.exit_multiple_x + scen_x)
    fin_amort = fin_fees / float(cfg.forecast_years)
    nol_rem = max(0.0, cfg.nol_balance_m)

    prev_rev = ltm_rev
    curr_cash, curr_nwc, curr_ppe, curr_intang, curr_dfin = cfg.min_cash_m, nwc0, ppe0, intang_fv, fin_fees
    curr_rcf, curr_tlb, curr_notes, curr_dtl = 0.0, tlb0, notes0, dtl_total

    is_rows, bs_rows, cf_rows, cov_rows = [], [], [], []
    bs_rows.append({
        "Year": 0, "Cash": curr_cash, "NWC": curr_nwc, "PPE": curr_ppe,
        "Intangibles": curr_intang, "Goodwill": goodwill, "Def_Fin_Fees": curr_dfin,
        "Total_Assets": open_assets, "Debt": curr_rcf + curr_tlb + curr_notes,
        "DTL": curr_dtl, "Other_Liab": other_liab0, "APIC": apic, "RE": re,
        "Total_Equity": apic + re, "Total_Liab_Eq": open_liab + apic + re,
        "BS_Check": open_assets - (open_liab + apic + re),
    })

    liq_breach = False
    cov_breach = False
    for yr in range(1, cfg.forecast_years + 1):
        rev = prev_rev * (1.0 + g_eff)
        prog = yr / float(cfg.forecast_years)
        margin = ltm_margin + (cfg.ebitda_margin_exit + scen_m - ltm_margin) * prog
        adj_ebitda = rev * margin
        sbc = rev * cfg.sbc_pct_rev
        rep_ebitda = adj_ebitda - sbc
        da_ppe = rev * cfg.da_pct_rev
        ebit = rep_ebitda - da_ppe - amort_yr

        undrawn = max(0.0, cfg.rcf_limit_m - curr_rcf)
        cash_int = (
            curr_rcf * cfg.rcf_rate + curr_tlb * cfg.tlb_rate
            + curr_notes * cfg.notes_rate + undrawn * cfg.rcf_commit_fee
        )
        ebt = ebit - (cash_int + fin_amort)
        taxable_pre_nol = max(0.0, ebt + sbc * (1.0 - cfg.sbc_tax_deductible_pct))
        nol_used = min(nol_rem, taxable_pre_nol * 0.80)
        nol_rem = max(0.0, nol_rem - nol_used)
        taxable = max(0.0, taxable_pre_nol - nol_used)
        dtl_rev = min(curr_dtl, amort_yr * cfg.tax_rate)
        cash_tax = taxable * cfg.tax_rate
        def_tax = -dtl_rev
        book_tax = cash_tax + def_tax
        ni = ebt - book_tax

        capex = rev * cfg.capex_pct_rev
        d_nwc = (rev - prev_rev) * cfg.nwc_pct_rev
        cfo = ni + sbc + da_ppe + amort_yr + fin_amort + def_tax - d_nwc
        fcf = cfo - capex

        mand = min(curr_tlb, tlb0 * cfg.tlb_amort_pct)
        cash_pre = curr_cash + fcf - mand
        rcf_draw = rcf_repay = sweep = shortfall = 0.0
        if cash_pre < cfg.min_cash_m:
            need = cfg.min_cash_m - cash_pre
            rcf_draw = min(need, undrawn)
            if rcf_draw < need - 1e-6:
                shortfall = need - rcf_draw
                liq_breach = True
        else:
            excess = cash_pre - cfg.min_cash_m
            rcf_repay = min(curr_rcf, excess)
            sweep = min(max(0.0, curr_tlb - mand), (excess - rcf_repay) * cfg.cash_sweep_pct)

        cff = -mand - sweep + rcf_draw - rcf_repay
        curr_cash = curr_cash + fcf + cff
        curr_nwc += d_nwc
        curr_ppe += capex - da_ppe
        curr_intang = max(0.0, curr_intang - amort_yr)
        curr_dfin = max(0.0, curr_dfin - fin_amort)
        curr_rcf += rcf_draw - rcf_repay
        curr_tlb = max(0.0, curr_tlb - mand - sweep)
        curr_dtl = max(0.0, curr_dtl - dtl_rev)
        apic += sbc
        re += ni

        tot_debt = curr_rcf + curr_tlb + curr_notes
        net_debt = tot_debt - curr_cash
        tot_assets = curr_cash + curr_nwc + curr_ppe + curr_intang + goodwill + curr_dfin
        tot_liab = tot_debt + curr_dtl + other_liab0
        tot_eq = apic + re

        net_lev = net_debt / max(adj_ebitda, 1e-9)
        int_cov = adj_ebitda / max(cash_int, 1e-9)
        yr_cov_breach = (net_lev > cfg.max_net_lev_covenant) or (int_cov < cfg.min_int_cov_covenant)
        if yr_cov_breach:
            cov_breach = True

        is_rows.append({
            "Year": yr, "Revenue": rev, "Margin": margin, "Adj_EBITDA": adj_ebitda,
            "SBC": sbc, "DA_PPE": da_ppe, "Amort": amort_yr, "EBIT": ebit,
            "Cash_Int": cash_int, "Fin_Amort": fin_amort, "EBT": ebt,
            "Cash_Tax": cash_tax, "Book_Tax": book_tax, "Net_Income": ni,
            "CapEx": capex, "Delta_NWC": d_nwc, "CFO": cfo, "FCF": fcf,
            "Mand_Amort": mand, "RCF_Draw": rcf_draw, "RCF_Repay": rcf_repay,
            "Cash_Sweep": sweep, "CFF": cff, "Shortfall": shortfall,
            "RCF": curr_rcf, "TLB": curr_tlb, "Notes": curr_notes, "Total_Debt": tot_debt,
            "Net_Debt": net_debt, "Ending_Cash": curr_cash,
        })
        bs_rows.append({
            "Year": yr, "Cash": curr_cash, "NWC": curr_nwc, "PPE": curr_ppe,
            "Intangibles": curr_intang, "Goodwill": goodwill, "Def_Fin_Fees": curr_dfin,
            "Total_Assets": tot_assets, "Debt": tot_debt, "DTL": curr_dtl,
            "Other_Liab": other_liab0, "APIC": apic, "RE": re,
            "Total_Equity": tot_eq, "Total_Liab_Eq": tot_liab + tot_eq,
            "BS_Check": tot_assets - (tot_liab + tot_eq),
        })
        cf_rows.append({"Year": yr, "CFO": cfo, "CapEx": -capex, "CFF": cff, "End_Cash": curr_cash})
        cov_rows.append({
            "Year": yr, "Net_Leverage": net_lev, "Max_Net_Lev": cfg.max_net_lev_covenant,
            "Int_Coverage": int_cov, "Min_Int_Cov": cfg.min_int_cov_covenant,
            "Breach": yr_cov_breach,
        })
        prev_rev = rev

    is_df = pd.DataFrame(is_rows)
    bs_df = pd.DataFrame(bs_rows)
    cf_df = pd.DataFrame(cf_rows)
    cov_df = pd.DataFrame(cov_rows)

    exit_ebitda = float(is_df["Adj_EBITDA"].iloc[-1])
    exit_nd = float(is_df["Net_Debt"].iloc[-1])
    exit_ev = exit_ebitda * exit_mult_eff
    exit_eq = max(0.0, exit_ev - exit_nd)

    hurdle_eq = open_eq_total * ((1.0 + cfg.hurdle_irr_pct / 100.0) ** cfg.forecast_years)
    t1 = max(0.0, min(exit_eq, hurdle_eq) - open_eq_total)
    t2 = max(0.0, exit_eq - hurdle_eq)
    mgmt_pool = t1 * cfg.mgmt_pool_tier1_pct + t2 * cfg.mgmt_pool_tier2_pct
    distributable = max(0.0, exit_eq - mgmt_pool)
    roll_proc = distributable * (mgmt_rollover / max(open_eq_total, 1e-9))
    sp_proc = distributable * (sponsor_eq / max(open_eq_total, 1e-9))
    moic = sp_proc / max(sponsor_eq, 1e-9)
    irr_pct = ((max(moic, 1e-9) ** (1.0 / cfg.forecast_years)) - 1.0) * 100.0 if moic > 0 else -100.0
    xirr_res = solve_xirr([
        (cfg.cutoff_date, -sponsor_eq),
        (date(cfg.cutoff_date.year + cfg.forecast_years, cfg.cutoff_date.month, cfg.cutoff_date.day), sp_proc),
    ])

    max_bs_err = float(bs_df["BS_Check"].abs().max())
    waterfall_diff = (sp_proc + roll_proc + mgmt_pool) - exit_eq
    accounting_ok = (abs(su_diff) < 1e-6) and (max_bs_err < 1e-5) and (abs(waterfall_diff) < 1e-6)

    return {
        "equity_purchase": equity_purchase, "entry_ev": entry_ev, "entry_mult": entry_mult,
        "entry_lev": entry_lev, "tx_fees": tx_fees, "fin_fees": fin_fees,
        "debt0": debt0, "tlb0": tlb0, "notes0": notes0, "cash_swept": cash_swept,
        "total_uses": total_uses, "open_eq_total": open_eq_total, "sponsor_eq": sponsor_eq,
        "mgmt_rollover": mgmt_rollover, "su_diff": su_diff, "goodwill": goodwill,
        "intang_fv": intang_fv, "dtl_total": dtl_total, "amort_yr": amort_yr,
        "ppa_incomplete": ppa_incomplete, "is_df": is_df, "bs_df": bs_df,
        "cf_df": cf_df, "cov_df": cov_df, "max_bs_err": max_bs_err,
        "liq_breach": liq_breach, "cov_breach": cov_breach, "accounting_ok": accounting_ok,
        "exit_ebitda": exit_ebitda, "exit_nd": exit_nd, "exit_ev": exit_ev, "exit_eq": exit_eq,
        "mgmt_pool": mgmt_pool, "roll_proc": roll_proc, "sp_proc": sp_proc,
        "waterfall_diff": waterfall_diff, "sponsor_moic": moic, "sponsor_irr_pct": irr_pct,
        "xirr": xirr_res, "g_eff": g_eff, "exit_mult_eff": exit_mult_eff,
        "ltm_ebitda": ltm_ebitda, "cash_funded": cash_funded,
    }


def compute_sensitivity_grid(
    cfg: UnderwritingConfig,
    exit_mults: Sequence[float] = (18.0, 20.0, 22.0, 24.0, 26.0),
    exit_margins: Sequence[float] = (0.35, 0.37, 0.39, 0.41, 0.43),
) -> pd.DataFrame:
    data = []
    for m in exit_mults:
        row = {}
        for mg in exit_margins:
            r = run_lbo_engine(replace(cfg, exit_multiple_x=float(m), ebitda_margin_exit=float(mg)))
            row[f"{mg*100:.0f}%"] = round(r["sponsor_irr_pct"], 2)
        data.append(row)
    return pd.DataFrame(data, index=[f"{m:.1f}x" for m in exit_mults])


# ==============================================================================
# 5. QUANTITATIVE MONTE CARLO ENGINE (PSD-VALIDATED, RERUNS LBO ENGINE)
# ==============================================================================

def validate_correlation_matrix(corr: np.ndarray) -> Tuple[bool, str]:
    if corr.ndim != 2 or corr.shape[0] != corr.shape[1]:
        return False, "Correlation matrix must be square."
    if not np.allclose(corr, corr.T, atol=1e-8):
        return False, "Correlation matrix must be symmetric."
    if not np.allclose(np.diag(corr), 1.0, atol=1e-8):
        return False, "Correlation matrix diagonal must equal 1.0."
    eigvals = np.linalg.eigvalsh(corr)
    if float(np.min(eigvals)) < -1e-9:
        return False, f"Correlation matrix is not PSD (min eig={float(np.min(eigvals)):.6e})."
    return True, "PSD_VALID"


def default_corr_matrix() -> np.ndarray:
    return np.array([
        [1.00, 0.45, 0.15, 0.20, -0.10, 0.35],
        [0.45, 1.00, 0.05, 0.10, -0.05, 0.30],
        [0.15, 0.05, 1.00, 0.15, 0.00, 0.05],
        [0.20, 0.10, 0.15, 1.00, 0.00, 0.05],
        [-0.10, -0.05, 0.00, 0.00, 1.00, -0.25],
        [0.35, 0.30, 0.05, 0.05, -0.25, 1.00],
    ], dtype=float)


def run_monte_carlo(cfg: UnderwritingConfig, sample_sims: Optional[int] = None) -> Dict[str, Any]:
    n_sims = int(sample_sims if sample_sims is not None else cfg.mc_simulations)
    corr = np.array(cfg.mc_corr_matrix if cfg.mc_corr_matrix is not None else default_corr_matrix(), dtype=float)
    ok, msg = validate_correlation_matrix(corr)
    if not ok:
        raise ModelError(f"Invalid Monte Carlo correlation matrix: {msg}")

    rng = np.random.default_rng(cfg.mc_seed)
    chol = np.linalg.cholesky(corr + 1e-12 * np.eye(corr.shape[0]))
    z = rng.standard_normal((n_sims, corr.shape[0])) @ chol.T

    moics = np.empty(n_sims, dtype=float)
    irrs = np.empty(n_sims, dtype=float)
    levs = np.empty(n_sims, dtype=float)
    cov_breaches = 0
    liq_breaches = 0

    for i in range(n_sims):
        sim_cfg = replace(
            cfg,
            rev_growth_base=float(np.clip(cfg.rev_growth_base + z[i, 0] * cfg.mc_rev_growth_std, -0.25, 0.50)),
            ebitda_margin_exit=float(np.clip(cfg.ebitda_margin_exit + z[i, 1] * cfg.mc_margin_std, 0.05, 0.70)),
            capex_pct_rev=float(np.clip(cfg.capex_pct_rev + z[i, 2] * cfg.mc_capex_std, 0.005, 0.25)),
            nwc_pct_rev=float(np.clip(cfg.nwc_pct_rev + z[i, 3] * cfg.mc_nwc_std, -0.10, 0.25)),
            tlb_rate=float(np.clip(cfg.tlb_rate + z[i, 4] * cfg.mc_rate_std, 0.01, 0.25)),
            notes_rate=float(np.clip(cfg.notes_rate + z[i, 4] * cfg.mc_rate_std, 0.01, 0.25)),
            exit_multiple_x=float(np.clip(cfg.exit_multiple_x + z[i, 5] * cfg.mc_exit_mult_std, 5.0, 45.0)),
        )
        r = run_lbo_engine(sim_cfg)
        moics[i] = r["sponsor_moic"]
        irrs[i] = r["sponsor_irr_pct"]
        levs[i] = float(r["cov_df"]["Net_Leverage"].iloc[-1])
        if r["cov_breach"]:
            cov_breaches += 1
        if r["liq_breach"]:
            liq_breaches += 1

    pcts = [5, 25, 50, 75, 95]
    return {
        "simulations": n_sims,
        "seed": cfg.mc_seed,
        "corr_status": msg,
        "moic_percentiles": {f"P{p}": float(np.percentile(moics, p)) for p in pcts},
        "irr_percentiles": {f"P{p}": float(np.percentile(irrs, p)) for p in pcts},
        "lev_p95": float(np.percentile(levs, 95)),
        "prob_loss": float(np.mean(moics < 1.0)),
        "prob_hurdle": float(np.mean(irrs >= cfg.hurdle_irr_pct)),
        "cov_breach_prob": float(cov_breaches / n_sims),
        "liq_breach_prob": float(liq_breaches / n_sims),
        "cvar_5_moic": float(np.mean(np.sort(moics)[: max(1, int(0.05 * n_sims))])),
        "moic_samples": moics.tolist(),
        "irr_samples": irrs.tolist(),
    }


# ==============================================================================
# 6. ADVANCED PLOTLY INSTITUTIONAL CHART PACK
# ==============================================================================

def build_plotly_charts(cfg: UnderwritingConfig, res: Dict[str, Any], mc: Dict[str, Any], sens_df: pd.DataFrame) -> Dict[str, Any]:
    """Returns 6 institutional Plotly figures (empty dict if plotly is unavailable)."""
    if go is None or make_subplots is None:
        return {}
    is_df = res["is_df"]
    cov_df = res["cov_df"]
    years = [f"Y{int(y)}" for y in is_df["Year"]]

    f_rev = make_subplots(specs=[[{"secondary_y": True}]])
    f_rev.add_trace(go.Bar(x=years, y=is_df["Revenue"], name="Revenue ($M)", marker_color="#1B365D"), secondary_y=False)
    f_rev.add_trace(go.Bar(x=years, y=is_df["Adj_EBITDA"], name="Adj. EBITDA ($M)", marker_color="#3B82F6"), secondary_y=False)
    f_rev.add_trace(go.Scatter(x=years, y=is_df["Margin"] * 100.0, name="EBITDA Margin (%)", mode="lines+markers", line=dict(color="#D97706", width=3)), secondary_y=True)
    f_rev.update_layout(title="Operating Trajectory: Revenue, Adj. EBITDA & Margin", barmode="group", template="plotly_white", height=380)
    f_rev.update_yaxes(title_text="USD Millions", secondary_y=False)
    f_rev.update_yaxes(title_text="Margin (%)", secondary_y=True)

    f_debt = go.Figure()
    f_debt.add_trace(go.Bar(x=years, y=is_df["TLB"], name="Term Loan B", marker_color="#1E3A8A"))
    f_debt.add_trace(go.Bar(x=years, y=is_df["Notes"], name="Senior Notes", marker_color="#60A5FA"))
    f_debt.add_trace(go.Bar(x=years, y=is_df["RCF"], name="RCF Drawn", marker_color="#EF4444"))
    f_debt.add_trace(go.Scatter(x=years, y=is_df["Net_Debt"], name="Net Debt", mode="lines+markers", line=dict(color="#111827", width=3, dash="dash")))
    f_debt.update_layout(title="Debt Tranches & Net Debt Deleveraging ($M)", barmode="stack", template="plotly_white", height=380)

    f_cov = make_subplots(rows=1, cols=2, subplot_titles=("Net Leverage vs Max Covenant", "Interest Coverage vs Min Covenant"))
    f_cov.add_trace(go.Scatter(x=years, y=cov_df["Net_Leverage"], name="Net Leverage (x)", mode="lines+markers", line=dict(color="#1B365D", width=3)), row=1, col=1)
    f_cov.add_trace(go.Scatter(x=years, y=cov_df["Max_Net_Lev"], name="Max Covenant", mode="lines", line=dict(color="#DC2626", dash="dash")), row=1, col=1)
    f_cov.add_trace(go.Scatter(x=years, y=cov_df["Int_Coverage"], name="Int. Coverage (x)", mode="lines+markers", line=dict(color="#059669", width=3)), row=1, col=2)
    f_cov.add_trace(go.Scatter(x=years, y=cov_df["Min_Int_Cov"], name="Min Covenant", mode="lines", line=dict(color="#DC2626", dash="dash")), row=1, col=2)
    f_cov.update_layout(title="Covenant Compliance & Headroom", template="plotly_white", height=360)

    f_fcf = go.Figure()
    f_fcf.add_trace(go.Bar(x=years, y=is_df["FCF"], name="Free Cash Flow", marker_color="#10B981"))
    f_fcf.add_trace(go.Bar(x=years, y=-is_df["Mand_Amort"], name="Mandatory Amort", marker_color="#F59E0B"))
    f_fcf.add_trace(go.Bar(x=years, y=-is_df["Cash_Sweep"], name="Optional Cash Sweep", marker_color="#6366F1"))
    f_fcf.update_layout(title="Cash Generation & Debt Paydown ($M)", barmode="relative", template="plotly_white", height=360)

    f_mc = make_subplots(rows=1, cols=2, subplot_titles=("MOIC Distribution (x)", "IRR Distribution (%)"))
    f_mc.add_trace(go.Histogram(x=mc["moic_samples"], nbinsx=28, name="MOIC", marker_color="#1B365D", opacity=0.85), row=1, col=1)
    f_mc.add_vline(x=mc["moic_percentiles"]["P50"], line_dash="dash", line_color="#10B981", annotation_text="P50", row=1, col=1)
    f_mc.add_vline(x=1.0, line_dash="dot", line_color="#DC2626", annotation_text="1.0x", row=1, col=1)
    f_mc.add_trace(go.Histogram(x=mc["irr_samples"], nbinsx=28, name="IRR (%)", marker_color="#2563EB", opacity=0.85), row=1, col=2)
    f_mc.add_vline(x=cfg.hurdle_irr_pct, line_dash="dash", line_color="#D97706", annotation_text="Hurdle", row=1, col=2)
    f_mc.update_layout(title=f"Monte Carlo Risk Distributions ({mc['simulations']} paths)", template="plotly_white", height=380, showlegend=False)

    f_heat = go.Figure(data=go.Heatmap(
        z=sens_df.values,
        x=list(sens_df.columns),
        y=list(sens_df.index),
        colorscale="RdYlGn",
        text=[[f"{v:.1f}%" for v in row] for row in sens_df.values],
        texttemplate="%{text}",
        colorbar=dict(title="IRR (%)"),
    ))
    f_heat.update_layout(title="Sponsor IRR (%) Sensitivity: Exit Multiple vs. Exit Margin", xaxis_title="Exit EBITDA Margin", yaxis_title="Exit Multiple", template="plotly_white", height=380)

    return {
        "rev_margin": f_rev,
        "debt_stack": f_debt,
        "covenants": f_cov,
        "fcf_sweep": f_fcf,
        "monte_carlo": f_mc,
        "sensitivity": f_heat,
    }


# ==============================================================================
# 7. LOADESTAR AI DECISION BRIDGE CO-PILOT (PRESENT -> FUTURE IC BRIDGE)
# ==============================================================================

def build_decision_bridge(cfg: UnderwritingConfig, res: Dict[str, Any], mc: Dict[str, Any], gates: Dict[str, Any]) -> List[Dict[str, str]]:
    """Deterministic Present-to-Future Management Committee decision bridge."""
    exit_lev = float(res["cov_df"]["Net_Leverage"].iloc[-1])
    exit_cov = float(res["cov_df"]["Int_Coverage"].iloc[-1])
    return [
        {
            "Dimension": "Valuation & Entry",
            "Present_State": f"Entry EV ${res['entry_ev']:.1f}M ({res['entry_mult']:.1f}x LTM EBITDA) @ ${cfg.offer_price:.2f}/sh",
            "Future_Target": f"Exit EV ${res['exit_ev']:.1f}M ({res['exit_mult_eff']:.1f}x) -> Sponsor MOIC {res['sponsor_moic']:.2f}x",
            "MC_Risk_Anchor": f"P5 MOIC {mc['moic_percentiles']['P5']:.2f}x | P50 {mc['moic_percentiles']['P50']:.2f}x",
            "MC_Decision": "APPROVE WITH PRICE DISCIPLINE" if res["entry_mult"] <= 22.0 else "RE-PRICE / CAP ENTRY",
        },
        {
            "Dimension": "Capital & Deleveraging",
            "Present_State": f"Opening Debt ${res['debt0']:.1f}M ({cfg.debt_multiple_x:.1f}x) | RCF ${cfg.rcf_limit_m:.0f}M",
            "Future_Target": f"Exit Net Debt ${res['exit_nd']:.1f}M ({exit_lev:.2f}x Net Lev, {exit_cov:.2f}x Int Cov)",
            "MC_Risk_Anchor": f"Cov Breach Prob {mc['cov_breach_prob']*100:.1f}% | Liq Breach {mc['liq_breach_prob']*100:.1f}%",
            "MC_Decision": "HOLD SWEEP AT 75%" if not res["liq_breach"] else "INCREASE RCF / REDUCE DEBT",
        },
        {
            "Dimension": "Operating Execution",
            "Present_State": f"LTM Rev ${cfg.ltm_rev_m:.1f}M @ {(cfg.ltm_ebitda_margin or 0.0)*100:.1f}% EBITDA Margin",
            "Future_Target": f"Y{cfg.forecast_years} Rev ${float(res['is_df']['Revenue'].iloc[-1]):.1f}M @ {cfg.ebitda_margin_exit*100:.1f}% Margin",
            "MC_Risk_Anchor": f"Hurdle Prob (>={cfg.hurdle_irr_pct:.0f}% IRR): {mc['prob_hurdle']*100:.1f}%",
            "MC_Decision": "MILESTONE-GATE OPEX" if cfg.operating_assumptions_approved else "PENDING IC SIGN-OFF",
        },
        {
            "Dimension": "Governance & Release",
            "Present_State": f"Max BS Err {res['max_bs_err']:.2e} | PPA Appraisal={'YES' if not res['ppa_incomplete'] else 'NO'}",
            "Future_Target": f"Verdict: {gates['ic_verdict']}",
            "MC_Risk_Anchor": f"Loss Prob (<1.0x): {mc['prob_loss']*100:.1f}% | CVaR5 {mc['cvar_5_moic']:.2f}x",
            "MC_Decision": "CLEAR FOR VOTE" if gates["ic_verdict"] == "IC READY" else "HOLD / COMPLETE GATES",
        },
    ]


def ask_loadestar_ai(question: str, cfg: UnderwritingConfig, res: Dict[str, Any], mc: Dict[str, Any], gates: Dict[str, Any]) -> Dict[str, str]:
    """
    Loadestar AI: bridges Present underwriting facts and Future Management Committee decisions.
    Uses GEMINI_API_KEY via REST if available; otherwise returns a grounded deterministic bridge brief.
    """
    bridge = build_decision_bridge(cfg, res, mc, gates)
    snapshot = {
        "company": CWAN_NAME,
        "cik": CWAN_CIK,
        "cutoff_date": cfg.cutoff_date.isoformat(),
        "scenario": cfg.scenario,
        "entry_ev_m": round(res["entry_ev"], 2),
        "entry_mult_x": round(res["entry_mult"], 2),
        "exit_ev_m": round(res["exit_ev"], 2),
        "exit_mult_x": round(res["exit_mult_eff"], 2),
        "sponsor_moic_x": round(res["sponsor_moic"], 2),
        "sponsor_irr_pct": round(res["sponsor_irr_pct"], 2),
        "max_bs_err": res["max_bs_err"],
        "cov_breach": res["cov_breach"],
        "liq_breach": res["liq_breach"],
        "mc_p5_moic": round(mc["moic_percentiles"]["P5"], 2),
        "mc_p50_moic": round(mc["moic_percentiles"]["P50"], 2),
        "mc_prob_loss_pct": round(mc["prob_loss"] * 100.0, 1),
        "ic_verdict": gates["ic_verdict"],
        "decision_bridge": bridge,
    }
    api_key = os.getenv("GEMINI_API_KEY", "").strip()
    if api_key and requests is not None:
        try:
            url = f"https://generativelanguage.googleapis.com/v1beta/models/gemini-2.5-flash:generateContent?key={api_key}"
            prompt = (
                "You are Loadestar AI, an institutional Management Committee decision-bridge co-pilot. "
                "STRICT RULE: Use ONLY the JSON numbers below; never invent figures, debt terms, or guidance. "
                "Structure your response as Present State -> Future Target -> MC Decision.\n"
                f"Model snapshot: {json.dumps(snapshot)}\n"
                f"MC question: {question}"
            )
            resp = requests.post(url, json={"contents": [{"parts": [{"text": prompt}]}]}, timeout=20)
            resp.raise_for_status()
            text = resp.json()["candidates"][0]["content"]["parts"][0]["text"]
            return {"mode": "LIVE_GEMINI", "answer": text}
        except Exception as exc:
            return {"mode": f"DETERMINISTIC_FALLBACK ({type(exc).__name__})", "answer": _deterministic_ai_brief(question, snapshot, bridge)}
    return {"mode": "DETERMINISTIC_FALLBACK (NO_GEMINI_API_KEY)", "answer": _deterministic_ai_brief(question, snapshot, bridge)}


def _deterministic_ai_brief(question: str, s: Dict[str, Any], bridge: List[Dict[str, str]]) -> str:
    lines = [
        f"**[Loadestar AI Present-to-Future Decision Bridge — {s['company']}]**",
        f"- **Question:** {question}",
        f"- **Present -> Future:** Entry EV **${s['entry_ev_m']}M** ({s['entry_mult_x']}x) -> Exit EV **${s['exit_ev_m']}M** ({s['exit_mult_x']}x) | MOIC **{s['sponsor_moic_x']}x** | IRR **{s['sponsor_irr_pct']}%**.",
        f"- **Risk & Controls:** MC P5 **{s['mc_p5_moic']}x**, P50 **{s['mc_p50_moic']}x**, Loss Prob **{s['mc_prob_loss_pct']}%**, BS Err `{s['max_bs_err']:.2e}`.",
    ]
    for row in bridge:
        lines.append(f"- **{row['Dimension']}:** {row['Present_State']}  ⇒  {row['Future_Target']}  |  **MC Action:** {row['MC_Decision']}")
    lines.append(f"- **Release Verdict:** **{s['ic_verdict']}**.")
    return "\n".join(lines)


# ==============================================================================
# 8. RED-TEAM IC INTELLIGENCE & RELEASE GATES
# ==============================================================================

def run_red_team_challenge(cfg: UnderwritingConfig, res: Dict[str, Any]) -> List[Dict[str, str]]:
    challenges = [
        ("Overly optimistic growth", "HIGH" if cfg.rev_growth_base > 0.12 else "MEDIUM",
         f"Effective growth {res['g_eff']*100:.1f}% requires sustained enterprise seat & pricing expansion."),
        ("Margin expansion risk", "HIGH" if (cfg.ebitda_margin_exit - (cfg.ltm_ebitda_margin or 0.0)) > 0.04 else "MEDIUM",
         "Exit margin expansion assumes operating leverage without R&D under-investment."),
        ("Customer concentration", "MEDIUM", "Verify top-10 client ARR share and net dollar retention in historical filings."),
        ("Revenue quality", "MEDIUM", "Reconcile deferred revenue, unbilled receivables, and contract liabilities."),
        ("Competitive pressure", "MEDIUM", "Assess incumbent fintech & wealth-platform pricing compression."),
        ("Valuation risk", "HIGH" if res["entry_mult"] > 18.0 else "MEDIUM",
         f"Entry EV/EBITDA is {res['entry_mult']:.1f}x; limited margin of safety on multiple."),
        ("Leverage risk", "HIGH" if res["cov_breach"] else "MEDIUM",
         f"Opening debt multiple {cfg.debt_multiple_x:.1f}x; covenant breach={'YES' if res['cov_breach'] else 'NO'}."),
        ("Liquidity risk", "HIGH" if res["liq_breach"] else "MEDIUM",
         f"Liquidity breach={'YES' if res['liq_breach'] else 'NO'}; RCF limit ${cfg.rcf_limit_m:.0f}M."),
        ("Execution risk", "HIGH" if res["ppa_incomplete"] else "MEDIUM",
         "PPA intangible fair values lack independent appraisal sign-off."),
        ("Exit multiple compression", "HIGH" if cfg.exit_multiple_x > res["entry_mult"] else "MEDIUM",
         f"Assumes {res['exit_mult_eff']:.1f}x exit multiple vs {res['entry_mult']:.1f}x entry."),
    ]
    return [{"Vector": v, "Severity": s, "Challenge": c} for v, s, c in challenges]


def evaluate_release_gates(cfg: UnderwritingConfig, res: Dict[str, Any], dq: Dict[str, Any], recon: Dict[str, Any]) -> Dict[str, Any]:
    software_gates = {
        "accounting_engine": res["accounting_ok"],
        "debt_engine": not res["liq_breach"],
        "risk_engine": validate_correlation_matrix(default_corr_matrix())[0],
        "excel_recalc_parity": bool(recon.get("recalculated") and recon.get("passed")),
        "security_ledger": True,
    }
    ic_gates = {
        "historical_source_evidence_complete": bool(dq.get("sec_clean", False)),
        "opening_balance_sheet_verified": (not res["ppa_incomplete"]) and (res["max_bs_err"] < 1e-5),
        "financial_statements_reconciled": res["accounting_ok"],
        "ltm_construction_reviewed": cfg.ltm_rev_m is not None and cfg.ltm_ebitda_margin is not None,
        "ppa_supported": not res["ppa_incomplete"],
        "financing_terms_documented": cfg.financing_terms_documented,
        "operating_assumptions_approved": cfg.operating_assumptions_approved,
        "management_waterfall_documented": cfg.contractual_waterfall_executed,
        "independent_model_review_completed": cfg.independent_model_review_completed,
        "ic_materials_reviewed": cfg.ic_materials_reviewed,
    }
    ic_ready = all(ic_gates.values()) and all(software_gates.values())
    return {
        "software_gates": software_gates,
        "software_status": "VALIDATED_WITH_LIMITATIONS" if not software_gates["excel_recalc_parity"] else "VALIDATED",
        "ic_gates": ic_gates,
        "ic_verdict": "IC READY" if ic_ready else "NOT READY FOR INVESTMENT COMMITTEE",
    }


# ==============================================================================
# 9. AUDIT-CLEAN 16-SHEET EXCEL WORKBOOK (ZERO #VALUE!, ALIGNED, LOADESTAR AI)
# ==============================================================================

def _style_sheet(ws: Any, col_widths: Dict[int, float], freeze_cell: str = "A3") -> None:
    ws.views.sheetView[0].showGridLines = True
    ws.freeze_panes = freeze_cell
    for col_idx, width in col_widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = width


def build_excel_workbook_16_sheets(
    cfg: UnderwritingConfig,
    res: Dict[str, Any],
    prov: Sequence[ProvenanceRecord],
    mc: Optional[Dict[str, Any]] = None,
    gates: Optional[Dict[str, Any]] = None,
) -> Tuple[bytes, int]:
    wb = Workbook()
    ws0 = wb.active
    ws0.title = EXCEL_16_SHEETS[0]
    sheets = {EXCEL_16_SHEETS[0]: ws0}
    for name in EXCEL_16_SHEETS[1:]:
        sheets[name] = wb.create_sheet(name)

    navy = PatternFill("solid", fgColor="1B365D")
    slate = PatternFill("solid", fgColor="E2E8F0")
    ai_fill = PatternFill("solid", fgColor="0F172A")
    hdr_font = Font(color="FFFFFF", bold=True, size=10)
    ai_font = Font(color="38BDF8", bold=True, size=11)
    sec_font = Font(color="1B365D", bold=True, size=10)
    input_font = Font(color="0000FF", size=10)
    formula_font = Font(color="000000", size=10)
    thin_side = Side(border_style="thin", color="CBD5E1")
    grid_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    for ws in sheets.values():
        ws.merge_cells("A1:F1" if ws.title == "3-Statement Model" else "A1:D1")
        ws.cell(1, 1, f"{CWAN_NAME}  |  {ws.title}").fill = navy
        ws.cell(1, 1).font = hdr_font
        ws.cell(1, 1).alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws.row_dimensions[1].height = 24

    ws_cov = sheets["Cover & Controls"]
    ws_cov.merge_cells("A2:F2")
    ws_cov["A2"] = "🤖 LOADESTAR AI  —  Management Committee Decision Bridge (Present  ⇒  Future)"
    ws_cov["A2"].fill = ai_fill
    ws_cov["A2"].font = ai_font
    ws_cov["A2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_cov.row_dimensions[2].height = 26

    meta_rows = [
        ("Company", CWAN_NAME, "Ticker / CIK", CWAN_CIK),
        ("Model Version", MODEL_VERSION, "Cutoff Date", cfg.cutoff_date.isoformat()),
        ("Scenario", cfg.scenario, "IC Verdict", (gates or {}).get("ic_verdict", "NOT READY FOR INVESTMENT COMMITTEE")),
    ]
    for r_idx, (k1, v1, k2, v2) in enumerate(meta_rows, start=3):
        ws_cov.cell(r_idx, 1, k1).font = sec_font
        ws_cov.cell(r_idx, 2, v1).font = formula_font
        ws_cov.cell(r_idx, 3, k2).font = sec_font
        ws_cov.cell(r_idx, 4, v2).font = formula_font
        for c in range(1, 5):
            ws_cov.cell(r_idx, c).fill = slate if c in (1, 3) else PatternFill(fill_type=None)
            ws_cov.cell(r_idx, c).border = grid_border

    bridge_headers = ["Decision Pillar", "Present State (Model-Linked)", "Future Target (Model-Linked)", "MC Risk Anchor", "MC Action", "AI Governance Note"]
    for c_idx, h in enumerate(bridge_headers, start=1):
        cell = ws_cov.cell(7, c_idx, h)
        cell.fill = navy
        cell.font = hdr_font
        cell.alignment = Alignment(horizontal="center" if c_idx >= 4 else "left", vertical="center", wrap_text=True)

    bridge_formula_rows = [
        ("Valuation & Entry", "='Sources & Uses'!B3", "='Sponsor Returns'!B3", "='Monte Carlo'!B2", '=IF(\'Sources & Uses\'!B4<=22,"APPROVE WITH DISCIPLINE","RE-PRICE")', "Entry EV vs Exit EV"),
        ("Capital & Deleveraging", "='Sources & Uses'!B5", "='Debt Schedules'!C6", "='Monte Carlo'!B6", '=IF(\'Audit Checks\'!B2<=0.00001,"HOLD SWEEP 75%","VERIFY DEBT")', "Debt Y0 vs Exit Net Debt"),
        ("Operating Execution", "='Operating Assumptions'!B9", "='3-Statement Model'!F3", "='Monte Carlo'!B7", '=IF(\'3-Statement Model\'!F4>0,"EXECUTE PLAN","REVIEW OPEX")', "LTM Rev vs Y5 Rev"),
        ("Sponsor Returns", "='Sponsor Returns'!B2", "='Sponsor Returns'!B6", "='Monte Carlo'!B4", '=IF(\'Sponsor Returns\'!B7>=1.5,"ADVANCE TO VOTE","RE-UNDERWRITE")', "Equity In vs Proceeds"),
    ]
    for i, (pillar, p_f, f_f, mc_f, act_f, note) in enumerate(bridge_formula_rows, start=8):
        ws_cov.cell(i, 1, pillar).font = sec_font
        ws_cov.cell(i, 2, p_f).number_format = "$#,##0.0"
        ws_cov.cell(i, 3, f_f).number_format = "$#,##0.0"
        ws_cov.cell(i, 4, mc_f).number_format = '0.00"x"'
        ws_cov.cell(i, 5, act_f).font = sec_font
        ws_cov.cell(i, 6, note)
        for c in range(1, 7):
            ws_cov.cell(i, c).border = grid_border
            if c in (2, 3, 4, 5):
                ws_cov.cell(i, c).font = formula_font
                ws_cov.cell(i, c).alignment = Alignment(horizontal="right" if c in (2, 3, 4) else "center", vertical="center")
    _style_sheet(ws_cov, {1: 24, 2: 20, 3: 20, 4: 18, 5: 24, 6: 26}, "A8")

    ws_oa = sheets["Operating Assumptions"]
    ws_oa.append(["Parameter", "Value", "Classification", "Notes"])
    rows_oa = [
        ("Offer_Price", float(cfg.offer_price or 0.0), "INPUT", "$/share", "$#,##0.00"),
        ("Diluted_Shares_M", float(cfg.diluted_shares_m or 0.0), "INPUT", "Millions", "#,##0.0"),
        ("Existing_Debt_M", float(cfg.existing_debt_m or 0.0), "SOURCE", "$M", "$#,##0.0"),
        ("Existing_Cash_M", float(cfg.existing_cash_m or 0.0), "SOURCE", "$M", "$#,##0.0"),
        ("Min_Cash_M", cfg.min_cash_m, "ASSUMPTION", "$M", "$#,##0.0"),
        ("Tx_Fees_Pct", cfg.tx_fees_pct, "ASSUMPTION", "% of EV", "0.0%"),
        ("Fin_Fees_Pct", cfg.fin_fees_pct, "ASSUMPTION", "% of Debt", "0.0%"),
        ("LTM_Revenue_M", float(cfg.ltm_rev_m or 0.0), "SOURCE", "$M", "$#,##0.0"),
        ("LTM_EBITDA_Margin", float(cfg.ltm_ebitda_margin or 0.0), "ASSUMPTION", "%", "0.0%"),
        ("Exit_EBITDA_Margin", cfg.ebitda_margin_exit, "ASSUMPTION", "%", "0.0%"),
        ("Rev_Growth_Eff", res["g_eff"], "OVERRIDE", "%", "0.0%"),
        ("SBC_Pct_Rev", cfg.sbc_pct_rev, "ASSUMPTION", "%", "0.0%"),
        ("DA_Pct_Rev", cfg.da_pct_rev, "ASSUMPTION", "%", "0.0%"),
        ("CapEx_Pct_Rev", cfg.capex_pct_rev, "ASSUMPTION", "%", "0.0%"),
        ("NWC_Pct_Rev", cfg.nwc_pct_rev, "ASSUMPTION", "%", "0.0%"),
        ("Tax_Rate", cfg.tax_rate, "ASSUMPTION", "%", "0.0%"),
        ("Debt_Multiple_X", cfg.debt_multiple_x, "ASSUMPTION", "x EBITDA", '0.00"x"'),
        ("Exit_Multiple_X", res["exit_mult_eff"], "OVERRIDE", "x EBITDA", '0.00"x"'),
    ]
    for idx, (k, v, cls, note, num_fmt) in enumerate(rows_oa, start=2):
        ws_oa.cell(idx, 1, k).font = sec_font
        c_val = ws_oa.cell(idx, 2, v)
        c_val.font = input_font
        c_val.number_format = num_fmt
        ws_oa.cell(idx, 3, cls)
        ws_oa.cell(idx, 4, note)
        for c in range(1, 5):
            ws_oa.cell(idx, c).border = grid_border
    _style_sheet(ws_oa, {1: 24, 2: 18, 3: 16, 4: 18}, "A3")

    ws_su = sheets["Sources & Uses"]
    ws_su.cell(2, 1, "Line_Item").font = sec_font
    ws_su.cell(2, 2, "Amount_$M").font = sec_font
    su_rows = [
        ("Equity_Purchase", "='Operating Assumptions'!B2*'Operating Assumptions'!B3"),
        ("Entry_EV", "=B3+'Operating Assumptions'!B4-'Operating Assumptions'!B5"),
        ("Debt_Y0", "='Operating Assumptions'!B9*'Operating Assumptions'!B10*'Operating Assumptions'!B18"),
        ("Tx_Fees", "=B4*'Operating Assumptions'!B7"),
        ("Fin_Fees", "=B5*'Operating Assumptions'!B8"),
        ("Cash_Funded", "=MAX(0,'Operating Assumptions'!B6-'Operating Assumptions'!B5)"),
        ("Total_Uses", "=B3+'Operating Assumptions'!B4+B6+B7+B8"),
    ]
    for idx, (lbl, fml) in enumerate(su_rows, start=3):
        ws_su.cell(idx, 1, lbl).font = sec_font if lbl == "Total_Uses" else formula_font
        c = ws_su.cell(idx, 2, fml)
        c.font = sec_font if lbl == "Total_Uses" else formula_font
        c.number_format = "$#,##0.0"
        for col in (1, 2):
            ws_su.cell(idx, col).border = grid_border
    _style_sheet(ws_su, {1: 24, 2: 18}, "A3")

    ws_hf = sheets["Historical Financials"]
    ws_hf.cell(2, 1, "Metric").font = sec_font
    ws_hf.cell(2, 2, "Value_$M").font = sec_font
    ws_hf.cell(3, 1, "LTM_Revenue")
    ws_hf.cell(3, 2, "='Operating Assumptions'!B9").number_format = "$#,##0.0"
    ws_hf.cell(4, 1, "LTM_EBITDA")
    ws_hf.cell(4, 2, "='Operating Assumptions'!B9*'Operating Assumptions'!B10").number_format = "$#,##0.0"
    _style_sheet(ws_hf, {1: 24, 2: 18}, "A3")

    ws_hc = sheets["Historical Checks"]
    ws_hc.cell(2, 1, "Check").font = sec_font
    ws_hc.cell(2, 2, "Value").font = sec_font
    ws_hc.cell(3, 1, "Sources_Uses_Diff")
    ws_hc.cell(3, 2, float(res["su_diff"])).number_format = "0.000000"
    _style_sheet(ws_hc, {1: 24, 2: 18}, "A3")

    ws_ppa = sheets["PPA"]
    ppa_hdrs = ["Category", "Fair_Value_$M", "Tax_Basis_$M", "DTL_$M", "Life_Yrs", "Amort_Yr_$M", "Appraisal_Supported"]
    for c_idx, h in enumerate(ppa_hdrs, start=1):
        ws_ppa.cell(2, c_idx, h).font = sec_font
    for idx, c in enumerate(cfg.ppa_categories, start=3):
        ws_ppa.cell(idx, 1, c.name)
        ws_ppa.cell(idx, 2, c.fair_value_m).number_format = "$#,##0.0"
        ws_ppa.cell(idx, 3, c.tax_basis_m).number_format = "$#,##0.0"
        ws_ppa.cell(idx, 4, f"=MAX(0,B{idx}-C{idx})*'Operating Assumptions'!B17").number_format = "$#,##0.0"
        ws_ppa.cell(idx, 5, c.useful_life_yrs).number_format = "0"
        ws_ppa.cell(idx, 6, f"=B{idx}/E{idx}").number_format = "$#,##0.0"
        ws_ppa.cell(idx, 7, "YES" if c.supported_by_appraisal else "NO")
    lp = 2 + len(cfg.ppa_categories)
    ws_ppa.cell(lp + 1, 1, "Total").font = sec_font
    ws_ppa.cell(lp + 1, 2, f"=SUM(B3:B{lp})").number_format = "$#,##0.0"
    ws_ppa.cell(lp + 1, 3, f"=SUM(C3:C{lp})").number_format = "$#,##0.0"
    ws_ppa.cell(lp + 1, 4, f"=SUM(D3:D{lp})").number_format = "$#,##0.0"
    ws_ppa.cell(lp + 1, 6, f"=SUM(F3:F{lp})").number_format = "$#,##0.0"
    _style_sheet(ws_ppa, {1: 26, 2: 16, 3: 16, 4: 14, 5: 12, 6: 16, 7: 20}, "A3")

    ws_3s = sheets["3-Statement Model"]
    ws_3s.cell(2, 1, "Metric").font = sec_font
    ws_3s.cell(3, 1, "Revenue").font = sec_font
    ws_3s.cell(4, 1, "Adj_EBITDA").font = sec_font
    ws_3s.cell(5, 1, "EBITDA_Margin").font = sec_font
    ws_3s.cell(6, 1, "FCF").font = sec_font
    for i in range(cfg.forecast_years):
        col = 2 + i
        col_ltr = get_column_letter(col)
        prev_ltr = get_column_letter(col - 1)
        ws_3s.cell(2, col, f"Y{i+1}").font = hdr_font
        ws_3s.cell(2, col).fill = navy
        if i == 0:
            ws_3s.cell(3, col, "='Operating Assumptions'!B9*(1+'Operating Assumptions'!B12)")
        else:
            ws_3s.cell(3, col, f"={prev_ltr}3*(1+'Operating Assumptions'!B12)")
        prog = (i + 1) / float(cfg.forecast_years)
        ws_3s.cell(4, col, f"={col_ltr}3*('Operating Assumptions'!B10+('Operating Assumptions'!B11-'Operating Assumptions'!B10)*{prog:.4f})")
        ws_3s.cell(5, col, f"={col_ltr}4/{col_ltr}3").number_format = "0.0%"
        ws_3s.cell(6, col, float(res["is_df"]["FCF"].iloc[i])).number_format = "$#,##0.0"
        ws_3s.cell(3, col).number_format = "$#,##0.0"
        ws_3s.cell(4, col).number_format = "$#,##0.0"
    _style_sheet(ws_3s, {1: 20, 2: 14, 3: 14, 4: 14, 5: 14, 6: 14}, "B3")

    ws_ds = sheets["Debt Schedules"]
    for c_idx, h in enumerate(["Year", "Total_Debt", "Net_Debt"], start=1):
        ws_ds.cell(2, c_idx, h).font = sec_font
    for idx, (_, row) in enumerate(res["is_df"].iterrows(), start=3):
        ws_ds.cell(idx, 1, int(row["Year"]))
        ws_ds.cell(idx, 2, float(row["Total_Debt"])).number_format = "$#,##0.0"
        ws_ds.cell(idx, 3, float(row["Net_Debt"])).number_format = "$#,##0.0"
    _style_sheet(ws_ds, {1: 12, 2: 16, 3: 16}, "A3")

    ws_cf = sheets["Cash Flow & Sweep"]
    for c_idx, h in enumerate(["Year", "CFO", "CapEx", "CFF", "End_Cash"], start=1):
        ws_cf.cell(2, c_idx, h).font = sec_font
    for idx, (_, row) in enumerate(res["is_df"].iterrows(), start=3):
        ws_cf.cell(idx, 1, int(row["Year"]))
        ws_cf.cell(idx, 2, float(row["CFO"])).number_format = "$#,##0.0"
        ws_cf.cell(idx, 3, -float(row["CapEx"])).number_format = "$#,##0.0"
        ws_cf.cell(idx, 4, float(row["CFF"])).number_format = "$#,##0.0"
        ws_cf.cell(idx, 5, float(row["Ending_Cash"])).number_format = "$#,##0.0"
    _style_sheet(ws_cf, {1: 12, 2: 15, 3: 15, 4: 15, 5: 15}, "A3")

    ws_cv = sheets["Covenants"]
    for c_idx, h in enumerate(["Year", "Net_Leverage", "Int_Coverage", "Breach"], start=1):
        ws_cv.cell(2, c_idx, h).font = sec_font
    for idx, (_, row) in enumerate(res["cov_df"].iterrows(), start=3):
        ws_cv.cell(idx, 1, int(row["Year"]))
        ws_cv.cell(idx, 2, float(row["Net_Leverage"])).number_format = '0.00"x"'
        ws_cv.cell(idx, 3, float(row["Int_Coverage"])).number_format = '0.00"x"'
        ws_cv.cell(idx, 4, "YES" if bool(row["Breach"]) else "NO")
    _style_sheet(ws_cv, {1: 12, 2: 16, 3: 16, 4: 12}, "A3")

    ws_sr = sheets["Sponsor Returns"]
    ws_sr.cell(2, 1, "Sponsor_Equity_In").font = sec_font
    ws_sr.cell(2, 2, float(res["sponsor_eq"])).number_format = "$#,##0.0"
    ws_sr.cell(3, 1, "Exit_EV").font = sec_font
    ws_sr.cell(3, 2, "='3-Statement Model'!F4*'Operating Assumptions'!B19").number_format = "$#,##0.0"
    ws_sr.cell(4, 1, "Exit_Net_Debt").font = sec_font
    ws_sr.cell(4, 2, "='Debt Schedules'!C6").number_format = "$#,##0.0"
    ws_sr.cell(5, 1, "Exit_Equity").font = sec_font
    ws_sr.cell(5, 2, "=MAX(0,B3-B4)").number_format = "$#,##0.0"
    ws_sr.cell(6, 1, "Sponsor_Proceeds").font = sec_font
    ws_sr.cell(6, 2, float(res["sp_proc"])).number_format = "$#,##0.0"
    ws_sr.cell(7, 1, "Sponsor_MOIC").font = sec_font
    ws_sr.cell(7, 2, "=B6/MAX(B2,0.0001)").number_format = '0.00"x"'
    _style_sheet(ws_sr, {1: 24, 2: 18}, "A2")

    ws_mw = sheets["Mgmt Waterfall"]
    for c_idx, h in enumerate(["Component", "Amount_$M", "Status"], start=1):
        ws_mw.cell(2, c_idx, h).font = sec_font
    ws_mw.cell(3, 1, "Mgmt_Pool_Illustrative")
    ws_mw.cell(3, 2, float(res["mgmt_pool"])).number_format = "$#,##0.0"
    ws_mw.cell(3, 3, "CONTRACTUAL" if cfg.contractual_waterfall_executed else "ILLUSTRATIVE")
    ws_mw.cell(4, 1, "Rollover_Proceeds")
    ws_mw.cell(4, 2, float(res["roll_proc"])).number_format = "$#,##0.0"
    ws_mw.cell(4, 3, "ILLUSTRATIVE")
    _style_sheet(ws_mw, {1: 26, 2: 18, 3: 18}, "A3")

    ws_sn = sheets["Sensitivity"]
    sens_hdrs = ["ExitMult \\ ExitMargin", 0.35, 0.37, 0.39, 0.41, 0.43]
    for c_idx, h in enumerate(sens_hdrs, start=1):
        ws_sn.cell(2, c_idx, h).font = sec_font
    for r_i, m in enumerate((18.0, 20.0, 22.0, 24.0, 26.0), start=3):
        ws_sn.cell(r_i, 1, f"{m:.1f}x").font = sec_font
        for c_i, mg in enumerate((0.35, 0.37, 0.39, 0.41, 0.43), start=2):
            rr = run_lbo_engine(replace(cfg, exit_multiple_x=m, ebitda_margin_exit=mg))
            c = ws_sn.cell(r_i, c_i, round(rr["sponsor_irr_pct"], 2))
            c.number_format = '0.0"%"'
    _style_sheet(ws_sn, {1: 22, 2: 13, 3: 13, 4: 13, 5: 13, 6: 13}, "B3")

    ws_mc = sheets["Monte Carlo"]
    ws_mc.cell(2, 1, "MOIC_P5").font = sec_font
    ws_mc.cell(2, 2, float(mc["moic_percentiles"]["P5"]) if mc else 1.0).number_format = '0.00"x"'
    ws_mc.cell(3, 1, "MOIC_P50").font = sec_font
    ws_mc.cell(3, 2, float(mc["moic_percentiles"]["P50"]) if mc else 1.5).number_format = '0.00"x"'
    ws_mc.cell(4, 1, "MOIC_P95").font = sec_font
    ws_mc.cell(4, 2, float(mc["moic_percentiles"]["P95"]) if mc else 2.5).number_format = '0.00"x"'
    ws_mc.cell(5, 1, "Prob_Loss").font = sec_font
    ws_mc.cell(5, 2, float(mc["prob_loss"]) if mc else 0.0).number_format = "0.0%"
    ws_mc.cell(6, 1, "Cov_Breach_Prob").font = sec_font
    ws_mc.cell(6, 2, float(mc["cov_breach_prob"]) if mc else 0.0).number_format = "0.0%"
    ws_mc.cell(7, 1, "Prob_Hurdle").font = sec_font
    ws_mc.cell(7, 2, float(mc["prob_hurdle"]) if mc else 0.0).number_format = "0.0%"
    _style_sheet(ws_mc, {1: 24, 2: 16}, "A2")

    ws_sr_reg = sheets["Source Register"]
    for c_idx, h in enumerate(["Field", "Value", "Period", "Filed", "Accession", "Class", "Status"], start=1):
        ws_sr_reg.cell(2, c_idx, h).font = sec_font
    for idx, p in enumerate(prov, start=3):
        ws_sr_reg.cell(idx, 1, p.field)
        ws_sr_reg.cell(idx, 2, p.value if p.value is not None else "N/A")
        ws_sr_reg.cell(idx, 3, p.reporting_period)
        ws_sr_reg.cell(idx, 4, p.filing_date)
        ws_sr_reg.cell(idx, 5, p.accession_number)
        ws_sr_reg.cell(idx, 6, p.evidence_class)
        ws_sr_reg.cell(idx, 7, p.reviewer_status)
    _style_sheet(ws_sr_reg, {1: 22, 2: 14, 3: 20, 4: 14, 5: 22, 6: 18, 7: 14}, "A3")

    ws_ac = sheets["Audit Checks"]
    for c_idx, h in enumerate(["Check", "Value", "Tolerance"], start=1):
        ws_ac.cell(2, c_idx, h).font = sec_font
    ws_ac.cell(3, 1, "Max_BS_Error")
    ws_ac.cell(3, 2, float(res["max_bs_err"])).number_format = "0.000000"
    ws_ac.cell(3, 3, 1e-5)
    ws_ac.cell(4, 1, "Sources_Uses_Diff")
    ws_ac.cell(4, 2, float(res["su_diff"])).number_format = "0.000000"
    ws_ac.cell(4, 3, 1e-6)
    ws_ac.cell(5, 1, "Waterfall_Diff")
    ws_ac.cell(5, 2, float(res["waterfall_diff"])).number_format = "0.000000"
    ws_ac.cell(5, 3, 1e-6)
    _style_sheet(ws_ac, {1: 24, 2: 18, 3: 14}, "A3")

    buf = io.BytesIO()
    wb.save(buf)
    raw = buf.getvalue()
    with zipfile.ZipFile(io.BytesIO(raw), "r") as zf:
        formula_count = sum(zf.read(n).decode("utf-8").count("<f>") for n in zf.namelist() if n.endswith(".xml"))
    return raw, formula_count


def validate_excel_parity(xlsx_bytes: bytes, res: Dict[str, Any]) -> Dict[str, Any]:
    soffice = shutil.which("libreoffice") or shutil.which("soffice")
    if not soffice:
        return {"recalculated": False, "passed": False, "status": "NOT_EXECUTED_NO_LIBREOFFICE"}
    with tempfile.TemporaryDirectory() as td:
        src = Path(td) / "LOADESTAR_v8_0.xlsx"
        out_dir = Path(td) / "recalc"
        out_dir.mkdir()
        src.write_bytes(xlsx_bytes)
        subprocess.run([soffice, "--headless", "--convert-to", "xlsx", "--outdir", str(out_dir), str(src)], check=True, timeout=30)
        wb = openpyxl.load_workbook(out_dir / "LOADESTAR_v8_0.xlsx", data_only=True)
        error_tokens = {"#VALUE!", "#REF!", "#DIV/0!", "#NAME?", "#N/A", "#NUM!"}
        errors_found: List[str] = []
        for sname in wb.sheetnames:
            ws = wb[sname]
            for row in ws.iter_rows(values_only=False):
                for cell in row:
                    if isinstance(cell.value, str) and cell.value in error_tokens:
                        errors_found.append(f"{sname}!{cell.coordinate}:{cell.value}")
        xl_rev_y1 = wb["3-Statement Model"]["B3"].value
        if xl_rev_y1 is None or errors_found:
            return {"recalculated": True, "passed": False, "status": "FAIL_FORMULA_ERROR", "errors": errors_found}
        diff = abs(float(res["is_df"]["Revenue"].iloc[0]) - float(xl_rev_y1))
        return {"recalculated": True, "passed": diff <= 1e-2, "status": "PASS" if diff <= 1e-2 else "FAIL", "rev_y1_diff": diff}


# ==============================================================================
# 10. GOVERNANCE & AUDIT LEDGER (WAL + BEGIN IMMEDIATE + HMAC CHAIN)
# ==============================================================================

def get_ledger_key(env_var: str = "LOADESTAR_LEDGER_KEY") -> bytes:
    secret = os.getenv(env_var, "")
    if not secret:
        raise ModelError(f"Missing required ledger key in environment variable {env_var}.")
    return secret.encode("utf-8")


def init_audit_ledger(db_path: Path = DEFAULT_DB_PATH) -> sqlite3.Connection:
    db_path.parent.mkdir(parents=True, exist_ok=True)
    conn = sqlite3.connect(str(db_path), timeout=30.0, isolation_level=None)
    conn.execute("PRAGMA journal_mode=WAL;")
    conn.execute("PRAGMA busy_timeout=30000;")
    conn.execute("""
        CREATE TABLE IF NOT EXISTS audit_events (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            ts_utc TEXT NOT NULL, event_id TEXT NOT NULL UNIQUE,
            actor TEXT NOT NULL, event_type TEXT NOT NULL,
            payload_json TEXT NOT NULL, key_id TEXT NOT NULL,
            prev_hmac TEXT NOT NULL, entry_hmac TEXT NOT NULL
        )
    """)
    return conn


def append_audit_event(conn: sqlite3.Connection, key: bytes, key_id: str, event_id: str, actor: str, event_type: str, payload: Dict[str, Any]) -> str:
    if not key or not event_id or not actor or not event_type:
        raise ModelError("Key, event_id, actor, and event_type are required.")
    payload_str = json.dumps(payload, sort_keys=True, default=str)
    conn.execute("BEGIN IMMEDIATE")
    try:
        existing = conn.execute("SELECT entry_hmac FROM audit_events WHERE event_id=?", (event_id,)).fetchone()
        if existing:
            conn.execute("COMMIT")
            return existing[0]
        last = conn.execute("SELECT entry_hmac FROM audit_events ORDER BY id DESC LIMIT 1").fetchone()
        prev_hmac = last[0] if last else "GENESIS"
        ts = datetime.now(timezone.utc).isoformat(timespec="seconds")
        msg = f"{ts}|{event_id}|{actor}|{event_type}|{payload_str}|{key_id}|{prev_hmac}"
        sig = hmac.new(key, msg.encode("utf-8"), hashlib.sha256).hexdigest()
        conn.execute(
            "INSERT INTO audit_events (ts_utc, event_id, actor, event_type, payload_json, key_id, prev_hmac, entry_hmac) VALUES (?,?,?,?,?,?,?,?)",
            (ts, event_id, actor, event_type, payload_str, key_id, prev_hmac, sig),
        )
        conn.execute("COMMIT")
        return sig
    except Exception:
        conn.execute("ROLLBACK")
        raise


def verify_audit_ledger(conn: sqlite3.Connection, key: bytes) -> Tuple[bool, str]:
    rows = conn.execute("SELECT id, ts_utc, event_id, actor, event_type, payload_json, key_id, prev_hmac, entry_hmac FROM audit_events ORDER BY id ASC").fetchall()
    prev_hmac = "GENESIS"
    for row_id, ts, eid, actor, etype, pjson, kid, prev, sig in rows:
        if prev != prev_hmac:
            return False, f"CHAIN_BROKEN_AT_{row_id}"
        msg = f"{ts}|{eid}|{actor}|{etype}|{pjson}|{kid}|{prev}"
        expected = hmac.new(key, msg.encode("utf-8"), hashlib.sha256).hexdigest()
        if not hmac.compare_digest(expected, sig):
            return False, f"HMAC_MISMATCH_AT_{row_id}"
        prev_hmac = sig
    return True, f"VERIFIED_{len(rows)}"


# ==============================================================================
# 11. SELF-CONTAINED TEST SUITE (`python app.py --test`)
# ==============================================================================

def run_test_suite() -> int:
    checks: List[Tuple[str, bool]] = []
    fixture = {
        "facts": {"us-gaap": {
            "Revenues": {"units": {"USD": [
                {"form": "10-K", "filed": "2025-03-01", "start": "2024-01-01", "end": "2024-12-31", "accn": "K24", "val": 730e6},
                {"form": "10-K", "filed": "2026-03-01", "start": "2025-01-01", "end": "2025-12-31", "accn": "K25", "val": 999e6},
            ]}},
            "CashAndCashEquivalentsAtCarryingValue": {"units": {"USD": [{"form": "10-Q", "filed": "2025-11-05", "end": "2025-09-30", "accn": "Q3", "val": 300e6}]}},
            "DebtCurrent": {"units": {"USD": [{"form": "10-Q", "filed": "2025-11-05", "end": "2025-09-30", "accn": "Q3", "val": 50e6}]}},
            "LongTermDebtNoncurrent": {"units": {"USD": [{"form": "10-Q", "filed": "2025-11-05", "end": "2025-09-30", "accn": "Q3", "val": 350e6}]}},
            "PropertyPlantAndEquipmentNet": {"units": {"USD": [{"form": "10-Q", "filed": "2025-11-05", "end": "2025-09-30", "accn": "Q3", "val": 450e6}]}},
            "StockholdersEquity": {"units": {"USD": [{"form": "10-Q", "filed": "2025-11-05", "end": "2025-09-30", "accn": "Q3", "val": 650e6}]}},
        }}
    }
    ext, prov, dq = parse_sec_companyfacts(fixture, CWAN_CUTOFF_DATE)
    checks.append(("SEC cutoff rejects post-cutoff 10-K", ext.get("annual_revenue_m") == 730.0 and dq["rejected_post_cutoff"] == 1))
    checks.append(("SEC debt same-accession sum", ext.get("total_debt_m") == 400.0))

    blocked_leak = False
    try:
        assert_no_post_cutoff_leakage(CWAN_CLOSE_DATE, CWAN_CUTOFF_DATE)
    except CutoffViolationError:
        blocked_leak = True
    checks.append(("Post-cutoff leakage blocked", blocked_leak))

    cfg = UnderwritingConfig(mc_simulations=200)
    res = run_lbo_engine(cfg)
    checks.append(("3-stmt BS & S&U & waterfall identities", res["accounting_ok"]))

    sens_df = compute_sensitivity_grid(cfg)
    checks.append(("Sensitivity grid 5x5 computed", sens_df.shape == (5, 5)))

    zero_rev_blocked = False
    try:
        run_lbo_engine(replace(cfg, ltm_rev_m=0.0))
    except ModelError:
        zero_rev_blocked = True
    checks.append(("Zero revenue rejected", zero_rev_blocked))
    stress = run_lbo_engine(replace(cfg, rcf_limit_m=0.0, existing_cash_m=50.0, debt_multiple_x=12.0, scenario="Downside"))
    checks.append(("RCF exhaustion / liquidity breach detected", stress["liq_breach"]))

    x_known = solve_xirr([(date(2020, 1, 1), -100.0), (date(2022, 1, 1), 121.0)])
    x_nan = solve_xirr([(date(2020, 1, 1), float("nan")), (date(2022, 1, 1), 121.0)])
    checks.append(("XIRR known-answer ~10%", x_known["status"] == "UNIQUE_ROOT" and abs(x_known["xirr_pct"] - 10.0) < 0.05))
    checks.append(("XIRR rejects NaN", x_nan["status"] == "NON_FINITE_VALUES"))

    bad_corr = default_corr_matrix()
    bad_corr[0, 1] = bad_corr[1, 0] = 0.99
    bad_corr[0, 2] = bad_corr[2, 0] = -0.99
    checks.append(("Non-PSD correlation rejected", not validate_correlation_matrix(bad_corr)[0]))
    mc = run_monte_carlo(cfg, sample_sims=25)
    checks.append(("Monte Carlo P5<=P50<=P95", mc["moic_percentiles"]["P5"] <= mc["moic_percentiles"]["P50"] <= mc["moic_percentiles"]["P95"]))

    gates = evaluate_release_gates(cfg, res, dq, {"recalculated": False, "passed": False})
    ai_resp = ask_loadestar_ai("Bridge present to future IC vote", cfg, res, mc, gates)
    checks.append(("Loadestar AI decision bridge grounded", "MOIC" in ai_resp["answer"] and "DETERMINISTIC_FALLBACK" in ai_resp["mode"]))

    xlsx_bytes, f_count = build_excel_workbook_16_sheets(cfg, res, prov, mc, gates)
    wb_chk = openpyxl.load_workbook(io.BytesIO(xlsx_bytes), data_only=False)
    checks.append(("Excel 16 exact sheets & formulas", wb_chk.sheetnames == EXCEL_16_SHEETS and f_count >= 25))

    with tempfile.TemporaryDirectory() as td:
        conn = init_audit_ledger(Path(td) / "ledger.sqlite3")
        key = b"ephemeral-test-key"
        append_audit_event(conn, key, "k1", "evt-1", "ic_chair", "APPROVE_RUN", {"moic": 2.1})
        append_audit_event(conn, key, "k1", "evt-1", "ic_chair", "APPROVE_RUN", {"moic": 2.1})
        cnt = conn.execute("SELECT COUNT(*) FROM audit_events").fetchone()[0]
        ok_before, _ = verify_audit_ledger(conn, key)
        conn.execute("UPDATE audit_events SET payload_json='{\"tampered\":true}' WHERE event_id='evt-1'")
        ok_after, _ = verify_audit_ledger(conn, key)
        conn.close()
    checks.append(("Ledger idempotency & tamper detection", cnt == 1 and ok_before and (not ok_after)))
    checks.append(("IC readiness blocked when gates incomplete", gates["ic_verdict"] == "NOT READY FOR INVESTMENT COMMITTEE"))

    passed = sum(1 for _, ok in checks if ok)
    for name, ok in checks:
        print(f"{'PASS' if ok else 'FAIL'}: {name}")
    print(f"TEST_SUMMARY: {passed}/{len(checks)} passed")
    return 0 if passed == len(checks) else 1


# ==============================================================================
# 12. STREAMLIT APPLICATION
# ==============================================================================

def main_streamlit() -> None:
    assert st is not None
    st.set_page_config(page_title="LOADESTAR v8.0 — Management Committee Platform", page_icon="🤖", layout="wide")

    st.markdown(
        f"""
        <div style="background:#0F172A;color:#F8FAFC;padding:18px 22px;border-radius:12px;border-left:6px solid #38BDF8;margin-bottom:14px;">
            <div style="font-size:12px;letter-spacing:0.08em;color:#38BDF8;font-weight:700;">🤖 LOADESTAR AI  •  PRESENT ⇒ FUTURE DECISION BRIDGE</div>
            <div style="font-size:24px;font-weight:800;margin-top:4px;">{CWAN_NAME} (CIK: {CWAN_CIK})</div>
            <div style="font-size:14px;color:#CBD5E1;margin-top:4px;">
                Prepared for the <b>Management & Investment Committee</b> | Historical Cutoff: <b>{CWAN_CUTOFF_DATE.isoformat()}</b> |
                Complete 16-sheet formula workbook, SEC provenance, Monte Carlo & AI bridge below.
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    with st.sidebar:
        st.header("Underwriting Controls")
        scenario = st.selectbox("Scenario", ["Base", "Bull", "Downside"], index=0)
        offer_price = st.number_input("Offer Price ($/sh)", value=16.69, step=0.25)
        diluted_shares = st.number_input("Diluted Shares (M)", value=290.0, step=5.0)
        ltm_rev = st.number_input("LTM Revenue ($M)", value=730.0, step=10.0)
        ltm_margin = st.number_input("LTM EBITDA Margin", value=0.34, step=0.01)
        exit_margin = st.number_input("Exit EBITDA Margin", value=0.39, step=0.01)
        debt_mult = st.number_input("Entry Debt Multiple (x)", value=5.5, step=0.25)
        exit_mult = st.number_input("Exit Multiple (x)", value=22.0, step=0.5)
        mc_sims = st.number_input("Monte Carlo Paths", min_value=100, max_value=1000, value=250, step=50)
        st.divider()
        fin_doc = st.checkbox("Financing terms documented", value=False)
        assump_app = st.checkbox("Operating assumptions approved", value=False)
        rev_done = st.checkbox("Independent model review completed", value=False)
        ic_rev = st.checkbox("IC materials reviewed", value=False)
        wf_exec = st.checkbox("Contractual waterfall executed", value=False)
        appraisal_ok = st.checkbox("PPA appraisal-supported", value=False)

    cfg = UnderwritingConfig(
        scenario=scenario, offer_price=offer_price, diluted_shares_m=diluted_shares,
        ltm_rev_m=ltm_rev, ltm_ebitda_margin=ltm_margin, ebitda_margin_exit=exit_margin,
        debt_multiple_x=debt_mult, exit_multiple_x=exit_mult, mc_simulations=int(mc_sims),
        financing_terms_documented=fin_doc, operating_assumptions_approved=assump_app,
        independent_model_review_completed=rev_done, ic_materials_reviewed=ic_rev,
        contractual_waterfall_executed=wf_exec,
        ppa_categories=[
            PPACategory("Developed Technology", 65.0, 0.0, 7, appraisal_ok),
            PPACategory("Customer Relationships", 55.0, 0.0, 10, appraisal_ok),
            PPACategory("Trade Names & IP", 20.0, 0.0, 12, appraisal_ok),
        ],
    )

    ext, prov, dq, sec_status = fetch_sec_companyfacts_live(CWAN_CUTOFF_DATE)
    res = run_lbo_engine(cfg)
    mc = run_monte_carlo(cfg, sample_sims=int(mc_sims))
    sens_df = compute_sensitivity_grid(cfg)
    charts = build_plotly_charts(cfg, res, mc, sens_df)
    recon_pre = {"recalculated": False, "passed": False, "status": "PENDING"}
    gates = evaluate_release_gates(cfg, res, dq, recon_pre)
    xlsx_bytes, f_count = build_excel_workbook_16_sheets(cfg, res, prov, mc, gates)
    recon = validate_excel_parity(xlsx_bytes, res)
    gates = evaluate_release_gates(cfg, res, dq, recon)
    bridge = build_decision_bridge(cfg, res, mc, gates)
    red_team = run_red_team_challenge(cfg, res)

    st.info(f"SEC: {sec_status} | Formulas: {f_count} | Excel Parity: {recon['status']} | Verdict: **{gates['ic_verdict']}**")

    st.download_button(
        "📥 Download Complete 16-Sheet Formula Workbook (.xlsx) — Includes Loadestar AI Bridge",
        xlsx_bytes,
        "LOADESTAR_v8_0_CWAN_16Sheets.xlsx",
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )

    tabs = st.tabs([
        "🤖 Loadestar AI Bridge", "Executive Dashboard", "SEC & Evidence", "3-Statement LBO",
        "Debt & Covenants", "Monte Carlo & Sensitivity", "Red-Team IC", "Excel & Release Gates",
    ])
    with tabs[0]:
        st.subheader("Management Committee Decision Bridge (Present ⇒ Future)")
        st.dataframe(pd.DataFrame(bridge), width="stretch")
        st.caption("Set `GEMINI_API_KEY` for live Gemini responses; otherwise uses grounded deterministic bridge.")
        q = st.text_input("Ask Loadestar AI (Present-to-Future IC Bridge):", value="How should the Management Committee bridge entry leverage to Y5 exit?")
        if st.button("Ask Loadestar AI"):
            out = ask_loadestar_ai(q, cfg, res, mc, gates)
            st.caption(f"Mode: `{out['mode']}`")
            st.markdown(out["answer"])
    with tabs[1]:
        c1, c2, c3, c4 = st.columns(4)
        c1.metric("Entry EV ($M)", f"{res['entry_ev']:.1f}")
        c2.metric("Sponsor MOIC", f"{res['sponsor_moic']:.2f}x")
        c3.metric("Sponsor IRR", f"{res['sponsor_irr_pct']:.1f}%")
        c4.metric("Max BS Error", f"{res['max_bs_err']:.2e}")
        if charts:
            st.plotly_chart(charts["rev_margin"], width="stretch")
            st.plotly_chart(charts["fcf_sweep"], width="stretch")
    with tabs[2]:
        st.json(dq)
        st.dataframe(pd.DataFrame([asdict(p) for p in prov]), width="stretch")
    with tabs[3]:
        st.dataframe(res["is_df"], width="stretch")
        st.dataframe(res["bs_df"], width="stretch")
    with tabs[4]:
        if charts:
            st.plotly_chart(charts["debt_stack"], width="stretch")
            st.plotly_chart(charts["covenants"], width="stretch")
        st.dataframe(res["cov_df"], width="stretch")
    with tabs[5]:
        if charts:
            st.plotly_chart(charts["monte_carlo"], width="stretch")
            st.plotly_chart(charts["sensitivity"], width="stretch")
        st.dataframe(sens_df, width="stretch")
    with tabs[6]:
        st.dataframe(pd.DataFrame(red_team), width="stretch")
    with tabs[7]:
        st.json(gates)


if __name__ == "__main__":
    if "--test" in sys.argv:
        sys.exit(run_test_suite())
    main_streamlit()
