"""
Achieve HELOC — Trustee Config Generator (Streamlit)

Standalone app that converts a monthly Achieve / Freedom Financial HELOC
trustee Excel report (e.g. `achm_2023_he2_2026-03-31_2026-04-30_report_*.xlsx`)
into the downstream trustee-config JSON shape.

Sheets expected in the workbook (any subset of these names is fine — the app
will detect what's present):
  - "Report"     : ACHM 2023-HE2 summary / overcollateralization / triggers / tranches
  - "Waterfall"  : Priority of Payments + fee schedule
  - "dv01_report": Cashflow detail, DPD buckets, pool balance roll
  - "Net_WAC"    : (optional) Net WAC accruals / shortfalls

Run locally:
    pip3 install -r requirements.txt
    python3 -m streamlit run heloc_trustee_config_app.py
"""
from __future__ import annotations

import calendar
import datetime as _dt
import io
import json
from dataclasses import dataclass
from typing import Optional

import openpyxl
import streamlit as st

# ---------------------------------------------------------------------------
# Federal Reserve holiday roll (matches existing app.py behaviour)
# ---------------------------------------------------------------------------

_FED_HOLIDAYS_2024_2030 = {
    _dt.date(2024, 1, 1), _dt.date(2024, 1, 15), _dt.date(2024, 2, 19),
    _dt.date(2024, 5, 27), _dt.date(2024, 6, 19), _dt.date(2024, 7, 4),
    _dt.date(2024, 9, 2), _dt.date(2024, 10, 14), _dt.date(2024, 11, 11),
    _dt.date(2024, 11, 28), _dt.date(2024, 12, 25),
    _dt.date(2025, 1, 1), _dt.date(2025, 1, 20), _dt.date(2025, 2, 17),
    _dt.date(2025, 5, 26), _dt.date(2025, 6, 19), _dt.date(2025, 7, 4),
    _dt.date(2025, 9, 1), _dt.date(2025, 10, 13), _dt.date(2025, 11, 11),
    _dt.date(2025, 11, 27), _dt.date(2025, 12, 25),
    _dt.date(2026, 1, 1), _dt.date(2026, 1, 19), _dt.date(2026, 2, 16),
    _dt.date(2026, 5, 25), _dt.date(2026, 6, 19), _dt.date(2026, 7, 3),
    _dt.date(2026, 9, 7), _dt.date(2026, 10, 12), _dt.date(2026, 11, 11),
    _dt.date(2026, 11, 26), _dt.date(2026, 12, 25),
}


def _next_business_day(d) -> _dt.date:
    if isinstance(d, _dt.datetime):
        d = d.date()
    while d.weekday() >= 5 or d in _FED_HOLIDAYS_2024_2030:
        d += _dt.timedelta(days=1)
    return d


def _previous_month_range(d) -> tuple[_dt.date, _dt.date]:
    """Given any date in month M, return (first_day, last_day) of month M−1."""
    if isinstance(d, _dt.datetime):
        d = d.date()
    if d.month == 1:
        py, pm = d.year - 1, 12
    else:
        py, pm = d.year, d.month - 1
    first = _dt.date(py, pm, 1)
    last  = _dt.date(py, pm, calendar.monthrange(py, pm)[1])
    return first, last


def _f(v) -> float:
    """Safely coerce a cell value to float; returns 0.0 for text/blank."""
    if v is None:
        return 0.0
    try:
        return float(v)
    except (TypeError, ValueError):
        return 0.0


def _num(v, digits: int = 2):
    """Round a number and emit ints when whole, matching expected config shape."""
    if v is None:
        return 0
    try:
        f = round(float(v), digits)
    except (TypeError, ValueError):
        return 0
    return int(f) if f == int(f) else f


def _cell(ws, coord):
    if ws is None:
        return None
    try:
        return ws[coord].value
    except Exception:
        return None


def _to_date(v):
    if isinstance(v, _dt.datetime):
        return v.date()
    if isinstance(v, _dt.date):
        return v
    return None


def _find_label_value(ws, label: str, value_col_offset: int = 1, max_row: int = 200):
    """Walk column A/B looking for `label` (case-insensitive contains), return the
    cell `value_col_offset` columns to the right."""
    if ws is None:
        return None
    target = label.strip().lower()
    for row in ws.iter_rows(min_row=1, max_row=min(ws.max_row, max_row)):
        for cell in row:
            v = cell.value
            if isinstance(v, str) and target in v.strip().lower():
                try:
                    return ws.cell(row=cell.row, column=cell.column + value_col_offset).value
                except Exception:
                    return None
    return None


# ---------------------------------------------------------------------------
# Extraction
# ---------------------------------------------------------------------------

@dataclass
class TrancheRow:
    name: str
    beg_balance: float
    principal_distribution: float
    end_balance: float
    factor: Optional[float]
    coupon: Optional[float]   # None for "N/A"
    interest_paid: float = 0.0


def _coupon_or_none(v):
    if isinstance(v, (int, float)):
        return float(v)
    return None


def _find_row(ws, label: str, *, in_col: int = 5, max_row: int = 200,
               exact: bool = True, start_row: int = 1) -> Optional[int]:
    """Return the first row >= start_row whose value in column `in_col`
    matches `label` (case-insensitive). Returns None if not found."""
    if ws is None:
        return None
    target = label.strip().lower()
    for r in range(start_row, min(ws.max_row, max_row) + 1):
        v = ws.cell(row=r, column=in_col).value
        if not isinstance(v, str):
            continue
        s = v.strip().lower()
        if (exact and s == target) or (not exact and target in s):
            return r
    return None


def _label_value(ws, label: str, *, in_col: int = 5, value_col: int = 12,
                  start_row: int = 1, max_row: int = 200,
                  exact: bool = True):
    """Find a label in `in_col` and return the cell value at `value_col` in
    the same row. Default: label in col E (5), value in col L (12)."""
    r = _find_row(ws, label, in_col=in_col, max_row=max_row,
                  exact=exact, start_row=start_row)
    if r is None:
        return None
    return ws.cell(row=r, column=value_col).value


def extract_report_tab(ws) -> dict:
    """Pull all values from the 'Report' sheet, label-driven so it adapts to
    both layouts:
      * HE1 (Class CE row at ~row 14 → split into CE-I + CE-P)
      * HE2 (Class D at ~row 15 + Class XS at ~row 19)
    """
    if ws is None:
        return {}

    # Deal name (A1) and base dates
    deal_name = _cell(ws, "A1")
    if isinstance(deal_name, str):
        deal_name = deal_name.strip()

    dist_date_raw = _cell(ws, "C10") or _cell(ws, "E7")
    coll_end_raw  = _cell(ws, "A3")
    coll_begin_minus1_raw = _cell(ws, "A4")

    # ----- Pool / OC (look up by label so the row can shift between deals) -----
    # Col A label / Col C value
    pool_balance_end = _label_value(ws, "Pool Balance as of end of Collection Period",
                                     in_col=1, value_col=3, exact=False) or _cell(ws, "C25")
    required_oc = _label_value(ws, "Required Overcollateralization Amount",
                                in_col=1, value_col=3, exact=False) or _cell(ws, "C26")

    # End of Period OC amount sits in col H (col 8) of the OC section (col E labels)
    actual_oc = _label_value(ws, "End of Period OC amount",
                              in_col=5, value_col=8) or _cell(ws, "C31")

    # ----- Reserve Account section (find the section header first, then look
    # for the labels below it so we don't pick up "Ending Balance" of the Reserve
    # Fund Balance summary line) -----
    reserve_section_row = _find_row(ws, "Reserve Account", in_col=5) or 0
    # "Reserve Requirement" → col L
    reserve_required = _label_value(
        ws, "Reserve Requirement", in_col=5, value_col=12,
        start_row=reserve_section_row,
    )
    # "Ending Balance" → col L (within the Reserve Account section)
    reserve_balance = _label_value(
        ws, "Ending Balance", in_col=5, value_col=12,
        start_row=reserve_section_row,
    ) or _cell(ws, "C30")
    # Legacy fallback (percent × cutoff)
    reserve_required_pct = _cell(ws, "C29") or _cell(ws, "R46")

    # ----- Cumulative + current-period losses -----
    cum_net_loss_dollar = _label_value(ws, "Cumulative Net Loss ($)",
                                        in_col=5, value_col=12)
    cum_net_loss_pct    = _label_value(ws, "Cumulative Net Loss (%)",
                                        in_col=5, value_col=12)
    # "Net Losses during current Collection Period" → col L
    net_losses_current  = _label_value(ws, "Net Losses during current Collection Period",
                                        in_col=5, value_col=12, exact=False)

    # ----- Triggers — find the Delinquency Trigger Event header, then scan
    # below it for Trigger % / Actual % / Result; before it for CNL trigger -----
    deliq_header_row = _find_row(ws, "Delinquency Trigger Event", in_col=5)
    if deliq_header_row:
        deliq_trigger_pct    = _label_value(ws, "Trigger %", in_col=5, value_col=12,
                                             start_row=deliq_header_row)
        deliq_actual_pct     = _label_value(ws, "Actual %",  in_col=5, value_col=12,
                                             start_row=deliq_header_row)
        deliq_trigger_passed = _label_value(ws, "Result",    in_col=5, value_col=12,
                                             start_row=deliq_header_row)
        cnl_trigger_pct    = _label_value(ws, "Trigger %", in_col=5, value_col=12,
                                           max_row=deliq_header_row - 1)
        cnl_trigger_passed = _label_value(ws, "Result",    in_col=5, value_col=12,
                                           max_row=deliq_header_row - 1)
    else:
        deliq_trigger_pct = deliq_actual_pct = deliq_trigger_passed = None
        cnl_trigger_pct = cnl_trigger_passed = None

    # 60+ DPD aggregate (used as collateral.delinquent fallback)
    deliq_60_plus = _cell(ws, "V72")

    # ----- Tranches -----
    # Find each "Class X" row in col E. Each row has (F, G, H, I, J, K) =
    # (Beg Bal, Principal Distribution, Realized Losses, End Balance, Factor, Rate).
    def _tranche_from_row(letter: str, label: str) -> Optional[TrancheRow]:
        r = _find_row(ws, label, in_col=5)
        if r is None:
            return None
        return TrancheRow(
            name=f"{letter} Note",
            beg_balance=_f(ws.cell(row=r, column=6).value),
            principal_distribution=_f(ws.cell(row=r, column=7).value),
            end_balance=_f(ws.cell(row=r, column=9).value),
            factor=_coupon_or_none(ws.cell(row=r, column=10).value),
            coupon=_coupon_or_none(ws.cell(row=r, column=11).value),
            interest_paid=0.0,
        )

    a = _tranche_from_row("A", "Class A")
    b = _tranche_from_row("B", "Class B")
    c = _tranche_from_row("C", "Class C")
    d = _tranche_from_row("D", "Class D")   # HE2-style only
    ce = _tranche_from_row("CE", "Class CE")  # HE1-style only — has realized losses

    # Realized losses (writedown) lives in column H for CE rows
    if ce is not None:
        ce_row = _find_row(ws, "Class CE", in_col=5)
        ce_realized_losses = _f(ws.cell(row=ce_row, column=8).value) if ce_row else 0.0
    else:
        ce_realized_losses = 0.0

    # XS row (HE2 only): F notional, I interest rate, no end balance / factor
    xs_row = _find_row(ws, "Class XS", in_col=5)
    if xs_row is not None:
        xs_notional = _f(ws.cell(row=xs_row, column=6).value)
        xs_rate     = _coupon_or_none(ws.cell(row=xs_row, column=9).value) or 0.0
    else:
        xs_notional, xs_rate = 0.0, 0.0

    return dict(
        deal_name=deal_name,
        dist_date=_to_date(dist_date_raw),
        coll_end=_to_date(coll_end_raw),
        coll_start_minus_1=_to_date(coll_begin_minus1_raw),
        pool_balance_end=pool_balance_end,
        required_oc=required_oc,
        actual_oc=actual_oc,
        reserve_required=reserve_required,
        reserve_required_pct=reserve_required_pct,
        reserve_balance=reserve_balance,
        cum_net_loss_dollar=cum_net_loss_dollar,
        cum_net_loss_pct=cum_net_loss_pct,
        net_losses_current=net_losses_current,
        cnl_trigger_pct=cnl_trigger_pct,
        cnl_trigger_passed=cnl_trigger_passed,
        deliq_trigger_pct=deliq_trigger_pct,
        deliq_actual_pct=deliq_actual_pct,
        deliq_trigger_passed=deliq_trigger_passed,
        deliq_60_plus=deliq_60_plus,
        a=a, b=b, c=c, d=d, ce=ce,
        ce_realized_losses=ce_realized_losses,
        xs_notional=xs_notional,
        xs_rate=xs_rate,
    )


def extract_waterfall_tab(ws) -> dict:
    """Pull tranche interest/principal payments, CE components, and fees from
    the 'Waterfall' sheet. All label-driven so rows can shift between deals."""
    if ws is None:
        return {}

    total_avail_funds = _f(_cell(ws, "F8")) or _f(_cell(ws, "G8"))

    # Interest & principal distributions — scan col C for the priority labels.
    def _amt_for_label(needle: str) -> float:
        target = needle.strip().lower()
        for r in range(6, min(ws.max_row, 60) + 1):
            v = ws.cell(row=r, column=3).value  # col C
            if isinstance(v, str) and target in v.strip().lower():
                return _f(ws.cell(row=r, column=6).value)  # col F
        return 0.0

    class_a_int  = _amt_for_label("Class A Noteholders Interest")
    class_b_int  = _amt_for_label("Class B Noteholders Interest")
    class_c_int  = _amt_for_label("Class C Noteholders Interest")
    class_a_prin = _amt_for_label("Class A Noteholders Principal Distribution")
    class_b_prin = _amt_for_label("Class B Noteholders Principal Distribution")
    class_c_prin = _amt_for_label("Class C Noteholders Principal Distribution")

    # Extraordinary Trust Expenses (priority 1) — col F same row as the label
    extraordinary_trust_expenses = _amt_for_label("Extraordinary Trust Expenses")

    # ---- CE interest & principal components (HE1-style) ----
    # The Waterfall has "CE Interest Component" / "CE Principal Component"
    # headers in col H around rows 70 & 74, with the actual paid number two
    # rows below in col J (Interest Paid / Principal Paid).
    def _ce_component(header_label: str) -> float:
        for r in range(60, min(ws.max_row, 100) + 1):
            v = ws.cell(row=r, column=8).value  # col H
            if isinstance(v, str) and header_label.lower() in v.strip().lower():
                # Headers are H{r}=section, H{r+1}=col-header row, H{r+2}=values
                return _f(ws.cell(row=r + 2, column=10).value)  # col J = Interest/Principal Paid
        return 0.0

    ce_interest_paid  = _ce_component("CE Interest Component")
    ce_principal_paid = _ce_component("CE Principal Component")

    # ---- Available funds remaining at the point of priority 15/16
    # (residual into Class A principal) — historically used as XS interestPayment ----
    avail_after_step_15 = _f(_cell(ws, "G29")) or _f(_cell(ws, "G31"))

    # Fees: scan column C for party name, take column F amount
    fee_amounts: dict[str, float] = {}
    fee_labels = {
        "INDENTURE_TRUSTEE": "indenture trustee",
        "OWNER_TRUSTEE":     "owner trustee",
        "REMIC_ADMINISTRATOR": "remic",
        "CUSTODIAN":         "custodian",
        "PAYING_AGENT":      "paying agent",
        "ADMINISTRATOR":     "administrator",
        "LOAN_DATA_AGENT":   "loan data agent",
    }
    # Restrict to first occurrence in the priority-of-payments block (rows ~9-20)
    for r in range(9, 30):
        c_val = ws.cell(row=r, column=3).value  # column C
        f_val = ws.cell(row=r, column=6).value  # column F
        if not isinstance(c_val, str):
            continue
        lc = c_val.strip().lower()
        for key, needle in fee_labels.items():
            if key in fee_amounts:
                continue
            if needle in lc:
                fee_amounts[key] = _f(f_val)

    # Class XS payment at priority 20 (HE2-style) — find by label
    class_xs_payment = _amt_for_label("Class XS Payment Amount")
    class_d_payment  = _amt_for_label("Class D Payment Amount")  # HE2 only
    class_ce_payment = _amt_for_label("Class CE Noteholders Payment Amount")  # HE1 only

    # Servicer fee is paid off-waterfall but tracked in the reference table
    # (column K=label, L=amount) at row 11. Use L11 if present.
    servicer_fee = _f(_cell(ws, "L11"))

    return dict(
        total_avail_funds=total_avail_funds,
        class_a_int=class_a_int,
        class_b_int=class_b_int,
        class_c_int=class_c_int,
        class_a_prin=class_a_prin,
        class_b_prin=class_b_prin,
        class_c_prin=class_c_prin,
        class_xs_payment=class_xs_payment,
        class_d_payment=class_d_payment,
        class_ce_payment=class_ce_payment,
        ce_interest_paid=ce_interest_paid,
        ce_principal_paid=ce_principal_paid,
        extraordinary_trust_expenses=extraordinary_trust_expenses,
        avail_after_step_15=avail_after_step_15,
        fee_amounts=fee_amounts,
        servicer_fee=servicer_fee,
    )


def extract_netwac_residual_shortfall(ws) -> float:
    """Net_WAC! "TOTAL INTEREST PAID & REMAINING SHORTFALLS" section →
    "Class XS" row (HE2-style) or "Class CE" row (HE1-style) →
    "Total Remaining Interest Shortfall" column (typically F38).

    Found dynamically: locate the section header, then scan downward for
    the residual-tranche row label.
    """
    if ws is None:
        return 0.0

    # Locate the section header so we don't accidentally pick up the
    # earlier "ACCRUED & DISTRIBUTED INTEREST" row (which holds the
    # *current period* interest distributed, not the cumulative shortfall).
    section_start_row = None
    for r in range(1, min(ws.max_row, 100) + 1):
        for c in range(1, 10):
            v = ws.cell(row=r, column=c).value
            if isinstance(v, str) and "TOTAL INTEREST PAID" in v.upper():
                section_start_row = r
                break
        if section_start_row:
            break
    if section_start_row is None:
        # Fall back to the known cell F38 (ACHM layout)
        return _f(ws["F38"].value)

    # Walk down from the section header looking for the residual-tranche
    # row — either "Class XS" (HE2) or "Class CE" (HE1).
    for r in range(section_start_row, min(ws.max_row, section_start_row + 20) + 1):
        a = ws.cell(row=r, column=1).value
        if not isinstance(a, str):
            continue
        label = a.strip().lower()
        if label in ("class xs", "class ce"):
            return _f(ws.cell(row=r, column=6).value)  # column F
    return 0.0


# Backwards-compat alias for older callers
extract_netwac_xs_shortfall = extract_netwac_residual_shortfall


def extract_netwac_accrual_days(ws) -> int:
    """Net_WAC accrual-period day count.

    Source: the labeled "Accrual Period" row in column J of the Net WAC
    schedule (typically K9 holds the value, e.g. 29 days). Raises a
    ValueError if the label or its value cannot be found — the caller
    surfaces this as an upload error so the user knows the workbook is
    missing the schedule rather than silently emitting a wrong value.
    """
    if ws is None:
        raise ValueError(
            "Net_WAC sheet not found — cannot derive calculations.accrualdays. "
            "Expected a 'Net_WAC' tab with an 'Accrual Period' row in column J."
        )
    for r in range(1, min(ws.max_row, 50) + 1):
        v = ws.cell(row=r, column=10).value  # col J
        if isinstance(v, str) and v.strip().lower() == "accrual period":
            val = ws.cell(row=r, column=11).value  # col K
            try:
                return int(val)
            except (TypeError, ValueError):
                f = _f(val)
                if f:
                    return int(f)
            raise ValueError(
                f"Net_WAC!K{r} (next to 'Accrual Period') is empty or non-numeric "
                f"(found {val!r}). Cannot derive calculations.accrualdays."
            )
    raise ValueError(
        "Could not find 'Accrual Period' label in column J of the Net_WAC tab. "
        "Cannot derive calculations.accrualdays."
    )


def extract_dv01_report_tab(ws) -> dict:
    """Pull cashflow + DPD buckets from the 'dv01_report' sheet."""
    if ws is None:
        return {}

    out = {
        "reporting_begin": _to_date(_cell(ws, "C5")),
        "reporting_end":   _to_date(_cell(ws, "C6")),
        "beg_pool_balance":         _cell(ws, "C14"),
        "total_principal_payments": _cell(ws, "C15") or _cell(ws, "C30"),
        "draw_amounts_in_period":   _cell(ws, "C16"),
        "ending_pool_balance":      _cell(ws, "C23"),
        "draw_amounts_reimbursed":  _cell(ws, "C33"),
        "gross_interest_received":  _cell(ws, "C34"),
        "recoveries_payments":      _cell(ws, "C35"),
        "recoveries_debt_sales":    _cell(ws, "C36"),
        "total_recoveries":         _cell(ws, "C37"),
        "ancillary_cash_fees":      _cell(ws, "C40"),
        "servicing_fees_paid":      _cell(ws, "C45"),
        "available_funds_adjustment": _cell(ws, "C54"),
        "total_net_cash_collected": _cell(ws, "C55"),
        # DPD buckets (active loans only — performing + delinquent)
        "current_balance": _cell(ws, "C57"),
        "dpd_1_15":   _cell(ws, "C59"),
        "dpd_16_29":  _cell(ws, "C61"),
        "dpd_30_59":  _cell(ws, "C63"),
        "dpd_60_89":  _cell(ws, "C65"),
        "dpd_90_119": _cell(ws, "C67"),
        "dpd_120_plus": _cell(ws, "C69"),
        # Charged-off & misc
        "charged_off_gross": _cell(ws, "C71"),
        "charged_off_net":   _cell(ws, "C72"),
    }
    return out


# ---------------------------------------------------------------------------
# Config builder
# ---------------------------------------------------------------------------

def build_heloc_config(file_bytes: bytes) -> dict:
    wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True)

    def _ws(name):
        return wb[name] if name in wb.sheetnames else None

    ws_report = _ws("Report")
    ws_wf     = _ws("Waterfall")
    ws_dv01   = _ws("dv01_report")
    ws_nwac   = _ws("Net_WAC")

    if ws_report is None or ws_wf is None:
        raise ValueError(
            f"Expected 'Report' and 'Waterfall' sheets. Found: {wb.sheetnames}"
        )

    r  = extract_report_tab(ws_report)
    wf = extract_waterfall_tab(ws_wf)
    dv = extract_dv01_report_tab(ws_dv01)
    residual_shortfall = extract_netwac_residual_shortfall(ws_nwac)
    accrual_days       = extract_netwac_accrual_days(ws_nwac)

    # Dates
    dist_raw  = r.get("dist_date")
    dist_date = _next_business_day(dist_raw) if dist_raw else None
    # collectionPeriod = the full calendar month BEFORE the distribution month
    # (e.g. distribution 2026-05-26 → collection 2026-04-01 → 2026-04-30).
    if dist_raw is not None:
        coll_start, coll_end = _previous_month_range(dist_raw)
    else:
        coll_start = dv.get("reporting_begin")
        coll_end   = dv.get("reporting_end") or r.get("coll_end")
    dist_period = dist_raw.strftime("%Y-%m") if dist_raw else ""

    # Attach the waterfall interest figures back onto the tranche rows
    if r.get("a"): r["a"].interest_paid = wf.get("class_a_int", 0.0)
    if r.get("b"): r["b"].interest_paid = wf.get("class_b_int", 0.0)
    if r.get("c"): r["c"].interest_paid = wf.get("class_c_int", 0.0)
    if r.get("d"): r["d"].interest_paid = 0.0  # D is principal-only

    pool_end = _f(r.get("pool_balance_end") or dv.get("ending_pool_balance"))
    pool_start = _f(dv.get("beg_pool_balance"))

    # Reserve required — taken directly from the labeled "Reserve Requirement"
    # cell (L46 in the Reserve Account section). Fall back to required_pct *
    # cutoff if the labeled cell is blank.
    reserve_required = _f(r.get("reserve_required"))
    if not reserve_required:
        cutoff_bal = _cell(ws_report, "R47") or _cell(ws_report, "U47")
        reserve_required = _f(r.get("reserve_required_pct")) * _f(cutoff_bal)

    # Cumulative default ratio
    cum_default_ratio = r.get("cum_net_loss_pct") or 0.0
    cum_default_dollar = r.get("cum_net_loss_dollar") or 0.0

    # Triggers — TRUE in the Excel means "passing" (actual < threshold, no event)
    cnl_passed = str(r.get("cnl_trigger_passed")).strip().upper() in ("TRUE", "1", "PASS")
    deliq_passed = str(r.get("deliq_trigger_passed")).strip().upper() in ("TRUE", "1", "PASS")
    # HELOC deals fire the early-amortization event off the delinquency trigger
    amort_trigger_event = not deliq_passed

    # delinquent $ — sum of 60-89, 90-119, and 120+ DPD balances from the
    # dv01_report tab. Falls back to Report!V72 (60+ delinq aggregate) if the
    # dv01_report sheet is missing.
    if ws_dv01 is not None:
        deliq_dollars = sum(
            _f(dv.get(k))
            for k in ("dpd_60_89", "dpd_90_119", "dpd_120_plus")
        )
    else:
        deliq_dollars = _f(r.get("deliq_60_plus"))

    # Tranches — A/B/C are common across deal styles. currentBalance is END
    # balance (post-principal-payment); principalPayment is the amount
    # actually distributed this period.
    tranches: list[dict] = []
    for tr in (r.get("a"), r.get("b"), r.get("c")):
        if tr is None:
            continue
        tranches.append({
            "name": tr.name,
            "currentBalance": _num(tr.end_balance),
            "currentCoupon":  _num(tr.coupon or 0, 6),
            "interestPayment": _num(tr.interest_paid),
            "principalPayment": _num(tr.principal_distribution),
            "interestShortfall": 0,
            "principalWritedown": 0,
        })

    deal_name = (r.get("deal_name") or "").upper()
    ce_row = r.get("ce")

    if ce_row is not None:
        # HE1-style: split the Class CE row into CE-I (interest) + CE-P (principal).
        # CE-I's interestShortfall comes from Net_WAC "Class CE" Total
        # Remaining Interest Shortfall.
        tranches.append({
            "name": "CE-I",
            "currentBalance":  _num(pool_end),                 # notional == ending pool
            "currentCoupon":   _num(ce_row.coupon or 0, 6),
            "interestPayment": _num(wf.get("ce_interest_paid") or 0),
            "principalPayment": 0,
            "interestShortfall": _num(residual_shortfall),
            "principalWritedown": 0,
            "poolFactor": 1,
        })
        tranches.append({
            "name": "CE-P",
            "currentBalance":  _num(ce_row.end_balance),       # ending OC
            "currentCoupon":   0,
            "interestPayment": 0,
            "principalPayment": _num(ce_row.principal_distribution),
            "interestShortfall": 0,
            "principalWritedown": _num(r.get("ce_realized_losses") or 0),
            "poolFactor": 1,
        })
    else:
        # HE2-style: separate Class D + Class XS rows.
        # ACHM 2023-HE2 emits the D as bare "D"; later deals use "D Note".
        d_label = "D" if "2023-HE2" in deal_name else "D Note"
        d_row = r.get("d")
        tranches.append({
            "name": d_label,
            "currentBalance": _num(d_row.end_balance if d_row else 0),
            "currentCoupon":  0,
            "interestPayment": 0,
            "principalPayment": _num(d_row.principal_distribution if d_row else 0),
            "interestShortfall": 0,
            "principalWritedown": 0,
        })
        tranches.append({
            "name": "XS",
            "currentBalance":   _num(pool_end),
            "currentCoupon":    _num(r.get("xs_rate") or 0, 6),
            "interestPayment":  _num(wf.get("class_xs_payment") or 0),
            "principalPayment": 0,
            "interestShortfall": _num(residual_shortfall),
            "principalWritedown": 0,
        })

    # FR and R notes — present in schema but zero for ACHM 2023-HE2
    for nm in ("FR Note", "R Note"):
        tranches.append({
            "name": nm,
            "currentBalance": 0,
            "currentCoupon":  0,
            "interestPayment": 0,
            "principalPayment": 0,
            "interestShortfall": 0,
            "interestCarryover": 0,
            "principalWritedown": 0,
            "cumulativePrincipalWritedown": 0,
            "poolFactor": 0,
        })

    # Income — labels match the canonical HE1-schema (6 sources)
    principal_recoveries = (
        _f(dv.get("recoveries_payments")) + _f(dv.get("recoveries_debt_sales"))
    )
    # Extraordinary Trust Expenses sits as a POSITIVE amount in the waterfall
    # (a debit from available funds). We invert it here so income.amount uses
    # the same outflow-negative convention as Ancillary Fees, Draw Amounts, etc.
    income = [
        {"source": "Ancillary Fees",                       "amount": _num(dv.get("ancillary_cash_fees") or 0)},
        {"source": "Draw Amounts Reimbursed to Servicer", "amount": _num(dv.get("draw_amounts_reimbursed") or 0)},
        {"source": "Servicing",                            "amount": 0},
        {"source": "Principal Recoveries",                 "amount": _num(principal_recoveries)},
        {"source": "Extraordinary Trust Expenses",         "amount": _num(-_f(wf.get("extraordinary_trust_expenses")))},
        {"source": "adjustment",                           "amount": _num(dv.get("available_funds_adjustment") or 0)},
    ]

    # Fees — ordered to match the example JSON; servicing comes from the
    # Waterfall reference table (paid off-waterfall but still tracked).
    fee_amounts = wf.get("fee_amounts") or {}
    fees = [
        {"name": "SERVICING",           "paid": _num(abs(_f(dv.get("servicing_fees_paid"))) or wf.get("servicer_fee") or 0)},
        {"name": "INDENTURE_TRUSTEE",   "paid": _num(fee_amounts.get("INDENTURE_TRUSTEE", 0))},
        {"name": "OWNER_TRUSTEE",       "paid": _num(fee_amounts.get("OWNER_TRUSTEE", 0))},
        {"name": "PAYING_AGENT",        "paid": _num(fee_amounts.get("PAYING_AGENT", 0))},
        {"name": "CUSTODIAN",           "paid": _num(fee_amounts.get("CUSTODIAN", 0))},
        {"name": "REMIC_ADMINISTRATOR", "paid": _num(fee_amounts.get("REMIC_ADMINISTRATOR", 0))},
        {"name": "ADMINISTRATOR",       "paid": _num(fee_amounts.get("ADMINISTRATOR", 0))},
        {"name": "LOAN_DATA_AGENT",     "paid": _num(fee_amounts.get("LOAN_DATA_AGENT", 0))},
    ]

    config = {
        "distributionPeriod": dist_period,
        "distributionDate":   dist_date.isoformat() if dist_date else "",
        "collectionPeriod": {
            "start": coll_start.isoformat() if coll_start else "",
            "end":   coll_end.isoformat()   if coll_end   else "",
        },
        "requiredOC":              _num(r.get("required_oc") or 0),
        "endingOC":                _num(r.get("actual_oc") or 0),
        "reserveFundRequiredAmount": _num(reserve_required),
        "endingReserveFundAmount":   _num(r.get("reserve_balance") or 0),
        "cumulativeNetDefaultAmount": _num(cum_default_dollar),
        "cumulativeDefaultRatio":    _f(cum_default_ratio),
        # The amortization event trigger is a deal-document constant (0.025);
        # the event flag itself is derived from the delinquency trigger result.
        "amortizationEventTrigger":      0.025,
        "amortizationEventTriggerEvent": amort_trigger_event,
        "loanPerformance": {
            "totalPrincipal": _num(pool_end),
            "statuses": {},
        },
        "tranches": tranches,
        "collateral": [
            {
                "name": "ALL",
                "startingBalance":    _num(pool_start),
                "endingBalance":      _num(pool_end),
                "principalCollected": _num(dv.get("total_principal_payments") or 0),
                # interestAccrued is net of Extraordinary Trust Expenses (priority 1
                # of the waterfall), which are deducted from interest income.
                "interestAccrued":    _num(_f(dv.get("gross_interest_received")) - _f(wf.get("extraordinary_trust_expenses"))),
                "interestCollected":  _num(dv.get("gross_interest_received") or 0),
                "delinquent":         _num(deliq_dollars),
                # "Net Losses during current Collection Period" from Report tab
                "loss":               _num(r.get("net_losses_current") or 0),
            }
        ],
        "triggers": [
            {
                "name": "DELINQUENCY",
                "passed": bool(deliq_passed),
                "actualPercent": 0,
            }
        ],
        "income": income,
        "calculations": [
            {"name": "accrualdays", "value": int(accrual_days)},
        ],
        "fees":   fees,
        "webappDataTieout": [
            {
                "totalPrincipal":    _num(dv.get("total_principal_payments") or 0),
                "scheduledInterest": _num(dv.get("gross_interest_received") or 0),
                "endingBalance":     _num(pool_end),
            }
        ],
    }
    return config


# ---------------------------------------------------------------------------
# Streamlit UI
# ---------------------------------------------------------------------------

st.set_page_config(
    page_title="HELOC Trustee Config",
    page_icon="🏛",
    layout="wide",
    initial_sidebar_state="expanded",
)

# Inline CSS — system fonts, subtle finance-y palette, polished cards
st.markdown(
    """
    <style>
      :root {
        --bg:        #f8fafc;
        --card:      #ffffff;
        --border:    #e2e8f0;
        --text:      #0f172a;
        --muted:     #64748b;
        --accent:    #1d4ed8;
        --accent-2:  #0ea5e9;
        --success:   #059669;
        --danger:    #dc2626;
        --warn:      #d97706;
      }
      html, body, [class*="css"]  {
        font-family: -apple-system, BlinkMacSystemFont, "SF Pro Text", "Segoe UI",
                     "Inter", "Helvetica Neue", Arial, sans-serif;
        color: var(--text);
      }
      .main .block-container { max-width: 1320px; padding-top: 1.25rem; }

      /* Brand header strip */
      .brand {
        display: flex; align-items: center; gap: 0.7rem;
        padding: 0.75rem 1rem;
        background: linear-gradient(135deg, #0b1220 0%, #1e3a8a 100%);
        color: white; border-radius: 12px;
        box-shadow: 0 6px 20px rgba(15,23,42,0.10);
        margin-bottom: 0.5rem;
      }
      .brand h1 { margin: 0; font-size: 1.05rem; font-weight: 600; letter-spacing: 0.01em; }
      .brand .sub { opacity: 0.75; font-size: 0.78rem; margin-left: 0.4rem; }

      /* Deal pill row */
      .deal-strip {
        display: flex; gap: 0.5rem; flex-wrap: wrap;
        padding: 0.6rem 0; margin-bottom: 0.5rem;
      }
      .pill {
        display: inline-flex; align-items: center; gap: 0.4rem;
        background: var(--card); border: 1px solid var(--border);
        padding: 0.3rem 0.7rem; border-radius: 999px;
        font-size: 0.82rem; color: var(--text);
        box-shadow: 0 1px 2px rgba(0,0,0,0.03);
      }
      .pill .pill-label { color: var(--muted); font-size: 0.72rem; text-transform: uppercase; letter-spacing: 0.05em; }
      .pill.success { border-color: #a7f3d0; background: #ecfdf5; }
      .pill.danger  { border-color: #fecaca; background: #fef2f2; }

      /* Metric cards */
      .metric-grid {
        display: grid; grid-template-columns: repeat(4, minmax(0,1fr));
        gap: 0.7rem; margin: 0.5rem 0 1rem;
      }
      @media (max-width: 900px) {
        .metric-grid { grid-template-columns: repeat(2, minmax(0,1fr)); }
      }
      .metric {
        background: var(--card); border: 1px solid var(--border);
        border-left: 4px solid var(--accent);
        border-radius: 12px; padding: 0.85rem 1rem;
      }
      .metric .label { color: var(--muted); font-size: 0.72rem;
        text-transform: uppercase; letter-spacing: 0.07em; font-weight: 600; }
      .metric .value { font-size: 1.25rem; font-weight: 600; margin-top: 0.25rem; line-height: 1.2; }
      .metric .hint  { font-size: 0.74rem; color: var(--muted); margin-top: 0.15rem; }
      .metric.green  { border-left-color: var(--success); }
      .metric.amber  { border-left-color: var(--warn); }
      .metric.cyan   { border-left-color: var(--accent-2); }

      /* Section titles */
      .sec-title {
        font-size: 0.95rem; font-weight: 600; color: var(--text);
        margin: 0.6rem 0 0.4rem; letter-spacing: 0.01em;
      }
      .sec-sub { font-size: 0.78rem; color: var(--muted); margin-bottom: 0.5rem; }

      /* Tighter dataframe / hide watermark */
      [data-testid="stHeader"] { background: transparent; }
      .stDeployButton { display: none; }
      footer { visibility: hidden; }

      /* Sidebar polish */
      section[data-testid="stSidebar"] {
        background: linear-gradient(180deg, #f1f5f9 0%, #e2e8f0 100%);
        border-right: 1px solid var(--border);
      }
      section[data-testid="stSidebar"] .stButton button {
        border-radius: 10px; font-weight: 500;
      }
    </style>
    """,
    unsafe_allow_html=True,
)

# Brand strip
st.markdown(
    """
    <div class="brand">
      <span style="font-size:1.2rem">🏛</span>
      <h1>HELOC Trustee Config Generator</h1>
      <span class="sub">Achieve · Freedom Financial</span>
    </div>
    """,
    unsafe_allow_html=True,
)

# -----------------------------------------------------------------------------
# Sidebar — file upload + actions
# -----------------------------------------------------------------------------

with st.sidebar:
    st.markdown("### 📂 Upload")
    uploaded = st.file_uploader(
        "Trustee report .xlsx",
        type=["xlsx", "xlsm"],
        label_visibility="collapsed",
        help="Expects 'Report', 'Waterfall', 'dv01_report' (and optionally 'Net_WAC') sheets.",
    )

    if uploaded:
        st.caption(f"📄 **{uploaded.name}**")
        st.caption(f"💾 {len(uploaded.getvalue()):,} bytes")

    st.divider()
    st.markdown("### ⚙️ Actions")
    create_clicked = st.button(
        "▶️  Create Config",
        type="primary",
        use_container_width=True,
        disabled=uploaded is None,
    )

if uploaded is None:
    st.info("⬆️  Upload a trustee report from the sidebar to get started.")
    st.stop()

file_bytes = uploaded.getvalue()
file_name  = uploaded.name

# Reset cached config whenever a different file is uploaded
if st.session_state.get("_last_file") != file_name:
    st.session_state["_last_file"] = file_name
    st.session_state.pop("config", None)

# Build the config on click
if create_clicked:
    try:
        st.session_state["config"] = build_heloc_config(file_bytes)
        st.session_state["_just_created"] = True
    except Exception as e:
        st.session_state.pop("config", None)
        st.session_state.pop("_just_created", None)
        st.error(f"Could not parse workbook: {e}")
        st.stop()

config = st.session_state.get("config")

# Sidebar download button (lives below Create, mirrors enabled-state)
base = file_name.rsplit(".", 1)[0] if file_name else "trustee_config"
json_text = json.dumps(config, indent=2, default=str) if config else ""
with st.sidebar:
    st.download_button(
        "⬇️  Download JSON",
        data=json_text,
        file_name=f"{base}_trustee_config.json",
        mime="application/json",
        disabled=config is None,
        use_container_width=True,
    )

if config is None:
    st.info("Click **▶️ Create Config** in the sidebar to generate the JSON.")
    st.stop()

# Post-create confirmation
if st.session_state.pop("_just_created", False):
    st.toast("✅ Config created successfully", icon="✅")
    try:
        @st.dialog("Config Created")
        def _confirm_dialog():
            st.success("✅ Trustee config generated successfully!")
            st.write(f"**File:** `{file_name}`")
            st.write(f"**Tranches:** {len(config['tranches'])}  •  **Fees:** {len(config['fees'])}")
            st.caption("Use the **Download JSON** button in the sidebar to save the config.")
            if st.button("Close", use_container_width=True, type="primary"):
                st.rerun()
        _confirm_dialog()
    except Exception:
        pass

# -----------------------------------------------------------------------------
# Deal pill strip
# -----------------------------------------------------------------------------
deal_name  = (next((t for t in config.get("tranches", []) if t), {}).get("name") and config.get("loanPerformance", {})) or {}
deal_label = file_name.split("_2026")[0].replace("_", " ").upper() if file_name else "—"
deliq_pass = (config.get("triggers") or [{}])[0].get("passed", True)
trigger_pill_class = "success" if deliq_pass else "danger"
trigger_text = "Delinquency Trigger: PASS" if deliq_pass else "Delinquency Trigger: FAIL"

st.markdown(
    f"""
    <div class="deal-strip">
      <span class="pill"><span class="pill-label">Deal</span> {deal_label}</span>
      <span class="pill"><span class="pill-label">Period</span> {config['distributionPeriod'] or '—'}</span>
      <span class="pill"><span class="pill-label">Distribution Date</span> {config['distributionDate'] or '—'}</span>
      <span class="pill"><span class="pill-label">Collection</span> {config['collectionPeriod']['start']} → {config['collectionPeriod']['end']}</span>
      <span class="pill {trigger_pill_class}">{'✅' if deliq_pass else '⚠️'} {trigger_text}</span>
    </div>
    """,
    unsafe_allow_html=True,
)

# -----------------------------------------------------------------------------
# Headline metrics
# -----------------------------------------------------------------------------
oc_required = config["requiredOC"] or 0
oc_ending   = config["endingOC"] or 0
oc_excess   = oc_ending - oc_required
oc_status_cls = "green" if oc_excess >= 0 else "amber"

reserve_req = config["reserveFundRequiredAmount"] or 0
reserve_end = config["endingReserveFundAmount"] or 0
reserve_status_cls = "green" if reserve_end >= reserve_req else "amber"

# Second-row metrics
accrual_days = next(
    (c.get("value", 0) for c in config.get("calculations", []) if c.get("name") == "accrualdays"),
    0,
)
period_loss = (config.get("collateral") or [{}])[0].get("loss", 0) or 0
cum_def_amt = config.get("cumulativeNetDefaultAmount") or 0
cum_def_pct = config.get("cumulativeDefaultRatio") or 0
loss_status_cls = "amber" if period_loss > 0 else "green"

st.markdown(
    f"""
    <div class="metric-grid">
      <div class="metric cyan">
        <div class="label">Pool Ending Balance</div>
        <div class="value">${config['loanPerformance']['totalPrincipal']:,.2f}</div>
        <div class="hint">From dv01_report ending balance</div>
      </div>
      <div class="metric {oc_status_cls}">
        <div class="label">Ending OC</div>
        <div class="value">${oc_ending:,.2f}</div>
        <div class="hint">Required: ${oc_required:,.2f} &nbsp;·&nbsp; {'Excess' if oc_excess>=0 else 'Shortfall'}: ${abs(oc_excess):,.2f}</div>
      </div>
      <div class="metric {reserve_status_cls}">
        <div class="label">Reserve Fund</div>
        <div class="value">${reserve_end:,.2f}</div>
        <div class="hint">Required: ${reserve_req:,.2f}</div>
      </div>
      <div class="metric">
        <div class="label">Cumulative Net Default</div>
        <div class="value">${cum_def_amt:,.2f}</div>
        <div class="hint">Cumulative loss-to-pool</div>
      </div>
      <div class="metric">
        <div class="label">Cumulative Default Ratio</div>
        <div class="value">{cum_def_pct*100:.4f}%</div>
        <div class="hint">Default $ ÷ cutoff balance</div>
      </div>
      <div class="metric {loss_status_cls}">
        <div class="label">Net Loss (this period)</div>
        <div class="value">${period_loss:,.2f}</div>
        <div class="hint">Report → "Net Losses during current Collection Period"</div>
      </div>
      <div class="metric">
        <div class="label">Accrual Days</div>
        <div class="value">{accrual_days}</div>
        <div class="hint">Net_WAC → "Accrual Period" days</div>
      </div>
      <div class="metric cyan">
        <div class="label">Distribution Date</div>
        <div class="value">{config['distributionDate'] or '—'}</div>
        <div class="hint">Next business day after the schedule</div>
      </div>
    </div>
    """,
    unsafe_allow_html=True,
)

# -----------------------------------------------------------------------------
# Tabs
# -----------------------------------------------------------------------------
tab_overview, tab_tranches, tab_cash, tab_json = st.tabs(
    ["📊  Overview", "💵  Tranches", "🧾  Cashflow & Fees", "📋  JSON"]
)

with tab_overview:
    c1, c2 = st.columns([3, 2])
    with c1:
        st.markdown('<div class="sec-title">Tranches Snapshot</div>', unsafe_allow_html=True)
        st.dataframe(
            [
                {
                    "Class": t["name"],
                    "Current Balance": t.get("currentBalance", 0),
                    "Coupon": t.get("currentCoupon", 0),
                    "Interest Paid": t.get("interestPayment", 0),
                    "Principal Paid": t.get("principalPayment", 0),
                    "Int. Shortfall": t.get("interestShortfall", 0),
                }
                for t in config["tranches"]
            ],
            hide_index=True,
            use_container_width=True,
            column_config={
                "Current Balance": st.column_config.NumberColumn(format="$%.2f"),
                "Coupon":          st.column_config.NumberColumn(format="%.4f%%", help="Decimal coupon"),
                "Interest Paid":   st.column_config.NumberColumn(format="$%.2f"),
                "Principal Paid":  st.column_config.NumberColumn(format="$%.2f"),
                "Int. Shortfall":  st.column_config.NumberColumn(format="$%.2f"),
            },
        )

    with c2:
        st.markdown('<div class="sec-title">Triggers</div>', unsafe_allow_html=True)
        for tr in config["triggers"]:
            passed = tr.get("passed", True)
            icon = "✅" if passed else "⚠️"
            tone = "var(--success)" if passed else "var(--danger)"
            bg   = "#ecfdf5" if passed else "#fef2f2"
            st.markdown(
                f"""
                <div style="background:{bg};border:1px solid {tone};border-radius:10px;
                            padding:0.65rem 0.85rem;margin-bottom:0.45rem;">
                  <div style="font-weight:600;color:{tone};">{icon} {tr.get('name','—')}</div>
                  <div style="font-size:0.78rem;color:var(--muted);margin-top:0.15rem;">
                    {'Passing' if passed else 'Triggered'}
                  </div>
                </div>
                """,
                unsafe_allow_html=True,
            )

        st.markdown('<div class="sec-title" style="margin-top:1rem;">Pool</div>', unsafe_allow_html=True)
        coll = (config.get("collateral") or [{}])[0]
        st.dataframe(
            [
                {"Metric": "Starting Balance",    "Value": coll.get("startingBalance", 0)},
                {"Metric": "Ending Balance",      "Value": coll.get("endingBalance", 0)},
                {"Metric": "Principal Collected", "Value": coll.get("principalCollected", 0)},
                {"Metric": "Interest Collected",  "Value": coll.get("interestCollected", 0)},
                {"Metric": "Delinquent (60+ DPD)","Value": coll.get("delinquent", 0)},
                {"Metric": "Loss",                "Value": coll.get("loss", 0)},
            ],
            hide_index=True,
            use_container_width=True,
            column_config={"Value": st.column_config.NumberColumn(format="$%.2f")},
        )

with tab_tranches:
    st.markdown('<div class="sec-title">All Tranches (detailed)</div>', unsafe_allow_html=True)
    st.markdown('<div class="sec-sub">From Report and Waterfall tabs; XS shortfall from Net_WAC.</div>',
                unsafe_allow_html=True)
    st.dataframe(
        [
            {
                "Class": t["name"],
                "Current Balance":   t.get("currentBalance", 0),
                "Coupon":            t.get("currentCoupon", 0),
                "Interest Paid":     t.get("interestPayment", 0),
                "Principal Paid":    t.get("principalPayment", 0),
                "Int. Shortfall":    t.get("interestShortfall", 0),
                "Princ. Writedown":  t.get("principalWritedown", 0),
            }
            for t in config["tranches"]
        ],
        hide_index=True,
        use_container_width=True,
        column_config={
            "Current Balance":  st.column_config.NumberColumn(format="$%.2f"),
            "Coupon":           st.column_config.NumberColumn(format="%.6f"),
            "Interest Paid":    st.column_config.NumberColumn(format="$%.2f"),
            "Principal Paid":   st.column_config.NumberColumn(format="$%.2f"),
            "Int. Shortfall":   st.column_config.NumberColumn(format="$%.2f"),
            "Princ. Writedown": st.column_config.NumberColumn(format="$%.2f"),
        },
    )

with tab_cash:
    c1, c2 = st.columns(2)
    with c1:
        st.markdown('<div class="sec-title">Fees Paid</div>', unsafe_allow_html=True)
        st.dataframe(
            [{"Fee": f["name"], "Amount Paid": f.get("paid", 0)} for f in config["fees"]],
            hide_index=True,
            use_container_width=True,
            column_config={"Amount Paid": st.column_config.NumberColumn(format="$%.2f")},
        )
    with c2:
        st.markdown('<div class="sec-title">Income / Adjustments</div>', unsafe_allow_html=True)
        st.dataframe(
            [{"Source": i["source"], "Amount": i.get("amount", 0)} for i in config["income"]],
            hide_index=True,
            use_container_width=True,
            column_config={"Amount": st.column_config.NumberColumn(format="$%.2f")},
        )

    st.markdown('<div class="sec-title" style="margin-top:1rem;">Webapp Data Tieout</div>',
                unsafe_allow_html=True)
    st.dataframe(
        config.get("webappDataTieout", []),
        hide_index=True,
        use_container_width=True,
    )

with tab_json:
    st.markdown('<div class="sec-title">Generated JSON</div>', unsafe_allow_html=True)
    st.markdown(
        '<div class="sec-sub">Use the sidebar <b>Download JSON</b> button to save this to disk.</div>',
        unsafe_allow_html=True,
    )
    st.code(json_text, language="json")
