"""
CLIENT Monthly Report Generator
==============================
Loads ASO + Insured claim files, deduplicates, unions, computes
metrics, and writes a formatted pivot Excel file from scratch.

Layout mirrors the the telecom client monthly template but is built
programmatically — no template file required, fully dynamic columns.

Usage:
    python monthly_pivot.py                        # uses latest downloaded files
    python monthly_pivot.py --month 2026-04        # specify month subfolder
    python monthly_pivot.py --no-upload            # skip Google Drive upload
"""

import argparse
import os
import re
import sys
import traceback
from datetime import datetime
from pathlib import Path

import numpy as np
import pandas as pd
import openpyxl
from openpyxl import Workbook
from openpyxl.styles import (
    Alignment, Border, Font, PatternFill, Side
)
from dotenv import load_dotenv

# ─── Paths ────────────────────────────────────────────────────────────────────

SCRIPT_DIR  = Path(__file__).parent
REPORTS_DIR = SCRIPT_DIR / "reports" / "client"
ENV_FILE    = SCRIPT_DIR / ".env"

# ─── Constants ────────────────────────────────────────────────────────────────

SUB_COMPANIES = ["TFXD", "TMBL", "TTMI"]

ASO_BENEFIT_GROUPS = ["DT", "GL", "MA", "MCU", "OP", "RM-RB", "RM-RI", "RM-RJ", "RM-KM"]

# Policy start dates — if filter_date is before the start, clamp to start date
POLICY_STARTS = {
    "1BD14012600036": pd.Timestamp("2026-03-01"),
    "1BD14012500073": pd.Timestamp("2025-03-01"),
}

# Fixed row numbers in the output sheet
R_TITLE          = 1
R_UPDATE         = 2
R_DATE           = 4   # month date headers
R_ASO_INS        = 5   # "ASO" (2 cols) | "Insured" (2 cols) per month

# Each month = 4 cols: aso_vol | aso_amt | ins_vol | ins_amt
# Case rows  → write to aso_vol + ins_vol
# Amount rows → write to aso_amt + ins_amt
R_CASES_HDR      = 6
R_CASES_CASH     = 7
R_CASES_CASH_FXD = 8
R_CASES_CASH_MBL = 9
R_CASES_CASH_TMI = 10
R_CASES_REIM     = 11
R_CASES_REIM_FXD = 12
R_CASES_REIM_MBL = 13
R_CASES_REIM_TMI = 14

R_AMT_HDR        = 16
R_AMT_CASH       = 17
R_AMT_CASH_FXD   = 18
R_AMT_CASH_MBL   = 19
R_AMT_CASH_TMI   = 20
R_AMT_REIM       = 21
R_AMT_REIM_FXD   = 22
R_AMT_REIM_MBL   = 23
R_AMT_REIM_TMI   = 24

R_SLA_HDR        = 26
R_SLA_DATE       = 27   # month date headers (new)
R_SLA_SUBHDR     = 28   # ASO / Insured sub-headers (new)
R_SLA_COMP       = 29
R_SLA_LT3        = 30
R_SLA_GT10       = 31
R_SLA_4_7        = 32
R_SLA_8_10       = 33
R_SLA_PENDING    = 35
R_SLA_REJECT     = 36
R_SLA_INPROG     = 37
R_SLA_ONGOING    = 38

LAST_ROW = R_SLA_ONGOING

# column B spans cols 2-5 (label area)
LABEL_COL      = 2   # col B
LABEL_MERGE    = 5   # merged B:E
DATA_START     = 6   # first data column (F)
COLS_PER_MONTH = 4   # aso_vol | aso_amt | ins_vol | ins_amt


# ─── Styling helpers ──────────────────────────────────────────────────────────

def thin_border(top=False, bottom=False, left=False, right=False):
    s = Side(style="thin")
    n = Side(style=None)
    return Border(
        top    = s if top    else n,
        bottom = s if bottom else n,
        left   = s if left   else n,
        right  = s if right  else n,
    )

def all_border():
    s = Side(style="thin")
    return Border(top=s, bottom=s, left=s, right=s)

def apply_border_range(ws, start_row, start_col, end_row, end_col):
    """Apply thin outer border to every cell in a (possibly merged) range.
    Necessary because openpyxl only renders borders set on individual cells,
    so merged-range borders must be set on each edge cell explicitly."""
    thin = Side(style="thin")
    no   = Side(style=None)
    for r in range(start_row, end_row + 1):
        for c in range(start_col, end_col + 1):
            ws.cell(r, c).border = Border(
                top    = thin if r == start_row else no,
                bottom = thin if r == end_row   else no,
                left   = thin if c == start_col else no,
                right  = thin if c == end_col   else no,
            )

BOLD       = Font(bold=True)
CENTER     = Alignment(horizontal="center", vertical="center")
LEFT       = Alignment(horizontal="left",   vertical="center")
RIGHT_ALGN = Alignment(horizontal="right",  vertical="center")
WRAP       = Alignment(wrap_text=True,      vertical="center", horizontal="left")
NUM_INT    = "#,##0"
NUM_AMT    = "#,##0.00"
NUM_DATE   = "mmm-yy"


def set_cell(ws, row, col, value=None, bold=False, align=None,
             number_format=None, border=None, font=None):
    cell = ws.cell(row=row, column=col)
    if value is not None:
        cell.value = value
    if bold or font:
        cell.font = font or Font(bold=bold)
    if align:
        cell.alignment = align
    if number_format:
        cell.number_format = number_format
    if border:
        cell.border = border
    return cell


# ─── Claim-id normalizer ──────────────────────────────────────────────────────

def normalize_claim_id_column(df: pd.DataFrame) -> pd.DataFrame:
    """Accept either `claim_id` or `claims_id`; standardize to `claims_id`."""
    if "claims_id" not in df.columns and "claim_id" in df.columns:
        df = df.rename(columns={"claim_id": "claims_id"})
    return df


# ─── Filter date rebuild + policy clamp ──────────────────────────────────────

def rebuild_filter_date(df: pd.DataFrame) -> pd.DataFrame:
    """
    Rebuild filter_date from source columns:
      Cashless      → admission_date
      Reimbursement → received_date (falls back to admission_date if blank)
    """
    df = df.copy()
    admission = pd.to_datetime(df["admission_date"], errors="coerce")
    received  = pd.to_datetime(df["received_date"],  errors="coerce")

    is_cashless = df["Claim_type"].str.strip().str.lower() == "cashless"

    # Start with admission_date for everyone, then override for reimbursement
    filter_date = admission.copy()
    reimb_mask  = ~is_cashless
    # Use received_date where available, else fall back to admission_date
    filter_date[reimb_mask] = received[reimb_mask].where(
        received[reimb_mask].notna(), admission[reimb_mask]
    )
    df["filter_date"] = filter_date
    return df


def apply_filter_date_policy(df: pd.DataFrame) -> pd.DataFrame:
    """
    For each known policy_no, if filter_date is before the policy start date,
    clamp filter_date, admission_date, and received_date to that start date.
    """
    df = df.copy()
    # Ensure datetime dtype (rebuild_filter_date already does this, but guard anyway)
    for col in ("filter_date", "admission_date", "received_date"):
        if not pd.api.types.is_datetime64_any_dtype(df[col]):
            df[col] = pd.to_datetime(df[col], errors="coerce")
    for policy_no, start_date in POLICY_STARTS.items():
        mask = (df["policy_no"] == policy_no) & (df["filter_date"] < start_date)
        if mask.any():
            df.loc[mask, "filter_date"]    = start_date
            df.loc[mask, "admission_date"] = start_date
            df.loc[mask, "received_date"]  = start_date
    return df


# ─── Metric computation ───────────────────────────────────────────────────────

def compute_metrics(df: pd.DataFrame) -> dict:
    """
    Returns nested dict:
      metrics[period][is_aso][metric_key] = value
    """
    df = df.copy()
    df["period"] = pd.to_datetime(df["filter_date"]).dt.to_period("M").astype(str)

    adm   = pd.to_datetime(df["admission_date"], errors="coerce")
    rec   = pd.to_datetime(df["received_date"],  errors="coerce")
    valid = adm.notna() & rec.notna()
    df["sla_days"] = np.nan
    if valid.any():
        df.loc[valid, "sla_days"] = np.busday_count(
            adm[valid].values.astype("datetime64[D]"),
            rec[valid].values.astype("datetime64[D]"),
        )
    df["sla_days"] = df["sla_days"].clip(lower=0)   # keep NaN for incomplete SLA

    results = {}
    _today = np.datetime64("today", "D")

    for (period, is_aso), grp in df.groupby(["period", "is_aso"]):
        m = {}

        ct_mapped = grp["Claim_type"].map(lambda x: "cashless" if x == "Cashless" else "reimburse")
        for ct_key, ct_grp in grp.groupby(ct_mapped):
            for sub in SUB_COMPANIES:
                sub_grp = ct_grp[ct_grp["sub_company_id"] == sub]
                m[f"cases_{ct_key}_{sub}"]  = int(sub_grp["claims_id"].nunique())
                m[f"amount_{ct_key}_{sub}"] = float(sub_grp["Approved"].sum())

        # ── SLA completed buckets (only rows where received_date exists) ──────
        done = grp[grp["sla_days"].notna()]
        m["sla_lt3"]  = int(done.loc[done["sla_days"] <= 3,  "claims_id"].nunique())
        m["sla_4_7"]  = int(done.loc[(done["sla_days"] >= 4)  & (done["sla_days"] <= 7),  "claims_id"].nunique())
        m["sla_8_10"] = int(done.loc[(done["sla_days"] >= 8)  & (done["sla_days"] <= 10), "claims_id"].nunique())
        m["sla_gt10"] = int(done.loc[done["sla_days"] > 10,  "claims_id"].nunique())

        # ── Status-based buckets from claim_status_system ──────────────────────
        status = grp["claim_status_system"].fillna("").str.lower().str.strip()
        m["sla_pending"] = int(grp.loc[status.str.contains("pending", na=False), "claims_id"].nunique())
        m["sla_reject"]  = int(grp.loc[status.str.contains("reject",  na=False), "claims_id"].nunique())

        # ── In Progress = claims where received_date is null (SLA incomplete) ─
        incomplete = grp["sla_days"].isna()
        m["sla_in_progress"] = int(grp.loc[incomplete, "claims_id"].nunique())

        # ── on going > 3 days = incomplete SLA AND open > 3 working days ─────
        adm_col = pd.to_datetime(grp["admission_date"], errors="coerce")
        open_days = pd.Series(np.nan, index=grp.index)
        adm_valid = adm_col.notna() & incomplete
        if adm_valid.any():
            open_days[adm_valid] = np.busday_count(
                adm_col[adm_valid].values.astype("datetime64[D]"), _today
            )
        m["sla_ongoing_gt3"] = int(grp.loc[incomplete & (open_days > 3), "claims_id"].nunique())

        # Subtotals for section header rows
        m["cases_cashless_total"]  = sum(m.get(f"cases_cashless_{s}",  0) for s in SUB_COMPANIES)
        m["cases_reimburse_total"] = sum(m.get(f"cases_reimburse_{s}", 0) for s in SUB_COMPANIES)
        m["cases_total"]           = m["cases_cashless_total"] + m["cases_reimburse_total"]
        m["amount_cashless_total"] = sum(m.get(f"amount_cashless_{s}",  0) for s in SUB_COMPANIES)
        m["amount_reimburse_total"]= sum(m.get(f"amount_reimburse_{s}", 0) for s in SUB_COMPANIES)
        m["amount_total"]          = m["amount_cashless_total"] + m["amount_reimburse_total"]
        m["sla_completed"]         = m["sla_lt3"] + m["sla_4_7"] + m["sla_8_10"] + m["sla_gt10"]

        results.setdefault(period, {})[is_aso] = m

    return results


def compute_totals(metrics: dict) -> dict:
    """Sum metrics across all periods → {is_aso → {metric_key → total}}"""
    totals = {}
    for by_aso in metrics.values():
        for is_aso, m in by_aso.items():
            for key, val in m.items():
                totals.setdefault(is_aso, {}).setdefault(key, 0)
                totals[is_aso][key] += val
    return totals


# ─── Benefit breakdown ────────────────────────────────────────────────────────

# Known descriptions (matches template labels)
BENEFIT_DESC = {
    "DT":    "Dental Employee Benefit",
    "GL":    "Glasses",
    "MA":    "Maternity Employee Benefit",
    "MCU":   "Medical Check Up Employee Benefit",
    "OP":    "Outpatient Employee Benefit",
    "RM-RB": "Santunan Duka",
    "RM-RI": "Reimbursement Rawat Inap",
    "RM-RJ": "Reimbursement Rawat Jalan",
    "RM-KM": "Reimbursement Kacamata",
    "IP":    "Inpatient Employee Benefit",
    "UNSPECIFIED": "Unspecified Benefit Code",
}



def _fallback_product_type(code) -> str:
    """Fallback logic to infer product type from benefit_code if product_type is missing."""
    if pd.isna(code) or str(code).strip() in ("", "-"):
        return "UNSPECIFIED"
    code = str(code).strip()
    if code.startswith("RM-"):
        m = re.match(r"(RM-[A-Z]+)", code)
        return m.group(1) if m else "UNSPECIFIED"
    m = re.match(r"([A-Za-z]+)", code)
    return m.group(1).upper() if m else "UNSPECIFIED"


def compute_benefit_metrics(df: pd.DataFrame) -> dict:
    """
    Returns:
      benefit_metrics[period][is_aso][group] = {"vol": int, "amount": float}
    """
    df = df.copy()
    df["period"]        = pd.to_datetime(df["filter_date"]).dt.to_period("M").astype(str)
    
    # Use product_type. If missing or blank, fallback to parsing benefit_code
    df["benefit_group"] = df["product_type"].astype(str).str.strip()
    missing_mask = df["benefit_group"].isin(["", "nan", "None", "<NA>"]) | df["product_type"].isna()
    
    if missing_mask.any():
        df.loc[missing_mask, "benefit_group"] = df.loc[missing_mask, "benefit_code"].apply(_fallback_product_type)
        
    df["benefit_group"] = df["benefit_group"].replace(["", "nan", "None", "<NA>"], "UNSPECIFIED")
    
    results = {}
    for (period, is_aso, bg), grp in df.groupby(["period", "is_aso", "benefit_group"]):
        results.setdefault(period, {}).setdefault(is_aso, {})[bg] = {
            "vol":    int(grp["claims_id"].nunique()),
            "amount": float(grp["Approved"].sum()),
        }
        
    # Aggregate COMBINED metrics
    for period, p_data in results.items():
        combined = {}
        for is_aso, aso_data in p_data.items():
            for bg, metrics in aso_data.items():
                if bg not in combined:
                    combined[bg] = {"vol": 0, "amount": 0.0}
                combined[bg]["vol"] += metrics["vol"]
                combined[bg]["amount"] += metrics["amount"]
        results[period]["COMBINED"] = combined
        
    return results


def benefit_totals(benefit_metrics: dict) -> dict:
    """Sum benefit metrics across all periods → {is_aso → {group → {vol, amount}}}"""
    totals = {}
    for by_aso in benefit_metrics.values():
        for is_aso, by_group in by_aso.items():
            for group, vals in by_group.items():
                t = totals.setdefault(is_aso, {}).setdefault(group, {"vol": 0, "amount": 0.0})
                t["vol"]    += vals["vol"]
                t["amount"] += vals["amount"]
    return totals


# ─── Benefit section writer ───────────────────────────────────────────────────

def build_benefit_section(
    ws,
    label: str,           # "ASO" or "Insured"
    is_aso_key: str,      # "ASO" or "INSURED"
    sorted_periods: list,
    benefit_metrics: dict,
    btotals: dict,
    start_row: int,
    aso_vol_fn, aso_amt_fn, ins_vol_fn, ins_amt_fn,
    total_aso_vol: int, total_aso_amt: int,
    total_ins_vol: int, total_ins_amt: int,
    last_col: int,
    static_groups: list = None,
) -> int:
    """
    Write one benefit block (ASO or Insured).
    Each month spans all 4 cols (aso_vol : ins_amt).
      Date header  → merged aso_vol_fn(i) : ins_amt_fn(i)
      Vol. header  → merged aso_vol_fn(i) : aso_amt_fn(i)
      Amount header→ merged ins_vol_fn(i) : ins_amt_fn(i)
      Data vol     → aso_vol_fn(i) (merged with aso_amt_fn)
      Data amount  → ins_vol_fn(i) (merged with ins_amt_fn)
    Total block mirrors the same structure at the end.
    Returns the next available row after this block.
    """
    n_months = len(sorted_periods)

    # ── Section title (no fill, bold black text) ──────────────────────────────
    ws.merge_cells(
        start_row=start_row, start_column=LABEL_COL,
        end_row=start_row,   end_column=last_col
    )
    cell = ws.cell(row=start_row, column=LABEL_COL)
    cell.value     = label
    cell.font      = Font(bold=True)
    cell.alignment = LEFT
    apply_border_range(ws, start_row, LABEL_COL, start_row, last_col)
    ws.row_dimensions[start_row].height = 18

    # ── Date header row — each month merges all 4 cols (no fill) ─────────────
    r_date = start_row + 1
    ws.merge_cells(
        start_row=r_date, start_column=LABEL_COL,
        end_row=r_date,   end_column=LABEL_MERGE
    )
    apply_border_range(ws, r_date, LABEL_COL, r_date, LABEL_MERGE)
    for i, period in enumerate(sorted_periods):
        first_of_month = datetime.strptime(period + "-01", "%Y-%m-%d")
        ws.merge_cells(
            start_row=r_date, start_column=aso_vol_fn(i),
            end_row=r_date,   end_column=ins_amt_fn(i)
        )
        cell = ws.cell(row=r_date, column=aso_vol_fn(i))
        cell.value         = first_of_month
        cell.number_format = NUM_DATE
        cell.font          = Font(bold=True)
        cell.alignment     = CENTER
        apply_border_range(ws, r_date, aso_vol_fn(i), r_date, ins_amt_fn(i))
    # TOTAL — merge all 4 total cols
    ws.merge_cells(
        start_row=r_date, start_column=total_aso_vol,
        end_row=r_date,   end_column=total_ins_amt
    )
    hdr = ws.cell(row=r_date, column=total_aso_vol)
    hdr.value     = "TOTAL"
    hdr.font      = Font(bold=True)
    hdr.alignment = CENTER
    apply_border_range(ws, r_date, total_aso_vol, r_date, total_ins_amt)

    # ── Sub-header row — Vol.(F) | %(G) | Amount(H:I merged) per month ──────────
    r_sub = start_row + 2
    ws.merge_cells(
        start_row=r_sub, start_column=LABEL_COL,
        end_row=r_sub,   end_column=LABEL_MERGE
    )
    apply_border_range(ws, r_sub, LABEL_COL, r_sub, LABEL_MERGE)
    for i in range(n_months):
        # F: "Vol." (single cell, no merge)
        set_cell(ws, r_sub, aso_vol_fn(i), "Vol.", bold=True, align=CENTER)
        apply_border_range(ws, r_sub, aso_vol_fn(i), r_sub, aso_vol_fn(i))
        # G: "%" (single cell)
        set_cell(ws, r_sub, aso_amt_fn(i), "%",    bold=True, align=CENTER)
        apply_border_range(ws, r_sub, aso_amt_fn(i), r_sub, aso_amt_fn(i))
        # H: "Amount" (single cell, no merge)
        set_cell(ws, r_sub, ins_vol_fn(i), "Amount", bold=True, align=CENTER)
        apply_border_range(ws, r_sub, ins_vol_fn(i), r_sub, ins_vol_fn(i))
        # I: "%" (single cell)
        set_cell(ws, r_sub, ins_amt_fn(i), "%",      bold=True, align=CENTER)
        apply_border_range(ws, r_sub, ins_amt_fn(i), r_sub, ins_amt_fn(i))
    # Total sub-headers
    set_cell(ws, r_sub, total_aso_vol, "Vol.",   bold=True, align=CENTER)
    apply_border_range(ws, r_sub, total_aso_vol, r_sub, total_aso_vol)
    set_cell(ws, r_sub, total_aso_amt, "%",      bold=True, align=CENTER)
    apply_border_range(ws, r_sub, total_aso_amt, r_sub, total_aso_amt)
    set_cell(ws, r_sub, total_ins_vol, "Amount", bold=True, align=CENTER)
    apply_border_range(ws, r_sub, total_ins_vol, r_sub, total_ins_vol)
    set_cell(ws, r_sub, total_ins_amt, "%",      bold=True, align=CENTER)
    apply_border_range(ws, r_sub, total_ins_amt, r_sub, total_ins_amt)

    # ── Collect benefit groups for this is_aso_key ────────────────────────────
    if static_groups is not None:
        all_groups = static_groups
    else:
        all_groups = sorted({
            g
            for by_aso in benefit_metrics.values()
            for g in by_aso.get(is_aso_key, {}).keys()
        })

    # Pre-compute row numbers and totals needed for % formulas
    r_data_start    = start_row + 3
    total_row_num   = r_data_start + len(all_groups)   # the "Total" row
    grand_total_vol = sum(
        btotals.get(is_aso_key, {}).get(g, {}).get("vol", 0)
        for g in all_groups
    )
    grand_total_amt = sum(
        btotals.get(is_aso_key, {}).get(g, {}).get("amount", 0.0)
        for g in all_groups
    )

    # ── Data rows (one per benefit group) ────────────────────────────────────
    r_data = r_data_start
    for group in all_groups:
        desc = BENEFIT_DESC.get(group, group)
        ws.merge_cells(
            start_row=r_data, start_column=LABEL_COL,
            end_row=r_data,   end_column=LABEL_MERGE
        )
        cell = ws.cell(row=r_data, column=LABEL_COL)
        cell.value     = f"{group}  :  {desc}"
        cell.alignment = LEFT
        apply_border_range(ws, r_data, LABEL_COL, r_data, LABEL_MERGE)

        for i, period in enumerate(sorted_periods):
            bdata   = benefit_metrics.get(period, {}).get(is_aso_key, {}).get(group, {})
            vol_ltr = openpyxl.utils.get_column_letter(aso_vol_fn(i))
            amt_ltr = openpyxl.utils.get_column_letter(ins_vol_fn(i))

            # F: Vol. count (single cell)
            set_cell(ws, r_data, aso_vol_fn(i), bdata.get("vol", 0),
                     align=RIGHT_ALGN, number_format=NUM_INT)
            apply_border_range(ws, r_data, aso_vol_fn(i), r_data, aso_vol_fn(i))

            # G: % vol = F_this / F_total
            set_cell(ws, r_data, aso_amt_fn(i),
                     f"=IF({vol_ltr}{total_row_num}=0,0,{vol_ltr}{r_data}/{vol_ltr}{total_row_num})",
                     align=RIGHT_ALGN, number_format="0.0%")
            apply_border_range(ws, r_data, aso_amt_fn(i), r_data, aso_amt_fn(i))

            # H: Amount value (single cell)
            set_cell(ws, r_data, ins_vol_fn(i), bdata.get("amount", 0.0),
                     align=RIGHT_ALGN, number_format=NUM_AMT)
            apply_border_range(ws, r_data, ins_vol_fn(i), r_data, ins_vol_fn(i))

            # I: % amount = H_this / H_total
            set_cell(ws, r_data, ins_amt_fn(i),
                     f"=IF({amt_ltr}{total_row_num}=0,0,{amt_ltr}{r_data}/{amt_ltr}{total_row_num})",
                     align=RIGHT_ALGN, number_format="0.0%")
            apply_border_range(ws, r_data, ins_amt_fn(i), r_data, ins_amt_fn(i))

        # TOTAL column — F: vol, G: % vol, H: amount, I: % amount (all single cells)
        t     = btotals.get(is_aso_key, {}).get(group, {})
        t_vol = t.get("vol", 0)
        t_amt = t.get("amount", 0.0)
        set_cell(ws, r_data, total_aso_vol, t_vol,
                 bold=True, align=RIGHT_ALGN, number_format=NUM_INT)
        apply_border_range(ws, r_data, total_aso_vol, r_data, total_aso_vol)
        set_cell(ws, r_data, total_aso_amt,
                 t_vol / grand_total_vol if grand_total_vol > 0 else 0.0,
                 bold=True, align=RIGHT_ALGN, number_format="0.0%")
        apply_border_range(ws, r_data, total_aso_amt, r_data, total_aso_amt)
        set_cell(ws, r_data, total_ins_vol, t_amt,
                 bold=True, align=RIGHT_ALGN, number_format=NUM_AMT)
        apply_border_range(ws, r_data, total_ins_vol, r_data, total_ins_vol)
        set_cell(ws, r_data, total_ins_amt,
                 t_amt / grand_total_amt if grand_total_amt > 0 else 0.0,
                 bold=True, align=RIGHT_ALGN, number_format="0.0%")
        apply_border_range(ws, r_data, total_ins_amt, r_data, total_ins_amt)
        r_data += 1

    # ── Total row (r_data == total_row_num) ───────────────────────────────────
    ws.merge_cells(
        start_row=r_data, start_column=LABEL_COL,
        end_row=r_data,   end_column=LABEL_MERGE
    )
    cell = ws.cell(row=r_data, column=LABEL_COL)
    cell.value = "Total"
    cell.font  = BOLD
    apply_border_range(ws, r_data, LABEL_COL, r_data, LABEL_MERGE)

    for i, period in enumerate(sorted_periods):
        grp_data = benefit_metrics.get(period, {}).get(is_aso_key, {})
        vol_ltr  = openpyxl.utils.get_column_letter(aso_vol_fn(i))
        gpct_ltr = openpyxl.utils.get_column_letter(aso_amt_fn(i))
        amt_ltr  = openpyxl.utils.get_column_letter(ins_vol_fn(i))
        apct_ltr = openpyxl.utils.get_column_letter(ins_amt_fn(i))

        # F: SUM of vol data rows
        set_cell(ws, r_data, aso_vol_fn(i),
                 f"=SUM({vol_ltr}{r_data_start}:{vol_ltr}{r_data - 1})",
                 bold=True, align=RIGHT_ALGN, number_format=NUM_INT)
        apply_border_range(ws, r_data, aso_vol_fn(i), r_data, aso_vol_fn(i))

        # G: SUM of % vol (= 100%)
        set_cell(ws, r_data, aso_amt_fn(i),
                 f"=SUM({gpct_ltr}{r_data_start}:{gpct_ltr}{r_data - 1})",
                 bold=True, align=RIGHT_ALGN, number_format="0.0%")
        apply_border_range(ws, r_data, aso_amt_fn(i), r_data, aso_amt_fn(i))

        # H: SUM of amount data rows
        set_cell(ws, r_data, ins_vol_fn(i),
                 f"=SUM({amt_ltr}{r_data_start}:{amt_ltr}{r_data - 1})",
                 bold=True, align=RIGHT_ALGN, number_format=NUM_AMT)
        apply_border_range(ws, r_data, ins_vol_fn(i), r_data, ins_vol_fn(i))

        # I: SUM of % amount (= 100%)
        set_cell(ws, r_data, ins_amt_fn(i),
                 f"=SUM({apct_ltr}{r_data_start}:{apct_ltr}{r_data - 1})",
                 bold=True, align=RIGHT_ALGN, number_format="0.0%")
        apply_border_range(ws, r_data, ins_amt_fn(i), r_data, ins_amt_fn(i))

    # TOTAL column total row — F: grand total vol, G: 100%, H: grand total amt, I: 100%
    set_cell(ws, r_data, total_aso_vol, grand_total_vol, bold=True,
             align=RIGHT_ALGN, number_format=NUM_INT)
    apply_border_range(ws, r_data, total_aso_vol, r_data, total_aso_vol)
    set_cell(ws, r_data, total_aso_amt, 1.0, bold=True,
             align=RIGHT_ALGN, number_format="0.0%")
    apply_border_range(ws, r_data, total_aso_amt, r_data, total_aso_amt)
    set_cell(ws, r_data, total_ins_vol, grand_total_amt, bold=True,
             align=RIGHT_ALGN, number_format=NUM_AMT)
    apply_border_range(ws, r_data, total_ins_vol, r_data, total_ins_vol)
    set_cell(ws, r_data, total_ins_amt, 1.0, bold=True,
             align=RIGHT_ALGN, number_format="0.0%")
    apply_border_range(ws, r_data, total_ins_amt, r_data, total_ins_amt)

    return r_data + 1   # next available row


# ─── Excel writer (from scratch) ──────────────────────────────────────────────

def build_report(
    periods: list,
    metrics: dict,
    totals: dict,
    benefit_metrics: dict,
    btotals: dict,
    month_str: str,
    output_file: Path,
):
    wb = Workbook()
    ws = wb.active
    ws.title = "Monthly Report"

    sorted_periods = sorted(periods)
    n_months       = len(sorted_periods)

    # ── Column positions (4 per month: aso_vol | aso_amt | ins_vol | ins_amt) ─
    def aso_vol_col(i): return DATA_START + i * COLS_PER_MONTH
    def aso_amt_col(i): return DATA_START + i * COLS_PER_MONTH + 1
    def ins_vol_col(i): return DATA_START + i * COLS_PER_MONTH + 2
    def ins_amt_col(i): return DATA_START + i * COLS_PER_MONTH + 3

    total_aso_vol = DATA_START + n_months * COLS_PER_MONTH
    total_aso_amt = total_aso_vol + 1
    total_ins_vol = total_aso_vol + 2
    total_ins_amt = total_aso_vol + 3
    last_col      = total_ins_amt

    # ── Column widths ─────────────────────────────────────────────────────────
    ws.column_dimensions["A"].width = 2
    for c in range(LABEL_COL, LABEL_MERGE + 1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(c)].width = 8
    for i in range(n_months + 1):   # +1 for Total block
        base = DATA_START + i * COLS_PER_MONTH
        for offset, w in enumerate([12, 14, 12, 14]):
            ws.column_dimensions[openpyxl.utils.get_column_letter(base + offset)].width = w

    # ── Row heights ───────────────────────────────────────────────────────────
    ws.row_dimensions[R_TITLE].height   = 20
    ws.row_dimensions[R_DATE].height    = 20
    ws.row_dimensions[R_ASO_INS].height = 16

    # ── Title rows ────────────────────────────────────────────────────────────
    ws.merge_cells(
        start_row=R_TITLE, start_column=LABEL_COL,
        end_row=R_TITLE,   end_column=last_col
    )
    set_cell(ws, R_TITLE, LABEL_COL,
             "TELEKOMUNIKASI SELULAR",
             font=Font(bold=True, size=13), align=CENTER)

    end_of_month = pd.Period(month_str, "M").end_time.date()
    ws.merge_cells(
        start_row=R_UPDATE, start_column=LABEL_COL,
        end_row=R_UPDATE,   end_column=last_col
    )
    set_cell(ws, R_UPDATE, LABEL_COL,
             f"Update per {end_of_month.day} {end_of_month.strftime('%B %Y')}",
             align=CENTER)

    # ── Date header row (merge all 4 cols per month) ──────────────────────────
    ws.merge_cells(
        start_row=R_DATE, start_column=LABEL_COL,
        end_row=R_DATE,   end_column=LABEL_MERGE
    )
    for i, period in enumerate(sorted_periods):
        first_of_month = datetime.strptime(period + "-01", "%Y-%m-%d")
        ws.merge_cells(
            start_row=R_DATE, start_column=aso_vol_col(i),
            end_row=R_DATE,   end_column=ins_amt_col(i)
        )
        cell = ws.cell(row=R_DATE, column=aso_vol_col(i))
        cell.value         = first_of_month
        cell.number_format = NUM_DATE
        cell.font          = BOLD
        cell.alignment     = CENTER
        apply_border_range(ws, R_DATE, aso_vol_col(i), R_DATE, ins_amt_col(i))

    # Total date header
    ws.merge_cells(
        start_row=R_DATE, start_column=total_aso_vol,
        end_row=R_DATE,   end_column=total_ins_amt
    )
    set_cell(ws, R_DATE, total_aso_vol, "TOTAL", bold=True, align=CENTER)
    apply_border_range(ws, R_DATE, total_aso_vol, R_DATE, total_ins_amt)

    # ── ASO / Insured sub-header row ("ASO" 2 cols | "Insured" 2 cols) ────────
    ws.merge_cells(
        start_row=R_ASO_INS, start_column=LABEL_COL,
        end_row=R_ASO_INS,   end_column=LABEL_MERGE
    )
    for i in range(n_months):
        ws.merge_cells(
            start_row=R_ASO_INS, start_column=aso_vol_col(i),
            end_row=R_ASO_INS,   end_column=aso_amt_col(i)
        )
        set_cell(ws, R_ASO_INS, aso_vol_col(i), "ASO", bold=True, align=CENTER)
        apply_border_range(ws, R_ASO_INS, aso_vol_col(i), R_ASO_INS, aso_amt_col(i))
        ws.merge_cells(
            start_row=R_ASO_INS, start_column=ins_vol_col(i),
            end_row=R_ASO_INS,   end_column=ins_amt_col(i)
        )
        set_cell(ws, R_ASO_INS, ins_vol_col(i), "Insured", bold=True, align=CENTER)
        apply_border_range(ws, R_ASO_INS, ins_vol_col(i), R_ASO_INS, ins_amt_col(i))
    # Total sub-headers
    ws.merge_cells(
        start_row=R_ASO_INS, start_column=total_aso_vol,
        end_row=R_ASO_INS,   end_column=total_aso_amt
    )
    set_cell(ws, R_ASO_INS, total_aso_vol, "ASO", bold=True, align=CENTER)
    apply_border_range(ws, R_ASO_INS, total_aso_vol, R_ASO_INS, total_aso_amt)
    ws.merge_cells(
        start_row=R_ASO_INS, start_column=total_ins_vol,
        end_row=R_ASO_INS,   end_column=total_ins_amt
    )
    set_cell(ws, R_ASO_INS, total_ins_vol, "Insured", bold=True, align=CENTER)
    apply_border_range(ws, R_ASO_INS, total_ins_vol, R_ASO_INS, total_ins_amt)

    # ── Row labels ────────────────────────────────────────────────────────────
    def write_label(row, text, bold=False, indent=0):
        ws.merge_cells(
            start_row=row, start_column=LABEL_COL,
            end_row=row,   end_column=LABEL_MERGE
        )
        prefix = "  " * indent
        cell = ws.cell(row=row, column=LABEL_COL)
        cell.value     = prefix + text
        cell.font      = Font(bold=bold)
        cell.alignment = LEFT
        apply_border_range(ws, row, LABEL_COL, row, LABEL_MERGE)

    write_label(R_CASES_HDR,      "Claim Total Cases",   bold=True)
    write_label(R_CASES_CASH,     "- Cashless",          indent=1)
    write_label(R_CASES_CASH_FXD, "TFXD",                indent=2)
    write_label(R_CASES_CASH_MBL, "TMBL",                indent=2)
    write_label(R_CASES_CASH_TMI, "TTMI",                indent=2)
    write_label(R_CASES_REIM,     "- Reimburse",         indent=1)
    write_label(R_CASES_REIM_FXD, "TFXD",                indent=2)
    write_label(R_CASES_REIM_MBL, "TMBL",                indent=2)
    write_label(R_CASES_REIM_TMI, "TTMI",                indent=2)

    write_label(R_AMT_HDR,        "Claim Total Amount",  bold=True)
    write_label(R_AMT_CASH,       "- Cashless",          indent=1)
    write_label(R_AMT_CASH_FXD,   "TFXD",                indent=2)
    write_label(R_AMT_CASH_MBL,   "TMBL",                indent=2)
    write_label(R_AMT_CASH_TMI,   "TTMI",                indent=2)
    write_label(R_AMT_REIM,       "- Reimburse",         indent=1)
    write_label(R_AMT_REIM_FXD,   "TFXD",                indent=2)
    write_label(R_AMT_REIM_MBL,   "TMBL",                indent=2)
    write_label(R_AMT_REIM_TMI,   "TTMI",                indent=2)

    # R_SLA_HDR (row 26) — border only, label moved to R_SLA_SUBHDR (row 28)
    ws.merge_cells(start_row=R_SLA_HDR, start_column=LABEL_COL,
                   end_row=R_SLA_HDR,   end_column=LABEL_MERGE)
    apply_border_range(ws, R_SLA_HDR, LABEL_COL, R_SLA_HDR, LABEL_MERGE)
    write_label(R_SLA_COMP,       "Completed",           bold=True)
    write_label(R_SLA_LT3,        "< 3 working days",    indent=1)
    write_label(R_SLA_GT10,       "> 10 working days",   indent=1)
    write_label(R_SLA_4_7,        "4-7 working days",    indent=1)
    write_label(R_SLA_8_10,       "8-10 working days",   indent=1)
    write_label(R_SLA_PENDING,    "Pending",             bold=True)
    write_label(R_SLA_REJECT,     "Reject",              bold=True)
    write_label(R_SLA_INPROG,     "In Progress",         bold=True)
    write_label(R_SLA_ONGOING,    "on going > 3 days",   indent=1)

    # ── SLA date header row (month dates, same style as main R_DATE) ──────────
    ws.merge_cells(
        start_row=R_SLA_DATE, start_column=LABEL_COL,
        end_row=R_SLA_DATE,   end_column=LABEL_MERGE
    )
    for i, period in enumerate(sorted_periods):
        first_of_month = datetime.strptime(period + "-01", "%Y-%m-%d")
        ws.merge_cells(
            start_row=R_SLA_DATE, start_column=aso_vol_col(i),
            end_row=R_SLA_DATE,   end_column=ins_amt_col(i)
        )
        cell = ws.cell(row=R_SLA_DATE, column=aso_vol_col(i))
        cell.value         = first_of_month
        cell.number_format = NUM_DATE
        cell.font          = BOLD
        cell.alignment     = CENTER
        apply_border_range(ws, R_SLA_DATE, aso_vol_col(i), R_SLA_DATE, ins_amt_col(i))
    ws.merge_cells(
        start_row=R_SLA_DATE, start_column=total_aso_vol,
        end_row=R_SLA_DATE,   end_column=total_ins_amt
    )
    set_cell(ws, R_SLA_DATE, total_aso_vol, "TOTAL", bold=True, align=CENTER)
    apply_border_range(ws, R_SLA_DATE, total_aso_vol, R_SLA_DATE, total_ins_amt)
    ws.row_dimensions[R_SLA_DATE].height = 20

    # ── SLA sub-header row: B:E="SLA", F=ASO, G=%, H=Insured, I=% ───────────
    ws.merge_cells(
        start_row=R_SLA_SUBHDR, start_column=LABEL_COL,
        end_row=R_SLA_SUBHDR,   end_column=LABEL_MERGE
    )
    cell = ws.cell(row=R_SLA_SUBHDR, column=LABEL_COL)
    cell.value     = "SLA"
    cell.font      = Font(bold=True)
    cell.alignment = LEFT
    apply_border_range(ws, R_SLA_SUBHDR, LABEL_COL, R_SLA_SUBHDR, LABEL_MERGE)
    for i in range(n_months):
        set_cell(ws, R_SLA_SUBHDR, aso_vol_col(i), "ASO",     bold=True, align=CENTER, border=all_border())
        set_cell(ws, R_SLA_SUBHDR, aso_amt_col(i), "%",       bold=True, align=CENTER, border=all_border())
        set_cell(ws, R_SLA_SUBHDR, ins_vol_col(i), "Insured", bold=True, align=CENTER, border=all_border())
        set_cell(ws, R_SLA_SUBHDR, ins_amt_col(i), "%",       bold=True, align=CENTER, border=all_border())
    set_cell(ws, R_SLA_SUBHDR, total_aso_vol, "ASO",     bold=True, align=CENTER, border=all_border())
    set_cell(ws, R_SLA_SUBHDR, total_aso_amt, "%",       bold=True, align=CENTER, border=all_border())
    set_cell(ws, R_SLA_SUBHDR, total_ins_vol, "Insured", bold=True, align=CENTER, border=all_border())
    set_cell(ws, R_SLA_SUBHDR, total_ins_amt, "%",       bold=True, align=CENTER, border=all_border())

    # ── Data mapping ──────────────────────────────────────────────────────────
    # Each entry: (cases_metric, amount_metric, row)
    # cases_metric → written to aso_vol + ins_vol columns
    # amount_metric → written to aso_amt + ins_amt columns
    # Use None for amount_metric on SLA rows (count only)
    DATA_ROWS = [
        # (cases_key,                 amount_key,               row)
        ("cases_total",           "amount_total",           R_CASES_HDR),
        ("cases_cashless_total",  "amount_cashless_total",  R_CASES_CASH),
        ("cases_cashless_TFXD",   "amount_cashless_TFXD",   R_CASES_CASH_FXD),
        ("cases_cashless_TMBL",   "amount_cashless_TMBL",   R_CASES_CASH_MBL),
        ("cases_cashless_TTMI",   "amount_cashless_TTMI",   R_CASES_CASH_TMI),
        ("cases_reimburse_total", "amount_reimburse_total", R_CASES_REIM),
        ("cases_reimburse_TFXD",  "amount_reimburse_TFXD",  R_CASES_REIM_FXD),
        ("cases_reimburse_TMBL",  "amount_reimburse_TMBL",  R_CASES_REIM_MBL),
        ("cases_reimburse_TTMI",  "amount_reimburse_TTMI",  R_CASES_REIM_TMI),
        # Amount section (shows same data in amt cols, cases in vol cols)
        ("cases_total",           "amount_total",           R_AMT_HDR),
        ("cases_cashless_total",  "amount_cashless_total",  R_AMT_CASH),
        ("cases_cashless_TFXD",   "amount_cashless_TFXD",   R_AMT_CASH_FXD),
        ("cases_cashless_TMBL",   "amount_cashless_TMBL",   R_AMT_CASH_MBL),
        ("cases_cashless_TTMI",   "amount_cashless_TTMI",   R_AMT_CASH_TMI),
        ("cases_reimburse_total", "amount_reimburse_total", R_AMT_REIM),
        ("cases_reimburse_TFXD",  "amount_reimburse_TFXD",  R_AMT_REIM_FXD),
        ("cases_reimburse_TMBL",  "amount_reimburse_TMBL",  R_AMT_REIM_MBL),
        ("cases_reimburse_TTMI",  "amount_reimburse_TTMI",  R_AMT_REIM_TMI),
        # SLA (count only → vol cols; amt cols left blank)
        ("sla_completed",         None,                     R_SLA_COMP),
        ("sla_lt3",               None,                     R_SLA_LT3),
        ("sla_gt10",              None,                     R_SLA_GT10),
        ("sla_4_7",               None,                     R_SLA_4_7),
        ("sla_8_10",              None,                     R_SLA_8_10),
        ("sla_pending",           None,                     R_SLA_PENDING),
        ("sla_reject",            None,                     R_SLA_REJECT),
        ("sla_in_progress",       None,                     R_SLA_INPROG),
        ("sla_ongoing_gt3",       None,                     R_SLA_ONGOING),
    ]

    # ── Write monthly data ────────────────────────────────────────────────────
    filled = 0
    for i, period in enumerate(sorted_periods):
        by_aso = metrics.get(period, {})
        aso_vol_ltr = openpyxl.utils.get_column_letter(aso_vol_col(i))
        ins_vol_ltr = openpyxl.utils.get_column_letter(ins_vol_col(i))
        for cases_key, amt_key, row_num in DATA_ROWS:
            aso_cases = by_aso.get("ASO",     {}).get(cases_key, 0)
            ins_cases = by_aso.get("INSURED", {}).get(cases_key, 0)
            if amt_key:
                aso_amt = by_aso.get("ASO",     {}).get(amt_key, 0.0)
                ins_amt = by_aso.get("INSURED", {}).get(amt_key, 0.0)
                is_cases_row = R_CASES_HDR <= row_num <= R_CASES_REIM_TMI
                if is_cases_row:
                    # F: cases count (subtotal rows use SUM formula), G: % = F_row / F_CASES_HDR
                    ref = R_CASES_HDR
                    if row_num == R_CASES_CASH:
                        aso_vol_val = f"=SUM({aso_vol_ltr}{R_CASES_CASH_FXD}:{aso_vol_ltr}{R_CASES_CASH_TMI})"
                        ins_vol_val = f"=SUM({ins_vol_ltr}{R_CASES_CASH_FXD}:{ins_vol_ltr}{R_CASES_CASH_TMI})"
                    elif row_num == R_CASES_REIM:
                        aso_vol_val = f"=SUM({aso_vol_ltr}{R_CASES_REIM_FXD}:{aso_vol_ltr}{R_CASES_REIM_TMI})"
                        ins_vol_val = f"=SUM({ins_vol_ltr}{R_CASES_REIM_FXD}:{ins_vol_ltr}{R_CASES_REIM_TMI})"
                    elif row_num == R_CASES_HDR:
                        aso_vol_val = f"={aso_vol_ltr}{R_CASES_CASH}+{aso_vol_ltr}{R_CASES_REIM}"
                        ins_vol_val = f"={ins_vol_ltr}{R_CASES_CASH}+{ins_vol_ltr}{R_CASES_REIM}"
                    else:
                        aso_vol_val = aso_cases
                        ins_vol_val = ins_cases
                    set_cell(ws, row_num, aso_vol_col(i), aso_vol_val,
                             align=RIGHT_ALGN, number_format=NUM_INT)
                    ws.merge_cells(
                        start_row=row_num, start_column=aso_vol_col(i),
                        end_row=row_num,   end_column=aso_amt_col(i)
                    )
                    apply_border_range(ws, row_num, aso_vol_col(i), row_num, aso_amt_col(i))
                    set_cell(ws, row_num, ins_vol_col(i), ins_vol_val,
                             align=RIGHT_ALGN, number_format=NUM_INT)
                    ws.merge_cells(
                        start_row=row_num, start_column=ins_vol_col(i),
                        end_row=row_num,   end_column=ins_amt_col(i)
                    )
                    apply_border_range(ws, row_num, ins_vol_col(i), row_num, ins_amt_col(i))
                else:
                    # Amount section — value only (% column merged away)
                    set_cell(ws, row_num, aso_vol_col(i), aso_amt,
                             align=RIGHT_ALGN, number_format=NUM_AMT)
                    ws.merge_cells(
                        start_row=row_num, start_column=aso_vol_col(i),
                        end_row=row_num,   end_column=aso_amt_col(i)
                    )
                    apply_border_range(ws, row_num, aso_vol_col(i), row_num, aso_amt_col(i))
                    set_cell(ws, row_num, ins_vol_col(i), ins_amt,
                             align=RIGHT_ALGN, number_format=NUM_AMT)
                    ws.merge_cells(
                        start_row=row_num, start_column=ins_vol_col(i),
                        end_row=row_num,   end_column=ins_amt_col(i)
                    )
                    apply_border_range(ws, row_num, ins_vol_col(i), row_num, ins_amt_col(i))
                filled += 4
            else:
                # SLA rows: F=count, G=% (sub-buckets only), H=count, I=%
                is_sla_sub = row_num in (R_SLA_LT3, R_SLA_GT10, R_SLA_4_7, R_SLA_8_10)
                is_ong_sub = row_num == R_SLA_ONGOING
                # F: ASO count
                set_cell(ws, row_num, aso_vol_col(i), aso_cases,
                         align=RIGHT_ALGN, number_format=NUM_INT, border=all_border())
                # G: % of Completed (sub-buckets) / % of In Progress (on going) / blank
                if is_sla_sub:
                    set_cell(ws, row_num, aso_amt_col(i),
                             f"=IF({aso_vol_ltr}{R_SLA_COMP}=0,0,{aso_vol_ltr}{row_num}/{aso_vol_ltr}{R_SLA_COMP})",
                             align=RIGHT_ALGN, number_format="0.0%", border=all_border())
                elif is_ong_sub:
                    set_cell(ws, row_num, aso_amt_col(i),
                             f"=IF({aso_vol_ltr}{R_SLA_INPROG}=0,0,{aso_vol_ltr}{row_num}/{aso_vol_ltr}{R_SLA_INPROG})",
                             align=RIGHT_ALGN, number_format="0.0%", border=all_border())
                else:
                    set_cell(ws, row_num, aso_amt_col(i), border=all_border())
                # H: Insured count
                set_cell(ws, row_num, ins_vol_col(i), ins_cases,
                         align=RIGHT_ALGN, number_format=NUM_INT, border=all_border())
                # I: same % logic for Insured
                if is_sla_sub:
                    set_cell(ws, row_num, ins_amt_col(i),
                             f"=IF({ins_vol_ltr}{R_SLA_COMP}=0,0,{ins_vol_ltr}{row_num}/{ins_vol_ltr}{R_SLA_COMP})",
                             align=RIGHT_ALGN, number_format="0.0%", border=all_border())
                elif is_ong_sub:
                    set_cell(ws, row_num, ins_amt_col(i),
                             f"=IF({ins_vol_ltr}{R_SLA_INPROG}=0,0,{ins_vol_ltr}{row_num}/{ins_vol_ltr}{R_SLA_INPROG})",
                             align=RIGHT_ALGN, number_format="0.0%", border=all_border())
                else:
                    set_cell(ws, row_num, ins_amt_col(i), border=all_border())
                filled += 4

    # ── Write totals ──────────────────────────────────────────────────────────
    tot_cases_aso = totals.get("ASO",     {}).get("cases_total",  0)
    tot_cases_ins = totals.get("INSURED", {}).get("cases_total",  0)
    tot_amt_aso   = totals.get("ASO",     {}).get("amount_total", 0.0)
    tot_amt_ins   = totals.get("INSURED", {}).get("amount_total", 0.0)
    for cases_key, amt_key, row_num in DATA_ROWS:
        aso_cases = totals.get("ASO",     {}).get(cases_key, 0)
        ins_cases = totals.get("INSURED", {}).get(cases_key, 0)
        if amt_key:
            aso_amt_v = totals.get("ASO",     {}).get(amt_key, 0.0)
            ins_amt_v = totals.get("INSURED", {}).get(amt_key, 0.0)
            is_cases_row = R_CASES_HDR <= row_num <= R_CASES_REIM_TMI
            if is_cases_row:
                tot_aso_ltr = openpyxl.utils.get_column_letter(total_aso_vol)
                tot_ins_ltr = openpyxl.utils.get_column_letter(total_ins_vol)
                if row_num == R_CASES_CASH:
                    tot_aso_val = f"=SUM({tot_aso_ltr}{R_CASES_CASH_FXD}:{tot_aso_ltr}{R_CASES_CASH_TMI})"
                    tot_ins_val = f"=SUM({tot_ins_ltr}{R_CASES_CASH_FXD}:{tot_ins_ltr}{R_CASES_CASH_TMI})"
                elif row_num == R_CASES_REIM:
                    tot_aso_val = f"=SUM({tot_aso_ltr}{R_CASES_REIM_FXD}:{tot_aso_ltr}{R_CASES_REIM_TMI})"
                    tot_ins_val = f"=SUM({tot_ins_ltr}{R_CASES_REIM_FXD}:{tot_ins_ltr}{R_CASES_REIM_TMI})"
                elif row_num == R_CASES_HDR:
                    tot_aso_val = f"={tot_aso_ltr}{R_CASES_CASH}+{tot_aso_ltr}{R_CASES_REIM}"
                    tot_ins_val = f"={tot_ins_ltr}{R_CASES_CASH}+{tot_ins_ltr}{R_CASES_REIM}"
                else:
                    tot_aso_val = aso_cases
                    tot_ins_val = ins_cases
                set_cell(ws, row_num, total_aso_vol, tot_aso_val, bold=True,
                         align=RIGHT_ALGN, number_format=NUM_INT)
                ws.merge_cells(
                    start_row=row_num, start_column=total_aso_vol,
                    end_row=row_num,   end_column=total_aso_amt
                )
                apply_border_range(ws, row_num, total_aso_vol, row_num, total_aso_amt)
                set_cell(ws, row_num, total_ins_vol, tot_ins_val, bold=True,
                         align=RIGHT_ALGN, number_format=NUM_INT)
                ws.merge_cells(
                    start_row=row_num, start_column=total_ins_vol,
                    end_row=row_num,   end_column=total_ins_amt
                )
                apply_border_range(ws, row_num, total_ins_vol, row_num, total_ins_amt)
            else:
                set_cell(ws, row_num, total_aso_vol, aso_amt_v, bold=True,
                         align=RIGHT_ALGN, number_format=NUM_AMT)
                ws.merge_cells(
                    start_row=row_num, start_column=total_aso_vol,
                    end_row=row_num,   end_column=total_aso_amt
                )
                apply_border_range(ws, row_num, total_aso_vol, row_num, total_aso_amt)
                set_cell(ws, row_num, total_ins_vol, ins_amt_v, bold=True,
                         align=RIGHT_ALGN, number_format=NUM_AMT)
                ws.merge_cells(
                    start_row=row_num, start_column=total_ins_vol,
                    end_row=row_num,   end_column=total_ins_amt
                )
                apply_border_range(ws, row_num, total_ins_vol, row_num, total_ins_amt)
        else:
            # SLA totals: F=count, G=% (sub-buckets only), H=count, I=%
            is_sla_sub = row_num in (R_SLA_LT3, R_SLA_GT10, R_SLA_4_7, R_SLA_8_10)
            is_ong_sub = row_num == R_SLA_ONGOING
            tot_comp_aso = totals.get("ASO",     {}).get("sla_completed", 0)
            tot_comp_ins = totals.get("INSURED", {}).get("sla_completed", 0)
            tot_prog_aso = totals.get("ASO",     {}).get("sla_in_progress", 0)
            tot_prog_ins = totals.get("INSURED", {}).get("sla_in_progress", 0)

            set_cell(ws, row_num, total_aso_vol, aso_cases, bold=True,
                     align=RIGHT_ALGN, number_format=NUM_INT, border=all_border())
            if is_sla_sub:
                set_cell(ws, row_num, total_aso_amt,
                         aso_cases / tot_comp_aso if tot_comp_aso else 0.0,
                         bold=True, align=RIGHT_ALGN, number_format="0.0%", border=all_border())
            elif is_ong_sub:
                set_cell(ws, row_num, total_aso_amt,
                         aso_cases / tot_prog_aso if tot_prog_aso else 0.0,
                         bold=True, align=RIGHT_ALGN, number_format="0.0%", border=all_border())
            else:
                set_cell(ws, row_num, total_aso_amt, border=all_border())

            set_cell(ws, row_num, total_ins_vol, ins_cases, bold=True,
                     align=RIGHT_ALGN, number_format=NUM_INT, border=all_border())
            if is_sla_sub:
                set_cell(ws, row_num, total_ins_amt,
                         ins_cases / tot_comp_ins if tot_comp_ins else 0.0,
                         bold=True, align=RIGHT_ALGN, number_format="0.0%", border=all_border())
            elif is_ong_sub:
                set_cell(ws, row_num, total_ins_amt,
                         ins_cases / tot_prog_ins if tot_prog_ins else 0.0,
                         bold=True, align=RIGHT_ALGN, number_format="0.0%", border=all_border())
            else:
                set_cell(ws, row_num, total_ins_amt, border=all_border())

    # ── Section separator borders on label column ─────────────────────────────
    for row in [R_CASES_HDR, R_AMT_HDR, R_SLA_HDR, R_SLA_COMP,
                R_SLA_PENDING, R_SLA_REJECT, R_SLA_INPROG, R_SLA_DATE]:
        ws.cell(row=row, column=LABEL_COL).border = thin_border(top=True)

    # ── Benefit breakdown: ASO (Vol.) then Insured (Amount) ──────────────────
    next_row = LAST_ROW + 2

    next_row = build_benefit_section(
        ws,
        label="ASO", is_aso_key="ASO",
        sorted_periods=sorted_periods,
        benefit_metrics=benefit_metrics, btotals=btotals,
        start_row=next_row,
        aso_vol_fn=aso_vol_col, aso_amt_fn=aso_amt_col,
        ins_vol_fn=ins_vol_col, ins_amt_fn=ins_amt_col,
        total_aso_vol=total_aso_vol, total_aso_amt=total_aso_amt,
        total_ins_vol=total_ins_vol, total_ins_amt=total_ins_amt,
        last_col=last_col,
        static_groups=ASO_BENEFIT_GROUPS,
    )

    next_row += 1   # blank row between blocks

    next_row = build_benefit_section(
        ws,
        label="Insured", is_aso_key="INSURED",
        sorted_periods=sorted_periods,
        benefit_metrics=benefit_metrics, btotals=btotals,
        start_row=next_row,
        aso_vol_fn=aso_vol_col, aso_amt_fn=aso_amt_col,
        ins_vol_fn=ins_vol_col, ins_amt_fn=ins_amt_col,
        total_aso_vol=total_aso_vol, total_aso_amt=total_aso_amt,
        total_ins_vol=total_ins_vol, total_ins_amt=total_ins_amt,
        last_col=last_col,
    )

    next_row += 1   # blank row between blocks

    build_benefit_section(
        ws,
        label="Combined (ASO + Insured)", is_aso_key="COMBINED",
        sorted_periods=sorted_periods,
        benefit_metrics=benefit_metrics, btotals=btotals,
        start_row=next_row,
        aso_vol_fn=aso_vol_col, aso_amt_fn=aso_amt_col,
        ins_vol_fn=ins_vol_col, ins_amt_fn=ins_amt_col,
        total_aso_vol=total_aso_vol, total_aso_amt=total_aso_amt,
        total_ins_vol=total_ins_vol, total_ins_amt=total_ins_amt,
        last_col=last_col,
    )

    # ── Freeze panes ─────────────────────────────────────────────────────────
    ws.freeze_panes = ws.cell(row=R_DATE, column=DATA_START)

    wb.save(str(output_file))
    print(f"  [OK] Filled {filled} data cells across {n_months} month(s)  (+TOTAL column)")


# ─── Drive upload ─────────────────────────────────────────────────────────────

def upload_output(file_path: Path, month_str: str):
    try:
        from google.oauth2 import service_account
        from googleapiclient.discovery import build
        from googleapiclient.http import MediaFileUpload
    except ImportError:
        print("  [SKIP] google-api-python-client not installed.")
        return

    load_dotenv(ENV_FILE)
    sa_env  = os.getenv("GOOGLE_SERVICE_ACCOUNT_FILE", "service_account.json")
    sa_path = Path(sa_env) if Path(sa_env).is_absolute() else SCRIPT_DIR / sa_env

    if not sa_path.exists():
        print(f"  [SKIP] Drive upload skipped: {sa_path} not found.")
        return

    GDRIVE_FOLDER_ID = "0AJkrjyYGVs8IUk9PVA"
    SCOPES           = ["https://www.googleapis.com/auth/drive"]

    creds   = service_account.Credentials.from_service_account_file(
        str(sa_path), scopes=SCOPES
    )
    service = build("drive", "v3", credentials=creds)

    q   = (f"name='{month_str}' and '{GDRIVE_FOLDER_ID}' in parents "
           f"and mimeType='application/vnd.google-apps.folder' and trashed=false")
    res = service.files().list(q=q, fields="files(id)",
                               includeItemsFromAllDrives=True,
                               supportsAllDrives=True).execute()
    files = res.get("files", [])
    if files:
        folder_id = files[0]["id"]
    else:
        meta      = {"name": month_str,
                     "mimeType": "application/vnd.google-apps.folder",
                     "parents": [GDRIVE_FOLDER_ID]}
        folder_id = service.files().create(
            body=meta, fields="id", supportsAllDrives=True
        ).execute()["id"]

    filename = file_path.name
    q2       = f"name='{filename}' and '{folder_id}' in parents and trashed=false"
    existing = service.files().list(
        q=q2, fields="files(id)",
        includeItemsFromAllDrives=True, supportsAllDrives=True
    ).execute().get("files", [])

    mime  = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    media = MediaFileUpload(str(file_path), mimetype=mime, resumable=True)

    if existing:
        service.files().update(
            fileId=existing[0]["id"], media_body=media, supportsAllDrives=True
        ).execute()
    else:
        meta2 = {"name": filename, "parents": [folder_id]}
        service.files().create(
            body=meta2, media_body=media, fields="id", supportsAllDrives=True
        ).execute()

    print(f"  [OK] Uploaded {filename} to Drive / {month_str} /")


# ─── Main ─────────────────────────────────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser(description="CLIENT Monthly Report Generator")
    parser.add_argument("--month",     default=None,
                        help="Month subfolder, e.g. 2026-04 (default: current month)")
    parser.add_argument("--no-upload", action="store_true",
                        help="Skip Google Drive upload")
    args = parser.parse_args()

    month_str = args.month or datetime.now().strftime("%Y-%m")

    print("=" * 55)
    print("  CLIENT Pivot Report Generator")
    print(f"  {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    print(f"  Month: {month_str}")
    print("=" * 55)

    # ── Locate source files ───────────────────────────────────────────────────
    month_dir = REPORTS_DIR / month_str
    if (month_dir / f"CLIENT_ASO_Claim_{month_str}.xlsx").exists():
        aso_file     = month_dir / f"CLIENT_ASO_Claim_{month_str}.xlsx"
        insured_file = month_dir / f"CLIENT_Insured_Claim_{month_str}.xlsx"
    elif (month_dir / "CLIENT_ASO_Claim.xlsx").exists():
        aso_file     = month_dir / "CLIENT_ASO_Claim.xlsx"
        insured_file = month_dir / "CLIENT_Insured_Claim.xlsx"
    elif (REPORTS_DIR / "CLIENT_ASO_Claim.xlsx").exists():
        aso_file     = REPORTS_DIR / "CLIENT_ASO_Claim.xlsx"
        insured_file = REPORTS_DIR / "CLIENT_Insured_Claim.xlsx"
    else:
        print(f"[ERROR] Source files not found for month {month_str}")
        print("        Run: python monthly_report.py --download --month <month>")
        sys.exit(1)

    print(f"\n[1/5] Loading source files...")
    print(f"  ASO     : {aso_file.name}")
    print(f"  Insured : {insured_file.name}")

    aso_df     = normalize_claim_id_column(pd.read_excel(aso_file))
    insured_df = normalize_claim_id_column(pd.read_excel(insured_file))
    print(f"  ASO rows    : {len(aso_df):,}")
    print(f"  Insured rows: {len(insured_df):,}")

    # ── Deduplicate ───────────────────────────────────────────────────────────
    print(f"\n[2/5] Deduplicating...")
    aso_ids = set(aso_df["claims_id"].dropna())
    dup_ids = aso_ids & set(insured_df["claims_id"].dropna())
    if dup_ids:
        insured_df = insured_df[~insured_df["claims_id"].isin(dup_ids)]
        print(f"  Removed {len(dup_ids)} duplicate claim(s) from Insured")
    else:
        print("  No duplicates found")

    # ── Union ─────────────────────────────────────────────────────────────────
    print(f"\n[3/5] Combining datasets...")
    df = pd.concat([aso_df, insured_df], ignore_index=True)
    df = rebuild_filter_date(df)
    df = apply_filter_date_policy(df)
    print(f"  Total rows: {len(df):,}")

    # ── Compute metrics ───────────────────────────────────────────────────────
    print(f"\n[4/5] Computing metrics...")
    metrics         = compute_metrics(df)
    periods         = sorted(metrics.keys())
    totals          = compute_totals(metrics)
    benefit_metrics = compute_benefit_metrics(df)
    btotals         = benefit_totals(benefit_metrics)
    print(f"  Periods found ({len(periods)}): {', '.join(periods)}")

    # ── Build report ──────────────────────────────────────────────────────────
    print(f"\n[5/5] Building report from scratch...")
    output_dir  = month_dir
    output_dir.mkdir(parents=True, exist_ok=True)
    output_file = output_dir / f"Monthly_Report_{month_str}.xlsx"

    build_report(periods, metrics, totals, benefit_metrics, btotals, month_str, output_file)

    size_kb = output_file.stat().st_size / 1024
    print(f"  Saved → {output_file.name}  ({size_kb:.1f} KB)")

    # ── Upload ────────────────────────────────────────────────────────────────
    if not args.no_upload:
        print(f"\n[+] Uploading to Google Drive...")
        upload_output(output_file, month_str)

    print(f"\n{'='*55}")
    print(f"  Done.  Output: {output_file}")
    print(f"{'='*55}")


if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        print("\n[INTERRUPTED]")
        sys.exit(0)
    except Exception as e:
        print(f"\n[FATAL] {e}")
        traceback.print_exc()
        sys.exit(1)
