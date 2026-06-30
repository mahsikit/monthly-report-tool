"""
Metabase Claims Reconciliation Script

Compares two weekly Metabase exports and categorises changes into:
  KURANG TAGIH       - Approved decreased (old - new < 0)
  LEBIH TAGIH        - Approved increased (old - new > 0)
  HANYA DI DATA LAMA - Claim in old only (dropped from new)
  HANYA DI DATA BARU - Claim in new only (brand new claim)
  PERUBAHAN KOLOM    - Same Approved, but other columns changed
  SAMA               - No changes at all

Usage:
    python reconcile.py --old week1.xlsx --new week2.xlsx
    python reconcile.py --old week1.xlsx --new week2.xlsx --out output.xlsx
    python reconcile.py --old week1.xlsx --new week2.xlsx --test
"""

import argparse
import re
import sys
import traceback
from datetime import datetime
from pathlib import Path

import numpy as np
import pandas as pd

# ── Constants ──────────────────────────────────────────────────────────────────

# Primary join/group key
GROUP_KEY_BASE = ['claims_id', 'sub_company_id']
OPTIONAL_KEY   = 'topup_number'   # included in key only if present in both files

# Numeric columns to sum when collapsing benefit lines → claim level
SUM_COLS = ['Approved', 'Incurred', 'Excess']

# Columns monitored for value changes (PERUBAHAN KOLOM)
WATCH_COLS = [
    'product_type',
    'coverage', 'provider', 'provider_id',
    'Claim_status', 'claim_status_system', 'Claim_type',
]

# Descriptive columns carried through to output for readability
DESC_COLS = [
    'corp_name', 'payor_code', 'coorporate_code',
    'member_id', 'nik', 'principale_name', 'patient_name',
    'admission_date', 'report',
    'policy_no', 'remarks',
    'topup_number', 'periode_topup',
]

STATUS_KURANG_TAGIH = 'KURANG TAGIH'
STATUS_LEBIH_TAGIH  = 'LEBIH TAGIH'
STATUS_HANYA_LAMA   = 'HANYA DI DATA LAMA'
STATUS_HANYA_BARU   = 'HANYA DI DATA BARU'
STATUS_PERUBAHAN    = 'PERUBAHAN KOLOM'
STATUS_SAMA         = 'SAMA'

ALL_STATUSES = [
    STATUS_KURANG_TAGIH,
    STATUS_LEBIH_TAGIH,
    STATUS_HANYA_LAMA,
    STATUS_HANYA_BARU,
    STATUS_PERUBAHAN,
    STATUS_SAMA,
]

# Excel row fill colours per status (hex, no #)
STATUS_FILL = {
    STATUS_KURANG_TAGIH: 'FFF2CC',  # soft yellow
    STATUS_LEBIH_TAGIH:  'FCE4D6',  # soft orange
    STATUS_HANYA_LAMA:   'FFDCE1',  # soft red
    STATUS_HANYA_BARU:   'E2EFDA',  # soft green
    STATUS_PERUBAHAN:    'DAE3F3',  # soft blue
    STATUS_SAMA:         'FFFFFF',  # white
}

HEADER_FILL_HEX = 'D9D9D9'

OUTPUT_DIR = Path(__file__).parent / 'reports' / 'reconciled'

# Indonesian month names used in ASO Report labels (e.g. "ASO 28 Februari - 06 Maret 2026")
_MONTH_ID = {
    'januari': 1, 'februari': 2, 'maret': 3, 'april': 4,
    'mei': 5, 'juni': 6, 'juli': 7, 'agustus': 8,
    'september': 9, 'oktober': 10, 'november': 11, 'desember': 12,
}


# ── Data loading ───────────────────────────────────────────────────────────────

def _detect_raw_sheet(filepath: Path) -> str:
    """
    Find the sheet containing claims raw data by looking for 'claims_id' in
    the header row. Falls back in priority order:
      1. Any sheet whose first row contains 'claims_id'
      2. 'Query result' (legacy fallback)
    """
    try:
        xl = pd.ExcelFile(filepath, engine='calamine')
        for sheet_name in xl.sheet_names:
            try:
                df_preview = xl.parse(sheet_name, nrows=0)
                if 'claims_id' in [str(c).strip() for c in df_preview.columns]:
                    return sheet_name
            except Exception:
                continue
    except Exception as e:
        print(f"  [WARN] Calamine failed to detect sheet: {e}")
    return 'Query result'  # fallback


def load_data(filepath: Path, label: str) -> pd.DataFrame:
    """
    Load claims raw data from an Excel file.
    Auto-detects the correct sheet by scanning for 'claims_id' in headers
    — works regardless of sheet name. Uses calamine for speed.
    """
    try:
        sheet_name = _detect_raw_sheet(filepath)
        df = pd.read_excel(
            filepath,
            sheet_name=sheet_name,
            engine='calamine',
            dtype={'claims_id': str, 'topup_number': str},
        )
        df.columns = df.columns.str.strip()
        print(f"  [OK] {label}: {len(df):,} rows × {len(df.columns)} cols from '{sheet_name}' in {filepath.name}")
        return df
    except FileNotFoundError:
        print(f"  [ERROR] File not found: {filepath}")
        sys.exit(1)
    except ValueError as e:
        print(f"  [ERROR] {e}")
        sys.exit(1)
    except Exception as e:
        print(f"  [ERROR] Failed to load {filepath.name}: {e}")
        sys.exit(1)


# ── Duplicate check ────────────────────────────────────────────────────────────

def check_duplicates(df: pd.DataFrame) -> pd.DataFrame:
    """
    Check uniqueness of claims_id + benefit_code per raw dataset.
    Returns DataFrame with columns: claims_id, benefit_code (if present), cek.
    """
    if 'benefit_code' in df.columns:
        key = ['claims_id', 'benefit_code']
    else:
        key = ['claims_id']

    counts = df.groupby(key).size().reset_index(name='_count')
    counts['cek'] = np.where(counts['_count'] == 1, 'Unik', 'DUPLIKAT')
    counts.drop(columns=['_count'], inplace=True)
    return counts


# ── Aggregation ────────────────────────────────────────────────────────────────

def build_group_key(df_old: pd.DataFrame, df_new: pd.DataFrame,
                    billed_mode: bool = False) -> list:
    """
    Build the group/join key.

    In billed mode, policy_no is appended so a policy migration (e.g. ...36 → ...73)
    is treated as HANYA DI DATA LAMA + HANYA DI DATA BARU rather than a silent match.
    topup_number is only included when present in BOTH files.
    """
    key = GROUP_KEY_BASE.copy()
    if billed_mode and 'policy_no' in df_old.columns and 'policy_no' in df_new.columns:
        key.append('policy_no')
    if OPTIONAL_KEY in df_old.columns and OPTIONAL_KEY in df_new.columns:
        key.append(OPTIONAL_KEY)
    return key


def aggregate(df: pd.DataFrame, group_key: list) -> pd.DataFrame:
    """
    Collapse benefit-line rows to claim level.
    SUM_COLS are summed; all other columns take the first value.
    """
    df = df.copy()

    # Force SUM_COLS to numeric — non-numeric values (dashes, blanks) become 0
    sum_cols = [c for c in SUM_COLS if c in df.columns]
    for c in sum_cols:
        df[c] = pd.to_numeric(df[c], errors='coerce').fillna(0)

    first_cols = [c for c in df.columns if c not in group_key and c not in sum_cols]

    agg_dict = {c: 'sum' for c in sum_cols}
    agg_dict.update({c: 'first' for c in first_cols})

    return df.groupby(group_key, as_index=False, dropna=False).agg(agg_dict)


# ── Claim-ID helpers ───────────────────────────────────────────────────────────

def claim_ids_for(rekon: pd.DataFrame, statuses) -> set:
    """Return the set of claims_id values whose status matches one or more statuses."""
    if isinstance(statuses, str):
        statuses = [statuses]
    return set(rekon.loc[rekon['status'].isin(statuses), 'claims_id'])


def raw_rows(source_raw: pd.DataFrame, ids: set) -> pd.DataFrame:
    """Filter a raw DataFrame to rows whose claims_id is in ids."""
    return source_raw[source_raw['claims_id'].isin(ids)].copy()


# ── Weekly fast-path helpers ───────────────────────────────────────────────────

def find_new_claims(old_raw: pd.DataFrame, new_raw: pd.DataFrame,
                    group_key: list) -> pd.DataFrame:
    """
    Return all raw rows from new_raw whose group_key tuple does not appear in old_raw.
    Preserves every benefit-line row for each new claim (not aggregated).
    """
    old_keys = old_raw[group_key].drop_duplicates()
    merged   = new_raw.merge(old_keys, on=group_key, how='left', indicator=True)
    mask     = merged['_merge'] == 'left_only'
    return new_raw[mask.values].copy()


def build_weekly_summary(new_claims_raw: pd.DataFrame, group_key: list) -> pd.DataFrame:
    """
    Build a tiny summary for the weekly fast-path.
    Columns: Keterangan, Nilai  (no Status column — different from the billed summary).
    """
    n_claims  = len(new_claims_raw[group_key].drop_duplicates())
    n_rows    = len(new_claims_raw)
    total_amt = pd.to_numeric(
        new_claims_raw.get('Approved', pd.Series(dtype=float)), errors='coerce'
    ).sum()
    return pd.DataFrame([
        {'Keterangan': 'Jumlah Klaim Baru',    'Nilai': n_claims},
        {'Keterangan': 'Jumlah Baris Raw',      'Nilai': n_rows},
        {'Keterangan': 'Total Approved (Baru)', 'Nilai': total_amt},
    ])


# ── Reconciliation ─────────────────────────────────────────────────────────────

def _changed_columns(row: pd.Series, watch: list) -> str:
    """Return comma-separated list of watch columns whose values differ."""
    changed = []
    for col in watch:
        old_val = row.get(f'{col}_old')
        new_val = row.get(f'{col}_new')
        if pd.isna(old_val) and pd.isna(new_val):
            continue
        if str(old_val).strip() != str(new_val).strip():
            changed.append(col)
    return ', '.join(changed)


def reconcile(old_agg: pd.DataFrame, new_agg: pd.DataFrame,
              group_key: list) -> pd.DataFrame:
    """
    Outer-merge old and new aggregated data on group_key.
    Assigns a status column and a changed_columns column to every row.
    Returns the merged DataFrame.
    """
    # Build slim frames: key + amounts + watch cols + desc cols
    def _slim(df: pd.DataFrame) -> pd.DataFrame:
        keep = list(group_key)
        for c in SUM_COLS + WATCH_COLS + DESC_COLS:
            if c in df.columns and c not in keep:
                keep.append(c)
        return df[keep].copy()

    merged = pd.merge(
        _slim(old_agg),
        _slim(new_agg),
        on=group_key,
        how='outer',
        suffixes=('_old', '_new'),
        indicator=True,
    )

    # ── Approved amounts ──────────────────────────────────────────────────────
    for col in ('Approved_old', 'Approved_new'):
        if col not in merged.columns:
            merged[col] = 0.0
    merged['Approved_old'] = merged['Approved_old'].fillna(0)
    merged['Approved_new'] = merged['Approved_new'].fillna(0)
    merged['selisih'] = merged['Approved_old'] - merged['Approved_new']

    # ── Status assignment ─────────────────────────────────────────────────────
    conditions = [
        merged['_merge'] == 'left_only',
        merged['_merge'] == 'right_only',
        (merged['_merge'] == 'both') & (merged['selisih'] < 0),
        (merged['_merge'] == 'both') & (merged['selisih'] > 0),
    ]
    choices = [STATUS_HANYA_LAMA, STATUS_HANYA_BARU, STATUS_KURANG_TAGIH, STATUS_LEBIH_TAGIH]
    # Default for 'both' + selisih == 0 → PERUBAHAN or SAMA (resolved below)
    merged['status'] = np.select(conditions, choices, default=STATUS_PERUBAHAN)

    # ── Column change detection (only for 'both' rows) ────────────────────────
    present_watch = [
        c for c in WATCH_COLS
        if f'{c}_old' in merged.columns and f'{c}_new' in merged.columns
    ]
    merged['changed_columns'] = ''
    both_mask = merged['_merge'] == 'both'

    if present_watch:
        merged.loc[both_mask, 'changed_columns'] = (
            merged.loc[both_mask]
            .apply(lambda row: _changed_columns(row, present_watch), axis=1)
        )

    # PERUBAHAN rows with no actual column change → SAMA
    no_diff = (merged['status'] == STATUS_PERUBAHAN) & (merged['changed_columns'] == '')
    merged.loc[no_diff, 'status'] = STATUS_SAMA

    # For KURANG/LEBIH TAGIH where columns also changed:
    # status stays as the amount category; changed_columns is still populated
    # (already handled above since changed_columns is computed for all 'both' rows)

    merged.drop(columns=['_merge'], inplace=True)
    return merged


# ── Merged sheet (provider_ChangeBill style) ──────────────────────────────────

def build_merged_sheet(rekon: pd.DataFrame, group_key: list) -> pd.DataFrame:
    """
    Reformat the reconciliation result into the provider_ChangeBill column layout:

    Claim Id.old | product_type.old | sub_comp.old | topup_number |
    Approved.old | Claim Id.new | product_type.new | sub_comp.new |
    Approved.new | Final Claim Id | Selisih Approve | Status | changed_columns
    """
    has_topup = OPTIONAL_KEY in group_key

    def _pick(r, *keys):
        """Return the first non-null, non-empty value from the given keys."""
        for k in keys:
            v = r.get(k)
            if v is not None and not (isinstance(v, float) and pd.isna(v)) and str(v).strip():
                return str(v).strip()
        return ''

    rows = []
    for _, r in rekon.iterrows():
        status = r['status']
        is_lama = status == STATUS_HANYA_LAMA   # only in old
        is_baru = status == STATUS_HANYA_BARU   # only in new

        claims_id      = r.get('claims_id', '')
        product_type   = r.get('product_type', '')
        sub_company_id = r.get('sub_company_id', '')

        # topup_number: from key column (no suffix) when in key; else fall back to _new/_old
        topup         = _pick(r, OPTIONAL_KEY, f'{OPTIONAL_KEY}_new', f'{OPTIONAL_KEY}_old')
        periode_topup = _pick(r, 'periode_topup_new', 'periode_topup_old', 'periode_topup')

        # policy_no: blank the side that doesn't hold the claim so migrations
        # show clearly (LAMA row → only policy_no.old; BARU row → only policy_no.new).
        policy_no_old = '' if is_baru else _pick(r, 'policy_no_old', 'policy_no')
        policy_no_new = '' if is_lama else _pick(r, 'policy_no_new', 'policy_no')

        row = {
            'Claim Id.old':      '' if is_baru else claims_id,
            'product_type.old':  '' if is_baru else product_type,
            'sub_comp.old':      '' if is_baru else sub_company_id,
            'topup_number':      topup,
            'periode_topup':     periode_topup,
            'Approved.old':      r.get('Approved_old', 0),
            'Claim Id.new':      '' if is_lama else claims_id,
            'product_type.new':  '' if is_lama else product_type,
            'sub_comp.new':      '' if is_lama else sub_company_id,
            'Approved.new':      r.get('Approved_new', 0),
            'Final Claim Id':    claims_id,
            'policy_no.old':     policy_no_old,
            'policy_no.new':     policy_no_new,
            'Selisih Approve':   r.get('selisih', 0),
            'Status':            status,
            'changed_columns':   r.get('changed_columns', ''),
        }

        # Build detail_perubahan: one line per changed column showing old -> new
        is_perubahan = status == STATUS_PERUBAHAN
        if is_perubahan:
            lines = []
            for wc in WATCH_COLS:
                old_val = r.get(f'{wc}_old', '')
                new_val = r.get(f'{wc}_new', '')
                if pd.isna(old_val): old_val = ''
                if pd.isna(new_val): new_val = ''
                old_val = str(old_val).strip()
                new_val = str(new_val).strip()
                if old_val != new_val and (old_val or new_val):
                    lines.append(f'{wc} : {old_val} -> {new_val}')
            row['detail_perubahan'] = '\n'.join(lines)
        else:
            row['detail_perubahan'] = ''

        rows.append(row)

    df = pd.DataFrame(rows)

    # Drop detail_perubahan if entirely empty (no PERUBAHAN KOLOM rows)
    if 'detail_perubahan' in df.columns and df['detail_perubahan'].eq('').all():
        df.drop(columns=['detail_perubahan'], inplace=True)

    # Drop changed_columns if it's entirely empty (no PERUBAHAN KOLOM rows)
    if 'changed_columns' in df.columns and df['changed_columns'].eq('').all():
        df.drop(columns=['changed_columns'], inplace=True)

    return df


# ── Perubahan Kolom detail sheet ──────────────────────────────────────────────

def build_perubahan_sheet(rekon: pd.DataFrame, group_key: list) -> pd.DataFrame:
    """
    Build the PERUBAHAN KOLOM detail sheet.
    Shows key columns, policy_no, remarks, changed_columns, Approved (same in both),
    and old/new value pairs for every watched column that is present.
    """
    df = rekon[rekon['status'] == STATUS_PERUBAHAN].copy()
    if df.empty:
        return df

    cols = list(group_key)

    # Pull policy_no and remarks from _new (same value as _old for PERUBAHAN rows)
    for extra in ['policy_no', 'remarks']:
        for suffix in ['_new', '_old', '']:
            candidate = (extra + suffix) if suffix else extra
            if candidate in df.columns:
                df[extra] = df[candidate]
                cols.append(extra)
                break

    cols.append('changed_columns')

    for c in ['Approved_old', 'Approved_new', 'selisih']:
        if c in df.columns:
            cols.append(c)

    # Side-by-side old/new for each watch column
    for wc in WATCH_COLS:
        for c in [f'{wc}_old', f'{wc}_new']:
            if c in df.columns:
                cols.append(c)

    # Deduplicate preserving order, keep only existing columns
    seen, final_cols = set(), []
    for c in cols:
        if c not in seen and c in df.columns:
            seen.add(c)
            final_cols.append(c)

    return df[final_cols].reset_index(drop=True)


# ── Summary ────────────────────────────────────────────────────────────────────

def build_summary(rekon: pd.DataFrame) -> pd.DataFrame:
    rows = []
    for s in ALL_STATUSES:
        sub = rekon[rekon['status'] == s]
        rows.append({
            'Status':              s,
            'Jumlah Klaim':        len(sub),
            'Total Approved Lama': sub['Approved_old'].sum() if 'Approved_old' in sub else 0,
            'Total Approved Baru': sub['Approved_new'].sum() if 'Approved_new' in sub else 0,
            'Selisih':             sub['selisih'].sum()       if 'selisih'      in sub else 0,
        })
    rows.append({
        'Status':              'TOTAL',
        'Jumlah Klaim':        len(rekon),
        'Total Approved Lama': rekon['Approved_old'].sum() if 'Approved_old' in rekon else 0,
        'Total Approved Baru': rekon['Approved_new'].sum() if 'Approved_new' in rekon else 0,
        'Selisih':             rekon['selisih'].sum()       if 'selisih'      in rekon else 0,
    })
    return pd.DataFrame(rows)


# ── Frozen-bill helpers (billed mode only) ─────────────────────────────────────

def _norm_label(s: str) -> str:
    """Normalise a periode_topup label for case/whitespace-insensitive comparison."""
    return ' '.join(str(s).strip().split()).casefold()


def build_clean_combined(
    old_raw: pd.DataFrame,
    new_raw: pd.DataFrame,
    group_key: list,
    frozen_labels: list,
) -> pd.DataFrame:
    """
    Build the CLEAN_COMBINED sheet for billed mode — a complete, submission-ready
    snapshot of ALL claims, with frozen claims substituted by their OLD-file version
    and topup_number / periode_topup carried in from the OLD file.

    Background on data shape
    ------------------------
    topup_number and periode_topup live ONLY in the OLD manual file; the NEW
    Metabase export does not have these columns. Both are claim-level (one value
    per claims_id — verified against real data).

    Freeze logic
    ------------
    A claim is frozen when its OLD-file periode_topup label (case/whitespace
    normalised) matches any entry in frozen_labels.  The default label is
    "topup 1 - 25 (polis lama)".  Frozen rows are taken verbatim from old_raw
    (amounts/columns locked); non-frozen rows come from new_raw.

    Column layout
    -------------
    Front  : claims_id | product_type | sub_company_id | policy_no | Approved | Incurred | Excess
    Middle : all remaining raw columns
    Tail   : topup_number | periode_topup  (last two columns for readability)
    """
    has_tn = 'topup_number'  in old_raw.columns
    has_pt = 'periode_topup' in old_raw.columns

    # Build claim-level lookup from OLD (one row per claims_id)
    old_lvl = (old_raw
               .dropna(subset=['claims_id'])
               .drop_duplicates(subset=['claims_id'])
               .copy())
    old_lvl['_cid'] = old_lvl['claims_id'].astype(str)
    old_tn = old_lvl.set_index('_cid')['topup_number']  if has_tn else None
    old_pt = old_lvl.set_index('_cid')['periode_topup'] if has_pt else None

    # Determine frozen claims_ids from OLD file's periode_topup
    frozen_ids: set = set()
    if frozen_labels and has_pt:
        want = {_norm_label(l) for l in frozen_labels if str(l).strip()}
        norm = old_pt.map(_norm_label)
        frozen_ids = set(norm.index[norm.isin(want)])

    # Split new_raw: non-frozen rows use NEW version; frozen rows use OLD version
    new_cid   = new_raw['claims_id'].astype(str)
    clean_new = new_raw[~new_cid.isin(frozen_ids)].copy()
    clean_old = (raw_rows(old_raw, frozen_ids)
                 if frozen_ids
                 else pd.DataFrame(columns=old_raw.columns))

    result = pd.concat([clean_new, clean_old], ignore_index=True)

    # Carry topup_number / periode_topup from OLD onto EVERY result row.
    # This populates the columns for non-frozen rows (which came from NEW and thus
    # lack these columns), and is a no-op for frozen rows (already from OLD).
    cid = result['claims_id'].astype(str)
    if has_tn:
        result['topup_number']  = cid.map(old_tn)
    if has_pt:
        result['periode_topup'] = cid.map(old_pt)

    # Follow OLD file's column order; any NEW-only columns go at the far right.
    old_col_set = set(old_raw.columns)
    old_order   = [c for c in old_raw.columns  if c in result.columns]
    new_only    = [c for c in new_raw.columns  if c not in old_col_set and c in result.columns]
    return result[old_order + new_only]


# ── Billed template helpers ────────────────────────────────────────────────────

def parse_report_week(label: str):
    """
    Parse an ASO Report label into (start_date, end_date).

    Handles:
      - "ASO 28 Februari - 06 Maret 2026"  (two-month span)
      - "ASO 23 -29 Mei 2026"              (same-month span)

    Returns a (datetime, datetime) tuple or None on failure.
    """
    text = re.sub(r'^ASO\s+', '', str(label).strip(), flags=re.IGNORECASE)

    # Two-month: "28 Februari - 06 Maret 2026"
    m = re.match(
        r'(\d{1,2})\s+([A-Za-z]+)\s*[-–]\s*(\d{1,2})\s+([A-Za-z]+)\s+(\d{4})',
        text,
    )
    if m:
        d1, mn1, d2, mn2, yr = m.groups()
        mo1 = _MONTH_ID.get(mn1.lower())
        mo2 = _MONTH_ID.get(mn2.lower())
        if mo1 and mo2:
            try:
                return (datetime(int(yr), mo1, int(d1)),
                        datetime(int(yr), mo2, int(d2)))
            except ValueError:
                pass

    # Same-month: "23 -29 Mei 2026"
    m = re.match(
        r'(\d{1,2})\s*[-–]\s*(\d{1,2})\s+([A-Za-z]+)\s+(\d{4})',
        text,
    )
    if m:
        d1, d2, mon, yr = m.groups()
        mo = _MONTH_ID.get(mon.lower())
        if mo:
            try:
                return (datetime(int(yr), mo, int(d1)),
                        datetime(int(yr), mo, int(d2)))
            except ValueError:
                pass

    return None


def _safe_int(v):
    """Safely coerce a value to int; return original on failure."""
    try:
        return int(float(v))
    except (ValueError, TypeError):
        return v


def read_prev_laporan(filepath: Path) -> tuple:
    """
    Parse the summary_laporan_aso sheet from the previous summary report.

    The sheet layout (0-indexed rows):
      0: title row          ("LAPORAN ASO")
      1: policy row         ("new_polis", "1BD...")
      2: blank
      3: header row         (Topup | Periode | Nominal | Total Nominal | ...)
      4+: data rows

    For Topup rows that span 3 Periode sub-rows, only the first sub-row
    has a Topup value; subsequent ones carry the parent topup forward.

    Returns
    -------
    prev_frozen : dict  {(topup_int, periode_int): per_periode_nominal_float}
    billed_topups : set  topup ints present in the previous summary
    """
    try:
        df = pd.read_excel(
            filepath,
            sheet_name='summary_laporan_aso',
            engine='calamine',
            header=3,       # row 3 (0-indexed) is the column-header row
        )
        df.columns = [str(c).strip() for c in df.columns]
        df = df.dropna(how='all')

        prev_frozen: dict  = {}
        billed_topups: set = set()
        current_topup      = None

        for _, row in df.iterrows():
            tp  = row.get('Topup')
            per = row.get('Periode')
            nom = row.get('Nominal')

            if pd.notna(tp):
                try:
                    current_topup = int(float(tp))
                    billed_topups.add(current_topup)
                except (ValueError, TypeError):
                    pass

            if current_topup is not None and pd.notna(per) and pd.notna(nom):
                try:
                    prev_frozen[(current_topup, int(float(per)))] = float(nom)
                except (ValueError, TypeError):
                    pass

        return prev_frozen, billed_topups

    except Exception as e:
        print(f'  [WARN] Could not parse summary_laporan_aso: {e}')
        return {}, set()


def build_laporan_aso(
    old_raw: pd.DataFrame,
    new_raw: pd.DataFrame,
    rekon: pd.DataFrame,
    prev_frozen: dict,
    billed_topups: set,
) -> pd.DataFrame:
    """
    Build the summary_laporan_aso DataFrame for billed-template mode.

    Columns (matching the biz template):
      Topup | Periode | Nominal | Total Nominal | Provider Change Bill |
      Move Coverage | Diskon Op.Saturday | Rebate Op. Tunggal |
      Rebate Op. Melawai | Nominal (net) | Materai | Invoice

    Freeze logic
    ------------
    topup ∈ billed_topups → per-periode Nominal from prev_frozen (locked).
    topup ∉ billed_topups → per-periode Nominal computed fresh from HANYA DI
                             DATA BARU rows in new_raw, grouped by Report label.

    PCB / Move Coverage attribution
    --------------------------------
    Uses the bare 'topup_number' column in rekon (carried from OLD; NaN for
    brand-new claims). PCB = Σ selisih of KURANG/LEBIH TAGIH rows per topup.
    Move Coverage = Σ Approved_old of HANYA DI DATA LAMA rows per topup.
    Both are shown on the Periode-1 row only; other Periode rows show None.
    """
    # ── PCB: selisih of amount-changed claims per topup ───────────────────────
    pcb_by_topup: dict = {}
    change_mask = rekon['status'].isin([STATUS_KURANG_TAGIH, STATUS_LEBIH_TAGIH])
    for _, row in rekon[change_mask].iterrows():
        tn = row.get('topup_number')
        if pd.notna(tn):
            try:
                tn = int(float(tn))
                pcb_by_topup[tn] = pcb_by_topup.get(tn, 0.0) + float(
                    row.get('selisih', 0) or 0
                )
            except (ValueError, TypeError):
                pass

    # ── Move Coverage: Approved_old of HANYA DI DATA LAMA per topup ──────────
    move_by_topup: dict = {}
    lama_mask = rekon['status'] == STATUS_HANYA_LAMA
    for _, row in rekon[lama_mask].iterrows():
        tn = row.get('topup_number')
        if pd.notna(tn):
            try:
                tn  = int(float(tn))
                amt = float(row.get('Approved_old', 0) or 0)
                move_by_topup[tn] = move_by_topup.get(tn, 0.0) + amt
            except (ValueError, TypeError):
                pass

    # ── New topup: Nominal per Report week from HANYA DI DATA BARU ───────────
    new_topup_num      = (max(billed_topups) + 1) if billed_topups else 1
    baru_ids           = claim_ids_for(rekon, STATUS_HANYA_BARU)
    baru_raw           = raw_rows(new_raw, baru_ids).copy()
    new_period_nominals: dict = {}  # {(new_topup_num, periode_int): nominal}

    if not baru_raw.empty and 'Report' in baru_raw.columns:
        baru_raw['Approved'] = pd.to_numeric(baru_raw['Approved'], errors='coerce').fillna(0)
        by_report = (baru_raw
                     .groupby('Report', sort=False)['Approved']
                     .sum()
                     .reset_index())
        by_report['_sort'] = by_report['Report'].map(
            lambda r: (parse_report_week(r) or (datetime.max,))[0]
        )
        by_report = by_report.sort_values('_sort').reset_index(drop=True)
        for i, row in by_report.iterrows():
            new_period_nominals[(new_topup_num, i + 1)] = float(row['Approved'])

    # ── Merge all (topup, periode) pairs and build rows ───────────────────────
    all_keys = sorted(set(prev_frozen.keys()) | set(new_period_nominals.keys()))
    if not all_keys:
        return pd.DataFrame()

    rows       = []
    seen_topup: set = set()

    for tp, per in all_keys:
        nominal   = prev_frozen.get((tp, per), new_period_nominals.get((tp, per), 0.0))
        first_row = tp not in seen_topup
        seen_topup.add(tp)

        if first_row:
            all_pers  = [p for (t, p) in all_keys if t == tp]
            total_nom = sum(
                prev_frozen.get((tp, p), new_period_nominals.get((tp, p), 0.0))
                for p in all_pers
            )
            pcb  = pcb_by_topup.get(tp, 0.0)
            move = move_by_topup.get(tp, 0.0)
            net  = total_nom - pcb - move
            mat  = 20_000.0
            inv  = net + mat
        else:
            total_nom = pcb = move = net = mat = inv = None

        rows.append({
            'Topup':                tp if first_row else None,
            'Periode':              per,
            'Nominal':              nominal,
            'Total Nominal':        total_nom,
            'Provider Change Bill': pcb,
            'Move Coverage':        move,
            'Diskon Op.Saturday':   None,
            'Rebate Op. Tunggal':   None,
            'Rebate Op. Melawai':   None,
            'Nominal (net)':        net,
            'Materai':              mat,
            'Invoice':              inv,
        })

    return pd.DataFrame(rows)


def build_kredit_debet(
    old_raw: pd.DataFrame,
    new_raw: pd.DataFrame,
    rekon: pd.DataFrame,
    billed_topups: set,
) -> pd.DataFrame:
    """
    Build the Kredit - Debet ASO ledger as a flat table for billed-template mode.

    Columns: Topup | Periode | Report | Sub Company | Pemakaian Klaim (Kredit)

    Frozen topups: amounts grouped from old_raw by (topup_number, Report, sub_company_id).
    New topup:     amounts grouped from HANYA DI DATA BARU in new_raw by (Report, sub_company_id).
    """
    rows_list = []

    # ── Frozen topups from old_raw ─────────────────────────────────────────────
    if 'topup_number' in old_raw.columns and 'Report' in old_raw.columns:
        old_c = old_raw.copy()
        old_c['Approved'] = pd.to_numeric(old_c['Approved'], errors='coerce').fillna(0)
        grp = (old_c
               .groupby(['topup_number', 'Report', 'sub_company_id'], sort=False)['Approved']
               .sum()
               .reset_index())
        grp['_tn_int'] = pd.to_numeric(grp['topup_number'], errors='coerce')
        grp['_sort']   = grp['Report'].map(
            lambda r: (parse_report_week(r) or (datetime.max,))[0]
        )
        grp = grp.sort_values(['_tn_int', '_sort', 'sub_company_id']).reset_index(drop=True)

        prev_tn = prev_rep = None
        periode = 0
        for _, row in grp.iterrows():
            tn  = row['topup_number']
            rep = row['Report']
            if tn != prev_tn:
                prev_tn = tn; prev_rep = rep; periode = 1
            elif rep != prev_rep:
                prev_rep = rep; periode += 1

            rows_list.append({
                'Topup':                    _safe_int(tn),
                'Periode':                  periode,
                'Report':                   rep,
                'Sub Company':              row['sub_company_id'],
                'Pemakaian Klaim (Kredit)': row['Approved'],
            })

    # ── New topup from HANYA DI DATA BARU in new_raw ──────────────────────────
    baru_ids = claim_ids_for(rekon, STATUS_HANYA_BARU)
    baru_raw = raw_rows(new_raw, baru_ids)
    if not baru_raw.empty and 'Report' in baru_raw.columns:
        baru_c = baru_raw.copy()
        baru_c['Approved'] = pd.to_numeric(baru_c['Approved'], errors='coerce').fillna(0)
        grp = (baru_c
               .groupby(['Report', 'sub_company_id'], sort=False)['Approved']
               .sum()
               .reset_index())
        grp['_sort'] = grp['Report'].map(
            lambda r: (parse_report_week(r) or (datetime.max,))[0]
        )
        grp = grp.sort_values(['_sort', 'sub_company_id']).reset_index(drop=True)

        new_topup_num = (max(billed_topups) + 1) if billed_topups else 1
        prev_rep = None
        periode  = 0
        for _, row in grp.iterrows():
            rep = row['Report']
            if rep != prev_rep:
                prev_rep = rep; periode += 1
            rows_list.append({
                'Topup':                    new_topup_num,
                'Periode':                  periode,
                'Report':                   rep,
                'Sub Company':              row['sub_company_id'],
                'Pemakaian Klaim (Kredit)': row['Approved'],
            })

    return pd.DataFrame(rows_list)


def build_move_coverage(old_raw: pd.DataFrame, rekon: pd.DataFrame) -> pd.DataFrame:
    """
    Build the move_coverage sheet — raw OLD rows for HANYA DI DATA LAMA claims
    with a 'reason' column.

    reason = 'policy migration'  when the same claims_id also appears as
                                 HANYA DI DATA BARU (moved to a different policy_no).
    reason = 'expired claim'     otherwise (removed from the new export entirely).
    """
    lama_ids = claim_ids_for(rekon, STATUS_HANYA_LAMA)
    baru_ids = claim_ids_for(rekon, STATUS_HANYA_BARU)
    migrated = lama_ids & baru_ids   # same claims_id in both = policy migration

    df = raw_rows(old_raw, lama_ids).copy()
    if df.empty:
        return df

    df['reason'] = df['claims_id'].map(
        lambda cid: 'policy migration' if cid in migrated else 'expired claim'
    )
    return df


# The periode_topup label that is considered frozen (already billed, polis lama).
# Rows with this label always come from old_raw regardless of reconcile status.
_FROZEN_PERIODE = "topup 1 - 25 (polis lama)"

def build_full_raw_with_status(
    old_raw: pd.DataFrame,
    new_raw: pd.DataFrame,
    rekon: pd.DataFrame,
) -> pd.DataFrame:
    """
    Full raw data with status column at far right for every claim.
    Freeze rule (hardcoded): topup_number 1-25 (polis lama) always use old_raw rows
    so amounts stay locked at the as-billed state. New topup and HANYA DI DATA BARU
    claims use new_raw.
    """
    STATUS_ORDER = {
        STATUS_HANYA_LAMA:   0,
        STATUS_HANYA_BARU:   1,
        STATUS_KURANG_TAGIH: 2,
        STATUS_LEBIH_TAGIH:  3,
        STATUS_PERUBAHAN:    4,
        STATUS_SAMA:         5,
    }
    status_map = dict(zip(rekon['claims_id'].astype(str), rekon['status']))
    lama_ids   = claim_ids_for(rekon, STATUS_HANYA_LAMA)

    # HANYA DI DATA LAMA — always from old_raw
    lama_df = raw_rows(old_raw, lama_ids).copy()
    if not lama_df.empty:
        lama_df['status'] = STATUS_HANYA_LAMA

    # Build periode_topup lookup from old_raw to decide freeze vs fresh
    topup_cols = [c for c in ('topup_number', 'periode_topup') if c in old_raw.columns]
    if 'periode_topup' in old_raw.columns:
        periode_lookup = (
            old_raw[['claims_id', 'periode_topup']]
            .drop_duplicates('claims_id')
            .set_index('claims_id')['periode_topup']
        )
    else:
        periode_lookup = pd.Series(dtype=object)

    non_lama_ids = set(rekon['claims_id'].astype(str)) - {str(i) for i in lama_ids}

    # Split non-LAMA claims: periode_topup = _FROZEN_PERIODE → old_raw; everything else → new_raw
    frozen_ids = set()
    fresh_ids  = set()
    for cid in non_lama_ids:
        periode = periode_lookup.get(cid)
        if pd.notna(periode) and str(periode).strip() == _FROZEN_PERIODE:
            frozen_ids.add(cid)
        else:
            fresh_ids.add(cid)

    # Frozen claims — rows locked from old_raw
    frozen_df = raw_rows(old_raw, frozen_ids).copy()
    if not frozen_df.empty:
        frozen_df['status'] = frozen_df['claims_id'].astype(str).map(status_map)

    # Fresh claims (new topup + HANYA DI DATA BARU) — rows from new_raw
    fresh_df = raw_rows(new_raw, fresh_ids).copy()
    if not fresh_df.empty:
        fresh_df['status'] = fresh_df['claims_id'].astype(str).map(status_map)
        # Backfill topup cols for claims that DO have an OLD row (new topup non-BARU)
        if topup_cols:
            lookup = (
                old_raw[['claims_id'] + topup_cols]
                .drop_duplicates('claims_id')
                .set_index('claims_id')
            )
            for col in topup_cols:
                fresh_df[col] = fresh_df['claims_id'].map(lookup[col])

    combined = pd.concat([lama_df, frozen_df, fresh_df], ignore_index=True)
    if combined.empty:
        return combined
    combined['_sort'] = combined['status'].map(STATUS_ORDER).fillna(6)
    combined = (combined.sort_values('_sort')
                        .drop(columns='_sort')
                        .reset_index(drop=True))

    # Mark HANYA DI DATA BARU rows: policy migration vs genuinely new claim.
    # A BARU claim is a migration when the same claims_id also appears as HANYA DI DATA LAMA.
    lama_str_ids = {str(i) for i in lama_ids}
    baru_mask = combined['status'] == STATUS_HANYA_BARU
    combined['reason'] = ''
    combined.loc[baru_mask &  combined['claims_id'].astype(str).isin(lama_str_ids), 'reason'] = 'policy migration'
    combined.loc[baru_mask & ~combined['claims_id'].astype(str).isin(lama_str_ids), 'reason'] = 'new claim'

    # Column order: all data columns, then status, then reason
    base_cols = [c for c in combined.columns if c not in ('status', 'reason')]
    return combined[base_cols + ['status', 'reason']]


def build_provider_change_bill(rekon: pd.DataFrame) -> pd.DataFrame:
    """
    Build the providerChangeBill sheet — KURANG/LEBIH TAGIH claims in the
    biz-template column layout, with Status = 'PROVIDER CHANGE BILL'.

    Columns match the template exactly:
      policy_no.old | Claim Id.old | product_type.old | sub_comp.old | Approved.old |
      policy_no.new | Claim Id.new | product_type.new | sub_comp.new | Approved.new |
      Final Claim Id | Selisih | Status
    """
    def _pick(r, *keys):
        for k in keys:
            v = r.get(k)
            if v is not None and not (isinstance(v, float) and pd.isna(v)) and str(v).strip():
                return str(v).strip()
        return ''

    mask = rekon['status'].isin([STATUS_KURANG_TAGIH, STATUS_LEBIH_TAGIH])
    sub  = rekon[mask]
    if sub.empty:
        return pd.DataFrame()

    rows = []
    for _, r in sub.iterrows():
        cid    = r.get('claims_id', '')
        pt     = r.get('product_type', '')
        sub_co = r.get('sub_company_id', '')
        pol_old = _pick(r, 'policy_no_old', 'policy_no')
        pol_new = _pick(r, 'policy_no_new', 'policy_no')
        rows.append({
            'policy_no.old':    pol_old,
            'Claim Id.old':     cid,
            'product_type.old': pt,
            'sub_comp.old':     sub_co,
            'Approved.old':     r.get('Approved_old', 0),
            'policy_no.new':    pol_new,
            'Claim Id.new':     cid,
            'product_type.new': pt,
            'sub_comp.new':     sub_co,
            'Approved.new':     r.get('Approved_new', 0),
            'Final Claim Id':   cid,
            'Selisih':          r.get('selisih', 0),
            'Status':           'PROVIDER CHANGE BILL',
        })

    return pd.DataFrame(rows)


def build_raw_data_lengkap(
    old_raw: pd.DataFrame,
    new_raw: pd.DataFrame,
    rekon: pd.DataFrame,
) -> pd.DataFrame:
    """
    [LEGACY — kept for CLI use. The Streamlit billed flow no longer calls this.
    Use raw_rows(new_raw, claim_ids_for(rekon, STATUS_HANYA_BARU)) for the new
    topup's raw rows, and the dedicated 3-file billed flow for delta sheets.]

    Build raw_data_lengkap for billed-template mode.

    Content:
    - ALL rows from old_raw (every previously-billed claim = frozen verbatim)
    - Rows from new_raw for HANYA DI DATA BARU only (brand-new claims)
    - topup_number / periode_topup carried from OLD onto new-claim rows
      (brand-new claims not in OLD will have NaN for these columns).

    Column order: OLD file's column order; NEW-only columns at far right.
    """
    has_tn = 'topup_number'  in old_raw.columns
    has_pt = 'periode_topup' in old_raw.columns

    old_lvl = (old_raw
               .dropna(subset=['claims_id'])
               .drop_duplicates(subset=['claims_id'])
               .copy())
    old_lvl['_cid'] = old_lvl['claims_id'].astype(str)
    old_tn = old_lvl.set_index('_cid')['topup_number']  if has_tn else None
    old_pt = old_lvl.set_index('_cid')['periode_topup'] if has_pt else None

    baru_ids = claim_ids_for(rekon, STATUS_HANYA_BARU)
    baru_raw = raw_rows(new_raw, baru_ids).copy()

    result = pd.concat([old_raw, baru_raw], ignore_index=True)

    # Carry topup_number / periode_topup from OLD onto every row
    cid = result['claims_id'].astype(str)
    if has_tn:
        result['topup_number']  = cid.map(old_tn)
    if has_pt:
        result['periode_topup'] = cid.map(old_pt)

    old_col_set = set(old_raw.columns)
    old_order   = [c for c in old_raw.columns if c in result.columns]
    new_only    = [c for c in new_raw.columns if c not in old_col_set and c in result.columns]
    return result[old_order + new_only]


# ── Excel formatting ───────────────────────────────────────────────────────────

def write_excel(output_path: Path, sheets: dict):
    """Write all DataFrames to sheets in a single Excel workbook with formatting."""
    output_path.parent.mkdir(parents=True, exist_ok=True)

    with pd.ExcelWriter(output_path, engine='xlsxwriter') as writer:
        workbook = writer.book

        # Create shared formats
        header_format = workbook.add_format({
            'bold': True,
            'bg_color': '#' + HEADER_FILL_HEX,
            'align': 'center',
            'valign': 'vcenter',
            'text_wrap': True
        })
        
        status_formats = {}
        for status, color in STATUS_FILL.items():
            status_formats[status] = workbook.add_format({'bg_color': '#' + color})
            
        bold_format = workbook.add_format({'bold': True})

        # Sheets that need auto-width + per-row colour coding (small, analytical sheets only)
        STYLED_SHEETS = {
            'summary', 'Merged', 'perubahan_kolom',
            'summary_laporan_aso', 'Kredit - Debet ASO', 'providerChangeBill',
        }

        for name, df in sheets.items():
            df.to_excel(writer, sheet_name=name, index=False)
            worksheet = writer.sheets[name]
            is_summary = (name == 'summary')
            apply_row_style = name in STYLED_SHEETS

            # Header formatting
            for col_num, value in enumerate(df.columns.values):
                worksheet.write(0, col_num, value, header_format)

            worksheet.freeze_panes(1, 0)

            # Column widths — skip expensive calculation for large raw sheets
            if apply_row_style:
                # Small analytical sheet: compute actual widths
                for i, col in enumerate(df.columns):
                    max_len = df[col].astype(str).head(500).str.len().max()
                    max_len = max(max_len, len(str(col)))
                    worksheet.set_column(i, i, min(max_len + 4, 45))
            else:
                # Large raw data sheet: use fixed sensible widths, skip the loop
                worksheet.set_column(0, len(df.columns) - 1, 20)

            # Row colour-coding — ONLY on small analytical sheets, skip for raw data dumps
            if not apply_row_style:
                continue  # raw sheets: header + fixed widths only, no per-row loop

            if 'status' in df.columns:
                status_list = df['status'].tolist()
                for row_idx, status_val in enumerate(status_list):
                    if status_val in status_formats and status_val != STATUS_SAMA:
                        worksheet.set_row(row_idx + 1, cell_format=status_formats[status_val])
            elif is_summary and 'Status' in df.columns:
                status_list = df['Status'].tolist()
                for row_idx, status_val in enumerate(status_list):
                    if status_val in status_formats and status_val != STATUS_SAMA:
                        worksheet.set_row(row_idx + 1, cell_format=status_formats[status_val])
                    if status_val == 'TOTAL':
                        worksheet.set_row(row_idx + 1, cell_format=bold_format)

    print(f"  [OK] Saved → {output_path}")


# ── Main ───────────────────────────────────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser(description='Metabase Claims Reconciliation')
    parser.add_argument('--old',  required=True, help='Path to old/previous week Excel file')
    parser.add_argument('--new',  required=True, help='Path to new/current week Excel file')
    parser.add_argument('--out',  default=None,  help='Output file path (optional)')
    parser.add_argument('--test', action='store_true',
                        help='Print summary to terminal only, do not save file')
    # ── Billed mode flags ─────────────────────────────────────────────────────
    parser.add_argument('--billed', action='store_true',
                        help='Enable billed reconciliation mode (3-weekly). Adds policy_no to '
                             'the match key so policy migrations appear as remove+add, and '
                             'emits CLEAN_COMBINED instead of BERSIH with frozen-bill protection.')
    parser.add_argument('--freeze-labels', default='topup 1 - 25 (polis lama)',
                        help='Comma-separated periode_topup label(s) to freeze. Claims whose '
                             'OLD-file periode_topup matches a label are locked (OLD rows kept '
                             'in CLEAN_COMBINED). Default: "topup 1 - 25 (polis lama)".')
    args = parser.parse_args()

    old_path = Path(args.old)
    new_path  = Path(args.new)

    script_start = datetime.now()

    print('=' * 60)
    print('  Metabase Claims Reconciliation')
    print(f'  {script_start.strftime("%Y-%m-%d %H:%M:%S")}')
    if args.test:
        print('  Mode: TEST (no file saved)')
    print('=' * 60)

    # ── 1. Load ───────────────────────────────────────────────────────────────
    t0 = datetime.now()
    print('\n[1/5] Loading data...')
    old_raw = load_data(old_path, 'OLD')
    new_raw = load_data(new_path, 'NEW')
    print(f'  Time: {(datetime.now() - t0).total_seconds():.1f}s')

    # ── 2. Duplicate check ────────────────────────────────────────────────────
    t0 = datetime.now()
    print('\n[2/5] Checking duplicates...')
    dup_old = check_duplicates(old_raw)
    dup_new = check_duplicates(new_raw)
    n_dup_old = (dup_old['cek'] == 'DUPLIKAT').sum()
    n_dup_new = (dup_new['cek'] == 'DUPLIKAT').sum()
    print(f'  OLD: {n_dup_old:,} duplicate rows')
    print(f'  NEW: {n_dup_new:,} duplicate rows')
    if n_dup_old or n_dup_new:
        print('  [WARN] Duplicates found — check cekDuplikat sheets in output')
    print(f'  Time: {(datetime.now() - t0).total_seconds():.1f}s')

    # ── 3. Aggregate to claim level ───────────────────────────────────────────
    t0 = datetime.now()
    print('\n[3/5] Aggregating to claim level...')
    group_key = build_group_key(old_raw, new_raw, billed_mode=args.billed)
    print(f'  Group key: {group_key}')
    if args.billed:
        print(f'  Mode: BILLED (policy-migration-aware)')
        frozen_labels = [l.strip() for l in args.freeze_labels.split(',') if l.strip()]
        print(f'  Frozen labels: {frozen_labels or "(none)"}')
    else:
        frozen_labels = []

    old_agg = aggregate(old_raw, group_key)
    new_agg = aggregate(new_raw, group_key)
    print(f'  OLD: {len(old_raw):,} rows  →  {len(old_agg):,} claims')
    print(f'  NEW: {len(new_raw):,} rows  →  {len(new_agg):,} claims')
    print(f'  Time: {(datetime.now() - t0).total_seconds():.1f}s')

    # ── 4. Reconcile ──────────────────────────────────────────────────────────
    t0 = datetime.now()
    print('\n[4/5] Reconciling...')
    rekon   = reconcile(old_agg, new_agg, group_key)
    summary = build_summary(rekon)

    print(f'  {"Status":<25} {"Claims":>8}  {"Selisih":>18}')
    print(f'  {"-"*25} {"-"*8}  {"-"*18}')
    for _, row in summary.iterrows():
        if row['Status'] == 'TOTAL':
            print(f'  {"-"*25} {"-"*8}  {"-"*18}')
        print(f'  {row["Status"]:<25} {int(row["Jumlah Klaim"]):>8,}  {row["Selisih"]:>18,.0f}')
    print(f'  Time: {(datetime.now() - t0).total_seconds():.1f}s')

    if args.test:
        print('\n[TEST] No file saved. Remove --test to write output.')
        return

    # ── 5. Write output ───────────────────────────────────────────────────────
    print('\n[5/5] Writing output...')
    date_str = datetime.now().strftime('%Y-%m-%d')

    if args.out:
        output_path = Path(args.out)
    else:
        OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
        output_path = OUTPUT_DIR / f'rekon_{date_str}.xlsx'

    # Sheet 2: Merged — all changed claims in provider_ChangeBill format
    merged_sheet = build_merged_sheet(
        rekon[rekon['status'] != STATUS_SAMA], group_key
    )

    # Sheets 3 & 4: full raw rows for hanya lama / hanya baru
    lama_raw = raw_rows(old_raw, claim_ids_for(rekon, STATUS_HANYA_LAMA))
    baru_raw = raw_rows(new_raw, claim_ids_for(rekon, STATUS_HANYA_BARU))

    # Sheets 5 & 6: full raw rows for amount-changed claims (kurang + lebih tagih)
    change_ids          = claim_ids_for(rekon, [STATUS_KURANG_TAGIH, STATUS_LEBIH_TAGIH])
    provider_change_new = raw_rows(new_raw, change_ids)
    provider_change_old = raw_rows(old_raw, change_ids)

    # Sheet 7: PERUBAHAN KOLOM detail (with policy_no, remarks, old/new column pairs)
    perubahan_sheet = build_perubahan_sheet(rekon, group_key)

    if args.billed:
        # Sheet 8 (billed): CLEAN_COMBINED — freeze-aware; includes PERUBAHAN KOLOM;
        # frozen bills keep the OLD-file version.
        clean_sheet = build_clean_combined(
            old_raw, new_raw, group_key, frozen_labels,
        )
        sheets = {
            'summary':                   summary,
            'Merged':                    merged_sheet,
            'hanya_di_lama':             lama_raw,
            'hanya_di_baru':             baru_raw,
            'provider_change_bill_baru': provider_change_new,
            'provider_change_bill_lama': provider_change_old,
            'perubahan_kolom':           perubahan_sheet,
            'CLEAN_COMBINED':            clean_sheet,
        }
    else:
        # Sheet 8 (weekly): BERSIH — new-file rows for amount-changed + new claims only
        bersih_ids = claim_ids_for(rekon, [STATUS_KURANG_TAGIH, STATUS_LEBIH_TAGIH, STATUS_HANYA_BARU])
        bersih_raw = raw_rows(new_raw, bersih_ids)
        sheets = {
            'summary':                   summary,
            'Merged':                    merged_sheet,
            'hanya_di_lama':             lama_raw,
            'hanya_di_baru':             baru_raw,
            'provider_change_bill_baru': provider_change_new,
            'provider_change_bill_lama': provider_change_old,
            'perubahan_kolom':           perubahan_sheet,
            'BERSIH':                    bersih_raw,
        }

    # Drop empty sheets (except summary and Merged)
    sheets = {
        k: v for k, v in sheets.items()
        if k in ('summary', 'Merged') or len(v) > 0
    }

    t0 = datetime.now()
    write_excel(output_path, sheets)
    print(f'  Time: {(datetime.now() - t0).total_seconds():.1f}s')

    total_sec = (datetime.now() - script_start).total_seconds()
    print('\n' + '=' * 60)
    print(f'  Done.  Total time: {total_sec:.1f}s')
    print('=' * 60)


if __name__ == '__main__':
    try:
        main()
    except KeyboardInterrupt:
        print('\n[INTERRUPTED] Stopped by user.')
        sys.exit(0)
    except Exception as e:
        print(f'\n[FATAL] {e}')
        traceback.print_exc()
        sys.exit(1)
