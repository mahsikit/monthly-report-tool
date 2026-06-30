"""
CLIENT Monthly Report - Streamlit UI
===================================
Business user interface for generating the CLIENT Monthly Pivot Report.
Run with: streamlit run app.py
"""

import io
import os
import tempfile
from pathlib import Path

import pandas as pd
import streamlit as st

from monthly_pivot import (
    apply_filter_date_policy,
    benefit_totals,
    build_report,
    compute_benefit_metrics,
    compute_metrics,
    compute_totals,
    normalize_claim_id_column,
    rebuild_filter_date,
)

# ─── Page config ──────────────────────────────────────────────────────────────

st.set_page_config(
    page_title="CLIENT Report Generator",
    page_icon="📊",
    layout="centered",
)

st.title("📊 CLIENT Monthly Report Generator")
st.markdown("Upload the two source files and click **Generate**.")
st.sidebar.info("Use the **🔄 Reconcile** page in the sidebar to run the weekly claims reconciliation tool.")

with st.expander("ℹ️ Cara penggunaan & penjelasan output", expanded=False):
    st.markdown("""
### Apa fungsi halaman ini?
Halaman ini menggabungkan dua file klaim bulanan (ASO + Insured) menjadi satu **laporan pivot bulanan** dalam format Excel, sesuai format pelaporan CLIENT.

---

### File yang perlu di-upload

| File | Sumber | Keterangan |
|---|---|---|
| **ASO Claim** | Download dari Metabase / tim data | Data klaim plan ASO |
| **Insured Claim** | Download dari Metabase / tim data | Data klaim plan Insured (IP) |

Kedua file harus berformat `.xlsx` dan berisi kolom standar seperti `claims_id`, `policy_no`, `filter_date`, `is_aso`, `Approved`, `Incurred`, dll.

---

### Langkah penggunaan
1. Upload file **ASO Claim** dan **Insured Claim**.
2. Pilih **Policy No** yang ingin dimasukkan (default: semua policy terpilih).
3. Klik **Generate Report**.
4. Setelah selesai, unduh hasilnya melalui tombol download yang muncul.

---

### Output yang dihasilkan

#### 1. Summary Report (.xlsx)
File Excel berisi tabel pivot per periode (bulan), dipecah per policy dan benefit. Kolom yang dihasilkan antara lain:
- **Period** — bulan klaim (format YYYY-MM)
- **Policy No** — nomor polis
- **Incurred** — total nilai klaim yang diajukan
- **Approved** — total nilai klaim yang disetujui
- **Claim Count** — jumlah klaim
- **Member Count** — jumlah peserta unik yang mengajukan klaim
- Breakdown per benefit (Rawat Inap, Rawat Jalan, dll.)

#### 2. Raw Data (.csv)
Seluruh baris data gabungan (ASO + Insured) setelah filter policy, berguna untuk analisis lanjutan di Excel atau tools lain.

---

### Catatan penting
- Klaim duplikat (klaim ID yang ada di kedua file) otomatis dihapus dari file Insured — tidak dihitung dua kali.
- Laporan mendeteksi bulan secara otomatis dari kolom `filter_date`.
""")

st.divider()

# ─── File upload ──────────────────────────────────────────────────────────────

aso_file     = st.file_uploader("Upload ASO Claim file (.xlsx)", type=["xlsx"])
insured_file = st.file_uploader("Upload Insured Claim file (.xlsx)", type=["xlsx"])

# ─── Policy filter (appears once both files are uploaded) ─────────────────────

@st.cache_data(show_spinner="Reading policy numbers...")
def get_policy_nos(aso_bytes: bytes, insured_bytes: bytes) -> list:
    """Read only the policy_no column from both files — fast, cached per file."""
    aso_pols = pd.read_excel(
        io.BytesIO(aso_bytes), usecols=["policy_no"], engine="calamine"
    )["policy_no"].dropna().unique()
    ins_pols = pd.read_excel(
        io.BytesIO(insured_bytes), usecols=["policy_no"], engine="calamine"
    )["policy_no"].dropna().unique()
    return sorted(set(aso_pols) | set(ins_pols))


@st.cache_data(show_spinner="Loading files...")
def load_files(aso_bytes: bytes, insured_bytes: bytes):
    """Read full data from both files — cached per file so Generate re-runs are instant."""
    aso_df     = normalize_claim_id_column(pd.read_excel(io.BytesIO(aso_bytes),     engine="calamine"))
    insured_df = normalize_claim_id_column(pd.read_excel(io.BytesIO(insured_bytes), engine="calamine"))
    return aso_df, insured_df


# Static month range — no file scan needed
_ALL_PERIODS = [str(p) for p in pd.period_range("2024-03", "2027-12", freq="M")]
_PREV_MONTH  = str(pd.Period(pd.Timestamp.now(), "M") - 1)
_DEFAULT_IDX = _ALL_PERIODS.index(_PREV_MONTH) if _PREV_MONTH in _ALL_PERIODS else len(_ALL_PERIODS) - 1


selected_policies = []
cutoff_month = None
if aso_file and insured_file:
    policy_nos = get_policy_nos(aso_file.getvalue(), insured_file.getvalue())
    selected_policies = st.multiselect(
        "Filter by Policy No (leave empty to include all)",
        options=policy_nos,
        default=policy_nos,
    )

    cutoff_month = st.selectbox(
        "Report as of month (data cut-off — includes all months up to and including this)",
        options=_ALL_PERIODS,
        index=_DEFAULT_IDX,
        format_func=lambda p: pd.Period(p, "M").strftime("%b %Y"),
    )

st.divider()

# ─── Generate ─────────────────────────────────────────────────────────────────

if st.button("Generate Report", type="primary", use_container_width=True):
    if not aso_file:
        st.error("Please upload the ASO Claim file.")
    elif not insured_file:
        st.error("Please upload the Insured Claim file.")
    else:
        with st.spinner("Processing... this may take a moment."):
            try:
                # ── Load (cached — fast on re-runs) ───────────────────────────
                progress = st.progress(0, text="Loading files...")
                aso_df, insured_df = load_files(aso_file.getvalue(), insured_file.getvalue())
                progress.progress(20, text=f"Loaded {len(aso_df):,} ASO rows, {len(insured_df):,} Insured rows.")

                # ── Deduplicate ───────────────────────────────────────────────
                aso_ids = set(aso_df["claims_id"].dropna())
                dup_ids = aso_ids & set(insured_df["claims_id"].dropna())
                if dup_ids:
                    insured_df = insured_df[~insured_df["claims_id"].isin(dup_ids)]
                progress.progress(35, text=f"Deduplicated ({len(dup_ids)} duplicates removed).")

                # ── Union ─────────────────────────────────────────────────────
                df = pd.concat([aso_df, insured_df], ignore_index=True)
                df = rebuild_filter_date(df)
                df = apply_filter_date_policy(df)

                # ── Policy filter ─────────────────────────────────────────────
                if selected_policies:
                    df = df[df["policy_no"].isin(selected_policies)]

                # ── Month cut-off (report as of selected month) ───────────────
                if cutoff_month:
                    df_periods = pd.to_datetime(df["filter_date"], errors="coerce").dt.to_period("M").astype(str)
                    df = df[df_periods <= cutoff_month]
                month_str = cutoff_month or str(
                    pd.to_datetime(df["filter_date"], errors="coerce").dt.to_period("M").dropna().max()
                )
                progress.progress(50, text=f"Combined: {len(df):,} rows ({len(selected_policies)} policy/ies), as of {month_str}.")

                # ── Compute ───────────────────────────────────────────────────
                progress.progress(60, text="Computing metrics...")
                metrics         = compute_metrics(df)
                periods         = sorted(metrics.keys())
                totals          = compute_totals(metrics)
                benefit_metrics = compute_benefit_metrics(df)
                btotals         = benefit_totals(benefit_metrics)
                progress.progress(80, text=f"Found {len(periods)} period(s).")

                # ── Build summary report ──────────────────────────────────────
                progress.progress(90, text="Building Excel report...")
                with tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False) as tmp:
                    output_path = Path(tmp.name)
                build_report(
                    periods, metrics, totals,
                    benefit_metrics, btotals,
                    month_str, output_path,
                )
                with open(output_path, "rb") as f:
                    report_bytes = f.read()

                # ── Build raw data file (CSV — much faster than xlsx for large data)
                raw_bytes = df.to_csv(index=False).encode("utf-8-sig")

                progress.progress(100, text="Done!")

                # ── Display summary — computed directly from df ───────────────
                is_aso_flag = df["is_aso"].astype(str).str.strip().str.upper() == "ASO"
                st.session_state["summary"] = {
                    "aso_cases":  int(df.loc[is_aso_flag,  "claims_id"].nunique()),
                    "aso_amount": float(df.loc[is_aso_flag,  "Approved"].sum()),
                    "ins_cases":  int(df.loc[~is_aso_flag, "claims_id"].nunique()),
                    "ins_amount": float(df.loc[~is_aso_flag, "Approved"].sum()),
                }

                # ── Save to session state so downloads survive re-runs ─────────
                st.session_state["report_bytes"] = report_bytes
                st.session_state["raw_bytes"]    = raw_bytes
                st.session_state["output_name"]  = f"Monthly_Report_{month_str}.xlsx"
                st.session_state["raw_name"]     = f"Monthly_Raw_Data_{month_str}.csv"
                st.session_state["periods"]      = periods

            except Exception as e:
                st.error(f"Error: {e}")
                st.exception(e)

# ─── Download buttons + summary (shown after generation, survive re-runs) ────

if "report_bytes" in st.session_state:
    st.success(f"Report ready: **{st.session_state['output_name']}**")
    st.info(f"Periods included: {', '.join(st.session_state['periods'])}")
    st.divider()

    # ── Totals summary ────────────────────────────────────────────────────────
    if "summary" in st.session_state:
        s = st.session_state["summary"]
        st.subheader("Summary")
        st.table(pd.DataFrame({
            "Plan":         ["ASO", "Insured"],
            "Total Cases":  [f"{s['aso_cases']:,}",  f"{s['ins_cases']:,}"],
            "Total Amount": [f"Rp {s['aso_amount']:,.0f}", f"Rp {s['ins_amount']:,.0f}"],
        }).set_index("Plan"))
        st.divider()

    col1, col2 = st.columns(2)
    with col1:
        st.download_button(
            label="⬇️ Download Summary Report",
            data=st.session_state["report_bytes"],
            file_name=st.session_state["output_name"],
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )
    with col2:
        st.download_button(
            label="⬇️ Download Raw Data",
            data=st.session_state["raw_bytes"],
            file_name=st.session_state["raw_name"],
            mime="text/csv",
            use_container_width=True,
        )
