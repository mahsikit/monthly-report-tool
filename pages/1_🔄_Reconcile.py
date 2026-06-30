"""
Metabase Claims Reconciliation - Streamlit page
================================================
Compares two weekly Metabase exports and produces a reconciliation report.
"""

import tempfile
import time
from datetime import datetime
from pathlib import Path

import pandas as pd
import streamlit as st

from reconcile import (
    STATUS_HANYA_BARU,
    STATUS_HANYA_LAMA,
    STATUS_KURANG_TAGIH,
    STATUS_LEBIH_TAGIH,
    STATUS_PERUBAHAN,
    STATUS_SAMA,
    aggregate,
    build_group_key,
    build_kredit_debet,
    build_laporan_aso,
    build_merged_sheet,
    build_move_coverage,
    build_perubahan_sheet,
    build_full_raw_with_status,
    build_provider_change_bill,
    build_summary,
    build_weekly_summary,
    check_duplicates,
    claim_ids_for,
    find_new_claims,
    load_data,
    raw_rows,
    read_prev_laporan,
)
from reconcile import reconcile as reconcile_func
from reconcile import write_excel, _FROZEN_PERIODE


@st.cache_data(show_spinner=False, max_entries=4)
def load_excel_cached(file_bytes: bytes, label: str) -> pd.DataFrame:
    """Load an Excel file from bytes, caching the result so re-runs on the same
    upload skip the ~194s read."""
    with tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False) as tmp:
        tmp.write(file_bytes)
        path = Path(tmp.name)
    return load_data(path, label)


@st.cache_data(show_spinner=False, max_entries=2)
def read_laporan_cached(file_bytes: bytes) -> tuple:
    """Parse summary_laporan_aso sheet from the previous summary report bytes.
    Cached so repeated Generate clicks on the same file skip the re-parse."""
    with tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False) as tmp:
        tmp.write(file_bytes)
        path = Path(tmp.name)
    return read_prev_laporan(path)

st.title("🔄 Metabase Claims Reconciliation Tool")
st.markdown("Bandingkan dua export data klaim Metabase dan identifikasi perubahan — klaim baru, tagihan berubah, atau perubahan kolom.")

with st.expander("📖 Panduan penggunaan — baca ini sebelum mulai", expanded=False):
    st.markdown("""
# Panduan Rekonsiliasi Klaim the telecom client

Tool ini punya **dua mode** yang berbeda tujuan dan cara pakainya.
Pilih mode yang sesuai siklus kerja Anda sebelum upload file.

---

## 🗓️ Mode 1 — Weekly BAU (default, setiap Jumat)

### Tujuan
Setiap Jumat, tim mengirimkan **klaim baru** ke the telecom client.
Tool ini mengidentifikasi klaim mana yang benar-benar baru (belum pernah dikirim minggu lalu),
lalu menghasilkan raw data-nya siap kirim.

### File yang diupload
| File | Isi |
|---|---|
| **OLD** | Export Metabase **minggu lalu** |
| **NEW** | Export Metabase **hari ini** |

### Cara kerja
Data klaim bersifat **kumulatif** — file minggu baru sudah berisi semua klaim lama + klaim baru.
Tool membandingkan `claims_id + sub_company_id` antara OLD dan NEW.
Klaim yang ada di NEW tapi **tidak** ada di OLD → **klaim baru**.

**Contoh:**
- File Minggu lalu: klaim A, B, C
- File Minggu ini: klaim A, B, C *(tetap ada)* + **D, E** *(baru)*
- Hasil `claim_baru`: hanya D dan E

### Output weekly
| Sheet | Isi |
|---|---|
| **summary** | Jumlah klaim baru, total baris raw, total Approved |
| **claim_baru** | Raw rows klaim baru — siap dikirim ke the telecom client |
| **Merged** *(opsional)* | Semua klaim dengan status perubahan — centang opsi di bawah |

### ⚠️ Catatan weekly mode
- Perpindahan policy (`policy_no` berubah) **tidak terdeteksi** di weekly mode — klaim tetap dianggap SAMA.
  Gunakan **Billed mode** untuk deteksi migrasi policy.
- Centang *"Sertakan sheet Merged"* untuk melihat perubahan amount/kolom, tapi prosesnya lebih lambat.

---

## 📋 Mode 2 — Billed Reconciliation (~setiap 3 minggu)

### Tujuan
Setiap ~3 minggu, provider mengirim tagihan resmi (billed).
Mode ini mendeteksi perubahan amount, perpindahan policy, dan klaim baru
untuk menyiapkan workbook rekonsiliasi lengkap.

### File yang diupload (3 file)
| # | File | Isi | Wajib? |
|---|---|---|---|
| ① | **Laporan summary sebelumnya** | File LAPORAN ASO yang sudah dikirim ke the telecom client — untuk membaca angka Nominal yang sudah final | Tidak (opsional, untuk freeze) |
| ② | **Raw history klaim** | File raw klaim lengkap, **disimpan saat tagihan terakhir dikirim** — harus punya kolom `topup_number` | **Ya** |
| ③ | **Export billed terbaru** | Export Metabase hari ini | **Ya** |

> 💡 **File ②** bukan data hari ini — melainkan snapshot data yang disimpan pada saat billing terakhir.
> Tanpa `topup_number` di file ②, deteksi PCB dan Move Coverage per topup tidak bisa berjalan.

### Cara kerja
Kunci pencocokan **ditambah `policy_no`**, sehingga klaim yang berpindah policy terdeteksi:
- **HANYA DI DATA LAMA** = klaim di policy lama yang hilang dari file baru
- **HANYA DI DATA BARU** = klaim yang sama muncul di policy baru

**Contoh migrasi policy di sheet Merged:**

| claims_id | policy_no.old | policy_no.new | Approved.old | Approved.new | Status |
|---|---|---|---|---|---|
| CLM-001 | 1FC...089 | *(kosong)* | 1.500.000 | — | HANYA DI DATA LAMA |
| CLM-001 | *(kosong)* | 1BD...036 | — | 1.500.000 | HANYA DI DATA BARU |

Dua baris untuk `claims_id` yang sama dengan `policy_no` berbeda = sinyal migrasi policy.

### Output billed

**Selalu ada:**
| Sheet | Isi |
|---|---|
| **Merged** | Semua klaim dengan status — OLD vs NEW berdampingan, `policy_no.old`/`policy_no.new` terpisah |
| **providerChangeBill** | Klaim KURANG/LEBIH TAGIH dalam format template the telecom client |

**Jika centang "Sertakan LAPORAN ASO":**
| Sheet | Isi |
|---|---|
| **summary_laporan_aso** | Tabel Topup × Periode — Nominal frozen/baru, PCB, Move Coverage, Invoice |
| **Kredit - Debet ASO** | Ledger flat per (Topup, Periode, Sub Company) |

**Jika centang "Sertakan sheet detail delta":**
| Sheet | Isi |
|---|---|
| **providerChangeBill_Lama** | Raw rows file ② untuk klaim yang amount-nya berubah (sebelum) |
| **providerChangeBill_Baru** | Raw rows file ③ untuk klaim yang amount-nya berubah (sesudah) |
| **move_coverage** | Raw rows klaim HANYA DI DATA LAMA + kolom `reason` (migrasi policy / expired) |
| **move_coverage_ids** | Daftar unik `claims_id` dari move_coverage — mudah dicopy untuk monitoring |
| **raw_data_topup_baru** | Raw rows klaim baru (HANYA DI DATA BARU) dari file ③ |
| **raw_data_semua** | **Semua klaim** dari kedua file digabung, kolom `status` di ujung kanan — untuk audit lengkap |
| **cekDuplikat** | Pengecekan duplikat di file ③ |

---

## 🔄 Arti status rekonsiliasi

| Status | Arti |
|---|---|
| ✅ **SAMA** | Tidak ada perubahan sama sekali |
| 🟠 **HANYA DI DATA LAMA** | Klaim ada di file lama, tidak ada di file baru (hilang / migrasi policy) |
| 🔵 **HANYA DI DATA BARU** | Klaim baru yang belum ada di file lama |
| 🔴 **KURANG TAGIH** | Approved di file baru **lebih kecil** dari file lama *(selisih = negatif)* |
| 🟡 **LEBIH TAGIH** | Approved di file baru **lebih besar** dari file lama *(selisih = positif)* |
| 🟣 **PERUBAHAN KOLOM** | Approved sama, tapi kolom lain berbeda (provider, product_type, status, dll.) |

---

## 💡 Tips

- **Generate kedua kali** dengan file yang sama? Loading Excel otomatis di-skip (ter-cache) — jauh lebih cepat.
- **Kunci pencocokan weekly:** `claims_id + sub_company_id` (+ `topup_number` jika ada di kedua file).
- **Kunci pencocokan billed:** kunci weekly + `policy_no`.
- **Sheet kosong** otomatis tidak disertakan dalam output Excel.
- **raw_data_semua** = `raw_data_topup_baru` + semua status lain dalam satu sheet. Filter kolom `status` di Excel untuk fokus ke kategori tertentu.
- **move_coverage_ids** berguna untuk copy-paste ke email/laporan: berisi daftar `claims_id` yang perlu dikonfirmasi ke provider.
""")

st.divider()

# ─── Mode selection (before uploaders so labels can adapt) ───────────────────

billed_mode = st.checkbox(
    "Billed reconciliation mode (rekonsiliasi tagihan ~3 mingguan)",
    value=False,
    help=(
        "**OFF (default) — Weekly mode:** upload 2 file (OLD minggu lalu + NEW hari ini). "
        "Output: klaim baru saja. Cepat.\n\n"
        "**ON — Billed mode:** upload 3 file (① summary lama opsional, ② raw history as-billed, ③ export baru). "
        "Output: workbook rekonsiliasi lengkap — Merged, providerChangeBill, move_coverage, raw_data_semua, dll. "
        "Kunci pencocokan ditambah policy_no sehingga migrasi policy terdeteksi."
    ),
)

st.divider()

# ─── File upload ──────────────────────────────────────────────────────────────

if billed_mode:
    # Billed mode: 3 separate uploads
    summary_file = st.file_uploader(
        "① Upload laporan summary sebelumnya — frozen nominal (.xlsx)",
        type=["xlsx", "xls"],
        key="upload_summary",
        help="File LAPORAN ASO yang sudah dikirim ke the telecom client sebelumnya. "
             "Harus punya sheet 'summary_laporan_aso'. "
             "Dipakai hanya untuk membaca angka Nominal yang sudah final (frozen).",
    )
    col1, col2 = st.columns(2)
    with col1:
        oldraw_file = st.file_uploader(
            "② Upload raw history klaim — versi terakhir ditagih (.xlsx)",
            type=["xlsx", "xls"],
            key="upload_oldraw",
            help="File raw klaim lengkap, disimpan pada saat tagihan terakhir dikirim ke the telecom client. "
                 "HARUS mengandung kolom 'topup_number' agar PCB dan Move Coverage bisa dideteksi per topup. "
                 "Jangan pakai data hari ini — pakai snapshot saat biling terakhir.",
        )
    with col2:
        new_file = st.file_uploader(
            "③ Upload export billed terbaru (.xlsx)",
            type=["xlsx", "xls"],
            key="upload_new",
            help="Export Metabase terbaru (hari ini). Ini adalah baseline rekonsiliasi NEW.",
        )
    old_file = None  # not used in billed mode
    st.caption(
        "💡 **Billed mode — 3 file:** "
        "① Laporan summary lama (untuk angka Nominal frozen). "
        "② Raw history klaim **saat biling terakhir** — harus punya kolom `topup_number` (BUKAN data hari ini). "
        "③ Export Metabase terbaru."
    )
else:
    # Weekly mode: 2 uploads
    summary_file = None
    oldraw_file  = None
    col1, col2 = st.columns(2)
    with col1:
        old_file = st.file_uploader(
            "Upload OLD week file (.xlsx)",
            type=["xlsx", "xls"],
            key="upload_old",
            help="Export Metabase dari minggu lalu. Dipakai sebagai baseline — klaim yang sudah ada di sini tidak akan masuk ke output claim_baru.",
        )
    with col2:
        new_file = st.file_uploader(
            "Upload NEW week file (.xlsx)",
            type=["xlsx", "xls"],
            key="upload_new",
            help="Export Metabase hari ini (kumulatif — berisi semua klaim lama + baru). Klaim yang ada di sini tapi tidak di OLD = klaim baru.",
        )

st.divider()

# ─── Mode-specific options ────────────────────────────────────────────────────

if billed_mode:
    include_laporan_summary = st.checkbox(
        "Sertakan LAPORAN ASO dan Kredit - Debet ASO",
        value=False,
        help=(
            "Menghasilkan 2 sheet tambahan:\n"
            "• summary_laporan_aso — tabel Topup × Periode dengan Nominal frozen/baru, PCB, Move Coverage, Materai, Invoice.\n"
            "• Kredit - Debet ASO — ledger flat per (Topup, Periode, Sub Company) untuk isi kolom Debet manual.\n\n"
            "Butuh file ① (laporan summary sebelumnya) agar Nominal topup lama bisa di-freeze. "
            "Jika ① tidak diupload, semua Nominal dihitung ulang dari file ②+③."
        ),
    )
    include_raw_sheets = st.checkbox(
        "Sertakan sheet detail delta",
        value=True,
        help=(
            "Menghasilkan sheet-sheet detail untuk audit dan konfirmasi ke provider:\n"
            "• providerChangeBill_Lama/Baru — raw rows sebelum & sesudah perubahan amount.\n"
            "• move_coverage — klaim HANYA DI DATA LAMA + alasan (migrasi policy / expired).\n"
            "• move_coverage_ids — daftar unik claims_id dari move_coverage (mudah dicopy).\n"
            "• raw_data_topup_baru — raw rows klaim baru di topup terbaru (new topup only).\n"
            "• raw_data_semua — SEMUA klaim digabung, kolom status di ujung kanan.\n"
            "  ⚠️ Klaim dengan periode_topup = 'topup 1 - 25 (polis lama)' diambil dari\n"
            "  file ② (data as-billed, amount terkunci). Topup baru diambil dari file ③.\n"
            "• cekDuplikat — pengecekan duplikat di file ③.\n\n"
            "Hapus centang untuk output ringkas: hanya providerChangeBill dan Merged."
        ),
    )
    if include_raw_sheets:
        st.info(
            "**raw_data_semua — aturan freeze:** "
            "Klaim dengan `periode_topup = 'topup 1 - 25 (polis lama)'` "
            "selalu menggunakan data dari **file ②** (versi as-billed, amount terkunci). "
            "Topup baru & klaim baru menggunakan data dari **file ③**.",
            icon="🔒",
        )
    include_merged = False
    frozen_labels  = []
else:
    # Weekly mode — only offer optional Merged
    include_merged = st.checkbox(
        "Sertakan sheet Merged (audit trail lengkap) — lebih lambat",
        value=False,
        help=(
            "OFF (default): output hanya sheet summary + claim_baru — cepat.\n\n"
            "ON: jalankan rekonsiliasi penuh dan tambahkan sheet Merged yang berisi "
            "semua klaim (SAMA, KURANG TAGIH, LEBIH TAGIH, PERUBAHAN KOLOM, HANYA DI DATA LAMA/BARU) "
            "dengan kolom Approved.old, Approved.new, Selisih, dan Status berdampingan.\n\n"
            "Berguna untuk melihat apakah ada perubahan amount di luar klaim baru."
        ),
    )
    include_raw_sheets = False
    frozen_labels      = []

st.divider()

# ─── Generate ─────────────────────────────────────────────────────────────────

if st.button("Generate Reconciliation Report", type="primary", use_container_width=True):
    # ── Validate file uploads per mode ────────────────────────────────────────
    _billed_missing = (
        (not oldraw_file and "Upload raw history klaim versi terakhir ditagih (② file kedua).")
        or (not new_file and "Upload export billed terbaru (③ file ketiga).")
    ) if billed_mode else None
    _weekly_missing = (
        (not old_file and "Please upload the OLD week file.")
        or (not new_file and "Please upload the NEW week file.")
    ) if not billed_mode else None
    _error_msg = _billed_missing or _weekly_missing

    if _error_msg:
        st.error(_error_msg)
    else:
        with st.spinner("Processing... this may take a moment."):
            try:
                timings = {}
                start_time = time.time()

                if not billed_mode:
                    # ══════════════════════════════════════════════════════════
                    # WEEKLY FAST-PATH — new claims only
                    # ══════════════════════════════════════════════════════════

                    # ── 1. Load (cached — same files = skips re-read) ─────────
                    t_prev = time.time()
                    progress = st.progress(10, text="Loading data (cached if same files)...")
                    old_raw = load_excel_cached(old_file.getvalue(), 'OLD')
                    new_raw = load_excel_cached(new_file.getvalue(), 'NEW')
                    t_now = time.time()
                    timings["Loading Excel Data (Calamine)"] = t_now - t_prev
                    t_prev = t_now

                    group_key  = build_group_key(old_raw, new_raw, billed_mode=False)
                    progress.progress(40, text="Finding new claims...")
                    claim_baru = find_new_claims(old_raw, new_raw, group_key)
                    summary    = build_weekly_summary(claim_baru, group_key)

                    t_now = time.time()
                    timings["Finding New Claims"] = t_now - t_prev
                    t_prev = t_now

                    sheets = {'summary': summary, 'claim_baru': claim_baru}

                    if include_merged:
                        progress.progress(60, text="Running full reconcile for Merged sheet...")
                        old_agg = aggregate(old_raw, group_key)
                        new_agg = aggregate(new_raw, group_key)
                        rekon   = reconcile_func(old_agg, new_agg, group_key)
                        sheets['Merged'] = build_merged_sheet(
                            rekon, group_key
                        )
                        t_now = time.time()
                        timings["Full Reconcile (Merged)"] = t_now - t_prev
                        t_prev = t_now

                else:
                    # ══════════════════════════════════════════════════════════
                    # BILLED MODE — LAPORAN ASO template workbook
                    # ══════════════════════════════════════════════════════════

                    # ── 1b. Load files (summary ① is optional) ───────────────
                    t_prev = time.time()
                    progress = st.progress(10, text="Loading files (cached if same files)...")
                    if summary_file:
                        prev_frozen, billed_topups = read_laporan_cached(summary_file.getvalue())
                        if not prev_frozen:
                            st.warning(
                                "Sheet 'summary_laporan_aso' tidak terbaca di file ①. "
                                "Semua topup akan dihitung ulang dari export baru (tidak ada freeze)."
                            )
                    else:
                        prev_frozen, billed_topups = {}, set()
                        st.info(
                            "File ① (laporan summary) tidak di-upload — tidak ada Nominal yang di-freeze. "
                            "Semua Nominal dihitung ulang dari file ② dan ③. "
                            "Cocok untuk run pertama kali."
                        )
                    t_now = time.time()
                    timings["Reading Summary (frozen nominals)"] = t_now - t_prev
                    t_prev = t_now

                    progress.progress(20, text="Loading raw history (file ②)...")
                    old_raw = load_excel_cached(oldraw_file.getvalue(), 'OLD')
                    t_now = time.time()
                    timings["Loading Old Raw History"] = t_now - t_prev
                    t_prev = t_now

                    progress.progress(30, text="Loading new export (file ③)...")
                    new_raw = load_excel_cached(new_file.getvalue(), 'NEW')
                    t_now = time.time()
                    timings["Loading New Export"] = t_now - t_prev
                    t_prev = t_now

                    # ── 2b. Duplicate check ───────────────────────────────────
                    progress.progress(35, text="Checking duplicates...")
                    dup_new   = check_duplicates(new_raw)
                    n_dup_new = (dup_new['cek'] == 'DUPLIKAT').sum()
                    if n_dup_new > 0:
                        st.warning(f"Duplikat ditemukan: {n_dup_new} di file NEW. Lihat sheet 'cekDuplikat' di output.")
                    t_now = time.time()
                    timings["Checking Duplicates"] = t_now - t_prev
                    t_prev = t_now

                    # ── 3b. Aggregate + reconcile ─────────────────────────────
                    progress.progress(40, text="Aggregating to claim level...")
                    group_key = build_group_key(old_raw, new_raw, billed_mode=True)
                    old_agg   = aggregate(old_raw, group_key)
                    new_agg   = aggregate(new_raw, group_key)
                    t_now = time.time()
                    timings["Aggregating to Claim Level"] = t_now - t_prev
                    t_prev = t_now

                    progress.progress(55, text="Reconciling data...")
                    rekon   = reconcile_func(old_agg, new_agg, group_key)
                    summary = build_summary(rekon)
                    t_now = time.time()
                    timings["Reconciling Data"] = t_now - t_prev
                    t_prev = t_now

                    # ── 4b. Build LAPORAN ASO summary sheets ──────────────────
                    progress.progress(65, text="Building LAPORAN ASO summary...")
                    laporan_df = build_laporan_aso(
                        old_raw, new_raw, rekon, prev_frozen, billed_topups
                    )
                    kredit_df  = build_kredit_debet(old_raw, new_raw, rekon, billed_topups)

                    # Filter rekon: exclude frozen periode_topup from PCB and move_coverage.
                    # Frozen claims (topup 1-25 polis lama) are already-billed — changes to
                    # them should not surface as new PCB or move coverage items.
                    _pt_col = 'periode_topup_old' if 'periode_topup_old' in rekon.columns else 'periode_topup'
                    if _pt_col in rekon.columns:
                        rekon_nonfrozen = rekon[rekon[_pt_col].fillna('') != _FROZEN_PERIODE]
                    else:
                        rekon_nonfrozen = rekon

                    pcb_df     = build_provider_change_bill(rekon_nonfrozen)
                    merged_df  = build_merged_sheet(rekon, group_key)

                    sheets = {'providerChangeBill': pcb_df, 'Merged': merged_df}
                    if include_laporan_summary:
                        sheets['summary_laporan_aso'] = laporan_df
                        sheets['Kredit - Debet ASO']  = kredit_df

                    # ── 5b. Delta detail sheets (optional) ───────────────────
                    if include_raw_sheets:
                        progress.progress(72, text="Generating delta detail sheets...")
                        change_ids     = claim_ids_for(rekon_nonfrozen, [STATUS_KURANG_TAGIH, STATUS_LEBIH_TAGIH])
                        pcb_old_raw    = raw_rows(old_raw, change_ids)
                        pcb_new_raw    = raw_rows(new_raw, change_ids)
                        move_df        = build_move_coverage(old_raw, rekon_nonfrozen)
                        full_raw       = build_full_raw_with_status(old_raw, new_raw, rekon)

                        # raw_data_topup_baru: HANYA DI DATA BARU with reason column
                        _lama_str_ids  = {str(i) for i in claim_ids_for(rekon, STATUS_HANYA_LAMA)}
                        topup_baru_raw = raw_rows(new_raw, claim_ids_for(rekon, STATUS_HANYA_BARU)).copy()
                        if not topup_baru_raw.empty:
                            topup_baru_raw['reason'] = topup_baru_raw['claims_id'].astype(str).map(
                                lambda cid: 'policy migration' if cid in _lama_str_ids else 'new claim'
                            )

                        # Unique claim_id list for move_coverage monitoring
                        move_ids_df = (
                            move_df[['claims_id', 'policy_no', 'reason']]
                            .drop_duplicates('claims_id')
                            .sort_values('claims_id')
                            .reset_index(drop=True)
                        ) if not move_df.empty else pd.DataFrame(columns=['claims_id', 'policy_no', 'reason'])

                        sheets.update({
                            'providerChangeBill_Lama': pcb_old_raw,
                            'providerChangeBill_Baru': pcb_new_raw,
                            'move_coverage':           move_df,
                            'move_coverage_ids':       move_ids_df,
                            'raw_data_topup_baru':     topup_baru_raw,
                            'raw_data_semua':          full_raw,
                            'cekDuplikat':             dup_new,
                        })

                    t_now = time.time()
                    timings["Preparing Data Sheets"] = t_now - t_prev
                    t_prev = t_now

                # ── drop empty sheets (keep summary always) ───────────────────
                sheets = {
                    k: v for k, v in sheets.items()
                    if k == 'summary' or len(v) > 0
                }

                # ── Write output ──────────────────────────────────────────────
                progress.progress(85, text="Writing Excel output...")
                with tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False) as tmp_out:
                    output_path = Path(tmp_out.name)

                write_excel(output_path, sheets)

                with open(output_path, "rb") as f:
                    report_bytes = f.read()

                end_time = time.time()
                elapsed  = end_time - start_time
                timings["Writing Excel (xlsxwriter)"] = end_time - t_prev

                progress.progress(100, text=f"Done in {elapsed:.2f} seconds!")

                date_str   = datetime.now().strftime('%Y-%m-%d')
                out_prefix = "laporan_aso" if billed_mode else "rekon"
                st.session_state["rekon_report_bytes"] = report_bytes
                st.session_state["rekon_output_name"]  = f"{out_prefix}_{date_str}.xlsx"
                st.session_state["summary_df"]         = summary
                st.session_state["elapsed_time"]       = elapsed
                st.session_state["timings"]            = timings

            except Exception as e:
                st.error(f"Error: {e}")
                st.exception(e)


# ─── Results & Download ───────────────────────────────────────────────────────

if "rekon_report_bytes" in st.session_state:
    st.success(
        f"Reconciliation Report Ready: **{st.session_state['rekon_output_name']}** "
        f"(Generated in {st.session_state.get('elapsed_time', 0):.2f} seconds)"
    )

    st.subheader("Summary")
    st.dataframe(st.session_state["summary_df"], use_container_width=True, hide_index=True)

    with st.expander("⏱️ Performance Breakdown", expanded=True):
        timings = st.session_state["timings"]
        total   = st.session_state["elapsed_time"]
        slowest = max(timings, key=timings.get)

        st.caption(f"Total time: **{total:.2f}s** — Slowest step: 🐢 **{slowest}** ({timings[slowest]:.2f}s)")

        timing_df = pd.DataFrame(
            {"Step": list(timings.keys()), "Seconds": list(timings.values())}
        )
        st.bar_chart(timing_df.set_index("Step"), use_container_width=True)

        rows = []
        for step, duration in timings.items():
            pct   = (duration / total * 100) if total > 0 else 0
            label = "🐢 SLOWEST" if step == slowest else ""
            rows.append({"Step": step, "Time (s)": f"{duration:.2f}", "% of Total": f"{pct:.1f}%", "": label})
        st.dataframe(pd.DataFrame(rows), use_container_width=True, hide_index=True)

    st.download_button(
        label="⬇️ Download Reconciliation Report",
        data=st.session_state["rekon_report_bytes"],
        file_name=st.session_state["rekon_output_name"],
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
    )
