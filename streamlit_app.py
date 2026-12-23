import html
import io
import json
from urllib.parse import urlencode
import zipfile
from typing import Any

import pandas as pd
import requests
import streamlit as st
import streamlit.components.v1 as components
from bs4 import BeautifulSoup

st.set_page_config(
    page_title="AbsenFlow | Absensi & Potongan Gaji",
    page_icon="AF",
    layout="wide",
    initial_sidebar_state="collapsed",
)

BASE_URL = "https://teko-cak.surabaya.go.id/cetak_new/lap_per_pegawai2/"
ID_INSTANSI = "3.10.00.00.00"
REQUIRED_COLUMNS = ["Nama_Pegawai", "ID_Pegawai", "Tanggal_Akhir", "Bulan", "Tahun"]

SAMPLE_TEMPLATE_DATA = {
    "Nama_Pegawai": ["ACHMAD SHOLIKIN", "HERU WIJIANTO"],
    "ID_Pegawai": [
        "7f66455c-ee57-11ea-8acf-000c29766abb",
        "35951734-ece8-11ea-9cd7-000c29766abb",
    ],
    "Tanggal_Akhir": [31, 31],
    "Bulan": ["03", "03"],
    "Tahun": [2026, 2026],
}


def get_excel_engine() -> str:
    try:
        import xlsxwriter  # noqa: F401

        return "xlsxwriter"
    except ImportError:
        return "openpyxl"


def build_template_excel() -> bytes:
    df_template = pd.DataFrame(SAMPLE_TEMPLATE_DATA)
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine=get_excel_engine()) as writer:
        df_template.to_excel(writer, index=False, sheet_name="Data_Pegawai")
    return buffer.getvalue()


def normalize_employee_df(df_raw: pd.DataFrame) -> tuple[pd.DataFrame | None, str | None]:
    df = df_raw.copy()
    df.columns = [str(col).strip() for col in df.columns]
    missing = [col for col in REQUIRED_COLUMNS if col not in df.columns]
    if missing:
        return None, f"Kolom belum lengkap: {', '.join(missing)}."

    df = df[REQUIRED_COLUMNS].dropna(how="all").reset_index(drop=True)
    if df.empty:
        return None, "File Excel kosong. Isi minimal 1 baris pegawai."

    df["Nama_Pegawai"] = df["Nama_Pegawai"].astype(str).str.strip()
    df["ID_Pegawai"] = df["ID_Pegawai"].astype(str).str.strip()
    df["Tanggal_Akhir"] = (
        df["Tanggal_Akhir"].astype(str).str.replace(r"\.0$", "", regex=True).str.strip().str.zfill(2)
    )
    df["Bulan"] = (
        df["Bulan"].astype(str).str.replace(r"\.0$", "", regex=True).str.strip().str.zfill(2)
    )
    df["Tahun"] = (
        df["Tahun"].astype(str).str.replace(r"\.0$", "", regex=True).str.strip()
    )
    return df, None


def to_float_safe(value: str) -> float:
    cleaned = value.replace("-", "0").replace(",", ".").strip()
    try:
        return float(cleaned) if cleaned else 0.0
    except ValueError:
        return 0.0


def parse_attendance_html(html_text: str, nama: str, id_pegawai: str) -> list[dict[str, Any]]:
    soup = BeautifulSoup(html_text, "html.parser")
    table = soup.find("table", {"border": "1"})
    if not table:
        return []

    tbody = table.find("tbody")
    rows = tbody.find_all("tr") if tbody else table.find_all("tr")
    records: list[dict[str, Any]] = []

    for row in rows:
        cols = row.find_all("td")
        if len(cols) < 10:
            continue

        hari_val = cols[0].get_text(strip=True).upper()
        tgl_val = cols[1].get_text(strip=True).upper()

        if "TOTAL" in hari_val or "TOTAL" in tgl_val or not tgl_val or tgl_val == "-":
            continue
        if not any(char.isdigit() for char in tgl_val):
            continue

        masuk_val = cols[3].get_text(strip=True)
        jam_telat_val = cols[4].get_text(strip=True)
        mnt_telat_val = cols[5].get_text(strip=True)
        pulang_val = cols[6].get_text(strip=True)
        ket_val = cols[-1].get_text(strip=True).upper()
        tot_menit_telat = int((to_float_safe(jam_telat_val) * 60) + to_float_safe(mnt_telat_val))

        records.append(
            {
                "ID_Pegawai": id_pegawai,
                "Nama": nama,
                "Tanggal": tgl_val,
                "Hari": hari_val,
                "Masuk": masuk_val,
                "Pulang": pulang_val,
                "Ket": ket_val,
                "Telat_Menit": tot_menit_telat,
            }
        )
    return records


def compute_deductions(
    raw_by_id: dict[str, list[dict[str, Any]]],
    rules: dict[str, float],
) -> tuple[list[dict[str, Any]], dict[str, dict[str, Any]]]:
    daily_details: list[dict[str, Any]] = []
    employee_stats: dict[str, dict[str, Any]] = {}

    for id_peg, records in raw_by_id.items():
        hadir_cnt = 0
        mangkir_cnt = 0
        tdk_absen_cnt = 0
        telat_total_m = 0
        total_pct = 0.0

        for rec in records:
            hari = rec["Hari"]
            ket = rec["Ket"]
            masuk = rec["Masuk"]
            pulang = rec["Pulang"]
            tot_m = rec["Telat_Menit"]

            potongan = 0.0
            detail_parts: list[str] = []

            if ket == "M" and hari not in ["SABTU", "MINGGU"]:
                mangkir_cnt += 1
                potongan += rules["mangkir_pct"]
                detail_parts.append(f"Mangkir ({rules['mangkir_pct']:.2f}%)")
            elif ket in ["H", "", "NAN", "*"]:
                if ket == "H":
                    hadir_cnt += 1
                    if masuk in ["-", ""]:
                        tdk_absen_cnt += 1
                        potongan += rules["no_absen_pct"]
                        detail_parts.append(f"Tdk Absen Masuk ({rules['no_absen_pct']:.2f}%)")
                    if pulang in ["-", ""]:
                        tdk_absen_cnt += 1
                        potongan += rules["no_absen_pct"]
                        detail_parts.append(f"Tdk Absen Pulang ({rules['no_absen_pct']:.2f}%)")

                if tot_m > 0:
                    telat_total_m += tot_m
                    if 1 <= tot_m <= 15:
                        p = rules["telat_1_15_pct"]
                    elif 16 <= tot_m <= 60:
                        p = rules["telat_16_60_pct"]
                    elif 61 <= tot_m <= 120:
                        p = rules["telat_61_120_pct"]
                    else:
                        p = rules["telat_gt_120_pct"]
                    potongan += p
                    detail_parts.append(f"Telat {tot_m}m ({p:.2f}%)")

            total_pct += potongan
            if potongan > 0:
                daily_details.append(
                    {
                        "ID_Pegawai": id_peg,
                        "Nama": rec["Nama"],
                        "Tanggal": rec["Tanggal"],
                        "Hari": hari,
                        "Potongan (%)": round(potongan, 2),
                        "Alasan": " + ".join(detail_parts),
                    }
                )

        employee_stats[id_peg] = {
            "hadir": hadir_cnt,
            "mangkir": mangkir_cnt,
            "tdk_absen": tdk_absen_cnt,
            "telat_menit": telat_total_m,
            "total_potongan": round(total_pct, 2),
        }

    return daily_details, employee_stats


def build_recap_excel(
    df_queue: pd.DataFrame,
    employee_stats: dict[str, dict[str, Any]],
    daily_details: list[dict[str, Any]],
) -> bytes:
    summary_rows = []
    for _, row in df_queue.iterrows():
        pid = str(row["ID_Pegawai"])
        if pid not in employee_stats:
            continue
        stat = employee_stats[pid]
        summary_rows.append(
            {
                "Nama_Pegawai": row["Nama_Pegawai"],
                "ID_Pegawai": pid,
                "Periode": f"{row['Tanggal_Akhir']}-{row['Bulan']}-{row['Tahun']}",
                "Hadir": stat["hadir"],
                "Mangkir": stat["mangkir"],
                "Tdk_Absen": stat["tdk_absen"],
                "Total_Telat_Menit": stat["telat_menit"],
                "Potongan (%)": stat["total_potongan"],
            }
        )

    df_summary = pd.DataFrame(summary_rows)
    df_detail = (
        pd.DataFrame(daily_details)[["Nama", "Tanggal", "Hari", "Potongan (%)", "Alasan"]]
        if daily_details
        else pd.DataFrame(columns=["Nama", "Tanggal", "Hari", "Potongan (%)", "Alasan"])
    )

    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine=get_excel_engine()) as writer:
        df_summary.to_excel(writer, sheet_name="Summary", index=False)
        df_detail.to_excel(writer, sheet_name="Detail_Harian", index=False)
    return buf.getvalue()


def build_tekocak_url(row: pd.Series, file_type: str | None = None) -> str:
    params = {
        "tgl": str(row["Tanggal_Akhir"]),
        "bulan": str(row["Bulan"]).zfill(2),
        "tahun": str(row["Tahun"]),
        "id_instansi": ID_INSTANSI,
        "id_pegawai": str(row["ID_Pegawai"]),
    }
    if file_type:
        params["type"] = file_type
    return f"{BASE_URL}?{urlencode(params)}"


def init_state() -> None:
    defaults: dict[str, Any] = {
        "queue_df": None,
        "queue_source": None,
        "last_upload_sig": None,
        "upload_error": None,
        "selected_ids": set(),
        "download_results": [],
        "download_by_id": {},
        "zip_data": None,
        "zip_file_type": "pdf",
        "browser_batch": [],
        "browser_batch_type": "pdf",
        "browser_batch_nonce": 0,
        "raw_attendance": {},
        "row_status": {},
        "row_error": {},
        "last_run_errors": [],
        "uploader_nonce": 0,
    }
    for key, val in defaults.items():
        if key not in st.session_state:
            st.session_state[key] = val


def reset_workspace_data() -> None:
    st.session_state.queue_df = None
    st.session_state.queue_source = None
    st.session_state.last_upload_sig = None
    st.session_state.upload_error = None
    st.session_state.selected_ids = set()
    st.session_state.download_results = []
    st.session_state.download_by_id = {}
    st.session_state.zip_data = None
    st.session_state.browser_batch = []
    st.session_state.raw_attendance = {}
    st.session_state.row_status = {}
    st.session_state.row_error = {}
    st.session_state.last_run_errors = []
    st.session_state.uploader_nonce += 1


def load_queue_data(df: pd.DataFrame, source_label: str) -> None:
    st.session_state.queue_df = df
    st.session_state.queue_source = source_label
    st.session_state.upload_error = None
    st.session_state.selected_ids = set(df["ID_Pegawai"].astype(str).tolist())
    st.session_state.download_results = []
    st.session_state.download_by_id = {}
    st.session_state.zip_data = None
    st.session_state.browser_batch = []
    st.session_state.raw_attendance = {}
    st.session_state.row_status = {str(pid): "Menunggu" for pid in df["ID_Pegawai"]}
    st.session_state.row_error = {}
    st.session_state.last_run_errors = []


def inject_styles() -> None:
    st.markdown(
        '<link rel="preconnect" href="https://fonts.googleapis.com">'
        '<link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>'
        '<link href="https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@400;500;600;700&display=swap" rel="stylesheet">',
        unsafe_allow_html=True,
    )
    css = """<style>
:root {
    --af-canvas: #F4F7FC;
    --af-surface: #FFFFFF;
    --af-inset: #F8FAFD;
    --af-border: #DCE5F2;
    --af-border-input: #7B8FA6;
    --af-ink: #0F172A;
    --af-ink-secondary: #475569;
    --af-ink-muted: #52627A;
    --af-blue: #1D4ED8;
    --af-blue-dark: #1541A8;
    --af-blue-hover: #1E40AF;
    --af-lime: #84CC16;
    --af-lime-hover: #7BC41C;
    --af-lime-ink: #0F2406;
    --af-red: #B91C1C;
    --af-red-bg: #FEF2F2;
    --af-green: #166534;
    --af-green-bg: #DCFCE7;
    --af-amber: #92400E;
    --af-amber-bg: #FEF3C7;
    --af-blue-tint: #EFF6FF;
}
html, body, .stApp, [data-testid="stAppViewContainer"] {
    font-family: "Plus Jakarta Sans", system-ui, -apple-system, "Segoe UI", sans-serif !important;
    color: var(--af-ink) !important;
    background-color: var(--af-canvas) !important;
}
[data-testid="stSidebar"],
[data-testid="collapsedControl"],
[data-testid="stSidebarCollapsedControl"],
[data-testid="stDeployButton"],
[data-testid="stToolbar"] {
    display: none !important;
}
header[data-testid="stHeader"] {
    background: transparent !important;
    height: 0.2rem !important;
}
[data-testid="stAppViewContainer"] {
    overflow-x: hidden;
}
[data-testid="stVerticalBlock"],
[data-testid="column"],
[data-testid="stColumn"] {
    min-width: 0 !important;
}
.block-container,
[data-testid="stMainBlockContainer"] {
    max-width: 1180px !important;
    padding-top: 0.9rem !important;
    padding-bottom: 2.5rem !important;
    padding-left: 1.4rem !important;
    padding-right: 1.4rem !important;
}
[data-testid="stWidgetLabel"],
[data-testid="stWidgetLabel"] p,
[data-testid="stWidgetLabel"] label,
[data-testid="stMarkdownContainer"] p,
[data-testid="stCaptionContainer"] p,
[data-testid="stRadio"] label,
[data-testid="stRadio"] p,
[data-testid="stSelectbox"] span,
[data-testid="stExpander"] summary,
[data-testid="stExpander"] summary p {
    color: var(--af-ink) !important;
}
[data-testid="stWidgetLabel"] p {
    font-size: 0.78rem !important;
    font-weight: 500 !important;
    color: var(--af-ink-secondary) !important;
}
[data-testid="stCaptionContainer"] p {
    color: var(--af-ink-muted) !important;
    font-size: 0.78rem !important;
}
button,
a[href],
summary,
select,
label[for],
input[type="checkbox"],
input[type="radio"],
[role="button"],
[role="tab"],
[data-baseweb="select"] {
    cursor: pointer !important;
}
button:disabled,
input:disabled,
[aria-disabled="true"] {
    cursor: not-allowed !important;
}
button:focus-visible,
a:focus-visible,
input:focus-visible,
select:focus-visible,
summary:focus-visible,
[tabindex]:focus-visible {
    outline: 2px solid var(--af-blue) !important;
    outline-offset: 2px !important;
}
.af-brand-wrap {
    display: flex;
    align-items: center;
    gap: 10px;
}
.af-brand-text {
    display: flex;
    flex-direction: column;
    line-height: 1.15;
}
.af-brand-name {
    font-size: 1.12rem;
    font-weight: 700;
    letter-spacing: -0.025em;
    color: var(--af-ink);
}
.af-brand-name span {
    color: var(--af-blue);
}
.af-brand-sub {
    font-size: 0.74rem;
    font-weight: 400;
    color: var(--af-ink-muted);
}
.af-status-chip {
    display: inline-flex;
    align-items: center;
    gap: 7px;
    min-height: 44px;
    padding: 0 13px;
    border-radius: 10px;
    background: var(--af-surface);
    border: 1px solid var(--af-border);
    font-size: 0.82rem;
    font-weight: 500;
    color: var(--af-ink);
    white-space: nowrap;
}
.af-status-dot {
    width: 8px;
    height: 8px;
    border-radius: 999px;
    flex-shrink: 0;
}
.af-dot-ready { background-color: #16A34A; }
.af-dot-loaded { background-color: #1D4ED8; }
.af-dot-error { background-color: #DC2626; }
.af-hero {
    position: relative;
    border-radius: 18px;
    padding: 22px 26px;
    background: linear-gradient(125deg, #1541A8 0%, #1E56D1 56%, #2563EB 100%);
    color: #FFFFFF !important;
    box-shadow: 0 12px 28px -12px rgba(21, 65, 168, 0.34);
    margin-top: 0.25rem;
    margin-bottom: 1.05rem;
    overflow: hidden;
}
.af-hero-wave {
    position: absolute;
    right: 16px;
    bottom: 6px;
    width: 200px;
    height: 56px;
    pointer-events: none;
    opacity: 0.4;
}
.af-hero-grid {
    position: relative;
    z-index: 1;
    display: grid;
    grid-template-columns: minmax(0, 1.3fr) minmax(0, 1fr);
    gap: 20px;
    align-items: center;
}
.af-hero h1 {
    margin: 0 0 6px 0 !important;
    font-size: clamp(1.38rem, 2.2vw, 1.9rem) !important;
    font-weight: 700 !important;
    line-height: 1.15 !important;
    letter-spacing: -0.025em !important;
    color: #FFFFFF !important;
}
.af-hero p {
    margin: 0 !important;
    font-size: clamp(0.84rem, 1vw, 0.92rem) !important;
    line-height: 1.48 !important;
    color: #E2EEFF !important;
    max-width: 48ch;
}
.af-kpi-grid {
    display: grid;
    grid-template-columns: repeat(3, minmax(0, 1fr));
    gap: 10px;
}
.af-kpi-card {
    background: rgba(11, 31, 86, 0.36);
    backdrop-filter: blur(8px);
    -webkit-backdrop-filter: blur(8px);
    border: 1px solid rgba(255, 255, 255, 0.22);
    border-radius: 13px;
    padding: 12px 13px;
    min-width: 0;
}
.af-kpi-head {
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 6px;
    margin-bottom: 6px;
}
.af-kpi-label {
    font-size: 0.7rem;
    font-weight: 500;
    letter-spacing: 0.04em;
    text-transform: uppercase;
    color: #DCEAFE;
}
.af-kpi-ico {
    color: #DCEAFE;
    display: inline-flex;
    flex-shrink: 0;
}
.af-kpi-value {
    font-size: clamp(1.18rem, 1.75vw, 1.52rem);
    font-weight: 700;
    line-height: 1.12;
    color: #FFFFFF;
    font-variant-numeric: tabular-nums;
    word-break: break-word;
}
.af-kpi-value--accent {
    color: #BEF264;
}
.af-kpi-sub {
    margin-top: 4px;
    font-size: 0.73rem;
    font-weight: 400;
    color: #DCEAFE;
}
[data-testid="stVerticalBlockBorderWrapper"]:has(> div > [data-testid="stVerticalBlock"] > .element-container .af-card-outer),
[data-testid="stVerticalBlockBorderWrapper"]:has(> div > [data-testid="stVerticalBlock"] > .stElementContainer .af-card-outer) {
    background-color: var(--af-surface) !important;
    border: 1px solid var(--af-border) !important;
    border-radius: 16px !important;
    padding: 16px 18px !important;
    box-shadow: 0 1px 3px rgba(15, 23, 42, 0.04) !important;
}
[data-testid="stVerticalBlockBorderWrapper"]:has(> div > [data-testid="stVerticalBlock"] > .element-container .af-card-inset),
[data-testid="stVerticalBlockBorderWrapper"]:has(> div > [data-testid="stVerticalBlock"] > .stElementContainer .af-card-inset) {
    background-color: var(--af-inset) !important;
    border: 1px solid var(--af-border) !important;
    border-radius: 11px !important;
    padding: 10px 12px 14px 12px !important;
    box-shadow: none !important;
}
.af-card-head {
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 10px;
    margin-bottom: 2px;
    flex-wrap: wrap;
}
.af-card-title-group {
    display: flex;
    align-items: center;
    gap: 9px;
    min-width: 0;
}
.af-card-icon {
    width: 30px;
    height: 30px;
    border-radius: 9px;
    background: var(--af-blue-tint);
    color: var(--af-blue);
    display: inline-flex;
    align-items: center;
    justify-content: center;
    flex-shrink: 0;
}
.af-card-icon--lime {
    background: #ECFCCB;
    color: #365314;
}
.af-card-title {
    margin: 0 !important;
    font-size: 0.98rem !important;
    font-weight: 600 !important;
    color: var(--af-ink) !important;
    line-height: 1.25 !important;
}
.af-tag {
    display: inline-flex;
    align-items: center;
    gap: 5px;
    padding: 4px 9px;
    border-radius: 7px;
    font-size: 0.72rem;
    font-weight: 500;
    background: var(--af-blue-tint);
    color: #1E40AF;
    white-space: nowrap;
}
.af-count-tag {
    display: inline-flex;
    align-items: center;
    padding: 3px 8px;
    border-radius: 7px;
    font-size: 0.72rem;
    font-weight: 500;
    background: #F1F5F9;
    color: #334155;
    font-variant-numeric: tabular-nums;
}
.af-rule-label {
    font-size: 0.78rem;
    font-weight: 500;
    color: var(--af-ink);
    margin-bottom: 2px;
    white-space: nowrap;
    overflow: hidden;
    text-overflow: ellipsis;
}
.af-rule-help {
    font-size: 0.72rem;
    color: var(--af-ink-muted) !important;
    margin-top: 2px;
    margin-bottom: 4px;
    line-height: 1.3;
    white-space: nowrap;
    overflow: hidden;
    text-overflow: ellipsis;
}
.af-col-hint {
    display: flex;
    align-items: center;
    gap: 6px;
    font-size: 0.72rem;
    color: var(--af-ink-muted);
    margin-top: 2px;
    line-height: 1.35;
}
.af-col-hint svg {
    flex-shrink: 0;
    color: var(--af-blue);
}
[data-testid="stFileUploaderDropzone"] {
    background-color: var(--af-inset) !important;
    border: 1.5px dashed var(--af-border-input) !important;
    border-radius: 11px !important;
    padding: 13px 14px !important;
    color: var(--af-ink) !important;
    transition: border-color 150ms ease, background-color 150ms ease;
}
[data-testid="stFileUploaderDropzone"]:hover {
    border-color: var(--af-blue) !important;
    background-color: #EFF6FF !important;
}
[data-testid="stFileUploaderDropzone"] span,
[data-testid="stFileUploaderDropzone"] small,
[data-testid="stFileUploaderDropzone"] p,
[data-testid="stFileUploaderDropzoneInstructions"] div,
[data-testid="stFileUploaderDropzoneInstructions"] span {
    color: var(--af-ink-secondary) !important;
}
[data-testid="stFileUploaderDropzone"] svg {
    fill: var(--af-blue) !important;
    color: var(--af-blue) !important;
}
[data-testid="stFileUploaderDropzone"] button {
    min-height: 44px !important;
    background-color: #FFFFFF !important;
    color: var(--af-ink) !important;
    border: 1px solid var(--af-border-input) !important;
    border-radius: 9px !important;
    font-weight: 500 !important;
    padding: 0 13px !important;
}
[data-testid="stFileUploaderDropzone"] button:hover {
    background-color: #EFF6FF !important;
    border-color: var(--af-blue) !important;
}
[data-baseweb="input"],
[data-baseweb="base-input"],
[data-baseweb="select"] > div {
    background-color: #FFFFFF !important;
    border-color: var(--af-border-input) !important;
    border-radius: 9px !important;
    color: var(--af-ink) !important;
}
[data-baseweb="select"] svg {
    fill: var(--af-ink-secondary) !important;
}
.stNumberInput input,
.stTextInput input {
    min-height: 40px !important;
    color: var(--af-ink) !important;
    background-color: #FFFFFF !important;
    font-variant-numeric: tabular-nums;
    -webkit-text-fill-color: var(--af-ink) !important;
}
.stTextInput input::placeholder {
    color: var(--af-ink-muted) !important;
    opacity: 1 !important;
    -webkit-text-fill-color: var(--af-ink-muted) !important;
}
.stNumberInput button,
[data-testid="stNumberInputStepDown"],
[data-testid="stNumberInputStepUp"] {
    background-color: #F1F5F9 !important;
    color: var(--af-ink) !important;
    border-color: var(--af-border) !important;
    min-height: 40px !important;
    min-width: 32px !important;
}
.stNumberInput button:hover,
[data-testid="stNumberInputStepDown"]:hover,
[data-testid="stNumberInputStepUp"]:hover {
    background-color: #E2E8F0 !important;
}
.stNumberInput button svg {
    fill: var(--af-ink) !important;
}
[data-testid="stExpander"] {
    background-color: var(--af-inset) !important;
    border: 1px solid var(--af-border) !important;
    border-radius: 9px !important;
}
[data-testid="stExpander"] summary {
    min-height: 40px !important;
    display: flex !important;
    align-items: center !important;
    font-size: 0.82rem !important;
    font-weight: 500 !important;
}
[data-testid="stExpander"] svg {
    fill: var(--af-ink-secondary) !important;
    color: var(--af-ink-secondary) !important;
}
[data-testid="stRadio"] > div[role="radiogroup"] {
    gap: 6px;
    flex-wrap: nowrap;
}
[data-testid="stRadio"] div[role="radiogroup"] label {
    background: var(--af-inset) !important;
    border: 1px solid var(--af-border-input) !important;
    border-radius: 9px !important;
    padding: 5px 10px !important;
    min-height: 40px !important;
    display: inline-flex !important;
    align-items: center !important;
    white-space: nowrap !important;
    transition: border-color 140ms ease, background-color 140ms ease;
}
[data-testid="stRadio"] div[role="radiogroup"] label:hover {
    border-color: var(--af-blue) !important;
    background: var(--af-blue-tint) !important;
}
.stButton > button,
.stDownloadButton > button {
    min-height: 44px !important;
    border-radius: 10px !important;
    font-weight: 500 !important;
    font-size: 0.85rem !important;
    padding: 0.45rem 0.9rem !important;
    transition: background-color 150ms ease, border-color 150ms ease;
}
.stButton > button[kind="secondary"],
.stButton > button[data-testid="baseButton-secondary"],
.stButton > button[data-testid="stBaseButton-secondary"],
.stDownloadButton > button {
    background-color: #FFFFFF !important;
    color: var(--af-ink) !important;
    border: 1px solid var(--af-border-input) !important;
}
.stButton > button[kind="secondary"] p,
.stButton > button[data-testid="baseButton-secondary"] p,
.stButton > button[data-testid="stBaseButton-secondary"] p,
.stDownloadButton > button p {
    color: var(--af-ink) !important;
}
.stButton > button[kind="secondary"]:hover,
.stButton > button[data-testid="baseButton-secondary"]:hover,
.stButton > button[data-testid="stBaseButton-secondary"]:hover,
.stDownloadButton > button:hover {
    background-color: #F1F5F9 !important;
    border-color: var(--af-blue) !important;
}
.stButton > button[kind="primary"],
.stButton > button[data-testid="baseButton-primary"],
.stButton > button[data-testid="stBaseButton-primary"] {
    background-color: var(--af-lime) !important;
    color: var(--af-lime-ink) !important;
    border: 1px solid #65A30D !important;
    font-weight: 600 !important;
}
.stButton > button[kind="primary"] p,
.stButton > button[data-testid="baseButton-primary"] p,
.stButton > button[data-testid="stBaseButton-primary"] p {
    color: var(--af-lime-ink) !important;
}
.stButton > button[kind="primary"]:hover,
.stButton > button[data-testid="baseButton-primary"]:hover,
.stButton > button[data-testid="stBaseButton-primary"]:hover {
    background-color: var(--af-lime-hover) !important;
    border-color: #4D7C0F !important;
}
.element-container:has(.af-btn-blue) + .element-container button,
.stElementContainer:has(.af-btn-blue) + .stElementContainer button {
    background-color: var(--af-blue) !important;
    color: #FFFFFF !important;
    border: 1px solid var(--af-blue-dark) !important;
    font-weight: 600 !important;
}
.element-container:has(.af-btn-blue) + .element-container button p,
.stElementContainer:has(.af-btn-blue) + .stElementContainer button p {
    color: #FFFFFF !important;
}
.element-container:has(.af-btn-blue) + .element-container button:hover,
.stElementContainer:has(.af-btn-blue) + .stElementContainer button:hover {
    background-color: var(--af-blue-hover) !important;
}
.element-container:has(.af-btn-danger) + .element-container button,
.stElementContainer:has(.af-btn-danger) + .stElementContainer button {
    color: var(--af-red) !important;
    border-color: #DC2626 !important;
    background-color: #FFFFFF !important;
}
.element-container:has(.af-btn-danger) + .element-container button p,
.stElementContainer:has(.af-btn-danger) + .stElementContainer button p {
    color: var(--af-red) !important;
}
.element-container:has(.af-btn-danger) + .element-container button:hover,
.stElementContainer:has(.af-btn-danger) + .stElementContainer button:hover {
    background-color: var(--af-red-bg) !important;
}
.stButton > button:disabled,
.stDownloadButton > button:disabled,
.element-container:has(.af-btn-blue) + .element-container button:disabled,
.stElementContainer:has(.af-btn-blue) + .stElementContainer button:disabled,
.element-container:has(.af-btn-danger) + .element-container button:disabled,
.stElementContainer:has(.af-btn-danger) + .stElementContainer button:disabled {
    opacity: 1 !important;
    background-color: #E2E8F0 !important;
    color: #334155 !important;
    border-color: #94A3B8 !important;
}
.stButton > button:disabled p,
.stDownloadButton > button:disabled p,
.element-container:has(.af-btn-blue) + .element-container button:disabled p,
.stElementContainer:has(.af-btn-blue) + .stElementContainer button:disabled p,
.element-container:has(.af-btn-danger) + .element-container button:disabled p,
.stElementContainer:has(.af-btn-danger) + .stElementContainer button:disabled p {
    color: #334155 !important;
}
.af-marker-zero {
    display: block;
    height: 0;
    margin: 0;
    padding: 0;
    overflow: hidden;
}
.element-container:has(.af-marker-zero),
.stElementContainer:has(.af-marker-zero) {
    margin-bottom: -1rem !important;
    height: 0 !important;
    overflow: hidden !important;
}
.af-table-scroll {
    width: 100%;
    max-width: 100%;
    overflow-x: auto;
    -webkit-overflow-scrolling: touch;
    border: 1px solid var(--af-border);
    border-radius: 12px;
    background: var(--af-surface);
    margin-top: 6px;
}
table.af-table {
    width: 100%;
    border-collapse: collapse;
    font-size: 0.85rem;
    text-align: left;
}
table.af-table thead th {
    background: var(--af-inset);
    color: var(--af-ink-secondary);
    font-size: 0.71rem;
    font-weight: 500;
    letter-spacing: 0.04em;
    text-transform: uppercase;
    padding: 10px 14px;
    border-bottom: 1px solid var(--af-border);
    white-space: nowrap;
}
table.af-table tbody td {
    padding: 11px 14px;
    border-bottom: 1px solid #EEF2F8;
    vertical-align: middle;
    color: var(--af-ink);
    font-variant-numeric: tabular-nums;
}
table.af-table tbody tr:last-child td {
    border-bottom: none;
}
table.af-table tbody tr:hover {
    background: #F8FBFF;
}
.af-emp-name {
    font-weight: 500;
    color: var(--af-ink);
    line-height: 1.25;
}
.af-emp-id {
    font-size: 0.73rem;
    color: var(--af-ink-muted);
    margin-top: 2px;
    max-width: 240px;
    overflow: hidden;
    text-overflow: ellipsis;
    white-space: nowrap;
}
.af-chips {
    display: inline-flex;
    flex-wrap: wrap;
    gap: 5px;
}
.af-chip {
    display: inline-flex;
    align-items: center;
    gap: 4px;
    padding: 3px 8px;
    border-radius: 6px;
    font-size: 0.74rem;
    font-weight: 500;
    font-variant-numeric: tabular-nums;
}
.af-chip-green { background: var(--af-green-bg); color: var(--af-green); }
.af-chip-red { background: var(--af-red-bg); color: var(--af-red); }
.af-chip-amber { background: var(--af-amber-bg); color: var(--af-amber); }
.af-chip-blue { background: var(--af-blue-tint); color: #1E40AF; }
.af-deduction-val {
    font-weight: 600;
    color: var(--af-red);
}
.af-deduction-zero {
    font-weight: 500;
    color: var(--af-green);
}
.af-status-badge {
    display: inline-flex;
    align-items: center;
    gap: 5px;
    padding: 4px 9px;
    border-radius: 8px;
    font-size: 0.74rem;
    font-weight: 500;
    white-space: nowrap;
}
.af-badge-wait { background: #F1F5F9; color: #334155; }
.af-badge-ok { background: var(--af-green-bg); color: var(--af-green); }
.af-badge-err { background: var(--af-red-bg); color: var(--af-red); }
.af-badge-info { background: var(--af-blue-tint); color: #1E40AF; }
.af-dl-link {
    display: inline-flex;
    align-items: center;
    gap: 5px;
    padding: 5px 10px;
    min-height: 32px;
    border-radius: 7px;
    background: var(--af-blue-tint);
    border: 1px solid #BFDBFE;
    color: #1E40AF !important;
    font-size: 0.75rem;
    font-weight: 500;
    text-decoration: none !important;
    white-space: nowrap;
    transition: background-color 140ms ease, border-color 140ms ease;
}
.af-dl-link:hover {
    background: #DBEAFE;
    border-color: var(--af-blue);
    color: #1E3A8A !important;
}
.af-empty-state {
    border: 1px dashed var(--af-border-input);
    border-radius: 12px;
    background: var(--af-inset);
    padding: 22px 16px;
    text-align: center;
    margin-top: 6px;
    display: flex;
    flex-direction: column;
    align-items: center;
    gap: 6px;
}
.af-empty-ico {
    width: 36px;
    height: 36px;
    border-radius: 10px;
    background: var(--af-blue-tint);
    color: var(--af-blue);
    display: inline-flex;
    align-items: center;
    justify-content: center;
}
.af-empty-title {
    font-size: 0.9rem;
    font-weight: 500;
    color: var(--af-ink) !important;
    margin: 0;
}
.af-empty-desc {
    font-size: 0.8rem;
    color: var(--af-ink-muted) !important;
    margin: 0;
}
.af-meta-strip {
    display: flex;
    flex-wrap: wrap;
    align-items: center;
    gap: 7px;
    margin-top: 2px;
}
.af-meta-pill {
    display: inline-flex;
    align-items: center;
    gap: 5px;
    padding: 4px 9px;
    border-radius: 7px;
    background: var(--af-inset);
    border: 1px solid var(--af-border);
    font-size: 0.74rem;
    font-weight: 500;
    color: var(--af-ink-secondary);
}
@media (max-width: 1023px) {
    .af-hero {
        padding: 18px 20px;
    }
    .af-hero-grid {
        grid-template-columns: 1fr;
        gap: 14px;
    }
    .af-kpi-grid {
        grid-template-columns: repeat(3, minmax(0, 1fr));
    }
    [data-testid="stHorizontalBlock"]:has(.af-workspace-split) {
        flex-direction: column !important;
        gap: 0.85rem !important;
    }
    [data-testid="stHorizontalBlock"]:has(.af-workspace-split) > [data-testid="column"],
    [data-testid="stHorizontalBlock"]:has(.af-workspace-split) > [data-testid="stColumn"] {
        width: 100% !important;
        flex: 1 1 100% !important;
    }
}
@media (max-width: 639px) {
    .block-container,
    [data-testid="stMainBlockContainer"] {
        padding-top: 0.7rem !important;
        padding-left: 0.8rem !important;
        padding-right: 0.8rem !important;
        padding-bottom: 2rem !important;
    }
    .af-hero {
        padding: 16px 15px;
        border-radius: 15px;
    }
    .af-kpi-grid {
        grid-template-columns: 1fr;
        gap: 8px;
    }
    [data-testid="stVerticalBlockBorderWrapper"]:has(> div > [data-testid="stVerticalBlock"] > .element-container .af-card-outer),
    [data-testid="stVerticalBlockBorderWrapper"]:has(> div > [data-testid="stVerticalBlock"] > .stElementContainer .af-card-outer) {
        padding: 13px 13px !important;
        border-radius: 14px !important;
    }
    .af-status-chip {
        width: 100%;
        justify-content: center;
    }
    [data-testid="stHorizontalBlock"] {
        flex-direction: column !important;
        gap: 0.6rem !important;
    }
    [data-testid="stHorizontalBlock"] > [data-testid="column"],
    [data-testid="stHorizontalBlock"] > [data-testid="stColumn"] {
        width: 100% !important;
        flex: 1 1 100% !important;
    }
    .af-table-scroll {
        border: none;
        background: transparent;
        overflow-x: visible;
    }
    table.af-table,
    table.af-table tbody,
    table.af-table tr,
    table.af-table td {
        display: block;
        width: 100%;
        box-sizing: border-box;
    }
    table.af-table thead {
        display: none;
    }
    table.af-table tbody tr {
        background: var(--af-surface);
        border: 1px solid var(--af-border);
        border-radius: 12px;
        padding: 10px 12px;
        margin-bottom: 9px;
    }
    table.af-table tbody td {
        display: flex;
        justify-content: space-between;
        align-items: center;
        gap: 10px;
        padding: 6px 0;
        border-bottom: 1px solid #EEF2F8;
        text-align: right;
    }
    table.af-table tbody td:first-child {
        display: block;
        text-align: left;
        padding-top: 2px;
    }
    table.af-table tbody td:last-child {
        border-bottom: none;
        padding-bottom: 2px;
    }
    table.af-table tbody td:not(:first-child)::before {
        content: attr(data-label);
        font-size: 0.7rem;
        font-weight: 500;
        text-transform: uppercase;
        letter-spacing: 0.03em;
        color: var(--af-ink-muted);
        text-align: left;
        flex-shrink: 0;
    }
    .af-dl-link {
        min-height: 40px;
        padding: 7px 12px;
    }
}
@media (prefers-reduced-motion: reduce) {
    *, *::before, *::after {
        transition: none !important;
        animation: none !important;
    }
}
</style>"""
    compact_css = "\n".join(line for line in css.splitlines() if line.strip())
    st.markdown(compact_css, unsafe_allow_html=True)


def render_top_bar(
    queue_df: pd.DataFrame | None,
    has_errors: bool,
    recap_excel_bytes: bytes | None,
    recap_filename: str,
) -> None:
    if has_errors:
        dot_cls = "af-dot-error"
        status_label = f"{len(st.session_state.last_run_errors)} Gagal"
    elif st.session_state.download_results or st.session_state.raw_attendance:
        dot_cls = "af-dot-ready"
        status_label = "Selesai"
    elif queue_df is not None and not queue_df.empty:
        dot_cls = "af-dot-loaded"
        status_label = f"{len(queue_df)} Pegawai"
    else:
        dot_cls = "af-dot-ready"
        status_label = "Siap"

    col_brand, col_status, col_export = st.columns([6.2, 1.8, 2.0], vertical_alignment="center")

    with col_brand:
        st.markdown(
            '<div class="af-brand-wrap">'
            '<svg width="36" height="36" viewBox="0 0 38 38" fill="none" xmlns="http://www.w3.org/2000/svg" aria-hidden="true">'
            '<rect width="38" height="38" rx="10" fill="#1D4ED8"/>'
            '<rect x="9" y="9" width="16" height="20" rx="3" fill="#FFFFFF" fill-opacity="0.95"/>'
            '<rect x="12.5" y="13.5" width="9" height="2.2" rx="1.1" fill="#1D4ED8"/>'
            '<rect x="12.5" y="18" width="9" height="2.2" rx="1.1" fill="#93C5FD"/>'
            '<rect x="12.5" y="22.5" width="5.5" height="2.2" rx="1.1" fill="#93C5FD"/>'
            '<circle cx="26.5" cy="25.5" r="6" fill="#84CC16"/>'
            '<path d="M23.8 25.6L25.6 27.4L29.2 23.8" stroke="#0F2406" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"/>'
            "</svg>"
            '<div class="af-brand-text">'
            '<div class="af-brand-name">absen<span>flow</span></div>'
            '<div class="af-brand-sub">Absensi &amp; Potongan</div>'
            "</div></div>",
            unsafe_allow_html=True,
        )

    with col_status:
        st.markdown(
            '<div style="display:flex;justify-content:flex-end;">'
            '<div class="af-status-chip" role="status">'
            f'<span class="af-status-dot {dot_cls}" aria-hidden="true"></span>'
            f"<span>{html.escape(status_label)}</span>"
            "</div></div>",
            unsafe_allow_html=True,
        )

    with col_export:
        if recap_excel_bytes is not None:
            st.download_button(
                label="Ekspor Excel",
                data=recap_excel_bytes,
                file_name=recap_filename,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
                key="top_export_recap",
            )
        else:
            st.button(
                label="Ekspor Excel",
                disabled=True,
                use_container_width=True,
                help="Tersedia setelah Hitung Potongan selesai.",
                key="top_export_disabled",
            )


def render_hero(
    total_antrean: int,
    selected_count: int,
    process_mode: str,
    file_type: str,
    downloaded_count: int,
    downloaded_sub: str,
    employee_stats: dict[str, dict[str, Any]],
) -> None:
    if total_antrean == 0:
        antrean_val = "0"
        antrean_sub = "Kosong"
    elif process_mode == "Terpilih":
        antrean_val = f"{selected_count}/{total_antrean}"
        antrean_sub = "Dipilih"
    else:
        antrean_val = str(total_antrean)
        antrean_sub = "Pegawai"

    if employee_stats:
        total_pct = sum(s["total_potongan"] for s in employee_stats.values())
        affected = sum(1 for s in employee_stats.values() if s["total_potongan"] > 0)
        potongan_val = f"{total_pct:.2f}%"
        potongan_sub = f"{affected}/{len(employee_stats)} kena"
    else:
        potongan_val = "0.00%"
        potongan_sub = "Total"

    ico_users = (
        '<svg width="14" height="14" viewBox="0 0 20 20" fill="none" xmlns="http://www.w3.org/2000/svg" aria-hidden="true">'
        '<circle cx="7.5" cy="6.5" r="3" stroke="currentColor" stroke-width="1.7"/>'
        '<path d="M2.5 16C2.5 13.5 4.7 12 7.5 12C10.3 12 12.5 13.5 12.5 16" stroke="currentColor" stroke-width="1.7" stroke-linecap="round"/>'
        '<circle cx="14" cy="7.5" r="2.2" stroke="currentColor" stroke-width="1.5"/>'
        '<path d="M14.5 12.2C16.3 12.5 17.5 13.8 17.5 15.8" stroke="currentColor" stroke-width="1.5" stroke-linecap="round"/>'
        "</svg>"
    )
    ico_file = (
        '<svg width="14" height="14" viewBox="0 0 20 20" fill="none" xmlns="http://www.w3.org/2000/svg" aria-hidden="true">'
        '<path d="M5 3.5H11.5L15.5 7.5V16.5H5V3.5Z" stroke="currentColor" stroke-width="1.7" stroke-linejoin="round"/>'
        '<path d="M11.5 3.5V7.5H15.5" stroke="currentColor" stroke-width="1.7" stroke-linejoin="round"/>'
        "</svg>"
    )
    ico_pct = (
        '<svg width="14" height="14" viewBox="0 0 20 20" fill="none" xmlns="http://www.w3.org/2000/svg" aria-hidden="true">'
        '<path d="M3 13.5L7.5 9L11 12.5L17 6.5" stroke="currentColor" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round"/>'
        '<path d="M13 6.5H17V10.5" stroke="currentColor" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round"/>'
        "</svg>"
    )

    hero_html = (
        '<section class="af-hero" aria-label="Ringkasan Otomatisasi Absensi">'
        '<svg class="af-hero-wave" viewBox="0 0 200 56" fill="none" xmlns="http://www.w3.org/2000/svg" aria-hidden="true">'
        '<path d="M4 48L52 32L96 39L142 19L194 7" stroke="#84CC16" stroke-width="2.4" stroke-linecap="round" stroke-linejoin="round"/>'
        '<circle cx="142" cy="19" r="3.5" fill="#BEF264"/>'
        '<circle cx="194" cy="7" r="3.5" fill="#BEF264"/>'
        "</svg>"
        '<div class="af-hero-grid">'
        "<div>"
        "<h1>Otomatisasi Absensi &amp; Potongan</h1>"
        "<p>Unggah Excel pegawai, unduh laporan PDF/XLS, dan hitung potongan otomatis.</p>"
        "</div>"
        '<div class="af-kpi-grid">'
        '<div class="af-kpi-card">'
        f'<div class="af-kpi-head"><span class="af-kpi-label">Antrean</span><span class="af-kpi-ico">{ico_users}</span></div>'
        f'<div class="af-kpi-value">{html.escape(antrean_val)}</div>'
        f'<div class="af-kpi-sub">{html.escape(antrean_sub)}</div>'
        "</div>"
        '<div class="af-kpi-card">'
        f'<div class="af-kpi-head"><span class="af-kpi-label">{html.escape(file_type.upper())}</span><span class="af-kpi-ico">{ico_file}</span></div>'
        f'<div class="af-kpi-value af-kpi-value--accent">{downloaded_count}</div>'
        f'<div class="af-kpi-sub">{html.escape(downloaded_sub)}</div>'
        "</div>"
        '<div class="af-kpi-card">'
        f'<div class="af-kpi-head"><span class="af-kpi-label">Potongan</span><span class="af-kpi-ico">{ico_pct}</span></div>'
        f'<div class="af-kpi-value">{html.escape(potongan_val)}</div>'
        f'<div class="af-kpi-sub">{html.escape(potongan_sub)}</div>'
        "</div>"
        "</div>"
        "</div>"
        "</section>"
    )
    st.markdown(hero_html, unsafe_allow_html=True)


def render_recap_table(
    df_filtered: pd.DataFrame,
    employee_stats: dict[str, dict[str, Any]],
    download_by_id: dict[str, str],
    row_status: dict[str, str],
    row_error: dict[str, str],
    output_mode: str,
    file_type: str,
) -> None:
    ico_clock = (
        '<svg width="12" height="12" viewBox="0 0 16 16" fill="none" xmlns="http://www.w3.org/2000/svg" aria-hidden="true">'
        '<circle cx="8" cy="8" r="6" stroke="currentColor" stroke-width="1.6"/>'
        '<path d="M8 4.8V8L10.2 9.4" stroke="currentColor" stroke-width="1.6" stroke-linecap="round"/>'
        "</svg>"
    )
    ico_ok = (
        '<svg width="12" height="12" viewBox="0 0 16 16" fill="none" xmlns="http://www.w3.org/2000/svg" aria-hidden="true">'
        '<circle cx="8" cy="8" r="6" stroke="currentColor" stroke-width="1.6"/>'
        '<path d="M5.4 8.2L7.2 10L10.8 6.4" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"/>'
        "</svg>"
    )
    ico_err = (
        '<svg width="12" height="12" viewBox="0 0 16 16" fill="none" xmlns="http://www.w3.org/2000/svg" aria-hidden="true">'
        '<circle cx="8" cy="8" r="6" stroke="currentColor" stroke-width="1.6"/>'
        '<path d="M5.8 5.8L10.2 10.2M10.2 5.8L5.8 10.2" stroke="currentColor" stroke-width="1.6" stroke-linecap="round"/>'
        "</svg>"
    )
    ico_doc = (
        '<svg width="12" height="12" viewBox="0 0 16 16" fill="none" xmlns="http://www.w3.org/2000/svg" aria-hidden="true">'
        '<path d="M4 2.5H9.5L12.5 5.5V13.5H4V2.5Z" stroke="currentColor" stroke-width="1.5" stroke-linejoin="round"/>'
        "</svg>"
    )
    ico_dl = (
        '<svg width="12" height="12" viewBox="0 0 16 16" fill="none" xmlns="http://www.w3.org/2000/svg" aria-hidden="true">'
        '<path d="M8 2.8V9.8M8 9.8L5.2 7M8 9.8L10.8 7" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"/>'
        '<path d="M3 11.2V12.5C3 13 3.4 13.4 3.9 13.4H12.1C12.6 13.4 13 13 13 12.5V11.2" stroke="currentColor" stroke-width="1.6" stroke-linecap="round"/>'
        "</svg>"
    )

    rows_html: list[str] = []
    for _, row in df_filtered.iterrows():
        pid = str(row["ID_Pegawai"])
        nama = html.escape(str(row["Nama_Pegawai"]))
        pid_esc = html.escape(pid)
        periode = html.escape(f"{row['Tanggal_Akhir']}/{row['Bulan']}/{row['Tahun']}")

        if pid in employee_stats:
            stat = employee_stats[pid]
            chips = (
                '<div class="af-chips">'
                f'<span class="af-chip af-chip-green">{stat["hadir"]}H</span>'
                f'<span class="af-chip af-chip-red">{stat["mangkir"]}M</span>'
                f'<span class="af-chip af-chip-amber">{stat["telat_menit"]}m</span>'
                f'<span class="af-chip af-chip-blue">{stat["tdk_absen"]}TA</span>'
                "</div>"
            )
            pct = stat["total_potongan"]
            if pct > 0:
                pot_html = f'<span class="af-deduction-val">-{pct:.2f}%</span>'
            else:
                pot_html = '<span class="af-deduction-zero">0.00%</span>'
        else:
            chips = '<span style="color:#52627A;">-</span>'
            pot_html = '<span style="color:#52627A;">-</span>'

        st_text = row_status.get(pid, "Menunggu")
        err_msg = row_error.get(pid)
        if st_text == "Gagal":
            badge_cls = "af-badge-err"
            badge_ico = ico_err
            badge_label = f"Gagal ({err_msg})" if err_msg else "Gagal"
        elif st_text == "Selesai":
            badge_cls = "af-badge-ok"
            badge_ico = ico_ok
            badge_label = "Selesai"
        elif st_text == "Siap Unduh":
            badge_cls = "af-badge-info"
            badge_ico = ico_dl
            badge_label = "Siap Unduh"
        else:
            badge_cls = "af-badge-wait"
            badge_ico = ico_clock
            badge_label = st_text

        status_html = f'<span class="af-status-badge {badge_cls}">{badge_ico}{html.escape(badge_label)}</span>'

        if output_mode == "Browser (Kantor)":
            direct_url = html.escape(build_tekocak_url(row, file_type), quote=True)
            doc_html = (
                f'<a class="af-dl-link" href="{direct_url}" target="_blank" rel="noopener noreferrer">'
                f"{ico_dl}<span>{html.escape(file_type.upper())}</span></a>"
            )
        else:
            file_label = download_by_id.get(pid)
            if file_label:
                doc_html = f'<span class="af-chip af-chip-blue">{ico_doc}{html.escape(file_label)}</span>'
            else:
                doc_html = '<span style="color:#52627A;">-</span>'

        rows_html.append(
            "<tr>"
            f'<td><div class="af-emp-name">{nama}</div><div class="af-emp-id" title="{pid_esc}">{pid_esc}</div></td>'
            f'<td data-label="Periode">{periode}</td>'
            f'<td data-label="H / M / Telat / TA">{chips}</td>'
            f'<td data-label="Potongan">{pot_html}</td>'
            f'<td data-label="Status">{status_html}</td>'
            f'<td data-label="File">{doc_html}</td>'
            "</tr>"
        )

    table_html = (
        '<div class="af-table-scroll">'
        '<table class="af-table">'
        "<thead><tr>"
        "<th>Pegawai</th>"
        "<th>Periode</th>"
        "<th>H / M / Telat / TA</th>"
        "<th>Potongan</th>"
        "<th>Status</th>"
        "<th>File</th>"
        "</tr></thead>"
        f"<tbody>{''.join(rows_html)}</tbody>"
        "</table></div>"
    )
    st.markdown(table_html, unsafe_allow_html=True)


def render_browser_batch_runner(
    batch_items: list[dict[str, str]],
    file_type: str,
    nonce: int,
) -> None:
    payload = json.dumps(batch_items)
    ext_label = html.escape(file_type.upper())
    total_count = len(batch_items)

    runner_html = f"""<!doctype html>
<html lang="id">
<head>
<meta charset="utf-8">
<style>
  * {{ box-sizing: border-box; }}
  body {{
    margin: 0;
    padding: 2px;
    font-family: "Plus Jakarta Sans", system-ui, -apple-system, "Segoe UI", sans-serif;
    background: transparent;
    color: #0F172A;
  }}
  .bar {{
    background: #F8FAFD;
    border: 1px solid #DCE5F2;
    border-radius: 12px;
    padding: 12px 14px;
    display: flex;
    flex-direction: column;
    gap: 10px;
  }}
  .top {{
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 10px;
    flex-wrap: wrap;
  }}
  .title {{
    font-size: 13.5px;
    font-weight: 600;
    color: #0F172A;
  }}
  .status {{
    font-size: 12.5px;
    font-weight: 500;
    color: #475569;
  }}
  .status.warn {{ color: #92400E; }}
  .status.ok {{ color: #166534; }}
  .actions {{
    display: flex;
    align-items: center;
    gap: 8px;
    flex-wrap: wrap;
  }}
  button, select {{
    min-height: 38px;
    padding: 0 12px;
    border-radius: 9px;
    font-family: inherit;
    font-size: 12.5px;
    font-weight: 500;
    cursor: pointer;
    border: 1px solid #7B8FA6;
    background: #FFFFFF;
    color: #0F172A;
  }}
  button:hover:not(:disabled), select:hover:not(:disabled) {{ background: #F1F5F9; border-color: #1D4ED8; }}
  button:focus-visible, select:focus-visible {{ outline: 2px solid #1D4ED8; outline-offset: 2px; }}
  button:disabled, select:disabled {{ opacity: 0.55; cursor: not-allowed; }}
  .delay-wrap {{
    display: inline-flex;
    align-items: center;
    gap: 6px;
    font-size: 12px;
    font-weight: 500;
    color: #475569;
  }}
  .btn-go {{
    background: #84CC16;
    border-color: #65A30D;
    color: #0F2406;
    font-weight: 600;
  }}
  .btn-go:hover:not(:disabled) {{ background: #7BC41C; border-color: #4D7C0F; }}
  .track {{
    width: 100%;
    height: 6px;
    background: #E2E8F0;
    border-radius: 99px;
    overflow: hidden;
  }}
  .fill {{
    height: 100%;
    width: 0%;
    background: #1D4ED8;
    transition: width 200ms ease;
  }}
  @media (max-width: 520px) {{
    .bar {{ padding: 10px 10px; gap: 8px; }}
    .actions {{ gap: 6px; }}
    button, select {{ padding: 0 8px; font-size: 11.5px; min-height: 36px; }}
    .delay-wrap {{ gap: 4px; font-size: 11.5px; }}
  }}
  @media (prefers-reduced-motion: reduce) {{
    .fill {{ transition: none; }}
  }}
</style>
</head>
<body>
<div class="bar" data-nonce="{nonce}">
  <div class="top">
    <div>
      <div class="title">Unduh via Browser Kantor ({total_count} {ext_label})</div>
      <div id="af-msg" class="status" role="status" aria-live="polite">Memulai unduhan dari browser...</div>
    </div>
    <div class="actions">
      <label class="delay-wrap" for="af-delay">
        <span>Jeda</span>
        <select id="af-delay" aria-label="Jeda antar file">
          <option value="2000">2 dtk</option>
          <option value="3000" selected>3 dtk</option>
          <option value="5000">5 dtk</option>
        </select>
      </label>
      <button type="button" id="af-go" class="btn-go">Buka Semua ({total_count})</button>
      <button type="button" id="af-stop" disabled>Hentikan</button>
    </div>
  </div>
  <div class="track"><div id="af-fill" class="fill"></div></div>
</div>
<script>
  const items = {payload};
  const msgEl = document.getElementById("af-msg");
  const fillEl = document.getElementById("af-fill");
  const goBtn = document.getElementById("af-go");
  const stopBtn = document.getElementById("af-stop");
  const delaySel = document.getElementById("af-delay");
  let timers = [];
  let running = false;
  let nextIndex = 0;

  function getDelayMs() {{
    const val = Number(delaySel.value);
    return Number.isFinite(val) && val >= 2000 ? val : 3000;
  }}

  function updateGoLabel() {{
    const remaining = items.length - nextIndex;
    if (nextIndex > 0 && remaining > 0) {{
      goBtn.textContent = "Lanjutkan Sisa (" + remaining + ")";
    }} else {{
      goBtn.textContent = "Buka Semua (" + items.length + ")";
    }}
  }}

  function clearTimers() {{
    timers.forEach((t) => clearTimeout(t));
    timers = [];
    running = false;
    stopBtn.disabled = true;
    goBtn.disabled = false;
    delaySel.disabled = false;
    updateGoLabel();
  }}

  function setStatus(text, cls) {{
    msgEl.textContent = text;
    msgEl.className = "status" + (cls ? " " + cls : "");
  }}

  function openItemAt(idx) {{
    const item = items[idx];
    const win = window.open(item.url, "_blank");
    if (!win) {{
      const opened = nextIndex;
      const remaining = items.length - nextIndex;
      clearTimers();
      if (opened > 0) {{
        setStatus(
          opened + "/" + items.length + " terbuka, sisa " + remaining + " diblokir pop-up. Izinkan pop-up di kanan address bar lalu klik Lanjutkan Sisa (" + remaining + ").",
          "warn"
        );
      }} else {{
        setStatus(
          "Pop-up diblokir browser. Izinkan pop-up di kanan address bar lalu klik Buka Semua (" + items.length + "), atau klik file di tabel.",
          "warn"
        );
      }}
      return false;
    }}
    try {{ win.opener = null; }} catch (e) {{}}
    nextIndex = idx + 1;
    fillEl.style.width = Math.round((nextIndex / items.length) * 100) + "%";
    if (nextIndex < items.length) {{
      const sec = Math.round(getDelayMs() / 1000);
      setStatus("Membuka " + nextIndex + "/" + items.length + ": " + item.name + " (jeda " + sec + "d)", "");
    }} else {{
      nextIndex = 0;
      clearTimers();
      setStatus("Selesai membuka " + items.length + " tautan di browser kantor.", "ok");
    }}
    return true;
  }}

  function startBatch() {{
    clearTimers();
    if (!items.length) return;
    const startIdx = nextIndex >= items.length ? 0 : nextIndex;
    const stepMs = getDelayMs();
    if (startIdx === 0) {{
      fillEl.style.width = "0%";
    }}
    running = true;
    stopBtn.disabled = false;
    goBtn.disabled = true;
    delaySel.disabled = true;

    if (!openItemAt(startIdx)) return;

    for (let idx = startIdx + 1; idx < items.length; idx++) {{
      const delay = (idx - startIdx) * stepMs;
      const t = setTimeout(() => {{
        if (!running) return;
        openItemAt(idx);
      }}, delay);
      timers.push(t);
    }}
  }}

  goBtn.addEventListener("click", startBatch);
  stopBtn.addEventListener("click", () => {{
    const remaining = items.length - nextIndex;
    clearTimers();
    if (nextIndex > 0 && remaining > 0) {{
      setStatus("Dihentikan di " + nextIndex + "/" + items.length + ". Klik Lanjutkan Sisa (" + remaining + ") untuk meneruskan.", "");
    }} else {{
      setStatus("Unduhan dihentikan. Klik Buka Semua untuk mengulang atau unduh satuan di tabel.", "");
    }}
  }});

  startBatch();
</script>
</body>
</html>"""
    components.html(runner_html, height=156)


def run_download_job(target_df: pd.DataFrame, file_type: str) -> None:
    progress_bar = st.progress(0.0)
    status_box = st.empty()
    zip_buffer = io.BytesIO()
    success_files: list[dict[str, Any]] = []
    download_map: dict[str, str] = dict(st.session_state.download_by_id)
    errors: list[str] = []

    total = len(target_df)
    with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as zip_file:
        for i, (_, row) in enumerate(target_df.iterrows()):
            nama_raw = str(row["Nama_Pegawai"])
            nama_safe = nama_raw.replace("/", "-")
            pid = str(row["ID_Pegawai"])
            status_box.info(f"Mengunduh ({i + 1}/{total}): {nama_raw}")

            params = {
                "tgl": row["Tanggal_Akhir"],
                "bulan": row["Bulan"],
                "tahun": row["Tahun"],
                "id_instansi": ID_INSTANSI,
                "id_pegawai": pid,
                "type": file_type,
            }

            try:
                response = requests.get(BASE_URL, params=params, timeout=30)
                if response.status_code == 200:
                    ext = "pdf" if file_type == "pdf" else "xls"
                    file_name = (
                        f"Laporan_{nama_safe}_{params['tgl']}-{params['bulan']}-{params['tahun']}.{ext}"
                    )
                    zip_file.writestr(file_name, response.content)
                    success_files.append({"name": file_name, "content": response.content, "id": pid})
                    download_map[pid] = ext.upper()
                    st.session_state.row_status[pid] = "Selesai"
                    st.session_state.row_error.pop(pid, None)
                else:
                    msg = f"HTTP {response.status_code}"
                    errors.append(f"{nama_raw} ({msg})")
                    st.session_state.row_status[pid] = "Gagal"
                    st.session_state.row_error[pid] = msg
            except Exception as exc:
                msg = type(exc).__name__
                errors.append(f"{nama_raw} ({msg})")
                st.session_state.row_status[pid] = "Gagal"
                st.session_state.row_error[pid] = msg

            progress_bar.progress((i + 1) / total)

    st.session_state.download_results = success_files
    st.session_state.download_by_id = download_map
    st.session_state.zip_data = zip_buffer.getvalue() if success_files else None
    st.session_state.zip_file_type = file_type
    st.session_state.last_run_errors = errors

    if errors and not success_files:
        status_box.error(f"Unduhan gagal ({len(errors)} pegawai). Periksa URL server atau ID Pegawai.")
    elif errors:
        status_box.warning(f"Selesai: {len(success_files)} berhasil, {len(errors)} gagal.")
    else:
        status_box.success(f"{len(success_files)} file {file_type.upper()} siap diunduh.")


def run_deduction_job(target_df: pd.DataFrame) -> None:
    progress_bar = st.progress(0.0)
    status_box = st.empty()
    raw_by_id: dict[str, list[dict[str, Any]]] = dict(st.session_state.raw_attendance)
    errors: list[str] = []

    total = len(target_df)
    for i, (_, row) in enumerate(target_df.iterrows()):
        nama_raw = str(row["Nama_Pegawai"])
        pid = str(row["ID_Pegawai"])
        status_box.info(f"Menghitung ({i + 1}/{total}): {nama_raw}")

        params = {
            "tgl": row["Tanggal_Akhir"],
            "bulan": str(row["Bulan"]).zfill(2),
            "tahun": row["Tahun"],
            "id_instansi": ID_INSTANSI,
            "id_pegawai": pid,
        }

        try:
            response = requests.get(BASE_URL, params=params, timeout=30)
            if response.status_code == 200:
                records = parse_attendance_html(response.text, nama_raw, pid)
                raw_by_id[pid] = records
                st.session_state.row_status[pid] = "Selesai"
                st.session_state.row_error.pop(pid, None)
            else:
                msg = f"HTTP {response.status_code}"
                errors.append(f"{nama_raw} ({msg})")
                st.session_state.row_status[pid] = "Gagal"
                st.session_state.row_error[pid] = msg
        except Exception as exc:
            msg = type(exc).__name__
            errors.append(f"{nama_raw} ({msg})")
            st.session_state.row_status[pid] = "Gagal"
            st.session_state.row_error[pid] = msg

        progress_bar.progress((i + 1) / total)

    st.session_state.raw_attendance = raw_by_id
    st.session_state.last_run_errors = errors

    if errors:
        status_box.warning(f"Selesai dengan {len(errors)} error.")
    else:
        status_box.success(f"Potongan selesai dihitung ({total} pegawai).")


def main() -> None:
    init_state()
    inject_styles()

    rules = {
        "mangkir_pct": float(st.session_state.get("rule_mangkir", 3.0)),
        "no_absen_pct": float(st.session_state.get("rule_no_absen", 1.5)),
        "telat_gt_120_pct": float(st.session_state.get("rule_telat_gt120", 1.5)),
        "telat_1_15_pct": float(st.session_state.get("rule_telat_1_15", 0.25)),
        "telat_16_60_pct": float(st.session_state.get("rule_telat_16_60", 0.50)),
        "telat_61_120_pct": float(st.session_state.get("rule_telat_61_120", 1.00)),
    }

    queue_df: pd.DataFrame | None = st.session_state.queue_df
    daily_details, employee_stats = compute_deductions(st.session_state.raw_attendance, rules)

    recap_excel_bytes: bytes | None = None
    recap_filename = "rekap_potongan_absen.xlsx"
    if queue_df is not None and employee_stats:
        first_row = queue_df.iloc[0]
        recap_filename = f"rekap_potongan_{first_row['Bulan']}-{first_row['Tahun']}.xlsx"
        recap_excel_bytes = build_recap_excel(queue_df, employee_stats, daily_details)

    # 1. Top Header Bar
    render_top_bar(
        queue_df=queue_df,
        has_errors=bool(st.session_state.last_run_errors),
        recap_excel_bytes=recap_excel_bytes,
        recap_filename=recap_filename,
    )

    # 2. Hero Summary Banner
    current_file_type = str(st.session_state.get("cfg_file_type", "pdf"))
    current_output_mode = str(st.session_state.get("cfg_output_mode", "Browser (Kantor)"))
    current_process_mode = str(st.session_state.get("cfg_process_mode", "Semua"))
    total_antrean = len(queue_df) if queue_df is not None else 0
    selected_count = (
        sum(1 for pid in queue_df["ID_Pegawai"].astype(str) if pid in st.session_state.selected_ids)
        if queue_df is not None
        else 0
    )
    if current_output_mode == "Browser (Kantor)":
        dl_count = len(st.session_state.browser_batch)
        dl_sub = "Siap Unduh" if dl_count > 0 else "Via Browser"
    else:
        dl_count = len(st.session_state.download_results)
        dl_sub = "Terunduh"
    render_hero(
        total_antrean=total_antrean,
        selected_count=selected_count,
        process_mode=current_process_mode,
        file_type=current_file_type,
        downloaded_count=dl_count,
        downloaded_sub=dl_sub,
        employee_stats=employee_stats,
    )

    # 3. Asymmetric 2-Column Workspace (5 : 7 split)
    col_left, col_right = st.columns([5, 7], gap="medium")

    with col_left:
        st.markdown('<span class="af-workspace-split af-marker-zero"></span>', unsafe_allow_html=True)
        with st.container(border=True):
            st.markdown('<span class="af-card-outer af-marker-zero"></span>', unsafe_allow_html=True)
            st.markdown(
                '<div class="af-card-head">'
                '<div class="af-card-title-group">'
                '<span class="af-card-icon" aria-hidden="true">'
                '<svg width="16" height="16" viewBox="0 0 20 20" fill="none" xmlns="http://www.w3.org/2000/svg">'
                '<path d="M10 13V4M10 4L6.5 7.5M10 4L13.5 7.5" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/>'
                '<path d="M4 13.5V15C4 15.8284 4.67157 16.5 5.5 16.5H14.5C15.3284 16.5 16 15.8284 16 15V13.5" stroke="currentColor" stroke-width="1.8" stroke-linecap="round"/>'
                "</svg></span>"
                '<h2 class="af-card-title">1. Data Pegawai</h2>'
                "</div></div>",
                unsafe_allow_html=True,
            )

            btn_col1, btn_col2 = st.columns(2, gap="small")
            with btn_col1:
                st.download_button(
                    label="Template .xlsx",
                    data=build_template_excel(),
                    file_name="template_absen.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                    key="btn_download_template",
                )
            with btn_col2:
                if st.button(
                    label="Data Contoh",
                    use_container_width=True,
                    key="btn_load_sample",
                ):
                    df_sample, _ = normalize_employee_df(pd.DataFrame(SAMPLE_TEMPLATE_DATA))
                    if df_sample is not None:
                        load_queue_data(df_sample, "Data Contoh")
                        st.rerun()

            uploaded_file = st.file_uploader(
                label="Unggah Excel pegawai",
                type=["xlsx", "xls"],
                label_visibility="collapsed",
                key=f"excel_uploader_{st.session_state.uploader_nonce}",
            )

            if uploaded_file is not None:
                sig = f"{uploaded_file.name}:{uploaded_file.size}"
                if st.session_state.last_upload_sig != sig:
                    try:
                        df_raw = pd.read_excel(uploaded_file)
                        df_norm, err = normalize_employee_df(df_raw)
                        st.session_state.last_upload_sig = sig
                        if err:
                            st.session_state.upload_error = err
                        elif df_norm is not None:
                            load_queue_data(df_norm, uploaded_file.name)
                            st.rerun()
                    except Exception as exc:
                        st.session_state.last_upload_sig = sig
                        st.session_state.upload_error = f"Excel gagal dibaca ({type(exc).__name__})."

            if st.session_state.upload_error:
                st.error(st.session_state.upload_error)

            st.markdown(
                '<div class="af-col-hint">'
                '<svg width="13" height="13" viewBox="0 0 16 16" fill="none" xmlns="http://www.w3.org/2000/svg" aria-hidden="true">'
                '<circle cx="8" cy="8" r="6.2" stroke="currentColor" stroke-width="1.5"/>'
                '<path d="M8 7.2V11.2M8 4.8H8.01" stroke="currentColor" stroke-width="1.6" stroke-linecap="round"/>'
                "</svg>"
                "<span>Nama_Pegawai &middot; ID_Pegawai &middot; Tanggal_Akhir &middot; Bulan &middot; Tahun</span>"
                "</div>",
                unsafe_allow_html=True,
            )

            if queue_df is not None and not queue_df.empty:
                sample_periods = sorted(
                    {f"{r['Bulan']}/{r['Tahun']}" for _, r in queue_df.iterrows()}
                )
                period_str = ", ".join(sample_periods[:2])
                if len(sample_periods) > 2:
                    period_str += f" (+{len(sample_periods) - 2})"
                ico_src = (
                    '<svg width="12" height="12" viewBox="0 0 16 16" fill="none" xmlns="http://www.w3.org/2000/svg" aria-hidden="true">'
                    '<path d="M4 2.5H9.5L12.5 5.5V13.5H4V2.5Z" stroke="currentColor" stroke-width="1.5" stroke-linejoin="round"/>'
                    "</svg>"
                )
                ico_cal = (
                    '<svg width="12" height="12" viewBox="0 0 16 16" fill="none" xmlns="http://www.w3.org/2000/svg" aria-hidden="true">'
                    '<rect x="2.5" y="3.5" width="11" height="10" rx="1.8" stroke="currentColor" stroke-width="1.5"/>'
                    '<path d="M2.5 6.8H13.5M5.5 2V4M10.5 2V4" stroke="currentColor" stroke-width="1.5" stroke-linecap="round"/>'
                    "</svg>"
                )
                st.markdown(
                    '<div class="af-meta-strip">'
                    f'<span class="af-meta-pill">{ico_src}{html.escape(str(st.session_state.queue_source))}</span>'
                    f'<span class="af-meta-pill">{ico_cal}{html.escape(period_str)}</span>'
                    "</div>",
                    unsafe_allow_html=True,
                )

    with col_right:
        with st.container(border=True):
            st.markdown('<span class="af-card-outer af-marker-zero"></span>', unsafe_allow_html=True)
            st.markdown(
                '<div class="af-card-head">'
                '<div class="af-card-title-group">'
                '<span class="af-card-icon af-card-icon--lime" aria-hidden="true">'
                '<svg width="16" height="16" viewBox="0 0 20 20" fill="none" xmlns="http://www.w3.org/2000/svg">'
                '<rect x="4" y="3" width="12" height="14" rx="2" stroke="currentColor" stroke-width="1.8"/>'
                '<path d="M7 7H13M7 10.5H10M7 13.5H13" stroke="currentColor" stroke-width="1.8" stroke-linecap="round"/>'
                "</svg></span>"
                '<h2 class="af-card-title">2. Rumus &amp; Proses</h2>'
                "</div>"
                '<span class="af-tag">Auto-Hitung</span>'
                "</div>",
                unsafe_allow_html=True,
            )

            r_col1, r_col2, r_col3 = st.columns(3, gap="small")
            with r_col1:
                with st.container(border=True):
                    st.markdown('<span class="af-card-inset af-marker-zero"></span>', unsafe_allow_html=True)
                    st.markdown('<div class="af-rule-label">Mangkir (%)</div>', unsafe_allow_html=True)
                    st.number_input(
                        "Mangkir (%)",
                        min_value=0.0,
                        max_value=100.0,
                        value=3.0,
                        step=0.25,
                        format="%.2f",
                        label_visibility="collapsed",
                        key="rule_mangkir",
                    )
                    st.markdown('<div class="af-rule-help">Hari kerja (M)</div>', unsafe_allow_html=True)

            with r_col2:
                with st.container(border=True):
                    st.markdown('<span class="af-card-inset af-marker-zero"></span>', unsafe_allow_html=True)
                    st.markdown('<div class="af-rule-label">Tdk Absen (%)</div>', unsafe_allow_html=True)
                    st.number_input(
                        "Tidak Absen (%)",
                        min_value=0.0,
                        max_value=100.0,
                        value=1.5,
                        step=0.25,
                        format="%.2f",
                        label_visibility="collapsed",
                        key="rule_no_absen",
                    )
                    st.markdown('<div class="af-rule-help">Masuk / Pulang</div>', unsafe_allow_html=True)

            with r_col3:
                with st.container(border=True):
                    st.markdown('<span class="af-card-inset af-marker-zero"></span>', unsafe_allow_html=True)
                    st.markdown('<div class="af-rule-label">Telat &gt;120m (%)</div>', unsafe_allow_html=True)
                    st.number_input(
                        "Telat lebih dari 120 menit (%)",
                        min_value=0.0,
                        max_value=100.0,
                        value=1.5,
                        step=0.25,
                        format="%.2f",
                        label_visibility="collapsed",
                        key="rule_telat_gt120",
                    )
                    st.markdown('<div class="af-rule-help">Maks. telat</div>', unsafe_allow_html=True)

            with st.expander("Tier Telat (1-15m · 16-60m · 61-120m)", expanded=False):
                t1, t2, t3 = st.columns(3, gap="small")
                with t1:
                    st.number_input(
                        "1-15m (%)",
                        min_value=0.0,
                        max_value=100.0,
                        value=0.25,
                        step=0.05,
                        format="%.2f",
                        key="rule_telat_1_15",
                    )
                with t2:
                    st.number_input(
                        "16-60m (%)",
                        min_value=0.0,
                        max_value=100.0,
                        value=0.50,
                        step=0.05,
                        format="%.2f",
                        key="rule_telat_16_60",
                    )
                with t3:
                    st.number_input(
                        "61-120m (%)",
                        min_value=0.0,
                        max_value=100.0,
                        value=1.00,
                        step=0.05,
                        format="%.2f",
                        key="rule_telat_61_120",
                    )

            cfg_col1, cfg_col2, cfg_col3 = st.columns([1.05, 1.75, 2.2], gap="small")
            with cfg_col1:
                file_type = st.selectbox(
                    "Format",
                    options=["pdf", "xls"],
                    format_func=lambda x: x.upper(),
                    key="cfg_file_type",
                )
            with cfg_col2:
                output_mode = st.selectbox(
                    "Metode",
                    options=["Browser (Kantor)", "Server (ZIP)"],
                    key="cfg_output_mode",
                )
            with cfg_col3:
                process_mode = st.radio(
                    "Target",
                    options=["Semua", "Terpilih"],
                    horizontal=True,
                    key="cfg_process_mode",
                )

            target_df = pd.DataFrame()
            if queue_df is not None and not queue_df.empty:
                if process_mode == "Terpilih":
                    target_df = queue_df[
                        queue_df["ID_Pegawai"].astype(str).isin(st.session_state.selected_ids)
                    ].reset_index(drop=True)
                else:
                    target_df = queue_df.reset_index(drop=True)

            can_run = not target_df.empty
            act_col1, act_col2 = st.columns(2, gap="small")
            with act_col1:
                run_dl = st.button(
                    label=f"Unduh {file_type.upper()} ({len(target_df)})" if can_run else f"Unduh {file_type.upper()}",
                    type="primary",
                    disabled=not can_run,
                    use_container_width=True,
                    key="btn_start_download",
                )
            with act_col2:
                st.markdown('<span class="af-btn-blue af-marker-zero"></span>', unsafe_allow_html=True)
                run_calc = st.button(
                    label=f"Hitung Potongan ({len(target_df)})" if can_run else "Hitung Potongan",
                    disabled=not can_run,
                    use_container_width=True,
                    key="btn_start_calc",
                )

            if queue_df is not None and not queue_df.empty and not can_run:
                st.warning("Centang minimal 1 pegawai di tabel bawah.")

            if run_dl and can_run:
                if output_mode == "Browser (Kantor)":
                    batch_items = [
                        {
                            "name": str(r["Nama_Pegawai"]),
                            "url": build_tekocak_url(r, file_type),
                        }
                        for _, r in target_df.iterrows()
                    ]
                    st.session_state.browser_batch = batch_items
                    st.session_state.browser_batch_type = file_type
                    st.session_state.browser_batch_nonce += 1
                    for _, r in target_df.iterrows():
                        pid = str(r["ID_Pegawai"])
                        st.session_state.row_status[pid] = "Siap Unduh"
                        st.session_state.row_error.pop(pid, None)
                    st.rerun()
                else:
                    st.session_state.browser_batch = []
                    run_download_job(target_df, file_type)
                    st.rerun()

            if run_calc and can_run:
                run_deduction_job(target_df)
                st.rerun()

    # 4. Full-Width Queue & Recap Card
    st.markdown('<div style="height:0.5rem;"></div>', unsafe_allow_html=True)
    with st.container(border=True):
        st.markdown('<span class="af-card-outer af-marker-zero"></span>', unsafe_allow_html=True)
        q_head_col, q_search_col, q_clear_col = st.columns([5.6, 3.2, 1.2], vertical_alignment="center")
        with q_head_col:
            count_pill = (
                f'<span class="af-count-tag">{len(queue_df)}</span>'
                if queue_df is not None and not queue_df.empty
                else ""
            )
            st.markdown(
                '<div class="af-card-title-group">'
                '<h2 class="af-card-title">Antrean &amp; Rekap</h2>'
                f"{count_pill}"
                "</div>",
                unsafe_allow_html=True,
            )
        with q_search_col:
            search_query = st.text_input(
                "Cari pegawai",
                placeholder="Cari nama / ID...",
                label_visibility="collapsed",
                key="queue_search",
            )
        with q_clear_col:
            st.markdown('<span class="af-btn-danger af-marker-zero"></span>', unsafe_allow_html=True)
            if st.button(
                "Reset",
                disabled=queue_df is None or queue_df.empty,
                use_container_width=True,
                key="btn_clear_queue",
            ):
                reset_workspace_data()
                st.rerun()

        if queue_df is None or queue_df.empty:
            st.markdown(
                '<div class="af-empty-state">'
                '<span class="af-empty-ico" aria-hidden="true">'
                '<svg width="18" height="18" viewBox="0 0 20 20" fill="none" xmlns="http://www.w3.org/2000/svg">'
                '<rect x="3" y="4" width="14" height="12" rx="2" stroke="currentColor" stroke-width="1.7"/>'
                '<path d="M3 8.5H17M8.5 8.5V16" stroke="currentColor" stroke-width="1.7"/>'
                "</svg></span>"
                '<p class="af-empty-title">Belum ada data pegawai</p>'
                '<p class="af-empty-desc">Unggah Excel atau klik Data Contoh.</p>'
                "</div>",
                unsafe_allow_html=True,
            )
        else:
            if output_mode == "Browser (Kantor)" and st.session_state.browser_batch:
                render_browser_batch_runner(
                    batch_items=st.session_state.browser_batch,
                    file_type=st.session_state.browser_batch_type,
                    nonce=st.session_state.browser_batch_nonce,
                )

            if st.session_state.last_run_errors:
                with st.expander(f"Error ({len(st.session_state.last_run_errors)})", expanded=False):
                    for err_item in st.session_state.last_run_errors:
                        st.markdown(f"- {err_item}")

            query_clean = search_query.strip().lower()
            if query_clean:
                mask = (
                    queue_df["Nama_Pegawai"].astype(str).str.lower().str.contains(query_clean, na=False)
                    | queue_df["ID_Pegawai"].astype(str).str.lower().str.contains(query_clean, na=False)
                )
                df_filtered = queue_df[mask].reset_index(drop=True)
            else:
                df_filtered = queue_df.reset_index(drop=True)

            if df_filtered.empty:
                st.markdown(
                    '<div class="af-empty-state">'
                    f'<p class="af-empty-title">Tidak ditemukan: "{html.escape(search_query)}"</p>'
                    '<p class="af-empty-desc">Kosongkan pencarian untuk menampilkan semua data.</p>'
                    "</div>",
                    unsafe_allow_html=True,
                )
            else:
                if process_mode == "Terpilih":
                    sel_c1, sel_c2, sel_c3 = st.columns([1.8, 1.8, 6.4], vertical_alignment="center")
                    with sel_c1:
                        if st.button("Pilih Semua", use_container_width=True, key="btn_select_all"):
                            st.session_state.selected_ids = set(queue_df["ID_Pegawai"].astype(str).tolist())
                            st.rerun()
                    with sel_c2:
                        if st.button("Hapus Pilihan", use_container_width=True, key="btn_unselect_all"):
                            st.session_state.selected_ids = set()
                            st.rerun()
                    with sel_c3:
                        st.caption(f"{len(st.session_state.selected_ids)} / {len(queue_df)} dipilih")

                    editor_df = df_filtered.copy()
                    editor_df.insert(
                        0,
                        "Pilih",
                        editor_df["ID_Pegawai"].astype(str).isin(st.session_state.selected_ids),
                    )
                    editor_df["Periode"] = (
                        editor_df["Tanggal_Akhir"] + "/" + editor_df["Bulan"] + "/" + editor_df["Tahun"]
                    )
                    editor_df["Potongan (%)"] = editor_df["ID_Pegawai"].astype(str).map(
                        lambda pid: employee_stats[pid]["total_potongan"] if pid in employee_stats else None
                    )
                    editor_df["Status"] = editor_df["ID_Pegawai"].astype(str).map(
                        lambda pid: st.session_state.row_status.get(pid, "Menunggu")
                    )
                    editor_df["File"] = editor_df.apply(
                        lambda r: build_tekocak_url(r, file_type), axis=1
                    )

                    editor_cols = ["Pilih", "Nama_Pegawai", "ID_Pegawai", "Periode", "Potongan (%)", "Status"]
                    disabled_cols = ["Nama_Pegawai", "ID_Pegawai", "Periode", "Potongan (%)", "Status"]
                    col_cfg: dict[str, Any] = {
                        "Pilih": st.column_config.CheckboxColumn("Pilih", default=True),
                        "Nama_Pegawai": st.column_config.TextColumn("Pegawai"),
                        "ID_Pegawai": st.column_config.TextColumn("ID"),
                        "Periode": st.column_config.TextColumn("Periode"),
                        "Potongan (%)": st.column_config.NumberColumn("Potongan", format="%.2f%%"),
                        "Status": st.column_config.TextColumn("Status"),
                    }
                    if output_mode == "Browser (Kantor)":
                        editor_cols.append("File")
                        disabled_cols.append("File")
                        col_cfg["File"] = st.column_config.LinkColumn(
                            "File",
                            display_text=f"Unduh {file_type.upper()}",
                        )

                    edited = st.data_editor(
                        editor_df[editor_cols],
                        use_container_width=True,
                        hide_index=True,
                        disabled=disabled_cols,
                        column_config=col_cfg,
                        key="selective_table_editor",
                    )

                    updated_selected = set(st.session_state.selected_ids)
                    for _, erow in edited.iterrows():
                        pid = str(erow["ID_Pegawai"])
                        if bool(erow["Pilih"]):
                            updated_selected.add(pid)
                        else:
                            updated_selected.discard(pid)
                    if updated_selected != st.session_state.selected_ids:
                        st.session_state.selected_ids = updated_selected
                        st.rerun()
                else:
                    render_recap_table(
                        df_filtered=df_filtered,
                        employee_stats=employee_stats,
                        download_by_id=st.session_state.download_by_id,
                        row_status=st.session_state.row_status,
                        row_error=st.session_state.row_error,
                        output_mode=output_mode,
                        file_type=file_type,
                    )

            if output_mode == "Server (ZIP)" and st.session_state.download_results:
                st.markdown('<div style="height:0.6rem;"></div>', unsafe_allow_html=True)
                dl_type = st.session_state.zip_file_type
                st.download_button(
                    label=f"Unduh ZIP ({len(st.session_state.download_results)} {dl_type.upper()})",
                    data=st.session_state.zip_data,
                    file_name=f"Laporan_Absen_{dl_type}.zip",
                    mime="application/zip",
                    use_container_width=True,
                    key="btn_download_zip_all",
                )

            if st.session_state.raw_attendance:
                st.markdown('<div style="height:0.5rem;"></div>', unsafe_allow_html=True)
                if daily_details:
                    df_detail_view = pd.DataFrame(daily_details)
                    if query_clean:
                        df_detail_view = df_detail_view[
                            df_detail_view["Nama"].str.lower().str.contains(query_clean, na=False)
                            | df_detail_view["ID_Pegawai"].str.lower().str.contains(query_clean, na=False)
                        ]
                    with st.expander(f"Rincian Harian ({len(df_detail_view)})", expanded=False):
                        st.dataframe(
                            df_detail_view[["Nama", "Tanggal", "Hari", "Potongan (%)", "Alasan"]],
                            use_container_width=True,
                            hide_index=True,
                        )
                else:
                    st.success("0% potongan untuk semua pegawai yang diproses.")

                if recap_excel_bytes is not None:
                    st.download_button(
                        label="Unduh Rekap Excel (.xlsx)",
                        data=recap_excel_bytes,
                        file_name=recap_filename,
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        use_container_width=True,
                        key="bottom_export_recap",
                    )


if __name__ == "__main__":
    main()
