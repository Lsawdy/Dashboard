import os
import hashlib
import json
import sqlite3
from datetime import datetime

import plotly.graph_objects as go
import streamlit as st
import streamlit.components.v1 as components
from plotly.subplots import make_subplots

from dashboard_backend import (
    IDR_M,
    apply_filters,
    build_action_recommendations,
    build_budget_variance_explanation,
    build_category_summary,
    build_data_quality_checks,
    build_dataset_specific_insights,
    build_executive_summary,
    build_lvp_parent,
    build_margin_table,
    build_management_decision_summary,
    build_po_bridge,
    build_po_summary,
    build_po_validation,
    build_project_profile,
    build_priority_table,
    build_project_insights,
    build_share_payload,
    build_type_summary,
    compute_metrics,
    format_idr,
    load_file,
    load_po_data,
    short_label,
    style_table,
)


APP_DIR = os.path.dirname(__file__)
HISTORY_DB = os.environ.get("KTT_HISTORY_DB", os.path.join(APP_DIR, "dashboard_upload_history.sqlite"))
INSIGHT_WORKBOOK_PATH = os.path.join(
    APP_DIR,
    "outputs",
    "costing_krebet_categorized",
    "Costing_Krebet_Categorized.xlsx",
)
ACTION_TRACKER_PATH = os.path.join(APP_DIR, "dashboard_action_tracker.json")

ACTION_STATUS_OPTIONS = [
    "Belum Dicek",
    "Perlu Konfirmasi",
    "Sedang Diproses",
    "Menunggu Dokumen",
    "Selesai",
]

ACTION_STATUS_LABELS = {
    "Belum Dicek": "🟧 Belum Dicek",
    "Perlu Konfirmasi": "🟨 Perlu Konfirmasi",
    "Sedang Diproses": "🟦 Sedang Diproses",
    "Menunggu Dokumen": "🟪 Menunggu Dokumen",
    "Selesai": "🟩 Selesai",
}

DISPLAY_CATEGORY_NAMES = {
    "MVP": "2 Unit Panel MVP 6,6KV",
    "LVP": "2 Unit Panel LVP 65kA, 4Pole",
}

KAT_COLOR = {
    "MVP": "#1f618d",
    "LVP": "#7d3c98",
    "Pekerjaan Jasa": "#1e8449",
    "Others": "#af601a",
    "Chiller Plant Control": "#117864",
    "Cooling Tower Control": "#2874a6",
    "Cabling System": "#7d3c98",
    "Service & Engineering": "#2e86c1",
    "Uncategorized": "#7f8c8d",
    "General": "#99a3a4",
}

LAYOUT_BASE = dict(
    plot_bgcolor="white",
    paper_bgcolor="white",
    font=dict(family="Segoe UI, Arial, sans-serif", size=14, color="#22313F"),
)

AX = dict(
    gridcolor="#E5EAF0",
    gridwidth=1,
    zeroline=False,
    tickfont=dict(size=13, color="#34495E"),
    title_font=dict(size=14, color="#1B2631"),
)

LEGEND_STYLE = dict(
    orientation="h",
    y=1.16,
    x=0,
    xanchor="left",
    font=dict(size=13, color="#1B2631"),
    bgcolor="rgba(255,255,255,0.94)",
    bordercolor="#D6DBDF",
    borderwidth=1,
)


def set_page():
    st.set_page_config(
        page_title="PT KRESNA KARYA TEKNOLOGI",
        page_icon="Logo KTT.png",
        layout="wide",
        initial_sidebar_state="expanded",
    )


def init_history_db():
    with sqlite3.connect(HISTORY_DB) as conn:
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS upload_history (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                uploaded_at TEXT NOT NULL,
                uploaded_by TEXT,
                file_name TEXT NOT NULL,
                file_hash TEXT NOT NULL,
                rows_total INTEGER,
                rows_finance INTEGER,
                rows_scope INTEGER,
                total_budget REAL,
                total_actual REAL,
                total_sales REAL,
                budget_gap REAL,
                margin_value REAL,
                margin_pct REAL
            )
            """
        )
        conn.commit()


def save_upload_history(file_name, file_bytes, df_all, df_fin, df_scope):
    init_history_db()
    metrics = compute_metrics(df_fin, df_scope)
    file_hash = hashlib.sha256(file_bytes).hexdigest()
    uploaded_by = "internal_user"
    with sqlite3.connect(HISTORY_DB) as conn:
        conn.execute(
            """
            INSERT INTO upload_history (
                uploaded_at, uploaded_by, file_name, file_hash, rows_total, rows_finance,
                rows_scope, total_budget, total_actual, total_sales, budget_gap,
                margin_value, margin_pct
            )
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                uploaded_by,
                file_name,
                file_hash,
                int(len(df_all)),
                int(len(df_fin)),
                int(len(df_scope)),
                float(metrics["total_bp"]),
                float(metrics["total_act"]),
                float(metrics["total_up"]),
                float(metrics["budget_gap"]),
                float(metrics["margin_value"]),
                float(metrics["margin_pct"]),
            ),
        )
        conn.commit()


def load_upload_history(limit=30):
    init_history_db()
    query = """
        SELECT uploaded_at, uploaded_by, file_name, rows_total, rows_finance, rows_scope,
               total_budget, total_actual, total_sales, budget_gap, margin_value, margin_pct
        FROM upload_history
        ORDER BY id DESC
        LIMIT ?
    """
    with sqlite3.connect(HISTORY_DB) as conn:
        return __import__("pandas").read_sql_query(query, conn, params=(limit,))


def get_insight_workbook():
    if not os.path.exists(INSIGHT_WORKBOOK_PATH):
        return None, None
    try:
        with open(INSIGHT_WORKBOOK_PATH, "rb") as workbook_file:
            return os.path.basename(INSIGHT_WORKBOOK_PATH), workbook_file.read()
    except OSError:
        return None, None


def inject_css():
    st.markdown(
        """
        <style>
        .stApp {background:#F4F7FB;}
        .main .block-container {padding-top:.8rem;padding-bottom:1.7rem;max-width:1420px;}
        section[data-testid="stSidebar"]{background:linear-gradient(180deg,#0D1B2A,#16324F);}
        section[data-testid="stSidebar"] *{color:#EAF4FB!important;}
        section[data-testid="stSidebar"] hr{border-color:#36526D!important;}
        .js-plotly-plot .plotly .modebar{display:none!important;}
        .hero{
            background:linear-gradient(120deg,#0D1B2A,#1A5276 55%,#0E6655);
            border-radius:18px;padding:20px 24px;margin-bottom:16px;
            box-shadow:0 10px 30px rgba(0,0,0,.12);
        }
        .hero h1{color:#fff;margin:0;font-size:26px;font-weight:900;line-height:1.15;}
        .hero p{color:#D6EAF8;margin:8px 0 0;font-size:14px;line-height:1.6;}
        .section-label{
            margin:8px 0 9px;font-size:13px;font-weight:900;color:#4B5D70;
            text-transform:uppercase;letter-spacing:.7px;
        }
        .kpi{
            background:#fff;border-radius:16px;padding:16px 18px;border-top:6px solid #2471A3;
            box-shadow:0 6px 18px rgba(0,0,0,.06);min-height:122px;margin-bottom:10px;
            display:flex;flex-direction:column;justify-content:space-between;
        }
        .kpi.blue{border-top-color:#1A5276;}
        .kpi.green{border-top-color:#1A7A4A;}
        .kpi.red{border-top-color:#A93226;}
        .kpi.orange{border-top-color:#B7540A;}
        .kpi.purple{border-top-color:#6C3483;}
        .kpi.teal{border-top-color:#0E6655;}
        .kpi.gray{border-top-color:#616A6B;}
        .kpi.yellow{border-top-color:#B7950B;}
        .kpi-lbl{font-size:13px;color:#4B5D70;font-weight:900;text-transform:uppercase;letter-spacing:.5px;line-height:1.35;}
        .kpi-val{font-size:25px;font-weight:900;color:#17202A;margin:8px 0 4px;line-height:1.1;}
        .kpi-sub{font-size:13px;color:#566573;line-height:1.55;}
        .info-box{
            background:#fff;border-radius:14px;padding:18px 20px;border-left:6px solid #1A5276;
            box-shadow:0 4px 14px rgba(0,0,0,.05);margin-bottom:12px;
        }
        .info-title{font-size:15px;font-weight:900;color:#1C2833;margin-bottom:6px;}
        .info-value{font-size:23px;font-weight:900;color:#1C2833;margin-bottom:6px;}
        .info-body{font-size:14.5px;color:#566573;line-height:1.8;}
        .abox{
            border-radius:12px;padding:14px 16px;border-left:5px solid;margin:6px 0;font-size:15px;line-height:1.7;
        }
        .abox-ok{background:#EAFAF1;border-color:#1E8449;color:#145A32;}
        .abox-warn{background:#FEF5E7;border-color:#D35400;color:#7E5109;}
        .abox-err{background:#FDEDEC;border-color:#C0392B;color:#7B241C;}
        .abox-info{background:#EBF5FB;border-color:#2471A3;color:#154360;}
        .abox-yellow{background:#FEF9E7;border-color:#B7950B;color:#7D6608;}
        .section-title{
            font-size:20px;font-weight:900;color:#1C2833;border-left:5px solid #1A5276;
            padding-left:10px;margin:18px 0 10px;
        }
        .section-title.red{border-left-color:#A93226;}
        .section-title.green{border-left-color:#1A7A4A;}
        .section-title.orange{border-left-color:#B7540A;}
        .section-title.purple{border-left-color:#6C3483;}
        .section-title.teal{border-left-color:#0E6655;}
        .section-title.yellow{border-left-color:#B7950B;}
        .status-card{
            background:#fff;border-radius:14px;padding:16px 18px;box-shadow:0 4px 14px rgba(0,0,0,.05);
            border-left:6px solid #1A5276;margin-bottom:12px;
        }
        .status-card h4{margin:0 0 6px;font-size:15px;font-weight:900;color:#1C2833;}
        .status-card p{margin:0;font-size:14px;color:#566573;line-height:1.75;}
        .data-tag{
            display:inline-block;padding:5px 10px;border-radius:999px;font-size:11px;font-weight:800;
            background:#EAF2F8;color:#1A5276;margin-right:6px;margin-bottom:6px;
        }
        .upload-top{
            background:white;border:2px dashed #85C1E9;border-bottom:none;border-radius:18px 18px 0 0;
            padding:30px 28px 22px;text-align:center;box-shadow:0 4px 20px rgba(0,0,0,.06);
        }
        div[data-testid="stFileUploader"]{
            background:white!important;border:2px dashed #85C1E9!important;border-top:none!important;
            border-radius:0 0 18px 18px!important;box-shadow:0 4px 20px rgba(0,0,0,.06)!important;
            padding:10px 24px 28px!important;margin-top:-4px!important;
        }
        div[data-testid="stFileUploaderDropzone"]{
            border:none!important;background:transparent!important;padding-top:8px!important;
        }
        div[data-testid="stFileUploaderDropzoneInstructions"] span{
            font-size:15px!important;font-weight:700!important;color:#34495E!important;
        }
        div[data-testid="stFileUploaderDropzoneInstructions"] small{
            font-size:13px!important;color:#7F8C8D!important;
        }
        div[data-testid="stFileUploader"] button{
            background:#1A5276!important;color:white!important;border-radius:10px!important;
            padding:9px 28px!important;font-size:14px!important;font-weight:800!important;
            border:none!important;margin-top:6px!important;
        }
        div[data-testid="stFileUploader"] button:hover{background:#154360!important;}
        .sb-up div[data-testid="stFileUploader"]{
            background:rgba(255,255,255,.07)!important;border:1.5px dashed #4A7A9B!important;
            border-radius:10px!important;padding:10px 12px 14px!important;margin-top:0!important;box-shadow:none!important;
        }
        .sb-up div[data-testid="stFileUploaderDropzoneInstructions"] span{
            font-size:13px!important;color:#D6EAF8!important;
        }
        .sb-up div[data-testid="stFileUploader"] button{
            background:#1A5276!important;color:white!important;border-radius:8px!important;
            padding:6px 16px!important;font-size:12px!important;font-weight:700!important;border:none!important;
        }
        .stTabs [data-baseweb="tab"]{font-size:14px;font-weight:800;padding:11px 13px;color:#1C2833!important;}
        div[data-testid="stMetric"]{
            background:#fff;border:1px solid #E5E8EC;border-radius:14px;padding:14px 16px;box-shadow:0 2px 10px rgba(0,0,0,.04);
        }
        div[data-testid="stMetricLabel"] p{font-size:14px!important;font-weight:800!important;color:#5D6D7E!important;}
        div[data-testid="stMetricValue"]{font-size:24px!important;font-weight:900!important;color:#1B2631!important;}
        div[data-testid="stMetricDelta"]{font-size:14px!important;font-weight:700!important;}
        .footer-note{text-align:center;padding:22px 0 8px;border-top:1px solid #E5E8EC;margin-top:24px;color:#7B8A8B;font-size:13px;}
        .js-plotly-plot .plotly .legend text{fill:#1B2631!important;}
        .js-plotly-plot .plotly .legendtitletext{fill:#1B2631!important;}
        .js-plotly-plot .plotly .xtick text,
        .js-plotly-plot .plotly .ytick text,
        .js-plotly-plot .plotly .gtitle,
        .js-plotly-plot .plotly .ytitle,
        .js-plotly-plot .plotly .xtitle{fill:#1B2631!important;}
        </style>
        """,
        unsafe_allow_html=True,
    )


def info_box(title, value, body, tone="blue"):
    border = {
        "blue": "#1A5276",
        "green": "#1A7A4A",
        "red": "#A93226",
        "orange": "#B7540A",
        "yellow": "#B7950B",
        "purple": "#6C3483",
        "teal": "#0E6655",
    }.get(tone, "#1A5276")
    return (
        f"<div class='info-box' style='border-left-color:{border}'>"
        f"<div class='info-title'>{title}</div>"
        f"<div class='info-value'>{value}</div>"
        f"<div class='info-body'>{body}</div>"
        f"</div>"
    )


def kpi(label, value, sub="", color="blue"):
    extra = f" {color}" if color != "blue" else ""
    return (
        f"<div class='kpi{extra}'>"
        f"<div class='kpi-lbl'>{label}</div>"
        f"<div class='kpi-val'>{value}</div>"
        f"<div class='kpi-sub'>{sub}</div>"
        f"</div>"
    )


def alert_box(text, kind="info"):
    prefix = {
        "ok": "<b>Status:</b>",
        "warn": "<b>Perhatian:</b>",
        "err": "<b>Risiko:</b>",
        "info": "<b>Informasi:</b>",
        "yellow": "<b>Catatan:</b>",
    }.get(kind, "<b>Informasi:</b>")
    return f"<div class='abox abox-{kind}'>{prefix} {text}</div>"


def section_title(text, tone=""):
    tone_class = f" {tone}" if tone else ""
    st.markdown(f"<div class='section-title{tone_class}'>{text}</div>", unsafe_allow_html=True)


def render_live_datetime(mode="full"):
    compact = mode == "compact"
    now = datetime.now()
    height = 142 if compact else 132
    padding = "12px 14px" if compact else "16px 18px"
    title_size = "10px" if compact else "12px"
    time_size = "22px" if compact else "28px"
    date_size = "12px" if compact else "14px"
    zone_size = "11px" if compact else "12px"
    subtitle = "Local time" if compact else "Local time based on viewer location"
    fallback_time = now.strftime("%H:%M:%S")
    fallback_date = now.strftime("%A, %d %B %Y")
    fallback_zone = "Detecting local timezone..." if not compact else "Detecting timezone..."
    html = f"""
    <div id="live-clock-card" style="
        background: linear-gradient(135deg, #0D1B2A, #1A5276 60%, #117A65);
        border-radius: 16px;
        padding: {padding};
        color: #FFFFFF;
        box-shadow: 0 6px 18px rgba(0,0,0,.10);
        font-family: 'Segoe UI', Arial, sans-serif;
        min-height: {height - 16}px;
    ">
        <div style="font-size:{title_size};font-weight:800;letter-spacing:.7px;text-transform:uppercase;color:#D6EAF8;">
            {subtitle}
        </div>
        <div id="live-clock-time" style="font-size:{time_size};font-weight:900;line-height:1.1;margin:8px 0 4px;">{fallback_time}</div>
        <div id="live-clock-date" style="font-size:{date_size};font-weight:700;color:#EAF4FB;line-height:1.45;">{fallback_date}</div>
        <div id="live-clock-zone" style="font-size:{zone_size};font-weight:700;color:#BFD7EA;line-height:1.35;margin-top:4px;word-break:break-word;">{fallback_zone}</div>
    </div>
    <script>
    const updateClock = () => {{
        try {{
        const now = new Date();
        const locale = navigator.language || 'id-ID';
        const tz = Intl.DateTimeFormat().resolvedOptions().timeZone || 'Local Time';
        const timeFmt = new Intl.DateTimeFormat(locale, {{
            hour: '2-digit',
            minute: '2-digit',
            second: '2-digit',
            hour12: false
        }});
        const dateFmt = new Intl.DateTimeFormat(locale, {{
            weekday: 'long',
            day: '2-digit',
            month: 'long',
            year: 'numeric'
        }});
        const offsetMinutes = -now.getTimezoneOffset();
        const sign = offsetMinutes >= 0 ? '+' : '-';
        const absMinutes = Math.abs(offsetMinutes);
        const offsetHours = String(Math.floor(absMinutes / 60)).padStart(2, '0');
        const offsetMins = String(absMinutes % 60).padStart(2, '0');
        const fullZoneLabel = `${{tz.replace(/_/g, ' ')}} | UTC${{sign}}${{offsetHours}}:${{offsetMins}}`;
        const compactZoneLabel = `UTC${{sign}}${{offsetHours}}:${{offsetMins}}`;
        const timeEl = document.getElementById('live-clock-time');
        const dateEl = document.getElementById('live-clock-date');
        const zoneEl = document.getElementById('live-clock-zone');
        if (timeEl) timeEl.textContent = timeFmt.format(now).split('.').join(':');
        if (dateEl) dateEl.textContent = dateFmt.format(now);
        if (zoneEl) zoneEl.textContent = {str(compact).lower()} ? compactZoneLabel : fullZoneLabel;
        }} catch (err) {{
            console.error('Clock component failed to initialize', err);
        }}
    }};
    updateClock();
    setInterval(updateClock, 1000);
    </script>
    """
    components.html(html, height=height, scrolling=False)


@st.cache_data(show_spinner="Memuat data...")
def cached_load_file(file_bytes):
    return load_file(file_bytes)


@st.cache_data(show_spinner="Membaca data PO...")
def cached_load_po(file_bytes):
    return load_po_data(file_bytes)


def render_sidebar():
    with st.sidebar:
        logo_path = os.path.join(APP_DIR, "Logo KTT.png")
        st.markdown("<div style='text-align:center;padding-top:12px'>", unsafe_allow_html=True)
        if os.path.exists(logo_path):
            c1, c2, c3 = st.columns([1, 2, 1])
            with c2:
                st.image(logo_path, width=190)
        st.markdown(
            """
            <div style='text-align:center;margin-top:-24px'>
                <div style='font-size:20px;font-weight:900;color:#EAF4FB;line-height:1.2'>PT KRESNA KARYA TEKNOLOGI</div>
            </div>
            """,
            unsafe_allow_html=True,
        )
        render_live_datetime("compact")
        st.markdown("<hr style='margin:12px 0'>", unsafe_allow_html=True)
        has_data = "df_all" in st.session_state

        if has_data:
            df_fin_sb = st.session_state["df_fin"]
            st.markdown("**Filter Data**")
            category_options = ["Semua"] + sorted(get_display_category(df_fin_sb).dropna().unique().tolist())
            status_options = sorted(df_fin_sb["Klasifikasi"].dropna().unique().tolist())
            ket_options = ["Semua"] + sorted([k for k in df_fin_sb["Ket"].unique().tolist() if k not in ("NAN", "nan", "<NA>")])
            category = st.selectbox("Kategori", category_options, key="k_category")
            classifications = st.multiselect("Klasifikasi", status_options, default=status_options, key="k_status")
            ket = st.selectbox("Status KET", ket_options, key="k_ket")
            st.markdown("<hr>", unsafe_allow_html=True)
            show_scope = st.toggle("Tampilkan komponen sepaket", True, key="k_scope")
        else:
            category = "Semua"
            classifications = []
            ket = "Semua"
            show_scope = True

        st.markdown(
            """
            <div style='font-size:11px;color:#D6EAF8;line-height:1.9'>
                <b>Panduan warna tabel:</b><br>
                Ungu: Komponen Sepaket<br>
                Merah: Overbudget<br>
                Hijau: Saving / Surplus<br>
                Oranye: Biaya Tak Terencana<br>
                Biru: Belum Terealisasi
            </div>
            """,
            unsafe_allow_html=True,
        )
        return category, classifications, ket, show_scope


def drop_dashboard_headers(df_all):
    data = df_all.copy()
    category_display = get_display_category(data).fillna("").astype(str).str.strip()
    canonical_display = data["Kategori"].fillna("").astype(str).str.strip().replace(DISPLAY_CATEGORY_NAMES)
    desc = data["Deskripsi"].fillna("").astype(str).str.strip()
    header_like_mask = (
        (desc.eq(category_display) | desc.eq(canonical_display))
        & data["Ext_BP"].fillna(0).eq(0)
        & data["Ext_Actual"].fillna(0).eq(0)
        & data["Ext_Unit_Price"].fillna(0).eq(0)
    )
    return data.loc[~header_like_mask].copy()


def store_dataset(df_all, file_name, po_data=None):
    df_all = drop_dashboard_headers(df_all)
    st.session_state["df_all"] = df_all
    st.session_state["df_fin"] = df_all[df_all["Tipe_Item"].isin(["Item Satuan", "Item Sepaket"])].copy()
    st.session_state["df_scope"] = df_all[df_all["Tipe_Item"] == "Komponen Sepaket"].copy()
    st.session_state["po_data"] = po_data if po_data is not None else None
    st.session_state["file_name"] = file_name
    reset_action_tracker(file_name)
    return df_all


def render_upload_page():
    left, center, right = st.columns([1, 2, 1])
    with center:
        st.markdown("<div style='margin-top:52px'>", unsafe_allow_html=True)
        logo_path = os.path.join(APP_DIR, "Logo KTT.png")
        if os.path.exists(logo_path):
            a, b, c = st.columns([1, 1, 1])
            with b:
                st.image(logo_path, width=120)
        st.markdown(
            """
            <div style='text-align:center;margin:16px 0 22px'>
                <div style='font-size:28px;font-weight:900;color:#1C2833'>Project Costing Dashboard</div>
                <div style='font-size:15px;color:#5D6D7E;margin-top:6px'>Unggah file costing proyek untuk menampilkan ringkasan anggaran, realisasi biaya, margin, dan area tindak lanjut secara terstruktur.</div>
            </div>
            """,
            unsafe_allow_html=True,
        )
        st.markdown(
            """
            <div class='upload-top'>
                <div style='font-size:20px;font-weight:800;color:#1A5276;margin-bottom:8px'>Upload File Excel Project</div>
                <div style='font-size:14px;color:#5D6D7E;line-height:1.8'>
                    Tarik file atau pilih file <b>.xlsx</b> proyek dari komputer Anda.<br>
                    Sistem akan membaca file mentah, menyesuaikan struktur datanya untuk kebutuhan dashboard, lalu langsung menampilkan hasil analisis tanpa perlu membuat file baru secara manual.
                </div>
            </div>
            """,
            unsafe_allow_html=True,
        )
        uploaded = st.file_uploader("Upload file costing project", type=["xlsx"], key="main_upload", label_visibility="collapsed")
        if uploaded is not None:
            with st.spinner("Memproses file..."):
                cached_load_file.clear()
                cached_load_po.clear()
                file_bytes = uploaded.getvalue()
                df_all = cached_load_file(file_bytes)
                po_data = cached_load_po(file_bytes)
                file_name = uploaded.name.replace(".xlsx", "").replace("_", " ").title()
                df_all = store_dataset(df_all, file_name, po_data)
                save_upload_history(
                    file_name,
                    file_bytes,
                    df_all,
                    st.session_state["df_fin"],
                    st.session_state["df_scope"],
                )
            st.rerun()
        st.markdown(
            "<div style='text-align:center;margin-top:18px;font-size:12px;color:#AAB7B8'>Powered by Starup Vision Technology Integrator</div>",
            unsafe_allow_html=True,
        )
    st.stop()


def render_header(file_name):
    main_col, time_col, action_col, btn_col = st.columns([4.2, 1.7, 1.1, 1])
    with main_col:
        st.markdown(
            f"""
            <div class='hero'>
                <h1>{file_name}</h1>
                <p>
                    Dashboard ini menyajikan ringkasan posisi anggaran, realisasi biaya, margin, serta prioritas tindak lanjut
                    untuk membantu evaluasi kinerja biaya proyek dan mendukung pengambilan keputusan manajemen secara lebih cepat dan terarah.
                </p>
            </div>
            """,
            unsafe_allow_html=True,
        )
    with time_col:
        st.markdown("<div style='margin-top:12px'></div>", unsafe_allow_html=True)
        render_live_datetime("full")
    with action_col:
        st.markdown("<div style='margin-top:16px'></div>", unsafe_allow_html=True)
        if "df_fin" in st.session_state and "df_scope" in st.session_state:
            df = st.session_state["df_fin"].copy()
            metrics = compute_metrics(df, st.session_state["df_scope"])
            summary_text = build_executive_summary(file_name, df, metrics)
            st.download_button(
                "Download Ringkasan",
                summary_text.encode("utf-8"),
                file_name=f"{file_name.replace(' ', '_').lower()}_executive_summary.txt",
                mime="text/plain",
                use_container_width=True,
            )
    with btn_col:
        st.markdown("<div style='margin-top:16px'></div>", unsafe_allow_html=True)
        if st.button("Ganti File", use_container_width=True):
            for key in ["df_all", "df_fin", "df_scope", "po_data", "file_name", "processed_preview", "show_processed_notice"]:
                st.session_state.pop(key, None)
            st.rerun()


def render_kpis(df, df_fin, df_scope, metrics):
    st.markdown("<div class='section-label'>Angka Utama Proyek</div>", unsafe_allow_html=True)
    c1, c2, c3, c4, c5 = st.columns(5)
    c1.markdown(kpi("Total Budget", format_idr(metrics["total_bp"]), "Biaya yang direncanakan", "blue"), unsafe_allow_html=True)
    c2.markdown(
        kpi(
            "Total Actual",
            format_idr(metrics["total_act"]),
            f"Pemakaian budget {metrics['utilization']:.1f}%",
            "red" if metrics["utilization"] > 100 else "green",
        ),
        unsafe_allow_html=True,
    )
    c3.markdown(kpi("Harga Jual", format_idr(metrics["total_up"]), "Nilai kontrak / UP", "teal"), unsafe_allow_html=True)
    c4.markdown(
        kpi(
            "Selisih Budget",
            format_idr(abs(metrics["budget_gap"])),
            "Surplus" if metrics["budget_gap"] >= 0 else "Defisit",
            "green" if metrics["budget_gap"] >= 0 else "red",
        ),
        unsafe_allow_html=True,
    )
    c5.markdown(
        kpi(
            "Margin Proyek",
            format_idr(metrics["margin_value"]),
            f"Margin {metrics['margin_pct']:.1f}% dari harga jual",
            "green" if metrics["margin_value"] >= 0 else "red",
        ),
        unsafe_allow_html=True,
    )

    st.markdown("<div class='section-label'>Status Item Utama</div>", unsafe_allow_html=True)
    d1, d2, d3, d4, d5 = st.columns(5)
    d1.markdown(
        kpi("Overbudget", f"{metrics['counts']['overbudget']} item", format_idr(abs(metrics["overbudget_df"]["Selisih_Budget"].sum())), "red"),
        unsafe_allow_html=True,
    )
    d2.markdown(
        kpi("Unplanned Cost", f"{metrics['counts']['unplanned']} item", format_idr(metrics["unplanned_df"]["Ext_Actual"].sum()), "orange"),
        unsafe_allow_html=True,
    )
    d3.markdown(
        kpi("Budget Parkir", f"{metrics['counts']['pending']} item", format_idr(metrics["pending_df"]["Ext_BP"].sum()), "blue"),
        unsafe_allow_html=True,
    )
    d4.markdown(
        kpi("Saving Confirmed", f"{metrics['counts']['saving']} item", format_idr(metrics["saving_df"]["Selisih_Budget"].sum()), "green"),
        unsafe_allow_html=True,
    )
    all_stop_df = __import__("pandas").concat([df_fin.copy(), df_scope.copy()], ignore_index=True)
    package_meta = build_package_meta(all_stop_df)
    stop_total = int((all_stop_df["Ket"] == "STOP").sum())
    package_stop_note = "Tidak ada paket STOP"
    has_packaged_stop = False
    if package_meta:
        package_notes = []
        for meta in package_meta.values():
            package_rows = all_stop_df[
                (get_display_category(all_stop_df) == meta["category"])
                & (all_stop_df["Ket"] == "STOP")
            ]
            if not package_rows.empty:
                package_notes.append(f"{meta['category']} ({len(package_rows)} baris paket)")
        if package_notes:
            has_packaged_stop = True
            package_stop_note = "; ".join(package_notes)
    d5.markdown(
        kpi(
            "Status STOP",
            f"{stop_total} item / baris",
            package_stop_note,
            "purple" if has_packaged_stop else "red",
        ),
        unsafe_allow_html=True,
    )


def render_alerts(metrics):
    a1, a2, a3 = st.columns(3)
    with a1:
        st.markdown(
            alert_box(
                f"Posisi terhadap budget saat ini adalah <b>{'surplus' if metrics['budget_gap'] >= 0 else 'defisit'}</b> sebesar <b>{format_idr(abs(metrics['budget_gap']))}</b> dengan utilization <b>{metrics['utilization']:.1f}%</b>.",
                "ok" if metrics["budget_gap"] >= 0 else "err",
            ),
            unsafe_allow_html=True,
        )
    with a2:
        st.markdown(
            alert_box(
                f"Terdapat <b>{len(metrics['material_zero_df'])} item material</b> dengan budget tersedia tetapi actual masih 0. Kondisi ini bisa berarti pakai stok existing, procurement belum selesai, atau actual belum tercatat.",
                "yellow",
            ),
            unsafe_allow_html=True,
        )
    with a3:
        st.markdown(
            alert_box(
                f"Ada <b>{len(metrics['pending_service_df'])} item jasa</b> yang budget-nya tersedia tetapi actual masih 0. Nilai kontrak yang berpotensi masih tertahan adalah <b>{format_idr(metrics['pending_service_df']['Ext_Unit_Price'].sum())}</b>.",
                "warn",
            ),
            unsafe_allow_html=True,
        )
    st.markdown("<hr style='border:none;border-top:1px solid #E5E8EC;margin:14px 0'>", unsafe_allow_html=True)


def render_tab_finance(df, df_all, metrics):
    category_summary = build_category_summary_display(df, df_all)
    margin_table = build_margin_table(df)
    variance_info = build_budget_variance_explanation(metrics)
    category_axis_labels = category_summary["Kategori_Tampil"].apply(wrap_axis_label) if not category_summary.empty else []

    section_title("Makna Angka Utama", "teal")
    c1, c2, c3 = st.columns(3)
    c1.markdown(
        info_box(
            "Selisih Budget (BP - Actual)",
            format_idr(abs(metrics["budget_gap"])),
            "Jika hasilnya surplus berarti actual masih lebih rendah dari budget. Jika defisit berarti biaya sudah melebihi rencana dan perlu investigasi.",
            "green" if metrics["budget_gap"] >= 0 else "red",
        ),
        unsafe_allow_html=True,
    )
    c2.markdown(
        info_box(
            "Margin Proyek (UP - Actual)",
            f"{format_idr(metrics['margin_value'])} | {metrics['margin_pct']:.1f}%",
            "Margin menunjukkan ruang keuntungan proyek berdasarkan harga jual ke klien setelah dikurangi biaya riil yang sudah keluar.",
            "green" if metrics["margin_value"] >= 0 else "red",
        ),
        unsafe_allow_html=True,
    )
    c3.markdown(
        info_box(
            "Utilization Rate",
            f"{metrics['utilization']:.1f}%",
            "Utilization mengukur seberapa besar budget yang sudah terserap. Angka di atas 100% berarti aktual sudah melewati budget.",
            "teal" if metrics["utilization"] <= 100 else "orange",
        ),
        unsafe_allow_html=True,
    )

    section_title("Perhitungan Surplus / Defisit Budget", "orange")
    v1, v2 = st.columns([1.1, 1])
    with v1:
        st.markdown(
            info_box(
                variance_info["formula"],
                variance_info["calculation"],
                f"<b>Status:</b> {variance_info['status']}<br>{variance_info['finance_meaning']}",
                variance_info["tone"],
            ),
            unsafe_allow_html=True,
        )
    with v2:
        st.markdown(
            alert_box(
                f"<b>Keputusan manajemen:</b> {variance_info['management_action']}<br>"
                f"<b>Utilization:</b> {variance_info['utilization']:.1f}% dari budget.",
                "warn" if variance_info["tone"] in ["yellow", "red"] else "info",
            ),
            unsafe_allow_html=True,
        )

    section_title("Ringkasan per Kategori", "purple")
    if not category_summary.empty:
        for _, row in category_summary.iterrows():
            util_color = "#A93226" if row["Utilization"] > 100 else "#1A7A4A"
            gap_color = "#27AE60" if row["Budget_Gap"] >= 0 else "#E74C3C"
            margin_color = "#27AE60" if row["Margin_Value"] >= 0 else "#E74C3C"
            st.markdown(
                f"""
                <div class='status-card' style='border-left-color:{KAT_COLOR.get(row["Kategori"], "#7F8C8D")}'>
                    <h4>{row.get("Kategori_Tampil", row["Kategori"])}</h4>
                    <p>
                        Budget: <b>{format_idr(row["Budget"])}</b> |
                        Actual: <b style='color:{util_color}'>{format_idr(row["Actual"])}</b> |
                        Harga Jual: <b>{format_idr(row["Sales"])}</b> |
                        Selisih Budget: <b style='color:{gap_color}'>{format_idr(abs(row["Budget_Gap"]))}</b> |
                        Margin: <b style='color:{margin_color}'>{format_idr(abs(row["Margin_Value"]))}</b>
                    </p>
                    <p>
                        {int(row.get("Item_Keuangan", row.get("Items", 0)))} item keuangan |
                        {int(row.get("Komponen_Sepaket", 0))} komponen sepaket |
                        {int(row.get("Total_Baris", row.get("Items", 0)))} total baris
                    </p>
                </div>
                """,
                unsafe_allow_html=True,
            )

    section_title("Grafik Ringkasan Keuangan", "teal")
    left, right = st.columns([3, 2])
    with left:
        wf_values = [
            metrics["total_bp"],
            metrics["saving_df"]["Selisih_Budget"].sum(),
            metrics["overbudget_df"]["Selisih_Budget"].sum(),
            -metrics["unplanned_df"]["Ext_Actual"].sum(),
            metrics["total_act"],
        ]
        fig_wf = go.Figure(
            go.Waterfall(
                orientation="v",
                measure=["absolute", "relative", "relative", "relative", "total"],
                x=["Total Budget", "(+) Saving", "(-) Overbudget", "(-) Biaya Tak Terencana", "Net Actual"],
                y=[v / IDR_M for v in wf_values],
                text=[format_idr(v) for v in wf_values],
                textposition="outside",
                textfont=dict(size=12, color="#1C2833"),
                connector=dict(line=dict(color="#BDC3C7", width=1, dash="dot")),
                increasing=dict(marker_color="#1E8449"),
                decreasing=dict(marker_color="#E74C3C"),
                totals=dict(marker_color="#1A5276"),
            )
        )
        fig_wf.update_layout(**LAYOUT_BASE, height=420, yaxis=dict(**AX, title="Juta Rupiah"), margin=dict(t=40, b=20, l=10, r=10))
        st.plotly_chart(fig_wf, use_container_width=True)
    with right:
        fig_gap = go.Figure(
            go.Bar(
                x=category_axis_labels,
                y=category_summary["Budget_Gap"] / IDR_M,
                marker_color=["#27AE60" if x >= 0 else "#E74C3C" for x in category_summary["Budget_Gap"]],
                text=category_summary["Budget_Gap"].apply(lambda x: format_idr(abs(x))),
                textposition="outside",
                textfont=dict(size=12, color="#2C3E50"),
                cliponaxis=False,
            )
        )
        fig_gap.add_hline(y=0, line_color="#2C3E50", line_width=1.5, line_dash="dot")
        fig_gap.update_layout(**LAYOUT_BASE, height=420, uniformtext_minsize=11, uniformtext_mode="show", yaxis=dict(**AX, title="Juta Rupiah"), xaxis=dict(**AX, automargin=True), margin=dict(t=60, b=44, l=10, r=80))
        st.plotly_chart(fig_gap, use_container_width=True)

    group_chart = go.Figure()
    group_chart.add_bar(x=category_axis_labels, y=category_summary["Budget"] / IDR_M, name="Budget", marker_color="#AED6F1")
    group_chart.add_bar(x=category_axis_labels, y=category_summary["Actual"] / IDR_M, name="Actual", marker_color="#1A5276")
    group_chart.add_bar(x=category_axis_labels, y=category_summary["Sales"] / IDR_M, name="Harga Jual", marker_color="#A9DFBF")
    group_chart.update_layout(**LAYOUT_BASE, barmode="group", height=380, uniformtext_minsize=11, uniformtext_mode="show", yaxis=dict(**AX, title="Juta Rupiah"), xaxis=dict(**AX, automargin=True), legend=LEGEND_STYLE, margin=dict(t=72, b=44, l=10, r=20))
    st.plotly_chart(group_chart, use_container_width=True)

    section_title("Margin per Item", "teal")
    st.markdown(
        alert_box(
            "Margin = Harga Jual - Biaya Riil. Warna hijau menunjukkan margin sehat, kuning margin tipis, dan merah berarti rugi atau berisiko.",
            "info",
        ),
        unsafe_allow_html=True,
    )
    if not margin_table.empty:
        fig_margin = go.Figure(
            go.Bar(
                x=margin_table["Margin_Pct"],
                y=margin_table["Label"],
                orientation="h",
                marker_color=margin_table["Margin_Color"],
                text=margin_table["Margin_Pct"].apply(lambda x: f"{x:.1f}%" if x == x else "-"),
                textposition="outside",
                textfont=dict(size=11, color="#1C2833"),
                cliponaxis=False,
                customdata=margin_table["Margin_Rp"] / IDR_M,
                hovertemplate="%{y}<br>Margin: %{x:.1f}% | Rp %{customdata:.1f} jt<extra></extra>",
            )
        )
        fig_margin.add_vline(x=0, line_color="#E74C3C", line_width=1.5, line_dash="dot")
        fig_margin.add_vline(x=15, line_color="#E67E22", line_width=1, line_dash="dash")
        fig_margin.update_layout(**LAYOUT_BASE, height=max(320, len(margin_table) * 46 + 60), uniformtext_minsize=10, uniformtext_mode="show", xaxis=dict(**AX, title="Margin %"), yaxis=dict(**AX, title=""), margin=dict(t=20, b=15, l=10, r=140))
        st.plotly_chart(fig_margin, use_container_width=True)


def render_tab_management(file_name, df, df_all, df_scope, metrics):
    quality_checks, quality_score = build_data_quality_checks(df_all)
    decision = build_management_decision_summary(file_name, df, metrics, quality_score)
    variance_info = build_budget_variance_explanation(metrics)
    priority_df = build_priority_table(df)
    package_meta = build_package_meta(df_all)

    section_title("Management Decision Dashboard", "purple")
    st.markdown(
        alert_box(
            "Tab ini dibuat untuk menjawab pertanyaan manajemen: kondisi proyek sehat atau berisiko, dampak bisnisnya apa, dan keputusan apa yang perlu diambil minggu ini.",
            "info",
        ),
        unsafe_allow_html=True,
    )

    c1, c2, c3, c4 = st.columns(4)
    c1.markdown(kpi("Project Health", f"{decision['health_score']}/100", decision["status_note"], decision["tone"]), unsafe_allow_html=True)
    c2.markdown(kpi("Budget Status", variance_info["status"], format_idr(abs(metrics["budget_gap"])), variance_info["tone"]), unsafe_allow_html=True)
    c3.markdown(kpi("STOP Exposure", format_idr(metrics["stop_df"]["Ext_Actual"].sum()), "Actual pada item STOP", "red"), unsafe_allow_html=True)
    c4.markdown(kpi("Revenue Tertahan", format_idr(metrics["pending_service_df"]["Ext_Unit_Price"].sum()), "UP jasa belum terealisasi", "teal"), unsafe_allow_html=True)

    section_title("Rumus Cepat untuk Manajemen", "orange")
    st.markdown(
        alert_box(
            f"<b>{variance_info['formula']}</b><br>"
            f"{variance_info['calculation']}<br>"
            f"<b>Interpretasi:</b> {variance_info['finance_meaning']}<br>"
            f"<b>Arahan:</b> {variance_info['management_action']}",
            "warn" if variance_info["tone"] == "red" else "info",
        ),
        unsafe_allow_html=True,
    )

    section_title("Business Impact yang Perlu Dijelaskan", "teal")
    impact_cols = st.columns(4)
    for idx, item in enumerate(decision["business_impact"]):
        with impact_cols[idx % 4]:
            st.markdown(info_box(item["label"], item["value"], item["explanation"], item["tone"]), unsafe_allow_html=True)

    section_title("Keputusan yang Disarankan", "orange")
    decision_rows = []
    for item in decision["decisions"]:
        decision_rows.append(
            {
                "Area": item["area"],
                "Keputusan / Arahan": item["decision"],
                "Dampak Bisnis": item["impact"],
                "Urgensi": item["urgency"],
            }
        )
    st.dataframe(decision_rows, use_container_width=True, hide_index=True, height=250)

    section_title("Top Priority untuk Follow-up Mingguan", "red")
    if priority_df.empty:
        st.markdown(alert_box("Belum ada item prioritas tinggi dari data yang difilter.", "ok"), unsafe_allow_html=True)
    else:
        priority_show = priority_df[
            [
                c
                for c in [
                    "Deskripsi",
                    "Kategori",
                    "Kategori_Asli",
                    "Jenis",
                    "Ket",
                    "Ext_BP",
                    "Ext_Actual",
                    "Priority_Level",
                    "Priority_Score",
                    "Priority_Reason",
                ]
                if c in priority_df.columns
            ]
        ].head(12).rename(
            columns={
                "Deskripsi": "Item",
                "Ext_BP": "Budget",
                "Ext_Actual": "Actual",
                "Priority_Level": "Prioritas",
                "Priority_Score": "Skor",
                "Priority_Reason": "Alasan",
            }
        )
        if "Kategori_Asli" in priority_show.columns:
            priority_show["Kategori"] = priority_show["Kategori_Asli"].replace("", __import__("pandas").NA).fillna(priority_show["Kategori"])
            priority_show = priority_show.drop(columns=["Kategori_Asli"])
        priority_source = priority_df.head(12).copy()
        priority_show["Item"] = priority_source.apply(lambda row: format_package_item_label_compact(row, package_meta), axis=1).values
        for col in ["Budget", "Actual"]:
            if col in priority_show.columns:
                priority_show[col] = priority_show[col].apply(format_idr)
        st.dataframe(priority_show, use_container_width=True, hide_index=True, height=390)


def render_tab_comparison(file_name, df, df_scope):
    section_title("Comparison Project", "blue")
    st.markdown(
        alert_box(
            "Gunakan tab ini untuk membandingkan project aktif dengan file project lain yang format datasetnya sama. "
            "Fokus perbandingan: health score, surplus/defisit budget, margin, unplanned cost, STOP exposure, budget parkir, dan revenue tertahan.",
            "info",
        ),
        unsafe_allow_html=True,
    )

    compare_files = st.file_uploader(
        "Upload file project pembanding (.xlsx)",
        type=["xlsx"],
        accept_multiple_files=True,
        key="comparison_tab_projects",
    )

    profiles = [build_project_profile(file_name, df, df_scope)]
    if compare_files:
        for uploaded in compare_files:
            try:
                file_bytes = uploaded.getvalue()
                comp_all = cached_load_file(file_bytes)
                comp_fin = comp_all[comp_all["Tipe_Item"].isin(["Item Satuan", "Item Sepaket"])].copy()
                comp_scope = comp_all[comp_all["Tipe_Item"] == "Komponen Sepaket"].copy()
                comp_name = uploaded.name.replace(".xlsx", "").replace("_", " ").title()
                profiles.append(build_project_profile(comp_name, comp_fin, comp_scope))
            except Exception as exc:
                st.markdown(alert_box(f"File {uploaded.name} gagal diproses: {exc}", "err"), unsafe_allow_html=True)

    pd = __import__("pandas")
    profile_df = pd.DataFrame(profiles)
    if profile_df.empty:
        return

    c1, c2, c3, c4 = st.columns(4)
    best_margin = profile_df.sort_values("Margin %", ascending=False).iloc[0]
    highest_stop = profile_df.sort_values("STOP Actual", ascending=False).iloc[0]
    highest_unplanned = profile_df.sort_values("Unplanned Cost", ascending=False).iloc[0]
    lowest_health = profile_df.sort_values("Health Score", ascending=True).iloc[0]

    c1.markdown(kpi("Margin Terbaik", str(best_margin["Project"]), f"{best_margin['Margin %']:.1f}% margin", "green"), unsafe_allow_html=True)
    c2.markdown(kpi("STOP Tertinggi", str(highest_stop["Project"]), format_idr(highest_stop["STOP Actual"]), "red"), unsafe_allow_html=True)
    c3.markdown(kpi("Unplanned Tertinggi", str(highest_unplanned["Project"]), format_idr(highest_unplanned["Unplanned Cost"]), "orange"), unsafe_allow_html=True)
    c4.markdown(kpi("Paling Perlu Review", str(lowest_health["Project"]), f"Health {lowest_health['Health Score']}/100", "yellow"), unsafe_allow_html=True)

    chart_df = profile_df.copy()
    fig = go.Figure()
    fig.add_bar(x=chart_df["Project"], y=chart_df["Margin"] / IDR_M, name="Margin", marker_color="#1A7A4A")
    fig.add_bar(x=chart_df["Project"], y=chart_df["Unplanned Cost"] / IDR_M, name="Unplanned Cost", marker_color="#E67E22")
    fig.add_bar(x=chart_df["Project"], y=chart_df["STOP Actual"] / IDR_M, name="STOP Actual", marker_color="#A93226")
    fig.add_bar(x=chart_df["Project"], y=chart_df["Budget Parkir"] / IDR_M, name="Budget Parkir", marker_color="#2E86C1")
    fig.update_layout(
        **LAYOUT_BASE,
        barmode="group",
        height=410,
        uniformtext_minsize=11,
        uniformtext_mode="show",
        yaxis=dict(**AX, title="Juta Rupiah"),
        legend=LEGEND_STYLE,
        margin=dict(t=72, b=28, l=10, r=20),
    )
    st.plotly_chart(fig, use_container_width=True)

    display_df = profile_df.copy()
    money_cols = [
        "Budget",
        "Actual",
        "Harga Jual",
        "Selisih Budget",
        "Margin",
        "Unplanned Cost",
        "STOP Actual",
        "Budget Parkir",
        "Jasa Revenue Tertahan",
        "Material Actual 0",
    ]
    for col in money_cols:
        if col in display_df.columns:
            display_df[col] = display_df[col].apply(format_idr)
    for col in ["Margin %", "Utilization %"]:
        if col in display_df.columns:
            display_df[col] = display_df[col].apply(lambda x: f"{x:.1f}%")
        st.dataframe(display_df, use_container_width=True, hide_index=True, height=320)


def get_display_category(data):
    if "Kategori_Asli" in data.columns:
        cat = data["Kategori_Asli"].fillna("").astype(str).str.strip()
        return cat.where(cat.ne(""), data["Kategori"].fillna("").astype(str).str.strip())
    base = data["Kategori"].fillna("").astype(str).str.strip()
    return base.replace(DISPLAY_CATEGORY_NAMES)


def get_category_display_name(category):
    text = str(category or "").strip()
    return DISPLAY_CATEGORY_NAMES.get(text, text)


def wrap_axis_label(text):
    value = str(text or "").strip()
    if value == "2 Unit Panel LVP 65kA, 4Pole":
        return "2 Unit Panel LVP 65kA,<br>4Pole"
    if value == "2 Unit Panel MVP 6,6KV":
        return "2 Unit Panel MVP<br>6,6KV"
    if len(value) > 18 and " " in value:
        mid = value.rfind(" ", 0, len(value) // 2 + 4)
        if mid > 0:
            return f"{value[:mid]}<br>{value[mid + 1:]}"
    return value


def normalize_action_status(status):
    text = str(status or "").strip()
    if text in ACTION_STATUS_OPTIONS:
        return text
    for plain, label in ACTION_STATUS_LABELS.items():
        if text == label:
            return plain
    return "Belum Dicek"


def format_action_status(status):
    return ACTION_STATUS_LABELS.get(normalize_action_status(status), ACTION_STATUS_LABELS["Belum Dicek"])


def build_package_meta(df_all):
    if df_all is None or len(df_all) == 0:
        return {}
    data = df_all.copy()
    data["Kategori_Tampil"] = get_display_category(data)
    meta = {}
    for category_name, group in data.groupby("Kategori_Tampil", dropna=False):
        parent_mask = group["Tipe_Item"].astype(str).eq("Item Sepaket")
        header_like_mask = (
            group["Deskripsi"].fillna("").astype(str).str.strip().eq(str(category_name).strip())
            & group["Ext_BP"].fillna(0).eq(0)
            & group["Ext_Actual"].fillna(0).eq(0)
            & group["Ext_Unit_Price"].fillna(0).eq(0)
        )
        parent_count = int((parent_mask & ~header_like_mask).sum())
        component_count = int(group["Tipe_Item"].astype(str).eq("Komponen Sepaket").sum())
        package_total = parent_count + component_count
        if component_count <= 0:
            continue
        meta[str(category_name).strip()] = {
            "category": str(category_name).strip(),
            "parent_count": parent_count,
            "component_count": component_count,
            "package_total": package_total,
            "summary_label": (
                f"{str(category_name).strip()} - Paket "
                f"({package_total} baris: {parent_count} item utama + {component_count} komponen)"
            ),
        }
    return meta


def format_package_item_label(row, package_meta=None, include_detail=True):
    package_meta = package_meta or {}
    category_name = str(
        row.get("Kategori_Tampil", row.get("Kategori_Asli", row.get("Kategori", "-")))
    ).strip()
    item_name = str(row.get("Deskripsi", "Item")).strip()
    item_type = str(row.get("Tipe_Item", "")).strip()
    meta = package_meta.get(category_name)
    if not meta:
        return item_name

    summary_label = meta["summary_label"]
    if item_type == "Komponen Sepaket":
        return f"{category_name} - Komponen Paket ({meta['component_count']} komponen)"
    if item_type == "Item Sepaket":
        if include_detail and item_name and item_name != category_name:
            return f"{summary_label} | Detail item utama: {item_name}"
        return summary_label
    return item_name


def format_package_item_label_compact(row, package_meta=None):
    package_meta = package_meta or {}
    category_name = str(
        row.get("Kategori_Tampil", row.get("Kategori_Asli", row.get("Kategori", "-")))
    ).strip()
    item_type = str(row.get("Tipe_Item", "")).strip()
    meta = package_meta.get(category_name)
    if not meta:
        return str(row.get("Deskripsi", "Item")).strip()
    if item_type == "Item Sepaket":
        if category_name == get_category_display_name("LVP"):
            return f"{category_name} (paket panel LVP)"
        return f"{category_name} (paket)"
    if item_type == "Komponen Sepaket":
        return f"{category_name} (komponen paket)"
    return str(row.get("Deskripsi", "Item")).strip()


def build_category_summary_display(df_fin, df_all):
    summary = build_category_summary(df_fin)
    if summary.empty:
        return summary

    all_data = df_all.copy()
    all_data["Kategori_Tampil"] = get_display_category(all_data)
    header_like_mask = (
        all_data["Deskripsi"].fillna("").astype(str).str.strip().eq(all_data["Kategori_Tampil"].fillna("").astype(str).str.strip())
        & all_data["Ext_BP"].fillna(0).eq(0)
        & all_data["Ext_Actual"].fillna(0).eq(0)
        & all_data["Ext_Unit_Price"].fillna(0).eq(0)
    )
    all_data["Hitung_Baris"] = ~header_like_mask
    counts = (
        all_data.groupby("Kategori_Tampil", dropna=False)
        .agg(
            Total_Baris=("Hitung_Baris", lambda s: int(s.sum())),
            Item_Keuangan=("Is_Scope", lambda s: int((~s.astype(bool)).sum())),
            Komponen_Sepaket=("Is_Scope", lambda s: int(s.astype(bool).sum())),
        )
        .reset_index()
    )
    counts["Item_Keuangan"] = counts["Total_Baris"] - counts["Komponen_Sepaket"]
    return summary.merge(counts, on="Kategori_Tampil", how="left")


def build_processed_preview(df_all):
    preview = df_all.copy()
    preview["Kategori_Tampil"] = get_display_category(preview)
    header_like_mask = (
        preview["Deskripsi"].fillna("").astype(str).str.strip().eq(preview["Kategori_Tampil"].fillna("").astype(str).str.strip())
        & preview["Ext_BP"].fillna(0).eq(0)
        & preview["Ext_Actual"].fillna(0).eq(0)
        & preview["Ext_Unit_Price"].fillna(0).eq(0)
    )
    preview = preview[~header_like_mask].copy()
    package_meta = build_package_meta(df_all)
    preview["Item_Tampil"] = preview.apply(
        lambda row: format_package_item_label(row, package_meta),
        axis=1,
    )
    show_cols = [
        c
        for c in [
            "Tipe_Item",
            "Kategori_Tampil",
            "Item_Tampil",
            "Jenis",
            "Ext_BP",
            "Ext_Actual",
            "Ext_Unit_Price",
            "Ket",
        ]
        if c in preview.columns
    ]
    return preview[show_cols].head(8).rename(
        columns={
            "Kategori_Tampil": "Kategori",
            "Item_Tampil": "Item",
            "Ext_BP": "Budget",
            "Ext_Actual": "Actual",
            "Ext_Unit_Price": "Harga Jual",
        }
    )


def load_action_tracker():
    if not os.path.exists(ACTION_TRACKER_PATH):
        return {}
    try:
        with open(ACTION_TRACKER_PATH, "r", encoding="utf-8") as tracker_file:
            data = json.load(tracker_file)
            return data if isinstance(data, dict) else {}
    except (OSError, json.JSONDecodeError):
        return {}


def save_action_tracker(data):
    with open(ACTION_TRACKER_PATH, "w", encoding="utf-8") as tracker_file:
        json.dump(data, tracker_file, ensure_ascii=False, indent=2)


def reset_action_tracker(file_name):
    tracker_store = load_action_tracker()
    if str(file_name) in tracker_store:
        tracker_store.pop(str(file_name), None)
        save_action_tracker(tracker_store)


def build_action_key(file_name, row):
    raw_key = "||".join(
        [
            str(file_name).strip(),
            str(row.get("Kategori_Asli", row.get("Kategori", ""))).strip(),
            str(row.get("Deskripsi", "")).strip(),
            str(row.get("Jenis", "")).strip(),
            str(row.get("Ket", "")).strip(),
            str(row.get("Tipe_Item", "")).strip(),
        ]
    )
    return hashlib.sha1(raw_key.encode("utf-8")).hexdigest()


def build_issue_label(row, fallback="Perlu review"):
    issue_parts = []
    ket = str(row.get("Ket", "")).strip().upper()
    insight = str(row.get("Insight_Kondisi", "")).strip()
    budget_status = str(row.get("Status_Budget_Bersih", row.get("Status_Budget_Insight", row.get("Status_Budget", "")))).strip()
    source = str(row.get("Potential_Source", "")).strip()

    if ket == "STOP":
        issue_parts.append("STOP")
    if insight:
        issue_parts.append(insight)
    elif budget_status:
        issue_parts.append(budget_status)
    elif source:
        issue_parts.append(source)

    return " | ".join(dict.fromkeys([p for p in issue_parts if p])) or fallback


def build_status_visual(status):
    return format_action_status(status)


def prepare_action_editor(file_name, data, default_owner, fallback_issue):
    pd = __import__("pandas")
    if data.empty:
        return pd.DataFrame()

    tracker_store = load_action_tracker().get(str(file_name), {})
    all_data = st.session_state.get("df_all")
    package_meta = build_package_meta(all_data if all_data is not None else data)
    rows = []
    for _, row in data.iterrows():
        action_key = build_action_key(file_name, row)
        saved = tracker_store.get(action_key, {})
        rows.append(
            {
                "Action_Key": action_key,
                "Kategori": str(row.get("Kategori_Tampil", row.get("Kategori_Asli", row.get("Kategori", "-")))).strip(),
                "Item": format_package_item_label_compact(row, package_meta),
                "Isu": build_issue_label(row, fallback_issue),
                "Status": build_status_visual(saved.get("status", "Belum Dicek")),
                "Catatan": saved.get("note", str(row.get("Insight_Tindak_Lanjut", "")).strip()),
                "Update Terakhir": saved.get("updated_at", "-"),
            }
        )
    return pd.DataFrame(rows)


def style_action_status_table(data):
    if data.empty:
        return data

    def row_style(row):
        status = str(row.get("Status", "")).strip()
        if status == "Selesai":
            return ["background-color:#D5F5E3;color:#145A32"] * len(row)
        if status == "Sedang Diproses":
            return ["background-color:#D6EAF8;color:#154360"] * len(row)
        if status == "Menunggu Dokumen":
            return ["background-color:#E8DAEF;color:#512E5F"] * len(row)
        if status == "Perlu Konfirmasi":
            return ["background-color:#FCF3CF;color:#7D6608"] * len(row)
        return ["background-color:#FDEBD0;color:#7E5109"] * len(row)

    return data.style.apply(row_style, axis=1)


def summarize_action_board(file_name, section_configs):
    pd = __import__("pandas")
    frames = []
    for data, default_owner, fallback_issue in section_configs:
        prepared = prepare_action_editor(file_name, data, default_owner, fallback_issue)
        if not prepared.empty:
            prepared = prepared.copy()
            prepared["Section_Key"] = f"{default_owner}|{fallback_issue}"
            frames.append(prepared)

    if not frames:
        return {
            "total": 0,
            "open": 0,
            "progress": 0,
            "done": 0,
            "waiting": 0,
            "completion_pct": 0.0,
            "latest_update": "-",
            "frame": pd.DataFrame(),
        }

    board = pd.concat(frames, ignore_index=True)
    board = board.drop_duplicates(subset=["Action_Key"], keep="last")
    latest_series = board["Update Terakhir"].replace("-", pd.NA).dropna()
    total = int(len(board))
    status_plain = board["Status"].apply(normalize_action_status)
    done = int(status_plain.eq("Selesai").sum())
    waiting = int(status_plain.eq("Menunggu Dokumen").sum())
    progress = int(status_plain.eq("Sedang Diproses").sum())
    open_count = int(status_plain.isin(["Belum Dicek", "Perlu Konfirmasi"]).sum())
    completion_pct = (done / total * 100) if total > 0 else 0.0
    latest_update = latest_series.max() if not latest_series.empty else "-"

    return {
        "total": total,
        "open": open_count,
        "progress": progress,
        "done": done,
        "waiting": waiting,
        "completion_pct": completion_pct,
        "latest_update": latest_update,
        "frame": board,
    }


def save_action_editor(file_name, edited_df):
    tracker_store = load_action_tracker()
    project_store = tracker_store.setdefault(str(file_name), {})
    timestamp = datetime.now().strftime("%Y-%m-%d %H:%M")

    for row in edited_df.to_dict(orient="records"):
        action_key = str(row.get("Action_Key", "")).strip()
        if not action_key:
            continue
        previous = project_store.get(action_key, {})
        status = normalize_action_status(row.get("Status", "Belum Dicek"))
        note = str(row.get("Catatan", "")).strip()
        changed = (
            previous.get("status", "Belum Dicek") != status
            or previous.get("note", "") != note
        )
        project_store[action_key] = {
            "owner": previous.get("owner", ""),
            "status": status,
            "note": note,
            "updated_at": timestamp if changed else previous.get("updated_at", "-"),
        }

    tracker_store[str(file_name)] = project_store
    save_action_tracker(tracker_store)


def render_action_editor(section_key, title, file_name, data, default_owner, fallback_issue, height=280):
    editor_df = prepare_action_editor(file_name, data, default_owner, fallback_issue)
    if editor_df.empty:
        st.markdown(alert_box("Belum ada item prioritas pada bagian ini.", "info"), unsafe_allow_html=True)
        return

    status_plain = editor_df["Status"].apply(normalize_action_status)
    open_count = int(status_plain.isin(["Belum Dicek", "Perlu Konfirmasi"]).sum())
    progress_count = int(status_plain.isin(["Sedang Diproses", "Menunggu Dokumen"]).sum())
    done_count = int(status_plain.eq("Selesai").sum())

    s1, s2, s3 = st.columns(3)
    s1.markdown(info_box("Perlu Konfirmasi", str(open_count), "Item yang masih menunggu pengecekan atau klarifikasi.", "yellow"), unsafe_allow_html=True)
    s2.markdown(info_box("Sedang Diproses", str(progress_count), "Item yang sudah punya tindak lanjut aktif.", "blue"), unsafe_allow_html=True)
    s3.markdown(info_box("Selesai", str(done_count), "Item yang sudah selesai ditutup atau dikonfirmasi.", "green"), unsafe_allow_html=True)

    st.markdown(f"**{title}**")
    st.markdown(
        """
        <div style='display:flex;flex-wrap:wrap;gap:8px;margin:6px 0 10px'>
            <span class='data-tag' style='background:#FDEBD0;color:#AF601A'>Belum Dicek</span>
            <span class='data-tag' style='background:#FCF3CF;color:#9A7D0A'>Perlu Konfirmasi</span>
            <span class='data-tag' style='background:#D6EAF8;color:#1A5276'>Sedang Diproses</span>
            <span class='data-tag' style='background:#E8DAEF;color:#6C3483'>Menunggu Dokumen</span>
            <span class='data-tag' style='background:#D5F5E3;color:#1E8449'>Selesai</span>
        </div>
        """,
        unsafe_allow_html=True,
    )
    st.caption("Kolom `Status` dan `Catatan Update` bisa diedit langsung. Perubahan akan tersimpan otomatis.")
    edited_df = st.data_editor(
        editor_df,
        use_container_width=True,
        hide_index=True,
        height=height,
        column_order=["Kategori", "Item", "Isu", "Status", "Catatan", "Update Terakhir"],
        disabled=["Action_Key", "Kategori", "Item", "Isu", "Update Terakhir"],
        column_config={
            "Status": st.column_config.SelectboxColumn(
                "Status",
                options=[ACTION_STATUS_LABELS[status] for status in ACTION_STATUS_OPTIONS],
                required=True,
                width="medium",
            ),
            "Catatan": st.column_config.TextColumn("Catatan Update", width="large"),
            "Update Terakhir": st.column_config.TextColumn("Update Terakhir", width="medium"),
        },
        key=f"action_editor_{section_key}_{str(file_name).replace(' ', '_')}",
    )

    compare_cols = ["Status", "Catatan"]
    original_compare = editor_df[compare_cols].fillna("").astype(str).reset_index(drop=True)
    edited_compare = edited_df[compare_cols].fillna("").astype(str).reset_index(drop=True)
    if not original_compare.equals(edited_compare):
        save_action_editor(file_name, edited_df)
        if hasattr(st, "toast"):
            st.toast("Perubahan tersimpan otomatis")
        st.rerun()


def prepare_division_table(data, columns, rename_map):
    if data.empty:
        return data
    show = data[columns].copy().rename(columns=rename_map)
    for col in ["Budget", "Actual", "Harga Jual", "Selisih Budget", "Nilai Budget", "Nilai Actual"]:
        if col in show.columns:
            show[col] = show[col].apply(format_idr)
    if "Margin %" in show.columns:
            show["Margin %"] = show["Margin %"].apply(lambda x: "-" if x is None or __import__("pandas").isna(x) else f"{x:.1f}%")
    return show


def ensure_division_insight_columns(data):
    pd = __import__("pandas")
    base = data.copy()

    if "Status_Budget_Bersih" in base.columns:
        budget_status = base["Status_Budget_Bersih"].fillna("").astype(str).str.strip()
    elif "Status_Budget" in base.columns:
        budget_status = base["Status_Budget"].fillna("").astype(str).str.strip()
    else:
        budget_status = pd.Series("", index=base.index, dtype="object")

    budget_status = budget_status.where(
        budget_status.ne(""),
        pd.Series(
            [
                "Defisit dari Budget" if sb < 0 else "Surplus dari Budget"
                for sb in (base["Ext_BP"].fillna(0) - base["Ext_Actual"].fillna(0))
            ],
            index=base.index,
            dtype="object",
        ),
    )
    base["Status_Budget_Insight"] = budget_status

    if "Insight_Kondisi" not in base.columns:
        base["Insight_Kondisi"] = ""
    insight = base["Insight_Kondisi"].fillna("").astype(str).str.strip()

    material_zero = (
        base["Jenis"].fillna("").astype(str).str.strip().eq("Material")
        & base["Ext_BP"].fillna(0).gt(0)
        & base["Ext_Actual"].fillna(0).eq(0)
    )
    jasa_zero = (
        base["Jenis"].fillna("").astype(str).str.strip().eq("Jasa")
        & base["Ext_BP"].fillna(0).gt(0)
        & base["Ext_Actual"].fillna(0).eq(0)
    )
    unbudgeted = (
        base["Ext_BP"].fillna(0).eq(0)
        & base["Ext_Unit_Price"].fillna(0).eq(0)
        & base["Ext_Actual"].fillna(0).gt(0)
    )

    insight = insight.where(~material_zero | insight.ne(""), "Material Actual 0")
    insight = insight.where(~jasa_zero | insight.ne(""), "Jasa Actual 0")
    insight = insight.where(~unbudgeted | insight.ne(""), "Unbudgeted Cost")
    base["Insight_Kondisi"] = insight

    if "Insight_Tindak_Lanjut" not in base.columns:
        base["Insight_Tindak_Lanjut"] = "Review sesuai status budget dan catatan proyek."

    return base


def render_division_insights(df_all, metrics):
    base = ensure_division_insight_columns(df_all)
    if base.empty:
        return

    base["Kategori_Tampil"] = get_display_category(base)
    finance_base = base[~base["Is_Scope"]].copy() if "Is_Scope" in base.columns else base.copy()
    file_name = st.session_state.get("file_name", "Project")

    finance_rows = finance_base[
        (finance_base["Status_Budget_Insight"] == "Defisit dari Budget")
        | (finance_base["Insight_Kondisi"] == "Unbudgeted Cost")
    ].copy().sort_values(["Ext_Actual", "Ext_BP"], ascending=False).head(12)

    accounting_rows = finance_base[
        finance_base["Insight_Kondisi"].isin(["Material Actual 0", "Jasa Actual 0", "Unbudgeted Cost"])
    ].copy().sort_values(["Ext_Actual", "Ext_BP"], ascending=False).head(15)

    project_rows = finance_base[
        (finance_base["Ket"] == "STOP")
        | (finance_base["Insight_Kondisi"] == "Jasa Actual 0")
        | (finance_base["Status_Budget_Insight"] == "Defisit dari Budget")
    ].copy().sort_values(["Ket", "Ext_Actual", "Ext_BP"], ascending=[True, False, False]).head(15)

    procurement_rows = finance_base[
        (finance_base["Jenis"] == "Material")
        & (
            (finance_base["Status_Budget_Insight"] == "Defisit dari Budget")
            | (finance_base["Potential_Source"] == "Possible Stock / Internal")
            | (finance_base["Ket"] == "STOP")
        )
    ].copy().sort_values(["Ext_Actual", "Ext_BP"], ascending=False).head(15)

    margin_rows = build_margin_table(finance_base).copy()
    margin_rows["Kategori_Tampil"] = get_display_category(margin_rows)
    low_margin_rows = margin_rows.sort_values("Margin_Pct", ascending=True).head(12)
    if not low_margin_rows.empty:
        low_margin_rows = low_margin_rows.copy()
        low_margin_rows["Insight_Kondisi"] = low_margin_rows["Margin_Pct"].apply(
            lambda x: "Margin tipis / review pricing" if x == x and x < 15 else "Margin sehat"
        )

    action_summary = summarize_action_board(
        file_name,
        [
            (finance_rows, "Cost Control / Finance", "Review budget vs actual"),
            (accounting_rows, "Accounting / Admin Dokumen", "Verifikasi pencatatan"),
            (project_rows, "Project / Site Control", "Konfirmasi progres lapangan"),
            (procurement_rows, "Procurement / Vendor", "Cek vendor, stok, atau pembelian"),
            (low_margin_rows, "Estimator / Pricing", "Review pricing dan scope"),
        ],
    )

    section_title("Action Board", "teal")
    st.caption(
        "Bagian ini berfungsi sebagai papan tindak lanjut operasional. Nama kelompok dibuat generik agar tetap dapat digunakan lintas fungsi, dan status dapat diperbarui langsung sesuai perkembangan terbaru."
    )

    k1, k2, k3, k4, k5 = st.columns(5)
    k1.markdown(kpi("Total Action Item", str(action_summary["total"]), "Item tindak lanjut aktif di Action Board", "blue"), unsafe_allow_html=True)
    k2.markdown(kpi("Perlu Konfirmasi", str(action_summary["open"]), "Belum dicek atau masih butuh klarifikasi", "yellow"), unsafe_allow_html=True)
    k3.markdown(kpi("Sedang Diproses", str(action_summary["progress"]), "Sudah ada aksi berjalan", "teal"), unsafe_allow_html=True)
    k4.markdown(kpi("Selesai", str(action_summary["done"]), f"Progress selesai {action_summary['completion_pct']:.1f}%", "green"), unsafe_allow_html=True)
    k5.markdown(kpi("Update Terakhir", str(action_summary["latest_update"]), f"{action_summary['waiting']} item menunggu dokumen", "purple"), unsafe_allow_html=True)

    tab_fin, tab_acc, tab_proj, tab_proc, tab_mkt = st.tabs(
        ["Cost & Budget", "Pencatatan", "Eksekusi", "Pembelian", "Pricing"]
    )

    with tab_fin:
        fin1, fin2 = st.columns(2)
        fin1.markdown(
            info_box(
                "Net Budget Gap",
                format_idr(metrics["budget_gap"]),
                "Selisih total budget terhadap actual.",
                "green" if metrics["budget_gap"] >= 0 else "red",
            ),
            unsafe_allow_html=True,
        )
        fin2.markdown(
            info_box(
                "Unbudgeted Cost",
                format_idr(metrics["unplanned_df"]["Ext_Actual"].sum()),
                "Biaya aktual tanpa budget rinci.",
                "orange",
            ),
            unsafe_allow_html=True,
        )
        render_action_editor(
            "cost_budget",
            "Daftar item yang perlu konfirmasi budget atau biaya tambahan",
            file_name,
            finance_rows,
            "Cost Control / Finance",
            "Review budget vs actual",
            height=320,
        )

    with tab_acc:
        acc1, acc2 = st.columns(2)
        acc1.markdown(
            info_box(
                "Jasa Actual 0",
                str(int((finance_base["Insight_Kondisi"] == "Jasa Actual 0").sum())),
                "Perlu cek progres kerja atau invoice.",
                "teal",
            ),
            unsafe_allow_html=True,
        )
        acc2.markdown(
            info_box(
                "Biaya Perlu Klarifikasi",
                str(int((finance_base["Insight_Kondisi"] == "Unbudgeted Cost").sum())),
                "Actual muncul tanpa budget / unit price.",
                "orange",
            ),
            unsafe_allow_html=True,
        )
        render_action_editor(
            "pencatatan",
            "Daftar item yang perlu verifikasi pencatatan, realisasi, atau invoice",
            file_name,
            accounting_rows,
            "Accounting / Admin Dokumen",
            "Verifikasi pencatatan",
            height=340,
        )

    with tab_proj:
        pr1, pr2 = st.columns(2)
        pr1.markdown(
            info_box(
                "STOP Exposure",
                format_idr(metrics["stop_df"]["Ext_Actual"].sum()),
                "Biaya yang sudah keluar pada item STOP.",
                "red",
            ),
            unsafe_allow_html=True,
        )
        pr2.markdown(
            info_box(
                "Pending Service Budget",
                format_idr(metrics["pending_service_df"]["Ext_BP"].sum()),
                "Budget jasa yang belum berubah menjadi actual.",
                "yellow",
            ),
            unsafe_allow_html=True,
        )
        render_action_editor(
            "eksekusi",
            "Daftar item yang perlu ditindaklanjuti oleh tim eksekusi / proyek",
            file_name,
            project_rows,
            "Project / Site Control",
            "Konfirmasi progres lapangan",
            height=340,
        )

    with tab_proc:
        pc1, pc2 = st.columns(2)
        pc1.markdown(
            info_box(
                "Material Actual 0",
                str(int((finance_base["Insight_Kondisi"] == "Material Actual 0").sum())),
                "Potensi stok existing atau actual belum dicatat.",
                "yellow",
            ),
            unsafe_allow_html=True,
        )
        pc2.markdown(
            info_box(
                "Material STOP / Defisit",
                str(int(len(procurement_rows))),
                "Item material yang perlu negosiasi / verifikasi.",
                "orange",
            ),
            unsafe_allow_html=True,
        )
        render_action_editor(
            "pembelian",
            "Daftar item material yang perlu review vendor, stok, atau pembelian",
            file_name,
            procurement_rows,
            "Procurement / Vendor",
            "Cek vendor, stok, atau pembelian",
            height=340,
        )

    with tab_mkt:
        mk1, mk2 = st.columns(2)
        mk1.markdown(
            info_box(
                "Margin Project",
                f"{metrics['margin_pct']:.1f}%",
                "Dipakai sebagai pelajaran pricing project berikutnya.",
                "green" if metrics["margin_pct"] >= 15 else "orange",
            ),
            unsafe_allow_html=True,
        )
        mk2.markdown(
            info_box(
                "Catatan Scope",
                "Masih dari costing",
                "Baca tab ini sebagai pelajaran pricing dan scope control, bukan market insight penuh.",
                "blue",
            ),
            unsafe_allow_html=True,
        )
        render_action_editor(
            "pricing",
            "Daftar item untuk pembelajaran pricing atau review scope berikutnya",
            file_name,
            low_margin_rows,
            "Estimator / Pricing",
            "Review pricing dan scope",
            height=320,
        )


def render_tab_insight(file_name, df, df_all, metrics):
    insights = build_project_insights(df, metrics)
    dataset_notes = build_dataset_specific_insights(file_name, df, metrics)
    recommendations = build_action_recommendations()
    quality_checks, quality_score = build_data_quality_checks(df_all)
    priority_df = build_priority_table(df)
    package_meta = build_package_meta(df_all)

    section_title("Insight Utama dari Dataset", "purple")
    cols = st.columns(3)
    for idx, insight in enumerate(insights):
        with cols[idx % 3]:
            st.markdown(
                info_box(insight["title"], insight["value"], insight["body"], insight["tone"]),
                unsafe_allow_html=True,
            )

    render_division_insights(df_all, metrics)

    if dataset_notes:
        section_title("Insight Spesifik Proyek", "purple")
        note_cols = st.columns(min(3, len(dataset_notes)))
        for idx, note in enumerate(dataset_notes):
            with note_cols[idx % len(note_cols)]:
                st.markdown(
                    info_box(note["title"], note["value"], note["body"], note["tone"]),
                    unsafe_allow_html=True,
                )

    section_title("Aturan Baca Kondisi", "teal")
    i1, i2, i3 = st.columns(3)
    i1.markdown(info_box("Material Actual 0", "Cek stok / procurement", "Bisa berarti memakai stok existing atau actual belum tercatat.", "yellow"), unsafe_allow_html=True)
    i2.markdown(info_box("Jasa Actual 0", "Cek progres / invoice", "Biasanya berarti pekerjaan belum jalan atau invoice belum masuk.", "teal"), unsafe_allow_html=True)
    i3.markdown(info_box("Budget 0 tapi ada Actual", "Unbudgeted Cost", "Perlu konfirmasi apakah ini biaya tambahan atau salah alokasi.", "orange"), unsafe_allow_html=True)

    section_title("Data Quality Check", "yellow")
    qc_cols = st.columns(4)
    qc_cols[0].markdown(info_box("Quality Score", f"{quality_score}/100", "Semakin tinggi nilainya, semakin rapi data untuk dianalisis dan dibawa ke rapat.", "yellow"), unsafe_allow_html=True)
    qc_cols[1].markdown(info_box("Deskripsi Kosong", str(next((c["value"] for c in quality_checks if c["label"] == "Deskripsi kosong"), 0)), "Baris tanpa deskripsi membuat follow-up item menjadi sulit.", "yellow"), unsafe_allow_html=True)
    qc_cols[2].markdown(info_box("Actual Ada, UP Nol", str(next((c["value"] for c in quality_checks if c["label"] == "Actual ada, UP nol"), 0)), "Ini biasanya mengarah ke unplanned cost atau biaya internal.", "orange"), unsafe_allow_html=True)
    qc_cols[3].markdown(info_box("Duplikasi Potensial", str(next((c["value"] for c in quality_checks if c["label"] == "Baris potensial duplikat"), 0)), "Cek item yang terlihat sama agar angka tidak double count.", "red"), unsafe_allow_html=True)
    with st.expander("Lihat detail data quality"):
        quality_table = {
            "Pemeriksaan": [c["label"] for c in quality_checks],
            "Jumlah": [c["value"] for c in quality_checks],
            "Status": [c["status"].upper() for c in quality_checks],
            "Catatan": [c["detail"] for c in quality_checks],
        }
        st.dataframe(quality_table, use_container_width=True, hide_index=True)

    section_title("Biaya Tak Direncanakan dan Status STOP", "red")
    left, right = st.columns(2)
    with left:
        unplanned_source = metrics["unplanned_df"].copy()
        if not unplanned_source.empty:
            unplanned_source["Kategori_Tampil"] = get_display_category(unplanned_source)
        unplanned_summary = unplanned_source.groupby("Kategori_Tampil").agg(Item=("Deskripsi", "count"), Actual=("Ext_Actual", "sum")).reset_index() if not unplanned_source.empty else __import__("pandas").DataFrame()
        if not unplanned_summary.empty:
            fig_unplanned = go.Figure(
                go.Bar(
                    x=unplanned_summary["Actual"] / IDR_M,
                    y=unplanned_summary["Kategori_Tampil"],
                    orientation="h",
                    marker_color="#E67E22",
                    text=unplanned_summary["Actual"].apply(format_idr),
                    textposition="outside",
                    textfont=dict(size=12, color="#1C2833"),
                    cliponaxis=False,
                )
            )
            fig_unplanned.update_layout(**LAYOUT_BASE, height=340, uniformtext_minsize=11, uniformtext_mode="show", xaxis=dict(**AX, title="Actual (Juta Rupiah)"), yaxis=dict(**AX, title="Kategori"), margin=dict(t=24, b=20, l=10, r=115))
            st.plotly_chart(fig_unplanned, use_container_width=True)
    with right:
        stop_show = metrics["stop_df"][metrics["stop_df"]["Ext_Actual"] > 0].head(15).copy()
        if not stop_show.empty:
            stop_show["Label"] = stop_show.apply(
                lambda row: short_label(format_package_item_label(row, package_meta), row["Kategori"], row["Tipe_Item"], 44),
                axis=1,
            )
            fig_stop = go.Figure()
            fig_stop.add_bar(x=stop_show["Label"], y=stop_show["Ext_BP"] / IDR_M, name="Budget", marker_color="#AED6F1")
            fig_stop.add_bar(x=stop_show["Label"], y=stop_show["Ext_Actual"] / IDR_M, name="Actual", marker_color="#E74C3C")
            fig_stop.update_layout(**LAYOUT_BASE, barmode="group", height=340, uniformtext_minsize=11, uniformtext_mode="show", yaxis=dict(**AX, title="Juta Rupiah"), xaxis={**AX, "tickangle": -20}, legend=LEGEND_STYLE, margin=dict(t=72, b=35, l=10, r=20))
            st.plotly_chart(fig_stop, use_container_width=True)


def render_tab_material_vs_jasa(df):
    type_summary = build_type_summary(df)
    section_title("Perbandingan Material vs Jasa", "teal")
    st.markdown(
        alert_box(
            "Material biasanya terkait pembelian fisik seperti panel, kabel, dan komponen. Jasa biasanya terkait instalasi, commissioning, tenaga kerja, atau support lapangan. Di bawah ini ditunjukkan juga apakah masing-masing jenis masih surplus dari budget atau sudah defisit dari budget.",
            "info",
        ),
        unsafe_allow_html=True,
    )

    for _, row in type_summary.iterrows():
        bg = "#EBF5FB" if row["Jenis"] == "Material" else "#FEF9E7"
        bd = "#D6EAF8" if row["Jenis"] == "Material" else "#FDEBD0"
        variance = row["Budget_Gap"]
        if variance > 0:
            variance_status = "Surplus dari Budget"
            variance_color = "#1A7A4A"
            variance_note = "Actual masih di bawah budget."
        elif variance < 0:
            variance_status = "Defisit dari Budget"
            variance_color = "#A93226"
            variance_note = "Actual sudah melebihi budget."
        else:
            variance_status = "On Budget"
            variance_color = "#1A5276"
            variance_note = "Actual sama dengan budget."

        st.markdown(
            f"""
            <div style='background:{bg};border:1px solid {bd};border-radius:14px;padding:18px 20px;margin-bottom:12px'>
                <div style='display:flex;justify-content:space-between;align-items:center;margin-bottom:12px'>
                    <div style='font-size:20px;font-weight:900;color:#2C3E50'>{row["Jenis"]}</div>
                    <div style='font-size:13px;color:#7F8C8D;font-weight:700'>{int(row["Items"])} item</div>
                </div>
                <div style='margin-bottom:14px;padding:10px 12px;border-radius:10px;background:#FFFFFF;border-left:5px solid {variance_color}'>
                    <div style='font-size:12px;font-weight:900;color:{variance_color};text-transform:uppercase;letter-spacing:.4px'>{variance_status}</div>
                    <div style='font-size:20px;font-weight:900;color:{variance_color};margin-top:4px'>{format_idr(abs(variance))}</div>
                    <div style='font-size:12px;color:#5D6D7E;margin-top:4px'>Perhitungan: {format_idr(row["Budget"])} - {format_idr(row["Actual"])} = {"-" if variance < 0 else ""}{format_idr(abs(variance))} | {variance_note}</div>
                </div>
                <div style='display:grid;grid-template-columns:repeat(5,1fr);gap:14px'>
                    <div><div style='font-size:11px;font-weight:800;color:#7F8C8D'>Budget</div><div style='font-size:17px;font-weight:900;color:#1C2833'>{format_idr(row["Budget"])}</div></div>
                    <div><div style='font-size:11px;font-weight:800;color:#7F8C8D'>Actual</div><div style='font-size:17px;font-weight:900;color:{"#A93226" if row["Utilization"] > 100 else "#1A7A4A"}'>{format_idr(row["Actual"])}</div></div>
                    <div><div style='font-size:11px;font-weight:800;color:#7F8C8D'>Harga Jual</div><div style='font-size:17px;font-weight:900;color:#1C2833'>{format_idr(row["Sales"])}</div></div>
                    <div><div style='font-size:11px;font-weight:800;color:#7F8C8D'>Selisih Budget</div><div style='font-size:17px;font-weight:900;color:{variance_color}'>{format_idr(abs(variance))}</div><div style='font-size:11px;color:{variance_color}'>{variance_status}</div></div>
                    <div><div style='font-size:11px;font-weight:800;color:#7F8C8D'>Margin</div><div style='font-size:17px;font-weight:900;color:{"#27AE60" if row["Margin_Pct"] >= 0 else "#E74C3C"}'>{row["Margin_Pct"]:.1f}%</div></div>
                </div>
            </div>
            """,
            unsafe_allow_html=True,
        )

    left, right = st.columns(2)
    with left:
        section_title("Budget vs Actual vs Harga Jual", "blue")
        fig_bar = go.Figure()
        for name, column, color in [
            ("Budget", "Budget", "#AED6F1"),
            ("Actual", "Actual", "#1A5276"),
            ("Harga Jual", "Sales", "#A9DFBF"),
        ]:
            fig_bar.add_bar(x=type_summary["Jenis"], y=type_summary[column] / IDR_M, name=name, marker_color=color)
        fig_bar.update_layout(**LAYOUT_BASE, barmode="group", height=360, uniformtext_minsize=11, uniformtext_mode="show", yaxis=dict(**AX, title="Juta Rupiah"), legend=LEGEND_STYLE, margin=dict(t=72, b=20, l=10, r=20))
        st.plotly_chart(fig_bar, use_container_width=True)
    with right:
        section_title("Margin % dan Utilization %", "orange")
        fig_mix = make_subplots(specs=[[{"secondary_y": True}]])
        fig_mix.add_bar(x=type_summary["Jenis"], y=type_summary["Margin_Pct"], name="Margin %", marker_color=["#1A5276", "#B7540A"][: len(type_summary)])
        fig_mix.add_scatter(x=type_summary["Jenis"], y=type_summary["Utilization"], name="Utilization %", mode="markers+text", marker=dict(size=16, color="#E67E22"), text=type_summary["Utilization"].apply(lambda x: f"{x:.1f}%"), textposition="top center", secondary_y=True)
        fig_mix.update_layout(**LAYOUT_BASE, height=360, uniformtext_minsize=11, uniformtext_mode="show", legend=LEGEND_STYLE, margin=dict(t=72, b=20, l=10, r=20))
        fig_mix.update_yaxes(title_text="Margin %", secondary_y=False)
        fig_mix.update_yaxes(title_text="Utilization %", secondary_y=True)
        st.plotly_chart(fig_mix, use_container_width=True)

    section_title("Surplus / Defisit Budget per Jenis", "purple")
    st.markdown(
        alert_box(
            "Rumus yang dipakai: Selisih Budget = Budget - Actual. Nilai positif berarti surplus dari budget, sedangkan nilai negatif berarti defisit dari budget.",
            "info",
        ),
        unsafe_allow_html=True,
    )
    variance_chart = go.Figure(
        go.Bar(
            x=type_summary["Jenis"],
            y=type_summary["Budget_Gap"] / IDR_M,
            marker_color=["#27AE60" if x > 0 else "#E74C3C" if x < 0 else "#1A5276" for x in type_summary["Budget_Gap"]],
            text=type_summary["Budget_Gap"].apply(
                lambda x: f"{'Surplus' if x > 0 else 'Defisit' if x < 0 else 'On Budget'} | {format_idr(abs(x))}"
            ),
            textposition="outside",
            textfont=dict(size=12, color="#1C2833"),
            cliponaxis=False,
        )
    )
    variance_chart.add_hline(y=0, line_color="#566573", line_width=1.5, line_dash="dot")
    variance_chart.update_layout(
        **LAYOUT_BASE,
        height=360,
        yaxis=dict(**AX, title="Selisih Budget (Juta Rupiah)"),
        xaxis=dict(**AX, title="Jenis"),
        margin=dict(t=50, b=20, l=10, r=70),
    )
    st.plotly_chart(variance_chart, use_container_width=True)


def render_tab_po(df, po_data):
    section_title("PO & Dokumen Pendukung", "teal")
    if po_data is None or po_data.empty:
        st.markdown(
            alert_box(
                "File yang di-upload belum memiliki sheet PO yang bisa dibaca otomatis. "
                "Kalau ingin analisis tanggal PO, supplier, payment term, dan delivery, tambahkan sheet seperti `List PO` dengan kolom Document No, Date, Supplier, dan Total Price.",
                "yellow",
            ),
            unsafe_allow_html=True,
        )
        return

    po_summary = build_po_summary(po_data)
    po_bridge = build_po_bridge(df, po_data)
    po_validation = build_po_validation(df, po_data)
    total_po = po_summary["Total_PO"].sum() if not po_summary.empty else 0
    valid_dates = po_data["Date"].dropna() if "Date" in po_data.columns else []
    date_range = "-"
    if len(valid_dates) > 0:
        date_range = f"{valid_dates.min().date()} s/d {valid_dates.max().date()}"
    linked_docs = int(po_bridge["Found_In_PO_List"].sum()) if not po_bridge.empty and "Found_In_PO_List" in po_bridge.columns else 0

    c1, c2, c3, c4 = st.columns(4)
    c1.markdown(kpi("Jumlah Dokumen", f"{po_summary['Document No'].nunique()} PO/SPK", f"{len(po_data)} baris item PO", "blue"), unsafe_allow_html=True)
    c2.markdown(kpi("Total Nilai PO", format_idr(total_po), "Akumulasi dari sheet List PO", "teal"), unsafe_allow_html=True)
    c3.markdown(kpi("Supplier", f"{po_data['Supplier'].nunique()} vendor", "Sumber pembelian / jasa", "purple"), unsafe_allow_html=True)
    c4.markdown(kpi("Periode PO", date_range, f"{linked_docs} referensi cocok ke costing", "green" if linked_docs else "yellow"), unsafe_allow_html=True)

    st.markdown(
        alert_box(
            "Insight PO ini membantu menjawab pertanyaan yang sebelumnya sulit dijelaskan dari costing saja: biaya muncul dari PO mana, tanggal dokumen kapan, supplier siapa, dan payment term apa.",
            "info",
        ),
        unsafe_allow_html=True,
    )

    v1, v2, v3 = st.columns(3)
    v1.markdown(
        info_box("Referensi PO Cocok", f"{po_validation['po_references_found']} referensi", "Nomor PO/SPK di costing ditemukan di List PO.", "green"),
        unsafe_allow_html=True,
    )
    v2.markdown(
        info_box("Referensi PO Tidak Cocok", f"{po_validation['po_references_missing']} referensi", "Perlu cek format penulisan PO atau kelengkapan List PO.", "red" if po_validation["po_references_missing"] else "blue"),
        unsafe_allow_html=True,
    )
    v3.markdown(
        info_box("Item Aktif Tanpa Catatan PO", f"{po_validation['rows_without_po_note']} item", "Item aktif yang belum punya catatan PO/SPK lebih sulit ditelusuri.", "yellow" if po_validation["rows_without_po_note"] else "green"),
        unsafe_allow_html=True,
    )

    if po_validation["missing_references"]:
        st.markdown(
            alert_box(
                "Nomor referensi berikut belum ditemukan di sheet List PO: "
                + ", ".join(po_validation["missing_references"]),
                "warn",
            ),
            unsafe_allow_html=True,
        )

    left, right = st.columns([1.15, 1])
    with left:
        section_title("Nilai PO per Supplier", "purple")
        supplier_summary = (
            po_data.groupby("Supplier")
            .agg(Item=("Deskripsi", "count"), Total=("Total Price", "sum"))
            .reset_index()
            .sort_values("Total", ascending=True)
        )
        if not supplier_summary.empty:
            fig_supplier = go.Figure(
                go.Bar(
                    x=supplier_summary["Total"] / IDR_M,
                    y=supplier_summary["Supplier"],
                    orientation="h",
                    marker_color="#1A5276",
                    text=supplier_summary["Total"].apply(format_idr),
                    textposition="outside",
                    textfont=dict(size=12, color="#1C2833"),
                    cliponaxis=False,
                )
            )
            fig_supplier.update_layout(**LAYOUT_BASE, height=max(320, len(supplier_summary) * 42 + 80), uniformtext_minsize=11, uniformtext_mode="show", xaxis=dict(**AX, title="Juta Rupiah"), yaxis=dict(**AX, title="Supplier"), margin=dict(t=24, b=20, l=10, r=115))
            st.plotly_chart(fig_supplier, use_container_width=True)

    with right:
        section_title("Nilai PO per Bulan", "teal")
        if "Date" in po_data.columns and po_data["Date"].notna().any():
            month_summary = po_data.copy()
            month_summary["Bulan"] = month_summary["Date"].dt.to_period("M").astype(str)
            month_summary = month_summary.groupby("Bulan").agg(Total=("Total Price", "sum"), Item=("Deskripsi", "count")).reset_index()
            fig_month = go.Figure(
                go.Bar(
                    x=month_summary["Bulan"],
                    y=month_summary["Total"] / IDR_M,
                    marker_color="#0E6655",
                    text=month_summary["Total"].apply(format_idr),
                    textposition="outside",
                    textfont=dict(size=12, color="#1C2833"),
                    cliponaxis=False,
                )
            )
            fig_month.update_layout(**LAYOUT_BASE, height=320, uniformtext_minsize=11, uniformtext_mode="show", yaxis=dict(**AX, title="Juta Rupiah"), xaxis=dict(**AX, title="Bulan PO"), margin=dict(t=24, b=20, l=10, r=80))
            st.plotly_chart(fig_month, use_container_width=True)

    section_title("Ringkasan Dokumen PO/SPK", "blue")
    show_po = po_summary.copy()
    if not show_po.empty:
        show_po["Tanggal"] = show_po["Tanggal"].dt.strftime("%Y-%m-%d").fillna("-")
        show_po["Total_PO"] = show_po["Total_PO"].apply(format_idr)
        show_po = show_po.rename(columns={"Document No": "No Dokumen", "Total_PO": "Total PO"})
        st.dataframe(show_po, use_container_width=True, hide_index=True, height=360)

    section_title("Kecocokan Referensi Costing ke PO", "orange")
    if po_bridge.empty:
        st.markdown(
            alert_box(
                "Belum ada referensi PO yang bisa dicocokkan dari kolom Catatan costing. Ini bukan berarti PO tidak ada, tetapi format catatan belum cukup konsisten untuk mapping otomatis.",
                "yellow",
            ),
            unsafe_allow_html=True,
        )
    else:
        bridge_show = po_bridge.copy()
        if "Tanggal" in bridge_show.columns:
            bridge_show["Tanggal"] = bridge_show["Tanggal"].dt.strftime("%Y-%m-%d").fillna("-")
        for col in ["Ext_BP", "Ext_Actual", "Ext_Unit_Price", "Total_PO"]:
            if col in bridge_show.columns:
                bridge_show[col] = bridge_show[col].apply(format_idr)
        bridge_show = bridge_show.rename(
            columns={
                "Document No": "No Dokumen",
                "Deskripsi_Costing": "Item Costing",
                "Ext_BP": "Budget",
                "Ext_Actual": "Actual",
                "Ext_Unit_Price": "Harga Jual",
                "Found_In_PO_List": "Ada di List PO",
                "Total_PO": "Total PO",
            }
        )
        st.dataframe(bridge_show, use_container_width=True, hide_index=True, height=360)


def render_tab_lvp(df_all, df_scope):
    lvp_label = get_category_display_name("LVP")
    section_title(lvp_label, "purple")
    lvp_parent = build_lvp_parent(df_all)
    if lvp_parent.empty:
        st.markdown(
            alert_box(f"Dataset aktif tidak memiliki kategori {lvp_label}. Tab ini hanya tampil untuk proyek yang memiliki paket panel tersebut.", "info"),
            unsafe_allow_html=True,
        )
        return

    lvp_budget = lvp_parent["Ext_BP"].sum()
    lvp_actual = lvp_parent["Ext_Actual"].sum()
    lvp_sales = lvp_parent["Ext_Unit_Price"].sum()
    lvp_margin = lvp_sales - lvp_actual
    lvp_gap = lvp_budget - lvp_actual
    lvp_util = (lvp_actual / lvp_budget * 100) if lvp_budget > 0 else 0
    lvp_pct = (lvp_margin / lvp_sales * 100) if lvp_sales > 0 else 0

    c1, c2, c3, c4, c5 = st.columns(5)
    c1.markdown(
        kpi(f"Budget {lvp_label}", format_idr(lvp_budget), "Nilai rencana paket", "purple"),
        unsafe_allow_html=True,
    )
    c2.markdown(
        kpi(
            f"Actual {lvp_label}",
            format_idr(lvp_actual),
            f"Utilization {lvp_util:.1f}% dari budget",
            "red" if lvp_util > 100 else "green",
        ),
        unsafe_allow_html=True,
    )
    c3.markdown(
        kpi("Harga Jual Paket", format_idr(lvp_sales), "Nilai kontrak / UP", "teal"),
        unsafe_allow_html=True,
    )
    c4.markdown(
        kpi(
            "Selisih Budget",
            format_idr(abs(lvp_gap)),
            "Surplus dari budget" if lvp_gap >= 0 else "Defisit dari budget",
            "green" if lvp_gap >= 0 else "red",
        ),
        unsafe_allow_html=True,
    )
    c5.markdown(
        kpi(
            "Margin Paket",
            format_idr(lvp_margin),
            f"Margin {lvp_pct:.1f}% dari harga jual",
            "green" if lvp_margin >= 0 else "red",
        ),
        unsafe_allow_html=True,
    )

    lvp_detail_count = len(lvp_parent) + len(df_scope)
    st.markdown(
        alert_box(
            f"{lvp_label} terdiri dari <b>{lvp_detail_count} rincian komponen paket</b>. "
            f"Nilai budget, actual, dan harga jual paket dicatat pada baris {lvp_label} sebagai <b>baris pembawa nilai paket</b>, "
            "sedangkan rincian komponen lainnya hanya menjelaskan isi paket dan <b>tidak dihitung sebagai biaya tambahan</b> agar tidak double count.",
            "info",
        ),
        unsafe_allow_html=True,
    )

    lvp_parent["Label"] = lvp_parent.apply(lambda row: short_label(row["Deskripsi"], row["Kategori"], row["Tipe_Item"], 38), axis=1)
    fig = go.Figure()
    fig.add_bar(x=lvp_parent["Label"], y=lvp_parent["Ext_BP"] / IDR_M, name="Budget", marker_color="#D9D2E9")
    fig.add_bar(x=lvp_parent["Label"], y=lvp_parent["Ext_Actual"] / IDR_M, name="Actual", marker_color="#7D3C98")
    fig.add_bar(x=lvp_parent["Label"], y=lvp_parent["Ext_Unit_Price"] / IDR_M, name="Harga Jual", marker_color="#B6D7A8")
    fig.update_layout(**LAYOUT_BASE, barmode="group", height=340, uniformtext_minsize=11, uniformtext_mode="show", yaxis=dict(**AX, title="Juta Rupiah"), legend=LEGEND_STYLE, margin=dict(t=72, b=20, l=10, r=20))
    st.plotly_chart(fig, use_container_width=True)

    if not df_scope.empty:
        section_title(f"{lvp_detail_count} Rincian Komponen dalam {lvp_label}", "purple")
        st.markdown(
            alert_box(
                "Catatan pembacaan: jangan menyebut ini sebagai 1 induk + 9 komponen saat presentasi. "
                "Lebih aman disebut <b>10 rincian komponen paket</b>, dengan satu baris sebagai pembawa nilai paket dan baris lain sebagai rincian isi paket.",
                "yellow",
            ),
            unsafe_allow_html=True,
        )
        pd = __import__("pandas")
        parent_rows = lvp_parent.copy()
        scope_rows = df_scope.copy()
        parent_rows["Peran_Paket"] = "Pembawa Nilai Paket"
        scope_rows["Peran_Paket"] = "Rincian Isi Paket"
        lvp_details = pd.concat([parent_rows, scope_rows], ignore_index=True, sort=False)
        lvp_details["No"] = range(1, len(lvp_details) + 1)
        show_cols = [
            c
            for c in [
                "No",
                "Peran_Paket",
                "Deskripsi",
                "Merk",
                "Jumlah",
                "Satuan",
                "Referensi",
                "Ext_BP",
                "Ext_Actual",
                "Ext_Unit_Price",
                "Catatan",
            ]
            if c in lvp_details.columns
        ]
        lvp_show = lvp_details[show_cols].copy()
        lvp_show = lvp_show.rename(
            columns={
                "Peran_Paket": "Peran dalam Paket",
                "Ext_BP": "Budget",
                "Ext_Actual": "Actual",
                "Ext_Unit_Price": "Harga Jual",
            }
        )
        for col in ["Budget", "Actual", "Harga Jual"]:
            if col in lvp_show.columns:
                lvp_show[col] = lvp_show[col].apply(format_idr)
        st.dataframe(lvp_show.reset_index(drop=True), use_container_width=True, hide_index=True, height=430)


def render_tab_data(df, df_all, df_fin, file_name, show_scope):
    section_title("Data Lengkap")
    st.markdown(
        alert_box(
            "Bagian ini menampilkan data proyek yang sudah disesuaikan untuk kebutuhan dashboard. Tabel utama dipakai untuk penelusuran detail item, sedangkan Riwayat Upload dipakai untuk melihat catatan file yang pernah diproses beserta ringkasan nilainya.",
            "info",
        ),
        unsafe_allow_html=True,
    )
    c1, c2, c3, c4 = st.columns([3, 1, 1, 1])
    with c1:
        keyword = st.text_input("Cari item", "", key="search_full")
    safe_name = file_name.replace(" ", "_").lower()
    with c2:
        st.download_button("Download CSV (filter aktif)", df.to_csv(index=False).encode(), f"{safe_name}_filtered.csv", "text/csv")
    with c3:
        st.download_button("Download CSV (semua data)", df_all.to_csv(index=False).encode(), f"{safe_name}_all.csv", "text/csv")
    with c4:
        payload = build_share_payload(file_name, df, compute_metrics(df, st.session_state["df_scope"]))
        st.download_button(
            "Download JSON Summary",
            __import__("json").dumps(payload, ensure_ascii=False, indent=2).encode("utf-8"),
            f"{safe_name}_summary.json",
            "application/json",
        )

    st.markdown(
        """
        <div style='margin:4px 0 12px'>
            <span class='data-tag'>Finance review</span>
            <span class='data-tag'>Accounting follow-up</span>
            <span class='data-tag'>Project control tracking</span>
            <span class='data-tag'>Share-ready output</span>
        </div>
        """,
        unsafe_allow_html=True,
    )

    base = df_all.copy() if show_scope else df_fin.copy()
    if keyword:
        mask = base["Deskripsi"].str.contains(keyword, case=False, na=False)
        if "Merk" in base.columns:
            mask = mask | base["Merk"].astype(str).str.contains(keyword, case=False, na=False)
        base = base[mask]

    if "Kategori_Asli" in base.columns:
        base = base.copy()
        base["Kategori"] = get_display_category(base)

    base_display = base.copy()
    if "Status_Budget_Bersih" in base_display.columns:
        base_display["Status_Budget"] = base_display["Status_Budget_Bersih"]
    packaged_scope_mask = (
        base_display["Is_Scope"].astype(bool)
        & base_display["Tipe_Item"].astype(str).eq("Komponen Sepaket")
    ) if {"Is_Scope", "Tipe_Item"}.issubset(base_display.columns) else None
    if packaged_scope_mask is not None and packaged_scope_mask.any():
        base_display.loc[packaged_scope_mask, "Status_Budget"] = "Surplus dari Budget"
    st.dataframe(style_table(base_display), use_container_width=True, height=580)
    st.caption(f"{len(base)} baris ({(~base['Is_Scope']).sum()} item keuangan + {base['Is_Scope'].sum()} komponen sepaket)")

    section_title("Riwayat Upload", "teal")
    st.markdown(
        alert_box(
            "Riwayat Upload menyimpan daftar file yang pernah diproses oleh dashboard beserta ringkasan jumlah baris, budget, actual, harga jual, dan margin pada saat file diunggah. Tombol muat ulang digunakan untuk membaca ulang data riwayat terbaru dari penyimpanan lokal, tanpa mengubah proyek yang sedang aktif dibuka.",
            "info",
        ),
        unsafe_allow_html=True,
    )
    r1, r2 = st.columns([6, 1.2])
    with r2:
        if st.button("Refresh History", key="refresh_upload_history", use_container_width=True):
            st.session_state["history_refreshed_at"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            st.rerun()
    refreshed_at = st.session_state.get("history_refreshed_at", "-")
    st.caption(f"Pembaruan riwayat terakhir: {refreshed_at}")
    history_df = load_upload_history()
    if history_df.empty:
        st.markdown(alert_box("Belum ada riwayat upload yang tersimpan.", "info"), unsafe_allow_html=True)
    else:
        show_history = history_df.copy()
        for col in ["total_budget", "total_actual", "total_sales", "budget_gap", "margin_value"]:
            if col in show_history.columns:
                show_history[col] = show_history[col].apply(format_idr)
        if "margin_pct" in show_history.columns:
            show_history["margin_pct"] = show_history["margin_pct"].apply(lambda x: f"{x:.1f}%")
        show_history = show_history.rename(
            columns={
                "uploaded_at": "Waktu Upload",
                "uploaded_by": "User",
                "file_name": "Nama File",
                "rows_total": "Total Baris",
                "rows_finance": "Baris Finance",
                "rows_scope": "Baris Scope",
                "total_budget": "Budget",
                "total_actual": "Actual",
                "total_sales": "Harga Jual",
                "budget_gap": "Selisih Budget",
                "margin_value": "Margin",
                "margin_pct": "Margin %",
            }
        )
        st.dataframe(show_history, use_container_width=True, hide_index=True, height=300)


def main():
    set_page()
    inject_css()

    category, classifications, ket, show_scope = render_sidebar()
    if "df_all" not in st.session_state:
        render_upload_page()

    df_all = st.session_state["df_all"]
    df_fin = st.session_state["df_fin"]
    df_scope = st.session_state["df_scope"]
    po_data = st.session_state.get("po_data")
    file_name = st.session_state.get("file_name", "Project")

    df = apply_filters(df_fin, category, classifications, ket)
    metrics = compute_metrics(df, df_scope)

    render_header(file_name)
    render_kpis(df, df_fin, df_scope, metrics)
    render_alerts(metrics)

    tab1, tab2, tab3, tab4, tab5, tab6, tab7, tab8 = st.tabs(
        [
            "Ringkasan Keuangan",
            "Management Decision",
            "Comparison Project",
            "Insight & Tindak Lanjut",
            "Material vs Jasa",
            "PO & Dokumen",
            get_category_display_name("LVP"),
            "Data Lengkap",
        ]
    )

    with tab1:
        render_tab_finance(df, df_all, metrics)
    with tab2:
        render_tab_management(file_name, df, df_all, df_scope, metrics)
    with tab3:
        render_tab_comparison(file_name, df, df_scope)
    with tab4:
        render_tab_insight(file_name, df, df_all, metrics)
    with tab5:
        render_tab_material_vs_jasa(df)
    with tab6:
        render_tab_po(df, po_data)
    with tab7:
        render_tab_lvp(df_all, df_scope)
    with tab8:
        render_tab_data(df, df_all, df_fin, file_name, show_scope)

    st.markdown(
        "<div class='footer-note'>PT Kresna Karya Teknologi | Powered by Starup Vision Technology Integrator</div>",
        unsafe_allow_html=True,
    )
