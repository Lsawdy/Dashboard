import os
import hashlib
import sqlite3
from datetime import datetime

import plotly.graph_objects as go
import streamlit as st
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
    y=1.12,
    font=dict(size=12, color="#1B2631"),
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


def inject_css():
    st.markdown(
        """
        <style>
        .stApp {background:#F4F7FB;}
        .main .block-container {padding-top:1rem;padding-bottom:2rem;max-width:1550px;}
        section[data-testid="stSidebar"]{background:linear-gradient(180deg,#0D1B2A,#16324F);}
        section[data-testid="stSidebar"] *{color:#EAF4FB!important;}
        section[data-testid="stSidebar"] hr{border-color:#36526D!important;}
        .hero{
            background:linear-gradient(120deg,#0D1B2A,#1A5276 55%,#0E6655);
            border-radius:20px;padding:26px 30px;margin-bottom:18px;
            box-shadow:0 10px 30px rgba(0,0,0,.12);
        }
        .hero h1{color:#fff;margin:0;font-size:32px;font-weight:900;line-height:1.15;}
        .hero p{color:#D6EAF8;margin:9px 0 0;font-size:16px;line-height:1.7;}
        .section-label{
            margin:8px 0 10px;font-size:14px;font-weight:900;color:#4B5D70;
            text-transform:uppercase;letter-spacing:.7px;
        }
        .kpi{
            background:#fff;border-radius:16px;padding:18px 20px;border-top:6px solid #2471A3;
            box-shadow:0 6px 18px rgba(0,0,0,.06);min-height:138px;margin-bottom:10px;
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
        .kpi-lbl{font-size:14px;color:#4B5D70;font-weight:900;text-transform:uppercase;letter-spacing:.5px;line-height:1.4;}
        .kpi-val{font-size:31px;font-weight:900;color:#17202A;margin:10px 0 4px;line-height:1.1;}
        .kpi-sub{font-size:15px;color:#566573;line-height:1.6;}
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
        .stTabs [data-baseweb="tab"]{font-size:15px;font-weight:800;padding:12px 14px;color:#1C2833!important;}
        div[data-testid="stMetric"]{
            background:#fff;border:1px solid #E5E8EC;border-radius:14px;padding:14px 16px;box-shadow:0 2px 10px rgba(0,0,0,.04);
        }
        div[data-testid="stMetricLabel"] p{font-size:14px!important;font-weight:800!important;color:#5D6D7E!important;}
        div[data-testid="stMetricValue"]{font-size:28px!important;font-weight:900!important;color:#1B2631!important;}
        div[data-testid="stMetricDelta"]{font-size:14px!important;font-weight:700!important;}
        .footer-note{text-align:center;padding:22px 0 8px;border-top:1px solid #E5E8EC;margin-top:24px;color:#7B8A8B;font-size:13px;}
        .js-plotly-plot .plotly .legend text{fill:#1B2631!important;}
        .js-plotly-plot .plotly .legendtitletext{fill:#1B2631!important;}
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
                <div style='font-size:14px;color:#BFD7EA;margin-top:4px'>Finance, Accounting, Project Control Dashboard</div>
            </div>
            """,
            unsafe_allow_html=True,
        )
        st.markdown("<hr style='margin:12px 0'>", unsafe_allow_html=True)
        has_data = "df_all" in st.session_state
        if has_data:
            st.markdown(
                "<div style='font-size:13px;font-weight:800;color:#EAF4FB;margin-bottom:6px'>Ganti / Upload File Baru</div>",
                unsafe_allow_html=True,
            )
            st.markdown("<div class='sb-up'>", unsafe_allow_html=True)
            sb_file = st.file_uploader("", type=["xlsx"], key="sb_up", label_visibility="collapsed")
            st.markdown("</div>", unsafe_allow_html=True)
            if sb_file is not None:
                with st.spinner("Memuat file baru..."):
                    cached_load_file.clear()
                    cached_load_po.clear()
                    file_bytes = sb_file.getvalue()
                    df_all = cached_load_file(file_bytes)
                    po_data = cached_load_po(file_bytes)
                    file_name = sb_file.name.replace(".xlsx", "").replace("_", " ").title()
                    store_dataset(df_all, file_name, po_data)
                    save_upload_history(
                        file_name,
                        file_bytes,
                        df_all,
                        st.session_state["df_fin"],
                        st.session_state["df_scope"],
                    )
                st.rerun()
            st.markdown("<hr>", unsafe_allow_html=True)

        if has_data:
            df_fin_sb = st.session_state["df_fin"]
            st.markdown("**Filter Data**")
            category_options = ["Semua"] + sorted(df_fin_sb["Kategori"].dropna().unique().tolist())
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


def store_dataset(df_all, file_name, po_data=None):
    st.session_state["df_all"] = df_all
    st.session_state["df_fin"] = df_all[df_all["Tipe_Item"].isin(["Item Satuan", "Item Sepaket"])].copy()
    st.session_state["df_scope"] = df_all[df_all["Tipe_Item"] == "Komponen Sepaket"].copy()
    st.session_state["po_data"] = po_data if po_data is not None else None
    st.session_state["file_name"] = file_name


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
                <div style='font-size:15px;color:#5D6D7E;margin-top:6px'>Upload file Excel proyek untuk melihat posisi budget, actual, margin, dan tindak lanjut.</div>
            </div>
            """,
            unsafe_allow_html=True,
        )
        st.markdown(
            """
            <div class='upload-top'>
                <div style='font-size:20px;font-weight:800;color:#1A5276;margin-bottom:8px'>Upload File Excel Project</div>
                <div style='font-size:14px;color:#5D6D7E;line-height:1.8'>
                    Pilih file <b>.xlsx</b> proyek apa pun.<br>
                    Dashboard akan otomatis terbentuk setelah file dipilih.
                </div>
            </div>
            """,
            unsafe_allow_html=True,
        )
        uploaded = st.file_uploader("", type=["xlsx"], key="main_upload", label_visibility="collapsed")
        if uploaded is not None:
            with st.spinner("Memproses file..."):
                cached_load_file.clear()
                cached_load_po.clear()
                file_bytes = uploaded.getvalue()
                df_all = cached_load_file(file_bytes)
                po_data = cached_load_po(file_bytes)
                file_name = uploaded.name.replace(".xlsx", "").replace("_", " ").title()
                store_dataset(df_all, file_name, po_data)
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
    main_col, action_col, btn_col = st.columns([5, 1.3, 1])
    with main_col:
        st.markdown(
            f"""
            <div class='hero'>
                <h1>{file_name}</h1>
                <p>
                    Tampilan ini difokuskan untuk tim finance, accounting, dan project control.
                    Dashboard menyorot area yang paling penting: posisi budget, realisasi biaya, margin, biaya yang masih parkir, dan tindak lanjut yang perlu dilakukan.
                </p>
            </div>
            """,
            unsafe_allow_html=True,
        )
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
            for key in ["df_all", "df_fin", "df_scope", "po_data", "file_name"]:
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
    lvp_items = int((df_fin["Kategori"] == "LVP").sum()) + int(df_scope.shape[0])
    d5.markdown(
        kpi(
            "Status STOP / LVP",
            f"{metrics['counts']['stop']} STOP",
            f"{lvp_items} item terkait paket LVP" if lvp_items > 0 else "Tidak ada paket LVP",
            "purple" if lvp_items > 0 else "gray",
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


def render_tab_finance(df, metrics):
    category_summary = build_category_summary(df)
    margin_table = build_margin_table(df)
    variance_info = build_budget_variance_explanation(metrics)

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
                    <h4>{row["Kategori"]}</h4>
                    <p>
                        Budget: <b>{format_idr(row["Budget"])}</b> |
                        Actual: <b style='color:{util_color}'>{format_idr(row["Actual"])}</b> |
                        Harga Jual: <b>{format_idr(row["Sales"])}</b> |
                        Selisih Budget: <b style='color:{gap_color}'>{format_idr(abs(row["Budget_Gap"]))}</b> |
                        Margin: <b style='color:{margin_color}'>{format_idr(abs(row["Margin_Value"]))}</b>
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
                x=category_summary["Kategori"],
                y=category_summary["Budget_Gap"] / IDR_M,
                marker_color=["#27AE60" if x >= 0 else "#E74C3C" for x in category_summary["Budget_Gap"]],
                text=category_summary["Budget_Gap"].apply(lambda x: format_idr(abs(x))),
                textposition="outside",
                textfont=dict(size=12, color="#2C3E50"),
            )
        )
        fig_gap.add_hline(y=0, line_color="#2C3E50", line_width=1.5, line_dash="dot")
        fig_gap.update_layout(**LAYOUT_BASE, height=420, yaxis=dict(**AX, title="Juta Rupiah"), margin=dict(t=40, b=20, l=10, r=10))
        st.plotly_chart(fig_gap, use_container_width=True)

    group_chart = go.Figure()
    group_chart.add_bar(x=category_summary["Kategori"], y=category_summary["Budget"] / IDR_M, name="Budget", marker_color="#AED6F1")
    group_chart.add_bar(x=category_summary["Kategori"], y=category_summary["Actual"] / IDR_M, name="Actual", marker_color="#1A5276")
    group_chart.add_bar(x=category_summary["Kategori"], y=category_summary["Sales"] / IDR_M, name="Harga Jual", marker_color="#A9DFBF")
    group_chart.update_layout(**LAYOUT_BASE, barmode="group", height=380, yaxis=dict(**AX, title="Juta Rupiah"), legend=LEGEND_STYLE, margin=dict(t=40, b=20, l=10, r=10))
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
                customdata=margin_table["Margin_Rp"] / IDR_M,
                hovertemplate="%{y}<br>Margin: %{x:.1f}% | Rp %{customdata:.1f} jt<extra></extra>",
            )
        )
        fig_margin.add_vline(x=0, line_color="#E74C3C", line_width=1.5, line_dash="dot")
        fig_margin.add_vline(x=15, line_color="#E67E22", line_width=1, line_dash="dash")
        fig_margin.update_layout(**LAYOUT_BASE, height=max(320, len(margin_table) * 46 + 60), xaxis=dict(**AX, title="Margin %"), yaxis=dict(**AX, title=""), margin=dict(t=10, b=10, l=10, r=110))
        st.plotly_chart(fig_margin, use_container_width=True)


def render_tab_management(file_name, df, df_all, df_scope, metrics):
    quality_checks, quality_score = build_data_quality_checks(df_all)
    decision = build_management_decision_summary(file_name, df, metrics, quality_score)
    variance_info = build_budget_variance_explanation(metrics)
    priority_df = build_priority_table(df)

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
                "PIC Rekomendasi": item["owner"],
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
                    "Jenis",
                    "Ket",
                    "Ext_BP",
                    "Ext_Actual",
                    "Priority_Level",
                    "Priority_Score",
                    "Priority_Reason",
                    "Recommended_Owner",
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
                "Recommended_Owner": "PIC",
            }
        )
        for col in ["Budget", "Actual"]:
            if col in priority_show.columns:
                priority_show[col] = priority_show[col].apply(format_idr)
        st.dataframe(priority_show, use_container_width=True, hide_index=True, height=390)

    section_title("Project Comparison", "blue")
    st.markdown(
        alert_box(
            "Untuk membandingkan Krebet dan Karawang dalam satu layar, upload file project tambahan di bawah ini. Dashboard akan menghitung health score, margin, unplanned cost, STOP exposure, dan revenue tertahan per project.",
            "info",
        ),
        unsafe_allow_html=True,
    )
    compare_files = st.file_uploader(
        "Upload file pembanding (.xlsx)",
        type=["xlsx"],
        accept_multiple_files=True,
        key="compare_projects",
    )

    profiles = [build_project_profile(file_name, df, df_scope)]
    if compare_files:
        for uploaded in compare_files:
            try:
                comp_all = cached_load_file(uploaded.getvalue())
                comp_fin = comp_all[comp_all["Tipe_Item"].isin(["Item Satuan", "Item Sepaket"])].copy()
                comp_scope = comp_all[comp_all["Tipe_Item"] == "Komponen Sepaket"].copy()
                comp_name = uploaded.name.replace(".xlsx", "").replace("_", " ").title()
                profiles.append(build_project_profile(comp_name, comp_fin, comp_scope))
            except Exception as exc:
                st.markdown(alert_box(f"File {uploaded.name} gagal diproses: {exc}", "err"), unsafe_allow_html=True)

    profile_df = __import__("pandas").DataFrame(profiles)
    if not profile_df.empty:
        chart_df = profile_df.copy()
        fig_compare = go.Figure()
        fig_compare.add_bar(x=chart_df["Project"], y=chart_df["Margin"] / IDR_M, name="Margin", marker_color="#1A7A4A")
        fig_compare.add_bar(x=chart_df["Project"], y=chart_df["Unplanned Cost"] / IDR_M, name="Unplanned Cost", marker_color="#E67E22")
        fig_compare.add_bar(x=chart_df["Project"], y=chart_df["STOP Actual"] / IDR_M, name="STOP Actual", marker_color="#A93226")
        fig_compare.update_layout(**LAYOUT_BASE, barmode="group", height=360, yaxis=dict(**AX, title="Juta Rupiah"), legend=LEGEND_STYLE, margin=dict(t=40, b=20, l=10, r=10))
        st.plotly_chart(fig_compare, use_container_width=True)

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
        st.dataframe(display_df, use_container_width=True, hide_index=True, height=260)


def render_tab_comparison(file_name, df, df_scope):
    section_title("Comparison Project", "blue")
    st.markdown(
        alert_box(
            "Gunakan tab ini untuk membandingkan project aktif dengan file project lain seperti Krebet dan Karawang. "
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
        yaxis=dict(**AX, title="Juta Rupiah"),
        legend=LEGEND_STYLE,
        margin=dict(t=45, b=25, l=10, r=10),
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


def render_tab_insight(file_name, df, df_all, metrics):
    insights = build_project_insights(df, metrics)
    dataset_notes = build_dataset_specific_insights(file_name, df, metrics)
    recommendations = build_action_recommendations()
    quality_checks, quality_score = build_data_quality_checks(df_all)
    priority_df = build_priority_table(df)

    section_title("Insight Utama dari Dataset", "purple")
    cols = st.columns(3)
    for idx, insight in enumerate(insights):
        with cols[idx % 3]:
            st.markdown(
                info_box(insight["title"], insight["value"], insight["body"], insight["tone"]),
                unsafe_allow_html=True,
            )

    section_title("Ringkasan yang Bisa Dibawa ke Atasan", "teal")
    summary_text = build_executive_summary(file_name, df, metrics)
    st.markdown(
        alert_box(
            "Bagian ini merangkum hal paling penting agar hasil kerja Anda tidak hanya berhenti di dashboard, tetapi bisa dipakai sebagai bahan diskusi dengan finance manager, accounting, procurement, dan project control.",
            "info",
        ),
        unsafe_allow_html=True,
    )
    st.text_area("Executive Summary", summary_text, height=260)

    if dataset_notes:
        section_title("Insight Spesifik Proyek", "purple")
        note_cols = st.columns(min(3, len(dataset_notes)))
        for idx, note in enumerate(dataset_notes):
            with note_cols[idx % len(note_cols)]:
                st.markdown(
                    info_box(note["title"], note["value"], note["body"], note["tone"]),
                    unsafe_allow_html=True,
                )

    section_title("Makna Kondisi Material / Jasa / Unplanned Cost", "teal")
    st.markdown(
        """
        <div class='status-card' style='border-left-color:#B7950B'>
            <h4>Material dengan Budget Tersedia tetapi Actual Masih 0</h4>
            <p>
                Kondisi ini dapat mengindikasikan bahwa kebutuhan material belum direalisasikan melalui pembelian baru.
                Kemungkinan penyebabnya adalah pemakaian stok existing, proses procurement belum selesai, atau pencatatan actual belum dilakukan.
            </p>
        </div>
        <div class='status-card' style='border-left-color:#0E6655'>
            <h4>Jasa dengan Budget Tersedia tetapi Actual Masih 0</h4>
            <p>
                Kondisi ini menunjukkan biaya jasa belum terealisasi atau belum tercatat.
                Bisa berarti pekerjaan belum dilaksanakan, masih ditunda, invoice vendor belum masuk, atau masih perlu verifikasi dengan tim lapangan / proyek.
            </p>
        </div>
        <div class='status-card' style='border-left-color:#B7540A'>
            <h4>Item dengan Budget = 0 dan UP = 0 tetapi Ada Actual Cost</h4>
            <p>
                Kondisi ini mengindikasikan adanya biaya yang tidak direncanakan secara rinci sejak awal budgeting.
                Umumnya masuk kategori unplanned cost, biaya tambahan, atau biaya miscellaneous yang perlu diverifikasi lebih lanjut.
            </p>
        </div>
        """,
        unsafe_allow_html=True,
    )

    section_title("Data Quality Check", "yellow")
    qc_cols = st.columns(4)
    qc_cols[0].markdown(info_box("Quality Score", f"{quality_score}/100", "Semakin tinggi nilainya, semakin rapi data untuk dianalisis dan dibawa ke rapat.", "yellow"), unsafe_allow_html=True)
    qc_cols[1].markdown(info_box("Deskripsi Kosong", str(next((c["value"] for c in quality_checks if c["label"] == "Deskripsi kosong"), 0)), "Baris tanpa deskripsi membuat follow-up item menjadi sulit.", "yellow"), unsafe_allow_html=True)
    qc_cols[2].markdown(info_box("Actual Ada, UP Nol", str(next((c["value"] for c in quality_checks if c["label"] == "Actual ada, UP nol"), 0)), "Ini biasanya mengarah ke unplanned cost atau biaya internal.", "orange"), unsafe_allow_html=True)
    qc_cols[3].markdown(info_box("Duplikasi Potensial", str(next((c["value"] for c in quality_checks if c["label"] == "Baris potensial duplikat"), 0)), "Cek item yang terlihat sama agar angka tidak double count.", "red"), unsafe_allow_html=True)

    quality_table = {
        "Pemeriksaan": [c["label"] for c in quality_checks],
        "Jumlah": [c["value"] for c in quality_checks],
        "Status": [c["status"].upper() for c in quality_checks],
        "Catatan": [c["detail"] for c in quality_checks],
    }
    st.dataframe(quality_table, use_container_width=True, hide_index=True)

    section_title("Tindak Lanjut yang Disarankan", "red")
    rec_cols = st.columns(2)
    for idx, recommendation in enumerate(recommendations):
        with rec_cols[idx % 2]:
            st.markdown(
                info_box(recommendation["title"], recommendation["action"], recommendation["detail"], recommendation["tone"]),
                unsafe_allow_html=True,
            )

    section_title("Daftar Prioritas Follow-up", "orange")
    if not priority_df.empty:
        priority_show = priority_df[
            [
                c
                for c in [
                    "Deskripsi",
                    "Kategori",
                    "Jenis",
                    "Ket",
                    "Ext_BP",
                    "Ext_Actual",
                    "Priority_Level",
                    "Priority_Score",
                    "Priority_Reason",
                    "Recommended_Owner",
                ]
                if c in priority_df.columns
            ]
        ].head(30).rename(
            columns={
                "Deskripsi": "Item",
                "Kategori": "Kategori",
                "Jenis": "Jenis",
                "Ket": "KET",
                "Ext_BP": "Budget",
                "Ext_Actual": "Actual",
                "Priority_Level": "Prioritas",
                "Priority_Score": "Skor",
                "Priority_Reason": "Alasan",
                "Recommended_Owner": "PIC Rekomendasi",
            }
        )
        if "Budget" in priority_show.columns:
            priority_show["Budget"] = priority_show["Budget"].apply(format_idr)
        if "Actual" in priority_show.columns:
            priority_show["Actual"] = priority_show["Actual"].apply(format_idr)
        st.dataframe(priority_show, use_container_width=True, hide_index=True, height=460)

    section_title("Biaya Tak Direncanakan dan Status STOP", "red")
    left, right = st.columns(2)
    with left:
        unplanned_summary = metrics["unplanned_df"].groupby("Kategori").agg(Item=("Deskripsi", "count"), Actual=("Ext_Actual", "sum")).reset_index()
        if not unplanned_summary.empty:
            fig_unplanned = go.Figure(
                go.Bar(
                    x=unplanned_summary["Actual"] / IDR_M,
                    y=unplanned_summary["Kategori"],
                    orientation="h",
                    marker_color="#E67E22",
                    text=unplanned_summary["Actual"].apply(format_idr),
                    textposition="outside",
                )
            )
            fig_unplanned.update_layout(**LAYOUT_BASE, height=340, xaxis=dict(**AX, title="Actual (Juta Rupiah)"), yaxis=dict(**AX, title="Kategori"), margin=dict(t=20, b=20, l=10, r=90))
            st.plotly_chart(fig_unplanned, use_container_width=True)
    with right:
        stop_show = metrics["stop_df"][metrics["stop_df"]["Ext_Actual"] > 0].head(15).copy()
        if not stop_show.empty:
            stop_show["Label"] = stop_show.apply(lambda row: short_label(row["Deskripsi"], row["Kategori"], row["Tipe_Item"], 32), axis=1)
            fig_stop = go.Figure()
            fig_stop.add_bar(x=stop_show["Label"], y=stop_show["Ext_BP"] / IDR_M, name="Budget", marker_color="#AED6F1")
            fig_stop.add_bar(x=stop_show["Label"], y=stop_show["Ext_Actual"] / IDR_M, name="Actual", marker_color="#E74C3C")
            fig_stop.update_layout(**LAYOUT_BASE, barmode="group", height=340, yaxis=dict(**AX, title="Juta Rupiah"), xaxis={**AX, "tickangle": -20}, legend=LEGEND_STYLE, margin=dict(t=40, b=30, l=10, r=10))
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
        fig_bar.update_layout(**LAYOUT_BASE, barmode="group", height=360, yaxis=dict(**AX, title="Juta Rupiah"), legend=LEGEND_STYLE, margin=dict(t=40, b=20, l=10, r=10))
        st.plotly_chart(fig_bar, use_container_width=True)
    with right:
        section_title("Margin % dan Utilization %", "orange")
        fig_mix = make_subplots(specs=[[{"secondary_y": True}]])
        fig_mix.add_bar(x=type_summary["Jenis"], y=type_summary["Margin_Pct"], name="Margin %", marker_color=["#1A5276", "#B7540A"][: len(type_summary)])
        fig_mix.add_scatter(x=type_summary["Jenis"], y=type_summary["Utilization"], name="Utilization %", mode="markers+text", marker=dict(size=16, color="#E67E22"), text=type_summary["Utilization"].apply(lambda x: f"{x:.1f}%"), textposition="top center", secondary_y=True)
        fig_mix.update_layout(**LAYOUT_BASE, height=360, legend=LEGEND_STYLE, margin=dict(t=40, b=20, l=10, r=10))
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
        )
    )
    variance_chart.add_hline(y=0, line_color="#566573", line_width=1.5, line_dash="dot")
    variance_chart.update_layout(
        **LAYOUT_BASE,
        height=360,
        yaxis=dict(**AX, title="Selisih Budget (Juta Rupiah)"),
        xaxis=dict(**AX, title="Jenis"),
        margin=dict(t=40, b=20, l=10, r=10),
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
                )
            )
            fig_supplier.update_layout(**LAYOUT_BASE, height=max(320, len(supplier_summary) * 42 + 80), xaxis=dict(**AX, title="Juta Rupiah"), yaxis=dict(**AX, title="Supplier"), margin=dict(t=20, b=20, l=10, r=100))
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
                )
            )
            fig_month.update_layout(**LAYOUT_BASE, height=320, yaxis=dict(**AX, title="Juta Rupiah"), xaxis=dict(**AX, title="Bulan PO"), margin=dict(t=20, b=20, l=10, r=60))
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
    section_title("Paket LVP", "purple")
    lvp_parent = build_lvp_parent(df_all)
    if lvp_parent.empty:
        st.markdown(
            alert_box("Dataset aktif tidak memiliki kategori LVP. Tab ini hanya tampil untuk proyek yang memiliki paket panel LVP.", "info"),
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
        kpi("Budget Paket LVP", format_idr(lvp_budget), "Nilai rencana paket", "purple"),
        unsafe_allow_html=True,
    )
    c2.markdown(
        kpi(
            "Actual Paket LVP",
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
            f"Paket LVP terdiri dari <b>{lvp_detail_count} rincian komponen paket</b>. "
            "Nilai budget, actual, dan harga jual paket dicatat pada baris Panel LVP sebagai <b>baris pembawa nilai paket</b>, "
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
    fig.update_layout(**LAYOUT_BASE, barmode="group", height=340, yaxis=dict(**AX, title="Juta Rupiah"), legend=LEGEND_STYLE, margin=dict(t=40, b=20, l=10, r=10))
    st.plotly_chart(fig, use_container_width=True)

    if not df_scope.empty:
        section_title(f"{lvp_detail_count} Rincian Komponen dalam Paket LVP", "purple")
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

    st.dataframe(style_table(base), use_container_width=True, height=580)
    st.caption(f"{len(base)} baris ({(~base['Is_Scope']).sum()} item keuangan + {base['Is_Scope'].sum()} komponen sepaket)")

    section_title("Riwayat Upload", "teal")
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
            "Paket LVP",
            "Data Lengkap",
        ]
    )

    with tab1:
        render_tab_finance(df, metrics)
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
        "<div class='footer-note'>PT Kresna Karya Teknologi | Project Costing Dashboard | Powered by Starup Vision Technology Integrator</div>",
        unsafe_allow_html=True,
    )
