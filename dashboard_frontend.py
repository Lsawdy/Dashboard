import os
import hashlib
import json
import sqlite3
from html import escape
from datetime import datetime
from io import BytesIO
from zoneinfo import ZoneInfo

import pandas as pd
import numpy as np
import plotly.graph_objects as go
import streamlit as st
from plotly.subplots import make_subplots

from construction_app.services import build_manual_costing_workbook_buffer
from costing_normalizer import build_normalized_costing_frames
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
    load_po_data,
    normalize_dataframe,
    short_label,
    style_table,
)


APP_DIR = os.path.dirname(__file__)
HISTORY_DB = os.environ.get("KTT_HISTORY_DB", os.path.join(APP_DIR, "dashboard_upload_history.sqlite"))
MANUAL_COSTING_STORE = os.path.join(APP_DIR, "manual_costing_workspace.json")
PROJECT_LIBRARY_STORE = os.path.join(APP_DIR, "project_library_store.json")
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

ACTION_STATUS_LABELS = {status: status for status in ACTION_STATUS_OPTIONS}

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

MANUAL_STATUS_OPTIONS = ["Active", "On Hold", "Completed"]
MANUAL_JENIS_OPTIONS = ["Material", "Jasa"]
MANUAL_TIPE_OPTIONS = ["Item Satuan", "Item Sepaket", "Komponen Sepaket"]


def set_page():
    st.set_page_config(
        page_title="Project Costing Control Center",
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
        @import url('https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@400;500;600;700;800&family=Space+Grotesk:wght@500;700&display=swap');
        :root{
            --bg:#F3F7FC;--bg-soft:#EDF4FB;--card:#FFFFFF;--line:#D8E2EE;--text:#13283A;--muted:#607386;
            --blue:#1A5276;--teal:#0E6655;--green:#1E8449;--red:#B03A2E;--orange:#CA6F1E;--purple:#6C3483;--yellow:#B7950B;
            --shadow-lg:0 20px 44px rgba(12,33,53,.10);--shadow-md:0 10px 24px rgba(12,33,53,.07);
        }
        html, body, [class*="css"] {font-family:"Plus Jakarta Sans","Segoe UI",Arial,sans-serif!important;}
        .stApp {
            background:
                radial-gradient(circle at top left, rgba(26,82,118,.10), transparent 22%),
                radial-gradient(circle at right 10%, rgba(14,102,85,.08), transparent 18%),
                linear-gradient(180deg, var(--bg) 0%, #F8FBFF 100%);
            color:var(--text);
        }
        .main .block-container {padding-top:.8rem;padding-bottom:2rem;max-width:1450px;}
        section[data-testid="stSidebar"]{
            background:
                linear-gradient(180deg, #0B1D2E 0%, #153A57 62%, #102739 100%);
            border-right:1px solid rgba(255,255,255,.08);
        }
        section[data-testid="stSidebar"] *{color:#EAF4FB!important;}
        section[data-testid="stSidebar"] hr{border-color:#36526D!important;}
        section[data-testid="stSidebar"] .stMarkdown p,
        section[data-testid="stSidebar"] .stMarkdown div{
            color:#EAF4FB!important;
        }
        section[data-testid="stSidebar"] label p,
        section[data-testid="stSidebar"] .stSelectbox label p,
        section[data-testid="stSidebar"] .stMultiSelect label p,
        section[data-testid="stSidebar"] .stTextInput label p{
            color:#F4FAFF!important;
            font-size:13px!important;
            font-weight:800!important;
            letter-spacing:.01em!important;
        }
        section[data-testid="stSidebar"] [data-baseweb="select"] > div,
        section[data-testid="stSidebar"] div[data-testid="stTextInput"] input{
            background:#F7FBFF!important;
            border:1px solid rgba(255,255,255,.22)!important;
            color:#163042!important;
            font-size:14px!important;
            font-weight:700!important;
        }
        section[data-testid="stSidebar"] [data-baseweb="select"] div,
        section[data-testid="stSidebar"] [data-baseweb="select"] span,
        section[data-testid="stSidebar"] [data-baseweb="select"] input,
        section[data-testid="stSidebar"] [data-baseweb="select"] p{
            color:#163042!important;
            -webkit-text-fill-color:#163042!important;
            opacity:1!important;
            font-weight:700!important;
        }
        section[data-testid="stSidebar"] [data-baseweb="tag"]{
            background:#DDECF9!important;
            border-color:#B9D3EA!important;
        }
        section[data-testid="stSidebar"] [data-baseweb="select"] span,
        section[data-testid="stSidebar"] [data-baseweb="tag"] span{
            color:#163042!important;
        }
        section[data-testid="stSidebar"] [data-baseweb="tag"] button,
        section[data-testid="stSidebar"] [data-baseweb="tag"] svg{
            color:#35536D!important;
            fill:#35536D!important;
            opacity:1!important;
        }
        section[data-testid="stSidebar"] div[data-testid="stTextInput"] input::placeholder{
            color:#7890A6!important;
        }
        section[data-testid="stSidebar"] [data-baseweb="select"] svg{
            fill:#35536D!important;
            color:#35536D!important;
        }
        section[data-testid="stSidebar"] [role="listbox"],
        section[data-testid="stSidebar"] [role="option"]{
            color:#163042!important;
        }
        section[data-testid="stSidebar"] [role="option"]{
            background:#FFFFFF!important;
        }
        section[data-testid="stSidebar"] .stToggle label p{
            color:#F4FAFF!important;
            font-size:13px!important;
            font-weight:800!important;
        }
        .js-plotly-plot .plotly .modebar{display:none!important;}
        .hero{
            background:
                radial-gradient(circle at top left, rgba(255,255,255,.12), transparent 24%),
                linear-gradient(130deg,#0D1B2A 0%,#1A5276 56%,#0E6655 100%);
            border-radius:26px;padding:22px 24px;box-shadow:var(--shadow-lg);min-height:152px;
        }
        .hero-topline{display:flex;flex-wrap:wrap;gap:8px;margin-bottom:12px;}
        .hero-chip{
            display:inline-flex;align-items:center;padding:7px 12px;border-radius:999px;
            background:rgba(255,255,255,.12);border:1px solid rgba(255,255,255,.12);
            color:#EAF4FB;font-size:11px;font-weight:800;letter-spacing:.06em;text-transform:uppercase;
        }
        .hero h1{color:#fff;margin:0;font-size:30px;font-weight:900;line-height:1.1;}
        .hero p{color:#D8E9F7;margin:10px 0 0;font-size:14px;line-height:1.75;max-width:94%;}
        .hero-meta{color:#BFD7EA;margin-top:14px;font-size:12px;font-weight:700;letter-spacing:.01em;}
        .section-label{
            margin:10px 0 10px;font-size:12px;font-weight:900;color:#4B5D70;
            text-transform:uppercase;letter-spacing:.10em;
        }
        .kpi{
            position:relative;overflow:hidden;background:linear-gradient(180deg,#FFF,#F9FBFE);border-radius:20px;
            padding:18px 18px 16px;border:1px solid var(--line);box-shadow:var(--shadow-md);min-height:128px;margin-bottom:10px;
            display:flex;flex-direction:column;justify-content:space-between;
        }
        .kpi:before{content:"";position:absolute;left:0;top:0;width:100%;height:5px;background:var(--blue);}
        .kpi.blue:before{background:var(--blue);}
        .kpi.green:before{background:var(--green);}
        .kpi.red:before{background:var(--red);}
        .kpi.orange:before{background:var(--orange);}
        .kpi.purple:before{background:var(--purple);}
        .kpi.teal:before{background:var(--teal);}
        .kpi.gray:before{background:#6B7B8C;}
        .kpi.yellow:before{background:var(--yellow);}
        .kpi-lbl{font-size:12px;color:#55697B;font-weight:900;text-transform:uppercase;letter-spacing:.08em;line-height:1.35;}
        .kpi-val{font-family:"Space Grotesk","Plus Jakarta Sans",sans-serif;font-size:27px;font-weight:700;color:#13283A;margin:10px 0 4px;line-height:1.08;}
        .kpi-sub{font-size:13px;color:var(--muted);line-height:1.6;}
        .info-box{
            background:linear-gradient(180deg,#FFF,#F9FBFE);border-radius:18px;padding:18px 20px;border:1px solid var(--line);
            border-left:6px solid var(--blue);box-shadow:var(--shadow-md);margin-bottom:12px;
        }
        .info-title{font-size:14px;font-weight:900;color:#1C2833;margin-bottom:6px;text-transform:uppercase;letter-spacing:.05em;}
        .info-value{font-family:"Space Grotesk","Plus Jakarta Sans",sans-serif;font-size:24px;font-weight:700;color:#1C2833;margin-bottom:6px;}
        .info-body{font-size:14px;color:var(--muted);line-height:1.8;}
        .abox{
            border-radius:16px;padding:14px 16px;border:1px solid transparent;border-left:5px solid;margin:6px 0;font-size:14px;line-height:1.75;
            box-shadow:0 6px 18px rgba(12,33,53,.04);
        }
        .abox-ok{background:#EAFAF1;border-color:#CBECD7;border-left-color:#1E8449;color:#145A32;}
        .abox-warn{background:#FEF5E7;border-color:#F9DEBD;border-left-color:#D35400;color:#7E5109;}
        .abox-err{background:#FDEDEC;border-color:#F3CFCB;border-left-color:#C0392B;color:#7B241C;}
        .abox-info{background:#EBF5FB;border-color:#CFE7F7;border-left-color:#2471A3;color:#154360;}
        .abox-yellow{background:#FEF9E7;border-color:#F4E5AA;border-left-color:#B7950B;color:#7D6608;}
        .section-title{
            font-size:20px;font-weight:900;color:#1C2833;border-left:5px solid var(--blue);
            padding-left:12px;margin:20px 0 12px;
        }
        .section-title.red{border-left-color:var(--red);}
        .section-title.green{border-left-color:var(--green);}
        .section-title.orange{border-left-color:var(--orange);}
        .section-title.purple{border-left-color:var(--purple);}
        .section-title.teal{border-left-color:var(--teal);}
        .section-title.yellow{border-left-color:var(--yellow);}
        .status-card{
            background:linear-gradient(180deg,#FFF,#FAFCFE);border-radius:18px;padding:16px 18px;box-shadow:var(--shadow-md);
            border:1px solid var(--line);border-left:6px solid var(--blue);margin-bottom:12px;
        }
        .status-card h4{margin:0 0 6px;font-size:15px;font-weight:900;color:#1C2833;}
        .status-card p{margin:0;font-size:14px;color:var(--muted);line-height:1.8;}
        .data-tag{
            display:inline-block;padding:6px 10px;border-radius:999px;font-size:11px;font-weight:800;
            background:#EAF2F8;color:#1A5276;margin-right:6px;margin-bottom:6px;
        }
        .upload-top{
            background:linear-gradient(180deg,#FFF,#F7FBFF);border:1.7px dashed #92BAD8;border-bottom:none;border-radius:24px 24px 0 0;
            padding:30px 28px 22px;text-align:center;box-shadow:var(--shadow-md);
        }
        div[data-testid="stFileUploader"]{
            background:linear-gradient(180deg,#FFF,#F8FBFE)!important;border:1.7px dashed #92BAD8!important;border-top:none!important;
            border-radius:0 0 24px 24px!important;box-shadow:var(--shadow-md)!important;
            padding:10px 24px 28px!important;margin-top:-4px!important;
        }
        div[data-testid="stFileUploaderDropzone"]{border:none!important;background:transparent!important;padding-top:8px!important;}
        div[data-testid="stFileUploaderDropzoneInstructions"] span{
            font-size:15px!important;font-weight:700!important;color:#34495E!important;
        }
        div[data-testid="stFileUploaderDropzoneInstructions"] small{
            font-size:13px!important;color:#7F8C8D!important;
        }
        div[data-testid="stFileUploader"] button,
        .stButton > button,
        .stDownloadButton > button{
            background:linear-gradient(135deg,#1A5276,#0E6655)!important;color:white!important;border-radius:12px!important;
            padding:9px 22px!important;font-size:14px!important;font-weight:800!important;border:none!important;
            box-shadow:0 10px 22px rgba(15,69,101,.18)!important;
        }
        div[data-testid="stFileUploader"] button:hover,
        .stButton > button:hover,
        .stDownloadButton > button:hover{filter:brightness(.96)!important;}
        .sb-up div[data-testid="stFileUploader"]{
            background:rgba(255,255,255,.07)!important;border:1.5px dashed #4A7A9B!important;
            border-radius:12px!important;padding:10px 12px 14px!important;margin-top:0!important;box-shadow:none!important;
        }
        .sb-up div[data-testid="stFileUploaderDropzoneInstructions"] span{font-size:13px!important;color:#D6EAF8!important;}
        .sb-up div[data-testid="stFileUploader"] button{
            padding:6px 16px!important;font-size:12px!important;font-weight:700!important;box-shadow:none!important;
        }
        .stTabs [data-baseweb="tab-list"]{gap:10px;}
        .stTabs [data-baseweb="tab"]{
            font-size:14px;font-weight:800;padding:10px 14px;border-radius:999px;color:#1C2833!important;background:#EEF3F8;
        }
        .stTabs [aria-selected="true"]{
            background:linear-gradient(135deg,#1A5276,#0E6655)!important;color:#FFF!important;
            box-shadow:0 12px 22px rgba(15,69,101,.16)!important;
        }
        .entry-mode-card{
            background:linear-gradient(180deg,#FFFFFF,#F7FBFF);
            border:1px solid var(--line);
            border-radius:24px;
            padding:22px 22px 18px;
            box-shadow:var(--shadow-md);
            margin-bottom:14px;
        }
        .entry-mode-title{font-size:24px;font-weight:900;color:#12304A;margin:0 0 6px;}
        .entry-mode-copy{font-size:14px;color:#5D6D7E;line-height:1.8;margin-bottom:14px;}
        .mode-helper-dots{display:flex;align-items:center;justify-content:center;gap:180px;margin:6px 0 8px;}
        .mode-helper-dots span{display:inline-flex;width:14px;height:14px;border-radius:999px;background:#0D1B2A;box-shadow:0 0 0 8px rgba(13,27,42,.04);}
        .mode-helper-dots span:last-child{background:#FF5C5C;box-shadow:0 0 0 8px rgba(255,92,92,.10);}
        .entry-switch-wrap{background:linear-gradient(180deg,#FFFFFF,#F8FBFE);border:1px solid var(--line);border-radius:24px;padding:22px;box-shadow:var(--shadow-md);margin-bottom:18px;}
        .entry-switch-title{font-size:24px;font-weight:900;color:#12304A;margin-bottom:6px;}
        .entry-switch-copy{font-size:14px;color:#5D6D7E;line-height:1.75;margin-bottom:16px;}
        .entry-section-label{font-size:28px;font-weight:900;color:#12304A;margin:4px 0 14px;letter-spacing:-.03em;}
        .manual-intro-card{
            background:#FFFFFF;
            border:1px solid var(--line);
            border-left:6px solid #1A5276;
            border-radius:18px;
            padding:18px 20px;
            box-shadow:var(--shadow-md);
            margin-bottom:16px;
        }
        .manual-intro-eyebrow{
            font-size:14px;font-weight:900;color:#12304A;letter-spacing:.06em;text-transform:uppercase;margin-bottom:8px;
        }
        .manual-intro-body{font-size:14px;color:#4F6274;line-height:1.9;max-width:820px;}
        .manual-section-title{font-size:24px;font-weight:900;color:#12304A;margin:14px 0 10px;letter-spacing:-.02em;}
        .manual-setup-grid{margin-bottom:12px;}
        .manual-history-title{
            font-size:16px;
            font-weight:900;
            color:#12304A;
            letter-spacing:.02em;
            margin-bottom:10px;
        }
        .manual-history-note{
            font-size:14px;
            color:#5A6E80;
            line-height:1.7;
            margin-bottom:10px;
        }
        .manual-history-empty{
            font-size:14px;
            color:#65798B;
            line-height:1.75;
            margin:4px 0 10px;
        }
        .manual-library-shell{
            background:linear-gradient(180deg,#FFFFFF,#FBFDFF);
            border:1px solid #D7E2ED;
            border-radius:18px;
            padding:16px 18px 14px;
            box-shadow:0 10px 22px rgba(12,33,53,.04);
            margin:0 0 14px;
        }
        .project-library-subtitle{
            font-size:14px;
            color:#5A6E80;
            line-height:1.8;
            margin:2px 0 14px;
        }
        .manual-library-meta{
            background:#F5F9FD;
            border:1px solid #D7E2ED;
            border-radius:14px;
            padding:12px 14px;
            min-height:48px;
            display:flex;
            align-items:center;
            font-size:13px;
            color:#486075;
            line-height:1.7;
            margin:4px 0 10px;
        }
        .project-card{
            background:linear-gradient(180deg,#FFFFFF,#FBFDFF);
            border:1px solid #D7E2ED;
            border-radius:16px;
            padding:12px 14px 10px;
            box-shadow:0 8px 18px rgba(12,33,53,.04);
            min-height:auto;
            margin-bottom:6px;
        }
        .project-card.active{
            background:linear-gradient(180deg,#EAF5FF,#F8FBFF);
            border-color:#8FC4DB;
            box-shadow:0 12px 22px rgba(26,82,118,.08);
        }
        .project-card-title{
            font-size:15px;
            font-weight:800;
            color:#12304A;
            line-height:1.5;
            margin-bottom:4px;
        }
        .project-card-sub{
            font-size:12px;
            color:#5F7386;
            line-height:1.7;
        }
        .project-card-metric{
            font-size:12px;
            font-weight:800;
            color:#1A5276;
            margin-top:6px;
        }
        .project-card-note{
            font-size:11px;
            color:#7A8E9F;
            line-height:1.5;
            margin-top:8px;
        }
        .selected-project-shell{
            background:linear-gradient(180deg,#FFFFFF,#F9FBFE);
            border:1px solid #D7E2ED;
            border-radius:18px;
            padding:16px 18px;
            box-shadow:0 10px 22px rgba(12,33,53,.04);
            margin:8px 0 10px;
        }
        .selected-project-title{
            font-size:18px;
            font-weight:900;
            color:#12304A;
            margin-bottom:6px;
            line-height:1.4;
        }
        .selected-project-sub{
            font-size:13px;
            color:#5A6E80;
            line-height:1.8;
            margin-bottom:8px;
        }
        .selected-project-updated{
            font-size:12px;
            font-weight:700;
            color:#7A8E9F;
            letter-spacing:.01em;
        }
        .project-archive-shell{
            margin-top:10px;
        }
        .library-badge{
            display:inline-block;
            padding:4px 10px;
            border-radius:999px;
            font-size:11px;
            font-weight:800;
            letter-spacing:.02em;
            margin-right:6px;
            margin-bottom:8px;
        }
        .library-badge.upload{background:#E3F2FD;color:#1565C0;}
        .library-badge.manual{background:#F3E5F5;color:#6A1B9A;}
        .library-badge.active{background:#E8F5E9;color:#2E7D32;}
        .library-badge.draft{background:#FFF8E1;color:#F57F17;}
        .library-badge.completed{background:#E3F2FD;color:#1565C0;}
        .library-badge.archived{background:#F5F5F5;color:#757575;}
        .library-badge.package{background:#EDE7F6;color:#4527A0;}
        .library-badge.standard{background:#E0F2F1;color:#00695C;}
        .library-detail-panel{
            background:#FAFAFA;
            border:1px solid #E7EDF3;
            border-radius:14px;
            padding:18px 18px 8px;
            margin:8px 0 12px;
        }
        .library-detail-label{
            font-size:11px;
            color:#8A98A6;
            font-weight:800;
            letter-spacing:.08em;
            text-transform:uppercase;
            margin-bottom:4px;
        }
        .library-detail-value{
            font-size:14px;
            color:#1F2D3A;
            font-weight:600;
            margin-bottom:14px;
            line-height:1.7;
        }
        .library-detail-name{
            font-size:18px;
            color:#12304A;
            font-weight:900;
            margin-bottom:14px;
            line-height:1.4;
        }
        .library-empty{
            background:#FAFAFA;
            border:1px dashed #D4DEE8;
            border-radius:14px;
            padding:24px 22px;
            text-align:center;
            color:#7A8E9F;
            margin:8px 0 12px;
        }
        .library-empty-title{
            font-size:15px;
            font-weight:800;
            color:#617586;
            margin-bottom:4px;
        }
        .library-row{
            margin-bottom:10px;
        }
        .library-row .stButton button{
            min-height:44px!important;
        }
        .library-mini-metric{
            background:#F8F9FA;
            border:1px solid #E8EDF2;
            border-radius:10px;
            padding:12px 14px;
            text-align:center;
            margin-bottom:8px;
        }
        .library-mini-metric-val{
            font-size:24px;
            font-weight:900;
            color:#1976D2;
            line-height:1.1;
        }
        .library-mini-metric-lbl{
            font-size:11px;
            color:#8E9BA8;
            font-weight:700;
            margin-top:2px;
            line-height:1.5;
        }
        .manual-action-note{
            font-size:13px;color:#53687A;line-height:1.8;margin-top:10px;margin-bottom:12px;
        }
        .manual-button-row{margin-top:2px;margin-bottom:8px;}
        div[data-testid="stTextInput"] label p,
        div[data-testid="stSelectbox"] label p,
        div[data-testid="stNumberInput"] label p{
            font-size:13px!important;
            font-weight:800!important;
            color:#284257!important;
            letter-spacing:.01em;
        }
        div[data-testid="stTextInput"] input,
        div[data-testid="stSelectbox"] [data-baseweb="select"] > div,
        div[data-testid="stNumberInput"] input{
            min-height:48px!important;
            border-radius:14px!important;
            border:1.4px solid #C9D8E8!important;
            background:#FFFFFF!important;
            color:#173247!important;
            font-size:15px!important;
            font-weight:700!important;
            box-shadow:0 6px 16px rgba(15,34,54,.04)!important;
        }
        div[data-testid="stTextInput"] input::placeholder,
        div[data-testid="stNumberInput"] input::placeholder{
            color:#8AA0B5!important;
            font-weight:600!important;
        }
        div[data-testid="stTextInput"] input:focus,
        div[data-testid="stNumberInput"] input:focus{
            border-color:#89B3D6!important;
            box-shadow:0 0 0 4px rgba(26,82,118,.10)!important;
        }
        div[data-testid="stSelectbox"] [data-baseweb="select"] span{
            color:#173247!important;
            font-size:15px!important;
            font-weight:700!important;
        }
        div[data-testid="stDataEditor"]{
            border:1px solid #D5E1EC!important;
            border-radius:10px!important;
            overflow:hidden!important;
            box-shadow:0 10px 22px rgba(12,33,53,.05)!important;
            background:#FFFFFF!important;
            --gdg-bg-cell:#FFFFFF;
            --gdg-bg-cell-medium:#F8FBFE;
            --gdg-bg-header:#EEF4FA;
            --gdg-bg-header-has-focus:#E7F0F8;
            --gdg-border-color:#D5E1EC;
            --gdg-horizontal-border-color:#E2EBF4;
            --gdg-text-dark:#173247;
            --gdg-text-medium:#4F6274;
            --gdg-accent-color:#1A5276;
            --gdg-font-family:"Plus Jakarta Sans","Segoe UI",Arial,sans-serif;
        }
        div[data-testid="stDataEditor"] [data-testid="stElementToolbar"]{display:none!important;}
        div[data-testid="stDataEditor"] [role="grid"]{
            border-radius:10px!important;
        }
        div[data-testid="stDataEditor"] canvas{background:#FFFFFF!important;}
        .stButton > button,
        .stDownloadButton > button{
            min-height:48px!important;
            border-radius:14px!important;
            font-size:13px!important;
            font-weight:800!important;
            padding:0 16px!important;
            white-space:nowrap!important;
            line-height:1.1!important;
        }
        .manual-toolbar-wrap{
            margin-top:6px;
            margin-bottom:4px;
        }
        div[data-testid="stMetric"]{
            background:linear-gradient(180deg,#FFF,#F9FBFE);border:1px solid var(--line);border-radius:18px;padding:14px 16px;box-shadow:var(--shadow-md);
        }
        div[data-testid="stMetricLabel"] p{font-size:13px!important;font-weight:800!important;color:#5D6D7E!important;}
        div[data-testid="stMetricValue"]{font-size:24px!important;font-weight:900!important;color:#1B2631!important;}
        div[data-testid="stMetricDelta"]{font-size:14px!important;font-weight:700!important;}
        [data-testid="stDataFrame"], [data-testid="stTable"]{
            border:1px solid var(--line);border-radius:18px;box-shadow:0 8px 18px rgba(12,33,53,.04);overflow:hidden;
        }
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


def get_viewer_timezone():
    timezone_name = getattr(st.context, "timezone", None) or "Asia/Jakarta"
    try:
        ZoneInfo(timezone_name)
        return timezone_name
    except Exception:
        return "Asia/Jakarta"


@st.fragment(run_every="1s")
def render_live_datetime(mode="full"):
    compact = mode == "compact"
    timezone_name = get_viewer_timezone()
    now = datetime.now(ZoneInfo(timezone_name))
    offset = now.strftime("%z")
    offset_label = f"UTC{offset[:3]}:{offset[3:]}" if offset else "UTC"
    zone_label = timezone_name.replace("_", " ")
    subtitle = "Local time" if compact else "Live time based on viewer location"
    time_value = now.strftime("%H:%M:%S")
    date_value = now.strftime("%A, %d %B %Y")
    zone_value = offset_label if compact else f"{zone_label} | {offset_label}"
    title_size = "10px" if compact else "12px"
    time_size = "24px" if compact else "31px"
    date_size = "12px" if compact else "14px"
    zone_size = "11px" if compact else "12px"
    padding = "13px 15px" if compact else "18px 20px"
    min_height = "112px" if compact else "122px"
    st.markdown(
        f"""
        <div style="
            background:
                radial-gradient(circle at top left, rgba(255,255,255,.14), transparent 26%),
                linear-gradient(135deg, #0D1B2A, #1A5276 58%, #117A65);
            border-radius: 20px;
            padding: {padding};
            color: #FFFFFF;
            box-shadow: 0 14px 28px rgba(0,0,0,.14);
            min-height: {min_height};
            border: 1px solid rgba(255,255,255,.08);
        ">
            <div style="display:flex;align-items:center;justify-content:space-between;gap:10px;">
                <div style="font-size:{title_size};font-weight:800;letter-spacing:.7px;text-transform:uppercase;color:#D6EAF8;">
                    {subtitle}
                </div>
                <div style="width:10px;height:10px;border-radius:999px;background:#33D68F;box-shadow:0 0 0 6px rgba(51,214,143,.18);"></div>
            </div>
            <div style="font-family:'Space Grotesk','Plus Jakarta Sans',sans-serif;font-size:{time_size};font-weight:700;line-height:1.05;margin:10px 0 4px;">{time_value}</div>
            <div style="font-size:{date_size};font-weight:700;color:#EAF4FB;line-height:1.45;">{date_value}</div>
            <div style="font-size:{zone_size};font-weight:700;color:#BFD7EA;line-height:1.4;margin-top:6px;word-break:break-word;">{zone_value}</div>
        </div>
        """,
        unsafe_allow_html=True,
    )


def blank_manual_costing_row(next_number=""):
    return {
        "item_number": str(next_number).strip(),
        "kategori_asli": "",
        "sub_kategori": "",
        "jenis": "Material",
        "deskripsi": "",
        "merk": "",
        "referensi": "",
        "jumlah": 0.0,
        "satuan": "unit",
        "bp_unit": 0.0,
        "jumlah_actual": 0.0,
        "actual_unit": 0.0,
        "up_unit": 0.0,
        "ket": "OK",
        "catatan": "",
        "tipe_item": "Item Satuan",
        "paket_induk": "",
    }


def parse_flexible_number(value):
    if value is None:
        return 0.0
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value).strip().lower()
    if not text or text in {"nan", "none", "-", "--"}:
        return 0.0

    text = (
        text.replace("rp", "")
        .replace("idr", "")
        .replace(" ", "")
        .replace("\u00a0", "")
    )
    multiplier = 1.0
    suffix_map = {
        "juta": 1_000_000.0,
        "jt": 1_000_000.0,
        "m": 1_000_000.0,
        "rb": 1_000.0,
        "k": 1_000.0,
    }
    for suffix, factor in suffix_map.items():
        if text.endswith(suffix):
            text = text[: -len(suffix)]
            multiplier = factor
            break

    if "," in text and "." in text:
        if text.rfind(",") > text.rfind("."):
            text = text.replace(".", "").replace(",", ".")
        else:
            text = text.replace(",", "")
    elif "," in text:
        tail = text.split(",")[-1]
        if multiplier != 1 or len(tail) in {1, 2}:
            text = text.replace(",", ".")
        else:
            text = text.replace(",", "")
    elif "." in text:
        if text.count(".") > 1:
            text = text.replace(".", "")
        else:
            tail = text.split(".")[-1]
            if multiplier == 1 and len(tail) == 3 and text.replace(".", "").isdigit():
                text = text.replace(".", "")

    try:
        return float(text) * multiplier
    except ValueError:
        return 0.0


def format_manual_money(value):
    amount = parse_flexible_number(value)
    if abs(amount - round(amount)) < 1e-9:
        return f"{int(round(amount)):,}".replace(",", ".")
    return f"{amount:,.2f}".replace(",", "_").replace(".", ",").replace("_", ".")


def load_manual_costing_store():
    if not os.path.exists(MANUAL_COSTING_STORE):
        return {}
    try:
        with open(MANUAL_COSTING_STORE, "r", encoding="utf-8") as handle:
            data = json.load(handle)
            return data if isinstance(data, dict) else {}
    except (OSError, json.JSONDecodeError):
        return {}


def save_manual_costing_store(data):
    with open(MANUAL_COSTING_STORE, "w", encoding="utf-8") as handle:
        json.dump(data, handle, ensure_ascii=False, indent=2)


def load_project_library_store():
    if not os.path.exists(PROJECT_LIBRARY_STORE):
        return {}
    try:
        with open(PROJECT_LIBRARY_STORE, "r", encoding="utf-8") as handle:
            data = json.load(handle)
            return data if isinstance(data, dict) else {}
    except (OSError, json.JSONDecodeError):
        return {}


def save_project_library_store(data):
    with open(PROJECT_LIBRARY_STORE, "w", encoding="utf-8") as handle:
        json.dump(data, handle, ensure_ascii=False, indent=2)


def dataframe_to_records(df):
    if df is None or getattr(df, "empty", True):
        return []
    return json.loads(df.to_json(orient="records", date_format="iso"))


def records_to_dataframe(records):
    if not records:
        return pd.DataFrame()
    return pd.DataFrame(records)


def build_project_entry_label(project_code, project_name, fallback_name=""):
    code = str(project_code or "").strip()
    name = str(project_name or "").strip()
    fallback = str(fallback_name or "").strip()
    if code and name:
        return f"{code} - {name}"
    if name:
        return name
    if code:
        return code
    return fallback or "Untitled Project"


def save_project_library_entry(
    entry_key,
    source,
    file_name,
    df_all,
    po_data=None,
    manual_rows=None,
    project_code="",
    project_name="",
    project_status="Active",
):
    library = load_project_library_store()
    key = str(entry_key or "").strip()
    if not key:
        key = str(file_name or project_name or "project").strip()
    code = str(project_code or "").strip()
    name = str(project_name or "").strip() or str(file_name or "").strip()
    status = str(project_status or "Active").strip() or "Active"
    label = build_project_entry_label(code, name, str(file_name or ""))
    library[key] = {
        "entry_key": key,
        "label": label,
        "project_code": code,
        "project_name": name,
        "project_status": status,
        "file_name": str(file_name or name).strip(),
        "source": str(source or "upload").strip() or "upload",
        "updated_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "row_count": int(len(df_all)) if df_all is not None else 0,
        "has_package_mode": bool(
            df_all is not None
            and "Tipe_Item" in df_all.columns
            and df_all["Tipe_Item"].fillna("").astype(str).eq("Komponen Sepaket").any()
        ),
        "df_all_records": dataframe_to_records(df_all),
        "po_records": dataframe_to_records(po_data) if po_data is not None else [],
        "manual_rows": manual_rows or [],
    }
    save_project_library_store(library)


def delete_project_library_entry(entry_key):
    library = load_project_library_store()
    key = str(entry_key or "").strip()
    if key in library:
        library.pop(key, None)
        save_project_library_store(library)
    delete_manual_project(key)


def list_manual_projects():
    store = load_manual_costing_store()
    projects = []
    for project_code, payload in store.items():
        project_name = str(payload.get("project_name", "")).strip()
        label = f"{project_code} - {project_name}" if project_name else project_code
        projects.append(
            {
                "project_code": project_code,
                "project_name": project_name,
                "project_status": str(payload.get("project_status", "Active")).strip() or "Active",
                "label": label,
                "rows": payload.get("rows", []),
                "updated_at": payload.get("updated_at", "-"),
            }
        )
    return sorted(projects, key=lambda item: item["label"].lower())


def list_project_library_entries():
    library = load_project_library_store()
    entries = []
    for entry_key, payload in library.items():
        entries.append(
            {
                "entry_key": str(entry_key).strip(),
                "label": str(payload.get("label", "")).strip() or build_project_entry_label(
                    payload.get("project_code", ""),
                    payload.get("project_name", ""),
                    payload.get("file_name", ""),
                ),
                "project_code": str(payload.get("project_code", "")).strip(),
                "project_name": str(payload.get("project_name", "")).strip(),
                "project_status": str(payload.get("project_status", "Active")).strip() or "Active",
                "file_name": str(payload.get("file_name", "")).strip(),
                "source": str(payload.get("source", "upload")).strip() or "upload",
                "updated_at": str(payload.get("updated_at", "-")).strip() or "-",
                "row_count": int(payload.get("row_count", 0) or 0),
                "has_package_mode": bool(payload.get("has_package_mode", False)),
                "manual_rows": payload.get("manual_rows", []) or [],
                "df_all_records": payload.get("df_all_records", []) or [],
                "po_records": payload.get("po_records", []) or [],
            }
        )

    existing_keys = {entry["entry_key"] for entry in entries}
    for project in list_manual_projects():
        key = str(project["project_code"]).strip()
        if key in existing_keys:
            continue
        entries.append(
            {
                "entry_key": key,
                "label": project["label"],
                "project_code": project["project_code"],
                "project_name": project["project_name"],
                "project_status": project["project_status"],
                "file_name": project["project_name"] or project["project_code"],
                "source": "manual",
                "updated_at": project["updated_at"],
                "row_count": len(project.get("rows", [])),
                "has_package_mode": False,
                "manual_rows": project.get("rows", []) or [],
                "df_all_records": [],
                "po_records": [],
            }
        )
    return sorted(entries, key=lambda item: (item["updated_at"], item["label"].lower()), reverse=True)


def resolve_manual_project(value):
    query = str(value or "").strip().lower()
    if not query:
        return None
    for project in list_manual_projects():
        haystacks = {
            project["project_code"].strip().lower(),
            project["project_name"].strip().lower(),
            project["label"].strip().lower(),
        }
        if query in haystacks:
            return project
    return None


def resolve_project_library_entry(value):
    query = str(value or "").strip().lower()
    if not query:
        return None
    for entry in list_project_library_entries():
        haystacks = {
            entry["entry_key"].strip().lower(),
            entry["label"].strip().lower(),
            entry["project_code"].strip().lower(),
            entry["project_name"].strip().lower(),
            entry["file_name"].strip().lower(),
        }
        if query in haystacks:
            return entry
    return None


def save_manual_project_rows(project_code, project_name, project_status, rows):
    store = load_manual_costing_store()
    store[str(project_code).strip()] = {
        "project_name": str(project_name).strip(),
        "project_status": str(project_status).strip() or "Active",
        "rows": rows,
        "updated_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
    }
    save_manual_costing_store(store)


def delete_manual_project(project_code):
    store = load_manual_costing_store()
    key = str(project_code).strip()
    if key in store:
        store.pop(key, None)
        save_manual_costing_store(store)


def load_manual_project_into_state(project):
    if not project:
        return
    rows = project.get("rows", []) or project.get("manual_rows", []) or []
    st.session_state["manual_project_lookup"] = project["label"]
    st.session_state["manual_project_code"] = project["project_code"]
    st.session_state["manual_project_name"] = project["project_name"]
    st.session_state["manual_project_status"] = project["project_status"]
    st.session_state["manual_costing_rows"] = rows or [blank_manual_costing_row("1")]


def open_manual_project_dashboard(project):
    if not project:
        return False
    load_manual_project_into_state(project)
    manual_rows = sanitize_manual_costing_rows(project.get("rows", []))
    if not manual_rows:
        return False
    df_all = build_manual_costing_dataframe(manual_rows)
    store_dataset(df_all, project["project_name"], None)
    return True


def open_library_dashboard(entry):
    if not entry:
        return False
    df_all = records_to_dataframe(entry.get("df_all_records", []))
    po_data = records_to_dataframe(entry.get("po_records", []))
    if df_all.empty and entry.get("manual_rows"):
        return open_manual_project_dashboard(entry)
    if df_all.empty:
        return False
    load_manual_project_into_state(entry)
    store_dataset(df_all, entry.get("file_name") or entry.get("project_name") or entry.get("label"), po_data)
    return True


def build_project_library_workbook(entry):
    if not entry:
        return None
    manual_rows = sanitize_manual_costing_rows(entry.get("manual_rows", []))
    if manual_rows:
        return build_manual_costing_workbook_buffer(
            entry.get("project_code", ""),
            entry.get("project_name", "") or entry.get("file_name", ""),
            entry.get("project_status", "Active"),
            manual_rows,
        )
    df_all = records_to_dataframe(entry.get("df_all_records", []))
    if df_all.empty:
        return None
    po_data = records_to_dataframe(entry.get("po_records", []))
    buffer = BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        df_all.to_excel(writer, sheet_name="Dataset_Bersih", index=False)
        if not po_data.empty:
            po_data.to_excel(writer, sheet_name="List_PO", index=False)
        summary = pd.DataFrame(
            [
                {"Field": "Project", "Value": entry.get("project_name", "") or entry.get("file_name", "")},
                {"Field": "Project Code", "Value": entry.get("project_code", "")},
                {"Field": "Status", "Value": entry.get("project_status", "Active")},
                {"Field": "Source", "Value": "Upload Excel" if entry.get("source") == "upload" else "Input Manual"},
                {"Field": "Updated At", "Value": entry.get("updated_at", "-")},
                {"Field": "Rows", "Value": int(entry.get("row_count", 0) or 0)},
                {"Field": "Package Mode", "Value": "Ya" if entry.get("has_package_mode") else "Tidak"},
            ]
        )
        summary.to_excel(writer, sheet_name="Ringkasan", index=False)
    return buffer.getvalue()


def build_manual_costing_dataframe(rows):
    manual_df = pd.DataFrame(rows or [])
    if manual_df.empty:
        raise ValueError("Belum ada baris costing manual untuk dianalisis.")

    rename_map = {
        "item_number": "Number",
        "kategori_asli": "Kategori_Asli",
        "sub_kategori": "Sub_Kategori",
        "jenis": "Jenis",
        "deskripsi": "Deskripsi",
        "merk": "Merk",
        "referensi": "Referensi",
        "jumlah": "Jumlah",
        "satuan": "Satuan",
        "bp_unit": "BP_Unit",
        "jumlah_actual": "Jumlah_Actual",
        "actual_unit": "Actual_Unit",
        "up_unit": "UP_Unit",
        "ket": "Ket",
        "catatan": "Catatan",
        "tipe_item": "Tipe_Item",
        "paket_induk": "Paket_Induk",
    }
    manual_df = manual_df.rename(columns=rename_map)

    for column in ["Jumlah", "BP_Unit", "Jumlah_Actual", "Actual_Unit", "UP_Unit"]:
        if column not in manual_df.columns:
            manual_df[column] = 0
        manual_df[column] = pd.to_numeric(manual_df[column], errors="coerce").fillna(0)

    manual_df["Jumlah_Actual"] = manual_df["Jumlah_Actual"].where(manual_df["Jumlah_Actual"] > 0, manual_df["Jumlah"])
    manual_df["Ext_BP"] = manual_df["Jumlah"] * manual_df["BP_Unit"]
    manual_df["Ext_Actual"] = manual_df["Jumlah_Actual"] * manual_df["Actual_Unit"]
    manual_df["Ext_Unit_Price"] = manual_df["Jumlah"] * manual_df["UP_Unit"]
    manual_df["Kategori"] = manual_df.get("Kategori_Asli", pd.Series(["General"] * len(manual_df))).fillna("General").astype(str).str.strip()
    manual_df["Number"] = manual_df.get("Number", "").fillna("").astype(str).str.strip()
    manual_df["Sub_Kategori"] = manual_df.get("Sub_Kategori", "-").fillna("-").astype(str).str.strip().replace({"": "-"})
    manual_df["Jenis"] = manual_df.get("Jenis", "Material").fillna("Material").astype(str).str.strip().replace({"": "Material"})
    manual_df["Deskripsi"] = manual_df.get("Deskripsi", "Item").fillna("Item").astype(str).str.strip()
    manual_df["Merk"] = manual_df.get("Merk", "-").fillna("-").astype(str).str.strip()
    manual_df["Referensi"] = manual_df.get("Referensi", "-").fillna("-").astype(str).str.strip()
    manual_df["Satuan"] = manual_df.get("Satuan", "unit").fillna("unit").astype(str).str.strip()
    manual_df["Catatan"] = manual_df.get("Catatan", "-").fillna("-").astype(str).str.strip().replace({"": "-"})
    manual_df["Tipe_Item"] = manual_df.get("Tipe_Item", "Item Satuan").fillna("Item Satuan").astype(str).str.strip().replace({"": "Item Satuan"})
    manual_df["Paket_Induk"] = manual_df.get("Paket_Induk", "").fillna("").astype(str).str.strip()
    manual_df["Ket"] = np.where(
        manual_df["Ext_Actual"] > manual_df["Ext_BP"],
        "STOP",
        np.where(manual_df["Ext_Actual"] == manual_df["Ext_BP"], "PAS", "OK"),
    )
    manual_df.loc[
        manual_df["Tipe_Item"].eq("Komponen Sepaket") & manual_df["Paket_Induk"].eq(""),
        "Paket_Induk",
    ] = manual_df.loc[
        manual_df["Tipe_Item"].eq("Komponen Sepaket") & manual_df["Paket_Induk"].eq(""),
        "Kategori",
    ]

    normalized = normalize_dataframe(manual_df)
    if "Paket_Induk" not in normalized.columns:
        normalized["Paket_Induk"] = ""
    normalized["Paket_Induk"] = normalized["Paket_Induk"].fillna("").astype(str).str.strip()
    normalized.loc[
        normalized["Tipe_Item"].eq("Komponen Sepaket") & normalized["Paket_Induk"].eq(""),
        "Paket_Induk",
    ] = normalized.loc[
        normalized["Tipe_Item"].eq("Komponen Sepaket") & normalized["Paket_Induk"].eq(""),
        "Kategori_Asli",
    ]
    normalized["Status_Budget_Bersih"] = np.where(
        pd.to_numeric(normalized["Selisih_Budget"], errors="coerce").fillna(0) < 0,
        "Defisit dari Budget",
        np.where(
            pd.to_numeric(normalized["Selisih_Budget"], errors="coerce").fillna(0) > 0,
            "Surplus dari Budget",
            "On Budget",
        ),
    )
    normalized["Status_UP_Bersih"] = np.where(
        pd.to_numeric(normalized["Selisih_UP"], errors="coerce").fillna(0) < 0,
        "Defisit dari UP",
        np.where(
            pd.to_numeric(normalized["Selisih_UP"], errors="coerce").fillna(0) > 0,
            "Surplus dari UP",
            "On UP",
        ),
    )
    normalized["Is_Scope"] = normalized["Tipe_Item"].fillna("").astype(str).eq("Komponen Sepaket")
    return normalized


def sanitize_manual_costing_rows(rows):
    clean_rows = []
    for row in rows:
        kategori = str(row.get("kategori_asli", "")).strip()
        deskripsi = str(row.get("deskripsi", "")).strip()
        if not kategori and not deskripsi:
            continue
        clean_rows.append(
            {
                "item_number": str(row.get("item_number", "")).strip(),
                "kategori_asli": kategori or "General",
                "sub_kategori": str(row.get("sub_kategori", "")).strip() or "-",
                "jenis": str(row.get("jenis", "Material")).strip() or "Material",
                "deskripsi": deskripsi or kategori or "Item",
                "merk": str(row.get("merk", "")).strip() or "-",
                "referensi": str(row.get("referensi", "")).strip() or "-",
                "jumlah": float(parse_flexible_number(row.get("jumlah", 0))),
                "satuan": str(row.get("satuan", "")).strip() or "unit",
                "bp_unit": float(parse_flexible_number(row.get("bp_unit", 0))),
                "jumlah_actual": float(parse_flexible_number(row.get("jumlah_actual", 0))),
                "actual_unit": float(parse_flexible_number(row.get("actual_unit", 0))),
                "up_unit": float(parse_flexible_number(row.get("up_unit", 0))),
                "ket": str(row.get("ket", "")).strip() or "OK",
                "catatan": str(row.get("catatan", "")).strip() or "-",
                "tipe_item": str(row.get("tipe_item", "")).strip() or "Item Satuan",
                "paket_induk": str(row.get("paket_induk", "")).strip(),
            }
        )
    return clean_rows


def build_manual_editor_dataframe(rows):
    display_rows = []
    for row in rows:
        qty = parse_flexible_number(row.get("jumlah", 0))
        qty_actual = parse_flexible_number(row.get("jumlah_actual", 0))
        bp_unit = parse_flexible_number(row.get("bp_unit", 0))
        actual_unit = parse_flexible_number(row.get("actual_unit", 0))
        up_unit = parse_flexible_number(row.get("up_unit", 0))
        effective_qty_actual = qty_actual if qty_actual > 0 else qty
        ext_bp = qty * bp_unit
        ext_actual = effective_qty_actual * actual_unit
        ext_up = qty * up_unit
        selisih_budget = ext_bp - ext_actual
        selisih_up = ext_up - ext_actual
        status_budget = "Defisit dari Budget" if selisih_budget < 0 else "Surplus dari Budget" if selisih_budget > 0 else "On Budget"
        status_up = "Defisit dari UP" if selisih_up < 0 else "Surplus dari UP" if selisih_up > 0 else "On UP"
        ket = "STOP" if ext_actual > ext_bp else "PAS" if ext_actual == ext_bp else "OK"

        display_rows.append(
            {
                "Number": str(row.get("item_number", "")).strip(),
                "Kategori": str(row.get("kategori_asli", "")).strip(),
                "Sub Kategori": str(row.get("sub_kategori", "")).strip(),
                "Jenis": str(row.get("jenis", "Material")).strip() or "Material",
                "Deskripsi": str(row.get("deskripsi", "")).strip(),
                "Brand": str(row.get("merk", "")).strip(),
                "Reference": str(row.get("referensi", "")).strip(),
                "Qty": qty,
                "Unit": str(row.get("satuan", "")).strip() or "unit",
                "BP": format_manual_money(bp_unit),
                "Extended BP": format_manual_money(ext_bp),
                "Qty Actual": qty_actual,
                "Actual": format_manual_money(actual_unit),
                "Extended Actual": format_manual_money(ext_actual),
                "Unit Price": format_manual_money(up_unit),
                "Extended Unit Price": format_manual_money(ext_up),
                "Selisih Budget": format_manual_money(abs(selisih_budget)),
                "Status Budget": status_budget,
                "Selisih UP": format_manual_money(abs(selisih_up)),
                "Status UP": status_up,
                "Ket": ket,
                "Tipe Item": str(row.get("tipe_item", "Item Satuan")).strip() or "Item Satuan",
                "Paket Induk": str(row.get("paket_induk", "")).strip(),
                "Catatan / PO": str(row.get("catatan", "")).strip(),
            }
        )
    return pd.DataFrame(display_rows)


def editor_dataframe_to_rows(editor_df):
    rows = []
    for row in editor_df.to_dict(orient="records"):
        rows.append(
            {
                "item_number": str(row.get("Number", "")).strip(),
                "kategori_asli": str(row.get("Kategori", "")).strip(),
                "sub_kategori": str(row.get("Sub Kategori", "")).strip(),
                "jenis": str(row.get("Jenis", "Material")).strip() or "Material",
                "deskripsi": str(row.get("Deskripsi", "")).strip(),
                "merk": str(row.get("Brand", "")).strip(),
                "referensi": str(row.get("Reference", "")).strip(),
                "jumlah": parse_flexible_number(row.get("Qty", 0)),
                "satuan": str(row.get("Unit", "")).strip() or "unit",
                "bp_unit": parse_flexible_number(row.get("BP", 0)),
                "jumlah_actual": parse_flexible_number(row.get("Qty Actual", 0)),
                "actual_unit": parse_flexible_number(row.get("Actual", 0)),
                "up_unit": parse_flexible_number(row.get("Unit Price", 0)),
                "ket": str(row.get("Ket", "")).strip() or "OK",
                "catatan": str(row.get("Catatan / PO", "")).strip(),
                "tipe_item": str(row.get("Tipe Item", "Item Satuan")).strip() or "Item Satuan",
                "paket_induk": str(row.get("Paket Induk", "")).strip(),
            }
        )
    return rows


@st.cache_data(show_spinner="Memuat data...")
def cached_load_file(file_bytes, source_name="Project Costing"):
    payload = build_normalized_costing_frames(file_bytes, source_name)
    df_all = payload["frames"]["Dataset_Bersih"].copy()
    if "Kategori_Internal" in df_all.columns:
        df_all = df_all.rename(columns={"Kategori_Internal": "Kategori"})
    if "Kategori_Asli" not in df_all.columns and "Kategori_Display" in df_all.columns:
        df_all["Kategori_Asli"] = df_all["Kategori_Display"]
    elif "Kategori_Display" in df_all.columns:
        kategori_tampil = df_all["Kategori_Display"].fillna("").astype(str).str.strip()
        kategori_asli = df_all["Kategori_Asli"].fillna("").astype(str).str.strip()
        df_all["Kategori_Asli"] = kategori_asli.where(kategori_asli.ne(""), kategori_tampil)
    if "Selisih_Budget_Bersih" in df_all.columns and "Selisih_Budget" not in df_all.columns:
        df_all["Selisih_Budget"] = df_all["Selisih_Budget_Bersih"]
    if "Selisih_UP_Bersih" in df_all.columns and "Selisih_UP" not in df_all.columns:
        df_all["Selisih_UP"] = df_all["Selisih_UP_Bersih"]
    if "Status_Budget_Bersih" in df_all.columns and "Status_Budget" not in df_all.columns:
        df_all["Status_Budget"] = df_all["Status_Budget_Bersih"]
    if "Status_UP_Bersih" in df_all.columns and "Status_UP" not in df_all.columns:
        df_all["Status_UP"] = df_all["Status_UP_Bersih"]
    if "Is_Scope" not in df_all.columns:
        df_all["Is_Scope"] = df_all["Tipe_Item"].fillna("").astype(str).eq("Komponen Sepaket")
    return df_all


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
            <div style='text-align:center;margin-top:-12px'>
                <div style='font-size:20px;font-weight:900;color:#EAF4FB;line-height:1.2'>PT KRESNA KARYA TEKNOLOGI</div>
            </div>
            """,
            unsafe_allow_html=True,
        )
        st.markdown("<div style='height:58px'></div>", unsafe_allow_html=True)
        render_live_datetime("compact")
        st.markdown("<hr style='margin:12px 0'>", unsafe_allow_html=True)
        has_data = "df_all" in st.session_state
        has_package_mode = bool(st.session_state.get("has_package_mode", False))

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
            if has_package_mode:
                show_scope = st.toggle("Tampilkan komponen sepaket", True, key="k_scope")
            else:
                show_scope = False
        else:
            category = "Semua"
            classifications = []
            ket = "Semua"
            show_scope = False
        return category, classifications, ket, show_scope


def drop_dashboard_headers(df_all):
    data = df_all.copy()
    category_display = get_display_category(data).fillna("").astype(str).str.strip().str.upper()
    canonical_display = data["Kategori"].fillna("").astype(str).str.strip().replace(DISPLAY_CATEGORY_NAMES).str.upper()
    desc = data["Deskripsi"].fillna("").astype(str).str.strip().str.upper()
    sub_category = (
        data["Sub_Kategori"].fillna("").astype(str).str.strip().str.upper()
        if "Sub_Kategori" in data.columns
        else __import__("pandas").Series([""] * len(data), index=data.index)
    )
    header_like_mask = (
        (desc.eq(category_display) | desc.eq(canonical_display) | desc.eq(sub_category))
        & data["Ext_BP"].fillna(0).eq(0)
        & data["Ext_Actual"].fillna(0).eq(0)
        & data["Ext_Unit_Price"].fillna(0).eq(0)
    )
    return data.loc[~header_like_mask].copy()


def store_dataset(df_all, file_name, po_data=None):
    df_all = drop_dashboard_headers(df_all)
    has_package = bool(df_all["Tipe_Item"].fillna("").astype(str).eq("Komponen Sepaket").any())
    st.session_state["df_all"] = df_all
    st.session_state["df_fin"] = df_all[df_all["Tipe_Item"].isin(["Item Satuan", "Item Sepaket"])].copy()
    st.session_state["df_scope"] = df_all[df_all["Tipe_Item"] == "Komponen Sepaket"].copy()
    st.session_state["po_data"] = po_data if po_data is not None else None
    st.session_state["file_name"] = file_name
    st.session_state["has_package_mode"] = has_package
    st.session_state["dashboard_mode"] = "package" if has_package else "standard"
    reset_action_tracker(file_name)
    return df_all


def ensure_manual_workspace_state():
    if "manual_costing_rows" not in st.session_state:
        st.session_state["manual_costing_rows"] = [blank_manual_costing_row("1")]
    st.session_state.setdefault("manual_project_lookup", "")
    st.session_state.setdefault("manual_project_code", "")
    st.session_state.setdefault("manual_project_name", "")
    st.session_state.setdefault("manual_project_status", "Active")
    st.session_state.setdefault("costing_entry_mode", "upload")
    st.session_state.setdefault("project_library_show_recent", True)


def render_excel_upload_workflow():
    st.markdown("<div class='entry-section-label'>Upload Workbook</div>", unsafe_allow_html=True)
    st.markdown(
        """
        <div class='upload-top'>
            <div style='font-size:22px;font-weight:900;color:#1A5276;margin-bottom:8px'>Upload Project Workbook</div>
            <div style='font-size:14px;color:#5D6D7E;line-height:1.85'>
                Drag and drop or browse an <b>.xlsx</b> project workbook from your device.<br>
                The system will read the source file, prepare the costing structure automatically, and open the analysis dashboard without requiring manual rework.
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )
    uploaded = st.file_uploader(
        "Upload file costing project",
        type=["xlsx"],
        key="main_upload",
        label_visibility="collapsed",
    )
    if uploaded is not None:
        with st.spinner("Memproses file..."):
            cached_load_file.clear()
            cached_load_po.clear()
            file_bytes = uploaded.getvalue()
            file_name = uploaded.name.replace(".xlsx", "").replace("_", " ").title()
            df_all = cached_load_file(file_bytes, file_name)
            po_data = cached_load_po(file_bytes)
            df_all = store_dataset(df_all, file_name, po_data)
            save_project_library_entry(
                entry_key=f"upload::{file_name.strip().lower()}",
                source="upload",
                file_name=file_name,
                df_all=df_all,
                po_data=po_data,
                project_name=file_name,
            )
            save_upload_history(
                file_name,
                file_bytes,
                df_all,
                st.session_state["df_fin"],
                st.session_state["df_scope"],
            )
        st.rerun()


def render_project_library():
    entries = list_project_library_entries()
    if not entries:
        st.markdown("<div class='manual-history-empty'>Belum ada project yang tersimpan.</div>", unsafe_allow_html=True)
        return

    default_pick = st.session_state.get("project_library_pick")
    if not default_pick or not resolve_project_library_entry(default_pick):
        st.session_state["project_library_pick"] = entries[0]["label"]

    def _fmt_short(dt_value):
        try:
            return datetime.fromisoformat(str(dt_value)).strftime("%d %b %Y, %H:%M")
        except Exception:
            return str(dt_value or "-")

    def _badge(text, kind):
        return f"<span class='library-badge {kind}'>{escape(text)}</span>"

    def _status_class(status):
        value = str(status or "").strip().lower()
        return {
            "active": "active",
            "draft": "draft",
            "completed": "completed",
            "archived": "archived",
        }.get(value, "active")

    def _source_label(entry):
        return "Upload Excel" if entry.get("source") == "upload" else "Manual Entry"

    def _mode_label(entry):
        return "Package" if entry.get("has_package_mode") else "Standard"

    search_query = st.text_input(
        "Search project",
        value=st.session_state.get("project_library_search", ""),
        key="project_library_search",
        placeholder="Cari nama atau kode project",
    )
    filtered_entries = entries
    if search_query.strip():
        q = search_query.strip().lower()
        filtered_entries = [
            entry for entry in filtered_entries
            if q in str(entry.get("project_name", "")).lower()
            or q in str(entry.get("project_code", "")).lower()
            or q in str(entry.get("label", "")).lower()
        ]

    if filtered_entries:
        selected_entry = resolve_project_library_entry(st.session_state.get("project_library_pick"))
        selected_key = selected_entry["entry_key"] if selected_entry else None
        if not selected_key or all(entry["entry_key"] != selected_key for entry in filtered_entries):
            st.session_state["project_library_pick"] = filtered_entries[0]["label"]
        selected_entry = resolve_project_library_entry(st.session_state.get("project_library_pick"))
    else:
        selected_entry = None

    st.markdown("<div class='manual-history-title' style='font-size:16px;margin-top:6px'>Project Archive</div>", unsafe_allow_html=True)
    if not filtered_entries:
        st.markdown(
            "<div class='library-empty'><div class='library-empty-title'>No matching projects</div><div>Coba ubah kata kunci pencarian.</div></div>",
            unsafe_allow_html=True,
        )
    for entry in filtered_entries:
        source_label = _source_label(entry)
        status_label = entry["project_status"] or "-"
        package_label = _mode_label(entry)
        is_selected = bool(selected_entry and selected_entry["entry_key"] == entry["entry_key"])
        card_class = "project-card active" if is_selected else "project-card"
        export_workbook = build_project_library_workbook(entry)

        st.markdown("<div style='height:4px'></div>", unsafe_allow_html=True)
        card_col, action_col = st.columns([4.4, 2.0], gap="medium")
        with card_col:
            st.markdown(
                (
                    f"<div class='{card_class}'>"
                    f"<div class='project-card-title'>{escape(entry['project_name'] or entry['label'])}</div>"
                    f"<div class='project-card-code'>{escape(entry['project_code'] or 'No code')}</div>"
                    f"<div class='project-card-sub'>{escape(source_label)} | {escape(package_label)} | {escape(status_label)}</div>"
                    f"<div class='project-card-sub'>Last updated: {escape(_fmt_short(entry.get('updated_at')))}</div>"
                    f"<div class='project-card-sub'>{int(entry.get('row_count', 0) or 0):,} rows</div>"
                    "</div>"
                ),
                unsafe_allow_html=True,
            )
            if st.button(
                "Select",
                key=f"project_library_pick_{entry['entry_key']}",
                use_container_width=False,
                type="secondary" if not is_selected else "primary",
            ):
                st.session_state["project_library_pick"] = entry["label"]
                st.rerun()
        with action_col:
            st.caption("Project Actions")
            action_options = ["Open Dashboard", "Open Table", "Delete Project"]
            selected_action = st.selectbox(
                "Select action",
                action_options,
                key=f"project_library_action_{entry['entry_key']}",
                label_visibility="collapsed",
            )
            run_disabled = selected_action == "Open Table" and not bool(entry.get("manual_rows"))
            if st.button("Run Action", use_container_width=True, key=f"project_library_run_action_{entry['entry_key']}"):
                st.session_state["project_library_pick"] = entry["label"]
                if selected_action == "Open Dashboard":
                    if open_library_dashboard(entry):
                        st.rerun()
                    else:
                        st.warning("The selected project does not contain a dashboard-ready dataset.")
                elif selected_action == "Open Table":
                    if not bool(entry.get("manual_rows")):
                        st.info("Open Table is available only for worksheet-based projects.")
                    else:
                        load_manual_project_into_state(entry)
                        st.session_state["costing_entry_mode"] = "manual"
                        st.rerun()
                elif selected_action == "Delete Project":
                    delete_project_library_entry(entry["entry_key"])
                    if st.session_state.get("manual_project_code") == entry.get("project_code"):
                        st.session_state["manual_project_code"] = ""
                        st.session_state["manual_project_name"] = ""
                        st.session_state["manual_project_status"] = "Active"
                        st.session_state["manual_costing_rows"] = [blank_manual_costing_row("1")]
                    st.rerun()
            if run_disabled:
                st.caption("Open Table is available only for worksheet-based projects.")
            st.download_button(
                "Download Excel",
                data=export_workbook or b"",
                file_name=f"{(entry.get('project_code') or entry.get('file_name') or 'project')}_manual_costing.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
                disabled=not bool(export_workbook),
                key=f"project_library_download_excel_{entry['entry_key']}",
            )


def render_manual_costing_workflow():
    ensure_manual_workspace_state()
    st.markdown(
        """
        <div class='manual-intro-card'>
            <div class='manual-intro-eyebrow'>Costing Worksheet</div>
            <div class='manual-intro-body'>
                Use this worksheet to enter costing data directly in the system.
                Derived values such as <b>Extended BP</b>, <b>Extended Actual</b>, <b>Extended Unit Price</b>,
                <b>Budget Variance</b>, and <b>Budget Status</b> are calculated automatically.
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    st.markdown("<div class='manual-section-title'>Project Setup</div>", unsafe_allow_html=True)
    with st.container():
        p1, p2, p3 = st.columns([1.1, 1.7, 0.8], gap="medium")
        with p1:
            st.text_input("Kode Project", key="manual_project_code")
        with p2:
            st.text_input("Nama Project", key="manual_project_name")
        with p3:
            st.selectbox("Status", MANUAL_STATUS_OPTIONS, key="manual_project_status")

    editor_df = build_manual_editor_dataframe(st.session_state["manual_costing_rows"])
    edited_df = st.data_editor(
        editor_df,
        use_container_width=True,
        hide_index=True,
        key="manual_costing_editor_streamlit",
        height=500,
        num_rows="dynamic",
        row_height=42,
        disabled=[
            "Extended BP",
            "Extended Actual",
            "Extended Unit Price",
            "Selisih Budget",
            "Status Budget",
            "Selisih UP",
            "Status UP",
            "Ket",
        ],
        column_config={
            "Number": st.column_config.TextColumn("Number", width="small"),
            "Kategori": st.column_config.TextColumn("Kategori", width="medium"),
            "Sub Kategori": st.column_config.TextColumn("Sub Kategori", width="medium"),
            "Jenis": st.column_config.SelectboxColumn("Jenis", options=MANUAL_JENIS_OPTIONS, width="small"),
            "Deskripsi": st.column_config.TextColumn("Deskripsi", width="large"),
            "Brand": st.column_config.TextColumn("Brand", width="medium"),
            "Reference": st.column_config.TextColumn("Reference", width="medium"),
            "Qty": st.column_config.NumberColumn("Qty", width="small", format="%.2f"),
            "Unit": st.column_config.TextColumn("Unit", width="small"),
            "BP": st.column_config.TextColumn("BP", width="medium", help="Input harga satuan budget. Contoh: 200000, 1.200.000, 1,2m"),
            "Extended BP": st.column_config.TextColumn("Extended BP", width="medium", help="Rumus: Qty x BP"),
            "Qty Actual": st.column_config.NumberColumn("Qty Actual", width="small", format="%.2f"),
            "Actual": st.column_config.TextColumn("Actual", width="medium", help="Input harga satuan actual. Contoh: 850000 atau 1,5m"),
            "Extended Actual": st.column_config.TextColumn("Extended Actual", width="medium", help="Rumus: Qty Actual x Actual"),
            "Unit Price": st.column_config.TextColumn("Unit Price", width="medium", help="Input harga jual per unit."),
            "Extended Unit Price": st.column_config.TextColumn("Extended Unit Price", width="medium", help="Rumus: Qty x Unit Price"),
            "Selisih Budget": st.column_config.TextColumn("Selisih Budget", width="medium", help="Rumus: Extended BP - Extended Actual"),
            "Status Budget": st.column_config.TextColumn("Status Budget", width="medium", help="Defisit jika negatif, Surplus jika positif, On Budget jika nol"),
            "Selisih UP": st.column_config.TextColumn("Selisih UP", width="medium", help="Rumus: Extended Unit Price - Extended Actual"),
            "Status UP": st.column_config.TextColumn("Status UP", width="medium", help="Defisit jika negatif, Surplus jika positif, On UP jika nol"),
            "Ket": st.column_config.TextColumn("Ket", width="small", help="STOP jika actual melebihi budget, PAS jika sama, OK jika masih di bawah."),
            "Tipe Item": st.column_config.SelectboxColumn("Tipe Item", options=MANUAL_TIPE_OPTIONS, width="medium"),
            "Paket Induk": st.column_config.TextColumn("Paket Induk", width="medium"),
            "Catatan / PO": st.column_config.TextColumn("Catatan / PO", width="large"),
        },
    )
    st.session_state["manual_costing_rows"] = editor_dataframe_to_rows(edited_df)

    st.markdown(
        "<div class='manual-action-note'>Gunakan <b>Analyze</b> setelah tabel siap agar hasil costing langsung masuk ke dashboard. Jika ada satu row yang salah, cukup edit atau hapus row tersebut langsung di tabel lalu jalankan <b>Analyze</b> lagi.</div>",
        unsafe_allow_html=True,
    )

    export_rows = sanitize_manual_costing_rows(st.session_state["manual_costing_rows"])
    export_ready = bool(export_rows and str(st.session_state.get("manual_project_code", "")).strip() and str(st.session_state.get("manual_project_name", "")).strip())
    workbook_bytes = None
    if export_ready:
        workbook_bytes = build_manual_costing_workbook_buffer(
            str(st.session_state.get("manual_project_code", "")).strip(),
            str(st.session_state.get("manual_project_name", "")).strip(),
            str(st.session_state.get("manual_project_status", "Active")).strip(),
            export_rows,
        )

    st.markdown("<div class='manual-toolbar-wrap'>", unsafe_allow_html=True)
    b1, b2, b3, b4, b5 = st.columns([1, 0.9, 0.95, 1.1, 0.9], gap="small")
    with b1:
        if st.button("Load", use_container_width=True):
            project_ref = (
                st.session_state.get("manual_project_lookup")
                or st.session_state.get("manual_project_code")
                or st.session_state.get("manual_project_name")
            )
            selected = resolve_project_library_entry(project_ref)
            if not selected or not selected.get("manual_rows"):
                st.warning("Project manual belum ditemukan atau belum memiliki worksheet manual.")
            else:
                load_manual_project_into_state(selected)
                st.rerun()
    with b2:
        if st.button("Add Row", use_container_width=True):
            next_number = len(st.session_state["manual_costing_rows"]) + 1
            st.session_state["manual_costing_rows"].append(blank_manual_costing_row(str(next_number)))
            st.rerun()
    with b3:
        st.download_button(
            "Export",
            data=workbook_bytes or b"",
            file_name=f"{str(st.session_state.get('manual_project_code', 'manual_costing')).strip() or 'manual_costing'}_manual_costing.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
            disabled=not bool(workbook_bytes),
        )
    with b4:
        if st.button("Analyze", type="primary", use_container_width=True):
            project_code = str(st.session_state.get("manual_project_code", "")).strip()
            project_name = str(st.session_state.get("manual_project_name", "")).strip()
            project_status = str(st.session_state.get("manual_project_status", "Active")).strip() or "Active"
            if not project_code or not project_name:
                st.warning("Kode Project dan Nama Project wajib diisi.")
            else:
                manual_rows = sanitize_manual_costing_rows(st.session_state["manual_costing_rows"])
                if not manual_rows:
                    st.warning("Belum ada baris costing manual yang siap dianalisis.")
                else:
                    df_all = build_manual_costing_dataframe(manual_rows)
                    store_dataset(df_all, project_name, None)
                    st.session_state["manual_project_lookup"] = f"{project_code} - {project_name}"
                    save_manual_project_rows(project_code, project_name, project_status, manual_rows)
                    save_project_library_entry(
                        entry_key=project_code,
                        source="manual",
                        file_name=project_name,
                        df_all=df_all,
                        po_data=None,
                        manual_rows=manual_rows,
                        project_code=project_code,
                        project_name=project_name,
                        project_status=project_status,
                    )
                    st.rerun()
    with b5:
        if st.button("Clear", use_container_width=True):
            st.session_state["manual_costing_rows"] = [blank_manual_costing_row("1")]
            st.rerun()
    st.markdown("</div>", unsafe_allow_html=True)


def render_upload_page():
    ensure_manual_workspace_state()
    st.markdown("<div style='margin-top:30px'></div>", unsafe_allow_html=True)
    logo_path = os.path.join(APP_DIR, "Logo KTT.png")
    current_mode = st.session_state.get("costing_entry_mode", "upload")
    top_left, top_center, top_right = st.columns([1, 2, 1])
    if os.path.exists(logo_path):
        with top_center:
            a, b, c = st.columns([1, 1, 1])
            with b:
                st.image(logo_path, width=120)
    with top_center:
        intro_html = (
            "<div style='text-align:center;margin:16px 0 22px'>"
            "<div style='font-size:30px;font-weight:900;color:#13283A;letter-spacing:-.02em'>"
            "Project Costing Control Center"
            "</div>"
        )
        if current_mode == "upload":
            intro_html += (
                "<div style='font-size:15px;color:#5D6D7E;margin-top:8px;line-height:1.8'>"
                "Upload a source costing workbook to review budget position, actual cost, margin, operational insight, "
                "and follow-up priorities in one structured dashboard."
                "</div>"
            )
        elif current_mode == "library":
            intro_html += (
                "<div style='font-size:15px;color:#5D6D7E;margin-top:8px;line-height:1.8'>"
                "Reopen archived projects, continue to the dashboard, access saved worksheets, "
                "or download the project workbook from a single archive."
                "</div>"
            )
        intro_html += "</div>"
        st.markdown(intro_html, unsafe_allow_html=True)

    switch_left, switch_center, switch_right = st.columns([1, 2.4, 1])
    with switch_center:
        st.markdown(
            """
            <div class='entry-switch-wrap'>
                <div class='entry-switch-title'>Workflow Selection</div>
                <div class='entry-switch-copy'>
                    Choose how you want to continue: upload a workbook, work from the costing worksheet, or reopen a saved project.
                </div>
            </div>
            """,
            unsafe_allow_html=True,
        )
        m1, m2, m3 = st.columns([1, 1, 1], gap="small")
        with m1:
            if st.button(
                "Upload Workbook",
                type="primary" if current_mode == "upload" else "secondary",
                use_container_width=True,
            ):
                st.session_state["costing_entry_mode"] = "upload"
                st.rerun()
        with m2:
            if st.button(
                "Costing Worksheet",
                type="primary" if current_mode == "manual" else "secondary",
                use_container_width=True,
            ):
                st.session_state["costing_entry_mode"] = "manual"
                st.rerun()
        with m3:
            if st.button(
                "Project Archive",
                type="primary" if current_mode == "library" else "secondary",
                use_container_width=True,
            ):
                st.session_state["costing_entry_mode"] = "library"
                st.rerun()
    st.markdown("<div style='height:14px'></div>", unsafe_allow_html=True)
    if current_mode == "upload":
        left, center, right = st.columns([1, 2, 1])
        with center:
            render_excel_upload_workflow()
    elif current_mode == "library":
        lib_left, lib_center, lib_right = st.columns([1, 2.4, 1])
        with lib_center:
            render_project_library()
    else:
        render_manual_costing_workflow()
    st.markdown(
        "<div style='text-align:center;margin-top:18px;font-size:12px;color:#AAB7B8'>Powered by Starup Vision Technology Integrator</div>",
        unsafe_allow_html=True,
    )
    st.stop()


def render_header(file_name):
    has_package_mode = bool(st.session_state.get("has_package_mode", False))
    subtitle = (
        "Dashboard ini menyajikan ringkasan posisi anggaran, realisasi biaya, margin, serta prioritas tindak lanjut "
        "untuk membantu evaluasi kinerja biaya proyek dan mendukung pengambilan keputusan manajemen secara lebih cepat dan terarah."
        if has_package_mode
        else "Dashboard ini menyajikan ringkasan posisi anggaran, realisasi biaya, margin, dan area tindak lanjut "
        "untuk proyek dengan struktur item satuan tanpa paket harga, sehingga pembacaan biaya lebih fokus pada item aktual dan kategori kerja."
    )
    main_col, time_col, action_col = st.columns([4.25, 1.55, 1.2], gap="medium")
    with main_col:
        st.markdown(
            (
                "<div class='hero'>"
                f"<h1>{escape(str(file_name))}</h1>"
                f"<p>{escape(subtitle)}</p>"
                "</div>"
            ),
            unsafe_allow_html=True,
        )
    with time_col:
        st.markdown("<div style='margin-top:12px'></div>", unsafe_allow_html=True)
        render_live_datetime("full")
    with action_col:
        st.markdown("<div style='margin-top:12px'></div>", unsafe_allow_html=True)
        if "df_fin" in st.session_state and "df_scope" in st.session_state:
            df = st.session_state["df_fin"].copy()
            metrics = compute_metrics(df, st.session_state["df_scope"])
            summary_text = build_executive_summary(file_name, df, metrics)
            st.download_button(
                "Download Summary",
                summary_text.encode("utf-8"),
                file_name=f"{file_name.replace(' ', '_').lower()}_executive_summary.txt",
                mime="text/plain",
                use_container_width=True,
            )
        if st.button("Exit Project", use_container_width=True):
            for key in ["df_all", "df_fin", "df_scope", "po_data", "file_name", "processed_preview", "show_processed_notice", "has_package_mode", "dashboard_mode"]:
                st.session_state.pop(key, None)
            st.rerun()


def render_kpis(df, df_fin, df_scope, metrics):
    has_package_mode = bool(st.session_state.get("has_package_mode", False))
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
    stop_total = int((all_stop_df["Ket"] == "STOP").sum())
    package_stop_note = "Item berstatus STOP"
    stop_tone = "red"
    if has_package_mode:
        package_meta = build_package_meta(all_stop_df)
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
        stop_tone = "purple" if has_packaged_stop else "red"
    d5.markdown(
        kpi(
            "Status STOP",
            f"{stop_total} item / baris" if has_package_mode else f"{stop_total} item",
            package_stop_note,
            stop_tone,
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
    has_package_mode = bool(st.session_state.get("has_package_mode", False))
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
            count_line = f"{int(row.get('Item_Keuangan', row.get('Items', 0)))} item keuangan"
            if has_package_mode:
                count_line += (
                    f" | {int(row.get('Komponen_Sepaket', 0))} komponen sepaket"
                    f" | {int(row.get('Total_Baris', row.get('Items', 0)))} total baris"
                )
            else:
                count_line += f" | {int(row.get('Total_Baris', row.get('Items', 0)))} total item"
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
                        {count_line}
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
                comp_name = uploaded.name.replace(".xlsx", "").replace("_", " ").title()
                comp_all = cached_load_file(file_bytes, comp_name)
                comp_fin = comp_all[comp_all["Tipe_Item"].isin(["Item Satuan", "Item Sepaket"])].copy()
                comp_scope = comp_all[comp_all["Tipe_Item"] == "Komponen Sepaket"].copy()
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
    has_package_mode = bool(st.session_state.get("has_package_mode", False))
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
    if has_package_mode:
        st.caption(f"{len(base)} baris ({(~base['Is_Scope']).sum()} item keuangan + {base['Is_Scope'].sum()} komponen sepaket)")
    else:
        st.caption(f"{len(base)} item aktif untuk pembacaan dashboard")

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
    has_package_mode = bool(st.session_state.get("has_package_mode", False))

    df = apply_filters(df_fin, category, classifications, ket)
    metrics = compute_metrics(df, df_scope)

    render_header(file_name)
    render_kpis(df, df_fin, df_scope, metrics)
    render_alerts(metrics)

    if has_package_mode:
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
    else:
        tab1, tab2, tab3, tab4, tab5, tab6, tab7 = st.tabs(
            [
                "Ringkasan Keuangan",
                "Management Decision",
                "Comparison Project",
                "Insight & Tindak Lanjut",
                "Material vs Jasa",
                "PO & Dokumen",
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
            render_tab_data(df, df_all, df_fin, file_name, show_scope)

    st.markdown(
        "<div class='footer-note'>PT Kresna Karya Teknologi | Powered by Starup Vision Technology Integrator</div>",
        unsafe_allow_html=True,
    )
