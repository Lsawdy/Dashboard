from __future__ import annotations

from dataclasses import dataclass
from io import BytesIO
from pathlib import Path
from typing import Any

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

from dashboard_backend import format_idr, load_file, make_json_safe


THIN_BORDER = Border(
    left=Side(style="thin", color="D9E2EC"),
    right=Side(style="thin", color="D9E2EC"),
    top=Side(style="thin", color="D9E2EC"),
    bottom=Side(style="thin", color="D9E2EC"),
)


def _safe_str(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and pd.isna(value):
        return ""
    return str(value).strip()


def _is_blank_ket(value: Any) -> bool:
    return _safe_str(value).upper() in {"", "NAN", "<NA>", "NONE"}


def _derive_category_display(df: pd.DataFrame) -> pd.Series:
    if "Kategori_Asli" in df.columns:
        raw = df["Kategori_Asli"].fillna("").astype(str).str.strip()
        return raw.where(raw.ne(""), df["Kategori"].fillna("").astype(str).str.strip())
    return df["Kategori"].fillna("").astype(str).str.strip()


def _drop_header_rows(df: pd.DataFrame) -> pd.DataFrame:
    data = df.copy()
    category_display = _derive_category_display(data).fillna("").astype(str).str.strip().str.upper()
    desc = data["Deskripsi"].fillna("").astype(str).str.strip().str.upper()
    sub_category = (
        data["Sub_Kategori"].fillna("").astype(str).str.strip().str.upper()
        if "Sub_Kategori" in data.columns
        else pd.Series([""] * len(data), index=data.index)
    )
    header_like = (
        (desc.eq(category_display) | desc.eq(sub_category))
        & data["Ext_BP"].fillna(0).eq(0)
        & data["Ext_Actual"].fillna(0).eq(0)
        & data["Ext_Unit_Price"].fillna(0).eq(0)
    )
    return data.loc[~header_like].reset_index(drop=True)


@dataclass
class PackageGroup:
    parent_index: int
    component_indices: list[int]
    category_display: str
    package_label: str


def detect_package_groups(df: pd.DataFrame) -> list[PackageGroup]:
    groups: list[PackageGroup] = []
    if df.empty:
        return groups

    category_display = _derive_category_display(df)
    desc = df["Deskripsi"].fillna("").astype(str).str.strip()
    zero_all = (
        df["Ext_BP"].fillna(0).eq(0)
        & df["Ext_Actual"].fillna(0).eq(0)
        & df["Ext_Unit_Price"].fillna(0).eq(0)
    )
    header_like = desc.eq(category_display) & zero_all
    tipe_item = df["Tipe_Item"].fillna("").astype(str).str.strip()

    idx = 0
    while idx < len(df):
        if tipe_item.iat[idx] != "Item Sepaket":
            idx += 1
            continue

        components: list[int] = []
        scan = idx + 1
        while scan < len(df):
            same_category = category_display.iat[scan] == category_display.iat[idx]
            if not same_category:
                break
            if header_like.iat[scan]:
                break
            if tipe_item.iat[scan] != "Komponen Sepaket":
                break
            components.append(scan)
            scan += 1

        if components:
            groups.append(
                PackageGroup(
                    parent_index=idx,
                    component_indices=components,
                    category_display=category_display.iat[idx],
                    package_label=category_display.iat[idx] or desc.iat[idx],
                )
            )
        idx = scan if components else idx + 1

    return groups


def _classify_row(row: pd.Series) -> str:
    if bool(row.get("Is_Scope", False)):
        return "Komponen Sepaket"
    bp = float(row.get("Ext_BP", 0) or 0)
    act = float(row.get("Ext_Actual", 0) or 0)
    if bp == 0 and act == 0:
        return "Tidak Ada Biaya"
    if bp == 0 and act > 0:
        return "Overbudget (Unplanned)"
    if act == 0 and bp > 0:
        return "Belum Terealisasi"
    sel = float(row.get("Selisih_Budget_Bersih", bp - act) or 0)
    if sel < 0:
        return "Overbudget"
    if sel > 0:
        return "Saving / Surplus"
    return "On Budget"


def _build_insight_fields(row: pd.Series) -> tuple[str, str, str]:
    if bool(row.get("Is_Scope", False)):
        package_name = _safe_str(row.get("Paket_Induk")) or "paket induk"
        return (
            "",
            f"Komponen ini termasuk dalam {package_name} dan tidak dihitung sebagai pembelian terpisah.",
            "Review biaya bersama item induk paket.",
        )

    bp = float(row.get("Ext_BP", 0) or 0)
    act = float(row.get("Ext_Actual", 0) or 0)
    up = float(row.get("Ext_Unit_Price", 0) or 0)
    jenis = _safe_str(row.get("Jenis"))

    if jenis == "Material" and bp > 0 and act == 0:
        return (
            "Material Actual 0",
            "Item material dengan actual 0 dapat mengindikasikan kebutuhan dipenuhi dari stock existing sehingga tidak menimbulkan biaya pembelian baru.",
            "Konfirmasi ke procurement atau warehouse apakah material berasal dari stock existing atau actual belum dicatat.",
        )
    if jenis == "Jasa" and bp > 0 and act == 0:
        return (
            "Jasa Actual 0",
            "Untuk item jasa, actual 0 lebih tepat diinterpretasikan sebagai pekerjaan yang belum terealisasi atau belum ditagihkan.",
            "Konfirmasi progres pekerjaan dan status invoice ke tim proyek atau vendor jasa.",
        )
    if bp == 0 and up == 0 and act > 0:
        return (
            "Unbudgeted Cost",
            "Item dengan budget dan unit price bernilai 0 tetapi memiliki actual cost perlu dikategorikan sebagai unbudgeted cost atau biaya tambahan.",
            "Konfirmasi ke tim proyek atau finance apakah biaya ini tambahan sah, salah alokasi, atau perlu revisi budget.",
        )
    return "", "", ""


def _status_realisasi_from_klasifikasi(value: Any) -> str:
    text = _safe_str(value)
    mapping = {
        "Overbudget": "Overbudget",
        "Overbudget (Unplanned)": "Overbudget",
        "Saving / Surplus": "Saving",
        "Belum Terealisasi": "Belum Realisasi",
        "On Budget": "On Budget",
        "Tidak Ada Biaya": "On Budget",
    }
    return mapping.get(text, text or "On Budget")


def _build_cleaned_workbook_frames(df: pd.DataFrame) -> tuple[dict[str, pd.DataFrame], dict[str, list[str]]]:
    detail = df[~df["Is_Scope"]].copy()
    detail["Sub_Kategori"] = detail.get("Sub_Kategori", "-").fillna("-").astype(str).str.strip().replace({"": "-"})
    detail["Status Realisasi"] = detail["Klasifikasi"].apply(_status_realisasi_from_klasifikasi)
    detail["Status Budget"] = detail["Status_Budget_Bersih"]
    detail["Status UP"] = detail["Status_UP_Bersih"].replace({"On UP": "-"})
    detail.loc[detail["Ext_Unit_Price"].fillna(0).eq(0), "Status UP"] = "-"
    if "Referensi" in detail.columns:
        detail["Referensi"] = detail["Referensi"].fillna("-").replace({"": "-"})
    detail["Catatan / PO"] = detail["Catatan"].fillna("-").replace({"": "-"})
    for numeric_col in ["Jumlah Actual", "Actual_Unit", "UP_Unit", "BP_Unit", "Ext_BP", "Ext_Actual", "Ext_Unit_Price", "Selisih_Budget", "Selisih_UP"]:
        if numeric_col in detail.columns:
            detail[numeric_col] = pd.to_numeric(detail[numeric_col], errors="coerce").fillna(0)

    detail_cols = [
        ("Kategori", "Kategori_Asli"),
        ("Sub Kategori", "Sub_Kategori"),
        ("Jenis", "Jenis"),
        ("Deskripsi", "Deskripsi"),
        ("Merk", "Merk"),
        ("Referensi", "Referensi"),
        ("Qty Budget", "Jumlah"),
        ("Satuan", "Satuan"),
        ("Harga Satuan BP", "BP_Unit"),
        ("Extended BP", "Ext_BP"),
        ("Qty Actual", "Jumlah Actual"),
        ("Harga Satuan Actual", "Actual_Unit"),
        ("Extended Actual", "Ext_Actual"),
        ("Unit Price", "UP_Unit"),
        ("Extended Unit Price", "Ext_Unit_Price"),
        ("Selisih (BP-Actual)", "Selisih_Budget"),
        ("Selisih (UP-Actual)", "Selisih_UP"),
        ("Ket", "Ket"),
        ("Status Realisasi", "Status Realisasi"),
        ("Status Budget", "Status Budget"),
        ("Status UP", "Status UP"),
        ("Catatan / PO", "Catatan / PO"),
    ]
    data_cleaned = pd.DataFrame({target: detail[source] if source in detail.columns else "" for target, source in detail_cols})
    detail_view_cols = [
        "Kategori",
        "Sub Kategori",
        "Jenis",
        "Deskripsi",
        "Merk",
        "Qty Budget",
        "Satuan",
        "Extended BP",
        "Extended Actual",
        "Extended Unit Price",
        "Selisih (BP-Actual)",
        "Selisih (UP-Actual)",
        "Status Budget",
        "Status UP",
        "Catatan / PO",
    ]

    summary_rows: list[dict[str, Any]] = []
    category_order = []
    for value in detail["Kategori_Asli"].astype(str).tolist():
        if value not in category_order:
            category_order.append(value)
    for category in category_order:
        cat_df = detail[detail["Kategori_Asli"].astype(str).eq(category)]
        category = _safe_str(category)
        total_row = {
            "Kategori": category,
            "Sub Kategori": "(Total)",
            "Jenis": "Material+Jasa",
            "Extended BP": float(cat_df["Ext_BP"].sum()),
            "Extended Actual": float(cat_df["Ext_Actual"].sum()),
            "Extended Unit Price": float(cat_df["Ext_Unit_Price"].sum()),
            "Selisih (BP-Actual)": float(cat_df["Selisih_Budget"].sum()),
            "Selisih (UP-Actual)": float(cat_df["Selisih_UP"].sum()),
            "Overbudget": int(cat_df["Status_Budget_Bersih"].eq("Defisit dari Budget").sum()),
            "Saving": int(cat_df["Klasifikasi"].eq("Saving / Surplus").sum()),
            "Belum Realisasi": int(cat_df["Klasifikasi"].eq("Belum Terealisasi").sum()),
            "On Budget": int(cat_df["Klasifikasi"].eq("On Budget").sum()),
        }
        summary_rows.append(total_row)
        sub_values = [s for s in cat_df["Sub_Kategori"].dropna().astype(str).str.strip().unique().tolist() if s not in {"", "-"}]
        for sub in sub_values:
            sub_df = cat_df[cat_df["Sub_Kategori"].astype(str).str.strip().eq(sub)]
            summary_rows.append(
                {
                    "Kategori": "",
                    "Sub Kategori": sub,
                    "Jenis": "Material+Jasa" if sub_df["Jenis"].nunique() > 1 else _safe_str(sub_df["Jenis"].iloc[0]),
                    "Extended BP": float(sub_df["Ext_BP"].sum()),
                    "Extended Actual": float(sub_df["Ext_Actual"].sum()),
                    "Extended Unit Price": float(sub_df["Ext_Unit_Price"].sum()),
                    "Selisih (BP-Actual)": float(sub_df["Selisih_Budget"].sum()),
                    "Selisih (UP-Actual)": float(sub_df["Selisih_UP"].sum()),
                    "Overbudget": int(sub_df["Status_Budget_Bersih"].eq("Defisit dari Budget").sum()),
                    "Saving": int(sub_df["Klasifikasi"].eq("Saving / Surplus").sum()),
                    "Belum Realisasi": int(sub_df["Klasifikasi"].eq("Belum Terealisasi").sum()),
                    "On Budget": int(sub_df["Klasifikasi"].eq("On Budget").sum()),
                }
            )
    summary_kategori = pd.DataFrame(summary_rows)

    summary_jenis = (
        detail.groupby(["Kategori_Asli", "Jenis"], sort=False)
        .agg(
            **{
                "Extended BP": ("Ext_BP", "sum"),
                "Extended Actual": ("Ext_Actual", "sum"),
                "Extended Unit Price": ("Ext_Unit_Price", "sum"),
                "Selisih (BP-Actual)": ("Selisih_Budget", "sum"),
                "Selisih (UP-Actual)": ("Selisih_UP", "sum"),
            }
        )
        .reset_index()
        .rename(columns={"Kategori_Asli": "Kategori"})
    )
    summary_jenis["Status Budget"] = summary_jenis["Selisih (BP-Actual)"].apply(
        lambda x: "Defisit dari Budget" if x < 0 else "Surplus dari Budget" if x > 0 else "On Budget"
    )

    overbudget = data_cleaned[data_cleaned["Status Budget"] == "Defisit dari Budget"][detail_view_cols].reset_index(drop=True)
    saving = data_cleaned[data_cleaned["Status Realisasi"] == "Saving"][detail_view_cols].reset_index(drop=True)
    belum_realisasi = data_cleaned[data_cleaned["Status Realisasi"] == "Belum Realisasi"][detail_view_cols].reset_index(drop=True)
    on_budget = data_cleaned[data_cleaned["Status Realisasi"] == "On Budget"][detail_view_cols].reset_index(drop=True)

    export_frames = {
        "Data Cleaned": data_cleaned,
        "Summary Kategori": summary_kategori,
        "Summary Jenis": summary_jenis,
        "Overbudget": overbudget,
        "Saving": saving,
        "Belum Realisasi": belum_realisasi,
        "On Budget": on_budget,
    }
    export_money = {
        "Data Cleaned": [
            "Harga Satuan BP",
            "Extended BP",
            "Harga Satuan Actual",
            "Extended Actual",
            "Unit Price",
            "Extended Unit Price",
            "Selisih (BP-Actual)",
            "Selisih (UP-Actual)",
        ],
        "Summary Kategori": [
            "Extended BP",
            "Extended Actual",
            "Extended Unit Price",
            "Selisih (BP-Actual)",
            "Selisih (UP-Actual)",
        ],
        "Summary Jenis": [
            "Extended BP",
            "Extended Actual",
            "Extended Unit Price",
            "Selisih (BP-Actual)",
            "Selisih (UP-Actual)",
        ],
        "Overbudget": [
            "Harga Satuan BP",
            "Extended BP",
            "Harga Satuan Actual",
            "Extended Actual",
            "Unit Price",
            "Extended Unit Price",
            "Selisih (BP-Actual)",
            "Selisih (UP-Actual)",
        ],
        "Saving": [
            "Harga Satuan BP",
            "Extended BP",
            "Harga Satuan Actual",
            "Extended Actual",
            "Unit Price",
            "Extended Unit Price",
            "Selisih (BP-Actual)",
            "Selisih (UP-Actual)",
        ],
        "Belum Realisasi": [
            "Harga Satuan BP",
            "Extended BP",
            "Harga Satuan Actual",
            "Extended Actual",
            "Unit Price",
            "Extended Unit Price",
            "Selisih (BP-Actual)",
            "Selisih (UP-Actual)",
        ],
        "On Budget": [
            "Harga Satuan BP",
            "Extended BP",
            "Harga Satuan Actual",
            "Extended Actual",
            "Unit Price",
            "Extended Unit Price",
            "Selisih (BP-Actual)",
            "Selisih (UP-Actual)",
        ],
    }
    return export_frames, export_money


def build_normalized_costing_frames(file_bytes: bytes, source_name: str = "Project Costing") -> dict[str, Any]:
    df = load_file(file_bytes)
    df = _drop_header_rows(df)
    if df.empty:
        raise ValueError("No costing rows were found after normalization.")

    df["Kategori_Tampil"] = _derive_category_display(df)
    df["Paket_Induk"] = ""
    df["Jumlah_Baris_Paket"] = ""
    df["Is_Scope"] = df["Tipe_Item"].fillna("").astype(str).str.strip().eq("Komponen Sepaket")

    df["Selisih_Budget_Bersih"] = df["Ext_BP"].fillna(0) - df["Ext_Actual"].fillna(0)
    df["Selisih_UP_Bersih"] = df["Ext_Unit_Price"].fillna(0) - df["Ext_Actual"].fillna(0)
    df["Status_Budget_Bersih"] = df["Selisih_Budget_Bersih"].apply(
        lambda x: "Defisit dari Budget" if x < 0 else "Surplus dari Budget" if x > 0 else "On Budget"
    )
    df["Status_UP_Bersih"] = df["Selisih_UP_Bersih"].apply(
        lambda x: "Defisit dari UP" if x < 0 else "Surplus dari UP" if x > 0 else "On UP"
    )

    package_groups = detect_package_groups(df)
    for group in package_groups:
        package_rows = [group.parent_index, *group.component_indices]
        parent_ket = _safe_str(df.at[group.parent_index, "Ket"]).upper() or "STOP"
        if parent_ket == "NAN":
            parent_ket = "STOP"
        parent_budget_status = _safe_str(df.at[group.parent_index, "Status_Budget_Bersih"]) or "On Budget"
        parent_up_status = _safe_str(df.at[group.parent_index, "Status_UP_Bersih"]) or "On UP"

        for row_index in package_rows:
            df.at[row_index, "Paket_Induk"] = group.package_label
            df.at[row_index, "Jumlah_Baris_Paket"] = str(len(package_rows))

        component_mask = df.index.isin(group.component_indices)
        if group.component_indices:
            df.loc[component_mask, "Ket"] = parent_ket
            df.loc[component_mask, "Status_Budget_Bersih"] = parent_budget_status
            df.loc[component_mask, "Status_UP_Bersih"] = parent_up_status
            df.loc[component_mask, "Klasifikasi"] = "Status Paket Mengikuti Induk"

    missing_classification = df["Klasifikasi"].fillna("").astype(str).str.strip().eq("")
    if missing_classification.any():
        df.loc[missing_classification, "Klasifikasi"] = df.loc[missing_classification].apply(_classify_row, axis=1)

    insight_values = df.apply(_build_insight_fields, axis=1, result_type="expand")
    insight_values.columns = ["Insight_Kondisi", "Insight_Interpretasi", "Insight_Tindak_Lanjut"]
    df[["Insight_Kondisi", "Insight_Interpretasi", "Insight_Tindak_Lanjut"]] = insight_values

    dataset_cols = [
        "Project",
        "Tipe_Item",
        "Kategori_Tampil",
        "Kategori",
        "Kategori_Asli",
        "Sub_Kategori",
        "Paket_Induk",
        "Deskripsi",
        "Merk",
        "Referensi",
        "Jenis",
        "Jumlah",
        "Jumlah Actual",
        "Satuan",
        "BP_Unit",
        "Ext_BP",
        "Actual_Unit",
        "Ext_Actual",
        "UP_Unit",
        "Ext_Unit_Price",
        "Selisih_Budget",
        "Selisih_Budget_Bersih",
        "Status_Budget_Bersih",
        "Selisih_UP",
        "Selisih_UP_Bersih",
        "Status_UP_Bersih",
        "Klasifikasi",
        "Utilization_Rate",
        "Margin_Rp",
        "Margin_Pct",
        "Ket",
        "Potential_Source",
        "Potential_Saving_Flag",
        "Action_Note",
        "Jumlah_Baris_Paket",
        "Insight_Kondisi",
        "Insight_Interpretasi",
        "Insight_Tindak_Lanjut",
        "Catatan",
    ]
    dataset_bersih = df[[col for col in dataset_cols if col in df.columns]].copy().rename(
        columns={"Kategori_Tampil": "Kategori_Display", "Kategori": "Kategori_Internal"}
    )

    per_kategori = (
        df.groupby("Kategori_Tampil", dropna=False)
        .agg(
            Total_Budget=("Ext_BP", "sum"),
            Total_Actual=("Ext_Actual", "sum"),
            Total_Harga_Jual=("Ext_Unit_Price", "sum"),
            Surplus_dari_Budget=("Selisih_Budget_Bersih", lambda s: float(s[s > 0].sum())),
            Defisit_dari_Budget=("Selisih_Budget_Bersih", lambda s: float(abs(s[s < 0].sum()))),
            Item_Keuangan=("Is_Scope", lambda s: int((~s).sum())),
            Komponen_Sepaket=("Is_Scope", lambda s: int(s.sum())),
            Total_Baris=("Deskripsi", "count"),
            STOP=("Ket", lambda s: int(s.astype(str).str.upper().eq("STOP").sum())),
        )
        .reset_index()
        .rename(columns={"Kategori_Tampil": "Kategori"})
    )

    per_jenis = (
        df[~df["Is_Scope"]]
        .groupby("Jenis", dropna=False)
        .agg(
            Total_Budget=("Ext_BP", "sum"),
            Total_Actual=("Ext_Actual", "sum"),
            Total_Harga_Jual=("Ext_Unit_Price", "sum"),
            Surplus_dari_Budget=("Selisih_Budget_Bersih", lambda s: float(s[s > 0].sum())),
            Defisit_dari_Budget=("Selisih_Budget_Bersih", lambda s: float(abs(s[s < 0].sum()))),
            Jumlah_Item=("Deskripsi", "count"),
        )
        .reset_index()
    )

    status_budget = (
        dataset_bersih.groupby(["Kategori_Display", "Status_Budget_Bersih", "Ket"], dropna=False)
        .agg(Jumlah_Item=("Deskripsi", "count"))
        .reset_index()
        .sort_values(["Kategori_Display", "Ket", "Status_Budget_Bersih"])
        .rename(columns={"Kategori_Display": "Kategori"})
    )

    insight_rows = []
    active_insights = dataset_bersih[dataset_bersih["Insight_Kondisi"].fillna("").astype(str).ne("")]
    for kondisi, subset in active_insights.groupby("Insight_Kondisi"):
        insight_rows.append(
            {
                "Insight_Kondisi": kondisi,
                "Jumlah_Item": int(len(subset)),
                "Kategori_Terkait": ", ".join(sorted(dict.fromkeys(subset["Kategori_Display"].astype(str).tolist()))),
                "Nilai_Budget_Terkait": float(subset["Ext_BP"].sum()),
                "Nilai_Actual_Terkait": float(subset["Ext_Actual"].sum()),
                "Interpretasi": subset["Insight_Interpretasi"].iloc[0],
                "Tindak_Lanjut": subset["Insight_Tindak_Lanjut"].iloc[0],
            }
        )
    insight_operasional = pd.DataFrame(insight_rows)

    ringkasan = pd.DataFrame(
        [
            {"Metric": "Source File", "Value": source_name, "Display": source_name},
            {"Metric": "Total Budget", "Value": float(df["Ext_BP"].sum()), "Display": format_idr(df["Ext_BP"].sum())},
            {"Metric": "Total Actual", "Value": float(df["Ext_Actual"].sum()), "Display": format_idr(df["Ext_Actual"].sum())},
            {"Metric": "Total Harga Jual", "Value": float(df["Ext_Unit_Price"].sum()), "Display": format_idr(df["Ext_Unit_Price"].sum())},
            {
                "Metric": "Surplus / Defisit Budget",
                "Value": float(df["Selisih_Budget_Bersih"].sum()),
                "Display": format_idr(df["Selisih_Budget_Bersih"].sum()),
            },
            {"Metric": "Jumlah Item Keuangan", "Value": int((~df["Is_Scope"]).sum()), "Display": str(int((~df["Is_Scope"]).sum()))},
            {"Metric": "Jumlah Komponen Sepaket", "Value": int(df["Is_Scope"].sum()), "Display": str(int(df["Is_Scope"].sum()))},
            {"Metric": "Jumlah Kategori", "Value": int(df["Kategori_Tampil"].nunique()), "Display": str(int(df["Kategori_Tampil"].nunique()))},
        ]
    )

    export_frames = None
    export_money_columns = None
    if not package_groups and "Sub_Kategori" in df.columns:
        export_frames, export_money_columns = _build_cleaned_workbook_frames(df)

    payload = {
        "title": f"{Path(source_name).stem} - Normalized Costing",
        "frames": {
            "Ringkasan": ringkasan,
            "Per_Kategori": per_kategori,
            "Per_Jenis": per_jenis,
            "Status_Budget": status_budget,
            "Insight_Operasional": insight_operasional,
            "Dataset_Bersih": dataset_bersih,
        },
        "descriptions": {
            "Ringkasan": "Ringkasan utama hasil normalisasi dari file raw costing.",
            "Per_Kategori": "Ringkasan budget, actual, surplus/defisit, dan jumlah item per kategori asli dataset.",
            "Per_Jenis": "Ringkasan material versus jasa.",
            "Status_Budget": "Rekap status budget dan KET per kategori.",
            "Insight_Operasional": "Insight operasional untuk material actual 0, jasa actual 0, dan unbudgeted cost.",
            "Dataset_Bersih": "Dataset item-level yang sudah dibersihkan dan siap dibaca dashboard.",
        },
        "money_columns": {
            "Ringkasan": ["Value"],
            "Per_Kategori": ["Total_Budget", "Total_Actual", "Total_Harga_Jual", "Surplus_dari_Budget", "Defisit_dari_Budget"],
            "Per_Jenis": ["Total_Budget", "Total_Actual", "Total_Harga_Jual", "Surplus_dari_Budget", "Defisit_dari_Budget"],
            "Status_Budget": [],
            "Insight_Operasional": ["Nilai_Budget_Terkait", "Nilai_Actual_Terkait"],
            "Dataset_Bersih": [
                "Ext_BP",
                "Ext_Actual",
                "Ext_Unit_Price",
                "Selisih_Budget",
                "Selisih_Budget_Bersih",
                "Selisih_UP",
                "Selisih_UP_Bersih",
                "Margin_Rp",
            ],
        },
        "package_groups": [
            {
                "package_label": group.package_label,
                "category": group.category_display,
                "row_count": 1 + len(group.component_indices),
            }
            for group in package_groups
        ],
    }
    if export_frames is not None:
        payload["export_frames"] = export_frames
        payload["export_money_columns"] = export_money_columns
    return payload


def _write_sheet(ws, title: str, description: str, frame: pd.DataFrame, money_columns: list[str]) -> None:
    ws["A1"] = title
    ws["A1"].font = Font(name="Calibri", size=15, bold=True, color="FFFFFF")
    ws["A1"].fill = PatternFill("solid", fgColor="0F4C81")
    ws["A2"] = description
    ws["A2"].font = Font(name="Calibri", size=10, italic=True, color="5B6573")

    headers = list(frame.columns) if not frame.empty else ["Info"]
    start_row = 4
    for col_idx, header in enumerate(headers, start=1):
        cell = ws.cell(row=start_row, column=col_idx, value=header)
        cell.font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1F4E78")
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = THIN_BORDER

    data_rows = frame.to_dict(orient="records") if not frame.empty else [{"Info": "Tidak ada data"}]
    for row_offset, record in enumerate(data_rows, start=1):
        for col_idx, header in enumerate(headers, start=1):
            value = record.get(header)
            cell = ws.cell(row=start_row + row_offset, column=col_idx, value=value)
            cell.font = Font(name="Calibri", size=10, color="1F2937")
            cell.alignment = Alignment(vertical="center", wrap_text=True)
            cell.border = THIN_BORDER
            if header in money_columns and isinstance(value, (int, float)) and not pd.isna(value):
                cell.number_format = '#,##0'

    for column_cells in ws.columns:
        max_length = 0
        column_letter = column_cells[0].column_letter
        for cell in column_cells:
            if cell.value is None:
                continue
            cell_length = len(str(cell.value))
            if cell_length > max_length:
                max_length = cell_length
        ws.column_dimensions[column_letter].width = min(max(max_length + 2, 12), 42)

    ws.freeze_panes = "A5"


def build_normalized_workbook_bytes(file_bytes: bytes, source_name: str = "Project Costing") -> bytes:
    package = build_normalized_costing_frames(file_bytes, source_name)
    workbook = Workbook()
    workbook.remove(workbook.active)

    frames = package.get("export_frames", package["frames"])
    money_columns = package.get("export_money_columns", package["money_columns"])
    descriptions = package.get("descriptions", {})
    export_descriptions = {
        "Data Cleaned": "Data costing yang sudah dinormalisasi dan siap dipakai untuk analisis lanjutan.",
        "Summary Kategori": "Ringkasan per kategori dan sub kategori.",
        "Summary Jenis": "Ringkasan per kategori berdasarkan jenis material atau jasa.",
        "Overbudget": "Detail item yang actual-nya melebihi budget.",
        "Saving": "Detail item yang realisasinya di bawah budget.",
        "Belum Realisasi": "Detail item yang masih memiliki budget namun actual masih 0.",
        "On Budget": "Detail item yang realisasinya tepat sesuai budget.",
    }

    for sheet_name, frame in frames.items():
        ws = workbook.create_sheet(sheet_name)
        _write_sheet(
            ws,
            sheet_name,
            descriptions.get(sheet_name, export_descriptions.get(sheet_name, f"Sheet {sheet_name}")),
            frame,
            money_columns.get(sheet_name, []),
        )

    output = BytesIO()
    workbook.save(output)
    return output.getvalue()


def save_normalized_workbook(input_path: str | Path, output_path: str | Path) -> dict[str, Any]:
    input_path = Path(input_path)
    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)

    file_bytes = input_path.read_bytes()
    payload = build_normalized_costing_frames(file_bytes, input_path.name)
    workbook_bytes = build_normalized_workbook_bytes(file_bytes, input_path.name)
    output_path.write_bytes(workbook_bytes)

    return {
        "output_path": str(output_path),
        "title": payload["title"],
        "package_groups": make_json_safe(payload["package_groups"]),
        "verification": {
            "category_counts": make_json_safe(
                payload["frames"]["Per_Kategori"][["Kategori", "Total_Baris"]].to_dict(orient="records")
            ),
            "dataset_rows": int(len(payload["frames"]["Dataset_Bersih"])),
        },
    }
