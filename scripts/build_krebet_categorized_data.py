import json
import os
import sys
from pathlib import Path

import pandas as pd

ROOT_DIR = Path(__file__).resolve().parents[1]
if str(ROOT_DIR) not in sys.path:
    sys.path.insert(0, str(ROOT_DIR))

from dashboard_backend import load_file, format_idr


DISPLAY_CATEGORY_NAMES = {
    "MVP": "2 Unit Panel MVP 6,6KV",
    "LVP": "2 Unit Panel LVP 65kA, 4Pole",
    "Pekerjaan Jasa": "Pekerjaan Jasa",
    "Others": "Others",
}

HEADER_LABELS = set(DISPLAY_CATEGORY_NAMES.values())


def category_display(series):
    raw = series.fillna("").astype(str).str.strip()
    return raw.replace(DISPLAY_CATEGORY_NAMES)


def drop_headers(df):
    data = df.copy()
    kategori_tampil = category_display(data["Kategori"])
    desc = data["Deskripsi"].fillna("").astype(str).str.strip()
    header_like = (
        (desc.eq(kategori_tampil) | desc.isin(HEADER_LABELS))
        & data["Ext_BP"].fillna(0).eq(0)
        & data["Ext_Actual"].fillna(0).eq(0)
        & data["Ext_Unit_Price"].fillna(0).eq(0)
    )
    return data.loc[~header_like].copy()


def package_meta(df):
    data = df.copy()
    data["Kategori_Tampil"] = category_display(data["Kategori"])
    rows = {}
    for category_name, group in data.groupby("Kategori_Tampil", dropna=False):
        component_mask = group["Tipe_Item"].astype(str).eq("Komponen Sepaket")
        if int(component_mask.sum()) <= 0:
            continue
        parent_mask = group["Tipe_Item"].astype(str).eq("Item Sepaket")
        financial_parent = group[
            parent_mask
            & (
                group["Ext_BP"].fillna(0).gt(0)
                | group["Ext_Actual"].fillna(0).gt(0)
                | group["Ext_Unit_Price"].fillna(0).gt(0)
            )
        ]
        parent_index = financial_parent.index[0] if not financial_parent.empty else group[parent_mask].index[0]
        rows[category_name] = {
            "component_count": int(component_mask.sum()),
            "parent_index": int(parent_index),
        }
    return rows


def classify_row(row):
    if row.get("Is_Scope", False):
        return "Komponen Sepaket"
    bp = float(row.get("Ext_BP", 0) or 0)
    act = float(row.get("Ext_Actual", 0) or 0)
    sel = float(row.get("Selisih_Budget_Bersih", bp - act) or 0)
    if bp == 0 and act > 0:
        return "Overbudget (Unplanned)"
    if bp > 0 and act == 0:
        return "Belum Terealisasi"
    if sel < 0:
        return "Overbudget"
    if sel > 0:
        return "Saving / Surplus"
    return "On Budget"


def build_insight_fields(row):
    if row.get("Is_Scope", False):
        return "", "Komponen ini termasuk dalam paket induk dan tidak dihitung sebagai pembelian terpisah.", "Review bersama item induk paket."

    bp = float(row.get("Ext_BP", 0) or 0)
    act = float(row.get("Ext_Actual", 0) or 0)
    up = float(row.get("Ext_Unit_Price", 0) or 0)
    jenis = str(row.get("Jenis", "")).strip()

    if jenis == "Material" and bp > 0 and act == 0:
        return (
            "Material Actual 0",
            "Kebutuhan material dapat mengindikasikan dipenuhi dari stock existing sehingga tidak menimbulkan biaya pembelian baru.",
            "Konfirmasi ke procurement/warehouse apakah material benar berasal dari stock existing atau actual belum dicatat.",
        )
    if jenis == "Jasa" and bp > 0 and act == 0:
        return (
            "Jasa Actual 0",
            "Nilai actual 0 lebih tepat diinterpretasikan sebagai pekerjaan yang belum terealisasi atau belum ditagihkan.",
            "Konfirmasi progres pekerjaan dan status invoice ke tim proyek atau vendor jasa.",
        )
    if bp == 0 and up == 0 and act > 0:
        return (
            "Unbudgeted Cost",
            "Item dengan budget dan unit price bernilai 0 tetapi memiliki actual cost perlu dikategorikan sebagai unbudgeted cost atau biaya tambahan.",
            "Konfirmasi ke tim proyek/finance apakah biaya ini tambahan sah, salah alokasi, atau perlu revisi budget.",
        )
    return "", "", ""


def build_dataset(raw_path):
    file_bytes = Path(raw_path).read_bytes()
    df = load_file(file_bytes)
    df = drop_headers(df)

    df["Kategori"] = category_display(df["Kategori"])
    df["Kategori_Asli"] = df["Kategori"]
    df["Is_Scope"] = df["Tipe_Item"].astype(str).eq("Komponen Sepaket")

    df["Selisih_Budget_Bersih"] = df["Ext_BP"].fillna(0) - df["Ext_Actual"].fillna(0)
    df["Selisih_UP_Bersih"] = df["Ext_Unit_Price"].fillna(0) - df["Ext_Actual"].fillna(0)
    df["Status_Budget_Bersih"] = df["Selisih_Budget_Bersih"].apply(
        lambda x: "Defisit dari Budget" if x < 0 else "Surplus dari Budget" if x > 0 else "On Budget"
    )
    df["Status_UP_Bersih"] = df["Selisih_UP_Bersih"].apply(
        lambda x: "Defisit dari UP" if x < 0 else "Surplus dari UP" if x > 0 else "On UP"
    )

    meta = package_meta(df)
    for category_name, info in meta.items():
        category_mask = df["Kategori"].astype(str).eq(category_name)
        parent_row = df.loc[info["parent_index"]]
        inherited_ket = str(parent_row.get("Ket", "")).strip().upper() or "STOP"
        if inherited_ket == "NAN":
            inherited_ket = "STOP"
        inherited_budget_status = "Defisit dari Budget" if inherited_ket == "STOP" else str(parent_row.get("Status_Budget_Bersih", "On Budget"))
        df.loc[category_mask, "Ket"] = inherited_ket
        df.loc[category_mask, "Status_Budget_Bersih"] = inherited_budget_status
        df.loc[category_mask & df["Is_Scope"], "Klasifikasi"] = "Status Paket Mengikuti Induk"

    missing_class = df["Klasifikasi"].fillna("").astype(str).str.strip().eq("")
    if missing_class.any():
        df.loc[missing_class, "Klasifikasi"] = df.loc[missing_class].apply(classify_row, axis=1)

    insight_cols = df.apply(build_insight_fields, axis=1, result_type="expand")
    insight_cols.columns = ["Insight_Kondisi", "Insight_Interpretasi", "Insight_Tindak_Lanjut"]
    df[["Insight_Kondisi", "Insight_Interpretasi", "Insight_Tindak_Lanjut"]] = insight_cols

    df["Jumlah_Baris_Paket"] = ""
    for category_name, info in meta.items():
        df.loc[df["Kategori"].eq(category_name), "Jumlah_Baris_Paket"] = str(info["component_count"] + 1)

    dataset_cols = [
        "Tipe_Item",
        "Kategori",
        "Kategori_Asli",
        "Deskripsi",
        "Merk",
        "Jenis",
        "Jumlah",
        "Satuan",
        "Ext_BP",
        "Ext_Actual",
        "Ext_Unit_Price",
        "Selisih_Budget_Bersih",
        "Status_Budget_Bersih",
        "Selisih_UP_Bersih",
        "Status_UP_Bersih",
        "Klasifikasi",
        "Ket",
        "Jumlah_Baris_Paket",
        "Insight_Kondisi",
        "Insight_Interpretasi",
        "Insight_Tindak_Lanjut",
        "Catatan",
    ]
    dataset_bersih = df[[c for c in dataset_cols if c in df.columns]].copy()

    per_kategori = (
        df.groupby("Kategori", dropna=False)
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
        dataset_bersih.groupby(["Kategori", "Status_Budget_Bersih", "Ket"], dropna=False)
        .agg(Jumlah_Item=("Deskripsi", "count"))
        .reset_index()
        .sort_values(["Kategori", "Ket", "Status_Budget_Bersih"])
    )

    insight_rows = []
    for kondisi, subset in dataset_bersih[dataset_bersih["Insight_Kondisi"].fillna("").astype(str).ne("")].groupby("Insight_Kondisi"):
        insight_rows.append(
            {
                "Insight_Kondisi": kondisi,
                "Jumlah_Item": int(len(subset)),
                "Kategori_Terkait": ", ".join(sorted(dict.fromkeys(subset["Kategori"].astype(str).tolist()))),
                "Nilai_Budget_Terkait": float(subset["Ext_BP"].sum()),
                "Nilai_Actual_Terkait": float(subset["Ext_Actual"].sum()),
                "Interpretasi": subset["Insight_Interpretasi"].iloc[0],
                "Tindak_Lanjut": subset["Insight_Tindak_Lanjut"].iloc[0],
            }
        )
    insight_operasional = pd.DataFrame(insight_rows)

    ringkasan_rows = [
        {"Metric": "Total Budget", "Value": float(df["Ext_BP"].sum()), "Display": format_idr(df["Ext_BP"].sum())},
        {"Metric": "Total Actual", "Value": float(df["Ext_Actual"].sum()), "Display": format_idr(df["Ext_Actual"].sum())},
        {"Metric": "Total Harga Jual", "Value": float(df["Ext_Unit_Price"].sum()), "Display": format_idr(df["Ext_Unit_Price"].sum())},
        {"Metric": "Surplus / Defisit Budget", "Value": float(df["Selisih_Budget_Bersih"].sum()), "Display": format_idr(df["Selisih_Budget_Bersih"].sum())},
        {"Metric": "Jumlah Item Keuangan", "Value": int((~df["Is_Scope"]).sum()), "Display": str(int((~df["Is_Scope"]).sum()))},
        {"Metric": "Jumlah Komponen Sepaket", "Value": int(df["Is_Scope"].sum()), "Display": str(int(df["Is_Scope"].sum()))},
        {"Metric": "STOP pada Paket LVP", "Value": int(df[df["Kategori"].eq("2 Unit Panel LVP 65kA, 4Pole")]["Ket"].astype(str).str.upper().eq("STOP").sum()), "Display": str(int(df[df["Kategori"].eq("2 Unit Panel LVP 65kA, 4Pole")]["Ket"].astype(str).str.upper().eq("STOP").sum()))},
    ]
    ringkasan = pd.DataFrame(ringkasan_rows)

    payload = {
        "title": "Costing Krebet Categorized",
        "input_file": str(raw_path),
        "sheets": [
            {
                "name": "Ringkasan",
                "description": "Ringkasan utama hasil olah dari file raw Krebet.",
                "rows": ringkasan.to_dict(orient="records"),
                "money_columns": ["Value"],
            },
            {
                "name": "Per_Kategori",
                "description": "Ringkasan budget, actual, surplus/defisit, dan jumlah item per kategori asli dataset.",
                "rows": per_kategori.to_dict(orient="records"),
                "money_columns": ["Total_Budget", "Total_Actual", "Total_Harga_Jual", "Surplus_dari_Budget", "Defisit_dari_Budget"],
            },
            {
                "name": "Per_Jenis",
                "description": "Ringkasan material vs jasa.",
                "rows": per_jenis.to_dict(orient="records"),
                "money_columns": ["Total_Budget", "Total_Actual", "Total_Harga_Jual", "Surplus_dari_Budget", "Defisit_dari_Budget"],
            },
            {
                "name": "Status_Budget",
                "description": "Rekap status budget dan KET per kategori.",
                "rows": status_budget.to_dict(orient="records"),
                "money_columns": [],
            },
            {
                "name": "Insight_Operasional",
                "description": "Insight operasional untuk stock existing, jasa actual 0, dan unbudgeted cost.",
                "rows": insight_operasional.to_dict(orient="records"),
                "money_columns": ["Nilai_Budget_Terkait", "Nilai_Actual_Terkait"],
            },
            {
                "name": "Dataset_Bersih",
                "description": "Dataset item-level yang sudah dibersihkan dan siap dibaca dashboard.",
                "rows": dataset_bersih.to_dict(orient="records"),
                "money_columns": ["Ext_BP", "Ext_Actual", "Ext_Unit_Price", "Selisih_Budget_Bersih", "Selisih_UP_Bersih"],
            },
        ],
        "verification": {
            "category_counts": per_kategori[["Kategori", "Total_Baris"]].to_dict(orient="records"),
            "lvp_stop_count": int(dataset_bersih[dataset_bersih["Kategori"].eq("2 Unit Panel LVP 65kA, 4Pole")]["Ket"].astype(str).str.upper().eq("STOP").sum()),
        },
    }
    return payload


def main():
    if len(sys.argv) != 3:
        raise SystemExit("Usage: build_krebet_categorized_data.py <input_xlsx> <output_json>")

    input_path = Path(sys.argv[1])
    output_path = Path(sys.argv[2])
    output_path.parent.mkdir(parents=True, exist_ok=True)

    payload = build_dataset(input_path)
    output_path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    print(output_path)


if __name__ == "__main__":
    main()
