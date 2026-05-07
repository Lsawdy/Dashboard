from io import BytesIO
import re

import numpy as np
import pandas as pd


IDR_M = 1_000_000
PRIMARY_COSTING_HEADERS = [
    "Jumlah",
    "Satuan",
    "BP",
    "Extended BP",
    "Jumlah Actual",
    "Actual",
    "Extended Actual",
    "Ket",
    "Selisih",
    "Unit Price",
    "Extended Unit Price",
]


def read_excel_smart(file_bytes, sheet_name=0, header_keywords=None):
    header_keywords = header_keywords or ["Deskripsi", "Extended BP", "Document No", "Ext_BP", *PRIMARY_COSTING_HEADERS]
    raw = pd.read_excel(BytesIO(file_bytes), sheet_name=sheet_name, header=None)
    header_row = None
    for idx in range(min(12, len(raw))):
        values = raw.iloc[idx].fillna("").astype(str).str.strip().tolist()
        if any(keyword in values for keyword in header_keywords):
            header_row = idx
            break

    if header_row is None:
        return pd.read_excel(BytesIO(file_bytes), sheet_name=sheet_name)

    data = raw.iloc[header_row + 1 :].copy()
    columns = raw.iloc[header_row].fillna("").astype(str).str.strip().tolist()
    cleaned_columns = []
    used = {}
    for pos, column in enumerate(columns):
        name = column if column else f"Unnamed_{pos}"
        if name in used:
            used[name] += 1
            name = f"{name}.{used[name]}"
        else:
            used[name] = 0
        cleaned_columns.append(name)
    data.columns = cleaned_columns
    data = data.dropna(how="all").reset_index(drop=True)
    return data


def format_idr(value):
    try:
        value = float(value)
    except Exception:
        return "Rp 0"
    if abs(value) >= 1_000_000_000:
        return f"Rp {value / 1e9:.2f} M"
    if abs(value) >= 1_000_000:
        return f"Rp {value / 1e6:,.1f} jt"
    return f"Rp {value:,.0f}"


def numeric_series(df, column, default=0.0):
    if column in df.columns:
        return pd.to_numeric(df[column], errors="coerce").fillna(default).astype(float)
    return pd.Series(default, index=df.index, dtype=float).astype(float)


def add_forecast_columns(df):
    data = df.copy()
    if data.empty:
        for column in [
            "Forecast_Actual",
            "Forecast_Budget_Gap",
            "Forecast_Margin_Rp",
            "Forecast_Margin_Pct",
            "Forecast_Utilization",
            "Forecast_Additional_Cost",
            "Forecast_Status",
            "Forecast_Confidence",
            "Forecast_Method",
            "Forecast_Risk",
            "Forecast_Risk_Score",
        ]:
            data[column] = []
        return data

    qty = numeric_series(data, "Jumlah")
    qty_actual_raw = pd.to_numeric(data["Jumlah_Actual"], errors="coerce") if "Jumlah_Actual" in data.columns else pd.Series(np.nan, index=data.index)
    bp_unit = numeric_series(data, "BP_Unit")
    actual_unit = numeric_series(data, "Actual_Unit")
    ext_bp = numeric_series(data, "Ext_BP")
    ext_actual = numeric_series(data, "Ext_Actual")
    ext_up = numeric_series(data, "Ext_Unit_Price")
    ket = data.get("Ket", pd.Series("", index=data.index)).fillna("").astype(str).str.strip().str.upper()
    catatan = data.get("Catatan", pd.Series("", index=data.index)).fillna("").astype(str).str.strip()
    status_realisasi = data.get("Status_Realisasi", pd.Series("", index=data.index)).fillna("").astype(str).str.strip()

    inferred_qty_actual = pd.Series(np.nan, index=data.index, dtype=float)
    infer_mask = qty_actual_raw.fillna(0).le(0) & ext_actual.gt(0) & actual_unit.gt(0)
    inferred_qty_actual.loc[infer_mask] = (ext_actual.loc[infer_mask] / actual_unit.loc[infer_mask]).clip(lower=0)
    effective_qty_actual = qty_actual_raw.where(qty_actual_raw.fillna(0) > 0, inferred_qty_actual).fillna(0)
    effective_qty_actual = effective_qty_actual.where(qty.le(0), effective_qty_actual.clip(upper=qty))

    remaining_qty = (qty - effective_qty_actual.clip(lower=0)).clip(lower=0)
    projected_unit_cost = actual_unit.where(actual_unit > 0, bp_unit)
    run_rate_forecast = ext_actual + (remaining_qty * projected_unit_cost)

    untouched_mask = (ext_bp > 0) & (ext_actual <= 0) & ket.ne("STOP")
    partial_mask = (qty > 0) & (effective_qty_actual > 0) & (effective_qty_actual < qty) & (projected_unit_cost > 0) & ket.ne("STOP")
    partial_input_mask = partial_mask & qty_actual_raw.fillna(0).gt(0)
    partial_inferred_mask = partial_mask & ~qty_actual_raw.fillna(0).gt(0)
    complete_mask = (qty > 0) & (effective_qty_actual >= qty) & ext_actual.gt(0)
    stop_mask = ket.eq("STOP")
    unplanned_mask = (ext_bp <= 0) & (ext_actual > 0)
    has_progress_signal = status_realisasi.ne("") & ~status_realisasi.str.contains("belum", case=False, na=False)
    has_po_signal = catatan.ne("") & ~catatan.str.upper().isin(["-", "NAN"])
    committed_baseline_mask = untouched_mask & (has_progress_signal | has_po_signal)
    validation_mask = untouched_mask & ~committed_baseline_mask

    forecast_actual = ext_actual.copy()
    forecast_actual = forecast_actual.where(~committed_baseline_mask, ext_bp)
    forecast_actual = forecast_actual.where(~partial_mask, run_rate_forecast)
    forecast_actual = forecast_actual.clip(lower=ext_actual)

    forecast_budget_gap = ext_bp - forecast_actual
    forecast_margin_rp = ext_up - forecast_actual
    forecast_margin_pct = np.where(ext_up > 0, (forecast_margin_rp / ext_up) * 100, np.nan)
    forecast_utilization = np.where(ext_bp > 0, (forecast_actual / ext_bp) * 100, np.nan)
    forecast_additional_cost = forecast_actual - ext_actual

    forecast_status = np.select(
        [
            validation_mask,
            unplanned_mask,
            (ext_bp > 0) & (forecast_budget_gap < 0),
            (ext_bp > 0) & (forecast_budget_gap > 0),
            ext_bp > 0,
        ],
        [
            "Butuh Validasi",
            "Forecast Unplanned Cost",
            "Forecast Defisit",
            "Forecast Surplus",
            "Forecast On Budget",
        ],
        default="Monitoring",
    )

    forecast_confidence = np.select(
        [validation_mask, partial_input_mask | complete_mask, partial_inferred_mask | committed_baseline_mask | stop_mask | unplanned_mask],
        ["Low", "High", "Medium"],
        default="Medium",
    )

    forecast_method = np.select(
        [stop_mask, partial_input_mask, partial_inferred_mask, committed_baseline_mask, validation_mask, unplanned_mask],
        [
            "STOP / current actual",
            "Run-rate from actual qty",
            "Run-rate from inferred qty",
            "Budget baseline with PO/progress signal",
            "Needs validation before baseline",
            "Current actual only",
        ],
        default="Current actual",
    )

    risk_score = pd.Series(0.0, index=data.index)
    risk_score += np.where(stop_mask, 30, 0)
    risk_score += np.where(unplanned_mask, 30, 0)
    risk_score += np.where(validation_mask, 25, 0)
    risk_score += np.where((ext_bp > 0) & (forecast_budget_gap < 0), 35, 0)
    risk_score += np.where((ext_up > 0) & pd.Series(forecast_margin_pct, index=data.index).fillna(100).lt(15), 15, 0)
    risk_score += np.where(forecast_additional_cost > 0, (forecast_additional_cost / 10_000_000).clip(upper=20), 0)

    forecast_risk = np.select(
        [risk_score >= 60, risk_score >= 30],
        ["High", "Medium"],
        default="Low",
    )

    data["Forecast_Actual"] = forecast_actual
    data["Forecast_Budget_Gap"] = forecast_budget_gap
    data["Forecast_Margin_Rp"] = forecast_margin_rp
    data["Forecast_Margin_Pct"] = forecast_margin_pct
    data["Forecast_Utilization"] = forecast_utilization
    data["Forecast_Additional_Cost"] = forecast_additional_cost
    data["Forecast_Status"] = forecast_status
    data["Forecast_Confidence"] = forecast_confidence
    data["Forecast_Method"] = forecast_method
    data["Forecast_Risk"] = forecast_risk
    data["Forecast_Risk_Score"] = risk_score.round(1)
    return data


def short_label(desc, category="", item_type="", max_len=38):
    text = str(desc).strip()
    category = str(category).strip()
    item_type = str(item_type).strip()
    if category == "LVP" and ("mm" in text or "2100" in text or "1800" in text or item_type == "Item Sepaket"):
        return "Panel LVP (Nilai Paket)"
    if item_type == "Komponen Sepaket":
        return f"Komponen: {text[:25]}"
    return text[:max_len]


def canonicalize_category(category):
    text = str(category or "").strip()
    upper = text.upper()
    if upper.startswith("2 UNIT PANEL MVP"):
        return "MVP"
    if upper.startswith("2 UNIT PANEL LVP"):
        return "LVP"
    if upper == "PEKERJAAN JASA":
        return "Pekerjaan Jasa"
    if upper == "OTHERS":
        return "Others"
    return text or "General"


def pretty_category_name(value):
    text = str(value or "").strip()
    if not text:
        return text
    mapping = {
        "OTHERS": "Others",
        "UNCATEGORIZED": "Uncategorized",
        "SERVICE & ENGINEERING": "Service & Engineering",
        "CHILLER PLANT CONTROL": "Chiller Plant Control",
        "COOLING TOWER CONTROL": "Cooling Tower Control",
        "CABLING SYSTEM": "Cabling System",
        "CENTRAL CONTROL": "Central Control",
        "MAIN CABLE": "Main Cable",
        "CABLE SUPPORT": "Cable Support",
        "HARDWARE": "Hardware",
        "SENSOR": "Sensor",
    }
    upper = text.upper()
    if upper in mapping:
        return mapping[upper]
    return text.title() if upper == text else text


def make_json_safe(value):
    if isinstance(value, dict):
        return {str(k): make_json_safe(v) for k, v in value.items()}
    if isinstance(value, (list, tuple, set)):
        return [make_json_safe(v) for v in value]
    if isinstance(value, np.integer):
        return int(value)
    if isinstance(value, np.floating):
        if pd.isna(value):
            return None
        return float(value)
    if isinstance(value, np.bool_):
        return bool(value)
    if isinstance(value, np.ndarray):
        return [make_json_safe(v) for v in value.tolist()]
    if isinstance(value, (pd.Timestamp,)):
        return value.isoformat()
    try:
        if pd.isna(value):
            return None
    except Exception:
        pass
    return value


def normalize_dataframe(df):
    has_category = "Kategori" in df.columns
    has_jenis = "Jenis" in df.columns
    has_tipe_item = "Tipe_Item" in df.columns

    rename_map = {
        "BP": "BP_Unit",
        "Extended BP": "Ext_BP",
        "Jumlah Actual": "Jumlah_Actual",
        "Actual": "Actual_Unit",
        "Extended Actual": "Ext_Actual",
        "Extended Unit Price": "Ext_Unit_Price",
        "Selisih": "Selisih_Budget",
        "Selisih (BP-Actual)": "Selisih_Budget",
        "Selisih (UP-Actual)": "Selisih_UP",
        "Catatan / PO": "Catatan",
        "Qty Budget": "Jumlah",
        "Qty Actual": "Jumlah_Actual",
        "Harga Satuan BP": "BP_Unit",
        "Harga Satuan Actual": "Actual_Unit",
        "Unit Price": "UP_Unit",
        "Sub Kategori": "Sub_Kategori",
        "Status Realisasi": "Status_Realisasi",
        "Status Budget": "Status_Budget",
    }
    df = df.rename(columns={k: v for k, v in rename_map.items() if k in df.columns})

    if "Ext_UP" in df.columns and "Ext_Unit_Price" not in df.columns:
        df["Ext_Unit_Price"] = df["Ext_UP"]
    if "Utilization_Rate_%" in df.columns and "Utilization_Rate" not in df.columns:
        df["Utilization_Rate"] = df["Utilization_Rate_%"]
    if "Potential_Flag" in df.columns and "Potential_Saving_Flag" not in df.columns:
        df["Potential_Saving_Flag"] = df["Potential_Flag"]
    if "Catatan_PO" in df.columns and "Catatan" not in df.columns:
        df["Catatan"] = df["Catatan_PO"]
    if "Margin_%" in df.columns and "Margin_Pct" not in df.columns:
        df["Margin_Pct"] = df["Margin_%"]
    if "Selisih_Budget_Bersih" in df.columns:
        df["Selisih_Budget"] = pd.to_numeric(df["Selisih_Budget_Bersih"], errors="coerce")
    if "Selisih_UP_Bersih" in df.columns:
        df["Selisih_UP"] = pd.to_numeric(df["Selisih_UP_Bersih"], errors="coerce")

    if has_tipe_item:
        df["Tipe_Item"] = (
            df["Tipe_Item"]
            .astype(str)
            .str.strip()
            .replace(
                {
                    "Item Sepaket — Induk LVP (1 of 10)": "Item Sepaket",
                    "Item Sepaket — Induk LVP": "Item Sepaket",
                    "Item Sepaket â€” Induk LVP (1 of 10)": "Item Sepaket",
                    "Item Sepaket â€” Induk LVP": "Item Sepaket",
                    "Komponen Panel LVP": "Komponen Sepaket",
                }
            )
        )
    else:
        df["Tipe_Item"] = ""

    if "Is_Scope" in df.columns:
        df["Is_Scope"] = df["Is_Scope"].astype(bool)
    elif has_tipe_item:
        df["Is_Scope"] = df["Tipe_Item"].eq("Komponen Sepaket")
    else:
        df["Is_Scope"] = False

    for column in ["Ext_BP", "Ext_Actual", "Ext_Unit_Price", "Selisih_Budget", "Selisih_UP", "Utilization_Rate"]:
        if column not in df.columns:
            df[column] = 0
        df[column] = pd.to_numeric(df[column], errors="coerce")

    for column in ["Ext_BP", "Ext_Actual", "Ext_Unit_Price"]:
        df[column] = df[column].fillna(0)

    if "Deskripsi" not in df.columns:
        df["Deskripsi"] = "Item"
    if "Ket" not in df.columns:
        df["Ket"] = "NAN"
    if "Merk" not in df.columns:
        df["Merk"] = "-"
    if "Catatan" not in df.columns:
        df["Catatan"] = "-"

    if not has_category:
        categories = []
        raw_categories = []
        sub_categories = []
        current_category = "General"
        current_raw_category = "General"
        current_sub_category = "-"
        bp_series = pd.to_numeric(df.get("Ext_BP", 0), errors="coerce").fillna(0)
        act_series = pd.to_numeric(df.get("Ext_Actual", 0), errors="coerce").fillna(0)
        up_series = pd.to_numeric(df.get("Ext_Unit_Price", 0), errors="coerce").fillna(0)
        header_like_series = (
            bp_series.eq(0)
            & act_series.eq(0)
            & up_series.eq(0)
            & df["Deskripsi"].fillna("").astype(str).str.strip().ne("")
        )
        awaiting_subcategory = False
        seen_data_after_main = False

        for idx, desc in enumerate(df["Deskripsi"].fillna("").astype(str).str.strip()):
            upper_desc = desc.upper()
            ket_value = str(df["Ket"].iat[idx]).strip().upper() if "Ket" in df.columns else ""
            special_header = upper_desc.startswith("2 UNIT PANEL") or upper_desc in {"PEKERJAAN JASA", "OTHERS"}
            uppercase_header = desc == upper_desc and ket_value not in {"", "NAN", "<NA>"}
            header_like = (
                bool(desc)
                and bp_series.iat[idx] == 0
                and act_series.iat[idx] == 0
                and up_series.iat[idx] == 0
                and (special_header or uppercase_header)
            )
            if header_like:
                next_header_like = False
                for scan in range(idx + 1, len(df)):
                    scan_desc = str(df["Deskripsi"].iat[scan]).strip()
                    if not scan_desc:
                        continue
                    next_header_like = bool(header_like_series.iat[scan]) and scan_desc == scan_desc.upper()
                    break

                is_main_header = (
                    special_header
                    or current_category == "General"
                    or next_header_like
                    or upper_desc in {"OTHERS", "SERVICE & ENGINEERING"}
                    or (seen_data_after_main and len(upper_desc.split()) > 2)
                )

                if is_main_header:
                    current_raw_category = pretty_category_name(desc)
                    current_category = canonicalize_category(current_raw_category)
                    current_sub_category = "-"
                    awaiting_subcategory = True
                    seen_data_after_main = False
                else:
                    current_sub_category = pretty_category_name(desc)
                    awaiting_subcategory = False
            elif "MVP" in upper_desc and current_category == "General":
                current_raw_category = desc
                current_category = "MVP"
            elif "LVP" in upper_desc and current_category == "General":
                current_raw_category = desc
                current_category = "LVP"
            elif "PEKERJAAN JASA" in upper_desc and current_category == "General":
                current_raw_category = desc
                current_category = "Pekerjaan Jasa"
            elif upper_desc == "OTHERS" and current_category == "General":
                current_raw_category = desc
                current_category = "Others"
            else:
                seen_data_after_main = True
                awaiting_subcategory = False

            row_category = current_raw_category
            row_sub_category = current_sub_category
            if row_sub_category == "Central Control":
                row_category = "Uncategorized"

            categories.append(canonicalize_category(row_category))
            raw_categories.append(row_category)
            sub_categories.append(row_sub_category)
        df["Kategori"] = categories
        if "Kategori_Asli" not in df.columns:
            df["Kategori_Asli"] = raw_categories
        if "Sub_Kategori" not in df.columns:
            df["Sub_Kategori"] = sub_categories

    if not has_jenis:
        df["Jenis"] = np.where(df["Kategori"].isin(["Pekerjaan Jasa", "Others"]), "Jasa", "Material")

    raw_category = df["Kategori"].fillna("General").astype(str).str.strip()
    if "Kategori_Asli" not in df.columns:
        df["Kategori_Asli"] = raw_category
    else:
        df["Kategori_Asli"] = df["Kategori_Asli"].fillna(raw_category).astype(str).str.strip()
    if "Sub_Kategori" in df.columns:
        df["Sub_Kategori"] = df["Sub_Kategori"].fillna("-").astype(str).str.strip().replace({"": "-"})
    df["Kategori"] = raw_category.map(canonicalize_category)
    df["Jenis"] = df["Jenis"].fillna("Material").astype(str).str.strip()
    if "Sub_Kategori" in df.columns:
        df.loc[df["Kategori_Asli"].isin(["Service & Engineering", "Others"]), "Jenis"] = "Jasa"
        df.loc[df["Kategori_Asli"].isin(["Uncategorized", "Chiller Plant Control", "Cooling Tower Control", "Cabling System"]), "Jenis"] = df.loc[
            df["Kategori_Asli"].isin(["Uncategorized", "Chiller Plant Control", "Cooling Tower Control", "Cabling System"]),
            "Jenis",
        ].replace("", "Material")
    df["Ket"] = df["Ket"].fillna("NAN").astype(str).str.strip().str.upper()
    df["Deskripsi"] = df["Deskripsi"].fillna("Item").astype(str).str.strip()
    df["Merk"] = df["Merk"].fillna("-").astype(str).str.strip()
    df["Catatan"] = df["Catatan"].fillna("-").astype(str).str.strip()

    calc_selisih_budget = df["Ext_BP"] - df["Ext_Actual"]
    if "Selisih_Budget" not in df.columns:
        df["Selisih_Budget"] = calc_selisih_budget
    else:
        current_budget_gap = pd.to_numeric(df["Selisih_Budget"], errors="coerce")
        if current_budget_gap.isna().all() or (
            current_budget_gap.fillna(0).abs().sum() == 0 and calc_selisih_budget.fillna(0).abs().sum() > 0
        ):
            df["Selisih_Budget"] = calc_selisih_budget
        else:
            df["Selisih_Budget"] = current_budget_gap.fillna(calc_selisih_budget)

    calc_selisih_up = df["Ext_Unit_Price"] - df["Ext_Actual"]
    if "Selisih_UP" not in df.columns:
        df["Selisih_UP"] = calc_selisih_up
    else:
        current_up_gap = pd.to_numeric(df["Selisih_UP"], errors="coerce")
        if current_up_gap.isna().all() or (
            current_up_gap.fillna(0).abs().sum() == 0 and calc_selisih_up.fillna(0).abs().sum() > 0
        ):
            df["Selisih_UP"] = calc_selisih_up
        else:
            df["Selisih_UP"] = current_up_gap.fillna(calc_selisih_up)

    if "Status_Budget" not in df.columns:
        df["Status_Budget"] = np.where(df["Selisih_Budget"] < 0, "Defisit dari Budget", "Surplus dari Budget")
    if "Status_UP" not in df.columns:
        df["Status_UP"] = np.where(df["Selisih_UP"] < 0, "Defisit dari UP", "Surplus dari UP")

    if "Klasifikasi" not in df.columns:

        def classify(row):
            if row["Is_Scope"]:
                return "Komponen Sepaket"
            bp = row["Ext_BP"]
            act = row["Ext_Actual"]
            if bp == 0 and act == 0:
                return "Tidak Ada Biaya"
            if bp == 0 and act > 0:
                return "Overbudget (Unplanned)"
            if act == 0 and bp > 0:
                return "Belum Terealisasi"
            if row["Selisih_Budget"] < 0:
                return "Overbudget"
            if row["Selisih_Budget"] > 0:
                return "Saving / Surplus"
            return "On Budget"

        df["Klasifikasi"] = df.apply(classify, axis=1)
    else:
        df["Klasifikasi"] = df["Klasifikasi"].fillna("").astype(str).str.strip()

    if "Status_Budget_Bersih" in df.columns:
        budget_status = df["Status_Budget_Bersih"].fillna("").astype(str).str.strip()
        df.loc[(df["Ext_BP"] == 0) & (df["Ext_Actual"] > 0), "Klasifikasi"] = "Overbudget (Unplanned)"
        df.loc[(df["Ext_BP"] > 0) & (df["Ext_Actual"] == 0) & (df["Ket"] != "STOP"), "Klasifikasi"] = "Belum Terealisasi"
        df.loc[budget_status.eq("Defisit dari Budget"), "Klasifikasi"] = "Overbudget"
        df.loc[
            budget_status.eq("Surplus dari Budget") & (df["Ext_BP"] > 0) & (df["Ext_Actual"] > 0),
            "Klasifikasi",
        ] = "Saving / Surplus"

    if not has_tipe_item:
        desc = df["Deskripsi"].fillna("").astype(str).str.strip()
        raw_cat = df["Kategori_Asli"].fillna("").astype(str).str.strip()
        zero_all = (
            df["Ext_BP"].fillna(0).eq(0)
            & df["Ext_Actual"].fillna(0).eq(0)
            & df["Ext_Unit_Price"].fillna(0).eq(0)
        )
        header_like = desc.eq(raw_cat) & zero_all
        ket_blank = df["Ket"].fillna("").astype(str).str.strip().str.upper().isin(["", "NAN", "<NA>"])

        tipe_item = pd.Series(["Item Satuan"] * len(df), index=df.index, dtype="object")
        is_scope = pd.Series([False] * len(df), index=df.index, dtype="bool")

        idx = 0
        while idx < len(df):
            parent_has_value = (
                df["Ext_BP"].iat[idx] > 0
                or df["Ext_Actual"].iat[idx] > 0
                or df["Ext_Unit_Price"].iat[idx] > 0
            )
            if parent_has_value:
                components = []
                scan = idx + 1
                while scan < len(df):
                    if raw_cat.iat[scan] != raw_cat.iat[idx]:
                        break
                    if header_like.iat[scan]:
                        break
                    if not zero_all.iat[scan]:
                        break
                    if not ket_blank.iat[scan]:
                        break
                    components.append(scan)
                    scan += 1

                if components:
                    tipe_item.iat[idx] = "Item Sepaket"
                    for comp_idx in components:
                        tipe_item.iat[comp_idx] = "Komponen Sepaket"
                        is_scope.iat[comp_idx] = True
                    idx = scan
                    continue
            idx += 1

        df["Is_Scope"] = is_scope
        df["Tipe_Item"] = tipe_item

    if "Utilization_Rate" not in df.columns or df["Utilization_Rate"].isna().all():
        df["Utilization_Rate"] = np.where(
            (df["Ext_BP"] > 0) & (~df["Is_Scope"]),
            (df["Ext_Actual"] / df["Ext_BP"] * 100).round(2),
            np.nan,
        )

    df["Margin_Rp"] = df["Ext_Unit_Price"] - df["Ext_Actual"]
    df["Margin_Pct"] = np.where(
        df["Ext_Unit_Price"] > 0,
        (df["Margin_Rp"] / df["Ext_Unit_Price"] * 100).round(2),
        np.nan,
    )

    if "Potential_Source" not in df.columns:

        def build_source(row):
            if row["Is_Scope"]:
                return "Bundle Component (Incl. in Parent)"
            bp = row["Ext_BP"]
            act = row["Ext_Actual"]
            ket = str(row.get("Ket", "")).strip().upper()
            if bp == 0 and act == 0:
                return "No Cost"
            if bp == 0 and act > 0:
                return "Unplanned Cost"
            if bp > 0 and act == 0:
                if ket == "OK":
                    return "Possible Stock / Internal"
                if ket == "STOP":
                    return "Not Executed / Problem"
                return "Need Verification"
            if act < bp:
                return "Realized Under Budget"
            if act == bp:
                return "On Budget"
            return "Over Budget"

        df["Potential_Source"] = df.apply(build_source, axis=1)

    if "Potential_Saving_Flag" not in df.columns:
        flag_map = {
            "Bundle Component (Incl. in Parent)": "Part of Package",
            "Possible Stock / Internal": "Potential Saving Review",
            "Need Verification": "Potential Saving Review",
            "Not Executed / Problem": "Potential Saving Review",
            "Realized Under Budget": "Saving Confirmed",
            "Over Budget": "No Saving",
            "Unplanned Cost": "Additional Cost",
            "No Cost": "Not Applicable",
            "On Budget": "Not Applicable",
        }
        df["Potential_Saving_Flag"] = df["Potential_Source"].map(flag_map).fillna("Not Applicable")

    if "Action_Note" not in df.columns:
        action_map = {
            "Bundle Component (Incl. in Parent)": "Lihat item induk, harga sudah bundled.",
            "Possible Stock / Internal": "Verifikasi stok, procurement, atau pencatatan actual.",
            "Need Verification": "Butuh konfirmasi status realisasi.",
            "Not Executed / Problem": "Cek alasan STOP dan dampak biaya.",
            "Realized Under Budget": "Saving sudah terkonfirmasi dari realisasi.",
            "Over Budget": "Investigasi penyebab overbudget.",
            "On Budget": "Posisi sesuai rencana.",
            "No Cost": "Belum ada aktivitas biaya.",
            "Unplanned Cost": "Review biaya tambahan dan alokasinya.",
        }
        df["Action_Note"] = df["Potential_Source"].map(action_map).fillna("-")

    return df


def load_file(file_bytes):
    workbook = pd.ExcelFile(BytesIO(file_bytes))
    sheet_name = workbook.sheet_names[0]
    if "Dataset_Bersih" in workbook.sheet_names:
        sheet_name = "Dataset_Bersih"
    elif "Cleaned Data" in workbook.sheet_names:
        sheet_name = "Cleaned Data"
    elif "Costing" in workbook.sheet_names:
        sheet_name = "Costing"
    return normalize_dataframe(read_excel_smart(file_bytes, sheet_name=sheet_name))


def load_po_data(file_bytes):
    workbook = pd.ExcelFile(BytesIO(file_bytes))
    po_sheets = [sheet for sheet in workbook.sheet_names if "po" in sheet.lower()]
    if not po_sheets:
        return pd.DataFrame()

    po = read_excel_smart(
        file_bytes,
        sheet_name=po_sheets[0],
        header_keywords=["Document No", "Date", "Supplier", "Total Price"],
    )
    rename_map = {
        "Refererence": "Reference",
        "Delivery ": "Delivery",
        "Date.1": "DO_Date",
        "Unnamed: 0": "Status_Marker",
        "Unnamed_0": "Status_Marker",
    }
    po = po.rename(columns={k: v for k, v in rename_map.items() if k in po.columns})

    required_cols = ["Document No", "Deskripsi", "Total Price"]
    if not all(col in po.columns for col in required_cols):
        return pd.DataFrame()

    po = po[po["Document No"].notna()].copy()
    po["Document No"] = po["Document No"].astype(str).str.strip()
    po["Document Type"] = po.get("Document Type", "PO")
    po["Document Type"] = po["Document Type"].fillna("PO").astype(str).str.strip()
    po["Supplier"] = po.get("Supplier", "-")
    po["Supplier"] = po["Supplier"].fillna("-").astype(str).str.strip()
    po["Payment"] = po.get("Payment", "-")
    po["Payment"] = po["Payment"].fillna("-").astype(str).str.strip()
    po["Project"] = po.get("Project", "-")
    po["Project"] = po["Project"].fillna("-").astype(str).str.strip()

    for col in ["Qty", "Unit Price", "Total Price"]:
        if col in po.columns:
            po[col] = pd.to_numeric(po[col], errors="coerce").fillna(0)
    for col in ["Date", "DO_Date"]:
        if col in po.columns:
            po[col] = pd.to_datetime(po[col], errors="coerce")

    return po.reset_index(drop=True)


def extract_po_numbers(text, known_docs=None):
    note = str(text or "")
    known_docs = known_docs or []
    direct_matches = [doc for doc in known_docs if str(doc) in note]
    if direct_matches:
        return sorted(set(direct_matches))

    expanded_matches = []
    shorthand_groups = re.findall(r"PO-([0-9]{3}(?:/[0-9]{3})+)", note)
    for group in shorthand_groups:
        for code in group.split("/"):
            expanded_matches.extend([doc for doc in known_docs if f"-{code}-" in str(doc)])
    if expanded_matches:
        return sorted(set(expanded_matches))

    pattern = r"(?:PO|SPK)-[A-Z0-9/-]+(?:-[A-Z0-9]+)*"
    return sorted(set(re.findall(pattern, note)))


def build_po_summary(po_df):
    if po_df.empty:
        return pd.DataFrame()
    summary = (
        po_df.groupby("Document No")
        .agg(
            Tipe=("Document Type", "first"),
            Tanggal=("Date", "first"),
            Supplier=("Supplier", "first"),
            Payment=("Payment", "first"),
            Project=("Project", "first"),
            Item=("Deskripsi", "count"),
            Total_PO=("Total Price", "sum"),
        )
        .reset_index()
        .sort_values(["Tanggal", "Document No"], na_position="last")
    )
    return summary


def build_po_bridge(costing_df, po_df):
    if costing_df.empty or po_df.empty or "Catatan" not in costing_df.columns:
        return pd.DataFrame()

    known_docs = po_df["Document No"].dropna().astype(str).str.strip().unique().tolist()
    po_summary = build_po_summary(po_df)
    rows = []
    for _, row in costing_df.iterrows():
        docs = extract_po_numbers(row.get("Catatan", ""), known_docs)
        for doc in docs:
            rows.append(
                {
                    "Document No": doc,
                    "Deskripsi_Costing": row.get("Deskripsi", ""),
                    "Kategori": row.get("Kategori", ""),
                    "Jenis": row.get("Jenis", ""),
                    "Ext_BP": row.get("Ext_BP", 0),
                    "Ext_Actual": row.get("Ext_Actual", 0),
                    "Ext_Unit_Price": row.get("Ext_Unit_Price", 0),
                    "Ket": row.get("Ket", ""),
                    "Found_In_PO_List": doc in known_docs,
                }
            )
    bridge = pd.DataFrame(rows)
    if bridge.empty:
        return bridge
    bridge = bridge.merge(
        po_summary[["Document No", "Tanggal", "Supplier", "Total_PO"]],
        on="Document No",
        how="left",
    )
    return bridge


def build_po_validation(costing_df, po_df):
    if costing_df.empty:
        return {
            "rows_with_po_note": 0,
            "rows_without_po_note": 0,
            "po_references_total": 0,
            "po_references_found": 0,
            "po_references_missing": 0,
            "missing_references": [],
        }

    active_costing = costing_df[
        (costing_df["Ext_Actual"].fillna(0) > 0)
        | (costing_df["Ext_BP"].fillna(0) > 0)
        | (costing_df["Ext_Unit_Price"].fillna(0) > 0)
    ].copy()
    rows_with_po_note = int(active_costing["Catatan"].fillna("").astype(str).str.contains("PO|SPK", case=False, regex=True).sum()) if "Catatan" in active_costing.columns else 0
    rows_without_po_note = int(len(active_costing) - rows_with_po_note)

    if po_df.empty:
        return {
            "rows_with_po_note": rows_with_po_note,
            "rows_without_po_note": rows_without_po_note,
            "po_references_total": 0,
            "po_references_found": 0,
            "po_references_missing": 0,
            "missing_references": [],
        }

    bridge = build_po_bridge(active_costing, po_df)
    if bridge.empty:
        return {
            "rows_with_po_note": rows_with_po_note,
            "rows_without_po_note": rows_without_po_note,
            "po_references_total": 0,
            "po_references_found": 0,
            "po_references_missing": 0,
            "missing_references": [],
        }

    missing = bridge[~bridge["Found_In_PO_List"]]["Document No"].dropna().astype(str).unique().tolist()
    return {
        "rows_with_po_note": rows_with_po_note,
        "rows_without_po_note": rows_without_po_note,
        "po_references_total": int(len(bridge)),
        "po_references_found": int(bridge["Found_In_PO_List"].sum()),
        "po_references_missing": int((~bridge["Found_In_PO_List"]).sum()),
        "missing_references": sorted(missing),
    }


def apply_filters(df_fin, category, classifications, ket):
    data = df_fin.copy()
    if category != "Semua":
        raw_category = (
            data["Kategori_Asli"].fillna("").astype(str).str.strip()
            if "Kategori_Asli" in data.columns
            else pd.Series([""] * len(data), index=data.index)
        )
        data = data[(data["Kategori"] == category) | raw_category.eq(str(category).strip())]
    if classifications:
        data = data[data["Klasifikasi"].isin(classifications)]
    if ket != "Semua":
        data = data[data["Ket"] == ket]
    return data


def style_table(df):
    wanted = [
        "Tipe_Item",
        "Deskripsi",
        "Merk",
        "Kategori",
        "Jenis",
        "Jumlah",
        "Satuan",
        "Ext_BP",
        "Ext_Actual",
        "Ext_Unit_Price",
        "Forecast_Actual",
        "Forecast_Additional_Cost",
        "Forecast_Status",
        "Forecast_Confidence",
        "Selisih_Budget",
        "Forecast_Budget_Gap",
        "Status_Budget",
        "Selisih_UP",
        "Forecast_Margin_Rp",
        "Forecast_Margin_Pct",
        "Status_UP",
        "Klasifikasi",
        "Utilization_Rate",
        "Forecast_Utilization",
        "Forecast_Method",
        "Forecast_Risk",
        "Ket",
        "Potential_Source",
        "Potential_Saving_Flag",
        "Action_Note",
        "Catatan",
    ]
    shown = [c for c in wanted if c in df.columns]
    data = df[shown].copy()

    def highlight(row):
        item_type = row.get("Tipe_Item", "")
        status = row.get("Klasifikasi", "")
        forecast_status = str(row.get("Forecast_Status", "")).strip()
        forecast_risk = str(row.get("Forecast_Risk", "")).strip()
        if item_type == "Komponen Sepaket":
            return ["background:#EDE7F6;color:#4A235A"] * len(row)
        if item_type == "Item Sepaket":
            return ["background:#F5EEF8"] * len(row)
        if forecast_status == "Butuh Validasi":
            return ["background:#FCF3CF"] * len(row)
        if forecast_risk == "High":
            return ["background:#FADBD8"] * len(row)
        if forecast_status == "Forecast Defisit":
            return ["background:#FDEDEC"] * len(row)
        if forecast_status == "Forecast Surplus":
            return ["background:#EAFAF1"] * len(row)
        if status == "Overbudget":
            return ["background:#FADBD8"] * len(row)
        if status == "Saving / Surplus":
            return ["background:#D5F5E3"] * len(row)
        if "Unplanned" in str(status):
            return ["background:#FDEBD0"] * len(row)
        if status == "Belum Terealisasi":
            return ["background:#D6EAF8"] * len(row)
        return [""] * len(row)

    fmt = {
        c: "Rp {:,.0f}"
        for c in [
            "Ext_BP",
            "Ext_Actual",
            "Ext_Unit_Price",
            "Forecast_Actual",
            "Forecast_Additional_Cost",
            "Selisih_Budget",
            "Forecast_Budget_Gap",
            "Selisih_UP",
            "Forecast_Margin_Rp",
        ]
        if c in data.columns
    }
    if "Utilization_Rate" in data.columns:
        fmt["Utilization_Rate"] = "{:.1f}%"
    if "Forecast_Utilization" in data.columns:
        fmt["Forecast_Utilization"] = "{:.1f}%"
    if "Forecast_Margin_Pct" in data.columns:
        fmt["Forecast_Margin_Pct"] = "{:.1f}%"
    return data.style.apply(highlight, axis=1).format(fmt, na_rep="-")


def compute_metrics(df, df_scope):
    forecast_df = add_forecast_columns(df)
    all_df = pd.concat([df.copy(), df_scope.copy()], ignore_index=True, sort=False)
    budget_status = (
        all_df["Status_Budget_Bersih"].fillna("").astype(str).str.strip()
        if "Status_Budget_Bersih" in all_df.columns
        else pd.Series([""] * len(all_df), index=all_df.index)
    )
    selisih_budget_all = pd.to_numeric(all_df.get("Selisih_Budget", all_df["Ext_BP"] - all_df["Ext_Actual"]), errors="coerce").fillna(0)
    selisih_budget_fin = pd.to_numeric(df.get("Selisih_Budget", df["Ext_BP"] - df["Ext_Actual"]), errors="coerce").fillna(0)

    total_bp = df["Ext_BP"].sum()
    total_act = df["Ext_Actual"].sum()
    total_up = df["Ext_Unit_Price"].sum()
    budget_gap = total_bp - total_act
    utilization = (total_act / total_bp * 100) if total_bp > 0 else 0
    margin_value = (df["Ext_Unit_Price"] - df["Ext_Actual"]).sum()
    margin_pct = (margin_value / total_up * 100) if total_up > 0 else 0
    forecast_total_act = forecast_df["Forecast_Actual"].sum()
    forecast_budget_gap = total_bp - forecast_total_act
    forecast_utilization = (forecast_total_act / total_bp * 100) if total_bp > 0 else 0
    forecast_margin_value = total_up - forecast_total_act
    forecast_margin_pct = (forecast_margin_value / total_up * 100) if total_up > 0 else 0
    forecast_additional_cost = forecast_total_act - total_act

    pending_df = df[(df["Ext_BP"] > 0) & (df["Ext_Actual"] == 0) & (df["Ket"] != "STOP")].copy()
    pending_service_df = pending_df[pending_df["Jenis"] == "Jasa"].copy()
    material_zero_df = df[(df["Jenis"] == "Material") & (df["Ext_BP"] > 0) & (df["Ext_Actual"] == 0)].copy()
    stock_review_df = df[df["Potential_Source"] == "Possible Stock / Internal"].copy()
    stop_df = all_df[all_df["Ket"] == "STOP"].copy()
    unplanned_df = all_df[(all_df["Ext_BP"] == 0) & (all_df["Ext_Actual"] > 0)].copy()
    overbudget_mask = ((all_df["Ext_BP"] > 0) & (selisih_budget_all < 0)) | (
        budget_status.eq("Defisit dari Budget") & (all_df["Ext_BP"] > 0)
    )
    overbudget_df = all_df[overbudget_mask].copy()
    saving_mask = ((df["Ext_BP"] > 0) & (df["Ext_Actual"] > 0) & (selisih_budget_fin > 0))
    saving_df = df[saving_mask].copy()
    follow_up_df = df[df["Potential_Saving_Flag"].isin(["No Saving", "Additional Cost", "Potential Saving Review"])].copy()
    forecast_overbudget_df = forecast_df[(forecast_df["Ext_BP"] > 0) & (forecast_df["Forecast_Budget_Gap"] < 0)].copy()
    forecast_margin_risk_df = forecast_df[
        (forecast_df["Ext_Unit_Price"] > 0)
        & (pd.to_numeric(forecast_df["Forecast_Margin_Pct"], errors="coerce").fillna(100) < 15)
    ].copy()
    forecast_high_risk_df = forecast_df[forecast_df["Forecast_Risk"].eq("High")].copy()
    forecast_validation_df = forecast_df[forecast_df["Forecast_Status"].eq("Butuh Validasi")].copy()
    forecast_surplus_df = forecast_df[forecast_df["Forecast_Status"].eq("Forecast Surplus")].copy()
    forecast_deficit_df = forecast_df[forecast_df["Forecast_Status"].eq("Forecast Defisit")].copy()

    return {
        "total_bp": total_bp,
        "total_act": total_act,
        "total_up": total_up,
        "budget_gap": budget_gap,
        "utilization": utilization,
        "margin_value": margin_value,
        "margin_pct": margin_pct,
        "forecast_df": forecast_df,
        "forecast_total_act": forecast_total_act,
        "forecast_budget_gap": forecast_budget_gap,
        "forecast_utilization": forecast_utilization,
        "forecast_margin_value": forecast_margin_value,
        "forecast_margin_pct": forecast_margin_pct,
        "forecast_additional_cost": forecast_additional_cost,
        "pending_df": pending_df,
        "pending_service_df": pending_service_df,
        "material_zero_df": material_zero_df,
        "stock_review_df": stock_review_df,
        "stop_df": stop_df,
        "unplanned_df": unplanned_df,
        "overbudget_df": overbudget_df,
        "saving_df": saving_df,
        "follow_up_df": follow_up_df,
        "forecast_overbudget_df": forecast_overbudget_df,
        "forecast_margin_risk_df": forecast_margin_risk_df,
        "forecast_high_risk_df": forecast_high_risk_df,
        "forecast_validation_df": forecast_validation_df,
        "forecast_surplus_df": forecast_surplus_df,
        "forecast_deficit_df": forecast_deficit_df,
        "lvp_components": df_scope.copy(),
        "counts": {
            "overbudget": int(overbudget_mask.sum()),
            "unplanned": int(((all_df["Ext_BP"] == 0) & (all_df["Ext_Actual"] > 0)).sum()),
            "saving": int(saving_mask.sum()),
            "pending": int(((df["Ext_BP"] > 0) & (df["Ext_Actual"] == 0) & (df["Ket"] != "STOP")).sum()),
            "stop": int((all_df["Ket"] == "STOP").sum()),
            "stock_review": int((df["Potential_Source"] == "Possible Stock / Internal").sum()),
            "forecast_overbudget": int(len(forecast_overbudget_df)),
            "forecast_low_margin": int(len(forecast_margin_risk_df)),
            "forecast_high_risk": int(len(forecast_high_risk_df)),
            "forecast_validation": int(len(forecast_validation_df)),
            "forecast_surplus": int(len(forecast_surplus_df)),
            "forecast_deficit": int(len(forecast_deficit_df)),
        },
    }


def build_budget_variance_explanation(metrics):
    budget = metrics["total_bp"]
    actual = metrics["total_act"]
    variance = metrics["budget_gap"]
    utilization = metrics["utilization"]

    if variance > 0:
        status = "Surplus dari Budget"
        tone = "green"
        formula_text = f"{format_idr(budget)} - {format_idr(actual)} = {format_idr(variance)}"
        finance_meaning = (
            "Actual masih lebih rendah dari budget. Ini bisa menjadi sisa anggaran, "
            "tetapi belum otomatis saving jika masih ada material/jasa yang belum terealisasi."
        )
        management_action = (
            "Pisahkan mana saving yang benar-benar sudah terjadi dan mana budget yang masih parkir "
            "karena procurement, stok, invoice, atau pekerjaan belum selesai."
        )
    elif variance < 0:
        status = "Defisit dari Budget"
        tone = "red"
        formula_text = f"{format_idr(budget)} - {format_idr(actual)} = -{format_idr(abs(variance))}"
        finance_meaning = (
            "Actual sudah melebihi budget. Ini menunjukkan cost overrun dan perlu penjelasan penyebab "
            "sebelum laporan dibawa ke manajemen."
        )
        management_action = (
            "Prioritaskan investigasi item penyebab defisit: overbudget, STOP dengan actual, "
            "unplanned cost, atau perubahan scope yang belum masuk budget."
        )
    else:
        status = "On Budget"
        tone = "blue"
        formula_text = f"{format_idr(budget)} - {format_idr(actual)} = Rp 0"
        finance_meaning = "Actual sama dengan budget. Secara budget posisi seimbang."
        management_action = "Tetap review margin dan item pending karena on budget belum tentu berarti margin sehat."

    return {
        "status": status,
        "tone": tone,
        "budget": budget,
        "actual": actual,
        "variance": variance,
        "utilization": utilization,
        "formula": "Surplus/Defisit Budget = Total Budget - Total Actual",
        "calculation": formula_text,
        "finance_meaning": finance_meaning,
        "management_action": management_action,
    }


def build_forecast_explanation(metrics):
    forecast_actual = metrics["forecast_total_act"]
    forecast_gap = metrics["forecast_budget_gap"]
    forecast_margin = metrics["forecast_margin_value"]
    forecast_margin_pct = metrics["forecast_margin_pct"]

    if forecast_gap < 0:
        status = "Forecast Defisit"
        tone = "red"
        meaning = (
            "Jika pola biaya saat ini berlanjut, total actual akhir diperkirakan melewati budget. "
            "Area ini perlu dipantau sebelum project ditutup."
        )
    elif forecast_gap > 0:
        status = "Forecast Surplus"
        tone = "green"
        meaning = (
            "Dengan asumsi saat ini, total actual akhir masih berada di bawah budget. "
            "Tetap perlu dibedakan antara saving riil dan budget yang belum terealisasi."
        )
    else:
        status = "Forecast On Budget"
        tone = "blue"
        meaning = "Prediksi actual akhir saat ini berada tepat di level budget."

    return {
        "status": status,
        "tone": tone,
        "formula": (
            "Forecast Actual = Extended Actual + ((Jumlah - Jumlah Actual) x Actual), "
            "atau Extended BP untuk item yang belum berjalan"
        ),
        "calculation": f"{format_idr(metrics['total_bp'])} - {format_idr(forecast_actual)} = {format_idr(forecast_gap)}",
        "forecast_actual": forecast_actual,
        "forecast_gap": forecast_gap,
        "forecast_margin": forecast_margin,
        "forecast_margin_pct": forecast_margin_pct,
        "meaning": meaning,
        "validation_count": metrics["counts"]["forecast_validation"],
        "trust_note": (
            "Forecast paling kuat jika Jumlah, Jumlah Actual, Actual, dan Extended Actual terisi konsisten. "
            "Jika item belum punya actual dan belum ada sinyal PO/progres, statusnya Butuh Validasi."
        ),
    }


def build_category_summary(df):
    data = df.copy()
    if data.empty:
        return data

    if "Kategori_Asli" in data.columns:
        raw_category = data["Kategori_Asli"].fillna("").astype(str).str.strip()
        data["Kategori_Tampil"] = raw_category.where(raw_category.ne(""), data["Kategori"])
    else:
        data["Kategori_Tampil"] = data["Kategori"]

    summary = (
        data.groupby(["Kategori", "Kategori_Tampil"])
        .agg(
            Budget=("Ext_BP", "sum"),
            Actual=("Ext_Actual", "sum"),
            Sales=("Ext_Unit_Price", "sum"),
            Items=("Deskripsi", "count"),
        )
        .reset_index()
    )
    if summary.empty:
        return summary
    summary["Budget_Gap"] = summary["Budget"] - summary["Actual"]
    summary["Margin_Value"] = summary["Sales"] - summary["Actual"]
    summary["Utilization"] = np.where(summary["Budget"] > 0, summary["Actual"] / summary["Budget"] * 100, np.nan)
    summary["Margin_Pct"] = np.where(summary["Sales"] > 0, summary["Margin_Value"] / summary["Sales"] * 100, np.nan)
    return summary


def build_type_summary(df):
    summary = (
        df.groupby("Jenis")
        .agg(
            Items=("Deskripsi", "count"),
            Budget=("Ext_BP", "sum"),
            Actual=("Ext_Actual", "sum"),
            Sales=("Ext_Unit_Price", "sum"),
            Budget_Gap=("Selisih_Budget", "sum"),
            UP_Gap=("Selisih_UP", "sum"),
        )
        .reset_index()
    )
    if summary.empty:
        return summary
    summary["Utilization"] = np.where(summary["Budget"] > 0, summary["Actual"] / summary["Budget"] * 100, np.nan)
    summary["Margin_Pct"] = np.where(summary["Sales"] > 0, (summary["Sales"] - summary["Actual"]) / summary["Sales"] * 100, np.nan)
    summary["UP_Status"] = np.where(summary["UP_Gap"] < 0, "Defisit dari UP", np.where(summary["UP_Gap"] > 0, "Surplus dari UP", "On UP"))
    return summary


def build_margin_table(df):
    data = df[df["Ext_Unit_Price"] > 0].copy()
    if data.empty:
        return data
    data["Label"] = data.apply(
        lambda row: short_label(row["Deskripsi"], row.get("Kategori", ""), row.get("Tipe_Item", ""), 45),
        axis=1,
    )
    data["Margin_Color"] = data["Margin_Pct"].apply(
        lambda x: "#E74C3C" if pd.isna(x) or x < 0 else "#27AE60" if x >= 15 else "#E67E22"
    )
    return data.sort_values("Margin_Pct", ascending=True)


def build_lvp_parent(df_all):
    lvp_rows = df_all[(df_all["Kategori"] == "LVP") & (~df_all["Is_Scope"])].copy()
    financial_rows = lvp_rows[
        (lvp_rows["Ext_BP"].fillna(0) > 0)
        | (lvp_rows["Ext_Actual"].fillna(0) > 0)
        | (lvp_rows["Ext_Unit_Price"].fillna(0) > 0)
    ].copy()
    return financial_rows if not financial_rows.empty else lvp_rows


def build_project_insights(df, metrics):
    insights = []

    if metrics["saving_df"]["Selisih_Budget"].sum() > 0:
        insights.append(
            {
                "title": "Saving Terkonfirmasi",
                "tone": "green",
                "value": format_idr(metrics["saving_df"]["Selisih_Budget"].sum()),
                "body": "Ada penghematan nyata yang sudah tercermin di actual. Ini bisa menjadi poin positif saat evaluasi efisiensi pembelian dan eksekusi proyek.",
            }
        )

    if metrics["pending_df"]["Ext_BP"].sum() > 0:
        insights.append(
            {
                "title": "Budget Masih Parkir",
                "tone": "blue",
                "value": format_idr(metrics["pending_df"]["Ext_BP"].sum()),
                "body": "Budget tersedia tetapi actual masih nol. Kondisi ini bisa berarti pekerjaan belum berjalan, procurement belum selesai, atau pencatatan actual belum masuk.",
            }
        )

    if metrics["pending_service_df"]["Ext_Unit_Price"].sum() > 0:
        insights.append(
            {
                "title": "Potensi Pendapatan Tertahan",
                "tone": "teal",
                "value": format_idr(metrics["pending_service_df"]["Ext_Unit_Price"].sum()),
                "body": "Untuk item jasa yang budget-nya ada tetapi actual masih nol, ada kemungkinan invoice vendor belum masuk atau pekerjaan belum dieksekusi. Ini juga berarti nilai kontrak ke klien bisa ikut tertahan.",
            }
        )

    if metrics["stock_review_df"]["Ext_BP"].sum() > 0:
        insights.append(
            {
                "title": "Indikasi Pemakaian Stok / Verifikasi",
                "tone": "yellow",
                "value": format_idr(metrics["stock_review_df"]["Ext_BP"].sum()),
                "body": "Material dengan budget tersedia tetapi actual masih nol bisa mengindikasikan pemakaian stok existing, proses procurement belum jalan, atau actual belum dicatat.",
            }
        )

    if metrics["unplanned_df"]["Ext_Actual"].sum() > 0:
        insights.append(
            {
                "title": "Biaya Tak Direncanakan",
                "tone": "orange",
                "value": format_idr(metrics["unplanned_df"]["Ext_Actual"].sum()),
                "body": "Item dengan BP=0 dan UP=0 tetapi ada actual cost menunjukkan unplanned cost, biaya tambahan, atau biaya miscellaneous yang perlu diverifikasi dan dialokasikan.",
            }
        )

    if metrics["stop_df"]["Ext_Actual"].sum() > 0:
        insights.append(
            {
                "title": "Eksposur STOP",
                "tone": "red",
                "value": format_idr(metrics["stop_df"]["Ext_Actual"].sum()),
                "body": "Biaya sudah keluar pada item yang statusnya STOP. Ini perlu perhatian karena berpotensi menjadi sunk cost atau klaim yang belum ditindaklanjuti.",
            }
        )

    category_summary = build_category_summary(df)
    if not category_summary.empty:
        top_budget = category_summary.sort_values("Budget", ascending=False).iloc[0]
        insights.append(
            {
                "title": "Kategori Terbesar",
                "tone": "blue",
                "value": top_budget["Kategori_Tampil"],
                "body": f"Kategori ini menyerap budget terbesar yaitu {format_idr(top_budget['Budget'])}. Fokus review biasanya dimulai dari area dengan nilai terbesar karena dampaknya paling material ke proyek.",
            }
        )

    return insights[:6]


def build_dataset_specific_insights(file_name, df, metrics):
    category_summary = build_category_summary(df)
    notes = []

    def add_note(title, value, body, tone):
        notes.append({"title": title, "value": value, "body": body, "tone": tone})

    if not category_summary.empty:
        largest = category_summary.sort_values("Budget", ascending=False).iloc[0]
        add_note(
            "Kategori Dominan Proyek",
            largest["Kategori_Tampil"],
            (
                f"Kategori dengan budget terbesar adalah {largest['Kategori_Tampil']} sebesar {format_idr(largest['Budget'])}. "
                "Area ini biasanya menjadi sumber pengaruh terbesar terhadap hasil proyek."
            ),
            "blue",
        )

        top_risk = category_summary.sort_values("Budget_Gap", ascending=True).iloc[0]
        if float(top_risk["Budget_Gap"]) < 0:
            add_note(
                "Kategori Paling Berisiko",
                top_risk["Kategori_Tampil"],
                (
                    f"Kategori ini saat ini defisit terhadap budget sebesar {format_idr(abs(top_risk['Budget_Gap']))}. "
                    "Area ini layak jadi fokus review biaya berikutnya."
                ),
                "red",
            )

    if metrics["pending_df"]["Ext_BP"].sum() > 0:
        add_note(
            "Budget Belum Bergerak",
            format_idr(metrics["pending_df"]["Ext_BP"].sum()),
            (
                "Masih ada budget yang belum berubah menjadi actual. "
                "Ini perlu dibedakan apakah karena stok existing, invoice belum masuk, atau pekerjaan belum berjalan."
            ),
            "yellow",
        )

    if metrics["stop_df"]["Ext_Actual"].sum() > 0:
        add_note(
            "Eksposur STOP",
            format_idr(metrics["stop_df"]["Ext_Actual"].sum()),
            (
                "Ada biaya yang sudah keluar pada item STOP. "
                "Ini perlu diprioritaskan karena bisa menjadi biaya hangus atau membutuhkan tindak lanjut tambahan."
            ),
            "red",
        )

    return notes[:3]


def build_action_recommendations():
    return [
        {
            "title": "Material actual = 0",
            "action": "Konfirmasi ke gudang dan procurement",
            "detail": "Pastikan apakah material dipenuhi dari stok existing, masih menunggu PO, atau actual belum dicatat ke sistem.",
            "tone": "yellow",
        },
        {
            "title": "Jasa actual = 0",
            "action": "Verifikasi progress dan invoice vendor",
            "detail": "Cek apakah pekerjaan belum dilaksanakan, masih ditunda, atau invoice vendor belum masuk sehingga actual belum muncul.",
            "tone": "blue",
        },
        {
            "title": "BP = 0 dan actual > 0",
            "action": "Review unplanned cost",
            "detail": "Tentukan apakah biaya ini bisa dibebankan ke klien, direklasifikasi, atau dicatat sebagai indirect project cost.",
            "tone": "orange",
        },
        {
            "title": "Status STOP",
            "action": "Review risiko biaya hangus",
            "detail": "Periksa pembayaran yang sudah keluar, potensi klaim balik, dan perlakuan akuntansi atas item yang berhenti.",
            "tone": "red",
        },
    ]


def build_executive_recommendations(df, metrics, top_category="-"):
    recommendations = []
    stop_value = float(metrics["stop_df"]["Ext_Actual"].sum())
    unplanned_value = float(metrics["unplanned_df"]["Ext_Actual"].sum())
    overbudget_value = abs(float(metrics["overbudget_df"]["Selisih_Budget"].sum()))
    pending_service_value = float(metrics["pending_service_df"]["Ext_Unit_Price"].sum())
    stock_review_value = float(metrics["stock_review_df"]["Ext_BP"].sum())

    if stop_value > 0 and unplanned_value > 0:
        recommendations.append(
            f"- Ambil keputusan biaya atas dua sumber kebocoran utama: actual STOP sebesar {format_idr(stop_value)} dan unplanned cost sebesar {format_idr(unplanned_value)}. Arah keputusannya harus jelas: recover ke vendor/klien, realokasi ke scope lain, atau akui sebagai beban proyek."
        )
    elif stop_value > 0:
        recommendations.append(
            f"- Putuskan perlakuan atas actual STOP sebesar {format_idr(stop_value)}. Fokusnya bukan lagi identifikasi, tetapi menentukan mana yang masih bisa dipulihkan dan mana yang harus langsung diakui sebagai beban proyek."
        )
    elif unplanned_value > 0:
        recommendations.append(
            f"- Putuskan perlakuan atas unplanned cost sebesar {format_idr(unplanned_value)}. Manajemen perlu menetapkan apakah biaya ini bisa ditagihkan, direalokasi, atau harus diterima sebagai tambahan cost internal."
        )

    if overbudget_value > 0:
        recommendations.append(
            f"- Tetapkan review khusus untuk item overbudget dengan total tekanan biaya {format_idr(overbudget_value)}. Fokus keputusan di sini adalah penyebab deviasi, peluang koreksi, dan apakah diperlukan penyesuaian scope atau pengendalian biaya tambahan."
        )

    if pending_service_value > 0 and stock_review_value > 0:
        recommendations.append(
            f"- Dorong konversi nilai yang masih tertahan menjadi hasil yang lebih pasti: jasa tertahan sebesar {format_idr(pending_service_value)} harus punya target penagihan, sementara budget material yang belum bergerak sebesar {format_idr(stock_review_value)} perlu dipastikan apakah benar stok existing, PO tertunda, atau actual belum dibukukan. Mulai dari kategori {top_category} karena dampaknya paling material."
        )
    elif pending_service_value > 0:
        recommendations.append(
            f"- Dorong percepatan pengakuan revenue jasa sebesar {format_idr(pending_service_value)}. Yang dibutuhkan manajemen di sini adalah target waktu penagihan dan kepastian kelengkapan dokumen, bukan sekadar update progres."
        )
    elif stock_review_value > 0:
        recommendations.append(
            f"- Validasi budget material yang belum bergerak sebesar {format_idr(stock_review_value)}, terutama pada kategori {top_category}. Tujuannya memastikan apakah budget ini masih relevan, tertahan di procurement, atau belum tercermin di actual."
        )

    if not recommendations:
        recommendations.append(
            "- Jaga disiplin data actual dan dokumen pendukung agar keputusan mingguan berbasis angka yang benar-benar siap dipakai untuk pengendalian proyek."
        )

    return recommendations[:4]


def build_management_decision_summary(file_name, df, metrics, quality_score=None):
    quality_score = 100 if quality_score is None else quality_score
    variance_info = build_budget_variance_explanation(metrics)
    total_actual = metrics["total_act"]
    unplanned_value = metrics["unplanned_df"]["Ext_Actual"].sum()
    stop_value = metrics["stop_df"]["Ext_Actual"].sum()
    pending_budget = metrics["pending_df"]["Ext_BP"].sum()
    pending_service_sales = metrics["pending_service_df"]["Ext_Unit_Price"].sum()
    material_zero_budget = metrics["material_zero_df"]["Ext_BP"].sum()

    health_score = 100
    if metrics["budget_gap"] < 0:
        health_score -= 20
    if metrics["margin_pct"] < 15:
        health_score -= 15
    if unplanned_value > 0:
        health_score -= 12
    if stop_value > 0:
        health_score -= 18
    if pending_budget > 0:
        health_score -= 8
    if quality_score < 80:
        health_score -= 10
    health_score = max(int(health_score), 0)

    if health_score >= 80:
        status = "Healthy"
        tone = "green"
        status_note = "Proyek relatif aman, tetapi tetap memerlukan pemantauan pada item pending dan dokumen pendukung."
    elif health_score >= 55:
        status = "Watchlist"
        tone = "yellow"
        status_note = "Proyek masih terkendali, namun terdapat beberapa area yang memerlukan tindak lanjut aktif."
    else:
        status = "Critical"
        tone = "red"
        status_note = "Proyek membutuhkan perhatian manajemen karena risiko biaya, STOP, atau biaya tak direncanakan cukup tinggi."

    decisions = [
        {
            "area": "Pengendalian Biaya",
            "decision": "Review status surplus/defisit budget dan item penyebabnya",
            "impact": f"{variance_info['status']} sebesar {format_idr(abs(metrics['budget_gap']))}. Eksposur STOP {format_idr(stop_value)} dan biaya tak direncanakan {format_idr(unplanned_value)}.",
            "owner": "Project Manager + Finance + Project Control",
            "urgency": "Tinggi" if stop_value > 0 or metrics["budget_gap"] < 0 else "Sedang",
            "tone": "red" if stop_value > 0 or metrics["budget_gap"] < 0 else "yellow",
        },
        {
            "area": "Arus Kas dan Pendapatan",
            "decision": "Verifikasi jasa yang actual-nya masih 0 dan potensi invoice tertahan",
            "impact": f"Potensi nilai kontrak jasa tertahan {format_idr(pending_service_sales)}.",
            "owner": "Project Control + Vendor Admin + Accounting",
            "urgency": "Sedang" if pending_service_sales > 0 else "Rendah",
            "tone": "teal" if pending_service_sales > 0 else "green",
        },
        {
            "area": "Procurement dan Gudang",
            "decision": "Cek material budget ada tetapi actual masih 0",
            "impact": f"Material perlu verifikasi sebesar {format_idr(material_zero_budget)}.",
            "owner": "Procurement + Warehouse",
            "urgency": "Sedang" if material_zero_budget > 0 else "Rendah",
            "tone": "yellow" if material_zero_budget > 0 else "green",
        },
        {
            "area": "Kualitas Data Akuntansi",
            "decision": "Lengkapi tanggal invoice, payment date, received date, dan status dokumen",
            "impact": "Tanpa kolom ini, aging invoice/payment belum bisa dihitung secara akurat.",
            "owner": "Accounting + Finance Admin",
            "urgency": "Sedang" if quality_score < 90 else "Rendah",
            "tone": "orange" if quality_score < 90 else "blue",
        },
    ]

    business_impact = [
        {
            "label": "Biaya internal / unplanned",
            "value": format_idr(unplanned_value),
            "explanation": "Biaya ini perlu diputuskan apakah bisa ditagihkan ke klien, direklasifikasi, atau menjadi indirect project cost.",
            "tone": "orange",
        },
        {
            "label": "Risiko biaya STOP",
            "value": format_idr(stop_value),
            "explanation": "Nilai actual pada item STOP perlu dicek apakah masih dapat diklaim, dinegosiasikan, atau menjadi sunk cost.",
            "tone": "red",
        },
        {
            "label": "Budget belum terealisasi",
            "value": format_idr(pending_budget),
            "explanation": "Budget masih parkir. Perlu dipisahkan apakah karena stok, procurement belum jalan, pekerjaan tertunda, atau actual belum dicatat.",
            "tone": "blue",
        },
        {
            "label": "Potensi revenue tertahan",
            "value": format_idr(pending_service_sales),
            "explanation": "Item jasa dengan UP tetapi actual masih 0 perlu dicek progres dan status invoice/vendor.",
            "tone": "teal",
        },
    ]

    return {
        "project_name": file_name,
        "health_score": health_score,
        "status": status,
        "tone": tone,
        "status_note": status_note,
        "decisions": decisions,
        "business_impact": business_impact,
        "budget_variance": variance_info,
        "quality_score": quality_score,
        "actual_share_unplanned_pct": (unplanned_value / total_actual * 100) if total_actual > 0 else 0,
        "actual_share_stop_pct": (stop_value / total_actual * 100) if total_actual > 0 else 0,
    }


def build_data_quality_checks(df_all):
    checks = []
    total_rows = len(df_all)
    missing_desc = int(df_all["Deskripsi"].fillna("").astype(str).str.strip().eq("").sum()) if "Deskripsi" in df_all.columns else total_rows
    missing_category = int(df_all["Kategori"].fillna("").astype(str).str.strip().eq("").sum()) if "Kategori" in df_all.columns else total_rows
    missing_jenis = int(df_all["Jenis"].fillna("").astype(str).str.strip().eq("").sum()) if "Jenis" in df_all.columns else total_rows
    negative_actual = int((df_all.get("Ext_Actual", pd.Series(dtype=float)).fillna(0) < 0).sum())
    negative_budget = int((df_all.get("Ext_BP", pd.Series(dtype=float)).fillna(0) < 0).sum())
    no_sales_with_actual = int(((df_all.get("Ext_Unit_Price", pd.Series(dtype=float)).fillna(0) == 0) & (df_all.get("Ext_Actual", pd.Series(dtype=float)).fillna(0) > 0)).sum())
    actual_gt_sales = int(((df_all.get("Ext_Unit_Price", pd.Series(dtype=float)).fillna(0) > 0) & (df_all.get("Ext_Actual", pd.Series(dtype=float)).fillna(0) > df_all.get("Ext_Unit_Price", pd.Series(dtype=float)).fillna(0))).sum())
    low_margin = int(((df_all.get("Ext_Unit_Price", pd.Series(dtype=float)).fillna(0) > 0) & (df_all.get("Margin_Pct", pd.Series(dtype=float)).fillna(100) < 15)).sum())
    po_note_empty = 0
    if "Catatan" in df_all.columns:
        active_rows = (df_all.get("Ext_Actual", pd.Series(dtype=float)).fillna(0) > 0) | (df_all.get("Ext_BP", pd.Series(dtype=float)).fillna(0) > 0)
        po_note_empty = int((active_rows & df_all["Catatan"].fillna("").astype(str).str.strip().isin(["", "-", "nan", "NaN"])).sum())
    duplicates = int(df_all.duplicated(subset=[c for c in ["Deskripsi", "Kategori", "Merk", "Jumlah"] if c in df_all.columns]).sum())

    checks.append(
        {
            "label": "Deskripsi kosong",
            "value": missing_desc,
            "status": "ok" if missing_desc == 0 else "warn",
            "detail": "Deskripsi item harus lengkap agar tim finance dan project control mudah melakukan follow-up.",
        }
    )
    checks.append(
        {
            "label": "Kategori kosong",
            "value": missing_category,
            "status": "ok" if missing_category == 0 else "warn",
            "detail": "Kategori penting untuk analisis per kelompok biaya dan pengambilan keputusan.",
        }
    )
    checks.append(
        {
            "label": "Jenis kosong",
            "value": missing_jenis,
            "status": "ok" if missing_jenis == 0 else "warn",
            "detail": "Jenis membedakan material dan jasa agar analisis lebih tepat.",
        }
    )
    checks.append(
        {
            "label": "Nilai actual negatif",
            "value": negative_actual,
            "status": "ok" if negative_actual == 0 else "err",
            "detail": "Perlu review apakah ada pembalikan jurnal atau kesalahan input.",
        }
    )
    checks.append(
        {
            "label": "Nilai budget negatif",
            "value": negative_budget,
            "status": "ok" if negative_budget == 0 else "err",
            "detail": "Budget negatif biasanya menandakan masalah input atau mapping data.",
        }
    )
    checks.append(
        {
            "label": "Actual ada, UP nol",
            "value": no_sales_with_actual,
            "status": "ok" if no_sales_with_actual == 0 else "warn",
            "detail": "Kondisi ini biasanya mengarah ke unplanned cost atau biaya yang belum teralokasi ke penjualan.",
        }
    )
    checks.append(
        {
            "label": "Actual lebih besar dari UP",
            "value": actual_gt_sales,
            "status": "ok" if actual_gt_sales == 0 else "err",
            "detail": "Jika actual lebih besar dari harga jual, item tersebut berpotensi rugi dan perlu review manajemen.",
        }
    )
    checks.append(
        {
            "label": "Margin di bawah 15%",
            "value": low_margin,
            "status": "ok" if low_margin == 0 else "warn",
            "detail": "Margin tipis perlu dipantau karena tambahan biaya kecil saja bisa membuat item rugi.",
        }
    )
    checks.append(
        {
            "label": "Catatan PO kosong",
            "value": po_note_empty,
            "status": "ok" if po_note_empty == 0 else "warn",
            "detail": "Item aktif tanpa catatan PO lebih sulit ditelusuri oleh finance/accounting.",
        }
    )
    checks.append(
        {
            "label": "Baris potensial duplikat",
            "value": duplicates,
            "status": "ok" if duplicates == 0 else "warn",
            "detail": "Duplikasi berpotensi membuat total budget, actual, atau margin menjadi bias.",
        }
    )
    score = 100
    for check in checks:
        if check["status"] == "warn":
            score -= 8
        elif check["status"] == "err":
            score -= 15
    score = max(score, 0)
    return checks, score


def build_priority_table(df):
    if df.empty:
        return df.copy()

    data = df.copy()
    data["Priority_Score"] = 0.0
    data["Priority_Reason"] = ""
    data["Recommended_Owner"] = "Finance / Project Control"

    budget_status = (
        data["Status_Budget_Bersih"].fillna("").astype(str).str.strip()
        if "Status_Budget_Bersih" in data.columns
        else pd.Series([""] * len(data), index=data.index)
    )
    over_mask = data["Potential_Source"].eq("Over Budget") | (
        budget_status.eq("Defisit dari Budget") & (data["Ext_BP"] > 0)
    )
    stop_mask = data["Ket"].eq("STOP")
    unplanned_mask = (data["Ext_BP"] == 0) & (data["Ext_Actual"] > 0)
    service_pending_mask = (data["Jenis"] == "Jasa") & (data["Ext_BP"] > 0) & (data["Ext_Actual"] == 0) & (data["Ket"] != "STOP")
    material_zero_mask = (data["Jenis"] == "Material") & (data["Ext_BP"] > 0) & (data["Ext_Actual"] == 0)
    low_margin_mask = data["Margin_Pct"].fillna(0) < 15

    data.loc[over_mask, "Priority_Score"] += 40
    data.loc[stop_mask, "Priority_Score"] += 45
    data.loc[unplanned_mask, "Priority_Score"] += 35
    data.loc[service_pending_mask, "Priority_Score"] += 20
    data.loc[material_zero_mask, "Priority_Score"] += 15
    data.loc[low_margin_mask & (data["Ext_Unit_Price"] > 0), "Priority_Score"] += 10

    data.loc[data["Ext_Actual"] > 0, "Priority_Score"] += (data["Ext_Actual"] / 10_000_000).clip(upper=15)

    def build_reason(row):
        reasons = []
        if row["Ket"] == "STOP" and row["Ext_Actual"] > 0:
            reasons.append("biaya sudah keluar tetapi pekerjaan STOP")
        if row["Potential_Source"] == "Over Budget" or str(row.get("Status_Budget_Bersih", "")).strip() == "Defisit dari Budget":
            reasons.append("actual melebihi budget")
        if row["Ext_BP"] == 0 and row["Ext_Actual"] > 0:
            reasons.append("ada biaya tak direncanakan")
        if row["Jenis"] == "Jasa" and row["Ext_BP"] > 0 and row["Ext_Actual"] == 0 and row["Ket"] != "STOP":
            reasons.append("jasa belum terealisasi / invoice belum masuk")
        if row["Jenis"] == "Material" and row["Ext_BP"] > 0 and row["Ext_Actual"] == 0:
            reasons.append("material belum direalisasi / cek stok / procurement")
        if row["Ext_Unit_Price"] > 0 and pd.notna(row["Margin_Pct"]) and row["Margin_Pct"] < 15:
            reasons.append("margin tipis")
        return "; ".join(reasons) if reasons else "monitoring rutin"

    def build_owner(row):
        if row["Ket"] == "STOP":
            return "Project Manager + Finance"
        if row["Potential_Source"] == "Over Budget" or str(row.get("Status_Budget_Bersih", "")).strip() == "Defisit dari Budget":
            return "Project Control + Procurement"
        if row["Ext_BP"] == 0 and row["Ext_Actual"] > 0:
            return "Finance + Project Control"
        if row["Jenis"] == "Jasa" and row["Ext_BP"] > 0 and row["Ext_Actual"] == 0:
            return "Project Control + Vendor Admin"
        if row["Jenis"] == "Material" and row["Ext_BP"] > 0 and row["Ext_Actual"] == 0:
            return "Procurement + Warehouse"
        return "Finance / Project Control"

    data["Priority_Reason"] = data.apply(build_reason, axis=1)
    data["Recommended_Owner"] = data.apply(build_owner, axis=1)
    data["Priority_Level"] = np.select(
        [data["Priority_Score"] >= 60, data["Priority_Score"] >= 35],
        ["High", "Medium"],
        default="Low",
    )
    return data.sort_values(["Priority_Score", "Ext_Actual"], ascending=[False, False])


def build_management_followup_table(df):
    priority_df = build_priority_table(df)
    if priority_df.empty:
        return pd.DataFrame()

    rows = []
    for _, row in priority_df.head(6).iterrows():
        category = str(row.get("Kategori_Asli", row.get("Kategori", ""))).strip()
        item = str(row.get("Deskripsi", "Item")).strip()
        item_label = f"{category} | {item}" if category else item
        issue = "Monitoring rutin"
        impact_value = 0.0
        decision_needed = "Lanjutkan monitoring mingguan."
        deadline = "Minggu ini"

        if row.get("Ket") == "STOP" and float(row.get("Ext_Actual", 0) or 0) > 0:
            issue = f"STOP dengan actual | {item_label}"
            impact_value = float(row.get("Ext_Actual", 0) or 0)
            decision_needed = "Tentukan apakah biaya masih bisa direcover, dinegosiasikan, atau harus diakui sebagai beban proyek."
            deadline = "24 jam"
        elif float(row.get("Ext_BP", 0) or 0) == 0 and float(row.get("Ext_Actual", 0) or 0) > 0:
            issue = f"Unplanned cost | {item_label}"
            impact_value = float(row.get("Ext_Actual", 0) or 0)
            decision_needed = "Tentukan apakah biaya bisa ditagihkan ke klien, direalokasi, atau diterima sebagai tambahan cost internal."
            deadline = "24 jam"
        elif row.get("Jenis") == "Jasa" and float(row.get("Ext_BP", 0) or 0) > 0 and float(row.get("Ext_Actual", 0) or 0) == 0 and row.get("Ket") != "STOP":
            issue = f"Revenue jasa tertahan | {item_label}"
            impact_value = float(row.get("Ext_Unit_Price", 0) or 0)
            decision_needed = "Tentukan target progres, kelengkapan invoice, dan tanggal pengakuan revenue."
            deadline = "Minggu ini"
        elif row.get("Jenis") == "Material" and float(row.get("Ext_BP", 0) or 0) > 0 and float(row.get("Ext_Actual", 0) or 0) == 0:
            issue = f"Budget material belum bergerak | {item_label}"
            impact_value = float(row.get("Ext_BP", 0) or 0)
            decision_needed = "Pastikan apakah budget tertahan di stok, procurement, atau actual belum tercatat."
            deadline = "Minggu ini"
        elif row.get("Potential_Source") == "Over Budget" or str(row.get("Status_Budget_Bersih", "")).strip() == "Defisit dari Budget":
            issue = f"Defisit budget | {item_label}"
            impact_value = abs(float(row.get("Selisih_Budget", 0) or 0))
            decision_needed = "Validasi penyebab defisit dan tetapkan aksi koreksi biaya atau penyesuaian scope."
            deadline = "Minggu ini"
        elif float(row.get("Ext_Unit_Price", 0) or 0) > 0 and pd.notna(row.get("Margin_Pct")) and float(row.get("Margin_Pct", 0) or 0) < 15:
            issue = f"Margin tipis | {item_label}"
            impact_value = float(row.get("Ext_Unit_Price", 0) or 0)
            decision_needed = "Tentukan apakah item ini masih layak dilanjutkan dengan struktur biaya saat ini."
            deadline = "Minggu ini"

        rows.append(
            {
                "Isu": issue,
                "Nilai Dampak": impact_value,
                "Penanggung Jawab": row.get("Recommended_Owner", "Finance / Project Control"),
                "Keputusan yang Dibutuhkan": decision_needed,
                "Batas Waktu": deadline,
                "Priority_Score": float(row.get("Priority_Score", 0) or 0),
            }
        )

    followup_df = pd.DataFrame(rows)
    if followup_df.empty:
        return followup_df
    return followup_df.sort_values(["Priority_Score", "Nilai Dampak"], ascending=[False, False]).drop(columns=["Priority_Score"])


def build_executive_summary(file_name, df, metrics):
    category_summary = build_category_summary(df)
    variance_info = build_budget_variance_explanation(metrics)
    top_category = "-"
    top_risk_category = "-"
    top_risk_gap = 0.0
    if not category_summary.empty:
        top_category_row = category_summary.sort_values("Budget", ascending=False).iloc[0]
        top_category = top_category_row["Kategori_Tampil"]
        top_risk_row = category_summary.sort_values("Budget_Gap", ascending=True).iloc[0]
        top_risk_category = top_risk_row["Kategori_Tampil"]
        top_risk_gap = float(top_risk_row["Budget_Gap"])

    lines = [
        f"Ringkasan Eksekutif - {file_name}",
        "",
        "1. Posisi Proyek",
        f"- Total Budget: {format_idr(metrics['total_bp'])}",
        f"- Total Actual: {format_idr(metrics['total_act'])}",
        f"- Harga Jual / UP: {format_idr(metrics['total_up'])}",
        f"- Selisih Budget: {variance_info['status']} sebesar {format_idr(abs(metrics['budget_gap']))}",
        f"- Perhitungan Selisih Budget: {variance_info['formula']} -> {variance_info['calculation']}",
        f"- Margin Proyek: {format_idr(metrics['margin_value'])} ({metrics['margin_pct']:.1f}%)",
        "",
        "2. Temuan Utama",
        f"- Item overbudget: {metrics['counts']['overbudget']} item",
        f"- Unplanned cost: {metrics['counts']['unplanned']} item dengan nilai {format_idr(metrics['unplanned_df']['Ext_Actual'].sum())}",
        f"- Budget parkir: {metrics['counts']['pending']} item dengan nilai {format_idr(metrics['pending_df']['Ext_BP'].sum())}",
        f"- Potensi pendapatan tertahan (jasa): {format_idr(metrics['pending_service_df']['Ext_Unit_Price'].sum())}",
        f"- Status STOP: {metrics['counts']['stop']} item dengan actual {format_idr(metrics['stop_df']['Ext_Actual'].sum())}",
    ]

    lines += [
        "",
        "3. Implikasi Manajemen",
        f"- Posisi {variance_info['status'].lower()} berarti proyek sudah mengalami tekanan biaya dan perlu pengendalian di level keputusan, bukan hanya pengecekan data.",
        "- Nilai STOP dan unplanned cost adalah dua sumber kebocoran yang paling cepat menggerus margin bila tidak segera diputuskan perlakuannya.",
        "- Budget parkir dan jasa tertahan menunjukkan isu proyek ini bukan hanya biaya, tetapi juga ketepatan realisasi pekerjaan dan kelengkapan pengakuan pendapatan.",
        "",
        "4. Fokus Area",
    ]
    lines.append(f"- Kategori budget terbesar: {top_category}. Area ini paling material terhadap hasil akhir proyek.")
    if top_risk_category != "-" and top_risk_gap < 0:
        lines.append(
            f"- Kategori paling berisiko: {top_risk_category} dengan defisit {format_idr(abs(top_risk_gap))}. Area ini layak menjadi fokus review biaya berikutnya."
        )
    if metrics["pending_df"]["Ext_BP"].sum() > 0:
        lines.append(
            f"- Budget yang belum bergerak sebesar {format_idr(metrics['pending_df']['Ext_BP'].sum())} perlu dipastikan apakah tertahan di procurement, pekerjaan belum berjalan, atau actual belum masuk."
        )
    if metrics["pending_service_df"]["Ext_Unit_Price"].sum() > 0:
        lines.append(
            f"- Nilai jasa yang masih tertahan sebesar {format_idr(metrics['pending_service_df']['Ext_Unit_Price'].sum())} perlu diberi target waktu realisasi."
        )
    return "\n".join(lines)


def build_share_payload(file_name, df, metrics):
    priority = build_priority_table(df).head(15)
    category_summary = build_category_summary(df)
    type_summary = build_type_summary(df)
    quality_checks, quality_score = build_data_quality_checks(df)
    dataset_notes = build_dataset_specific_insights(file_name, df, metrics)
    management_summary = build_management_decision_summary(file_name, df, metrics, quality_score)

    payload = {
        "project_name": file_name,
        "totals": {
            "budget": float(metrics["total_bp"]),
            "actual": float(metrics["total_act"]),
            "sales": float(metrics["total_up"]),
            "budget_gap": float(metrics["budget_gap"]),
            "margin_value": float(metrics["margin_value"]),
            "margin_pct": float(metrics["margin_pct"]),
            "utilization": float(metrics["utilization"]),
            "forecast_actual": float(metrics["forecast_total_act"]),
            "forecast_budget_gap": float(metrics["forecast_budget_gap"]),
            "forecast_margin_value": float(metrics["forecast_margin_value"]),
            "forecast_margin_pct": float(metrics["forecast_margin_pct"]),
            "forecast_utilization": float(metrics["forecast_utilization"]),
            "forecast_additional_cost": float(metrics["forecast_additional_cost"]),
        },
        "counts": metrics["counts"],
        "budget_variance_explanation": build_budget_variance_explanation(metrics),
        "forecast_explanation": build_forecast_explanation(metrics),
        "quality_score": quality_score,
        "quality_checks": quality_checks,
        "management_decision_summary": management_summary,
        "dataset_specific_insights": dataset_notes,
        "category_summary": category_summary.fillna(0).to_dict(orient="records"),
        "type_summary": type_summary.fillna(0).to_dict(orient="records"),
        "priority_items": priority[
            [
                c
                for c in [
                    "Deskripsi",
                    "Kategori",
                    "Jenis",
                    "Ket",
                    "Ext_BP",
                    "Ext_Actual",
                    "Ext_Unit_Price",
                    "Priority_Score",
                    "Priority_Level",
                    "Priority_Reason",
                    "Recommended_Owner",
                ]
                if c in priority.columns
            ]
        ].fillna(0).to_dict(orient="records"),
        "executive_summary": build_executive_summary(file_name, df, metrics),
    }
    return make_json_safe(payload)
