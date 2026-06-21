from __future__ import annotations

import csv
import io
from typing import Any

import openpyxl
import numpy as np
import pandas as pd
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from dashboard_backend import (
    build_category_summary,
    build_data_quality_checks,
    build_dataset_specific_insights,
    build_type_summary,
    compute_metrics,
    format_idr,
    make_json_safe,
    normalize_dataframe,
)
from costing_normalizer import build_normalized_costing_frames


def _safe_float(value: Any) -> float:
    try:
        if pd.isna(value):
            return 0.0
    except Exception:
        pass
    try:
        return float(value)
    except Exception:
        return 0.0


def _records(df: pd.DataFrame) -> list[dict]:
    if df is None or df.empty:
        return []
    return make_json_safe(df.to_dict(orient="records"))


def _trim_table(df: pd.DataFrame, columns: list[str], limit: int = 12) -> list[dict]:
    if df is None or df.empty:
        return []
    safe_cols = [col for col in columns if col in df.columns]
    if not safe_cols:
        return []
    return _records(df[safe_cols].head(limit))


def _build_package_summary(df_scope: pd.DataFrame) -> list[dict]:
    if df_scope is None or df_scope.empty:
        return []
    package_col = "Paket_Induk" if "Paket_Induk" in df_scope.columns else "Kategori_Asli"
    grouped = (
        df_scope.groupby(package_col)
        .agg(
            component_count=("Deskripsi", "count"),
            stop_count=("Ket", lambda s: int(s.fillna("").astype(str).eq("STOP").sum())),
        )
        .reset_index()
    )
    grouped = grouped.rename(columns={package_col: "package_name"})
    return _records(grouped)


def _build_package_component_rows(df_scope: pd.DataFrame, limit: int = 40) -> list[dict]:
    if df_scope is None or df_scope.empty:
        return []
    package_col = "Paket_Induk" if "Paket_Induk" in df_scope.columns else "Kategori_Asli"
    component_df = df_scope.copy()
    component_df["package_name"] = component_df[package_col]
    if "Selisih_Budget" not in component_df.columns and {"Ext_BP", "Ext_Actual"}.issubset(component_df.columns):
        component_df["Selisih_Budget"] = component_df["Ext_BP"] - component_df["Ext_Actual"]
    cols = [
        "package_name",
        "Deskripsi",
        "Merk",
        "Jenis",
        "Ext_BP",
        "Ext_Actual",
        "Selisih_Budget",
        "Ket",
    ]
    safe_cols = [col for col in cols if col in component_df.columns]
    if not safe_cols:
        return []
    return _records(component_df[safe_cols].head(limit))


def _prepare_analysis_payload(file_name: str, df_all_input: pd.DataFrame) -> dict:
    df_all = df_all_input.copy().rename(
        columns={
            "Kategori_Internal": "Kategori",
            "Kategori_Display": "Kategori_Tampil",
        }
    )
    if "Status_Budget_Bersih" not in df_all.columns:
        df_all["Status_Budget_Bersih"] = np.where(
            pd.to_numeric(df_all.get("Selisih_Budget", 0), errors="coerce").fillna(0) < 0,
            "Defisit dari Budget",
            np.where(
                pd.to_numeric(df_all.get("Selisih_Budget", 0), errors="coerce").fillna(0) > 0,
                "Surplus dari Budget",
                "On Budget",
            ),
        )
    if "Status_UP_Bersih" not in df_all.columns:
        selisih_up = pd.to_numeric(df_all.get("Selisih_UP", df_all.get("Ext_Unit_Price", 0) - df_all.get("Ext_Actual", 0)), errors="coerce").fillna(0)
        df_all["Status_UP_Bersih"] = np.where(
            selisih_up < 0,
            "Defisit dari UP",
            np.where(selisih_up > 0, "Surplus dari UP", "On UP"),
        )
    if "Paket_Induk" not in df_all.columns:
        df_all["Paket_Induk"] = ""

    df_all["Is_Scope"] = df_all["Tipe_Item"].fillna("").astype(str).str.strip().eq("Komponen Sepaket")
    df_scope = df_all[df_all["Is_Scope"]].copy()
    df_fin = df_all[~df_all["Is_Scope"]].copy()
    metrics = compute_metrics(df_fin, df_scope)
    category_summary = build_category_summary(df_fin)
    type_summary = build_type_summary(df_fin)
    quality_checks, quality_score = build_data_quality_checks(df_all)
    insights = build_dataset_specific_insights(file_name, df_fin, metrics)
    top_risk_category = "-"
    if not category_summary.empty:
        risk_view = category_summary.copy()
        risk_view["_risk_value"] = risk_view["Actual"].fillna(0) - risk_view["Budget"].fillna(0)
        top_risk_category = str(risk_view.sort_values("_risk_value", ascending=False).iloc[0]["Kategori_Tampil"])
    project_profile = {
        "Project": file_name,
        "Budget": _safe_float(metrics["total_bp"]),
        "Actual": _safe_float(metrics["total_act"]),
        "Harga Jual": _safe_float(metrics["total_up"]),
        "Selisih Budget": _safe_float(metrics["budget_gap"]),
        "Margin": _safe_float(metrics["margin_value"]),
        "Margin %": _safe_float(metrics["margin_pct"]),
        "Utilization %": _safe_float(metrics["utilization"]),
        "Unplanned Cost": _safe_float(metrics["unplanned_df"]["Ext_Actual"].sum()),
        "STOP Actual": _safe_float(metrics["stop_df"]["Ext_Actual"].sum()),
        "Budget Parkir": _safe_float(metrics["pending_df"]["Ext_BP"].sum()),
        "Jasa Revenue Tertahan": _safe_float(metrics["pending_service_df"]["Ext_Unit_Price"].sum()),
        "Material Actual 0": _safe_float(metrics["material_zero_df"]["Ext_BP"].sum()),
        "Top Risk Category": top_risk_category,
        "Quality Score": _safe_float(quality_score),
    }

    top_overbudget = metrics["overbudget_df"].copy()
    if not top_overbudget.empty:
        top_overbudget = top_overbudget[~top_overbudget["Is_Scope"]].copy()
        top_overbudget["Gap"] = top_overbudget["Ext_Actual"] - top_overbudget["Ext_BP"]
        top_overbudget = top_overbudget.sort_values("Gap", ascending=False)

    top_saving = metrics["saving_df"].copy()
    if not top_saving.empty:
        top_saving = top_saving.sort_values("Selisih_Budget", ascending=False)

    payload = {
        "file_name": file_name,
        "meta": {
            "financial_rows": int(len(df_fin)),
            "package_component_rows": int(len(df_scope)),
            "package_count": int(
                df_scope.get("Paket_Induk", pd.Series(dtype=str))
                .fillna(df_scope.get("Kategori_Asli", pd.Series(dtype=str)))
                .astype(str)
                .str.strip()
                .replace("", pd.NA)
                .dropna()
                .nunique()
            ) if not df_scope.empty else 0,
        },
        "kpis": {
            "budget": _safe_float(metrics["total_bp"]),
            "actual": _safe_float(metrics["total_act"]),
            "sales": _safe_float(metrics["total_up"]),
            "variance": _safe_float(metrics["budget_gap"]),
            "margin_value": _safe_float(metrics["margin_value"]),
            "margin_pct": _safe_float(metrics["margin_pct"]),
            "utilization": _safe_float(metrics["utilization"]),
        },
        "counts": make_json_safe(metrics["counts"]),
        "quality_score": _safe_float(quality_score),
        "quality_checks": make_json_safe(quality_checks),
        "project_profile": make_json_safe(project_profile),
        "category_summary": _records(category_summary),
        "type_summary": _records(type_summary),
        "package_summary": _build_package_summary(df_scope),
        "package_components": _build_package_component_rows(df_scope),
        "insights": make_json_safe(insights),
        "top_overbudget": _trim_table(
            top_overbudget,
            ["Kategori_Asli", "Deskripsi", "Ext_BP", "Ext_Actual", "Gap", "Ket"],
            10,
        ),
        "top_saving": _trim_table(
            top_saving,
            ["Kategori_Asli", "Deskripsi", "Ext_BP", "Ext_Actual", "Selisih_Budget"],
            10,
        ),
        "preview_rows": _trim_table(
            df_fin,
            [
                "Number",
                "Kategori_Asli",
                "Jenis",
                "Deskripsi",
                "Merk",
                "Ext_BP",
                "Ext_Actual",
                "Ext_Unit_Price",
                "Selisih_Budget",
                "Ket",
            ],
            20,
        ),
        "narrative": {
            "summary": (
                "Costing dashboard ini membaca data budget, actual, harga jual, margin, "
                "dan package structure secara otomatis. Perhitungan utama hanya memakai "
                "baris financial item agar komponen package tidak menyebabkan double counting."
            ),
            "budget_message": format_idr(metrics["budget_gap"]),
            "package_mode": bool(not df_scope.empty),
        },
    }
    return make_json_safe(payload)


def analyze_costing_file(file_name: str, file_bytes: bytes) -> dict:
    normalized = build_normalized_costing_frames(file_bytes, file_name)
    return _prepare_analysis_payload(file_name, normalized["frames"]["Dataset_Bersih"].copy())


def analyze_costing_manual_rows(project_code: str, project_name: str, rows: list[dict]) -> tuple[dict, list[dict]]:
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
    manual_df["Ket"] = manual_df.get("Ket", "OK").fillna("OK").astype(str).str.strip().str.upper().replace({"": "OK"})
    manual_df["Catatan"] = manual_df.get("Catatan", "-").fillna("-").astype(str).str.strip().replace({"": "-"})
    manual_df["Tipe_Item"] = manual_df.get("Tipe_Item", "Item Satuan").fillna("Item Satuan").astype(str).str.strip().replace({"": "Item Satuan"})
    manual_df["Paket_Induk"] = manual_df.get("Paket_Induk", "").fillna("").astype(str).str.strip()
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

    payload = _prepare_analysis_payload(
        f"Manual Costing - {project_code} - {project_name}",
        normalized.copy(),
    )

    table_rows = []
    for row in normalized.to_dict(orient="records"):
        table_rows.append(
            {
                "Kategori": row.get("Kategori_Asli", ""),
                "Number": row.get("Number", ""),
                "Sub Kategori": row.get("Sub_Kategori", ""),
                "Jenis": row.get("Jenis", ""),
                "Deskripsi": row.get("Deskripsi", ""),
                "Merk": row.get("Merk", ""),
                "Referensi": row.get("Referensi", ""),
                "Qty Budget": _safe_float(row.get("Jumlah", 0)),
                "Satuan": row.get("Satuan", ""),
                "Harga Satuan BP": _safe_float(row.get("BP_Unit", 0)),
                "Extended BP": _safe_float(row.get("Ext_BP", 0)),
                "Qty Actual": _safe_float(row.get("Jumlah_Actual", 0)),
                "Harga Satuan Actual": _safe_float(row.get("Actual_Unit", 0)),
                "Extended Actual": _safe_float(row.get("Ext_Actual", 0)),
                "Unit Price": _safe_float(row.get("UP_Unit", 0)),
                "Extended Unit Price": _safe_float(row.get("Ext_Unit_Price", 0)),
                "Selisih (BP-Actual)": _safe_float(row.get("Selisih_Budget", 0)),
                "Selisih (UP-Actual)": _safe_float(row.get("Selisih_UP", 0)),
                "Ket": row.get("Ket", ""),
                "Tipe Item": row.get("Tipe_Item", ""),
                "Paket Induk": row.get("Paket_Induk", ""),
                "Catatan / PO": row.get("Catatan", ""),
                "Status Budget": row.get("Status_Budget_Bersih", ""),
                "Status UP": row.get("Status_UP_Bersih", ""),
            }
        )
    return payload, make_json_safe(table_rows)


def make_excel_buffer(rows: list[dict], sheet_name: str) -> io.BytesIO:
    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet.title = sheet_name[:31]
    headers = list(rows[0].keys()) if rows else []
    header_fill = PatternFill("solid", fgColor="16324F")
    header_font = Font(color="FFFFFF", bold=True)

    for col_idx, header in enumerate(headers, start=1):
        cell = sheet.cell(row=1, column=col_idx, value=header)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")

    for row_idx, row in enumerate(rows, start=2):
        for col_idx, header in enumerate(headers, start=1):
            sheet.cell(row=row_idx, column=col_idx, value=row.get(header))

    for column_cells in sheet.columns:
        max_length = max(len(str(cell.value or "")) for cell in column_cells)
        sheet.column_dimensions[column_cells[0].column_letter].width = min(max_length + 4, 32)

    buffer = io.BytesIO()
    workbook.save(buffer)
    buffer.seek(0)
    return buffer


def build_manual_costing_workbook_buffer(
    project_code: str,
    project_name: str,
    project_status: str,
    rows: list[dict],
    po_rows: list[dict] | None = None,
) -> io.BytesIO:
    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet.title = "Costing"
    summary = workbook.create_sheet("Ringkasan")

    border = Border(
        left=Side(style="thin", color="D9E2EC"),
        right=Side(style="thin", color="D9E2EC"),
        top=Side(style="thin", color="D9E2EC"),
        bottom=Side(style="thin", color="D9E2EC"),
    )
    header_fill = PatternFill("solid", fgColor="16324F")
    soft_fill = PatternFill("solid", fgColor="EFF6FB")
    title_fill = PatternFill("solid", fgColor="0F4C81")
    header_font = Font(color="FFFFFF", bold=True)
    title_font = Font(color="FFFFFF", bold=True, size=14)

    sheet["A1"] = "Project Costing Manual Export"
    sheet["A1"].fill = title_fill
    sheet["A1"].font = title_font
    sheet["A2"] = "Project Code"
    sheet["B2"] = project_code
    sheet["C2"] = "Project Name"
    sheet["D2"] = project_name
    sheet["E2"] = "Status"
    sheet["F2"] = project_status
    sheet["A3"] = "Workbook ini dibuat dari input manual dashboard. Kolom hasil hitung memakai formula aktif agar saat dibuka di Excel rumusnya tetap terlihat."
    sheet["A3"].font = Font(italic=True, color="5B6573")

    headers = [
        "Number",
        "Kategori",
        "Sub Kategori",
        "Jenis",
        "Deskripsi",
        "Brand",
        "Reference",
        "Qty",
        "Unit",
        "BP",
        "Extended BP",
        "Qty Actual",
        "Actual",
        "Extended Actual",
        "Ket",
        "Selisih",
        "Unit Price",
        "Extended Unit Price",
        "Selisih UP",
        "Status Budget",
        "Status UP",
        "Tipe Item",
        "Paket Induk",
        "Catatan / PO",
    ]
    header_row = 5
    for col_idx, header in enumerate(headers, start=1):
        cell = sheet.cell(row=header_row, column=col_idx, value=header)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border

    money_columns = {"J", "K", "M", "N", "P", "Q", "R", "S"}
    for row_idx, row in enumerate(rows, start=header_row + 1):
        qty_budget = float(row.get("jumlah", 0) or 0)
        qty_actual = float(row.get("jumlah_actual", 0) or 0)
        qty_actual_export = qty_actual if qty_actual > 0 else qty_budget
        bp_unit = float(row.get("bp_unit", 0) or 0)
        actual_unit = float(row.get("actual_unit", 0) or 0)
        up_unit = float(row.get("up_unit", 0) or 0)

        values = [
            str(row.get("item_number", "")).strip(),
            str(row.get("kategori_asli", "")).strip() or "General",
            str(row.get("sub_kategori", "")).strip() or "-",
            str(row.get("jenis", "")).strip() or "Material",
            str(row.get("deskripsi", "")).strip() or "Item",
            str(row.get("merk", "")).strip() or "-",
            str(row.get("referensi", "")).strip() or "-",
            qty_budget,
            str(row.get("satuan", "")).strip() or "unit",
            bp_unit,
            None,
            qty_actual_export,
            actual_unit,
            None,
            None,
            None,
            up_unit,
            None,
            None,
            None,
            None,
            str(row.get("tipe_item", "")).strip() or "Item Satuan",
            str(row.get("paket_induk", "")).strip(),
            str(row.get("catatan", "")).strip() or "-",
        ]
        for col_idx, value in enumerate(values, start=1):
            cell = sheet.cell(row=row_idx, column=col_idx, value=value)
            cell.border = border
            cell.alignment = Alignment(vertical="center", wrap_text=True)
            if col_idx in {1, 2, 3, 4, 5, 6, 7, 9, 22, 23, 24}:
                cell.fill = soft_fill

        sheet[f"K{row_idx}"] = f"=H{row_idx}*J{row_idx}"
        sheet[f"N{row_idx}"] = f"=L{row_idx}*M{row_idx}"
        sheet[f"O{row_idx}"] = f'=IF(N{row_idx}>K{row_idx},"STOP",IF(N{row_idx}=K{row_idx},"PAS","OK"))'
        sheet[f"P{row_idx}"] = f"=K{row_idx}-N{row_idx}"
        sheet[f"R{row_idx}"] = f"=H{row_idx}*Q{row_idx}"
        sheet[f"S{row_idx}"] = f"=R{row_idx}-N{row_idx}"
        sheet[f"T{row_idx}"] = f'=IF(P{row_idx}<0,"Defisit dari Budget",IF(P{row_idx}>0,"Surplus dari Budget","On Budget"))'
        sheet[f"U{row_idx}"] = f'=IF(S{row_idx}<0,"Defisit dari UP",IF(S{row_idx}>0,"Surplus dari UP","On UP"))'

        for col_letter in money_columns:
            sheet[f"{col_letter}{row_idx}"].number_format = '#,##0.00'

    data_end_row = max(header_row + 1, header_row + len(rows))
    sheet.freeze_panes = "A6"
    sheet.auto_filter.ref = f"A{header_row}:X{data_end_row}"

    column_widths = {
        "A": 10, "B": 18, "C": 18, "D": 12, "E": 34, "F": 16, "G": 18, "H": 10,
        "I": 10, "J": 14, "K": 16, "L": 12, "M": 14, "N": 16, "O": 12, "P": 16,
        "Q": 14, "R": 18, "S": 16, "T": 18, "U": 16, "V": 16, "W": 22, "X": 24,
    }
    for col_letter, width in column_widths.items():
        sheet.column_dimensions[col_letter].width = width

    summary["A1"] = "Ringkasan Costing"
    summary["A1"].fill = title_fill
    summary["A1"].font = title_font
    summary_rows = [
        ("Project Code", project_code),
        ("Project Name", project_name),
        ("Status", project_status),
        ("Total Extended Budget", f"=SUM(Costing!K{header_row + 1}:K{data_end_row})"),
        ("Total Extended Actual", f"=SUM(Costing!N{header_row + 1}:N{data_end_row})"),
        ("Total Extended Unit Price", f"=SUM(Costing!R{header_row + 1}:R{data_end_row})"),
        ("Selisih Budget", "=B4-B5"),
        ("Status Budget", '=IF(B7<0,"Defisit dari Budget",IF(B7>0,"Surplus dari Budget","On Budget"))'),
        ("Selisih UP", "=B6-B5"),
        ("Status UP", '=IF(B9<0,"Defisit dari UP",IF(B9>0,"Surplus dari UP","On UP"))'),
    ]
    for idx, (label, value) in enumerate(summary_rows, start=2):
        summary[f"A{idx}"] = label
        summary[f"A{idx}"].fill = soft_fill
        summary[f"A{idx}"].font = Font(bold=True, color="16324F")
        summary[f"A{idx}"].border = border
        summary[f"B{idx}"] = value
        summary[f"B{idx}"].border = border
        summary[f"B{idx}"].alignment = Alignment(vertical="center", wrap_text=True)
        if idx in {5, 6, 7, 8, 9, 10}:
            summary[f"B{idx}"].number_format = '#,##0.00'
    summary.column_dimensions["A"].width = 24
    summary.column_dimensions["B"].width = 24

    po_rows = po_rows or []
    po_sheet = workbook.create_sheet("PO")
    po_sheet["A1"] = "PO Pendukung"
    po_sheet["A1"].fill = title_fill
    po_sheet["A1"].font = title_font
    po_sheet["A2"] = "Sheet ini dipakai untuk menyimpan dokumen PO/SPK pendukung project."
    po_sheet["A2"].font = Font(italic=True, color="5B6573")
    po_headers = [
        "Document No",
        "Document Type",
        "Date",
        "Supplier",
        "Deskripsi",
        "Qty",
        "Unit Price",
        "Total Price",
        "Payment",
        "Delivery",
        "Project",
    ]
    for col_idx, header in enumerate(po_headers, start=1):
        cell = po_sheet.cell(row=4, column=col_idx, value=header)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border

    for row_idx, row in enumerate(po_rows, start=5):
        values = [
            str(row.get("document_no", "")).strip(),
            str(row.get("document_type", "PO")).strip() or "PO",
            str(row.get("date", "")).strip(),
            str(row.get("supplier", "")).strip() or "-",
            str(row.get("deskripsi", "")).strip() or "-",
            _safe_float(row.get("qty", 0)),
            _safe_float(row.get("unit_price", 0)),
            _safe_float(row.get("total_price", 0)),
            str(row.get("payment", "")).strip() or "-",
            str(row.get("delivery", "")).strip() or "-",
            str(row.get("project", project_name)).strip() or project_name,
        ]
        for col_idx, value in enumerate(values, start=1):
            cell = po_sheet.cell(row=row_idx, column=col_idx, value=value)
            cell.border = border
            cell.alignment = Alignment(vertical="center", wrap_text=True)
            if col_idx in {6, 7, 8}:
                cell.number_format = '#,##0.00'

    po_widths = {"A": 22, "B": 14, "C": 14, "D": 22, "E": 36, "F": 10, "G": 14, "H": 16, "I": 18, "J": 18, "K": 22}
    for col_letter, width in po_widths.items():
        po_sheet.column_dimensions[col_letter].width = width

    buffer = io.BytesIO()
    workbook.save(buffer)
    buffer.seek(0)
    return buffer


def build_project_workbook_buffer(
    project_name: str,
    costing_df: pd.DataFrame,
    po_df: pd.DataFrame | None = None,
    project_code: str = "",
    project_status: str = "",
) -> io.BytesIO:
    workbook = openpyxl.Workbook()
    workbook.remove(workbook.active)

    border = Border(
        left=Side(style="thin", color="D9E2EC"),
        right=Side(style="thin", color="D9E2EC"),
        top=Side(style="thin", color="D9E2EC"),
        bottom=Side(style="thin", color="D9E2EC"),
    )
    header_fill = PatternFill("solid", fgColor="16324F")
    title_fill = PatternFill("solid", fgColor="0F4C81")
    header_font = Font(color="FFFFFF", bold=True)
    title_font = Font(color="FFFFFF", bold=True, size=14)
    soft_fill = PatternFill("solid", fgColor="EFF6FB")

    summary = workbook.create_sheet("Ringkasan")
    summary["A1"] = "Project Workbook"
    summary["A1"].fill = title_fill
    summary["A1"].font = title_font
    summary_rows = [
        ("Project Code", project_code),
        ("Project Name", project_name),
        ("Status", project_status or "-"),
        ("Jumlah Baris Costing", int(len(costing_df)) if costing_df is not None else 0),
        ("Jumlah Baris PO", int(len(po_df)) if po_df is not None else 0),
    ]
    for idx, (label, value) in enumerate(summary_rows, start=2):
        summary[f"A{idx}"] = label
        summary[f"A{idx}"].fill = soft_fill
        summary[f"A{idx}"].font = Font(bold=True, color="16324F")
        summary[f"A{idx}"].border = border
        summary[f"B{idx}"] = value
        summary[f"B{idx}"].border = border
    summary.column_dimensions["A"].width = 24
    summary.column_dimensions["B"].width = 28

    costing_sheet = workbook.create_sheet("Costing")
    costing_sheet["A1"] = "Processed Costing"
    costing_sheet["A1"].fill = title_fill
    costing_sheet["A1"].font = title_font
    costing_sheet["A2"] = "Sheet ini menyimpan data costing yang dipakai dashboard."
    costing_sheet["A2"].font = Font(italic=True, color="5B6573")
    costing_export = costing_df.copy() if costing_df is not None else pd.DataFrame()
    if not costing_export.empty:
        costing_export = costing_export.rename(columns={c: str(c) for c in costing_export.columns})
        headers = list(costing_export.columns)
        for col_idx, header in enumerate(headers, start=1):
            cell = costing_sheet.cell(row=4, column=col_idx, value=header)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = border
        for row_idx, row in enumerate(costing_export.itertuples(index=False), start=5):
            for col_idx, value in enumerate(row, start=1):
                cell = costing_sheet.cell(row=row_idx, column=col_idx, value=value)
                cell.border = border
                cell.alignment = Alignment(vertical="center", wrap_text=True)
        for idx, column in enumerate(headers, start=1):
            max_len = max(len(str(column)), *(len(str(v)) for v in costing_export[column].head(200).tolist())) if len(costing_export) > 0 else len(str(column))
            costing_sheet.column_dimensions[get_column_letter(idx)].width = min(max(max_len + 3, 12), 28)
        costing_sheet.freeze_panes = "A5"
        costing_sheet.auto_filter.ref = costing_sheet.dimensions

    po_sheet = workbook.create_sheet("PO")
    po_sheet["A1"] = "PO Pendukung"
    po_sheet["A1"].fill = title_fill
    po_sheet["A1"].font = title_font
    po_sheet["A2"] = "Sheet ini menyimpan data PO/SPK yang terhubung ke project."
    po_sheet["A2"].font = Font(italic=True, color="5B6573")
    po_export = po_df.copy() if po_df is not None else pd.DataFrame()
    if not po_export.empty:
        po_export = po_export.rename(columns={c: str(c) for c in po_export.columns})
        headers = list(po_export.columns)
        for col_idx, header in enumerate(headers, start=1):
            cell = po_sheet.cell(row=4, column=col_idx, value=header)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = border
        for row_idx, row in enumerate(po_export.itertuples(index=False), start=5):
            for col_idx, value in enumerate(row, start=1):
                cell = po_sheet.cell(row=row_idx, column=col_idx, value=value)
                cell.border = border
                cell.alignment = Alignment(vertical="center", wrap_text=True)
        for idx, column in enumerate(headers, start=1):
            max_len = max(len(str(column)), *(len(str(v)) for v in po_export[column].head(200).tolist())) if len(po_export) > 0 else len(str(column))
            po_sheet.column_dimensions[get_column_letter(idx)].width = min(max(max_len + 3, 12), 28)
        po_sheet.freeze_panes = "A5"
        po_sheet.auto_filter.ref = po_sheet.dimensions

    buffer = io.BytesIO()
    workbook.save(buffer)
    buffer.seek(0)
    return buffer


def make_csv_buffer(rows: list[dict]) -> io.BytesIO:
    string_buffer = io.StringIO()
    fieldnames = list(rows[0].keys()) if rows else []
    writer = csv.DictWriter(string_buffer, fieldnames=fieldnames)
    writer.writeheader()
    writer.writerows(rows)
    byte_buffer = io.BytesIO(string_buffer.getvalue().encode("utf-8"))
    byte_buffer.seek(0)
    return byte_buffer
