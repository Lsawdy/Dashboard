from __future__ import annotations

import io
import json
import re
from datetime import datetime
from typing import Any

import pandas as pd


def _slug(value: Any) -> str:
    text = str(value or "").strip().lower()
    text = re.sub(r"[^a-z0-9]+", "_", text)
    return text.strip("_")


HEADER_ALIASES = {
    "document_no": [
        "document_no",
        "nomor_dokumen",
        "no_dokumen",
        "document_number",
        "po_number",
        "nomor_po",
        "no_po",
        "purchase_order_number",
    ],
    "document_type": ["document_type", "jenis_dokumen", "doc_type", "type"],
    "po_date": ["po_date", "tanggal_po", "po_tanggal", "tanggal", "date"],
    "delivery_date": ["delivery_date", "tanggal_delivery", "delivery", "tanggal_pengiriman"],
    "delivery_status": ["delivery_status", "status_delivery", "delivery_progress", "status_pengiriman"],
    "supplier_name": ["supplier_name", "nama_supplier", "supplier", "vendor", "vendor_name"],
    "project_code": ["project_code", "kode_project", "kode_proyek", "project"],
    "project_name": ["project_name", "nama_project", "nama_proyek"],
    "brand": ["brand", "merk", "merek"],
    "item_description": ["item_description", "deskripsi_barang", "description", "deskripsi", "nama_barang"],
    "qty": ["qty", "quantity", "jumlah"],
    "unit_name": ["unit_name", "unit", "satuan"],
    "unit_price": ["unit_price", "harga_satuan", "price", "harga"],
    "total_price": ["total_price", "total", "jumlah_harga", "grand_total"],
    "do_no": ["do_no", "no_do", "delivery_order", "no_delivery_order"],
    "payment_terms": ["payment_terms", "terms", "term_pembayaran", "payment_term"],
    "po_status": ["po_status", "status_po", "status"],
    "remarks": ["remarks", "catatan", "notes", "keterangan"],
    "transaction_date": ["transaction_date", "tanggal_transaksi", "tanggal"],
    "transaction_time": ["transaction_time", "waktu", "jam"],
    "transaction_type": ["transaction_type", "type_transaksi", "jenis_transaksi"],
    "item_code": ["item_code", "kode_item", "kode_barang"],
    "item_name": ["item_name", "nama_item", "item", "nama_barang"],
    "category": ["category", "kategori"],
    "po_reference": ["po_reference", "referensi_po", "po_ref", "po_reference_no"],
    "warehouse_location": ["warehouse_location", "lokasi_gudang", "warehouse", "lokasi"],
    "contact": ["contact", "kontak", "phone", "telepon"],
    "address": ["address", "alamat"],
    "status": ["status", "project_status"],
    "minimum_stock": ["minimum_stock", "stok_minimum", "minimum", "min_stock"],
}


PO_STATUSES = {"Draft", "Issued", "Partial Delivery", "Completed", "Cancelled"}
DELIVERY_STATUSES = {
    "Scheduled",
    "On Delivery",
    "Partial Delivery",
    "Delivered",
    "Delayed",
    "Cancelled",
}
TRANSACTION_TYPES = {"IN", "OUT", "ADJUSTMENT", "RETURN"}


def _map_columns(columns: list[Any]) -> dict[str, str]:
    normalized = {_slug(col): str(col) for col in columns}
    mapped: dict[str, str] = {}
    for target, aliases in HEADER_ALIASES.items():
        for alias in aliases:
            if alias in normalized:
                mapped[target] = normalized[alias]
                break
    return mapped


def _dedupe_headers(headers: list[Any]) -> list[str]:
    used: dict[str, int] = {}
    result: list[str] = []
    for raw in headers:
        base = _text(raw) or "column"
        count = used.get(base, 0) + 1
        used[base] = count
        result.append(base if count == 1 else f"{base}_{count}")
    return result


def _normalize_candidate_sheet(df: pd.DataFrame) -> pd.DataFrame:
    if df is None or df.empty:
        return df
    alias_values = {alias for aliases in HEADER_ALIASES.values() for alias in aliases}
    best_idx = None
    best_score = 0
    for idx in range(min(len(df), 8)):
        row_values = [_slug(value) for value in df.iloc[idx].tolist()]
        score = sum(1 for value in row_values if value in alias_values)
        if score > best_score:
            best_score = score
            best_idx = idx
    if best_idx is None or best_score < 3:
        return df.dropna(how="all").reset_index(drop=True)
    headers = _dedupe_headers(df.iloc[best_idx].tolist())
    normalized = df.iloc[best_idx + 1 :].copy()
    normalized.columns = headers
    normalized = normalized.dropna(how="all").reset_index(drop=True)
    return normalized


def _sheet_type(df: pd.DataFrame) -> str | None:
    cols = _map_columns(df.columns.tolist())
    keys = set(cols)
    if {"document_no", "qty"}.issubset(keys) and ("supplier_name" in keys or "total_price" in keys):
        return "purchase_orders"
    if {"transaction_type", "qty"}.issubset(keys) and ("item_code" in keys or "item_name" in keys):
        return "stock_transactions"
    if {"item_code", "item_name"}.issubset(keys):
        return "items"
    if "supplier_name" in keys and ("contact" in keys or "address" in keys):
        return "suppliers"
    if {"project_code", "project_name"}.issubset(keys):
        return "projects"
    if "unit_name" in keys and len(keys) == 1:
        return "units"
    return None


def _text(value: Any) -> str:
    if value is None:
        return ""
    try:
        if pd.isna(value):
            return ""
    except Exception:
        pass
    return str(value).strip()


def _number(value: Any) -> float:
    text = _text(value).replace(",", "")
    if not text:
        return 0.0
    try:
        return float(text)
    except Exception:
        return 0.0


def _date_string(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, datetime):
        return value.strftime("%Y-%m-%d")
    try:
        if pd.isna(value):
            return ""
    except Exception:
        pass
    try:
        ts = pd.to_datetime(value, errors="coerce")
        if pd.notna(ts):
            return ts.strftime("%Y-%m-%d")
    except Exception:
        pass
    return _text(value)


def _time_string(value: Any) -> str:
    if value is None:
        return ""
    try:
        if pd.isna(value):
            return ""
    except Exception:
        pass
    text = _text(value)
    if not text:
        return ""
    try:
        ts = pd.to_datetime(text, errors="coerce")
        if pd.notna(ts):
            return ts.strftime("%H:%M")
    except Exception:
        pass
    return text[:5]


def _infer_delivery_status(po_status: str) -> str:
    status = _text(po_status)
    if status == "Completed":
        return "Delivered"
    if status == "Cancelled":
        return "Cancelled"
    if status == "Partial Delivery":
        return "Partial Delivery"
    if status == "Issued":
        return "On Delivery"
    return "Scheduled"


def import_operations_workbook(
    db,
    file_name: str,
    file_bytes: bytes,
    target_project_code: str,
    target_project_name: str,
    project_status: str = "Active",
    import_mode: str = "replace",
) -> dict[str, Any]:
    xls = pd.ExcelFile(io.BytesIO(file_bytes))
    sheet_summaries: list[dict[str, Any]] = []
    imported_counts = {
        "purchase_orders": 0,
        "stock_transactions": 0,
        "items": 0,
        "suppliers": 0,
        "projects": 0,
        "units": 0,
    }

    project_code = _text(target_project_code)
    project_name = _text(target_project_name)
    if not project_code:
        raise ValueError("Kode project wajib diisi sebelum upload dataset operasional.")
    if not project_name:
        raise ValueError("Nama project wajib diisi sebelum upload dataset operasional.")

    db.execute(
        """
        INSERT INTO projects (project_code, project_name, status, updated_at)
        VALUES (?, ?, ?, CURRENT_TIMESTAMP)
        ON CONFLICT(project_code) DO UPDATE SET
            project_name = excluded.project_name,
            status = excluded.status,
            updated_at = CURRENT_TIMESTAMP
        """,
        (project_code, project_name, project_status or "Active"),
    )
    imported_counts["projects"] += 1

    if import_mode == "replace":
        db.execute("DELETE FROM purchase_orders WHERE project_code = ?", (project_code,))
        db.execute("DELETE FROM stock_transactions WHERE project_code = ?", (project_code,))

    for sheet_name in xls.sheet_names:
        df = xls.parse(sheet_name, header=None)
        df = _normalize_candidate_sheet(df)
        if df.empty:
            continue
        mapped = _map_columns(df.columns.tolist())
        sheet_type = _sheet_type(df)
        if not sheet_type:
            sheet_summaries.append(
                {"sheet_name": sheet_name, "sheet_type": "ignored", "row_count": int(len(df))}
            )
            continue

        if sheet_type == "purchase_orders":
            for _, row in df.iterrows():
                document_no = _text(row.get(mapped.get("document_no", ""), ""))
                if not document_no:
                    continue
                supplier_name = _text(row.get(mapped.get("supplier_name", ""), ""))
                unit_name = _text(row.get(mapped.get("unit_name", ""), ""))
                row_project_code = _text(row.get(mapped.get("project_code", ""), "")) or project_code
                row_project_name = _text(row.get(mapped.get("project_name", ""), "")) or project_name
                po_status = _text(row.get(mapped.get("po_status", ""), "")) or "Draft"
                if po_status not in PO_STATUSES:
                    po_status = "Draft"
                delivery_status = _text(row.get(mapped.get("delivery_status", ""), ""))
                if delivery_status not in DELIVERY_STATUSES:
                    delivery_status = _infer_delivery_status(po_status)
                qty = _number(row.get(mapped.get("qty", ""), 0))
                unit_price = _number(row.get(mapped.get("unit_price", ""), 0))
                total_price = _number(row.get(mapped.get("total_price", ""), 0)) or (qty * unit_price)

                if supplier_name:
                    db.execute(
                        """
                        INSERT OR IGNORE INTO suppliers (name, contact, address, updated_at)
                        VALUES (?, '', '', CURRENT_TIMESTAMP)
                        """,
                        (supplier_name,),
                    )
                if unit_name:
                    db.execute("INSERT OR IGNORE INTO units (unit_name) VALUES (?)", (unit_name,))
                db.execute(
                    """
                    INSERT INTO projects (project_code, project_name, status, updated_at)
                    VALUES (?, ?, 'Active', CURRENT_TIMESTAMP)
                    ON CONFLICT(project_code) DO UPDATE SET
                        project_name = excluded.project_name,
                        updated_at = CURRENT_TIMESTAMP
                    """,
                    (row_project_code, row_project_name),
                )

                db.execute(
                    """
                    INSERT INTO purchase_orders (
                        document_no, document_type, po_date, delivery_date, delivery_status,
                        supplier_name, project_code, project_name, brand, item_description,
                        qty, unit_name, unit_price, total_price, do_no, payment_terms,
                        po_status, remarks, updated_at
                    )
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, CURRENT_TIMESTAMP)
                    ON CONFLICT(document_no) DO UPDATE SET
                        document_type = excluded.document_type,
                        po_date = excluded.po_date,
                        delivery_date = excluded.delivery_date,
                        delivery_status = excluded.delivery_status,
                        supplier_name = excluded.supplier_name,
                        project_code = excluded.project_code,
                        project_name = excluded.project_name,
                        brand = excluded.brand,
                        item_description = excluded.item_description,
                        qty = excluded.qty,
                        unit_name = excluded.unit_name,
                        unit_price = excluded.unit_price,
                        total_price = excluded.total_price,
                        do_no = excluded.do_no,
                        payment_terms = excluded.payment_terms,
                        po_status = excluded.po_status,
                        remarks = excluded.remarks,
                        updated_at = CURRENT_TIMESTAMP
                    """,
                    (
                        document_no,
                        _text(row.get(mapped.get("document_type", ""), "")) or "Purchase Order",
                        _date_string(row.get(mapped.get("po_date", ""), "")),
                        _date_string(row.get(mapped.get("delivery_date", ""), "")),
                        delivery_status,
                        supplier_name,
                        row_project_code,
                        row_project_name,
                        _text(row.get(mapped.get("brand", ""), "")),
                        _text(row.get(mapped.get("item_description", ""), "")),
                        qty,
                        unit_name,
                        unit_price,
                        total_price,
                        _text(row.get(mapped.get("do_no", ""), "")),
                        _text(row.get(mapped.get("payment_terms", ""), "")),
                        po_status,
                        _text(row.get(mapped.get("remarks", ""), "")),
                    ),
                )
                imported_counts["purchase_orders"] += 1

        elif sheet_type == "stock_transactions":
            for _, row in df.iterrows():
                tx_type = _text(row.get(mapped.get("transaction_type", ""), "")).upper()
                if tx_type not in TRANSACTION_TYPES:
                    continue
                item_code = _text(row.get(mapped.get("item_code", ""), ""))
                item_name = _text(row.get(mapped.get("item_name", ""), ""))
                if not item_code and not item_name:
                    continue
                unit_name = _text(row.get(mapped.get("unit_name", ""), ""))
                supplier_name = _text(row.get(mapped.get("supplier_name", ""), ""))
                row_project_code = _text(row.get(mapped.get("project_code", ""), "")) or project_code

                if supplier_name:
                    db.execute(
                        """
                        INSERT OR IGNORE INTO suppliers (name, contact, address, updated_at)
                        VALUES (?, '', '', CURRENT_TIMESTAMP)
                        """,
                        (supplier_name,),
                    )
                if unit_name:
                    db.execute("INSERT OR IGNORE INTO units (unit_name) VALUES (?)", (unit_name,))
                if item_code or item_name:
                    db.execute(
                        """
                        INSERT INTO items (item_code, item_name, brand, category, unit_name, minimum_stock, updated_at)
                        VALUES (?, ?, ?, ?, ?, 0, CURRENT_TIMESTAMP)
                        ON CONFLICT(item_code) DO UPDATE SET
                            item_name = COALESCE(NULLIF(excluded.item_name, ''), item_name),
                            brand = COALESCE(NULLIF(excluded.brand, ''), brand),
                            category = COALESCE(NULLIF(excluded.category, ''), category),
                            unit_name = COALESCE(NULLIF(excluded.unit_name, ''), unit_name),
                            updated_at = CURRENT_TIMESTAMP
                        """,
                        (
                            item_code or item_name,
                            item_name or item_code,
                            _text(row.get(mapped.get("brand", ""), "")),
                            _text(row.get(mapped.get("category", ""), "")),
                            unit_name,
                        ),
                    )
                db.execute(
                    """
                    INSERT INTO stock_transactions (
                        transaction_date, transaction_time, transaction_type, item_code, item_name,
                        brand, item_description, category, qty, unit_name, po_reference, do_no,
                        supplier_name, project_code, warehouse_location, remarks, updated_at
                    )
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, CURRENT_TIMESTAMP)
                    """,
                    (
                        _date_string(row.get(mapped.get("transaction_date", ""), "")),
                        _time_string(row.get(mapped.get("transaction_time", ""), "")) or "08:00",
                        tx_type,
                        item_code or item_name,
                        item_name or item_code,
                        _text(row.get(mapped.get("brand", ""), "")),
                        _text(row.get(mapped.get("item_description", ""), "")),
                        _text(row.get(mapped.get("category", ""), "")),
                        _number(row.get(mapped.get("qty", ""), 0)),
                        unit_name,
                        _text(row.get(mapped.get("po_reference", ""), "")),
                        _text(row.get(mapped.get("do_no", ""), "")),
                        supplier_name,
                        row_project_code,
                        _text(row.get(mapped.get("warehouse_location", ""), "")),
                        _text(row.get(mapped.get("remarks", ""), "")),
                    ),
                )
                imported_counts["stock_transactions"] += 1

        elif sheet_type == "items":
            for _, row in df.iterrows():
                item_code = _text(row.get(mapped.get("item_code", ""), ""))
                item_name = _text(row.get(mapped.get("item_name", ""), ""))
                if not item_code or not item_name:
                    continue
                unit_name = _text(row.get(mapped.get("unit_name", ""), ""))
                if unit_name:
                    db.execute("INSERT OR IGNORE INTO units (unit_name) VALUES (?)", (unit_name,))
                db.execute(
                    """
                    INSERT INTO items (item_code, item_name, brand, category, unit_name, minimum_stock, updated_at)
                    VALUES (?, ?, ?, ?, ?, ?, CURRENT_TIMESTAMP)
                    ON CONFLICT(item_code) DO UPDATE SET
                        item_name = excluded.item_name,
                        brand = excluded.brand,
                        category = excluded.category,
                        unit_name = excluded.unit_name,
                        minimum_stock = excluded.minimum_stock,
                        updated_at = CURRENT_TIMESTAMP
                    """,
                    (
                        item_code,
                        item_name,
                        _text(row.get(mapped.get("brand", ""), "")),
                        _text(row.get(mapped.get("category", ""), "")),
                        unit_name,
                        _number(row.get(mapped.get("minimum_stock", ""), 0)),
                    ),
                )
                imported_counts["items"] += 1

        elif sheet_type == "suppliers":
            for _, row in df.iterrows():
                supplier_name = _text(row.get(mapped.get("supplier_name", ""), ""))
                if not supplier_name:
                    continue
                db.execute(
                    """
                    INSERT INTO suppliers (name, contact, address, updated_at)
                    VALUES (?, ?, ?, CURRENT_TIMESTAMP)
                    ON CONFLICT(name) DO UPDATE SET
                        contact = excluded.contact,
                        address = excluded.address,
                        updated_at = CURRENT_TIMESTAMP
                    """,
                    (
                        supplier_name,
                        _text(row.get(mapped.get("contact", ""), "")),
                        _text(row.get(mapped.get("address", ""), "")),
                    ),
                )
                imported_counts["suppliers"] += 1

        elif sheet_type == "projects":
            for _, row in df.iterrows():
                row_project_code = _text(row.get(mapped.get("project_code", ""), ""))
                row_project_name = _text(row.get(mapped.get("project_name", ""), ""))
                if not row_project_code or not row_project_name:
                    continue
                db.execute(
                    """
                    INSERT INTO projects (project_code, project_name, status, updated_at)
                    VALUES (?, ?, ?, CURRENT_TIMESTAMP)
                    ON CONFLICT(project_code) DO UPDATE SET
                        project_name = excluded.project_name,
                        status = excluded.status,
                        updated_at = CURRENT_TIMESTAMP
                    """,
                    (
                        row_project_code,
                        row_project_name,
                        _text(row.get(mapped.get("status", ""), "")) or "Active",
                    ),
                )
                imported_counts["projects"] += 1

        elif sheet_type == "units":
            for _, row in df.iterrows():
                unit_name = _text(row.get(mapped.get("unit_name", ""), ""))
                if not unit_name:
                    continue
                db.execute("INSERT OR IGNORE INTO units (unit_name) VALUES (?)", (unit_name,))
                imported_counts["units"] += 1

        sheet_summaries.append(
            {"sheet_name": sheet_name, "sheet_type": sheet_type, "row_count": int(len(df))}
        )

    db.execute(
        """
        INSERT INTO import_batches (
            project_code, project_name, source_file, import_mode, po_rows, stock_rows,
            item_rows, supplier_rows, project_rows, unit_rows, sheet_summary
        )
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        """,
        (
            project_code,
            project_name,
            file_name,
            import_mode,
            imported_counts["purchase_orders"],
            imported_counts["stock_transactions"],
            imported_counts["items"],
            imported_counts["suppliers"],
            imported_counts["projects"],
            imported_counts["units"],
            json.dumps(sheet_summaries, ensure_ascii=False),
        ),
    )

    db.commit()
    return {
        "project_code": project_code,
        "project_name": project_name,
        "import_mode": import_mode,
        "counts": imported_counts,
        "sheets": sheet_summaries,
    }
