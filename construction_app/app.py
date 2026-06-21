from __future__ import annotations

import io
import json
from datetime import datetime, date
from urllib.parse import urlencode

from flask import Flask, jsonify, redirect, render_template, request, send_file, url_for

from construction_app.database import get_db, init_db
from construction_app.importers import import_operations_workbook
from construction_app.services import (
    analyze_costing_manual_rows,
    analyze_costing_file,
    build_manual_costing_workbook_buffer,
    make_csv_buffer,
    make_excel_buffer,
)
from costing_normalizer import build_normalized_workbook_bytes


app = Flask(__name__, template_folder="templates", static_folder="static")
app.config["MAX_CONTENT_LENGTH"] = 25 * 1024 * 1024

_initialized = False


@app.before_request
def ensure_initialized() -> None:
    global _initialized
    if not _initialized:
        init_db()
        _initialized = True


@app.context_processor
def inject_globals():
    return {
        "company_name": "PT Kresna Karya Teknologi",
        "system_name": "KTT Internal Web System",
    }


def _normalize_manual_costing_rows(rows: list[dict]) -> list[dict]:
    valid_rows = []
    for row in rows:
        deskripsi = str(row.get("deskripsi", "")).strip()
        kategori = str(row.get("kategori_asli", "")).strip()
        jenis = str(row.get("jenis", "")).strip() or "Material"
        if not deskripsi and not kategori:
            continue
        valid_rows.append(
            {
                "item_number": str(row.get("item_number", "")).strip(),
                "kategori_asli": kategori or "General",
                "sub_kategori": str(row.get("sub_kategori", "")).strip() or "-",
                "jenis": jenis,
                "deskripsi": deskripsi or kategori or "Item",
                "merk": str(row.get("merk", "")).strip() or "-",
                "referensi": str(row.get("referensi", "")).strip() or "-",
                "jumlah": float(row.get("jumlah", 0) or 0),
                "satuan": str(row.get("satuan", "")).strip() or "unit",
                "bp_unit": float(row.get("bp_unit", 0) or 0),
                "jumlah_actual": float(row.get("jumlah_actual", 0) or 0),
                "actual_unit": float(row.get("actual_unit", 0) or 0),
                "up_unit": float(row.get("up_unit", 0) or 0),
                "ket": str(row.get("ket", "")).strip() or "OK",
                "catatan": str(row.get("catatan", "")).strip() or "-",
                "tipe_item": str(row.get("tipe_item", "")).strip() or "Item Satuan",
                "paket_induk": str(row.get("paket_induk", "")).strip(),
            }
        )
    return valid_rows


def query_rows(sql: str, params: tuple | list = ()) -> list[dict]:
    db = get_db()
    rows = [dict(row) for row in db.execute(sql, params).fetchall()]
    db.close()
    return rows


def _delivery_eta_bucket(delivery_date_value: str, delivery_status: str) -> tuple[str, int | None]:
    delivery_text = str(delivery_date_value or "").strip()
    status = str(delivery_status or "").strip()
    if not delivery_text:
        return "Delivery date not set", None
    try:
        delivery_day = datetime.strptime(delivery_text, "%Y-%m-%d").date()
    except ValueError:
        return "Delivery date format invalid", None
    today = date.today()
    days = (delivery_day - today).days
    if status in {"Delivered", "Cancelled"}:
        return status, days
    if days < 0:
        return "Overdue", days
    if days == 0:
        return "Expected today", days
    if days <= 7:
        return "ETA within 7 days", days
    if days <= 14:
        return "ETA within 14 days", days
    return "ETA beyond 14 days", days


def execute_write(sql: str, params: tuple | list | dict = ()) -> None:
    db = get_db()
    db.execute(sql, params)
    db.commit()
    db.close()


def _validate_stock_transaction_payload(payload: dict) -> str | None:
    tx_type = str(payload.get("transaction_type", "")).strip().upper()
    project_code = str(payload.get("project_code", "")).strip()
    warehouse_location = str(payload.get("warehouse_location", "")).strip()
    item_code = str(payload.get("item_code", "")).strip()
    item_name = str(payload.get("item_name", "")).strip()
    qty = float(payload.get("qty", 0) or 0)
    if tx_type not in {"IN", "OUT", "ADJUSTMENT", "RETURN"}:
        return "Transaction type tidak valid."
    if not item_code and not item_name:
        return "Item code atau nama item wajib diisi."
    if qty <= 0:
        return "Qty harus lebih besar dari 0."
    if not warehouse_location:
        return "Lokasi gudang wajib diisi agar stok fisik bisa ditelusuri."
    if tx_type == "OUT" and not project_code:
        return "Goods OUT wajib memiliki project code agar pemakaian per project bisa dilacak."
    return None


def build_po_query(args) -> tuple[str, list]:
    sql = """
        SELECT *
        FROM purchase_orders
        WHERE 1=1
    """
    params: list = []

    supplier = args.get("supplier", "").strip()
    project = args.get("project", "").strip()
    status = args.get("status", "").strip()
    delivery_status = args.get("delivery_status", "").strip()
    date_from = args.get("date_from", "").strip()
    date_to = args.get("date_to", "").strip()
    search = args.get("search", "").strip()
    ids = args.get("ids", "").strip()

    if supplier and supplier != "all":
        sql += " AND supplier_name = ?"
        params.append(supplier)
    if project and project != "all":
        sql += " AND project_code = ?"
        params.append(project)
    if status and status != "all":
        sql += " AND po_status = ?"
        params.append(status)
    if delivery_status and delivery_status != "all":
        sql += " AND delivery_status = ?"
        params.append(delivery_status)
    if date_from:
        sql += " AND po_date >= ?"
        params.append(date_from)
    if date_to:
        sql += " AND po_date <= ?"
        params.append(date_to)
    if ids:
        clean_ids = [int(value) for value in ids.split(",") if value.strip().isdigit()]
        if clean_ids:
            placeholders = ",".join(["?"] * len(clean_ids))
            sql += f" AND id IN ({placeholders})"
            params.extend(clean_ids)
    if search:
        sql += """
            AND (
                document_no LIKE ?
                OR item_description LIKE ?
                OR supplier_name LIKE ?
                OR project_name LIKE ?
            )
        """
        keyword = f"%{search}%"
        params.extend([keyword, keyword, keyword, keyword])

    sort = args.get("sort", "created_at")
    order = args.get("order", "desc").lower()
    allowed_sort = {
        "document_no",
        "po_date",
        "delivery_date",
        "supplier_name",
        "project_name",
        "total_price",
        "po_status",
        "delivery_status",
        "created_at",
    }
    if sort not in allowed_sort:
        sort = "created_at"
    sql += f" ORDER BY {sort} {'DESC' if order == 'desc' else 'ASC'}"
    return sql, params


def build_stock_query(args) -> tuple[str, list]:
    sql = """
        SELECT *
        FROM stock_transactions
        WHERE 1=1
    """
    params: list = []

    tx_type = args.get("type", "").strip()
    item_code = args.get("item", "").strip()
    project = args.get("project", "").strip()
    supplier = args.get("supplier", "").strip()
    date_from = args.get("date_from", "").strip()
    date_to = args.get("date_to", "").strip()
    search = args.get("search", "").strip()

    if tx_type and tx_type != "all":
        sql += " AND transaction_type = ?"
        params.append(tx_type)
    if item_code and item_code != "all":
        sql += " AND item_code = ?"
        params.append(item_code)
    if project and project != "all":
        sql += " AND project_code = ?"
        params.append(project)
    if supplier and supplier != "all":
        sql += " AND supplier_name = ?"
        params.append(supplier)
    if date_from:
        sql += " AND transaction_date >= ?"
        params.append(date_from)
    if date_to:
        sql += " AND transaction_date <= ?"
        params.append(date_to)
    if search:
        sql += """
            AND (
                item_code LIKE ?
                OR item_name LIKE ?
                OR po_reference LIKE ?
                OR warehouse_location LIKE ?
            )
        """
        keyword = f"%{search}%"
        params.extend([keyword, keyword, keyword, keyword])

    sort = args.get("sort", "transaction_date")
    order = args.get("order", "desc").lower()
    allowed_sort = {
        "transaction_date",
        "transaction_type",
        "item_name",
        "qty",
        "supplier_name",
        "project_code",
        "created_at",
    }
    if sort not in allowed_sort:
        sort = "transaction_date"
    sql += f" ORDER BY {sort} {'DESC' if order == 'desc' else 'ASC'}, transaction_time {'DESC' if order == 'desc' else 'ASC'}"
    return sql, params


def get_stock_summary_rows(args=None) -> list[dict]:
    args = args or {}
    db = get_db()
    rows = [
        dict(row)
        for row in db.execute(
            """
            SELECT
                item_code,
                item_name,
                brand,
                category,
                unit_name,
                warehouse_location,
                GROUP_CONCAT(DISTINCT NULLIF(TRIM(supplier_name), '')) AS supplier_name,
                SUM(CASE WHEN transaction_type IN ('IN', 'RETURN') THEN qty ELSE 0 END) AS total_in,
                SUM(CASE WHEN transaction_type = 'OUT' THEN qty ELSE 0 END) AS total_out,
                SUM(CASE WHEN transaction_type = 'ADJUSTMENT' THEN qty ELSE 0 END) AS total_adjustment,
                SUM(
                    CASE
                        WHEN transaction_type IN ('IN', 'RETURN') THEN qty
                        WHEN transaction_type = 'OUT' THEN -qty
                        WHEN transaction_type = 'ADJUSTMENT' THEN qty
                        ELSE 0
                    END
                ) AS stock_balance
            FROM stock_transactions
            GROUP BY item_code, item_name, brand, category, unit_name, warehouse_location
            ORDER BY item_name, warehouse_location
            """
        ).fetchall()
    ]
    min_stock_map = {
        row["item_code"]: float(row["minimum_stock"] or 0)
        for row in db.execute("SELECT item_code, minimum_stock FROM items").fetchall()
    }
    preferred_supplier_map = {
        row["item_code"]: str(row["preferred_supplier"] or "").strip()
        for row in db.execute("SELECT item_code, preferred_supplier FROM items").fetchall()
    }
    project = str(args.get("project", "")).strip()
    relevant_pairs: set[tuple[str, str]] | None = None
    if project and project != "all":
        relevant_pairs = {
            (
                str(row["item_code"] or "").strip(),
                str(row["warehouse_location"] or "").strip(),
            )
            for row in db.execute(
                """
                SELECT DISTINCT item_code, warehouse_location
                FROM stock_transactions
                WHERE project_code = ?
                """,
                (project,),
            ).fetchall()
        }
    db.close()

    search = str(args.get("search", "")).strip().lower()
    status = str(args.get("status", "")).strip().lower()
    location = str(args.get("location", "")).strip()

    result: list[dict] = []
    for row in rows:
        row["minimum_stock"] = min_stock_map.get(row["item_code"], 0)
        supplier_name = str(row.get("supplier_name") or "").strip()
        row["supplier_name"] = supplier_name or preferred_supplier_map.get(row.get("item_code"), "") or "-"
        row["low_stock"] = float(row["stock_balance"] or 0) < float(row["minimum_stock"] or 0)
        row["alert_status"] = "Below Minimum" if row["low_stock"] else "Stock OK"
        haystack = " ".join(
            [
                str(row.get("item_code", "")),
                str(row.get("item_name", "")),
                str(row.get("brand", "")),
                str(row.get("category", "")),
                str(row.get("warehouse_location", "")),
            ]
        ).lower()
        if relevant_pairs is not None:
            current_pair = (
                str(row.get("item_code", "") or "").strip(),
                str(row.get("warehouse_location", "") or "").strip(),
            )
            if not relevant_pairs or current_pair not in relevant_pairs:
                continue
        if search and search not in haystack:
            continue
        if location and location != "all" and row.get("warehouse_location") != location:
            continue
        if status == "low" and not row["low_stock"]:
            continue
        if status == "ok" and row["low_stock"]:
            continue
        result.append(row)
    return result


def get_project_usage_rows(args=None) -> list[dict]:
    args = args or {}
    db = get_db()
    project_filter = str(args.get("project", "")).strip()
    rows = [
        dict(row)
        for row in db.execute(
            """
            SELECT
                st.project_code,
                COALESCE(p.project_name, st.project_code) AS project_name,
                st.item_code,
                st.item_name,
                st.brand,
                st.category,
                st.unit_name,
                st.warehouse_location,
                SUM(CASE WHEN st.transaction_type = 'OUT' THEN st.qty ELSE 0 END) AS total_out,
                SUM(CASE WHEN st.transaction_type = 'RETURN' THEN st.qty ELSE 0 END) AS total_return,
                SUM(CASE WHEN st.transaction_type = 'OUT' THEN st.qty WHEN st.transaction_type = 'RETURN' THEN -st.qty ELSE 0 END) AS net_usage
            FROM stock_transactions st
            LEFT JOIN projects p ON p.project_code = st.project_code
            WHERE st.project_code IS NOT NULL
              AND TRIM(st.project_code) != ''
              AND (? = '' OR ? = 'all' OR st.project_code = ?)
            GROUP BY st.project_code, p.project_name, st.item_code, st.item_name, st.brand, st.category, st.unit_name, st.warehouse_location
            ORDER BY st.project_code, st.item_name
            """,
            (project_filter, project_filter, project_filter),
        ).fetchall()
    ]
    db.close()

    search = str(args.get("search", "")).strip().lower()
    result: list[dict] = []
    for row in rows:
        haystack = " ".join(
            [
                str(row.get("project_code", "")),
                str(row.get("project_name", "")),
                str(row.get("item_code", "")),
                str(row.get("item_name", "")),
                str(row.get("category", "")),
            ]
        ).lower()
        if search and search not in haystack:
            continue
        result.append(row)
    return result


def get_master_options() -> dict:
    db = get_db()
    suppliers = [row["name"] for row in db.execute("SELECT name FROM suppliers ORDER BY name").fetchall()]
    projects = [dict(row) for row in db.execute("SELECT project_code, project_name, status FROM projects ORDER BY project_name").fetchall()]
    items = [dict(row) for row in db.execute("SELECT item_code, item_name, brand, category, unit_name, preferred_supplier, minimum_stock FROM items ORDER BY item_name").fetchall()]
    units = [row["unit_name"] for row in db.execute("SELECT unit_name FROM units ORDER BY unit_name").fetchall()]
    db.close()
    return {
        "suppliers": suppliers,
        "projects": projects,
        "items": items,
        "units": units,
    }


def get_manual_costing_rows(project_code: str) -> list[dict]:
    if not project_code:
        return []
    return query_rows(
        """
        SELECT
            id,
            row_order,
            item_number,
            kategori_asli,
            sub_kategori,
            jenis,
            deskripsi,
            merk,
            referensi,
            jumlah,
            satuan,
            bp_unit,
            jumlah_actual,
            actual_unit,
            up_unit,
            ket,
            catatan,
            tipe_item,
            paket_induk
        FROM costing_manual_rows
        WHERE project_code = ?
        ORDER BY row_order ASC, id ASC
        """,
        (project_code,),
    )


def upsert_manual_costing_snapshot(
    db,
    project_code: str,
    project_name: str,
    project_status: str,
    rows: list[dict],
) -> tuple[dict, list[dict]]:
    db.execute(
        """
        INSERT INTO projects (project_code, project_name, status, updated_at)
        VALUES (?, ?, ?, CURRENT_TIMESTAMP)
        ON CONFLICT(project_code) DO UPDATE SET
            project_name = excluded.project_name,
            status = excluded.status,
            updated_at = CURRENT_TIMESTAMP
        """,
        (project_code, project_name, project_status),
    )
    db.execute("DELETE FROM costing_manual_rows WHERE project_code = ?", (project_code,))
    insert_sql = """
        INSERT INTO costing_manual_rows (
            project_code, row_order, item_number, kategori_asli, sub_kategori, jenis, deskripsi, merk,
            referensi, jumlah, satuan, bp_unit, jumlah_actual, actual_unit, up_unit, ket,
            catatan, tipe_item, paket_induk, updated_at
        )
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, CURRENT_TIMESTAMP)
    """
    for index, row in enumerate(rows, start=1):
        db.execute(
            insert_sql,
            (
                project_code,
                index,
                row.get("item_number"),
                row.get("kategori_asli"),
                row.get("sub_kategori"),
                row.get("jenis"),
                row.get("deskripsi"),
                row.get("merk"),
                row.get("referensi"),
                float(row.get("jumlah", 0) or 0),
                row.get("satuan"),
                float(row.get("bp_unit", 0) or 0),
                float(row.get("jumlah_actual", 0) or 0),
                float(row.get("actual_unit", 0) or 0),
                float(row.get("up_unit", 0) or 0),
                row.get("ket"),
                row.get("catatan"),
                row.get("tipe_item"),
                row.get("paket_induk"),
            ),
        )

    payload, preview_rows = analyze_costing_manual_rows(project_code, project_name, rows)
    db.execute(
        """
        INSERT INTO costing_snapshots (
            project_code, project_name, source_file, payload_json, has_package, updated_at
        )
        VALUES (?, ?, ?, ?, ?, CURRENT_TIMESTAMP)
        ON CONFLICT(project_code) DO UPDATE SET
            project_name = excluded.project_name,
            source_file = excluded.source_file,
            payload_json = excluded.payload_json,
            has_package = excluded.has_package,
            updated_at = CURRENT_TIMESTAMP
        """,
        (
            project_code,
            project_name,
            "Manual Costing Entry",
            json.dumps(payload, ensure_ascii=False),
            1 if payload.get("narrative", {}).get("package_mode") else 0,
        ),
    )
    return payload, preview_rows


@app.route("/")
def home():
    return redirect(url_for("costing_dashboard"))


@app.route("/costing-dashboard")
def costing_dashboard():
    return render_template("costing_dashboard.html", page_id="costing")


@app.route("/operations/dashboard")
def operations_dashboard():
    return render_template("operations_dashboard.html", page_id="operations_dashboard")


@app.route("/operations/import")
def operations_import():
    return render_template("operations_import.html", page_id="operations_import")


@app.route("/purchase-orders")
def purchase_orders():
    return render_template("purchase_orders.html", page_id="purchase_orders")


@app.route("/inventory/transactions")
def inventory_transactions():
    return render_template("inventory_transactions.html", page_id="inventory_transactions")


@app.route("/inventory/summary")
def inventory_summary():
    return render_template("inventory_summary.html", page_id="inventory_summary")


@app.route("/master-data")
def master_data():
    return render_template("master_data.html", page_id="master_data")


@app.route("/api/server-time")
def api_server_time():
    return jsonify({"server_time": datetime.now().isoformat()})


@app.route("/api/system/snapshot")
def api_system_snapshot():
    db = get_db()
    po_sig = db.execute(
        """
        SELECT
            COALESCE(MAX(updated_at), '') AS max_updated_at,
            COUNT(*) AS row_count
        FROM purchase_orders
        """
    ).fetchone()
    stock_sig = db.execute(
        """
        SELECT
            COALESCE(MAX(updated_at), '') AS max_updated_at,
            COUNT(*) AS row_count
        FROM stock_transactions
        """
    ).fetchone()
    item_sig = db.execute(
        """
        SELECT
            COALESCE(MAX(updated_at), '') AS max_updated_at,
            COUNT(*) AS row_count
        FROM items
        """
    ).fetchone()
    supplier_sig = db.execute(
        """
        SELECT
            COALESCE(MAX(updated_at), '') AS max_updated_at,
            COUNT(*) AS row_count
        FROM suppliers
        """
    ).fetchone()
    project_sig = db.execute(
        """
        SELECT
            COALESCE(MAX(updated_at), '') AS max_updated_at,
            COUNT(*) AS row_count
        FROM projects
        """
    ).fetchone()
    unit_sig = db.execute(
        """
        SELECT
            COALESCE(MAX(id), 0) AS last_id,
            COUNT(*) AS row_count
        FROM units
        """
    ).fetchone()
    import_sig = db.execute(
        """
        SELECT
            COALESCE(MAX(created_at), '') AS max_created_at,
            COUNT(*) AS row_count
        FROM import_batches
        """
    ).fetchone()
    costing_sig = db.execute(
        """
        SELECT
            COALESCE(MAX(updated_at), '') AS max_updated_at,
            COUNT(*) AS row_count
        FROM costing_snapshots
        """
    ).fetchone()
    costing_manual_sig = db.execute(
        """
        SELECT
            COALESCE(MAX(updated_at), '') AS max_updated_at,
            COUNT(*) AS row_count
        FROM costing_manual_rows
        """
    ).fetchone()
    db.close()

    return jsonify(
        {
            "generated_at": datetime.now().isoformat(),
            "signatures": {
                "purchase_orders": f"{po_sig['max_updated_at']}|{po_sig['row_count']}",
                "stock_transactions": f"{stock_sig['max_updated_at']}|{stock_sig['row_count']}",
                "items": f"{item_sig['max_updated_at']}|{item_sig['row_count']}",
                "suppliers": f"{supplier_sig['max_updated_at']}|{supplier_sig['row_count']}",
                "projects": f"{project_sig['max_updated_at']}|{project_sig['row_count']}",
                "units": f"{unit_sig['last_id']}|{unit_sig['row_count']}",
                "import_batches": f"{import_sig['max_created_at']}|{import_sig['row_count']}",
                "costing_snapshots": f"{costing_sig['max_updated_at']}|{costing_sig['row_count']}",
                "costing_manual_rows": f"{costing_manual_sig['max_updated_at']}|{costing_manual_sig['row_count']}",
            },
        }
    )


@app.route("/api/costing/analyze", methods=["POST"])
def api_costing_analyze():
    if "file" not in request.files:
        return jsonify({"ok": False, "error": "File belum dipilih."}), 400
    uploaded = request.files["file"]
    if not uploaded or not uploaded.filename:
        return jsonify({"ok": False, "error": "File belum dipilih."}), 400
    try:
        payload = analyze_costing_file(uploaded.filename, uploaded.read())
        return jsonify({"ok": True, "payload": payload})
    except Exception as exc:
        return jsonify({"ok": False, "error": str(exc)}), 400


@app.route("/api/costing/normalize", methods=["POST"])
def api_costing_normalize():
    if "file" not in request.files:
        return jsonify({"ok": False, "error": "File belum dipilih."}), 400
    uploaded = request.files["file"]
    if not uploaded or not uploaded.filename:
        return jsonify({"ok": False, "error": "File belum dipilih."}), 400
    try:
        source_name = uploaded.filename
        workbook_bytes = build_normalized_workbook_bytes(uploaded.read(), source_name)
        output_name = f"{source_name.rsplit('.', 1)[0]}_Normalized.xlsx"
        return send_file(
            io.BytesIO(workbook_bytes),
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            as_attachment=True,
            download_name=output_name,
        )
    except Exception as exc:
        return jsonify({"ok": False, "error": str(exc)}), 400


@app.route("/api/dashboard")
def api_operations_dashboard():
    db = get_db()
    project = request.args.get("project", "").strip()
    project_params = ()
    project_clause = ""
    if project and project != "all":
        project_clause = " AND project_code = ?"
        project_params = (project,)
    total_active_po = db.execute(
        f"""
        SELECT COALESCE(SUM(total_price), 0)
        FROM purchase_orders
        WHERE po_status IN ('Draft', 'Issued', 'Partial Delivery'){project_clause}
        """,
        project_params,
    ).fetchone()[0]
    if project and project != "all":
        running_projects = db.execute(
            "SELECT COUNT(*) FROM projects WHERE project_code = ? AND status IN ('Active', 'On Hold')",
            (project,),
        ).fetchone()[0]
    else:
        running_projects = db.execute(
            "SELECT COUNT(*) FROM projects WHERE status IN ('Active', 'On Hold')"
        ).fetchone()[0]
    monthly_trend = [
        dict(row)
        for row in db.execute(
            f"""
            SELECT substr(po_date, 1, 7) AS month, SUM(total_price) AS total
            FROM purchase_orders
            WHERE po_date IS NOT NULL AND po_status != 'Cancelled'{project_clause}
            GROUP BY substr(po_date, 1, 7)
            ORDER BY month
            """,
            project_params,
        ).fetchall()
    ]
    by_project = [
        dict(row)
        for row in db.execute(
            f"""
            SELECT project_name, SUM(total_price) AS total
            FROM purchase_orders
            WHERE po_status != 'Cancelled'{project_clause}
            GROUP BY project_name
            ORDER BY total DESC
            """,
            project_params,
        ).fetchall()
    ]
    recent_po = [
        dict(row)
        for row in db.execute(
            f"""
            SELECT document_no, supplier_name, project_name, total_price, po_status, po_date, delivery_date, delivery_status
            FROM purchase_orders
            WHERE 1=1 {project_clause}
            ORDER BY created_at DESC
            LIMIT 8
            """,
            project_params,
        ).fetchall()
    ]
    eta_rows = [
        dict(row)
        for row in db.execute(
            f"""
            SELECT document_no, supplier_name, project_name, delivery_date, delivery_status, po_status, total_price
            FROM purchase_orders
            WHERE po_status != 'Cancelled' AND delivery_status != 'Delivered' {project_clause}
            ORDER BY delivery_date ASC, created_at DESC
            LIMIT 20
            """,
            project_params,
        ).fetchall()
    ]
    projects = [dict(row) for row in db.execute("SELECT project_code, project_name, status FROM projects ORDER BY project_name").fetchall()]
    db.close()

    stock_summary = get_stock_summary_rows({"project": project})
    total_stock = sum(float(row.get("stock_balance", 0) or 0) for row in stock_summary)
    low_stock_count = sum(1 for row in stock_summary if row.get("low_stock"))
    eta_summary = {
        "overdue": 0,
        "next_7_days": 0,
        "next_14_days": 0,
        "beyond_14_days": 0,
    }
    upcoming_deliveries: list[dict] = []
    for row in eta_rows:
        eta_label, eta_days = _delivery_eta_bucket(row.get("delivery_date", ""), row.get("delivery_status", ""))
        row["eta_label"] = eta_label
        row["eta_days"] = eta_days
        if eta_label == "Overdue":
            eta_summary["overdue"] += 1
        elif eta_label == "ETA within 7 days" or eta_label == "Expected today":
            eta_summary["next_7_days"] += 1
        elif eta_label == "ETA within 14 days":
            eta_summary["next_14_days"] += 1
        elif eta_label == "ETA beyond 14 days":
            eta_summary["beyond_14_days"] += 1
        upcoming_deliveries.append(row)

    return jsonify(
        {
            "kpis": {
                "total_active_po": total_active_po,
                "total_stock": total_stock,
                "running_projects": running_projects,
                "low_stock_count": low_stock_count,
            },
            "monthly_trend": monthly_trend,
            "by_project": by_project,
            "recent_po": recent_po,
            "low_stock_items": [row for row in stock_summary if row.get("low_stock")][:8],
            "eta_summary": eta_summary,
            "upcoming_deliveries": upcoming_deliveries[:8],
            "projects": projects,
            "active_project": project or "all",
        }
    )


@app.route("/api/po", methods=["GET"])
def api_get_po():
    sql, params = build_po_query(request.args)
    rows = query_rows(sql, tuple(params))
    options = get_master_options()
    return jsonify(
        {
            "data": rows,
            "suppliers": options["suppliers"],
            "projects": options["projects"],
            "units": options["units"],
        }
    )


@app.route("/api/po", methods=["POST"])
def api_add_po():
    payload = request.get_json(force=True)
    qty = float(payload.get("qty", 0) or 0)
    unit_price = float(payload.get("unit_price", 0) or 0)
    total_price = qty * unit_price
    execute_write(
        """
        INSERT INTO purchase_orders (
            document_no, document_type, po_date, delivery_date, delivery_status, supplier_name,
            project_code, project_name, brand, item_description, qty, unit_name,
            unit_price, total_price, do_no, payment_terms, po_status, remarks, updated_at
        )
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, CURRENT_TIMESTAMP)
        """,
        (
            payload.get("document_no"),
            payload.get("document_type"),
            payload.get("po_date"),
            payload.get("delivery_date"),
            payload.get("delivery_status") or "Scheduled",
            payload.get("supplier_name"),
            payload.get("project_code"),
            payload.get("project_name"),
            payload.get("brand"),
            payload.get("item_description"),
            qty,
            payload.get("unit_name"),
            unit_price,
            total_price,
            payload.get("do_no"),
            payload.get("payment_terms"),
            payload.get("po_status"),
            payload.get("remarks"),
        ),
    )
    return jsonify({"ok": True})


@app.route("/api/po/bulk-status", methods=["POST"])
def api_bulk_update_po_status():
    payload = request.get_json(force=True)
    ids = payload.get("ids", [])
    new_status = str(payload.get("po_status", "")).strip()
    allowed_status = {"Draft", "Issued", "Partial Delivery", "Completed", "Cancelled"}
    if not ids or new_status not in allowed_status:
        return jsonify({"ok": False, "error": "Invalid bulk update payload."}), 400

    clean_ids = [int(value) for value in ids if str(value).strip().isdigit()]
    if not clean_ids:
        return jsonify({"ok": False, "error": "No valid PO ids were provided."}), 400

    db = get_db()
    placeholders = ",".join(["?"] * len(clean_ids))
    db.execute(
        f"""
        UPDATE purchase_orders
        SET po_status = ?, updated_at = CURRENT_TIMESTAMP
        WHERE id IN ({placeholders})
        """,
        [new_status, *clean_ids],
    )
    db.commit()
    db.close()
    return jsonify({"ok": True, "updated_count": len(clean_ids), "po_status": new_status})


@app.route("/api/po/bulk-delete", methods=["POST"])
def api_bulk_delete_po():
    payload = request.get_json(force=True)
    ids = payload.get("ids", [])
    clean_ids = [int(value) for value in ids if str(value).strip().isdigit()]
    if not clean_ids:
        return jsonify({"ok": False, "error": "No valid PO ids were provided."}), 400

    db = get_db()
    placeholders = ",".join(["?"] * len(clean_ids))
    db.execute(f"DELETE FROM purchase_orders WHERE id IN ({placeholders})", clean_ids)
    db.commit()
    db.close()
    return jsonify({"ok": True, "deleted_count": len(clean_ids)})


@app.route("/api/po/bulk-assign", methods=["POST"])
def api_bulk_assign_po():
    payload = request.get_json(force=True)
    ids = payload.get("ids", [])
    clean_ids = [int(value) for value in ids if str(value).strip().isdigit()]
    supplier_name = str(payload.get("supplier_name", "")).strip()
    project_code = str(payload.get("project_code", "")).strip()
    project_name = str(payload.get("project_name", "")).strip()
    if not clean_ids:
        return jsonify({"ok": False, "error": "No valid PO ids were provided."}), 400
    if not supplier_name and not project_code:
        return jsonify({"ok": False, "error": "Choose a supplier or project first."}), 400

    set_parts = []
    params: list = []
    if supplier_name:
        set_parts.append("supplier_name = ?")
        params.append(supplier_name)
    if project_code:
        set_parts.append("project_code = ?")
        params.append(project_code)
        set_parts.append("project_name = ?")
        params.append(project_name)
    set_parts.append("updated_at = CURRENT_TIMESTAMP")
    placeholders = ",".join(["?"] * len(clean_ids))

    db = get_db()
    db.execute(
        f"""
        UPDATE purchase_orders
        SET {", ".join(set_parts)}
        WHERE id IN ({placeholders})
        """,
        [*params, *clean_ids],
    )
    db.commit()
    db.close()
    return jsonify(
        {
            "ok": True,
            "updated_count": len(clean_ids),
            "supplier_name": supplier_name,
            "project_code": project_code,
            "project_name": project_name,
        }
    )


@app.route("/api/po/bulk-delivery-status", methods=["POST"])
def api_bulk_delivery_status_po():
    payload = request.get_json(force=True)
    ids = payload.get("ids", [])
    clean_ids = [int(value) for value in ids if str(value).strip().isdigit()]
    new_status = str(payload.get("delivery_status", "")).strip()
    allowed_status = {
        "Scheduled",
        "On Delivery",
        "Partial Delivery",
        "Delivered",
        "Delayed",
        "Cancelled",
    }
    if not clean_ids or new_status not in allowed_status:
        return jsonify({"ok": False, "error": "Invalid delivery status update payload."}), 400

    db = get_db()
    placeholders = ",".join(["?"] * len(clean_ids))
    db.execute(
        f"""
        UPDATE purchase_orders
        SET delivery_status = ?, updated_at = CURRENT_TIMESTAMP
        WHERE id IN ({placeholders})
        """,
        [new_status, *clean_ids],
    )
    db.commit()
    db.close()
    return jsonify({"ok": True, "updated_count": len(clean_ids), "delivery_status": new_status})


@app.route("/api/po/<int:po_id>", methods=["PUT"])
def api_update_po(po_id: int):
    payload = request.get_json(force=True)
    qty = float(payload.get("qty", 0) or 0)
    unit_price = float(payload.get("unit_price", 0) or 0)
    total_price = qty * unit_price
    execute_write(
        """
        UPDATE purchase_orders
        SET
            document_no = ?,
            document_type = ?,
            po_date = ?,
            delivery_date = ?,
            delivery_status = ?,
            supplier_name = ?,
            project_code = ?,
            project_name = ?,
            brand = ?,
            item_description = ?,
            qty = ?,
            unit_name = ?,
            unit_price = ?,
            total_price = ?,
            do_no = ?,
            payment_terms = ?,
            po_status = ?,
            remarks = ?,
            updated_at = CURRENT_TIMESTAMP
        WHERE id = ?
        """,
        (
            payload.get("document_no"),
            payload.get("document_type"),
            payload.get("po_date"),
            payload.get("delivery_date"),
            payload.get("delivery_status") or "Scheduled",
            payload.get("supplier_name"),
            payload.get("project_code"),
            payload.get("project_name"),
            payload.get("brand"),
            payload.get("item_description"),
            qty,
            payload.get("unit_name"),
            unit_price,
            total_price,
            payload.get("do_no"),
            payload.get("payment_terms"),
            payload.get("po_status"),
            payload.get("remarks"),
            po_id,
        ),
    )
    return jsonify({"ok": True})


@app.route("/api/po/<int:po_id>", methods=["DELETE"])
def api_delete_po(po_id: int):
    execute_write("DELETE FROM purchase_orders WHERE id = ?", (po_id,))
    return jsonify({"ok": True})


@app.route("/api/stock-transactions", methods=["GET"])
def api_get_stock_transactions():
    sql, params = build_stock_query(request.args)
    rows = query_rows(sql, tuple(params))
    options = get_master_options()
    return jsonify(
        {
            "data": rows,
            "items": options["items"],
            "suppliers": options["suppliers"],
            "projects": options["projects"],
            "units": options["units"],
        }
    )


@app.route("/api/stock-transactions", methods=["POST"])
def api_add_stock_transaction():
    payload = request.get_json(force=True)
    error = _validate_stock_transaction_payload(payload)
    if error:
        return jsonify({"ok": False, "error": error}), 400
    execute_write(
        """
        INSERT INTO stock_transactions (
            transaction_date, transaction_time, transaction_type, item_code, item_name,
            brand, item_description, category, qty, unit_name, po_reference, do_no,
            supplier_name, project_code, warehouse_location, remarks, updated_at
        )
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, CURRENT_TIMESTAMP)
        """,
        (
            payload.get("transaction_date"),
            payload.get("transaction_time"),
            payload.get("transaction_type"),
            payload.get("item_code"),
            payload.get("item_name"),
            payload.get("brand"),
            payload.get("item_description"),
            payload.get("category"),
            float(payload.get("qty", 0) or 0),
            payload.get("unit_name"),
            payload.get("po_reference"),
            payload.get("do_no"),
            payload.get("supplier_name"),
            payload.get("project_code"),
            payload.get("warehouse_location"),
            payload.get("remarks"),
        ),
    )
    return jsonify({"ok": True})


@app.route("/api/stock-transactions/<int:tx_id>", methods=["PUT"])
def api_update_stock_transaction(tx_id: int):
    payload = request.get_json(force=True)
    error = _validate_stock_transaction_payload(payload)
    if error:
        return jsonify({"ok": False, "error": error}), 400
    execute_write(
        """
        UPDATE stock_transactions
        SET
            transaction_date = ?,
            transaction_time = ?,
            transaction_type = ?,
            item_code = ?,
            item_name = ?,
            brand = ?,
            item_description = ?,
            category = ?,
            qty = ?,
            unit_name = ?,
            po_reference = ?,
            do_no = ?,
            supplier_name = ?,
            project_code = ?,
            warehouse_location = ?,
            remarks = ?,
            updated_at = CURRENT_TIMESTAMP
        WHERE id = ?
        """,
        (
            payload.get("transaction_date"),
            payload.get("transaction_time"),
            payload.get("transaction_type"),
            payload.get("item_code"),
            payload.get("item_name"),
            payload.get("brand"),
            payload.get("item_description"),
            payload.get("category"),
            float(payload.get("qty", 0) or 0),
            payload.get("unit_name"),
            payload.get("po_reference"),
            payload.get("do_no"),
            payload.get("supplier_name"),
            payload.get("project_code"),
            payload.get("warehouse_location"),
            payload.get("remarks"),
            tx_id,
        ),
    )
    return jsonify({"ok": True})


@app.route("/api/stock-transactions/<int:tx_id>", methods=["DELETE"])
def api_delete_stock_transaction(tx_id: int):
    execute_write("DELETE FROM stock_transactions WHERE id = ?", (tx_id,))
    return jsonify({"ok": True})


@app.route("/api/stock-summary")
def api_stock_summary():
    rows = get_stock_summary_rows(request.args)
    locations = sorted({row.get("warehouse_location") for row in rows if row.get("warehouse_location")})
    projects = get_master_options()["projects"]
    return jsonify({"data": rows, "locations": locations, "projects": projects})


@app.route("/api/project-usage")
def api_project_usage():
    rows = get_project_usage_rows(request.args)
    projects = get_master_options()["projects"]
    return jsonify({"data": rows, "projects": projects})


@app.route("/api/master/items", methods=["GET", "POST", "PUT", "DELETE"])
def api_master_items():
    if request.method == "GET":
        options = get_master_options()
        return jsonify({"data": options["items"], "units": options["units"], "suppliers": options["suppliers"]})

    payload = request.get_json(force=True)
    if request.method == "POST":
        execute_write(
            """
            INSERT INTO items (item_code, item_name, brand, category, unit_name, preferred_supplier, minimum_stock, updated_at)
            VALUES (?, ?, ?, ?, ?, ?, ?, CURRENT_TIMESTAMP)
            """,
            (
                payload.get("item_code"),
                payload.get("item_name"),
                payload.get("brand"),
                payload.get("category"),
                payload.get("unit_name"),
                payload.get("preferred_supplier"),
                float(payload.get("minimum_stock", 0) or 0),
            ),
        )
    elif request.method == "PUT":
        execute_write(
            """
            UPDATE items
            SET item_code = ?, item_name = ?, brand = ?, category = ?, unit_name = ?,
                preferred_supplier = ?, minimum_stock = ?, updated_at = CURRENT_TIMESTAMP
            WHERE id = ?
            """,
            (
                payload.get("item_code"),
                payload.get("item_name"),
                payload.get("brand"),
                payload.get("category"),
                payload.get("unit_name"),
                payload.get("preferred_supplier"),
                float(payload.get("minimum_stock", 0) or 0),
                payload.get("id"),
            ),
        )
    else:
        execute_write("DELETE FROM items WHERE id = ?", (payload.get("id"),))
    return jsonify({"ok": True})


@app.route("/api/master/suppliers", methods=["GET", "POST", "PUT", "DELETE"])
def api_master_suppliers():
    if request.method == "GET":
        rows = query_rows("SELECT * FROM suppliers ORDER BY name")
        return jsonify({"data": rows})

    payload = request.get_json(force=True)
    if request.method == "POST":
        execute_write(
            """
            INSERT INTO suppliers (name, contact, address, updated_at)
            VALUES (?, ?, ?, CURRENT_TIMESTAMP)
            """,
            (
                payload.get("name"),
                payload.get("contact"),
                payload.get("address"),
            ),
        )
    elif request.method == "PUT":
        execute_write(
            """
            UPDATE suppliers
            SET name = ?, contact = ?, address = ?, updated_at = CURRENT_TIMESTAMP
            WHERE id = ?
            """,
            (
                payload.get("name"),
                payload.get("contact"),
                payload.get("address"),
                payload.get("id"),
            ),
        )
    else:
        execute_write("DELETE FROM suppliers WHERE id = ?", (payload.get("id"),))
    return jsonify({"ok": True})


@app.route("/api/master/projects", methods=["GET", "POST", "PUT", "DELETE"])
def api_master_projects():
    if request.method == "GET":
        rows = query_rows("SELECT * FROM projects ORDER BY project_name")
        return jsonify({"data": rows})

    payload = request.get_json(force=True)
    if request.method == "POST":
        execute_write(
            """
            INSERT INTO projects (project_code, project_name, status, updated_at)
            VALUES (?, ?, ?, CURRENT_TIMESTAMP)
            """,
            (
                payload.get("project_code"),
                payload.get("project_name"),
                payload.get("status"),
            ),
        )
    elif request.method == "PUT":
        execute_write(
            """
            UPDATE projects
            SET project_code = ?, project_name = ?, status = ?, updated_at = CURRENT_TIMESTAMP
            WHERE id = ?
            """,
            (
                payload.get("project_code"),
                payload.get("project_name"),
                payload.get("status"),
                payload.get("id"),
            ),
        )
    else:
        execute_write("DELETE FROM projects WHERE id = ?", (payload.get("id"),))
    return jsonify({"ok": True})


@app.route("/api/master/units", methods=["GET", "POST", "DELETE"])
def api_master_units():
    if request.method == "GET":
        rows = query_rows("SELECT * FROM units ORDER BY unit_name")
        return jsonify({"data": rows})

    payload = request.get_json(force=True)
    if request.method == "POST":
        execute_write("INSERT OR IGNORE INTO units (unit_name) VALUES (?)", (payload.get("unit_name"),))
    else:
        execute_write("DELETE FROM units WHERE id = ?", (payload.get("id"),))
    return jsonify({"ok": True})


@app.route("/api/import/meta")
def api_import_meta():
    options = get_master_options()
    history = query_rows(
        """
        SELECT *
        FROM import_batches
        ORDER BY created_at DESC, id DESC
        LIMIT 20
        """
    )
    snapshots = query_rows(
        """
        SELECT project_code, project_name, source_file, has_package, updated_at
        FROM costing_snapshots
        ORDER BY updated_at DESC, id DESC
        """
    )
    return jsonify({"projects": options["projects"], "history": history, "costing_snapshots": snapshots})


@app.route("/api/import/operations-workbook", methods=["POST"])
def api_import_operations_workbook():
    if "file" not in request.files:
        return jsonify({"ok": False, "error": "File Excel belum dipilih."}), 400
    uploaded = request.files["file"]
    if not uploaded or not uploaded.filename:
        return jsonify({"ok": False, "error": "File Excel belum dipilih."}), 400

    project_code = request.form.get("project_code", "").strip()
    project_name = request.form.get("project_name", "").strip()
    project_status = request.form.get("project_status", "Active").strip() or "Active"
    import_mode = request.form.get("import_mode", "replace").strip() or "replace"
    if not project_code or project_code == "0":
        return jsonify({"ok": False, "error": "Kode project wajib diisi dan tidak boleh bernilai 0."}), 400
    if not project_name:
        return jsonify({"ok": False, "error": "Nama project wajib diisi."}), 400

    file_bytes = uploaded.read()
    try:
        db = get_db()
        summary = import_operations_workbook(
            db=db,
            file_name=uploaded.filename,
            file_bytes=file_bytes,
            target_project_code=project_code,
            target_project_name=project_name,
            project_status=project_status,
            import_mode=import_mode,
        )
        costing_summary = {
            "detected": False,
            "has_package": False,
            "financial_rows": 0,
            "component_rows": 0,
        }
        try:
            costing_payload = analyze_costing_file(uploaded.filename, file_bytes)
            db.execute(
                """
                INSERT INTO costing_snapshots (
                    project_code, project_name, source_file, payload_json, has_package, updated_at
                )
                VALUES (?, ?, ?, ?, ?, CURRENT_TIMESTAMP)
                ON CONFLICT(project_code) DO UPDATE SET
                    project_name = excluded.project_name,
                    source_file = excluded.source_file,
                    payload_json = excluded.payload_json,
                    has_package = excluded.has_package,
                    updated_at = CURRENT_TIMESTAMP
                """,
                (
                    project_code,
                    project_name,
                    uploaded.filename,
                    json.dumps(costing_payload, ensure_ascii=False),
                    1 if costing_payload.get("narrative", {}).get("package_mode") else 0,
                ),
            )
            costing_summary = {
                "detected": True,
                "has_package": bool(costing_payload.get("narrative", {}).get("package_mode")),
                "financial_rows": int(costing_payload.get("meta", {}).get("financial_rows", 0) or 0),
                "component_rows": int(costing_payload.get("meta", {}).get("package_component_rows", 0) or 0),
            }
        except Exception:
            costing_summary = {
                "detected": False,
                "has_package": False,
                "financial_rows": 0,
                "component_rows": 0,
            }
        db.commit()
        db.close()
        summary["costing"] = costing_summary
        return jsonify({"ok": True, "summary": summary})
    except Exception as exc:
        try:
            db.rollback()
        except Exception:
            pass
        try:
            db.close()
        except Exception:
            pass
        return jsonify({"ok": False, "error": str(exc)}), 400


@app.route("/api/import/project/<project_code>", methods=["DELETE"])
def api_delete_imported_project(project_code: str):
    keep_master = str(request.args.get("keep_master", "0")).strip() == "1"
    db = get_db()
    db.execute("DELETE FROM purchase_orders WHERE project_code = ?", (project_code,))
    db.execute("DELETE FROM stock_transactions WHERE project_code = ?", (project_code,))
    db.execute("DELETE FROM costing_snapshots WHERE project_code = ?", (project_code,))
    db.execute("DELETE FROM costing_manual_rows WHERE project_code = ?", (project_code,))
    db.execute("DELETE FROM import_batches WHERE project_code = ?", (project_code,))
    remaining = db.execute(
        """
        SELECT
            (SELECT COUNT(*) FROM purchase_orders WHERE project_code = ?) +
            (SELECT COUNT(*) FROM stock_transactions WHERE project_code = ?) +
            (SELECT COUNT(*) FROM costing_manual_rows WHERE project_code = ?) +
            (SELECT COUNT(*) FROM costing_snapshots WHERE project_code = ?) +
            (SELECT COUNT(*) FROM import_batches WHERE project_code = ?) AS total_refs
        """,
        (project_code, project_code, project_code, project_code, project_code),
    ).fetchone()[0]
    if not keep_master and int(remaining or 0) == 0:
        db.execute("DELETE FROM projects WHERE project_code = ?", (project_code,))
    db.commit()
    db.close()
    return jsonify({"ok": True})


@app.route("/api/costing/snapshots")
def api_costing_snapshots():
    rows = query_rows(
        """
        SELECT project_code, project_name, source_file, has_package, updated_at
        FROM costing_snapshots
        ORDER BY updated_at DESC, id DESC
        """
    )
    return jsonify({"data": rows})


@app.route("/api/costing/manual", methods=["GET"])
def api_costing_manual_rows():
    project_code = request.args.get("project", "").strip()
    options = get_master_options()
    rows = get_manual_costing_rows(project_code) if project_code else []
    snapshot = None
    if project_code:
        existing = query_rows(
            """
            SELECT project_code, project_name, source_file, updated_at
            FROM costing_snapshots
            WHERE project_code = ?
            LIMIT 1
            """,
            (project_code,),
        )
        snapshot = existing[0] if existing else None
    return jsonify(
        {
            "ok": True,
            "project": project_code or "all",
            "rows": rows,
            "projects": options["projects"],
            "snapshot": snapshot,
        }
    )


@app.route("/api/costing/manual/save", methods=["POST"])
def api_costing_manual_save():
    payload = request.get_json(force=True)
    project_code = str(payload.get("project_code", "")).strip()
    project_name = str(payload.get("project_name", "")).strip()
    project_status = str(payload.get("project_status", "Active")).strip() or "Active"
    rows = payload.get("rows", [])

    if not project_code or project_code == "0":
        return jsonify({"ok": False, "error": "Kode project costing wajib diisi dan tidak boleh 0."}), 400
    if not project_name:
        return jsonify({"ok": False, "error": "Nama project costing wajib diisi."}), 400
    if not isinstance(rows, list) or not rows:
        return jsonify({"ok": False, "error": "Tabel costing manual belum memiliki baris data."}), 400

    valid_rows = _normalize_manual_costing_rows(rows)

    if not valid_rows:
        return jsonify({"ok": False, "error": "Tidak ada baris costing valid yang bisa disimpan."}), 400

    db = get_db()
    try:
        snapshot_payload, preview_rows = upsert_manual_costing_snapshot(
            db,
            project_code=project_code,
            project_name=project_name,
            project_status=project_status,
            rows=valid_rows,
        )
        db.commit()
    except Exception as exc:
        db.rollback()
        db.close()
        return jsonify({"ok": False, "error": str(exc)}), 400
    db.close()

    return jsonify(
        {
            "ok": True,
            "project_code": project_code,
            "project_name": project_name,
            "row_count": len(valid_rows),
            "payload": snapshot_payload,
            "normalized_preview": preview_rows,
        }
    )


@app.route("/api/costing/manual/export", methods=["POST"])
def api_costing_manual_export():
    payload = request.get_json(force=True)
    project_code = str(payload.get("project_code", "")).strip()
    project_name = str(payload.get("project_name", "")).strip()
    project_status = str(payload.get("project_status", "Active")).strip() or "Active"
    rows = payload.get("rows", [])

    if not project_code or project_code == "0":
        return jsonify({"ok": False, "error": "Kode project costing wajib diisi dan tidak boleh 0."}), 400
    if not project_name:
        return jsonify({"ok": False, "error": "Nama project costing wajib diisi."}), 400
    if not isinstance(rows, list) or not rows:
        return jsonify({"ok": False, "error": "Tabel costing manual belum memiliki baris data."}), 400

    valid_rows = _normalize_manual_costing_rows(rows)
    if not valid_rows:
        return jsonify({"ok": False, "error": "Tidak ada baris costing valid yang bisa diexport."}), 400

    safe_project = "".join(ch if ch.isalnum() or ch in {"-", "_"} else "_" for ch in project_code)
    buffer = build_manual_costing_workbook_buffer(
        project_code=project_code,
        project_name=project_name,
        project_status=project_status,
        rows=valid_rows,
    )
    return send_file(
        buffer,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        as_attachment=True,
        download_name=f"{safe_project}_manual_costing.xlsx",
    )


@app.route("/api/costing/snapshots/<project_code>")
def api_costing_snapshot_detail(project_code: str):
    rows = query_rows(
        """
        SELECT project_code, project_name, source_file, payload_json, has_package, updated_at
        FROM costing_snapshots
        WHERE project_code = ?
        LIMIT 1
        """,
        (project_code,),
    )
    if not rows:
        return jsonify({"ok": False, "error": "Snapshot costing untuk project ini belum tersedia."}), 404
    row = rows[0]
    return jsonify({"ok": True, "payload": json.loads(row["payload_json"])})


@app.route("/api/download/po")
def download_po():
    sql, params = build_po_query(request.args)
    rows = query_rows(sql, tuple(params))
    export_rows = [
        {
            "Nomor Dokumen": row["document_no"],
            "Document Type": row["document_type"],
            "Tanggal PO": row["po_date"],
            "Tanggal Delivery": row["delivery_date"],
            "Delivery Status": row["delivery_status"],
            "Supplier": row["supplier_name"],
            "Kode Project": row["project_code"],
            "Nama Project": row["project_name"],
            "Merk": row["brand"],
            "Deskripsi Barang": row["item_description"],
            "Qty": row["qty"],
            "Unit": row["unit_name"],
            "Unit Price": row["unit_price"],
            "Total Price": row["total_price"],
            "No. DO": row["do_no"],
            "Payment Terms": row["payment_terms"],
            "PO Status": row["po_status"],
            "Remarks": row["remarks"],
        }
        for row in rows
    ]
    fmt = request.args.get("fmt", "xlsx")
    if fmt == "csv":
        return send_file(
            make_csv_buffer(export_rows),
            mimetype="text/csv",
            as_attachment=True,
            download_name="purchase_orders.csv",
        )
    return send_file(
        make_excel_buffer(export_rows, "Purchase Orders"),
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        as_attachment=True,
        download_name="purchase_orders.xlsx",
    )


@app.route("/api/download/stock-transactions")
def download_stock_transactions():
    sql, params = build_stock_query(request.args)
    rows = query_rows(sql, tuple(params))
    export_rows = [
        {
            "Tanggal": row["transaction_date"],
            "Waktu": row["transaction_time"],
            "Transaction Type": row["transaction_type"],
            "Item Code": row["item_code"],
            "Nama Item": row["item_name"],
            "Merk": row["brand"],
            "Deskripsi": row["item_description"],
            "Kategori": row["category"],
            "Qty": row["qty"],
            "Unit": row["unit_name"],
            "Referensi PO": row["po_reference"],
            "No. DO": row["do_no"],
            "Supplier": row["supplier_name"],
            "Project": row["project_code"],
            "Lokasi Gudang": row["warehouse_location"],
            "Remarks": row["remarks"],
        }
        for row in rows
    ]
    fmt = request.args.get("fmt", "xlsx")
    if fmt == "csv":
        return send_file(
            make_csv_buffer(export_rows),
            mimetype="text/csv",
            as_attachment=True,
            download_name="stock_transactions.csv",
        )
    return send_file(
        make_excel_buffer(export_rows, "Stock Transactions"),
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        as_attachment=True,
        download_name="stock_transactions.xlsx",
    )


@app.route("/api/download/stock-summary")
def download_stock_summary():
    rows = get_stock_summary_rows(request.args)
    export_rows = [
        {
            "Project Code": row["project_code"],
            "Project Name": row["project_name"],
            "Item Code": row["item_code"],
            "Nama Item": row["item_name"],
            "Merk": row["brand"],
            "Kategori": row["category"],
            "Lokasi Gudang": row["warehouse_location"],
            "Total IN": row["total_in"],
            "Total OUT": row["total_out"],
            "Adjustment": row["total_adjustment"],
            "Stock Balance": row["stock_balance"],
            "Minimum Stock": row["minimum_stock"],
            "Alert Status": row["alert_status"],
            "Unit": row["unit_name"],
        }
        for row in rows
    ]
    return send_file(
        make_excel_buffer(export_rows, "Stock Summary"),
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        as_attachment=True,
        download_name="stock_summary.xlsx",
    )


if __name__ == "__main__":
    app.run(debug=True, port=5000)
