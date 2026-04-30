from __future__ import annotations

import sqlite3
from pathlib import Path


BASE_DIR = Path(__file__).resolve().parent
DB_PATH = BASE_DIR / "operations_system.sqlite"


def get_db() -> sqlite3.Connection:
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA foreign_keys = ON")
    conn.execute("PRAGMA journal_mode = WAL")
    return conn


def init_db() -> None:
    conn = get_db()
    cur = conn.cursor()

    cur.executescript(
        """
        CREATE TABLE IF NOT EXISTS suppliers (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT NOT NULL UNIQUE,
            contact TEXT,
            address TEXT,
            created_at DATETIME DEFAULT CURRENT_TIMESTAMP,
            updated_at DATETIME DEFAULT CURRENT_TIMESTAMP
        );

        CREATE TABLE IF NOT EXISTS projects (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            project_code TEXT NOT NULL UNIQUE,
            project_name TEXT NOT NULL,
            status TEXT NOT NULL DEFAULT 'Active',
            created_at DATETIME DEFAULT CURRENT_TIMESTAMP,
            updated_at DATETIME DEFAULT CURRENT_TIMESTAMP
        );

        CREATE TABLE IF NOT EXISTS units (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            unit_name TEXT NOT NULL UNIQUE
        );

        CREATE TABLE IF NOT EXISTS items (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            item_code TEXT NOT NULL UNIQUE,
            item_name TEXT NOT NULL,
            brand TEXT,
            category TEXT,
            unit_name TEXT,
            preferred_supplier TEXT,
            minimum_stock REAL NOT NULL DEFAULT 0,
            created_at DATETIME DEFAULT CURRENT_TIMESTAMP,
            updated_at DATETIME DEFAULT CURRENT_TIMESTAMP
        );

        CREATE TABLE IF NOT EXISTS purchase_orders (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            document_no TEXT NOT NULL UNIQUE,
            document_type TEXT NOT NULL DEFAULT 'Purchase Order',
            po_date TEXT,
            delivery_date TEXT,
            delivery_status TEXT NOT NULL DEFAULT 'Scheduled',
            supplier_name TEXT,
            project_code TEXT,
            project_name TEXT,
            brand TEXT,
            item_description TEXT,
            qty REAL NOT NULL DEFAULT 0,
            unit_name TEXT,
            unit_price REAL NOT NULL DEFAULT 0,
            total_price REAL NOT NULL DEFAULT 0,
            do_no TEXT,
            payment_terms TEXT,
            po_status TEXT NOT NULL DEFAULT 'Draft',
            remarks TEXT,
            created_at DATETIME DEFAULT CURRENT_TIMESTAMP,
            updated_at DATETIME DEFAULT CURRENT_TIMESTAMP
        );

        CREATE TABLE IF NOT EXISTS stock_transactions (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            transaction_date TEXT NOT NULL,
            transaction_time TEXT NOT NULL,
            transaction_type TEXT NOT NULL,
            item_code TEXT,
            item_name TEXT,
            brand TEXT,
            item_description TEXT,
            category TEXT,
            qty REAL NOT NULL DEFAULT 0,
            unit_name TEXT,
            po_reference TEXT,
            do_no TEXT,
            supplier_name TEXT,
            project_code TEXT,
            warehouse_location TEXT,
            remarks TEXT,
            created_at DATETIME DEFAULT CURRENT_TIMESTAMP,
            updated_at DATETIME DEFAULT CURRENT_TIMESTAMP
        );

        CREATE TABLE IF NOT EXISTS import_batches (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            project_code TEXT NOT NULL,
            project_name TEXT NOT NULL,
            source_file TEXT NOT NULL,
            import_mode TEXT NOT NULL DEFAULT 'replace',
            po_rows INTEGER NOT NULL DEFAULT 0,
            stock_rows INTEGER NOT NULL DEFAULT 0,
            item_rows INTEGER NOT NULL DEFAULT 0,
            supplier_rows INTEGER NOT NULL DEFAULT 0,
            project_rows INTEGER NOT NULL DEFAULT 0,
            unit_rows INTEGER NOT NULL DEFAULT 0,
            sheet_summary TEXT,
            created_at DATETIME DEFAULT CURRENT_TIMESTAMP
        );

        CREATE TABLE IF NOT EXISTS costing_snapshots (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            project_code TEXT NOT NULL UNIQUE,
            project_name TEXT NOT NULL,
            source_file TEXT NOT NULL,
            payload_json TEXT NOT NULL,
            has_package INTEGER NOT NULL DEFAULT 0,
            created_at DATETIME DEFAULT CURRENT_TIMESTAMP,
            updated_at DATETIME DEFAULT CURRENT_TIMESTAMP
        );

        CREATE TABLE IF NOT EXISTS costing_manual_rows (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            project_code TEXT NOT NULL,
            row_order INTEGER NOT NULL DEFAULT 0,
            item_number TEXT,
            kategori_asli TEXT,
            sub_kategori TEXT,
            jenis TEXT,
            deskripsi TEXT,
            merk TEXT,
            referensi TEXT,
            jumlah REAL NOT NULL DEFAULT 0,
            satuan TEXT,
            bp_unit REAL NOT NULL DEFAULT 0,
            jumlah_actual REAL NOT NULL DEFAULT 0,
            actual_unit REAL NOT NULL DEFAULT 0,
            up_unit REAL NOT NULL DEFAULT 0,
            ket TEXT,
            catatan TEXT,
            tipe_item TEXT NOT NULL DEFAULT 'Item Satuan',
            paket_induk TEXT,
            created_at DATETIME DEFAULT CURRENT_TIMESTAMP,
            updated_at DATETIME DEFAULT CURRENT_TIMESTAMP
        );

        CREATE INDEX IF NOT EXISTS idx_po_supplier ON purchase_orders (supplier_name);
        CREATE INDEX IF NOT EXISTS idx_po_project ON purchase_orders (project_code);
        CREATE INDEX IF NOT EXISTS idx_po_status ON purchase_orders (po_status);
        CREATE INDEX IF NOT EXISTS idx_po_date ON purchase_orders (po_date);
        CREATE INDEX IF NOT EXISTS idx_stock_item ON stock_transactions (item_code);
        CREATE INDEX IF NOT EXISTS idx_stock_project ON stock_transactions (project_code);
        CREATE INDEX IF NOT EXISTS idx_stock_type ON stock_transactions (transaction_type);
        CREATE INDEX IF NOT EXISTS idx_stock_date ON stock_transactions (transaction_date);
        CREATE INDEX IF NOT EXISTS idx_import_project ON import_batches (project_code);
        CREATE INDEX IF NOT EXISTS idx_costing_snapshot_project ON costing_snapshots (project_code);
        CREATE INDEX IF NOT EXISTS idx_costing_manual_project ON costing_manual_rows (project_code, row_order);
        """
    )

    po_columns = {row["name"] for row in cur.execute("PRAGMA table_info(purchase_orders)").fetchall()}
    if "delivery_status" not in po_columns:
        cur.execute(
            "ALTER TABLE purchase_orders ADD COLUMN delivery_status TEXT NOT NULL DEFAULT 'Scheduled'"
        )
        cur.execute(
            """
            UPDATE purchase_orders
            SET delivery_status = CASE
                WHEN po_status = 'Completed' THEN 'Delivered'
                WHEN po_status = 'Cancelled' THEN 'Cancelled'
                WHEN po_status = 'Partial Delivery' THEN 'Partial Delivery'
                ELSE 'Scheduled'
            END
            WHERE delivery_status IS NULL OR delivery_status = ''
            """
        )

    costing_manual_columns = {row["name"] for row in cur.execute("PRAGMA table_info(costing_manual_rows)").fetchall()}
    if "item_number" not in costing_manual_columns:
        cur.execute("ALTER TABLE costing_manual_rows ADD COLUMN item_number TEXT")

    item_columns = {row["name"] for row in cur.execute("PRAGMA table_info(items)").fetchall()}
    if "preferred_supplier" not in item_columns:
        cur.execute("ALTER TABLE items ADD COLUMN preferred_supplier TEXT")

    _seed_defaults(cur)
    conn.commit()
    conn.close()


def _seed_defaults(cur: sqlite3.Cursor) -> None:
    units = [
        "pcs",
        "unit",
        "set",
        "meter",
        "batang",
        "lembar",
        "roll",
        "box",
        "sack",
        "liter",
        "kg",
    ]
    for unit in units:
        cur.execute("INSERT OR IGNORE INTO units (unit_name) VALUES (?)", (unit,))

    cur.execute("SELECT COUNT(*) FROM suppliers")
    if cur.fetchone()[0] == 0:
        cur.executemany(
            "INSERT INTO suppliers (name, contact, address) VALUES (?, ?, ?)",
            [
                ("PT Sumber Makmur", "021-5550001", "Jakarta Barat"),
                ("CV Baja Nusantara", "021-5550002", "Surabaya"),
                ("PT Konstruksi Prima", "021-5550003", "Bandung"),
            ],
        )

    cur.execute("SELECT COUNT(*) FROM projects")
    if cur.fetchone()[0] == 0:
        cur.executemany(
            "INSERT INTO projects (project_code, project_name, status) VALUES (?, ?, ?)",
            [
                ("PRJ-001", "Gedung Perkantoran Sudirman", "Active"),
                ("PRJ-002", "Jembatan Tol Cikampek", "Active"),
                ("PRJ-003", "Perumahan Green Valley", "Completed"),
            ],
        )

    cur.execute("SELECT COUNT(*) FROM items")
    if cur.fetchone()[0] == 0:
        cur.executemany(
            """
            INSERT INTO items (item_code, item_name, brand, category, unit_name, preferred_supplier, minimum_stock)
            VALUES (?, ?, ?, ?, ?, ?, ?)
            """,
            [
                ("ITM-001", "Besi Beton D16", "KS", "Material Struktur", "batang", "PT Sumber Makmur", 50),
                ("ITM-002", "Semen Portland Type I", "Holcim", "Material Bangunan", "sack", "CV Baja Nusantara", 100),
                ("ITM-003", "Pipa PVC 4 Inch", "Wavin", "Mekanikal", "batang", "PT Konstruksi Prima", 30),
                ("ITM-004", "Cat Dinding Interior", "Dulux", "Finishing", "liter", "PT Konstruksi Prima", 20),
            ],
        )

    cur.execute("SELECT COUNT(*) FROM purchase_orders")
    if cur.fetchone()[0] == 0:
        cur.executemany(
            """
            INSERT INTO purchase_orders (
                document_no, document_type, po_date, delivery_date, delivery_status, supplier_name,
                project_code, project_name, brand, item_description, qty, unit_name,
                unit_price, total_price, do_no, payment_terms, po_status, remarks
            )
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            [
                (
                    "PO-2026-001",
                    "Purchase Order",
                    "2026-01-12",
                    "2026-01-20",
                    "Delivered",
                    "PT Sumber Makmur",
                    "PRJ-001",
                    "Gedung Perkantoran Sudirman",
                    "KS",
                    "Besi Beton D16",
                    200,
                    "batang",
                    85000,
                    17000000,
                    "DO-001",
                    "Net 30",
                    "Completed",
                    "",
                ),
                (
                    "PO-2026-002",
                    "Purchase Order",
                    "2026-02-01",
                    "2026-02-15",
                    "On Delivery",
                    "CV Baja Nusantara",
                    "PRJ-002",
                    "Jembatan Tol Cikampek",
                    "Holcim",
                    "Semen Portland Type I",
                    500,
                    "sack",
                    65000,
                    32500000,
                    "DO-002",
                    "Net 14",
                    "Issued",
                    "",
                ),
                (
                    "PO-2026-003",
                    "Purchase Order",
                    "2026-02-20",
                    "2026-03-05",
                    "Partial Delivery",
                    "PT Konstruksi Prima",
                    "PRJ-001",
                    "Gedung Perkantoran Sudirman",
                    "Wavin",
                    "Pipa PVC 4 Inch",
                    100,
                    "batang",
                    45000,
                    4500000,
                    "DO-003",
                    "COD",
                    "Partial Delivery",
                    "",
                ),
            ],
        )

    cur.execute("SELECT COUNT(*) FROM stock_transactions")
    if cur.fetchone()[0] == 0:
        cur.executemany(
            """
            INSERT INTO stock_transactions (
                transaction_date, transaction_time, transaction_type, item_code, item_name,
                brand, item_description, category, qty, unit_name, po_reference, do_no,
                supplier_name, project_code, warehouse_location, remarks
            )
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            [
                (
                    "2026-01-20",
                    "08:00",
                    "IN",
                    "ITM-001",
                    "Besi Beton D16",
                    "KS",
                    "Besi Beton D16",
                    "Material Struktur",
                    200,
                    "batang",
                    "PO-2026-001",
                    "DO-001",
                    "PT Sumber Makmur",
                    "PRJ-001",
                    "Gudang A",
                    "Penerimaan sesuai PO",
                ),
                (
                    "2026-01-22",
                    "14:00",
                    "OUT",
                    "ITM-001",
                    "Besi Beton D16",
                    "KS",
                    "Besi Beton D16",
                    "Material Struktur",
                    80,
                    "batang",
                    "PO-2026-001",
                    "DO-001",
                    "PT Sumber Makmur",
                    "PRJ-001",
                    "Gudang A",
                    "Dipakai untuk pekerjaan lantai 3",
                ),
                (
                    "2026-02-15",
                    "09:30",
                    "IN",
                    "ITM-002",
                    "Semen Portland Type I",
                    "Holcim",
                    "Semen Portland Type I",
                    "Material Bangunan",
                    500,
                    "sack",
                    "PO-2026-002",
                    "DO-002",
                    "CV Baja Nusantara",
                    "PRJ-002",
                    "Gudang B",
                    "",
                ),
                (
                    "2026-02-20",
                    "10:00",
                    "OUT",
                    "ITM-002",
                    "Semen Portland Type I",
                    "Holcim",
                    "Semen Portland Type I",
                    "Material Bangunan",
                    150,
                    "sack",
                    "PO-2026-002",
                    "DO-002",
                    "CV Baja Nusantara",
                    "PRJ-002",
                    "Gudang B",
                    "Dipakai untuk pengecoran pile cap",
                ),
            ],
        )
