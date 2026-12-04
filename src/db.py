"""SQLite persistence and transactional workflow operations for NuSynthTech Level 4 app."""
from __future__ import annotations

from contextlib import contextmanager
import sqlite3
from datetime import datetime
from pathlib import Path
from typing import Any, Iterator

import pandas as pd

from src.inventory_engine import (
    AS_OF_DATE,
    DATA_FILE,
    GST_RATE,
    build_clean_baseline,
    convert_to_stock_unit,
)

BASE_DIR = Path(__file__).resolve().parents[1]
DB_PATH = BASE_DIR / "data" / "inventory_app.db"


def get_conn() -> sqlite3.Connection:
    DB_PATH.parent.mkdir(parents=True, exist_ok=True)
    conn = sqlite3.connect(DB_PATH, check_same_thread=False)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA foreign_keys = ON;")
    return conn


@contextmanager
def open_conn() -> Iterator[sqlite3.Connection]:
    """Context manager that commits on success, rolls back on error, and always closes."""
    conn = get_conn()
    try:
        yield conn
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()


def _create_schema(conn: sqlite3.Connection) -> None:
    conn.executescript(
        """
        CREATE TABLE IF NOT EXISTS items (
            item_code TEXT PRIMARY KEY,
            item_name TEXT NOT NULL,
            category TEXT,
            stock_unit TEXT NOT NULL,
            density REAL,
            reorder_level REAL NOT NULL,
            reorder_qty REAL NOT NULL,
            preferred_vendor TEXT,
            storage_class TEXT,
            shelf_life_months INTEGER,
            last_price REAL
        );

        CREATE TABLE IF NOT EXISTS vendors (
            vendor_code TEXT PRIMARY KEY,
            vendor_name TEXT NOT NULL,
            city TEXT,
            supplies TEXT,
            contact TEXT,
            email TEXT,
            lead_time_days INTEGER NOT NULL,
            payment_terms TEXT,
            min_order_value REAL NOT NULL DEFAULT 0
        );

        CREATE TABLE IF NOT EXISTS stock_ledger (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            txn_id TEXT UNIQUE NOT NULL,
            txn_date TEXT NOT NULL,
            txn_type TEXT NOT NULL,
            item_code TEXT NOT NULL,
            item_name_raw TEXT,
            qty REAL NOT NULL,
            unit TEXT NOT NULL,
            stock_unit_qty REAL NOT NULL,
            lot_no TEXT,
            expiry TEXT,
            project TEXT,
            ref TEXT,
            entered_by TEXT,
            remarks TEXT,
            created_at TEXT NOT NULL
        );

        CREATE TABLE IF NOT EXISTS expired_lots (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            item_code TEXT NOT NULL,
            lot_no TEXT NOT NULL,
            expiry TEXT NOT NULL,
            remaining_qty REAL NOT NULL,
            status TEXT NOT NULL DEFAULT 'Quarantined / Pending QA',
            UNIQUE(item_code, lot_no)
        );

        CREATE TABLE IF NOT EXISTS lab_requests (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            source_req_no INTEGER,
            message_date TEXT NOT NULL,
            requester TEXT NOT NULL,
            original_message TEXT NOT NULL,
            item_code TEXT,
            item_name TEXT NOT NULL,
            requested_qty REAL,
            original_unit TEXT,
            stock_unit_qty REAL,
            stock_unit TEXT,
            project TEXT,
            needed_by_date TEXT,
            needed_by_basis TEXT,
            request_status TEXT NOT NULL DEFAULT 'Active',
            human_check_required INTEGER NOT NULL DEFAULT 0,
            human_check_flags TEXT,
            issued_qty REAL DEFAULT 0,
            issue_txn_id TEXT,
            linked_po_no TEXT,
            resolution_note TEXT,
            updated_at TEXT NOT NULL
        );

        CREATE TABLE IF NOT EXISTS purchase_orders (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            po_no TEXT UNIQUE NOT NULL,
            po_date TEXT NOT NULL,
            vendor_code TEXT,
            vendor_name TEXT NOT NULL,
            item_code TEXT NOT NULL,
            item_name TEXT NOT NULL,
            qty REAL NOT NULL,
            unit TEXT NOT NULL,
            rate_ex_gst REAL NOT NULL,
            line_value_ex_gst REAL NOT NULL,
            expected_date TEXT,
            received_qty REAL NOT NULL DEFAULT 0,
            status TEXT NOT NULL,
            grn_ref TEXT,
            rationale TEXT,
            rate_basis TEXT,
            linked_request_id INTEGER,
            drafted_by TEXT,
            approved_by TEXT,
            approved_at TEXT,
            notes TEXT,
            updated_at TEXT NOT NULL
        );

        CREATE TABLE IF NOT EXISTS quote_comparison (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            quote_id TEXT NOT NULL,
            vendor_code TEXT NOT NULL,
            vendor_name TEXT NOT NULL,
            item_code TEXT NOT NULL,
            item_name TEXT NOT NULL,
            stock_unit TEXT NOT NULL,
            raw_price REAL NOT NULL,
            raw_unit TEXT NOT NULL,
            tax_basis TEXT NOT NULL,
            rate_ex_gst REAL NOT NULL,
            rate_incl_gst REAL NOT NULL,
            pack_description TEXT,
            moq_rule TEXT,
            moq_stock_units REAL,
            lead_delivery TEXT,
            freight_terms TEXT,
            payment_terms TEXT,
            quote_validity TEXT,
            normalization_method TEXT,
            price_rank INTEGER
        );

        CREATE TABLE IF NOT EXISTS data_quality_log (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            txn_id TEXT,
            issue TEXT NOT NULL,
            action_taken TEXT,
            details TEXT,
            assumption TEXT,
            question TEXT
        );

        CREATE TABLE IF NOT EXISTS activity_log (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            event_time TEXT NOT NULL,
            actor TEXT NOT NULL,
            action TEXT NOT NULL,
            entity_ref TEXT,
            details TEXT
        );
        """
    )


def _norm_vendor_lookup(vendors_df: pd.DataFrame) -> dict[str, str]:
    mapping: dict[str, str] = {}
    for _, v in vendors_df.iterrows():
        mapping[str(v["Vendor Name"]).strip().lower()] = str(v["Vendor Code"]).strip()
    # Known shorthand names in PO Register
    mapping.update({
        "sai chem": "V01",
        "deccan lab": "V02",
        "rasayan ind. chem": "V03",
        "omkar solvents": "V06",
    })
    return mapping


def is_db_initialized() -> bool:
    """Return True if SQLite DB exists and has been seeded with Item Master rows."""
    if not DB_PATH.exists():
        return False
    conn = get_conn()
    try:
        tbl = conn.execute(
            "SELECT name FROM sqlite_master WHERE type='table' AND name='items'"
        ).fetchone()
        if not tbl:
            return False
        cnt = conn.execute("SELECT COUNT(*) FROM items").fetchone()[0]
        return int(cnt) > 0
    except sqlite3.Error:
        return False
    finally:
        conn.close()


def init_db(data_file: Path | None = None, force_reset: bool = False) -> None:
    """Initialize SQLite DB from the verified Level 1-3 baseline if empty or reset requested."""
    if not force_reset and is_db_initialized():
        return

    source_file = data_file or DATA_FILE
    if not source_file.exists():
        raise FileNotFoundError(
            f"Source workbook not found at {source_file}. Upload the NuSynthTech Data Pack (.xlsx) to initialize."
        )

    baseline = build_clean_baseline(source_file)
    conn = get_conn()
    try:
        if force_reset:
            for tbl in (
                "activity_log",
                "data_quality_log",
                "quote_comparison",
                "purchase_orders",
                "lab_requests",
                "expired_lots",
                "stock_ledger",
                "vendors",
                "items",
            ):
                conn.execute(f"DROP TABLE IF EXISTS {tbl};")
            conn.commit()
        _create_schema(conn)
        now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

        # 1. Items
        items_df = baseline["items"]
        for _, r in items_df.iterrows():
            conn.execute(
                """INSERT OR REPLACE INTO items
                   (item_code, item_name, category, stock_unit, density, reorder_level, reorder_qty,
                    preferred_vendor, storage_class, shelf_life_months, last_price)
                   VALUES (?,?,?,?,?,?,?,?,?,?,?)""",
                (
                    str(r["Item Code"]),
                    str(r["Item Name"]),
                    str(r["Category"]),
                    str(r["Stock Unit"]),
                    None if pd.isna(r["Density (g/mL)"]) else float(r["Density (g/mL)"]),
                    float(r["Reorder Level"]),
                    float(r["Reorder Qty"]),
                    str(r["Preferred Vendor"]),
                    str(r["Storage Class"]),
                    int(r["Shelf Life (months)"]) if pd.notna(r["Shelf Life (months)"]) else None,
                    float(r["Last Price (Rs per stock unit, ex-GST)"]),
                ),
            )

        # 2. Vendors
        vendors_df = baseline["vendors"]
        for _, r in vendors_df.iterrows():
            conn.execute(
                """INSERT OR REPLACE INTO vendors
                   (vendor_code, vendor_name, city, supplies, contact, email, lead_time_days, payment_terms, min_order_value)
                   VALUES (?,?,?,?,?,?,?,?,?)""",
                (
                    str(r["Vendor Code"]),
                    str(r["Vendor Name"]),
                    str(r["City"]),
                    str(r["Supplies"]),
                    str(r["Contact"]),
                    str(r["Email"]),
                    int(r["Stated Lead Time (days)"]),
                    str(r["Payment Terms"]),
                    float(r["Min Order Value (Rs)"]),
                ),
            )

        # 3. Stock Ledger (cleaned)
        ledger_df = baseline["ledger"]
        for _, r in ledger_df.iterrows():
            conn.execute(
                """INSERT INTO stock_ledger
                   (txn_id, txn_date, txn_type, item_code, item_name_raw, qty, unit, stock_unit_qty,
                    lot_no, expiry, project, ref, entered_by, remarks, created_at)
                   VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
                (
                    str(r["Txn ID"]),
                    r["Date"].strftime("%Y-%m-%d"),
                    str(r["Type"]).strip().upper(),
                    str(r["Item Code"]),
                    None if pd.isna(r["Item Name (as entered)"]) else str(r["Item Name (as entered)"]),
                    float(r["Qty"]),
                    str(r["Unit"]).strip(),
                    float(r["Stock Unit Qty"]),
                    None if pd.isna(r["Lot No"]) else str(r["Lot No"]).strip(),
                    None if pd.isna(r["Expiry"]) else r["Expiry"].strftime("%Y-%m-%d"),
                    r["Project Normalized"],
                    None if pd.isna(r["Ref (GRN / PO)"]) else str(r["Ref (GRN / PO)"]).strip(),
                    None if pd.isna(r["Entered By"]) else str(r["Entered By"]).strip(),
                    None if pd.isna(r["Remarks"]) else str(r["Remarks"]).strip(),
                    now_str,
                ),
            )

        # 4. Seed identified expired lots (capped to baseline book stock, matching Level 1)
        item_stock = ledger_df.groupby("Item Code")["Stock Unit Qty"].sum().to_dict()
        lot_df = ledger_df[ledger_df["Lot No"].notna() & (ledger_df["Lot No"].astype(str).str.strip() != "")].copy()
        if not lot_df.empty:
            lot_bal = lot_df.groupby(["Item Code", "Lot No", "Expiry"], dropna=False)["Stock Unit Qty"].sum().reset_index()
            exp_lots = lot_bal[lot_bal["Expiry"].notna() & (lot_bal["Expiry"] < AS_OF_DATE) & (lot_bal["Stock Unit Qty"] > 0)]
            for _, r in exp_lots.iterrows():
                code = str(r["Item Code"])
                book = max(float(item_stock.get(code, 0.0)), 0.0)
                capped = min(float(r["Stock Unit Qty"]), book)
                if capped > 0:
                    conn.execute(
                        """INSERT OR REPLACE INTO expired_lots (item_code, lot_no, expiry, remaining_qty, status)
                           VALUES (?,?,?,?,?)""",
                        (code, str(r["Lot No"]).strip(), r["Expiry"].strftime("%Y-%m-%d"), round(capped, 4), "Expired - Quarantined"),
                    )

        # 5. Purchase Orders (historical PO Register + Level 2 Draft POs)
        v_map = _norm_vendor_lookup(vendors_df)
        po_df = baseline["po_register"]
        for _, r in po_df.iterrows():
            v_name = str(r["Vendor"]).strip()
            v_code = v_map.get(v_name.lower(), "")
            qty = float(r["Qty"])
            rate = float(r["Rate (Rs/unit, ex-GST)"])
            conn.execute(
                """INSERT INTO purchase_orders
                   (po_no, po_date, vendor_code, vendor_name, item_code, item_name, qty, unit,
                    rate_ex_gst, line_value_ex_gst, expected_date, received_qty, status, grn_ref,
                    rationale, rate_basis, drafted_by, approved_by, approved_at, updated_at)
                   VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
                (
                    str(r["PO No"]).strip(),
                    r["PO Date"].strftime("%Y-%m-%d"),
                    v_code,
                    v_name,
                    str(r["Item Code"]).strip(),
                    str(r["Item Name"]).strip(),
                    qty,
                    str(r["Unit"]).strip(),
                    rate,
                    round(qty * rate, 2),
                    None if pd.isna(r["Expected Date"]) else r["Expected Date"].strftime("%Y-%m-%d"),
                    float(r["Received Qty"]) if pd.notna(r["Received Qty"]) else 0.0,
                    str(r["Status"]).strip(),
                    None if pd.isna(r["GRN Ref"]) else str(r["GRN Ref"]).strip(),
                    "Historical PO from PO Register",
                    "Agreed PO Register rate",
                    "Purchase Team",
                    "Manager (Historical)",
                    r["PO Date"].strftime("%Y-%m-%d"),
                    now_str,
                ),
            )

        dpo_df = baseline["draft_pos"]
        if not dpo_df.empty:
            for _, r in dpo_df.iterrows():
                exp_dt = pd.to_datetime(r["Expected Delivery Date*"], errors="coerce")
                raw_status = str(r["Draft Status"]).strip()
                status = "On Hold - Check Needed" if raw_status.startswith("HOLD") else "Pending Approval"
                conn.execute(
                    """INSERT INTO purchase_orders
                       (po_no, po_date, vendor_code, vendor_name, item_code, item_name, qty, unit,
                        rate_ex_gst, line_value_ex_gst, expected_date, received_qty, status,
                        rationale, rate_basis, drafted_by, notes, updated_at)
                       VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
                    (
                        str(r["Draft PO ID"]).strip(),
                        AS_OF_DATE.strftime("%Y-%m-%d"),
                        str(r["Vendor Code"]).strip(),
                        str(r["Vendor Name"]).strip(),
                        str(r["Item Code"]).strip(),
                        str(r["Item Name"]).strip(),
                        float(r["Quantity"]),
                        str(r["Unit"]).strip(),
                        float(r["Estimated Rate (Rs/unit, ex-GST)"]),
                        float(r["Estimated Line Value (Rs, ex-GST)"]),
                        None if pd.isna(exp_dt) else exp_dt.strftime("%Y-%m-%d"),
                        0.0,
                        status,
                        str(r["Quantity / Timing Rationale"]),
                        str(r["Rate Basis"]),
                        "Level 2 Auto-Replenishment",
                        raw_status,
                        now_str,
                    ),
                )

        # 6. Structured Lab Requests (Level 3)
        req_df = baseline["structured_requests"]
        if not req_df.empty:
            for _, r in req_df.iterrows():
                msg_dt = pd.to_datetime(r["Message Date"], errors="coerce")
                need_dt = pd.to_datetime(r["Needed-by Date"], errors="coerce")
                flags = "" if pd.isna(r["Human Check Flags"]) else str(r["Human Check Flags"]).strip()
                raw_status = str(r["Request Status"]).strip()
                if "cancelled" in raw_status.lower() or "cancellation" in raw_status.lower():
                    status = raw_status
                elif flags:
                    status = "Needs Human Check"
                else:
                    status = "Ready to Issue"
                conn.execute(
                    """INSERT INTO lab_requests
                       (source_req_no, message_date, requester, original_message, item_code, item_name,
                        requested_qty, original_unit, stock_unit_qty, stock_unit, project, needed_by_date,
                        needed_by_basis, request_status, human_check_required, human_check_flags, updated_at)
                       VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
                    (
                        int(r["Source Request #"]) if pd.notna(r["Source Request #"]) else None,
                        msg_dt.strftime("%Y-%m-%d") if pd.notna(msg_dt) else AS_OF_DATE.strftime("%Y-%m-%d"),
                        str(r["Requester"]),
                        str(r["Original Message"]),
                        None if pd.isna(r["Item Code"]) else str(r["Item Code"]).strip(),
                        str(r["Item Name"]),
                        None if pd.isna(r["Requested Quantity (original)"]) else float(r["Requested Quantity (original)"]),
                        None if pd.isna(r["Original Unit"]) else str(r["Original Unit"]).strip(),
                        None if pd.isna(r["Quantity in Stock Unit"]) else float(r["Quantity in Stock Unit"]),
                        None if pd.isna(r["Stock Unit"]) else str(r["Stock Unit"]).strip(),
                        None if pd.isna(r["Project"]) else str(r["Project"]).strip(),
                        None if pd.isna(need_dt) else need_dt.strftime("%Y-%m-%d"),
                        str(r["Needed-by Basis"]),
                        status,
                        1 if str(r["Human Check Required"]).strip().lower() == "yes" else 0,
                        flags,
                        now_str,
                    ),
                )

        # 7. Quote Comparison (Level 3)
        q_df = baseline["quote_comparison"]
        if not q_df.empty:
            for _, r in q_df.iterrows():
                conn.execute(
                    """INSERT INTO quote_comparison
                       (quote_id, vendor_code, vendor_name, item_code, item_name, stock_unit,
                        raw_price, raw_unit, tax_basis, rate_ex_gst, rate_incl_gst, pack_description,
                        moq_rule, moq_stock_units, lead_delivery, freight_terms, payment_terms,
                        quote_validity, normalization_method, price_rank)
                       VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
                    (
                        str(r["Quote ID"]),
                        str(r["Vendor Code"]),
                        str(r["Vendor"]),
                        str(r["Item Code"]),
                        str(r["Item"]),
                        str(r["Stock Unit"]),
                        float(r["Raw Quoted Price (Rs)"]),
                        str(r["Raw Quote Unit"]),
                        str(r["Tax Basis in Quote"]),
                        round(float(r["Normalized Rate (Rs / stock unit, ex-GST)"]), 2),
                        round(float(r["Normalized Rate (Rs / stock unit, incl-GST)"]), 2),
                        str(r["Pack Description"]),
                        str(r["MOQ / Pack Rule"]),
                        None if pd.isna(r["MOQ Equivalent (stock units)"]) else float(r["MOQ Equivalent (stock units)"]),
                        str(r["Lead / Delivery"]),
                        str(r["Freight / Delivery Charge"]),
                        str(r["Payment Terms"]),
                        str(r["Quote Validity"]),
                        str(r["Normalization Method"]),
                        int(r["Ex-GST Price Rank for Item"]),
                    ),
                )

        # 8. Data Quality Log
        dq_df = baseline["data_quality_log"]
        if not dq_df.empty:
            for _, r in dq_df.iterrows():
                conn.execute(
                    """INSERT INTO data_quality_log (txn_id, issue, action_taken, details, assumption, question)
                       VALUES (?,?,?,?,?,?)""",
                    (
                        str(r["txn_id"]),
                        str(r["issue"]),
                        str(r["action_taken"]),
                        str(r["details"]),
                        str(r["assumption"]),
                        str(r["question"]),
                    ),
                )

        conn.execute(
            "INSERT INTO activity_log (event_time, actor, action, entity_ref, details) VALUES (?,?,?,?,?)",
            (now_str, "System", "Baseline Initialized", "01-Dec-2026", "Loaded cleaned Level 1-3 data into SQLite."),
        )
        conn.commit()
    finally:
        conn.close()


# ---------------------------------------------------------------------------
# READ QUERIES
# ---------------------------------------------------------------------------

def get_items_dict() -> dict[str, dict[str, Any]]:
    with open_conn() as conn:
        rows = conn.execute("SELECT * FROM items ORDER BY item_code").fetchall()
        return {r["item_code"]: dict(r) for r in rows}


def get_vendors_df() -> pd.DataFrame:
    with open_conn() as conn:
        return pd.read_sql_query("SELECT * FROM vendors ORDER BY vendor_code", conn)


def get_live_stock_df() -> pd.DataFrame:
    """Compute real-time Book Stock, Expired Qty, Usable Stock, Open PO Qty, and Status."""
    with open_conn() as conn:
        items_df = pd.read_sql_query("SELECT * FROM items ORDER BY item_code", conn)
        ledger_df = pd.read_sql_query(
            "SELECT item_code, SUM(stock_unit_qty) AS book_stock FROM stock_ledger GROUP BY item_code", conn
        )
        exp_df = pd.read_sql_query(
            "SELECT item_code, SUM(remaining_qty) AS expired_qty FROM expired_lots WHERE remaining_qty > 0 GROUP BY item_code",
            conn,
        )
        po_df = pd.read_sql_query(
            """SELECT po_no, item_code, qty, unit, received_qty, status
               FROM purchase_orders
               WHERE status IN ('Open', 'Partially received', 'Partially Received', 'Approved', 'Draft', 'Pending Approval', 'On Hold - Check Needed')""",
            conn,
        )

    df = items_df.merge(ledger_df, on="item_code", how="left").merge(exp_df, on="item_code", how="left")
    df["book_stock"] = df["book_stock"].fillna(0.0).round(4)
    df["expired_qty"] = df["expired_qty"].fillna(0.0).round(4)
    # Cap expired qty to positive book stock
    df["expired_qty"] = df.apply(
        lambda r: round(min(r["expired_qty"], max(r["book_stock"], 0.0)), 4), axis=1
    )
    df["usable_stock"] = (df["book_stock"] - df["expired_qty"]).clip(lower=0.0).round(4)

    # Split incoming POs into Approved/Open (committed) vs Draft/Pending Approval
    committed_open: dict[str, float] = {}
    draft_po: dict[str, float] = {}
    item_meta = items_df.set_index("item_code").to_dict("index")
    for _, p in po_df.iterrows():
        code = p["item_code"]
        if code not in item_meta:
            continue
        rem = max(float(p["qty"]) - float(p["received_qty"]), 0.0)
        if rem <= 0:
            continue
        try:
            rem_stk = convert_to_stock_unit(rem, p["unit"], item_meta[code]["stock_unit"], item_meta[code]["density"])
        except ValueError:
            rem_stk = rem
        st = str(p["status"]).strip().lower()
        if st in ("open", "partially received", "approved"):
            committed_open[code] = committed_open.get(code, 0.0) + rem_stk
        else:
            draft_po[code] = draft_po.get(code, 0.0) + rem_stk

    df["open_po_qty"] = df["item_code"].map(committed_open).fillna(0.0).round(4)
    df["draft_po_qty"] = df["item_code"].map(draft_po).fillna(0.0).round(4)

    def _status(r: pd.Series) -> str:
        if r["book_stock"] < 0:
            return "NEGATIVE STOCK"
        if r["book_stock"] < r["reorder_level"]:
            return "BELOW REORDER"
        if r["usable_stock"] < r["reorder_level"]:
            return "BELOW REORDER (EXPIRED)"
        if r["usable_stock"] == r["reorder_level"]:
            return "AT REORDER"
        return "OK"

    df["stock_status"] = df.apply(_status, axis=1)
    return df


def get_requests_df() -> pd.DataFrame:
    with open_conn() as conn:
        return pd.read_sql_query(
            "SELECT * FROM lab_requests ORDER BY id DESC", conn
        )


def get_purchase_orders_df() -> pd.DataFrame:
    with open_conn() as conn:
        return pd.read_sql_query(
            "SELECT * FROM purchase_orders ORDER BY id DESC", conn
        )


def get_quotes_df() -> pd.DataFrame:
    with open_conn() as conn:
        return pd.read_sql_query(
            "SELECT * FROM quote_comparison ORDER BY item_code, price_rank", conn
        )


def get_ledger_df(limit: int = 300) -> pd.DataFrame:
    with open_conn() as conn:
        return pd.read_sql_query(
            f"SELECT * FROM stock_ledger ORDER BY id DESC LIMIT {int(limit)}", conn
        )


def get_data_quality_df() -> pd.DataFrame:
    with open_conn() as conn:
        return pd.read_sql_query("SELECT * FROM data_quality_log ORDER BY id", conn)


def get_activity_log_df(limit: int = 100) -> pd.DataFrame:
    with open_conn() as conn:
        return pd.read_sql_query(f"SELECT * FROM activity_log ORDER BY id DESC LIMIT {int(limit)}", conn)


def get_expired_lots_df() -> pd.DataFrame:
    with open_conn() as conn:
        return pd.read_sql_query("SELECT * FROM expired_lots WHERE remaining_qty > 0 ORDER BY item_code", conn)


# ---------------------------------------------------------------------------
# TRANSACTIONAL MUTATIONS
# ---------------------------------------------------------------------------

def _next_txn_id(conn: sqlite3.Connection) -> str:
    rows = conn.execute("SELECT txn_id FROM stock_ledger").fetchall()
    max_num = 1002
    for r in rows:
        tid = str(r["txn_id"])
        if tid.startswith("T") and tid[1:].isdigit():
            max_num = max(max_num, int(tid[1:]))
    return f"T{max_num + 1:05d}"


def _next_po_no(conn: sqlite3.Connection, prefix: str = "PO-26-") -> str:
    rows = conn.execute("SELECT po_no FROM purchase_orders").fetchall()
    max_num = 68 if prefix == "PO-26-" else 7
    for r in rows:
        p = str(r["po_no"])
        if p.startswith(prefix):
            tail = p[len(prefix):]
            if tail.isdigit():
                max_num = max(max_num, int(tail))
    return f"{prefix}{max_num + 1:03d}"


def _next_grn_no(conn: sqlite3.Connection) -> str:
    rows = conn.execute("SELECT grn_ref FROM purchase_orders WHERE grn_ref IS NOT NULL").fetchall()
    max_num = 66
    for r in rows:
        g = str(r["grn_ref"])
        if "GRN-" in g:
            part = g.split("GRN-")[-1].split()[0].split(",")[0]
            if part.isdigit():
                max_num = max(max_num, int(part))
    return f"GRN-{max_num + 1:04d}"


def add_lab_request_rows(
    requester: str,
    msg_date: str,
    original_message: str,
    parsed_items: list[dict[str, Any]],
) -> list[int]:
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    created_ids: list[int] = []
    with open_conn() as conn:
        max_src = conn.execute("SELECT COALESCE(MAX(source_req_no), 0) FROM lab_requests").fetchone()[0]
        next_src = int(max_src) + 1
        for item in parsed_items:
            flags = item.get("human_check_flags", [])
            flags_str = "; ".join(flags) if isinstance(flags, list) else str(flags or "")
            raw_status = item.get("request_status", "Active")
            if raw_status == "Cancellation":
                status = "Cancellation"
            elif flags_str:
                status = "Needs Human Check"
            else:
                status = "Ready to Issue"

            cur = conn.execute(
                """INSERT INTO lab_requests
                   (source_req_no, message_date, requester, original_message, item_code, item_name,
                    requested_qty, original_unit, stock_unit_qty, stock_unit, project, needed_by_date,
                    needed_by_basis, request_status, human_check_required, human_check_flags, updated_at)
                   VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
                (
                    next_src,
                    msg_date,
                    requester.strip(),
                    original_message.strip(),
                    item.get("item_code"),
                    item.get("item_name"),
                    item.get("requested_qty"),
                    item.get("original_unit"),
                    item.get("stock_unit_qty"),
                    item.get("stock_unit"),
                    item.get("project"),
                    item.get("needed_by_date"),
                    item.get("needed_by_basis", "Form / Live intake"),
                    status,
                    1 if flags_str else 0,
                    flags_str,
                    now_str,
                ),
            )
            created_ids.append(int(cur.lastrowid))
        conn.execute(
            "INSERT INTO activity_log (event_time, actor, action, entity_ref, details) VALUES (?,?,?,?,?)",
            (now_str, requester.strip(), "New Lab Request", f"REQ-#{next_src}", original_message[:120]),
        )
        conn.commit()
    return created_ids


def resolve_lab_request(
    request_id: int,
    item_code: str,
    stock_unit_qty: float,
    project: str,
    needed_by_date: str,
    actor: str,
    note: str = "",
) -> None:
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    with open_conn() as conn:
        item = conn.execute("SELECT item_name, stock_unit FROM items WHERE item_code = ?", (item_code,)).fetchone()
        if not item:
            raise ValueError(f"Unknown item_code: {item_code}")
        conn.execute(
            """UPDATE lab_requests
               SET item_code = ?, item_name = ?, requested_qty = ?, original_unit = ?,
                   stock_unit_qty = ?, stock_unit = ?, project = ?, needed_by_date = ?,
                   request_status = 'Ready to Issue', human_check_required = 0,
                   human_check_flags = '', resolution_note = ?, updated_at = ?
               WHERE id = ?""",
            (
                item_code,
                item["item_name"],
                float(stock_unit_qty),
                item["stock_unit"],
                float(stock_unit_qty),
                item["stock_unit"],
                project.strip(),
                needed_by_date,
                note or "Confirmed by storekeeper",
                now_str,
                request_id,
            ),
        )
        conn.execute(
            "INSERT INTO activity_log (event_time, actor, action, entity_ref, details) VALUES (?,?,?,?,?)",
            (now_str, actor, "Resolved Request Check", f"REQ-ID-{request_id}", f"{item_code}: {stock_unit_qty} {item['stock_unit']} for {project}"),
        )
        conn.commit()


def cancel_or_close_request(request_id: int, status: str, actor: str, note: str) -> None:
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    with open_conn() as conn:
        conn.execute(
            """UPDATE lab_requests
               SET request_status = ?, human_check_required = 0, resolution_note = ?, updated_at = ?
               WHERE id = ?""",
            (status, note, now_str, request_id),
        )
        conn.execute(
            "INSERT INTO activity_log (event_time, actor, action, entity_ref, details) VALUES (?,?,?,?,?)",
            (now_str, actor, f"Request {status}", f"REQ-ID-{request_id}", note),
        )
        conn.commit()


def issue_material(
    item_code: str,
    qty_in_stock_unit: float,
    project: str,
    requester: str,
    entered_by: str,
    issue_date: str | None = None,
    request_id: int | None = None,
    remarks: str = "",
) -> dict[str, Any]:
    """Issue material against usable stock, update ledger & request, and return post-issue stock."""
    if qty_in_stock_unit <= 0:
        raise ValueError("Issue quantity must be greater than zero.")

    stock_df = get_live_stock_df().set_index("item_code")
    if item_code not in stock_df.index:
        raise ValueError(f"Item {item_code} not found in Item Master.")
    row = stock_df.loc[item_code]
    usable = float(row["usable_stock"])
    if qty_in_stock_unit > usable + 1e-6:
        raise ValueError(
            f"Insufficient usable stock for {item_code} ({row['item_name']}): "
            f"requested {qty_in_stock_unit:g} {row['stock_unit']}, usable {usable:g} {row['stock_unit']} "
            f"(expired {float(row['expired_qty']):g} {row['stock_unit']} excluded)."
        )

    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    txn_dt = issue_date or datetime.now().strftime("%Y-%m-%d")

    with open_conn() as conn:
        txn_id = _next_txn_id(conn)
        conn.execute(
            """INSERT INTO stock_ledger
               (txn_id, txn_date, txn_type, item_code, item_name_raw, qty, unit, stock_unit_qty,
                project, ref, entered_by, remarks, created_at)
               VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)""",
            (
                txn_id,
                txn_dt,
                "ISSUE",
                item_code,
                row["item_name"],
                float(qty_in_stock_unit),
                row["stock_unit"],
                -round(float(qty_in_stock_unit), 4),
                project or None,
                f"REQ-ID-{request_id}" if request_id else "Direct Issue",
                entered_by,
                remarks or f"Issued to {requester}",
                now_str,
            ),
        )
        if request_id is not None:
            conn.execute(
                """UPDATE lab_requests
                   SET request_status = 'Issued', human_check_required = 0,
                       issued_qty = ?, issue_txn_id = ?, updated_at = ?
                   WHERE id = ?""",
                (float(qty_in_stock_unit), txn_id, now_str, request_id),
            )
        conn.execute(
            "INSERT INTO activity_log (event_time, actor, action, entity_ref, details) VALUES (?,?,?,?,?)",
            (now_str, entered_by, "Material Issued", txn_id, f"{item_code}: -{qty_in_stock_unit:g} {row['stock_unit']} to {requester} ({project})"),
        )
        conn.commit()

    updated = get_live_stock_df().set_index("item_code").loc[item_code]
    return {
        "txn_id": txn_id,
        "new_book_stock": float(updated["book_stock"]),
        "new_usable_stock": float(updated["usable_stock"]),
        "reorder_level": float(updated["reorder_level"]),
        "below_reorder": float(updated["usable_stock"]) < float(updated["reorder_level"]),
        "open_po_qty": float(updated["open_po_qty"]),
    }


def record_return_or_adjustment(
    txn_type: str,
    item_code: str,
    qty_delta: float,
    entered_by: str,
    project: str | None = None,
    lot_no: str | None = None,
    remarks: str = "",
) -> str:
    """Record a RETURN (positive) or ADJUST (signed) or expired lot write-off."""
    if txn_type not in ("RETURN", "ADJUST"):
        raise ValueError("txn_type must be RETURN or ADJUST")
    if txn_type == "RETURN" and qty_delta <= 0:
        raise ValueError("Return quantity must be positive.")

    items = get_items_dict()
    if item_code not in items:
        raise ValueError(f"Unknown item {item_code}")
    item = items[item_code]
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    today_str = datetime.now().strftime("%Y-%m-%d")

    with open_conn() as conn:
        txn_id = _next_txn_id(conn)
        conn.execute(
            """INSERT INTO stock_ledger
               (txn_id, txn_date, txn_type, item_code, item_name_raw, qty, unit, stock_unit_qty,
                lot_no, project, ref, entered_by, remarks, created_at)
               VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
            (
                txn_id,
                today_str,
                txn_type,
                item_code,
                item["item_name"],
                float(qty_delta),
                item["stock_unit"],
                round(float(qty_delta), 4),
                lot_no or None,
                project or None,
                "STORE-ADJ" if txn_type == "ADJUST" else "STORE-RET",
                entered_by,
                remarks,
                now_str,
            ),
        )
        # If adjusting/writing off an expired lot, reduce remaining_qty on expired_lots
        if txn_type == "ADJUST" and lot_no and qty_delta < 0:
            exp_row = conn.execute(
                "SELECT id, remaining_qty FROM expired_lots WHERE item_code = ? AND lot_no = ?",
                (item_code, lot_no),
            ).fetchone()
            if exp_row:
                new_rem = max(float(exp_row["remaining_qty"]) + float(qty_delta), 0.0)
                conn.execute(
                    "UPDATE expired_lots SET remaining_qty = ?, status = ? WHERE id = ?",
                    (round(new_rem, 4), "Disposed / Written Off" if new_rem == 0 else "Partially Written Off", exp_row["id"]),
                )
        conn.execute(
            "INSERT INTO activity_log (event_time, actor, action, entity_ref, details) VALUES (?,?,?,?,?)",
            (now_str, entered_by, f"Stock {txn_type}", txn_id, f"{item_code}: {qty_delta:+g} {item['stock_unit']} ({remarks})"),
        )
        conn.commit()
    return txn_id


def draft_purchase_order(
    vendor_code: str,
    item_code: str,
    qty: float,
    rate_ex_gst: float,
    rate_basis: str,
    rationale: str,
    drafted_by: str,
    linked_request_id: int | None = None,
) -> dict[str, Any]:
    if qty <= 0:
        raise ValueError("Order quantity must be positive.")
    items = get_items_dict()
    if item_code not in items:
        raise ValueError(f"Unknown item {item_code}")
    item = items[item_code]
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    today_dt = pd.Timestamp.now().normalize()

    with open_conn() as conn:
        vendor = conn.execute("SELECT * FROM vendors WHERE vendor_code = ?", (vendor_code,)).fetchone()
        if not vendor:
            raise ValueError(f"Unknown vendor {vendor_code}")
        po_no = _next_po_no(conn, prefix="DPO-2026-")
        exp_date = (today_dt + pd.Timedelta(days=int(vendor["lead_time_days"]))).strftime("%Y-%m-%d")
        line_val = round(float(qty) * float(rate_ex_gst), 2)
        min_ov = float(vendor["min_order_value"])
        below_moq = line_val < min_ov
        status = "On Hold - Check Needed" if below_moq else "Pending Approval"
        notes = f"Below vendor MOQ (Rs {min_ov:,.0f}); combine or confirm waiver" if below_moq else "Ready for Manager approval"

        conn.execute(
            """INSERT INTO purchase_orders
               (po_no, po_date, vendor_code, vendor_name, item_code, item_name, qty, unit,
                rate_ex_gst, line_value_ex_gst, expected_date, received_qty, status,
                rationale, rate_basis, linked_request_id, drafted_by, notes, updated_at)
               VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
            (
                po_no,
                today_dt.strftime("%Y-%m-%d"),
                vendor_code,
                vendor["vendor_name"],
                item_code,
                item["item_name"],
                float(qty),
                item["stock_unit"],
                float(rate_ex_gst),
                line_val,
                exp_date,
                0.0,
                status,
                rationale,
                rate_basis,
                linked_request_id,
                drafted_by,
                notes,
                now_str,
            ),
        )
        if linked_request_id is not None:
            conn.execute(
                "UPDATE lab_requests SET request_status = 'PO Drafted', linked_po_no = ?, updated_at = ? WHERE id = ?",
                (po_no, now_str, linked_request_id),
            )
        conn.execute(
            "INSERT INTO activity_log (event_time, actor, action, entity_ref, details) VALUES (?,?,?,?,?)",
            (now_str, drafted_by, "PO Drafted", po_no, f"{item_code} x {qty:g} {item['stock_unit']} @ Rs {rate_ex_gst:g} from {vendor['vendor_name']}"),
        )
        conn.commit()
    return {"po_no": po_no, "status": status, "line_value_ex_gst": line_val, "expected_date": exp_date, "below_moq": below_moq}


def update_po_status(po_no: str, new_status: str, actor: str, notes: str = "") -> None:
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    with open_conn() as conn:
        if new_status == "Approved":
            conn.execute(
                """UPDATE purchase_orders
                   SET status = 'Approved', approved_by = ?, approved_at = ?, notes = ?, updated_at = ?
                   WHERE po_no = ?""",
                (actor, now_str, notes or "Approved for dispatch", now_str, po_no),
            )
        else:
            conn.execute(
                "UPDATE purchase_orders SET status = ?, notes = ?, updated_at = ? WHERE po_no = ?",
                (new_status, notes, now_str, po_no),
            )
        conn.execute(
            "INSERT INTO activity_log (event_time, actor, action, entity_ref, details) VALUES (?,?,?,?,?)",
            (now_str, actor, f"PO {new_status}", po_no, notes),
        )
        conn.commit()


def receive_grn(
    po_no: str,
    received_now_qty: float,
    lot_no: str,
    expiry_date: str | None,
    entered_by: str,
    remarks: str = "",
) -> dict[str, Any]:
    if received_now_qty <= 0:
        raise ValueError("Received quantity must be greater than zero.")
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    today_str = datetime.now().strftime("%Y-%m-%d")

    with open_conn() as conn:
        po = conn.execute("SELECT * FROM purchase_orders WHERE po_no = ?", (po_no,)).fetchone()
        if not po:
            raise ValueError(f"PO {po_no} not found.")
        if po["status"] not in ("Approved", "Open", "Partially received", "Partially Received"):
            raise ValueError(f"PO {po_no} must be Approved/Open before receiving goods (current: {po['status']}).")

        item = conn.execute("SELECT * FROM items WHERE item_code = ?", (po["item_code"],)).fetchone()
        stk_qty = convert_to_stock_unit(received_now_qty, po["unit"], item["stock_unit"], item["density"])
        grn_no = _next_grn_no(conn)
        txn_id = _next_txn_id(conn)

        conn.execute(
            """INSERT INTO stock_ledger
               (txn_id, txn_date, txn_type, item_code, item_name_raw, qty, unit, stock_unit_qty,
                lot_no, expiry, project, ref, entered_by, remarks, created_at)
               VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
            (
                txn_id,
                today_str,
                "GRN",
                po["item_code"],
                po["item_name"],
                float(received_now_qty),
                po["unit"],
                round(float(stk_qty), 4),
                lot_no.strip(),
                expiry_date or None,
                None,
                f"{grn_no} / {po_no}",
                entered_by,
                remarks or f"Received against {po_no}",
                now_str,
            ),
        )

        new_rec = float(po["received_qty"]) + float(received_now_qty)
        new_status = "Closed" if new_rec >= float(po["qty"]) - 1e-6 else "Partially Received"
        prev_grn = po["grn_ref"] or ""
        grn_ref = f"{prev_grn}, {grn_no}".strip(", ")
        conn.execute(
            """UPDATE purchase_orders
               SET received_qty = ?, status = ?, grn_ref = ?, updated_at = ?
               WHERE po_no = ?""",
            (round(new_rec, 4), new_status, grn_ref, now_str, po_no),
        )
        conn.execute(
            "INSERT INTO activity_log (event_time, actor, action, entity_ref, details) VALUES (?,?,?,?,?)",
            (now_str, entered_by, "GRN Received", f"{grn_no} / {po_no}", f"{po['item_code']}: +{received_now_qty:g} {po['unit']} (Lot {lot_no})"),
        )
        conn.commit()

    return {"grn_no": grn_no, "txn_id": txn_id, "new_po_status": new_status, "added_stock_units": round(stk_qty, 4)}
