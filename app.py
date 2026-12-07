import os
import io
import json
import uuid
import shutil
import hashlib
import sqlite3
from datetime import date, datetime, timedelta
from decimal import Decimal, ROUND_HALF_UP, InvalidOperation
from typing import Any, Dict, List, Optional, Tuple

import numpy as np
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import requests
import streamlit as st
import streamlit.components.v1 as components
from fpdf import FPDF
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill

# ==============================================================================
# CONFIGURATION & CONSTANTS
# ==============================================================================
st.set_page_config(
    page_title="Fin Pro — Universal Business Financial Platform",
    page_icon="💼",
    layout="wide",
    initial_sidebar_state="expanded",
)

DB_PATH = os.environ.get("FINPRO_DB_PATH", "fin_pro.db")
BACKUP_DIR = "backups"
Q2 = Decimal("0.01")

INDUSTRIES = [
    "Retail & E-Commerce",
    "IT & Software",
    "Services & Consulting",
    "Wholesale & Trading",
    "Manufacturing",
    "Restaurant & Food",
    "Healthcare & Pharmacy",
    "Logistics & Transport",
    "Real Estate & Construction",
    "Other",
]

CURRENCIES = {
    "PKR": "PKR ",
    "USD": "$",
    "EUR": "€",
    "GBP": "£",
    "AED": "AED ",
    "SAR": "SAR ",
    "INR": "₹",
    "CAD": "C$",
    "AUD": "A$",
}

EXPENSE_CATEGORIES = [
    "Salaries and Wages",
    "Rent",
    "Utilities",
    "Marketing and Advertising",
    "Transportation",
    "Inventory Purchases",
    "Raw Materials",
    "Office Expenses",
    "Equipment",
    "Maintenance",
    "Taxes",
    "Insurance",
    "Administrative Expenses",
    "Other Expenses",
]

PAYMENT_METHODS = ["Cash", "Bank Transfer", "Card", "Cheque", "Mobile Wallet", "Credit (Unpaid)"]

PROVIDER_CONFIG = {
    "Groq": {
        "base_url": "https://api.groq.com/openai/v1/chat/completions",
        "env_var": "GROQ_API_KEY",
        "models": ["openai/gpt-oss-120b", "llama-3.3-70b-versatile", "llama-3.1-8b-instant", "mixtral-8x7b-32768"],
    },
    "xAI (Grok)": {
        "base_url": "https://api.x.ai/v1/chat/completions",
        "env_var": "XAI_API_KEY",
        "models": ["grok-2-latest", "grok-beta"],
    },
    "OpenAI": {
        "base_url": "https://api.openai.com/v1/chat/completions",
        "env_var": "OPENAI_API_KEY",
        "models": ["gpt-4o-mini", "gpt-4o"],
    },
}


# ==============================================================================
# DECIMAL & AUTH HELPERS
# ==============================================================================
def to_decimal(val: Any, default: str = "0.00") -> Decimal:
    if val is None or val == "":
        return Decimal(default)
    if isinstance(val, Decimal):
        return val.quantize(Q2, rounding=ROUND_HALF_UP)
    try:
        return Decimal(str(val).replace(",", "").strip()).quantize(Q2, rounding=ROUND_HALF_UP)
    except (InvalidOperation, ValueError):
        return Decimal(default)


def dec_str(val: Any) -> str:
    return str(to_decimal(val))


def fmt_money(val: Any, currency: str) -> str:
    sym = CURRENCIES.get(currency, f"{currency} ")
    if val is None:
        return "Insufficient Data"
    num = float(val)
    return f"-{sym}{abs(num):,.2f}" if num < 0 else f"{sym}{num:,.2f}"


def pct(num: Decimal, den: Decimal) -> Optional[Decimal]:
    if den == Decimal("0.00"):
        return None
    return ((num / den) * Decimal("100")).quantize(Q2, rounding=ROUND_HALF_UP)


def gen_tx(prefix: str = "TXN") -> str:
    return f"{prefix}-{datetime.now().strftime('%Y%m%d%H%M%S')}-{uuid.uuid4().hex[:6].upper()}"


def hash_password(password: str, salt: Optional[str] = None) -> str:
    salt = salt or os.urandom(16).hex()
    dk = hashlib.pbkdf2_hmac("sha256", password.encode("utf-8"), salt.encode("utf-8"), 100_000)
    return f"{salt}${dk.hex()}"


def verify_password(password: str, stored_hash: str) -> bool:
    try:
        salt, hex_hash = stored_hash.split("$", 1)
        dk = hashlib.pbkdf2_hmac("sha256", password.encode("utf-8"), salt.encode("utf-8"), 100_000)
        return dk.hex() == hex_hash
    except Exception:
        return False


# ==============================================================================
# DATABASE LAYER (SQLITE)
# ==============================================================================
def get_conn(db_path: str = DB_PATH) -> sqlite3.Connection:
    conn = sqlite3.connect(db_path, check_same_thread=False)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA foreign_keys = ON;")
    return conn


def init_db(db_path: str = DB_PATH) -> None:
    conn = get_conn(db_path)
    cur = conn.cursor()
    cur.executescript("""
    CREATE TABLE IF NOT EXISTS users (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        username TEXT UNIQUE NOT NULL,
        password_hash TEXT NOT NULL,
        role TEXT NOT NULL DEFAULT 'Viewer',
        full_name TEXT NOT NULL,
        is_active INTEGER NOT NULL DEFAULT 1,
        created_at TEXT NOT NULL
    );
    CREATE TABLE IF NOT EXISTS businesses (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        name TEXT NOT NULL,
        industry TEXT NOT NULL DEFAULT 'Retail & E-Commerce',
        currency TEXT NOT NULL DEFAULT 'PKR',
        opening_cash_balance TEXT NOT NULL DEFAULT '0.00',
        address TEXT DEFAULT '',
        created_at TEXT NOT NULL
    );
    CREATE TABLE IF NOT EXISTS products (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        sku TEXT UNIQUE NOT NULL,
        name TEXT NOT NULL,
        category TEXT DEFAULT 'General',
        purchase_price TEXT NOT NULL DEFAULT '0.00',
        selling_price TEXT NOT NULL DEFAULT '0.00',
        opening_stock TEXT NOT NULL DEFAULT '0.00',
        min_stock_level TEXT NOT NULL DEFAULT '5.00',
        is_service INTEGER NOT NULL DEFAULT 0,
        created_at TEXT NOT NULL
    );
    CREATE TABLE IF NOT EXISTS inventory_movements (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        product_id INTEGER NOT NULL,
        movement_type TEXT NOT NULL,
        quantity TEXT NOT NULL,
        unit_cost TEXT NOT NULL DEFAULT '0.00',
        reference_id TEXT,
        movement_date TEXT NOT NULL,
        notes TEXT DEFAULT '',
        FOREIGN KEY (product_id) REFERENCES products(id)
    );
    CREATE TABLE IF NOT EXISTS customers (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        name TEXT UNIQUE NOT NULL,
        created_at TEXT NOT NULL
    );
    CREATE TABLE IF NOT EXISTS suppliers (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        name TEXT UNIQUE NOT NULL,
        created_at TEXT NOT NULL
    );
    CREATE TABLE IF NOT EXISTS sales (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        transaction_id TEXT UNIQUE NOT NULL,
        invoice_number TEXT UNIQUE NOT NULL,
        customer_id INTEGER,
        customer_name TEXT NOT NULL,
        product_id INTEGER,
        product_name TEXT NOT NULL,
        quantity TEXT NOT NULL,
        selling_price TEXT NOT NULL,
        gross_amount TEXT NOT NULL,
        discount TEXT NOT NULL DEFAULT '0.00',
        tax_amount TEXT NOT NULL DEFAULT '0.00',
        total_amount TEXT NOT NULL,
        payment_method TEXT NOT NULL,
        payment_status TEXT NOT NULL,
        sale_date TEXT NOT NULL,
        notes TEXT DEFAULT '',
        created_at TEXT NOT NULL
    );
    CREATE TABLE IF NOT EXISTS sales_returns (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        transaction_id TEXT UNIQUE NOT NULL,
        sale_id INTEGER,
        invoice_number TEXT NOT NULL,
        product_id INTEGER,
        product_name TEXT NOT NULL,
        quantity TEXT NOT NULL,
        return_amount TEXT NOT NULL,
        return_date TEXT NOT NULL,
        reason TEXT DEFAULT '',
        created_at TEXT NOT NULL
    );
    CREATE TABLE IF NOT EXISTS expenses (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        transaction_id TEXT UNIQUE NOT NULL,
        expense_date TEXT NOT NULL,
        vendor TEXT NOT NULL,
        category TEXT NOT NULL,
        amount TEXT NOT NULL,
        payment_method TEXT NOT NULL,
        payment_status TEXT NOT NULL DEFAULT 'Paid',
        invoice_ref TEXT DEFAULT '',
        description TEXT DEFAULT '',
        is_recurring INTEGER NOT NULL DEFAULT 0,
        receipt_filename TEXT DEFAULT '',
        created_at TEXT NOT NULL
    );
    CREATE TABLE IF NOT EXISTS accounts_receivable (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        invoice_number TEXT UNIQUE NOT NULL,
        customer_id INTEGER,
        customer_name TEXT NOT NULL,
        invoice_date TEXT NOT NULL,
        due_date TEXT NOT NULL,
        invoice_amount TEXT NOT NULL,
        amount_received TEXT NOT NULL DEFAULT '0.00',
        status TEXT NOT NULL DEFAULT 'Open'
    );
    CREATE TABLE IF NOT EXISTS accounts_payable (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        invoice_number TEXT UNIQUE NOT NULL,
        supplier_id INTEGER,
        supplier_name TEXT NOT NULL,
        invoice_date TEXT NOT NULL,
        due_date TEXT NOT NULL,
        invoice_amount TEXT NOT NULL,
        amount_paid TEXT NOT NULL DEFAULT '0.00',
        status TEXT NOT NULL DEFAULT 'Open'
    );
    CREATE TABLE IF NOT EXISTS payments (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        transaction_id TEXT UNIQUE NOT NULL,
        payment_type TEXT NOT NULL,
        category TEXT NOT NULL,
        reference_type TEXT DEFAULT '',
        reference_id TEXT DEFAULT '',
        party_name TEXT NOT NULL,
        amount TEXT NOT NULL,
        payment_method TEXT NOT NULL,
        payment_date TEXT NOT NULL,
        notes TEXT DEFAULT '',
        created_at TEXT NOT NULL
    );
    CREATE TABLE IF NOT EXISTS assets (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        name TEXT NOT NULL,
        asset_type TEXT NOT NULL,
        is_current INTEGER NOT NULL DEFAULT 1,
        value TEXT NOT NULL,
        as_of_date TEXT NOT NULL,
        notes TEXT DEFAULT ''
    );
    CREATE TABLE IF NOT EXISTS liabilities (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        name TEXT NOT NULL,
        liability_type TEXT NOT NULL,
        is_current INTEGER NOT NULL DEFAULT 1,
        amount TEXT NOT NULL,
        as_of_date TEXT NOT NULL,
        notes TEXT DEFAULT ''
    );
    CREATE TABLE IF NOT EXISTS budgets (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        period_type TEXT NOT NULL,
        period_label TEXT NOT NULL,
        start_date TEXT NOT NULL,
        end_date TEXT NOT NULL,
        sales_target TEXT NOT NULL DEFAULT '0.00',
        expense_budget TEXT NOT NULL DEFAULT '0.00',
        salary_budget TEXT NOT NULL DEFAULT '0.00',
        marketing_budget TEXT NOT NULL DEFAULT '0.00',
        profit_target TEXT NOT NULL DEFAULT '0.00',
        UNIQUE(period_type, period_label)
    );
    CREATE TABLE IF NOT EXISTS financial_transactions (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        transaction_id TEXT UNIQUE NOT NULL,
        tx_date TEXT NOT NULL,
        tx_type TEXT NOT NULL,
        category TEXT NOT NULL,
        amount TEXT NOT NULL,
        cash_impact TEXT NOT NULL DEFAULT '0.00',
        reference_table TEXT NOT NULL,
        reference_id TEXT NOT NULL,
        description TEXT DEFAULT '',
        created_at TEXT NOT NULL
    );
    CREATE TABLE IF NOT EXISTS audit_logs (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        username TEXT NOT NULL,
        action TEXT NOT NULL,
        table_name TEXT NOT NULL,
        record_id TEXT DEFAULT '',
        details TEXT DEFAULT '',
        timestamp TEXT NOT NULL
    );
    """)

    if cur.execute("SELECT COUNT(*) FROM users").fetchone()[0] == 0:
        now = datetime.now().isoformat()
        cur.executemany(
            "INSERT INTO users (username, password_hash, role, full_name, is_active, created_at) VALUES (?, ?, ?, ?, 1, ?)",
            [
                ("admin", hash_password("admin123"), "Admin", "Administrator", now),
                ("manager", hash_password("manager123"), "Manager", "Business Manager", now),
                ("accountant", hash_password("acc123"), "Accountant", "Accountant", now),
                ("viewer", hash_password("view123"), "Viewer", "Viewer", now),
            ],
        )

    if cur.execute("SELECT COUNT(*) FROM businesses").fetchone()[0] == 0:
        cur.execute(
            "INSERT INTO businesses (name, industry, currency, opening_cash_balance, address, created_at) VALUES (?, ?, ?, ?, ?, ?)",
            ("Fin Pro Demo Enterprise", "Retail & E-Commerce", "PKR", "1000000.00", "Main Business District", datetime.now().isoformat()),
        )

    conn.commit()
    conn.close()


def log_audit(username: str, action: str, table_name: str, record_id: str = "", details: str = "", db_path: str = DB_PATH) -> None:
    conn = get_conn(db_path)
    conn.execute(
        "INSERT INTO audit_logs (username, action, table_name, record_id, details, timestamp) VALUES (?, ?, ?, ?, ?, ?)",
        (username, action, table_name, str(record_id), details, datetime.now().isoformat()),
    )
    conn.commit()
    conn.close()


def fetch_df(query: str, params: Tuple = (), db_path: str = DB_PATH) -> pd.DataFrame:
    conn = get_conn(db_path)
    try:
        return pd.read_sql_query(query, conn, params=params)
    finally:
        conn.close()


def authenticate_user(username: str, password: str, db_path: str = DB_PATH) -> Optional[Dict[str, Any]]:
    conn = get_conn(db_path)
    row = conn.execute("SELECT * FROM users WHERE username = ? AND is_active = 1", (username.strip(),)).fetchone()
    conn.close()
    if row and verify_password(password, row["password_hash"]):
        return dict(row)
    return None


def get_business_profile(db_path: str = DB_PATH) -> Dict[str, Any]:
    conn = get_conn(db_path)
    row = conn.execute("SELECT * FROM businesses ORDER BY id ASC LIMIT 1").fetchone()
    conn.close()
    return dict(row) if row else {
        "id": 1, "name": "Fin Pro Business", "industry": "Retail & E-Commerce",
        "currency": "PKR", "opening_cash_balance": "0.00", "address": "",
    }


def update_business_profile(name: str, industry: str, currency: str, opening_cash: Any, address: str = "", username: str = "admin", db_path: str = DB_PATH) -> None:
    conn = get_conn(db_path)
    conn.execute(
        "UPDATE businesses SET name = ?, industry = ?, currency = ?, opening_cash_balance = ?, address = ? WHERE id = 1",
        (name.strip() or "My Business", industry, currency, dec_str(opening_cash), address.strip()),
    )
    conn.commit()
    conn.close()
    log_audit(username, "UPDATE", "businesses", "1", f"Updated profile: {name} ({industry}, {currency})", db_path)


# ==============================================================================
# TRANSACTIONAL CRUD (ADD & DELETE FOR EVERY ENTRY)
# ==============================================================================
def add_product(sku: str, name: str, category: str, purchase_price: Any, selling_price: Any, opening_stock: Any, min_stock: Any, is_service: int = 0, username: str = "admin", db_path: str = DB_PATH) -> Tuple[bool, str]:
    conn = get_conn(db_path)
    try:
        cur = conn.cursor()
        if cur.execute("SELECT id FROM products WHERE sku = ?", (sku.strip(),)).fetchone():
            return False, f"Duplicate SKU '{sku}' already exists."
        now = datetime.now().isoformat()
        cur.execute(
            "INSERT INTO products (sku, name, category, purchase_price, selling_price, opening_stock, min_stock_level, is_service, created_at) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)",
            (sku.strip(), name.strip(), category.strip(), dec_str(purchase_price), dec_str(selling_price), dec_str(opening_stock), dec_str(min_stock), int(is_service), now),
        )
        pid = cur.lastrowid
        if to_decimal(opening_stock) > Decimal("0"):
            cur.execute(
                "INSERT INTO inventory_movements (product_id, movement_type, quantity, unit_cost, reference_id, movement_date, notes) VALUES (?, 'OPENING', ?, ?, ?, ?, ?)",
                (pid, dec_str(opening_stock), dec_str(purchase_price), sku.strip(), date.today().isoformat(), "Initial opening stock"),
            )
        conn.commit()
        log_audit(username, "INSERT", "products", str(pid), f"Added {sku} - {name}", db_path)
        return True, f"Product '{name}' added."
    except Exception as e:
        conn.rollback()
        return False, str(e)
    finally:
        conn.close()


def delete_product(product_id: int, username: str = "admin", db_path: str = DB_PATH) -> Tuple[bool, str]:
    conn = get_conn(db_path)
    try:
        cur = conn.cursor()
        prod = cur.execute("SELECT name, sku FROM products WHERE id = ?", (product_id,)).fetchone()
        if not prod:
            return False, "Product not found."
        cur.execute("DELETE FROM inventory_movements WHERE product_id = ?", (product_id,))
        cur.execute("UPDATE sales SET product_id = NULL WHERE product_id = ?", (product_id,))
        cur.execute("UPDATE sales_returns SET product_id = NULL WHERE product_id = ?", (product_id,))
        cur.execute("DELETE FROM products WHERE id = ?", (product_id,))
        conn.commit()
        log_audit(username, "DELETE", "products", str(product_id), f"Deleted {prod['sku']} - {prod['name']}", db_path)
        return True, f"Deleted product '{prod['name']}'."
    except Exception as e:
        conn.rollback()
        return False, str(e)
    finally:
        conn.close()


def record_inventory_movement(product_id: int, movement_type: str, quantity: Any, unit_cost: Any, movement_date: str, reference_id: str = "", notes: str = "", username: str = "admin", db_path: str = DB_PATH) -> Tuple[bool, str]:
    qty = to_decimal(quantity)
    if qty == Decimal("0"):
        return False, "Quantity cannot be zero."
    conn = get_conn(db_path)
    try:
        conn.execute(
            "INSERT INTO inventory_movements (product_id, movement_type, quantity, unit_cost, reference_id, movement_date, notes) VALUES (?, ?, ?, ?, ?, ?, ?)",
            (product_id, movement_type, dec_str(qty), dec_str(unit_cost), reference_id, movement_date, notes),
        )
        conn.commit()
        log_audit(username, "INSERT", "inventory_movements", str(product_id), f"{movement_type} qty={qty}", db_path)
        return True, "Stock movement recorded."
    except Exception as e:
        conn.rollback()
        return False, str(e)
    finally:
        conn.close()


def record_sale(invoice_number: str, customer_name: str, product_name: str, quantity: Any, selling_price: Any, discount: Any, tax_amount: Any, payment_method: str, payment_status: str, sale_date: str, due_date: Optional[str] = None, amount_paid_now: Optional[Any] = None, notes: str = "", username: str = "admin", db_path: str = DB_PATH) -> Tuple[bool, str]:
    qty = to_decimal(quantity)
    price = to_decimal(selling_price)
    disc = to_decimal(discount)
    tax = to_decimal(tax_amount)
    if qty <= Decimal("0") or price < Decimal("0"):
        return False, "Quantity must be positive and price cannot be negative."
    gross = (qty * price).quantize(Q2, rounding=ROUND_HALF_UP)
    total = (gross - disc + tax).quantize(Q2, rounding=ROUND_HALF_UP)
    if total < Decimal("0"):
        return False, "Total amount cannot be negative."

    conn = get_conn(db_path)
    try:
        cur = conn.cursor()
        if cur.execute("SELECT id FROM sales WHERE invoice_number = ?", (invoice_number.strip(),)).fetchone():
            return False, f"Duplicate invoice '{invoice_number}' already exists."

        cust = cur.execute("SELECT id FROM customers WHERE name = ?", (customer_name.strip(),)).fetchone()
        if cust:
            cust_id = cust["id"]
        else:
            cur.execute("INSERT INTO customers (name, created_at) VALUES (?, ?)", (customer_name.strip(), datetime.now().isoformat()))
            cust_id = cur.lastrowid

        prod = cur.execute("SELECT id, is_service, purchase_price FROM products WHERE name = ?", (product_name.strip(),)).fetchone()
        product_id = prod["id"] if prod else None

        tx_id = gen_tx("SAL")
        now = datetime.now().isoformat()
        cur.execute(
            """INSERT INTO sales (transaction_id, invoice_number, customer_id, customer_name, product_id, product_name,
               quantity, selling_price, gross_amount, discount, tax_amount, total_amount, payment_method, payment_status, sale_date, notes, created_at)
               VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)""",
            (tx_id, invoice_number.strip(), cust_id, customer_name.strip(), product_id, product_name.strip(),
             dec_str(qty), dec_str(price), dec_str(gross), dec_str(disc), dec_str(tax), dec_str(total),
             payment_method, payment_status, sale_date, notes, now),
        )
        sale_id = cur.lastrowid

        if prod and prod["is_service"] == 0:
            cur.execute(
                "INSERT INTO inventory_movements (product_id, movement_type, quantity, unit_cost, reference_id, movement_date, notes) VALUES (?, 'SALE', ?, ?, ?, ?, ?)",
                (product_id, dec_str(-qty), prod["purchase_price"], invoice_number.strip(), sale_date, f"Sale {invoice_number}"),
            )

        if payment_status == "Paid":
            cash_rec = total
        elif payment_status == "Partial":
            cash_rec = min(to_decimal(amount_paid_now), total)
        else:
            cash_rec = Decimal("0.00")

        if cash_rec > Decimal("0.00"):
            cur.execute(
                "INSERT INTO payments (transaction_id, payment_type, category, reference_type, reference_id, party_name, amount, payment_method, payment_date, notes, created_at) VALUES (?, 'INFLOW', 'Cash Sale', 'sales', ?, ?, ?, ?, ?, ?, ?)",
                (gen_tx("PAY"), invoice_number.strip(), customer_name.strip(), dec_str(cash_rec), payment_method, sale_date, f"Sale {invoice_number}", now),
            )

        if payment_status in ("Unpaid", "Partial") and cash_rec < total:
            ar_status = "Partial" if cash_rec > Decimal("0.00") else "Open"
            cur.execute(
                "INSERT INTO accounts_receivable (invoice_number, customer_id, customer_name, invoice_date, due_date, invoice_amount, amount_received, status) VALUES (?, ?, ?, ?, ?, ?, ?, ?)",
                (invoice_number.strip(), cust_id, customer_name.strip(), sale_date, due_date or sale_date, dec_str(total), dec_str(cash_rec), ar_status),
            )

        cur.execute(
            "INSERT INTO financial_transactions (transaction_id, tx_date, tx_type, category, amount, cash_impact, reference_table, reference_id, description, created_at) VALUES (?, ?, 'SALE', 'Sales Revenue', ?, ?, 'sales', ?, ?, ?)",
            (tx_id, sale_date, dec_str(total), dec_str(cash_rec), str(sale_id), f"Invoice {invoice_number}", now),
        )
        conn.commit()
        log_audit(username, "INSERT", "sales", invoice_number, f"Total {total}", db_path)
        return True, f"Sale '{invoice_number}' recorded ({dec_str(total)})."
    except Exception as e:
        conn.rollback()
        return False, str(e)
    finally:
        conn.close()


def delete_sale(invoice_number: str, username: str = "admin", db_path: str = DB_PATH) -> Tuple[bool, str]:
    conn = get_conn(db_path)
    try:
        cur = conn.cursor()
        sale = cur.execute("SELECT id, transaction_id FROM sales WHERE invoice_number = ?", (invoice_number.strip(),)).fetchone()
        if not sale:
            return False, f"Sale '{invoice_number}' not found."
        cur.execute("DELETE FROM inventory_movements WHERE reference_id = ? AND movement_type IN ('SALE', 'RETURN')", (invoice_number.strip(),))
        cur.execute("DELETE FROM payments WHERE reference_id = ? AND reference_type IN ('sales', 'accounts_receivable', 'sales_returns')", (invoice_number.strip(),))
        cur.execute("DELETE FROM accounts_receivable WHERE invoice_number = ?", (invoice_number.strip(),))
        cur.execute("DELETE FROM sales_returns WHERE invoice_number = ?", (invoice_number.strip(),))
        cur.execute("DELETE FROM financial_transactions WHERE transaction_id = ? OR reference_id = ?", (sale["transaction_id"], invoice_number.strip()))
        cur.execute("DELETE FROM sales WHERE id = ?", (sale["id"],))
        conn.commit()
        log_audit(username, "DELETE", "sales", invoice_number, "Deleted sale & reversed ledger", db_path)
        return True, f"Deleted sale '{invoice_number}'."
    except Exception as e:
        conn.rollback()
        return False, str(e)
    finally:
        conn.close()


def record_sales_return(invoice_number: str, product_name: str, quantity: Any, return_amount: Any, return_date: str, reason: str = "", username: str = "admin", db_path: str = DB_PATH) -> Tuple[bool, str]:
    qty, amt = to_decimal(quantity), to_decimal(return_amount)
    if qty <= 0 or amt <= 0:
        return False, "Return quantity and amount must be positive."
    conn = get_conn(db_path)
    try:
        cur = conn.cursor()
        sale = cur.execute("SELECT id, product_id, customer_name FROM sales WHERE invoice_number = ?", (invoice_number.strip(),)).fetchone()
        sale_id = sale["id"] if sale else None
        product_id = sale["product_id"] if sale else None
        cust_name = sale["customer_name"] if sale else "Customer"
        tx_id = gen_tx("RET")
        now = datetime.now().isoformat()
        cur.execute(
            "INSERT INTO sales_returns (transaction_id, sale_id, invoice_number, product_id, product_name, quantity, return_amount, return_date, reason, created_at) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)",
            (tx_id, sale_id, invoice_number.strip(), product_id, product_name.strip(), dec_str(qty), dec_str(amt), return_date, reason, now),
        )
        ret_id = cur.lastrowid
        if product_id is not None:
            p = cur.execute("SELECT is_service, purchase_price FROM products WHERE id = ?", (product_id,)).fetchone()
            if p and p["is_service"] == 0:
                cur.execute(
                    "INSERT INTO inventory_movements (product_id, movement_type, quantity, unit_cost, reference_id, movement_date, notes) VALUES (?, 'RETURN', ?, ?, ?, ?, ?)",
                    (product_id, dec_str(qty), p["purchase_price"], invoice_number.strip(), return_date, reason),
                )
        cur.execute(
            "INSERT INTO payments (transaction_id, payment_type, category, reference_type, reference_id, party_name, amount, payment_method, payment_date, notes, created_at) VALUES (?, 'OUTFLOW', 'Sales Return Refund', 'sales_returns', ?, ?, ?, 'Cash', ?, ?, ?)",
            (gen_tx("PAY"), invoice_number.strip(), cust_name, dec_str(amt), return_date, reason, now),
        )
        conn.commit()
        log_audit(username, "INSERT", "sales_returns", str(ret_id), f"Return {invoice_number} amt={amt}", db_path)
        return True, f"Sales return recorded ({dec_str(amt)})."
    except Exception as e:
        conn.rollback()
        return False, str(e)
    finally:
        conn.close()


def record_expense(expense_date: str, vendor: str, category: str, amount: Any, payment_method: str, payment_status: str = "Paid", due_date: Optional[str] = None, invoice_ref: str = "", description: str = "", is_recurring: int = 0, receipt_filename: str = "", username: str = "admin", db_path: str = DB_PATH) -> Tuple[bool, str]:
    amt = to_decimal(amount)
    if amt <= Decimal("0"):
        return False, "Expense amount must be positive."
    conn = get_conn(db_path)
    try:
        cur = conn.cursor()
        if invoice_ref.strip():
            if cur.execute("SELECT id FROM expenses WHERE invoice_ref = ? AND vendor = ? AND expense_date = ?", (invoice_ref.strip(), vendor.strip(), expense_date)).fetchone():
                return False, f"Duplicate expense ref '{invoice_ref}'."

        sup = cur.execute("SELECT id FROM suppliers WHERE name = ?", (vendor.strip(),)).fetchone()
        if sup:
            sup_id = sup["id"]
        else:
            cur.execute("INSERT INTO suppliers (name, created_at) VALUES (?, ?)", (vendor.strip(), datetime.now().isoformat()))
            sup_id = cur.lastrowid

        tx_id = gen_tx("EXP")
        now = datetime.now().isoformat()
        cur.execute(
            "INSERT INTO expenses (transaction_id, expense_date, vendor, category, amount, payment_method, payment_status, invoice_ref, description, is_recurring, receipt_filename, created_at) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)",
            (tx_id, expense_date, vendor.strip(), category, dec_str(amt), payment_method, payment_status, invoice_ref.strip(), description, int(is_recurring), receipt_filename, now),
        )
        exp_id = cur.lastrowid

        cash_impact = Decimal("0.00")
        if payment_status == "Paid":
            cash_impact = -amt
            cur.execute(
                "INSERT INTO payments (transaction_id, payment_type, category, reference_type, reference_id, party_name, amount, payment_method, payment_date, notes, created_at) VALUES (?, 'OUTFLOW', ?, 'expenses', ?, ?, ?, ?, ?, ?, ?)",
                (gen_tx("PAY"), category, str(exp_id), vendor.strip(), dec_str(amt), payment_method, expense_date, description or category, now),
            )
        else:
            inv = invoice_ref.strip() or f"AP-{exp_id}"
            cur.execute(
                "INSERT OR IGNORE INTO accounts_payable (invoice_number, supplier_id, supplier_name, invoice_date, due_date, invoice_amount, amount_paid, status) VALUES (?, ?, ?, ?, ?, ?, '0.00', 'Open')",
                (inv, sup_id, vendor.strip(), expense_date, due_date or expense_date, dec_str(amt)),
            )

        cur.execute(
            "INSERT INTO financial_transactions (transaction_id, tx_date, tx_type, category, amount, cash_impact, reference_table, reference_id, description, created_at) VALUES (?, ?, 'EXPENSE', ?, ?, ?, 'expenses', ?, ?, ?)",
            (tx_id, expense_date, category, dec_str(amt), dec_str(cash_impact), str(exp_id), f"{vendor}: {description or category}", now),
        )
        conn.commit()
        log_audit(username, "INSERT", "expenses", str(exp_id), f"{category} {amt}", db_path)
        return True, f"Expense recorded ({dec_str(amt)})."
    except Exception as e:
        conn.rollback()
        return False, str(e)
    finally:
        conn.close()


def delete_expense(expense_id: int, username: str = "admin", db_path: str = DB_PATH) -> Tuple[bool, str]:
    conn = get_conn(db_path)
    try:
        cur = conn.cursor()
        exp = cur.execute("SELECT id, transaction_id, invoice_ref FROM expenses WHERE id = ?", (expense_id,)).fetchone()
        if not exp:
            return False, "Expense not found."
        cur.execute("DELETE FROM payments WHERE reference_type = 'expenses' AND reference_id = ?", (str(expense_id),))
        ap_ref = exp["invoice_ref"].strip() if exp["invoice_ref"] else f"AP-{expense_id}"
        cur.execute("DELETE FROM accounts_payable WHERE invoice_number = ?", (ap_ref,))
        cur.execute("DELETE FROM financial_transactions WHERE transaction_id = ?", (exp["transaction_id"],))
        cur.execute("DELETE FROM expenses WHERE id = ?", (expense_id,))
        conn.commit()
        log_audit(username, "DELETE", "expenses", str(expense_id), "Deleted expense", db_path)
        return True, f"Deleted expense #{expense_id}."
    except Exception as e:
        conn.rollback()
        return False, str(e)
    finally:
        conn.close()


def record_other_cash_flow(payment_type: str, category: str, party_name: str, amount: Any, payment_method: str, payment_date: str, notes: str = "", username: str = "admin", db_path: str = DB_PATH) -> Tuple[bool, str]:
    amt = to_decimal(amount)
    if amt <= Decimal("0"):
        return False, "Amount must be positive."
    tx_id = gen_tx("CF")
    now = datetime.now().isoformat()
    conn = get_conn(db_path)
    try:
        conn.execute(
            "INSERT INTO payments (transaction_id, payment_type, category, reference_type, reference_id, party_name, amount, payment_method, payment_date, notes, created_at) VALUES (?, ?, ?, 'manual', ?, ?, ?, ?, ?, ?, ?)",
            (tx_id, payment_type, category, tx_id, party_name, dec_str(amt), payment_method, payment_date, notes, now),
        )
        conn.commit()
        log_audit(username, "INSERT", "payments", tx_id, f"{payment_type} {category} {amt}", db_path)
        return True, f"{payment_type} recorded ({dec_str(amt)})."
    except Exception as e:
        conn.rollback()
        return False, str(e)
    finally:
        conn.close()


def delete_payment(payment_id: int, username: str = "admin", db_path: str = DB_PATH) -> Tuple[bool, str]:
    conn = get_conn(db_path)
    try:
        cur = conn.cursor()
        cur.execute("DELETE FROM payments WHERE id = ?", (payment_id,))
        conn.commit()
        log_audit(username, "DELETE", "payments", str(payment_id), "Deleted cash flow entry", db_path)
        return True, f"Deleted cash flow entry #{payment_id}."
    except Exception as e:
        conn.rollback()
        return False, str(e)
    finally:
        conn.close()


def record_ar_payment(invoice_number: str, amount: Any, payment_method: str, payment_date: str, username: str = "admin", db_path: str = DB_PATH) -> Tuple[bool, str]:
    amt = to_decimal(amount)
    if amt <= 0:
        return False, "Amount must be positive."
    conn = get_conn(db_path)
    try:
        cur = conn.cursor()
        row = cur.execute("SELECT * FROM accounts_receivable WHERE invoice_number = ?", (invoice_number.strip(),)).fetchone()
        if not row:
            return False, "Invoice not found."
        rem = to_decimal(row["invoice_amount"]) - to_decimal(row["amount_received"])
        if amt > rem:
            return False, f"Exceeds remaining balance ({rem})."
        new_rec = to_decimal(row["amount_received"]) + amt
        status = "Paid" if new_rec >= to_decimal(row["invoice_amount"]) else "Partial"
        cur.execute("UPDATE accounts_receivable SET amount_received = ?, status = ? WHERE id = ?", (dec_str(new_rec), status, row["id"]))
        cur.execute("UPDATE sales SET payment_status = ? WHERE invoice_number = ?", (status, invoice_number.strip()))
        cur.execute(
            "INSERT INTO payments (transaction_id, payment_type, category, reference_type, reference_id, party_name, amount, payment_method, payment_date, notes, created_at) VALUES (?, 'INFLOW', 'Customer Payment', 'accounts_receivable', ?, ?, ?, ?, ?, ?, ?)",
            (gen_tx("PAY"), invoice_number.strip(), row["customer_name"], dec_str(amt), payment_method, payment_date, f"AR {invoice_number}", datetime.now().isoformat()),
        )
        conn.commit()
        log_audit(username, "UPDATE", "accounts_receivable", invoice_number, f"Received {amt}", db_path)
        return True, f"Received {dec_str(amt)} for {invoice_number}."
    except Exception as e:
        conn.rollback()
        return False, str(e)
    finally:
        conn.close()


def record_ap_payment(invoice_number: str, amount: Any, payment_method: str, payment_date: str, username: str = "admin", db_path: str = DB_PATH) -> Tuple[bool, str]:
    amt = to_decimal(amount)
    if amt <= 0:
        return False, "Amount must be positive."
    conn = get_conn(db_path)
    try:
        cur = conn.cursor()
        row = cur.execute("SELECT * FROM accounts_payable WHERE invoice_number = ?", (invoice_number.strip(),)).fetchone()
        if not row:
            return False, "Payable not found."
        rem = to_decimal(row["invoice_amount"]) - to_decimal(row["amount_paid"])
        if amt > rem:
            return False, f"Exceeds remaining payable ({rem})."
        new_paid = to_decimal(row["amount_paid"]) + amt
        status = "Paid" if new_paid >= to_decimal(row["invoice_amount"]) else "Partial"
        cur.execute("UPDATE accounts_payable SET amount_paid = ?, status = ? WHERE id = ?", (dec_str(new_paid), status, row["id"]))
        cur.execute(
            "INSERT INTO payments (transaction_id, payment_type, category, reference_type, reference_id, party_name, amount, payment_method, payment_date, notes, created_at) VALUES (?, 'OUTFLOW', 'Supplier Payment', 'accounts_payable', ?, ?, ?, ?, ?, ?, ?)",
            (gen_tx("PAY"), invoice_number.strip(), row["supplier_name"], dec_str(amt), payment_method, payment_date, f"AP {invoice_number}", datetime.now().isoformat()),
        )
        conn.commit()
        log_audit(username, "UPDATE", "accounts_payable", invoice_number, f"Paid {amt}", db_path)
        return True, f"Paid {dec_str(amt)} for {invoice_number}."
    except Exception as e:
        conn.rollback()
        return False, str(e)
    finally:
        conn.close()


def save_budget(period_type: str, period_label: str, start_date: str, end_date: str, sales_target: Any, expense_budget: Any, salary_budget: Any, marketing_budget: Any, profit_target: Any, username: str = "admin", db_path: str = DB_PATH) -> Tuple[bool, str]:
    conn = get_conn(db_path)
    try:
        conn.execute(
            """INSERT INTO budgets (period_type, period_label, start_date, end_date, sales_target, expense_budget, salary_budget, marketing_budget, profit_target)
               VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
               ON CONFLICT(period_type, period_label) DO UPDATE SET
               start_date=excluded.start_date, end_date=excluded.end_date,
               sales_target=excluded.sales_target, expense_budget=excluded.expense_budget,
               salary_budget=excluded.salary_budget, marketing_budget=excluded.marketing_budget,
               profit_target=excluded.profit_target""",
            (period_type, period_label, start_date, end_date, dec_str(sales_target), dec_str(expense_budget), dec_str(salary_budget), dec_str(marketing_budget), dec_str(profit_target)),
        )
        conn.commit()
        log_audit(username, "UPSERT", "budgets", period_label, "Saved budget", db_path)
        return True, f"Budget '{period_label}' saved."
    except Exception as e:
        conn.rollback()
        return False, str(e)
    finally:
        conn.close()


def delete_budget(period_label: str, username: str = "admin", db_path: str = DB_PATH) -> Tuple[bool, str]:
    conn = get_conn(db_path)
    try:
        conn.execute("DELETE FROM budgets WHERE period_label = ?", (period_label,))
        conn.commit()
        log_audit(username, "DELETE", "budgets", period_label, "Deleted budget", db_path)
        return True, f"Deleted budget '{period_label}'."
    except Exception as e:
        conn.rollback()
        return False, str(e)
    finally:
        conn.close()


def add_asset_or_liability(kind: str, name: str, sub_type: str, is_current: int, amount: Any, as_of_date: str, notes: str = "", username: str = "admin", db_path: str = DB_PATH) -> Tuple[bool, str]:
    conn = get_conn(db_path)
    try:
        if kind == "Asset":
            conn.execute("INSERT INTO assets (name, asset_type, is_current, value, as_of_date, notes) VALUES (?, ?, ?, ?, ?, ?)", (name, sub_type, int(is_current), dec_str(amount), as_of_date, notes))
        else:
            conn.execute("INSERT INTO liabilities (name, liability_type, is_current, amount, as_of_date, notes) VALUES (?, ?, ?, ?, ?, ?)", (name, sub_type, int(is_current), dec_str(amount), as_of_date, notes))
        conn.commit()
        log_audit(username, "INSERT", kind.lower(), name, f"{amount}", db_path)
        return True, f"{kind} '{name}' added."
    except Exception as e:
        conn.rollback()
        return False, str(e)
    finally:
        conn.close()


def delete_asset_or_liability(kind: str, item_id: int, username: str = "admin", db_path: str = DB_PATH) -> Tuple[bool, str]:
    conn = get_conn(db_path)
    try:
        tbl = "assets" if kind == "Asset" else "liabilities"
        conn.execute(f"DELETE FROM {tbl} WHERE id = ?", (item_id,))
        conn.commit()
        log_audit(username, "DELETE", tbl, str(item_id), f"Deleted {kind} #{item_id}", db_path)
        return True, f"Deleted {kind} #{item_id}."
    except Exception as e:
        conn.rollback()
        return False, str(e)
    finally:
        conn.close()


def reset_business_data(name: str, industry: str, currency: str, opening_cash: Any, username: str = "admin", db_path: str = DB_PATH) -> Tuple[bool, str]:
    conn = get_conn(db_path)
    try:
        cur = conn.cursor()
        for tbl in [
            "sales_returns", "sales", "expenses", "inventory_movements",
            "accounts_receivable", "accounts_payable", "payments",
            "financial_transactions", "products", "customers", "suppliers",
            "assets", "liabilities", "budgets",
        ]:
            cur.execute(f"DELETE FROM {tbl}")
        cur.execute(
            "UPDATE businesses SET name = ?, industry = ?, currency = ?, opening_cash_balance = ? WHERE id = 1",
            (name.strip() or "My Business", industry, currency, dec_str(opening_cash)),
        )
        conn.commit()
        log_audit(username, "RESET", "all_tables", "1", f"Fresh business: {name} ({industry}, {currency})", db_path)
        return True, f"Cleared all records. Ready for '{name}' ({industry})!"
    except Exception as e:
        conn.rollback()
        return False, str(e)
    finally:
        conn.close()


def seed_demo_data(db_path: str = DB_PATH, force: bool = False) -> bool:
    conn = get_conn(db_path)
    has_sales = conn.execute("SELECT COUNT(*) FROM sales").fetchone()[0] > 0
    was_reset = conn.execute("SELECT COUNT(*) FROM audit_logs WHERE action = 'RESET'").fetchone()[0] > 0
    conn.close()
    if not force and (has_sales or was_reset):
        return False

    today = date.today()
    prods = [
        ("SKU-101", "Standard Product A", "Core", "12000.00", "18000.00", "40.00", "8.00", 0),
        ("SKU-102", "Premium Product B", "Core", "25000.00", "36000.00", "25.00", "5.00", 0),
        ("SKU-103", "Consulting / Service Pack", "Services", "5000.00", "15000.00", "0.00", "0.00", 1),
    ]
    for sku, name, cat, pp, sp, os_q, ms, is_s in prods:
        add_product(sku, name, cat, pp, sp, os_q, ms, is_s, "admin", db_path)

    for d_ago, inv, cust, prod, qty, price, disc, meth, stat, paid_now, due_off in [
        (35, "INV-1001", "Alpha Enterprises", "Standard Product A", 5, 18000, 0, "Bank Transfer", "Paid", None, 0),
        (20, "INV-1002", "Beta Traders", "Premium Product B", 4, 36000, 4000, "Credit (Unpaid)", "Unpaid", 0, -5),
        (7, "INV-1003", "Gamma Solutions", "Consulting / Service Pack", 3, 15000, 0, "Bank Transfer", "Paid", None, 0),
        (1, "INV-1004", "Delta Corp", "Standard Product A", 3, 18000, 0, "Cash", "Paid", None, 0),
        (0, "INV-1005", "Alpha Enterprises", "Premium Product B", 2, 36000, 2000, "Bank Transfer", "Paid", None, 0),
    ]:
        s_d = (today - timedelta(days=d_ago)).isoformat()
        d_d = (today + timedelta(days=due_off)).isoformat()
        record_sale(inv, cust, prod, qty, price, disc, 0, meth, stat, s_d, d_d, paid_now, "", "admin", db_path)

    for d_ago, vend, cat, amt, meth, stat, ref, desc in [
        (25, "City Properties", "Rent", "85000.00", "Bank Transfer", "Paid", "RNT-01", "Monthly rent"),
        (15, "Team Payroll", "Salaries and Wages", "160000.00", "Bank Transfer", "Paid", "SAL-01", "Staff salaries"),
        (5, "Power & Fiber", "Utilities", "22000.00", "Cash", "Paid", "UTL-01", "Electricity & internet"),
        (2, "AdBoost Agency", "Marketing and Advertising", "18000.00", "Card", "Paid", "MKT-01", "Digital ads"),
    ]:
        record_expense((today - timedelta(days=d_ago)).isoformat(), vend, cat, amt, meth, stat, None, ref, desc, 0, "", "admin", db_path)

    m_start = today.replace(day=1)
    save_budget("Monthly", today.strftime("%Y-%m"), m_start.isoformat(), today.isoformat(), "500000.00", "300000.00", "160000.00", "30000.00", "150000.00", "admin", db_path)
    add_asset_or_liability("Asset", "Office Equipment", "Equipment", 0, "350000.00", today.isoformat(), "Computers & furniture", "admin", db_path)
    add_asset_or_liability("Liability", "Owner Capital", "Equity", 0, "1000000.00", today.isoformat(), "Initial equity", "admin", db_path)
    return True


# ==============================================================================
# FINANCIAL CALCULATION ENGINE (DECIMAL-BASED)
# ==============================================================================
def get_period_dates(period_name: str, ref_date: Optional[date] = None) -> Tuple[date, date]:
    today = ref_date or date.today()
    if period_name == "Today":
        return today, today
    if period_name == "Yesterday":
        y = today - timedelta(days=1)
        return y, y
    if period_name == "This Week":
        return today - timedelta(days=today.weekday()), today
    if period_name == "Last Week":
        mon = today - timedelta(days=today.weekday())
        return mon - timedelta(days=7), mon - timedelta(days=1)
    if period_name == "This Month":
        return today.replace(day=1), today
    if period_name == "Last Month":
        end = today.replace(day=1) - timedelta(days=1)
        return end.replace(day=1), end
    if period_name == "This Quarter":
        q = (today.month - 1) // 3 + 1
        return date(today.year, 3 * q - 2, 1), today
    if period_name == "This Year":
        return date(today.year, 1, 1), today
    return today - timedelta(days=30), today


def get_previous_period(start_d: date, end_d: date) -> Tuple[date, date]:
    span = (end_d - start_d).days + 1
    prev_end = start_d - timedelta(days=1)
    return prev_end - timedelta(days=span - 1), prev_end


def get_sales_summary(start_d: date, end_d: date, db_path: str = DB_PATH) -> Dict[str, Any]:
    s_str, e_str = start_d.isoformat(), end_d.isoformat()
    df = fetch_df("SELECT * FROM sales WHERE sale_date BETWEEN ? AND ? ORDER BY sale_date DESC, id DESC", (s_str, e_str), db_path)
    ret_df = fetch_df("SELECT * FROM sales_returns WHERE return_date BETWEEN ? AND ?", (s_str, e_str), db_path)
    gross = sum((to_decimal(x) for x in df["gross_amount"]), Decimal("0.00")) if not df.empty else Decimal("0.00")
    disc = sum((to_decimal(x) for x in df["discount"]), Decimal("0.00")) if not df.empty else Decimal("0.00")
    tax = sum((to_decimal(x) for x in df["tax_amount"]), Decimal("0.00")) if not df.empty else Decimal("0.00")
    tot = sum((to_decimal(x) for x in df["total_amount"]), Decimal("0.00")) if not df.empty else Decimal("0.00")
    rets = sum((to_decimal(x) for x in ret_df["return_amount"]), Decimal("0.00")) if not ret_df.empty else Decimal("0.00")
    net = (gross - disc - rets).quantize(Q2, rounding=ROUND_HALF_UP)
    return {"gross_sales": gross, "discounts": disc, "taxes": tax, "returns": rets, "net_sales": net, "total_invoiced": tot, "transaction_count": len(df), "df": df}


def get_expense_summary(start_d: date, end_d: date, db_path: str = DB_PATH) -> Dict[str, Any]:
    s_str, e_str = start_d.isoformat(), end_d.isoformat()
    df = fetch_df("SELECT * FROM expenses WHERE expense_date BETWEEN ? AND ? ORDER BY expense_date DESC, id DESC", (s_str, e_str), db_path)
    total_exp = sum((to_decimal(x) for x in df["amount"]), Decimal("0.00")) if not df.empty else Decimal("0.00")
    by_cat: Dict[str, Decimal] = {}
    if not df.empty:
        for _, r in df.iterrows():
            by_cat[r["category"]] = by_cat.get(r["category"], Decimal("0.00")) + to_decimal(r["amount"])
    cat_df = pd.DataFrame([{"Category": k, "Amount": float(v)} for k, v in sorted(by_cat.items(), key=lambda x: x[1], reverse=True)])
    return {"total_expenses": total_exp, "by_category": by_cat, "category_df": cat_df, "transaction_count": len(df), "df": df}


def get_inventory_summary(end_d: Optional[date] = None, db_path: str = DB_PATH) -> Dict[str, Any]:
    prods = fetch_df("SELECT * FROM products ORDER BY id ASC", (), db_path)
    movs = fetch_df("SELECT * FROM inventory_movements", (), db_path)
    sales_df = fetch_df("SELECT product_id, quantity, gross_amount, discount FROM sales", (), db_path)
    rows, total_val, low_alerts, oos_alerts = [], Decimal("0.00"), [], []

    for _, p in prods.iterrows():
        pid, is_srv = int(p["id"]), int(p["is_service"]) == 1
        pp, sp, min_l = to_decimal(p["purchase_price"]), to_decimal(p["selling_price"]), to_decimal(p["min_stock_level"])
        pm = movs[movs["product_id"] == pid] if not movs.empty else pd.DataFrame()
        if end_d is not None and not pm.empty:
            pm = pm[pm["movement_date"] <= end_d.isoformat()]

        op = pur = sold = ret = adj = Decimal("0.00")
        for _, m in pm.iterrows():
            q = to_decimal(m["quantity"])
            mt = m["movement_type"]
            if mt == "OPENING": op += q
            elif mt == "PURCHASE": pur += q
            elif mt == "SALE": sold += abs(q)
            elif mt == "RETURN": ret += q
            elif mt == "ADJUSTMENT": adj += q

        closing = Decimal("0.00") if is_srv else (op + pur - sold + ret + adj).quantize(Q2)
        val = Decimal("0.00") if is_srv else (closing * pp).quantize(Q2)
        total_val += val

        ps = sales_df[sales_df["product_id"] == pid] if not sales_df.empty else pd.DataFrame()
        p_rev = sum((to_decimal(r["gross_amount"]) - to_decimal(r["discount"]) for _, r in ps.iterrows()), Decimal("0.00"))
        p_units = sum((to_decimal(r["quantity"]) for _, r in ps.iterrows()), Decimal("0.00"))
        p_prof = (p_rev - (p_units * pp)).quantize(Q2)

        status = "Service"
        if not is_srv:
            if closing <= 0:
                status = "Out of Stock"
                oos_alerts.append(p["name"])
            elif closing <= min_l:
                status = "Low Stock"
                low_alerts.append(p["name"])
            else:
                status = "In Stock"

        rows.append({
            "ID": pid, "SKU": p["sku"], "Product": p["name"], "Category": p["category"],
            "Opening": float(op), "Purchases": float(pur), "Sold": float(sold if not is_srv else p_units),
            "Closing Stock": float(closing), "Purchase Price": float(pp), "Selling Price": float(sp),
            "Inventory Value": float(val), "Revenue": float(p_rev), "Product Profit": float(p_prof), "Status": status,
        })

    return {"df": pd.DataFrame(rows), "total_inventory_value": total_val, "low_stock_alerts": low_alerts, "out_of_stock_alerts": oos_alerts}


def get_profit_and_loss(start_d: date, end_d: date, db_path: str = DB_PATH) -> Dict[str, Any]:
    s = get_sales_summary(start_d, end_d, db_path)
    e = get_expense_summary(start_d, end_d, db_path)
    inv_open = get_inventory_summary(start_d - timedelta(days=1), db_path)["total_inventory_value"]
    inv_close = get_inventory_summary(end_d, db_path)["total_inventory_value"]

    s_str, e_str = start_d.isoformat(), end_d.isoformat()
    movs = fetch_df("SELECT quantity, unit_cost FROM inventory_movements WHERE movement_type='PURCHASE' AND movement_date BETWEEN ? AND ?", (s_str, e_str), db_path)
    pur_val = sum((to_decimal(r["quantity"]) * to_decimal(r["unit_cost"]) for _, r in movs.iterrows()), Decimal("0.00")) if not movs.empty else Decimal("0.00")

    raw_exp = e["by_category"].get("Raw Materials", Decimal("0.00"))
    inv_exp = e["by_category"].get("Inventory Purchases", Decimal("0.00"))
    if inv_open > 0 or pur_val > 0:
        cogs = max(Decimal("0.00"), (inv_open + pur_val + raw_exp - inv_close).quantize(Q2))
    else:
        cogs = (inv_exp + raw_exp).quantize(Q2)

    taxes = e["by_category"].get("Taxes", Decimal("0.00"))
    opex = max(Decimal("0.00"), (e["total_expenses"] - inv_exp - raw_exp - taxes).quantize(Q2))

    pay_df = fetch_df("SELECT payment_type, category, amount FROM payments WHERE payment_date BETWEEN ? AND ?", (s_str, e_str), db_path)
    other_inc = sum((to_decimal(r["amount"]) for _, r in pay_df.iterrows() if r["payment_type"] == "INFLOW" and r["category"] == "Other Income"), Decimal("0.00")) if not pay_df.empty else Decimal("0.00")
    fin_cost = sum((to_decimal(r["amount"]) for _, r in pay_df.iterrows() if r["payment_type"] == "OUTFLOW" and r["category"] in ("Finance Cost", "Interest")), Decimal("0.00")) if not pay_df.empty else Decimal("0.00")

    gp = (s["net_sales"] - cogs).quantize(Q2)
    op = (gp - opex).quantize(Q2)
    np_val = (op + other_inc - fin_cost - taxes).quantize(Q2)

    return {
        "gross_revenue": s["gross_sales"], "discounts": s["discounts"], "returns": s["returns"],
        "net_revenue": s["net_sales"], "cogs": cogs, "gross_profit": gp,
        "gross_profit_margin": pct(gp, s["net_sales"]), "operating_expenses": opex,
        "operating_profit": op, "operating_profit_margin": pct(op, s["net_sales"]),
        "other_income": other_inc, "finance_costs": fin_cost, "taxes": taxes,
        "net_profit": np_val, "net_profit_margin": pct(np_val, s["net_sales"]),
        "total_recorded_expenses": e["total_expenses"],
    }


def get_cash_flow(start_d: date, end_d: date, db_path: str = DB_PATH) -> Dict[str, Any]:
    biz = get_business_profile(db_path)
    base_op = to_decimal(biz.get("opening_cash_balance", "0.00"))
    s_str, e_str = start_d.isoformat(), end_d.isoformat()

    prior = fetch_df("SELECT payment_type, amount FROM payments WHERE payment_date < ?", (s_str,), db_path)
    p_net = sum((to_decimal(r["amount"]) if r["payment_type"] == "INFLOW" else -to_decimal(r["amount"]) for _, r in prior.iterrows()), Decimal("0.00")) if not prior.empty else Decimal("0.00")
    op_bal = (base_op + p_net).quantize(Q2)

    df = fetch_df("SELECT * FROM payments WHERE payment_date BETWEEN ? AND ? ORDER BY payment_date DESC, id DESC", (s_str, e_str), db_path)
    inf = sum((to_decimal(r["amount"]) for _, r in df.iterrows() if r["payment_type"] == "INFLOW"), Decimal("0.00")) if not df.empty else Decimal("0.00")
    outf = sum((to_decimal(r["amount"]) for _, r in df.iterrows() if r["payment_type"] == "OUTFLOW"), Decimal("0.00")) if not df.empty else Decimal("0.00")
    net_cf = (inf - outf).quantize(Q2)
    return {"opening_balance": op_bal, "total_inflows": inf, "total_outflows": outf, "net_cash_flow": net_cf, "closing_balance": (op_bal + net_cf).quantize(Q2), "df": df}


def get_current_cash_balance(db_path: str = DB_PATH) -> Decimal:
    biz = get_business_profile(db_path)
    base_op = to_decimal(biz.get("opening_cash_balance", "0.00"))
    df = fetch_df("SELECT payment_type, amount FROM payments", (), db_path)
    net = sum((to_decimal(r["amount"]) if r["payment_type"] == "INFLOW" else -to_decimal(r["amount"]) for _, r in df.iterrows()), Decimal("0.00")) if not df.empty else Decimal("0.00")
    return (base_op + net).quantize(Q2)


def _aging_bucket(due_str: str, ref_d: date) -> Tuple[str, int]:
    try:
        days = (ref_d - date.fromisoformat(due_str)).days
    except Exception:
        return "Not Due", 0
    if days <= 0: return "Not Due", 0
    if days <= 30: return "1–30 Days", days
    if days <= 60: return "31–60 Days", days
    if days <= 90: return "61–90 Days", days
    return "Above 90 Days", days


def get_ar_summary(ref_d: Optional[date] = None, db_path: str = DB_PATH) -> Dict[str, Any]:
    today = ref_d or date.today()
    df = fetch_df("SELECT * FROM accounts_receivable ORDER BY due_date ASC", (), db_path)
    buckets = {"Not Due": Decimal("0.00"), "1–30 Days": Decimal("0.00"), "31–60 Days": Decimal("0.00"), "61–90 Days": Decimal("0.00"), "Above 90 Days": Decimal("0.00")}
    rows, total, overdue = [], Decimal("0.00"), Decimal("0.00")
    for _, r in df.iterrows():
        bal = (to_decimal(r["invoice_amount"]) - to_decimal(r["amount_received"])).quantize(Q2)
        if bal <= 0: continue
        b, d = _aging_bucket(r["due_date"], today)
        buckets[b] += bal
        total += bal
        if d > 0: overdue += bal
        rows.append({"Invoice #": r["invoice_number"], "Customer": r["customer_name"], "Due Date": r["due_date"], "Invoice": float(to_decimal(r["invoice_amount"])), "Received": float(to_decimal(r["amount_received"])), "Outstanding": float(bal), "Days Overdue": d, "Bucket": b})
    return {"total_outstanding": total, "overdue_total": overdue, "buckets": buckets, "df": pd.DataFrame(rows)}


def get_ap_summary(ref_d: Optional[date] = None, db_path: str = DB_PATH) -> Dict[str, Any]:
    today = ref_d or date.today()
    df = fetch_df("SELECT * FROM accounts_payable ORDER BY due_date ASC", (), db_path)
    buckets = {"Not Due": Decimal("0.00"), "1–30 Days": Decimal("0.00"), "31–60 Days": Decimal("0.00"), "61–90 Days": Decimal("0.00"), "Above 90 Days": Decimal("0.00")}
    rows, total, overdue = [], Decimal("0.00"), Decimal("0.00")
    for _, r in df.iterrows():
        bal = (to_decimal(r["invoice_amount"]) - to_decimal(r["amount_paid"])).quantize(Q2)
        if bal <= 0: continue
        b, d = _aging_bucket(r["due_date"], today)
        buckets[b] += bal
        total += bal
        if d > 0: overdue += bal
        rows.append({"Invoice #": r["invoice_number"], "Supplier": r["supplier_name"], "Due Date": r["due_date"], "Invoice": float(to_decimal(r["invoice_amount"])), "Paid": float(to_decimal(r["amount_paid"])), "Outstanding": float(bal), "Days Overdue": d, "Bucket": b})
    return {"total_outstanding": total, "overdue_total": overdue, "buckets": buckets, "df": pd.DataFrame(rows)}


def get_dashboard_kpis(db_path: str = DB_PATH) -> Dict[str, Any]:
    today = date.today()
    min_row = fetch_df("SELECT MIN(sale_date) as md FROM sales", (), db_path)
    min_d = date.fromisoformat(min_row.iloc[0]["md"]) if not min_row.empty and min_row.iloc[0]["md"] else today
    pnl_all = get_profit_and_loss(min_d, today, db_path)
    return {
        "total_sales": pnl_all["net_revenue"],
        "todays_sales": get_sales_summary(*get_period_dates("Today", today), db_path)["net_sales"],
        "weekly_sales": get_sales_summary(*get_period_dates("This Week", today), db_path)["net_sales"],
        "monthly_sales": get_sales_summary(*get_period_dates("This Month", today), db_path)["net_sales"],
        "ytd_sales": get_sales_summary(*get_period_dates("This Year", today), db_path)["net_sales"],
        "total_expenses": pnl_all["total_recorded_expenses"],
        "gross_profit": pnl_all["gross_profit"],
        "net_profit": pnl_all["net_profit"],
        "net_profit_margin": pnl_all["net_profit_margin"],
        "outstanding_receivables": get_ar_summary(today, db_path)["total_outstanding"],
        "outstanding_payables": get_ap_summary(today, db_path)["total_outstanding"],
        "cash_balance": get_current_cash_balance(db_path),
    }


def get_financial_ratios(start_d: date, end_d: date, db_path: str = DB_PATH) -> List[Dict[str, Any]]:
    pnl = get_profit_and_loss(start_d, end_d, db_path)
    cash_bal = get_current_cash_balance(db_path)
    inv_val = get_inventory_summary(end_d, db_path)["total_inventory_value"]
    ar_val = get_ar_summary(end_d, db_path)["total_outstanding"]
    ap_val = get_ap_summary(end_d, db_path)["total_outstanding"]
    assets_df = fetch_df("SELECT * FROM assets", (), db_path)
    liab_df = fetch_df("SELECT * FROM liabilities", (), db_path)

    oca = sum((to_decimal(r["value"]) for _, r in assets_df.iterrows() if int(r["is_current"]) == 1), Decimal("0.00")) if not assets_df.empty else Decimal("0.00")
    fa = sum((to_decimal(r["value"]) for _, r in assets_df.iterrows() if int(r["is_current"]) == 0), Decimal("0.00")) if not assets_df.empty else Decimal("0.00")
    ca = cash_bal + inv_val + ar_val + oca
    ta = ca + fa

    ocl = sum((to_decimal(r["amount"]) for _, r in liab_df.iterrows() if int(r["is_current"]) == 1 and r["liability_type"] != "Equity"), Decimal("0.00")) if not liab_df.empty else Decimal("0.00")
    ltd = sum((to_decimal(r["amount"]) for _, r in liab_df.iterrows() if int(r["is_current"]) == 0 and r["liability_type"] != "Equity"), Decimal("0.00")) if not liab_df.empty else Decimal("0.00")
    eq = sum((to_decimal(r["amount"]) for _, r in liab_df.iterrows() if r["liability_type"] == "Equity"), Decimal("0.00")) if not liab_df.empty else Decimal("0.00")
    cl = ap_val + ocl
    td = cl + ltd
    te = eq if eq > 0 else (ta - td)

    def fv(v: Optional[Decimal], sfx: str = "") -> str:
        return "Insufficient Data" if v is None else f"{v:,.2f}{sfx}"

    return [
        {"Ratio": "Gross Profit Margin", "Value": fv(pnl["gross_profit_margin"], "%"), "Formula": "Gross Profit / Net Revenue × 100"},
        {"Ratio": "Net Profit Margin", "Value": fv(pnl["net_profit_margin"], "%"), "Formula": "Net Profit / Net Revenue × 100"},
        {"Ratio": "Operating Profit Margin", "Value": fv(pnl["operating_profit_margin"], "%"), "Formula": "Operating Profit / Net Revenue × 100"},
        {"Ratio": "Current Ratio", "Value": fv((ca / cl).quantize(Q2) if cl > 0 else None, "x"), "Formula": "Current Assets / Current Liabilities"},
        {"Ratio": "Quick Ratio", "Value": fv(((ca - inv_val) / cl).quantize(Q2) if cl > 0 else None, "x"), "Formula": "(Current Assets - Inventory) / Current Liabilities"},
        {"Ratio": "Return on Assets (ROA)", "Value": fv(pct(pnl["net_profit"], ta) if ta > 0 else None, "%"), "Formula": "Net Profit / Total Assets × 100"},
        {"Ratio": "Return on Equity (ROE)", "Value": fv(pct(pnl["net_profit"], te) if te > 0 else None, "%"), "Formula": "Net Profit / Total Equity × 100"},
        {"Ratio": "Inventory Turnover", "Value": fv((pnl["cogs"] / inv_val).quantize(Q2) if inv_val > 0 and pnl["cogs"] > 0 else None, "x"), "Formula": "COGS / Average Inventory"},
        {"Ratio": "Debt-to-Equity Ratio", "Value": fv((td / te).quantize(Q2) if te > 0 else None, "x"), "Formula": "Total Debt / Total Equity"},
    ]


# ==============================================================================
# EXCEL & PDF REPORTS
# ==============================================================================
def export_excel(df_map: Dict[str, pd.DataFrame], title: str, currency: str) -> bytes:
    wb = Workbook()
    default_ws = wb.active
    fill = PatternFill(start_color="1E3A5F", end_color="1E3A5F", fill_type="solid")
    font_h = Font(color="FFFFFF", bold=True)
    for name, df in df_map.items():
        ws = wb.create_sheet(title=name[:31])
        ws["A1"] = f"{title} ({currency})"
        ws["A1"].font = Font(bold=True, size=13)
        if df.empty:
            ws["A3"] = "No records available."
            continue
        for c_i, col in enumerate(df.columns, 1):
            c = ws.cell(row=3, column=c_i, value=str(col))
            c.fill = fill
            c.font = font_h
            c.alignment = Alignment(horizontal="center")
        for r_i, row in enumerate(df.itertuples(index=False), 4):
            for c_i, val in enumerate(row, 1):
                ws.cell(row=r_i, column=c_i, value=val)
    wb.remove(default_ws)
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def export_pdf(df: pd.DataFrame, title: str, currency: str) -> bytes:
    pdf = FPDF(orientation="L", unit="mm", format="A4")
    pdf.add_page()
    pdf.set_font("Helvetica", "B", 14)
    pdf.cell(0, 8, f"{title} ({currency})".encode("latin-1", "replace").decode("latin-1"), ln=True)
    pdf.ln(3)
    if df.empty:
        pdf.set_font("Helvetica", "", 10)
        pdf.cell(0, 7, "No records found.", ln=True)
    else:
        cols = list(df.columns)[:8]
        w = 270 / max(len(cols), 1)
        pdf.set_font("Helvetica", "B", 8)
        for c in cols:
            pdf.cell(w, 7, str(c)[:20].encode("latin-1", "replace").decode("latin-1"), border=1)
        pdf.ln()
        pdf.set_font("Helvetica", "", 8)
        for _, row in df.head(50).iterrows():
            for c in cols:
                pdf.cell(w, 6, str(row[c])[:22].encode("latin-1", "replace").decode("latin-1"), border=1)
            pdf.ln()
    out = pdf.output(dest="S")
    return bytes(out) if isinstance(out, (bytes, bytearray)) else out.encode("latin-1")


# ==============================================================================
# AI FINANCIAL ASSISTANT (GROQ / XAI / OPENAI)
# ==============================================================================
def get_api_key(provider: str) -> str:
    env_var = PROVIDER_CONFIG[provider]["env_var"]
    key = os.environ.get(env_var, "").strip()
    if not key:
        try:
            key = str(st.secrets.get(env_var, "")).strip()
        except Exception:
            pass
    return key


def ask_ai(question: str, provider: str, model: str, currency: str, key_override: str = "") -> Tuple[bool, str]:
    key = key_override.strip() or get_api_key(provider)
    if not key:
        return False, f"Missing API key for {provider}. Add `{PROVIDER_CONFIG[provider]['env_var']}` in Streamlit Secrets or paste it above."
    kpis = get_dashboard_kpis()
    m_s, m_e = get_period_dates("This Month")
    pnl = get_profit_and_loss(m_s, m_e)
    exp = get_expense_summary(m_s, m_e)
    biz = get_business_profile()
    snapshot = {
        "business": biz["name"],
        "industry": biz["industry"],
        "currency": currency,
        "as_of": date.today().isoformat(),
        "kpis": {k: (float(v) if v is not None else None) for k, v in kpis.items()},
        "this_month_pnl": {k: (float(v) if v is not None else None) for k, v in pnl.items()},
        "this_month_expenses_by_category": {k: float(v) for k, v in exp["by_category"].items()},
    }
    sys_msg = (
        "You are Fin Pro AI, a CFO Financial Analyst. Use ONLY the verified numbers in the JSON snapshot. "
        "Never invent figures. Provide Direct Answer, Key Figures, Observations, and Practical Recommendations."
    )
    try:
        resp = requests.post(
            PROVIDER_CONFIG[provider]["base_url"],
            headers={"Authorization": f"Bearer {key}", "Content-Type": "application/json"},
            json={
                "model": model,
                "temperature": 0.2,
                "messages": [
                    {"role": "system", "content": sys_msg},
                    {"role": "user", "content": f"SNAPSHOT:\n{json.dumps(snapshot)}\n\nQUESTION: {question}"},
                ],
            },
            timeout=45,
        )
        if resp.status_code != 200:
            return False, f"API Error ({resp.status_code}): {resp.text[:250]}"
        return True, resp.json()["choices"][0]["message"]["content"]
    except Exception as e:
        return False, f"Connection error: {e}"


# ==============================================================================
# UI THEME, LIVE SECOND-BY-SECOND CLOCK & NAVIGATION
# ==============================================================================
init_db()
seed_demo_data()

if "user" not in st.session_state:
    st.session_state.user = None

def inject_css(dark: bool):
    if dark:
        bg, card, txt, sub, brd = "#0B0F17", "#161B26", "#F8FAFC", "#94A3B8", "#273043"
    else:
        bg, card, txt, sub, brd = "#F4F7FB", "#FFFFFF", "#0F172A", "#475569", "#E2E8F0"
    st.markdown(f"""
    <style>
        .stApp {{ background-color: {bg}; color: {txt}; }}
        .kpi-card {{
            background: {card}; border: 1px solid {brd}; border-radius: 12px;
            padding: 14px 16px; margin-bottom: 10px; box-shadow: 0 2px 8px rgba(0,0,0,0.04);
        }}
        .kpi-blue {{ border-left: 5px solid #2563EB; }}
        .kpi-green {{ border-left: 5px solid #10B981; }}
        .kpi-red {{ border-left: 5px solid #EF4444; }}
        .kpi-amber {{ border-left: 5px solid #F59E0B; }}
        .kpi-title {{ font-size: 0.74rem; font-weight: 700; color: {sub}; text-transform: uppercase; }}
        .kpi-val {{ font-size: 1.32rem; font-weight: 800; color: {txt}; margin-top: 4px; }}
        .brand-box {{
            background: linear-gradient(135deg, #0F2942 0%, #2563EB 100%);
            color: white; padding: 15px; border-radius: 12px; margin-bottom: 12px;
        }}
    </style>
    """, unsafe_allow_html=True)

if st.session_state.user is None:
    inject_css(False)
    _, mid, _ = st.columns([1, 1.3, 1])
    with mid:
        st.markdown("<div class='brand-box'><h2 style='margin:0;'>💼 Fin Pro</h2><p style='margin:4px 0 0 0;opacity:0.9;'>Universal Business Financial Management</p></div>", unsafe_allow_html=True)
        with st.form("login"):
            u = st.text_input("Username", value="admin")
            p = st.text_input("Password", type="password", value="admin123")
            if st.form_submit_button("Sign In", use_container_width=True):
                usr = authenticate_user(u, p)
                if usr:
                    st.session_state.user = usr
                    st.rerun()
                else:
                    st.error("Invalid credentials.")
        st.caption("Demo: `admin / admin123`, `manager / manager123`, `accountant / acc123`, `viewer / view123`")
    st.stop()

user = st.session_state.user
can_edit = user["role"] in ("Admin", "Manager", "Accountant")
is_admin = user["role"] == "Admin"
biz = get_business_profile()

with st.sidebar:
    st.markdown(f"<div class='brand-box'><h3 style='margin:0;'>💼 Fin Pro</h3><div style='font-size:0.92rem;font-weight:600;margin-top:4px;'>{biz['name']}</div><small style='opacity:0.85;'>{biz['industry']} • {user['role']}</small></div>", unsafe_allow_html=True)

    # Live clock updating every second
    components.html("""
    <div id="finpro-clock" style="font-family:sans-serif;font-size:13px;font-weight:600;padding:8px 12px;border-radius:8px;background:#1E293B;color:#F8FAFC;text-align:center;"></div>
    <script>
      function updateClock() {
        const now = new Date();
        const opts = { weekday: 'short', year: 'numeric', month: 'short', day: 'numeric', hour: '2-digit', minute: '2-digit', second: '2-digit' };
        document.getElementById('finpro-clock').innerText = "🕒 " + now.toLocaleString(undefined, opts);
      }
      updateClock();
      setInterval(updateClock, 1000);
    </script>
    """, height=46)

    dark_mode = st.toggle("Dark Mode", value=False)
    inject_css(dark_mode)
    currency = st.selectbox("Currency", list(CURRENCIES.keys()), index=list(CURRENCIES.keys()).index(biz["currency"]) if biz["currency"] in CURRENCIES else 0)
    page = st.radio("Navigation", [
        "Overview Dashboard",
        "Sales Management",
        "Expense Management",
        "Profit & Loss",
        "Cash Flow",
        "Inventory & Stock",
        "Receivables & Payables",
        "Budgets & Targets",
        "Financial Ratios",
        "AI Financial Assistant",
        "Reports & Data Import",
        "Business Setup & Security",
    ])
    if st.button("Sign Out", use_container_width=True):
        st.session_state.user = None
        st.rerun()


# ==============================================================================
# PAGES
# ==============================================================================
if page == "Overview Dashboard":
    st.title(f"📊 {biz['name']} — Financial Dashboard")
    st.caption(f"Industry: **{biz['industry']}** | Universal Financial Control Center")

    if is_admin:
        with st.expander("🏢 Customize Business / Industry or Start Fresh"):
            with st.form("biz_quick"):
                c1, c2, c3, c4 = st.columns(4)
                b_name = c1.text_input("Business Name", value=biz["name"])
                b_ind = c2.selectbox("Industry", INDUSTRIES, index=INDUSTRIES.index(biz["industry"]) if biz["industry"] in INDUSTRIES else 0)
                b_curr = c3.selectbox("Currency", list(CURRENCIES.keys()), index=list(CURRENCIES.keys()).index(biz["currency"]) if biz["currency"] in CURRENCIES else 0)
                b_cash = c4.number_input("Opening Cash", min_value=0.0, value=float(to_decimal(biz["opening_cash_balance"])))
                col_b1, col_b2 = st.columns(2)
                if col_b1.form_submit_button("Update Business Info"):
                    update_business_profile(b_name, b_ind, b_curr, b_cash, biz.get("address", ""), user["username"])
                    st.success("Business updated!")
                    st.rerun()
                if col_b2.form_submit_button("🧹 Clear Demo & Start Fresh"):
                    ok, msg = reset_business_data(b_name, b_ind, b_curr, b_cash, user["username"])
                    st.success(msg) if ok else st.error(msg)
                    st.rerun()

    kpis = get_dashboard_kpis()
    cards = [
        ("1. Total Sales (Net)", fmt_money(kpis["total_sales"], currency), "kpi-blue"),
        ("2. Today's Sales", fmt_money(kpis["todays_sales"], currency), "kpi-blue"),
        ("3. Weekly Sales", fmt_money(kpis["weekly_sales"], currency), "kpi-blue"),
        ("4. Monthly Sales", fmt_money(kpis["monthly_sales"], currency), "kpi-blue"),
        ("5. Year-to-Date Sales", fmt_money(kpis["ytd_sales"], currency), "kpi-blue"),
        ("6. Total Expenses", fmt_money(kpis["total_expenses"], currency), "kpi-red"),
        ("7. Gross Profit", fmt_money(kpis["gross_profit"], currency), "kpi-green"),
        ("8. Net Profit", fmt_money(kpis["net_profit"], currency), "kpi-green" if kpis["net_profit"] >= 0 else "kpi-red"),
        ("9. Net Profit Margin", f"{kpis['net_profit_margin']}%" if kpis["net_profit_margin"] is not None else "Insufficient Data", "kpi-green"),
        ("10. Receivables", fmt_money(kpis["outstanding_receivables"], currency), "kpi-amber"),
        ("11. Payables", fmt_money(kpis["outstanding_payables"], currency), "kpi-amber"),
        ("12. Cash Balance", fmt_money(kpis["cash_balance"], currency), "kpi-green"),
    ]
    for i in range(0, 12, 4):
        cols = st.columns(4)
        for j, (t, v, cls) in enumerate(cards[i:i+4]):
            cols[j].markdown(f"<div class='kpi-card {cls}'><div class='kpi-title'>{t}</div><div class='kpi-val'>{v}</div></div>", unsafe_allow_html=True)

    s90 = get_sales_summary(date.today() - timedelta(days=90), date.today())
    e90 = get_expense_summary(date.today() - timedelta(days=90), date.today())
    c1, c2 = st.columns(2)
    with c1:
        if not s90["df"].empty:
            sdf = s90["df"].copy()
            sdf["amt"] = sdf["total_amount"].astype(float)
            grp = sdf.groupby("sale_date", as_index=False)["amt"].sum().sort_values("sale_date")
            st.plotly_chart(px.line(grp, x="sale_date", y="amt", markers=True, title="Sales Trend (90 Days)"), use_container_width=True)
        else:
            st.info("No sales yet. Add your first sale in Sales Management.")
    with c2:
        if not e90["category_df"].empty:
            st.plotly_chart(px.pie(e90["category_df"], names="Category", values="Amount", hole=0.42, title="Expense Distribution"), use_container_width=True)
        else:
            st.info("No expenses recorded yet.")


elif page == "Sales Management":
    st.title("💰 Sales Management")
    per = st.selectbox("Period", ["Today", "Yesterday", "This Week", "Last Week", "This Month", "Last Month", "This Quarter", "This Year", "Custom"])
    if per == "Custom":
        c1, c2 = st.columns(2)
        s_d, e_d = c1.date_input("Start", date.today() - timedelta(days=30)), c2.date_input("End", date.today())
    else:
        s_d, e_d = get_period_dates(per)

    s = get_sales_summary(s_d, e_d)
    m1, m2, m3 = st.columns(3)
    m1.metric("Gross Sales", fmt_money(s["gross_sales"], currency))
    m2.metric("Net Sales", fmt_money(s["net_sales"], currency))
    m3.metric("Invoices", s["transaction_count"])

    if can_edit:
        with st.expander("➕ Add Sale / Sales Return / Delete Sale"):
            t1, t2, t3 = st.tabs(["Add Sale", "Sales Return", "Delete Sale"])
            prods = fetch_df("SELECT name, selling_price FROM products ORDER BY name")
            pnames = prods["name"].tolist() if not prods.empty else []
            with t1:
                with st.form("add_sale"):
                    c1, c2, c3 = st.columns(3)
                    inv = c1.text_input("Invoice #", value=f"INV-{datetime.now().strftime('%H%M%S')}")
                    cust = c2.text_input("Customer Name")
                    prod = c3.selectbox("Product / Service", pnames + ["Custom Item"]) if pnames else c3.text_input("Product / Service", value="Item")
                    if prod == "Custom Item":
                        prod = st.text_input("Custom Item Name", value="Custom Item")
                        def_p = 0.0
                    else:
                        def_p = float(prods[prods["name"] == prod]["selling_price"].iloc[0]) if pnames and prod in pnames else 0.0
                    qty = c1.number_input("Quantity", min_value=0.01, value=1.0)
                    price = c2.number_input("Selling Price", min_value=0.0, value=def_p)
                    disc = c3.number_input("Discount", min_value=0.0, value=0.0)
                    tax = c1.number_input("Tax", min_value=0.0, value=0.0)
                    pmeth = c2.selectbox("Payment Method", PAYMENT_METHODS)
                    pstat = c3.selectbox("Status", ["Paid", "Partial", "Unpaid"])
                    sdate = c1.date_input("Sale Date", value=date.today())
                    ddate = c2.date_input("Due Date", value=date.today() + timedelta(days=30))
                    pnow = c3.number_input("Paid Now (if Partial)", min_value=0.0, value=0.0)
                    if st.form_submit_button("Save Sale"):
                        if not cust.strip():
                            st.error("Customer Name is required.")
                        else:
                            ok, msg = record_sale(inv, cust, prod, qty, price, disc, tax, pmeth, pstat, sdate.isoformat(), ddate.isoformat(), pnow, "", user["username"])
                            st.success(msg) if ok else st.error(msg)
                            if ok: st.rerun()
            with t2:
                with st.form("add_ret"):
                    ri = st.text_input("Invoice #")
                    rp = st.selectbox("Product", pnames if pnames else ["Item"])
                    rq = st.number_input("Return Qty", min_value=0.01, value=1.0)
                    ra = st.number_input("Refund Amount", min_value=0.01, value=100.0)
                    rd = st.date_input("Return Date", value=date.today())
                    rr = st.text_input("Reason")
                    if st.form_submit_button("Record Return"):
                        ok, msg = record_sales_return(ri, rp, rq, ra, rd.isoformat(), rr, user["username"])
                        st.success(msg) if ok else st.error(msg)
                        if ok: st.rerun()
            with t3:
                all_s = fetch_df("SELECT invoice_number, sale_date, customer_name, total_amount FROM sales ORDER BY id DESC")
                if all_s.empty:
                    st.info("No sales to delete.")
                else:
                    sel = st.selectbox("Select Sale to Delete", [f"{r['invoice_number']} | {r['sale_date']} | {r['customer_name']} ({r['total_amount']})" for _, r in all_s.iterrows()])
                    if st.button("🗑️ Delete Selected Sale"):
                        ok, msg = delete_sale(sel.split(" | ")[0], user["username"])
                        st.success(msg) if ok else st.error(msg)
                        if ok: st.rerun()

    if not s["df"].empty:
        st.dataframe(s["df"][["sale_date", "invoice_number", "customer_name", "product_name", "quantity", "selling_price", "discount", "total_amount", "payment_method", "payment_status"]], use_container_width=True)


elif page == "Expense Management":
    st.title("🧾 Expense Management")
    per = st.selectbox("Period", ["Today", "This Week", "This Month", "Last Month", "This Quarter", "This Year", "Custom"])
    if per == "Custom":
        c1, c2 = st.columns(2)
        s_d, e_d = c1.date_input("Start", date.today() - timedelta(days=30)), c2.date_input("End", date.today())
    else:
        s_d, e_d = get_period_dates(per)

    e = get_expense_summary(s_d, e_d)
    st.metric("Total Expenses", fmt_money(e["total_expenses"], currency))

    if can_edit:
        with st.expander("➕ Add Expense / Delete Expense"):
            t1, t2 = st.tabs(["Add Expense", "Delete Expense"])
            with t1:
                with st.form("add_exp"):
                    c1, c2, c3 = st.columns(3)
                    ed = c1.date_input("Date", value=date.today())
                    vend = c2.text_input("Vendor / Supplier")
                    cat = c3.selectbox("Category", EXPENSE_CATEGORIES)
                    amt = c1.number_input("Amount", min_value=0.01, value=1000.0)
                    pm = c2.selectbox("Method", PAYMENT_METHODS)
                    ps = c3.selectbox("Status", ["Paid", "Unpaid"])
                    ref = c1.text_input("Reference #")
                    desc = c2.text_input("Description")
                    rec = c3.checkbox("Recurring")
                    if st.form_submit_button("Save Expense"):
                        if not vend.strip():
                            st.error("Vendor is required.")
                        else:
                            ok, msg = record_expense(ed.isoformat(), vend, cat, amt, pm, ps, None, ref, desc, int(rec), "", user["username"])
                            st.success(msg) if ok else st.error(msg)
                            if ok: st.rerun()
            with t2:
                all_e = fetch_df("SELECT id, expense_date, vendor, category, amount FROM expenses ORDER BY id DESC")
                if all_e.empty:
                    st.info("No expenses to delete.")
                else:
                    sel = st.selectbox("Select Expense to Delete", [f"#{r['id']} | {r['expense_date']} | {r['vendor']} | {r['category']} ({r['amount']})" for _, r in all_e.iterrows()])
                    if st.button("🗑️ Delete Selected Expense"):
                        ok, msg = delete_expense(int(sel.split(" | ")[0].replace("#", "")), user["username"])
                        st.success(msg) if ok else st.error(msg)
                        if ok: st.rerun()

    if not e["df"].empty:
        st.dataframe(e["df"][["id", "expense_date", "vendor", "category", "amount", "payment_method", "payment_status", "description"]], use_container_width=True)


elif page == "Profit & Loss":
    st.title("📈 Profit & Loss Statement")
    per = st.selectbox("Period", ["Today", "This Month", "Last Month", "This Quarter", "This Year"])
    pnl = get_profit_and_loss(*get_period_dates(per))
    st.table(pd.DataFrame([
        ("Gross Revenue", fmt_money(pnl["gross_revenue"], currency)),
        ("Discounts & Returns", fmt_money(pnl["discounts"] + pnl["returns"], currency)),
        ("Net Revenue", fmt_money(pnl["net_revenue"], currency)),
        ("Cost of Goods Sold (COGS)", fmt_money(pnl["cogs"], currency)),
        ("Gross Profit", fmt_money(pnl["gross_profit"], currency)),
        ("Operating Expenses", fmt_money(pnl["operating_expenses"], currency)),
        ("Operating Profit", fmt_money(pnl["operating_profit"], currency)),
        ("Other Income", fmt_money(pnl["other_income"], currency)),
        ("Taxes", fmt_money(pnl["taxes"], currency)),
        ("Net Profit", fmt_money(pnl["net_profit"], currency)),
        ("Net Profit Margin", f"{pnl['net_profit_margin']}%" if pnl["net_profit_margin"] is not None else "Insufficient Data"),
    ], columns=["Line Item", "Amount"]))


elif page == "Cash Flow":
    st.title("💵 Cash Flow (Cash Basis)")
    per = st.selectbox("Period", ["Today", "This Week", "This Month", "Last Month", "This Quarter", "This Year"])
    cf = get_cash_flow(*get_period_dates(per))
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Opening Cash", fmt_money(cf["opening_balance"], currency))
    c2.metric("Inflows", fmt_money(cf["total_inflows"], currency))
    c3.metric("Outflows", fmt_money(cf["total_outflows"], currency))
    c4.metric("Closing Cash", fmt_money(cf["closing_balance"], currency))

    if can_edit:
        with st.expander("➕ Add / Delete Cash Flow Entry"):
            t1, t2 = st.tabs(["Add Cash Entry", "Delete Cash Entry"])
            with t1:
                with st.form("cf_add"):
                    c1, c2, c3 = st.columns(3)
                    pt = c1.selectbox("Type", ["INFLOW", "OUTFLOW"])
                    pc = c2.selectbox("Category", ["Other Income", "Loan Received", "Investment", "Loan Repayment", "Tax Payment", "Other"])
                    pp = c3.text_input("Party / Bank")
                    pa = c1.number_input("Amount", min_value=0.01, value=1000.0)
                    pm = c2.selectbox("Method", ["Bank Transfer", "Cash", "Cheque"])
                    pd_ = c3.date_input("Date", value=date.today())
                    pn = st.text_input("Notes")
                    if st.form_submit_button("Save Entry"):
                        ok, msg = record_other_cash_flow(pt, pc, pp, pa, pm, pd_.isoformat(), pn, user["username"])
                        st.success(msg) if ok else st.error(msg)
                        if ok: st.rerun()
            with t2:
                all_p = fetch_df("SELECT id, payment_date, payment_type, category, party_name, amount FROM payments ORDER BY id DESC")
                if all_p.empty:
                    st.info("No cash flow entries.")
                else:
                    sel = st.selectbox("Select Entry to Delete", [f"#{r['id']} | {r['payment_date']} | {r['payment_type']} | {r['category']} ({r['amount']})" for _, r in all_p.iterrows()])
                    if st.button("🗑️ Delete Selected Cash Entry"):
                        ok, msg = delete_payment(int(sel.split(" | ")[0].replace("#", "")), user["username"])
                        st.success(msg) if ok else st.error(msg)
                        if ok: st.rerun()

    if not cf["df"].empty:
        st.dataframe(cf["df"][["id", "payment_date", "payment_type", "category", "party_name", "amount", "payment_method", "notes"]], use_container_width=True)


elif page == "Inventory & Stock":
    st.title("📦 Inventory & Stock")
    inv = get_inventory_summary()
    c1, c2, c3 = st.columns(3)
    c1.metric("Inventory Value", fmt_money(inv["total_inventory_value"], currency))
    c2.metric("Low Stock", len(inv["low_stock_alerts"]))
    c3.metric("Out of Stock", len(inv["out_of_stock_alerts"]))

    if can_edit:
        with st.expander("➕ Add Product / Stock Movement / Delete Product"):
            t1, t2, t3 = st.tabs(["Add Product", "Stock Movement", "Delete Product"])
            with t1:
                with st.form("add_prod"):
                    c1, c2, c3 = st.columns(3)
                    sku = c1.text_input("SKU")
                    nm = c2.text_input("Product / Service Name")
                    cat = c3.text_input("Category", value="General")
                    pp = c1.number_input("Purchase Price", min_value=0.0, value=100.0)
                    sp = c2.number_input("Selling Price", min_value=0.0, value=150.0)
                    os_q = c3.number_input("Opening Stock", min_value=0.0, value=10.0)
                    ms = c1.number_input("Min Stock", min_value=0.0, value=5.0)
                    is_s = c2.checkbox("Service (Non-Inventory)")
                    if st.form_submit_button("Add Product"):
                        ok, msg = add_product(sku, nm, cat, pp, sp, os_q, ms, int(is_s), user["username"])
                        st.success(msg) if ok else st.error(msg)
                        if ok: st.rerun()
            with t2:
                if not inv["df"].empty:
                    with st.form("mov_add"):
                        mp = st.selectbox("Product", inv["df"]["Product"].tolist())
                        mt = st.selectbox("Type", ["PURCHASE", "ADJUSTMENT"])
                        mq = st.number_input("Quantity", value=5.0)
                        mc = st.number_input("Unit Cost", min_value=0.0, value=100.0)
                        md = st.date_input("Date", value=date.today())
                        mn = st.text_input("Notes")
                        if st.form_submit_button("Record Movement"):
                            pid = int(inv["df"][inv["df"]["Product"] == mp]["ID"].iloc[0])
                            ok, msg = record_inventory_movement(pid, mt, mq, mc, md.isoformat(), "", mn, user["username"])
                            st.success(msg) if ok else st.error(msg)
                            if ok: st.rerun()
            with t3:
                if not inv["df"].empty:
                    sel = st.selectbox("Select Product to Delete", [f"#{r['ID']} | {r['SKU']} - {r['Product']}" for _, r in inv["df"].iterrows()])
                    if st.button("🗑️ Delete Selected Product"):
                        ok, msg = delete_product(int(sel.split(" | ")[0].replace("#", "")), user["username"])
                        st.success(msg) if ok else st.error(msg)
                        if ok: st.rerun()

    if not inv["df"].empty:
        st.dataframe(inv["df"], use_container_width=True)


elif page == "Receivables & Payables":
    st.title("📑 Accounts Receivable & Payable")
    ar, ap = get_ar_summary(), get_ap_summary()
    t1, t2 = st.tabs([f"Receivables ({fmt_money(ar['total_outstanding'], currency)})", f"Payables ({fmt_money(ap['total_outstanding'], currency)})"])
    with t1:
        if not ar["df"].empty:
            st.dataframe(ar["df"], use_container_width=True)
            if can_edit:
                with st.form("ar_pay"):
                    inv = st.selectbox("Invoice", ar["df"]["Invoice #"].tolist())
                    amt = st.number_input("Amount Received", min_value=0.01, value=100.0)
                    pm = st.selectbox("Method", ["Bank Transfer", "Cash", "Card"])
                    pd_ = st.date_input("Date", value=date.today())
                    if st.form_submit_button("Record Receipt"):
                        ok, msg = record_ar_payment(inv, amt, pm, pd_.isoformat(), user["username"])
                        st.success(msg) if ok else st.error(msg)
                        if ok: st.rerun()
        else:
            st.info("No open receivables.")
    with t2:
        if not ap["df"].empty:
            st.dataframe(ap["df"], use_container_width=True)
            if can_edit:
                with st.form("ap_pay"):
                    inv = st.selectbox("Supplier Invoice", ap["df"]["Invoice #"].tolist())
                    amt = st.number_input("Amount Paid", min_value=0.01, value=100.0)
                    pm = st.selectbox("Method", ["Bank Transfer", "Cash"])
                    pd_ = st.date_input("Date", value=date.today())
                    if st.form_submit_button("Record Payment"):
                        ok, msg = record_ap_payment(inv, amt, pm, pd_.isoformat(), user["username"])
                        st.success(msg) if ok else st.error(msg)
                        if ok: st.rerun()
        else:
            st.info("No open payables.")


elif page == "Budgets & Targets":
    st.title("🎯 Budgets & Financial Targets")
    if can_edit:
        with st.expander("➕ Set / Delete Budget"):
            t1, t2 = st.tabs(["Set Budget", "Delete Budget"])
            with t1:
                with st.form("b_add"):
                    c1, c2, c3 = st.columns(3)
                    pt = c1.selectbox("Type", ["Monthly", "Quarterly", "Annual"])
                    pl = c2.text_input("Label", value=date.today().strftime("%Y-%m"))
                    sd = c3.date_input("Start", value=date.today().replace(day=1))
                    ed = c1.date_input("End", value=date.today())
                    st_ = c2.number_input("Sales Target", min_value=0.0, value=500000.0)
                    eb = c3.number_input("Expense Budget", min_value=0.0, value=300000.0)
                    sb = c1.number_input("Salary Budget", min_value=0.0, value=150000.0)
                    mb = c2.number_input("Marketing Budget", min_value=0.0, value=30000.0)
                    pt_ = c3.number_input("Profit Target", min_value=0.0, value=150000.0)
                    if st.form_submit_button("Save Budget"):
                        ok, msg = save_budget(pt, pl, sd.isoformat(), ed.isoformat(), st_, eb, sb, mb, pt_, user["username"])
                        st.success(msg) if ok else st.error(msg)
                        if ok: st.rerun()
            with t2:
                bdf_list = fetch_df("SELECT period_label FROM budgets")
                if not bdf_list.empty:
                    sel = st.selectbox("Budget to Delete", bdf_list["period_label"].tolist())
                    if st.button("🗑️ Delete Budget"):
                        ok, msg = delete_budget(sel, user["username"])
                        st.success(msg) if ok else st.error(msg)
                        if ok: st.rerun()
    bdf = fetch_df("SELECT * FROM budgets ORDER BY start_date DESC")
    if not bdf.empty:
        st.dataframe(bdf, use_container_width=True)


elif page == "Financial Ratios":
    st.title("📐 Financial Ratios & Balance Sheet Items")
    if can_edit:
        with st.expander("➕ Add / Delete Assets & Liabilities"):
            t1, t2 = st.tabs(["Add Asset/Liability", "Delete Asset/Liability"])
            with t1:
                with st.form("al_add"):
                    c1, c2, c3 = st.columns(3)
                    knd = c1.selectbox("Kind", ["Asset", "Liability"])
                    nm = c2.text_input("Name")
                    styp = c3.selectbox("Type", ["Cash", "Equipment", "Property", "Other", "Payable", "Short-Term Loan", "Long-Term Loan", "Equity"])
                    is_c = c1.checkbox("Current (Short-Term)", value=True)
                    amt = c2.number_input("Value / Amount", min_value=0.0, value=100000.0)
                    dt = c3.date_input("As Of", value=date.today())
                    if st.form_submit_button("Save"):
                        ok, msg = add_asset_or_liability(knd, nm, styp, int(is_c), amt, dt.isoformat(), "", user["username"])
                        st.success(msg) if ok else st.error(msg)
                        if ok: st.rerun()
            with t2:
                k_del = st.selectbox("Table", ["Asset", "Liability"])
                tbl = "assets" if k_del == "Asset" else "liabilities"
                items = fetch_df(f"SELECT id, name FROM {tbl}")
                if not items.empty:
                    sel = st.selectbox("Select Item", [f"#{r['id']} | {r['name']}" for _, r in items.iterrows()])
                    if st.button("🗑️ Delete Item"):
                        ok, msg = delete_asset_or_liability(k_del, int(sel.split(" | ")[0].replace("#", "")), user["username"])
                        st.success(msg) if ok else st.error(msg)
                        if ok: st.rerun()
    ratios = get_financial_ratios(*get_period_dates("This Month"))
    st.dataframe(pd.DataFrame(ratios), use_container_width=True)


elif page == "AI Financial Assistant":
    st.title("🤖 Fin Pro AI Assistant")
    c1, c2, c3 = st.columns(3)
    prov = c1.selectbox("Provider", list(PROVIDER_CONFIG.keys()))
    mod = c2.selectbox("Model", PROVIDER_CONFIG[prov]["models"])
    k_ov = c3.text_input("API Key Override (Optional)", type="password")
    q = st.text_area("Ask any financial question about your business:")
    if st.button("Ask Fin Pro AI", type="primary") and q.strip():
        with st.spinner("Analyzing live financial records..."):
            ok, ans = ask_ai(q, prov, mod, currency, k_ov)
        st.markdown(ans) if ok else st.error(ans)


elif page == "Reports & Data Import":
    st.title("📤 Reports & Bulk Import")
    s_d, e_d = st.date_input("Start Date", date.today().replace(day=1)), st.date_input("End Date", date.today())
    rtype = st.selectbox("Report Type", ["Sales Report", "Expense Report", "Profit & Loss", "Cash Flow", "Inventory"])
    if rtype == "Sales Report":
        df_rep = get_sales_summary(s_d, e_d)["df"]
    elif rtype == "Expense Report":
        df_rep = get_expense_summary(s_d, e_d)["df"]
    elif rtype == "Profit & Loss":
        pnl = get_profit_and_loss(s_d, e_d)
        df_rep = pd.DataFrame([{"Metric": k, "Value": float(v) if v is not None else "Insufficient Data"} for k, v in pnl.items()])
    elif rtype == "Cash Flow":
        df_rep = get_cash_flow(s_d, e_d)["df"]
    else:
        df_rep = get_inventory_summary()["df"]

    c1, c2 = st.columns(2)
    c1.download_button("📥 Download Excel (.xlsx)", data=export_excel({rtype: df_rep}, f"{biz['name']} - {rtype}", currency), file_name=f"{rtype.replace(' ', '_')}.xlsx")
    c2.download_button("📥 Download PDF (.pdf)", data=export_pdf(df_rep, f"{biz['name']} - {rtype}", currency), file_name=f"{rtype.replace(' ', '_')}.pdf")


elif page == "Business Setup & Security":
    st.title("🔐 Business Setup, Backup & Audit Logs")
    if not is_admin:
        st.warning("Admin role required to modify business settings, reset data, or restore backups.")
    else:
        st.subheader("🏢 Universal Business Profile")
        with st.form("setup_biz_form"):
            c1, c2 = st.columns(2)
            bname = c1.text_input("Business Name", value=biz["name"])
            ind_idx = INDUSTRIES.index(biz["industry"]) if biz["industry"] in INDUSTRIES else INDUSTRIES.index("Other")
            bind = c2.selectbox("Industry", INDUSTRIES, index=ind_idx)
            custom_ind = c2.text_input("Custom Industry (if 'Other')", value="" if biz["industry"] in INDUSTRIES else biz["industry"])
            bcurr = c1.selectbox("Default Currency", list(CURRENCIES.keys()), index=list(CURRENCIES.keys()).index(biz["currency"]) if biz["currency"] in CURRENCIES else 0)
            bocash = c2.number_input("Opening Cash Balance", min_value=0.0, value=float(to_decimal(biz["opening_cash_balance"])))
            baddr = st.text_input("Business Address", value=biz.get("address", ""))
            if st.form_submit_button("💾 Save Business Profile", type="primary"):
                final_ind = custom_ind.strip() if (bind == "Other" and custom_ind.strip()) else bind
                update_business_profile(bname, final_ind, bcurr, bocash, baddr, user["username"])
                st.success("Business profile updated!")
                st.rerun()

        st.subheader("📦 Quick Product / Service Setup")
        with st.expander("➕ Add or Delete Products / Services"):
            pt1, pt2 = st.tabs(["Add Product / Service", "Delete Product / Service"])
            with pt1:
                with st.form("setup_add_prod"):
                    p1, p2, p3 = st.columns(3)
                    psku = p1.text_input("SKU / Code")
                    pnm = p2.text_input("Product / Service Name")
                    pcat = p3.text_input("Category", value="General")
                    ppp = p1.number_input("Purchase / Cost Price", min_value=0.0, value=100.0)
                    psp = p2.number_input("Selling Price", min_value=0.0, value=150.0)
                    pos = p3.number_input("Opening Stock", min_value=0.0, value=10.0)
                    pms = p1.number_input("Minimum Stock Alert", min_value=0.0, value=5.0)
                    pis = p2.checkbox("Service (No Physical Stock)")
                    if st.form_submit_button("Add Product / Service"):
                        if not psku.strip() or not pnm.strip():
                            st.error("SKU and Name are required.")
                        else:
                            ok, msg = add_product(psku, pnm, pcat, ppp, psp, pos, pms, int(pis), user["username"])
                            st.success(msg) if ok else st.error(msg)
                            if ok: st.rerun()
            with pt2:
                prods_cur = fetch_df("SELECT id, sku, name, category, selling_price FROM products ORDER BY id DESC")
                if prods_cur.empty:
                    st.info("No products/services configured.")
                else:
                    sel_pr = st.selectbox("Select Product to Delete", [f"#{r['id']} | {r['sku']} - {r['name']} ({r['category']})" for _, r in prods_cur.iterrows()])
                    if st.button("🗑️ Delete Selected Product / Service"):
                        ok, msg = delete_product(int(sel_pr.split(" | ")[0].replace("#", "")), user["username"])
                        st.success(msg) if ok else st.error(msg)
                        if ok: st.rerun()

        st.subheader("🧹 Data Reset & Demo Controls")
        col_r1, col_r2 = st.columns(2)
        with col_r1:
            if st.button("🧹 Clear All Data (Start Fresh Business)"):
                ok, msg = reset_business_data(biz["name"], biz["industry"], biz["currency"], "0.00", user["username"])
                st.success(msg) if ok else st.error(msg)
                if ok: st.rerun()
        with col_r2:
            if st.button("🔄 Reload Demo Dataset"):
                seed_demo_data(force=True)
                st.success("Demo data loaded.")
                st.rerun()

        st.subheader("💾 Database Backup & Restore")
        col_b1, col_b2 = st.columns(2)
        with col_b1:
            if os.path.exists(DB_PATH):
                with open(DB_PATH, "rb") as f:
                    st.download_button("📥 Download Database Backup (.db)", data=f.read(), file_name="fin_pro_backup.db")
        with col_b2:
            rest_file = st.file_uploader("Restore Database from Backup (.db)", type=["db"])
            if rest_file and st.button("♻️ Restore Uploaded Backup"):
                raw = rest_file.read()
                if raw.startswith(b"SQLite format 3"):
                    with open(DB_PATH, "wb") as f:
                        f.write(raw)
                    log_audit(user["username"], "RESTORE", "database", "1", "Restored database from backup", DB_PATH)
                    st.success("Database restored successfully!")
                    st.rerun()
                else:
                    st.error("Invalid SQLite .db file.")

    st.subheader("📜 Audit Logs")
    st.dataframe(fetch_df("SELECT timestamp, username, action, table_name, record_id, details FROM audit_logs ORDER BY id DESC LIMIT 50"), use_container_width=True)
   
