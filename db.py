import sqlite3
from pathlib import Path
import sys
import hashlib
import uuid
from config import WAREHOUSES


def runtime_dir():
    if getattr(sys, 'frozen', False):
        return Path(sys.executable).parent
    return Path(__file__).parent

BASE_DIR = runtime_dir()
DB_PATH = BASE_DIR / 'crm.db'
BACKUP_DIR = BASE_DIR / 'backups'


def get_conn():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn


def hash_password(password: str):
    return hashlib.sha256(password.encode('utf-8')).hexdigest()


def new_uid():
    return uuid.uuid4().hex[:12].upper()


def ensure_column(conn, table, col, ddl):
    cols = [r[1] for r in conn.execute(f"PRAGMA table_info({table})").fetchall()]
    if col not in cols:
        conn.execute(f"ALTER TABLE {table} ADD COLUMN {ddl}")


def init_db():
    BACKUP_DIR.mkdir(exist_ok=True)
    conn = get_conn(); cur = conn.cursor()
    cur.execute("""
    CREATE TABLE IF NOT EXISTS users (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        username TEXT UNIQUE NOT NULL,
        password_hash TEXT NOT NULL,
        role TEXT DEFAULT 'operator',
        name TEXT DEFAULT '',
        created_at TEXT DEFAULT CURRENT_TIMESTAMP
    )""")
    cur.execute("""
    CREATE TABLE IF NOT EXISTS warehouses (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        code TEXT UNIQUE NOT NULL,
        name TEXT DEFAULT '',
        active INTEGER DEFAULT 1
    )""")
    cur.execute("""
    CREATE TABLE IF NOT EXISTS products (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        barcode TEXT UNIQUE NOT NULL,
        article TEXT, factory_code TEXT, size TEXT, color TEXT, model TEXT, name_ru TEXT, name_zh TEXT,
        legal_entity TEXT DEFAULT '', price_yuan REAL
    )""")
    ensure_column(conn, 'products', 'legal_entity', "legal_entity TEXT DEFAULT ''")
    ensure_column(conn, 'products', 'price_yuan', "price_yuan REAL")
    cur.execute("""
    CREATE TABLE IF NOT EXISTS bags (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        uid TEXT UNIQUE,
        bag_code TEXT UNIQUE NOT NULL,
        bag_number INTEGER NOT NULL,
        warehouse TEXT NOT NULL,
        status TEXT NOT NULL DEFAULT 'open',
        operator TEXT DEFAULT '',
        created_at TEXT DEFAULT CURRENT_TIMESTAMP,
        closed_at TEXT
    )""")
    ensure_column(conn, 'bags', 'uid', "uid TEXT")
    ensure_column(conn, 'bags', 'operator', "operator TEXT DEFAULT ''")
    cur.execute("""
    CREATE TABLE IF NOT EXISTS bag_items (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        bag_id INTEGER NOT NULL,
        product_id INTEGER,
        barcode TEXT NOT NULL,
        article TEXT, factory_code TEXT, size TEXT,
        qty INTEGER NOT NULL DEFAULT 1,
        scanned_at TEXT DEFAULT CURRENT_TIMESTAMP,
        FOREIGN KEY(bag_id) REFERENCES bags(id),
        UNIQUE(bag_id, barcode)
    )""")
    ensure_column(conn, 'bag_items', 'scanned_at', "scanned_at TEXT DEFAULT CURRENT_TIMESTAMP")

    # заполнить uid у старых мешков после обновления v7 -> v8
    for row in cur.execute("SELECT id FROM bags WHERE uid IS NULL OR uid='' ").fetchall():
        cur.execute("UPDATE bags SET uid=? WHERE id=?", (new_uid(), row['id']))
    cur.execute("CREATE UNIQUE INDEX IF NOT EXISTS idx_bags_uid ON bags(uid)")

    cur.execute("""
    CREATE TABLE IF NOT EXISTS shipments (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        uid TEXT UNIQUE NOT NULL,
        cargo_code TEXT NOT NULL,
        ship_date TEXT NOT NULL,
        note TEXT DEFAULT '',
        status TEXT DEFAULT 'open',
        created_by TEXT DEFAULT '',
        created_at TEXT DEFAULT CURRENT_TIMESTAMP,
        closed_at TEXT
    )""")
    cur.execute("""
    CREATE TABLE IF NOT EXISTS shipment_bags (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        shipment_id INTEGER NOT NULL,
        bag_id INTEGER NOT NULL,
        scanned_at TEXT DEFAULT CURRENT_TIMESTAMP,
        operator TEXT DEFAULT '',
        FOREIGN KEY(shipment_id) REFERENCES shipments(id),
        FOREIGN KEY(bag_id) REFERENCES bags(id),
        UNIQUE(shipment_id, bag_id)
    )""")

    if not cur.execute("SELECT 1 FROM users LIMIT 1").fetchone():
        cur.execute("INSERT INTO users(username,password_hash,role,name) VALUES (?,?,?,?)", ('admin', hash_password('admin'), 'admin', 'Admin'))
    if not cur.execute("SELECT 1 FROM warehouses LIMIT 1").fetchone():
        for w in WAREHOUSES:
            cur.execute("INSERT OR IGNORE INTO warehouses(code,name,active) VALUES (?,?,1)", (w, w))
    conn.commit(); conn.close()
