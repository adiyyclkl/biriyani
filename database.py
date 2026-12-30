import os
import sqlite3
from datetime import datetime, timedelta

from dotenv import load_dotenv

load_dotenv()

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DB_PATH = os.path.join(BASE_DIR, "biriyani_challenge.db")


def get_database_url() -> str:
    """Return normalized PostgreSQL DATABASE_URL if configured, else empty string."""
    load_dotenv(override=False)
    url = (os.getenv("DATABASE_URL") or "").strip()
    if url.startswith("postgres://"):
        url = "postgresql://" + url[len("postgres://") :]
    return url


def is_postgres() -> bool:
    return bool(get_database_url())


class DbRow(dict):
    """Dict row that also supports integer indexing like sqlite3.Row."""

    def __getitem__(self, key):
        if isinstance(key, int):
            return list(self.values())[key]
        return super().__getitem__(key)


class _PgCursorWrapper:
    """Wraps a psycopg2 RealDictCursor to expose sqlite3-compatible lastrowid, rowcount & DbRow."""

    def __init__(self, cursor, lastrowid=None):
        self._cursor = cursor
        self.lastrowid = lastrowid

    @property
    def rowcount(self):
        return self._cursor.rowcount

    def fetchone(self):
        row = self._cursor.fetchone()
        return DbRow(row) if row is not None else None

    def fetchall(self):
        return [DbRow(r) for r in self._cursor.fetchall()]

    def __iter__(self):
        for r in self._cursor:
            yield DbRow(r)


class PgConnection:
    """Lightweight sqlite3-compatible wrapper around a psycopg2 connection for Neon PostgreSQL."""

    def __init__(self, conn):
        self._conn = conn

    def _translate_sql(self, sql: str) -> str:
        return sql.replace("?", "%s")

    def execute(self, sql: str, params=None):
        import psycopg2.extras

        pg_sql = self._translate_sql(sql)
        cur = self._conn.cursor(cursor_factory=psycopg2.extras.RealDictCursor)
        upper = pg_sql.lstrip().upper()
        lastrowid = None

        if upper.startswith("INSERT") and "RETURNING" not in upper and "ON CONFLICT" not in upper:
            cur.execute(pg_sql.rstrip().rstrip(";") + " RETURNING id", params or ())
            row = cur.fetchone()
            if row and "id" in row:
                lastrowid = row["id"]
        else:
            cur.execute(pg_sql, params or ())

        return _PgCursorWrapper(cur, lastrowid=lastrowid)

    def executemany(self, sql: str, seq_of_params):
        import psycopg2.extras

        pg_sql = self._translate_sql(sql)
        cur = self._conn.cursor(cursor_factory=psycopg2.extras.RealDictCursor)
        cur.executemany(pg_sql, seq_of_params)
        return _PgCursorWrapper(cur)

    def commit(self):
        self._conn.commit()

    def rollback(self):
        self._conn.rollback()

    def close(self):
        self._conn.close()


def get_db():
    """Return a database connection (Neon PostgreSQL if DATABASE_URL is set, else SQLite)."""
    db_url = get_database_url()
    if db_url:
        import psycopg2

        conn = psycopg2.connect(db_url, connect_timeout=10)
        return PgConnection(conn)

    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA foreign_keys = ON")
    return conn


def init_db():
    """Initialize database tables (Neon PostgreSQL or SQLite) and default settings/preset items."""
    if is_postgres():
        _init_postgres()
    else:
        _init_sqlite()


def _init_postgres():
    conn = get_db()
    if os.getenv("RUN_INIT_DB") != "1":
        try:
            ready = conn.execute(
                """
                SELECT
                    EXISTS (
                        SELECT 1 FROM information_schema.columns
                        WHERE table_name = 'orders' AND column_name = 'care_of_phone'
                    ) AS has_col,
                    EXISTS (
                        SELECT 1 FROM pg_class
                        WHERE relkind = 'S' AND relname = 'order_code_seq'
                    ) AS has_seq,
                    NOT EXISTS (
                        SELECT 1 FROM orders
                        WHERE customer_name != UPPER(customer_name)
                           OR place != UPPER(place)
                           OR COALESCE(care_of, '') != UPPER(COALESCE(care_of, ''))
                    ) AS is_uppercased
                """
            ).fetchone()
            if ready and ready["has_col"] and ready["has_seq"] and ready["is_uppercased"]:
                conn.close()
                return
        except Exception:
            pass
    ddl_statements = [
        """
        CREATE TABLE IF NOT EXISTS settings (
            id INTEGER PRIMARY KEY CHECK (id = 1),
            event_name TEXT NOT NULL DEFAULT 'College Biriyani Challenge 2026',
            target_orders INTEGER NOT NULL DEFAULT 500,
            packet_price DOUBLE PRECISION NOT NULL DEFAULT 120.0,
            show_detailed_expenses INTEGER NOT NULL DEFAULT 1,
            show_donor_names INTEGER NOT NULL DEFAULT 1,
            upi_id TEXT NOT NULL DEFAULT '',
            upi_name TEXT NOT NULL DEFAULT 'College Biriyani Challenge',
            updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        )
        """,
        """
        CREATE TABLE IF NOT EXISTS users (
            id SERIAL PRIMARY KEY,
            name TEXT NOT NULL,
            email TEXT UNIQUE NOT NULL,
            phone TEXT,
            department TEXT,
            section TEXT NOT NULL DEFAULT 'Students',
            username TEXT UNIQUE,
            password_hash TEXT,
            packets_given INTEGER NOT NULL DEFAULT 0,
            is_active INTEGER NOT NULL DEFAULT 1,
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        )
        """,
        """
        CREATE TABLE IF NOT EXISTS otp_codes (
            id SERIAL PRIMARY KEY,
            email TEXT NOT NULL,
            otp_code TEXT NOT NULL,
            expires_at TIMESTAMP NOT NULL,
            used INTEGER NOT NULL DEFAULT 0,
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        )
        """,
        """
        CREATE TABLE IF NOT EXISTS orders (
            id SERIAL PRIMARY KEY,
            order_code TEXT UNIQUE,
            volunteer_id INTEGER REFERENCES users(id) ON DELETE SET NULL,
            customer_name TEXT NOT NULL,
            phone TEXT NOT NULL,
            quantity INTEGER NOT NULL CHECK (quantity > 0),
            total_amount DOUBLE PRECISION NOT NULL,
            place TEXT NOT NULL,
            payment_status TEXT NOT NULL DEFAULT 'Pending' CHECK (payment_status IN ('Paid', 'Pending')),
            payment_method TEXT NOT NULL DEFAULT 'Cash' CHECK (payment_method IN ('Cash', 'UPI')),
            delivery_status TEXT NOT NULL DEFAULT 'Pending' CHECK (delivery_status IN ('Pending', 'Delivered')),
            cash_handover_status TEXT NOT NULL DEFAULT 'Pending',
            care_of TEXT,
            notes TEXT,
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        )
        """,
        """
        CREATE TABLE IF NOT EXISTS expenses (
            id SERIAL PRIMARY KEY,
            title TEXT NOT NULL,
            category TEXT NOT NULL,
            amount DOUBLE PRECISION NOT NULL CHECK (amount >= 0),
            expense_date TEXT NOT NULL,
            notes TEXT,
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        )
        """,
        """
        CREATE TABLE IF NOT EXISTS donations (
            id SERIAL PRIMARY KEY,
            donation_type TEXT NOT NULL CHECK (donation_type IN ('In-Kind', 'Cash')),
            item_name TEXT NOT NULL,
            quantity DOUBLE PRECISION NOT NULL CHECK (quantity > 0),
            unit TEXT NOT NULL,
            donor_name TEXT NOT NULL,
            donor_phone TEXT,
            donor_address TEXT,
            donor_section TEXT NOT NULL DEFAULT 'Public',
            status TEXT NOT NULL DEFAULT 'Approved' CHECK (status IN ('Pending', 'Approved')),
            payment_status TEXT NOT NULL DEFAULT 'Unpaid',
            payment_method TEXT NOT NULL DEFAULT 'Cash',
            notes TEXT,
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        )
        """,
        """
        CREATE TABLE IF NOT EXISTS donation_items (
            id SERIAL PRIMARY KEY,
            name TEXT UNIQUE NOT NULL,
            default_unit TEXT NOT NULL DEFAULT 'kg',
            expected_qty DOUBLE PRECISION NOT NULL DEFAULT 0,
            show_on_home INTEGER NOT NULL DEFAULT 1,
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        )
        """,
        """
        INSERT INTO settings (id, event_name, target_orders, packet_price, show_detailed_expenses, show_donor_names)
        VALUES (1, 'College Biriyani Challenge 2026', 500, 120.0, 1, 1)
        ON CONFLICT (id) DO NOTHING
        """,
    ]

    for stmt in ddl_statements:
        conn.execute(stmt)

    conn.execute("ALTER TABLE users ADD COLUMN IF NOT EXISTS section TEXT NOT NULL DEFAULT 'Students'")
    conn.execute("ALTER TABLE users ADD COLUMN IF NOT EXISTS packets_given INTEGER NOT NULL DEFAULT 0")
    conn.execute("ALTER TABLE donations ADD COLUMN IF NOT EXISTS payment_status TEXT NOT NULL DEFAULT 'Unpaid'")
    conn.execute("ALTER TABLE donations ADD COLUMN IF NOT EXISTS payment_method TEXT NOT NULL DEFAULT 'Cash'")
    conn.execute("ALTER TABLE donations ADD COLUMN IF NOT EXISTS donor_section TEXT NOT NULL DEFAULT 'Public'")
    conn.execute("ALTER TABLE orders ADD COLUMN IF NOT EXISTS order_code TEXT")
    conn.execute("ALTER TABLE orders ADD COLUMN IF NOT EXISTS cash_handover_status TEXT NOT NULL DEFAULT 'Pending'")
    conn.execute("ALTER TABLE orders ADD COLUMN IF NOT EXISTS care_of TEXT")
    conn.execute("ALTER TABLE orders ADD COLUMN IF NOT EXISTS care_of_phone TEXT")
    conn.execute("ALTER TABLE settings ADD COLUMN IF NOT EXISTS upi_id TEXT NOT NULL DEFAULT ''")
    conn.execute("ALTER TABLE settings ADD COLUMN IF NOT EXISTS upi_name TEXT NOT NULL DEFAULT 'College Biriyani Challenge'")
    conn.execute("UPDATE orders SET order_code = 'BIR-' || (1000 + id) WHERE order_code IS NULL")
    conn.execute(
        """
        UPDATE orders
        SET customer_name = UPPER(customer_name),
            place = UPPER(place),
            care_of = UPPER(COALESCE(care_of, ''))
        WHERE customer_name != UPPER(customer_name)
           OR place != UPPER(place)
           OR COALESCE(care_of, '') != UPPER(COALESCE(care_of, ''))
        """
    )
    conn.execute("CREATE INDEX IF NOT EXISTS idx_orders_volunteer_id ON orders(volunteer_id, id DESC)")
    conn.execute("CREATE INDEX IF NOT EXISTS idx_orders_payment_status ON orders(payment_status)")
    conn.execute("CREATE INDEX IF NOT EXISTS idx_orders_delivery_status ON orders(delivery_status)")
    conn.execute("CREATE INDEX IF NOT EXISTS idx_orders_phone ON orders(phone)")
    conn.execute("CREATE INDEX IF NOT EXISTS idx_donations_status ON donations(status, created_at DESC)")
    conn.execute("CREATE INDEX IF NOT EXISTS idx_donations_item_name ON donations(item_name)")
    conn.execute("CREATE SEQUENCE IF NOT EXISTS order_code_seq START 1")
    conn.execute(
        """
        SELECT setval(
            'order_code_seq',
            GREATEST(
                COALESCE((SELECT last_value FROM order_code_seq), 1),
                COALESCE((
                    SELECT MAX(CAST(SUBSTRING(order_code FROM 5) AS INTEGER))
                    FROM orders
                    WHERE order_code ~ '^BIR-[0-9]+$'
                ), 0)
            ),
            COALESCE((SELECT COUNT(*) > 0 FROM orders), false)
        )
        """
    )

    preset_row = conn.execute("SELECT COUNT(*) AS cnt FROM donation_items").fetchone()
    if preset_row["cnt"] == 0:
        default_items = [
            ("Ulli (Onion)", "kg", 50, 1),
            ("Upp (Salt)", "packets", 20, 1),
            ("Mulak (Chilli)", "kg", 10, 1),
            ("Basmati Rice", "kg", 100, 1),
            ("Chicken", "kg", 80, 1),
            ("Sunflower Oil", "liters", 30, 1),
            ("Pure Ghee", "kg", 10, 1),
            ("Garam Masala & Spices", "packets", 25, 1),
        ]
        conn.executemany(
            "INSERT INTO donation_items (name, default_unit, expected_qty, show_on_home) VALUES (?, ?, ?, ?) ON CONFLICT (name) DO NOTHING",
            default_items,
        )

    conn.commit()
    conn.close()


def _init_sqlite():
    conn = get_db()
    cur = conn.cursor()

    cur.executescript(
        """
        CREATE TABLE IF NOT EXISTS settings (
            id INTEGER PRIMARY KEY CHECK (id = 1),
            event_name TEXT NOT NULL DEFAULT 'College Biriyani Challenge 2026',
            target_orders INTEGER NOT NULL DEFAULT 500,
            packet_price REAL NOT NULL DEFAULT 120.0,
            show_detailed_expenses INTEGER NOT NULL DEFAULT 1,
            show_donor_names INTEGER NOT NULL DEFAULT 1,
            upi_id TEXT NOT NULL DEFAULT '',
            upi_name TEXT NOT NULL DEFAULT 'College Biriyani Challenge',
            updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        );

        CREATE TABLE IF NOT EXISTS users (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT NOT NULL,
            email TEXT UNIQUE NOT NULL,
            phone TEXT,
            department TEXT,
            section TEXT NOT NULL DEFAULT 'Students',
            is_active INTEGER NOT NULL DEFAULT 1,
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        );

        CREATE TABLE IF NOT EXISTS otp_codes (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            email TEXT NOT NULL,
            otp_code TEXT NOT NULL,
            expires_at TIMESTAMP NOT NULL,
            used INTEGER NOT NULL DEFAULT 0,
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        );

        CREATE TABLE IF NOT EXISTS orders (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            volunteer_id INTEGER REFERENCES users(id) ON DELETE SET NULL,
            customer_name TEXT NOT NULL,
            phone TEXT NOT NULL,
            quantity INTEGER NOT NULL CHECK (quantity > 0),
            total_amount REAL NOT NULL,
            place TEXT NOT NULL,
            payment_status TEXT NOT NULL DEFAULT 'Pending' CHECK (payment_status IN ('Paid', 'Pending')),
            payment_method TEXT NOT NULL DEFAULT 'Cash' CHECK (payment_method IN ('Cash', 'UPI')),
            delivery_status TEXT NOT NULL DEFAULT 'Pending' CHECK (delivery_status IN ('Pending', 'Delivered')),
            cash_handover_status TEXT NOT NULL DEFAULT 'Pending',
            care_of TEXT,
            notes TEXT,
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        );

        CREATE TABLE IF NOT EXISTS expenses (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            title TEXT NOT NULL,
            category TEXT NOT NULL,
            amount REAL NOT NULL CHECK (amount >= 0),
            expense_date TEXT NOT NULL,
            notes TEXT,
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        );

        CREATE TABLE IF NOT EXISTS donations (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            donation_type TEXT NOT NULL CHECK (donation_type IN ('In-Kind', 'Cash')),
            item_name TEXT NOT NULL,
            quantity REAL NOT NULL CHECK (quantity > 0),
            unit TEXT NOT NULL,
            donor_name TEXT NOT NULL,
            donor_phone TEXT,
            donor_address TEXT,
            donor_section TEXT NOT NULL DEFAULT 'Public',
            status TEXT NOT NULL DEFAULT 'Approved' CHECK (status IN ('Pending', 'Approved')),
            payment_status TEXT NOT NULL DEFAULT 'Unpaid',
            payment_method TEXT NOT NULL DEFAULT 'Cash',
            notes TEXT,
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        );

        CREATE TABLE IF NOT EXISTS donation_items (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT UNIQUE NOT NULL,
            default_unit TEXT NOT NULL DEFAULT 'kg',
            expected_qty REAL NOT NULL DEFAULT 0,
            show_on_home INTEGER NOT NULL DEFAULT 1,
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        );
        """
    )

    # Safe migrations for existing SQLite databases
    user_cols = [r["name"] for r in cur.execute("PRAGMA table_info(users)").fetchall()]
    if "username" not in user_cols:
        cur.execute("ALTER TABLE users ADD COLUMN username TEXT")
    if "password_hash" not in user_cols:
        cur.execute("ALTER TABLE users ADD COLUMN password_hash TEXT")
    if "section" not in user_cols:
        cur.execute("ALTER TABLE users ADD COLUMN section TEXT NOT NULL DEFAULT 'Students'")
    if "packets_given" not in user_cols:
        cur.execute("ALTER TABLE users ADD COLUMN packets_given INTEGER NOT NULL DEFAULT 0")
    cur.execute("CREATE UNIQUE INDEX IF NOT EXISTS idx_users_username ON users(username) WHERE username IS NOT NULL")

    di_cols = [r["name"] for r in cur.execute("PRAGMA table_info(donation_items)").fetchall()]
    if "expected_qty" not in di_cols:
        cur.execute("ALTER TABLE donation_items ADD COLUMN expected_qty REAL NOT NULL DEFAULT 0")
        default_expected = {
            "Ulli (Onion)": 50,
            "Upp (Salt)": 20,
            "Mulak (Chilli)": 10,
            "Basmati Rice": 100,
            "Chicken": 80,
            "Sunflower Oil": 30,
            "Pure Ghee": 10,
            "Garam Masala & Spices": 25,
        }
        for item_name, exp_val in default_expected.items():
            cur.execute("UPDATE donation_items SET expected_qty = ? WHERE name = ?", (exp_val, item_name))
    if "show_on_home" not in di_cols:
        cur.execute("ALTER TABLE donation_items ADD COLUMN show_on_home INTEGER NOT NULL DEFAULT 1")

    don_cols = [r["name"] for r in cur.execute("PRAGMA table_info(donations)").fetchall()]
    if "donor_phone" not in don_cols:
        cur.execute("ALTER TABLE donations ADD COLUMN donor_phone TEXT")
    if "donor_address" not in don_cols:
        cur.execute("ALTER TABLE donations ADD COLUMN donor_address TEXT")
    if "status" not in don_cols:
        cur.execute("ALTER TABLE donations ADD COLUMN status TEXT NOT NULL DEFAULT 'Approved'")
    if "payment_status" not in don_cols:
        cur.execute("ALTER TABLE donations ADD COLUMN payment_status TEXT NOT NULL DEFAULT 'Unpaid'")
    if "payment_method" not in don_cols:
        cur.execute("ALTER TABLE donations ADD COLUMN payment_method TEXT NOT NULL DEFAULT 'Cash'")
    if "donor_section" not in don_cols:
        cur.execute("ALTER TABLE donations ADD COLUMN donor_section TEXT NOT NULL DEFAULT 'Public'")

    ord_cols = [r["name"] for r in cur.execute("PRAGMA table_info(orders)").fetchall()]
    if "order_code" not in ord_cols:
        cur.execute("ALTER TABLE orders ADD COLUMN order_code TEXT")
    if "cash_handover_status" not in ord_cols:
        cur.execute("ALTER TABLE orders ADD COLUMN cash_handover_status TEXT NOT NULL DEFAULT 'Pending'")
    if "care_of" not in ord_cols:
        cur.execute("ALTER TABLE orders ADD COLUMN care_of TEXT")
    if "care_of_phone" not in ord_cols:
        cur.execute("ALTER TABLE orders ADD COLUMN care_of_phone TEXT")
    cur.execute("UPDATE orders SET order_code = 'BIR-' || (1000 + id) WHERE order_code IS NULL")
    cur.execute(
        """
        UPDATE orders
        SET customer_name = UPPER(customer_name),
            place = UPPER(place),
            care_of = UPPER(COALESCE(care_of, ''))
        WHERE customer_name != UPPER(customer_name)
           OR place != UPPER(place)
           OR COALESCE(care_of, '') != UPPER(COALESCE(care_of, ''))
        """
    )
    cur.execute("CREATE UNIQUE INDEX IF NOT EXISTS idx_orders_order_code ON orders(order_code) WHERE order_code IS NOT NULL")
    cur.execute("CREATE INDEX IF NOT EXISTS idx_orders_volunteer_id ON orders(volunteer_id, id DESC)")
    cur.execute("CREATE INDEX IF NOT EXISTS idx_orders_payment_status ON orders(payment_status)")
    cur.execute("CREATE INDEX IF NOT EXISTS idx_orders_delivery_status ON orders(delivery_status)")
    cur.execute("CREATE INDEX IF NOT EXISTS idx_orders_phone ON orders(phone)")
    cur.execute("CREATE INDEX IF NOT EXISTS idx_donations_status ON donations(status, created_at DESC)")
    cur.execute("CREATE INDEX IF NOT EXISTS idx_donations_item_name ON donations(item_name)")

    set_cols = [r["name"] for r in cur.execute("PRAGMA table_info(settings)").fetchall()]
    if "upi_id" not in set_cols:
        cur.execute("ALTER TABLE settings ADD COLUMN upi_id TEXT NOT NULL DEFAULT ''")
    if "upi_name" not in set_cols:
        cur.execute("ALTER TABLE settings ADD COLUMN upi_name TEXT NOT NULL DEFAULT 'College Biriyani Challenge'")

    preset_count = cur.execute("SELECT COUNT(*) FROM donation_items").fetchone()[0]
    if preset_count == 0:
        default_items = [
            ("Ulli (Onion)", "kg", 50),
            ("Upp (Salt)", "packets", 20),
            ("Mulak (Chilli)", "kg", 10),
            ("Basmati Rice", "kg", 100),
            ("Chicken", "kg", 80),
            ("Sunflower Oil", "liters", 30),
            ("Pure Ghee", "kg", 10),
            ("Garam Masala & Spices", "packets", 25),
        ]
        cur.executemany(
            "INSERT OR IGNORE INTO donation_items (name, default_unit, expected_qty) VALUES (?, ?, ?)",
            default_items,
        )

    existing_settings = cur.execute("SELECT id FROM settings WHERE id = 1").fetchone()
    if not existing_settings:
        cur.execute(
            """
            INSERT INTO settings (id, event_name, target_orders, packet_price, show_detailed_expenses, show_donor_names)
            VALUES (1, 'College Biriyani Challenge 2026', 500, 120.0, 1, 1)
            """
        )

    conn.commit()
    conn.close()


def get_settings(conn=None):
    """Fetch the single challenge settings row."""
    close_after = False
    if conn is None:
        conn = get_db()
        close_after = True
    row = conn.execute("SELECT * FROM settings WHERE id = 1").fetchone()
    if close_after:
        conn.close()
    return row
