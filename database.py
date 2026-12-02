import os
import sqlite3
from datetime import datetime, timedelta

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DB_PATH = os.path.join(BASE_DIR, "biriyani_challenge.db")


def get_db():
    """Return a SQLite connection with Row factory and foreign keys enabled."""
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA foreign_keys = ON")
    return conn


def init_db():
    """Initialize SQLite tables and seed realistic sample data if empty."""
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
            updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        );

        CREATE TABLE IF NOT EXISTS users (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT NOT NULL,
            email TEXT UNIQUE NOT NULL,
            phone TEXT,
            department TEXT,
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
            status TEXT NOT NULL DEFAULT 'Approved' CHECK (status IN ('Pending', 'Approved')),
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

    # Safe migrations for existing databases (add username & password_hash to users)
    user_cols = [r["name"] for r in cur.execute("PRAGMA table_info(users)").fetchall()]
    if "username" not in user_cols:
        cur.execute("ALTER TABLE users ADD COLUMN username TEXT")
    if "password_hash" not in user_cols:
        cur.execute("ALTER TABLE users ADD COLUMN password_hash TEXT")
    cur.execute("CREATE UNIQUE INDEX IF NOT EXISTS idx_users_username ON users(username) WHERE username IS NOT NULL")

    # Safe migration: add expected_qty and show_on_home to donation_items if missing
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

    # Safe migration: add donor_phone, donor_address, status to donations if missing
    don_cols = [r["name"] for r in cur.execute("PRAGMA table_info(donations)").fetchall()]
    if "donor_phone" not in don_cols:
        cur.execute("ALTER TABLE donations ADD COLUMN donor_phone TEXT")
    if "donor_address" not in don_cols:
        cur.execute("ALTER TABLE donations ADD COLUMN donor_address TEXT")
    if "status" not in don_cols:
        cur.execute("ALTER TABLE donations ADD COLUMN status TEXT NOT NULL DEFAULT 'Approved'")

    # Seed preset donation items if empty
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

    # Seed settings if not exists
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


def seed_sample_data(cur):
    """Populate realistic sample data so every page looks lively on first launch."""
    volunteers = [
        ("Arjun Menon", "arjun.menon@gmail.com", "9847011223", "B.Tech CSE", 1),
        ("Fathima Zahra", "fathima.zahra@gmail.com", "9847022334", "B.Com Finance", 1),
        ("Rahul Krishnan", "rahul.krishnan@gmail.com", "9847033445", "B.Tech ECE", 1),
        ("Sneha Nair", "sneha.nair@gmail.com", "9847044556", "BA English", 1),
        ("Muhammed Dilshad", "dilshad.m@gmail.com", "9847055667", "BBA", 1),
    ]
    cur.executemany(
        "INSERT INTO users (name, email, phone, department, is_active) VALUES (?, ?, ?, ?, ?)",
        volunteers,
    )

    now = datetime.now()
    # 12 sample orders totaling 248 packets out of 500 target (49.6%)
    sample_orders = [
        (1, "Dr. Rajeshwari Varma", "9447100201", 25, 3000.0, "Staff Quarters", "Paid", "UPI", "Delivered", "Faculty bulk order", (now - timedelta(days=5)).strftime("%Y-%m-%d %H:%M:%S")),
        (1, "Anandhu S.", "9447100202", 12, 1440.0, "Boys Hostel Block A", "Paid", "Cash", "Pending", "Deliver at 12:30 PM", (now - timedelta(days=4)).strftime("%Y-%m-%d %H:%M:%S")),
        (2, "Meera & Friends", "9447100203", 18, 2160.0, "Ladies Hostel", "Paid", "UPI", "Pending", "Less spicy preferred", (now - timedelta(days=4)).strftime("%Y-%m-%d %H:%M:%S")),
        (2, "NSS Unit Batch", "9447100204", 40, 4800.0, "Main Auditorium", "Paid", "UPI", "Delivered", "Event lunch boxes", (now - timedelta(days=3)).strftime("%Y-%m-%d %H:%M:%S")),
        (3, "Karthik Soman", "9447100205", 8, 960.0, "Library Gate", "Pending", "Cash", "Pending", "Will pay on delivery", (now - timedelta(days=3)).strftime("%Y-%m-%d %H:%M:%S")),
        (3, "CS Final Year", "9447100206", 35, 4200.0, "CSE Seminar Hall", "Paid", "UPI", "Pending", "Pack together", (now - timedelta(days=2)).strftime("%Y-%m-%d %H:%M:%S")),
        (4, "Amina Sherin", "9447100207", 10, 1200.0, "Town Junction", "Paid", "Cash", "Pending", "", (now - timedelta(days=2)).strftime("%Y-%m-%d %H:%M:%S")),
        (4, "College Office Staff", "9447100208", 22, 2640.0, "Admin Block", "Paid", "UPI", "Delivered", "Include extra pickle", (now - timedelta(days=1)).strftime("%Y-%m-%d %H:%M:%S")),
        (5, "Nikhil & Hostel Roommates", "9447100209", 15, 1800.0, "Boys Hostel Block B", "Pending", "Cash", "Pending", "", (now - timedelta(days=1)).strftime("%Y-%m-%d %H:%M:%S")),
        (5, "Alumni Association", "9447100210", 30, 3600.0, "Main Campus Gate", "Paid", "UPI", "Pending", "Pickup by car", (now - timedelta(hours=10)).strftime("%Y-%m-%d %H:%M:%S")),
        (1, "Deepak Kumar", "9447100211", 14, 1680.0, "Mechanical Block", "Paid", "Cash", "Pending", "", (now - timedelta(hours=5)).strftime("%Y-%m-%d %H:%M:%S")),
        (2, "Sreelakshmi P.", "9447100212", 19, 2280.0, "Commerce Department", "Pending", "UPI", "Pending", "UPI link sent", (now - timedelta(hours=2)).strftime("%Y-%m-%d %H:%M:%S")),
    ]
    cur.executemany(
        """
        INSERT INTO orders (volunteer_id, customer_name, phone, quantity, total_amount, place, payment_status, payment_method, delivery_status, notes, created_at)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        """,
        sample_orders,
    )

    today_str = now.strftime("%Y-%m-%d")
    yesterday_str = (now - timedelta(days=1)).strftime("%Y-%m-%d")
    two_days_ago = (now - timedelta(days=2)).strftime("%Y-%m-%d")

    sample_expenses = [
        ("Fresh Chicken (Wholesale)", "Ingredients", 8400.0, two_days_ago, "First batch 42 kg @ 200/kg"),
        ("Basmati Rice (Aged)", "Ingredients", 4800.0, two_days_ago, "60 kg premium long-grain"),
        ("Biodegradable Food Containers & Foil", "Packaging", 2150.0, yesterday_str, "500 boxes + spoons + tissues"),
        ("Commercial LPG Cylinders & Firewood", "Cooking & Fuel", 1850.0, yesterday_str, "2 large cylinders"),
        ("Garam Masala, Saffron & Cashews", "Ingredients", 1620.0, today_str, "Whole spices & garnish"),
        ("Mini Tempo Van Rental", "Transport", 900.0, today_str, "Market to college kitchen"),
    ]
    cur.executemany(
        "INSERT INTO expenses (title, category, amount, expense_date, notes) VALUES (?, ?, ?, ?, ?)",
        sample_expenses,
    )

    sample_donations = [
        ("In-Kind", "Ulli (Onion)", 25, "kg", "K. Madhavan & Family", "Fresh red onions delivered to kitchen"),
        ("In-Kind", "Upp (Salt)", 10, "packets", "2023 Batch Commerce Alumni", "1kg iodized salt packets"),
        ("In-Kind", "Mulak (Chilli)", 5, "kg", "Green Valley Supermarket", "Green chilli & Kashmiri chilli powder"),
        ("In-Kind", "Basmati Rice", 30, "kg", "Prof. Thomas George", "Sponsorsed 1 full sack"),
        ("In-Kind", "Sunflower Oil", 15, "liters", "Fathima Traders", "3 tins of 5L each"),
        ("In-Kind", "Pure Ghee", 4, "kg", "Milma Booth Campus", "For dum aroma"),
        ("In-Kind", "Chicken", 20, "kg", "Bismillah Poultry Farm", "Cleaned & cut"),
        ("Cash", "Cash Contribution", 5000, "INR", "College PTA Committee", "General kitchen support"),
        ("Cash", "Cash Contribution", 2500, "INR", "Anonymous Well-Wisher", "For packaging & water bottles"),
    ]
    cur.executemany(
        "INSERT INTO donations (donation_type, item_name, quantity, unit, donor_name, notes) VALUES (?, ?, ?, ?, ?, ?)",
        sample_donations,
    )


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
