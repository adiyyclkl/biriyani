import csv
import io
import json
import os
import re
import secrets
import smtplib
import urllib.parse
import urllib.request
from datetime import datetime, timedelta
from email.message import EmailMessage
from functools import wraps

from dotenv import load_dotenv
from werkzeug.security import check_password_hash, generate_password_hash
from flask import (
    Flask,
    Response,
    flash,
    jsonify,
    make_response,
    redirect,
    render_template,
    request,
    session,
    url_for,
)

from database import get_db, get_settings, init_db, is_postgres
from excel_utils import build_multi_sheet_excel_fast, build_sample_excel, read_spreadsheet_rows
from pdf_utils import build_pdf_download

load_dotenv()

app = Flask(__name__)
app.secret_key = os.getenv("SECRET_KEY", "dev-biriyani-challenge-secret-key")

ADMIN_USERNAME = os.getenv("ADMIN_USERNAME", "admin")
ADMIN_PASSWORD = os.getenv("ADMIN_PASSWORD", "biriyani2026")
WHATSAPP_API_KEY = os.getenv("WHATSAPP_API_KEY", "my_secret_website_key")
ORDER_COLLECTOR_URL = os.getenv("ORDER_COLLECTOR_URL", "https://malhar-order.vercel.app").strip()
VOLUNTEER_SECTIONS = ("Students", "Madad", "Supporters")
DONATION_SECTIONS = ("Students", "Madad", "Supporters", "Public")


def normalize_section(val: str) -> str:
    val = (val or "").strip().title()
    return val if val in VOLUNTEER_SECTIONS else "Students"


def normalize_phone_10(raw: str) -> str:
    """Return 10-digit phone string if valid, else empty string."""
    digits = "".join(ch for ch in (raw or "").strip() if ch.isdigit())
    return digits if len(digits) == 10 else ""


def _coordinator_phone_10(raw: str) -> str:
    """Extract last 10 digits from a coordinator's stored phone (handles +91/spaces)."""
    digits = "".join(ch for ch in (raw or "").strip() if ch.isdigit())
    return digits[-10:] if len(digits) >= 10 else ""


def normalize_donation_section(val: str) -> str:
    val = (val or "").strip().title()
    return val if val in DONATION_SECTIONS else "Public"


def get_ingredient_image(name: str) -> str:
    low = (name or "").lower()
    if "ulli" in low or "onion" in low:
        return "/static/images/ingredients/onion.jpg"
    if "upp" in low or "salt" in low:
        return "/static/images/ingredients/salt.jpg"
    if "mulak" in low or "chilli" in low or "chili" in low:
        return "/static/images/ingredients/chilli1.jpg"
    if "rice" in low or "ari" in low:
        return "/static/images/ingredients/rice.jpg"
    if "chicken" in low or "kozhi" in low:
        return "/static/images/ingredients/chicken.jpg"
    if "ghee" in low or "neyy" in low:
        return "/static/images/ingredients/gee.jpg"
    if "oil" in low:
        return "/static/images/ingredients/oil_ghee.jpg"
    return "/static/images/ingredients/spices.svg"


def generate_unique_order_code(conn) -> str:
    """Generate a sequential customer tracking code starting from BIR-1 (concurrency-safe via Postgres sequence)."""
    if is_postgres():
        for _ in range(10):
            seq_val = conn.execute("SELECT nextval('order_code_seq') AS seq_val").fetchone()["seq_val"]
            candidate = f"BIR-{seq_val}"
            if not conn.execute("SELECT 1 FROM orders WHERE order_code = ?", (candidate,)).fetchone():
                return candidate
        return f"BIR-{secrets.randbelow(900000) + 100000}"

    last_rows = conn.execute(
        "SELECT order_code FROM orders WHERE order_code IS NOT NULL ORDER BY id DESC LIMIT 10"
    ).fetchall()
    max_num = 0
    for row in last_rows:
        raw = (row["order_code"] or "").strip().upper()
        if raw.startswith("BIR-") and raw[4:].isdigit():
            max_num = max(max_num, int(raw[4:]))
        elif raw.isdigit():
            max_num = max(max_num, int(raw))

    next_num = max_num + 1
    while conn.execute("SELECT 1 FROM orders WHERE order_code = ?", (f"BIR-{next_num}",)).fetchone():
        next_num += 1
    return f"BIR-{next_num}"


def build_upi_uri(upi_id: str, upi_name: str, amount: float = 0, note: str = "") -> str:
    """Build a standard NPCI upi://pay deep link URI."""
    params = {
        "pa": upi_id.strip(),
        "pn": (upi_name or "College Biriyani Challenge").strip(),
        "cu": "INR",
    }
    if amount and amount > 0:
        params["am"] = f"{amount:.2f}"
    if note:
        params["tn"] = note.strip()
    return "upi://pay?" + urllib.parse.urlencode(params)

MAIL_SERVER = os.getenv("MAIL_SERVER", "smtp.gmail.com")
MAIL_PORT = int(os.getenv("MAIL_PORT", "587"))
MAIL_USERNAME = os.getenv("MAIL_USERNAME", "").strip()
MAIL_PASSWORD = os.getenv("MAIL_PASSWORD", "").strip()

# Initialize SQLite database & seed sample data on startup
init_db()


# ---------------------------------------------------------------------------
# Helpers & Decorators
# ---------------------------------------------------------------------------
def send_otp_email(to_email: str, otp_code: str, event_name: str) -> tuple[bool, str]:
    """
    Send a 6-digit OTP via Gmail SMTP.
    Falls back to printing the OTP in the terminal if SMTP is not configured.
    Returns (sent_via_smtp: bool, message: str).
    """
    load_dotenv(override=True)
    mail_server = os.getenv("MAIL_SERVER", "smtp.gmail.com")
    mail_port = int(os.getenv("MAIL_PORT", "587"))
    mail_user = os.getenv("MAIL_USERNAME", "").strip()
    mail_pass = os.getenv("MAIL_PASSWORD", "").strip()

    if not mail_user or not mail_pass or "your-email" in mail_user or "your-16-char" in mail_pass:
        print("\n" + "=" * 60)
        print(f"[DEV MODE - OTP] Email: {to_email} | OTP Code: {otp_code}")
        print("=" * 60 + "\n")
        return False, "SMTP not configured — OTP printed in server terminal for testing."

    msg = EmailMessage()
    msg["Subject"] = f"{otp_code} is your OTP for {event_name}"
    msg["From"] = mail_user
    msg["To"] = to_email
    msg.set_content(
        f"Hello Volunteer,\n\n"
        f"Your 6-digit verification code for {event_name} is:\n\n"
        f"    {otp_code}\n\n"
        f"This code is valid for 10 minutes. Do not share it with anyone.\n\n"
        f"Thank you for supporting the College Biriyani Challenge!"
    )

    try:
        with smtplib.SMTP(mail_server, mail_port, timeout=15) as server:
            server.starttls()
            server.login(mail_user, mail_pass)
            server.send_message(msg)
        return True, f"A 6-digit OTP has been sent to {to_email}."
    except Exception as exc:
        print("\n" + "=" * 60)
        print(f"[SMTP FALLBACK - OTP] Failed to send email ({exc}).")
        print(f"[DEV MODE - OTP] Email: {to_email} | OTP Code: {otp_code}")
        print("=" * 60 + "\n")
        return False, f"Could not send email via SMTP ({exc}). Check terminal for OTP."


def volunteer_required(view):
    @wraps(view)
    def wrapped(*args, **kwargs):
        user_id = session.get("user_id")
        if not user_id:
            flash("Please log in with your Gmail OTP to access the Volunteer Portal.", "warning")
            return redirect(url_for("user_login"))
        conn = get_db()
        user = conn.execute("SELECT * FROM users WHERE id = ?", (user_id,)).fetchone()
        conn.close()
        if not user:
            session.pop("user_id", None)
            flash("Account not found. Please log in again.", "error")
            return redirect(url_for("user_login"))
        if not user["is_active"]:
            session.pop("user_id", None)
            flash("Your volunteer account has been blocked by the admin.", "error")
            return redirect(url_for("user_login"))
        return view(*args, **kwargs)

    return wrapped


def admin_required(view):
    @wraps(view)
    def wrapped(*args, **kwargs):
        if not session.get("is_admin"):
            flash("Please log in as Admin to access the Admin Panel.", "warning")
            return redirect(url_for("admin_login"))
        return view(*args, **kwargs)

    return wrapped


@app.context_processor
def inject_globals():
    settings = get_settings()
    return {
        "site_settings": settings,
        "current_year": datetime.now().year,
        "order_collector_url": os.getenv("ORDER_COLLECTOR_URL", ORDER_COLLECTOR_URL).strip(),
    }


# ---------------------------------------------------------------------------
# 1. Public Page & PWA Manifest / Service Worker
# ---------------------------------------------------------------------------
@app.route("/manifest.json")
def pwa_manifest():
    manifest = {
        "name": "Malhar Biriyani Challenge",
        "short_name": "Malhar Biriyani",
        "start_url": "/",
        "scope": "/",
        "display": "standalone",
        "orientation": "portrait",
        "background_color": "#ffffff",
        "theme_color": "#0f5132",
        "icons": [
            {"src": "/static/images/icon-192.png", "sizes": "192x192", "type": "image/png", "purpose": "any maskable"},
            {"src": "/static/images/icon-512.png", "sizes": "512x512", "type": "image/png", "purpose": "any maskable"},
        ],
    }
    return Response(json.dumps(manifest), mimetype="application/manifest+json")


@app.route("/sw.js")
def pwa_service_worker():
    sw_js = """
const CACHE_NAME = 'malhar-biriyani-v1';
const ASSETS = ['/static/images/icon-192.png', '/static/images/icon-512.png', '/static/images/apple-touch-icon.png'];
self.addEventListener('install', (e) => {
  e.waitUntil(caches.open(CACHE_NAME).then((c) => c.addAll(ASSETS)).then(() => self.skipWaiting()));
});
self.addEventListener('activate', (e) => {
  e.waitUntil(self.clients.claim());
});
self.addEventListener('fetch', (e) => {
  if (e.request.method !== 'GET') return;
  e.respondWith(fetch(e.request).catch(() => caches.match(e.request)));
});
""".strip()
    resp = Response(sw_js, mimetype="application/javascript")
    resp.headers["Service-Worker-Allowed"] = "/"
    resp.headers["Cache-Control"] = "no-cache"
    return resp


@app.route("/")
def index():
    conn = get_db()
    settings = get_settings(conn)

    order_stats = conn.execute(
        """
        SELECT
            COUNT(*) AS total_orders,
            COALESCE(SUM(quantity), 0) AS total_packets,
            COALESCE(SUM(total_amount), 0) AS total_revenue,
            COALESCE(SUM(CASE WHEN payment_status = 'Paid' THEN total_amount ELSE 0 END), 0) AS paid_revenue
        FROM orders
        """
    ).fetchone()

    total_packets = int(order_stats["total_packets"] or 0)
    target_orders = max(1, int(settings["target_orders"] or 1))
    progress_pct = round((total_packets / target_orders) * 100, 1)
    progress_bar_pct = min(100, progress_pct)
    remaining_orders = max(0, target_orders - total_packets)

    expenses = conn.execute(
        "SELECT * FROM expenses ORDER BY expense_date DESC, id DESC"
    ).fetchall()
    total_expenses = sum(float(e["amount"]) for e in expenses)

    donations = conn.execute(
        "SELECT * FROM donations WHERE status = 'Approved' ORDER BY donation_type ASC, id DESC"
    ).fetchall()
    in_kind_donations = [d for d in donations if d["donation_type"] == "In-Kind"]
    cash_donations = [d for d in donations if d["donation_type"] == "Cash"]
    total_cash_donations = sum(float(d["quantity"]) for d in cash_donations)

    # Specific items: Only Admin-allowed (show_on_home = 1), summing Approved donations
    preset_rows = conn.execute(
        """
        SELECT pi.id, pi.name, pi.default_unit, pi.expected_qty,
               COALESCE(SUM(CASE WHEN d.donation_type = 'In-Kind' AND d.status = 'Approved' THEN d.quantity ELSE 0 END), 0) AS received_qty
        FROM donation_items pi
        LEFT JOIN donations d ON LOWER(d.item_name) = LOWER(pi.name)
        WHERE pi.show_on_home = 1
        GROUP BY pi.id
        ORDER BY pi.id ASC
        """
    ).fetchall()

    specific_items_progress = []
    for row in preset_rows:
        received = float(row["received_qty"] or 0)
        expected = float(row["expected_qty"] or 0)
        remaining = max(0.0, expected - received)
        pct = round((received / expected) * 100, 1) if expected > 0 else (100.0 if received > 0 else 0.0)
        specific_items_progress.append({
            "name": row["name"],
            "unit": row["default_unit"],
            "received": received,
            "expected": expected,
            "remaining": remaining,
            "pct": pct,
            "bar_pct": min(100.0, pct),
            "image_url": get_ingredient_image(row["name"]),
        })

    conn.close()

    resp = make_response(
        render_template(
            "index.html",
            settings=settings,
            order_stats=order_stats,
            total_packets=total_packets,
            target_orders=target_orders,
            progress_pct=progress_pct,
            progress_bar_pct=progress_bar_pct,
            remaining_orders=remaining_orders,
            expenses=expenses,
            total_expenses=total_expenses,
            in_kind_donations=in_kind_donations,
            cash_donations=cash_donations,
            total_cash_donations=total_cash_donations,
            specific_items_progress=specific_items_progress,
        )
    )
    if not session.get("_flashes"):
        resp.headers["Cache-Control"] = "public, max-age=15, s-maxage=30, stale-while-revalidate=60"
    return resp


@app.route("/public/donate", methods=["POST"])
def public_donate():
    item_name = (request.form.get("item_name") or "").strip()
    unit = (request.form.get("unit") or "kg").strip() or "kg"
    donor_name = (request.form.get("donor_name") or "").strip()
    donor_phone = (request.form.get("donor_phone") or "").strip()
    donor_address = (request.form.get("donor_address") or "").strip()
    donor_section = normalize_donation_section(request.form.get("donor_section"))
    notes = (request.form.get("notes") or "").strip()

    try:
        quantity = float(request.form.get("quantity", 0))
    except ValueError:
        quantity = 0

    if not item_name or quantity <= 0 or not donor_name or not donor_phone or not donor_address:
        flash("Please fill in Quantity (> 0), Your Name, Phone Number, and Address.", "error")
        return redirect(url_for("index"))

    conn = get_db()
    conn.execute(
        """
        INSERT INTO donations (donation_type, item_name, quantity, unit, donor_name, donor_phone, donor_address, donor_section, status, notes)
        VALUES ('In-Kind', ?, ?, ?, ?, ?, ?, ?, 'Pending', ?)
        """,
        (item_name, quantity, unit, donor_name, donor_phone, donor_address, donor_section, notes),
    )
    conn.commit()
    conn.close()

    flash(f"Thank you, {donor_name}! Your donation of {quantity:g} {unit} {item_name} has been submitted for Admin approval.", "success")
    return redirect(url_for("index"))


@app.route("/donations")
def public_donations():
    item_filter = (request.args.get("item") or "").strip()
    section_filter = (request.args.get("section") or "").strip()
    payment_filter = (request.args.get("payment_status") or "").strip()
    q = (request.args.get("q") or "").strip()

    conn = get_db()
    settings = get_settings(conn)

    try:
        page = max(1, int(request.args.get("page", 1)))
    except ValueError:
        page = 1
    per_page = 50
    offset = (page - 1) * per_page

    base_where = " WHERE status = 'Approved'"
    params = []

    if item_filter:
        base_where += " AND LOWER(item_name) = LOWER(?)"
        params.append(item_filter)
    if section_filter in DONATION_SECTIONS:
        base_where += " AND donor_section = ?"
        params.append(section_filter)
    if payment_filter in ("Paid", "Unpaid"):
        base_where += " AND payment_status = ?"
        params.append(payment_filter)
    if q:
        base_where += " AND (item_name LIKE ? OR donor_name LIKE ? OR notes LIKE ?)"
        like_q = f"%{q}%"
        params.extend([like_q, like_q, like_q])

    counts = conn.execute(
        f"""
        SELECT COUNT(*) AS total_count,
               COALESCE(SUM(CASE WHEN COALESCE(payment_status, 'Unpaid') = 'Paid' THEN 1 ELSE 0 END), 0) AS paid_count
        FROM donations {base_where}
        """,
        params,
    ).fetchone()
    total_count = int(counts["total_count"] or 0)
    paid_count = int(counts["paid_count"] or 0)
    unpaid_count = total_count - paid_count
    total_pages = max(1, (total_count + per_page - 1) // per_page)
    if page > total_pages:
        page = total_pages
        offset = (page - 1) * per_page

    donations = conn.execute(
        f"SELECT * FROM donations {base_where} ORDER BY id DESC LIMIT ? OFFSET ?",
        params + [per_page, offset],
    ).fetchall()
    preset_items = conn.execute("SELECT name FROM donation_items ORDER BY name ASC").fetchall()
    conn.close()

    return render_template(
        "public_donations.html",
        settings=settings,
        donations=donations,
        preset_items=preset_items,
        donation_sections=DONATION_SECTIONS,
        item_filter=item_filter,
        section_filter=section_filter,
        payment_filter=payment_filter,
        q=q,
        paid_count=paid_count,
        unpaid_count=unpaid_count,
        page=page,
        total_pages=total_pages,
        total_count=total_count,
        offset=offset,
    )


@app.route("/track")
def track_order():
    code_raw = (request.args.get("code") or "").strip().upper()
    conn = get_db()
    settings = get_settings(conn)
    order = None

    if code_raw:
        cleaned_code = code_raw.lstrip("#").strip()
        normalized = cleaned_code if cleaned_code.startswith("BIR-") else (f"BIR-{cleaned_code}" if cleaned_code.isdigit() else cleaned_code)
        order = conn.execute(
            """
            SELECT o.*,
                   COALESCE(u.name, 'Direct / Admin') AS volunteer_name,
                   COALESCE(u.phone, '') AS volunteer_phone
            FROM orders o
            LEFT JOIN users u ON o.volunteer_id = u.id
            WHERE UPPER(o.order_code) = ? OR UPPER(o.order_code) = ?
            LIMIT 1
            """,
            (code_raw, normalized),
        ).fetchone()
    conn.close()

    upi_uri = ""
    if order and order["payment_status"] == "Pending" and settings["upi_id"]:
        upi_uri = build_upi_uri(
            settings["upi_id"],
            settings["upi_name"],
            float(order["total_amount"]),
            order["order_code"] or f"Order #{order['id']}",
        )

    return render_template(
        "track_order.html",
        settings=settings,
        code=code_raw,
        order=order,
        upi_uri=upi_uri,
    )


@app.route("/upi-qr")
def upi_qr_image():
    """Return a PNG QR code for the configured UPI ID (with optional amount & note)."""
    import qrcode

    settings = get_settings()
    upi_id = (settings["upi_id"] or "").strip()
    if not upi_id:
        return Response("UPI ID not configured", status=404)

    try:
        amount = float(request.args.get("amount", 0) or 0)
    except ValueError:
        amount = 0.0
    note = (request.args.get("note") or "").strip()
    uri = build_upi_uri(upi_id, settings["upi_name"], amount, note)

    qr = qrcode.QRCode(box_size=8, border=2)
    qr.add_data(uri)
    qr.make(fit=True)
    img = qr.make_image(fill_color="#0f172a", back_color="white")
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    buf.seek(0)
    return Response(buf.getvalue(), mimetype="image/png")


# ---------------------------------------------------------------------------
# 2. User / Volunteer Authentication (Gmail + 6-digit OTP)
# ---------------------------------------------------------------------------
@app.route("/user/login", methods=["GET"])
def user_login():
    if session.get("user_id"):
        return redirect(url_for("user_dashboard"))

    pending_email = session.get("otp_email")
    is_new_user = session.get("otp_is_new_user", False)
    return render_template(
        "user_login.html",
        pending_email=pending_email,
        is_new_user=is_new_user,
    )


@app.route("/user/send-otp", methods=["POST"])
def user_send_otp():
    email = (request.form.get("email") or "").strip().lower()
    if not email or not re.match(r"^[a-zA-Z0-9._%+-]+@(gmail|googlemail)\.com$", email):
        flash("Please enter a valid Gmail address (e.g., yourname@gmail.com).", "error")
        return redirect(url_for("user_login"))

    conn = get_db()
    existing_user = conn.execute("SELECT * FROM users WHERE email = ?", (email,)).fetchone()
    if not existing_user:
        conn.close()
        flash("This Gmail is not registered as a volunteer. Only Admin-added volunteers can log in.", "error")
        return redirect(url_for("user_login"))
    if not existing_user["is_active"]:
        conn.close()
        flash("This volunteer account has been blocked by the admin.", "error")
        return redirect(url_for("user_login"))

    otp_code = f"{secrets.randbelow(900000) + 100000}"
    expires_at = (datetime.now() + timedelta(minutes=10)).strftime("%Y-%m-%d %H:%M:%S")

    # Invalidate previous unused OTPs for this email
    conn.execute("UPDATE otp_codes SET used = 1 WHERE email = ? AND used = 0", (email,))
    conn.execute(
        "INSERT INTO otp_codes (email, otp_code, expires_at) VALUES (?, ?, ?)",
        (email, otp_code, expires_at),
    )
    conn.commit()
    settings = get_settings(conn)
    conn.close()

    sent_smtp, msg = send_otp_email(email, otp_code, settings["event_name"])
    session["otp_email"] = email
    session["otp_is_new_user"] = existing_user is None

    flash(msg, "success" if sent_smtp else "info")
    return redirect(url_for("user_login"))


@app.route("/user/verify-otp", methods=["POST"])
def user_verify_otp():
    email = (session.get("otp_email") or request.form.get("email") or "").strip().lower()
    otp_input = (request.form.get("otp_code") or "").strip()
    name = (request.form.get("name") or "").strip()
    phone = (request.form.get("phone") or "").strip()
    department = (request.form.get("department") or "").strip()

    if not email or not otp_input:
        flash("Email and 6-digit OTP are required.", "error")
        return redirect(url_for("user_login"))

    conn = get_db()
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    otp_row = conn.execute(
        """
        SELECT * FROM otp_codes
        WHERE email = ? AND otp_code = ? AND used = 0 AND expires_at >= ?
        ORDER BY id DESC LIMIT 1
        """,
        (email, otp_input, now_str),
    ).fetchone()

    if not otp_row:
        conn.close()
        flash("Invalid or expired OTP. Please check the code or request a new one.", "error")
        return redirect(url_for("user_login"))

    user = conn.execute("SELECT * FROM users WHERE email = ?", (email,)).fetchone()
    if not user:
        conn.close()
        flash("Volunteer account not found. Only Admin-added volunteers can log in.", "error")
        return redirect(url_for("user_login"))
    elif not user["is_active"]:
        conn.close()
        flash("Your volunteer account has been blocked by the admin.", "error")
        return redirect(url_for("user_login"))

    conn.execute("UPDATE otp_codes SET used = 1 WHERE id = ?", (otp_row["id"],))
    conn.commit()
    conn.close()

    session.pop("otp_email", None)
    session.pop("otp_is_new_user", None)
    session["user_id"] = user["id"]
    session["user_name"] = user["name"]
    session["user_email"] = user["email"]

    flash(f"Welcome, {user['name']}! You are now logged in.", "success")
    return redirect(url_for("user_dashboard"))



@app.route("/user/reset-otp", methods=["POST"])
def user_reset_otp():
    session.pop("otp_email", None)
    session.pop("otp_is_new_user", None)
    return redirect(url_for("user_login"))


@app.route("/user/password-login", methods=["POST"])
def user_password_login():
    username = (request.form.get("username") or "").strip().lower()
    password = request.form.get("password") or ""

    if not username or not password:
        flash("Username and password are required.", "error")
        return redirect(url_for("user_login"))

    conn = get_db()
    user = conn.execute(
        "SELECT * FROM users WHERE LOWER(username) = ?",
        (username,),
    ).fetchone()
    conn.close()

    if not user or not user["password_hash"] or not check_password_hash(user["password_hash"], password):
        flash("Invalid username or password.", "error")
        return redirect(url_for("user_login"))

    if not user["is_active"]:
        flash("Your volunteer account has been blocked by the admin.", "error")
        return redirect(url_for("user_login"))

    session["user_id"] = user["id"]
    session["user_name"] = user["name"]
    session["user_email"] = user["email"]
    flash(f"Welcome back, {user['name']}!", "success")
    return redirect(url_for("user_dashboard"))



@app.route("/user/register", methods=["POST"])
def user_register():
    flash("Volunteer self-registration is disabled. Only Admin-added volunteers can sign in.", "error")
    return redirect(url_for("user_login"))


@app.route("/user/logout")
def user_logout():
    session.pop("user_id", None)
    session.pop("user_name", None)
    session.pop("user_email", None)
    flash("You have been logged out.", "info")
    return redirect(url_for("user_login"))


# ---------------------------------------------------------------------------
# 2b. User / Volunteer Dashboard & Orders
# ---------------------------------------------------------------------------
@app.route("/user")
@volunteer_required
def user_dashboard():
    user_id = session["user_id"]
    q = (request.args.get("q") or "").strip()
    payment_filter = (request.args.get("payment_status") or "").strip()

    conn = get_db()
    settings = get_settings(conn)
    user = conn.execute("SELECT * FROM users WHERE id = ?", (user_id,)).fetchone()

    query = "SELECT * FROM orders WHERE volunteer_id = ?"
    params = [user_id]

    if q:
        query += " AND (customer_name LIKE ? OR phone LIKE ? OR place LIKE ? OR order_code LIKE ? OR care_of LIKE ?)"
        like_q = f"%{q}%"
        params.extend([like_q, like_q, like_q, like_q, like_q])
    if payment_filter in ("Paid", "Pending"):
        query += " AND payment_status = ?"
        params.append(payment_filter)
    elif payment_filter == "Delivered":
        query += " AND delivery_status = 'Delivered'"

    query += " ORDER BY id DESC"
    orders = conn.execute(query, params).fetchall()

    my_stats = conn.execute(
        """
        SELECT
            COUNT(*) AS order_count,
            COALESCE(SUM(quantity), 0) AS total_packets,
            COALESCE(SUM(total_amount), 0) AS total_amount,
            COALESCE(SUM(CASE WHEN payment_status = 'Paid' THEN quantity ELSE 0 END), 0) AS paid_packets
        FROM orders
        WHERE volunteer_id = ?
        """,
        (user_id,),
    ).fetchone()
    conn.close()

    session.pop("last_order_success", None)

    return render_template(
        "user_dashboard.html",
        user=user,
        settings=settings,
        orders=orders,
        my_stats=my_stats,
        q=q,
        payment_filter=payment_filter,
    )


@app.route("/user/order-success")
@volunteer_required
def user_order_success():
    last_order_success = session.get("last_order_success")
    if not last_order_success:
        return redirect(url_for("user_dashboard"))
    conn = get_db()
    settings = get_settings(conn)
    conn.close()
    return render_template(
        "user_order_success.html",
        settings=settings,
        last_order_success=last_order_success,
    )


@app.route("/user/orders/add", methods=["POST"])
@volunteer_required
def user_add_order():
    customer_name = (request.form.get("customer_name") or "").strip()
    phone = normalize_phone_10(request.form.get("phone") or "")
    place = (request.form.get("place") or "").strip()
    payment_status = request.form.get("payment_status", "Pending")
    payment_method = request.form.get("payment_method", "Cash")
    care_of = (request.form.get("care_of") or "").strip()
    raw_co_phone = (request.form.get("care_of_phone") or "").strip()
    care_of_phone = normalize_phone_10(raw_co_phone) if raw_co_phone else ""
    notes = (request.form.get("notes") or "").strip()

    try:
        quantity = int(request.form.get("quantity", 0))
    except ValueError:
        quantity = 0

    if not phone:
        flash("Phone Number must be exactly 10 digits.", "error")
        return redirect(url_for("user_dashboard"))
    if not care_of or not care_of_phone:
        flash("C/O Name and 10-digit C/O Phone Number are required.", "error")
        return redirect(url_for("user_dashboard"))
    if not customer_name or not place or quantity <= 0:
        flash("Please fill in Customer Name, 10-digit Phone, Place, and a valid Quantity (> 0).", "error")
        return redirect(url_for("user_dashboard"))


    if payment_status not in ("Paid", "Pending"):
        payment_status = "Pending"
    if payment_method not in ("Cash", "UPI"):
        payment_method = "Cash"

    conn = get_db()
    if not care_of:
        coord = conn.execute("SELECT name, phone FROM users WHERE id = ?", (session["user_id"],)).fetchone()
        if coord:
            care_of = (coord["name"] or "").strip()
            care_of_phone = _coordinator_phone_10(coord["phone"] or "")
    settings = get_settings(conn)
    total_amount = quantity * float(settings["packet_price"])
    order_code = generate_unique_order_code(conn)

    conn.execute(
        """
        INSERT INTO orders (order_code, volunteer_id, customer_name, phone, quantity, total_amount, place, payment_status, payment_method, care_of, care_of_phone, notes)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        """,
        (
            order_code,
            session["user_id"],
            customer_name,
            phone,
            quantity,
            total_amount,
            place,
            payment_status,
            payment_method,
            care_of,
            care_of_phone,
            notes,
        ),
    )
    conn.commit()
    conn.close()

    session["last_order_success"] = {
        "customer_name": customer_name,
        "care_of": care_of,
        "phone": phone,
        "quantity": quantity,
        "total_amount": total_amount,
        "order_code": order_code,
    }
    flash(f"Order for {customer_name} ({quantity} pkts) added! Tracking Code: {order_code}", "success")
    return redirect(url_for("user_order_success"))



@app.route("/user/orders/<int:order_id>/edit", methods=["POST"])
@volunteer_required
def user_edit_order(order_id):
    customer_name = (request.form.get("customer_name") or "").strip()
    phone = normalize_phone_10(request.form.get("phone") or "")
    place = (request.form.get("place") or "").strip()
    payment_status = request.form.get("payment_status", "Pending")
    payment_method = request.form.get("payment_method", "Cash")
    care_of = (request.form.get("care_of") or "").strip()
    raw_co_phone = (request.form.get("care_of_phone") or "").strip()
    care_of_phone = normalize_phone_10(raw_co_phone) if raw_co_phone else ""
    notes = (request.form.get("notes") or "").strip()

    try:
        quantity = int(request.form.get("quantity", 0))
    except ValueError:
        quantity = 0

    if not phone:
        flash("Phone Number must be exactly 10 digits.", "error")
        return redirect(url_for("user_dashboard"))
    if not care_of or not care_of_phone:
        flash("C/O Name and 10-digit C/O Phone Number are required.", "error")
        return redirect(url_for("user_dashboard"))
    if not customer_name or not place or quantity <= 0:
        flash("Invalid order details provided.", "error")
        return redirect(url_for("user_dashboard"))


    conn = get_db()
    order = conn.execute(
        "SELECT * FROM orders WHERE id = ? AND volunteer_id = ?",
        (order_id, session["user_id"]),
    ).fetchone()
    if not order:
        conn.close()
        flash("Order not found or you do not have permission to edit it.", "error")
        return redirect(url_for("user_dashboard"))


    settings = get_settings(conn)
    if not care_of:
        coord = conn.execute("SELECT name, phone FROM users WHERE id = ?", (session["user_id"],)).fetchone()
        if coord:
            care_of = (coord["name"] or "").strip()
            care_of_phone = _coordinator_phone_10(coord["phone"] or "")
    total_amount = quantity * float(settings["packet_price"])

    conn.execute(
        """
        UPDATE orders
        SET customer_name = ?, phone = ?, quantity = ?, total_amount = ?, place = ?,
            payment_status = ?, payment_method = ?, care_of = ?, care_of_phone = ?, notes = ?
        WHERE id = ? AND volunteer_id = ?
        """,
        (
            customer_name,
            phone,
            quantity,
            total_amount,
            place,
            payment_status if payment_status in ("Paid", "Pending") else "Pending",
            payment_method if payment_method in ("Cash", "UPI") else "Cash",
            care_of,
            care_of_phone,
            notes,
            order_id,
            session["user_id"],
        ),
    )
    conn.commit()
    conn.close()
    flash(f"Order #{order_id} updated.", "success")
    return redirect(url_for("user_dashboard"))



@app.route("/user/orders/<int:order_id>/toggle-payment", methods=["POST"])
@volunteer_required
def user_toggle_payment(order_id):
    conn = get_db()
    order = conn.execute(
        "SELECT * FROM orders WHERE id = ? AND volunteer_id = ?",
        (order_id, session["user_id"]),
    ).fetchone()
    if not order:
        conn.close()
        flash("Order not found.", "error")
        return redirect(url_for("user_dashboard"))


    new_status = "Paid" if order["payment_status"] == "Pending" else "Pending"
    conn.execute("UPDATE orders SET payment_status = ? WHERE id = ?", (new_status, order_id))
    conn.commit()
    conn.close()
    flash(f"Order #{order_id} marked as {new_status}.", "success")
    return redirect(url_for("user_dashboard"))



@app.route("/user/orders/bulk-add", methods=["POST"])
@volunteer_required
def user_bulk_add_orders():
    names = request.form.getlist("customer_name[]")
    phones = request.form.getlist("phone[]")
    quantities = request.form.getlist("quantity[]")
    places = request.form.getlist("place[]")
    p_statuses = request.form.getlist("payment_status[]")
    p_methods = request.form.getlist("payment_method[]")
    care_ofs = request.form.getlist("care_of[]")
    notes_list = request.form.getlist("notes[]")

    conn = get_db()
    settings = get_settings(conn)
    packet_price = float(settings["packet_price"])
    coord = conn.execute("SELECT name, phone FROM users WHERE id = ?", (session["user_id"],)).fetchone()
    coord_name = (coord["name"] or "").strip() if coord else ""
    coord_phone = _coordinator_phone_10(coord["phone"] or "") if coord else ""

    added_count = 0
    total_packets = 0
    for idx in range(len(names)):
        c_name = (names[idx] or "").strip()
        c_phone = normalize_phone_10(phones[idx] if idx < len(phones) else "")
        c_place = (places[idx] if idx < len(places) else "").strip()
        c_care_of = (care_ofs[idx] if idx < len(care_ofs) else "").strip()
        c_co_phone = ""
        if not c_care_of:
            c_care_of = coord_name
            c_co_phone = coord_phone
        c_notes = (notes_list[idx] if idx < len(notes_list) else "").strip()
        p_status = p_statuses[idx] if idx < len(p_statuses) else "Pending"
        p_method = p_methods[idx] if idx < len(p_methods) else "Cash"

        if not c_name and not (phones[idx] if idx < len(phones) else "").strip() and not c_place:
            continue

        try:
            qty = int(quantities[idx] if idx < len(quantities) else 0)
        except ValueError:
            qty = 0

        if not c_name or not c_phone or not c_place or qty <= 0:
            continue

        if p_status not in ("Paid", "Pending"):
            p_status = "Pending"
        if p_method not in ("Cash", "UPI"):
            p_method = "Cash"

        order_code = generate_unique_order_code(conn)
        conn.execute(
            """
            INSERT INTO orders (order_code, volunteer_id, customer_name, phone, quantity, total_amount, place, payment_status, payment_method, care_of, care_of_phone, notes)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                order_code,
                session["user_id"],
                c_name,
                c_phone,
                qty,
                qty * packet_price,
                c_place,
                p_status,
                p_method,
                c_care_of,
                c_co_phone,
                c_notes,
            ),
        )
        added_count += 1
        total_packets += qty

    conn.commit()
    conn.close()

    if added_count == 0:
        flash("No valid rows found. Please fill Customer Name, Phone, Place, and Quantity (> 0).", "error")
    else:
        flash(f"Bulk added {added_count} orders ({total_packets} packets) successfully!", "success")
    return redirect(url_for("user_dashboard"))



@app.route("/user/orders/bulk-payment", methods=["POST"])
@volunteer_required
def user_bulk_payment():
    order_ids = request.form.getlist("order_ids[]")
    action = request.form.get("bulk_action", "mark_paid_cash")

    valid_ids = []
    for oid in order_ids:
        try:
            valid_ids.append(int(oid))
        except ValueError:
            pass

    if not valid_ids:
        flash("Please tick at least one order to update.", "warning")
        return redirect(url_for("user_dashboard"))


    placeholders = ",".join(["?"] * len(valid_ids))
    conn = get_db()

    if action == "mark_paid_cash":
        cur = conn.execute(
            f"UPDATE orders SET payment_status = 'Paid', payment_method = 'Cash' WHERE id IN ({placeholders}) AND volunteer_id = ?",
            valid_ids + [session["user_id"]],
        )
        msg = f"{cur.rowcount} order(s) marked as Paid (Cash)."
    elif action == "mark_paid_upi":
        cur = conn.execute(
            f"UPDATE orders SET payment_status = 'Paid', payment_method = 'UPI' WHERE id IN ({placeholders}) AND volunteer_id = ?",
            valid_ids + [session["user_id"]],
        )
        msg = f"{cur.rowcount} order(s) marked as Paid (UPI)."
    elif action == "delete":
        cur = conn.execute(
            f"DELETE FROM orders WHERE id IN ({placeholders}) AND volunteer_id = ?",
            valid_ids + [session["user_id"]],
        )
        msg = f"{cur.rowcount} order(s) deleted."
    else:
        cur = conn.execute(
            f"UPDATE orders SET payment_status = 'Pending' WHERE id IN ({placeholders}) AND volunteer_id = ?",
            valid_ids + [session["user_id"]],
        )
        msg = f"{cur.rowcount} order(s) marked as Pending."

    conn.commit()
    conn.close()
    flash(msg, "success")
    return redirect(url_for("user_dashboard"))



@app.route("/user/orders/<int:order_id>/delete", methods=["POST"])
@volunteer_required
def user_delete_order(order_id):
    conn = get_db()
    cur = conn.execute(
        "DELETE FROM orders WHERE id = ? AND volunteer_id = ?",
        (order_id, session["user_id"]),
    )
    conn.commit()
    conn.close()
    if cur.rowcount:
        flash(f"Order #{order_id} deleted.", "info")
    else:
        flash("Order not found or you do not have permission to delete it.", "error")
    return redirect(url_for("user_dashboard"))


@app.route("/user/orders/export-excel")
@volunteer_required
def user_orders_export_excel():
    user_id = session["user_id"]
    q = (request.args.get("q") or "").strip()
    payment_filter = (request.args.get("payment_status") or "").strip()

    conn = get_db()
    query = "SELECT * FROM orders WHERE volunteer_id = ?"
    params = [user_id]
    if q:
        query += " AND (customer_name LIKE ? OR phone LIKE ? OR place LIKE ? OR care_of LIKE ?)"
        like_q = f"%{q}%"
        params.extend([like_q, like_q, like_q, like_q])
    if payment_filter in ("Paid", "Pending"):
        query += " AND payment_status = ?"
        params.append(payment_filter)
    query += " ORDER BY id DESC"
    orders = conn.execute(query, params).fetchall()
    conn.close()

    headers = ["Order ID", "Customer Name", "Phone", "Packets", "Total Amount (INR)", "Place", "C/O (Care Of)", "Payment Status", "Payment Method", "Delivery Status", "Notes", "Created At"]
    rows = [
        [o["id"], o["customer_name"], o["phone"], o["quantity"], float(o["total_amount"]), o["place"], o["care_of"] or "", o["payment_status"], o["payment_method"], o["delivery_status"], o["notes"] or "", str(o["created_at"])]
        for o in orders
    ]
    filename = f"my_orders_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
    return build_sample_excel(headers, rows, filename, sheet_name="My Orders")


# ---------------------------------------------------------------------------
# 3. Admin Authentication
# ---------------------------------------------------------------------------
@app.route("/admin/login", methods=["GET", "POST"])
def admin_login():
    if session.get("is_admin"):
        return redirect(url_for("admin_dashboard"))

    if request.method == "POST":
        username = (request.form.get("username") or "").strip()
        password = request.form.get("password") or ""
        if username == ADMIN_USERNAME and password == ADMIN_PASSWORD:
            session["is_admin"] = True
            session["admin_username"] = username
            flash("Welcome to the Admin Panel.", "success")
            return redirect(url_for("admin_dashboard"))
        flash("Invalid admin username or password.", "error")

    return render_template("admin_login.html")


@app.route("/admin/logout")
def admin_logout():
    session.pop("is_admin", None)
    session.pop("admin_username", None)
    flash("Logged out of Admin Panel.", "info")
    return redirect(url_for("admin_login"))


# ---------------------------------------------------------------------------
# 3b. Admin Dashboard Overview
# ---------------------------------------------------------------------------
@app.route("/admin")
@admin_required
def admin_dashboard():
    conn = get_db()
    settings = get_settings(conn)

    order_stats = conn.execute(
        """
        SELECT
            COUNT(*) AS total_orders,
            COALESCE(SUM(quantity), 0) AS total_packets,
            COALESCE(SUM(total_amount), 0) AS total_revenue,
            COALESCE(SUM(CASE WHEN payment_status = 'Paid' THEN total_amount ELSE 0 END), 0) AS paid_revenue,
            COALESCE(SUM(CASE WHEN delivery_status = 'Delivered' THEN quantity ELSE 0 END), 0) AS delivered_packets
        FROM orders
        """
    ).fetchone()

    total_expenses = float(
        conn.execute("SELECT COALESCE(SUM(amount), 0) FROM expenses").fetchone()[0]
    )
    total_cash_donations = float(
        conn.execute(
            "SELECT COALESCE(SUM(quantity), 0) FROM donations WHERE donation_type = 'Cash'"
        ).fetchone()[0]
    )
    in_kind_count = conn.execute(
        "SELECT COUNT(*) FROM donations WHERE donation_type = 'In-Kind'"
    ).fetchone()[0]
    active_volunteers = conn.execute(
        "SELECT COUNT(*) FROM users WHERE is_active = 1"
    ).fetchone()[0]

    total_packets = int(order_stats["total_packets"] or 0)
    target_orders = max(1, int(settings["target_orders"] or 1))
    progress_pct = min(100, round((total_packets / target_orders) * 100))

    # Top volunteers for Team Collaboration / Leaderboard card
    top_volunteers = conn.execute(
        """
        SELECT u.id, u.name, u.department, u.is_active,
               COUNT(o.id) AS order_count,
               COALESCE(SUM(o.quantity), 0) AS total_packets
        FROM users u
        LEFT JOIN orders o ON u.id = o.volunteer_id
        GROUP BY u.id
        ORDER BY total_packets DESC, u.name ASC
        LIMIT 5
        """
    ).fetchall()

    # Recent orders for list card
    recent_orders = conn.execute(
        """
        SELECT o.*, COALESCE(u.name, 'Direct / Admin') AS volunteer_name
        FROM orders o
        LEFT JOIN users u ON o.volunteer_id = u.id
        ORDER BY o.id DESC
        LIMIT 5
        """
    ).fetchall()

    # Daily packets for the last 7 days (Order Analytics bar chart)
    daily_rows = conn.execute(
        """
        SELECT DATE(created_at) AS order_day, COALESCE(SUM(quantity), 0) AS packets
        FROM orders
        GROUP BY DATE(created_at)
        ORDER BY order_day DESC
        LIMIT 7
        """
    ).fetchall()
    daily_map = {str(r["order_day"]): int(r["packets"]) for r in daily_rows}

    chart_days = []
    max_day_packets = 1
    for i in range(6, -1, -1):
        d = datetime.now() - timedelta(days=i)
        d_str = d.strftime("%Y-%m-%d")
        val = daily_map.get(d_str, 0)
        if val > max_day_packets:
            max_day_packets = val
        chart_days.append({"label": d.strftime("%a")[0], "full_day": d.strftime("%b %d"), "packets": val})

    for item in chart_days:
        item["height_pct"] = max(18, round((item["packets"] / max_day_packets) * 100)) if item["packets"] > 0 else 22

    conn.close()

    return render_template(
        "admin_dashboard.html",
        active_page="dashboard",
        settings=settings,
        order_stats=order_stats,
        total_packets=total_packets,
        target_orders=target_orders,
        progress_pct=progress_pct,
        total_expenses=total_expenses,
        total_cash_donations=total_cash_donations,
        in_kind_count=in_kind_count,
        active_volunteers=active_volunteers,
        top_volunteers=top_volunteers,
        recent_orders=recent_orders,
        chart_days=chart_days,
    )


# ---------------------------------------------------------------------------
# 3c. Admin Orders Management + CSV Export
# ---------------------------------------------------------------------------
def _build_orders_query(args):
    q = (args.get("q") or "").strip()
    phone = (args.get("phone") or "").strip()
    volunteer_id = (args.get("volunteer_id") or "").strip()
    volunteer_section = (args.get("volunteer_section") or "").strip()
    payment_status = (args.get("payment_status") or "").strip()
    payment_method = (args.get("payment_method") or "").strip()
    delivery_status = (args.get("delivery_status") or "").strip()
    place = (args.get("place") or "").strip()
    care_of = (args.get("care_of") or "").strip()

    query = """
        SELECT o.*,
               COALESCE(u.name, 'Direct / Admin') AS volunteer_name,
               COALESCE(u.section, 'Direct') AS volunteer_section
        FROM orders o
        LEFT JOIN users u ON o.volunteer_id = u.id
        WHERE 1=1
    """
    params = []
    if q:
        query += " AND (o.customer_name LIKE ? OR o.phone LIKE ? OR o.place LIKE ? OR u.name LIKE ? OR o.order_code LIKE ? OR o.care_of LIKE ?)"
        like_q = f"%{q}%"
        params.extend([like_q, like_q, like_q, like_q, like_q, like_q])
    if phone:
        query += " AND (COALESCE(o.care_of_phone, '') LIKE ? OR (COALESCE(o.care_of_phone, '') = '' AND COALESCE(o.care_of, '') = '' AND COALESCE(u.phone, '') LIKE ?))"
        like_p = f"%{phone}%"
        params.extend([like_p, like_p])
    if volunteer_id:
        if volunteer_id == "admin":
            query += " AND o.volunteer_id IS NULL"
        else:
            query += " AND o.volunteer_id = ?"
            params.append(volunteer_id)
    if volunteer_section in VOLUNTEER_SECTIONS:
        query += " AND u.section = ?"
        params.append(volunteer_section)
    if payment_status in ("Paid", "Pending"):
        query += " AND o.payment_status = ?"
        params.append(payment_status)
    if payment_method in ("Cash", "UPI"):
        query += " AND o.payment_method = ?"
        params.append(payment_method)
    if delivery_status in ("Pending", "Delivered"):
        query += " AND o.delivery_status = ?"
        params.append(delivery_status)
    if place:
        query += " AND o.place = ?"
        params.append(place)
    if care_of:
        query += " AND o.care_of = ?"
        params.append(care_of)

    query += " ORDER BY o.id DESC"
    return query, params, {
        "q": q,
        "phone": phone,
        "volunteer_id": volunteer_id,
        "volunteer_section": volunteer_section,
        "payment_status": payment_status,
        "payment_method": payment_method,
        "delivery_status": delivery_status,
        "place": place,
        "care_of": care_of,
    }


@app.route("/admin/orders")
@admin_required
def admin_orders():
    try:
        page = max(1, int(request.args.get("page", 1)))
    except ValueError:
        page = 1
    per_page = 100
    offset = (page - 1) * per_page

    conn = get_db()
    settings = get_settings(conn)
    query, params, filters = _build_orders_query(request.args)

    agg = conn.execute(
        f"""
        SELECT COUNT(*) AS cnt,
               COALESCE(SUM(quantity), 0) AS pkts,
               COALESCE(SUM(total_amount), 0) AS rev,
               COALESCE(SUM(CASE WHEN payment_status = 'Paid' THEN total_amount ELSE 0 END), 0) AS paid
        FROM ({query}) AS sub
        """,
        params,
    ).fetchone()

    total_count = int(agg["cnt"] or 0)
    total_pages = max(1, (total_count + per_page - 1) // per_page)
    if page > total_pages:
        page = total_pages
        offset = (page - 1) * per_page

    orders = conn.execute(f"{query} LIMIT ? OFFSET ?", params + [per_page, offset]).fetchall()

    volunteers = conn.execute("SELECT id, name FROM users ORDER BY name ASC").fetchall()
    places = [
        r["place"]
        for r in conn.execute("SELECT DISTINCT place FROM orders ORDER BY place ASC").fetchall()
    ]
    care_ofs = [
        r["care_of"]
        for r in conn.execute("SELECT DISTINCT care_of FROM orders WHERE care_of IS NOT NULL AND care_of != '' ORDER BY care_of ASC").fetchall()
    ]

    summary = {
        "count": total_count,
        "packets": int(agg["pkts"] or 0),
        "revenue": float(agg["rev"] or 0),
        "paid": float(agg["paid"] or 0),
    }
    conn.close()

    return render_template(
        "admin_orders.html",
        active_page="orders",
        settings=settings,
        orders=orders,
        volunteers=volunteers,
        places=places,
        care_ofs=care_ofs,
        filters=filters,
        summary=summary,
        volunteer_sections=VOLUNTEER_SECTIONS,
        page=page,
        total_pages=total_pages,
        per_page=per_page,
    )


@app.route("/admin/orders/add", methods=["POST"])
@admin_required
def admin_add_order():
    customer_name = (request.form.get("customer_name") or "").strip()
    phone = normalize_phone_10(request.form.get("phone") or "")
    place = (request.form.get("place") or "").strip()
    volunteer_id = request.form.get("volunteer_id") or None
    payment_status = request.form.get("payment_status", "Pending")
    payment_method = request.form.get("payment_method", "Cash")
    delivery_status = request.form.get("delivery_status", "Pending")
    care_of = (request.form.get("care_of") or "").strip()
    raw_co_phone = (request.form.get("care_of_phone") or "").strip()
    care_of_phone = normalize_phone_10(raw_co_phone) if raw_co_phone else ""
    notes = (request.form.get("notes") or "").strip()

    try:
        quantity = int(request.form.get("quantity", 0))
    except ValueError:
        quantity = 0

    if not phone:
        flash("Phone Number must be exactly 10 digits.", "error")
        return redirect(url_for("admin_orders"))
    if care_of and not care_of_phone:
        flash("C/O Phone Number (10 digits) is required when C/O is entered.", "error")
        return redirect(url_for("admin_orders"))
    if raw_co_phone and not care_of_phone:
        flash("C/O Phone Number must be exactly 10 digits.", "error")
        return redirect(url_for("admin_orders"))
    if not customer_name or not place or quantity <= 0:
        flash("Customer Name, 10-digit Phone, Place, and valid Quantity (> 0) are required.", "error")
        return redirect(url_for("admin_orders"))

    if volunteer_id == "" or volunteer_id == "admin":
        volunteer_id = None
    if volunteer_id and (not care_of or not care_of_phone):
        flash("C/O Name and 10-digit C/O Phone Number are required for Order Coordinator orders.", "error")
        return redirect(url_for("admin_orders"))

    conn = get_db()
    if volunteer_id and not care_of:
        coord = conn.execute("SELECT name, phone FROM users WHERE id = ?", (volunteer_id,)).fetchone()
        if coord:
            care_of = (coord["name"] or "").strip()
            care_of_phone = _coordinator_phone_10(coord["phone"] or "")
    settings = get_settings(conn)
    total_amount = quantity * float(settings["packet_price"])
    order_code = generate_unique_order_code(conn)

    conn.execute(
        """
        INSERT INTO orders (order_code, volunteer_id, customer_name, phone, quantity, total_amount, place, payment_status, payment_method, delivery_status, care_of, care_of_phone, notes)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        """,
        (
            order_code,
            volunteer_id,
            customer_name,
            phone,
            quantity,
            total_amount,
            place,
            payment_status if payment_status in ("Paid", "Pending") else "Pending",
            payment_method if payment_method in ("Cash", "UPI") else "Cash",
            delivery_status if delivery_status in ("Pending", "Delivered") else "Pending",
            care_of,
            care_of_phone,
            notes,
        ),
    )
    conn.commit()
    conn.close()
    flash(f"Order for {customer_name} added! Code: {order_code}", "success")
    return redirect(url_for("admin_orders"))


@app.route("/admin/orders/<int:order_id>/edit", methods=["POST"])
@admin_required
def admin_edit_order(order_id):
    customer_name = (request.form.get("customer_name") or "").strip()
    phone = normalize_phone_10(request.form.get("phone") or "")
    place = (request.form.get("place") or "").strip()
    volunteer_id = request.form.get("volunteer_id") or None
    payment_status = request.form.get("payment_status", "Pending")
    payment_method = request.form.get("payment_method", "Cash")
    delivery_status = request.form.get("delivery_status", "Pending")
    care_of = (request.form.get("care_of") or "").strip()
    raw_co_phone = (request.form.get("care_of_phone") or "").strip()
    care_of_phone = normalize_phone_10(raw_co_phone) if raw_co_phone else ""
    notes = (request.form.get("notes") or "").strip()

    try:
        quantity = int(request.form.get("quantity", 0))
    except ValueError:
        quantity = 0

    if not phone:
        flash("Phone Number must be exactly 10 digits.", "error")
        return redirect(url_for("admin_orders"))
    if care_of and not care_of_phone:
        flash("C/O Phone Number (10 digits) is required when C/O is entered.", "error")
        return redirect(url_for("admin_orders"))
    if raw_co_phone and not care_of_phone:
        flash("C/O Phone Number must be exactly 10 digits.", "error")
        return redirect(url_for("admin_orders"))
    if not customer_name or not place or quantity <= 0:
        flash("Please provide valid order fields.", "error")
        return redirect(url_for("admin_orders"))

    if volunteer_id == "" or volunteer_id == "admin":
        volunteer_id = None
    if volunteer_id and (not care_of or not care_of_phone):
        flash("C/O Name and 10-digit C/O Phone Number are required for Order Coordinator orders.", "error")
        return redirect(url_for("admin_orders"))

    conn = get_db()
    if volunteer_id and not care_of:
        coord = conn.execute("SELECT name, phone FROM users WHERE id = ?", (volunteer_id,)).fetchone()
        if coord:
            care_of = (coord["name"] or "").strip()
            care_of_phone = _coordinator_phone_10(coord["phone"] or "")
    settings = get_settings(conn)
    total_amount = quantity * float(settings["packet_price"])

    conn.execute(
        """
        UPDATE orders
        SET volunteer_id = ?, customer_name = ?, phone = ?, quantity = ?, total_amount = ?,
            place = ?, payment_status = ?, payment_method = ?, delivery_status = ?, care_of = ?, care_of_phone = ?, notes = ?
        WHERE id = ?
        """,
        (
            volunteer_id,
            customer_name,
            phone,
            quantity,
            total_amount,
            place,
            payment_status if payment_status in ("Paid", "Pending") else "Pending",
            payment_method if payment_method in ("Cash", "UPI") else "Cash",
            delivery_status if delivery_status in ("Pending", "Delivered") else "Pending",
            care_of,
            care_of_phone,
            notes,
            order_id,
        ),
    )
    conn.commit()
    conn.close()
    flash(f"Order #{order_id} updated.", "success")
    return redirect(url_for("admin_orders"))


@app.route("/admin/orders/<int:order_id>/quick-status", methods=["POST"])
@admin_required
def admin_quick_status(order_id):
    action = request.form.get("action")
    conn = get_db()
    if action == "mark_paid":
        conn.execute("UPDATE orders SET payment_status = 'Paid' WHERE id = ?", (order_id,))
        flash(f"Order #{order_id} marked as Paid.", "success")
    elif action == "mark_delivered":
        conn.execute("UPDATE orders SET delivery_status = 'Delivered' WHERE id = ?", (order_id,))
        flash(f"Order #{order_id} marked as Delivered.", "success")
    conn.commit()
    conn.close()
    return redirect(url_for("admin_orders"))


@app.route("/admin/orders/<int:order_id>/delete", methods=["POST"])
@admin_required
def admin_delete_order(order_id):
    conn = get_db()
    conn.execute("DELETE FROM orders WHERE id = ?", (order_id,))
    conn.commit()
    conn.close()
    flash(f"Order #{order_id} deleted.", "info")
    return redirect(url_for("admin_orders"))


@app.route("/admin/orders/bulk-add", methods=["POST"])
@admin_required
def admin_bulk_add_orders():
    names = request.form.getlist("customer_name[]")
    phones = request.form.getlist("phone[]")
    quantities = request.form.getlist("quantity[]")
    places = request.form.getlist("place[]")
    volunteer_ids = request.form.getlist("volunteer_id[]")
    p_statuses = request.form.getlist("payment_status[]")
    p_methods = request.form.getlist("payment_method[]")
    care_ofs = request.form.getlist("care_of[]")
    care_of_phones = request.form.getlist("care_of_phone[]")
    notes_list = request.form.getlist("notes[]")

    conn = get_db()
    settings = get_settings(conn)
    packet_price = float(settings["packet_price"])

    added_count = 0
    total_packets = 0
    for idx in range(len(names)):
        c_name = (names[idx] or "").strip()
        c_phone = normalize_phone_10(phones[idx] if idx < len(phones) else "")
        c_place = (places[idx] if idx < len(places) else "").strip()
        c_care_of = (care_ofs[idx] if idx < len(care_ofs) else "").strip()
        raw_co_phone = (care_of_phones[idx] if idx < len(care_of_phones) else "").strip()
        c_co_phone = normalize_phone_10(raw_co_phone) if raw_co_phone else ""
        c_notes = (notes_list[idx] if idx < len(notes_list) else "").strip()
        vol_raw = (volunteer_ids[idx] if idx < len(volunteer_ids) else "").strip()
        p_status = p_statuses[idx] if idx < len(p_statuses) else "Pending"
        p_method = p_methods[idx] if idx < len(p_methods) else "Cash"

        if not c_name and not (phones[idx] if idx < len(phones) else "").strip() and not c_place:
            continue

        try:
            qty = int(quantities[idx] if idx < len(quantities) else 0)
        except ValueError:
            qty = 0

        if not c_name or not c_phone or not c_place or qty <= 0:
            continue
        if c_care_of and not c_co_phone:
            continue
        if raw_co_phone and not c_co_phone:
            continue

        vol_id = None if (not vol_raw or vol_raw == "admin") else vol_raw
        if vol_id and not c_care_of:
            coord = conn.execute("SELECT name, phone FROM users WHERE id = ?", (vol_id,)).fetchone()
            if coord:
                c_care_of = (coord["name"] or "").strip()
                c_co_phone = _coordinator_phone_10(coord["phone"] or "")
        if p_status not in ("Paid", "Pending"):
            p_status = "Pending"
        if p_method not in ("Cash", "UPI"):
            p_method = "Cash"

        order_code = generate_unique_order_code(conn)
        conn.execute(
            """
            INSERT INTO orders (order_code, volunteer_id, customer_name, phone, quantity, total_amount, place, payment_status, payment_method, care_of, care_of_phone, notes)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (order_code, vol_id, c_name, c_phone, qty, qty * packet_price, c_place, p_status, p_method, c_care_of, c_co_phone, c_notes),
        )
        added_count += 1
        total_packets += qty

    conn.commit()
    conn.close()

    if added_count == 0:
        flash("No valid rows found. Please fill Customer Name, Phone, Place, and Quantity (> 0).", "error")
    else:
        flash(f"Bulk added {added_count} orders ({total_packets} packets).", "success")
    return redirect(url_for("admin_orders"))


@app.route("/admin/orders/bulk-action", methods=["POST"])
@admin_required
def admin_bulk_action_orders():
    order_ids = request.form.getlist("order_ids[]")
    action = request.form.get("bulk_action", "mark_paid_cash")

    valid_ids = []
    for oid in order_ids:
        try:
            valid_ids.append(int(oid))
        except ValueError:
            pass

    if not valid_ids:
        flash("Please tick at least one order.", "warning")
        return redirect(url_for("admin_orders"))

    placeholders = ",".join(["?"] * len(valid_ids))
    conn = get_db()

    if action == "mark_paid_cash":
        cur = conn.execute(
            f"UPDATE orders SET payment_status = 'Paid', payment_method = 'Cash' WHERE id IN ({placeholders})",
            valid_ids,
        )
        msg = f"{cur.rowcount} order(s) marked as Paid (Cash)."
    elif action == "mark_paid_upi":
        cur = conn.execute(
            f"UPDATE orders SET payment_status = 'Paid', payment_method = 'UPI' WHERE id IN ({placeholders})",
            valid_ids,
        )
        msg = f"{cur.rowcount} order(s) marked as Paid (UPI)."
    elif action == "mark_delivered":
        cur = conn.execute(
            f"UPDATE orders SET delivery_status = 'Delivered' WHERE id IN ({placeholders})",
            valid_ids,
        )
        msg = f"{cur.rowcount} order(s) marked as Delivered."
    elif action == "delete":
        cur = conn.execute(f"DELETE FROM orders WHERE id IN ({placeholders})", valid_ids)
        msg = f"{cur.rowcount} order(s) deleted."
    else:
        cur = conn.execute(
            f"UPDATE orders SET payment_status = 'Pending' WHERE id IN ({placeholders})",
            valid_ids,
        )
        msg = f"{cur.rowcount} order(s) marked as Pending."

    conn.commit()
    conn.close()
    flash(msg, "success")
    return redirect(url_for("admin_orders"))


@app.route("/admin/orders/export")
@admin_required
def admin_export_orders():
    conn = get_db()
    query, params, _ = _build_orders_query(request.args)
    orders = conn.execute(query, params).fetchall()
    conn.close()

    output = io.StringIO()
    writer = csv.writer(output)
    writer.writerow(
        [
            "Order ID",
            "Customer Name",
            "Phone",
            "Packets",
            "Total Amount (INR)",
            "Place / Address",
            "Payment Status",
            "Payment Method",
            "Delivery Status",
            "Volunteer",
            "Notes",
            "Created At",
        ]
    )
    for o in orders:
        writer.writerow(
            [
                o["id"],
                o["customer_name"],
                o["phone"],
                o["quantity"],
                f"{float(o['total_amount']):.2f}",
                o["place"],
                o["payment_status"],
                o["payment_method"],
                o["delivery_status"],
                o["volunteer_name"],
                o["notes"] or "",
                o["created_at"],
            ]
        )

    csv_bytes = ("\ufeff" + output.getvalue()).encode("utf-8")
    filename = f"biriyani_orders_{datetime.now().strftime('%Y%m%d_%H%M')}.csv"
    return Response(
        csv_bytes,
        mimetype="text/csv; charset=utf-8",
        headers={"Content-Disposition": f"attachment; filename={filename}"},
    )


@app.route("/admin/orders/export-excel")
@admin_required
def admin_orders_export_excel():
    conn = get_db()
    query, params, _ = _build_orders_query(request.args)
    orders = conn.execute(query, params).fetchall()
    conn.close()

    headers = ["Order ID", "Customer Name", "Phone", "Packets", "Total Amount (INR)", "Place", "C/O (Care Of)", "Payment Status", "Payment Method", "Delivery Status", "Volunteer", "Section", "Notes", "Created At"]
    rows = [
        [o["id"], o["customer_name"], o["phone"], o["quantity"], float(o["total_amount"]), o["place"], o["care_of"] or "", o["payment_status"], o["payment_method"], o["delivery_status"], o["volunteer_name"], o["volunteer_section"], o["notes"] or "", str(o["created_at"])]
        for o in orders
    ]
    filename = f"biriyani_orders_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
    return build_sample_excel(headers, rows, filename, sheet_name="Orders")


@app.route("/admin/orders/export-pdf")
@admin_required
def admin_orders_export_pdf():
    conn = get_db()
    settings = get_settings(conn)
    query, params, filters = _build_orders_query(request.args)
    orders = conn.execute(query, params).fetchall()
    conn.close()

    active = [f"{k}={v}" for k, v in filters.items() if v]
    subtitle = f"{settings['event_name']} — Orders Report" + (f" ({', '.join(active)})" if active else "")
    headers = ["ID", "Customer", "Phone", "Pkts", "Amount", "Place", "Payment", "Delivery", "Volunteer (Section)"]
    rows = [
        [
            o["id"],
            o["customer_name"],
            o["phone"],
            o["quantity"],
            f"Rs. {float(o['total_amount']):,.0f}",
            o["place"],
            f"{o['payment_status']} ({o['payment_method']})",
            o["delivery_status"],
            f"{o['volunteer_name']} ({o['volunteer_section']})",
        ]
        for o in orders
    ]
    filename = f"biriyani_orders_{datetime.now().strftime('%Y%m%d_%H%M')}.pdf"
    return build_pdf_download("Orders Report", subtitle, headers, rows, filename)


@app.route("/admin/orders/packing-list-pdf")
@admin_required
def admin_orders_packing_list_pdf():
    """Generate a Kitchen Packing List PDF grouped by Place / Delivery Address."""
    conn = get_db()
    settings = get_settings(conn)
    delivery_filter = (request.args.get("delivery_status") or "").strip()

    query = """
        SELECT place,
               COUNT(*) AS order_count,
               COALESCE(SUM(quantity), 0) AS total_packets,
               COALESCE(SUM(CASE WHEN payment_status = 'Paid' THEN quantity ELSE 0 END), 0) AS paid_packets,
               COALESCE(SUM(CASE WHEN payment_status = 'Pending' THEN quantity ELSE 0 END), 0) AS pending_packets
        FROM orders
    """
    params = []
    if delivery_filter in ("Pending", "Delivered"):
        query += " WHERE delivery_status = ?"
        params.append(delivery_filter)
    query += " GROUP BY place ORDER BY total_packets DESC, place ASC"

    grouped = conn.execute(query, params).fetchall()
    conn.close()

    grand_packets = sum(int(r["total_packets"]) for r in grouped)
    grand_orders = sum(int(r["order_count"]) for r in grouped)
    subtitle = f"{settings['event_name']} — Total: {grand_packets} Packets across {grand_orders} Orders"
    if delivery_filter:
        subtitle += f" ({delivery_filter} Delivery Only)"

    headers = ["#", "Place / Delivery Location", "Orders", "Total Packets", "Paid Pkts", "Pending Pkts"]
    rows = [
        [idx + 1, r["place"], r["order_count"], r["total_packets"], r["paid_packets"], r["pending_packets"]]
        for idx, r in enumerate(grouped)
    ]
    filename = f"kitchen_packing_list_{datetime.now().strftime('%Y%m%d_%H%M')}.pdf"
    return build_pdf_download("Kitchen Packing List (By Place)", subtitle, headers, rows, filename, landscape_mode=False)


@app.route("/admin/orders/sample-excel")
@admin_required
def admin_orders_sample_excel():
    headers = ["Customer Name", "Phone", "Packets", "Place", "Payment Status", "Payment Method", "Delivery Status", "Notes"]
    sample = [
        ["Anandhu S.", "9847011223", 5, "Boys Hostel Block A", "Pending", "Cash", "Pending", "Deliver at 12:30 PM"],
        ["Meera Nair", "9847022334", 10, "Ladies Hostel", "Paid", "UPI", "Pending", ""],
    ]
    return build_sample_excel(headers, sample, "orders_sample.xlsx")


@app.route("/admin/orders/import-excel", methods=["POST"])
@admin_required
def admin_orders_import_excel():
    file = request.files.get("excel_file")
    if not file or not file.filename:
        flash("Please choose an .xlsx or .csv file to upload.", "error")
        return redirect(url_for("admin_orders"))
    try:
        rows = read_spreadsheet_rows(file)
    except ValueError as exc:
        flash(str(exc), "error")
        return redirect(url_for("admin_orders"))

    conn = get_db()
    packet_price = float(get_settings(conn)["packet_price"])
    vol_rows = conn.execute("SELECT id, name, username FROM users").fetchall()
    vol_by_username = {(v["username"] or "").strip().lower(): v["id"] for v in vol_rows if v["username"]}
    vol_by_name = {(v["name"] or "").strip().lower(): v["id"] for v in vol_rows if v["name"]}

    added = 0
    for r in rows:
        name = r.get("customer name") or r.get("name") or ""
        phone = r.get("phone") or ""
        place = r.get("place") or r.get("address") or ""
        try:
            qty = int(float(r.get("packets") or r.get("quantity") or 0))
        except ValueError:
            qty = 0
        if not name or not phone or not place or qty <= 0:
            continue
        p_status = r.get("payment status") or "Pending"
        p_status = p_status.title() if p_status.title() in ("Paid", "Pending") else "Pending"
        p_method = r.get("payment method") or "Cash"
        p_method = "UPI" if p_method.upper() == "UPI" else "Cash"
        d_status = r.get("delivery status") or "Pending"
        d_status = d_status.title() if d_status.title() in ("Delivered", "Pending") else "Pending"
        care_of = r.get("c/o (care of)") or r.get("c/o") or r.get("care of") or r.get("care_of") or ""
        notes = r.get("notes") or ""
        vol_uname = (r.get("volunteer username") or "").strip().lower()
        vol_name = (r.get("volunteer") or "").strip().lower()
        vol_id = vol_by_username.get(vol_uname) or vol_by_name.get(vol_name) or None

        order_code = generate_unique_order_code(conn)
        conn.execute(
            """
            INSERT INTO orders (order_code, volunteer_id, customer_name, phone, quantity, total_amount, place, care_of, payment_status, payment_method, delivery_status, notes)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (order_code, vol_id, name, phone, qty, qty * packet_price, place, care_of, p_status, p_method, d_status, notes),
        )
        added += 1
    conn.commit()
    conn.close()
    flash(f"Imported {added} order(s) from Excel/CSV!", "success" if added else "warning")
    return redirect(url_for("admin_orders"))


# ---------------------------------------------------------------------------
# 3d. Admin Expenses Management
# ---------------------------------------------------------------------------
def _build_expenses_query(args):
    q = (args.get("q") or "").strip()
    category = (args.get("category") or "").strip()
    date_from = (args.get("date_from") or "").strip()
    date_to = (args.get("date_to") or "").strip()

    query = "SELECT * FROM expenses WHERE 1=1"
    params = []
    if q:
        query += " AND (title LIKE ? OR category LIKE ? OR notes LIKE ?)"
        like_q = f"%{q}%"
        params.extend([like_q, like_q, like_q])
    if category:
        query += " AND category = ?"
        params.append(category)
    if date_from:
        query += " AND expense_date >= ?"
        params.append(date_from)
    if date_to:
        query += " AND expense_date <= ?"
        params.append(date_to)
    query += " ORDER BY expense_date DESC, id DESC"
    return query, params, {"q": q, "category": category, "date_from": date_from, "date_to": date_to}


@app.route("/admin/expenses")
@admin_required
def admin_expenses():
    conn = get_db()
    query, params, filters = _build_expenses_query(request.args)
    expenses = conn.execute(query, params).fetchall()
    total_expenses = sum(float(e["amount"]) for e in expenses)

    category_rows = conn.execute(
        "SELECT category, SUM(amount) AS total FROM expenses GROUP BY category ORDER BY total DESC"
    ).fetchall()
    categories = [r["category"] for r in conn.execute("SELECT DISTINCT category FROM expenses ORDER BY category ASC").fetchall()]
    conn.close()

    return render_template(
        "admin_expenses.html",
        active_page="expenses",
        expenses=expenses,
        total_expenses=total_expenses,
        category_rows=category_rows,
        categories=categories,
        today_str=datetime.now().strftime("%Y-%m-%d"),
        filters=filters,
        q=filters["q"],
    )


@app.route("/admin/expenses/export-excel")
@admin_required
def admin_expenses_export_excel():
    conn = get_db()
    query, params, _ = _build_expenses_query(request.args)
    expenses = conn.execute(query, params).fetchall()
    conn.close()

    headers = ["ID", "Title", "Category", "Amount (INR)", "Date", "Notes"]
    rows = [[e["id"], e["title"], e["category"], float(e["amount"]), e["expense_date"], e["notes"] or ""] for e in expenses]
    filename = f"expenses_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
    return build_sample_excel(headers, rows, filename, sheet_name="Expenses")


@app.route("/admin/expenses/export-pdf")
@admin_required
def admin_expenses_export_pdf():
    conn = get_db()
    settings = get_settings(conn)
    query, params, filters = _build_expenses_query(request.args)
    expenses = conn.execute(query, params).fetchall()
    conn.close()

    total_exp = sum(float(e["amount"]) for e in expenses)
    active = [f"{k}={v}" for k, v in filters.items() if v]
    subtitle = f"{settings['event_name']} — Total: Rs. {total_exp:,.2f}" + (f" ({', '.join(active)})" if active else "")
    headers = ["ID", "Title", "Category", "Amount", "Date", "Notes"]
    rows = [[e["id"], e["title"], e["category"], f"Rs. {float(e['amount']):,.2f}", e["expense_date"], e["notes"] or ""] for e in expenses]
    filename = f"expenses_{datetime.now().strftime('%Y%m%d_%H%M')}.pdf"
    return build_pdf_download("Expenses Report", subtitle, headers, rows, filename)


@app.route("/admin/expenses/add", methods=["POST"])
@admin_required
def admin_add_expense():
    title = (request.form.get("title") or "").strip()
    category = (request.form.get("category") or "Ingredients").strip()
    expense_date = (request.form.get("expense_date") or datetime.now().strftime("%Y-%m-%d")).strip()
    notes = (request.form.get("notes") or "").strip()

    try:
        amount = float(request.form.get("amount", -1))
    except ValueError:
        amount = -1

    if not title or amount < 0:
        flash("Expense title and a valid non-negative amount are required.", "error")
        return redirect(url_for("admin_expenses"))

    conn = get_db()
    conn.execute(
        "INSERT INTO expenses (title, category, amount, expense_date, notes) VALUES (?, ?, ?, ?, ?)",
        (title, category, amount, expense_date, notes),
    )
    conn.commit()
    conn.close()
    flash(f"Expense '{title}' added.", "success")
    return redirect(url_for("admin_expenses"))


@app.route("/admin/expenses/<int:expense_id>/edit", methods=["POST"])
@admin_required
def admin_edit_expense(expense_id):
    title = (request.form.get("title") or "").strip()
    category = (request.form.get("category") or "Ingredients").strip()
    expense_date = (request.form.get("expense_date") or datetime.now().strftime("%Y-%m-%d")).strip()
    notes = (request.form.get("notes") or "").strip()

    try:
        amount = float(request.form.get("amount", -1))
    except ValueError:
        amount = -1

    if not title or amount < 0:
        flash("Invalid expense details.", "error")
        return redirect(url_for("admin_expenses"))

    conn = get_db()
    conn.execute(
        "UPDATE expenses SET title = ?, category = ?, amount = ?, expense_date = ?, notes = ? WHERE id = ?",
        (title, category, amount, expense_date, notes, expense_id),
    )
    conn.commit()
    conn.close()
    flash("Expense updated.", "success")
    return redirect(url_for("admin_expenses"))


@app.route("/admin/expenses/<int:expense_id>/delete", methods=["POST"])
@admin_required
def admin_delete_expense(expense_id):
    conn = get_db()
    conn.execute("DELETE FROM expenses WHERE id = ?", (expense_id,))
    conn.commit()
    conn.close()
    flash("Expense deleted.", "info")
    return redirect(url_for("admin_expenses"))


@app.route("/admin/expenses/bulk-add", methods=["POST"])
@admin_required
def admin_bulk_add_expenses():
    titles = request.form.getlist("title[]")
    categories = request.form.getlist("category[]")
    amounts = request.form.getlist("amount[]")
    dates = request.form.getlist("expense_date[]")
    notes_list = request.form.getlist("notes[]")

    default_date = datetime.now().strftime("%Y-%m-%d")
    conn = get_db()
    added = 0
    total_amt = 0.0

    for idx in range(len(titles)):
        title = (titles[idx] or "").strip()
        cat = (categories[idx] if idx < len(categories) else "Ingredients").strip()
        exp_date = (dates[idx] if idx < len(dates) else default_date).strip() or default_date
        notes = (notes_list[idx] if idx < len(notes_list) else "").strip()

        if not title:
            continue
        try:
            amt = float(amounts[idx] if idx < len(amounts) else -1)
        except ValueError:
            amt = -1
        if amt < 0:
            continue

        conn.execute(
            "INSERT INTO expenses (title, category, amount, expense_date, notes) VALUES (?, ?, ?, ?, ?)",
            (title, cat, amt, exp_date, notes),
        )
        added += 1
        total_amt += amt

    conn.commit()
    conn.close()

    if added == 0:
        flash("No valid expense rows found. Enter Title and Amount (>= 0).", "error")
    else:
        flash(f"Bulk added {added} expense(s) totaling ₹{total_amt:,.2f}.", "success")
    return redirect(url_for("admin_expenses"))


@app.route("/admin/expenses/sample-excel")
@admin_required
def admin_expenses_sample_excel():
    headers = ["Title", "Category", "Amount", "Date", "Notes"]
    today = datetime.now().strftime("%Y-%m-%d")
    sample = [
        ["Fresh Chicken 40 kg", "Ingredients", 8000, today, "Wholesale market"],
        ["Food Boxes 500 pcs", "Packaging", 2200, today, "Biodegradable boxes"],
    ]
    return build_sample_excel(headers, sample, "expenses_sample.xlsx")


@app.route("/admin/expenses/import-excel", methods=["POST"])
@admin_required
def admin_expenses_import_excel():
    file = request.files.get("excel_file")
    if not file or not file.filename:
        flash("Please choose an .xlsx or .csv file to upload.", "error")
        return redirect(url_for("admin_expenses"))
    try:
        rows = read_spreadsheet_rows(file)
    except ValueError as exc:
        flash(str(exc), "error")
        return redirect(url_for("admin_expenses"))

    today = datetime.now().strftime("%Y-%m-%d")
    conn = get_db()
    added = 0
    for r in rows:
        title = r.get("title") or ""
        try:
            amt = float(r.get("amount") or -1)
        except ValueError:
            amt = -1
        if not title or amt < 0:
            continue
        cat = r.get("category") or "Ingredients"
        exp_date = r.get("date") or today
        notes = r.get("notes") or ""
        conn.execute(
            "INSERT INTO expenses (title, category, amount, expense_date, notes) VALUES (?, ?, ?, ?, ?)",
            (title, cat, amt, exp_date[:10], notes),
        )
        added += 1
    conn.commit()
    conn.close()
    flash(f"Imported {added} expense(s) from Excel/CSV!", "success" if added else "warning")
    return redirect(url_for("admin_expenses"))


# ---------------------------------------------------------------------------
# 3e. Admin Donations Management
# ---------------------------------------------------------------------------
def _build_donations_query(args):
    section_filter = (args.get("section") or "").strip()
    item_filter = (args.get("item") or "").strip()
    payment_status = (args.get("payment_status") or "").strip()
    payment_method = (args.get("payment_method") or "").strip()
    q = (args.get("q") or "").strip()

    query = "SELECT * FROM donations WHERE status = 'Approved'"
    params = []
    if section_filter in DONATION_SECTIONS:
        query += " AND donor_section = ?"
        params.append(section_filter)
    if item_filter:
        query += " AND LOWER(item_name) LIKE LOWER(?)"
        params.append(f"%{item_filter}%")
    if payment_status in ("Paid", "Unpaid"):
        query += " AND payment_status = ?"
        params.append(payment_status)
    if payment_method in ("Cash", "GPay"):
        query += " AND payment_method = ?"
        params.append(payment_method)
    if q:
        query += " AND (item_name LIKE ? OR donor_name LIKE ? OR notes LIKE ?)"
        like_q = f"%{q}%"
        params.extend([like_q, like_q, like_q])
    query += " ORDER BY donation_type ASC, id DESC"
    return query, params, {
        "section": section_filter,
        "item": item_filter,
        "payment_status": payment_status,
        "payment_method": payment_method,
        "q": q,
    }


@app.route("/admin/donations")
@admin_required
def admin_donations():
    conn = get_db()
    query, params, filters = _build_donations_query(request.args)
    donations = conn.execute(query, params).fetchall()
    pending_donations = conn.execute(
        "SELECT * FROM donations WHERE status = 'Pending' ORDER BY id DESC"
    ).fetchall()
    preset_items = conn.execute(
        "SELECT * FROM donation_items ORDER BY name ASC"
    ).fetchall()
    in_kind_count = sum(1 for d in donations if d["donation_type"] == "In-Kind")
    total_cash = sum(float(d["quantity"]) for d in donations if d["donation_type"] == "Cash")
    conn.close()

    return render_template(
        "admin_donations.html",
        active_page="donations",
        donations=donations,
        pending_donations=pending_donations,
        preset_items=preset_items,
        in_kind_count=in_kind_count,
        total_cash=total_cash,
        section_filter=filters["section"],
        donation_sections=DONATION_SECTIONS,
        filters=filters,
        q=filters["q"],
    )


@app.route("/admin/donations/export-excel")
@admin_required
def admin_donations_export_excel():
    conn = get_db()
    query, params, _ = _build_donations_query(request.args)
    donations = conn.execute(query, params).fetchall()
    conn.close()

    headers = ["ID", "Type", "Item Name", "Quantity", "Unit", "Donor Name", "Section", "Payment Status", "Payment Mode", "Notes"]
    rows = [
        [d["id"], d["donation_type"], d["item_name"], float(d["quantity"]), d["unit"], d["donor_name"], d["donor_section"] or "Public", d["payment_status"] or "Unpaid", d["payment_method"] or "Cash", d["notes"] or ""]
        for d in donations
    ]
    filename = f"donations_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
    return build_sample_excel(headers, rows, filename, sheet_name="Donations")


@app.route("/admin/donations/export-pdf")
@admin_required
def admin_donations_export_pdf():
    conn = get_db()
    settings = get_settings(conn)
    query, params, filters = _build_donations_query(request.args)
    donations = conn.execute(query, params).fetchall()
    conn.close()

    active = [f"{k}={v}" for k, v in filters.items() if v]
    subtitle = f"{settings['event_name']} — Donations Report" + (f" ({', '.join(active)})" if active else "")
    headers = ["ID", "Type", "Item", "Qty / Amt", "Donor", "Section", "Payment", "Notes"]
    rows = [
        [
            d["id"],
            d["donation_type"],
            d["item_name"],
            f"Rs. {float(d['quantity']):,.0f}" if d["donation_type"] == "Cash" else f"{float(d['quantity']):g} {d['unit']}",
            d["donor_name"],
            d["donor_section"] or "Public",
            f"{d['payment_status'] or 'Unpaid'} ({d['payment_method'] or 'Cash'})",
            d["notes"] or "",
        ]
        for d in donations
    ]
    filename = f"donations_{datetime.now().strftime('%Y%m%d_%H%M')}.pdf"
    return build_pdf_download("Donations Report", subtitle, headers, rows, filename)


@app.route("/admin/donations/<int:donation_id>/approve", methods=["POST"])
@admin_required
def admin_approve_donation(donation_id):
    conn = get_db()
    d = conn.execute("SELECT * FROM donations WHERE id = ?", (donation_id,)).fetchone()
    if d:
        conn.execute("UPDATE donations SET status = 'Approved' WHERE id = ?", (donation_id,))
        conn.commit()
        flash(f"Approved donation: {d['quantity']:g} {d['unit']} {d['item_name']} from {d['donor_name']}. Added to live totals!", "success")
    conn.close()
    return redirect(url_for("admin_donations"))


@app.route("/admin/donations/<int:donation_id>/reject", methods=["POST"])
@admin_required
def admin_reject_donation(donation_id):
    conn = get_db()
    conn.execute("DELETE FROM donations WHERE id = ? AND status = 'Pending'", (donation_id,))
    conn.commit()
    conn.close()
    flash("Pending donation request rejected and removed.", "info")
    return redirect(url_for("admin_donations"))


@app.route("/admin/donations/items/<int:item_id>/toggle-home", methods=["POST"])
@admin_required
def admin_toggle_donation_item_home(item_id):
    conn = get_db()
    row = conn.execute("SELECT * FROM donation_items WHERE id = ?", (item_id,)).fetchone()
    if row:
        new_val = 0 if row["show_on_home"] else 1
        conn.execute("UPDATE donation_items SET show_on_home = ? WHERE id = ?", (new_val, item_id))
        conn.commit()
        flash(
            f"'{row['name']}' is now {'shown on Home Page' if new_val else 'hidden from Home Page'}.",
            "success" if new_val else "info",
        )
    conn.close()
    return redirect(url_for("admin_donations"))


@app.route("/admin/donations/bulk-add", methods=["POST"])
@admin_required
def admin_bulk_add_donations():
    d_types = request.form.getlist("donation_type[]")
    items = request.form.getlist("item_name[]")
    quantities = request.form.getlist("quantity[]")
    units = request.form.getlist("unit[]")
    donors = request.form.getlist("donor_name[]")
    d_sections = request.form.getlist("donor_section[]")
    default_section = normalize_donation_section(request.form.get("default_section"))
    p_statuses = request.form.getlist("payment_status[]")
    p_methods = request.form.getlist("payment_method[]")
    care_ofs = request.form.getlist("care_of[]")
    notes_list = request.form.getlist("notes[]")

    conn = get_db()
    added = 0

    for idx in range(len(donors)):
        d_type = d_types[idx] if idx < len(d_types) else "In-Kind"
        item = (items[idx] if idx < len(items) else "").strip()
        unit = (units[idx] if idx < len(units) else "kg").strip() or "kg"
        donor = (donors[idx] or "").strip()
        d_sec = normalize_donation_section(d_sections[idx] if idx < len(d_sections) and d_sections[idx] else default_section)
        p_status = p_statuses[idx] if idx < len(p_statuses) and p_statuses[idx] in ("Paid", "Unpaid") else "Unpaid"
        p_method = p_methods[idx] if idx < len(p_methods) and p_methods[idx] in ("Cash", "GPay") else "Cash"
        notes = (notes_list[idx] if idx < len(notes_list) else "").strip()

        if d_type not in ("In-Kind", "Cash"):
            d_type = "In-Kind"
        if d_type == "Cash":
            unit = "INR"
            if not item:
                item = "Cash Contribution"

        if not donor and not item:
            continue

        try:
            qty = float(quantities[idx] if idx < len(quantities) else 0)
        except ValueError:
            qty = 0

        if not item or not donor or qty <= 0:
            continue

        conn.execute(
            "INSERT INTO donations (donation_type, item_name, quantity, unit, donor_name, donor_section, payment_status, payment_method, notes) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)",
            (d_type, item, qty, unit, donor, d_sec, p_status, p_method, notes),
        )
        added += 1

    conn.commit()
    conn.close()

    if added == 0:
        flash("No valid donation rows found. Enter Item, Donor Name, and Quantity (> 0).", "error")
    else:
        flash(f"Bulk added {added} donation(s) successfully!", "success")
    return redirect(url_for("admin_donations"))


@app.route("/admin/donations/items/add", methods=["POST"])
@admin_required
def admin_add_donation_item():
    name = (request.form.get("name") or "").strip()
    default_unit = (request.form.get("default_unit") or "kg").strip() or "kg"
    try:
        expected_qty = max(0.0, float(request.form.get("expected_qty", 0) or 0))
    except ValueError:
        expected_qty = 0.0

    if not name:
        flash("Item name is required.", "error")
        return redirect(url_for("admin_donations"))

    conn = get_db()
    try:
        conn.execute(
            "INSERT INTO donation_items (name, default_unit, expected_qty) VALUES (?, ?, ?)",
            (name, default_unit, expected_qty),
        )
        conn.commit()
        flash(f"Preset donation item '{name}' (Expected: {expected_qty:g} {default_unit}) added.", "success")
    except Exception:
        flash(f"Item '{name}' already exists in the preset list.", "warning")
    conn.close()
    return redirect(url_for("admin_donations"))


@app.route("/admin/donations/items/<int:item_id>/edit", methods=["POST"])
@admin_required
def admin_edit_donation_item(item_id):
    default_unit = (request.form.get("default_unit") or "kg").strip() or "kg"
    try:
        expected_qty = max(0.0, float(request.form.get("expected_qty", 0) or 0))
    except ValueError:
        expected_qty = 0.0

    conn = get_db()
    conn.execute(
        "UPDATE donation_items SET default_unit = ?, expected_qty = ? WHERE id = ?",
        (default_unit, expected_qty, item_id),
    )
    conn.commit()
    conn.close()
    flash("Specific item target updated.", "success")
    return redirect(url_for("admin_donations"))


@app.route("/admin/donations/items/<int:item_id>/delete", methods=["POST"])
@admin_required
def admin_delete_donation_item(item_id):
    conn = get_db()
    conn.execute("DELETE FROM donation_items WHERE id = ?", (item_id,))
    conn.commit()
    conn.close()
    flash("Preset donation item removed.", "info")
    return redirect(url_for("admin_donations"))


@app.route("/admin/donations/add", methods=["POST"])
@admin_required
def admin_add_donation():
    donation_type = request.form.get("donation_type", "In-Kind")
    item_name = (request.form.get("item_name") or "").strip()
    unit = (request.form.get("unit") or "kg").strip()
    donor_name = (request.form.get("donor_name") or "").strip()
    donor_section = normalize_donation_section(request.form.get("donor_section"))
    p_status = request.form.get("payment_status", "Unpaid")
    p_method = request.form.get("payment_method", "Cash")
    if p_status not in ("Paid", "Unpaid"):
        p_status = "Unpaid"
    if p_method not in ("Cash", "GPay"):
        p_method = "Cash"
    notes = (request.form.get("notes") or "").strip()

    try:
        quantity = float(request.form.get("quantity", 0))
    except ValueError:
        quantity = 0

    if donation_type not in ("In-Kind", "Cash"):
        donation_type = "In-Kind"
    if donation_type == "Cash" and not item_name:
        item_name = "Cash Contribution"
    if donation_type == "Cash":
        unit = "INR"

    if not item_name or not donor_name or quantity <= 0:
        flash("Item name, donor name, and quantity (> 0) are required.", "error")
        return redirect(url_for("admin_donations"))

    conn = get_db()
    conn.execute(
        "INSERT INTO donations (donation_type, item_name, quantity, unit, donor_name, donor_section, payment_status, payment_method, notes) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)",
        (donation_type, item_name, quantity, unit, donor_name, donor_section, p_status, p_method, notes),
    )
    conn.commit()
    conn.close()
    flash(f"Donation '{item_name}' from {donor_name} added.", "success")
    return redirect(url_for("admin_donations"))


@app.route("/admin/donations/<int:donation_id>/edit", methods=["POST"])
@admin_required
def admin_edit_donation(donation_id):
    donation_type = request.form.get("donation_type", "In-Kind")
    item_name = (request.form.get("item_name") or "").strip()
    unit = (request.form.get("unit") or "kg").strip()
    donor_name = (request.form.get("donor_name") or "").strip()
    donor_section = normalize_donation_section(request.form.get("donor_section"))
    p_status = request.form.get("payment_status", "Unpaid")
    p_method = request.form.get("payment_method", "Cash")
    if p_status not in ("Paid", "Unpaid"):
        p_status = "Unpaid"
    if p_method not in ("Cash", "GPay"):
        p_method = "Cash"
    notes = (request.form.get("notes") or "").strip()

    try:
        quantity = float(request.form.get("quantity", 0))
    except ValueError:
        quantity = 0

    if donation_type == "Cash":
        unit = "INR"
        if not item_name:
            item_name = "Cash Contribution"

    if not item_name or not donor_name or quantity <= 0:
        flash("Invalid donation details.", "error")
        return redirect(url_for("admin_donations"))

    conn = get_db()
    conn.execute(
        "UPDATE donations SET donation_type = ?, item_name = ?, quantity = ?, unit = ?, donor_name = ?, donor_section = ?, payment_status = ?, payment_method = ?, notes = ? WHERE id = ?",
        (donation_type, item_name, quantity, unit, donor_name, donor_section, p_status, p_method, notes, donation_id),
    )
    conn.commit()
    conn.close()
    flash("Donation updated.", "success")
    return redirect(url_for("admin_donations"))


@app.route("/admin/donations/<int:donation_id>/toggle-payment", methods=["POST"])
@admin_required
def admin_toggle_donation_payment(donation_id):
    action = request.form.get("action", "toggle")
    conn = get_db()
    d = conn.execute("SELECT * FROM donations WHERE id = ?", (donation_id,)).fetchone()
    if d:
        if action == "paid_gpay":
            conn.execute("UPDATE donations SET payment_status = 'Paid', payment_method = 'GPay' WHERE id = ?", (donation_id,))
            flash(f"Donation #{donation_id} marked as Paid (GPay).", "success")
        elif action == "paid_cash":
            conn.execute("UPDATE donations SET payment_status = 'Paid', payment_method = 'Cash' WHERE id = ?", (donation_id,))
            flash(f"Donation #{donation_id} marked as Paid (Cash).", "success")
        elif action == "unpaid":
            conn.execute("UPDATE donations SET payment_status = 'Unpaid' WHERE id = ?", (donation_id,))
            flash(f"Donation #{donation_id} marked as Unpaid.", "warning")
        else:
            new_status = "Unpaid" if d["payment_status"] == "Paid" else "Paid"
            conn.execute("UPDATE donations SET payment_status = ? WHERE id = ?", (new_status, donation_id))
            flash(f"Donation #{donation_id} marked as {new_status}.", "success")
        conn.commit()
    conn.close()
    return redirect(url_for("admin_donations"))


@app.route("/admin/donations/<int:donation_id>/delete", methods=["POST"])
@admin_required
def admin_delete_donation(donation_id):
    conn = get_db()
    conn.execute("DELETE FROM donations WHERE id = ?", (donation_id,))
    conn.commit()
    conn.close()
    flash("Donation deleted.", "info")
    return redirect(url_for("admin_donations"))


@app.route("/admin/donations/sample-excel")
@admin_required
def admin_donations_sample_excel():
    headers = ["Type", "Item Name", "Quantity", "Unit", "Donor Name", "Section", "Payment Status", "Payment Mode", "Notes"]
    sample = [
        ["In-Kind", "Ulli (Onion)", 25, "kg", "K. Madhavan", "Supporters", "Unpaid", "Cash", "To be delivered"],
        ["Cash", "Cash Contribution", 2000, "INR", "2024 Batch", "Students", "Unpaid", "GPay", ""],
    ]
    return build_sample_excel(headers, sample, "donations_sample.xlsx")


@app.route("/admin/donations/import-excel", methods=["POST"])
@admin_required
def admin_donations_import_excel():
    file = request.files.get("excel_file")
    if not file or not file.filename:
        flash("Please choose an .xlsx or .csv file to upload.", "error")
        return redirect(url_for("admin_donations"))
    try:
        rows = read_spreadsheet_rows(file)
    except ValueError as exc:
        flash(str(exc), "error")
        return redirect(url_for("admin_donations"))

    conn = get_db()
    added = 0
    for r in rows:
        d_type = r.get("type") or "In-Kind"
        d_type = "Cash" if d_type.lower() == "cash" else "In-Kind"
        item = r.get("item name") or ("Cash Contribution" if d_type == "Cash" else "")
        unit = "INR" if d_type == "Cash" else (r.get("unit") or "kg")
        donor = r.get("donor name") or ""
        try:
            qty = float(r.get("quantity") or 0)
        except ValueError:
            qty = 0
        if not item or not donor or qty <= 0:
            continue
        d_sec = normalize_donation_section(r.get("section") or "Public")
        p_status = r.get("payment status") or "Unpaid"
        p_status = p_status.title() if p_status.title() in ("Paid", "Unpaid") else "Unpaid"
        p_mode = r.get("payment mode") or "Cash"
        p_mode = "GPay" if p_mode.lower() == "gpay" else "Cash"
        notes = r.get("notes") or ""
        conn.execute(
            "INSERT INTO donations (donation_type, item_name, quantity, unit, donor_name, donor_section, payment_status, payment_method, notes) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)",
            (d_type, item, qty, unit, donor, d_sec, p_status, p_mode, notes),
        )
        added += 1
    conn.commit()
    conn.close()
    flash(f"Imported {added} donation(s) from Excel/CSV!", "success" if added else "warning")
    return redirect(url_for("admin_donations"))


# ---------------------------------------------------------------------------
# 3f. Admin Volunteer Management
# ---------------------------------------------------------------------------
@app.route("/admin/volunteers")
@admin_required
def admin_volunteers():
    section_filter = (request.args.get("section") or "").strip()
    q = (request.args.get("q") or "").strip()
    try:
        page = max(1, int(request.args.get("page", 1)))
    except ValueError:
        page = 1
    per_page = 50
    offset = (page - 1) * per_page

    conn = get_db()
    where_sql = " WHERE 1=1"
    params = []
    if section_filter in VOLUNTEER_SECTIONS:
        where_sql += " AND u.section = ?"
        params.append(section_filter)
    if q:
        where_sql += " AND (u.name LIKE ? OR u.username LIKE ? OR u.department LIKE ? OR u.phone LIKE ? OR u.email LIKE ?)"
        like_q = f"%{q}%"
        params.extend([like_q, like_q, like_q, like_q, like_q])

    total_count = int(
        conn.execute(f"SELECT COUNT(*) AS cnt FROM users u {where_sql}", params).fetchone()["cnt"] or 0
    )
    total_pages = max(1, (total_count + per_page - 1) // per_page)
    if page > total_pages:
        page = total_pages
        offset = (page - 1) * per_page

    query = f"""
        SELECT u.*,
               COUNT(o.id) AS order_count,
               COALESCE(SUM(o.quantity), 0) AS total_packets,
               COALESCE(SUM(o.total_amount), 0) AS total_amount,
               COALESCE(SUM(CASE WHEN o.payment_status = 'Paid' AND o.payment_method = 'Cash' THEN o.total_amount ELSE 0 END), 0) AS cash_collected,
               COALESCE(SUM(CASE WHEN o.payment_status = 'Paid' AND o.payment_method = 'Cash' AND o.cash_handover_status = 'Handed Over' THEN o.total_amount ELSE 0 END), 0) AS cash_handed_over
        FROM users u
        LEFT JOIN orders o ON u.id = o.volunteer_id
        {where_sql}
        GROUP BY u.id
        ORDER BY total_packets DESC, u.created_at DESC
        LIMIT ? OFFSET ?
    """
    volunteers = conn.execute(query, params + [per_page, offset]).fetchall()
    conn.close()

    return render_template(
        "admin_volunteers.html",
        active_page="volunteers",
        volunteers=volunteers,
        section_filter=section_filter,
        volunteer_sections=VOLUNTEER_SECTIONS,
        q=q,
        page=page,
        total_pages=total_pages,
        total_count=total_count,
        offset=offset,
    )


@app.route("/admin/volunteers/export-excel")
@admin_required
def admin_volunteers_export_excel():
    section_filter = (request.args.get("section") or "").strip()
    q = (request.args.get("q") or "").strip()
    conn = get_db()
    query = """
        SELECT u.*,
               COUNT(o.id) AS order_count,
               COALESCE(SUM(o.quantity), 0) AS total_packets,
               COALESCE(SUM(o.total_amount), 0) AS total_amount,
               COALESCE(SUM(CASE WHEN o.payment_status = 'Paid' AND o.payment_method = 'Cash' THEN o.total_amount ELSE 0 END), 0) AS cash_collected,
               COALESCE(SUM(CASE WHEN o.payment_status = 'Paid' AND o.payment_method = 'Cash' AND o.cash_handover_status = 'Handed Over' THEN o.total_amount ELSE 0 END), 0) AS cash_handed_over
        FROM users u
        LEFT JOIN orders o ON u.id = o.volunteer_id
        WHERE 1=1
    """
    params = []
    if section_filter in VOLUNTEER_SECTIONS:
        query += " AND u.section = ?"
        params.append(section_filter)
    if q:
        query += " AND (u.name LIKE ? OR u.username LIKE ? OR u.department LIKE ? OR u.phone LIKE ? OR u.email LIKE ?)"
        like_q = f"%{q}%"
        params.extend([like_q, like_q, like_q, like_q, like_q])
    query += " GROUP BY u.id ORDER BY total_packets DESC, u.created_at DESC"
    volunteers = conn.execute(query, params).fetchall()
    conn.close()

    headers = ["ID", "Name", "Username", "Section", "Batch or Place", "Phone", "Email", "Orders", "Packets", "Packets Given", "Total Amount (INR)", "Status"]
    rows = [
        [v["id"], v["name"], v["username"] or "", v["section"] or "Students", v["department"] or "", v["phone"] or "", v["email"], v["order_count"], v["total_packets"], v["packets_given"] or 0, float(v["total_amount"]), "Active" if v["is_active"] else "Blocked"]
        for v in volunteers
    ]
    filename = f"volunteers_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
    return build_sample_excel(headers, rows, filename, sheet_name="Volunteers")


@app.route("/admin/volunteers/add", methods=["POST"])
@admin_required
def admin_add_volunteer():
    name = (request.form.get("name") or "").strip()
    username = (request.form.get("username") or "").strip().lower()
    password = request.form.get("password") or ""
    phone = (request.form.get("phone") or "").strip()
    department = (request.form.get("department") or "").strip()
    section = normalize_section(request.form.get("section"))
    email = (request.form.get("email") or "").strip().lower()

    if not name or not username or not password:
        flash("Name, Username, and Password are required.", "error")
        return redirect(url_for("admin_volunteers"))

    if not email:
        email = f"{username}@volunteer.local"

    conn = get_db()
    if conn.execute("SELECT id FROM users WHERE LOWER(username) = ?", (username,)).fetchone():
        conn.close()
        flash("Username already exists.", "error")
        return redirect(url_for("admin_volunteers"))

    conn.execute(
        """
        INSERT INTO users (name, email, phone, department, section, username, password_hash, is_active)
        VALUES (?, ?, ?, ?, ?, ?, ?, 1)
        """,
        (name, email, phone, department, section, username, generate_password_hash(password)),
    )
    conn.commit()
    conn.close()
    flash(f"Volunteer '{name}' (@{username}) added to {section}.", "success")
    return redirect(url_for("admin_volunteers"))


@app.route("/admin/volunteers/bulk-add", methods=["POST"])
@admin_required
def admin_bulk_add_volunteers():
    names = request.form.getlist("name[]")
    usernames = request.form.getlist("username[]")
    passwords = request.form.getlist("password[]")
    phones = request.form.getlist("phone[]")
    departments = request.form.getlist("department[]")
    sections = request.form.getlist("section[]")
    default_section = normalize_section(request.form.get("default_section"))
    emails = request.form.getlist("email[]")

    conn = get_db()
    added = 0
    skipped = 0

    for idx in range(len(names)):
        name = (names[idx] or "").strip()
        username = (usernames[idx] if idx < len(usernames) else "").strip().lower()
        password = passwords[idx] if idx < len(passwords) else ""
        phone = (phones[idx] if idx < len(phones) else "").strip()
        department = (departments[idx] if idx < len(departments) else "").strip()
        sec = normalize_section(sections[idx] if idx < len(sections) and sections[idx] else default_section)
        email = (emails[idx] if idx < len(emails) else "").strip().lower()

        if not name and not username and not password:
            continue

        if not name or not username or len(password) < 4:
            skipped += 1
            continue

        if not email:
            email = f"{username}@volunteer.local"

        if conn.execute("SELECT id FROM users WHERE LOWER(username) = ? OR LOWER(email) = ?", (username, email)).fetchone():
            skipped += 1
            continue

        conn.execute(
            """
            INSERT INTO users (name, email, phone, department, section, username, password_hash, is_active)
            VALUES (?, ?, ?, ?, ?, ?, ?, 1)
            """,
            (name, email, phone, department, sec, username, generate_password_hash(password)),
        )
        added += 1

    conn.commit()
    conn.close()

    if added == 0:
        flash("No volunteers added. Ensure Name, unique Username, and Password (min 4 chars) are filled.", "error")
    else:
        msg = f"Bulk added {added} volunteer(s)!"
        if skipped:
            msg += f" ({skipped} skipped due to missing/duplicate details.)"
        flash(msg, "success")
    return redirect(url_for("admin_volunteers"))


@app.route("/admin/volunteers/sample-excel")
@admin_required
def admin_volunteers_sample_excel():
    headers = ["Full Name", "Username", "Password", "Section", "Batch or Place", "Phone", "Email"]
    sample = [
        ["Arjun Menon", "arjun_24", "pass123", "Students", "2024-27", "9847011223", "arjun@gmail.com"],
        ["Muhammed Ali", "madad_ali", "pass123", "Madad", "2023-26", "9847022334", ""],
        ["K. Rahim", "supp_rahim", "pass123", "Supporters", "Town Junction", "9847033445", ""],
    ]
    return build_sample_excel(headers, sample, "volunteers_sample.xlsx")


@app.route("/admin/volunteers/import-excel", methods=["POST"])
@admin_required
def admin_volunteers_import_excel():
    file = request.files.get("excel_file")
    if not file or not file.filename:
        flash("Please choose an .xlsx or .csv file to upload.", "error")
        return redirect(url_for("admin_volunteers"))
    try:
        rows = read_spreadsheet_rows(file)
    except ValueError as exc:
        flash(str(exc), "error")
        return redirect(url_for("admin_volunteers"))

    conn = get_db()
    added = 0
    skipped = 0
    for r in rows:
        name = r.get("full name") or r.get("name") or ""
        username = (r.get("username") or "").lower()
        password = r.get("password") or ""
        if not name or not username or len(password) < 4:
            skipped += 1
            continue
        sec = normalize_section(r.get("section") or "Students")
        dept = r.get("batch or place") or r.get("batch") or r.get("place") or ""
        phone = r.get("phone") or ""
        email = (r.get("email") or "").lower() or f"{username}@volunteer.local"
        if conn.execute("SELECT id FROM users WHERE LOWER(username) = ? OR LOWER(email) = ?", (username, email)).fetchone():
            skipped += 1
            continue
        conn.execute(
            """
            INSERT INTO users (name, email, phone, department, section, username, password_hash, is_active)
            VALUES (?, ?, ?, ?, ?, ?, ?, 1)
            """,
            (name, email, phone, dept, sec, username, generate_password_hash(password)),
        )
        added += 1
    conn.commit()
    conn.close()
    msg = f"Imported {added} volunteer(s) from Excel/CSV!"
    if skipped:
        msg += f" ({skipped} skipped due to missing/duplicate details.)"
    flash(msg, "success" if added else "warning")
    return redirect(url_for("admin_volunteers"))


@app.route("/admin/volunteers/<int:user_id>/handover-cash", methods=["POST"])
@admin_required
def admin_handover_volunteer_cash(user_id):
    action = request.form.get("action", "handover")
    conn = get_db()
    user = conn.execute("SELECT name FROM users WHERE id = ?", (user_id,)).fetchone()
    if user:
        if action == "undo":
            conn.execute(
                "UPDATE orders SET cash_handover_status = 'Pending' WHERE volunteer_id = ? AND payment_status = 'Paid' AND payment_method = 'Cash'",
                (user_id,),
            )
            flash(f"Cash handover reset to Pending for {user['name']}.", "warning")
        else:
            conn.execute(
                "UPDATE orders SET cash_handover_status = 'Handed Over' WHERE volunteer_id = ? AND payment_status = 'Paid' AND payment_method = 'Cash'",
                (user_id,),
            )
            flash(f"Marked all collected cash from {user['name']} as Handed Over!", "success")
        conn.commit()
    conn.close()
    return redirect(url_for("admin_volunteers"))


@app.route("/admin/volunteers/<int:user_id>/packets-given", methods=["POST"])
@admin_required
def admin_volunteer_packets_given(user_id):
    action = (request.form.get("action") or "set").strip()
    section_filter = (request.form.get("section") or "").strip()
    q = (request.form.get("q") or "").strip()

    conn = get_db()
    user = conn.execute("SELECT id, name FROM users WHERE id = ?", (user_id,)).fetchone()
    if user:
        if action == "mark_all":
            row = conn.execute(
                "SELECT COALESCE(SUM(quantity), 0) AS total_packets FROM orders WHERE volunteer_id = ?",
                (user_id,),
            ).fetchone()
            qty = int(row["total_packets"] or 0)
            conn.execute("UPDATE users SET packets_given = ? WHERE id = ?", (qty, user_id))
            flash(f"Marked {qty} packet(s) as given to {user['name']}.", "success")
        elif action == "undo":
            conn.execute("UPDATE users SET packets_given = 0 WHERE id = ?", (user_id,))
            flash(f"Reset packets given for {user['name']}.", "info")
        else:
            try:
                qty = max(0, int(request.form.get("packets_given", 0)))
            except ValueError:
                qty = 0
            conn.execute("UPDATE users SET packets_given = ? WHERE id = ?", (qty, user_id))
            flash(f"Updated packets given to {user['name']}: {qty} pkt(s).", "success")
        conn.commit()
    conn.close()
    return redirect(url_for("admin_volunteers", section=section_filter, q=q))


@app.route("/admin/volunteers/<int:user_id>/edit", methods=["POST"])
@admin_required
def admin_edit_volunteer(user_id):
    name = (request.form.get("name") or "").strip()
    username = (request.form.get("username") or "").strip().lower()
    new_password = request.form.get("password") or ""
    phone = (request.form.get("phone") or "").strip()
    department = (request.form.get("department") or "").strip()
    section = normalize_section(request.form.get("section"))
    section_filter = (request.form.get("section_filter") or "").strip()
    q = (request.form.get("q") or "").strip()

    if not name or not username:
        flash("Volunteer Name and Username are required.", "error")
        return redirect(url_for("admin_volunteers", section=section_filter, q=q))

    conn = get_db()
    existing_user = conn.execute("SELECT * FROM users WHERE id = ?", (user_id,)).fetchone()
    if not existing_user:
        conn.close()
        flash("Volunteer not found.", "error")
        return redirect(url_for("admin_volunteers", section=section_filter, q=q))

    conflict = conn.execute(
        "SELECT id FROM users WHERE LOWER(username) = ? AND id != ?",
        (username, user_id),
    ).fetchone()
    if conflict:
        conn.close()
        flash(f"Username '@{username}' is already taken by another volunteer.", "error")
        return redirect(url_for("admin_volunteers", section=section_filter, q=q))

    if new_password.strip():
        pw_hash = generate_password_hash(new_password)
        conn.execute(
            """
            UPDATE users
            SET name = ?, username = ?, password_hash = ?, phone = ?, department = ?, section = ?
            WHERE id = ?
            """,
            (name, username, pw_hash, phone, department, section, user_id),
        )
    else:
        conn.execute(
            """
            UPDATE users
            SET name = ?, username = ?, phone = ?, department = ?, section = ?
            WHERE id = ?
            """,
            (name, username, phone, department, section, user_id),
        )
    conn.commit()
    conn.close()
    flash(f"Updated volunteer '{name}' (@{username})" + (" and password." if new_password.strip() else "."), "success")
    return redirect(url_for("admin_volunteers", section=section_filter, q=q))


@app.route("/admin/volunteers/<int:user_id>/toggle-status", methods=["POST"])
@admin_required
def admin_toggle_volunteer(user_id):
    conn = get_db()
    user = conn.execute("SELECT * FROM users WHERE id = ?", (user_id,)).fetchone()
    if user:
        new_state = 0 if user["is_active"] else 1
        conn.execute("UPDATE users SET is_active = ? WHERE id = ?", (new_state, user_id))
        conn.commit()
        flash(
            f"Volunteer {user['name']} {'activated' if new_state else 'blocked'}.",
            "success" if new_state else "warning",
        )
    conn.close()
    return redirect(url_for("admin_volunteers"))


@app.route("/admin/volunteers/<int:user_id>/delete", methods=["POST"])
@admin_required
def admin_delete_volunteer(user_id):
    conn = get_db()
    conn.execute("DELETE FROM users WHERE id = ?", (user_id,))
    conn.commit()
    conn.close()
    flash("Volunteer removed (their existing orders are preserved as Direct / Admin).", "info")
    return redirect(url_for("admin_volunteers"))


# ---------------------------------------------------------------------------
# 3g. Admin Challenge Settings
# ---------------------------------------------------------------------------
@app.route("/admin/settings", methods=["GET", "POST"])
@admin_required
def admin_settings():
    conn = get_db()
    if request.method == "POST":
        event_name = (request.form.get("event_name") or "").strip()
        try:
            target_orders = int(request.form.get("target_orders", 0))
            packet_price = float(request.form.get("packet_price", 0))
        except ValueError:
            target_orders, packet_price = 0, 0

        show_detailed_expenses = 1 if request.form.get("show_detailed_expenses") else 0
        show_donor_names = 1 if request.form.get("show_donor_names") else 0
        upi_id = (request.form.get("upi_id") or "").strip()
        upi_name = (request.form.get("upi_name") or "College Biriyani Challenge").strip()

        if not event_name or target_orders <= 0 or packet_price <= 0:
            flash("Event Name, Target Orders (> 0), and Packet Price (> 0) are required.", "error")
            conn.close()
            return redirect(url_for("admin_settings"))

        conn.execute(
            """
            UPDATE settings
            SET event_name = ?, target_orders = ?, packet_price = ?,
                show_detailed_expenses = ?, show_donor_names = ?,
                upi_id = ?, upi_name = ?,
                updated_at = CURRENT_TIMESTAMP
            WHERE id = 1
            """,
            (event_name, target_orders, packet_price, show_detailed_expenses, show_donor_names, upi_id, upi_name),
        )
        conn.commit()
        conn.close()
        flash("Challenge settings updated successfully.", "success")
        return redirect(url_for("admin_settings"))

    settings = get_settings(conn)
    conn.close()
    return render_template("admin_settings.html", active_page="settings", settings=settings)


def _collect_health_info():
    import time
    import platform
    import flask
    import database as db_mod

    t0 = time.perf_counter()
    db_ok = False
    db_error = ""
    db_size_mb = 0.0
    orders_count = 0
    users_count = 0
    pg = is_postgres()
    db_url = db_mod.get_database_url() if hasattr(db_mod, "get_database_url") else ""
    pooler_active = ("-pooler." in db_url) if pg else False

    try:
        conn = get_db()
        conn.execute("SELECT 1").fetchone()
        orders_count = int((conn.execute("SELECT COUNT(*) AS cnt FROM orders").fetchone()["cnt"]) or 0)
        users_count = int((conn.execute("SELECT COUNT(*) AS cnt FROM users").fetchone()["cnt"]) or 0)
        if pg:
            sz = conn.execute("SELECT pg_database_size(current_database()) AS sz").fetchone()
            db_size_mb = round((float(sz["sz"] or 0)) / (1024 * 1024), 2)
        else:
            if os.path.exists(db_mod.DB_PATH):
                db_size_mb = round(os.path.getsize(db_mod.DB_PATH) / (1024 * 1024), 3)
        conn.close()
        db_ok = True
    except Exception as exc:
        db_error = str(exc)

    latency_ms = round((time.perf_counter() - t0) * 1000, 1)
    return {
        "web_ok": True,
        "db_ok": db_ok,
        "db_error": db_error,
        "db_engine": "Neon PostgreSQL" if pg else "SQLite",
        "pooler_active": pooler_active,
        "is_postgres": pg,
        "latency_ms": latency_ms,
        "db_size_mb": db_size_mb,
        "db_limit_mb": 512.0 if pg else 0.0,
        "orders_count": orders_count,
        "users_count": users_count,
        "environment": "Vercel" if os.getenv("VERCEL") else "Local",
        "python_version": platform.python_version(),
        "flask_version": flask.__version__,
        "checked_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
    }


@app.route("/health")
def health_json():
    info = _collect_health_info()
    return jsonify(info), (200 if info["db_ok"] else 503)


@app.route("/admin/health")
@admin_required
def admin_health():
    info = _collect_health_info()
    return render_template("admin_health.html", active_page="health", health=info)


@app.route("/admin/settings/export-all-excel")
@admin_required
def admin_export_all_excel():
    """Export all challenge data (Orders, Volunteers, Expenses, Donations, Targets, Settings) in one low-CPU .xlsx."""
    conn = get_db()
    settings = get_settings(conn)
    orders = conn.execute(
        """
        SELECT o.id, o.order_code, o.customer_name, o.phone, o.quantity, o.total_amount,
               o.place, o.care_of, o.payment_status, o.payment_method, o.delivery_status,
               o.cash_handover_status, COALESCE(u.name, 'Direct / Admin') AS volunteer_name,
               COALESCE(u.section, 'Direct') AS volunteer_section, o.notes, o.created_at
        FROM orders o
        LEFT JOIN users u ON o.volunteer_id = u.id
        ORDER BY o.id DESC
        """
    ).fetchall()
    volunteers = conn.execute(
        """
        SELECT id, name, username, section, department, phone, email, packets_given, is_active, created_at
        FROM users
        ORDER BY id ASC
        """
    ).fetchall()
    expenses = conn.execute(
        "SELECT id, title, category, amount, expense_date, notes, created_at FROM expenses ORDER BY id DESC"
    ).fetchall()
    donations = conn.execute(
        """
        SELECT id, donation_type, item_name, quantity, unit, donor_name, donor_phone,
               donor_address, donor_section, status, payment_status, payment_method, notes, created_at
        FROM donations
        ORDER BY id DESC
        """
    ).fetchall()
    targets = conn.execute(
        "SELECT id, name, default_unit, expected_qty, show_on_home FROM donation_items ORDER BY id ASC"
    ).fetchall()
    conn.close()

    sheets = [
        (
            "Orders",
            ["ID", "Order Code", "Customer Name", "Phone", "Packets", "Total (INR)", "Place", "C/O", "Payment Status", "Method", "Delivery", "Cash Handover", "Volunteer", "Section", "Notes", "Created At"],
            [
                [
                    o["id"], o["order_code"] or "", o["customer_name"], o["phone"],
                    o["quantity"], float(o["total_amount"]), o["place"], o["care_of"] or "",
                    o["payment_status"], o["payment_method"], o["delivery_status"],
                    o["cash_handover_status"], o["volunteer_name"], o["volunteer_section"],
                    o["notes"] or "", str(o["created_at"]),
                ]
                for o in orders
            ],
        ),
        (
            "Volunteers",
            ["ID", "Name", "Username", "Section", "Batch or Place", "Phone", "Email", "Packets Given", "Status", "Created At"],
            [
                [
                    v["id"], v["name"], v["username"] or "", v["section"] or "Students",
                    v["department"] or "", v["phone"] or "", v["email"], v["packets_given"] or 0,
                    "Active" if v["is_active"] else "Blocked", str(v["created_at"]),
                ]
                for v in volunteers
            ],
        ),
        (
            "Expenses",
            ["ID", "Title", "Category", "Amount (INR)", "Date", "Notes", "Created At"],
            [
                [e["id"], e["title"], e["category"], float(e["amount"]), e["expense_date"], e["notes"] or "", str(e["created_at"])]
                for e in expenses
            ],
        ),
        (
            "Donations",
            ["ID", "Type", "Item", "Quantity", "Unit", "Donor Name", "Phone", "Address", "Section", "Approval Status", "Payment Status", "Method", "Notes", "Created At"],
            [
                [
                    d["id"], d["donation_type"], d["item_name"], float(d["quantity"]), d["unit"],
                    d["donor_name"], d["donor_phone"] or "", d["donor_address"] or "",
                    d["donor_section"] or "Public", d["status"], d["payment_status"] or "Unpaid",
                    d["payment_method"] or "Cash", d["notes"] or "", str(d["created_at"]),
                ]
                for d in donations
            ],
        ),
        (
            "Ingredient Targets",
            ["ID", "Item Name", "Unit", "Expected Qty", "Show on Home"],
            [
                [t["id"], t["name"], t["default_unit"], float(t["expected_qty"] or 0), "Yes" if t["show_on_home"] else "No"]
                for t in targets
            ],
        ),
        (
            "Settings",
            ["Event Name", "Target Orders", "Packet Price", "UPI ID", "UPI Name", "Show Detailed Expenses", "Show Donor Names"],
            [
                [
                    settings["event_name"], settings["target_orders"], float(settings["packet_price"]),
                    settings["upi_id"] or "", settings["upi_name"] or "",
                    "Yes" if settings["show_detailed_expenses"] else "No",
                    "Yes" if settings["show_donor_names"] else "No",
                ]
            ],
        ),
    ]

    filename = f"biriyani_full_backup_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
    return build_multi_sheet_excel_fast(sheets, filename)


# ---------------------------------------------------------------------------
# 4. WhatsApp Bot API Endpoint
# ---------------------------------------------------------------------------
@app.route("/api/last-order-number", methods=["GET"])
def api_last_order_number():
    """Return the highest numeric BIR-<N> order number on the main site."""
    conn = get_db()
    if is_postgres():
        row = conn.execute(
            """
            SELECT COALESCE(MAX(CAST(SUBSTRING(order_code FROM 5) AS INTEGER)), 0) AS mx
            FROM orders
            WHERE order_code ~ '^BIR-[0-9]+$'
            """
        ).fetchone()
        last_num = int(row["mx"] or 0) if row else 0
    else:
        rows = conn.execute("SELECT order_code FROM orders WHERE order_code IS NOT NULL ORDER BY id DESC LIMIT 50").fetchall()
        last_num = 0
        for r in rows:
            raw = (r["order_code"] or "").strip().upper()
            if raw.startswith("BIR-") and raw[4:].isdigit():
                last_num = max(last_num, int(raw[4:]))
    conn.close()
    return jsonify({"last_number": last_num}), 200


@app.route("/api/coordinators", methods=["GET"])
def api_list_coordinators():
    """Return active Order Coordinators for the Order Collector admin dropdown."""
    api_key = request.headers.get("X-API-KEY", "")
    expected_key = os.getenv("SYNC_API_KEY") or os.getenv("WHATSAPP_API_KEY", WHATSAPP_API_KEY)
    if not expected_key or not secrets.compare_digest(api_key, expected_key):
        return jsonify({"error": "Unauthorized"}), 401

    conn = get_db()
    rows = conn.execute(
        "SELECT id, name, COALESCE(username, '') AS username, COALESCE(phone, '') AS phone, section FROM users WHERE is_active = 1 ORDER BY name ASC"
    ).fetchall()
    conn.close()
    coordinators = [
        {
            "id": r["id"],
            "name": r["name"],
            "username": r["username"],
            "phone": r["phone"],
            "section": r["section"],
        }
        for r in rows
    ]
    return jsonify({"coordinators": coordinators}), 200


@app.route("/api/whatsapp-order", methods=["POST"])
def receive_whatsapp_order():
    api_key = request.headers.get("X-API-KEY", "")
    expected_key = os.getenv("WHATSAPP_API_KEY", WHATSAPP_API_KEY)
    if not expected_key or not secrets.compare_digest(api_key, expected_key):
        return jsonify({"error": "Unauthorized"}), 401

    data = request.get_json(silent=True) or {}
    customer_name = str(data.get("name") or "").strip()
    whatsapp_no = str(data.get("whatsapp_no") or "").strip()
    phone = str(data.get("contact") or whatsapp_no).strip()
    place = str(data.get("address") or "").strip()

    try:
        quantity = int(str(data.get("order_count") or "0").strip())
    except ValueError:
        quantity = 0

    if not customer_name or not phone or not place or quantity <= 0:
        return jsonify({"error": "Valid name, contact, address, and order_count (> 0) are required."}), 400

    notes = f"WhatsApp Bot Order (WA: {whatsapp_no})" if whatsapp_no else "WhatsApp Bot Order"

    conn = get_db()
    settings = get_settings(conn)
    total_amount = quantity * float(settings["packet_price"])
    order_code = generate_unique_order_code(conn)

    conn.execute(
        """
        INSERT INTO orders (order_code, volunteer_id, customer_name, phone, quantity, total_amount, place, payment_status, payment_method, delivery_status, notes)
        VALUES (?, NULL, ?, ?, ?, ?, ?, 'Pending', 'Cash', 'Pending', ?)
        """,
        (order_code, customer_name, phone, quantity, total_amount, place, notes),
    )
    conn.commit()
    conn.close()

    return jsonify({
        "status": "success",
        "message": "Order added!",
        "order_code": order_code,
        "order_no": f"# {order_code.replace('BIR-', '')}",
        "total_amount": total_amount,
    }), 200


@app.route("/api/sync-orders", methods=["POST"])
def api_sync_orders():
    """Idempotent, low-CPU batch endpoint to receive unsynced orders from collector web."""
    api_key = request.headers.get("X-API-KEY", "")
    expected_key = os.getenv("SYNC_API_KEY") or os.getenv("WHATSAPP_API_KEY", WHATSAPP_API_KEY)
    if not expected_key or not secrets.compare_digest(api_key, expected_key):
        return jsonify({"error": "Unauthorized"}), 401

    payload = request.get_json(silent=True) or {}
    incoming = payload.get("orders") or []
    if not isinstance(incoming, list):
        return jsonify({"error": "orders must be a list"}), 400
    if len(incoming) > 200:
        return jsonify({"error": "Max 200 orders per batch"}), 400
    if not incoming:
        return jsonify({"status": "success", "inserted": 0, "skipped": 0, "confirmed_codes": []}), 200

    conn = get_db()
    try:
        packet_price = float(get_settings(conn)["packet_price"])
        vol_rows = conn.execute("SELECT id, name, username FROM users").fetchall()
        vol_by_username = {(v["username"] or "").strip().lower(): v["id"] for v in vol_rows if v["username"]}
        vol_by_name = {(v["name"] or "").strip().lower(): v["id"] for v in vol_rows if v["name"]}

        rows_to_insert = []
        candidate_codes = []
        for item in incoming:
            if not isinstance(item, dict):
                continue
            order_code = str(item.get("order_code") or "").strip().upper()
            customer_name = str(item.get("customer_name") or "").strip()
            phone = str(item.get("phone") or "").strip()
            place = str(item.get("place") or "").strip()
            try:
                qty = int(item.get("quantity") or 0)
            except (TypeError, ValueError):
                qty = 0
            if not order_code or not customer_name or not phone or not place or qty <= 0:
                continue

            try:
                total_amount = float(item.get("total_amount")) if item.get("total_amount") is not None else qty * packet_price
            except (TypeError, ValueError):
                total_amount = qty * packet_price

            p_status = str(item.get("payment_status") or "Pending").strip().title()
            p_status = p_status if p_status in ("Paid", "Pending") else "Pending"
            p_method = str(item.get("payment_method") or "Cash").strip()
            p_method = "UPI" if p_method.upper() == "UPI" else "Cash"
            d_status = str(item.get("delivery_status") or "Pending").strip().title()
            d_status = d_status if d_status in ("Delivered", "Pending") else "Pending"
            care_of = str(item.get("care_of") or "").strip()
            care_of_phone = str(item.get("care_of_phone") or "").strip()
            notes = str(item.get("notes") or "").strip()

            vol_uname = str(item.get("volunteer_username") or "").strip().lower()
            vol_name = str(item.get("volunteer_name") or "").strip().lower()
            vol_id = vol_by_username.get(vol_uname) or vol_by_name.get(vol_name) or None

            candidate_codes.append(order_code)
            rows_to_insert.append((
                order_code, vol_id, customer_name, phone, qty, total_amount,
                place, care_of, care_of_phone, p_status, p_method, d_status, notes,
            ))

        if not rows_to_insert:
            return jsonify({"status": "success", "inserted": 0, "skipped": 0, "confirmed_codes": []}), 200

        placeholders = ",".join(["?"] * len(candidate_codes))
        existing_before = {
            r["order_code"]
            for r in conn.execute(
                f"SELECT order_code FROM orders WHERE order_code IN ({placeholders})",
                candidate_codes,
            ).fetchall()
        }

        seen_in_batch = set()
        new_rows = []
        for r in rows_to_insert:
            code = r[0]
            if code in existing_before or code in seen_in_batch:
                continue
            seen_in_batch.add(code)
            new_rows.append(r)

        if new_rows:
            if is_postgres():
                import psycopg2.extras
                cur = conn._conn.cursor()
                psycopg2.extras.execute_values(
                    cur,
                    """
                    INSERT INTO orders (order_code, volunteer_id, customer_name, phone, quantity, total_amount, place, care_of, care_of_phone, payment_status, payment_method, delivery_status, notes)
                    VALUES %s
                    """,
                    new_rows,
                    page_size=200,
                )
            else:
                conn.executemany(
                    """
                    INSERT OR IGNORE INTO orders (order_code, volunteer_id, customer_name, phone, quantity, total_amount, place, care_of, care_of_phone, payment_status, payment_method, delivery_status, notes)
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                    """,
                    new_rows,
                )

        conn.commit()

        confirmed_rows = conn.execute(
            f"SELECT order_code FROM orders WHERE order_code IN ({placeholders})",
            candidate_codes,
        ).fetchall()
        confirmed_codes = [r["order_code"] for r in confirmed_rows]
        inserted_count = len([c for c in confirmed_codes if c not in existing_before])
        skipped_count = len(confirmed_codes) - inserted_count

        return jsonify({
            "status": "success",
            "inserted": inserted_count,
            "skipped": skipped_count,
            "confirmed_codes": confirmed_codes,
        }), 200
    except Exception as exc:
        conn.rollback()
        return jsonify({"error": f"Sync failed: {exc}"}), 500
    finally:
        conn.close()


if __name__ == "__main__":
    port = int(os.getenv("PORT", "5050"))
    app.run(debug=True, use_reloader=False, host="127.0.0.1", port=port)
