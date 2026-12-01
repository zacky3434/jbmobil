import io
import os
import json
import time
import uuid
import secrets
import requests
import jwt
from jwt import PyJWKClient
from functools import wraps
from datetime import datetime, timedelta
from dotenv import load_dotenv
from authlib.integrations.flask_client import OAuth
from flask import (
    Flask, render_template, request, jsonify,
    session, redirect, url_for, send_file
)
from werkzeug.security import generate_password_hash, check_password_hash
from werkzeug.utils import secure_filename
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from db import get_db_connection, init_db

load_dotenv(override=True)

app = Flask(__name__)
app.secret_key = os.getenv("SECRET_KEY", "aerodrive-360-super-secret-session-key")

init_db()

# ---------------- FOLDER ASET LOKAL (.GLB & FOTO) ----------------
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
MODELS_DIR = os.path.join(BASE_DIR, "static", "models")
UPLOADS_DIR = os.path.join(BASE_DIR, "static", "uploads")
os.makedirs(MODELS_DIR, exist_ok=True)
os.makedirs(UPLOADS_DIR, exist_ok=True)


def list_local_3d_models():
    """Memindai semua file .glb/.gltf yang ada di folder static/models/."""
    if not os.path.isdir(MODELS_DIR):
        return []
    return sorted(
        f"/static/models/{fname}"
        for fname in os.listdir(MODELS_DIR)
        if fname.lower().endswith((".glb", ".gltf"))
    )


def _save_uploaded_asset(file_storage, target_dir, url_prefix, allowed_exts):
    if not file_storage or not file_storage.filename:
        return ""
    filename = secure_filename(file_storage.filename)
    ext = os.path.splitext(filename)[1].lower()
    if ext not in allowed_exts:
        raise ValueError(f"Format file {ext} tidak didukung. Gunakan: {', '.join(allowed_exts)}")
    unique_name = f"{uuid.uuid4().hex[:8]}_{filename}"
    file_storage.save(os.path.join(target_dir, unique_name))
    return f"{url_prefix}/{unique_name}"


# ---------------- OAUTH 2.0 SETUP ----------------
oauth = OAuth(app)

oauth.register(
    name="google",
    client_id=os.getenv("GOOGLE_CLIENT_ID"),
    client_secret=os.getenv("GOOGLE_CLIENT_SECRET"),
    server_metadata_url="https://accounts.google.com/.well-known/openid-configuration",
    client_kwargs={"scope": "openid email profile"}
)

oauth.register(
    name="facebook",
    client_id=os.getenv("FACEBOOK_CLIENT_ID"),
    client_secret=os.getenv("FACEBOOK_CLIENT_SECRET"),
    access_token_url="https://graph.facebook.com/v19.0/oauth/access_token",
    authorize_url="https://www.facebook.com/v19.0/dialog/oauth",
    api_base_url="https://graph.facebook.com/v19.0/",
    client_kwargs={"scope": "email public_profile"}
)


def _is_valid_env(key):
    val = (os.getenv(key) or "").strip()
    return bool(val) and not val.lower().startswith("isi_") and not val.startswith("****")


def generate_apple_client_secret():
    key_path = os.getenv("APPLE_PRIVATE_KEY_PATH", "")
    team_id = os.getenv("APPLE_TEAM_ID", "")
    key_id = os.getenv("APPLE_KEY_ID", "")
    client_id = os.getenv("APPLE_CLIENT_ID", "")

    if not all([key_path, team_id, key_id, client_id]) or not os.path.exists(key_path):
        return None

    with open(key_path, "r", encoding="utf-8") as f:
        private_key = f.read()

    now = int(time.time())
    payload = {
        "iss": team_id,
        "iat": now,
        "exp": now + 86400 * 30,
        "aud": "https://appleid.apple.com",
        "sub": client_id,
    }
    return jwt.encode(payload, private_key, algorithm="ES256", headers={"kid": key_id, "alg": "ES256"})


def upsert_oauth_user(provider, provider_uid, email, full_name, avatar_url=""):
    conn = get_db_connection()
    user = conn.execute(
        "SELECT * FROM users WHERE (auth_provider = ? AND provider_user_id = ?) OR LOWER(email) = ?",
        (provider, str(provider_uid), email.lower())
    ).fetchone()

    if user:
        uid = user["id"]
        role = user["role"]
        conn.execute(
            "UPDATE users SET auth_provider = ?, provider_user_id = ?, avatar_url = ? WHERE id = ?",
            (provider, str(provider_uid), avatar_url or user["avatar_url"], uid)
        )
    else:
        cursor = conn.cursor()
        random_pw = generate_password_hash(secrets.token_hex(24))
        cursor.execute("""
            INSERT INTO users (
                full_name, email, password_hash, role,
                auth_provider, provider_user_id, avatar_url, kyc_status
            ) VALUES (?, ?, ?, 'customer', ?, ?, ?, 'unverified')
        """, (full_name, email.lower(), random_pw, provider, str(provider_uid), avatar_url))
        uid = cursor.lastrowid
        role = "customer"

    conn.commit()
    conn.close()

    session["user_id"] = uid
    session["role"] = role


# ---------------- CATALOG, TRADE-IN & PROMO VOUCHERS ----------------
RENTAL_ADDONS = {
    "chauffeur": {"label": "Pro Chauffeur", "rate_per_day": 550000},
    "insurance": {"label": "All-Risk Zero Deductible", "rate_per_day": 350000},
    "airport": {"label": "VIP Airport Delivery", "rate_per_day": 250000}
}

TRADE_IN_SEGMENTS = {
    "city": {"label": "City Car / Hatchback", "base_new": 260000000},
    "mpv": {"label": "MPV / Family SUV", "base_new": 420000000},
    "sedan": {"label": "Executive Sedan / Crossover", "base_new": 780000000},
    "luxury": {"label": "Luxury / EV / Sports Car", "base_new": 1650000000}
}

PROMO_VOUCHERS = {
    "RENTWEEKEND": {
        "code": "RENTWEEKEND",
        "title": "Diskon Rental 10%",
        "desc": "Potongan 10% (maks. Rp 1.000.000) untuk semua unit Rental Harian.",
        "listing_type": "rent",
        "discount_type": "percent",
        "value": 10,
        "max_discount": 1000000,
        "min_days": 1,
        "badge": "RENTAL"
    },
    "VIPDRIVE": {
        "code": "VIPDRIVE",
        "title": "Hemat Langsung Rp 500rb",
        "desc": "Potongan Rp 500.000 untuk sewa Rental Harian minimal 2 hari.",
        "listing_type": "rent",
        "discount_type": "fixed",
        "value": 500000,
        "max_discount": 500000,
        "min_days": 2,
        "badge": "VIP RENTAL"
    },
    "BUYPRO50": {
        "code": "BUYPRO50",
        "title": "Cashback Beli Rp 50 Juta",
        "desc": "Potongan OTR langsung Rp 50.000.000 khusus pembelian Showroom (Tunai / Kredit).",
        "listing_type": "buy",
        "discount_type": "fixed",
        "value": 50000000,
        "max_discount": 50000000,
        "min_days": 1,
        "badge": "SHOWROOM"
    }
}


def compute_voucher_discount(voucher_code, listing_type, base_amount, rental_days=1):
    code = (voucher_code or "").strip().upper()
    v = PROMO_VOUCHERS.get(code)
    if not v or v["listing_type"] != listing_type or rental_days < v["min_days"]:
        return 0, None

    if v["discount_type"] == "percent":
        disc = min(int(base_amount * (v["value"] / 100)), v["max_discount"])
    else:
        disc = min(v["value"], int(base_amount * 0.5))

    return max(0, disc), v


# ---------------- AUTH HELPERS ----------------
def get_current_user():
    uid = session.get("user_id")
    if not uid:
        return None
    conn = get_db_connection()
    user = conn.execute("""
        SELECT id, full_name, email, role, auth_provider, avatar_url,
               ktp_number, sim_number, kyc_status
        FROM users WHERE id = ?
    """, (uid,)).fetchone()
    conn.close()
    return dict(user) if user else None


@app.context_processor
def inject_user():
    return {"current_user": get_current_user()}


def login_required(f):
    @wraps(f)
    def decorated(*args, **kwargs):
        if not session.get("user_id"):
            if request.path.startswith("/api/"):
                return jsonify({"success": False, "message": "Silakan login terlebih dahulu.", "require_login": True}), 401
            return redirect(url_for("auth_page"))
        return f(*args, **kwargs)
    return decorated


def admin_required(f):
    @wraps(f)
    def decorated(*args, **kwargs):
        user = get_current_user()
        if not user or user["role"] != "admin":
            if request.path.startswith("/api/"):
                return jsonify({"success": False, "message": "Akses ditolak. Khusus Administrator."}), 403
            return redirect(url_for("showroom"))
        return f(*args, **kwargs)
    return decorated


# ---------------- PRICING & VALUATION ENGINES ----------------
def compute_rental_quote(conn, vehicle, start_str, end_str, selected_addons):
    start_dt = datetime.strptime(start_str, "%Y-%m-%d").date()
    end_dt = datetime.strptime(end_str, "%Y-%m-%d").date()

    if end_dt < start_dt:
        raise ValueError("Tanggal selesai tidak boleh lebih awal dari tanggal mulai.")

    total_days = (end_dt - start_dt).days + 1
    if total_days > 30:
        raise ValueError("Durasi sewa harian maksimal 30 hari per kontrak.")

    conflicts = conn.execute("""
        SELECT booking_code, start_date, end_date
        FROM transactions
        WHERE vehicle_id = ?
          AND transaction_type = 'rent'
          AND status = 'Confirmed'
          AND NOT (end_date < ? OR start_date > ?)
    """, (vehicle["id"], start_str, end_str)).fetchall()

    conflict_list = [dict(c) for c in conflicts]

    base_subtotal = 0
    weekend_days = 0
    weekend_surge = 0
    daily_rate = vehicle["price"]

    for offset in range(total_days):
        day = start_dt + timedelta(days=offset)
        base_subtotal += daily_rate
        if day.weekday() in (5, 6):
            weekend_days += 1
            weekend_surge += int(daily_rate * 0.15)

    discount_pct = 20 if total_days >= 7 else (10 if total_days >= 3 else 0)
    discount_amount = int((base_subtotal + weekend_surge) * (discount_pct / 100))

    addons_total = 0
    addon_labels = []
    for key in selected_addons:
        if key in RENTAL_ADDONS:
            info = RENTAL_ADDONS[key]
            addon_labels.append(info["label"])
            addons_total += info["rate_per_day"] if key == "airport" else (info["rate_per_day"] * total_days)

    grand_total = max(0, base_subtotal + weekend_surge - discount_amount + addons_total)

    return {
        "available": len(conflict_list) == 0,
        "conflicts": conflict_list,
        "total_days": total_days,
        "weekend_days": weekend_days,
        "base_subtotal": base_subtotal,
        "weekend_surge": weekend_surge,
        "discount_pct": discount_pct,
        "discount_amount": discount_amount,
        "addons_total": addons_total,
        "addon_labels": addon_labels,
        "grand_total": grand_total
    }


def compute_trade_in_valuation(segment, year, mileage_km, condition):
    seg = TRADE_IN_SEGMENTS.get(segment, TRADE_IN_SEGMENTS["mpv"])
    base_val = seg["base_new"]
    age = max(0, min(18, datetime.now().year - int(year)))
    age_factor = (0.86 if age >= 1 else 1.0) * (0.915 ** max(0, age - 1))

    expected_km = max(10000, age * 15000)
    excess_km = max(0, int(mileage_km) - expected_km)
    mileage_factor = max(0.75, 1.0 - (excess_km / 200000) * 0.25)

    cond_factor = {"mint": 1.04, "good": 0.96, "fair": 0.82}.get(condition, 0.96)
    estimated = int(round((base_val * age_factor * mileage_factor * cond_factor) / 1000000) * 1000000)
    return max(35000000, estimated)


# ---------------- PAGE ROUTES ----------------
@app.route("/")
def index():
    if session.get("user_id") and request.args.get("preview") != "welcome":
        return redirect(url_for("showroom"))
    return render_template("welcome_auth.html", initial_view="splash", active_tab="login")


@app.route("/showroom")
def showroom():
    conn = get_db_connection()
    vehicles = [dict(row) for row in conn.execute("SELECT * FROM vehicles ORDER BY id DESC").fetchall()]
    transactions = [
        dict(row) for row in conn.execute("""
            SELECT t.*, v.name AS vehicle_name, v.brand AS vehicle_brand, v.unit_code
            FROM transactions t
            JOIN vehicles v ON t.vehicle_id = v.id
            ORDER BY t.id DESC LIMIT 10
        """).fetchall()
    ]
    kpi_revenue = conn.execute("SELECT COALESCE(SUM(total_price), 0) FROM transactions").fetchone()[0]
    kpi_active_rentals = conn.execute(
        "SELECT COUNT(*) FROM transactions WHERE transaction_type = 'rent' AND status = 'Confirmed'"
    ).fetchone()[0]
    kpi_sold_units = conn.execute("SELECT COUNT(*) FROM transactions WHERE transaction_type = 'buy'").fetchone()[0]

    favorite_ids = []
    user_summary = {"active_rental": None, "next_test_drive": None, "latest_contract": None}

    if session.get("user_id"):
        uid = session["user_id"]
        favorite_ids = [
            r["vehicle_id"] for r in conn.execute(
                "SELECT vehicle_id FROM favorites WHERE user_id = ?", (uid,)
            ).fetchall()
        ]
        ar = conn.execute("""
            SELECT t.*, v.name AS vehicle_name, v.brand AS vehicle_brand, v.unit_code
            FROM transactions t JOIN vehicles v ON t.vehicle_id = v.id
            WHERE t.user_id = ? AND t.transaction_type = 'rent' AND t.status = 'Confirmed'
            ORDER BY t.start_date ASC LIMIT 1
        """, (uid,)).fetchone()
        lc = conn.execute("""
            SELECT t.*, v.name AS vehicle_name, v.brand AS vehicle_brand, v.unit_code
            FROM transactions t JOIN vehicles v ON t.vehicle_id = v.id
            WHERE t.user_id = ?
            ORDER BY t.id DESC LIMIT 1
        """, (uid,)).fetchone()
        ntd = conn.execute("""
            SELECT td.*, v.name AS vehicle_name, v.brand AS vehicle_brand
            FROM test_drives td JOIN vehicles v ON td.vehicle_id = v.id
            WHERE td.user_id = ? AND td.status = 'Scheduled'
            ORDER BY td.visit_date ASC LIMIT 1
        """, (uid,)).fetchone()

        user_summary = {
            "active_rental": dict(ar) if ar else None,
            "latest_contract": dict(lc) if lc else None,
            "next_test_drive": dict(ntd) if ntd else None
        }

    conn.close()

    return render_template(
        "index.html",
        vehicles=vehicles,
        transactions=transactions,
        favorite_ids=favorite_ids,
        vouchers=list(PROMO_VOUCHERS.values()),
        user_summary=user_summary,
        kpi={
            "revenue": kpi_revenue,
            "active_rentals": kpi_active_rentals,
            "sold_units": kpi_sold_units,
            "fleet_size": len(vehicles)
        }
    )


@app.route("/auth", methods=["GET"])
def auth_page():
    if session.get("user_id"):
        return redirect(url_for("garage_page"))
    return render_template("welcome_auth.html", initial_view="login", active_tab="login")


@app.route("/login", methods=["POST"])
def login_action():
    identifier = (request.form.get("username") or request.form.get("email") or "").strip().lower()
    password = request.form.get("password", "")

    conn = get_db_connection()
    user = conn.execute("""
        SELECT * FROM users
        WHERE LOWER(email) = ?
           OR LOWER(full_name) = ?
           OR LOWER(SUBSTR(email, 1, INSTR(email, '@') - 1)) = ?
    """, (identifier, identifier, identifier)).fetchone()
    conn.close()

    if not user or not check_password_hash(user["password_hash"], password):
        return render_template(
            "welcome_auth.html",
            initial_view="login",
            active_tab="login",
            error="Username/email atau password salah. Coba 'zacky' / 'user123' atau 'admin' / 'admin123'."
        )

    session["user_id"] = user["id"]
    session["role"] = user["role"]
    return redirect(url_for("admin_dashboard") if user["role"] == "admin" else url_for("showroom"))


@app.route("/register", methods=["POST"])
def register_action():
    full_name = request.form.get("full_name", "").strip()
    email = request.form.get("email", "").strip().lower()
    password = request.form.get("password", "")
    ktp_number = request.form.get("ktp_number", "").strip()
    sim_number = request.form.get("sim_number", "").strip()

    if not full_name or not email or len(password) < 4:
        return render_template(
            "welcome_auth.html",
            initial_view="login",
            active_tab="register",
            error="Lengkapi username, email, dan password minimal 4 karakter."
        )

    kyc_status = "pending" if (ktp_number and sim_number) else "unverified"

    conn = get_db_connection()
    try:
        cursor = conn.cursor()
        cursor.execute("""
            INSERT INTO users (full_name, email, password_hash, role, ktp_number, sim_number, kyc_status)
            VALUES (?, ?, ?, 'customer', ?, ?, ?)
        """, (full_name, email, generate_password_hash(password), ktp_number, sim_number, kyc_status))
        conn.commit()
        session["user_id"] = cursor.lastrowid
        session["role"] = "customer"
    except Exception:
        conn.close()
        return render_template(
            "welcome_auth.html",
            initial_view="login",
            active_tab="register",
            error="Email sudah terdaftar. Silakan login."
        )

    conn.close()
    return redirect(url_for("garage_page"))


# ---------------- OAUTH ROUTES ----------------
@app.route("/auth/social/<provider>")
def social_login(provider):
    p = provider.lower()
    if p not in ("google", "facebook", "apple"):
        return redirect(url_for("auth_page"))

    if p == "google" and _is_valid_env("GOOGLE_CLIENT_ID") and _is_valid_env("GOOGLE_CLIENT_SECRET"):
        return oauth.google.authorize_redirect(url_for("oauth_callback_google", _external=True))

    elif p == "facebook" and _is_valid_env("FACEBOOK_CLIENT_ID") and _is_valid_env("FACEBOOK_CLIENT_SECRET"):
        return oauth.facebook.authorize_redirect(url_for("oauth_callback_facebook", _external=True))

    elif p == "apple" and generate_apple_client_secret():
        state = secrets.token_urlsafe(16)
        session["apple_oauth_state"] = state
        redirect_uri = url_for("oauth_callback_apple", _external=True)
        return redirect(
            "https://appleid.apple.com/auth/authorize"
            f"?response_type=code&response_mode=form_post"
            f"&client_id={os.getenv('APPLE_CLIENT_ID')}"
            f"&redirect_uri={redirect_uri}&scope=name%20email&state={state}"
        )

    upsert_oauth_user(
        provider=p,
        provider_uid=f"sandbox_{p}_001",
        email=f"driver.{p}@aerodrive.id",
        full_name=f"{p.capitalize()} Driver"
    )
    return redirect(url_for("showroom"))


@app.route("/auth/callback/google")
def oauth_callback_google():
    try:
        token = oauth.google.authorize_access_token(leeway=300)
        user_info = token.get("userinfo") or oauth.google.parse_id_token(token, nonce=None, leeway=300)
        email = user_info.get("email")
        if not email:
            raise ValueError("Google tidak mengembalikan alamat email.")

        upsert_oauth_user(
            provider="google",
            provider_uid=user_info.get("sub"),
            email=email,
            full_name=user_info.get("name", email.split("@")[0]),
            avatar_url=user_info.get("picture", "")
        )
        return redirect(url_for("showroom"))
    except Exception as e:
        return render_template(
            "welcome_auth.html",
            initial_view="login",
            active_tab="login",
            error=f"Login Google gagal: {str(e)}"
        )


@app.route("/auth/callback/facebook")
def oauth_callback_facebook():
    try:
        oauth.facebook.authorize_access_token()
        resp = oauth.facebook.get("me?fields=id,name,email,picture.type(large)")
        profile = resp.json()

        fb_id = profile.get("id")
        email = profile.get("email") or f"fb_{fb_id}@facebook.aerodrive.id"
        full_name = profile.get("name", "Facebook User")
        avatar_url = profile.get("picture", {}).get("data", {}).get("url", "")

        upsert_oauth_user(
            provider="facebook",
            provider_uid=fb_id,
            email=email,
            full_name=full_name,
            avatar_url=avatar_url
        )
        return redirect(url_for("showroom"))
    except Exception as e:
        return render_template(
            "welcome_auth.html",
            initial_view="login",
            active_tab="login",
            error=f"Login Facebook gagal: {str(e)}"
        )


@app.route("/auth/callback/apple", methods=["GET", "POST"])
def oauth_callback_apple():
    try:
        code = request.form.get("code") or request.args.get("code")
        if not code:
            raise ValueError("Authorization code dari Apple tidak ditemukan.")

        client_secret = generate_apple_client_secret()
        token_resp = requests.post(
            "https://appleid.apple.com/auth/token",
            data={
                "client_id": os.getenv("APPLE_CLIENT_ID"),
                "client_secret": client_secret,
                "code": code,
                "grant_type": "authorization_code",
                "redirect_uri": url_for("oauth_callback_apple", _external=True),
            },
            timeout=10
        )
        token_data = token_resp.json()
        id_token = token_data.get("id_token")
        if not id_token:
            raise ValueError(token_data.get("error_description", "Gagal verifikasi token Apple."))

        jwks_client = PyJWKClient("https://appleid.apple.com/auth/keys")
        signing_key = jwks_client.get_signing_key_from_jwt(id_token)
        claims = jwt.decode(
            id_token,
            signing_key.key,
            algorithms=["RS256"],
            audience=os.getenv("APPLE_CLIENT_ID"),
            issuer="https://appleid.apple.com"
        )

        apple_sub = claims["sub"]
        email = claims.get("email") or f"apple_{apple_sub[:10]}@privaterelay.appleid.com"

        full_name = email.split("@")[0]
        raw_user = request.form.get("user")
        if raw_user:
            parsed = json.loads(raw_user)
            name_obj = parsed.get("name", {})
            combined = f"{name_obj.get('firstName', '')} {name_obj.get('lastName', '')}".strip()
            if combined:
                full_name = combined

        upsert_oauth_user(
            provider="apple",
            provider_uid=apple_sub,
            email=email,
            full_name=full_name
        )
        return redirect(url_for("showroom"))
    except Exception as e:
        return render_template(
            "welcome_auth.html",
            initial_view="login",
            active_tab="login",
            error=f"Login Apple gagal: {str(e)}"
        )


@app.route("/logout")
def logout():
    session.clear()
    return redirect(url_for("index"))


# ---------------- GARAGE, FAVORITES & TEST DRIVE ----------------
@app.route("/garage")
@login_required
def garage_page():
    user = get_current_user()
    conn = get_db_connection()
    my_transactions = [
        dict(r) for r in conn.execute("""
            SELECT t.*, v.name AS vehicle_name, v.brand AS vehicle_brand,
                   v.unit_code, v.image_url, v.horsepower, v.zero_to_hundred
            FROM transactions t
            JOIN vehicles v ON t.vehicle_id = v.id
            WHERE t.user_id = ?
            ORDER BY t.id DESC
        """, (user["id"],)).fetchall()
    ]
    my_test_drives = [
        dict(r) for r in conn.execute("""
            SELECT td.*, v.name AS vehicle_name, v.brand AS vehicle_brand, v.image_url
            FROM test_drives td
            JOIN vehicles v ON td.vehicle_id = v.id
            WHERE td.user_id = ?
            ORDER BY td.id DESC
        """, (user["id"],)).fetchall()
    ]
    conn.close()
    return render_template("garage.html", transactions=my_transactions, test_drives=my_test_drives)


@app.route("/api/favorites/toggle", methods=["POST"])
@login_required
def api_toggle_favorite():
    user = get_current_user()
    vehicle_id = (request.get_json() or {}).get("vehicle_id")
    if not vehicle_id:
        return jsonify({"success": False, "message": "Unit tidak valid."}), 400

    conn = get_db_connection()
    exists = conn.execute(
        "SELECT id FROM favorites WHERE user_id = ? AND vehicle_id = ?",
        (user["id"], vehicle_id)
    ).fetchone()

    if exists:
        conn.execute("DELETE FROM favorites WHERE id = ?", (exists["id"],))
        favorited = False
    else:
        conn.execute(
            "INSERT INTO favorites (user_id, vehicle_id) VALUES (?, ?)",
            (user["id"], vehicle_id)
        )
        favorited = True

    conn.commit()
    conn.close()
    return jsonify({"success": True, "favorited": favorited})


@app.route("/api/test-drive", methods=["POST"])
@login_required
def api_book_test_drive():
    user = get_current_user()
    data = request.get_json() or {}
    vehicle_id = data.get("vehicle_id")
    visit_date = (data.get("visit_date") or "").strip()
    time_slot = (data.get("time_slot") or "").strip()
    phone = (data.get("phone") or "").strip()
    location_type = (data.get("location_type") or "Showroom").strip()
    notes = (data.get("notes") or "").strip()

    if not all([vehicle_id, visit_date, time_slot, phone]):
        return jsonify({"success": False, "message": "Lengkapi tanggal, jam, dan nomor WhatsApp/HP."}), 400

    conn = get_db_connection()
    conn.execute("""
        INSERT INTO test_drives (
            user_id, vehicle_id, customer_name, phone,
            visit_date, time_slot, location_type, notes
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?)
    """, (user["id"], vehicle_id, user["full_name"], phone, visit_date, time_slot, location_type, notes))
    conn.commit()
    conn.close()
    return jsonify({"success": True, "message": f"Jadwal Test Drive ({visit_date} • {time_slot}) berhasil dikonfirmasi!"})


@app.route("/api/kyc/submit", methods=["POST"])
@login_required
def api_submit_kyc():
    user = get_current_user()
    data = request.get_json()
    ktp = data.get("ktp_number", "").strip()
    sim = data.get("sim_number", "").strip()

    if len(ktp) < 8 or len(sim) < 6:
        return jsonify({"success": False, "message": "Nomor KTP dan SIM A harus valid."}), 400

    conn = get_db_connection()
    conn.execute("""
        UPDATE users SET ktp_number = ?, sim_number = ?, kyc_status = 'pending'
        WHERE id = ?
    """, (ktp, sim, user["id"]))
    conn.commit()
    conn.close()
    return jsonify({"success": True, "message": "Dokumen KTP & SIM A berhasil diajukan. Menunggu persetujuan Admin."})


# ---------------- ADMIN DASHBOARD, FLEET CRUD & EXCEL EXPORT ----------------
@app.route("/admin")
@admin_required
def admin_dashboard():
    conn = get_db_connection()
    vehicles = [dict(r) for r in conn.execute("SELECT * FROM vehicles ORDER BY id DESC").fetchall()]
    transactions = [
        dict(r) for r in conn.execute("""
            SELECT t.*, v.name AS vehicle_name, v.brand AS vehicle_brand, v.unit_code
            FROM transactions t
            JOIN vehicles v ON t.vehicle_id = v.id
            ORDER BY t.id DESC
        """).fetchall()
    ]
    users = [
        dict(r) for r in conn.execute("""
            SELECT id, full_name, email, role, ktp_number, sim_number, kyc_status, created_at
            FROM users ORDER BY id DESC
        """).fetchall()
    ]

    monthly_rows = conn.execute("""
        SELECT strftime('%Y-%m', created_at) AS ym,
               SUM(CASE WHEN transaction_type = 'rent' THEN total_price ELSE 0 END) AS rent_rev,
               SUM(CASE WHEN transaction_type = 'buy' THEN total_price ELSE 0 END) AS buy_rev,
               COUNT(*) AS tx_count
        FROM transactions
        GROUP BY ym
        ORDER BY ym ASC
    """).fetchall()

    rent_count = conn.execute("SELECT COUNT(*) FROM transactions WHERE transaction_type = 'rent'").fetchone()[0]
    buy_count = conn.execute("SELECT COUNT(*) FROM transactions WHERE transaction_type = 'buy'").fetchone()[0]
    rent_revenue = conn.execute("SELECT COALESCE(SUM(total_price), 0) FROM transactions WHERE transaction_type = 'rent'").fetchone()[0]
    buy_revenue = conn.execute("SELECT COALESCE(SUM(total_price), 0) FROM transactions WHERE transaction_type = 'buy'").fetchone()[0]
    pending_kyc = conn.execute("SELECT COUNT(*) FROM users WHERE kyc_status = 'pending'").fetchone()[0]
    conn.close()

    chart_data = {
        "labels": [r["ym"] or "N/A" for r in monthly_rows],
        "rent_rev_m": [round((r["rent_rev"] or 0) / 1_000_000, 2) for r in monthly_rows],
        "buy_rev_m": [round((r["buy_rev"] or 0) / 1_000_000, 2) for r in monthly_rows],
        "rent_count": rent_count,
        "buy_count": buy_count
    }

    return render_template(
        "admin.html",
        vehicles=vehicles,
        local_models=list_local_3d_models(),
        transactions=transactions,
        users=users,
        chart_data=chart_data,
        summary={
            "total_revenue": rent_revenue + buy_revenue,
            "rent_revenue": rent_revenue,
            "buy_revenue": buy_revenue,
            "rent_count": rent_count,
            "buy_count": buy_count,
            "pending_kyc": pending_kyc
        }
    )


@app.route("/api/admin/vehicles", methods=["POST"])
@admin_required
def api_admin_create_vehicle():
    try:
        form = request.form
        name = (form.get("name") or "").strip()
        brand = (form.get("brand") or "").strip()
        if not name or not brand:
            return jsonify({"success": False, "message": "Merek dan nama model wajib diisi."}), 400

        listing_type = form.get("listing_type", "buy")
        if listing_type not in ("buy", "rent"):
            listing_type = "buy"

        uploaded_img = _save_uploaded_asset(
            request.files.get("image_file"), UPLOADS_DIR, "/static/uploads", (".png", ".jpg", ".jpeg", ".webp")
        )
        image_url = uploaded_img or (form.get("image_url") or "").strip() or (
            "https://images.unsplash.com/photo-1503376780353-7e6692767b70?auto=format&fit=crop&w=1000&q=80"
        )

        uploaded_model = _save_uploaded_asset(
            request.files.get("model_file"), MODELS_DIR, "/static/models", (".glb", ".gltf")
        )
        model_url = uploaded_model or (form.get("model_url") or "").strip()

        conn = get_db_connection()
        cursor = conn.cursor()
        count_now = cursor.execute("SELECT COUNT(*) FROM vehicles").fetchone()[0] + 1
        prefix = "UNIT-RN" if listing_type == "rent" else "SHOWROOM-BY"
        unit_code = (form.get("unit_code") or "").strip() or f"{prefix}{count_now:02d}"

        cursor.execute("""
            INSERT INTO vehicles (
                name, brand, year, listing_type, price, tags,
                stock_color_name, stock_color_hex, stock_interior,
                unit_code, image_url, model_url, horsepower, zero_to_hundred,
                range_km, drivetrain, featured, status
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 1, ?)
        """, (
            name,
            brand,
            int(form.get("year") or 2026),
            listing_type,
            int(form.get("price") or 0),
            (form.get("tags") or "EV,Automatic,Sunroof").strip(),
            (form.get("stock_color_name") or "Cyber Purple Metallic").strip(),
            (form.get("stock_color_hex") or "#7C3AED").strip(),
            (form.get("stock_interior") or "Carbon Alcantara").strip(),
            unit_code,
            image_url,
            model_url,
            int(form.get("horsepower") or 480),
            float(form.get("zero_to_hundred") or 3.6),
            int(form.get("range_km") or 540),
            (form.get("drivetrain") or "AWD Dual-Motor").strip(),
            (form.get("status") or "Available").strip()
        ))
        conn.commit()
        conn.close()
        return jsonify({"success": True, "message": f"Unit {brand} {name} berhasil ditambahkan ke armada!"})
    except ValueError as err:
        return jsonify({"success": False, "message": str(err)}), 400
    except Exception as err:
        return jsonify({"success": False, "message": f"Gagal menambah unit: {err}"}), 500


@app.route("/api/admin/vehicles/<int:vehicle_id>/update", methods=["POST"])
@admin_required
def api_admin_update_vehicle(vehicle_id):
    conn = get_db_connection()
    existing = conn.execute("SELECT * FROM vehicles WHERE id = ?", (vehicle_id,)).fetchone()
    if not existing:
        conn.close()
        return jsonify({"success": False, "message": "Unit tidak ditemukan."}), 404

    try:
        form = request.form
        uploaded_img = _save_uploaded_asset(
            request.files.get("image_file"), UPLOADS_DIR, "/static/uploads", (".png", ".jpg", ".jpeg", ".webp")
        )
        image_url = uploaded_img or (form.get("image_url") or "").strip() or existing["image_url"]

        uploaded_model = _save_uploaded_asset(
            request.files.get("model_file"), MODELS_DIR, "/static/models", (".glb", ".gltf")
        )
        if uploaded_model:
            model_url = uploaded_model
        elif "model_url" in form:
            model_url = (form.get("model_url") or "").strip()
        else:
            model_url = existing["model_url"] or ""

        listing_type = form.get("listing_type", existing["listing_type"])
        if listing_type not in ("buy", "rent"):
            listing_type = existing["listing_type"]

        conn.execute("""
            UPDATE vehicles
            SET name = ?, brand = ?, year = ?, listing_type = ?, price = ?,
                tags = ?, stock_color_name = ?, stock_color_hex = ?, stock_interior = ?,
                unit_code = ?, image_url = ?, model_url = ?, horsepower = ?,
                zero_to_hundred = ?, range_km = ?, drivetrain = ?, status = ?
            WHERE id = ?
        """, (
            (form.get("name") or existing["name"]).strip(),
            (form.get("brand") or existing["brand"]).strip(),
            int(form.get("year") or existing["year"]),
            listing_type,
            int(form.get("price") or existing["price"]),
            (form.get("tags") or existing["tags"]).strip(),
            (form.get("stock_color_name") or existing["stock_color_name"]).strip(),
            (form.get("stock_color_hex") or existing["stock_color_hex"]).strip(),
            (form.get("stock_interior") or existing["stock_interior"]).strip(),
            (form.get("unit_code") or existing["unit_code"]).strip(),
            image_url,
            model_url,
            int(form.get("horsepower") or existing["horsepower"]),
            float(form.get("zero_to_hundred") or existing["zero_to_hundred"]),
            int(form.get("range_km") or existing["range_km"]),
            (form.get("drivetrain") or existing["drivetrain"]).strip(),
            (form.get("status") or existing["status"]).strip(),
            vehicle_id
        ))
        conn.commit()
        conn.close()
        return jsonify({"success": True, "message": "Data kendaraan & model 3D berhasil diperbarui!"})
    except ValueError as err:
        conn.close()
        return jsonify({"success": False, "message": str(err)}), 400
    except Exception as err:
        conn.close()
        return jsonify({"success": False, "message": f"Gagal memperbarui unit: {err}"}), 500


@app.route("/api/admin/vehicles/<int:vehicle_id>", methods=["DELETE"])
@admin_required
def api_admin_delete_vehicle(vehicle_id):
    conn = get_db_connection()
    vehicle = conn.execute("SELECT id, name FROM vehicles WHERE id = ?", (vehicle_id,)).fetchone()
    if not vehicle:
        conn.close()
        return jsonify({"success": False, "message": "Unit tidak ditemukan."}), 404

    conn.execute("DELETE FROM favorites WHERE vehicle_id = ?", (vehicle_id,))
    conn.execute("DELETE FROM test_drives WHERE vehicle_id = ?", (vehicle_id,))
    conn.execute("DELETE FROM transactions WHERE vehicle_id = ?", (vehicle_id,))
    conn.execute("DELETE FROM vehicles WHERE id = ?", (vehicle_id,))
    conn.commit()
    conn.close()
    return jsonify({"success": True, "message": f"Unit {vehicle['name']} berhasil dihapus dari armada."})


@app.route("/api/admin/kyc/<int:target_user_id>", methods=["POST"])
@admin_required
def api_admin_kyc_action(target_user_id):
    data = request.get_json()
    new_status = data.get("status")
    if new_status not in ("verified", "unverified"):
        return jsonify({"success": False, "message": "Status KYC tidak valid."}), 400

    conn = get_db_connection()
    conn.execute("UPDATE users SET kyc_status = ? WHERE id = ?", (new_status, target_user_id))
    conn.commit()
    conn.close()
    return jsonify({"success": True, "message": f"Status SIM/KTP diperbarui menjadi {new_status.upper()}."})


@app.route("/admin/export-excel")
@admin_required
def admin_export_excel():
    conn = get_db_connection()
    rows = conn.execute("""
        SELECT t.booking_code, t.created_at, t.customer_name, v.brand, v.name AS vehicle_name,
               v.unit_code, t.transaction_type, t.ext_color_name, t.int_trim,
               t.start_date, t.end_date, t.rental_days, t.addons,
               t.payment_method, t.trade_in_value, t.monthly_installment,
               t.total_price, t.status
        FROM transactions t
        JOIN vehicles v ON t.vehicle_id = v.id
        ORDER BY t.id DESC
    """).fetchall()
    conn.close()

    wb = Workbook()
    ws = wb.active
    ws.title = "Laporan Transaksi AeroDrive"

    header_fill = PatternFill(start_color="0F172A", end_color="0F172A", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    cyan_font = Font(name="Calibri", size=10, bold=True, color="0891B2")
    purple_font = Font(name="Calibri", size=10, bold=True, color="7C3AED")
    thin_border = Border(
        left=Side(style="thin", color="CBD5E1"),
        right=Side(style="thin", color="CBD5E1"),
        top=Side(style="thin", color="CBD5E1"),
        bottom=Side(style="thin", color="CBD5E1")
    )

    headers = [
        "Kode E-Contract", "Tanggal Transaksi", "Pelanggan", "Merek", "Model Kendaraan",
        "Kode Unit", "Layanan", "Warna Eksterior", "Trim Interior", "Tgl Mulai",
        "Tgl Selesai", "Durasi (Hr)", "Add-Ons", "Metode Bayar", "Potongan Trade-In (Rp)",
        "Cicilan/Bln (Rp)", "Total Nilai (Rp)", "Status"
    ]
    ws.append(headers)

    for col_idx in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = thin_border

    total_all = 0
    for r in rows:
        total_all += r["total_price"]
        row_vals = [
            r["booking_code"], r["created_at"], r["customer_name"], r["brand"], r["vehicle_name"],
            r["unit_code"], "RENTAL HARIAN" if r["transaction_type"] == "rent" else "BELI MOBIL",
            r["ext_color_name"], r["int_trim"], r["start_date"] or "-", r["end_date"] or "-",
            r["rental_days"], r["addons"] or "-", r["payment_method"], r["trade_in_value"],
            r["monthly_installment"], r["total_price"], r["status"]
        ]
        ws.append(row_vals)
        curr_row = ws.max_row
        for col_idx in range(1, len(headers) + 1):
            c = ws.cell(row=curr_row, column=col_idx)
            c.border = thin_border
            if col_idx == 7:
                c.font = cyan_font if r["transaction_type"] == "rent" else purple_font
            if col_idx in (15, 16, 17):
                c.number_format = '#,##0'

    ws.append([""] * 15 + ["GRAND TOTAL", total_all, ""])
    tot_row = ws.max_row
    ws.cell(row=tot_row, column=16).font = Font(bold=True)
    tot_cell = ws.cell(row=tot_row, column=17)
    tot_cell.font = Font(bold=True, color="059669")
    tot_cell.number_format = '#,##0'

    for col in ws.columns:
        max_len = max(len(str(cell.value or "")) for cell in col)
        ws.column_dimensions[col[0].column_letter].width = min(max_len + 4, 34)

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    filename = f"AeroDrive360_Laporan_Transaksi_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"

    return send_file(
        output,
        as_attachment=True,
        download_name=filename,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )


# ---------------- CORE TRANSACTION & STUDIO APIs ----------------
@app.route("/api/availability/check", methods=["POST"])
def api_check_availability():
    data = request.get_json() or {}
    start_date = (data.get("start_date") or "").strip()
    end_date = (data.get("end_date") or "").strip()
    voucher_code = (data.get("voucher_code") or "").strip()

    if not start_date or not end_date:
        return jsonify({"success": False, "message": "Pilih tanggal ambil dan tanggal kembali."}), 400

    conn = get_db_connection()
    rent_cars = conn.execute("SELECT * FROM vehicles WHERE listing_type = 'rent'").fetchall()
    results = {}

    try:
        for car in rent_cars:
            q = compute_rental_quote(conn, car, start_date, end_date, [])
            v_disc, v_info = compute_voucher_discount(voucher_code, "rent", q["grand_total"], q["total_days"])
            results[str(car["id"])] = {
                "available": q["available"],
                "total_days": q["total_days"],
                "grand_total": max(0, q["grand_total"] - v_disc),
                "voucher_discount": v_disc,
                "voucher_code": v_info["code"] if v_info else ""
            }
        conn.close()
        return jsonify({"success": True, "results": results})
    except ValueError as err:
        conn.close()
        return jsonify({"success": False, "message": str(err)}), 400


@app.route("/api/trade-in/estimate", methods=["POST"])
def api_trade_in_estimate():
    data = request.get_json() or {}
    est = compute_trade_in_valuation(
        data.get("segment", "mpv"),
        data.get("year", 2021),
        data.get("km", 45000),
        data.get("condition", "good")
    )
    return jsonify({"success": True, "estimated_value": est})


@app.route("/api/rental/quote", methods=["POST"])
def api_rental_quote():
    data = request.get_json() or {}
    conn = get_db_connection()
    vehicle = conn.execute("SELECT * FROM vehicles WHERE id = ?", (data.get("vehicle_id"),)).fetchone()
    if not vehicle or vehicle["listing_type"] != "rent":
        conn.close()
        return jsonify({"success": False, "message": "Unit rental tidak valid."}), 404

    try:
        quote = compute_rental_quote(conn, vehicle, data.get("start_date"), data.get("end_date"), data.get("addons", []))
        v_disc, v_info = compute_voucher_discount(data.get("voucher_code"), "rent", quote["grand_total"], quote["total_days"])
        quote["voucher_discount"] = v_disc
        quote["voucher_code"] = v_info["code"] if v_info else ""
        quote["grand_total"] = max(0, quote["grand_total"] - v_disc)
        conn.close()
        return jsonify({"success": True, **quote})
    except ValueError as err:
        conn.close()
        return jsonify({"success": False, "message": str(err)}), 400


@app.route("/api/finance/simulate", methods=["POST"])
def api_finance_simulate():
    data = request.get_json() or {}
    otr_price = int(data.get("otr_price", 0))
    dp_percent = max(15, min(70, int(data.get("dp_percent", 25))))
    tenor_months = int(data.get("tenor_months", 36))
    use_trade_in = bool(data.get("use_trade_in", False))

    trade_in_val = 0
    if use_trade_in:
        trade_in_val = min(
            compute_trade_in_valuation(
                data.get("trade_segment", "mpv"),
                data.get("trade_year", 2021),
                data.get("trade_km", 45000),
                data.get("trade_condition", "good")
            ),
            int(otr_price * 0.75)
        )

    v_disc, v_info = compute_voucher_discount(data.get("voucher_code"), "buy", max(0, otr_price - trade_in_val))
    net_price = max(0, otr_price - trade_in_val - v_disc)
    dp_amount = int(net_price * (dp_percent / 100))
    loan_principal = max(0, net_price - dp_amount)
    rate_map = {12: 0.038, 24: 0.044, 36: 0.049, 48: 0.055, 60: 0.062}
    annual_rate = rate_map.get(tenor_months, 0.05)

    total_interest = int(loan_principal * annual_rate * (tenor_months / 12))
    monthly_installment = int((loan_principal + total_interest) / tenor_months) if tenor_months > 0 else 0

    return jsonify({
        "success": True,
        "otr_price": otr_price,
        "trade_in_value": trade_in_val,
        "voucher_discount": v_disc,
        "voucher_code": v_info["code"] if v_info else "",
        "net_price": net_price,
        "dp_amount": dp_amount,
        "monthly_installment": monthly_installment,
        "tenor_months": tenor_months
    })


@app.route("/api/sell", methods=["POST"])
@login_required
def api_sell_vehicle():
    data = request.get_json()
    required = ["name", "brand", "year", "price", "tags", "stock_color_name", "stock_color_hex", "stock_interior"]
    if not all(k in data and str(data[k]).strip() for k in required):
        return jsonify({"success": False, "message": "Mohon lengkapi semua spesifikasi mobil."}), 400

    image_url = data.get("image_url", "").strip() or (
        "https://images.unsplash.com/photo-1503376780353-7e6692767b70?auto=format&fit=crop&w=1000&q=80"
    )

    conn = get_db_connection()
    cursor = conn.cursor()
    unit_code = f"USER-SL{cursor.execute('SELECT COUNT(*) FROM vehicles').fetchone()[0] + 1:02d}"

    cursor.execute("""
        INSERT INTO vehicles (
            name, brand, year, listing_type, price, tags,
            stock_color_name, stock_color_hex, stock_interior,
            unit_code, image_url, model_url, horsepower, zero_to_hundred,
            range_km, drivetrain, featured, status
        ) VALUES (?, ?, ?, 'buy', ?, ?, ?, ?, ?, ?, ?, '', ?, ?, ?, ?, 1, 'Available')
    """, (
        data["name"].strip(), data["brand"].strip(), int(data["year"]), int(data["price"]),
        data["tags"].strip(), data["stock_color_name"].strip(), data["stock_color_hex"].strip(),
        data["stock_interior"].strip(), unit_code, image_url,
        int(data.get("horsepower") or 480), float(data.get("zero_to_hundred") or 3.8),
        int(data.get("range_km") or 540), data.get("drivetrain", "AWD Performance").strip()
    ))
    conn.commit()
    conn.close()
    return jsonify({"success": True, "message": "Mobil berhasil ditayangkan di bursa Beli / Jual!"})


@app.route("/api/checkout", methods=["POST"])
@login_required
def api_checkout():
    user = get_current_user()
    data = request.get_json() or {}
    vehicle_id = data.get("vehicle_id")
    customer_name = data.get("customer_name", "").strip() or user["full_name"]

    conn = get_db_connection()
    vehicle = conn.execute("SELECT * FROM vehicles WHERE id = ?", (vehicle_id,)).fetchone()
    if not vehicle:
        conn.close()
        return jsonify({"success": False, "message": "Kendaraan tidak ditemukan."}), 404

    if vehicle["listing_type"] == "rent" and user["kyc_status"] != "verified":
        conn.close()
        return jsonify({
            "success": False,
            "require_kyc": True,
            "message": "Verifikasi SIM A & KTP diperlukan sebelum menyewa unit rental. Lengkapi di halaman Garasi Saya."
        }), 403

    booking_code = f"AD360-{uuid.uuid4().hex[:6].upper()}"
    start_date = end_date = None
    rental_days = 1
    addons_str = trade_in_info = ""
    trade_in_value = monthly_installment = 0
    payment_method = "Tunai / Transfer Penuh"

    if vehicle["listing_type"] == "rent":
        ext_color_name = vehicle["stock_color_name"]
        ext_color_hex = vehicle["stock_color_hex"]
        int_trim = vehicle["stock_interior"]
        start_date = data.get("start_date") or datetime.now().strftime("%Y-%m-%d")
        end_date = data.get("end_date") or start_date

        try:
            quote = compute_rental_quote(conn, vehicle, start_date, end_date, data.get("addons", []))
        except ValueError as err:
            conn.close()
            return jsonify({"success": False, "message": str(err)}), 400

        if not quote["available"]:
            conn.close()
            return jsonify({"success": False, "message": "Jadwal bentrok! Unit sudah dipesan di tanggal tersebut."}), 409

        rental_days = quote["total_days"]
        v_disc, v_info = compute_voucher_discount(data.get("voucher_code"), "rent", quote["grand_total"], rental_days)
        addon_list = list(quote["addon_labels"])
        if v_info:
            addon_list.append(f"Voucher {v_info['code']} (-Rp {v_disc:,})")
        addons_str = ", ".join(addon_list) if addon_list else "Standard Unit"
        total_price = max(0, quote["grand_total"] - v_disc)
        payment_method = f"Rental Harian ({rental_days} Hari)"
        new_status = "Booked (Rental)"
    else:
        ext_color_name = data.get("ext_color_name") or vehicle["stock_color_name"]
        ext_color_hex = data.get("ext_color_hex") or vehicle["stock_color_hex"]
        int_trim = data.get("int_trim") or vehicle["stock_interior"]

        if bool(data.get("use_trade_in", False)):
            seg = data.get("trade_segment", "mpv")
            yr = data.get("trade_year", 2021)
            km = data.get("trade_km", 45000)
            cond = data.get("trade_condition", "good")
            trade_in_value = min(compute_trade_in_valuation(seg, yr, km, cond), int(vehicle["price"] * 0.75))
            trade_in_info = f"{TRADE_IN_SEGMENTS.get(seg, {}).get('label', seg)} ({yr}, {int(km):,} km)"

        v_disc, v_info = compute_voucher_discount(data.get("voucher_code"), "buy", max(0, vehicle["price"] - trade_in_value))
        net_price = max(0, vehicle["price"] - trade_in_value - v_disc)
        total_price = net_price
        if v_info:
            addons_str = f"Voucher {v_info['code']} (-Rp {v_disc:,})"

        if data.get("payment_mode") == "credit":
            dp_pct = max(15, min(70, int(data.get("dp_percent", 25))))
            tenor = int(data.get("tenor_months", 36))
            rate = {12: 0.038, 24: 0.044, 36: 0.049, 48: 0.055, 60: 0.062}.get(tenor, 0.05)
            loan = max(0, net_price - int(net_price * (dp_pct / 100)))
            monthly_installment = int((loan + int(loan * rate * (tenor / 12))) / tenor)
            payment_method = f"Kredit DP {dp_pct}% • {tenor} Bln"

        new_status = "Sold"

    cursor = conn.cursor()
    cursor.execute("""
        INSERT INTO transactions (
            booking_code, user_id, vehicle_id, customer_name, transaction_type,
            ext_color_name, ext_color_hex, int_trim,
            start_date, end_date, rental_days, addons,
            payment_method, trade_in_info, trade_in_value,
            monthly_installment, total_price, status
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 'Confirmed')
    """, (
        booking_code, user["id"], vehicle_id, customer_name, vehicle["listing_type"],
        ext_color_name, ext_color_hex, int_trim,
        start_date, end_date, rental_days, addons_str,
        payment_method, trade_in_info, trade_in_value,
        monthly_installment, total_price
    ))
    cursor.execute("UPDATE vehicles SET status = ? WHERE id = ?", (new_status, vehicle_id))
    conn.commit()

    tx_row = dict(conn.execute("""
        SELECT t.*, v.name AS vehicle_name, v.brand AS vehicle_brand, v.unit_code
        FROM transactions t
        JOIN vehicles v ON t.vehicle_id = v.id
        WHERE t.booking_code = ?
    """, (booking_code,)).fetchone())
    conn.close()

    return jsonify({"success": True, "contract": tx_row})


@app.route("/api/transactions/<int:tx_id>/complete", methods=["POST"])
@admin_required
def api_complete_rental(tx_id):
    conn = get_db_connection()
    tx = conn.execute("SELECT * FROM transactions WHERE id = ?", (tx_id,)).fetchone()
    if not tx:
        conn.close()
        return jsonify({"success": False, "message": "Transaksi tidak ditemukan."}), 404

    conn.execute("UPDATE transactions SET status = 'Completed' WHERE id = ?", (tx_id,))
    active_left = conn.execute("""
        SELECT COUNT(*) FROM transactions
        WHERE vehicle_id = ? AND transaction_type = 'rent' AND status = 'Confirmed'
    """, (tx["vehicle_id"],)).fetchone()[0]

    if active_left == 0:
        conn.execute("UPDATE vehicles SET status = 'Available' WHERE id = ?", (tx["vehicle_id"],))

    conn.commit()
    conn.close()
    return jsonify({"success": True})


@app.route("/media/splash-video")
def serve_splash_video():
    search_dirs = [
        os.path.join(BASE_DIR, "static"),
        os.path.join(BASE_DIR, "static", "videos"),
        BASE_DIR
    ]
    preferred_names = ["video_1.mp4", "gemini_generated_video_ceb0ad06.mp4"]

    for folder in search_dirs:
        if not os.path.isdir(folder):
            continue
        for fname in preferred_names:
            full_path = os.path.join(folder, fname)
            if os.path.isfile(full_path):
                return send_file(full_path, mimetype="video/mp4", conditional=True)

    for folder in search_dirs:
        if not os.path.isdir(folder):
            continue
        for fname in os.listdir(folder):
            if fname.lower().endswith(".mp4"):
                return send_file(os.path.join(folder, fname), mimetype="video/mp4", conditional=True)

    return "File video .mp4 belum ditemukan di folder proyek.", 404


if __name__ == "__main__":
    app.run(debug=True, port=5000)