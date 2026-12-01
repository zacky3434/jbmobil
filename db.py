import sqlite3
from werkzeug.security import generate_password_hash

DB_NAME = "aerodrive.db"
SCHEMA_VERSION = 6


def get_db_connection():
    conn = sqlite3.connect(DB_NAME)
    conn.row_factory = sqlite3.Row
    return conn


def init_db():
    conn = get_db_connection()
    cursor = conn.cursor()

    cursor.execute("PRAGMA user_version")
    current_version = cursor.fetchone()[0]

    if 0 < current_version < 4:
        cursor.execute("DROP TABLE IF EXISTS transactions")
        cursor.execute("DROP TABLE IF EXISTS vehicles")
        cursor.execute("DROP TABLE IF EXISTS users")

    cursor.execute("""
        CREATE TABLE IF NOT EXISTS users (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            full_name TEXT NOT NULL,
            email TEXT UNIQUE NOT NULL,
            password_hash TEXT NOT NULL,
            role TEXT NOT NULL CHECK(role IN ('admin', 'customer')) DEFAULT 'customer',
            auth_provider TEXT DEFAULT 'local',
            provider_user_id TEXT DEFAULT '',
            avatar_url TEXT DEFAULT '',
            ktp_number TEXT DEFAULT '',
            sim_number TEXT DEFAULT '',
            kyc_status TEXT NOT NULL CHECK(kyc_status IN ('unverified', 'pending', 'verified')) DEFAULT 'unverified',
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        )
    """)

    cursor.execute("""
        CREATE TABLE IF NOT EXISTS vehicles (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT NOT NULL,
            brand TEXT NOT NULL,
            year INTEGER NOT NULL,
            listing_type TEXT NOT NULL CHECK(listing_type IN ('buy', 'rent')),
            price INTEGER NOT NULL,
            tags TEXT NOT NULL,
            stock_color_name TEXT NOT NULL,
            stock_color_hex TEXT NOT NULL,
            stock_interior TEXT NOT NULL,
            unit_code TEXT NOT NULL,
            image_url TEXT NOT NULL,
            model_url TEXT DEFAULT '',
            horsepower INTEGER DEFAULT 450,
            zero_to_hundred REAL DEFAULT 3.9,
            range_km INTEGER DEFAULT 520,
            drivetrain TEXT DEFAULT 'AWD Dual-Motor',
            featured INTEGER DEFAULT 0,
            status TEXT DEFAULT 'Available'
        )
    """)

    # Migrasi aman: tambahkan kolom model_url jika database berasal dari versi sebelumnya
    existing_cols = [row[1] for row in cursor.execute("PRAGMA table_info(vehicles)").fetchall()]
    if "model_url" not in existing_cols:
        cursor.execute("ALTER TABLE vehicles ADD COLUMN model_url TEXT DEFAULT ''")

    cursor.execute("""
        CREATE TABLE IF NOT EXISTS transactions (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            booking_code TEXT UNIQUE NOT NULL,
            user_id INTEGER,
            vehicle_id INTEGER NOT NULL,
            customer_name TEXT NOT NULL,
            transaction_type TEXT NOT NULL,
            ext_color_name TEXT NOT NULL,
            ext_color_hex TEXT NOT NULL,
            int_trim TEXT NOT NULL,
            start_date TEXT,
            end_date TEXT,
            rental_days INTEGER DEFAULT 1,
            addons TEXT DEFAULT '',
            payment_method TEXT DEFAULT 'Tunai / Transfer Penuh',
            trade_in_info TEXT DEFAULT '',
            trade_in_value INTEGER DEFAULT 0,
            monthly_installment INTEGER DEFAULT 0,
            total_price INTEGER NOT NULL,
            status TEXT DEFAULT 'Confirmed',
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
            FOREIGN KEY (user_id) REFERENCES users (id),
            FOREIGN KEY (vehicle_id) REFERENCES vehicles (id)
        )
    """)

    cursor.execute("""
        CREATE TABLE IF NOT EXISTS favorites (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            user_id INTEGER NOT NULL,
            vehicle_id INTEGER NOT NULL,
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
            UNIQUE(user_id, vehicle_id),
            FOREIGN KEY (user_id) REFERENCES users (id),
            FOREIGN KEY (vehicle_id) REFERENCES vehicles (id)
        )
    """)

    cursor.execute("""
        CREATE TABLE IF NOT EXISTS test_drives (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            user_id INTEGER NOT NULL,
            vehicle_id INTEGER NOT NULL,
            customer_name TEXT NOT NULL,
            phone TEXT NOT NULL,
            visit_date TEXT NOT NULL,
            time_slot TEXT NOT NULL,
            location_type TEXT NOT NULL DEFAULT 'Showroom',
            notes TEXT DEFAULT '',
            status TEXT DEFAULT 'Scheduled',
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
            FOREIGN KEY (user_id) REFERENCES users (id),
            FOREIGN KEY (vehicle_id) REFERENCES vehicles (id)
        )
    """)

    if current_version < SCHEMA_VERSION:
        cursor.execute(f"PRAGMA user_version = {SCHEMA_VERSION}")

    cursor.execute("SELECT COUNT(*) FROM users")
    if cursor.fetchone()[0] == 0:
        seed_users = [
            (
                "Admin AeroDrive", "admin@aerodrive.id", generate_password_hash("admin123"),
                "admin", "local", "", "", "3517010101950001", "SIM-A-99018273", "verified"
            ),
            (
                "Zacky Customer", "zacky@aerodrive.id", generate_password_hash("user123"),
                "customer", "local", "", "", "3517021508020004", "SIM-A-88271645", "verified"
            ),
            (
                "Raka Pratama (Pending KYC)", "raka@aerodrive.id", generate_password_hash("user123"),
                "customer", "local", "", "", "3174051203010009", "SIM-A-77124410", "pending"
            )
        ]
        cursor.executemany("""
            INSERT INTO users (
                full_name, email, password_hash, role, auth_provider,
                provider_user_id, avatar_url, ktp_number, sim_number, kyc_status
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        """, seed_users)

    cursor.execute("SELECT COUNT(*) FROM vehicles")
    if cursor.fetchone()[0] == 0:
        seed_vehicles = [
            (
                "Porsche Taycan Turbo S", "Porsche", 2026, "rent", 4500000,
                "EV,Automatic,Sunroof", "Electric Cyan Metallic", "#06B6D4",
                "Black Race-Tex", "UNIT-RN01 • B 1088 EVX",
                "https://images.unsplash.com/photo-1614162692292-7ac56d7f7f1e?auto=format&fit=crop&w=1000&q=80",
                "", 938, 2.4, 630, "AWD Dual-Motor", 1, "Available"
            ),
            (
                "Hyundai Ioniq 6 Signature", "Hyundai", 2026, "rent", 1650000,
                "EV,Automatic,Sunroof", "Gravity Gold Matte", "#94A3B8",
                "Obsidian Grey Eco-Leather", "UNIT-RN02 • B 2490 IQN",
                "https://images.unsplash.com/photo-1617788138017-80ad40651399?auto=format&fit=crop&w=1000&q=80",
                "", 320, 5.1, 519, "AWD Dual-Motor", 1, "Available"
            ),
            (
                "BMW i4 M50 Gran Coupe", "BMW", 2025, "rent", 2900000,
                "EV,Automatic,Sunroof", "Portimao Blue", "#2563EB",
                "Cognac Vernasca", "UNIT-RN03 • B 8821 BMW",
                "https://images.unsplash.com/photo-1555215695-3004980ad54e?auto=format&fit=crop&w=1000&q=80",
                "", 536, 3.7, 510, "xDrive AWD", 0, "Available"
            ),
            (
                "Tesla Model S Plaid", "Tesla", 2026, "buy", 2450000000,
                "EV,Automatic,Sunroof", "Cyber Purple Metallic", "#7C3AED",
                "Carbon Fiber & White Nappa", "SHOWROOM-BY01",
                "https://images.unsplash.com/photo-1560958089-b8a1929cea89?auto=format&fit=crop&w=1000&q=80",
                "", 1020, 2.1, 637, "Tri-Motor AWD", 1, "Available"
            ),
            (
                "Audi e-tron GT RS", "Audi", 2026, "buy", 3150000000,
                "EV,Automatic,Sunroof", "Obsidian Stealth Black", "#0F172A",
                "Arras Red Dinamica", "SHOWROOM-BY02",
                "https://images.unsplash.com/photo-1606664515524-ed2f786a0bd6?auto=format&fit=crop&w=1000&q=80",
                "", 845, 2.5, 598, "Quattro Electric AWD", 1, "Available"
            ),
            (
                "Mercedes-AMG GT 63 S E", "Mercedes-AMG", 2026, "buy", 4200000000,
                "Automatic,Sunroof,AWD", "Hyper Crimson", "#E11D48",
                "AMG Titanium Pearl", "SHOWROOM-BY03",
                "https://images.unsplash.com/photo-1618843479313-40f8afb4b4d8?auto=format&fit=crop&w=1000&q=80",
                "", 831, 2.8, 680, "4MATIC+ Hybrid", 1, "Available"
            )
        ]
        cursor.executemany("""
            INSERT INTO vehicles (
                name, brand, year, listing_type, price, tags,
                stock_color_name, stock_color_hex, stock_interior,
                unit_code, image_url, model_url, horsepower, zero_to_hundred,
                range_km, drivetrain, featured, status
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        """, seed_vehicles)

    conn.commit()
    conn.close()


if __name__ == "__main__":
    init_db()
    print("AeroDrive Database (v6) initialized successfully.")