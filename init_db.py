"""
Database initialization script for PurchaseSystem v5.
Uses CREATE TABLE IF NOT EXISTS. Never drops existing data.
Safely migrates missing columns using ALTER TABLE.
"""
import os
import sqlite3

DB_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "database")
DB_PATH = os.path.join(DB_DIR, "purchase.db")


def init_db():
    os.makedirs(DB_DIR, exist_ok=True)

    conn = sqlite3.connect(DB_PATH)
    cur = conn.cursor()

    cur.execute("""
        CREATE TABLE IF NOT EXISTS books (
            book_id    TEXT PRIMARY KEY,
            title      TEXT NOT NULL,
            list_price INTEGER NOT NULL,
            isbn       TEXT,
            is_manual  INTEGER DEFAULT 0
        )
    """)

    cur.execute("""
        CREATE TABLE IF NOT EXISTS transactions (
            transaction_id         TEXT PRIMARY KEY,
            reader_name            TEXT NOT NULL,
            reader_card_id         TEXT,
            department             TEXT,
            extension_phone        TEXT NOT NULL,
            mobile_phone           TEXT,
            total_price_collected  INTEGER,
            backup_strategy        TEXT,
            paid                   INTEGER,
            change                 INTEGER,
            operator_name          TEXT NOT NULL,
            exported_at            TIMESTAMP,
            created_at             TIMESTAMP DEFAULT CURRENT_TIMESTAMP
        )
    """)

    cur.execute("""
        CREATE TABLE IF NOT EXISTS transaction_items (
            item_id          INTEGER PRIMARY KEY AUTOINCREMENT,
            transaction_id   TEXT,
            book_id          TEXT,
            title            TEXT,
            list_price       INTEGER,
            points_per_book  INTEGER,
            scheme_used      TEXT,
            final_unit_price INTEGER,
            quantity         INTEGER,
            subtotal         INTEGER,
            group_id         TEXT,
            is_ordered_7折   INTEGER DEFAULT 0,
            FOREIGN KEY (transaction_id) REFERENCES transactions(transaction_id)
        )
    """)

    cur.execute("""
        CREATE TABLE IF NOT EXISTS settings (
            key   TEXT PRIMARY KEY,
            value TEXT
        )
    """)

    # Migrate columns if database already exists from previous runs
    cur.execute("PRAGMA table_info(transaction_items)")
    cols = [col[1] for col in cur.fetchall()]
    if "group_id" not in cols:
        cur.execute("ALTER TABLE transaction_items ADD COLUMN group_id TEXT")
    if "is_ordered_7折" not in cols:
        cur.execute("ALTER TABLE transaction_items ADD COLUMN is_ordered_7折 INTEGER DEFAULT 0")

    # Default settings
    cur.execute("INSERT OR IGNORE INTO settings (key, value) VALUES ('show_backup_strategy', '0')")

    samples = [
        ("1", "被討厭的勇氣", 300, "9789573283621"),
        ("2", "原子習慣", 330, "9789865549015"),
        ("3", "蛤蟆先生去看心理師", 360, "9789864893706"),
        ("4", "人類大歷史", 600, "9789571399782"),
        ("5", "薩提爾的對話練習", 420, "9789863984382"),
        ("6", "正義：一場思辨之旅", 460, "9789862941713"),
        ("7", "刻意練習", 350, "9789863446095"),
        ("8", "斜槓青年", 300, "9789864061914"),
        ("9", "做工的人", 320, "9789573280439"),
        ("10", "致富心態", 400, "9789865252014"),
    ]

    for b in samples:
        cur.execute(
            "INSERT OR IGNORE INTO books (book_id, title, list_price, isbn, is_manual) VALUES (?, ?, ?, ?, 0)",
            b
        )

    conn.commit()
    conn.close()
    print("Database initialized: " + DB_PATH)
    print("Sample books loaded.")


if __name__ == "__main__":
    init_db()
