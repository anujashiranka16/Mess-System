import sqlite3

conn = sqlite3.connect("mess.db")
cur = conn.cursor()

# 1. Members Table
cur.execute("""
CREATE TABLE IF NOT EXISTS members (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    service_no TEXT UNIQUE NOT NULL,
    barcode_id TEXT UNIQUE NOT NULL,
    full_name TEXT NOT NULL,
    pin_code TEXT NOT NULL,
    photo_file TEXT DEFAULT 'default.png'
);
""")

# 2. Items Table
cur.execute("""
CREATE TABLE IF NOT EXISTS items (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    item_name TEXT NOT NULL,
    price REAL NOT NULL
);
""")

# 3. Transactions Table
cur.execute("""
CREATE TABLE IF NOT EXISTS transactions (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    member_id INTEGER NOT NULL,
    timestamp DATETIME DEFAULT CURRENT_TIMESTAMP,
    total_amount REAL NOT NULL,
    FOREIGN KEY(member_id) REFERENCES members(id)
);
""")

# Sample Items
cur.execute("DELETE FROM items")
sample_items = [
    ("Lion Lager Can", 480.00),
    ("Arrack Shot (50ml)", 350.00),
    ("Coca-Cola", 120.00),
    ("Sprite", 120.00),
    ("Cadbury Chocolate", 250.00),
    ("Munchee Ti-Mo", 60.00),
    ("Gold Leaf", 150.00),
    ("Samahan", 50.00),
    ("Samahan", 50.00),
    ("Samahan", 50.00),
    ("Samahan", 50.00),
]
cur.executemany(
    "INSERT INTO items (item_name, price) VALUES (?, ?)", sample_items
)

# Sample Members (Testing purposes)
cur.execute("DELETE FROM members")
sample_members = [
    ("C/1001", "1001001", "O/C Perera K.L.", "1234", "default.png"),
    ("C/1002", "1002002", "O/C Silva M.S.", "5678", "default.png"),
]
cur.executemany(
    """INSERT INTO members (service_no, barcode_id, full_name, pin_code, photo_file) 
                   VALUES (?, ?, ?, ?, ?)""",
    sample_members,
)

conn.commit()
conn.close()
print("Database Successfully Created!")