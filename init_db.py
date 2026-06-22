import sqlite3
conn = sqlite3.connect("database.db")
c = conn.cursor()

c.execute("""
CREATE TABLE IF NOT EXISTS products (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    name TEXT,
    price REAL,
    quantity INTEGER,
    gst_rate REAL,
    hsn_code TEXT
)""")

c.execute("""
CREATE TABLE IF NOT EXISTS settings (
    id INTEGER PRIMARY KEY,
    cgst_rate REAL,
    sgst_rate REAL,
    default_gst REAL
)""")

c.execute("SELECT * FROM settings WHERE id=1")
if not c.fetchone():
    c.execute("INSERT INTO settings (id, cgst_rate, sgst_rate, default_gst) VALUES (1, 9, 9, 18)")

c.execute("""
CREATE TABLE IF NOT EXISTS sales (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    invoice_no TEXT,
    invoice_date TEXT,
    total REAL,
    customer_name TEXT,
    gstin TEXT
)""")

c.execute("""
CREATE TABLE IF NOT EXISTS sales_items (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    sale_id INTEGER,
    product_id INTEGER,
    quantity INTEGER,
    price REAL,
    gst_rate REAL,
    cgst REAL,
    sgst REAL,
    total REAL
)""")

c.execute("""
CREATE TABLE IF NOT EXISTS purchases (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    invoice_no TEXT,
    purchase_date TEXT,
    supplier_name TEXT,
    gstin TEXT,
    total REAL
)""")

c.execute("""
CREATE TABLE IF NOT EXISTS purchase_items (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    purchase_id INTEGER,
    product_id INTEGER,
    quantity INTEGER,
    price REAL,
    gst_rate REAL,
    cgst REAL,
    sgst REAL,
    total REAL
)""")

c.execute("""
CREATE TABLE IF NOT EXISTS parties (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    name TEXT,
    gstin TEXT,
    type TEXT,
    address TEXT DEFAULT '',
    phone TEXT DEFAULT ''
)""")

c.execute("""
CREATE TABLE IF NOT EXISTS company (
    id INTEGER PRIMARY KEY,
    name TEXT,
    address TEXT,
    gstin TEXT,
    phone TEXT
)""")

c.execute("SELECT * FROM company WHERE id=1")
if not c.fetchone():
    c.execute("INSERT INTO company (id, name, address, gstin, phone) VALUES (1, 'Your Company Name', 'Your Address', '', '9876543210')")

# Add missing columns to parties if upgrading
try:
    c.execute("ALTER TABLE parties ADD COLUMN address TEXT DEFAULT ''")
except:
    pass
try:
    c.execute("ALTER TABLE parties ADD COLUMN phone TEXT DEFAULT ''")
except:
    pass

conn.commit()
conn.close()
print("Database initialized!")
