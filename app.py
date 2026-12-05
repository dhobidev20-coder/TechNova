from flask import Flask, render_template, request, redirect, url_for, session, flash
import math
import random
from flask import session
import sqlite3
from flask import send_file
from io import BytesIO
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from io import BytesIO
from flask import send_file
import csv
from io import StringIO, BytesIO
import os
from werkzeug.utils import secure_filename

from werkzeug.security import generate_password_hash, check_password_hash

app = Flask(__name__)
app.config['UPLOAD_FOLDER'] = 'static/uploads'

os.makedirs(app.config['UPLOAD_FOLDER'], exist_ok=True)

ALLOWED_EXTENSIONS = {'png', 'jpg', 'jpeg', 'webp'}

def allowed_file(filename):
    return (
        '.' in filename and
        filename.rsplit('.', 1)[1].lower() in ALLOWED_EXTENSIONS
    )

def is_admin():
    return session.get('email') == 'admin@gmail.com'

def ensure_contacts_read_column():
    conn = get_db_connection()
    cols = [r[1] for r in conn.execute("PRAGMA table_info(contacts)").fetchall()]
    if 'is_read' not in cols:
        conn.execute("ALTER TABLE contacts ADD COLUMN is_read INTEGER DEFAULT 0")
        conn.commit()
    conn.close()

def ensure_payment_columns():
    conn = get_db_connection()
    cols = [r[1] for r in conn.execute("PRAGMA table_info(orders)").fetchall()]
    if 'payment_method' not in cols:
        conn.execute("ALTER TABLE orders ADD COLUMN payment_method TEXT DEFAULT 'COD'")
    if 'transaction_id' not in cols:
        conn.execute("ALTER TABLE orders ADD COLUMN transaction_id TEXT")
    if 'payment_status' not in cols:
        conn.execute("ALTER TABLE orders ADD COLUMN payment_status TEXT DEFAULT 'Pending'")
    conn.commit()
    conn.close()

app.secret_key = os.environ.get("SECRET_KEY", "technova-local-dev-key")

# Jinja filter: format price
@app.template_filter('format_price')
def format_price(value):
    try:
        return "₹{:,.0f}".format(float(value))
    except (TypeError, ValueError):
        return value

@app.context_processor
def inject_cart():
    return dict(cart_count=len(session.get('cart', [])), username=session.get('username'))

# Database Connection
def get_db_connection():
    conn = sqlite3.connect('database.db')
    conn.row_factory = sqlite3.Row
    return conn
def create_table():

    conn = get_db_connection()

    conn.execute('''
        CREATE TABLE IF NOT EXISTS students (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT NOT NULL,
            roll TEXT NOT NULL,
            age INTEGER NOT NULL,
            course TEXT NOT NULL,
            college TEXT NOT NULL,
            email TEXT NOT NULL
        )
    ''')

    conn.execute('''
        CREATE TABLE IF NOT EXISTS users (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            username TEXT UNIQUE NOT NULL,
            email TEXT UNIQUE NOT NULL,
            password TEXT NOT NULL
        )
    ''')
    # Employee Table
    conn.execute('''
    CREATE TABLE IF NOT EXISTS employees (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        name TEXT NOT NULL,
        age INTEGER NOT NULL,
        gender TEXT NOT NULL,
        department TEXT NOT NULL,
        designation TEXT NOT NULL,
        salary REAL NOT NULL,
        email TEXT NOT NULL,
        phone TEXT NOT NULL
    )
''')

    conn.commit()
    conn.close()

# Products table (e-commerce)
def create_products_table():
    conn = get_db_connection()
    conn.execute('''
        CREATE TABLE IF NOT EXISTS products (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT NOT NULL,
            category TEXT NOT NULL,
            description TEXT,
            price REAL NOT NULL,
            old_price REAL,
            discount INTEGER DEFAULT 0,
            rating INTEGER DEFAULT 0,
            reviews INTEGER DEFAULT 0,
            image TEXT,
            stock INTEGER DEFAULT 0,
            best_seller INTEGER DEFAULT 0,
            new_arrival INTEGER DEFAULT 0
        )
    ''')
    conn.commit()
    conn.close()

def seed_products():
    conn = get_db_connection()
    count = conn.execute('SELECT COUNT(*) FROM products').fetchone()[0]
    if count == 0:
        sample = [
            ('iPhone 15 Pro', 'smartphones', 'Titanium design, A17 Pro chip, 48MP camera system.', 134900, 144900, 7, 5, 1240, 'https://images.unsplash.com/photo-1679318279974-9080212f89f6?w=600&q=80', 45, 1, 1),
            ('Samsung Galaxy S24 Ultra', 'smartphones', '200MP camera, Snapdragon 8 Gen 3, built-in S Pen.', 124900, 134900, 8, 5, 980, 'https://images.unsplash.com/photo-1610945415295-d9bbf067e59c?w=600&q=80', 60, 0, 0),
            ('MacBook Air M3', 'laptops', '13.6-inch Liquid Retina, M3 chip, 18-hour battery.', 114900, 124900, 8, 5, 750, 'https://images.unsplash.com/photo-1517336714731-489689fd1ca8?w=600&q=80', 30, 1, 0),
            ('Dell XPS 13', 'laptops', '13.4-inch InfinityEdge, Intel Core i7, 16GB RAM.', 98900, None, 0, 5, 420, 'https://images.unsplash.com/photo-1525547717577-426877f477e7?w=600&q=80', 25, 0, 1),
            ('Sony WH-1000XM5', 'headphones', 'Industry-leading noise cancel, 30hr battery.', 24900, 29900, 17, 5, 2100, 'https://images.unsplash.com/photo-1505740420928-5e560c06d30e?w=600&q=80', 80, 0, 0),
            ('Apple Watch Series 9', 'smart-watches', 'Always-on Retina, double tap gesture, health tracking.', 39900, None, 0, 5, 1600, 'https://images.unsplash.com/photo-1523275335684-37898b6baf30?w=600&q=80', 50, 0, 1),
            ('Canon EOS R50', 'cameras', '24.2MP mirrorless, 4K video, fast autofocus.', 57900, None, 0, 5, 310, 'https://images.unsplash.com/photo-1516035069371-29a1b2440326?w=600&q=80', 18, 0, 0),
            ('Sony Bravia XR 55"', 'televisions', '4K OLED, Google TV, Dolby Vision & Atmos.', 149900, 179900, 17, 5, 890, 'https://images.unsplash.com/photo-1593358286065-29b0c18a301f?w=600&q=80', 12, 0, 0),
            ('JBL Flip 6', 'accessories', 'Portable Bluetooth speaker, IP67 waterproof.', 9900, None, 0, 4, 840, 'https://images.unsplash.com/photo-1589492924796-f4f83755279d?w=600&q=80', 100, 0, 1),
            ('iPad Pro M4', 'tablets', '11-inch Ultra Retina XDR, M4 chip, Apple Pencil Pro.', 79900, 89900, 11, 5, 560, 'https://images.unsplash.com/photo-1544244015-0df4b3ffc6b0?w=600&q=80', 22, 0, 0),
        ]
        conn.executemany('''
            INSERT INTO products (name, category, description, price, old_price, discount, rating, reviews, image, stock, best_seller, new_arrival)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        ''', sample)
        conn.commit()
    conn.close()

# Store tables: profiles, orders, order_items
def create_store_tables():
    conn = get_db_connection()
    conn.execute('''
        CREATE TABLE IF NOT EXISTS profiles (
            user_id INTEGER PRIMARY KEY,
            phone TEXT,
            address TEXT,
            city TEXT,
            state TEXT,
            pincode TEXT,
            FOREIGN KEY(user_id) REFERENCES users(id)
        )
    ''')
    conn.execute('''
        CREATE TABLE IF NOT EXISTS orders (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            user_id INTEGER NOT NULL,
            order_number TEXT UNIQUE,
            name TEXT,
            email TEXT,
            phone TEXT,
            address TEXT,
            city TEXT,
            state TEXT,
            pincode TEXT,
            total REAL NOT NULL,
            status TEXT DEFAULT 'Processing',
            created_at TEXT DEFAULT (datetime('now')),
            FOREIGN KEY(user_id) REFERENCES users(id)
        )
    ''')
    conn.execute('''
        CREATE TABLE IF NOT EXISTS order_items (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            order_id INTEGER NOT NULL,
            product_id INTEGER,
            product_name TEXT,
            price REAL,
            qty INTEGER,
            FOREIGN KEY(order_id) REFERENCES orders(id)
        )
    ''')
    conn.commit()
    conn.close()

def ensure_admin_user():
    conn = get_db_connection()
    exists = conn.execute("SELECT id FROM users WHERE email = ?", ('admin@gmail.com',)).fetchone()
    if not exists:
        from werkzeug.security import generate_password_hash
        conn.execute(
            "INSERT INTO users (username, email, password) VALUES (?, ?, ?)",
            ('admin', 'admin@gmail.com', generate_password_hash('admin123'))
        )
        conn.commit()
    conn.close()

def seed_demo_orders():
    conn = get_db_connection()
    count = conn.execute('SELECT COUNT(*) FROM orders').fetchone()[0]
    if count == 0:
        admin = conn.execute("SELECT id FROM users WHERE email = ?", ('admin@gmail.com',)).fetchone()
        if admin:
            uid = admin[0]
            conn.execute('''
                INSERT INTO orders (user_id, order_number, name, email, phone, address, city, state, pincode, total, status)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            ''', (uid, 'TN-2026-0001', 'Admin', 'admin@gmail.com', '9000000000',
                  '12 Tech Park', 'Bengaluru', 'Karnataka', '560001', 159800, 'Delivered'))
            o1 = conn.execute('SELECT id FROM orders WHERE order_number = ?', ('TN-2026-0001',)).fetchone()[0]
            conn.executemany('''
                INSERT INTO order_items (order_id, product_id, product_name, price, qty) VALUES (?, ?, ?, ?, ?)
            ''', [(o1, 1, 'iPhone 15 Pro', 134900, 1), (o1, 5, 'Sony WH-1000XM5', 24900, 1)])

            conn.execute('''
                INSERT INTO orders (user_id, order_number, name, email, phone, address, city, state, pincode, total, status)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            ''', (uid, 'TN-2026-0002', 'Admin', 'admin@gmail.com', '9000000000',
                  '12 Tech Park', 'Bengaluru', 'Karnataka', '560001', 114900, 'Shipped'))
            o2 = conn.execute('SELECT id FROM orders WHERE order_number = ?', ('TN-2026-0002',)).fetchone()[0]
            conn.execute('''
                INSERT INTO order_items (order_id, product_id, product_name, price, qty) VALUES (?, ?, ?, ?, ?)
            ''', (o2, 3, 'MacBook Air M3', 114900, 1))
            conn.commit()
    conn.close()

def ensure_products_brand_column():
    conn = get_db_connection()
    cols = [r[1] for r in conn.execute("PRAGMA table_info(products)").fetchall()]
    if 'brand' not in cols:
        conn.execute("ALTER TABLE products ADD COLUMN brand TEXT")
        conn.commit()
    if 'ram_storage' not in cols:
        conn.execute("ALTER TABLE products ADD COLUMN ram_storage TEXT")
        conn.commit()
    # best-effort backfill brand for existing rows
    conn.execute("""
        UPDATE products SET brand = CASE
            WHEN name LIKE 'iPhone%' OR name LIKE 'Apple%' THEN 'Apple'
            WHEN name LIKE 'Samsung%' THEN 'Samsung'
            WHEN name LIKE 'OnePlus%' THEN 'OnePlus'
            WHEN name LIKE 'Google%' OR name LIKE 'Pixel%' THEN 'Google'
            WHEN name LIKE 'Motorola%' THEN 'Motorola'
            WHEN name LIKE 'Vivo%' THEN 'Vivo'
            WHEN name LIKE 'OPPO%' THEN 'OPPO'
            ELSE 'Other' END
        WHERE brand IS NULL
    """)
    conn.commit()
    conn.close()

def seed_smartphones():
    conn = get_db_connection()
    samples = [
        ('Apple iPhone 16 Pro Max', 'Apple', 144900, 159900, '6.9-inch Super Retina XDR, A18 Pro chip, 48MP Fusion camera, titanium build.', 'https://images.unsplash.com/photo-1679318279974-9080212f89f6?w=600&q=80', 35, 5, 1500, 1, 1),
        ('Apple iPhone 16 Plus', 'Apple', 89999, 99999, '6.7-inch OLED, A18 chip, dual 48MP cameras, all-day battery.', 'https://images.unsplash.com/photo-1592750475338-74b7b21085ab?w=600&q=80', 40, 5, 1100, 0, 1),
        ('Apple iPhone 15 Pro', 'Apple', 99999, 109999, '6.1-inch ProMotion, A17 Pro, titanium frame, USB-C.', 'https://images.unsplash.com/photo-1580910051074-3eb694886505?w=600&q=80', 30, 5, 2100, 1, 0),
        ('Samsung Galaxy Z Fold 7', 'Samsung', 174999, 189999, 'Foldable 8-inch AMOLED, Snapdragon 8 Elite, multitasking powerhouse.', 'https://images.unsplash.com/photo-1610945415295-d9bbf067e59c?w=600&q=80', 15, 5, 640, 0, 1),
        ('Samsung Galaxy Z Flip 7', 'Samsung', 109999, 119999, 'Compact foldable, 6.9-inch foldable AMOLED, FlexCam hands-free shots.', 'https://images.unsplash.com/photo-1567581935884-3349723552ca?w=600&q=80', 20, 4, 820, 0, 1),
        ('Samsung Galaxy S24 Ultra', 'Samsung', 109999, 129999, '6.8-inch QHD+ AMOLED, 200MP camera, built-in S Pen, Snapdragon 8 Gen 3.', 'https://images.unsplash.com/photo-1511707171634-5f897ff02aa9?w=600&q=80', 45, 5, 3200, 1, 0),
        ('OnePlus 13R', 'OnePlus', 42999, 49999, '6.78-inch 120Hz AMOLED, Snapdragon 8 Gen 3, 6000mAh battery, 80W charging.', 'https://images.unsplash.com/photo-1574944985540-6f8c3d5f2d3f?w=600&q=80', 50, 4, 980, 0, 1),
        ('OnePlus Nord CE5', 'OnePlus', 24999, 29999, '6.7-inch AMOLED, Dimensity 8200, 5000mAh, 80W SuperVOOC.', 'https://images.unsplash.com/photo-1601784551446-20c9e07cdbdb?w=600&q=80', 60, 4, 1500, 0, 0),
        ('Google Pixel 9a', 'Google', 49999, 59999, '6.3-inch Actua OLED, Google Tensor G4, best-in-class computational photography.', 'https://images.unsplash.com/photo-1598327105666-5b89351aff97?w=600&q=80', 40, 5, 1300, 0, 1),
        ('Motorola Edge 60 Pro', 'Motorola', 29999, 34999, '6.67-inch pOLED 144Hz, Dimensity 8350, 50MP Sony sensor, clean Android.', 'https://images.unsplash.com/photo-1546054454-aa9d2bda341b?w=600&q=80', 35, 4, 760, 0, 0),
        ('Vivo X200 Pro', 'Vivo', 94999, 99999, '6.78-inch LTPO AMOLED, Dimensity 9400, 200MP ZEISS telephoto, 6000mAh.', 'https://images.unsplash.com/photo-1565203421660-0c1d6b8d2c5f?w=600&q=80', 25, 5, 540, 0, 1),
        ('OPPO Find X8 Pro', 'OPPO', 99999, 109999, '6.78-inch LTPO AMOLED, Dimensity 9400, quad-camera Hasselblad system.', 'https://images.unsplash.com/photo-1583511655857-d19b40a7a54e?w=600&q=80', 22, 5, 610, 0, 1),
    ]
    added = 0
    for (name, brand, price, old_price, desc, image, stock, rating, reviews, best, new) in samples:
        exists = conn.execute("SELECT id FROM products WHERE name = ?", (name,)).fetchone()
        if exists:
            continue
        discount = round((old_price - price) / old_price * 100) if old_price else 0
        conn.execute("""
            INSERT INTO products (name, brand, category, description, price, old_price, discount, rating, reviews, image, stock, best_seller, new_arrival)
            VALUES (?, ?, 'smartphones', ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        """, (name, brand, desc, price, old_price, discount, rating, reviews, image, stock, best, new))
        added += 1
    conn.commit()
    conn.close()
    return added

import re as _re

def _norm(s):
    s = (s or '').lower().replace('+', ' plus ')
    return _re.sub(r'[^a-z0-9]', '', s)

def seed_smartphones_batch2():
    conn = get_db_connection()
    samples = [
        ('Samsung Galaxy F70 5G', 'Samsung', 19999, '8GB + 128GB', '6.7-inch AMOLED 120Hz, Dimensity 7300, 50MP OIS camera, 5000mAh battery.', 'https://images.unsplash.com/photo-1610945415295-d9bbf067e59c?w=600&q=80', 40),
        ('Samsung Galaxy F70e 5G', 'Samsung', 14999, '6GB + 128GB', '6.6-inch AMOLED, Dimensity 6100+, 50MP triple camera, slim design.', 'https://images.unsplash.com/photo-1567581935884-3349723552ca?w=600&q=80', 45),
        ('Samsung Galaxy A36 5G', 'Samsung', 32999, '8GB + 256GB', '6.7-inch Super AMOLED 120Hz, Snapdragon 6 Gen 3, OIS camera, IP67.', 'https://images.unsplash.com/photo-1511707171634-5f897ff02aa9?w=600&q=80', 35),
        ('Samsung Galaxy S25 FE 5G', 'Samsung', 74999, '8GB + 256GB', '6.7-inch Dynamic AMOLED 120Hz, Exynos 2400, triple camera, flagship experience.', 'https://images.unsplash.com/photo-1592750475338-74b7b21085ab?w=600&q=80', 20),
        ('HMD Vibe2 5G', 'HMD', 12999, '4GB + 64GB', '6.5-inch HD+ display, Unisoc T760, 50MP camera, clean Android 14.', 'https://images.unsplash.com/photo-1580910051074-3eb694886505?w=600&q=80', 50),
        ('Mivi One 5G', 'Mivi', 9999, '6GB + 128GB', '6.6-inch FHD+ 120Hz, Dimensity 7200, 50MP camera, budget 5G all-rounder.', 'https://images.unsplash.com/photo-1574944985540-6f8c3d5f2d3f?w=600&q=80', 60),
        ('Motorola g37 Power', 'Motorola', 15999, '8GB + 128GB', '6.7-inch pOLED 120Hz, Dimensity 7025, 50MP Sony sensor, huge 6000mAh battery.', 'https://images.unsplash.com/photo-1546054454-aa9d2bda341b?w=600&q=80', 40),
        ('Vivo T5x 5G', 'Vivo', 17999, '8GB + 256GB', '6.72-inch FHD+ 120Hz, Dimensity 7300, 50MP camera, 44W FlashCharge.', 'https://images.unsplash.com/photo-1565203421660-0c1d6b8d2c5f?w=600&q=80', 35),
        ('Google Pixel 11', 'Google', 79999, '12GB + 256GB', '6.3-inch Actua OLED 120Hz, Google Tensor G5, best-in-class computational photography.', 'https://images.unsplash.com/photo-1598327105666-5b89351aff97?w=600&q=80', 25),
        ('LAVA Virat V1 Pro 5G', 'LAVA', 11499, '6GB + 128GB', '6.52-inch HD+ 90Hz, Dimensity 6300, 50MP AI camera, made-in-India 5G.', 'https://images.unsplash.com/photo-1583511655857-d19b40a7a54e?w=600&q=80', 55),
        ('Ai+ Nova 2 5G', 'Ai+', 13999, '6GB + 128GB', '6.6-inch FHD+ 120Hz, Dimensity 7200, 50MP dual camera, premium glass back.', 'https://images.unsplash.com/photo-1601784551446-20c9e07cdbdb?w=600&q=80', 45),
        ('Samsung Galaxy S26 Ultra 5G', 'Samsung', 129999, '12GB + 512GB', '6.9-inch QHD+ AMOLED 120Hz, Snapdragon 8 Elite Gen 5, 200MP camera, S Pen, titanium.', 'https://images.unsplash.com/photo-1679318279974-9080212f89f6?w=600&q=80', 15),
    ]
    existing = {_norm(r['name']) for r in conn.execute("SELECT name FROM products").fetchall()}
    added = 0; skipped = 0
    for (name, brand, price, variant, desc, image, stock) in samples:
        key = _norm(name)
        # duplicate check: normalized full name OR normalized brand+model already present
        if key in existing:
            skipped += 1
            continue
        conn.execute("""
            INSERT INTO products (name, brand, category, description, price, old_price, discount, rating, reviews, image, stock, best_seller, new_arrival, ram_storage)
            VALUES (?, ?, 'smartphones', ?, ?, NULL, 0, 4, 0, ?, ?, 0, 1, ?)
        """, (name, brand, desc, price, image, stock, variant))
        existing.add(key)
        added += 1
    conn.commit()
    conn.close()
    return added, skipped

def seed_smartphones_batch3():
    # NOTE: Prices/specs/stock for these models could NOT be verified from a
    # reliable source, so per requirements we DO NOT fabricate data. Entries with
    # price=None are treated as unverified and skipped. Fill in verified values
    # (price, old_price, variant, description, image, stock) to insert them.
    conn = get_db_connection()
    samples = [
        # (name, brand, price, old_price, variant, description, image, stock)
        ('Realme 16 Pro 5G', 'Realme', None, None, None, None, None, None),
        ('Realme 16 5G', 'Realme', None, None, None, None, None, None),
        ('Realme 16T 5G', 'Realme', None, None, None, None, None, None),
        ('Realme 16x 5G', 'Realme', None, None, None, None, None, None),
        ('Realme C100x', 'Realme', None, None, None, None, None, None),
        ('Realme C100i', 'Realme', None, None, None, None, None, None),
        ('Realme Narzo 100x 5G', 'Realme', None, None, None, None, None, None),
        ('Realme C83 5G', 'Realme', None, None, None, None, None, None),
        ('Redmi 15 5G', 'Redmi', None, None, None, None, None, None),
        ('Redmi 17 5G', 'Redmi', None, None, None, None, None, None),
        ('Redmi Note 15 Pro 5G', 'Redmi', None, None, None, None, None, None),
        ('iQOO Z10 5G', 'iQOO', None, None, None, None, None, None),
        ('iQOO Z10 Lite 5G', 'iQOO', None, None, None, None, None, None),
        ('OPPO A6 5G', 'OPPO', None, None, None, None, None, None),
        ('OPPO A6x 5G', 'OPPO', None, None, None, None, None, None),
        ('OPPO Find X10', 'OPPO', None, None, None, None, None, None),
        ('OPPO Find X10 Pro Max', 'OPPO', None, None, None, None, None, None),
        ('Infinix GT 50 Pro 5G', 'Infinix', None, None, None, None, None, None),
        ('Infinix Smart 20 HD', 'Infinix', None, None, None, None, None, None),
        ('Vivo X500', 'Vivo', None, None, None, None, None, None),
        ('Vivo X500 Pro', 'Vivo', None, None, None, None, None, None),
        ('Vivo X500 Pro Max', 'Vivo', None, None, None, None, None, None),
        ('Vivo X Fold 6', 'Vivo', None, None, None, None, None, None),
        ('Vivo S2 FE', 'Vivo', None, None, None, None, None, None),
        ('Motorola Edge 70 Neo', 'Motorola', None, None, None, None, None, None),
        ('HMD Rise', 'HMD', None, None, None, None, None, None),
        ('Samsung Galaxy A08', 'Samsung', None, None, None, None, None, None),
        ('OnePlus Nord CE6 Lite', 'OnePlus', None, None, None, None, None, None),
        ('Realme Narzo 100 Lite 5G', 'Realme', None, None, None, None, None, None),
    ]
    existing = {_norm(r['name']) for r in conn.execute("SELECT name FROM products").fetchall()}
    added = 0; skipped = 0; unverified = []
    for (name, brand, price, old_price, variant, desc, image, stock) in samples:
        key = _norm(name)
        if key in existing:
            skipped += 1
            continue
        if price is None:
            unverified.append(name)
            continue
        discount = round((old_price - price) / old_price * 100) if old_price else 0
        conn.execute("""
            INSERT INTO products (name, brand, category, description, price, old_price, discount, rating, reviews, image, stock, best_seller, new_arrival, ram_storage)
            VALUES (?, ?, 'smartphones', ?, ?, ?, ?, 4, 0, ?, ?, 0, 1, ?)
        """, (name, brand, desc, price, old_price, discount, image, stock, variant))
        existing.add(key)
        added += 1
    conn.commit()
    conn.close()
    return added, skipped, unverified

BRAND_COLORS = {
    'Apple': '#1d1d1f', 'Samsung': '#1428A0', 'OnePlus': '#EB0029', 'Google': '#4285F4',
    'Motorola': '#5C2D91', 'Vivo': '#415FFF', 'OPPO': '#1a7f37', 'Realme': '#FFC915',
    'Redmi': '#FF6900', 'iQOO': '#0066FF', 'Infinix': '#0066B3', 'HMD': '#111827',
    'Mivi': '#e91e63', 'LAVA': '#d32f2f', 'Ai+': '#00bcd4', 'Other': '#64748b',
}

# Rich detail-page extras (specs + performance) keyed by exact product name.
PRODUCT_EXTRAS = {
    'HMD Vibe2 5G': {
        'specs': [
            ('Processor', 'Unisoc T8200'),
            ('RAM', '4GB'),
            ('Storage', '64GB'),
            ('RAM / Storage Variant', '4GB + 64GB'),
            ('Display Size', '6.75" (17.15 cm) HD+'),
            ('Refresh Rate', 'Unavailable (not verified)'),
            ('Rear Camera', '50MP + 8MP dual camera'),
            ('Front Camera', '8MP'),
            ('Battery', '6000mAh'),
            ('Charging', 'USB Type-C (charging speed not verified)'),
            ('5G Connectivity', 'Yes (5G)'),
            ('Operating System', 'Android 16 (2 years security updates)'),
            ('Colours', 'Unavailable (not verified)'),
        ],
        'performance': [
            ('Gaming Performance', 'Unavailable (not verified)'),
            ('AnTuTu Score', 'Unavailable (not verified)'),
            ('Geekbench Score', 'Unavailable (not verified)'),
            ('Multitasking Performance', 'Basic (4GB RAM)'),
            ('Processor Performance', 'Entry-level 5G (Unisoc T8200)'),
        ],
    },
    'Redmi Note 15 Pro 5G': {
        'specs': [
            ('Processor', 'MediaTek Dimensity 7400-Ultra (4nm)'),
            ('RAM', '8GB / 12GB LPDDR4X'),
            ('Storage', '128GB / 256GB / 512GB'),
            ('Display', '6.83" 1.5K (2772×1280) AMOLED, Gorilla Glass Victus 2'),
            ('Refresh Rate', '120Hz'),
            ('Rear Camera', '200MP OIS main + 8MP ultrawide + 2MP macro'),
            ('Front Camera', '20MP'),
            ('Battery', '6580mAh'),
            ('Charging Speed', '100W HyperCharge'),
        ],
        'performance': [
            ('Gaming Performance', 'Smooth casual to mid-level gaming'),
            ('AnTuTu Score', '~1,200,000 (approx)'),
            ('Geekbench Score', '~1,150 single / ~3,300 multi (approx)'),
            ('Multitasking Performance', 'Smooth with 8–12GB RAM'),
            ('Processor Performance', 'Efficient 4nm octa-core (Dimensity 7400-Ultra)'),
        ],
    },
    'OPPO Reno 14 5G': {
        'specs': [
            ('Processor', 'MediaTek Dimensity 8350 (MT6897)'),
            ('RAM', '8GB / 12GB'),
            ('Storage', '256GB / 512GB'),
            ('RAM / Storage Variant', '8GB + 256GB'),
            ('Display Size', '6.59" (16.74 cm) FHD+ (1256×2760)'),
            ('Refresh Rate', '120Hz'),
            ('Rear Camera', '50MP main (additional lenses not verified)'),
            ('Front Camera', '32MP'),
            ('Battery', '6000mAh'),
            ('Charging Speed', '80W'),
            ('5G Connectivity', 'Yes (5G)'),
            ('Operating System', 'Unavailable (not verified)'),
            ('Colours', 'Unavailable (not verified)'),
        ],
        'performance': [
            ('Gaming Performance', 'Unavailable (not verified)'),
            ('AnTuTu Score', 'Unavailable (not verified)'),
            ('Geekbench Score', 'Unavailable (not verified)'),
            ('Multitasking Performance', 'Good (8–12GB RAM)'),
            ('Processor Performance', 'Upper-mid-range 5G (Dimensity 8350)'),
        ],
    },
    'OnePlus Nord CE5 5G': {
        'specs': [
            ('Processor', 'Unavailable (not verified)'),
            ('RAM', 'Unavailable (not verified)'),
            ('Storage', 'Unavailable (not verified)'),
            ('RAM / Storage Variant', 'Unavailable (not verified)'),
            ('Display Size', 'Unavailable (not verified)'),
            ('Refresh Rate', 'Unavailable (not verified)'),
            ('Rear Camera', 'Unavailable (not verified)'),
            ('Front Camera', 'Unavailable (not verified)'),
            ('Battery', 'Unavailable (not verified)'),
            ('Charging Speed', 'Unavailable (not verified)'),
            ('5G Connectivity', 'Unavailable (not verified)'),
            ('Operating System', 'Unavailable (not verified)'),
            ('Colours', 'Unavailable (not verified)'),
        ],
        'performance': [
            ('Gaming Performance', 'Unavailable (not verified)'),
            ('BGMI / COD Mobile', 'Unavailable (not verified)'),
            ('Multitasking Performance', 'Unavailable (not verified)'),
            ('Camera Performance', 'Unavailable (not verified)'),
            ('Battery Performance', 'Unavailable (not verified)'),
            ('Daily Usage Performance', 'Unavailable (not verified)'),
            ('Processor Details', 'Unavailable (not verified)'),
        ],
    },
    'Motorola G37 Power 5G': {
        'specs': [
            ('Processor', 'Unavailable (not verified)'),
            ('RAM', 'Unavailable (not verified)'),
            ('Storage', 'Unavailable (not verified)'),
            ('RAM / Storage Variant', 'Unavailable (not verified)'),
            ('Display Size', 'Unavailable (not verified)'),
            ('Refresh Rate', 'Unavailable (not verified)'),
            ('Rear Camera', 'Unavailable (not verified)'),
            ('Front Camera', 'Unavailable (not verified)'),
            ('Battery', 'Unavailable (not verified)'),
            ('Charging Speed', 'Unavailable (not verified)'),
            ('5G Connectivity', 'Unavailable (not verified)'),
            ('Operating System', 'Unavailable (not verified)'),
            ('Colours', 'Unavailable (not verified)'),
        ],
        'performance': [
            ('Gaming Performance', 'Unavailable (not verified)'),
            ('AnTuTu Score', 'Unavailable (not verified)'),
            ('Geekbench Score', 'Unavailable (not verified)'),
            ('Multitasking Performance', 'Unavailable (not verified)'),
            ('Processor Performance', 'Unavailable (not verified)'),
        ],
    },
}

# ===== Laptop catalogue (18 models) =====
LAPTOPS = [
 ('HP 15 Ryzen 5','HP',42990,49999,'AMD Ryzen 5 7520U (Zen2, 4nm)','8GB LPDDR5','512GB SSD','Integrated Radeon 610M (2GB shared)','15.6" FHD (1920×1080)','60Hz','41Wh (up to 7 hrs)','Windows 11 Home','1.59 kg','Casual gaming (low settings)','Good for everyday multitasking','Good for Python/Java/web dev','1080p editing (basic)'),
 ('HP Victus 15','HP',58990,69999,'Intel Core i5-12450H (12th gen)','8GB DDR4','512GB SSD','NVIDIA RTX 2050 4GB GDDR6','15.6" FHD 144Hz','144Hz','52Wh (up to 6 hrs)','Windows 11 Home','2.29 kg','Solid 1080p gaming (RTX 2050)','Strong multitasking','Excellent for coding','1080p/1440p editing'),
 ('HP OmniBook 3','HP',46990,54999,'Intel Core i5-1335U (13th gen)','16GB LPDDR4X','512GB SSD','Integrated Intel Iris Xe','14" FHD IPS','60Hz','51Wh (up to 8 hrs)','Windows 11 Home','1.4 kg','Light gaming only','Very good multitasking','Great for coding','1080p editing'),
 ('Dell 15 D15260','Dell',39990,46999,'Intel Core i5-1355U (13th gen)','8GB DDR4','512GB SSD','Integrated Intel Iris Xe','15.6" FHD 120Hz','120Hz','41Wh (up to 6 hrs)','Windows 11 Home','1.65 kg','Light gaming','Good multitasking','Good for coding','1080p editing'),
 ('Dell Inspiron 15','Dell',44990,52999,'Intel Core i5-1334U (13th gen)','16GB DDR4','512GB SSD','Integrated Intel UHD','15.6" FHD','60Hz','54Wh (up to 7 hrs)','Windows 11 Home','1.8 kg','Light gaming','Very good multitasking','Great for coding','1080p editing'),
 ('Dell Alienware 16 Aurora','Dell',189990,219999,'Intel Core i7-13650HX (13th gen)','16GB DDR5','1TB SSD','NVIDIA RTX 4060 8GB GDDR6','16" QHD+ 240Hz','240Hz','90Wh (up to 5 hrs)','Windows 11 Home','2.6 kg','High-end 1440p gaming (RTX 4060)','Excellent multitasking','Excellent for coding','4K/1440p editing'),
 ('Lenovo IdeaPad Slim 3','Lenovo',38990,45999,'AMD Ryzen 5 5500U','8GB DDR4','256GB SSD','Integrated Radeon Graphics','15.6" FHD TN','60Hz','45Wh (up to 6 hrs)','Windows 11 Home','1.62 kg','Light gaming','Good multitasking','Good for coding','1080p editing'),
 ('Lenovo LOQ 15','Lenovo',84990,99999,'Intel Core i5-12450H (12th gen)','16GB DDR5','512GB SSD','NVIDIA RTX 3050 6GB GDDR6','15.6" FHD 144Hz','144Hz','60Wh (up to 5 hrs)','Windows 11 Home','2.38 kg','Strong 1080p gaming (RTX 3050)','Strong multitasking','Excellent for coding','1080p/1440p editing'),
 ('Lenovo Legion 5','Lenovo',119990,139999,'AMD Ryzen 7 7745HX (Zen4)','16GB DDR5','1TB SSD','NVIDIA RTX 4060 8GB GDDR6','16" WQXGA 165Hz','165Hz','80Wh (up to 6 hrs)','Windows 11 Home','2.4 kg','High-end 1440p gaming (RTX 4060)','Excellent multitasking','Excellent for coding','4K/1440p editing'),
 ('ASUS Vivobook 16','ASUS',52990,62999,'Intel Core i5-13420H (13th gen)','16GB DDR4','512GB SSD','Integrated Intel UHD','16" FHD 120Hz','120Hz','50Wh (up to 7 hrs)','Windows 11 Home','1.8 kg','Light gaming','Very good multitasking','Great for coding','1080p editing'),
 ('ASUS TUF F16','ASUS',109990,129999,'Intel Core i7-13620H (13th gen)','16GB DDR5','1TB SSD','NVIDIA RTX 4050 6GB GDDR6','16" FHD+ 165Hz','165Hz','90Wh (up to 6 hrs)','Windows 11 Home','2.5 kg','Strong 1080p gaming (RTX 4050)','Excellent multitasking','Excellent for coding','1440p editing'),
 ('ASUS ROG Strix G16','ASUS',164990,189999,'Intel Core i9-13980HX (13th gen)','32GB DDR5','1TB SSD','NVIDIA RTX 4070 8GB GDDR6','16" QHD+ 240Hz','240Hz','90Wh (up to 5 hrs)','Windows 11 Home','2.5 kg','Enthusiast 1440p gaming (RTX 4070)','Outstanding multitasking','Outstanding for coding','4K editing'),
 ('Acer Aspire Lite','Acer',29990,36999,'Intel Core i3-1215U (12th gen)','8GB DDR4','256GB SSD','Integrated Intel UHD','15.6" FHD','60Hz','37Wh (up to 5 hrs)','Windows 11 Home','1.78 kg','Light gaming','Basic multitasking','Good for coding','1080p editing'),
 ('Acer Nitro V','Acer',69990,84999,'Intel Core i5-13420H (13th gen)','16GB DDR5','512GB SSD','NVIDIA RTX 4050 6GB GDDR6','15.6" FHD 144Hz','144Hz','57Wh (up to 5 hrs)','Windows 11 Home','2.4 kg','Strong 1080p gaming (RTX 4050)','Strong multitasking','Excellent for coding','1080p/1440p editing'),
 ('Acer Predator Helios Neo 16','Acer',149990,174999,'Intel Core i7-13700HX (13th gen)','16GB DDR5','1TB SSD','NVIDIA RTX 4060 8GB GDDR6','16" WQXGA 165Hz','165Hz','90Wh (up to 5 hrs)','Windows 11 Home','2.6 kg','High-end 1440p gaming (RTX 4060)','Excellent multitasking','Excellent for coding','4K/1440p editing'),
 ('MSI Modern 15','MSI',49990,58999,'Intel Core i5-1335U (13th gen)','16GB LPDDR4X','512GB SSD','Integrated Intel Iris Xe','15.6" FHD IPS','60Hz','52Wh (up to 7 hrs)','Windows 11 Home','1.7 kg','Light gaming','Very good multitasking','Great for coding','1080p editing'),
 ('Samsung Galaxy Book5','Samsung',74990,89999,'Intel Core Ultra 5 125H (Meteor Lake)','16GB LPDDR5X','512GB SSD','Integrated Intel Arc','15.6" FHD AMOLED 120Hz','120Hz','54Wh (up to 8 hrs)','Windows 11 Home','1.55 kg','Light gaming','Excellent multitasking','Excellent for coding','1440p editing'),
 ('Apple MacBook Air M5','Apple',99990,109999,'Apple M5 (10-core CPU)','16GB Unified','512GB SSD','Apple M5 GPU (8-core)','13.6" Liquid Retina (2560×1664)','60Hz','52.6Wh (up to 15 hrs)','macOS','1.24 kg','Light gaming (macOS)','Excellent multitasking','Excellent for coding','4K editing (Final Cut)'),
]
for _l in LAPTOPS:
    _n,_b,_p,_o,_cpu,_ram,_ssd,_gpu,_disp,_ref,_bat,_os,_wt,_game,_multi,_code,_vid = _l
    PRODUCT_EXTRAS[_n] = {
        'specs': [
            ('Brand', _b), ('Processor', _cpu), ('RAM', _ram), ('Storage', _ssd),
            ('Graphics', _gpu), ('Display', _disp), ('Refresh Rate', _ref),
            ('Battery', _bat), ('Operating System', _os), ('Weight', _wt),
        ],
        'performance': [
            ('CPU Performance', _cpu), ('GPU Performance', _gpu),
            ('Gaming Suitability', _game), ('Programming Suitability', _code),
            ('Video Editing Suitability', _vid), ('Multitasking Capability', _multi),
            ('Battery Performance', _bat),
        ],
    }

def seed_laptops():
    conn = get_db_connection()
    for (_n,_b,_p,_o,_cpu,_ram,_ssd,_gpu,_disp,_ref,_bat,_os,_wt,_game,_multi,_code,_vid) in LAPTOPS:
        exists = conn.execute("SELECT id FROM products WHERE name = ?", (_n,)).fetchone()
        if exists:
            continue
        disc = round((_o - _p) / _o * 100) if _o else 0
        conn.execute("""
            INSERT INTO products (name, brand, category, description, price, old_price, discount, rating, reviews, image, stock, best_seller, new_arrival, ram_storage)
            VALUES (?, ?, 'laptops', ?, ?, ?, ?, 4, 0, NULL, 20, 0, 1, ?)
        """, (_n, _b, f'{_cpu} | {_ram} | {_ssd} | {_gpu} | {_disp}', _p, _o, disc, _ram + ' + ' + _ssd))
    conn.commit()
    conn.close()

def default_extras(category):
    U = 'Unavailable (not verified)'
    specs_map = {
        'smartphones': ['Processor','RAM','Internal Storage','Display Size','Display Type','Refresh Rate','Rear Camera','Front Camera','Battery Capacity','Charging Speed','Operating System','5G Support'],
        'laptops': ['Processor','RAM','SSD Storage','Graphics Card','Display Size','Resolution','Refresh Rate','Battery','Operating System','Weight'],
        'headphones': ['Driver Size','Battery Life','Bluetooth Version','Noise Cancellation','Microphone','Charging Time'],
        'smart-watches': ['Display','Battery Life','Health Monitoring','Water Resistance','Bluetooth','GPS','Compatible Devices'],
    }
    perf_map = {
        'smartphones': ['Performance Highlights','Key Features','Gaming Performance','Battery Performance','Camera Performance','Display Quality'],
        'laptops': ['Performance Highlights','Key Features','Gaming Performance','Battery Performance','Display Quality'],
        'headphones': ['Performance Highlights','Key Features','Battery Performance','Sound Quality'],
        'smart-watches': ['Performance Highlights','Key Features','Battery Performance','Display Quality'],
    }
    keys = specs_map.get(category, ['Processor','RAM','Storage','Display','Battery','Operating System'])
    pkeys = perf_map.get(category, ['Performance Highlights','Key Features','Battery Performance'])
    return {'specs': [(k, U) for k in keys], 'performance': [(k, U) for k in pkeys]}

LAPTOPS2 = [
 ('HP Pavilion 15','HP',52990,59999,'Intel Core i5-1335U (13th gen)','16GB DDR4','512GB SSD','Integrated Intel Iris Xe','15.6" FHD 250-nit','60Hz','41Wh (up to 7 hrs)','Windows 11 Home','1.7 kg','Light gaming','Very good multitasking','Great for coding','1080p editing'),
 ('HP Pavilion Plus 14','HP',74990,84999,'Intel Core i5-13500H (13th gen)','16GB LPDDR4X','1TB SSD','Integrated Intel Iris Xe','14" 2.8K OLED 90Hz','90Hz','66Wh (up to 8 hrs)','Windows 11 Home','1.4 kg','Light gaming','Excellent multitasking','Excellent for coding','1440p editing'),
 ('HP Envy x360','HP',79990,94999,'AMD Ryzen 7 7730U','16GB LPDDR4X','1TB SSD','Integrated Radeon Graphics','14" FHD touch 360°','60Hz','59Wh (up to 9 hrs)','Windows 11 Home','1.35 kg','Light gaming','Excellent multitasking','Great for coding','1080p editing'),
 ('HP OMEN Gaming 16','HP',124990,144999,'Intel Core i7-13620H (13th gen)','16GB DDR5','1TB SSD','NVIDIA RTX 4060 8GB GDDR6','16" QHD 165Hz','165Hz','83Wh (up to 5 hrs)','Windows 11 Home','2.3 kg','High-end 1440p gaming (RTX 4060)','Excellent multitasking','Excellent for coding','4K/1440p editing'),
 ('Dell Vostro 3520','Dell',42990,49999,'Intel Core i5-1235U (12th gen)','16GB DDR4','512GB SSD','Integrated Intel UHD','15.6" FHD 120Hz','120Hz','41Wh (up to 6 hrs)','Windows 11 Home','1.8 kg','Light gaming','Good multitasking','Good for coding','1080p editing'),
 ('Dell G15 Gaming','Dell',89990,104999,'Intel Core i7-13650HX (13th gen)','16GB DDR5','1TB SSD','NVIDIA RTX 4060 8GB GDDR6','15.6" FHD 165Hz','165Hz','86Wh (up to 6 hrs)','Windows 11 Home','2.5 kg','High-end 1080p gaming (RTX 4060)','Excellent multitasking','Excellent for coding','1440p editing'),
 ('Lenovo IdeaPad Slim 5','Lenovo',58990,68999,'Intel Core i5-13500H (13th gen)','16GB LPDDR5','512GB SSD','Integrated Intel Iris Xe','14" 2.8K OLED 90Hz','90Hz','56Wh (up to 8 hrs)','Windows 11 Home','1.4 kg','Light gaming','Excellent multitasking','Great for coding','1440p editing'),
 ('Lenovo Yoga Slim 7','Lenovo',84990,99999,'AMD Ryzen 7 7840HS','16GB LPDDR5X','1TB SSD','Integrated Radeon 780M','14" 2.8K OLED 90Hz','90Hz','65Wh (up to 9 hrs)','Windows 11 Home','1.28 kg','Light gaming','Excellent multitasking','Excellent for coding','1440p editing'),
 ('Lenovo LOQ Gaming','Lenovo',84990,99999,'Intel Core i5-12450H (12th gen)','16GB DDR5','512GB SSD','NVIDIA RTX 3050 6GB GDDR6','15.6" FHD 144Hz','144Hz','60Wh (up to 5 hrs)','Windows 11 Home','2.38 kg','Strong 1080p gaming (RTX 3050)','Strong multitasking','Excellent for coding','1080p/1440p editing'),
 ('ASUS Vivobook 15','ASUS',46990,54999,'Intel Core i5-1335U (13th gen)','16GB DDR4','512GB SSD','Integrated Intel Iris Xe','15.6" FHD 120Hz','120Hz','50Wh (up to 7 hrs)','Windows 11 Home','1.8 kg','Light gaming','Very good multitasking','Great for coding','1080p editing'),
 ('ASUS Vivobook S 14','ASUS',64990,74999,'Intel Core i5-13500H (13th gen)','16GB LPDDR4X','1TB SSD','Integrated Intel Iris Xe','14" 2.8K OLED 90Hz','90Hz','70Wh (up to 8 hrs)','Windows 11 Home','1.3 kg','Light gaming','Excellent multitasking','Great for coding','1440p editing'),
 ('ASUS Zenbook 14 OLED','ASUS',94990,109999,'Intel Core i7-13700H (13th gen)','16GB LPDDR5','1TB SSD','Integrated Intel Iris Xe','14" 2.8K OLED 90Hz','90Hz','75Wh (up to 9 hrs)','Windows 11 Home','1.3 kg','Light gaming','Excellent multitasking','Excellent for coding','1440p editing'),
 ('ASUS TUF Gaming F15','ASUS',99990,119999,'Intel Core i7-13620H (13th gen)','16GB DDR5','1TB SSD','NVIDIA RTX 4050 6GB GDDR6','15.6" FHD 144Hz','144Hz','90Wh (up to 6 hrs)','Windows 11 Home','2.2 kg','Strong 1080p gaming (RTX 4050)','Excellent multitasking','Excellent for coding','1440p editing'),
 ('Acer Aspire 7','Acer',58990,68999,'Intel Core i5-13420H (13th gen)','16GB DDR5','512GB SSD','NVIDIA RTX 2050 4GB GDDR6','15.6" FHD 100% sRGB','60Hz','50Wh (up to 6 hrs)','Windows 11 Home','2.1 kg','Moderate 1080p gaming (RTX 2050)','Good multitasking','Good for coding','1080p editing'),
]
for _l in LAPTOPS2:
    _n,_b,_p,_o,_cpu,_ram,_ssd,_gpu,_disp,_ref,_bat,_os,_wt,_game,_multi,_code,_vid = _l
    PRODUCT_EXTRAS[_n] = {
        'specs': [('Brand',_b),('Processor',_cpu),('RAM',_ram),('Storage',_ssd),('Graphics',_gpu),('Display',_disp),('Refresh Rate',_ref),('Battery',_bat),('Operating System',_os),('Weight',_wt)],
        'performance': [('CPU Performance',_cpu),('GPU Performance',_gpu),('Gaming Suitability',_game),('Programming Suitability',_code),('Video Editing Suitability',_vid),('Multitasking Capability',_multi),('Battery Performance',_bat)],
    }

def seed_laptops2():
    conn = get_db_connection()
    for (_n,_b,_p,_o,_cpu,_ram,_ssd,_gpu,_disp,_ref,_bat,_os,_wt,_game,_multi,_code,_vid) in LAPTOPS2:
        if conn.execute("SELECT id FROM products WHERE name = ?", (_n,)).fetchone():
            continue
        disc = round((_o - _p) / _o * 100) if _o else 0
        conn.execute("""
            INSERT INTO products (name, brand, category, description, price, old_price, discount, rating, reviews, image, stock, best_seller, new_arrival, ram_storage)
            VALUES (?, ?, 'laptops', ?, ?, ?, ?, 4, 0, NULL, 20, 0, 1, ?)
        """, (_n, _b, f'{_cpu} | {_ram} | {_ssd} | {_gpu} | {_disp}', _p, _o, disc, _ram + ' + ' + _ssd))
    conn.commit()
    conn.close()

HEADPHONES = [
 ('Bose QuietComfort Ultra','Bose',34999,39999,'35mm','Up to 24 hrs','Bluetooth 5.3','Yes (ANC)','Yes (mic)','USB-C (~3 hrs)','Over-ear ANC headphones with immersive audio.'),
 ('Bose QuietComfort SE','Bose',24999,29999,'35mm','Up to 24 hrs','Bluetooth 5.1','Yes (ANC)','Yes (mic)','USB-C (~3 hrs)','Comfortable ANC over-ear headphones.'),
 ('Sennheiser Momentum 4','Sennheiser',19999,24999,'42mm','Up to 60 hrs','Bluetooth 5.2','Yes (ANC)','Yes (mic)','USB-C (~2 hrs)','Audiophile-grade wireless ANC headphones.'),
 ('Sennheiser Accent Plus','Sennheiser',8999,11999,'40mm','Up to 50 hrs','Bluetooth 5.2','Yes (ANC)','Yes (mic)','USB-C (~2 hrs)','Wireless ANC over-ear headphones.'),
 ('JBL Tour One M3','JBL',19999,22999,'40mm','Up to 50 hrs','Bluetooth 5.3','Yes (ANC)','Yes (mic)','USB-C (~2 hrs)','Premium ANC headphones with spatial audio.'),
 ('JBL Tune 770NC','JBL',8999,10999,'40mm','Up to 70 hrs','Bluetooth 5.3','Yes (ANC)','Yes (mic)','USB-C (~2 hrs)','Wireless ANC over-ear headphones.'),
 ('JBL Live 660NC','JBL',11999,14999,'40mm','Up to 50 hrs','Bluetooth 5.0','Yes (ANC)','Yes (mic)','USB-C (~2 hrs)','Comfortable ANC headphones.'),
 ('Sony WH-CH720N','Sony',9999,12999,'30mm','Up to 35 hrs','Bluetooth 5.2','Yes (ANC)','Yes (mic)','USB-C (~3.5 hrs)','Lightweight ANC over-ear headphones.'),
 ('Sony WF-1000XM5','Sony',19999,24999,'Dynamic 8.4mm','Up to 24 hrs (case)','Bluetooth 5.3','Yes (ANC)','Yes (mic)','USB-C (~2 hrs)','Flagship ANC true wireless earbuds.'),
 ('Apple AirPods Pro 2','Apple',19900,24900,'Custom 11mm','Up to 30 hrs (case)','Bluetooth 5.3','Yes (ANC)','Yes (mic)','Lightning/USB-C (~1 hr)','Premium ANC earbuds with spatial audio.'),
 ('Apple AirPods 4','Apple',12900,14900,'Custom','Up to 30 hrs (case)','Bluetooth 5.3','No (ANC on Pro)','Yes (mic)','USB-C (~1 hr)','Comfortable open-fit earbuds.'),
 ('Samsung Galaxy Buds3 Pro','Samsung',17999,19999,'Two-way 6.3+10.5mm','Up to 30 hrs (case)','Bluetooth 5.4','Yes (ANC)','Yes (mic)','USB-C (~1.5 hrs)','Premium ANC earbuds with 24-bit audio.'),
 ('Samsung Galaxy Buds3','Samsung',9999,11999,'11mm','Up to 30 hrs (case)','Bluetooth 5.4','Yes (ANC)','Yes (mic)','USB-C (~1.5 hrs)','Wireless earbuds with ANC.'),
 ('OnePlus Buds Pro 3','OnePlus',11999,13999,'11+6mm','Up to 43 hrs (case)','Bluetooth 5.4','Yes (ANC)','Yes (mic)','USB-C (~1.5 hrs)','Premium ANC earbuds with LHDC.'),
 ('OnePlus Nord Buds 3 Pro','OnePlus',2999,3499,'13mm','Up to 49 hrs (case)','Bluetooth 5.4','Yes (ANC)','Yes (mic)','USB-C (~1.5 hrs)','Budget ANC earbuds.'),
 ('Realme Buds Air 7','Realme',2499,2999,'13mm','Up to 40 hrs (case)','Bluetooth 5.4','Yes (ANC)','Yes (mic)','USB-C (~1.5 hrs)','ANC TWS earbuds.'),
 ('Realme Buds Wireless 5','Realme',1499,1799,'13.4mm','Up to 20 hrs','Bluetooth 5.4','No','Yes (mic)','USB-C (~1.5 hrs)','Neckband wireless earphones.'),
 ('Nothing Ear (a)','Nothing',7999,8999,'11mm','Up to 24.5 hrs (case)','Bluetooth 5.3','Yes (ANC)','Yes (mic)','USB-C (~1 hr)','Design-forward ANC earbuds.'),
 ('Nothing Ear 3','Nothing',11999,12999,'11mm','Up to 40 hrs (case)','Bluetooth 5.3','Yes (ANC)','Yes (mic)','USB-C (~1 hr)','Premium ANC earbuds.'),
 ('Sennheiser HD 560S','Sennheiser',12990,14990,'38mm','Wired','Wired','No','Yes (mic)','Wired','Open-back audiophile headphones.'),
 ('Audio-Technica ATH-M50x','Audio-Technica',15990,17990,'45mm','Wired','Wired','No','Yes (mic)','Wired','Professional studio monitor headphones.'),
 ('JBL Quantum 350','JBL',6999,8999,'40mm','Up to 24 hrs','Bluetooth 5.0 + 2.4GHz','No','Yes (mic)','USB-C (~2 hrs)','Wireless gaming headset.'),
 ('Razer Kraken V4','Razer',17999,19999,'50mm','Up to 70 hrs','Bluetooth 5.2 + 2.4GHz','No','Yes (mic)','USB-C (~2 hrs)','Premium gaming headset with RGB.'),
 ('Logitech G435','Logitech',8999,9999,'40mm','Up to 18 hrs','Bluetooth 5.2 + 2.4GHz','No','Yes (mic)','USB-C (~2 hrs)','Lightweight wireless gaming headset.'),
 ('boAt Rockerz 550','boAt',3999,4999,'40mm','Up to 20 hrs','Bluetooth 5.0','No','Yes (mic)','Micro-USB (~2 hrs)','Wireless over-ear headphones.'),
 ('boAt Nirvanaa','boAt',2999,3999,'40mm','Up to 65 hrs','Bluetooth 5.0','Yes (ANC)','Yes (mic)','USB-C (~2 hrs)','Budget ANC over-ear headphones.'),
 ('Noise Two','Noise',1999,2999,'40mm','Up to 100 hrs','Bluetooth 5.0','No','Yes (mic)','Micro-USB (~2 hrs)','Long-battery wireless headphones.'),
 ('Sony ULT Wear','Sony',19999,22999,'40mm','Up to 30 hrs','Bluetooth 5.2','Yes (ANC)','Yes (mic)','USB-C (~3 hrs)','Bass-focused ANC headphones.'),
 ('JBL Tune 520BT','JBL',3999,4999,'32mm','Up to 57 hrs','Bluetooth 5.3','No','Yes (mic)','USB-C (~2 hrs)','Wireless on-ear headphones.'),
 ('Marshall Major V','Marshall',9999,11999,'40mm','Up to 100 hrs','Bluetooth 5.3','No','Yes (mic)','USB-C (~2 hrs)','Iconic design wireless headphones.'),
]
for _h in HEADPHONES:
    _n,_b,_p,_o,_drv,_bat,_bt,_anc,_mic,_chg,_desc = _h
    PRODUCT_EXTRAS[_n] = {
        'specs': [('Brand',_b),('Driver Size',_drv),('Battery Life',_bat),('Bluetooth',_bt),('Noise Cancellation',_anc),('Microphone',_mic),('Charging Time',_chg)],
        'performance': [('Sound Quality',_desc),('Battery Performance',_bat),('Connectivity',_bt),('Noise Cancellation',_anc)],
    }

def seed_headphones():
    conn = get_db_connection()
    for (_n,_b,_p,_o,_drv,_bat,_bt,_anc,_mic,_chg,_desc) in HEADPHONES:
        if conn.execute("SELECT id FROM products WHERE name = ?", (_n,)).fetchone():
            continue
        disc = round((_o - _p) / _o * 100) if _o else 0
        conn.execute("""
            INSERT INTO products (name, brand, category, description, price, old_price, discount, rating, reviews, image, stock, best_seller, new_arrival, ram_storage)
            VALUES (?, ?, 'headphones', ?, ?, ?, ?, 4, 0, NULL, 25, 0, 1, ?)
        """, (_n, _b, _desc, _p, _o, disc, _drv + ' | ' + _bat))
    conn.commit()
    conn.close()

SMARTWATCHES = [
 ('Apple Watch SE 3','Apple',32900,37900,'1.75" Retina OLED','Up to 18 hrs','Bluetooth 5.3','Yes (GPS)','Yes','Yes','Yes','50m (WR50)','100+ workout modes','Affordable Apple Watch with health tracking.'),
 ('Apple Watch Ultra 3','Apple',89900,99900,'1.96" LTPO OLED','Up to 42 hrs','Bluetooth 5.3','Yes (dual GPS)','Yes','Yes','Yes','100m (WR100)','100+ modes','Rugged premium adventure smartwatch.'),
 ('Samsung Galaxy Watch8','Samsung',24999,29999,'1.47" Super AMOLED','Up to 40 hrs','Bluetooth 5.3','Yes (GPS)','Yes','Yes','Yes','5ATM + IP68','100+ modes','Wear OS flagship with Galaxy AI.'),
 ('Samsung Galaxy Watch8 Classic','Samsung',33999,39999,'1.47" Super AMOLED','Up to 40 hrs','Bluetooth 5.3','Yes (GPS)','Yes','Yes','Yes','5ATM + IP68','100+ modes','Premium rotating-bezel smartwatch.'),
 ('Samsung Galaxy Watch FE','Samsung',19999,24999,'1.2" Super AMOLED','Up to 40 hrs','Bluetooth 5.0','Yes (GPS)','Yes','Yes','Yes','5ATM + IP68','90+ modes','Value flagship with health suite.'),
 ('Noise ColorFit Pro 6','Noise',2499,3499,'1.85" AMOLED','Up to 7 days','Bluetooth 5.3','No','Yes','Yes','Yes','IP68','60+ modes','Big AMOLED smartwatch with calling.'),
 ('Noise Vision 2','Noise',1999,2999,'1.78" AMOLED','Up to 7 days','Bluetooth 5.1','No','Yes','Yes','Yes','IP67','50+ modes','Affordable AMOLED smartwatch.'),
 ('Noise X Call','Noise',1499,2499,'1.69" LCD','Up to 7 days','Bluetooth 5.1','No','Yes','Yes','Yes','IP67','40+ modes','Budget calling smartwatch.'),
 ('boAt Wave Call 3','boAt',1299,1999,'1.83" LCD','Up to 7 days','Bluetooth 5.3','No','Yes','Yes','Yes','IP68','60+ modes','Budget HD display smartwatch.'),
 ('boAt Xtend','boAt',1499,2499,'1.69" LCD','Up to 7 days','Bluetooth 5.0','No','Yes','Yes','Yes','IP67','50+ modes','Alexa-enabled smartwatch.'),
 ('boAt Lunar','boAt',999,1999,'1.28" LCD','Up to 7 days','Bluetooth 5.0','No','Yes','No','Yes','IP67','30+ modes','Ultra-budget smartwatch.'),
 ('Amazfit Balance 2','Amazfit',18999,22999,'1.5" AMOLED','Up to 10 days','Bluetooth 5.2','Yes (GPS)','Yes','Yes','Yes','5ATM','150+ modes','Premium dual-band GPS smartwatch.'),
 ('Amazfit Active 2','Amazfit',11999,14999,'1.32" AMOLED','Up to 10 days','Bluetooth 5.2','Yes (GPS)','Yes','Yes','Yes','5ATM','160+ modes','Fitness smartwatch with Alexa.'),
 ('Amazfit Bip 6','Amazfit',4999,6999,'1.97" AMOLED','Up to 14 days','Bluetooth 5.2','Yes (GPS)','Yes','Yes','Yes','5ATM','140+ modes','Big-screen budget smartwatch.'),
 ('Garmin Forerunner 265','Garmin',44999,49999,'1.3" AMOLED','Up to 13 days','Bluetooth 5.0','Yes (multi-GNSS)','Yes','Yes','Yes','5ATM','30+ sports','Premium running GPS smartwatch.'),
 ('Garmin Venu 4','Garmin',49999,54999,'1.4" AMOLED','Up to 10 days','Bluetooth 5.0','Yes (GPS)','Yes','Yes','Yes','5ATM','30+ sports','Health-focused AMOLED smartwatch.'),
 ('Garmin Instinct 3','Garmin',39999,44999,'1.1" MIP','Up to 21 days','Bluetooth 5.0','Yes (multi-GNSS)','Yes','Yes','Yes','10ATM','30+ sports','Rugged solar GPS smartwatch.'),
 ('Fastrack Reflex 3','Fastrack',1499,2499,'1.2" LCD','Up to 7 days','Bluetooth 5.1','No','Yes','Yes','Yes','IP68','50+ modes','Affordable calling smartwatch.'),
 ('Fastrack Astor','Fastrack',2499,3499,'1.39" AMOLED','Up to 7 days','Bluetooth 5.3','No','Yes','Yes','Yes','IP68','60+ modes','Stylish AMOLED smartwatch.'),
 ('Fire-Boltt Visionary','Fire-Boltt',2999,4999,'1.78" AMOLED','Up to 7 days','Bluetooth 5.3','No','Yes','Yes','Yes','IP68','60+ modes','AMOLED calling smartwatch.'),
 ('Fire-Boltt Phoenix','Fire-Boltt',1799,2999,'1.3" LCD','Up to 7 days','Bluetooth 5.2','No','Yes','Yes','Yes','IP67','50+ modes','Budget smartwatch with calling.'),
 ('CMF Watch Pro 2','CMF',5999,7999,'1.96" AMOLED','Up to 11 days','Bluetooth 5.2','Yes (GPS)','Yes','Yes','Yes','5ATM','110+ modes','Big AMOLED smartwatch with GPS.'),
 ('CMF Watch','CMF',3499,4999,'1.96" LCD','Up to 14 days','Bluetooth 5.0','No','Yes','Yes','Yes','IP68','100+ modes','Value smartwatch with big display.'),
 ('Redmi Watch 6','Redmi',4999,5999,'2.07" AMOLED','Up to 12 days','Bluetooth 5.3','Yes (GPS)','Yes','Yes','Yes','5ATM','150+ modes','Big AMOLED smartwatch with GPS.'),
 ('Redmi Watch 5 Lite','Redmi',2999,3999,'1.96" LCD','Up to 12 days','Bluetooth 5.3','No','Yes','Yes','Yes','5ATM','140+ modes','Budget big-screen smartwatch.'),
 ('Redmi Watch 5 Active','Redmi',1499,2499,'1.8" LCD','Up to 7 days','Bluetooth 5.3','No','Yes','Yes','Yes','IP68','50+ modes','Entry-level smartwatch.'),
 ('Samsung Galaxy Fit3','Samsung',4999,5999,'1.6" AMOLED','Up to 13 days','Bluetooth 5.3','No','Yes','Yes','Yes','5ATM','100+ modes','Slim fitness band with AMOLED.'),
 ('Amazfit Active','Amazfit',9999,12999,'1.75" AMOLED','Up to 14 days','Bluetooth 5.2','Yes (GPS)','Yes','Yes','Yes','5ATM','150+ modes','Affordable GPS smartwatch.'),
 ('Noise ColorFit Pulse 2','Noise',1799,2499,'1.8" LCD','Up to 7 days','Bluetooth 5.1','No','Yes','Yes','Yes','IP67','50+ modes','Budget smartwatch with calling.'),
]
for _s in SMARTWATCHES:
    _n,_b,_p,_o,_disp,_bat,_bt,_gps,_hr,_spo2,_sleep,_wr,_sports,_desc = _s
    PRODUCT_EXTRAS[_n] = {
        'specs': [('Brand',_b),('Display',_disp),('Battery',_bat),('Bluetooth',_bt),('GPS',_gps),('Heart Rate',_hr),('SpO2',_spo2),('Sleep Tracking',_sleep),('Water Resistance',_wr),('Sports Modes',_sports)],
        'performance': [('Display Quality',_disp),('Battery Performance',_bat),('Health Tracking',_hr + ' / SpO2 / Sleep'),('Connectivity',_bt)],
    }

def seed_smartwatches():
    conn = get_db_connection()
    for (_n,_b,_p,_o,_disp,_bat,_bt,_gps,_hr,_spo2,_sleep,_wr,_sports,_desc) in SMARTWATCHES:
        if conn.execute("SELECT id FROM products WHERE name = ?", (_n,)).fetchone():
            continue
        disc = round((_o - _p) / _o * 100) if _o else 0
        conn.execute("""
            INSERT INTO products (name, brand, category, description, price, old_price, discount, rating, reviews, image, stock, best_seller, new_arrival, ram_storage)
            VALUES (?, ?, 'smart-watches', ?, ?, ?, ?, 4, 0, NULL, 25, 0, 1, ?)
        """, (_n, _b, _desc, _p, _o, disc, _disp + ' | ' + _bat))
    conn.commit()
    conn.close()

SMARTPHONES2 = [
 ('Samsung Galaxy S25 Ultra','Samsung',129999,139999,'Snapdragon 8 Elite','12GB','256GB','6.9" QHD+ AMOLED 120Hz','200MP + 50MP + 50MP + 10MP','12MP','5000mAh','45W','Flagship S Pen Ultra with 200MP camera.'),
 ('Samsung Galaxy Z Fold6','Samsung',164999,174999,'Snapdragon 8 Gen 3','12GB','512GB','7.6" QHD+ Foldable AMOLED 120Hz','50MP + 12MP + 10MP','10MP','4400mAh','25W','Premium foldable with multitasking.'),
 ('Samsung Galaxy Z Flip6','Samsung',109999,119999,'Snapdragon 8 Gen 3','8GB','256GB','6.7" FHD+ Foldable AMOLED 120Hz','50MP + 12MP','10MP','4000mAh','25W','Compact flip foldable.'),
 ('Samsung Galaxy A55 5G','Samsung',41999,45999,'Exynos 1480','8GB','256GB','6.6" FHD+ AMOLED 120Hz','50MP + 12MP + 5MP','32MP','5000mAh','25W','Mid-range AMOLED with OIS.'),
 ('Samsung Galaxy M55 5G','Samsung',26999,29999,'Snapdragon 7 Gen 3','8GB','128GB','6.7" FHD+ AMOLED 120Hz','50MP + 8MP + 2MP','50MP','5000mAh','45W','Slim design with big battery.'),
 ('Apple iPhone 16e','Apple',59900,64900,'Apple A18','8GB','128GB','6.1" Super Retina XDR','48MP Fusion','12MP','3961mAh','20W','Affordable A18 iPhone.'),
 ('Apple iPhone 17','Apple',79900,84900,'Apple A19','8GB','256GB','6.3" Super Retina XDR 120Hz','48MP + 48MP','18MP','3600mAh','35W','New A19 iPhone with ProMotion.'),
 ('Apple iPhone 17 Pro','Apple',119900,129900,'Apple A19 Pro','12GB','256GB','6.3" LTPO OLED 120Hz','48MP + 48MP + 48MP','18MP','4400mAh','40W','Pro triple-camera with A19 Pro.'),
 ('OnePlus 12','OnePlus',64999,69999,'Snapdragon 8 Gen 3','12GB','256GB','6.82" QHD+ AMOLED 120Hz','50MP + 64MP + 48MP','32MP','5400mAh','100W','Flagship with Hasselblad cameras.'),
 ('OnePlus Nord 4','OnePlus',29999,33999,'Snapdragon 7+ Gen 3','8GB','256GB','6.74" FHD+ AMOLED 120Hz','50MP + 8MP','32MP','5500mAh','100W','Metal unibody Nord.'),
 ('OnePlus Nord CE4','OnePlus',24999,27999,'Snapdragon 7 Gen 3','8GB','128GB','6.7" FHD+ AMOLED 120Hz','50MP + 8MP','16MP','5500mAh','100W','Value 5G with fast charging.'),
 ('Google Pixel 10','Google',79999,84999,'Google Tensor G5','12GB','256GB','6.3" Actua OLED 120Hz','48MP + 13MP','10.5MP','4970mAh','30W','Clean Android with Tensor G5.'),
 ('Google Pixel 10 Pro','Google',109999,119999,'Google Tensor G5','16GB','256GB','6.3" LTPO OLED 120Hz','50MP + 48MP + 48MP','42MP','4870mAh','45W','Pro triple-camera Pixel.'),
 ('Nothing Phone 3','Nothing',79999,89999,'Snapdragon 8s Gen 4','12GB','256GB','6.67" LTPO AMOLED 120Hz','50MP + 50MP + 50MP','50MP','5150mAh','65W','Glyph design flagship.'),
 ('Nothing Phone 3a Pro','Nothing',29999,34999,'Snapdragon 7s Gen 3','8GB','256GB','6.77" AMOLED 120Hz','50MP + 50MP + 8MP','32MP','5000mAh','50W','Periscope zoom mid-ranger.'),
 ('Xiaomi 14','Xiaomi',69999,74999,'Snapdragon 8 Gen 3','12GB','256GB','6.36" LTPO AMOLED 120Hz','50MP + 50MP + 50MP','32MP','4610mAh','90W','Compact Leica flagship.'),
 ('Xiaomi 14 Ultra','Xiaomi',99999,109999,'Snapdragon 8 Gen 3','16GB','512GB','6.73" LTPO AMOLED 120Hz','50MP + 50MP + 50MP + 50MP','32MP','5000mAh','90W','Leica quad-camera flagship.'),
 ('Redmi Note 14 Pro 5G','Redmi',31999,35999,'Dimensity 7300-Ultra','8GB','256GB','6.67" AMOLED 120Hz','200MP + 8MP + 2MP','20MP','5500mAh','45W','200MP mid-range with IP68.'),
 ('Redmi 14 5G','Redmi',14999,17999,'Snapdragon 4 Gen 3','6GB','128GB','6.67" FHD+ LCD 120Hz','50MP + 2MP','8MP','5160mAh','33W','Budget 5G all-rounder.'),
 ('Vivo X100','Vivo',49999,54999,'Dimensity 9300','12GB','256GB','6.78" LTPO AMOLED 120Hz','50MP + 64MP + 50MP','32MP','5000mAh','120W','ZEISS triple-camera flagship.'),
 ('Vivo V40 5G','Vivo',34999,39999,'Snapdragon 7 Gen 3','8GB','256GB','6.72" AMOLED 120Hz','50MP + 50MP','50MP','5500mAh','80W','ZEISS selfie-focused 5G.'),
 ('OPPO Find X9','OPPO',69999,74999,'Dimensity 9500','12GB','256GB','6.59" LTPO AMOLED 120Hz','50MP + 50MP + 50MP','32MP','6000mAh','80W','Hasselblad triple-camera flagship.'),
 ('OPPO Reno 13 5G','OPPO',39999,44999,'Dimensity 8350','8GB','256GB','6.59" AMOLED 120Hz','50MP + 8MP + 50MP','50MP','5800mAh','80W','Premium portrait 5G.'),
 ('Realme 14 5G','Realme',21999,24999,'Dimensity 7300','8GB','128GB','6.67" AMOLED 120Hz','50MP + 2MP','16MP','6000mAh','45W','Big-battery mid-range 5G.'),
 ('iQOO 13','iQOO',54999,59999,'Snapdragon 8 Elite','12GB','256GB','6.82" QHD+ AMOLED 144Hz','50MP + 50MP + 50MP','32MP','6150mAh','120W','Performance flagship with 144Hz.'),
]
for _s in SMARTPHONES2:
    _n,_b,_p,_o,_cpu,_ram,_ssd,_disp,_rear,_front,_bat,_chg,_desc = _s
    PRODUCT_EXTRAS[_n] = {
        'specs': [('Brand',_b),('Processor',_cpu),('RAM',_ram),('Storage',_ssd),('Display',_disp),('Rear Camera',_rear),('Front Camera',_front),('Battery',_bat),('Charging',_chg),('5G', 'Yes')],
        'performance': [('Performance',_cpu),('Camera',_rear),('Battery',_bat),('Display',_disp)],
    }

def seed_smartphones2():
    conn = get_db_connection()
    for (_n,_b,_p,_o,_cpu,_ram,_ssd,_disp,_rear,_front,_bat,_chg,_desc) in SMARTPHONES2:
        if conn.execute("SELECT id FROM products WHERE name = ?", (_n,)).fetchone():
            continue
        disc = round((_o - _p) / _o * 100) if _o else 0
        conn.execute("""
            INSERT INTO products (name, brand, category, description, price, old_price, discount, rating, reviews, image, stock, best_seller, new_arrival, ram_storage)
            VALUES (?, ?, 'smartphones', ?, ?, ?, ?, 4, 0, NULL, 25, 0, 1, ?)
        """, (_n, _b, _desc, _p, _o, disc, _ram + ' + ' + _ssd))
    conn.commit()
    conn.close()

LAPTOPS3 = [
 ('ASUS ROG Zephyrus G14','ASUS',149999,164999,'AMD Ryzen 9 8945HS','16GB LPDDR5X','1TB SSD','NVIDIA RTX 4060 8GB GDDR6','14" 3K OLED 120Hz','120Hz','73Wh (up to 6 hrs)','Windows 11 Home','1.5 kg','High-end 1440p gaming (RTX 4060)','Excellent multitasking','Excellent for coding','4K/1440p editing'),
 ('ASUS ProArt P16','ASUS',199999,219999,'AMD Ryzen 9 8945HS','32GB LPDDR5X','1TB SSD','NVIDIA RTX 4070 8GB GDDR6','16" 4K OLED 60Hz','60Hz','90Wh (up to 6 hrs)','Windows 11 Pro','1.85 kg','Creator-focused 1440p/4K editing','Outstanding multitasking','Outstanding for coding','4K creator editing'),
 ('ASUS Zenbook S 14','ASUS',109999,124999,'Intel Core Ultra 7 155H','32GB LPDDR5X','1TB SSD','Integrated Intel Arc','14" 3K OLED 120Hz','120Hz','75Wh (up to 10 hrs)','Windows 11 Home','1.2 kg','Light gaming','Excellent multitasking','Excellent for coding','1440p editing'),
 ('Lenovo ThinkPad X1 Carbon Gen 12','Lenovo',159999,179999,'Intel Core Ultra 7 165H','32GB LPDDR5X','1TB SSD','Integrated Intel Arc','14" 2.8K OLED 120Hz','120Hz','57Wh (up to 9 hrs)','Windows 11 Pro','1.09 kg','Light gaming','Excellent business multitasking','Excellent for coding','1440p editing'),
 ('Lenovo ThinkPad T14 Gen 5','Lenovo',89999,99999,'Intel Core Ultra 5 125H','16GB LPDDR5X','512GB SSD','Integrated Intel Arc','14" 2.2K IPS 60Hz','60Hz','52Wh (up to 9 hrs)','Windows 11 Pro','1.3 kg','Light gaming','Very good business multitasking','Great for coding','1080p editing'),
 ('Lenovo LOQ 16','Lenovo',94999,109999,'Intel Core i7-13650HX','16GB DDR5','1TB SSD','NVIDIA RTX 4060 8GB GDDR6','16" WQXGA 165Hz','165Hz','80Wh (up to 5 hrs)','Windows 11 Home','2.4 kg','High-end 1440p gaming (RTX 4060)','Excellent multitasking','Excellent for coding','4K/1440p editing'),
 ('Lenovo Legion 7','Lenovo',169999,189999,'Intel Core i9-14900HX','32GB DDR5','1TB SSD','NVIDIA RTX 4070 8GB GDDR6','16" 3.2K 165Hz','165Hz','99Wh (up to 5 hrs)','Windows 11 Home','2.5 kg','Enthusiast 1440p gaming (RTX 4070)','Outstanding multitasking','Outstanding for coding','4K editing'),
 ('Dell Latitude 7450','Dell',99999,109999,'Intel Core Ultra 7 165H','16GB LPDDR5X','512GB SSD','Integrated Intel Arc','14" FHD+ 60Hz','60Hz','57Wh (up to 10 hrs)','Windows 11 Pro','1.3 kg','Light gaming','Excellent business multitasking','Great for coding','1080p editing'),
 ('Dell Inspiron 14','Dell',49999,57999,'Intel Core i5-1335U','16GB LPDDR4X','512GB SSD','Integrated Intel Iris Xe','14" FHD+ 60Hz','60Hz','54Wh (up to 8 hrs)','Windows 11 Home','1.4 kg','Light gaming','Very good multitasking','Great for coding','1080p editing'),
 ('Dell Precision 5690','Dell',149999,169999,'Intel Core i7-13700H','32GB DDR5','1TB SSD','NVIDIA RTX 2000 Ada 8GB','16" 4K OLED 60Hz','60Hz','72Wh (up to 7 hrs)','Windows 11 Pro','1.8 kg','3D/4K creator editing','Outstanding multitasking','Outstanding for coding','4K/3D editing'),
 ('HP Spectre x360 14','HP',119999,134999,'Intel Core Ultra 7 155H','16GB LPDDR5X','1TB SSD','Integrated Intel Arc','14" 2.8K OLED 120Hz touch','120Hz','68Wh (up to 9 hrs)','Windows 11 Home','1.4 kg','Light gaming','Excellent multitasking','Great for coding','1440p editing'),
 ('HP EliteBook 840 G11','HP',89999,99999,'Intel Core Ultra 5 125H','16GB LPDDR5X','512GB SSD','Integrated Intel Arc','14" FHD+ 60Hz','60Hz','56Wh (up to 10 hrs)','Windows 11 Pro','1.3 kg','Light gaming','Excellent business multitasking','Great for coding','1080p editing'),
 ('HP Victus 16','HP',64999,74999,'Intel Core i5-12450H','16GB DDR4','512GB SSD','NVIDIA RTX 2050 4GB GDDR6','16.1" FHD 144Hz','144Hz','70Wh (up to 5 hrs)','Windows 11 Home','2.4 kg','Moderate 1080p gaming (RTX 2050)','Good multitasking','Good for coding','1080p editing'),
 ('Acer Swift Go 14','Acer',54999,64999,'Intel Core Ultra 5 125H','16GB LPDDR5X','512GB SSD','Integrated Intel Arc','14" 2.8K OLED 90Hz','90Hz','65Wh (up to 9 hrs)','Windows 11 Home','1.3 kg','Light gaming','Excellent multitasking','Great for coding','1440p editing'),
 ('Acer Predator Helios 18','Acer',179999,199999,'Intel Core i9-14900HX','32GB DDR5','2TB SSD','NVIDIA RTX 4070 8GB GDDR6','18" WQXGA 165Hz','165Hz','90Wh (up to 5 hrs)','Windows 11 Home','3.0 kg','Enthusiast 1440p gaming (RTX 4070)','Outstanding multitasking','Outstanding for coding','4K editing'),
 ('MSI Katana 15','MSI',54999,64999,'Intel Core i7-13620H','16GB DDR5','512GB SSD','NVIDIA RTX 4050 6GB GDDR6','15.6" FHD 144Hz','144Hz','53Wh (up to 5 hrs)','Windows 11 Home','2.25 kg','Strong 1080p gaming (RTX 4050)','Good multitasking','Good for coding','1080p editing'),
 ('MSI Stealth 16','MSI',139999,159999,'Intel Core i7-13620H','16GB DDR5','1TB SSD','NVIDIA RTX 4060 8GB GDDR6','16" QHD+ 240Hz','240Hz','99Wh (up to 6 hrs)','Windows 11 Home','1.9 kg','High-end 1440p gaming (RTX 4060)','Excellent multitasking','Excellent for coding','4K/1440p editing'),
 ('Samsung Galaxy Book4 Pro','Samsung',84999,94999,'Intel Core Ultra 5 125H','16GB LPDDR5X','512GB SSD','Integrated Intel Arc','14" 2.8K AMOLED 90Hz','90Hz','63Wh (up to 10 hrs)','Windows 11 Home','1.2 kg','Light gaming','Excellent multitasking','Great for coding','1440p editing'),
 ('Apple MacBook Pro 16 M4','Apple',249999,269999,'Apple M4 Pro (14-core)','24GB Unified','512GB SSD','Apple M4 Pro GPU (20-core)','16.2" Liquid Retina XDR 120Hz','120Hz','100Wh (up to 24 hrs)','macOS','2.1 kg','Light gaming (macOS)','Outstanding multitasking','Outstanding for coding','4K/8K editing'),
 ('Apple MacBook Air 15 M4','Apple',109999,119999,'Apple M4 (10-core)','16GB Unified','512GB SSD','Apple M4 GPU (10-core)','15.3" Liquid Retina','60Hz','66.5Wh (up to 18 hrs)','macOS','1.51 kg','Light gaming (macOS)','Excellent multitasking','Excellent for coding','4K editing'),
 ('ASUS TUF Dash F16','ASUS',79999,89999,'Intel Core i7-13650HX','16GB DDR5','512GB SSD','NVIDIA RTX 4050 6GB GDDR6','16" FHD+ 165Hz','165Hz','76Wh (up to 6 hrs)','Windows 11 Home','2.0 kg','Strong 1080p gaming (RTX 4050)','Good multitasking','Good for coding','1440p editing'),
 ('Lenovo IdeaPad Pro 5','Lenovo',69999,79999,'Intel Core i5-13500H','16GB LPDDR5','512GB SSD','Integrated Intel Iris Xe','14" 2.8K OLED 120Hz','120Hz','70Wh (up to 8 hrs)','Windows 11 Home','1.6 kg','Light gaming','Excellent multitasking','Great for coding','1440p editing'),
 ('HP Omen 17','HP',119999,134999,'Intel Core i7-13620H','16GB DDR5','1TB SSD','NVIDIA RTX 4060 8GB GDDR6','17.3" FHD 144Hz','144Hz','83Wh (up to 5 hrs)','Windows 11 Home','2.5 kg','High-end 1080p gaming (RTX 4060)','Excellent multitasking','Excellent for coding','1440p editing'),
 ('Dell G16','Dell',89999,99999,'Intel Core i7-13620H','16GB DDR5','1TB SSD','NVIDIA RTX 4060 8GB GDDR6','16" QHD+ 165Hz','165Hz','86Wh (up to 6 hrs)','Windows 11 Home','2.5 kg','High-end 1440p gaming (RTX 4060)','Excellent multitasking','Excellent for coding','1440p editing'),
 ('Acer Swift X 14','Acer',79999,89999,'Intel Core i7-13700H','16GB LPDDR5','1TB SSD','NVIDIA RTX 4050 6GB GDDR6','14" 2.8K OLED 90Hz','90Hz','65Wh (up to 8 hrs)','Windows 11 Home','1.55 kg','Moderate 1440p gaming (RTX 4050)','Excellent multitasking','Great for coding','1440p editing'),
]
for _l in LAPTOPS3:
    _n,_b,_p,_o,_cpu,_ram,_ssd,_gpu,_disp,_ref,_bat,_os,_wt,_game,_multi,_code,_vid = _l
    PRODUCT_EXTRAS[_n] = {
        'specs': [('Brand',_b),('Processor',_cpu),('RAM',_ram),('Storage',_ssd),('Graphics',_gpu),('Display',_disp),('Refresh Rate',_ref),('Battery',_bat),('Operating System',_os),('Weight',_wt)],
        'performance': [('CPU',_cpu),('GPU',_gpu),('Gaming',_game),('Programming',_code),('Video Editing',_vid),('Multitasking',_multi),('Battery',_bat)],
    }

def seed_laptops3():
    conn = get_db_connection()
    for (_n,_b,_p,_o,_cpu,_ram,_ssd,_gpu,_disp,_ref,_bat,_os,_wt,_game,_multi,_code,_vid) in LAPTOPS3:
        if conn.execute("SELECT id FROM products WHERE name = ?", (_n,)).fetchone():
            continue
        disc = round((_o - _p) / _o * 100) if _o else 0
        conn.execute("""
            INSERT INTO products (name, brand, category, description, price, old_price, discount, rating, reviews, image, stock, best_seller, new_arrival, ram_storage)
            VALUES (?, ?, 'laptops', ?, ?, ?, ?, 4, 0, NULL, 20, 0, 1, ?)
        """, (_n, _b, f'{_cpu} | {_ram} | {_ssd} | {_gpu} | {_disp}', _p, _o, disc, _ram + ' + ' + _ssd))
    conn.commit()
    conn.close()

HEADPHONES2 = [
 ('Sony WH-1000XM4','Sony',19999,24999,'40mm','Up to 30 hrs','Bluetooth 5.0','Yes (ANC)','Yes (mic)','USB-C (~3 hrs)','Over-ear ANC headphones, LDAC.'),
 ('Bose QuietComfort 45','Bose',19999,24999,'40mm','Up to 24 hrs','Bluetooth 5.1','Yes (ANC)','Yes (mic)','USB-C (~2.5 hrs)','Comfortable ANC over-ear.'),
 ('Bose Noise Cancelling 700','Bose',24999,29999,'40mm','Up to 20 hrs','Bluetooth 5.1','Yes (ANC)','Yes (mic)','USB-C (~2.5 hrs)','Premium ANC with beamforming mics.'),
 ('Sennheiser HD 450BT','Sennheiser',9990,11990,'40mm','Up to 30 hrs','Bluetooth 5.0','Yes (ANC)','Yes (mic)','USB-C (~2 hrs)','Audiophile ANC over-ear.'),
 ('Sennheiser HD 350BT','Sennheiser',7990,9990,'40mm','Up to 30 hrs','Bluetooth 5.0','Yes (ANC)','Yes (mic)','USB-C (~2 hrs)','Wireless ANC headphones.'),
 ('JBL Tune 510BT','JBL',3999,4999,'40mm','Up to 40 hrs','Bluetooth 5.1','No','Yes (mic)','USB-C (~2 hrs)','Wireless on-ear.'),
 ('JBL Live 460NC','JBL',8999,10999,'40mm','Up to 40 hrs','Bluetooth 5.0','Yes (ANC)','Yes (mic)','USB-C (~2 hrs)','Wireless ANC over-ear.'),
 ('JBL Club One','JBL',14999,17999,'40mm','Up to 45 hrs','Bluetooth 5.0','Yes (ANC)','Yes (mic)','USB-C (~2 hrs)','Premium ANC over-ear.'),
 ('Sony WH-1000XM3','Sony',14999,19999,'40mm','Up to 30 hrs','Bluetooth 4.2','Yes (ANC)','Yes (mic)','USB-C (~3 hrs)','Legacy ANC flagship.'),
 ('Sony WF-1000XM4','Sony',14999,17999,'Dynamic 6mm','Up to 24 hrs (case)','Bluetooth 5.2','Yes (ANC)','Yes (mic)','USB-C (~1.5 hrs)','ANC true wireless earbuds.'),
 ('Apple AirPods Max','Apple',59900,64900,'40mm Apple','Up to 20 hrs','Bluetooth 5.0','Yes (ANC)','Yes (mic)','Lightning (~2 hrs)','Premium over-ear with spatial audio.'),
 ('Samsung Galaxy Buds2 Pro','Samsung',14999,17999,'Two-way 6.3+10.5mm','Up to 29 hrs (case)','Bluetooth 5.3','Yes (ANC)','Yes (mic)','USB-C (~1.5 hrs)','ANC earbuds with 24-bit audio.'),
 ('Samsung Galaxy Buds FE','Samsung',7999,9999,'11mm','Up to 30 hrs (case)','Bluetooth 5.2','Yes (ANC)','Yes (mic)','USB-C (~1.5 hrs)','Value ANC earbuds.'),
 ('OnePlus Buds 3','OnePlus',4999,5999,'11+6mm','Up to 44 hrs (case)','Bluetooth 5.4','Yes (ANC)','Yes (mic)','USB-C (~1.5 hrs)','ANC earbuds with LHDC.'),
 ('OnePlus Buds 2','OnePlus',4499,5499,'11+6mm','Up to 40 hrs (case)','Bluetooth 5.2','Yes (ANC)','Yes (mic)','USB-C (~1.5 hrs)','ANC TWS earbuds.'),
 ('Realme Buds Air 6','Realme',2499,2999,'12.4mm','Up to 42 hrs (case)','Bluetooth 5.3','Yes (ANC)','Yes (mic)','USB-C (~1.5 hrs)','ANC earbuds.'),
 ('Realme Buds Air 5','Realme',1999,2499,'13mm','Up to 40 hrs (case)','Bluetooth 5.3','Yes (ANC)','Yes (mic)','USB-C (~1.5 hrs)','Budget ANC earbuds.'),
 ('Nothing Ear','Nothing',9999,11999,'11mm','Up to 40 hrs (case)','Bluetooth 5.3','Yes (ANC)','Yes (mic)','USB-C (~1 hr)','Design ANC earbuds.'),
 ('Sennheiser Accent','Sennheiser',4990,5990,'40mm','Up to 50 hrs','Bluetooth 5.2','Yes (ANC)','Yes (mic)','USB-C (~2 hrs)','Wireless ANC over-ear.'),
 ('JBL Endurance Peak 3','JBL',8999,10999,'10mm','Up to 50 hrs (case)','Bluetooth 5.2','No','Yes (mic)','USB-C (~1.5 hrs)','Sport earbuds with IP67.'),
 ('JBL Reflect Aero','JBL',6999,8999,'6.8mm','Up to 24 hrs (case)','Bluetooth 5.0','Yes (ANC)','Yes (mic)','USB-C (~1.5 hrs)','Sport ANC earbuds.'),
 ('boAt Airdopes 161','boAt',1299,1999,'13mm','Up to 40 hrs (case)','Bluetooth 5.3','No','Yes (mic)','USB-C (~1.5 hrs)','Budget TWS earbuds.'),
 ('boAt Rockerz 450','boAt',2999,3999,'40mm','Up to 15 hrs','Bluetooth 5.0','No','Yes (mic)','Micro-USB (~2 hrs)','Wireless over-ear.'),
 ('Noise ColorFit Qube','Noise',1499,2499,'13mm','Up to 40 hrs (case)','Bluetooth 5.2','No','Yes (mic)','USB-C (~1.5 hrs)','Budget TWS.'),
 ('Noise Buds Xero','Noise',1299,1999,'13mm','Up to 45 hrs (case)','Bluetooth 5.2','No','Yes (mic)','USB-C (~1.5 hrs)','Budget earbuds.'),
 ('Sony WF-C700N','Sony',6999,8999,'5mm','Up to 15 hrs (case)','Bluetooth 5.2','Yes (ANC)','Yes (mic)','USB-C (~1.5 hrs)','Compact ANC earbuds.'),
 ('JBL Wave 200TWS','JBL',2999,3999,'8mm','Up to 20 hrs (case)','Bluetooth 5.2','No','Yes (mic)','USB-C (~1.5 hrs)','Budget TWS.'),
 ('Sennheiser CX Plus','Sennheiser',9990,11990,'7mm','Up to 24 hrs (case)','Bluetooth 5.2','Yes (ANC)','Yes (mic)','USB-C (~1.5 hrs)','ANC true wireless.'),
 ('Skullcandy Crusher Evo','Skullcandy',12999,14999,'40mm','Up to 40 hrs','Bluetooth 5.0','No','Yes (mic)','Micro-USB (~2 hrs)','Bass-adjustable over-ear.'),
]
for _h in HEADPHONES2:
    _n,_b,_p,_o,_drv,_bat,_bt,_anc,_mic,_chg,_desc = _h
    PRODUCT_EXTRAS[_n] = {
        'specs': [('Brand',_b),('Driver Size',_drv),('Battery Life',_bat),('Bluetooth',_bt),('Noise Cancellation',_anc),('Microphone',_mic),('Charging Time',_chg)],
        'performance': [('Sound Quality',_desc),('Battery Performance',_bat),('Connectivity',_bt),('Noise Cancellation',_anc)],
    }

def seed_headphones2():
    conn = get_db_connection()
    for (_n,_b,_p,_o,_drv,_bat,_bt,_anc,_mic,_chg,_desc) in HEADPHONES2:
        if conn.execute("SELECT id FROM products WHERE name = ?", (_n,)).fetchone():
            continue
        disc = round((_o - _p) / _o * 100) if _o else 0
        conn.execute("""
            INSERT INTO products (name, brand, category, description, price, old_price, discount, rating, reviews, image, stock, best_seller, new_arrival, ram_storage)
            VALUES (?, ?, 'headphones', ?, ?, ?, ?, 4, 0, NULL, 25, 0, 1, ?)
        """, (_n, _b, _desc, _p, _o, disc, _drv + ' | ' + _bat))
    conn.commit()
    conn.close()

SMARTWATCHES2 = [
 ('Apple Watch Series 11','Apple',41999,45999,'1.96" LTPO OLED','Up to 24 hrs','Bluetooth 5.3','Yes (GPS)','Yes','Yes','Yes','50m (WR50)','100+ modes','Latest Apple Watch with health suite.'),
 ('Samsung Galaxy Watch9','Samsung',26999,29999,'1.47" Super AMOLED','Up to 40 hrs','Bluetooth 5.3','Yes (GPS)','Yes','Yes','Yes','5ATM + IP68','100+ modes','Wear OS flagship.'),
 ('Samsung Galaxy Watch9 Classic','Samsung',35999,39999,'1.47" Super AMOLED','Up to 40 hrs','Bluetooth 5.3','Yes (GPS)','Yes','Yes','Yes','5ATM + IP68','100+ modes','Classic bezel flagship.'),
 ('Samsung Galaxy Watch7','Samsung',22999,25999,'1.5" Super AMOLED','Up to 40 hrs','Bluetooth 5.3','Yes (GPS)','Yes','Yes','Yes','5ATM + IP68','100+ modes','Wear OS with Galaxy AI.'),
 ('Noise ColorFit Pro 5','Noise',1999,2999,'1.85" AMOLED','Up to 7 days','Bluetooth 5.3','No','Yes','Yes','Yes','IP68','60+ modes','AMOLED calling smartwatch.'),
 ('Noise Force 2','Noise',1799,2499,'1.78" AMOLED','Up to 7 days','Bluetooth 5.2','No','Yes','Yes','Yes','IP67','50+ modes','AMOLED smartwatch.'),
 ('Noise Halo','Noise',2499,3499,'1.8" AMOLED','Up to 7 days','Bluetooth 5.3','No','Yes','Yes','Yes','IP68','60+ modes','Premium AMOLED smartwatch.'),
 ('boAt Wave 4','boAt',1299,1999,'1.83" LCD','Up to 7 days','Bluetooth 5.3','No','Yes','Yes','Yes','IP68','60+ modes','HD display smartwatch.'),
 ('boAt Xtend Pro','boAt',1799,2499,'1.78" AMOLED','Up to 7 days','Bluetooth 5.3','No','Yes','Yes','Yes','IP68','60+ modes','AMOLED calling smartwatch.'),
 ('boAt Ultima','boAt',999,1599,'1.28" LCD','Up to 7 days','Bluetooth 5.0','No','Yes','No','Yes','IP67','30+ modes','Ultra-budget smartwatch.'),
 ('Amazfit T-Rex 3','Amazfit',24999,29999,'1.5" AMOLED','Up to 27 days','Bluetooth 5.2','Yes (GPS)','Yes','Yes','Yes','10ATM','170+ modes','Rugged adventure smartwatch.'),
 ('Amazfit GTR 4','Amazfit',14999,17999,'1.43" AMOLED','Up to 14 days','Bluetooth 5.2','Yes (GPS)','Yes','Yes','Yes','5ATM','150+ modes','Premium round AMOLED.'),
 ('Amazfit GTS 4 Mini','Amazfit',6999,8999,'1.65" AMOLED','Up to 15 days','Bluetooth 5.1','Yes (GPS)','Yes','Yes','Yes','5ATM','120+ modes','Slim AMOLED smartwatch.'),
 ('Garmin Forerunner 165','Garmin',34999,39999,'1.2" AMOLED','Up to 11 days','Bluetooth 5.0','Yes (multi-GNSS)','Yes','Yes','Yes','5ATM','30+ sports','Running GPS smartwatch.'),
 ('Garmin Lily 2','Garmin',29999,34999,'1.1" LCD','Up to 5 days','Bluetooth 5.0','Yes (GPS)','Yes','Yes','Yes','5ATM','30+ sports','Compact style smartwatch.'),
 ('Garmin Fenix 8','Garmin',89999,99999,'1.4" AMOLED','Up to 16 days','Bluetooth 5.0','Yes (multi-GNSS)','Yes','Yes','Yes','10ATM','40+ sports','Premium multisport GPS.'),
 ('Fastrack Limitless','Fastrack',3499,4999,'1.95" AMOLED','Up to 7 days','Bluetooth 5.3','No','Yes','Yes','Yes','IP68','60+ modes','Big AMOLED smartwatch.'),
 ('Fastrack Hip Hop','Fastrack',1999,2999,'1.2" LCD','Up to 7 days','Bluetooth 5.1','No','Yes','Yes','Yes','IP67','50+ modes','Budget smartwatch.'),
 ('Fire-Boltt Ninja 3','Fire-Boltt',1499,2499,'1.69" LCD','Up to 7 days','Bluetooth 5.2','No','Yes','Yes','Yes','IP67','50+ modes','Budget calling smartwatch.'),
 ('Fire-Boltt Dazzle','Fire-Boltt',1299,1999,'1.28" LCD','Up to 7 days','Bluetooth 5.1','No','Yes','Yes','Yes','IP67','40+ modes','Ultra-budget smartwatch.'),
 ('CMF Watch Pro 3','CMF',6999,8999,'1.96" AMOLED','Up to 11 days','Bluetooth 5.2','Yes (GPS)','Yes','Yes','Yes','5ATM','110+ modes','AMOLED GPS smartwatch.'),
 ('Redmi Watch 7','Redmi',5999,7999,'2.07" AMOLED','Up to 12 days','Bluetooth 5.3','Yes (GPS)','Yes','Yes','Yes','5ATM','150+ modes','Big AMOLED GPS smartwatch.'),
 ('Redmi Watch 6 Lite','Redmi',3999,4999,'1.97" LCD','Up to 12 days','Bluetooth 5.3','No','Yes','Yes','Yes','5ATM','140+ modes','Budget big-screen.'),
 ('OPPO Watch X2','OPPO',29999,34999,'1.5" LTPO AMOLED','Up to 5 days','Bluetooth 5.2','Yes (GPS)','Yes','Yes','Yes','5ATM','100+ modes','Premium Wear OS smartwatch.'),
 ('Vivo Watch GT','Vivo',19999,22999,'1.85" AMOLED','Up to 14 days','Bluetooth 5.3','Yes (GPS)','Yes','Yes','Yes','5ATM','100+ modes','Big AMOLED smartwatch.'),
 ('OnePlus Watch 3','OnePlus',22999,25999,'1.5" LTPO AMOLED','Up to 16 days','Bluetooth 5.3','Yes (GPS)','Yes','Yes','Yes','5ATM','100+ modes','Premium Wear OS smartwatch.'),
 ('Realme Watch 5','Realme',4999,5999,'1.97" AMOLED','Up to 12 days','Bluetooth 5.3','Yes (GPS)','Yes','Yes','Yes','5ATM','140+ modes','Big AMOLED smartwatch.'),
 ('Huawei Watch Fit 3','Huawei',12999,14999,'1.82" AMOLED','Up to 10 days','Bluetooth 5.2','Yes (GPS)','Yes','Yes','Yes','5ATM','100+ modes','Slim square AMOLED.'),
 ('Honor Watch GS 3','Honor',14999,17999,'1.43" AMOLED','Up to 14 days','Bluetooth 5.2','Yes (GPS)','Yes','Yes','Yes','5ATM','100+ modes','AMOLED GPS smartwatch.'),
 ('Amazfit Helio Strap','Amazfit',3499,4999,'1.2" AMOLED','Up to 14 days','Bluetooth 5.2','Yes (GPS)','Yes','Yes','Yes','5ATM','120+ modes','Curved AMOLED smartwatch.'),
 ('Noise ColorFit Pro 3','Noise',1499,2499,'1.69" LCD','Up to 7 days','Bluetooth 5.1','No','Yes','Yes','Yes','IP67','50+ modes','Budget smartwatch.'),
 ('boAt Wave Lite','boAt',799,1299,'1.2" LCD','Up to 7 days','Bluetooth 5.0','No','Yes','No','Yes','IP67','30+ modes','Entry-level smartwatch.'),
 ('Fastrack Reflex 4','Fastrack',1799,2499,'1.2" LCD','Up to 7 days','Bluetooth 5.2','No','Yes','Yes','Yes','IP68','50+ modes','Calling smartwatch.'),
 ('Fire-Boltt Gladiator','Fire-Boltt',1599,2499,'1.28" LCD','Up to 7 days','Bluetooth 5.2','No','Yes','Yes','Yes','IP67','40+ modes','Rugged design smartwatch.'),
 ('Realme Watch 4','Realme',4999,5999,'1.97" AMOLED','Up to 12 days','Bluetooth 5.3','Yes (GPS)','Yes','Yes','Yes','5ATM','140+ modes','Big AMOLED smartwatch.'),
]
for _s in SMARTWATCHES2:
    _n,_b,_p,_o,_disp,_bat,_bt,_gps,_hr,_spo2,_sleep,_wr,_sports,_desc = _s
    PRODUCT_EXTRAS[_n] = {
        'specs': [('Brand',_b),('Display',_disp),('Battery',_bat),('Bluetooth',_bt),('GPS',_gps),('Heart Rate',_hr),('SpO2',_spo2),('Sleep Tracking',_sleep),('Water Resistance',_wr),('Sports Modes',_sports)],
        'performance': [('Display Quality',_disp),('Battery Performance',_bat),('Health Tracking',_hr + ' / SpO2 / Sleep'),('Connectivity',_bt)],
    }

def seed_smartwatches2():
    conn = get_db_connection()
    for (_n,_b,_p,_o,_disp,_bat,_bt,_gps,_hr,_spo2,_sleep,_wr,_sports,_desc) in SMARTWATCHES2:
        if conn.execute("SELECT id FROM products WHERE name = ?", (_n,)).fetchone():
            continue
        disc = round((_o - _p) / _o * 100) if _o else 0
        conn.execute("""
            INSERT INTO products (name, brand, category, description, price, old_price, discount, rating, reviews, image, stock, best_seller, new_arrival, ram_storage)
            VALUES (?, ?, 'smart-watches', ?, ?, ?, ?, 4, 0, NULL, 25, 0, 1, ?)
        """, (_n, _b, _desc, _p, _o, disc, _disp + ' | ' + _bat))
    conn.commit()
    conn.close()

SMARTPHONES3 = [
 ('Apple iPhone 17 Pro Max','Apple',149900,159900,'Apple A19 Pro','12GB','256GB','6.9" LTPO OLED 120Hz','48MP + 48MP + 48MP','18MP','4700mAh','40W','Max Pro with A19 Pro and triple 48MP.'),
 ('Apple iPhone 17 Air','Apple',99900,109900,'Apple A19','12GB','256GB','6.6" LTPO OLED 120Hz','48MP + 48MP','18MP','3400mAh','35W','Ultra-thin Air design.'),
 ('Samsung Galaxy S25 Edge','Samsung',109999,119999,'Snapdragon 8 Elite','12GB','256GB','6.7" QHD+ AMOLED 120Hz','200MP + 12MP','12MP','3900mAh','25W','Slim flagship with 200MP.'),
 ('Samsung Galaxy A06 5G','Samsung',12999,14999,'Dimensity 6300','4GB','64GB','6.7" HD+ LCD 60Hz','50MP + 2MP','8MP','5000mAh','25W','Budget 5G.'),
 ('Samsung Galaxy M06 5G','Samsung',13999,15999,'Dimensity 6300','6GB','128GB','6.7" HD+ LCD 60Hz','50MP + 2MP','8MP','5000mAh','25W','Budget big battery.'),
 ('Samsung Galaxy F06 5G','Samsung',14999,16999,'Dimensity 6300','6GB','128GB','6.7" HD+ LCD 60Hz','50MP + 2MP','8MP','5000mAh','25W','Budget 5G.'),
 ('OnePlus Nord 5','OnePlus',39999,44999,'Snapdragon 8s Gen 4','12GB','256GB','6.83" 1.5K AMOLED 165Hz','50MP + 50MP','32MP','6800mAh','80W','Performance Nord flagship.'),
 ('OnePlus Nord CE5 Pro','OnePlus',19999,22999,'Dimensity 8350','8GB','128GB','6.7" AMOLED 120Hz','50MP + 8MP','16MP','5500mAh','80W','Value 5G.'),
 ('OnePlus 13T','OnePlus',49999,54999,'Snapdragon 8 Elite','12GB','256GB','6.32" LTPO AMOLED 120Hz','50MP + 50MP','16MP','6260mAh','80W','Compact flagship.'),
 ('Google Pixel 10a','Google',49999,54999,'Google Tensor G5','8GB','128GB','6.3" Actua OLED 120Hz','48MP + 13MP','10.5MP','5000mAh','30W','Affordable Pixel.'),
 ('Google Pixel 11 Pro','Google',109999,119999,'Google Tensor G6','16GB','256GB','6.3" LTPO OLED 120Hz','50MP + 48MP + 48MP','42MP','5000mAh','45W','Pro Pixel with Tensor G6.'),
 ('Nothing Phone 4','Nothing',69999,79999,'Snapdragon 8s Gen 4','12GB','256GB','6.7" LTPO AMOLED 120Hz','50MP + 50MP + 50MP','50MP','5400mAh','65W','Glyph flagship.'),
 ('Nothing Phone 4a','Nothing',29999,34999,'Snapdragon 7s Gen 4','8GB','128GB','6.77" AMOLED 120Hz','50MP + 50MP','32MP','5000mAh','50W','Value Nothing.'),
 ('Xiaomi 16','Xiaomi',64999,69999,'Snapdragon 8 Elite Gen 5','12GB','256GB','6.36" LTPO AMOLED 120Hz','50MP + 50MP + 50MP','32MP','5000mAh','90W','Compact Leica flagship.'),
 ('Xiaomi 16 Pro','Xiaomi',74999,79999,'Snapdragon 8 Elite Gen 5','12GB','256GB','6.3" LTPO AMOLED 120Hz','50MP + 50MP + 50MP','32MP','5500mAh','90W','Pro Leica.'),
 ('Xiaomi 16 Ultra','Xiaomi',109999,119999,'Snapdragon 8 Elite Gen 5','16GB','512GB','6.7" LTPO AMOLED 120Hz','50MP + 50MP + 50MP + 50MP','32MP','5600mAh','90W','Ultra Leica quad.'),
 ('Redmi Note 16 Pro 5G','Redmi',34999,37999,'Dimensity 8350','8GB','256GB','6.67" AMOLED 120Hz','200MP + 8MP','20MP','5500mAh','45W','200MP mid-range.'),
 ('Redmi 16 5G','Redmi',15999,17999,'Snapdragon 4 Gen 5','6GB','128GB','6.67" FHD+ LCD 120Hz','50MP + 2MP','8MP','5160mAh','33W','Budget 5G.'),
 ('Redmi Turbo 5','Redmi',24999,27999,'Dimensity 8400','8GB','256GB','6.67" AMOLED 120Hz','50MP + 8MP','20MP','5500mAh','90W','Performance value.'),
 ('Vivo X300','Vivo',59999,64999,'Dimensity 9500','12GB','256GB','6.78" LTPO AMOLED 120Hz','50MP + 50MP + 50MP','32MP','6000mAh','90W','ZEISS triple flagship.'),
 ('Vivo X300 Pro','Vivo',79999,84999,'Dimensity 9500','12GB','256GB','6.78" LTPO AMOLED 120Hz','50MP + 200MP + 50MP','32MP','6500mAh','90W','Pro ZEISS periscope.'),
 ('Vivo Y50 5G','Vivo',17999,19999,'Dimensity 7300','8GB','128GB','6.72" AMOLED 120Hz','50MP + 2MP','8MP','6000mAh','44W','Big battery 5G.'),
 ('OPPO Find X10','OPPO',79999,84999,'Dimensity 9500','12GB','256GB','6.59" LTPO AMOLED 120Hz','50MP + 50MP + 50MP','32MP','6000mAh','80W','Hasselblad flagship.'),
 ('OPPO Reno 15 5G','OPPO',41999,44999,'Dimensity 8350','8GB','256GB','6.59" AMOLED 120Hz','50MP + 8MP + 50MP','50MP','5800mAh','80W','Portrait 5G.'),
 ('OPPO A5 Pro 5G','OPPO',19999,22999,'Dimensity 6300','8GB','128GB','6.67" HD+ LCD 120Hz','50MP + 2MP','8MP','6000mAh','45W','Rugged budget 5G.'),
 ('Realme 15 Pro 5G','Realme',27999,30999,'Dimensity 8350','8GB','128GB','6.83" AMOLED 120Hz','50MP + 8MP','32MP','6000mAh','80W','Mid-range 5G.'),
 ('Realme 15 5G','Realme',19999,22999,'Dimensity 7300','8GB','128GB','6.67" AMOLED 120Hz','50MP + 2MP','16MP','6000mAh','45W','Big battery 5G.'),
 ('iQOO 14','iQOO',59999,64999,'Snapdragon 8 Elite','12GB','256GB','6.82" QHD+ AMOLED 144Hz','50MP + 50MP + 50MP','32MP','6150mAh','120W','Performance flagship.'),
 ('iQOO Z12 5G','iQOO',27999,30999,'Dimensity 7400','8GB','128GB','6.67" AMOLED 120Hz','50MP + 2MP','16MP','6000mAh','80W','Value 5G.'),
 ('Infinix Note 50 5G','Infinix',17999,19999,'Dimensity 7300','8GB','256GB','6.67" AMOLED 120Hz','50MP + 8MP','16MP','6000mAh','45W','Mid-range 5G.'),
 ('Infinix GT 40 5G','Infinix',22999,25999,'Dimensity 8350','8GB','256GB','6.67" AMOLED 144Hz','50MP + 8MP','16MP','5500mAh','45W','Gaming 5G.'),
 ('Tecno Camon 40 5G','Tecno',19999,22999,'Dimensity 7300','8GB','256GB','6.67" AMOLED 120Hz','50MP + 8MP','32MP','5000mAh','45W','Camera 5G.'),
 ('Tecno Spark 40 5G','Tecno',11999,13999,'Dimensity 6300','6GB','128GB','6.67" HD+ LCD 120Hz','50MP + 2MP','8MP','5000mAh','33W','Budget 5G.'),
 ('Poco X8 Pro 5G','Poco',29999,32999,'Dimensity 8400','8GB','256GB','6.67" AMOLED 120Hz','50MP + 8MP','20MP','5500mAh','90W','Performance value.'),
 ('Poco F8 5G','Poco',34999,37999,'Snapdragon 8s Gen 4','8GB','256GB','6.67" AMOLED 120Hz','50MP + 8MP','20MP','5500mAh','90W','Flagship value.'),
]
for _s in SMARTPHONES3:
    _n,_b,_p,_o,_cpu,_ram,_ssd,_disp,_rear,_front,_bat,_chg,_desc = _s
    PRODUCT_EXTRAS[_n] = {
        'specs': [('Brand',_b),('Processor',_cpu),('RAM',_ram),('Storage',_ssd),('Display',_disp),('Rear Camera',_rear),('Front Camera',_front),('Battery',_bat),('Charging',_chg),('5G','Yes')],
        'performance': [('Performance',_cpu),('Camera',_rear),('Battery',_bat),('Display',_disp)],
    }

def seed_smartphones3():
    conn = get_db_connection()
    for (_n,_b,_p,_o,_cpu,_ram,_ssd,_disp,_rear,_front,_bat,_chg,_desc) in SMARTPHONES3:
        if conn.execute("SELECT id FROM products WHERE name = ?", (_n,)).fetchone():
            continue
        disc = round((_o - _p) / _o * 100) if _o else 0
        conn.execute("""
            INSERT INTO products (name, brand, category, description, price, old_price, discount, rating, reviews, image, stock, best_seller, new_arrival, ram_storage)
            VALUES (?, ?, 'smartphones', ?, ?, ?, ?, 4, 0, NULL, 25, 0, 1, ?)
        """, (_n, _b, _desc, _p, _o, disc, _ram + ' + ' + _ssd))
    conn.commit()
    conn.close()

LAPTOPS4 = [
 ('ASUS ROG Zephyrus G16','ASUS',159999,174999,'Intel Core i9-13900H','32GB LPDDR5X','1TB SSD','NVIDIA RTX 4070 8GB GDDR6','16" QHD+ OLED 240Hz','240Hz','90Wh (up to 6 hrs)','Windows 11 Home','1.9 kg','High-end 1440p gaming (RTX 4070)','Excellent multitasking','Excellent for coding','4K/1440p editing'),
 ('ASUS Zenbook Duo 14','ASUS',129999,144999,'Intel Core Ultra 9 185H','32GB LPDDR5X','1TB SSD','Integrated Intel Arc','14" 2.8K OLED 90Hz + 12.7" dual','90Hz','75Wh (up to 9 hrs)','Windows 11 Pro','1.6 kg','Light gaming','Excellent multitasking','Excellent for coding','1440p editing'),
 ('ASUS ExpertBook B5','ASUS',89999,99999,'Intel Core Ultra 7 155H','16GB LPDDR5X','1TB SSD','Integrated Intel Arc','14" 2.2K IPS 60Hz','60Hz','63Wh (up to 10 hrs)','Windows 11 Pro','1.2 kg','Light gaming','Excellent business multitasking','Great for coding','1080p editing'),
 ('Lenovo ThinkPad P1 Gen 7','Lenovo',199999,219999,'Intel Core i7-14700H','32GB DDR5','1TB SSD','NVIDIA RTX 3500 Ada 12GB','16" 4K OLED 60Hz','60Hz','90Wh (up to 7 hrs)','Windows 11 Pro','1.8 kg','3D/4K creator editing','Outstanding multitasking','Outstanding for coding','4K/3D editing'),
 ('Lenovo ThinkBook 16 Gen 5','Lenovo',69999,79999,'Intel Core i5-13500H','16GB DDR5','512GB SSD','Integrated Intel Iris Xe','16" WUXGA IPS 60Hz','60Hz','71Wh (up to 9 hrs)','Windows 11 Home','1.9 kg','Light gaming','Very good multitasking','Great for coding','1080p editing'),
 ('Lenovo Legion Slim 5','Lenovo',109999,124999,'AMD Ryzen 7 8845HS','16GB DDR5','1TB SSD','NVIDIA RTX 4060 8GB GDDR6','14.5" WQXGA 165Hz','165Hz','84Wh (up to 6 hrs)','Windows 11 Home','1.9 kg','High-end 1440p gaming (RTX 4060)','Excellent multitasking','Excellent for coding','1440p editing'),
 ('Lenovo Yoga 9i','Lenovo',119999,134999,'Intel Core Ultra 7 155H','16GB LPDDR5X','1TB SSD','Integrated Intel Arc','14" 2.8K OLED 120Hz touch','120Hz','75Wh (up to 9 hrs)','Windows 11 Home','1.4 kg','Light gaming','Excellent multitasking','Great for coding','1440p editing'),
 ('Dell XPS 14','Dell',149999,164999,'Intel Core Ultra 7 155H','16GB LPDDR5X','1TB SSD','NVIDIA RTX 4050 6GB GDDR6','14.5" FHD+ 120Hz','120Hz','69Wh (up to 8 hrs)','Windows 11 Home','1.7 kg','Moderate 1440p gaming (RTX 4050)','Excellent multitasking','Excellent for coding','1440p editing'),
 ('Dell Latitude 9450','Dell',129999,139999,'Intel Core Ultra 7 165H','16GB LPDDR5X','1TB SSD','Integrated Intel Arc','14" QHD+ 60Hz','60Hz','57Wh (up to 11 hrs)','Windows 11 Pro','1.3 kg','Light gaming','Excellent business multitasking','Great for coding','1080p editing'),
 ('Dell Precision 3591','Dell',109999,119999,'Intel Core i7-13700H','32GB DDR5','1TB SSD','NVIDIA RTX 2000 Ada 8GB','15.6" FHD 60Hz','60Hz','72Wh (up to 8 hrs)','Windows 11 Pro','1.8 kg','3D/4K creator editing','Outstanding multitasking','Outstanding for coding','4K/3D editing'),
 ('HP Spectre x360 16','HP',139999,154999,'Intel Core Ultra 7 155H','16GB LPDDR5X','1TB SSD','Integrated Intel Arc','16" 2.8K OLED 120Hz touch','120Hz','68Wh (up to 9 hrs)','Windows 11 Home','1.8 kg','Light gaming','Excellent multitasking','Great for coding','1440p editing'),
 ('HP ZBook Firefly 14','HP',99999,109999,'Intel Core Ultra 7 155H','16GB LPDDR5X','1TB SSD','Integrated Intel Arc','14" 2.2K IPS 60Hz','60Hz','64Wh (up to 10 hrs)','Windows 11 Pro','1.4 kg','Light gaming','Excellent business multitasking','Great for coding','1080p editing'),
 ('HP Omen Transcend 14','HP',119999,134999,'Intel Core Ultra 9 185H','16GB LPDDR5X','1TB SSD','NVIDIA RTX 4060 8GB GDDR6','14" 2.8K OLED 120Hz','120Hz','71Wh (up to 6 hrs)','Windows 11 Home','1.6 kg','High-end 1440p gaming (RTX 4060)','Excellent multitasking','Excellent for coding','1440p editing'),
 ('Acer Swift 16 AI','Acer',64999,74999,'Intel Core Ultra 5 125H','16GB LPDDR5X','1TB SSD','Integrated Intel Arc','16" 3.2K OLED 120Hz','120Hz','65Wh (up to 9 hrs)','Windows 11 Home','1.6 kg','Light gaming','Excellent multitasking','Great for coding','1440p editing'),
 ('Acer Aspire 5','Acer',39999,45999,'Intel Core i5-1335U','8GB DDR4','512GB SSD','Integrated Intel Iris Xe','15.6" FHD 60Hz','60Hz','50Wh (up to 8 hrs)','Windows 11 Home','1.8 kg','Light gaming','Good multitasking','Good for coding','1080p editing'),
 ('Acer Predator Helios Neo 14','Acer',109999,124999,'Intel Core i7-13700H','16GB DDR5','1TB SSD','NVIDIA RTX 4050 6GB GDDR6','14.5" WQXGA 165Hz','165Hz','76Wh (up to 6 hrs)','Windows 11 Home','2.0 kg','Strong 1440p gaming (RTX 4050)','Good multitasking','Good for coding','1440p editing'),
 ('MSI Prestige 16','MSI',89999,99999,'Intel Core Ultra 7 155H','16GB LPDDR5X','1TB SSD','Integrated Intel Arc','16" 4K OLED 60Hz','60Hz','99Wh (up to 10 hrs)','Windows 11 Pro','1.6 kg','Light gaming','Excellent multitasking','Great for coding','4K editing'),
 ('MSI Vector 16','MSI',99999,114999,'Intel Core i7-13620H','16GB DDR5','1TB SSD','NVIDIA RTX 4060 8GB GDDR6','16" QHD+ 240Hz','240Hz','90Wh (up to 5 hrs)','Windows 11 Home','2.4 kg','High-end 1440p gaming (RTX 4060)','Excellent multitasking','Excellent for coding','1440p editing'),
 ('Samsung Galaxy Book4 Ultra','Samsung',149999,164999,'Intel Core Ultra 7 155H','16GB LPDDR5X','1TB SSD','NVIDIA RTX 4050 6GB GDDR6','16" 3K AMOLED 120Hz','120Hz','76Wh (up to 9 hrs)','Windows 11 Home','1.8 kg','Moderate 1440p gaming (RTX 4050)','Excellent multitasking','Great for coding','1440p editing'),
 ('Apple MacBook Pro 14 M3','Apple',169999,179999,'Apple M3 Pro (11-core)','18GB Unified','512GB SSD','Apple M3 Pro GPU (14-core)','14.2" Liquid Retina XDR 120Hz','120Hz','72.4Wh (up to 22 hrs)','macOS','1.6 kg','Light gaming (macOS)','Outstanding multitasking','Outstanding for coding','4K/8K editing'),
 ('Apple MacBook Air 13 M3','Apple',99999,109999,'Apple M3 (8-core)','8GB Unified','256GB SSD','Apple M3 GPU (8-core)','13.6" Liquid Retina','60Hz','52.6Wh (up to 18 hrs)','macOS','1.24 kg','Light gaming (macOS)','Excellent multitasking','Excellent for coding','4K editing'),
 ('ASUS Vivobook Pro 15','ASUS',59999,69999,'Intel Core i5-13500H','16GB DDR4','512GB SSD','Integrated Intel Iris Xe','15.6" 2.8K OLED 120Hz','120Hz','50Wh (up to 8 hrs)','Windows 11 Home','1.8 kg','Light gaming','Very good multitasking','Great for coding','1440p editing'),
 ('Lenovo IdeaPad Gaming 3','Lenovo',54999,64999,'Intel Core i5-12450H','16GB DDR4','512GB SSD','NVIDIA RTX 2050 4GB GDDR6','15.6" FHD 120Hz','120Hz','45Wh (up to 5 hrs)','Windows 11 Home','2.3 kg','Moderate 1080p gaming (RTX 2050)','Good multitasking','Good for coding','1080p editing'),
 ('HP Pavilion Aero 13','HP',74999,84999,'AMD Ryzen 7 7735U','16GB LPDDR4X','1TB SSD','Integrated Radeon 680M','13.3" WUXGA IPS 60Hz','60Hz','51Wh (up to 10 hrs)','Windows 11 Home','1.0 kg','Light gaming','Excellent multitasking','Great for coding','1080p editing'),
 ('Dell Inspiron 16','Dell',49999,57999,'Intel Core i5-1335U','16GB DDR4','512GB SSD','Integrated Intel Iris Xe','16" FHD+ 60Hz','60Hz','54Wh (up to 8 hrs)','Windows 11 Home','1.9 kg','Light gaming','Very good multitasking','Great for coding','1080p editing'),
 ('Acer Swift Go 16','Acer',59999,69999,'Intel Core Ultra 5 125H','16GB LPDDR5X','1TB SSD','Integrated Intel Arc','16" 3.2K OLED 120Hz','120Hz','65Wh (up to 9 hrs)','Windows 11 Home','1.6 kg','Light gaming','Excellent multitasking','Great for coding','1440p editing'),
 ('MSI Summit E13','MSI',79999,89999,'Intel Core i7-13700H','16GB LPDDR5','1TB SSD','Integrated Intel Iris Xe','13.4" FHD+ 60Hz touch','60Hz','70Wh (up to 10 hrs)','Windows 11 Pro','1.4 kg','Light gaming','Excellent business multitasking','Great for coding','1080p editing'),
 ('Samsung Galaxy Book5 Pro','Samsung',109999,119999,'Intel Core Ultra 7 155H','16GB LPDDR5X','1TB SSD','Integrated Intel Arc','14" 2.8K AMOLED 120Hz','120Hz','63Wh (up to 10 hrs)','Windows 11 Home','1.2 kg','Light gaming','Excellent multitasking','Great for coding','1440p editing'),
 ('Apple MacBook Pro 16 M3','Apple',249999,269999,'Apple M3 Max (16-core)','36GB Unified','1TB SSD','Apple M3 Max GPU (40-core)','16.2" Liquid Retina XDR 120Hz','120Hz','100Wh (up to 22 hrs)','macOS','2.2 kg','Light gaming (macOS)','Outstanding multitasking','Outstanding for coding','4K/8K editing'),
 ('ASUS Zenbook 14X','ASUS',84999,94999,'Intel Core i7-13700H','16GB LPDDR5','1TB SSD','Integrated Intel Iris Xe','14.5" 2.8K 120Hz','120Hz','70Wh (up to 9 hrs)','Windows 11 Home','1.7 kg','Light gaming','Excellent multitasking','Great for coding','1440p editing'),
 ('Lenovo ThinkPad E14','Lenovo',54999,64999,'Intel Core i5-1335U','16GB DDR4','512GB SSD','Integrated Intel Iris Xe','14" FHD 60Hz','60Hz','57Wh (up to 9 hrs)','Windows 11 Home','1.6 kg','Light gaming','Good business multitasking','Good for coding','1080p editing'),
 ('HP EliteBook 860 G11','HP',99999,109999,'Intel Core Ultra 5 125H','16GB LPDDR5X','1TB SSD','Integrated Intel Arc','16" WUXGA 60Hz','60Hz','56Wh (up to 10 hrs)','Windows 11 Pro','1.5 kg','Light gaming','Excellent business multitasking','Great for coding','1080p editing'),
 ('Dell Latitude 5450','Dell',74999,84999,'Intel Core Ultra 5 125H','16GB DDR5','512GB SSD','Integrated Intel Arc','14" FHD+ 60Hz','60Hz','57Wh (up to 10 hrs)','Windows 11 Pro','1.4 kg','Light gaming','Excellent business multitasking','Great for coding','1080p editing'),
 ('Acer Extensa 15','Acer',29999,34999,'Intel Core i3-1215U','8GB DDR4','256GB SSD','Integrated Intel UHD','15.6" FHD 60Hz','60Hz','40Wh (up to 6 hrs)','Windows 11 Home','1.8 kg','Light gaming','Basic multitasking','Good for coding','1080p editing'),
 ('MSI Cyborg 15','MSI',44999,52999,'Intel Core i5-12450H','16GB DDR4','512GB SSD','NVIDIA RTX 2050 4GB GDDR6','15.6" FHD 144Hz','144Hz','53Wh (up to 5 hrs)','Windows 11 Home','2.2 kg','Moderate 1080p gaming (RTX 2050)','Good multitasking','Good for coding','1080p editing'),
]
for _l in LAPTOPS4:
    _n,_b,_p,_o,_cpu,_ram,_ssd,_gpu,_disp,_ref,_bat,_os,_wt,_game,_multi,_code,_vid = _l
    PRODUCT_EXTRAS[_n] = {
        'specs': [('Brand',_b),('Processor',_cpu),('RAM',_ram),('Storage',_ssd),('Graphics',_gpu),('Display',_disp),('Refresh',_ref),('Battery',_bat),('OS',_os),('Weight',_wt)],
        'performance': [('CPU',_cpu),('GPU',_gpu),('Gaming',_game),('Programming',_code),('Video',_vid),('Multitasking',_multi),('Battery',_bat)],
    }

def seed_laptops4():
    conn = get_db_connection()
    for (_n,_b,_p,_o,_cpu,_ram,_ssd,_gpu,_disp,_ref,_bat,_os,_wt,_game,_multi,_code,_vid) in LAPTOPS4:
        if conn.execute("SELECT id FROM products WHERE name = ?", (_n,)).fetchone():
            continue
        disc = round((_o - _p) / _o * 100) if _o else 0
        conn.execute("""
            INSERT INTO products (name, brand, category, description, price, old_price, discount, rating, reviews, image, stock, best_seller, new_arrival, ram_storage)
            VALUES (?, ?, 'laptops', ?, ?, ?, ?, 4, 0, NULL, 20, 0, 1, ?)
        """, (_n, _b, f'{_cpu} | {_ram} | {_ssd} | {_gpu} | {_disp}', _p, _o, disc, _ram + ' + ' + _ssd))
    conn.commit()
    conn.close()

HEADPHONES3 = [
 ('Bose QuietComfort Ultra Earbuds','Bose',19999,22999,'6mm','Up to 24 hrs (case)','Bluetooth 5.3','Yes (ANC)','Yes (mic)','USB-C (~1.5 hrs)','Premium ANC earbuds.'),
 ('Bose Sport Earbuds','Bose',12999,15999,'6mm','Up to 20 hrs (case)','Bluetooth 5.1','No','Yes (mic)','USB-C (~1.5 hrs)','Sport-focused earbuds.'),
 ('Sennheiser HD 620S','Sennheiser',14990,16990,'40mm','Wired','Wired','No','Yes (mic)','Wired','Closed-back audiophile.'),
 ('Sennheiser HD 599','Sennheiser',9990,11990,'50mm','Wired','Wired','No','Yes (mic)','Wired','Open-back over-ear.'),
 ('Sennheiser HD 458BT','Sennheiser',7990,9990,'40mm','Up to 30 hrs','Bluetooth 5.0','Yes (ANC)','Yes (mic)','USB-C (~2 hrs)','Wireless ANC.'),
 ('JBL Tour Pro 2','JBL',17999,20999,'40mm','Up to 50 hrs','Bluetooth 5.3','Yes (ANC)','Yes (mic)','USB-C (~2 hrs)','Premium ANC with smart case.'),
 ('JBL Live Pro 2','JBL',9999,12999,'40mm','Up to 40 hrs','Bluetooth 5.2','Yes (ANC)','Yes (mic)','USB-C (~2 hrs)','ANC earbuds.'),
 ('JBL Tune 230NC','JBL',4999,6999,'6mm','Up to 40 hrs (case)','Bluetooth 5.2','Yes (ANC)','Yes (mic)','USB-C (~1.5 hrs)','ANC earbuds.'),
 ('JBL Wave Beam','JBL',2999,3999,'8mm','Up to 20 hrs (case)','Bluetooth 5.2','No','Yes (mic)','USB-C (~1.5 hrs)','Budget TWS.'),
 ('Sony WF-C500','Sony',4999,6999,'5mm','Up to 20 hrs (case)','Bluetooth 5.0','No','Yes (mic)','USB-C (~1.5 hrs)','Compact TWS.'),
 ('Sony WH-CH520','Sony',2999,4999,'30mm','Up to 50 hrs','Bluetooth 5.2','No','Yes (mic)','USB-C (~2 hrs)','Wireless on-ear.'),
 ('Apple AirPods 3','Apple',14900,17900,'Custom','Up to 30 hrs (case)','Bluetooth 5.0','No','Yes (mic)','Lightning (~1 hr)','Open-fit earbuds.'),
 ('Samsung Galaxy Buds2','Samsung',8999,11999,'11mm','Up to 20 hrs (case)','Bluetooth 5.2','Yes (ANC)','Yes (mic)','USB-C (~1.5 hrs)','ANC earbuds.'),
 ('Samsung Galaxy Buds+','Samsung',5999,7999,'11mm','Up to 22 hrs (case)','Bluetooth 5.0','No','Yes (mic)','USB-C (~1.5 hrs)','Classic earbuds.'),
 ('OnePlus Nord Buds 3','OnePlus',1999,2999,'13mm','Up to 49 hrs (case)','Bluetooth 5.4','No','Yes (mic)','USB-C (~1.5 hrs)','Budget TWS.'),
 ('OnePlus Buds Ace 2','OnePlus',2499,3499,'13mm','Up to 36 hrs (case)','Bluetooth 5.3','No','Yes (mic)','USB-C (~1.5 hrs)','Budget earbuds.'),
 ('Realme Buds Air 3','Realme',1999,2999,'10mm','Up to 30 hrs (case)','Bluetooth 5.2','No','Yes (mic)','USB-C (~1.5 hrs)','Budget TWS.'),
 ('Realme Buds T300','Realme',1499,2499,'12.4mm','Up to 28 hrs (case)','Bluetooth 5.3','No','Yes (mic)','USB-C (~1.5 hrs)','Budget earbuds.'),
 ('Nothing Ear 2','Nothing',7999,9999,'11mm','Up to 40 hrs (case)','Bluetooth 5.3','Yes (ANC)','Yes (mic)','USB-C (~1 hr)','Design ANC earbuds.'),
 ('Sennheiser Momentum TW 3','Sennheiser',14990,17990,'7mm','Up to 24 hrs (case)','Bluetooth 5.2','Yes (ANC)','Yes (mic)','USB-C (~1.5 hrs)','Audiophile ANC earbuds.'),
 ('JBL Endurance Race','JBL',6999,8999,'6mm','Up to 30 hrs (case)','Bluetooth 5.2','No','Yes (mic)','USB-C (~1.5 hrs)','Sport earbuds IP67.'),
 ('JBL Reflect Flow 2','JBL',5999,7999,'6.8mm','Up to 24 hrs (case)','Bluetooth 5.0','Yes (ANC)','Yes (mic)','USB-C (~1.5 hrs)','Sport ANC earbuds.'),
 ('boAt Airdopes 411','boAt',1299,1999,'13mm','Up to 40 hrs (case)','Bluetooth 5.3','No','Yes (mic)','USB-C (~1.5 hrs)','Budget TWS.'),
 ('boAt Rockerz 255','boAt',1499,2499,'10mm','Up to 15 hrs','Bluetooth 5.0','No','Yes (mic)','Micro-USB (~1.5 hrs)','Neckband wireless.'),
 ('Noise Buds VS104','Noise',999,1599,'13mm','Up to 45 hrs (case)','Bluetooth 5.2','No','Yes (mic)','USB-C (~1.5 hrs)','Budget TWS.'),
 ('Noise Two Buds','Noise',1299,1999,'13mm','Up to 40 hrs (case)','Bluetooth 5.2','No','Yes (mic)','USB-C (~1.5 hrs)','Budget earbuds.'),
 ('Sony WF-SP800N','Sony',5999,7999,'5mm','Up to 26 hrs (case)','Bluetooth 5.0','Yes (ANC)','Yes (mic)','USB-C (~1.5 hrs)','Sport ANC earbuds.'),
 ('JBL Tune 130NC','JBL',4999,6999,'6mm','Up to 40 hrs (case)','Bluetooth 5.2','Yes (ANC)','Yes (mic)','USB-C (~1.5 hrs)','ANC earbuds.'),
 ('Sennheiser IE 200','Sennheiser',11990,13990,'7mm','Wired','Wired','No','Yes (mic)','Wired','Audiophile IEM.'),
 ('Moondrop Aria','Moondrop',6999,8999,'10mm','Wired','Wired','No','Yes (mic)','Wired','Audiophile IEM.'),
 ('Moondrop Chu','Moondrop',2999,3999,'10mm','Wired','Wired','No','Yes (mic)','Wired','Budget IEM.'),
 ('KZ ZSN Pro','KZ',1999,2999,'10mm hybrid','Wired','Wired','No','Yes (mic)','Wired','Hybrid driver IEM.'),
 ('Soundcore Liberty 4 NC','Anker',5999,7999,'9mm','Up to 50 hrs (case)','Bluetooth 5.2','Yes (ANC)','Yes (mic)','USB-C (~1.5 hrs)','ANC earbuds.'),
 ('Soundcore P20i','Anker',1999,2999,'10mm','Up to 30 hrs (case)','Bluetooth 5.3','No','Yes (mic)','USB-C (~1.5 hrs)','Budget TWS.'),
 ('Edifier NeoBuds Pro 2','Edifier',8999,11999,'10mm','Up to 24 hrs (case)','Bluetooth 5.3','Yes (ANC)','Yes (mic)','USB-C (~1.5 hrs)','ANC earbuds.'),
 ('Edifier X3','Edifier',2999,3999,'6mm','Up to 24 hrs (case)','Bluetooth 5.2','No','Yes (mic)','USB-C (~1.5 hrs)','Budget TWS.'),
 ('OnePlus Buds Z','OnePlus',2999,3999,'10mm','Up to 20 hrs','Bluetooth 5.0','No','Yes (mic)','USB-C (~1.5 hrs)','Budget earbuds.'),
 ('Realme Buds Air 5 Pro','Realme',2499,3499,'11mm','Up to 40 hrs (case)','Bluetooth 5.3','Yes (ANC)','Yes (mic)','USB-C (~1.5 hrs)','ANC earbuds.'),
 ('Oppo Enco Air 4','OPPO',1999,2999,'13mm','Up to 40 hrs (case)','Bluetooth 5.3','No','Yes (mic)','USB-C (~1.5 hrs)','Budget TWS.'),
 ('Oppo Enco X2','OPPO',5999,7999,'11mm','Up to 30 hrs (case)','Bluetooth 5.2','Yes (ANC)','Yes (mic)','USB-C (~1.5 hrs)','ANC earbuds.'),
 ('Huawei FreeBuds 5','Huawei',7999,9999,'11mm','Up to 30 hrs (case)','Bluetooth 5.2','Yes (ANC)','Yes (mic)','USB-C (~1.5 hrs)','ANC earbuds.'),
 ('Huawei FreeClip','Huawei',8999,10999,'10mm','Up to 36 hrs (case)','Bluetooth 5.3','No','Yes (mic)','USB-C (~1.5 hrs)','Open-ear clip earbuds.'),
 ('Honor Earbuds X5','Honor',1999,2999,'12mm','Up to 40 hrs (case)','Bluetooth 5.2','No','Yes (mic)','USB-C (~1.5 hrs)','Budget TWS.'),
 ('Xiaomi Buds 5','Xiaomi',4999,6999,'11mm','Up to 40 hrs (case)','Bluetooth 5.3','Yes (ANC)','Yes (mic)','USB-C (~1.5 hrs)','ANC earbuds.'),
 ('Redmi Buds 6','Redmi',1999,2999,'12mm','Up to 40 hrs (case)','Bluetooth 5.3','No','Yes (mic)','USB-C (~1.5 hrs)','Budget TWS.'),
 ('Realme Buds Wireless 3','Realme',1999,2999,'13.4mm','Up to 24 hrs','Bluetooth 5.4','No','Yes (mic)','USB-C (~1.5 hrs)','Neckband wireless.'),
 ('boAt Airdopes 311','boAt',1199,1799,'13mm','Up to 40 hrs (case)','Bluetooth 5.3','No','Yes (mic)','USB-C (~1.5 hrs)','Budget TWS.'),
 ('Noise ColorFit Buds','Noise',1499,2299,'13mm','Up to 40 hrs (case)','Bluetooth 5.2','No','Yes (mic)','USB-C (~1.5 hrs)','Budget TWS.'),
 ('Sony MDR-7506','Sony',6999,8999,'40mm','Wired','Wired','No','Yes (mic)','Wired','Studio monitor.'),
 ('Audio-Technica ATH-M20x','Audio-Technica',4999,5999,'40mm','Wired','Wired','No','Yes (mic)','Wired','Entry studio monitor.'),
]
for _h in HEADPHONES3:
    _n,_b,_p,_o,_drv,_bat,_bt,_anc,_mic,_chg,_desc = _h
    PRODUCT_EXTRAS[_n] = {
        'specs': [('Brand',_b),('Driver Size',_drv),('Battery Life',_bat),('Bluetooth',_bt),('Noise Cancellation',_anc),('Microphone',_mic),('Charging Time',_chg)],
        'performance': [('Sound Quality',_desc),('Battery',_bat),('Connectivity',_bt),('ANC',_anc)],
    }

def seed_headphones3():
    conn = get_db_connection()
    for (_n,_b,_p,_o,_drv,_bat,_bt,_anc,_mic,_chg,_desc) in HEADPHONES3:
        if conn.execute("SELECT id FROM products WHERE name = ?", (_n,)).fetchone():
            continue
        disc = round((_o - _p) / _o * 100) if _o else 0
        conn.execute("""
            INSERT INTO products (name, brand, category, description, price, old_price, discount, rating, reviews, image, stock, best_seller, new_arrival, ram_storage)
            VALUES (?, ?, 'headphones', ?, ?, ?, ?, 4, 0, NULL, 25, 0, 1, ?)
        """, (_n, _b, _desc, _p, _o, disc, _drv + ' | ' + _bat))
    conn.commit()
    conn.close()

SMARTWATCHES3 = [
 ('Apple Watch SE 2','Apple',27900,32900,'1.78" Retina OLED','Up to 18 hrs','Bluetooth 5.3','Yes (GPS)','Yes','Yes','Yes','50m (WR50)','100+ modes','Affordable Apple Watch.'),
 ('Apple Watch Series 8','Apple',34900,39900,'1.9" LTPO OLED','Up to 18 hrs','Bluetooth 5.3','Yes (GPS)','Yes','Yes','Yes','50m (WR50)','100+ modes','Classic Apple Watch.'),
 ('Samsung Galaxy Watch6','Samsung',19999,22999,'1.5" Super AMOLED','Up to 40 hrs','Bluetooth 5.3','Yes (GPS)','Yes','Yes','Yes','5ATM + IP68','100+ modes','Wear OS smartwatch.'),
 ('Samsung Galaxy Watch6 Classic','Samsung',29999,32999,'1.5" Super AMOLED','Up to 40 hrs','Bluetooth 5.3','Yes (GPS)','Yes','Yes','Yes','5ATM + IP68','100+ modes','Classic bezel.'),
 ('Samsung Galaxy Watch5','Samsung',16999,19999,'1.4" Super AMOLED','Up to 40 hrs','Bluetooth 5.2','Yes (GPS)','Yes','Yes','Yes','5ATM + IP68','90+ modes','Wear OS value.'),
 ('Noise ColorFit Pro 4','Noise',1999,2999,'1.78" AMOLED','Up to 7 days','Bluetooth 5.2','No','Yes','Yes','Yes','IP68','60+ modes','AMOLED calling.'),
 ('Noise Force 1','Noise',1599,2499,'1.7" AMOLED','Up to 7 days','Bluetooth 5.1','No','Yes','Yes','Yes','IP67','50+ modes','AMOLED smartwatch.'),
 ('Noise Halo 2','Noise',2999,3999,'1.85" AMOLED','Up to 7 days','Bluetooth 5.3','No','Yes','Yes','Yes','IP68','60+ modes','Premium AMOLED.'),
 ('boAt Wave 5','boAt',1499,2199,'1.83" LCD','Up to 7 days','Bluetooth 5.3','No','Yes','Yes','Yes','IP68','60+ modes','HD smartwatch.'),
 ('boAt Xtend 2','boAt',1999,2799,'1.78" AMOLED','Up to 7 days','Bluetooth 5.3','No','Yes','Yes','Yes','IP68','60+ modes','AMOLED calling.'),
 ('Amazfit Active 3','Amazfit',9999,12999,'1.75" AMOLED','Up to 14 days','Bluetooth 5.2','Yes (GPS)','Yes','Yes','Yes','5ATM','150+ modes','GPS smartwatch.'),
 ('Amazfit GTR 5','Amazfit',14999,17999,'1.43" AMOLED','Up to 14 days','Bluetooth 5.2','Yes (GPS)','Yes','Yes','Yes','5ATM','150+ modes','Round AMOLED.'),
 ('Amazfit GTS 5','Amazfit',12999,15999,'1.75" AMOLED','Up to 12 days','Bluetooth 5.2','Yes (GPS)','Yes','Yes','Yes','5ATM','140+ modes','Slim AMOLED.'),
 ('Amazfit T-Rex 4','Amazfit',26999,29999,'1.5" AMOLED','Up to 27 days','Bluetooth 5.2','Yes (GPS)','Yes','Yes','Yes','10ATM','170+ modes','Rugged smartwatch.'),
 ('Garmin Forerunner 255','Garmin',34999,39999,'1.3" MIP','Up to 14 days','Bluetooth 5.0','Yes (multi-GNSS)','Yes','Yes','Yes','5ATM','30+ sports','Running GPS.'),
 ('Garmin Forerunner 965','Garmin',59999,64999,'1.4" AMOLED','Up to 23 days','Bluetooth 5.0','Yes (multi-GNSS)','Yes','Yes','Yes','5ATM','40+ sports','Premium running.'),
 ('Garmin Epix Pro','Garmin',79999,84999,'1.4" AMOLED','Up to 16 days','Bluetooth 5.0','Yes (multi-GNSS)','Yes','Yes','Yes','10ATM','40+ sports','Premium multisport.'),
 ('Fastrack Reflex 5','Fastrack',1999,2799,'1.2" LCD','Up to 7 days','Bluetooth 5.2','No','Yes','Yes','Yes','IP68','50+ modes','Calling smartwatch.'),
 ('Fastrack Limitless 2','Fastrack',3999,5499,'1.95" AMOLED','Up to 7 days','Bluetooth 5.3','No','Yes','Yes','Yes','IP68','60+ modes','Big AMOLED.'),
 ('Fire-Boltt Ninja 4','Fire-Boltt',1799,2799,'1.69" LCD','Up to 7 days','Bluetooth 5.3','No','Yes','Yes','Yes','IP67','50+ modes','Calling smartwatch.'),
 ('Fire-Boltt Dazzle 2','Fire-Boltt',1499,2299,'1.28" LCD','Up to 7 days','Bluetooth 5.2','No','Yes','Yes','Yes','IP67','40+ modes','Budget smartwatch.'),
 ('CMF Watch Pro 4','CMF',7999,9999,'1.96" AMOLED','Up to 11 days','Bluetooth 5.2','Yes (GPS)','Yes','Yes','Yes','5ATM','110+ modes','AMOLED GPS.'),
 ('Redmi Watch 8','Redmi',6999,8999,'2.07" AMOLED','Up to 12 days','Bluetooth 5.3','Yes (GPS)','Yes','Yes','Yes','5ATM','150+ modes','Big AMOLED GPS.'),
 ('Redmi Watch 7 Lite','Redmi',3999,4999,'1.97" LCD','Up to 12 days','Bluetooth 5.3','No','Yes','Yes','Yes','5ATM','140+ modes','Budget big screen.'),
 ('Oppo Watch X3','OPPO',32999,36999,'1.5" LTPO AMOLED','Up to 5 days','Bluetooth 5.2','Yes (GPS)','Yes','Yes','Yes','5ATM','100+ modes','Premium Wear OS.'),
 ('Vivo Watch 5','Vivo',21999,24999,'1.85" AMOLED','Up to 14 days','Bluetooth 5.3','Yes (GPS)','Yes','Yes','Yes','5ATM','100+ modes','Big AMOLED.'),
 ('OnePlus Watch 4','OnePlus',24999,27999,'1.5" LTPO AMOLED','Up to 16 days','Bluetooth 5.3','Yes (GPS)','Yes','Yes','Yes','5ATM','100+ modes','Premium Wear OS.'),
 ('Realme Watch 6','Realme',5999,7999,'1.97" AMOLED','Up to 12 days','Bluetooth 5.3','Yes (GPS)','Yes','Yes','Yes','5ATM','140+ modes','Big AMOLED.'),
 ('Huawei Watch GT 5','Huawei',19999,22999,'1.43" AMOLED','Up to 14 days','Bluetooth 5.2','Yes (GPS)','Yes','Yes','Yes','5ATM','100+ modes','AMOLED GPS.'),
 ('Honor Watch 5','Honor',16999,19999,'1.43" AMOLED','Up to 14 days','Bluetooth 5.2','Yes (GPS)','Yes','Yes','Yes','5ATM','100+ modes','AMOLED GPS.'),
 ('Amazfit Bip 7','Amazfit',4999,6999,'1.97" AMOLED','Up to 14 days','Bluetooth 5.2','Yes (GPS)','Yes','Yes','Yes','5ATM','140+ modes','Big AMOLED.'),
 ('Noise ColorFit Qube 2','Noise',1999,2999,'1.8" LCD','Up to 40 hrs (case)','Bluetooth 5.2','No','Yes','Yes','Yes','IP67','50+ modes','Budget smartwatch.'),
 ('boAt Wave 6','boAt',1699,2399,'1.83" LCD','Up to 7 days','Bluetooth 5.3','No','Yes','Yes','Yes','IP68','60+ modes','HD smartwatch.'),
 ('Fastrack Astor 2','Fastrack',2999,3999,'1.39" AMOLED','Up to 7 days','Bluetooth 5.3','No','Yes','Yes','Yes','IP68','60+ modes','AMOLED smartwatch.'),
 ('Fire-Boltt Gladiator 2','Fire-Boltt',1999,2999,'1.28" LCD','Up to 7 days','Bluetooth 5.2','No','Yes','Yes','Yes','IP67','40+ modes','Rugged smartwatch.'),
 ('Redmi Watch 6 Active','Redmi',2999,3999,'1.8" LCD','Up to 7 days','Bluetooth 5.3','No','Yes','Yes','Yes','IP68','50+ modes','Entry smartwatch.'),
 ('Samsung Galaxy Watch4','Samsung',14999,17999,'1.4" Super AMOLED','Up to 40 hrs','Bluetooth 5.0','Yes (GPS)','Yes','Yes','Yes','5ATM + IP68','90+ modes','Wear OS value.'),
 ('Apple Watch Series 6','Apple',24900,29900,'1.78" LTPO OLED','Up to 18 hrs','Bluetooth 5.0','Yes (GPS)','Yes','Yes','Yes','50m (WR50)','100+ modes','Classic Apple Watch.'),
 ('Garmin Venu 3','Garmin',39999,44999,'1.4" AMOLED','Up to 14 days','Bluetooth 5.0','Yes (GPS)','Yes','Yes','Yes','5ATM','30+ sports','AMOLED GPS.'),
 ('Garmin Instinct 2','Garmin',29999,34999,'1.1" MIP','Up to 21 days','Bluetooth 5.0','Yes (multi-GNSS)','Yes','Yes','Yes','10ATM','30+ sports','Rugged GPS.'),
 ('Amazfit GTS 4','Amazfit',11999,14999,'1.75" AMOLED','Up to 12 days','Bluetooth 5.2','Yes (GPS)','Yes','Yes','Yes','5ATM','150+ modes','Slim AMOLED.'),
 ('Oppo Watch 5','OPPO',27999,30999,'1.5" LTPO AMOLED','Up to 5 days','Bluetooth 5.2','Yes (GPS)','Yes','Yes','Yes','5ATM','100+ modes','Premium Wear OS.'),
 ('Vivo Watch GT 2','Vivo',17999,20999,'1.85" AMOLED','Up to 14 days','Bluetooth 5.3','Yes (GPS)','Yes','Yes','Yes','5ATM','100+ modes','Big AMOLED.'),
 ('OnePlus Watch 2','OnePlus',19999,22999,'1.43" AMOLED','Up to 10 days','Bluetooth 5.2','Yes (GPS)','Yes','Yes','Yes','5ATM','100+ modes','Wear OS.'),
 ('Realme Watch 3','Realme',3999,4999,'1.8" LCD','Up to 7 days','Bluetooth 5.2','No','Yes','Yes','Yes','IP68','50+ modes','Budget smartwatch.'),
 ('Huawei Watch 4','Huawei',17999,20999,'1.43" AMOLED','Up to 10 days','Bluetooth 5.2','Yes (GPS)','Yes','Yes','Yes','5ATM','100+ modes','AMOLED GPS.'),
 ('Honor Watch 4','Honor',13999,16999,'1.43" AMOLED','Up to 12 days','Bluetooth 5.2','Yes (GPS)','Yes','Yes','Yes','5ATM','100+ modes','AMOLED GPS.'),
 ('Redmi Watch 3','Redmi',2999,3999,'1.8" LCD','Up to 12 days','Bluetooth 5.3','No','Yes','Yes','Yes','5ATM','140+ modes','Budget smartwatch.'),
 ('Fastrack Reflex 6','Fastrack',2199,2999,'1.2" LCD','Up to 7 days','Bluetooth 5.3','No','Yes','Yes','Yes','IP68','50+ modes','Calling smartwatch.'),
 ('Noise ColorFit Pro 2','Noise',1499,2299,'1.69" LCD','Up to 7 days','Bluetooth 5.1','No','Yes','Yes','Yes','IP67','50+ modes','Budget smartwatch.'),
]
for _s in SMARTWATCHES3:
    _n,_b,_p,_o,_disp,_bat,_bt,_gps,_hr,_spo2,_sleep,_wr,_sports,_desc = _s
    PRODUCT_EXTRAS[_n] = {
        'specs': [('Brand',_b),('Display',_disp),('Battery',_bat),('Bluetooth',_bt),('GPS',_gps),('Heart Rate',_hr),('SpO2',_spo2),('Sleep',_sleep),('Water Resistance',_wr),('Sports Modes',_sports)],
        'performance': [('Display',_disp),('Battery',_bat),('Health',_hr + ' / SpO2 / Sleep'),('Connectivity',_bt)],
    }

def seed_smartwatches3():
    conn = get_db_connection()
    for (_n,_b,_p,_o,_disp,_bat,_bt,_gps,_hr,_spo2,_sleep,_wr,_sports,_desc) in SMARTWATCHES3:
        if conn.execute("SELECT id FROM products WHERE name = ?", (_n,)).fetchone():
            continue
        disc = round((_o - _p) / _o * 100) if _o else 0
        conn.execute("""
            INSERT INTO products (name, brand, category, description, price, old_price, discount, rating, reviews, image, stock, best_seller, new_arrival, ram_storage)
            VALUES (?, ?, 'smart-watches', ?, ?, ?, ?, 4, 0, NULL, 25, 0, 1, ?)
        """, (_n, _b, _desc, _p, _o, disc, _disp + ' | ' + _bat))
    conn.commit()
    conn.close()

def _phone_svg(brand, name):
    import html as _html
    color = BRAND_COLORS.get(brand, BRAND_COLORS['Other'])
    b = _html.escape(brand or '')
    n = _html.escape(name or '')
    name_size = 20 if len(name or '') <= 20 else 16
    return f'''<svg xmlns="http://www.w3.org/2000/svg" width="600" height="600" viewBox="0 0 600 600">
  <defs>
    <linearGradient id="bg" x1="0" y1="0" x2="1" y2="1">
      <stop offset="0" stop-color="#f8fafc"/><stop offset="1" stop-color="#eef2f7"/>
    </linearGradient>
  </defs>
  <rect width="600" height="600" fill="url(#bg)"/>
  <rect x="205" y="80" width="190" height="380" rx="30" fill="{color}"/>
  <rect x="218" y="93" width="164" height="354" rx="22" fill="#0b1020" opacity="0.92"/>
  <rect x="285" y="70" width="30" height="8" rx="4" fill="{color}"/>
  <circle cx="300" cy="110" r="5" fill="#1f2937"/>
  <text x="300" y="505" font-family="Arial, sans-serif" font-size="22" font-weight="700" fill="#1e293b" text-anchor="middle">{b}</text>
  <text x="300" y="535" font-family="Arial, sans-serif" font-size="{name_size}" fill="#475569" text-anchor="middle">{n}</text>
  <text x="300" y="568" font-family="Arial, sans-serif" font-size="13" fill="#94a3b8" text-anchor="middle">TechNova</text>
</svg>'''

def ensure_smartphone_images():
    conn = get_db_connection()
    rows = conn.execute("SELECT id, name, brand, image FROM products WHERE category='smartphones'").fetchall()
    folder = os.path.join('static', 'images', 'products')
    os.makedirs(folder, exist_ok=True)
    fixed = 0
    for r in rows:
        pid, name, brand, image = r['id'], r['name'], r['brand'], r['image']
        s = str(image) if image else ''
        def _local_exists():
            if not s or s.startswith('http'):
                return False
            rel = s[len('/static/'):] if s.startswith('/static/') else s
            return os.path.exists(os.path.join('static', rel))
        needs = (not s) or s.startswith('http') or (not _local_exists())
        if needs:
            local_abs = os.path.join('static', 'images', 'products', f'phone_{pid}.svg')
            with open(local_abs, 'w', encoding='utf-8') as f:
                f.write(_phone_svg(brand, name))
            conn.execute("UPDATE products SET image = ? WHERE id = ?",
                         (f'/static/images/products/phone_{pid}.svg', pid))
            fixed += 1
    conn.commit()
    conn.close()
    return fixed

def seed_smartphones_batch4():
    # Only VERIFIED models with genuine Indian prices/specs are included.
    # Unverified/unreleased models are intentionally excluded (no fabrication).
    conn = get_db_connection()
    samples = [
        ('Vivo Y21 5G', 'Vivo', 21999, 23999, '4GB + 128GB',
         '6.74" HD+ 120Hz LCD, MediaTek Dimensity 6300, 50MP AI rear camera, 5MP front, 6500mAh battery with 44W FlashCharge, Android 16 (OriginOS 6), IP65.', 30),
        ('Motorola Edge 70 Fusion', 'Motorola', 28949, 30999, '8GB + 128GB',
         '6.78" 1.5K 144Hz quad-curved AMOLED, Snapdragon 7s Gen 4, 50MP Sony LYT-710 OIS + 13MP ultrawide, 32MP front, 7000mAh, 68W TurboPower, IP68/IP69, Android 16 (Hello UI).', 25),
        ('Samsung Galaxy A07 5G', 'Samsung', 16299, 17999, '4GB + 128GB',
         '6.7" HD+ 120Hz PLS LCD, MediaTek Dimensity 6300, 50MP + 2MP rear, 8MP front, 6000mAh, 25W charging, Android 16 (One UI 8), IP54.', 40),
        ('Samsung Galaxy S26', 'Samsung', 87999, 99999, '12GB + 256GB',
         '6.3" FHD+ 120Hz LTPO AMOLED 2X, Exynos 2600, 50MP + 12MP ultrawide + 10MP 3x telephoto, 12MP front, 4300mAh, 25W wired + wireless, Android 16 (One UI 8.5), IP68.', 15),
        ('Samsung Galaxy S26+', 'Samsung', 114999, 119999, '12GB + 256GB',
         '6.7" QHD+ 120Hz LTPO AMOLED 2X, Exynos 2600, 50MP + 12MP ultrawide + 10MP 3x telephoto, 12MP front, 4900mAh, 45W charging, Android 16 (One UI 8.5), IP68.', 12),
        ('Redmi Note 15 Pro+ 5G', 'Redmi', 37999, 39999, '8GB + 256GB',
         '6.83" 1.5K 120Hz quad-curved AMOLED, Snapdragon 7s Gen 4, 200MP OIS main + 8MP ultrawide, 32MP front, 6500mAh, 100W HyperCharge, IP66/IP68/IP69, Android 15 (HyperOS 2).', 20),
    ]
    existing = {_norm(r['name']) for r in conn.execute("SELECT name FROM products").fetchall()}
    added = 0; skipped = 0
    for (name, brand, price, old_price, variant, desc, stock) in samples:
        key = _norm(name)
        if key in existing:
            skipped += 1
            continue
        discount = round((old_price - price) / old_price * 100) if old_price else 0
        conn.execute("""
            INSERT INTO products (name, brand, category, description, price, old_price, discount, rating, reviews, image, stock, best_seller, new_arrival, ram_storage)
            VALUES (?, ?, 'smartphones', ?, ?, ?, ?, 4, 0, NULL, ?, 0, 1, ?)
        """, (name, brand, desc, price, old_price, discount, stock, variant))
        existing.add(key)
        added += 1
    conn.commit()
    conn.close()
    return added, skipped

def seed_redmi_note15_pro():
    conn = get_db_connection()
    name = 'Redmi Note 15 Pro 5G'
    real_img = '/static/images/products/redmi-note-15-pro-5g/redmi-note-15-pro-front.jpg'
    exists = conn.execute("SELECT id, image FROM products WHERE name = ?", (name,)).fetchone()
    if not exists:
        conn.execute("""
            INSERT INTO products (name, brand, category, description, price, old_price, discount, rating, reviews, image, stock, best_seller, new_arrival, ram_storage)
            VALUES (?, 'Redmi', 'smartphones', ?, 29999, 31999, 6, 4, 0, ?, 25, 0, 1, '8GB + 128GB')
        """, (name, '6.83" 1.5K 120Hz AMOLED, MediaTek Dimensity 7400-Ultra, 200MP OIS main camera, 20MP front, 6580mAh battery with 100W HyperCharge, Android 15 (HyperOS 2), IP66/IP68/IP69.', real_img))
        conn.commit()
    else:
        img = exists['image']
        if not img or str(img).endswith('.svg') or str(img).startswith('http'):
            conn.execute("UPDATE products SET image = ? WHERE id = ?", (real_img, exists['id']))
            conn.commit()
    conn.close()

@app.route('/')
def home():
    conn = get_db_connection()
    featured = conn.execute("SELECT * FROM products WHERE new_arrival=1 OR best_seller=1 ORDER BY id LIMIT 8").fetchall()
    trending = conn.execute("SELECT * FROM products WHERE category='smartphones' ORDER BY rating DESC, reviews DESC LIMIT 4").fetchall()
    laptops = conn.execute("SELECT * FROM products WHERE category='laptops' ORDER BY rating DESC LIMIT 4").fetchall()
    gaming = conn.execute("SELECT * FROM products WHERE category='laptops' AND (name LIKE '%ROG%' OR name LIKE '%Legion%' OR name LIKE '%TUF%' OR name LIKE '%Alienware%' OR name LIKE '%Predator%' OR name LIKE '%Nitro%' OR name LIKE '%LOQ%' OR name LIKE '%Victus%') ORDER BY price DESC LIMIT 4").fetchall()
    deals = conn.execute("SELECT * FROM products WHERE discount > 0 ORDER BY discount DESC LIMIT 4").fetchall()
    brands = [r[0] for r in conn.execute("SELECT DISTINCT brand FROM products WHERE brand IS NOT NULL ORDER BY brand").fetchall()]
    cat_images = {
        'smartphones': '/static/images/home/smartphones.jpg',
        'laptops': '/static/images/home/laptops.jpg',
        'headphones': '/static/images/home/headphones.jpg',
        'smart-watches': '/static/images/home/smartwatches.jpg',
    }
    hero_image = '/static/images/home/hero.jpg'
    conn.close()
    return render_template('index.html',
                           featured=[dict(r) for r in featured],
                           trending=[dict(r) for r in trending],
                           laptops=[dict(r) for r in laptops],
                           gaming=[dict(r) for r in gaming],
                           deals=[dict(r) for r in deals],
                           brands=brands,
                           cat_images=cat_images,
                           hero_image=hero_image)

def get_featured_products():
    conn = get_db_connection()
    rows = conn.execute('SELECT * FROM products WHERE new_arrival = 1 OR best_seller = 1 ORDER BY id LIMIT 8').fetchall()
    conn.close()
    return [dict(r) for r in rows]

def get_categories():
    return [
        {'name': 'Smartphones', 'slug': 'smartphones', 'icon': 'bi bi-phone'},
        {'name': 'Laptops', 'slug': 'laptops', 'icon': 'bi bi-laptop'},
        {'name': 'Headphones', 'slug': 'headphones', 'icon': 'bi bi-headphones'},
        {'name': 'Smart Watches', 'slug': 'smart-watches', 'icon': 'bi bi-watch'},
        {'name': 'Televisions', 'slug': 'televisions', 'icon': 'bi bi-tv'},
        {'name': 'Cameras', 'slug': 'cameras', 'icon': 'bi bi-camera'},
        {'name': 'Accessories', 'slug': 'accessories', 'icon': 'bi bi-battery-charging'},
    ]

@app.route('/products')
def products():
    category = request.args.get('category', '')
    brand = request.args.get('brand', '').strip()
    search = request.args.get('search', '').strip()
    sort = request.args.get('sort', 'featured')
    conn = get_db_connection()
    query = 'SELECT * FROM products WHERE 1=1'
    params = []
    if category:
        query += ' AND category = ?'
        params.append(category)
    if brand:
        query += ' AND brand = ?'
        params.append(brand)
    if search:
        query += ' AND name LIKE ?'
        params.append('%' + search + '%')
    if sort == 'price_asc':
        query += ' ORDER BY price ASC'
    elif sort == 'price_desc':
        query += ' ORDER BY price DESC'
    else:
        query += ' ORDER BY id DESC'
    products = conn.execute(query, params).fetchall()
    categories = [r[0] for r in conn.execute('SELECT DISTINCT category FROM products').fetchall()]
    brands = [r[0] for r in conn.execute("SELECT DISTINCT brand FROM products WHERE brand IS NOT NULL ORDER BY brand").fetchall()]
    if category:
        vids = conn.execute("SELECT image FROM products WHERE category=? AND image IS NOT NULL LIMIT 12", (category,)).fetchall()
    else:
        vids = conn.execute("SELECT image FROM products WHERE (new_arrival=1 OR best_seller=1) AND image IS NOT NULL LIMIT 12").fetchall()
    video_images = [r[0] for r in vids]
    conn.close()
    return render_template('products.html',
                           products=[dict(r) for r in products],
                           categories=categories,
                           brands=brands,
                           selected_category=category,
                           selected_brand=brand,
                           search=search,
                           sort=sort,
                           video_images=video_images)
@app.route('/admin/products')
def admin_products():

    if 'user_id' not in session:
        return redirect(url_for('login'))

    if session.get('email') != 'admin@gmail.com':
        flash("Access denied! Admin only.")
        return redirect(url_for('dashboard'))

    sort = request.args.get('sort', 'newest')
    order_map = {
        'newest': 'id DESC',
        'price_asc': 'price ASC',
        'price_desc': 'price DESC',
        'name': 'name ASC',
    }
    order_by = order_map.get(sort, 'id DESC')

    conn = get_db_connection()

    products = conn.execute(
        f"SELECT * FROM products ORDER BY {order_by}"
    ).fetchall()

    categories = conn.execute(
        "SELECT DISTINCT category FROM products ORDER BY category"
    ).fetchall()

    conn.close()

    return render_template(
        'admin_products.html',
        products=products,
        categories=categories,
        sort=sort
    )
@app.route('/admin/add-product', methods=['GET', 'POST'])
def add_product():

    if 'user_id' not in session:
        return redirect(url_for('login'))

    if session.get('email') != 'admin@gmail.com':
        flash("Admin access required.")
        return redirect(url_for('dashboard'))

    if request.method == 'POST':

        name = request.form.get('name', '').strip()
        category = request.form.get('category', '').strip()
        description = request.form.get('description', '').strip()

        try:
            price = float(request.form.get('price', 0))
            old_price = float(request.form.get('old_price') or 0)
            discount = int(request.form.get('discount') or 0)
            stock = int(request.form.get('stock') or 0)
            rating = int(request.form.get('rating') or 0)
        except ValueError:
            flash("Please enter valid numeric values.")
            return redirect(url_for('add_product'))

        best_seller = 1 if request.form.get('best_seller') else 0
        new_arrival = 1 if request.form.get('new_arrival') else 0

        image_file = request.files.get('image')
        image_name = ''

        if not name or not category:
            flash("Product name and category are required.")
            return redirect(url_for('add_product'))

        if price <= 0 or old_price < 0 or stock < 0:
            flash("Please enter valid price and stock.")
            return redirect(url_for('add_product'))

        if not 0 <= discount <= 100 or not 0 <= rating <= 5:
            flash("Invalid discount or rating.")
            return redirect(url_for('add_product'))

        if image_file and image_file.filename:

            if not allowed_file(image_file.filename):
                flash("Only PNG, JPG, JPEG and WEBP images are allowed.")
                return redirect(url_for('add_product'))

            import uuid

            extension = secure_filename(image_file.filename).rsplit('.', 1)[1].lower()
            image_name = uuid.uuid4().hex + '.' + extension

            image_file.save(
                os.path.join(app.config['UPLOAD_FOLDER'], image_name)
            )

            image_name = 'uploads/' + image_name

        conn = get_db_connection()

        conn.execute("""
            INSERT INTO products
            (name, category, description, price, old_price,
             discount, rating, image, stock, best_seller, new_arrival)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        """, (
            name, category, description, price, old_price or None,
            discount, rating, image_name, stock,
            best_seller, new_arrival
        ))

        conn.commit()
        conn.close()

        flash("Product added successfully!", "success")

        return redirect(url_for('admin_products'))

    return render_template('add_product.html')

@app.route('/admin/edit-product/<int:product_id>', methods=['GET', 'POST'])
def edit_product(product_id):

    if 'user_id' not in session:
        return redirect(url_for('login'))

    if session.get('email') != 'admin@gmail.com':
        flash("Admin access required.")
        return redirect(url_for('dashboard'))

    conn = get_db_connection()
    product = conn.execute('SELECT * FROM products WHERE id = ?', (product_id,)).fetchone()

    if product is None:
        conn.close()
        flash("Product not found.")
        return redirect(url_for('admin_products'))

    if request.method == 'POST':

        name = request.form.get('name', '').strip()
        category = request.form.get('category', '').strip()
        description = request.form.get('description', '').strip()

        try:
            price = float(request.form.get('price', 0))
            old_price = float(request.form.get('old_price') or 0)
            discount = int(request.form.get('discount') or 0)
            stock = int(request.form.get('stock') or 0)
            rating = int(request.form.get('rating') or 0)
        except ValueError:
            conn.close()
            flash("Please enter valid numeric values.")
            return redirect(url_for('edit_product', product_id=product_id))

        best_seller = 1 if request.form.get('best_seller') else 0
        new_arrival = 1 if request.form.get('new_arrival') else 0

        if not name or not category:
            conn.close()
            flash("Product name and category are required.")
            return redirect(url_for('edit_product', product_id=product_id))

        if price <= 0 or old_price < 0 or stock < 0:
            conn.close()
            flash("Please enter valid price and stock.")
            return redirect(url_for('edit_product', product_id=product_id))

        if not 0 <= discount <= 100 or not 0 <= rating <= 5:
            conn.close()
            flash("Invalid discount or rating.")
            return redirect(url_for('edit_product', product_id=product_id))

        image_name = product['image']

        image_file = request.files.get('image')
        if image_file and image_file.filename:
            if not allowed_file(image_file.filename):
                conn.close()
                flash("Only PNG, JPG, JPEG and WEBP images are allowed.")
                return redirect(url_for('edit_product', product_id=product_id))
            import uuid
            extension = secure_filename(image_file.filename).rsplit('.', 1)[1].lower()
            image_name = uuid.uuid4().hex + '.' + extension
            image_file.save(os.path.join(app.config['UPLOAD_FOLDER'], image_name))
            image_name = 'uploads/' + image_name

        conn.execute("""
            UPDATE products
            SET name=?, category=?, description=?, price=?, old_price=?,
                discount=?, rating=?, image=?, stock=?, best_seller=?, new_arrival=?
            WHERE id=?
        """, (name, category, description, price, old_price or None,
              discount, rating, image_name, stock, best_seller, new_arrival, product_id))

        conn.commit()
        conn.close()

        flash("Product updated successfully!", "success")
        return redirect(url_for('admin_products'))

    conn.close()
    return render_template('edit_product.html', product=product)

@app.route('/admin/delete-product/<int:product_id>', methods=['POST'])
def delete_product(product_id):

    if 'user_id' not in session:
        return redirect(url_for('login'))

    if session.get('email') != 'admin@gmail.com':
        flash("Admin access required.")
        return redirect(url_for('dashboard'))

    conn = get_db_connection()
    exists = conn.execute('SELECT id FROM products WHERE id = ?', (product_id,)).fetchone()
    if exists is None:
        conn.close()
        flash("Product not found.")
        return redirect(url_for('admin_products'))

    conn.execute('DELETE FROM products WHERE id = ?', (product_id,))
    conn.commit()
    conn.close()

    flash("Product deleted successfully!", "success")
    return redirect(url_for('admin_products'))

@app.route('/admin/update-stock/<int:product_id>', methods=['POST'])
def update_stock(product_id):

    if 'user_id' not in session:
        return redirect(url_for('login'))

    if session.get('email') != 'admin@gmail.com':
        flash("Admin access required.")
        return redirect(url_for('dashboard'))

    try:
        stock = int(request.form.get('stock', 0))
    except ValueError:
        flash("Invalid stock value.")
        return redirect(url_for('admin_products'))

    if stock < 0:
        flash("Stock cannot be negative.")
        return redirect(url_for('admin_products'))

    conn = get_db_connection()
    exists = conn.execute('SELECT id FROM products WHERE id = ?', (product_id,)).fetchone()
    if exists is None:
        conn.close()
        flash("Product not found.")
        return redirect(url_for('admin_products'))

    conn.execute('UPDATE products SET stock = ? WHERE id = ?', (stock, product_id))
    conn.commit()
    conn.close()

    flash("Stock updated successfully!", "success")
    return redirect(url_for('admin_products'))

# ===== STEP 5: Contact + Admin Order Management + Admin Messages =====

@app.route('/contact', methods=['GET', 'POST'])
def contact():
    success = None
    error = None
    if request.method == 'POST':
        name = request.form.get('name', '').strip()
        email = request.form.get('email', '').strip()
        subject = request.form.get('subject', '').strip()
        message = request.form.get('message', '').strip()

        if not name:
            error = "Please enter your name."
        elif not email or '@' not in email:
            error = "Please enter a valid email address."
        elif not subject:
            error = "Please enter a subject."
        elif not message:
            error = "Please enter a message."
        else:
            conn = get_db_connection()
            conn.execute(
                "INSERT INTO contacts (name, email, subject, message) VALUES (?, ?, ?, ?)",
                (name, email, subject, message)
            )
            conn.commit()
            conn.close()
            success = "Your message has been sent successfully. We'll get back to you soon!"
            return render_template('contact.html', success=success, error=error)
    return render_template('contact.html', success=success, error=error)

@app.route('/admin/orders')
def admin_orders():
    if 'user_id' not in session:
        return redirect(url_for('login'))
    if not is_admin():
        flash("Access denied! Admin only.")
        return redirect(url_for('dashboard'))

    search = request.args.get('search', '').strip()
    status = request.args.get('status', '').strip()

    conn = get_db_connection()
    query = "SELECT * FROM orders WHERE 1=1"
    params = []
    if search:
        query += " AND (order_number LIKE ? OR name LIKE ? OR email LIKE ?)"
        params += ['%' + search + '%'] * 3
    if status:
        query += " AND status = ?"
        params.append(status)
    query += " ORDER BY id DESC"
    orders = conn.execute(query, params).fetchall()

    counts = {}
    for row in conn.execute("SELECT status, COUNT(*) c FROM orders GROUP BY status").fetchall():
        counts[row['status']] = row['c']
    conn.close()

    return render_template('admin_orders.html',
                           orders=[dict(o) for o in orders],
                           search=search, status=status, counts=counts)

@app.route('/admin/orders/<int:order_id>')
def admin_order_detail(order_id):
    if 'user_id' not in session:
        return redirect(url_for('login'))
    if not is_admin():
        flash("Access denied! Admin only.")
        return redirect(url_for('dashboard'))

    conn = get_db_connection()
    o = conn.execute('SELECT * FROM orders WHERE id = ?', (order_id,)).fetchone()
    if o is None:
        conn.close()
        flash("Order not found.")
        return redirect(url_for('admin_orders'))
    items = conn.execute('SELECT * FROM order_items WHERE order_id = ?', (order_id,)).fetchall()
    conn.close()
    return render_template('admin_order_detail.html', order=dict(o), items=[dict(i) for i in items])

@app.route('/admin/orders/<int:order_id>/status', methods=['POST'])
def admin_order_status(order_id):
    if 'user_id' not in session:
        return redirect(url_for('login'))
    if not is_admin():
        flash("Access denied! Admin only.")
        return redirect(url_for('dashboard'))

    new_status = request.form.get('status', '').strip()
    valid = ['Pending', 'Processing', 'Shipped', 'Delivered', 'Cancelled']
    if new_status not in valid:
        flash("Invalid status.")
        return redirect(url_for('admin_order_detail', order_id=order_id))

    conn = get_db_connection()
    exists = conn.execute('SELECT id FROM orders WHERE id = ?', (order_id,)).fetchone()
    if exists is None:
        conn.close()
        flash("Order not found.")
        return redirect(url_for('admin_orders'))
    conn.execute('UPDATE orders SET status = ? WHERE id = ?', (new_status, order_id))
    conn.commit()
    conn.close()

    flash(f"Order status updated to {new_status}.", "success")
    return redirect(url_for('admin_order_detail', order_id=order_id))

@app.route('/admin/messages')
def admin_messages():
    if 'user_id' not in session:
        return redirect(url_for('login'))
    if not is_admin():
        flash("Access denied! Admin only.")
        return redirect(url_for('dashboard'))

    conn = get_db_connection()
    messages = conn.execute("SELECT * FROM contacts ORDER BY id DESC").fetchall()
    unread = conn.execute("SELECT COUNT(*) FROM contacts WHERE is_read = 0").fetchone()[0]
    conn.close()
    return render_template('admin_messages.html',
                           messages=[dict(m) for m in messages], unread=unread)

@app.route('/admin/messages/<int:msg_id>')
def admin_message_detail(msg_id):
    if 'user_id' not in session:
        return redirect(url_for('login'))
    if not is_admin():
        flash("Access denied! Admin only.")
        return redirect(url_for('dashboard'))

    conn = get_db_connection()
    msg = conn.execute("SELECT * FROM contacts WHERE id = ?", (msg_id,)).fetchone()
    if msg is None:
        conn.close()
        flash("Message not found.")
        return redirect(url_for('admin_messages'))
    conn.execute("UPDATE contacts SET is_read = 1 WHERE id = ?", (msg_id,))
    conn.commit()
    conn.close()
    return render_template('admin_message_detail.html', msg=dict(msg))

@app.route('/admin/messages/<int:msg_id>/toggle-read', methods=['POST'])
def admin_message_toggle(msg_id):
    if 'user_id' not in session:
        return redirect(url_for('login'))
    if not is_admin():
        flash("Access denied! Admin only.")
        return redirect(url_for('dashboard'))

    conn = get_db_connection()
    msg = conn.execute("SELECT is_read FROM contacts WHERE id = ?", (msg_id,)).fetchone()
    if msg is None:
        conn.close()
        flash("Message not found.")
        return redirect(url_for('admin_messages'))
    conn.execute("UPDATE contacts SET is_read = ? WHERE id = ?", (0 if msg['is_read'] else 1, msg_id))
    conn.commit()
    conn.close()
    flash("Message status updated.", "success")
    return redirect(url_for('admin_messages'))

@app.route('/admin/messages/<int:msg_id>/delete', methods=['POST'])
def admin_message_delete(msg_id):
    if 'user_id' not in session:
        return redirect(url_for('login'))
    if not is_admin():
        flash("Access denied! Admin only.")
        return redirect(url_for('dashboard'))

    conn = get_db_connection()
    exists = conn.execute("SELECT id FROM contacts WHERE id = ?", (msg_id,)).fetchone()
    if exists is None:
        conn.close()
        flash("Message not found.")
        return redirect(url_for('admin_messages'))
    conn.execute("DELETE FROM contacts WHERE id = ?", (msg_id,))
    conn.commit()
    conn.close()
    flash("Message deleted.", "success")
    return redirect(url_for('admin_messages'))

@app.route('/product/<int:product_id>')
def product_detail(product_id):
    conn = get_db_connection()
    product = conn.execute('SELECT * FROM products WHERE id = ?', (product_id,)).fetchone()
    conn.close()
    if product is None:
        return "Product not found", 404
    product = dict(product)
    # Build image gallery from a per-product folder (product-<id>) if present.
    gallery = []
    gallery_dir = os.path.join(app.static_folder, 'images', 'products', f'product-{product_id}')
    if os.path.isdir(gallery_dir):
        files = [f for f in os.listdir(gallery_dir) if f.lower().endswith(('.jpg', '.jpeg', '.png', '.webp', '.svg'))]
        _order = ['front', 'side', 'back', 'keyboard']
        files.sort(key=lambda x: _order.index(x.split('.')[0]) if x.split('.')[0] in _order else 99)
        gallery = [f'/static/images/products/product-{product_id}/{f}' for f in files]
    if not gallery and product.get('image'):
        gallery = [product['image']]
        side = _re.sub(r'\.(svg|png|jpe?g|webp)$', '_side.svg', product['image'])
        if os.path.exists(os.path.join(app.static_folder, side.replace('/static/', ''))):
            gallery.append(side)
    return render_template('product_details.html', product=product, gallery=gallery,
                           extras=PRODUCT_EXTRAS.get(product['name']) or default_extras(product['category']))

@app.route('/cart')
def cart_page():
    cart = session.get('cart', [])
    total = sum(float(i['price']) * int(i['qty']) for i in cart)
    return render_template('cart.html', cart=cart, total=total)

@app.route('/cart/update', methods=['POST'])
def cart_update():
    product_id = int(request.form['product_id'])
    delta = int(request.form.get('delta', 1))
    cart = session.get('cart', [])
    for item in cart:
        if item['id'] == product_id:
            item['qty'] = max(0, int(item['qty']) + delta)
            if item['qty'] <= 0:
                cart.remove(item)
            break
    session['cart'] = cart
    session.modified = True
    return redirect(url_for('cart_page'))

@app.route('/cart/remove', methods=['POST'])
def cart_remove():
    product_id = int(request.form['product_id'])
    cart = session.get('cart', [])
    cart = [i for i in cart if i['id'] != product_id]
    session['cart'] = cart
    session.modified = True
    flash("Item removed from cart.", "info")
    return redirect(url_for('cart_page'))

@app.route('/checkout', methods=['GET', 'POST'])
def checkout():
    if 'user_id' not in session:
        return redirect(url_for('login'))
    cart = session.get('cart', [])
    if not cart:
        flash("Your cart is empty.", "info")
        return redirect(url_for('cart_page'))

    conn = get_db_connection()
    prof = conn.execute('SELECT * FROM profiles WHERE user_id = ?', (session['user_id'],)).fetchone()
    user = conn.execute('SELECT username, email FROM users WHERE id = ?', (session['user_id'],)).fetchone()
    conn.close()

    total = sum(float(i['price']) * int(i['qty']) for i in cart)
    profile = dict(prof) if prof else {}

    if request.method == 'POST':
        name = request.form.get('name', '').strip()
        email = request.form.get('email', '').strip()
        phone = request.form.get('phone', '').strip()
        address = request.form.get('address', '').strip()
        city = request.form.get('city', '').strip()
        state = request.form.get('state', '').strip()
        pincode = request.form.get('pincode', '').strip()

        errors = []
        if not name: errors.append("Full name is required.")
        if not email or '@' not in email: errors.append("A valid email is required.")
        if not phone or not phone.isdigit() or len(phone) < 10: errors.append("A valid 10-digit phone number is required.")
        if not address: errors.append("Delivery address is required.")
        if not city: errors.append("City is required.")
        if not state: errors.append("State is required.")
        if not pincode or not pincode.isdigit() or len(pincode) != 6: errors.append("A valid 6-digit pincode is required.")

        if errors:
            for e in errors:
                flash(e, "error")
            return render_template('checkout.html', cart=cart, total=total,
                                   profile=profile, user=dict(user) if user else {},
                                   form=request.form)

        conn = get_db_connection()
        # Validate stock before placing order
        for item in cart:
            sp = conn.execute('SELECT stock FROM products WHERE id = ?', (item['id'],)).fetchone()
            if sp is None or int(sp[0]) < int(item['qty']):
                conn.close()
                flash(f"Insufficient stock for {item['name']}. Please update your cart.", "error")
                return redirect(url_for('cart_page'))
        payment_method = request.form.get('payment_method', 'COD').strip()
        valid_methods = ['COD', 'GPay', 'PhonePe', 'Paytm', 'BharatPe']
        if payment_method not in valid_methods:
            payment_method = 'COD'
        import random as _r
        txn_id = None if payment_method == 'COD' else 'UPI' + str(_r.randint(10**11, 10**12 - 1))
        pay_status = 'COD' if payment_method == 'COD' else 'Pending'
        order_number = generate_order_number(conn)
        cur = conn.execute('''
            INSERT INTO orders (user_id, order_number, name, email, phone, address, city, state, pincode, total, status, payment_method, transaction_id, payment_status)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        ''', (session['user_id'], order_number, name, email, phone, address, city, state, pincode, total, 'Pending', payment_method, txn_id, pay_status))
        order_id = cur.lastrowid
        for item in cart:
            conn.execute('''
                INSERT INTO order_items (order_id, product_id, product_name, price, qty)
                VALUES (?, ?, ?, ?, ?)
            ''', (order_id, item['id'], item['name'], item['price'], item['qty']))
        # decrement stock
        for item in cart:
            conn.execute('UPDATE products SET stock = MAX(stock - ?, 0) WHERE id = ?', (item['qty'], item['id']))
        # upsert profile with the shipping address
        existing = conn.execute('SELECT user_id FROM profiles WHERE user_id = ?', (session['user_id'],)).fetchone()
        if existing:
            conn.execute('UPDATE profiles SET phone=?, address=?, city=?, state=?, pincode=? WHERE user_id=?',
                         (phone, address, city, state, pincode, session['user_id']))
        else:
            conn.execute('INSERT INTO profiles (user_id, phone, address, city, state, pincode) VALUES (?, ?, ?, ?, ?, ?)',
                         (session['user_id'], phone, address, city, state, pincode))
        conn.commit()
        conn.close()

        session['cart'] = []
        session.modified = True
        return redirect(url_for('order_confirmation', order_id=order_id))

    return render_template('checkout.html', cart=cart, total=total,
                           profile=profile, user=dict(user) if user else {}, form={})

def generate_order_number(conn):
    from datetime import datetime
    import random
    while True:
        candidate = 'TN-' + datetime.now().strftime('%Y%m%d') + '-' + str(random.randint(1000, 9999))
        exists = conn.execute('SELECT id FROM orders WHERE order_number = ?', (candidate,)).fetchone()
        if not exists:
            return candidate

@app.route('/order-confirmation/<int:order_id>')
def order_confirmation(order_id):
    if 'user_id' not in session:
        return redirect(url_for('login'))
    conn = get_db_connection()
    o = conn.execute('SELECT * FROM orders WHERE id = ? AND user_id = ?', (order_id, session['user_id'])).fetchone()
    if o is None:
        conn.close()
        return "Order not found", 404
    items = conn.execute('SELECT * FROM order_items WHERE order_id = ?', (order_id,)).fetchall()
    conn.close()
    return render_template('order_confirmation.html', order=dict(o), items=[dict(i) for i in items])

@app.route('/cart/add', methods=['POST'])
def cart_add():
    product_id = int(request.form['product_id'])
    quantity = int(request.form.get('quantity', 1))
    conn = get_db_connection()
    p = conn.execute('SELECT * FROM products WHERE id = ?', (product_id,)).fetchone()
    conn.close()
    if p is None:
        return "Product not found", 404
    product = dict(p)
    stock = int(product['stock'])
    if stock <= 0:
        flash(f"{product['name']} is out of stock.", "error")
        return redirect(request.referrer or url_for('products'))
    cart = session.get('cart', [])
    existing = next((i for i in cart if i['id'] == product_id), None)
    if existing:
        existing['price'] = product['price']
        existing['image'] = product['image']
        if existing['qty'] + quantity > stock:
            existing['qty'] = stock
            flash(f"Only {stock} unit(s) of {product['name']} available. Cart updated.", "info")
        else:
            existing['qty'] += quantity
            flash(f"{product['name']} added to cart!", "success")
    else:
        qty = min(quantity, stock)
        cart.append({'id': product_id, 'name': product['name'], 'price': product['price'],
                     'image': product['image'], 'qty': qty})
        flash(f"{product['name']} added to cart!", "success")
    session['cart'] = cart
    session.modified = True
    return redirect(request.referrer or url_for('products'))

@app.route('/buy-now', methods=['POST'])
def buy_now():
    product_id = int(request.form['product_id'])
    quantity = int(request.form.get('quantity', 1))
    conn = get_db_connection()
    p = conn.execute('SELECT * FROM products WHERE id = ?', (product_id,)).fetchone()
    conn.close()
    if p is None:
        return "Product not found", 404
    product = dict(p)
    stock = int(product['stock'])
    if stock <= 0:
        flash(f"{product['name']} is out of stock.", "error")
        return redirect(request.referrer or url_for('products'))
    cart = session.get('cart', [])
    existing = next((i for i in cart if i['id'] == product_id), None)
    if existing:
        existing['price'] = product['price']
        existing['image'] = product['image']
        existing['qty'] = min(existing['qty'] + quantity, stock)
    else:
        cart.append({'id': product_id, 'name': product['name'], 'price': product['price'],
                     'image': product['image'], 'qty': min(quantity, stock)})
    session['cart'] = cart
    session.modified = True
    if 'user_id' in session:
        return redirect(url_for('checkout'))
    flash("Please login to continue to checkout.", "info")
    return redirect(url_for('login'))

# ===== STEP 2: Categories, Profile, Orders =====

@app.route('/brands')
def brands_page():
    conn = get_db_connection()
    rows = conn.execute("""
        SELECT brand, COUNT(*) AS cnt, MIN(price) AS min_price
        FROM products
        WHERE category='smartphones' AND brand IS NOT NULL
        GROUP BY brand ORDER BY brand
    """).fetchall()
    brands = []
    for r in rows:
        img = conn.execute(
            "SELECT image FROM products WHERE brand=? AND category='smartphones' AND image IS NOT NULL LIMIT 1",
            (r['brand'],)
        ).fetchone()
        brands.append({
            'name': r['brand'],
            'count': r['cnt'],
            'min_price': r['min_price'],
            'image': img['image'] if img else None,
        })
    conn.close()
    return render_template('brands.html', brands=brands)

@app.route('/categories')
def categories_page():
    conn = get_db_connection()
    rows = conn.execute('''
        SELECT category, COUNT(*) as cnt, MIN(price) as min_price
        FROM products GROUP BY category
    ''').fetchall()
    conn.close()
    counts = {r['category']: r['cnt'] for r in rows}
    min_prices = {r['category']: r['min_price'] for r in rows}
    cats = []
    for c in get_categories():
        c = dict(c)
        c['count'] = counts.get(c['slug'], 0)
        c['min_price'] = min_prices.get(c['slug'], 0)
        cats.append(c)
    return render_template('categories.html', categories=cats)

@app.route('/profile')
def profile():
    if 'user_id' not in session:
        return redirect(url_for('login'))
    conn = get_db_connection()
    user = conn.execute('SELECT id, username, email FROM users WHERE id = ?', (session['user_id'],)).fetchone()
    prof = conn.execute('SELECT * FROM profiles WHERE user_id = ?', (session['user_id'],)).fetchone()
    order_count = conn.execute('SELECT COUNT(*) FROM orders WHERE user_id = ?', (session['user_id'],)).fetchone()[0]
    conn.close()
    if user is None:
        session.clear()
        return redirect(url_for('login'))
    return render_template('profile.html', user=dict(user), profile=dict(prof) if prof else None, order_count=order_count)

@app.route('/profile/edit', methods=['GET', 'POST'])
def profile_edit():
    if 'user_id' not in session:
        return redirect(url_for('login'))
    conn = get_db_connection()
    if request.method == 'POST':
        phone = request.form.get('phone', '').strip()
        address = request.form.get('address', '').strip()
        city = request.form.get('city', '').strip()
        state = request.form.get('state', '').strip()
        pincode = request.form.get('pincode', '').strip()
        existing = conn.execute('SELECT user_id FROM profiles WHERE user_id = ?', (session['user_id'],)).fetchone()
        if existing:
            conn.execute('''UPDATE profiles SET phone=?, address=?, city=?, state=?, pincode=? WHERE user_id=?''',
                         (phone, address, city, state, pincode, session['user_id']))
        else:
            conn.execute('''INSERT INTO profiles (user_id, phone, address, city, state, pincode) VALUES (?, ?, ?, ?, ?, ?)''',
                         (session['user_id'], phone, address, city, state, pincode))
        conn.commit()
        conn.close()
        flash("Profile updated successfully!", "success")
        return redirect(url_for('profile'))
    prof = conn.execute('SELECT * FROM profiles WHERE user_id = ?', (session['user_id'],)).fetchone()
    conn.close()
    return render_template('edit_profile.html', profile=dict(prof) if prof else None)

@app.route('/my-orders')
def my_orders():
    if 'user_id' not in session:
        return redirect(url_for('login'))
    conn = get_db_connection()
    orders = conn.execute('''
        SELECT * FROM orders WHERE user_id = ? ORDER BY id DESC
    ''', (session['user_id'],)).fetchall()
    order_list = []
    for o in orders:
        od = dict(o)
        items = conn.execute('SELECT * FROM order_items WHERE order_id = ?', (o['id'],)).fetchall()
        od['items'] = [dict(i) for i in items]
        order_list.append(od)
    conn.close()
    return render_template('my_orders.html', orders=order_list)

@app.route('/orders/<int:order_id>')
def order_detail(order_id):
    if 'user_id' not in session:
        return redirect(url_for('login'))
    conn = get_db_connection()
    o = conn.execute('SELECT * FROM orders WHERE id = ? AND user_id = ?', (order_id, session['user_id'])).fetchone()
    if o is None:
        conn.close()
        return "Order not found", 404
    items = conn.execute('SELECT * FROM order_items WHERE order_id = ?', (order_id,)).fetchall()
    conn.close()
    return render_template('order_detail.html', order=dict(o), items=[dict(i) for i in items])

@app.route('/database')
def database():

    conn = get_db_connection()

    students = conn.execute(
        'SELECT * FROM students'
    ).fetchall()

    conn.close()

    return render_template(
        'database.html',
        students=students
    )

@app.route('/student-details', methods=['GET', 'POST'])
def student_details():

    student = None

    if request.method == 'POST':

        name = request.form['name']
        age = int(request.form['age'])
        course = request.form['course']
        percentage = float(request.form['percentage'])

        student = {
            'name': name,
            'age': age,
            'course': course,
            'percentage': percentage
        }

    return render_template(
        'student_details.html',
        student=student
    )
# TASK 2 - Calculator

# TASK 2 - Calculator Using User Defined Functions

# User Defined Functions

def addition(a, b):
    return a + b


def subtraction(a, b):
    return a - b


def multiplication(a, b):
    return a * b


def division(a, b):
    if b == 0:
        return None
    return a / b


# Flask Calculator Route

@app.route('/calculator', methods=['GET', 'POST'])
def calculator():

    result = None
    error = None

    if request.method == 'POST':

        try:
            num1 = float(request.form['num1'])
            num2 = float(request.form['num2'])

            operation = request.form['operation']

            if operation == 'add':
                result = addition(num1, num2)

            elif operation == 'subtract':
                result = subtraction(num1, num2)

            elif operation == 'multiply':
                result = multiplication(num1, num2)

            elif operation == 'divide':

                result = division(num1, num2)

                if result is None:
                    error = "Cannot divide by zero!"

        except ValueError:
            error = "Please enter valid numbers!"

    return render_template(
        'calculator.html',
        result=result,
        error=error
    )

# TASK 3 - Mathematical Calculator
import math

@app.route('/math', methods=['GET', 'POST'])
@app.route('/maths', methods=['GET', 'POST'])

def maths():

    result = None
    error = None

    if request.method == 'POST':
        try:
            principal = float(request.form['principal'])
            rate = float(request.form['rate'])
            time = float(request.form['time'])

            radius = float(request.form['radius'])

            obtained = float(request.form['obtained'])
            total = float(request.form['total'])

            if total == 0:
                raise ValueError("Total marks cannot be zero")

            si = (principal * rate * time) / 100
            area = math.pi * radius * radius
            percentage = (obtained / total) * 100

            result = {
                'si': round(si, 2),
                'area': round(area, 2),
                'percentage': round(percentage, 2)
            }

        except ValueError as e:
            error = str(e)

    return render_template(
        'math.html',
        result=result,
        error=error
    )
# TASK 4 - Conditional Statements

@app.route('/task4', methods=['GET', 'POST'])
def task4():

    result = None
    error = None

    if request.method == 'POST':

        try:
            age = int(request.form['age'])
            number = int(request.form['number'])
            marks = float(request.form['marks'])
            total = float(request.form['total'])

            if age < 0 or marks < 0 or total <= 0:
                raise ValueError("Please enter valid values.")

            if marks > total:
                raise ValueError("Marks cannot exceed total marks.")

            # Voting Eligibility
            if age >= 18:
                voting = "Eligible for Voting"
            else:
                voting = "Not Eligible for Voting"

            # Even or Odd
            if number % 2 == 0:
                even_odd = "Even Number"
            else:
                even_odd = "Odd Number"

            # Pass or Fail
            percentage = (marks / total) * 100

            if percentage >= 35:
                status = "PASS"
            else:
                status = "FAIL"

            result = {
                'voting': voting,
                'even_odd': even_odd,
                'percentage': round(percentage, 2),
                'status': status
            }

        except ValueError as e:
            error = str(e)

    return render_template(
        'task4.html',
        result=result,
        error=error
    )
# TASK 5 - Python Loops

@app.route('/task5', methods=['GET', 'POST'])
def task5():

    table = None
    reverse = None
    factorial = None
    error = None

    if request.method == 'POST':

        try:
            number = int(request.form['number'])
            reverse_num = int(request.form['reverse_num'])
            fact_num = int(request.form['fact_num'])

            if fact_num < 0:
                raise ValueError("Factorial cannot be negative.")

            if fact_num > 1000:
                raise ValueError("Please enter a number up to 1000.")

            # 1. Multiplication Table
            table = []

            for i in range(1, 11):
                table.append(f"{number} x {i} = {number * i}")

            # 2. Reverse Number
            temp = abs(reverse_num)
            reverse_value = 0

            while temp > 0:
                digit = temp % 10
                reverse_value = reverse_value * 10 + digit
                temp = temp // 10

            if reverse_num < 0:
                reverse_value = -reverse_value

            reverse = reverse_value

            # 3. Factorial
            factorial = 1

            for i in range(1, fact_num + 1):
                factorial = factorial * i

        except ValueError as e:
            error = str(e)

    return render_template(
        'task5.html',
        table=table,
        reverse=reverse,
        factorial=factorial,
        error=error
    )
# TASK 6 - Number Guessing Game

@app.route('/task6', methods=['GET', 'POST'])
def task6():

    if request.args.get('new') == '1' or 'secret_number' not in session:
        session['secret_number'] = random.randint(1, 100)
        session['attempts'] = 0
        session['game_over'] = False

    message = None
    result = None

    if request.method == 'POST':

        if session.get('game_over'):
            message = "Game is over! Start a new game."
        else:
            try:
                guess = int(request.form['guess'])

                if guess < 1 or guess > 100:
                    message = "Enter a number between 1 and 100!"

                else:
                    session['attempts'] += 1

                    secret = session['secret_number']

                    if guess < secret:
                        message = "Too Low! Try a Higher Number."

                    elif guess > secret:
                        message = "Too High! Try a Lower Number."

                    else:
                        message = "Congratulations! You Won!"
                        result = True
                        session['game_over'] = True

            except ValueError:
                message = "Please enter a valid number!"

    return render_template(
        'task6.html',
        message=message,
        result=result,
        attempts=session['attempts'],
        game_over=session['game_over']
    )
# TASK 7 - String Operations

@app.route('/task7', methods=['GET', 'POST'])
def task7():

    result = None
    error = None

    if request.method == 'POST':

        text = request.form.get('text', '').strip()

        if not text:
            error = "Please enter some text!"

        else:
            # 1. Reverse String
            reverse_text = text[::-1]

            # 2. Count Vowels
            vowels = "aeiouAEIOU"
            vowel_count = 0

            for char in text:
                if char in vowels:
                    vowel_count += 1

            # 3. Check Palindrome
            clean_text = ''.join(
                char.lower()
                for char in text
                if char.isalnum()
            )

            if clean_text == clean_text[::-1]:
                palindrome = "Yes, It is a Palindrome!"
            else:
                palindrome = "No, It is not a Palindrome!"

            result = {
                'reverse': reverse_text,
                'vowels': vowel_count,
                'palindrome': palindrome
            }

    return render_template(
        'task7.html',
        result=result,
        error=error
    )
# TASK 8 - Student Marks Analysis

@app.route('/task8', methods=['GET', 'POST'])
def task8():

    result = None
    error = None

    if request.method == 'POST':

        try:
            name = request.form['name'].strip()

            marks = [
                float(request.form['subject1']),
                float(request.form['subject2']),
                float(request.form['subject3']),
                float(request.form['subject4']),
                float(request.form['subject5'])
            ]

            if not name:
                raise ValueError("Please enter student name.")

            if any(mark < 0 or mark > 100 for mark in marks):
                raise ValueError("Marks must be between 0 and 100.")

            total = sum(marks)
            percentage = total / len(marks)
            highest = max(marks)
            lowest = min(marks)
            average = total / len(marks)

            if any(mark < 35 for mark in marks):
                status = "FAIL"
            else:
                status = "PASS"

            result = {
                'name': name,
                'total': total,
                'percentage': round(percentage, 2),
                'highest': highest,
                'lowest': lowest,
                'average': round(average, 2),
                'status': status
            }

        except ValueError as e:
            error = str(e)

    return render_template(
        'task8.html',
        result=result,
        error=error
    )
# Task 9 - To Do List

def create_todo_table():
    conn = sqlite3.connect('database.db')
    cursor = conn.cursor()

    cursor.execute("""
        CREATE TABLE IF NOT EXISTS todos (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            task TEXT NOT NULL
        )
    """)

    conn.commit()
    conn.close()


create_todo_table()


@app.route('/task9', methods=['GET', 'POST'])
def task9():

    conn = sqlite3.connect('database.db')
    cursor = conn.cursor()

    if request.method == 'POST':
        task = request.form.get('task', '').strip()

        if task:
            cursor.execute(
                "INSERT INTO todos (task) VALUES (?)",
                (task,)
            )
            conn.commit()

    cursor.execute("SELECT * FROM todos ORDER BY id DESC")
    todos = cursor.fetchall()

    conn.close()

    return render_template('task9.html', todos=todos)


@app.route('/delete_todo/<int:todo_id>', methods=['POST'])
def delete_todo(todo_id):

    conn = sqlite3.connect('database.db')
    cursor = conn.cursor()

    cursor.execute("DELETE FROM todos WHERE id = ?", (todo_id,))

    conn.commit()
    conn.close()

    return redirect(url_for('task9'))
# Task 10 - Expense Tracker

def create_expense_table():
    conn = sqlite3.connect('database.db')
    cursor = conn.cursor()

    cursor.execute("""
        CREATE TABLE IF NOT EXISTS expenses (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            title TEXT NOT NULL,
            amount REAL NOT NULL,
            category TEXT NOT NULL
        )
    """)

    conn.commit()
    conn.close()


create_expense_table()


@app.route('/task10', methods=['GET', 'POST'])
def task10():

    conn = sqlite3.connect('database.db')
    cursor = conn.cursor()

    error = None

    if request.method == 'POST':

        title = request.form.get('title', '').strip()
        category = request.form.get('category', '').strip()

        try:
            amount = float(request.form.get('amount', ''))

            if not title or not category:
                error = "Please fill all fields."

            elif amount <= 0:
                error = "Amount must be greater than zero."

            else:
                cursor.execute(
                    "INSERT INTO expenses (title, amount, category) VALUES (?, ?, ?)",
                    (title, amount, category)
                )
                conn.commit()

        except ValueError:
            error = "Please enter a valid amount."

    cursor.execute("SELECT * FROM expenses ORDER BY id DESC")
    expenses = cursor.fetchall()

    cursor.execute("SELECT SUM(amount) FROM expenses")
    total = cursor.fetchone()[0]

    if total is None:
        total = 0

    conn.close()

    return render_template(
        'task10.html',
        expenses=expenses,
        total=round(total, 2),
        error=error
    )


@app.route('/delete_expense/<int:expense_id>', methods=['POST'])
def delete_expense(expense_id):

    conn = sqlite3.connect('database.db')
    cursor = conn.cursor()

    cursor.execute(
        "DELETE FROM expenses WHERE id = ?",
        (expense_id,)
    )

    conn.commit()
    conn.close()

    return redirect(url_for('task10'))
# Task 11 - Professional Dashboard
@app.route('/dashboard')
def dashboard():

    if 'user_id' not in session:
        return redirect(url_for('login'))

    tasks = [
        {'name': 'Student Details', 'description': 'Student information', 'url': '/student-details', 'number': 1},
        {'name': 'Calculator', 'description': 'Basic calculations', 'url': '/calculator', 'number': 2},
        {'name': 'Math Calculator', 'description': 'Mathematical operations', 'url': '/math', 'number': 3},
        {'name': 'Conditional Statements', 'description': 'Conditional operations', 'url': '/task4', 'number': 4},
        {'name': 'Loops', 'description': 'Loop practice', 'url': '/task5', 'number': 5},
        {'name': 'Number Guessing Game', 'description': 'Guess the number', 'url': '/task6', 'number': 6},
        {'name': 'String Operations', 'description': 'String practice', 'url': '/task7', 'number': 7},
        {'name': 'Student Marks Analysis', 'description': 'Student result', 'url': '/task8', 'number': 8},
        {'name': 'To-Do List', 'description': 'Manage daily tasks', 'url': '/task9', 'number': 9},
        {'name': 'Expense Tracker', 'description': 'Manage expenses', 'url': '/task10', 'number': 10}
    ]
    {
    'name': 'Contact Us',
    'description': 'Submit contact messages using a database.',
    'url': '/task14',
    'number': 14
}
   

    return render_template(
        'dashboard.html',
        tasks=tasks,
        username=session['username']
    )
# Task 12 - User Registration Database

def create_users_table():

    conn = sqlite3.connect('database.db')
    cursor = conn.cursor()

    cursor.execute("""
        CREATE TABLE IF NOT EXISTS users (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            username TEXT NOT NULL,
            email TEXT UNIQUE NOT NULL,
            password TEXT NOT NULL
        )
    """)

    conn.commit()
    conn.close()


create_users_table()
@app.route('/register', methods=['GET', 'POST'])
def register():

    if request.method == 'POST':

        username = request.form['username'].strip()
        email = request.form['email'].strip()
        password = request.form['password']

        if not username or not email or not password:
            flash("Please fill all fields.")
            return redirect(url_for('register'))

        hashed_password = generate_password_hash(password)

        conn = sqlite3.connect('database.db')
        cursor = conn.cursor()

        try:

            cursor.execute("""
                INSERT INTO users (username, email, password)
                VALUES (?, ?, ?)
            """, (username, email, hashed_password))

            conn.commit()
            flash("Registration successful! Please login.")

            return redirect(url_for('login'))

        except sqlite3.IntegrityError:

            flash("Email already registered.")

        finally:
            conn.close()

    return render_template('register.html')
@app.route('/login', methods=['GET', 'POST'])
def login():

    if request.method == 'POST':

        email = request.form['email'].strip()
        password = request.form['password']

        conn = get_db_connection()

        user = conn.execute(
            "SELECT * FROM users WHERE email = ?",
            (email,)
        ).fetchone()

        conn.close()

        if user and check_password_hash(user['password'], password):

            # Save user session
            session['user_id'] = user['id']
            session['username'] = user['username']
            session['email'] = user['email']

            # Admin Login
            if user['email'] == 'admin@gmail.com':

                return redirect(url_for('admin_dashboard'))

            # Normal User Login
            else:

                return redirect(url_for('dashboard'))

        else:

            flash("Invalid email or password.")

    return render_template('login.html')
@app.route('/admin-dashboard')
def admin_dashboard():

    # Check login
    if 'user_id' not in session:
        return redirect(url_for('login'))

    # Admin access only
    if session.get('email') != 'admin@gmail.com':
        flash("Access denied! Admin only.")
        return redirect(url_for('dashboard'))

    conn = get_db_connection()

    # Total Products
    total_products = conn.execute(
        "SELECT COUNT(*) FROM products"
    ).fetchone()[0]

    # Total Categories
    total_categories = conn.execute(
        "SELECT COUNT(DISTINCT category) FROM products"
    ).fetchone()[0]

    # Total Orders
    total_orders = conn.execute(
        "SELECT COUNT(*) FROM orders"
    ).fetchone()[0]

    # Total Customers
    total_customers = conn.execute(
        "SELECT COUNT(*) FROM users WHERE email != 'admin@gmail.com'"
    ).fetchone()[0]

    # Total Revenue (Delivered orders only)
    total_revenue = conn.execute(
        "SELECT COALESCE(SUM(total), 0) FROM orders WHERE status = 'Delivered'"
    ).fetchone()[0]

    # Recent Orders
    recent_orders = conn.execute("""
        SELECT id, name AS customer_name, total AS total_amount, status
        FROM orders
        ORDER BY id DESC
        LIMIT 5
    """).fetchall()

    # Order status breakdown
    status_counts = {s: 0 for s in ['Pending', 'Processing', 'Shipped', 'Delivered', 'Cancelled']}
    for row in conn.execute("SELECT status, COUNT(*) c FROM orders GROUP BY status").fetchall():
        status_counts[row['status']] = row['c']

    # Unread messages
    unread_messages = conn.execute("SELECT COUNT(*) FROM contacts WHERE is_read = 0").fetchone()[0]

    conn.close()

    return render_template(
        'admin_dashboard.html',
        total_products=total_products,
        total_categories=total_categories,
        total_orders=total_orders,
        total_customers=total_customers,
        total_revenue=total_revenue,
        status_counts=status_counts,
        unread_messages=unread_messages,
        recent_orders=recent_orders
    )
@app.route('/logout')
def logout():

    session.clear()

    return redirect(url_for('login'))
# Task 13 - Change Password

@app.route('/change-password', methods=['GET', 'POST'])
def change_password():

    if 'user_id' not in session:
        return redirect(url_for('login'))

    message = None
    error = None

    if request.method == 'POST':

        current_password = request.form['current_password']
        new_password = request.form['new_password']
        confirm_password = request.form['confirm_password']

        conn = sqlite3.connect('database.db')
        cursor = conn.cursor()

        cursor.execute(
            "SELECT password FROM users WHERE id = ?",
            (session['user_id'],)
        )

        user = cursor.fetchone()

        if not user or not check_password_hash(user[0], current_password):
            error = "Current password is incorrect."

        elif len(new_password) < 8:
            error = "New password must have at least 8 characters."

        elif new_password != confirm_password:
            error = "New passwords do not match."

        else:
            hashed_password = generate_password_hash(new_password)

            cursor.execute(
                "UPDATE users SET password = ? WHERE id = ?",
                (hashed_password, session['user_id'])
            )

            conn.commit()
            message = "Password changed successfully!"

        conn.close()

    return render_template(
        'change_password.html',
        message=message,
        error=error
    )
# Task 14 - Contact Us Database

def create_contact_table():

    conn = sqlite3.connect('database.db')
    cursor = conn.cursor()

    cursor.execute("""
        CREATE TABLE IF NOT EXISTS contacts (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT NOT NULL,
            email TEXT NOT NULL,
            subject TEXT NOT NULL,
            message TEXT NOT NULL
        )
    """)

    conn.commit()
    conn.close()


create_contact_table()
# Contact Us Route

@app.route('/task14', methods=['GET', 'POST'])
def task14():

    success = None
    error = None

    if request.method == 'POST':

        name = request.form.get('name', '').strip()
        email = request.form.get('email', '').strip()
        subject = request.form.get('subject', '').strip()
        message = request.form.get('message', '').strip()

        if not name or not email or not subject or not message:
            error = "Please fill all fields."

        else:

            conn = sqlite3.connect('database.db')
            cursor = conn.cursor()

            cursor.execute("""
                INSERT INTO contacts (name, email, subject, message)
                VALUES (?, ?, ?, ?)
            """, (name, email, subject, message))

            conn.commit()
            conn.close()

            success = "Your message has been submitted successfully!"

    return render_template(
        'task14.html',
        success=success,
        error=error
    )
# Task 15 - Admin Panel

# Task 16 - Admin Search and Filter

@app.route('/admin', methods=['GET', 'POST'])
def admin():

    if 'user_id' not in session or session.get('email') != 'admin@gmail.com':
        return redirect(url_for('login'))

    search = request.args.get('search', '').strip()

    conn = sqlite3.connect('database.db')
    cursor = conn.cursor()

    # Search users by username or email
    if search:
        cursor.execute("""
            SELECT id, username, email
            FROM users
            WHERE username LIKE ? OR email LIKE ?
            ORDER BY id DESC
        """, ('%' + search + '%', '%' + search + '%'))

    else:
        cursor.execute("""
            SELECT id, username, email
            FROM users
            ORDER BY id DESC
        """)

    users = cursor.fetchall()

    # Get contact messages
    cursor.execute("""
        SELECT * FROM contacts
        ORDER BY id DESC
    """)

    contacts = cursor.fetchall()

    # Count users
    cursor.execute("SELECT COUNT(*) FROM users")
    total_users = cursor.fetchone()[0]

    # Count messages
    cursor.execute("SELECT COUNT(*) FROM contacts")
    total_messages = cursor.fetchone()[0]

    conn.close()

    return render_template(
        'admin.html',
        users=users,
        contacts=contacts,
        total_users=total_users,
        total_messages=total_messages,
        search=search
    )
# Task 17 - Student Management System
# Task 17 + Task 20 - Student Management and Search

@app.route('/task17', methods=['GET', 'POST'])
def task17():

    conn = get_db_connection()
    cursor = conn.cursor()

    cursor.execute("""
        CREATE TABLE IF NOT EXISTS students (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT NOT NULL,
            email TEXT NOT NULL,
            course TEXT NOT NULL
        )
    """)

    if request.method == 'POST':

        name = request.form['name']
        email = request.form['email']
        course = request.form['course']

        cursor.execute("""
            INSERT INTO students (name, email, course)
            VALUES (?, ?, ?)
        """, (name, email, course))

        conn.commit()
        conn.close()

        flash("Student added successfully!")
        return redirect(url_for('task17'))

    # Search functionality
    search = request.args.get('search', '').strip()

    if search:
        cursor.execute("""
            SELECT * FROM students
            WHERE name LIKE ? OR email LIKE ? OR course LIKE ?
            ORDER BY id DESC
        """, (
            '%' + search + '%',
            '%' + search + '%',
            '%' + search + '%'
        ))
    else:
        cursor.execute("SELECT * FROM students ORDER BY id DESC")

    students = cursor.fetchall()
    conn.close()

    return render_template(
        'task17.html',
        students=students,
        search=search
    )
# Task 18 - Edit Student Details

@app.route('/edit_student/<int:student_id>', methods=['GET', 'POST'])
def edit_student(student_id):

    conn = get_db_connection()
    cursor = conn.cursor()

    if request.method == 'POST':

        name = request.form['name']
        email = request.form['email']
        course = request.form['course']

        cursor.execute("""
            UPDATE students
            SET name = ?, email = ?, course = ?
            WHERE id = ?
        """, (name, email, course, student_id))

        conn.commit()
        conn.close()

        flash("Student details updated successfully!")
        return redirect(url_for('task17'))

    cursor.execute(
        "SELECT * FROM students WHERE id = ?", (student_id,)
    )

    student = cursor.fetchone()
    conn.close()

    if student is None:
        return "Student not found", 404

    return render_template('edit_student.html', student=student)
# Task 19 - Delete Student

@app.route('/delete_student/<int:student_id>', methods=['POST'])
def delete_student(student_id):

    conn = get_db_connection()
    cursor = conn.cursor()

    cursor.execute(
        "DELETE FROM students WHERE id = ?",
        (student_id,)
    )

    conn.commit()
    conn.close()

    flash("Student deleted successfully!")

    return redirect(url_for('task17'))
# Task 22 - Export Students to Excel

@app.route('/export-students')
def export_students():

    conn = get_db_connection()
    cursor = conn.cursor()

    cursor.execute("""
        SELECT id, name, email, course
        FROM students
        ORDER BY id DESC
    """)

    students = cursor.fetchall()
    conn.close()

    # Create Excel Workbook
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Student Records"

    # Excel Heading
    headers = ["ID", "Student Name", "Email", "Course"]

    sheet.append(headers)

    # Heading Styling
    for cell in sheet[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill(
            start_color="172554",
            end_color="172554",
            fill_type="solid"
        )
        cell.alignment = Alignment(horizontal="center")

    # Add Student Records
    for student in students:
        sheet.append([
            student[0],
            student[1],
            student[2],
            student[3]
        ])

    # Set Column Width
    sheet.column_dimensions['A'].width = 10
    sheet.column_dimensions['B'].width = 25
    sheet.column_dimensions['C'].width = 30
    sheet.column_dimensions['D'].width = 20

    # Save Excel in Memory
    output = BytesIO()
    workbook.save(output)
    output.seek(0)

    return send_file(
        output,
        as_attachment=True,
        download_name="student_records.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )   
    


@app.route('/add_employee', methods=['GET', 'POST'])
def add_employee():

    if request.method == 'POST':

        name = request.form['name']
        age = request.form['age']
        gender = request.form['gender']
        department = request.form['department']
        designation = request.form['designation']
        salary = request.form['salary']
        email = request.form['email']
        phone = request.form['phone']

        conn = get_db_connection()

        conn.execute('''
            INSERT INTO employees
            (name, age, gender, department, designation, salary, email, phone)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?)
        ''', (name, age, gender, department, designation, salary, email, phone))

        conn.commit()
        conn.close()

        flash('Employee Added Successfully!', 'success')

        return redirect(url_for('add_employee'))

    return render_template('add_employee.html')
@app.route('/employees')
def employees():

    search = request.args.get('search', '')

    conn = get_db_connection()

    employees = conn.execute('''
        SELECT * FROM employees
        WHERE name LIKE ? OR department LIKE ?
    ''', ('%' + search + '%', '%' + search + '%')).fetchall()

    conn.close()

    return render_template(
        'employee_list.html',
        employees=employees
    )
@app.route('/edit_employee/<int:id>', methods=['GET', 'POST'])
def edit_employee(id):

    conn = get_db_connection()

    employee = conn.execute(
        'SELECT * FROM employees WHERE id = ?', (id,)
    ).fetchone()

    if employee is None:
        conn.close()
        return "Employee Not Found", 404

    if request.method == 'POST':

        name = request.form['name']
        age = request.form['age']
        gender = request.form['gender']
        department = request.form['department']
        designation = request.form['designation']
        salary = request.form['salary']
        email = request.form['email']
        phone = request.form['phone']

        conn.execute('''
            UPDATE employees
            SET name=?, age=?, gender=?, department=?,
                designation=?, salary=?, email=?, phone=?
            WHERE id=?
        ''', (name, age, gender, department,
              designation, salary, email, phone, id))

        conn.commit()
        conn.close()

        flash('Employee Updated Successfully!', 'success')

        return redirect(url_for('employees'))

    conn.close()

    return render_template(
        'edit_employee.html',
        employee=employee
    )
@app.route('/delete_employee/<int:id>', methods=['POST'])
def delete_employee(id):

    conn = get_db_connection()

    conn.execute(
        'DELETE FROM employees WHERE id = ?',
        (id,)
    )

    conn.commit()
    conn.close()

    flash('Employee Deleted Successfully!', 'success')

    return redirect(url_for('employees'))
# TASK 4 - Notes Application Using File Handling

@app.route('/notes', methods=['GET', 'POST'])
def notes():

    message = ""

    if request.method == 'POST':

        note = request.form['note']
        action = request.form['action']

        if action == 'write':
            with open('notes.txt', 'w') as file:
                file.write(note)
            message = "Note saved successfully!"

        elif action == 'append':
            with open('notes.txt', 'a') as file:
                file.write("\n" + note)
            message = "Note added successfully!"

    try:
        with open('notes.txt', 'r') as file:
            notes_data = file.read()
    except FileNotFoundError:
        notes_data = ""

    return render_template(
        'notes.html',
        message=message,
        notes_data=notes_data
    )
# TASK 5 - Student and Employee Classes Using OOPs

class Student:

    def __init__(self, name, roll_no, course):
        self.name = name
        self.roll_no = roll_no
        self.course = course

    def get_details(self):
        return {
            "name": self.name,
            "roll_no": self.roll_no,
            "course": self.course
        }


class Employee:

    def __init__(self, name, employee_id, department, salary):
        self.name = name
        self.employee_id = employee_id
        self.department = department
        self.salary = salary

    def get_details(self):
        return {
            "name": self.name,
            "employee_id": self.employee_id,
            "department": self.department,
            "salary": self.salary
        }


@app.route('/oops', methods=['GET', 'POST'])
def oops():

    student = None
    employee = None

    if request.method == 'POST':

        if request.form['type'] == 'student':

            student_obj = Student(
                request.form['name'],
                request.form['roll_no'],
                request.form['course']
            )

            student = student_obj.get_details()

        elif request.form['type'] == 'employee':

            employee_obj = Employee(
                request.form['name'],
                request.form['employee_id'],
                request.form['department'],
                request.form['salary']
            )

            employee = employee_obj.get_details()

    return render_template(
        'oops.html',
        student=student,
        employee=employee
    )
# TASK 25 - Calculator with Exception Handling

@app.route('/exception-calculator', methods=['GET', 'POST'])
def exception_calculator():

    result = None
    error = None

    if request.method == 'POST':

        try:
            num1 = float(request.form['num1'])
            num2 = float(request.form['num2'])
            operation = request.form['operation']

            if operation == 'add':
                result = num1 + num2

            elif operation == 'subtract':
                result = num1 - num2

            elif operation == 'multiply':
                result = num1 * num2

            elif operation == 'divide':
                result = num1 / num2

            else:
                error = "Invalid operation!"

        except ValueError:
            error = "Please enter valid numbers!"

        except ZeroDivisionError:
            error = "Cannot divide by zero!"

    return render_template(
        'exception_calculator.html',
        result=result,
        error=error
    )
@app.route('/student_profile/<int:id>')
def student_profile(id):

    conn = get_db_connection()

    student = conn.execute(
        'SELECT * FROM students WHERE id = ?',
        (id,)
    ).fetchone()

    conn.close()

    if student is None:
        return "Student Not Found"

    return render_template('student_profile.html', student=student)
# TASK 26 - STUDENT PROFILE SYSTEM

def create_task26_table():

    conn = get_db_connection()

    conn.execute('''
        CREATE TABLE IF NOT EXISTS student_profiles (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT NOT NULL,
            age INTEGER NOT NULL,
            course TEXT NOT NULL,
            percentage REAL NOT NULL
        )
    ''')

    conn.commit()
    conn.close()


# TASK 29 - SEARCH STUDENT

@app.route('/task26', methods=['GET', 'POST'])
def task26_students():

    create_task26_table()

    conn = get_db_connection()

    if request.method == 'POST':

        name = request.form['name']
        age = request.form['age']
        course = request.form['course']
        percentage = request.form['percentage']

        conn.execute('''
            INSERT INTO student_profiles
            (name, age, course, percentage)
            VALUES (?, ?, ?, ?)
        ''', (name, age, course, percentage))

        conn.commit()
        conn.close()

        flash('Student Added Successfully!', 'success')

        return redirect(url_for('task26_students'))

    search_query = request.args.get('search', '').strip()

    if search_query:

        students = conn.execute('''
            SELECT * FROM student_profiles
            WHERE name LIKE ?
            OR course LIKE ?
            OR CAST(id AS TEXT) LIKE ?
        ''', (
            '%' + search_query + '%',
            '%' + search_query + '%',
            '%' + search_query + '%'
        )).fetchall()

    else:

        students = conn.execute(
            'SELECT * FROM student_profiles'
        ).fetchall()

    conn.close()

    return render_template(
        'task26_students.html',
        students=students,
        search_query=search_query
    )


@app.route('/task26/profile/<int:id>')
def task26_profile(id):

    create_task26_table()

    conn = get_db_connection()

    student = conn.execute(
        'SELECT * FROM student_profiles WHERE id = ?',
        (id,)
    ).fetchone()

    conn.close()

    if student is None:
        return "Student Not Found"

    return render_template(
        'task26_profile.html',
        student=student
    )
# TASK 27 - EDIT STUDENT DETAILS

@app.route('/task27/edit/<int:id>', methods=['GET', 'POST'])
def task27_edit(id):

    conn = get_db_connection()

    student = conn.execute(
        'SELECT * FROM student_profiles WHERE id = ?',
        (id,)
    ).fetchone()

    if student is None:
        conn.close()
        return "Student Not Found"

    if request.method == 'POST':

        name = request.form['name']
        age = request.form['age']
        course = request.form['course']
        percentage = request.form['percentage']

        conn.execute('''
            UPDATE student_profiles
            SET name = ?, age = ?, course = ?, percentage = ?
            WHERE id = ?
        ''', (name, age, course, percentage, id))

        conn.commit()
        conn.close()

        flash('Student Updated Successfully!', 'success')

        return redirect(url_for('task26_students'))

    conn.close()

    return render_template(
        'task27_edit.html',
        student=student
    )
# TASK 28 - DELETE STUDENT

@app.route('/task28/delete/<int:id>', methods=['POST'])
def task28_delete(id):

    conn = get_db_connection()

    conn.execute(
        'DELETE FROM student_profiles WHERE id = ?',
        (id,)
    )

    conn.commit()
    conn.close()

    flash('Student Deleted Successfully!', 'success')

    return redirect(url_for('task26_students'))
# TASK 30 - STUDENT DASHBOARD

@app.route('/task30/dashboard')
def task30_dashboard():

    conn = get_db_connection()

    total_students = conn.execute(
        'SELECT COUNT(*) FROM student_profiles'
    ).fetchone()[0]

    total_courses = conn.execute(
        'SELECT COUNT(DISTINCT course) FROM student_profiles'
    ).fetchone()[0]

    average_percentage = conn.execute(
        'SELECT AVG(percentage) FROM student_profiles'
    ).fetchone()[0]

    highest_percentage = conn.execute(
        'SELECT MAX(percentage) FROM student_profiles'
    ).fetchone()[0]

    conn.close()

    return render_template(
        'task30_dashboard.html',
        total_students=total_students,
        total_courses=total_courses,
        average_percentage=average_percentage or 0,
        highest_percentage=highest_percentage or 0
    )
# TASK 31 - STUDENT PERFORMANCE CHART
@app.route('/task31/chart')
def task31_chart():

    conn = get_db_connection()

    students = conn.execute(
        'SELECT name, percentage FROM student_profiles'
    ).fetchall()

    conn.close()

    student_names = []
    percentages = []

    for student in students:
        student_names.append(student['name'])
        percentages.append(float(student['percentage']))

    return render_template(
        'task31_chart.html',
        student_names=student_names,
        percentages=percentages
    )
# TASK 32 - EXPORT STUDENTS TO CSV

@app.route('/task32/export')
def task32_export():

    conn = get_db_connection()

    students = conn.execute("""
        SELECT id, name, age, course, percentage
        FROM student_profiles
    """).fetchall()

    conn.close()

    output = StringIO()
    writer = csv.writer(output)

    writer.writerow([
        'ID', 'Name', 'Age', 'Course', 'Percentage'
    ])

    for student in students:
        writer.writerow([
            student['id'],
            student['name'],
            student['age'],
            student['course'],
            student['percentage']
        ])

    memory_file = BytesIO(output.getvalue().encode('utf-8-sig'))
    memory_file.seek(0)

    return send_file(
        memory_file,
        mimetype='text/csv',
        as_attachment=True,
        download_name='students.csv'
    )
# TASK 33 - STUDENT SEARCH AND FILTER

@app.route('/task33/search', methods=['GET', 'POST'])
def task33_search():

    conn = get_db_connection()

    search = request.args.get('search', '')
    course = request.args.get('course', '')

    query = "SELECT * FROM student_profiles WHERE 1=1"
    params = []

    if search:
        query += " AND name LIKE ?"
        params.append('%' + search + '%')

    if course:
        query += " AND course = ?"
        params.append(course)

    students = conn.execute(query, params).fetchall()

    courses = conn.execute(
        "SELECT DISTINCT course FROM student_profiles"
    ).fetchall()

    conn.close()

    return render_template(
        'task33_search.html',
        students=students,
        courses=courses,
        search=search,
        selected_course=course
    )
# TASK 34 - STUDENT SORTING SYSTEM

@app.route('/task34/sort')
def task34_sort():

    sort_by = request.args.get('sort', 'name')

    sort_options = {
        'name': 'name ASC',
        'percentage': 'percentage DESC',
        'age': 'age ASC'
    }

    order_by = sort_options.get(sort_by, 'name ASC')

    conn = get_db_connection()

    students = conn.execute(
        f"SELECT * FROM student_profiles ORDER BY {order_by}"
    ).fetchall()

    conn.close()

    return render_template(
        'task34_sort.html',
        students=students,
        sort_by=sort_by
    )
if __name__ == '__main__':
    create_table()
    create_products_table()
    create_store_tables()
    ensure_contacts_read_column()
    ensure_payment_columns()
    ensure_products_brand_column()
    ensure_admin_user()
    seed_products()
    seed_smartphones()
    seed_smartphones_batch2()
    seed_smartphones_batch3()
    seed_smartphones_batch4()
    seed_redmi_note15_pro()
    seed_laptops()
    seed_laptops2()
    seed_headphones()
    seed_smartwatches()
    seed_smartphones2()
    seed_laptops3()
    seed_headphones2()
    seed_smartwatches2()
    seed_smartphones3()
    seed_laptops4()
    seed_headphones3()
    seed_smartwatches3()
    ensure_smartphone_images()
    seed_demo_orders()
   
    app.run(host="127.0.0.1", port=8000, debug=True, use_reloader=False)