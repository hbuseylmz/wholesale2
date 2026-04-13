"""
Database initialization script for Wholesale Management System.

Bu script, PostgreSQL veritabanındaki tabloları aşağıdaki şemaya göre
oluşturur (yoksa) ve örnek veriler ekler. Şema, senin pgAdmin'de gösterdiğin
tablolarla uyumludur:
- customer, customer_address
- supplier, supplier_address
- stock, stock_category
- transaction
"""

import psycopg2
from db_config import DB_CONFIG


def init_database():
    """Create database tables (matching current schema) and insert sample data."""
    try:
        conn = psycopg2.connect(**DB_CONFIG)
        cur = conn.cursor()

        # ================== TABLE DEFINITIONS ==================
        # CUSTOMER
        cur.execute(
            """
            CREATE TABLE IF NOT EXISTS customer (
                customer_id SERIAL PRIMARY KEY,
                name VARCHAR(100) NOT NULL,
                company_name VARCHAR(100),
                phone_no VARCHAR(30),
                email VARCHAR(120),
                pending_amount NUMERIC(12, 2) NOT NULL DEFAULT 0,
                registration_date DATE DEFAULT CURRENT_DATE
            )
            """
        )

        # CUSTOMER ADDRESS
        cur.execute(
            """
            CREATE TABLE IF NOT EXISTS customer_address (
                address_id SERIAL PRIMARY KEY,
                customer_id INTEGER REFERENCES customer(customer_id) ON DELETE CASCADE,
                address_type VARCHAR(30) NOT NULL,
                address TEXT NOT NULL
            )
            """
        )

        # SUPPLIER
        cur.execute(
            """
            CREATE TABLE IF NOT EXISTS supplier (
                supplier_id SERIAL PRIMARY KEY,
                name VARCHAR(50) NOT NULL,
                company_name VARCHAR(50),
                contact_no VARCHAR(30),
                email VARCHAR(120),
                image TEXT
            )
            """
        )

        # SUPPLIER ADDRESS
        cur.execute(
            """
            CREATE TABLE IF NOT EXISTS supplier_address (
                address_id SERIAL PRIMARY KEY,
                supplier_id INTEGER REFERENCES supplier(supplier_id) ON DELETE CASCADE,
                address_type VARCHAR(20) NOT NULL,
                address TEXT NOT NULL
            )
            """
        )

        # STOCK
        cur.execute(
            """
            CREATE TABLE IF NOT EXISTS stock (
                stock_id SERIAL PRIMARY KEY,
                name VARCHAR(100) NOT NULL,
                quantity INTEGER NOT NULL DEFAULT 0,
                buying_price NUMERIC(12, 2) NOT NULL DEFAULT 0,
                selling_price NUMERIC(12, 2) NOT NULL DEFAULT 0,
                min_quantity INTEGER NOT NULL DEFAULT 0
            )
            """
        )
        # Eski kurulumlarda kalan image sütununu kaldır (ürün fotoğrafı kullanılmıyor)
        cur.execute("ALTER TABLE stock DROP COLUMN IF EXISTS image")

        # STOCK CATEGORY
        cur.execute(
            """
            CREATE TABLE IF NOT EXISTS stock_category (
                stock_id INTEGER REFERENCES stock(stock_id) ON DELETE CASCADE,
                category VARCHAR(50) NOT NULL,
                PRIMARY KEY (stock_id, category)
            )
            """
        )

        # TRANSACTION
        cur.execute(
            """
            CREATE TABLE IF NOT EXISTS transaction (
                transaction_id SERIAL PRIMARY KEY,
                transaction_type VARCHAR(3) NOT NULL,
                stock_id INTEGER REFERENCES stock(stock_id) ON DELETE SET NULL,
                supplier_id INTEGER REFERENCES supplier(supplier_id) ON DELETE SET NULL,
                customer_id INTEGER REFERENCES customer(customer_id) ON DELETE SET NULL,
                quantity INTEGER NOT NULL,
                unit_cost NUMERIC(12, 2) NOT NULL,
                unit_price NUMERIC(12, 2) NOT NULL,
                transaction_date TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                status VARCHAR(20) NOT NULL DEFAULT 'COMPLETED'
            )
            """
        )
        # Eski örnek veriler / varsayılan: COMPLETE → arayüz ile uyumlu COMPLETED
        cur.execute("UPDATE transaction SET status = 'COMPLETED' WHERE status = 'COMPLETE'")
        cur.execute(
            "ALTER TABLE transaction ALTER COLUMN status SET DEFAULT 'COMPLETED'"
        )

        # PAYMENT / PAYMENT_DETAIL tabloları artık kullanılmıyor, bu yüzden oluşturulmuyor.

        # Indexes for faster queries on transaction table
        cur.execute(
            """
            CREATE INDEX IF NOT EXISTS idx_transaction_date
            ON transaction (transaction_date)
            """
        )
        cur.execute(
            """
            CREATE INDEX IF NOT EXISTS idx_transaction_stock
            ON transaction (stock_id)
            """
        )
        cur.execute(
            """
            CREATE INDEX IF NOT EXISTS idx_transaction_customer
            ON transaction (customer_id)
            """
        )
        cur.execute(
            """
            CREATE INDEX IF NOT EXISTS idx_transaction_supplier
            ON transaction (supplier_id)
            """
        )

        conn.commit()
        print("[OK] Database tables created / verified successfully!")

        # ================== SAMPLE DATA ==================
        # Insert sample data only if main tables are empty
        cur.execute("SELECT COUNT(*) FROM stock")
        stock_count = cur.fetchone()[0]
        cur.execute("SELECT COUNT(*) FROM customer")
        customer_count = cur.fetchone()[0]
        cur.execute("SELECT COUNT(*) FROM supplier")
        supplier_count = cur.fetchone()[0]

        if stock_count == 0 or customer_count == 0 or supplier_count == 0:
            print("[INFO] Inserting sample data...")

            # Sample customers
            if customer_count == 0:
                sample_customers = [
                    ("Ahmet Yılmaz", "Tech Solutions A.Ş.", "+90 555 123 4567", "ahmet@example.com", "İstanbul, Türkiye"),
                    ("Ayşe Demir", "Digital Corp", "+90 555 234 5678", "ayse@example.com", "Ankara, Türkiye"),
                    ("Mehmet Kaya", "Innovation Ltd.", "+90 555 345 6789", "mehmet@example.com", "İzmir, Türkiye"),
                    ("Fatma Şahin", "Smart Business", "+90 555 456 7890", "fatma@example.com", "Bursa, Türkiye"),
                    ("Ali Çelik", "Future Systems", "+90 555 567 8901", "ali@example.com", "Antalya, Türkiye"),
                ]

                for name, company, phone, email, address in sample_customers:
                    # pending_amount default 0, registration_date default CURRENT_DATE
                    cur.execute(
                        """
                        INSERT INTO customer (name, company_name, phone_no, email, pending_amount)
                        VALUES (%s, %s, %s, %s, %s)
                        RETURNING customer_id
                        """,
                        (name, company, phone, email, 0),
                    )
                    customer_id = cur.fetchone()[0]
                    # Default address type "HOME"
                    cur.execute(
                        """
                        INSERT INTO customer_address (customer_id, address_type, address)
                        VALUES (%s, %s, %s)
                        """,
                        (customer_id, "HOME", address),
                    )

                print("[OK] Sample customers inserted!")

            # Sample suppliers
            if supplier_count == 0:
                sample_suppliers = [
                    ("Global Electronics", "Global Electronics Ltd.", "+90 212 111 2233", "info@globalelec.com", "İstanbul, Türkiye"),
                    ("Tech Supply Co.", "Tech Supply Company", "+90 312 222 3344", "contact@techsupply.com", "Ankara, Türkiye"),
                    ("Wholesale Distributors", "Wholesale Distributors Inc.", "+90 232 333 4455", "sales@wholesale.com", "İzmir, Türkiye"),
                    ("Premium Hardware", "Premium Hardware Corp", "+90 224 444 5566", "info@premiumhw.com", "Bursa, Türkiye"),
                    ("Best Components", "Best Components A.Ş.", "+90 242 555 6677", "contact@bestcomp.com", "Antalya, Türkiye"),
                ]

                for name, company, phone, email, address in sample_suppliers:
                    cur.execute(
                        """
                        INSERT INTO supplier (name, company_name, contact_no, email)
                        VALUES (%s, %s, %s, %s)
                        RETURNING supplier_id
                        """,
                        (name, company, phone, email),
                    )
                    supplier_id = cur.fetchone()[0]
                    cur.execute(
                        """
                        INSERT INTO supplier_address (supplier_id, address_type, address)
                        VALUES (%s, %s, %s)
                        """,
                        (supplier_id, "MAIN", address),
                    )

                print("[OK] Sample suppliers inserted!")

            # Sample stock
            if stock_count == 0:
                sample_stock = [
                    ("Laptop", 50, 800.00, 1100.00, 10),
                    ("Mouse", 200, 15.00, 30.00, 50),
                    ("Keyboard", 150, 45.00, 80.00, 30),
                    ("Monitor", 75, 300.00, 500.00, 15),
                    ("Headphones", 100, 60.00, 120.00, 20),
                ]

                for name, qty, buying_price, selling_price, min_qty in sample_stock:
                    cur.execute(
                        """
                        INSERT INTO stock (name, quantity, buying_price, selling_price, min_quantity)
                        VALUES (%s, %s, %s, %s, %s)
                        """,
                        (name, qty, buying_price, selling_price, min_qty),
                    )

                print("[OK] Sample stock inserted!")

            # Sample transactions (IN / OUT) based on stock & customers/suppliers
            cur.execute("SELECT stock_id, name, buying_price FROM stock")
            stocks = cur.fetchall()
            cur.execute("SELECT customer_id FROM customer")
            customers = [row[0] for row in cur.fetchall()]
            cur.execute("SELECT supplier_id FROM supplier")
            suppliers = [row[0] for row in cur.fetchall()]

            from datetime import datetime, timedelta
            from decimal import Decimal
            import random

            for stock_id, name, buying_price in stocks:
                cost_float = float(buying_price)

                # IN transactions (purchases from suppliers)
                for _ in range(3):
                    date = datetime.now() - timedelta(days=random.randint(1, 60))
                    unit_cost = Decimal(str(cost_float))
                    unit_price = unit_cost  # purchase price
                    supplier_id = random.choice(suppliers) if suppliers else None
                    cur.execute(
                        """
                        INSERT INTO transaction
                        (transaction_type, stock_id, supplier_id, quantity, unit_cost, unit_price, transaction_date, status)
                        VALUES ('IN', %s, %s, %s, %s, %s, %s, 'COMPLETED')
                        """,
                        (stock_id, supplier_id, random.randint(10, 50), unit_cost, unit_price, date),
                    )

                # OUT transactions (sales to customers)
                for _ in range(5):
                    date = datetime.now() - timedelta(days=random.randint(1, 60))
                    unit_cost = Decimal(str(cost_float))
                    sale_factor = 1.2 + random.uniform(0, 0.3)  # 20–50% margin
                    unit_price = Decimal(str(cost_float * sale_factor))
                    customer_id = random.choice(customers) if customers else None
                    cur.execute(
                        """
                        INSERT INTO transaction
                        (transaction_type, stock_id, customer_id, quantity, unit_cost, unit_price, transaction_date, status)
                        VALUES ('OUT', %s, %s, %s, %s, %s, %s, 'COMPLETED')
                        """,
                        (stock_id, customer_id, random.randint(1, 20), unit_cost, unit_price, date),
                    )

            conn.commit()
            print("[OK] Sample transactions inserted successfully!")
        else:
            print("[INFO] Database already contains data, skipping sample data insertion.")

        cur.close()
        conn.close()

    except psycopg2.Error as e:
        print(f"[ERROR] Database error: {e}")
        raise
    except Exception as e:
        print(f"[ERROR] Error: {e}")
        raise


if __name__ == "__main__":
    print("Initializing database...")
    init_database()
    print("Database initialization complete!")

"""
Database initialization script for Wholesale Management System
Creates the necessary tables: stock and transactions
"""
import psycopg2
from db_config import DB_CONFIG

def init_database():
    """Create database tables if they don't exist"""
    try:
        conn = psycopg2.connect(**DB_CONFIG)
        cur = conn.cursor()
        
        # Create customers table
        cur.execute("""
            CREATE TABLE IF NOT EXISTS customers (
                customer_id SERIAL PRIMARY KEY,
                name VARCHAR(255) NOT NULL,
                email VARCHAR(255),
                phone VARCHAR(50),
                address TEXT,
                company_name VARCHAR(255),
                created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
            )
        """)
        
        # Create suppliers table
        cur.execute("""
            CREATE TABLE IF NOT EXISTS suppliers (
                supplier_id SERIAL PRIMARY KEY,
                name VARCHAR(255) NOT NULL,
                email VARCHAR(255),
                phone VARCHAR(50),
                address TEXT,
                company_name VARCHAR(255),
                created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
            )
        """)
        
        # Create stock table
        cur.execute("""
            CREATE TABLE IF NOT EXISTS stock (
                stock_id SERIAL PRIMARY KEY,
                name VARCHAR(255) NOT NULL,
                quantity INTEGER NOT NULL DEFAULT 0,
                min_quantity INTEGER NOT NULL DEFAULT 10,
                unit_cost DECIMAL(10, 2) NOT NULL DEFAULT 0.00,
                created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
            )
        """)
        
        # Create transactions table
        cur.execute("""
            CREATE TABLE IF NOT EXISTS transactions (
                transaction_id SERIAL PRIMARY KEY,
                stock_id INTEGER REFERENCES stock(stock_id) ON DELETE CASCADE,
                customer_id INTEGER REFERENCES customers(customer_id) ON DELETE SET NULL,
                supplier_id INTEGER REFERENCES suppliers(supplier_id) ON DELETE SET NULL,
                transaction_type VARCHAR(10) NOT NULL CHECK (transaction_type IN ('IN', 'OUT')),
                quantity INTEGER NOT NULL,
                unit_price DECIMAL(10, 2) NOT NULL,
                unit_cost DECIMAL(10, 2) NOT NULL,
                transaction_date TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                notes TEXT
            )
        """)
        
        # Create index for better query performance
        cur.execute("""
            CREATE INDEX IF NOT EXISTS idx_transactions_date 
            ON transactions(transaction_date)
        """)
        
        cur.execute("""
            CREATE INDEX IF NOT EXISTS idx_transactions_stock 
            ON transactions(stock_id)
        """)
        
        cur.execute("""
            CREATE INDEX IF NOT EXISTS idx_transactions_customer 
            ON transactions(customer_id)
        """)
        
        cur.execute("""
            CREATE INDEX IF NOT EXISTS idx_transactions_supplier 
            ON transactions(supplier_id)
        """)
        
        conn.commit()
        print("[OK] Database tables created successfully!")
        
        # Insert sample data if tables are empty
        cur.execute("SELECT COUNT(*) FROM stock")
        stock_count = cur.fetchone()[0]
        cur.execute("SELECT COUNT(*) FROM customers")
        customer_count = cur.fetchone()[0]
        cur.execute("SELECT COUNT(*) FROM suppliers")
        supplier_count = cur.fetchone()[0]
        
        if stock_count == 0 or customer_count == 0 or supplier_count == 0:
            print("[INFO] Inserting sample data...")
            
            # Insert sample customers
            if customer_count == 0:
                sample_customers = [
                    ("Ahmet Yılmaz", "ahmet@example.com", "+90 555 123 4567", "İstanbul, Türkiye", "Tech Solutions A.Ş."),
                    ("Ayşe Demir", "ayse@example.com", "+90 555 234 5678", "Ankara, Türkiye", "Digital Corp"),
                    ("Mehmet Kaya", "mehmet@example.com", "+90 555 345 6789", "İzmir, Türkiye", "Innovation Ltd."),
                    ("Fatma Şahin", "fatma@example.com", "+90 555 456 7890", "Bursa, Türkiye", "Smart Business"),
                    ("Ali Çelik", "ali@example.com", "+90 555 567 8901", "Antalya, Türkiye", "Future Systems")
                ]
                
                for name, email, phone, address, company in sample_customers:
                    cur.execute("""
                        INSERT INTO customers (name, email, phone, address, company_name)
                        VALUES (%s, %s, %s, %s, %s)
                    """, (name, email, phone, address, company))
                print("[OK] Sample customers inserted!")
            
            # Insert sample suppliers
            if supplier_count == 0:
                sample_suppliers = [
                    ("Global Electronics", "info@globalelec.com", "+90 212 111 2233", "İstanbul, Türkiye", "Global Electronics Ltd."),
                    ("Tech Supply Co.", "contact@techsupply.com", "+90 312 222 3344", "Ankara, Türkiye", "Tech Supply Company"),
                    ("Wholesale Distributors", "sales@wholesale.com", "+90 232 333 4455", "İzmir, Türkiye", "Wholesale Distributors Inc."),
                    ("Premium Hardware", "info@premiumhw.com", "+90 224 444 5566", "Bursa, Türkiye", "Premium Hardware Corp"),
                    ("Best Components", "contact@bestcomp.com", "+90 242 555 6677", "Antalya, Türkiye", "Best Components A.Ş.")
                ]
                
                for name, email, phone, address, company in sample_suppliers:
                    cur.execute("""
                        INSERT INTO suppliers (name, email, phone, address, company_name)
                        VALUES (%s, %s, %s, %s, %s)
                    """, (name, email, phone, address, company))
                print("[OK] Sample suppliers inserted!")
            
            # Insert sample stock
            if stock_count == 0:
                sample_stock = [
                    ("Laptop", 50, 10, 800.00),
                    ("Mouse", 200, 50, 15.00),
                    ("Keyboard", 150, 30, 45.00),
                    ("Monitor", 75, 15, 300.00),
                    ("Headphones", 100, 20, 60.00)
                ]
                
                for name, qty, min_qty, cost in sample_stock:
                    cur.execute("""
                        INSERT INTO stock (name, quantity, min_quantity, unit_cost)
                        VALUES (%s, %s, %s, %s)
                    """, (name, qty, min_qty, cost))
                print("[OK] Sample stock inserted!")
            
            # Get IDs for transactions
            cur.execute("SELECT stock_id, name, unit_cost FROM stock")
            stocks = cur.fetchall()
            cur.execute("SELECT customer_id FROM customers")
            customers = [row[0] for row in cur.fetchall()]
            cur.execute("SELECT supplier_id FROM suppliers")
            suppliers = [row[0] for row in cur.fetchall()]
            
            # Insert sample transactions
            import random
            from datetime import datetime, timedelta
            from decimal import Decimal
            
            for stock_id, name, unit_cost in stocks:
                # Convert unit_cost to float for calculations
                cost_float = float(unit_cost)
                
                # Some IN transactions (from suppliers)
                for _ in range(3):
                    date = datetime.now() - timedelta(days=random.randint(1, 60))
                    in_price = Decimal(str(cost_float * 0.9))
                    supplier_id = random.choice(suppliers) if suppliers else None
                    cur.execute("""
                        INSERT INTO transactions 
                        (stock_id, supplier_id, transaction_type, quantity, unit_price, unit_cost, transaction_date)
                        VALUES (%s, %s, 'IN', %s, %s, %s, %s)
                    """, (stock_id, supplier_id, random.randint(10, 50), in_price, unit_cost, date))
                
                # Some OUT transactions (sales to customers)
                for _ in range(5):
                    date = datetime.now() - timedelta(days=random.randint(1, 60))
                    sale_price = Decimal(str(cost_float * (1.2 + random.uniform(0, 0.3))))  # 20-50% profit margin
                    customer_id = random.choice(customers) if customers else None
                    cur.execute("""
                        INSERT INTO transactions 
                        (stock_id, customer_id, transaction_type, quantity, unit_price, unit_cost, transaction_date)
                        VALUES (%s, %s, 'OUT', %s, %s, %s, %s)
                    """, (stock_id, customer_id, random.randint(1, 20), sale_price, unit_cost, date))
            
            conn.commit()
            print("[OK] Sample transactions inserted successfully!")
        else:
            print("[INFO] Database already contains data, skipping sample data insertion.")
        
        cur.close()
        conn.close()
        
    except psycopg2.Error as e:
        print(f"[ERROR] Database error: {e}")
        raise
    except Exception as e:
        print(f"[ERROR] Error: {e}")
        raise

if __name__ == "__main__":
    print("Initializing database...")
    init_database()
    print("Database initialization complete!")

