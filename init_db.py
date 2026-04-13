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

