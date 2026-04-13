import streamlit as st
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
from datetime import datetime, timedelta
from db import get_connection
import psycopg2
from decimal import Decimal
import base64
import io
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from reportlab.lib.pagesizes import letter, A4
from reportlab.lib import colors
from reportlab.lib.units import inch
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer, PageBreak
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.enums import TA_CENTER, TA_LEFT
from PIL import Image

st.set_page_config(page_title="Wholesale Management System", layout="wide", initial_sidebar_state="expanded")

# Custom JavaScript to prevent Enter key from navigating away
# This script prevents Enter key from triggering form submission in text inputs
st.markdown("""
    <script>
        function preventEnterNavigation() {
            // Find all text inputs
            const inputs = document.querySelectorAll('input[type="text"]');
            inputs.forEach(input => {
                // Remove existing listeners to avoid duplicates
                const newInput = input.cloneNode(true);
                input.parentNode.replaceChild(newInput, input);
                
                // Add new listener
                newInput.addEventListener('keydown', function(e) {
                    if (e.key === 'Enter' || e.keyCode === 13) {
                        e.preventDefault();
                        e.stopPropagation();
                        e.stopImmediatePropagation();
                        return false;
                    }
                }, true);
            });
        }
        
        // Run on page load
        if (document.readyState === 'loading') {
            document.addEventListener('DOMContentLoaded', preventEnterNavigation);
        } else {
            preventEnterNavigation();
        }
        
        // Also run after Streamlit reruns
        const observer = new MutationObserver(function(mutations) {
            preventEnterNavigation();
        });
        observer.observe(document.body, { childList: true, subtree: true });
    </script>
""", unsafe_allow_html=True)

# Sidebar Navigation
st.sidebar.title("📊 Navigation")

# Handle navigation from quick actions
if 'navigate_to' in st.session_state:
    page_options = [
        "🏠 Dashboard",
        "📦 Stock Management",
        "👤 Customer Management",
        "🏭 Supplier Management",
        "💰 Transaction Management",
        "💳 Payment Management",
        "🚚 Delivery Management",
        "📊 Reports",
        "🔍 Search & Filter"
    ]
    navigate_to = st.session_state.pop('navigate_to')
    default_index = page_options.index(navigate_to) if navigate_to in page_options else 0
else:
    default_index = 0

page = st.sidebar.selectbox(
    "Choose a page",
    [
        "🏠 Dashboard",
        "📦 Stock Management",
        "👤 Customer Management",
        "🏭 Supplier Management",
        "💰 Transaction Management",
        "💳 Payment Management",
        "🚚 Delivery Management",
        "📊 Reports",
        "🔍 Search & Filter"
    ],
    index=default_index
)

# Helper Functions
def normalize_phone(phone):
    """Remove +90 prefix and normalize phone number"""
    if not phone:
        return phone
    phone = str(phone).strip()
    # Remove +90 prefix
    if phone.startswith('+90'):
        phone = phone[3:].strip()
    elif phone.startswith('0090'):
        phone = phone[4:].strip()
    elif phone.startswith('90') and len(phone) > 10:
        phone = phone[2:].strip()
    return phone

def safe_get_connection():
    """Safely get database connection with error handling"""
    try:
        return get_connection()
    except ConnectionError as e:
        st.error(str(e))
        st.stop()
        return None
    except (psycopg2.OperationalError, psycopg2.InterfaceError) as e:
        st.error(f"❌ Database connection error: {str(e)}\n\n"
                "Please check:\n"
                "1. Is PostgreSQL service running? (services.msc)\n"
                "2. Are the information in db_config.py correct?\n"
                "3. Is firewall blocking the connection?")
        st.stop()
        return None
    except Exception as e:
        st.error(f"❌ Unexpected error: {str(e)}")
        st.stop()
        return None
def update_stock_quantity(stock_id, quantity_change):
    """Update stock quantity after transaction"""
    conn = safe_get_connection()
    if conn is None:
        return False
    try:
        cur = conn.cursor()
        cur.execute("""
            UPDATE stock 
            SET quantity = quantity + %s 
            WHERE stock_id = %s
        """, (quantity_change, stock_id))
        conn.commit()
        cur.close()
        return True
    except Exception as e:
        st.error(f"Error updating stock: {e}")
        return False
    finally:
        if conn:
            conn.close()

def create_pdf_report(df, title, filename):
    """Create a PDF report from DataFrame"""
    buffer = io.BytesIO()
    doc = SimpleDocTemplate(buffer, pagesize=A4, topMargin=0.5*inch, bottomMargin=0.5*inch)
    elements = []
    
    # Styles
    styles = getSampleStyleSheet()
    title_style = ParagraphStyle(
        'CustomTitle',
        parent=styles['Heading1'],
        fontSize=18,
        textColor=colors.HexColor('#1f77b4'),
        spaceAfter=30,
        alignment=TA_CENTER
    )
    
    # Title
    elements.append(Paragraph(title, title_style))
    elements.append(Spacer(1, 0.2*inch))
    
    # Date
    date_str = f"Generated on: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}"
    elements.append(Paragraph(date_str, styles['Normal']))
    elements.append(Spacer(1, 0.3*inch))
    
    if df.empty:
        elements.append(Paragraph("No data available for this report.", styles['Normal']))
    else:
        # Prepare data for table
        # Convert DataFrame to list of lists
        data = [df.columns.tolist()]  # Header
        for _, row in df.iterrows():
            data.append([str(val) if pd.notna(val) else '' for val in row])
        
        # Create table
        table = Table(data)
        table.setStyle(TableStyle([
            ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#4472C4')),
            ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
            ('ALIGN', (0, 0), (-1, -1), 'LEFT'),
            ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
            ('FONTSIZE', (0, 0), (-1, 0), 10),
            ('BOTTOMPADDING', (0, 0), (-1, 0), 12),
            ('BACKGROUND', (0, 1), (-1, -1), colors.beige),
            ('GRID', (0, 0), (-1, -1), 1, colors.black),
            ('FONTSIZE', (0, 1), (-1, -1), 8),
            ('ROWBACKGROUNDS', (0, 1), (-1, -1), [colors.white, colors.lightgrey]),
        ]))
        
        elements.append(table)
        elements.append(Spacer(1, 0.2*inch))
        elements.append(Paragraph(f"Total Records: {len(df)}", styles['Normal']))
    
    # Build PDF
    doc.build(elements)
    buffer.seek(0)
    return buffer.getvalue()

def create_excel_export(df, filename):
    """Create a formatted Excel file from DataFrame"""
    buffer = io.BytesIO()
    wb = Workbook()
    ws = wb.active
    ws.title = "Data"
    
    # Header style
    header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    header_font = Font(bold=True, color="FFFFFF", size=11)
    header_alignment = Alignment(horizontal="center", vertical="center")
    border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )
    
    # Write headers
    for col_num, column_title in enumerate(df.columns, 1):
        cell = ws.cell(row=1, column=col_num)
        cell.value = column_title
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = header_alignment
        cell.border = border
    
    # Write data
    for row_num, row_data in enumerate(df.values, 2):
        for col_num, cell_value in enumerate(row_data, 1):
            cell = ws.cell(row=row_num, column=col_num)
            cell.value = cell_value
            cell.border = border
            cell.alignment = Alignment(horizontal="left", vertical="center")
            
            # Alternate row colors
            if row_num % 2 == 0:
                cell.fill = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")
    
    # Auto-adjust column widths
    for col_num, column_title in enumerate(df.columns, 1):
        max_length = max(
            len(str(column_title)),
            df[column_title].astype(str).map(len).max() if not df.empty else 10
        )
        adjusted_width = min(max_length + 2, 50)
        ws.column_dimensions[get_column_letter(col_num)].width = adjusted_width
    
    # Freeze header row
    ws.freeze_panes = "A2"
    
    wb.save(buffer)
    buffer.seek(0)
    return buffer.getvalue()

# ==================== DASHBOARD PAGE ====================
if page == "🏠 Dashboard":
    st.title("🏠 Dashboard")
    st.caption("Overview of your wholesale business")
    conn = get_connection()
    try:
        col1, col2, col3, col4 = st.columns(4)
        with col1:
            df = pd.read_sql("SELECT COUNT(*) as count FROM stock", conn)
            st.metric("Total Products", int(df.iloc[0]['count']))
        with col2:
            df = pd.read_sql("SELECT COUNT(*) as count FROM customer", conn)
            st.metric("Total Customers", int(df.iloc[0]['count']))
        with col3:
            df = pd.read_sql("""
                SELECT SUM(quantity * buying_price) as total 
                FROM stock
            """, conn)
            total_val = df.iloc[0]['total'] if df.iloc[0]['total'] else 0
            st.metric("Inventory Value", f"{total_val:,.2f} TL")
        with col4:
            df = pd.read_sql("""
                SELECT SUM(pending_amount) as total 
                FROM customer
            """, conn)
            pending = df.iloc[0]['total'] if df.iloc[0]['total'] else 0
            st.metric("Pending Payments", f"{pending:,.2f} TL")
        st.divider()
        # Quick Actions
        st.subheader("⚡ Quick Actions")
        action_col1, action_col2, action_col3, action_col4 = st.columns(4)
        
        with action_col1:
            if st.button("💰 Quick Sale", use_container_width=True, type="secondary"):
                st.session_state['navigate_to'] = "💰 Transaction Management"
                st.session_state['quick_sale'] = True
                st.rerun()
        
        with action_col2:
            if st.button("📦 Add Product", use_container_width=True, type="secondary"):
                st.info("💡 Go to **Stock Management → Add Product** to add a new product")
        
        with action_col3:
            if st.button("⚠️ Low Stock List", use_container_width=True, type="secondary"):
                # Show low stock items directly
                low_stock_df = pd.read_sql("""
                    SELECT name, quantity, min_quantity,
                           (min_quantity - quantity) AS needed
                    FROM stock
                    WHERE quantity < min_quantity
                    ORDER BY needed DESC
                """, conn)
                if not low_stock_df.empty:
                    st.warning(f"⚠️ {len(low_stock_df)} item(s) need restocking!")
                    st.dataframe(low_stock_df, use_container_width=True)
                else:
                    st.success("✅ All items are well stocked!")
        
        with action_col4:
            if st.button("👤 Add Customer", use_container_width=True, type="secondary"):
                st.info("💡 Go to **Customer Management → Add Customer** to add a new customer")
        
        st.divider()
        
        # Charts Row 1
        col1, col2 = st.columns(2)
        
        with col1:
            st.subheader("📈 Monthly Sales Trend")
            df = pd.read_sql("""
                SELECT 
                    TO_CHAR(DATE_TRUNC('month', transaction_date), 'YYYY-MM') AS month,
                    SUM(quantity * unit_price) AS revenue
                FROM transaction
                WHERE transaction_type = 'OUT'
                GROUP BY DATE_TRUNC('month', transaction_date)
                ORDER BY month DESC
                LIMIT 12
            """, conn)
            
            if not df.empty:
                fig = px.line(df, x='month', y='revenue', 
                            title='Monthly Revenue Trend',
                            labels={'revenue': 'Revenue (TL)', 'month': 'Month'})
                st.plotly_chart(fig, use_container_width=True)
            else:
                st.info("No sales data available")
        
        with col2:
            st.subheader("💰 Monthly Profit")
            df = pd.read_sql("""
                SELECT 
                    TO_CHAR(DATE_TRUNC('month', transaction_date), 'YYYY-MM') AS month,
                    SUM(quantity * unit_price) - SUM(quantity * unit_cost) AS profit
                FROM transaction
                WHERE transaction_type = 'OUT'
                GROUP BY DATE_TRUNC('month', transaction_date)
                ORDER BY month DESC
                LIMIT 12
            """, conn)
            
            if not df.empty:
                fig = px.bar(df, x='month', y='profit',
                           title='Monthly Profit',
                           labels={'profit': 'Profit (TL)', 'month': 'Month'},
                           color='profit', color_continuous_scale='Greens')
                st.plotly_chart(fig, use_container_width=True)
            else:
                st.info("No profit data available")
        
        # Charts Row 2
        col1, col2 = st.columns(2)
        
        with col1:
            st.subheader("🏆 Top 10 Best Selling Products")
            df = pd.read_sql("""
                SELECT 
                    s.name,
                    SUM(t.quantity) as total_sold
                FROM transaction t
                JOIN stock s ON t.stock_id = s.stock_id
                WHERE t.transaction_type = 'OUT'
                GROUP BY s.name
                ORDER BY total_sold DESC
                LIMIT 10
            """, conn)
            
            if not df.empty:
                fig = px.bar(df, x='total_sold', y='name', orientation='h',
                           title='Top Selling Products',
                           labels={'total_sold': 'Quantity Sold', 'name': 'Product'})
                fig.update_layout(yaxis={'categoryorder': 'total ascending'})
                st.plotly_chart(fig, use_container_width=True)
            else:
                st.info("No sales data available")
        
        with col2:
            st.subheader("👥 Top 10 Customers")
            df = pd.read_sql("""
                SELECT 
                    c.name,
                    SUM(t.quantity * t.unit_price) as total_spent
                FROM transaction t
                JOIN customer c ON t.customer_id = c.customer_id
                WHERE t.transaction_type = 'OUT'
                GROUP BY c.name
                ORDER BY total_spent DESC
                LIMIT 10
            """, conn)
            
            if not df.empty:
                fig = px.pie(df, values='total_spent', names='name',
                           title='Top Customers by Revenue')
                st.plotly_chart(fig, use_container_width=True)
            else:
                st.info("No customer data available")
        
        # Low Stock Alert
        st.divider()
        st.subheader("⚠️ Low Stock Alert")
        df = pd.read_sql("""
            SELECT name, quantity, min_quantity,
                   (min_quantity - quantity) AS needed
            FROM stock
            WHERE quantity < min_quantity
            ORDER BY needed DESC
        """, conn)
        
        if not df.empty:
            st.dataframe(df, use_container_width=True)
            st.warning(f"⚠️ {len(df)} item(s) need restocking!")
        else:
            st.success("✅ All items are well stocked!")
            
    except Exception as e:
        st.error(f"Error loading dashboard: {e}")
    finally:
        conn.close()

# ==================== STOCK MANAGEMENT PAGE ====================
elif page == "📦 Stock Management":
    st.title("📦 Stock Management")
    
    tab1, tab2, tab3, tab4 = st.tabs(["View Stock", "Add Product", "Edit Product", "Delete Product"])
    with tab1:
        st.subheader("Current Stock")
        conn = get_connection()
        try:
            # Search and filter
            col1, col2 = st.columns(2)
            with col1:
                search_term = st.text_input("🔍 Search by name", key="stock_search")
            with col2:
                category_filter = st.text_input("🔍 Filter by category", key="stock_category")
            query = """
                SELECT 
                    s.stock_id, 
                    s.name, 
                    s.quantity, 
                    s.min_quantity, 
                    s.buying_price,
                    s.selling_price,
                    s.image,
                    STRING_AGG(sc.category, ', ') AS categories
                FROM stock s
                LEFT JOIN stock_category sc ON s.stock_id = sc.stock_id
                WHERE 1=1
            """
            params = []
            
            if search_term:
                query += " AND s.name ILIKE %s"
                params.append(f"%{search_term}%")
            
            query += """
                GROUP BY s.stock_id, s.name, s.quantity, s.min_quantity, s.buying_price, s.selling_price, s.image
                ORDER BY s.stock_id
            """
            
            df = pd.read_sql(query, conn, params=params if params else None)
            
            if category_filter:
                df = df[df['categories'].str.contains(category_filter, case=False, na=False)]
            
            if not df.empty:
                # Display products with images
                for idx, row in df.iterrows():
                    col1, col2 = st.columns([1, 4])
                    with col1:
                        if row['image']:
                            try:
                                image_bytes = base64.b64decode(row['image'])
                                st.image(image_bytes, caption=row['name'], width=150)
                            except:
                                st.info("Image not available")
                        else:
                            st.info("No image")
                    with col2:
                        st.write(f"**{row['name']}**")
                        st.write(f"Quantity: {row['quantity']} | Min: {row['min_quantity']}")
                        st.write(f"Buying: {float(row['buying_price']):,.2f} TL | Selling: {float(row['selling_price']):,.2f} TL")
                        if pd.notna(row['categories']):
                            st.write(f"Categories: {row['categories']}")
                        st.divider()
                
                # Also show as dataframe
                st.subheader("Data Table View")
                display_df = df.drop('image', axis=1)  # Remove image column from dataframe
                st.dataframe(display_df, use_container_width=True)
                
                # Export button
                excel_data = create_excel_export(display_df, "stock.xlsx")
                st.download_button("📊 Download as Excel", excel_data, "stock.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
            else:
                st.info("No stock items found.")
        except Exception as e:
            st.error(f"Error loading stock: {e}")
        finally:
            conn.close()
    
    with tab2:
        st.subheader("Add New Product")
        with st.form("add_product_form"):
            name = st.text_input("Product Name *")
            quantity = st.number_input("Quantity *", min_value=0, value=0)
            # NUMERIC(12,2) max value: 9,999,999,999.99
            buying_price = st.number_input("Buying Price *", min_value=0.0, max_value=9999999999.99, format="%.2f", 
                                          help="Maximum: 9,999,999,999.99")
            selling_price = st.number_input("Selling Price *", min_value=0.0, max_value=9999999999.99, format="%.2f",
                                          help="Maximum: 9,999,999,999.99")
            min_quantity = st.number_input("Minimum Quantity *", min_value=0, value=10)
            categories = st.text_input("Categories (comma-separated)", help="e.g., Electronics, Computers")
            
            # Image upload
            uploaded_image = st.file_uploader("Product Image", type=['png', 'jpg', 'jpeg'], help="Upload product image (optional)")
            image_data = None
            if uploaded_image is not None:
                # Convert image to base64
                image_bytes = uploaded_image.read()
                image_data = base64.b64encode(image_bytes).decode('utf-8')
                # Show preview
                st.image(uploaded_image, caption="Image Preview", width=200)
            
            submitted = st.form_submit_button("Add Product")
            
            if submitted:
                if name and buying_price and selling_price:
                    # Validate price limits
                    if buying_price > 9999999999.99 or selling_price > 9999999999.99:
                        st.error("Price values cannot exceed 9,999,999,999.99")
                    else:
                        conn = get_connection()
                        try:
                            cur = conn.cursor()
                            cur.execute("""
                                INSERT INTO stock (name, quantity, buying_price, selling_price, min_quantity, image)
                                VALUES (%s, %s, %s, %s, %s, %s)
                                RETURNING stock_id
                            """, (name, quantity, buying_price, selling_price, min_quantity, image_data))
                            stock_id = cur.fetchone()[0]
                            
                            # Add categories
                            if categories:
                                for cat in [c.strip() for c in categories.split(',')]:
                                    cur.execute("""
                                        INSERT INTO stock_category (stock_id, category)
                                        VALUES (%s, %s)
                                        ON CONFLICT DO NOTHING
                                    """, (stock_id, cat))
                            
                            conn.commit()
                            st.success(f"Product '{name}' added successfully!")
                            cur.close()
                        except Exception as e:
                            st.error(f"Error adding product: {e}")
                        finally:
                            conn.close()
                else:
                    st.error("Please fill in all required fields (*)")
    
    with tab3:
        st.subheader("Edit Product")
        conn = get_connection()
        try:
            df = pd.read_sql("SELECT stock_id, name FROM stock ORDER BY name", conn)
            if not df.empty:
                selected = st.selectbox("Select product to edit", df['name'].tolist())
                stock_id = int(df[df['name'] == selected]['stock_id'].iloc[0])
                
                # Get current data
                cur = conn.cursor()
                cur.execute("SELECT * FROM stock WHERE stock_id = %s", (stock_id,))
                product = cur.fetchone()
                cur.execute("SELECT category FROM stock_category WHERE stock_id = %s", (stock_id,))
                cats = [row[0] for row in cur.fetchall()]
                
                with st.form("edit_product_form"):
                    name = st.text_input("Product Name", value=product[1])
                    quantity = st.number_input("Quantity", min_value=0, value=product[2])
                    buying_price = st.number_input("Buying Price", min_value=0.0, max_value=9999999999.99, 
                                                  value=float(product[3]), format="%.2f",
                                                  help="Maximum: 9,999,999,999.99")
                    selling_price = st.number_input("Selling Price", min_value=0.0, max_value=9999999999.99,
                                                   value=float(product[4]), format="%.2f",
                                                   help="Maximum: 9,999,999,999.99")
                    min_quantity = st.number_input("Minimum Quantity", min_value=0, value=product[5])
                    categories = st.text_input("Categories", value=", ".join(cats))
                    
                    # Image upload/edit
                    current_image = product[6] if len(product) > 6 and product[6] else None
                    if current_image:
                        try:
                            image_bytes = base64.b64decode(current_image)
                            st.image(image_bytes, caption="Current Image", width=200)
                        except:
                            st.info("Current image not available")
                    
                    uploaded_image = st.file_uploader("Update Product Image", type=['png', 'jpg', 'jpeg'], 
                                                     help="Upload new image to replace current one (optional)", key="edit_image")
                    image_data = current_image  # Keep current image by default
                    if uploaded_image is not None:
                        image_bytes = uploaded_image.read()
                        image_data = base64.b64encode(image_bytes).decode('utf-8')
                        st.image(uploaded_image, caption="New Image Preview", width=200)
                    
                    submitted = st.form_submit_button("Update Product")
                    
                    if submitted:
                        # Validate price limits
                        if buying_price > 9999999999.99 or selling_price > 9999999999.99:
                            st.error("Price values cannot exceed 9,999,999,999.99")
                        else:
                            cur.execute("""
                                UPDATE stock 
                                SET name = %s, quantity = %s, buying_price = %s, 
                                    selling_price = %s, min_quantity = %s, image = %s
                                WHERE stock_id = %s
                            """, (name, quantity, buying_price, selling_price, min_quantity, image_data, stock_id))
                        
                        # Update categories
                        cur.execute("DELETE FROM stock_category WHERE stock_id = %s", (stock_id,))
                        if categories:
                            for cat in [c.strip() for c in categories.split(',')]:
                                cur.execute("""
                                    INSERT INTO stock_category (stock_id, category)
                                    VALUES (%s, %s)
                                """, (stock_id, cat))
                        
                        conn.commit()
                        st.success(f"Product '{name}' updated successfully!")
                        cur.close()
                        st.rerun()
            else:
                st.info("No products found.")
        except Exception as e:
            st.error(f"Error: {e}")
        finally:
            conn.close()
    
    with tab4:
        st.subheader("Delete Product")
        conn = get_connection()
        try:
            df = pd.read_sql("SELECT stock_id, name FROM stock ORDER BY name", conn)
            if not df.empty:
                selected = st.selectbox("Select product to delete", df['name'].tolist(), key="delete_stock")
                stock_id = int(df[df['name'] == selected]['stock_id'].iloc[0])
                
                if st.button("🗑️ Delete Product", type="primary"):
                    cur = conn.cursor()
                    cur.execute("DELETE FROM stock WHERE stock_id = %s", (stock_id,))
                    conn.commit()
                    st.success(f"Product '{selected}' deleted successfully!")
                    cur.close()
                    st.rerun()
            else:
                st.info("No products found.")
        except Exception as e:
            st.error(f"Error: {e}")
        finally:
            conn.close()

# ==================== CUSTOMER MANAGEMENT PAGE ====================
elif page == "👤 Customer Management":
    st.title("👤 Customer Management")
    
    # Handle navigation from add sale
    navigate_tab = None
    if 'navigate_tab' in st.session_state:
        navigate_tab = st.session_state.pop('navigate_tab')
    
    tab1, tab2, tab3, tab4 = st.tabs(["View Customers", "Add Customer", "Edit Customer", "Delete Customer"])
    
    # Show message if redirected from add sale
    if navigate_tab == "Add Customer":
        st.info("💡 Add the customer below, then return to Transaction Management to complete the sale")
    
    with tab1:
        st.subheader("Customers")
        conn = get_connection()
        try:
            search_term = st.text_input("🔍 Search customers", key="customer_search")
            
            query = """
                SELECT 
                    c.customer_id,
                    c.name,
                    c.company_name,
                    c.email,
                    c.phone_no,
                    c.pending_amount,
                    c.registration_date,
                    STRING_AGG(DISTINCT ca.address_type || ': ' || ca.address, ' | ') AS addresses
                FROM customer c
                LEFT JOIN customer_address ca ON c.customer_id = ca.customer_id
                WHERE 1=1
            """
            params = []
            
            if search_term:
                query += " AND (c.name ILIKE %s OR c.company_name ILIKE %s OR c.email ILIKE %s)"
                params.extend([f"%{search_term}%", f"%{search_term}%", f"%{search_term}%"])
            
            query += " GROUP BY c.customer_id, c.name, c.company_name, c.email, c.phone_no, c.pending_amount, c.registration_date ORDER BY c.customer_id"
            
            df = pd.read_sql(query, conn, params=params if params else None)
            
            if not df.empty:
                # Display customers with addresses
                for idx, row in df.iterrows():
                    with st.expander(f"**{row['name']}** - {row['company_name'] or 'N/A'}", expanded=False):
                        col1, col2 = st.columns(2)
                        with col1:
                            st.write(f"**Email:** {row['email'] or 'N/A'}")
                            st.write(f"**Phone:** {row['phone_no'] or 'N/A'}")
                            st.write(f"**Pending Amount:** {float(row['pending_amount']):,.2f} TL")
                        with col2:
                            st.write(f"**Registration Date:** {row['registration_date']}")
                            if pd.notna(row['addresses']) and row['addresses']:
                                st.write(f"**Addresses:** {row['addresses']}")
                            else:
                                st.write("**Addresses:** No address on record")
                
                st.dataframe(df, use_container_width=True)
                excel_data = create_excel_export(df, "customers.xlsx")
                st.download_button("📊 Download as Excel", excel_data, "customers.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
            else:
                st.info("No customers found.")
        except Exception as e:
            st.error(f"Error loading customers: {e}")
        finally:
            conn.close()
    
    with tab2:
        st.subheader("Add New Customer")
        
        # Pre-fill phone number if redirected from add sale
        prefill_phone = ""
        if 'add_customer_phone' in st.session_state:
            prefill_phone = normalize_phone(st.session_state.pop('add_customer_phone'))
            st.info(f"📞 Phone number pre-filled: **{prefill_phone}**")
        
        with st.form("add_customer_form"):
            name = st.text_input("Name *")
            company_name = st.text_input("Company Name")
            email = st.text_input("Email")
            phone_no_input = st.text_input("Phone Number (without +90)", value=prefill_phone, 
                                          placeholder="e.g., 0535-123-4567",
                                          help="Enter phone number without +90 prefix")
            address_type = st.selectbox("Address Type", ["BILLING", "HOME", "WORK"])
            address = st.text_area("Address")
            pending_amount = st.number_input("Pending Amount", min_value=0.0, value=0.0, format="%.2f")
            
            submitted = st.form_submit_button("Add Customer")
            
            if submitted:
                if name:
                    conn = get_connection()
                    try:
                        # Normalize phone number before saving
                        phone_no_normalized = normalize_phone(phone_no_input) if phone_no_input else None
                        
                        cur = conn.cursor()
                        cur.execute("""
                            INSERT INTO customer (name, company_name, email, phone_no, pending_amount)
                            VALUES (%s, %s, %s, %s, %s)
                            RETURNING customer_id
                        """, (name, company_name or None, email or None, phone_no_normalized, pending_amount))
                        customer_id = cur.fetchone()[0]
                        
                        if address:
                            cur.execute("""
                                INSERT INTO customer_address (customer_id, address_type, address)
                                VALUES (%s, %s, %s)
                            """, (customer_id, address_type, address))
                        
                        conn.commit()
                        st.success(f"Customer '{name}' added successfully!")
                        cur.close()
                        
                        # If redirected from add sale, offer to go back
                        if prefill_phone:
                            if st.button("💰 Go to Add Sale", key="go_to_sale_after_add"):
                                st.session_state['navigate_to'] = "💰 Transaction Management"
                                st.session_state['phone_search_sale'] = phone_no_normalized
                                st.rerun()
                    except Exception as e:
                        st.error(f"Error adding customer: {e}")
                    finally:
                        conn.close()
                else:
                    st.error("Name is required")
    
    with tab3:
        st.subheader("Edit Customer")
        conn = get_connection()
        try:
            df = pd.read_sql("SELECT customer_id, name FROM customer ORDER BY name", conn)
            if not df.empty:
                selected = st.selectbox("Select customer to edit", df['name'].tolist(), key="edit_customer")
                customer_id = int(df[df['name'] == selected]['customer_id'].iloc[0])
                
                cur = conn.cursor()
                cur.execute("SELECT * FROM customer WHERE customer_id = %s", (customer_id,))
                customer = cur.fetchone()
                
                with st.form("edit_customer_form"):
                    name = st.text_input("Name", value=customer[1])
                    company_name = st.text_input("Company Name", value=customer[2] or "")
                    email = st.text_input("Email", value=customer[3] or "")
                    phone_no = st.text_input("Phone Number", value=customer[4] or "")
                    pending_amount = st.number_input("Pending Amount", min_value=0.0, value=float(customer[5]), format="%.2f")
                    
                    submitted = st.form_submit_button("Update Customer")
                    
                    if submitted:
                        cur.execute("""
                            UPDATE customer 
                            SET name = %s, company_name = %s, email = %s, 
                                phone_no = %s, pending_amount = %s
                            WHERE customer_id = %s
                        """, (name, company_name or None, email or None, phone_no or None, pending_amount, customer_id))
                        conn.commit()
                        st.success(f"Customer '{name}' updated successfully!")
                        cur.close()
                        st.rerun()
            else:
                st.info("No customers found.")
        except Exception as e:
            st.error(f"Error: {e}")
        finally:
            conn.close()
    
    with tab4:
        st.subheader("Delete Customer")
        conn = get_connection()
        try:
            df = pd.read_sql("SELECT customer_id, name FROM customer ORDER BY name", conn)
            if not df.empty:
                selected = st.selectbox("Select customer to delete", df['name'].tolist(), key="delete_customer")
                customer_id = int(df[df['name'] == selected]['customer_id'].iloc[0])
                
                if st.button("🗑️ Delete Customer", type="primary"):
                    cur = conn.cursor()
                    cur.execute("DELETE FROM customer WHERE customer_id = %s", (customer_id,))
                    conn.commit()
                    st.success(f"Customer '{selected}' deleted successfully!")
                    cur.close()
                    st.rerun()
            else:
                st.info("No customers found.")
        except Exception as e:
            st.error(f"Error: {e}")
        finally:
            conn.close()

# ==================== SUPPLIER MANAGEMENT PAGE ====================
elif page == "🏭 Supplier Management":
    st.title("🏭 Supplier Management")
    
    tab1, tab2, tab3, tab4 = st.tabs(["View Suppliers", "Add Supplier", "Edit Supplier", "Delete Supplier"])
    
    with tab1:
        st.subheader("Suppliers")
        conn = get_connection()
        try:
            search_term = st.text_input("🔍 Search suppliers", key="supplier_search")
            
            query = """
                SELECT 
                    s.supplier_id,
                    s.name,
                    s.company_name,
                    s.email,
                    s.contact_no,
                    STRING_AGG(DISTINCT sa.address_type || ': ' || sa.address, ' | ') AS addresses
                FROM supplier s
                LEFT JOIN supplier_address sa ON s.supplier_id = sa.supplier_id
                WHERE 1=1
            """
            params = []
            
            if search_term:
                query += " AND (s.name ILIKE %s OR s.company_name ILIKE %s OR s.email ILIKE %s)"
                params.extend([f"%{search_term}%", f"%{search_term}%", f"%{search_term}%"])
            
            query += " GROUP BY s.supplier_id, s.name, s.company_name, s.email, s.contact_no ORDER BY s.supplier_id"
            
            df = pd.read_sql(query, conn, params=params if params else None)
            
            if not df.empty:
                # Display suppliers with addresses
                for idx, row in df.iterrows():
                    with st.expander(f"**{row['name']}** - {row['company_name'] or 'N/A'}", expanded=False):
                        col1, col2 = st.columns(2)
                        with col1:
                            st.write(f"**Email:** {row['email'] or 'N/A'}")
                            st.write(f"**Contact:** {row['contact_no'] or 'N/A'}")
                        with col2:
                            if pd.notna(row['addresses']) and row['addresses']:
                                st.write(f"**Addresses:** {row['addresses']}")
                            else:
                                st.write("**Addresses:** No address on record")
                
                st.dataframe(df, use_container_width=True)
                excel_data = create_excel_export(df, "suppliers.xlsx")
                st.download_button("📊 Download as Excel", excel_data, "suppliers.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
            else:
                st.info("No suppliers found.")
        except Exception as e:
            st.error(f"Error loading suppliers: {e}")
        finally:
            conn.close()
    
    with tab2:
        st.subheader("Add New Supplier")
        with st.form("add_supplier_form"):
            name = st.text_input("Name *")
            company_name = st.text_input("Company Name")
            email = st.text_input("Email")
            contact_no = st.text_input("Contact Number")
            address_type = st.selectbox("Address Type", ["MAIN", "WAREHOUSE", "OFFICE"])
            address = st.text_area("Address")
            
            submitted = st.form_submit_button("Add Supplier")
            
            if submitted:
                if name:
                    conn = get_connection()
                    try:
                        cur = conn.cursor()
                        cur.execute("""
                            INSERT INTO supplier (name, company_name, email, contact_no)
                            VALUES (%s, %s, %s, %s)
                            RETURNING supplier_id
                        """, (name, company_name or None, email or None, contact_no or None))
                        supplier_id = cur.fetchone()[0]
                        
                        if address:
                            cur.execute("""
                                INSERT INTO supplier_address (supplier_id, address_type, address)
                                VALUES (%s, %s, %s)
                            """, (supplier_id, address_type, address))
                        
                        conn.commit()
                        st.success(f"Supplier '{name}' added successfully!")
                        cur.close()
                    except Exception as e:
                        st.error(f"Error adding supplier: {e}")
                    finally:
                        conn.close()
                else:
                    st.error("Name is required")
    
    with tab3:
        st.subheader("Edit Supplier")
        conn = get_connection()
        try:
            df = pd.read_sql("SELECT supplier_id, name FROM supplier ORDER BY name", conn)
            if not df.empty:
                selected = st.selectbox("Select supplier to edit", df['name'].tolist(), key="edit_supplier")
                supplier_id = int(df[df['name'] == selected]['supplier_id'].iloc[0])
                
                cur = conn.cursor()
                cur.execute("SELECT * FROM supplier WHERE supplier_id = %s", (supplier_id,))
                supplier = cur.fetchone()
                
                with st.form("edit_supplier_form"):
                    name = st.text_input("Name", value=supplier[1])
                    company_name = st.text_input("Company Name", value=supplier[2] or "")
                    email = st.text_input("Email", value=supplier[3] or "")
                    contact_no = st.text_input("Contact Number", value=supplier[4] or "")
                    
                    submitted = st.form_submit_button("Update Supplier")
                    
                    if submitted:
                        cur.execute("""
                            UPDATE supplier 
                            SET name = %s, company_name = %s, email = %s, contact_no = %s
                            WHERE supplier_id = %s
                        """, (name, company_name or None, email or None, contact_no or None, supplier_id))
                        conn.commit()
                        st.success(f"Supplier '{name}' updated successfully!")
                        cur.close()
                        st.rerun()
            else:
                st.info("No suppliers found.")
        except Exception as e:
            st.error(f"Error: {e}")
        finally:
            conn.close()
    
    with tab4:
        st.subheader("Delete Supplier")
        conn = get_connection()
        try:
            df = pd.read_sql("SELECT supplier_id, name FROM supplier ORDER BY name", conn)
            if not df.empty:
                selected = st.selectbox("Select supplier to delete", df['name'].tolist(), key="delete_supplier")
                supplier_id = int(df[df['name'] == selected]['supplier_id'].iloc[0])
                
                if st.button("🗑️ Delete Supplier", type="primary"):
                    cur = conn.cursor()
                    cur.execute("DELETE FROM supplier WHERE supplier_id = %s", (supplier_id,))
                    conn.commit()
                    st.success(f"Supplier '{selected}' deleted successfully!")
                    cur.close()
                    st.rerun()
            else:
                st.info("No suppliers found.")
        except Exception as e:
            st.error(f"Error: {e}")
        finally:
            conn.close()

# ==================== TRANSACTION MANAGEMENT PAGE ====================
elif page == "💰 Transaction Management":
    st.title("💰 Transaction Management")
    
    tab1, tab2, tab3 = st.tabs(["View Transactions", "Add Sale (OUT)", "Add Purchase (IN)"])
    
    with tab1:
        st.subheader("All Transactions")
        conn = get_connection()
        try:
            col1, col2, col3 = st.columns(3)
            with col1:
                trans_type = st.selectbox("Transaction Type", ["ALL", "IN", "OUT"], key="trans_type_filter")
            with col2:
                date_from = st.date_input("From Date", value=datetime.now() - timedelta(days=30))
            with col3:
                date_to = st.date_input("To Date", value=datetime.now())
            query = """
                SELECT 
                    t.transaction_id,
                    t.transaction_type,
                    s.name AS product_name,
                    COALESCE(c.name, sup.name) AS party_name,
                    t.quantity,
                    t.unit_price,
                    t.unit_cost,
                    (t.quantity * t.unit_price) AS total_amount,
                    t.transaction_date,
                    t.status
                FROM transaction t
                JOIN stock s ON t.stock_id = s.stock_id
                LEFT JOIN customer c ON t.customer_id = c.customer_id
                LEFT JOIN supplier sup ON t.supplier_id = sup.supplier_id
                WHERE t.transaction_date::date BETWEEN %s AND %s
            """
            params = [date_from, date_to]
            
            if trans_type != "ALL":
                query += " AND t.transaction_type = %s"
                params.append(trans_type)
            
            query += " ORDER BY t.transaction_date DESC"
            
            df = pd.read_sql(query, conn, params=params)
            
            if not df.empty:
                st.dataframe(df, use_container_width=True)
                excel_data = create_excel_export(df, "transactions.xlsx")
                st.download_button("📊 Download as Excel", excel_data, "transactions.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
            else:
                st.info("No transactions found.")
        except Exception as e:
            st.error(f"Error loading transactions: {e}")
        finally:
            conn.close()
    
    with tab2:
        st.subheader("Add Sale Transaction (OUT)")
        
        # Show quick sale message if redirected from dashboard
        if 'quick_sale' in st.session_state:
            st.info("💡 Quick Sale: Enter customer phone number below to start")
            del st.session_state['quick_sale']
        
        # Handle redirect from customer add with phone number
        if 'add_customer_phone' in st.session_state:
            phone_prefill = st.session_state.pop('add_customer_phone')
        else:
            phone_prefill = ""
        
        conn = get_connection()
        try:
            # Phone number search - use container to prevent Enter key navigation
            # Initialize session state for phone search
            if 'phone_search_value' not in st.session_state:
                st.session_state['phone_search_value'] = phone_prefill
            
            col_search1, col_search2 = st.columns([4, 1])
            
            with col_search1:
                phone_search = st.text_input("🔍 Enter Customer Phone Number *", 
                                           placeholder="e.g., 0535-123-4567",
                                           value=st.session_state.get('phone_search_value', phone_prefill),
                                           key="phone_search_sale",
                                           help="Enter customer phone number (without +90 prefix). Example: 0535-123-4567",
                                           label_visibility="visible",
                                           on_change=None)
            
            with col_search2:
                search_clicked = st.button("🔍 Search", key="search_phone_btn", use_container_width=True, type="primary")
            
            # Update session state when search button is clicked
            if search_clicked:
                st.session_state['phone_search_value'] = phone_search
            
            # Use session state value for search
            phone_search_value = st.session_state.get('phone_search_value', phone_search) if phone_search else phone_prefill
            
            # Normalize phone number (remove +90 prefix)
            normalized_phone = normalize_phone(phone_search_value) if phone_search_value else ""
            
            selected_customer_id = None
            customer_info = None
            matching_phones = []
            
            # Show matching phone numbers as user types (real-time search)
            # Search when button clicked or when phone number is entered
            if normalized_phone and len(normalized_phone) > 0:
                cur = conn.cursor()
                # Search for matching phone numbers (partial match) - search both with and without +90
                search_pattern = f"%{normalized_phone}%"
                cur.execute("""
                    SELECT phone_no, name, company_name
                    FROM customer
                    WHERE phone_no ILIKE %s OR phone_no ILIKE %s OR 
                          REPLACE(REPLACE(REPLACE(phone_no, '+90', ''), '0090', ''), '90', '') ILIKE %s
                    ORDER BY 
                        CASE WHEN phone_no = %s THEN 1 
                             WHEN phone_no = %s THEN 2
                             WHEN REPLACE(REPLACE(REPLACE(phone_no, '+90', ''), '0090', ''), '90', '') = %s THEN 3
                             ELSE 4 END,
                        phone_no
                    LIMIT 10
                """, (search_pattern, f"+90{normalized_phone}%", f"%{normalized_phone}%", 
                      normalized_phone, f"+90{normalized_phone}", normalized_phone))
                matching_phones = cur.fetchall()
                
                # Check for exact match (try both with and without +90)
                cur.execute("""
                    SELECT customer_id, name, company_name, email, phone_no, pending_amount
                    FROM customer
                    WHERE phone_no = %s OR phone_no = %s OR 
                          REPLACE(REPLACE(REPLACE(phone_no, '+90', ''), '0090', ''), '90', '') = %s
                    LIMIT 1
                """, (normalized_phone, f"+90{normalized_phone}", normalized_phone))
                customer_result = cur.fetchone()
                cur.close()
                
                if customer_result:
                    selected_customer_id = customer_result[0]
                    # Normalize phone display (remove +90)
                    display_phone = normalize_phone(customer_result[4])
                    customer_info = {
                        'customer_id': customer_result[0],
                        'name': customer_result[1],
                        'company_name': customer_result[2],
                        'email': customer_result[3],
                        'phone_no': display_phone,  # Store normalized phone
                        'pending_amount': customer_result[5]
                    }
                    st.success(f"✅ Customer found: **{customer_info['name']}** ({customer_info['company_name'] or 'N/A'})")
                    st.info(f"📧 Email: {customer_info['email'] or 'N/A'} | 📞 Phone: {customer_info['phone_no']} | 💰 Pending: {float(customer_info['pending_amount']):,.2f} TL")
                else:
                    # Show matching phone numbers (real-time suggestions)
                    if matching_phones:
                        st.write("**📋 Matching Phone Numbers (click to select):**")
                        for match in matching_phones:
                            phone, name, company = match
                            # Normalize phone for display
                            display_phone = normalize_phone(phone)
                            # Highlight exact matches
                            if normalize_phone(phone) == normalized_phone:
                                st.markdown(f"**📞 {display_phone} - {name} ({company or 'N/A'})** ⭐")
                            else:
                                if st.button(f"📞 {display_phone} - {name} ({company or 'N/A'})", key=f"select_phone_{phone}", use_container_width=True):
                                    st.session_state['phone_search_sale'] = display_phone
                                    st.rerun()
                    
                    # Show warning and add button if no exact match
                    st.warning(f"⚠️ No exact match found for phone number: **{normalized_phone}**")
                    col1, col2 = st.columns(2)
                    with col1:
                        if st.button("➕ Add New Customer", key="add_new_customer_btn", use_container_width=True, type="primary"):
                            # Redirect to Customer Management with phone number pre-filled (normalized)
                            st.session_state['navigate_to'] = "👤 Customer Management"
                            st.session_state['add_customer_phone'] = normalized_phone
                            st.session_state['navigate_tab'] = "Add Customer"
                            st.rerun()
                    with col2:
                        if st.button("🔄 Clear", key="clear_phone_btn", use_container_width=True):
                            st.session_state['phone_search_sale'] = ""
                            st.session_state['phone_search_value'] = ""
                            st.rerun()
            
            # Get stock
            stock_df = pd.read_sql("SELECT stock_id, name, quantity, selling_price FROM stock ORDER BY name", conn)
            
            if selected_customer_id and not stock_df.empty:
                with st.form("add_sale_form"):
                    # Display customer info (read-only)
                    st.write(f"**Customer:** {customer_info['name']} ({customer_info['company_name'] or 'N/A'})")
                    
                    stock_id = st.selectbox("Product *", stock_df['name'].tolist())
                    quantity = st.number_input("Quantity *", min_value=1, value=1)
                    
                    selected_stock = stock_df[stock_df['name'] == stock_id].iloc[0]
                    available_qty = selected_stock['quantity']
                    default_price = selected_stock['selling_price']
                    
                    if available_qty < quantity:
                        st.warning(f"⚠️ Only {available_qty} units available!")
                    
                    unit_price = st.number_input("Unit Price *", min_value=0.0, max_value=9999999999.99,
                                                 value=float(default_price), format="%.2f",
                                                 help="Maximum: 9,999,999,999.99")
                    transaction_date = st.date_input("Transaction Date", value=datetime.now().date())
                    status = st.selectbox("Status", ["COMPLETED", "PENDING", "CANCELLED"])
                    
                    submitted = st.form_submit_button("Add Sale")
                    
                    if submitted:
                        if unit_price > 9999999999.99:
                            st.error("Unit price cannot exceed 9,999,999,999.99")
                        elif available_qty >= quantity:
                            cur = conn.cursor()
                            customer_id_val = selected_customer_id
                            stock_id_val = int(stock_df[stock_df['name'] == stock_id]['stock_id'].iloc[0])
                            
                            # Get buying price for unit_cost
                            cur.execute("SELECT buying_price FROM stock WHERE stock_id = %s", (stock_id_val,))
                            buying_price = cur.fetchone()[0]
                            
                            cur.execute("""
                                INSERT INTO transaction 
                                (transaction_type, stock_id, customer_id, quantity, unit_price, unit_cost, transaction_date, status)
                                VALUES ('OUT', %s, %s, %s, %s, %s, %s, %s)
                            """, (stock_id_val, customer_id_val, quantity, unit_price, buying_price, transaction_date, status))
                            
                            # Update stock quantity
                            update_stock_quantity(stock_id_val, -quantity)
                            
                            # Update customer pending amount if status is PENDING
                            if status == "PENDING":
                                total = quantity * unit_price
                                cur.execute("""
                                    UPDATE customer 
                                    SET pending_amount = pending_amount + %s
                                    WHERE customer_id = %s
                                """, (total, customer_id_val))
                            
                            conn.commit()
                            st.success("Sale transaction added successfully!")
                            cur.close()
                        else:
                            st.error("Insufficient stock!")
            else:
                st.error("Please add customers and products first.")
        except Exception as e:
            st.error(f"Error: {e}")
        finally:
            conn.close()
    
    with tab3:
        st.subheader("Add Purchase Transaction (IN)")
        conn = get_connection()
        try:
            suppliers_df = pd.read_sql("SELECT supplier_id, name FROM supplier ORDER BY name", conn)
            stock_df = pd.read_sql("SELECT stock_id, name, buying_price FROM stock ORDER BY name", conn)
            
            if not suppliers_df.empty and not stock_df.empty:
                with st.form("add_purchase_form"):
                    supplier_id = st.selectbox("Supplier *", suppliers_df['name'].tolist())
                    stock_id = st.selectbox("Product *", stock_df['name'].tolist())
                    quantity = st.number_input("Quantity *", min_value=1, value=1)
                    
                    selected_stock = stock_df[stock_df['name'] == stock_id].iloc[0]
                    default_price = selected_stock['buying_price']
                    
                    unit_price = st.number_input("Unit Price *", min_value=0.0, max_value=9999999999.99,
                                                 value=float(default_price), format="%.2f",
                                                 help="Maximum: 9,999,999,999.99")
                    unit_cost = st.number_input("Unit Cost *", min_value=0.0, max_value=9999999999.99,
                                               value=float(default_price), format="%.2f",
                                               help="Maximum: 9,999,999,999.99")
                    transaction_date = st.date_input("Transaction Date", value=datetime.now().date())
                    status = st.selectbox("Status", ["COMPLETED", "PENDING", "CANCELLED"])
                    
                    submitted = st.form_submit_button("Add Purchase")
                    
                    if submitted:
                        if unit_price > 9999999999.99 or unit_cost > 9999999999.99:
                            st.error("Price values cannot exceed 9,999,999,999.99")
                        else:
                            cur = conn.cursor()
                            supplier_id_val = int(suppliers_df[suppliers_df['name'] == supplier_id]['supplier_id'].iloc[0])
                            stock_id_val = int(stock_df[stock_df['name'] == stock_id]['stock_id'].iloc[0])
                            
                            cur.execute("""
                                INSERT INTO transaction 
                                (transaction_type, stock_id, supplier_id, quantity, unit_price, unit_cost, transaction_date, status)
                                VALUES ('IN', %s, %s, %s, %s, %s, %s, %s)
                            """, (stock_id_val, supplier_id_val, quantity, unit_price, unit_cost, transaction_date, status))
                            
                            # Update stock quantity
                            if status == "COMPLETED":
                                update_stock_quantity(stock_id_val, quantity)
                            
                            conn.commit()
                            st.success("Purchase transaction added successfully!")
                            cur.close()
            else:
                st.error("Please add suppliers and products first.")
        except Exception as e:
            st.error(f"Error: {e}")
        finally:
            conn.close()

# ==================== REPORTS PAGE ====================
elif page == "📊 Reports":
    st.title("📊 Reports")
    
    report_type = st.selectbox("Select Report Type", [
        "Sales Report",
        "Customer Report",
        "Supplier Report",
        "Inventory Report",
        "Profit & Loss Report"
    ])
    
    col1, col2 = st.columns(2)
    with col1:
        date_from = st.date_input("From Date", value=datetime.now() - timedelta(days=30))
    with col2:
        date_to = st.date_input("To Date", value=datetime.now())
    
    conn = get_connection()
    try:
        if report_type == "Sales Report":
            st.subheader("Sales Report")
            df = pd.read_sql("""
                SELECT 
                    t.transaction_id,
                    t.transaction_date,
                    s.name AS product,
                    c.name AS customer,
                    t.quantity,
                    t.unit_price,
                    (t.quantity * t.unit_price) AS total,
                    t.status
                FROM transaction t
                JOIN stock s ON t.stock_id = s.stock_id
                JOIN customer c ON t.customer_id = c.customer_id
                WHERE t.transaction_type = 'OUT'
                  AND t.transaction_date::date BETWEEN %s AND %s
                ORDER BY t.transaction_date DESC
            """, conn, params=[date_from, date_to])
            
            if not df.empty:
                st.dataframe(df, use_container_width=True)
                total_sales = df['total'].sum()
                st.metric("Total Sales", f"{total_sales:,.2f} TL")
                col1, col2 = st.columns(2)
                with col1:
                    pdf_data = create_pdf_report(df, "Sales Report", "sales_report.pdf")
                    st.download_button("📄 Download as PDF", pdf_data, "sales_report.pdf", "application/pdf")
                with col2:
                    excel_data = create_excel_export(df, "sales_report.xlsx")
                    st.download_button("📊 Download as Excel", excel_data, "sales_report.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
            else:
                st.info("No sales data found for selected period.")
        
        elif report_type == "Customer Report":
            st.subheader("Customer Report")
            df = pd.read_sql("""
                SELECT 
                    c.name,
                    c.company_name,
                    COUNT(t.transaction_id) AS transaction_count,
                    SUM(t.quantity * t.unit_price) AS total_spent,
                    c.pending_amount
                FROM customer c
                LEFT JOIN transaction t ON c.customer_id = t.customer_id 
                    AND t.transaction_type = 'OUT'
                    AND t.transaction_date::date BETWEEN %s AND %s
                GROUP BY c.customer_id, c.name, c.company_name, c.pending_amount
                ORDER BY total_spent DESC NULLS LAST
            """, conn, params=[date_from, date_to])
            
            if not df.empty:
                st.dataframe(df, use_container_width=True)
                col1, col2 = st.columns(2)
                with col1:
                    pdf_data = create_pdf_report(df, "Customer Report", "customer_report.pdf")
                    st.download_button("📄 Download as PDF", pdf_data, "customer_report.pdf", "application/pdf")
                with col2:
                    excel_data = create_excel_export(df, "customer_report.xlsx")
                    st.download_button("📊 Download as Excel", excel_data, "customer_report.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
            else:
                st.info("No customer data found.")
        
        elif report_type == "Supplier Report":
            st.subheader("Supplier Report")
            df = pd.read_sql("""
                SELECT 
                    s.name,
                    s.company_name,
                    COUNT(t.transaction_id) AS transaction_count,
                    SUM(t.quantity * t.unit_price) AS total_purchased
                FROM supplier s
                LEFT JOIN transaction t ON s.supplier_id = t.supplier_id 
                    AND t.transaction_type = 'IN'
                    AND t.transaction_date::date BETWEEN %s AND %s
                GROUP BY s.supplier_id, s.name, s.company_name
                ORDER BY total_purchased DESC NULLS LAST
            """, conn, params=[date_from, date_to])
            
            if not df.empty:
                st.dataframe(df, use_container_width=True)
                col1, col2 = st.columns(2)
                with col1:
                    pdf_data = create_pdf_report(df, "Supplier Report", "supplier_report.pdf")
                    st.download_button("📄 Download as PDF", pdf_data, "supplier_report.pdf", "application/pdf")
                with col2:
                    excel_data = create_excel_export(df, "supplier_report.xlsx")
                    st.download_button("📊 Download as Excel", excel_data, "supplier_report.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
            else:
                st.info("No supplier data found.")
        
        elif report_type == "Inventory Report":
            st.subheader("Inventory Report")
            df = pd.read_sql("""
                SELECT 
                    s.name,
                    s.quantity,
                    s.min_quantity,
                    s.buying_price,
                    s.selling_price,
                    (s.quantity * s.buying_price) AS inventory_value,
                    CASE 
                        WHEN s.quantity < s.min_quantity THEN 'LOW'
                        WHEN s.quantity < s.min_quantity * 1.5 THEN 'MEDIUM'
                        ELSE 'OK'
                    END AS status
                FROM stock s
                ORDER BY inventory_value DESC
            """, conn)
            
            if not df.empty:
                st.dataframe(df, use_container_width=True)
                total_value = df['inventory_value'].sum()
                st.metric("Total Inventory Value", f"{total_value:,.2f} TL")
                col1, col2 = st.columns(2)
                with col1:
                    pdf_data = create_pdf_report(df, "Inventory Report", "inventory_report.pdf")
                    st.download_button("📄 Download as PDF", pdf_data, "inventory_report.pdf", "application/pdf")
                with col2:
                    excel_data = create_excel_export(df, "inventory_report.xlsx")
                    st.download_button("📊 Download as Excel", excel_data, "inventory_report.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
            else:
                st.info("No inventory data found.")
        
        elif report_type == "Profit & Loss Report":
            st.subheader("Profit & Loss Report")
            df = pd.read_sql("""
                SELECT 
                    TO_CHAR(DATE_TRUNC('month', transaction_date), 'YYYY-MM') AS month,
                    SUM(CASE WHEN transaction_type = 'OUT' THEN quantity * unit_price ELSE 0 END) AS revenue,
                    SUM(CASE WHEN transaction_type = 'OUT' THEN quantity * unit_cost ELSE 0 END) AS cost,
                    SUM(CASE WHEN transaction_type = 'OUT' THEN (quantity * unit_price) - (quantity * unit_cost) ELSE 0 END) AS profit
                FROM transaction
                WHERE transaction_date::date BETWEEN %s AND %s
                GROUP BY DATE_TRUNC('month', transaction_date)
                ORDER BY month DESC
            """, conn, params=[date_from, date_to])
            
            if not df.empty:
                st.dataframe(df, use_container_width=True)
                total_revenue = df['revenue'].sum()
                total_cost = df['cost'].sum()
                total_profit = df['profit'].sum()
                
                col1, col2, col3 = st.columns(3)
                with col1:
                    st.metric("Total Revenue", f"{total_revenue:,.2f} TL")
                with col2:
                    st.metric("Total Cost", f"{total_cost:,.2f} TL")
                with col3:
                    st.metric("Total Profit", f"{total_profit:,.2f} TL")
                
                col1, col2 = st.columns(2)
                with col1:
                    pdf_data = create_pdf_report(df, "Profit & Loss Report", "profit_loss_report.pdf")
                    st.download_button("📄 Download as PDF", pdf_data, "profit_loss_report.pdf", "application/pdf")
                with col2:
                    excel_data = create_excel_export(df, "profit_loss_report.xlsx")
                    st.download_button("📊 Download as Excel", excel_data, "profit_loss_report.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
            else:
                st.info("No profit/loss data found for selected period.")
    
    except Exception as e:
        st.error(f"Error generating report: {e}")
    finally:
        conn.close()

# ==================== SEARCH & FILTER PAGE ====================
elif page == "🔍 Search & Filter":
    st.title("🔍 Search & Filter")
    
    search_type = st.selectbox("Search Type", [
        "Products",
        "Customers",
        "Suppliers",
        "Transactions"
    ])
    
    conn = get_connection()
    try:
        if search_type == "Products":
            st.subheader("Search Products")
            col1, col2 = st.columns(2)
            with col1:
                search_term = st.text_input("Search by name")
            with col2:
                category = st.text_input("Filter by category")
            
            min_price = st.number_input("Min Price", min_value=0.0, value=0.0, format="%.2f")
            max_price = st.number_input("Max Price", min_value=0.0, value=1000000.0, format="%.2f")
            
            query = """
                SELECT 
                    s.stock_id, 
                    s.name, 
                    s.quantity, 
                    s.buying_price,
                    s.selling_price,
                    STRING_AGG(sc.category, ', ') AS categories
                FROM stock s
                LEFT JOIN stock_category sc ON s.stock_id = sc.stock_id
                WHERE s.selling_price BETWEEN %s AND %s
            """
            params = [min_price, max_price]
            
            if search_term:
                query += " AND s.name ILIKE %s"
                params.append(f"%{search_term}%")
            
            query += """
                GROUP BY s.stock_id, s.name, s.quantity, s.buying_price, s.selling_price
                ORDER BY s.name
            """
            
            df = pd.read_sql(query, conn, params=params)
            
            if category:
                df = df[df['categories'].str.contains(category, case=False, na=False)]
            
            if not df.empty:
                st.dataframe(df, use_container_width=True)
            else:
                st.info("No products found.")
        
        elif search_type == "Customers":
            st.subheader("Search Customers")
            search_term = st.text_input("Search by name, company, or email")
            
            query = """
                SELECT 
                    customer_id, name, company_name, email, phone_no, pending_amount
                FROM customer
                WHERE 1=1
            """
            params = []
            
            if search_term:
                query += " AND (name ILIKE %s OR company_name ILIKE %s OR email ILIKE %s)"
                params.extend([f"%{search_term}%", f"%{search_term}%", f"%{search_term}%"])
            
            query += " ORDER BY name"
            
            df = pd.read_sql(query, conn, params=params if params else None)
            
            if not df.empty:
                st.dataframe(df, use_container_width=True)
            else:
                st.info("No customers found.")
        
        elif search_type == "Suppliers":
            st.subheader("Search Suppliers")
            search_term = st.text_input("Search by name, company, or email")
            
            query = """
                SELECT 
                    supplier_id, name, company_name, email, contact_no
                FROM supplier
                WHERE 1=1
            """
            params = []
            
            if search_term:
                query += " AND (name ILIKE %s OR company_name ILIKE %s OR email ILIKE %s)"
                params.extend([f"%{search_term}%", f"%{search_term}%", f"%{search_term}%"])
            
            query += " ORDER BY name"
            
            df = pd.read_sql(query, conn, params=params if params else None)
            
            if not df.empty:
                st.dataframe(df, use_container_width=True)
            else:
                st.info("No suppliers found.")
        
        elif search_type == "Transactions":
            st.subheader("Search Transactions")
            col1, col2 = st.columns(2)
            with col1:
                search_term = st.text_input("Search by product or party name")
            with col2:
                trans_type = st.selectbox("Transaction Type", ["ALL", "IN", "OUT"])
            
            date_from = st.date_input("From Date", value=datetime.now() - timedelta(days=90))
            date_to = st.date_input("To Date", value=datetime.now())
            
            query = """
                SELECT 
                    t.transaction_id,
                    t.transaction_type,
                    s.name AS product_name,
                    COALESCE(c.name, sup.name) AS party_name,
                    t.quantity,
                    t.unit_price,
                    t.transaction_date
                FROM transaction t
                JOIN stock s ON t.stock_id = s.stock_id
                LEFT JOIN customer c ON t.customer_id = c.customer_id
                LEFT JOIN supplier sup ON t.supplier_id = sup.supplier_id
                WHERE t.transaction_date::date BETWEEN %s AND %s
            """
            params = [date_from, date_to]
            
            if trans_type != "ALL":
                query += " AND t.transaction_type = %s"
                params.append(trans_type)
            
            if search_term:
                query += " AND (s.name ILIKE %s OR c.name ILIKE %s OR sup.name ILIKE %s)"
                params.extend([f"%{search_term}%", f"%{search_term}%", f"%{search_term}%"])
            
            query += " ORDER BY t.transaction_date DESC"
            
            df = pd.read_sql(query, conn, params=params)
            
            if not df.empty:
                st.dataframe(df, use_container_width=True)
            else:
                st.info("No transactions found.")
    
    except Exception as e:
        st.error(f"Error: {e}")
    finally:
        conn.close()

# ==================== PAYMENT MANAGEMENT PAGE ====================
elif page == "💳 Payment Management":
    st.title("💳 Payment Management")
    st.caption("Manage customer payments and track debt")
    
    tab1, tab2, tab3, tab4, tab5 = st.tabs([
        "View Payments", 
        "Add Payment", 
        "Customer Debt Payment", 
        "Pending Payments",
        "Update Payment Status"
    ])
    
    with tab1:
        st.subheader("All Payment Records")
        conn = get_connection()
        try:
            # Date range filter
            col1, col2 = st.columns(2)
            with col1:
                date_from = st.date_input("From Date", value=datetime.now() - timedelta(days=30))
            with col2:
                date_to = st.date_input("To Date", value=datetime.now())
            
            # Status filter
            status_filter = st.selectbox("Filter by Status", ["ALL", "PAID", "PENDING", "PARTIAL"])
            
            query = """
                SELECT 
                    p.payment_id,
                    p.payment_date,
                    p.status,
                    t.transaction_id,
                    t.transaction_type,
                    c.name AS customer_name,
                    s.name AS product_name,
                    t.quantity,
                    t.unit_price,
                    (t.quantity * t.unit_price) AS transaction_total,
                    COALESCE(SUM(pd.amount), 0) AS paid_amount,
                    (t.quantity * t.unit_price) - COALESCE(SUM(pd.amount), 0) AS remaining_amount,
                    STRING_AGG(DISTINCT pd.payment_method, ', ') AS payment_methods
                FROM payment p
                JOIN transaction t ON p.transaction_id = t.transaction_id
                LEFT JOIN customer c ON t.customer_id = c.customer_id
                JOIN stock s ON t.stock_id = s.stock_id
                LEFT JOIN payment_detail pd ON p.payment_id = pd.payment_id
                WHERE p.payment_date::date BETWEEN %s AND %s
            """
            params = [date_from, date_to]
            
            if status_filter != "ALL":
                query += " AND p.status = %s"
                params.append(status_filter)
            
            query += """
                GROUP BY p.payment_id, p.payment_date, p.status, t.transaction_id, 
                         t.transaction_type, c.name, s.name, t.quantity, t.unit_price
                ORDER BY p.payment_date DESC
            """
            
            df = pd.read_sql(query, conn, params=params)
            
            if not df.empty:
                # Format columns
                df['payment_date'] = pd.to_datetime(df['payment_date']).dt.strftime('%Y-%m-%d %H:%M')
                df['transaction_total'] = df['transaction_total'].apply(lambda x: f"{float(x):,.2f} TL")
                df['paid_amount'] = df['paid_amount'].apply(lambda x: f"{float(x):,.2f} TL")
                df['remaining_amount'] = df['remaining_amount'].apply(lambda x: f"{float(x):,.2f} TL")
                
                st.dataframe(df, use_container_width=True)
                
                # Summary metrics
                col1, col2, col3 = st.columns(3)
                with col1:
                    total_paid = df['paid_amount'].str.replace(' TL', '').str.replace(',', '').astype(float).sum()
                    st.metric("Total Paid", f"{total_paid:,.2f} TL")
                with col2:
                    total_remaining = df['remaining_amount'].str.replace(' TL', '').str.replace(',', '').astype(float).sum()
                    st.metric("Total Remaining", f"{total_remaining:,.2f} TL")
                with col3:
                    st.metric("Total Payments", len(df))
                
                # Export button
                excel_data = create_excel_export(df, "payments.xlsx")
                st.download_button("📊 Download as Excel", excel_data, "payments.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
            else:
                st.info("No payments found.")
        except Exception as e:
            st.error(f"Error loading payments: {e}")
        finally:
            conn.close()
    
    with tab2:
        st.subheader("Add New Payment")
        conn = get_connection()
        try:
            # Get OUT transactions (sales) that might need payment
            transactions_df = pd.read_sql("""
                SELECT 
                    t.transaction_id,
                    t.transaction_date,
                    c.name AS customer_name,
                    s.name AS product_name,
                    t.quantity,
                    t.unit_price,
                    (t.quantity * t.unit_price) AS total_amount,
                    COALESCE(SUM(pd.amount), 0) AS paid_amount,
                    (t.quantity * t.unit_price) - COALESCE(SUM(pd.amount), 0) AS remaining_amount
                FROM transaction t
                JOIN customer c ON t.customer_id = c.customer_id
                JOIN stock s ON t.stock_id = s.stock_id
                LEFT JOIN payment p ON t.transaction_id = p.transaction_id
                LEFT JOIN payment_detail pd ON p.payment_id = pd.payment_id
                WHERE t.transaction_type = 'OUT'
                GROUP BY t.transaction_id, t.transaction_date, c.name, s.name, t.quantity, t.unit_price
                HAVING (t.quantity * t.unit_price) - COALESCE(SUM(pd.amount), 0) > 0
                ORDER BY t.transaction_date DESC
            """, conn)
            
            if not transactions_df.empty:
                # Create display string for selectbox
                transactions_df['display'] = transactions_df.apply(
                    lambda row: f"#{row['transaction_id']} - {row['customer_name']} - {row['product_name']} - Remaining: {float(row['remaining_amount']):,.2f} TL",
                    axis=1
                )
                
                selected_display = st.selectbox("Select Transaction", transactions_df['display'].tolist())
                selected_transaction = transactions_df[transactions_df['display'] == selected_display].iloc[0]
                
                st.info(f"**Transaction Total:** {float(selected_transaction['total_amount']):,.2f} TL | **Already Paid:** {float(selected_transaction['paid_amount']):,.2f} TL | **Remaining:** {float(selected_transaction['remaining_amount']):,.2f} TL")
                
                with st.form("add_payment_form"):
                    payment_date = st.date_input("Payment Date", value=datetime.now().date())
                    payment_status = st.selectbox("Payment Status", ["PAID", "PENDING", "PARTIAL"])
                    
                    st.subheader("Payment Details")
                    num_methods = st.number_input("Number of Payment Methods", min_value=1, max_value=5, value=1)
                    
                    payment_methods = []
                    amounts = []
                    
                    for i in range(int(num_methods)):
                        col1, col2 = st.columns(2)
                        with col1:
                            method = st.selectbox(
                                f"Payment Method {i+1}",
                                ["CASH", "CARD", "BANK_TRANSFER", "CHECK", "OTHER"],
                                key=f"method_{i}"
                            )
                        with col2:
                            amount = st.number_input(
                                f"Amount {i+1}",
                                min_value=0.0,
                                max_value=9999999999.99,
                                value=float(selected_transaction['remaining_amount']),
                                format="%.2f",
                                key=f"amount_{i}"
                            )
                        payment_methods.append(method)
                        amounts.append(amount)
                    
                    total_payment = sum(amounts)
                    remaining = float(selected_transaction['remaining_amount'])
                    
                    if total_payment > remaining:
                        st.warning(f"⚠️ Total payment ({total_payment:,.2f} TL) exceeds remaining amount ({remaining:,.2f} TL)")
                    
                    submitted = st.form_submit_button("Add Payment")
                    
                    if submitted:
                        if total_payment <= 0:
                            st.error("Payment amount must be greater than 0")
                        else:
                            cur = conn.cursor()
                            try:
                                # Check if payment already exists for this transaction
                                cur.execute("SELECT payment_id FROM payment WHERE transaction_id = %s", 
                                          (int(selected_transaction['transaction_id']),))
                                existing_payment = cur.fetchone()
                                
                                if existing_payment:
                                    payment_id = existing_payment[0]
                                    # Update existing payment status
                                    cur.execute("""
                                        UPDATE payment 
                                        SET status = %s, payment_date = %s
                                        WHERE payment_id = %s
                                    """, (payment_status, payment_date, payment_id))
                                else:
                                    # Create new payment
                                    cur.execute("""
                                        INSERT INTO payment (transaction_id, payment_date, status)
                                        VALUES (%s, %s, %s)
                                        RETURNING payment_id
                                    """, (int(selected_transaction['transaction_id']), payment_date, payment_status))
                                    payment_id = cur.fetchone()[0]
                                
                                # Add payment details
                                for method, amount in zip(payment_methods, amounts):
                                    if amount > 0:
                                        cur.execute("""
                                            INSERT INTO payment_detail (payment_id, payment_method, amount)
                                            VALUES (%s, %s, %s)
                                        """, (payment_id, method, amount))
                                
                                # Update customer pending amount
                                if payment_status == "PAID" or total_payment >= remaining:
                                    cur.execute("""
                                        UPDATE customer 
                                        SET pending_amount = GREATEST(0, pending_amount - %s)
                                        WHERE customer_id = (
                                            SELECT customer_id FROM transaction WHERE transaction_id = %s
                                        )
                                    """, (total_payment, int(selected_transaction['transaction_id'])))
                                elif payment_status == "PARTIAL":
                                    cur.execute("""
                                        UPDATE customer 
                                        SET pending_amount = GREATEST(0, pending_amount - %s)
                                        WHERE customer_id = (
                                            SELECT customer_id FROM transaction WHERE transaction_id = %s
                                        )
                                    """, (total_payment, int(selected_transaction['transaction_id'])))
                                
                                conn.commit()
                                st.success(f"Payment of {total_payment:,.2f} TL added successfully!")
                                cur.close()
                                st.rerun()
                            except Exception as e:
                                conn.rollback()
                                st.error(f"Error adding payment: {e}")
                            finally:
                                cur.close()
            else:
                st.info("No transactions with pending payments found.")
        except Exception as e:
            st.error(f"Error: {e}")
        finally:
            conn.close()
    
    with tab3:
        st.subheader("Customer Debt Payment")
        conn = get_connection()
        try:
            # Get customers with pending amounts
            customers_df = pd.read_sql("""
                SELECT 
                    customer_id,
                    name,
                    company_name,
                    pending_amount
                FROM customer
                WHERE pending_amount > 0
                ORDER BY pending_amount DESC
            """, conn)
            
            if not customers_df.empty:
                # Create display string
                customers_df['display'] = customers_df.apply(
                    lambda row: f"{row['name']} ({row['company_name'] or 'N/A'}) - Debt: {float(row['pending_amount']):,.2f} TL",
                    axis=1
                )
                
                selected_display = st.selectbox("Select Customer", customers_df['display'].tolist())
                selected_customer = customers_df[customers_df['display'] == selected_display].iloc[0]
                
                st.info(f"**Total Debt:** {float(selected_customer['pending_amount']):,.2f} TL")
                
                # Show customer's unpaid transactions
                st.subheader("Unpaid Transactions")
                unpaid_df = pd.read_sql("""
                    SELECT 
                        t.transaction_id,
                        t.transaction_date,
                        s.name AS product_name,
                        t.quantity,
                        t.unit_price,
                        (t.quantity * t.unit_price) AS total_amount,
                        COALESCE(SUM(pd.amount), 0) AS paid_amount,
                        (t.quantity * t.unit_price) - COALESCE(SUM(pd.amount), 0) AS remaining_amount
                    FROM transaction t
                    JOIN stock s ON t.stock_id = s.stock_id
                    LEFT JOIN payment p ON t.transaction_id = p.transaction_id
                    LEFT JOIN payment_detail pd ON p.payment_id = pd.payment_id
                    WHERE t.customer_id = %s AND t.transaction_type = 'OUT'
                    GROUP BY t.transaction_id, t.transaction_date, s.name, t.quantity, t.unit_price
                    HAVING (t.quantity * t.unit_price) - COALESCE(SUM(pd.amount), 0) > 0
                    ORDER BY t.transaction_date DESC
                """, conn, params=[int(selected_customer['customer_id'])])
                
                if not unpaid_df.empty:
                    st.dataframe(unpaid_df[['transaction_id', 'transaction_date', 'product_name', 'total_amount', 'paid_amount', 'remaining_amount']], 
                               use_container_width=True)
                    
                    # Payment form
                    with st.form("debt_payment_form"):
                        payment_date = st.date_input("Payment Date", value=datetime.now().date())
                        payment_method = st.selectbox("Payment Method", ["CASH", "CARD", "BANK_TRANSFER", "CHECK", "OTHER"])
                        amount = st.number_input("Payment Amount", min_value=0.0, max_value=float(selected_customer['pending_amount']), 
                                               value=float(selected_customer['pending_amount']), format="%.2f")
                        
                        submitted = st.form_submit_button("Record Payment")
                        
                        if submitted:
                            if amount > 0:
                                cur = conn.cursor()
                                try:
                                    # Find the oldest unpaid transaction
                                    cur.execute("""
                                        SELECT t.transaction_id
                                        FROM transaction t
                                        LEFT JOIN payment p ON t.transaction_id = p.transaction_id
                                        LEFT JOIN payment_detail pd ON p.payment_id = pd.payment_id
                                        WHERE t.customer_id = %s AND t.transaction_type = 'OUT'
                                        GROUP BY t.transaction_id, t.quantity, t.unit_price
                                        HAVING (t.quantity * t.unit_price) - COALESCE(SUM(pd.amount), 0) > 0
                                        ORDER BY t.transaction_date ASC
                                        LIMIT 1
                                    """, (int(selected_customer['customer_id']),))
                                    
                                    transaction_row = cur.fetchone()
                                    if transaction_row:
                                        transaction_id = transaction_row[0]
                                        
                                        # Check if payment exists
                                        cur.execute("SELECT payment_id FROM payment WHERE transaction_id = %s", (transaction_id,))
                                        existing_payment = cur.fetchone()
                                        
                                        if existing_payment:
                                            payment_id = existing_payment[0]
                                            cur.execute("""
                                                UPDATE payment 
                                                SET status = CASE 
                                                    WHEN %s >= (
                                                        SELECT (quantity * unit_price) - COALESCE(SUM(pd.amount), 0)
                                                        FROM transaction t
                                                        LEFT JOIN payment p2 ON t.transaction_id = p2.transaction_id
                                                        LEFT JOIN payment_detail pd ON p2.payment_id = pd.payment_id
                                                        WHERE t.transaction_id = %s
                                                        GROUP BY t.transaction_id, t.quantity, t.unit_price
                                                    ) THEN 'PAID'
                                                    ELSE 'PARTIAL'
                                                END,
                                                payment_date = %s
                                                WHERE payment_id = %s
                                            """, (amount, transaction_id, payment_date, payment_id))
                                        else:
                                            status = "PAID" if amount >= float(selected_customer['pending_amount']) else "PARTIAL"
                                            cur.execute("""
                                                INSERT INTO payment (transaction_id, payment_date, status)
                                                VALUES (%s, %s, %s)
                                                RETURNING payment_id
                                            """, (transaction_id, payment_date, status))
                                            payment_id = cur.fetchone()[0]
                                        
                                        # Add payment detail
                                        cur.execute("""
                                            INSERT INTO payment_detail (payment_id, payment_method, amount)
                                            VALUES (%s, %s, %s)
                                        """, (payment_id, payment_method, amount))
                                        
                                        # Update customer pending amount
                                        cur.execute("""
                                            UPDATE customer 
                                            SET pending_amount = GREATEST(0, pending_amount - %s)
                                            WHERE customer_id = %s
                                        """, (amount, int(selected_customer['customer_id'])))
                                        
                                        conn.commit()
                                        st.success(f"Payment of {amount:,.2f} TL recorded successfully!")
                                        cur.close()
                                        st.rerun()
                                    else:
                                        st.error("No unpaid transactions found for this customer.")
                                except Exception as e:
                                    conn.rollback()
                                    st.error(f"Error recording payment: {e}")
                                finally:
                                    cur.close()
                            else:
                                st.error("Payment amount must be greater than 0")
                else:
                    st.info("No unpaid transactions found for this customer.")
            else:
                st.info("No customers with pending debt found.")
        except Exception as e:
            st.error(f"Error: {e}")
        finally:
            conn.close()
    
    with tab4:
        st.subheader("Pending Payments")
        conn = get_connection()
        try:
            query = """
                SELECT 
                    p.payment_id,
                    p.payment_date,
                    c.name AS customer_name,
                    c.company_name,
                    t.transaction_id,
                    s.name AS product_name,
                    (t.quantity * t.unit_price) AS transaction_total,
                    COALESCE(SUM(pd.amount), 0) AS paid_amount,
                    (t.quantity * t.unit_price) - COALESCE(SUM(pd.amount), 0) AS remaining_amount,
                    c.pending_amount AS customer_total_debt
                FROM payment p
                JOIN transaction t ON p.transaction_id = t.transaction_id
                JOIN customer c ON t.customer_id = c.customer_id
                JOIN stock s ON t.stock_id = s.stock_id
                LEFT JOIN payment_detail pd ON p.payment_id = pd.payment_id
                WHERE p.status IN ('PENDING', 'PARTIAL')
                GROUP BY p.payment_id, p.payment_date, c.name, c.company_name, 
                         t.transaction_id, s.name, t.quantity, t.unit_price, c.pending_amount
                HAVING (t.quantity * t.unit_price) - COALESCE(SUM(pd.amount), 0) > 0
                ORDER BY p.payment_date ASC, remaining_amount DESC
            """
            
            df = pd.read_sql(query, conn)
            
            if not df.empty:
                # Format columns
                df['payment_date'] = pd.to_datetime(df['payment_date']).dt.strftime('%Y-%m-%d %H:%M')
                df['transaction_total'] = df['transaction_total'].apply(lambda x: f"{float(x):,.2f} TL")
                df['paid_amount'] = df['paid_amount'].apply(lambda x: f"{float(x):,.2f} TL")
                df['remaining_amount'] = df['remaining_amount'].apply(lambda x: f"{float(x):,.2f} TL")
                df['customer_total_debt'] = df['customer_total_debt'].apply(lambda x: f"{float(x):,.2f} TL")
                
                st.dataframe(df, use_container_width=True)
                
                # Summary
                total_pending = df['remaining_amount'].str.replace(' TL', '').str.replace(',', '').astype(float).sum()
                st.metric("Total Pending Amount", f"{total_pending:,.2f} TL")
                
                # Export button
                excel_data = create_excel_export(df, "pending_payments.xlsx")
                st.download_button("📊 Download as Excel", excel_data, "pending_payments.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
            else:
                st.success("✅ No pending payments! All payments are completed.")
        except Exception as e:
            st.error(f"Error loading pending payments: {e}")
        finally:
            conn.close()
    
    with tab5:
        st.subheader("Update Payment Status")
        conn = get_connection()
        try:
            payments_df = pd.read_sql("""
                SELECT 
                    p.payment_id,
                    p.status,
                    p.payment_date,
                    t.transaction_id,
                    c.name AS customer_name,
                    s.name AS product_name,
                    (t.quantity * t.unit_price) AS transaction_total,
                    COALESCE(SUM(pd.amount), 0) AS paid_amount
                FROM payment p
                JOIN transaction t ON p.transaction_id = t.transaction_id
                LEFT JOIN customer c ON t.customer_id = c.customer_id
                JOIN stock s ON t.stock_id = s.stock_id
                LEFT JOIN payment_detail pd ON p.payment_id = pd.payment_id
                GROUP BY p.payment_id, p.status, p.payment_date, t.transaction_id, 
                         c.name, s.name, t.quantity, t.unit_price
                ORDER BY p.payment_date DESC
            """, conn)
            
            if not payments_df.empty:
                payments_df['display'] = payments_df.apply(
                    lambda row: f"Payment #{row['payment_id']} - {row['customer_name']} - {row['product_name']} - Status: {row['status']} - Paid: {float(row['paid_amount']):,.2f} TL",
                    axis=1
                )
                
                selected_display = st.selectbox("Select Payment", payments_df['display'].tolist())
                selected_payment = payments_df[payments_df['display'] == selected_display].iloc[0]
                
                remaining_amount = float(selected_payment['transaction_total']) - float(selected_payment['paid_amount'])
                st.info(f"**Current Status:** {selected_payment['status']} | **Transaction Total:** {float(selected_payment['transaction_total']):,.2f} TL | **Paid:** {float(selected_payment['paid_amount']):,.2f} TL | **Remaining:** {remaining_amount:,.2f} TL")
                
                # Warn if remaining is 0 but status is not PAID
                if remaining_amount <= 0 and selected_payment['status'] != 'PAID':
                        st.warning("⚠️ This payment is fully paid (remaining: 0.00 TL). Status should be updated to PAID.")
                
                with st.form("update_status_form"):
                    new_status = st.selectbox("New Status", ["PAID", "PENDING", "PARTIAL"], 
                                             index=["PAID", "PENDING", "PARTIAL"].index(selected_payment['status']) if selected_payment['status'] in ["PAID", "PENDING", "PARTIAL"] else 0)
                    
                    # Show payment amount input only if status is PARTIAL or PENDING AND remaining > 0
                    payment_amount = None
                    payment_method = None
                    
                    if new_status in ["PARTIAL", "PENDING"] and remaining_amount > 0:
                        col1, col2 = st.columns(2)
                        with col1:
                            payment_method = st.selectbox("Payment Method", ["CASH", "CARD", "BANK_TRANSFER", "CHECK", "OTHER"])
                        with col2:
                            payment_amount = st.number_input(
                                "Payment Amount",
                                min_value=0.0,
                                max_value=remaining_amount,
                                value=min(remaining_amount, remaining_amount),
                                format="%.2f",
                                help=f"Maximum: {remaining_amount:,.2f} TL"
                            )
                        
                        if payment_amount > 0:
                            new_remaining = remaining_amount - payment_amount
                            if new_remaining > 0:
                                st.warning(f"⚠️ After this payment, {new_remaining:,.2f} TL will still remain.")
                            else:
                                st.success(f"✅ This payment will complete the transaction!")
                    elif new_status in ["PARTIAL", "PENDING"] and remaining_amount <= 0:
                        st.info("ℹ️ No remaining amount. You can only update the status to PAID.")
                        # Force status to PAID if remaining is 0
                        new_status = "PAID"
                    
                    submitted = st.form_submit_button("Update Status")
                    
                    if submitted:
                        # Validate: if remaining is 0, status must be PAID
                        if remaining_amount <= 0 and new_status != "PAID":
                            st.error("❌ Cannot set status to PARTIAL or PENDING when remaining amount is 0.00 TL. Please select PAID.")
                        else:
                            cur = conn.cursor()
                            try:
                                # Update payment status
                                cur.execute("""
                                    UPDATE payment 
                                    SET status = %s
                                    WHERE payment_id = %s
                                """, (new_status, int(selected_payment['payment_id'])))
                                
                                # If PARTIAL or PENDING and payment amount provided, add payment detail
                                if new_status in ["PARTIAL", "PENDING"] and payment_amount and payment_amount > 0:
                                    # Add payment detail
                                    cur.execute("""
                                        INSERT INTO payment_detail (payment_id, payment_method, amount)
                                        VALUES (%s, %s, %s)
                                    """, (int(selected_payment['payment_id']), payment_method, payment_amount))
                                    
                                    # Update customer pending amount
                                    cur.execute("""
                                        UPDATE customer 
                                        SET pending_amount = GREATEST(0, pending_amount - %s)
                                        WHERE customer_id = (
                                            SELECT customer_id FROM transaction WHERE transaction_id = %s
                                        )
                                    """, (payment_amount, int(selected_payment['transaction_id'])))
                                    
                                    # If payment completes the transaction, update status to PAID
                                    new_total_paid = float(selected_payment['paid_amount']) + payment_amount
                                    if new_total_paid >= float(selected_payment['transaction_total']):
                                        cur.execute("""
                                            UPDATE payment 
                                            SET status = 'PAID'
                                            WHERE payment_id = %s
                                        """, (int(selected_payment['payment_id']),))
                                        st.success(f"Payment of {payment_amount:,.2f} TL added! Status updated to PAID (transaction completed).")
                                    else:
                                        st.success(f"Payment of {payment_amount:,.2f} TL added! Status updated to {new_status}.")
                                else:
                                    st.success(f"Payment status updated to {new_status}!")
                                
                                conn.commit()
                                cur.close()
                                st.rerun()
                            except Exception as e:
                                conn.rollback()
                                st.error(f"Error updating status: {e}")
                            finally:
                                cur.close()
            else:
                st.info("No payments found.")
        except Exception as e:
            st.error(f"Error: {e}")
        finally:
            conn.close()

# ==================== DELIVERY MANAGEMENT PAGE ====================
elif page == "🚚 Delivery Management":
    st.title("🚚 Delivery Management")
    st.caption("Manage delivery records and track shipment status")
    
    tab1, tab2 = st.tabs([
        "View Deliveries", 
        "Update Delivery Status"
    ])
    
    with tab1:
        st.subheader("All Delivery Records")
        conn = safe_get_connection()
        if conn is None:
            st.stop()
        try:
            # Date range filter
            col1, col2 = st.columns(2)
            with col1:
                date_from = st.date_input("From Date", value=datetime.now() - timedelta(days=30), key="delivery_from")
            with col2:
                date_to = st.date_input("To Date", value=datetime.now(), key="delivery_to")
            
            # Status filter
            status_filter = st.selectbox("Filter by Status", ["ALL", "NO_DELIVERY", "PENDING", "IN_TRANSIT", "DELIVERED", "CANCELLED"], 
                                       format_func=lambda x: "No Delivery Record" if x == "NO_DELIVERY" else x,
                                       key="delivery_status_filter")
            
            query = """
                SELECT 
                    d.delivery_id,
                    d.delivery_date,
                    d.delivery_status,
                    d.remarks,
                    t.transaction_id,
                    t.transaction_type,
                    t.transaction_date,
                    c.name AS customer_name,
                    c.company_name AS customer_company,
                    sup.name AS supplier_name,
                    sup.company_name AS supplier_company,
                    s.name AS product_name,
                    t.quantity,
                    t.unit_price,
                    (t.quantity * t.unit_price) AS transaction_total
                FROM transaction t
                LEFT JOIN delivery d ON d.transaction_id = t.transaction_id
                LEFT JOIN customer c ON t.customer_id = c.customer_id
                LEFT JOIN supplier sup ON t.supplier_id = sup.supplier_id
                LEFT JOIN stock s ON t.stock_id = s.stock_id
                WHERE t.transaction_date::date BETWEEN %s AND %s
            """
            params = [date_from, date_to]
            
            # Add status filter
            if status_filter == "NO_DELIVERY":
                query += " AND d.delivery_status IS NULL"
            elif status_filter != "ALL":
                query += " AND d.delivery_status = %s"
                params.append(status_filter)
            
            query += " ORDER BY t.transaction_date DESC, d.delivery_id DESC NULLS LAST"
            
            df = pd.read_sql(query, conn, params=params)
            
            if not df.empty:
                # Format columns - handle NaN values for delivery
                df['delivery_date'] = df['delivery_date'].apply(lambda x: pd.to_datetime(x).strftime('%Y-%m-%d') if pd.notna(x) else 'No Delivery Record')
                df['delivery_status'] = df['delivery_status'].fillna('NO_DELIVERY')
                df['delivery_status_display'] = df['delivery_status'].apply(lambda x: 'No Delivery Record' if x == 'NO_DELIVERY' else x)
                df['transaction_date'] = pd.to_datetime(df['transaction_date']).dt.strftime('%Y-%m-%d %H:%M')
                df['transaction_total'] = df['transaction_total'].apply(lambda x: f"{float(x):,.2f} TL")
                df['remarks'] = df['remarks'].fillna('')
                
                # Display party name
                df['party_name'] = df.apply(
                    lambda row: row['customer_name'] if row['transaction_type'] == 'OUT' else row['supplier_name'],
                    axis=1
                )
                df['party_company'] = df.apply(
                    lambda row: row['customer_company'] if row['transaction_type'] == 'OUT' else row['supplier_company'],
                    axis=1
                )
                
                # Fill NaN values for display
                df['party_name'] = df['party_name'].fillna('N/A')
                df['party_company'] = df['party_company'].fillna('N/A')
                df['product_name'] = df['product_name'].fillna('N/A')
                
                # Select columns to display
                display_df = df[['delivery_id', 'delivery_date', 'delivery_status_display', 'transaction_id', 
                               'transaction_type', 'party_name', 'party_company', 'product_name', 
                               'quantity', 'transaction_total', 'remarks']].copy()
                
                # Rename columns for better display
                display_df.columns = ['Delivery ID', 'Delivery Date', 'Delivery Status', 'Transaction ID', 
                                   'Transaction Type', 'Party Name', 'Party Company', 'Product Name', 
                                   'Quantity', 'Transaction Total', 'Remarks']
                
                st.dataframe(display_df, use_container_width=True)
                
                # Summary metrics
                col1, col2, col3, col4, col5 = st.columns(5)
                with col1:
                    st.metric("Total Transactions", len(df))
                with col2:
                    no_delivery_count = len(df[df['delivery_status'] == 'NO_DELIVERY'])
                    st.metric("No Delivery Record", no_delivery_count)
                with col3:
                    pending_count = len(df[df['delivery_status'] == 'PENDING'])
                    st.metric("Pending", pending_count)
                with col4:
                    in_transit_count = len(df[df['delivery_status'] == 'IN_TRANSIT'])
                    st.metric("In Transit", in_transit_count)
                with col5:
                    delivered_count = len(df[df['delivery_status'] == 'DELIVERED'])
                    st.metric("Delivered", delivered_count)
                
                # Export button
                excel_data = create_excel_export(display_df, "deliveries.xlsx")
                st.download_button("📊 Download as Excel", excel_data, "deliveries.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
            else:
                st.info("No deliveries found.")
        except Exception as e:
            st.error(f"Error loading deliveries: {e}")
        finally:
            conn.close()
    
    with tab2:
        st.subheader("Update Delivery Status")
        conn = safe_get_connection()
        if conn is None:
            st.stop()
        try:
            # Get all transactions with their delivery status (if exists)
            transactions_df = pd.read_sql("""
                SELECT 
                    t.transaction_id,
                    t.transaction_date,
                    t.transaction_type,
                    COALESCE(c.name, sup.name) AS party_name,
                    COALESCE(c.company_name, sup.company_name) AS party_company,
                    s.name AS product_name,
                    t.quantity,
                    t.unit_price,
                    (t.quantity * t.unit_price) AS transaction_total,
                    d.delivery_id,
                    d.delivery_date,
                    d.delivery_status,
                    d.remarks
                FROM transaction t
                LEFT JOIN delivery d ON d.transaction_id = t.transaction_id
                LEFT JOIN customer c ON t.customer_id = c.customer_id
                LEFT JOIN supplier sup ON t.supplier_id = sup.supplier_id
                LEFT JOIN stock s ON t.stock_id = s.stock_id
                ORDER BY t.transaction_date DESC
            """, conn)
            
            if not transactions_df.empty:
                # Create display string for selectbox
                transactions_df['display'] = transactions_df.apply(
                    lambda row: f"#{row['transaction_id']} - {row['party_name']} - {row['product_name']} - {row['transaction_type']} - " + 
                               (f"Status: {row['delivery_status']}" if pd.notna(row['delivery_status']) else "No Delivery Record"),
                    axis=1
                )
                
                selected_display = st.selectbox("Select Transaction", transactions_df['display'].tolist(), key="update_delivery_select")
                selected_transaction = transactions_df[transactions_df['display'] == selected_display].iloc[0]
                
                # Show transaction info
                st.info(f"**Transaction:** #{int(selected_transaction['transaction_id'])} | **Party:** {selected_transaction['party_name']} | **Product:** {selected_transaction['product_name']} | **Type:** {selected_transaction['transaction_type']}")
                
                # Check if delivery record exists
                has_delivery = pd.notna(selected_transaction['delivery_id'])
                
                if has_delivery:
                    st.success(f"✅ **Current Delivery Status:** {selected_transaction['delivery_status']}")
                    if pd.notna(selected_transaction['delivery_date']):
                        st.write(f"**Delivery Date:** {pd.to_datetime(selected_transaction['delivery_date']).strftime('%Y-%m-%d')}")
                    if pd.notna(selected_transaction['remarks']):
                        st.write(f"**Remarks:** {selected_transaction['remarks']}")
                else:
                    st.warning("⚠️ No delivery record exists for this transaction. You can create one below.")
                
                with st.form("update_delivery_form"):
                    if has_delivery:
                        new_status = st.selectbox("Delivery Status", ["PENDING", "IN_TRANSIT", "DELIVERED", "CANCELLED"],
                                                 index=["PENDING", "IN_TRANSIT", "DELIVERED", "CANCELLED"].index(selected_transaction['delivery_status']) 
                                                 if selected_transaction['delivery_status'] in ["PENDING", "IN_TRANSIT", "DELIVERED", "CANCELLED"] else 0,
                                                 key="update_delivery_status")
                    else:
                        new_status = st.selectbox("Delivery Status", ["PENDING", "IN_TRANSIT", "DELIVERED", "CANCELLED"],
                                                 index=0, key="update_delivery_status")
                    
                    new_delivery_date = st.date_input("Delivery Date", 
                                                      value=pd.to_datetime(selected_transaction['delivery_date']).date() if pd.notna(selected_transaction['delivery_date']) else datetime.now().date(),
                                                      key="update_delivery_date")
                    
                    new_remarks = st.text_area("Remarks", 
                                             value=selected_transaction['remarks'] if pd.notna(selected_transaction['remarks']) else "",
                                             help="Additional notes about the delivery",
                                             key="update_delivery_remarks")
                    
                    if has_delivery:
                        submitted = st.form_submit_button("Update Delivery", type="primary")
                    else:
                        submitted = st.form_submit_button("Create Delivery Record", type="primary")
                    
                    if submitted:
                        cur = conn.cursor()
                        try:
                            if has_delivery:
                                # Update existing delivery
                                cur.execute("""
                                    UPDATE delivery 
                                    SET delivery_status = %s, delivery_date = %s, remarks = %s
                                    WHERE delivery_id = %s
                                """, (new_status, new_delivery_date, new_remarks if new_remarks else None, int(selected_transaction['delivery_id'])))
                                success_msg = f"Delivery status updated to {new_status}!"
                            else:
                                # Create new delivery record
                                cur.execute("""
                                    INSERT INTO delivery (transaction_id, delivery_date, delivery_status, remarks)
                                    VALUES (%s, %s, %s, %s)
                                """, (int(selected_transaction['transaction_id']), new_delivery_date, new_status, new_remarks if new_remarks else None))
                                success_msg = f"Delivery record created with status {new_status}!"
                            
                            conn.commit()
                            st.success(success_msg)
                            cur.close()
                            st.rerun()
                        except Exception as e:
                            conn.rollback()
                            st.error(f"Error: {e}")
                        finally:
                            cur.close()
            else:
                st.info("No transactions found.")
        except Exception as e:
            st.error(f"Error: {e}")
        finally:
            conn.close()

