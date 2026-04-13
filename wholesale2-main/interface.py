import re
import streamlit as st
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
from datetime import datetime, timedelta
from db import get_connection
from decimal import Decimal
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
st.set_page_config(page_title="Toptan Yönetim Sistemi", layout="wide", initial_sidebar_state="expanded")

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
st.sidebar.title("📊 Navigasyon")

# Sayfa seçenekleri (her zaman tanımlı olmalı)
page_options = [
    "🏠 Gösterge Paneli",
    "📦 Stok Yönetimi",
    "👤 Müşteri Yönetimi",
    "🏭 Tedarikçi Yönetimi",
    "💰 İşlem Yönetimi",
    "📊 Raporlar",
    "🔍 Arama & Filtreleme",
]

# Handle navigation from quick actions
if 'navigate_to' in st.session_state:
    navigate_to = st.session_state.pop('navigate_to')
    default_index = page_options.index(navigate_to) if navigate_to in page_options else 0
else:
    default_index = 0

page = st.sidebar.selectbox(
    "Sayfa seçin",
    page_options,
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

# --- Veritabanı alan uzunlukları (şema ile uyumlu) ---
MAX_STOCK_NAME = 100
MAX_CATEGORY_LEN = 50
MAX_CUSTOMER_NAME = 100
MAX_CUSTOMER_COMPANY = 100
MAX_PHONE_NO = 30
MAX_EMAIL_CUSTOMER = 120
MAX_ADDRESS_TYPE_CUSTOMER = 30
MAX_SUPPLIER_NAME = 50
MAX_SUPPLIER_COMPANY = 50
MAX_SUPPLIER_CONTACT = 30
MAX_EMAIL_SUPPLIER = 120  # supplier.email VARCHAR(120) ile uyumlu
MAX_ADDRESS_TYPE_SUPPLIER = 20
MAX_NUMERIC_PRICE = Decimal("9999999999.99")


def friendly_db_error(exc):
    """PostgreSQL / psycopg2 hatalarını kullanıcıya anlaşılır Türkçe metne çevir."""
    msg = str(exc).lower()
    if "value too long" in msg or "character varying" in msg:
        return "❌ Girilen metin veritabanında izin verilen uzunluğu aşıyor. Kısaltıp tekrar deneyin."
    if "not null" in msg or "null value" in msg:
        return "❌ Zorunlu bir alan boş bırakılamaz. Lütfen tüm gerekli alanları doldurun."
    if "unique" in msg or "duplicate" in msg:
        return "❌ Bu kayıt zaten mevcut veya benzersiz olması gereken bir değer tekrarlanıyor."
    if "foreign key" in msg or "violates foreign key" in msg:
        return "❌ İlişkili bir kayıt bulunamadı veya silinmiş. Önce bağlı kayıtları kontrol edin."
    if "numeric field overflow" in msg or "overflow" in msg:
        return "❌ Sayısal değer çok büyük. Fiyat ve adet alanlarında daha küçük değerler kullanın."
    return f"❌ İşlem sırasında bir hata oluştu: {exc}"


def validate_required_str(value, label_tr, max_len=None):
    if value is None or not str(value).strip():
        return False, None, f"❌ {label_tr} zorunludur. Lütfen doldurun."
    s = str(value).strip()
    if max_len is not None and len(s) > max_len:
        return False, None, f"❌ {label_tr} en fazla {max_len} karakter olabilir (girilen: {len(s)})."
    return True, s, None


def validate_optional_str(value, label_tr, max_len):
    if value is None or not str(value).strip():
        return True, None, None
    s = str(value).strip()
    if len(s) > max_len:
        return False, None, f"❌ {label_tr} en fazla {max_len} karakter olabilir (girilen: {len(s)})."
    return True, s, None


def validate_email_optional(value, max_len=MAX_EMAIL_CUSTOMER):
    if value is None or not str(value).strip():
        return True, None, None
    s = str(value).strip()
    if len(s) > max_len:
        return False, None, f"❌ E-posta en fazla {max_len} karakter olabilir."
    if not re.match(r"^[^@\s]+@[^@\s]+\.[^@\s]+$", s):
        return False, None, "❌ Geçerli bir e-posta girin (örnek: isim@sirket.com)."
    return True, s, None


def validate_price(value, label_tr, allow_zero=False):
    try:
        d = Decimal(str(value))
    except Exception:
        return False, None, f"❌ {label_tr} için geçerli bir sayı girin."
    mx = MAX_NUMERIC_PRICE
    if d < 0:
        return False, None, f"❌ {label_tr} negatif olamaz."
    if not allow_zero and d == 0:
        return False, None, f"❌ {label_tr} sıfırdan büyük olmalıdır."
    if d > mx:
        return False, None, f"❌ {label_tr} en fazla {mx:,.2f} olabilir."
    return True, float(d), None


def validate_int_range(value, label_tr, min_v=0, max_v=2_000_000_000):
    try:
        iv = int(value)
    except (TypeError, ValueError):
        return False, None, f"❌ {label_tr} tam sayı olmalıdır."
    if iv < min_v:
        return False, None, f"❌ {label_tr} en az {min_v} olmalıdır."
    if iv > max_v:
        return False, None, f"❌ {label_tr} çok büyük; en fazla {max_v:,} kullanın."
    return True, iv, None


def validate_categories_csv(categories_str, max_each=MAX_CATEGORY_LEN):
    """Virgülle ayrılmış kategoriler; boş parçalar atlanır."""
    if not categories_str or not str(categories_str).strip():
        return True, [], None
    parts = [p.strip() for p in str(categories_str).split(",") if p.strip()]
    for p in parts:
        if len(p) > max_each:
            return False, None, f"❌ Her kategori en fazla {max_each} karakter olabilir: «{p[:20]}…»"
    return True, parts, None


def validate_date_range(date_from, date_to):
    if date_from > date_to:
        return False, "❌ Başlangıç tarihi bitiş tarihinden sonra olamaz. Tarihleri kontrol edin."
    return True, None


def adjust_stock_quantity_cursor(cur, stock_id, quantity_change):
    """Aynı veritabanı transaction'ı içinde stok adedini güncelle (commit çağıran kod yapar)."""
    cur.execute(
        """
        UPDATE stock
        SET quantity = quantity + %s
        WHERE stock_id = %s
        """,
        (quantity_change, stock_id),
    )

def create_pdf_report(df, title, filename):
    """DataFrame'den PDF rapor oluştur"""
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
    
    # Başlık
    elements.append(Paragraph(title, title_style))
    elements.append(Spacer(1, 0.2*inch))
    
    # Tarih
    date_str = f"Oluşturulma zamanı: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}"
    elements.append(Paragraph(date_str, styles['Normal']))
    elements.append(Spacer(1, 0.3*inch))
    
    if df.empty:
        elements.append(Paragraph("Bu rapor için veri bulunamadı.", styles['Normal']))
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
        elements.append(Paragraph(f"Toplam Kayıt: {len(df)}", styles['Normal']))
    
    # Build PDF
    doc.build(elements)
    buffer.seek(0)
    return buffer.getvalue()

def create_excel_export(df, filename):
    """DataFrame'den biçimli Excel dosyası oluştur"""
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
if page == "🏠 Gösterge Paneli":
    st.title("🏠 Gösterge Paneli")
    st.caption("Toptan satış işletmenizin genel görünümü")
    conn = get_connection()
    try:
        col1, col2, col3, col4 = st.columns(4)
        with col1:
            df = pd.read_sql("SELECT COUNT(*) as count FROM stock", conn)
            st.metric("Toplam Ürün", int(df.iloc[0]['count']))
        with col2:
            df = pd.read_sql("SELECT COUNT(*) as count FROM customer", conn)
            st.metric("Toplam Müşteri", int(df.iloc[0]['count']))
        with col3:
            df = pd.read_sql("""
                SELECT SUM(quantity * buying_price) as total 
                FROM stock
            """, conn)
            total_val = df.iloc[0]['total'] if df.iloc[0]['total'] else 0
            st.metric("Stok Değeri", f"{total_val:,.2f} TL")
        with col4:
            df = pd.read_sql("""
                SELECT SUM(pending_amount) as total 
                FROM customer
            """, conn)
            pending = df.iloc[0]['total'] if df.iloc[0]['total'] else 0
            st.metric("Bekleyen Ödemeler", f"{pending:,.2f} TL")
        st.divider()
        # Quick Actions
        st.subheader("⚡ Hızlı İşlemler")
        action_col1, action_col2, action_col3, action_col4 = st.columns(4)
        
        with action_col1:
            if st.button("💰 Hızlı Satış", use_container_width=True, type="secondary"):
                st.session_state['navigate_to'] = "💰 İşlem Yönetimi"
                st.session_state['quick_sale'] = True
                st.rerun()
        
        with action_col2:
            if st.button("📦 Ürün Ekle", use_container_width=True, type="secondary"):
                st.info("💡 Yeni ürün eklemek için **Stok Yönetimi → Ürün Ekle** sekmesine gidin")
        
        with action_col3:
            if st.button("⚠️ Düşük Stok Listesi", use_container_width=True, type="secondary"):
                # Düşük stoklu ürünleri göster
                low_stock_df = pd.read_sql("""
                    SELECT name, quantity, min_quantity,
                           (min_quantity - quantity) AS needed
                    FROM stock
                    WHERE quantity < min_quantity
                    ORDER BY needed DESC
                """, conn)
                if not low_stock_df.empty:
                    st.warning(f"⚠️ {len(low_stock_df)} ürün için stok yenileme gerekiyor!")
                    st.dataframe(low_stock_df, use_container_width=True)
                else:
                    st.success("✅ Tüm ürünlerin stoğu yeterli!")
        
        with action_col4:
            if st.button("👤 Müşteri Ekle", use_container_width=True, type="secondary"):
                st.info("💡 Yeni müşteri eklemek için **Müşteri Yönetimi → Müşteri Ekle** sekmesine gidin")
        
        st.divider()
        
        # Charts Row 1
        col1, col2 = st.columns(2)
        
        with col1:
            st.subheader("📈 Aylık Satış Trendi")
            df = pd.read_sql("""
                SELECT 
                    TO_CHAR(DATE_TRUNC('month', transaction_date), 'YYYY-MM') AS month,
                    SUM(quantity * unit_price) AS revenue
                FROM transaction
                WHERE transaction_type = 'OUT'
                  AND status <> 'CANCELLED'
                GROUP BY DATE_TRUNC('month', transaction_date)
                ORDER BY month DESC
                LIMIT 12
            """, conn)
            
            if not df.empty:
                fig = px.line(df, x='month', y='revenue', 
                            title='Aylık Ciro Trendi',
                            labels={'revenue': 'Ciro (TL)', 'month': 'Ay'})
                st.plotly_chart(fig, use_container_width=True)
            else:
                st.info("Satış verisi bulunamadı")
        
        with col2:
            st.subheader("💰 Aylık Kâr")
            df = pd.read_sql("""
                SELECT 
                    TO_CHAR(DATE_TRUNC('month', transaction_date), 'YYYY-MM') AS month,
                    SUM(quantity * unit_price) - SUM(quantity * unit_cost) AS profit
                FROM transaction
                WHERE transaction_type = 'OUT'
                  AND status <> 'CANCELLED'
                GROUP BY DATE_TRUNC('month', transaction_date)
                ORDER BY month DESC
                LIMIT 12
            """, conn)
            
            if not df.empty:
                fig = px.bar(df, x='month', y='profit',
                           title='Aylık Kâr',
                           labels={'profit': 'Kâr (TL)', 'month': 'Ay'},
                           color='profit', color_continuous_scale='Greens')
                st.plotly_chart(fig, use_container_width=True)
            else:
                st.info("Kâr verisi bulunamadı")
        
        # Charts Row 2
        col1, col2 = st.columns(2)
        
        with col1:
            st.subheader("🏆 En Çok Satan 10 Ürün")
            df = pd.read_sql("""
                SELECT 
                    s.name,
                    SUM(t.quantity) as total_sold
                FROM transaction t
                JOIN stock s ON t.stock_id = s.stock_id
                WHERE t.transaction_type = 'OUT'
                  AND t.status <> 'CANCELLED'
                GROUP BY s.name
                ORDER BY total_sold DESC
                LIMIT 10
            """, conn)
            
            if not df.empty:
                fig = px.bar(df, x='total_sold', y='name', orientation='h',
                           title='En Çok Satan Ürünler',
                           labels={'total_sold': 'Satılan Adet', 'name': 'Ürün'})
                fig.update_layout(yaxis={'categoryorder': 'total ascending'})
                st.plotly_chart(fig, use_container_width=True)
            else:
                st.info("Satış verisi bulunamadı")
        
        with col2:
            st.subheader("👥 En İyi 10 Müşteri")
            df = pd.read_sql("""
                SELECT 
                    c.name,
                    SUM(t.quantity * t.unit_price) as total_spent
                FROM transaction t
                JOIN customer c ON t.customer_id = c.customer_id
                WHERE t.transaction_type = 'OUT'
                  AND t.status <> 'CANCELLED'
                GROUP BY c.name
                ORDER BY total_spent DESC
                LIMIT 10
            """, conn)
            
            if not df.empty:
                fig = px.pie(df, values='total_spent', names='name',
                           title='Ciroya Göre En İyi Müşteriler')
                st.plotly_chart(fig, use_container_width=True)
            else:
                st.info("Müşteri verisi bulunamadı")
        
        # Low Stock Alert
        st.divider()
        st.subheader("⚠️ Düşük Stok Uyarısı")
        df = pd.read_sql("""
            SELECT name, quantity, min_quantity,
                   (min_quantity - quantity) AS needed
            FROM stock
            WHERE quantity < min_quantity
            ORDER BY needed DESC
        """, conn)
        
        if not df.empty:
            st.dataframe(df, use_container_width=True)
            st.warning(f"⚠️ {len(df)} ürün için stok yenileme gerekiyor!")
        else:
            st.success("✅ Tüm ürünlerin stoğu yeterli!")
            
    except Exception as e:
        st.error(friendly_db_error(e))
    finally:
        conn.close()

# ==================== STOCK MANAGEMENT PAGE ====================
elif page == "📦 Stok Yönetimi":
    st.title("📦 Stok Yönetimi")
    
    tab1, tab2, tab3, tab4 = st.tabs(["Stok Görüntüle", "Ürün Ekle", "Ürün Düzenle", "Ürün Sil"])
    with tab1:
        st.subheader("Mevcut Stok")
        conn = get_connection()
        try:
            # Arama ve filtre
            col1, col2 = st.columns(2)
            with col1:
                search_term = st.text_input("🔍 Ada göre ara", key="stock_search")
            with col2:
                category_filter = st.text_input("🔍 Kategoriye göre filtrele", key="stock_category")
            query = """
                SELECT 
                    s.stock_id, 
                    s.name, 
                    s.quantity, 
                    s.min_quantity, 
                    s.buying_price,
                    s.selling_price,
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
                GROUP BY s.stock_id, s.name, s.quantity, s.min_quantity, s.buying_price, s.selling_price
                ORDER BY s.stock_id
            """
            
            df = pd.read_sql(query, conn, params=params if params else None)
            
            if category_filter:
                df = df[df['categories'].str.contains(category_filter, case=False, na=False)]
            
            if not df.empty:
                for idx, row in df.iterrows():
                    st.write(f"**{row['name']}**")
                    st.write(f"Adet: {row['quantity']} | Minimum: {row['min_quantity']}")
                    st.write(f"Alış: {float(row['buying_price']):,.2f} TL | Satış: {float(row['selling_price']):,.2f} TL")
                    if pd.notna(row['categories']):
                        st.write(f"Kategoriler: {row['categories']}")
                    st.divider()
                
                st.subheader("Tablo Görünümü")
                st.dataframe(df, use_container_width=True)
                
                # Export button
                excel_data = create_excel_export(df, "stock.xlsx")
                st.download_button("📊 Download as Excel", excel_data, "stock.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
            else:
                st.info("Stok kaydı bulunamadı.")
        except Exception as e:
            st.error(friendly_db_error(e))
        finally:
            conn.close()
    
    with tab2:
        st.subheader("Yeni Ürün Ekle")
        with st.form("add_product_form"):
            name = st.text_input("Ürün Adı *")
            quantity = st.number_input("Adet *", min_value=0, value=0)
            # NUMERIC(12,2) max value: 9,999,999,999.99
            buying_price = st.number_input("Alış Fiyatı *", min_value=0.0, max_value=9999999999.99, format="%.2f", 
                                          help="Maksimum: 9.999.999.999,99")
            selling_price = st.number_input("Satış Fiyatı *", min_value=0.0, max_value=9999999999.99, format="%.2f",
                                          help="Maksimum: 9.999.999.999,99")
            min_quantity = st.number_input("Minimum Stok *", min_value=0, value=10)
            categories = st.text_input("Kategoriler (virgülle ayırın)", help="Örn: Elektronik, Bilgisayar")
            
            submitted = st.form_submit_button("Ürün Ekle")
            
            if submitted:
                ok_n, name_v, err = validate_required_str(name, "Ürün adı", MAX_STOCK_NAME)
                ok_q, qty_v, err_q = validate_int_range(quantity, "Adet", min_v=0)
                ok_bp, bp_v, err_bp = validate_price(buying_price, "Alış fiyatı", allow_zero=True)
                ok_sp, sp_v, err_sp = validate_price(selling_price, "Satış fiyatı", allow_zero=False)
                ok_mq, mq_v, err_mq = validate_int_range(min_quantity, "Minimum stok", min_v=0)
                ok_cat, cat_list, err_cat = validate_categories_csv(categories)
                if not ok_n:
                    st.error(err)
                elif not ok_q:
                    st.error(err_q)
                elif not ok_bp:
                    st.error(err_bp)
                elif not ok_sp:
                    st.error(err_sp)
                elif not ok_mq:
                    st.error(err_mq)
                elif not ok_cat:
                    st.error(err_cat)
                else:
                    if sp_v < bp_v:
                        st.warning("⚠️ Satış fiyatı alış fiyatından düşük; kayıt yine de yapılacak. Lütfen kontrol edin.")
                    conn = get_connection()
                    try:
                        cur = conn.cursor()
                        cur.execute("""
                            INSERT INTO stock (name, quantity, buying_price, selling_price, min_quantity)
                            VALUES (%s, %s, %s, %s, %s)
                            RETURNING stock_id
                        """, (name_v, qty_v, bp_v, sp_v, mq_v))
                        stock_id = cur.fetchone()[0]
                        for cat in cat_list:
                            cur.execute("""
                                INSERT INTO stock_category (stock_id, category)
                                VALUES (%s, %s)
                                ON CONFLICT DO NOTHING
                            """, (stock_id, cat))
                        conn.commit()
                        st.success(f"'{name_v}' ürünü başarıyla eklendi!")
                        cur.close()
                    except Exception as e:
                        st.error(friendly_db_error(e))
                    finally:
                        conn.close()
    
    with tab3:
        st.subheader("Ürün Düzenle")
        conn = get_connection()
        try:
            df = pd.read_sql("SELECT stock_id, name FROM stock ORDER BY name", conn)
            if not df.empty:
                selected = st.selectbox("Düzenlenecek ürünü seçin", df['name'].tolist())
                stock_id = int(df[df['name'] == selected]['stock_id'].iloc[0])
                
                # Get current data
                cur = conn.cursor()
                cur.execute("SELECT * FROM stock WHERE stock_id = %s", (stock_id,))
                product = cur.fetchone()
                cur.execute("SELECT category FROM stock_category WHERE stock_id = %s", (stock_id,))
                cats = [row[0] for row in cur.fetchall()]
                
                with st.form("edit_product_form"):
                    name = st.text_input("Ürün Adı", value=product[1])
                    quantity = st.number_input("Adet", min_value=0, value=product[2])
                    buying_price = st.number_input("Alış Fiyatı", min_value=0.0, max_value=9999999999.99, 
                                                  value=float(product[3]), format="%.2f",
                                                  help="Maksimum: 9.999.999.999,99")
                    selling_price = st.number_input("Satış Fiyatı", min_value=0.0, max_value=9999999999.99,
                                                   value=float(product[4]), format="%.2f",
                                                   help="Maksimum: 9.999.999.999,99")
                    min_quantity = st.number_input("Minimum Stok", min_value=0, value=product[5])
                    categories = st.text_input("Kategoriler", value=", ".join(cats))
                    
                    submitted = st.form_submit_button("Ürünü Güncelle")
                    
                    if submitted:
                        ok_n, name_v, err = validate_required_str(name, "Ürün adı", MAX_STOCK_NAME)
                        ok_q, qty_v, err_q = validate_int_range(quantity, "Adet", min_v=0)
                        ok_bp, bp_v, err_bp = validate_price(buying_price, "Alış fiyatı", allow_zero=True)
                        ok_sp, sp_v, err_sp = validate_price(selling_price, "Satış fiyatı", allow_zero=False)
                        ok_mq, mq_v, err_mq = validate_int_range(min_quantity, "Minimum stok", min_v=0)
                        ok_cat, cat_list, err_cat = validate_categories_csv(categories)
                        if not ok_n:
                            st.error(err)
                        elif not ok_q:
                            st.error(err_q)
                        elif not ok_bp:
                            st.error(err_bp)
                        elif not ok_sp:
                            st.error(err_sp)
                        elif not ok_mq:
                            st.error(err_mq)
                        elif not ok_cat:
                            st.error(err_cat)
                        else:
                            if sp_v < bp_v:
                                st.warning("⚠️ Satış fiyatı alış fiyatından düşük; güncelleme yine de uygulanacak.")
                            try:
                                cur.execute("""
                                    UPDATE stock 
                                    SET name = %s, quantity = %s, buying_price = %s, 
                                        selling_price = %s, min_quantity = %s
                                    WHERE stock_id = %s
                                """, (name_v, qty_v, bp_v, sp_v, mq_v, stock_id))
                                cur.execute("DELETE FROM stock_category WHERE stock_id = %s", (stock_id,))
                                for cat in cat_list:
                                    cur.execute("""
                                        INSERT INTO stock_category (stock_id, category)
                                        VALUES (%s, %s)
                                    """, (stock_id, cat))
                                conn.commit()
                                st.success(f"'{name_v}' ürünü başarıyla güncellendi!")
                                cur.close()
                                st.rerun()
                            except Exception as e:
                                conn.rollback()
                                st.error(friendly_db_error(e))
            else:
                st.info("Ürün bulunamadı.")
        except Exception as e:
            st.error(friendly_db_error(e))
        finally:
            conn.close()
    
    with tab4:
        st.subheader("Ürün Sil")
        conn = get_connection()
        try:
            df = pd.read_sql("SELECT stock_id, name FROM stock ORDER BY name", conn)
            if not df.empty:
                selected = st.selectbox("Silinecek ürünü seçin", df['name'].tolist(), key="delete_stock")
                stock_id = int(df[df['name'] == selected]['stock_id'].iloc[0])
                
                if st.button("🗑️ Ürünü Sil", type="primary"):
                    try:
                        cur = conn.cursor()
                        cur.execute("DELETE FROM stock WHERE stock_id = %s", (stock_id,))
                        conn.commit()
                        st.success(f"'{selected}' ürünü başarıyla silindi!")
                        cur.close()
                        st.rerun()
                    except Exception as e:
                        conn.rollback()
                        st.error(friendly_db_error(e))
            else:
                st.info("Ürün bulunamadı.")
        except Exception as e:
            st.error(friendly_db_error(e))
        finally:
            conn.close()

# ==================== CUSTOMER MANAGEMENT PAGE ====================
elif page == "👤 Müşteri Yönetimi":
    st.title("👤 Müşteri Yönetimi")
    
    # Handle navigation from add sale
    navigate_tab = None
    if 'navigate_tab' in st.session_state:
        navigate_tab = st.session_state.pop('navigate_tab')
    
    _tab_musteri_ekle = "Müşteri Ekle"
    tab1, tab2, tab3, tab4 = st.tabs(
        ["Müşteriler", _tab_musteri_ekle, "Müşteri Düzenle", "Müşteri Sil"]
    )
    
    # Show message if redirected from add sale
    if navigate_tab == _tab_musteri_ekle:
        st.info("💡 Aşağıdan müşteriyi ekleyin, ardından satışı tamamlamak için **İşlem Yönetimi** sayfasına dönün.")
    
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
            st.error(friendly_db_error(e))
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
                ok_n, name_v, err = validate_required_str(name, "Müşteri adı", MAX_CUSTOMER_NAME)
                ok_co, co_v, err_co = validate_optional_str(company_name, "Şirket adı", MAX_CUSTOMER_COMPANY)
                ok_em, em_v, err_em = validate_email_optional(email, MAX_EMAIL_CUSTOMER)
                ok_ph, ph_raw, err_ph = validate_optional_str(phone_no_input, "Telefon", MAX_PHONE_NO + 10)
                ok_pa, pa_v, err_pa = validate_price(pending_amount, "Bekleyen tutar", allow_zero=True)
                addr_stripped = (address or "").strip()
                if not ok_n:
                    st.error(err)
                elif not ok_co:
                    st.error(err_co)
                elif not ok_em:
                    st.error(err_em)
                elif not ok_ph:
                    st.error(err_ph)
                elif not ok_pa:
                    st.error(err_pa)
                elif addr_stripped and len(addr_stripped) > 2000:
                    st.error("❌ Adres metni çok uzun (en fazla 2000 karakter).")
                elif ph_raw and len(normalize_phone(ph_raw) or ph_raw) > MAX_PHONE_NO:
                    st.error(f"❌ Telefon numarası çok uzun (en fazla {MAX_PHONE_NO} karakter önerilir).")
                else:
                    phone_no_normalized = normalize_phone(ph_raw) if ph_raw else None
                    conn = get_connection()
                    try:
                        cur = conn.cursor()
                        cur.execute("""
                            INSERT INTO customer (name, company_name, email, phone_no, pending_amount)
                            VALUES (%s, %s, %s, %s, %s)
                            RETURNING customer_id
                        """, (name_v, co_v, em_v, phone_no_normalized, pa_v))
                        customer_id = cur.fetchone()[0]
                        if addr_stripped:
                            cur.execute("""
                                INSERT INTO customer_address (customer_id, address_type, address)
                                VALUES (%s, %s, %s)
                            """, (customer_id, address_type[:MAX_ADDRESS_TYPE_CUSTOMER], addr_stripped[:5000]))
                        conn.commit()
                        st.success(f"'{name_v}' müşterisi başarıyla eklendi!")
                        cur.close()
                        if prefill_phone:
                            if st.button("💰 Satış Ekleme Ekranına Git", key="go_to_sale_after_add"):
                                st.session_state['navigate_to'] = "💰 İşlem Yönetimi"
                                st.session_state['phone_search_sale'] = phone_no_normalized
                                st.rerun()
                    except Exception as e:
                        st.error(friendly_db_error(e))
                    finally:
                        conn.close()
    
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
                        ok_n, name_v, err = validate_required_str(name, "Müşteri adı", MAX_CUSTOMER_NAME)
                        ok_co, co_v, err_co = validate_optional_str(company_name, "Şirket adı", MAX_CUSTOMER_COMPANY)
                        ok_em, em_v, err_em = validate_email_optional(email, MAX_EMAIL_CUSTOMER)
                        ok_ph, ph_v, err_ph = validate_optional_str(phone_no, "Telefon", MAX_PHONE_NO + 10)
                        ok_pa, pa_v, err_pa = validate_price(pending_amount, "Bekleyen tutar", allow_zero=True)
                        if not ok_n:
                            st.error(err)
                        elif not ok_co:
                            st.error(err_co)
                        elif not ok_em:
                            st.error(err_em)
                        elif not ok_ph:
                            st.error(err_ph)
                        elif not ok_pa:
                            st.error(err_pa)
                        else:
                            ph_save = normalize_phone(ph_v) if ph_v else None
                            try:
                                cur.execute("""
                                    UPDATE customer 
                                    SET name = %s, company_name = %s, email = %s, 
                                        phone_no = %s, pending_amount = %s
                                    WHERE customer_id = %s
                                """, (name_v, co_v, em_v, ph_save, pa_v, customer_id))
                                conn.commit()
                                st.success(f"'{name_v}' müşterisi güncellendi!")
                                cur.close()
                                st.rerun()
                            except Exception as e:
                                conn.rollback()
                                st.error(friendly_db_error(e))
            else:
                st.info("No customers found.")
        except Exception as e:
            st.error(friendly_db_error(e))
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
                    try:
                        cur = conn.cursor()
                        cur.execute("DELETE FROM customer WHERE customer_id = %s", (customer_id,))
                        conn.commit()
                        st.success(f"Customer '{selected}' deleted successfully!")
                        cur.close()
                        st.rerun()
                    except Exception as e:
                        conn.rollback()
                        st.error(friendly_db_error(e))
            else:
                st.info("No customers found.")
        except Exception as e:
            st.error(friendly_db_error(e))
        finally:
            conn.close()

# ==================== SUPPLIER MANAGEMENT PAGE ====================
elif page == "🏭 Tedarikçi Yönetimi":
    st.title("🏭 Tedarikçi Yönetimi")
    
    tab1, tab2, tab3, tab4 = st.tabs(
        ["Tedarikçiler", "Tedarikçi Ekle", "Tedarikçi Düzenle", "Tedarikçi Sil"]
    )
    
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
            st.error(friendly_db_error(e))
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
                ok_n, name_v, err = validate_required_str(name, "Tedarikçi adı", MAX_SUPPLIER_NAME)
                ok_co, co_v, err_co = validate_optional_str(company_name, "Şirket adı", MAX_SUPPLIER_COMPANY)
                ok_em, em_v, err_em = validate_email_optional(email, MAX_EMAIL_SUPPLIER)
                ok_ct, ct_v, err_ct = validate_optional_str(contact_no, "İletişim numarası", MAX_SUPPLIER_CONTACT)
                addr_s = (address or "").strip()
                if not ok_n:
                    st.error(err)
                elif not ok_co:
                    st.error(err_co)
                elif not ok_em:
                    st.error(err_em)
                elif not ok_ct:
                    st.error(err_ct)
                elif addr_s and len(addr_s) > 2000:
                    st.error("❌ Adres metni çok uzun (en fazla 2000 karakter).")
                else:
                    conn = get_connection()
                    try:
                        cur = conn.cursor()
                        cur.execute("""
                            INSERT INTO supplier (name, company_name, email, contact_no)
                            VALUES (%s, %s, %s, %s)
                            RETURNING supplier_id
                        """, (name_v, co_v, em_v, ct_v))
                        supplier_id = cur.fetchone()[0]
                        if addr_s:
                            cur.execute("""
                                INSERT INTO supplier_address (supplier_id, address_type, address)
                                VALUES (%s, %s, %s)
                            """, (supplier_id, str(address_type)[:MAX_ADDRESS_TYPE_SUPPLIER], addr_s[:5000]))
                        conn.commit()
                        st.success(f"'{name_v}' tedarikçisi eklendi!")
                        cur.close()
                    except Exception as e:
                        st.error(friendly_db_error(e))
                    finally:
                        conn.close()
    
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
                        ok_n, name_v, err = validate_required_str(name, "Tedarikçi adı", MAX_SUPPLIER_NAME)
                        ok_co, co_v, err_co = validate_optional_str(company_name, "Şirket adı", MAX_SUPPLIER_COMPANY)
                        ok_em, em_v, err_em = validate_email_optional(email, MAX_EMAIL_SUPPLIER)
                        ok_ct, ct_v, err_ct = validate_optional_str(contact_no, "İletişim numarası", MAX_SUPPLIER_CONTACT)
                        if not ok_n:
                            st.error(err)
                        elif not ok_co:
                            st.error(err_co)
                        elif not ok_em:
                            st.error(err_em)
                        elif not ok_ct:
                            st.error(err_ct)
                        else:
                            try:
                                cur.execute("""
                                    UPDATE supplier 
                                    SET name = %s, company_name = %s, email = %s, contact_no = %s
                                    WHERE supplier_id = %s
                                """, (name_v, co_v, em_v, ct_v, supplier_id))
                                conn.commit()
                                st.success(f"'{name_v}' güncellendi!")
                                cur.close()
                                st.rerun()
                            except Exception as e:
                                conn.rollback()
                                st.error(friendly_db_error(e))
            else:
                st.info("No suppliers found.")
        except Exception as e:
            st.error(friendly_db_error(e))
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
                    try:
                        cur = conn.cursor()
                        cur.execute("DELETE FROM supplier WHERE supplier_id = %s", (supplier_id,))
                        conn.commit()
                        st.success(f"Supplier '{selected}' deleted successfully!")
                        cur.close()
                        st.rerun()
                    except Exception as e:
                        conn.rollback()
                        st.error(friendly_db_error(e))
            else:
                st.info("No suppliers found.")
        except Exception as e:
            st.error(friendly_db_error(e))
        finally:
            conn.close()

# ==================== TRANSACTION MANAGEMENT PAGE ====================
elif page == "💰 İşlem Yönetimi":
    st.title("💰 İşlem Yönetimi")
    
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
            ok_dr, dr_err = validate_date_range(date_from, date_to)
            if not ok_dr:
                st.error(dr_err)
                df = pd.DataFrame()
            else:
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
            st.error(friendly_db_error(e))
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
            if search_clicked and not (phone_search or "").strip():
                st.warning("❌ Arama yapmak için lütfen telefon numarası girin.")
            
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
                        if st.button("➕ Yeni Müşteri Ekle", key="add_new_customer_btn", use_container_width=True, type="primary"):
                            # Redirect to Customer Management with phone number pre-filled (normalized)
                            st.session_state['navigate_to'] = "👤 Müşteri Yönetimi"
                            st.session_state['add_customer_phone'] = normalized_phone
                            st.session_state['navigate_tab'] = "Müşteri Ekle"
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
                        ok_up, up_v, err_up = validate_price(unit_price, "Birim satış fiyatı", allow_zero=False)
                        ok_q, q_v, err_q = validate_int_range(quantity, "Satış adedi", min_v=1)
                        if not ok_up:
                            st.error(err_up)
                        elif not ok_q:
                            st.error(err_q)
                        elif available_qty < q_v:
                            st.error(f"❌ Yetersiz stok. Bu üründen en fazla {available_qty} adet satılabilir.")
                        else:
                            cur = conn.cursor()
                            try:
                                customer_id_val = selected_customer_id
                                stock_id_val = int(stock_df[stock_df['name'] == stock_id]['stock_id'].iloc[0])
                                cur.execute("SELECT buying_price FROM stock WHERE stock_id = %s", (stock_id_val,))
                                buying_price = cur.fetchone()[0]
                                cur.execute("""
                                    INSERT INTO transaction 
                                    (transaction_type, stock_id, customer_id, quantity, unit_price, unit_cost, transaction_date, status)
                                    VALUES ('OUT', %s, %s, %s, %s, %s, %s, %s)
                                """, (stock_id_val, customer_id_val, q_v, up_v, float(buying_price), transaction_date, status))
                                if status != "CANCELLED":
                                    adjust_stock_quantity_cursor(cur, stock_id_val, -q_v)
                                if status == "PENDING":
                                    total = float(q_v) * float(up_v)
                                    cur.execute("""
                                        UPDATE customer 
                                        SET pending_amount = pending_amount + %s
                                        WHERE customer_id = %s
                                    """, (total, customer_id_val))
                                conn.commit()
                                if status == "CANCELLED":
                                    st.success("✅ Satış kaydı oluşturuldu (iptal; stoktan düşülmedi).")
                                else:
                                    st.success("✅ Satış işlemi kaydedildi.")
                                cur.close()
                            except Exception as e:
                                conn.rollback()
                                st.error(friendly_db_error(e))
            else:
                st.warning("⚠️ Satış için önce müşteri ve stokta ürün olmalı. Müşteri seçmek için telefon ile arama yapın.")
        except Exception as e:
            st.error(friendly_db_error(e))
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
                        ok_up, up_v, err_up = validate_price(unit_price, "Birim fiyat (alış)", allow_zero=False)
                        ok_uc, uc_v, err_uc = validate_price(unit_cost, "Birim maliyet", allow_zero=True)
                        ok_q, q_v, err_q = validate_int_range(quantity, "Alınan adet", min_v=1)
                        if not ok_up:
                            st.error(err_up)
                        elif not ok_uc:
                            st.error(err_uc)
                        elif not ok_q:
                            st.error(err_q)
                        else:
                            cur = conn.cursor()
                            try:
                                supplier_id_val = int(suppliers_df[suppliers_df['name'] == supplier_id]['supplier_id'].iloc[0])
                                stock_id_val = int(stock_df[stock_df['name'] == stock_id]['stock_id'].iloc[0])
                                cur.execute("""
                                    INSERT INTO transaction 
                                    (transaction_type, stock_id, supplier_id, quantity, unit_price, unit_cost, transaction_date, status)
                                    VALUES ('IN', %s, %s, %s, %s, %s, %s, %s)
                                """, (stock_id_val, supplier_id_val, q_v, up_v, uc_v, transaction_date, status))
                                if status == "COMPLETED":
                                    adjust_stock_quantity_cursor(cur, stock_id_val, q_v)
                                conn.commit()
                                cur.close()
                                if status == "COMPLETED":
                                    st.success("✅ Alış kaydedildi; stok güncellendi.")
                                else:
                                    st.success("✅ Alış kaydedildi (stok yalnızca «Tamamlandı» durumunda artar).")
                            except Exception as e:
                                conn.rollback()
                                st.error(friendly_db_error(e))
            else:
                st.warning("⚠️ Alış için önce tedarikçi ve ürün eklemeniz gerekir.")
        except Exception as e:
            st.error(friendly_db_error(e))
        finally:
            conn.close()

# ==================== REPORTS PAGE ====================
elif page == "📊 Raporlar":
    st.title("📊 Raporlar")
    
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
        ok_dr, dr_err = validate_date_range(date_from, date_to)
        if not ok_dr:
            st.error(dr_err)
        elif report_type == "Sales Report":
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
                  AND t.status <> 'CANCELLED'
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
                    AND t.status <> 'CANCELLED'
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
                    AND t.status <> 'CANCELLED'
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
                    SUM(CASE WHEN transaction_type = 'OUT' AND status <> 'CANCELLED' THEN quantity * unit_price ELSE 0 END) AS revenue,
                    SUM(CASE WHEN transaction_type = 'OUT' AND status <> 'CANCELLED' THEN quantity * unit_cost ELSE 0 END) AS cost,
                    SUM(CASE WHEN transaction_type = 'OUT' AND status <> 'CANCELLED' THEN (quantity * unit_price) - (quantity * unit_cost) ELSE 0 END) AS profit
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
        st.error(friendly_db_error(e))
    finally:
        conn.close()

# ==================== SEARCH & FILTER PAGE ====================
elif page == "🔍 Arama & Filtreleme":
    st.title("🔍 Arama & Filtreleme")
    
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
            if min_price > max_price:
                st.error("❌ Minimum fiyat, maksimum fiyattan büyük olamaz.")
                df = pd.DataFrame()
            else:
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
            ok_tr, tr_err = validate_date_range(date_from, date_to)
            if not ok_tr:
                st.error(tr_err)
                df = pd.DataFrame()
            else:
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
        st.error(friendly_db_error(e))
    finally:
        conn.close()
