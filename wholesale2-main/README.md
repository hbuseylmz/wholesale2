# Wholesale Management System

PostgreSQL tabanlı toptan satış yönetim sistemi. Streamlit ile modern bir web arayüzü sunar.

## Özellikler

- 📦 **Stok Görüntüleme**: Mevcut stok durumunu görüntüleme
- ⚠️ **Düşük Stok Uyarıları**: Minimum stok seviyesinin altındaki ürünleri tespit etme
- 💰 **Aylık Kar Analizi**: Aylık bazda kar/zarar hesaplama
- 📈 **Envanter Değeri**: Toplam envanter değerini görüntüleme
- 📋 **İşlem Geçmişi**: Son işlemleri görüntüleme

## Kurulum

### 1. Gereksinimler

- Python 3.7+
- PostgreSQL 12+

### 2. Bağımlılıkları Yükle

```bash
pip install -r requirements.txt
```

### 3. Veritabanı Yapılandırması

`db_config.py.example` dosyasını `db_config.py` olarak kopyalayın ve PostgreSQL bağlantı bilgilerinizi güncelleyin:

```bash
cp db_config.py.example db_config.py
```

Ardından `db_config.py` dosyasını düzenleyin:

```python
DB_CONFIG = {
    "host": "localhost",
    "database": "wholesale_db",   
    "user": "postgres",
    "password": "your_password_here",
    "port": 5432
}
```

**Not:** `db_config.py` dosyası `.gitignore` içinde olduğu için GitHub'a yüklenmeyecektir. Bu sayede şifreleriniz güvende kalır.

### 4. Veritabanını Başlat

Veritabanı tablolarını oluşturmak ve örnek verileri eklemek için:

```bash
python init_db.py
```

Bu komut:
- `stock` ve `transactions` tablolarını oluşturur
- Örnek stok verileri ekler
- Örnek işlem kayıtları oluşturur

### 5. Uygulamayı Çalıştır

```bash
streamlit run interface.py
```

Tarayıcınızda otomatik olarak açılacaktır (genellikle `http://localhost:8501`).

## Veritabanı Yapısı

### stock Tablosu
- `stock_id`: Benzersiz stok ID (Primary Key)
- `name`: Ürün adı
- `quantity`: Mevcut miktar
- `min_quantity`: Minimum stok seviyesi
- `unit_cost`: Birim maliyet
- `created_at`: Oluşturulma tarihi

### transactions Tablosu
- `transaction_id`: Benzersiz işlem ID (Primary Key)
- `stock_id`: Stok ID (Foreign Key)
- `transaction_type`: İşlem tipi ('IN' veya 'OUT')
- `quantity`: İşlem miktarı
- `unit_price`: Birim satış fiyatı
- `unit_cost`: Birim maliyet
- `transaction_date`: İşlem tarihi
- `notes`: Notlar

## Kullanım

1. **Stok Görüntüleme**: "📦 View Stock" butonuna tıklayarak mevcut stok durumunu görüntüleyin.

2. **Düşük Stok Uyarıları**: "⚠️ Low Stock Alert" butonuna tıklayarak minimum seviyenin altındaki ürünleri görüntüleyin.

3. **Aylık Kar Analizi**: "💰 Monthly Profit" butonuna tıklayarak aylık kar/zarar analizini görüntüleyin.

4. **Envanter Değeri**: "📈 Total Inventory Value" butonuna tıklayarak toplam envanter değerini görüntüleyin.

5. **Son İşlemler**: "📋 Recent Transactions" butonuna tıklayarak son 10 işlemi görüntüleyin.

## Dosya Yapısı

```
dbms/
├── db_config.py.example  # Veritabanı bağlantı ayarları örneği
├── db.py                 # Veritabanı bağlantı fonksiyonu
├── init_db.py            # Veritabanı başlatma scripti
├── interface.py          # Streamlit arayüzü
├── requirements.txt      # Python bağımlılıkları
├── .gitignore           # Git ignore dosyası
└── README.md            # Bu dosya
```

## Notlar

- İlk çalıştırmadan önce `init_db.py` scriptini çalıştırmayı unutmayın.
- Veritabanı bağlantı bilgilerinizi `db_config.py` dosyasında güncelleyin.
- Production ortamında şifreleri güvenli bir şekilde saklayın (environment variables kullanın).

## Lisans

Bu proje eğitim amaçlıdır.

