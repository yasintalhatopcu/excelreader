#!/usr/bin/env python3
"""
Excel Reader uygulaması için örnek Excel dosyası oluşturma scripti.
"""

import pandas as pd
from datetime import datetime, timedelta
import random


def create_sample_excel():
    """Örnek Excel dosyası oluşturur."""
    
    # Personel verileri
    personel_data = {
        'ID': range(1, 21),
        'Ad': [
            'Ahmet', 'Ayşe', 'Mehmet', 'Fatma', 'Ali', 'Zeynep', 'Mustafa', 'Elif',
            'Osman', 'Seda', 'Emre', 'Sevgi', 'Burak', 'Gamze', 'Cem', 'Özge',
            'Serkan', 'Deniz', 'Kemal', 'Aslı'
        ],
        'Soyad': [
            'Yılmaz', 'Kaya', 'Demir', 'Çelik', 'Arslan', 'Doğan', 'Kurt', 'Özkan',
            'Şahin', 'Aksoy', 'Aydın', 'Öztürk', 'Kılıç', 'Erdoğan', 'Koç', 'Güneş',
            'Polat', 'Karaca', 'Çetin', 'Bulut'
        ],
        'Departman': [
            'IT', 'İK', 'Satış', 'Muhasebe', 'IT', 'Pazarlama', 'Satış', 'IT',
            'İK', 'Muhasebe', 'Pazarlama', 'Satış', 'IT', 'İK', 'Muhasebe', 'Pazarlama',
            'Satış', 'IT', 'İK', 'Muhasebe'
        ],
        'Maaş': [random.randint(5000, 15000) for _ in range(20)],
        'İşe Giriş Tarihi': [
            datetime(2020, 1, 1) + timedelta(days=random.randint(0, 1460))
            for _ in range(20)
        ]
    }
    
    # Satış verileri
    ürün_listesi = ['Laptop', 'Mouse', 'Klavye', 'Monitor', 'Hoparlör']
    satış_data = {
        'Tarih': [datetime(2024, 1, 1) + timedelta(days=i*7) for i in range(52)],
        'Ürün': [ürün_listesi[random.randint(0, 4)] for _ in range(52)],
        'Miktar': [random.randint(1, 50) for _ in range(52)],
        'Birim Fiyat': [random.randint(50, 8000) for _ in range(52)],
        'Toplam': [0] * 52  # Hesaplanacak
    }
    
    # Toplam tutarını hesapla
    for i in range(52):
        satış_data['Toplam'][i] = satış_data['Miktar'][i] * satış_data['Birim Fiyat'][i]
    
    # Ürün stok verileri
    stok_data = {
        'Ürün Kodu': ['LT001', 'MS002', 'KB003', 'MN004', 'SP005', 'WB006', 'HD007', 'PR008'],
        'Ürün Adı': ['Laptop', 'Mouse', 'Klavye', 'Monitor', 'Hoparlör', 'Webcam', 'Hard Disk', 'Yazıcı'],
        'Kategori': ['Bilgisayar', 'Aksesuar', 'Aksesuar', 'Aksesuar', 'Aksesuar', 'Aksesuar', 'Depolama', 'Çıktı'],
        'Mevcut Stok': [random.randint(0, 100) for _ in range(8)],
        'Minimum Stok': [10, 50, 30, 15, 25, 20, 40, 8],
        'Birim Fiyat': [8000, 150, 300, 2500, 800, 400, 500, 1200],
        'Tedarikçi': ['TeknoA', 'AksesuarB', 'AksesuarB', 'EkranC', 'SesD', 'GörüntüE', 'DepolamaF', 'OfisG']
    }
    
    # Stok durumu sütunu ekle
    stok_data['Durum'] = []
    for i in range(len(stok_data['Ürün Kodu'])):
        if stok_data['Mevcut Stok'][i] <= stok_data['Minimum Stok'][i]:
            stok_data['Durum'].append('Kritik')
        elif stok_data['Mevcut Stok'][i] <= stok_data['Minimum Stok'][i] * 2:
            stok_data['Durum'].append('Düşük')
        else:
            stok_data['Durum'].append('Normal')
    
    # DataFrame'leri oluştur
    df_personel = pd.DataFrame(personel_data)
    df_satış = pd.DataFrame(satış_data)
    df_stok = pd.DataFrame(stok_data)
    
    # Excel dosyasını oluştur
    with pd.ExcelWriter('ornek_veri.xlsx', engine='openpyxl') as writer:
        df_personel.to_excel(writer, sheet_name='Personel', index=False)
        df_satış.to_excel(writer, sheet_name='Satış Verileri', index=False)
        df_stok.to_excel(writer, sheet_name='Stok Durumu', index=False)
    
    print("Örnek Excel dosyası 'ornek_veri.xlsx' oluşturuldu!")
    print("Sayfalar:")
    print("- Personel: Çalışan bilgileri (20 kayıt)")
    print("- Satış Verileri: Haftalık satış verileri (52 hafta)")
    print("- Stok Durumu: Ürün stok bilgileri (8 ürün)")


if __name__ == "__main__":
    create_sample_excel()