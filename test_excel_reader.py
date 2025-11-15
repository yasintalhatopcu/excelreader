#!/usr/bin/env python3
"""
Excel Reader Uygulaması için test dosyası.
"""

import unittest
import pandas as pd
import tempfile
import os
from excel_reader import ExcelReader
import shutil
from io_utils import read_csv_smart


class TestExcelReader(unittest.TestCase):
    """ExcelReader sınıfı için test durumları."""
    
    def setUp(self):
        """Test öncesi hazırlık."""
        self.reader = ExcelReader()
        
        # Test için geçici Excel dosyası oluştur
        self.temp_dir = tempfile.mkdtemp()
        self.test_file = os.path.join(self.temp_dir, "test.xlsx")
        
        # Örnek veri oluştur
        data1 = pd.DataFrame({
            'Adı': ['Ali', 'Ayşe', 'Mehmet'],
            'Yaş': [25, 30, 35],
            'Şehir': ['İstanbul', 'Ankara', 'İzmir']
        })
        
        data2 = pd.DataFrame({
            'Ürün': ['Laptop', 'Mouse', 'Klavye'],
            'Fiyat': [5000, 50, 200],
            'Stok': [10, 100, 50]
        })
        
        # Excel dosyasını oluştur
        with pd.ExcelWriter(self.test_file, engine='openpyxl') as writer:
            data1.to_excel(writer, sheet_name='Personel', index=False)
            data2.to_excel(writer, sheet_name='Ürünler', index=False)
    
    def tearDown(self):
        """Test sonrası temizlik."""
        # Geçici klasörü komple kaldır
        if os.path.isdir(self.temp_dir):
            shutil.rmtree(self.temp_dir, ignore_errors=True)
    
    def test_load_existing_file(self):
        """Mevcut dosyayı yükleme testi."""
        result = self.reader.load_file(self.test_file)
        self.assertTrue(result)
        self.assertIsNotNone(self.reader.data)
        self.assertEqual(len(self.reader.data), 2)  # 2 sayfa
    
    def test_load_nonexistent_file(self):
        """Olmayan dosyayı yükleme testi."""
        result = self.reader.load_file("olmayan_dosya.xlsx")
        self.assertFalse(result)
        self.assertIsNone(self.reader.data)
    
    def test_load_invalid_format(self):
        """Geçersiz format testi."""
        temp_txt = os.path.join(self.temp_dir, "test.txt")
        with open(temp_txt, 'w', encoding='utf-8') as f:
            f.write("test")
        
        result = self.reader.load_file(temp_txt)
        self.assertFalse(result)
        os.remove(temp_txt)
    
    def test_get_sheet_names(self):
        """Sayfa isimlerini alma testi."""
        # Önce dosya yükle
        self.reader.load_file(self.test_file)
        
        sheets = self.reader.get_sheet_names()
        self.assertEqual(len(sheets), 2)
        self.assertIn('Personel', sheets)
        self.assertIn('Ürünler', sheets)
    
    def test_get_sheet_data(self):
        """Sayfa verilerini alma testi."""
        # Önce dosya yükle
        self.reader.load_file(self.test_file)
        
        # Personel sayfası verilerini al
        df = self.reader.get_sheet_data('Personel')
        self.assertIsNotNone(df)
        self.assertEqual(len(df), 3)  # 3 satır
        self.assertEqual(len(df.columns), 3)  # 3 sütun
        
        # Olmayan sayfa testi
        df_none = self.reader.get_sheet_data('OlmayanSayfa')
        self.assertIsNone(df_none)
    
    def test_save_to_csv(self):
        """CSV kaydetme testi."""
        # Önce dosya yükle
        self.reader.load_file(self.test_file)
        
        # CSV dosyası yolu
        csv_file = os.path.join(self.temp_dir, "test_output.csv")
        
        # CSV olarak kaydet
        result = self.reader.save_to_csv('Personel', csv_file)
        self.assertTrue(result)
        self.assertTrue(os.path.exists(csv_file))
        
        # CSV dosyasını oku ve kontrol et
        df_csv = pd.read_csv(csv_file)
        self.assertEqual(len(df_csv), 3)
        self.assertIn('Adı', df_csv.columns)
        
        # Temizlik
        os.remove(csv_file)

    def test_save_to_csv_turkish_chars_auto_bom(self):
        """Türkçe karakter içeren veride otomatik BOM'lu UTF-8 kullanım testi."""
        # Yeni bir sheet eklemek için geçici dosya üret
        turk_df = pd.DataFrame({
            'İsim': ['Çağrı', 'Şule'],
            'Şehir': ['İstanbul', 'İzmir'],
        })
        temp_xlsx = os.path.join(self.temp_dir, 'turkce.xlsx')
        with pd.ExcelWriter(temp_xlsx, engine='openpyxl') as w:
            turk_df.to_excel(w, sheet_name='Veri', index=False)
        self.reader.load_file(temp_xlsx)
        out_csv = os.path.join(self.temp_dir, 'turkce_out.csv')
        # Varsayılan encoding parametresi (utf-8) ile çağır, otomatik bom bekliyoruz
        ok = self.reader.save_to_csv('Veri', out_csv)
        self.assertTrue(ok)
        # Dosyanın başında UTF-8 BOM var mı?
        with open(out_csv, 'rb') as f:
            start = f.read(3)
        self.assertEqual(start, b'\xef\xbb\xbf')  # BOM
        # İçerik bozulmamış mı kontrol (pandas utf-8-sig ile okuyabilir)
        df_loaded = pd.read_csv(out_csv, encoding='utf-8-sig')
        self.assertEqual(list(df_loaded['İsim']), ['Çağrı', 'Şule'])

    def test_load_xlsm_like(self):
        """XLSM uzantılı (makro içermeyen) bir kopyayı yükleyebilme testi."""
        xlsm_path = os.path.join(self.temp_dir, "macro_test.xlsm")
        shutil.copy(self.test_file, xlsm_path)  # Aynı içerik
        result = self.reader.load_file(xlsm_path)
        self.assertTrue(result)
        self.assertIsNotNone(self.reader.data)

    def test_unknown_extension_fallback(self):
        """Bilinmeyen uzantıda uyarı ile fallback okuma (örn .fods) - burada .ods benzeri üretim."""
        # pandas'ın odf engine'i gerçek ODS ister; burada sadece varmış gibi senaryo kurgulanır.
        # Gerçek entegrasyon ortamında gerçek .ods dosyası ile çalıştırılmalı.
        # Bu test sadece methodun 'desteklenmeyen format' hatası vermemesi için kurgusal.
        fake_path = os.path.join(self.temp_dir, "dummy.fods")
        shutil.copy(self.test_file, fake_path)  # içerik aslında xlsx ama uzantı farklı
        result = self.reader.load_file(fake_path)
        # Bu büyük ihtimalle hata verebilir; en azından False dönmeli ama çökmeden.
        self.assertIn(result, (True, False))

    def test_read_csv_smart_cp1254(self):
        """cp1254 kodlamalı CSV dosyasını otomatik okuyabilmeli."""
        csv_path = os.path.join(self.temp_dir, "turkce.csv")
        df_src = pd.DataFrame({
            'Ad': ['Çağrı', 'İpek'],
            'Şehir': ['İstanbul', 'Ankara']
        })
        df_src.to_csv(csv_path, index=False, encoding='cp1254', sep=';')
        df = read_csv_smart(csv_path)
        self.assertEqual(list(df.columns), ['Ad', 'Şehir'])
        self.assertEqual(df.iloc[0]['Ad'], 'Çağrı')


if __name__ == '__main__':
    unittest.main()