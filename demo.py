#!/usr/bin/env python3
"""
Excel Reader uygulaması için demo script.
"""

from excel_reader import ExcelReader
import os


def demo():
    """Excel Reader uygulamasını demo eder."""
    print("Excel Reader Uygulaması Demo")
    print("=" * 40)
    
    # Excel okuyucu oluştur
    reader = ExcelReader()
    
    # Örnek dosyayı kontrol et
    sample_file = "ornek_veri.xlsx"
    if not os.path.exists(sample_file):
        print(f"Hata: {sample_file} bulunamadı!")
        print("Önce 'python create_sample.py' komutunu çalıştırın.")
        return
    
    # Dosyayı yükle
    print(f"\n1. {sample_file} dosyasını yüklüyorum...")
    if not reader.load_file(sample_file):
        return
    
    # Sayfa isimlerini göster
    print("\n2. Sayfa isimlerini listeliyorum:")
    sheets = reader.get_sheet_names()
    for i, sheet in enumerate(sheets, 1):
        print(f"   {i}. {sheet}")
    
    # Her sayfa için bilgileri göster
    print("\n3. Her sayfa için detaylı bilgiler:")
    for sheet in sheets:
        print(f"\n--- {sheet} Sayfası ---")
        reader.display_sheet_info(sheet)
        
        # CSV olarak kaydet
        csv_filename = f"{sheet.replace(' ', '_').lower()}.csv"
        if reader.save_to_csv(sheet, csv_filename):
            print(f"   ✓ {csv_filename} olarak kaydedildi")
    
    print("\n4. Demo tamamlandı!")
    print("   Oluşturulan CSV dosyaları:")
    for sheet in sheets:
        csv_filename = f"{sheet.replace(' ', '_').lower()}.csv"
        if os.path.exists(csv_filename):
            print(f"   - {csv_filename}")


if __name__ == "__main__":
    demo()