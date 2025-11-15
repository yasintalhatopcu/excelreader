#!/usr/bin/env python3
"""
Excel Reader Application

Bu uygulama Excel dosyalarını okumak ve analiz etmek için tasarlanmıştır.
Pandas ve openpyxl kütüphanelerini kullanır.
"""

import pandas as pd
from typing import Dict, List, Optional, Union, Tuple
import zipfile
from pathlib import Path
from datetime import datetime


class ExcelReader:
    """Excel dosyalarını okuma ve analiz etme sınıfı."""
    
    def __init__(self):
        """ExcelReader sınıfını başlat."""
        self.file_path: Optional[Path] = None
        self.data: Optional[Dict[str, pd.DataFrame]] = None
    
    def _detect_engine(self, suffix: str) -> Tuple[str, Dict[str, object]]:
        """Dosya uzantısına göre pandas read_excel için engine ve ekstra argümanları seç.

        Dönüş:
            (engine, kwargs)
        """
        s = suffix.lower()
        if s in ('.xlsx', '.xlsm'):
            return 'openpyxl', {}
        if s == '.xls':
            # xlrd 2.x sadece xls destekler (format=excel)
            return 'xlrd', {}
        if s == '.xlsb':
            return 'pyxlsb', {}
        if s in ('.ods', '.odf', '.odt', '.fods'):
            # ODF: Bazı durumlarda dosya aslında XLSX olup uzantı ODF olabilir.
            # İçerik-tabanlı bir kontrol ile doğru motoru seçmeye çalış.
            try:
                if self.file_path and zipfile.is_zipfile(self.file_path):
                    with zipfile.ZipFile(self.file_path, 'r') as zf:
                        names = set(zf.namelist())
                        # ODF arşivleri META-INF/manifest.xml içerir
                        has_odf_manifest = any(n.lower() == 'meta-inf/manifest.xml' for n in names)
                        # XLSX arşivleri xl/workbook.xml içerir
                        has_xlsx_marker = any(n.lower() == 'xl/workbook.xml' or n.lower().startswith('xl/') for n in names)
                        if has_xlsx_marker and not has_odf_manifest:
                            return 'openpyxl', {}
                        if has_odf_manifest:
                            return 'odf', {}
            except Exception:
                # İçerik kontrolü yapılamadı; uzantıya göre odf dene
                pass
            # Varsayılan: odf
            return 'odf', {}
        # Varsayılan deneme
        return 'auto', {}

    def load_file(self, file_path: Union[str, Path]) -> bool:
        """
        Excel dosyasını yükle.
        
        Args:
            file_path: Excel dosyasının yolu
            
        Returns:
            bool: Dosya başarıyla yüklenirse True, aksi halde False
        """
        try:
            self.file_path = Path(file_path)
            
            if not self.file_path.exists():
                print(f"Hata: Dosya bulunamadı: {self.file_path}")
                return False
                
            suffix = self.file_path.suffix.lower()
            engine, extra = self._detect_engine(suffix)
            if engine == 'auto':
                print(f"Uyarı: Denenmemiş format: {suffix}. Yine de okumaya çalışılıyor.")
            try:
                if engine == 'auto':
                    self.data = pd.read_excel(self.file_path, sheet_name=None)
                else:
                    self.data = pd.read_excel(self.file_path, sheet_name=None, engine=engine, **extra)
            except Exception as e:
                # Farklı engine'lerde farklı hata türleri (ör. KeyError, UnicodeError) gelebilir; hepsini güvenli şekilde yakala
                print(f"Hata: Dosya '{suffix}' formatında okunamadı: {e}")
                return False
            print(f"Dosya başarıyla yüklendi: {self.file_path.name}")
            print(f"Toplam sayfa sayısı: {len(self.data)}")
            
            return True
            
        except (OSError, ValueError, TypeError) as e:
            print(f"Dosya yüklenirken hata oluştu: {e}")
            return False
    
    def get_sheet_names(self) -> List[str]:
        """
        Excel dosyasındaki sayfa isimlerini getir.
        
        Returns:
            List[str]: Sayfa isimleri listesi
        """
        if self.data is None:
            return []
        return list(self.data.keys())
    
    def get_sheet_data(self, sheet_name: str) -> Optional[pd.DataFrame]:
        """
        Belirtilen sayfa verilerini getir.
        
        Args:
            sheet_name: Sayfa adı
            
        Returns:
            pd.DataFrame: Sayfa verileri veya None
        """
        if self.data is None or sheet_name not in self.data:
            return None
        return self.data[sheet_name]
    
    def display_sheet_info(self, sheet_name: str) -> None:
        """
        Sayfa hakkında bilgi göster.
        
        Args:
            sheet_name: Sayfa adı
        """
        df = self.get_sheet_data(sheet_name)
        if df is None:
            print(f"Sayfa bulunamadı: {sheet_name}")
            return
        
        print(f"\n=== {sheet_name} Sayfa Bilgileri ===")
        print(f"Satır sayısı: {len(df)}")
        print(f"Sütun sayısı: {len(df.columns)}")
        print(f"Sütun adları: {', '.join(df.columns)}")
        
        # İlk 5 satırı göster
        print("\nİlk 5 satır:")
        print(df.head())
        
        # Veri türleri
        print("\nVeri türleri:")
        print(df.dtypes)
    
    def save_to_csv(self, sheet_name: str, output_path: Optional[str] = None, *, sep: str = ',', encoding: str = 'utf-8') -> bool:
        """
        Sayfa verilerini CSV dosyası olarak kaydet.
        
        Args:
            sheet_name: Sayfa adı
            output_path: Çıktı dosyası yolu (isteğe bağlı)
            sep: Alan ayracı (varsayılan ',')
            encoding: Dosya kodlaması (varsayılan 'utf-8')
            
        Returns:
            bool: Kayıt başarılıysa True
        """
        df = self.get_sheet_data(sheet_name)
        if df is None:
            print(f"Sayfa bulunamadı: {sheet_name}")
            return False
        
        if output_path is None:
            # Varsayılan dosya adı: sayfa adına tarih damgası ekle
            ts = datetime.now().strftime("%Y%m%d_%H%M")
            output_path = f"{sheet_name}_{ts}.csv"
        
        # Türkçe karakterleri Excel'de bozmayacak şekilde kodlama seçimi
        # Eğer kullanıcı özel bir encoding vermediyse (utf-8 varsayılanı),
        # veri içinde ASCII dışı karakterler varsa BOM'lu UTF-8'e yükselt.
        def _has_non_ascii(frame: pd.DataFrame) -> bool:
            try:
                # Sadece object/string kolonlarda hızlı tarama (ilk 100 satır)
                sample = frame.select_dtypes(include=["object"]).head(100)
                if sample.empty:
                    return False
                for col in sample.columns:
                    s = sample[col].astype(str)
                    # Her hücrede ASCII dışı karakter kontrolü
                    if s.apply(lambda x: any(ord(ch) > 127 for ch in x)).any():
                        return True
                return False
            except (AttributeError, TypeError, ValueError):
                # Güvenli tarafta kal: herhangi bir hatada değiştirme yapma
                return False

        enc = encoding
        if (encoding or "").lower() in ('utf-8','utf8') and _has_non_ascii(df):
            # Excel (Windows/TR) uyumluluğu için BOM ekle
            enc = 'utf-8-sig'

        try:
            # Ayıracı değiştirmeden, talep edildiği gibi yaz (geriye uyumluluk)
            df.to_csv(output_path, index=False, encoding=enc, sep=sep)
            print(f"Veri CSV dosyası olarak kaydedildi: {output_path}")
            return True
        except (OSError, ValueError, UnicodeEncodeError) as e:
            print(f"CSV kayıt hatası: {e}")
            return False


def main():
    """Ana uygulama fonksiyonu."""
    print("Excel Okuyucu Uygulaması")
    print("=" * 30)
    
    reader = ExcelReader()
    
    while True:
        print("\nSeçenekler:")
        print("1. Excel dosyası yükle")
        print("2. Sayfa isimlerini görüntüle")
        print("3. Sayfa bilgilerini görüntüle")
        print("4. CSV olarak kaydet")
        print("5. Çıkış")
        print("6. Müşteri listesi analiz et")
        print("7. Desteklenen formatları göster")
        
        choice = input("\nSeçiminizi yapın (1-7): ").strip()
        
        if choice == "1":
            file_path = input("Excel dosyası yolu: ").strip()
            reader.load_file(file_path)
            
        elif choice == "2":
            sheets = reader.get_sheet_names()
            if sheets:
                print("\nSayfalar:")
                for i, sheet in enumerate(sheets, 1):
                    print(f"{i}. {sheet}")
            else:
                print("Henüz dosya yüklenmemiş.")
                
        elif choice == "3":
            sheets = reader.get_sheet_names()
            if not sheets:
                print("Henüz dosya yüklenmemiş.")
                continue
                
            print("\nSayfalar:")
            for i, sheet in enumerate(sheets, 1):
                print(f"{i}. {sheet}")
            
            try:
                sheet_index = int(input("Sayfa numarası: ")) - 1
                if 0 <= sheet_index < len(sheets):
                    reader.display_sheet_info(sheets[sheet_index])
                else:
                    print("Geçersiz sayfa numarası.")
            except ValueError:
                print("Lütfen geçerli bir numara girin.")
                
        elif choice == "4":
            sheets = reader.get_sheet_names()
            if not sheets:
                print("Henüz dosya yüklenmemiş.")
                continue
                
            print("\nSayfalar:")
            for i, sheet in enumerate(sheets, 1):
                print(f"{i}. {sheet}")
            
            try:
                sheet_index = int(input("Sayfa numarası: ")) - 1
                if 0 <= sheet_index < len(sheets):
                    output_path = input("Çıktı dosyası adı (boş bırakabilirsiniz): ").strip()
                    if not output_path:
                        output_path = None
                    excel_compat = input("Excel (TR) uyumlu CSV yazılsın mı? (UTF-8 BOM + ';') (E/h): ").strip().lower() in ("e","evet","y")
                    if excel_compat:
                        reader.save_to_csv(sheets[sheet_index], output_path, sep=';', encoding='utf-8-sig')
                    else:
                        reader.save_to_csv(sheets[sheet_index], output_path)
                else:
                    print("Geçersiz sayfa numarası.")
            except ValueError:
                print("Lütfen geçerli bir numara girin.")
                
        elif choice == "5":
            print("Çıkış yapılıyor...")
            break
        elif choice == "7":
            print("\nDesteklenen formatlar: .xlsx, .xlsm, .xls, .xlsb, .ods, .odf, .odt, .fods")
            print("Gerekli paketler: openpyxl, xlrd, pyxlsb, odfpy")
            
        else:
            print("Geçersiz seçim. Lütfen 1-7 arası bir sayı girin.")

        if choice == "6":
            try:
                from marketing_analyzer import analyze_customers, export_reports_md, export_reports_csv, filter_reports
            except ImportError:
                print("Analiz modülü yüklenemedi. Lütfen 'marketing_analyzer.py' dosyasını kontrol edin.")
                continue

            file_path = input("Müşteri listesi dosyası (CSV/XLSX): ").strip()
            if not file_path:
                print("Dosya yolu gerekli.")
                continue

            try:
                if file_path.lower().endswith((".xlsx", ".xls", ".xlsm", ".xlsb", ".ods", ".odf", ".odt", ".fods")):
                    df = pd.read_excel(file_path)
                else:
                    from io_utils import read_csv_smart
                    df = read_csv_smart(file_path)
            except (FileNotFoundError, OSError, ValueError, UnicodeDecodeError, ImportError) as e:
                print(f"Dosya okunamadı: {e}")
                continue

            web_ans = input("Website analizi yapılsın mı? (E/h): ").strip().lower()
            web_analysis = web_ans in ("e", "evet", "y")

            # Opsiyonel limitler
            try:
                mk_inp = input("Kısa anahtar kelime sayısı [15]: ").strip()
                ml_inp = input("Uzun kuyruk sayısı [10]: ").strip()
                max_kw = int(mk_inp) if mk_inp else 15
                max_lt = int(ml_inp) if ml_inp else 10
            except ValueError:
                print("Geçersiz sayı girdiniz, varsayılan değerler kullanılacak.")
                max_kw, max_lt = 15, 10

            reports = analyze_customers(
                df, web_analysis=web_analysis, max_keywords=max_kw, max_long_tail=max_lt
            )

            # İsteğe bağlı filtreler
            try:
                use_filters = input("Filtre uygulansın mı? (E/h) ").strip().lower() in ("e", "evet", "y")
            except (EOFError, KeyboardInterrupt):
                use_filters = False
            if use_filters:
                name_contains = input("İsimde geçen ifade (boş: yok): ").strip() or None
                industry_contains = input("Sektörde geçen ifade (boş: yok): ").strip() or None
                pros_contains = input("Artılarda geçen ifade (boş: yok): ").strip() or None
                cons_contains = input("Eksilerde geçen ifade (boş: yok): ").strip() or None
                has_website_inp = input("Sadece web sitesi olanları dahil et? (E/h/boş:any): ").strip().lower()
                if has_website_inp in ("e", "evet", "y"):
                    has_website = True
                elif has_website_inp in ("h", "hayır", "hayir", "n"):
                    has_website = False
                else:
                    has_website = None
                include_kw = input("Dahil edilecek anahtar kelimeler (virgülle, boş: yok): ").strip()
                exclude_kw = input("Hariç tutulacak anahtar kelimeler (virgülle, boş: yok): ").strip()
                try:
                    min_kw_inp = input("En az kısa anahtar kelime sayısı (boş: yok): ").strip()
                    min_keywords = int(min_kw_inp) if min_kw_inp else None
                except ValueError:
                    print("Geçersiz sayı, minimum anahtar kelime eşiği uygulanmayacak.")
                    min_keywords = None

                def _split_csv(s: str) -> List[str]:
                    return [x.strip() for x in s.split(',') if x.strip()]

                reports = filter_reports(
                    reports,
                    name_contains=name_contains,
                    industry_contains=industry_contains,
                    pros_contains=pros_contains,
                    cons_contains=cons_contains,
                    has_website=has_website,
                    include_keywords=_split_csv(include_kw) if include_kw else None,
                    exclude_keywords=_split_csv(exclude_kw) if exclude_kw else None,
                    min_keywords=min_keywords,
                )
            # Rapor dosya adlarını tarih damgasıyla oluştur
            ts = datetime.now().strftime("%Y%m%d_%H%M")
            md_path = f"marketing_report_{ts}.md"
            csv_path = f"marketing_report_{ts}.csv"
            xlsx_path = f"marketing_report_{ts}.xlsx"

            export_reports_md(reports, md_path)
            export_reports_csv(reports, csv_path)
            try:
                from marketing_analyzer import export_reports_excel
                export_reports_excel(reports, xlsx_path)
                print(f"Analiz tamamlandı. Çıktılar: {md_path}, {csv_path}, {xlsx_path}")
            except (OSError, ValueError) as e:
                print(f"Excel raporu oluşturulamadı: {e}")


if __name__ == "__main__":
    main()