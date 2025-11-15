# Excel Reader Application

Bu Python uygulaması Excel dosyalarını okuma ve analiz etme amacıyla geliştirilmiştir. Pandas ve openpyxl kütüphanelerini kullanarak Excel dosyalarının içeriğini görüntüler, analiz eder ve CSV formatında dışa aktarabilir.

## Özellikler

- Excel dosyalarını (.xlsx, .xls) yükleme
- Çoklu sayfa desteği
- Sayfa bilgilerini görüntüleme (satır/sütun sayısı, sütun adları, veri türleri)
- İlk 5 satırı önizleme
- CSV formatında dışa aktarma
- Hata yönetimi ve kullanıcı dostu arayüz
- Müşteri listesi dijital pazarlama analizi (artılar/eksiler + opsiyonel temel SEO denetimi)
 - Derin analiz (offline) ve canlı veri sağlayıcıları (Wayback, RSS, YouTube, Twitter/X, Google Places)

## Gereksinimler

- Python 3.7 veya üzeri
- pandas (>=2.0.0)
- openpyxl (>=3.1.0)
- xlrd (>=2.0.1)

## Kurulum

1. Projeyi klonlayın veya indirin
2. Gerekli paketleri yükleyin:

```bash
pip install -r requirements.txt
```

## Kullanım

### Grafik Arayüz (GUI)

Tkinter tabanlı arayüzü başlatmak için:

```bash
python excel_gui.py
```

Başlıca özellikler:
- Excel dosyası yükle, sayfaları listele ve önizle (ilk 100 satır)
- Seçili sayfayı CSV olarak dışa aktar
- Müşteri listesi analizi: web analizi seçeneği ve anahtar kelime limitleri ile MD/CSV/XLSX raporu üretir

### Hızlı Başlangıç (Demo)

Uygulamayı demo modda çalıştırmak için:

```bash
python demo.py
```

### İnteraktif Mod

Uygulamayı etkileşimli modda çalıştırmak için:

```bash
python excel_reader.py
```

### Örnek Excel Dosyası Oluşturma

Test için örnek Excel dosyası oluşturmak için:

```bash
python create_sample.py
```

### Testleri Çalıştırma

Unit testleri çalıştırmak için:

```bash
python -m unittest test_excel_reader.py -v
```

### Menü Seçenekleri

1. **Excel dosyası yükle**: Excel dosyasının yolunu belirterek dosyayı yükleyin
2. **Sayfa isimlerini görüntüle**: Yüklenen Excel dosyasındaki tüm sayfa isimlerini listeleyin
3. **Sayfa bilgilerini görüntüle**: Seçilen sayfanın detaylı bilgilerini görün
4. **CSV olarak kaydet**: Seçilen sayfayı CSV formatında kaydedin
5. **Çıkış**: Uygulamadan çıkın
 6. **Müşteri listesi analiz et**: `musteri_listesi.csv` gibi bir dosya üzerinden pazarlama analizi yapar

## Örnek Kullanım

```python
from excel_reader import ExcelReader

# Excel okuyucu oluştur
reader = ExcelReader()

# Dosya yükle
if reader.load_file("ornek.xlsx"):
    # Sayfa isimlerini al
    sheets = reader.get_sheet_names()
    print("Sayfalar:", sheets)
    
    # İlk sayfanın bilgilerini göster
    if sheets:
        reader.display_sheet_info(sheets[0])
        
        # CSV olarak kaydet
        reader.save_to_csv(sheets[0], "cikti.csv")
```

## Müşteri Analizi Özelliği

### Örnek müşteri dosyası

`musteri_listesi.csv` örnek format:

```
Müşteri Adı,Sektör,Website
Akdeniz Mobilya,Perakende Mobilya,akdenizmobilya.com
TeknoPlus Yazılım,Yazılım & SaaS,https://www.teknoplus.io
Anadolu İnşaat,İnşaat,anadoluinsaat.com.tr
Doğa Organik Gıda,E-Ticaret,dogaorganik.com
Mavi Deniz Turizm,Turizm,mavideniztur.com
```

### CLI ile analiz

```
python analyze_customers.py --input musteri_listesi.csv --web false --out-md marketing_report.md --out-csv marketing_report.csv --out-xlsx marketing_report.xlsx
```

`--web true` derseniz temel website meta/SEO kontrolleri yapılır (requests & bs4 gerekir).

### AI ile zenginleştirme (opsiyonel)

- CLI: `--ai true` verildiğinde, mevcut artı/eksi ve anahtar kelimeler küçük bir LLM çağrısı ile zenginleştirilir. API anahtarı olarak `OPENAI_API_KEY` ortam değişkeni veya `--ai-key` parametresi kullanılır.
- GUI: "AI ile zenginleştir (OPENAI_API_KEY)" kutucuğunu işaretleyebilirsiniz. Ortam değişkeni yoksa otomatik olarak devre dışı kalır.
- Güvenli çalışma: Servis veya anahtar yoksa analiz normal (heuristic) şekilde devam eder.

### Sosyal medya analizi (opsiyonel)

- CSV/XLSX dosyanızda aşağıdaki sütunlardan biri veya birkaçı varsa otomatik tanınır:
    - Instagram, Twitter/X, Facebook, LinkedIn, YouTube, TikTok (çeşitli yazım varyasyonları desteklenir)
- CLI: `--social true` ile etkinleştirin. Örnek:
    - `python analyze_customers.py --input musteri_listesi.csv --social true`
- GUI: “Sosyal medya analizi yap” kutucuğunu işaretleyin.
- Çıktılar:
    - Summary sayfasında `social_platforms` kolonu (müşteri başına bulunan platform listesi)
    - Social sayfasında satır bazlı özet: name, platform, url, reachable, title, notes
- `marketing_report.csv`: Ayrıntılı tablosal özet (tüm alanlar)
- `marketing_report_simple.csv`: Sadeleştirilmiş hızlı özet (name, industry, website, reachable, ilk 5 keyword, uzun kuyruk sayısı, sosyal platform listesi)
- `marketing_report.xlsx`: Excel raporu artık daha anlaşılır çoklu sayfa içerir:
    - Overview: temel metrikler (toplam kayıt, website'i olan, erişilebilir site sayısı, sosyal profili olan, ortalama kısa keyword sayısı)
    - Summary: müşteri bazında özet (başlıklar kalın, otomatik filtre ve sabitlenmiş üst satır)
    - Details: artı / eksi / uzun kuyruk maddeleri satır bazında
    - Social: (sosyal analiz açıksa) platform bazlı özet
    - AppliedFilters: çalıştırma parametreleri ve meta bilgiler (oluşturulma zamanı, orijinal/filtrelenmiş kayıt sayısı, web/AI seçenekleri, no_filters modu)
        - `python analyze_customers.py --input musteri_listesi.csv --discover true --social true`
    - GUI: "İsimden online keşif (site/sosyal)" kutucuğunu işaretleyin. Sosyal sonuçları görmek için aynı anda "Sosyal medya analizi yap" kutusunu açmanız önerilir.
    - Çalışma Mantığı:
        1. İsim normalize edilir (Türkçe karakterler sadeleştirilir, boşluk ve özel karakterler temizlenir).
        2. Domain adayları oluşturulur (ör: akdenizmobilya.com, akdenizmobilya.com.tr, vb.) ve hızlı HEAD isteği ile ilk erişilebilir olan seçilir.
        3. Sosyal platformlar için tahmini handle (`isim` sadeleştirilmiş) kullanılarak profil URL’lerine HEAD isteği atılır; 200/3xx dönerse dahil edilir.
    - Sınırlamalar:
        - Dışa dönük arama motoru scraping yapılmaz (ToS uyumu). İsteğe göre ileride resmi API anahtarları (SERPAPI_KEY / BING_SEARCH_KEY) ile doğruluk artırılabilir.
        - Yanlış pozitifler mümkündür; sonuçlar öneri/ilk taslak niteliğindedir.
    - Excel Çıktısı:
        - Summary: `social_platforms` alanında keşfedilen platformlar görünebilir.
        - Social sheet: keşfedilen platformlar satır bazında listelenir.
        - AppliedFilters: `discover_online` anahtarı True/False olarak yer alır.

### Canlı veri sağlayıcıları ve API anahtarları (opsiyonel)

GUI içinde Araçlar > API Anahtarları menüsünden anahtarlarınızı girip kaydedebilirsiniz. Bu anahtarlar sadece yerel `settings.json` dosyanıza yazılır ve oturumda ortam değişkeni olarak da ayarlanır.

Gereken ortam değişkenleri:

- YOUTUBE_API_KEY: Google Cloud Console > YouTube Data API v3 etkinleştir; API Key oluştur.
- X_BEARER_TOKEN (veya TWITTER_BEARER_TOKEN): Twitter/X Developer Portal > Project/App > Bearer Token.
- GOOGLE_PLACES_API_KEY: Google Cloud Console > Places API etkinleştir; API Key oluştur.

Anahtarlar olmadan da Wayback ve RSS işlevleri çalışır. Anahtar verdiğinizde:

- YouTube: Basit arama ile video sayısı ve ilk öğeler (başlık/kanal/tarih)
- Twitter/X: Recent Search v2 ile son tweet sayısı (sadece adet)
- Google Places: Text Search ile rating ve toplam yorum sayısı

Notlar ve güvenlik:
- Anahtarlarınızı paylaşımlı repo/versiyon kontrolüne eklemeyin. `settings.json` sadece yerel kullanım içindir.
- İş ağı politikalarına uygun şekilde anahtarları kısıtlayın (IP/HTTP referrer vb.).

### Çıktılar

- `marketing_report.md`: Markdown rapor (her müşteri için artılar/eksiler + varsa site analizi)
- `marketing_report.csv`: Tablosal özet
- `marketing_report.xlsx`: Excel raporu iki sayfa içerir:
    - Summary: müşteri bazında özet
    - Details: artı/eksi/uzun kuyruk maddeleri satır bazında
    - AppliedFilters: çalıştırma parametreleri ve meta bilgiler (oluşturulma zamanı, orijinal/filtrelenmiş kayıt sayısı, web/AI seçenekleri)
    - Social: (sosyal analiz açıksa) platform bazlı özet

### Ana menü üzerinden analiz

`excel_reader.py` çalışırken menüde 6 seçeneğini girerek müşteri liste analizi yapabilirsiniz.

### Raporlarda filtreleme (yeni)

CLI aracına filtre parametreleri eklendi. Örnekler:

```
python analyze_customers.py --input musteri_listesi.csv \
    --name-contains "Mobilya" \
    --industry-contains yazılım \
    --pros-contains "SEO" \
    --cons-contains "sektör" \
    --has-website yes \
    --include-keywords "yazılım, ticaret" \
    --exclude-keywords "inşaat" \
    --min-keywords 5
```

Notlar:
- `--has-website`: any | yes | no
- `--include-keywords` ve `--exclude-keywords`: virgülle ayrılmış kelimeler; kısa veya uzun kuyrukta alt string eşleşmesi yapılır.
- Filtre verilmezse tüm kayıtlar rapora dahil edilir.

İnteraktif menü (seçenek 6) akışında da filtreleri uygulama seçeneği ile temel filtreler girilebilir.
```

### Otomatik filtre önerisi (yeni)

- GUI: Filtreler bölümünde "Otomatik filtre öner (dosyadan)" seçeneği ile dosya içeriğine bakıp önerilen filtreler otomatik doldurulur (Website: Evet/Hayır/Herhangi, Sektör içerir: en sık token, Anahtar kelimeler: önerilen tokenlar, Min. kısa keyword: 3). İsterseniz düzenleyip çalıştırabilirsiniz.
- CLI: `--auto-filters true` verildiğinde, kullanıcı bazı filtreleri belirtmemişse sistem dosyadan önerilenleri uygular.
- Excel raporlarında "AppliedFilters" sayfasında hangi filtrelerle çalışıldığı kayıt altına alınır.
    - AppliedFilters içinde ayrıca oluşturulma zamanı, orijinal kayıt sayısı ve filtre sonrası kayıt sayısı gibi meta bilgiler de yer alır.

## CSV hakkında not (Excel uyumu ve UTF-8 hataları)

CSV dışa aktarma ve içe aktarma süreçleri Excel ile tam uyumlu olacak şekilde iyileştirildi.

### Dışa aktarma (CSV → Excel'de sorunsuz açılır)

- GUI ve interaktif menüde CSV dışa aktarırken "Excel uyumlu CSV" seçeneğini tercih edebilirsiniz.
- Bu modda dosya şu şekilde kaydedilir:
    - UTF-8 BOM ile (Excel Türkçe sürümlerde karakter bozulmasını önler)
    - Ayracı noktalı virgül `;` olarak (TR yerellerinde Excel'in varsayılanı)
- Pazarlama raporu CSV çıktıları da varsayılan olarak bu modda üretilir.

### İçe aktarma (CSV okuma)

CSV okurken uygulama `read_csv_smart` fonksiyonunu kullanır ve aşağıdaki denemeleri otomatik yapar:

- Kodlamalar: `utf-8`, `utf-8-sig`, `cp1254`, `iso-8859-9`, `latin1`
- Ayraçlar: otomatik (Python engine ile), `,`, `;`, `\t`

Bu sayede hem UTF-8 çözümlenemedi hataları (UnicodeDecodeError) hem de sütunların yanlış ayrılması sorunları büyük ölçüde engellenir. Örneğin noktalı virgülle ayrılmış ve `cp1254` kodlamalı müşteri listeleri sorunsuz okunur.

### Türkçe karakter desteği (otomatik BOM)

`save_to_csv` fonksiyonu UTF-8 içinde Türkçe (ASCII dışı) karakterler tespit ederse encoding'i otomatik olarak `utf-8-sig` (BOM'lu) biçimine yükseltir. Böylece Windows/Excel Türkçe sürümlerinde karakter bozulması yaşanmaz.

Pazarlama raporu CSV'leri (`marketing_report.csv`, `marketing_report_simple.csv`) varsayılan olarak BOM'lu UTF-8 ile üretilir.

İpucu: Excel'den CSV kaydederken TR yerelde noktalı virgül ayracı üretilmesi normaldir; uygulama bunu otomatik algılar. Daha zengin biçimlendirme için Excel raporu olarak `XLSX` çıktısını tercih edebilirsiniz.

## Hata Yönetimi

Uygulama aşağıdaki durumlarda uygun hata mesajları verir:
- Dosya bulunamadığında
- Desteklenmeyen dosya formatında
- Dosya okuma hatalarında
- CSV kaydetme hatalarında

## Desteklenen Formatlar

Aşağıdaki tabloda desteklenen uzantılar ve kullanılan motorlar listelenmiştir:

| Uzantı | Motor | Not |
|--------|-------|-----|
| .xlsx / .xlsm | openpyxl | Modern Office XML |
| .xls | xlrd | Eski ikili format |
| .xlsb | pyxlsb | İkili Workbook (daha hızlı açılış) |
| .ods / .odf / .odt / .fods | odf | LibreOffice / OpenDocument |
| .csv | (pandas) | Düz metin |

Ek paket gereksinimleri: `pyxlsb`, `odfpy` (requirements.txt içinde).

Desteklenen formatları komut satırı uygulamasında görmek için menüde 7 seçeneğini kullanabilirsiniz.

## Proje Dosyaları

- `excel_reader.py`: Ana uygulama dosyası
- `demo.py`: Hızlı demo scripti
- `create_sample.py`: Örnek Excel dosyası oluşturucu
- `test_excel_reader.py`: Unit testler
- `requirements.txt`: Python paket gereksinimleri
- `ornek_veri.xlsx`: Örnek Excel dosyası (create_sample.py ile oluşturulur)

## VS Code Görevleri

Proje VS Code görevleri ile gelir:
- **Excel Reader Uygulaması Çalıştır**: Ana uygulamayı başlatır
- **Örnek Excel Dosyası Oluştur**: Test için örnek dosya oluşturur
- **Testleri Çalıştır**: Unit testleri çalıştırır

Görevleri çalıştırmak için VS Code'da `Ctrl+Shift+P` tuşuna basın ve "Tasks: Run Task" seçin.

## YouTube Özeti ve DOCX Çıktısı (Yeni)

GUI içinde "YouTube Videolarını Özetle" ile JSON/XLSX/DOCX çıktılar üretilir. DOCX dosyası özet metinlere ek olarak videolardan küçük önizleme görselleri (thumbnail) içerir ve bir kapak sayfası ile gelir.

settings.json ile yapılandırma:

- `onedrive_subfolder` (string): OneDrive içinde kullanılacak alt klasör. Varsayılan: `"ExcelReader/Raporlar"`.
- `open_onedrive_web` (bool): OneDrive’a kaydedilen dosyayı tarayıcıda açmayı dener (Graph token varsa paylaşım linki ile, yoksa Windows “View online”). Varsayılan: `true`.
- `open_web_prefer` ("docx" | "xlsx"): Web’de öncelikli açılacak çıktı. Varsayılan: `"docx"`.
- `output_name_template_youtube` (string): YouTube çıktılarının temel adı. `{timestamp}` yer tutucusunu destekler.
    - Örn: `"youtube_summary_{timestamp}"` → `youtube_summary_20250101_1015.docx`
- `docx_logo_path` (string | null): Kapak sayfasında sağ üstte gösterilecek logo dosya yolu (isteğe bağlı).
- `ms_graph_access_token` (string): OneDrive paylaşım linki için Microsoft Graph erişim token’ı (opsiyonel). Token yoksa Windows’un "View online" kısayolu denenir.

Notlar:
- DOCX kapak başlığının rengi kurumsal paletin accent rengine göre ayarlanır.
- Logo bulunamazsa kapakta logo bölümü atlanır.
- OneDrive kurulu değilse dosyalar çalışma klasörüne yazılır ve yerelde açılır.

## Lisans

Bu proje eğitim amaçlı geliştirilmiştir.