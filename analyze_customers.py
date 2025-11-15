#!/usr/bin/env python3
"""
Müşteri listesi analizi için CLI.

Kullanım (tek çıktılı XLSX):
    python analyze_customers.py --input musteri_listesi.csv --web false --out-xlsx rapor.xlsx
"""

import argparse
import pandas as pd
import os
from io_utils import read_csv_smart
from marketing_analyzer import (
    analyze_customers,
    export_reports_excel,
    filter_reports,
    suggest_filters_from_df,
)


def parse_args() -> argparse.Namespace:
    p = argparse.ArgumentParser(description="Müşteri listesi analizi")
    p.add_argument("--input", required=True, help="Girdi dosyası (CSV/XLSX)")
    p.add_argument("--web", default="false", choices=["true", "false"], help="Website analizi yapılsın mı?")
    # Tek dosya çıktısı hedefi: XLSX
    p.add_argument("--out-xlsx", default="marketing_report.xlsx", help="Excel çıktı dosyası (XLSX)")
    p.add_argument("--max-keywords", type=int, default=15, help="Kısa anahtar kelime adedi")
    p.add_argument("--max-longtail", type=int, default=10, help="Uzun kuyruk öneri adedi")
    p.add_argument("--ai", default="false", choices=["true","false"], help="LLM ile zenginleştir (OPENAI_API_KEY gerekir)")
    p.add_argument("--ai-key", default=None, help="AI sağlayıcı anahtarı (verilmezse OPENAI_API_KEY kullanılır)")
    p.add_argument("--social", default="false", choices=["true","false"], help="Sosyal medya URL kolonlarını analiz et (instagram, twitter, facebook, linkedin, youtube, tiktok)")
    p.add_argument("--discover", default="false", choices=["true","false"], help="Sadece isimle çevrimiçi keşif: website ve sosyal profilleri tahmin et")
    p.add_argument("--auto-filters", default="false", choices=["true","false"], help="Dosya içeriğine göre filtreleri otomatik öner ve uygula (kullanıcı parametresi yoksa)")
    # Filtreler
    p.add_argument("--name-contains", default=None, help="İsimde geçen ifade (alt string)")
    p.add_argument("--industry-contains", default=None, help="Sektörde geçen ifade (alt string)")
    p.add_argument("--pros-contains", default=None, help="Artılarda geçen ifade")
    p.add_argument("--cons-contains", default=None, help="Eksilerde geçen ifade")
    p.add_argument(
        "--has-website",
        default="any",
        choices=["any", "yes", "no"],
        help="Web sitesi durumu: any/yes/no",
    )
    p.add_argument(
        "--include-keywords",
        default=None,
        help="Virgülle ayrılmış anahtar kelime(ler) (kısa veya uzun kuyrukta en az bir eşleşme gerekir)",
    )
    p.add_argument(
        "--exclude-keywords",
        default=None,
        help="Virgülle ayrılmış hariç tutulacak anahtar kelime(ler)",
    )
    p.add_argument("--min-keywords", type=int, default=None, help="En az kısa anahtar kelime sayısı")
    return p.parse_args()


def main() -> None:
    args = parse_args()
    web = args.web.lower() == "true"

    # Dosyayı oku
    def _detect_engine(path: str):
        s = os.path.splitext(path)[1].lower()
        if s in ('.xlsx', '.xlsm'):
            return 'openpyxl'
        if s == '.xls':
            return 'xlrd'
        if s == '.xlsb':
            return 'pyxlsb'
        if s in ('.ods', '.odf', '.odt', '.fods'):
            return 'odf'
        return None

    if args.input.lower().endswith('.csv'):
        df = read_csv_smart(args.input)
    else:
        eng = _detect_engine(args.input)
        if eng:
            df = pd.read_excel(args.input, engine=eng)
        else:
            # Son çare: otomatik dene
            df = pd.read_excel(args.input)

    # Raporları oluştur
    reports = analyze_customers(
        df,
        web_analysis=web,
        max_keywords=args.max_keywords,
        max_long_tail=args.max_longtail,
        ai_enrich=(args.ai.lower() == "true"),
        ai_api_key=(args.ai_key or os.getenv("OPENAI_API_KEY")),
        social_analysis=(args.social.lower() == "true"),
        discover_online=(args.discover.lower() == "true"),
    )
    # Minimal veri (sadece name/title ve website yok) ise ve discover kapalı verilmişse uyarı + otomatik yeniden analiz
    if not reports:
        pass  # isim sütunu yoksa zaten boş; bırak
    else:
        # raporlardan website varlığı oranı
        website_ratio = sum(1 for r in reports if r.website) / len(reports)
        # Girdi DataFrame sütun sayısı
        col_count = len(df.columns)
        minimal_like = (col_count <= 3) and (website_ratio < 0.05)
        if minimal_like and args.discover.lower() == "false":
            print("Bilgi: Sadece isim odaklı minimal dosya algılandı; otomatik discover + web analizi yeniden çalıştırılıyor.")
            reports = analyze_customers(
                df,
                web_analysis=True or web,
                max_keywords=args.max_keywords,
                max_long_tail=args.max_longtail,
                ai_enrich=(args.ai.lower() == "true"),
                ai_api_key=(args.ai_key or os.getenv("OPENAI_API_KEY")),
                social_analysis=True if args.social.lower() == "true" else True,
                discover_online=True,
            )
            original_count = len(reports)
    original_count = len(reports)

    # Filtre uygula (parametre verilmişse)
    has_site: None | bool
    if args.has_website == "yes":
        has_site = True
    elif args.has_website == "no":
        has_site = False
    else:
        has_site = None

    def split_csv(val: str | None) -> list[str] | None:
        if not val:
            return None
        return [x.strip() for x in val.split(",") if x.strip()]

    # Otomatik filtre öner ve birleştir
    auto = args.auto_filters.lower() == "true"
    name_contains = args.name_contains
    industry_contains = args.industry_contains
    pros_contains = args.pros_contains
    cons_contains = args.cons_contains
    include_kw = split_csv(args.include_keywords)
    exclude_kw = split_csv(args.exclude_keywords)
    min_kw = args.min_keywords

    if auto:
        sugg = suggest_filters_from_df(df)
        if not name_contains:
            name_contains = sugg.get("name_contains")
        if not industry_contains:
            industry_contains = sugg.get("industry_contains")
        if has_site is None and sugg.get("has_website") is not None:
            has_site = bool(sugg.get("has_website"))
        if include_kw is None and exclude_kw is None:
            ik = sugg.get("include_keywords") or []
            include_kw = list(ik) if ik else None
        if min_kw is None and isinstance(sugg.get("min_keywords"), int):
            min_kw = int(sugg.get("min_keywords"))

    reports = filter_reports(
        reports,
        name_contains=name_contains,
        industry_contains=industry_contains,
        pros_contains=pros_contains,
        cons_contains=cons_contains,
        has_website=has_site,
        include_keywords=include_kw,
        exclude_keywords=exclude_kw,
        min_keywords=min_kw,
    )

    # Çıktıları yaz
    if not reports:
        print("Uyarı: Filtrelerden sonra hiç kayıt kalmadı. Excel raporunda 'No data' bilgisi yer alacak.")
    # Kullanıcı isteği: tüm çıktı tek Excel dosyasında
    # AppliedFilters sheet için filtre özetini hazırla
    filters_summary = {
        "name_contains": args.name_contains,
        "industry_contains": args.industry_contains,
        "pros_contains": args.pros_contains,
        "cons_contains": args.cons_contains,
        "has_website": args.has_website,
        "include_keywords": split_csv(args.include_keywords) or [],
        "exclude_keywords": split_csv(args.exclude_keywords) or [],
        "min_keywords": args.min_keywords,
        "max_keywords": args.max_keywords,
        "max_long_tail": args.max_longtail,
        "web_analysis": web,
        "input_file": args.input,
    }
    filters_summary["auto_filters"] = auto
    filters_summary["original_count"] = original_count
    filters_summary["ai_enrich"] = (args.ai.lower() == "true")
    filters_summary["social_analysis"] = (args.social.lower() == "true")
    filters_summary["discover_online"] = (args.discover.lower() == "true")
    export_reports_excel(reports, args.out_xlsx, filters=filters_summary, raw_df=df)

    # ZIP paketleme ve ayrı CSV/MD çıktıları kaldırıldı (tek dosya: XLSX)

    print("Analiz tamamlandı.")
    print(f"- Excel (tek dosya): {args.out_xlsx}")


if __name__ == "__main__":
    main()
