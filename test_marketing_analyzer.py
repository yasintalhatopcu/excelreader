#!/usr/bin/env python3
"""marketing_analyzer modülü için temel testler (web analizi kapalı)."""

import unittest
import os
import pandas as pd
import marketing_analyzer as ma
from marketing_analyzer import analyze_customers, export_reports_excel, filter_reports


class TestMarketingAnalyzer(unittest.TestCase):
    def setUp(self):
        self.df = pd.DataFrame({
            "Müşteri Adı": ["Kısa", "ÇokUzunMarkaAdıİsimDenemesi", "OrtaFirma"],
            "Sektör": ["E-Ticaret", "", "Yazılım"],
            "Website": ["kisa.com", "uzun.example", "ortafirma.io"],
        })

    def test_analyze_basic(self):
        reports = analyze_customers(self.df, web_analysis=False)
        self.assertEqual(len(reports), 3)
        # İlk rapor artı eksi içerir
        self.assertTrue(reports[0].pros)
        # Sektör boş olan ikinci kaydın kons listesinde sektör uyarısı olmalı
        cons_join = " ".join(reports[1].cons).lower()
        self.assertIn("sektör belirtilmemiş", cons_join)

    def test_name_length_logic(self):
        reports = analyze_customers(self.df, web_analysis=False)
        # Çok uzun marka adı için cons beklenir
        long_cons = " ".join(reports[1].cons).lower()
        self.assertIn("çok kısa/uzun", long_cons)

    def test_keywords_exist(self):
        reports = analyze_customers(self.df, web_analysis=False)
        # Her rapor için anahtar kelimeler üretilmeli
        for r in reports:
            self.assertTrue(len(r.keywords) > 0)
        # Yazılım sektörü olan kayıtta yazılım/saas gibi kelimelerden en az biri olsun
        kw_join = " ".join(reports[2].keywords).lower()
        self.assertTrue(any(x in kw_join for x in ["yazılım", "saas", "bulut"]))

    def test_keyword_limits(self):
        reports = analyze_customers(self.df, web_analysis=False, max_keywords=5, max_long_tail=3)
        for r in reports:
            self.assertLessEqual(len(r.keywords), 5)
            self.assertLessEqual(len(r.long_tail), 3)

    def test_excel_export(self):
        reports = analyze_customers(self.df, web_analysis=False)
        out_file = "_temp_report.xlsx"
        export_reports_excel(reports, out_file, filters={"test": True})
        self.assertTrue(os.path.exists(out_file))
        # Basit doğrulama: dosya boyutu > 0
        self.assertTrue(os.path.getsize(out_file) > 0)

        # Sayfaları okuyup Details sheet'inin varlığını kontrol et
        xls = pd.read_excel(out_file, sheet_name=None)
        self.assertIn("Summary", xls)
        self.assertIn("Details", xls)
        self.assertIn("section", xls["Details"].columns)
        self.assertIn("AppliedFilters", xls)

        os.remove(out_file)

    def test_filtering(self):
        reports = analyze_customers(self.df, web_analysis=False)
        # İsimde 'Orta' geçen tek kayıt olmalı
        filtered = filter_reports(reports, name_contains="Orta")
        self.assertEqual(len(filtered), 1)
        self.assertEqual(filtered[0].name, "OrtaFirma")

        # Web sitesi olmayanları filtrele (veri setinde hepsinde website var -> boş)
        filtered_none = filter_reports(reports, has_website=False)
        self.assertEqual(filtered_none, [])

        # En az 3 keyword isteyen filtre (hepsinin >=3 varsayımı) -> aynı sayıda dönmeli
        filtered_min_kw = filter_reports(reports, min_keywords=3)
        self.assertEqual(len(filtered_min_kw), len(reports))

        # Anahtar kelime içerme testi: Yazılım sektörlü kaydın keywords'ünde 'yazılım' veya long-tail'de geçmeli
        filtered_kw = filter_reports(reports, include_keywords=["yazılım"])
        self.assertTrue(any(r.name == "OrtaFirma" for r in filtered_kw))

    def test_excel_export_empty_reports(self):
        # Filtreler tüm kayıtları dışarıda bıraksın
        reports = analyze_customers(self.df, web_analysis=False)
        filtered_none = filter_reports(reports, has_website=False)
        self.assertEqual(filtered_none, [])

        out_file = "_temp_report_empty.xlsx"
        export_reports_excel(filtered_none, out_file, filters={"reason": "all filtered"})
        self.assertTrue(os.path.exists(out_file))
        # Summary ve Details sheet'leri mevcut olmalı
        xls = pd.read_excel(out_file, sheet_name=None)
        self.assertIn("Summary", xls)
        self.assertIn("Details", xls)
        self.assertIn("AppliedFilters", xls)
        # Summary en azından name kolonu içermeli
        self.assertIn("name", xls["Summary"].columns)
        # İlk satır bilgi satırı olabilir (opsiyonel), sadece varlığını kontrol edelim
        self.assertGreaterEqual(xls["Summary"].shape[0], 0)
        os.remove(out_file)

    def test_social_analysis_export(self):
        # requests'i kapat (ağ çağrısını engelle) ve sosyal URL'ler ekle
        orig_requests = getattr(ma, 'requests', None)
        ma.requests = None
        try:
            df = pd.DataFrame({
                "Müşteri Adı": ["SosyalFirma"],
                "Sektör": ["Perakende"],
                "Instagram": ["instagram.com/sosyalfirma"],
                "Twitter": ["twitter.com/sosyalfirma"],
            })
            reports = analyze_customers(df, web_analysis=False, social_analysis=True)
            self.assertEqual(len(reports), 1)
            # Export and verify Social sheet
            out_file = "_temp_social.xlsx"
            export_reports_excel(reports, out_file, filters={"social": True})
            xls = pd.read_excel(out_file, sheet_name=None)
            self.assertIn("Social", xls)
            self.assertIn("Summary", xls)
            # Summary'de social_platforms kolonu olmalı ve değerler içermeli
            self.assertIn("social_platforms", xls["Summary"].columns)
            summary_val = str(xls["Summary"].iloc[0].get("social_platforms", "")).lower()
            self.assertTrue("instagram" in summary_val and "twitter" in summary_val)
            # Social sheet'te en az iki satır (2 platform)
            self.assertGreaterEqual(len(xls["Social"]), 2)
            os.remove(out_file)
        finally:
            ma.requests = orig_requests

    def test_discover_online_merge(self):
        # discover_online_presence sonuçlarını sabitle
        import discovery_enricher as de
        def fake_discover(_name: str):
            return {
                'website': 'https://ornekfirma.com',
                'candidates': ['ornekfirma.com'],
                'social': {'instagram': 'https://instagram.com/ornekfirma', 'twitter': 'https://x.com/ornekfirma'},
                'meta': {'method': 'test', 'errors': []}
            }
        orig_discover = getattr(de, 'discover_online_presence', None)
        de.discover_online_presence = fake_discover  # type: ignore
        try:
            df = pd.DataFrame({
                "Müşteri Adı": ["Örnek Firma"],
                # Website ve sosyal sütunlar yok -> sadece isimden keşif
            })
            reports = analyze_customers(df, web_analysis=False, social_analysis=True, discover_online=True)
            self.assertEqual(len(reports), 1)
            r = reports[0]
            self.assertEqual(r.website, 'https://ornekfirma.com')
            self.assertIsNotNone(r.social)
            self.assertIn('instagram', r.social)
            self.assertIn('twitter', r.social)

            out_file = "_temp_discover.xlsx"
            export_reports_excel(reports, out_file, filters={"discover_online": True})
            xls = pd.read_excel(out_file, sheet_name=None)
            self.assertIn("Social", xls)
            self.assertIn("Summary", xls)
            self.assertIn("social_platforms", xls["Summary"].columns)
            sv = str(xls["Summary"].iloc[0].get("social_platforms", "")).lower()
            self.assertTrue("instagram" in sv and "twitter" in sv)
            os.remove(out_file)
        finally:
            if orig_discover is not None:
                de.discover_online_presence = orig_discover  # type: ignore


if __name__ == "__main__":
    unittest.main()
