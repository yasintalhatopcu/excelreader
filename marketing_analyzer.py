#!/usr/bin/env python3
# ruff: noqa: BLE001
"""
Digital Pazarlama Bakış Açısıyla Müşteri Analizi

Bu modül, müşteri listelerini (CSV/XLSX) okuyup her müşteri için
"artılar" ve "eksiler" çıkarır. İsteğe bağlı olarak web sitesi analizi yapar.

Bağımlılıklar:
- pandas
- requests (isteğe bağlı, web analizi için)
- beautifulsoup4 (isteğe bağlı, web analizi için)
"""

from __future__ import annotations

from dataclasses import dataclass
from typing import Dict, List, Optional, Tuple, Iterable, Callable
import pandas as pd
import re
import os
from urllib.parse import urlencode
import importlib
import importlib.util

# Web analizi için isteğe bağlı importlar
try:
    import requests
    from bs4 import BeautifulSoup  # type: ignore
except ImportError:  # Paket yoksa web analizi kapatılır
    requests = None  # type: ignore
    BeautifulSoup = None  # type: ignore

# AI zenginleştirme için isteğe bağlı import
try:
    from ai_enhancer import AIEnhancer  # type: ignore
except ImportError:
    AIEnhancer = None  # type: ignore


# Basit normalizasyon: olası kolon isimleri
COLUMN_ALIASES: Dict[str, List[str]] = {
    "name": [
        "Müşteri Adı", "Musteri Adi", "Ad", "Firma", "Şirket", "Company", "Name", "Title"
    ],
    "industry": ["Sektör", "Sektor", "Endüstri", "Industry", "Kategori"],
    "website": ["Website", "Websitesi", "Site", "URL", "Domain"],
    # Sosyal medya olası kolon adları
    "instagram": ["Instagram", "IG", "Insta"],
    "twitter": ["Twitter", "X", "X (Twitter)", "X/Twitter"],
    "facebook": ["Facebook", "FB"],
    "linkedin": ["LinkedIn", "Linkedin", "LN"],
    "youtube": ["YouTube", "Youtube", "YT"],
    "tiktok": ["TikTok", "Tiktok", "TT"],
}


@dataclass
class WebsiteReport:
    url: str
    reachable: bool
    https: Optional[bool] = None
    title: Optional[str] = None
    title_len_ok: Optional[bool] = None  # 30-60 arası iyi
    meta_desc: Optional[str] = None
    meta_desc_len_ok: Optional[bool] = None  # 70-160 arası iyi
    h1_present: Optional[bool] = None
    canonical_present: Optional[bool] = None
    robots_meta: Optional[str] = None
    og_tags_present: Optional[bool] = None
    analytics_present: Optional[bool] = None  # GA/GTM/FB pixel gibi
    notes: Optional[str] = None


@dataclass
class CustomerReport:
    name: str
    industry: Optional[str]
    website: Optional[str]
    pros: List[str]
    cons: List[str]
    website_report: Optional[WebsiteReport]
    keywords: List[str]
    long_tail: List[str]
    social: Optional[Dict[str, Dict[str, object]]] = None  # platform -> metrics
    # Derin analiz çıktıları (opsiyonel)
    deep: Optional[Dict[str, object]] = None


def _normalize_columns(df: pd.DataFrame) -> pd.DataFrame:
    mapping: Dict[str, str] = {}
    for key, aliases in COLUMN_ALIASES.items():
        for col in df.columns:
            if col in mapping.values():
                continue
            if col.strip() == key:
                mapping[col] = key
            else:
                for a in aliases:
                    if col.strip().lower() == a.strip().lower():
                        mapping[col] = key
                        break
    # Var olmayanlar korunur
    renamed = df.rename(columns=mapping)
    return renamed


def _heuristic_pros_cons(name: str, industry: Optional[str]) -> Tuple[List[str], List[str]]:
    pros: List[str] = []
    cons: List[str] = []

    # İsim/marka uzunluğu
    if 4 <= len(name) <= 20:
        pros.append("Marka adı uzunluğu uygun ve akılda kalıcı olabilir")
    else:
        cons.append("Marka adı çok kısa/uzun olabilir; akılda kalıcılığı düşürebilir")

    # Sektör ipuçları
    ind = (industry or "").lower()
    if any(k in ind for k in ["e-ticaret", "eticaret", "saas", "yazılım", "fintech"]):
        pros.append("Dijitalde ölçeklenebilir sektör; performans pazarlaması için uygun")
    if any(k in ind for k in ["b2b", "endüstri", "inşaat", "sanayi"]):
        pros.append("B2B pazarlama için LinkedIn ve içerik stratejileri etkili olabilir")
    if not ind:
        cons.append("Sektör belirtilmemiş; hedefleme ve mesajlaşma zorlaşabilir")

    # Varsayılan öneriler
    pros.append("Temel SEO ve analitik kurulumları ile hızlı kazanımlar elde edilebilir")

    return pros, cons


def _analyze_website(url: str, timeout: int = 8) -> WebsiteReport:
    url = url.strip()
    if not url:
        return WebsiteReport(url=url, reachable=False, notes="URL boş")

    # Şema yoksa https varsay
    if not re.match(r"^https?://", url, flags=re.I):
        test_url = f"https://{url}"
    else:
        test_url = url

    if requests is None or BeautifulSoup is None:
        return WebsiteReport(
            url=test_url,
            reachable=False,
            notes="Web analizi için gerekli paketler yüklü değil (requests/bs4)"
        )

    try:
        resp = requests.get(test_url, timeout=timeout, headers={
            "User-Agent": "Mozilla/5.0 (compatible; MarketingAnalyzer/1.0)"
        })
        html = resp.text
        reachable = resp.ok
        https = test_url.lower().startswith("https://")

        soup = BeautifulSoup(html, "html.parser")
        title_el = soup.find("title")
        title = title_el.get_text(strip=True) if title_el else None
        title_len_ok = (title is not None) and (30 <= len(title) <= 60)

        meta_desc_el = soup.find("meta", attrs={"name": "description"})
        meta_desc = meta_desc_el.get("content") if meta_desc_el else None
        meta_desc_len_ok = (meta_desc is not None) and (70 <= len(meta_desc) <= 160)

        h1_present = soup.find("h1") is not None
        canonical_present = soup.find("link", attrs={"rel": ["canonical", "Canonical"]}) is not None
        robots_meta_el = soup.find("meta", attrs={"name": "robots"})
        robots_meta = robots_meta_el.get("content") if robots_meta_el else None

        # OG tagları
        og_tags_present = soup.find("meta", attrs={"property": re.compile(r"^og:", re.I)}) is not None

        # Analytics kodu ipuçları
        analytics_present = bool(re.search(r"G-(?:[A-Z0-9]{4,})|gtag\(|GoogleAnalyticsObject|GTM-", html)) 
        analytics_present = analytics_present or ("facebook.com/tr" in html or "fbq(" in html)

        return WebsiteReport(
            url=test_url,
            reachable=reachable,
            https=https,
            title=title,
            title_len_ok=title_len_ok,
            meta_desc=meta_desc,
            meta_desc_len_ok=meta_desc_len_ok,
            h1_present=h1_present,
            canonical_present=canonical_present,
            robots_meta=robots_meta,
            og_tags_present=og_tags_present,
            analytics_present=analytics_present,
            notes=None,
        )
    except (requests.exceptions.RequestException, ValueError) as e:  # Ağ hataları vb.
        return WebsiteReport(url=test_url, reachable=False, notes=f"İstek hatası: {e}")


def _analyze_social(platform: str, url: str, timeout: int = 6) -> Dict[str, object]:
    """Basit sosyal medya analizi: sadece erişilebilirlik ve temel alanlar.

    Not: Gerçek metrikler (takipçi, gönderi sayısı vs.) çoğu platformda API
    gerektirir. Burada yalnızca sayfanın erişilebilir olup olmadığını ve
    bazı basit ipuçlarını (title var mı vb.) yakalıyoruz. Fail-safe tasarım.
    """
    result: Dict[str, object] = {
        "platform": platform,
        "url": url,
        "reachable": False,
        "title": None,
        "notes": None,
    }
    if not url:
        result["notes"] = "URL boş"
        return result
    test_url = url.strip()
    if not re.match(r"^https?://", test_url, flags=re.I):
        test_url = f"https://{test_url}"

    try:
        if requests is None:
            result["notes"] = "requests yok"
            return result
        resp = requests.get(test_url, timeout=timeout, headers={
            "User-Agent": "Mozilla/5.0 (compatible; MarketingAnalyzer/1.0)"
        })
        result["reachable"] = bool(resp.ok)
        if result["reachable"]:
            # Basit title yakalama (bs4 varsa)
            try:
                if 'BeautifulSoup' in globals() and BeautifulSoup is not None:  # type: ignore
                    soup = BeautifulSoup(resp.text, "html.parser")
                    title_el = soup.find("title")
                    if title_el:
                        result["title"] = title_el.get_text(strip=True)
            except (AttributeError, ValueError):
                pass
        return result
    except (requests.exceptions.RequestException, ValueError) as e:
        result["notes"] = f"erişim hatası: {e}"
        return result


TR_STOPWORDS = {
    "ve", "ile", "için", "icin", "de", "da", "bir", "bu", "şu", "o", "ya", "yada", "veya",
    "en", "çok", "cok", "az", "gibi", "olarak", "mi", "mı", "mu", "mü",
    "the", "of", "a", "an", "to", "in"
}

SECTOR_SEEDS: Dict[str, List[str]] = {
    "e-ticaret": ["online alışveriş", "e ticaret", "kampanya", "indirim", "hızlı kargo", "iade"],
    "yazılım": ["yazılım", "saas", "bulut", "crm", "erp", "otomasyon", "entegrasyon"],
    "saas": ["saas", "abonelik", "deneme sürümü", "api", "bulut yazılım"],
    "mobilya": ["mobilya", "koltuk", "masa", "yatak", "dolap", "salon takımı"],
    "inşaat": ["inşaat", "müteahhit", "konut", "proje", "anahtar teslim", "taahhüt"],
    "turizm": ["otel", "rezervasyon", "tatil", "tur", "erken rezervasyon"],
    "gıda": ["organik", "gıda", "market", "sağlıklı beslenme", "sertifikalı"],
    "b2b": ["b2b", "kurumsal", "tedarik", "bayi", "distribütör"],
}


def _tokenize(text: str) -> List[str]:
    text = re.sub(r"[^\wçğıöşüÇĞİÖŞÜ\s]", " ", text.lower())
    tokens = [t for t in text.split() if t and t not in TR_STOPWORDS]
    return tokens


def suggest_keywords(name: str, industry: Optional[str], wr: Optional[WebsiteReport],
                     max_keywords: int = 15, max_long_tail: int = 10) -> Tuple[List[str], List[str]]:
    seeds: List[str] = []
    # Marka ve sektör tohumları
    brand_tokens = _tokenize(name)
    seeds.extend(brand_tokens)
    ind = (industry or "").lower()
    if ind:
        tokens = _tokenize(ind)
        seeds.extend(tokens)
        # Sektör eşleştirme
        for key, extra in SECTOR_SEEDS.items():
            if key in ind:
                seeds.extend(extra)
        # Basit eşleşmeler
        if any(k in ind for k in ["mobilya", "koltuk", "perakende"]):
            seeds.extend(SECTOR_SEEDS["mobilya"])
        if any(k in ind for k in ["yazılım", "saas"]):
            seeds.extend(SECTOR_SEEDS["yazılım"])
        if "e-ticaret" in ind or "eticaret" in ind:
            seeds.extend(SECTOR_SEEDS["e-ticaret"])
        if "inşaat" in ind or "insaat" in ind:
            seeds.extend(SECTOR_SEEDS["inşaat"])
        if "turizm" in ind:
            seeds.extend(SECTOR_SEEDS["turizm"])
        if "gıda" in ind or "gida" in ind:
            seeds.extend(SECTOR_SEEDS["gıda"])

    # Website ipuçları
    if wr and wr.title:
        seeds.extend(_tokenize(wr.title))
    if wr and wr.meta_desc:
        seeds.extend(_tokenize(wr.meta_desc))

    # Evrensel niyet terimleri
    seeds.extend(["fiyat", "yorum", "satın al", "en iyi", "karşılaştırma", "kampanya", "yakınımda"])

    # Temizle ve benzersizleştir
    # Çok kısa tek harfli/2 harfli kelimeleri at
    uniq: List[str] = []
    for s in seeds:
        if len(s) < 3:
            continue
        if s not in uniq:
            uniq.append(s)

    # Anahtar kelimeler (kısa)
    keywords = uniq[:max_keywords]

    # Long-tail üretimi: marka + ürün/niyet kombinasyonları
    longs: List[str] = []
    brand = " ".join(brand_tokens[:2]).strip()
    intents = ["fiyat", "kampanya", "yorum", "satın al", "bayi", "servis", "2025"]
    # Ürün/sektör tarafı
    product_seeds = [s for s in uniq if s not in brand_tokens and s not in intents][:6]
    for ps in product_seeds:
        if brand:
            longs.append(f"{brand} {ps}")
        longs.append(f"{ps} fiyat")
        longs.append(f"en iyi {ps}")
    for ps in product_seeds[:2]:
        longs.append(f"{ps} kampanya")

    # Benzersiz ve sınırlı
    seen = set()
    long_tail: List[str] = []
    for lt in longs:
        lt = lt.strip()
        if lt and lt not in seen:
            long_tail.append(lt)
            seen.add(lt)
        if len(long_tail) >= max_long_tail:
            break

    return keywords, long_tail


def analyze_customers(
    df: pd.DataFrame,
    web_analysis: bool = False,
    *,
    max_keywords: int = 15,
    max_long_tail: int = 10,
    ai_enrich: bool = False,
    ai_api_key: Optional[str] = None,
    social_analysis: bool = False,
    discover_online: bool = False,
    deep_analysis: bool = False,
    live_providers: bool = False,
    title_search: bool = False,
    most_effective: bool = False,
    use_yt_playbooks: bool = False,
    progress_callback: Optional[callable] = None,
    phase_callback: Optional[Callable[[str], None]] = None,
) -> List[CustomerReport]:
    """
    Verilen DataFrame için müşteri analizi yapar.

    Zorunlu kolonlar: name (normalize edilir). industry ve website opsiyonel.
    """
    df = _normalize_columns(df)
    reports: List[CustomerReport] = []

    # Opsiyonel: YouTube playbook bilgisi yükle
    playbooks: Optional[Dict[str, List[str]]] = None
    if use_yt_playbooks:
        try:
            from youtube_knowledge import load_knowledge, summarize_playbooks  # type: ignore
            kb = load_knowledge("yt_knowledge.json")
            if kb:
                playbooks = summarize_playbooks(kb)
        except (ImportError, AttributeError, OSError, ValueError):
            playbooks = None

    # Endüstri çıkarımı için basit pattern tablosu
    INDUSTRY_PATTERNS: List[tuple[str, str]] = [
        (r"gayrimenkul|emlak|real ?estate", "Gayrimenkul"),
        (r"yang[ıi]n|fire", "Yangın Güvenliği"),
        (r"su ar[ıi]tma|water|aqua", "Su Arıtma"),
        (r"enerji|energy", "Enerji"),
        (r"bilgi[şs]ayar|bili[şs]im|it|teknoloji|software|yaz[ıi]l[ıi]m", "Bilişim / Yazılım"),
        (r"tekstil|giyim|fashion|boutique|butik", "Tekstil / Moda"),
        (r"turizm|travel|tour|otel|hotel", "Turizm"),
        (r"fitness|spor|gym|pilates|training|health", "Spor / Wellness"),
        (r"kompres[öo]r|compressor", "Endüstriyel Ekipman"),
        (r"motosiklet|motor|rider", "Motosiklet / Otomotiv"),
    ]

    def _infer_industry(text: str) -> Optional[str]:
        txt = text.lower()
        for pat, label in INDUSTRY_PATTERNS:
            try:
                if re.search(pat, txt):
                    return label
            except re.error:
                continue
        return None

    # AI enhancer (opsiyonel)
    enhancer = None
    if ai_enrich and AIEnhancer is not None:
        try:
            enhancer = AIEnhancer(api_key=ai_api_key)
            if not getattr(enhancer, "enabled", False):  # type: ignore[attr-defined]
                enhancer = None
        except (TypeError, ValueError, AttributeError):
            enhancer = None

    def _merge_unique(items: List[str], extras: List[str], limit: Optional[int] = None) -> List[str]:
        seen = set(items)
        out: List[str] = list(items)
        for x in extras:
            x = (x or "").strip()
            if not x:
                continue
            if x not in seen:
                out.append(x)
                seen.add(x)
            if limit is not None and len(out) >= limit:
                break
        return out

    def _emit(hint: str) -> None:
        if phase_callback is not None:
            try:
                phase_callback(str(hint))
            except Exception:
                pass

    total_rows = len(df.index)
    done_rows = 0
    # Başlangıç ipucu
    _emit("Kayıtlar işleniyor…")
    for _, row in df.iterrows():
        name = str(row.get("name", "")).strip()
        industry = str(row.get("industry", "")).strip() or None
        website = str(row.get("website", "")).strip() or None

        if not name:
            # İsimsiz kayıt atlanır
            done_rows += 1
            if progress_callback is not None:
                try:
                    progress_callback(done_rows, total_rows)
                except (TypeError, ValueError, RuntimeError):
                    pass
            continue

        # Eğer industry boşsa isimden çıkarım yap
        if not industry:
            inferred = _infer_industry(name)
            if inferred:
                industry = inferred

        pros, cons = _heuristic_pros_cons(name, industry)

        website_report: Optional[WebsiteReport] = None
        if web_analysis and website:
            _emit("Website analizi yapılıyor…")
            website_report = _analyze_website(website, timeout=(4 if most_effective else 8))

        keywords, long_tail = suggest_keywords(
            name, industry, website_report, max_keywords=max_keywords, max_long_tail=max_long_tail
        )

        # Opsiyonel: AI ile zenginleştir
        if enhancer is not None:
            _emit("AI ile zenginleştiriliyor…")
            try:
                ai = enhancer.enrich(name, industry, pros, cons, keywords, long_tail)
                pros = _merge_unique(pros, ai.get("pros_ai", []))
                cons = _merge_unique(cons, ai.get("cons_ai", []))
                keywords = _merge_unique(keywords, ai.get("keywords_ai", []), limit=max_keywords)
                long_tail = _merge_unique(long_tail, ai.get("long_tail_ai", []), limit=max_long_tail)
            except (AttributeError, KeyError, TypeError, ValueError):
                pass

        # Keşif/Sosyal için başlangıç
        social: Optional[Dict[str, Dict[str, object]]] = None

        # Opsiyonel: Website yoksa ve keşif açıksa ad üzerinden tahmin dene
        if discover_online and not website:
            _emit("Online keşif yapılıyor…")
            discover_online_presence = None
            try:
                from discovery_enricher import discover_online_presence  # type: ignore
            except ImportError:
                discover_online_presence = None
            if discover_online_presence is not None:
                try:
                    info = discover_online_presence(name)
                    if not website and info.get('website'):
                        website = str(info['website'])
                        # İstenirse web_analysis açıkken site analizi yap
                        if web_analysis and website:
                            try:
                                website_report = _analyze_website(website)
                            except (ValueError, AttributeError, re.error):
                                # _analyze_website kendi içinde ağ istisnalarını yakalıyor; yine de olursa geç
                                pass
                    # Keşfedilen sosyal profilleri ekle
                    if social_analysis:
                        if social is None:
                            social = {}
                        for plat, url in (info.get('social') or {}).items():
                            social.setdefault(plat, {"platform": plat, "url": url, "reachable": True})
                except (ValueError, KeyError, TypeError, AttributeError):
                    pass

        # Sosyal medya analizi (opsiyonel): normalize edilmiş kolonlardan URL topla
        if social_analysis:
            _emit("Sosyal medya analiz ediliyor…")
            social_urls: Dict[str, str] = {}
            for plat in ("instagram", "twitter", "facebook", "linkedin", "youtube", "tiktok"):
                val = str(row.get(plat, "")).strip() if plat in row else ""
                if val:
                    social_urls[plat] = val
            if social_urls:
                if social is None:
                    social = {}
                for plat, u in social_urls.items():
                    try:
                        social[plat] = _analyze_social(plat, u)
                    except (AttributeError, ValueError, RuntimeError):
                        social[plat] = {"platform": plat, "url": u, "reachable": False, "notes": "analyze error"}

        # Derin analiz (opsiyonel): offline + (isteğe bağlı) canlı sağlayıcılar
        deep: Optional[Dict[str, object]] = None
        if deep_analysis:
            _emit("Derin analiz yapılıyor…")
            deep = {}
            # Basit timeline (kuruluş yılı tahmini: isim/website ipuçları)
            try:
                m = re.search(r"(19\d{2}|20\d{2})", (website or "") + " " + name)
                founded_year = int(m.group(1)) if m else None
            except (ValueError, AttributeError, TypeError, re.error):
                founded_year = None
            deep["founded_year_guess"] = founded_year

            # Konu çıkarımı (topic tags) basit: industry + keywords
            try:
                topics = list({(industry or "").strip().lower()} | set(keywords[:5]))
                topics = [t for t in topics if t]
            except (TypeError, ValueError, AttributeError):
                topics = []
            deep["topics"] = topics

            # Basit duygu (sentiment) skoru: olumlu/olumsuz kelime listesi ile +/- sayma
            pos_words = {"harika", "mükemmel", "başarılı", "iyi", "güçlü", "hızlı", "karlılık"}
            neg_words = {"yavaş", "kötü", "hata", "şikayet", "gecikme", "pahalı"}
            corpus = " ".join([name or "", industry or "", " ".join(pros), " ".join(cons)])
            txt = re.sub(r"[^\wçğıöşüÇĞİÖŞÜ\s]", " ", corpus.lower())
            pos = sum(1 for w in pos_words if w in txt)
            neg = sum(1 for w in neg_words if w in txt)
            deep["sentiment_score"] = pos - neg

            # Sosyal profillerden özet (varsa)
            if social:
                deep["social_summary"] = {
                    "platform_count": len(social or {}),
                    "reachable_count": sum(1 for k, v in (social or {}).items() if v.get("reachable")),
                }

            # Canlı sağlayıcılar (opsiyonel, API anahtarları ile)
            if live_providers:
                _emit("Canlı sağlayıcılar sorgulanıyor…")
                try:
                    deep["live"] = _run_live_enrichment(name=name, website=website, fast=most_effective)
                except (ValueError, TypeError, RuntimeError):
                    # Sağlayıcılar opsiyonel ve kırılgan olabilir; sessiz geç
                    pass

            # Başlığa göre web araması (opsiyonel): SERP API / Bing
            if title_search:
                _emit("Başlığa göre web araması yapılıyor…")
                try:
                    q = None
                    if website_report and website_report.title:
                        q = website_report.title
                    elif name:
                        q = name
                    if q:
                        deep["title_search"] = _title_based_discovery(q, fast=most_effective)
                except (ValueError, TypeError, RuntimeError):
                    pass

        reports.append(
            CustomerReport(
                name=name,
                industry=industry,
                website=website,
                pros=pros,
                cons=cons,
                website_report=website_report,
                keywords=keywords,
                long_tail=long_tail,
                social=social,
                deep=deep,
            )
        )
        # Kişiselleştirilmiş teklif (opsiyonel)
        if use_yt_playbooks and playbooks is not None:
            try:
                # Basit sinyaller
                web_quality = None
                if website_report is not None:
                    if not website_report.reachable:
                        web_quality = "Erişilemez"
                    else:
                        # Modernite yaklaşık
                        score = sum(1 for k in (website_report.https, website_report.title_len_ok, website_report.meta_desc_len_ok, website_report.h1_present, website_report.canonical_present, website_report.og_tags_present, website_report.analytics_present) if k is True)
                        web_quality = "Gelişmiş" if score >= 5 else ("Orta" if score >= 3 else "Eski")
                social_presence = len(social or {})
                offer_lines = _generate_offer_text(name, industry, playbooks, website_quality=web_quality, social_presence=social_presence)
                # geçici olarak deep içine koy
                if deep is None:
                    deep = {}
                    reports[-1].deep = deep
                deep["personalized_offer"] = "\n".join(offer_lines)
            except (AttributeError, TypeError, ValueError):
                pass
        # İlerleme bildirimi
        done_rows += 1
        if progress_callback is not None:
            try:
                progress_callback(done_rows, total_rows)
            except (TypeError, ValueError, RuntimeError):
                pass

    return reports


def _generate_offer_text(name: str, industry: Optional[str], playbooks: Optional[Dict[str, List[str]]], *, website_quality: Optional[str], social_presence: int) -> List[str]:
    lines: List[str] = []
    lines.append(f"{name} için önerilen aksiyonlar:")
    if website_quality:
        lines.append(f"- Website durumu: {website_quality}. Öncelik: landing ve analitik iyileştirmeleri.")
    if social_presence == 0:
        lines.append("- Sosyal varlık yok/az: minimum 1-2 platformda düzenli paylaşım ve profil optimizasyonu önerilir.")
    # Playbook'tan en iyi taktikler
    top: List[str] = []
    try:
        if playbooks is not None:
            from youtube_knowledge import best_tactics_for_company  # type: ignore
            top = best_tactics_for_company(playbooks, industry=industry, website_quality=website_quality, social_presence=social_presence)
    except (ImportError, AttributeError, TypeError, ValueError):
        top = []
    if top:
        lines.append("- Playbook odaklı taktikler:")
        for t in top:
            lines.append(f"  • {t}")
    # Kısa teklif paragrafı
    lines.append("- Teklif: 4 haftalık hızlı kazanım paketi (kampanya kurulumu, ölçümleme, A/B testleri, içerik/otomasyon akışı).")
    return lines


# -- Canlı sağlayıcılar --------------------------------------------------------
def _run_live_enrichment(*, name: str, website: Optional[str], fast: bool = False) -> Dict[str, object]:
    info: Dict[str, object] = {}
    # Wayback (anahtar gerekmez)
    wb = _wayback_info(website)
    if wb:
        info["wayback"] = wb
    # RSS (feedparser varsa)
    rss = _fetch_rss(website)
    if rss:
        info["rss"] = rss
    if not fast:
        # YouTube (API key gerekli)
        yt = _yt_search(name)
        if yt:
            info["youtube"] = yt
        # Twitter/X (Bearer gerekli)
        tw = _twitter_recent(name)
        if tw:
            info["twitter"] = tw
        # Google Places (API key gerekli)
        gp = _google_places_summary(name)
        if gp:
            info["google_places"] = gp
    return info


# -- Başlığa göre web araması ve Instagram profili analizi --------------------
def _search_web(query: str, limit: int = 8) -> List[Dict[str, str]]:
    results: List[Dict[str, str]] = []
    if requests is None:
        return results
    serp_key = os.getenv('SERPAPI_KEY')
    bing_key = os.getenv('BING_SEARCH_KEY')
    try:
        if serp_key:
            url = "https://serpapi.com/search.json"
            params = {"engine": "google", "q": query, "api_key": serp_key}
            r = requests.get(url, params=params, timeout=8)
            js = r.json()
            for it in (js.get("organic_results") or [])[:limit]:
                link = it.get("link") or ""
                title = it.get("title") or ""
                if link:
                    results.append({"title": title, "url": link, "source": "serpapi"})
        elif bing_key:
            url = "https://api.bing.microsoft.com/v7.0/search"
            headers = {"Ocp-Apim-Subscription-Key": bing_key}
            params = {"q": query, "count": limit}
            r = requests.get(url, params=params, headers=headers, timeout=8)
            js = r.json()
            for it in ((js.get("webPages") or {}).get("value") or [])[:limit]:
                link = it.get("url") or ""
                title = it.get("name") or ""
                if link:
                    results.append({"title": title, "url": link, "source": "bing"})
    except (requests.exceptions.RequestException, ValueError, KeyError):
        pass
    return results


def _instagram_profile_stats(url: str, timeout: int = 8) -> Dict[str, object]:
    stats: Dict[str, object] = {
        "posts": None,
        "last_post": None,
        "avg_likes_recent": None,
        "avg_comments_recent": None,
        "notes": None,
    }
    if requests is None:
        stats["notes"] = "requests yok"
        return stats
    try:
        resp = requests.get(url, timeout=timeout, headers={
            "User-Agent": "Mozilla/5.0 (compatible; MarketingAnalyzer/1.0)"
        })
        html = resp.text
        # Gönderi sayısı (edge_owner_to_timeline_media.count)
        m = re.search(r"edge_owner_to_timeline_media\"\:\{\"count\":(\d+)", html)
        if m:
            stats["posts"] = int(m.group(1))
        # Son gönderi zamanı (taken_at_timestamp)
        ts = re.findall(r"taken_at_timestamp\":(\d+)", html)
        if ts:
            try:
                last = max(int(x) for x in ts)
                import datetime as _dt
                stats["last_post"] = _dt.datetime.utcfromtimestamp(last).isoformat()
            except (ValueError, OverflowError, TypeError):
                pass
        # Beğeni/Yorum sayıları (edge_liked_by.count, edge_media_to_comment.count)
        likes = [int(x) for x in re.findall(r"edge_liked_by\":\{\"count\":(\d+)\}", html)[:12]]
        comments = [int(x) for x in re.findall(r"edge_media_to_comment\":\{\"count\":(\d+)\}", html)[:12]]
        if likes:
            stats["avg_likes_recent"] = sum(likes) // max(1, len(likes))
        if comments:
            stats["avg_comments_recent"] = sum(comments) // max(1, len(comments))
        return stats
    except (requests.exceptions.RequestException, ValueError) as e:
        stats["notes"] = f"profil çekilemedi: {e}"
        return stats


def _title_based_discovery(title: str, *, fast: bool = False) -> Dict[str, object]:
    out: Dict[str, object] = {"query": title, "results": []}
    SOCIAL_DOMAINS = {"instagram.com", "x.com", "twitter.com", "facebook.com", "linkedin.com", "youtube.com", "tiktok.com"}

    def _classify_site(wr: Optional[WebsiteReport]) -> Dict[str, object]:
        if wr is None:
            return {"label": None, "score": 0}
        score = 0
        for key in ("https", "og_tags_present", "analytics_present", "h1_present", "canonical_present", "title_len_ok", "meta_desc_len_ok"):
            val = getattr(wr, key, None)
            if val is True:
                score += 1
        if not wr.reachable:
            label = "Erişilemez"
        else:
            if score >= 5:
                label = "Gelişmiş"
            elif score >= 3:
                label = "Orta"
            else:
                label = "Eski"
        return {"label": label, "score": score}
    try:
        hits = _search_web(title, limit=(4 if fast else 6))
        out["result_count"] = len(hits)
        selected: List[Dict[str, object]] = []
        # Özet: ilk uygun website için durum bilgisi
        site_summary: Dict[str, object] = {"has_site": False}
        discovered_social: List[Dict[str, object]] = []
        for h in hits:
            u = h.get("url", "")
            if not u:
                continue
            d = _domain_from_url(u) or ""
            entry: Dict[str, object] = {"title": h.get("title"), "url": u, "domain": d}
            # Instagram özel analizi
            if "instagram.com" in d:
                stats = _instagram_profile_stats(u, timeout=(4 if fast else 8))
                entry["instagram_stats"] = stats
                sr = _analyze_social("instagram", u, timeout=(4 if fast else 6))
                entry["social_report"] = sr
                discovered_social.append(sr)
            # Diğer sosyal platformlar
            elif any(sd in d for sd in ["x.com","twitter.com","facebook.com","linkedin.com","youtube.com","tiktok.com"]):
                plat = (
                    "twitter" if ("x.com" in d or "twitter.com" in d) else
                    "facebook" if "facebook.com" in d else
                    "linkedin" if "linkedin.com" in d else
                    "youtube" if "youtube.com" in d else
                    "tiktok" if "tiktok.com" in d else "social"
                )
                sr = _analyze_social(plat, u, timeout=(4 if fast else 6))
                entry["social_report"] = sr
                discovered_social.append(sr)
            # Website analizi (sosyal olmayan sonuçlar)
            if d and not any(sd in d for sd in SOCIAL_DOMAINS):
                wr = _analyze_website(u, timeout=(4 if fast else 8))
                if wr is not None:
                    entry["website_report"] = {
                        "reachable": wr.reachable,
                        "https": wr.https,
                        "title_len_ok": wr.title_len_ok,
                        "meta_desc_len_ok": wr.meta_desc_len_ok,
                        "h1_present": wr.h1_present,
                        "canonical_present": wr.canonical_present,
                        "og_tags_present": wr.og_tags_present,
                        "analytics_present": wr.analytics_present,
                    }
                    mod = _classify_site(wr)
                    entry["site_modernity"] = mod
                    # site_summary doldur (ilk güçlü aday)
                    if not site_summary.get("has_site"):
                        site_summary = {
                            "has_site": True,
                            "reachable": wr.reachable,
                            "modernity": mod.get("label"),
                            "score": mod.get("score"),
                            "url": u,
                        }
            selected.append(entry)
        out["results"] = selected
        out["site_summary"] = site_summary
        # Discovered sosyal özet
        if discovered_social:
            out["social_summary"] = {
                "platform_count": len(discovered_social),
                "reachable_count": sum(1 for s in discovered_social if s.get("reachable")),
            }

        # İlk güçlü site için canlı sağlayıcılar (Wayback/RSS/YT/X/Places)
        if site_summary.get("has_site") and site_summary.get("url"):
            live = _run_live_enrichment(name=title, website=str(site_summary.get("url")), fast=fast)
            out["live"] = live
    except (requests.exceptions.RequestException, ValueError, KeyError, AttributeError, TypeError):
        pass
    return out


def _domain_from_url(url: Optional[str]) -> Optional[str]:
    if not url:
        return None
    try:
        m = re.search(r"https?://([^/]+)", url)
        return m.group(1) if m else None
    except (re.error, AttributeError, TypeError):
        return None


def _wayback_info(website: Optional[str]) -> Optional[Dict[str, object]]:
    if requests is None:
        return None
    domain = _domain_from_url(website) or website
    if not domain:
        return None
    try:
        resp = requests.get("https://archive.org/wayback/available", params={"url": domain}, timeout=8)
        js = resp.json()
        closest = (js.get("archived_snapshots") or {}).get("closest") or {}
        return {
            "available": bool(closest.get("available")),
            "snapshot_url": closest.get("url"),
            "timestamp": closest.get("timestamp"),
        }
    except (requests.exceptions.RequestException, ValueError):
        return None


def _fetch_rss(website: Optional[str]) -> Optional[Dict[str, object]]:
    # feedparser opsiyonel; mevcut değilse atla
    spec = importlib.util.find_spec("feedparser")
    if spec is None:
        return None
    feedparser = importlib.import_module("feedparser")  # type: ignore
    if not website:
        return None
    # Basit denemeler: /feed, /rss
    candidates = []
    base = website.rstrip('/')
    if not re.match(r"^https?://", base, re.I):
        base = "https://" + base
    candidates.append(base + "/feed")
    candidates.append(base + "/rss")
    for url in candidates:
        try:
            feed = feedparser.parse(url)
            if getattr(feed, 'entries', None):
                items = [
                    {
                        "title": e.get("title"),
                        "link": e.get("link"),
                        "published": e.get("published") or e.get("updated"),
                    }
                    for e in feed.entries[:5]
                ]
                return {"feed_url": url, "items": items}
        except (AttributeError, ValueError):
            continue
    return None


def _yt_search(query: str) -> Optional[Dict[str, object]]:
    key = os.getenv("YOUTUBE_API_KEY")
    if not key or requests is None:
        return None
    try:
        url = f"https://www.googleapis.com/youtube/v3/search?{urlencode({'part':'snippet','q':query,'type':'video','maxResults':5,'order':'viewCount','key':key})}"
        resp = requests.get(url, timeout=8)
        js = resp.json()
        items = js.get("items", [])
        vids = [
            {
                "videoId": it.get("id", {}).get("videoId"),
                "title": (it.get("snippet", {}) or {}).get("title"),
                "channelTitle": (it.get("snippet", {}) or {}).get("channelTitle"),
                "publishedAt": (it.get("snippet", {}) or {}).get("publishedAt"),
            }
            for it in items
        ]
        return {"count": len(vids), "items": vids[:5]}
    except (requests.exceptions.RequestException, ValueError):
        return None


def _twitter_recent(query: str) -> Optional[Dict[str, object]]:
    token = os.getenv("X_BEARER_TOKEN") or os.getenv("TWITTER_BEARER_TOKEN")
    if not token or requests is None:
        return None
    try:
        url = "https://api.twitter.com/2/tweets/search/recent"
        params = {"query": query, "max_results": 10}
        headers = {"Authorization": f"Bearer {token}"}
        resp = requests.get(url, params=params, headers=headers, timeout=8)
        js = resp.json()
        data = js.get("data", [])
        return {"count": len(data)}
    except (requests.exceptions.RequestException, ValueError):
        return None


def _google_places_summary(name: str) -> Optional[Dict[str, object]]:
    key = os.getenv("GOOGLE_PLACES_API_KEY")
    if not key or requests is None:
        return None
    try:
        # Text Search
        url = "https://maps.googleapis.com/maps/api/place/textsearch/json"
        params = {"query": name, "key": key}
        resp = requests.get(url, params=params, timeout=8)
        js = resp.json()
        results = js.get("results", [])
        if not results:
            return None
        r0 = results[0]
        out: Dict[str, object] = {
            "name": r0.get("name"),
            "rating": r0.get("rating"),
            "user_ratings_total": r0.get("user_ratings_total"),
            "formatted_address": r0.get("formatted_address"),
        }
        return out
    except (requests.exceptions.RequestException, ValueError, KeyError, IndexError):
        return None


def _contains_any(haystack_list: Iterable[str], needles: List[str]) -> bool:
    """Liste içindeki öğelerden herhangi biri, verilen anahtarları içeriyor mu (case-insensitive)."""
    needles_ci = [n.strip().lower() for n in needles if n and n.strip()]
    if not needles_ci:
        return False
    for item in haystack_list:
        s = item.lower()
        if any(n in s for n in needles_ci):
            return True
    return False


def filter_reports(
    reports: List[CustomerReport],
    *,
    name_contains: Optional[str] = None,
    industry_contains: Optional[str] = None,
    pros_contains: Optional[str] = None,
    cons_contains: Optional[str] = None,
    has_website: Optional[bool] = None,
    include_keywords: Optional[List[str]] = None,
    exclude_keywords: Optional[List[str]] = None,
    min_keywords: Optional[int] = None,
) -> List[CustomerReport]:
    """
    Analiz raporlarını filtreler. Parametre verilmeyen kriterler uygulanmaz.

    name_contains: İsim içinde geçen alt string
    industry_contains: Sektör içinde geçen alt string
    pros_contains / cons_contains: Artı/Eksi maddelerinde geçen alt string
    has_website: True => sadece web sitesi olan, False => sadece olmayan
    include_keywords: Listedeki anahtarları içeren (kısa ya da long-tail) en az bir anahtar kelimesi olmalı
    exclude_keywords: Listedekilerden herhangi birini içerenleri hariç tut
    min_keywords: En az bu kadar kısa anahtar kelime (keywords) olmalı
    """
    def match(r: CustomerReport) -> bool:
        if name_contains:
            if name_contains.lower() not in r.name.lower():
                return False
        if industry_contains:
            ind = (r.industry or "").lower()
            if industry_contains.lower() not in ind:
                return False
        if pros_contains:
            if not _contains_any(r.pros, [pros_contains]):
                return False
        if cons_contains:
            if not _contains_any(r.cons, [cons_contains]):
                return False
        if has_website is not None:
            if has_website and not r.website:
                return False
            if (has_website is False) and r.website:
                return False
        if min_keywords is not None and min_keywords > 0:
            if len(r.keywords) < min_keywords:
                return False
        if include_keywords:
            # keywords + long_tail içinde arama
            if not _contains_any(list(r.keywords) + list(r.long_tail), include_keywords):
                return False
        if exclude_keywords:
            if _contains_any(list(r.keywords) + list(r.long_tail), exclude_keywords):
                return False
        return True

    return [r for r in reports if match(r)]


def export_reports_md(reports: List[CustomerReport], output_path: str) -> None:
    """Analiz sonuçlarını Markdown olarak daha profesyonel bir formatta dışa aktarır.

    Bölümler:
    - Kapak ve İçindekiler
    - Yönetici Özeti (KPI Tablosu)
    - Öne Çıkan Bulgular (Top sektörler/anahtar kelimeler, temel oranlar)
    - Öneriler (kural tabanlı kısa aksiyon listesi)
    - Müşteri Kartları (her müşteri için okunaklı kartlar)
    """
    from datetime import datetime

    lines: List[str] = []

    # Kapak
    gen_time = datetime.now().strftime("%Y-%m-%d %H:%M")
    lines.append("# Pazarlama Analiz Raporu")
    lines.append("")
    lines.append(f"Oluşturulma: {gen_time}")
    lines.append("Hazırlayan: Otomatik Analiz Aracı")
    lines.append("---")
    lines.append("")

    # Hızlı İçindekiler
    lines.append("## İçindekiler")
    lines.append("- [Yönetici Özeti](#yönetici-özeti)")
    lines.append("- [Öne Çıkan Bulgular](#öne-çıkan-bulgular)")
    lines.append("- [Öneriler](#öneriler)")
    lines.append("- [Müşteri Kartları](#müşteri-kartları)")
    lines.append("")

    # KPI'lar ve sayımlar
    total = len(reports)
    website_nonempty = sum(1 for r in reports if r.website)
    reachable_cnt = sum(1 for r in reports if r.website_report and r.website_report.reachable)
    social_any = sum(1 for r in reports if r.social)
    avg_kw = round(sum(len(r.keywords) for r in reports) / total, 2) if total else 0.0

    lines.append("## Yönetici Özeti")
    lines.append("")
    lines.append("| Metrik | Değer |")
    lines.append("|---|---:|")
    lines.append(f"| Toplam Kayıt | {total} |")
    lines.append(f"| Website'i Olan | {website_nonempty} |")
    lines.append(f"| Website Erişilebilir | {reachable_cnt} |")
    lines.append(f"| Sosyal Profili Olan | {social_any} |")
    lines.append(f"| Ort. Kısa KW Sayısı | {avg_kw} |")
    lines.append("")

    # Öne çıkan bulgular: Top sektörler ve anahtar kelimeler
    lines.append("## Öne Çıkan Bulgular")
    try:
        from collections import Counter
        # Sektörler
        ind_counter: Counter[str] = Counter()
        for r in reports:
            if r.industry:
                ind_counter[str(r.industry).strip()] += 1
        top_inds = ind_counter.most_common(5)
        # Anahtar kelimeler
        kw_counter: Counter[str] = Counter()
        for r in reports:
            for k in r.keywords:
                if k:
                    kw_counter[str(k).strip().lower()] += 1
            for k in r.long_tail:
                if k:
                    kw_counter[str(k).strip().lower()] += 1
        top_kws = kw_counter.most_common(10)

        if top_inds:
            lines.append("### En Sık Sektörler")
            lines.append("| Sektör | Adet |")
            lines.append("|---|---:|")
            for name, cnt in top_inds:
                lines.append(f"| {name} | {cnt} |")
            lines.append("")
        if top_kws:
            lines.append("### En Sık Anahtar Kelimeler")
            lines.append("| Anahtar Kelime | Adet |")
            lines.append("|---|---:|")
            for name, cnt in top_kws:
                lines.append(f"| {name} | {cnt} |")
            lines.append("")
    except Exception:
        # Bu bölüm opsiyonel; hata olursa atla
        pass

    # Öneriler (kurallar)
    lines.append("## Öneriler")
    recs: List[str] = []
    try:
        if total:
            website_ratio = website_nonempty / total if total else 0
            reachable_ratio = reachable_cnt / total if total else 0
            # Basit kural seti
            if website_ratio < 0.6:
                recs.append("Website varlığı düşük: kurumsal site/landing sayfaları için bir görünürlük programı planlayın.")
            if reachable_ratio < 0.8:
                recs.append("Site erişilebilirlik oranı hedefin altında: uptime, hosting ve SSL yapılandırmalarını gözden geçirin.")
            if avg_kw < 5:
                recs.append("Anahtar kelime kapsamı sınırlı: Kısa ve uzun kuyruk anahtar kelime setlerini genişletin.")
            # Metadata kalitesi
            meta_total = sum(1 for r in reports if r.website_report)
            meta_desc_bad = sum(
                1 for r in reports if r.website_report and (r.website_report.meta_desc_len_ok is False)
            )
            if meta_total and (meta_desc_bad / meta_total) > 0.3:
                recs.append("Meta açıklama uzunlukları yetersiz: SEO yönergelerine uygun açıklamalar üretin (140–160 karakter).")
        if not recs:
            recs.append("Genel görünüm olumlu. Gerekli görülen alanlarda hedefli iyileştirmeler planlayın.")
    except Exception:
        recs.append("Rapor metriklerine erişilemedi. Genel iyileştirme önerileri: web görünürlüğü ve içerik optimizasyonu.")
    for r_ in recs:
        lines.append(f"- {r_}")
    lines.append("")

    # Müşteri Kartları
    lines.append("## Müşteri Kartları")
    lines.append("")
    if reports:
        # Üstte özet tablo
        lines.append("| Müşteri | Sektör | Website | Kısa KW sayısı | Uzun Kuyruk | Erişilebilir |")
        lines.append("|---|---|---|---:|---:|:--:|")
        for r in reports:
            reachable = "" if r.website_report is None else ("Evet" if r.website_report.reachable else "Hayır")
            lines.append(
                f"| {r.name} | {r.industry or ''} | {r.website or ''} | {len(r.keywords)} | {len(r.long_tail)} | {reachable} |"
            )
        lines.append("")

    for r in reports:
        lines.append(f"### {r.name}")
        # Temel bilgiler tablo formatında
        lines.append("| Özellik | Değer |")
        lines.append("|---|---|")
        lines.append(f"| Sektör | {r.industry or '-'} |")
        lines.append(f"| Website | {r.website or '-'} |")
        if r.website_report is not None:
            wr = r.website_report
            lines.append(f"| Site Erişilebilir | {'Evet' if wr.reachable else 'Hayır'} |")
            if wr.https is not None:
                lines.append(f"| HTTPS | {'Evet' if wr.https else 'Hayır'} |")
            if wr.h1_present is not None:
                lines.append(f"| H1 Mevcut | {'Evet' if wr.h1_present else 'Hayır'} |")
        lines.append("")

        # Artılar / Eksiler
        lines.append("**Artılar**")
        if r.pros:
            for p in r.pros:
                lines.append(f"- {p}")
        else:
            lines.append("- (veri yok)")

        lines.append("")
        lines.append("**Eksiler**")
        if r.cons:
            for c in r.cons:
                lines.append(f"- {c}")
        else:
            lines.append("- (veri yok)")

        # Website incelemesi (detay)
        if r.website_report is not None:
            wr = r.website_report
            lines.append("")
            lines.append("**Website İncelemesi**")
            if wr.title is not None:
                ok = '✅' if wr.title_len_ok else '⚠️'
                lines.append(f"- Title ({ok}): {wr.title}")
            if wr.meta_desc is not None:
                ok = '✅' if wr.meta_desc_len_ok else '⚠️'
                lines.append(f"- Meta Description ({ok}): {wr.meta_desc}")
            if wr.canonical_present is not None:
                lines.append(f"- Canonical: {'Evet' if wr.canonical_present else 'Hayır'}")
            if wr.og_tags_present is not None:
                lines.append(f"- OpenGraph: {'Evet' if wr.og_tags_present else 'Hayır'}")
            if wr.analytics_present is not None:
                lines.append(f"- Analytics Kodu: {'Var' if wr.analytics_present else 'Yok'}")
            if wr.notes:
                lines.append(f"- Not: {wr.notes}")

        # Derin analiz
        if r.deep:
            lines.append("")
            lines.append("**Derin Analiz**")
            fy = r.deep.get("founded_year_guess")
            if fy:
                lines.append(f"- Kuruluş yılı (tahmin): {fy}")
            topics = r.deep.get("topics") or []
            if topics:
                lines.append("- Konu etiketleri: " + ", ".join(topics))
            if "sentiment_score" in r.deep:
                lines.append(f"- Duygu skoru: {r.deep.get('sentiment_score')}")
            ss = r.deep.get("social_summary") or {}
            if ss:
                lines.append(f"- Sosyal özet: platform={ss.get('platform_count', 0)}, erişilebilir={ss.get('reachable_count', 0)}")
            # Canlı sağlayıcılar özeti (kısa)
            live = r.deep.get("live") or {}
            if live:
                parts: List[str] = []
                if live.get("wayback"):
                    wb = live["wayback"]
                    parts.append(f"Wayback {'var' if wb.get('available') else 'yok'}")
                if live.get("rss"):
                    rss = live["rss"]
                    parts.append(f"RSS {rss.get('feed_url','')}")
                if live.get("youtube"):
                    parts.append("YouTube veri var")
                if live.get("twitter"):
                    parts.append("Twitter/X veri var")
                if live.get("google_places"):
                    gp = live["google_places"]
                    parts.append(f"Places rating={gp.get('rating','-')}")
                if parts:
                    lines.append("- Canlı sağlayıcılar: " + "; ".join(parts))

        # Anahtar kelimeler
        if r.keywords or r.long_tail:
            lines.append("")
            lines.append("**Anahtar Kelime Önerileri**")
            if r.keywords:
                lines.append("- Kısa kuyruk: " + ", ".join(r.keywords))
            if r.long_tail:
                lines.append("- Uzun kuyruk:")
                for lt in r.long_tail:
                    lines.append(f"  - {lt}")

        # Kişiselleştirilmiş teklif
        try:
            offer = ((r.deep or {}).get("personalized_offer") if r.deep else None)
            if offer:
                lines.append("")
                lines.append("**Kişiselleştirilmiş Teklif**")
                for ln in str(offer).splitlines():
                    lines.append(ln)
        except (AttributeError, TypeError, ValueError):
            pass

        lines.append("")

    # Windows/Notepad uyumu için BOM'lu UTF-8
    with open(output_path, "w", encoding="utf-8-sig") as f:
        f.write("\n".join(lines))


def export_reports_csv(reports: List[CustomerReport], output_path: str) -> None:
    """Analiz sonuçlarını CSV olarak dışa aktarır."""
    rows: List[Dict[str, object]] = []
    for r in reports:
        base = {
            "name": r.name,
            "industry": r.industry or "",
            "website": r.website or "",
            "pros": " | ".join(r.pros),
            "cons": " | ".join(r.cons) if r.cons else "",
        }
        if r.website_report:
            wr = r.website_report
            base.update({
                "reachable": wr.reachable,
                "https": wr.https if wr.https is not None else "",
                "title_len_ok": wr.title_len_ok if wr.title_len_ok is not None else "",
                "meta_desc_len_ok": wr.meta_desc_len_ok if wr.meta_desc_len_ok is not None else "",
                "h1_present": wr.h1_present if wr.h1_present is not None else "",
                "canonical_present": wr.canonical_present if wr.canonical_present is not None else "",
                "og_tags_present": wr.og_tags_present if wr.og_tags_present is not None else "",
                "analytics_present": wr.analytics_present if wr.analytics_present is not None else "",
            })
        if r.deep:
            base.update({
                "founded_year_guess": r.deep.get("founded_year_guess", ""),
                "sentiment_score": r.deep.get("sentiment_score", ""),
                "topics": ", ".join(r.deep.get("topics", [])),
                "social_platform_count": (r.deep.get("social_summary", {}) or {}).get("platform_count", ""),
                "social_reachable_count": (r.deep.get("social_summary", {}) or {}).get("reachable_count", ""),
            })
            # Canlı sağlayıcılar özeti (varsa)
            live = r.deep.get("live") or {}
            wb = live.get("wayback") or {}
            rss = live.get("rss") or {}
            yt = live.get("youtube") or {}
            tw = live.get("twitter") or {}
            gp = live.get("google_places") or {}
            base.update({
                "live_wayback_available": wb.get("available", ""),
                "live_wayback_timestamp": wb.get("timestamp", ""),
                "live_rss_feed": rss.get("feed_url", ""),
                "live_rss_items": len(rss.get("items", [])) if isinstance(rss.get("items"), list) else (rss.get("items", "") or 0),
                "live_youtube_count": yt.get("count", ""),
                "live_twitter_count": tw.get("count", ""),
                "live_google_places_rating": gp.get("rating", ""),
                "live_google_places_reviews": gp.get("user_ratings_total", ""),
            })
        # Keywords CSV alanları
        base["keywords"] = " | ".join(r.keywords)
        base["long_tail"] = " | ".join(r.long_tail)
        # Sosyal medya özet
        if r.social:
            base["social_platforms"] = ", ".join(sorted(r.social.keys()))
        else:
            base["social_platforms"] = ""

        rows.append(base)

    # Excel uyumluluğu için BOM'lu UTF-8 ve Avrupa yerelleri için ';' ayıracı
    pd.DataFrame(rows).to_csv(output_path, index=False, encoding="utf-8-sig", sep=';')


def export_reports_csv_tr(reports: List[CustomerReport], output_path: str) -> None:
    """Analiz sonuçlarını tamamen Türkçe başlıklarla CSV olarak dışa aktarır."""
    # Önce standart satır yapısını elde edip sonra başlıkları dönüştürelim
    rows: List[Dict[str, object]] = []
    for r in reports:
        base = {
            "Müşteri": r.name,
            "Sektör": r.industry or "",
            "Website": r.website or "",
            "Artılar": " | ".join(r.pros),
            "Eksiler": " | ".join(r.cons) if r.cons else "",
            "Kısa Anahtar Kelimeler": " | ".join(r.keywords),
            "Uzun Kuyruk Anahtarlar": " | ".join(r.long_tail),
            "Sosyal Platformlar": ", ".join(sorted(r.social.keys())) if r.social else "",
        }
        if r.website_report:
            wr = r.website_report
            base.update({
                "Website Erişilebilir": "Evet" if wr.reachable else "Hayır",
                "HTTPS": ("Evet" if wr.https else "Hayır") if wr.https is not None else "",
                "Title Uzunluğu Uygun": ("Evet" if wr.title_len_ok else "Hayır") if wr.title_len_ok is not None else "",
                "Meta Açıklama Uzunluğu Uygun": ("Evet" if wr.meta_desc_len_ok else "Hayır") if wr.meta_desc_len_ok is not None else "",
                "H1 Mevcut": ("Evet" if wr.h1_present else "Hayır") if wr.h1_present is not None else "",
                "Canonical": ("Evet" if wr.canonical_present else "Hayır") if wr.canonical_present is not None else "",
                "OpenGraph": ("Evet" if wr.og_tags_present else "Hayır") if wr.og_tags_present is not None else "",
                "Analitik Kodu": ("Var" if wr.analytics_present else "Yok") if wr.analytics_present is not None else "",
            })
        if r.deep:
            live = r.deep.get("live") or {}
            wb = live.get("wayback") or {}
            rss = live.get("rss") or {}
            yt = live.get("youtube") or {}
            tw = live.get("twitter") or {}
            gp = live.get("google_places") or {}
            ts = r.deep.get("title_search") or {}
            # Instagram özet (ilk uygun sonuç)
            ig_posts = ig_last = ig_likes = None
            try:
                for it in (ts.get("results") or []):
                    dom = str(it.get("domain") or "")
                    if "instagram.com" in dom:
                        st = it.get("instagram_stats") or {}
                        ig_posts = st.get("posts")
                        ig_last = st.get("last_post")
                        ig_likes = st.get("avg_likes_recent")
                        break
            except (AttributeError, KeyError, TypeError, ValueError):
                pass
            # Site özeti
            ssum = ts.get("site_summary") or {}
            site_has = ssum.get("has_site")
            site_reach = ssum.get("reachable") if site_has else None
            site_mod = ssum.get("modernity") if site_has else None
            # Başlık araması için canlı özet
            ts_live = ts.get("live") or {}
            ts_wb = ts_live.get("wayback") or {}
            ts_rss = ts_live.get("rss") or {}
            ts_yt = ts_live.get("youtube") or {}
            ts_tw = ts_live.get("twitter") or {}
            ts_gp = ts_live.get("google_places") or {}
            ts_socsum = ts.get("social_summary") or {}
            base.update({
                "Kuruluş Yılı (Tahmin)": r.deep.get("founded_year_guess", ""),
                "Duygu Skoru": r.deep.get("sentiment_score", ""),
                "Konu Etiketleri": ", ".join(r.deep.get("topics", [])),
                "Sosyal Platform Sayısı": (r.deep.get("social_summary", {}) or {}).get("platform_count", ""),
                "Erişilebilir Sosyal Platform": (r.deep.get("social_summary", {}) or {}).get("reachable_count", ""),
                "Wayback Kayıt Var": wb.get("available", ""),
                "Wayback Zaman Damgası": wb.get("timestamp", ""),
                "RSS Feed URL": rss.get("feed_url", ""),
                "RSS Öğeleri": len(rss.get("items", [])) if isinstance(rss.get("items"), list) else (rss.get("items", "") or 0),
                "YouTube Sonuç Sayısı": yt.get("count", ""),
                "Twitter/X Sonuç Sayısı": tw.get("count", ""),
                "Google Places Puan": gp.get("rating", ""),
                "Google Places Yorum Sayısı": gp.get("user_ratings_total", ""),
                "Başlık Araması Sonuç Sayısı": ts.get("result_count", ""),
                "Instagram Gönderi Sayısı": ig_posts if ig_posts is not None else "",
                "Instagram Son Gönderi": ig_last if ig_last is not None else "",
                "Instagram Ortalama Beğeni": ig_likes if ig_likes is not None else "",
                "Başlıkla Eşleşen Site Var": ("Evet" if site_has else ("Hayır" if site_has is not None else "")),
                "Eşleşen Site Erişilebilir": ("Evet" if site_reach else ("Hayır" if site_reach is not None else "")),
                "Eşleşen Site Türü": site_mod or "",
                "Başlık Araması Wayback Var": ts_wb.get("available", ""),
                "Başlık Araması Wayback Zamanı": ts_wb.get("timestamp", ""),
                "Başlık Araması RSS": ts_rss.get("feed_url", ""),
                "Başlık Araması RSS Öğeleri": len(ts_rss.get("items", [])) if isinstance(ts_rss.get("items"), list) else (ts_rss.get("items", "") or 0),
                "Başlık Araması YouTube": ts_yt.get("count", ""),
                "Başlık Araması Twitter/X": ts_tw.get("count", ""),
                "Başlık Araması Places Puan": ts_gp.get("rating", ""),
                "Başlık Araması Places Yorum": ts_gp.get("user_ratings_total", ""),
                "Başlık Araması Sosyal Sayısı": ts_socsum.get("platform_count", ""),
                "Başlık Araması Erişilebilir Sosyal": ts_socsum.get("reachable_count", ""),
            })
        # Kişiselleştirilmiş teklif (varsa)
        offer = ((r.deep or {}).get("personalized_offer") if r.deep else None)
        if offer:
            base["Kişiselleştirilmiş Teklif"] = str(offer)
        rows.append(base)

    pd.DataFrame(rows).to_csv(output_path, index=False, encoding="utf-8-sig", sep=';')


def export_reports_csv_tr_ansi(reports: List[CustomerReport], output_path: str) -> None:
    """Türkçe başlıklarla CSV'yi Windows-1254 (Türkçe ANSI) kodlamasıyla yazar.

    Not: Bu seçenek eski Excel kurulumlarında UTF-8'i doğru algılamayan durumlar için
    bir uyumluluk çıkışıdır. Emoji gibi bazı karakterler ANSI'de gösterilemeyebilir.
    """
    rows: List[Dict[str, object]] = []
    for r in reports:
        base = {
            "Müşteri": r.name,
            "Sektör": r.industry or "",
            "Website": r.website or "",
            "Artılar": " | ".join(r.pros),
            "Eksiler": " | ".join(r.cons) if r.cons else "",
            "Kısa Anahtar Kelimeler": " | ".join(r.keywords),
            "Uzun Kuyruk Anahtarlar": " | ".join(r.long_tail),
            "Sosyal Platformlar": ", ".join(sorted(r.social.keys())) if r.social else "",
        }
        if r.website_report:
            wr = r.website_report
            base.update({
                "Website Erişilebilir": "Evet" if wr.reachable else "Hayır",
                "HTTPS": ("Evet" if wr.https else "Hayır") if wr.https is not None else "",
                "Title Uzunluğu Uygun": ("Evet" if wr.title_len_ok else "Hayır") if wr.title_len_ok is not None else "",
                "Meta Açıklama Uzunluğu Uygun": ("Evet" if wr.meta_desc_len_ok else "Hayır") if wr.meta_desc_len_ok is not None else "",
                "H1 Mevcut": ("Evet" if wr.h1_present else "Hayır") if wr.h1_present is not None else "",
                "Canonical": ("Evet" if wr.canonical_present else "Hayır") if wr.canonical_present is not None else "",
                "OpenGraph": ("Evet" if wr.og_tags_present else "Hayır") if wr.og_tags_present is not None else "",
                "Analitik Kodu": ("Var" if wr.analytics_present else "Yok") if wr.analytics_present is not None else "",
            })
        if r.deep:
            live = r.deep.get("live") or {}
            wb = live.get("wayback") or {}
            rss = live.get("rss") or {}
            yt = live.get("youtube") or {}
            tw = live.get("twitter") or {}
            gp = live.get("google_places") or {}
            # Title search detayları
            ts = r.deep.get("title_search") or {}
            ig_posts = ig_last = ig_likes = None
            try:
                for it in (ts.get("results") or []):
                    dom = str(it.get("domain") or "")
                    if "instagram.com" in dom:
                        st = it.get("instagram_stats") or {}
                        ig_posts = st.get("posts")
                        ig_last = st.get("last_post")
                        ig_likes = st.get("avg_likes_recent")
                        break
            except (AttributeError, KeyError, TypeError, ValueError):
                pass
            ssum = ts.get("site_summary") or {}
            site_has = ssum.get("has_site")
            site_reach = ssum.get("reachable") if site_has else None
            site_mod = ssum.get("modernity") if site_has else None
            ts_live = ts.get("live") or {}
            ts_wb = ts_live.get("wayback") or {}
            ts_rss = ts_live.get("rss") or {}
            ts_yt = ts_live.get("youtube") or {}
            ts_tw = ts_live.get("twitter") or {}
            ts_gp = ts_live.get("google_places") or {}
            ts_socsum = ts.get("social_summary") or {}
            base.update({
                "Kuruluş Yılı (Tahmin)": r.deep.get("founded_year_guess", ""),
                "Duygu Skoru": r.deep.get("sentiment_score", ""),
                "Konu Etiketleri": ", ".join(r.deep.get("topics", [])),
                "Sosyal Platform Sayısı": (r.deep.get("social_summary", {}) or {}).get("platform_count", ""),
                "Erişilebilir Sosyal Platform": (r.deep.get("social_summary", {}) or {}).get("reachable_count", ""),
                "Wayback Kayıt Var": wb.get("available", ""),
                "Wayback Zaman Damgası": wb.get("timestamp", ""),
                "RSS Feed URL": rss.get("feed_url", ""),
                "RSS Öğeleri": len(rss.get("items", [])) if isinstance(rss.get("items"), list) else (rss.get("items", "") or 0),
                "YouTube Sonuç Sayısı": yt.get("count", ""),
                "Twitter/X Sonuç Sayısı": tw.get("count", ""),
                "Google Places Puan": gp.get("rating", ""),
                "Google Places Yorum Sayısı": gp.get("user_ratings_total", ""),
                "Başlık Araması Sonuç Sayısı": ts.get("result_count", ""),
                "Instagram Gönderi Sayısı": ig_posts if ig_posts is not None else "",
                "Instagram Son Gönderi": ig_last if ig_last is not None else "",
                "Instagram Ortalama Beğeni": ig_likes if ig_likes is not None else "",
                "Başlıkla Eşleşen Site Var": ("Evet" if site_has else ("Hayır" if site_has is not None else "")),
                "Eşleşen Site Erişilebilir": ("Evet" if site_reach else ("Hayır" if site_reach is not None else "")),
                "Eşleşen Site Türü": site_mod or "",
                "Başlık Araması Wayback Var": ts_wb.get("available", ""),
                "Başlık Araması Wayback Zamanı": ts_wb.get("timestamp", ""),
                "Başlık Araması RSS": ts_rss.get("feed_url", ""),
                "Başlık Araması RSS Öğeleri": len(ts_rss.get("items", [])) if isinstance(ts_rss.get("items"), list) else (ts_rss.get("items", "") or 0),
                "Başlık Araması YouTube": ts_yt.get("count", ""),
                "Başlık Araması Twitter/X": ts_tw.get("count", ""),
                "Başlık Araması Places Puan": ts_gp.get("rating", ""),
                "Başlık Araması Places Yorum": ts_gp.get("user_ratings_total", ""),
                "Başlık Araması Sosyal Sayısı": ts_socsum.get("platform_count", ""),
                "Başlık Araması Erişilebilir Sosyal": ts_socsum.get("reachable_count", ""),
            })
        rows.append(base)

    # Windows Türkçe yerel Excel için cp1254 uyumlu çıktı
    pd.DataFrame(rows).to_csv(output_path, index=False, encoding="cp1254", sep=';')


def export_reports_csv_simple(reports: List[CustomerReport], output_path: str) -> None:
    """Analiz sonuçlarını sade (minimal) CSV olarak dışa aktarır.

    Kolonlar: name, industry, website, reachable, short_keywords, long_tail_count, social_platforms
    Keywords alanı ilk 5 kısa kelimeyi virgülle ayrılmış formatta tutar.
    """
    rows: List[Dict[str, object]] = []
    for r in reports:
        reachable = "" if r.website_report is None else ("Yes" if r.website_report.reachable else "No")
        rows.append({
            "name": r.name,
            "industry": r.industry or "",
            "website": r.website or "",
            "reachable": reachable,
            "short_keywords": ", ".join(r.keywords[:5]),
            "long_tail_count": len(r.long_tail),
            "social_platforms": ", ".join(sorted(r.social.keys())) if r.social else "",
        })
    # Excel/TR uyumu: BOM + ';' ayıracı
    pd.DataFrame(rows).to_csv(output_path, index=False, encoding="utf-8-sig", sep=';')


def export_reports_excel(
    reports: List[CustomerReport],
    output_path: str,
    filters: Optional[Dict[str, object]] = None,
    raw_df: Optional[pd.DataFrame] = None,
    stage_callback: Optional[Callable[[str], None]] = None,
) -> None:
    """Analiz sonuçlarını Excel (XLSX) olarak dışa aktarır.

    Sheet'ler:
    - Summary: Müşteri bazlı özet
    - Details: Her müşteri için artılar/eksiler ve uzun kuyruk (madde madde)
    """
    rows: List[Dict[str, object]] = []
    for r in reports:
        base = {
            "name": r.name,
            "industry": r.industry or "",
            "website": r.website or "",
            "pros": " | ".join(r.pros),
            "cons": " | ".join(r.cons) if r.cons else "",
            "keywords": ", ".join(r.keywords),
            "long_tail": ", ".join(r.long_tail),
        }
        if r.website_report:
            wr = r.website_report
            base.update({
                "reachable": wr.reachable,
                "https": wr.https if wr.https is not None else "",
                "title": wr.title or "",
                "title_len_ok": wr.title_len_ok if wr.title_len_ok is not None else "",
                "meta_desc_len_ok": wr.meta_desc_len_ok if wr.meta_desc_len_ok is not None else "",
                "h1_present": wr.h1_present if wr.h1_present is not None else "",
                "canonical_present": wr.canonical_present if wr.canonical_present is not None else "",
                "og_tags_present": wr.og_tags_present if wr.og_tags_present is not None else "",
                "analytics_present": wr.analytics_present if wr.analytics_present is not None else "",
            })
        if r.deep:
            base.update({
                "founded_year_guess": r.deep.get("founded_year_guess", ""),
                "sentiment_score": r.deep.get("sentiment_score", ""),
                "topics": ", ".join(r.deep.get("topics", [])),
                "social_platform_count": (r.deep.get("social_summary", {}) or {}).get("platform_count", ""),
                "social_reachable_count": (r.deep.get("social_summary", {}) or {}).get("reachable_count", ""),
            })
            live = r.deep.get("live") or {}
            wb = live.get("wayback") or {}
            rss = live.get("rss") or {}
            yt = live.get("youtube") or {}
            tw = live.get("twitter") or {}
            gp = live.get("google_places") or {}
            base.update({
                "live_wayback_available": wb.get("available", ""),
                "live_wayback_timestamp": wb.get("timestamp", ""),
                "live_rss_feed": rss.get("feed_url", ""),
                "live_rss_items": len(rss.get("items", [])) if isinstance(rss.get("items"), list) else (rss.get("items", "") or 0),
                "live_youtube_count": yt.get("count", ""),
                "live_twitter_count": tw.get("count", ""),
                "live_google_places_rating": gp.get("rating", ""),
                "live_google_places_reviews": gp.get("user_ratings_total", ""),
            })
            # Title-search türevleri
            ts = r.deep.get("title_search") or {}
            # Instagram (ilk uygun sonuç)
            ig_posts = ig_last = ig_likes = None
            try:
                for it in (ts.get("results") or []):
                    dom = str(it.get("domain") or "")
                    if "instagram.com" in dom:
                        st = it.get("instagram_stats") or {}
                        ig_posts = st.get("posts")
                        ig_last = st.get("last_post")
                        ig_likes = st.get("avg_likes_recent")
                        break
            except (AttributeError, KeyError, TypeError, ValueError):
                pass
            ssum = ts.get("site_summary") or {}
            site_has = ssum.get("has_site")
            site_reach = ssum.get("reachable") if site_has else None
            site_mod = ssum.get("modernity") if site_has else None
            ts_live = ts.get("live") or {}
            ts_wb = ts_live.get("wayback") or {}
            ts_rss = ts_live.get("rss") or {}
            ts_yt = ts_live.get("youtube") or {}
            ts_tw = ts_live.get("twitter") or {}
            ts_gp = ts_live.get("google_places") or {}
            ts_socsum = ts.get("social_summary") or {}
            base.update({
                "title_search_result_count": ts.get("result_count", ""),
                "ig_posts": ig_posts if ig_posts is not None else "",
                "ig_last_post": ig_last if ig_last is not None else "",
                "ig_avg_likes": ig_likes if ig_likes is not None else "",
                "site_summary_has": site_has,
                "site_summary_reachable": site_reach,
                "site_summary_modernity": site_mod or "",
                "ts_live_wayback_available": ts_wb.get("available", ""),
                "ts_live_wayback_timestamp": ts_wb.get("timestamp", ""),
                "ts_live_rss_feed": ts_rss.get("feed_url", ""),
                "ts_live_rss_items": len(ts_rss.get("items", [])) if isinstance(ts_rss.get("items"), list) else (ts_rss.get("items", "") or 0),
                "ts_live_youtube_count": ts_yt.get("count", ""),
                "ts_live_twitter_count": ts_tw.get("count", ""),
                "ts_live_google_places_rating": ts_gp.get("rating", ""),
                "ts_live_google_places_reviews": ts_gp.get("user_ratings_total", ""),
                "ts_social_platform_count": ts_socsum.get("platform_count", ""),
                "ts_social_reachable_count": ts_socsum.get("reachable_count", ""),
            })
        # Sosyal medya platform listesi
        if r.social:
            base["social_platforms"] = ", ".join(sorted(r.social.keys()))
        else:
            base["social_platforms"] = ""
        # Kişiselleştirilmiş teklif (varsa)
        try:
            offer = ((r.deep or {}).get("personalized_offer") if r.deep else None)
            if offer:
                base["offer"] = str(offer)
        except (AttributeError, TypeError, ValueError):
            pass
        rows.append(base)

    # Summary DataFrame
    # Boş rapor durumunda tamamen boş sheet yerine en azından başlık satırları
    # ve bilgi satırı yazmak için kolonları önceden tanımlıyoruz.
    summary_columns = [
        "name", "industry", "website", "pros", "cons",
        "keywords", "long_tail", "reachable", "https", "title",
        "title_len_ok", "meta_desc_len_ok", "h1_present",
        "canonical_present", "og_tags_present", "analytics_present",
        "social_platforms", "founded_year_guess", "sentiment_score", "topics", "offer",
        "social_platform_count", "social_reachable_count",
        "live_wayback_available", "live_wayback_timestamp", "live_rss_feed", "live_rss_items",
        "live_youtube_count", "live_twitter_count", "live_google_places_rating", "live_google_places_reviews",
        # Title-search alanları
        "title_search_result_count", "ig_posts", "ig_last_post", "ig_avg_likes",
        "site_summary_has", "site_summary_reachable", "site_summary_modernity",
        "ts_live_wayback_available", "ts_live_wayback_timestamp", "ts_live_rss_feed", "ts_live_rss_items",
        "ts_live_youtube_count", "ts_live_twitter_count", "ts_live_google_places_rating", "ts_live_google_places_reviews",
        "ts_social_platform_count", "ts_social_reachable_count",
    ]
    if rows:
        df_summary = pd.DataFrame(rows, columns=summary_columns)
    else:
        # En azından başlıklar ve bir bilgi satırı olsun
        df_summary = pd.DataFrame([{"name": "No data (filters removed all or input empty)"}], columns=summary_columns)

    # Details: madde madde liste
    detail_rows: List[Dict[str, object]] = []
    for r in reports:
        for p in r.pros:
            detail_rows.append({"name": r.name, "section": "pro", "item": p})
        for c in r.cons:
            detail_rows.append({"name": r.name, "section": "con", "item": c})
        for lt in r.long_tail:
            detail_rows.append({"name": r.name, "section": "long_tail", "item": lt})

    df_details = pd.DataFrame(detail_rows)

    def _stage(msg: str) -> None:
        if stage_callback is not None:
            try:
                stage_callback(str(msg))
            except Exception:
                pass

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        # Title araması/Instagram istatistiklerini Summary'e eklemek için genişletme (opsiyonel alanlar yoksa sessiz geçer)
        def _augment_summary(df: pd.DataFrame) -> pd.DataFrame:
            # deep.title_search içeriği statik olarak eklenmediğinden burada mevcut değilse dokunma
            return df

        _stage("Rapor: Summary hazırlanıyor…")
        df_summary = _augment_summary(df_summary)
        df_summary.to_excel(writer, sheet_name="Summary", index=False)
        # Details boş kalırsa yine de sheet oluşturulur
        _stage("Rapor: Details yazılıyor…")
        if df_details.empty:
            df_details = pd.DataFrame(columns=["name", "section", "item"])
        df_details.to_excel(writer, sheet_name="Details", index=False)
        # Social sheet (opsiyonel)
        _stage("Rapor: Social yazılıyor…")
        social_rows: List[Dict[str, object]] = []
        for r in reports:
            if r.social:
                for plat, info in r.social.items():
                    social_rows.append({
                        "name": r.name,
                        "platform": plat,
                        "url": info.get("url", ""),
                        "reachable": info.get("reachable", ""),
                        "title": info.get("title", ""),
                        "notes": info.get("notes", ""),
                    })
        df_social = pd.DataFrame(social_rows)
        if df_social.empty:
            df_social = pd.DataFrame(columns=["name", "platform", "url", "reachable", "title", "notes"])
        df_social.to_excel(writer, sheet_name="Social", index=False)
        # AppliedFilters sheet (opsiyonel)
        if filters is not None:
            _stage("Rapor: UygulananFiltreler yazılıyor…")
            # Dinamik meta ekle
            from datetime import datetime
            meta: Dict[str, object] = {}
            if "original_count" not in filters:
                # Kullanıcı dışarıdan vermezse unknown olarak bırak
                meta["original_count"] = filters.get("original_count", "unknown")
            meta["filtered_count"] = len(reports)
            meta["generated_at"] = datetime.now().isoformat(timespec="seconds")
            meta["tool_version"] = "marketing_analyzer/1.0"
            # Birleştir
            merged: Dict[str, object] = {**filters, **meta}
            filt_items = [(k, ", ".join(v) if isinstance(v, (list, tuple)) else v) for k, v in merged.items()]
            df_filters = pd.DataFrame(filt_items, columns=["key", "value"])
            df_filters.to_excel(writer, sheet_name="AppliedFilters", index=False)

        # Overview: kısa özet (daha anlaşılır ilk bakış)
        try:
            _stage("Rapor: Overview & KPI hazırlanıyor…")
            total = len(reports)
            website_nonempty = sum(1 for r in reports if r.website)
            reachable_cnt = sum(1 for r in reports if r.website_report and r.website_report.reachable)
            social_any = sum(1 for r in reports if r.social)
            avg_kw = round(sum(len(r.keywords) for r in reports) / total, 2) if total else 0.0
            overview_rows = [
                {"metric": "Toplam Kayıt", "value": total},
                {"metric": "Website'i Olan", "value": website_nonempty},
                {"metric": "Website Erişilebilir", "value": reachable_cnt},
                {"metric": "Sosyal Profili Olan", "value": social_any},
                {"metric": "Ort. Kısa KW Sayısı", "value": avg_kw},
            ]
            if filters is not None:
                overview_rows.append({"metric": "Filtrelenmiş Kayıt", "value": len(reports)})
            df_overview = pd.DataFrame(overview_rows)
            df_overview.to_excel(writer, sheet_name="Overview", index=False)

            # Executive KPI sheet: oranlar ve SEO sağlık özeti
            try:
                def pct(a, b):
                    return (a / b) if b else 0.0
                kpi_rows = [
                    {"KPI": "Toplam Kayıt", "Değer": total},
                    {"KPI": "Website'i Olan (%)", "Değer": round(100 * pct(website_nonempty, total), 1)},
                    {"KPI": "Website Erişilebilir (%)", "Değer": round(100 * pct(reachable_cnt, total), 1)},
                    {"KPI": "Sosyal Profili Olan (%)", "Değer": round(100 * pct(social_any, total), 1)},
                    {"KPI": "Ort. Kısa KW Sayısı", "Değer": avg_kw},
                ]
                # SEO sağlık: eksik metrik sayıları
                missing_h1 = sum(1 for r in reports if (r.website_report and r.website_report.h1_present is False))
                missing_canonical = sum(1 for r in reports if (r.website_report and r.website_report.canonical_present is False))
                missing_og = sum(1 for r in reports if (r.website_report and r.website_report.og_tags_present is False))
                missing_analytics = sum(1 for r in reports if (r.website_report and r.website_report.analytics_present is False))
                non_https = sum(1 for r in reports if (r.website_report and r.website_report.https is False))
                seo_rows = [
                    {"Eksik SEO Öğesi": "H1", "Adet": missing_h1},
                    {"Eksik SEO Öğesi": "Canonical", "Adet": missing_canonical},
                    {"Eksik SEO Öğesi": "OpenGraph", "Adet": missing_og},
                    {"Eksik SEO Öğesi": "Analytics", "Adet": missing_analytics},
                    {"Eksik SEO Öğesi": "HTTPS Yok", "Adet": non_https},
                ]
                df_kpi = pd.DataFrame(kpi_rows)
                df_seo = pd.DataFrame(seo_rows)
                df_kpi.to_excel(writer, sheet_name="KPI", index=False)
                df_seo.to_excel(writer, sheet_name="SEOHealth", index=False)
            except Exception:
                pass

            # Top Industries and Top Keywords
            try:
                _stage("Rapor: Top listeler yazılıyor…")
                ind_vals = [str(r.industry).strip() for r in reports if getattr(r, 'industry', None)]
                df_ind = pd.Series(ind_vals).value_counts().reset_index()
                df_ind.columns = ["industry", "count"]
                df_ind_top = df_ind.head(50)
                df_ind_top.to_excel(writer, sheet_name="TopIndustries", index=False)

                from collections import Counter
                ckw = Counter()
                for r in reports:
                    for kw in (r.keywords or []):
                        if kw:
                            ckw[kw] += 1
                df_kw = pd.DataFrame(ckw.most_common(100), columns=["keyword", "count"]) if ckw else pd.DataFrame(columns=["keyword","count"])
                df_kw.to_excel(writer, sheet_name="TopKeywords", index=False)
            except Exception:
                pass
        except (TypeError, ValueError):
            # Overview oluşturulamazsa sessizce geç
            pass

        # CSV varyantlarını ve ham veriyi ekleyelim (tek dosyada hepsi bir arada)
        try:
            _stage("Rapor: CSV özet sekmeleri yazılıyor…")
            # CSV_EN eşdeğeri
            rows_en: List[Dict[str, object]] = []
            for r in reports:
                base = {
                    "name": r.name,
                    "industry": r.industry or "",
                    "website": r.website or "",
                    "pros": " | ".join(r.pros),
                    "cons": " | ".join(r.cons) if r.cons else "",
                }
                if r.website_report:
                    wr = r.website_report
                    base.update({
                        "reachable": wr.reachable,
                        "https": wr.https if wr.https is not None else "",
                        "title_len_ok": wr.title_len_ok if wr.title_len_ok is not None else "",
                        "meta_desc_len_ok": wr.meta_desc_len_ok if wr.meta_desc_len_ok is not None else "",
                        "h1_present": wr.h1_present if wr.h1_present is not None else "",
                        "canonical_present": wr.canonical_present if wr.canonical_present is not None else "",
                        "og_tags_present": wr.og_tags_present if wr.og_tags_present is not None else "",
                        "analytics_present": wr.analytics_present if wr.analytics_present is not None else "",
                    })
                if r.deep:
                    live = r.deep.get("live") or {}
                    wb = live.get("wayback") or {}
                    rss = live.get("rss") or {}
                    yt = live.get("youtube") or {}
                    tw = live.get("twitter") or {}
                    gp = live.get("google_places") or {}
                    base.update({
                        "founded_year_guess": r.deep.get("founded_year_guess", ""),
                        "sentiment_score": r.deep.get("sentiment_score", ""),
                        "topics": ", ".join(r.deep.get("topics", [])),
                        "social_platform_count": (r.deep.get("social_summary", {}) or {}).get("platform_count", ""),
                        "social_reachable_count": (r.deep.get("social_summary", {}) or {}).get("reachable_count", ""),
                        "live_wayback_available": wb.get("available", ""),
                        "live_wayback_timestamp": wb.get("timestamp", ""),
                        "live_rss_feed": rss.get("feed_url", ""),
                        "live_rss_items": len(rss.get("items", [])) if isinstance(rss.get("items"), list) else (rss.get("items", "") or 0),
                        "live_youtube_count": yt.get("count", ""),
                        "live_twitter_count": tw.get("count", ""),
                        "live_google_places_rating": gp.get("rating", ""),
                        "live_google_places_reviews": gp.get("user_ratings_total", ""),
                    })
                base["keywords"] = " | ".join(r.keywords)
                base["long_tail"] = " | ".join(r.long_tail)
                base["social_platforms"] = ", ".join(sorted(r.social.keys())) if r.social else ""
                rows_en.append(base)
            pd.DataFrame(rows_en).to_excel(writer, sheet_name="CSV_EN", index=False)

            # CSV_TR eşdeğeri
            rows_tr: List[Dict[str, object]] = []
            for r in reports:
                base = {
                    "Müşteri": r.name,
                    "Sektör": r.industry or "",
                    "Website": r.website or "",
                    "Artılar": " | ".join(r.pros),
                    "Eksiler": " | ".join(r.cons) if r.cons else "",
                    "Kısa Anahtar Kelimeler": " | ".join(r.keywords),
                    "Uzun Kuyruk Anahtarlar": " | ".join(r.long_tail),
                    "Sosyal Platformlar": ", ".join(sorted(r.social.keys())) if r.social else "",
                }
                if r.website_report:
                    wr = r.website_report
                    base.update({
                        "Website Erişilebilir": "Evet" if wr.reachable else "Hayır",
                        "HTTPS": ("Evet" if wr.https else "Hayır") if wr.https is not None else "",
                        "Title Uzunluğu Uygun": ("Evet" if wr.title_len_ok else "Hayır") if wr.title_len_ok is not None else "",
                        "Meta Açıklama Uzunluğu Uygun": ("Evet" if wr.meta_desc_len_ok else "Hayır") if wr.meta_desc_len_ok is not None else "",
                        "H1 Mevcut": ("Evet" if wr.h1_present else "Hayır") if wr.h1_present is not None else "",
                        "Canonical": ("Evet" if wr.canonical_present else "Hayır") if wr.canonical_present is not None else "",
                        "OpenGraph": ("Evet" if wr.og_tags_present else "Hayır") if wr.og_tags_present is not None else "",
                        "Analitik Kodu": ("Var" if wr.analytics_present else "Yok") if wr.analytics_present is not None else "",
                    })
                # Title-search ve live kısımlarını burada özetlemiyoruz; Summary/Details'da mevcut
                rows_tr.append(base)
            pd.DataFrame(rows_tr).to_excel(writer, sheet_name="CSV_TR", index=False)

            # CSV_SIMPLE eşdeğeri
            rows_simple: List[Dict[str, object]] = []
            for r in reports:
                reachable = "" if r.website_report is None else ("Yes" if r.website_report.reachable else "No")
                rows_simple.append({
                    "name": r.name,
                    "industry": r.industry or "",
                    "website": r.website or "",
                    "reachable": reachable,
                    "short_keywords": ", ".join(r.keywords[:5]),
                    "long_tail_count": len(r.long_tail),
                    "social_platforms": ", ".join(sorted(r.social.keys())) if r.social else "",
                })
            pd.DataFrame(rows_simple).to_excel(writer, sheet_name="CSV_SIMPLE", index=False)

            # HamVeri (girdi DataFrame'i)
            _stage("Rapor: HamVeri yazılıyor…")
            if raw_df is not None:
                try:
                    raw_df.to_excel(writer, sheet_name="HamVeri", index=False)
                except Exception:
                    pass
        except Exception:
            # Sheet ekleme başarısız olursa sessiz geç
            pass

        # Hafif biçimlendirme: başlık kalın, otomatik filtre, sabitleme ve yaklaşık sütun genişliği
        try:
            _stage("Rapor: Biçimlendirme uygulanıyor…")
            from openpyxl.utils import get_column_letter
            from openpyxl.styles import Font, PatternFill, Alignment
            from openpyxl.formatting.rule import ColorScaleRule
            wb = writer.book
            # Kapak sayfası
            try:
                cover = wb.create_sheet("Cover", 0)
                # Başlık
                cover.merge_cells("A1:E1")
                c = cover["A1"]
                c.value = "Pazarlama Analiz Raporu"
                c.font = Font(size=16, bold=True)
                c.alignment = Alignment(horizontal="left", vertical="center")
                # Meta bilgiler
                from datetime import datetime as _dt
                meta_rows = []
                meta_rows.append(("Oluşturulma", _dt.now().strftime("%Y-%m-%d %H:%M")))
                meta_rows.append(("Toplam Kayıt", len(reports)))
                if filters and isinstance(filters, dict):
                    inp = filters.get("input_file")
                    if inp:
                        meta_rows.append(("Girdi Dosyası", str(inp)))
                    # Filtre özeti (kısa)
                    short_keys = [
                        "name_contains","industry_contains","has_website","keyword_mode","keyword_terms","min_keywords",
                        "max_keywords","max_long_tail","web_analysis","deep_analysis","live_providers","ai_enrich",
                        "social_analysis","discover_online","no_filters"
                    ]
                    for k in short_keys:
                        if k in filters and filters.get(k) not in (None, [], ""):
                            meta_rows.append((k, ", ".join(filters[k]) if isinstance(filters[k], (list, tuple)) else filters[k]))
                # Yaz
                row_idx = 3
                cover["A2"].value = "Özet"
                cover["A2"].font = Font(bold=True)
                for key, val in meta_rows:
                    cover[f"A{row_idx}"].value = str(key)
                    cover[f"A{row_idx}"].font = Font(bold=True)
                    cover[f"B{row_idx}"].value = str(val)
                    row_idx += 1
                # Sütun genişlikleri
                cover.column_dimensions["A"].width = 28
                cover.column_dimensions["B"].width = 70
            except Exception:
                pass

            for sheet_name in ("Summary", "Details", "Social", "AppliedFilters", "Overview",
                               "CSV_EN", "CSV_TR", "CSV_SIMPLE", "HamVeri",
                               "TopIndustries", "TopKeywords", "KPI", "SEOHealth",
                               "Özet", "Detaylar", "Sosyal", "UygulananFiltreler", "GenelBakış"):
                if sheet_name in writer.sheets:
                    ws = writer.sheets[sheet_name]
                    # Freeze header
                    ws.freeze_panes = "A2"
                    # Auto filter
                    if ws.max_row and ws.max_column:
                        ws.auto_filter.ref = f"A1:{get_column_letter(ws.max_column)}{ws.max_row}"
                    # Header bold
                    try:
                        # Kurumsal başlık stili: mavi arka plan + beyaz kalın yazı
                        header_fill = PatternFill(start_color="FF0A5EBF", end_color="FF0A5EBF", fill_type="solid")
                        for cell in ws[1]:
                            cell.font = Font(bold=True, color="FFFFFFFF")
                            cell.alignment = Alignment(vertical="center")
                            cell.fill = header_fill
                        # Alternatif satır boyama (zebra)
                        fill = PatternFill(start_color="FFF7F9FA", end_color="FFF7F9FA", fill_type="solid")
                        for r in range(2, ws.max_row + 1):
                            if r % 2 == 0:
                                for cidx in range(1, ws.max_column + 1):
                                    ws.cell(row=r, column=cidx).fill = fill
                    except (AttributeError, TypeError):
                        pass
                    # Column widths
                    max_widths: Dict[int, int] = {}
                    for r in ws.iter_rows(min_row=1, max_row=min(ws.max_row, 200)):
                        for idx, cell in enumerate(r, start=1):
                            val = cell.value
                            length = len(str(val)) if val is not None else 0
                            if length > 60:
                                length = 60  # çok uzunları sınırlayalım
                            max_widths[idx] = max(max_widths.get(idx, 10), length + 2)
                    for idx, width in max_widths.items():
                        ws.column_dimensions[get_column_letter(idx)].width = float(width)

                    # KPI sayfasında yüzde içeren satırları yüzde biçimiyle göster
                    try:
                        if ws.title == "KPI" and ws.max_row >= 2:
                            for rr in range(2, ws.max_row + 1):
                                kpi_name = ws.cell(row=rr, column=1).value
                                val_cell = ws.cell(row=rr, column=2)
                                if isinstance(kpi_name, str) and "(%)" in kpi_name:
                                    # Sayı 0-100 aralığında; yüzde işaretini metin olarak ekleyen format
                                    val_cell.number_format = '0.0" %"'
                                elif isinstance(val_cell.value, (int, float)):
                                    val_cell.number_format = '0.0'
                    except Exception:
                        pass

                    # SEOHealth sayfasında adet sütununa 3 renkli ölçekli koşullu biçimlendirme uygula
                    try:
                        if ws.title == "SEOHealth" and ws.max_row >= 2:
                            rng = f"B2:B{ws.max_row}"
                            rule = ColorScaleRule(
                                start_type='min', start_color='FF63BE7B',
                                mid_type='percentile', mid_value=50, mid_color='FFFFFFBF',
                                end_type='max', end_color='FFF8696B'
                            )
                            ws.conditional_formatting.add(rng, rule)
                    except Exception:
                        pass
        except (ImportError, AttributeError, TypeError, ValueError):
            # Biçimlendirme isteğe bağlı; hata olursa sessiz geç
            pass

        # --- Türkçe sheet'ler (kullanıcı dostu) ---
        try:
            _stage("Rapor: Türkçe sayfalar hazırlanıyor…")
            # Summary TR
            def _bool_tr(v):
                return "Evet" if v is True else ("Hayır" if v is False else v)
            tr_map = {
                "name": "Müşteri",
                "industry": "Sektör",
                "website": "Website",
                "pros": "Artılar",
                "cons": "Eksiler",
                "keywords": "Kısa Anahtar Kelimeler",
                "long_tail": "Uzun Kuyruk Anahtarlar",
                "reachable": "Website Erişilebilir",
                "https": "HTTPS",
                "title": "Title",
                "title_len_ok": "Title Uzunluğu Uygun",
                "meta_desc_len_ok": "Meta Açıklama Uzunluğu Uygun",
                "h1_present": "H1 Mevcut",
                "canonical_present": "Canonical",
                "og_tags_present": "OpenGraph",
                "analytics_present": "Analitik Kodu",
                "social_platforms": "Sosyal Platformlar",
                "founded_year_guess": "Kuruluş Yılı (Tahmin)",
                "sentiment_score": "Duygu Skoru",
                "topics": "Konu Etiketleri",
                "offer": "Kişiselleştirilmiş Teklif",
                "social_platform_count": "Sosyal Platform Sayısı",
                "social_reachable_count": "Erişilebilir Sosyal Platform",
                "live_wayback_available": "Wayback Kayıt Var",
                "live_wayback_timestamp": "Wayback Zaman Damgası",
                "live_rss_feed": "RSS Feed URL",
                "live_rss_items": "RSS Öğeleri",
                "live_youtube_count": "YouTube Sonuç Sayısı",
                "live_twitter_count": "Twitter/X Sonuç Sayısı",
                "live_google_places_rating": "Google Places Puan",
                "live_google_places_reviews": "Google Places Yorum Sayısı",
                "title_search_result_count": "Başlık Araması Sonuç Sayısı",
                "ig_posts": "Instagram Gönderi Sayısı",
                "ig_last_post": "Instagram Son Gönderi",
                "ig_avg_likes": "Instagram Ortalama Beğeni",
                "site_summary_has": "Başlıkla Eşleşen Site Var",
                "site_summary_reachable": "Eşleşen Site Erişilebilir",
                "site_summary_modernity": "Eşleşen Site Türü",
                "ts_live_wayback_available": "Başlık Araması Wayback Var",
                "ts_live_wayback_timestamp": "Başlık Araması Wayback Zamanı",
                "ts_live_rss_feed": "Başlık Araması RSS",
                "ts_live_rss_items": "Başlık Araması RSS Öğeleri",
                "ts_live_youtube_count": "Başlık Araması YouTube",
                "ts_live_twitter_count": "Başlık Araması Twitter/X",
                "ts_live_google_places_rating": "Başlık Araması Places Puan",
                "ts_live_google_places_reviews": "Başlık Araması Places Yorum",
                "ts_social_platform_count": "Başlık Araması Sosyal Sayısı",
                "ts_social_reachable_count": "Başlık Araması Erişilebilir Sosyal",
            }
            df_sum_tr = df_summary.copy()
            for col in ("reachable","https","title_len_ok","meta_desc_len_ok","h1_present","canonical_present","og_tags_present","analytics_present"):
                if col in df_sum_tr.columns:
                    df_sum_tr[col] = df_sum_tr[col].map(_bool_tr)
            # Boole TR dönüşümü (title-search alanları)
            for col in ("site_summary_has","site_summary_reachable"):
                if col in df_sum_tr.columns:
                    df_sum_tr[col] = df_sum_tr[col].map(_bool_tr)
            df_sum_tr = df_sum_tr.rename(columns={k:v for k,v in tr_map.items() if k in df_sum_tr.columns})
            df_sum_tr.to_excel(writer, sheet_name="Özet", index=False)

            # Details TR
            df_det_tr = df_details.copy() if not df_details.empty else pd.DataFrame(columns=["name","section","item"])
            if not df_det_tr.empty:
                sec_map = {"pro":"Artı", "con":"Eksi", "long_tail":"Uzun Kuyruk"}
                df_det_tr["section"] = df_det_tr["section"].map(lambda x: sec_map.get(str(x), x))
            df_det_tr = df_det_tr.rename(columns={"name":"Müşteri","section":"Bölüm","item":"Öğe"})
            df_det_tr.to_excel(writer, sheet_name="Detaylar", index=False)

            # Social TR
            df_soc_tr = df_social.copy() if 'df_social' in locals() else pd.DataFrame(columns=["name","platform","url","reachable","title","notes"])
            if not df_soc_tr.empty:
                df_soc_tr = df_soc_tr.rename(columns={
                    "name":"Müşteri","platform":"Platform","url":"URL","reachable":"Erişilebilir","title":"Başlık","notes":"Notlar"
                })
                if "Erişilebilir" in df_soc_tr.columns:
                    df_soc_tr["Erişilebilir"] = df_soc_tr["Erişilebilir"].map(_bool_tr)
            df_soc_tr.to_excel(writer, sheet_name="Sosyal", index=False)

            # AppliedFilters TR
            if filters is not None:
                df_filters_tr = df_filters.copy() if 'df_filters' in locals() else pd.DataFrame(columns=["key","value"])
                df_filters_tr = df_filters_tr.rename(columns={"key":"Anahtar","value":"Değer"})
                df_filters_tr.to_excel(writer, sheet_name="UygulananFiltreler", index=False)

            # Overview TR
            if 'df_overview' in locals():
                df_over_tr = df_overview.rename(columns={"metric":"Metrik","value":"Değer"})
                df_over_tr.to_excel(writer, sheet_name="GenelBakış", index=False)
        except (KeyError, AttributeError, TypeError, ValueError):
            pass


def suggest_filters_from_df(df: pd.DataFrame) -> Dict[str, object]:
    """Girdi DataFrame'inden basit filtre önerileri üretir.

    Dönen sözlük anahtarları:
    - name_contains: Optional[str]
    - industry_contains: Optional[str]
    - has_website: Optional[bool]
    - include_keywords: List[str]
    - min_keywords: Optional[int]
    """
    ndf = _normalize_columns(df)

    # Website tahmini
    has_ws: Optional[bool] = None
    try:
        ws_series = ndf.get("website")
        if ws_series is not None:
            total = len(ws_series)
            non_empty = int(ws_series.fillna("").astype(str).str.strip().ne("").sum())
            if total > 0:
                ratio = non_empty / total
                if ratio >= 0.7:
                    has_ws = True
                elif ratio <= 0.3:
                    has_ws = False
    except (AttributeError, TypeError, ValueError):
        has_ws = None

    # Industry token analizi
    def tokenize_ind(s: str) -> list[str]:
        txt = re.sub(r"[^\wçğıöşüÇĞİÖŞÜ\s]", " ", s.lower())
        return [t for t in txt.split() if t and len(t) >= 3 and t not in TR_STOPWORDS]

    top_ind_token: Optional[str] = None
    include_kw: list[str] = []
    try:
        ind_series = ndf.get("industry")
        if ind_series is not None:
            from collections import Counter
            c: Counter[str] = Counter()
            for val in ind_series.fillna("").astype(str):
                for tok in tokenize_ind(val):
                    c[tok] += 1
            if c:
                top_ind_token = c.most_common(1)[0][0]
                # En çok geçen ilk 2 anahtar kelimeyi öner
                include_kw = [t for t, _ in c.most_common(2)]
    except (AttributeError, TypeError, ValueError):
        top_ind_token = None

    return {
        "name_contains": None,
        "industry_contains": top_ind_token,
        "has_website": has_ws,
        "include_keywords": include_kw,
        "min_keywords": 3 if include_kw else None,
    }

