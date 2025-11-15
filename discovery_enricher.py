#!/usr/bin/env python3
"""İsimden (ör: Google Maps'te görünen işletme adı) temel çevrimiçi varlık keşfi.

Amaç: Yalnızca işletme adı varsa muhtemel web sitesi ve sosyal medya
hesaplarını tahmin ederek (ve opsiyonel HTTP kontrolü ile) listelemek.

Notlar & Sınırlamalar:
- Arama motoru HTML scraping yapmaz; ToS ihlali olmaması için doğrudan
  tahmin ve opsiyonel resmi API kullanımı (örn. Bing Web Search / SerpAPI) şeklinde.
- SERP API entegrasyonu için ortam değişkeni: SERPAPI_KEY veya BING_SEARCH_KEY.
- Bu modül yoksa veya anahtar yoksa sadece heuristik domain tahmini + hızlı reachability kontrolü yapar.
- Yüksek doğruluk gerektiren senaryolarda manuel doğrulama önerilir.

Kullanım:
    from discovery_enricher import discover_online_presence
    info = discover_online_presence("Akdeniz Mobilya")
    # info['website'], info['social'] -> platform:url

Geri dönen sözlük:
    {
        'website': Optional[str],
        'candidates': List[str],  # denenmiş domain adayları
        'social': { platform: url },
        'meta': { 'method': 'heuristic|api', 'errors': [...]} 
    }
"""
from __future__ import annotations
import os
import re
import logging
from typing import Dict, List, Optional

try:
    import requests  # type: ignore
except ImportError:
    requests = None  # type: ignore

logger = logging.getLogger("DiscoveryEnricher")

TURKISH_MAP = str.maketrans({
    'ç': 'c', 'ğ': 'g', 'ı': 'i', 'ö': 'o', 'ş': 's', 'ü': 'u',
    'Ç': 'c', 'Ğ': 'g', 'İ': 'i', 'Ö': 'o', 'Ş': 's', 'Ü': 'u'
})

SOCIAL_PLATFORMS = {
    'instagram': 'https://www.instagram.com/{handle}/',
    'twitter': 'https://x.com/{handle}',  # X (Twitter)
    'facebook': 'https://www.facebook.com/{handle}/',
    'linkedin': 'https://www.linkedin.com/company/{handle}/',
    'youtube': 'https://www.youtube.com/@{handle}',
    'tiktok': 'https://www.tiktok.com/@{handle}',
}

def _slugify(name: str) -> str:
    s = name.lower().translate(TURKISH_MAP)
    s = re.sub(r"[^a-z0-9]+", "-", s)
    s = re.sub(r"-+", "-", s).strip('-')
    return s

def _domain_candidates(name: str) -> List[str]:
    base = _slugify(name).replace('-', '')
    parts = [base]
    # Çok kelimeli isimler için ilk iki kelime kombinasyonu
    tokens = [t for t in _slugify(name).split('-') if t]
    if len(tokens) >= 2:
        parts.append("".join(tokens[:2]))
    # "group", "co" varyasyonları
    parts.extend([base + 'group', base + 'co'])
    domains: List[str] = []
    for p in parts:
        for ext in ('.com', '.com.tr', '.net', '.io'):
            domains.append(p + ext)
    # Benzersiz sırayı koru
    uniq: List[str] = []
    seen = set()
    for d in domains:
        if d not in seen:
            uniq.append(d)
            seen.add(d)
    return uniq

def _head_ok(url: str, timeout: int = 4) -> bool:
    if requests is None:
        return False
    try:
        resp = requests.head(url, timeout=timeout, allow_redirects=True)
        if resp.status_code < 400:
            return True
    except requests.exceptions.RequestException:
        return False
    return False

def _try_domains(candidates: List[str]) -> Optional[str]:
    for dom in candidates:
        for scheme in ("https://", "http://"):
            url = scheme + dom
            if _head_ok(url):
                return url
    return None

def _social_discovery(base_handle: str) -> Dict[str, str]:
    found: Dict[str, str] = {}
    if requests is None:
        return found
    for plat, tpl in SOCIAL_PLATFORMS.items():
        url = tpl.format(handle=base_handle)
        try:
            resp = requests.head(url, timeout=4, allow_redirects=True)
            if resp.status_code < 400:
                found[plat] = url
        except requests.exceptions.RequestException:
            continue
    return found

def discover_online_presence(name: str) -> Dict[str, object]:
    name = name.strip()
    meta_errors: List[str] = []
    method = 'heuristic'
    candidates = _domain_candidates(name)
    website = _try_domains(candidates)
    base_handle = _slugify(name).replace('-', '')[:30]
    social: Dict[str, str] = _social_discovery(base_handle) if base_handle else {}

    # Gelecekte: SERP API entegrasyonu (anahtar varsa domain doğruluğunu iyileştirme)
    serp_key = os.getenv('SERPAPI_KEY') or os.getenv('BING_SEARCH_KEY')
    if serp_key:
        # Şimdilik sadece meta işaretliyoruz; gerçek API çağrısı eklemek için genişletilebilir.
        method = 'heuristic+api-ready'

    return {
        'website': website,
        'candidates': candidates,
        'social': social,
        'meta': {
            'method': method,
            'errors': meta_errors,
        }
    }

if __name__ == '__main__':
    import json
    print(json.dumps(discover_online_presence("Akdeniz Mobilya"), ensure_ascii=False, indent=2))