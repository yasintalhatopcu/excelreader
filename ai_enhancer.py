#!/usr/bin/env python3
"""AI destekli müşteri analizi zenginleştirme modülü.

Bu modül opsiyonel olarak (ortam değişkenleri veya parametre ile) 
pros/cons ve keyword önerilerini LLM (ör: OpenAI API) ile zenginleştirmek için tasarlanmıştır.

Tasarım İlkeleri:
- Bağımlılık: requests (standart + opsiyonel). Harici paket yok.
- Fail-safe: Her türlü hata durumunda orijinal (heuristic) sonuçlar döndürülür.
- Sınırlı token kullanımını teşvik için kısa prompt.
- Güvenlik: API anahtarı gereklidir (örn: OPENAI_API_KEY environment).

Kullanım:
    from ai_enhancer import AIEnhancer
    enhancer = AIEnhancer(api_key=os.getenv("OPENAI_API_KEY"))
    enriched = enhancer.enrich(name, industry, pros, cons, keywords, long_tail)

Dönen değer sözlüğünde ek alanlar:
- pros_ai, cons_ai, keywords_ai, long_tail_ai

Not: Gerçek OpenAI endpoint çağrısı taklit edilmiş basit bir stub ile başlar; 
isteğe göre production endpoint'e uyarlanabilir.
"""
from __future__ import annotations
import os
import json
from typing import List, Dict, Optional
import logging

try:
    import requests  # type: ignore
    from requests.exceptions import RequestException  # type: ignore
except ImportError:  # requests yoksa AI devre dışı
    requests = None  # type: ignore
    class RequestException(Exception):  # fallback tür
        pass

logger = logging.getLogger("AIEnhancer")

class AIEnhancer:
    def __init__(self, api_key: Optional[str]=None, provider: str="openai", model: str="gpt-4-mini") -> None:
        self.api_key = api_key or os.getenv("OPENAI_API_KEY")
        self.provider = provider
        self.model = model
        self.enabled = bool(self.api_key and requests)

    def enrich(
        self,
        name: str,
        industry: Optional[str],
        pros: List[str],
        cons: List[str],
        keywords: List[str],
        long_tail: List[str],
        timeout: int = 12,
    ) -> Dict[str, List[str]]:
        """LLM ile ek zenginleştirme. Hata durumunda boş listeler döner.
        """
        if not self.enabled:
            return {"pros_ai": [], "cons_ai": [], "keywords_ai": [], "long_tail_ai": []}

        prompt = (
            f"Firma: {name}\nSektör: {industry or '-'}\n"
            f"Heuristik Artılar: {pros}\nHeuristik Eksiler: {cons}\n"
            f"Mevcut Keywords: {keywords}\nMevcut Long-Tail: {long_tail}\n"
            "Kısa ve somut ekleme yap:\n"
            "1) 2 ek artı\n2) 2 ek eksi (gerçekçi)\n3) 5 ek keyword (benzersiz, kısa)\n4) 3 ek long-tail\nFormat: JSON {pros_ai:[..],cons_ai:[..],keywords_ai:[..],long_tail_ai:[..]}"
        )

        try:
            # Minimal OpenAI chat completion benzeri yapı (stub veya gerçek endpoint)
            url = os.getenv("OPENAI_API_URL", "https://api.openai.com/v1/chat/completions")
            headers = {
                "Authorization": f"Bearer {self.api_key}",
                "Content-Type": "application/json",
            }
            payload = {
                "model": self.model,
                "messages": [
                    {"role": "system", "content": "You are a concise marketing assistant."},
                    {"role": "user", "content": prompt},
                ],
                "temperature": 0.7,
                "max_tokens": 300,
            }
            resp = requests.post(url, headers=headers, json=payload, timeout=timeout)
            if resp.status_code != 200:
                logger.warning("AIEnhancer non-200 response: %s", resp.text[:200])
                return {"pros_ai": [], "cons_ai": [], "keywords_ai": [], "long_tail_ai": []}
            data = resp.json()
            # Chat completion biçimi
            content = data.get("choices", [{}])[0].get("message", {}).get("content", "")
            # İçerikten JSON yakalamaya çalış
            start = content.find("{")
            end = content.rfind("}")
            if start == -1 or end == -1:
                return {"pros_ai": [], "cons_ai": [], "keywords_ai": [], "long_tail_ai": []}
            raw = content[start:end+1]
            parsed = json.loads(raw)
            def norm_list(key: str, limit: int) -> List[str]:
                val = parsed.get(key, [])
                if not isinstance(val, list):
                    return []
                # Temizle
                cleaned: List[str] = []
                for x in val:
                    x = str(x).strip()
                    if x and x not in cleaned:
                        cleaned.append(x[:80])
                    if len(cleaned) >= limit:
                        break
                return cleaned
            return {
                "pros_ai": norm_list("pros_ai", 2),
                "cons_ai": norm_list("cons_ai", 2),
                "keywords_ai": norm_list("keywords_ai", 5),
                "long_tail_ai": norm_list("long_tail_ai", 3),
            }
        except (RequestException, json.JSONDecodeError, ValueError, KeyError) as e:
            logger.error("AIEnhancer error: %s", e)
            return {"pros_ai": [], "cons_ai": [], "keywords_ai": [], "long_tail_ai": []}

if __name__ == "__main__":
    # Basit manuel test (stub için başarısız olabilir)
    enh = AIEnhancer(api_key=os.getenv("OPENAI_API_KEY"))
    out = enh.enrich("Deneme Firma", "Yazılım", ["Ölçeklenebilir"], ["Rekabet yüksek"], ["yazılım","bulut"], ["yazılım fiyat"])
    print(out)
