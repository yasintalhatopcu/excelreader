#!/usr/bin/env python3
"""Gelişmiş dosya okuma yardımcıları.

read_csv_smart: Türkçe karakterleri bozmayacak şekilde farklı encoding ve ayraç
senaryolarını dayanıklı şekilde dener. Gerekirse opsiyonel encoding tespiti
(`chardet` veya `charset_normalizer` yüklüyse) yapar.

Deneme sırası:
1) Otomatik ayracı bulma: sep=None, engine='python' + yaygın Türkçe kodlamalar (utf-8, utf-8-sig, cp1254, iso-8859-9, latin1)
2) Sabit ayraç denemeleri: ',', ';', '\t' + aynı kodlamalar
3) Opsiyonel: chardet/charset_normalizer ile tahmin edilirse o kodlamayla tekrar dene

Not: Orijinal dosya "?" karakterleriyle bozulmuş kaydedilmişse, bilgi kaybı olduğu
için geri döndürülemez. Bu yardımcı yalnızca dosyanın orijinal baytlarını doğru
yorumlamaya odaklanır ve yeni bir bozulma yaratmaz.
"""
from __future__ import annotations
import pandas as pd
from typing import List, Optional
 

ENCODINGS: List[str] = [
    "utf-8",
    "utf-8-sig",
    "cp1254",        # Windows Türkçe
    "windows-1254",  # eş anlamlı
    "iso-8859-9",    # Latin-5 Türkçe
    "latin1",        # genel fallback (kayıpsız bayt aktarımı)
]
SEPARATORS: List[str] = [",", ";", "\t", "|"]


def _detect_encoding(path: str) -> Optional[str]:
    """chardet veya charset_normalizer ile encoding tahmini (opsiyonel).

    Dönüş: bulunduysa encoding adı, aksi halde None.
    """
    raw: bytes
    try:
        # En fazla ~1.5MB oku (tahmin için yeterli)
        with open(path, "rb") as f:
            raw = f.read(1_500_000)
    except OSError:
        return None

    # chardet önce
    try:
        import chardet  # type: ignore
    except ImportError:
        chardet = None  # type: ignore
    if chardet is not None:  # type: ignore
        res = chardet.detect(raw)  # type: ignore
        enc = (res or {}).get("encoding") if isinstance(res, dict) else None
        if isinstance(enc, str) and enc:
            return enc

    # charset_normalizer sonra
    try:
        from charset_normalizer import from_bytes  # type: ignore
    except ImportError:
        from_bytes = None  # type: ignore
    if from_bytes is not None:  # type: ignore
        md = from_bytes(raw)  # type: ignore
        if md and md.best():
            enc = md.best().encoding
            if isinstance(enc, str) and enc:
                return enc

    return None


def read_csv_smart(path: str, *, fallback_to_python_engine: bool = True) -> pd.DataFrame:
    last_error: Exception | None = None

    # İlk hızlı deneme: otomatik ayracı bul (engine='python')
    if fallback_to_python_engine:
        for enc in ENCODINGS:
            try:
                return pd.read_csv(path, sep=None, engine='python', encoding=enc)
            except (pd.errors.ParserError, UnicodeDecodeError, OSError, ValueError) as e:
                last_error = e

    # Belirli ayraç kombinasyonlarını dene
    for enc in ENCODINGS:
        for sep in SEPARATORS:
            try:
                return pd.read_csv(path, sep=sep, encoding=enc)
            except (pd.errors.ParserError, UnicodeDecodeError, OSError, ValueError) as e:
                last_error = e
                continue

    # Opsiyonel: Encoding tahmini
    guess = _detect_encoding(path)
    if guess:
        # Önce otomatik ayracı dene
        try:
            return pd.read_csv(path, sep=None, engine='python', encoding=guess)
        except (pd.errors.ParserError, UnicodeDecodeError, OSError, ValueError):
            # Sonra sabit ayraçlar
            for sep in SEPARATORS:
                try:
                    return pd.read_csv(path, sep=sep, encoding=guess)
                except (pd.errors.ParserError, UnicodeDecodeError, OSError, ValueError) as e2:
                    last_error = e2
                    continue

    raise RuntimeError(f"CSV okunamadı. Son hata: {last_error}")

__all__ = ["read_csv_smart"]
