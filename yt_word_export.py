#!/usr/bin/env python3
"""
YouTube özet sonuçlarını Word (DOCX) olarak dışa aktarır ve uygun yerlerde video görselleri ekler.

Kullanım:
  - Var olan bir JSON özeti .docx'e dönüştürmek:
      python yt_word_export.py --json path/to/youtube_summary_YYYYMMDD_HHMM.json [--out path/to/out.docx]

  - Doğrudan anahtar kelimelerle özet çıkarıp .docx üretmek:
      python yt_word_export.py --keywords "dijital pazarlama, otomasyon" [--per 35] [--out out.docx]

Notlar:
  - Görseller YouTube thumbnail uç noktalarından indirilir (maxres/hq/0-3). Ağ yoksa görseller atlanır.
  - python-docx gerekir. requirements.txt'ye eklendi.
"""
from __future__ import annotations

import argparse
import json
import os
import re
from io import BytesIO
from typing import Any, Dict, List

import requests

try:
    from docx import Document  # type: ignore
    from docx.shared import Inches  # type: ignore
except Exception:  # pragma: no cover
    raise SystemExit("python-docx kurulu değil. Lütfen 'pip install python-docx' ile kurun.")


def _extract_vid(url: str) -> str | None:
    try:
        pats = [r"v=([\w-]{11})", r"youtu\.be/([\w-]{11})", r"/shorts/([\w-]{11})"]
        for p in pats:
            m = re.search(p, url)
            if m:
                return m.group(1)
    except Exception:
        return None
    return None


def _thumb_urls(vid: str) -> List[str]:
    base = f"https://img.youtube.com/vi/{vid}"
    return [
        f"{base}/maxresdefault.jpg",
        f"{base}/sddefault.jpg",
        f"{base}/hqdefault.jpg",
        f"{base}/0.jpg",
        f"{base}/1.jpg",
        f"{base}/2.jpg",
        f"{base}/3.jpg",
    ]


def _fetch_first_ok(urls: List[str]) -> bytes | None:
    for u in urls:
        try:
            r = requests.get(u, timeout=8)
            if r.ok and r.content and len(r.content) > 5000:
                return r.content
        except Exception:
            continue
    return None


def export_youtube_summary_to_docx(result: Dict[str, Any], out_path: str, keywords: List[str] | None = None) -> None:
    doc = Document()
    doc.add_heading("YouTube Özet Raporu", level=0)

    if keywords:
        p = doc.add_paragraph()
        p.add_run("Anahtar kelimeler: ").bold = True
        p.add_run(", ".join(keywords))

    hi = result.get('highlights') or {}
    tops = hi.get('top_keywords') or []
    if tops:
        doc.add_heading("Öne Çıkan Anahtar Kelimeler", level=1)
        for k in tops:
            doc.add_paragraph(str(k), style='List Bullet')

    topics = result.get('topics') or {}
    for topic, items in topics.items():
        doc.add_heading(str(topic or 'Konu'), level=1)
        for it in (items or []):
            title = it.get('title') or 'Başlık yok'
            url = it.get('url') or ''
            views = it.get('viewCount')
            summary = it.get('summary') or ''
            kps = list(it.get('key_points') or [])

            doc.add_heading(title, level=2)
            if url:
                par = doc.add_paragraph()
                par.add_run("Bağlantı: ").bold = True
                par.add_run(url)
            if views is not None:
                par = doc.add_paragraph()
                par.add_run("İzlenme: ").bold = True
                par.add_run(str(views))

            vid = _extract_vid(url) if url else None
            if vid:
                img_bytes = _fetch_first_ok(_thumb_urls(vid))
                if img_bytes:
                    try:
                        doc.add_picture(BytesIO(img_bytes), width=Inches(5.5))
                    except Exception:
                        pass

            if summary:
                par = doc.add_paragraph()
                par.add_run("Özet: ").bold = True
                par.add_run(summary)

            if kps:
                doc.add_paragraph("Öne çıkan noktalar:")
                alt_imgs: List[bytes] = []
                if vid:
                    for u in _thumb_urls(vid)[3:6]:
                        b = _fetch_first_ok([u])
                        if b:
                            alt_imgs.append(b)
                for i, kp in enumerate(kps):
                    doc.add_paragraph(str(kp), style='List Bullet')
                    if alt_imgs and i in (1, 3, 5):
                        try:
                            doc.add_picture(BytesIO(alt_imgs[min((i-1)//2, len(alt_imgs)-1)]), width=Inches(4.5))
                        except Exception:
                            pass

    doc.save(out_path)


def main() -> None:
    ap = argparse.ArgumentParser(description="YouTube özetini Word'e aktar")
    ap.add_argument("--json", help="Var olan özet JSON dosyası yolu")
    ap.add_argument("--out", help="Çıktı DOCX dosyası yolu")
    ap.add_argument("--keywords", help="Anahtar kelimeler (virgülle)")
    ap.add_argument("--per", type=int, default=35, help="Her anahtar kelime için video sayısı (vars: 35)")
    args = ap.parse_args()

    result = None
    keywords = None

    if args.json:
        with open(args.json, "r", encoding="utf-8") as f:
            result = json.load(f)
    else:
        # Doğrudan API ile özet üret
        if not args.keywords:
            raise SystemExit("--json veya --keywords parametrelerinden biri zorunlu.")
        keywords = [x.strip() for x in args.keywords.split(',') if x.strip()]
        from youtube_summarizer import summarize_by_keywords  # type: ignore
        result = summarize_by_keywords(keywords, per_keyword=args.per)

    if result is None:
        raise SystemExit("Özet verisi bulunamadı.")

    out_path = args.out
    if not out_path:
        # Varsayılan: çalışma klasörüne zaman damgalı dosya
        base_dir = os.getcwd()
        out_path = os.path.join(base_dir, "youtube_summary.docx")

    export_youtube_summary_to_docx(result, out_path, keywords=keywords)
    print(f"DOCX kaydedildi: {out_path}")


if __name__ == "__main__":
    main()
