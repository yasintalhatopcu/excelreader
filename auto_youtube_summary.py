#!/usr/bin/env python3
"""
YouTube Özeti Otomasyon Scripti

Kullanım örnekleri:
  python auto_youtube_summary.py --keywords "otomasyon, dijital pazarlama" --open-web true --prefer docx
  python auto_youtube_summary.py --ids-file video_list.txt

Ayarlar (settings.json):
- onedrive_subfolder: OneDrive altında alt klasör (vars: ExcelReader/Raporlar)
- open_onedrive_web: True/False, OneDrive webde açmayı dener
- open_web_prefer: docx | xlsx (vars: docx)
- output_name_template_youtube: temel ad (vars: youtube_summary_{timestamp})
- docx_logo_path: Kapakta logo dosyası (opsiyonel)
- ms_graph_access_token: OneDrive paylaşım linki için (opsiyonel)

Gereksinimler: pandas, openpyxl, python-docx, requests
"""
from __future__ import annotations
import argparse
import json
import os
from datetime import datetime
from pathlib import Path
from typing import Optional, List, Dict

import pandas as pd

try:
    import requests as _req  # type: ignore
except Exception:
    _req = None  # type: ignore

try:
    from docx import Document  # type: ignore
    from docx.shared import Inches, Pt, RGBColor  # type: ignore
    from docx.enum.text import WD_ALIGN_PARAGRAPH  # type: ignore
except Exception:
    Document = None  # type: ignore

from youtube_summarizer import summarize_by_keywords, summarize_by_ids  # type: ignore

HERE = Path(__file__).parent


def load_settings() -> dict:
    defaults = {
        "onedrive_subfolder": os.path.join("ExcelReader", "Raporlar"),
        "open_onedrive_web": True,
        "open_web_prefer": "docx",
        "output_name_template_youtube": "youtube_summary_{timestamp}",
        "docx_logo_path": None,
        "ms_graph_access_token": None,
    }
    cfg = HERE / "settings.json"
    data: dict | None = None
    try:
        if cfg.exists():
            with open(cfg, "r", encoding="utf-8") as f:
                raw = json.load(f)
                if isinstance(raw, dict):
                    data = raw
    except Exception:
        data = None
    # api_keys içindekileri düz köke çıkarmıyoruz; yalnızca behavoir anahtarlarını kullanıyoruz
    return {**defaults, **(data or {})}


def onedrive_root() -> Optional[str]:
    try:
        for k in ("OneDrive", "OneDriveConsumer", "OneDriveCommercial"):
            p = os.environ.get(k)
            if p and os.path.isdir(p):
                return p
    except Exception:
        pass
    return None


def safe_base_name(tmpl: str, stamp: str) -> str:
    base = str(tmpl).replace("{timestamp}", stamp)
    for ch in "\\/:*?\"<>|":
        base = base.replace(ch, "_")
    return base


def try_open_onedrive_web_no_token(file_path: str) -> bool:
    # Basit yaklaşım: Windows'ta OneDrive shell verb tetiklemek yerine sadece os.startfile ile klasörü açmayı deneyebiliriz.
    # Script tarafında tarayıcı açılması kritik değil; GUI bu işi daha iyi yapıyor.
    try:
        if os.name == "nt":
            os.startfile(file_path)  # type: ignore[attr-defined]
            return True
    except Exception:
        pass
    return False


def _hex_to_rgb(color_hex: str) -> tuple[int, int, int]:
    try:
        s = (color_hex or "").lstrip('#')
        if len(s) == 6:
            return int(s[0:2], 16), int(s[2:4], 16), int(s[4:6], 16)
    except Exception:
        pass
    return (14, 165, 233)


def build_docx(result: Dict[str, object], keywords: List[str], docx_path: str, logo_path: Optional[str], accent_hex: str = "#0ea5e9") -> bool:
    if Document is None:
        return False
    try:
        doc = Document()
        # Kapak
        if logo_path and os.path.isfile(logo_path):
            p_logo = doc.add_paragraph()
            r_logo = p_logo.add_run()
            try:
                r_logo.add_picture(logo_path, width=Inches(1.4))
                p_logo.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            except Exception:
                pass
        p_title = doc.add_paragraph()
        run_title = p_title.add_run("YouTube Özet Raporu")
        run_title.bold = True
        run_title.font.size = Pt(28)
        run_title.font.name = "Calibri"
        try:
            r, g, b = _hex_to_rgb(accent_hex)
            run_title.font.color.rgb = RGBColor(r, g, b)
        except Exception:
            pass
        p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_date = doc.add_paragraph()
        p_date.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r_date = p_date.add_run(datetime.now().strftime("%d.%m.%Y"))
        r_date.font.size = Pt(11)
        if keywords:
            p_kw = doc.add_paragraph()
            p_kw.alignment = WD_ALIGN_PARAGRAPH.CENTER
            r_kw = p_kw.add_run(", ".join(keywords))
            r_kw.font.size = Pt(11)
        doc.add_page_break()
        # İçerik
        hi = result.get('highlights') or {}
        tops = hi.get('top_keywords') or []
        if tops:
            doc.add_heading("Öne Çıkan Anahtar Kelimeler", level=1)
            for k in tops:
                doc.add_paragraph(str(k), style='List Bullet')
        import re
        from io import BytesIO as _BytesIO
        def _extract_vid(url: str) -> Optional[str]:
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
        def _fetch_first_ok(urls: List[str]) -> Optional[bytes]:
            if _req is None:
                return None
            for u in urls:
                try:
                    r = _req.get(u, timeout=8)
                    if r.ok and r.content and len(r.content) > 5000:
                        return r.content
                except Exception:
                    continue
            return None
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
                            doc.add_picture(_BytesIO(img_bytes), width=Inches(5.5))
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
                                doc.add_picture(_BytesIO(alt_imgs[min((i-1)//2, len(alt_imgs)-1)]), width=Inches(4.5))
                            except Exception:
                                pass
        doc.save(docx_path)
        return True
    except Exception:
        return False


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--keywords", type=str, default="", help="Virgülle ayrılmış anahtar kelimeler")
    ap.add_argument("--ids-file", type=str, default="", help="Satır satır video URL/ID listesi")
    ap.add_argument("--open-web", type=str, default="true", help="OneDrive'da webde açmayı dene (true/false)")
    ap.add_argument("--prefer", type=str, default="docx", help="Webde açarken tercih edilen: docx|xlsx")
    args = ap.parse_args()

    settings = load_settings()
    kw_list = [k.strip() for k in (args.keywords or '').split(',') if k.strip()]
    ids_list: List[str] = []
    if args.ids_file and os.path.isfile(args.ids_file):
        try:
            with open(args.ids_file, 'r', encoding='utf-8') as f:
                ids_list = [line.strip() for line in f if line.strip()]
        except Exception:
            ids_list = []

    if not kw_list and not ids_list:
        print("Anahtar kelime veya ID listesi gereklidir.")
        return 2

    result: Optional[Dict[str, object]] = None
    if kw_list:
        result = summarize_by_keywords(kw_list, per_keyword=35)
    if ids_list:
        ids_res = summarize_by_ids(ids_list)
        if result is None:
            result = ids_res
        else:
            try:
                topics = result.get('topics', {})
                for k, v in (ids_res.get('topics') or {}).items():
                    topics[k] = v
                result['topics'] = topics
            except Exception:
                pass

    if result is None:
        print("YouTube özeti üretilemedi (API anahtarı veya ağ).")
        return 3

    # Kayıt konumu
    od_root = onedrive_root()
    use_onedrive = bool(od_root)
    if use_onedrive:
        sub = settings.get("onedrive_subfolder") or os.path.join("ExcelReader", "Raporlar")
        base_dir = os.path.join(od_root or "", sub)
    else:
        base_dir = os.path.abspath(os.getcwd())
    try:
        os.makedirs(base_dir, exist_ok=True)
    except OSError:
        pass

    stamp = datetime.now().strftime("%Y%m%d_%H%M")
    base_name = safe_base_name(settings.get("output_name_template_youtube") or "youtube_summary_{timestamp}", stamp)
    xlsx = os.path.join(base_dir, f"{base_name}.xlsx")
    jsn = os.path.join(base_dir, f"{base_name}.json")
    docx_path = os.path.join(base_dir, f"{base_name}.docx")

    # JSON
    try:
        with open(jsn, 'w', encoding='utf-8') as f:
            json.dump(result, f, ensure_ascii=False, indent=2)
    except Exception:
        pass

    # XLSX
    save_ok = False
    try:
        with pd.ExcelWriter(xlsx, engine='openpyxl') as writer:
            hi = result.get('highlights') or {}
            df_hi = pd.DataFrame({'TopKeywords': (hi.get('top_keywords') or [])})
            df_hi.to_excel(writer, sheet_name='Highlights', index=False)
            topics = result.get('topics') or {}
            for topic, items in topics.items():
                rows = []
                for it in items or []:
                    rows.append({
                        'Title': it.get('title'),
                        'Views': it.get('viewCount'),
                        'URL': it.get('url'),
                        'Summary': it.get('summary'),
                        'KeyPoints': '\n• ' + '\n• '.join(it.get('key_points') or []) if (it.get('key_points') or []) else ''
                    })
                df = pd.DataFrame(rows)
                name = str(topic)[:28] or 'Topic'
                writer.book.create_sheet(title=f"YT_{name}")
                df.to_excel(writer, sheet_name=f"YT_{name}", index=False)
        save_ok = True
    except Exception:
        save_ok = False

    # DOCX
    docx_ok = build_docx(result, kw_list, docx_path, settings.get("docx_logo_path"))

    print("YouTube özeti kaydedildi:")
    print("-", xlsx)
    print("-", jsn)
    if docx_ok:
        print("-", docx_path)

    # Webde açma (isteğe bağlı, basit)
    open_web = str(args.open_web).lower() in ("1", "true", "yes") and bool(settings.get("open_onedrive_web", True))
    if use_onedrive and open_web:
        prefer = (args.prefer or settings.get("open_web_prefer") or "docx").lower()
        target = docx_path if (prefer == "docx" and docx_ok) else xlsx
        # Script düzeyinde tokenli paylaşım uygulanmadı; doğrudan dosyayı açıyoruz.
        try_open_onedrive_web_no_token(target)

    return 0 if save_ok else 1


if __name__ == "__main__":
    raise SystemExit(main())
