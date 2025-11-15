#!/usr/bin/env python3
"""
Belirlenen konular için YouTube bilgi deposu oluşturur ve yt_knowledge.json dosyasına kaydeder.
Gerekli: YOUTUBE_API_KEY (env)
Opsiyonel: youtube-transcript-api (pip) - transcript için.

Kullanım:
    - Argümanlar ile:  python build_yt_knowledge.py "kelime1" "kelime 2" ...
    - Ayarlardan:      settings.json içinde "yt_topics": ["kelime1", "kelime 2", ...]
    - Hiçbiri yoksa:  varsayılan konu listesi kullanılır.
"""
from youtube_knowledge import build_knowledge, save_knowledge, summarize_playbooks
import sys
import json
from pathlib import Path

def _load_topics_from_settings(app_dir: Path) -> list[str]:
    cfg = app_dir / "settings.json"
    try:
        with open(cfg, "r", encoding="utf-8") as f:
            st = json.load(f)
        topics = st.get("yt_topics")
        if isinstance(topics, list) and topics:
            return [str(t) for t in topics if str(t).strip()]
    except (OSError, json.JSONDecodeError, UnicodeDecodeError):
        pass
    return []


def main():
    # 1) Komut satırı argümanları
    topics = [t for t in sys.argv[1:] if str(t).strip()]
    # 2) Ayarlardan oku
    if not topics:
        topics = _load_topics_from_settings(Path(__file__).resolve().parent)
    # 3) Varsayılanlar
    if not topics:
        topics = [
            "dijital pazarlama",
            "otomasyon",
            "satış teknikleri",
            "ikna teknikleri",
        ]
    print("YouTube bilgisini topluyor... (API anahtarı gerektiğini unutmayın)")
    kb = build_knowledge(topics, per_topic=35)
    save_knowledge(kb, "yt_knowledge.json")
    pb = summarize_playbooks(kb)
    print("Taktik/Playbook özetleri hazırlandı. Örnek:")
    for k, v in pb.items():
        print(f"- {k}: {len(v)} öneri")
    print("Tamamlandı: yt_knowledge.json")

if __name__ == "__main__":
    main()
