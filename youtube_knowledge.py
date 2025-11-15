"""
YouTube bilgi modülü: Belirli konular için YouTube'dan video meta ve (varsa) transcript özetleri toplayıp
yerel bir bilgi deposu (JSON) üretir. Ardından basit "playbook" özetleri çıkarır.

Gereksinimler (opsiyonel):
- YOUTUBE_API_KEY (env)
- youtube-transcript-api (pip) - transcript için

Bu modül ana akışa opsiyonel bağlanır; anahtar yoksa veya kütüphane
kurulu değilse, mevcut bilgilerle en iyi çabayı gösterir.
"""
from __future__ import annotations
from typing import List, Dict, Optional
import os
import time
import json
import re

try:
    import requests  # type: ignore
except ImportError:
    requests = None  # type: ignore

# Basit TR/EN stopword seti
STOPWORDS = set([
    've','ile','için','icin','de','da','bu','bir','şu','o','gibi','olarak','mi','mı','mu','mü','çok','cok','az','en',
    'the','of','a','an','to','in','on','for','and','or','with','by','is','are','be','from'
])


def _yt_search_ids(query: str, max_results: int = 20, *, api_key: Optional[str], order: str = "viewCount") -> List[str]:
    if not api_key or requests is None:
        return []
    try:
        url = "https://www.googleapis.com/youtube/v3/search"
        params = {
            'part': 'snippet',
            'q': query,
            'type': 'video',
            'maxResults': max_results,
            'key': api_key,
            'safeSearch': 'none',
        }
        # En çok izlenenlere göre sırala (varsayılan: viewCount)
        if order:
            params['order'] = order
        r = requests.get(url, params=params, timeout=10)
        js = r.json()
        ids = [it.get('id', {}).get('videoId') for it in js.get('items', []) if (it.get('id', {}) or {}).get('videoId')]
        return [i for i in ids if i]
    except (requests.exceptions.RequestException, ValueError):
        return []


def _yt_fetch_videos(video_ids: List[str], *, api_key: Optional[str]) -> List[Dict[str, object]]:
    if not api_key or requests is None or not video_ids:
        return []
    try:
        url = "https://www.googleapis.com/youtube/v3/videos"
        params = {
            'part': 'snippet,contentDetails,statistics',
            'id': ','.join(video_ids[:50]),
            'key': api_key,
        }
        r = requests.get(url, params=params, timeout=10)
        js = r.json()
        out = []
        for it in js.get('items', []):
            sn = it.get('snippet', {}) or {}
            st = it.get('statistics', {}) or {}
            out.append({
                'videoId': it.get('id'),
                'title': sn.get('title'),
                'description': sn.get('description'),
                'channelTitle': sn.get('channelTitle'),
                'publishedAt': sn.get('publishedAt'),
                'tags': sn.get('tags') or [],
                'viewCount': int(str(st.get('viewCount', '0')) or 0) if st.get('viewCount') is not None else 0,
            })
        return out
    except (requests.exceptions.RequestException, ValueError):
        return []


def _try_transcript(video_id: str) -> Optional[str]:
    try:
        from youtube_transcript_api import YouTubeTranscriptApi  # type: ignore
    except ImportError:
        return None
    try:
        trs = YouTubeTranscriptApi.get_transcript(video_id, languages=['tr','en'])
        # İlk ~2-3 dakikalık bölümü özetlemek için sınırlı alın (yaklaşık 60 satır)
        texts = [x.get('text','') for x in trs[:60] if x.get('text')]
        txt = ' '.join(texts)
        # Temizleme
        txt = re.sub(r"\s+"," ", txt).strip()
        return txt or None
    except (KeyError, ValueError, RuntimeError):
        return None


def build_knowledge(topics: List[str], *, per_topic: int = 35) -> Dict[str, object]:
    api_key = os.getenv('YOUTUBE_API_KEY')
    knowledge: Dict[str, object] = {'built_at': int(time.time()), 'topics': {}, 'notes': ''}
    for topic in topics:
        # Her anahtar kelime için ayrı arama; viewCount'a göre sırala
        ids = _yt_search_ids(topic, max_results=min(50, max(per_topic, 35)), api_key=api_key, order="viewCount")
        vids = _yt_fetch_videos(ids, api_key=api_key)
        # Güvenilir sıralama için istatistiklere göre tekrar sırala ve ilk N'i al
        vids_sorted = sorted(vids, key=lambda x: int(x.get('viewCount', 0) or 0), reverse=True)[:per_topic]
        enriched = []
        for v in vids_sorted:
            vid = v.get('videoId')
            t = _try_transcript(str(vid)) if vid else None
            v = dict(v)
            if t:
                v['transcript_excerpt'] = t
            enriched.append(v)
        knowledge['topics'][topic] = enriched
    return knowledge


def save_knowledge(knowledge: Dict[str, object], path: str) -> None:
    with open(path, 'w', encoding='utf-8') as f:
        json.dump(knowledge, f, ensure_ascii=False, indent=2)


def load_knowledge(path: str) -> Optional[Dict[str, object]]:
    try:
        with open(path, 'r', encoding='utf-8') as f:
            return json.load(f)
    except (FileNotFoundError, OSError, json.JSONDecodeError, UnicodeDecodeError):
        return None


def _parse_video_id(url_or_id: str) -> Optional[str]:
    """YouTube URL ya da ID'den videoId çıkarır."""
    s = (url_or_id or '').strip()
    if not s:
        return None
    # Eğer doğrudan 11 karakterlik ID benzeri bir string ise
    if re.fullmatch(r"[A-Za-z0-9_-]{6,}", s):
        return s
    # Tipik URL formatları
    # https://www.youtube.com/watch?v=VIDEOID
    m = re.search(r"[?&]v=([A-Za-z0-9_-]{6,})", s)
    if m:
        return m.group(1)
    # https://youtu.be/VIDEOID
    m = re.search(r"youtu\.be/([A-Za-z0-9_-]{6,})", s)
    if m:
        return m.group(1)
    # embed gibi
    m = re.search(r"/embed/([A-Za-z0-9_-]{6,})", s)
    if m:
        return m.group(1)
    return None


def build_knowledge_from_ids(video_inputs: List[str]) -> Dict[str, object]:
    """Verilen video URL/ID listesinden bilgi deposu oluşturur (topic='custom')."""
    api_key = os.getenv('YOUTUBE_API_KEY')
    ids = []
    for it in (video_inputs or []):
        vid = _parse_video_id(str(it))
        if vid:
            ids.append(vid)
    vids = _yt_fetch_videos(ids, api_key=api_key) if ids else []
    enriched = []
    for v in vids:
        vid = v.get('videoId')
        t = _try_transcript(str(vid)) if vid else None
        v = dict(v)
        if t:
            v['transcript_excerpt'] = t
        enriched.append(v)
    return {'built_at': int(time.time()), 'topics': {'custom': enriched}, 'notes': 'custom ids'}


def merge_knowledge(a: Dict[str, object], b: Dict[str, object]) -> Dict[str, object]:
    """İki bilgi deposunu birleştirir (topics bazında)."""
    out = {'built_at': int(time.time()), 'topics': {}, 'notes': ''}
    ta = (a or {}).get('topics') or {}
    tb = (b or {}).get('topics') or {}
    topics: Dict[str, List[object]] = {}
    for k, v in ta.items():
        topics[k] = list(v or [])
    for k, v in tb.items():
        topics.setdefault(k, []).extend(list(v or []))
    out['topics'] = topics
    out['notes'] = 'merged'
    return out


def _tokenize(text: str) -> List[str]:
    text = text.lower()
    text = re.sub(r"[^\wçğıöşüÇĞİÖŞÜ\s]", " ", text)
    toks = [t for t in text.split() if t and t not in STOPWORDS and len(t) > 2]
    return toks


def summarize_playbooks(knowledge: Dict[str, object]) -> Dict[str, List[str]]:
    """Basit taktik/oyun kitabı çıkarımı: Sık geçen anahtar kelimelerden öneriler üretir."""
    topics = (knowledge.get('topics') or {}) if isinstance(knowledge, dict) else {}
    play: Dict[str, List[str]] = {}
    for topic, items in topics.items():
        freq: Dict[str, int] = {}
        for it in items or []:
            corpus = ' '.join([
                str(it.get('title') or ''),
                str(it.get('description') or ''),
                ' '.join(it.get('tags') or []),
                str(it.get('transcript_excerpt') or ''),
            ])
            for tok in _tokenize(corpus):
                freq[tok] = freq.get(tok, 0) + 1
        # Top n anahtar
        tops = sorted(freq.items(), key=lambda x: x[1], reverse=True)[:20]
        # Anahtarları basit önerilere dönüştür
        tactics = []
        for w, _ in tops:
            if topic.lower().startswith('dijital'):
                tactics.append(f"Dijital kampanyalarda '{w}' odağı ile A/B testleri yapın")
            elif 'otomasyon' in topic.lower():
                tactics.append(f"'{w}' adımını CRM/otomasyon akışına ekleyin")
            elif 'satış' in topic.lower():
                tactics.append(f"Satış görüşmelerinde '{w}' itirazını önceden adresleyin")
            elif 'ikna' in topic.lower():
                tactics.append(f"Mesajlarda '{w}' tetikleyicisini kullanın (sosyal kanıt/kıtlık gibi)")
            else:
                tactics.append(f"'{w}' odağında iyileştirme yapın")
        # Biraz kısalt
        play[topic] = tactics[:12]
    return play


def best_tactics_for_company(playbooks: Dict[str, List[str]], *, industry: Optional[str], website_quality: Optional[str], social_presence: int) -> List[str]:
    """Şirket sinyallerine göre playbook'tan en alakalı taktikleri seçer."""
    outs: List[str] = []
    for _topic, tacts in (playbooks or {}).items():
        bucket = []
        if industry and re.search(r"(yazılım|saas|bilişim|it|teknoloji)", industry, flags=re.I):
            bucket.extend([x for x in tacts if 'otomasyon' in x or 'A/B' in x])
        if website_quality and website_quality in ("Eski","Erişilemez"):
            bucket.extend([x for x in tacts if 'iyileştirme' in x or 'A/B' in x])
        if social_presence == 0:
            bucket.extend([x for x in tacts if 'sosyal' in x])
        # Varsayılan: en üst 3-4 taktik
        if not bucket:
            bucket = tacts[:4]
        outs.extend(bucket[:3])
    # uniq ve 8 öneri ile sınırla
    seen = set()
    uniq = []
    for x in outs:
        if x not in seen:
            uniq.append(x)
            seen.add(x)
        if len(uniq) >= 8:
            break
    return uniq
