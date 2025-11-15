"""
YouTube video özetleyici: Anahtar kelimelerle (ayrı ayrı) arama yapar, en çok izlenen
ilk N videoyu seçer, transcript (varsa) çekip önemli noktaları çıkartır.

Gereksinimler (opsiyonel):
- requests (YouTube API çağrıları için)
- youtube-transcript-api (transkript için)
- YOUTUBE_API_KEY (ortam değişkeni) – arama için gerekli
"""
from __future__ import annotations
from typing import List, Dict, Optional, Tuple, Callable
import os
import re
import time

try:
    import requests  # type: ignore
except ImportError:  # pragma: no cover - çevreye göre değişebilir
    requests = None  # type: ignore

# Türkçe/İngilizce basit stopword listesi
STOPWORDS = set([
    've','ile','için','icin','de','da','bu','bir','şu','o','gibi','olarak','mi','mı','mu','mü','çok','cok','az','en',
    'the','of','a','an','to','in','on','for','and','or','with','by','is','are','be','from'
])


def _yt_search_ids_by_keyword(keyword: str, *, api_key: Optional[str], limit: int = 50) -> List[str]:
    if not api_key or requests is None:
        return []
    try:
        url = "https://www.googleapis.com/youtube/v3/search"
        params = {
            'part': 'snippet',
            'q': keyword,
            'type': 'video',
            'maxResults': min(50, max(1, limit)),
            'order': 'viewCount',
            'key': api_key,
            'safeSearch': 'none',
        }
        r = requests.get(url, params=params, timeout=12)
        js = r.json()
        ids = [it.get('id', {}).get('videoId') for it in js.get('items', []) if (it.get('id', {}) or {}).get('videoId')]
        return [i for i in ids if i]
    except Exception:  # ağ/JSON hataları
        return []


def _yt_video_details(video_ids: List[str], *, api_key: Optional[str]) -> List[Dict[str, object]]:
    if not api_key or requests is None or not video_ids:
        return []
    try:
        url = "https://www.googleapis.com/youtube/v3/videos"
        params = {
            'part': 'snippet,statistics,contentDetails',
            'id': ','.join(video_ids[:50]),
            'key': api_key,
        }
        r = requests.get(url, params=params, timeout=12)
        js = r.json()
        out = []
        for it in js.get('items', []) or []:
            sn = it.get('snippet', {}) or {}
            st = it.get('statistics', {}) or {}
            vid = it.get('id')
            out.append({
                'videoId': vid,
                'title': sn.get('title'),
                'description': sn.get('description'),
                'channelTitle': sn.get('channelTitle'),
                'publishedAt': sn.get('publishedAt'),
                'viewCount': int(str(st.get('viewCount', '0')) or 0) if st.get('viewCount') is not None else 0,
                'url': f"https://www.youtube.com/watch?v={vid}" if vid else None,
            })
        return out
    except Exception:
        return []


def _fetch_transcript(video_id: str) -> Optional[str]:
    try:
        from youtube_transcript_api import YouTubeTranscriptApi  # type: ignore
    except ImportError:
        return None
    try:
        trs = YouTubeTranscriptApi.get_transcript(video_id, languages=['tr','en'])
        # Çok uzamaması için ilk ~200 satırı alalım
        texts = [x.get('text','') for x in trs[:200] if x.get('text')]
        txt = ' '.join(texts)
        txt = re.sub(r"\s+", " ", txt).strip()
        return txt or None
    except Exception:
        return None


def _sentences(text: str) -> List[str]:
    # Basit cümle bölücü
    parts = re.split(r"(?<=[.!?])\s+", text.strip())
    return [p.strip() for p in parts if p and len(p.strip()) > 20]


def _tokens(text: str) -> List[str]:
    text = text.lower()
    text = re.sub(r"[^\wçğıöşüÇĞİÖŞÜ\s]", " ", text)
    toks = [t for t in text.split() if t and t not in STOPWORDS and len(t) > 2]
    return toks


def _top_keywords(text: str, k: int = 12) -> List[str]:
    freq: Dict[str,int] = {}
    for t in _tokens(text):
        freq[t] = freq.get(t, 0) + 1
    return [w for w,_ in sorted(freq.items(), key=lambda x: x[1], reverse=True)[:k]]


def _score_sentences_by_tf(text: str, top_n: int = 7) -> List[str]:
    if not text:
        return []
    sents = _sentences(text)
    if not sents:
        return []
    # Kelime sıklığı
    freq: Dict[str,int] = {}
    for s in sents:
        for t in _tokens(s):
            freq[t] = freq.get(t, 0) + 1
    # Cümle puanı = o cümledeki kelime frekanslarının toplamı
    scored: List[Tuple[str,int]] = []
    for s in sents:
        sc = sum(freq.get(t, 0) for t in _tokens(s))
        scored.append((s, sc))
    # En yüksek puanlı cümlelerden seç; biraz çeşitlilik için benzersizleştime
    chosen: List[str] = []
    for s,_ in sorted(scored, key=lambda x: x[1], reverse=True):
        if s not in chosen:
            chosen.append(s)
        if len(chosen) >= top_n:
            break
    return chosen


def summarize_video_object(v: Dict[str, object], *, transcript: Optional[str]) -> Dict[str, object]:
    text_corpus = " ".join([
        str(v.get('title') or ''),
        str(v.get('description') or ''),
        str(transcript or ''),
    ])
    key_points = _score_sentences_by_tf(text_corpus, top_n=7)
    summary = " ".join(key_points[:3])
    return {
        'videoId': v.get('videoId'),
        'title': v.get('title'),
        'channelTitle': v.get('channelTitle'),
        'publishedAt': v.get('publishedAt'),
        'viewCount': v.get('viewCount', 0),
        'url': v.get('url'),
        'top_keywords': _top_keywords(text_corpus, k=12),
        'key_points': key_points,
        'summary': summary,
        'has_transcript': bool(transcript),
    }


def summarize_by_keywords(
    keywords: List[str], *, per_keyword: int = 35,
    progress_callback: Optional[Callable[[int, int, Optional[str]], None]] = None,
    should_cancel: Optional[Callable[[], bool]] = None,
) -> Dict[str, object]:
    api_key = os.getenv('YOUTUBE_API_KEY')
    built_at = int(time.time())
    result: Dict[str, object] = {'built_at': built_at, 'mode': 'keywords', 'keywords': [], 'topics': {}, 'highlights': {}}
    kws = [k for k in keywords if str(k).strip()]
    # Yaklaşık toplam adım: her keyword için (arama + detay + video sayısı)
    try:
        tot = sum(2 + max(1, min(per_keyword, 50)) for _ in kws) or 1
    except Exception:
        tot = max(1, len(kws) * (2 + per_keyword))
    done = 0
    if progress_callback:
        try:
            progress_callback(done, tot, "Hazırlanıyor…")
        except Exception:
            pass
    for kw in kws:
        if should_cancel and should_cancel():
            break
        # Arama
        if progress_callback:
            try:
                progress_callback(done, tot, f"{kw}: arama")
            except Exception:
                pass
        ids = _yt_search_ids_by_keyword(kw, api_key=api_key, limit=max(35, per_keyword))
        done += 1
        if should_cancel and should_cancel():
            break
        if progress_callback:
            try:
                progress_callback(done, tot, f"{kw}: arama tamamlandı")
            except Exception:
                pass
        vids = _yt_video_details(ids, api_key=api_key)
        vids = sorted(vids, key=lambda x: int(x.get('viewCount', 0) or 0), reverse=True)[:per_keyword]
        # Gerçek video sayısı tahmin edilenden az ise toplamı düzelt
        try:
            shortfall = max(0, (2 + min(per_keyword, 50)) - (2 + len(vids)))
            if shortfall > 0:
                tot -= shortfall
        except Exception:
            pass
        done += 1
        if progress_callback:
            try:
                progress_callback(done, tot, f"{kw}: video detayları")
            except Exception:
                pass
        summaries = []
        idx = 0
        n = len(vids)
        for v in vids:
            if should_cancel and should_cancel():
                break
            idx += 1
            if progress_callback:
                try:
                    progress_callback(done, tot, f"{kw}: video {idx}/{n}")
                except Exception:
                    pass
            t = _fetch_transcript(str(v.get('videoId')))
            summaries.append(summarize_video_object(v, transcript=t))
            done += 1
            if progress_callback:
                try:
                    progress_callback(done, tot, f"{kw}: video {idx}/{n}")
                except Exception:
                    pass
        result['topics'][kw] = summaries
        result['keywords'].append(kw)
    # Highlights: en sık anahtar kelimeler
    all_text = []
    for lst in result['topics'].values():
        for it in lst:
            all_text.append(' '.join([
                str(it.get('title') or ''),
                ' '.join(it.get('top_keywords') or []),
                ' '.join(it.get('key_points') or []),
            ]))
    agg = ' '.join(all_text)
    result['highlights'] = {
        'top_keywords': _top_keywords(agg, k=20),
    }
    return result


def summarize_by_ids(
    video_ids_or_urls: List[str],
    *, progress_callback: Optional[Callable[[int, int, Optional[str]], None]] = None,
    should_cancel: Optional[Callable[[], bool]] = None,
) -> Dict[str, object]:
    api_key = os.getenv('YOUTUBE_API_KEY')
    # Basit URL/ID/playlist çıkarımı
    def _parse_video_id(s: str) -> Optional[str]:
        s = (s or '').strip()
        if not s:
            return None
        if re.fullmatch(r"[A-Za-z0-9_-]{6,}", s):
            return s
        m = re.search(r"[?&]v=([A-Za-z0-9_-]{6,})", s)
        if m:
            return m.group(1)
        m = re.search(r"youtu\.be/([A-Za-z0-9_-]{6,})", s)
        if m:
            return m.group(1)
        m = re.search(r"/embed/([A-Za-z0-9_-]{6,})", s)
        if m:
            return m.group(1)
        return None

    def _parse_playlist_id(s: str) -> Optional[str]:
        """YouTube playlist ID'yi URL veya parametreden yakala (list=...)."""
        s = (s or '').strip()
        if not s:
            return None
        # Örn: https://www.youtube.com/playlist?list=PLxxxx, https://www.youtube.com/watch?v=...&list=PLxxxx
        m = re.search(r"[?&]list=([A-Za-z0-9_-]+)", s)
        if m:
            return m.group(1)
        return None

    def _yt_playlist_video_ids(playlist_id: str, *, api_key: Optional[str], cap: int = 200) -> List[str]:
        """Playlist içindeki video ID'lerini getir (YouTube Data API).
        cap: maksimum kaç video alınsın (varsayılan 200)."""
        if not api_key or requests is None or not playlist_id:
            return []
        try:
            collected: List[str] = []
            page_token: Optional[str] = None
            while True:
                url = "https://www.googleapis.com/youtube/v3/playlistItems"
                params = {
                    'part': 'contentDetails',
                    'playlistId': playlist_id,
                    'maxResults': 50,
                    'key': api_key,
                }
                if page_token:
                    params['pageToken'] = page_token
                r = requests.get(url, params=params, timeout=12)
                js = r.json()
                items = js.get('items', []) or []
                for it in items:
                    cd = it.get('contentDetails', {}) or {}
                    vid = cd.get('videoId')
                    if vid and vid not in collected:
                        collected.append(vid)
                        if len(collected) >= cap:
                            return collected
                page_token = js.get('nextPageToken')
                if not page_token:
                    break
            return collected
        except Exception:
            return []

    # Girilen her satır/öğe için playlist ise genişlet, değilse video ID'si çıkar
    ids: List[str] = []
    seen: set[str] = set()
    for it in (video_ids_or_urls or []):
        s = str(it).strip()
        if not s:
            continue
        pl = _parse_playlist_id(s)
        if pl:
            pl_ids = _yt_playlist_video_ids(pl, api_key=api_key)
            for vid in pl_ids:
                if vid not in seen:
                    seen.add(vid)
                    ids.append(vid)
            continue
        vid = _parse_video_id(s)
        if vid and vid not in seen:
            seen.add(vid)
            ids.append(vid)
    # Toplam adımı hesapla (detay + her video)
    try:
        tot = 1 + max(0, len(ids))
    except Exception:
        tot = 1
    done = 0
    if progress_callback:
        try:
            progress_callback(done, tot, "Video detayları alınıyor…")
        except Exception:
            pass
    if should_cancel and should_cancel():
        vids = []
    else:
        vids = _yt_video_details(ids, api_key=api_key) if ids else []
    summaries = []
    done += 1
    if progress_callback:
        try:
            progress_callback(done, tot, "Transkript ve özetler oluşturuluyor…")
        except Exception:
            pass
    idx = 0
    n = len(vids)
    for v in vids:
        if should_cancel and should_cancel():
            break
        idx += 1
        if progress_callback:
            try:
                progress_callback(done, tot, f"Video {idx}/{n}")
            except Exception:
                pass
        t = _fetch_transcript(str(v.get('videoId')))
        summaries.append(summarize_video_object(v, transcript=t))
        done += 1
        if progress_callback:
            try:
                progress_callback(done, tot, f"Video {idx}/{n}")
            except Exception:
                pass
    return {'built_at': int(time.time()), 'mode': 'ids', 'topics': {'custom': summaries}}
