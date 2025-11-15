#!/usr/bin/env python3
"""
Tkinter tabanlı profesyonel arayüz (GUI)

Özellikler:
- Excel dosyası yükleme (ExcelReader entegrasyonu)
- Sayfa listesi ve veri önizleme (ilk 100 satır)
- Sayfayı CSV olarak dışa aktarma
- Müşteri listesi analizi (marketing_analyzer entegrasyonu)
  - Web analizi seçeneği
  - Anahtar kelime ve uzun kuyruk limitleri
  - MD/CSV/XLSX rapor oluşturma

Not: Tkinter standart kütüphanedir; ek paket gerektirmez.
"""

from __future__ import annotations

import os
import json
from datetime import datetime
import time
import threading
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

# Harici YouTube tarayıcı yardımcıları (modüler autoplay)
try:  # pragma: no cover
    from youtube_browser import autoplay_videos, init_chrome
except Exception:
    autoplay_videos = None
    init_chrome = None
from tkinter.scrolledtext import ScrolledText
from typing import Optional
from pathlib import Path

import pandas as pd
from pandas.errors import ParserError, EmptyDataError
from io_utils import read_csv_smart
from marketing_analyzer import (
    analyze_customers,
    filter_reports,
    export_reports_excel,
    suggest_filters_from_df,
    COLUMN_ALIASES,
)

# İsteğe bağlı: bazı test/bağlantı doğrulama akışları için requests kullanılır
try:  # pragma: no cover - isteğe bağlı bağımlılık
    import requests  # type: ignore
    from requests.exceptions import RequestException as RequestErrors  # type: ignore
except Exception:  # Paket yoksa test diyalogları hatasız atlanır
    requests = None  # type: ignore
    class RequestErrors(Exception):
        pass

from excel_reader import ExcelReader


class ExcelGUI(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        try:
            self.title("Excel Reader & Marketing Analyzer")
        except tk.TclError:
            pass
        # Uygulama durumu ve varsayılan alanlar
        self.app_dir = Path(os.getcwd())
        # Ayar dosyası yolu (Uygulama klasörü/settings.json)
        self.settings_path = self.app_dir / "settings.json"
        # Ayarları erken yükle ve temel alanları hazırla
        try:
            self.settings = self._load_settings()
        except Exception:
            self.settings = {}
        try:
            self.api_keys = dict((self.settings or {}).get("api_keys", {}) or {})
        except Exception:
            self.api_keys = {}
        # Tema ve davranış bayraklarını çok erken başlat (init sırasında kullanılacak)
        try:
            self.dark_mode = bool((self.settings or {}).get("dark_mode", False))
        except Exception:
            self.dark_mode = False
        try:
            self.corporate_mode = bool((self.settings or {}).get("corporate_mode", False))
        except Exception:
            self.corporate_mode = False
        try:
            self.animations_enabled = bool((self.settings or {}).get("animations", True))
        except Exception:
            self.animations_enabled = True
        # Pencere geometri ve son dosyalar kolaylığı
        try:
            rf = (self.settings or {}).get("recent_files", [])
            self.recent_files = list(rf) if isinstance(rf, (list, tuple)) else []
        except Exception:
            self.recent_files = []
        try:
            geom = (self.settings or {}).get("window_geometry")
            if isinstance(geom, str) and geom:
                self.geometry(geom)
        except Exception:
            pass
        try:
            self.search_debounce_ms = int((self.settings or {}).get("search_debounce_ms", 250) or 250)
        except Exception:
            self.search_debounce_ms = 250
        try:
            sc = (self.settings or {}).get("search_columns")
            self.search_columns = set(sc) if isinstance(sc, (list, set, tuple)) else set()
        except Exception:
            self.search_columns = set()
        self.reader = ExcelReader()
        self.current_df_preview = None
        self.loaded_excel_path = ""
        self._all_sheets = []
        self.last_dir = os.getcwd()
        self._all_buttons: list = []
        # settings daha önce yüklendi; yoksa boş sözlük
        if not isinstance(getattr(self, 'settings', {}), dict):
            self.settings = {}
        self.var_status = tk.StringVar(value="Hazır")
        self._resize_job = None
        # Ana pencere ızgara konfigürasyonu
        try:
            self.columnconfigure(0, weight=1)
            self.columnconfigure(1, weight=1)
            self.rowconfigure(1, weight=1)
        except Exception:
            pass

        # Menüyü erken başlat (daha önce çağrılmıyordu bu yüzden görünmüyordu)
        try:
            self._build_menubar()
            print("[DEBUG] _build_menubar çağrıldı")
        except Exception as e:
            print("[DEBUG] Menubar kurulamadı:", e)

        # Üst sabit header menü şeridi (Menubutton yaklaşımı)
        try:
            self._build_header_ribbon()
            print("[DEBUG] Header ribbon oluşturuldu")
        except Exception as e:
            print("[DEBUG] Header ribbon hata:", e)

        # Sol panel (analiz ve YouTube alanları)
        left = ttk.Frame(self, padding=(10,10,0,10))
        left.grid(row=1, column=0, sticky="nsew")
        left.columnconfigure(0, weight=1)
        left.rowconfigure(0, weight=0)
        left.rowconfigure(1, weight=0)
        left.rowconfigure(2, weight=1)
        self.left = left

        # Analiz paneli (müşteri listesi filtreleri vs.)
        grp_an = ttk.LabelFrame(left, text="Müşteri Analizi", padding=6)
        grp_an.grid(row=0, column=0, sticky="ew")
        grp_an.columnconfigure(0, weight=1)
        self.grp_an = grp_an

        # _build_ui sonrası eklenen analiz alanını güvenli şekilde genişlet
        grp_an = getattr(self, 'grp_an', None)
        if grp_an is not None:
            # YouTube playbook entegrasyonu (opsiyonel)
            self.var_yt_play = tk.BooleanVar(value=False)
            self.chk_yt_play = ttk.Checkbutton(
                grp_an,
                text="YouTube Playbook'ları uygula (YOUTUBE_API_KEY)",
                variable=self.var_yt_play,
            )
            self.chk_yt_play.grid(row=1, column=3, sticky="w", padx=(12, 0), pady=(6, 0))

        # Başlığa göre web araması (Google/Bing, API)
            self.var_title_search = tk.BooleanVar(value=False)
            self.chk_title_search = ttk.Checkbutton(
                grp_an,
                text="Most Effective",
                variable=self.var_title_search,
                command=self._on_toggle_most_effective,
            )
            self.chk_title_search.grid(row=1, column=2, sticky="w", padx=(12, 0), pady=(6, 0))

            frm_limits = ttk.Frame(grp_an)
            frm_limits.grid(row=2, column=0, sticky="ew", pady=(6, 0))
            ttk.Label(frm_limits, text="Kısa anahtar kelime sayısı:").grid(row=0, column=0, sticky="w")
            self.ent_kw = ttk.Entry(frm_limits, width=6)
            self.ent_kw.insert(0, "15")
            self.ent_kw.grid(row=0, column=1, padx=(6, 12))

            ttk.Label(frm_limits, text="Uzun kuyruk sayısı:").grid(row=0, column=2, sticky="w")
            self.ent_lt = ttk.Entry(frm_limits, width=6)
            self.ent_lt.insert(0, "10")
            self.ent_lt.grid(row=0, column=3, padx=(6, 0))

        # Filters panel (optional)
            grp_filters = ttk.LabelFrame(grp_an, text="Filtreler (opsiyonel)", padding=6)
            grp_filters.grid(row=3, column=0, sticky="ew", pady=(10, 0))
            self.grp_filters = grp_filters
            grp_filters.columnconfigure(1, weight=1)

            ttk.Label(grp_filters, text="İsim içerir:").grid(row=0, column=0, sticky="w")
            self.ent_name_contains = ttk.Entry(grp_filters, width=18)
            self.ent_name_contains.grid(row=0, column=1, sticky="ew", padx=(6, 0))
            self._add_placeholder(self.ent_name_contains, "örn: Orta")
            self._Tooltip(self.ent_name_contains, "İsim içinde geçen bir parça ile filtreleme.")

            ttk.Label(grp_filters, text="Sektör içerir:").grid(row=1, column=0, sticky="w")
            self.ent_industry_contains = ttk.Entry(grp_filters, width=18)
            self.ent_industry_contains.grid(row=1, column=1, sticky="ew", padx=(6, 0))
            self._add_placeholder(self.ent_industry_contains, "örn: yazılım")
            self._Tooltip(self.ent_industry_contains, "Sektör bilgisinde geçen bir ifade ile filtreleme.")
            # Yazmadan seçim yapabilmek için öneri combobox'ı
            self.cmb_industry_options = ttk.Combobox(grp_filters, values=[], state="readonly", width=18)
            self.cmb_industry_options.grid(row=1, column=2, sticky="w", padx=(6,0))
            self.cmb_industry_options.bind("<<ComboboxSelected>>", lambda _e=None: self._set_entry_value(self.ent_industry_contains, self.cmb_industry_options.get()))
            self._Tooltip(self.cmb_industry_options, "Sık görülen sektörlerden seçin (yazmaya gerek yok).")

            ttk.Label(grp_filters, text="Website:").grid(row=0, column=2, sticky="w", padx=(12,0))
            self.cmb_has_website = ttk.Combobox(grp_filters, values=["Herhangi","Evet","Hayır"], width=10, state="readonly")
            self.cmb_has_website.set("Herhangi")
            self.cmb_has_website.grid(row=0, column=3, sticky="w")
            self._Tooltip(self.cmb_has_website, "Website alanının dolu/boş olmasına göre filtre.")

        ttk.Label(grp_filters, text="Artılarda içerir:").grid(row=2, column=0, sticky="w")
        self.ent_pros_contains = ttk.Entry(grp_filters)
        # Artılar için öneri (seçince entry'e ekle)
        self.cmb_pros_options = ttk.Combobox(grp_filters, values=[], state="readonly", width=18)
        self.cmb_pros_options.grid(row=2, column=2, sticky="w", padx=(6,0))
        self.cmb_pros_options.bind("<<ComboboxSelected>>", lambda _e=None: self._append_to_entry(self.ent_pros_contains, self.cmb_pros_options.get()))
        self.ent_pros_contains.grid(row=2, column=1, sticky="ew", padx=(6,0))
        self._add_placeholder(self.ent_pros_contains, "örn: SEO")
        self._Tooltip(self.ent_pros_contains, "Artılar listesinde geçen anahtar kelime.")
        self._Tooltip(self.cmb_pros_options, "Artılarda sık geçen ifadelerden seçin.")

        ttk.Label(grp_filters, text="Eksilerde içerir:").grid(row=3, column=0, sticky="w")
        self.ent_cons_contains = ttk.Entry(grp_filters)
        # Eksiler için öneri (seçince entry'e ekle)
        self.cmb_cons_options = ttk.Combobox(grp_filters, values=[], state="readonly", width=18)
        self.cmb_cons_options.grid(row=3, column=2, sticky="w", padx=(6,0))
        self.cmb_cons_options.bind("<<ComboboxSelected>>", lambda _e=None: self._append_to_entry(self.ent_cons_contains, self.cmb_cons_options.get()))
        self.ent_cons_contains.grid(row=3, column=1, sticky="ew", padx=(6,0))
        self._add_placeholder(self.ent_cons_contains, "örn: sektör")
        self._Tooltip(self.ent_cons_contains, "Eksiler listesinde geçen anahtar kelime.")
        self._Tooltip(self.cmb_cons_options, "Eksilerde sık geçen ifadelerden seçin.")

        ttk.Label(grp_filters, text="Anahtar kelimeler:").grid(row=4, column=0, sticky="w")
        self.ent_kw_terms = ttk.Entry(grp_filters)
        self.ent_kw_terms.grid(row=4, column=1, sticky="ew", padx=(6,0))
        # Anahtar kelimeler için öneri (çoklu ekleme için append)
        self.cmb_kw_options = ttk.Combobox(grp_filters, values=[], state="readonly", width=18)
        self.cmb_kw_options.grid(row=4, column=2, sticky="w", padx=(6,0))
        self.cmb_kw_options.bind("<<ComboboxSelected>>", lambda _e=None: self._append_keyword(self.cmb_kw_options.get()))
        self.cmb_kw_mode = ttk.Combobox(grp_filters, values=["Ekle","Ekleme"], width=10, state="readonly")
        self.cmb_kw_mode.set("Ekle")
        self.cmb_kw_mode.grid(row=4, column=3, sticky="w")
        self._add_placeholder(self.ent_kw_terms, "örn: yazılım, e-ticaret")
        self._Tooltip(self.ent_kw_terms, "Anahtar kelime ekle/çıkar modu ile kullanılır.")
        self._Tooltip(self.cmb_kw_mode, "'Ekle': yalnızca girilen kelimeleri içeren kayıtlar. 'Ekleme': girilenleri hariç tutar.")
        self._Tooltip(self.cmb_kw_options, "Sık anahtar kelimelerden seçin; entry'e eklenir.")

        ttk.Label(grp_filters, text="Min. kısa keyword:").grid(row=5, column=0, sticky="w")
        self.ent_min_kw = ttk.Entry(grp_filters, width=6)
        self.ent_min_kw.grid(row=5, column=1, sticky="w", padx=(6,0))
        self._add_placeholder(self.ent_min_kw, "örn: 3")
        self._Tooltip(self.ent_min_kw, "Minimum kısa anahtar kelime sayısı eşiği.")

        # Auto filter suggest
        self.var_auto_filters = tk.BooleanVar(value=True)
        chk_auto = ttk.Checkbutton(grp_filters, text="Otomatik filtre öner (dosyadan)", variable=self.var_auto_filters)
        chk_auto.grid(row=6, column=0, columnspan=4, sticky="w", pady=(6,0))
        self._Tooltip(chk_auto, "Dosyadan istatistiklere göre otomatik filtre önerisi üretir.")

        # Direct (no filters) option
        self.var_direct = tk.BooleanVar(value=False)
        chk_direct = ttk.Checkbutton(grp_filters, text="Filtre uygulama (direkt analiz)", variable=self.var_direct)
        chk_direct.grid(row=7, column=0, columnspan=4, sticky="w", pady=(2,0))
        self._Tooltip(chk_direct, "Filtreleri atlayıp tüm veriyi analiz et.")

        self.btn_analyze = ttk.Button(grp_an, text="Müşteri Listesi Analiz Et (XLSX)", command=self.on_analyze)
        # Filtreler kutusunun altına taşıyalım (row=4)
        self.btn_analyze.grid(row=4, column=0, sticky="ew", pady=(10, 0))
        self._all_buttons.append(self.btn_analyze)
        self._Tooltip(self.btn_analyze, "Seçilen dosyada müşteri analizi yapar ve raporları oluşturur.")

        # Right panel (preview + results + log)
        right = ttk.Frame(self, padding=(0, 10, 10, 10))
        # Header ile çakışmayı önlemek için sağ paneli de row=1'e yerleştiriyoruz
        right.grid(row=1, column=1, sticky="nsew")
        right.rowconfigure(0, weight=1)
        right.rowconfigure(1, weight=1)
        right.rowconfigure(2, weight=1)
        right.columnconfigure(0, weight=1)

        # Preview area
        grp_prev = ttk.LabelFrame(right, text="Önizleme", padding=6)
        grp_prev.grid(row=0, column=0, sticky="nsew")
        self.grp_prev = grp_prev
        # Arama alanı + ağaç, arama üstte satır 0, ağaç satır 1
        grp_prev.rowconfigure(1, weight=1)
        grp_prev.columnconfigure(0, weight=1)

        # Global arama çubuğu
        frm_search = ttk.Frame(grp_prev)
        frm_search.grid(row=0, column=0, columnspan=2, sticky="ew", pady=(0, 6))
        frm_search.columnconfigure(1, weight=1)
        ttk.Label(frm_search, text="Ara:").grid(row=0, column=0, sticky="w")
        self.var_global_search = tk.StringVar()
        ent_search = ttk.Entry(frm_search, textvariable=self.var_global_search)
        ent_search.grid(row=0, column=1, sticky="ew", padx=(6, 0))
        # Global aramayı odaklamak için referansı sakla
        self.ent_global_search = ent_search
        # Arama kapsamını seçmek için buton
        btn_scope = ttk.Button(frm_search, text="Kapsam...", command=self._open_search_scope)
        btn_scope.grid(row=0, column=2, padx=(6, 0))
        # Aramayı hızlıca silmek için buton
        btn_clear = ttk.Button(frm_search, text="✕", width=2, command=self._clear_search)
        btn_clear.grid(row=0, column=3, padx=(6, 0))
        self._Tooltip(btn_clear, "Aramayı temizle (ESC)")
        # Arama ayarları (debounce) için dişli
        btn_settings = ttk.Button(frm_search, text="⚙", width=2, command=self._open_search_settings)
        btn_settings.grid(row=0, column=4, padx=(6, 0))
        self._Tooltip(btn_settings, "Arama gecikmesini (ms) ayarla")
        # Yazdıkça filtreleme (debounce ile)
        try:
            ent_search.bind("<KeyRelease>", self._schedule_search)
            ent_search.bind("<Return>", self._apply_global_search)
            # ESC ile aramayı temizle
            ent_search.bind("<Escape>", self._clear_search)
        except tk.TclError:
            pass

        self.tree = ttk.Treeview(grp_prev, show="headings")
        self.tree.grid(row=1, column=0, sticky="nsew")

        vsb = ttk.Scrollbar(grp_prev, orient="vertical", command=self.tree.yview)
        hsb = ttk.Scrollbar(grp_prev, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscroll=vsb.set, xscroll=hsb.set)
        vsb.grid(row=1, column=1, sticky="ns")
        hsb.grid(row=2, column=0, sticky="ew")

        # Analysis Results
        grp_res = ttk.LabelFrame(right, text="Analysis Results", padding=6)
        grp_res.grid(row=1, column=0, sticky="nsew", pady=(10, 0))
        self.grp_res = grp_res
        grp_res.rowconfigure(0, weight=1)
        grp_res.rowconfigure(1, weight=1)
        grp_res.columnconfigure(0, weight=1)

        self.tree_results = ttk.Treeview(grp_res, show="headings")
        self.tree_results.grid(row=0, column=0, sticky="nsew")
        self.tree_results['columns'] = ("name","industry","website","keywords","long_tail","reachable")
        for c, w in [("name",160),("industry",120),("website",160),("keywords",260),("long_tail",90),("reachable",90)]:
            self.tree_results.heading(c, text=c.capitalize())
            self.tree_results.column(c, width=w, anchor="w")
        res_vsb = ttk.Scrollbar(grp_res, orient="vertical", command=self.tree_results.yview)
        self.tree_results.configure(yscroll=res_vsb.set)
        res_vsb.grid(row=0, column=1, sticky="ns")

        self.txt_details = ScrolledText(grp_res, wrap="word", height=8)
        self.txt_details.grid(row=1, column=0, columnspan=2, sticky="nsew", pady=(8,0))
        self.tree_results.bind('<<TreeviewSelect>>', self.on_result_select)

        # Log/output area
        grp_log = ttk.LabelFrame(right, text="Kayıt ve Çıktılar", padding=6)
        grp_log.grid(row=2, column=0, sticky="nsew", pady=(10, 0))
        self.grp_log = grp_log
        grp_log.rowconfigure(0, weight=1)
        grp_log.columnconfigure(0, weight=1)

        self.txt_log = ScrolledText(grp_log, wrap="word", height=10)
        self.txt_log.grid(row=0, column=0, sticky="nsew")

        # Status bar (moved to header); keep hidden bottom bar for fallback
        if not hasattr(self, 'var_status'):
            self.var_status = tk.StringVar(value="Hazır")
        self.status_label = ttk.Label(self, textvariable=self.var_status, anchor="w")
        self.status_label.grid(row=2, column=0, columnspan=2, sticky="ew")
        # Not: ETA bilgisini kalıcı göstermek için durum çubuğunu gizlemiyoruz
        try:
            self.var_status.set("Hazır")
        except tk.TclError:
            pass
        # Hover efektleri tanımla
        self._init_button_hover()
        # Kart stillerini uygula
        self._apply_card_styles()

        # Header'a paylaş butonunu ekle (varsa header parent'ını kullanarak)
        try:
            self._ensure_header_share_button()
        except Exception:
            pass

        # YouTube analiz paneli (scrollable gövde + sabit alt çubuk)
        grp_yt = ttk.LabelFrame(left, text="YouTube Analizi", padding=10)
        grp_yt.grid(row=2, column=0, sticky="nsew", pady=(12, 0))
        grp_yt.columnconfigure(0, weight=1)
        grp_yt.rowconfigure(0, weight=1)
        self.grp_yt = grp_yt

        # Scrollable gövde
        frm_yt_scroll = ttk.Frame(grp_yt)
        frm_yt_scroll.grid(row=0, column=0, sticky="nsew")
        frm_yt_scroll.columnconfigure(0, weight=1)
        frm_yt_scroll.rowconfigure(0, weight=1)

        cnv_yt = tk.Canvas(frm_yt_scroll, highlightthickness=0)
        vsb_yt = ttk.Scrollbar(frm_yt_scroll, orient="vertical", command=cnv_yt.yview)
        cnv_yt.configure(yscrollcommand=vsb_yt.set)
        cnv_yt.grid(row=0, column=0, sticky="nsew")
        vsb_yt.grid(row=0, column=1, sticky="ns")

        self.frm_yt_content = ttk.Frame(cnv_yt)
        _yt_win = cnv_yt.create_window((0,0), window=self.frm_yt_content, anchor="nw")

        def _yt_on_content_config(_evt=None):
            try:
                cnv_yt.configure(scrollregion=cnv_yt.bbox("all"))
            except Exception:
                pass
        def _yt_on_canvas_config(_evt):
            try:
                cnv_yt.itemconfigure(_yt_win, width=cnv_yt.winfo_width())
            except Exception:
                pass
        self.frm_yt_content.bind("<Configure>", _yt_on_content_config)
        cnv_yt.bind("<Configure>", _yt_on_canvas_config)

        # Mouse tekerleği ile kaydırma (Windows/macOS/Linux)
        def _on_mousewheel_yt(event):
            try:
                if event.delta:
                    cnv_yt.yview_scroll(int(-1*(event.delta/120)), 'units')
                elif event.num in (4, 5):
                    cnv_yt.yview_scroll(-1 if event.num == 4 else 1, 'units')
            except Exception:
                pass
            return 'break'
        for wid in (cnv_yt, self.frm_yt_content):
            try:
                wid.bind_all('<MouseWheel>', _on_mousewheel_yt, add='+')  # Windows/macOS
                wid.bind_all('<Button-4>', _on_mousewheel_yt, add='+')     # Linux up
                wid.bind_all('<Button-5>', _on_mousewheel_yt, add='+')     # Linux down
            except Exception:
                pass

        # Gövde içeriği
        ttk.Label(self.frm_yt_content, text="Anahtar kelimeler (virgülle):").grid(row=0, column=0, sticky="w")
        self.ent_yt_keywords = ttk.Entry(self.frm_yt_content)
        self.ent_yt_keywords.grid(row=0, column=1, sticky="ew", padx=(6,0))
        self.frm_yt_content.columnconfigure(1, weight=1)
        self._add_placeholder(self.ent_yt_keywords, "örn: dijital pazarlama, otomasyon")
        self.lbl_yt_ids = ttk.Label(
            self.frm_yt_content,
            text="Video URL/ID veya Playlist URL'leri (satır satır, ops.):",
            wraplength=260
        )
        self.lbl_yt_ids.grid(row=1, column=0, sticky="nw", pady=(8,0))
        self.txt_yt_ids = ScrolledText(self.frm_yt_content, height=4, wrap="word")
        self.txt_yt_ids.grid(row=1, column=1, sticky="ew", padx=(6,0), pady=(8,0))
        try:
            self._Tooltip(self.txt_yt_ids, "Her satıra bir video URL/ID veya playlist URL'si yapıştırın. Playlist'ler otomatik genişletilir.")
        except Exception:
            pass
        # İçerik değiştikçe yüksekliği otomatik ayarla
        try:
            self._bind_yt_ids_height_auto()
        except Exception:
            pass
        self.var_yt_ai = tk.BooleanVar(value=False)
        ttk.Checkbutton(self.frm_yt_content, text="AI ile özetlemeyi dene (OPENAI_API_KEY)", variable=self.var_yt_ai).grid(row=2, column=0, columnspan=2, sticky="w", pady=(8,0))
        # Maksimum video limiti
        ttk.Label(self.frm_yt_content, text="Maks. video sayısı (her kelime):").grid(row=3, column=0, sticky="w", pady=(8,0))
        self.ent_yt_max = ttk.Entry(self.frm_yt_content, width=8)
        try:
            _max_saved = int((self.settings or {}).get("yt_max_per_keyword", 35) or 35)
        except Exception:
            _max_saved = 35
        self.ent_yt_max.insert(0, str(max(1, min(500, _max_saved))))
        self.ent_yt_max.grid(row=3, column=1, sticky="w", padx=(6,0), pady=(8,0))
        # Opsiyonel: Arama sayfasını webde aç
        try:
            _open_search_def = bool((self.settings or {}).get("yt_open_search", False))
        except Exception:
            _open_search_def = False
        self.var_yt_open_search = tk.BooleanVar(value=_open_search_def)
        ttk.Checkbutton(self.frm_yt_content, text="Arama sonuçlarını webde aç", variable=self.var_yt_open_search).grid(row=4, column=0, columnspan=2, sticky="w")
        # Kullanıcı gibi arama simülasyonu (Selenium ile gerçek arama kutusuna yaz)
        self.var_yt_simulate_search = tk.BooleanVar(value=False)
        ttk.Checkbutton(
            self.frm_yt_content,
            text="Aramayı kullanıcı gibi simüle et (Selenium)",
            variable=self.var_yt_simulate_search
        ).grid(row=5, column=0, columnspan=2, sticky="w")
        # Otomatik oynatma (opsiyonel)
        try:
            _autoplay_def = bool((self.settings or {}).get("yt_autoplay", False))
        except Exception:
            _autoplay_def = False
        self.var_yt_autoplay = tk.BooleanVar(value=_autoplay_def)
        ttk.Checkbutton(
            self.frm_yt_content,
            text="Videoları otomatik oynat",
            variable=self.var_yt_autoplay,
            command=lambda: self._on_toggle_autoplay_options()
        ).grid(row=6, column=0, columnspan=2, sticky="w")
        # Tarayıcıyı göster (headless kapalı)
        try:
            _def_show = bool((self.settings or {}).get("yt_show_browser_default", False))
        except Exception:
            _def_show = False
        self.var_yt_show_browser = tk.BooleanVar(value=_def_show)
        ttk.Checkbutton(
            self.frm_yt_content,
            text="Tarayıcıyı göster (headless kapalı)",
            variable=self.var_yt_show_browser,
            command=lambda: self._on_toggle_show_browser()
        ).grid(row=7, column=0, columnspan=2, sticky="w")
        # Yazma hızı (simüle arama için)
        ttk.Label(self.frm_yt_content, text="Yazma hızı:").grid(row=8, column=0, sticky="w")
        speed_default = None
        try:
            speed_default = (self.settings or {}).get('yt_type_speed', 'Orta')
        except Exception:
            speed_default = 'Orta'
        self.cmb_yt_type_speed = ttk.Combobox(self.frm_yt_content, values=["Hızlı","Orta","Yavaş"], width=8, state="readonly")
        try:
            self.cmb_yt_type_speed.set(speed_default if speed_default in ("Hızlı","Orta","Yavaş") else "Orta")
        except tk.TclError:
            pass
        try:
            self.cmb_yt_type_speed.bind('<<ComboboxSelected>>', lambda _e: self._on_change_type_speed())
        except Exception:
            pass
        self.cmb_yt_type_speed.grid(row=8, column=1, sticky="w")

        # Gelişmiş ayarlar: aç/kapa düğmesi ve içerik çerçevesi
        self.btn_yt_adv = ttk.Button(self.frm_yt_content, text="Gelişmiş ayarları gizle", command=self._toggle_yt_advanced)
        self.btn_yt_adv.grid(row=9, column=0, columnspan=2, sticky="w", pady=(6,0))
        self.frm_yt_adv = ttk.Frame(self.frm_yt_content)
        self.frm_yt_adv.grid(row=10, column=0, columnspan=2, sticky="ew")
        self.frm_yt_adv.columnconfigure(1, weight=1)

        ttk.Label(self.frm_yt_adv, text="Oynatma hızı:").grid(row=0, column=0, sticky="w")
        self.var_yt_speed = tk.StringVar(value="16")
        # Oynatma hızı (kaydedilmiş ayarı uygula)
        self.cmb_yt_speed = ttk.Combobox(
            self.frm_yt_adv, width=8, textvariable=self.var_yt_speed,
            values=["0.25","0.5","1","1.5","2","4","8","16","20","24","32"], state="readonly"
        )
        self.cmb_yt_speed.grid(row=0, column=1, sticky="w", padx=(6,0))
        try:
            sp_saved = str((self.settings or {}).get("yt_speed", "16") or "16")
            if sp_saved in self.cmb_yt_speed.cget("values"):
                self.var_yt_speed.set(sp_saved)
        except Exception:
            pass

        ttk.Label(self.frm_yt_adv, text="Video başına süre (sn):").grid(row=1, column=0, sticky="w")
        self.ent_yt_secs_per = tk.Spinbox(self.frm_yt_adv, from_=2, to=120, width=6, increment=1)
        try:
            self.ent_yt_secs_per.delete(0, 'end')
            secs_per = 6
            try:
                secs_per = int((self.settings or {}).get("yt_secs_per", 6) or 6)
            except Exception:
                secs_per = 6
            self.ent_yt_secs_per.insert(0, str(max(2, secs_per)))
        except Exception:
            pass
        self.ent_yt_secs_per.grid(row=1, column=1, sticky="w", padx=(6,0))

        ttk.Label(self.frm_yt_adv, text="Üst sınır (sn)").grid(row=2, column=0, sticky="w")
        self.ent_yt_secs_cap = tk.Spinbox(self.frm_yt_adv, from_=2, to=120, width=6, increment=1)
        try:
            self.ent_yt_secs_cap.delete(0, 'end')
            secs_cap = None
            try:
                v = (self.settings or {}).get("yt_secs_cap")
                if v is not None:
                    secs_cap = int(v)
            except Exception:
                secs_cap = None
            self.ent_yt_secs_cap.insert(0, str(secs_cap if isinstance(secs_cap, int) and secs_cap >= 2 else 12))
        except Exception:
            pass
        self.ent_yt_secs_cap.grid(row=2, column=1, sticky="w", padx=(6,0))
        # Üst sınırı kaldır seçeneği
        try:
            _no_per_cap_def = bool((self.settings or {}).get("yt_no_per_cap", False))
        except Exception:
            _no_per_cap_def = False
        self.var_yt_no_per_cap = tk.BooleanVar(value=_no_per_cap_def)
        self.chk_yt_no_per_cap = ttk.Checkbutton(
            self.frm_yt_adv,
            text="Üst sınır yok",
            variable=self.var_yt_no_per_cap,
            command=lambda: self._on_toggle_autoplay_options()
        )
        self.chk_yt_no_per_cap.grid(row=2, column=2, sticky="w", padx=(6,0))

        ttk.Label(self.frm_yt_adv, text="Toplam süre sınırı (dk)").grid(row=3, column=0, sticky="w")
        self.ent_yt_total_cap_min = tk.Spinbox(self.frm_yt_adv, from_=1, to=120, width=6, increment=1)
        try:
            self.ent_yt_total_cap_min.delete(0, 'end')
            total_cap_min = None
            try:
                v = (self.settings or {}).get("yt_total_cap_min")
                if v is not None:
                    total_cap_min = int(v)
            except Exception:
                total_cap_min = None
            self.ent_yt_total_cap_min.insert(0, str(total_cap_min if isinstance(total_cap_min, int) and total_cap_min >= 1 else 5))
        except Exception:
            pass
        self.ent_yt_total_cap_min.grid(row=3, column=1, sticky="w", padx=(6,0))

        # Toplam süre sınırını kaldır
        try:
            _no_total_cap_def = bool((self.settings or {}).get("yt_no_total_cap", False))
        except Exception:
            _no_total_cap_def = False
        self.var_yt_no_total_cap = tk.BooleanVar(value=_no_total_cap_def)
        self.chk_yt_no_total_cap = ttk.Checkbutton(
            self.frm_yt_adv,
            text="Toplam süre sınırı yok",
            variable=self.var_yt_no_total_cap,
            command=lambda: self._on_toggle_autoplay_options()
        )
        self.chk_yt_no_total_cap.grid(row=4, column=0, columnspan=2, sticky="w", pady=(2,0))

        try:
            _mute_def = bool((self.settings or {}).get("yt_mute", True))
        except Exception:
            _mute_def = True
        self.var_yt_mute = tk.BooleanVar(value=_mute_def)
        self.chk_yt_mute = ttk.Checkbutton(self.frm_yt_adv, text="Sessiz (mute)", variable=self.var_yt_mute)
        self.chk_yt_mute.grid(row=5, column=0, columnspan=2, sticky="w")

        # İptalde kısmi kaydet
        self.var_yt_save_on_cancel = tk.BooleanVar(value=True)
        self.chk_yt_save_on_cancel = ttk.Checkbutton(
            self.frm_yt_adv,
            text="İptalde kısmi sonucu kaydet",
            variable=self.var_yt_save_on_cancel
        )
        self.chk_yt_save_on_cancel.grid(row=6, column=0, columnspan=2, sticky="w")

        # İptalde kaydettikten sonra webde aç
        self.var_yt_open_web_on_cancel = tk.BooleanVar(value=True)
        self.chk_yt_open_web_on_cancel = ttk.Checkbutton(
            self.frm_yt_adv,
            text="İptalde kaydettikten sonra webde aç",
            variable=self.var_yt_open_web_on_cancel
        )
        self.chk_yt_open_web_on_cancel.grid(row=7, column=0, columnspan=2, sticky="w")

        # İptalde kapatmadan önce sor
        self.var_yt_confirm_on_cancel = tk.BooleanVar(value=True)
        self.chk_yt_confirm_on_cancel = ttk.Checkbutton(
            self.frm_yt_adv,
            text="İptalde kapatmadan önce sor",
            variable=self.var_yt_confirm_on_cancel
        )
        self.chk_yt_confirm_on_cancel.grid(row=8, column=0, columnspan=2, sticky="w")

        # Global en çok izlenenleri çıkar (tüm anahtar kelimelerden birleşik)
        try:
            _gt_def = bool((self.settings or {}).get("yt_global_top", True))
        except Exception:
            _gt_def = True
        self.var_yt_global_top = tk.BooleanVar(value=_gt_def)
        ttk.Checkbutton(
            self.frm_yt_adv,
            text="Global top videoları ekle (tüm kelimeler)",
            variable=self.var_yt_global_top
        ).grid(row=9, column=0, columnspan=2, sticky="w")

        # Sabit alt çubuk: Analiz butonu
        yt_footer = ttk.Frame(grp_yt)
        yt_footer.grid(row=1, column=0, sticky="ew", pady=(8,0))
        yt_footer.columnconfigure(0, weight=1)
        self.btn_yt = ttk.Button(yt_footer, text="YouTube Videolarını Özetle", command=self.on_youtube_summarize)
        self.btn_yt.grid(row=0, column=0, sticky="ew")
        # Durdur butonu
        self.btn_yt_cancel = ttk.Button(yt_footer, text="Durdur", command=self.on_youtube_cancel, state="disabled")
        self.btn_yt_cancel.grid(row=0, column=1, sticky="e", padx=(8,0))
        self._all_buttons.append(self.btn_yt)
        self._Tooltip(self.btn_yt, "Girilen anahtar kelimeler için en çok izlenen videoları analiz edip özet çıkarır.")
        # Varsayılan durumda autoplay alt ayarlarını pasifleştir
        self._on_toggle_autoplay_options()

    def _build_menubar(self) -> None:
        try:
            m = tk.Menu(self)
            # Dosya menüsü
            filem = tk.Menu(m, tearoff=False)
            filem.add_command(label="Excel Aç", command=self.on_load_excel, accelerator="Ctrl+O")
            filem.add_command(label="Seçili Sayfayı Önizle", command=self.on_preview, accelerator="Ctrl+Enter")
            filem.add_command(label="Seçili Sayfayı CSV Dışa Aktar", command=self.on_export_csv, accelerator="Ctrl+S")
            filem.add_command(label="Müşteri Listesi Analiz Et...", command=self.on_analyze, accelerator="Ctrl+Shift+A")
            filem.add_separator()
            filem.add_command(label="📤 Uygulamayı Paylaş (OneDrive)", command=self.on_share_application, accelerator="Ctrl+Shift+P")
            filem.add_separator()
            # Son dosyalar alt menüsü (kolay erişim)
            # Mevcut olmayan yolları temizle (otomatik budama)
            try:
                existing = [p for p in (getattr(self, 'recent_files', []) or []) if isinstance(p, str) and os.path.isfile(p)]
                # Liste değiştiyse ayarlara yansıt
                if existing != getattr(self, 'recent_files', []):
                    self.recent_files = existing
                    if isinstance(self.settings, dict):
                        self.settings['recent_files'] = list(self.recent_files)
                        self._save_settings()
            except Exception:
                pass
            recentm = tk.Menu(filem, tearoff=False)
            if not self.recent_files:
                recentm.add_command(label="(Yok)", state='disabled')
            else:
                for p in self.recent_files[:5]:
                    lbl = os.path.basename(p)
                    recentm.add_command(label=lbl, command=lambda _p=p: self._quick_open(_p))
            filem.add_cascade(label="Son Dosyalar", menu=recentm)
            filem.add_separator()
            filem.add_command(label="Çıkış", command=self._on_close, accelerator="Ctrl+Q")

            # Görünüm menüsü
            viewm = tk.Menu(m, tearoff=False)
            # Menü durumunu göstermek için değişkenler kullan
            self.var_menu_dark = tk.BooleanVar(value=getattr(self, 'dark_mode', False))
            self.var_menu_anim = tk.BooleanVar(value=getattr(self, 'animations_enabled', True))
            self.var_menu_corp = tk.BooleanVar(value=getattr(self, 'corporate_mode', False))
            # Basit Mod menü değişkeni (varsayılanı settings veya mevcut durumdan al)
            try:
                _sm_def = bool((getattr(self, 'simple_mode', False)))
            except Exception:
                _sm_def = False
            self.var_menu_simple = tk.BooleanVar(value=_sm_def)
            viewm.add_checkbutton(
                label="Karanlık Mod", onvalue=True, offvalue=False,
                variable=self.var_menu_dark,
                command=lambda: self._set_dark_mode(self.var_menu_dark.get()),
                accelerator="Ctrl+D",
            )
            viewm.add_checkbutton(
                label="Animasyonlar", onvalue=True, offvalue=False,
                variable=self.var_menu_anim,
                command=lambda: self._set_animations_enabled(self.var_menu_anim.get()),
                accelerator="Ctrl+Shift+M",
            )
            viewm.add_checkbutton(
                label="Basit Mod", onvalue=True, offvalue=False,
                variable=self.var_menu_simple,
                command=lambda: self._set_simple_mode(self.var_menu_simple.get()),
                accelerator="Ctrl+Alt+S",
            )
            viewm.add_checkbutton(
                label="Kurumsal Mod", onvalue=True, offvalue=False,
                variable=self.var_menu_corp,
                command=lambda: self._set_corporate_mode(self.var_menu_corp.get()),
                accelerator="Ctrl+Shift+C",
            )
            viewm.add_separator()
            # Menüyü daima tam göster seçeneği (dar ekranda da gruplanmasın)
            self.var_menu_full = tk.BooleanVar(value=True)
            viewm.add_checkbutton(
                label="Tüm Menüyü Göster", onvalue=True, offvalue=False,
                variable=self.var_menu_full,
                command=lambda: self._on_toggle_full_menu(),
            )

            # Araçlar menüsü
            toolsm = tk.Menu(m, tearoff=False)
            toolsm.add_command(label="API Anahtarları...", command=self._open_api_keys_dialog, accelerator="Ctrl+K")
            toolsm.add_command(label="Rapor Ayarları...", command=self._open_report_settings_dialog, accelerator="Ctrl+Shift+R")
            toolsm.add_command(label="YouTube Bilgi Tabanını Oluştur...", command=self._open_build_yt_dialog, accelerator="Ctrl+Shift+Y")

            # Geliştirme menüsü
            devm = tk.Menu(m, tearoff=False)
            devm.add_command(label="API Rehberi (YouTube/X/Places/FB/IG)", command=self._open_dev_guide_dialog)
            devm.add_command(label="API Anahtar Durumu", command=self._open_api_status_dialog)

            helpm = tk.Menu(m, tearoff=False)
            helpm.add_command(label="Hızlı Tur (F1)", command=lambda: self._show_onboarding(force=True), accelerator="F1")
            helpm.add_command(label="Klavye Kısayolları", command=self._show_shortcuts, accelerator="Ctrl+/")
            helpm.add_command(label="Kullanım Kılavuzu", command=self._open_user_guide, accelerator="Ctrl+?")
            helpm.add_command(label="🔗 Paylaşım Rehberi (OneDrive)", command=self._show_share_guide, accelerator="Ctrl+Shift+L")
            helpm.add_separator()

            # Ayrı API menüsü (kullanıcı isteği: üst çubukta 'API' görünsün)
            apim = tk.Menu(m, tearoff=False)
            apim.add_command(label="API Anahtarları...", command=self._open_api_keys_dialog, accelerator="Ctrl+K")
            apim.add_command(label="API Rehberi", command=self._open_dev_guide_dialog)
            apim.add_command(label="API Anahtar Durumu", command=self._open_api_status_dialog)

            # Ayrı Hakkında menüsü (kullanıcı isteği: üst çubukta 'Hakkında' görünsün)
            aboutm = tk.Menu(m, tearoff=False)
            aboutm.add_command(label="Hakkında", command=self._show_about)

            # Ayarlar menüsü (Rapor/DOCX, YouTube, Arama, OneDrive)
            settingsm = tk.Menu(m, tearoff=False)

            # Rapor/DOCX alt menüsü
            m_docx = tk.Menu(settingsm, tearoff=False)
            m_docx.add_command(label="(DOCX kapak, logo ve küçük resimler)", state='disabled')
            m_docx.add_command(label="Rapor Ayarları…", command=getattr(self, '_open_report_settings_dialog', lambda: None), accelerator="Ctrl+Shift+R")
            # Geçersiz logo yolunda uyar seçeneği (settings.json)
            def _get_warn_logo() -> bool:
                try:
                    return bool((self.settings or {}).get("warn_invalid_logo_path", False))
                except Exception:
                    return False
            self._var_warn_logo_menu = tk.BooleanVar(value=_get_warn_logo())
            def _on_toggle_warn_logo():
                try:
                    if not hasattr(self, 'settings') or self.settings is None:
                        self.settings = {}
                    self.settings["warn_invalid_logo_path"] = bool(self._var_warn_logo_menu.get())
                    self._save_settings()
                except Exception:
                    pass
            m_docx.add_checkbutton(label="Geçersiz logo yolunda uyar", onvalue=True, offvalue=False,
                                    variable=self._var_warn_logo_menu, command=_on_toggle_warn_logo)
            settingsm.add_cascade(label="Rapor/DOCX", menu=m_docx)

            # YouTube alt menüsü
            m_yt = tk.Menu(settingsm, tearoff=False)
            m_yt.add_command(label="(Arama, özet ve autoplay tercihler)", state='disabled')
            def _ensure_boolvar(attr: str, default: bool = False) -> tk.BooleanVar:
                v = getattr(self, attr, None)
                if not isinstance(v, tk.BooleanVar):
                    v = tk.BooleanVar(value=default)
                    setattr(self, attr, v)
                return v
            def _init_bool_setting(attr: str, key: str, default: bool) -> tk.BooleanVar:
                v = _ensure_boolvar(attr, default)
                try:
                    cur = bool((self.settings or {}).get(key, default))
                except Exception:
                    cur = default
                try:
                    v.set(cur)
                except Exception:
                    pass
                return v
            def _save_bool_setting(attr: str, key: str) -> None:
                try:
                    if not hasattr(self, 'settings') or self.settings is None:
                        self.settings = {}
                    v = getattr(self, attr)
                    self.settings[key] = bool(v.get())
                    self._save_settings()
                except Exception:
                    pass

            _init_bool_setting('var_yt_open_search', 'yt_open_search', False)
            m_yt.add_checkbutton(
                label="Arama sayfasını tarayıcıda aç",
                variable=self.var_yt_open_search,
                command=lambda: _save_bool_setting('var_yt_open_search', 'yt_open_search')
            )

            _init_bool_setting('var_yt_global_top', 'yt_global_top', True)
            m_yt.add_checkbutton(
                label="GLOBAL_TOP listesi oluştur",
                variable=self.var_yt_global_top,
                command=lambda: _save_bool_setting('var_yt_global_top', 'yt_global_top')
            )

            _init_bool_setting('var_yt_autoplay', 'yt_autoplay', False)
            m_yt.add_checkbutton(
                label="Videoları otomatik oynat (sessiz)",
                variable=self.var_yt_autoplay,
                command=lambda: (_save_bool_setting('var_yt_autoplay', 'yt_autoplay'), getattr(self, '_on_toggle_autoplay_options', lambda: None)())
            )

            _init_bool_setting('var_yt_show_browser', 'yt_show_browser', False)
            m_yt.add_checkbutton(
                label="Oynatıcıyı göster (headless kapalı)",
                variable=self.var_yt_show_browser,
                command=lambda: _save_bool_setting('var_yt_show_browser', 'yt_show_browser')
            )

            _init_bool_setting('var_yt_mute', 'yt_mute', True)
            m_yt.add_checkbutton(
                label="Oynatırken sesi kapat (mute)",
                variable=self.var_yt_mute,
                command=lambda: _save_bool_setting('var_yt_mute', 'yt_mute')
            )
            # Basit YouTube ayarları (maks video/süre) diyalogu
            def _open_yt_simple_settings():
                win = tk.Toplevel(self)
                win.title("YouTube Ayarları")
                win.transient(self)
                try:
                    win.grab_set()
                except Exception:
                    pass
                frm = ttk.Frame(win, padding=12)
                frm.grid(row=0, column=0, sticky="nsew")
                win.columnconfigure(0, weight=1)
                win.rowconfigure(0, weight=1)
                ttk.Label(frm, text="Anahtar kelime başına maksimum video").grid(row=0, column=0, sticky="w")
                def _cur_max() -> int:
                    try:
                        raw = self.ent_yt_max.get().strip() if hasattr(self, 'ent_yt_max') else '35'
                        return max(1, min(500, int(raw or '35')))
                    except Exception:
                        return 35
                var_max = tk.StringVar(value=str(_cur_max()))
                ent_max = ttk.Entry(frm, textvariable=var_max, width=8)
                ent_max.grid(row=0, column=1, sticky="w", padx=(8,0))
                self._Tooltip(ent_max, "Arama başına işlenecek maksimum video sayısı (1-500)")
                ttk.Label(frm, text="Autoplay: video başına süre (sn)").grid(row=1, column=0, sticky="w", pady=(8,0))
                def _cur_secs() -> int:
                    try:
                        return max(2, int(self.ent_yt_secs_per.get())) if hasattr(self, 'ent_yt_secs_per') else 6
                    except Exception:
                        return 6
                var_secs = tk.StringVar(value=str(_cur_secs()))
                ent_secs = ttk.Entry(frm, textvariable=var_secs, width=8)
                ent_secs.grid(row=1, column=1, sticky="w", padx=(8,0), pady=(8,0))
                self._Tooltip(ent_secs, "Autoplay için video başına izlenecek saniye (>=2)")
                btns = ttk.Frame(frm)
                btns.grid(row=2, column=0, columnspan=2, sticky="e", pady=(12,0))
                def _apply_close():
                    try:
                        if hasattr(self, 'ent_yt_max'):
                            v = int(var_max.get() or '35')
                            v = max(1, min(500, v))
                            self.ent_yt_max.delete(0, 'end')
                            self.ent_yt_max.insert(0, str(v))
                    except Exception:
                        pass
                    try:
                        if hasattr(self, 'ent_yt_secs_per'):
                            s = int(var_secs.get() or '6')
                            s = max(2, s)
                            self.ent_yt_secs_per.delete(0, 'end')
                            self.ent_yt_secs_per.insert(0, str(s))
                    except Exception:
                        pass
                    # Kalıcı ayarlara yaz
                    try:
                        if not isinstance(self.settings, dict):
                            self.settings = {}
                        self.settings["yt_max_per_keyword"] = v
                        self.settings["yt_secs_per"] = s
                        # İlgili diğer autoplay alanlarını da mevcut widget'lardan alıp kaydedelim
                        try:
                            sp = str(self.var_yt_speed.get()) if hasattr(self, 'var_yt_speed') else "16"
                            self.settings["yt_speed"] = sp
                        except Exception:
                            pass
                        try:
                            no_cap = bool(self.var_yt_no_per_cap.get()) if hasattr(self, 'var_yt_no_per_cap') else False
                            self.settings["yt_no_per_cap"] = no_cap
                        except Exception:
                            pass
                        try:
                            cap = self.ent_yt_secs_cap.get().strip() if hasattr(self, 'ent_yt_secs_cap') else ''
                            self.settings["yt_secs_cap"] = (int(cap) if cap else None)
                        except Exception:
                            pass
                        try:
                            totm = self.ent_yt_total_cap_min.get().strip() if hasattr(self, 'ent_yt_total_cap_min') else ''
                            self.settings["yt_total_cap_min"] = (int(totm) if totm else None)
                        except Exception:
                            pass
                        try:
                            no_tot = bool(self.var_yt_no_total_cap.get()) if hasattr(self, 'var_yt_no_total_cap') else False
                            self.settings["yt_no_total_cap"] = no_tot
                        except Exception:
                            pass
                        try:
                            ap = bool(self.var_yt_autoplay.get()) if hasattr(self, 'var_yt_autoplay') else False
                            self.settings["yt_autoplay"] = ap
                        except Exception:
                            pass
                        self._save_settings()
                    except Exception:
                        pass
                    try:
                        win.destroy()
                    except Exception:
                        pass
                ttk.Button(btns, text="Uygula", command=_apply_close).grid(row=0, column=0, padx=(0,6))
                ttk.Button(btns, text="Kapat", command=_apply_close).grid(row=0, column=1)
            m_yt.add_separator()
            m_yt.add_command(label="YouTube Ayarları…", command=_open_yt_simple_settings)
            settingsm.add_cascade(label="YouTube", menu=m_yt)

            # Arama alt menüsü
            m_search = tk.Menu(settingsm, tearoff=False)
            m_search.add_command(label="(Arama gecikmesi ve sütun kapsamı)", state='disabled')
            m_search.add_command(label="Arama Ayarları…", command=getattr(self, '_open_search_settings', lambda: None))
            m_search.add_command(label="Arama Kapsamı…", command=getattr(self, '_open_search_scope', lambda: None))
            settingsm.add_cascade(label="Arama", menu=m_search)

            # OneDrive alt menüsü
            m_od = tk.Menu(settingsm, tearoff=False)
            m_od.add_command(label="(Dosyaları OneDrive üzerinde webde açma tercihi)", state='disabled')
            def _get_open_web() -> bool:
                try:
                    return bool((self.settings or {}).get("open_onedrive_web", True))
                except Exception:
                    return True
            self._var_open_web = tk.BooleanVar(value=_get_open_web())
            def _on_toggle_open_web():
                try:
                    if not hasattr(self, 'settings') or self.settings is None:
                        self.settings = {}
                    self.settings["open_onedrive_web"] = bool(self._var_open_web.get())
                    self._save_settings()
                except Exception:
                    pass
            m_od.add_checkbutton(label="OneDrive dosyasını webde açmayı dene", variable=self._var_open_web, command=_on_toggle_open_web)
            def _get_prefer() -> str:
                try:
                    return str((self.settings or {}).get("open_web_prefer", "docx"))
                except Exception:
                    return "docx"
            self._var_open_prefer = tk.StringVar(value=_get_prefer())
            def _on_change_prefer(val: str):
                try:
                    if not hasattr(self, 'settings') or self.settings is None:
                        self.settings = {}
                    self.settings["open_web_prefer"] = val
                    self._save_settings()
                except Exception:
                    pass
            m_od.add_radiobutton(label="Web tercih: DOCX", variable=self._var_open_prefer, value="docx", command=lambda: _on_change_prefer("docx"))
            m_od.add_radiobutton(label="Web tercih: XLSX", variable=self._var_open_prefer, value="xlsx", command=lambda: _on_change_prefer("xlsx"))
            settingsm.add_cascade(label="OneDrive", menu=m_od)

            # Sıfırlama alt menüsü
            m_reset = tk.Menu(settingsm, tearoff=False)
            m_reset.add_command(label="(Ayarları fabrika varsayılanlarına döndür)", state='disabled')
            m_reset.add_command(label="Son Sıfırlamayı Geri Al", command=getattr(self, '_undo_last_reset', lambda: None))
            m_reset.add_command(label="YouTube Ayarlarını Sıfırla", command=getattr(self, '_reset_settings_youtube', lambda: None))
            m_reset.add_command(label="Arama Ayarlarını Sıfırla", command=getattr(self, '_reset_settings_search_only', lambda: None))
            m_reset.add_command(label="Rapor/DOCX Ayarlarını Sıfırla", command=getattr(self, '_reset_settings_docx_only', lambda: None))
            m_reset.add_separator()
            m_reset.add_command(label="Varsayılanlara Sıfırla…", command=getattr(self, '_reset_settings_to_defaults', lambda: None))
            settingsm.add_cascade(label="Sıfırla", menu=m_reset)

            # Referansları sakla ve menü barı yapılandırmasını uygula
            self._menubar = m
            self._menu_file = filem
            self._menu_view = viewm
            self._menu_tools = toolsm
            self._menu_dev = devm
            self._menu_help = helpm
            self._menu_api = apim
            self._menu_about = aboutm
            self._menu_settings = settingsm

            # Başlangıçta tam menü; ardından responsive ile güncellenecek
            try:
                self._set_menubar_compact(False)
            except Exception:
                # Yedek: eski davranış
                try:
                    m.add_cascade(label="Dosya", menu=filem)
                    m.add_cascade(label="Görünüm", menu=viewm)
                    m.add_cascade(label="Araçlar", menu=toolsm)
                    m.add_cascade(label="Ayarlar", menu=settingsm)
                    m.add_cascade(label="Geliştirme", menu=devm)
                    m.add_cascade(label="Yardım", menu=helpm)
                except tk.TclError:
                    pass
            # Menü alt metinleri (durum çubuğunda gösterilecek ipuçları)
            try:
                self._menu_hints = {
                    "Excel Aç": "Excel/CSV dosyasını seçip yükler.",
                    "Seçili Sayfayı Önizle": "Seçili sayfanın ilk 100 satırını görüntüler.",
                    "Seçili Sayfayı CSV Dışa Aktar": "Seçili sayfayı CSV olarak kaydeder.",
                    "Müşteri Listesi Analiz Et...": "Müşteri verileri üzerinde analiz çalıştırır.",
                    "📤 Uygulamayı Paylaş (OneDrive)": "Uygulamayı OneDrive üzerinden paylaşır.",
                    "Çıkış": "Uygulamadan güvenli çıkış yapar.",
                    "Karanlık Mod": "Koyu tema uygular.",
                    "Animasyonlar": "Arayüz animasyonlarını aç/kapat.",
                    "Basit Mod": "Arayüzü sadeleştirir.",
                    "Kurumsal Mod": "Kurumsal renk paleti ve stiller.",
                    "Tüm Menüyü Göster": "Dar ekranda menünün kısaltılmasını kapatır.",
                    "API Anahtarları...": "YouTube vb. API anahtarlarını ayarla.",
                    "Rapor Ayarları...": "DOCX logo, küçük resim ve çıktı ayarları.",
                    "YouTube Bilgi Tabanını Oluştur...": "Anahtar kelimelerden yerel bilgi tabanı üretir.",
                    "API Rehberi (YouTube/X/Places/FB/IG)": "API kullanım rehberini gösterir.",
                    "API Anahtar Durumu": "Kayıtlı API anahtarlarının durumunu gösterir.",
                    "Hızlı Tur (F1)": "Uygulamanın hızlı tanıtım turu.",
                    "Klavye Kısayolları": "Tüm kısayolları listeler.",
                    "Kullanım Kılavuzu": "Kapsamlı kullanım rehberi.",
                    "🔗 Paylaşım Rehberi (OneDrive)": "OneDrive ile paylaşım adımlarını açıklar.",
                    "Hakkında": "Uygulama bilgileri ve sürüm.",
                    # Ayarlar > YouTube
                    "Arama sayfasını tarayıcıda aç": "YouTube sonuçlarını tarayıcıda açar.",
                    "GLOBAL_TOP listesi oluştur": "Tüm kelimelerden global üst liste ekler.",
                    "Videoları otomatik oynat (sessiz)": "Bulunan videoları sessiz modda oynatır.",
                    "Oynatıcıyı göster (headless kapalı)": "Tarayıcı penceresini görünür yapar.",
                    "Oynatırken sesi kapat (mute)": "Autoplay sırasında sesi kapatır.",
                    "YouTube Ayarları…": "Maks. video sayısı ve autoplay süresi.",
                    # Ayarlar > Arama
                    "Arama Ayarları…": "Global arama gecikmesini (debounce) ayarla.",
                    "Arama Kapsamı…": "Global arama için sütun seçimini yap.",
                    # Ayarlar > OneDrive
                    "OneDrive dosyasını webde açmayı dene": "OneDrive dosyasını tarayıcıda açmayı dener.",
                    "Web tercih: DOCX": "Webde DOCX ile açmayı tercih et.",
                    "Web tercih: XLSX": "Webde XLSX ile açmayı tercih et.",
                    # Ayarlar > Rapor/DOCX
                    "Geçersiz logo yolunda uyar": "Logo dosyası yoksa uyarı gösterir.",
                    # Ayarlar > Sıfırla
                    "Son Sıfırlamayı Geri Al": "Bir önceki sıfırlama işleminden önceki ayarları geri getir.",
                    "YouTube Ayarlarını Sıfırla": "Yalnızca YouTube tercihlerini varsayılan yap.",
                    "Arama Ayarlarını Sıfırla": "Arama gecikmesi ve sütun kapsamını sıfırlar.",
                    "Rapor/DOCX Ayarlarını Sıfırla": "DOCX logo/küçük resim ayarlarını sıfırlar.",
                    "Varsayılanlara Sıfırla…": "Tüm ayarları fabrika varsayılanlarına döndürür.",
                }
                # Menü seçimi değiştiğinde ipucu güncelle
                self.bind_all("<<MenuSelect>>", self._on_menu_select)
            except tk.TclError:
                pass
            self.config(menu=self._menubar)
        except tk.TclError:
            pass

    def _on_menu_select(self, _evt=None) -> None:
        """Menü öğesi üzerinde gezinirken durum çubuğunda ipucu göster."""
        hint = ""
        try:
            menus = [getattr(self, attr, None) for attr in (
                '_menu_file', '_menu_view', '_menu_tools', '_menu_settings', '_menu_dev', '_menu_help', '_menu_more'
            )]
            for menu in menus:
                if not menu:
                    continue
                try:
                    lbl = menu.entrycget('active', 'label')
                except Exception:
                    lbl = ""
                if lbl:
                    hint = (getattr(self, '_menu_hints', {}) or {}).get(lbl, "")
                    if hint:
                        break
        except Exception:
            hint = ""
        try:
            if hasattr(self, 'var_status'):
                self.var_status.set(hint or "")
        except Exception:
            pass

    def _attach_global_shortcuts(self) -> None:
        try:
            self.bind_all("<Control-o>", lambda e: self.on_load_excel())
            self.bind_all("<Control-O>", lambda e: self.on_load_excel())
            self.bind_all("<Control-f>", lambda e: self._focus_global_search())
            self.bind_all("<Control-F>", lambda e: self._focus_global_search())
            self.bind_all("<F1>", lambda e: self._show_onboarding(force=True))
            self.bind_all("<Escape>", lambda e: self._clear_search())
            # Yeni kısayollar
            self.bind_all("<Control-Shift-A>", lambda e: self.on_analyze())
            self.bind_all("<Control-Shift-P>", lambda e: self.on_share_application())
            self.bind_all("<Control-Return>", lambda e: self.on_preview())
            self.bind_all("<Control-Enter>", lambda e: self.on_preview())
            self.bind_all("<Control-s>", lambda e: self.on_export_csv())
            self.bind_all("<Control-S>", lambda e: self.on_export_csv())
            self.bind_all("<Control-q>", lambda e: self._on_close())
            self.bind_all("<Control-Q>", lambda e: self._on_close())
            self.bind_all("<Control-k>", lambda e: self._open_api_keys_dialog())
            self.bind_all("<Control-K>", lambda e: self._open_api_keys_dialog())
            self.bind_all("<Control-Shift-Y>", lambda e: self._open_build_yt_dialog())
            self.bind_all("<Control-Shift-R>", lambda e: self._open_report_settings_dialog())
            self.bind_all("<Control-d>", lambda e: self._toggle_dark_mode())
            self.bind_all("<Control-D>", lambda e: self._toggle_dark_mode())
            self.bind_all("<Control-Shift-M>", lambda e: self._toggle_animations())
            self.bind_all("<Control-Shift-C>", lambda e: self._toggle_corporate_mode())
            # Basit Mod kısayolu
            self.bind_all("<Control-Alt-s>", lambda e: self._toggle_simple_mode())
            self.bind_all("<Control-Alt-S>", lambda e: self._toggle_simple_mode())
            # Yardım/rehber kısayolları
            self.bind_all("<Control-slash>", lambda e: self._show_shortcuts())
            self.bind_all("<Control-question>", lambda e: self._open_user_guide())
        except tk.TclError:
            pass

    def _focus_global_search(self) -> None:
        try:
            if hasattr(self, 'ent_global_search'):
                self.ent_global_search.focus_set()
                self.ent_global_search.select_range(0, 'end')
        except tk.TclError:
            pass

    def _show_about(self) -> None:
        message = (
            "Excel Reader & Marketing Analyzer\n\n"
            "Excel dosyalarını önizleme, CSV dışa aktarma ve müşteri analizi yapmanızı sağlar.\n"
            "YouTube özetleyici ile anahtar kelimelere göre video analizi oluşturabilirsiniz."
        )
        try:
            messagebox.showinfo("Hakkında", message)
        except tk.TclError:
            pass

    def _show_shortcuts(self) -> None:
        msg = (
            "Kısayollar:\n\n"
            "Ctrl+O: Excel aç\n"
            "Ctrl+F: Global arama alanına odaklan\n"
            "Ctrl+Enter: Seçili sayfayı önizle\n"
            "Ctrl+S: Seçili sayfayı CSV dışa aktar\n"
            "Ctrl+Shift+A: Müşteri listesi analiz et\n"
            "Ctrl+Shift+P: Uygulamayı OneDrive ile paylaş\n"
            "Ctrl+Q: Çıkış\n"
            "Ctrl+K: API Anahtarları\n"
            "Ctrl+Shift+Y: YouTube bilgi tabanı oluştur\n"
            "Ctrl+D: Karanlık mod aç/kapat\n"
            "Ctrl+Shift+M: Animasyonlar aç/kapat\n"
            "Ctrl+Shift+C: Kurumsal mod aç/kapat\n"
            "Ctrl+Alt+S: Basit mod aç/kapat\n"
            "Enter: Sayfa aramasında ilk eşleşmeyi önizle\n"
            "Esc: Aramayı temizle\n"
            "F1: Hızlı tur"
        )
        try:
            messagebox.showinfo("Klavye Kısayolları", msg)
        except tk.TclError:
            pass

    def _show_share_guide(self) -> None:
        """OneDrive üzerinden 'Uygulamayı Paylaş' özelliği için kısa rehber."""
        guide = (
            "Uygulamayı Paylaş (OneDrive) Rehberi\n\n"
            "Bu özellik, çalışma klasörünüzü zipleyip OneDrive'a kopyalar ve paylaşıma hazır hale getirir.\n\n"
            "Nasıl çalışır?\n"
            "1) Dosya > 'Uygulamayı Paylaş (OneDrive)' seçeneğini tıklayın.\n"
            "2) Uygulama, OneDrive/ExcelReader/Installers klasöründe bir ZIP paketi oluşturur.\n"
            "3) Ayarlarda Microsoft Graph erişim token'ınız (ms_graph_access_token) varsa, herkese açık (anonim) bir paylaşım linki oluşturulur ve panoya kopyalanır.\n"
            "4) Token yoksa, OneDrive klasörü açılır; buradan dosyayı el ile paylaşabilirsiniz.\n\n"
            "Gereksinimler\n"
            "- Bilgisayarınızda OneDrive kurulu ve oturumunuz açık olmalı.\n"
            "- Otomatik link için Microsoft Graph 'createLink' yetkili erişim belirteci gerekir.\n"
            "  Bu belirteci settings.json içindeki 'ms_graph_access_token' alanına ekleyebilirsiniz.\n\n"
            "Alıcılar ne yapacak?\n"
            "- ZIP dosyasını indirip klasöre çıkarsınlar.\n"
            "- settings.json içinde kendi API anahtarlarını (OPENAI_API_KEY, YOUTUBE_API_KEY vb.) ekleyebilirler.\n"
            "- Python yüklüyse excel_gui.py dosyasını çalıştırarak uygulamayı başlatabilirler.\n\n"
            "Notlar\n"
            "- settings.json paylaşım paketine dahil edilmez; gizli anahtarlarınız korunur.\n"
            "- Ayarlarda 'open_onedrive_web' açıksa paylaşım sonrası OneDrive web arayüzü de açılabilir.\n"
        )
        try:
            messagebox.showinfo("Paylaşım Rehberi", guide)
        except tk.TclError:
            # GUI mesaj kutusu açılamazsa log'a yaz
            try:
                self._log(guide)
            except Exception:
                pass

    def _show_onboarding(self, force: bool = False) -> None:
        """İlk kullanım için basit 'Hızlı Tur' penceresi."""
        try:
            win = tk.Toplevel(self)
            win.title("Hoş Geldiniz")
            win.transient(self)
            win.grab_set()
            frm = ttk.Frame(win, padding=14)
            frm.grid(row=0, column=0, sticky="nsew")
            win.columnconfigure(0, weight=1)
            win.rowconfigure(0, weight=1)

            steps = [
                "1) Dosya > Excel Aç (Ctrl+O) ile Excel dosyanızı seçin.",
                "2) Soldaki listeden bir sayfa seçip Önizle'ye tıklayın.",
                "3) Filtreleri isteğe göre doldurup 'Müşteri Listesi Analiz Et' deyin.",
                "4) YouTube sekmesinde anahtar kelimeler girip özet oluşturabilirsiniz.",
            ]
            ttk.Label(frm, text="Excel Reader & Marketing Analyzer'a hoş geldiniz!", font=("Segoe UI", 11, "bold")).grid(row=0, column=0, sticky="w")
            txt = ttk.Label(frm, text="\n".join(steps), justify="left")
            txt.grid(row=1, column=0, sticky="w", pady=(8, 12))

            var_dont = tk.BooleanVar(value=not force)
            chk = ttk.Checkbutton(frm, text="Bir daha gösterme", variable=var_dont)
            chk.grid(row=2, column=0, sticky="w")

            btns = ttk.Frame(frm)
            btns.grid(row=3, column=0, sticky="e", pady=(10, 0))
            ttk.Button(btns, text="Başla", command=win.destroy).grid(row=0, column=0, padx=(0,6))

            def on_close():
                try:
                    if not isinstance(self.settings, dict):
                        self.settings = {}
                    self.settings["show_onboarding"] = not var_dont.get()
                    self._save_settings()
                except Exception:
                    pass
                win.destroy()

            win.protocol("WM_DELETE_WINDOW", on_close)
        except tk.TclError:
            pass

    # Event handlers
    def on_load_excel(self) -> None:
        # İlerleme/ETA gösterimi (dosya okuma + sayfaları listeleme)
        self._pending_task_name = "Excel Yükleme"
        self._progress_show()
        self._progress_reset()
        try:
            self._progress_set_hint("Dosya seçiliyor…")
        except Exception:
            pass
        path = filedialog.askopenfilename(title="Excel dosyası seçin", initialdir=self.last_dir, filetypes=[
            ("Excel Files", "*.xlsx *.xls"), ("All Files", "*.*")
        ])
        if not path:
            self._progress_hide()
            return
        try:
            self._progress_set_hint("Dosya okunuyor…")
            self._progress_update(1, 3)
        except Exception:
            pass
        ok = self.reader.load_file(path)
        if not ok:
            messagebox.showerror("Hata", "Excel dosyası yüklenemedi.")
            self._progress_hide()
            return
        self.loaded_excel_path = path
        # Son dosyalar listesine ekle ve kaydet
        try:
            if not hasattr(self, 'recent_files'):
                self.recent_files = []
            # Liste başına ekle, varsa kaldırıp öne al
            if path in self.recent_files:
                self.recent_files.remove(path)
            self.recent_files.insert(0, path)
            # İlk 10 kaydı tut (görüntülemede 5 kullanıyoruz)
            self.recent_files = self.recent_files[:10]
            if isinstance(self.settings, dict):
                self.settings['recent_files'] = list(self.recent_files)
            self._save_settings()
        except Exception:
            pass
        # Header'da dosya adını göster
        try:
            if hasattr(self, 'lbl_file'):
                self.lbl_file.configure(text=f"Dosya: {os.path.basename(path)}")
        except (tk.TclError, AttributeError):
            pass
        self.last_dir = os.path.dirname(path)
        try:
            self._progress_set_hint("Sayfalar listeleniyor…")
            self._progress_update(2, 3)
        except Exception:
            pass
        sheets = self.reader.get_sheet_names()
        self._all_sheets = list(sheets)
        self._populate_sheet_list(self._all_sheets)
        self._log(f"Yüklendi: {os.path.basename(path)} - {len(sheets)} sayfa")
        self.var_status.set("Excel yüklendi")
        try:
            self._progress_set_hint("Tamamlandı")
            self._progress_update(3, 3)
        except Exception:
            pass
        self._progress_hide()
        # Auto-select first and preview
        if sheets:
            self.lst_sheets.selection_clear(0, tk.END)
            self.lst_sheets.selection_set(0)
            self.on_preview()

    def _quick_open(self, path: str) -> None:
        if not Path(path).exists():
            messagebox.showinfo("Bilgi", "Örnek dosya bulunamadı. Önce oluşturun (create_sample.py)")
            return
        ok = self.reader.load_file(path)
        if not ok:
            messagebox.showerror("Hata", "Excel dosyası yüklenemedi.")
            return
        self.loaded_excel_path = path
        try:
            if hasattr(self, 'lbl_file'):
                self.lbl_file.configure(text=f"Dosya: {os.path.basename(path)}")
        except (tk.TclError, AttributeError):
            pass
        self.last_dir = os.path.dirname(path)
        sheets = self.reader.get_sheet_names()
        self._all_sheets = list(sheets)
        self._populate_sheet_list(self._all_sheets)
        self._log(f"Yüklendi: {os.path.basename(path)} - {len(sheets)} sayfa")
        self.var_status.set("Excel yüklendi")
        if sheets:
            self.lst_sheets.selection_set(0)
            self.on_preview()

    def on_preview(self) -> None:
        idxs = self.lst_sheets.curselection()
        if not idxs:
            messagebox.showinfo("Bilgi", "Lütfen bir sayfa seçin.")
            return
        sheet = self.lst_sheets.get(idxs[0])
        # İlerleme çubuğunu hazırla
        self._pending_task_name = "Önizleme"
        self._progress_show()
        self._progress_reset()
        try:
            self._progress_set_hint("Önizleme oluşturuluyor…")
        except Exception:
            pass
        df = self.reader.get_sheet_data(sheet)
        if df is None:
            messagebox.showerror("Hata", "Sayfa verisi alınamadı.")
            self._progress_hide()
            return
        self.current_df_preview = df.head(100)
        try:
            total = len(self.current_df_preview)
        except Exception:
            total = 0
        try:
            self.prg_header.configure(maximum=max(1, total))
        except Exception:
            pass
        self._render_preview(self.current_df_preview)
        self._log(f"Önizleme: {sheet} (ilk {len(self.current_df_preview)} satır)")
        # Önizleme verisinden filtre önerilerini üret ve combobox'ları doldur
        try:
            self._refresh_filter_suggestions_from_df(self.current_df_preview)
        except (ValueError, KeyError, AttributeError, TypeError) as e:
            self._log(f"Öneriler güncellenemedi: {e}")
        self.var_status.set("Önizleme güncellendi")
        self._progress_set_hint("Tamamlandı")
        self._progress_hide()

    def _render_preview(self, df: pd.DataFrame) -> None:
        # Clear
        for col in self.tree.get_children(""):
            self.tree.delete(col)
        self.tree.delete(*self.tree.get_children())
        self.tree.configure(columns=list(df.columns))
        # Set headings
        for c in df.columns:
            self.tree.heading(c, text=str(c))
            self.tree.column(c, width=max(80, int(8 * len(str(c)))))
        # Insert rows
        total_rows = len(df)
        # Dinamik adımlama: yaklaşık 20 güncelleme olacak şekilde adım belirle
        step = max(1, total_rows // 20) if total_rows else 1
        for i, (_, row) in enumerate(df.iterrows()):
            values = [row[c] for c in df.columns]
            self.tree.insert("", tk.END, values=values)
            try:
                # İlerleme güncellemelerini seyrekle: her 'step' satırda veya son satırda
                if (i % step) == 0 or (i + 1) == total_rows:
                    self._progress_update(i+1, max(1, total_rows))
            except Exception:
                pass
        # Kurumsal modda zebra uygula
        if getattr(self, 'corporate_mode', False):
            self._apply_tree_zebra()
        # Global arama aktifse uygula
        try:
            if hasattr(self, 'var_global_search') and self.var_global_search.get().strip():
                self._apply_global_search()
        except (AttributeError, tk.TclError):
            pass

    # Global Search
    def _apply_global_search(self, *_evt) -> None:
        try:
            q = (self.var_global_search.get() if hasattr(self, 'var_global_search') else "").strip().lower()
        except AttributeError:
            q = ""

        # Önizleme ağacı
        try:
            self._filter_treeview(self.tree, q, store_name="preview")
        except tk.TclError:
            pass

        # Analiz sonuçları ağacı
        try:
            self._filter_treeview(self.tree_results, q, store_name="results")
        except tk.TclError:
            pass

        # Durum çubuğunda görünür/toplam satır sayısını göster
        try:
            if q:
                # Preview counts
                try:
                    vis_prev = len(self.tree.get_children())
                except tk.TclError:
                    vis_prev = 0
                det_prev = len(getattr(self, '_preview_detached', set()))
                tot_prev = vis_prev + det_prev
                # Results counts
                try:
                    vis_res = len(self.tree_results.get_children())
                except tk.TclError:
                    vis_res = 0
                det_res = len(getattr(self, '_results_detached', set()))
                tot_res = vis_res + det_res
                self.var_status.set(f"Arama: Önizleme {vis_prev}/{tot_prev} • Sonuçlar {vis_res}/{tot_res}")
            else:
                self.var_status.set("Hazır")
        except Exception:
            pass

    def _filter_treeview(self, tree: ttk.Treeview, q: str, store_name: str) -> None:
        # Detach edilen öğeleri takip et
        det_attr = f"_{store_name}_detached"
        if not hasattr(self, det_attr):
            setattr(self, det_attr, set())
        detached = getattr(self, det_attr)

        # Arama kapsamı: seçili sütunlar
        cols = list(tree['columns'])
        selected_cols = getattr(self, 'search_columns', None)
        # Seçili sütunlar listesi geçerli bir koleksiyon mu? (set/list/tuple)
        if isinstance(selected_cols, (set, list, tuple)) and selected_cols:
            # İsim -> index eşleştir
            sc = set(selected_cols)
            idxes = [i for i, name in enumerate(cols) if name in sc]
        else:
            idxes = list(range(len(cols)))

        # matches() fonksiyonu kullanılmıyordu; kaldırıldı

        # Renk paleti ve highlight (kolon bazlı tonlar)
        is_dark = getattr(self, 'dark_mode', False)
        dark_colors = ['#2a3f6f', '#234f3b', '#5a3a1a', '#3a2f5a', '#1f3a4a']
        light_colors = ['#eef4ff', '#e8fff4', '#fff3e0', '#f3e8ff', '#eaf7ff']
        palette = dark_colors if is_dark else light_colors
        for i, col in enumerate(palette):
            try:
                tree.tag_configure(f'search{i}', background=col)
            except tk.TclError:
                pass

        if not q:
            # Tümünü geri getir ve etiketleri temizle
            for iid in list(detached):
                try:
                    tree.reattach(iid, '', 'end')
                except tk.TclError:
                    pass
            detached.clear()
            # Etiketleri sil
            try:
                for iid in tree.get_children():
                    tree.item(iid, tags=())
            except tk.TclError:
                pass
            return

        def first_match_index(iid: str) -> int:
            try:
                vals = tree.item(iid, 'values')
            except tk.TclError:
                return -1
            if not vals:
                return -1
            for i, v in enumerate(vals):
                if i not in idxes:
                    continue
                try:
                    s = str(v).lower()
                except (AttributeError, UnicodeError):
                    try:
                        s = (v or '').decode('utf-8', 'ignore').lower()  # type: ignore[attr-defined]
                    except (AttributeError, UnicodeError):
                        s = str(v).lower()
                if q in s:
                    return i
            return -1

        # Görünenler arasında eşleşmeyenleri ayır, eşleşenleri vurgula
        try:
            for iid in list(tree.get_children()):
                idx = first_match_index(iid)
                if idx != -1:
                    try:
                        tag = f'search{idx % len(palette)}'
                        tree.item(iid, tags=(tag,))
                    except tk.TclError:
                        pass
                else:
                    try:
                        tree.detach(iid)
                        detached.add(iid)
                    except tk.TclError:
                        pass
        except tk.TclError:
            pass

        # Daha önce ayrılanlar içinde eşleşenleri geri getir
        for iid in list(detached):
            idx = first_match_index(iid)
            if idx != -1:
                try:
                    tree.reattach(iid, '', 'end')
                    tag = f'search{idx % len(palette)}'
                    tree.item(iid, tags=(tag,))
                    detached.discard(iid)
                except tk.TclError:
                    continue

    def _cancel_search_job(self):
        if getattr(self, '_search_job', None) is not None:
            try:
                self.after_cancel(self._search_job)
            except tk.TclError:
                pass
            self._search_job = None

    def _schedule_search(self):
        # Debounce: 250ms sonra uygula
        self._cancel_search_job()
        try:
            delay = int(getattr(self, 'search_debounce_ms', 250) or 250)
            self._search_job = self.after(delay, self._apply_global_search)
        except tk.TclError:
            # Yedek: doğrudan uygula
            self._apply_global_search()

    def _clear_search(self, *_evt) -> None:
        """Arama kutusunu temizle ve tüm öğeleri geri getir."""
        try:
            if hasattr(self, 'var_global_search'):
                self.var_global_search.set("")
        except Exception:
            pass
        # Filtreyi sıfırla
        try:
            self._apply_global_search()
        except Exception:
            pass
        # Arama girişine odaklan
        try:
            # frm_search içindeki Entry'yi bulmak yerine Treeview üzerinde odak kaldırma da yeterli
            self.focus_set()
        except Exception:
            pass

    def _populate_sheet_list(self, sheets: list[str]) -> None:
        """Sayfa listbox'ını verilen liste ile doldurur."""
        try:
            self.lst_sheets.delete(0, tk.END)
            for s in sheets:
                self.lst_sheets.insert(tk.END, s)
        except tk.TclError:
            pass

    def _update_sheet_filter(self) -> None:
        term = ""
        try:
            term = (self.var_sheet_search.get() if hasattr(self, 'var_sheet_search') else "").strip().lower()
        except Exception:
            term = ""
        base = list(getattr(self, '_all_sheets', []) or [])
        if not base:
            # Yedek: reader'dan çek
            try:
                base = list(self.reader.get_sheet_names())
            except Exception:
                base = []
        if not term:
            self._populate_sheet_list(base)
            # Filtre temizlendiğinde ilk öğeyi otomatik seç
            try:
                if self.lst_sheets.size() > 0:
                    self.lst_sheets.selection_clear(0, tk.END)
                    self.lst_sheets.selection_set(0)
            except tk.TclError:
                pass
            return
        filtered = [s for s in base if term in str(s).lower()]
        self._populate_sheet_list(filtered)
        # Filtre sonucunda ilk öğeyi otomatik seç
        try:
            if self.lst_sheets.size() > 0:
                self.lst_sheets.selection_clear(0, tk.END)
                self.lst_sheets.selection_set(0)
        except tk.TclError:
            pass

    def _preview_first_sheet(self) -> None:
        """Sayfa arama alanında Enter ile ilk listedeki sayfayı önizle."""
        try:
            if self.lst_sheets.size() > 0:
                # Önce mevcut seçimleri temizle, sonra ilkini seç ve önizle
                self.lst_sheets.selection_clear(0, tk.END)
                self.lst_sheets.selection_set(0)
                self.on_preview()
        except tk.TclError:
            pass

    def _open_search_settings(self) -> None:
        """Arama gecikmesi (debounce) ayarı için basit diyalog."""
        win = tk.Toplevel(self)
        try:
            win.title("Arama Ayarları")
            win.transient(self)
            win.grab_set()
        except tk.TclError:
            pass
        frm = ttk.Frame(win, padding=12)
        frm.grid(row=0, column=0, sticky="nsew")
        win.columnconfigure(0, weight=1)
        win.rowconfigure(0, weight=1)

        ttk.Label(frm, text="Gecikme (ms):").grid(row=0, column=0, sticky="w")
        var_ms = tk.StringVar(value=str(getattr(self, 'search_debounce_ms', 250)))
        ent_ms = ttk.Entry(frm, textvariable=var_ms, width=8)
        ent_ms.grid(row=0, column=1, sticky="w", padx=(6,0))
        self._Tooltip(ent_ms, "Arama tuşlamalarından sonra bekleme süresi")

        btns = ttk.Frame(frm)
        btns.grid(row=1, column=0, columnspan=2, sticky="e", pady=(10,0))

        def on_apply():
            try:
                val = int(var_ms.get())
                if val < 0:
                    val = 0
                self.search_debounce_ms = val
                # Ayarı kalıcı olarak kaydet
                try:
                    if isinstance(self.settings, dict):
                        self.settings["search_debounce_ms"] = val
                    # _save_settings yalnızca belirli anahtarları yazsa da, buraya eklendiğini aşağıda güncelleyeceğiz
                except Exception:
                    pass
                try:
                    self._save_settings()
                except Exception:
                    pass
            except ValueError:
                pass
            try:
                win.destroy()
            except tk.TclError:
                pass

        ttk.Button(btns, text="Uygula", command=on_apply).grid(row=0, column=0, padx=(0,6))
        ttk.Button(btns, text="Kapat", command=lambda: (on_apply())).grid(row=0, column=1)

    def _on_toggle_show_browser(self) -> None:
        """YouTube autoplay için 'tarayıcıyı göster' kutusu değişince ayarı kaydet."""
        try:
            val = bool(self.var_yt_show_browser.get()) if hasattr(self, 'var_yt_show_browser') else False
        except Exception:
            val = False
        try:
            if not isinstance(self.settings, dict):
                self.settings = {}
            self.settings["yt_show_browser_default"] = val
            # Diğer ayarları bozmadan yaz
            self._save_settings()
        except Exception:
            # Sessizce yut; GUI akışını bozma
            pass

    def _on_change_type_speed(self) -> None:
        """Yazma hızı combobox'ı değişince ayarı kalıcı olarak yaz."""
        try:
            val = self.cmb_yt_type_speed.get()
        except Exception:
            val = 'Orta'
        if val not in ("Hızlı","Orta","Yavaş"):
            val = 'Orta'
        try:
            if not isinstance(self.settings, dict):
                self.settings = {}
            self.settings['yt_type_speed'] = val
            self._save_settings()
        except Exception:
            pass

    def _on_toggle_autoplay_options(self) -> None:
        """Autoplay alt ayarlarının (hız/süre/mute) aktifliğini, ana seçeneğe göre güncelle."""
        try:
            on = bool(self.var_yt_autoplay.get()) if hasattr(self, 'var_yt_autoplay') else False
        except Exception:
            on = False
        state = ("normal" if on else "disabled")
        # Hız combobox
        try:
            if hasattr(self, 'cmb_yt_speed') and self.cmb_yt_speed:
                self.cmb_yt_speed.configure(state=("readonly" if on else "disabled"))
        except tk.TclError:
            pass
        # Süre entry
        try:
            if hasattr(self, 'ent_yt_secs_per') and self.ent_yt_secs_per:
                self.ent_yt_secs_per.configure(state=state)
        except tk.TclError:
            pass
        # Süre üst sınır entry — "üst sınır yok" işaretliyse devre dışı
        try:
            if hasattr(self, 'ent_yt_secs_cap') and self.ent_yt_secs_cap:
                no_per_cap = bool(self.var_yt_no_per_cap.get()) if hasattr(self, 'var_yt_no_per_cap') else False
                st = "disabled" if (not on or no_per_cap) else "normal"
                self.ent_yt_secs_cap.configure(state=st)
        except tk.TclError:
            pass
        # Toplam süre sınırı (dk) — "sınır yok" işaretliyse devre dışı bırak
        try:
            if hasattr(self, 'ent_yt_total_cap_min') and self.ent_yt_total_cap_min:
                no_cap = bool(self.var_yt_no_total_cap.get()) if hasattr(self, 'var_yt_no_total_cap') else False
                st = "disabled" if (not on or no_cap) else "normal"
                self.ent_yt_total_cap_min.configure(state=st)
        except tk.TclError:
            pass
        # Mute checkbox
        try:
            if hasattr(self, 'chk_yt_mute') and self.chk_yt_mute:
                self.chk_yt_mute.configure(state=state)
        except tk.TclError:
            pass
        # Ayarları kalıcı hale getir
        try:
            if not isinstance(self.settings, dict):
                self.settings = {}
            self.settings["yt_autoplay"] = on
            try:
                self.settings["yt_speed"] = str(self.var_yt_speed.get()) if hasattr(self, 'var_yt_speed') else "16"
            except Exception:
                pass
            try:
                self.settings["yt_no_per_cap"] = bool(self.var_yt_no_per_cap.get()) if hasattr(self, 'var_yt_no_per_cap') else False
            except Exception:
                pass
            try:
                cap = self.ent_yt_secs_cap.get().strip() if hasattr(self, 'ent_yt_secs_cap') else ''
                self.settings["yt_secs_cap"] = (int(cap) if cap else None)
            except Exception:
                pass
            try:
                self.settings["yt_no_total_cap"] = bool(self.var_yt_no_total_cap.get()) if hasattr(self, 'var_yt_no_total_cap') else False
            except Exception:
                pass
            try:
                totm = self.ent_yt_total_cap_min.get().strip() if hasattr(self, 'ent_yt_total_cap_min') else ''
                self.settings["yt_total_cap_min"] = (int(totm) if totm else None)
            except Exception:
                pass
            try:
                self.settings["yt_mute"] = bool(self.var_yt_mute.get()) if hasattr(self, 'var_yt_mute') else True
            except Exception:
                pass
            self._save_settings()
        except Exception:
            pass

    def _on_toggle_full_menu(self) -> None:
        """'Tüm Menüyü Göster' seçeneği değiştiğinde menü düzenini güncelle."""
        try:
            full = bool(self.var_menu_full.get()) if hasattr(self, 'var_menu_full') else True
        except Exception:
            full = True
        try:
            if full:
                self._set_menubar_compact(False)
                self._menu_compact = False
            else:
                # Genişliğe göre yeniden hesapla
                try:
                    w = int(self.winfo_width())
                except tk.TclError:
                    w = 1200
                menu_compact = w < 920
                self._set_menubar_compact(menu_compact)
                self._menu_compact = menu_compact
        except Exception:
            pass

    def _open_search_scope(self) -> None:
        # Mevcut sütunları al
        cols = []
        try:
            cols = list(self.tree['columns'])
        except tk.TclError:
            pass
        if not cols:
            try:
                cols = list(self.tree_results['columns'])
            except tk.TclError:
                cols = []
        if not cols:
            messagebox.showinfo("Bilgi", "Seçilecek sütun bulunamadı. Önce veri yükleyin veya analiz yapın.")
            return

        win = tk.Toplevel(self)
        win.title("Arama Kapsamı")
        win.transient(self)
        win.grab_set()
        frm = ttk.Frame(win, padding=12)
        frm.grid(row=0, column=0, sticky="nsew")
        win.columnconfigure(0, weight=1)
        win.rowconfigure(0, weight=1)

        ttk.Label(frm, text="Aranacak sütunları seçin:").grid(row=0, column=0, sticky="w")
        vars_map = {}
        cur = set(getattr(self, 'search_columns', []))
        for i, c in enumerate(cols):
            v = tk.BooleanVar(value=(not cur or c in cur))
            chk = ttk.Checkbutton(frm, text=str(c), variable=v)
            chk.grid(row=i+1, column=0, sticky="w")
            vars_map[c] = v

        btns = ttk.Frame(frm)
        btns.grid(row=len(cols)+1, column=0, sticky="ew", pady=(8,0))
        def select_all():
            for v in vars_map.values():
                v.set(True)
        def clear_all():
            for v in vars_map.values():
                v.set(False)
        ttk.Button(btns, text="Tümünü Seç", command=select_all).grid(row=0, column=0, padx=(0,6))
        ttk.Button(btns, text="Temizle", command=clear_all).grid(row=0, column=1, padx=(0,6))
        def apply_and_close():
            chosen = {c for c, v in vars_map.items() if v.get()}
            self.search_columns = chosen
            # Ayarlara kaydet
            try:
                if not isinstance(self.settings, dict):
                    self.settings = {}
                self.settings["search_columns"] = sorted(list(chosen))
                self._save_settings()
            except Exception:
                pass
            try:
                self._apply_global_search()
            except (tk.TclError, AttributeError, ValueError):
                pass
            win.destroy()
        ttk.Button(btns, text="Uygula", style="Primary.TButton", command=apply_and_close).grid(row=0, column=2)

    def on_export_csv(self) -> None:
        idxs = self.lst_sheets.curselection()
        if not idxs:
            messagebox.showinfo("Bilgi", "Lütfen bir sayfa seçin.")
            return
        sheet = self.lst_sheets.get(idxs[0])
        out = filedialog.asksaveasfilename(
            title="CSV çıktısı kaydet",
            defaultextension=".csv",
            filetypes=[("CSV", "*.csv")],
            initialfile=f"{sheet}.csv",
            initialdir=self.last_dir,
        )
        if not out:
            return
        # İlerleme/ETA: basit gösterim
        self._pending_task_name = "CSV Dışa Aktarım"
        self._progress_show()
        self._progress_reset()
        self._progress_set_hint("CSV kaydediliyor…")
        if self.var_excel_csv.get():
            ok = self.reader.save_to_csv(sheet, out, sep=';', encoding='utf-8-sig')
        else:
            ok = self.reader.save_to_csv(sheet, out)
        self._progress_set_hint("Tamamlandı")
        self._progress_hide()
        if ok:
            self._log(f"CSV kaydedildi: {out}")
            self.var_status.set("CSV kaydedildi")
            try:
                if os.name == "nt":
                    os.startfile(os.path.dirname(out))  # type: ignore[attr-defined]
            except OSError:
                pass
        else:
            messagebox.showerror("Hata", "CSV kaydedilemedi.")

    def on_analyze(self) -> None:
        path = filedialog.askopenfilename(title="Müşteri listesi (CSV/XLSX)", initialdir=self.last_dir, filetypes=[
            ("CSV", "*.csv"), ("Excel", "*.xlsx *.xls *.xlsm *.xlsb *.ods *.odf *.odt *.fods")
        ])
        if not path:
            return

        # Limits
        try:
            max_kw = int(self.ent_kw.get() or "15")
            max_lt = int(self.ent_lt.get() or "10")
        except ValueError:
            messagebox.showwarning("Uyarı", "Geçersiz sayı girdiniz. Varsayılan 15/10 kullanılacak.")
            max_kw, max_lt = 15, 10

        # Read input (multi-format)
        try:
            is_csv = path.lower().endswith('.csv')
            ext = os.path.splitext(path)[1].lower()
            eng = None
            if is_csv:
                df = read_csv_smart(path)
            else:
                if ext in ('.xlsx', '.xlsm'):
                    eng = 'openpyxl'
                elif ext == '.xls':
                    eng = 'xlrd'
                elif ext == '.xlsb':
                    eng = 'pyxlsb'
                elif ext in ('.ods', '.odf', '.odt', '.fods'):
                    eng = 'odf'
                if eng:
                    df = pd.read_excel(path, engine=eng)
                else:
                    df = pd.read_excel(path)
        except (FileNotFoundError, OSError, ValueError, UnicodeDecodeError, ImportError, ParserError, EmptyDataError) as e:
            messagebox.showerror("Hata", f"Dosya okunamadı: {e}")
            return

        # Girdi doğrulama: gerekli sütunlar var mı? (en azından 'name' eşleşmeli)
        def _has_name_col(columns) -> bool:
            try:
                aliases = set(["name"]) | set(COLUMN_ALIASES.get("name", []))
                norm_cols = [str(c).strip().lower() for c in columns]
                for c in norm_cols:
                    if c in {a.strip().lower() for a in aliases}:
                        return True
                return False
            except (AttributeError, TypeError):
                return False

        def _try_fix_header(path: str, df0: pd.DataFrame, is_csv: bool, eng: str | None) -> tuple[pd.DataFrame, str | None]:
            # Zaten uygun ise dokunma
            if _has_name_col(df0.columns):
                return df0, None
            note: str | None = None
            if not is_csv:
                # Excel: İlk 5 satırdan header aramayı dene
                for hdr in range(1, 5):
                    try:
                        if eng:
                            df_alt = pd.read_excel(path, engine=eng, header=hdr)
                        else:
                            df_alt = pd.read_excel(path, header=hdr)
                        if _has_name_col(df_alt.columns):
                            note = f"Başlık satırı otomatik {hdr+1}. satır olarak algılandı"
                            return df_alt, note
                    except (ValueError, OSError, ImportError):
                        continue
            else:
                # CSV: İlk 5 satırı atlayarak farklı encodinglerle dene
                encodings = ["utf-8", "utf-8-sig", "cp1254", "windows-1254", "iso-8859-9", "latin1"]
                for skip in range(0, 5):
                    for enc in encodings:
                        try:
                            df_alt = pd.read_csv(path, sep=None, engine='python', encoding=enc, skiprows=skip)
                            if _has_name_col(df_alt.columns):
                                note = f"Başlık satırı otomatik {skip+1}. satırda bulundu (encoding: {enc})"
                                return df_alt, note
                        except (UnicodeDecodeError, OSError, ParserError, EmptyDataError, ValueError):
                            continue
            return df0, None

        df, header_note = _try_fix_header(path, df, is_csv, eng)
        if header_note:
            self._log(header_note)
        # Hâlâ name sütunu bulunamıyorsa kullanıcıyı bilgilendir
        if not _has_name_col(df.columns):
            cols_preview = ", ".join([str(c) for c in list(df.columns)[:10]])
            messagebox.showerror(
                "Hata",
                "Gerekli sütun bulunamadı. Lütfen dosyada firma/müşteri adını içeren bir sütun olduğundan ve başlık satırının doğru olduğundan emin olun.\n\n"
                + "Beklenen sütun adlarından bazıları: name, Müşteri Adı, Firma, Şirket, Company\n"
                + f"Algılanan ilk sütunlar: {cols_preview}"
            )
            self._log(f"Uyarı: Gerekli 'name' sütunu algılanamadı. Sütunlar: {list(df.columns)}")
            return

        # Yalnızca isim (title/name) varsa otomatik web keşfi ve analizini aç
        def _nonempty_ratio(series) -> float:
            try:
                s = series.fillna("").astype(str).str.strip()
                total = len(s)
                if total == 0:
                    return 0.0
                return float(s.ne("").sum()) / float(total)
            except (AttributeError, TypeError, ValueError):
                return 0.0

        def _has_meaningful(col_key: str) -> bool:
            # COLUMN_ALIASES üzerinden ilgili kolonlardan en az birinde anlamlı veri var mı?
            try:
                candidates = {col_key}
                candidates.update({a.strip().lower() for a in COLUMN_ALIASES.get(col_key, [])})
                for c in df.columns:
                    c_norm = str(c).strip().lower()
                    if c_norm in candidates:
                        if _nonempty_ratio(df[c]) >= 0.1:
                            return True
                return False
            except (KeyError, AttributeError, TypeError, ValueError):
                return False

        has_website_data = _has_meaningful("website")
        has_social_data = any(_has_meaningful(k) for k in ("instagram","twitter","facebook","linkedin","youtube","tiktok"))

        # Sadece isim varsa ya da web alanı boşsa -> keşfi ve web analizini otomatik etkinleştir
        auto_enabled = []
        if not has_website_data:
            if not self.var_discover.get():
                self.var_discover.set(True)
                auto_enabled.append("discover_online")
            if not self.var_web.get():
                self.var_web.set(True)
                auto_enabled.append("web_analysis")
        # Sosyal profiller de yoksa sosyal analizi açmayı öner (profil keşfi de yapılır)
        if not has_social_data and not self.var_social.get():
            self.var_social.set(True)
            auto_enabled.append("social_analysis")
        if auto_enabled:
            self._log("Otomatik etkinleştirildi: " + ", ".join(auto_enabled))

        # Analizi arka planda çalıştır ve ilerlemeyi başlıkta göster
        self._set_busy(True, "Analiz yapılıyor...")
        self._analysis_start_time = time.time()
        self._pending_task_name = "Müşteri Analizi"
        self._progress_show()
        self._progress_reset()
        # Analiz başlangıcı: kayıtlar işleniyor ipucunu göster
        try:
            self._progress_set_hint("Kayıtlar işleniyor…")
        except Exception:
            pass

        # Analizi iş parçacığında çalıştır
        def _run():
            nonlocal df, path, is_csv, eng
            try:
                # İlerleme geri çağrısı: GUI'yi ana threadda güncelle
                def _cb(done: int, total: int):
                    try:
                        self.after(0, lambda d=done, t=total: self._progress_update(d, t))
                    except tk.TclError:
                        pass
                # Aşama ipuçları için geri çağrı
                def _ph(hint: str):
                    try:
                        self.after(0, lambda h=hint: self._progress_set_hint(h))
                    except tk.TclError:
                        pass
                reports_local = analyze_customers(
                    df,
                    web_analysis=self.var_web.get(),
                    max_keywords=max_kw,
                    max_long_tail=max_lt,
                    ai_enrich=self.var_ai.get(),
                    social_analysis=self.var_social.get(),
                    discover_online=self.var_discover.get(),
                    deep_analysis=self.var_deep.get(),
                    live_providers=self.var_live.get(),
                    title_search=self.var_title_search.get(),
                    most_effective=self.var_title_search.get(),
                    use_yt_playbooks=self.var_yt_play.get(),
                    progress_callback=_cb,
                    phase_callback=_ph,
                )
            except (ValueError, TypeError, RuntimeError) as e:
                _msg = f"Analiz sırasında hata: {e}"
                self.after(0, lambda m=_msg: messagebox.showerror("Hata", m))
                self.after(0, lambda: (self._progress_hide(), self._set_busy(False)))
                return

            self.after(0, lambda: self._analysis_finish(path, df, reports_local, max_kw, max_lt))

        threading.Thread(target=_run, daemon=True).start()
        return

    def on_youtube_summarize(self) -> None:
        """Girilen anahtar kelimeler ve/veya video ID/URL'lerine göre YouTube özeti oluştur."""
        try:
            from youtube_summarizer import summarize_by_keywords, summarize_by_ids  # type: ignore
        except ImportError:
            messagebox.showerror("Hata", "YouTube özetleyici modülü yüklenemedi.")
            return

        kw_raw = (self.ent_yt_keywords.get().strip() if hasattr(self, 'ent_yt_keywords') else "")
        keywords = [k.strip() for k in kw_raw.split(',') if k.strip()]
        ids_raw = (self.txt_yt_ids.get('1.0', 'end').strip() if hasattr(self, 'txt_yt_ids') else "")
        id_lines = [line.strip() for line in ids_raw.splitlines() if line.strip()]
        if not keywords and not id_lines:
            messagebox.showinfo("Bilgi", "Lütfen anahtar kelime veya video link/ID girin.")
            return

        self._set_busy(True, "YouTube özet oluşturuluyor...")
        self._pending_task_name = "YouTube Özeti"
        self._progress_show()
        self._progress_reset()
        # İptal işareti oluştur ve UI'yi güncelle
        import threading
        self._yt_cancel_evt = getattr(self, '_yt_cancel_evt', None)
        if self._yt_cancel_evt is None:
            self._yt_cancel_evt = threading.Event()
        else:
            try:
                self._yt_cancel_evt.clear()
            except Exception:
                pass
        try:
            self.btn_yt.configure(state='disabled')
            self.btn_yt_cancel.configure(state='normal')
        except Exception:
            pass

        def _run():
            try:
                result = None
                start_ts = time.time()

                # İlerleme/ETA güncelleme callback'i
                def _cb(done: int, total: int, message: str | None = None) -> None:
                    # ETA hesapla: elapsed * (total-done) / max(done,1)
                    try:
                        elapsed = max(0.001, time.time() - start_ts)
                        remaining = max(0.0, (elapsed * (max(total, 1) - max(done, 0))) / max(done, 1)) if done > 0 else 0.0
                        mm = int(remaining // 60)
                        ss = int(remaining % 60)
                        eta_txt = f"ETA {mm:02d}:{ss:02d}"
                        hint = (message or "YouTube analizi sürüyor…") + f"  •  {eta_txt}"
                        self.after(0, lambda d=done, t=total, h=hint: (self._progress_update(d, t), self._progress_set_hint(h)))
                    except Exception:
                        # Yalnızca progress bar güncelle
                        try:
                            self.after(0, lambda d=done, t=total: self._progress_update(d, t))
                        except Exception:
                            pass
                # 1) Simüle edilmiş arama modu (Selenium) — gerçek kullanıcı yazışı ve sonuçların scraping'i
                simulate_mode = bool(getattr(self, 'var_yt_simulate_search', tk.BooleanVar(value=False)).get()) if keywords else False
                if simulate_mode:
                    try:
                        from youtube_summarizer import summarize_video_object, _fetch_transcript, _yt_video_details  # type: ignore
                    except Exception:
                        summarize_video_object = None  # type: ignore
                        _fetch_transcript = None  # type: ignore
                        _yt_video_details = None  # type: ignore
                    try:
                        from selenium.webdriver.common.by import By  # type: ignore
                        from selenium.webdriver.common.keys import Keys  # type: ignore
                    except Exception:
                        self.after(0, lambda: messagebox.showerror("Hata", "Selenium kurulmamış: pip install selenium webdriver-manager"))
                        simulate_mode = False
                    if simulate_mode:
                        self.after(0, lambda: self._progress_set_hint("Simüle arama başlıyor…"))
                        sim_result = {'built_at': int(time.time()), 'mode': 'simulated', 'keywords': [], 'topics': {}, 'highlights': {}}
                        # Kullanıcı limiti (video sayısı/kelime)
                        per_kw = 35
                        try:
                            raw = self.ent_yt_max.get().strip() if hasattr(self, 'ent_yt_max') else '35'
                            if raw:
                                v = int(raw)
                                if v <= 0:
                                    v = 35
                                per_kw = min(v, 500)
                        except Exception:
                            per_kw = 35
                        # Selenium başlat (modüler init)
                        driver = None
                        try:
                            show_browser = bool(getattr(self, 'var_yt_show_browser', tk.BooleanVar(value=False)).get())
                        except Exception:
                            show_browser = False
                        try:
                            driver = init_chrome(show_browser=show_browser, mute_audio=True) if init_chrome else None
                        except Exception as e:
                            driver = None
                            _emsg = f"Simülasyon: Chrome açılamadı: {e}"
                            self.after(0, lambda m=_emsg: self._log(m))
                        if driver is None:
                            simulate_mode = False
                        # Yardımcı: ID çıkar
                        def _extract_ids(page_html: str) -> list[str]:
                            import re as _re
                            ids = []
                            for m in _re.finditer(r"/watch\?v=([A-Za-z0-9_-]{11})", page_html or ''):
                                vid = m.group(1)
                                if vid not in ids:
                                    ids.append(vid)
                            return ids
                        if simulate_mode and driver:
                            # Log simülasyon başlatma bilgisi
                            try:
                                speed_label0 = 'Orta'
                                if hasattr(self, 'cmb_yt_type_speed'):
                                    speed_label0 = self.cmb_yt_type_speed.get()
                                self.after(0, lambda: self._log(f"Simülasyon modu: başlatıldı (tarayıcı={'görünür' if self.var_yt_show_browser.get() else 'headless'}, hız={speed_label0})"))
                            except Exception:
                                pass
                            for kw in keywords:
                                if self._yt_cancel_evt.is_set():
                                    break
                                self.after(0, lambda k=kw: self._progress_set_hint(f"Arama: {k}"))
                                try:
                                    driver.get("https://www.youtube.com")
                                    time.sleep(1.2)
                                    box = None
                                    try:
                                        box = driver.find_element(By.NAME, "search_query")
                                    except Exception:
                                        pass
                                    if box:
                                        # Seçilen yazma hızına göre gecikme
                                        try:
                                            speed_label = self.cmb_yt_type_speed.get()
                                        except Exception:
                                            speed_label = 'Orta'
                                        delay_map = {'Hızlı':0.01,'Orta':0.03,'Yavaş':0.08}
                                        key_delay = delay_map.get(speed_label, 0.03)
                                        for ch in kw:
                                            box.send_keys(ch)
                                            time.sleep(key_delay)
                                        # Anahtar kelime hız bilgisi log
                                        self.after(0, lambda k=kw, d=key_delay: self._log(f"{k} yazıldı (gecikme={d:.2f}s/h)"))
                                        box.send_keys(Keys.ENTER)
                                    else:
                                        # Fallback: doğrudan URL parametresi ile arama
                                        driver.get(f"https://www.youtube.com/results?search_query={kw.replace(' ', '+')}")
                                    time.sleep(2.2)
                                    html = driver.page_source
                                    ids = _extract_ids(html)[:per_kw]
                                    self.after(0, lambda k=kw, n=len(ids): self._progress_set_hint(f"{k}: {n} aday video bulundu"))
                                    # Ayrıntılar: API varsa detay çek, yoksa minimal
                                    videos = []
                                    if ids and _yt_video_details:
                                        try:
                                            videos = _yt_video_details(ids, api_key=os.getenv('YOUTUBE_API_KEY'))
                                        except Exception:
                                            videos = []
                                    if not videos:
                                        # Minimal sözlükler
                                        videos = [{'videoId': vid, 'title': None, 'description': None, 'channelTitle': None, 'viewCount': 0, 'url': f"https://www.youtube.com/watch?v={vid}"} for vid in ids]
                                    # Transkript + özet
                                    summaries = []
                                    v_idx = 0
                                    for v in videos:
                                        if self._yt_cancel_evt.is_set():
                                            break
                                        v_idx += 1
                                        self.after(0, lambda vx=v_idx, vn=len(videos), k=kw: self._progress_set_hint(f"{k}: video {vx}/{vn}"))
                                        t = None
                                        if _fetch_transcript:
                                            try:
                                                t = _fetch_transcript(str(v.get('videoId')))
                                            except Exception:
                                                t = None
                                        if summarize_video_object:
                                            try:
                                                summaries.append(summarize_video_object(v, transcript=t))
                                            except Exception:
                                                summaries.append(v)
                                        else:
                                            summaries.append(v)
                                    sim_result['topics'][kw] = summaries
                                    sim_result['keywords'].append(kw)
                                except Exception as e:
                                    _emsg = f"Simülasyon hatası: {e}"
                                    self.after(0, lambda m=_emsg: self._log(m))
                                    continue
                            try:
                                driver.quit()
                            except Exception:
                                pass
                        # Basit highlights (anahtar kelime bazında) — sadece viewCount sıralı global top
                            try:
                                all_vids = []
                                for _k, items in (sim_result.get('topics') or {}).items():
                                    for it in (items or []):
                                        all_vids.append(it)
                                all_sorted = sorted(all_vids, key=lambda x: int((x or {}).get('viewCount', 0) or 0), reverse=True)
                                sim_result['topics']['GLOBAL_TOP'] = all_sorted[:per_kw]
                                self.after(0, lambda: self._log(f"Simülasyon tamamlandı. Toplam aday video={len(all_vids)}, GLOBAL_TOP={len(sim_result['topics']['GLOBAL_TOP'])}"))
                            except Exception:
                                pass
                        result = sim_result
                    # Eğer simülasyon başarısız olduysa normale dön
                if keywords and not simulate_mode:
                    # Kullanıcı limiti: sayı geçerliyse uygula; aksi halde varsayılan 35
                    per_kw = 35
                    try:
                        raw = self.ent_yt_max.get().strip() if hasattr(self, 'ent_yt_max') else "35"
                        if raw:
                            v = int(raw)
                            # Negatif veya 0 ise varsayılanı kullan, çok yüksekleri sınırla
                            if v <= 0:
                                v = 35
                            per_kw = min(v, 500)
                    except Exception:
                        per_kw = 35
                    # İsteğe bağlı: arama sayfasını aç
                    try:
                        if self.var_yt_open_search.get():
                            import webbrowser as _wb
                            for kw in keywords:
                                q = str(kw).strip().replace(' ', '+')
                                _wb.open_new_tab(f"https://www.youtube.com/results?search_query={q}")
                    except Exception:
                        pass
                    result = summarize_by_keywords(
                        keywords,
                        per_keyword=per_kw,
                        progress_callback=_cb,
                        should_cancel=(lambda: bool(self._yt_cancel_evt.is_set()))
                    )
                    # İstenirse tüm anahtar kelimelerden global top listesi ekle
                    try:
                        if hasattr(self, 'var_yt_global_top') and bool(self.var_yt_global_top.get()) and result:
                            all_items = []
                            for _kw, items in (result.get('topics') or {}).items():
                                for it in (items or []):
                                    all_items.append(it)
                            # Görüntülenme sayısına göre sırala
                            all_items_sorted = sorted(all_items, key=lambda x: int((x or {}).get('viewCount', 0) or 0), reverse=True)
                            global_limit = per_kw  # aynı limit kadar global üst
                            result.get('topics', {})['GLOBAL_TOP'] = all_items_sorted[:global_limit]
                    except Exception:
                        pass
                if id_lines:
                    ids_res = summarize_by_ids(
                        id_lines,
                        progress_callback=_cb,
                        should_cancel=(lambda: bool(self._yt_cancel_evt.is_set()))
                    )
                    if result is None:
                        result = ids_res
                    else:
                        # Birleştir: topicsleri genişlet
                        try:
                            topics = result.get('topics', {})
                            for k, v in (ids_res.get('topics') or {}).items():
                                topics[k] = v
                            result['topics'] = topics
                        except Exception:
                            pass
                if result is None:
                    raise RuntimeError("YouTube API anahtarı gerekli veya ağ erişimi yok.")

                # İsteğe bağlı: Selenium ile videoları otomatik oynat (sessiz)
                try:
                    do_autoplay = bool(self.var_yt_autoplay.get()) if hasattr(self, 'var_yt_autoplay') else False
                except Exception:
                    do_autoplay = False
                if do_autoplay and not self._yt_cancel_evt.is_set():
                    def _collect_urls(res: dict) -> list[str]:
                        urls: list[str] = []
                        try:
                            topics = res.get('topics') or {}
                            for _topic, items in topics.items():
                                for it in (items or []):
                                    u = it.get('url') or ''
                                    if u and isinstance(u, str):
                                        urls.append(u)
                        except Exception:
                            pass
                        # benzersiz sırayı koru
                        seen = set()
                        uniq = []
                        for u in urls:
                            if u not in seen:
                                seen.add(u)
                                uniq.append(u)
                        return uniq

                    urls = _collect_urls(result)
                    if urls:

                        try:
                            show = bool(self.var_yt_show_browser.get()) if hasattr(self, 'var_yt_show_browser') else False
                        except Exception:
                            show = False
                        # Kullanıcı oynatma hızı ve süre tercihi
                        try:
                            sp = float(self.var_yt_speed.get()) if hasattr(self, 'var_yt_speed') else 16.0
                        except Exception:
                            sp = 16.0
                        try:
                            sec = int(self.ent_yt_secs_per.get()) if hasattr(self, 'ent_yt_secs_per') else 6
                        except Exception:
                            sec = 6
                        # Per-video üst sınır ve toplam süre sınırı
                        try:
                            # Üst sınır yok işaretliyse None
                            if hasattr(self, 'var_yt_no_per_cap') and bool(self.var_yt_no_per_cap.get()):
                                sec_cap_v = None
                            else:
                                sec_cap = self.ent_yt_secs_cap.get().strip() if hasattr(self, 'ent_yt_secs_cap') else ''
                                sec_cap_v = int(sec_cap) if sec_cap else None
                        except Exception:
                            sec_cap_v = None
                        try:
                            cap_min = self.ent_yt_total_cap_min.get().strip() if hasattr(self, 'ent_yt_total_cap_min') else ''
                            total_cap_s = (int(cap_min) * 60) if cap_min else None
                        except Exception:
                            total_cap_s = None
                        try:
                            m = bool(self.var_yt_mute.get()) if hasattr(self, 'var_yt_mute') else True
                        except Exception:
                            m = True
                        # Çok uzun sürmemesi için üst sınır uygula (ilk 50 video)
                        if autoplay_videos:
                            autoplay_videos(
                                urls[:50],
                                show_browser=show,
                                secs_per=max(2, sec),
                                speed=sp,
                                mute=m,
                                max_secs_per=sec_cap_v,
                                total_cap_secs=total_cap_s,
                                cancel_event=self._yt_cancel_evt,
                                progress_set=lambda hint: self.after(0, lambda h=hint: self._progress_set_hint(h)),
                                log_fn=lambda msg: self.after(0, lambda m=msg: self._log(m)),
                            )
                        else:
                            self.after(0, lambda: self._log("Autoplay modülü yok: youtube_browser.py bulunamadı veya import hatalı."))
                        # Autoplay bittiyse ipucunu temizle
                        try:
                            self.after(0, lambda: self._progress_set_hint(""))
                        except Exception:
                            pass

                # Çıktıyı kaydet
                save_on_cancel = False
                try:
                    save_on_cancel = bool(self.var_yt_save_on_cancel.get()) if hasattr(self, 'var_yt_save_on_cancel') else False
                except Exception:
                    save_on_cancel = False
                # İptal edilirse ve kaydetme kapalıysa erken çık
                if self._yt_cancel_evt.is_set() and not save_on_cancel:
                    raise RuntimeError("Kullanıcı tarafından iptal edildi")
                # İlerleme ve ETA için toplam adım sayısını hesapla (JSON + Excel sayfaları + DOCX öğeleri)
                prog_done = 0
                topics = result.get('topics') or {}
                excel_units = 1 + len(topics)  # Highlights + her konu için bir sayfa
                docx_units = 0
                try:
                    docx_units = sum(len(items or []) for items in topics.values())
                except Exception:
                    docx_units = 0
                json_units = 1
                prog_total = max(1, json_units + excel_units + max(1, docx_units))

                def _bump(step: int = 1) -> None:
                    nonlocal prog_done, prog_total
                    prog_done = min(prog_total, prog_done + step)
                    try:
                        self.after(0, lambda d=prog_done, t=prog_total: self._progress_update(d, t))
                    except tk.TclError:
                        pass

                # İlk durum
                self.after(0, lambda d=0, t=prog_total: self._progress_update(d, t))
                def _onedrive_root() -> str | None:
                    try:
                        for env_key in ("OneDrive", "OneDriveConsumer", "OneDriveCommercial"):
                            p = os.environ.get(env_key)
                            if p and os.path.isdir(p):
                                return p
                    except Exception:
                        pass
                    return None

                try:
                    onedrive_sub = (self.settings or {}).get("onedrive_subfolder")
                except Exception:
                    onedrive_sub = None
                od_root = _onedrive_root()
                use_onedrive = bool(od_root)
                if use_onedrive:
                    sub = onedrive_sub if isinstance(onedrive_sub, str) and onedrive_sub.strip() else os.path.join("ExcelReader", "Raporlar")
                    base_dir = os.path.join(od_root or "", sub)
                else:
                    base_dir = os.path.abspath(os.getcwd())
                try:
                    os.makedirs(base_dir, exist_ok=True)
                except OSError:
                    pass

                stamp = datetime.now().strftime("%Y%m%d_%H%M")
                # Adlandırma şablonu ayarı
                try:
                    name_tmpl = (self.settings or {}).get("output_name_template_youtube") or "youtube_summary_{timestamp}"
                except Exception:
                    name_tmpl = "youtube_summary_{timestamp}"
                base_name = str(name_tmpl).replace("{timestamp}", stamp)
                for ch in "\\/:*?\"<>|":
                    base_name = base_name.replace(ch, "_")
                xlsx = os.path.join(base_dir, f"{base_name}.xlsx")
                json_path = os.path.join(base_dir, f"{base_name}.json")
                docx_path = os.path.join(base_dir, f"{base_name}.docx")

                # JSON kaydet
                try:
                    import json
                    with open(json_path, 'w', encoding='utf-8') as f:
                        json.dump(result, f, ensure_ascii=False, indent=2)
                    _bump(1)
                except Exception:
                    pass

                # Excel kaydet
                try:
                    with pd.ExcelWriter(xlsx, engine='openpyxl') as writer:
                        # Highlights
                        hi = result.get('highlights') or {}
                        df_hi = pd.DataFrame({
                            'TopKeywords': (hi.get('top_keywords') or [])
                        })
                        df_hi.to_excel(writer, sheet_name='Highlights', index=False)
                        _bump(1)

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
                            # Sayfa isimleri Excel kısıtlarına uygun olsun
                            name = str(topic)[:28]
                            if not name:
                                name = 'Topic'
                            # Doğrudan yaz; gerekirse pandas sheet'i oluşturur
                            df.to_excel(writer, sheet_name=f"YT_{name}", index=False)
                            _bump(1)
                    save_ok = True
                except Exception as e:
                    try:
                        _emsg = f"Excel kaydet hatası: {e}"
                        self.after(0, lambda m=_emsg: self._log(m))
                    except Exception:
                        pass
                    save_ok = False

                # Word (DOCX) kaydet – kapak + görseller dahil
                docx_ok = False
                try:
                    try:
                        from docx import Document  # type: ignore
                        from docx.shared import Inches, Pt, RGBColor  # type: ignore
                        from docx.enum.text import WD_ALIGN_PARAGRAPH  # type: ignore
                    except Exception:
                        raise RuntimeError("python-docx kütüphanesi gerekli (requirements.txt: python-docx)")

                    import re
                    import requests as _req  # type: ignore
                    from io import BytesIO as _BytesIO
                    
                    def _hex_to_rgb(color_hex: str) -> tuple[int,int,int]:
                        try:
                            s = (color_hex or "").lstrip('#')
                            if len(s) == 6:
                                return int(s[0:2],16), int(s[2:4],16), int(s[4:6],16)
                        except Exception:
                            pass
                        return (14,165,233)  # #0ea5e9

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

                    def _thumb_urls(vid: str) -> list[str]:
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

                    def _fetch_first_ok(urls: list[str]) -> bytes | None:
                        RequestException = getattr(_req, "RequestException", Exception)
                        # Ayarlardan okunabilir parametreler
                        try:
                            timeout_s = float((self.settings or {}).get("docx_thumb_timeout", 8) or 8)
                        except Exception:
                            timeout_s = 8.0
                        if not (2.0 <= timeout_s <= 20.0):
                            timeout_s = max(2.0, min(20.0, timeout_s))
                        try:
                            min_bytes = int((self.settings or {}).get("docx_thumb_min_bytes", 5000) or 5000)
                        except Exception:
                            min_bytes = 5000
                        if min_bytes < 1024:
                            min_bytes = 1024
                        ua = None
                        try:
                            ua = (self.settings or {}).get("docx_thumb_user_agent")
                        except Exception:
                            ua = None
                        if not isinstance(ua, str) or not ua.strip():
                            ua = (
                                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                                "AppleWebKit/537.36 (KHTML, like Gecko) "
                                "Chrome/118.0 Safari/537.36"
                            )
                        try:
                            retries = int((self.settings or {}).get("docx_thumb_retries", 1) or 1)
                        except Exception:
                            retries = 1
                        retries = max(0, min(3, retries))
                        headers = {"User-Agent": ua}
                        for u in urls:
                            attempt = 0
                            while True:
                                try:
                                    r = _req.get(u, timeout=timeout_s, headers=headers)
                                    if r.ok and r.content and len(r.content) > min_bytes:
                                        return r.content
                                except RequestException:
                                    pass
                                attempt += 1
                                if attempt > retries:
                                    break
                        return None

                    doc = Document()
                    # Kapak sayfası
                    logo_path = None
                    try:
                        lp = (self.settings or {}).get("docx_logo_path")
                        if isinstance(lp, str) and os.path.isfile(lp):
                            logo_path = lp
                        else:
                            # Ayar var ama dosya yoksa kullanıcıyı uyar/logla
                            try:
                                if isinstance(lp, str) and lp.strip():
                                    _warn = f"Uyarı: DOCX logo yolu bulunamadı: {lp}"
                                    self.after(0, lambda m=_warn: self._log(m))
                                    try:
                                        if bool((self.settings or {}).get("warn_invalid_logo_path", False)):
                                            self.after(0, lambda p=lp: messagebox.showwarning("Uyarı", f"DOCX kapak logosu dosyası bulunamadı:\n{p}"))
                                    except Exception:
                                        pass
                            except Exception:
                                pass
                    except Exception:
                        logo_path = None

                    if logo_path:
                        p_logo = doc.add_paragraph()
                        r_logo = p_logo.add_run()
                        try:
                            try:
                                w_in = float((self.settings or {}).get("docx_logo_width_in", 1.4) or 1.4)
                            except Exception:
                                w_in = 1.4
                            if not (0.5 <= w_in <= 3.0):
                                w_in = min(3.0, max(0.5, w_in))
                            r_logo.add_picture(logo_path, width=Inches(w_in))
                            p_logo.alignment = WD_ALIGN_PARAGRAPH.RIGHT
                        except (OSError, ValueError):
                            pass

                    p_title = doc.add_paragraph()
                    run_title = p_title.add_run("YouTube Özet Raporu")
                    run_title.bold = True
                    run_title.font.size = Pt(28)
                    run_title.font.name = "Calibri"
                    try:
                        accent = getattr(self, 'palette_corp', {}).get('accent', '#0ea5e9')
                        r,g,b = _hex_to_rgb(str(accent))
                        run_title.font.color.rgb = RGBColor(r,g,b)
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
                                        doc.add_picture(_BytesIO(img_bytes), width=Inches(5.5))
                                    except (OSError, ValueError):
                                        pass

                            if summary:
                                par = doc.add_paragraph()
                                par.add_run("Özet: ").bold = True
                                par.add_run(summary)

                            if kps:
                                doc.add_paragraph("Öne çıkan noktalar:")
                                alt_imgs: list[bytes] = []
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
                                        except (OSError, ValueError):
                                            pass

                            # Her öğe işlendikten sonra bir adım ilerlet
                            _bump(1)

                    try:
                        doc.save(docx_path)
                        docx_ok = True
                    except (PermissionError, OSError, ValueError) as e:
                        try:
                            _emsg = f"DOCX kaydet hatası: {e}"
                            self.after(0, lambda m=_emsg: self._log(m))
                        except Exception:
                            pass
                        docx_ok = False
                except Exception:
                    docx_ok = False

                # Her ihtimale karşı ilerlemeyi tamamla
                _bump(max(0, prog_total - prog_done))

                def _done():
                    self._progress_hide()
                    self._set_busy(False)
                    # UI durumunu eski haline getir
                    try:
                        self.btn_yt.configure(state='normal')
                        self.btn_yt_cancel.configure(state='disabled')
                    except Exception:
                        pass
                    if save_ok:
                        if self._yt_cancel_evt.is_set():
                            prefix = "(İptal edildi) Kısmi özet kaydedildi:\n- "
                        else:
                            prefix = "YouTube özeti kaydedildi:\n- "
                        msg = prefix + xlsx + "\n- " + json_path
                        if docx_ok:
                            msg += "\n- " + docx_path
                        else:
                            msg += "\n(Word çıktısı oluşturulamadı; python-docx eksik olabilir.)"
                        self._log(msg)
                        self.var_status.set("YouTube özeti hazır")
                        # OneDrive varsa ve açıksa webde açmayı dene
                        try:
                            open_web_enabled = bool((self.settings or {}).get("open_onedrive_web", True))
                        except Exception:
                            open_web_enabled = True
                        opened = False
                        # Webde açma koşulu: iptal durumunda kullanıcı ayarına bak
                        allow_open_web = True
                        try:
                            if self._yt_cancel_evt.is_set():
                                allow_open_web = bool(self.var_yt_open_web_on_cancel.get()) if hasattr(self, 'var_yt_open_web_on_cancel') else True
                        except Exception:
                            allow_open_web = True
                        if use_onedrive and open_web_enabled and allow_open_web:
                            try:
                                prefer = (self.settings or {}).get("open_web_prefer", "docx")
                            except Exception:
                                prefer = "docx"
                            target_path = None
                            if str(prefer).lower() == "docx" and docx_ok:
                                target_path = docx_path
                            else:
                                target_path = xlsx
                            # Token varsa Graph ile, yoksa tokensiz dene
                            try:
                                token = (self.settings or {}).get("ms_graph_access_token")
                            except Exception:
                                token = None
                            if token:
                                try:
                                    self._try_open_onedrive_web(target_path, od_root or "", token)
                                    opened = True
                                except Exception:
                                    opened = False
                            if not opened:
                                try:
                                    self._try_open_onedrive_web_no_token(target_path)
                                    opened = True
                                except Exception:
                                    pass
                        # Yerelde açma mantığı: OneDrive yoksa XLSX'i aç; OneDrive var ama web açma kapalıysa tercih edilen dosyayı aç
                        try:
                            if os.name == "nt":
                                if not use_onedrive:
                                    os.startfile(xlsx)  # type: ignore[attr-defined]
                                elif not open_web_enabled:
                                    # Web açma istenmiyorsa yerelde tercih edilen dosyayı aç
                                    prefer = (self.settings or {}).get("open_web_prefer", "docx")
                                    local_target = docx_path if (str(prefer).lower() == "docx" and docx_ok) else xlsx
                                    os.startfile(local_target)  # type: ignore[attr-defined]
                                elif use_onedrive and open_web_enabled and not opened:
                                    # Web denemesi başarısızsa yerelde XLSX'i aç
                                    os.startfile(xlsx)  # type: ignore[attr-defined]
                        except OSError:
                            pass
                    else:
                        messagebox.showinfo("Bilgi", "Özet oluşturuldu ancak dosya kaydı sırasında bir sorun oluştu.")

                self.after(0, _done)
            except Exception as e:
                _e_text = str(e)
                def _err():
                    self._progress_hide()
                    self._set_busy(False)
                    try:
                        self.btn_yt.configure(state='normal')
                        self.btn_yt_cancel.configure(state='disabled')
                    except Exception:
                        pass
                    if "iptal" in _e_text.lower():
                        messagebox.showinfo("İptal", "YouTube özeti kullanıcı tarafından iptal edildi.")
                    else:
                        messagebox.showerror("Hata", f"YouTube özeti üretilemedi: {_e_text}")
                self.after(0, _err)

        threading.Thread(target=_run, daemon=True).start()

    def on_youtube_cancel(self) -> None:
        """YouTube özetlemeyi iptal et."""
        try:
            if hasattr(self, '_yt_cancel_evt') and self._yt_cancel_evt is not None:
                # İptalde kapatmadan önce sor ayarı açıksa kullanıcıdan onay al
                ask_before = True
                try:
                    ask_before = bool(self.var_yt_confirm_on_cancel.get()) if hasattr(self, 'var_yt_confirm_on_cancel') else True
                except Exception:
                    ask_before = True

                if ask_before:
                    try:
                        will_save = bool(self.var_yt_save_on_cancel.get()) if hasattr(self, 'var_yt_save_on_cancel') else True
                    except Exception:
                        will_save = True
                    try:
                        will_open_web = bool(self.var_yt_open_web_on_cancel.get()) if hasattr(self, 'var_yt_open_web_on_cancel') else True
                    except Exception:
                        will_open_web = True

                    if will_save:
                        if will_open_web:
                            msg = "İptal etmek istediğinize emin misiniz?\n\nKısmi sonuç kaydedilecek ve webde açılacak."
                        else:
                            msg = "İptal etmek istediğinize emin misiniz?\n\nKısmi sonuç kaydedilecek."
                    else:
                        msg = "İptal etmek istediğinize emin misiniz?\n\nKısmi sonuç kaydedilmeyecek."

                    try:
                        ok = messagebox.askyesno("İptal", msg, icon='warning')
                    except Exception:
                        ok = True
                    if not ok:
                        return

                self._yt_cancel_evt.set()
                self._progress_set_hint("İptal ediliyor…")
                # Durdur butonunu devre dışı bırak
                self.btn_yt_cancel.configure(state='disabled')
        except Exception:
            pass

    def _analysis_finish(self, path: str, df: pd.DataFrame, reports: list, max_kw: int, max_lt: int) -> None:
        """Arka plan analiz tamamlandığında çıktıları üret, tabloyu doldur ve progress bar'ı kapat."""
        original_count = len(reports)
        if original_count == 0:
            self._log("Analizde hiç kayıt üretilemedi. Muhtemel neden: 'name' sütunu yok veya tüm satırlarda isim boş.")

        # Öneri diyalogu (ilk tetikte, direct değilse)
        if self.var_auto_filters.get() and not self.var_direct.get():
            try:

                # Otomatik filtre önerileri için istatistikleri hazırla
                sugg = suggest_filters_from_df(df)
                if not isinstance(sugg, dict):
                    sugg = {}
                top_industries: list[tuple[str, int]] = []
                try:
                    ind_aliases = {"industry"}
                    ind_aliases.update({a.strip().lower() for a in COLUMN_ALIASES.get("industry", [])})
                    target_col: Optional[str] = None
                    for c in df.columns:
                        cn = str(c).strip().lower()
                        if cn in ind_aliases:
                            target_col = c
                            break
                    if target_col:
                        col_series = df[target_col].fillna("").astype(str).str.strip()
                        col_series = col_series[col_series.ne("")]
                        if not col_series.empty:
                            vc = col_series.value_counts().head(20)
                            top_industries = [(str(idx), int(cnt)) for idx, cnt in vc.items()]
                except (KeyError, AttributeError, TypeError, ValueError):
                    top_industries = []
                applied = self._open_suggestion_dialog(sugg, top_industries=top_industries)
                if applied:
                    hv = applied.get("has_website")
                    if hv is True:
                        self.cmb_has_website.set("Evet")
                    elif hv is False:
                        self.cmb_has_website.set("Hayır")
                    else:
                        self.cmb_has_website.set("Herhangi")
                    ind_tok = applied.get("industry_contains")
                    if isinstance(ind_tok, str):
                        self._set_entry_value(self.ent_industry_contains, ind_tok)
                    kw_terms = applied.get("include_keywords") or []
                    if isinstance(kw_terms, list) and kw_terms:
                        self._set_entry_value(self.ent_kw_terms, ", ".join(kw_terms))
                        self.cmb_kw_mode.set("Ekle")
                    mkv = applied.get("min_keywords")
                    if isinstance(mkv, int) and mkv > 0:
                        self._set_entry_value(self.ent_min_kw, str(mkv))
            except (ValueError, KeyError, AttributeError) as e:
                self._log(f"Filtre önerileri gösterilemedi: {e}")
            finally:
                self.var_auto_filters.set(False)

        # Apply filters if provided
        # İlerleme ipucu: filtreler uygulanıyor
        try:
            self._progress_set_hint("Filtreler uygulanıyor…")
        except Exception:
            pass
        has_site_map = {"Herhangi": None, "Evet": True, "Hayır": False}
        name_contains = (self._get_entry_value(self.ent_name_contains) or None)
        industry_contains = (self._get_entry_value(self.ent_industry_contains) or None)
        kw_terms = [x.strip() for x in (self._get_entry_value(self.ent_kw_terms) or "").split(',') if x.strip()]
        kw_mode = self.cmb_kw_mode.get()
        if kw_mode == "Ekle":
            inc_kw = kw_terms
            exc_kw = []
        else:
            inc_kw = []
            exc_kw = kw_terms
        try:
            mkv_raw = self._get_entry_value(self.ent_min_kw)
            min_kw_val = int(mkv_raw) if mkv_raw else None
        except ValueError:
            min_kw_val = None

        if not self.var_direct.get():
            reports = filter_reports(
                reports,
                name_contains=name_contains,
                industry_contains=industry_contains,
                pros_contains=(self._get_entry_value(self.ent_pros_contains) or None),
                cons_contains=(self._get_entry_value(self.ent_cons_contains) or None),
                has_website=has_site_map.get(self.cmb_has_website.get(), None),
                include_keywords=inc_kw or None,
                exclude_keywords=exc_kw or None,
                min_keywords=min_kw_val,
            )
        else:
            self._log("Direkt analiz modu: filtreler atlandı.")

        # Output path - OneDrive varsa oraya yaz, yoksa girdi ile aynı klasör
        def _onedrive_root() -> str | None:
            try:
                # Yaygın OneDrive ortam değişkenleri
                for env_key in ("OneDrive", "OneDriveConsumer", "OneDriveCommercial"):
                    p = os.environ.get(env_key)
                    if p and os.path.isdir(p):
                        return p
            except Exception:
                pass
            return None

        # Kullanıcı ayarı ile özelleştirilebilir alt-klasör
        onedrive_sub = None
        try:
            if isinstance(self.settings, dict):
                onedrive_sub = self.settings.get("onedrive_subfolder")
        except Exception:
            onedrive_sub = None

        od_root = _onedrive_root()
        use_onedrive = bool(od_root)
        if use_onedrive:
            # Varsayılan alt klasör
            sub = onedrive_sub if isinstance(onedrive_sub, str) and onedrive_sub.strip() else os.path.join("ExcelReader", "Raporlar")
            base_dir = os.path.join(od_root or "", sub)
        else:
            # OneDrive yoksa girdi dosyası klasörü
            base_dir = os.path.dirname(path) or os.getcwd()

        # Klasörü oluştur
        try:
            os.makedirs(base_dir, exist_ok=True)
        except OSError:
            # Oluşturulamazsa yedek: girdi klasörü
            base_dir = os.path.dirname(path) or os.getcwd()
        stamp = datetime.now().strftime("%Y%m%d_%H%M")
        xlsx = os.path.join(base_dir, f"marketing_report_{stamp}.xlsx")

        if not reports:
            messagebox.showwarning(
                "Bilgi",
                "Filtrelerden sonra hiç kayıt kalmadı. Excel raporunda 'No data' bilgisi yer alacak."
            )

        # Kullanıcı isteği: tüm çıktılar tek bir Excel dosyasında olsun

        filters_summary = {
            "name_contains": name_contains,
            "industry_contains": industry_contains,
            "pros_contains": (self._get_entry_value(self.ent_pros_contains) or None),
            "cons_contains": (self._get_entry_value(self.ent_cons_contains) or None),
            "has_website": self.cmb_has_website.get(),
            "keyword_mode": self.cmb_kw_mode.get(),
            "keyword_terms": kw_terms,
            "min_keywords": min_kw_val,
            "max_keywords": max_kw,
            "max_long_tail": max_lt,
            "web_analysis": self.var_web.get(),
            "deep_analysis": self.var_deep.get(),
            "live_providers": self.var_live.get(),
            "ai_enrich": self.var_ai.get(),
            "social_analysis": self.var_social.get(),
            "discover_online": self.var_discover.get(),
            "input_file": path,
            "no_filters": self.var_direct.get(),
        }
        filters_summary["original_count"] = original_count
        # İlerleme ipucu: rapor yazılıyor (XLSX)
        try:
            self._progress_set_hint("Rapor yazılıyor (XLSX)…")
        except Exception:
            pass
        export_reports_excel(
            reports,
            xlsx,
            filters=filters_summary,
            raw_df=df,
            stage_callback=lambda hint: self._progress_set_hint(str(hint)),
        )

        # ZIP paketleme ve ayrı CSV/MD çıktıları kaldırıldı (tek dosya: XLSX)

        # Store and populate results table
        self.analysis_reports = reports  # type: ignore[attr-defined]
        self._populate_analysis_results(reports)

        if use_onedrive:
            # İlerleme ipucu: OneDrive senkronizasyonu
            try:
                self._progress_set_hint("OneDrive'a kaydediliyor…")
            except Exception:
                pass
            self._log("Analiz tamamlandı. OneDrive'a kaydedildi (senkronize edilecek):\n- " + xlsx)
            # İsteğe bağlı: Doğrudan web tarayıcıda aç (Microsoft Graph ile paylaşım linki oluştur)
            try:
                # Anahtar tutarlılığı: open_onedrive_web
                open_web = bool((self.settings or {}).get("open_onedrive_web", False))
            except Exception:
                open_web = False
            if open_web:
                try:
                    token = (self.settings or {}).get("ms_graph_access_token")
                except Exception:
                    token = None
                if isinstance(token, str) and token.strip():
                    # İlerleme ipucu: web'de açılıyor
                    try:
                        self._progress_set_hint("OneDrive web'de açılıyor…")
                    except Exception:
                        pass
                    self._try_open_onedrive_web(xlsx, od_root, token.strip())
                else:
                    # Token yoksa Windows'un OneDrive 'View online' kabiliyetini deneyelim (tokensiz)
                    tried = False
                    try:
                        if os.name == "nt":
                            tried = self._try_open_onedrive_web_no_token(xlsx)
                    except Exception:
                        tried = False
                    if not tried:
                        self._log("Not: onedrive_open_web açık ancak token yok; yerel klasör gösterilecek.")
            # Tamamlandı ipucunu göster
            try:
                self._progress_set_hint("Tamamlandı")
            except Exception:
                pass
        else:
            self._log("Analiz tamamlandı. Çıktı (tek dosya):\n- " + xlsx)
        self.var_status.set("Analiz tamamlandı")
        try:
            if os.name == "nt":
                # OneDrive isteniyorsa yerel Excel yerine klasörü aç; web yüklemesi kısa süre içinde hazır olur
                try:
                    if use_onedrive:
                        os.startfile(base_dir)  # type: ignore[attr-defined]
                    else:
                        os.startfile(xlsx)  # type: ignore[attr-defined]
                except OSError:
                    os.startfile(base_dir)  # type: ignore[attr-defined]
        except OSError:
            pass
        self._progress_hide()
        self._set_busy(False)

    def _try_open_onedrive_web(self, file_path: str, onedrive_root: str, access_token: str) -> None:
        """OneDrive'daki dosya için paylaşım linki oluşturup tarayıcıda açmayı dener.

        Gereken ayarlar:
          - settings.ms_graph_access_token: Graph API erişim token'ı (Bearer).
          - settings.onedrive_share_scope (opsiyonel): "organization" (varsayılan) veya "anonymous".
        """
        try:
            import requests  # type: ignore
            import webbrowser
        except Exception:
            self._log("Web'de açma: requests veya webbrowser kullanılamıyor.")
            return

        try:
            rel = os.path.relpath(file_path, onedrive_root).replace("\\", "/")
            rel = rel.strip("/")
        except Exception:
            self._log("Web'de açma: Göreli OneDrive yolu hesaplanamadı.")
            return

        try:
            scope = (self.settings or {}).get("onedrive_share_scope", "organization")
            if scope not in ("organization", "anonymous"):
                scope = "organization"
        except Exception:
            scope = "organization"

        url = f"https://graph.microsoft.com/v1.0/me/drive/root:/{rel}:/createLink"
        payload = {"type": "view", "scope": scope}
        headers = {"Authorization": f"Bearer {access_token}", "Content-Type": "application/json"}

        try:
            r = requests.post(url, json=payload, headers=headers, timeout=12)
        except Exception as e:
            self._log(f"Web'de açma: Graph istek hatası: {e}")
            return

        if r.status_code not in (200, 201):
            try:
                err = r.text
            except Exception:
                err = str(r.status_code)
            self._log(f"Web'de açma: Graph yanıtı başarısız ({r.status_code}): {err}")
            return

        try:
            data = r.json()
            web_url = ((data or {}).get("link") or {}).get("webUrl")
        except Exception:
            web_url = None

        if not web_url:
            self._log("Web'de açma: Paylaşım linki alınamadı.")
            return

        try:
            webbrowser.open(web_url)
            self._log("Tarayıcıda açılıyor: " + web_url)
        except Exception as e:
            self._log(f"Tarayıcıda açma başarısız: {e}")

    def _try_open_onedrive_web_no_token(self, file_path: str) -> bool:
        """Windows'ta OneDrive'ın 'View online/Çevrimiçi görüntüle' eylemini tetikleyerek
        dosyayı tarayıcıda açmayı dener. Graph token'ı gerektirmez.

        Başarıyla tetiklenirse True döner, aksi halde False.
        """
        if os.name != "nt":
            return False
        try:
            import subprocess  # yerel import: dış bağımlılık yok
            # PowerShell komutu: Shell.Application ile dosyanın bağlam menüsündeki
            # 'View online/Çevrimiçi görüntüle' verb'ünü çağır.
            safe_path = str(file_path).replace("'", "''")
            ps_script = (
                "$p = '%s'; "
                "$sh = New-Object -ComObject Shell.Application; "
                "$fp = Split-Path -Path $p; $fn = Split-Path -Leaf $p; "
                "$fld = $sh.Namespace($fp); if (-not $fld) { exit 2 }; "
                "$it = $fld.ParseName($fn); if (-not $it) { exit 3 }; "
                "$verbs = @($it.Verbs()); "
                # 'online' ya da Türkçe 'çevrimiçi' içeren ilk verb'i bul
                "$v = $verbs | Where-Object { $_.Name -match 'online' -or $_.Name -match 'çevrimiçi' } | Select-Object -First 1; "
                "if (-not $v) { exit 4 }; $v.DoIt(); Start-Sleep -Milliseconds 200; exit 0"
            ) % safe_path
            res = subprocess.run(
                ["powershell", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-Command", ps_script],
                capture_output=True, text=True, timeout=10
            )
            if res.returncode == 0:
                self._log("Web'de açma (tokensiz) OneDrive üzerinden tetiklendi.")
                return True
            else:
                msg = (res.stderr or res.stdout or "").strip()
                self._log(f"Web'de açma (tokensiz) başarısız (kod {res.returncode}): {msg}")
                return False
        except Exception as e:
            self._log(f"Web'de açma (tokensiz) denemesi hata verdi: {e}")
            return False

    # -- OneDrive paylaşımı ve uygulama paketleme ---------------------------------
    def _get_onedrive_root(self) -> str | None:
        try:
            for env_key in ("OneDrive", "OneDriveConsumer", "OneDriveCommercial"):
                p = os.environ.get(env_key)
                if p and os.path.isdir(p):
                    return p
        except Exception:
            pass
        return None

    def _create_onedrive_share_link(self, file_path: str, onedrive_root: str, access_token: str, scope: str = "anonymous") -> str | None:
        """Verilen OneDrive dosyası için paylaşım linki döndürür (tarayıcı açmadan).

        scope: "organization" veya "anonymous". Herkese açık bağlantı için "anonymous" önerilir.
        """
        try:
            import requests  # type: ignore
        except Exception:
            self._log("Paylaşım: 'requests' modülü bulunamadı.")
            return None
        try:
            rel = os.path.relpath(file_path, onedrive_root).replace("\\", "/").strip("/")
        except Exception:
            self._log("Paylaşım: OneDrive göreli yol hesaplanamadı.")
            return None
        if scope not in ("organization", "anonymous"):
            scope = "organization"
        url = f"https://graph.microsoft.com/v1.0/me/drive/root:/{rel}:/createLink"
        payload = {"type": "view", "scope": scope}
        headers = {"Authorization": f"Bearer {access_token}", "Content-Type": "application/json"}
        try:
            r = requests.post(url, json=payload, headers=headers, timeout=15)
        except Exception as e:
            self._log(f"Paylaşım: Graph istek hatası: {e}")
            return None
        if r.status_code not in (200, 201):
            self._log(f"Paylaşım: Graph hata {r.status_code}: {r.text}")
            return None
        try:
            data = r.json()
            return ((data or {}).get("link") or {}).get("webUrl")
        except Exception:
            return None

    def on_share_application(self) -> None:
        """Uygulamayı ZIP'e paketler, OneDrive'a kaydeder ve herkese açık paylaşım linki üretir."""
        od_root = self._get_onedrive_root()
        if not od_root:
            messagebox.showinfo("Bilgi", "OneDrive klasörü bulunamadı. Lütfen OneDrive'ı kurup oturum açın.")
            return
        # Hedef klasör: ExcelReader/Installers
        target_dir = os.path.join(od_root, "ExcelReader", "Installers")
        try:
            os.makedirs(target_dir, exist_ok=True)
        except OSError:
            messagebox.showerror("Hata", "Hedef klasör oluşturulamadı.")
            return
        from datetime import datetime as _dt
        stamp = _dt.now().strftime("%Y%m%d_%H%M")
        zip_path = os.path.join(target_dir, f"excelreader_app_{stamp}.zip")

        # Paketleme (dosya sayısına göre ilerleme/ETA)
        self._pending_task_name = "Paketleme/Paylaşım"
        self._progress_show()
        self._progress_reset()
        self._progress_set_hint("Paketleniyor…")
        import zipfile
        base_dir = str(self.app_dir)
        excludes_dirs = {"__pycache__", ".git", ".idea", ".vscode", ".venv", ".mypy_cache", ".ruff_cache"}
        excludes_files = {"settings.json"}  # kişisel ayarlar paylaşılmasın
        allow_ext = {".py", ".txt", ".md", ".csv", ".json"}
        # Önce dahil edilecek dosyaları say
        to_pack: list[tuple[str,str]] = []
        try:
            for root, dirs, files in os.walk(base_dir):
                rel_root = os.path.relpath(root, base_dir)
                if rel_root == ".":
                    dirs[:] = [d for d in dirs if d not in excludes_dirs]
                else:
                    dirs[:] = [d for d in dirs if d not in excludes_dirs]
                for fname in files:
                    if fname in excludes_files:
                        continue
                    ext = os.path.splitext(fname)[1].lower()
                    if ext and (ext not in allow_ext):
                        continue
                    fpath = os.path.join(root, fname)
                    arc = os.path.relpath(fpath, base_dir)
                    to_pack.append((fpath, arc))
        except Exception:
            to_pack = []
        try:
            self.prg_header.configure(maximum=max(1, len(to_pack)))
        except Exception:
            pass
        try:
            with zipfile.ZipFile(zip_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
                for i, (fpath, arc) in enumerate(to_pack):
                    zf.write(fpath, arc)
                    try:
                        self._progress_set_hint(f"{i+1}/{len(to_pack)} dosya")
                        self._progress_update(i+1, max(1, len(to_pack)))
                    except Exception:
                        pass
            self._log(f"Paket oluşturuldu: {zip_path}")
        except Exception as e:
            self._progress_hide()
            messagebox.showerror("Hata", f"Paketleme başarısız: {e}")
            return

        # Paylaşım linki
        self._progress_set_hint("Paylaşım linki oluşturuluyor…")
        try:
            token = (self.settings or {}).get("ms_graph_access_token")
        except Exception:
            token = None
        link = None
        if isinstance(token, str) and token.strip():
            link = self._create_onedrive_share_link(zip_path, od_root, token.strip(), scope="anonymous")
        else:
            self._log("Not: ms_graph_access_token yok. OneDrive paylaşım linki otomatik üretilemedi.")

        if link:
            # Linki panoya kopyala ve göster
            try:
                self.clipboard_clear()
                self.clipboard_append(link)
            except tk.TclError:
                pass
            self._log("Paylaşım linki: " + link)
            try:
                messagebox.showinfo("Paylaşım Hazır", "Bağlantı panoya kopyalandı.\n\n" + link)
            except tk.TclError:
                pass
        else:
            # Klasörü açıp kullanıcıya paylaşım menüsünden link oluşturmasını söyle
            self._log("Paylaşım: Klasör açılıyor, OneDrive arayüzünden 'Paylaş' ile link oluşturabilirsiniz.")
            try:
                if os.name == "nt":
                    os.startfile(target_dir)  # type: ignore[attr-defined]
            except OSError:
                pass
            try:
                messagebox.showinfo(
                    "Paylaşım Bilgisi",
                    "Graph token bulunamadı. Klasör açıldı; dosyaya sağ tıklayıp OneDrive > Paylaş ile linki kopyalayabilirsiniz."
                )
            except tk.TclError:
                pass

        self._progress_set_hint("Tamamlandı")
        self._progress_hide()

    # İlerleme çubuğu yardımcıları -------------------------------------------------
    def _progress_show(self):
        try:
            self.prg_header['value'] = 0
            self.prg_header.grid()
            self.lbl_prog.grid()
            self.var_prog_text.set("")
            # Başlığı geri yüklemek için mevcut pencere başlığını sakla
            try:
                self._title_before_progress = self.title()
            except tk.TclError:
                self._title_before_progress = None
            # Alt durum çubuğunu da görünür yap (fallback olarak ETA burada da görünsün)
            if hasattr(self, 'status_label'):
                try:
                    self.status_label.grid()
                    self.var_status.set("")
                except tk.TclError:
                    pass
        except tk.TclError:
            pass

    def _progress_hide(self):
        try:
            # Progress bileşenlerini gizlemek yerine (varsa) görünür bırak
            if hasattr(self, 'prg_header'):
                try:
                    self.prg_header.grid()
                except tk.TclError:
                    pass
            if hasattr(self, 'lbl_prog'):
                try:
                    self.lbl_prog.grid()
                except tk.TclError:
                    pass
            # İpucu metnini sıfırla ancak son mesajı görünür kıl
            self._progress_hint = ""
            # Toplam süre bilgisini hesapla
            total_msg = None
            try:
                if hasattr(self, '_analysis_start_time') and self._analysis_start_time:
                    _elapsed = max(0.0, time.time() - float(self._analysis_start_time))
                    _sec = int(_elapsed)
                    if _sec >= 3600:
                        _hh = _sec // 3600
                        _rem = _sec % 3600
                        _mm = _rem // 60
                        total_human = f"{_hh} sa {_mm} dk"
                    elif _sec >= 60:
                        _mm = _sec // 60
                        _ss = _sec % 60
                        total_human = f"{_mm} dk {_ss} sn"
                    else:
                        total_human = f"{_sec} sn"
                    total_msg = f"Tamamlandı — toplam süre {total_human}"
            except Exception:
                total_msg = None
            # Progress çubuğunu tamamlandı durumuna getir
            mx = 100
            if hasattr(self, 'prg_header'):
                try:
                    mx = int(self.prg_header['maximum']) if self.prg_header['maximum'] else 100  # type: ignore[index]
                except Exception:
                    mx = 100
                try:
                    self.prg_header.configure(maximum=mx)
                    self.prg_header['value'] = mx
                except tk.TclError:
                    pass
            # Üstteki progress metnini ve alttaki durum çubuğunu aynı mesajla güncelle
            try:
                if hasattr(self, 'var_prog_text'):
                    self.var_prog_text.set(total_msg or "Tamamlandı")
            except tk.TclError:
                pass
            if hasattr(self, 'status_label'):
                try:
                    self.var_status.set(total_msg or "Tamamlandı")
                except tk.TclError:
                    pass
            # Başlığı tamamlanma bilgisiyle kalıcı güncelle
            try:
                orig = getattr(self, '_title_before_progress', None)
                final_title = (total_msg or "Tamamlandı")
                if orig:
                    final_title = f"{final_title} — {orig}"
                self.title(final_title)
            except tk.TclError:
                pass
            try:
                self._title_before_progress = None
            except Exception:
                pass
        except tk.TclError:
            pass

    def _progress_reset(self):
        try:
            self._analysis_start_time = None
            self.prg_header.configure(maximum=100)
            self.prg_header['value'] = 0
            self.var_prog_text.set("")
            # İpucu metnini sıfırla
            self._progress_hint = ""
            # Alt durum çubuğu metnini de temizle
            if hasattr(self, 'var_status'):
                try:
                    self.var_status.set("")
                except tk.TclError:
                    pass
            # Başlığı olası ara aşamada da geri yükle
            try:
                if getattr(self, '_title_before_progress', None):
                    self.title(self._title_before_progress)
                self._title_before_progress = None
            except tk.TclError:
                pass
        except tk.TclError:
            pass

    def _progress_update(self, done: int, total: int):
        try:
            # İlk çağrıda toplam'a ayarla
            self.prg_header.configure(maximum=total)
            self.prg_header['value'] = done
            pct = int((done / total) * 100) if total else 0
            # ETA hesapla
            if not hasattr(self, '_analysis_start_time') or not self._analysis_start_time:
                self._analysis_start_time = time.time()
            elapsed = max(0.0, time.time() - float(self._analysis_start_time or time.time()))
            rate = elapsed / done if done else None
            eta_sec = int((total - done) * rate) if rate else 0
            mm = eta_sec // 60
            ss = eta_sec % 60
            # İnsan-okur dostu (saat/dakika/saniye) ikinci format
            if eta_sec >= 3600:
                hh = eta_sec // 3600
                rem = eta_sec % 3600
                hmm = rem // 60
                human_eta = f"{hh} sa {hmm} dk"
            elif eta_sec >= 60:
                human_eta = f"{mm} dk {ss} sn"
            else:
                human_eta = f"{ss} sn"
            base = f"%{pct} • {done}/{total} • {mm:02d}:{ss:02d} kaldı (~{human_eta})"
            hint = getattr(self, '_progress_hint', '') or ''
            if hint:
                base = base + f" • {hint}"
            self.var_prog_text.set(base)
            # Alt durum çubuğuna da yaz
            if hasattr(self, 'var_status'):
                try:
                    self.var_status.set(base)
                except tk.TclError:
                    pass
            # Pencere başlığına kısa ETA bilgisini yansıt
            try:
                orig = getattr(self, '_title_before_progress', None)
                if orig:
                    self.title(f"%{pct} • {mm:02d}:{ss:02d} (~{human_eta}) — {orig}")
            except tk.TclError:
                pass
        except tk.TclError:
            pass

    def _progress_set_hint(self, text: str) -> None:
        """İlerleme metnine ek olarak kısa ipucu (ör. 'Video 3/20') göster."""
        try:
            self._progress_hint = str(text or "")
            # Mevcut değerlerle metni yeniden oluştur
            try:
                done = int(self.prg_header['value'])
                total = int(self.prg_header['maximum']) if self.prg_header['maximum'] else 0  # type: ignore[index]
            except Exception:
                done, total = 0, 0
            self._progress_update(done, total)
            # Aktif işler paneline de ipucunu yansıt
            try:
                self._tasks_update_current(done, total, self._progress_hint)
            except Exception:
                pass
        except Exception:
            pass

    # ---------------- Aktif İşlemler Paneli ----------------
    def _ensure_tasks_panel(self) -> None:
        try:
            if getattr(self, '_tasks_inited', False):
                return
            # Panel ana pencere üzerinde, üst sağ köşede konumlandırılır
            pnl = ttk.Frame(self, style="Tasks.TFrame", padding=(8, 6, 8, 8))
            self._tasks_panel = pnl
            # Başlık
            hdr = ttk.Frame(pnl)
            hdr.pack(fill="x")
            ttk.Label(hdr, text="Aktif İşlemler", style="TasksTitle.TLabel").pack(side="left")
            btn_close = ttk.Button(hdr, text="✖", width=2, command=lambda: self._tasks_hide_panel())
            btn_close.pack(side="right")
            # İçerik
            items = ttk.Frame(pnl)
            items.pack(fill="both", expand=True, pady=(6, 0))
            self._tasks_items = items
            self._tasks = {}
            self._task_seq = 0
            self._tasks_panel_visible = False
            # Basit stiller
            try:
                pal = getattr(self, 'palette_corp', None) if getattr(self, 'corporate_mode', False) else (getattr(self, 'palette_dark', None) if getattr(self, 'dark_mode', False) else getattr(self, 'palette_light', None))
                if not isinstance(pal, dict):
                    pal = {'panel': '#1f2937', 'text': '#ffffff', 'border': '#374151'}
                if not hasattr(self, 'style'):
                    self.style = ttk.Style()
                self.style.configure("Tasks.TFrame", background=pal.get('panel', '#1f2937'))
                self.style.configure("TasksTitle.TLabel", background=pal.get('panel', '#1f2937'), foreground=pal.get('text', '#ffffff'))
            except Exception:
                pass
            # Başlangıçta gizli
            try:
                pnl.place_forget()
            except tk.TclError:
                pass
            self._tasks_inited = True
        except Exception:
            self._tasks_inited = False

    def _tasks_show_panel(self) -> None:
        try:
            self._ensure_tasks_panel()
            if not getattr(self, '_tasks_panel_visible', False):
                # Üst sağ — başlık şeridinin altına yakın konumda
                # place ile konumlandırma; genişlik sabit, yükseklik içeriğe göre
                try:
                    self._tasks_panel.place(relx=1.0, x=-20, y=64, anchor='ne', width=320)
                except tk.TclError:
                    self._tasks_panel.place(relx=1.0, x=-20, y=64, anchor='ne')
                self._tasks_panel_visible = True
        except Exception:
            pass

    def _tasks_hide_panel(self) -> None:
        try:
            if getattr(self, '_tasks_panel_visible', False):
                self._tasks_panel.place_forget()
                self._tasks_panel_visible = False
        except Exception:
            pass

    def _tasks_add(self, name: str | None = None, total: int | None = None) -> int:
        try:
            self._ensure_tasks_panel()
            self._tasks_show_panel()
            self._task_seq = int(getattr(self, '_task_seq', 0) or 0) + 1
            tid = self._task_seq
            row = ttk.Frame(self._tasks_items)
            row.pack(fill="x", expand=True, pady=(4, 4))
            lbl = ttk.Label(row, text=str(name or "İşlem"), anchor="w")
            lbl.pack(fill="x")
            bar = ttk.Progressbar(row, mode="determinate", maximum=int(total or 100))
            bar.pack(fill="x", pady=(2, 0))
            sub = ttk.Label(row, text="%0 • 0/0", anchor="w")
            sub.pack(fill="x")
            self._tasks[tid] = {
                'frame': row,
                'label': lbl,
                'bar': bar,
                'sub': sub,
                'name': str(name or "İşlem"),
                'total': int(total or 0),
                'done': 0,
                'hint': "",
                'start': time.time(),
                'done_flag': False,
            }
            return tid
        except Exception:
            return -1

    def _tasks_update(self, tid: int, done: int, total: int, hint: str | None = None) -> None:
        try:
            t = (getattr(self, '_tasks', {}) or {}).get(tid)
            if not isinstance(t, dict):
                return
            if total and (t.get('total') != int(total)):
                t['total'] = int(total)
                try:
                    t['bar'].configure(maximum=int(total))
                except Exception:
                    pass
            t['done'] = int(done)
            if hint is not None:
                t['hint'] = str(hint)
            try:
                t['bar']['value'] = int(done)
            except Exception:
                pass
            # Metin ve ETA
            tot = max(0, int(t.get('total') or 0))
            dn = max(0, int(done))
            pct = int((dn / tot) * 100) if tot else 0
            elapsed = max(0.0, time.time() - float(t.get('start') or time.time()))
            rate = (elapsed / dn) if dn else None
            eta_sec = int((tot - dn) * rate) if rate else 0
            mm = eta_sec // 60
            ss = eta_sec % 60
            if eta_sec >= 3600:
                hh = eta_sec // 3600
                rem = eta_sec % 3600
                hmm = rem // 60
                human_eta = f"{hh} sa {hmm} dk"
            elif eta_sec >= 60:
                human_eta = f"{mm} dk {ss} sn"
            else:
                human_eta = f"{ss} sn"
            base = f"%{pct} • {dn}/{tot} • {mm:02d}:{ss:02d} (~{human_eta})"
            txt = t.get('name', 'İşlem')
            try:
                t['label'].configure(text=txt)
                t['sub'].configure(text=(base + (f" • {t['hint']}" if t.get('hint') else "")))
            except Exception:
                pass
        except Exception:
            pass

    def _tasks_complete(self, tid: int, final_text: str | None = None) -> None:
        try:
            t = (getattr(self, '_tasks', {}) or {}).get(tid)
            if not isinstance(t, dict):
                return
            try:
                mx = int(t['bar']['maximum']) if t['bar']['maximum'] else 100  # type: ignore[index]
                t['bar'].configure(maximum=mx)
                t['bar']['value'] = mx
            except Exception:
                pass
            try:
                t['sub'].configure(text=str(final_text or "Tamamlandı"))
            except Exception:
                pass
            t['done_flag'] = True
            # Biraz bekleyip otomatik kaldır
            def _remove():
                try:
                    fr = t.get('frame')
                    if fr:
                        fr.destroy()
                except Exception:
                    pass
                try:
                    self._tasks.pop(tid, None)
                except Exception:
                    pass
                # Panelde iş kalmadıysa gizle
                try:
                    if not self._tasks:
                        self._tasks_hide_panel()
                except Exception:
                    pass
            try:
                self.after(4000, _remove)
            except tk.TclError:
                _remove()
        except Exception:
            pass

    # Progress altyapısını Aktif İşlemler paneline köprüle
    def _progress_show(self, name: str | None = None):
        try:
            # Orijinal davranış
            self.prg_header['value'] = 0
            self.prg_header.grid(); self.lbl_prog.grid(); self.var_prog_text.set("")
            try:
                self._title_before_progress = self.title()
            except tk.TclError:
                self._title_before_progress = None
            if hasattr(self, 'status_label'):
                try:
                    self.status_label.grid(); self.var_status.set("")
                except tk.TclError:
                    pass
        except tk.TclError:
            pass
        # Panel task ekle
        try:
            tname = str(name or getattr(self, '_pending_task_name', '') or "İşlem")
            tid = self._tasks_add(tname, 100)
            self._current_task_id = tid
        except Exception:
            self._current_task_id = None

    def _progress_hide(self):
        try:
            # Orijinali: ilerleme bileşenlerini görünür bırakıp metinleri tamamlandı yapıyoruz
            if hasattr(self, 'prg_header'):
                try:
                    self.prg_header.grid()
                except tk.TclError:
                    pass
            if hasattr(self, 'lbl_prog'):
                try:
                    self.lbl_prog.grid()
                except tk.TclError:
                    pass
            self._progress_hint = ""
            total_msg = None
            try:
                if hasattr(self, '_analysis_start_time') and self._analysis_start_time:
                    _elapsed = max(0.0, time.time() - float(self._analysis_start_time))
                    _sec = int(_elapsed)
                    if _sec >= 3600:
                        _hh = _sec // 3600; _rem = _sec % 3600; _mm = _rem // 60
                        total_human = f"{_hh} sa {_mm} dk"
                    elif _sec >= 60:
                        _mm = _sec // 60; _ss = _sec % 60
                        total_human = f"{_mm} dk {_ss} sn"
                    else:
                        total_human = f"{_sec} sn"
                    total_msg = f"Tamamlandı — toplam süre {total_human}"
            except Exception:
                total_msg = None
            try:
                mx = 100
                if hasattr(self, 'prg_header'):
                    try:
                        mx = int(self.prg_header['maximum']) if self.prg_header['maximum'] else 100  # type: ignore[index]
                    except Exception:
                        mx = 100
                    self.prg_header.configure(maximum=mx); self.prg_header['value'] = mx
                if hasattr(self, 'var_prog_text'):
                    self.var_prog_text.set(total_msg or "Tamamlandı")
                if hasattr(self, 'status_label'):
                    self.var_status.set(total_msg or "Tamamlandı")
                try:
                    orig = getattr(self, '_title_before_progress', None)
                    final_title = (total_msg or "Tamamlandı")
                    if orig:
                        final_title = f"{final_title} — {orig}"
                    self.title(final_title)
                except tk.TclError:
                    pass
                self._title_before_progress = None
            except tk.TclError:
                pass
        except tk.TclError:
            pass
        # Paneldeki görevi tamamla
        try:
            tid = getattr(self, '_current_task_id', None)
            if isinstance(tid, int) and tid > 0:
                self._tasks_complete(tid, (total_msg or "Tamamlandı"))
        except Exception:
            pass
        self._current_task_id = None

    def _progress_reset(self):
        try:
            self._analysis_start_time = None
            self.prg_header.configure(maximum=100)
            self.prg_header['value'] = 0
            self.var_prog_text.set("")
            self._progress_hint = ""
            if hasattr(self, 'var_status'):
                try:
                    self.var_status.set("")
                except tk.TclError:
                    pass
            try:
                if getattr(self, '_title_before_progress', None):
                    self.title(self._title_before_progress)
                self._title_before_progress = None
            except tk.TclError:
                pass
        except tk.TclError:
            pass

    def _progress_update(self, done: int, total: int):
        try:
            self.prg_header.configure(maximum=total)
            self.prg_header['value'] = done
            pct = int((done / total) * 100) if total else 0
            if not hasattr(self, '_analysis_start_time') or not self._analysis_start_time:
                self._analysis_start_time = time.time()
            elapsed = max(0.0, time.time() - float(self._analysis_start_time or time.time()))
            rate = elapsed / done if done else None
            eta_sec = int((total - done) * rate) if rate else 0
            mm = eta_sec // 60; ss = eta_sec % 60
            if eta_sec >= 3600:
                hh = eta_sec // 3600; rem = eta_sec % 3600; hmm = rem // 60
                human_eta = f"{hh} sa {hmm} dk"
            elif eta_sec >= 60:
                human_eta = f"{mm} dk {ss} sn"
            else:
                human_eta = f"{ss} sn"
            base = f"%{pct} • {done}/{total} • {mm:02d}:{ss:02d} kaldı (~{human_eta})"
            hint = getattr(self, '_progress_hint', '') or ''
            if hint:
                base = base + f" • {hint}"
            self.var_prog_text.set(base)
            if hasattr(self, 'var_status'):
                try:
                    self.var_status.set(base)
                except tk.TclError:
                    pass
            try:
                orig = getattr(self, '_title_before_progress', None)
                if orig:
                    self.title(f"%{pct} • {mm:02d}:{ss:02d} (~{human_eta}) — {orig}")
            except tk.TclError:
                pass
        except tk.TclError:
            pass
        # Paneldeki görevi güncelle
        try:
            tid = getattr(self, '_current_task_id', None)
            if isinstance(tid, int) and tid > 0:
                self._tasks_update(tid, done, total, getattr(self, '_progress_hint', ''))
        except Exception:
            pass

    def _on_toggle_most_effective(self) -> None:
        """Most Effective açıkken diğer analiz ayarlarını kilitle/ayarla, kapatılınca geri yükle."""
        try:
            enabled = bool(self.var_title_search.get())
        except (tk.TclError, AttributeError, ValueError):
            enabled = False

        def _disable_widgets(disabled: bool) -> None:
            try:
                if disabled:
                    for chk in (self.chk_web, self.chk_ai, self.chk_social, self.chk_discover, self.chk_deep, self.chk_live):
                        chk.state(["disabled"])
                    self.ent_kw.configure(state="disabled")
                    self.ent_lt.configure(state="disabled")
                else:
                    for chk in (self.chk_web, self.chk_ai, self.chk_social, self.chk_discover, self.chk_deep, self.chk_live):
                        chk.state(["!disabled"])
                    self.ent_kw.configure(state="normal")
                    self.ent_lt.configure(state="normal")
            except (tk.TclError, AttributeError, ValueError):
                pass

        if enabled:
            try:
                self._saved_settings = {
                    "web": self.var_web.get(),
                    "ai": self.var_ai.get(),
                    "social": self.var_social.get(),
                    "discover": self.var_discover.get(),
                    "deep": self.var_deep.get(),
                    "live": self.var_live.get(),
                    "kw": self.ent_kw.get(),
                    "lt": self.ent_lt.get(),
                }
            except (tk.TclError, AttributeError, ValueError):
                self._saved_settings = {}

            # Etkili kombinasyon: web + sosyal + canlı açık; diğerleri kapalı
            self.var_web.set(True)
            self.var_social.set(True)
            self.var_live.set(True)
            self.var_ai.set(False)
            self.var_deep.set(False)
            self.var_discover.set(False)

            _disable_widgets(True)
        else:
            saved = getattr(self, "_saved_settings", None)
            if isinstance(saved, dict) and saved:
                try:
                    self.var_web.set(bool(saved.get("web", self.var_web.get())))
                    self.var_ai.set(bool(saved.get("ai", self.var_ai.get())))
                    self.var_social.set(bool(saved.get("social", self.var_social.get())))
                    self.var_discover.set(bool(saved.get("discover", self.var_discover.get())))
                    self.var_deep.set(bool(saved.get("deep", self.var_deep.get())))
                    self.var_live.set(bool(saved.get("live", self.var_live.get())))
                    self.ent_kw.delete(0, tk.END)
                    self.ent_kw.insert(0, str(saved.get("kw", self.ent_kw.get())))
                    self.ent_lt.delete(0, tk.END)
                    self.ent_lt.insert(0, str(saved.get("lt", self.ent_lt.get())))
                except (tk.TclError, AttributeError, ValueError):
                    pass
            _disable_widgets(False)

    def _open_suggestion_dialog(self, sugg: dict, top_industries: Optional[list[tuple[str, int]]] = None) -> Optional[dict]:
        """Önerilen filtreleri kullanıcıya sunar ve seçilenleri döndürür.

        Parametreler:
          sugg: suggest_filters_from_df çıktısı
          top_industries: Veri setinde en sık görülen sektörler ve sayıları (ComboBox için)
        """
        win = tk.Toplevel(self)
        win.title("Önerilen Filtreler")
        win.transient(self)
        win.grab_set()
        frm = ttk.Frame(win, padding=10)
        frm.grid(row=0, column=0, sticky="nsew")
        win.columnconfigure(0, weight=1)
        win.rowconfigure(0, weight=1)

        # Varsayılan değerleri oku
        hv = sugg.get("has_website", None)
        ind = sugg.get("industry_contains") or ""
        kws = sugg.get("include_keywords") or []
        mkv = sugg.get("min_keywords") if isinstance(sugg.get("min_keywords"), int) else ""

        ttk.Label(frm, text="Önerilen Website filtresi:").grid(row=0, column=0, sticky="w")
        website_var = tk.StringVar(value=("Evet" if hv is True else ("Hayır" if hv is False else "Herhangi")))
        for i, opt in enumerate(["Herhangi","Evet","Hayır"]):
            ttk.Radiobutton(frm, text=opt, value=opt, variable=website_var).grid(row=1, column=i, sticky="w")

        ttk.Label(frm, text="Önerilen Sektör ifadesi:").grid(row=2, column=0, sticky="w", pady=(8,0))
        ind_var = tk.StringVar(value=ind)
        ent_ind = ttk.Entry(frm, textvariable=ind_var, width=32)
        ent_ind.grid(row=3, column=0, columnspan=2, sticky="ew")
        # Sık sektörler ComboBox + Arama + Harf atlama (varsa)
        if top_industries:
            # Orijinal liste ve görüntü listesi
            raw_items = [(name, count) for name, count in top_industries if isinstance(name, str)]
            def make_display(items: list[tuple[str,int]]) -> list[str]:
                return [f"{name} ({count})" for name, count in items]
            display_items = make_display(raw_items)

            ttk.Label(frm, text="Sık Sektörler:").grid(row=2, column=2, sticky="w", pady=(8,0))
            cmb_inds = ttk.Combobox(frm, values=display_items, state="readonly", width=28)
            cmb_inds.grid(row=3, column=2, sticky="ew")
            ttk.Label(frm, text="Ara:").grid(row=2, column=3, sticky="w", pady=(8,0))
            search_var = tk.StringVar(value="")
            ent_search = ttk.Entry(frm, textvariable=search_var, width=16)
            ent_search.grid(row=3, column=3, sticky="ew")

            def _apply_filtered_values():
                q = search_var.get().strip().lower()
                if not q:
                    cmb_inds.configure(values=make_display(raw_items))
                    return
                filtered = [(n, c) for n, c in raw_items if q in n.lower()]
                cmb_inds.configure(values=make_display(filtered))

            def _on_search_changed(*_a):
                _apply_filtered_values()
            search_var.trace_add("write", _on_search_changed)

            def _on_ind_select(_e=None):
                val = cmb_inds.get().strip()
                # "Ad (Sayı)" biçiminden adı ayıkla
                if val:
                    if val.endswith(")") and " (" in val:
                        name_only = val[:val.rfind(" (")]
                    else:
                        name_only = val
                    ind_var.set(name_only)
            cmb_inds.bind("<<ComboboxSelected>>", _on_ind_select)

            # Harf atlama: mevcut ilk harflerden butonlar
            initials = sorted({(n[0].upper() if n else '#') for n, _ in raw_items})
            letters_frame = ttk.Frame(frm)
            letters_frame.grid(row=4, column=0, columnspan=4, sticky="w", pady=(4,0))
            max_cols = 16
            for i, ch in enumerate(initials):
                def make_cb(letter=ch):
                    def _go():
                        # listedeki ilk eşleşeni bul
                        names = cmb_inds.cget('values') or []
                        try:
                            names_list = list(names)
                        except (TypeError, tk.TclError):
                            names_list = []
                        for disp in names_list:
                            nm = disp
                            if nm.endswith(")") and " (" in nm:
                                nm = nm[:nm.rfind(" (")]
                            if nm.upper().startswith(letter):
                                cmb_inds.set(disp)
                                _on_ind_select()
                                break
                    return _go
                btn = ttk.Button(letters_frame, text=ch, width=2, command=make_cb())
                btn.grid(row=i // max_cols, column=i % max_cols, padx=(0,2), pady=(0,2))

        ttk.Label(frm, text="Önerilen Anahtar Kelimeler:").grid(row=5 if top_industries else 4, column=0, sticky="w", pady=(8,0))
        lst = tk.Listbox(frm, height=min(6, max(3, len(kws))), selectmode="multiple")
        for k in kws:
            lst.insert(tk.END, k)
        lst.grid(row=6 if top_industries else 5, column=0, columnspan=3, sticky="ew")
        # Listbox renklerini temaya göre ayarla (okunabilirlik)
        try:
            if getattr(self, 'corporate_mode', False):
                pal = self.palette_corp
                lst.configure(bg=pal["zebra1"], fg=pal["text"], selectbackground=pal["selection"])
            elif getattr(self, 'dark_mode', False):
                # Koyu temada ağaç görünüm renkleri ile uyumlu
                lst.configure(bg="#252526", fg="#ececec", selectbackground="#094771", selectforeground="#ffffff")
            else:
                lst.configure(bg="white", fg="black")
        except tk.TclError:
            pass
        for i in range(len(kws)):
            lst.selection_set(i)  # varsayılan olarak tümünü seç

        # Anahtar kelime seçim yardımcıları
        kw_btns = ttk.Frame(frm)
        kw_btns.grid(row=7 if top_industries else 6, column=0, columnspan=3, sticky="w", pady=(4,0))
        def _kw_select_all():
            try:
                for i in range(len(kws)):
                    lst.selection_set(i)
            except tk.TclError:
                pass
        def _kw_clear():
            try:
                lst.selection_clear(0, tk.END)
            except tk.TclError:
                pass
        ttk.Button(kw_btns, text="Tümünü Seç", command=_kw_select_all).grid(row=0, column=0, padx=(0,6))
        ttk.Button(kw_btns, text="Temizle", command=_kw_clear).grid(row=0, column=1)

        ttk.Label(frm, text="Min. kısa keyword (öneri):").grid(row=8 if top_industries else 7, column=0, sticky="w", pady=(8,0))
        mkv_var = tk.StringVar(value=str(mkv) if mkv else "")
        ent_mkv = ttk.Entry(frm, textvariable=mkv_var, width=10)
        ent_mkv.grid(row=9 if top_industries else 8, column=0, sticky="w")

        res: dict = {}
        def on_apply():
            res.clear()
            res["has_website"] = True if website_var.get()=="Evet" else (False if website_var.get()=="Hayır" else None)
            res["industry_contains"] = ind_var.get().strip()
            sel = [lst.get(i) for i in lst.curselection()]
            res["include_keywords"] = sel
            try:
                mv = int(mkv_var.get()) if mkv_var.get().strip() else None
            except ValueError:
                mv = None
            if mv is not None:
                res["min_keywords"] = mv
            win.destroy()

        def on_skip():
            res.clear()
            win.destroy()

        btns = ttk.Frame(frm)
        btns.grid(row=10 if top_industries else 9, column=0, columnspan=3, sticky="e", pady=(10,0))
        ttk.Button(btns, text="Uygula", command=on_apply).grid(row=0, column=0, padx=(0,6))
        ttk.Button(btns, text="Atla", command=on_skip).grid(row=0, column=1)

        self._Tooltip(ent_ind, "Sektörde geçmesi muhtemel bir terim.")
        if top_industries:
            self._Tooltip(cmb_inds, "Listeden hızlıca sektör seçebilirsiniz.")
            self._Tooltip(ent_search, "Sektörleri ada göre filtrele.")
        self._Tooltip(lst, "Seçili kelimeler filtreye eklenecek.")
        self._Tooltip(kw_btns, "Anahtar kelime seçim yardımcısı.")
        self._Tooltip(ent_mkv, "Minimum kısa anahtar kelime sayısı.")

        self.wait_window(win)
        return res if res else None

    # --- Tooltips (açıklayıcı yardım) ---
    class _Tooltip:
        def __init__(self, widget, text: str):
            self.widget = widget
            self.text = text
            self.tip: Optional[tk.Toplevel] = None
            widget.bind("<Enter>", self._show)
            widget.bind("<Leave>", self._hide)

        def _show(self, _e=None):
            if self.tip is not None:
                return
            try:
                x, y, _, _ = self.widget.bbox("insert") or (0, 0, 0, 0)
            except tk.TclError:
                x, y = 0, 0
            x += self.widget.winfo_rootx() + 20
            y += self.widget.winfo_rooty() + 20
            self.tip = tk.Toplevel(self.widget)
            self.tip.wm_overrideredirect(True)
            self.tip.wm_geometry(f"+{x}+{y}")
            lbl = tk.Label(self.tip, text=self.text, justify="left",
                           background="#ffffe0", relief="solid", borderwidth=1,
                           font=("Segoe UI", 9))
            lbl.pack(ipadx=6, ipady=4)

        def _hide(self, _e=None):
            if self.tip is not None:
                try:
                    self.tip.destroy()
                except tk.TclError:
                    pass
                self.tip = None

    # Placeholder helpers
    def _add_placeholder(self, entry: tk.Entry, text: str) -> None:
        try:
            setattr(entry, "_placeholder_text", text)  # type: ignore[attr-defined]
            setattr(entry, "_placeholder_active", True)  # type: ignore[attr-defined]
        except AttributeError:
            pass

        def on_focus_in(_e=None):
            try:
                if getattr(entry, "_placeholder_active", False) and entry.get() == text:
                    entry.delete(0, tk.END)
                    pal = self.palette_corp if getattr(self, 'corporate_mode', False) else (self.palette_dark if getattr(self, 'dark_mode', False) else self.palette_light)
                    entry.configure(foreground=pal.get("text", "black"))
                    setattr(entry, "_placeholder_active", False)  # type: ignore[attr-defined]
            except (tk.TclError, AttributeError):
                pass

        def on_focus_out(_e=None):
            try:
                if not entry.get().strip():
                    entry.delete(0, tk.END)
                    entry.insert(0, text)
                    entry.configure(foreground="#888888")
                    setattr(entry, "_placeholder_active", True)  # type: ignore[attr-defined]
            except (tk.TclError, AttributeError):
                pass

        # init
        entry.delete(0, tk.END)
        entry.insert(0, text)
        entry.configure(foreground="#888888")
        entry.bind("<FocusIn>", on_focus_in)
        entry.bind("<FocusOut>", on_focus_out)

    def _get_entry_value(self, entry: tk.Entry) -> str:
        try:
            if getattr(entry, "_placeholder_active", False):
                return ""
        except AttributeError:
            pass
        return entry.get().strip()

    def _set_entry_value(self, entry: tk.Entry, value: str) -> None:
        try:
            entry.delete(0, tk.END)
            entry.insert(0, value)
            # Geçerli tema metin rengine göre ayarla
            pal = self.palette_corp if getattr(self, 'corporate_mode', False) else (self.palette_dark if getattr(self, 'dark_mode', False) else self.palette_light)
            entry.configure(foreground=pal.get("text", "black"))
            setattr(entry, "_placeholder_active", False)  # type: ignore[attr-defined]
        except (tk.TclError, AttributeError):
            pass

    # --- Öneri comboboxları için yardımcılar ---
    def _append_to_entry(self, entry: ttk.Entry, token: str) -> None:
        """Entry'nin sonuna, zaten yoksa, virgülle ayırarak token ekle."""
        try:
            if not token:
                return
            cur = self._get_entry_value(entry)
            parts = [p.strip() for p in cur.split(',') if p.strip()] if cur else []
            if token not in parts:
                parts.append(token)
            self._set_entry_value(entry, ", ".join(parts))
        except (tk.TclError, AttributeError, TypeError, ValueError):
            pass

    def _append_keyword(self, token: str) -> None:
        try:
            self._append_to_entry(self.ent_kw_terms, token)
            # seçimden sonra combobox'ı temizle (görsel geri bildirim)
            if hasattr(self, 'cmb_kw_options'):
                self.cmb_kw_options.set("")
        except (tk.TclError, AttributeError, TypeError, ValueError):
            pass

    def _refresh_filter_suggestions_from_df(self, df: pd.DataFrame) -> None:
        """Önizleme verisinden önerileri hesaplar ve combobox'lara koyar."""
        # Boş/None durumunda tüm comboboxları sıfırla
        if df is None or df.empty:
            for cmb in (getattr(self, 'cmb_industry_options', None), getattr(self, 'cmb_kw_options', None), getattr(self, 'cmb_pros_options', None), getattr(self, 'cmb_cons_options', None)):
                try:
                    if cmb is not None:
                        cmb.configure(values=[])
                        cmb.set("")
                except (tk.TclError, AttributeError):
                    pass
            return

        # Genel öneriler
        try:
            sugg = suggest_filters_from_df(df) or {}
        except (ValueError, TypeError):
            sugg = {}

        # 1) Sektör için: veri setindeki en sık değerler
        top_industries: list[str] = []
        try:
            ind_aliases = {"industry"}
            ind_aliases.update({a.strip().lower() for a in COLUMN_ALIASES.get("industry", [])})
            target_col: Optional[str] = None
            for c in df.columns:
                cn = str(c).strip().lower()
                if cn in ind_aliases:
                    target_col = c
                    break
            if target_col:
                col_series = df[target_col].fillna("").astype(str).str.strip()
                col_series = col_series[col_series.ne("")]
                if not col_series.empty:
                    vc = col_series.value_counts().head(30)
                    top_industries = [str(idx) for idx, _ in vc.items()]
        except (KeyError, AttributeError, TypeError, ValueError):
            top_industries = []

        try:
            if hasattr(self, 'cmb_industry_options'):
                self.cmb_industry_options.configure(values=top_industries)
                self.cmb_industry_options.set("")
        except (tk.TclError, AttributeError, ValueError):
            pass

        # 2) Anahtar kelimeler önerisi
        try:
            kw_list = []
            inc = sugg.get("include_keywords")
            if isinstance(inc, list):
                kw_list = inc[:50]
            if hasattr(self, 'cmb_kw_options'):
                self.cmb_kw_options.configure(values=kw_list)
                self.cmb_kw_options.set("")
        except (tk.TclError, AttributeError, ValueError):
            pass

        # 3) Pros/Cons’tan basit token önerileri (varsa)
        def top_tokens_for(col_keys: list[str]) -> list[str]:
            try:
                import re as _re
                aliases = set()
                for k in col_keys:
                    aliases.update({a.strip().lower() for a in COLUMN_ALIASES.get(k, [])})
                    aliases.add(k)
                target_cols = [c for c in df.columns if str(c).strip().lower() in aliases]
                if not target_cols:
                    return []
                series = pd.Series(dtype=str)
                for c in target_cols:
                    s = df[c].fillna("").astype(str)
                    series = pd.concat([series, s], ignore_index=True)
                series = series[series.str.strip().ne("")]
                if series.empty:
                    return []
                tokens: list[str] = []
                for txt in series.tolist():
                    for tok in _re.split(r"[\s,;|]+", txt):
                        t = tok.strip()
                        if len(t) >= 3:
                            tokens.append(t)
                if not tokens:
                    return []
                s = pd.Series(tokens)
                vc = s.value_counts().head(30)
                return [str(idx) for idx, _ in vc.items()]
            except (KeyError, AttributeError, ValueError, TypeError):
                return []

        try:
            pros_top = top_tokens_for(["pros"])  # COLUMN_ALIASES kullanır
            cons_top = top_tokens_for(["cons"])  # COLUMN_ALIASES kullanır
            if hasattr(self, 'cmb_pros_options'):
                self.cmb_pros_options.configure(values=pros_top)
                self.cmb_pros_options.set("")
            if hasattr(self, 'cmb_cons_options'):
                self.cmb_cons_options.configure(values=cons_top)
                self.cmb_cons_options.set("")
        except (tk.TclError, AttributeError, ValueError):
            pass

    # Helpers
    def _log(self, msg: str) -> None:
        self.txt_log.insert(tk.END, msg + "\n")
        self.txt_log.see(tk.END)

    def _set_busy(self, busy: bool, status: Optional[str] = None) -> None:
        try:
            self.configure(cursor="wait" if busy else "")
            if status:
                self.var_status.set(status)
            if busy and self.animations_enabled:
                self._start_spinner()
                self._start_pulse()
                self._start_status_cycle()
            else:
                self._stop_spinner()
                self._stop_pulse()
                self._stop_status_cycle()
            self.update_idletasks()
            # Header status reflect
            if hasattr(self, 'lbl_status_header'):
                try:
                    self.lbl_status_header.configure(text=self.var_status.get())
                except (tk.TclError, AttributeError, ValueError):
                    pass
        except (tk.TclError, AttributeError):
            pass

    def _start_spinner(self):
        if self._spinner_job is not None:
            return
        self._spinner_idx = 0
        frames = ['⠋','⠙','⠸','⠴','⠦','⠇']
        def tick():
            if not self.animations_enabled:
                self._stop_spinner()
                return
            base = self.var_status.get().split('  ')[0]
            ch = frames[self._spinner_idx % len(frames)]
            self._spinner_idx += 1
            self.var_status.set(f"{base}  {ch}")
            self._spinner_job = self.after(120, tick)
        tick()

    def _stop_spinner(self):
        if self._spinner_job is not None:
            try:
                self.after_cancel(self._spinner_job)
            except tk.TclError:
                pass
            self._spinner_job = None
            txt = self.var_status.get()
            if '  ' in txt:
                self.var_status.set(txt.split('  ')[0])

    # Ek animasyonlar -------------------------------------------------
    def _start_pulse(self):
        if self.corporate_mode:
            return
        if self._pulse_job is not None or not hasattr(self, 'btn_analyze'):
            return
        def tick():
            if not self.animations_enabled:
                self._stop_pulse()
                return
            pal = self.palette_dark if self.dark_mode else self.palette_light
            seq = pal["accent_pulse"]
            self._pulse_step = (self._pulse_step + 1) % len(seq)
            color = seq[self._pulse_step]
            try:
                self.btn_analyze.configure(style="Pulse.TButton")
                self.style.configure("Pulse.TButton", background=color, foreground=pal["text"], bordercolor=pal["border"])
            except tk.TclError:
                pass
            self._pulse_job = self.after(360, tick)
        # Style nesnesini cache et
        self.style = ttk.Style()
        tick()

    def _stop_pulse(self):
        if self._pulse_job is not None:
            try:
                self.after_cancel(self._pulse_job)
            except tk.TclError:
                pass
            self._pulse_job = None
            # Stili normal butona döndür
            try:
                self.btn_analyze.configure(style="TButton")
            except tk.TclError:
                pass

    def _start_status_cycle(self):
        if self.corporate_mode:
            return
        if self._status_cycle_job is not None:
            return
        colors_light = ["#0078d4", "#0f995e", "#c64800", "#8a2be2"]
        colors_dark = ["#0a84ff", "#13a10e", "#d67f00", "#bb86fc"]
        def tick():
            if not self.animations_enabled:
                self._stop_status_cycle()
                return
            pal = colors_dark if self.dark_mode else colors_light
            self._status_cycle_idx = (self._status_cycle_idx + 1) % len(pal)
            col = pal[self._status_cycle_idx]
            try:
                self.status_label.configure(foreground=col)
            except tk.TclError:
                pass
            self._status_cycle_job = self.after(900, tick)
        tick()

    def _stop_status_cycle(self):
        if self._status_cycle_job is not None:
            try:
                self.after_cancel(self._status_cycle_job)
            except tk.TclError:
                pass
            self._status_cycle_job = None
            # Varsayılan renge dön
            pal = self.palette_corp if self.corporate_mode else (self.palette_dark if self.dark_mode else self.palette_light)
            try:
                self.status_label.configure(foreground=pal["text"])
                if hasattr(self, 'lbl_status_header'):
                    self.lbl_status_header.configure(foreground=pal["text"])
            except tk.TclError:
                pass

    # Analysis rendering
    def _populate_analysis_results(self, reports) -> None:
        for item in self.tree_results.get_children():
            self.tree_results.delete(item)
        inserted = []
        for idx, r in enumerate(reports):
            kw_preview = ", ".join(r.keywords[:3]) + ("..." if len(r.keywords) > 3 else "")
            reachable = "" if r.website_report is None else ("Yes" if r.website_report.reachable else "No")
            iid = str(idx)
            self.tree_results.insert("", tk.END, iid=iid, values=(
                r.name,
                r.industry or "",
                r.website or "",
                kw_preview,
                str(len(r.long_tail)),
                reachable,
            ))
            inserted.append(iid)
        if self.animations_enabled and inserted:
            self._flash_rows(inserted)
        if getattr(self, 'corporate_mode', False):
            self._apply_tree_zebra()

    def _flash_rows(self, iids: list[str]) -> None:
        cycles = 6
        interval = 140
        def set_bg(color: str):
            try:
                for iid in iids:
                    self.tree_results.item(iid, tags=('flash',))
                self.tree_results.tag_configure('flash', background=color)
            except tk.TclError:
                pass
        def run(step=0):
            if step >= cycles or not self.animations_enabled:
                set_bg('')
                return
            color = '#2d4f7a' if (step % 2 == 0 and self.dark_mode) else ('#d9edf7' if step % 2 == 0 else '')
            set_bg(color)
            self.after(interval, lambda: run(step+1))
        run()
        # Ek: seçim yapıldığında hafif highlight animasyonu
        try:
            self.tree_results.bind('<<TreeviewSelect>>', self._animate_selection)
        except tk.TclError:
            pass

    def _animate_selection(self, _evt=None):
        sel = self.tree_results.selection()
        if not sel or not self.animations_enabled:
            return
        iid = sel[0]
        colors = ["#ffd54f", "#ffe082", "#fff3e0", ""]
        def step(i=0):
            if i >= len(colors):
                return
            try:
                self.tree_results.tag_configure('selflash', background=colors[i])
                self.tree_results.item(iid, tags=('selflash',))
            except tk.TclError:
                return
            self.after(160, lambda: step(i+1))
        step()

    def on_result_select(self, _event=None) -> None:
        sel = self.tree_results.selection()
        if not sel:
            return
        idx = int(sel[0])
        reports = getattr(self, 'analysis_reports', [])
        if idx < 0 or idx >= len(reports):
            return
        r = reports[idx]
        self.txt_details.delete("1.0", tk.END)
        def w(line: str=""):
            self.txt_details.insert(tk.END, line + "\n")
        w(f"Müşteri: {r.name}")
        if r.industry:
            w(f"Sektör: {r.industry}")
        if r.website:
            w(f"Website: {r.website}")
        w("\nArtılar:")
        for p in r.pros:
            w(f"  - {p}")
        w("\nEksiler:")
        for c in r.cons:
            w(f"  - {c}")
        w("\nAnahtar Kelimeler:")
        if r.keywords:
            w("  - " + ", ".join(r.keywords))
        w("\nUzun Kuyruk:")
        for lt in r.long_tail:
            w(f"  - {lt}")
        if r.website_report:
            wr = r.website_report
            w("\nWebsite İncelemesi:")
            w(f"  - Ulaşılabilir: {'Evet' if wr.reachable else 'Hayır'}")
            if wr.https is not None:
                w(f"  - HTTPS: {'Evet' if wr.https else 'Hayır'}")
            if wr.title is not None:
                w(f"  - Title: {wr.title} ({'OK' if wr.title_len_ok else 'Uyarı'})")
            if wr.meta_desc is not None:
                w(f"  - Meta Desc: {('OK' if wr.meta_desc_len_ok else 'Uyarı')} - {wr.meta_desc}")
            if wr.h1_present is not None:
                w(f"  - H1: {'Var' if wr.h1_present else 'Yok'}")
            if wr.canonical_present is not None:
                w(f"  - Canonical: {'Var' if wr.canonical_present else 'Yok'}")
            if wr.og_tags_present is not None:
                w(f"  - OpenGraph: {'Var' if wr.og_tags_present else 'Yok'}")
            if wr.analytics_present is not None:
                w(f"  - Analytics: {'Var' if wr.analytics_present else 'Yok'}")
        # Deep details
        if getattr(r, 'deep', None):
            d = r.deep or {}
            w("\nDerin Analiz:")
            if d.get('founded_year_guess'):
                w(f"  - Kuruluş yılı (tahmin): {d.get('founded_year_guess')}")
            topics = d.get('topics') or []
            if topics:
                w("  - Konular: " + ", ".join(topics))
            if 'sentiment_score' in d:
                w(f"  - Duygu skoru: {d.get('sentiment_score')}")
            ss = d.get('social_summary') or {}
            if ss:
                w(f"  - Sosyal özet: platform={ss.get('platform_count',0)}, erişilebilir={ss.get('reachable_count',0)}")
            # Canlı sağlayıcılar
            live = d.get('live') or {}
            if live:
                w("  - Canlı Sağlayıcılar:")
                wb = live.get('wayback') or {}
                if wb:
                    w(f"    * Wayback: {'Var' if wb.get('available') else 'Yok'} {wb.get('timestamp','')}")
                rss = live.get('rss') or {}
                if rss:
                    w(f"    * RSS: {rss.get('feed_url','')} (öğe: {len(rss.get('items',[])) if isinstance(rss.get('items'), list) else rss.get('items','')})")
                yt = live.get('youtube') or {}
                if yt:
                    w(f"    * YouTube arama sonuç: {yt.get('count','')}")
                tw = live.get('twitter') or {}
                if tw:
                    w(f"    * Twitter/X tweet sayısı: {tw.get('count','')}")
                gp = live.get('google_places') or {}
                if gp:
                    w(f"    * Google Places rating={gp.get('rating','-')} ({gp.get('user_ratings_total','0')} yorum)")
        # Social summary
        if r.social:
            w("\nSosyal Medya:")
            for plat, info in r.social.items():
                w(f"  - {plat.capitalize()}: {'Erişilebilir' if info.get('reachable') else 'Erişilemedi'} - {info.get('url','')}")

    # [Kaldırıldı] Eski menü oluşturma fonksiyonu (_build_menu) kaldırıldı; yerine _build_menubar kullanılmaktadır.

    def _open_build_yt_dialog(self) -> None:
        """YouTube bilgi tabanını oluşturma penceresi (log + ilerleme)."""
        win = tk.Toplevel(self)
        win.title("YouTube Bilgi Tabanını Oluştur")
        win.transient(self)
        win.grab_set()
        win.geometry("720x420")

        frm = ttk.Frame(win, padding=10)
        frm.pack(fill="both", expand=True)

        desc = (
            "Bu işlem YouTube API'sini kullanarak seçili konular için yerel bir bilgi deposu (yt_knowledge.json) oluşturur.\n"
            "Gerekli: YOUTUBE_API_KEY. Transcript için youtube-transcript-api opsiyoneldir.\n"
        )
        ttk.Label(frm, text=desc, justify="left").pack(anchor="w")

        # Ayarlar alanı: Konular ve video adedi
        setf = ttk.LabelFrame(frm, text="Ayarlar", padding=8)
        setf.pack(fill="x", pady=(8,8))
        ttk.Label(setf, text="Konular (her satır bir konu):").grid(row=0, column=0, sticky="nw")
        txt_topics = ScrolledText(setf, height=5, width=60)
        txt_topics.grid(row=0, column=1, sticky="ew")
        setf.columnconfigure(1, weight=1)
        default_topics = "\n".join(["dijital pazarlama","otomasyon","satış teknikleri","ikna teknikleri"])
        try:
            txt_topics.insert("1.0", default_topics)
        except tk.TclError:
            pass

        # Video adedi ayarı
        ttk.Label(setf, text="Video adedi (her konu için):").grid(row=1, column=0, sticky="w", pady=(8,0))
        spn_count = ttk.Spinbox(setf, from_=1, to=50, width=6)
        spn_count.grid(row=1, column=1, sticky="w", pady=(8,0))
        spn_count.set("30")

        # Özel video URL/ID alanı
        vidsf = ttk.LabelFrame(frm, text="Özel Videolar (URL veya ID, her satır bir adet)", padding=8)
        vidsf.pack(fill="x", pady=(0,8))
        txt_video_ids = ScrolledText(vidsf, height=4)
        txt_video_ids.pack(fill="x")

        # Log alanı
        txt_log = ScrolledText(frm, height=12)
        txt_log.pack(fill="both", expand=True, pady=(8,8))

        # Başlat/Kapat düğmeleri
        btns = ttk.Frame(frm)
        btns.pack(fill="x")
        btn_start = ttk.Button(btns, text="Başlat")
        btn_close = ttk.Button(btns, text="Kapat", command=win.destroy)
        btn_start.pack(side="right")
        btn_close.pack(side="right", padx=(0,8))

        def log(line: str) -> None:
            try:
                txt_log.insert("end", line + "\n")
                txt_log.see("end")
                txt_log.update_idletasks()
            except tk.TclError:
                pass

        def worker() -> None:
            from youtube_knowledge import (
                build_knowledge,
                build_knowledge_from_ids,
                merge_knowledge,
                save_knowledge,
                summarize_playbooks,
            )
            # Konuları oku
            raw = txt_topics.get("1.0", "end").strip()
            topics = [t.strip() for t in raw.replace("\r","\n").split("\n") if t.strip()]
            try:
                per_topic = int(spn_count.get())
            except ValueError:
                per_topic = 30
            # Özel video girdilerini oku
            raw_ids = txt_video_ids.get("1.0", "end").strip()
            video_inputs = [t.strip() for t in raw_ids.replace("\r","\n").split("\n") if t.strip()]
            key = os.environ.get("YOUTUBE_API_KEY") or self.api_keys.get("YOUTUBE_API_KEY", "")
            if not key:
                self.after(0, lambda: log("UYARI: YOUTUBE_API_KEY bulunamadı. İşlem denenecek fakat sonuçlar boş olabilir."))
            self.after(0, lambda: log("YouTube bilgisini topluyor..."))
            try:
                kb = build_knowledge(topics, per_topic=per_topic) if topics else {'built_at':0,'topics':{},'notes':''}
                if video_inputs:
                    self.after(0, lambda: log(f"Özel video sayısı: {len(video_inputs)} (URL/ID)"))
                    kb_custom = build_knowledge_from_ids(video_inputs)
                    kb = merge_knowledge(kb, kb_custom)
                out_path = str(self.app_dir / "yt_knowledge.json")
                save_knowledge(kb, out_path)
                pb = summarize_playbooks(kb)
                self.after(0, lambda: log(f"Tamamlandı. Kaydedildi: {out_path}"))
                self.after(0, lambda: log("Playbook özetleri:"))
                for k, v in (pb or {}).items():
                    self.after(0, lambda k=k, v=v: log(f"- {k}: {len(v)} öneri"))
            except (ValueError, OSError, RuntimeError) as e:
                _emsg = f"Hata: {e}"
                self.after(0, lambda m=_emsg: log(m))
            finally:
                self.after(0, lambda: btn_start.configure(state="normal"))

        def start() -> None:
            btn_start.configure(state="disabled")
            th = threading.Thread(target=worker, daemon=True)
            th.start()

        btn_start.configure(command=start)

    def _open_user_guide(self) -> None:
        """Uygulamanın tüm özelliklerini anlatan kullanım kılavuzunu gösterir."""
        win = tk.Toplevel(self)
        win.title("Kullanım Kılavuzu")
        win.transient(self)
        win.grab_set()
        try:
            win.geometry("860x640")
        except tk.TclError:
            pass

        frm = ttk.Frame(win, padding=12)
        frm.grid(row=0, column=0, sticky="nsew")
        win.columnconfigure(0, weight=1)
        win.rowconfigure(0, weight=1)

        txt = ScrolledText(frm, wrap="word")
        txt.grid(row=0, column=0, sticky="nsew")
        frm.rowconfigure(0, weight=1)
        frm.columnconfigure(0, weight=1)

        guide = (
            "# Excel Reader & Marketing Analyzer — Kullanım Kılavuzu\n\n"
            "Bu uygulama Excel/CSV dosyalarınızı okuyup önizler, müşteri listeleri üzerinde web ve sosyal varlık analizleri yapar ve raporlar üretir.\n\n"
            "## 1) Başlangıç\n"
            "- Dosya menüsünden 'Excel Yükle...' ile bir Excel/CSV seçin.\n"
            "- Sol panelde 'Sayfalar' listesinde çift tıklayarak önizleme açabilirsiniz.\n"
            "- Üstteki arama kutusundan önizleme ve sonuç tablolarında anlık arama yapabilirsiniz. 'Sütunlar' ile arama kapsamını seçin.\n\n"
            "## 2) CSV Dışa Aktarım\n"
            "- 'Seçili Sayfayı CSV Dışa Aktar' ile sayfayı CSV kaydedin.\n"
            "- 'Excel uyumlu CSV (BOM + \';\')' seçeneği Windows/Excel için daha uyumludur.\n\n"
            "## 3) Müşteri Analizi\n"
            "'Müşteri Listesi Analiz Et (CSV/XLSX)' butonu veya Dosya > 'Müşteri Listesi Analiz Et...' ile bir liste seçin.\n\n"
            "Analiz seçenekleri:\n"
            "- Website analizi yap: Firma sitelerini tarayıp modernlik/erişilebilirlik bilgisi toplar.\n"
            "- AI ile zenginleştir: OPENAI_API_KEY ile metinleri zenginleştirir (opsiyonel).\n"
            "- Sosyal medya analizi yap: IG/X/FB/LinkedIn/YouTube profillerini dener.\n"
            "- İsimden online keşif: Yalnızca isim varsa site/sosyal bağlantıları bulmaya çalışır.\n"
            "- Derin analiz (offline): Daha kapsamlı, daha yavaş yerel analizler.\n"
            "- Canlı veri sağlayıcıları: Wayback/RSS/YouTube/X/Google Places gibi kaynakları dener.\n"
            "- YouTube Playbook'ları: YOUTUBE_API_KEY varsa playbook temelli teklif/öneri üretir.\n"
            "- Most Effective: En etkili kombinasyonu otomatik açar (web+sosyal+canlı), diğerlerini güvenli kapatır.\n"
            "- Kısa anahtar kelime sayısı ve Uzun kuyruk sayısı: Üretilecek anahtar kelime limitleri.\n\n"
            "Notlar:\n"
            "- Girdi dosyasında en azından 'name' (veya eşdeğer başlık) kolonu bulunmalıdır.\n"
            "- Başlık satırı yanlışsa uygulama farklı satırlardan/encodinglerden otomatik düzeltmeyi dener.\n\n"
            "## 4) Filtreler\n"
            "- İsim içerir / Sektör içerir: Metin filtreleri. Sektör için öneri combobox'ı bulunur.\n"
            "- Website: Herhangi / Evet / Hayır seçebilirsiniz.\n"
            "- Artılarda/Eksilerde içerir: Öneri kutularından seçerek hızlı ekleme yapın.\n"
            "- Anahtar kelimeler: 'Ekle' modu dahil eder, 'Ekleme' modu hariç tutar.\n"
            "- Min. kısa keyword: Alt eşik belirler.\n"
            "- Otomatik filtre öner: Veri istatistiklerinden diyalogla öneriler sunulur.\n"
            "- Direkt analiz: Tüm filtreleri atlar.\n\n"
            "## 5) Sonuçlar ve Detaylar\n"
            "- 'Analysis Results' tablosunda özet sütunlar (name, industry, website, keywords, long_tail, reachable) gösterilir.\n"
            "- Bir satır seçtiğinizde altta detay metni (artılar/eksiler, erişim bilgileri, canlı kaynaklar vb.) görünür.\n"
            "- Üstteki ilerleme çubuğu ve tahmini süre (ETA) analiz boyunca güncellenir.\n\n"
            "## 6) Çıktılar\n"
            "Analiz tamamlanınca aşağıdaki dosyalar, girdi klasörüne tarih/saat damgası ile yazılır:\n"
            "- Markdown: marketing_report_YYYYMMDD_HHMM.md\n"
            "- CSV: marketing_report_YYYYMMDD_HHMM.csv\n"
            "- Türkçe CSV: marketing_raporu_YYYYMMDD_HHMM.csv (UTF-8 BOM)\n"
            "- Windows CSV: marketing_raporu_windows_YYYYMMDD_HHMM.csv (CP1254)\n"
            "- Basit CSV: marketing_report_simple_YYYYMMDD_HHMM.csv\n"
            "- Excel: marketing_report_YYYYMMDD_HHMM.xlsx (filtre özetleriyle)\n\n"
            "## 7) API Anahtarları ve Gelişmiş Araçlar\n"
            "- Araçlar > API Anahtarları: YouTube, SERP/Bing, OpenAI vb. anahtarları ayarlayın.\n"
            "- Araçlar > YouTube Bilgi Tabanını Oluştur: Yerel yt_knowledge.json oluşturur.\n"
            "- Geliştirme > API Rehberi ve Durumu: Kurulum ve mevcut durum kontrolü.\n\n"
            "## 8) İpuçları\n"
            "- Sayfa listesinde çift tıklama: Hızlı önizleme.\n"
            "- Arama kutusunda Enter: Aramayı hemen uygular.\n"
            "- Pencere daralınca başlık çubuğu kompakt moda geçer; butonlar simgeleşir.\n\n"
            "## 9) Sorun Giderme\n"
            "- 'name' kolonu bulunamadı uyarısı: Dosyanın başlığını kontrol edin, ilk satırlarda başlık yoksa 'Otomatik filtre öner' veya farklı sayfa/encoding deneyin.\n"
            "- CSV açılış sorunları: 'Excel uyumlu CSV' ile dışa aktarın veya UTF-8 BOM/CP1254 varyantlarını kullanın.\n"
            "- API hataları: 'Geliştirme > API Anahtar Durumu' ile kontrol edin.\n\n"
            "Bu kılavuz Yardım menüsünden her zaman açılabilir. İyi analizler!\n"
        )

        try:
            txt.insert("1.0", guide)
            txt.configure(state="disabled")
        except tk.TclError:
            pass
        btns = ttk.Frame(frm)
        btns.grid(row=1, column=0, sticky="e", pady=(8,0))
        ttk.Button(btns, text="Kapat", command=win.destroy).grid(row=0, column=0)

    def _open_dev_guide_dialog(self) -> None:
        win = tk.Toplevel(self)
        win.title("API Rehberi")
        win.transient(self)
        win.grab_set()
        win.geometry("820x560")
        nb = ttk.Notebook(win)
        nb.pack(fill="both", expand=True)

        def add_tab(title: str, content: str) -> None:
            frm = ttk.Frame(nb, padding=10)
            nb.add(frm, text=title)
            txt = ScrolledText(frm, wrap="word")
            txt.pack(fill="both", expand=True)
            txt.insert("1.0", content)
            try:
                txt.configure(state="disabled")
            except tk.TclError:
                pass

        guide_common = (
            "Bu rehber, resmi API anahtarlarını güvenle edinip uygulamada kullanmanız için özetlenmiştir.\n"
            "Anahtarlarınızı GUI > Araçlar > API Anahtarları menüsünden kaydedebilirsiniz.\n\n"
        )
        yt = guide_common + (
            "YouTube Data API v3 (YOUTUBE_API_KEY)\n"
            "1) Google Cloud Console: Project oluştur/ seç.\n"
            "2) APIs & Services > Library: 'YouTube Data API v3' > Enable.\n"
            "3) Credentials > Create credentials > API key.\n"
            "4) Restrict key: API restrictions = YouTube Data API v3.\n"
            "5) Uygulamada Araçlar > API Anahtarları'na yapıştır.\n"
        )
        tw = guide_common + (
            "Twitter/X (X_BEARER_TOKEN veya TWITTER_BEARER_TOKEN)\n"
            "1) https://developer.twitter.com/ > Project/App oluştur.\n"
            "2) Keys & tokens bölümünden Bearer Token kopyala.\n"
            "3) Uygulamada Araçlar > API Anahtarları'na yapıştır.\n"
            "Not: Plan/limitler değişebilir; sadece adet bilgisi çekiyoruz.\n"
        )
        gp = guide_common + (
            "Google Places API (GOOGLE_PLACES_API_KEY)\n"
            "1) Google Cloud Console: 'Places API' > Enable.\n"
            "2) Billing aktif olmalı.\n"
            "3) Credentials > Create API key, Restrict: Places API.\n"
            "4) Uygulamada Araçlar > API Anahtarları'na yapıştır.\n"
        )
        fb = guide_common + (
            "Facebook Graph API (FACEBOOK_ACCESS_TOKEN)\n"
            "1) Facebook Page admin olun.\n"
            "2) Facebook Developers > App oluştur. Gerekli izinler: pages_show_list, pages_read_engagement.\n"
            "3) Graph API Explorer ile kısa User Token üret > Access Token Debugger ile uzun ömürlü yap.\n"
            "4) /me/accounts ile Page Token alın.\n"
            "5) Uygulamada Araçlar > API Anahtarları'na 'FACEBOOK_ACCESS_TOKEN' olarak kaydedin.\n"
        )
        ig = guide_common + (
            "Instagram Graph API (IG_BUSINESS_USER_ID, IG_ACCESS_TOKEN)\n"
            "1) IG hesabını Business/Creator'a çevir ve Facebook Page'e bağla.\n"
            "2) Page Token ile /PAGE_ID?fields=instagram_business_account çağır; 'id' değerini IG_BUSINESS_USER_ID olarak al.\n"
            "3) /IG_BUSINESS_USER_ID?fields=followers_count,media_count,... çağrıları Page Token ile yapılır.\n"
            "4) Uygulamada Araçlar > API Anahtarları'na değerleri kaydet.\n"
            "Not: Development modda sadece size ait hesaplar için veri döner.\n"
        )

        add_tab("YouTube", yt)
        add_tab("Twitter/X", tw)
        add_tab("Google Places", gp)
        add_tab("Facebook", fb)
        add_tab("Instagram", ig)
        # Ek rehber: SERP API ve Bing Search
        serp = guide_common + (
            "SERP API (SERPAPI_KEY)\n"
            "1) https://serpapi.com/ üzerinden hesap oluştur.\n"
            "2) Dashboard'dan API Key al.\n"
            "3) Uygulamada Araçlar > API Anahtarları'na yapıştır.\n"
            "Not: Ücretli/ücretsiz plan ve limitlere dikkat edin.\n"
        )
        bing = guide_common + (
            "Bing Web Search (BING_SEARCH_KEY)\n"
            "1) https://portal.azure.com/ > 'Create a resource' > 'Bing Search v7'.\n"
            "2) Resource altındaki 'Keys and Endpoint' bölümünden anahtarı kopyala.\n"
            "3) Uygulamada Araçlar > API Anahtarları'na yapıştır.\n"
        )
        add_tab("SERP API", serp)
        add_tab("Bing Search", bing)

        btn = ttk.Frame(win)
        btn.pack(fill="x", padx=10, pady=8)
        ttk.Button(btn, text="Kapat", command=win.destroy).pack(side="right")

    def _open_api_status_dialog(self) -> None:
        keys = {
            "YOUTUBE_API_KEY": os.environ.get("YOUTUBE_API_KEY") or self.api_keys.get("YOUTUBE_API_KEY", ""),
            "X_BEARER_TOKEN": os.environ.get("X_BEARER_TOKEN") or self.api_keys.get("X_BEARER_TOKEN", ""),
            "TWITTER_BEARER_TOKEN": os.environ.get("TWITTER_BEARER_TOKEN") or self.api_keys.get("TWITTER_BEARER_TOKEN", ""),
            "GOOGLE_PLACES_API_KEY": os.environ.get("GOOGLE_PLACES_API_KEY") or self.api_keys.get("GOOGLE_PLACES_API_KEY", ""),
            "FACEBOOK_ACCESS_TOKEN": os.environ.get("FACEBOOK_ACCESS_TOKEN") or self.api_keys.get("FACEBOOK_ACCESS_TOKEN", ""),
            "IG_BUSINESS_USER_ID": os.environ.get("IG_BUSINESS_USER_ID") or self.api_keys.get("IG_BUSINESS_USER_ID", ""),
            "IG_ACCESS_TOKEN": os.environ.get("IG_ACCESS_TOKEN") or self.api_keys.get("IG_ACCESS_TOKEN", ""),
            "SERPAPI_KEY": os.environ.get("SERPAPI_KEY") or self.api_keys.get("SERPAPI_KEY", ""),
            "BING_SEARCH_KEY": os.environ.get("BING_SEARCH_KEY") or self.api_keys.get("BING_SEARCH_KEY", ""),
        }
        win = tk.Toplevel(self)
        win.title("API Anahtar Durumu")
        win.transient(self)
        win.grab_set()
        frm = ttk.Frame(win, padding=12)
        frm.grid(row=0, column=0, sticky="nsew")
        win.columnconfigure(0, weight=1)
        win.rowconfigure(0, weight=1)

        ttk.Label(frm, text="Aşağıda bilinen anahtarlar için mevcut durum listelenir.").grid(row=0, column=0, sticky="w")
        tree = ttk.Treeview(frm, columns=("key", "status"), show="headings", height=8)
        tree.grid(row=1, column=0, sticky="nsew", pady=(8,0))
        frm.rowconfigure(1, weight=1)
        frm.columnconfigure(0, weight=1)
        tree.heading("key", text="Anahtar")
        tree.heading("status", text="Durum")
        for k, v in keys.items():
            status = "Var" if (isinstance(v, str) and len(v.strip()) > 0) else "Yok"
            tree.insert("", "end", values=(k, status))
        ttk.Button(frm, text="Kapat", command=win.destroy).grid(row=2, column=0, sticky="e", pady=(8,0))

    # NOT: _show_about metodu yukarıda tanımlandığı için yinelenen bu sürüm kaldırıldı (Pylint E0102 düzeltmesi).

    def _toggle_dark_mode(self) -> None:
        self._set_dark_mode(not getattr(self, 'dark_mode', False))

    def _set_dark_mode(self, value: bool) -> None:
        self.dark_mode = bool(value)
        self._apply_theme(self.dark_mode)
        if self.corporate_mode:
            self._apply_corporate_overrides()
        # Menüdeki işareti senkronize et
        try:
            if hasattr(self, 'var_menu_dark'):
                self.var_menu_dark.set(self.dark_mode)
        except Exception:
            pass

    def _toggle_corporate_mode(self) -> None:
        self._set_corporate_mode(not getattr(self, 'corporate_mode', False))

    def _set_corporate_mode(self, value: bool) -> None:
        self.corporate_mode = bool(value)
        if self.corporate_mode:
            # Kurumsal mod animasyonları sadeleştirir (pulse/status renk döngüsü kapalı)
            self._stop_pulse()
            self._stop_status_cycle()
            self._apply_theme(self.dark_mode)
            self._apply_corporate_overrides()
        else:
            self._apply_theme(self.dark_mode)
        # Menü işaretini senkronize et
        try:
            if hasattr(self, 'var_menu_corp'):
                self.var_menu_corp.set(self.corporate_mode)
        except Exception:
            pass

    def _toggle_animations(self) -> None:
        """Animasyonları aç/kapat. Kapanınca spinner ve pulse durdurulur."""
        self._set_animations_enabled(not getattr(self, 'animations_enabled', True))

    def _set_animations_enabled(self, value: bool) -> None:
        self.animations_enabled = bool(value)
        if not self.animations_enabled:
            try:
                self._stop_spinner()
                self._stop_pulse()
            except Exception:
                pass
        # Menü işaretini senkronize et
        try:
            if hasattr(self, 'var_menu_anim'):
                self.var_menu_anim.set(self.animations_enabled)
        except Exception:
            pass

    def _apply_theme(self, dark: bool) -> None:
        style = ttk.Style()
        try:
            style.theme_use('clam')
        except tk.TclError:
            pass
        if dark:
            bg = "#1e1e1e"
            fg = "#ececec"
            tree_bg = "#252526"
            sel_bg = "#094771"
            sel_fg = "#ffffff"
            self.configure(bg=bg)
            style.configure("TFrame", background=bg)
            style.configure("TLabel", background=bg, foreground=fg)
            style.configure("TLabelframe", background=bg, foreground=fg)
            style.configure("TLabelframe.Label", background=bg, foreground=fg)
            style.configure("TButton", background=bg, foreground=fg)
            style.configure("TCheckbutton", background=bg, foreground=fg)
            style.configure("Header.TFrame", background="#1b1b1f")
            style.configure("HeaderTitle.TLabel", background="#1b1b1f", foreground="#ffffff", font=("Segoe UI Semibold", 14))
            style.configure("HeaderFile.TLabel", background="#1b1b1f", foreground="#b9bec4", font=("Segoe UI", 9))
            # Giriş alanları ve combobox için koyu tema renkleri
            style.configure("TEntry", fieldbackground=tree_bg, foreground=fg, background=tree_bg)
            style.configure("TCombobox", fieldbackground=tree_bg, foreground=fg, background=tree_bg)
            style.configure("Treeview", background=tree_bg, fieldbackground=tree_bg, foreground=fg)
            style.configure("Treeview.Heading", background="#2d2d30", foreground=fg)
            style.map("Treeview", background=[('selected', sel_bg)], foreground=[('selected', sel_fg)])
            # Text widgets are tk, set directly
            for txt in (self.txt_log, getattr(self, 'txt_details', None)):
                if txt is not None:
                    txt.configure(bg=tree_bg, fg=fg, insertbackground=fg)
        else:
            # Reset to default-ish
            try:
                style.theme_use('vista')
            except tk.TclError:
                style.theme_use('clam')
            self.configure(bg=None)
            for txt in (self.txt_log, getattr(self, 'txt_details', None)):
                if txt is not None:
                    txt.configure(bg="white", fg="black", insertbackground="black")
            # Açık temada giriş/combobox okunaklı renkler
            style.configure("TEntry", fieldbackground="#ffffff", foreground="#000000", background="#ffffff")
            style.configure("TCombobox", fieldbackground="#ffffff", foreground="#000000", background="#ffffff")
            style.configure("Treeview.Heading", background="#f0f0f0", foreground="#333333")
            style.configure("Header.TFrame", background="#f7f9fb")
            style.configure("HeaderTitle.TLabel", background="#f7f9fb", foreground="#1b1f23", font=("Segoe UI Semibold", 14))
            style.configure("HeaderFile.TLabel", background="#f7f9fb", foreground="#6c727f", font=("Segoe UI", 9))

        # Tema uygulandıktan sonra hover stilini güncelle
        try:
            self.style = style
            pal = self.palette_dark if dark else self.palette_light
            style.configure("Accent.TButton", background=pal["accent"], foreground=pal["text"], bordercolor=pal["border"])
            style.map("Accent.TButton", background=[["active", pal["accent_hover"]], ["pressed", pal["accent_hover"]]])
            # Pro buton stilleri
            style.configure("Primary.TButton", background=pal["accent"], foreground="#ffffff")
            style.map("Primary.TButton", background=[["active", pal["accent_hover"]], ["pressed", pal["accent_hover"]]])
            style.configure("Ghost.TButton", background='', foreground=pal["accent"], relief="flat")
            style.map("Ghost.TButton",
                       background=[["active", pal["accent"]], ["pressed", pal["accent_hover"]]],
                       foreground=[["active", "#ffffff"], ["pressed", "#ffffff"]])
            # Analiz butonuna accent stili uygulayalım
            if hasattr(self, 'btn_analyze'):
                self.btn_analyze.configure(style="Primary.TButton")
            # İkincil butonlar ghost
            for b in (getattr(self, 'btn_quick', None),):
                if b is not None:
                    try:
                        b.configure(style="Ghost.TButton")
                    except tk.TclError:
                        pass
            # Menü renkleri (tk.Menu) — koyu/açık temada okunurluk
            try:
                self._apply_menu_colors(dark, pal)
            except Exception:
                pass
        except tk.TclError:
            pass

    def _apply_corporate_overrides(self) -> None:
        pal = self.palette_corp
        try:
            self.configure(bg=pal["bg"])
            self.style.configure("TFrame", background=pal["bg"])
            self.style.configure("TLabelframe", background=pal["bg"], foreground=pal["text"])
            self.style.configure("TLabelframe.Label", background=pal["bg"], foreground=pal["text"])
            self.style.configure("TLabel", background=pal["bg"], foreground=pal["text"])
            self.style.configure("TCheckbutton", background=pal["bg"], foreground=pal["text"])
            self.style.configure("Accent.TButton", background=pal["accent"], foreground=pal["text"], bordercolor=pal["border"])
            self.style.map("Accent.TButton", background=[("active", pal["accent_hover"]), ("pressed", pal["accent_hover"])])
            # Giriş ve combobox renkleri kurumsal palete uyumlu
            self.style.configure("TEntry", fieldbackground=pal["zebra1"], foreground=pal["text"], background=pal["zebra1"])
            self.style.configure("TCombobox", fieldbackground=pal["zebra1"], foreground=pal["text"], background=pal["zebra1"]) 
            self.style.configure("Treeview", background=pal["zebra1"], fieldbackground=pal["zebra1"], foreground=pal["text"], bordercolor=pal["border"])
            self.style.configure("Treeview.Heading", background=pal["panel"], foreground=pal["text"])
            # Header kurumsal
            self.style.configure("Header.TFrame", background=pal["panel"])
            self.style.configure("HeaderTitle.TLabel", background=pal["panel"], foreground=pal["accent"], font=("Segoe UI Semibold", 14))
            self.style.configure("HeaderFile.TLabel", background=pal["panel"], foreground=pal["muted"], font=("Segoe UI", 9))
            self.style.map("Treeview", background=[('selected', pal["selection"])])
            # Varsayılan UI fontu
            self.option_add('*Font', ('Segoe UI', 10))
            # Zebra uygula
            self._apply_tree_zebra()
            # Durum etiketi rengi
            self.status_label.configure(foreground=pal["muted"])
            # Kart stilleri ve butonlar
            self._apply_card_styles()
            try:
                self.btn_analyze.configure(style="Primary.TButton")
                if hasattr(self, 'btn_quick'):
                    self.btn_quick.configure(style="Ghost.TButton")
            except tk.TclError:
                pass
        except tk.TclError:
            pass

    def _build_header_ribbon(self) -> None:
        """Üstte menü kategorilerini Menubutton şeridi olarak kalıcı gösterir."""
        # Önce varsa eskiyi kaldır
        old = getattr(self, '_header_ribbon', None)
        if old is not None:
            try:
                old.destroy()
            except Exception:
                pass
        frm = ttk.Frame(self, style="Header.TFrame", padding=(6, 4, 6, 4))
        frm.grid(row=0, column=0, columnspan=2, sticky="ew")
        self._header_ribbon = frm
        frm.columnconfigure(999, weight=1)  # sağa esneme boşluğu
        # İkon (emoji) eklenmiş kalıcı şerit metinleri
        menus = [
            ("📂 Dosya", '_menu_file'),
            ("🖥 Görünüm", '_menu_view'),
            ("🔑 API", '_menu_api'),
            ("🛠 Araçlar", '_menu_tools'),
            ("⚙ Ayarlar", '_menu_settings'),
            ("🧪 Geliştirme", '_menu_dev'),
            ("ℹ Hakkında", '_menu_about'),
            ("❓ Yardım", '_menu_help'),
        ]
        # Ribbon ipuçları (durum çubuğunda gösterilecek)
        self._ribbon_hints = {
            "📂 Dosya": "Dosya aç, kaydet ve dışa aktarma seçenekleri",
            "🖥 Görünüm": "Tema, düzen ve mod ayarları",
            "🔑 API": "API anahtarları, durum ve rehber",
            "🛠 Araçlar": "Analiz & otomasyon yardımcı araçları",
            "⚙ Ayarlar": "Genel / rapor / YouTube ayarları",
            "🧪 Geliştirme": "Deneysel özellikler ve geliştirici rehberi",
            "ℹ Hakkında": "Sürüm, lisans ve uygulama bilgisi",
            "❓ Yardım": "Kılavuz ve hızlı başlangıç rehberi",
        }
        self._header_ribbon_buttons = []
        col = 0
        try:
            bg = frm.cget('background')
        except Exception:
            bg = ''
        # Palet seçimi (corporate > dark > light)
        pal = getattr(self, 'palette_corp', None) if getattr(self, 'corporate_mode', False) else (getattr(self, 'palette_dark', None) if getattr(self, 'dark_mode', False) else getattr(self, 'palette_light', None))
        pal = pal if isinstance(pal, dict) else {'panel': bg or '#2d2d2d', 'accent': '#4a90e2', 'accent_hover': '#6aa8f0', 'text': '#ffffff'}
        for text, attr in menus:
            menu_obj = getattr(self, attr, None)
            if menu_obj is None:
                continue
            try:
                mb = tk.Menubutton(frm, text=text, relief='flat', padx=10, pady=2)
                try:
                    mb.configure(bg=pal.get('panel', bg), activebackground=pal.get('panel', bg), fg=pal.get('text', '#ffffff'))
                except Exception:
                    pass
                mb.menu = menu_obj
                mb.configure(menu=menu_obj)
                mb.grid(row=0, column=col, sticky='w', padx=(0,4))
                self._header_ribbon_buttons.append(mb)
                # Hover / leave olayları ve ipuçları
                mb.bind('<Enter>', lambda e, w=mb: self._on_ribbon_hover(w))
                mb.bind('<Leave>', lambda e, w=mb: self._on_ribbon_leave(w))
                col += 1
            except Exception:
                pass
        # Son dosyalar temizleme butonu (şerit üzerinde)
        try:
            btn_clear = ttk.Button(frm, text="🧹 Sonları Temizle", command=self._clear_recent_files)
            btn_clear.grid(row=0, column=col, sticky='w', padx=(8,4))
            self._header_ribbon_buttons.append(btn_clear)
            try:
                self._Tooltip(btn_clear, "Son dosya listesini tamamen temizle")
            except Exception:
                pass
            col += 1
        except Exception:
            pass
        # Esneyen boşluk
        try:
            spacer = ttk.Frame(frm)
            spacer.grid(row=0, column=col, sticky='ew')
            frm.columnconfigure(col, weight=1)
        except Exception:
            pass
        # Menü renklerini tema ile senkronize et
        try:
            self._apply_menu_colors(getattr(self, 'dark_mode', False))
        except Exception:
            pass
        # Debug
        try:
            labels = [b.cget('text') for b in self._header_ribbon_buttons]
            print('[DEBUG] Header ribbon butonları:', labels)
        except Exception:
            pass

    def _on_ribbon_hover(self, mb) -> None:
        """Ribbon Menubutton üzerine gelince arka planı ve durum ipucunu günceller."""
        try:
            pal = getattr(self, 'palette_corp', None) if getattr(self, 'corporate_mode', False) else (getattr(self, 'palette_dark', None) if getattr(self, 'dark_mode', False) else getattr(self, 'palette_light', None))
            pal = pal if isinstance(pal, dict) else {}
            # Önceki durum metnini sakla (geri dönebilmek için)
            if hasattr(self, 'status_label'):
                self._status_before_hint = self.status_label.cget('text')
            hint = (getattr(self, '_ribbon_hints', {}) or {}).get(mb.cget('text'), None)
            if hint and hasattr(self, 'status_label'):
                try:
                    self.status_label.configure(text=hint)
                except Exception:
                    pass
            # Renkleri güncelle
            hover_bg = pal.get('accent_hover', pal.get('accent', '#4a90e2'))
            mb.configure(bg=hover_bg, activebackground=hover_bg)
        except Exception:
            pass

    def _on_ribbon_leave(self, mb) -> None:
        """Ribbon Menubutton üzerinden çıkınca arka planı ve durumu eski haline getirir."""
        try:
            pal = getattr(self, 'palette_corp', None) if getattr(self, 'corporate_mode', False) else (getattr(self, 'palette_dark', None) if getattr(self, 'dark_mode', False) else getattr(self, 'palette_light', None))
            pal = pal if isinstance(pal, dict) else {}
            base_bg = pal.get('panel', mb.master.cget('background'))
            mb.configure(bg=base_bg, activebackground=base_bg)
            # Durum metnini geri yükle (eğer saklandıysa ve boş değilse)
            prev = getattr(self, '_status_before_hint', None)
            if prev and hasattr(self, 'status_label'):
                try:
                    self.status_label.configure(text=prev)
                except Exception:
                    pass
        except Exception:
            pass

    # -------------------------------------------------
    # Yeni Özellik Metotları (Drag&Drop, Recent Temizleme, Ayar Uygulama)
    # -------------------------------------------------
    def _clear_recent_files(self) -> None:
        """Recent (son dosyalar) listesini tamamen temizler ve menüyü günceller."""
        try:
            self.recent_files = []
            if isinstance(self.settings, dict):
                self.settings['recent_files'] = []
            self._save_settings()
            try:
                self._build_menubar()
            except Exception:
                pass
            self._log("Son dosyalar temizlendi.")
            try:
                self.var_status.set("Son dosyalar temizlendi")
            except Exception:
                pass
        except Exception as e:
            self._log(f"Son dosyalar temizlenirken hata: {e}")

    def _setup_drag_and_drop(self) -> None:
        """Excel / CSV dosyalarını pencereye sürükleyip bırakma ile açmayı etkinleştirir."""
        # tkinterdnd2 önce denenir, yoksa tkdnd fallback; hata durumunda sessiz geç.
        try:
            import importlib
            _mod = importlib.import_module('tkinterdnd2')
            DND_FILES = getattr(_mod, 'DND_FILES', None)
            if DND_FILES is None:
                raise AttributeError("DND_FILES not found")
            self.drop_target_register(DND_FILES)
            self.dnd_bind('<<Drop>>', self._on_files_dropped)
            self._log("Drag&Drop etkin (tkinterdnd2).")
            return
        except Exception:
            pass
        try:
            self.tk.call('package', 'require', 'tkdnd')
            self.tk.call('tkdnd::drop_target', 'register', self, 'DND_Files')
            self.bind('<<Drop>>', self._on_files_dropped)
            self._log("Drag&Drop etkin (tkdnd).")
        except Exception:
            self._log("Drag&Drop destek kütüphanesi bulunamadı; özellik pasif kaldı.")

    def _on_files_dropped(self, event) -> None:
        """Düşürülen dosya yollarını parse edip ilk uygun Excel/CSV'yi açar."""
        try:
            raw = getattr(event, 'data', '') or ''
            import re, os
            parts = re.findall(r'\{[^}]+\}|[^\s]+', raw)
            paths = []
            for p in parts:
                p = p.strip()
                if p.startswith('{') and p.endswith('}'):
                    p = p[1:-1]
                if p:
                    paths.append(p)
            for p in paths:
                if os.path.isfile(p) and p.lower().endswith(('.xlsx', '.xls', '.csv')):
                    self._quick_open(p)
                    break
        except Exception as e:
            self._log(f"Drop parse hata: {e}")

    def _apply_imported_settings(self) -> None:
        """İçeri aktarılan ayarları temel görsel moda uygular."""
        s = self.settings if isinstance(self.settings, dict) else {}
        try:
            self._set_dark_mode(bool(s.get('dark_mode', False)))
        except Exception:
            pass
        try:
            self._set_corporate_mode(bool(s.get('corporate_mode', False)))
        except Exception:
            pass
        try:
            self._set_simple_mode(bool(s.get('simple_mode', False)))
        except Exception:
            pass
        # Menü renklerini yeniden uygula
        try:
            self._apply_menu_colors(bool(s.get('dark_mode', False)))
        except Exception:
            pass

    def _set_menubar_compact(self, compact: bool) -> None:
        """Menü çubuğunu daima tam göster. (Compact mod tamamen kapatıldı)"""
        try:
            m = getattr(self, '_menubar', None)
            if m is None:
                return
            # Tüm menüleri temizle ve yeniden ekle
            try:
                m.delete(0, 'end')
            except tk.TclError:
                pass
            # Her zaman görünenler
            try:
                m.add_cascade(label="Dosya", menu=self._menu_file)
                m.add_cascade(label="Görünüm", menu=self._menu_view)
            except tk.TclError:
                pass
            # Compact parametresini yok say (her zaman tam menü)
            try:
                # API menüsü
                if hasattr(self, '_menu_api'):
                    m.add_cascade(label="API", menu=self._menu_api)
            except tk.TclError:
                pass
            try:
                m.add_cascade(label="Araçlar", menu=self._menu_tools)
                if hasattr(self, '_menu_settings'):
                    m.add_cascade(label="Ayarlar", menu=self._menu_settings)
                m.add_cascade(label="Geliştirme", menu=self._menu_dev)
            except tk.TclError:
                pass
            try:
                if hasattr(self, '_menu_about'):
                    m.add_cascade(label="Hakkında", menu=self._menu_about)
            except tk.TclError:
                pass
            try:
                m.add_cascade(label="Yardım", menu=self._menu_help)
            except tk.TclError:
                pass
        except Exception:
            # Sessizce geç, menü mevcut haliyle kalsın
            pass
        # Debug: mevcut üst menü etiketlerini konsola yaz
        try:
            m = getattr(self, '_menubar', None)
            if m is not None:
                end = m.index('end')
                labels = []
                if isinstance(end, int):
                    for i in range(end + 1):
                        try:
                            labels.append(m.entrycget(i, 'label'))
                        except Exception:
                            labels.append('?')
                print("[DEBUG] Üst Menü Etiketleri:", labels)
        except Exception:
            pass

    def _apply_menu_colors(self, dark: bool, pal: dict | None = None) -> None:
        """Platform bağımsız olarak tk.Menu renklerini temaya göre ayarla.
        Not: ttk.Style menülerde etkili değildir; option_add ile varsayılanları güncelliyoruz.
        """
        try:
            pal = pal or (self.palette_corp if getattr(self, 'corporate_mode', False)
                          else (self.palette_dark if dark else self.palette_light))
            menu_bg = pal.get("panel", "#222222") if dark else pal.get("panel", "#ffffff")
            menu_fg = pal.get("text", "#e5e7eb") if dark else pal.get("text", "#111111")
            active_bg = pal.get("accent", "#3b82f6")
            active_fg = "#ffffff"
            disabled_fg = "#6b7280" if dark else "#9ca3af"

            # Tk menüler için global varsayılanları ayarla
            self.option_add('*Menu.background', menu_bg)
            self.option_add('*Menu.foreground', menu_fg)
            self.option_add('*Menu.activeBackground', active_bg)
            self.option_add('*Menu.activeForeground', active_fg)
            self.option_add('*Menu.disabledForeground', disabled_fg)
            self.option_add('*Menu.selectColor', active_bg)
            # Menubutton (tk) varsayılanları da güncelle (ttk için etkisi sınırlı olabilir)
            self.option_add('*Menubutton.background', menu_bg)
            self.option_add('*Menubutton.foreground', menu_fg)
        except tk.TclError:
            pass

    # ---------- Responsive & auto-fit helpers ----------
    def _on_root_configure(self, _event=None):
        # Debounce hızlı resize olaylarını
        try:
            if getattr(self, '_resize_job', None) is not None:
                self.after_cancel(self._resize_job)
        except tk.TclError:
            pass
        try:
            self._resize_job = self.after(120, self._apply_responsive_layout)
        except tk.TclError:
            # son çare
            self._apply_responsive_layout()

    def _apply_responsive_layout(self):
        try:
            w = max(0, int(self.winfo_width()))
        except tk.TclError:
            w = 1200
        # Kullanıcı isteği: Header ve menü her zaman tam görünümde kalsın
        want_compact = False
        if want_compact != getattr(self, '_compact', False):
            try:
                self._set_header_compact(False)
            except Exception:
                pass
            self._compact = False
        # Menü çubuğu için kompakt düzen: ekran dar ise Araçlar+Geliştirme 'Diğer' altında toplanır
        try:
            # Eğer kullanıcı 'Tüm Menüyü Göster' seçtiyse kompakt mod kapalı kalsın
            # İstek gereği tüm menü her zaman başta sabit kalsın
            menu_compact = False
            if menu_compact != getattr(self, '_menu_compact', False):
                self._set_menubar_compact(menu_compact)
                self._menu_compact = menu_compact
        except Exception:
            pass
        # Ağaç kolonlarını uygun genişliklere göre ayarla
        try:
            if hasattr(self, 'tree_results'):
                self._auto_resize_tree_columns(self.tree_results)
        except tk.TclError:
            pass
        try:
            if hasattr(self, 'tree'):
                self._auto_resize_tree_columns(self.tree)
        except tk.TclError:
            pass
        # YouTube paneli için responsive ayarlar
        try:
            self._apply_responsive_yt_layout(w)
        except Exception:
            pass
        # Header aksiyonlarına eksik butonları güvenle ekle (Paylaş/Yardım)
        try:
            if hasattr(self, '_ensure_header_share_button'):
                self._ensure_header_share_button()
        except Exception:
            pass
        try:
            if hasattr(self, '_ensure_header_help_button'):
                self._ensure_header_help_button()
        except Exception:
            pass

    def _set_header_compact(self, compact: bool):
        # Header bileşenlerini dar alana sığdır
        try:
            # Başlık yazı tipi boyutunu ayarla ve metni kısalt
            small_font = ("Segoe UI Semibold", 12)
            normal_font = ("Segoe UI Semibold", 14)
            if hasattr(self, 'lbl_title'):
                self.lbl_title.configure(font=(small_font if compact else normal_font))
                self.lbl_title.configure(text=("Excel Analyzer" if compact else "Excel Reader & Marketing Analyzer"))
            # Arama kutusu genişliği
            if hasattr(self, 'ent_global_search'):
                self.ent_global_search.configure(width=(18 if compact else 28))
            # İlk çağrıda orijinal başlık/düğme metinlerini sakla
            if not hasattr(self, '_hdr_texts'):
                self._hdr_texts = {
                    'btn_hdr_open': getattr(self, 'btn_hdr_open', None).cget('text') if hasattr(self, 'btn_hdr_open') else None,
                    'btn_hdr_analyze': getattr(self, 'btn_hdr_analyze', None).cget('text') if hasattr(self, 'btn_hdr_analyze') else None,
                    'btn_hdr_scope': getattr(self, 'btn_hdr_scope', None).cget('text') if hasattr(self, 'btn_hdr_scope') else None,
                    'btn_hdr_share': getattr(self, 'btn_hdr_share', None).cget('text') if hasattr(self, 'btn_hdr_share') else None,
                }
            # Küçük ekranda butonları ikonlaştır
            if hasattr(self, 'btn_hdr_open') and self.btn_hdr_open is not None:
                try:
                    if compact:
                        self.btn_hdr_open.configure(text="📂", width=3)
                    else:
                        orig = getattr(self, '_hdr_texts', {}).get('btn_hdr_open') or 'Dosya Aç'
                        self.btn_hdr_open.configure(text=orig, width=0)
                except (tk.TclError, AttributeError):
                    pass
            if hasattr(self, 'btn_hdr_analyze') and self.btn_hdr_analyze is not None:
                try:
                    if compact:
                        self.btn_hdr_analyze.configure(text="⚡", width=3)
                    else:
                        orig = getattr(self, '_hdr_texts', {}).get('btn_hdr_analyze') or 'Analiz Et'
                        self.btn_hdr_analyze.configure(text=orig, width=0)
                except (tk.TclError, AttributeError):
                    pass
            if hasattr(self, 'btn_hdr_scope') and self.btn_hdr_scope is not None:
                try:
                    if compact:
                        self.btn_hdr_scope.configure(text="🎯", width=3)
                    else:
                        orig = getattr(self, '_hdr_texts', {}).get('btn_hdr_scope') or 'Kapsam'
                        self.btn_hdr_scope.configure(text=orig, width=0)
                except (tk.TclError, AttributeError):
                    pass
            if hasattr(self, 'btn_hdr_share') and self.btn_hdr_share is not None:
                try:
                    if compact:
                        self.btn_hdr_share.configure(text="📤", width=3)
                    else:
                        orig = getattr(self, '_hdr_texts', {}).get('btn_hdr_share') or '📤 Paylaş'
                        self.btn_hdr_share.configure(text=orig, width=0)
                except (tk.TclError, AttributeError):
                    pass
            if hasattr(self, 'btn_hdr_help') and self.btn_hdr_help is not None:
                try:
                    if compact:
                        self.btn_hdr_help.configure(text="❓", width=3)
                    else:
                        orig = getattr(self, '_hdr_texts', {}).get('btn_hdr_help') or '❓ Yardım'
                        self.btn_hdr_help.configure(text=orig, width=0)
                except (tk.TclError, AttributeError):
                    pass
        except Exception:
            pass

    def _apply_responsive_yt_layout(self, win_width: int) -> None:
        """YouTube analiz paneli için küçük ekran uyarlamaları."""
        # Eşiğe göre küçük ekran kabul et
        small = win_width < 900
        try:
            # Hız seçim kutusu genişliği
            if hasattr(self, 'cmb_yt_speed') and self.cmb_yt_speed is not None:
                self.cmb_yt_speed.configure(width=(6 if small else 8))
        except tk.TclError:
            pass
        try:
            # ID/URL alanının yüksekliği
            if hasattr(self, 'txt_yt_ids') and self.txt_yt_ids is not None:
                # Temel yüksekliği ekrana göre ayarla ve içerik satır sayısına göre dinamik artır
                base_h = 3 if small else 4
                try:
                    content = self.txt_yt_ids.get("1.0", "end-1c")
                    lines = max(1, len(content.replace("\r", "\n").split("\n")))
                except tk.TclError:
                    lines = base_h
                target_h = max(base_h, min(8, lines))
                self.txt_yt_ids.configure(height=target_h)
        except tk.TclError:
            pass
        try:
            # Uzun etiketin satıra kırılması
            if hasattr(self, 'lbl_yt_ids') and self.lbl_yt_ids is not None:
                # pencere genişliğine göre makul bir sarma uzunluğu belirle
                if win_width < 720:
                    wl = 220
                elif win_width < 900:
                    wl = 260
                else:
                    wl = 340
                self.lbl_yt_ids.configure(wraplength=wl)
        except tk.TclError:
            pass
        # İlk kez çağrılıyorsa gelişmiş ayarların başlangıç durumunu belirle
        try:
            if hasattr(self, 'frm_yt_adv') and not getattr(self, '_yt_adv_initialized', False):
                self._yt_advanced_show(show=not small)
                if hasattr(self, 'btn_yt_adv') and self.btn_yt_adv is not None:
                    self.btn_yt_adv.configure(text=("Gelişmiş ayarları göster" if small else "Gelişmiş ayarları gizle"))
                self._yt_adv_initialized = True
        except Exception:
            pass

    def _bind_yt_ids_height_auto(self) -> None:
        """YouTube ID/URL metin alanı değiştikçe yüksekliği otomatik ayarlar."""
        if not hasattr(self, 'txt_yt_ids') or self.txt_yt_ids is None:
            return
        try:
            def on_modified(_e=None):
                try:
                    # Değişiklik bayrağını sıfırla
                    self.txt_yt_ids.edit_modified(False)
                except tk.TclError:
                    pass
                # Mevcut pencere genişliğine göre yeniden uygula
                try:
                    w = max(0, int(self.winfo_width()))
                except tk.TclError:
                    w = 1200
                self._apply_responsive_yt_layout(w)
            # İlk bağlama ve mevcut içerik için bir kez çalıştır
            self.txt_yt_ids.bind('<<Modified>>', on_modified)
            try:
                self.txt_yt_ids.edit_modified(True)
            except tk.TclError:
                pass
            on_modified()
        except tk.TclError:
            pass

    def _yt_advanced_show(self, show: bool) -> None:
        """Gelişmiş YT ayarlarını göster/gizle."""
        if not hasattr(self, 'frm_yt_adv'):
            return
        try:
            if show:
                self.frm_yt_adv.grid()
            else:
                self.frm_yt_adv.grid_remove()
            self._yt_adv_visible = bool(show)
        except tk.TclError:
            pass

    def _toggle_yt_advanced(self) -> None:
        show = not bool(getattr(self, '_yt_adv_visible', True))
        self._yt_advanced_show(show)
        try:
            if hasattr(self, 'btn_yt_adv') and self.btn_yt_adv is not None:
                self.btn_yt_adv.configure(text=("Gelişmiş ayarları gizle" if show else "Gelişmiş ayarları göster"))
        except tk.TclError:
            pass

    def _ensure_header_share_button(self) -> None:
        """Header aksiyonlarına 'Paylaş' butonu (📤) ekler; bir kez eklenir."""
        try:
            # Zaten ekliyse çık (getattr ile güvenli kontrol)
            if getattr(self, 'btn_hdr_share', None) is not None:
                return
            # Header aksiyon container'ını mevcut header butonlarından birinin parent'ından bul
            parent = None
            for ref_name in ('btn_hdr_open', 'btn_hdr_analyze', 'btn_hdr_scope'):
                ref = getattr(self, ref_name, None)
                if ref is not None:
                    try:
                        parent = ref.nametowidget(ref.winfo_parent())
                        break
                    except tk.TclError:
                        continue
            if parent is None:
                return
            # Kolonu belirle (mevcut en büyük column + 1)
            try:
                siblings = parent.grid_slaves()
                cols = [int(w.grid_info().get('column', 0)) for w in siblings]
                col = (max(cols) + 1) if cols else 0
            except Exception:
                col = 0
            # Butonu oluştur ve yerleştir
            self.btn_hdr_share = ttk.Button(parent, text="📤 Paylaş", command=self.on_share_application)
            try:
                self.btn_hdr_share.grid(row=0, column=col, padx=(6, 0))
            except tk.TclError:
                # Grid kullanılamıyorsa pakete düş
                try:
                    self.btn_hdr_share.pack(side="left", padx=6)
                except tk.TclError:
                    pass
            # Tooltip
            try:
                self._Tooltip(self.btn_hdr_share, "Uygulamayı OneDrive'a paketleyip paylaşın")
            except Exception:
                pass
        except Exception:
            pass

    def _ensure_header_help_button(self) -> None:
        """Header aksiyonlarına 'Yardım' (❓) butonu ekler; bir kez eklenir."""
        try:
            if getattr(self, 'btn_hdr_help', None) is not None:
                return
            parent = None
            for ref_name in ('btn_hdr_open', 'btn_hdr_analyze', 'btn_hdr_scope', 'btn_hdr_share'):
                ref = getattr(self, ref_name, None)
                if ref is not None:
                    try:
                        parent = ref.nametowidget(ref.winfo_parent())
                        break
                    except tk.TclError:
                        continue
            if parent is None:
                return
            try:
                siblings = parent.grid_slaves()
                cols = [int(w.grid_info().get('column', 0)) for w in siblings]
                col = (max(cols) + 1) if cols else 0
            except Exception:
                col = 0
            self.btn_hdr_help = ttk.Button(parent, text="❓ Yardım", command=self._open_quick_start_dialog)
            try:
                self.btn_hdr_help.grid(row=0, column=col, padx=(6, 0))
            except tk.TclError:
                try:
                    self.btn_hdr_help.pack(side="left", padx=6)
                except tk.TclError:
                    pass
            try:
                self._Tooltip(self.btn_hdr_help, "Hızlı başlangıç ve kılavuz")
            except Exception:
                pass
        except Exception:
            pass

    def _auto_resize_tree_columns(self, tree: ttk.Treeview) -> None:
        # Kolonları mevcut genişliğe göre paylaştır
        try:
            cols = list(tree['columns'])
            if not cols:
                return
            tree.update_idletasks()
            total_w = max(200, int(tree.winfo_width()))
            # Son 22px scrollbar marjı
            avail = max(80, total_w - 22)
            # Varsayılan oranlar (results için ayarlı; diğer ağaçta eşit dağıt)
            if set(cols) == {"name","industry","website","keywords","long_tail","reachable"}:
                order = ["name","industry","website","keywords","long_tail","reachable"]
                ratios = {
                    "name": 0.22,
                    "industry": 0.16,
                    "website": 0.22,
                    "keywords": 0.25,
                    "long_tail": 0.07,
                    "reachable": 0.08,
                }
                for c in order:
                    w = max(80, int(avail * ratios.get(c, 0.16)))
                    try:
                        tree.column(c, width=w, stretch=True)
                    except tk.TclError:
                        pass
            else:
                # Eşit paylaştır
                per = max(80, int(avail / max(1, len(cols))))
                for c in cols:
                    try:
                        tree.column(c, width=per, stretch=True)
                    except tk.TclError:
                        pass
        except (tk.TclError, AttributeError, ValueError, TypeError):
            pass

    def _apply_card_styles(self) -> None:
        """Labelframeleri modern kart görünümüne getirir."""
        try:
            pal_corp = getattr(self, 'palette_corp', None)
            pal_dark = getattr(self, 'palette_dark', None)
            pal_light = getattr(self, 'palette_light', None)
            if getattr(self, 'corporate_mode', False) and isinstance(pal_corp, dict):
                pal = pal_corp
            elif getattr(self, 'dark_mode', False) and isinstance(pal_dark, dict):
                pal = pal_dark
            elif isinstance(pal_light, dict):
                pal = pal_light
            else:
                pal = {"bg": "white", "panel": "white", "text": "#222"}
            # Kart başlığı ve kenarlıklar
            self.style.configure("Card.TLabelframe", background=pal.get("panel", pal.get("bg", "white")), borderwidth=1, relief="groove")
            self.style.configure("Card.TLabelframe.Label", background=pal.get("panel", pal.get("bg", "white")), foreground=pal.get("text", "#222"))
            # Uygula
            for f in (getattr(self, 'grp_excel', None), getattr(self, 'grp_an', None), getattr(self, 'grp_filters', None), getattr(self, 'grp_prev', None), getattr(self, 'grp_res', None), getattr(self, 'grp_log', None)):
                if f is not None:
                    try:
                        f.configure(style="Card.TLabelframe")
                    except tk.TclError:
                        pass
        except Exception:
            pass

    # ---------- Basit Mod ve Hızlı Başlangıç ----------
    def _set_simple_mode(self, value: bool) -> None:
        """Basit modu aç/kapat. Gelişmiş ayarları gizler, animasyonları sadeleştirir."""
        try:
            self.simple_mode = bool(value)
            # Menüdeki işareti senkronize et
            try:
                if hasattr(self, 'var_menu_simple') and isinstance(self.var_menu_simple, tk.BooleanVar):
                    self.var_menu_simple.set(self.simple_mode)
            except Exception:
                pass
            # YouTube gelişmiş ayarlarını gizle
            try:
                self._yt_advanced_show(False if self.simple_mode else getattr(self, '_yt_adv_visible', True))
            except Exception:
                pass
            # Animasyonları kapat (daha sade)
            if self.simple_mode:
                try:
                    self._set_animations_enabled(False)
                except Exception:
                    pass
            # Başlık metnini küçük bir ipucuyla güncelle (kısa süreli)
            try:
                if hasattr(self, 'status_label'):
                    self.status_label.configure(text=("Basit Mod" if self.simple_mode else ""))
            except Exception:
                pass
        except Exception:
            pass

    def _toggle_simple_mode(self) -> None:
        self._set_simple_mode(not bool(getattr(self, 'simple_mode', False)))

    def _open_quick_start_dialog(self) -> None:
        """Yeni kullanıcılara yönelik Hızlı Başlangıç penceresi."""
        win = tk.Toplevel(self)
        win.title("Hızlı Başlangıç")
        win.transient(self)
        win.grab_set()
        try:
            win.geometry("560x360")
        except tk.TclError:
            pass
        frm = ttk.Frame(win, padding=12)
        frm.pack(fill="both", expand=True)
        desc = (
            "Hoş geldiniz! Uygulamayı en kolay şekilde kullanmak için aşağıdaki seçeneklerden birini seçin.\n\n"
            "1) Excel/CSV dosyanızı yükleyin ve sayfayı önizleyin.\n"
            "2) Müşteri Listesi Analizi'ni 'En Etkili' modda başlatın.\n"
            "3) Kılavuzu açarak özellikleri keşfedin."
        )
        ttk.Label(frm, text=desc, justify="left", wraplength=520).pack(anchor="w")

        btns = ttk.Frame(frm)
        btns.pack(fill="x", pady=(12, 0))

        def go_open():
            try:
                if hasattr(self, 'on_open_excel'):
                    self.on_open_excel()
                elif hasattr(self, 'on_load_excel'):
                    self.on_load_excel()
            except Exception:
                messagebox.showinfo("Bilgi", "Dosya açma eylemi bu sürümde mevcut değil.")

        def go_analyze():
            try:
                # En etkili modu işaretle ve analiz akışını başlat
                if hasattr(self, 'var_most_effective'):
                    self.var_most_effective.set(True)
                if hasattr(self, '_on_toggle_most_effective'):
                    self._on_toggle_most_effective()
                if hasattr(self, 'on_analyze_customers'):
                    self.on_analyze_customers()
            except Exception:
                messagebox.showinfo("Bilgi", "Analiz eylemi bu sürümde mevcut değil.")

        def go_guide():
            try:
                self._open_user_guide()
            except Exception:
                pass

        def go_simple_on():
            self._set_simple_mode(True)

        ttk.Button(btns, text="Excel/CSV Yükle", command=go_open, style="Primary.TButton").pack(side="left")
        ttk.Button(btns, text="En Etkili Analizi Başlat", command=go_analyze).pack(side="left", padx=(8,0))
        ttk.Button(btns, text="Kılavuzu Aç", command=go_guide).pack(side="left", padx=(8,0))
        ttk.Button(btns, text="Basit Modu Aç", command=go_simple_on).pack(side="right")

        ttk.Frame(frm).pack(fill="both", expand=True)
        ttk.Button(frm, text="Kapat", command=win.destroy).pack(anchor="e", pady=(8,0))

    def _apply_tree_zebra(self):
        if not hasattr(self, 'tree') or not hasattr(self, 'tree_results'):
            return
        try:
            for i, iid in enumerate(self.tree.get_children()):
                tag = 'zebra1' if i % 2 == 0 else 'zebra2'
                self.tree.tag_configure('zebra1', background=self.palette_corp['zebra1'])
                self.tree.tag_configure('zebra2', background=self.palette_corp['zebra2'])
                self.tree.item(iid, tags=(tag,))
            for i, iid in enumerate(self.tree_results.get_children()):
                tag = 'zebra1' if i % 2 == 0 else 'zebra2'
                self.tree_results.tag_configure('zebra1', background=self.palette_corp['zebra1'])
                self.tree_results.tag_configure('zebra2', background=self.palette_corp['zebra2'])
                self.tree_results.item(iid, tags=(tag,))
        except tk.TclError:
            pass

    def _init_button_hover(self):
        # ttk stil üzerinden yapılacak; ek olarak cursor değişimi
        for b in self._all_buttons:
            b.bind("<Enter>", lambda e, w=b: self._on_button_hover(w))
            b.bind("<Leave>", lambda e, w=b: self._on_button_leave(w))

    def _on_button_hover(self, btn: ttk.Button):
        if not getattr(self, 'animations_enabled', True):
            return
        pal = getattr(self, 'palette_dark', None) if getattr(self, 'dark_mode', False) else getattr(self, 'palette_light', None)
        if not isinstance(pal, dict):
            pal = {'accent_hover': '#6aa8f0', 'text': '#ffffff', 'border': '#3a3a3a'}
        try:
            btn.configure(cursor="hand2")
            # Geçici stil (örn. highlight)
            self.style.configure("Hover.TButton", background=pal.get("accent_hover", "#6aa8f0"), foreground=pal.get("text", "#ffffff"), bordercolor=pal.get("border", "#3a3a3a"))
            btn.configure(style="Hover.TButton")
        except tk.TclError:
            pass

    def _on_button_leave(self, btn: ttk.Button):
        try:
            btn.configure(cursor="")
            # Accent buton ise geri dön, değilse varsayılan TButton
            if btn is getattr(self, 'btn_analyze', None):
                btn.configure(style="Accent.TButton")
            else:
                btn.configure(style="TButton")
        except tk.TclError:
            pass

    # Settings persistence
    def _load_settings(self) -> dict:
        try:
            if self.settings_path.exists():
                return json.loads(self.settings_path.read_text(encoding="utf-8"))
        except (OSError, json.JSONDecodeError):
            pass
        return {}

    def _save_settings(self) -> None:
        data = {
            "dark_mode": self.dark_mode,
            "corporate_mode": self.corporate_mode,
            "animations": self.animations_enabled,
            "simple_mode": bool(getattr(self, 'simple_mode', False)),
            "last_dir": self.last_dir,
            "api_keys": self.api_keys,
            # Kullanıcı davranış ayarları (varsa) içinden bazılarını kaydet
            "open_onedrive_web": (self.settings or {}).get("open_onedrive_web", True) if isinstance(self.settings, dict) else True,
            "onedrive_subfolder": (self.settings or {}).get("onedrive_subfolder") if isinstance(self.settings, dict) else None,
            "open_web_prefer": (self.settings or {}).get("open_web_prefer") if isinstance(self.settings, dict) else None,
            "output_name_template_youtube": (self.settings or {}).get("output_name_template_youtube") if isinstance(self.settings, dict) else None,
            "docx_logo_path": (self.settings or {}).get("docx_logo_path") if isinstance(self.settings, dict) else None,
            "docx_logo_width_in": (self.settings or {}).get("docx_logo_width_in") if isinstance(self.settings, dict) else None,
            "warn_invalid_logo_path": bool((self.settings or {}).get("warn_invalid_logo_path", False)) if isinstance(self.settings, dict) else False,
            "docx_thumb_timeout": (self.settings or {}).get("docx_thumb_timeout") if isinstance(self.settings, dict) else None,
            "docx_thumb_min_bytes": (self.settings or {}).get("docx_thumb_min_bytes") if isinstance(self.settings, dict) else None,
            "yt_show_browser_default": bool((self.settings or {}).get("yt_show_browser_default", False)) if isinstance(self.settings, dict) else False,
            # YouTube menü/davranış tercihleri
            "yt_open_search": bool((self.settings or {}).get("yt_open_search", False)) if isinstance(self.settings, dict) else False,
            "yt_global_top": bool((self.settings or {}).get("yt_global_top", True)) if isinstance(self.settings, dict) else True,
            "yt_autoplay": bool((self.settings or {}).get("yt_autoplay", False)) if isinstance(self.settings, dict) else False,
            "yt_show_browser": bool((self.settings or {}).get("yt_show_browser", False)) if isinstance(self.settings, dict) else False,
            "yt_mute": bool((self.settings or {}).get("yt_mute", True)) if isinstance(self.settings, dict) else True,
            # YouTube sayısal ayarlar
            "yt_max_per_keyword": int((self.settings or {}).get("yt_max_per_keyword", 35) or 35),
            "yt_speed": (self.settings or {}).get("yt_speed", "16") if isinstance(self.settings, dict) else "16",
            "yt_secs_per": int((self.settings or {}).get("yt_secs_per", 6) or 6),
            "yt_no_per_cap": bool((self.settings or {}).get("yt_no_per_cap", False)) if isinstance(self.settings, dict) else False,
            "yt_secs_cap": (self.settings or {}).get("yt_secs_cap") if isinstance(self.settings, dict) else None,
            "yt_total_cap_min": (self.settings or {}).get("yt_total_cap_min") if isinstance(self.settings, dict) else None,
            "yt_no_total_cap": bool((self.settings or {}).get("yt_no_total_cap", False)) if isinstance(self.settings, dict) else False,
            "yt_type_speed": (self.settings or {}).get("yt_type_speed", "Orta") if isinstance(self.settings, dict) else "Orta",
            "show_onboarding": (self.settings or {}).get("show_onboarding", True) if isinstance(self.settings, dict) else True,
            # Arama debounce ayarı
            "search_debounce_ms": int(getattr(self, 'search_debounce_ms', 250) or 250),
            # Arama kapsamı
            "search_columns": sorted(list(getattr(self, 'search_columns', []) or [])),
            # Kolaylık ayarları
            "window_geometry": None,
            "recent_files": list(getattr(self, 'recent_files', []) or []),
        }
        # Geometriyi güvenli al (bazı platformlarda TclError atabilir)
        try:
            data["window_geometry"] = str(self.geometry())
        except Exception:
            data["window_geometry"] = (self.settings or {}).get("window_geometry") if isinstance(self.settings, dict) else None
        try:
            self.settings_path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
        except OSError:
            pass

    def _default_settings(self) -> dict:
        """Uygulama için fabrika varsayılanı ayarları döndürür."""
        return {
            # Davranış/tema
            "dark_mode": False,
            "corporate_mode": False,
            "animations": True,
            "simple_mode": False,
            # OneDrive/web
            "open_onedrive_web": True,
            "onedrive_subfolder": None,
            "open_web_prefer": "docx",
            # Çıktı adlandırma
            "output_name_template_youtube": "youtube_summary_{timestamp}",
            # DOCX
            "docx_logo_path": None,
            "docx_logo_width_in": 1.4,
            "warn_invalid_logo_path": False,
            "docx_thumb_timeout": 8,
            "docx_thumb_min_bytes": 5000,
            "docx_thumb_retries": 1,
            "docx_thumb_user_agent": (
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                "AppleWebKit/537.36 (KHTML, like Gecko) "
                "Chrome/118.0 Safari/537.36"
            ),
            # YouTube davranış
            "yt_open_search": False,
            "yt_global_top": True,
            "yt_autoplay": False,
            "yt_show_browser": False,
            "yt_mute": True,
            "yt_type_speed": "Orta",
            # YouTube sayısal
            "yt_max_per_keyword": 35,
            "yt_speed": "16",
            "yt_secs_per": 6,
            "yt_no_per_cap": False,
            "yt_secs_cap": None,
            "yt_total_cap_min": None,
            "yt_no_total_cap": False,
            # Onboarding
            "show_onboarding": True,
            # Arama
            "search_debounce_ms": 250,
            "search_columns": [],
        }

    def _reset_settings_to_defaults(self) -> None:
        """Ayarları fabrika varsayılanlarına sıfırlar ve UI'yi günceller."""
        # Sıfırlama öncesi anlık görüntüyü sakla
        try:
            self._capture_settings_snapshot()
        except Exception:
            pass
        try:
            if not messagebox.askyesno("Onay", "Tüm ayarları varsayılanlara döndürmek istediğinize emin misiniz?\nBu işlem kullanıcı tercihlerini sıfırlar." ):
                return
        except Exception:
            pass

        defaults = self._default_settings()
        # Bellek durumunu güncelle (uygulama nitelikleri)
        try:
            self.dark_mode = bool(defaults.get("dark_mode", False))
            self.corporate_mode = bool(defaults.get("corporate_mode", False))
            self.animations_enabled = bool(defaults.get("animations", True))
            setattr(self, 'simple_mode', bool(defaults.get("simple_mode", False)))
        except Exception:
            pass

        # settings sözlüğünü güncelle
        try:
            if not isinstance(self.settings, dict):
                self.settings = {}
            # API anahtarlarını koru
            api_keys_keep = getattr(self, 'api_keys', {})
            self.settings.clear()
            self.settings.update(defaults)
            # api_keys uygulama seviyesinde tutuluyor, _save_settings zaten self.api_keys'i yazar
            if not isinstance(api_keys_keep, dict):
                api_keys_keep = {}
            self.api_keys = api_keys_keep
        except Exception:
            pass

        # Menü/tema değişkenlerini yansıt
        try:
            if hasattr(self, 'var_menu_dark'):
                self.var_menu_dark.set(self.dark_mode)
            if hasattr(self, 'var_menu_corp'):
                self.var_menu_corp.set(self.corporate_mode)
            if hasattr(self, 'var_menu_anim'):
                self.var_menu_anim.set(self.animations_enabled)
            if hasattr(self, 'var_menu_simple'):
                _simple_val = bool(getattr(self, 'simple_mode', False))
                self.var_menu_simple.set(_simple_val)
            # Tema/stil uygula
            try:
                self._set_dark_mode(self.dark_mode)
                self._set_corporate_mode(self.corporate_mode)
            except Exception:
                pass
        except Exception:
            pass

        # YouTube davranış değişkenleri
        try:
            for attr, key in (
                ('var_yt_open_search', 'yt_open_search'),
                ('var_yt_global_top', 'yt_global_top'),
                ('var_yt_autoplay', 'yt_autoplay'),
                ('var_yt_show_browser', 'yt_show_browser'),
                ('var_yt_mute', 'yt_mute'),
            ):
                if hasattr(self, attr):
                    getattr(self, attr).set(bool(defaults.get(key)))
        except Exception:
            pass

        # YouTube sayısal widget'lar
        try:
            if hasattr(self, 'ent_yt_max'):
                self.ent_yt_max.delete(0, 'end'); self.ent_yt_max.insert(0, str(defaults.get('yt_max_per_keyword', 35)))
            if hasattr(self, 'var_yt_speed'):
                self.var_yt_speed.set(str(defaults.get('yt_speed', '16')))
            if hasattr(self, 'ent_yt_secs_per'):
                self.ent_yt_secs_per.delete(0, 'end'); self.ent_yt_secs_per.insert(0, str(defaults.get('yt_secs_per', 6)))
            if hasattr(self, 'var_yt_no_per_cap'):
                self.var_yt_no_per_cap.set(bool(defaults.get('yt_no_per_cap', False)))
            if hasattr(self, 'ent_yt_secs_cap'):
                self.ent_yt_secs_cap.delete(0, 'end');
                cap = defaults.get('yt_secs_cap'); self.ent_yt_secs_cap.insert(0, '' if cap is None else str(cap))
            if hasattr(self, 'ent_yt_total_cap_min'):
                self.ent_yt_total_cap_min.delete(0, 'end');
                tmin = defaults.get('yt_total_cap_min'); self.ent_yt_total_cap_min.insert(0, '' if tmin is None else str(tmin))
            if hasattr(self, 'var_yt_no_total_cap'):
                self.var_yt_no_total_cap.set(bool(defaults.get('yt_no_total_cap', False)))
            if hasattr(self, 'cmb_yt_type_speed'):
                try:
                    self.cmb_yt_type_speed.set(str(defaults.get('yt_type_speed', 'Orta')))
                except Exception:
                    pass
        except Exception:
            pass

        # Arama ayarları
        try:
            self.search_debounce_ms = int(defaults.get('search_debounce_ms', 250) or 250)
            setattr(self, 'search_columns', set(defaults.get('search_columns', []) or []))
        except Exception:
            pass

        # Autoplay alt ayarlarının etkinlik durumunu güncelle
        try:
            if hasattr(self, '_on_toggle_autoplay_options'):
                self._on_toggle_autoplay_options()
                # Drag & Drop kur (opsiyonel kütüphane varsa)
                try:
                    self._setup_drag_and_drop()
                except Exception:
                    pass
            if hasattr(self, '_on_toggle_show_browser'):
                self._on_toggle_show_browser()
        except Exception:
            pass

        # Kaydet
        try:
            self._save_settings()
        except Exception:
            pass

        try:
            messagebox.showinfo("Bilgi", "Ayarlar varsayılanlara döndürüldü.")
        except Exception:
            pass

    def _reset_settings_youtube(self) -> None:
        """Yalnızca YouTube ile ilgili ayarları varsayılanlara döndür."""
        # Sıfırlama öncesi anlık görüntüyü sakla
        try:
            self._capture_settings_snapshot()
        except Exception:
            pass
        defaults = self._default_settings()
        try:
            if not isinstance(self.settings, dict):
                self.settings = {}
            for k in [
                'yt_open_search','yt_global_top','yt_autoplay','yt_show_browser','yt_mute','yt_type_speed',
                'yt_max_per_keyword','yt_speed','yt_secs_per','yt_no_per_cap','yt_secs_cap','yt_total_cap_min','yt_no_total_cap'
            ]:
                self.settings[k] = defaults.get(k)
            # Widget'ları yansıt
            try:
                if hasattr(self, 'var_yt_open_search'): self.var_yt_open_search.set(bool(defaults.get('yt_open_search')))
                if hasattr(self, 'var_yt_global_top'): self.var_yt_global_top.set(bool(defaults.get('yt_global_top')))
                if hasattr(self, 'var_yt_autoplay'): self.var_yt_autoplay.set(bool(defaults.get('yt_autoplay')))
                if hasattr(self, 'var_yt_show_browser'): self.var_yt_show_browser.set(bool(defaults.get('yt_show_browser')))
                if hasattr(self, 'var_yt_mute'): self.var_yt_mute.set(bool(defaults.get('yt_mute')))
                if hasattr(self, 'cmb_yt_type_speed'):
                    try:
                        self.cmb_yt_type_speed.set(str(defaults.get('yt_type_speed','Orta')))
                    except Exception:
                        pass
                if hasattr(self, 'ent_yt_max'):
                    self.ent_yt_max.delete(0, 'end'); self.ent_yt_max.insert(0, str(defaults.get('yt_max_per_keyword',35)))
                if hasattr(self, 'var_yt_speed'):
                    self.var_yt_speed.set(str(defaults.get('yt_speed','16')))
                if hasattr(self, 'ent_yt_secs_per'):
                    self.ent_yt_secs_per.delete(0, 'end'); self.ent_yt_secs_per.insert(0, str(defaults.get('yt_secs_per',6)))
                if hasattr(self, 'var_yt_no_per_cap'):
                    self.var_yt_no_per_cap.set(bool(defaults.get('yt_no_per_cap', False)))
                if hasattr(self, 'ent_yt_secs_cap'):
                    self.ent_yt_secs_cap.delete(0, 'end'); cap = defaults.get('yt_secs_cap'); self.ent_yt_secs_cap.insert(0, '' if cap is None else str(cap))
                if hasattr(self, 'ent_yt_total_cap_min'):
                    self.ent_yt_total_cap_min.delete(0, 'end'); tmin = defaults.get('yt_total_cap_min'); self.ent_yt_total_cap_min.insert(0, '' if tmin is None else str(tmin))
                if hasattr(self, 'var_yt_no_total_cap'):
                    self.var_yt_no_total_cap.set(bool(defaults.get('yt_no_total_cap', False)))
            except Exception:
                pass
            # Alt ayarların etkinliğini güncelle
            try:
                if hasattr(self, '_on_toggle_autoplay_options'):
                    self._on_toggle_autoplay_options()
            except Exception:
                pass
            self._save_settings()
            try:
                messagebox.showinfo("Bilgi", "YouTube ayarları varsayılanlara döndürüldü.")
            except Exception:
                pass
        except Exception:
            pass

    def _reset_settings_search_only(self) -> None:
        """Yalnızca arama gecikmesi ve arama kapsamını varsayılanlara döndür."""
        # Sıfırlama öncesi anlık görüntüyü sakla
        try:
            self._capture_settings_snapshot()
        except Exception:
            pass
        defaults = self._default_settings()
        try:
            self.search_debounce_ms = int(defaults.get('search_debounce_ms', 250) or 250)
            setattr(self, 'search_columns', set(defaults.get('search_columns', []) or []))
            if not isinstance(self.settings, dict):
                self.settings = {}
            self.settings['search_debounce_ms'] = self.search_debounce_ms
            self.settings['search_columns'] = []
            self._save_settings()
            try:
                messagebox.showinfo("Bilgi", "Arama ayarları varsayılanlara döndürüldü.")
            except Exception:
                pass
        except Exception:
            pass

    def _reset_settings_docx_only(self) -> None:
        """Yalnızca DOCX/thumbnail ayarlarını varsayılanlara döndür."""
        # Sıfırlama öncesi anlık görüntüyü sakla
        try:
            self._capture_settings_snapshot()
        except Exception:
            pass
        defaults = self._default_settings()
        try:
            if not isinstance(self.settings, dict):
                self.settings = {}
            for k in ['docx_logo_path','docx_logo_width_in','warn_invalid_logo_path','docx_thumb_timeout','docx_thumb_min_bytes','docx_thumb_retries','docx_thumb_user_agent']:
                self.settings[k] = defaults.get(k)
            # Menüdeki logo uyarısı checkbox'ını yansıt
            try:
                if hasattr(self, '_var_warn_logo_menu'):
                    self._var_warn_logo_menu.set(bool(defaults.get('warn_invalid_logo_path', False)))
            except Exception:
                pass
            self._save_settings()
            try:
                messagebox.showinfo("Bilgi", "Rapor/DOCX ayarları varsayılanlara döndürüldü.")
            except Exception:
                pass
        except Exception:
            pass

    def _capture_settings_snapshot(self) -> None:
        """Geçerli ayarların geri alınabilmesi için anlık görüntüsünü alır."""
        try:
            import copy as _copy
            snap = {
                'settings': _copy.deepcopy(self.settings if isinstance(self.settings, dict) else {}),
                'dark_mode': bool(getattr(self, 'dark_mode', False)),
                'corporate_mode': bool(getattr(self, 'corporate_mode', False)),
                'animations_enabled': bool(getattr(self, 'animations_enabled', True)),
                'simple_mode': bool(getattr(self, 'simple_mode', False)),
                'search_debounce_ms': int(getattr(self, 'search_debounce_ms', 250) or 250),
                'search_columns': list(getattr(self, 'search_columns', []) or []),
            }
            self._last_settings_snapshot = snap
        except Exception:
            self._last_settings_snapshot = None

    def _undo_last_reset(self) -> None:
        """Son yapılan sıfırlamayı geri alır (mevcut oturum için)."""
        snap = getattr(self, '_last_settings_snapshot', None)
        if not isinstance(snap, dict):
            try:
                messagebox.showinfo("Bilgi", "Geri alınacak bir sıfırlama bulunamadı.")
            except Exception:
                pass
            return
        try:
            # Bellek içi durum
            self.dark_mode = bool(snap.get('dark_mode', False))
            self.corporate_mode = bool(snap.get('corporate_mode', False))
            self.animations_enabled = bool(snap.get('animations_enabled', True))
            setattr(self, 'simple_mode', bool(snap.get('simple_mode', False)))
            self.search_debounce_ms = int(snap.get('search_debounce_ms', 250) or 250)
            setattr(self, 'search_columns', set(snap.get('search_columns', []) or []))
            # settings sözlüğünü geri döndür
            self.settings = snap.get('settings', {}) or {}
        except Exception:
            pass

        # Menü/tema değişkenlerini yansıt
        try:
            if hasattr(self, 'var_menu_dark'):
                self.var_menu_dark.set(self.dark_mode)
            if hasattr(self, 'var_menu_corp'):
                self.var_menu_corp.set(self.corporate_mode)
            if hasattr(self, 'var_menu_anim'):
                self.var_menu_anim.set(self.animations_enabled)
            if hasattr(self, 'var_menu_simple'):
                _simple_val = bool(getattr(self, 'simple_mode', False))
                self.var_menu_simple.set(_simple_val)
            try:
                self._set_dark_mode(self.dark_mode)
                self._set_corporate_mode(self.corporate_mode)
            except Exception:
                pass
        except Exception:
            pass

        # Logo uyarısı check
        try:
            if hasattr(self, '_var_warn_logo_menu'):
                self._var_warn_logo_menu.set(bool((self.settings or {}).get('warn_invalid_logo_path', False)))
        except Exception:
            pass

        # YouTube tercihlerini UI'ye uygula
        try:
            def _g(k, d=None):
                return (self.settings or {}).get(k, d)
            if hasattr(self, 'var_yt_open_search'): self.var_yt_open_search.set(bool(_g('yt_open_search', False)))
            if hasattr(self, 'var_yt_global_top'): self.var_yt_global_top.set(bool(_g('yt_global_top', True)))
            if hasattr(self, 'var_yt_autoplay'): self.var_yt_autoplay.set(bool(_g('yt_autoplay', False)))
            if hasattr(self, 'var_yt_show_browser'): self.var_yt_show_browser.set(bool(_g('yt_show_browser', False)))
            if hasattr(self, 'var_yt_mute'): self.var_yt_mute.set(bool(_g('yt_mute', True)))
            if hasattr(self, 'cmb_yt_type_speed'):
                try:
                    self.cmb_yt_type_speed.set(str(_g('yt_type_speed','Orta')))
                except Exception:
                    pass
            if hasattr(self, 'ent_yt_max'):
                self.ent_yt_max.delete(0,'end'); self.ent_yt_max.insert(0, str(int(_g('yt_max_per_keyword',35) or 35)))
            if hasattr(self, 'var_yt_speed'):
                self.var_yt_speed.set(str(_g('yt_speed','16')))
            if hasattr(self, 'ent_yt_secs_per'):
                self.ent_yt_secs_per.delete(0,'end'); self.ent_yt_secs_per.insert(0, str(int(_g('yt_secs_per',6) or 6)))
            if hasattr(self, 'var_yt_no_per_cap'):
                self.var_yt_no_per_cap.set(bool(_g('yt_no_per_cap', False)))
            if hasattr(self, 'ent_yt_secs_cap'):
                self.ent_yt_secs_cap.delete(0,'end');
                _cap = _g('yt_secs_cap', None); self.ent_yt_secs_cap.insert(0, '' if _cap is None else str(_cap))
            if hasattr(self, 'ent_yt_total_cap_min'):
                self.ent_yt_total_cap_min.delete(0,'end');
                _tmin = _g('yt_total_cap_min', None); self.ent_yt_total_cap_min.insert(0, '' if _tmin is None else str(_tmin))
            if hasattr(self, 'var_yt_no_total_cap'):
                self.var_yt_no_total_cap.set(bool(_g('yt_no_total_cap', False)))
            if hasattr(self, '_on_toggle_autoplay_options'):
                self._on_toggle_autoplay_options()
            if hasattr(self, '_on_toggle_show_browser'):
                self._on_toggle_show_browser()
        except Exception:
            pass

        # Kaydet ve kullanıcıya bildir
        try:
            self._save_settings()
        except Exception:
            pass
        try:
            messagebox.showinfo("Bilgi", "Son sıfırlama geri alındı.")
        except Exception:
            pass

    def _open_report_settings_dialog(self) -> None:
        win = tk.Toplevel(self)
        win.title("Rapor Ayarları")
        win.transient(self)
        win.grab_set()
        frm = ttk.Frame(win, padding=12)
        frm.grid(row=0, column=0, sticky="nsew")
        win.columnconfigure(0, weight=1)
        win.rowconfigure(0, weight=1)

        # DOCX logo yolu
        ttk.Label(frm, text="Kapak Logosu (DOCX)").grid(row=0, column=0, sticky="w")
        var_logo = tk.StringVar(value=str((self.settings or {}).get("docx_logo_path") or ""))
        ent_logo = ttk.Entry(frm, textvariable=var_logo, width=56)
        ent_logo.grid(row=0, column=1, columnspan=2, sticky="ew", padx=(8,0))

        def on_pick_logo():
            try:
                path = filedialog.askopenfilename(
                    title="Logo Dosyası Seç",
                    filetypes=[
                        ("Resim Dosyaları", "*.png;*.jpg;*.jpeg;*.bmp;*.gif"),
                        ("Tüm Dosyalar", "*.*"),
                    ]
                )
            except Exception:
                path = ""
            if path:
                var_logo.set(path)

        def on_clear_logo():
            var_logo.set("")

        ttk.Button(frm, text="Logo Seç", command=on_pick_logo).grid(row=0, column=3, sticky="w", padx=(8,0))
        ttk.Button(frm, text="Temizle", command=on_clear_logo).grid(row=0, column=4, sticky="w", padx=(6,0))

        # Logo önizleme
        prev_frame = ttk.Frame(frm)
        prev_frame.grid(row=1, column=0, columnspan=5, sticky="w", pady=(8,0))
        ttk.Label(prev_frame, text="Önizleme:").grid(row=0, column=0, sticky="w")
        lbl_prev = ttk.Label(prev_frame, text="(yok)")
        lbl_prev.grid(row=0, column=1, sticky="w", padx=(6,0))

        def _update_preview(path: str) -> None:
            try:
                img = None
                # Önce Pillow ile dene
                try:
                    from PIL import Image, ImageTk  # type: ignore  # pylint: disable=import-error
                    if path and os.path.isfile(path):
                        im = Image.open(path)
                        im.thumbnail((144, 144))
                        img = ImageTk.PhotoImage(im)
                except Exception:
                    img = None
                # Pillow yoksa PNG için tk.PhotoImage dene
                if img is None and path and os.path.isfile(path) and str(path).lower().endswith(".png"):
                    try:
                        img = tk.PhotoImage(file=path)
                    except Exception:
                        img = None
                if img is not None:
                    lbl_prev.configure(image=img, text="")
                    # GC için referansı tut
                    lbl_prev.image = img  # type: ignore[attr-defined]
                else:
                    lbl_prev.configure(image="", text="(yok)")
                    try:
                        delattr(lbl_prev, 'image')
                    except Exception:
                        pass
            except Exception:
                try:
                    lbl_prev.configure(image="", text="(yok)")
                except Exception:
                    pass

        _update_preview(var_logo.get().strip())
        try:
            var_logo.trace_add("write", lambda *_: _update_preview(var_logo.get().strip()))
        except Exception:
            pass

        # Logo boyutu ayarı (inç)
        ttk.Label(frm, text="Logo boyutu (inç)").grid(row=2, column=0, sticky="w", pady=(10,0))
        def _get_default_w() -> float:
            try:
                w = float((self.settings or {}).get("docx_logo_width_in", 1.4) or 1.4)
            except Exception:
                w = 1.4
            return max(0.5, min(3.0, w))
        var_logo_w = tk.StringVar(value=f"{_get_default_w():.2f}")
        ent_logo_w = ttk.Entry(frm, textvariable=var_logo_w, width=8)
        ent_logo_w.grid(row=2, column=1, sticky="w", padx=(8,0), pady=(10,0))

        # Web'de açma tercihi
        ttk.Label(frm, text="Web'de Aç Tercihi").grid(row=3, column=0, sticky="w", pady=(10,0))
        prefer_vals = ("docx", "xlsx")
        var_prefer = tk.StringVar(value=str((self.settings or {}).get("open_web_prefer", "docx") or "docx"))
        cmb_prefer = ttk.Combobox(frm, textvariable=var_prefer, values=prefer_vals, state="readonly", width=16)
        cmb_prefer.grid(row=3, column=1, sticky="w", padx=(8,0), pady=(10,0))

        # YouTube çıktı adı şablonu
        ttk.Label(frm, text="YouTube Çıktı Adı Şablonu").grid(row=4, column=0, sticky="w", pady=(10,0))
        var_tmpl = tk.StringVar(value=str((self.settings or {}).get("output_name_template_youtube") or "youtube_summary_{timestamp}"))
        ent_tmpl = ttk.Entry(frm, textvariable=var_tmpl, width=40)
        ent_tmpl.grid(row=4, column=1, columnspan=3, sticky="ew", padx=(8,0), pady=(10,0))

        # OneDrive alt klasörü (opsiyonel)
        ttk.Label(frm, text="OneDrive Alt Klasör (opsiyonel)").grid(row=5, column=0, sticky="w", pady=(10,0))
        var_od = tk.StringVar(value=str((self.settings or {}).get("onedrive_subfolder") or ""))
        ent_od = ttk.Entry(frm, textvariable=var_od, width=40)
        ent_od.grid(row=5, column=1, columnspan=3, sticky="ew", padx=(8,0), pady=(10,0))

        # Geçersiz logo yolu uyarısı (MessageBox)
        var_warn_logo = tk.BooleanVar(value=bool((self.settings or {}).get("warn_invalid_logo_path", False)))
        ttk.Checkbutton(frm, text="Logo yolu geçersizse uyar (MessageBox)", variable=var_warn_logo).grid(row=6, column=0, columnspan=3, sticky="w", pady=(6,0))

        # Küçük resim indirme ayarları (DOCX)
        ttk.Label(frm, text="Küçük resim zaman aşımı (sn)").grid(row=7, column=0, sticky="w", pady=(10,0))
        def _def_thumb_timeout() -> float:
            try:
                t = float((self.settings or {}).get("docx_thumb_timeout", 8) or 8)
            except Exception:
                t = 8.0
            return max(2.0, min(20.0, t))
        var_th_to = tk.StringVar(value=f"{_def_thumb_timeout():.1f}")
        ent_th_to = ttk.Entry(frm, textvariable=var_th_to, width=8)
        ent_th_to.grid(row=7, column=1, sticky="w", padx=(8,0), pady=(10,0))

        ttk.Label(frm, text="Min küçük resim boyutu (KB)").grid(row=8, column=0, sticky="w", pady=(6,0))
        def _def_thumb_min_kb() -> int:
            try:
                mb = int((self.settings or {}).get("docx_thumb_min_bytes", 5000) or 5000)
            except Exception:
                mb = 5000
            return max(1, mb // 1024)
        var_th_min_kb = tk.StringVar(value=str(_def_thumb_min_kb()))
        ent_th_min_kb = ttk.Entry(frm, textvariable=var_th_min_kb, width=8)
        ent_th_min_kb.grid(row=8, column=1, sticky="w", padx=(8,0), pady=(6,0))

        # Tekrar denemesi (0-3)
        ttk.Label(frm, text="Küçük resim tekrar denemesi").grid(row=9, column=0, sticky="w", pady=(6,0))
        def _def_thumb_retries() -> int:
            try:
                r = int((self.settings or {}).get("docx_thumb_retries", 1) or 1)
            except Exception:
                r = 1
            return max(0, min(3, r))
        var_th_retries = tk.StringVar(value=str(_def_thumb_retries()))
        ent_th_retries = ttk.Entry(frm, textvariable=var_th_retries, width=8)
        ent_th_retries.grid(row=9, column=1, sticky="w", padx=(8,0), pady=(6,0))

        # User-Agent
        ttk.Label(frm, text="Küçük resim User-Agent").grid(row=10, column=0, sticky="w", pady=(6,0))
        def _def_thumb_ua() -> str:
            try:
                ua = (self.settings or {}).get("docx_thumb_user_agent")
            except Exception:
                ua = None
            return str(ua or "")
        var_th_ua = tk.StringVar(value=_def_thumb_ua())
        ent_th_ua = ttk.Entry(frm, textvariable=var_th_ua, width=56)
        ent_th_ua.grid(row=10, column=1, columnspan=3, sticky="ew", padx=(8,0), pady=(6,0))

        btns = ttk.Frame(frm)
        btns.grid(row=11, column=0, columnspan=5, sticky="e", pady=(14,0))

        def on_save():
            if not isinstance(self.settings, dict):
                self.settings = {}
            logo = var_logo.get().strip()
            self.settings["docx_logo_path"] = (logo if logo else None)
            # Logo boyutu
            try:
                w = float(var_logo_w.get().strip())
            except Exception:
                w = 1.4
            if not (0.5 <= w <= 3.0):
                w = min(3.0, max(0.5, w))
            self.settings["docx_logo_width_in"] = w
            prefer = (var_prefer.get() or "docx").lower()
            if prefer not in ("docx", "xlsx"):
                prefer = "docx"
            self.settings["open_web_prefer"] = prefer
            tmpl = var_tmpl.get().strip() or "youtube_summary_{timestamp}"
            self.settings["output_name_template_youtube"] = tmpl
            od = var_od.get().strip()
            self.settings["onedrive_subfolder"] = (od if od else None)
            self.settings["warn_invalid_logo_path"] = bool(var_warn_logo.get())
            # Küçük resim ayarlarını kaydet
            try:
                to = float(var_th_to.get().strip())
            except Exception:
                to = 8.0
            if not (2.0 <= to <= 20.0):
                to = max(2.0, min(20.0, to))
            self.settings["docx_thumb_timeout"] = to
            try:
                kb = int(var_th_min_kb.get().strip())
            except Exception:
                kb = 5
            kb = max(1, min(2048, kb))
            self.settings["docx_thumb_min_bytes"] = kb * 1024
            try:
                rr = int(var_th_retries.get().strip())
            except Exception:
                rr = 1
            rr = max(0, min(3, rr))
            self.settings["docx_thumb_retries"] = rr
            ua_val = (var_th_ua.get() or "").strip()
            self.settings["docx_thumb_user_agent"] = (ua_val if ua_val else None)
            self._save_settings()
            try:
                self.var_status.set("Ayarlar kaydedildi")
                self._log("Rapor ayarları güncellendi")
            except Exception:
                pass
            win.destroy()

        def on_export():
            path = filedialog.asksaveasfilename(title="Ayarları Dışa Aktar", defaultextension=".json", filetypes=[("JSON","*.json")])
            if not path:
                return
            try:
                payload = {}
                if isinstance(self.settings, dict):
                    payload.update(self.settings)
                if isinstance(getattr(self, 'api_keys', None), dict):
                    payload['api_keys'] = self.api_keys
                from pathlib import Path as _P
                _P(path).write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding='utf-8')
                self._log(f"Ayarlar dışa aktarıldı: {path}")
                messagebox.showinfo("Bilgi", "Ayarlar dışa aktarıldı.")
            except Exception as e:
                messagebox.showerror("Hata", f"Dışa aktarma başarısız: {e}")

        def on_import():
            path = filedialog.askopenfilename(title="Ayarları İçeri Aktar", filetypes=[("JSON","*.json")])
            if not path:
                return
            try:
                from pathlib import Path as _P
                data = json.loads(_P(path).read_text(encoding='utf-8'))
                if not isinstance(data, dict):
                    raise ValueError("Geçersiz içerik")
                if 'api_keys' in data and isinstance(data['api_keys'], dict):
                    self.api_keys = data['api_keys']
                if not isinstance(self.settings, dict):
                    self.settings = {}
                for k,v in data.items():
                    if k == 'api_keys':
                        continue
                    self.settings[k] = v
                try:
                    self._apply_imported_settings()
                except Exception:
                    pass
                self._save_settings()
                self._log(f"Ayarlar içeri aktarıldı: {path}")
                messagebox.showinfo("Bilgi", "Ayarlar içeri aktarıldı. Bazı değişiklikler için yeniden başlat gerekebilir.")
            except Exception as e:
                messagebox.showerror("Hata", f"İçeri aktarma başarısız: {e}")

        ttk.Button(btns, text="Kapat", command=win.destroy).grid(row=0, column=0)
        ttk.Button(btns, text="Kaydet", command=on_save, style="Accent.TButton").grid(row=0, column=1, padx=(6,0))
        ttk.Button(btns, text="Dışa Aktar", command=on_export).grid(row=0, column=2, padx=(12,0))
        ttk.Button(btns, text="İçeri Aktar", command=on_import).grid(row=0, column=3, padx=(6,0))

    def _on_close(self) -> None:
        self._stop_spinner()
        self._stop_pulse()
        self._stop_status_cycle()
        self._save_settings()
        self.destroy()

    # API keys dialog
    def _open_api_keys_dialog(self) -> None:
        win = tk.Toplevel(self)
        win.title("API Anahtarları")
        win.transient(self)
        win.grab_set()
        frm = ttk.Frame(win, padding=12)
        frm.grid(row=0, column=0, sticky="nsew")
        win.columnconfigure(0, weight=1)
        win.rowconfigure(0, weight=1)

        desc = (
            "YouTube, Twitter/X ve Google Places için resmi API anahtarlarınızı buraya girin.\n"
            "Not: Anahtarlar sadece bu cihazda, uygulama klasöründeki settings.json içinde saklanır.\n"
            "Güvenlik için paylaşımlı repo veya buluta yüklemeyin."
        )
        ttk.Label(frm, text=desc, wraplength=520, justify="left").grid(row=0, column=0, columnspan=3, sticky="w", pady=(0,8))

        ttk.Label(frm, text="YouTube API Key (YOUTUBE_API_KEY)").grid(row=1, column=0, sticky="w")
        ent_yt = ttk.Entry(frm, width=54)
        ent_yt.grid(row=1, column=1, columnspan=2, sticky="ew", padx=(8,0))
        ent_yt.insert(0, self.api_keys.get("YOUTUBE_API_KEY", ""))

        ttk.Label(frm, text="Twitter/X Bearer (X_BEARER_TOKEN)").grid(row=2, column=0, sticky="w", pady=(8,0))
        ent_tw = ttk.Entry(frm, width=54)
        ent_tw.grid(row=2, column=1, columnspan=2, sticky="ew", padx=(8,0), pady=(8,0))
        ent_tw.insert(0, self.api_keys.get("X_BEARER_TOKEN", self.api_keys.get("TWITTER_BEARER_TOKEN", "")))

        ttk.Label(frm, text="Google Places API Key (GOOGLE_PLACES_API_KEY)").grid(row=3, column=0, sticky="w", pady=(8,0))
        ent_gp = ttk.Entry(frm, width=54)
        ent_gp.grid(row=3, column=1, columnspan=2, sticky="ew", padx=(8,0), pady=(8,0))
        ent_gp.insert(0, self.api_keys.get("GOOGLE_PLACES_API_KEY", ""))

        ttk.Label(frm, text="SERP API Key (SERPAPI_KEY)").grid(row=4, column=0, sticky="w")
        ent_serp = ttk.Entry(frm, width=54)
        ent_serp.grid(row=4, column=1, columnspan=2, sticky="ew", padx=(8,0))
        ent_serp.insert(0, self.api_keys.get("SERPAPI_KEY", ""))

        ttk.Label(frm, text="Bing Search Key (BING_SEARCH_KEY)").grid(row=5, column=0, sticky="w")
        ent_bing = ttk.Entry(frm, width=54)
        ent_bing.grid(row=5, column=1, columnspan=2, sticky="ew", padx=(8,0))
        ent_bing.insert(0, self.api_keys.get("BING_SEARCH_KEY", ""))

        var_env = tk.BooleanVar(value=True)
        ttk.Checkbutton(frm, text="Bu oturum için ortam değişkenlerini de ayarla", variable=var_env).grid(row=6, column=0, columnspan=3, sticky="w", pady=(10,0))

        btns = ttk.Frame(frm)
        btns.grid(row=7, column=0, columnspan=3, sticky="e", pady=(12,0))

        def on_save():
            self.api_keys["YOUTUBE_API_KEY"] = ent_yt.get().strip()
            tw = ent_tw.get().strip()
            if tw:
                self.api_keys["X_BEARER_TOKEN"] = tw
                self.api_keys["TWITTER_BEARER_TOKEN"] = tw
            else:
                self.api_keys.pop("X_BEARER_TOKEN", None)
                self.api_keys.pop("TWITTER_BEARER_TOKEN", None)
            self.api_keys["GOOGLE_PLACES_API_KEY"] = ent_gp.get().strip()
            self.api_keys["SERPAPI_KEY"] = ent_serp.get().strip()
            self.api_keys["BING_SEARCH_KEY"] = ent_bing.get().strip()

            if var_env.get():
                try:
                    for k, v in self.api_keys.items():
                        if isinstance(k, str) and isinstance(v, str) and v:
                            os.environ[k] = v
                except (OSError, ValueError, TypeError):
                    pass
            self._save_settings()
            win.destroy()

        def on_test():
            if requests is None:
                messagebox.showwarning("Bilgi", "requests kütüphanesi bulunamadı, test edilemiyor.")
                return
            out = []
            # YouTube
            ky = ent_yt.get().strip()
            if ky:
                try:
                    r = requests.get(
                        "https://www.googleapis.com/youtube/v3/search",
                        params={"part":"snippet","q":"test","type":"video","maxResults":1,"key":ky},
                        timeout=4,
                    )
                    ok = r.status_code == 200 and 'items' in r.json()
                    out.append(f"YouTube: {'OK' if ok else 'HATA'}")
                except RequestErrors:
                    out.append("YouTube: HATA")
            # SERPAPI
            ky = ent_serp.get().strip()
            if ky:
                try:
                    r = requests.get(
                        "https://serpapi.com/search.json",
                        params={"engine":"google","q":"test","api_key":ky},
                        timeout=4,
                    )
                    ok = r.status_code == 200 and 'search_metadata' in r.json()
                    out.append(f"SERPAPI: {'OK' if ok else 'HATA'}")
                except RequestErrors:
                    out.append("SERPAPI: HATA")
            # Bing
            ky = ent_bing.get().strip()
            if ky:
                try:
                    r = requests.get(
                        "https://api.bing.microsoft.com/v7.0/search",
                        headers={"Ocp-Apim-Subscription-Key": ky},
                        params={"q":"test","count":1},
                        timeout=4,
                    )
                    ok = r.status_code == 200
                    out.append(f"Bing: {'OK' if ok else 'HATA'}")
                except RequestErrors:
                    out.append("Bing: HATA")
            # Places
            ky = ent_gp.get().strip()
            if ky:
                try:
                    r = requests.get(
                        "https://maps.googleapis.com/maps/api/place/textsearch/json",
                        params={"query":"test","key":ky},
                        timeout=4,
                    )
                    ok = r.status_code == 200 and 'results' in r.json()
                    out.append(f"Places: {'OK' if ok else 'HATA'}")
                except RequestErrors:
                    out.append("Places: HATA")
            # X/Twitter
            ky = ent_tw.get().strip()
            if ky:
                try:
                    r = requests.get(
                        "https://api.twitter.com/2/tweets/search/recent",
                        headers={"Authorization": f"Bearer {ky}"},
                        params={"query":"twitter","max_results":10},
                        timeout=4,
                    )
                    ok = r.status_code in (200,401,403)
                    out.append(f"Twitter/X: {'OK' if ok else 'HATA'}")
                except RequestErrors:
                    out.append("Twitter/X: HATA")
            if not out:
                out = ["Test edilecek anahtar yok."]
            messagebox.showinfo("Test Sonucu", "\n".join(out))

        ttk.Button(btns, text="Test Et", command=on_test).grid(row=0, column=0)
        ttk.Button(btns, text="Kapat", command=win.destroy).grid(row=0, column=1)
        ttk.Button(btns, text="Kaydet", command=on_save, style="Accent.TButton").grid(row=0, column=2, padx=(6,0))


def main() -> None:
    # Başlangıç tanılama logu
    try:
        _log_path = Path(__file__).with_name("gui_startup.log")
        _log_path.write_text(f"[START] { datetime.now().isoformat(timespec='seconds') }\n", encoding="utf-8")
    except OSError:
        _log_path = None  # type: ignore
    try:
        print("GUI başlatılıyor...")
        app = ExcelGUI()
        print("GUI oluşturuldu, mainloop'a giriliyor.")
        try:
            app.bind('<F1>', lambda e: app._open_quick_start_dialog())
        except Exception:
            pass
        if _log_path:
            try:
                with _log_path.open("a", encoding="utf-8") as _f:
                    _f.write("[CREATED] App instance\n")
            except OSError:
                pass
        app.mainloop()
    finally:
        try:
            print("GUI sonlandı.")
            if _log_path:
                with _log_path.open("a", encoding="utf-8") as _f:
                    _f.write("[END] mainloop return\n")
        except tk.TclError:
            pass


if __name__ == "__main__":
    main()

# -------------------------------------------------
# Ek Yardımcı Metotlar (Yeni Özellikler) - Dosya Sonuna Eklendi
# -------------------------------------------------
def _dummy_reference():
    """Bu fonksiyon sadece yeni özelliklerin eklenme konumunu işaretlemek için bırakıldı."""
    return None

