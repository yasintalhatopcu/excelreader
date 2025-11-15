"""YouTube Selenium yardımcı fonksiyonları.
Bu modül Chrome sürücüsü başlatma ve video listesi üzerinde hızlı autoplay işlemini soyutlar.
"""
from __future__ import annotations

from typing import Callable, Iterable, List, Optional
import time as _t

try:
    from selenium import webdriver  # type: ignore
    from selenium.webdriver.chrome.options import Options as ChromeOptions  # type: ignore
    from selenium.webdriver.common.by import By  # type: ignore
    try:
        from webdriver_manager.chrome import ChromeDriverManager  # type: ignore
        _HAS_WDM = True
    except Exception:  # pragma: no cover
        _HAS_WDM = False
    try:
        from selenium.webdriver.chrome.service import Service as ChromeService  # type: ignore
        _HAS_SERVICE = True
    except Exception:  # pragma: no cover
        _HAS_SERVICE = False
except Exception:  # pragma: no cover
    webdriver = None  # type: ignore
    ChromeOptions = None  # type: ignore
    By = None  # type: ignore
    ChromeService = None  # type: ignore
    _HAS_WDM = False
    _HAS_SERVICE = False


def init_chrome(show_browser: bool = False, *, mute_audio: bool = True) -> webdriver.Chrome | None:
    """Chrome driver başlatır. Başarısız olursa None döner.
    Yeni headless mod (--headless=new) kullanır.
    """
    if webdriver is None or ChromeOptions is None:
        return None
    opts = ChromeOptions()
    if not show_browser:
        opts.add_argument("--headless=new")
    if mute_audio:
        opts.add_argument("--mute-audio")
    opts.add_argument("--disable-gpu")
    opts.add_argument("--disable-notifications")
    opts.add_experimental_option("excludeSwitches", ["enable-automation"])
    opts.add_experimental_option("useAutomationExtension", False)

    try:
        if _HAS_SERVICE:
            service = None
            if _HAS_WDM:
                try:
                    service = ChromeService(ChromeDriverManager().install())  # type: ignore
                except Exception:
                    service = None
            else:
                try:
                    service = ChromeService()  # type: ignore
                except Exception:
                    service = None
            if service is not None:
                driver = webdriver.Chrome(service=service, options=opts)  # type: ignore
            else:
                driver = webdriver.Chrome(options=opts)  # type: ignore
        else:
            driver = webdriver.Chrome(options=opts)  # type: ignore
        driver.set_page_load_timeout(45)
        return driver
    except Exception:
        return None


def autoplay_videos(
    urls: Iterable[str],
    *,
    show_browser: bool,
    secs_per: int,
    speed: float,
    mute: bool,
    max_secs_per: Optional[int],
    total_cap_secs: Optional[int],
    cancel_event,
    progress_set: Callable[[str], None],
    log_fn: Callable[[str], None],
) -> None:
    """Verilen video URL listesini hızlı modda arka arkaya oynatır.
    Her video için hız, sessizlik ve süre kısıtlarını uygular.
    """
    if webdriver is None:
        log_fn("Autoplay için selenium kurulu değil.")
        return
    driver = init_chrome(show_browser, mute_audio=mute)
    if driver is None:
        log_fn("Chrome başlatılamadı (autoplay).")
        return

    session_start = _t.time()
    urls_list: List[str] = [u for u in urls if isinstance(u, str) and u.strip()]
    total_v = len(urls_list)
    idx_v = 0
    for u in urls_list:
        if cancel_event.is_set():
            break
        # Toplam süre sınırı
        if total_cap_secs is not None and (_t.time() - session_start) >= max(5, int(total_cap_secs)):
            try:
                progress_set("Autoplay: toplam süre sınırı doldu")
            except Exception:
                pass
            break
        idx_v += 1
        try:
            progress_set(f"Video {idx_v}/{total_v}")
        except Exception:
            pass
        try:
            driver.get(u)
            # Çerez / izin popup basit kabul denemesi
            try:
                for txt in ("Kabul et", "Accept all", "I agree", "Tümünü kabul et"):
                    els = driver.find_elements(By.XPATH, f"//*[contains(., '{txt}')]")  # type: ignore
                    if els:
                        try:
                            els[0].click()
                            break
                        except Exception:
                            pass
            except Exception:
                pass
            # Hızlandır ve oynat
            try:
                js = (
                    "var v=document.querySelector('video');"
                    f"if(v){{v.muted={'true' if mute else 'false'}; v.playbackRate={str(max(0.25, min(32.0, float(speed))))}; v.play();}}"
                )
                driver.execute_script(js)
            except Exception:
                pass
            # Bekleme
            try:
                wait_s = max(2, int(secs_per))
                if max_secs_per is not None:
                    wait_s = min(wait_s, max(2, int(max_secs_per)))
                waited = 0.0
                while waited < wait_s:
                    if cancel_event.is_set():
                        break
                    _t.sleep(0.2)
                    waited += 0.2
            except Exception:
                pass
        except Exception:
            continue
    try:
        driver.quit()
    except Exception:
        pass

__all__ = ["init_chrome", "autoplay_videos"]
