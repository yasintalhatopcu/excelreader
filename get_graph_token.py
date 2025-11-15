"""
Device Code akışı ile Microsoft Graph access token alma yardımcı aracı.

Kullanım akışı:
1) Azure Portal > Entra ID > App registrations > New registration
   - Name: ExcelReader Token Helper (örnek)
   - Supported account types: "Accounts in any organizational directory and personal Microsoft accounts"
   - Create
2) Authentication sekmesi > "Allow public client flows" = Yes (Enable)
3) API permissions > Add a permission > Microsoft Graph > Delegated permissions
   - Files.ReadWrite
   - User.Read (varsayılan olabilir)
   - (Kurumsal hesapta) Gerekirse admin consent verin

Sonra bu scripti çalıştırın, istemci (client) ID'yi sorarsa girin. 
Başarılı olunca settings.json içine ms_graph_access_token ve onedrive_open_web=true yazılır.

Notlar:
- Access token tipik olarak ~1 saat geçerlidir. Raporu kaydettikten hemen sonra webde açmak için yeterlidir.
- Token süresi dolarsa bu scripti yeniden çalıştırarak yenileyin. İsterseniz MSAL cache ile otomatik yenileme de ekleyebiliriz.
"""

from __future__ import annotations
import json
import os
import sys
from pathlib import Path

try:
    import msal  # type: ignore
except Exception:
    print("Hata: 'msal' paketi yüklü değil. Lütfen 'pip install msal' ile kurun.")
    sys.exit(1)

APP_DIR = Path(__file__).resolve().parent
SETTINGS_PATH = APP_DIR / "settings.json"
CONFIG_PATH = APP_DIR / "graph_app.json"

DEFAULT_AUTHORITY = "https://login.microsoftonline.com/common"
SCOPES = ["Files.ReadWrite", "offline_access", "User.Read"]


def _load_json(path: Path) -> dict:
    if not path.exists():
        return {}
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except Exception:
        return {}


def _save_json(path: Path, data: dict) -> None:
    path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")


def _ask(prompt: str) -> str:
    try:
        return input(prompt).strip()
    except EOFError:
        return ""


def main() -> int:
    cfg = _load_json(CONFIG_PATH)

    client_id = os.environ.get("MS_GRAPH_CLIENT_ID") or cfg.get("client_id")
    authority = os.environ.get("MS_GRAPH_AUTHORITY") or cfg.get("authority") or DEFAULT_AUTHORITY

    if not client_id:
        client_id = _ask("Azure App Registration Client ID (GUID) girin: ")
        if not client_id:
            print("İptal: Client ID olmadan devam edilemez.")
            return 1
        cfg["client_id"] = client_id
        cfg["authority"] = authority
        _save_json(CONFIG_PATH, cfg)

    print("Device code başlatılıyor...")
    app = msal.PublicClientApplication(client_id=client_id, authority=authority)
    flow = app.initiate_device_flow(scopes=SCOPES)
    if "user_code" not in flow:
        print("Device flow başlatılamadı:", flow)
        return 1

    print("\nLütfen aşağıdaki yönergeleri izleyin:")
    print(flow["message"])  # https://microsoft.com/devicelogin ve kod

    result = app.acquire_token_by_device_flow(flow)
    if "access_token" not in result:
        print("Token alınamadı:", result)
        return 1

    access_token = result["access_token"]
    expires = result.get("expires_in")
    acct = result.get("id_token_claims", {}).get("preferred_username") or result.get("account") or "(bilinmiyor)"

    # settings.json içine yaz
    settings = _load_json(SETTINGS_PATH)
    settings["ms_graph_access_token"] = access_token
    # Uygulama genelinde kullanılan anahtar: open_onedrive_web
    # (Önceki sürümlerde yanlışlıkla 'onedrive_open_web' yazılmıştı)
    settings["open_onedrive_web"] = True
    _save_json(SETTINGS_PATH, settings)

    print("\nBaşarılı! Erişim token'ı settings.json içine yazıldı.")
    print(f"Hesap: {acct}")
    if expires:
        print(f"Geçerlilik (saniye): {expires}")
    print("\nArtık uygulamada rapor üretildiğinde OneDrive web bağlantısı otomatik açılabilir.")
    print("Not: Token süresi dolduğunda bu scripti tekrar çalıştırın.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
