import time
import pandas as pd
from marketing_analyzer import analyze_customers

rows = [
    {"name": "Orta Tekstil", "industry": "Tekstil", "website": "https://example.com"},
    {"name": "Hızlı Yazılım", "industry": "Yazılım", "website": ""},
]
df = pd.DataFrame(rows)

start = time.time()
reports = analyze_customers(
    df,
    web_analysis=True,
    max_keywords=5,
    max_long_tail=3,
    ai_enrich=False,
    social_analysis=True,
    discover_online=False,
    deep_analysis=True,
    live_providers=True,
    title_search=True,
    most_effective=True,
)
elapsed = time.time() - start

print("rapor_sayisi=", len(reports))
print("sure_saniye=", round(elapsed, 2))
for r in reports:
    ts = (r.deep or {}).get("title_search") or {}
    print(r.name, ts.get("result_count"))
