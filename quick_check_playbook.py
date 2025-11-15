import pandas as pd
from marketing_analyzer import analyze_customers

rows = [
    {"name": "Orta Tekstil", "industry": "Tekstil", "website": "https://example.com"},
]
df = pd.DataFrame(rows)

reports = analyze_customers(
    df,
    web_analysis=True,
    max_keywords=5,
    max_long_tail=3,
    ai_enrich=False,
    social_analysis=True,
    discover_online=False,
    deep_analysis=True,
    live_providers=False,
    title_search=False,
    most_effective=False,
    use_yt_playbooks=True,
)

r = reports[0]
offer = (r.deep or {}).get("personalized_offer") if r.deep else None
print("offer_var_mi=", bool(offer))
print("offer:\n", offer)
