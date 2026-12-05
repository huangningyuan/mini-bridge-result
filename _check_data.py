from src.match_editor import load_match_data

for mn in [2, 10]:
    data = load_match_data(r'C:\新睿\example', mn)
    print(f'=== match{mn} ===')
    print(f'tables: {len(data["tables"])}')
    for t in data["tables"][:3]:
        print(f'  table {t["table_num"]}: N={t.get("north")} S={t.get("south")} E={t.get("east")} W={t.get("west")} ns_vp={t.get("ns_vp")} ew_vp={t.get("ew_vp")}')
    print(f'personal_stats: {len(data["personal_stats"])}')
    for p in data["personal_stats"][:5]:
        print(f'  {p}')
    print()