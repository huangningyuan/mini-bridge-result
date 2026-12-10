import json
with open('data/global_config.json','r',encoding='utf-8') as f: pd = json.load(f).get('recent_projects',[''])[0]

from src.score_summary import _collect_all_match_data
data = _collect_all_match_data(pd)
for mn in sorted(data.keys()):
    d = data[mn]
    for p in d.get('personal_stats',[]):
        if p.get('lead_errors') is None or p.get('lead_total') is None:
            print(f'  match{mn}: {p.get("name")} lead_errors={p.get("lead_errors")} lead_total={p.get("lead_total")}')