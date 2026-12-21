import json
from pathlib import Path
from engine import process
from planner import make_plan

cases = [
    dict(headers=["ID","Цена","Количество"], rows=[[1,37,8],[2,11,3]], request="Для каждой записи вычисли произведение цены и количества"),
    dict(headers=["ID","Город","Доход","Расход"], rows=[[1,"Псков",103,39],[2,"Псков",97,15],[3,"Омск",51,24]], request='Посчитай сумму разности дохода и расхода отдельно для каждого города.'),
]
results=[]
for i,p in enumerate(cases):
    p["scope"]="independent-"+str(i)
    t,a=process(p)
    ok = ("329" in a) if i==0 else ("146.00" in a and "27.00" in a)
    results.append(dict(request=p["request"],answer=a,ok=ok))
Path("independent-results.json").write_text(json.dumps(results,ensure_ascii=False,indent=2),"utf-8")
assert all(r["ok"] for r in results),results
print("Новые формулировки и числа:",len(results))
