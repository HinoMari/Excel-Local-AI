import json
from pathlib import Path
from engine import process
from time import monotonic

payload=dict(scope="new-unseen-100",headers=["ID","Город","Цена","Количество","Скидка"],rows=[[i,"Орёл" if i%2 else "Псков",i*11,i%8,(i%5)/100] for i in range(1,101)])
questions=[
("Сколько записей, у которых количество больше 3 и цена больше 170?",lambda r:r[3]>3 and r[2]>170),
("Посчитай строки, где количество не меньше 2, цена меньше 500.",lambda r:r[3]>=2 and r[2]<500),
]
out=[]
for q,condition in questions:
 p=dict(payload,request=q)
 expected=sum(condition(row) for row in payload["rows"])
 start=monotonic();_,answer=process(p)
 ok=f"Совпадений: {expected}" in answer
 out.append(dict(q=q,expected=expected,answer=answer,ok=ok,seconds=round(monotonic()-start,2)))
Path("independent-filters.json").write_text(json.dumps(out,ensure_ascii=False,indent=2),"utf-8")
assert all(r["ok"] for r in out),out
print("Новые числа и условия:",len(out))
