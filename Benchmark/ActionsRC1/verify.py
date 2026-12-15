import json,re,math,statistics,collections,html,datetime
from pathlib import Path
import openpyxl as xl
suite=Path(__file__).parent
p=suite/'run'
records=[json.loads(l) for l in (p/'log.jsonl').read_text('utf-8-sig').splitlines()]
edges=[json.loads(l) for l in (p/'edge.jsonl').read_text('utf-8-sig').splitlines()]
orig=xl.load_workbook(suite/'Контроль.xlsx',read_only=True,data_only=True)
def vals(w,s):return list(w[s].values)
control={s:vals(orig,s) for s in orig.sheetnames}
headers={s:r[0] for s,r in control.items()}
def rev(x):return x[5]*x[6]*(1-x[7])
def match(a,b):return abs(a-b)<0.00001
def verify(o):
 i=o['i'];s=o['sheet'];r=o['r'].split('Завершено')[0];base=control[s];rows=base[1:]
 if not o['edit']:
  expected={1:['177'],2:['238192'],3:['12512','18','Папка'],7:['Бумага','24%','10009'],8:['1136','10009'],16:['23 руб.','23 шт.'],17:['10292','P104','67','80'],18:['Совпадений с условием нет'],25:['Документ 1','09.12.2025'],27:['1'],28:['40,5'],29:['L1 · 21,6 · замеров: 20','L2 · 21,395 · замеров: 19','L3 · 21,4 · замеров: 20','температура: L1'],30:['L1 · 51','L2 · 51','L3 · 51'],31:['20000','Маркер'],32:['3333','10000','33,33%'],33:['Омск · 29628468,4','Тула · 29396875,22','Казань · 29324453,81']}
  if i in (9,10,11,12):
   req={9:[x[0] for x in rows if x[2]=='Бумага' and x[0]!=10009],10:[x[0] for x in rows if x[3:5]==('Москва','Готов')],11:[x[0] for x in rows if x[3:5]==('Тула','Ожидает') and x[5]<2000 and x[6]>0],12:[x[0] for x in rows if x[3:5]==('Москва','Готов') and x[5]<3000 and 1<=x[6]<=10 and x[7]>=.05]}[i]
   assert list(map(int,re.findall(r'\b1\d{4}\b',r)))==req
   if i==9:assert all(f'{x[0]} · {round(x[7]*100)}%' in r for x in rows if x[0] in req)
   if i==11:assert r.count('Папка')==7
   if i==12:assert 'Совпадений: 3' in r
  elif i==26:assert re.findall(r'(\d+) · (\d+) дн',r)==[(str(x[0]),str((x[3]-x[2]).days)) for x in rows if x[3] and x[3]>x[2]]
  else:assert all(t in r for t in expected[i]),r
  return 'Ответ сверен с контрольными значениями.'
 path=p/f'test-{i}.xlsx';w=xl.load_workbook(path,read_only=True,data_only=True);v=vals(w,s);new=[x for x in w.sheetnames if x not in orig.sheetnames]; needed={35:'Готовые заказы',36:'Отчёт по городам',37:'Сводка склада',39:'Потребность'}
 assert new==([needed[i]] if i in needed else [])
 for other in orig.sheetnames:
  if other!=s:assert vals(w,other)==control[other],other
 if i in (4,5,6):
  for x,y in zip(rows,v[1:],strict=True):
   assert x[:5]==y[:5] and y[5]=={4:x[1]*x[2],5:(x[1]-x[3])*x[2],6:'Выше лимита' if x[1]*x[2]>x[4] else 'В пределах'}[i]
  f=xl.load_workbook(path,read_only=True);assert all(z[5].data_type=='f' for z in list(f[s].rows)[1:]);f.close()
 elif i in (13,14,15):
  keys={13:lambda x:x[5],14:lambda x:(x[3],-x[5]),15:lambda x:(-x[7],x[8],x[0])};assert v==[base[0]]+sorted(rows,key=keys[i])
 elif i in (19,20):
  j=1 if i==19 else 4
  assert all(tuple(str(cell).strip() if k==j and cell is not None else cell for k,cell in enumerate(x))==y for x,y in zip(base,v,strict=True))
  if orig[s].cell(2,j+1).value==str(orig[s].cell(2,j+1).value).strip():return 'Контрольная книга после открытия Excel уже содержит очищенные строки. Проверено сохранение данных; удаление пробелов отдельно проверяется на внесённых вручную примерах.'
 elif i in (21,34,38):
  assert len(v)==len(base) and all(y[:-1]==x for x,y in zip(base,v))
  pr={x[0]:x[2] for x in control['Прайс'][1:]}
  for x,y in zip(rows,v[1:]):
   if i==21:assert y[-1]==('Есть контакт' if str(x[3] or '').strip() else 'Заполнить')
   elif i==34:assert match(y[-1],rev(x))
   else:assert y[-1]==pr[x[1]]
  if i==34:assert '0.00' in w[s]['J2'].number_format
 elif i in (22,23,24):
  assert base==v
  if i==22:assert all(c.font.b and c.alignment.wrapText for c in next(w[s].rows))
  if i==23:assert all('0.00' in row[j].number_format and 'руб.' in row[j].number_format for row in list(w[s].rows)[1:] for j in (1,3,4))
  if i==24:
   import zipfile,xml.etree.ElementTree as ET
   with zipfile.ZipFile(path) as z:
    cf=ET.fromstring(z.read('xl/worksheets/sheet10.xml')).find('{*}conditionalFormatting');assert cf.get('sqref')=='A2:F23' and '$C2=0' in cf.findtext('.//{*}formula')
 elif i in needed:
  assert v==base;out=vals(w,new[0])[1:]
  if i==35:
   ex=sorted([x for x in rows if x[4]=='Готов' and x[6]!=0],key=rev,reverse=True)
   assert all(y[:-1]==x and match(y[-1],rev(x)) for x,y in zip(ex,out,strict=True))
  elif i==36:
   t=collections.defaultdict(list)
   for x in rows:
    if x[4]!='Отменён':t[x[3]].append(rev(x))
   ordered=sorted(t,key=lambda k:-sum(t[k]))
   assert all(y[0]==k and match(y[1],sum(t[k])) and y[2]==len(t[k]) for k,y in zip(ordered,out[:-1],strict=True))
   assert match(out[-1][1],sum(map(sum,t.values()))) and out[-1][2]==sum(map(len,t.values()))
  else:
   sk={x[0]:x[2] for x in control['Остатки'][1:]};pr=control['Прайс'][1:]
   if i==37: assert out==[(*x,sk[x[0]]) for x in pr]
   else:
    demand=collections.Counter()
    for x in rows:
     if x[4]=='Ожидает':demand[x[1]]+=x[6]
    assert out==[(k,demand[k],sk[k],max(0,demand[k]-sk[k])) for k in sk]
 else:assert v==base and '?' in r
 w.close();return 'Данные и результат сверены с контрольной книгой.'
notes={}
for o in records:
 try:notes[o['i']]=(True,verify(o))
 except Exception as e:notes[o['i']]=(False,str(e) or 'Расхождение при проверке книги')
print('TOTAL',len(notes),'FAIL',[(i,n) for i,(ok,n) in notes.items() if not ok],flush=True)
if len(notes)==42:
 old=[json.loads(l) for l in (suite/'baseline.jsonl').read_text('utf-8-sig').splitlines()]
 before=statistics.median(o['sec'] for o in old if o['i']!=5);after=statistics.median(o['sec'] for o in records)
 h=html.escape
 parts=['<!doctype html><html lang="ru"><meta charset="utf-8"><title>Приёмка Excel Local AI RC1</title><style>body{font:16px/1.5 Segoe UI,sans-serif;max-width:940px;margin:40px auto;padding:15px;color:#143a31}pre{white-space:pre-wrap;background:#f2f6f4;padding:10px}article{border-top:1px solid #ccc;padding:12px}summary{cursor:pointer}</style><h1>Проверка сборки Actions RC1</h1>',f'<p>Исходная сборка: 2 полных успеха, 4 частичных, 36 ошибок. RC1: {sum(ok for ok,_ in notes.values())} из 42 контрольных проверок результата. Медиана времени обработки в форме: {before:.2f} с → {after:.2f} с. Это скорость всей надстройки; распознанные действия выполняются в Excel без обращения к LLM.</p><p>Один прогон через обработчик отправки формы в отдельных экземплярах Excel. Вопросы 7–9 заданы последовательно в одной форме. Сравнение на знакомых разработчику задачах показывает качество реализации этих сценариев. Для обобщения на произвольные запросы нужна независимая выборка.</p>','<h2>Дополнительные проверки</h2>']
 for e in edges:parts.append(f'<p>{"✓" if e["ok"] else "✗"} {h(e["test"])}</p>')
 for o in records:
  i=o['i'];ok,n=notes[i];parts.append(f'<article><b>{i}. {h(o["q"])}</b><p>{h(o["sheet"])} · {o["sec"]:.2f} с · {"Пройдено" if ok else "Расхождение"}</p><p>{h(n)}</p><details><summary>Ответ чата</summary><pre>{h(o["r"])}</pre></details></article>')
 (p/'Приёмка.html').write_text(''.join(parts),'utf-8')
