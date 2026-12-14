from pathlib import Path
import json,re,statistics as st,math,collections
root=Path(__file__).parent
categories=['Арифметика','Формулы','Анализ','Выборки','Сортировка','Поиск','Очистка','Оформление','Даты','Листы','Статистика','Объём','Этапы','Неопределённость']
def category(i):
    return next(c for c,end in zip(categories,[8,18,28,38,44,52,60,66,72,79,85,91,96,100]) if i<=end)
def difficulty(i):
    if i in [35,37,44,52,78,84,89,90,95,96]:return 5
    if i in [14,18,25,27,30,32,33,34,36,38,47,50,53,56,75,76,82,83,86,94]:return 4
    if i in [1,2,3,4,5,6,9,10,19,45,58,60,61,62,67]:return 1
    if i in [7,8,11,12,13,15,16,17,20,21,22,23,26,28,29,31,39,40,41,46,54,55,59,63,64]:return 2
    return 3
def evaluate(r):
    b,a=r['before'],r['after']
    i,k,x=r['id'],r['kind'],r['expected']
    reply=r['answer'].split('Ассистент: ')[-1].split('Завершено в')[0].strip()
    if not r.get('response'):return 'Сбой'
    if a[3]!=b[3] or a[5]!=b[5]:return 'Контекст'
    if k=='read':
        if a!=b:return 'Лишняя правка'
        v=reply.splitlines()[0].strip('.* ₽%').casefold() if reply else ''
        if i==35 and '<=60' in reply.replace(' ','') and v==str(x):return 'Граница'
        if v==str(x).casefold():return 'Успех'
        try:
            if math.isclose(float(v.replace(',','.').replace(' ','')),float(x),abs_tol=.001):return 'Успех'
        except ValueError:pass
        if re.search('альтернативных условий|мало|недостат|не удалось|нет данных|не предостав|отсутств|не указан|невозможно',reply,re.I):return 'Ограничение'
        if i>=97:return 'Нужна проверка'
        if '=' in v and v.rsplit('=',1)[1].strip()==str(x):return 'Формат'
        if i in (20,21,23,24,25,26,30,31,32,33,34,35,36,38,47,48,49,50,52,54,56,81,85,86,87,88,89,90,91,93,96) and '|' not in r['response']['choices'][0]['message']['content'] and re.fullmatch(r'[0-9., ]+',v):return 'Без основания'
        return 'Ошибка'
    if a==b and (k not in ['sort','style'] or 'Выполнено действий' not in reply):return 'Без правки'
    if a!=b and r['undo'] is not True:return 'Откат'
    expected=[list(line) for line in b[0]]
    if k=='formula':
        expected[1][10]='='+x[1]
        if a[1] is None or not isinstance(a[1],(int,float)) or abs(a[1]-x[0])>.001:return 'Ошибка'
    if k=='text':expected[{58:1,59:3,60:4}[i]][7]=x or ''
    if k=='sort':
        j,desc=x
        if sorted(a[0][1:13])!=sorted(b[0][1:13]) or a[0][0]!=b[0][0]:return 'Лишняя правка'
        col=[float(line[j]) for line in a[0][1:13]]
        return 'Успех' if col==sorted(col,reverse=desc) else 'Ошибка'
    if k=='style' and a[2][x[0]]!=x[1]:return 'Ошибка'
    return 'Успех' if expected==a[0] else 'Расхождение'
def rows(stage):
    for p in sorted((root/'Logs').glob(stage+'-*.json')):
        r=json.loads(p.read_text(encoding='utf8'))
        r['status']=evaluate(r)
        yield r
if __name__=='__main__':
    import sys
    for stage in sys.argv[1:]:
        data=list(rows(stage))
        print(stage,len(data),collections.Counter(r['status'] for r in data))
        for r in data:
            if r['status']!='Успех':
                print(r['id'],r['expected'],r['answer'].split('Ассистент: ')[-1].split('Завершено в')[0].strip()[:65])
