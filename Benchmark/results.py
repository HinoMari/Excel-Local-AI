from score import *
import os,subprocess,tempfile,shutil,csv,datetime
os.chdir(root)
def mean(v):
    v=[n for n in v if n is not None]
    return round(st.mean(v),2) if v else None
def peak(v):return round(max(v),2) if v else None
def quant(v,x):
    return round(sorted(v)[max(0,math.ceil(len(v)*x)-1)],2) if v else None
def brief(r):
    return r['answer'].split('Ассистент: ')[-1].split('Завершено в')[0].strip().replace('\r','')
def raw(r):
    return r.get('response',{}).get('choices',[{'message':{}}])[0]['message'].get('content','')
def expected(r):
    v=r['expected']
    if r['kind']=='sort':return chr(65+v[0])+(' по убыванию' if v[1] else ' по возрастанию')
    if r['kind']=='style':return ['Жирный','Курсив','Подчёркнутый','Зачёркнутый','Размер','Шрифт'][v[0]]+' '+str(v[1])
    if r['kind']=='formula':return str(v[0])+' по формуле '+v[1]
    return str(v) if v is not None else 'Пусто'
def classify(r):
    if r['status']=='Успех':return ''
    if r['status']=='Сбой':return 'Связь или тайм-аут'
    if r['status']=='Формат':return 'Формат ответа'
    if r['status']=='Граница':return 'Строгость сравнения'
    if r['status']=='Откат':return 'Проверить отмену'
    if r['kind']!='read':return 'Правки и исполнение'
    if r['area']=='A1':return 'Контекст книги'
    if '|' in raw(r):return 'Интерпретация запроса'
    if r['id'] in [20,21,22,23,24,25,26,30,31,32,33,34,35,36,38,47,48,49,50,52,54,56,81,85,86,87,88,89,90,91,93,96]:return 'Неполная выборка'
    return 'Анализ и расчёт'
gpu=[]
if Path('Logs/gpu.csv').exists():
    for line in Path('Logs/gpu.csv').read_text().splitlines():
        try:
            t,u,b=map(int,line.split(','))
            gpu.append((t/1000,u,b/2**20))
        except ValueError:pass
def generation_rates():
    rates={}
    source=Path.home()/'.lmstudio/server-logs'
    for file in sorted(source.glob('*/*.log'))[-5:]:
        rate=None
        with file.open(encoding='utf8',errors='replace') as lines:
            for line in lines:
                if 'prompt eval time =' in line:rate=None
                if 'eval time =' in line and 'prompt eval' not in line:
                    match=re.search(r'([0-9.]+) tokens per second',line)
                    if match:rate=float(match.group(1))
                if rate is not None and '"id": "chatcmpl-' in line:
                    rates[line.split('"')[3]]=rate
                    rate=None
    return rates
generation=generation_rates()
def enrich(r):
    samples=r['samples']
    r['generation']=generation.get(r.get('response',{}).get('id'))
    cpu=[x[1] for x in samples]
    mem=[x[2] for x in samples]
    ram=[x[4] for x in samples if len(x)>4]
    t=r.get('start_epoch',samples[0][0] if samples else 0)
    readings=[g for g in gpu if t<=g[0]<t+r['elapsed']]
    usage=r.get('response',{}).get('usage',{})
    seconds=r.get('phases',{}).get('http')
    rate=usage.get('completion_tokens',0)/seconds if seconds else None
    r.update(cpu=mean(cpu),cpumax=peak(cpu),ram=peak(mem),excel=peak(ram),gpu=mean([g[1] for g in readings]),gpupeak=peak([g[1] for g in readings]),vram=peak([g[2] for g in readings]),rate=round(rate,2) if rate else None,hung=sum(1 for x in samples if len(x)>4 and x[3])*.5,reason=classify(r))
    return r
stages=['pilot','base','final','repeat1','repeat2']
runs={s:[enrich(r) for r in rows(s)] for s in stages}
intermediate=list(rows('Intermediate/final'))
if intermediate:
    for r in intermediate:
        r['stage']='intermediate'
        enrich(r)
    runs['intermediate']=intermediate
parser_runs=list(rows('Parser/final'))
if parser_runs:
    for r in parser_runs:
        r['stage']='parser'
        enrich(r)
    runs['parser']=parser_runs
allruns=sum(runs.values(),[])
base=runs['base']
final=runs['final']
def ok(data):return sum(r['status']=='Успех' for r in data)
def group(data,c):return [r for r in data if category(r['id'])==c]
def stats(data):
    times=[r['elapsed'] for r in data]
    return [len(data),ok(data),mean(times),round(st.median(times),2) if times else None,quant(times,.95),mean([r['cpu'] for r in data]),peak([r['ram'] for r in data if r['ram']]),sum(r['status']=='Сбой' for r in data)]
def sheet(name,title,columns,widths,values):
    return dict(name=name,title=title,columns=columns.split('|'),widths=widths,rows=values)
labels=dict(parser='До разбора',intermediate='Промежуточная',pilot='Пилот',base='Исходная',final='Итоговая',repeat1='Повтор 1',repeat2='Повтор 2')
summary=sheet('Сводка','Qwen3 4B в Excel 2016. Результаты испытаний','Серия|Запусков|Успешно|Среднее, с|Медиана, с|P95, с|ЦП, %|Пик ОЗУ, ГБ|Сбоев',[18,12,12,13,13,11,11,14,10],[[labels[k]]+stats(v) for k,v in runs.items()])
tests=sheet('Сценарии','Запросы и независимо рассчитанные ответы','№|Категория|Уровень из 5|Строк|Диапазон|Режим|Задание|Эталон',[7,22,12,11,18,16,58,27],[[r['id'],category(r['id']),difficulty(r['id']),r['n'],r['area'],'Анализ' if r['kind']=='read' else 'Правка',r['q'],expected(r)] for r in base])
details=sheet('Запуски','Проверка результата каждой попытки','Серия|№|Статус|Эталон|Ответ в чате|Отмена|Выделение сохранено|Группа ошибки',[15,7,18,24,65,13,15,24],[[labels[r['stage']],r['id'],r['status'],expected(r),brief(r)[:640],{None:'—',True:'Да',False:'Нет'}[r['undo']],'Да' if r['before'][3]==r['after'][3] else 'Нет',r['reason']] for r in allruns])
metrics=[]
for r in allruns:
    ph=r.get('phases',{})
    u=r.get('response',{}).get('usage',{})
    metrics.append([labels[r['stage']],r['id'],r['n'],round(r['opening'],3),round(r['elapsed'],3)]+[round(max(0,ph[k])*1000,1) if k in ph else None for k in ['prepare','http','finish']]+[u.get('prompt_tokens'),u.get('completion_tokens'),r['rate'],r['cpu'],r['cpumax'],r['ram'],r['excel'],r['gpu'],r['gpupeak'],r['vram'],r['hung'],r['generation']])
performance=sheet('Замеры','Длительность и системная нагрузка. Пустая ячейка означает отсутствие замера','Серия|№|Строк|Открытие, с|Всего, с|Подготовка, мс|HTTP, мс|Завершение, мс|Вход, ток.|Выход, ток.|Ток./с с ожиданием|ЦП, %|Пик ЦП, %|Пик ОЗУ, ГБ|Excel, МБ|ГП, %|Пик ГП, %|Видеопамять, МБ|Зависание, с|Генерация, ток./с',[16,7]+[15]*18,metrics)
issues=[]
for a,b in zip(base,final):
    interim=intermediate[a['id']-1] if intermediate else a
    prior=parser_runs[a['id']-1] if parser_runs else interim
    if a['status']==b['status']==interim['status']==prior['status']=='Успех':continue
    status='Прошёл повторно' if b['status']=='Успех' else 'Регрессия' if a['status']=='Успех' else 'Открыт'
    priority='P0' if b['status'] in ['Лишняя правка','Контекст'] else 'P1' if b['status'] not in ['Ограничение','Без правки'] else 'P2'
    if interim['status']=='Лишняя правка':priority='P0'
    issues.append([f"XL-{a['id']:03}",priority,status,b['reason'] or a['reason'] or interim['reason'] or prior['reason'],a['q'],expected(a),brief(a)[:300],interim['status'],prior['status'],brief(b)[:300]])
bugs=sheet('Отклонения','Различия с эталоном. Номер XL соответствует сценарию','Код|Приоритет|Состояние|Область проверки|Запрос для повтора|Эталон|До|Промежуточная|До разбора|После',[12,12,20,24,45,24,38,20,20,38],issues)
changes=sheet('Исправления','Исправления и контрольные проверки','Код|Приоритет|Причина|Изменение|Контроль',[12,12,47,51,43],[
 ['FIX-01','P0','Сортировка отдельного столбца меняла связи в строках.','Проверка полного диапазона и ключа до записи.','40, 43 и принудительный отказ на C1:C13 и G1:G13.'],
 ['FIX-02','P1','Тайм-аут HTTP наступал до окончания ожидания в форме.','Таймер формы завершает запрос до тайм-аута HTTP. Короткие ответы ограничены 96 токенами.','16, 18, 57. Проверка последующей отправки.'],
 ['FIX-03','P1','Модель считала по первым строкам.','Для ряда операций модель выбирает столбцы, Excel вычисляет результат.','29–38, 45–52, 86–91. Остаточные ошибки видны в отклонениях.'],
 ['FIX-04','P1','Разные разделители пар и префикс EXCEL_QUERY мешали выполнению.','Поддержка двух форм записи условий и префикса.','Сверка с серией до разбора и прямым вызовом в Logs/checks.txt.'],
 ['FIX-05','P2','Системный запрос содержал команды без поддержки отмены.','Список команд сокращён, адреса из задания передаются отдельно.','9–18 и 58–66.'],
 ['FIX-06','P2','Проверка стенда сравнивала числа как строки.','Числовая сортировка и проверка уже выполненного состояния.','Повторная оценка сохранённых снимков 39–44, 60 и 61.']])
tables={'Benchmark_Results.xlsx':[summary,tests,details,performance],'Bug_Tracker.xlsx':[changes,bugs]}
def export():
    import xlsxwriter
    for filename, sheets in tables.items():
        with xlsxwriter.Workbook(filename, {'strings_to_formulas':False,'strings_to_urls':False}) as book:
            title=book.add_format({'bg_color':'#114E40','font_color':'white','bold':True,'font_size':14})
            header=book.add_format({'bg_color':'#D8EDE6','bold':True,'text_wrap':True})
            body=[book.add_format({'text_wrap':True,'valign':'vcenter','bg_color':color}) for color in ('#FFFFFF','#F0F7F5')]
            for spec in sheets:
                sheet=book.add_worksheet(spec['name'])
                sheet.hide_gridlines(2)
                sheet.set_column(0,0,2)
                for col,width in enumerate(spec['widths'],1):
                    sheet.set_column(col,col,width)
                sheet.merge_range(1,1,1,len(spec['columns']),spec['title'],title)
                sheet.set_row(1,26)
                sheet.write(2,1,spec['name'])
                sheet.write_row(4,1,spec['columns'],header)
                sheet.set_row(4,38)
                sheet.freeze_panes(5,2)
                for index,line in enumerate(spec['rows'],5):
                    sheet.write_row(index,1,line,body[index%2])
                    height=max(sum(1+len(t)//max(1,int(width*.85)) for t in str(v).splitlines()) for width,v in zip(spec['widths'],line))
                    sheet.set_row(index,min(400,max(30,height*16+6)))
if __name__=='__main__': export()
