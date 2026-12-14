import ctypes,os
import sys,time,json,threading,psutil,statistics,win32com.client as com,win32process,win32gui
from pathlib import Path
from data import row
stage,folder=sys.argv[1:]
folder=Path(folder)
log=Path('Logs')
log.mkdir(exist_ok=True)
samples=[]
def monitor():
    while True:
        cpu=psutil.cpu_percent(.5)
        samples.append([time.time(),cpu,round(psutil.virtual_memory().used/2**30,3),bool(ctypes.windll.user32.IsHungAppWindow(hwnd)),round(process.memory_info().rss/2**20,1)])
start=time.perf_counter()
app=com.DispatchEx('Excel.Application')
app.DisplayAlerts=False
app.AskToUpdateLinks=False
hwnd=app.Hwnd
process=psutil.Process(win32process.GetWindowThreadProcessId(hwnd)[1])
startup=time.perf_counter()-start
threading.Thread(target=monitor,daemon=True).start()
def run(i,c):
    file=log/f'{stage}-{i:03}.json'
    if file.exists():return
    n,q,expected,kind,area=c
    t=time.perf_counter()
    book=app.Workbooks.Open(str(Path(f'TestDocuments/{n}.xlsx').resolve()),0,True)
    sheet=book.Worksheets(1)
    sheet.Range(area).Select()
    opening=time.perf_counter()-t
    def snapshot():
        return [sheet.Range('A1:K14').Formula,sheet.Range('K2').Value2,[getattr(sheet.Range('A1:C1').Font,x) for x in ('Bold','Italic','Underline','Strikethrough','Size','Name')],app.Selection.Address,sheet.UsedRange.Address,book.Sheets.Count]
    before=snapshot()
    for key in ['payload','response']:(folder/(key+'.json')).unlink(missing_ok=True)
    start_epoch=time.time()
    t=time.perf_counter()
    idx=len(samples)
    answer=app.Run("'Trial.xlam'!Trial",q,kind!='read')
    elapsed=time.perf_counter()-t
    payload=folder/'payload.json'
    response=folder/'response.json'
    phases={}
    if payload.exists() and response.exists():
        phases['http']=response.stat().st_mtime-payload.stat().st_mtime
        phases['finish']=time.time()-response.stat().st_mtime
        phases['prepare']=elapsed-phases['http']-phases['finish']
    after=snapshot()
    undo=None
    if after!=before:
        try:
            app.CommandBars.ExecuteMso('Undo')
            undo=snapshot()==before
        except Exception:undo=False
    result=dict(start_epoch=start_epoch,phases=phases,stage=stage,id=i,n=n,q=q,expected=expected,kind=kind,area=area,answer=answer,opening=opening,startup=startup,elapsed=elapsed,before=before,after=after,undo=undo,samples=samples[idx:])
    for key in ['payload','response']:
        p=folder/(key+'.json')
        if p.exists():result[key]=json.loads(p.read_text(encoding='utf-8-sig'))
    book.Close(False)
    file.with_suffix('.tmp').write_text(json.dumps(result,ensure_ascii=False),encoding='utf8')
    file.with_suffix('.tmp').replace(file)
    print(stage,i,round(elapsed,2),answer[-110:],flush=True)
try:
    app.Workbooks.Open(str(folder/'Trial.xlam'))
    if stage=='pilot' and not (log/'idle.json').exists():
        time.sleep(60)
        (log/'idle.json').write_text(json.dumps(samples))
    cases=json.loads(Path('cases.json').read_text(encoding='utf8'))
    for i,c in enumerate(cases,1):
        if stage=='pilot' and i not in (1,9,19,29,39,45,53,61,73,97):continue
        if stage.startswith('repeat') and i%5!=1:continue
        run(i,c)
finally:
    try:
        app.Run("'Trial.xlam'!CloseTrial")
    finally:
        app.Quit()
