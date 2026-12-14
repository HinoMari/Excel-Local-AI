import xlsxwriter,datetime
from pathlib import Path
sizes=[12,100,500,1000,5000,10000,50000,100000,500000]
headers='Код Цена Штук Город Статус Скидка День Товар Сумма Дата'.split()
def row(i,n):
    price=(i*37)%997+10 if i<n else 1587
    qty=i%9+1
    return [i,price,qty,['Омск','Москва','Тула'][i%3],['Готов','Ждём'][i%2],i%7,i%90+1,['ручка','БЛОК',' Бумага ','Ручка','клей'][i%5],price*qty,45658+i%90]
if __name__=='__main__':
    Path('TestDocuments').mkdir(exist_ok=True)
    for n in sizes:
        path=Path(f'TestDocuments/{n}.xlsx')
        if path.exists():continue
        w=xlsxwriter.Workbook(str(path),{'constant_memory':True})
        h=w.add_format({'bg_color':'#165A47','font_color':'white','bold':True})
        d=w.add_format({'num_format':'dd.mm.yyyy'})
        s=w.add_worksheet('Заказы')
        s.freeze_panes(1,1)
        s.set_column(0,29,14)
        s.write_row(0,0,headers+(['Поле'+str(i) for i in range(11,31)] if n==500 else []),h)
        for i in range(1,n+1):
            a=row(i,n)
            s.write_row(i,0,a[:9])
            s.write(i,9,a[9],d)
            if n==500:s.write_row(i,10,list(range(i,i+20)))
        if n!=12:
            for j in range(1,10 if n==100 else 3):
                t=w.add_worksheet('Склад'+str(j))
                t.write_row(0,0,['Код','Остаток','Резерв'],h)
                for k in range(1,7):t.write_row(k,0,[k,100*j+k,j+k])
        w.close()
        print(n,flush=True)
