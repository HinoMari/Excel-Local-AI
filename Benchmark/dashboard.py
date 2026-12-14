from results import *
import html
def dashboard():
    data=[]
    for r in allruns:
        data.append(dict(id=r['id'],series=labels[r['stage']],group=category(r['id']),level=difficulty(r['id']),n=r['n'],s=r['status'],t=round(r['elapsed'],2),cpu=r['cpu'],q=r['q'],a=brief(r),x=expected(r),raw=raw(r)))
    page=Path('dashboard.html.in').read_text(encoding='utf8')
    Path('Dashboard.html').write_text(page.replace('DATA_HERE',json.dumps(data,ensure_ascii=False).replace('<','\\u003c')),encoding='utf8')
if __name__=='__main__':dashboard()
