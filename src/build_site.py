import json
import os
D=os.path.dirname(os.path.abspath(__file__))+'/'
sel=json.load(open(D+'data/tenders_sel.json')); pos=json.load(open(D+'data/positions.json'))
cat={'4706986':'arm','4712607':'arm','4702292':'arm','4698994':'arm','4712919':'san','4713508':'san','4712917':'san','4699649':'san','4711645':'san','4708028':'heat','4709231':'heat','4712179':'pipe','4617721':'auto'}
rows=[]
import datetime as _dt
_now=_dt.datetime.utcnow()+_dt.timedelta(hours=3)
CUTOFF=(_now.month,_now.day)  # сегодня по МСК: закупки со сроком сегодня остаются
READY_NO={str(t.get('no')) for t in json.load(open(D+'data/ready.json',encoding='utf-8'))}
def _ok(dl):
    p=dl.split()[0].split('.'); d,m=int(p[0]),int(p[1])
    if m<6: return True  # январь–май следующего года
    return (m,d)>=CUTOFF
for g,arr in (('main',sel['T']),('res',sel['T2'])):
    for t in arr:
        r=dict(t); r['g']=g; r['cat']=cat[t['no']]
        r['flags']=[k[1:] for k in t['key'] if k.startswith('!')]
        r['notes']=[k for k in t['key'] if not k.startswith('!')]
        if t['v']=='y': r['flags'].append('Риск заказчика: '+t['vt'].replace('Заказчик с риском: ','').replace('Покупатель — ',''))
        del r['key']
        r['pos']=pos.get(t['no'])
        rows.append(r)
import os
Q=D+'data/tenders_quick.json'
if os.path.exists(Q):
    for t in json.load(open(Q)):
        r=dict(t); r['flags']=[k[1:] for k in t['key'] if k.startswith('!')]; r['notes']=[k for k in t['key'] if not k.startswith('!')]; del r['key']
        r['pos']={'n':t['npos'],'p':[]}; rows.append(r)
rows=[r for r in rows if str(r['no']) in READY_NO or _ok(r['dl'])]  # «Готовы к подаче» и поданные всегда открываются
F223={'4699386','4705157','4707267'}  # 223-ФЗ из расчёта, которых нет в отборе
for r in rows:
    r['fz']='223' if ('223' in (r.get('type') or '') or r['no'] in F223) else 'com'
    free=next((k for k in r['notes']+r['flags'] if 'есплатн' in k),None)
    r['acc']=('free',free) if free else (('t223','Тариф «Партнеры 223‑ФЗ» 21 000 ₽/квартал или 24 000 ₽ за одну закупку (без НДС) + простая ЭП') if r['fz']=='223' else ('tcom','Коммерческий тариф: от 21 000 ₽/квартал (один закупщик) или 42 000 ₽ «Уверенный старт» (без НДС) + простая ЭП'))
    r['winfee']=r.get('winfee')  # плата за победу, если закупка с ней
FZ={r['no']:r['fz'] for r in rows}
for n in F223: FZ[n]='223'
import datetime,json as _j
_MS=['января','февраля','марта','апреля','мая','июня','июля','августа','сентября','октября','ноября','декабря']
_n=datetime.datetime.utcnow()+datetime.timedelta(hours=3)
TODAY='%d %s %d'%(_n.day,_MS[_n.month-1],_n.year)
NR=len([t for t in _j.load(open(D+'data/ready.json',encoding='utf-8')) if not t.get('sent')])
RW='закупка' if NR%10==1 and NR%100!=11 else ('закупки' if 2<=NR%10<=4 and not 11<=NR%100<=14 else 'закупок')
M=sum(r['g']=='main' for r in rows); RS=len(rows)-M
_CLR=(lambda d:d if isinstance(d,list) else d.get('rows',d))(json.load(open(D+'data/checklist.json',encoding='utf-8')))
_dd='%02d.%02d'%(_n.day,_n.month);_mm='.%02d.%d'%(_n.month,_n.year)
K_NEW=sum(1 for r in json.load(open(D+'data/tenders_quick.json',encoding='utf-8')) if str(r.get('found') or '')==_dd)
K_SENT=sum(1 for r in json.load(open(D+'data/ready.json',encoding='utf-8')) if _mm in str(r.get('sent') or ''))
K_CALC=sum(1 for r in _CLR if r['act'] in ('ask','calc'))
K_WAIT=sum(1 for r in _CLR if r['act']=='done')
data=json.dumps({'R':rows,'X':sel['X'],'FZ':FZ},ensure_ascii=False).replace('</','<\\/')
html=open(D+'site_template.html').read().replace('/*DATA*/null',data).replace('{{K_NEW}}',str(K_NEW)).replace('{{K_SENT}}',str(K_SENT)).replace('{{K_CALC}}',str(K_CALC)).replace('{{K_WAIT}}',str(K_WAIT)).replace('{{M}}',str(M)).replace('{{RS}}',str(RS)).replace('{{X}}',str(len(sel['X']))).replace('{{N}}',str(len(rows))).replace('{{DATE}}',TODAY).replace('{{R}}',str(NR)).replace('{{RW}}',RW).replace('/*ALLREG*/[]',json.dumps(json.load(open(D+'data/registry_all.json',encoding='utf-8')),ensure_ascii=False).replace('</','<\\/'))
P=D+'data/pricing.json'
html=html.replace('/*FZ*/{}',json.dumps(FZ))
_CL=(lambda d:d if isinstance(d,list) else d.get('rows',d))(json.load(open(D+'data/checklist.json')))
_G={str(r['no']):r.get('g') for r in json.load(open(D+'data/tenders_quick.json'))}
for _r in _CL: _r['g']=_G.get(str(_r['no']))
html=html.replace('/*CHECKLIST*/[]',json.dumps(_CL,ensure_ascii=False).replace('</','<\\/'))
html=html.replace('/*READY*/[]',json.dumps(json.load(open(D+'data/ready.json')),ensure_ascii=False).replace('</','<\\/'))
if os.path.exists(P):
    _pr=json.load(open(P));_ex=D+'data/pricing_extra.json'
    if os.path.exists(_ex):
        _have={x['no'] for x in _pr};_pr+= [x for x in json.load(open(_ex)) if x['no'] not in _have]
    html=html.replace('/*PRICING*/null',json.dumps(_pr,ensure_ascii=False).replace('</','<\\/'))
DOC=D+'data/docs.json'
html=html.replace('/*DOCS*/{}',json.dumps(json.load(open(DOC)),ensure_ascii=False).replace('</','<\\/') if os.path.exists(DOC) else '{}')
open(D+'../index.html','w').write(html)
print('ok',len(rows))
