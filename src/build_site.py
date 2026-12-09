import json
import os
D=os.path.dirname(os.path.abspath(__file__))+'/'
sel=json.load(open(D+'data/tenders_sel.json')); pos=json.load(open(D+'data/positions.json'))
cat={'4706986':'arm','4712607':'arm','4702292':'arm','4698994':'arm','4712919':'san','4713508':'san','4712917':'san','4699649':'san','4711645':'san','4708028':'heat','4709231':'heat','4712179':'pipe','4617721':'auto'}
rows=[]
CUTOFF=(12,15)  # подача не раньше 15.12 (её решение 9.12: успеть с тарифом и подписью)
def _ok(dl):
    d,m=dl.split()[0].split('.'); return (int(m),int(d))>=CUTOFF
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
rows=[r for r in rows if _ok(r['dl'])]
M=sum(r['g']=='main' for r in rows); RS=len(rows)-M
data=json.dumps({'R':rows,'X':sel['X']},ensure_ascii=False).replace('</','<\\/')
html=open(D+'site_template.html').read().replace('/*DATA*/null',data).replace('{{M}}',str(M)).replace('{{RS}}',str(RS)).replace('{{X}}',str(len(sel['X']))).replace('{{N}}',str(len(rows)))
P=D+'data/pricing.json'
if os.path.exists(P): html=html.replace('/*PRICING*/null',json.dumps(json.load(open(P)),ensure_ascii=False).replace('</','<\\/'))
open(D+'../index.html','w').write(html)
print('ok',len(rows))
