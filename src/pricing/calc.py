import json,os,sys
sys.path.insert(0,os.path.dirname(__file__))
from data import T,VAT
from openpyxl import Workbook
from openpyxl.styles import Font,PatternFill,Alignment,Border,Side
OUT=sys.argv[1] if len(sys.argv)>1 else '/tmp/pricing'
os.makedirs(OUT,exist_ok=True)
ST={'ok':'Прайс поставщика','site':'Сайт партнёра','web':'Интернет','est':'Оценка','req':'Нужно запрашивать'}
FILL={'ok':'DCFCE7','site':'DBEAFE','web':'FEF3C7','est':'FEF3C7','req':'FEE2E2'}
MIN_MARK=0.10
summ=[]
for t in T:
    cost=sum(p[1]*p[4] for p in t['pos'])+t['delivery_cost']
    nreq=sum(1 for p in t['pos'] if p[5]=='req'); nest=sum(1 for p in t['pos'] if p[5] in ('est','web'))
    nsite=sum(1 for p in t['pos'] if p[5]=='site'); nok=sum(1 for p in t['pos'] if p[5]=='ok')
    full = nreq==0
    nmc=t['nmc']
    r=dict(no=t['no'],title=t['title'],dl=t['dl'],nmc=nmc,bids=t['bids'],sub=t['sub'],deliv=t['deliv'],flags=t['flags'],cmp=t.get('cmp'),dcost=t['delivery_cost'],drows=[dict(w=x[0],kg=x[1],m3=x[2],how=x[3],c=x[4],src=x[5]) for x in t.get('deliv_rows',[])],
           cost=round(cost),nok=nok,nsite=nsite,nest=nest,nreq=nreq,npos=len(t['pos']),full=full,
           pos=[dict(n=p[0],q=p[1],u=p[2],nmc=round(p[3]*VAT,2) if p[3] else None,c=p[4] or None,s=p[5],src=p[6],m=p[7] if len(p)>7 else '',so=p[8] if len(p)>8 else '',a=p[9] if len(p)>9 else '') for p in t['pos']])
    if full and nmc:
        mn=cost*(1+MIN_MARK); rec=min(max(mn,nmc*0.97),nmc)
        v='go' if cost<nmc*0.85 else ('thin' if cost<nmc else 'no')
        if v=='go' and nest>nok+nsite: v='goest'
        r.update(minp=round(mn),gap=round((nmc-cost)/nmc*100,1),verdict=v)
        if cost<nmc: r.update(rec=round(rec),margin=round(rec-cost),mpct=round((rec-cost)/rec*100,1))
    elif full and t.get('target'):
        rec=cost/(1-t['target']); r.update(verdict='go',rec=round(rec),margin=round(rec-cost),mpct=round(t['target']*100,1))
    else:
        r.update(verdict='wait' if nmc or nok else 'req')
    summ.append(r)
    # xlsx
    wb=Workbook(); ws=wb.active; ws.title='Расчёт'
    b=Font(bold=True); thin=Side(style='thin',color='CCCCCC')
    ws['A1']=f"Просчёт закупки № {t['no']} — {t['title']}"; ws['A1'].font=Font(bold=True,size=14)
    ws['A2']=f"Подача до {t['dl']} · {t['sub']}"; ws['A3']=f"Поставка: {t['deliv']} · Заявки: {t['bids']}"
    ws['A4']=f"НМЦ с НДС: {nmc:,.2f} ₽".replace(',',' ') if nmc else 'НМЦ: не указана'
    hdr=['№','Позиция','Кол-во','Ед.','НМЦ за ед. с НДС','Закупка за ед. с НДС','Закупка итого','Наценка','Цена продажи за ед.','Продажа итого','Где нашли цену','Комментарий','Точно по ТЗ / аналог','Источник','Артикул / модель']
    ws.append([]); ws.append(hdr); h=6
    for c in ws[h]: c.font=b; c.fill=PatternFill('solid',fgColor='E5E7EB'); c.alignment=Alignment(wrap_text=True,vertical='center')
    ws['Q4']='Наценка по умолчанию'; ws['R4']=0.15; ws['R4'].number_format='0%'
    for i,p in enumerate(t['pos'],1):
        rr=h+i
        ws.append([i,p[0],p[1],p[2],round(p[3]*VAT,2) if p[3] else None,p[4] or None,f'=C{rr}*F{rr}','=$R$4',f'=F{rr}*(1+H{rr})',f'=C{rr}*I{rr}',ST[p[5]],p[6]]+list(p[7:10]))
        ws[f'K{rr}'].fill=PatternFill('solid',fgColor=FILL[p[5]]); ws[f'H{rr}'].number_format='0%'
        for col in 'EFGIJ': ws[f'{col}{rr}'].number_format='# ##0.00'
    last=h+len(t['pos'])
    ws.append([]); a=last+2
    ws[f'B{a}']='Доставка из Москвы (лист «Доставка»)' if t.get('deliv_rows') else 'Доставка (оценка)'; ws[f'G{a}']=t['delivery_cost']
    ws[f'B{a+1}']='Итого закупка + доставка'; ws[f'G{a+1}']=f'=SUM(G{h+1}:G{last})+G{a}'; ws[f'B{a+1}'].font=b
    ws[f'B{a+2}']='Итого продажа'; ws[f'J{a+2}']=f'=SUM(J{h+1}:J{last})'; ws[f'B{a+2}'].font=b
    if nmc:
        ws[f'B{a+3}']='НМЦ с НДС'; ws[f'J{a+3}']=nmc
        ws[f'B{a+4}']='Запас до НМЦ, %'; ws[f'J{a+4}']=f'=(J{a+3}-G{a+1})/J{a+3}'; ws[f'J{a+4}'].number_format='0.0%'
    ws[f'B{a+5}']='Маржа, ₽'; ws[f'J{a+5}']=f'=J{a+2}-G{a+1}'
    for rr in range(a,a+6):
        for col in 'GJ':
            if ws[f'{col}{rr}'].number_format=='General': ws[f'{col}{rr}'].number_format='# ##0'
    for col,w in zip('ABCDEFGHIJKLMNO',[5,60,8,7,14,14,14,9,14,15,18,50,16,24,36]): ws.column_dimensions[col].width=w
    for row in ws.iter_rows(min_row=h,max_row=last):
        for c in row[:15]: c.border=Border(top=thin,bottom=thin,left=thin,right=thin); c.alignment=Alignment(wrap_text=True,vertical='top')
    if t.get('deliv_rows'):
        wd=wb.create_sheet('Доставка'); wd.append(['Доставка — отдельно, склад поставщика: Москва. Цены ТК на 10.12.2026, с НДС, проверить перед подачей']); wd['A1'].font=b
        wd.append(['Что везём','Вес, кг','Объём, м³','Перевозчик / способ','Стоимость, ₽','Откуда цифры'])
        for c in wd[2]: c.font=b; c.fill=PatternFill('solid',fgColor='E5E7EB')
        for x in t['deliv_rows']: wd.append(list(x))
        wd.append(['Итого доставка',None,None,None,f'=SUM(E3:E{2+len(t["deliv_rows"])})']); wd.cell(wd.max_row,1).font=b
        for col,w in zip('ABCDEF',[55,10,10,30,14,90]): wd.column_dimensions[col].width=w
        for row in wd.iter_rows(min_row=3): 
            for c in row: c.alignment=Alignment(wrap_text=True,vertical='top')
            row[4].number_format='# ##0'
    ws2=wb.create_sheet('Важно'); 
    for f in t['flags']: ws2.append([f])
    ws2.column_dimensions['A'].width=120
    wb.save(f"{OUT}/{t['no']}_Расчёт_2026-12-09.xlsx")
json.dump(summ,open(f'{OUT}/pricing.json','w'),ensure_ascii=False,indent=1)
for r in summ: print(r['no'],r['verdict'],r['cost'],r.get('nmc'),r.get('rec'),r.get('mpct'),r.get('gap'),f"{r['nok']}/{r['nest']}/{r['nreq']}")
