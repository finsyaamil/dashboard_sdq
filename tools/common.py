import csv,datetime,re,calendar,math
MN=['Jan','Feb','Mar','Apr','Mei','Jun','Jul','Agu','Sep','Okt','Nov','Des']
def num(x):
    if x is None: return None
    if isinstance(x,(int,float)): return float(x)
    t=str(x).strip().replace('\xa0','')
    if t in('','-','–'): return None
    neg=t.startswith('(') and t.endswith(')')
    t=t.strip('()')
    if ',' in t and '.' in t:
        t=t.replace(',','') if t.rfind('.')>t.rfind(',') else t.replace('.','').replace(',','.')
    elif ',' in t: t=t.replace(',','.')
    try: v=float(t)
    except: return None
    return -v if neg else v
def dstr(x):
    if x is None: return None
    if isinstance(x,datetime.datetime): return x.strftime('%Y-%m-%d')
    if isinstance(x,datetime.date): return x.isoformat()
    t=str(x).strip()
    m=re.match(r'^(\d{4}-\d{2}-\d{2})',t)
    return m.group(1) if m else None
def rnd(v): return float(round(v)) if v is not None else 0.0
def rows_csv(path):
    return [list(r) for r in csv.reader(open(path,encoding='utf-8-sig'))]
def rows_xlsx(wb,name):
    out=[];blank=0
    for r in wb[name].iter_rows(values_only=True):
        r=list(r)
        if all(v in(None,'') for v in r):
            blank+=1
            if blank>200: break
            out.append(r); continue
        blank=0; out.append(r)
    while out and all(v in(None,'') for v in out[-1]): out.pop()
    return out
def find_hdr(rows,first):
    for i,r in enumerate(rows):
        if r and str(r[0] or '').strip().startswith(first): return i
    raise KeyError(first)
def table(rows,first):
    i=find_hdr(rows,first); h=[str(c or '').strip() for c in rows[i]]
    return h,rows[i+1:]
def build_omzet(rows,ent):
    h,b=table(rows,'Tanggal'); ix={n:j for j,n in enumerate(h)}
    out=[]
    for r in b:
        d=dstr(r[0]); 
        if not d: continue
        if str(r[ix['Entitas']] or '').strip()!=ent: continue
        g=lambda k: rnd(num(r[ix[k]]))
        out.append(dict(date=d,bruto=g('Pendapatan Bruto'),diskon=g('Diskon'),netto=g('Pendapatan Netto'),cost=g('Cost'),gp=g('GP')))
    return out
def build_saldo(rows):
    h,b=table(rows,'Tanggal'); ix={n:j for j,n in enumerate(h)}
    out=[]
    for r in b:
        d=dstr(r[0])
        if not d: continue
        g=lambda k: rnd(num(r[ix[k]]))
        out.append(dict(date=d,saldoAwal=g('Saldo Awal'),debit=g('Debit'),kredit=g('Kredit'),saldoAkhir=g('Saldo Akhir'),saldoTersedia=g('Saldo Tersedia')))
    return out
def build_cash(rows,saldo):
    h,b=table(rows,'Tanggal'); ix={n:j for j,n in enumerate(h)}
    st={x['date']:x['saldoTersedia'] for x in saldo}
    out=[];seen=set()
    for r in b:
        d=dstr(r[0])
        if not d or d in seen: continue
        seen.add(d)
        g=lambda k: rnd(num(r[ix[k]]))
        out.append(dict(date=d,budgetCashIn=g('Budget'),realCashIn=g('Realisasi'),budgetCashOut=g('Budget1'),realCashOut=g('Realisasi1'),saldoTersedia=st.get(d,0.0)))
    return out
def build_sched_items(rows):
    h,b=table(rows,'Tanggal'); ix={n:j for j,n in enumerate(h)}
    out=[]
    for r in b:
        d=dstr(r[0])
        if not d: continue
        bud=num(r[ix['Budget']]); rea=num(r[ix['Realisasi']])
        out.append(dict(date=d,rincian=str(r[ix['Rincian']] or '').strip(),budget=rnd(bud),realisasi=rnd(rea),has_realisasi=rea is not None,
            month=int(num(r[ix['Month']]) or int(d[5:7])),kelompok=str(r[ix['Kelompok']] or '').strip(),budgetType=str(r[ix['Budget/Non Budget']] or '').strip(),variance=rnd((rea or 0)-(bud or 0))))
    return out
def build_sched(items):
    last=max([x['date'] for x in items if x['has_realisasi']] or [''])
    lm=int(last[5:7]) if last else 0
    lastday=calendar.monthrange(int(last[:4]),lm)[1] if last else 0
    monthly=[]
    for m in range(1,13):
        it=[x for x in items if x['month']==m]
        b=sum(x['budget'] for x in it); r=sum(x['realisasi'] for x in it)
        monthly.append(dict(month=MN[m-1],monthNum=m,budget=b,realisasi=r,count=len(it),countRealized=sum(1 for x in it if x['has_realisasi']),
            isElapsed=m<=lm,is_partial=(m==lm and int(last[8:])<lastday),achievementPct=(r/b*100 if b else 0.0),variance=r-b))
    kel={}
    for x in items:
        k=kel.setdefault(x['kelompok'],dict(kelompok=x['kelompok'],budget=0.0,realisasi=0.0,count=0,variance=0.0))
        k['budget']+=x['budget'];k['realisasi']+=x['realisasi'];k['count']+=1
    for k in kel.values(): k['variance']=k['realisasi']-k['budget']
    kl=sorted(kel.values(),key=lambda k:-k['budget'])
    B=sum(x['budget'] for x in items); R=sum(x['realisasi'] for x in items)
    return dict(items=items,monthly=monthly,kelompok=kl,last_actual_date=last,ytd_budget=B,ytd_realisasi=R,budget_full_year=B,variance_full_year=R-B,achievement_full_year=(R/B*100 if B else 0.0),total_items=len(items),total_realized=sum(1 for x in items if x['has_realisasi']))
def mlabel(x):
    if isinstance(x,(datetime.datetime,datetime.date)): return f'{MN[x.month-1]} {x.year%100:02d}'
    t=str(x or '').strip()
    m=re.match(r'^(\d{4})-(\d{2})-\d{2}',t)
    if m: return f'{MN[int(m.group(2))-1]} {int(m.group(1))%100:02d}'
    return t
def noakun(x):
    if isinstance(x,(datetime.datetime,datetime.date)): return x.strftime('%d.%m.%Y')   # Excel mengubah "01.01.2003" jadi tanggal
    return str(x or '').strip()
def build_lpk(rows):
    hdr=rows[0]; labels=[mlabel(c) for c in hdr]
    cols=[(j,labels[j]) for j in range(6,len(labels)) if labels[j]]
    det=[];sub={}
    for r in rows[1:]:
        r=list(r)+['']*(len(hdr)-len(r))
        if str(r[0] or '').strip():
            det.append((r,))
        elif str(r[4] or '').strip():
            sub[str(r[4]).strip()]={lab:rnd(num(r[j])) for j,lab in cols}
    tle=sub['Total Liabilitas & Ekuitas']
    latest=[lab for j,lab in cols if tle.get(lab,0)!=0][-1]
    full=[lab for j,lab in cols][:[lab for j,lab in cols].index(latest)+1]
    yy=int(latest[-2:]); mo=[f'Des {yy-1:02d}']+[l for l in full if l.endswith(f' {yy:02d}')]
    colj={lab:j for j,lab in cols}
    detail=[]
    for (r,) in det:
        vals={l:rnd(num(r[colj[l]])) for l in mo}
        detail.append(dict(laporanBulanan=str(r[0]).strip(),account1=str(r[1] or '').strip(),account2=str(r[2] or '').strip(),noAkun=noakun(r[3]),namaAkun=str(r[4] or '').strip(),values=vals,latest=rnd(num(r[colj[latest]]))))
    return dict(months=mo,monthsFull=full,latestMonth=latest,detail=detail,subtotals={k:{l:v[l] for l in mo} for k,v in sub.items()},subtotalsFull={k:{l:v[l] for l in full} for k,v in sub.items()})
def build_pnl(rows,order):
    h=[str(c or '').strip() for c in rows[0]]; ix={n:j for j,n in enumerate(h)}
    data={};years=set()
    for r in rows[1:]:
        if not r or r[ix['Rincian']] in(None,''): continue
        m=re.match(r'^\d+_Actual_(.+)$',str(r[ix['Rincian']]).strip())
        d=dstr(r[ix['Tanggal']])
        if not m or not d: continue
        y,mo=int(d[:4]),int(d[5:7]); v=num(r[ix['Total']])
        data.setdefault(f'{y}-{mo}',{})[m.group(1)]=float(round((v or 0.0)*1e6)); years.add(y)
    for k in data:
        for a in order: data[k].setdefault(a['label'],0.0)
    return dict(accountOrder=order,years=sorted(years),data=data)
IDM={'Jan':1,'Feb':2,'Mar':3,'Apr':4,'Mei':5,'Jun':6,'Jul':7,'Agu':8,'Sep':9,'Okt':10,'Nov':11,'Des':12,'Agt':8,'Ags':8,'Oct':10,'Dec':12,'Aug':8,'May':5}
def idate(t):
    t=str(t or '').strip()
    m=re.match(r'^(\d{1,2})[- ]([A-Za-z]{3})[a-z]*[- ](\d{4})$',t)
    if m: return f'{int(m.group(3)):04d}-{IDM[m.group(2).capitalize()]:02d}-{int(m.group(1)):02d}'
    m=re.match(r'^(\d{1,2})[-/](\d{1,2})[-/](\d{4})$',t)
    if m: return f'{int(m.group(3)):04d}-{int(m.group(2)):02d}-{int(m.group(1)):02d}'
    m=re.match(r'^(\d{4})-(\d{2})-(\d{2})',t)
    return t[:10] if m else None
def idnum(t):
    t=str(t if t is not None else '').strip()
    if t in('','-'): return 0.0
    neg=t.startswith('-') or (t.startswith('(') and t.endswith(')'))
    t=t.strip('-()').replace('.','').replace(',','.')
    try: v=float(t)
    except: return 0.0
    return -v if neg else v
def read_ar(path):
    r=list(csv.reader(open(path,encoding='utf-8-sig'))); h=r[0]
    return [dict(zip(h,x)) for x in r[1:] if x and x[0].strip()=='SDI']
def build_ar(rows):
    key=lambda x: idate(x['update_date'])
    dates=sorted({key(x) for x in rows if key(x)})
    latest=dates[-1]
    items=[]
    for x in rows:
        if key(x)!=latest: continue
        items.append(dict(entitas='SDI',sales=x['Nama Sales'].strip(),customer=x['Customer'].strip(),kategori=x['Kategori'].strip(),nominal=idnum(x['sum Outstanding Payment IDR']),
            aging2=x['aging2'].strip(),jenis=x['jenis piutang'].strip() or 'Piutang Baru',ref=x['Remarks'].strip(),eff_date=idate(x['Effective Date']) or '',due_date=idate(x['due_date']) or ''))
    tl={};dr={}
    for d in dates:
        t={'Lama':0,'Baru':0};c={}
        for x in rows:
            if key(x)!=d: continue
            v=idnum(x['sum Outstanding Payment IDR']); j=(x['jenis piutang'].replace('Piutang ','').strip() or 'Baru'); t[j]=t.get(j,0)+v
            c[x['Customer'].strip()]=c.get(x['Customer'].strip(),0)+v
        tl[d]=t; dr[d]=[dict(customer=k,nominal=v) for k,v in sorted(c.items(),key=lambda kv:-kv[1])]
    return latest,items,tl,dr
def build_so(path):
    r=csv.reader(open(path,encoding='utf-8-sig')); h=next(r); ix={n:j for j,n in enumerate(h)}
    L={k:{} for k in('entities','sales','soldto','products','kotas')}
    def idx(k,v):
        d=L[k]
        if v not in d: d[v]=len(d)
        return d[v]
    rows=[]
    for x in r:
        if len(x)<len(h) or not x[ix['year']].strip(): continue
        kota=x[ix['kota']].strip() or '(Tidak diketahui)'
        g=lambda k: num(x[ix[k]]) or 0.0
        rows.append([idx('entities',x[ix['Entity']].strip()),idx('sales',x[ix['Sales']].strip()),idx('soldto',x[ix['Sold_To']].strip()),idx('products',x[ix['Description1']].strip()),
            int(g('year')),int(g('month')),g('bruto'),g('netto'),g('total_cost'),g('gross_profit'),g('qty'),idx('kotas',kota)])
    out={k:list(d) for k,d in L.items()}; out['rows']=rows
    return out
