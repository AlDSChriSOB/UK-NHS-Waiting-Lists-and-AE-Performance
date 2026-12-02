from pathlib import Path
from io import BytesIO, StringIO
from zipfile import ZipFile
from collections import Counter
from datetime import datetime
from math import ceil
from urllib.request import urlopen, Request
import argparse,csv,hashlib,html,json,re,statistics,time

def need(ok,msg):
    if not ok: raise ValueError(msg)
def n(v):
    if isinstance(v,(int,float)) and int(v)==v and v>=0: return int(v)
    if isinstance(v,str) and v.strip().isdigit(): return int(v.strip())
    raise ValueError(f'invalid count {v!r}')
def csv_out(fields,rows):
    s=StringIO(newline='');w=csv.writer(s,lineterminator='\n');w.writerow(fields);w.writerows(rows);return s.getvalue()
def uniq(rows,k):
    ks=[k(x) for x in rows];need(len(ks)==len(set(ks)),'duplicate key')
def wb(raw,sheet):
    from openpyxl import load_workbook
    with BytesIO(raw) as b:
        w=load_workbook(b,read_only=True,data_only=True)
        try: return list((w[sheet] if sheet else w.active).values)
        finally: w.close()
def pull(url):
    for i in range(3):
        try:
            with urlopen(Request(url,headers={'User-Agent':'UKNigeria20/1.0'}),timeout=65) as r:
                return r.read()
        except OSError:
            if i==2: raise
            time.sleep(2**i)
def put(f,x):
    f.write_text(x if isinstance(x,str) else json.dumps(x,indent=2,ensure_ascii=False)+'\n',encoding='utf-8')
def nextmon(m):
    y,p=map(int,m.split('-'));return f'{y+int(p==12):04d}-{1 if p==12 else p+1:02d}'
def pred(v,i,h,k):
    if k=='last': return v[i]
    if k=='seasonal': return v[i+h-12]
    if k=='drift12': return v[i]+h*(v[i]-v[i-12])/12
    raise KeyError(k)
def forecast(rows):
    methods=('last','seasonal','drift12');v=[r[1] for r in rows]; ds=[r[0] for r in rows]
    need(all(b==nextmon(a) for a,b in zip(ds,ds[1:])),'months not continuous')
    scores=[];details=[];projections=[]
    for h in (1,3):
        errors={}
        for k in methods:
            sample=[(ds[i],ds[i+h],v[i+h],pred(v,i,h,k)) for i in range(12,len(v)-h) if ds[i+h]>='2022-01']
            errors[k]=[abs(y-p) for o,t,y,p in sample if t<'2025-01']
            need(len(errors[k])>=20,'validation sparse')
        winner=min(methods,key=lambda k:statistics.mean(errors[k]))
        err=sorted(errors[winner]); radius=err[min(len(err)-1,ceil((len(err)+1)*.8)-1)]
        hold={k:[] for k in methods}; band=[]
        for i in range(12,len(v)-h):
            if ds[i+h]<'2025-01': continue
            for k in methods: hold[k].append(abs(v[i+h]-pred(v,i,h,k)))
            p=pred(v,i,h,winner); band.append(abs(p-v[i+h])<=radius)
            details.append((ds[i],ds[i+h],h,int(v[i+h]),winner,round(p),round(max(0,p-radius)),round(p+radius)))
        target=ds[-1]
        for _ in range(h): target=nextmon(target)
        p=pred(v,len(v)-1,h,winner)
        projections.append((ds[-1],target,h,winner,round(p),round(max(0,p-radius)),round(p+radius)))
        scores.append({'horizon_months':h,'selected_using_2022_2024':winner,'holdout_targets':len(band),'holdout_mae':{k:round(statistics.mean(a)) for k,a in hold.items()},'holdout_band_coverage':round(statistics.mean(band),3),'validation_abs_error_radius':round(radius)})
    return scores,details,projections
def nhs(raw):
    d=wb(raw[0],'Full Time Series'); head=next(x for x in d if 'Total waiting (mil) with estimates for missing data' in x); i=head.index('Total waiting (mil) with estimates for missing data')
    def month(v):
        if isinstance(v,datetime): return v.strftime('%Y-%m')
        if isinstance(v,str) and re.fullmatch(r'\*\s*[A-Za-z]{3}-\d{2}',v.strip()):
            return datetime.strptime(v.strip().lstrip('*').strip(),'%b-%y').strftime('%Y-%m')
        return ''
    national=[(month(r[2]),n(r[i])) for r in d if month(r[2])>='2015-01' and isinstance(r[i],(int,float))]
    need(all(1_000_000<=value<=20_000_000 for _,value in national),'unexpected RTT units')
    uniq(national,lambda r:r[0])
    data=wb(raw[1],'Provider'); h=next(r for r in data if r[2]=='Provider Code'); a,b,c=(h.index(x) for x in ('Total number of incomplete pathways','Total within 18 weeks','Total 52 plus weeks')); p={}
    for r in data:
        if r[4]!='C_999' or not re.fullmatch(r'R[A-Z0-9]{2}',str(r[2])): continue
        if not isinstance(r[a],(int,float)): continue
        count,within,weeks=n(r[a]),n(r[b]),n(r[c]); need(0<=weeks<=count-within<=count,'bad RTT numerators')
        need(r[2] not in p,'duplicate provider code'); p[r[2]]=(r[3],count,count-within,weeks)
    aes=list(csv.DictReader(StringIO(raw[2].decode('utf-8-sig'))))
    attend='A&E attendances Type 1'; over='Attendances over 4hrs Type 1'
    actual={}
    for r in aes:
        code=r['Org Code'].strip()
        if not re.fullmatch(r'R[A-Z0-9]{2}',code): continue
        need('SEPTEMBER-2026' in r['Period'],'A&E source month mismatch')
        need(code not in actual,'duplicate A&E org'); denom=n(r[attend]); late=n(r[over]);need(0<=late<=denom,'over 4h exceeds attendances')
        if denom: actual[code]=(denom,late)
    rows=[]
    for k,(name,t,w,long) in p.items():
        x,y=actual.get(k,(None,None));rows.append((k,name,t,w,long,round(100*w/t,2) if t else None,x,y,round(100*y/x,2) if x else None))
    rows.sort(key=lambda r:-r[4]);need(len(p)>100 and len(set(p)&set(actual))>50,'low coverage')
    score,evaluation,proj=forecast(national)
    facts=[f'September 2026: {national[-1][1]:,} incomplete England RTT pathways, including NHS England estimates for missing submissions.',f'{len(p)} trust-code RTT rows; {len(set(p)&set(actual))} have matching Type 1 unbooked emergency attendances. Missing values stay missing.',f'The largest count of pathways over 52 weeks was {rows[0][4]:,} at {rows[0][1]}. This is pressure, not a diagnosis of cause.']
    for s,q in zip(score,proj): facts.append(f"{q[2]}-month {s['selected_using_2022_2024']} forecast for {q[1]}: {q[4]:,}; validation-derived band {q[5]:,}–{q[6]:,}. Held-out MAE {s['holdout_mae'][q[3]]:,} over {s['holdout_targets']} target months.")
    return dict(main=('Trust code|Provider|RTT pathways|Over 18 weeks|Over 52 weeks|Over 18 weeks %|Type 1 A&E attendances|Type 1 over four hours|Type 1 over four hours %'.split('|'),rows),series=('Month|RTT pathways'.split('|'),national),projections=('Origin|Target|Horizon months|Method|Forecast|Lower|Upper'.split('|'),proj),holdout=('Origin|Target|Horizon months|Observed|Method|Forecast|Lower|Upper'.split('|'),evaluation),metrics=score,facts=facts)
def roads(raw):
    with ZipFile(BytesIO(raw[0])) as z:
        files=[x for x in z.namelist() if re.search(r'Data.*Q1_2026.*xlsx$',x,re.I)]
        need(len(files)==1,'workbook ambiguity');d=wb(z.read(files[0]),None)
    qcols={}; main=[]; totals=[]
    for j,x in enumerate(d[0]):
        if not re.fullmatch(r'Q[1-4] 20\d{2}',str(x)) or d[2][j]!='STATE': continue
        q,yr=x.split(); p=yr+q
        if p<'2022Q1': continue
        need(p not in qcols,'duplicate quarter');qcols[p]=j
        block=[]
        for rr in d[3:40]:
            state=rr[j].strip();a,b,c,t,inj,dead,cas,people=map(n,rr[j+1:j+9])
            need(a+b+c==t and inj+dead==cas,f'row mismatch {p}:{state}')
            block.append((p,state,a,b,c,t,inj,dead))
        uniq(block,lambda r:r[1]);need(len(block)==37,'geography gap')
        t=d[40];need(str(t[j]).upper()=='TOTAL','total row changed')
        need(all(sum(r[i] for r in block)==n(t[j+i-1]) for i in range(2,8)),f'national reconciliation failed: {p}')
        totals.append((p,n(t[j+4]),n(t[j+6]))); main.extend(block)
    need(len(qcols)==17 and '2026Q1' in qcols,'quarter coverage changed')
    vehicles=[]
    for j,x in enumerate(d[87]):
        if not re.fullmatch(r'Q[1-4] 20\d{2}',str(x)) or d[88][j]!='TOTAL': continue
        q,yr=x.split(); p=yr+q
        if p not in qcols: continue
        total=n(d[93][j]); values=[(p,str(d[r][j-1]),n(d[r][j])) for r in range(89,93)]
        need(sum(r[2] for r in values)==total,'vehicle totals mismatch')
        vehicles.extend((p,k,v,total,round(100*v/total,2)) for p,k,v in values)
    needs={p for p,k,v,t,s in vehicles};need(needs==set(qcols),'vehicle periods incomplete')
    by={(p,s):t for p,s,a,b,c,t,i,k in main}
    tab=[]
    for p,s,a,b,c,t,inj,dead in main:
        prev=by.get((str(int(p[:4])-1)+p[4:],s))
        tab.append((p,s,t,a,b,c,inj,dead,round(100*dead/t,2) if t>=20 else None, round(100*(t/prev-1),1) if prev and prev>=20 else None))
    tab.sort(key=lambda x:(-int(x[0][:4]),-int(x[0][-1]),-x[2]))
    latest=totals[-1]; yr=next(r for r in totals if r[0]=='2025Q1')
    comm=next(r for r in vehicles if r[0]=='2026Q1' and r[1]=='COMMERCIAL')
    facts=[f'{len(tab)} state-quarter records, 37 jurisdictions, 17 quarters. All published national state-table totals reconcile.',f'{latest[0]}: {latest[1]:,} reported crashes, {100*(latest[1]/yr[1]-1):+.1f}% against the same quarter a year earlier.',f'Commercial vehicles made up {comm[4]:.1f}% of involved vehicles nationally in {comm[0]}. This is a share of involvement, not a risk rate.']
    return dict(main=('Quarter|State/FCT|Crashes|Fatal crashes|Serious crashes|Minor crashes|Injured people|Deaths|Deaths per 100 crashes|YoY crash change %'.split('|'),tab),national=('Quarter|Crashes|Deaths'.split('|'),totals),vehicle=('Quarter|Vehicle use|Vehicle count|Total vehicles|Share %'.split('|'),vehicles),facts=facts,metrics={'state_quarter_rows':len(tab),'vehicle_rows':len(vehicles),'quarters_reconciled':17})
def esc(x):return html.escape(str(x),quote=True)
def table(key, fields, rows):
    tabs=''.join('<th scope="col">'+esc(c)+'</th>' for c in fields)
    body=''.join('<tr>'+''.join('<td>'+esc('Not available' if x is None else x)+'</td>' for x in row)+'</tr>' for row in rows)
    return f'<section><h2>{esc(key.title())}</h2><a href="{key}.csv" download>Download CSV</a><div class="scroll"><table><thead><tr>{tabs}</tr></thead><tbody>{body}</tbody></table></div></section>'
def chart(series):
    if not series:return ''
    pts=[r[1] for r in series];lo=min(pts);hi=max(pts);span=max(1,hi-lo)
    poly=' '.join(f'{40+i*520/(len(pts)-1):.1f},{145-(v-lo)*115/span:.1f}' for i,v in enumerate(pts))
    return f'<section><h2>National totals over time</h2><svg role="img" aria-label="National totals, {series[0][0]} to {series[-1][0]}" viewBox="0 0 600 175"><path d="M40 15v130h520" stroke="#a0b6b0" fill="none"/><polyline points="{poly}" fill="none" stroke="#24664f" stroke-width="3"/><text x="40" y="163">{series[0][0]}</text><text x="510" y="163">{series[-1][0]}</text></svg><p>Range: {min(pts):,} to {max(pts):,}</p></section>'
def render(cfg,a):
    parts=[]
    for k,v in a.items():
        if k not in ('facts','metrics'):
            fields,rows=v; parts.append(table(k,fields,rows))
    cs=chart(a.get('series',a.get('national',([],[])))[1])
    return '''<!doctype html><html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>'''+esc(cfg['title'])+'''</title><style>
*{box-sizing:border-box}body{background:#eef4f0;color:#10312a;font:16px/1.5 system-ui;margin:0}main{max-width:1100px;margin:auto;padding:clamp(1rem,5vw,3rem)}h1{font-size:clamp(2rem,6vw,4rem);line-height:1.08}section{background:white;border:1px solid #d1e3d8;border-radius:12px;padding:1rem;margin:1rem 0}.scroll{overflow:auto;max-height:28rem}table{width:100%;border-collapse:collapse}th,td{text-align:left;white-space:nowrap;border-bottom:1px solid #e0e9e2;padding:.45rem}th{background:white;position:sticky;top:0}a{color:#155b47}svg{max-width:650px;width:100%;display:block}
</style></head><body><main><p>UK &amp; NIGERIA / EVIDENCE IN PRACTICE</p><h1>'''+esc(cfg['title'])+'</h1><p>'+esc(cfg['question'])+'</p><section><h2>Findings</h2><ul>'+''.join('<li>'+esc(f)+'</li>' for f in a['facts'])+'</ul></section>'+cs+''.join(parts)+'<section><h2>Scope and sources</h2><p>'+esc(cfg['limits'])+'</p><p><a href="'+esc(cfg['official'])+'">Official source publication</a> · <a href="evidence.json">Evidence and checksums</a></p></section></main></body></html>'
def reproduce():
    root=Path(__file__).resolve().parent
    c=json.loads((root/'config.json').read_text())
    ap=argparse.ArgumentParser();ap.add_argument('--refresh',action='store_true');ap.add_argument('--test',action='store_true');ap.add_argument('--source-dir',type=Path); args=ap.parse_args()
    p=root/'snapshot.json'
    if args.refresh or args.source_dir:
        data=[(args.source_dir/key).read_bytes() if args.source_dir else pull(url) for key,url in c['urls'].items()]
        output=(nhs if c['kind']=='nhs' else roads)(data)
        meta=[dict(url=url,sha256=hashlib.sha256(raw).hexdigest(),bytes=len(raw)) for url,raw in zip(c['urls'].values(),data)]
        put(p,dict(data=output,sources=meta))
    else:
        s=json.loads(p.read_text());output=s['data'];meta=s['sources']
    for k,v in output.items():
        if k not in ('metrics','facts'):
            fields,record=v; need(record and all(len(r)==len(fields) for r in record),f'invalid rows {k}');put(root/(k+'.csv'),csv_out(fields,record))
    put(root/'evidence.json',dict(metrics=output['metrics'],source_responses=meta,limits=c['limits']))
    put(root/'index.html',render(c,output))
    if args.test:
        need(nextmon('2025-12')=='2026-01','calendar regression')
        if c['kind']=='nhs':
            fields,rows=output['series']; got,ev,pr=forecast(rows);need(got==output['metrics'],'forecast drift'); need(all(r[0]<r[1] for r in ev),'future leakage')
            uniq(output['main'][1],lambda r:r[0])
        else:
            uniq(output['main'][1],lambda r:tuple(r[:2])); a=Counter()
            for r in output['main'][1]:a[r[0]]+=r[2]
            need(dict(a)=={p:t for p,t,d in output['national'][1]},'totals drift')
        print('Output validation passed.')
    print(json.dumps(output['metrics'],ensure_ascii=False))
if __name__=='__main__':reproduce()
