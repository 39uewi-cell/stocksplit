from pathlib import Path
from io import BytesIO
from math import ceil
import re, hashlib
import pandas as pd
from fastapi import FastAPI, UploadFile, File, Form, HTTPException
from fastapi.responses import FileResponse, StreamingResponse
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel, Field
from typing import Literal

ROOT = Path(__file__).resolve().parents[1]
DATA = ROOT / 'data'
app = FastAPI(title='StockPilot 재고관리 API')

ALIASES = {
 'id':['product_id','product id','stockcode','sku','상품코드','상품id','제품코드'],
 'name':['product_name','product name','description','상품명','제품명'],
 'date':['date','invoicedate','invoice date','날짜','판매일','일자'],
 'sold':['units_sold','units sold','quantity','sales','판매량','판매수량','수량'],
 'stock':['inventory_level','inventory level','current_stock','stock','현재재고','재고량','현재 재고'],
 'lead':['lead_time','lead time','avg_lead_time','평균리드타임','리드타임','조달기간'],
 'maxlead':['max_lead_time','max lead time','최대리드타임'],
 'invoice':['invoiceno','invoice no'],
 'incoming':['incoming_stock','on_order','발주잔량','입고예정량'],
}
def norm(x): return re.sub(r'[\s_\-]+','',str(x).strip().lower())
def canonical(df):
    keys={norm(c):c for c in df.columns}; out={}
    for dest, opts in ALIASES.items():
        for a in [dest]+opts:
            if norm(a) in keys:
                out[dest]=df[keys[norm(a)]]; break
    return pd.DataFrame(out)
def read_file(raw, name):
    if not raw: raise ValueError('파일이 비어 있습니다.')
    if len(raw)>70*1024*1024: raise ValueError('파일은 70MB 이하로 업로드해 주세요.')
    ext=Path(name).suffix.lower()
    if ext=='.xlsx':
        sheets=pd.read_excel(BytesIO(raw),sheet_name=None, dtype=object)
        sales=next((v for k,v in sheets.items() if norm(k) in ('sales','판매','판매내역','판매데이터')),None)
        inv=next((v for k,v in sheets.items() if norm(k) in ('inventory','재고','재고현황','상품관리')),None)
        return (sales if sales is not None else next(iter(sheets.values()))),inv
    if ext=='.csv':
        for enc in ('utf-8-sig','cp949','latin1'):
            try: return pd.read_csv(BytesIO(raw),encoding=enc,dtype=object),None
            except UnicodeDecodeError: pass
    raise ValueError('CSV 또는 XLSX 파일을 선택해 주세요.')
def num(x):
    v=pd.to_numeric(x,errors='coerce')
    return v

def clean(sales, inv=None):
    s=canonical(sales)
    if not {'id','date','sold'}.issubset(s.columns): raise ValueError('판매 데이터에 상품코드, 날짜, 판매량 열이 필요합니다. (StockCode, InvoiceDate, Quantity도 인식)')
    s=s.dropna(subset=['id']).copy(); s['id']=s.id.astype(str).str.strip(); s=s[s.id!='']
    s['date']=pd.to_datetime(s.date,errors='coerce',format='mixed').dt.normalize()
    s['sold']=num(s.sold)
    if 'invoice' in s: s=s[~s.invoice.astype(str).str.upper().str.startswith('C')]
    s=s[s.date.notna() & s.sold.notna() & (s.sold>=0) & (s.sold<1e10)].copy()
    if s.empty: raise ValueError('유효한 판매 기록이 없습니다.')
    if 'name' not in s: s['name']=s.id
    s['name']=s.name.fillna(s.id).astype(str)
    names=s.sort_values('date').drop_duplicates('id',keep='last').set_index('id').name.to_dict()
    invs={}
    # latest dated stock/lead from integrated sales file (last nonempty value per field)
    for col in ('stock','lead','maxlead','incoming'):
        if col in s:
            vals=s.assign(val=num(s[col])).dropna(subset=['val']).sort_values('date').drop_duplicates('id',keep='last')
            for i,v in zip(vals.id,vals.val):
                if 0<=v<1e10: invs.setdefault(i,{})[col]=float(v)
    if inv is not None:
        t=canonical(inv)
        if 'id' not in t: raise ValueError('재고 파일에 상품코드 열이 필요합니다.')
        t=t.dropna(subset=['id']).copy(); t['id']=t.id.astype(str).str.strip()
        if 'date' in t: t=t.assign(_date=pd.to_datetime(t.date,errors='coerce',format='mixed')).sort_values('_date')
        for _,r in t.iterrows():
            i=r.id
            if 'name' in r and pd.notna(r['name']): names[i]=str(r['name'])
            else: names.setdefault(i,i)
            for k in ('stock','lead','maxlead','incoming'):
                if k in r:
                    v=num(r[k]);
                    if pd.notna(v) and 0<=v<1e10: invs.setdefault(i,{})[k]=float(v)
    daily=s.groupby(['id','date'],sort=True).sold.sum().reset_index()
    return daily,names,invs

class Settings(BaseModel):
    days:int=Field(30,ge=7,le=365)
    target:int=Field(7,ge=1,le=90)
    lead:float=Field(3,gt=0,le=365)
    maxlead:float=Field(5,gt=0,le=365)
    buffer:float=Field(0.2,ge=0,le=1)
    method:Literal['max','std']='max'
    z:float=Field(1.65,ge=0,le=4)
class Override(BaseModel):
    stock:float|None=Field(None,ge=0,le=1e9)
    lead:float|None=Field(None,gt=0,le=365)
    maxlead:float|None=Field(None,gt=0,le=365)
    incoming:float|None=Field(None,ge=0,le=1e9)
class Request(BaseModel):
    dataset:str='demo'
    settings:Settings=Settings()
    overrides:dict[str,Override]={}
CACHE={}
def load_paths(sales,inventory=None):
    raw=sales.read_bytes(); a,b=read_file(raw,sales.name)
    if inventory and inventory.exists(): b,_=read_file(inventory.read_bytes(),inventory.name)
    return clean(a,b)
def get_dataset(key):
    if key=='demo': return CACHE['demo']
    if key=='linked':
        sales=next((DATA/n for n in ('sales.xlsx','sales.csv') if (DATA/n).exists()),None)
        if not sales: raise ValueError('data/sales.xlsx 또는 data/sales.csv 파일을 넣어 주세요.')
        inv=next((DATA/n for n in ('inventory.xlsx','inventory.csv') if (DATA/n).exists()),None)
        stamp=tuple((str(p),p.stat().st_mtime_ns,p.stat().st_size) for p in (sales,inv) if p)
        if CACHE.get('_linkedstamp')!=stamp:
            CACHE['linked']=(load_paths(sales,inv),f'{sales.name}'+(f' + {inv.name}' if inv else ''),'linked'); CACHE['_linkedstamp']=stamp
        return CACHE['linked']
    if key not in CACHE: raise ValueError('업로드 데이터가 없습니다. 파일을 다시 올려주세요.')
    return CACHE[key]

def analyze(data,settings,overrides):
    daily,names,inventory=data
    end=daily.date.max(); start=max(daily.date.min(),end-pd.Timedelta(days=settings.days-1))
    idx=pd.date_range(start,end); dates=[x.strftime('%Y-%m-%d') for x in idx]; n=len(idx)
    selected=daily[(daily.date>=start)&(daily.date<=end)]
    groups={i:g.set_index('date').sold for i,g in selected.groupby('id')}
    rows=[]; series={}; aggregate=[0.0]*n
    for i,name in names.items():
        g=groups.get(i,pd.Series(dtype=float)); vals=g.reindex(idx,fill_value=0).astype(float)
        avg=float(vals.mean()); mx=float(vals.max()); sd=float(vals.std(ddof=0)); total=float(vals.sum())
        p=dict(inventory.get(i,{})); o=overrides.get(i)
        if o: p.update(o.model_dump(exclude_none=True))
        stock=p.get('stock'); incoming=p.get('incoming',0); lead=p.get('lead',settings.lead); ml=max(lead,p.get('maxlead',settings.maxlead)); lead=lead if lead>0 else settings.lead; ml=max(lead,ml)
        ss=ceil(max(0,mx*ml-avg*lead)) if settings.method=='max' else ceil(settings.z*sd*lead**0.5)
        rop=ceil(avg*lead+ss); warning=ceil(rop*(1+settings.buffer)); target=ceil(rop+avg*settings.target)
        position=stock+incoming if stock is not None else None
        status='missing' if position is None else ('urgent' if position<=rop else ('watch' if position<=warning else 'ok'))
        qty=max(0,ceil(target-position)) if status=='urgent' else 0
        series[i]=[round(float(v),2) for v in vals]
        aggregate=[a+b for a,b in zip(aggregate,series[i])]
        rows.append(dict(id=i,name=name,stock=stock,incoming=incoming,position=position,avg=round(avg,3),maximum=round(mx,2),sd=round(sd,3),lead=lead,maxlead=ml,safety=ss,rop=rop,warning=warning,target=target,order=qty,status=status,total=round(total,2),lead_assumed='lead' not in p,maxlead_assumed='maxlead' not in p))
    rows.sort(key=lambda x:({'urgent':0,'watch':1,'missing':2,'ok':3}[x['status']],-x['order'],-x['total'],x['id']))
    counts={s:sum(r['status']==s for r in rows) for s in ('urgent','watch','ok','missing')}
    return dict(products=rows,counts=counts,dates=dates,aggregate=[round(x,2) for x in aggregate],series=series,period_days=n,period_start=dates[0],period_end=dates[-1],total_sales=round(sum(aggregate),2))

def result(req):
    data,name,kind=get_dataset(req.dataset); r=analyze(data,req.settings,req.overrides); r.update(source=name,source_kind=kind,dataset=req.dataset); return r
@app.on_event('startup')
def startup(): CACHE['demo']=(load_paths(DATA/'demo_sales.csv',DATA/'demo_inventory.csv'),'카페 재고 데이터 (가상)','demo')
@app.get('/api/health')
def health(): return {'ok':True}
@app.post('/api/analyze')
def run(req:Request):
    try: return result(req)
    except ValueError as e: raise HTTPException(400,str(e))
@app.post('/api/upload')
async def upload(sales:UploadFile=File(...), inventory:UploadFile|None=File(None)):
    try:
        raw=await sales.read(); a,b=read_file(raw,sales.filename or 'sales.csv')
        invraw=b''
        if inventory:
            invraw=await inventory.read(); b,_=read_file(invraw,inventory.filename or 'inventory.csv')
        data=clean(a,b); key=hashlib.sha256(raw+invraw).hexdigest()[:20]
        CACHE[key]=(data,sales.filename+(' + '+inventory.filename if inventory else ''),'upload')
        return {'dataset':key,'products':len(data[1])}
    except Exception as e: raise HTTPException(400,str(e))
@app.post('/api/export')
def export(req:Request):
    try: r=result(req)
    except ValueError as e: raise HTTPException(400,str(e))
    labels={'id':'상품코드','name':'상품명','stock':'현재재고','incoming':'입고예정','position':'재고포지션','avg':'일평균판매량','maximum':'최대판매량','sd':'판매량표준편차','lead':'평균리드타임','maxlead':'최대리드타임','safety':'안전재고','rop':'ROP','warning':'주의기준','target':'목표재고','order':'권장발주량','status':'상태','total':'기간판매량','lead_assumed':'평균리드타임가정','maxlead_assumed':'최대리드타임가정'}
    df=pd.DataFrame(r['products']).rename(columns=labels); df['상태']=df['상태'].map({'urgent':'발주 필요','watch':'주의','ok':'정상','missing':'재고 미입력'})
    # neutralize spreadsheet formula injection in user-provided strings
    for col in ['상품코드','상품명']:
        df[col]=df[col].map(lambda v:"'"+v if isinstance(v,str) and v.startswith(('=','+','-','@')) else v)
    buf=BytesIO()
    with pd.ExcelWriter(buf,engine='openpyxl') as writer:
        df.to_excel(writer,index=False,sheet_name='전체 상품'); df[df['상태']=='발주 필요'].to_excel(writer,index=False,sheet_name='발주 목록')
        pd.DataFrame({'날짜':r['dates'],'총 판매량':r['aggregate']}).to_excel(writer,index=False,sheet_name='판매 추이')
    buf.seek(0); return StreamingResponse(buf,media_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',headers={'Content-Disposition':'attachment; filename=stockpilot_report.xlsx'})
@app.get('/api/template/{kind}')
def template(kind:str):
    p=DATA/('demo_sales.csv' if kind=='sales' else 'demo_inventory.csv'); return FileResponse(p,filename='sales_template.csv' if kind=='sales' else 'inventory_template.csv')
app.mount('/',StaticFiles(directory=ROOT/'frontend',html=True),name='frontend')
