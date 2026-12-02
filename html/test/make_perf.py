# Uretilen veriler ve bagimsiz beklenen sonuclar (programin kodunu kullanmaz)
import pandas as pd,numpy as np,json,pathlib,random
random.seed(3);np.random.seed(3)
R=pathlib.Path(__file__).parent/'perf';R.mkdir(exist_ok=True)
kal=['Personel','Enerji','Kira']
rows=[]
for y in (2024,2025):
    for m in range(1,13):
        if y==2025 and m>8: continue   # 2025 Agustosa kadar
        for k in kal:
            for _ in range(2):
                rows.append({'Tarih':pd.Timestamp(y,m,random.randint(1,28)),'Kalem':k,'Tür':'Opex','Tutar':round(random.uniform(1000,9000)*(1.35 if y==2025 else 1),2)})
        rows.append({'Tarih':pd.Timestamp(y,m,15),'Kalem':'Yatırım','Tür':'Capex','Tutar':round(random.uniform(20000,50000),2)})
df=pd.DataFrame(rows);df.to_excel(R/'maliyet.xlsx',index=False,sheet_name='Maliyet')
# Enflasyon: endeks, aylik, yillik uclu; yalniz 2025 Haziran dahil 2023 Oca-2025 Haz
months=pd.period_range('2023-01','2025-07',freq='M')
mom=[round(random.uniform(1.5,4.5),2) for _ in months]
idx=[100.0]
for r in mom[1:]: idx.append(idx[-1]*(1+r/100))
inf=pd.DataFrame({'Tarih':[p.to_timestamp() for p in months],'Endeks':idx,'Aylik':mom})
inf['Yillik']=(inf['Endeks']/inf['Endeks'].shift(12)-1)*100
inf.to_excel(R/'enflasyon.xlsx',index=False,sheet_name='TUFE')
# Ciro: yil ve ay ayri sutunlarda, ay adiyla
tr=['Ocak','Şubat','Mart','Nisan','Mayıs','Haziran','Temmuz','Ağustos','Eylül','Ekim','Kasım','Aralık']
c=[]
for y in (2024,2025):
    for i,mn in enumerate(tr):
        if y==2025 and i+1>8: continue
        c.append({'Yıl':y,'Ay':mn,'Ciro':round(random.uniform(150000,260000)*(1.4 if y==2025 else 1),2)})
cd=pd.DataFrame(c);cd.to_excel(R/'ciro.xlsx',index=False,sheet_name='Ciro')
b=[]
for m in range(1,13):
    for k in kal: b.append({'Tarih':pd.Timestamp(2025,m,1),'Kalem':k,'Bütçe Opex':round(random.uniform(9000,22000),2),'Bütçe Ciro':round(random.uniform(90000,110000),2)})
bd=pd.DataFrame(b);bd.to_excel(R/'butce.xlsx',index=False,sheet_name='Butce')
Y=2025
op=df[df['Tür']=='Opex']
def m_sum(d,y,col='Tutar',date='Tarih'):
    e=d[d[date].dt.year==y];return e.groupby(e[date].dt.month)[col].sum()
py=m_sum(op,Y-1);a=m_sum(op,Y)
inf['y']=inf.Tarih.dt.year;inf['m']=inf.Tarih.dt.month
I=inf.set_index(['y','m'])
def factor(kind,m):
    if kind=='index':
        if (Y,m) in I.index and (Y-1,m) in I.index: return I.loc[(Y,m),'Endeks']/I.loc[(Y-1,m),'Endeks']
    if kind=='yoy':
        if (Y,m) in I.index: return 1+I.loc[(Y,m),'Yillik']/100
    if kind=='mom':
        keys=[(Y-1,m+k) if m+k<=12 else (Y,m+k-12) for k in range(1,13)]
        if all(x in I.index for x in keys): return float(np.prod([1+I.loc[x,'Aylik']/100 for x in keys]))
    return None
cc=cd.copy();cc['m']=cc['Ay'].map({n:i+1 for i,n in enumerate(tr)})
rv=cc[cc['Yıl']==Y].set_index('m')['Ciro'];rp=cc[cc['Yıl']==Y-1].set_index('m')['Ciro']
bc=bd.groupby(bd.Tarih.dt.month)['Bütçe Opex'].sum();br=bd.groupby(bd.Tarith.dt.month if False else bd.Tarih.dt.month)['Bütçe Ciro'].sum()
def table(kind):
    mo=[]
    for m in range(1,13):
        A=a.get(m);f=factor(kind,m);P=py.get(m)
        mo.append(dict(m=m,py=P,f=f,pyi=P*f if f else None,a=A,rev=rv.get(m),revPy=rp.get(m),bc=bc.get(m),br=br.get(m)))
    def roll(ms):
        c=[x for x in ms if x['a'] is not None]
        wi=[x for x in c if x['pyi'] is not None]
        if not c: return None
        P=sum(x['py'] for x in c);PI=sum(x['pyi'] for x in wi);A=sum(x['a'] for x in c);G=sum(x['pyi']-x['a'] for x in wi)
        REV=sum(x['rev'] for x in c);RP=sum(x['revPy'] for x in c);BC=sum(x['bc'] for x in c);BR=sum(x['br'] for x in c)
        return dict(count=len(c),py=P,pyi=PI,a=A,g=G,gp=G/PI if PI else None,nom=A/P-1,rev=REV,ratio=A/REV,pyRatio=P/RP,bc=BC,br=BR,bRatio=BC/BR,diff=(A/REV-BC/BR)*100,sap=A-BC,sapP=(A-BC)/BC)
    q={i:roll([x for x in mo if (x['m']+2)//3==i]) for i in (1,2,3,4)}
    return dict(month=mo,quarter=q,year=roll(mo))
clean=lambda o:json.loads(json.dumps(o,default=lambda v:float(v)))
exp={k:clean(table(k)) for k in ('index','yoy','mom')}
# kalem: Enerji
e=op[op.Kalem=='Enerji'];ey=m_sum(e,Y);ep=m_sum(e,Y-1);
fs={m:factor('index',m) for m in range(1,13)}
wi=[m for m in ey.index if fs[m]]
exp['enerji']=dict(a=float(ey.sum()),py=float(ep[ey.index].sum()),pyi=float(sum(ep[m]*fs[m] for m in wi)),g=float(sum(ep[m]*fs[m]-ey[m] for m in wi)))
json.dump(exp,open(R/'exp.json','w'))
print('ok',exp['index']['year'])
