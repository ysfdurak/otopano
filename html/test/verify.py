import pandas as pd,re
d=pd.read_csv('test/fixtures/tr_dagnik.csv',sep=';',dtype=str,keep_default_na=False)
d=d[d['Tarih']!='Toplam']
def n(s):
    s=s.replace(' ₺','').replace('.','').replace(',','.')
    try:return float(s)
    except:return None
d['T']=d['Tutar'].map(n)
print('rows',len(d),'sum',round(d['T'].sum(),2),'missing',(d['Tutar']=='').sum(),'invalid',(d['Tutar']=='hata').sum())
d['C']=d['Şehir'].str.strip().str.replace('ISTANBUL','İstanbul').str.replace('istanbul','İstanbul').str.replace('IZMIR','İzmir')
print(d.groupby('C')['T'].sum().round(2).to_dict())
d['D']=pd.to_datetime(d['Tarih'],format='%d.%m.%Y')
print('sep',round(d[d.D.dt.month==9]['T'].sum(),2),'aug',round(d[d.D.dt.month==8]['T'].sum(),2))
print('mean oran',d['Oran'].str.replace('%','').astype(float).mean())
print('A+Bursa',round(d[(d.C=='Bursa')&(d['Ürün Grubu']=='A')]['T'].sum(),2))
print('uniq rows dedup',len(d.drop_duplicates(subset=['Tarih','Şehir','Ürün Grubu','Müşteri No','Tutar','Oran'])))
x=pd.read_excel('test/fixtures/rapor.xlsx',header=2)
print('xlsx',len(x),round(x['Gelir'].sum(),2),x['Adet'].sum(),x['Tarih'].min(),x['Tarih'].max())
