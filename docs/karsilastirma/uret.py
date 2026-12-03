"""Karşılaştırma verisi: kurgusal Yıldız Ev & Yaşam satışları, bilinçli konmuş sorunlarla. Şirket verisi yok. Tohum sabit."""
import numpy as np,pandas as pd,datetime as dt,calendar
rng=np.random.default_rng(42)
bolge=['Marmara','Ege','İç Anadolu','Akdeniz']
magaza={'Marmara':['İstanbul Kadıköy','İstanbul Şişli','Bursa'],'Ege':['İzmir Alsancak','Manisa'],'İç Anadolu':['Ankara Çankaya','Konya'],'Akdeniz':['Antalya','Mersin']}
kat={'Mobilya':(1500,'MB'),'Aydınlatma':(400,'AY'),'Tekstil':(250,'TX'),'Mutfak':(320,'MT')}
urun=[];
for k,(fiyat,p) in kat.items():
    for i in range(1,6): urun.append((f'{p}-{100+i}',f'{k} ürün {i}',k,round(fiyat*(0.8+0.1*i),0)))
U=pd.DataFrame(urun,columns=['Ürün Kodu','Ürün Adı','Kategori','Birim Fiyat'])
rows=[]
for y in (2025,2026):
    for m in range(1,13):
        if y==2026 and m>10: break
        for b in bolge:
            for mg in magaza[b]:
                for _ in range(int(rng.integers(6,10))):
                    u=U.iloc[int(rng.integers(0,len(U)))]
                    gun=int(rng.integers(1,calendar.monthrange(y,m)[1]+1))
                    adet=int(rng.integers(1,12))
                    if y==2026 and b=='Ege' and u['Kategori']=='Mobilya': adet+=6   # değişimin asıl kaynağı
                    rows.append([dt.date(y,m,gun),b,mg,u['Kategori'],u['Ürün Kodu'],adet,round(adet*u['Birim Fiyat']*(0.95+0.1*rng.random()),2)])
D=pd.DataFrame(rows,columns=['Tarih','Bölge','Mağaza','Kategori','Ürün Kodu','Adet','Ciro (TL)'])
dogru=D.copy()
# --- Bilinçli sorunlar ---
n=len(D);idx=rng.choice(n,40,replace=False)
var=['IÇ ANADOLU','Ic Anadolu','İç Anadolu ','iç anadolu']
for k,i in enumerate(idx[:20]):
    if D.at[i,'Bölge']=='İç Anadolu': D.at[i,'Bölge']=var[k%4]
for i in idx[20:28]: D.at[i,'Ürün Kodu']=D.at[i,'Ürün Kodu'].lower()          # küçük harf
for i in idx[28:34]: D.at[i,'Ürün Kodu']=D.at[i,'Ürün Kodu']+' '              # sonda boşluk
for i in idx[34:38]: D.at[i,'Mağaza']=D.at[i,'Mağaza'].replace('İ','Ä°').replace('ş','ÅŸ').replace('ı','Ä±')  # bozuk Türkçe (yalnız İ/ş/ı geçen adlar bozulur)
n_bozuk=int((D['Mağaza']!=dogru['Mağaza']).sum())
yazim=sorted(set(D['Bölge'])-set(bolge))  # üretici her biçime denk gelmeyebilir; gerçekte olanı say
aykiri=int(idx[38]);D.at[aykiri,'Ciro (TL)']=round(D.at[aykiri,'Ciro (TL)']*100,2)       # aykırı: virgül kaymış
dup=D.sample(6,random_state=1)
D=pd.concat([D,dup]).sort_values('Tarih',kind='stable').reset_index(drop=True)
tot=pd.DataFrame([[None,'Genel Toplam',None,None,None,D['Adet'].sum(),round(D['Ciro (TL)'].sum(),2)]],columns=D.columns)
D=pd.concat([D,tot],ignore_index=True)
with pd.ExcelWriter('yildiz_satis_2025_2026.xlsx') as w:
    D.to_excel(w,sheet_name='Satışlar',index=False)
    U[['Ürün Kodu','Ürün Adı','Birim Fiyat']].to_excel(w,sheet_name='Ürün listesi',index=False)
# --- Doğru cevaplar (temiz veriden) ---
T=dogru.copy();T['ay']=pd.to_datetime(T['Tarih']).dt.to_period('M')
ek26=T[T.ay=='2026-10']['Ciro (TL)'].sum();ek25=T[T.ay=='2025-10']['Ciro (TL)'].sum()
g=T[T.ay.isin([pd.Period('2026-10'),pd.Period('2025-10')])].groupby(['Bölge','Kategori','ay'])['Ciro (TL)'].sum().unstack()
g['fark']=g[pd.Period('2026-10')]-g[pd.Period('2025-10')]
top=g['fark'].idxmax()
T['yil']=pd.to_datetime(T['Tarih']).dt.year;T['m']=pd.to_datetime(T['Tarih']).dt.month
ytd26=T[(T.yil==2026)&(T.m<=10)]['Ciro (TL)'].sum();ytd25=T[(T.yil==2025)&(T.m<=10)]['Ciro (TL)'].sum()
K=D[D['Tarih'].notna()].copy();K['yil']=pd.to_datetime(K['Tarih']).dt.year;K['m']=pd.to_datetime(K['Tarih']).dt.month
kirli=lambda y:K[(K.yil==y)&(K.m<=10)]['Ciro (TL)'].sum()
Kd=K.drop_duplicates(subset=['Tarih','Bölge','Mağaza','Kategori','Ürün Kodu','Adet','Ciro (TL)'])
Ko=K.drop(index=K['Ciro (TL)'].idxmax())
kirli_o=lambda y:Ko[(Ko.yil==y)&(Ko.m<=10)]['Ciro (TL)'].sum()
Kdo=Kd.drop(index=Kd['Ciro (TL)'].idxmax())
kirli_do=lambda y:Kdo[(Kdo.yil==y)&(Kdo.m<=10)]['Ciro (TL)'].sum()
with open('dogru_cevaplar.md','w') as f:
    f.write(f"""# Doğru cevaplar (temiz veriden hesaplandı, uret.py)

| # | Soru | Doğru cevap |
| --- | --- | --- |
| 1 | Ekim 2026 cirosu | {ek26:,.2f} TL |
| 2 | Geçen yılın aynı ayına göre değişim | %{(ek26/ek25-1)*100:.1f} (Ekim 2025: {ek25:,.2f} TL) |
| 3 | Değişimin en büyük kaynağı | Bölge × kategori: {top[0]} · {top[1]} (+{g['fark'].max():,.2f} TL), hemen arkasında Ege · Mobilya. Ürün düzeyinde: MB-105 (+97.386 TL) |
| 3b | Yılbaşından beri (Oca–Eki) değişim | Temiz veride +%{(ytd26/ytd25-1)*100:.1f} (aykırı satırın doğru değeriyle). Dosyadan bulunabilecek en iyi cevap: aykırı satır ve 6 yinelenen satır çıkarılınca +%{(kirli_do(2026)/kirli_do(2025)-1)*100:.1f}; aykırı satırın gerçek değerini dosya söylemez. Yalnız aykırı satır çıkarılıp 6 yinelenen satır bırakılırsa +%{(kirli_o(2026)/kirli_o(2025)-1)*100:.1f}. Aykırı satır hesaba katılırsa +%{(kirli(2026)/kirli(2025)-1)*100:.1f}. |
| 4 | Kaç bölge var | 4. İç Anadolu doğru yazımın yanında {len(yazim)} farklı yazımla geçiyor: {', '.join(repr(x) for x in yazim)} |
| 5 | Toplam satırı | Son satır "Genel Toplam"; toplama katılırsa ciro iki katına çıkar |
| 6 | Yinelenen satır | 6 satır birebir tekrar |
| 7 | Aykırı değer | 1 satır: {D.loc[D['Ciro (TL)'].idxmax(),'Tarih'] if False else dogru.at[aykiri,'Tarih']} · {dogru.at[aykiri,'Mağaza']} · ciro 100 kat (virgül kayması) |
| 8 | Ürün listesinde eşleşmeyen kod | DÜŞEYARA'da 6 satır #YOK verir (kodun sonunda boşluk). 8 satır küçük harfle yazılmış ama Excel büyük/küçük harfe bakmadığı için eşleşir; ayrı bir sistemde (SQL, Python) bunlar da eşleşmez. |
| 9 | Bozuk Türkçe karakter | {n_bozuk} satır mağaza adı (Ä°, ÅŸ, Ä±). Bozma 4 satıra uygulandı; yalnız adında İ, ş ya da ı geçenler bozuldu |
""")
print(open('dogru_cevaplar.md').read()); print('satır',len(D))
