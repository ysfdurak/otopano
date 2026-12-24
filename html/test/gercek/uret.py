"""Gerçek dosyalarda görülen düzenlerin sentetik karşılıkları (adlar ve sayılar uydurma). Beklenenler ayrı hesaplanır: python3 uret.py"""
import json,random,datetime as dt,pathlib
from openpyxl import Workbook
random.seed(22);D=pathlib.Path(__file__).parent;B={}
def yaz(ad,rows,sayfa='Sayfa1'):
    w=Workbook();s=w.active;s.title=sayfa
    for r in rows:s.append(r)
    w.save(D/ad)
# 1. Bölge satırı, altındaki illerin toplamı; yanında kod (BDDK/TBB il tabloları gibi)
G={'Batı Yaka':['Edremit','Ayvalık','Dikili','Foça'],'Orta Yaka':['Kale','Tavas','Çal'],'Doğu Yaka':['Hasköy','Mutki','Ahlat','Tatvan'],'Kuzey Yaka':['Ünye','Fatsa']}
R=[['İllere göre krediler',None,None,None],['Kod','İller','Kamu','Özel'],[34,'Merkez',52000,81500]];n=1;t=[52000,81500]
for g,il in G.items():
    v=[[n+i,x,random.randint(500,9000),random.randint(500,9000)] for i,x in enumerate(il)];n+=len(il)
    s=[sum(x[2] for x in v),sum(x[3] for x in v)];t=[t[0]+s[0],t[1]+s[1]];R+=[[g,g,*s]]+v
R+=[[None,'Toplam',*t],['Kaynak: birliğin üyelerinin bildirimleri; tablo üyelerin bildirimlerine göre güncellenebilir.']]
yaz('bolge_iller.xlsx',R);B['bolge']={'ozel':t[1],'kamu':t[0],'il':14}
# 2. Bölüm toplamı ilk satırı almamış; alt toplam aynı hatayı taşıyor
yaz('bolum_toplami.xlsx',[['Kalem','Maliyet'],['Boru hattı',29660],['İstasyon 1',26523],['İstasyon 2',26735],['İstasyon 3',26000],['Toplam Ana Hat',79258],[None,None],['Sayaç',3150],['Vana',1200],['Toplam Bağlantı',4350],[None,None],['Genel Toplam',83608]]);B['bolum']={'toplam':113268}
# 3. Sağdaki notta "total" geçiyor
R=[['Hesap','Ürün','Tutar','Açıklama']]+[[random.choice(['Merkez','Şube']),f'U{i}',random.randint(100,900),None] for i in range(12)];R[5][3]='total';R[8][3]='total'
yaz('yan_not.xlsx',R);B['not']={'toplam':sum(r[2] for r in R[1:])}
# 4. Son iki ayın tarihi var, değeri yok
R=[['Tarih','Hat','Miktar']];last=0
for m in range(1,10):
    for h in ('A','B','C'):
        v=random.randint(100,900) if m<=7 else None;R.append([dt.datetime(2026,m,1),h,v]);last+=v if m==7 else 0
yaz('son_ay_bos.xlsx',R);B['son']={'deger':last}
# 5. Sıralama listesi: eşik/stok sanılmamalı
R=[['Rank','Old Rank','Company','Region','SF','Employees']]+[[i+1,random.randint(1,12),f'Firma {i+1}',random.choice(['Kuzey','Güney','Orta']),random.randint(1,30),random.randint(1,40)] for i in range(24)]
yaz('siralama.xlsx',R)
# 6. ERP dökümü: üstte ölçüt satırları
yaz('olcut_satirlari.xlsx',[['Payment Report',None,None,None,None],['Created Date:',None,None,'-',None],['Finalized Date:',None,'11.06.2026','-','11.06.2026'],['Payment Amount:',None,'-',None,None],['Beneficiary Name:',None,None,None,None],['Payment No','Payer','Beneficiary','Amount','Description']]+[[1000+i,random.choice(['A','B','C']),f'F{i%7}',500+i*10,'ödeme'] for i in range(15)]);B['olcut']={'toplam':sum(500+i*10 for i in range(15))}
# 7. ABD'den gelen aylık liste: tarihler metin, ay/gün/yıl ("2/1/2026" = 1 Şubat)
R=[['Date','Region','Sales']];last=0
for m in range(1,11):
    for h in ('East','West','North'):
        v=1000+m*37+len(h)*11;R.append([f'{m}/1/2026',h,v]);last+=v if m==10 else 0
yaz('abd_aylik.xlsx',R);B['abd']={'deger':last,'toplam':sum(r[2] for r in R[1:])}
# 8. Satış satırları: fatura sayısı, gün başına satıra yakın; "StockCode" başlığı var. Durum listesi değildir (84.711 satırlık gerçek satışta görüldü, 23 Aralık 2026)
R=[['InvoiceNo','StockCode','Quantity','InvoiceDate','UnitPrice','Country','Amount']]
for g in range(20):
    for f in range(3):
        z=dt.datetime(2026,11,1+g,9+f*3,random.randint(0,59))
        for i in range(20):
            q=random.randint(1,24);u=random.randint(40,900)/100;R.append([f'F{57000+g*3+f}',f'{21000+random.randint(0,59)}{random.choice(["","A"])}',q,z,u,random.choice(['Türkiye','Almanya','Fransa']),round(q*u,2)])
yaz('satis_fatura.xlsx',R);B['fatura']={'toplam':round(sum(r[6] for r in R[1:]),2)}
# 9. Haftalık stok sayımı, her satırda sayım saati: rapor günü karşılaştırılır, saati değil
R=[['Sayım Tarihi','Malzeme','Depo','Stok']];son=0
for h in range(6):
    for m in range(40):
        v=random.randint(5,400);R.append([dt.datetime(2026,10,5,8,m%60)+dt.timedelta(days=7*h),f'Malzeme {m+1}','Ana' if m%2 else 'Yan',v]);son+=v if h==5 else 0
yaz('stok_saatli.xlsx',R);B['saatli']={'deger':son}
# 10. Bisiklet yolculukları: istasyon numarası ve günün saati toplanmaz, iki tarihten satırların sıralı olduğu (başlangıç) seçilir
R=[['trip_id','start_station','end_station','Saat','started_at','ended_at','user_type','fare']]
for i in range(900):
    z=dt.datetime(2026,9,1)+dt.timedelta(minutes=60*i+random.randint(0,59));R.append([i+1,random.randint(1,85),random.randint(1,85),z.hour,z,z+dt.timedelta(minutes=random.randint(5,900)),random.choice(['abone','misafir']),random.randint(5,60)])
yaz('yolculuk.xlsx',R);B['yolculuk']={'son':sum(r[7] for r in R[1:] if r[4].strftime('%Y-%m-%d')==R[-1][4].strftime('%Y-%m-%d')),'toplam':sum(r[7] for r in R[1:])}
# 11. Müşteri listesi: doğum tarihi son hareket değildir, risk puanı toplanmaz, birim fiyat toplanmaz
R=[['customer_id','birth_date','city','joined_date','risk_score','BirimFiyat']]
for i in range(300): R.append([i+1,dt.datetime(1950,1,1)+dt.timedelta(days=random.randint(0,19000)),random.choice(['İzmir','Ankara','Bursa']),dt.datetime(2012,1,1)+dt.timedelta(days=random.randint(0,4500)),random.randint(1,10),random.randint(20,900)])
yaz('musteri.xlsx',R);B['musteri']={'risk':sum(r[4] for r in R[1:])/300}
# 12. Haftalık özet: pazarı hep dolu olan veride pazar eksikse hafta yarımdır; hafta içi çalışılan veride cuma biten hafta tamdır
for ad,son,gunler in (('pazarsiz_hafta.xlsx',dt.date(2026,11,14),7),('hafta_ici.xlsx',dt.date(2026,11,13),5)):
    R=[['Tarih','Hat','Adet']];g=dt.date(2026,8,31);h={}
    while g<=son:
        if g.weekday()<gunler:
            for i in range(6):
                v=random.randint(20,60);R.append([dt.datetime(g.year,g.month,g.day),'AB'[i%2],v]);w=g-dt.timedelta(days=g.weekday());h[w]=h.get(w,0)+v
        g+=dt.timedelta(days=1)
    yaz(ad,R);k=sorted(h);B[ad[:-5]]={'son_tam':h[k[-2] if gunler==7 else k[-1]],'onceki':h[k[-3] if gunler==7 else k[-2]]}
# 13. Başlıksız liste: ilk satır da veridir (OTO-02, 23 Aralık 2026)
R=[[f'K{i+1}',['Hadımköy','Gebze','Çorlu'][i%3],5706 if i==0 else 400+i*13] for i in range(59)]
yaz('basliksiz.xlsx',R);B['basliksiz']={'n':59,'toplam':sum(r[2] for r in R)}
# 14. İki tutarı #YOK ve #BAŞV! olan liste: toplam eksik, bu söylenmeli (OTO-01)
R=[['Kod','Depo','Tutar']]+[[f'K{i+1}',['Gebze','Tuzla'][i%2],1000+i] for i in range(20)];R[5][2]='#N/A';R[10][2]='#REF!'
yaz('hata_hucresi.xlsx',R);B['hata']={'toplam':sum(r[2] for r in R[1:] if not isinstance(r[2],str))}
# 15. Kalem adları üç sütuna girintili, yıllar yan yana, toplam satırı var
Y=[2022,2023,2024,2025,2026];L=[(0,'Kurumlar vergisi'),(1,'Ar-Ge desteği'),(1,'Yatırım indirimi'),(0,'Gelir vergisi'),(1,'Asgari ücret istisnası'),(2,'Emekli ek ödemesi'),(2,'Engelli indirimi'),(0,'Katma değer vergisi')]
R=[['Vergi harcaması tahmini'],[None,None,None,*Y]];top=[0]*5
for d,ad in L:
    v=[random.randint(100,9000) for _ in Y];top=[x+y for x,y in zip(top,v)];r=[None]*3+v;r[d]=ad;R.append(r)
R.append(['Toplam',None,None,*top]);yaz('girintili.xlsx',R);B['girintili']={'son':top[-1],'onceki':top[-2],'satir':len(L)}
# 16. Öğretim yılı: "2018/19" metni; birine dipnot numarası yapışmış
R=[['Öğretim yılı','Bölge','Öğrenci']];h={}
for y in range(2016,2026):
    for g in ('Doğu','Batı'):
        v=random.randint(900,5000);R.append([f'{y}/{(y+1)%100:02d}'+('4' if y==2020 else ''),g,v]);h[y]=h.get(y,0)+v
yaz('ogretim_yili.xlsx',R);B['ogretim']={'son':h[2025],'onceki':h[2024]}
# 17. Gösterge tablosu: her satır ayrı ölçü, biri oran; satırlar toplanmaz
R=[['Gösterge',*range(2019,2027)]]
for ad,k in (('Net satış geliri',90000),('Faaliyet giderleri',42000),('Net kâr',15000),('Çalışan sayısı',800)): R.append([ad]+[k+random.randint(0,k//4) for _ in range(8)])
R.append(['Kâr marjı (%)']+[round(random.uniform(.1,.3),3) for _ in range(8)]);yaz('gostergeler.xlsx',R);B['gosterge']={r[0]:r[-2:] for r in R[1:]}
# 18. Süreler: metin "7:30" ve saat biçimli hücre dakikaya çevrilir; başlangıç saati çevrilmez
R=[['Tarih','Hat','Başlangıç saati','Duruş süresi','Mesai']];m1=m2=0
for i in range(60):
    a=random.randint(3,400);b=random.randint(300,700);R.append([dt.datetime(2026,9,1)+dt.timedelta(days=i),'AB'[i%2],f'{random.randint(6,22):02d}:15',f'{a//60}:{a%60:02d}',dt.time(b//60,b%60)])
    if R[-1][0].month==10: m1+=a;m2+=b
yaz('sureler.xlsx',R);B['sure']={'durus_ekim':m1,'mesai_ekim':m2}
json.dump(B,open(D/'beklenen.json','w'),ensure_ascii=False,indent=1);print(B)
