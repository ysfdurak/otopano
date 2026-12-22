"""Zor rapor dosyaları ve doğru cevapları. Cevaplar programdan bağımsız, üretirken hesaplanır (beklenen.json)."""
import openpyxl,random,datetime as dt,json,os
os.chdir(os.path.dirname(os.path.abspath(__file__)))
random.seed(7);B={}
def save(n,sheets,f=None):
    wb=openpyxl.Workbook();wb.remove(wb.active)
    for t,rows in sheets:
        w=wb.create_sheet(t)
        for r in rows:w.append(r)
    if f:f(wb)
    wb.properties.created=wb.properties.modified=dt.datetime(2026,1,1);wb.save(n)
tl=lambda v:f'{v:,.2f}'.replace(',','_').replace('.',',').replace('_','.')
# her ay ayrı sayfada
S=[];tot=0;m3=0
for a in('Ocak','Şubat','Mart'):
    R=[['Mağaza','Ürün','Satış']]
    for m in'ABCD':
        for u in('X','Y'):
            v=random.randint(100,900);R.append([m,u,v]);tot+=v;m3+=v*(a=='Mart')
    S.append((a,R))
save('ay_sayfalari_2026.xlsx',S);B['ay']=dict(toplam=tot,mart=m3)
# her şube ayrı sayfada (ad dönem değil)
S=[];tot=0
for a in('İzmir','Bursa'):
    R=[['Tarih','Ürün','Satış']]
    for i in range(1,7):
        v=random.randint(100,900);R.append([dt.datetime(2026,i,3),'X',v]);tot+=v
    S.append((a,R))
save('sube_sayfalari.xlsx',S);B['sube']=dict(toplam=tot)
# bir sayfada iki ayrı tablo
R=[['Depo stok listesi'],['Depo','Adet'],['İzmir',10],['Bursa',20],['Ankara',30],['Van',40],[],[],['Personel mesaisi'],['Personel','Saat'],['Ali',8],['Ayşe',9]]
save('iki_tablo.xlsx',[('S',R)]);B['iki']=dict(adet=100,saat=17)
# yan yana iki tablo
R=[['Depo','Adet',None,'Bölge','Ciro']]+[[f'D{i}',i*10,None,f'B{i}' if i<4 else None,i*100 if i<4 else None] for i in range(1,8)]
save('yan_yana_tablo.xlsx',[('S',R)]);B['yanyana']=dict(adet=280,ciro=600)
# aynı başlık her şube için tekrar ediyor, üstünde şube adı, altında toplam
R=[['Günlük sevkiyat raporu'],[]];g=0;by={}
for s in('İzmir','Bursa','Ankara'):
    R+= [[s],['Hat','Koli','Palet']];a=b=0
    for h in range(1,5):
        k,p=random.randint(50,90),random.randint(3,9);R.append([f'H{h}',k,p]);a+=k;b+=p
    R+=[['Toplam',a,b],[]];g+=a;by[s]=a
R.append(['Genel Toplam',g,None])
save('sube_bloklari.xlsx',[('S',R)]);B['blok']=dict(koli=g,izmir=by['İzmir'],denetim=7)
# toplamı yanlış rapor: bir satır toplama girmemiş, bir sayı metin
R=[['Bölge','Mağaza','Satış','İade']]
for i,(b,m) in enumerate([('Ege','A'),('Ege','B'),('Ege','C'),('Ege','D'),('Akdeniz','E'),('Akdeniz','F'),('Akdeniz','G')]):
    R.append([b,m,1000+i*137,20+i])
sat=sum(r[2] for r in R[1:]);iad=sum(r[3] for r in R[1:])
eksik=R[4][2];R[6][3]=str(R[6][3]);R.append(['Genel Toplam',None,sat-eksik,iad-int(R[6][3])])
save('yanlis_toplam.xlsx',[('S',R)]);B['yanlis']=dict(satis=sat,yazan=sat-eksik,satir=5,metinSatir=7)
# satır toplamı sütunu yanlış
R=[['Mağaza','Ocak','Şubat','Mart','Toplam']]
for i in range(6):
    v=[100+i*7,120+i*3,90+i*5];R.append([f'M{i}',*v,sum(v)+(50 if i==2 else 0)])
save('satir_toplami_2026.xlsx',[('Satış',R)]);B['satir']=dict(toplam=sum(sum(r[1:4]) for r in R[1:]),no=4)
# para birimi sütunu
R=[['Tarih','Müşteri','Tutar','Para birimi']];T={'TL':0,'USD':0}
for m in range(1,13):
    for i,c in enumerate('KLM'):
        p='USD' if (m+i)%3==0 else 'TL';v=random.randint(1000,2000);R.append([dt.datetime(2026,m,5),c,v,p]);T[p]+=v
        if m==11 and p=='TL': T['kasimTL']=T.get('kasimTL',0)+v
save('para_sutunu.xlsx',[('S',R)]);B['para']=T
# para birimi hücrenin içinde
R=[['Müşteri','Tutar']];T={'TL':0,'USD':0}
for i in range(12):
    p='USD' if i%4==0 else 'TL';v=round(random.uniform(900,9000),2);T[p]=round(T[p]+v,2);R.append([f'C{i}',tl(v)+(' TL' if p=='TL' else ' USD')])
save('para_metin.xlsx',[('S',R)]);B['paraMetin']=T
# para birimi Excel biçiminde
R=[['Müşteri','Tutar']];T={'TL':0,'EUR':0}
for i in range(12):
    p='EUR' if i%4==0 else 'TL';v=random.randint(900,9000);T[p]+=v;R.append([f'C{i}',v])
def f(wb):
    w=wb.active
    for i in range(12): w.cell(i+2,2).number_format='#,##0 [$€-1]' if i%4==0 else '#,##0 "₺"'
save('para_bicim.xlsx',[('S',R)],f);B['paraBicim']=T
# haftalar yan yana
R=[['Hat']+[f'Hafta {i}' for i in range(36,46)]];l=t=0
for h in('H1','H2','H3','H4'):
    x=[random.randint(50,99) for _ in range(10)];R.append([h]+x);t+=sum(x);l+=x[-1]
save('haftalar_2026.xlsx',[('Üretim',R)]);B['hafta']=dict(toplam=t,son=l)
# günler yan yana
R=[['Kasım 2026 üretim'],['Hat']+list(range(1,31))];t=0
for h in('H1','H2','H3'):
    x=[random.randint(50,99) for _ in range(30)];R.append([h]+x);t+=sum(x)
save('gunler.xlsx',[('S',R)]);B['gun']=dict(toplam=t)
# anket
R=[['Katılımcı','Birim','Soru 1','Soru 2','Soru 3']]+[[i,random.choice(['Depo','İK','BT']),*[random.randint(1,5) for _ in range(3)]] for i in range(1,81)]
save('anket.xlsx',[('S',R)]);B['anket']=dict(ort=sum(sum(r[2:]) for r in R[1:])/240,s1=sum(r[2] for r in R[1:])/80)
json.dump(B,open('beklenen.json','w'),ensure_ascii=False,indent=1)
