"""Sayının anlamı denemesi için dosyalar: tarayıcı (html/test/anlam_esit.js) ve eklenti (excel/test/ar/anlam.py) aynı dosyaları
açar, ikisi de anlam_beklenen.json'a bakar. Beklenen sayılar burada, programdan bağımsız hesaplanır. Tohum sabit.
Kullanım: python3 html/test/oz/anlam_uret.py"""
import random, json, pathlib, datetime as d
D=pathlib.Path(__file__).parent; r=random.Random(20261225); B={}
def yaz(ad,bas,rows): (D/ad).write_text('\n'.join([';'.join(bas)]+[';'.join(str(x) for x in row) for row in rows])+'\n',encoding='utf-8')
def gunler(n_ay=6,ay_basi=40):
    for m in range(1,n_ay+1):
        son=(d.date(2026,m+1,1)-d.timedelta(days=1)).day
        for i in range(ay_basi): yield d.date(2026,m,1+(i*son)//ay_basi if i<ay_basi-1 else son)
tr=lambda g:g.strftime('%d.%m.%Y')
# 1. Depo: sicil numarası (5 haneli, tekrar eden) ve sürecin hedef hızı toplanmamalı
ops=[(41000+i*137,a) for i,a in enumerate(['Ali Kaya','Ayse Demir','Emre Celik','Elif Koc','Can Polat','Seda Aydin','Oguz Tan','Derya Gun'])]
hed={'Toplama':200,'Paketleme':130,'Iade':55}; rows=[]; son=0
for g in gunler():
    s=r.choice(list(hed)); o=r.choice(ops); saat=r.choice([6,7.5,9.5]); a=int(saat*hed[s]*r.uniform(.8,1.15))
    rows.append([tr(g),r.choice(['08-16','16-24']),s,o[0],o[1],saat,a,int(a*r.uniform(0,.01)),hed[s]])
    if g.month==6: son+=a
yaz('anlam_depo.csv',['Tarih','Vardiya','Süreç','Sicil','Operatör','Çalışılan Saat','Toplanan Adet','Hatalı Adet','Hedef Adet/Saat'],rows)
B['anlam_depo.csv']=dict(ana='Toplanan Adet',agg='sum',deger=son,sorar=False,olcu_degil=['Sicil'],toplanmaz=['Hedef Adet/Saat'])
# 2. Banka: bakiye birikimlidir
rows=[]; bak=250000; son=0
for g in gunler():
    t=r.choice([-1,-1,1])*r.randint(50,30000); bak+=t; rows.append([tr(g),r.choice(['Havale','EFT','POS']),t,bak])
    if g.month==6: son+=t
yaz('anlam_banka.csv',['Tarih','İşlem Tipi','Tutar','Bakiye'],rows)
B['anlam_banka.csv']=dict(ana='Tutar',agg='sum',deger=son,sorar=False,olcu_degil=[],toplanmaz=['Bakiye'])
# 3. Enerji: sayaç endeksi her sayaçta hep artar
say={30000000+i*1111111:r.randint(10000,900000) for i in range(5)}; tes={k:r.choice(['Gebze','Tuzla']) for k in say}; rows=[]; son=0
for g in gunler():
    k=r.choice(list(say)); t=r.randint(40,2600); say[k]+=t; rows.append([tr(g),k,tes[k],say[k],t])
    if g.month==6: son+=t
yaz('anlam_enerji.csv',['Tarih','Sayaç No','Tesis','Endeks','Tüketim'],rows)
B['anlam_enerji.csv']=dict(ana='Tüketim',agg='sum',deger=son,sorar=True,olcu_degil=['Sayaç No'],toplanmaz=['Endeks'])
# 4. Oda numarası: tekrar eden, sık tam sayı; adı ölçü demiyor -> program sorar
rows=[]; son=0
for g in gunler():
    o=r.randint(101,460); rows.append([tr(g),r.choice(['Dahiliye','Goz','KBB']),o])
    if g.month==6: son+=o
yaz('anlam_oda.csv',['Randevu Tarihi','Poliklinik','Oda'],rows)
B['anlam_oda.csv']=dict(ana='Oda',agg='sum',deger=son,sorar=True,olcu_degil=[],toplanmaz=[],kayit_son_ay=40)
# 5. Personel listesi: doğum yılı toplanmaz
rows=[]; top=0
for i in range(240):
    e=r.randint(0,40); top+=e
    rows.append([20000+i,'Kisi %d'%i,r.choice(['Depo','Sevkiyat','Iade','Kalite']),r.choice(['Operator','Uzman','Lider']),r.randint(1968,2005),e])
yaz('anlam_personel.csv',['Sicil No','Ad Soyad','Departman','Unvan','Doğum Yılı','Eğitim Saati'],rows)
B['anlam_personel.csv']=dict(ana='Eğitim Saati',agg='sum',deger=top,sorar=True,olcu_degil=['Sicil No','Doğum Yılı'],toplanmaz=[])
# 6-8. Değişim verinin olağan oynamasına göre tartılır: az kayıt, oynak seri, düzenli büyüyen seri
rows=[]
for gi,n in enumerate([3,2,2,3,2,2]):
    for k in range(n): rows.append([tr(d.date(2026,12,14+gi)),'AB'[k%2],int(50+r.random()*r.random()*9000)])
yaz('anlam_az.csv',['Tarih','Hat','Tutar'],rows)
B['anlam_az.csv']=dict(ana='Tutar',agg='sum',deger=sum(x[2] for x in rows if x[0]==tr(d.date(2026,12,19))),sorar=False,olcu_degil=[],toplanmaz=[],oynama='az')
def aylik(kat):
    rows=[]
    for m,k in enumerate(kat):
        for i in range(60): rows.append([tr(d.date(2026,m+1,1+i%28)),'XY'[i%2],int(round(1000*k))])
    return rows
kat=[1,1.25,.8,1.2,.78,1.22,.8,1.25,.82,1.2,1,1.04]; rows=aylik(kat)
yaz('anlam_oynak.csv',['Tarih','Kanal','Tutar'],rows)
# Beklenen bant programdan bağımsız: son değişim hariç aylık değişimlerin kendi ortancasından mutlak sapmasının ortancası x 1,4826
import statistics as st
ay=[int(round(1000*k))*60 for k in kat]; rs=[ay[i]/ay[i-1]-1 for i in range(1,len(ay)-1)]; mm=st.median(rs)
B['anlam_oynak.csv']=dict(ana='Tutar',agg='sum',deger=60*1040,sorar=False,olcu_degil=[],toplanmaz=[],oynama='sakin',bant=round(1.4826*st.median([abs(x-mm) for x in rs])*100,1))
kat=[1.05**m for m in range(12)]; rows=aylik(kat)
yaz('anlam_buyume.csv',['Tarih','Kanal','Tutar'],rows)
B['anlam_buyume.csv']=dict(ana='Tutar',agg='sum',deger=60*int(round(1000*1.05**11)),sorar=False,olcu_degil=[],toplanmaz=[],oynama='belirgin')
# 9. Sabit kira: bütün satırlarda aynı tutar; özet kayıt saymaz, tutarı toplar
rows=[[tr(d.date(2026,m,1)),s,25000] for m in range(1,13) for s in ('Avcılar','Beylikdüzü','Bakırköy')]
yaz('anlam_kira.csv',['Tarih','Dükkân','Kira Tutarı'],rows)
B['anlam_kira.csv']=dict(ana='Kira Tutarı',agg='sum',deger=3*25000,sorar=False,olcu_degil=[],toplanmaz=[])
(D/'anlam_beklenen.json').write_text(json.dumps(B,ensure_ascii=False,indent=1)+'\n',encoding='utf-8'); print(B)
