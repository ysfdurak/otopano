import json,random,datetime as dt,csv,openpyxl
random.seed(11)
D=lambda y,m,d=1:dt.date(y,m,d)
fm=lambda d:d.strftime('%d.%m.%Y')
def wcsv(name,head,rows):
    with open(name,'w',newline='',encoding='utf-8') as f:
        w=csv.writer(f,delimiter=';');w.writerow(head);w.writerows(rows)
# 1 satış (aylık, hedefli) — demo verisi
rows=json.load(open('/home/claude/demo/ornek_satis.json',encoding='utf-8'))
wcsv('1_satis.csv',['Ay','Şehir','Kanal','Kategori','Tutar','Hedef','Adet'],[[fm(D(int(r['ay'][:4]),int(r['ay'][5:]))),r['sehir'],r['kanal'],r['kategori'],r['tutar'],r['hedef'],r['adet']] for r in rows])
# 2 depo toplama (günlük, düşük iyi ölçüler)
out=[];d0=D(2026,3,1)
for k in range(0,274):
    d=d0+dt.timedelta(days=k)
    if d.weekday()==6: continue
    for v in ['Sabah','Akşam','Gece']:
        for b in ['A Blok','B Blok','Soğuk Oda']:
            base={'A Blok':5200,'B Blok':4100,'Soğuk Oda':1500}[b]*{'Sabah':1,'Akşam':.85,'Gece':.6}[v]
            q=round(base*random.uniform(.85,1.15)*(1.1 if d.month in (10,11) else 1))
            err=max(0,round(q*random.uniform(.002,.006)*(2.2 if b=='Soğuk Oda' and d>=D(2026,10,1) else 1)))
            out.append([fm(d),v,b,q,err,round(random.uniform(38,55)*(1.25 if v=='Gece' else 1),1)])
wcsv('2_toplama.csv',['Tarih','Vardiya','Bölge','Toplanan Miktar','Hatalı Toplama','Ortalama Süre (sn)'],out)
# 3 anlık stok raporu (xlsx)
wb=openpyxl.Workbook();ws=wb.active;ws.title='Stok'
ws.append(['Stok Kodu','Ürün Adı','Depo','Lokasyon','Kategori','Mevcut Stok','Min Stok','Birim Fiyat','Son Hareket Tarihi','SKT'])
cats={'Gıda':(35,True),'Temizlik':(60,False),'Kozmetik':(140,True),'Elektronik':(1800,False),'Tekstil':(220,False)}
ref=D(2026,11,28)
for i in range(1,421):
    c=random.choice(list(cats));price=round(cats[c][0]*random.uniform(.5,1.8),2)
    q=max(0,int(random.lognormvariate(4.2,1.1)));mn=random.choice([10,20,30,50,100])
    if random.random()<.06: q=0
    elif random.random()<.1: q=random.randint(1,mn-1)
    last=ref-dt.timedelta(days=int(random.expovariate(1/45))) if random.random()>.12 else ref-dt.timedelta(days=random.randint(200,500))
    skt=(ref+dt.timedelta(days=random.randint(-20,400))) if cats[c][1] else None
    ws.append([f'SK-{i:05d}',f'{c} ürünü {i}',random.choice(['Merkez Depo','Ankara Depo','İzmir Depo']),f'{random.choice("ABCDE")}-{random.randint(1,20):02d}-{random.randint(1,5)}',c,q,mn,price,last,skt])
for r in ws.iter_rows(min_row=2,min_col=9,max_col=10):
    for c in r: c.number_format='DD.MM.YYYY'
wb.save('3_stok.xlsx')
# 4 haftalık stok (dönemli)
out=[];items=[(f'MLZ-{i:04d}',random.choice(['Hammadde','Yarı mamul','Mamul']),random.choice(['Fabrika','Ana Depo']),round(random.uniform(5,400),2),random.randint(50,900)) for i in range(1,121)]
for w in range(10):
    d=D(2026,9,7)+dt.timedelta(weeks=w)
    for code,cat,dep,cost,base in items:
        q=max(0,round(base*random.uniform(.7,1.3)*(1+0.03*w if cat=='Mamul' else 1)))
        out.append([fm(d),code,cat,dep,q,cost])
wcsv('4_stok_haftalik.csv',['Sayım Tarihi','Malzeme Kodu','Kategori','Depo','Stok Miktarı','Birim Maliyet'],out)
# 5 İK listesi
out=[];deps=['Depo','Satış','Muhasebe','İnsan Kaynakları','Bilgi İşlem','Lojistik']
for i in range(1,241):
    dep=random.choice(deps);kid=random.randint(0,20)
    out.append([f'{1000+i}',f'Çalışan {i}',dep,random.choice(['Uzman','Kıdemli Uzman','Şef','Müdür','Operatör']),random.choice(['İstanbul','Ankara','Kocaeli']),random.choice(['Kadın','Erkek']),round(random.uniform(32000,95000)*(1+kid*0.02)),kid,fm(D(2026,11,1)-dt.timedelta(days=kid*365+random.randint(0,300)))])
wcsv('5_ik.csv',['Sicil No','Ad Soyad','Departman','Unvan','Lokasyon','Cinsiyet','Maaş','Kıdem (Yıl)','İşe Giriş Tarihi'],out)
# 6 tek yıllık, son ay yarım
out=[]
for k in range(0,150):
    d=D(2026,7,1)+dt.timedelta(days=k)
    if d>D(2026,11,18): break
    for urun in ['Koltuk','Masa','Halı','Lamba']:
        out.append([fm(d),urun,random.choice(['Online','Mağaza']),round(random.uniform(2000,9000)*(1.2 if urun=='Koltuk' and d.month>=10 else 1)),random.randint(1,6)])
wcsv('6_kisa_donem.csv',['Sipariş Tarihi','Ürün','Kanal','Satış Tutarı','Sipariş Adedi'],out)
print('ok')
