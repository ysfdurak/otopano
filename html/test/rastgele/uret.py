# Rastgele, farklı türde ve boyutta deneme dosyaları üretir; her dosyanın "doğrusu" yanında json olarak durur.
import random, datetime as d, json, os, sys, csv
from openpyxl import Workbook
AD=["Ali","Ayşe","Mehmet","Fatma","Emre","Zeynep","Burak","Elif","Can","Seda","Oğuz","Derya","Hakan","İpek","Murat","Gül","Onur","Ebru","Kaan","Naz"]
SOY=["Kaya","Demir","Yıldız","Şahin","Çelik","Arslan","Doğan","Koç","Öztürk","Aydın","Polat","Güneş"]
IL=["İstanbul","Ankara","İzmir","Bursa","Adana","Konya","Antalya","Kayseri","Gaziantep","Trabzon"]
def kisi(r): return r.choice(AD)+" "+r.choice(SOY)
def C(role,names): return dict(role=role,names=names)
# Her alan: (sütun tanımları, kurucu). Kurucu st sözlüğünü hazırlar, satir(r,st,i,gun) bir satır döndürür.
def depo(r):
    ops=[(r.randint(10000,99999),kisi(r)) for _ in range(r.randint(6,60))]; sur={"Toplama":200,"Paketleme":130,"Mal Kabul":95,"İade":55,"Sevkiyat":160}
    def row(i,g):
        s,o=r.choice(list(sur)),r.choice(ops); saat=r.choice([7.5,7.5,6,9.5,4]); a=int(saat*sur[s]*r.uniform(.7,1.2))
        return dict(tarih=g,vardiya=r.choice(["08-16","16-24","24-08"]),surec=s,sicil=o[0],oper=o[1],saat=saat,adet=a,hata=int(a*r.uniform(0,.015)),hedef=sur[s])
    return dict(tarih=C("date",["Tarih","Date","İşlem Tarihi"]),vardiya=C("dim",["Vardiya","Shift"]),surec=C("dim",["Süreç","Process","Proses"]),sicil=C("id",["Sicil","Sicil No","Personel No","Employee ID"]),oper=C("dim",["Operatör","Personel","Operator"]),saat=C("sum",["Çalışılan Saat","Saat","Hours Worked"]),adet=C("sum",["Toplanan Adet","Adet","Units Picked"]),hata=C("sum",["Hatalı Adet","Hata","Errors"]),hedef=C("attr",["Hedef Adet/Saat","Hedef Hız","Target UPH"])),row
def personel(r):
    def row(i,g): return dict(sicil=20000+i,ad=kisi(r)+" "+str(i),dep=r.choice(["Depo","Sevkiyat","İade","Kalite","İK","Satış"]),unvan=r.choice(["Operatör","Operatör","Takım Lideri","Uzman","Yönetici"]),giris=d.date(r.randint(2010,2026),r.randint(1,12),r.randint(1,28)),dogum=r.randint(1968,2005),kidem=r.randint(0,16),izin=r.randint(0,26),egitim=r.randint(0,40))
    return dict(sicil=C("id",["Sicil No","Sicil","Employee No"]),ad=C("text",["Ad Soyad","Name"]),dep=C("dim",["Departman","Bölüm","Department"]),unvan=C("dim",["Unvan","Title"]),giris=C("odate",["İşe Giriş","İşe Giriş Tarihi","Hire Date"]),dogum=C("attr",["Doğum Yılı","D.Yılı","Birth Year"]),kidem=C("mean",["Kıdem (yıl)","Kıdem","Tenure"]),izin=C("any",["Yıllık İzin Kalan","Kalan İzin","Leave Balance"]),egitim=C("any",["Eğitim Saati","Training Hours"])),row
def satis(r):
    mus=[r.randint(1000,9999) for _ in range(r.randint(5,300))]; b0=r.randint(100000,9000000)
    def row(i,g):
        a=r.randint(1,40); f=round(r.uniform(20,900),2); isk=r.choice([0,0,5,10,15,20])
        return dict(tarih=g,fatura=b0+i*r.randint(1,3) if False else b0+i,musteri=r.choice(mus),bolge=r.choice(["Marmara","Ege","Akdeniz","İç Anadolu","Karadeniz"]),kat=r.choice(["Mobilya","Tekstil","Elektronik","Gıda"]),adet=a,fiyat=f,isk=isk,tutar=round(a*f*(1-isk/100),2))
    return dict(tarih=C("date",["Tarih","Fatura Tarihi","Invoice Date"]),fatura=C("id",["Fatura No","Belge No","Invoice No"]),musteri=C("id",["Müşteri No","Cari Kod","Customer ID"]),bolge=C("dim",["Bölge","Region"]),kat=C("dim",["Kategori","Ürün Grubu","Category"]),adet=C("sum",["Adet","Miktar","Qty"]),fiyat=C("mean",["Birim Fiyat","B.Fiyat","Unit Price"]),isk=C("mean",["İskonto %","İsk. Oranı","Discount %"]),tutar=C("sum",["Tutar","Net Tutar","Amount"])),row
def stok(r):
    def row(i,g): return dict(kod=r.randint(100000,999999),urun="Ürün "+str(i),depo=r.choice(["Gebze","Tuzla","Esenyurt","Ankara"]),raf=r.randint(1,400),stok=r.randint(0,900),minstok=r.choice([10,20,50,100]),maliyet=round(r.uniform(5,400),2),son=d.date(2026,r.randint(1,12),r.randint(1,28)))
    return dict(kod=C("id",["Stok Kodu","Malzeme No","SKU"]),urun=C("text",["Ürün Adı","Malzeme","Item"]),depo=C("dim",["Depo","Warehouse"]),raf=C("attr",["Raf No","Raf","Bin No"]),stok=C("any",["Mevcut Stok","Stok","On Hand"]),minstok=C("any",["Min Stok","Asgari Stok","Min Level"]),maliyet=C("mean",["Birim Maliyet","Maliyet","Unit Cost"]),son=C("odate",["Son Hareket","Son Hareket Tarihi","Last Move"])),row
def okul(r):
    ogr=[r.randint(100,2999) for _ in range(r.randint(8,400))]
    def row(i,g): return dict(no=r.choice(ogr),sinif=r.choice(["9-A","9-B","10-A","10-B","11-A","12-A"]),ders=r.choice(["Matematik","Fizik","Türkçe","Tarih","İngilizce"]),notu=r.randint(20,100),dev=r.randint(0,9),yil=r.choice([2024,2025,2026]),tarih=g)
    return dict(no=C("id",["Öğrenci No","Okul No","Student ID"]),sinif=C("dim",["Sınıf","Şube","Class"]),ders=C("dim",["Ders","Subject"]),notu=C("mean",["Not","Sınav Notu","Grade"]),dev=C("any",["Devamsızlık","Devamsızlık (gün)","Absences"]),yil=C("attr",["Yıl","Öğretim Yılı","Year"]),tarih=C("odate",["Sınav Tarihi","Tarih","Exam Date"])),row
def cagri(r):
    b0=r.randint(5000000,8000000); tem=[(r.randint(100,899),kisi(r)) for _ in range(r.randint(4,40))]
    def row(i,g):
        t=r.choice(tem); return dict(tarih=g,cid=b0+i,dahili=t[0],konu=r.choice(["Fatura","Arıza","İade","Bilgi","Şikâyet"]),tem=t[1],sure=r.randint(20,1500),puan=r.randint(1,5))
    return dict(tarih=C("date",["Tarih","Çağrı Tarihi","Call Date"]),cid=C("id",["Çağrı ID","Kayıt No","Ticket ID"]),dahili=C("id",["Dahili No","Dahili","Extension"]),konu=C("dim",["Konu","Topic"]),tem=C("dim",["Temsilci","Agent"]),sure=C("any",["Süre (sn)","Görüşme Süresi","Duration"]),puan=C("mean",["Memnuniyet","Memnuniyet Puanı","CSAT"])),row
def bakim(r):
    def row(i,g): return dict(tarih=g,mak=r.randint(1,40),hat=r.choice(["Hat 1","Hat 2","Hat 3","Sorter","Konveyör"]),tip=r.choice(["Mekanik","Elektrik","Yazılım","Operatör"]),kod=r.choice([101,204,305,412,518,733,901]),durus=r.randint(3,480),mal=round(r.uniform(0,25000),2))
    return dict(tarih=C("date",["Tarih","Arıza Tarihi","Date"]),mak=C("id",["Makine No","Ekipman No","Machine No"]),hat=C("dim",["Hat","Line"]),tip=C("dim",["Arıza Tipi","Tür","Failure Type"]),kod=C("id",["Arıza Kodu","Kod","Fault Code"]),durus=C("sum",["Duruş (dk)","Duruş Süresi","Downtime"]),mal=C("sum",["Maliyet","Onarım Maliyeti","Cost"])),row
def sevk(r):
    b0=r.randint(40000,90000); pl=[f"{r.randint(1,81):02d} {r.choice('ABCDEFGH')}{r.choice('KLMNPR')} {r.randint(100,999)}" for _ in range(r.randint(5,80))]
    def row(i,g): return dict(tarih=g,sefer=b0+i,plaka=r.choice(pl),il=r.randint(1,81),posta=r.choice([34000,34310,6100,35220,16110,41400,1170]),km=r.randint(15,1400),palet=r.randint(1,33),navlun=round(r.uniform(900,42000),2),dol=r.randint(35,100))
    return dict(tarih=C("date",["Tarih","Sevk Tarihi","Ship Date"]),sefer=C("id",["Sefer No","İrsaliye No","Trip No"]),plaka=C("dim",["Plaka","Araç","Plate"]),il=C("id",["İl Kodu","Varış İl Kodu","City Code"]),posta=C("id",["Posta Kodu","PK","Zip"]),km=C("sum",["KM","Mesafe","Distance"]),palet=C("sum",["Palet","Palet Sayısı","Pallets"]),navlun=C("sum",["Navlun","Navlun Tutarı","Freight"]),dol=C("mean",["Doluluk %","Doluluk","Fill Rate"])),row
def anket(r):
    def row(i,g): return dict(no=i+1,yas=r.randint(18,65),sehir=r.choice(IL),egt=r.choice(["Lise","Ön Lisans","Lisans","Yüksek Lisans"]),s1=r.randint(1,5),s2=r.randint(1,5),s3=r.randint(1,5),s4=r.randint(1,10),tarih=g)
    return dict(no=C("id",["Katılımcı No","Sıra","Respondent"]),yas=C("mean",["Yaş","Age"]),sehir=C("dim",["Şehir","İl","City"]),egt=C("dim",["Eğitim","Education"]),s1=C("mean",["Genel Memnuniyet","S1","Q1"]),s2=C("mean",["Hız","S2","Q2"]),s3=C("mean",["İlgi","S3","Q3"]),s4=C("mean",["Tavsiye (0-10)","S4","NPS"]),tarih=C("odate",["Tarih","Yanıt Tarihi","Date"])),row
def kalite(r):
    def row(i,g): return dict(tarih=g,parti=r.choice([2412001,2412002,2412017,2411990,2412033,2412040]),vno=r.randint(1,3),mak=r.choice(["Pres 1","Pres 2","CNC 4","Enjeksiyon 2"]),olcu=round(r.gauss(25,.04),3),isi=round(r.gauss(182,6),1),uret=r.randint(200,4000),hata=r.randint(0,60))
    return dict(tarih=C("date",["Tarih","Üretim Tarihi","Date"]),parti=C("id",["Parti No","Lot No","Batch"]),vno=C("attr",["Vardiya No","Vardiya","Shift No"]),mak=C("dim",["Makine","Machine"]),olcu=C("mean",["Ölçüm (mm)","Çap","Diameter"]),isi=C("mean",["Sıcaklık","Isı (°C)","Temp"]),uret=C("sum",["Üretim Adedi","Üretim","Output"]),hata=C("sum",["Hata Adedi","Iskarta","Scrap"])),row
def banka(r):
    st=dict(b=r.uniform(5e4,5e5)); b0=r.randint(1000000,9000000)
    def row(i,g):
        t=round(r.choice([-1,-1,1])*r.uniform(50,30000),2); st["b"]=round(st["b"]+t,2)
        return dict(tarih=g,dek=b0+i*7,acik=r.choice(["Havale","EFT","POS","Maaş","Kira","Fatura"])+" "+str(r.randint(1,99)),tip=r.choice(["Havale","EFT","POS","Virman"]),tutar=t,bakiye=st["b"])
    return dict(tarih=C("date",["Tarih","İşlem Tarihi","Date"]),dek=C("id",["Dekont No","Fiş No","Receipt No"]),acik=C("text",["Açıklama","Description"]),tip=C("dim",["İşlem Tipi","Tür","Type"]),tutar=C("sum",["Tutar","İşlem Tutarı","Amount"]),bakiye=C("attr",["Bakiye","Kalan Bakiye","Balance"])),row
def web(r):
    kam=[r.randint(10000,99999) for _ in range(12)]
    def row(i,g):
        s=r.randint(20,9000); return dict(tarih=g,kanal=r.choice(["Organic","Paid","Email","Social","Direct"]),ulke=r.choice(["TR","DE","US","GB","NL"]),kam=r.choice(kam),ses=s,kul=int(s*r.uniform(.6,.95)),bounce=round(r.uniform(.2,.8),3),sure=round(r.uniform(30,400),1),gelir=round(s*r.uniform(0,3),2),yil=g.year)
    return dict(tarih=C("date",["Date","Day","Tarih"]),kanal=C("dim",["Channel","Kanal"]),ulke=C("dim",["Country","Ülke"]),kam=C("id",["Campaign ID","Kampanya No"]),ses=C("sum",["Sessions","Oturum"]),kul=C("sum",["Users","Kullanıcı"]),bounce=C("mean",["Bounce Rate","Hemen Çıkma Oranı"]),sure=C("mean",["Avg Session Duration","Ort. Oturum Süresi"]),gelir=C("sum",["Revenue","Gelir"]),yil=C("attr",["Year","Yıl"])),row
def enerji(r):
    say={r.randint(10000000,99999999):r.uniform(1e4,9e5) for _ in range(r.randint(3,50))}; tes={k:r.choice(["Gebze DC","Tuzla DC","Ankara DC","Merkez Ofis"]) for k in say}
    def row(i,g):
        k=r.choice(list(say)); t=round(r.uniform(40,2600),1); say[k]=round(say[k]+t,1)
        return dict(tarih=g,sayac=k,tesis=tes[k],endeks=say[k],tuk=t,gf=round(r.uniform(.82,.99),3),isi=round(r.gauss(18,8),1))
    return dict(tarih=C("date",["Tarih","Okuma Tarihi","Reading Date"]),sayac=C("id",["Sayaç No","Abone No","Meter ID"]),tesis=C("dim",["Tesis","Lokasyon","Site"]),endeks=C("attr",["Endeks","Sayaç Endeksi","Meter Reading"]),tuk=C("sum",["Tüketim (kWh)","Tüketim","Consumption"]),gf=C("mean",["Güç Faktörü","Cos φ","Power Factor"]),isi=C("mean",["Dış Sıcaklık","Sıcaklık","Outside Temp"])),row
def isler(r):
    def row(i,g): return dict(no=4000+i,bas="Görev "+str(i),durum=r.choice(["Açık","Devam ediyor","Bitti","Beklemede"]),sor=kisi(r),acilis=g,termin=g+d.timedelta(days=r.randint(1,60)),onc=r.randint(1,5),saat=r.choice([1,2,4,8,16,40]),sprint=r.randint(1,30),ilr=r.choice([0,10,25,50,75,100]))
    return dict(no=C("id",["İş No","Kayıt No","Task ID"]),bas=C("text",["Başlık","Görev","Title"]),durum=C("dim",["Durum","Status"]),sor=C("dim",["Sorumlu","Atanan","Assignee"]),acilis=C("date",["Açılış","Açılış Tarihi","Created"]),termin=C("odate",["Termin","Bitiş Tarihi","Due"]),onc=C("attr",["Öncelik","Priority"]),saat=C("any",["Tahmini Saat","Efor","Estimate"]),sprint=C("attr",["Sprint No","Sprint"]),ilr=C("mean",["İlerleme %","Tamamlanma","Progress"])),row
def uretim(r):
    def row(i,g):
        p=r.randint(500,9000); return dict(tarih=g,urun=r.choice(["A-100","A-200","B-150","C-300","D-050"]),hat=r.choice(["Hat 1","Hat 2","Hat 3"]),plan=p,fiili=int(p*r.uniform(.7,1.1)),oee=round(r.uniform(45,92),1))
    return dict(tarih=C("date",["Tarih","Üretim Tarihi","Date"]),urun=C("dim",["Ürün","Mamul","Product"]),hat=C("dim",["Hat","Line"]),plan=C("sum",["Plan","Planlanan","Planned"]),fiili=C("sum",["Fiili","Gerçekleşen","Actual"]),oee=C("mean",["OEE %","OEE","Verimlilik"])),row
def eticaret(r):
    mus=[r.randint(300000,999999) for _ in range(r.randint(10,5000))]
    def row(i,g): return dict(tarih=g,sip=r.randint(1000000000,9999999999),mus=r.choice(mus),kargo=r.choice(["Aras","Yurtiçi","MNG","PTT"]),sehir=r.choice(IL),tutar=round(r.uniform(40,6000),2),kucret=r.choice([0,0,39.9,59.9,79.9]),puan=r.randint(1,5),gun=r.randint(1,9))
    return dict(tarih=C("date",["Sipariş Tarihi","Tarih","Order Date"]),sip=C("id",["Sipariş No","Order ID"]),mus=C("id",["Müşteri ID","Üye No","Customer ID"]),kargo=C("dim",["Kargo","Kargo Firması","Carrier"]),sehir=C("dim",["Şehir","İl","City"]),tutar=C("sum",["Tutar","Sepet Tutarı","Order Total"]),kucret=C("sum",["Kargo Ücreti","Shipping Fee"]),puan=C("mean",["Puan","Değerlendirme","Rating"]),gun=C("mean",["Teslim Süresi (gün)","Teslim Günü","Delivery Days"])),row
ALAN=dict(depo=depo,personel=personel,satis=satis,stok=stok,okul=okul,cagri=cagri,bakim=bakim,sevk=sevk,anket=anket,kalite=kalite,banka=banka,web=web,enerji=enerji,isler=isler,uretim=uretim,eticaret=eticaret)
BOY=[12,40,150,600,2500,10000,40000,150000]
def trnum(v): 
    s=f"{v:,.2f}".replace(",","X").replace(".",",").replace("X","."); return s
def uret(idx,seed,out):
    r=random.Random(seed); alan=list(ALAN)[idx%len(ALAN)]; cols,row=ALAN[alan](r)
    n=r.choice(BOY) if idx>=len(ALAN)*len(BOY) else BOY[(idx//len(ALAN)+idx)%len(BOY)]
    n=int(n*r.uniform(.8,1.3))
    gun=max(2,min(700,n//r.choice([1,3,10,40]) or 2)); g0=d.date(2026,12,20)-d.timedelta(days=gun)
    rows=[row(i,g0+d.timedelta(days=int(i*gun/n))) for i in range(n)]
    keys=list(cols); r.shuffle(keys) if r.random()<.5 else None
    duz=r.random()<.12; adlar={k:(f"Sütun {j+1}" if duz else r.choice(cols[k]["names"])) for j,k in enumerate(keys)}
    if len(set(adlar.values()))<len(adlar): adlar={k:cols[k]["names"][0] for k in keys}
    bos=r.choice([0,0,0,.01,.05]); kirli=r.random()<.15; toplamsatir=r.random()<.15 and n<=10000
    fmt="xlsx" if (n<=10000 and r.random()<.7) else r.choice(["csv_tr","csv_en"])
    metinsayi=r.random()<.12 and fmt!="csv_en"
    dogru={k:dict(role=cols[k]["role"],ad=adlar[k]) for k in keys}; top={k:0.0 for k in keys if cols[k]["role"] in("sum","any","mean","attr")}; say={k:0 for k in top}
    para=[k for k in keys if cols[k]["role"]=="sum" and any(isinstance(x[k],float) for x in rows[:20])]
    yaz=[]
    for x in rows:
        L=[]
        for k in keys:
            v=x[k]; ro=cols[k]["role"]
            if bos and ro in("sum","any","mean","dim") and r.random()<bos: L.append(None); continue
            if k in top: top[k]+=v; say[k]+=1
            if kirli and ro=="dim" and r.random()<.03: v=r.choice([v.lower(),v+" ",v.upper()])
            L.append(v)
        yaz.append(L)
    if toplamsatir:
        ilkdim=next((k for k in keys if cols[k]["role"]=="dim"),None)
        if ilkdim: yaz.append([("Genel Toplam" if k==ilkdim else (round(top[k],2) if cols[k]["role"]=="sum" else None)) for k in keys])
        else: toplamsatir=False
    yol=os.path.join(out,f"{idx:03d}_{alan}_{n}."+("xlsx" if fmt=="xlsx" else "csv"))
    def h(k,v):
        if v is None: return None
        if metinsayi and k in para and isinstance(v,(int,float)): return trnum(v)+" TL"
        return v
    if fmt=="xlsx":
        wb=Workbook(write_only=True); ws=wb.create_sheet("Veri"); ws.append([adlar[k] for k in keys])
        for L in yaz: ws.append([h(k,v) for k,v in zip(keys,L)])
        wb.save(yol)
    else:
        tr=fmt=="csv_tr"; tf=r.choice(["%d.%m.%Y","%Y-%m-%d"]) if tr else r.choice(["%Y-%m-%d","%m/%d/%Y"])
        def s(k,v):
            v=h(k,v)
            if v is None: return ""
            if isinstance(v,d.date): return v.strftime(tf)
            if isinstance(v,float): return (repr(v).replace(".",",") if tr else repr(v))
            return str(v)
        with open(yol,"w",newline="",encoding="utf-8-sig") as f:
            w=csv.writer(f,delimiter=";" if tr else ","); w.writerow([adlar[k] for k in keys])
            for L in yaz: w.writerow([s(k,v) for k,v in zip(keys,L)])
    meta=dict(dosya=os.path.basename(yol),alan=alan,n=n,fmt=fmt,duzbaslik=duz,bos=bos,kirli=kirli,toplamsatir=toplamsatir,metinsayi=metinsayi,kol=dogru,toplam={k:round(v,4) for k,v in top.items()},dolu=say,seed=seed)
    json.dump(meta,open(yol+".json","w",encoding="utf-8"),ensure_ascii=False)
    return meta
if __name__=="__main__":
    out=sys.argv[1]; adet=int(sys.argv[2]); os.makedirs(out,exist_ok=True)
    for i in range(adet):
        m=uret(i,20261225+i,out)
    print("tamam",adet)
