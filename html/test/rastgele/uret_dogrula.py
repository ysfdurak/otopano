# Doğrulama kümesi: kurallar ayarlanırken hiç bakılmayan 4 tür + eski türlerin yeni tohumlu dosyaları.
import uret, os, sys, random, datetime as d
C=uret.C; kisi=uret.kisi
def hastane(r):
    dr=[(r.randint(2000,9999),"Dr. "+kisi(r)) for _ in range(r.randint(4,30))]
    def row(i,g):
        x=r.choice(dr); return dict(tarih=g,prot=r.randint(20000000,29999999),dno=x[0],dr=x[1],pol=r.choice(["Dahiliye","KBB","Göz","Ortopedi","Cildiye"]),bek=r.randint(0,95),muay=r.randint(4,40),ucret=r.choice([0,0,350,600,950]),oda=r.randint(101,460))
    return dict(tarih=C("date",["Randevu Tarihi","Tarih","Visit Date"]),prot=C("id",["Protokol","Protokol No","Visit ID"]),dno=C("id",["Hekim Sicil","Diploma No","Doctor ID"]),dr=C("dim",["Hekim","Doktor","Doctor"]),pol=C("dim",["Poliklinik","Bölüm","Clinic"]),bek=C("mean",["Bekleme (dk)","Bekleme Süresi","Wait Time"]),muay=C("any",["Muayene (dk)","Muayene Süresi","Visit Length"]),ucret=C("sum",["Ücret","Katkı Payı","Fee"]),oda=C("attr",["Oda","Oda No","Room"])),row
def filo(r):
    ar={f"34 {r.choice('ABCDEF')}{r.choice('KLMN')} {r.randint(100,999)}":[r.uniform(2e4,3e5),r.randint(2012,2025)] for _ in range(r.randint(4,60))}
    def row(i,g):
        k=r.choice(list(ar)); km=r.randint(40,900); ar[k][0]+=km; l=round(km*r.uniform(.06,.11),1)
        return dict(tarih=g,plaka=k,model=ar[k][1],km=int(ar[k][0]),yol=km,litre=l,tutar=round(l*r.uniform(42,47),2),ist=r.choice([1203,1877,2210,3054,4400,5120]))
    return dict(tarih=C("date",["Tarih","Yakıt Tarihi","Date"]),plaka=C("dim",["Plaka","Araç","Vehicle"]),model=C("attr",["Model Yılı","Model","Model Year"]),km=C("attr",["Km Sayacı","Gösterge","Odometer"]),yol=C("sum",["Yapılan Km","Mesafe","Trip Km"]),litre=C("sum",["Litre","Yakıt (lt)","Liters"]),tutar=C("sum",["Tutar","Yakıt Tutarı","Fuel Cost"]),ist=C("id",["İstasyon Kodu","Bayi","Station"])),row
def kutuphane(r):
    uye=[r.randint(10000,99999) for _ in range(r.randint(6,900))]
    def row(i,g): return dict(tarih=g,uye=r.choice(uye),isbn=r.randint(9780000000000,9789999999999),tur=r.choice(["Roman","Tarih","Bilim","Çocuk","Şiir"]),sube=r.choice(["Merkez","Kadıköy","Bornova","Çankaya"]),gun=r.randint(1,45),gecikme=r.choice([0,0,0,2,5,11]),ceza=r.choice([0,0,0,10,25,55]),basim=r.randint(1950,2026),sayfa=r.randint(60,900))
    return dict(tarih=C("date",["Ödünç Tarihi","Tarih","Loan Date"]),uye=C("id",["Üye No","Kart No","Member ID"]),isbn=C("id",["ISBN","Barkod"]),tur=C("dim",["Tür","Kategori","Genre"]),sube=C("dim",["Şube","Kütüphane","Branch"]),gun=C("any",["Ödünç Günü","Kalma Süresi","Days Out"]),gecikme=C("any",["Gecikme (gün)","Gecikme","Days Late"]),ceza=C("sum",["Ceza","Ceza Tutarı","Fine"]),basim=C("attr",["Basım Yılı","Yayın Yılı","Pub Year"]),sayfa=C("any",["Sayfa","Sayfa Sayısı","Pages"])),row
def spor(r):
    def row(i,g): return dict(uye=50000+i,ad=kisi(r)+" "+str(i),paket=r.choice(["Aylık","3 Aylık","Yıllık","Öğrenci"]),sube=r.choice(["Avcılar","Bakırköy","Beşiktaş"]),kayit=g,aidat=r.choice([900,1200,2400,7900]),giris=r.randint(0,26),boy=r.randint(150,198),kilo=round(r.uniform(48,120),1),dolap=r.randint(1,300),yas=r.randint(16,70))
    return dict(uye=C("id",["Üye No","Üyelik No","Member No"]),ad=C("text",["Ad Soyad","Üye","Name"]),paket=C("dim",["Paket","Üyelik Tipi","Plan"]),sube=C("dim",["Şube","Kulüp","Club"]),kayit=C("odate",["Kayıt Tarihi","Başlangıç","Join Date"]),aidat=C("any",["Aidat","Ücret","Fee"]),giris=C("any",["Aylık Giriş","Giriş Sayısı","Visits"]),boy=C("mean",["Boy (cm)","Boy","Height"]),kilo=C("mean",["Kilo","Ağırlık","Weight"]),dolap=C("attr",["Dolap No","Dolap","Locker"]),yas=C("mean",["Yaş","Age"])),row
if __name__=="__main__":
    out=sys.argv[1]; os.makedirs(out,exist_ok=True); tum=dict(uret.ALAN)
    uret.ALAN=dict(hastane=hastane,filo=filo,kutuphane=kutuphane,spor=spor)
    for i in range(40): uret.uret(i if i<32 else i+1000,770000+i,out)
    for f in os.listdir(out):
        if f[:1].isdigit(): os.rename(os.path.join(out,f),os.path.join(out,"y"+f))
    uret.ALAN=tum
    for i in range(80): uret.uret(i+2000,990000+i*7,out)
