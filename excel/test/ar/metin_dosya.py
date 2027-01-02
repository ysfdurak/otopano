"""Dosya birleştirmede .csv ve .txt: "012", "1E5" ve uzun barkod yazı kalır; UTF-8, 1254 ve UTF-16, ayraç ve tırnak içinde satır sonu doğru okunur.
Excel .csv uzantısında sütun türü ayarını yok sayar; eklenti dosyayı kendisi okur (Otopano.vba MetinKitap). Beklenen: Python csv modülü.
Kullanım: python3 excel/test/ar/metin_dosya.py [--ornek <klasör>]   (--ornek: gerçek Excel denemesinin iki dosyasını yazar)"""
import csv,io,os,pathlib,random,re,subprocess,sys,tempfile
AR=pathlib.Path(__file__).resolve().parent;D=AR.parents[2]/'html/test/oz';bad=0
def ok(k,t,x=None):
    global bad
    if not k: bad+=1
    print(('ok   ' if k else 'HATA ')+t+('' if k else ' -> '+repr(x)))
BAS=['Tarih','Raf','Barkod','Açıklama','Tutar']
A=[['01.12.2026','012','386900000000000011','Şişe, 1 L','1.234,50'],['02.12.2026','12','386900000000000028','Kutu "büyük"','50,00'],['03.12.2026','1E5','8690000000017','İki\nsatır','1.000,25'],
   ['15.12.2026','10E4','0012345678905','Ağ; ip','75,10'],['20.12.2026','012','386900000000000011','=5','-20,00']]
B=[['05.01.2027','012','386900000000000011','Çivi','2.000,00'],['06.01.2027','1E5','386900000000000028','10-5','10,10'],['07.01.2027','12','8690000000017','Vida','3,75'],['13.01.2027','10E4','0012345678905','Ğıdık','1,00'],['21.01.2027','007','386900000000000028','%5','99,99']]
def yaz(s,d,nl='\r\n'):
    f=io.StringIO();csv.writer(f,delimiter=d,lineterminator=nl).writerows(s);return f.getvalue()
def ornek(k): (k/'kodlar-aralik.csv').write_bytes(yaz([BAS]+A,';').encode('utf-8-sig'));(k/'kodlar-ocak.csv').write_bytes(yaz([BAS]+B,',').encode('cp1254'))
if len(sys.argv)>2 and sys.argv[1]=='--ornek': ornek(pathlib.Path(sys.argv[2]));sys.exit()
k=pathlib.Path(tempfile.mkdtemp());ornek(k);DS=[]   # (önek, dosya, beklenen satırlar)
DS+=[('+','kodlar-aralik.csv',[BAS]+A),('+','kodlar-ocak.csv',[BAS]+B)]
def ek(o,ad,bayt,bek): (k/ad).write_bytes(bayt);DS.append((o,ad,bek))
ek('+','utf8 imzasiz.csv',yaz([BAS]+A,';','\n').encode(),[BAS]+A)
ek('+','sekmeli.txt',yaz([BAS]+A,'\t').encode('utf-16'),[BAS]+A)
ek('+','sep.csv',b'sep=;\r\n'+yaz([BAS]+B,';').encode(),[BAS]+B)
ek('+','eski mac.csv',yaz([BAS]+B,';','\r').encode('cp1254'),[BAS]+B)
ek('+','bos.csv',b'',[])
ek('+','emoji.csv','Ad;Kod\n😀 ünlü €;0070\n'.encode(),[['Ad','Kod'],['😀 ünlü €','0070']])
ek('+','eksik satir.csv','A;B;C\n1;;\n\n2;05\n'.encode(),[['A','B','C'],['1','',''],[],['2','05']])
ek('+','acik tirnak.csv','Ad;Boy\n"5 inç;012\nçivi;3\n'.encode(),[['Ad','Boy'],['"5 inç','012'],['çivi','3']])
ek('+','gec 1254.csv',('Kod;Ad\n'+'012;a\n'*60000).encode()+'013;ığüşöç\n'.encode('cp1254'),[['Kod','Ad']]+[['012','a']]*60000+[['013','ığüşöç']])
r=random.Random(5)
for i in range(300):
    d=r.choice(';;,\t');S=[[''.join(r.choice('0015E.,;\t"\nçĞıİş =-% a') for _ in range(r.randint(0,7))) for _ in range(r.randint(2,5))] for _ in range(r.randint(1,7))]
    S[0]=['K%d'%j for j in range(6)]   # başlık ayracı belirler
    S=[S[0]*3]+S[1:]
    t=yaz(S,d,r.choice(['\n','\r\n']));
    if t.count(d)<=max(t.count(x) for x in ';,\t' if x!=d)+1: continue
    ek('-',f'r{i}.csv',t.encode(r.choice(['utf-8','utf-8-sig','cp1254'])),S)
(k/'liste.txt').write_text(''.join(f'{o}{k/f}\n' for o,f,_ in DS),encoding='utf-8')
g=D/'gecici_metin_d.csv';g.write_text('A;B\n1;2\n')
try: c=subprocess.run([sys.executable,str(AR/'runoz.py'),g.name],capture_output=True,text=True,timeout=600,env={**os.environ,'OZBAS':'metin.bas','MDLISTE':str(k/'liste.txt'),
  # LibreOffice'te dilimleyici ve tablo nesnesi yok (run_flow.py ile aynı)
  'OZDEGIS':'For i = wb.SlicerCaches.Count To 1 Step -1=>For i = 0 To 1 Step -1||Set lo = wsD.ListObjects.Add(1, rng, , 1)=>||lo.Name = "tbl" & sg=>'}).stdout
finally: g.unlink(missing_ok=True)
ok('BITTI' in c and 'HATA|' not in c,'bütün dosyalar açıldı',c[-500:])
coz=lambda s:''.join(chr(int(x)) for x in s.split('.')[1:]).encode('utf-16','surrogatepass').decode('utf-16')
P=re.split(r'(?m)^DOSYA\|',c)[1:];fark=[];tur=set()
for (o,f,S),p in zip(DS,P):
    L=p.split('\n');H={}
    for l in L[1:]:
        if l.startswith('H|'): _,a,b,t,v=l.split('|');H[int(a),int(b)]=coz(v);tur.add(t)
        elif not l.startswith('H|'): break
    bek={(a,b):v.replace('\r\n','\n') for a,s in enumerate(S,1) for b,v in enumerate(s,1) if v}
    # Dosya baştan boş satır ya da sütunla başlıyorsa okunan alan kaymaz: burada ilk hücre hep dolu
    if H!=bek: fark.append((f,[(x,H.get(x),bek.get(x)) for x in sorted(H.keys()|bek.keys()) if H.get(x)!=bek.get(x)][:3]))
ok(len(P)==len(DS)>200 and not fark,f'{len(DS)} dosyanın her hücresi Python csv modülüyle aynı',(len(P),len(DS),len(fark),fark[:3]))
ok(tur=={'String'} and 'DONER|' not in c,'012, 1E5, barkod, tarih ve tutar yazı olarak okunur, hiçbiri sayıya dönmez',(tur,re.findall('DONER.*',c)[:3]))
M=[l.split('|')[1:] for l in c.split('\n') if l.startswith('BIRLESIK|')];bk={(x[1],x[2]) for x in A+B}
gr={(m[1].split(':',1)[1],m[2].split(':',1)[1]) for m in M[1:] if len(m)>4};tp=sum(float(m[4].split(':')[1]) for m in M[1:] if m[4].startswith('Double'))
ok(len(M)==11 and gr==bk and abs(tp-sum(float(x[4].replace('.','').replace(',','.')) for x in A+B))<.01 and all(m[1].startswith('String') and m[2].startswith('String') and m[0].startswith(('Date','Double')) for m in M[1:]),
   'iki csv birleşince kodlar yazı, tarih tarih, tutar sayı; toplam tutar',(tp,bk-gr,M[:4]))
ok('UZUN|32767|32767|\'=|\'012' in c,'32.767 harfli hücre öneksiz yazılır, öteki metinler önekli',re.findall('UZUN.*',c))
if bad: print('\n'.join(l for l in c.split('\n') if l.startswith(('SAYFA|','KONTROL|','RAPOR|'))))
print('TAMAM' if not bad else f'{bad} HATA');sys.exit(1 if bad else 0)
