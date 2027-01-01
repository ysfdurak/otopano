"""10E4, 1E5 gibi kodlar eklentide A-1 gibi işlenir (1 Ocak 2027): aynı veri iki yazımla aynı özeti, aynı kırılımı verir; özet süzgecinden 1E5 seçilince
hücre 100000'e dönmez. Başında ya da sonunda boşluk olan kod (" 1E5 ", " 007 ") "(temiz)" kopyada yazı kalır, özet boşluksuz dosyayla aynı çıkar. Web yarısı: html/test/eslesme.js. Kullanım: python3 excel/test/ar/uslu_kod.py"""
import csv,pathlib,re,subprocess,sys
AR=pathlib.Path(__file__).resolve().parent;D=AR.parents[2]/'html/test/oz'
U=['10E4','1E5','2E3','7E2','31E4','5E1'];M=['A-1','B-2','C-3','D-4','E-5','F-6'];bad=0
def ok(k,t,x=None):
    global bad
    if not k: bad+=1
    print(('ok   ' if k else 'HATA ')+t+('' if k else ' -> '+repr(x)))
r=list(csv.reader(open(D/'1_satis.csv',encoding='utf-8-sig'),delimiter=';'));i=r[0].index('Şehir');s=sorted({x[i] for x in r[1:]});assert len(s)==len(U);kt=r[0].index('Kategori');kat=sorted({x[kt] for x in r[1:]})[:2]   # iki kategori yeter (süre)
Z=['007','1E5','2E3','012','31E4','5E1']   # boşluklu dosya; ikinci adı aynı kodların boşluksuzu
ad=['gecici_uslu.csv','gecici_metin.csv','gecici_bosluklu.csv','gecici_bosluksuz.csv']
try:
    for f,K in zip(ad,(U,M,Z,Z)):
        m=dict(zip(s,K))
        with open(D/f,'w',encoding='utf-8',newline='') as h: csv.writer(h,delimiter=';').writerows([r[0][:i]+['Raf']+r[0][i+1:]]+[x[:i]+[m[x[i]] if f!=ad[2] or q%3 else ' '+m[x[i]]+' ']+x[i+1:] for q,x in enumerate(r[1:]) if x[kt] in kat])
    c=subprocess.run([sys.executable,str(AR/'runoz.py'),*ad],capture_output=True,text=True,timeout=900)
finally:
    for f in ad: (D/f).unlink(missing_ok=True)
b=dict(re.findall(r'===== (\S+)\n(.*?)(?=\n=====|\Z)',c.stdout,re.S));u,m=b.get(ad[0],''),b.get(ad[1],'')
ok('BITTI' in u and 'BITTI' in m,'iki özet de kuruldu',(c.stderr[-800:],u[-300:]))
for a,k in sorted(zip(U,M),key=lambda z:-len(z[0])): u=re.sub(r'(?<![\dE])'+a+r'(?!\d)',k,u)
sat=lambda t:[l.strip() for l in t.split('\n') if l.strip() and not l.startswith('ROL|')]
x,y=sat(u),sat(m);fark=[(p,q) for p,q in zip(x,y) if p!=q]
ok(len(y)>20 and len(x)==len(y) and not fark,'10E4 kodlu dosya A-1 kodlu dosyayla aynı özeti verir',(len(x),len(y),fark[:3]))
z=next((l for l in x if l.startswith('SUZ1|')),'');ok(z.startswith('SUZ1|B-2|') and float(z.split('|')[2])>0,'süzgeçten seçilen 1E5 kod kalır, toplamı sıfırlanmaz',z[:200])
rol=next((l for l in u.split('\n') if l.startswith('ROL|')),'');ok('kırılım: Raf' in rol,'kod sütunu kırılımda',rol[:200])
b1,b2=b.get(ad[2],''),b.get(ad[3],'');t=next((l for l in b1.split('\n') if l.startswith('TEMIZ_SAYI|')),'')
ok('BITTI' in b1 and 'BITTI' in b2 and 'Veri (temiz)' in b1,'boşluklu kodlu dosyanın özeti "(temiz)" kopyadan kuruldu',b1[:300])
ok(t.startswith('TEMIZ_SAYI|0|'),'" 1E5 " ve " 007 " temizlenince yazı kalır, 100000 ve 7 olmaz',t)
at=lambda q:[l.replace('Veri (temiz)','Veri') for l in sat(q) if not l.startswith('TEMIZ_SAYI')]
x,y=at(b1),at(b2);fark=[(p,q) for p,q in zip(x,y) if p!=q];ok(len(y)>20 and len(x)==len(y) and not fark,'boşluklu dosya boşluksuz dosyayla aynı özeti verir',(len(x),len(y),fark[:4]))
# 012 ile 12, 1E5 ile 10E4, son hanesi farklı iki SSCC; 12'lerin bir kısmı sayı hücresi. LibreOffice bunları zaten ayırır, formülü Excel'in kuralıyla benzetim denetler
import os,tempfile;sys.path.insert(0,str(AR.parent));import sumifs_benzet as sb
sb.olcum();ik=D/'gecici_ikiz.xlsx';kay=tempfile.mkdtemp()+'/ozet.xlsx';T=sb.uret(ik)
try: c=subprocess.run([sys.executable,str(AR/'runoz.py'),ik.name],capture_output=True,text=True,timeout=600,env={**os.environ,'OZKAYIT':kay})
finally: ik.unlink(missing_ok=True)
ok('BITTI' in c.stdout and 'kırılım: Raf' in c.stdout,'aynı sayıya düşen kodlu dosyanın özeti kuruldu',(c.stderr[-500:],c.stdout[:300]))
g,h=sb.denetle(kay,'Raf');ok(g>=20 and not h,'özetin her formülü yalnız kendi kodunu sayar, kırılım toplamı genel toplamı verir (Excel kuralıyla, tr ve en)',(g,h[:4]))
l=next((l for l in c.stdout.split('\n') if l.startswith('SUZ1|')),'|||').split('|');ok((l[1],2026,12) in T and float(l[2])==T[l[1],2026,12],'süzgeçten seçilen 12, sayı ve metin hücreleri birlikte sayar, 012 ayrı',l[:4])
# Pano yardımcı tabloları aynı kodlarla; kaynakta değişen ve alta eklenen kodun anahtarı da değişir
sb.uret(ik,[k for k in sb.KODLAR if k!=int(sb.BUYUK)]);kay=tempfile.mkdtemp()+'/pano.xlsx'   # sayı ve metin yazılışı aynı olan barkod anahtarı değere çevirir; burada formül denenir
try: c=subprocess.run([sys.executable,str(AR/'runoz.py'),ik.name],capture_output=True,text=True,timeout=600,env={**os.environ,'OZKAYIT':kay,'OZBAS':'pano.bas'})
finally: ik.unlink(missing_ok=True)
g,h=sb.denetle(kay,'Raf');ok('BITTI' in c.stdout and g>=60 and not h,'pano tablolarının her formülü yalnız kendi kodunu sayar',(g,h[:3],c.stdout[-300:]))
ok('CANLI|k|YENI1|k|YENI2' in c.stdout,'kaynakta değişen ve alta eklenen kodun anahtarı formülle değişir',[l for l in c.stdout.split('\n') if 'CANLI' in l])
# 5.200 rastgele sütun: kararı (TwinCol) ve anahtar sütununu (KeyEnsure) eklentinin kendisi yazar, benzetim her kodun yalnız kendi satırını tuttuğunu denetler
import json;ham=tempfile.mkdtemp()+'/ham.json';S=sb.sutunlar(5200,20270101);json.dump(S,open(ham,'w'));bos=D/'gecici_ham.csv';bos.write_text('A;B\n1;2\n')
try: c=subprocess.run([sys.executable,str(AR/'runoz.py'),bos.name],capture_output=True,text=True,timeout=600,env={**os.environ,'OZHAM':ham,'OZBAS':'olcut.bas'})
finally: bos.unlink(missing_ok=True)
L=[l for l in c.stdout.split('\n') if l.startswith(('ANAHTAR|','DUZ|'))]
n,h=sb.anahtar_denetle(L,S) if len(L)==len(S) else (0,[]);m,h2,z=sb.rastgele(S,[-1 if l[0]=='A' else 0 for l in L],{}) if len(L)==len(S) else (0,[c.stdout[-300:]+c.stderr[-300:]],{})
ok(n>3800 and n+m>5000 and not h and not h2,f'{n} rastgele karışan sütunda anahtar, {m} düz sütunda ölçüt yalnız kendi satırını tutar, toplam tutar ({z})',(h[:3],h2[:3]))
print('TAMAM' if not bad else f'{bad} HATA');sys.exit(1 if bad else 0)
