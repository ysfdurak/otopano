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
# 012 ile 12, 1E5 ile 10E4, son hanesi farklı iki SSCC; 12'lerin bir kısmı sayı hücresi. LibreOffice bunları zaten ayırır: karışma kararı Excel kuralıyla
# hazırlanan sayım tablosundan (OZSAY) verilir, kalan SUMIFS'leri benzetim denetler, SUMPRODUCT'ların sonucu bağımsız toplamla karşılaştırılır
import os,tempfile;sys.path.insert(0,str(AR.parent));import sumifs_benzet as sb
sb.olcum();ik=D/'gecici_ikiz.xlsx';kl=tempfile.mkdtemp();T=sb.uret(ik);sb.say_yaz(ik,kl+'/say.txt');open(kl+'/bos.txt','w').close()
def kos(say,cikti,**e): return subprocess.run([sys.executable,str(AR/'runoz.py'),ik.name],capture_output=True,text=True,timeout=600,env={**os.environ,'OZSAY':kl+'/'+say,'OZKAYIT':kl+'/'+cikti,'OZBAS':'tam.bas',**e}).stdout
try: eski=kos('bos.txt','eski.xlsx');yeni=kos('say.txt','yeni.xlsx');yapi=kos('say.txt','yapi.xlsx',OZYAPI='1')
finally: ik.unlink(missing_ok=True)
ok('BITTI' in yeni and 'kırılım: Raf' in yeni and 'SAYIYOK' not in yeni,'aynı sayıya düşen kodlu dosyanın özeti ve panoları kuruldu',yeni[-400:])
q=(re.findall(r'ESIK\|(\d+)\|(\d+)',yeni) or [(0,1)])[0];ok(int(q[0])>0 and q[0]==q[1],'aynı pano ikinci kez kurulunca karışan çağrılar iki kat sayılmaz',q)
n,d,w,h=sb.fark(kl+'/eski.xlsx',kl+'/yeni.xlsx');ok(n>500 and d>100 and w>50 and not h,f'{n} formülden yalnız karışan etiketlerin {d} formülü değişir; süzgeçli {w} formül eski çağrıyı aynen içerir',h[:3])
n,h=sb.deger_fark(kl+'/eski.xlsx',kl+'/yeni.xlsx');ok(n>100 and not h and 'ayrılamadı' not in yeni,f'{n} değişen formül kurulumda 1.3.6 ile aynı değeri verir (LibreOffice kodları zaten ayırır), hiçbiri geri alınmadı',(n,h[:4]))
g,h=sb.denetle(kl+'/yeni.xlsx','Raf',yerler=('tr',));ok(g>=40 and not h,'kalan SUMIFS formülleri yalnız kendi kodunu sayar (Excel kuralıyla)',(g,h[:3]))
g,h=sb.denetle(kl+'/eski.xlsx','Raf',yerler=('tr',));ok(len(h)>50,'denetim kapalıyken benzetim hatayı görür',(g,len(h)))
A={sb.lo(k):sb.etiket(k) for k in sb.KODLAR};top=lambda k,y=None:sum(v for (e,q,_),v in T.items() if e==A[k] and y in(None,q))
def tablo(c,ad): return {l.split('|')[2]:l.split('|')[3:] for l in c.split('\n') if l.startswith(f'TAB|{ad}|')}
bek={'lollipop':lambda k:[top(k)],'pareto':lambda k:[top(k)],'slope':lambda k:[top(k,2025),top(k,2026)],'bubble':lambda k:[top(k)/48,top(k),48],'tBar':lambda k:[48]}
for a,f in bek.items():
    t=tablo(yeni,a);y=[(k,v) for k,v in t.items() if k in A and [round(float(x),2) for x in v[:len(f(k))]]!=[round(x,2) for x in f(k)]]
    ok(len([k for k in t if k in A])>=8 and not y,f'{a}: her kod kendi toplamını gösterir',(len(t),y[:3]))
S={l.split('|')[1]:float(l.split('|')[2]) for l in yeni.split('\n') if l.startswith('SUZ|')};S={next(sb.lo(x) for x in sb.KODLAR if isinstance(x,sb.dt.date)) if k=='46154' else k:v for k,v in S.items()}
y=[(k,v,T[A[k],2026,12]) for k,v in S.items() if v!=T[A[k],2026,12]];ok(len(S)==len(sb.KODLAR) and not y,'süzgeçten seçilen her kod yalnız kendi toplamını verir',(len(S),y[:4]))
Y=[dict(x.split('=') if x.count('=')==1 else ('=5',x[3:]) for x in l.split('|')[3:])|{'hata':l.split('|')[2]} for l in yapi.split('\n') if l.startswith('DURUM|')]
# Silinen 12. satır SSCC ...28'in 60.700'lük satırıdır; öteki işlemler hiçbir toplamı değiştirmez
E={sb.lo(k):str(top(sb.lo(k))) for k in sb.KODLAR}|{'hata':'0'};Z=E|{'386900000000000028':str(top('386900000000000028')-60700)}
ok(len(Y)==6 and Y[:2]==[E,E] and Y[2:]==[Z]*4,'satır ekleme, silme, sıralama, araya sütun ve ikinci pano: 20 kodun toplamı hep doğru',Y[:1] or yapi[-300:])
ok(tablo(yapi,'ikinci') and {k:v[0] for k,v in tablo(yapi,'ikinci').items()}=={k:v[0] for k,v in tablo(yapi,'lollipop').items()},'sütun eklendikten sonra kurulan ikinci pano aynı toplamları verir',tablo(yapi,'ikinci'))
# Karışan kod × 1/3 ve saatli tarih içeren ikinci kırılım; sonradan yazılan sayı hücresi; denetimi geçmeyen formül ve eşik notu
S2=(1/3,sb.dt.datetime(2026,5,12,9,30),'Mobilya');T2=sb.uret(ik,['015','15','1E5','10E4','05','5'],S2);sb.say_yaz(ik,kl+'/say.txt')
boz=lambda a,b:{'OZDEGIS':a+'=>'+b}
try:
    e2=kos('bos.txt','e2.xlsx');y2=kos('say.txt','y2.xlsx',OZYAPI='1',OZYAZ='5')
    b2=kos('say.txt','b2.xlsx',**boz('TamText = "ISNUMBER(1/("','TamText = "2*ISNUMBER(1/("'));q2=kos('say.txt','q2.xlsx',**boz('q > 200000000# Then\n','q > 1000# Then\n'));z2=kos('say.txt','z2.xlsx',**boz('q > 20000000# Then\n','q > 1000# Then\n'))
    # Denetim adımının neresi hata verirse versin özet denetimsiz kurulumla aynı kalır
    AR2='            mOS.Range("AR:AW").EntireColumn.Hidden = True\n';YZ='            TamYazF mTamHuc, s, CStr(f(a(1, i), a(2, i)))\n'
    DUS={'sayım':kos('say.txt','d1.xlsx',**boz('    rg.Formula = f\n','    rg.Formula = f\n    Err.Raise 5\n')),'süzgeç adımı':kos('say.txt','d2.xlsx',**boz(AR2,AR2+'            Err.Raise 5\n')),
         'yazma':kos('say.txt','d3.xlsx',**boz(YZ,YZ+'            If i = 40 Then Err.Raise 5\n')),
         'yeni ve eski formül de yazılamıyor':kos('say.txt','d4.xlsx',OZDEGIS='    If yeni <> mTamYaz Then cel.Formula = yeni\n=>    Err.Raise 5\n||    cel.Formula = eski\n=>    Err.Raise 5\n'),
         'etiket sayılamadı, sonra yazma':kos('say.txt','d5.xlsx',OZDEGIS=f'{YZ}=>{YZ}            If i = 40 Then Err.Raise 5\n||Private Sub TamFilters()\n=>Private Sub TamFilters()\n    mTamSus = True\n')}
finally: ik.unlink(missing_ok=True)
n,d,w,h=sb.fark(kl+'/e2.xlsx',kl+'/z2.xlsx');g,h2=sb.deger_fark(kl+'/e2.xlsx',kl+'/b2.xlsx')
ok(d>70 and not h and 'ayrılamadı' not in y2,'1/3 ve saatli tarih kırılımıyla birlikte de karışan kodların formülü çalışır, denetimden geçer',(d,h[:3],y2[-300:]))
t={tuple(l.split('|')[2:4]):float(l.split('|')[4]) for l in y2.split('\n') if l.startswith('TAB|sunburst|')}
ok(len(t)>=10 and all(v>0 for v in t.values()),'iki kırılımlı pano tablosunda sıfıra düşen hücre yok',t)
D2=[dict(x.split('=') for x in l.split('|')[3:])|{'ad':l.split('|')[1]} for l in y2.split('\n') if l.startswith('DURUM|')]
ok(len(D2)==3 and float(D2[2]['5'])==float(D2[0]['5'])+1e6 and all(D2[2][k]==D2[0][k] for k in('05','15','015','1E5')),'kurulumda yalnız yazı olan 5 koduna sonradan yazılan sayı 5 de girer, 05 değişmez',D2)
for i,(a,c) in enumerate(DUS.items(),1):
    h=[x for x in sb.ayni(kl+'/e2.xlsx',kl+f'/d{i}.xlsx') if x.startswith('Yönetici')];ok('BITTI' in c and 'OOPS' not in c and 'denetlenemedi' in c and re.search(r'denetlenemedi;[^|]*\((?:özet|formül)[^|]*: \S',c) and not h,f'denetim hata verirse ({a}) özet hücre hücre denetimsiz kurulumla aynı kalır, not adımı ve hatayı yazar',(h[:3],re.findall('NOT.*',c),c[-300:]))
    print('     ',(re.findall(r'görünebilir\. ?(\(.*)',c) or ['?'])[0][:200])
n,d,w,h=sb.fark(kl+'/e2.xlsx',kl+'/b2.xlsx');N=lambda c:next((l for l in c.split('\n') if l.startswith('NOT|')),'')
# Ortalama iki kat sayılınca değişmez; değeri doğru olduğu için kalır
ok(len(h)>=70 and not h2 and 'denetimden geçmedi' in N(b2),'yanlış sonuç veren formül geri alınır, özette not görünür',(d,len(h),h2[:3],N(b2)))
ok('satır ve kod sayısı çok fazla' in N(q2) and 'birkaç saniye' in N(z2) and 'birkaç saniye' not in N(y2),'çok satır ve yavaşlık uyarısı özetin not satırında görünür',(N(q2),N(z2)))
# "Düz tablo kurulsun mu? Evet": hata hücresi olan dosyada kodlar yeni sayfaya metin yazılır. Gerçek Excel düz yazılan "012"yi 12 yapıyordu (2 Ocak 2027)
KD=['012',12,'1E5','10E4',*sb.SSCC,'=5','10-5','10-05','%5',0.5];T3=sb.uret(ik,KD)
from openpyxl import load_workbook
w=load_workbook(ik);v=w['Veri'];[setattr(v.cell(r,2),'data_type','s') for r in range(2,v.max_row+1) if isinstance(v.cell(r,2).value,str)]
v.append([sb.dt.date(2025,1,1),'#HATA','Mobilya',0]);w.save(ik);sb.say_yaz(ik,kl+'/say.txt')
try: dz=kos('say.txt','dz.xlsx',OZBAS='duzkod.bas');dzb=kos('say.txt','dzb.xlsx',OZBAS='duzkod.bas',**boz('.Value = KeepText(outA)\n','.Value = outA\n'))
finally: ik.unlink(missing_ok=True)
G={}
for l in dz.split('\n'):
    if l.startswith('SATIR|'): _,k,_,a,b=l.split('|');G[k]=(G.get(k,(0,0))[0]+float(a),G.get(k,(0,0))[1]+float(b))
bk={sb.lo(k):(T3[sb.etiket(k),2026,12],T3[sb.etiket(k),2025,12]) for k in KD}
ok('Veri (düz)' in dz and 'BITTI' in dz and 'ayrılamadı' not in dz and G==bk,'düz tabloya "Evet" denince her kod kendi toplamını gösterir',({k:(G.get(k),bk.get(k)) for k in G|bk if G.get(k)!=bk.get(k)},dz[-300:]))
ok('DONER|' not in dz and dzb.count('DONER|')>100,'düz sayfaya yazılan kodlar metin önekli; öneksiz yazım denemede yakalanır',(re.findall('DONER.*',dz)[:3],dzb.count('DONER|')))
ok(not any('DONER|' in c for c in (eski,yeni,yapi,y2,b1,b2)),'özet ve panolarda Excel\'in çevireceği düz metin yazılmıyor',[re.findall('DONER.*',c)[:3] for c in (yeni,y2)])
src=(AR.parents[1]/'src/Otokat.vba').read_text();src='\n'.join(l.split(" '")[0] for l in src[src.index('Private Sub TamEkle('):src.index('Private Sub K2Tam(')].split('\n') if not l.lstrip().startswith("'"))
ok(not re.search(r'Evaluate|CountIf',src),'karışma kararı ve kurulum denetimi yalnız hücre formülüyle sayılır (Evaluate ve CountIfs ondalığı ABD ayracıyla okur)')
# Tam eşitlik çarpanı rastgele sütunlarda (yüzde, para, negatif, tarih, 15+ hane, joker, işleç, hata hücresi). LibreOffice mantıksal hücreyi sayı sayar, hata hücresini 0 okur: o ikisi dışarıda
ad=[f'gecici_esit{i}.xlsx' for i in range(3)]
try:
    for i,f in enumerate(ad): sb.sutun_yaz(sb.sutunlar(300,20270101+i),D/f)
    c=subprocess.run([sys.executable,str(AR/'runoz.py'),*ad],capture_output=True,text=True,timeout=600,env={**os.environ,'OZBAS':'esit.bas'}).stdout
finally:
    for f in ad: (D/f).unlink(missing_ok=True)
n=sum(map(int,re.findall(r'DENENEN\|(\d+)',c)));y=[l for l in c.split('\n') if l.startswith('YANLIS|') and l.split('|')[2] not in('0','True','False')]
ok("VIRGUL|3|'A, B (1)'!$D$2:$D$9|\"=\"&$A$4" in c,'virgüllü sayfa adı formül okumayı bozmaz',re.findall('VIRGUL.*',c)[:1])
ok("UZUN|32767|32767|'012" in c,'32.767 harfli hücre öneksiz yazılır, öteki metinler önekli',re.findall('UZUN.*',c)[:1])
ok(c.count('BITTI')==3 and n>4000 and not y,f'900 rastgele sütunda {n} etiketin her biri yalnız kendi hücrelerini tutar',(y[:3],c[-300:]))
print('TAMAM' if not bad else f'{bad} HATA');sys.exit(1 if bad else 0)
