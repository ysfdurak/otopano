"""Excel'in SUMIFS eşleşmesini taklit eder ve bir kitaptaki özet formüllerinin yalnız kendi kodunu saydığını denetler (1 Ocak 2027).
LibreOffice bu hatayı göstermez: 012 ile 12'yi, 1E5 ile 10E4'ü, son hanesi farklı iki SSCC'yi ayırır; Excel birlikte toplar.
Kural: ölçüt de hücre de sayıya çevrilebiliyorsa 15 anlamlı haneyle sayı karşılaştırılır; joker varsa yalnız metin hücre tutar.
Gerçek Excel ölçümü (1 Ocak 2027, yedi metin kod, düz SUMIFS): 31, 31, 31, 96, 96, 384, 384; her koşuda yeniden denetlenir.
Kullanım: sumifs_benzet.py <özet.xlsx> <sütun adı>   |   --uret <veri.xlsx>   |   --sutunlar <n> <tohum> <çıktı.json>   |   --rastgele <sonuç.json>
Web karışan kodu metin ölçütüyle (data.js expCrit; indirilen Veri sayfasında bütün kodlar yazıdır), eklenti tam eşitlik arayan SUMPRODUCT ile (TamFix) ayırır."""
import datetime as dt,functools,json,random,re,sys
from decimal import Decimal
from openpyxl import Workbook,load_workbook
import openpyxl.reader.excel as _oku;_oku.find_images=lambda *a:([],[])   # LibreOffice'in yazdığı boş grafik okumayı düşürüyor; grafik gerekmez
SSCC=['386900000000000011','386900000000000028'];BUYUK='386900000000123000'
# Metin kodlar; sonra sayı ve tarih hücreleri (12 ve büyük barkod iki türde de var)
KODLAR=['012','12','1E5','10E4',*SSCC,BUYUK,'0B*1','0BX1','<18','>60','=5','1.1','1.10','10-5','10-05',int(BUYUK),10**17,0.5,dt.date(2026,5,12)]
class Hata(Exception): pass
YER='tr'   # ondalık ayraç ve tarih yazımı: tr 0,5 ve 12.05.2026; en 0.5 ve 12/05/2026
def etiket(v,yer=None):
    """hücrenin CStr yazısı (özetteki kırılım adı)"""
    yer=yer or YER
    if isinstance(v,dt.datetime) and (v.hour or v.minute): return etiket(v.date(),yer)+v.strftime(' %H:%M:%S')
    if isinstance(v,dt.date): return f'{v.day:02}.{v.month:02}.{v.year}' if yer=='tr' else f'{v.day:02}/{v.month:02}/{v.year}'
    if isinstance(v,(int,float)) and not isinstance(v,bool):
        t='%.15g'%v
        return t.replace('e','E').replace('.',',' if yer=='tr' else '.')
    return v
def lo(v):
    """LibreOffice'in CStr yazısı: 1E+017, 05/12/2026"""
    return v.strftime('%m/%d/%Y'+(' %H:%M:%S' if isinstance(v,dt.datetime) and (v.hour or v.minute) else '')) if isinstance(v,dt.date) else re.sub(r'E\+(\d\d)$',r'E+0\1',etiket(v,'en'))
def _tarih(y,a,g):
    y=int(y);y+=0 if y>99 else 2000 if y<30 else 1900
    try: return Decimal((dt.date(y,int(a),int(g))-dt.date(1899,12,30)).days)
    except ValueError: return None
def sayi(v):
    return _sayi(v,YER) if isinstance(v,str) else None if v is None or isinstance(v,(bool,Hata)) else v if isinstance(v,Decimal) else \
        _ondalik(repr((v-dt.datetime(1899,12,30)).total_seconds()/86400)) if isinstance(v,dt.datetime) else Decimal((v-dt.date(1899,12,30)).days) if isinstance(v,dt.date) else _ondalik('%.15g'%v)
def _ondalik(v):
    d=Decimal(v);t=d.as_tuple();h=''.join(map(str,t.digits)).lstrip('0')
    return Decimal(0) if not h else Decimal(int(h[:15])).scaleb(t.exponent+len(h)-len(h[:15])).normalize()*(-1 if t.sign else 1)
@functools.lru_cache(None)
def _sayi(v,yer):
    """Metnin Excel'deki sayı ya da tarih karşılığı; kesin bilinmeyen yazımda geniş tutulur (çevrilir sayılır)"""
    v=v.replace('\u00a0',' ').strip();x=',' if yer=='tr' else '.';b='.' if yer=='tr' else ','
    m=re.fullmatch(r"(\d{1,4})([-/.])(\d{1,2})(?:\2(\d{1,4}))?",v)
    if m and not(m[2]=='.' and yer=='en'):
        p,q,r=m[1],m[3],m[4]
        if len(p)>2: k=_tarih(p,q,r or 1)
        elif r is None: k=_tarih(2026,q,p) or (_tarih(q,p,1) if 1<=int(p)<=12 else None)
        else: k=_tarih(r,q,p)
        if k is not None: return k
    m=re.fullmatch(r"(\S+) (\d{1,2}):(\d\d)(?::(\d\d))?",v)
    if m and re.search(r'[./-]',m[1]) and _sayi(m[1],yer) is not None: return _ondalik(repr(float(_sayi(m[1],yer))+(int(m[2])*3600+int(m[3])*60+int(m[4] or 0))/86400))
    m=re.fullmatch(r"(\d{1,3}):(\d\d)(?::(\d\d))?",v)
    if m: return _ondalik(repr((int(m[1])*3600+int(m[2])*60+int(m[3] or 0))/86400))
    e=1;t=v
    if re.fullmatch(r'\(.*\)',t): e=-1;t=t[1:-1].strip()
    y=t.count('%')
    if y>1: return None
    t=re.sub(r'[%$€£₺ ]','',t)
    if t.endswith('-') and t[:1] not in'+-': e=-e;t=t[:-1]
    m=re.fullmatch(r'([+-]?)([\d'+re.escape(b)+r']*)(?:'+re.escape(x)+r'(\d*))?(?:e([+-]?\d{1,3}))?',t,re.I)
    if not m or not re.search(r'\d',m[2]+(m[3] or '')) or m[2].startswith(b) and m[2]: return None
    if b in m[2] and not re.fullmatch(r'\d{1,3}(?:'+re.escape(b)+r'\d{3})+',m[2]): return None
    return _ondalik(f"{m[1]}{m[2].replace(b,'') or 0}.{m[3] or 0}E{int(m[4] or 0)-2*y}")*e
def kat(s): return ''.join(c.lower() if len(c.lower())==1 else c for c in s)   # Excel'in harf duyarsız karşılaştırması
@functools.lru_cache(None)
def _olcut(o,yer):
    op,q=re.match(r'(<>|>=|<=|=|<|>)?(.*)',o,re.S).groups();n=_sayi(q,yer);p=None
    if n is None and re.search(r'[*?]',q):
        p='';i=0
        while i<len(q):
            if q[i]=='~' and q[i+1:i+2] in('*','?','~'): i+=1;p+=re.escape(kat(q[i]))
            else: p+={'*':'.*','?':'.'}.get(q[i]) or re.escape(kat(q[i]))
            i+=1
        p=re.compile(p,re.S)
    return op,q,n,p
def uyar(h,o):
    """h: hücre değeri, o: ölçüt (SUMIFS'e giden değer)"""
    op,q,n,p=_olcut(o if isinstance(o,str) else etiket(o),YER)
    if op in('<','>','<=','>='):
        k=sayi(h) if not isinstance(h,str) else None
        return n is not None and k is not None and {'<':k<n,'>':k>n,'<=':k<=n,'>=':k>=n}[op]
    if n is not None: k=sayi(h)==n
    elif p: k=isinstance(h,str) and p.fullmatch(kat(h)) is not None
    else: k=isinstance(h,str) and kat(h)==kat(q) or isinstance(h,bool) and q.upper() in(('TRUE','DOĞRU') if h else ('FALSE','YANLIŞ'))
    return not k if op=='<>' else k
# Ölçütlerde geçen işlevler için küçük formül okuyucu
TOK=re.compile(r'\s*("(?:[^"]|"")*"|\$?[A-Z]{1,3}\$?\d+(?![\w(])|\d+(?:\.\d+)?(?:E\+\d+)?|[A-Za-z_][\w.]*|<>|>=|<=|[&=<>(),+\-*/])')
def yazi(v): return 'TRUE' if v is True else 'FALSE' if v is False else '' if v is None else v if isinstance(v,str) else etiket(float(v) if isinstance(v,Decimal) else v)
@functools.lru_cache(4096)
def agac(f):
    t=TOK.findall(f);assert ''.join(t)==re.sub(r'\s+(?=(?:[^"]*"[^"]*")*[^"]*$)','',f),f
    i=0
    def al(x=None):
        nonlocal i
        y=t[i];i+=1;assert x is None or y==x,(y,x,f);return y
    def dizi(alt,ops):
        a=alt()
        while i<len(t) and t[i] in ops: o=al();a=(o,a,alt())
        return a
    def kars(): return dizi(birles,('=','<>','>','<','>=','<='))
    def birles(): return dizi(top,('&',))
    def top(): return dizi(oge,('+','-'))
    def oge():
        x=al()
        if x=='-': return ('eksi',oge())
        if x[0]=='"': return ('d',x[1:-1].replace('""','"'))
        if x=='(': v=kars();al(')');return v
        if re.fullmatch(r'\d+(\.\d+)?(E\+\d+)?',x): return ('d',float(x) if '.' in x or 'E' in x else int(x))
        if re.fullmatch(r'\$?[A-Z]{1,3}\$?\d+',x): return ('h',x.replace('$',''))
        if i==len(t) or t[i]!='(': return ('d',{'TRUE':True,'FALSE':False}[x])
        al('(');a=[]
        while t[i]!=')':
            a.append(kars())
            if t[i]!=')': al(',')
        al(')');return ('f',x,a)
    a=kars();assert i==len(t),f;return a
def hesap(f,hucre):
    """IF ve IFERROR yalnız gereken dalı hesaplar, hata yukarı çıkar"""
    def n(v):
        if isinstance(v,bool): return int(v)
        k=sayi(v)
        if k is None: raise Hata()
        return k
    def H(a):
        o=a[0]
        if o=='d': return a[1]
        if o=='h': return hucre(a[1])
        if o=='eksi': return -n(H(a[1]))
        if o in('+','-'): x,y=n(H(a[1])),n(H(a[2]));return x+y if o=='+' else x-y
        if o=='&': return yazi(H(a[1]))+yazi(H(a[2]))
        if o!='f':
            m=lambda v:(1,v.lower()) if isinstance(v,str) else (0,v or 0)
            x,y=m(H(a[1])),m(H(a[2]));return {'=':x==y,'<>':x!=y,'>':x>y,'<':x<y,'>=':x>=y,'<=':x<=y}[o]
        x,p=a[1],a[2]
        if x=='IF': return H(p[1]) if H(p[0]) else H(p[2])
        if x in('IFERROR','ISERROR','ISNUMBER'):
            try: v=H(p[0])
            except Hata: return H(p[1]) if x=='IFERROR' else x=='ISERROR'
            return v if x=='IFERROR' else x=='ISNUMBER' and isinstance(v,(int,float,Decimal)) and not isinstance(v,bool)
        v=[H(q) for q in p]
        if x=='OR': return any(v)
        if x=='AND': return all(v)
        if x in('SEARCH','FIND'):
            k=yazi(v[1]).find(v[0]) if x=='FIND' else yazi(v[1]).lower().find(v[0].lower())
            if k<0: raise Hata()
            return k+1
        if x=='LEFT': return yazi(v[0])[:v[1] if len(v)>1 else 1]
        if x=='RIGHT': return yazi(v[0])[-v[1]:]
        if x=='ABS': return abs(n(v[0]))
        if x=='LEN': return len(yazi(v[0]))
        if x=='REPT': return v[0]*int(v[1])
        if x=='SUBSTITUTE': return yazi(v[0]).replace(v[1],v[2])
        if x=='CHAR': return chr(v[0])
        raise ValueError(x)
    return H(agac(f))
def ayir(s):
    """işlevin bağımsız değişkenleri; s açılan ayraçtan sonrası"""
    p=[];d=0;q=False;b=0
    for i,c in enumerate(s):
        if c=='"': q=not q
        elif q: pass
        elif c=='(': d+=1
        elif c==')':
            if d==0: p.append(s[b:i]);return p
            d-=1
        elif c==',' and d==0: p.append(s[b:i]);b=i+1
def olcum():
    kod=['10E4','1E5','100000','10E4','1E5','2E3','2000','1200','12E2']
    r=[sum(2**j for j,h in enumerate(kod) if uyar(h,'='+k)) for k in dict.fromkeys(kod)]
    assert r==[31,31,31,96,96,384,384],r
def uret(yol,kodlar=KODLAR,kat=('Mobilya','Tekstil')):
    wb=Workbook();w=wb.active;w.title='Veri';w.append(['Ay','Raf','Kategori','Tutar']);n=0;T={}
    for y in(2025,2026):
        for a in range(1,13):
            for i,k in enumerate(kodlar):
                for j,g in enumerate(kat):
                    t=(i+1)*10000+a*100*(i+2)+j*3000+(y-2025)*(1500 if i%2 else -700)*(i+1)
                    w.append([dt.date(y,a,1),12 if k=='12' and n%3==0 else k,g,t]);n+=1   # 12'lerin bir kısmı sayı hücresi
                    w.cell(w.max_row,1).number_format='dd.mm.yyyy'
                    if isinstance(k,str) and k[0]=='=': w.cell(w.max_row,2).data_type='s'   # "=5" formül değil yazı
                    if isinstance(k,dt.date): w.cell(w.max_row,2).number_format='dd.mm.yyyy'
                    elif not isinstance(k,str) and k>1e14: w.cell(w.max_row,2).number_format='0'
                    if isinstance(g,dt.datetime): w.cell(w.max_row,3).number_format='dd.mm.yyyy hh:mm'
                    T[etiket(k),y,a]=T.get((etiket(k),y,a),0)+t
    w.column_dimensions['A'].width=12;w.column_dimensions['B'].width=24;wb.save(yol);return T
def denetle(yol,ad,olcu='Tutar',yerler=('tr','en')):
    """Her ölçüt grubu yalnız kendi kodunun satırlarını tutar; gösterilen kodlar + gösterilmeyenler = genel toplam. tr ve en ayraçla"""
    global YER
    wb=load_workbook(yol);adlar={k:v.attr_text for y in(wb,*wb.worksheets) for k,v in y.defined_names.items()};ref=re.compile(r"^'?([^'!]+)'?!\$?([A-Z]+)\$?(\d+)")
    def sutun(x):
        m=ref.match(adlar.get(x.split('!')[-1],x))
        if not m or m[1] not in wb.sheetnames: return None
        s=wb[m[1]];b=int(m[3])
        return s,m[2],b,s[f'{m[2]}{b-1}'].value if b>1 else None
    def ac(o,s):
        m=re.fullmatch(r'\$?[A-Z]{1,3}\$?\d+',o);f=s[o.replace('$','')].value if m else None
        return f[1:] if isinstance(f,str) and f.startswith('=') and 'CHAR(1)' in f else o
    bak={};veri=None;isaret={}
    for s in wb:
        for sat in s.iter_rows():
            for c in sat:
                if not isinstance(c.value,str) or c.value[0]!='=': continue
                for m in re.finditer(r'(SUMIFS|COUNTIFS|AVERAGEIFS)\(',c.value):
                    p=ayir(c.value[m.end():]);p=p[m[1]!='COUNTIFS':];g={}
                    for x,o in zip(p[::2],p[1::2]):
                        h=sutun(x)
                        if not h or h[3]!=ad: continue
                        if veri is None:
                            oc=next(k.column_letter for k in h[0][h[2]-1] if k.value==olcu)
                            veri=[(h[0][f'{h[1]}{r}'].value,h[0][f'{oc}{r}'].value or 0) for r in range(h[2],h[0].max_row+1)];veri=[v for v in veri if v[0] is not None]
                        o=ac(o,s)
                        for z in set(re.findall(r'\$?[A-Z]{1,3}\$?\d+',re.sub(r'"[^"]*"','',o))): g.setdefault(z.replace('$',''),[]).append(o)
                    # IF($AR$3,SUMPRODUCT(...),SUMIFS(...)): işaretli etiketler bu çağrıya düşmez (AD:AF liste, AR:AT işaret)
                    if '$3),SUMPRODUCT(' in c.value or re.search(r'IF\((\$A[RST]\$3\+?)+,SUMPRODUCT\(',c.value):
                        for z in g:
                            k=next((k for k in range(3) if s.cell(5,12+3*k).coordinate==z),None)
                            if k is not None: isaret[s.title,z]={etiket(s.cell(q,30+k).value) for q in range(6,s.max_row+1) if s.cell(q,44+k).value==1}
                    for z,ol in g.items(): bak.setdefault((s.title,z,*ol),c.coordinate)
    hata=[];veri=veri or[];top=sum(t for _,t in veri)
    for YER in yerler:
        # LibreOffice'in yazdığı etiket başka ayraçla olabilir; kod, bu ayraçtaki yazımına çevrilir
        ev={e:etiket(v) for v,_ in veri for e in(etiket(v,'tr'),etiket(v,'en'),lo(v))};kod=sorted(set(ev.values()));blok={}
        for (sh,z,*ol),yer in bak.items():
            s=wb[sh];suz='"(Tümü)"' in ol[0]
            if suz: dene=kod+['(Tümü)']
            elif yazi(s[z].value) in ev: dene=[ev[yazi(s[z].value)]]
            else: hata.append(f'{sh}!{z}: {s[z].value!r} veride yok');continue
            for v in dene:
                # Süzgeçten seçilen kod Genel hücrede sayıya döner; yalnız '@' biçimli hücrede yazı kalır
                if suz and v in {ev.get(q,q) for q in isaret.get((sh,z),())}: continue   # SUZ satırları (tam.bas) denetler
                hv=v if not suz or v=='(Tümü)' or s[z].number_format=='@' or sayi(v) is None else float(sayi(v))
                olc=[hesap(o.replace('"/",""','".",""') if YER=='tr' else o,lambda _:hv) for o in ol]   # LibreOffice'in tarih ayracı /
                bakilan=[k for k,_ in veri]
                tut=[i for i,k in enumerate(bakilan) if all(uyar(k,o) for o in olc)];bek=[i for i,(k,_) in enumerate(veri) if v=='(Tümü)' or kat(etiket(k))==kat(v)]
                if tut!=bek or not bek: hata.append(f'{YER} {sh}!{yer} {"süzgeç " if suz else ""}{v}: {len(tut)} satır, doğrusu {len(bek)}; tutanlar {sorted({etiket(veri[i][0]) for i in tut})}')
                if v!='(Tümü)': blok.setdefault((sh,z if suz else re.sub(r'\d+','',z),*(re.sub(r'\d+','#',o) for o in ol)),{})[v]=sum(veri[i][1] for i in tut)
        for (sh,z,*_),b in blok.items():
            kalan=sum(t for k,t in veri if etiket(k) not in b)
            if sum(b.values())+kalan!=top: hata.append(f'{YER} {sh} {z} kırılımı: {sum(b.values())} + gösterilmeyen {kalan}, genel toplam {top}')
    YER='tr';return len(bak),hata
# ---- Rastgele sütunlar: her değer tam kendi satırlarını tutar, satırların toplamı genel toplamdır
def _deger(r):
    t=r.random();n=r.choice([0,1,5,7,10,12,50,99,100,120,1000,1200,45000,123456]);q=str(n)
    if t<.30: return r.choice(['0'+q,'00'+q,'+'+q,'-'+q,q+'-','('+q+')','%'+q,q+'%',q+',0',q+'.0',q+',5',q+'.5',q+',50',q+'.50','0,0'+q,'0.0'+q,',5','.5','$'+q,q+' ₺',' '+q,q+' ',q+'E0',q+'e1','1E'+str(r.randint(0,18)),'10E'+str(r.randint(0,17)),'1E+17','1E-3',q,q,q])
    if t<.42: a,b=r.randint(1,12),r.randint(1,12);return r.choice(['%d-%d','%02d-%02d','%d.%d','%d.%d0','%d,%d','%d,%d0','%d/%d','%02d/%02d','%d-%02d','%d:%02d'])%(a,b)
    if t<.46: return r.choice(['12.05.2026','12.5.2026','5/12/2026','2026-05-12','05.12.2026'])
    if t<.56: return r.choice(['3869000000000000','386900000000123000','0386900000000123000'])[:-2]+'%02d'%r.randint(0,30)
    if t<.66: return r.choice(['<','>','<>','=','>=','<=','=='])+r.choice(['18','A','5','','60 yaş','*'])
    if t<.90: return ''.join(r.choice('0015AaBbİiIıŞşEe <>=*?~\'"+-,.%') for _ in range(r.randint(1,6)))
    if t<.95: return r.choice(['A','a','B1','Depo','depo','TRUE','Evet','İzmir','Ağ','e','E5'])
    return r.choice(['~','*','?','~*','A*','A?','~~','A~'])
def sutunlar(n,tohum):
    """[{t:'s'|'n'|'d'|'b', v}] listeleri; yarısında sayı, tarih, mantıksal hücreler de var"""
    r=random.Random(tohum);S=[]
    for i in range(n):
        k=[]
        for _ in range(r.randint(2,9)):
            t=r.random() if i%2 else 0
            if t<.6: k.append({'t':'s','v':_deger(r)})
            elif t<.9: k.append({'t':'n','v':r.choice([0,1,5,12,50,100,1200,-5,-12,.5,.05,-.5,1.5,1.1,2.25,1/3,2/3,100/7,1e-7,45000,1e15,1e17,386900000000123000,386900000000012000,123456789012345])})
            elif t<.96: k.append({'t':'d','v':r.choice(['2026-05-12','2026-12-05','2026-05-01','2023-03-15','2026-05-12T09:30','2026-05-12T14:05'])})
            elif t<.99: k.append({'t':'b','v':r.random()<.5})
            else: k.append({'t':'e','v':0})
        k=[x for x in k if x['t']!='s' or x['v'].strip()] or [{'t':'s','v':'A'}]
        S.append([dict(r.choice(k)) for _ in range(len(k))]+k)
    return S
def sutun_yaz(S,yol):
    wb=Workbook();w=wb.active;w.title='Veri';w.append(['No']+[f'Raf{i}' for i in range(len(S))])
    for r in range(18): w.cell(r+2,1,r+1)
    for j,k in enumerate(S):
        for r,x in enumerate(k):
            c=w.cell(r+2,j+2);v=(dt.datetime if 'T' in x['v'] else dt.date).fromisoformat(x['v']) if x['t']=='d' else '#HATA' if x['t']=='e' else x['v'];c.value=v
            if x['t']=='s': c.data_type='s'
    wb.save(yol)
def rastgele(S,bayrak,sablon,metin=False,ayrac=None):
    """bayrak[i]: 0 düz ölçüt, 1+kind karışan kodlu sütun (kind: ExpCrit); sablon[kind]: B1 hücresine bakan beş ölçüt. metin: web, bütün hücreler yazı.
    ayrac: şablondaki tarih ayracı (LibreOffice'inki); yerine tr nokta, en eğik çizgi konur. Döner: (denenen sütun, hata listesi, bilinen sınır sayısı)"""
    global YER
    hata=[];sinir={};den=0
    for i,(k,b) in enumerate(zip(S,bayrak)):
        k=[x for x in k if x['t']!='e']
        for YER in('tr','en'):
            H=[(dt.datetime if 'T' in x['v'] else dt.date).fromisoformat(x['v']) if x['t']=='d' else x['v'] for x in k]
            if metin: H=[x for x in H if isinstance(x,str)]
            if not H: continue
            E=[('True' if x else 'False') if isinstance(x,bool) else etiket(x) for x in H];den+=YER=='tr';top=[0]*len(H)
            # Düz ölçüt ("="&kod): joker içeren kod benzerini de tutar; bu, karışan kodlu sütunun işi değildir
            if not b and any(re.search(r'[*?~]',e) for e in E): sinir['joker, düz ölçüt']=sinir.get('joker, düz ölçüt',0)+(YER=='tr');continue
            for e in {kat(e):e for e in reversed(E)}.values():
                O=[hesap(f.replace(f'"{ayrac}",""','".",""' if YER=='tr' else '"/",""') if ayrac else f,lambda _:e) for f in sablon[str(b-1)]] if b else ['='+e]
                tut=[j for j,h in enumerate(H) if all(uyar(h,o) for o in O)];bek=[j for j,x in enumerate(E) if kat(x)==kat(e)]
                if tut!=bek:
                    fark=set(tut)^set(bek)
                    if all(isinstance(H[j],bool) for j in fark): ad='mantıksal hücre'
                    elif b and not set(bek)-set(tut) and any(not isinstance(H[j],str) for j in bek) and all(isinstance(H[j],str) and len(H[j])<=len(e) for j in fark): ad='sayı hücresine eşit kısa yazım'
                    else: hata.append(f'{YER} sütun {i} bayrak {b}: {e!r} {[H[j] for j in tut]} tuttu, doğrusu {[H[j] for j in bek]}; sütun {H}');continue
                    sinir[ad]=sinir.get(ad,0)+1
                    for j in fark: top[j]=None
                for j in tut:
                    if top[j] is not None: top[j]+=1
            if not hata and any(t not in(1,None) for t in top): hata.append(f'{YER} sütun {i}: kırılım toplamı genel toplamı vermiyor {top} {H}')
    YER='tr';return den,hata,sinir
def karisan(H,e=False):
    """1.3.6 ölçütüyle ("="&etiket) başka hücreyi de tutan ya da kendi hücresini kaçıran etiketler; e: 10E4 sütununun iki parçalı ölçütüyle"""
    ol=lambda l:['='+l] if not e else [l+'*','?'*len(l)] if 'e' in l.lower() else ['='+l,'<>*e*']
    D={}
    for h in H: D[type(h),h]=D.get((type(h),h),0)+1
    return {etiket(x) for _,x in D if sum(n for (_,h),n in D.items() if all(uyar(h,o) for o in ol(etiket(x))))!=sum(n for (_,h),n in D.items() if kat(etiket(h))==kat(etiket(x)))}
def fark(yalin,yeni,ad='Raf'):
    """Aynı kitap iki kez kurulur: yalin'de karışma denetimi kapalı (1.3.6 formülleri). Yalnız karışan etiketin formülü değişebilir; süzgeç sarması eski çağrıyı aynen içerir.
    Döner: (formül, değişen, sarılan, hata listesi)"""
    a,y=load_workbook(yalin),load_workbook(yeni);v=y['Veri'];j=next(c.column for c in v[1] if c.value==ad)
    H=[v.cell(r,j).value for r in range(2,v.max_row+1)];K,KE=({*k,*(lo(x) for x in H if etiket(x) in k)} for k in(karisan(H),karisan(H,True)))
    n=d=w=0;h=[]
    for s in a.sheetnames:
        for sat in a[s].iter_rows():
            for c in sat:
                p,q=c.value,y[s][c.coordinate].value
                if not isinstance(p,str) or p[:1]!='=' or s=='Veri': continue
                n+=1;q=str(q)
                al=lambda k:{yazi(a[s][z.replace('$','')].value) for z in re.findall(k,p)}
                ee=al(r'SEARCH\("e",(\$?[A-Z]+\$?\d+)\)');et=(al(r'"="&(\$?[A-Z]+\$?\d+)')-ee&K)|(ee&KE);kar=bool(et) and 'IFS(' in p
                if kar:
                    d+=1
                    if 'IFS(' in q and not re.search(r'IF\((\$A[RST]\$3\+?)+,SUMPRODUCT',q): h.append(f'{s}!{c.coordinate} {et} değişmedi: {q[:150]}')
                elif p!=q:
                    # IF(işaret,SUMPRODUCT(...),eski çağrı) -> eski çağrı
                    t=q
                    while m:=re.search(r'IF\((?:\$A[RST]\$3\+?)+,SUMPRODUCT\(',t):
                        x=ayir(t[m.start()+3:]);t=t[:m.start()]+x[2]+t[m.start()+3+len(','.join(x))+1:]
                    if t==p: w+=1
                    else: h.append(f'{s}!{c.coordinate} {et}: {p[:120]} -> {q[:150]}')
    return n,d,w,h
def deger_fark(eski,yeni):
    """LibreOffice'in hesapladığı değerler: denetim kapalı ve açık kurulumda her formül hücresi aynı sayıyı verir (LibreOffice'in SUMIFS'i kodları zaten ayırır)"""
    a,y=(load_workbook(f,data_only=True) for f in(eski,yeni));f=load_workbook(yeni);n=0;h=[]
    for s in f.sheetnames:
        if s=='Veri': continue
        for c in (c for sat in f[s].iter_rows() for c in sat if isinstance(c.value,str) and 'SUMPRODUCT' in c.value):
            et={yazi(f[s][z].value) for z in re.findall(r'\$([A-Z]+\$\d+)&""',c.value) for z in [z.replace('$','')]}
            if et&{'0B*1','012',BUYUK}: continue   # LibreOffice'in SUMIFS'i 0B*1 ile 0BX1'i, "=012" ile 12 sayı hücresini, 18 haneli yazıyla aynı sayı hücresini de tutar; bu üçü TAB ve SUZ satırlarında denetlenir
            p,q=a[s][c.coordinate].value,y[s][c.coordinate].value;n+=1
            if p!=q and not(isinstance(p,(int,float)) and isinstance(q,(int,float)) and abs(p-q)<=1e-9*(abs(p)+1)): h.append(f'{s}!{c.coordinate}: {p} -> {q}')
    return n,h
def ayni(a,b):
    """İki kitabın özet ve pano sayfaları hücre hücre aynı mı (not satırı B2 dışında)"""
    a,b=load_workbook(a),load_workbook(b);h=[]
    for s in a.sheetnames:
        if s=='Veri': continue
        for r in range(1,max(a[s].max_row,b[s].max_row)+1):
            for c in range(1,max(a[s].max_column,b[s].max_column)+1):
                p,q=a[s].cell(r,c),b[s].cell(r,c)
                if (p.value,p.data_type,p.number_format)!=(q.value,q.data_type,q.number_format) and p.coordinate!='B2': h.append(f'{s}!{p.coordinate}: {p.value!r} -> {q.value!r}')
    return h
def say_tablosu(H,ad):
    """Eklentinin TamSay sorularının Excel kuralıyla cevabı: {sütun|ölçüt 1|ölçüt 2: hücre sayısı}. Etiketler LibreOffice yazımıyla sorulur"""
    R={};D={}
    for x in H:
        if x is not None: D[type(x),x]=D.get((type(x),x),0)+1
    for v in [x for _,x in D]:
        l,e=lo(v) if not isinstance(v,bool) else str(v),etiket(v) if not isinstance(v,bool) else str(v)
        for (a,b),(c,d) in {('='+l,''):('='+e,''),(l,''):(e,''),**({(l+'*','?'*len(l)):(e+'*','?'*len(e))} if 'e' in l.lower() else {('='+l,'<>*e*'):('='+e,'<>*e*')})}.items():
            R[f'{ad}|{a}|{b}'.lower()]=sum(n for (_,h),n in D.items() if uyar(h,c) and (not d or uyar(h,d)))
    return R
def say_yaz(yol,cikti):
    w=load_workbook(yol)['Veri'];T={}
    for k in w.iter_cols():
        H=[c.value for c in k[1:]]
        if any(isinstance(x,str) for x in H): T.update(say_tablosu(H,str(k[0].value)))
    open(cikti,'w',encoding='utf-8').write(''.join(f'{k}\t{n}\n' for k,n in T.items()))
if __name__=='__main__':
    olcum()
    if sys.argv[1]=='--sutunlar': json.dump(sutunlar(int(sys.argv[2]),int(sys.argv[3])),open(sys.argv[4],'w'),ensure_ascii=False);sys.exit()
    if sys.argv[1]=='--rastgele':
        d=json.load(open(sys.argv[2]));n,h,z=rastgele(d['sutunlar'],d['bayrak'],d['sablon'],d.get('metin',False))
        print(f'{n} sütun, {len(h)} hata, bilinen sınır {z}');print('\n'.join(h[:10]));sys.exit(1 if h else 0)
    if sys.argv[1]=='--uret': uret(sys.argv[2]);sys.exit()
    g,h=denetle(sys.argv[1],sys.argv[2]);print(f'{g} ölçüt grubu, {len(h)} hata');print('\n'.join(h[:16]));sys.exit(1 if h or g<2 else 0)
