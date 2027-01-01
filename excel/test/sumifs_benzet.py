"""Excel'in SUMIFS eşleşmesini taklit eder ve bir kitaptaki özet formüllerinin yalnız kendi kodunu saydığını denetler (1 Ocak 2027).
LibreOffice bu hatayı göstermez: 012 ile 12'yi, 1E5 ile 10E4'ü, son hanesi farklı iki SSCC'yi ayırır; Excel birlikte toplar.
Kural: ölçüt de hücre de sayıya çevrilebiliyorsa 15 anlamlı haneyle sayı karşılaştırılır; joker varsa yalnız metin hücre tutar.
Gerçek Excel ölçümü (1 Ocak 2027, yedi metin kod, düz SUMIFS): 31, 31, 31, 96, 96, 384, 384; her koşuda yeniden denetlenir.
Kullanım: sumifs_benzet.py <özet.xlsx> <sütun adı>   |   sumifs_benzet.py --uret <veri.xlsx>"""
import datetime as dt,re,sys
from decimal import Decimal
from openpyxl import Workbook,load_workbook
import openpyxl.reader.excel as _oku;_oku.find_images=lambda *a:([],[])   # LibreOffice'in yazdığı boş grafik okumayı düşürüyor; grafik gerekmez
SSCC=['386900000000000011','386900000000000028'];BUYUK='386900000000123000'
# Metin kodlar; sonra sayı ve tarih hücreleri (12 ve büyük barkod iki türde de var)
KODLAR=['012','12','0012','007','7','1E5','10E4',*SSCC,BUYUK,'A1','0A~','0B*1','0BX1',int(BUYUK),10**17,0.5,dt.date(2026,5,12)]
YER='tr'   # ondalık ayraç ve tarih yazımı: tr 0,5 ve 12.05.2026; en 0.5 ve 5/12/2026
def etiket(v,yer=None):
    """hücrenin CStr yazısı (özetteki kırılım adı)"""
    yer=yer or YER
    if isinstance(v,dt.datetime): v=v.date()
    if isinstance(v,dt.date): return f'{v.day:02}.{v.month:02}.{v.year}' if yer=='tr' else f'{v.month}/{v.day}/{v.year}'
    if isinstance(v,(int,float)) and not isinstance(v,bool):
        t='%.15g'%v
        return t.replace('e','E').replace('.',',' if yer=='tr' else '.')
    return v
def lo(v):
    """LibreOffice'in CStr yazısı: 1E+017, 05/12/2026"""
    return v.strftime('%m/%d/%Y') if isinstance(v,dt.date) else re.sub(r'E\+(\d\d)$',r'E+0\1',etiket(v,'en'))
def sayi(v):
    if isinstance(v,(bool,type(None))): return None
    if isinstance(v,Decimal): return v
    if isinstance(v,dt.datetime): v=v.date()
    if isinstance(v,dt.date): return Decimal((v-dt.date(1899,12,30)).days)
    if isinstance(v,(int,float)): v=repr(v)
    else:
        m=re.fullmatch(r'(\d\d?)\.(\d\d?)\.(\d{4})' if YER=='tr' else r'(\d\d?)/(\d\d?)/(\d{4})',v.strip())
        if m:
            a,b=int(m[1]),int(m[2])
            try: return sayi(dt.date(int(m[3]),*((b,a) if YER=='tr' else (a,b))))
            except ValueError: return None
        if YER=='tr':
            if '.' in v: return None
            v=v.replace(',','.')
    if not re.fullmatch(r'\s*[+-]?(\d+\.?\d*|\.\d+)(e[+-]?\d{1,3})?\s*',v,re.I): return None
    d=Decimal(v.strip());t=d.as_tuple()
    h=''.join(map(str,t.digits)).lstrip('0')
    return Decimal(0) if not h else Decimal(int(h[:15])).scaleb(t.exponent+len(h)-len(h[:15])).normalize()*(-1 if t.sign else 1)
def uyar(h,o):
    """h: hücre değeri, o: ölçüt (SUMIFS'e giden değer)"""
    o=o if isinstance(o,str) else str(o)
    op,q=re.match(r'(<>|>=|<=|=|<|>)?(.*)',o,re.S).groups()
    assert op in(None,'=','<>'),o
    n=sayi(q)
    if n is not None: k=sayi(h)==n
    elif re.search(r'[*?]',q):
        p='';i=0
        while i<len(q):
            if q[i]=='~' and q[i+1:i+2] in('*','?','~'): i+=1;p+=re.escape(q[i])
            else: p+={'*':'.*','?':'.'}.get(q[i]) or re.escape(q[i])
            i+=1
        k=isinstance(h,str) and re.fullmatch(p,h,re.I|re.S) is not None
    else: k=isinstance(h,str) and h.lower()==q.lower()
    return not k if op=='<>' else k
# Ölçütlerde geçen işlevler için küçük formül okuyucu
TOK=re.compile(r'\s*("(?:[^"]|"")*"|\$?[A-Z]{1,3}\$?\d+|\d+(?:\.\d+)?|[A-Za-z_][\w.]*|<>|>=|<=|[&=<>(),+\-*/])')
class Hata(Exception): pass
def yazi(v): return 'TRUE' if v is True else 'FALSE' if v is False else '' if v is None else v if isinstance(v,str) else etiket(float(v) if isinstance(v,Decimal) else v)
def hesap(f,hucre):
    """Formülü ağaca çevirir, sonra hesaplar; IF ve IFERROR yalnız gereken dalı hesaplar, hata yukarı çıkar"""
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
    def top(): return dizi(oge,('+',))
    def oge():
        x=al()
        if x=='-': return ('eksi',oge())
        if x[0]=='"': return ('d',x[1:-1].replace('""','"'))
        if x=='(': v=kars();al(')');return v
        if re.fullmatch(r'\d+(\.\d+)?',x): return ('d',float(x) if '.' in x else int(x))
        if re.fullmatch(r'\$?[A-Z]{1,3}\$?\d+',x): return ('h',x.replace('$',''))
        if i==len(t) or t[i]!='(': return ('d',{'TRUE':True,'FALSE':False}[x])
        al('(');a=[]
        while t[i]!=')':
            a.append(kars())
            if t[i]==',': al()
        al(')');return ('f',x,a)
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
        if o=='+': return n(H(a[1]))+n(H(a[2]))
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
        if x=='LEN': return len(yazi(v[0]))
        if x=='REPT': return v[0]*int(v[1])
        if x=='SUBSTITUTE': return yazi(v[0]).replace(v[1],v[2])
        if x=='CHAR': return chr(v[0])
        raise ValueError(x)
    a=kars();assert i==len(t),f;return H(a)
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
def uret(yol):
    wb=Workbook();w=wb.active;w.title='Veri';w.append(['Ay','Raf','Kategori','Tutar']);n=0;T={}
    for y in(2025,2026):
        for a in range(1,13):
            for i,k in enumerate(KODLAR):
                for j,g in enumerate(('Mobilya','Tekstil')):
                    t=(i+1)*10000+a*100*(i+2)+j*3000+(y-2025)*(1500 if i%2 else -700)*(i+1)
                    w.append([dt.date(y,a,1),12 if k=='12' and n%3==0 else k,g,t]);n+=1   # 12'lerin bir kısmı sayı hücresi
                    w.cell(w.max_row,1).number_format='dd.mm.yyyy'
                    if isinstance(k,dt.date): w.cell(w.max_row,2).number_format='dd.mm.yyyy'
                    elif not isinstance(k,str) and k>1e14: w.cell(w.max_row,2).number_format='0'
                    T[etiket(k),y,a]=T.get((etiket(k),y,a),0)+t
    w.column_dimensions['A'].width=12;w.column_dimensions['B'].width=24;wb.save(yol);return T
def denetle(yol,ad,olcu='Tutar'):
    """Her ölçüt grubu yalnız kendi kodunun satırlarını tutar; gösterilen kodlar + gösterilmeyenler = genel toplam. tr ve en ayraçla"""
    global YER
    wb=load_workbook(yol);adlar={k:v.attr_text for y in(wb,*wb.worksheets) for k,v in y.defined_names.items()};ref=re.compile(r"^'?([^'!]+)'?!\$?([A-Z]+)\$?(\d+)")
    def sutun(x):
        m=ref.match(adlar.get(x.split('!')[-1],x))
        if not m or m[1] not in wb.sheetnames: return None
        s=wb[m[1]];b=int(m[3])
        return s,m[2],b,s[f'{m[2]}{b-1}'].value if b>1 else None
    bak={};veri=None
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
                        for z in set(re.findall(r'\$?[A-Z]{1,3}\$?\d+',re.sub(r'"[^"]*"','',o))): g.setdefault(z.replace('$',''),[]).append(o)
                    for z,ol in g.items(): bak.setdefault((s.title,z,*ol),c.coordinate)
    hata=[];veri=veri or[];top=sum(t for _,t in veri)
    for YER in('tr','en'):
        # LibreOffice'in yazdığı etiket başka ayraçla olabilir; kod, bu ayraçtaki yazımına çevrilir
        ev={e:etiket(v) for v,_ in veri for e in(etiket(v,'tr'),etiket(v,'en'),lo(v))};kod=sorted(set(ev.values()));blok={}
        for (sh,z,*ol),yer in bak.items():
            s=wb[sh];suz='CHAR(1)' in ol[0]
            if suz: dene=kod+['(Tümü)']
            elif yazi(s[z].value) in ev: dene=[ev[yazi(s[z].value)]]
            else: hata.append(f'{sh}!{z}: {s[z].value!r} veride yok');continue
            for v in dene:
                # Süzgeçten seçilen kod Genel hücrede sayıya döner; yalnız '@' biçimli hücrede yazı kalır
                hv=v if not suz or v=='(Tümü)' or s[z].number_format=='@' or sayi(v) is None else float(sayi(v))
                olc=[hesap(o,lambda _:hv) for o in ol]
                tut=[i for i,(k,_) in enumerate(veri) if all(uyar(k,o) for o in olc)];bek=[i for i,(k,_) in enumerate(veri) if v=='(Tümü)' or etiket(k).lower()==v.lower()]
                if tut!=bek or not bek: hata.append(f'{YER} {sh}!{yer} {"süzgeç " if suz else ""}{v}: {len(tut)} satır, doğrusu {len(bek)}; tutanlar {sorted({etiket(veri[i][0]) for i in tut})}')
                if v!='(Tümü)': blok.setdefault((sh,z if suz else re.sub(r'\d+','',z),*(re.sub(r'\d+','#',o) for o in ol)),{})[v]=sum(veri[i][1] for i in tut)
        for (sh,z,*_),b in blok.items():
            kalan=sum(t for k,t in veri if etiket(k) not in b)
            if sum(b.values())+kalan!=top: hata.append(f'{YER} {sh} {z} kırılımı: {sum(b.values())} + gösterilmeyen {kalan}, genel toplam {top}')
    YER='tr';return len(bak),hata
if __name__=='__main__':
    olcum()
    if sys.argv[1]=='--uret': uret(sys.argv[2]);sys.exit()
    g,h=denetle(sys.argv[1],sys.argv[2]);print(f'{g} ölçüt grubu, {len(h)} hata');print('\n'.join(h[:16]));sys.exit(1 if h or g<2 else 0)
