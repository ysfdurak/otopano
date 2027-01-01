"""Excel'in SUMIFS eşleşmesini taklit eder ve bir kitaptaki özet formüllerinin yalnız kendi kodunu saydığını denetler (1 Ocak 2027).
LibreOffice bu hatayı göstermez: 012 ile 12'yi, 1E5 ile 10E4'ü, son hanesi farklı iki SSCC'yi ayırır; Excel birlikte toplar.
Kural: ölçüt de hücre de sayıya çevrilebiliyorsa 15 anlamlı haneyle sayı karşılaştırılır; joker varsa yalnız metin hücre tutar.
Gerçek Excel ölçümü (1 Ocak 2027, yedi metin kod, düz SUMIFS): 31, 31, 31, 96, 96, 384, 384; her koşuda yeniden denetlenir.
Kullanım: sumifs_benzet.py <özet.xlsx> <sütun adı>   |   sumifs_benzet.py --uret <veri.xlsx>"""
import datetime as dt,re,sys
from decimal import Decimal
from openpyxl import Workbook,load_workbook
import openpyxl.reader.excel as _oku;_oku.find_images=lambda *a:([],[])   # LibreOffice'in yazdığı boş grafik okumayı düşürüyor; grafik gerekmez
SSCC=['386900000000000011','386900000000000028'];KODLAR=['012','12','0012','007','7','1E5','10E4',*SSCC,'A1','B2']
def sayi(v):
    if isinstance(v,bool): return None
    if isinstance(v,(int,float)): v=repr(v)
    if not isinstance(v,str) or not re.fullmatch(r'\s*[+-]?(\d+\.?\d*|\.\d+)(e[+-]?\d{1,3})?\s*',v,re.I): return None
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
def yazi(v): return 'TRUE' if v is True else 'FALSE' if v is False else '' if v is None else str(v)
def hesap(f,hucre):
    t=TOK.findall(f);assert ''.join(t)==re.sub(r'\s+(?=(?:[^"]*"[^"]*")*[^"]*$)','',f),f
    i=0
    def al(x=None):
        nonlocal i
        y=t[i];i+=1;assert x is None or y==x,(y,x,f);return y
    def kars():
        a=birles()
        while i<len(t) and t[i] in('=','<>','>','<','>=','<='):
            o=al();b=birles();m=lambda v:(1,v.lower()) if isinstance(v,str) else (0,v or 0)
            a={'=':m(a)==m(b),'<>':m(a)!=m(b),'>':m(a)>m(b),'<':m(a)<m(b),'>=':m(a)>=m(b),'<=':m(a)<=m(b)}[o]
        return a
    def birles():
        a=oge()
        while i<len(t) and t[i]=='&': al();a=yazi(a)+yazi(oge())
        return a
    def oge():
        x=al()
        if x[0]=='"': return x[1:-1].replace('""','"')
        if x=='(': v=kars();al(')');return v
        if re.fullmatch(r'\d+(\.\d+)?',x): return float(x) if '.' in x else int(x)
        if re.fullmatch(r'\$?[A-Z]{1,3}\$?\d+',x): return hucre(x.replace('$',''))
        al('(');a=[]
        while t[i]!=')':
            a.append(kars())
            if t[i]==',': al()
        al(')')
        if x=='IF': return a[1] if a[0] else a[2]
        if x=='OR': return any(a)
        if x=='AND': return all(a)
        if x=='ISNUMBER': return isinstance(a[0],(int,float)) and not isinstance(a[0],bool)
        if x=='SEARCH': k=yazi(a[1]).lower().find(a[0].lower());return k+1 if k>=0 else '#VALUE!'
        if x=='LEFT': return yazi(a[0])[:a[1] if len(a)>1 else 1]
        if x=='LEN': return len(yazi(a[0]))
        if x=='REPT': return a[0]*a[1]
        if x=='CHAR': return chr(a[0])
        raise ValueError(x)
    v=kars();assert i==len(t),f;return v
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
                    w.append([dt.date(y,a,1),int(k) if k=='12' and n%3==0 else k,g,t]);n+=1   # 12'lerin bir kısmı sayı hücresi
                    w.cell(w.max_row,1).number_format='dd.mm.yyyy'
                    T[k,y,a]=T.get((k,y,a),0)+t
    w.column_dimensions['B'].width=22;wb.save(yol);return T
def denetle(yol,ad):
    wb=load_workbook(yol);adlar={k:v.attr_text for y in(wb,*wb.worksheets) for k,v in y.defined_names.items()};ref=re.compile(r"^'?([^'!]+)'?!\$?([A-Z]+)\$?(\d+)")
    def sutun(x):
        m=ref.match(adlar.get(x.split('!')[-1],x))
        if not m or m[1] not in wb.sheetnames: return None
        s=wb[m[1]];b=int(m[3])
        return s,m[2],b,s[f'{m[2]}{b-1}'].value if b>1 else None
    bak={};hata=[];grup=0;kod=None
    for s in wb:
        for sat in s.iter_rows():
            for c in sat:
                if not isinstance(c.value,str) or c.value[0]!='=': continue
                for m in re.finditer(r'(SUMIFS|COUNTIFS|AVERAGEIFS)\(',c.value):
                    p=ayir(c.value[m.end():]);p=p[m[1]!='COUNTIFS':];g={}
                    for x,o in zip(p[::2],p[1::2]):
                        h=sutun(x)
                        if not h or h[3]!=ad: continue
                        if kod is None: kod=[h[0][f'{h[1]}{r}'].value for r in range(h[2],h[0].max_row+1)];kod=[v for v in kod if v is not None]
                        for z in set(re.findall(r'\$?[A-Z]{1,3}\$?\d+',re.sub(r'"[^"]*"','',o))): g.setdefault(z.replace('$',''),[]).append(o)
                    for z,ol in g.items():
                        suz='CHAR(1)' in ol[0];key=(s.title,z,*ol)
                        if key in bak: continue
                        bak[key]=1;grup+=1
                        for v in (sorted({yazi(k) for k in kod})+['(Tümü)'] if suz else [s[z].value]):
                            # Süzgeçten seçilen kod Genel hücrede sayıya döner; yalnız '@' biçimli hücrede yazı kalır
                            hv=v if not suz or v=='(Tümü)' or s[z].number_format=='@' or sayi(v) is None else int(sayi(v))
                            olc=[hesap(o,lambda _:hv) for o in ol]
                            tut=[k for k in kod if all(uyar(k,o) for o in olc)];bek=kod if v=='(Tümü)' else [k for k in kod if yazi(k).lower()==yazi(v).lower()]
                            if tut!=bek or not bek: hata.append(f'{s.title}!{c.coordinate} {"süzgeç " if suz else ""}{v}: {len(tut)} satır, doğrusu {len(bek)}; tutanlar {sorted({yazi(k) for k in tut})}')
    return grup,hata
if __name__=='__main__':
    olcum()
    if sys.argv[1]=='--uret': uret(sys.argv[2]);sys.exit()
    g,h=denetle(sys.argv[1],sys.argv[2]);print(f'{g} ölçüt grubu, {len(h)} hata');print('\n'.join(h[:12]));sys.exit(1 if h or g<2 else 0)
