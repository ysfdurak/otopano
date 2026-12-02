# -*- coding: utf-8 -*-
"""Küçük Excel formül değerlendiricisi: OTO. LAMBDA tanımlarını Excel olmadan sınamak için.
Excel'in dizi yayılımı, aralık zorunluluğu (SUMIFS/COUNTIF), büyük-küçük harf duyarsız karşılaştırma taklit edilir.
Gerçek Excel'in yerini tutmaz; eklenti Excel'de ayrıca kendi kendini sınar."""
import re,math,sys
from datetime import date,timedelta
sys.setrecursionlimit(5000)

class XErr(Exception):
    def __init__(s,n): s.n=n
    def __repr__(s): return s.n
    def __eq__(s,o): return isinstance(o,XErr) and o.n==s.n
    __hash__=None
NA=XErr('#N/A');VAL=XErr('#VALUE!');DIV=XErr('#DIV/0!');NAME=XErr('#NAME?');CALC=XErr('#CALC!');NUM=XErr('#NUM!')
class Arr:
    def __init__(s,rows,rng=False):
        s.r=[list(x) for x in rows];s.rng=rng
    @property
    def h(s): return len(s.r)
    @property
    def w(s): return len(s.r[0])
    def flat(s): return [v for row in s.r for v in row]
    def __repr__(s): return 'Arr(%r)'%s.r
class Lam:
    def __init__(s,params,body,env): s.params=params;s.body=body;s.env=env
class Omit: pass
OMIT=Omit()

# ---------- ayrıştırıcı ----------
TOK=re.compile(r'\s*(?:(?P<num>\d+(?:\.\d+)?(?:E[+-]?\d+)?)|(?P<str>"(?:[^"]|"")*")|(?P<ref>\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?)(?![\w.(])|(?P<id>[A-Za-z_][\w.]*)|(?P<op><>|<=|>=|[-+*/^&=<>(),;{}\[\]%]))',re.I)
def tokenize(s):
    i=0;out=[]
    while i<len(s):
        if s[i].isspace(): i+=1;continue
        m=TOK.match(s,i)
        if not m or m.end()==i: raise SyntaxError('belirteç: '+s[i:i+20])
        k=m.lastgroup;v=m.group(k);out.append((k,v));i=m.end()
    out.append(('end',''));return out
class P:
    def __init__(s,src):
        if src.startswith('='): src=src[1:]
        s.t=tokenize(src);s.i=0
    def pk(s): return s.t[s.i]
    def nx(s): x=s.t[s.i];s.i+=1;return x
    def ex(s,v):
        x=s.nx()
        if x[1]!=v: raise SyntaxError('beklenen %s, gelen %s'%(v,x))
    def parse(s):
        e=s.cmp()
        if s.pk()[0]!='end': raise SyntaxError('fazla: %s'%(s.pk(),))
        return e
    def cmp(s):
        a=s.cat()
        while s.pk()[1] in ('=','<>','<','>','<=','>='):
            o=s.nx()[1];a=('bin',o,a,s.cat())
        return a
    def cat(s):
        a=s.add()
        while s.pk()[1]=='&': s.nx();a=('bin','&',a,s.add())
        return a
    def add(s):
        a=s.mul()
        while s.pk()[1] in ('+','-'): o=s.nx()[1];a=('bin',o,a,s.mul())
        return a
    def mul(s):
        a=s.pw()
        while s.pk()[1] in ('*','/'): o=s.nx()[1];a=('bin',o,a,s.pw())
        return a
    def pw(s):
        a=s.un()
        while s.pk()[1]=='^': s.nx();a=('bin','^',a,s.un())
        return a
    def un(s):
        if s.pk()[1]=='-': s.nx();return ('neg',s.un())
        if s.pk()[1]=='+': s.nx();return s.un()
        return s.post()
    def post(s):
        a=s.atom()
        while s.pk()[1]=='(':
            s.nx();args=s.args();a=('call',a,args)
        return a
    def args(s):
        out=[]
        if s.pk()[1]==')': s.nx();return out
        while True:
            if s.pk()[1] in (',',')'): out.append(('omit',))
            elif s.pk()[1]=='[':
                s.nx();k,v=s.nx();s.ex(']');out.append(('opt',v))
            else: out.append(s.cmp())
            x=s.nx()[1]
            if x==')': return out
            if x!=',': raise SyntaxError('argüman ayırıcı: '+x)
    def atom(s):
        k,v=s.nx()
        if k=='num': return ('lit',float(v))
        if k=='str': return ('lit',v[1:-1].replace('""','"'))
        if k=='ref': return ('ref',v.replace('$','').upper())
        if k=='id':
            if s.pk()[1]=='(':
                s.nx();return ('fn',v.upper(),s.args())
            if v.upper() in ('TRUE','FALSE'): return ('lit',v.upper()=='TRUE')
            return ('name',v)
        if v=='(':
            e=s.cmp();s.ex(')');return e
        if v=='{':
            rows=[[]]
            while True:
                neg=False
                if s.pk()[1]=='-': s.nx();neg=True
                kk,vv=s.nx()
                val=float(vv) if kk=='num' else (vv[1:-1].replace('""','"') if kk=='str' else vv.upper()=='TRUE')
                rows[-1].append(-val if neg else val)
                d=s.nx()[1]
                if d=='}': break
                if d==';': rows.append([])
                elif d!=',': raise SyntaxError('dizi')
            return ('lit',Arr(rows))
        raise SyntaxError('beklenmeyen %s %s'%(k,v))

# ---------- yardımcılar ----------
def col2n(c):
    n=0
    for ch in c: n=n*26+ord(ch)-64
    return n
def is_num(v): return isinstance(v,(int,float)) and not isinstance(v,bool)
def scal(v):
    if isinstance(v,Arr): return v.r[0][0]
    return v
def num(v):
    v=scal(v)
    if isinstance(v,XErr): raise v
    if isinstance(v,bool): return 1.0 if v else 0.0
    if v is None or v=='': return 0.0
    if is_num(v): return float(v)
    try: return float(v)
    except: raise VAL
def txt(v):
    v=scal(v)
    if isinstance(v,XErr): raise v
    if v is None: return ''
    if isinstance(v,bool): return 'TRUE' if v else 'FALSE'
    if is_num(v):
        if float(v).is_integer(): return str(int(v))
        return repr(float(v))
    return v
def truth(v):
    v=scal(v)
    if isinstance(v,XErr): raise v
    if isinstance(v,str):
        if v=='': return False
        raise VAL
    return bool(v) if v is not None else False
def bcast(*xs):
    """Dizileri ortak boyuta yayar; tek değerli olanlar çoğalır."""
    arrs=[x for x in xs if isinstance(x,Arr)]
    if not arrs: return None
    H=max(a.h for a in arrs);W=max(a.w for a in arrs)
    def get(x,i,j):
        if not isinstance(x,Arr): return x
        ii=0 if x.h==1 else i;jj=0 if x.w==1 else j
        if ii>=x.h or jj>=x.w: return NA
        return x.r[ii][jj]
    return H,W,get
def lift(f,*xs):
    b=bcast(*xs)
    if b is None: return safe(f,*xs)
    H,W,get=b
    return Arr([[safe(f,*[get(x,i,j) for x in xs]) for j in range(W)] for i in range(H)])
def safe(f,*a):
    try: return f(*a)
    except XErr as e: return e
def eq(a,b):
    if isinstance(a,str) and isinstance(b,str): return a.lower()==b.lower()
    if a is None: a='' if isinstance(b,str) else 0.0
    if b is None: b='' if isinstance(a,str) else 0.0
    if is_num(a) and is_num(b): return abs(a-b)<1e-12
    return a==b
def lt(a,b):
    # Excel: sayı < metin < mantıksal
    def rk(x):
        if x is None: return (0,0)
        if isinstance(x,bool): return (2,x)
        if is_num(x): return (0,x)
        return (1,x.lower())
    return rk(a)<rk(b)
def binop(o,a,b):
    if isinstance(a,XErr): raise a
    if isinstance(b,XErr): raise b
    if o=='&': return txt(a)+txt(b)
    if o in ('=','<>','<','>','<=','>='):
        e=eq(a,b)
        if o=='=': return e
        if o=='<>': return not e
        if o=='<': return lt(a,b)
        if o=='>': return lt(b,a)
        if o=='<=': return e or lt(a,b)
        if o=='>=': return e or lt(b,a)
    x=num(a);y=num(b)
    if o=='+': return x+y
    if o=='-': return x-y
    if o=='*': return x*y
    if o=='/':
        if y==0: raise DIV
        return x/y
    if o=='^': return x**y
def serial2date(n): return date(1899,12,30)+timedelta(days=int(n))
def date2serial(d): return (d-date(1899,12,30)).days

class Ev:
    def __init__(s,names=None,sheet=None):
        s.names=names or {};s.sheet=sheet or {}
    def ref(s,r):
        if ':' in r: a,b=r.split(':')
        else: a=b=r
        ma=re.match(r'([A-Z]+)(\d+)',a);mb=re.match(r'([A-Z]+)(\d+)',b)
        c1,r1,c2,r2=col2n(ma[1]),int(ma[2]),col2n(mb[1]),int(mb[2])
        return Arr([[s.sheet.get((i,j)) for j in range(c1,c2+1)] for i in range(r1,r2+1)],rng=True)
    def ev(s,n,env):
        k=n[0]
        if k=='lit': return n[1]
        if k=='ref': return s.ref(n[1])
        if k=='name':
            nm=n[1].upper()
            for e in env[::-1]:
                if nm in e: return e[nm]
            if nm in s.names: return s.getname(nm)
            raise NAME
        if k=='neg': return lift(lambda v:-num(v),s.ev(n[1],env))
        if k=='bin':
            a=s.ev(n[2],env);b=s.ev(n[3],env)
            return lift(lambda x,y:binop(n[1],x,y),a,b)
        if k=='call':
            f=s.ev(n[1],env)
            return s.apply(f,[s.ev(a,env) if a[0]!='omit' else OMIT for a in n[2]])
        if k=='fn': return s.fn(n[1],n[2],env)
        if k=='omit': return OMIT
        raise SyntaxError(k)
    def getname(s,nm):
        v=s.names[nm]
        if isinstance(v,str): v=s.names[nm]=s.ev(P(v).parse(),[])
        return v
    def apply(s,f,args):
        if not isinstance(f,Lam): raise VAL
        e={}
        for i,(p,opt) in enumerate(f.params):
            if i<len(args) and args[i] is not OMIT: e[p]=args[i]
            elif opt: e[p]=OMIT
            else: raise VAL
        if len(args)>len(f.params): raise VAL
        return s.ev(f.body,f.env+[e])
    def fn(s,F,a,env):
        E=lambda i: s.ev(a[i],env) if i<len(a) and a[i][0]!='omit' else OMIT
        for en in env[::-1]:
            if F in en:
                return s.apply(en[F],[E(i) for i in range(len(a))])
        if F.startswith('OTO.') or F in s.names:
            return s.apply(s.getname(F),[E(i) for i in range(len(a))])
        if F=='LAMBDA':
            ps=[]
            for x in a[:-1]:
                if x[0]=='name': ps.append((x[1].upper(),False))
                elif x[0]=='opt': ps.append((x[1].upper(),True))
                else: raise SyntaxError('LAMBDA parametresi')
            return Lam(ps,a[-1],env)
        if F=='LET':
            e={};env2=env+[e]
            for i in range(0,len(a)-1,2):
                if a[i][0]!='name': raise SyntaxError('LET adı')
                e[a[i][1].upper()]=s.ev(a[i+1],env2)
            return s.ev(a[-1],env2)
        if F=='IF':
            c=E(0)
            if isinstance(c,Arr):
                t=E(1);f=E(2) if len(a)>2 else False
                return lift(lambda cc,tt,ff:(tt if truth(cc) else ff),c,t,f)
            if isinstance(c,XErr): return c
            if truth(c): return E(1)
            return E(2) if len(a)>2 else False
        if F=='IFERROR':
            try: v=E(0)
            except XErr: return E(1)
            if isinstance(v,XErr): return E(1)
            if isinstance(v,Arr):
                alt=E(1);return lift(lambda x,y:(y if isinstance(x,XErr) else x),v,alt)
            return v
        if F=='CHOOSE':
            i=E(0)
            return lift(lambda k:None,i) if False else s._choose(i,[E(j) for j in range(1,len(a))])
        if F=='ISOMITTED': return E(0) is OMIT
        args=[E(i) for i in range(len(a))]
        for x in args:
            if isinstance(x,XErr) and F not in ('ISNA','ISNUMBER','IFERROR'): return x
        return s.call(F,args)
    def _choose(s,i,opts):
        if isinstance(i,Arr): return lift(lambda k:scal(opts[int(num(k))-1]),i)
        k=int(num(i))
        if k<1 or k>len(opts): raise VAL
        return opts[k-1]
    def call(s,F,A):
        g=lambda i,d=OMIT:(A[i] if i<len(A) and A[i] is not OMIT else d)
        def arr(x):
            if isinstance(x,Arr): return x
            return Arr([[x]])
        if F=='UPPER': return lift(lambda v:txt(v).upper(),A[0])
        if F=='LOWER': return lift(lambda v:txt(v).lower(),A[0])
        if F=='SUBSTITUTE': return lift(lambda t,o,n:txt(t).replace(txt(o),txt(n)) if txt(o) else txt(t),A[0],A[1],A[2])
        if F=='TRIM': return lift(lambda v:re.sub(' +',' ',txt(v).strip(' ')),A[0])
        if F=='LEN': return lift(lambda v:float(len(txt(v))),A[0])
        if F=='LEFT': return lift(lambda v,n:txt(v)[:int(num(n))],A[0],g(1,1.0))
        if F=='RIGHT': return lift(lambda v,n:(txt(v)[-int(num(n)):] if int(num(n)) else ''),A[0],g(1,1.0))
        if F=='MID':
            def mid(v,st,n):
                st=int(num(st));n=int(num(n))
                if st<1: raise VAL
                return txt(v)[st-1:st-1+n]
            return lift(mid,A[0],A[1],A[2])
        if F=='REPT': return lift(lambda v,n:txt(v)*int(num(n)),A[0],A[1])
        if F=='FIND':
            def fd(f,t):
                p=txt(t).find(txt(f))
                if p<0: raise VAL
                return float(p+1)
            return lift(fd,A[0],A[1])
        if F=='SEARCH':
            def sr(f,t):
                p=txt(t).lower().find(txt(f).lower())
                if p<0: raise VAL
                return float(p+1)
            return lift(sr,A[0],A[1])
        if F=='ISNUMBER': return lift(lambda v:is_num(v),A[0])
        if F=='ISNA': return lift(lambda v:isinstance(v,XErr) and v.n=='#N/A',A[0])
        if F=='N': return lift(lambda v:v if is_num(v) else 0.0,A[0])
        if F=='INT': return lift(lambda v:float(math.floor(num(v))),A[0])
        if F=='ABS': return lift(lambda v:abs(num(v)),A[0])
        if F=='MOD':
            def md(x,y):
                x=num(x);y=num(y)
                if y==0: raise DIV
                return x-y*math.floor(x/y)
            return lift(md,A[0],A[1])
        if F=='ROUND':
            def rd(x,d):
                x=num(x);d=int(num(d));m=10**d
                return math.floor(abs(x)*m+0.5)/m*(1 if x>=0 else -1)
            return lift(rd,A[0],A[1])
        if F=='DAY': return lift(lambda v:float(serial2date(num(v)).day),A[0])
        if F=='MONTH': return lift(lambda v:float(serial2date(num(v)).month),A[0])
        if F=='YEAR': return lift(lambda v:float(serial2date(num(v)).year),A[0])
        if F=='DATE':
            def dt(y,m,d):
                y=int(num(y));m=int(num(m));d=int(num(d))
                y+= (m-1)//12;m=(m-1)%12+1
                return float(date2serial(date(y,m,1))+d-1)
            return lift(dt,A[0],A[1],A[2])
        if F=='NUMBERVALUE':
            def nv(t,dec,grp):
                t=txt(t).replace(txt(grp),'')
                t=t.replace(txt(dec),'.')
                if t.count('.')>1: raise VAL
                try: return float(t)
                except: raise VAL
            return lift(nv,A[0],A[1],A[2])
        if F in ('SUM','AVERAGE','MIN','MAX'):
            vals=[]
            for x in A:
                if isinstance(x,Arr):
                    for v in x.flat():
                        if isinstance(v,XErr): raise v
                        if is_num(v): vals.append(v)
                else: vals.append(num(x))
            if F=='SUM': return float(sum(vals))
            if F=='AVERAGE':
                if not vals: raise DIV
                return sum(vals)/len(vals)
            if not vals: return 0.0
            return float(min(vals) if F=='MIN' else max(vals))
        if F=='AND':
            r=True
            for x in A:
                for v in arr(x).flat(): r=r and truth(v)
            return r
        if F=='QUARTILE.INC':
            v=sorted(x for x in arr(A[0]).flat() if is_num(x));q=num(A[1])
            p=(len(v)-1)*q/4;lo=math.floor(p);fr=p-lo
            return v[lo]+(v[min(lo+1,len(v)-1)]-v[lo])*fr
        if F=='SEQUENCE':
            n=int(num(A[0]));m=int(num(g(1,1.0)));st=num(g(2,1.0));sp=num(g(3,1.0))
            return Arr([[st+sp*(i*m+j) for j in range(m)] for i in range(n)])
        if F=='ROWS': return float(arr(A[0]).h)
        if F=='COLUMNS': return float(arr(A[0]).w)
        if F=='INDEX':
            x=arr(A[0])
            def ix(i,j=None):
                i=int(num(i))
                if j is None:
                    if x.h==1: return x.r[0][i-1]
                    if x.w==1: return x.r[i-1][0]
                    raise REF_ERR
                return x.r[i-1][int(num(j))-1]
            if isinstance(g(1),Arr): return lift(lambda i:ix(i),A[1])
            return ix(A[1]) if len(A)<3 else ix(A[1],A[2])
        if F=='CHOOSECOLS':
            x=arr(A[0]);out=[]
            for k in A[1:]:
                k=int(num(k));k=k if k>0 else x.w+k+1
                if k<1 or k>x.w: raise VAL
                out.append(k-1)
            return Arr([[row[k] for k in out] for row in x.r])
        if F=='TAKE':
            x=arr(A[0]);n=int(num(A[1]))
            rows=x.r[:n] if n>=0 else x.r[n:]
            return Arr(rows)
        if F=='HSTACK':
            xs=[arr(x) for x in A];H=max(x.h for x in xs)
            return Arr([[v for x in xs for v in (x.r[i] if i<x.h else [NA]*x.w)] for i in range(H)])
        if F=='VSTACK':
            xs=[arr(x) for x in A];W=max(x.w for x in xs)
            return Arr([row+[NA]*(W-len(row)) for x in xs for row in x.r])
        if F=='TOROW': return Arr([arr(A[0]).flat()])
        if F=='UNIQUE':
            x=arr(A[0]);seen=[];out=[]
            for row in x.r:
                key=tuple((v.lower() if isinstance(v,str) else v) for v in row)
                if key not in seen: seen.append(key);out.append(row)
            return Arr(out)
        if F=='FILTER':
            x=arr(A[0]);inc=arr(A[1])
            if inc.w==1 and inc.h==x.h: rows=[row for row,c in zip(x.r,inc.flat()) if truth(c)]
            else: raise VAL
            if not rows:
                if g(2) is OMIT: raise CALC
                return g(2)
            return Arr(rows)
        if F=='SORT':
            x=arr(A[0]);import functools
            def c(p,q):
                if eq(p[0],q[0]): return 0
                return -1 if lt(p[0],q[0]) else 1
            return Arr(sorted(x.r,key=functools.cmp_to_key(c)))
        if F=='SORTBY':
            x=arr(A[0]);by=arr(A[1]).flat();o=num(g(2,1.0));import functools
            idx=list(range(x.h))
            def c(i,j):
                if eq(by[i],by[j]): return 0
                r=-1 if lt(by[i],by[j]) else 1
                return r if o>0 else -r
            idx.sort(key=functools.cmp_to_key(c))
            return Arr([x.r[i] for i in idx])
        if F in ('SUMIFS','AVERAGEIFS','COUNTIFS','COUNTIF'):
            if F=='COUNTIF': rng=None;pairs=[(A[0],A[1])]
            elif F=='COUNTIFS': rng=None;pairs=[(A[i],A[i+1]) for i in range(0,len(A),2)]
            else: rng=A[0];pairs=[(A[i],A[i+1]) for i in range(1,len(A),2)]
            for r,_ in pairs+([(rng,0)] if rng is not None else []):
                if not (isinstance(r,Arr) and r.rng): raise VAL  # Excel: aralık şart
            def one(*crits):
                n=0;tot=0.0;cnt=0
                H=pairs[0][0].h
                for i in range(H):
                    ok=True
                    for (r,_),c in zip(pairs,crits):
                        if not crit_ok(r.r[i][0],c): ok=False;break
                    if ok:
                        if rng is not None:
                            v=rng.r[i][0]
                            if is_num(v): tot+=v;cnt+=1
                        else: cnt+=1
                if F in ('COUNTIFS','COUNTIF'): return float(cnt)
                if F=='SUMIFS': return tot
                if cnt==0: raise DIV
                return tot/cnt
            return lift(one,*[c for _,c in pairs])
        if F=='MATCH':
            look=arr(A[1]).flat()
            def m(v):
                for i,x in enumerate(look):
                    if eq(x,v) and not (x is None): return float(i+1)
                raise NA
            return lift(m,A[0])
        if F=='TEXTJOIN':
            d=txt(A[0]);ign=truth(A[1]);parts=[]
            for x in A[2:]:
                for v in arr(x).flat():
                    t=txt(v)
                    if ign and t=='': continue
                    parts.append(t)
            return d.join(parts)
        if F=='TEXTSPLIT':
            t=txt(A[0]);d=txt(A[1]);ps=t.split(d)
            return Arr([ps])
        if F=='TEXTAFTER':
            t=txt(A[0]);d=txt(A[1]);p=t.find(d)
            if p<0: raise NA
            return t[p+len(d):]
        if F=='TEXTBEFORE':
            t=txt(A[0]);d=txt(A[1]);p=t.find(d)
            if p<0: raise NA
            return t[:p]
        if F in ('MAP','REDUCE','SCAN'):
            if F=='MAP':
                f=A[-1];xs=A[:-1]
                b=bcast(*xs)
                if b is None: return s.apply(f,xs)
                H,W,get=b
                return Arr([[scal(s.apply(f,[get(x,i,j) for x in xs])) for j in range(W)] for i in range(H)])
            acc=A[0];x=arr(A[1]);f=A[2];out=[]
            for row in x.r:
                orow=[]
                for v in row:
                    acc=scal(s.apply(f,[acc,v]));orow.append(acc)
                out.append(orow)
            return acc if F=='REDUCE' else Arr(out)
        if F in ('REGEXEXTRACT','REGEXREPLACE','REGEXTEST'):
            flags=0
            if F=='REGEXEXTRACT' and len(A)>3 and num(A[3])==1: flags=re.I
            if F=='REGEXREPLACE' and len(A)>4 and num(A[4])==1: flags=re.I
            if F=='REGEXTEST' and len(A)>2 and num(A[2])==1: flags=re.I
            pat=txt(A[1])
            if F=='REGEXEXTRACT':
                def rx(t):
                    m=re.search(pat,txt(t),flags)
                    if not m: raise NA
                    return m.group(0)
                return lift(rx,A[0])
            if F=='REGEXREPLACE': return lift(lambda t:re.sub(pat,txt(A[2]).replace('$','\\'),txt(t),flags=flags),A[0])
            return lift(lambda t:bool(re.search(pat,txt(t),flags)),A[0])
        raise NAME
REF_ERR=XErr('#REF!')
def crit_ok(v,c):
    if isinstance(c,str):
        m=re.match(r'(<>|<=|>=|<|>|=)(.*)$',c)
        if m:
            o,rest=m[1],m[2]
            try: rv=float(rest)
            except: rv=rest
            if v is None: return o=='<>' if rest!='' else o=='='
            if is_num(rv) and not is_num(v): return o=='<>'
            return binop(o,v,rv)
        return v is not None and eq(v,c)
    return v is not None and eq(v,c)
