# -*- coding: utf-8 -*-
import sys;sys.path.insert(0,'.')
from lamdefs import DEFS,SAMPLE
from lameval import Ev,P,Arr,XErr,is_num
def sheet():
    d={}
    for i,row in enumerate(SAMPLE,1):
        for j,v in enumerate(row,1):
            if v!='': d[(i,j)]=float(v) if isinstance(v,(int,float)) else v
    return d
def same(v,tok):
    if isinstance(v,XErr): return False
    if isinstance(v,bool): return tok==('TRUE' if v else 'FALSE')
    if is_num(v):
        try: return abs(v-float(tok))<1e-6
        except: return False
    if v is None: return tok==''
    return v==tok
def check(v,exp):
    rows=[r.split(',') for r in exp.split(';')]
    if not isinstance(v,Arr): v=Arr([[v]])
    if v.h!=len(rows) or any(len(r)!=v.w for r in rows): return False
    return all(same(v.r[i][j],rows[i][j]) for i in range(v.h) for j in range(v.w))
names={d[0].upper():d[2] for d in DEFS}
import re
from lameval import tokenize
# Statik denetim: LET/LAMBDA adları hücre başvurusu veya R/C olamaz; uzunluk; tanım sırası
FUN_OK=set('LAMBDA LET IF IFERROR CHOOSE ISOMITTED UPPER LOWER SUBSTITUTE TRIM LEN LEFT RIGHT MID REPT FIND SEARCH ISNUMBER ISNA N INT ABS MOD ROUND DAY MONTH YEAR DATE NUMBERVALUE SUM AVERAGE MIN MAX AND QUARTILE.INC SEQUENCE ROWS COLUMNS INDEX CHOOSECOLS TAKE HSTACK VSTACK TOROW UNIQUE FILTER SORT SORTBY SUMIFS AVERAGEIFS COUNTIFS COUNTIF MATCH TEXTJOIN TEXTSPLIT TEXTAFTER TEXTBEFORE MAP REDUCE SCAN REGEXEXTRACT REGEXREPLACE REGEXTEST'.split())
seen=set()
for d in DEFS:
    f=d[2];assert f.startswith('=LAMBDA('),d[0]
    assert len(f)<=255,(d[0],len(f))
    toks=tokenize(f[1:])
    for i,(k,v) in enumerate(toks):
        if k=='id' and toks[i+1][1]=='(':
            V=v.upper()
            if V.startswith('OTO.'): assert V in seen,(d[0],'tanım sırası',V)
            elif V not in FUN_OK and not re.fullmatch(r'[a-z]\w*',v): raise SystemExit('bilinmeyen fonksiyon %s %s'%(d[0],v))
        if k=='ref' and not re.search(r'\d+:',v) and toks[i+1][1] in (',',')'): pass
    for m in re.finditer(r'(?:LET|LAMBDA)\(([^()]*)',f):
        for nm in m[1].split(','):
            nm=nm.strip('[] ')
            if re.fullmatch(r'[A-Za-z]{1,3}\d+',nm) or nm.lower() in ('r','c') or re.fullmatch(r'[rRcC]\d*',nm):
                raise SystemExit('geçersiz ad %s içinde: %s'%(d[0],nm))
    def walk(n):
        if isinstance(n,tuple):
            if n[0]=='fn' and n[1] in ('LET','LAMBDA'):
                ps=n[2][0:-1:2] if n[1]=='LET' else n[2][:-1]
                for x in ps:
                    if x[0] not in ('name','opt'): raise SystemExit('geçersiz ad (hücre başvurusu) %s: %r'%(d[0],x))
                    if re.fullmatch(r'[rRcC]\d*',x[1]): raise SystemExit('geçersiz ad (R/C) %s: %s'%(d[0],x[1]))
            for y in n[1:]:
                if isinstance(y,list):
                    for z in y: walk(z)
                else: walk(y)
    walk(P(f).parse())
    seen.add(d[0].upper())
for bad in ['=LAMBDA(x,LET(c,1,c))','=LAMBDA(x,LET(q1,1,q1))']:
    try:
        d=('test',);f=bad;walk(P(f).parse());raise AssertionError('yakalanmadı '+bad)
    except SystemExit as e: pass
print('statik denetim tamam')
bad=0
for d in DEFS:
    ev=Ev(dict(names),sheet())
    try: v=ev.ev(P(d[4]).parse(),[])
    except XErr as e: v=e
    ok=check(v,d[5])
    if not ok: bad+=1
    print('OK ' if ok else 'HATA',d[0],'' if ok else repr(v))
print('hatalı',bad)
