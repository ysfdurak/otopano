"""10E4, 1E5 gibi kodlar eklentide A-1 gibi işlenir (1 Ocak 2027): aynı veri iki yazımla aynı özeti, aynı kırılımı verir; özet süzgecinden 1E5 seçilince
hücre 100000'e dönmez. Web yarısı: html/test/eslesme.js. Kullanım: python3 excel/test/ar/uslu_kod.py"""
import csv,pathlib,re,subprocess,sys
AR=pathlib.Path(__file__).resolve().parent;D=AR.parents[2]/'html/test/oz'
U=['10E4','1E5','2E3','7E2','31E4','5E1'];M=['A-1','B-2','C-3','D-4','E-5','F-6'];bad=0
def ok(k,t,x=None):
    global bad
    if not k: bad+=1
    print(('ok   ' if k else 'HATA ')+t+('' if k else ' -> '+repr(x)))
r=list(csv.reader(open(D/'1_satis.csv',encoding='utf-8-sig'),delimiter=';'));i=r[0].index('Şehir');s=sorted({x[i] for x in r[1:]});assert len(s)==len(U)
ad=['gecici_uslu.csv','gecici_metin.csv']
try:
    for f,K in zip(ad,(U,M)):
        m=dict(zip(s,K))
        with open(D/f,'w',encoding='utf-8',newline='') as h: csv.writer(h,delimiter=';').writerows([r[0][:i]+['Raf']+r[0][i+1:]]+[x[:i]+[m[x[i]]]+x[i+1:] for x in r[1:]])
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
print('TAMAM' if not bad else f'{bad} HATA');sys.exit(1 if bad else 0)
