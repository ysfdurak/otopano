"""Web–eklenti eşitliği (OTO-04): eklentinin yönetici özeti, web'in html/test/oz/esit_beklenen.json'daki sayılarını verir mi.
Web tarafını html/test/esit_ozet.js denetler. runoz.py eklentiyi LibreOffice'te çalıştırır, burada çıktısı okunur.
Kullanım: python3 excel/test/ar/esit_ozet.py [dosya ...]"""
import json,pathlib,re,subprocess,sys
AR=pathlib.Path(__file__).resolve().parent;D=AR.parents[2]/'html/test/oz'
B=json.loads((D/'esit_beklenen.json').read_text(encoding='utf-8'))
files=sys.argv[1:] or list(B)
c=subprocess.run([sys.executable,str(AR/'runoz.py'),*files],capture_output=True,text=True,timeout=900)
if c.returncode: print(c.stderr[-2000:])
bad=0
def ok(k,t,x=None):
    global bad
    if not k: bad+=1
    print(('ok   ' if k else 'HATA ')+t+('' if k else ' -> '+repr(x)))
bol=dict(re.findall(r'===== (\S+)\n(.*?)(?=\n=====|\Z)',c.stdout,re.S))
say=lambda s:float(s.replace(',','.'))
pct=lambda s:(lambda m:m[0].replace('−','-').replace('.',',') if m else None)(re.search(r'[+−-]?%[\d.,]+',s))
for f in files:
    t=bol.get(f,'');b=B[f]
    ok('BITTI' in t and 'HATA|' not in t,f+': özet kuruldu',t[-400:] or c.stdout[-400:])
    k=[l.split('|') for l in t.split('\n') if l.startswith('KART|')]
    if not k: continue
    yb=next((x for x in k if x[1]=='Yılbaşından beri'),None);ad=next((x for x in k if x[1] in('Kalem','Kayıt')),None)
    if b['ana'] is not None: ok(abs(say(k[0][3])-b['ana'])<.01,f+': ana sayı web ile aynı',(k[0],b['ana']))
    if b['degisim']: ok(pct(k[0][4])==b['degisim'],f+': değişim yüzdesi web ile aynı',(k[0],b['degisim']))
    ok((yb is None)==(b['yilbasi'] is None) and (yb is None or abs(say(yb[3])-b['yilbasi'])<.01),f+': yılbaşından beri web ile aynı',(yb,b['yilbasi']))
    if b['yilbasi_degisim']: ok(pct(yb[4])==b['yilbasi_degisim'],f+': yılbaşından beri değişim web ile aynı',(yb,b['yilbasi_degisim']))
    if b['adet'] is not None: ok(ad is not None and say(ad[3])==b['adet'],f+': adet web ile aynı',(ad,b['adet']))
print('TAMAM' if not bad else f'{bad} HATA');sys.exit(1 if bad else 0)
