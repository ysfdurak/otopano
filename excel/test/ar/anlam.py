"""Sayının anlamı ve ana sayı sorusu, eklenti tarafı: html/test/oz/anlam_beklenen.json'daki sayılar (programdan bağımsız hesaplanmış)
eklentide de çıkıyor mu, eklenti web'in sorduğu dosyalarda soruyor mu. Web yarısı: html/test/anlam_esit.js.
Kullanım: python3 excel/test/ar/anlam.py"""
import json,os,pathlib,re,subprocess,sys
AR=pathlib.Path(__file__).resolve().parent;D=AR.parents[2]/'html/test/oz'
B=json.loads((D/'anlam_beklenen.json').read_text(encoding='utf-8'));bad=0
def ok(k,t,x=None):
    global bad
    if not k: bad+=1
    print(('ok   ' if k else 'HATA ')+t+('' if k else ' -> '+repr(x)))
def kos(bas,files):
    c=subprocess.run([sys.executable,str(AR/'runoz.py'),*files],capture_output=True,text=True,timeout=900,env={**os.environ,'OZBAS':bas})
    if c.returncode: print(c.stderr[-1500:])
    return dict(re.findall(r'===== (\S+)\n(.*?)(?=\n=====|\Z)',c.stdout,re.S))
if len(sys.argv)>1: B={k:v for k,v in B.items() if k in sys.argv[1:]}
bol=kos('anlam.bas',list(B))
for f,b in B.items():
    t=bol.get(f,'');rol=next((l for l in t.split('\n') if l.startswith('ROL|')),'')
    k=[l.split('|') for l in t.split('\n') if l.startswith('KART|')]
    ok('BITTI' in t and 'HATA|' not in t,f+': özet kuruldu',t[-300:])
    ok(('ölçü: '+b['ana']) in rol,f+': ana sayı '+b['ana'],rol[:200])
    ana=next((x for x in k if x[1]==b['ana']),None)
    ok(ana is not None and abs(float(ana[3])-b['deger'])<.01,f+': ana sayının değeri bağımsız hesapla aynı',(ana,b['deger']))
    ok(('PROMPT ' in t)==b['sorar'],f+(': emin olmadığı için soruyor' if b['sorar'] else ': emin, sormuyor'),t[:200])
    if 'oynama' in b:
        cu=next((l for l in t.split('\n') if l.startswith('CUMLE|')),'')
        az='karşılaştırma için az' in cu;sakin='olağan oynaması içinde' in cu
        ok({'az':az and not sakin and 'göre' not in cu,'sakin':sakin and not az,'belirgin':not az and not sakin and 'göre' in cu}[b['oynama']],f+': değişim "'+b['oynama']+'" okunuyor',cu[:260])
        if 'bant' in b:
            mb=re.search(r'±%?([\d.,]+)',cu);ok(bool(mb) and abs(float(mb.group(1).replace(',','.'))-b['bant'])<.11,f+': olağan oynama bandı bağımsız hesapla aynı (±%'+str(b['bant'])+')',cu[:260])
    for n in b['olcu_degil']: ok(not any(x[1].startswith(n) for x in k),f+': '+n+' kartlarda yok',[x[1] for x in k])
    for n in b['toplanmaz']: ok(not any(x[1]==n for x in k),f+': '+n+' toplanmıyor (yalnız ortalama kartı olabilir)',[x[1] for x in k])
t=kos('anlam0.bas',['anlam_oda.csv']).get('anlam_oda.csv','')
k=[l.split('|') for l in t.split('\n') if l.startswith('KART|')]
ok('PROMPT ' in t and 'ölçü: Oda' not in t and bool(k) and not any(x[1]=='Oda' for x in k),'anlam_oda.csv: "0 = kayıtları say" denince Oda toplanmıyor',t[:500])
# Eklenti ölçüsüz tabloda zaman serisi kurmaz, liste özeti verir (web dönem bazında sayar): kayıt kartı tablodaki satır sayısıdır
ok(bool(k) and k[0][1]=='Kayıt' and abs(float(k[0][3])-240)<.01,'anlam_oda.csv: kayıt kartı 240 satır',k[:1])
print('TAMAM' if not bad else f'{bad} HATA');sys.exit(1 if bad else 0)
