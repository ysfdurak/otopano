"""Küp arşivi eşitlik testi: HTML (arsiv_core.js, sql.js) ile eklenti (Otoarsiv.vba, LibreOffice bellek deposu) aynı demo izini üretmeli.
Karşılaştırılan: her adımın sayıları, yıl arşivi, rapor yıl toplamları, günlük (eski/yeni), özet; ayrıca 5 analiz sorgusunun metni."""
import subprocess,os,re,sys,pathlib
R=pathlib.Path(__file__).resolve().parents[3];scr=os.environ.get('SCR','/tmp')
js=os.path.join(scr,'arsiv_js.txt')
r=subprocess.run(['node',str(R/'html/test/oz/arsiv_motor.js'),js],capture_output=True,text=True)
if r.returncode: print(r.stdout,r.stderr);sys.exit('JS motoru hata verdi')
v=subprocess.run(['python3',str(R/'excel/test/ar/runarsiv.py')],capture_output=True,text=True,env={**os.environ,'SCR':scr})
keep=lambda t:[l for l in t.split('\n') if re.match(r'(ADIM|YIL|AY|RAPOR|RYIL|GUNLUK|OZET)\|',l)]
a=keep(open(js).read());b=keep(v.stdout)
bad=0
if len(a)!=len(b): print('satır sayısı farklı: JS',len(a),'VBA',len(b));bad+=1
for i,(x,y) in enumerate(zip(a,b)):
    if x!=y:
        bad+=1
        if bad<10: print('FARK',i,'\n  JS ',x,'\n  VBA',y)
print('iz satırı',len(a))
# Sorgu metinleri
core=(R/'html/src/arsiv_core.js').read_text()
jsq=re.findall(r"\{id:'(\w+)',ad:\[[^\]]*\],sql:`(.*?)`\}",core,re.S)
vba=(R/'excel/src/Otoarsiv.vba').read_text()
body=vba[vba.index('Private Function ArsQuerySql'):]
body=body[:body.index('End Function')]
cases=re.split(r'\n\s*Case (\d+)\n',body)[1:]
vq={}
for k,txt in zip(cases[0::2],cases[1::2]):
    toks=re.findall(r'"((?:[^"]|"")*)"|\bL\b',txt)
    out='';it=re.finditer(r'"((?:[^"]|"")*)"|\bL\b',txt.split('=',1)[1])
    for m in it: out+=('\n' if m.group(0)=='L' else m.group(1).replace('""','"'))
    vq[int(k)]=out
for i,(qid,sql) in enumerate(jsq,1):
    if vq.get(i)!=sql: bad+=1;print('SORGU FARKLI',qid,'\nJS:\n'+sql,'\nVBA:\n'+str(vq.get(i)))
print('sorgu',len(jsq))
print('ESIT' if not bad else 'FARK VAR: %d'%bad);sys.exit(1 if bad else 0)
