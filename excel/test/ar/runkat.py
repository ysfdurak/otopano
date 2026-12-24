import uno,subprocess,time,os,pathlib,re,json,pandas as pd,datetime as dt,zipfile,sys,openpyxl
import xml.dom.minidom as M
from com.sun.star.beans import PropertyValue
root=pathlib.Path(__file__).resolve().parents[2];scr=os.environ.get('SCR') or __import__('tempfile').mkdtemp();W=pathlib.Path(scr)/'kat';W.mkdir(exist_ok=True)
def veri(ad): return root.parent/'html/test/fixtures'/(ad+'.csv')   # html/test/k2.js ve k3.js'in ürettiği tablolar
wb=openpyxl.Workbook();wb.active['A1']='x';wb.save(W/'in.xlsx')
os.system(f"rm -f {W}/*.bmp {W}/out.xlam")
# Kendi profili ve boş bir port: açık bir LibreOffice ya da aynı anda koşan başka deneme karışmaz
import socket as _so
with _so.socket() as _s: _s.bind(('127.0.0.1',0));PORT=_s.getsockname()[1]
proc=subprocess.Popen(['soffice','-env:UserInstallation=file://'+scr+'/loprof','--headless','--norestore','--nologo',f'--accept=socket,host=localhost,port={PORT};urp;'],stdout=subprocess.DEVNULL,stderr=subprocess.DEVNULL)
for i in range(60):
    try:
        local=uno.getComponentContext();res=local.ServiceManager.createInstanceWithContext('com.sun.star.bridge.UnoUrlResolver',local)
        ctx=res.resolve(f'uno:socket,host=localhost,port={PORT};urp;StarOffice.ComponentContext');break
    except Exception: time.sleep(1)
desk=ctx.ServiceManager.createInstanceWithContext('com.sun.star.frame.Desktop',ctx)
hid=PropertyValue();hid.Name='Hidden';hid.Value=False
doc=desk.loadComponentFromURL('private:factory/scalc','_blank',0,(hid,))
d=pd.read_csv(veri('k2'),sep=';');d['Tarih']=pd.to_datetime(d['Tarih'],dayfirst=True)
ser=lambda v:(v.date()-dt.date(1899,12,30)).days
doc.Sheets.getByIndex(0).Name='Veri';S=doc.Sheets.getByName
rows=[tuple(d.columns)]+[tuple((float(ser(v)) if isinstance(v,pd.Timestamp) else (v if isinstance(v,str) else float(v))) for v in r) for r in d.itertuples(index=False)]
sh=S('Veri');sh.getCellRangeByPosition(0,0,len(d.columns)-1,len(d)).setDataArray(tuple(rows))
nf=doc.NumberFormats;loc=uno.createUnoStruct('com.sun.star.lang.Locale','tr','TR','');fk=nf.queryKey('DD.MM.YYYY',loc,False)
if fk<0: fk=nf.addNew('DD.MM.YYYY',loc)
sh.getCellRangeByPosition(0,1,0,len(d)).NumberFormat=fk
code=(root/'dist/Otopano.bas').read_text().replace('\r\n','\n').replace('Attribute VB_Name = "Otopano"\n','')
for n in ['AskCellUI','AskTextUI','AskYesUI','AskThree','ExcelFinds','ScenarioFolder']:
    code=re.sub(r'Private Function %s\('%n,'Private Function %s_P('%n,code)
code=code.replace('Private Sub Oops()','Private Sub Oops_P()').replace('Private Sub RunCommand(','Private Sub RunCommand_P(')
code=code.replace('MsgBox prompt, vbInformation, "Otopano"','Print #1, "SAY: " & Replace(prompt, vbCrLf, " / ")')
code=code.replace('For Each w In anySheet.Parent.Worksheets','For Each w In ActiveWorkbook.Worksheets').replace('Application.OnUndo','Rem').replace('Application.StatusBar','Rem X')
code=code.replace('Application.Union(','Union(').replace('Application.WorksheetFunction.CountA','WorksheetFunction.CountA')
code=re.sub(r'        Case "(?!tr")\w+": MapData = MapData_\w+\(\)\n','',code)
_ms=list(re.finditer(r'^(?:Public |Private )(?:Sub|Function) (\w+)',code,re.M))
_body={}
for _i,_m in enumerate(_ms):
    _body[_m[1].lower()]=(_m[1],code[_m.start():(_ms[_i+1].start() if _i+1<len(_ms) else len(code))])
_txt=(root/'test/ar/t.bas').read_text().split('Private Sub Go(')[0]+(root/'test/ar/kat.bas').read_text()
_seen=set();_st=[_txt]
while _st:
    t0=re.sub(r'"[^"\n]*"','""',_st.pop())
    for w in set(re.findall(r'[A-Za-z_]\w*',t0)):
        k=w.lower()
        if k in _body and k not in _seen:
            _seen.add(k);_st.append(_body[k][1])
code=code[:_ms[0].start()]+''.join(_body[k][1] for k in _body if k in _seen)
sys.path.insert(0,str(root/'test'));from shake import lxtrim,drop_ars;code=lxtrim(drop_ars(code),_txt)
# LibreOffice Basic metin havuzu sınırı (~62K): bu sınamada kullanılmayan yazıdan grafik durak listesi kısaltılır (yalnız sınama kopyası)
code=re.sub(r'(?m)^(\s*stopWords = )".*"$',r'\1" ve "',code)
# Bu sınama komut aramasını kullanmaz: aramadaki eş anlamlılar listesi sınama kopyasından çıkar (havuz sınırı)
code=re.sub(r'(?ms)^(Public Function CmdAlias\(ByVal id As String\) As String\n).*?^(End Function)',r'\1\2',code)
# Bu sınamanın kullanmadığı şerit simgesi ve yeni eksik değer işaretleri de sınama kopyasından çıkar (havuz sınırı)
code=code.replace(' & " imageMso=""" & ico(k) & """>"',' & ">"').replace(' & " imageMso=""ChartInsert"">"',' & ">"').replace('|error|#error|unknown|undefined|missing|','|')
# Türkçe sınamada T2'nin uzun İngilizce yarısı kullanılmaz: havuza girmesin (yalnız sınama kopyası)
if os.environ.get('OTOPANO_LANG')!='en': code=re.sub(r', "((?:[^"\n]|""){30,})"\)',lambda m:', "")' if re.search(r'[A-Za-z]{3,} [a-z]{2,}',m.group(1)) and not re.search(r'[\u00c0-\u017f]|\\u0',m.group(1)) else m.group(0),code)
else: code=re.sub(r'T2\((?:TX\()?"(?:[^"\n]|""){30,}"\)?, ',r'T2("", ',code)
print('kod',len(code),len(_seen),'metin',sum(len(x) for x in re.findall(r'"[^"\n]*"',code)))
libs=doc.BasicLibraries
if not libs.hasByName('Standard'): libs.createLibrary('Standard')
t=(root/'test/ar/t.bas').read_text().split('Private Sub Go(')[0]+(root/'test/ar/kat.bas').read_text()
libs.getByName('Standard').insertByName('Of','Option VBASupport 1\n'+code+t)
open(scr+'/mod.txt','w').write('Option VBASupport 1\n'+code+t)
out=os.path.join(scr,'kat.txt')
if os.path.exists(out): os.remove(out)
sp=doc.getScriptProvider().getScript('vnd.sun.star.script:Standard.Of.RunKat?language=Basic&location=document')
sp.invoke((out,str(W)),(),())
txt=open(out,errors='replace').read();L=txt.splitlines()
print('\n'.join(x[:200] for x in L if not x.startswith(('H|','SABLON','BAR|'))))
print('\n'.join(x[:110] for x in L if x.startswith('SABLON')))
doc.calculateAll()
H=S('Panom_Hesap')
col=lambda v:v-1
def block(b,n,c):
    return [[(H.getCellByPosition(b-1+j,3+i).getString() if j==0 else (H.getCellByPosition(b-1+j,3+i).getValue() if not H.getCellByPosition(b-1+j,3+i).getError() else None)) for j in range(c)] for i in range(n)]
heads=lambda b,c:[H.getCellByPosition(b-1+j,2).getString() for j in range(c)]
B={}
for x in L:
    if x.startswith('H|'):
        _,k,b,n,c=x.split('|');B[k]=(int(b),int(n),int(c))
ok=bad=0
def eq(name,a,b,tol=1e-6):
    global ok,bad
    if a is None or b is None or abs(a-b)>tol*max(1,abs(b)): bad+=1;print('FARK',name,a,b)
    else: ok+=1
sumT=d.groupby('Şehir').Tutar.sum();T=d.Tutar.sum()
# Kategori toplamlari
for k,grp,yc,fn in [('lollipop','Kategori','Tutar','sum'),('funnel','Şehir','Tutar','sum'),('treemap','Şehir','Tutar','sum'),('pareto','Şehir','Tutar','sum'),('waterfall','Şehir','Tutar','sum')]:
    b,n,c=B[k];rows=block(b,n,c);g=d.groupby(grp)[yc].sum()
    nn=n-1 if k=='waterfall' else n
    for r in rows[:nn]:
        if r[0]=='Diğer': continue
        eq(k+r[0],r[1],float(g[r[0]]))
    vals=[r[1] for r in rows[:nn]]
    assert vals==sorted(vals,reverse=True),(k,vals)
b,n,c=B['pareto'];r=block(b,n,c);eq('pareto son',r[-1][2],1.0)
b,n,c=B['waterfall'];r=block(b,n,c);eq('selale toplam',r[-1][1],float(T));eq('selale son birikim',r[-2][5],float(T))
for i in range(1,n-1): eq('selale taban',r[i][2],min(r[i-1][5],r[i][5]))
# Zaman
m=d.set_index('Tarih').Tutar.resample('MS').sum()
for k in ['cumul','moving']:
    b,n,c=B[k];r=block(b,n,c)
    assert n==len(m),(n,len(m))
    for i,v in enumerate(m): eq(k,r[i][1],float(v))
    if k=='cumul': eq('kum son',r[-1][2],float(T))
    else: eq('ma',r[5][2],float(m.iloc[3:6].mean()))
b,n,c=B['tLine'];r=block(b,n,c);mm=d.set_index('Tarih').Tutar.resample('MS').mean()
for i,v in enumerate(mm): eq('tLine ort',r[i][1],float(v))
b,n,c=B['yoy'];print('yoy',heads(b,c));r=block(b,n,c)
for j,y in enumerate(sorted(d.Tarih.dt.year.unique()),1):
    g=d[d.Tarih.dt.year==y].groupby(d.Tarih.dt.month).Tutar.sum()
    for mo in range(1,13):
        cell=H.getCellByPosition(b-1+j,3+mo-1)
        if mo in g.index: eq('yoy',cell.getValue(),float(g[mo]))
        elif not cell.getError(): bad+=1;print('yoy NA degil',y,mo)
b,n,c=B['slope'];r=block(b,n,c);hh=heads(b,c)
for x in r:
    for j,y in enumerate(hh[1:],1): eq('slope',x[j],float(d[(d.Kategori==x[0])&(d.Tarih.dt.year==int(y))].Tutar.sum()))
b,n,c=B['sunburst']
for i in range(n):
    a=H.getCellByPosition(b-1,3+i).getString();k=H.getCellByPosition(b,3+i).getString();eq('sun',H.getCellByPosition(b+1,3+i).getValue(),float(d[(d.Şehir==a)&(d.Kanal==k)].Tutar.sum()))
b,n,c=B['scatterL'];r=[(H.getCellByPosition(b-1,3+i).getValue(),H.getCellByPosition(b,3+i).getValue()) for i in range(n)];assert n==450 and [x[0] for x in r]==sorted(x[0] for x in r),n;ok+=1
g=d.groupby('Kategori')
for k in ['bubble','bullet','dumbbell','variance']:
    b,n,c=B[k];r=block(b,n,c)
    for x in r:
        eq(k,x[1],float(g.Tutar.sum()[x[0]]));eq(k,x[2],float(g.Hedef.sum()[x[0]]))
        if k=='variance': eq(k,x[3],float(g.Tutar.sum()[x[0]]-g.Hedef.sum()[x[0]]))
        if k=='bubble': eq(k,x[3],float(g.size()[x[0]]))
        if k=='bullet': eq(k,x[3],float(g.Tutar.sum()[x[0]]/g.Hedef.sum()[x[0]]))
b,n,c=B['combo'];r=block(b,n,c);h2=d.set_index('Tarih').Hedef.resample('MS').sum()
for i in range(n): eq('combo',r[i][1],float(m.iloc[i]));eq('combo',r[i][2],float(h2.iloc[i]))
b,n,c=B['gauge'];r=block(b,n,c);eq('g',r[0][1],float(d.Tutar.sum()));eq('g',r[1][1],float(d.Hedef.sum()));eq('g',r[2][1],float(d.Tutar.sum()/d.Hedef.sum()));eq('g',r[3][1]+r[4][1],1.0)
b,n,c=B['box'];r=block(b,n,c)
for x in r:
    v=d[d.Kategori==x[0]].Tutar
    for j,q in enumerate([0,.25,.5,.75,1],1): eq('box',x[j],float(v.quantile(q)))
b,n,c=B['tBar'];r=block(b,n,c)
for x in r: eq('say',x[1],float((d.Kanal==x[0]).sum()))
print('yardimci ok',ok,'fark',bad)
# KPI
P=S('Panom');row=[[P.getCellByPosition(c,r) for c in range(3,50)] for r in (1,2,3)]
for c in range(0,47,4):
    a,b,x=row[0][c],row[1][c],row[2][c]
    if a.getString(): print('KPI',a.getString(),'|',b.getString(),'|',x.getString()[:30],'|',b.getError() or x.getError())
print('exp',T,d.Hedef.sum(),T/d.Hedef.sum(),sumT.idxmax(),sumT.idxmin(),sumT.max(),sumT.min())
ls=m.iloc[-1]/m.iloc[-2]-1;print('delta',ls)
names=[s for s in doc.Sheets.ElementNames];print(names)
def errs(n):
    s=S(n);cur=s.createCursor();cur.gotoEndOfUsedArea(False);R=cur.RangeAddress.EndRow;C=cur.RangeAddress.EndColumn;e=0;f=0
    for r in range(R+1):
        for c in range(C+1):
            x=s.getCellByPosition(c,r)
            if x.getFormula().startswith('='):
                f+=1
                if x.getError(): e+=1
    return (n,'formul',f,'hata',e)
for n in names:
    if n.startswith(('Rapor','Takvim','Seyir')): print(errs(n))
ts=S('Takvim');tot=0
for r in range(4,11):
    for c in range(1,70):
        tot+=ts.getCellByPosition(c,r).getValue()
last=d.Tarih.max();first=max(d.Tarih.min(),last-pd.Timedelta(days=370));print('takvim',tot,d[d.Tarih>=first].Tutar.sum())
sk=S('Seyir');print('seyir',sk.getCellRangeByName('A4').getString(),sk.getCellRangeByName('B4').getValue(),d.groupby('Kanal').Tutar.sum().max())
out2=os.path.join(scr,'aud.txt')
ws=S('Veri');ws.getCellRangeByName('K2').setFormula('=G2*1.18+NOW()');ws.getCellRangeByName('K3').setFormula('=1/0');ws.getCellRangeByName('K4').setFormula('=SUM(G2:G3)')
doc.getScriptProvider().getScript('vnd.sun.star.script:Standard.Of.RunAud?language=Basic&location=document').invoke((out2,),(),())
print(open(out2,errors='replace').read()[:500])
for n in doc.Sheets.ElementNames:
    if n.startswith(('Sabit','Yenilenen','En uzun','Hata')):
        s=S(n);print(n,[[s.getCellByPosition(c,r).getString()[:24] for c in range(4)] for r in range(6)])
try: desk.terminate()
except Exception: pass
proc.terminate()
# QR/barkod

import xml.dom.minidom as M,subprocess
chk='''
import zxingcpp,sys
from PIL import Image
W=sys.argv[1]
T=["Merhaba","https://ornek.com/ürün?id=123&şehir=İstanbul","1234567890","a"*150,"ş"*400,"x"*1200]
for i,x in enumerate(T):
    im=Image.open(f"{W}/qr{i}.bmp").convert("L");r=zxingcpp.read_barcodes(im)
    print("QR",i,im.size,bool(r) and r[0].text==x,r[0].format if r else None)
for i,x in enumerate(["ABC-123","12345678","1234567","Otopano 2026","a"]):
    im=Image.open(f"{W}/bar{i}.bmp").convert("L");r=zxingcpp.read_barcodes(im)
    print("BAR",i,im.size,bool(r) and r[0].text==x,r[0].format if r else None)
'''
open(scr+'/zx.py','w').write(chk);print(subprocess.run(['python3','-I',scr+'/zx.py',str(W)],capture_output=True,text=True))
z=zipfile.ZipFile(W/'out.xlam');print('zip test',z.testzip(),z.namelist())
x=z.read('customUI/customUI.xml').decode('utf-8');D=M.parseString(x);print(z.read('_rels/.rels').decode()[:400])
btn=D.getElementsByTagName('button');men=D.getElementsByTagName('menu');grp=D.getElementsByTagName('group')
ids=[e.getAttribute('id') for e in list(btn)+list(men)+list(grp)];print('buton',len(btn),'menu',len(men),'grup',len(grp),'id tekil',len(ids)==len(set(ids)),'bayt',len(x))
pub=set(re.findall(r'^Public Sub (\w+)',(root/'dist/Otopano.bas').read_text(),re.M))
print('eksik',[b.getAttribute('tag') for b in btn if b.getAttribute('tag') not in pub][:10])
print('gruplar',[(g.getAttribute('label'),[m.getAttribute('label') for m in g.getElementsByTagName('menu')]) for g in grp])
print('ayni tag',len(btn)-len({b.getAttribute('tag') for b in btn}))
import shutil,openpyxl as O;shutil.copy(W/'out.xlam',W/'out.xlsx');wb2=O.load_workbook(W/'out.xlsx');print('acildi',wb2.sheetnames)
