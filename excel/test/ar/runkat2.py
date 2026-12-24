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
d=pd.read_csv(veri('k3'),sep=';');d['Tarih']=pd.to_datetime(d['Tarih'],dayfirst=True);d['Bitiş']=pd.to_datetime(d['Bitiş'],dayfirst=True)
ser=lambda v:(v.date()-dt.date(1899,12,30)).days
doc.Sheets.getByIndex(0).Name='Veri';S=doc.Sheets.getByName
rows=[tuple(d.columns)]+[tuple((float(ser(v)) if isinstance(v,pd.Timestamp) else (v if isinstance(v,str) else float(v))) for v in r) for r in d.itertuples(index=False)]
sh=S('Veri');sh.getCellRangeByPosition(0,0,len(d.columns)-1,len(d)).setDataArray(tuple(rows))
nf=doc.NumberFormats;loc=uno.createUnoStruct('com.sun.star.lang.Locale','tr','TR','');fk=nf.queryKey('DD.MM.YYYY',loc,False)
if fk<0: fk=nf.addNew('DD.MM.YYYY',loc)
sh.getCellRangeByPosition(0,1,1,len(d)).NumberFormat=fk
code=(root/'dist/Otopano.bas').read_text().replace('\r\n','\n').replace('Attribute VB_Name = "Otopano"\n','')
for n in ['AskCellUI','AskTextUI','AskYesUI','AskThree','ExcelFinds','ScenarioFolder']:
    code=re.sub(r'Private Function %s\('%n,'Private Function %s_P('%n,code)
code=code.replace('Private Sub Oops()','Private Sub Oops_P()').replace('Private Sub RunCommand(','Private Sub RunCommand_P(')
code=code.replace('MsgBox prompt, vbInformation, "Otopano"','Print #1, "SAY: " & Replace(prompt, vbCrLf, " / ")')
code=code.replace('For Each w In anySheet.Parent.Worksheets','For Each w In ActiveWorkbook.Worksheets').replace('Application.OnUndo','Rem').replace('Application.StatusBar','Rem X')
code=code.replace('Application.Union(','Union(').replace('Application.WorksheetFunction.CountA','WorksheetFunction.CountA')
code=re.sub(r'        Case "(?!tr"|de"|us")\w+": MapData = MapData_\w+\(\)\n','',code)
_ms=list(re.finditer(r'^(?:Public |Private )(?:Sub|Function) (\w+)',code,re.M))
_body={}
for _i,_m in enumerate(_ms):
    _body[_m[1].lower()]=(_m[1],code[_m.start():(_ms[_i+1].start() if _i+1<len(_ms) else len(code))])
_txt=(root/'test/ar/t.bas').read_text().split('Private Sub Go(')[0]+(root/'test/ar/kat2.bas').read_text()
_seen=set();_st=[_txt]
while _st:
    t0=re.sub(r'"[^"\n]*"','""',_st.pop())
    for w in set(re.findall(r'[A-Za-z_]\w*',t0)):
        k=w.lower()
        if k in _body and k not in _seen:
            _seen.add(k);_st.append(_body[k][1])
code=code[:_ms[0].start()]+''.join(_body[k][1] for k in _body if k in _seen)
sys.path.insert(0,str(root/'test'));from shake import lxtrim;code=lxtrim(code,_txt)
print('kod',len(code),len(_seen),'metin',sum(len(x) for x in re.findall(r'"[^"\n]*"',code)))
libs=doc.BasicLibraries
if not libs.hasByName('Standard'): libs.createLibrary('Standard')
t=(root/'test/ar/t.bas').read_text().split('Private Sub Go(')[0]+(root/'test/ar/kat2.bas').read_text()
libs.getByName('Standard').insertByName('Of','Option VBASupport 1\n'+code+t)
open(scr+'/mod.txt','w').write('Option VBASupport 1\n'+code+t)

out=os.path.join(scr,'kat2.txt')
if os.path.exists(out): os.remove(out)
sp=doc.getScriptProvider().getScript('vnd.sun.star.script:Standard.Of.RunKat2?language=Basic&location=document')
sp.invoke((out,),(),())
L=open(out,errors='replace').read().splitlines()
print('\n'.join(x[:330] for x in L if not x.startswith(('H|','SABLON|'))))
print('\n'.join(x[:120] for x in L if x.startswith('SABLON')))
doc.calculateAll()
H=S('Panom_Hesap')
B={}
for x in L:
    if x.startswith('H|'):
        _,k,b,n,c=x.split('|');B[k]=(int(b),int(n),int(c))
print({k:v[1:] for k,v in B.items()})
ok=bad=0
def eq(name,a,b,tol=1e-6):
    global ok,bad
    if a is None or b is None or abs(a-b)>tol*max(1,abs(b)): bad+=1;print('FARK',name,a,b)
    else: ok+=1
cell=lambda k,i,j:H.getCellByPosition(B[k][0]-1+j,3+i)
val=lambda k,i,j:(None if cell(k,i,j).getError() else cell(k,i,j).getValue())
txt=lambda k,i,j:cell(k,i,j).getString()
T=float(d.Tutar.sum());Hd=float(d.Hedef.sum())
g=d.groupby('Şehir').Tutar.sum()
for i in range(B['dot'][1]): eq('dot',val('dot',i,1),float(g[txt('dot',i,0)]))
gm=d.groupby('Kategori').Tutar.mean()
for i in range(B['bottleneck'][1]): eq('bot',val('bottleneck',i,1),float(gm[txt('bottleneck',i,0)]))
c=d.Durum.value_counts()
for i in range(B['spectrum'][1]): eq('spec',val('spectrum',i,1),float(c[txt('spectrum',i,0)]))
b0,n,cc=B['marimekko']
for i in range(n):
    for j in range(1,cc):
        a=txt('marimekko',i,0);k=H.getCellByPosition(b0-1+j,2).getString();eq('mari',val('marimekko',i,j),float(d[(d.Şehir==a)&(d.Kanal==k)].Tutar.sum()))
gc=d.groupby('Kategori');gs=d.groupby('Şehir');gk=d.groupby('Kanal')
for i in range(B['butterfly'][1]):
    a=txt('butterfly',i,0);eq('bf',val('butterfly',i,1),float(gc.Tutar.sum()[a]));eq('bf',val('butterfly',i,3),-float(gc.Hedef.sum()[a]))
for i in range(B['targetActual'][1]):
    a=txt('targetActual',i,0);eq('ta',val('targetActual',i,2),float(gs.Hedef.sum()[a]))
n=B['deltaWf'][1];eq('dw bas',val('deltaWf',0,1),Hd);eq('dw son',val('deltaWf',n-1,1),T);eq('dw birikim',val('deltaWf',n-2,5),T)
for i in range(1,n-1):
    eq('dw fark',val('deltaWf',i,1),float(gs.Tutar.sum()[txt('deltaWf',i,0)]-gs.Hedef.sum()[txt('deltaWf',i,0)]))
    eq('dw taban',val('deltaWf',i,2),min(val('deltaWf',i-1,5),val('deltaWf',i,5)))
eq('ring',val('ring',2,1),T/Hd);eq('ring2',val('ring',3,1)+val('ring',4,1),1.0)
m=d.set_index('Tarih').Tutar.resample('MS').sum()
n=B['stepDelta'][1]
for i in range(1,n): eq('step',val('stepDelta',i,2),float(m.iloc[i-1]))
import numpy as np
y=m.values.astype(float);x=np.arange(1,len(y)+1);sl,ic=np.polyfit(x,y,1);res=y-(ic+sl*x);se=np.sqrt((res**2).sum()/(len(y)-2))
for i in range(6):
    xi=len(y)+1+i;p=ic+sl*xi;w=1.96*se*np.sqrt(1+1/len(y)+(xi-x.mean())**2/((x-x.mean())**2).sum())
    eq('fc',val('forecast',len(y)+i,2),float(p));eq('fcA',val('forecast',len(y)+i,3),float(p-w));eq('fcU',val('forecast',len(y)+i,4),float(p+w))
eq('ctl',val('control',0,3),float(y.mean()+3*y.std(ddof=1)));eq('ctl',val('control',0,4),float(y.mean()-3*y.std(ddof=1)))
for i in range(11,len(y)): eq('roll',val('roll12',i,2),float(y[i-11:i+1].sum()))
b0,n,cc=B['bump'];cols=[H.getCellByPosition(b0-1+j,2).getString() for j in range(1,cc)]
mm=d.set_index('Tarih').groupby('Kanal').Tutar.resample('MS').sum().unstack(0)
for i in range(n):
    r=mm.iloc[-n+i].rank(ascending=False,method='min')
    for j,k in enumerate(cols,1): eq('bump',val('bump',i,j),float(r[k]))
gg=d.groupby('Görev').agg(s=('Tarih','min'),e=('Bitiş','max'))
ser=lambda t:(t.date()-dt.date(1899,12,30)).days
for i in range(B['gantt'][1]):
    a=txt('gantt',i,0);eq('gantt',val('gantt',i,1),ser(gg.s[a]));eq('gantt',val('gantt',i,3),ser(gg.e[a]));eq('gantt',val('gantt',i,2),ser(gg.e[a])-ser(gg.s[a]))
for i in range(B['milestone'][1]): eq('ms',val('milestone',i,1),ser(gg.s[txt('milestone',i,0)]))
v=d.Tutar.values.astype(float);h=1.06*v.std(ddof=1)*len(v)**-.2
for i in [0,20,59]:
    xx=val('density',i,0);eq('kde',val('density',i,1),float(np.exp(-.5*((xx-v)/h)**2).sum()/(len(v)*h*np.sqrt(2*np.pi))),1e-3)
n=B['ecdf'][1];eq('ecdf',val('ecdf',n-1,1),1.0);eq('ecdf',val('ecdf',n-1,0),float(v.max()))
ag=d.assign(b=(d['Yaş']//10*10));
for i in range(B['genAge'][1]):
    b=int(txt('genAge',i,0).split('-')[0]);eq('ga',val('genAge',i,3),float(((ag.b==b)&(ag.Cinsiyet=='Kadın')).sum()));eq('ga',val('genAge',i,2),float(((ag.b==b)&(ag.Cinsiyet=='Erkek')).sum()))
print('ek yardimci ok',ok,'fark',bad)
names=list(doc.Sheets.ElementNames);print(names)
Kr=S('Korelasyon');nm=[Kr.getCellByPosition(1+j,2).getString() for j in range(4)];print('kor',nm,Kr.getCellByPosition(2,3).getValue(),d[nm[0]].corr(d[nm[1]]))
Mv=S('Mevsimsellik');print('mev',Mv.getCellByPosition(1,3).getValue(),float(d[(d.Tarih.dt.year==2023)&(d.Tarih.dt.month==1)].Tutar.sum()))
P=S('Panom')
for c in range(3,70,4):
    a,b,x=[P.getCellByPosition(c,r) for r in (1,2,3)]
    if a.getString(): print('KPI',a.getString(),'|',b.getString()[:24],'|',x.getString()[:24],'|',b.getError() or x.getError())
def errs(n):
    s=S(n);cur=s.createCursor();cur.gotoEndOfUsedArea(False);R=cur.RangeAddress.EndRow;C=cur.RangeAddress.EndColumn;e=f=0
    for r in range(R+1):
        for c in range(C+1):
            x=s.getCellByPosition(c,r)
            if x.getFormula().startswith('='):
                f+=1
                if x.getError(): e+=1
    return (n,f,e)
print([errs(n) for n in names if n.startswith(('Rapor','Seyir'))])
out=os.path.join(scr,'kat3.txt')
if os.path.exists(out): os.remove(out)
n0=int(sh.createCursor().RangeAddress.EndColumn)
cu=sh.createCursor();cu.gotoEndOfUsedArea(False);c0=cu.RangeAddress.EndColumn
doc.getScriptProvider().getScript('vnd.sun.star.script:Standard.Of.RunKat3?language=Basic&location=document').invoke((out,),(),())
print('\n'.join(x[:200] for x in open(out,errors='replace').read().splitlines() if not x.startswith(('PROMPT','RUN'))))
doc.calculateAll()
cu=sh.createCursor();cu.gotoEndOfUsedArea(False);c1=cu.RangeAddress.EndColumn
hdr=[sh.getCellByPosition(c,0).getString() for c in range(c0+1,c1+1)];print(hdr)
col=lambda nm:c0+1+hdr.index(nm)
g2=lambda nm,r:sh.getCellByPosition(col(nm),r)
ok=bad=0
T2=d.Tutar.astype(float)
for r,(i) in [(k+1,k) for k in [0,1,2,5,100,899]]:
    t=T2.iloc[i];kn=d.Kanal.iloc[i]
    eq('z',g2('Tutar z puanı',r).getValue(),(t-T2.mean())/T2.std(ddof=1))
    eq('olc',g2('Tutar ölçekli',r).getValue(),(t-T2.min())/(T2.max()-T2.min()))
    eq('emax',g2('Tutar en büyüğe oran',r).getValue(),t/T2.max())
    eq('gpay',g2('Tutar Kanal içi pay',r).getValue(),t/T2[d.Kanal==kn].sum())
    eq('gsira',g2('Tutar Kanal içi sıra',r).getValue(),float((T2[d.Kanal==kn]>t).sum()+1))
    eq('gbir',g2('Tutar Kanal içi birikimli',r).getValue(),float(T2.iloc[:i+1][d.Kanal.iloc[:i+1]==kn].sum()))
    eq('oran',g2('Tutar / Hedef',r).getValue(),t/float(d.Hedef.iloc[i]))
    eq('gsay',g2('Kanal kayıt sayısı',r).getValue(),float((d.Kanal==kn).sum()))
    if i>=2: eq('har',g2('Tutar 3 satır ortalaması',r).getValue(),T2.iloc[i-2:i+1].mean())
    else:
        if g2('Tutar 3 satır ortalaması',r).getString()!='': bad+=1;print('har bos degil')
    if i>=1: eq('fark',g2('Tutar fark',r).getValue(),t-T2.iloc[i-1])
print('yeni formul ok',ok,'fark',bad)
print({h:g2(h,1).getString()[:20] for h in hdr if not h.startswith('Tutar')})
print(list(doc.Sheets.ElementNames)[-8:])
try: desk.terminate()
except Exception: pass
proc.terminate()
