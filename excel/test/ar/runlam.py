import uno,subprocess,time,os,pathlib,re,json,pandas as pd,datetime as dt,zipfile,sys,openpyxl
import xml.dom.minidom as M
from com.sun.star.beans import PropertyValue
root=pathlib.Path(__file__).resolve().parents[2];scr=os.environ.get('SCR') or __import__('tempfile').mkdtemp();W=pathlib.Path(scr)/'lam';W.mkdir(exist_ok=True)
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
_txt=(root/'test/ar/t.bas').read_text().split('Private Sub Go(')[0]+(root/'test/ar/lam.bas').read_text()
_seen=set();_st=[_txt]
while _st:
    t0=re.sub(r'"[^"\n]*"','""',_st.pop())
    for w in set(re.findall(r'[A-Za-z_]\w*',t0)):
        k=w.lower()
        if k in _body and k not in _seen:
            _seen.add(k);_st.append(_body[k][1])
code=code[:_ms[0].start()]+''.join(_body[k][1] for k in _body if k in _seen)
sys.path.insert(0,str(root/'test'));from shake import lxtrim,koy;code=lxtrim(code,_txt)
print('kod',len(code),len(_seen),'metin',sum(len(x) for x in re.findall(r'"[^"\n]*"',code)))
libs=doc.BasicLibraries
if not libs.hasByName('Standard'): libs.createLibrary('Standard')
t=(root/'test/ar/t.bas').read_text().split('Private Sub Go(')[0]+(root/'test/ar/lam.bas').read_text()
import os as _o
_drop=_o.environ.get('DROP','').split(',')
for _n in [x for x in _drop if x]:
    code=re.sub(r'(?ms)^(?:Public |Private )(?:Sub|Function) %s\b.*?^End (?:Sub|Function)\n'%_n,'',code)
for _pat in [x for x in _o.environ.get('REMS','').split('@@') if x]:
    code=re.sub(r'(?m)^(\s*)(.*%s.*)$'%_pat,r'\1Rem \2',code)
for _pat in [x for x in _o.environ.get('DBGI','').split('@@') if x]:
    a,b=_pat.split('=>');code=code.replace(a,a+'\n'+b,1)
if _o.environ.get('MINI'): t=t.split('Public Sub RunLam(')[0]+'Public Sub RunLam(ByVal outPath As String)\n Open outPath For Output As #1\n Print #1, "MINI"\n Close #1\nEnd Sub\n'
ana=koy(libs.getByName('Standard'),'Option VBASupport 1\n'+code+t,'RunLam')
open(scr+'/mod.txt','w').write('Option VBASupport 1\n'+code+t)


out=os.path.join(scr,'lam.txt')
if os.path.exists(out): os.remove(out)
sp=doc.getScriptProvider().getScript('vnd.sun.star.script:Standard.'+ana+'.RunLam?language=Basic&location=document')
sp.invoke((out,),(),())
L=open(out,errors='replace').read().splitlines()
print('\n'.join(L))
sys.path.insert(0,str(root/'lam'))
from lamdefs import DEFS
D=S('LamDefs');bad=0
for i,dd in enumerate(DEFS):
    got=[D.getCellByPosition(j,i).getString() for j in range(5)]
    need='rgx' if 'REGEX' in dd[2] else 'lam'
    if got!=[dd[0],dd[2],dd[4],dd[5],need]: bad+=1;print('DEF FARK',dd[0],got[1][:80])
print('tanım karşılaştırma fark',bad)
for j in range(5): print('INLINE',D.getCellByPosition(6,j).getString())
doc.close(True);proc.terminate()
if bad or 'BITTI' not in L: sys.exit('HATA: formül paketi tanımları')
