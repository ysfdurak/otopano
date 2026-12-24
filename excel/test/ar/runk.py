import sys as __s,pathlib as __p;__s.path.insert(0,str(__p.Path(__file__).resolve().parents[1]))
from shake import shake as __shake
def __shk(t): return 'Option VBASupport 1\n'+__shake(t.replace('Option VBASupport 1\n','',1),__TESTS(t))
def __TESTS(t):
    i=t.rfind('Private mQA()')
    j=t.rfind('Private Sub Oops')
    return t[(i if i>0 else max(0,len(t)-20000)):]
import uno,subprocess,time,os,pathlib,re,json,pandas as pd,datetime as dt
from com.sun.star.beans import PropertyValue
root=pathlib.Path(__file__).resolve().parents[2];scr=os.environ.get('SCR') or __import__('tempfile').mkdtemp();P=root.parent/'html/test/perf'
proc=subprocess.Popen(['soffice','--headless','--norestore','--nologo','--accept=socket,host=localhost,port=2002;urp;'],stdout=subprocess.DEVNULL,stderr=subprocess.DEVNULL)
for i in range(60):
    try:
        local=uno.getComponentContext()
        res=local.ServiceManager.createInstanceWithContext('com.sun.star.bridge.UnoUrlResolver',local)
        ctx=res.resolve('uno:socket,host=localhost,port=2002;urp;StarOffice.ComponentContext');break
    except Exception: time.sleep(1)
desk=ctx.ServiceManager.createInstanceWithContext('com.sun.star.frame.Desktop',ctx)
hid=PropertyValue();hid.Name='Hidden';hid.Value=False
doc=desk.loadComponentFromURL('private:factory/scalc','_blank',0,(hid,))
ser=lambda d:(pd.Timestamp(d).date()-dt.date(1899,12,30)).days
doc.Sheets.getByIndex(0).Name='Maliyet'
for i,n in enumerate(['TUFE','Ciro','Butce'],1): doc.Sheets.insertNewByName(n,i)
S=doc.Sheets.getByName
nf=doc.NumberFormats;loc=uno.createUnoStruct('com.sun.star.lang.Locale','tr','TR','');fk=nf.queryKey('DD.MM.YYYY',loc,False)
if fk<0: fk=nf.addNew('DD.MM.YYYY',loc)
def load(sh,f):
    d=pd.read_excel(P/f);rows=[tuple(d.columns)]
    for _,r in d.iterrows():
        rows.append(tuple((float(ser(v)) if isinstance(v,pd.Timestamp) else ('' if pd.isna(v) else (float(v) if not isinstance(v,str) else v))) for v in r))
    S(sh).getCellRangeByPosition(0,0,len(d.columns)-1,len(d)).setDataArray(tuple(rows))
    if 'Tarih' in d.columns:
        k=list(d.columns).index('Tarih');S(sh).getCellRangeByPosition(k,1,k,len(d)).NumberFormat=fk
for sh,f in [('Maliyet','maliyet.xlsx'),('TUFE','enflasyon.xlsx'),('Ciro','ciro.xlsx'),('Butce','butce.xlsx')]: load(sh,f)
code=(root/'dist/Otopano_t.bas').read_text().replace('\r\n','\n').replace('Attribute VB_Name = "Otopano"\n','')
for n in ['AskCellUI','AskTextUI','AskYesUI','AskThree','ExcelFinds','ScenarioFolder']:
    code=re.sub(r'Private Function %s\('%n,'Private Function %s_P('%n,code)
code=code.replace('Private Sub Oops()','Private Sub Oops_P()').replace('Private Sub RunCommand(','Private Sub RunCommand_P(')
code=code.replace('MsgBox prompt, vbInformation, "Otopano"','Print #1, "SAY: " & Replace(prompt, vbCrLf, " / ")')
code=code.replace('For Each w In anySheet.Parent.Worksheets','For Each w In ActiveWorkbook.Worksheets').replace('Application.OnUndo','Rem').replace('Application.StatusBar =','Rem').replace('ThisWorkbook.Name','"x"')
libs=doc.BasicLibraries
if not libs.hasByName('Standard'): libs.createLibrary('Standard')
t=(root/'test/ar/t.bas').read_text()
libs.getByName('Standard').insertByName('Of',__shk('Option VBASupport 1\n'+code+t))
out=os.path.join(scr,'ark.txt')
doc.getScriptProvider().getScript('vnd.sun.star.script:Standard.Of.RunKup?language=Basic&location=document').invoke((out,),(),())
print(open(out,errors='replace').read())
try: desk.terminate()
except Exception: pass
proc.terminate()
