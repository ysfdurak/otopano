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
E=json.load(open(P/'exp.json'))
K=dict(C='py',E='pyi',F='a',G='g',H='gp',I='nom',J='rev',K='ratio',M='pyRatio',N='bc',P='bRatio',Q='diff',R='sap',S='sapP')
sp=doc.getScriptProvider().getScript('vnd.sun.star.script:Standard.Of.RunAnaliz?language=Basic&location=document')
ini='Maliyet!D2~E~Maliyet!A2~E~Maliyet!C2~Opex~2025~H~'
tail='~E~Ciro!C2~H~Ciro!A2~Ciro!B2~H~E~Butce!C2~E~Butce!A2~H~E~Butce!D2~E~Butce!A2~H'
for kind,q in [('index','1~TUFE!B2~E~TUFE!A2~H'),('yoy','2~TUFE!D2~E~TUFE!A2~H~1'),('mom','3~TUFE!C2~E~TUFE!A2~H~2')]:
    out=os.path.join(scr,'aran.txt')
    if os.path.exists(out): os.remove(out)
    sp.invoke((out,ini+q+tail,''),(),())
    txt=open(out,errors='replace').read();print([l for l in txt.splitlines() if not l.startswith(('RUN',"PROMPT"))])
    name=txt.strip().split('END ')[-1].split('\n')[0];doc.calculateAll()
    sh=S(name);ok=bad=0
    def chk(r,o):
        global ok,bad
        for L,k in K.items():
            c=sh.getCellRangeByName(f'{L}{r}');e=o.get(k)
            if c.getError(): bad+=1;print('HATA',L,r,c.getFormula()[:80]);continue
            g=(c.getString()=='' or c.getValue()==0) if e is None else abs(c.getValue()-e)<1e-6*max(1,abs(e))
            if g: ok+=1
            else:
                bad+=1
                if bad<8: print('FARK',kind,L,r,k,e,repr(c.getString()),c.getFormula()[:60])
    for i,o in enumerate(E[kind]['month']):
        o2=dict(o);a,py,rev,rp,bc,br,pyi=[o.get(x) for x in ('a','py','rev','revPy','bc','br','pyi')]
        o2.update(g=pyi-a if pyi is not None and a is not None else None,gp=(pyi-a)/pyi if pyi and a is not None else None,nom=a/py-1 if a is not None and py else None,ratio=a/rev if a is not None and rev else None,pyRatio=py/rp if py is not None and rp else None,bRatio=bc/br if bc is not None and br else None,sap=a-bc if a is not None and bc is not None else None,sapP=(a-bc)/bc if a is not None and bc else None)
        o2['diff']=(o2['ratio']-o2['bRatio'])*100 if o2['ratio'] is not None and o2['bRatio'] is not None else None
        chk(6+i,o2)
    for q2 in (1,2,3,4):
        if E[kind]['quarter'][str(q2)]: chk(21+q2,E[kind]['quarter'][str(q2)])
    chk(29,E[kind]['year'])
    print(kind,'ok',ok,'fark',bad,name,sh.getCellRangeByName('A29').getString(),sh.getCellRangeByName('H29').getString(),sh.getCellRangeByName('T24').getValue())
try: desk.terminate()
except Exception: pass
proc.terminate()
