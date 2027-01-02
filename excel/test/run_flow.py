import sys as __s,pathlib as __p;__s.path.insert(0,str(__p.Path(__file__).resolve().parents[0]))
from shake import shake as __shake
def __shk(t): return 'Option VBASupport 1\n'+__shake(t.replace('Option VBASupport 1\n','',1),__TESTS(t))
def __TESTS(t):
    i=t.rfind('Private mQA()')
    j=t.rfind('Private Sub Oops')
    return t[(i if i>0 else max(0,len(t)-20000)):]
import uno,subprocess,time,os,pathlib,sys,re
from com.sun.star.beans import PropertyValue
root=pathlib.Path(__file__).resolve().parent.parent
scr=os.environ.get('SCR') or __import__('tempfile').mkdtemp()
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
code=(root/'dist/Otopano_t.bas').read_text().replace('\r\n','\n').replace('Attribute VB_Name = "Otopano"\n','')
src=(root/'test/flow.bas').read_text()
lines=code.split('\n');res=[];inp=False
TR={'MergeAll','MergeGroup','PrepareReport','CombineSources','ReadFilters','AddReport','FinishColumnsSheet','RemoveOutputs','DeleteSheetIfAny','CleanSlicers','OpenSource','CloseSource','ReadUsed'}
for i,l in enumerate(lines):
    m=re.match(r'(?:Public |Private )(?:Sub|Function) (\w+)',l)
    if m: inp=m[1] in TR
    x=l.strip()
    prev=lines[i-1].strip() if i else ''
    if inp and x and not m and not re.match(r"(Case|Else|ElseIf|End |Next|Loop|'|Dim )",x) and not prev.endswith('_') and not x.endswith(':'):
        res.append(f'mTrace = {i}')
    res.append(l)
code='\n'.join(res).replace('Private mBusy As Boolean','Private mBusy As Boolean\nPublic mTrace As Long\nPublic Debug As Object')   # LibreOffice'te Debug nesnesi yok
code=code.replace('For i = wb.SlicerCaches.Count To 1 Step -1','For i = 0 To 1 Step -1')
code=code.replace('Set lo = wsD.ListObjects.Add(1, rng, , 1)','').replace('lo.Name = "tbl" & sg','')
open(os.path.join(scr,'traced.bas'),'w').write(code)
# Non-ascii literals in test: LO okuyabilir
code='Option VBASupport 1\n'+__shake(code,src)+'\n'+src
libs=doc.BasicLibraries
if not libs.hasByName('Standard'): libs.createLibrary('Standard')
lib=libs.getByName('Standard');lib.insertByName('Otopano',code)
sp=doc.getScriptProvider()
out=os.path.join(scr,'flow.txt')
fx=root/'test/fx'
try:
    sp.getScript('vnd.sun.star.script:Standard.Otopano.RunFlow?language=Basic&location=document').invoke((str(fx/'ocak.xlsx'),str(fx/'subat.xlsx'),str(fx/'personel.xlsx'),out),(),())
except Exception as e: print('EXC',str(e)[:800])
print(open(out,encoding='utf-8',errors='replace').read() if os.path.exists(out) else 'no out')
try: doc.close(True)
except Exception: pass
try: desk.terminate()
except Exception: pass
proc.terminate()
