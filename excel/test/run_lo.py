import sys as __s,pathlib as __p;__s.path.insert(0,str(__p.Path(__file__).resolve().parents[0]))
from shake import shake as __shake
def __shk(t): return 'Option VBASupport 1\n'+__shake(t.replace('Option VBASupport 1\n','',1),__TESTS(t))
def __TESTS(t):
    i=t.rfind('Private mQA()')
    j=t.rfind('Private Sub Oops')
    return t[(i if i>0 else max(0,len(t)-20000)):]
import uno,subprocess,time,sys,os,csv,pathlib
from com.sun.star.beans import PropertyValue
root=pathlib.Path(__file__).resolve().parent.parent
scr=os.environ.get('SCR','/tmp')
proc=subprocess.Popen(['soffice','--headless','--norestore','--nologo','--accept=socket,host=localhost,port=2002;urp;'],stdout=subprocess.DEVNULL,stderr=subprocess.DEVNULL)
ctx=None
for i in range(60):
    try:
        local=uno.getComponentContext()
        res=local.ServiceManager.createInstanceWithContext('com.sun.star.bridge.UnoUrlResolver',local)
        ctx=res.resolve('uno:socket,host=localhost,port=2002;urp;StarOffice.ComponentContext');break
    except Exception: time.sleep(1)
desk=ctx.ServiceManager.createInstanceWithContext('com.sun.star.frame.Desktop',ctx)
hid=PropertyValue();hid.Name='Hidden';hid.Value=True
doc=desk.loadComponentFromURL('private:factory/scalc','_blank',0,(hid,))
rows=list(csv.reader(open(pathlib.Path(__file__).resolve().parents[2]/'html/test/fixtures/tr_dagnik.csv',encoding='utf-8'),delimiter=';'))
h,body=rows[0],rows[1:]
half=len(body)//2
s1=doc.Sheets.getByIndex(0)
doc.Sheets.insertNewByName('b',1)
s2=doc.Sheets.getByIndex(1)
def put(sh,data):
    w=max(len(r) for r in data)
    data=[tuple((r+['']*w)[:w]) for r in data]
    rng=sh.getCellRangeByPosition(0,0,w-1,len(data)-1)
    rng.setDataArray(tuple(data))
    # sayiya donusmesin diye setDataArray metni metin olarak yazar
put(s1,[h]+body[:half])
order=[5,4,3,2,1,0]
put(s2,[['Satis Raporu']+['']*5,['']*6]+[[r[i] for i in order] if len(r)>5 else r for r in [h]+body[half:]])
code=(root/'dist/Otopano_t.bas').read_text().replace('\r\n','\n')
code=code.replace('Attribute VB_Name = "Otopano"\n','')
code='Option VBASupport 1\n'+code+'\n'+(root/'test/tests.bas').read_text()
libs=doc.BasicLibraries
if not libs.hasByName('Standard'): libs.createLibrary('Standard')
lib=libs.getByName('Standard')
lib.insertByName('Otopano',__shk(code))
sp=doc.getScriptProvider()
out=os.path.join(scr,'lo_out.txt')
try:
    s=sp.getScript('vnd.sun.star.script:Standard.Otopano.RunTests?language=Basic&location=document')
    s.invoke((out,),(),())
    print(open(out,encoding='utf-8',errors='replace').read())
except Exception as e:
    print('ERR',str(e)[:1500])
doc.close(True)
try: desk.terminate()
except Exception: pass
proc.wait(timeout=20)
