import sys as __s,pathlib as __p;__s.path.insert(0,str(__p.Path(__file__).resolve().parents[1]))
from shake import shake as __shake
def __shk(t): return 'Option VBASupport 1\n'+__shake(t.replace('Option VBASupport 1\n','',1),__TESTS(t))
def __TESTS(t):
    i=t.rfind('Private mQA()')
    j=t.rfind('Private Sub Oops')
    return t[(i if i>0 else max(0,len(t)-20000)):]
import uno,subprocess,time,os,pathlib,re,random,datetime as dt,json
from com.sun.star.beans import PropertyValue
root=pathlib.Path(__file__).resolve().parents[2];scr=os.environ.get('SCR') or __import__('tempfile').mkdtemp()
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
random.seed(5)
s1=doc.Sheets.getByIndex(0);s1.Name='Satis';doc.Sheets.insertNewByName('Urun',1);s2=doc.Sheets.getByIndex(1)
heads=['Tarih','Bolge','Kod','Adet','Tutar','Not','Bitis']
rows=[]
base=dt.date(2024,1,1)
ser=lambda d:(d-dt.date(1899,12,30)).days
for i in range(30):
    d=base+dt.timedelta(days=i*7)
    rows.append((ser(d),random.choice(['Ege','Marmara']),random.choice(['K1','K2','K3','K9']),random.randint(1,9),round(random.uniform(100,3000),2),'  a  b ',ser(d+dt.timedelta(days=45))))
s1.getCellRangeByPosition(0,0,6,0).setDataArray((tuple(heads),))
s1.getCellRangeByPosition(0,1,6,30).setDataArray(tuple(rows))
s2.getCellRangeByPosition(0,0,2,3).setDataArray((('Kod','Ad','Kategori'),('K1','Kalem','Ofis'),('K2','Defter','Ofis'),('K3','Lamba','Ev')))
json.dump(rows,open(os.path.join(scr,'of_rows.json'),'w'))
code=(root/'dist/Otopano_t.bas').read_text().replace('\r\n','\n').replace('Attribute VB_Name = "Otopano"\n','')
for n in ['AskCellUI','AskTextUI','AskYesUI']:
    code=re.sub(r'Private Function %s\('%n,'Private Function %s_P('%n,code)
code=code.replace('Private Sub Oops()','Private Sub Oops_P()').replace('MsgBox prompt, vbInformation, "Otopano"','Print #1, "SAY: " & Replace(prompt, vbCrLf, " / ")')
code=code.replace('rng.Worksheet.Parent.Name','"x"').replace('home.Parent.Name','"x"').replace('cRet.Worksheet.Parent.Name','"x"').replace('cKey.Worksheet.Parent.Name','"x"')
code=code.replace('Application.OnUndo','Rem').replace('Application.StatusBar =','Rem')
lib=None
libs=doc.BasicLibraries
if not libs.hasByName('Standard'): libs.createLibrary('Standard')
lib=libs.getByName('Standard')
lib.insertByName('Of',__shk('Option VBASupport 1\n'+code+(root/'test/of/flow.bas').read_text()))
out=os.path.join(scr,'of.txt')
if os.path.exists(out): os.remove(out)
try: doc.getScriptProvider().getScript('vnd.sun.star.script:Standard.Of.RunOf?language=Basic&location=document').invoke((out,),(),())
except Exception as e: print('EXC',str(e)[:600])
print(open(out,errors='replace').read() if os.path.exists(out) else 'NO OUT')
doc.calculateAll()
cur=s1.createCursor();cur.gotoEndOfUsedArea(False);nc=cur.RangeAddress.EndColumn+1;nr=cur.RangeAddress.EndRow+1
grid=s1.getCellRangeByPosition(0,0,nc-1,nr-1).getDataArray()
json.dump(grid,open(os.path.join(scr,'of_grid.json'),'w'))
print('grid',nc,nr)
try: doc.close(True)
except Exception: pass
try: desk.terminate()
except Exception: pass
proc.terminate()
