import sys as __s,pathlib as __p;__s.path.insert(0,str(__p.Path(__file__).resolve().parents[1]))
from shake import shake as __shake
def __shk(t): return 'Option VBASupport 1\n'+__shake(t.replace('Option VBASupport 1\n','',1),__TESTS(t))
def __TESTS(t):
    i=t.rfind('Private mQA()')
    j=t.rfind('Private Sub Oops')
    return t[(i if i>0 else max(0,len(t)-20000)):]
import uno,subprocess,time,os,pathlib,re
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
s1=doc.Sheets.getByIndex(0);s1.Name='Satis';doc.Sheets.insertNewByName('Liste',1);s2=doc.Sheets.getByIndex(1)
keys=['İstanbul','İstanbul ','İstanbul ',' İstanbul','Istanbul','ISTANBUL','Izmir','Ankra','Ankra','Çorum','Muş','A.Ş. Ltd','SP-1001','Yozgat','Van',123,'456']
vals=[(k,float(i)) for i,k in enumerate(keys)]
rows=[('Sehir','Tutar')]+[(k if isinstance(k,str) else float(k),float(i+1)) for i,k in enumerate(keys)]
s1.getCellRangeByPosition(0,0,1,len(rows)-1).setDataArray(tuple(rows))
lst=[('Sehir','Kod'),('İstanbul','K1'),('İzmir','K2'),('Ankara','K3'),('Bursa','K4'),('Corum','K5'),('Muş ','K6'),('AŞ Ltd','K7'),('SP-1002','K8'),('456.0','x')]
s2.getCellRangeByPosition(0,0,1,len(lst)-1).setDataArray(tuple(lst))
# Metin: '123' listede metin, 456 listede sayi
s2.getCellByPosition(0,10).setString('123');s2.getCellByPosition(1,10).setString('K9')
s2.getCellByPosition(0,9).setValue(456);s2.getCellByPosition(1,9).setString('K10')
code=(root/'dist/Otopano_t.bas').read_text().replace('\r\n','\n').replace('Attribute VB_Name = "Otopano"\n','')
for n in ['AskCellUI','AskTextUI','AskYesUI','AskThree','ReadCellRef','ExcelFinds']:
    code=re.sub(r'Private Function %s\('%n,'Private Function %s_P('%n,code)
code=code.replace('Private Sub Oops()','Private Sub Oops_P()').replace('MsgBox prompt, vbInformation, "Otopano"','Print #1, "SAY: " & Replace(prompt, vbCrLf, " / ")')
code=code.replace('rng.Worksheet.Parent.Name','"x"').replace('home.Parent.Name','"x"').replace('cRet.Worksheet.Parent.Name','"x"').replace('cKey.Worksheet.Parent.Name','"x"')
code=code.replace('Set wb = keyRng.Worksheet.Parent','Set wb = ActiveWorkbook')
code=code.replace('Application.OnUndo','Rem').replace('Application.StatusBar =','Rem').replace('ThisWorkbook.Name','"x"')
code=code.replace('Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))','Set ws = wb.Worksheets.Add')
libs=doc.BasicLibraries
if not libs.hasByName('Standard'): libs.createLibrary('Standard')
libs.getByName('Standard').insertByName('Of',__shk('Option VBASupport 1\n'+code+(root/'test/of/mis.bas').read_text()))
out=os.path.join(scr,'mis.txt')
if os.path.exists(out): os.remove(out)
try: doc.getScriptProvider().getScript('vnd.sun.star.script:Standard.Of.RunMis?language=Basic&location=document').invoke((out,),(),())
except Exception as e: print('EXC',str(e)[:600])
print(open(out,errors='replace').read() if os.path.exists(out) else 'NO OUT')
try: doc.close(True)
except Exception: pass
try: desk.terminate()
except Exception: pass
proc.terminate()
