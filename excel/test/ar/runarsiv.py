"""Küp arşivi: eklentinin demo senaryosunu LibreOffice'te bellek deposuyla çalıştırır; izi SCR/arsiv_vba.txt'ye yazar."""
import uno,subprocess,time,os,pathlib,re,sys
from com.sun.star.beans import PropertyValue
root=pathlib.Path(__file__).resolve().parents[2];scr=os.environ.get('SCR','/tmp')
sys.path.insert(0,str(root/'test'))
from shake import shake,koy
proc=subprocess.Popen(['soffice','-env:UserInstallation=file://'+scr+'/loprofA','--headless','--norestore','--nologo','--accept=socket,host=localhost,port=2009;urp;'],stdout=subprocess.DEVNULL,stderr=subprocess.DEVNULL)
for i in range(60):
    try:
        local=uno.getComponentContext();res=local.ServiceManager.createInstanceWithContext('com.sun.star.bridge.UnoUrlResolver',local)
        ctx=res.resolve('uno:socket,host=localhost,port=2009;urp;StarOffice.ComponentContext');break
    except Exception: time.sleep(1)
desk=ctx.ServiceManager.createInstanceWithContext('com.sun.star.frame.Desktop',ctx)
code=(root/'dist/Otopano.bas').read_text().replace('\r\n','\n').replace('Attribute VB_Name = "Otopano"\n','')
for n in ['AskCellUI','AskTextUI','AskYesUI','AskThree','ExcelFinds','ScenarioFolder']:
    code=re.sub(r'Private Function %s\('%n,'Private Function %s_P('%n,code)
code=code.replace('Private Sub Oops()','Private Sub Oops_P()').replace('Private Sub RunCommand(','Private Sub RunCommand_P(')
code=code.replace('MsgBox prompt, vbInformation, "Otopano"','Print #1, "SAY: " & Replace(prompt, vbCrLf, " / ")')
code=code.replace('Application.OnUndo','Rem').replace('Application.StatusBar','Rem X').replace('Application.ScreenUpdating','Rem X').replace('Application.Cursor','Rem X')
t=(root/'test/ar/t.bas').read_text().split('Private Sub Go(')[0]+pathlib.Path(os.environ.get('ARSBAS',str(root/'test/ar/arsiv.bas'))).read_text()
if os.environ.get('OTOPANO_LANG')=='en': t=t.replace('    arMemOk = True\n','    arMemOk = True\n    OtoSetLang "en"\n',1)
mod='Option VBASupport 1\n'+shake(code,t)+t
open(scr+'/arsmod.txt','w').write(mod)
hid=PropertyValue();hid.Name='Hidden';hid.Value=True
doc=desk.loadComponentFromURL('private:factory/scalc','_blank',0,(hid,))
doc.Sheets.getByIndex(0).Name='Veri'
libs=doc.BasicLibraries
if not libs.hasByName('Standard'): libs.createLibrary('Standard')
ana=koy(libs.getByName('Standard'),mod,'RunOz')
out=os.path.join(scr,'arsiv_vba.txt')
if os.path.exists(out): os.remove(out)
try: doc.getScriptProvider().getScript('vnd.sun.star.script:Standard.'+ana+'.RunOz?language=Basic&location=document').invoke((out,),(),())
except Exception as e: print('EXC',str(e)[:600])
print(open(out,errors='replace').read() if os.path.exists(out) else 'CIKTI YOK')
doc.close(True);proc.terminate()
