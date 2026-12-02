import uno,subprocess,time,os,pathlib
from com.sun.star.beans import PropertyValue
root=pathlib.Path(__file__).resolve().parent
proc=subprocess.Popen(['soffice','--headless','--norestore','--nologo','--accept=socket,host=localhost,port=2002;urp;'],stdout=subprocess.DEVNULL,stderr=subprocess.DEVNULL)
for i in range(60):
    try:
        local=uno.getComponentContext()
        res=local.ServiceManager.createInstanceWithContext('com.sun.star.bridge.UnoUrlResolver',local)
        ctx=res.resolve('uno:socket,host=localhost,port=2002;urp;StarOffice.ComponentContext');break
    except Exception: time.sleep(1)
desk=ctx.ServiceManager.createInstanceWithContext('com.sun.star.frame.Desktop',ctx)
hid=PropertyValue();hid.Name='Hidden';hid.Value=True
doc=desk.loadComponentFromURL('private:factory/scalc','_blank',0,(hid,))
code=(root/'dist/_ribbon.bas').read_text().replace('\r\n','\n').replace('Attribute VB_Name = "Otopano"\n','')
libs=doc.BasicLibraries
if not libs.hasByName('Standard'): libs.createLibrary('Standard')
lib=libs.getByName('Standard')
lib.insertByName('Otopano','Option VBASupport 1\n'+code)
try: libs.VBACompatibilityMode=True
except Exception as e: print('compat',e)
f=PropertyValue();f.Name='FilterName';f.Value='Calc MS Excel 2007 VBA XML'
out=str(root/'dist/_base.xlsm')
doc.storeToURL('file://'+out,(f,))
doc.close(True)
try: desk.terminate()
except Exception: pass
proc.wait(timeout=20)
