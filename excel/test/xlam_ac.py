"""Üretilen dist/Otopano.xlam'ı LibreOffice'te açar: kod modülü içeri geliyor mu, metni .bas ile aynı mı.
Bu, dosyayı kendi yazdığımız okuyucudan bağımsız üçüncü bir okuyucudur (gerçek Excel'in yerini tutmaz).
Kullanım: SCR=... /usr/bin/python3 excel/test/xlam_ac.py"""
import uno,subprocess,time,os,pathlib,sys,shutil
from com.sun.star.beans import PropertyValue
R=pathlib.Path(__file__).resolve().parents[2];scr=os.environ.get('SCR','/tmp')
# LibreOffice .xlam uzantısını tanımaz; içerik aynı kalır, yalnız kopyanın adı .xlsm olur
kopya=pathlib.Path(scr)/'xlam_ac.xlsm';shutil.copy(R/'dist/Otopano.xlam',kopya)
proc=subprocess.Popen(['soffice','-env:UserInstallation=file://'+scr+'/loprofX','--headless','--norestore','--nologo','--accept=socket,host=localhost,port=2011;urp;'],stdout=subprocess.DEVNULL,stderr=subprocess.DEVNULL)
ctx=None
for i in range(60):
    try:
        local=uno.getComponentContext();res=local.ServiceManager.createInstanceWithContext('com.sun.star.bridge.UnoUrlResolver',local)
        ctx=res.resolve('uno:socket,host=localhost,port=2011;urp;StarOffice.ComponentContext');break
    except Exception: time.sleep(1)
bad=0
try:
    desk=ctx.ServiceManager.createInstanceWithContext('com.sun.star.frame.Desktop',ctx)
    def pv(n,v):
        p=PropertyValue();p.Name=n;p.Value=v;return p
    doc=desk.loadComponentFromURL(kopya.as_uri(),'_blank',0,(pv('Hidden',True),pv('FilterName','Calc MS Excel 2007 VBA XML'),pv('MacroExecutionMode',0)))
    libs=doc.BasicLibraries
    adlar=list(libs.getElementNames());print('kitaplıklar',adlar)
    lib=libs.getByName('VBAProject') if libs.hasByName('VBAProject') else libs.getByName(adlar[0])
    mods=list(lib.getElementNames());print('modüller',mods)
    if 'Otopano' not in mods: bad+=1;print('Otopano modülü yok')
    else:
        src=lib.getByName('Otopano')
        bas=(R/'dist/Otopano.bas').read_text().replace('\r\n','\n')
        govde=bas.split('\n',1)[1]  # "Attribute VB_Name" satırı modül adına dönüşür
        temiz=src.replace('\r\n','\n')
        i=temiz.find('Option Explicit')
        ayni=temiz[i:].rstrip('\n')==govde[govde.find('Option Explicit'):].rstrip('\n')
        print('modül metni',len(temiz),'aynı' if ayni else 'FARKLI')
        if not ayni: bad+=1
    doc.close(True)
except Exception as e:
    bad+=1;print('EXC',str(e)[:500])
finally:
    proc.terminate()
print('TAMAM' if not bad else 'FARK');sys.exit(1 if bad else 0)
