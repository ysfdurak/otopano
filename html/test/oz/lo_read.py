"""Dışa aktarılan Özet .xlsx'i LibreOffice'te açar, yeniden hesaplar, eklenti testleriyle aynı biçimde yazar."""
import uno,subprocess,time,sys,pathlib
from com.sun.star.beans import PropertyValue
proc=subprocess.Popen(['soffice','--headless','--norestore','--nologo','--accept=socket,host=localhost,port=2003;urp;'],stdout=subprocess.DEVNULL,stderr=subprocess.DEVNULL)
for i in range(60):
    try:
        local=uno.getComponentContext();res=local.ServiceManager.createInstanceWithContext('com.sun.star.bridge.UnoUrlResolver',local)
        ctx=res.resolve('uno:socket,host=localhost,port=2003;urp;StarOffice.ComponentContext');break
    except Exception: time.sleep(1)
desk=ctx.ServiceManager.createInstanceWithContext('com.sun.star.frame.Desktop',ctx)
def pv(n,v):
    p=PropertyValue();p.Name=n;p.Value=v;return p
for f in sys.argv[1:]:
    doc=desk.loadComponentFromURL(uno.systemPathToFileUrl(str(pathlib.Path(f).resolve())),'_blank',0,(pv('Hidden',True),))
    doc.calculateAll()
    ws=doc.Sheets.getByName('Özet') if doc.Sheets.hasByName('Özet') else doc.Sheets.getByName('Summary')
    g=lambda r,c: ws.getCellByPosition(c-1,r-1)
    def val(r,c):
        x=g(r,c)
        return x.getString() if x.getType().value in ('TEXT',) or x.getString() and x.getValue()==0 and not x.getString().replace('.','').replace('-','').isdigit() else (x.getValue() if x.getType().value!='EMPTY' else '')
    s=lambda r,c: g(r,c).getString()
    print('=====',pathlib.Path(f).name)
    print('ROL|'+s(2,2));print('CUMLE|'+s(3,2))
    for c in range(2,15,3):
        if s(8,c): print('KART|%s|%s|%s|%s'%(s(8,c),s(9,c),g(10,c).getValue() if g(10,c).getType().value=='FORMULA' and g(10,c).getString().replace('.','').replace(',','').replace('-','').strip().isdigit() else s(10,c),s(11,c)))
    for r in range(5,15):
        if s(r,27): print('HESAP|%s|%s'%(s(r,27),g(r,28).getValue()))
    for r in range(14,19):
        if s(r,3): print('UYARI|'+s(r,3))
    err=[]
    cur=ws.createCursor();cur.gotoEndOfUsedArea(False);er=cur.RangeAddress.EndRow;ec=cur.RangeAddress.EndColumn
    for r in range(er+1):
        for c in range(ec+1):
            x=ws.getCellByPosition(c,r)
            if x.getType().value=='FORMULA' and x.getError()!=0: err.append('%s%d:%d'%(chr(65+c) if c<26 else 'A'+chr(65+c-26),r+1,x.getError()))
    print('HATALI_FORMUL',len(err),err[:8])
    print('GRAFIK',ws.getDrawPage().getCount())
    # süzgeç: ilk süzgeç hücresine listedeki 2. değeri yaz
    if s(5,11):
        ws.getCellByPosition(11,4).setString(s(7,30)) if s(7,30) else None
        doc.calculateAll()
        print('SUZ1|%s|%s|%s'%(s(5,12),g(5,28).getValue(),s(3,2)))
    doc.close(True)
proc.terminate()
