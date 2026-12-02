"""Dışa aktarılan her .xlsx'i ayrı bir LibreOffice'te açar, yeniden hesaplar; hata hücresi ve formül sayar."""
import uno,subprocess,time,sys,pathlib,os
from com.sun.star.beans import PropertyValue
prof='file:///tmp/claude-0/-home-claude/2a38acc1-1909-5fe4-b964-49ff50be0a55/scratchpad/loprof'
proc=subprocess.Popen(['soffice','-env:UserInstallation='+prof,'--headless','--norestore','--nologo','--accept=socket,host=localhost,port=2004;urp;'],stdout=subprocess.DEVNULL,stderr=subprocess.DEVNULL)
for i in range(90):
    try:
        local=uno.getComponentContext();res=local.ServiceManager.createInstanceWithContext('com.sun.star.bridge.UnoUrlResolver',local)
        ctx=res.resolve('uno:socket,host=localhost,port=2004;urp;StarOffice.ComponentContext');break
    except Exception: time.sleep(1)
desk=ctx.ServiceManager.createInstanceWithContext('com.sun.star.frame.Desktop',ctx)
pv=PropertyValue();pv.Name='Hidden';pv.Value=True
tot=0;bad=0
for f in sorted(sys.argv[1:]):
    doc=desk.loadComponentFromURL(uno.systemPathToFileUrl(str(pathlib.Path(f).resolve())),'_blank',0,(pv,))
    if doc is None: print('ACILMADI',f);bad+=1;continue
    doc.calculateAll();nf=0;errs=[]
    for si in range(doc.Sheets.Count):
        sh=doc.Sheets.getByIndex(si);cur=sh.createCursor();cur.gotoEndOfUsedArea(False);R=cur.RangeAddress.EndRow;C=cur.RangeAddress.EndColumn
        rng=sh.getCellRangeByPosition(0,0,C,R);fs=rng.getFormulaArray()
        for r in range(R+1):
            for c in range(C+1):
                if fs[r][c].startswith('='):
                    nf+=1;cell=sh.getCellByPosition(c,r)
                    if cell.getError()!=0 and len(errs)<4: errs.append(f'{sh.Name}!{chr(65+c) if c<26 else c}{r+1} {fs[r][c][:60]} err{cell.getError()}')
    tot+=1
    if errs: bad+=1;print('HATA',os.path.basename(f),nf,errs)
    else: print('ok',os.path.basename(f),'formül',nf)
    doc.close(True)
print('dosya',tot,'hatalı',bad);proc.terminate()
