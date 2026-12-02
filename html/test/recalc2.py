import uno,subprocess,time,os,json,pathlib
from com.sun.star.beans import PropertyValue
root=pathlib.Path('/home/claude/build/test')
proc=subprocess.Popen(['soffice','--headless','--norestore','--nologo','--accept=socket,host=localhost,port=2002;urp;'],stdout=subprocess.DEVNULL,stderr=subprocess.DEVNULL)
for i in range(60):
    try:
        local=uno.getComponentContext()
        res=local.ServiceManager.createInstanceWithContext('com.sun.star.bridge.UnoUrlResolver',local)
        ctx=res.resolve('uno:socket,host=localhost,port=2002;urp;StarOffice.ComponentContext');break
    except Exception: time.sleep(1)
desk=ctx.ServiceManager.createInstanceWithContext('com.sun.star.frame.Desktop',ctx)
hid=PropertyValue();hid.Name='Hidden';hid.Value=True
for n in ('sc1','sc2'):
    doc=desk.loadComponentFromURL('file://'+str(root/(n+'.xlsx')),'_blank',0,(hid,))
    print(n,list(doc.Sheets.ElementNames));doc.calculateAll()
    exp=json.load(open(root/(n+'.json')));ok=bad=0
    for sn,cols in exp.items():
        sh=doc.Sheets.getByName(sn)
        for c in cols:
            hdr=sh.getCellByPosition(c['col'],0).getString()
            if hdr!=c['name']: print('BASLIK',sn,c['col'],hdr,c['name']);bad+=1
            for r,e in enumerate(c['values']):
                cell=sh.getCellByPosition(c['col'],r+1)
                if isinstance(e,str) and e.startswith('#'): good=cell.getError()!=0
                elif e is None or e=='': good=cell.getString()==''
                elif isinstance(e,(int,float)): good=abs(cell.getValue()-e)<1e-6*max(1,abs(e)) and cell.getError()==0
                else: good=cell.getString()==e
                if good: ok+=1
                else:
                    bad+=1
                    if bad<6: print('FARK',sn,c['name'],r,e,cell.getString(),cell.getFormula())
    print(' ok',ok,'fark',bad)
    for sn,cols in exp.items():
        print(' ',sn,[ (c['name'],sh.getCellByPosition(c['col'],1).getFormula()) for sh in [doc.Sheets.getByName(sn)] for c in cols][:3])
    doc.close(True)
try: desk.terminate()
except Exception: pass
proc.terminate()
