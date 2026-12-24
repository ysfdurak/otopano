import uno,subprocess,time,os,json,sys,math,pathlib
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
doc=desk.loadComponentFromURL('file://'+str(root/'fx_out.xlsx'),'_blank',0,(hid,))
print([s for s in doc.Sheets.ElementNames])
doc.calculateAll()
sh=doc.Sheets.getByIndex(0)
exp=json.load(open(root/'fx_expected.json'))
nC=len(exp['head']);nR=len(exp['rows'])
diff={};ok=0
for x,h in enumerate(exp['head']):
    for r in range(nR):
        cell=sh.getCellByPosition(x,r+1)
        e=exp['rows'][r][x]
        if isinstance(e,str) and e.startswith('#'):
            good=cell.getError()!=0
            got='ERR%d'%cell.getError()
        elif e is None or e=='':
            good=cell.getString()=='' or cell.getValue()==0
            got=cell.getString()
        elif isinstance(e,(int,float)):
            good=abs(cell.getValue()-e)<1e-6*max(1,abs(e)) and cell.getError()==0
            got=cell.getValue()
        else:
            good=cell.getString()==e
            got=cell.getString()
        if good: ok+=1
        else:
            diff.setdefault(h,[]).append((r,e,got,cell.getFormula()))
print('hucre ok',ok,'fark',sum(len(v) for v in diff.values()))
for h,v in diff.items(): print(h,len(v),v[:2])
# toplam satirlari
r=nR+1;rows=[]
for k in range(5):
    rows.append([sh.getCellByPosition(0,r+k).getString(),sh.getCellByPosition(3,r+k).getString(),sh.getCellByPosition(4,r+k).getValue(),sh.getCellByPosition(4,r+k).getFormula(),sh.getCellByPosition(2,r+k).getValue()])
print(rows);print(exp['summary'])
doc.close(True)
try: desk.terminate()
except Exception: pass
proc.terminate()
