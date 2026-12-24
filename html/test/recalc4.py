import uno,subprocess,time,json,pathlib,sys
from com.sun.star.beans import PropertyValue
root=pathlib.Path(__file__).resolve().parent
fn=sys.argv[1] if len(sys.argv)>1 else str(root/'perf_out.xlsx')
proc=subprocess.Popen(['soffice','--headless','--norestore','--nologo','--accept=socket,host=localhost,port=2002;urp;'],stdout=subprocess.DEVNULL,stderr=subprocess.DEVNULL)
for i in range(60):
    try:
        local=uno.getComponentContext()
        res=local.ServiceManager.createInstanceWithContext('com.sun.star.bridge.UnoUrlResolver',local)
        ctx=res.resolve('uno:socket,host=localhost,port=2002;urp;StarOffice.ComponentContext');break
    except Exception: time.sleep(1)
desk=ctx.ServiceManager.createInstanceWithContext('com.sun.star.frame.Desktop',ctx)
hid=PropertyValue();hid.Name='Hidden';hid.Value=True
doc=desk.loadComponentFromURL('file://'+fn,'_blank',0,(hid,));doc.calculateAll()
sh=doc.Sheets.getByName('Analiz');D=json.load(open(root/'perf_exp.json'))
K=dict(C='py',D='f',E='pyi',F='a',G='g',H='gp',I='nom',J='rev',K='ratio',L='revPy',M='pyRatio',N='bc',O='br',P='bRatio',Q='diff',R='sap',S='sapP')
ok=bad=0
def chk(r,o,zero):
    global ok,bad
    for L,k in K.items():
        c=sh.getCellRangeByName(f'{L}{r}');e=o.get(k)
        if c.getError(): bad+=1;print('HATA',L,r,c.getFormula());continue
        if e is None:
            g=c.getString()=='' or (zero and c.getValue()==0)
        else: g=abs(c.getValue()-e)<1e-6*max(1,abs(e))
        if g: ok+=1
        else:
            bad+=1
            if bad<10: print('FARK',L,r,k,e,repr(c.getString()),c.getFormula()[:70])
for i,o in enumerate(D['month']): chk(6+i,o,False)
for i,o in enumerate(D['quarter']): chk(22+i,o,True)
chk(29,D['year'],False)
print('ok',ok,'fark',bad,'Q3 sayac',sh.getCellRangeByName('T24').getValue(),sh.getCellRangeByName('A29').getString(),sh.getCellRangeByName('H29').getString())
doc.close(True)
try: desk.terminate()
except Exception: pass
proc.terminate()
