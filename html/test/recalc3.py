import uno,subprocess,time,os,json,pathlib,openpyxl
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
doc=desk.loadComponentFromURL('file://'+str(root/'tools_out.xlsx'),'_blank',0,(hid,))
doc.calculateAll()
print(list(doc.Sheets.ElementNames))
D=json.load(open(root/'tools_exp.json'))
ok=bad=skip=0
for sn,cols in D['exp'].items():
    sh=doc.Sheets.getByName(sn)
    for c in cols:
        if sh.getCellByPosition(c['col'],0).getString()!=c['name']: print('BASLIK',sn,c['col'],sh.getCellByPosition(c['col'],0).getString(),c['name']);bad+=1
        f=sh.getCellByPosition(c['col'],1).getFormula()
        print(c['name'],'=>',f[:90])
        if c.get('xlk'): skip+=len(c['values']);continue
        for r,e in enumerate(c['values']):
            cell=sh.getCellByPosition(c['col'],r+1)
            if e=='#': good=cell.getError()!=0
            elif e is None or e=='': good=cell.getString()=='' or (cell.getValue()==0 and c['valueOnly'])
            elif isinstance(e,(int,float)): good=abs(cell.getValue()-e)<1e-6*max(1,abs(e)) and cell.getError()==0
            else: good=cell.getString()==e
            if good: ok+=1
            else:
                bad+=1
                if bad<10: print('FARK',sn,c['name'],r,repr(e),repr(cell.getString()),cell.getFormula())
print('ok',ok,'fark',bad,'atlanan xlookup',skip)
main=[n for n in D['exp'] if not n.startswith('Hesap')][0]
sh=doc.Sheets.getByName(main)
n=len(D['exp'][main][0]['values'])
for r in range(n+1,n+8):
    print('toplam',[ (sh.getCellByPosition(k,r).getString(),sh.getCellByPosition(k,r).getFormula()) for k in range(0,6) if sh.getCellByPosition(k,r).getString()])
print('beklenen',D['sums'])
print('LO',ctx.ServiceManager.createInstanceWithContext('com.sun.star.configuration.ConfigurationProvider',ctx) is not None)
doc.close(True)
try: desk.terminate()
except Exception: pass
proc.terminate()
wb=openpyxl.load_workbook(root/'split_out.xlsx');print('bol sayfalar',[(s.title,s.max_row) for s in wb])
wb=openpyxl.load_workbook(root/'drill_out.xlsx');ws=wb.active;e=json.load(open(root/'drill_exp.json'))
hdr=[c.value for c in ws[1]];k=hdr.index('Ciro (TL)');print('detay xlsx',ws.max_row-1,round(sum(r[k] or 0 for r in ws.iter_rows(min_row=2,values_only=True)),2),e, 'tarih',ws.cell(2,1).value,ws.cell(2,1).number_format)
