import sys as __s,pathlib as __p;__s.path.insert(0,str(__p.Path(__file__).resolve().parents[1]))
from shake import shake as __shake
def __shk(t): return 'Option VBASupport 1\n'+__shake(t.replace('Option VBASupport 1\n','',1),__TESTS(t))
def __TESTS(t):
    i=t.rfind('Private mQA()')
    j=t.rfind('Private Sub Oops')
    return t[(i if i>0 else max(0,len(t)-20000)):]
import uno,subprocess,time,os,pathlib,re,random,datetime as dt,json,math,shutil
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
random.seed(5)
ser=lambda d:(d-dt.date(1899,12,30)).days
s1=doc.Sheets.getByIndex(0);s1.Name='Satis';doc.Sheets.insertNewByName('Urun',1);doc.Sheets.insertNewByName('Yeni',2)
s2=doc.Sheets.getByName('Urun');s3=doc.Sheets.getByName('Yeni')
rows=[]
for i in range(30):
    d=dt.date(2024,1,1)+dt.timedelta(days=i*7)
    rows.append((ser(d),random.choice(['Ege','Marmara']),random.choice(['K1','K2','K3']),float(random.randint(1,9)),round(random.uniform(100,3000),2)))
s1.getCellRangeByPosition(0,0,4,0).setDataArray((('Tarih','Bolge','Kod','Adet','Tutar'),))
s1.getCellRangeByPosition(0,1,4,30).setDataArray(tuple(rows))
s2.getCellRangeByPosition(0,0,2,3).setDataArray((('Kod','Ad','Kategori'),('K1','Kalem','Ofis'),('K2','Defter','Ofis'),('K3','Lamba','Ev')))
new=[]
for i in range(20):
    d=dt.date(2024,9,1)+dt.timedelta(days=i*3)
    new.append((random.choice(['Ege','Marmara','Akdeniz']),round(random.uniform(100,3000),2),random.choice(['K1','K2','K3']),ser(d),float(random.randint(1,9))))
s3.getCellRangeByPosition(0,0,4,0).setDataArray((('BÖLGE','Tutar','KOD','tarih','Miktar'),))
s3.getCellRangeByPosition(0,1,4,20).setDataArray(tuple(new))
# Bölge/Bolge katlanir, Adet -> Miktar kullanicidan istenir
code=(root/'dist/Otopano_t.bas').read_text().replace('\r\n','\n').replace('Attribute VB_Name = "Otopano"\n','')
for n in ['AskCellUI','AskTextUI','AskYesUI','AskThree','ExcelFinds','ScenarioFolder']:
    code=re.sub(r'Private Function %s\('%n,'Private Function %s_P('%n,code)
code=code.replace('Private Sub Oops()','Private Sub Oops_P()').replace('Private Sub RunCommand(','Private Sub RunCommand_P(')
code=code.replace('MsgBox prompt, vbInformation, "Otopano"','Print #1, "SAY: " & Replace(prompt, vbCrLf, " / ")')
code=re.sub(r'MsgBox doneN .*','Print #1, "REPLAY " & doneN & "/" & totalN & " atla=" & skipN & " notlar=" & Replace(mRepNotes, vbCrLf, " / ")',code)
code=code.replace('rng.Worksheet.Parent.Name','"x"').replace('home.Parent.Name','"x"').replace('cRet.Worksheet.Parent.Name','"x"').replace('cKey.Worksheet.Parent.Name','"x"')
code=code.replace('Set wb = keyRng.Worksheet.Parent','Set wb = ActiveWorkbook')
code=code.replace('For Each w In anySheet.Parent.Worksheets','For Each w In ActiveWorkbook.Worksheets').replace('Set sh = t.ws.Parent.Worksheets.Add(After:=t.ws)','Set sh = ActiveWorkbook.Worksheets.Add')
code=code.replace('Application.OnUndo','Rem').replace('Application.StatusBar =','Rem').replace('ThisWorkbook.Name','"x"')
libs=doc.BasicLibraries
if not libs.hasByName('Standard'): libs.createLibrary('Standard')
libs.getByName('Standard').insertByName('Of',__shk('Option VBASupport 1\n'+code+(root/'test/of/scen.bas').read_text()))
out=os.path.join(scr,'scen.txt');d=os.path.join(scr,'sc_dir')+'/'
shutil.rmtree(d,ignore_errors=True);os.makedirs(d)
if os.path.exists(out): os.remove(out)
try: doc.getScriptProvider().getScript('vnd.sun.star.script:Standard.Of.RunScen?language=Basic&location=document').invoke((out,d,d+'Aylik.otopano'),(),())
except Exception as e: print('EXC',str(e)[:600])
print(open(out,errors='replace').read() if os.path.exists(out) else 'NO OUT')
print(os.listdir(d));
if os.path.exists(d+'Aylik.otopano'): print(open(d+'Aylik.otopano').read()[:500])
doc.calculateAll()
def grid(name):
    if not doc.Sheets.hasByName(name): return None
    sh=doc.Sheets.getByName(name);c=sh.createCursor();c.gotoEndOfUsedArea(False)
    return sh,sh.getCellRangeByPosition(0,0,c.RangeAddress.EndColumn,c.RangeAddress.EndRow).getDataArray()
print(doc.Sheets.ElementNames)
def check(main,hesap,rows,idx):
    bad=0
    sh,g=grid(main);hd={v:i for i,v in enumerate(g[0])}
    print(main,list(g[0]),len(g))
    if not grid(hesap): print('hesap yok');return
    sh2,g2=grid(hesap);hd2={v:i for i,v in enumerate(g2[0])}
    print(hesap,list(g2[0]),len(g2))
    n=len(rows)
    T=[r[idx['t']] for r in rows];K=[r[idx['k']] for r in rows];B=[r[idx['b']] for r in rows];A=[r[idx['a']] for r in rows];D=[r[idx['d']] for r in rows]
    tot=sum(T);ad={'K1':'Ofis','K2':'Ofis','K3':'Ev'}
    base=dt.date(1899,12,30)
    def cmp(name,got,exp):
        nonlocal bad
        ok=abs(got-exp)<1e-6 if isinstance(exp,(int,float)) and isinstance(got,(int,float)) else got==exp
        if not ok: bad+=1;print(' FARK',name,got,exp)
    run=0;sumB={}
    for x,y in zip(B,T): sumB[x]=sumB.get(x,0)+y
    for i in range(n):
        run+=A[i]
        cmp('Kategori',g[i+1][hd['Kategori']],ad[K[i]])
        cmp('Durum',g[i+1][hd['Durum']],'Yuksek' if T[i]>1000 else 'Dusuk')
        ycol=[k for k in hd if k.lower().endswith('yıl')][0]
        cmp('yil',g[i+1][hd[ycol]],(base+dt.timedelta(days=D[i])).year)
        cmp('yuv',g2[i+1][hd2['Tutar (yuvarlanmış)']],math.floor(T[i]+.5))
        acol=[k for k in hd2 if k.endswith('birikimli')][0]
        cmp('bir',g2[i+1][hd2[acol]],run)
        cmp('pay',g2[i+1][hd2['Tutar payı']],T[i]/tot)
        cmp('etopla',g2[i+1][hd2['Toplam Tutar']],sumB[B[i]])
        cc=[k for k in hd2 if '+' in k]
        cmp('bir2',g2[i+1][hd2[cc[0]]],f"{B[i]} / {math.floor(T[i]+.5)}")
    tr=[row for row in g if row[0]=='Toplam' or (len(row)>idx['t'] and row[idx['t']]!='' and row is g[n+1])]
    print(' toplam satiri',g[n+1][idx['t']] if len(g)>n+1 else None,'beklenen',round(tot,2),'fark',bad)
check('Satis','Satis hesap',rows,{'t':4,'k':2,'b':1,'a':3,'d':0})
check('Yeni','Yeni hesap',new,{'t':1,'k':2,'b':0,'a':4,'d':3})
try: doc.close(True)
except Exception: pass
try: desk.terminate()
except Exception: pass
proc.terminate()
