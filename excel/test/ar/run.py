import sys as __s,pathlib as __p;__s.path.insert(0,str(__p.Path(__file__).resolve().parents[1]))
from shake import shake as __shake
def __shk(t): return 'Option VBASupport 1\n'+__shake(t.replace('Option VBASupport 1\n','',1),__TESTS(t))
def __TESTS(t):
    i=t.rfind('Private mQA()')
    j=t.rfind('Private Sub Oops')
    return t[(i if i>0 else max(0,len(t)-20000)):]
import uno,subprocess,time,os,pathlib,re,random,datetime as dt,json,math,statistics as st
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
random.seed(7)
ser=lambda d:(d-dt.date(1899,12,30)).days
names=['Satis','Urun','Metin','Liste','Genis','Doldur','Bos','Tutarsiz','Yerinde']
doc.Sheets.getByIndex(0).Name='Satis'
for i,n in enumerate(names[1:],1): doc.Sheets.insertNewByName(n,i)
S=doc.Sheets.getByName
def put(sh,rows):
    S(sh).getCellRangeByPosition(0,0,len(rows[0])-1,len(rows)-1).setDataArray(tuple(tuple(r) for r in rows))
rows=[]
for i in range(200):
    d=dt.date(2023,1,1)+dt.timedelta(days=i*4)
    a=random.randint(1,50);p=round(random.uniform(10,200),2)
    rows.append((ser(d),random.choice(['Marmara','Ege','Akdeniz']),random.choice(['İzmir','Ankara','Bursa','Adana']),random.choice(['Online','Mağaza']),random.choice(['K1','K2','K3']),float(a),round(a*p,2),round(a*p*.2,2)))
put('Satis',[('Tarih','Bölge','Şehir','Kanal','Kod','Adet','Tutar','Kar')]+rows)
nf=doc.NumberFormats;loc=uno.createUnoStruct('com.sun.star.lang.Locale','tr','TR','')
fk=nf.queryKey('DD.MM.YYYY',loc,False)
if fk<0: fk=nf.addNew('DD.MM.YYYY',loc)
S('Satis').getCellRangeByPosition(0,1,0,200).NumberFormat=fk
put('Urun',[('Kod','Ad','Kategori'),('K1','Kalem','Ofis'),('K2','Defter','Ofis'),('K3','Lamba','Ev')])
mo=['KadÄ±kÃ¶y','Ä°ÅŸ','normal']
put('Metin',[('Not','Ad','Bozuk','Puan','TarihY'),
 ('Ali <ali@firma.com> 0532 123 45 67 https://a.com/x (K1) tutar 1.234,50','aysu',mo[0],95.0,'15.03.2024'),
 ('yazi yok','ılgın ışık',mo[1],42.0,'2024-01-31'),
 ('veli@b.org +90 212 555 66 77 (K2) -5 www.c.net','ismail',mo[2],7.0,'bozuk')])
lst=[('Kod','Miktar'),('K1',3.0),('K2',4.0),('K1',5.0),('K9',1.0),('K3',2.0)]
put('Liste',lst)
put('Genis',[('Urun','Oca','Sub','Mar'),('A',1.0,2.0,3.0),('B',4.0,'',6.0)])
put('Doldur',[('Grup','Deger'),('X',1.0),('',2.0),('',''),('Y',4.0),('',5.0)])
for sh in ['Doldur']:
    pass
sb=S('Bos');sb.getCellRangeByName('A1').setString('a');sb.getCellRangeByName('A3').setString('b');sb.getCellRangeByName('A6').setString('c')
st_=S('Tutarsiz');st_.getCellRangeByName('A1').setString('N');st_.getCellRangeByName('B1').setString('F')
for r in range(2,7):
    st_.getCellRangeByName(f'A{r}').setValue(r)
    st_.getCellRangeByName(f'B{r}').setFormula(f'=A{r}*2')
st_.getCellRangeByName('B4').setFormula('=A4*3')
st_.getCellRangeByName('C2').setFormula('=1/0')
y=S('Yerinde')
for i,v in enumerate(['  a  ','b ','c']): y.getCellRangeByName(f'A{i+1}').setString(v)
y.getCellRangeByName('B1').setString('1.234,5');y.getCellRangeByName('B2').setString('12');y.getCellRangeByName('B3').setString('abc')
y.getCellRangeByName('C1').setString('15.03.2024');y.getCellRangeByName('C2').setString('x')
code=(root/'dist/Otopano_t.bas').read_text().replace('\r\n','\n').replace('Attribute VB_Name = "Otopano"\n','')
for n in ['AskCellUI','AskTextUI','AskYesUI','AskThree','ExcelFinds','ScenarioFolder']:
    code=re.sub(r'Private Function %s\('%n,'Private Function %s_P('%n,code)
code=code.replace('Private Sub Oops()','Private Sub Oops_P()').replace('Private Sub RunCommand(','Private Sub RunCommand_P(')
code=code.replace('MsgBox prompt, vbInformation, "Otopano"','Print #1, "SAY: " & Replace(prompt, vbCrLf, " / ")')
code=code.replace('rng.Worksheet.Parent.Name','"x"').replace('home.Parent.Name','"x"').replace('cRet.Worksheet.Parent.Name','"x"')
code=code.replace('Set wb = keyRng.Worksheet.Parent','Set wb = ActiveWorkbook').replace('Set wb = home.Parent','Set wb = ActiveWorkbook')
code=code.replace('For Each w In anySheet.Parent.Worksheets','For Each w In ActiveWorkbook.Worksheets')
code=re.sub(r'Set sh = t\.ws\.Parent\.Worksheets','Set sh = ActiveWorkbook.Worksheets',code)
code=code.replace('Application.OnUndo','Rem').replace('Application.StatusBar =','Rem').replace('ThisWorkbook.Name','"x"')
sent=root/'test/ar/sent.txt'
os.environ['SENT']=str(sent)
libs=doc.BasicLibraries
if not libs.hasByName('Standard'): libs.createLibrary('Standard')
t=(root/'test/ar/t.bas').read_text().replace('Environ("SENT")','"%s"'%sent)
libs.getByName('Standard').insertByName('Of',__shk('Option VBASupport 1\n'+code+t))
out=os.path.join(scr,'ar.txt')
if os.path.exists(out): os.remove(out)
try: doc.getScriptProvider().getScript('vnd.sun.star.script:Standard.Of.RunAll?language=Basic&location=document').invoke((out,),(),())
except Exception as e: print('EXC',str(e)[:800])
txt=open(out,errors='replace').read() if os.path.exists(out) else 'NO OUT'
print(txt)
doc.calculateAll()
def grid(name):
    sh=S(name);c=sh.createCursor();c.gotoEndOfUsedArea(False)
    return sh.getCellRangeByPosition(0,0,c.RangeAddress.EndColumn,c.RangeAddress.EndRow).getDataArray()
print(doc.Sheets.ElementNames)
for n in doc.Sheets.ElementNames:
    if n=='Satis': continue
    g=grid(n)
    print('==',n)
    for r in g[:9]: print([ (round(x,3) if isinstance(x,float) else x) for x in r])
g=grid('Satis');h=g[0];print(h);print(g[1]);print(g[201][:9] if len(g)>201 else '')
# bagimsiz kontrol: Satis uzerindeki yardimci ve formul sutunlari
idx={k:i for i,k in enumerate(h)}
bad=0
for r,row in enumerate(g[1:201]):
    d=dt.date(1899,12,30)+dt.timedelta(days=int(row[0]))
    iso=d.isocalendar()
    exp={'_Yıllık':float(d.year),'_Aylık':f'{d.year}-{d.month:02d}','_Çeyreklik':f'{d.year} Q{(d.month+2)//3}','_Günlük':d.isoformat(),'_Haftalık':f'{iso[0]} H{iso[1]:02d}'}
    for k,v in exp.items():
        if k not in idx: bad+=1;break
        got=row[idx[k]]
        if str(got).replace('.0','')!=str(v).replace('.0',''):
            bad+=1
            if bad<6: print('fark',k,got,v)
    if row[idx['Ad']]!={'K1':'Kalem','K2':'Defter','K3':'Lamba'}[row[4]]: bad+=1;print('ad')
    if 'Tarih çeyrek' in idx and row[idx['Tarih çeyrek']]!=(d.month+2)//3: bad+=1;print('ceyrek')
    if 'Tarih hafta' in idx and row[idx['Tarih hafta']]!=iso[1]: bad+=1;print('hafta',row[idx['Tarih hafta']],iso[1])
print('satis fark',bad)
g2=[r for r in grid('Liste')];print(g2)

# tekil sayi beklenenleri
T=[x[6] for x in rows];print('EXP toplam tutar',round(sum(T),2),'ortalama',round(sum(T)/len(T),2),'maks',max(T))
print('EXP marmara 2023 tutar',round(sum(x[6] for x in rows if x[1]=='Marmara' and (dt.date(1899,12,30)+dt.timedelta(days=x[0])).year==2023),2),'kayit',len(rows))
print('EXP medyan',st.median([x[5] for x in rows]),'std',round(st.stdev([x[6] for x in rows]),3))
try: desk.terminate()
except Exception: pass
proc.terminate()
