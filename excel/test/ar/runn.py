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
names=['Satis','Urun','Metin','Liste','Genis','Doldur','Bos','Tutarsiz','Yerinde','Yeni']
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
ne=[('Ad','Sayi','Sayi2','Tarih','Yil','Ay','Gun','Bos')]
yr=[('Ali Veli-Can',25.0,3.0,ser(dt.date(2024,3,15)),2021.0,2.0,28.0,''),('Ayse',4.0,3.0,ser(dt.date(2024,12,31)),2024.0,12.0,1.0,'x'),('Mehmet Ali Kaya',100.0,7.0,ser(dt.date(2023,1,7)),2020.0,2.0,29.0,''),('Can-Su',49.5,3.0,ser(dt.date(2022,6,5)),2022.0,6.0,5.0,'')]
put('Yeni',ne+yr)
S('Yeni').getCellRangeByPosition(3,1,3,4).NumberFormat=None or 36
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
out=os.path.join(scr,'arn.txt')
if os.path.exists(out): os.remove(out)
try: doc.getScriptProvider().getScript('vnd.sun.star.script:Standard.Of.RunNew?language=Basic&location=document').invoke((out,),(),())
except Exception as e: print('EXC',str(e)[:800])
print(open(out,errors='replace').read() if os.path.exists(out) else 'NO OUT')
doc.calculateAll()
sh=S('Yeni');c=sh.createCursor();c.gotoEndOfUsedArea(False)
g=sh.getCellRangeByPosition(0,0,c.RangeAddress.EndColumn,c.RangeAddress.EndRow).getDataArray()
h=g[0];print(h)
print('formul',[sh.getCellByPosition(k,1).getFormula()[:45] for k in range(8,len(h))][:6])
rows=g[1:5]
import statistics
E={}
ep=dt.date(1899,12,30)
tr_m=['Ocak','Şubat','Mart','Nisan','Mayıs','Haziran','Temmuz','Ağustos','Eylül','Ekim','Kasım','Aralık']
tr_d=['Pazartesi','Salı','Çarşamba','Perşembe','Cuma','Cumartesi','Pazar']
def wd(d,n):
    while n>0:
        d+=dt.timedelta(days=1)
        if d.weekday()<5:n-=1
    return d
today=dt.date.today()
bad=0
def chk(name,f,tol=1e-6):
    global bad
    if name not in h: print('YOK',name);bad+=1;return
    k=h.index(name)
    for i,r in enumerate(rows):
        e=f(r);v=r[k]
        ok=abs(v-e)<tol*max(1,abs(e)) if isinstance(e,(int,float)) and isinstance(v,(int,float)) else v==e
        if not ok: bad+=1;print('FARK',name,i,repr(e),repr(v))
A,B,C,D,Y,M,G,O=range(8)
dd=lambda r:ep+dt.timedelta(days=int(r[D]))
chk('Ad konum',lambda r:(r[A].find(' ')+1) if ' ' in r[A] else None) if False else None
chk('Ad öncesi',lambda r:r[A].split('-')[0] if '-' in r[A] else '')
chk('Ad sonrası',lambda r:r[A].split('-',1)[1] if '-' in r[A] else '')
chk('Ad ilk kelime',lambda r:r[A].split()[0])
chk('Ad son kelime',lambda r:r[A].split()[-1])
chk('Ad kelime sayısı',lambda r:float(len(r[A].split())))
chk('Bos boş mu',lambda r:'Dolu' if r[O] else 'Boş')
chk('Sayi sayı mı',lambda r:'Sayı')
chk('Sayi aralıkta mı',lambda r:'Evet' if 10<=r[B]<=50 else 'Hayır')
chk('Ad eşlenmiş',lambda r:{'Ali Veli-Can':'Birinci','Ayse':'Ikinci'}.get(r[A],'Diger'))
chk('Sayi * Sayi2',lambda r:r[B]*r[C])
chk('Satır toplamı',lambda r:r[B]+r[C]+r[Y])
chk('Sayi karekök',lambda r:r[B]**.5)
chk('Sayi üssü 2',lambda r:r[B]**2)
import math
chk('Sayi (tavan)',lambda r:math.ceil(r[B]/10)*10.0)
chk('Sayi (taban)',lambda r:math.floor(r[B]/10)*10.0)
chk('Tarih ay adı',lambda r:tr_m[dd(r).month-1])
chk('Tarih gün adı',lambda r:tr_d[dd(r).weekday()])
chk('Tarih yıl-ay',lambda r:f'{dd(r).year}-{dd(r).month:02d}')
chk('Tarih +5 iş günü',lambda r:float((wd(dd(r),5)-ep).days))
chk('Tarih 2',lambda r:float((dt.date(int(r[Y]),int(r[M]),1)-ep).days+int(r[G])-1))
chk('Tarih yıl',lambda r:float(today.year-dd(r).year-((today.month,today.day)<(dd(r).month,dd(r).day))))
chk('Sayi (çevrilmiş)',lambda r:r[B]*32.5)
chk('Sayi KDV dahil',lambda r:r[B]*1.2)
chk('Sayi KDV hariç',lambda r:r[B]/1.2)
chk('Sayi taksit',lambda r:r[B]*.03/(1-1.03**-12))
print('fark',bad,'kolon',len(h))
k=[i for i,x in enumerate(h) if x=='Tarih'];print('tarih yap',k,[g[1][i] for i in k])
print('altsatir',g[5][:3])
try: desk.terminate()
except Exception: pass
proc.terminate()
