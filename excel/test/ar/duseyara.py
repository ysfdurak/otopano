"""Eklentide DÜŞEYARA ile tarih getirme (denetim OTO-03, 24 Aralık 2026): yeni sütun, getirilen sütun tarihse tarih biçimli olmalı.
Çalıştırma: /usr/bin/python3 excel/test/ar/duseyara.py   (LibreOffice gerekir; PORT ile başka port verilebilir)"""
import uno,subprocess,time,os,pathlib,re,sys,tempfile
root=pathlib.Path(__file__).resolve().parents[2];scr=tempfile.mkdtemp();port=os.environ.get('PORT','2003')
sys.path.insert(0,str(root/'test'))
from shake import shake,koy
proc=subprocess.Popen(['soffice','--headless','--norestore','--nologo','-env:UserInstallation=file://'+scr+'/profil',f'--accept=socket,host=localhost,port={port};urp;'],stdout=subprocess.DEVNULL,stderr=subprocess.DEVNULL)
ctx=None
for i in range(60):
    try:
        local=uno.getComponentContext();res=local.ServiceManager.createInstanceWithContext('com.sun.star.bridge.UnoUrlResolver',local)
        ctx=res.resolve(f'uno:socket,host=localhost,port={port};urp;StarOffice.ComponentContext');break
    except Exception: time.sleep(1)
desk=ctx.ServiceManager.createInstanceWithContext('com.sun.star.frame.Desktop',ctx)
bad=0
def ok(c,t,x=None):
    global bad
    if not c: bad+=1
    print(('ok   ' if c else 'HATA ')+t+('' if c else ' -> '+repr(x)))
try:
    code=(root/'dist/Otopano.bas').read_text().replace('\r\n','\n').replace('Attribute VB_Name = "Otopano"\n','')
    for n in ['AskCellUI','AskTextUI','AskYesUI','AskThree','ExcelFinds','ScenarioFolder']:
        code=re.sub(r'Private Function %s\('%n,'Private Function %s_P('%n,code)
    code=code.replace('Private Sub Oops()','Private Sub Oops_P()').replace('Private Sub RunCommand(','Private Sub RunCommand_P(')
    code=code.replace('MsgBox prompt, vbInformation, "Otopano"','Print #1, "SAY: " & Replace(prompt, vbCrLf, " / ")')
    # LibreOffice'te Worksheet.Parent.Name yok; tek kitapla denendiği için sabit yazılır
    for x in ['rng.Worksheet','home','cRet.Worksheet','cKey.Worksheet']: code=code.replace(x+'.Parent.Name','"x"')
    code=code.replace('Application.OnUndo','Rem').replace('Application.StatusBar','Rem X').replace('Application.ScreenUpdating','Rem X')
    t=(root/'test/ar/t.bas').read_text().split('Private Sub Go(')[0]+(root/'test/ar/duseyara.bas').read_text()
    mod='Option VBASupport 1\n'+shake(code,t)+t
    mod=re.sub(r'(?ms)^(Private Sub LxLoad\d+\(\)\n).*?^(End Sub)',r'\1\2',mod)
    doc=desk.loadComponentFromURL('private:factory/scalc','_blank',0,())
    s=doc.Sheets;s.insertNewByName('Satis',0);s.insertNewByName('Urun',1)
    u,w=s.getByName('Urun'),s.getByName('Satis')
    def yaz(sh,rows):
        for r,row in enumerate(rows):
            for c,v in enumerate(row):
                h=sh.getCellByPosition(c,r)
                if isinstance(v,str): h.String=v
                else: h.Value=v
    yaz(u,[['Kod','Giriş','Fiyat','Ad'],['A1',45823,12.5,'Vida'],['A2',45932,8,'Somun'],['A3',45961,3,'Pul']])
    yaz(w,[['Kod','Adet'],['A2',4],['A1',7],['A3',1],['A2',9]])
    loc=uno.createUnoStruct('com.sun.star.lang.Locale');loc.Language='tr';loc.Country='TR'
    f=doc.getNumberFormats();k=f.queryKey('DD.MM.YYYY',loc,False);k=k if k>=0 else f.addNew('DD.MM.YYYY',loc)
    u.getCellRangeByPosition(1,1,1,3).NumberFormat=k
    libs=doc.BasicLibraries
    if not libs.hasByName('Standard'): libs.createLibrary('Standard')
    ana=koy(libs.getByName('Standard'),mod,'RunDusey');out=os.path.join(scr,'d.txt')
    try: doc.getScriptProvider().getScript('vnd.sun.star.script:Standard.'+ana+'.RunDusey?language=Basic&location=document').invoke((out,),(),())
    except Exception as e: print('EXC',str(e)[:600])
    txt=open(out,errors='replace').read() if os.path.exists(out) else 'CIKTI YOK'
    x=[l.split('|') for l in txt.split('\n') if l.startswith('SONUC|')]
    if os.environ.get('AYRINTI'): print(txt)
    ok('BITTI' in txt and len(x)==3,'üç sütun getirildi',txt[:600])
    if len(x)==3:
        ok(re.fullmatch(r'\d{1,2}[./]\d{1,2}[./]\d{2,4}',x[0][2]) is not None,f'getirilen tarih tarih görünüyor ({x[0][2]})',x[0])
        ok(x[1][2].replace(',','.') in ('8','8.0'),f'sayı sütunu sayı kalıyor ({x[1][2]})',x[1]);ok(x[2][2]=='Somun','metin sütunu metin',x[2])
    doc.close(True)
finally:
    try: desk.terminate()
    except Exception: pass
    proc.wait(20)
print('TAMAM' if not bad else f'{bad} HATA');sys.exit(1 if bad else 0)
