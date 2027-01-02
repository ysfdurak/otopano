import uno,subprocess,time,os,pathlib,re,sys,tempfile,datetime as dt,pandas as pd
from com.sun.star.beans import PropertyValue
root=pathlib.Path(__file__).resolve().parents[2];scr=os.environ.get('SCR') or tempfile.mkdtemp()
sys.path.insert(0,str(root/'test'))
from shake import shake,bol
# Kendi profili ve boş bir port: açık bir LibreOffice ya da aynı anda koşan başka deneme karışmaz
import socket as _so
with _so.socket() as _s: _s.bind(('127.0.0.1',0));PORT=_s.getsockname()[1]
proc=subprocess.Popen(['soffice','-env:UserInstallation=file://'+scr+'/loprof','--headless','--norestore','--nologo',f'--accept=socket,host=localhost,port={PORT};urp;'],stdout=subprocess.DEVNULL,stderr=subprocess.DEVNULL)
import atexit;atexit.register(proc.terminate)   # deneme hata verip kesilse de LibreOffice açık kalmasın
for i in range(60):
    try:
        local=uno.getComponentContext();res=local.ServiceManager.createInstanceWithContext('com.sun.star.bridge.UnoUrlResolver',local)
        ctx=res.resolve(f'uno:socket,host=localhost,port={PORT};urp;StarOffice.ComponentContext');break
    except Exception: time.sleep(1)
desk=ctx.ServiceManager.createInstanceWithContext('com.sun.star.frame.Desktop',ctx)
code=(root/'dist/Otopano.bas').read_text().replace('\r\n','\n').replace('Attribute VB_Name = "Otopano"\n','')
for n in ['AskCellUI','AskTextUI','AskYesUI','AskThree','ExcelFinds','ScenarioFolder']:
    code=re.sub(r'Private Function %s\('%n,'Private Function %s_P('%n,code)
code=code.replace('Private Sub Oops()','Private Sub Oops_P()').replace('Private Sub RunCommand(','Private Sub RunCommand_P(')
code=code.replace('MsgBox prompt, vbInformation, "Otopano"','Print #1, "SAY: " & Replace(prompt, vbCrLf, " / ")')
# LibreOffice'te Worksheet.Parent boş döner (Excel'de çalışma kitabıdır); sayfanın temiz kopyasını kuran adım burada hiç sınanmıyordu (1 Ocak 2027)
code=code.replace('ws.Parent.Worksheets','ActiveWorkbook.Worksheets').replace('mPWs.Parent.Worksheets','ActiveWorkbook.Worksheets').replace('In anySheet.Parent.Worksheets','In ActiveWorkbook.Worksheets').replace('DzSheetName(ws.Parent,','DzSheetName(ActiveWorkbook,')
code=code.replace('Application.OnUndo','Rem').replace('Application.StatusBar','Rem X').replace('Application.ScreenUpdating','Rem X')
t=(root/'test/ar/t.bas').read_text().split('Private Sub Go(')[0]+(root/'test/ar'/os.environ.get('OZBAS','oz.bas')).read_text()
if os.environ.get('LXDBG'): t=t.replace('    On Error GoTo Bad\n','    On Error GoTo Bad\n    OtoSetLang "en"\n    Print #1, "LXT|" & LX(TX("Y\\u0131lba\\u015F\\u0131ndan beri")) & "|" & LX("Kaynak: ") & "|" & LX("Ocak")\n',1)
if os.environ.get('OZEN'): t=t.replace('Worksheets("Yönetici özeti")','Worksheets(LX("Yönetici özeti"))')
if os.environ.get('OZEN'): t=t.replace('Public Sub RunOz(ByVal outPath As String)\n','Public Sub RunOz(ByVal outPath As String)\n    OtoSetLang "en"\n',1)
mod='Option VBASupport 1\n'+shake(code,t)+t
# Worksheet.Evaluate LibreOffice'te yok: aynı formül boş bir hücrede hesaplanır
mod=mod.replace('    TamHes = ws.Evaluate(f)\n','    ws.Range("IV1").Formula = "=" & f\n    TamHes = ws.Range("IV1").Value\n    ws.Range("IV1").Clear\n')
# OZDEGIS: koşuya özel bozma ("eski=>yeni", birden çoksa || ile)
for _n in [x for x in os.environ.get('OZDEGIS','').split('||') if x]:
    _a,_b=_n.split('=>');assert _a in mod,_a;mod=mod.replace(_a,_b)
# OZSAY: Excel'in COUNTIFS'i. LibreOffice 012 ile 12'yi ayırdığı için karışan etiket denemede görünmez; sayıları sumifs_benzet.py (--say) Excel kuralıyla hazırlar
if os.environ.get('OZSAY') and 'Private Function TamSay(' in mod:
    mod=mod.replace('Private Function TamSay(','Private Function TamSay_P(')+'''
Private Function TamSay(ByVal c As Long, ByVal k1 As String, ByVal k2 As String, ByVal f As String) As Long
    Dim s As String, n As Long, k As Long, p As Variant
    If mSayM Is Nothing Then
        Set mSayM = NewSet()
        ReDim mSayV(1 To 200000)
        Open "%s" For Input As #9
        Do While Not Eof(9)
            Line Input #9, s
            p = Split(s, Chr$(9))
            n = n + 1
            mSayV(n) = CLng(p(1))
            IndexPut mSayM, p(0), n
        Loop
        Close #9
    End If
    k = IndexGet(mSayM, mPNames(c) & "|" & k1 & "|" & k2)
    If k = 0 Then
        Print #1, "SAYIYOK|" & mPNames(c) & "|" & k1 & "|" & k2
        TamSay = -1
    Else
        TamSay = mSayV(k)
    End If
End Function
'''%os.environ['OZSAY']
    mod=mod.replace('Option VBASupport 1\n','Option VBASupport 1\nPrivate mSayM As Object\nPrivate mSayV() As Long\n',1)
for _n in [x for x in os.environ.get('DROP','').split(',') if x]:
    mod=re.sub(r'(?ms)^(?:Public |Private )(?:Sub|Function) %s\b.*?^End (?:Sub|Function)\n'%_n,'',mod)
for _d in [x for x in os.environ.get('DROPDECL','').split(',') if x]:
    mod='\n'.join(l for l in mod.split('\n') if not l.startswith('Private '+_d+' ') and not l.startswith('Private '+_d+'('))
if os.environ.get('NODECL'):
    mod='\n'.join(l for l in mod.split('\n') if not re.match(r'Private (Const OZW_|o[A-Z]\w* |oDims|oExtra|mOS |mOzAlertRow)',l))
if os.environ.get('MINI'): mod=mod.split('Public Sub RunOz(')[0]+'Public Sub RunOz(ByVal outPath As String)\n Open outPath For Output As #1\n Print #1, "MINI"\n Close #1\nEnd Sub\n'
if os.environ.get('OZEN'):
    body=re.sub(r'(?ms)^Private Sub LxLoad\d+\(\)\n.*?^End Sub\n','',mod)
    keep=lambda l:(lambda m:bool(m) and (m.group(1).strip() in body))(re.match(r'\s*LxAdd (?:TX\()?"([^"]*)"',l))
    mod='\n'.join(l for l in mod.split('\n') if not l.lstrip().startswith('LxAdd ') or keep(l))
else: mod=re.sub(r'(?ms)^(Private Sub LxLoad\d+\(\)\n).*?^(End Sub)',r'\1\2',mod)
# LibreOffice bir modülde yaklaşık 64 bin karakter ad ve metin tutar; aşınca dosyaların birinde çöküyor (27 Aralık 2026). Türkçe denemede
# T2'nin İngilizce yarısı hiç okunmaz, modüle girmez
if not any(os.environ.get(x) for x in ('OZEN','LXDBG')): mod=re.sub(r'(\bT2\((?:TX\()?"(?:[^"\n]|"")*"\)?, )"(?:[^"\n]|"")*"\)',r'\1"")',mod)
open(scr+'/ozmod.txt','w').write(mod)
print('metin',sum(len(x) for x in re.findall(r'"[^"\n]*"',mod)))
ser=lambda v:(v.date()-dt.date(1899,12,30)).days
files=sys.argv[1:] or ['1_satis.csv','2_toplama.csv','3_stok.xlsx','4_stok_haftalik.csv','5_ik.csv','6_kisa_donem.csv']
for f in files:
    p=str(root.parent/'html/test/oz')+'/'+f
    d=pd.read_excel(p,dtype={'Raf':object,**{f'Raf{i}':object for i in range(999)}}) if f.endswith('xlsx') else pd.read_csv(p,sep=';',dtype=str)
    datecols=[]
    for c in d.columns:
        isS=d[c].dtype==object or str(d[c].dtype) in ('str','string')
        if isS and d[c].dropna().astype(str).str.match(r'^\d\d\.\d\d\.\d{4}$').all() and d[c].notna().any():
            d[c]=pd.to_datetime(d[c],dayfirst=True);datecols.append(c)
        elif str(d[c].dtype).startswith('datetime'): datecols.append(c)
        elif c.startswith('Raf') and f.endswith('xlsx'): pass   # Excel dosyasında hücre türü bellidir: metin 012 metin, sayı 12 sayı kalır
        elif isS and d[c].dropna().astype(str).str.fullmatch(r' *\d+[eE]\d+ *').any(): pass   # 10E4 raf kodu Excel'de metin hücresidir
        elif isS:
            try: d[c]=pd.to_numeric(d[c])
            except Exception:
                # Tek tük yazı bulunan sayı sütunu Excel'de sayı + yazı olarak durur; bütün sütun metin yazılırsa hata görünmez
                num=pd.to_numeric(d[c],errors='coerce')
                if num.notna().sum()>=len(d)*.85: d[c]=[x if x==x else y for x,y in zip(num,d[c])]
    hid=PropertyValue();hid.Name='Hidden';hid.Value=False
    doc=desk.loadComponentFromURL('private:factory/scalc','_blank',0,(hid,))
    doc.IgnoreCase=True   # Excel'de = büyük küçük harf ayırmaz
    sh=doc.Sheets.getByIndex(0);sh.Name='Veri'
    def cv(v):
        if v is None or (isinstance(v,float) and v!=v) or v is pd.NaT: return ''
        if isinstance(v,(pd.Timestamp,dt.datetime)): return ser(v)+(v.hour*60+v.minute)/1440
        if isinstance(v,str): return v
        return float(v)
    rows=[tuple(d.columns)]+[tuple(cv(v) for v in r) for r in d.itertuples(index=False)]
    sh.getCellRangeByPosition(0,0,len(d.columns)-1,len(d)).setDataArray(tuple(rows))
    sh.getCellRangeByPosition(0,0,len(d.columns)-1,len(d)).NumberFormat=0   # LibreOffice sayıya benzeyen yazıya kendi "@" biçimini verir; Excel'de başka programdan gelen hücre Genel'dir ve yazılan "1E5" 100000 olur
    for j,c in enumerate(d.columns):   # mantıksal ve hata hücreleri ancak formülle yazılır
        if d[c].dtype==object:
            for k,v in enumerate(d[c]):
                if isinstance(v,bool) or isinstance(v,str) and v=='#HATA': sh.getCellByPosition(j,k+1).setFormula('=NA()' if v=='#HATA' else '=TRUE()' if v else '=FALSE()')
    nf=doc.NumberFormats;loc=uno.createUnoStruct('com.sun.star.lang.Locale','tr','TR','');fk=nf.queryKey('DD.MM.YYYY',loc,False)
    if fk<0: fk=nf.addNew('DD.MM.YYYY',loc)
    for c in datecols:
        j=list(d.columns).index(c);sh.getCellRangeByPosition(j,1,j,len(d)).NumberFormat=fk
    for j,c in enumerate(d.columns):   # kod sütununa karışmış tarih hücreleri
        if c not in datecols:
            for k,v in enumerate(d[c]):
                if isinstance(v,dt.datetime): sh.getCellByPosition(j,k+1).NumberFormat=fk
    libs=doc.BasicLibraries
    if not libs.hasByName('Standard'): libs.createLibrary('Standard')
    # Ad ve metin havuzu dolunca LibreOffice sessizce yanlış çalışır: büyük sınama modüllere bölünür
    parca=bol(mod) if os.environ.get('OZBAS')in('tam.bas','esit.bas') else [mod]
    for i,x in enumerate(parca): libs.getByName('Standard').insertByName('Of%d'%i if len(parca)>1 else 'Of',x)
    ana='Of' if len(parca)==1 else next('Of%d'%i for i,x in enumerate(parca) if 'Public Sub RunOz(' in x)
    out=os.path.join(scr,'oz.txt')
    if os.path.exists(out): os.remove(out)
    doc.getScriptProvider().getScript('vnd.sun.star.script:Standard.%s.RunOz?language=Basic&location=document'%ana).invoke((out,),(),())
    print('=====',f)
    print(open(out,errors='replace').read() if os.path.exists(out) else 'CIKTI YOK')
    # Temiz kopyada sayıya dönmüş kod: kaynakta yazı olan sütunda sayı hücresi kaldıysa adresi yazılır
    t=next((n for n in doc.Sheets.ElementNames if n.endswith('(temiz)')),None)
    if t:
        say=[(d.columns[j],k+1) for j,c in enumerate(d.columns) for k,(a,b) in enumerate(zip(doc.Sheets.getByName(t).getCellRangeByPosition(j,1,j,len(d)).getDataArray(),d[c])) if isinstance(b,str) and isinstance(a[0],float)]
        print('TEMIZ_SAYI|%d|%s'%(len(say),say[:3]))
    # OZKAYIT: özet kurulmuş kitabı xlsx yazar (formülleri excel/test/sumifs_benzet.py denetler)
    if os.environ.get('OZKAYIT'):
        fl=PropertyValue();fl.Name='FilterName';fl.Value='Calc MS Excel 2007 XML';doc.storeToURL('file://'+os.environ['OZKAYIT'],(fl,))
    doc.close(True)
proc.terminate()
