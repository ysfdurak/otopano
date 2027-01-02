import uno,subprocess,time,os,pathlib,re,sys,datetime as dt,tempfile
from com.sun.star.beans import PropertyValue
root=pathlib.Path(__file__).resolve().parents[2];repo=root.parent;scr=os.environ.get('SCR') or tempfile.mkdtemp()
sys.path.insert(0,str(root/'test'))
from shake import shake,koy
proc=subprocess.Popen(['soffice','--headless','--norestore','--nologo','--accept=socket,host=localhost,port=2002;urp;'],stdout=subprocess.DEVNULL,stderr=subprocess.DEVNULL)
for i in range(60):
    try:
        local=uno.getComponentContext();res=local.ServiceManager.createInstanceWithContext('com.sun.star.bridge.UnoUrlResolver',local)
        ctx=res.resolve('uno:socket,host=localhost,port=2002;urp;StarOffice.ComponentContext');break
    except Exception: time.sleep(1)
desk=ctx.ServiceManager.createInstanceWithContext('com.sun.star.frame.Desktop',ctx)
code=(root/'dist/Otopano.bas').read_text().replace('\r\n','\n').replace('Attribute VB_Name = "Otopano"\n','')
for n in ['AskCellUI','AskTextUI','AskYesUI','AskThree','ExcelFinds','ScenarioFolder']:
    code=re.sub(r'Private Function %s\('%n,'Private Function %s_P('%n,code)
code=code.replace('Private Sub Oops()','Private Sub Oops_P()').replace('Private Sub RunCommand(','Private Sub RunCommand_P(')
code=code.replace('MsgBox prompt, vbInformation, "Otopano"','Print #1, "SAY: " & Replace(prompt, vbCrLf, " / ")')
code=code.replace('Application.OnUndo','Rem').replace('Application.StatusBar','Rem X').replace('Application.ScreenUpdating','Rem X')
# LibreOffice hata hücresini Range.Value içinde 0 verir (Excel CVErr verir); denetim burada hücrenin yazısından yapılır
assert code.count('If IsError(b(r, c)) Then')==1;code=code.replace('If IsError(b(r, c)) Then','If Left$(ws.Cells(rw(r), cw(c)).Text, 1) = "#" Then')
# Excel yalnız saat biçimli hücreyi Range.Value'da sayı verir (19:15 = 0,80), LibreOffice tarih verir: "Başlangıç saati (ortalama) 0,56"
# kartı bu yüzden yalnız gerçek Excel'de çıkıyordu (24 Aralık 2026)
_a='            data(r, c) = NormCell(arr(r, c))\n'
assert code.count(_a)==1;code=code.replace(_a,'            If VarType(arr(r, c)) = vbDate Then\n                If CDbl(arr(r, c)) < 1 Then arr(r, c) = CDbl(arr(r, c))\n            End If\n'+_a)
t=(root/'test/ar/t.bas').read_text().split('Private Sub Go(')[0]+(root/'test/ar'/'duz.bas').read_text()
if os.environ.get('LXDBG'): t=t.replace('    On Error GoTo Bad\n','    On Error GoTo Bad\n    OtoSetLang "en"\n    Print #1, "LXT|" & LX(TX("Y\\u0131lba\\u015F\\u0131ndan beri")) & "|" & LX("Kaynak: ") & "|" & LX("Ocak")\n',1)
if os.environ.get('OZEN'): t=t.replace('Worksheets("Yönetici özeti")','Worksheets(LX("Yönetici özeti"))')
if os.environ.get('OZEN'): t=t.replace('Public Sub RunOz(ByVal outPath As String)\n','Public Sub RunOz(ByVal outPath As String)\n    OtoSetLang "en"\n',1)
mod='Option VBASupport 1\n'+shake(code,t)+t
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
# T2'nin İngilizce yarısı hiç okunmaz, modüle girmez; sondaki İngilizce bölüm özet yordamları olmadan, iki dilli modülle (modEn) koşar
tEn=re.sub(r'(?ms)^Public Sub RunOz\(.*?^End Sub\n','',t);modEn=re.sub(r'(?ms)^(Private Sub LxLoad\d+\(\)\n).*?^(End Sub)',r'\1\2','Option VBASupport 1\n'+shake(code,tEn)+tEn)
if not any(os.environ.get(x) for x in ('OZEN','LXDBG')): mod=re.sub(r'(\bT2\((?:TX\()?"(?:[^"\n]|"")*"\)?, )"(?:[^"\n]|"")*"\)',r'\1"")',mod)
open(scr+'/ozmod.txt','w').write(mod)
print('metin',sum(len(x) for x in re.findall(r'"[^"\n]*"',mod)))
ser=lambda v:(v.date()-dt.date(1899,12,30)).days
"""Rapor biçimindeki dosyalar gerçek hâliyle (birleşik hücreler dahil) açılır; eklenti düz sayfa kurup özet çıkarır.
Beklenen sayılar html/test/rapor_beklenen.py'den, yani programdan bağımsız gelir."""
import json
B=json.loads(subprocess.check_output([sys.executable,str(repo/'html/test/rapor_beklenen.py')]))
bad=0
def ok(c,t,x=None):
    global bad
    if not c: bad+=1
    print(('ok   ' if c else 'HATA ')+t+('' if c else ' -> '+repr(x)))
B2=json.loads((repo/'html/test/rapor2/beklenen.json').read_text())
T2=[('ay_sayfalari_2026.xlsx',B2['ay']['mart']),('sube_sayfalari.xlsx',None),('iki_tablo.xlsx',4),('yan_yana_tablo.xlsx',7),('sube_bloklari.xlsx',12),('yanlis_toplam.xlsx',None),('satir_toplami_2026.xlsx',None),('para_sutunu.xlsx',None),('para_metin.xlsx',9),('para_bicim.xlsx',9),('haftalar_2026.xlsx',B2['hafta']['son']),('gunler.xlsx',None),('anket.xlsx',240)]
B3=json.loads((repo/'html/test/gercek/beklenen.json').read_text())
T3=[('bolge_iller.xlsx',None),('bolum_toplami.xlsx',None),('yan_not.xlsx',None),('son_ay_bos.xlsx',B3['son']['deger']),('siralama.xlsx',None),('olcut_satirlari.xlsx',None),('abd_aylik.xlsx',B3['abd']['deger']),('satis_fatura.xlsx',None),('stok_saatli.xlsx',B3['saatli']['deger']),('pazarsiz_hafta.xlsx',B3['pazarsiz_hafta']['son_tam']),('hafta_ici.xlsx',B3['hafta_ici']['son_tam']),('yolculuk.xlsx',None),('musteri.xlsx',None),('basliksiz.xlsx',None),('hata_hucresi.xlsx',None),('girintili.xlsx',B3['girintili']['son']),('ogretim_yili.xlsx',B3['ogretim']['son']),('gostergeler.xlsx',B3['gosterge']['Net satış geliri'][1]),('sureler.xlsx',None),('sureler_saat.xlsx',None)]
T=[('genis_aylar.xlsx',B['genis']['ekim']),('iki_baslik.xlsx',B['iki']['son']),('plan_fiili.xlsx',None),('yillar.xlsx',B['yil']['son']),('proje.xlsx',None),('personel.xlsx',None)]+T2+T3
for f,want in T:
    if len(sys.argv)>1 and f not in sys.argv[1:]: continue
    doc=desk.loadComponentFromURL((repo/'html/test'/('gercek' if f in dict(T3) else 'rapor2' if f in dict(T2) else 'rapor')/f).as_uri(),'_blank',0,())
    ilk=doc.Sheets.getByIndex(0);once=[tuple(r) for r in ilk.getCellRangeByPosition(0,0,14,25).getFormulaArray()]
    libs=doc.BasicLibraries
    if not libs.hasByName('Standard'): libs.createLibrary('Standard')
    ana=koy(libs.getByName('Standard'),mod,'RunOz')
    out=os.path.join(scr,'duz.txt')
    if os.path.exists(out): os.remove(out)
    doc.getScriptProvider().getScript('vnd.sun.star.script:Standard.'+ana+'.RunOz?language=Basic&location=document').invoke((out,),(),())
    t=open(out,errors='replace').read() if os.path.exists(out) else 'CIKTI YOK'
    print('=====',f);print('\n'.join(l[:300] for l in t.split('\n') if l.strip()))
    ok('HATA' not in t and 'OOPS' not in t and 'BITTI' in t,f+' hatasız kuruldu')
    ok('DONER|' not in t,f+': Excel\'in sayıya ya da tarihe çevireceği düz metin yazılmıyor',re.findall('DONER.*',t)[:5])
    k=[l.split('|') for l in t.split('\n') if l.startswith('KART|')]
    if want is not None: ok(bool(k) and abs(float(k[0][3].replace(',','.'))-want)<1e-6*abs(want)+1e-6,f+' ana sayı dosyayla aynı',(k[:1],want))
    if f=='proje.xlsx': ok(any('30 gün' in x[1] and float(x[3].replace(',','.'))==B['proje']['yakin'] for x in k),'biten projeler gecikmiş sayılmıyor',k)
    if f=='personel.xlsx': ok(any(x[1].startswith('Yaş') and abs(float(x[3].replace(',','.'))-float(B['per']['yas'].replace(',','.')))<.01 for x in k),'yaş ortalaması',k)
    if f=='plan_fiili.xlsx': ok('Fiili / Plan' in t,'Plan hedef olarak okunuyor')
    has=lambda x:x in t
    num=lambda i:float(k[i][3].replace(',','.')) if len(k)>i else None
    if f=='sube_sayfalari.xlsx': ok(has('Birleşik') and num(1) is not None,'şube sayfaları birleşti',k)
    if f=='iki_tablo.xlsx': ok(num(1)==B2['iki']['adet'],'iki tablo karışmıyor',k)
    if f=='yan_yana_tablo.xlsx': ok(num(1)==B2['yanyana']['adet'],'yan yana iki tablo',k)
    if f=='sube_bloklari.xlsx': ok(num(1)==B2['blok']['koli'] and has('7 toplam satırlardan'),'şube parçaları tek tablo, 7 toplam tutuyor',k)
    if f=='yanlis_toplam.xlsx': ok(has('2 toplam tutmuyor') and has('Fark, 5 numaralı satır') and has('7 numaralı satırdaki sayı metin') and num(1)==B2['yanlis']['satis'],'yanlış toplamlar nedeniyle söyleniyor',k)
    if f=='satir_toplami_2026.xlsx': ok(has('1 toplam tutmuyor') and has('4. satır, Toplam'),'satır toplamı denetleniyor',k)
    if f=='para_sutunu.xlsx': ok('Kasım' in t and num(0)==B2['para']['kasimTL'] and has('Farklı para birimleri'),'yalnız TL toplanıyor',(k,B2['para']))
    if f=='para_metin.xlsx': ok(abs(num(1)-B2['paraMetin']['TL'])<.01,'hücredeki para birimi',k)
    if f=='para_bicim.xlsx': ok(num(1)==B2['paraBicim']['TL'],'biçimdeki para birimi',k)
    if f=='gunler.xlsx': ok(has('30.11.2026') or has('30 Kas'),'gün başlıkları',k)
    if f=='anket.xlsx': ok(abs(num(1)-B2['anket']['ort'])<.001,'anket ortalaması',k)
    if f=='bolge_iller.xlsx': ok(has('BOLGE') or any(float(x[3].replace(',','.'))==B3['bolge']['ozel'] for x in k if x[1]=='Özel'),'bölge satırları iki kez sayılmıyor',(k,B3['bolge']))
    if f=='bolum_toplami.xlsx': ok(num(1)==B3['bolum']['toplam'] and has('Toplam Ana Hat, 6. satır') and has('Fark, 2 numaralı satır'),'atlanan ilk satır bulunuyor',(k,t[-600:]))
    if f=='yan_not.xlsx': ok(num(1)==B3['not']['toplam'],'sağdaki notta geçen total satırı düşürmüyor',(k,B3['not']))
    if f=='abd_aylik.xlsx': ok(has('Eki') or has('Ekim'),'ABD aylık listesinde son ay Ekim, 10 Ocak değil',t[:400])
    if f=='siralama.xlsx': ok('altında' not in t.split('TAB|')[0] and 'Kalem kalem durum' not in t,'sıralama listesi stok sanılmıyor',k)
    if f=='satis_fatura.xlsx': ok('Kalem kalem durum' not in t and 'Rapor tarihi' not in t and 'rapor tarihi' not in t,'fatura satırları durum listesi sanılmıyor',(k,t[:500]))
    if f=='yolculuk.xlsx': ok('tarih: started_at' in t and 'ölçü: fare' in t and 'station|' not in t and 'KART|Saat' not in t and any(l.startswith('HESAP|Yılbaşından beri|') and abs(float(l.split('|')[2])-B3['yolculuk']['toplam'])<.01 for l in t.split('\n')),'istasyon numarası ve günün saati toplanmıyor',(k,t[:500]))
    if f=='musteri.xlsx': ok('Kalem kalem durum' not in t and 'birth_date' not in t and has('risk_score') and 'KART|risk_score|Toplam' not in t and 'KART|BirimFiyat|Toplam' not in t,'müşteri listesi stok sanılmıyor, puan toplanmıyor',(k,t[:600]))
    if f=='olcut_satirlari.xlsx': ok(num(1)==B3['olcut']['toplam'],'ölçüt satırları başlık sanılmıyor',(k,B3['olcut']))
    if f=='basliksiz.xlsx': ok(any(float(x[3].replace(',','.'))==B3['basliksiz']['toplam'] for x in k) and '59' in t and 'KART|5706' not in t,'başlıksız listede ilk satır da sayılıyor',(k,B3['basliksiz']))
    if f=='hata_hucresi.xlsx': ok(any(float(x[3].replace(',','.'))==B3['hata']['toplam'] for x in k) and has('Tutar: 2 h') and has('6, 11'),'hata hücresi toplamdan düşülüp söyleniyor',(k,t[:900]))
    # Tarayıcıdaki dört okuma eklentide de var (24 Aralık 2026)
    kiyas=next((float(l.split('|')[2]) for l in t.split('\n') if l.startswith('HESAP|Kıyas dönemi|') and l.split('|')[2]),None)
    if f=='girintili.xlsx': ok(kiyas==B3['girintili']['onceki'] and 'kırılım: Kalem' in t and 'Emekli ek ödemesi' in t,'girintili adlar tek sütunda',(kiyas,B3['girintili']))
    if f=='ogretim_yili.xlsx': ok(kiyas==B3['ogretim']['onceki'] and 'tarih: Öğretim yılı' in t,'öğretim yılı tarih oluyor',(kiyas,B3['ogretim']))
    if f=='gostergeler.xlsx':
        g=B3['gosterge'];oz=doc.Sheets.getByName('Yönetici özeti')
        satir={oz.getCellByPosition(1,r).String:(oz.getCellByPosition(4,r).Value,oz.getCellByPosition(3,r).Value) for r in range(57,57+len(g))}
        ok(all(k in satir and abs(satir[k][0]-v[0])<1e-9 and abs(satir[k][1]-v[1])<1e-9 for k,v in g.items()),'göstergeler toplanmıyor, hepsi tabloda',(satir,g))
        oz.getCellRangeByName('L5').String='Kâr marjı (%)';doc.calculateAll()
        ok(abs(oz.getCellRangeByName('AB5').Value-g['Kâr marjı (%)'][1])<1e-9,'süzgeçten başka gösterge seçiliyor',oz.getCellRangeByName('AB5').Value)
        ok('Tümü' not in [oz.getCellByPosition(c,r).String for r in range(5,12) for c in range(29,33)],'göstergelerde "Tümü" seçilemiyor')
    if f.startswith('sureler'):
        ok(not any('saati' in x[1] for x in k) and 'kırılım: Hat' in t and '0.8' not in t and any(x[1].startswith(('Mesai','Duruş')) for x in k),f+': günün saati ölçü sanılmıyor',k)  # ana sayı iki süreden biri: adı "süre" diyen öne geçer (26 Aralık 2026)
        ok(any(x[1]=='Yılbaşından beri' and x[2].startswith('Eylül') for x in k),f+': yılbaşından beri, verinin başladığı aydan yazılır',k)
        d=doc.Sheets.getByIndex(1);bas=[d.getCellByPosition(c,0).String for c in range(5)];top={b:sum(d.getCellByPosition(c,r).Value for r in range(1,61) if d.getCellByPosition(0,r).String[3:5] in('10',) or d.getCellByPosition(0,r).Value and dt.date(1899,12,30)+dt.timedelta(days=int(d.getCellByPosition(0,r).Value))>=dt.date(2026,10,1)) for c,b in enumerate(bas) if '(dk)' in b}
        ok(len(top)==2 and abs(top['Duruş süresi (dk)']-B3['sure']['durus_ekim'])<.01 and abs(top['Mesai (dk)']-B3['sure']['mesai_ekim'])<.01 and 'Başlangıç saati' in bas,'süreler dakika, başlangıç saati olduğu gibi',(bas,top,B3['sure']))
    ok(once==[tuple(r) for r in doc.Sheets.getByIndex(0).getCellRangeByPosition(0,0,14,25).getFormulaArray()],f+': kullanıcının sayfası değişmedi')
    doc.close(True)
if len(sys.argv)<2 or 'ingilizce' in sys.argv[1:]:
    doc=desk.loadComponentFromURL('private:factory/scalc','_blank',0,())
    libs=doc.BasicLibraries
    if not libs.hasByName('Standard'): libs.createLibrary('Standard')
    ana=koy(libs.getByName('Standard'),modEn,'RunEn')
    out=os.path.join(scr,'en.txt')
    if os.path.exists(out): os.remove(out)
    doc.getScriptProvider().getScript('vnd.sun.star.script:Standard.'+ana+'.RunEn?language=Basic&location=document').invoke((out,),(),())
    t=open(out,errors='replace').read() if os.path.exists(out) else 'CIKTI YOK'
    print('===== İngilizce seçim araçları');print(t)
    g=lambda s:ser(dt.datetime.strptime(s,'%Y-%m-%d'))
    want=[f"EN|{g(a)}|{g(b)}|{n}" for a,b,n in [('2026-11-02','2026-11-02',1234),('2026-11-25','2026-11-25',12500),('2026-12-03','2026-12-03',850)]]
    ok([l for l in t.split('\n') if l.startswith('EN|')]==want,'ABD ve İngiliz tarih sütunu yan yana, virgüllü binlik',want)
    ok('METIN|1234|1234' in t and '|3|3|.' in t,'metinden sayı ve ay adı İngilizce'); ok('TR|1250|1250' in t and 'dd.mm.yyyy' in t,'Türkçede 1.250 = bin iki yüz elli')
    ok('BITTI' in t and 'HATA' not in t,'hatasız bitti'); doc.close(True)
proc.terminate()
print('TAMAM' if not bad else f'{bad} HATA');sys.exit(1 if bad else 0)
