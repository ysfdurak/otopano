"""Eklentide eşleşme kontrolü: tarih yazımı, baştaki sıfır, şirket eki ve kısaltma (26 Aralık 2026).
Durumlar tarayıcı sürümüyle ortak: html/test/eslesme/durumlar.json (tarayıcı yarısı html/test/eslesme.js).
İkinci bölüm güvenli düzeltmeyi uygular ve hücreye ne yazıldığına bakar.
Çalıştırma: /usr/bin/python3 excel/test/ar/eslesme.py   (LibreOffice ve openpyxl gerekir; PORT ile başka port verilebilir)"""
import uno,subprocess,time,os,pathlib,re,sys,tempfile,json,datetime as dt
from openpyxl import Workbook
root=pathlib.Path(__file__).resolve().parents[2];scr=tempfile.mkdtemp();port=os.environ.get('PORT','2004')
sys.path.insert(0,str(root/'test'))
from shake import shake,koy
D=json.loads((root.parent/'html/test/eslesme/durumlar.json').read_text(encoding='utf-8'))
def hucre(ws,r,c,v):
    if isinstance(v,dict) and 'g' in v: ws.cell(r,c,v['g'])       # Genel biçimli hücrede metin
    elif isinstance(v,dict) and 'm' in v: h=ws.cell(r,c,v['m']);h.number_format='@'   # Metin biçimli hücrede sayı
    elif isinstance(v,dict): h=ws.cell(r,c,dt.datetime.fromisoformat(v['d']));h.number_format='DD.MM.YYYY'
    elif isinstance(v,str): h=ws.cell(r,c,v);h.number_format='@'
    else: ws.cell(r,c,v)
wb=Workbook();wb.remove(wb.active)
for i,d in enumerate(D):
    ws=wb.create_sheet(f'S{i+1}');ws.append(['Anahtar','Liste'])
    for r,v in enumerate(d['anahtar']): hucre(ws,r+2,1,v)
    for r,v in enumerate(d['liste']): hucre(ws,r+2,2,v)
G=[dt.date(2026,8,6),dt.date(2026,1,3),dt.date(2026,12,9),dt.date(2026,3,14),dt.date(2026,7,1)]
kisa=lambda g:f'{g.day}.{g.month}.{g.year}';uzun=lambda g:g.strftime('%d.%m.%Y');ger=lambda g:{'d':g.isoformat()}
U=[('U1',[kisa(g) for g in G],[ger(g) for g in G]),('U2',[ger(g) for g in G],[kisa(g) for g in G]),
   ('U5',['8690696831125 ','8690438248859 '],[8690696831125,8690438248859,8690931427111]),
   ('U3',[4711,90210,668835601],['0000000004711','0000000090210','0000668835601','0000000000007']),('U4',[kisa(g) for g in G],[uzun(g) for g in G])]
for ad,k,l in U:
    ws=wb.create_sheet(ad);ws.append(['Anahtar','Liste'])
    for r,v in enumerate(k): hucre(ws,r+2,1,v)
    for r,v in enumerate(l): hucre(ws,r+2,2,v)
Y=json.loads((root.parent/'html/test/eslesme/yazimlar.json').read_text(encoding='utf-8'))
for i,d in enumerate(Y):
    ws=wb.create_sheet(f'Y{i+1}');ws.append(['Ad','Sıra'])
    for r,v in enumerate(d['girdi']): hucre(ws,r+2,1,v);hucre(ws,r+2,2,r+1)
E=json.loads((root.parent/'html/test/eslesme/eksi_sayi.json').read_text(encoding='utf-8'))
ws=wb.create_sheet('N1');ws.append(['Yazım','Sıra'])
for r,(t,_) in enumerate(E): hucre(ws,r+2,1,t)
S=json.loads((root.parent/'html/test/eslesme/sayi_yazimi.json').read_text(encoding='utf-8'));K=json.loads((root.parent/'html/test/eslesme/kod_sutunu.json').read_text(encoding='utf-8'))
KR=json.loads((root.parent/'html/test/eslesme/karsilastirma.json').read_text(encoding='utf-8'))
ws=wb.create_sheet('N3');ws.append(['Sol','Sağ'])
for a,b_,_ in KR: ws.append([a,b_])
ws=wb.create_sheet('N2');ws.append(['Yazım'])
for r,(t,_) in enumerate(S): hucre(ws,r+2,1,t)
for i,d in enumerate(K):
    ws=wb.create_sheet(f'K{i+1}');ws.append([d['baslik']])
    for r,v in enumerate(d['girdi']): hucre(ws,r+2,1,v)
ws=wb.create_sheet('T1');ws.append(['Anahtar','Liste'])
for r,(k,l) in enumerate([('Ak Gıda Ltd','Ak Gıda'),('Boz Yapı','Boz Yapı A.Ş.'),('28.2','282'),('Can Plastik','Can Plastik San'),('ZZZ','Vida'),('-64','64'),('KIL','KİL'),('KIL Döküm','KİL Döküm Ltd'),('0,75 lt','075 lt'),('10-5','105'),('Akarsu Cam A.Ş.','Akarsu Cam Ltd. Şti.'),('Kar payı','Kâr payı'),('202690161','2026/90161'),('2026.57512','2026/57512')]): hucre(ws,r+2,1,k);hucre(ws,r+2,2,l)
ws=wb.create_sheet('G1');ws.append(['Anahtar','Liste'])
for r,(k,l) in enumerate([(4711,'0000004711'),(90210,'0000090210'),(668835601,'0668835601'),(12,'0000000012')]): hucre(ws,r+2,1,k);hucre(ws,r+2,2,l)
M=json.loads((root.parent/'html/test/eslesme/karisik.json').read_text(encoding='utf-8'))
for i,d in enumerate(M):
    ws=wb.create_sheet(f'M{i+1}');ws.append(['Anahtar','Liste'])
    for r,v in enumerate(d['anahtar']): hucre(ws,r+2,1,v)
    for r,v in enumerate(d['liste']): hucre(ws,r+2,2,v)
ws=wb.create_sheet('Z1');ws.append(['Kod','Karışık','Formül'])
for r,(a,b) in enumerate([({'g':'0012'},{'m':5}),('0045',{'d':'2026-01-13'}),({'g':'13.1.2026'},'metin'),(8690696831125,1234.5678)]): hucre(ws,r+2,1,a);hucre(ws,r+2,2,b)
ws['C2']='=B5*2';ws['C2'].number_format='0.0'
yol=os.path.join(scr,'eslesme.xlsx');wb.save(yol)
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
    print(('ok   ' if c else 'HATA ')+t+('' if c else ' -> '+repr(x)[:600]))
try:
    code=(root/'dist/Otopano.bas').read_text().replace('\r\n','\n').replace('Attribute VB_Name = "Otopano"\n','')
    for n in ['AskCellUI','AskTextUI','AskYesUI','AskThree','ExcelFinds','ScenarioFolder','ReadCellRef','LogBookName','LogCell','BookOf']:
        code=re.sub(r'Private Function %s\('%n,'Private Function %s_P('%n,code)
    code=code.replace('Private Sub PutCell(','Private Sub PutCell_P(').replace('Private Sub Oops()','Private Sub Oops_P()').replace('Private Sub RunCommand(','Private Sub RunCommand_P(')
    code=code.replace('MsgBox prompt, vbInformation, "Otopano"','Print #1, "SAY: " & Replace(prompt, vbCrLf, " / ")')
    # LibreOffice'te Worksheet.Parent.Name yok; tek kitapla denendiği için sabit yazılır
    code=code.replace('rng.Worksheet.Parent.Name','"x"')
    code=code.replace('Application.OnUndo','Rem').replace('Application.StatusBar','Rem X').replace('Application.ScreenUpdating','Rem X')
    t=(root/'test/ar/t.bas').read_text().split('Private Sub Go(')[0]+(root/'test/ar/eslesme.bas').read_text()
    mod='Option VBASupport 1\n'+shake(code,t)+t
    # İngilizce deneme: sözlükten yalnız eşleşme açıklamaları (modül metni sınırı)
    kal=json.loads((root/'i18n/wrap.json').read_text(encoding='utf-8'));kal={re.escape(x.strip()) for x in kal if 'kontrol et' in x or 'başka değer olabilir' in x}
    acik=lambda l:re.sub(r'\\u([0-9A-F]{4})',lambda m:chr(int(m[1],16)),l)
    ek=[l for l in re.findall(r'(?m)^    LxAdd .*$',code) if re.search('"(?:'+'|'.join(kal)+')"',acik(l))];assert len(ek)>8
    modEn=mod.replace('Private Sub LxLoad1()\n','Private Sub LxLoad1()\n'+'\n'.join(ek)+'\n').replace('If mLang = 0 Then','mLang = 2: If mLang = 0 Then')
    mod=re.sub(r'(?ms)^(Private Sub LxLoad\d+\(\)\n).*?^(End Sub)',r'\1\2',mod)
    def kos(sub,mod=mod):
        doc=desk.loadComponentFromURL(pathlib.Path(yol).as_uri(),'_blank',0,())
        libs=doc.BasicLibraries
        if not libs.hasByName('Standard'): libs.createLibrary('Standard')
        ana=koy(libs.getByName('Standard'),mod,sub);out=os.path.join(scr,sub+'.txt')
        try: doc.getScriptProvider().getScript(f'vnd.sun.star.script:Standard.{ana}.{sub}?language=Basic&location=document').invoke((out,),(),())
        except Exception as e: print('EXC',str(e)[:600])
        txt=open(out,errors='replace').read() if os.path.exists(out) else 'CIKTI YOK'
        doc.close(True)
        if os.environ.get('AYRINTI'): print(txt)
        return txt
    txt=kos('RunEsl');ok('BITTI' in txt,'teşhis bitti',txt[-400:])
    blok={};cur=None
    for l in txt.split('\n'):
        p=l.split('|')
        if p[0]=='DURUM': cur=blok.setdefault(p[1],[])
        elif p[0]=='ESL' and cur is not None: cur.append(p)
    for i,d in enumerate(D):
        r=blok.get(f'S{i+1}',[]);by={x[1]:x for x in r}
        yanlis=[(k,l,by.get(k)) for k,l in d['cift'] if not by.get(k) or by[k][2]!=d['neden'] or by[k][3]!=l or (by[k][4]=='1')!=d['guvenli'] or by[k][5]!=d['taraf'] or (d.get('ayrinti') and by[k][6]!=d['ayrinti'])]
        yok=[(k,by.get(k)) for k in d['yok'] if not by.get(k) or by[k][2]!='Listede yok']
        ok(not yanlis and not yok and len(r)==len(d['cift'])+len(d['yok']),f"{d['ad']}: {len(d['cift'])+len(d['yok'])} anahtar",dict(yanlis=yanlis[:3],yok=yok[:3],sayi=len(r)))
    txt=kos('RunUygula');ok('BITTI' in txt and 'OOPS' not in txt,'düzeltme bitti',txt[-600:])
    blok={};cur=None
    for l in txt.split('\n'):
        p=l.split('|')
        if p[0]=='DURUM': cur=blok.setdefault(p[1],dict(A=[],B=[],say=[]))
        elif p[0]=='HUCRE' and cur is not None: cur[p[1]].append((p[2],p[3]))
        elif l.startswith('SAY: ') and cur is not None: cur['say'].append(l)
        elif p[0]=='BICIM' and cur is not None: cur.setdefault('bicim',[]).append(p[1])
    tar=[uzun(g) for g in G];trh=lambda x:re.sub(r'\b(\d)\b',r'0\1',x.replace('/','.'))
    for ad,sut,ne in (('U1','A','tablodaki metin tarih gerçek tarihe döndü'),('U2','B','listedeki metin tarih gerçek tarihe döndü')):
        b=blok.get(ad,dict(A=[],B=[],say=[]))
        ok(len(b[sut])==5 and all(v=='7' for v,_ in b[sut]) and [trh(x) for _,x in b[sut]]==tar and any('5 hücre düzeltildi. Tüm satırlar eşleşti' in s for s in b['say']),f'{ad}: {ne}, kalan yok',b)
    b=blok.get('U3',dict(A=[],B=[],say=[]))
    ok([x for _,x in b['A']]==['0000000004711','0000000090210','0000668835601'] and all(v=='8' for v,_ in b['A']) and any('3 hücre düzeltildi. Tüm satırlar eşleşti' in s for s in b['say']),'U3: sayı, listedeki sıfırlı metne döndü, kalan yok',b)
    b=blok.get('U5',dict(A=[],B=[],say=[]))
    ok([x for _,x in b['A']]==['8690696831125','8690438248859'] and all(v=='5' for v,_ in b['A']) and b.get('bicim')==['0','0'],'U5: sayıya dönen 13 haneli barkod bütün haneleriyle görünüyor (8,69E+12 değil)',b)
    b=blok.get('U4',dict(A=[],B=[],say=[]))
    ok([x for _,x in b['A']]==tar and all(v=='8' for v,_ in b['A']) and any('Tüm satırlar eşleşti' in s for s in b['say']),'U4: kısa yazılmış tarih listedeki yazıma döndü, kalan yok',b)
    # Karışık tür (28 Aralık 2026): düzeltme şu an eşleşen satırı bozmaz; geri alma türü, değeri ve biçimi birebir döndürür
    def karisik(txt):
        B={};cur=None
        for l in txt.split('\n'):
            p=l.split('|')
            if p[0]=='DURUM': cur=B.setdefault(p[1],dict(ONCE=[],SONRA=[],GERI=[],LOG=[]))
            elif cur is not None and p[0] in cur: cur[p[0]].append(p[1:])
        return B
    es=lambda L:(lambda lst:[(t!='s',v.lower()) in lst for s,t,v,f in L if s=='A'])({(t!='s',v.lower()) for s,t,v,f in L if s=='B'})
    tur=lambda L,s:''.join(x[1] for x in L if x[0]==s)
    txt=kos('RunKarisik');ok('BITTI' in txt and 'OOPS' not in txt,'karışık tür bitti',txt[-600:]);blok=karisik(txt)
    for i,d in enumerate(M):
        b=blok.get(f'M{i+1}',dict(ONCE=[],SONRA=[],GERI=[],LOG=[]));o,s2=es(b['ONCE']),es(b['SONRA'])
        ok(sum(o)==d['once'] and sum(s2)==d['sonra'] and not any(x and not y for x,y in zip(o,s2)),f"karışık · {d['ad']}: {d['once']} → {d['sonra']} satır eşleşiyor, eşleşen satır bozulmadı",b)
        ok(tur(b['SONRA'],'A')==d['tabloTur'] and tur(b['SONRA'],'B')==d['listeTur'] and all(x[0].startswith('A' if d['taraf']=='tablo' else 'B') for x in b['LOG']),'karışık · düzelen taraf ve türler',b)
        ok(b['ONCE'] and b['GERI']==b['ONCE'],f"karışık · {'Ctrl+Z' if i%2==0 else 'Eslesme_Degisenler'}: tür, değer ve biçim birebir döndü",[x for x in zip(b['ONCE'],b['GERI']) if x[0]!=x[1]])
        ok(b['LOG'] and all(x[3]=='Geri alındı' and '#' not in x[2] for x in b['LOG']),'karışık · değişenler sayfası: yeni değer okunuyor, durum Geri alındı',b['LOG'])
    # Koruma çalışıyor mu: eski yazma sırası (biçimi kurmadan .Formula) bu sınamada kırmızı olmalı
    m2=re.sub(r'(?ms)^(Private Sub RestoreCell\([^\n]*\n).*?^(End Sub)',r'\1PutCell cellX, CStr(oldV), True\n\2',mod);assert m2!=mod
    b=karisik(kos('RunKarisik',m2));ok(b.get('M2') and b['M1']['GERI']!=b['M1']['ONCE'],'eski geri alma yöntemi yakalanıyor (sayı metne dönmüyor)',b.get('M1'))
    txt=kos('RunAlan');ok('BITTI' in txt,'alan geri alma bitti',txt[-600:]);L=[l.split('|') for l in txt.split('\n')]
    a,b=[[p[1:] for p in L if p[0]==e] for e in ('ONCE','GERI')];fr=[p for p in L if p[0]=='FORMUL']
    ok(a and a==b and len(fr)==2 and fr[0]==fr[1],'Otoformül geri alması: sıfırlı metin, Metin biçimli sayı, tarih ve formül birebir döndü',(a,b,fr))
    ok(["KORU","'0123",'','5',"'0012"]==next((p for p in L if p[0]=='KORU'),None) or ["KORU","'0123",'','2',"'0012"]==next((p for p in L if p[0]=='KORU'),None),'değere çevirme ve aşağı doldurma metni metin bırakıyor',[p for p in L if p[0]=='KORU'])
    # Değişenler listesi ve satır satır geri alma
    txt=kos('RunGeriAl');ok('BITTI' in txt and 'OOPS' not in txt,'geri alma bitti',txt[-600:])
    L=[l.split('|') for l in txt.split('\n')];log=[p for p in L if p[0]=='LOG'];tek=[p for p in L if p[0]=='TEK'];son=[p for p in L if p[0]=='SON'];d2=[p[1] for p in L if p[0]=='DURUM2'];say=[l for l in txt.split('\n') if l.startswith('SAY: ')]
    ok(len(log)==4 and log[0][1:]==['G1','A2','4711','0000004711','Baştaki sıfır eksik','Hayır'],'değişenler sayfası: dört hücre, eski ve yeni değer, neden',log)
    ok(len(tek)==1 and tek[0][1:]==['5','4711','8','0000090210','Geri alındı'],'Geri al = Evet olan tek satır eski sayıya döndü, öteki satır yerinde',tek)
    ok([p[1:] for p in son]==[['5','4711'],['8','ELLE'],['5','668835601'],['5','12']] and d2==['Geri alındı','Hücre sonradan değişmiş, dokunulmadı','Geri alındı','Geri alındı'],'kalanlar toplu geri alındı; sonradan elle değişen hücreye dokunulmadı',dict(son=son,durum=d2))
    ok(any('2 hücre eski değerine döndü. 1 hücre düzeltmeden sonra değiştiği için dokunulmadı' in s for s in say),'geri alma iletisi sayıları söylüyor',say)
    # Okurken tek yazıma inen değerler (tarayıcıyla ortak dosya) ve türe göre toplu onay
    txt=kos('RunYazim');ok('BITTI' in txt and 'OOPS' not in txt,'yazım birleştirme bitti',txt[-600:])
    for i,d in enumerate(Y):
        r=[l.split('|',2)[2] for l in txt.split('\n') if l.startswith(f'YAZ|Y{i+1}|')]
        ok(r==d['beklenen'],'okurken yazım: '+d['ad'],r)
    N=[l.split('|')[2] for l in txt.split('\n') if l.startswith('SAYI|')]
    ok(N==[('' if v is None else f'{v:g}' if abs(v)<1e6 else str(v)) for _,v in E],'eksi sayının yazımları',list(zip(E,N)))
    # Noktalı kod sütunu ve sayı yazımları (tarayıcıyla ortak iki dosya)
    txt=kos('RunKod');ok('BITTI' in txt and 'OOPS' not in txt,'noktalı sütunlar bitti',txt[-600:])
    L=[l.split('|') for l in txt.split('\n')];Z=[p[1] for p in L if p[0]=='YZ'];say=lambda x:None if x=='' else float(x)
    ok(len(Z)==len(S) and all(say(z)==(None if v is None else float(v)) for z,(_,v) in zip(Z,S)),f'sayı yazımı: {len(S)} yazım, binliğe uymayan sayı değil',[(t,v,z) for z,(t,v) in zip(Z,S) if say(z)!=v])
    k3=[p[1] for p in L if p[0]=='KRS'];kb=[''.join(str(int(x)) for x in (e,not e,not e and a<b_,not e and a>b_,e)) for a,b_,e in KR]
    ok(k3==kb,'süzgeç karşılaştırması 15 hane, web ile aynı',[x for x in zip(KR,k3,kb) if x[1]!=x[2]] or k3)
    for i,d in enumerate(K):
        o=next((p for p in L if p[:2]==['KOL',f'K{i+1}']),None);v=[p[2] for p in L if p[:2]==['DEG',f'K{i+1}']]
        ok(['USL',f'K{i+1}','1' if any('E' in x.upper() for x in d['girdi']) and all(re.fullmatch(r'\d+([eE]\d+)?',x) for x in d['girdi'] if re.fullmatch(r'[\d.,eE+-]+',x)) else '0'] in [p[:3] for p in L],'sayıya çevir 10E4 gibi koda dokunmaz: '+d['ad'])
        dog=o and o[2]=={'id':'Kimlik','number':'Sayı','date':'Tarih','category':'Kategori'}[d['tur']] and o[3]==str(d['okunamayan']) and (f" {d['not']} okundu" in o[5] if d['not'] else o[5]=='')
        dog=dog and (o[6]=='1')==d.get('ekran',False)
        dog=dog and (v==d['girdi'] if d['tur'] in('id','category') else [say(x) for x in v]==[None if x is None else float(x) for x in d['deger']] if 'deger' in d else True)
        ok(dog and (o[4]==''.join(f',{r+1}' for r,x in enumerate(d.get('deger',[])) if x is None)),'noktalı sütun: '+d['ad'],(o,v))
    txt=kos('RunToplu');ok('BITTI' in txt and 'OOPS' not in txt,'toplu onay bitti',txt[-600:])
    r=[l.split('|')[1] for l in txt.split('\n') if l.startswith('TOP|')];g=[l.split('|')[1:] for l in txt.split('\n') if l.startswith('GRP|')]
    ok(g and g[0]==['Ek veya kısaltma farkı','3','3','Hayır'] and len(g)==2 and ['Noktalama farkı','2','2','Hayır'] in g,'raporda aynı türden onaylar tek satır; şirket türü, ayrılma yeri, eksi, ondalık, harf ve şapka toplu onaya girmiyor',g)
    ok(r==['Ak Gıda','Boz Yapı A.Ş.','28.2','Can Plastik San','ZZZ','-64','KIL','KIL Döküm','0,75 lt','10-5','Akarsu Cam A.Ş.','Kar payı','202690161','2026.57512'],'toplu Evet yalnız kendi türünü düzeltiyor',r)
    # İngilizce arayüzde açıklamalar İngilizce yazılır; toplu onayın ayrımı yine aynı olmalı
    txt=kos('RunToplu',modEn);ok('BITTI' in txt and 'OOPS' not in txt,'İngilizce arayüz: toplu onay bitti',txt[-600:])
    g2=[l.split('|')[1:] for l in txt.split('\n') if l.startswith('GRP|')]
    ok([x[1:3] for x in g2]==[x[1:3] for x in g] and 'ACK|The minus' not in txt and 'ACK|The letters and digits of the code' in txt,'İngilizce arayüzde toplu onay satırları Türkçedekiyle aynı',txt[:900])
finally:
    try: desk.terminate()
    except Exception: pass
    proc.terminate()
print(f'{bad} HATA' if bad else 'TAMAM');sys.exit(1 if bad else 0)
