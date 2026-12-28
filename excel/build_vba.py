"""Otopano.vba -> ASCII VBA. Turkce metinler TX("\\uXXXX") olur, yorumlar sadelesir."""
import re,sys,pathlib,unicodedata
TR=str.maketrans('çğıöşüÇĞİÖŞÜ—–→','cgiosuCGIOSU---')
def ascii_comment(c): return c.translate(TR).encode('ascii','ignore').decode()
import json
_W=pathlib.Path(__file__).parent/'i18n'/'wrap.json'
WRAP=set()
def load_wrap():
    global WRAP
    if _W.exists():
        w=json.loads(_W.read_text(encoding='utf-8'))
        WRAP=set(w)|{x.replace('Otoformül','Otopano') for x in w}
def conv_line(line,wrap=True):
    out=[];i=0;n=len(line)
    while i<n:
        ch=line[i]
        if ch=='"':
            j=i+1
            while j<n:
                if line[j]=='"':
                    if j+1<n and line[j+1]=='"': j+=2; continue
                    break
                j+=1
            lit=line[i+1:j]
            if all(ord(c)<128 for c in lit): o='"'+lit+'"'
            else:
                esc=''.join(c if ord(c)<128 else '\\u%04X'%ord(c) for c in lit)
                o='TX("'+esc+'")'
            if wrap and lit.replace('""','"') in WRAP: o='LX('+o+')'
            out.append(o)
            i=j+1
        elif ch=="'":
            out.append(ascii_comment(line[i:])); break
        else:
            out.append(ch); i+=1
    r=''.join(out)
    if any(ord(c)>127 for c in r): raise SystemExit('non-ascii left: '+r)
    return r
def build(ribbon=True):
    src=pathlib.Path('src/Otopano.vba').read_text(encoding='utf-8').splitlines()
    res=[conv_line(l) for l in src]
    txt='\r\n'.join(res)+'\r\n'
    if not ribbon: txt=txt.replace('Private Const HAS_RIBBON As Boolean = True','Private Const HAS_RIBBON As Boolean = False')
    return txt
def build_named(name):
    src=pathlib.Path(f'src/{name}.vba').read_text(encoding='utf-8').splitlines()
    return '\r\n'.join(conv_line(l) for l in src)+'\r\n'

# Excel modül metnini 4 KB parçalar halinde sıkıştırır; sıkışmayan (rastgele görünen) bir parçayı
# bozuk yazar ve eklenti Excel yeniden açılınca yüklenmez. Uzun veri satırları kısa eklemelere bölünür:
# tekrarlanan "s = s & " önekleri her parçayı sıkışık tutar (denetim: test/ovba_parca.py).
LONG=re.compile(r'^(\s*)(\w+) = \2 & (TX\()?"(.*)"(\))?$')
def chunk_safe(text,width=80):
    out=[]
    for ln in text.split('\r\n'):
        m=LONG.match(ln)
        if m and len(ln)>200 and bool(m[3])==bool(m[5]) and '"' not in m[4].replace('""',''):
            ind,var,tx,lit=m[1],m[2],m[3],m[4]
            toks=re.findall(r'\\u[0-9A-Fa-f]{4}|.',lit) if tx else re.findall(r'""|.',lit)
            cur=''
            for t in toks:
                cur+=t
                if len(cur)>=width:
                    out.append(f'{ind}{var} = {var} & '+(f'TX("{cur}")' if tx else f'"{cur}"'));cur=''
            if cur: out.append(f'{ind}{var} = {var} & '+(f'TX("{cur}")' if tx else f'"{cur}"'))
        else: out.append(ln)
    return '\r\n'.join(out)

PROC=re.compile(r'^(?:Public |Private )?(?:Sub|Function) (\w+)')
def split(txt):
    """Bildirimler ve yordamlar; yordamın hemen üstündeki yorumlar yordama aittir."""
    lines=txt.split('\r\n');i=0
    while i<len(lines) and not PROC.match(lines[i]): i+=1
    j=i
    while j>0 and lines[j-1].startswith("'"): j-=1
    decl=lines[:j];procs=[];cur=lines[j:i];k=i
    while k<len(lines):
        l=lines[k];m=PROC.match(l)
        if m:
            body=cur+[l];k+=1
            while not re.match(r'End (Sub|Function)',lines[k]): body.append(lines[k]);k+=1
            body.append(lines[k]);k+=1
            procs.append((m[1],body));cur=[]
        else:
            cur.append(l);k+=1
    return decl,procs,cur
def merged():
    a=build(False)
    src=pathlib.Path('src/Otoformul.vba').read_text(encoding='utf-8').replace('Otoformül','Otopano')
    c=[conv_line(l) for l in src.splitlines()]
    b='\r\n'.join(c)+'\r\n'
    d1,p1,_=split(a);d2,p2,_=split(b)
    src3=pathlib.Path('src/Otoarac.vba').read_text(encoding='utf-8').replace('Otoformül','Otopano')
    d4,p4,_=split('\r\n'.join(conv_line(l) for l in src3.splitlines())+'\r\n')
    d4=[l for l in d4 if not l.startswith('Attribute') and not l.startswith('Option Explicit')]
    def _load(*names):
        txt='\n'.join(pathlib.Path('src/%s.vba'%n).read_text(encoding='utf-8') for n in names).replace('Otoformül','Otopano')
        d,pr,_=split('\r\n'.join(conv_line(l,not any(x.startswith('Otodil') or x=='Otoarsiv' for x in names)) for l in txt.splitlines())+'\r\n')
        return [l for l in d if not l.startswith('Attribute') and not l.startswith('Option Explicit')],pr
    d5,p5=_load('Otokat','Otokat_gen')
    d6,p6=_load('Otokat2')
    d7,p7=_load('Otolam','Otolam_gen')
    d8,p8=_load('Otooz','Otooz_tdef','Otooz_tpl','Otorol','Otoduz','Otodenet')
    d11,p11=_load('Otoes_gen')
    d9,p9=_load('Otodil','Otodil_gen')
    d10,p10=_load('Otoarsiv')
    p2=p2+p4+p5+p6+p7+p8+p9+p10+p11
    d2=d2+d4+d5+d6+d7+d8+d9+d10+d11
    d1=[l for l in d1 if 'MENU_TAG' not in l]
    d2=[l for l in d2 if not l.startswith('Attribute') and not l.startswith('Option Explicit') and 'MENU_TAG' not in l]
    drop1={'Auto_Open','Auto_Close','RemoveMenu','BuildMenu','Otopano_Kur'}
    drop2={'TX','Otoformul_Kur'}
    d3=['Private Const MENU_TAG As String = "OtopanoMenu"']
    p=[x for x in p1 if x[0] not in drop1]+[x for x in p2 if x[0] not in drop2]
    kur=[x for x in p1 if x[0]=='Otopano_Kur'][0][1]
    p.append(('Otopano_Kur',kur))
    names=[n.lower() for n,_ in p]
    dup={n for n in names if names.count(n)>1}
    if dup: raise SystemExit('cakisan yordam: %s'%dup)
    out=d1+d3+d2
    wrapped=[]
    for name,body in p:
        if name.startswith('F_'):
            body=[l.replace('Public Sub %s('%name,'Private Sub Do_%s('%name) for l in body]
            wrapped.append((name,['Public Sub %s()'%name,'    BeginStep "%s"'%name,'    Do_%s'%name,'    EndStep','End Sub']))
        wrapped.append((name+'__body' if name.startswith('F_') else name,body))
    p=wrapped
    for _,body in p: out+=body+['']
    text='\r\n'.join(out)+'\r\n'
    # Excel yordamlardan sonra bildirim kabul etmez: denetle
    inproc=False;started=False
    for ln in text.split('\r\n'):
        if PROC.match(ln): inproc=True;started=True;continue
        if re.match(r'End (Sub|Function)\s*$',ln): inproc=False;continue
        if started and not inproc and ln.strip() and not ln.startswith("'"): raise SystemExit('yordam disi satir: '+ln[:80])
    text=chunk_safe(text)
    text=text.replace('TX("Kurulum bitti. D\\u00FC\\u011Fmeler Eklentiler sekmesinde, Otopano men\\u00FCs\\u00FCnde.")','TX("Kurulum bitti. D\\u00FC\\u011Fmeler Eklentiler sekmesinde, Otopano men\\u00FCs\\u00FCnde. H\\u0131zl\\u0131 liste: Ctrl+Shift+Q.")')
    return text
if __name__=='__main__':
    import subprocess;subprocess.run(['python3','gen_tpl.py'],check=True);subprocess.run(['python3','gen_es.py'],check=True);subprocess.run(['python3','i18n/gen_dil.py'],check=True);load_wrap()
    pathlib.Path('dist').mkdir(exist_ok=True)
    t=merged()
    # Sürüm tek yerde: html/package.json (web de oradan okur)
    pk=json.loads(pathlib.Path('../html/package.json').read_text(encoding='utf-8'));g=pk['surumTarihi'].split('-')
    assert t.count('@SURUM@')==1;t=t.replace('@SURUM@',pk['version']+' - '+'.'.join(reversed(g)))
    pathlib.Path('dist/Otopano.bas').write_bytes(t.encode('ascii'))
    # Kök dist/ kullanıcıya verilen kopya; birlikte güncellenir (CI karşılaştırır).
    pathlib.Path('../dist').mkdir(exist_ok=True)
    pathlib.Path('../dist/Otopano.bas').write_bytes(t.encode('ascii'))
    print(len(t.splitlines()),'lines',len(t),'bytes')
    # Test surumu: LibreOffice Basic metin havuzu sinirina takilmasin diye katalog cizim ve kod kisimlari yok
    ms=list(PROC.finditer(t.replace('\r\n','\n')))
    tt=t.replace('\r\n','\n');ms=list(re.finditer(r'^(?:Public |Private )(?:Sub|Function) (\w+)',tt,re.M))
    out=[tt[:ms[0].start()]]
    _k2=set(re.findall(r'^(?:Public |Private )(?:Sub|Function) (\w+)',pathlib.Path('src/Otokat2.vba').read_text(encoding='utf-8'),re.M))-{'GeoFitShare','MapFoldNames','MapHeader','GenderSide','GenderColumn','FirstGenderCol','K2MapId','K2IsGeo','SynCached','CmdHidden','VisibleInRange','VisibleCommandCount','DisplayGroup','MergedGroups','CommandMatches'}
    _k2|={'Do_'+x for x in _k2}|{x+'__body' for x in _k2}
    for i,m in enumerate(ms):
        e=ms[i+1].start() if i+1<len(ms) else len(tt)
        if m[1] in _k2: continue
        if re.match(r'K_|D_|R_|MapDraw|MapData_|Shape|RingShape|QuickSortD|K2Draw3|K2Helper2|K2KpiMore|K2Corr|K2Season|K2SmallMult|K2MapPlace|K2Density|K2Ecdf|K2Gantt|K2Milestone|K2Bump|K2Forecast|K2Delta|K2GenAge|K2Grid|StackInto|X_V|X_(Formul|Kopru|Yorum|Sayfa|Koruma|Gorunur|Tablolar|Coklu|Grup|Tarih|Geri|Oto|Desen|Hucre|Bos|Benz)|Do_F_(Grup|Hareket)|F_(Grup|Hareket)|Qr|Zip|Crc|Code128|BarTo|WriteBmp|PutLE|RdU|CopyB|Ribbon|XmlEsc|K2(Draw2|Sablon|Rapor|Calendar|SparkTable|Kpi|Helper|Yoy|Slope|Sun|Scatter|Box|Bubble|PivotChart|Modern|Run|Ask)|Rep[A-Z]|Sablon|KpiNext|KpiPut|GfMul|NewCh|AddSer|FillSer|X_(GomuluSabit|Volatile|EnUzun|HataOzeti|DisBaglanti|BaglantiKir|GizliSatir|GizliSayfaListe|Birlesik|AdListesi|Dogrulama|Dongusel|OncuIz|ArdilIz|IzTemizle|FormulGoster|RenkSec|Onay|Icindekiler|AcilirListe|QrKod|Barkod)|ScanFormulas|HardNumbers|VolatileIn|CodeColumn|Utf8Bytes|ReadAllBytes|WriteAllBytes|QuantileOf',m[1]): continue
        out.append(tt[m.start():e])
    o2=''.join(out)
    o2=re.sub(r'(Private Function KatalogCommands\(\) As Variant\n).*?(End Function)',r'\1    KatalogCommands = Array("K_x|x")\n\2',o2,flags=re.S)
    o2=re.sub(r'(Private Function KatalogGroups\(\) As Variant\n).*?(End Function)',r'\1    KatalogGroups = Array("x|0|0")\n\2',o2,flags=re.S)
    # Formül paketi tanımları ayrı sınanır (test/ar/runlam.py, tam modülle); burada metin havuzunu doldurmasın
    o2=re.sub(r'(Public Function LamDefs\(\) As Variant\n).*?(End Function)',r'\1    Dim d(1 To 1) As Variant\n    d(1) = Array("OTO.X", "", "=LAMBDA(metin,metin)", "", "", "", "")\n    LamDefs = d\n\2',o2,flags=re.S)
    o2=re.sub(r'(Public Function IlRegion\(ByVal f As String\) As String\n).*?(End Function)',r'\1\2',o2,flags=re.S)
    o2=re.sub(r'(Public Function MapData\(ByVal id As String\) As String\n).*?(End Function)',r'\1\2',o2,count=1,flags=re.S)
    _new=['dot','butterfly','varwidth','marimekko','spectrum','density','ecdf','regScatter','corr','gantt','milestone','bottleneck','ring','thermo','targetActual','deltaWf','arrow','stepDelta','forecast','control','roll12','bump','smallMult','season','genCard','genPicto','genAge','kpiRing','kpiSeg','kpiDuo','kpiBars','kpiBelow','kpiArea','kpiGauge','mapTR','world','mapEU','mapUS','mapDE','mapFR','mapGB','mapCA','mapAU','mapBR','mapIN','mapMX','mapES','mapIT','mapJP']
    for _x in _new: o2=re.sub(r'    s = s & "%s\|[^\n]*\n'%_x,'',o2)
    pathlib.Path('dist/Otopano_t.bas').write_text(o2)
    print('metin',sum(len(x) for x in re.findall(r'"[^"\n]*"',o2)))
    print('test',len(''.join(out)))
