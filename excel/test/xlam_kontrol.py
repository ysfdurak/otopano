"""dist/Otopano.xlam (excel/build_xlam.py) denetimi; LibreOffice gerektirmez.
1) Sıkıştırıcı: rastgele ve sıkışmayan veride yaz-oku aynı sonucu verir.
2) Aynı kaynaktan iki kez üretilen dosya bayt bayt aynıdır (SHA256 karşılaştırılabilir).
3) Dosya bağımsız okuyucularla (olefile, oletools) geri okunur: modül metni dist/Otopano.bas ile aynıdır.
4) Paket parçaları: eklenti içerik türü, makro ilişkisi, verildiyse şerit.
Kullanım: python3 excel/test/xlam_kontrol.py [serit.xml]"""
import io,os,pathlib,random,sys,zipfile
R=pathlib.Path(__file__).resolve().parents[2];sys.path.insert(0,str(R/'excel'))
import build_xlam as b
bad=0
def chk(ok,msg):
    global bad
    if not ok: bad+=1;print('HATA',msg)
rnd=random.Random(7)
ornek=[b'',b'a',b'abc'*3000,bytes(rnd.randrange(256) for _ in range(4096*2+17)),bytes(rnd.randrange(256) for _ in range(4096)),
       b''.join(rnd.choice([b'Dim x As Long\r\n',b'    s = s & "abc"\r\n',b'End Sub\r\n']) for _ in range(4000)),b'\0'*9000]
for d in ornek:
    c=b.ovba_compress(d);chk(b.ovba_decompress(c)==d,'sıkıştır-çöz aynı değil, boy %d'%len(d))
bas=(R/'dist/Otopano.bas').read_bytes().decode('ascii')
rib=pathlib.Path(sys.argv[1]).read_text(encoding='utf-8') if len(sys.argv)>1 else ''
x1=b.xlam(bas,rib);x2=b.xlam(bas,rib);chk(x1==x2,'iki üretim aynı değil')
z=zipfile.ZipFile(io.BytesIO(x1));ad=set(z.namelist())
chk('application/vnd.ms-excel.addin.macroEnabled.main+xml' in z.read('[Content_Types].xml').decode(),'eklenti içerik türü yok')
chk('relationships/vbaProject' in z.read('xl/_rels/workbook.xml.rels').decode(),'makro ilişkisi yok')
if rib:
    chk('customUI/customUI.xml' in ad and 'ui/extensibility' in z.read('_rels/.rels').decode(),'şerit eklenmemiş')
    chk(z.read('customUI/customUI.xml').decode('utf-8')==rib,'şerit metni farklı')
    import re
    # Şeritteki her geri çağrı kodda Public Sub olarak durmalı; yoksa düğme sessizce çalışmaz
    for cb in set(re.findall(r'(?:onAction|getLabel|onLoad|getVisible|getEnabled|getPressed|getText|onChange|getContent)="(\w+)"',rib)):
        chk(re.search(r'^Public Sub %s\('%cb,bas,re.M) is not None,'şerit geri çağrısı kodda yok: '+cb)
bin_=z.read('xl/vbaProject.bin')
import olefile
from oletools.olevba import VBA_Parser,decompress_stream
o=olefile.OleFileIO(io.BytesIO(bin_))
akis={'/'.join(p) for p in o.listdir()}
chk(akis=={'PROJECT','PROJECTwm','VBA/Otopano','VBA/Sheet1','VBA/ThisWorkbook','VBA/_VBA_PROJECT','VBA/dir'},'akışlar farklı: %s'%sorted(akis))
ham=o.openstream('VBA/Otopano').read()
chk(bytes(decompress_stream(bytearray(ham)))==bas.encode('ascii'),'oletools: modül metni .bas ile aynı değil')
tmp=pathlib.Path(os.environ.get('SCR','/tmp'))/'xlam_kontrol.xlam';tmp.write_bytes(x1)
mods={vn:code for _,_,vn,code in VBA_Parser(str(tmp)).extract_macros()}
chk(set(mods)=={'Otopano.bas','ThisWorkbook.cls','Sheet1.cls'},'oletools modül listesi: %s'%sorted(mods))
chk('Public Sub Auto_Open' in mods.get('Otopano.bas',''),'Auto_Open yok')
proj=o.openstream('PROJECT').read().decode('ascii')
chk('Module=Otopano' in proj and 'Document=ThisWorkbook' in proj,'PROJECT akışı eksik')
print('xlam',len(x1),'bayt, modül',len(bas),'şerit','var' if rib else 'yok')
print('TAMAM' if not bad else 'FARK');sys.exit(1 if bad else 0)
