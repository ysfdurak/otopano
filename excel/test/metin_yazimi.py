"""Hücreye yazılan metin sayıya, tarihe ya da formüle dönebilir mi (2 Ocak 2027).

Gerçek Excel'de Genel hücreye düz yazılan "012" 12, "1E5" 100000, 18 haneli barkod 3,869E+17, "10-5" tarih olur; dizi yazımında da
böyledir. LibreOffice çevirmez, testler görmez: "Veri (düz)" sayfasında kodlar bu yüzden birleşiyordu. Kural: veri taşıyabilen her
yazım "'" & metin ya da KeepText(deger) ile yapılır. Buradaki denetim bunun dışında kalan yazımları bulur; türü sayı ya da tarih olan
ya da metni sabit olanlar metin_yazimi_bakildi.txt'de tek tek incelenmiştir, yeni yazım listeye ancak bakılınca girer.

Kullanım: python3 test/metin_yazimi.py   (src/*.vba)
"""
import pathlib,re,sys
S=pathlib.Path(__file__).resolve().parents[1]/'src'
ATAMA=re.compile(r'(?:^|\bThen |\bElse )\s*((?!If\b)[\w.]+(?:\((?:[^()]|\((?:[^()]|\([^()]*\))*\))*\)[\w.]*)*)\.Value2? = (.+?)(?= Else |$)')
IYI=[re.compile(x) for x in (
    r"^\"'",r'^KeepText\(',r'^\(?-?[\d.]+#?$',r'^(True|False|Empty)$',
    r'^(CDate|CDbl|CLng|CInt|Val|Round|QuantileOf|DateSerial|Now|Date|Int)\b',
    r'^(T2|TX|LX)\("[^\d=+\-@#][^"]*"',r'^"([^\d=+\-@#][^"]*)?"$',r'^"[^\d=+\-@#"][^"\d]{2,}',   # sabit metin
    r'^(IIf\([^"]*, |"[^\d"]*"|, |\))+$')]
BAKILDI=pathlib.Path(__file__).with_name('metin_yazimi_bakildi.txt')
def bul():
    L=[]
    for p in sorted(S.glob('*.vba')):
        for n,l in enumerate(p.read_text(encoding='utf-8').split('\n'),1):
            if l.lstrip().startswith("'"): continue
            for m in ATAMA.finditer(re.sub(r"\s+'[^\"]*$",'',l)):
                if not any(k.match(m[2].strip()) for k in IYI): L.append((p.name,n,f'{m[1]}.Value = {m[2].strip()}'))
    return L
if __name__=='__main__':
    L=bul()
    if '--yaz' in sys.argv: BAKILDI.write_text('\n'.join(sorted({f'{a}|{x}' for a,_,x in L}))+'\n',encoding='utf-8')
    B=set(BAKILDI.read_text(encoding='utf-8').split('\n')) if BAKILDI.exists() else set()
    y=[(a,n,x) for a,n,x in L if f'{a}|{x}' not in B]
    for a,n,x in y: print(f'HATA {a}:{n}: metin sayıya dönebilir, KeepText ya da "\'" & ile yaz: {x}')
    print(f'{len(L)} incelenmiş yazım, {len(y)} bulgu');sys.exit(1 if y else 0)
