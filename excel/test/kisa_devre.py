"""VBA'da And/Or kısa devre yapmaz: iki yan da her zaman hesaplanır (LibreOffice hoş görür, gerçek Excel 13 verir).

`If d2 > 0 Then v2 = OzCol(d2)` ile koşullu doldurulan bir değişken sonra And/Or içinde v2(i) diye okunursa,
koşul tutmadığında v2 boştur ve Excel "Type mismatch (13)" ile durur (23 Aralık 2026: tek kırılımlı her tabloda özet
yarıda kalıyordu). Değişken okunmadan önce ayrı bir If gerekir; okuma `If <aynı koşul> Then` bloğunun içindeyse sorun yok.

Kullanım: python3 test/kisa_devre.py [dosya...]   (varsayılan: src/*.vba)
"""
import pathlib
import re
import sys

PROC = re.compile(r'\s*(?:Public |Private )?(?:Sub|Function) ')
ATAMA = re.compile(r'\s*If (.+?) Then (\w+) = \w+\(')
BLOK = re.compile(r'\s*If (.+) Then\s*$')


def denetle(metin):
    out, kosullu, blok = [], {}, []
    for n, ham in enumerate(metin.split('\n'), 1):
        s = re.sub(r'"(?:[^"]|"")*"', '""', ham).split("'")[0].rstrip()
        if PROC.match(s):
            kosullu, blok = {}, []
        m = ATAMA.match(s)
        if m:
            kosullu[m[2]] = m[1]
            continue
        if re.search(r'\b(?:And|Or)\b', s):
            for v, k in kosullu.items():
                if re.search(r'\b' + v + r'\(', s) and not any(k in b.split(' And ') for b in blok):
                    out.append((n, v, k, ham.strip()))
        if re.match(r'\s*End If\b', s) and blok:
            blok.pop()
        elif re.match(r'\s*Else', s) and blok:
            blok[-1] = (BLOK.match(s.replace('ElseIf', 'If', 1)) or [None, ''])[1]  # Else: koşul artık geçerli değil
        elif BLOK.match(s):
            blok.append(BLOK.match(s)[1])
    return out


def oz_deneme():
    kotu = 'Sub A()\nIf d2 > 0 Then v2 = OzCol(d2)\nIf a And (d2 = 0 Or Len(K(v2(i))) > 0) Then\nEnd If\nEnd Sub'
    iyi = 'Sub A()\nIf d2 > 0 Then v2 = OzCol(d2)\nIf d2 > 0 And Not b Then\nIf a And Len(v2(i)) > 0 Then\nEnd If\nEnd If\nEnd Sub'
    assert len(denetle(kotu)) == 1, 'kural bozuk kodu görmüyor'
    assert denetle(iyi) == [], 'kural doğru kodu da işaretliyor'


if __name__ == '__main__':
    oz_deneme()
    kok = pathlib.Path(__file__).resolve().parent.parent
    dosyalar = [pathlib.Path(a) for a in sys.argv[1:]] or sorted((kok / 'src').glob('*.vba'))
    n = 0
    for d in dosyalar:
        for satir, v, k, ham in denetle(d.read_text(encoding='utf-8')):
            n += 1
            print(f'{d.name}:{satir} {v} yalnız "{k}" ise dolu, ama And/Or içinde okunuyor: {ham[:140]}')
    print(f'{len(dosyalar)} dosya, {n} bulgu')
    sys.exit(1 if n else 0)
