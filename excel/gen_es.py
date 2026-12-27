"""Eşleşme kontrolünün ek ve kısaltma sözlüğü: ../html/src/eslesme_sozluk.json -> src/Otoes_gen.vba.
Tarayıcı sürümü aynı dosyayı html/build.py ile alır; iki sürüm tek sözlükten beslenir."""
import json,pathlib,re
H=pathlib.Path(__file__).parent
S=json.loads((H.parent/'html/src/eslesme_sozluk.json').read_text(encoding='utf-8'))
out=["' ÜRETİLDİ: gen_es.py (kaynak html/src/eslesme_sozluk.json). Elle değiştirme.",'']
for ad,anahtar in (('EsSon','son'),('EsBag','bag'),('EsGenel','genel'),('EsIl','il'),('EsKis','kisaltma')):
    w=S[anahtar]
    # kisaltma: "san=sanayi", "tek=teknik,teknoloji,tekstil" (noktasız kısaltma ve karşılığının başlangıcı)
    if isinstance(w,dict): w=[k+'='+','.join(v) for k,v in w.items()]
    assert w and all(re.fullmatch(r'[a-z0-9=,]+',x) for x in w),anahtar
    out.append(f'Public Function {ad}() As String')
    out.append('    Dim s As String')
    out.append('    s = "|"')
    cur=''
    for x in w:
        cur+=x+'|'
        if len(cur)>=70: out.append(f'    s = s & "{cur}"');cur=''
    if cur: out.append(f'    s = s & "{cur}"')
    out.append(f'    {ad} = s')
    out.append('End Function')
    out.append('')
(H/'src/Otoes_gen.vba').write_text('\n'.join(out),encoding='utf-8')
print('Otoes_gen.vba',{k:len(v) for k,v in S.items() if not isinstance(v,str)})
