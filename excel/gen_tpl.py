"""oz_tpl.json (HTML ile ortak) -> src/Otooz_tdef.vba: şablon tanımları VBA dizisi olarak."""
import json,pathlib
_H=pathlib.Path(__file__).resolve().parent
_T=next(x for x in [_H.parent/'html/src/oz_tpl.json',pathlib.Path('/home/claude/build/src/oz_tpl.json')] if x.exists())
J=json.loads(_T.read_text(encoding='utf-8'))
def q(s): return str(s).replace('"','""')
lines=["' Bu dosya gen_tpl.py ile oz_tpl.json'dan üretilir; elle değiştirme.","Private Function OzTplDefs() As Variant","    Dim d() As Variant","    ReDim d(1 To %d)"%len(J)]
for i,t in enumerate(J,1):
    slots='~'.join(';'.join([s['k'],s['l'],s['en'],s['t'],str(s.get('req',0)),s.get('agg',''),','.join(s.get('hint',[]))]) for s in t['slots'])
    rats='~'.join(';'.join([r['l'],r['en'],r['num'],r['den'],str(r['pct'])]) for r in t.get('ratios',[]))
    parts=[t['id'],t['name'],t['en'],t['profile'],t['desc'],t['desc_en'],slots,rats]
    full='|'.join(parts)
    # satır başına en fazla ~200 karakter
    chunks=[full[k:k+180] for k in range(0,len(full),180)]
    lines.append('    d(%d) = ""'%i)
    for c in chunks: lines.append('    d(%d) = d(%d) & "%s"'%(i,i,q(c)))
lines+=["    OzTplDefs = d","End Function",""]
pathlib.Path('src/Otooz_tdef.vba').write_text('\n'.join(lines),encoding='utf-8')
print('sablon',len(J))
