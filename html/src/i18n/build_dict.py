"""i18n/*.tsv -> i18n_en.json (JS kaçışları çözülür)."""
import json,pathlib,re
d={}
def unesc(s):
    s=s.replace("\\'","'").replace('\\"','"').replace('\\n','\n')
    s=re.sub(r'\\u([0-9a-fA-F]{4})',lambda m:chr(int(m.group(1),16)),s)
    return s
for f in sorted(pathlib.Path(__file__).parent.glob('*.tsv')):
    for ln in f.read_text(encoding='utf-8').splitlines():
        if '\t' not in ln: continue
        a,b=ln.split('\t',1)
        a=unesc(a.strip());b=unesc(b.strip())
        if a and b and a!=b: d[a]=b
pathlib.Path(__file__).parent.parent.joinpath('i18n_en.json').write_text(json.dumps(d,ensure_ascii=False,indent=0),encoding='utf-8')
print('sozluk',len(d))
