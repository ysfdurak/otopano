"""Dil sözlüğünü üretir: src/Otodil_gen.vba (çalışma anında LX) ve i18n/wrap.json (derlemede LX ile sarılacak metinler)."""
import sys,json,re,pathlib
sys.path.insert(0,str(pathlib.Path(__file__).parent))
from scan import FILES,lits
from blocked import contexts
H=pathlib.Path(__file__).parent
def load():
    tr={}
    for f in sorted(H.glob('en_vba*.tsv')):
        for ln in f.read_text(encoding='utf-8').split('\n'):
            if '\t' in ln:
                k,v=ln.split('\t',1)
                if k.strip() and v.strip(): tr[k.strip()]=v.strip()
    base=json.loads((H/'base.json').read_text(encoding='utf-8'))
    return {**{k.strip():v.strip() for k,v in base.items()},**tr}
def vba_strings():
    out=set()
    for f in FILES:
        for ln in pathlib.Path(f'src/{f}.vba').read_text(encoding='utf-8').replace('Otoformül','Otopano').splitlines():
            for a,b,l in lits(ln):
                l=l.replace('""','"')
                out.add(l.strip())
                for part in re.split(r'[|]',l): out.add(part.strip())
    return out
def esc(s):
    s=s.replace('"','""')
    return s
def main():
    allk=load()
    have=vba_strings()
    d={}
    for k,v in allk.items():
        for kk,vv in ((k,v),(k.replace('Otoformül','Otopano'),v.replace('Otoformül','Otopano'))):
            if kk in have and kk!=vv: d[kk]=vv
    ui,bl=contexts()
    wrap=sorted(l for l in ui if l.strip() in d and l not in bl and l.strip() not in bl)
    (H/'wrap.json').write_text(json.dumps(wrap,ensure_ascii=False))
    keys=sorted(d)
    lines=["' Uretilmis dosya: i18n/gen_dil.py. Elle degistirme."]
    per=180
    for i in range(0,len(keys),per):
        lines.append(f'Private Sub LxLoad{i//per+1}()')
        for k in keys[i:i+per]: lines.append(f'    LxAdd "{esc(k)}", "{esc(d[k])}"')
        lines.append('End Sub')
    lines.append('Public Sub LxBuild()')
    lines.append('    LxNew')
    for i in range(0,len(keys),per): lines.append(f'    LxLoad{i//per+1}')
    lines.append('End Sub')
    pathlib.Path('src/Otodil_gen.vba').write_text('\n'.join(lines)+'\n',encoding='utf-8')
    print('sozluk',len(d),'sarilacak',len(wrap),'karakter',sum(len(k)+len(v) for k,v in d.items()))
if __name__=='__main__': main()
