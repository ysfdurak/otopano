import re,pathlib,sys
sys.path.insert(0,'i18n')
from scan import FILES,lits,ui_ok
def contexts():
    ui=set();bl={}
    for f in FILES:
        for ln in pathlib.Path(f'src/{f}.vba').read_text(encoding='utf-8').splitlines():
            for a,b,l in lits(ln):
                l2=l.replace('""','"')
                if ui_ok(ln,l,a): ui.add(l2)
                else: bl.setdefault(l2,ln.strip()[:110])
    return ui,bl
