# -*- coding: utf-8 -*-
"""lamdefs.py -> src/Otolam_gen.vba (LamDefs, LamSample). Önce testleri çalıştırır."""
import sys,pathlib,subprocess
here=pathlib.Path(__file__).resolve().parent
sys.path.insert(0,str(here))
r=subprocess.run([sys.executable,str(here/'run_tests.py')],capture_output=True,text=True,cwd=here)
if 'hatalı 0' not in r.stdout: raise SystemExit('LAMBDA testleri geçmedi:\n'+r.stdout+r.stderr)
from lamdefs import DEFS,SAMPLE
q=lambda s:'"'+s.replace('"','""')+'"'
out=["' ÜRETİLDİ: lam/gen_lam.py (kaynak lam/lamdefs.py). Elle değiştirme.",'',
     '' "' Her kayıt: ad, parametreler, formül, açıklama, örnek ifade, beklenen, kategori",
     'Public Function LamDefs() As Variant','    Dim d(1 To %d) As Variant'%len(DEFS)]
for i,d in enumerate(DEFS,1):
    out.append('    d(%d) = Array(%s, %s, _'%(i,q(d[0]),q(d[1])))
    out.append('        %s, _'%q(d[2]))
    out.append('        %s, %s, _'%(q(d[3]),q(d[4])))
    out.append('        %s, %s)'%(q(d[5]),q(d[6])))
out+=['    LamDefs = d','End Function','','Public Function LamSample() As Variant','    Dim d(1 To %d) As Variant'%len(SAMPLE)]
for i,row in enumerate(SAMPLE,1):
    out.append('    d(%d) = Array(%s)'%(i,', '.join(q(v) if isinstance(v,str) else str(v) for v in row)))
out+=['    LamSample = d','End Function','']
for l in out: assert len(l)<900,l[:60]
(here.parent/'src/Otolam_gen.vba').write_text('\n'.join(out)+'\n',encoding='utf-8')
print('Otolam_gen.vba',len(DEFS),'tanım')
