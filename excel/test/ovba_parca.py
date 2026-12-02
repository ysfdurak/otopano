"""Excel modul metnini 4 KB parcalar halinde MS-OVBA ile sikistirir. Sikismayan parca (4094 bayttan
uzun) Excel'de bozuk yazilir ve eklenti yeniden acilinca yuklenmez. Bu denetim her parcanin payli
sigdigini olcer. Kullanim: python3 test/ovba_parca.py dist/Otopano.bas"""
import sys,math
def chunk_cost(data):
    # MS-OVBA greedy compression of one chunk; returns compressed byte count (excluding header)
    n=len(data);p=0;cost=0
    while p<n:
        cost+=1  # flag byte
        for b in range(8):
            if p>=n: break
            dc=p
            bc=max(math.ceil(math.log2(dc)) if dc>1 else 0,4)
            maxlen=(0xFFFF>>bc)+3;maxoff=1<<bc
            best=0
            if p>0:
                lo=max(0,p-maxoff)
                for c in range(p-1,lo-1,-1):
                    l=0
                    while p+l<n and l<maxlen and data[c+l]==data[p+l]: l+=1
                    if l>best: best=l
                    if best==maxlen: break
            if best>=3: cost+=2;p+=best
            else: cost+=1;p+=1
    return cost
txt=open(sys.argv[1] if len(sys.argv)>1 else 'dist/Otopano.bas','rb').read()
LIM=3900
costs=[(chunk_cost(txt[i:i+4096]),i//4096) for i in range(0,len(txt),4096)]
mx=max(costs)
print('parca',len(costs),'en kotu',mx[0],'(parca',mx[1],') sinir',LIM)
bad=[c for c in costs if c[0]>LIM]
if bad: print('SORUN',bad);sys.exit(1)
print('TAMAM')
