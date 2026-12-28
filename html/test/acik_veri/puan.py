# Programın emin olduğu seçimi dosya başına "kabul edilen cevaplar" listesiyle karşılaştırır.
# dogru.tsv: dosya <sekme> seçenekler. "#" kayıt sayısı; "Ad" toplam; "Ad:mean" ortalama; "~" tartışılır ama yanlış sayılmaz; "~*" her sütun tartışılır.
import json,sys,collections,os
T={}
ANAHTAR=os.environ.get('ANAHTAR','dogru.tsv')  # ikinci küme için ANAHTAR=dogru_yeni.tsv
for l in open(os.path.join(os.path.dirname(os.path.abspath(__file__)),ANAHTAR),encoding='utf-8'):
    d,o=l.rstrip('\n').split('\t'); T[d]=o.split('|')
R=[json.loads(l) for f in sys.argv[1:] for l in open(f,encoding='utf-8')]
c=collections.Counter(); yan=[]; kac=[]
for k in R:
    d=k['dosya']
    if 'o' not in k: c['çökme']+=1; print('ÇÖKME',d,k.get('cokme','')[:80]); continue
    o=k['o']; t=T[d]
    if not o['conf']['ok']:
        c['güvenli açılış']+=1
        asil=[x for x in t if x!='#' and not x.startswith('~')]
        if asil:
            ilk=[(e['name']) for e in (o.get('adaylar') or [])][:3]
            kac.append((d,asil[:3],ilk))
        continue
    m=o['main']; a=o['agg']
    key='#' if not m else (m['name'] if a=='sum' else m['name']+':'+a)
    if key in t: c['emin, doğru']+=1
    elif ('~'+key) in t or '~*' in t: c['emin, tartışılır']+=1
    else: c['EMİN, YANLIŞ']+=1; yan.append((d,key,o['lead'][:110]))
print(dict(c))
for y in yan: print('  YANLIŞ',y[0][:32],'|',y[1],'|',y[2])
ilk=sum(1 for x in kac if x[2] and x[2][0] in [a.split(':')[0] for a in x[1]]); uc=sum(1 for x in kac if any(a in [b.split(':')[0] for b in x[1]] for a in x[2]))
print('güvenli açılışta asıl sayısı belli olanlar:',len(kac),'| ilk aday doğru:',ilk,'| ilk üç adayda:',uc)
if os.environ.get('AYRINTI'):
    for x in kac: print('   ',x[0][:32],'beklenen',x[1],'| ilk adaylar',x[2])
