import json,sys,collections as C
S=json.load(open(sys.argv[1])); SERT={"ana-olcu-yanlis","ana-olcu-toplanmaz","kartta-kimlik","kartta-toplanmaz","tarih-yanlis","toplam-tutmuyor","satir-sayisi","sutun-kayip","cokme","js-hatasi","sayi-metin-okundu"}
sert=[k for k in S if any(h[0] in SERT for h in k["hata"])]; ana=[k for k in S if any(h[0] in("ana-olcu-yanlis","ana-olcu-toplanmaz") for h in k["hata"])]
print("dosya",len(S),"| ana sayı yanlış",len(ana),"| herhangi sert hata",len(sert),"| tertemiz",sum(1 for k in S if not k["hata"]))
cd=C.Counter(t for k in S for t in {h[0] for h in k["hata"]}); print(dict(cd.most_common()))
print("alan (ana yanlış/sert/toplam):",{a:(sum(1 for k in ana if k["alan"]==a),sum(1 for k in sert if k["alan"]==a),sum(1 for k in S if k["alan"]==a)) for a in sorted({k["alan"] for k in S})})
w=C.Counter((k["alan"],h[1][:70]) for k in S for h in k["hata"] if h[0] in SERT); print("SERT ÖRNEK:"); [print("  ",v,a) for a,v in w.most_common(30)]
su=[k.get("sure_ozet",0) for k in S]; print("en uzun süre",max(su))
