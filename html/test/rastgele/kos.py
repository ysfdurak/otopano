# Her dosyayı tarayıcı sürümüne yükler, programın okuyuşunu dosyanın doğrusuyla karşılaştırır.
import json, glob, os, sys, time
from playwright.sync_api import sync_playwright
HTML=os.environ.get("OTO","file://"+os.path.abspath(os.path.join(os.path.dirname(__file__),"..","..","..","dist","Otopano.html")))
JS="""()=>{const R=ozRoles();const s=o=>o&&o.name?{name:o.name,agg:o.agg||null,type:o.type}:null;
 const sums={};for(const c of STATE.columns){if(c.type==='number'){let t=0,n=0;for(const v of c.values){if(typeof v==='number'&&isFinite(v)){t+=v;n++}}sums[c.name]=[t,n]}}
 let lead='';try{const m=document.body.innerText.split('\\n').filter(x=>x.trim());const i=m.findIndex(x=>/Başlık ve yorum|Title and note/.test(x));lead=(m[i+1]||'').slice(0,220)}catch(e){}
 return {conf:R.conf?{ok:R.conf.ok,why:R.conf.why||null}:{ok:true},profile:R.profile,date:s(R.date),main:s(R.main),agg:R.agg,extra:(R.extra||[]).map(s),dims:(R.dims||[]).map(s),N:STATE.N,cols:STATE.columns.map(c=>[c.name,c.type]),sums,lead,
  kontrol:(document.body.innerText.match(/Veri kontrolü\\n([^\\n]+)/)||[])[1]||''}}"""
def degerlendir(m,o):
    ad2k={v["ad"]:k for k,v in m["kol"].items()}; rol=lambda name:m["kol"][ad2k[name]]["role"] if name in ad2k else "?"
    H=[]
    tip={n:t for n,t in o["cols"]}
    eksik=[v["ad"] for v in m["kol"].values() if v["ad"] not in tip]
    if eksik: H.append(("sutun-kayip","okunmayan sütun: "+", ".join(eksik[:3])))
    bek=m["n"]
    if o["N"]!=bek and not (m["toplamsatir"] and o["N"]==bek+1): H.append(("satir-sayisi",f"program {o['N']} satır, dosyada {bek}"+(" (+toplam satırı)" if m["toplamsatir"] else "")))
    mn=o["main"]
    if mn:
        r=rol(mn["name"]); a=o["agg"] or mn["agg"]
        if r in("id","attr","dim","text","date","odate"): H.append(("ana-olcu-yanlis",f"ana ölçü '{mn['name']}' ({r})"))
        elif r=="mean" and a=="sum": H.append(("ana-olcu-toplanmaz",f"ana ölçü '{mn['name']}' toplanıyor, ortalaması alınmalı"))
    else:
        if any(v["role"] in("sum","any","mean") for v in m["kol"].values()): H.append(("ana-olcu-yok","ölçü seçilmedi (kayıt sayısı)"))
    for e in o["extra"]:
        if not e or (mn and e["name"]==mn["name"]): continue
        r=rol(e["name"])
        if r=="id": H.append(("kartta-kimlik",f"kartta kimlik: '{e['name']}'"))
        elif r=="attr" and e["agg"]=="sum": H.append(("kartta-toplanmaz",f"kartta yıl/kod/endeks toplanıyor: '{e['name']}'"))
        elif r=="mean" and e["agg"]=="sum": H.append(("kartta-toplanmaz",f"'{e['name']}' toplanıyor"))
    td=[v["ad"] for v in m["kol"].values() if v["role"]=="date"]
    if td:
        if not o["date"]: H.append(("tarih-yok","olay tarihi var ama zaman okunmadı (liste sayıldı)"))
        elif rol(o["date"]["name"]) not in("date","odate"): H.append(("tarih-yanlis",f"tarih '{o['date']['name']}'"))
    if not td and o["profile"]=="zaman": H.append(("liste-zaman-sanildi",f"olay tarihi yok, '{o['date']['name'] if o['date'] else '?'}' ile dönem karşılaştırıyor"))
    for k,v in m["kol"].items():
        if v["role"]=="id" and tip.get(v["ad"])=="number": H.append(("kimlik-sayi-okundu",f"'{v['ad']}' ölçü gibi sayı okundu"))
        if v["role"] in("sum","mean","any") and v["ad"] in tip:
            if tip[v["ad"]]!="number": H.append(("az-degerli-sayi" if tip[v["ad"]]=="category" else "sayi-metin-okundu",f"'{v['ad']}' sayı değil {tip[v['ad']]} okundu")); continue
            t,n=o["sums"].get(v["ad"],[None,0]); b=m["toplam"][k]
            if t is not None and abs(t-b)>max(1e-6*abs(b),0.5): H.append(("toplam-tutmuyor",f"'{v['ad']}' program {t:,.2f}, gerçek {b:,.2f}"))
    return H
def main(klasor,cikti):
    dosyalar=sorted(f for f in glob.glob(klasor+"/*") if not f.endswith(".json"))
    son=[]
    with sync_playwright() as p:
        b=p.chromium.launch(**({"executable_path":os.environ["CHROME"],"args":["--no-sandbox"]} if os.environ.get("CHROME") else {}))
        ctx=b.new_context(locale="tr-TR",bypass_csp=True,viewport={"width":1366,"height":768})
        for f in dosyalar:
            m=json.load(open((f if os.path.exists(f+".json") else os.path.join(os.path.dirname(f),os.path.basename(f)[1:]))+".json",encoding="utf-8")); pg=ctx.new_page(); err=[]
            pg.on("pageerror",lambda e:err.append(str(e)[:200])); pg.on("dialog",lambda dl:dl.accept())
            kay=dict(dosya=m["dosya"],alan=m["alan"],n=m["n"],fmt=m["fmt"],duz=m["duzbaslik"],bos=m["bos"],kirli=m["kirli"],toplamsatir=m["toplamsatir"],metinsayi=m["metinsayi"])
            try:
                pg.goto(HTML); pg.wait_for_function("()=>typeof STATE!=='undefined'",timeout=15000)
                t0=time.time(); pg.set_input_files("input[type=file]",f)
                pg.wait_for_function("()=>STATE.N>0&&STATE.columns&&STATE.columns.length>0&&/Yönetici özeti|Pano/.test(document.body.innerText)",timeout=180000)
                kay["sure"]=round(time.time()-t0,2); pg.wait_for_timeout(250)
                try: pg.get_by_text("Özet",exact=True).first.click(timeout=3000); pg.wait_for_timeout(300)
                except Exception: pass
                kay["sure_ozet"]=round(time.time()-t0,2)
                o=pg.evaluate(JS); kay["o"]={k:o[k] for k in("conf","profile","date","main","agg","extra","N","lead","kontrol")}
                kay["hata"]=degerlendir(m,o)
            except Exception as e:
                kay["hata"]=[("cokme",str(e).split("\n")[0][:160])]
            if err: kay["hata"].append(("js-hatasi",err[0]))
            son.append(kay); pg.close()
            print(m["dosya"],kay.get("sure"),len(kay["hata"]),flush=True)
        b.close()
    json.dump(son,open(cikti,"w",encoding="utf-8"),ensure_ascii=False,indent=1)
if __name__=="__main__": main(sys.argv[1],sys.argv[2])
