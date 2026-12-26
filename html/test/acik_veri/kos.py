# Gerçek dosyaları tarayıcı sürümüne yükler; doğrusu bilinmediği için yalnız programın okuyuşunu kaydeder.
# Kullanım: python3 kos_gercek.py <dosya listesi.txt> <çıktı.jsonl> [süre sınırı sn]
import json, os, sys, time
from playwright.sync_api import sync_playwright
HTML=os.environ.get("OTO","file://"+os.path.abspath(os.path.join(os.path.dirname(__file__),"..","..","..","dist","Otopano.html")))
JS="""()=>{const R=ozRoles();const s=o=>o&&o.name?{name:o.name,agg:o.agg||null,type:o.type}:null;
 const cols=STATE.columns.map(c=>{let t=null;if(c.type==='number'){t=0;for(const v of c.values){if(typeof v==='number'&&isFinite(v))t+=v}}
   return [c.name,c.type,c.na?1:0,c.cum?1:0,c.unsure?1:0,t]});
 const tx=document.body.innerText;let lead='';try{const m=tx.split('\\n').filter(x=>x.trim());const i=m.findIndex(x=>/Başlık ve yorum|Title and note/.test(x));lead=(m[i+1]||'').slice(0,260)}catch(e){}
 const ask=document.querySelector('.oz-ask')?(document.querySelector('.oz-ask').innerText||'').slice(0,500):'';
 return {conf:R.conf?{ok:R.conf.ok,why:R.conf.why||null}:{ok:true},known:!!R.known,profile:R.profile,date:s(R.date),main:s(R.main),agg:R.agg,extra:(R.extra||[]).map(s),dims:(R.dims||[]).map(s),
  adaylar:(R.conf&&R.conf.cands?R.conf.cands.map(s):[]),N:STATE.N,cols,lead,ask,kontrol:(tx.match(/Veri kontrolü\\n([^\\n]+)/)||[])[1]||'',notlar:(STATE.notes||[]).map(n=>(n.text||n.t||String(n)).slice(0,160)).slice(0,12),
  panolar:[...document.querySelectorAll('select option')].length}}"""
def main(liste,cikti,sinir=240):
    dosyalar=[l.strip() for l in open(liste) if l.strip()]
    bitti=set()
    if os.path.exists(cikti): bitti={json.loads(l)["dosya"] for l in open(cikti)}
    with sync_playwright() as p:
        b=None
        for f in dosyalar:
            ad=os.path.basename(f)
            if ad in bitti: continue
            if b is None:
                b=p.chromium.launch(**({"executable_path":os.environ["CHROME"]} if os.environ.get("CHROME") else {}),args=["--no-sandbox","--js-flags=--max-old-space-size=4096"])
                ctx=b.new_context(locale="tr-TR",bypass_csp=True,viewport={"width":1366,"height":768})
            kay=dict(dosya=ad,boyut=os.path.getsize(f)); pg=None; err=[]
            try:
                pg=ctx.new_page(); pg.on("pageerror",lambda e:err.append(str(e)[:240])); pg.on("dialog",lambda dl:(err.append("uyarı kutusu: "+dl.message[:200]),dl.accept()))
                pg.goto(HTML); pg.wait_for_function("()=>typeof STATE!=='undefined'",timeout=15000)
                pg.evaluate("()=>{try{localStorage.clear()}catch(e){}}")
                t0=time.time(); pg.set_input_files("input[type=file]",f)
                HAZIR="STATE.N>0&&STATE.columns&&STATE.columns.length>0&&/Yönetici özeti|Pano/.test(document.body.innerText)"
                # Çok sayfalı dosyada sayfa seçimi çıkar: önerilen seçimle devam edilir. Boş, parolalı ya da bozuk dosyada açık bir ileti çıkar.
                pg.wait_for_function("()=>("+HAZIR+")||[...document.querySelectorAll('button')].some(b=>/^Devam et/.test(b.innerText)&&b.offsetParent)||/bulunamadı\\.|okunamadı\\./.test(document.body.innerText)",timeout=sinir*1000)
                if not pg.evaluate("()=>"+HAZIR):
                    ileti=pg.evaluate("()=>(document.body.innerText.match(/[^\\n]*(bulunamadı\\.|okunamadı\\.)[^\\n]*/)||[''])[0].slice(0,200)")
                    if ileti: kay["ileti"]=ileti; raise RuntimeError("açık ileti")
                    kay["sayfa_secimi"]=True
                    pg.evaluate("()=>[...document.querySelectorAll('button')].find(b=>/^Devam et/.test(b.innerText)&&b.offsetParent).click()")
                    pg.wait_for_function("()=>"+HAZIR,timeout=sinir*1000)
                kay["sure"]=round(time.time()-t0,1); pg.wait_for_timeout(300)
                try: pg.get_by_text("Özet",exact=True).first.click(timeout=3000); pg.wait_for_timeout(400)
                except Exception: pass
                kay["sure_ozet"]=round(time.time()-t0,1)
                kay["o"]=pg.evaluate(JS)
            except Exception as e:
                kay["cokme"]=str(e).split("\n")[0][:200]
                try: kay["ekran"]=(pg.evaluate("()=>document.body.innerText.slice(0,400)") if pg else "")
                except Exception: kay["ekran"]="(sayfa yanıt vermiyor)"
            if err: kay["js"]=err[:3]
            try: pg.close()
            except Exception:
                try: b.close()
                except Exception: pass
                b=None
            open(cikti,"a",encoding="utf-8").write(json.dumps(kay,ensure_ascii=False)+"\n")
            print(ad,kay.get("sure"),kay.get("cokme","")[:80],flush=True)
        if b: b.close()
if __name__=="__main__": main(sys.argv[1],sys.argv[2],int(sys.argv[3]) if len(sys.argv)>3 else 240)
