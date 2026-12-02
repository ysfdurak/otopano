/* Küp arşivi: çekirdek (arayüzsüz). Eklentideki Otoarsiv.vba ile aynı kurallar; iki tarafın sayıları test/oz/arsiv_esit.js ile karşılaştırılır.
   Kurallar:
   - Her çekim bir "çalıştırma"dır: zaman, küp, filtreler, düzen (alan listesi), okunan değer sayısı, yeni/değişen/kalkan/geri gelen.
   - Anahtar: küp + düzen + bütün alan=değer çiftleri (filtre alanları dahil). Ölçü başına bir değer saklanır.
   - Yeni anahtar eklenir; değişmeyene dokunulmaz; değişen güncellenir ve eski/yeni değer günlüğe yazılır.
   - Kaynaktan kalkan silinmez, "kaynakta_yok" diye işaretlenir. Kapsam: aynı küp, aynı düzen ve bu çekimin filtre değerleri.
     (2024'ü süzen bir çekim 2025 satırlarını "kalktı" saymaz.)
   - Geri gelen satır yeniden "aktif" olur, günlüğe yazılır. */
'use strict';
const ARS_SEP_F='\u001f',ARS_SEP_R='\u001e';
const ARS_SCHEMA=[
  "CREATE TABLE IF NOT EXISTS arsiv_bilgi(anahtar TEXT PRIMARY KEY, deger TEXT)",
  "CREATE TABLE IF NOT EXISTS arsiv_calisma(run_id INTEGER PRIMARY KEY, zaman TEXT, kup TEXT, filtreler TEXT, duzen TEXT, satir INTEGER, yeni INTEGER, degisen INTEGER, kalkan INTEGER, geri INTEGER, tur TEXT)",
  "CREATE TABLE IF NOT EXISTS arsiv_anahtar(sid INTEGER PRIMARY KEY, kup TEXT, duzen TEXT, rkey TEXT, yil INTEGER)",
  "CREATE TABLE IF NOT EXISTS arsiv_boyut(sid INTEGER, alan TEXT, deger TEXT, PRIMARY KEY(sid, alan))",
  "CREATE TABLE IF NOT EXISTS arsiv_satir(sid INTEGER, olcu TEXT, deger REAL, durum TEXT, ilk_run INTEGER, son_run INTEGER, kalkis_run INTEGER, PRIMARY KEY(sid, olcu))",
  "CREATE TABLE IF NOT EXISTS arsiv_gunluk(run_id INTEGER, sid INTEGER, olcu TEXT, eski REAL, yeni REAL, zaman TEXT, tur TEXT)",
  "CREATE INDEX IF NOT EXISTS ix_anahtar ON arsiv_anahtar(kup, duzen, rkey)"
];
/* Alanlar ada göre sıralanır (iki tarafta da ikili karşılaştırma: kod birimi sırası) */
const arsSortDims=dims=>dims.slice().sort((a,b)=>a[0]<b[0]?-1:a[0]>b[0]?1:0);
const arsKey=dims=>arsSortDims(dims).map(([k,v])=>k+ARS_SEP_F+v).join(ARS_SEP_R);
const arsLayout=dims=>arsSortDims(dims).map(d=>d[0]).join(ARS_SEP_F);
/* Değerden yıl: 1900-2099 arası dört hane, öncesi ve sonrası rakam değil */
function arsYearOf(v){const m=/(?:^|\D)((?:19|20)\d\d)(?!\d)/.exec(String(v));return m?+m[1]:null}
/* Satırın yılı: ada göre sıralı alanlardan yıl veren ilki */
function arsRowYear(dims){for(const [,v] of arsSortDims(dims)){const y=arsYearOf(v);if(y!==null)return y}return null}
function arsNum(v){if(v===null||v===undefined||v==='')return null;if(typeof v==='number')return isFinite(v)?v:null;const n=Number(String(v).replace(',','.'));return isFinite(n)?n:null}
const arsSame=(a,b)=>a===null||b===null?a===b:Math.abs(a-b)<=1e-9*Math.max(1,Math.abs(a),Math.abs(b));

/* Çekim: {kup, filters:[[alan,deger]], rows:[{dims:[[alan,deger]], vals:[[olcu,deger]]}]}; filtre alanları satır alanlarına eklenir */
function arsNormalize(pull){
  const fl=arsSortDims(pull.filters||[]);
  const rows=[];
  for(const r of pull.rows){const dims=r.dims.concat(fl.filter(f=>!r.dims.some(d=>d[0]===f[0])));
    const vals=r.vals.map(([m,v])=>[m,arsNum(v)]).filter(x=>x[1]!==null);if(vals.length)rows.push({dims,vals})}
  const lay=rows.length?arsLayout(rows[0].dims):arsLayout(fl);
  return {kup:pull.kup,filters:fl,layout:lay,rows,ftext:fl.map(([k,v])=>k+'='+v).join('; ')};
}

/* Fark: mevcut kayıtlar (bu küp ve düzen) ile çekimi karşılaştırır, yapılacak işleri sıralı döndürür */
function arsDiff(existing,np){
  /* existing: [{sid,rkey,olcu,deger,durum,dims:Map}] */
  const ex=new Map();for(const e of existing)ex.set(e.rkey+ARS_SEP_R+ARS_SEP_R+e.olcu,e);
  const seen=new Set(),ops=[];
  for(const r of np.rows){const rk=arsKey(r.dims);
    for(const [m,v] of r.vals){const k=rk+ARS_SEP_R+ARS_SEP_R+m;if(seen.has(k))continue;seen.add(k);
      const e=ex.get(k);
      if(!e) ops.push({t:'yeni',rkey:rk,olcu:m,deger:v,dims:r.dims});
      else if(e.durum!=='aktif') ops.push({t:'geri',e,deger:v});
      else if(!arsSame(e.deger,v)) ops.push({t:'degisti',e,deger:v});
    }}
  const inScope=e=>np.filters.every(([f,v])=>e.dims.get(f)===v);
  for(const [k,e] of ex) if(e.durum==='aktif'&&!seen.has(k)&&inScope(e)) ops.push({t:'kalkti',e});
  const key=o=>(o.e?o.e.rkey+ARS_SEP_R+o.e.olcu:o.rkey+ARS_SEP_R+o.olcu);
  ops.sort((a,b)=>a.t<b.t?-1:a.t>b.t?1:key(a)<key(b)?-1:key(a)>key(b)?1:0);
  return ops;
}

/* SQLite deposu (sql.js) */
class ArsStore{
  constructor(db){this.db=db;ARS_SCHEMA.forEach(s=>db.run(s));db.run("INSERT OR IGNORE INTO arsiv_bilgi VALUES('surum','1')")}
  q(sql,p){const st=this.db.prepare(sql);if(p)st.bind(p);const out=[];while(st.step())out.push(st.getAsObject());st.free();return out}
  one(sql,p){return this.q(sql,p)[0]||null}
  load(kup,layout){
    const rows=this.q("SELECT a.sid,a.rkey,s.olcu,s.deger,s.durum FROM arsiv_anahtar a JOIN arsiv_satir s ON s.sid=a.sid WHERE a.kup=? AND a.duzen=?",[kup,layout]);
    const dm=new Map();for(const b of this.q("SELECT b.sid,b.alan,b.deger FROM arsiv_boyut b JOIN arsiv_anahtar a ON a.sid=b.sid WHERE a.kup=? AND a.duzen=?",[kup,layout])){if(!dm.has(b.sid))dm.set(b.sid,new Map());dm.get(b.sid).set(b.alan,b.deger)}
    return rows.map(r=>({sid:r.sid,rkey:r.rkey,olcu:r.olcu,deger:r.deger,durum:r.durum,dims:dm.get(r.sid)||new Map()}));
  }
  /* Bir çekimi işler: fark çıkar, tek işlemde yazar, çalıştırma kaydını döndürür */
  apply(pull,zaman,tur){
    const np=arsNormalize(pull),ops=arsDiff(this.load(np.kup,np.layout),np);
    const db=this.db,run=(this.one("SELECT COALESCE(MAX(run_id),0)+1 AS n FROM arsiv_calisma")||{n:1}).n;
    const cnt={yeni:0,degisti:0,kalkti:0,geri:0};let satir=0;np.rows.forEach(r=>satir+=r.vals.length);
    db.run('BEGIN');
    try{
      const sidOf=new Map();let nextSid=(this.one("SELECT COALESCE(MAX(sid),0) AS n FROM arsiv_anahtar")||{n:0}).n;
      for(const o of ops){cnt[o.t]++;
        if(o.t==='yeni'){
          let sid=sidOf.get(o.rkey);
          if(sid===undefined){const ex=this.one("SELECT sid FROM arsiv_anahtar WHERE kup=? AND duzen=? AND rkey=?",[np.kup,np.layout,o.rkey]);
            if(ex)sid=ex.sid;else{sid=++nextSid;db.run("INSERT INTO arsiv_anahtar VALUES(?,?,?,?,?)",[sid,np.kup,np.layout,o.rkey,arsRowYear(o.dims)]);
              for(const [a,v] of arsSortDims(o.dims))db.run("INSERT INTO arsiv_boyut VALUES(?,?,?)",[sid,a,String(v)])}
            sidOf.set(o.rkey,sid)}
          db.run("INSERT INTO arsiv_satir VALUES(?,?,?,?,?,?,?)",[sid,o.olcu,o.deger,'aktif',run,run,null]);
        }else if(o.t==='degisti'){
          db.run("UPDATE arsiv_satir SET deger=?,son_run=? WHERE sid=? AND olcu=?",[o.deger,run,o.e.sid,o.e.olcu]);
          db.run("INSERT INTO arsiv_gunluk VALUES(?,?,?,?,?,?,?)",[run,o.e.sid,o.e.olcu,o.e.deger,o.deger,zaman,'degisti']);
        }else if(o.t==='geri'){
          db.run("UPDATE arsiv_satir SET deger=?,durum='aktif',son_run=?,kalkis_run=NULL WHERE sid=? AND olcu=?",[o.deger,run,o.e.sid,o.e.olcu]);
          db.run("INSERT INTO arsiv_gunluk VALUES(?,?,?,?,?,?,?)",[run,o.e.sid,o.e.olcu,o.e.deger,o.deger,zaman,'geri_geldi']);
        }else{
          db.run("UPDATE arsiv_satir SET durum='kaynakta_yok',kalkis_run=? WHERE sid=? AND olcu=?",[run,o.e.sid,o.e.olcu]);
          db.run("INSERT INTO arsiv_gunluk VALUES(?,?,?,?,?,?,?)",[run,o.e.sid,o.e.olcu,o.e.deger,null,zaman,'kalkti']);
        }}
      db.run("INSERT INTO arsiv_calisma VALUES(?,?,?,?,?,?,?,?,?,?,?)",[run,zaman,np.kup,np.ftext,np.layout,satir,cnt.yeni,cnt.degisti,cnt.kalkti,cnt.geri,tur]);
      db.run('COMMIT');
    }catch(e){db.run('ROLLBACK');throw e}
    return {run_id:run,zaman,kup:np.kup,filtreler:np.ftext,duzen:np.layout,satir,yeni:cnt.yeni,degisen:cnt.degisti,kalkan:cnt.kalkti,geri:cnt.geri,tur};
  }
  stats(){return this.one("SELECT (SELECT COUNT(*) FROM arsiv_calisma) calisma,(SELECT COUNT(*) FROM arsiv_satir) deger,(SELECT COUNT(*) FROM arsiv_satir WHERE durum='aktif') aktif,(SELECT COUNT(*) FROM arsiv_satir WHERE durum<>'aktif') kaynakta_yok,(SELECT COUNT(*) FROM arsiv_gunluk) gunluk")}
  runs(){return this.q("SELECT * FROM arsiv_calisma ORDER BY run_id DESC")}
  /* Rapor düzeni: küpün son "guncelle" çalıştırmasının düzeni, yoksa son çalıştırmanın */
  mainLayout(kup){const r=this.one("SELECT duzen FROM arsiv_calisma WHERE kup=? ORDER BY CASE tur WHEN 'guncelle' THEN 0 ELSE 1 END, run_id DESC LIMIT 1",[kup]);return r?r.duzen:null}
  cubes(){return this.q("SELECT DISTINCT kup FROM arsiv_calisma ORDER BY kup").map(r=>r.kup)}
}

/* Rapor: küpteki yıllar + yalnız arşivde kalan eski yıllar; her satırda kaynak. Eklentideki ArsRapor ile aynı. */
function arsReport(store,kup,layout){
  layout=layout||store.mainLayout(kup);if(!layout)return null;
  const fields=layout.split(ARS_SEP_F);
  const rows=store.q("SELECT a.sid,a.rkey,a.yil,s.olcu,s.deger,s.durum,s.ilk_run FROM arsiv_anahtar a JOIN arsiv_satir s ON s.sid=a.sid WHERE a.kup=? AND a.duzen=?",[kup,layout]);
  const runT=new Map(store.q("SELECT run_id,zaman FROM arsiv_calisma").map(r=>[r.run_id,r.zaman]));
  const live=new Set(rows.filter(r=>r.durum==='aktif'&&r.yil!==null).map(r=>r.yil));
  const meas=[...new Set(rows.map(r=>r.olcu))].sort((a,b)=>a<b?-1:a>b?1:0);
  const by=new Map();
  for(const r of rows){
    const fromArc=r.durum!=='aktif';
    if(fromArc&&r.yil!==null&&live.has(r.yil))continue;      /* küpte yılı olan kalkmış satır rapora girmez */
    let o=by.get(r.rkey);if(!o){o={rkey:r.rkey,yil:r.yil,vals:{},kaynak:fromArc?'Arşiv':'Küp',giris:r.ilk_run};by.set(r.rkey,o)}
    o.vals[r.olcu]=r.deger;if(r.ilk_run<o.giris)o.giris=r.ilk_run;
  }
  const list=[...by.values()].sort((a,b)=>a.rkey<b.rkey?-1:a.rkey>b.rkey?1:0);
  const dimRows=list.map(o=>{const m=new Map(o.rkey.split(ARS_SEP_R).map(p=>p.split(ARS_SEP_F)));return fields.map(f=>m.get(f)??'')});
  const years=new Map();
  for(const o of list){const k=(o.yil??'?')+'\t'+o.kaynak;let y=years.get(k);if(!y){y={yil:o.yil,kaynak:o.kaynak,satir:0,top:{}};years.set(k,y)}y.satir++;for(const m of meas)y.top[m]=(y.top[m]||0)+(o.vals[m]??0)}
  const ys=[...years.values()].sort((a,b)=>(a.yil??0)-(b.yil??0)||(a.kaynak<b.kaynak?-1:1));
  return {kup,layout,fields,meas,rows:list.map((o,i)=>({dims:dimRows[i],vals:meas.map(m=>o.vals[m]??null),kaynak:o.kaynak,yil:o.yil,giris:runT.get(o.giris)||''})),years:ys,
    arcYears:[...new Set(list.filter(o=>o.kaynak==='Arşiv').map(o=>o.yil))].sort(),liveYears:[...live].sort()};
}

/* Yılı arşivle: ay alanında o yılın üyelerini tek tek çeker, her ayı arşive yazar, ayların toplamını yılın toplam çekimiyle karşılaştırır.
   src: {members(alan), getPage(alan), setPage(alan,[uyeler]), pull()} — demo küp ya da eklentide gerçek küp */
function arsYearArchive(store,src,monthField,year,zamanOf){
  const members=src.members(monthField).filter(m=>arsYearOf(m)===year);
  if(!members.length)return {year,months:[],error:'Bu yıla ait ay bulunamadı.'};
  const keep=src.getPage(monthField),months=[],sum={};
  try{
    members.forEach((m,i)=>{src.setPage(monthField,[m]);const p=src.pull();const res=store.apply(p,zamanOf(i),'yil_arsiv');
      const s={};for(const r of p.rows)for(const [k,v] of r.vals){const n=arsNum(v);if(n!==null){s[k]=(s[k]||0)+n;sum[k]=(sum[k]||0)+n}}
      months.push({uye:m,res,top:s})});
    src.setPage(monthField,members);const tp=src.pull(),tot={};
    for(const r of tp.rows)for(const [k,v] of r.vals){const n=arsNum(v);if(n!==null)tot[k]=(tot[k]||0)+n}
    const meas=[...new Set([...Object.keys(sum),...Object.keys(tot)])].sort();
    const cmp=meas.map(m=>{const a=sum[m]||0,b=tot[m]||0;return {olcu:m,aylar:a,yil:b,fark:a-b,tutuyor:Math.abs(a-b)<=1e-6*Math.max(1,Math.abs(b))}});
    return {year,months,cmp,ok:cmp.every(c=>c.tutuyor)};
  }finally{src.setPage(monthField,keep)}
}

/* Analizler (SQLite: CTE ve pencere fonksiyonları). Eklentide arşiv SQLite ise aynı sorgular çalışır. */
const ARS_QUERIES=[
  {id:'yil',ad:['Yıl ve kaynağa göre toplam (CTE)','Totals by year and source (CTE)'],sql:`WITH son AS (
  SELECT a.yil, s.olcu, s.deger,
         CASE s.durum WHEN 'aktif' THEN 'Küp' ELSE 'Arşiv' END AS kaynak
  FROM arsiv_satir s JOIN arsiv_anahtar a ON a.sid = s.sid
  WHERE a.kup = :kup AND a.duzen = :duzen
)
SELECT yil, olcu, kaynak, COUNT(*) AS satir, ROUND(SUM(deger), 2) AS toplam
FROM son GROUP BY yil, olcu, kaynak ORDER BY yil, olcu, kaynak`},
  {id:'lag',ad:['Dönemden döneme değişim (LAG)','Period-over-period change (LAG)'],sql:`WITH donemsel AS (
  SELECT b.deger AS donem, s.olcu, SUM(s.deger) AS toplam
  FROM arsiv_satir s
  JOIN arsiv_anahtar a ON a.sid = s.sid
  JOIN arsiv_boyut b ON b.sid = a.sid AND b.alan = :alan
  WHERE a.kup = :kup AND a.duzen = :duzen
  GROUP BY b.deger, s.olcu
)
SELECT donem, olcu, toplam,
       toplam - LAG(toplam) OVER w AS fark,
       ROUND(100.0 * (toplam - LAG(toplam) OVER w) / LAG(toplam) OVER w, 1) AS yuzde
FROM donemsel
WINDOW w AS (PARTITION BY olcu ORDER BY donem)
ORDER BY olcu, donem`},
  {id:'kum',ad:['Yıl içi kümülatif (SUM OVER)','Year-to-date running total (SUM OVER)'],sql:`WITH donemsel AS (
  SELECT a.yil, b.deger AS donem, s.olcu, SUM(s.deger) AS toplam
  FROM arsiv_satir s
  JOIN arsiv_anahtar a ON a.sid = s.sid
  JOIN arsiv_boyut b ON b.sid = a.sid AND b.alan = :alan
  WHERE a.kup = :kup AND a.duzen = :duzen
  GROUP BY a.yil, b.deger, s.olcu
)
SELECT yil, donem, olcu, toplam,
       SUM(toplam) OVER (PARTITION BY olcu, yil ORDER BY donem) AS yil_ici_kumulatif,
       RANK() OVER (PARTITION BY olcu, yil ORDER BY toplam DESC) AS yil_ici_sira
FROM donemsel ORDER BY olcu, yil, donem`},
  {id:'run',ad:['Çalıştırma günlüğü','Run log'],sql:`WITH g AS (
  SELECT run_id,
         SUM(tur = 'degisti') AS degisti, SUM(tur = 'kalkti') AS kalkti, SUM(tur = 'geri_geldi') AS geri_geldi
  FROM arsiv_gunluk GROUP BY run_id
)
SELECT c.run_id, c.zaman, c.kup, c.tur, c.filtreler, c.satir, c.yeni,
       COALESCE(g.degisti, 0) AS degisti, COALESCE(g.kalkti, 0) AS kalkti, COALESCE(g.geri_geldi, 0) AS geri_geldi
FROM arsiv_calisma c LEFT JOIN g ON g.run_id = c.run_id
ORDER BY c.run_id`},
  {id:'deg',ad:['Değer değişiklikleri (eski → yeni)','Value changes (old → new)'],sql:`SELECT g.zaman, g.run_id, replace(replace(a.rkey, char(30), ' | '), char(31), ' = ') AS kayit, g.olcu, g.eski, g.yeni,
       ROUND(g.yeni - g.eski, 2) AS fark
FROM arsiv_gunluk g JOIN arsiv_anahtar a ON a.sid = g.sid
WHERE g.tur = 'degisti' ORDER BY g.run_id, kayit, g.olcu`}
];
/* Dönem alanı: düzendeki alanlardan yıl veren ilki (rapordaki yıl kuralıyla aynı) */
function arsPeriodField(store,kup,layout){
  for(const f of layout.split(ARS_SEP_F)){const r=store.q("SELECT b.deger FROM arsiv_boyut b JOIN arsiv_anahtar a ON a.sid=b.sid WHERE a.kup=? AND a.duzen=? AND b.alan=? LIMIT 20",[kup,layout,f]);
    if(r.length&&r.every(x=>arsYearOf(x.deger)!==null))return f}
  return null;
}
function arsRunQuery(store,q,kup,layout){
  const st=store.db.prepare(q.sql);const p={};
  if(q.sql.includes(':kup'))p[':kup']=kup;if(q.sql.includes(':duzen'))p[':duzen']=layout;if(q.sql.includes(':alan'))p[':alan']=arsPeriodField(store,kup,layout)||'';
  st.bind(p);const cols=st.getColumnNames(),rows=[];while(st.step())rows.push(st.get());st.free();return {cols,rows};
}

/* Demo küp: 3 yıllık sentetik satış küpü (şirket verisi yok). Eklentideki DemoKup* ile aynı sayıları üretir.
   Park–Miller üreteci: tamsayı çarpımı 2^53 altında kaldığı için VBA Double ile birebir aynı. */
function arsPM(s){return (s*16807)%2147483647}
const ARS_DEMO={regions:['Akdeniz','Ege','İç Anadolu','Marmara'],groups:['Aydınlatma','Mobilya','Tekstil'],price:{'Aydınlatma':400,'Mobilya':1500,'Tekstil':250}};
function arsDemoCell(y,m,ri,gi,ver){
  let s=((y*13+m)*7+ri)*5+gi+1;s=arsPM(arsPM(s));
  let adet=20+(s%81);
  const reg=ARS_DEMO.regions[ri];
  if(ver>=2&&y===2026&&m===11&&reg==='Ege')adet+=5;          /* ay sonu düzeltmesi */
  if(ver>=2&&y===2025&&m===6&&reg==='Akdeniz')adet-=3;
  const g=ARS_DEMO.groups[gi];
  return [adet,adet*ARS_DEMO.price[g]+(s%997)];
}
class ArsDemoCube{
  constructor(){this.from=2024;this.to=2026;this.lastMonth=12;this.ver=1;this.layout='ana';this.page={'Ürün grubu':['(Tümü)']}}
  monthList(){const o=[];for(let y=this.from;y<=this.to;y++)for(let m=1;m<=(y===this.to?this.lastMonth:12);m++)o.push(y+'-'+String(m).padStart(2,'0'));return o}
  members(f){if(f==='Ay')return this.monthList();if(f==='Bölge')return ARS_DEMO.regions.slice();if(f==='Ürün grubu')return ARS_DEMO.groups.slice();return []}
  getPage(f){return (this.page[f]||['(Tümü)']).slice()}
  setPage(f,v){this.page[f]=v.slice()}
  /* Ana düzen: satırlarda Yıl, Ay, Bölge; filtrede Ürün grubu. Yıl arşivi düzeni: satırda Bölge; filtrede Ay ve Ürün grubu. */
  pull(){
    const gSel=this.page['Ürün grubu'],gIdx=gSel[0]==='(Tümü)'?ARS_DEMO.groups.map((_,i)=>i):gSel.map(g=>ARS_DEMO.groups.indexOf(g));
    const months=this.layout==='ana'?this.monthList():(this.page['Ay']||[]);
    const rows=[],filters=[['Ürün grubu',gSel.join(';')]];
    if(this.layout!=='ana')filters.push(['Ay',months.join(';')]);
    const agg=new Map();
    for(const mm of months){const y=+mm.slice(0,4),m=+mm.slice(5,7);
      ARS_DEMO.regions.forEach((reg,ri)=>{let a=0,c=0;for(const gi of gIdx){const [x,z]=arsDemoCell(y,m,ri,gi,this.ver);a+=x;c+=z}
        const k=this.layout==='ana'?[String(y),mm,reg].join('\t'):reg;
        const o=agg.get(k)||{a:0,c:0};o.a+=a;o.c+=c;agg.set(k,o)})}
    for(const [k,o] of agg){const p=k.split('\t');
      rows.push({dims:this.layout==='ana'?[['Yıl',p[0]],['Ay',p[1]],['Bölge',p[2]]]:[['Bölge',p[0]]],vals:[['Adet',o.a],['Ciro',o.c]]})}
    return {kup:'Satış küpü (demo)',filters,rows};
  }
}
/* Demo senaryosu: her adım bir çalıştırma (ya da yıl arşivi). Zamanlar sabit: hikâye Aralık 2026'dan Ocak 2027'ye geçer. */
const ARS_DEMO_STEPS=[
  {id:1,zaman:'2026-12-01 09:00:00',ad:['Küp bugün: 2024, 2025, 2026','The cube today: 2024, 2025, 2026'],
    run:(st,c)=>({res:st.apply(c.pull(),'2026-12-01 09:00:00','guncelle')})},
  {id:2,zaman:'2026-12-31 18:00:00',ad:['Ay sonu düzeltmesi: iki bölgede adet değişti','Month-end correction: units changed in two regions'],
    run:(st,c)=>{c.ver=2;return {res:st.apply(c.pull(),'2026-12-31 18:00:00','guncelle')}}},
  {id:3,zaman:'2026-12-31 18:30:00',ad:['Yıl kapanmadan 2024 ay ay arşivlenir','Before year-end, 2024 is archived month by month'],
    run:(st,c)=>{c.layout='yil';const y=arsYearArchive(st,c,'Ay',2024,i=>'2026-12-31 18:'+String(30+i).padStart(2,'0')+':00');c.layout='ana';return {year:y}}},
  {id:4,zaman:'2027-01-02 09:00:00',ad:['Yılbaşı: küp 2024\'ü sildi, Ocak 2027 geldi','New year: the cube dropped 2024, January 2027 arrived'],
    run:(st,c)=>{c.from=2025;c.to=2027;c.lastMonth=1;return {res:st.apply(c.pull(),'2027-01-02 09:00:00','guncelle')}}},
  {id:5,yaz:false,zaman:'2027-01-02 09:05:00',ad:['Rapor: 2024 arşivden geri gelir','Report: 2024 comes back from the archive'],
    run:(st)=>({rep:arsReport(st,'Satış küpü (demo)')})}
];
if(typeof module!=='undefined')module.exports={ARS_SCHEMA,arsKey,arsLayout,arsYearOf,arsRowYear,arsNormalize,arsDiff,ArsStore,arsReport,arsYearArchive,ARS_QUERIES,arsRunQuery,arsPeriodField,ArsDemoCube,ARS_DEMO_STEPS,arsDemoCell,ARS_SEP_F,ARS_SEP_R};
