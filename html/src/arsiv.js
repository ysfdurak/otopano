/* Küp arşivi: arayüz, saklama ve yedek. Kurallar arsiv_core.js'de (eklentideki Otoarsiv.vba ile aynı).
   Saklama: varsayılan bu tarayıcı (IndexedDB). İstenirse bir klasöre bağlanır: arşiv otopano_arsiv.sqlite,
   her çalıştırmadan önce Yedek/ altına zaman damgalı kopya. Klasör bağlanamazsa yedekler tarayıcıda tutulur (son 20). */
'use strict';
const ARSV={SQL:null,mine:null,demo:null,cube:null,step:0,results:[],src:'demo',dir:null,dirName:'',note:'',backups:[],demoBackups:0,qOut:{}};
const ARS_FILE='otopano_arsiv.sqlite',ARS_KEEP=20;
function arsWasm(){const b=atob(SQLJS_WASM_B64),u=new Uint8Array(b.length);for(let i=0;i<b.length;i++)u[i]=b.charCodeAt(i);return u}
async function arsSql(){if(!ARSV.SQL)ARSV.SQL=await initSqlJs({wasmBinary:arsWasm()});return ARSV.SQL}
/* IndexedDB: anahtar-değer */
function arsIdb(){return new Promise((ok,no)=>{const r=indexedDB.open('otopano-arsiv',1);r.onupgradeneeded=()=>r.result.createObjectStore('kv');r.onsuccess=()=>ok(r.result);r.onerror=()=>no(r.error)})}
async function arsKv(op,key,val){const db=await arsIdb();return new Promise((ok,no)=>{const tx=db.transaction('kv',op==='get'||op==='keys'?'readonly':'readwrite'),s=tx.objectStore('kv');
  const r=op==='get'?s.get(key):op==='set'?s.put(val,key):op==='del'?s.delete(key):s.getAllKeys();/* Depo dolduysa tarayıcı bunu işlem kapanırken söyler; istek başarısı yetmez */
  tx.oncomplete=()=>ok(r.result);tx.onerror=tx.onabort=()=>no(tx.error||r.error)})}
const arsStamp=()=>{const d=new Date(),p=n=>String(n).padStart(2,'0');return `${d.getFullYear()}-${p(d.getMonth()+1)}-${p(d.getDate())} ${p(d.getHours())}:${p(d.getMinutes())}:${p(d.getSeconds())}`};
const arsFileStamp=z=>z.replace(/[-:]/g,'').replace(' ','_');

/* Kendi arşivin: klasörden ya da tarayıcıdan açılır */
async function arsOpenMine(){
  if(ARSV.mine)return ARSV.mine;
  const SQL=await arsSql(),bytes=await arsOku();
  ARSV.mine=new ArsStore(bytes?new SQL.Database(bytes):new SQL.Database());
  await arsLoadBackups();return ARSV.mine;
}
/* Saklanan arşivin şimdiki hâli: klasör bağlıysa oradan, değilse tarayıcıdan */
async function arsOku(){
  let bytes=null;
  try{const h=await arsKv('get','klasor');if(h&&(await h.queryPermission({mode:'readwrite'}))==='granted'){ARSV.dir=h;ARSV.dirName=h.name;
    try{const f=await(await h.getFileHandle(ARS_FILE)).getFile();bytes=new Uint8Array(await f.arrayBuffer())}catch(e){}}}catch(e){}
  if(!bytes){try{bytes=await arsKv('get','ana')}catch(e){}}
  return bytes;
}
/* Arşivi değiştiren her iş tek sekmede yürür ve önce saklanan hâli yeniden okur. Her sekme açılıştaki kopyasını yazıyordu:
   ikinci sekmenin kaydı birincininkini siliyordu. Okunamazsa bellekteki kopyayla sürer. */
async function arsSirayla(is){
  const kos=async()=>{const once=await arsOpenMine(),b=await arsOku();if(b){const SQL=await arsSql();ARSV.mine=new ArsStore(new SQL.Database(b))}else ARSV.mine=once;return is(ARSV.mine)};
  return navigator.locks?navigator.locks.request('otopano-arsiv',kos):kos();
}
async function arsLoadBackups(){
  if(ARSV.dir){ARSV.backups=[];try{const y=await ARSV.dir.getDirectoryHandle('Yedek',{create:true});for await(const [n] of y.entries())if(n.endsWith('.sqlite'))ARSV.backups.push(n)}catch(e){}}
  else{try{ARSV.backups=(await arsKv('keys')).filter(k=>String(k).startsWith('yedek:')).map(String)}catch(e){ARSV.backups=[]}}
  ARSV.backups.sort().reverse();
}
/* Her çalıştırmadan önce: arşivin o anki hâli yedeklenir; en yeni ARS_KEEP yedek kalır */
async function arsBackup(store){
  const has=(store.one("SELECT COUNT(*) n FROM arsiv_calisma")||{n:0}).n>0;if(!has)return null;
  const bytes=store.db.export(),name=`otopano_arsiv_${arsFileStamp(arsStamp())}.sqlite`;
  if(ARSV.dir){const y=await ARSV.dir.getDirectoryHandle('Yedek',{create:true});const w=await(await y.getFileHandle(name,{create:true})).createWritable();await w.write(bytes);await w.close()}
  else await arsKv('set','yedek:'+name,bytes);
  await arsLoadBackups();
  for(const old of ARSV.backups.slice(ARS_KEEP)){try{if(ARSV.dir)await(await ARSV.dir.getDirectoryHandle('Yedek')).removeEntry(old);else await arsKv('del',old)}catch(e){}}
  await arsLoadBackups();return name;
}
async function arsSave(store){
  const bytes=store.db.export();await arsKv('set','ana',bytes);
  if(ARSV.dir){const w=await(await ARSV.dir.getFileHandle(ARS_FILE,{create:true})).createWritable();await w.write(bytes);await w.close()}
}
/* Bir çekimi kendi arşivine yaz: önce yedek, sonra tek işlemde yazım, sonra kaydet */
async function arsWriteMine(pull,tur){
  return arsSirayla(async st=>{const bk=await arsBackup(st);const res=st.apply(pull,arsStamp(),tur);await arsSave(st);return {res,bk}});
}

/* Açık tablodan çekim: metin, tarih ve yıl gibi duran sayılar alan; diğer sayılar ölçü (başlığa bakılmaz) */
function arsPullFromTable(kup,ftext){
  const cols=STATE.columns||[],N=STATE.N||0;
  const isYearCol=c=>c.type==='number'&&c.values.every(v=>v===null||(Number.isInteger(v)&&v>=1900&&v<=2099));
  const dimC=cols.filter(c=>c.type!=='number'||isYearCol(c)),meas=cols.filter(c=>c.type==='number'&&!isYearCol(c));
  const fmtD=(c,v)=>{if(v===null||v===undefined)return '';if(c.type==='date'){const d=new Date(v);return d.toISOString().slice(0,10)}return String(v)};
  const filters=String(ftext||'').split(';').map(x=>x.split('=')).filter(x=>x.length===2&&x[0].trim()).map(([a,b])=>[a.trim(),b.trim()]);
  /* Aynı alan değerleriyle birden çok satır varsa (ham döküm) ölçüler toplanır: küpteki toplamla aynı mantık */
  const by=new Map();let dup=0;
  for(let i=0;i<N;i++){const dims=dimC.map(c=>[c.name,fmtD(c,c.values[i])]),k=JSON.stringify(dims),r=by.get(k);
    if(!r){by.set(k,{dims,vals:meas.map(c=>[c.name,c.values[i]])});continue}
    dup++;r.vals.forEach((x,j)=>{const v=meas[j].values[i];if(typeof v==='number')x[1]=(typeof x[1]==='number'?x[1]:0)+v})}
  return {kup,filters,rows:[...by.values()],dup,dimNames:dimC.map(c=>c.name),measNames:meas.map(c=>c.name)};
}

/* Demo: ayrı, bellekte duran arşiv (kendi arşivine dokunmaz) */
async function arsDemoReset(){const SQL=await arsSql();ARSV.demo=new ArsStore(new SQL.Database());ARSV.cube=new ArsDemoCube();ARSV.step=0;ARSV.results=[];ARSV.demoBackups=0;ARSV.qOut={}}
async function arsDemoNext(){
  if(!ARSV.demo)await arsDemoReset();
  const s=ARS_DEMO_STEPS[ARSV.step];if(!s)return;
  if(s.yaz!==false&&(ARSV.demo.one("SELECT COUNT(*) n FROM arsiv_calisma")||{n:0}).n>0)ARSV.demoBackups++;   /* yazan adımdan önce yedek (eklentide dosya kopyası) */
  ARSV.results.push({s,r:s.run(ARSV.demo,ARSV.cube),yedek:s.yaz!==false&&ARSV.step>0?ARSV.demoBackups:0});ARSV.step++;
}

/* ---------- Görünüm ---------- */
const arsT=a=>tt(a[0],a[1]);
const arsN=v=>v===null||v===undefined?'':typeof v==='number'?fmtNum(v):String(v);
function arsTable(head,rows,numCols){
  const nc=new Set(numCols||[]);
  return el('div',{class:'tw'},el('table',{class:'ars-t'},el('thead',null,el('tr',null,head.map((h,i)=>el('th',{class:nc.has(i)?'n':'',text:h})))),
    el('tbody',null,rows.map(r=>el('tr',null,r.map((v,i)=>el('td',{class:nc.has(i)?'n':'',text:arsN(v)})))))));
}
function arsRunLine(x){return tt(`${fmtInt(x.satir)} değer okundu: ${fmtInt(x.yeni)} yeni, ${fmtInt(x.degisen)} değişen, ${fmtInt(x.kalkan)} kaynaktan kalkan, ${fmtInt(x.geri)} geri gelen.`,
  `${fmtInt(x.satir)} values read: ${fmtInt(x.yeni)} new, ${fmtInt(x.degisen)} changed, ${fmtInt(x.kalkan)} removed at source, ${fmtInt(x.geri)} returned.`)}
function arsYearBox(y){
  if(y.error)return el('p',{class:'finding',text:y.error});
  return el('div',null,el('p',{class:'finding',text:tt(`${y.year}: ${y.months.length} ay tek tek çekildi ve arşive yazıldı. Ayların toplamı yılın toplamıyla ${y.ok?'tutuyor':'TUTMUYOR'}.`,`${y.year}: ${y.months.length} months pulled one by one and archived. Monthly totals ${y.ok?'match':'DO NOT match'} the year total.`)}),
    arsTable([tt('Ölçü','Measure'),tt('Ayların toplamı','Sum of months'),tt('Yıl toplamı','Year total'),tt('Fark','Difference'),tt('Durum','Status')],
      y.cmp.map(c=>[c.olcu,c.aylar,c.yil,c.fark,c.tutuyor?tt('Tutuyor','Matches'):tt('Tutmuyor','Mismatch')]),[1,2,3]));
}
function arsReportBox(rep,limit){
  if(!rep)return el('p',{class:'finding',text:tt('Bu arşivde henüz rapor kurulacak çekim yok.','No pulls to report on yet.')});
  const head=rep.fields.concat(rep.meas,[tt('Kaynak','Source'),tt('Arşive giriş','Archived on')]);
  const rows=rep.rows.map(r=>r.dims.concat(r.vals,[r.kaynak==='Arşiv'?tt('Arşiv','Archive'):tt('Küp','Cube'),r.giris]));
  const arc=rows.filter((r,i)=>rep.rows[i].kaynak==='Arşiv');
  const show=(limit?arc.slice(0,limit).concat(rows.filter((r,i)=>rep.rows[i].kaynak!=='Arşiv').slice(0,Math.max(0,limit-Math.min(limit,arc.length)))):rows);
  const nums=rep.meas.map((_,i)=>rep.fields.length+i);
  return el('div',null,
    el('p',{class:'finding',text:tt(`Küpteki yıllar: ${rep.liveYears.join(', ')||'-'}. Yalnız arşivde kalan yıllar: ${rep.arcYears.join(', ')||'yok'}. ${fmtInt(rep.rows.length)} satır.`,`Years in the cube: ${rep.liveYears.join(', ')||'-'}. Years only in the archive: ${rep.arcYears.join(', ')||'none'}. ${fmtInt(rep.rows.length)} rows.`)}),
    el('h4',{text:tt('Yıllara göre','By year')}),
    arsTable([tt('Yıl','Year'),tt('Kaynak','Source'),tt('Satır','Rows')].concat(rep.meas),rep.years.map(y=>[y.yil==null?'?':String(y.yil),y.kaynak==='Arşiv'?tt('Arşiv','Archive'):tt('Küp','Cube'),y.satir].concat(rep.meas.map(m=>y.top[m]))),[2].concat(rep.meas.map((_,i)=>3+i))),
    el('h4',{text:tt('Satırlar','Rows')+(limit&&rows.length>limit?tt(` (ilk ${limit}, arşivden gelenler önde)`,` (first ${limit}, archived first)`):'')}),
    arsTable(head,show,nums),
    el('div',{class:'fxactions'},el('button',{class:'btn line',type:'button',text:tt('Raporu Excel\'e aktar','Export report to Excel'),onclick:()=>arsExportReport(rep)})));
}
function arsExportReport(rep){
  const head=rep.fields.concat(rep.meas,[tt('Kaynak','Source'),tt('Arşive giriş','Archived on')]);
  const aoa=[head].concat(rep.rows.map(r=>r.dims.concat(r.vals,[r.kaynak==='Arşiv'?tt('Arşiv','Archive'):tt('Küp','Cube'),r.giris])));
  const ya=[[tt('Yıl','Year'),tt('Kaynak','Source'),tt('Satır','Rows')].concat(rep.meas)].concat(rep.years.map(y=>[y.yil,y.kaynak==='Arşiv'?tt('Arşiv','Archive'):tt('Küp','Cube'),y.satir].concat(rep.meas.map(m=>y.top[m]))));
  downloadBook(tt('Arşiv raporu','Archive report')+' '+rep.kup,[{name:tt('Rapor','Report'),aoa},{name:tt('Yıllar','Years'),aoa:ya}]);
}
function arsQueriesBox(store){
  const kup=store.cubes()[0];if(!kup)return el('p',{class:'finding',text:tt('Önce arşive bir çekim yaz.','Archive a pull first.')});
  const lay=store.mainLayout(kup);
  return el('div',null,ARS_QUERIES.map(q=>{const out=ARSV.qOut[ARSV.src+q.id];
    return el('details',{class:'ars-q',open:!!out},el('summary',{text:arsT(q.ad)}),el('pre',{class:'ars-sql',text:q.sql}),
      el('div',{class:'fxactions'},el('button',{class:'btn line',type:'button',text:tt('Sorguyu çalıştır','Run query'),onclick:()=>{try{ARSV.qOut[ARSV.src+q.id]=arsRunQuery(store,q,kup,lay)}catch(e){ARSV.qOut[ARSV.src+q.id]={err:e.message}}renderArsiv()}})),
      out?(out.err?el('p',{class:'finding',text:out.err}):arsTable(out.cols,out.rows.slice(0,60),out.cols.map((c,i)=>typeof (out.rows[0]||[])[i]==='number'?i:-1))):'')}));
}
function arsRunsBox(store){
  const r=store.runs();if(!r.length)return el('p',{class:'finding',text:tt('Henüz çalıştırma yok.','No runs yet.')});
  return arsTable([tt('No','No'),tt('Zaman','Time'),tt('Küp','Cube'),tt('Tür','Type'),tt('Filtreler','Filters'),tt('Okunan','Read'),tt('Yeni','New'),tt('Değişen','Changed'),tt('Kalkan','Removed'),tt('Geri gelen','Returned')],
    r.map(x=>[x.run_id,x.zaman,x.kup,x.tur,x.filtreler,x.satir,x.yeni,x.degisen,x.kalkan,x.geri]),[0,5,6,7,8,9]);
}
async function renderArsiv(){
  const box=$('arsivPanel');if(!box)return;
  if(!ARSV.demo)await arsDemoReset();
  const mine=ARSV.src==='mine'?await arsOpenMine():null,store=ARSV.src==='demo'?ARSV.demo:mine;
  box.replaceChildren();
  box.append(el('div',{class:'fxhead'},el('h2',{text:tt('Küp arşivi','Cube archive')})),
    el('p',{class:'lead',text:tt('Küpten her çekilen veri arşive yazılır: yeni satır eklenir, değişen güncellenir ve eski/yeni değeri günlüğe yazılır, küpten kalkan silinmez, işaretlenir. Küp eski yılı silse de raporda o yıl arşivden gelir.','Every pull from the cube is written to the archive: new rows are added, changed values are updated with old/new logged, rows removed at the source are flagged, not deleted. Even after the cube drops an old year, the report brings it back from the archive.')}),
    el('div',{class:'perfbar',role:'group'},[['demo',tt('Demo arşivi','Demo archive')],['mine',tt('Kendi arşivim','My archive')]].map(([k,t])=>el('button',{class:'chip'+(ARSV.src===k?' on':''),type:'button','aria-pressed':String(ARSV.src===k),text:t,onclick:()=>{ARSV.src=k;renderArsiv()}}))));
  if(ARSV.src==='demo'){
    const steps=el('ol',{class:'ars-steps'},ARS_DEMO_STEPS.map((s,i)=>{const done=ARSV.results[i];
      return el('li',{class:done?'done':i===ARSV.step?'now':''},el('b',{text:arsT(s.ad)}),el('span',{class:'caption',text:' · '+s.zaman}),
        done?arsStepOut(done):'')}));
    box.append(el('section',{class:'ars-card'},el('h3',{text:tt('Portföy demosu: 3 yıllık sentetik küp','Portfolio demo: 3-year synthetic cube')}),
      el('p',{class:'finding',text:tt('Kurgusal bir satış küpü: 2024–2026, 4 bölge, 3 ürün grubu. Şirket verisi yok. Adımları sırayla çalıştır.','A fictional sales cube: 2024–2026, 4 regions, 3 product groups. No company data. Run the steps in order.')}),
      steps,el('div',{class:'fxactions'},
        ARSV.step<ARS_DEMO_STEPS.length?el('button',{class:'btn main',type:'button',id:'arsNext',text:tt(`${ARSV.step+1}. adımı çalıştır`,`Run step ${ARSV.step+1}`),onclick:async()=>{await arsDemoNext();renderArsiv()}}):'',
        el('button',{class:'btn line',type:'button',text:tt('Baştan başla','Start over'),onclick:async()=>{await arsDemoReset();renderArsiv()}}))));
  }else{
    const S=mine.stats();
    const where=ARSV.dir?tt(`Klasör: ${ARSV.dirName} (${ARS_FILE}, yedekler Yedek/ altında)`,`Folder: ${ARSV.dirName} (${ARS_FILE}, backups in Yedek/)`):tt('Bu tarayıcı (yedekler de burada, son 20)','This browser (backups here too, last 20)');
    const kup=el('input',{type:'text',id:'arsKup',value:(MODEL&&MODEL.tables&&MODEL.tables[0]&&String(MODEL.tables[0].file||'').replace(/\.[a-z0-9]+$/i,''))||tt('Küp','Cube'),'aria-label':tt('Küp adı','Cube name')});
    const flt=el('input',{type:'text',id:'arsFlt',placeholder:tt('Filtreler: Yıl=2026; Bölge=Ege','Filters: Year=2026; Region=Aegean'),'aria-label':tt('Filtreler','Filters')});
    box.append(el('section',{class:'ars-card'},el('h3',{text:tt('Arşivin','Your archive')}),
      el('p',{class:'finding',text:where+' · '+tt(`${fmtInt(S.calisma)} çalıştırma, ${fmtInt(S.aktif)} küpte olan, ${fmtInt(S.kaynakta_yok)} yalnız arşivde kalan değer.`,`${fmtInt(S.calisma)} runs, ${fmtInt(S.aktif)} values in the cube, ${fmtInt(S.kaynakta_yok)} only in the archive.`)}),
      ARSV.note?el('p',{class:'finding',role:'status',text:ARSV.note}):'',
      el('div',{class:'ars-form'},el('label',null,tt('Küp adı','Cube name'),kup),el('label',null,tt('Filtreler (alan=değer; ...)','Filters (field=value; ...)'),flt),
        el('button',{class:'btn main',type:'button',id:'arsWrite',text:tt('Açık tabloyu arşive yaz','Archive the open table'),onclick:async()=>{
          const p=arsPullFromTable(kup.value.trim()||'Küp',flt.value);
          if(!p.rows.length||!p.measNames.length){ARSV.note=tt('Bu tabloda ölçü olacak sayı sütunu yok.','This table has no numeric column to use as a measure.');renderArsiv();return}
          const {res,bk}=await arsWriteMine(p,'dosya');ARSV.note=arsRunLine(res)+(p.dup?tt(` Aynı alan değerlerine sahip ${fmtInt(p.dup)} satır toplanarak yazıldı.`,` ${fmtInt(p.dup)} rows with identical field values were summed.`):'')+(bk?tt(' Önce yedek alındı: ',' Backed up first: ')+bk:'');renderArsiv()}})),
      el('p',{class:'caption',text:tt('Gerçek küpten "Uygula ve güncelle" sonrası arşivleme Excel eklentisinde kendiliğinden yapılır. Burada küpten aldığın bir PivotTable dökümünü (düz tablo) aynı kurallarla arşive yazabilirsin. Yılı ay ay arşivlemek küp bağlantısı ister: eklentide.','In the Excel add-in, archiving after "Apply and update" on a real cube is automatic. Here you can archive a PivotTable dump (flat table) with the same rules. Archiving a year month by month needs the cube connection: use the add-in.')}),
      el('div',{class:'fxactions'},
        'showDirectoryPicker' in window?el('button',{class:'btn line',type:'button',text:ARSV.dir?tt('Başka klasör seç','Pick another folder'):tt('Arşiv klasörü bağla','Link an archive folder'),onclick:async()=>{try{const h=await showDirectoryPicker({mode:'readwrite'});await arsKv('set','klasor',h);ARSV.mine=null;ARSV.dir=null;await arsOpenMine();ARSV.note=tt('Klasör bağlandı.','Folder linked.')}catch(e){}renderArsiv()}}):'',
        el('button',{class:'btn line',type:'button',text:tt('Arşivi indir (.sqlite)','Download archive (.sqlite)'),onclick:()=>{const u=URL.createObjectURL(new Blob([mine.db.export()],{type:'application/x-sqlite3'}));const a=el('a',{href:u,download:ARS_FILE});document.body.append(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(u),2000)}}),
        el('label',{class:'btn line'},tt('Arşiv dosyası aç','Open archive file'),el('input',{type:'file',accept:'.sqlite,.db',hidden:true,onchange:async e=>{const f=e.target.files[0];if(!f)return;const SQL=await arsSql();const st=new ArsStore(new SQL.Database(new Uint8Array(await f.arrayBuffer())));
          await arsSirayla(async eski=>{await arsBackup(eski);ARSV.mine=st;await arsSave(st)});ARSV.note=tt(`${f.name} açıldı; önceki arşiv yedeklendi.`,`${f.name} opened; the previous archive was backed up.`);renderArsiv()}}))),
      ARSV.backups.length?el('details',null,el('summary',{text:tt(`Yedekler (${ARSV.backups.length})`,`Backups (${ARSV.backups.length})`)}),el('ul',{class:'ars-bk'},ARSV.backups.map(b=>el('li',null,b.replace(/^yedek:/,''),' ',
        ARSV.dir?'':el('button',{class:'btn line',type:'button',text:tt('Geri yükle','Restore'),onclick:async()=>{const bytes=await arsKv('get',b);const SQL=await arsSql();await arsSirayla(async eski=>{await arsBackup(eski);ARSV.mine=new ArsStore(new SQL.Database(bytes));await arsSave(ARSV.mine)});ARSV.note=tt('Yedek geri yüklendi; geri yüklemeden önceki hâl de yedeklendi.','Backup restored; the state before restoring was backed up too.');renderArsiv()}}))))):''));
  }
  const kup=store.cubes()[0];
  box.append(el('section',{class:'ars-card'},el('h3',{text:tt('Rapor: küp ve arşiv birlikte','Report: cube and archive together')}),arsReportBox(kup?arsReport(store,kup):null,ARSV.src==='demo'?24:200)),
    el('section',{class:'ars-card'},el('h3',{text:tt('Analizler (SQLite: CTE ve pencere fonksiyonları)','Analyses (SQLite: CTEs and window functions)')}),arsQueriesBox(store)),
    el('section',{class:'ars-card'},el('h3',{text:tt('Çalıştırma kayıtları','Run log')}),arsRunsBox(store)));
}
function arsStepOut(d){
  const r=d.r,parts=[];
  if(d.yedek)parts.push(el('div',{class:'caption',text:tt(`Önce arşivin yedeği alındı (${d.yedek}. yedek).`,`The archive was backed up first (backup ${d.yedek}).`)}));
  if(r.res)parts.push(el('div',{class:'finding',text:arsRunLine(r.res)}));
  if(r.res&&r.res.degisen){const g=ARSV.demo.q("SELECT replace(replace(a.rkey,char(30),' | '),char(31),' = ') k,g.olcu,g.eski,g.yeni FROM arsiv_gunluk g JOIN arsiv_anahtar a ON a.sid=g.sid WHERE g.run_id=? AND g.tur='degisti' ORDER BY k,g.olcu",[r.res.run_id]);
    parts.push(arsTable([tt('Kayıt','Record'),tt('Ölçü','Measure'),tt('Eski','Old'),tt('Yeni','New')],g.map(x=>[x.k,x.olcu,x.eski,x.yeni]),[2,3]))}
  if(r.res&&r.res.kalkan)parts.push(el('div',{class:'caption',text:tt(`${fmtInt(r.res.kalkan)} değer küpten kalktı: silinmedi, "kaynakta yok" diye işaretlendi.`,`${fmtInt(r.res.kalkan)} values left the cube: not deleted, flagged as "not in source".`)}));
  if(r.year)parts.push(arsYearBox(r.year));
  if(r.rep)parts.push(arsReportBox(r.rep,24));
  return el('div',{class:'ars-out'},parts);
}
