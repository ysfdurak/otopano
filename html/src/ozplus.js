'use strict';
/* ---------- Özet: tek sayfa çıktı, elle hedef, sayının kaynağı, önceki rapor ----------
   Hepsi bu bilgisayarda kalır: hedef, önceki rapor ve düzeltmeler tarayıcı kaydına sütun yapısına göre yazılır. */

/* Sütun yapısının kısa imzası (sütun adı ve türü) */
function ozSigHash(){
  const s=STATE.columns.map(c=>c.name+':'+c.type).join('|');let h=0;
  for(let i=0;i<s.length;i++){h=(h*31+s.charCodeAt(i))|0}
  return (h>>>0).toString(36)+'_'+STATE.columns.length;
}
const ozLsGet=k=>{try{return JSON.parse(localStorage.getItem(k)||'null')}catch(e){return null}};
const ozLsSet=(k,v)=>{try{localStorage.setItem(k,JSON.stringify(v))}catch(e){}};

/* Sütun adına göre hatırlama (25 Aralık 2026): kullanıcı bir sütunu ana sayı seçince "bu ad toplanır / ortalaması alınır" bilgisi
   saklanır; aynı adı taşıyan sütun başka tabloda ya da dosyada yeniden sorulmaz. Yalnız olumlu seçim genellenir: "Kayıtları say"
   o sütunların hiçbir yerde ölçü olmadığı anlamına gelmez, o yüzden yalnız o tablonun kaydında kalır. Satır değil, yalnız ad saklanır. */
const OZ_COL_KEY='otopano.sutun';
const ozColMem=()=>{const m=ozLsGet(OZ_COL_KEY);return m&&typeof m==='object'&&!Array.isArray(m)?m:{}};
function ozColLearn(name,agg){if(!name||(agg!=='sum'&&agg!=='mean'))return;const m=ozColMem(),k=Object.keys(m);if(k.length>=500)delete m[k[0]];m[fold(name)]=agg;ozLsSet(OZ_COL_KEY,m)}
function ozColForget(){try{localStorage.removeItem(OZ_COL_KEY)}catch(e){}}

/* Elle hedef: dönem başına (dönemin başlangıç günü) */
const ozManKey=()=>'otopano.ozhedef.'+ozSigHash();
function ozManGet(p){const o=ozLsGet(ozManKey());const v=o&&o[p];return typeof v==='number'&&isFinite(v)&&v>0?v:null}
function ozManSet(p,v){const o=ozLsGet(ozManKey())||{};if(v===null)delete o[p];else o[p]=v;
  /* En çok 36 dönem saklanır */
  const ks=Object.keys(o).sort((a,b)=>Number(a)-Number(b));while(ks.length>36)delete o[ks.shift()];
  ozLsSet(ozManKey(),o)}
function ozManParse(t){
  t=String(t||'').trim().toLocaleLowerCase(LANG==='en'?'en':'tr');if(!t)return null;
  let k=1;const m=t.match(/\s*(mn|milyon|m|million|mlr|milyar|bn|billion|b|bin|k|thousand)\.?$/);
  if(m){const u=m[1];k=/^(mlr|milyar|bn|billion)$/.test(u)?1e9:/^(mn|milyon|m|million)$/.test(u)?1e6:LANG==='en'&&u==='b'?1e9:1e3;t=t.slice(0,m.index)}
  const v=parseNum(t,LANG==='en'?'.':',');
  return v===null||!isFinite(v)||v<=0?null:v*k;
}
function ozManRow(m){
  const inp=el('input',{type:'text',inputmode:'decimal',class:'oz-maninp',id:'ozManInp',value:m.manT?fmtNum(m.manT):'',placeholder:tt('ör. 1.250.000 ya da 1,25 Mn','e.g. 1,250,000 or 1.25M'),'aria-describedby':'ozManNote'});
  const msg=el('span',{class:'caption',id:'ozManNote',text:m.manT?'':tt('Kaydedince kart ve cümle hedefe göre hesaplanır.','Once saved, the card and sentence compare against it.')});
  const save=()=>{const v=ozManParse(inp.value);if(inp.value.trim()&&v===null){msg.textContent=tt('Sayı okunamadı.','Could not read the number.');inp.focus();return}ozManSet(m.cur,v);renderOzet()};
  inp.addEventListener('keydown',e=>{if(e.key==='Enter')save()});
  return el('div',{class:'oz-man oz-np'},
    el('label',{for:'ozManInp',text:tt(`Bu veride plan sütunu yok. ${m.period} için hedef:`,`This data has no plan column. Target for ${m.period}:`)}),
    inp,
    el('button',{class:'btn line',type:'button',text:m.manT?tt('Güncelle','Update'):tt('Hedefi kaydet','Save target'),onclick:save}),
    m.manT?el('button',{class:'btn line',type:'button',text:tt('Hedefi sil','Remove target'),onclick:()=>{ozManSet(m.cur,null);renderOzet()}}):null,
    msg);
}

/* ---------- Başlık ve yorum: çıktı yöneticiye hazır gitsin ----------
   Başlık sütun yapısına göre (gelecek ay da gelir), yorum yalnız o dönem için saklanır. */
const ozMetaKey=()=>'otopano.ozmeta.'+ozSigHash();
const ozTitleAuto=R=>R.tpl?ozTplName(R.tpl):R.profile==='stok'?tt('Durum özeti','Status summary'):tt('Yönetici özeti','Executive summary');
const ozTitle=R=>{const o=ozLsGet(ozMetaKey());return o&&typeof o.t==='string'&&o.t.trim()?o.t.slice(0,120):ozTitleAuto(R)};
const ozNoteGet=()=>{const o=ozLsGet(ozMetaKey());return o&&o.n&&typeof o.n[OZ.cur||0]==='string'?o.n[OZ.cur||0].slice(0,1000):''};
function ozMetaForm(R){
  const o=ozLsGet(ozMetaKey())||{},t=el('input',{type:'text',id:'ozTitleInp',maxlength:120,value:o.t||'',placeholder:ozTitleAuto(R)}),n=el('textarea',{id:'ozNoteInp',rows:3,maxlength:1000,placeholder:tt('ör. Marmara\'daki artış yeni mağazadan geliyor; Akdeniz için ay sonunda tekrar bakacağız.','e.g. The rise in Marmara comes from the new store; we will look at Akdeniz again at month end.')});
  n.value=ozNoteGet();
  const save=()=>{const x=ozLsGet(ozMetaKey())||{};x.t=t.value.trim();x.n=x.n||{};if(n.value.trim())x.n[OZ.cur||0]=n.value.trim();else delete x.n[OZ.cur||0];
    const ks=Object.keys(x.n).sort((a,b)=>Number(a)-Number(b));while(ks.length>24)delete x.n[ks.shift()];ozLsSet(ozMetaKey(),x);OZ.meta=false;renderOzet()};
  return el('div',{class:'oz-meta oz-np'},el('label',{for:'ozTitleInp',text:tt('Başlık','Title')}),t,el('label',{for:'ozNoteInp',text:tt('Yorumun','Your note')}),n,
    el('div',{class:'oz-acts'},el('button',{class:'btn main',type:'button',text:tt('Kaydet','Save'),onclick:save}),el('button',{class:'btn',type:'button',text:tt('Vazgeç','Cancel'),onclick:()=>{OZ.meta=false;renderOzet()}})));
}
/* ---------- Metin olarak kopyala ---------- */
function ozText(m,R){
  const L=[ozTitle(R),''],flat=(m.lead||[]).map(x=>Array.isArray(x)?x[0]:x.v).join('').trim();
  L.push(cap(flat),'');const note=ozNoteGet();if(note) L.push(note,'');
  m.cards.forEach(c=>L.push(`• ${c.l} (${trS(c.w)}): ${c.v}${c.d&&c.d[1]?` · ${String(trS(c.d[0])).trim()} ${c.d[1]}`:''}`));
  if(m.alerts.length){L.push('',tt('Dikkat edilecekler','Points to watch'));m.alerts.forEach(a=>L.push(`• ${a.k}: ${a.t}. ${a.m}${a.v}`))}
  L.push('',`${tt('Kaynak','Source')}: ${STATE.fileName||tt('veri','data')} · ${fmtInt(STATE.N)} ${tt('satır','rows')}${typeof filterText==='function'?' · '+trS(filterText()):''}${STATE.audit&&!STATE.audit.bad.length?' · '+tt('Rapordaki toplamlarla karşılaştırıldı, tutuyor','Checked against the totals in the report, all match'):''}`);
  return L.join('\n');
}
async function ozCopy(m,R,btn){
  const s=ozText(m,R);let ok=false;
  try{await navigator.clipboard.writeText(s);ok=true}catch(e){
    const a=el('textarea',{style:'position:fixed;left:-9999px'});a.value=s;document.body.append(a);a.select();try{ok=document.execCommand('copy')}catch(e2){}a.remove()}
  const t=btn.textContent;btn.textContent=ok?tt('Kopyalandı','Copied'):tt('Kopyalanamadı','Could not copy');setTimeout(()=>{btn.textContent=t},1800);
}

/* ---------- Önceki rapor: aynı sütun yapısı yeniden açılınca ---------- */
const ozHistKey=()=>'otopano.ozhist.'+ozSigHash();
const ozToday=()=>{const d=new Date();return d.getFullYear()+'-'+String(d.getMonth()+1).padStart(2,'0')+'-'+String(d.getDate()).padStart(2,'0')};
/* Yeni veri yüklenince bir kez: geçen seferki düzeltmeleri geri getir */
let OZ_MEM_COLS=null;
function ozMemApply(){
  if(OZ_MEM_COLS===STATE.columns) return;
  OZ_MEM_COLS=STATE.columns;OZ.memNote=null;
  const h=ozLsGet(ozHistKey());
  if(!h||!h.ov||!Object.keys(h.ov).length||Object.keys(OZ.ov).length) return;
  const names=[h.ov.main,h.ov.date,h.ov.target,h.ov.qty,h.ov.value,h.ov.price,h.ov.minL,h.ov.move,h.ov.expiry,h.ov.item,...(h.ov.dims||[])].filter(x=>typeof x==='string'&&x);
  if(names.every(n=>STATE.byName.has(n))){OZ.ov=JSON.parse(JSON.stringify(h.ov));OZ.memNote=1}
}
function ozHistStep(m){
  const now={d:ozToday(),p:m.period||'',v:typeof m.headV==='number'&&isFinite(m.headV)?m.headV:null,t:m.headV===null||m.headV===undefined?'':ozFmt(m.headV,m.headCol),n:m.cards[0]?m.cards[0].l:'',f:STATE.fileName||'',k:m.kind};
  const h=ozLsGet(ozHistKey())||{};
  let prev=h.prev||null;
  if(h.last&&h.last.d!==now.d) prev=h.last;
  ozLsSet(ozHistKey(),{last:now,prev,ov:OZ.ov});
  return {prev,now};
}
function ozHistNote(m){
  const {prev,now}=ozHistStep(m),out=[];
  if(prev&&prev.k===now.k&&prev.t){
    const [y,mo,d]=prev.d.split('-');const when=LANG==='en'?`${Number(mo)}/${Number(d)}/${y}`:`${d}.${mo}.${y}`;
    let ch='';if(prev.v&&now.v!==null&&now.v!==prev.v)ch=tt(` (${ozSignPct(now.v/prev.v-1)})`,` (${ozSignPct(now.v/prev.v-1)})`);
    out.push(tt(`Geçen sefer (${when}${prev.f&&prev.f!==now.f?', '+prev.f:''}): ${prev.p?prev.p+' için ':''}${prev.n} ${prev.t}. Şimdi: ${now.p?now.p+' için ':''}${now.t}${ch}.`,
      `Last time (${when}${prev.f&&prev.f!==now.f?', '+prev.f:''}): ${prev.n} ${prev.t}${prev.p?' for '+prev.p:''}. Now: ${now.t}${now.p?' for '+now.p:''}${ch}.`));
  }
  if(OZ.memNote&&Object.keys(OZ.ov).length) out.push(tt('Bu sütun yapısında geçen sefer yaptığın düzeltmeler yeniden uygulandı (“Düzelt” bölümünden “Otomatiğe dön” ile kaldırılır).','The corrections you made last time for this column layout were applied again (remove them with “Back to automatic” under “Fix”).'));
  return out.length?el('p',{class:'caption oz-hist'},out.join(' ')):null;
}

/* ---------- Sayının kaynağı ---------- */
function ozDrillPanel(c){
  const R=OZ.lastR||{},n=c.rows?ozCount(c.rows):0;
  const want=[R.date&&R.profile!=='stok'?R.date:null,R.item,...(R.dims||[]).slice(0,2),...(c.cols||[]),R.series?R.date:null].filter(x=>x&&x.values);
  const cols=[...new Set(want)].slice(0,8);
  const idx=[];if(c.rows)for(let i=0;i<STATE.N;i++)if(c.rows[i])idx.push(i);
  const sc=c.sort;
  if(sc)idx.sort((a,b)=>{const x=sc.values[a],y=sc.values[b];if(x===null||x===undefined)return 1;if(y===null||y===undefined)return -1;return c.asc?x-y:y-x});
  const show=idx.slice(0,50);
  const flt=typeof filterText==='function'?trS(filterText()):'';
  const kids=[el('h3',{text:tt('Bu sayı nereden geldi?','Where does this number come from?')+' · '+c.l}),
    ...(c.calc||[]).map(t=>el('p',{class:'oz-calc',text:t})),
    el('p',{class:'caption',text:flt})];
  if(cols.length&&show.length){
    kids.push(el('p',{class:'caption',text:sc?tt(`İlk ${fmtInt(show.length)} satır, ${sc.name} sütununa göre ${c.asc?'küçükten büyüğe':'büyükten küçüğe'} (toplam ${fmtInt(n)} satır).`,`First ${fmtInt(show.length)} rows by ${sc.name}, ${c.asc?'smallest':'largest'} first (${fmtInt(n)} rows in all).`):tt(`İlk ${fmtInt(show.length)} satır (toplam ${fmtInt(n)}).`,`First ${fmtInt(show.length)} rows (${fmtInt(n)} in all).`)}));
    kids.push(el('div',{class:'tw oz-drillt'},el('table',{class:'t'},
      el('thead',null,el('tr',null,cols.map(x=>el('th',{class:x.type==='number'?'n':'',text:x.name})))),
      el('tbody',null,show.map(i=>el('tr',null,cols.map(x=>el('td',{class:x.type==='number'?'n':'',text:cellText(x,x.values[i])}))))))));
  }
  kids.push(el('div',{class:'oz-acts'},
    n?el('button',{class:'btn line',type:'button',text:tt(`Bu ${fmtInt(n)} satırı Excel'e aktar`,`Export these ${fmtInt(n)} rows to Excel`),onclick:()=>{
      const all=STATE.columns.filter(x=>x.type!=='ignore'),aoa=[all.map(x=>x.name)];idx.forEach(i=>aoa.push(all.map(x=>xlCell(x,x.values[i]))));
      downloadBook(tt('Özet kaynağı ','Summary source ')+c.l,[{name:tt('Satırlar','Rows'),aoa,widths:all.map(x=>Math.min(30,x.name.length+6))}])}}):null,
    el('button',{class:'btn line',type:'button',text:tt('Kapat','Close'),onclick:()=>ozDrillClose(true)})));
  return el('section',{class:'oz-sec oz-drill oz-np',id:'ozDrill','aria-live':'polite'},kids);
}
function ozDrillClose(focus){
  const p=$('ozDrill');if(p)p.remove();
  const on=document.querySelector('.oz-card[aria-expanded="true"]');
  if(on){on.setAttribute('aria-expanded','false');if(focus)on.focus()}
  OZ.drill=null;
}
function ozDrillOpen(card,c,i){
  const was=OZ.drill===i;ozDrillClose(false);if(was)return;
  OZ.drill=i;card.setAttribute('aria-expanded','true');
  const host=card.closest('.oz-cards');host.after(ozDrillPanel(c));
}

/* ---------- Tek sayfa çıktı ---------- */
/* Özet ekranın kopyası: etkileşimli parçalar ve uzun tablolar çıkar, altına kaynak satırı eklenir */
function ozPrintClone(){
  const src=document.querySelector('#ozetPanel .oz');if(!src) return null;
  const k=src.cloneNode(true);
  k.querySelectorAll('.oz-np,.oz-mode,.oz-roles,.oz-tplban,button,select,input,details,.oz-tip').forEach(x=>x.remove());
  /* "Katmak için: Veriyi düzelt" yöneticiye değil, programı kullanana söylenir */
  k.querySelectorAll('.oz-out').forEach(x=>{x.textContent=x.textContent.split(tt(' Katmak',' To include'))[0]});
  k.querySelectorAll('[id]').forEach(x=>x.removeAttribute('id'));
  k.querySelectorAll('[tabindex]').forEach(x=>x.removeAttribute('tabindex'));
  k.querySelectorAll('.oz-card').forEach(x=>{x.removeAttribute('role');x.removeAttribute('aria-expanded')});
  const flt=typeof filterText==='function'?trS(filterText()):'';
  const d=new Date(),when=LANG==='en'?d.toLocaleDateString('en-GB'):d.toLocaleDateString('tr-TR');
  k.append(el('p',{class:'oz-foot',text:`${tt('Kaynak','Source')}: ${STATE.fileName||tt('veri','data')} · ${fmtInt(STATE.N)} ${tt('satır','rows')} · ${flt} · ${tt('Hazırlanma','Prepared')}: ${when} · Otopano`}));
  return k;
}
const OZ_PW=1000;
/* Yazdırma düzeni kurulur; dönen işlev eski hâline getirir */
function ozPrintPrep(){
  const k=ozPrintClone();if(!k) return null;
  const root=document.documentElement,theme=root.getAttribute('data-theme');
  const old=$('ozPrint');if(old)old.remove();
  const box=el('div',{id:'ozPrint'});box.append(k);document.body.append(box);
  if(theme==='dark') root.setAttribute('data-theme','light');
  /* A4 dikey, 10 mm kenar boşluğu: 718 × 1047 px; içerik 1000 px genişlikte dizilip sayfaya sığacak kadar küçültülür */
  const h=box.scrollHeight;box.style.zoom=String(Math.min(718/OZ_PW,1035/Math.max(1,h)));
  root.classList.add('printoz');
  let done=false;
  return ()=>{if(done)return;done=true;root.classList.remove('printoz');box.remove();if(theme==='dark')root.setAttribute('data-theme','dark')};
}
function ozPrint(){
  const end=ozPrintPrep();if(!end) return;
  /* PDF dosya adı: başlık ve kaynak */
  const dt=document.title;document.title=safeName(`${ozTitle(OZ.lastR||{})} - ${(STATE.fileName||'').replace(/\.[^.]+$/,'')}`);
  const after=()=>{window.removeEventListener('afterprint',after);document.title=dt;end()};
  window.addEventListener('afterprint',after);
  try{window.print()}finally{setTimeout(after,1500)}
}
/* Görsel: kopya SVG içine yerleştirilip tuvale çizilir (dış bağlantı yok, yalnız sayfanın kendi stilleri) */
function ozCssText(){
  let s='';for(const sh of document.styleSheets){try{for(const r of sh.cssRules)s+=r.cssText+'\n'}catch(e){}}
  return s;
}
function ozPng(btn){
  const k=ozPrintClone();if(!k) return Promise.resolve(null);
  const host=el('div',{id:'ozPrint',class:'ozimg'});host.append(k);document.body.append(host);
  const w=OZ_PW,h=Math.ceil(host.scrollHeight);host.remove();
  const xml=new XMLSerializer().serializeToString(k);
  const css=ozCssText().replace(/<\/style/gi,'<\\/style');
  const svg=`<svg xmlns="http://www.w3.org/2000/svg" width="${w}" height="${h}"><foreignObject x="0" y="0" width="100%" height="100%"><div xmlns="http://www.w3.org/1999/xhtml" id="ozPrint" class="ozimg" style="width:${w}px"><style>${css}</style>${xml}</div></foreignObject></svg>`;
  /* data: adresi: blob adresinden çizilen SVG tuvali kirletir, PNG alınamaz */
  const url='data:image/svg+xml;charset=utf-8,'+encodeURIComponent(svg);
  return new Promise(res=>{
    const img=new Image();
    img.onload=()=>{
      const sc=2,cv=document.createElement('canvas');cv.width=w*sc;cv.height=h*sc;
      const g=cv.getContext('2d');g.fillStyle='#ffffff';g.fillRect(0,0,cv.width,cv.height);g.scale(sc,sc);g.drawImage(img,0,0);
      try{cv.toBlob(b=>{if(!b){res(null);return}
        const u=URL.createObjectURL(b),a=el('a',{download:safeName((STATE.fileName||'Otopano').replace(/\.[^.]+$/,''))+tt('-ozet.png','-summary.png'),href:u});
        document.body.append(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(u),3000);res(b)},'image/png')}catch(e){img.onerror()}
    };
    img.onerror=()=>{if(btn)btn.after(el('span',{class:'finding',text:tt('Görsel oluşturulamadı; Tek sayfa PDF düğmesini kullan.','The image could not be made; use the One-page PDF button.')}));res(null)};
    img.src=url;
  });
}
