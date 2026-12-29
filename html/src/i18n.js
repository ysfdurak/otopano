'use strict';
/* Dil: Türkçe / İngilizce.
   Varsayılan: kayıtlı seçim, yoksa tarayıcı dili (tr ile başlıyorsa Türkçe, değilse İngilizce).
   Özet ve şablon modülleri metni doğrudan iki dilde üretir (tt). Geri kalan arayüz, ekrana gelen metni
   sözlükten çevirir (I18N_EN tam eşleşme + şablon kalıpları); kullanıcının verisine dokunulmaz (translate="no"). */
let LANG=(()=>{try{const s=localStorage.getItem('otopano.lang');if(s==='tr'||s==='en')return s}catch(e){}
  const l=((navigator.languages&&navigator.languages[0])||navigator.language||'tr').toLowerCase();return l.startsWith('tr')?'tr':'en'})();
const tt=(tr,en)=>LANG==='en'?en:tr;
/* Yüzde: Türkçede %12,5, İngilizcede 12.5% */
const pctS=s=>LANG==='en'?s+'%':'%'+s;
const I18N_LOC=()=>LANG==='en'?'en-GB':'tr-TR';
let I18N_EN={},I18N_PAT=[];
const I18N_CACHE=new Map();
function i18nInit(dict){
  I18N_EN={};I18N_PAT=[];
  Object.entries(dict||{}).forEach(([k,v])=>{
    if(!k.includes('${')){I18N_EN[k.trim()]=v;return}
    /* Kalıp: ${...} yerleri yakalanır, İngilizcede aynı ifadeler yeniden yerleştirilir */
    /* pctS İngilizcede yüzdeyi sona yazar ("12.5%"); anahtardaki "%${…}" o metni bulamıyordu. İşaret yakalanan parçaya dahil edilir. */
    const pct=new Set();k=k.replace(/%(\$\{[^}]*\})/g,(m,x)=>{pct.add(x);return x});pct.forEach(x=>{v=String(v).split(x+'%').join(x).split('%'+x).join(x)});
    const names=[];const rx=k.trim().split(/(\$\{[^}]*\})/).map(p=>{if(/^\$\{/.test(p)){names.push(p);return '(.+?)'}return p.replace(/[.*+?^${}()|[\]\\]/g,'\\$&')}).join('');
    let rep=String(v).trim();names.forEach((n,i)=>{rep=rep.split(n).join('$'+(i+1))});
    const lit=k.replace(/\$\{[^}]*\}/g,'').replace(/[^A-Za-zÇĞİÖŞÜçğıöşü]/g,'');
    if(names.length&&lit.length>=2) I18N_PAT.push([new RegExp('^'+rx+'$'),rep,lit.length,k.trim().split('${')[0]]);
  });
  /* Önce en çok sabit metin içeren kalıp denenir */
  I18N_PAT.sort((a,b)=>b[2]-a[2]);
}
/* Kullanıcının verisi (sütun adları, kategori değerleri) çevrilmez */
let I18N_COLS=[],I18N_USER=null,I18N_USER_KEY=null;
function i18nIsUser(k){
  if(typeof STATE==='undefined'||!STATE.columns) return false;
  if(I18N_USER_KEY!==STATE.columns){I18N_USER_KEY=STATE.columns;I18N_USER=new Set();I18N_CACHE.clear();I18N_COLS=STATE.columns.map(c=>c.name).filter(n=>/\s/.test(n)&&!/^Kaynak /.test(n)).sort((a,b)=>b.length-a.length).slice(0,20);
    STATE.columns.forEach(c=>{I18N_USER.add(c.name);if((c.type==='category'||c.type==='text')&&c.uniq<=2000){for(const v of c.values){if(v!==null&&v!==undefined&&I18N_USER.size<20000)I18N_USER.add(String(v))}}})}
  return I18N_USER.has(k);
}
function trS(s){
  if(LANG!=='en'||typeof s!=='string') return s;
  const k=s.trim();if(!k||!/[A-Za-zÇĞİÖŞÜçğıöşü]/.test(k)) return s;
  if(i18nIsUser(k)) return s;
  let v=I18N_CACHE.get(k);
  /* Cümlenin içindeki sütun adı ("İller ve Bölgeler") kalıplara bölünmesin */
  if(v===undefined&&I18N_COLS.length){const h=I18N_COLS.filter(n=>k.includes(n));if(h.length&&!k.includes('\u0001')){let q=k;h.forEach((n,i)=>{q=q.split(n).join('\u0001'+String.fromCharCode(97+i)+'\u0001')});let t=trS(q);h.forEach((n,i)=>{t=t.split('\u0001'+String.fromCharCode(97+i)+'\u0001').join(n)});v=t===k?null:t;I18N_CACHE.set(k,v)}}
  if(v===undefined){
    v=I18N_EN[k];
    if(v===undefined){for(const [rx,rep,,pre] of I18N_PAT){if(k.length>300&&(pre.length<4||!k.startsWith(pre))) continue;   /* uzun notta her kalıbı denemek saniyeler sürüyordu */
      const m=k.match(rx);if(m){
      /* Yakalanan parçalar da çevrilir (iç içe kalıp: "Tutar payı" gibi) */
      v=rep.replace(/\$(\d+)/g,(x,i)=>{const g=(m[+i]||'').replace(/^%([\d.,−-]+)$/,'$1%');return g===k?g:trS(g)});break}}}
    if(v===undefined){
      /* "Başlık: değer" gibi iki parçalı metin */
      const m=k.match(/^([^:]{2,60}):(\s.*)?$/);if(m&&i18nIsUser(m[1].trim())&&m[2]){const r=trS(m[2]);if(r!==m[2])v=m[1]+':'+r}
      else if(m&&I18N_EN[m[1]]!==undefined) v=I18N_EN[m[1]]+':'+(m[2]?trS(m[2]):'');
    }
    if(v===undefined) v=null;
    I18N_CACHE.set(k,v);
  }
  return v===null?s:s.replace(k,v);
}
const I18N_ORIG=new WeakMap(),I18N_ATTR=['title','placeholder','aria-label','alt'];
const i18nSkip=n=>{const e=n.nodeType===1?n:n.parentElement;return !!(e&&e.closest&&e.closest('[translate="no"],script,style,textarea,code,pre,.langsw'))};
function i18nNode(n){
  if(n.nodeType===3){
    if(i18nSkip(n)) return;
    const o=I18N_ORIG.has(n)?I18N_ORIG.get(n):n.nodeValue;const v=trS(o);
    if(v!==n.nodeValue){if(!I18N_ORIG.has(n))I18N_ORIG.set(n,o);n.nodeValue=v}
  }else if(n.nodeType===1){
    if(i18nSkip(n)) return;
    for(const a of I18N_ATTR){if(n.hasAttribute(a)){const key='@'+a,orig=n.dataset['i18o'+a.replace(/-/g,'')];const o=orig!==undefined?orig:n.getAttribute(a);const v=trS(o);if(v!==n.getAttribute(a)){if(orig===undefined)n.dataset['i18o'+a.replace(/-/g,'')]=o;n.setAttribute(a,v)}}}
    if(n.tagName==='INPUT'&&(n.type==='button'||n.type==='submit')){const v=trS(n.value);if(v!==n.value)n.value=v}
  }
}
function i18nApply(root){
  if(LANG!=='en'||!root) return;
  i18nNode(root);
  const w=document.createTreeWalker(root,NodeFilter.SHOW_TEXT|NodeFilter.SHOW_ELEMENT);
  let n;while((n=w.nextNode())) i18nNode(n);
}
let I18N_OBS=null;
function i18nWatch(){
  if(I18N_OBS){I18N_OBS.disconnect();I18N_OBS=null}
  if(LANG!=='en') return;
  I18N_OBS=new MutationObserver(ms=>{for(const m of ms){
    if(m.type==='characterData'){if(!I18N_ORIG.has(m.target)||I18N_ORIG.get(m.target)!==m.target.nodeValue)I18N_ORIG.delete(m.target);i18nNode(m.target)}
    else if(m.type==='attributes') i18nNode(m.target);
    else m.addedNodes.forEach(x=>x.nodeType===3?i18nNode(x):i18nApply(x))}});
  I18N_OBS.observe(document.body,{childList:true,subtree:true,characterData:true,attributes:true,attributeFilter:I18N_ATTR});
}
/* Türkçeye dönüşte durağan metinler eski hâline gelir */
function i18nRestore(){
  const w=document.createTreeWalker(document.body,NodeFilter.SHOW_TEXT|NodeFilter.SHOW_ELEMENT);let n;
  while((n=w.nextNode())){
    if(n.nodeType===3){if(I18N_ORIG.has(n)){n.nodeValue=I18N_ORIG.get(n);I18N_ORIG.delete(n)}}
    else for(const a of I18N_ATTR){const k='i18o'+a.replace(/-/g,'');if(n.dataset&&n.dataset[k]!==undefined){n.setAttribute(a,n.dataset[k]);delete n.dataset[k]}}
  }
}
/* Grafik başlıkları (tuval üzerinde çizildiği için) */
function i18nChartPlugin(){
  if(typeof Chart==='undefined'||Chart.__i18n) return;Chart.__i18n=1;
  Chart.register({id:'otoI18n',beforeUpdate(ch){if(LANG!=='en')return;const o=ch.options||{},p=o.plugins||{};
    if(p.title&&typeof p.title.text==='string')p.title.text=trS(p.title.text);
    if(p.subtitle&&typeof p.subtitle.text==='string')p.subtitle.text=trS(p.subtitle.text);
    Object.values(o.scales||{}).forEach(s=>{if(s&&s.title&&typeof s.title.text==='string')s.title.text=trS(s.title.text)});
    ((ch.data&&ch.data.datasets)||[]).forEach(d=>{if(typeof d.label==='string')d.label=trS(d.label)})}});
}
function setLang(l){
  if(l===LANG) return;
  LANG=l;try{localStorage.setItem('otopano.lang',l)}catch(e){}
  I18N_CACHE.clear();document.documentElement.lang=l;
  if(typeof i18nFormats==='function') i18nFormats();
  if(l==='tr'){if(I18N_OBS){I18N_OBS.disconnect();I18N_OBS=null}i18nRestore()}
  else{i18nApply(document.body);i18nWatch()}
  try{if(typeof renderAll==='function'&&typeof STATE!=='undefined'&&STATE.N) renderAll()}catch(e){console.error(e)}
  try{if(typeof renderOzet==='function'&&typeof MODE!=='undefined'&&MODE==='ozet') renderOzet()}catch(e){console.error(e)}
  try{if(typeof renderArsiv==='function'&&typeof MODE!=='undefined'&&MODE==='arsiv') renderArsiv().catch(e=>console.error(e))}catch(e){console.error(e)}
  try{if(typeof renderSubmodes==='function'&&typeof MODE!=='undefined') renderSubmodes(groupOf(MODE),MODE);if(typeof MODE!=='undefined'&&MODE==='check') renderCheck();if(typeof MODE!=='undefined'&&(MODE==='tools'||MODE==='compare')) renderTools()}catch(e){console.error(e)}
  document.querySelectorAll('.langsw button').forEach(b=>b.setAttribute('aria-pressed',b.dataset.l===LANG?'true':'false'));
  surumYaz();sayfaDili();
}
/* Sekme başlığı ve açılıştaki örnek rapor (süs): sayı yazımı da dile uyar */
function sayfaDili(){
  document.title=tt('Otopano · Excel raporunu yöneticiye hazır özete çevir','Otopano · Turn your Excel report into a summary ready for your manager');
  document.querySelectorAll('.ba td').forEach(e=>{if(/^\d+[.,]\d{3}$/.test(e.textContent)) e.textContent=e.textContent.replace(/[.,]/,LANG==='en'?',':'.')});
  const y=document.getElementById('baYuzde');if(y) y.textContent=LANG==='en'?'+3.7%':'+%3,7';
}
/* Diğer menüsündeki sürüm satırı: numara ve tarih derlemede package.json'dan gelir */
function surumYaz(){
  const e=document.getElementById('surum');if(!e) return;
  const [y,a,g]=e.dataset.tarih.split('-');
  e.textContent=tt(`Sürüm ${e.dataset.no} · ${g}.${a}.${y}`,`Version ${e.dataset.no} · ${new Date(Date.UTC(+y,+a-1,+g)).toLocaleDateString('en-GB',{day:'numeric',month:'short',year:'numeric',timeZone:'UTC'})}`);
}
function i18nStart(){
  document.documentElement.lang=LANG;i18nChartPlugin();
  document.querySelectorAll('.langsw').forEach(sw=>sw.addEventListener('click',e=>{const b=e.target.closest('button[data-l]');if(b)setLang(b.dataset.l)}));
  document.querySelectorAll('.langsw button').forEach(b=>b.setAttribute('aria-pressed',b.dataset.l===LANG?'true':'false'));
  surumYaz();sayfaDili();
  if(LANG==='en'){i18nApply(document.body);i18nWatch()}
}
