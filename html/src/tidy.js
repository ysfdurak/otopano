'use strict';
/* ---------- Rapor biçimindeki tabloyu veri tablosuna çevirme ----------
   İnsanların elindeki Excel çoğu zaman rapordur: iki satır başlık, birleştirilmiş hücre, yan yana aylar, boş bırakılan tekrarlar.
   Kurallar Excel eklentisindeki Otoduz.vba ile aynıdır; birini değiştirince ötekini de değiştir.
   Dosyaya dokunulmaz; yapılan her dönüşüm Veriyi düzelt > Veri kontrolü'nde yazılır. */

/* Başlıktaki dönem: "Ocak", "Oca 26", "2026 Ekim", "Satış Ocak", "01.2026", "Ç1 2026", "2025", tarih */
function parsePeriodHead(name){
  const s=String(name).replace(/\s+/g,' ').trim();if(!s) return null;
  let m;
  if((m=s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})(?:[T ].*)?$/))){const mo=+m[2]-1,d=+m[3];return mo<12&&d<=31?{k:d===1?'month':'date',y:+m[1],m:mo,d,rest:''}:null}
  if((m=s.match(/^(\d{1,2})[.\/](\d{1,2})[.\/](\d{4})$/))){const mo=+m[2]-1,d=+m[1];return mo<12&&d<=31?{k:'date',y:+m[3],m:mo,d,rest:''}:null}
  if((m=s.match(/^(\d{4})[-.\/](\d{1,2})$/))) return +m[2]>=1&&+m[2]<=12&&+m[1]>=1990&&+m[1]<=2100?{k:'month',y:+m[1],m:+m[2]-1,d:1,rest:''}:null;
  if((m=s.match(/^(\d{1,2})[-.\/](\d{4})$/))) return +m[1]>=1&&+m[1]<=12&&+m[2]>=1990&&+m[2]<=2100?{k:'month',y:+m[2],m:+m[1]-1,d:1,rest:''}:null;
  const w=s.split(/[\s_\-\/.,'’()]+/).filter(Boolean);
  /* Hafta 36, 36. Hafta, W36, 2026 Hafta 5 */
  const wk=fold(s).match(/(?:^|[^a-z])(?:hafta|week|wk|w)[\s._-]*(\d{1,2})(?!\d)|(?<!\d)(\d{1,2})[\s._-]*(?:hafta|week)(?![a-z])/);
  if(wk){const n=+(wk[1]||wk[2]);if(n<1||n>53) return null;const ym=s.match(/(?<!\d)(20\d{2})(?!\d)/);
    const r=w.filter(x=>{const f=fold(x);return !/^(hafta|haftasi|week|wk|w)$/.test(f)&&!/^w\d{1,2}$/.test(f)&&+f!==n&&!(ym&&f===ym[1])}).join(' ');
    return {k:'week',y:ym?+ym[1]:null,m:n,d:1,rest:r}}
  let y=null,mo=null,q=null;const rest=[];
  for(let i=0;i<w.length;i++){
    const f=fold(w[i]);
    if(mo===null&&q===null&&MONTH_LOOKUP.has(f)){mo=MONTH_LOOKUP.get(f);
      if(y===null&&i+1<w.length&&/^\d{2}$/.test(w[i+1])){y=2000+(+w[i+1]);i++}
      continue}
    if(y===null&&/^(19|20)\d{2}$/.test(f)){y=+f;continue}
    if(q===null&&mo===null&&(m=f.match(/^[cq]([1-4])$/))){q=+m[1];continue}
    if(q===null&&mo===null&&/^[1-4]$/.test(f)&&i+1<w.length&&/^(ceyrek|quarter)$/.test(fold(w[i+1]))){q=+f;i++;continue}
    rest.push(w[i]);
  }
  if(mo===null&&q===null&&y===null) return null;
  if(mo===null&&q===null&&rest.length>1) return null;
  return {k:mo!==null?'month':q!==null?'quarter':'year',y,m:mo!==null?mo:q!==null?(q-1)*3:0,d:1,rest:rest.join(' ')};
}
const isPeriodCell=v=>v!==null&&v!==undefined&&v!==''&&parsePeriodHead(typeof v==='number'?String(v):v)!==null;
/* ISO haftasının pazartesisi */
const weekStart=(y,n)=>{const j=Date.UTC(y,0,4);return j-((new Date(j).getUTCDay()+6)%7)*864e5+(n-1)*7*864e5};
/* Başlıkta 1, 2, 3 ... 31 (puantaj, günlük üretim): ardışık en az 20 gün */
const dayRun=a=>a.length>=20&&a.length<=31&&a.every((x,i)=>x===i+1);
/* Yıl ya da tarih başlıkları sayı/tarih hücresi olarak gelir: artan sırada en az iki yıl, en az üç tarih */
function periodRun(r){
  const ys=[],ds=[],days=[],sd=[];let other=0;
  for(const v of r){if(isBlank(v))continue;
    if(typeof v==='number'){days.push(v);if(Number.isInteger(v)&&v>=1850&&v<=2100)ys.push(v);else other++}
    else if(/^\d{4}-\d{2}-\d{2}$/.test(v))ds.push(v);
    /* CSV'de tarih başlığı metin gelir: 1/22/20, 23.01.2020 (26 Aralık 2026: 1.143 günlük başlık satırı veri sanılmıştı) */
    else if(typeof v==='string'&&/^\d{1,2}[\/.]\d{1,2}[\/.](\d{2}|\d{4})$/.test(v.trim()))sd.push(v.trim())}
  if(sd.length>=3&&!ys.length&&!ds.length&&!days.length){const o=dateOrder(sd).order,t=sd.map(x=>parseDateLoose(x,o));return t.every((x,i)=>x!==null&&(i===0||x>t[i-1]))}
  const inc=a=>a.every((x,i)=>i===0||x>a[i-1]);
  if(ys.some(y=>y<1990)&&ys.length<4) return false;
  if(!ys.length&&!ds.length&&dayRun(days)) return true;
  return other===0&&((ys.length>=2&&inc(ys)&&!ds.length)||(ds.length>=3&&inc(ds)&&!ys.length));
}
/* İki satırlı başlık: üstte grup (2025, 2026 ya da Satış, Hedef), altta alt başlık. Üstteki ad sağdaki boşlara yayılır. */
function joinHeads(top,sub){
  const w=Math.max(top.length,sub.length),nb=r=>r.filter(v=>!isBlank(v)).length;
  if(nb(top)<2||nb(sub)<2) return null;
  let span=0;
  for(let c=0;c<w;c++){const t=top[c],s=sub[c];
    if(!isBlank(s)&&typeof s==='number'&&!isPeriodCell(s)) return null;
    if(isBlank(t)&&!isBlank(s)) span++}
  if(span<1) return null;
  /* Üst satır gerçekten grup başlığı mı: ya eşit genişlikte en az iki grup var ya da satır tanıtan sütunların adı üstte (altı boş veya aynı).
     "Tarih aralığı: 01.09 - 30.11" gibi bilgi satırları başlık sayılmaz. */
  const groups=[];let keyCol=false;
  for(let c=0;c<w;c++){if(isBlank(top[c])){if(groups.length&&!isBlank(sub[c]))groups[groups.length-1]++;continue}
    if(isBlank(sub[c])||fold(top[c])===fold(sub[c])){keyCol=true;continue}groups.push(1)}
  const gw=groups.filter(x=>x>1);
  if(!gw.length||!(keyCol||(gw.length>=2&&gw.every(x=>x===gw[0])))) return null;
  const out=[];let g=null;
  for(let c=0;c<w;c++){const t=top[c],s=sub[c];
    if(!isBlank(t)) g=t;
    if(isBlank(s)){out.push(isBlank(t)?null:t);continue}
    if(g===null||(isBlank(t)&&c>0&&isBlank(sub[c-1])&&isBlank(top[c-1]))) {out.push(s);continue}
    out.push(fold(g)===fold(s)?s:`${g} ${s}`)}
  return out;
}
/* Yıllar her grubun altında yineleniyor (Alan: 2007 2010 2013, Tahıl: 2007 2010 2013) */
const yearSub=r=>{let n=0;for(const v of r)if(typeof v==='number'){if(!Number.isInteger(v)||v<1990||v>2100)return false;n++}return n>=2};
/* Girintili kalem adları: her düzey ayrı sütunda, satırda yalnız biri dolu. Tek sütunda toplanır */
function mergeIndent(names,data,keep,header){
  const cs=[];for(let k=0;k<names.length&&k<8;k++){let t=0,num=0;for(const r of data){const v=r[k];if(isBlank(v))continue;if(typeof v==='string'&&!looksNumeric(v))t++;else num++}
    if(isBlank(header[keep[k]])&&t&&!num&&(!cs.length||cs[cs.length-1]===k-1))cs.push(k);else if(cs.length)break}
  if(cs.length<2) return null;
  let two=0,one=0;for(const r of data){const n=cs.filter(k=>!isBlank(r[k])).length;if(n>1)two++;else if(n)one++}
  if(!one||two>one*.05) return null;
  const nm=tt('Kalem','Item');let q=nm,i=2;while(names.some((x,k)=>!cs.includes(k)&&fold(x)===fold(q)))q=`${nm} ${i++}`;
  data.forEach(r=>{const v=cs.map(k=>r[k]).filter(v=>!isBlank(v)).join(' · ');r.splice(cs[0],cs.length,v||null)});
  names.splice(cs[0],cs.length,q);keep.splice(cs[0]+1,cs.length-1);
  return {k:tt('Girintili adlar:','Indented labels:'),t:tt(`${cs.length} sütuna yayılmış kalem adları ${q} sütununda toplandı.`,`Item names spread over ${cs.length} columns were gathered in the ${q} column.`)};
}
/* Uzun başlık iki satıra bölünmüş: "Total U.S." altında "enrollment". Her sütunun üstü de altı da dolu */
function wrapHeads(top,sub){
  const w=Math.max(top.length,sub.length);let t=0,s=0;
  for(let c=0;c<w;c++){if(!isBlank(sub[c])){if(typeof sub[c]!=='string'||looksNumeric(sub[c])) return null;s++}
    if(!isBlank(top[c])){if(typeof top[c]!=='string'||looksNumeric(top[c])||isBlank(sub[c])||top[c].length>40) return null;t++}}
  if(t<3||t<s*.7) return null;
  return Array.from({length:w},(_,c)=>isBlank(top[c])||isBlank(sub[c])||fold(top[c])===fold(sub[c])?sub[c]:`${String(top[c]).trim()} ${sub[c]}`);
}
/* Birleştirilmiş hücre: aynı metin alttaki satırlara da ait. Sayı yayılmaz, yoksa toplam katlanır. */
function fillMerged(rows,merges){
  let n=0;
  (merges||[]).forEach(m=>{
    if(m.e.r<=m.s.r) return;
    const v=(rows[m.s.r]||[])[m.s.c];if(typeof v!=='string'||isBlank(v)) return;
    for(let r=m.s.r+1;r<=m.e.r&&r<rows.length;r++) if(isBlank(rows[r][m.s.c])){rows[r][m.s.c]=v;n++}
  });
  return n;
}
const TOTAL_RE=/^(genel toplam|ara toplam|toplam|total|grand total|sub ?total|sum)$/;
const TOTAL_END=/ (toplami?|total)$/;
/* Özet tablo görünümü: ilk sütunlarda değer yalnız grubun ilk satırında yazılı. Her değer bir kez geçiyorsa alta yayılır. */
function fillOutline(names,data){
  const notes=[];
  for(let c=0;c<Math.min(3,names.length-1);c++){
    const n=data.length;if(n<4||isBlank(data[0][c])) break;
    let blank=0,right=0,ok=true;const seen=new Set();let par=null;
    for(let i=0;i<n&&ok;i++){
      const v=data[i][c];
      if(c>0&&!isBlank(data[i][c-1])&&data[i][c-1]!==par){par=data[i][c-1];seen.clear()}
      if(isBlank(v)){blank++;if(!isBlank(data[i][c+1]))right++;continue}
      if(typeof v!=='string'){ok=false;break}
      const k=fold(v);if(seen.has(k))ok=false;seen.add(k);
    }
    if(!ok||blank<n*.45||right<blank*.95) break;
    /* Dış çizgide her üst değerin altında boş satırlar gelir. Değerler art arda yazılıp aralarda seyrek boşluk varsa (ili yazılmamış ülkeler)
       bu bir dış çizgi değil, çoğu satırda boş bırakılmış bir sütundur; doldurulmaz (26 Aralık 2026) */
    {let val=0,adj=0;for(let i=0;i<n;i++){if(isBlank(data[i][c]))continue;val++;if(i+1<n&&!isBlank(data[i+1][c]))adj++}if(adj>val*.2) break}
    let last=null,cnt=0;
    for(let i=0;i<n;i++){const v=data[i][c];if(!isBlank(v)){last=v;continue}
      if(last!==null&&!TOTAL_RE.test(fold(last))&&!TOTAL_END.test(' '+fold(last))){data[i][c]=last;cnt++}}
    if(cnt) notes.push({k:names[c]+':',t:tt(`Yalnız ilk satırda yazan değer, altındaki ${fmtInt(cnt)} boş hücreye de yazıldı.`,`The value written only on the first row was carried down to ${fmtInt(cnt)} blank cells.`)});
  }
  return notes;
}
const MEASURE_WORDS=['Satış','Ciro','Adet','Miktar','Gider','Maliyet','Stok','Üretim','Sevkiyat','Tutar','Bütçe','Gelir','Kâr','Toplama','Sipariş','Sales','Revenue','Quantity','Cost','Stock','Output','Budget'];
/* Yan yana dönemler: her dönem ayrı satır olur (Dönem + değer sütunları). Uygun değilse null döner. */
function unpivotPeriods(names,data,ctx){
  const P=names.map(parsePeriodHead),kinds={};
  /* 1/22/20 gibi kısa yıllı ya da ay/gün sıralı tarih başlıkları: sıra, başlıkların tamamına bakılarak bulunur */
  {const sd=names.map((n,c)=>/^\d{1,2}[\/.]\d{1,2}[\/.](\d{2}|\d{4})$/.test(String(n).trim())?c:-1).filter(c=>c>=0);
    if(sd.length>=3){const o=dateOrder(sd.map(c=>String(names[c]).trim())).order;
      sd.forEach(c=>{const t=parseDateLoose(String(names[c]).trim(),o);if(t!==null){const D=new Date(t);P[c]={k:'date',y:D.getUTCFullYear(),m:D.getUTCMonth(),d:D.getUTCDate(),rest:''}}else P[c]=null})}}
  const txt=[...(ctx.above||[]),ctx.sheet||'',ctx.file||''].join(' ');
  /* 1..31 gün başlıkları: ay ve yıl üst satırlardan, sayfa ya da dosya adından */
  const di=names.map((n,c)=>/^\d{1,2}$/.test(n)?c:-1).filter(c=>c>=0);
  if(dayRun(di.map(c=>+names[c]))){const ws=txt.split(/[^\p{L}\d]+/u).map(fold),mk=ws.find(x=>MONTH_LOOKUP.has(x)),yk=ws.filter(x=>/^20\d{2}$/.test(x)).pop();
    if(mk!==undefined){const m=MONTH_LOOKUP.get(mk),y=yk?+yk:new Date().getFullYear();di.forEach(c=>{if(utc(y,m,+names[c])!==null)P[c]={k:'date',y,m,d:+names[c],rest:''}})}}
  P.forEach(p=>{if(p)kinds[p.k]=(kinds[p.k]||0)+1});
  const kind=Object.entries(kinds).sort((a,b)=>b[1]-a[1])[0];if(!kind) return null;
  const cols=[];P.forEach((p,c)=>{if(p&&(p.k===kind[0]||(kind[0]==='month'&&p.k==='date')))cols.push(c)});
  /* Değerler sayı olmalı */
  let nn=0,num=0;
  for(const r of data.slice(0,500))for(const c of cols){const v=r[c];if(isMissing(v))continue;nn++;if(typeof v==='number'||looksNumeric(v))num++}
  if(!nn||num/nn<.8) return null;
  /* Yıl yazmıyorsa üst satırlardan, sayfa ya da dosya adından */
  let year=null,guess=false;
  if(cols.some(c=>P[c].y===null)){
    const ys=[...txt.matchAll(/(?<!\d)(20\d{2})(?!\d)/g)].map(m=>+m[1]);
    if(ys.length) year=enBuyuk(ys);else{year=new Date().getFullYear();guess=true}
    /* Kasım, Aralık, Ocak: yıl döner. Aynı ölçünün kendi sırasına bakılır */
    const byRest=new Map();
    cols.forEach(c=>{const p=P[c];if(p.y!==null)return;const k=fold(p.rest),o=byRest.get(k)||{y:0,m:-1,a:[]};if(p.m<o.m)o.y++;o.m=p.m;o.a.push([p,o.y]);byRest.set(k,o)});
    byRest.forEach(o=>o.a.forEach(([p,k])=>{p.y=year-o.y+k}));
  }
  const key=p=>p.k==='week'?weekStart(p.y,p.m):Date.UTC(p.y,p.m,p.d);
  const per=[...new Set(cols.map(c=>key(P[c])))].sort((a,b)=>a-b);
  if(per.length<(kind[0]==='year'?2:3)) return null;
  /* Ölçüler: dönemden arta kalan ad */
  const meas=new Map();
  cols.forEach(c=>{const k=fold(P[c].rest);if(!meas.has(k))meas.set(k,{name:P[c].rest,at:new Map()});const o=meas.get(k);if(o.at.has(key(P[c])))o.dup=true;else o.at.set(key(P[c]),c)});
  const ms=[...meas.values()];
  if(ms.some(o=>o.dup)||ms.length>8||ms.some(o=>o.at.size<per.length*.5)) return null;
  if(ms.length===1&&!ms[0].name){
    const ft=' '+fold(txt).replace(/[^a-z0-9]+/g,' ')+' ';
    ms[0].name=MEASURE_WORDS.find(w=>ft.includes(' '+fold(w)))||tt('Değer','Value');
  }else ms.forEach(o=>{if(!o.name)o.name=tt('Değer','Value')});
  /* Satırı tanıtan sütunlar kalır; satır toplamı gibi sayılar her aya tekrar yazılırsa katlanacağı için alınmaz */
  const used=new Set(cols),keep=[],drop=[];
  names.forEach((n,c)=>{if(used.has(c))return;
    let a=0,b=0;for(const r of data.slice(0,500)){const v=r[c];if(isMissing(v))continue;a++;if(typeof v==='number'||looksNumeric(v))b++}
    const tk=tokens(n);
    if(a&&b/a>=.8&&!tk.some(t=>ID_TOKENS.has(t)||DIM_TOKENS.has(t))) drop.push(n);else if(a) keep.push(c)});
  const audit=ms.length===1?auditRows(names,data,ctx.nos||data.map((_,i)=>i+2),cols):null;
  /* Sondaki boş ya da hep sıfır dönemler henüz yaşanmamış aylardır */
  const live=p=>data.some(r=>ms.some(o=>{const c=o.at.get(p);const v=c===undefined?null:r[c];return !isMissing(v)&&!(v===0||/^[\s0.,₺$€£%-]*$/.test(String(v)))}));
  let end=per.length;while(end>2&&!live(per[end-1]))end--;
  const cut=per.length-end,use=per.slice(0,end);
  if(data.length*use.length>1.5e6) return null;
  const has=new Set(keep.map(c=>fold(names[c])));let dn=tt('Dönem','Period');if(has.has(fold(dn)))dn=tt('Dönem tarihi','Period date');
  const mn=ms.map(o=>{let n=o.name;while(has.has(fold(n)))n+=' 2';has.add(fold(n));return n});
  const out=[],iso=use.map(p=>new Date(p).toISOString().slice(0,10));
  for(const r of data){const head=keep.map(c=>r[c]);
    use.forEach((p,i)=>{const vals=ms.map(o=>{const c=o.at.get(p);return c===undefined?null:r[c]});
      if(vals.some(v=>!isMissing(v)))out.push([...head,iso[i],...vals])})}
  if(!out.length) return null;
  const word=tt({month:'ay',date:'tarih',quarter:'çeyrek',year:'yıl',week:'hafta'}[kind[0]],{month:'months',date:'dates',quarter:'quarters',year:'years',week:'weeks'}[kind[0]]);
  const notes=[{k:tt('Yan yana dönemler:','Side-by-side periods:'),t:tt(`Başlıklardaki ${per.length} ${word} satırlara çevrildi; böylece eğilim ve kıyas hesaplanabiliyor.`,`The ${per.length} ${word} in the headings were turned into rows, so trends and comparisons can be calculated.`)
    +(guess?tt(` Tabloda yıl yazmıyor, ${year} sayıldı.`,` The table does not state a year; ${year} was assumed.`):'')
    +(cut?tt(` Sondaki ${cut} boş dönem alınmadı.`,` The last ${cut} empty periods were left out.`):'')
    +(drop.length?tt(` İki kez sayılmaması için alınmayan sütunlar: ${drop.join(', ')}.`,` Columns left out to avoid double counting: ${drop.join(', ')}.`):'')}];
  const ind=ms.length===1&&!ctx.additive&&isIndicator(names,data,keep,cols)?names[keep[0]]:null;
  return {names:[...keep.map(c=>names[c]),dn,...mn],ind,data:out,notes,nums:mn,audit,kind:kind[0]};
}
/* Süre: 7:30 gibi değerler dakikaya çevrilir (saat 08:30 gibi bir an ise metin kalır) */
const CLOCK_RE=/^(\d{1,4}):([0-5]\d)(?::([0-5]\d))?$/;
function durationCols(names,data){
  const notes=[];
  names.forEach((n,c)=>{
    let a=0,b=0;for(const r of data){const v=r[c];if(isMissing(v))continue;a++;if(typeof v==='string'&&CLOCK_RE.test(v))b++}
    if(!a||b/a<.85) return;
    const t=tokens(n),has=l=>t.some(x=>l.some(p=>x.startsWith(p)));
    if(!has(['sure','duration','mesai','calisma'])&&has(['saat','baslangic','bitis','giris','cikis','start','end','time','clock','varis','kalkis'])) return;
    for(const r of data){const m=typeof r[c]==='string'?r[c].match(CLOCK_RE):null;if(m)r[c]=Math.round((+m[1]*60+(+m[2])+(m[3]?+m[3]/60:0))*100)/100}
    const old=n;names[c]=n+tt(' (dk)',' (min)');
    notes.push({k:old+':',t:tt('Saat biçimindeki süreler dakikaya çevrildi.','Durations written as hours were converted to minutes.')});
  });
  return notes;
}
