'use strict';
/* Math.max(...dizi) her elemanı ayrı bağımsız değişken yapar: 125-130 bin satırdan sonra "Maximum call stack size exceeded".
   254.133 satırlık gerçek satışta medyan, eğilim çizgisi ve yoğunluk eğrisi bu yüzden çizilmiyordu (23 Aralık 2026). */
const enBuyuk=a=>{let m=-Infinity;for(const x of a){const v=+x;if(v!==v)return NaN;if(v>m)m=v}return m};
const enKucuk=a=>{let m=Infinity;for(const x of a){const v=+x;if(v!==v)return NaN;if(v<m)m=v}return m};
const hepsiniEkle=(hedef,kaynak)=>{for(const x of kaynak)hedef.push(x);return hedef};
/* ---------- Metin yardımcıları ---------- */
/* Aynı değerler tablo boyunca binlerce kez geçer: sade hâlleri bellekte tutulur (300 bin satırda süre yarıya iner) */
/* Sade hâli aynı olan yazımları kümeler. Büyük/küçük harfi farklı olanlar birliktedir; bir yazım başka bir kümeye ancak oradaki her yazımla aynıysa girer (sameSpell geçişli değildir: "kil"
   hem KİL hem KIL ile uyar). Baştaki ve sondaki madde işareti, ünlem ve üç nokta sayılmaz. Eklentideki eşi: OzVarScan. */
const edgeTrim=s=>String(s).replace(/^[\s•·…!?]+|[\s•·…!?]+$/g,'');
function clusterSpell(list){
  const out=[],sinif=new Map();
  for(const s of list){const l=edgeTrim(s).replace(/\s+/g,' ').toLocaleLowerCase('tr');if(sinif.has(l)) sinif.get(l).push(s);else sinif.set(l,[s])}
  for(const g of sinif.values()){
    const k=out.find(c=>c.every(x=>g.every(y=>sameSpell(edgeTrim(x),edgeTrim(y)))));
    if(k) k.push(...g);else out.push(g);
  }
  const sira=new Map(list.map((s,i)=>[s,i]));
  out.forEach(k=>k.sort((a,b)=>sira.get(a)-sira.get(b)));
  return out;
}
const FOLD_MEM=new Map();
const fold = s => {s=String(s);let f=FOLD_MEM.get(s);if(f===undefined){f=foldRaw(s);if(s.length<=60){if(FOLD_MEM.size>200000)FOLD_MEM.clear();FOLD_MEM.set(s,f)}}return f};
const foldRaw = s => s.normalize('NFC').toLocaleLowerCase('tr').replace(/ı/g,'i').replace(/ş/g,'s').replace(/ğ/g,'g')
  .replace(/ü/g,'u').replace(/ö/g,'o').replace(/ç/g,'c').replace(/̇/g,'').replace(/\s+/g,' ').trim();
/* InvoiceNo, BirimFiyat, UnitPrice: boşluksuz başlık sözcüklerine ayrılır (eklentideki SplitCamel ile aynı) */
const splitCamel = s => String(s).replace(/([a-zçğıöşü0-9])([A-ZÇĞİÖŞÜ])/g,'$1 $2');
const tokens = s => fold(splitCamel(s)).split(/[^a-z0-9%]+/).filter(Boolean);
const MISSING = new Set(['','-','--','---','—','–','n/a','na','nan','null','none','nil','#n/a','#yok','#ref!','#value!','#deger!','#bos!','#sayi/0!','#div/0!','?','.','error','#error','unknown','undefined','missing']);
const isMissing = v => v === null || v === undefined || (typeof v === 'string' && v.length<=40 && MISSING.has(fold(v)));
const TR_MONTHS = ['ocak','subat','mart','nisan','mayis','haziran','temmuz','agustos','eylul','ekim','kasim','aralik'];
const EN_MONTHS = ['january','february','march','april','may','june','july','august','september','october','november','december'];
const TR_DAYS = ['pazartesi','sali','carsamba','persembe','cuma','cumartesi','pazar'];
const EN_DAYS = ['monday','tuesday','wednesday','thursday','friday','saturday','sunday'];
const MONTH_LOOKUP = new Map();
TR_MONTHS.forEach((m,i)=>{MONTH_LOOKUP.set(m,i);MONTH_LOOKUP.set(m.slice(0,3),i)});
EN_MONTHS.forEach((m,i)=>{MONTH_LOOKUP.set(m,i);MONTH_LOOKUP.set(m.slice(0,3),i)});

/* ---------- Dosya okuma ---------- */
/* Kodlama, ayraç ("sep=;" satırı dahil) ve tırnak kuralları ortak paketten (ice-aktarma.js; kaynağı ysfdurak.com/sablonlar/ice-aktarma) */
function decodeText(buf){
  try{return IceAktarma.metinCoz(buf).metin}
  catch(e){
    if(e.kod==='bos') return '';
    if(e.kod==='kodlama') throw csvError(e);
    if(e.kod==='xlsx') throw new Error(tt('Bu bir Excel çalışma kitabı; uzantısını .xlsx yapıp yeniden seç','This is an Excel workbook; change its extension to .xlsx and choose it again'));
    throw new Error(tt('metin dosyası değil ya da bozuk','not a text file, or damaged'));
  }
}
/* Bozuk dosya sessizce okunmaz (ortak kural K4). Ayraç ve tırnak burada, alan sayısı denetimi tablo tablo splitTables'ta (csvCheck):
   bir dosyada alt alta genişliği farklı tablolar ve üstünde rapor adı olabilir. Metinler ShiftFlow'dakiyle (shiftflow/engine/io.py) aynıdır. */
function csvError(e){
  if(!(e instanceof IceAktarma.IceAktarmaHatasi)) return e;
  const d=e.ayrinti||{};
  if(e.kod==='kapanmayan-tirnak'){const k=d.dosyaSatiri||d.satir;return new Error(tt(`Satır ${k}: açılan tırnak kapanmamış; dosyanın kalanı tek hücre olarak okunurdu. Tırnağı kapatıp ya da silip yeniden deneyin.`,`Row ${k}: a quotation mark is opened but never closed; the rest of the file would be read as one cell. Close or remove the quotation mark and try again.`))}
  if(e.kod==='baslik-uyusmuyor') return new Error(tt(`Başlık satırı veriyle uyuşmuyor: ${fmtInt(d.veri)} satırın ${fmtInt(d.sayi)} tanesinde başlıktakinden fazla alan var (başlıkta ${d.beklenen}, satırlarda ${d.bulunan}). Tırnaksız yazılmış ayraç ya da eksik başlık olabilir; dosya okunmadı.`,`The header row does not match the data: ${fmtInt(d.sayi)} of ${fmtInt(d.veri)} rows have more fields than the header (header ${d.beklenen}, rows ${d.bulunan}). There may be an unquoted delimiter or a missing column name; the file was not read.`));
  return new Error(IceAktarma.kodMetni(e.kod,tt('tr','en')));
}
const csvNote=(t,o)=>({k:tt('Bozuk satır:','Broken rows:'),t,...o});
const csvUyari=u=>csvNote(IceAktarma.uyariMetni(u,tt('tr','en')),{csv:u.kod,k:tt('Dosya okunurken:','While reading the file:')});
function parseDelimited(text,sep){
  let t;try{t=IceAktarma.satirlariOku(text,sep?{ayrac:sep}:{})}catch(e){throw csvError(e)}
  /* satır numarası dosyadakidir: hücre içindeki satır sonları sayılır, boş satırlar da */
  const nl=c=>{let n=0;for(let i=0;i<c.length;i++){const ch=c.charCodeAt(i);if(ch===10||(ch===13&&c.charCodeAt(i+1)!==10))n++}return n};
  let line=1;const rows=[];
  t.satirlar.forEach(r=>{r.no=line;let k=1;for(const c of r) if(c.length>1) k+=nl(c);line+=k;rows.push(r)});
  rows.csv={ayrac:t.ayrac};rows.csvNotes=t.uyarilar.map(csvUyari);
  return {rows,delimiter:t.ayrac};
}
/* Bir tablonun alan sayısı denetimi. head: başlığın parça içindeki sırası; üstündeki satırlar, toplam satırları ve tek yazılık dip
   notlar denetlenmez. Döner: {rows: alınan satırlar, notes}; çoğu fazla alanlıysa hata. */
function csvCheck(rows,head,ayrac){
  const list=[],dolu=r=>r.filter(v=>!isBlank(v)&&String(v).trim());
  rows.forEach((r,i)=>{if(i<head) return;const d=dolu(r);if(!d.length) return;
    if(i>head&&(TOTAL_RE.test(fold(d[0]))||(d.length===1&&!/\d/.test(d[0])))) return;list.push(r)});
  let d;try{d=IceAktarma.alanSayisiDenetle(list,0,ayrac)}catch(e){throw csvError(e)}
  const no=k=>list[k-1].no,notes=[],atla=new Set(d.atlananlar.map(a=>list[a.satir-1]));
  for(const u of d.uyarilar){
    const n=fmtInt(u.sayi);
    if(u.kod==='alan-sayisi'){
      const o=fmtInt(u.veri-u.sayi),rowsOut=d.atlananlar.map(a=>({no:no(a.satir),neden:a.neden,hucreler:[...a.hucreler]}));
      const kisa=r=>{const t=r.hucreler.join(ayrac==='\t'?' ':ayrac).replace(/\s+/g,' ').trim();return r.no+': '+(t.length>80?t.slice(0,79)+'…':t)};
      notes.push(csvNote(tt(`${n} satırın alan sayısı başlıkla tutmuyor; ilk örnek: satır ${no(u.ilk)}. Başlıkta ${u.beklenen} alan var (${fmtInt(u.fazla)} satırda fazla, ${fmtInt(u.eksik)} satırda eksik). Sütunlar kaymasın diye bu satırlar alınmadı: okunan ${o}, atlanan ${n}. Bütün sütunların toplamı bu satırlar kadar eksiktir.`,`The field count of ${n} rows does not match the header; first example: row ${no(u.ilk)}. The header has ${u.beklenen} fields (too many in ${fmtInt(u.fazla)} rows, missing in ${fmtInt(u.eksik)}). These rows were not loaded so that columns do not shift: read ${o}, skipped ${n}. The totals of all columns are short by these rows.`),{csv:'atlanan',err:true,n:u.sayi,rows:rowsOut}));
      notes.push(csvNote(rowsOut.slice(0,10).map(kisa).join(' · ')+(rowsOut.length>10?' · …':''),{k:tt('Alınmayan satırlar:','Rows not loaded:'),csv:'satirlar'}));
    }else if(u.kod==='alan-dolduruldu') notes.push(csvNote(tt(`${n} satırın alan sayısı başlıkla tutmuyor; ilk örnek: satır ${no(u.ilk)}. Başlıkta ${u.beklenen} alan var, bu satırlarda daha az. Bu satırlar alındı, eksik alanlar satır sonunda boş bırakıldı.`,`The field count of ${n} rows does not match the header; first example: row ${no(u.ilk)}. The header has ${u.beklenen} fields, these rows have fewer. These rows were loaded, the missing fields at the end of the row were left empty.`),{csv:'eksik',n:u.sayi}));
    else if(u.kod==='onay-gerekir') notes.push(csvNote(tt('Satırların çoğunda başlıktakinden az alan var; ortadan bir sütun düşmüş olabilir. Sütunları önizlemede kontrol edin.','Most rows have fewer fields than the header; a column may be missing from the middle. Check the columns in the preview.'),{csv:'onay'}));
    else notes.push(csvUyari({...u,ilk:no(u.ilk)}));
  }
  return {rows:atla.size?rows.filter(r=>!atla.has(r)):rows,notes};
}
/* Excel hata kodları; adlar Türkçe Excel'de göründüğü gibi */
const XL_ERR={0:'#BOŞ!',7:'#SAYI/0!',15:'#DEĞER!',23:'#BAŞV!',29:'#AD?',36:'#SAYI!',42:'#YOK'};
const ERR_TXT={'#n/a':'#YOK','#yok':'#YOK','#ref!':'#BAŞV!','#başv!':'#BAŞV!','#value!':'#DEĞER!','#değer!':'#DEĞER!','#div/0!':'#SAYI/0!','#sayi/0!':'#SAYI/0!','#sayı/0!':'#SAYI/0!','#num!':'#SAYI!','#sayı!':'#SAYI!','#sayi!':'#SAYI!','#name?':'#AD?','#ad?':'#AD?','#null!':'#BOŞ!','#boş!':'#BOŞ!'};
const errText=v=>typeof v==='string'&&v.charCodeAt(0)===35?ERR_TXT[v.trim().toLowerCase()]||null:null;
function sheetRows(ws){
  if(!ws||!ws['!ref']) return [];
  const r=XLSX.utils.decode_range(ws['!ref']),out=[];
  const pad=n=>String(n).padStart(2,'0');
  for(let R=r.s.r;R<=r.e.r;R++){
    const row=[];row.no=R+1;
    for(let C=r.s.c;C<=r.e.c;C++){
      const c=ws[XLSX.utils.encode_cell({r:R,c:C})];
      let v=null;
      /* #YOK, #BAŞV!: değer boş kalır ama hangi hücrede olduğu saklanır; Veri kontrolü söyler */
      if(c&&c.t==='e'){(row.err||(row.err={}))[C-r.s.c]=XL_ERR[c.v]||c.w||'#?'}
      if(c&&c.t!=='e'&&c.t!=='z'){
        v=c.v;
        if(c.t==='n'&&c.z&&/[₺$€£]|TL|TRY|USD|EUR|GBP/.test(c.z)){const k=curIn(c.z);if(k)(row.cur||(row.cur={}))[C-r.s.c]=k}
        if(c.t==='n'&&c.z&&XLSX.SSF.is_date(c.z)){
          const p=XLSX.SSF.parse_date_code(c.v),z=String(c.z).replace(/"[^"]*"|\\./g,'').toLowerCase();
          /* Yalnız saat gösteren hücre (süre): tarih değil, sa:dk:sn */
          if(/h|s/.test(z.replace(/\[(?!h|m|s)[^\]]*\]/g,''))&&!/[dy]/.test(z.replace(/\[[^\]]*\]/g,''))){const sec=Math.round(c.v*86400);v=`${pad(Math.floor(sec/3600))}:${pad(Math.floor(sec/60)%60)}:${pad(sec%60)}`}
          else if(p) v=`${p.y}-${pad(p.m)}-${pad(p.d)}`;
        }else if(c.t==='d'&&c.v instanceof Date){
          v=`${c.v.getFullYear()}-${pad(c.v.getMonth()+1)}-${pad(c.v.getDate())}`;
        }else if(c.t==='b') v=c.v?'Evet':'Hayır';
      }
      row.push(v);
    }
    out.push(row);
  }
  out.merges=(ws['!merges']||[]).map(m=>({s:{r:m.s.r-r.s.r,c:m.s.c-r.s.c},e:{r:m.e.r-r.s.r,c:m.e.c-r.s.c}})).filter(m=>m.s.r>=0&&m.s.c>=0);
  return out;
}

/* Boş satır/sütunları at, başlık satırını bul */
function shapeTable(rows,ctx){
  const nMerge=rows.merged===undefined?fillMerged(rows,rows.merges):rows.merged;
  rows.forEach((r,i)=>{if(!r.no)r.no=i+1});
  rows=rows.filter(r=>r.some(v=>!isBlank(v)));
  if(!rows.length) return null;
  const width=enBuyuk(rows.slice(0,200).map(r=>r.length));
  const filled=r=>r.filter(v=>!isBlank(v)).length;
  const isTextCell=v=>typeof v==='string'&&!/^[\s\d.,%₺$€£()-]+$/.test(v)&&!parseDateLoose(v);
  let widest=0;
  rows.slice(0,50).forEach(r=>{widest=Math.max(widest,filled(r))});
  let h=-1;
  for(let i=0;i<Math.min(rows.length,25);i++){
    const r=rows[i];
    const f0=r.find(v=>!isBlank(v));
    /* "Created Date: | 01.09.2019" gibi süzgeç satırları başlık değildir */
    if(typeof f0==='string'&&/:\s*$/.test(f0)&&i+1<rows.length&&r.filter(isTextCell).filter(v=>/:\s*$/.test(v)).length>=r.filter(isTextCell).length*.5&&rows.slice(i+1,i+25).some(q=>filled(q)>filled(r))) continue;
    if(filled(r)>=Math.max(1,widest*.6)&&(r.filter(isTextCell).length>=filled(r)*.7||(periodRun(r)&&(r.some(isTextCell)||(isBlank(r[0])&&rows.slice(i+1,i+6).some(q=>q.slice(0,6).some(isTextCell))))||(i>0&&yearSub(r)&&joinHeads(rows[i-1],r))))){h=i;break}
  }
  const notes=[];
  let header,joined=null,above=[];
  /* İki satırlı başlık: seçilen satırın üstü ya da altı grup başlığı olabilir */
  if(h>0) joined=joinHeads(rows[h-1],rows[h])||wrapHeads(rows[h-1],rows[h]);
  if(joined) above=rows.slice(0,h-1);
  else if(h>=0){above=rows.slice(0,h);if(h+1<rows.length&&(joined=joinHeads(rows[h],rows[h+1]))) h++}
  if(joined){
    header=joined;
    if(above.length) notes.push({k:`Üstteki ${above.length} satır atlandı.`,t:tt('Başlık olarak iki satır birlikte okundu.','Two rows were read together as the heading.')});
    else notes.push({k:tt('İki satırlı başlık:','Two-row heading:'),t:tt('Üst ve alt başlık birleştirildi.','The upper and lower headings were joined.')});
  }
  else if(h<0){ header=Array.from({length:width},(_,i)=>tt(`Sütun ${i+1}`,`Column ${i+1}`)); notes.push({k:'Başlık satırı bulunamadı.',t:'Sütunlar numaralandırıldı.'}); h=-1; }
  else{
    header=rows[h].slice();
    if(h>0) notes.push({k:`Üstteki ${h} satır atlandı.`,t:'Başlık satırı olarak '+(h+1)+'. dolu satır seçildi.'});
  }
  let body=rows.slice(h+1);
  /* Tablonun altındaki dipnotlar (Kaynak: …, * notu, atıf) satır sayılmaz */
  if(width>=3){const cut=body.findIndex((r,i)=>i>=3&&filled(r)===1&&/^(notes?|notlar|dipnot(lar)?|aciklamalar|footnotes?|sources?|kaynak(lar)?) ?:?$/.test(fold(r.find(v=>!isBlank(v)))));
    let e=cut>0?cut:body.length,k=body.length-e;while(e>1&&filled(body[e-1])<=1&&body[e-1].every(v=>isBlank(v)||typeof v==='string')&&k<40){e--;k++}
    const long=cut>0||body.slice(e).some(r=>{const v=String(r.find(v=>!isBlank(v))||'');return v.length>45||/^([*(†‡]|\d?\)|not|note|kaynak|source|suggested|\u00a9)/i.test(v)});
    if(k&&long){body=body.slice(0,e);notes.push({k:tt('Dipnotlar:','Footnotes:'),t:tt(`Tablonun altındaki ${fmtInt(k)} not satırı veri sayılmadı.`,`${fmtInt(k)} note rows under the table were not counted as data.`)})}}
  const w=Math.max(width,header.length);
  const keep=[];
  for(let c=0;c<w;c++){
    const hasHead=!isBlank(header[c]);
    if(hasHead||body.some(r=>!isBlank(r[c]))) keep.push(c);
  }
  const seen=new Map();
  const names=keep.map(c=>{
    let n=isBlank(header[c])?tt(`Sütun ${c+1}`,`Column ${c+1}`):String(header[c]).replace(/\s+/g,' ').trim();
    const k=fold(n);
    if(seen.has(k)){seen.set(k,seen.get(k)+1);n=`${n} (${seen.get(k)})`}else seen.set(k,1);
    return n;
  });
  /* Okurken kırpılan boşluklar sayılır: Eşleşme kontrolü, Excel'deki dosyada DÜŞEYARA'nın #YOK vereceği satırları söyleyebilsin */
  const trims={};
  let data=body.map(r=>keep.map((c,k)=>{const v=r[c];if(typeof v!=='string')return v===undefined?null:v;
    const t=v.replace(/\s+/g,' ').trim();if(t!==v&&t){const m=trims[names[k]]||(trims[names[k]]=new Map());m.set(v,(m.get(v)||0)+1)}return t}));
  /* Hata veren hücreler: toplama girmez, bu yüzden toplamın eksik olduğu açıkça yazılır (dosyada ya da metin olarak) */
  keep.forEach((c,k)=>{let n=0,code='';const at=[];body.forEach((r,i)=>{const e=(r.err&&r.err[c])||errText(r[c]);if(!e) return;n++;code=code||e;if(at.length<5) at.push(r.no);data[i][k]=null});
    if(n) notes.push({k:tt(`${names[k]}:`,`${names[k]}:`),t:tt(`${fmtInt(n)} hücre hata veriyor (${code}), toplama ve ortalamaya girmedi. Satır: ${at.join(', ')}${n>5?', …':''}.`,`${fmtInt(n)} cells hold an error (${code}) and were left out of totals and averages. Row: ${at.join(', ')}${n>5?', …':''}.`),err:1})});
  if(nMerge) notes.push({k:tt('Birleştirilmiş hücreler:','Merged cells:'),t:tt(`Metin, altındaki ${fmtInt(nMerge)} hücreye de yazıldı; yoksa o satırlar gruplara girmezdi.`,`The text was also written to the ${fmtInt(nMerge)} cells below, so those rows are counted in their group.`)});
  {const g=h>=0&&mergeIndent(names,data,keep,header);if(g) notes.push(g)}
  notes.push(...fillOutline(names,data),...durationCols(names,data));
  const T=auditTotals(names,data,body.map(r=>r.no)),A=applyTotals(names,data,body,T),aud=T.audit;data=A.data;body=A.body;notes.push(...A.notes);if(A.shift) keep.unshift(-1);
  const nos=body.map(r=>r.no);data.forEach((r,i)=>{r.no=nos[i]}); /* okunamayan değer satırıyla yazılır */
  const cn=currencyCol(names,data,body,keep);if(cn) notes.push(cn);
  const wide=unpivotPeriods(names,data,{...(ctx||{}),nos,additive:!!(aud&&aud.ok)||!!T.up,above:above.flat().filter(v=>!isBlank(v)).map(String)})||unpivotSurvey(names,data);
  if(wide) return {names:wide.names,data:wide.data,notes:[...notes,...wide.notes],trims,nums:wide.nums,survey:wide.survey||null,ids:wide.ids||[],kind:wide.kind||null,ind:wide.ind||null,audit:auditJoin([aud,wide.audit]),alt:{names,data,notes}};
  return {names,data,notes,trims,audit:aud};
}
const isBlank=v=>v===null||v===undefined||(typeof v==='string'&&v.trim()==='');

/* ---------- Tarih ---------- */
const utc=(y,m,d)=>{const t=Date.UTC(y,m,d);const D=new Date(t);return D.getUTCFullYear()===y&&D.getUTCMonth()===m&&D.getUTCDate()===d?t:null};
function parseDateLoose(s,order){
  if(typeof s!=='string') return null;
  s=s.trim();let m;
  if((m=s.match(/^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})(?:[T ].*)?$/))) return utc(+m[1],+m[2]-1,+m[3]);
  if((m=s.match(/^(\d{1,2})[-/.](\d{1,2})[-/.](\d{4}|\d{2})(?:[T ].*)?$/))){
    let y=+m[3];if(y<100)y+=y<70?2000:1900;
    return order==='mdy'?utc(y,+m[1]-1,+m[2]):utc(y,+m[2]-1,+m[1]);
  }
  if((m=s.match(/^(\d{4})-(\d{1,2})$/))) return utc(+m[1],+m[2]-1,1);
  if((m=s.match(/^(\d{1,2})\.?\s+([\p{L}]+)\.?,?\s+(\d{4})$/u))){const mo=MONTH_LOOKUP.get(fold(m[2]));return mo===undefined?null:utc(+m[3],mo,+m[1])}
  if((m=s.match(/^([\p{L}]+)\.?\s+(\d{1,2}),?\s+(\d{4})$/u))){const mo=MONTH_LOOKUP.get(fold(m[1]));return mo===undefined?null:utc(+m[3],mo,+m[2])}
  if((m=s.match(/^([\p{L}]+)\.?[\s-]+(\d{4})$/u))){const mo=MONTH_LOOKUP.get(fold(m[1]));return mo===undefined?null:utc(+m[2],mo,1)}
  /* 1982 Apr, 2024 Ocak */
  if((m=s.match(/^(\d{4})[\s-]+([\p{L}]+)\.?$/u))){const mo=MONTH_LOOKUP.get(fold(m[2]));return mo===undefined?null:utc(+m[1],mo,1)}
  return null;
}
function dateOrder(vals){
  let dmy=0,mdy=0;
  for(const s of vals){
    if(typeof s!=='string') continue;
    const m=s.trim().match(/^(\d{1,2})[-/.](\d{1,2})[-/.](\d{2,4})/);
    if(!m) continue;
    if(+m[1]>12) dmy++; else if(+m[2]>12) mdy++;
  }
  return {order:mdy>dmy?'mdy':'dmy',dmy,mdy,ambiguous:dmy===0&&mdy===0&&vals.some(s=>typeof s==='string'&&/^\d{1,2}[-/.]\d{1,2}[-/.]\d{2,4}/.test(s.trim()))};
}
/* Bütün günler 12 ve altındaysa sıra değerden anlaşılmaz ("1/1/2024, 2/1/2024 … 12/1/2024": ABD'de aylık liste, bizde 12 günlük).
   Sırasıyla: hep aynı kalan parça gündür; nokta varsa gün.ay; AM/PM varsa ay/gün; dosyanın öbür tarih sütunları; ABD ayarlı tarayıcı. */
const US_LOCALE=(()=>{try{const l=(navigator.languages&&navigator.languages[0])||navigator.language||'';return /^en-(us|ph)$/i.test(l)||l.toLowerCase()==='en'&&/^America\//.test(Intl.DateTimeFormat().resolvedOptions().timeZone||'')}catch(e){return false}})();
function guessOrder(vals,fileOrd){
  const A=new Set(),B=new Set();let dot=0,ampm=0;
  for(const s of vals){const m=typeof s==='string'&&s.trim().match(/^(\d{1,2})([-/.])(\d{1,2})[-/.](\d{2,4})(.*)$/);if(!m) continue;
    A.add(+m[1]);B.add(+m[3]);if(m[2]==='.')dot++;if(/\b[ap]\.?m\b/i.test(m[5]))ampm++}
  if(A.size>=3&&B.size===1) return 'mdy';
  if(B.size>=3&&A.size===1) return 'dmy';
  if(dot) return 'dmy';
  if(ampm) return 'mdy';
  if(fileOrd&&fileOrd.dmy!==fileOrd.mdy) return fileOrd.mdy>fileOrd.dmy?'mdy':'dmy';
  return LANG==='en'&&US_LOCALE?'mdy':'dmy';
}

/* ---------- Sayı ---------- */
/* Sayının başındaki ya da sonundaki tipografik eksi (U+2212, kısa çizgi) düz eksiye çevrilir; yoksa hücre boş sayılıp toplamdan düşüyordu */
const stripNum=s=>String(s).replace(/[\s  ]/g,'').replace(/^(₺|\$|€|£|%|tl|try|usd|eur|gbp)/i,'').replace(/(₺|\$|€|£|tl|try|usd|eur|gbp|%)$/i,'').replace(/^(\(?)[\u2010-\u2013\u2212\ufe58\ufe63\uff0d](?=[\d.,])/,'$1-').replace(/(\d)[\u2010-\u2013\u2212\ufe58\ufe63\uff0d]$/,'$1-');
/* Rakam, nokta ve virgülden oluşan yazı: tablonun şekli (başlık mı, veri mi) için. Kod da (150.6.19.177) böyledir. */
const numShape=s=>{let t=stripNum(s);if(/^\(.*\)$/.test(t))t=t.slice(1,-1);return /^[+-]?(\d[\d.,]*\d|\d)(e[+-]?\d+)?$/i.test(t)||/^[+-]?[.,]\d+$/.test(t)||/^\d[\d.,]*\d?-$/.test(t)};
/* Birden çok ayraç yalnız geçerli binlik yazımında sayıdır: ilk öbek 1-3 hane ve sıfırla başlamaz, sonrakiler üç hane, en çok bir ondalık kısım
   (1.250.000, 1.250,50, 1,250.5; virgülle Hint yazımı 12,34,567). 150.6.19.177, 14..75 ve 4.5.6,7 sayı değildir (eklentideki eşi: GroupedOk) */
const GROUPED=/^(?:[1-9]\d{0,2}(?:(?:\.\d{3})+,\d+|(?:,\d{3})+\.\d+|(?:\.\d{3}){2,}|(?:,\d{3}){2,})|[1-9]\d?(?:,\d\d)+,\d{3}(?:\.\d+)?)$/;
const sepsOk=s=>!/[.,].*[.,]/.test(s)||GROUPED.test(stripNum(s).replace(/^\(|\)$/g,'').replace(/^[+-]|-$/g,'').replace(/e[+-]?\d+$/i,''));
const looksNumeric=s=>numShape(s)&&sepsOk(s);
/* Yalnız rakam ve en az iki noktadan oluşan yazı: hesap ve malzeme kodu, sürüm numarası, ama 1.250.000 da böyledir */
const dotted=s=>/^\s*\d+(?:\.\d+){2,}\s*$/.test(s);
/* 10E4, 1E5, 2E3: rakam, E, rakam. Raf ve ürün kodu böyle yazılır; sayıya dönünce 10E4 ile 1E5 aynı 100000 olup birleşiyordu (1 Ocak 2027).
   Sütundaki sayı yazımlı değerlerin hepsi düz rakam ya da bu biçimdeyse koddur. Tek bir ondalıklı ya da işaretli değer (1,5E+06, 1E+05, -3) sütunu
   sayı yapar: programlar bilimsel gösterimi böyle yazar (eklentideki eşi: ExpCode) */
const expCode=s=>/^\s*\d+e\d+\s*$/i.test(s);
const expColumn=vals=>{let k=false;for(const v of vals){if(typeof v==='number'){if(!Number.isInteger(v)||v<0) return false;continue}
  if(typeof v!=='string'||!numShape(v)) continue;if(expCode(v)) k=true;else if(!/^\s*\d+\s*$/.test(v)) return false}return k};
/* Excel'in sayıya ya da tarihe çevirebileceği yazı mı: 0 değil, 1 düz sayı (12; 0,5), 2 başka yazım (012, +5, %5, 1E5, 10-05, 1.10, 16 hane); eklentideki eşi: NumGibi */
const numGibi=s=>{if(!s||s.length>40||!/^[\d+\-.,%()\/:Ee$'\u00a0 €£₺]+$/.test(s)||!/\d/.test(s)) return 0;
  return /^-?(0|[1-9]\d*)([.,]\d*[1-9])?$/.test(s)&&s!=='-0'&&s.replace(/\D/g,'').length<=15?1:2};
/* Sütunda Excel'in aynı sayı sayabileceği farklı yazımlar olabilir mi (012 ile 12, 1E5 ile 10E4, 10-5 ile 10-05, son hanesi farklı 18 haneli barkodlar):
   SUMIFS bunları birlikte toplar. Gerçekten çakışıp çakışmadığına bakılmaz; metin yolu çakışma yokken de doğrudur (eklentide TamFix yalnız karışan etiketi ayırır) */
const twinCodes=vals=>{let ilk=null,iki=false,odd=false;for(const v of new Set(vals)){const s=typeof v==='number'?String(v):typeof v==='string'?v:'',k=typeof v==='number'?1:numGibi(s);
  if(!k) continue;if(k===2) odd=true;if(ilk===null) ilk=s.toUpperCase();else if(ilk!==s.toUpperCase()) iki=true;if(odd&&iki) return true}return false};
/* Böyle sütunda ölçüt metin aranır: joker yalnız metin hücreyi tutar, REPT uzunluğu sabitler. Etiket düz sayıysa (12; 0,5) hücre sayı da olabilir: "=" ile aranır,
   aynı sayıya düşen başka yazımlar dışarıda bırakılır. Beş ölçüt birlikte kullanılır (eklentideki eşi: ExpCrit) */
const expCrit=k=>[[`"="&${k}`,`"="&SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(${k},"~","~~"),"*","~*"),"?","~?")&"*"`],[`"<>*e*"`,`REPT("?",LEN(${k}))`],[`"<>"&REPT("?",LEN(${k})+1)&"*"`,`"*"`],[`"<>*%*"`,`"*"`],
  [`IF(AND(LEN(${k})>1,ABS(${k})<1),"<>"&SUBSTITUTE(${k},"0","",1)&"*","<>?*-")`,`"*"`]].map(([n,t])=>`IF(IFERROR(AND(LEN(${k})<16,${k}=""&--${k},ISERROR(FIND("E",${k}))),FALSE),${n},${t})`);
function decimalVote(s){
  const t=stripNum(s).replace(/[()+-]/g,'');
  const c=(t.match(/,/g)||[]).length,d=(t.match(/\./g)||[]).length;
  if(c&&d) return t.lastIndexOf(',')>t.lastIndexOf('.')?',':'.';
  if(c>1) return '.'; if(d>1) return ',';
  if(c===1) return /^[1-9]\d{0,2},\d{3}$/.test(t)?'?,':',';
  if(d===1) return /^[1-9]\d{0,2}\.\d{3}$/.test(t)?'?.':'.';
  return null;
}
/* "1.234" binlik mi ondalık mı: sütundaki öteki sayıların yazımı karar verir (eklentideki eşi: SepTally, SepRule).
   a: iki anlamlı değer, g: ayracın binlik olduğunu gösteren yazım (1.234,50), d1/d2/d3: 1, 2, 3+ ondalık haneli yazım, b2: iki haneli ve binliksiz (4321.50) */
function sepTally(vals){
  const k={'.':{a:0,g:0,d1:0,d2:0,d3:0,b2:0,ex:''},',':{a:0,g:0,d1:0,d2:0,d3:0,b2:0,ex:''}};
  for(const v of vals){
    if(typeof v!=='string'||!looksNumeric(v)) continue;
    const vt=decimalVote(v);if(!vt) continue;
    if(vt[0]==='?'){const q=k[vt[1]];q.a++;if(!q.ex)q.ex=v.trim();continue}
    const t=stripNum(v).replace(/[()+-]/g,''),o=vt===','?'.':',',p=t.indexOf(vt);
    if(t.includes(o)) k[o].g++;
    if(p<0) continue;
    const n=t.length-p-1,q=k[vt];
    if(n>2) q.d3++; else if(n<2) q.d1++; else {q.d2++;if(p>=4&&!t.includes(o)) q.b2++}
  }
  return k;
}
/* dec: oylamanın verdiği ondalık ayraç. 'cevir': iki anlamlı değer yine de binliktir. Kesin kanıt aynı ayracı binlik kullanan hücredir (1.234,50).
   Yalnız Türkçe arayüzde noktalı yazımda hep dört haneli ve iki kuruşlu tutarlar da yeter ("4321.50"; en az iki tane ve iki anlamlıların dörtte biri kadar):
   öteki yöne bununla dönülmez, "1,234 kg" yanındaki tek "1250,50" sütunu bin katına çıkarıyordu.
   'ondalik' / 'binlik': okuma değişmez ama kesin değildir, ilk ekranda söylenir. berabere: dosyanın geri kalanı da ayracı göstermiyor */
function sepRule(k,dec,berabere){
  const d2=dec===','?'.':',',s=k[dec],o=k[d2],bin=LANG==='en'?',':'.';
  if(s.a){
    if(o.g&&!s.g) return '';
    if(!o.a&&!o.g&&!s.d3&&(s.g||(dec==='.'&&bin==='.'&&!s.d1&&s.b2>1&&s.b2===s.d2&&s.b2*4>=s.a))) return 'cevir';
    if(o.a||s.g) return 'ondalik';
    return !s.d3&&(dec===bin||(s.d2&&!s.d1))?'ondalik':'';
  }
  if(!o.a||o.g) return '';
  if(o.d1+o.d2+o.d3) return 'binlik';
  return berabere&&d2!==bin&&!(s.d1+s.d2+s.d3)?'binlik':'';
}
/* Tek bir metindeki ondalık ayraç: "1,234" gibi iki türlü okunabilen yazımda arayüz dili belirler (VBA: TextDec) */
const textDec=s=>{const v=decimalVote(s);return v===','||v==='.'?v:LANG==='en'?'.':','};
function parseNum(v,dec){
  if(typeof v==='number') return Number.isFinite(v)?v:null;
  let t=String(v).trim(),neg=false;
  if(!sepsOk(t)) return null;
  t=stripNum(t);
  if(/^\(.*\)$/.test(t)){neg=true;t=t.slice(1,-1)}
  if(/-$/.test(t)){neg=true;t=t.slice(0,-1)}
  /* Değerin kendisi ayracı belli ediyorsa sütun genelindeki tahmini geçersiz kılar */
  const nComma=(t.match(/,/g)||[]).length,nDot=(t.match(/\./g)||[]).length;
  if(nComma&&nDot) dec=t.lastIndexOf(',')>t.lastIndexOf('.')?',':'.';
  else if(nComma>1) dec='.';
  else if(nDot>1) dec=',';
  /* Tek ayraç geçerli binlik yazımı değilse ("2331.40", "12,5") ondalıktır; sütunun geri kalanı öteki yazımda olsa bile. Yoksa 2331.40, 233140 okunuyordu */
  else if((nComma||nDot)&&!/^[+-]?[1-9]\d{0,2}[.,]\d{3}$/.test(t)) dec=nComma?',':'.';
  if(dec===','){t=t.replace(/\./g,'').replace(',','.')}else{t=t.replace(/,/g,'')}
  if(!/^[+-]?(\d+\.?\d*|\.\d+)(e[+-]?\d+)?$/i.test(t)) return null;
  const n=parseFloat(t);
  return Number.isFinite(n)?(neg?-Math.abs(n):n):null;
}
function detectUnit(vals){
  const c={};let n=0;
  for(const s of vals){
    if(typeof s!=='string') continue; n++;
    const m=s.match(/₺|\$|€|£|%|\b(tl|try|usd|eur|gbp)\b/i);
    if(m){const k=m[0].toLowerCase();c[k]=(c[k]||0)+1}
  }
  const best=Object.entries(c).sort((a,b)=>b[1]-a[1])[0];
  if(!best||best[1]<n*.5) return '';
  return {'tl':'₺','try':'₺','usd':'$','eur':'€','gbp':'£'}[best[0]]||best[0];
}

/* ---------- İsim ipuçları ---------- */
const ID_TOKENS=new Set(['id','no','kod','kodu','code','numara','numarasi','number','nr','tc','tckn','telefon','tel','phone','sku','uuid','guid','barkod','barcode','posta','zip','plaka','eposta','email','mail','iban','key','anahtar']);
/* Başka bir kaydı gösteren numara: from_station, "Varış İstasyonu", referred_by. Adı bir yeri ya da kişiyi söyler, numarası toplanmaz (eklentideki IsRefName ile aynı) */
const refName=toks=>toks.length>0&&(['station','istasyon','istasyonu'].includes(toks[toks.length-1])||(toks.length>1&&toks[toks.length-1]==='by'));
/* Noktalı değeri kod olan başlıklar (eklentideki IsCodeName ile aynı liste); "Hesap Bakiyesi" ölçüdür, sayılmaz */
const CODE_HEAD=new Set('hesap hesabi account gl ledger malzeme material parca part urun product item sku lokasyon location raf adres address seri serial surum version'.split(' '));
const HOUR_WORDS=new Set(['saat','hour','of','day','dilimi','gun']);
const DIM_TOKENS=new Set(['saat','hour','yil','year','ay','month','ceyrek','quarter','hafta','week','gun','day','donem','period','sinif','grade','kat']);
const MEASURE_PREFIX=['stok','mevcut','eldeki','envanter','deger','hedef','butce','kota','koli','palet','emniyet','kritik','maks','ciro','gelir','satis','tutar','revenue','sales','amount','profit','toplam','total','adet','aded','miktar','quantity','qty','gider','maliyet','cost','harcama','expense','bakiye','balance','sayi','count','fiyat','price','oran','rate','ratio','puan','skor','score','yuzde','percent','marj','margin','ortalama','avg','average','mean','sicaklik','temp','derece','maas','salary','sure','duration','kilo','agirlik','weight','boy','hacim','volume','kar','yas','age',
  /* Türkçe adların İngilizcesi: eksikken "Cartons" sütunu ölçü sayılmıyor, İngilizce rapor yalnız kayıt sayısıyla özetleniyordu (29 Aralık 2026) */
  'stock','inventory','value','target','budget','quota','carton','pallet','income','turnover'];
const MEAN_PREFIX=['fiyat','price','oran','rate','ratio','puan','skor','score','yuzde','percent','marj','margin','ortalama','avg','average','mean','sicaklik','temp','derece','maas','salary','sure','duration','kilo','agirlik','weight','boy','nps','yas','age'];
/* Toplanınca anlamı kalmayan ölçüler: başlık bunu söylüyorsa ortalama alınır (eklentideki OzNonAdd ile aynı liste) */
const NONADD_PREFIX=['oran','rate','ratio','yuzde','percent','puan','skor','score','marj','margin','ortalama','avg','average','mean','sicaklik','temp','derece','nps','kidem','tenure','doluluk','verim'];
const unitPrice=t=>hasPrefix(t,['birim','unit'])&&hasPrefix(t,['fiyat','price','maliyet','cost']); /* birim fiyat toplanmaz */
const NONADD_TOK=new Set(['not','notu','grade','csat','memnuniyet','ilerleme','progress','tamamlanma','oee','bounce']);
/* Panonun ortalamasını aldığı ölçü özette de toplanmaz (boy, kilo, fiyat, maaş). Süre ayrı: duruş süresi toplanabilir, ona ozLate bakar. */
const MEAN_NOSUM=['fiyat','price','maas','salary','kilo','agirlik','weight','boy','height'];
const nonAdd=c=>!!c.na||hasPrefix(tokens(c.name),MEAN_NOSUM)||tokens(c.name).some(t=>NONADD_TOK.has(t))||c.unit==='%'||hasPrefix(tokens(c.name),NONADD_PREFIX)||tokens(c.name).some(t=>t==='yas'||t==='age')||unitPrice(tokens(c.name));
const GEO_TOK=new Set(['lat','latitude','enlem','lon','long','lng','longitude','boylam']);
const SUM_RANK=['ciro','gelir','revenue','satis','sales','tutar','amount','kar','profit','toplam','total','adet','miktar','quantity','qty'];
const EXACT=new Set(['kar','yas','age','boy']);
const hasPrefix=(toks,list)=>toks.some(t=>list.some(p=>EXACT.has(p)?t===p:t.startsWith(p)));

/* Bozuk kodlanmış Türkçe: UTF-8 baytları cp1252/latin1 diye okunmuş (Ä° → İ). Eklentideki FixMojibakePairs ile aynı tablo. */
const MOJI_PAIRS=[['Ä±','ı'],['Ä°','İ'],['ÅŸ','ş'],['Å\u009f','ş'],['Åž','Ş'],['Å\u009e','Ş'],['ÄŸ','ğ'],['Ä\u009f','ğ'],['Äž','Ğ'],['Ä\u009e','Ğ'],['Ã¼','ü'],['Ãœ','Ü'],['Ã\u009c','Ü'],['Ã¶','ö'],['Ã–','Ö'],['Ã\u0096','Ö'],['Ã§','ç'],['Ã‡','Ç'],['Ã\u0087','Ç']];
function fixMojibakePairs(s){if(!/[ÄÅÃ]/.test(s))return s;let r=s;MOJI_PAIRS.forEach(([a,b])=>{r=r.split(a).join(b)});return r}

/* ---------- Temizleme hattı ---------- */
const STATE={};
function ingestRaw(names,data,baseNotes,fileName,sheet,sheetNames,workbook){
  if(typeof OZ!=='undefined') OZ.ov={};
  Object.assign(STATE,{names,rawData:data,baseNotes,fileName,sheet,sheetNames,workbook,
    opts:{dropTotals:true,dropDupes:false,mergeVariants:true,dropOutliers:true,fixText:true},overrides:{},aggOverride:{},filters:{},dateFrom:null,dateTo:null,datePreset:'all',specs:[],customized:false,colorMap:new Map()});
}
function buildDataset(){
  const {names,rawData,opts,overrides}=STATE;
  /* Eski kayıtlı düzenlerde bu iki seçenek yok: varsayılan açık */
  if(opts.dropOutliers===undefined) opts.dropOutliers=true;
  if(opts.fixText===undefined) opts.fixText=true;
  const notes=[...STATE.baseNotes];
  /* Toplam satırları */
  /* "Marmara Toplamı": önündeki ad aynı sütunda (ya da herhangi bir sütunda) değer olarak geçiyorsa alt toplamdır */
  const known=new Set();
  for(const r of rawData) for(const v of r.slice(0,4)) if(typeof v==='string'&&v&&known.size<20000) known.add(fold(v));
  let totals=0,working=[];
  const nCore=names.length-(STATE.sourceNames||[]).length;
  for(const r of rawData){
    const core=r.slice(0,nCore);
    if(!core.some(v=>!isMissing(v))) continue;
    const l=totalLabel(core,known),isTotal=!!l&&l.k!=='w';
    if(isTotal){totals++; if(opts.dropTotals) continue}
    working.push(r);
  }
  /* Yinelenenler */
  const seen=new Set();let dupes=0;const dedup=[];
  for(const r of working){
    const k=JSON.stringify(r.slice(0,nCore)); /* Kaynak sütunları hariç: dosyalar arası tekrar da yakalanır */
    if(seen.has(k)){dupes++; if(opts.dropDupes) continue}
    else seen.add(k);
    dedup.push(r);
  }
  working=dedup;
  let N=working.length;
  /* Sayı ayracı için dosya genelinde oy */
  let fileVote={',':0,'.':0};
  for(let c=0;c<names.length;c++) for(let i=0;i<Math.min(N,2000);i++){
    const v=working[i][c];if(typeof v==='string'&&looksNumeric(v)){const d=decimalVote(v);if(d===','||d==='.')fileVote[d]++}
  }
  /* Gün-ay sırası için dosya geneli: bir sütunda 25/1 ya da 1/25 varsa belirsiz sütunlar da o sırayla okunur */
  const fileOrd={dmy:0,mdy:0};
  for(let c=0;c<names.length;c++){const v=[];for(let i=0;i<Math.min(N,2000);i++)v.push(working[i][c]);const o=dateOrder(v);if(o.mdy>o.dmy)fileOrd.mdy++;else if(o.dmy>o.mdy)fileOrd.dmy++}
  fileVote.ord=fileOrd;
  const yp=yearPeriod(names,working,overrides);if(yp) notes.push(yp);
  let columns=names.map((name,c)=>buildColumn(name,c,working,fileVote,overrides[name]));
  /* Aykırı satırlar (eklentideki OzFindOutliers ile aynı kural): sayı sütununda çeyrekler açıklığının 10 katı dışında,
     sütunun %1'inden az, geri kalan en büyük değerin en az 10 katı ve toplam en çok 5 satır. Veri girişi hatası gibi duranlar varsayılan olarak hesaba katılmaz. */
  const outSet=new Set(),outList=[];
  columns.forEach(col=>{(col.outRows||[]).forEach(i=>{outSet.add(i);outList.push({name:col.name,v:col.values[i],unit:col.unit})})});
  let outDropped=0;
  if(outSet.size>5){outSet.clear();outList.length=0}
  else if(outSet.size&&opts.dropOutliers!==false){
    working=working.filter((_,i)=>!outSet.has(i));outDropped=outSet.size;N=working.length;
    const first=columns;
    columns=names.map((name,c)=>buildColumn(name,c,working,fileVote,overrides[name]));
    /* İkinci geçişte yeni aykırı aranmaz: yalnız ilk bulunanlar çıkarılır */
    columns.forEach((col,k)=>{col.outliers=0;col.outRows=null;col.mojibake=first[k].mojibake;col.mojEx=first[k].mojEx;
      /* Kuşku doğuran tek hücre aykırı diye çıkarılsa da not kalır */
      if(first[k].sepSor&&!col.kodNot&&col.type==='number'&&col.dec===first[k].dec){col.kodNot=first[k].kodNot;col.sepSor=true}});
  }
  /* Sayının anlamı: sütunlar birbirine bakılarak sınanır; karar sütunun yanına ve bildirimlere yazılır */
  if(opts.meaning!==false){
    const mean=meaningPass(columns,N,overrides);
    if(mean.size) columns=columns.map((col,k)=>{const m=mean.get(col.name);if(!m) return col;
      let nc=col;
      if(m.type){nc=buildColumn(col.name,k,working,fileVote,m.type);nc.autoType=m.type;nc.outliers=0;nc.outRows=null;nc.mojibake=col.mojibake;nc.mojEx=col.mojEx;if(m.type==='category')nc.ordered=true}
      if(m.na){nc.na=true;nc.cum=!!m.cum;nc.geo=!!m.geo;if(!STATE.aggOverride[col.name])nc.agg='mean'}
      nc.sem=m.why;nc.unsure=!!m.unsure;
      return nc});
  }
  /* Bildirimler */
  if(outDropped){
    const ex=outList.slice(0,2).map(o=>`${o.name} ${fmtNum(o.v)}`).join(', ');
    notes.push({k:tt('Aykırı satır:','Outlier rows:'),t:tt(`${fmtInt(outDropped)} satır hesaba katılmadı (${ex}). Değer genel dağılımın çok dışında, veri girişi hatası olabilir. Katmak için Veriyi düzelt > Veri kontrolü.`,`${fmtInt(outDropped)} rows were left out (${ex}). The value lies far outside the overall distribution and may be a data entry error. To include them: Fix data > Data check.`)});
  }
  columns.forEach(col=>{
    if(col.mojibake) notes.push({k:col.name+':',t:STATE.opts.fixText!==false?tt(`${fmtInt(col.mojibake)} hücrede bozuk Türkçe karakter onarıldı. Örnek: ${col.mojEx[0]} → ${col.mojEx[1]}`,`Broken Turkish characters were repaired in ${fmtInt(col.mojibake)} cells. Example: ${col.mojEx[0]} → ${col.mojEx[1]}`):tt(`${fmtInt(col.mojibake)} hücrede bozuk Türkçe karakter var (onarma kapalı). Örnek: ${col.mojEx[0]}`,`${fmtInt(col.mojibake)} cells have broken Turkish characters (repair is off). Example: ${col.mojEx[0]}`)});
  });
  columns.forEach(col=>{
    if(col.invalid) notes.push({k:col.name+':',t:tt(`${fmtInt(col.invalid)} değer ${col.type==='date'?'tarih':'sayı'} olarak okunamadı, boş sayıldı.`,`${fmtInt(col.invalid)} values could not be read as ${col.type==='date'?'dates':'numbers'} and were treated as blank.`)+((col.invalidAt||[]).length?tt(` Satır: ${col.invalidAt.join(', ')}${col.invalid>5?', …':''}.`,` Row: ${col.invalidAt.join(', ')}${col.invalid>5?', …':''}.`):''),ex:col.invalidEx});
    if(col.merged&&col.merged.length&&opts.mergeVariants){
      const m=col.merged[0];
      notes.push({k:col.name+':',t:`${col.merged.length} değerin farklı yazımları birleşti. Örnek: ${m.variants.slice(0,3).join(', ')} → ${m.to}`});
    }
    if(col.apart&&col.apart.length&&opts.mergeVariants) notes.push({k:col.name+':',t:tt(`${fmtInt(col.apart.length)} değer yalnız işaretle ya da Türkçe harfle ayrılıyor; ayrı sayıldı. Örnek: ${col.apart[0].slice(0,3).join(', ')}`,`${fmtInt(col.apart.length)} values differ only by a sign or a Turkish letter; they were counted separately. Example: ${col.apart[0].slice(0,3).join(', ')}`)});
    if(col.ambig) notes.push({k:col.name+':',t:col.ambig});
    if(col.ayNot) notes.push({k:col.name+':',t:col.ayNot});
    if(col.kodNot) notes.push({k:col.name+':',t:col.kodNot});
    if(col.sem) notes.push({k:col.name+':',t:tt(col.sem[0].charAt(0).toUpperCase()+col.sem[0].slice(1)+'. Yanlışsa sütun tipini değiştir.',col.sem[1].charAt(0).toUpperCase()+col.sem[1].slice(1)+'. Change the column type if this is wrong.'),sem:1});
    if(col.outliers) notes.push({k:col.name+':',t:`${fmtInt(col.outliers)} değer genel dağılımın çok dışında. En uç değer: ${fmtNum(col.outlierMax)}. Veri girişi hatası olabilir.`});
  });
  columns.forEach(col=>{if(col.type!=='date')return;const k=dateCore(col);if(k&&k.cut){const far=k.hi>k.max?k.hi:k.lo;
    notes.push({k:col.name+':',t:tt(`${fmtInt(k.cut)} satırın tarihi öbürlerinden çok uzakta (${fmtDate(far)}); yazım hatası olabilir, dönem hesabına katılmadı.`,`${fmtInt(k.cut)} rows have a date far from all the others (${fmtDate(far)}); possibly a typo, so they were left out of the period calculation.`),stray:1})}});
  const monthish=columns.filter(c=>c.type==='number'&&MONTH_LOOKUP.has(fold(c.name))).length;
  if(monthish>=4&&!(typeof MODEL!=='undefined'&&MODEL.tables.some(t=>t.alt&&!t.tidy))) notes.push({k:'Geniş format:',t:'Aylar ayrı sütunlarda duruyor. Trend için her satırda bir tarih ve bir değer olan tablo gerekir.'});
  const missingCols=columns.filter(c=>c.missing/Math.max(N,1)>.2);
  if(missingCols.length) notes.push({k:'Çok boşluk:',t:missingCols.map(c=>`${c.name} (${pctS(Math.round(c.missing/N*100))})`).join(', ')});
  Object.assign(STATE,{columns,N,totals,dupes,notes,outliers:outSet.size,outDropped,outList,mojibake:columns.reduce((a,c)=>a+(c.mojibake||0),0)});
  STATE.byName=new Map(columns.map(c=>[c.name,c]));
  STATE.mask=null;
  const ik=STATE.ind&&STATE.byName.get(STATE.ind);
  STATE.cur=ik&&ik.type!=='number'?{name:ik.name,vals:[...new Set(ik.values.filter(v=>v!==null))],ind:true}:findCurrency(columns);
}
/* Tarih sütunu olmayan tabloda yıl sütunu dönemdir: her birim (ülke, şube) yıllar boyunca tekrar ediyor ve (birim, yıl) tekil,
   ya da her satır ayrı bir yıl. Yıl, ay ve gün ayrı sütunlardaysa birleştirilir. Yoksa bütün yıllar tek toplama dökülür
   (26 Aralık 2026: ülkelerin 60 yıllık GSYH'si üst üste toplanıp "18.924 trilyon" yazılmıştı). Doğum yılı gibi birimin özelliği olan yıl dönem sayılmaz. */
function yearPeriod(names,rows,overrides){
  const N=rows.length;if(N<8) return null;
  const S=Math.min(N,400),isDate=v=>typeof v==='string'&&(parseDateLoose(v)!==null||/^\d{4}-\d{2}-\d{2}/.test(v));
  for(let c=0;c<names.length;c++){let n=0,k=0;for(let i=0;i<S;i++){const v=rows[i][c];if(isMissing(v))continue;n++;if(isDate(v))k++}if(n&&k/n>=.85) return null}
  const intv=v=>typeof v==='number'?(Number.isInteger(v)?v:null):(typeof v==='string'&&/^\d{1,4}$/.test(v.trim())?+v.trim():null);
  const rng=(c,a,b)=>{let n=0;for(let i=0;i<N;i++){const v=rows[i][c];if(isMissing(v))continue;const x=intv(v);if(x===null||x<a||x>b)return 0;n++}return n};
  for(let c=0;c<names.length;c++){
    if(overrides[names[c]]||rng(c,1900,2100)<N*.98) continue;
    const ys=new Set();for(let i=0;i<N;i++){const x=intv(rows[i][c]);if(x!==null)ys.add(x)}
    if(ys.size<3) continue;
    /* yıl, ay, gün yan yana */
    if(c+2<names.length&&rng(c+1,1,12)>=N*.98&&rng(c+2,1,31)>=N*.98){
      let ok=0;for(let i=0;i<N;i++){const y=intv(rows[i][c]),m=intv(rows[i][c+1]),d=intv(rows[i][c+2]);if(y!==null&&m!==null&&d!==null&&utc(y,m-1,d)!==null)ok++}
      if(ok>=N*.98){for(let i=0;i<N;i++){const y=intv(rows[i][c]),m=intv(rows[i][c+1]),d=intv(rows[i][c+2]);rows[i]=rows[i].slice();rows[i][c]=y!==null&&m!==null&&d!==null&&utc(y,m-1,d)!==null?`${y}-${String(m).padStart(2,'0')}-${String(d).padStart(2,'0')}`:null}
        return {k:names[c]+':',t:tt(`${names[c]}, ${names[c+1]} ve ${names[c+2]} sütunları birlikte tarih olarak okundu.`,`${names[c]}, ${names[c+1]} and ${names[c+2]} were read together as a date.`)}}
    }
    let panel=ys.size>=N*.98&&N>=5;
    if(!panel) for(let e=0;e<names.length&&!panel;e++){ if(e===c) continue;
      const ent=new Map(),pair=new Set();let n=0,str=0;
      for(let i=0;i<N;i++){const a=rows[i][e],y=intv(rows[i][c]);if(isMissing(a)||y===null)continue;n++;if(typeof a==='string'&&!looksNumeric(a))str++;const k=String(a);ent.set(k,(ent.get(k)||0)+1);pair.add(k+'|'+y)}
      if(n<N*.9||str<n*.9||ent.size<2||ent.size>n/3) continue;
      if(pair.size>=n*.95&&n/ent.size>=3) panel=true;
    }
    if(!panel) continue;
    for(let i=0;i<N;i++){const y=intv(rows[i][c]);rows[i]=rows[i].slice();rows[i][c]=y===null?null:`${y}-01-01`}
    return {k:names[c]+':',t:tt('Yıl sütunu dönem olarak okundu; yıllar üst üste toplanmaz, son yıl öncekiyle karşılaştırılır.','The year column was read as the period; years are not added together, the latest year is compared with the one before.')};
  }
  return null;
}
/* Başlık "yıl, ay, çeyrek..." diyorsa değerler de o döneme uymalı: "Kıdem (Yıl)" 0-30 bir dönem değil ölçüdür */
function dimFits(toks,nums,u){
  let mn=Infinity,mx=-Infinity;for(const v of nums){if(v<mn)mn=v;if(v>mx)mx=v}
  const has=w=>toks.some(t=>w.includes(t));
  /* "Saat" günün saati (0-23) olabilir, çalışılan saat de: yalnız başlık başka şey demiyorsa ve gün boyuna yayılıyorsa dönemdir */
  if(has(['saat','hour'])) return toks.every(t=>HOUR_WORDS.has(t))&&mn>=0&&mx<=24&&u>=12;
  if(has(['yil','year'])) return mn>=1900&&mx<=2100;
  if(has(['ay','month'])) return mn>=1&&mx<=12;
  if(has(['ceyrek','quarter'])) return mn>=1&&mx<=4;
  if(has(['hafta','week'])) return mn>=1&&mx<=53;
  if(has(['gun','day'])) return mn>=1&&mx<=31;
  return u<=20;
}

/* ---------- Sayının anlamı: "bu sayı toplanır mı?" (25 Aralık 2026) ----------
   Sütun tek tek okunurken yalnız "sayı mı" sorusu cevaplanıyordu; toplamı en büyük olan sütun ana sayı olduğu için
   sicil, posta kodu, bakiye ve sayaç endeksi özetin başlığına çıkıyordu. Burada sütunlar birbirine bakılarak sınanır.
   Başlık yalnız veto eder (adı açıkça ölçü diyen sütun numara sayılmaz); kararı değer verir.
   Dönen: ad -> {type?:'id'|'category', na?:true, cum?:true, why:[tr,en]} */
function meaningPass(columns,N,overrides){
  const out=new Map();if(N<8) return out;
  /* Satıra çevrilen dönem değerleri (forceNum) ölçüdür, numara ya da yıl sınamasına girmez; ama birikimli olabilir (ülke başına toplam vaka) */
  const forced=c=>(STATE.forceNum||[]).includes(c.name);
  const nums=columns.filter(c=>c.type==='number'&&!overrides[c.name]&&c.uniq>1);
  if(!nums.length) return out;
  const cats=columns.filter(c=>(c.type==='category'||c.type==='text'||c.type==='id')&&!c.source&&c.uniq>1);
  const mh=c=>hasPrefix(tokens(c.name),MEASURE_PREFIX);
  const key=(c,i)=>{const v=c.values[i];return v===null||v===undefined||v===''?null:(typeof v==='string'?fold(v).trim():String(v))};
  /* Büyük dosyada sınamalar ilk 200 bin satırda yapılır; kırılım anahtarları bir kez sayıya çevrilir */
  const M=Math.min(N,200000),codes=new Map();
  const code=d=>{let a=codes.get(d);if(a)return a;a=new Int32Array(M);const ix=new Map();for(let i=0;i<M;i++){const k=key(d,i);if(k===null){a[i]=-1;continue}let j=ix.get(k);if(j===undefined){j=ix.size;ix.set(k,j)}a[i]=j}a.k=ix.size;codes.set(d,a);return a};
  const corr=(a,b)=>{let k=0,sa=0,sb=0,saa=0,sbb=0,sab=0;const st=Math.max(1,Math.floor(M/50000));for(let i=0;i<M;i+=st){const x=a[i],y=b[i];if(x===null||y===null)continue;k++;sa+=x;sb+=y;saa+=x*x;sbb+=y*y;sab+=x*y}
    if(k<8)return null;const va=saa-sa*sa/k,vb=sbb-sb*sb/k;return va>0&&vb>0?(sab-sa*sb/k)/Math.sqrt(va*vb):null};
  const dateCol=columns.filter(d=>d.type==='date'&&d.uniq>1).sort((a,b)=>b.uniq-a.uniq)[0]||null;
  /* Satırlar tarihe göre sıralı mı (artan)? */
  const dateSorted=dateCol?(()=>{let p=null,n=0,up=0;for(let i=0;i<M;i++){const x=dateCol.values[i];if(x===null)continue;if(p!==null){n++;if(x>=p)up++}p=x}return n>=8&&up/n>=0.98})():false;
  /* Koordinat çifti: biri ±90, öteki ±180 içinde, ikisi de çok ondalıklı */
  const coordLike=(c,lim)=>{let n=0,dec=0;const k=tokens(c.name).some(t=>GEO_TOK.has(t))?1:1000;for(let i=0;i<M;i++){const x=c.values[i];if(x===null)continue;if(x<-lim||x>lim)return false;n++;if(Math.abs(x*k-Math.round(x*k))>1e-7)dec++}return n>=8&&dec>=n*0.7};
  /* A her değerinde B hep aynı mı? (tutan satır payı) */
  const fd=(A,B)=>{const m=new Map();let n=0,bad=0;for(let i=0;i<N;i++){const a=key(A,i),b=key(B,i);if(a===null||b===null)continue;n++;const o=m.get(a);if(o===undefined)m.set(a,b);else if(o!==b)bad++}return n?1-bad/n:0};
  for(const c of nums){
    const v=c.values;let n=0,ints=true,mn=Infinity,mx=-Infinity;
    for(const x of v){if(x===null)continue;n++;if(!Number.isInteger(x))ints=false;if(x<mn)mn=x;if(x>mx)mx=x}
    if(n<8) continue;
    const u=c.uniq,hint=mh(c);
    const cumOf=()=>{
    /* 4a. Birikimli: satırlar tarihe göre sıralı ve sayı tarihle birlikte hiç azalmıyor (toplam hasta, kümülatif satış) */
    /* Her tarihte tek satır olmalı: aynı ayda üç bölge yazan, düzenli büyüyen bir satış tablosu da "hiç azalmıyor" görünür */
    if(dateSorted&&dateCol.uniq>=n*0.9&&mn>=0&&n>=20){let m=0,up=0,st=0,pp=null;for(let i=0;i<M;i++){const x=v[i];if(x===null)continue;if(pp!==null){m++;if(x>=pp)up++;if(x>pp)st++}pp=x}
      if(m>=19&&up/m>=(hint?0.985:0.97)&&st/m>=0.5){return ({na:true,cum:true,why:[`${dateCol.name} ilerledikçe hiç azalmıyor; birikimli sayıldı, toplanmadı`,`never falls as ${dateCol.name} advances; read as a running total, not summed`]})}}
    /* 4c. Birikimli: her birimin (ilçe, hesap, sayaç) kendi içinde hiç azalmıyor. Birimler iç içe sıralı olsa da yakalanır. */
    /* Dosya bu sütuna göre sıralıysa (sıra numarası, küçükten büyüğe dizilmiş tutar) her kırılımda da artar; birikimli sayılmaz */
    const gSorted=(()=>{let m=0,up=0,pp=null;for(let i=0;i<M;i++){const x=v[i];if(x===null)continue;if(pp!==null){m++;if(x>=pp)up++}pp=x}return m>0&&up/m>=0.98})();
    if(mn>=0&&n>=40){
      const e=cats.filter(d=>(d.type==='category'||d.type==='id'||d.type==='text')&&d.uniq>=2&&d.uniq<=n/5).sort((a,b)=>b.uniq-a.uniq).slice(0,4).find(d=>{const cd=code(d),last=new Float64Array(cd.k).fill(NaN);let m=0,up=0,st=0,nb=0,db=0,pk=-1,pv=0;
        for(let i=0;i<M;i++){const x=v[i],k=cd[i];if(x===null||k<0)continue;const o=last[k];if(o===o){m++;if(x>=o)up++;if(x>o)st++}last[k]=x;if(pk>=0&&k!==pk){nb++;if(x<pv)db++}pk=k;pv=x}
        /* Sıralı dosya: birim değişirken de düşmüyorsa sütun sıra numarasıdır. Birimler alt alta dizilmiş birikimli sayı ise her birim başında
           baştan başlar (ülke ülke toplam vaka); o birikimlidir. */
        if(gSorted&&(nb===0||db/nb<0.3)) return false;
        /* Uzun süre sabit kalan birikimli sayı da (salgının başı ve sonu) birikimlidir: neredeyse hiç azalmıyorsa artış payı düşük olabilir */
        return m>=Math.max(30,Math.min(n,M)*0.5)&&((up/m>=(hint?0.995:0.97)&&st/m>=0.4)||(m>=200&&up/m>=(hint?0.997:0.985)&&st/m>=0.1))});
      if(e){return ({na:true,cum:true,why:[`her ${e.name} için hiç azalmıyor; birikimli sayıldı, toplanmadı`,`never falls within each ${e.name}; read as a cumulative figure, not summed`]})}
    }
    /* 4d. Bakiye: her hesabın kendi içinde satır = o hesabın önceki satırı ± başka bir sütun (hesaplar iç içe sıralı banka dökümü) */
    if(n>=40){const ents=cats.filter(d=>(d.type==='category'||d.type==='id'||d.type==='text')&&d.uniq>=2&&d.uniq<=n/5).sort((a,b)=>b.uniq-a.uniq).slice(0,3);
      for(const d of ents){const cd=code(d);
        for(const t of columns.filter(x=>x.type==='number'&&x!==c).slice(0,8)){const last=new Float64Array(cd.k).fill(NaN);let m=0,f=0;
          /* Yalnız hareket olan satırlar sayılır: çoğu satırı sıfır olan iki sütun "0 = 0" ile eşleşmiş görünür */
          for(let i=0;i<M;i++){const x=v[i],k=cd[i];if(x===null||k<0)continue;const o=last[k];if(o===o){const y=t.values[i];if(y!==null&&y!==0){m++;if(Math.abs(Math.abs(x-o)-Math.abs(y))<=Math.abs(x)*1e-9+0.011)f++}}last[k]=x}
          if(m>=Math.max(30,Math.min(n,M)*0.5)&&f/m>=0.85) return ({na:true,cum:true,why:[`her ${d.name} için satır, öncekine ${t.name} eklenip çıkarılarak oluşuyor; bakiye sayıldı, toplanmadı`,`within each ${d.name} every row is the previous one plus or minus ${t.name}; read as a balance, not summed`]})}}}
      return null};
    if(forced(c)){const r=cumOf();if(r)out.set(c.name,r);continue}
    /* 0a. Koordinat: enlem ve boylam yan yana durur; toplamı da ortalaması da bir şey söylemez */
    if(!ints&&!hint){const ci=columns.indexOf(c),nb=[columns[ci-1],columns[ci+1]].filter(d=>d&&d.type==='number'&&d!==c);
      const pr=nb.find(d=>(coordLike(c,90)&&coordLike(d,180))||(coordLike(c,180)&&coordLike(d,90)));
      const geoName=d=>tokens(d.name).some(t=>GEO_TOK.has(t));
      /* İki ondalıklı oran ya da logaritma da bu aralığa sığar (98 gerçek dosyada bir sigorta ağırlığı koordinat sanıldı): sütunlardan birinin
         adı enlem ya da boylam demeli. Adsız koordinat zaten kanıtsız kalır ve toplanmaz. */
      if(pr&&(geoName(c)||geoName(pr))){out.set(c.name,{na:true,geo:true,why:[`${pr.name} ile birlikte koordinat gibi duruyor (enlem ve boylam); toplanmadı`,`together with ${pr.name} it looks like coordinates (latitude and longitude); not summed`]});continue}}
    /* 0b. Numara: değeri bir kırılımı neredeyse tek başına belirliyor (her uçuş numarası tek havayolu, her sipariş numarası tek müşteri).
       Adet ya da tutar bunu yapmaz. Kırılımın en sık değerinin payı düşülür ki tek değerli sütunlar yanıltmasın. */
    if(ints&&!hint&&u>=20&&u<=n/3&&!columns.filter(t=>t.type==='number'&&t!==c).slice(0,6).some(t=>{const r=corr(v,t.values);return r!==null&&Math.abs(r)>=0.5})){
      /* Başka bir ölçüyle birlikte artıp azalan sayı numara olamaz (işlem sayısı ile hata sayısı) */
      const cc=code(c),det=cats.filter(d=>d.type==='category'&&d.uniq>=3&&d.uniq<u).slice(0,8).find(d=>{const cd=code(d),first=new Int32Array(cc.k).fill(-2),cnt=new Int32Array(cd.k);let m=0,bad=0;
        for(let i=0;i<M;i++){const a=cc[i],b=cd[i];if(a<0||b<0)continue;m++;cnt[b]++;if(first[a]===-2)first[a]=b;else if(first[a]!==b)bad++}
        if(m<50) return false;let top=0;for(const x of cnt)if(x>top)top=x;const base=top/m,f=1-bad/m;return base<0.9&&(f-base)/(1-base)>=0.85});
      if(det){out.set(c.name,{type:'id',why:[`her değeri neredeyse hep aynı ${det.name} ile geçiyor; numara sayıldı, toplanmadı`,`each value almost always goes with the same ${det.name}; read as a code, not summed`]});continue}}
    /* 1. Kimlik: tekrar eden tam sayı, bir metin sütunuyla birebir eşleşiyor (her sicil tek kişi, her kişi tek sicil) */
    if(ints&&!hint&&u>=3&&u<=n*0.5){
      const p=cats.find(d=>d.type!=='id'&&d.uniq>=u*0.8&&d.uniq<=u*1.25&&fd(c,d)>=0.97&&fd(d,c)>=0.8); /* ters yön gevşek: iki kişi aynı adı taşıyabilir */
      if(p){out.set(c.name,{type:'id',why:[`her değeri tek bir ${p.name} değerine karşılık geliyor; numara sayıldı, toplanmadı`,`each value maps to a single ${p.name}; read as a code, not summed`]});continue}
      /* 2. Kod: tekrar eden, seyrek dağılmış tam sayı (5 haneli sicil, müşteri no, arıza kodu). Adet gibi sayımlar sık ve bitişiktir (1..40). */
      const lenAll=(()=>{const L=new Set();for(const x of v)if(x!==null)L.add(String(x).length);return L.size===1?[...L][0]:0})();
      /* Küçük dosyada da: 5+ haneli, hep aynı uzunlukta, aralıklı ve en az bir kez tekrar eden numara */
      if(lenAll>=5&&u<n&&(mx-mn+1)>=20*u){out.set(c.name,{type:'id',why:['hep aynı uzunlukta, tekrar eden ve aralıklı numara; kod sayıldı, toplanmadı','same-length, repeating, widely spaced numbers; read as a code, not summed']});continue}
      if(mn>=100&&(mx-mn+1)>=20*u&&n>=5*u){
        const lens=new Set();for(const x of v)if(x!==null)lens.add(String(x).length);
        if(lens.size===1){out.set(c.name,{type:'id',why:['hep aynı uzunlukta, tekrar eden ve aralıklı numara; kod sayıldı, toplanmadı','same-length, repeating, widely spaced numbers; read as a code, not summed']});continue}
        if(u<=12){out.set(c.name,{type:'category',why:['az sayıda, tekrar eden ve aralıklı numara; kırılım sayıldı, toplanmadı','a few repeating, widely spaced numbers; read as a category, not summed']});continue}
        out.set(c.name,{na:true,unsure:true,why:['tekrar eden ve aralıklı numara; toplanmadı','repeating, widely spaced numbers; not summed']});continue
      }
    }
    /* 3. Yıl: bütün değerler 1900-2100 arasında tam sayı */
    if(ints&&!hint&&mn>=1900&&mx<=2100&&u>=2){out.set(c.name,{type:'category',why:['değerler yıl gibi duruyor; kırılım sayıldı, toplanmadı','values look like years; read as a category, not summed']});continue}
    /* 4. Birikimli: satır = önceki satır + başka bir sütun (banka bakiyesi) */
    let cum=null;
    for(const t of columns){ if(cum||t===c||t.type!=='number') continue;
      let m=0,f=0,b=0,pi=-1;
      for(let i=0;i<N;i++){const x=v[i];if(x===null)continue;
        if(pi>=0){const d=x-v[pi],tol=Math.abs(x)*1e-9+0.011;m++;
          if(t.values[i]!==null&&Math.abs(d-t.values[i])<=tol)f++;
          if(t.values[pi]!==null&&Math.abs(-d-t.values[pi])<=tol)b++}
        pi=i}
      if(m>=8&&Math.max(f,b)/m>=0.85) cum=t;
    }
    if(cum){out.set(c.name,{na:true,cum:true,why:[`her satır bir öncekine ${cum.name} eklenerek oluşuyor; birikimli sayıldı, toplanmadı`,`each row is the previous one plus ${cum.name}; read as a running balance, not summed`]});continue}
    {const r=cumOf();if(r){out.set(c.name,r);continue}}
    if(forced(c)) continue;
    /* 4b. Birikimli: aynı sayaçta ya da hesapta hep artıyor (endeks). Dosya bu sütuna göre sıralıysa sayılmaz. */
    if(u>=n*0.5){
      let gu=0,gm=0,pp=null;for(const x of v){if(x===null)continue;if(pp!==null){gm++;if(x>=pp)gu++}pp=x}
      if(gm&&gu/gm<0.9&&gu/gm>0.1){
        const e=columns.find(d=>(d.type==='category'||d.type==='id')&&d!==c&&d.uniq>=2&&d.uniq<=n/3&&(()=>{
          const last=new Map();let m=0,up=0,st=0;
          for(let i=0;i<N;i++){const x=v[i],k=key(d,i);if(x===null||k===null)continue;const o=last.get(k);if(o!==undefined){m++;if(x>=o)up++;if(x>o)st++}last.set(k,x)}
          return m>=Math.max(8,n*0.5)&&up/m>=0.98&&st/m>=0.8})());
        if(e){out.set(c.name,{na:true,cum:true,why:[`her ${e.name} için hep artıyor; birikimli (endeks) sayıldı, toplanmadı`,`always rising within each ${e.name}; read as a cumulative reading, not summed`]});continue}
      }
    }
    /* 5. Kırılımın özelliği: bir kırılımın her değerinde hep aynı sayı (her sürecin hedef hızı) */
    const d5=cats.find(d=>d.type==='category'&&d.uniq>=2&&d.uniq<=50&&u<=d.uniq&&n>=5*d.uniq&&fd(d,c)>=0.995);
    if(d5){out.set(c.name,{na:true,why:[`her ${d5.name} değerinde hep aynı; o kırılımın özelliği sayıldı, toplanmadı`,`constant within each ${d5.name}; read as an attribute, not summed`]});continue}
    /* 6. Puan ölçeği: 0-10 arası tam sayılar. Adı adet demiyorsa ortalaması alınır; emin değiliz. */
    if(ints&&mn>=0&&mx<=10&&u>=3&&n>=30&&!hasPrefix(tokens(c.name),['adet','aded','miktar','qty','quant','palet','koli','pallet','carton','sayi','count','gun','day','saat','hour'])){
      out.set(c.name,{na:true,unsure:true,why:['0-10 arası puan gibi duruyor; ortalaması alındı','looks like a 0-10 score; averaged']});continue}
  }
  return out;
}
function buildColumn(name,c,rows,fileVote,override){
  const N=rows.length,raw=new Array(N);
  let missing=0;const present=[];
  for(let i=0;i<N;i++){
    const v=rows[i][c];
    if(isMissing(v)){raw[i]=null;missing++}else{raw[i]=v;present.push(v)}
  }
  const col={name,index:c,missing,invalid:0,uniq:0,type:'text',values:raw,unit:'',agg:'sum',ordered:false,merged:[],present:present.length};
  const toks=tokens(name);
  const nP=present.length;
  /* Öğretim yılı, mali yıl: 2012/13, 2012-2013 → başladığı yıl */
  if(nP>=3){const sy=present.map(v=>{const m=typeof v==='string'&&v.trim().match(/^((?:19|20)\d\d)\s?[\/\-–]\s?(\d{4}|\d{2})\d?$/);return m&&(+m[1]+1)%100===(+m[2])%100?+m[1]:null});
    if(sy.every(v=>v!==null)&&new Set(sy).size>2&&sy.some(v=>(v+1)%100>12)){let k=0;for(let i=0;i<N;i++)if(raw[i]!==null)raw[i]=sy[k++]+'-01-01';for(let i=0;i<nP;i++)present[i]=sy[i]+'-01-01'}}
  /* Bitişik yazılmış tarih: 930101 (YYAAGG), 19930101 (YYYYAAGG). Rastgele altı haneli bir numaranın geçerli tarih olma olasılığı %4'tür;
     sütunun tamamı geçerliyse tarihtir (26 Aralık 2026: gerçek banka dökümünde tarih numara sanılmıştı) */
  if(nP>=8&&!override){const cd=v=>{const t=typeof v==='number'?(Number.isInteger(v)?String(v):''):(typeof v==='string'&&/^\d{6}$|^\d{8}$/.test(v.trim())?v.trim():'');
      if(t.length!==6&&t.length!==8) return null;const L=t.length===8?4:2;let y=+t.slice(0,L);if(L===2)y+=y<70?2000:1900;
      const mo=+t.slice(L,L+2),d=+t.slice(L+2);return y>=1900&&y<=2100&&utc(y,mo-1,d)!==null?`${y}-${String(mo).padStart(2,'0')}-${String(d).padStart(2,'0')}`:null};
    const L0=String(typeof present[0]==='number'?present[0]:String(present[0]).trim()).length;
    if((L0===6||L0===8)&&present.every(v=>{const t=typeof v==='number'?String(v):String(v).trim();return t.length===L0&&cd(v)!==null})&&new Set(present.slice(0,5000)).size>=3){
      for(let i=0;i<N;i++)if(raw[i]!==null)raw[i]=cd(raw[i]);for(let i=0;i<nP;i++)present[i]=cd(present[i]);col.compactDate=true}}
  /* tip tespiti */
  const dInfo=dateOrder(present.slice(0,5000));
  if(dInfo.ambiguous) dInfo.order=guessOrder(present.slice(0,5000),fileVote.ord);
  if(override==='date_dmy'||override==='date_mdy'){dInfo.order=override.slice(5);dInfo.ambiguous=false;override='date'}
  let dateHits=0,numHits=0,leadZero=0,allNumType=true,kotu=0,nokta=0,noktaKotu=0,baska=0,duzey=0,tek=0,tekBin=0;const kotuSet=new Set();
  for(const v of present){
    if(typeof v==='number'){numHits++;continue}
    allNumType=false;
    const tarih=parseDateLoose(v,dInfo.order)!==null;if(tarih) dateHits++;
    if(!numShape(v)) continue;
    numHits++;if(/^0\d+$/.test(v.trim())) leadZero++;
    const ok=sepsOk(v);if(!ok) kotu++;
    if(dotted(v)){if(tarih) continue;nokta++;const d=v.split('.').length;duzey=!duzey||duzey===d?d:-1;if(!ok){noktaKotu++;if(kotuSet.size<2) kotuSet.add(v)}}
    else if(ok&&/[^\d.\s]/.test(v)) baska++;
    else if(/^\s*\d+\.\d+\s*$/.test(v)){tek++;if(/^\s*[1-9]\d{0,2}\.\d{3}\s*$/.test(v)) tekBin++}
  }
  let type;
  const idHint=toks.some(t=>ID_TOKENS.has(t)||t==='sira'||t==='rank')||/#/.test(name)||refName(toks);
  const dimHint=toks.some(t=>DIM_TOKENS.has(t));
  const measureHint=hasPrefix(toks,MEASURE_PREFIX);
  /* Adı ölçü diyen sütun (Tutar, Palet) sayı kalır, kod olabileceği söylenir */
  const usVar=numHits/nP>=.85&&expColumn(present),usKod=usVar&&(!measureHint||idHint);
  let dec='.';
  const strPres=present.filter(v=>typeof v==='string');
  if(numHits){
    let vc=0,vd=0,ambC=0,ambD=0;
    for(const v of strPres){ if(!looksNumeric(v)) continue; const d=decimalVote(v); if(d===',')vc++; else if(d==='.')vd++; else if(d==='?,')ambC++; else if(d==='?.')ambD++; }
    if(vc>vd) dec=','; else if(vd>vc) dec='.';
    else if(ambD&&!ambC) dec=fileVote['.']>fileVote[',']?'.':',';
    else if(ambC&&!ambD) dec=fileVote[',']>fileVote['.']?',':'.';
    else dec=fileVote[',']>fileVote['.']?',':'.';
    const sk=sepTally(strPres);let sr=sepRule(sk,dec,fileVote[',']===fileVote['.']);
    if(sr==='cevir'){dec=dec===','?'.':',';sr='binlik'}
    if(sr){const ex=sk[sr==='binlik'?(dec===','?'.':','):dec].ex;
      col.sepNote=sr==='binlik'?tt(`${ex} gibi değerler binlik okundu; ondalık da olabilir. Toplamı raporunla karşılaştır.`,`Values like ${ex} were read with a thousands separator; they may also be decimals. Compare the total with your report.`)
        :tt(`${ex} gibi değerler ondalık okundu; binlik de olabilir. Toplamı raporunla karşılaştır.`,`Values like ${ex} were read as decimals; the separator may also mark thousands. Compare the total with your report.`)}
    if(!sr&&(ambD||ambC)&&!vc&&!vd&&(fileVote[',']===fileVote['.'])){
      col.ambig=`${ambD?'1.234':'1,234'} gibi değerler binlik ayraçlı kabul edildi. Yanlışsa sütun tipini değiştir veya dosyayı kontrol et.`;
    }
  }
  /* Noktalı kod sütunu (Hesap, Material: 150.6.19.177): binlik yazımına uymayan noktalı değer varsa ve sütun noktalı yazılardan oluşuyorsa kod.
     Tutar sütunundaki tek tük bozuk yazım (1.250.00) sütunu kod yapmaz, okunamadı diye satırıyla yazılır (eklentideki eşi: ConvertColumn, kod).
     Başlık kod demiyorsa ve en az 20 noktalı değerin %95'i geçerli binlikse sütun sayıdır: kod sütununda geçersiz yazım çoğunluktadır */
  const kodBaslik=!measureHint&&(idHint||toks.some(t=>CODE_HEAD.has(t)));
  const binlik=noktaKotu>0&&!kodBaslik&&nokta+tek>=20&&(nokta-noktaKotu+tekBin)*100>=(nokta+tek)*95;
  const kod=!binlik&&noktaKotu>0&&nokta>baska&&(nokta*2>=nP||(kotuSet.size>1&&nokta>nP*.05))&&!(measureHint&&noktaKotu<=nP*.15);
  if(!nP) type='text';
  else if(dateHits/nP>=.85) type='date';
  else if(kod&&numHits/nP>=.85) type='id';
  else if(!usKod&&numHits/nP>=.85&&kotu*2<=numHits){
    if(leadZero/nP>.2) type='id';
    else type='number';
  }else{
    /* 10E4 kodu A-1 gibi işlenir: az değerliyse kırılım olur, çok değerliyse kimlik */
    const set=new Set(present.map(v=>fold(v)));
    if(set.size>50&&set.size/nP>.5) type=idHint||usKod?'id':'text';
    else if(set.size===nP&&nP>20) type=idHint||usKod?'id':'text';
    else type='category';
  }
  let auto=type;
  /* sayısal alt kurallar */
  let nums=null;
  if(type==='number'){
    nums=present.map(v=>parseNum(v,dec)).filter(v=>v!==null);
    const ints=nums.every(Number.isInteger);
    const u=new Set(nums).size;
    if(idHint&&ints) auto='id';
    else if(!binlik&&ints&&nums.length>=5&&(()=>{const L=String(Math.abs(nums[0])).length;return L>=8&&nums.every(v=>String(Math.abs(v)).length===L)})()&&!measureHint) auto='id'; /* barkod, sicil gibi hep aynı uzunlukta uzun numara: tekrar etse de kimlik */
    else if(!binlik&&ints&&u===nums.length&&nums.length>20&&!measureHint){
      /* Değerden: sıralı/yoğun numara ya da hep aynı uzunlukta uzun numara ise kimlik */
      let mn=Infinity,mx=-Infinity;for(const v of nums){if(v<mn)mn=v;if(v>mx)mx=v}
      const lens=new Set(nums.map(v=>String(Math.abs(v)).length));
      if(mx-mn+1<=3*u||(lens.size===1&&String(Math.abs(mx)).length>=7)) auto='id';
    }
    else if(ints&&dimHint&&!measureHint&&dimFits(toks,nums,u)) auto='category'; /* başlık dönem diyor ve değerler o döneme uyuyor */
    else if(ints&&u<=6&&nums.length>=u*3&&!measureHint&&!MONTH_LOOKUP.has(fold(name))) auto='category';
    if(auto==='category') col.ordered=true;
  }
  if((STATE.sourceNames||[]).includes(name)){auto='category';col.source=true;col.ordered=false}
  if((STATE.forceNum||[]).includes(name)&&(auto==='category'||auto==='id')) auto='number'; /* satıra çevrilen dönem değerleri az çeşitli olsa da ölçüdür */
  if((STATE.forceId||[]).includes(name)) auto='id';
  /* Hepsi geçerli binlik ama hepsi aynı sayıda noktalı (150.100.200): kod da olabilir; karar tür seçiminin yanında yazar */
  col.dots=type==='id'&&kod||usKod;
  if(!override&&usVar&&!idHint){const ex=present.find(v=>typeof v==='string'&&expCode(v)).trim();
    col.dots=true;col.kodNot=auto==='number'?tt(`${ex} gibi değerler sayı okundu. Kodsa Kimlik seç.`,`Values like ${ex} were read as numbers. If they are codes, choose ID.`):tt(`${ex} gibi değerler kod okundu. Sayıysa Sayı seç.`,`Values like ${ex} were read as codes. If they are numbers, choose Number.`);col.kodSor=auto!=='number'&&!kodBaslik}
  if(!override&&!measureHint&&!idHint&&nP>1&&(auto==='number'||auto==='id'||auto==='category')&&(kod?nokta>2*noktaKotu:nokta>noktaKotu&&nokta===nP&&duzey>2)){
    const ex=present.find(v=>typeof v==='string'&&dotted(v)&&sepsOk(v)).trim();col.dots=true;
    col.kodNot=auto==='number'?tt(`${ex} gibi değerler sayı okundu. Kodsa Kimlik seç.`,`Values like ${ex} were read as numbers. If they are codes, choose ID.`):tt(`${ex} gibi değerler kod okundu. Sayıysa Sayı seç.`,`Values like ${ex} were read as codes. If they are numbers, choose Number.`);
    col.kodSor=auto==='id'&&!kodBaslik}
  if(!col.kodNot&&col.sepNote&&(override||auto)==='number'){col.kodNot=col.sepNote;col.sepSor=true} /* tür seçiminin yanında, notlarda ve ilk ekranda yazar */
  col.autoType=auto;
  col.type=override||auto;
  /* dönüştürme */
  const vals=new Array(N);
  if(col.type==='number'){
    let inv=0;const ex=[],at=[];
    for(let i=0;i<N;i++){
      const v=raw[i];
      if(v===null){vals[i]=null;continue}
      const n=parseNum(v,dec);
      if(n===null){inv++;if(ex.length<3&&!ex.includes(String(v)))ex.push(String(v));if(at.length<5&&rows[i].no!==undefined)at.push(rows[i].no)}
      vals[i]=n;
    }
    col.invalid=inv;col.invalidEx=ex;col.invalidAt=at;
    col.unit=detectUnit(strPres);
    const clean=vals.filter(v=>v!==null);
    const means=hasPrefix(toks,MEAN_PREFIX)||col.unit==='%'||(clean.length>0&&clean.every(v=>v>=0&&v<=1)&&clean.some(v=>v>0&&v<1));
    col.agg=STATE.aggOverride[name]||(means?'mean':'sum');
    const sorted=[...clean].sort((a,b)=>a-b);
    if(sorted.length>=20){
      const q=p=>sorted[Math.floor(p*(sorted.length-1))];
      const iqr=q(.75)-q(.25);
      if(iqr>0){
        const hi=q(.75)+10*iqr,lo=q(.25)-10*iqr;
        const oi=[];for(let i=0;i<N;i++){const v=vals[i];if(v!==null&&(v>hi||v<lo))oi.push(i)}
        const out=oi.map(i=>vals[i]);
        if(out.length&&out.length<clean.length*.01){col.outliers=out.length;col.outlierMax=out.reduce((a,b)=>Math.abs(b)>Math.abs(a)?b:a,out[0]);
          /* Hesaptan çıkarılacak olan yalnız basamak kayması gibi duranlar: geri kalan en büyük değerin en az 10 katı.
             Çarpık dağılımdaki gerçek büyük değer (stokta 2.741 adet, sonraki 1.044) uyarılır ama hesapta kalır. */
          let maxN=-Infinity,minN=Infinity;for(const v of clean){if(v<=hi&&v>maxN)maxN=v;if(v>=lo&&v<minN)minN=v}
          const jump=oi.filter(i=>{const v=vals[i];return (v>hi&&maxN>0&&v>=10*maxN)||(v<lo&&minN<0&&v<=10*minN)});
          if(jump.length) col.outRows=jump}
      }
    }
    col.hasNegative=clean.some(v=>v<0);
    col.uniq=new Set(clean).size;
    col.min=sorted[0];col.max=sorted[sorted.length-1];
  }else if(col.type==='date'){
    let inv=0;const ex=[];let mn=Infinity,mx=-Infinity;
    for(let i=0;i<N;i++){
      const v=raw[i];
      if(v===null){vals[i]=null;continue}
      const t=parseDateLoose(String(v),dInfo.order);
      if(t===null){inv++;if(ex.length<3&&!ex.includes(String(v)))ex.push(String(v))}else{if(t<mn)mn=t;if(t>mx)mx=t}
      vals[i]=t;
    }
    col.invalid=inv;col.invalidEx=ex;col.min=mn;col.max=mx;
    col.uniq=new Set(vals.filter(v=>v!==null)).size;
    if(present.some(s=>typeof s==='string'&&/^\d{1,2}[-/.]\d{1,2}[-/.]\d{2,4}/.test(s.trim()))) col.dateOrd=dInfo.order;
    if(dInfo.ambiguous) col.ambig=dInfo.order==='mdy'?'Gün ve ay ayırt edilemedi. Tarihler ay/gün/yıl sırasıyla okundu; yanlışsa sütun tipinden değiştir.':'Gün ve ay ayırt edilemedi. Tarihler gün.ay.yıl sırasıyla okundu; yanlışsa sütun tipinden değiştir.';
  }else{
    /* Bozuk kodlanmış Türkçe (Ä° → İ): yalnız iki baytlık kalıplar; tek harflik cp1254 kalıpları (ý, þ) başka dillerde gerçek harf olabilir */
    let moj=0;const mojEx=[];
    for(let i=0;i<N;i++){const v=raw[i];if(typeof v!=='string')continue;const f=fixMojibakePairs(v);
      if(f!==v){moj++;if(!mojEx.length)mojEx.push(v,f);if(STATE.opts.fixText!==false)raw[i]=f}}
    col.mojibake=moj;col.mojEx=mojEx;
    if(moj&&STATE.opts.fixText!==false){present.length=0;for(const v of raw)if(v!==null)present.push(v)}
    /* kategori/metin: yazım birleştirme */
    const spell=new Map();
    for(const v of present){
      const s=String(v),k=fold(s).replace(/^[^\p{L}\p{N}]+|[^\p{L}\p{N}]+$/gu,'');
      if(!spell.has(k))spell.set(k,new Map());
      const m=spell.get(k);m.set(s,(m.get(s)||0)+1);
    }
    const canon=new Map();col.apart=[];
    const isMixed=s=>s!==s.toLocaleUpperCase('tr')&&s!==s.toLocaleLowerCase('tr');
    const trLetters=s=>(s.toLocaleLowerCase('tr').match(/[çğıöşü]/g)||[]).length+(/İ/.test(s)&&isMixed(s)?1:0);
    for(const m of spell.values()){
      if(m.size===1){const s=m.keys().next().value;canon.set(s,s);continue}
      /* Önce düzgün büyük/küçük harf, sonra Türkçe karakter, sonra en sık yazım */
      const arr=[...m.entries()].sort((a,b)=>(isMixed(b[0])-isMixed(a[0]))||(trLetters(b[0])-trLetters(a[0]))||(b[1]-a[1]));
      const kume=clusterSpell(arr.map(x=>x[0]));
      for(const k of kume){k.forEach(v=>canon.set(v,k[0]));if(k.length>1) col.merged.push({to:k[0],variants:k.slice(1)})}
      if(kume.length>1) col.apart.push(kume.map(k=>k[0]));
    }
    const merge=STATE.opts.mergeVariants;
    for(let i=0;i<N;i++){const v=raw[i];vals[i]=v===null?null:merge?canon.get(String(v)):String(v)}
    const counts=new Map();
    for(const v of vals){if(v!==null)counts.set(v,(counts.get(v)||0)+1)}
    col.counts=counts;col.uniq=counts.size;
    const keys=[...counts.keys()];
    const allNum=keys.every(k=>/^-?\d+(\.\d+)?$/.test(k));
    const f=keys.map(fold);
    const allIn=list=>f.every(x=>list.includes(x));
    if(allNum){col.ordered=true;col.sortOrder=k=>parseFloat(k)}
    else if(allIn(TR_MONTHS)||allIn(TR_MONTHS.map(m=>m.slice(0,3)))||allIn(EN_MONTHS)||allIn(EN_MONTHS.map(m=>m.slice(0,3)))){col.ordered=true;col.sortOrder=k=>MONTH_LOOKUP.get(fold(k));
      /* Adlarda yıl yok: dosyada aralıktan ocağa geçiliyorsa (kasım, aralık, ocak…) ocaktan aralığa dizmek zaman sırası değildir; söylenir */
      const mo=f.map(x=>MONTH_LOOKUP.get(x)),adim=y=>mo.reduce((t,x,i)=>i?t+((x-mo[i-1])*y+12)%12:t,0),ile=adim(1),geri=adim(-1); /* dosyadaki ilk görünüş sırası bir turda kalıyor mu */
      const yy=(ile<12&&mo[mo.length-1]<mo[0]&&ile<geri)||(mo.length>2&&geri<12&&mo[mo.length-1]>mo[0]&&geri<ile);
      if(yy) col.ayNot=tt(`Ay adlarında yıl yok; aylar ocaktan aralığa dizildi. Dosya ${keys[0]} ile başlayıp yıl değiştiriyor olabilir: o zaman bu zaman sırası değildir. Yıllı bir tarih sütunu ekleyin.`,`The month names carry no year; months are ordered January to December. The file starts with ${keys[0]} and may run into another year, in which case this is not time order. Add a date column with the year.`)}
    else if(allIn(TR_DAYS)){col.ordered=true;col.sortOrder=k=>TR_DAYS.indexOf(fold(k))}
    else if(allIn(EN_DAYS)){col.ordered=true;col.sortOrder=k=>EN_DAYS.indexOf(fold(k))}
  }
  col.values=vals;
  col.dec=dec;
  return col;
}

/* ---------- Biçimleme ---------- */
let nfInt,nf2,nfC,nfC2;
const fmtInt=n=>nfInt.format(n);
const fmtNum=n=>n===null||n===undefined||Number.isNaN(n)?'—':(Math.abs(n)>=100?nfInt:nf2).format(n);
function withUnit(s,col){
  if(!col||!col.unit) return s;
  return col.unit==='%'?'%'+s:(col.unit==='₺'||col.unit==='$'||col.unit==='€'||col.unit==='£')?col.unit+s:s;
}
const fmtVal=(n,col)=>n===null||n===undefined||Number.isNaN(n)?'—':withUnit(fmtNum(n),col);
const fmtCompact=(n,col,hane)=>{
  if(n===null||n===undefined||Number.isNaN(n)) return '—';
  /* Türkçe kısaltmada B (bin) İngilizce okuyana milyar gibi gelir: bin ve milyar açık yazılır */
  return withUnit(Math.abs(n)>=10000?(hane===2&&Math.abs(n)>=1e6?nfC2:nfC).format(n).replace(/\s?B$/,' bin').replace(/\s?Mr$/,' milyar'):fmtNum(n),col);
};
const MONTH_SHORT=['Oca','Şub','Mar','Nis','May','Haz','Tem','Ağu','Eyl','Eki','Kas','Ara'];
const MONTH_SHORT_TR=MONTH_SHORT.slice(),MONTH_SHORT_EN=['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'];
const pad2=n=>String(n).padStart(2,'0');
const fmtDate=t=>{const d=new Date(t);return LANG==='en'?`${d.getUTCDate()} ${MONTH_SHORT_EN[d.getUTCMonth()]} ${d.getUTCFullYear()}`:`${pad2(d.getUTCDate())}.${pad2(d.getUTCMonth()+1)}.${d.getUTCFullYear()}`};
/* Excel'e yazılan tarih biçimi. İngilizcede ay adla yazılır: 03/05/2001 ABD'de 5 Mart, İngiltere'de 3 Mayıs okunur */
const xlDate=()=>LANG==='en'?'[$-409]d mmm yyyy':'dd.mm.yyyy';
const isoDate=t=>new Date(t).toISOString().slice(0,10);

/* ---------- Toplama ---------- */
const AGG_LABEL={sum:'Toplam',mean:'Ortalama',median:'Medyan',max:'En yüksek',min:'En düşük',count:'Kayıt sayısı'};
const newAcc=()=>({n:0,rows:0,sum:0,min:Infinity,max:-Infinity,list:null});
function addAcc(a,v,agg){
  a.rows++;
  if(v===null||v===undefined) return;
  a.n++;a.sum+=v;if(v<a.min)a.min=v;if(v>a.max)a.max=v;
  if(agg==='median')(a.list||(a.list=[])).push(v);
}
function finish(a,agg){
  if(agg==='count') return a.rows;
  if(!a.n) return null;
  if(agg==='sum') return a.sum;
  if(agg==='mean') return a.sum/a.n;
  if(agg==='min') return a.min;
  if(agg==='max') return a.max;
  if(agg==='median'){const l=a.list.sort((x,y)=>x-y),m=l.length>>1;return l.length%2?l[m]:(l[m-1]+l[m])/2}
  return a.sum;
}
function computeMask(excludeCol){
  const {N,filters,columns}=STATE;
  const mask=new Uint8Array(N).fill(1);
  for(const [name,set] of Object.entries(filters)){
    if(name===excludeCol||!set||!set.size) continue;
    const col=STATE.byName.get(name);if(!col) continue;
    const v=col.values;
    for(let i=0;i<N;i++) if(mask[i]&&!set.has(v[i])) mask[i]=0;
  }
  const dc=dateColumn();
  if(dc&&(STATE.dateFrom!==null||STATE.dateTo!==null)){
    const v=dc.values,f=STATE.dateFrom,t=STATE.dateTo;
    for(let i=0;i<N;i++){
      if(!mask[i]) continue;
      const x=v[i];
      if(x===null||(f!==null&&x<f)||(t!==null&&x>t)) mask[i]=0;
    }
  }
  return mask;
}
const dateColumn=()=>STATE.columns.find(c=>c.type==='date'&&c.uniq>1)||STATE.columns.find(c=>c.type==='date');
function groupBy(mask,keyVals,measure,agg){
  const out=new Map(),v=measure?measure.values:null,N=STATE.N;
  for(let i=0;i<N;i++){
    if(!mask[i]) continue;
    const k=keyVals[i];
    if(k===null||k===undefined) continue;
    let a=out.get(k);
    if(!a){a=newAcc();out.set(k,a)}
    addAcc(a,v?v[i]:null,agg);
  }
  return out;
}
function overall(mask,measure,agg){
  const a=newAcc(),v=measure?measure.values:null;
  for(let i=0;i<STATE.N;i++) if(mask[i]) addAcc(a,v?v[i]:null,agg);
  return finish(a,agg);
}

/* ---------- Zaman ---------- */
const DAY=864e5;
function periodStart(t,g){
  const d=new Date(t),y=d.getUTCFullYear(),m=d.getUTCMonth();
  if(g==='day') return t;
  if(g==='week'){const w=(d.getUTCDay()+6)%7;return t-w*DAY}
  if(g==='month') return Date.UTC(y,m,1);
  if(g==='quarter') return Date.UTC(y,m-m%3,1);
  return Date.UTC(y,0,1);
}
function periodNext(t,g){
  const d=new Date(t),y=d.getUTCFullYear(),m=d.getUTCMonth();
  if(g==='day') return t+DAY;
  if(g==='week') return t+7*DAY;
  if(g==='month') return Date.UTC(y,m+1,1);
  if(g==='quarter') return Date.UTC(y,m+3,1);
  return Date.UTC(y+1,0,1);
}
function periodLabel(t,g){
  const d=new Date(t),y=d.getUTCFullYear(),m=d.getUTCMonth();
  if(g==='day') return fmtDate(t);
  if(g==='week') return `${pad2(d.getUTCDate())} ${MONTH_SHORT[m]} ${y}`;
  if(g==='month') return `${MONTH_SHORT[m]} ${y}`;
  if(g==='quarter') return `${y} ${LANG==='en'?'Q':'Ç'}${Math.floor(m/3)+1}`;
  return String(y);
}
const GRAIN_LABEL={day:'Günlük',week:'Haftalık',month:'Aylık',quarter:'Çeyreklik',year:'Yıllık'};
const GRAIN_PREV={day:'önceki güne',week:'önceki haftaya',month:'önceki aya',quarter:'önceki çeyreğe',year:'önceki yıla'};
/* Tarihler hep dönem başıysa veri zaten o tanede toplanmıştır: aylık tablo haftaya bölünüp araya sıfır girmesin */
function grainFloor(col){
  if(!col||col.type!=='date') return null;
  if(col._gf!==undefined) return col._gf;
  const ms=new Set(),all=new Set();
  if(STATE.tidyKind==='week'&&STATE.tidy) return col._gf='week';
  for(const v of col.values){if(v===null)continue;const d=new Date(v);if(d.getUTCDate()!==1)return col._gf=null;ms.add(d.getUTCMonth());all.add(v)}
  if(all.size<2) return col._gf=null;
  const m=[...ms];
  return col._gf=m.every(x=>x===0)?'year':all.size>=3&&m.every(x=>x%3===0)&&(STATE.tidy||m.length>2)?'quarter':'month';
}
function autoGrain(min,max,col){
  const gf=grainFloor(col);if(gf) return gf==='month'&&(max-min)/DAY>3000?'quarter':gf;
  const span=(max-min)/DAY;
  if(span<=62) return 'day';
  if(span<=200) return 'week';
  if(span<=1200) return 'month';
  if(span<=3000) return 'quarter';
  return 'year';
}
/* Uzakta kalan tek tük tarih (yazım hatası 2062, sistemde unutulmuş 2020 kaydı): birkaç satır, geri kalan bütün tarihlerden uzun bir
   boşlukla ayrılıyorsa dönem hesabına girmez. Yoksa son dönem o birkaç satır olur ve manşet "kayıt sayısı 0" ya da "%99 düşük" yazar
   (25-26 Aralık 2026: dört ileri tarih pano kartlarını boşaltmış, gerçek sipariş verisinde 2020'ye düşen birkaç satır özeti bozmuştu). */
function dateCore(dc){
  if(dc._core!==undefined) return dc._core;
  const days=new Map();let n=0;for(const x of dc.values){if(x===null)continue;n++;const d=Math.floor(x/DAY);days.set(d,(days.get(d)||0)+1)}
  const ks=[...days.keys()].sort((a,b)=>a-b);let lo=0,hi=ks.length-1,cut=0;
  if(ks.length>=10){const lim=Math.max(5,Math.floor(n*0.001));
    /* Düzenli aralıklı tarihlerde (yılda bir, ayda bir) her boşluk uzundur; uzak sayılmak için olağan boşluğun en az beş katı olmalı */
    const gs=[];for(let k=1;k<ks.length;k++)gs.push(ks[k]-ks[k-1]);gs.sort((a,b)=>a-b);const typ=gs[Math.floor(gs.length/2)]||1;
    for(let k=hi,acc=0;k>ks.length/2;k--){acc+=days.get(ks[k]);if(acc>lim)break;const gap=ks[k]-ks[k-1],span=ks[k-1]-ks[0];if(gap>Math.max(60,span*0.1,typ*5)){hi=k-1;cut=acc}}
    for(let k=lo,acc=0;k<ks.length/2;k++){acc+=days.get(ks[k]);if(acc>lim)break;const gap=ks[k+1]-ks[k],span=ks[hi]-ks[k+1];if(gap>Math.max(60,span*0.1,typ*5)){lo=k+1;cut+=acc}}}
  return dc._core=ks.length?{min:ks[lo]*DAY,max:(ks[hi]+1)*DAY-1,cut,lo:ks[0]*DAY,hi:ks[ks.length-1]*DAY}:null;
}
function maskedRange(mask,dc){
  let mn=Infinity,mx=-Infinity;const v=dc.values,core=dateCore(dc);
  for(let i=0;i<STATE.N;i++){ if(!mask[i])continue; const x=v[i]; if(x===null)continue; if(core&&(x<core.min||x>core.max))continue; if(x<mn)mn=x; if(x>mx)mx=x; }
  return mn===Infinity?null:{min:mn,max:mx};
}
function timeSeries(mask,dc,measure,agg,grain){
  const r=maskedRange(mask,dc);
  if(!r) return null;
  let g=grain&&grain!=='auto'?grain:autoGrain(r.min,r.max,dc);
  /* çok fazla nokta olursa kaba taneye geç */
  const order=['day','week','month','quarter','year'];
  const estimate={day:1,week:7,month:30,quarter:91,year:365};
  while((r.max-r.min)/DAY/estimate[g]>1500&&g!=='year') g=order[order.indexOf(g)+1];
  const core=dateCore(dc),keys=dc.values.map(v=>v===null||(core&&(v<core.min||v>core.max))?null:periodStart(v,g));
  /* Tarihler hep ayın 1'iyse veri aylık toplanmıştır: son ay tam sayılır (01.10 = Ekim'in tamamı) */
  r.effMax=r.max;
  {let all1=true;for(let i=0;i<STATE.N;i++){if(!mask[i])continue;const v=dc.values[i];if(v===null)continue;if(new Date(v).getUTCDate()!==1){all1=false;break}}
   if(all1&&g!=='day'){const d=new Date(r.max);r.effMax=Date.UTC(d.getUTCFullYear(),d.getUTCMonth()+1,1)-DAY}}
  const groups=groupBy(mask,keys,measure,agg);
  const periods=[];
  for(let t=periodStart(r.min,g);t<=r.max;t=periodNext(t,g)) periods.push(t);
  /* Rapordan çevrilen tabloda hiç yazmayan dönem sıfır değil, yoktur */
  if(STATE.tidy){const has=new Set(keys);periods.splice(0,periods.length,...periods.filter(p=>has.has(p)))}
  return {grain:g,periods,keys,groups,range:r};
}
function seriesValues(ts,groups,agg){
  return ts.periods.map(p=>{
    const a=groups.get(p);
    if(!a) return (agg==='sum'||agg==='count')?0:null;
    return finish(a,agg);
  });
}
function isPartial(ts){
  if(ts.grain==='day'||ts.periods.length<2) return false;
  const tol={week:1,month:3,quarter:7,year:14}[ts.grain];
  const pe=periodNext(ts.periods[ts.periods.length-1],ts.grain)-DAY;
  return (pe-(ts.range.effMax||ts.range.max))/DAY>tol;
}
function lastComparison(ts,values){
  /* Son dönem eksikse kıyaslamaya katma */
  let end=ts.periods.length-1,partial=false;
  const tol={day:0,week:1,month:3,quarter:7,year:14}[ts.grain];
  if(ts.grain!=='day'&&end>=0){
    const pe=periodNext(ts.periods[end],ts.grain)-DAY;
    if((pe-(ts.range.effMax||ts.range.max))/DAY>tol){end--;partial=true}
  }
  if(end<1) return null;
  const cur=values[end],prev=values[end-1];
  if(cur===null||prev===null) return null;
  return {cur,prev,label:periodLabel(ts.periods[end],ts.grain),pct:prev===0?null:(cur-prev)/Math.abs(prev)*100,partial,grain:ts.grain,partialLabel:partial?periodLabel(ts.periods[ts.periods.length-1],ts.grain):null};
}
function pearson(a,b,mask){
  let n=0,sa=0,sb=0,saa=0,sbb=0,sab=0;
  for(let i=0;i<STATE.N;i++){
    if(mask&&!mask[i]) continue;
    const x=a[i],y=b[i];
    if(x===null||y===null) continue;
    n++;sa+=x;sb+=y;saa+=x*x;sbb+=y*y;sab+=x*y;
  }
  if(n<3) return {r:null,n};
  const d=Math.sqrt((n*saa-sa*sa)*(n*sbb-sb*sb));
  return {r:d?(n*sab-sa*sb)/d:null,n};
}

/* ---------- Otomatik pano kuralları ---------- */
function rankColumns(){
  const N=STATE.N,cols=STATE.columns;
  /* Önce değer (ana ölçü, stok değeri, miktar; plan ve eşik geri), sonra büyüklük; başlık yalnız +3 ipucu */
  const R=typeof rpRoles==='function'?rpRoles():null;
  const nums=cols.filter(c=>c.type==='number'&&c.uniq>1);
  const absSum=c=>{let t=0;for(const v of c.values)if(v!==null)t+=Math.abs(v);return t};
  const bySize=nums.slice().sort((a,b)=>absSum(b)-absSum(a)),sizeRank=new Map(bySize.map((c,i)=>[c,Math.max(0,8-i*2)]));
  const measures=nums.map(c=>{
    const t=tokens(c.name);
    let s=R?rpMeasureScore(c)+sizeRank.get(c):0;
    const i=SUM_RANK.findIndex(p=>t.some(x=>p==='kar'?x==='kar':x.startsWith(p)));
    if(i>=0) s+=R?3:30-i;
    if(c.agg==='sum') s+=R?2:5;
    s-=(c.missing/Math.max(N,1))*20;
    return {c,s};
  }).sort((a,b)=>b.s-a.s).map(x=>x.c);
  const dimBonus=new Map(R&&R.dims?R.dims.map((d,i)=>[d,8-i*2]):[]);
  const dims=cols.filter(c=>c.type==='category'&&c.uniq>=2&&!c.source).map(c=>{
    let s=dimBonus.get(c)||0;
    if(c.uniq<=8)s+=10;else if(c.uniq<=20)s+=6;else if(c.uniq<=50)s+=2;else s-=10;
    s-=(c.missing/Math.max(N,1))*10;
    return {c,s};
  }).sort((a,b)=>b.s-a.s).map(x=>x.c);
  return {measures,dims,date:dateColumn()};
}
let specSeq=0;
const mkSpec=o=>({id:++specSeq,...o});
function autoSpecs(){
  const {measures:M,dims:D,date:T}=rankColumns();
  const specs=[];
  const m0=M[0],agg0=m0?m0.agg:'count',y0=m0?m0.name:null;
  const hasT=T&&T.uniq>1;
  if(hasT) specs.push(mkSpec({type:'line',x:T.name,y:y0,agg:agg0,grain:'auto',wide:true}));
  const lowD=D.filter(d=>d.uniq>=2&&d.uniq<=8);
  if(hasT&&lowD.length) specs.push(mkSpec({type:'line',x:T.name,y:y0,agg:agg0,split:lowD[0].name,grain:'auto',wide:true}));
  D.slice(0,3).forEach(d=>{ if(d.uniq<=200) specs.push(mkSpec({type:'bar',x:d.name,y:y0,agg:agg0})) });
  const sharable=(!m0||(agg0==='sum'&&!m0.hasNegative));
  const shareDim=[...lowD].filter(d=>!d.ordered).sort((a,b)=>a.uniq-b.uniq)[0];
  if(sharable&&shareDim) specs.push(mkSpec({type:'share',x:shareDim.name,y:y0,agg:m0?'sum':'count'}));
  const heatD=D.filter(d=>d.uniq>=2&&d.uniq<=12);
  if(heatD.length>=2) specs.push(mkSpec({type:'heat',x:heatD[0].name,x2:heatD[1].name,y:y0,agg:agg0,wide:true}));
  if(hasT&&M[1]) specs.push(mkSpec({type:'line',x:T.name,y:M[1].name,agg:M[1].agg,grain:'auto'}));
  /* En güçlü ilişki */
  let best=null;
  for(let i=0;i<Math.min(M.length,6);i++) for(let j=i+1;j<Math.min(M.length,6);j++){
    const {r,n}=pearson(M[i].values,M[j].values);
    if(r!==null&&n>=10&&Math.abs(r)>=.3&&(!best||Math.abs(r)>Math.abs(best.r))) best={r,a:M[i],b:M[j]};
  }
  if(best) specs.push(mkSpec({type:'scatter',x:best.a.name,y:best.b.name}));
  const histM=M.find(c=>c.agg==='mean')||(M.length&&!hasT&&!D.length?M[0]:null)||M[1]||null;
  if(histM) specs.push(mkSpec({type:'hist',x:histM.name}));
  if(!specs.length&&M.length) M.slice(0,4).forEach(c=>specs.push(mkSpec({type:'hist',x:c.name})));
  return specs.slice(0,9);
}
function specValid(s){
  if(s.type==='k2') return k2Valid(s);
  const c=n=>n?STATE.byName.get(n):null;
  if(s.where&&s.where.cols&&Object.keys(s.where.cols).some(n=>!STATE.byName.get(n))) delete s.where;
  const x=c(s.x);if(!x) return false;
  const y=s.y?c(s.y):null;
  if(s.y&&!y) return false;
  const yNum=!y||y.type==='number';
  if(s.type==='line') return x.type==='date'&&yNum&&(!s.split||(c(s.split)&&isDim(c(s.split))));
  if(s.type==='bar'||s.type==='share') return isDim(x)&&yNum;
  if(s.type==='heat') return isDim(x)&&c(s.x2)&&isDim(c(s.x2))&&yNum;
  if(s.type==='scatter') return x.type==='number'&&y&&y.type==='number';
  if(s.type==='hist') return x.type==='number';
  if(s.type==='map') return isDim(x)&&yNum;
  return false;
}
const isDim=c=>c&&(c.type==='category'||c.type==='text');

/* Dil değişince biçimler ve sabit etiketler */
const AGG_LABEL_TR={...AGG_LABEL},GRAIN_LABEL_TR={...GRAIN_LABEL},GRAIN_PREV_TR={...GRAIN_PREV};
function i18nFormats(){
  const loc=LANG==='en'?'en-GB':'tr-TR';
  nfInt=new Intl.NumberFormat(loc,{maximumFractionDigits:0});
  nf2=new Intl.NumberFormat(loc,{maximumFractionDigits:2});
  nfC=new Intl.NumberFormat(loc,{notation:'compact',maximumFractionDigits:1});
  nfC2=new Intl.NumberFormat(loc,{notation:'compact',maximumFractionDigits:2});
  MONTH_SHORT.splice(0,12,...(LANG==='en'?MONTH_SHORT_EN:MONTH_SHORT_TR));
  Object.assign(AGG_LABEL,LANG==='en'?{sum:'Total',mean:'Average',median:'Median',max:'Highest',min:'Lowest',count:'Record count'}:AGG_LABEL_TR);
  Object.assign(GRAIN_LABEL,LANG==='en'?{day:'Daily',week:'Weekly',month:'Monthly',quarter:'Quarterly',year:'Yearly'}:GRAIN_LABEL_TR);
  Object.assign(GRAIN_PREV,LANG==='en'?{day:'the previous day',week:'the previous week',month:'the previous month',quarter:'the previous quarter',year:'the previous year'}:GRAIN_PREV_TR);
}
i18nFormats();
