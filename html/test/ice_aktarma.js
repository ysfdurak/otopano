/* Ortak içe aktarma paketi (src/ice-aktarma.js, kaynağı ysfdurak.com/sablonlar/ice-aktarma): eski okuyucunun yanlış okuduğu dosyalar */
const {chromium}=require('playwright');const path=require('path');
const ok=(c,m)=>{if(!c){console.error('HATA:',m);process.exitCode=1}else console.log('ok',m)};
(async()=>{const b=await chromium.launch();const p=await (await b.newContext({locale:'tr-TR'})).newPage();
const e=[];p.on('pageerror',x=>e.push(x.message));
await p.goto('file://'+path.join(__dirname,'..','dist','Otopano.html'));
const oku=(ad,buffer)=>p.evaluate(async([ad,b])=>{const f=new File([Uint8Array.from(b)],ad);try{return (await readTables(f)).map(t=>({kolon:t.names,satir:t.data.length}))}catch(x){return {hata:x.message}}},[ad,[...buffer]]);
const u=s=>Buffer.from(s,'utf8');
let r=await oku('boru.csv',u('ürün;adet\n12" boru;5\n3" vana;6\n1" dirsek;7\n'));ok(r[0]&&r[0].kolon.join('|')==='ürün|adet','inç işaretli dosya iki sütun: '+JSON.stringify(r));
r=await oku('satirlar.csv',u('kod;not\nA;"iki\nsatır"\nB;"üç\nsatır"\nC;"bir\ndaha"\n'));ok(r[0]&&r[0].kolon.join('|')==='kod|not'&&r[0].satir===3,'hücre içinde satır sonu: '+JSON.stringify(r));
r=await oku('sep.csv',u('sep=,\nkod,ad\nA,1\nB,2\n'));ok(r[0]&&r[0].kolon.join('|')==='kod|ad'&&r[0].satir===2,'sep= bildirimi: '+JSON.stringify(r));
r=await oku('resim.csv',Buffer.from([137,80,78,71,0,0,0,1,0,2]));ok(r.hata&&/metin dosyası değil/.test(r.hata),'metin olmayan dosya söylenir: '+JSON.stringify(r));
await p.evaluate(()=>pasteText('kod\tadres\nA\tx, y, z\nB\tq, w, e',false));ok(await p.evaluate(()=>MODEL.tables.length===1&&MODEL.tables[0].names.length===2),'sekmeyle yapıştırma');
ok(e.length===0,'sayfa hatası yok '+e.slice(0,2));
await b.close()})().catch(x=>{console.error(x);process.exit(1)});
