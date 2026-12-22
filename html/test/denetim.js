/* Denetimin güvenilirliği: 600 rastgele doğru raporda yanlış alarm sıfır; tek hata eklenen raporda hata doğru satır ve sütunda bulunur.
   Tek tablolu sayfalar (araya boş satır, boş sütun, ayraç satırı girse de) bölünmez. */
const {chromium}=require('playwright');const path=require('path');
(async()=>{const b=await chromium.launch(),p=await b.newPage();await p.goto('file://'+path.join(__dirname,'..','dist','Otopano.html'));
const r=await p.evaluate(()=>{let s=20261222;const rnd=()=>{s=(s*1664525+1013904223)>>>0;return s/4294967296},ri=(a,b)=>a+Math.floor(rnd()*(b-a+1)),pick=a=>a[ri(0,a.length-1)];
 const out={yanlisAlarm:[],kacan:[],yer:[],bolunen:[],dogrulanan:0};
 const mk=()=>{const nc=ri(1,4),cols=['Satış','İade','Adet','Koli'].slice(0,nc),dec=rnd()<.4,neg=rnd()<.2,rows=[['Bölge','Ürün',...cols]],G=ri(2,5),all=[],tot=[];
  const val=()=>{let v=dec?Math.round(rnd()*1e6)/100:ri(0,9000);return neg&&rnd()<.3?-v:v},sum=(R,c)=>{const x=R.reduce((a,r)=>a+r[c],0);return dec?Math.round(x*100)/100:x};
  const subs=rnd()<.6,plain=rnd()<.3;
  for(let g=0;g<G;g++){const nm='Bölge '+String.fromCharCode(65+g),k=ri(1,6),part=[];for(let i=0;i<k;i++){const r=[nm,'Ü'+ri(1,40),...cols.map(val)];rows.push(r);part.push(r);all.push(r)}
   if(subs){tot.push(rows.length);rows.push([plain?'Toplam':nm+' Toplamı',null,...cols.map((_,c)=>sum(part,c+2))])}}
  const kind=rnd();if(kind<.7){tot.push(rows.length);rows.push(['Genel Toplam',null,...cols.map((_,c)=>sum(all,c+2))])}
  else if(kind<.85) rows.push(['Toplam',null,...cols.map((_,c)=>Math.round(sum(all,c+2)/all.length*100)/100)]);   /* aslında ortalama yazılmış */
  return {rows,tot,nc,all}};
 const run=rows=>{const c=rows.map(r=>r.slice());c.forEach((r,i)=>r.no=i+1);const t=shapeTable(c,{});return t.audit||{ok:0,bad:[]}};
 for(let i=0;i<600;i++){const m=mk(),a=run(m.rows);out.dogrulanan+=a.ok;if(a.bad.length)out.yanlisAlarm.push([i,a.bad[0],m.rows.slice(0,8)]);
  if(m.tot.length&&m.all.length>=4){const ti=pick(m.tot),c=2+ri(0,m.nc-1),rows=m.rows.map(r=>r.slice()),old=rows[ti][c];if(Math.abs(old)<200) continue;rows[ti][c]=Math.round((old*1.07+13)*100)/100;const e=run(rows);
   const hit=e.bad.find(x=>x.no===ti+1&&x.c===rows[0][c]);if(!hit)out.kacan.push([i,ti+1,rows[0][c],rows[ti]]);if(e.bad.some(x=>x.no!==ti+1))out.yer.push(i)}}
 for(let i=0;i<400;i++){const m=mk();let rows=m.rows.map(r=>r.slice());
  for(let k=ri(0,4);k>0;k--) rows.splice(ri(1,rows.length),0,[]);if(rnd()<.3) rows=rows.map(r=>[...r.slice(0,2),null,...r.slice(2)]);if(rnd()<.3) rows.push([],['Not: rakamlar ön veridir']);if(rnd()<.3) rows.unshift(['Kasım raporu'],[]);
  if(splitTables(rows).length>1) out.bolunen.push(rows.slice(0,8))}
 return out});
let bad=0;const ok=(c,t,x)=>{if(!c)bad++;console.log((c?'ok   ':'HATA ')+t+(c?'':' → '+JSON.stringify(x).slice(0,900)))};
ok(!r.yanlisAlarm.length,'600 doğru raporda yanlış alarm yok ('+r.dogrulanan+' toplam doğrulandı)',[r.yanlisAlarm.length,r.yanlisAlarm[0]]);
ok(!r.kacan.length,'eklenen hata kaçmıyor',[r.kacan.length,r.kacan.slice(0,3)]);ok(!r.yer.length,'başka satır suçlanmıyor',r.yer.length);ok(!r.bolunen.length,'tek tablo bölünmüyor',[r.bolunen.length,r.bolunen[0]]);
await b.close();console.log(bad?bad+' HATA':'TAMAM');process.exit(bad?1:0)})();
