/* Küp arşivi motoru: demo senaryosunu baştan sona çalıştırır, beklenen sayıları denetler, adım özetini yazar (eşitlik testi bunu kullanır) */
const path=require('path');const init=require(path.join(__dirname,'..','..','node_modules','sql.js'));
const A=require(path.join(__dirname,'..','..','src','arsiv_core.js'));
(async()=>{const SQL=await init();const st=new A.ArsStore(new SQL.Database());const c=new A.ArsDemoCube();let bad=0;const out=[];
const ok=(c,m)=>{if(!c){bad++;console.log('SORUN',m)}};
for(const s of A.ARS_DEMO_STEPS){const r=s.run(st,c);
  if(r.res){const x=r.res;out.push(`ADIM|${s.id}|${x.run_id}|${x.satir}|${x.yeni}|${x.degisen}|${x.kalkan}|${x.geri}|${x.filtreler}`);console.log('adım',s.id,JSON.stringify(x).slice(0,200))}
  if(r.year){const y=r.year;out.push(`YIL|${y.year}|${y.months.length}|${y.ok}|`+y.cmp.map(c=>`${c.olcu}=${c.aylar}/${c.yil}`).join(';'));for(const m of y.months)out.push(`AY|${m.uye}|${m.res.run_id}|${m.res.satir}|${m.res.yeni}|${m.res.degisen}|${m.res.kalkan}`);console.log('yıl',y.year,y.ok,JSON.stringify(y.cmp))}
  if(r.rep){const p=r.rep;out.push(`RAPOR|${p.rows.length}|${p.liveYears.join(',')}|${p.arcYears.join(',')}`);for(const y of p.years)out.push(`RYIL|${y.yil}|${y.kaynak}|${y.satir}|`+p.meas.map(m=>Math.round(y.top[m])).join(';'));console.log('rapor',p.rows.length,p.liveYears,p.arcYears)}
}
const g=st.q("SELECT g.run_id,a.rkey,g.olcu,g.eski,g.yeni,g.tur FROM arsiv_gunluk g JOIN arsiv_anahtar a ON a.sid=g.sid ORDER BY g.run_id,a.rkey,g.olcu,g.tur");
for(const x of g)out.push(`GUNLUK|${x.run_id}|${x.rkey.replace(/\u001e/g,' | ').replace(/\u001f/g,'=')}|${x.olcu}|${x.eski}|${x.yeni}|${x.tur}`);
const S=st.stats();out.push(`OZET|${S.calisma}|${S.deger}|${S.aktif}|${S.kaynakta_yok}|${S.gunluk}`);
/* Beklenenler */
const rs=out.filter(l=>l.startsWith('ADIM|')).map(l=>l.split('|'));
ok(rs[0][4]==='288'&&rs[0][5]==='0','adım1 288 yeni');
ok(rs[1][5]==='4'&&rs[1][4]==='0'&&rs[1][6]==='0','adım2 4 değişen');
ok(rs[2][4]==='8'&&rs[2][6]==='96','adım4 8 yeni 96 kalkan');
ok(out.some(l=>l.startsWith('YIL|2024|12|true')),'yıl arşivi tutuyor');
ok(out.some(l=>l.startsWith('RAPOR|')&&l.split('|')[3]==='2024'),'raporda 2024 arşivden');
for(const q of A.ARS_QUERIES){const r=A.arsRunQuery(st,q,'Satış küpü (demo)',st.mainLayout('Satış küpü (demo)'));console.log('sorgu',q.id,r.rows.length,'satır',JSON.stringify(r.rows[1]||r.rows[0]));if(!r.rows.length){bad++;console.log('SORUN boş sorgu',q.id)}}
if(process.argv[2])require('fs').writeFileSync(process.argv[2],out.join('\n')+'\n');
console.log(bad?'SORUN '+bad:'TAMAM');process.exit(bad?1:0)})();
