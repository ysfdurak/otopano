'use strict';
/* Yazıdan grafik: yapay zekâ kullanmaz, bilgisayarda çalışan kurallarla cümleyi çözer. */
const STOP=new Set('a an and the by per of for in on to with ve veya ile icin gore bazinda bazli bazi bir her olarak gibi olan olsun yap yapin ciz goster gosterin getir getirin istiyorum lutfen bana grafik grafigi grafigini tablo tablosu rapor raporu nasil ne kadar hangi degeri deger var mi mu acaba biraz sadece tum butun da de ta te show me give chart graph plot draw please what is are how much which each all value values from'.split(' '));
const SUFFIX=/^(lar|ler)?(n)?(i|u|a|e|ya|ye|yi|yu|in|un|nin|nun|da|de|ta|te|nda|nde|dan|den|tan|ten|ndan|nden|na|ne|si|su|sini|sunu|sina|sine|suna|sinda|sinde|sunda|ki|li|lu|lik|luk|lari|leri|larin|lerin|lara|lere|larda|lerde|lardan|lerden)?$/;
const CONCEPTS=[
  ['ciro','satis','satislar','gelir','hasilat','tutar','revenue','sales','amount','turnover'],
  ['kar','kazanc','profit','karlilik'],
  ['maliyet','gider','harcama','masraf','cost','expense'],
  ['adet','miktar','quantity','qty','sayi','unit'],
  ['fiyat','price','birim'],
  ['maas','ucret','salary'],
  ['yas','age'],
  ['puan','skor','score','not']
];
const DIM_CONCEPTS=[
  ['sehir','il','city','lokasyon','konum'],['bolge','region','alan'],['urun','product','mal'],['kategori','category','grup','tur','tip'],
  ['musteri','customer','cari'],['kanal','channel'],['magaza','sube','store','branch'],['personel','calisan','departman','birim','temsilci']
];
const TIME_WORDS={day:['gun','gunluk','day','daily','days'],week:['hafta','haftalik','week','weekly','weeks'],month:['ay','aylik','month','monthly','months'],quarter:['ceyrek','ceyreklik','quarter','quarterly','quarters'],year:['yil','yillik','sene','senelik','year','yearly','annual','years']};
const TREND_WORDS=['trend','zaman','gelisim','tarih','donem','seyir','time','over','period'];
const askFold=s=>fold(String(s)).replace(/['’]/g,' ');
const askTokens=s=>askFold(s).split(/[^a-z0-9%]+/).filter(Boolean);
function tokenHits(tok,target){
  if(!tok||!target) return 0;
  if(tok===target) return 3;
  if(tok.startsWith(target)&&target.length>=2&&SUFFIX.test(tok.slice(target.length))) return 2;
  if(target.startsWith(tok)&&tok.length>=4&&tok.length>=target.length-3) return 1;
  if(Math.min(tok.length,target.length)>=5&&editDistance(tok,target,1)<=1) return 1;
  return 0;
}
/* Sütun adı için puan: adın kelimeleri cümlede geçiyor mu */
function scoreColumn(col,tokens,concepts){
  const names=askTokens(col.name).filter(t=>t.length>1&&!['tl','try','usd','eur'].includes(t));
  let best=0;const used=new Set();
  names.forEach(n=>tokens.forEach((t,i)=>{
    const h=tokenHits(t,n);
    if(h){used.add(i);if(h*2>best)best=h*2}
  }));
  (concepts||[]).forEach(group=>{
    if(!names.some(n=>group.some(g=>tokenHits(n,g)>=2||n===g))) return;
    tokens.forEach((t,i)=>{
      if(group.some(g=>tokenHits(t,g)>=2)){used.add(i);if(best<3)best=3}
    });
  });
  return {score:best,used};
}
const timeOf=t=>{
  for(const [g,list] of Object.entries(TIME_WORDS)) if(list.some(w=>t===w||(t.startsWith(w)&&SUFFIX.test(t.slice(w.length))))) return g;
  return null;
};
function parseRequest(text){
  const notes=[],consumed=new Set();
  const tokens=askTokens(text);
  const raw=tokens.slice();
  const take=i=>consumed.add(i);
  const {measures:M,dims:D,date:T}=rankColumns();
  const hasDate=T&&T.uniq>1;
  const allNums=STATE.columns.filter(c=>c.type==='number'),allDims=STATE.columns.filter(c=>isDim(c)&&c.type==='category');
  const res={type:null,agg:null,grain:null,top:null,where:{},years:[],last:null};
  /* Sabit kalıplar */
  tokens.forEach((t,i)=>{
    if(['ortalama','ortalamasi','ort','avg','average','mean'].includes(t)){res.agg='mean';take(i)}
    else if(['medyan','median'].includes(t)){res.agg='median';take(i)}
    else if(['toplam','toplami','sum','total','toplasin','topla','toplayin'].includes(t)){res.agg=res.agg||'sum';take(i)}
    else if(['maksimum','max','maks','maximum','highest'].includes(t)){res.agg='max';take(i)}
    else if(['minimum','min','lowest'].includes(t)){res.agg='min';take(i)}
    else if(t==='en'&&['yuksek','buyuk'].includes(tokens[i+1])){res.agg='max';take(i);take(i+1)}
    else if(t==='en'&&['dusuk','kucuk'].includes(tokens[i+1])){res.agg='min';take(i);take(i+1)}
    else if(['kac','sayisi','sayilari','kayit','count','adedi','number','records','rows'].includes(t)&&!allNums.some(c=>tokenHits(t,askTokens(c.name)[0]||''))){res.agg='count';take(i)}
    else if(['pay','payi','paylari','oran','orani','yuzde','yuzdesi','share','pasta','percent','percentage','pie'].includes(t)){res.type='share';take(i)}
    else if(['iliski','iliskisi','korelasyon','karsi','karsilastir','relationship','correlation','vs','versus','against'].includes(t)){res.type='scatter';take(i)}
    else if(['histogram','frekans','frequency'].includes(t)){res.type='hist';take(i)}
    else if(['dagilim','dagilimi','dagilimini','distribution','spread'].includes(t)){res.dist=true;take(i)}
    else if(['isi','capraz','matris','heatmap','heat','matrix','cross'].includes(t)){res.type='heat';take(i)}
    else if(['harita','haritasi','haritada','haritali','map'].includes(t)){res.type='map';take(i)}
    else if(['cizgi','line'].includes(t)){res.forceLine=true;take(i)}
    else if(['cubuk','sutun','bar','column'].includes(t)&&!allDims.some(c=>tokenHits(t,askTokens(c.name)[0]||''))){res.forceBar=true;take(i)}
    else if(TREND_WORDS.includes(t)&&hasDate){res.trend=true;take(i)}
    else if(['ilk','top','en'].includes(t)&&/^\d+$/.test(tokens[i+1]||'')){res.top=+tokens[i+1];take(i);take(i+1)}
    else if((t==='son'||t==='last')&&/^\d+$/.test(tokens[i+1]||'')&&timeOf(tokens[i+2]||'')&&hasDate){res.last={n:+tokens[i+1],unit:timeOf(tokens[i+2])};take(i);take(i+1);take(i+2)}
    else if(/^(19|20)\d\d$/.test(t)&&hasDate){
      const y=+t,yMin=new Date(T.min).getUTCFullYear(),yMax=new Date(T.max).getUTCFullYear();
      if(y>=yMin&&y<=yMax){res.years.push(y);take(i);if(/^yil|^sene/.test(tokens[i+1]||''))take(i+1)}
    }
  });
  /* Değer geçiyor mu: Marmara, Ege'de */
  STATE.columns.filter(c=>c.type==='category'&&c.counts&&c.uniq<=500&&!c.ordered).forEach(c=>{
    for(const key of c.counts.keys()){
      const parts=askTokens(key);
      if(!parts.length||parts.join('').length<2) continue;
      for(let i=0;i+parts.length<=tokens.length;i++){
        if(consumed.has(i)) continue;
        let ok=true;
        parts.forEach((p,j)=>{
          const t=tokens[i+j];
          const last=j===parts.length-1;
          if(!(t===p||(last&&p.length>=3&&t.startsWith(p)&&SUFFIX.test(t.slice(p.length))))) ok=false;
        });
        /* Sütun adıyla çakışıyorsa önce sütun sayılır */
        if(ok&&allDims.concat(allNums).some(x=>askTokens(x.name).some(n=>tokenHits(tokens[i],n)>=2))) ok=false;
        if(ok){
          (res.where[c.name]=res.where[c.name]||[]).push(key);
          parts.forEach((_,j)=>take(i+j));
        }
      }
    }
  });
  /* Zaman: sütun adı olarak değil, tarih kırılımı olarak */
  if(hasDate){
    tokens.forEach((t,i)=>{
      if(consumed.has(i)) return;
      const g=timeOf(t);
      if(g){res.grain=res.grain||g;take(i)}
    });
  }
  /* Sütunlar */
  const pickCols=(cols,concepts)=>cols.map(c=>{
    const free=tokens.map((t,i)=>consumed.has(i)||STOP.has(t)?'':t);
    const r=scoreColumn(c,free,concepts);
    return {c,score:r.score,used:r.used};
  }).filter(x=>x.score>0).sort((a,b)=>b.score-a.score);
  let dimHits=pickCols(allDims,DIM_CONCEPTS);
  let numHits=pickCols(allNums,CONCEPTS);
  /* Aynı kelime iki yere gitmesin: ölçü adı önceliklidir */
  const usedByNum=new Set();numHits.forEach(x=>x.used.forEach(u=>usedByNum.add(u)));
  dimHits=dimHits.filter(x=>[...x.used].some(u=>!usedByNum.has(u)));
  const bestPos=x=>Math.min(...x.used);
  const numBest=numHits.length?numHits[0].score:0;
  const numTop=numHits.filter(x=>x.score===numBest);
  const dimBest=dimHits.length?dimHits[0].score:0;
  /* "Marmara bölgesi" gibi tek değere süzülen sütun ayrıca kırılım olmaz */
  const dimsChosen=dimHits.filter(x=>x.score>=Math.min(dimBest,3)).sort((a,b)=>bestPos(a)-bestPos(b)).map(x=>x.c).filter(c=>!res.where[c.name]);
  numHits.forEach(x=>x.used.forEach(take));
  dimHits.forEach(x=>x.used.forEach(take));
  const scatterNums=numHits.map(x=>x.c);
  const measure=numTop.length?numTop.sort((a,b)=>bestPos(a)-bestPos(b))[0].c:null;
  const alternates=numHits.map(x=>x.c.name);
  /* Tanınmayan kelimeler */
  const unknown=tokens.filter((t,i)=>!consumed.has(i)&&!STOP.has(t));
  const isEmpty=!measure&&!dimsChosen.length&&!res.grain&&!res.trend&&!res.type&&!res.dist&&!res.agg&&!res.years.length&&!Object.keys(res.where).length;
  if(isEmpty) return {ok:false,unknown,raw};
  /* Ölçü ve hesap */
  const dflt=M[0]||null;
  let y=measure,yNote=null;
  if(res.agg==='count') y=null;
  else if(!y&&dflt){y=dflt;yNote=`Değer belirtmedin, ${dflt.name} seçildi.`}
  let agg=res.agg&&res.agg!=='count'?res.agg:(y?y.agg:'count');
  if(!y) agg='count';
  const spec={};
  if(res.last&&!dimsChosen.length&&!res.grain) res.grain=res.last.unit;
  const wantsTime=res.grain||res.trend||res.forceLine;
  let single=null;
  const geoDim=res.type==='map'?(dimsChosen.find(d=>geoKind(d))||geoColumns()[0]):null;
  if(geoDim){
    Object.assign(spec,{type:'map',x:geoDim.name,y:y?y.name:null,agg,wide:true});
  }else if(res.type==='scatter'&&scatterNums.length>=2){
    Object.assign(spec,{type:'scatter',x:scatterNums[0].name,y:scatterNums[1].name});
    if(dimsChosen[0]&&dimsChosen[0].uniq<=8) spec.split=dimsChosen[0].name;
  }else if((res.type==='hist'||res.dist)&&!dimsChosen.length&&!wantsTime&&y){
    Object.assign(spec,{type:'hist',x:y.name});
  }else if(res.type==='heat'&&dimsChosen.length>=2||(!wantsTime&&dimsChosen.length>=2)){
    Object.assign(spec,{type:'heat',x:dimsChosen[0].name,x2:dimsChosen[1].name,y:y?y.name:null,agg,wide:true});
  }else if(wantsTime&&hasDate){
    Object.assign(spec,{type:'line',x:T.name,y:y?y.name:null,agg,grain:res.grain||'auto',wide:true});
    if(dimsChosen[0]) spec.split=dimsChosen[0].name;
    if(res.grain==='year'||res.grain==='quarter') spec.asColumn=!res.forceLine;
    if(res.forceBar) spec.asColumn=true;
  }else if(dimsChosen.length){
    const share=(res.type==='share'||res.dist)&&(agg==='sum'||agg==='count')&&!(y&&y.hasNegative);
    Object.assign(spec,{type:share?'share':'bar',x:dimsChosen[0].name,y:y?y.name:null,agg:share?(y?'sum':'count'):agg});
    if(res.top) spec.top=res.top;
  }else{
    single={y,agg};
  }
  const w={};
  if(Object.keys(res.where).length) w.cols=res.where;
  if(res.years.length) w.years=[...new Set(res.years)];
  if(res.last) w.last=res.last;
  if(Object.keys(w).length) spec.where=w;
  return {ok:true,spec,single,where:w,yNote,unknown,alternates,measure:y&&y.name,grain:res.grain};
}
function describeSpec(s){
  const parts=[];
  const hs=s.y&&s.agg!=='count'?`${AGG_LABEL[s.agg]} ${s.y}`:'Kayıt sayısı';
  if(s.type==='line') parts.push(tt(`${hs}, ${s.grain&&s.grain!=='auto'?GRAIN_LABEL[s.grain].toLocaleLowerCase('tr'):'zamana göre'}`,`${hs}, ${s.grain&&s.grain!=='auto'?GRAIN_LABEL[s.grain].toLocaleLowerCase('tr'):'over time'}`));
  if(s.type==='bar'||s.type==='share') parts.push(`${hs}, ${s.x} bazında`);
  if(s.type==='map') parts.push(`${hs}, ${s.x} haritası`);
  if(s.type==='heat') parts.push(`${hs}, ${s.x} ve ${s.x2}`);
  if(s.type==='scatter') parts.push(`${s.x} ile ${s.y} ilişkisi`);
  if(s.type==='hist') parts.push(`${s.x} dağılımı`);
  if(s.split) parts.push(`${s.split} kırılımıyla`);
  if(s.top) parts.push(`ilk ${s.top}`);
  return parts.join(', ');
}

/* ---------- Grafiğe özel filtre ---------- */
function whereLabel(w){
  if(!w) return '';
  const p=[];
  Object.values(w.cols||{}).forEach(v=>p.push(v.join(', ')));
  if(w.years&&w.years.length) p.push(w.years.join(', '));
  if(w.last) p.push(tt(`son ${w.last.n} ${({day:'gün',week:'hafta',month:'ay',quarter:'çeyrek',year:'yıl'})[w.last.unit]}`,`last ${w.last.n} ${({day:'days',week:'weeks',month:'months',quarter:'quarters',year:'years'})[w.last.unit]}`));
  return p.join('; ');
}
function applyWhere(s,mask){
  const w=s.where;
  if(!w) return mask;
  const out=mask.slice();
  Object.entries(w.cols||{}).forEach(([name,vals])=>{
    const c=STATE.byName.get(name);if(!c) return;
    const set=new Set(vals);
    for(let i=0;i<STATE.N;i++) if(out[i]&&!set.has(c.values[i])) out[i]=0;
  });
  const dc=dateColumn();
  if(dc&&((w.years&&w.years.length)||w.last)){
    let from=-Infinity;
    if(w.last){
      const d=new Date(dc.max);
      const n=w.last.n;
      const y=d.getUTCFullYear(),m=d.getUTCMonth(),day=d.getUTCDate();
      from=w.last.unit==='day'?dc.max-(n-1)*DAY:w.last.unit==='week'?dc.max-n*7*DAY+DAY:
        w.last.unit==='month'?Date.UTC(y,m-n+1,1):w.last.unit==='quarter'?Date.UTC(y,m-m%3-(n-1)*3,1):Date.UTC(y-n+1,0,1);
    }
    const years=w.years&&w.years.length?new Set(w.years):null;
    for(let i=0;i<STATE.N;i++){
      if(!out[i]) continue;
      const v=dc.values[i];
      if(v===null||v<from||(years&&!years.has(new Date(v).getUTCFullYear()))) out[i]=0;
    }
  }
  return out;
}

/* ---------- Üretilebilir grafikler: hepsi ---------- */
const CAND_LIMIT=60000;
const KIND_NAMES={map:'Harita',line:'Çizgi',column:'Sütun',bar:'Çubuk',share:'Pay',heat:'Isı tablosu',scatter:'Dağılım',hist:'Histogram'};
const KIND_WORDS={map:'harita turkiye il bolge',line:'cizgi zaman trend gelisim',column:'sutun zaman',bar:'cubuk karsilastirma',share:'pay oran yuzde pasta',heat:'isi capraz matris tablo',scatter:'dagilim iliski korelasyon nokta',hist:'histogram dagilim frekans'};
const kindOf=s=>s.type==='k2'?'k2:'+s.k:s.type==='line'&&s.asColumn?'column':s.type;
const kindName=k=>k.startsWith('k2:')?K2[k.slice(3)].label:KIND_NAMES[k];
const dimX=s=>{if(s.type==='k2'){const n=K2[s.k].need;return ['x','xx2','xd','xnum','xnum2','xnum3','il','world','xdd','gen','gennum','gmap'].includes(n)?s.x:null}return s.type==='line'||s.type==='scatter'||s.type==='hist'?null:s.x};
function grainsFor(T){
  const span=(T.max-T.min)/DAY,g=[];
  if(span<=400) g.push('day');
  if(span>=14&&span<=1500) g.push('week');
  if(span>=40) g.push('month');
  if(span>=120) g.push('quarter');
  if(span>=300) g.push('year');
  return g.length?g:['day'];
}
function specTitle(s){
  if(s.type==='k2') return k2Title(s);
  if(s.type==='line') return cap(tt(`${GRAIN_LABEL[s.grain]||'Zamana göre'} ${measureName(s)}`,`${GRAIN_LABEL[s.grain]||'Over time'} ${measureName(s)}`)+(s.split?`, ${s.split} bazında`:''));
  if(s.type==='bar') return cap(`${measureName(s)}, ${s.x} bazında`);
  if(s.type==='share') return cap(tt(`${s.y?s.y+' payı':'kayıt payı'}, ${s.x} bazında`,`${s.y?s.y+' share':'share of records'}, by ${s.x}`));
  if(s.type==='heat') return cap(`${measureName(s)}, ${s.x} ve ${s.x2}`);
  if(s.type==='map') return cap(`${measureName(s)}, ${s.x} haritası`);
  if(s.type==='scatter') return `${s.x} ve ${s.y} ilişkisi`+(s.split?`, ${s.split} rengiyle`:'');
  return `${s.x} dağılımı`;
}
let CAND_CACHE={key:null,list:[],cut:false};
function allCandidates(){
  const key=STATE.key+'|'+STATE.columns.map(c=>`${c.name}:${c.type}:${c.agg}:${c.uniq}`).join(',');
  if(CAND_CACHE.key===key) return CAND_CACHE.list;
  const R=rankColumns();
  const Ms=[...R.measures,...STATE.columns.filter(c=>c.type==='number'&&c.uniq>1&&!R.measures.includes(c))];
  const Ds=[...R.dims,...STATE.columns.filter(c=>isDim(c)&&c.uniq>=2&&!R.dims.includes(c))];
  const Ts=STATE.columns.filter(c=>c.type==='date'&&c.uniq>1);
  const out=[];let cut=false;
  const push=s=>{if(out.length>=CAND_LIMIT){cut=true;return}out.push(s)};
  /* Her ölçü: önce kendi varsayılan hesabı, sonra diğerleri */
  const variants=[];
  Ms.forEach(m=>[m.agg,...['sum','mean','median','max','min'].filter(a=>a!==m.agg)].forEach(agg=>variants.push({y:m.name,agg,neg:m.hasNegative})));
  variants.push({y:null,agg:'count'});
  /* Varsayılan hesaplar önce gelsin */
  const isDefault=v=>!v.y||STATE.byName.get(v.y).agg===v.agg;
  const ordered=[...variants.filter(isDefault),...variants.filter(v=>!isDefault(v))];
  Ts.forEach(T=>{
    const gs=grainsFor(T);
    ordered.forEach(v=>gs.forEach(grain=>{
      push({type:'line',x:T.name,y:v.y,agg:v.agg,grain,wide:true});
      push({type:'line',x:T.name,y:v.y,agg:v.agg,grain,asColumn:true,wide:true});
    }));
    ordered.forEach(v=>gs.forEach(grain=>Ds.filter(d=>d.uniq<=30).forEach(d=>push({type:'line',x:T.name,y:v.y,agg:v.agg,grain,split:d.name,wide:true}))));
  });
  ordered.forEach(v=>Ds.forEach(d=>push({type:'bar',x:d.name,y:v.y,agg:v.agg})));
  ordered.forEach(v=>Ds.filter(d=>geoKind(d)).forEach(d=>push({type:'map',x:d.name,y:v.y,agg:v.agg,wide:true})));
  ordered.filter(v=>(v.agg==='sum'||v.agg==='count')&&!v.neg).forEach(v=>Ds.filter(d=>d.uniq<=60).forEach(d=>push({type:'share',x:d.name,y:v.y,agg:v.agg})));
  ordered.forEach(v=>{for(let i=0;i<Ds.length;i++)for(let j=0;j<Ds.length;j++){if(i!==j&&Ds[i].uniq<=200&&Ds[j].uniq<=200&&i<j) push({type:'heat',x:Ds[i].name,x2:Ds[j].name,y:v.y,agg:v.agg,wide:true})}});
  for(let i=0;i<Ms.length;i++)for(let j=i+1;j<Ms.length;j++){
    push({type:'scatter',x:Ms[i].name,y:Ms[j].name});
    Ds.filter(d=>d.uniq<=8).forEach(d=>push({type:'scatter',x:Ms[i].name,y:Ms[j].name,split:d.name}));
  }
  Ms.forEach(m=>push({type:'hist',x:m.name}));
  k2Candidates(push);
  const list=out.map((s,i)=>{
    const title=specTitle(s),kind=kindOf(s);
    return {i,s,title,kind,hay:askTokens(`${title} ${kindName(kind)} ${kind.startsWith('k2:')?K2[kind.slice(3)].g:KIND_WORDS[kind]}`)};
  });
  CAND_CACHE={key,list,cut};
  return list;
}
const autoGrainOf=s=>{
  if(s.type!=='line') return null;
  if(s.grain&&s.grain!=='auto') return s.grain;
  const c=STATE.byName.get(s.x);
  return c&&c.min!==undefined?autoGrain(c.min,c.max,c):'month';
};
const sameSpec=(a,b)=>['type','k','y2','x','x2','x3','y','agg','split','top'].every(k=>(a[k]||null)===(b[k]||null))&&!!a.asColumn===!!b.asColumn&&autoGrainOf(a)===autoGrainOf(b)&&JSON.stringify(a.where||null)===JSON.stringify(b.where||null);
const onBoard=s=>STATE.specs.some(x=>!x.hidden&&sameSpec(x,s));
/* Yazılan her kelime grafikle ilgili olmalı */
function tokenFits(it,t){
  if(it.hay.some(h=>h===t||h.startsWith(t)||tokenHits(t,h)>0)) return true;
  const g=timeOf(t);
  if(g) return it.s.grain===g;
  const names=[it.s.x,it.s.x2,it.s.x3,it.s.y,it.s.y2,it.s.split].filter(Boolean);
  return names.some(n=>{
    const c=STATE.byName.get(n);if(!c) return false;
    return scoreColumn(c,[t],c.type==='number'?CONCEPTS:DIM_CONCEPTS).score>0;
  });
}
function famOf(kind){
  if(kind.startsWith('k2:')) return K2[kind.slice(3)].g;
  return ({line:'Çizgi ve alan',column:'Sütun ve çubuk',bar:'Sütun ve çubuk',share:'Pay ve parça',heat:'Tablo',scatter:'İlişki',hist:'İlişki',map:'Harita'})[kind]||'Diğer';
}
function filterCandidates(all,text,facets,skip){
  const toks=askTokens(text||'').filter(t=>!STOP.has(t));
  return all.filter(it=>{
    const s=it.s;
    if(skip!=='fam'&&facets.fam&&famOf(it.kind)!==facets.fam) return false;
    if(skip!=='kind'&&facets.kind&&it.kind!==facets.kind) return false;
    if(skip!=='y'&&facets.y&&(facets.y==='__count'?(s.agg!=='count'):(s.y!==facets.y&&s.y2!==facets.y&&!(s.type==='hist'&&s.x===facets.y)&&!((s.type==='scatter'||s.k==='scatterL')&&s.x===facets.y)))) return false;
    if(skip!=='dim'&&facets.dim&&![dimX(s),s.x2,s.split].includes(facets.dim)) return false;
    if(skip!=='agg'&&facets.agg&&s.agg!==facets.agg) return false;
    if(skip!=='grain'&&facets.grain&&s.grain!==facets.grain) return false;
    if(facets.free&&onBoard(s)) return false;
    return toks.every(t=>tokenFits(it,t));
  });
}

/* ---------- Arayüz ---------- */
const ASK={text:'',result:null,spec:null,gallery:false,facets:{},galScroll:0,openId:null,addedNote:null};
const askBox=()=>$('askBar');
const EXAMPLES=()=>{
  const {measures:M,dims:D,date:T}=rankColumns();
  const m=M[0]?askFriendly(M[0].name):tt('kayıt sayısı','record count'),d=D[0]?D[0].name:null;
  const out=[];
  if(LANG==='en'){
    if(d) out.push(`${m} by ${d}`);
    if(T&&T.uniq>1) out.push(`${m} by year`);
    if(T&&T.uniq>1&&d) out.push(`monthly ${m} by ${d}`);
    if(d&&D[1]) out.push(`${m} by ${d} and ${D[1].name}`);
    return out;
  }
  if(d) out.push(`${d} bazında ${m}`);
  if(T&&T.uniq>1) out.push(`yıllara göre ${m}`);
  if(T&&T.uniq>1&&d) out.push(`aylık ${m} ${d.toLocaleLowerCase('tr')} kırılımında`);
  if(d&&D[1]) out.push(`${d} ve ${D[1].name} ${m}`);
  return out;
};
const askFriendly=n=>n.replace(/\s*\(.*\)\s*$/,'');
function addSpecToBoard(spec){
  const s=mkSpec(JSON.parse(JSON.stringify(spec)));
  STATE.specs.unshift(s);
  markCustom();
  renderAll();
  return s;
}
function runAsk(text){
  ASK.text=text;
  ASK.addedNote=null;
  const r=parseRequest(text);
  ASK.result=r;
  ASK.spec=r.ok&&r.spec&&r.spec.type?r.spec:null;
  renderAsk();
}
function drawPreview(into,spec,id){
  const mask=computeMask(null);
  const b=buildChart(spec,mask,id);
  const panel=el('div',{class:'askprev'},el('h3',{text:b.title}),b.finding?el('p',{class:'finding',text:b.finding}):null);
  if(b.empty) panel.append(el('p',{class:'finding',text:'Bu seçimle gösterilecek veri yok.'}));
  else{
    if(b.legend) panel.append(b.legend);
    panel.append(b.node);
    if(b.caption) panel.append(el('div',{class:'caption',text:b.caption}));
  }
  into.append(panel);
  if(!b.empty&&b.draw) charts.set(id,b.draw());
}
function renderAsk(){
  const box=askBox();if(!box) return;
  [...charts.keys()].filter(k=>k.startsWith('ask')).forEach(k=>{charts.get(k).destroy();charts.delete(k)});
  box.textContent='';
  const input=el('input',{type:'text',id:'askInput',value:ASK.text,'aria-label':'İstediğin grafiği yaz',placeholder:'İstediğin grafiği yaz. Örnek: bölge bazında satış'});
  input.value=ASK.text;
  let galTimer=null;
  input.addEventListener('input',()=>{
    ASK.text=input.value;
    if(ASK.result){ASK.result=null;ASK.spec=null}
    ASK.galScroll=0;
    clearTimeout(galTimer);
    if(!ASK.gallery){ASK.gallery=true;renderAsk();const n=$('askInput');n.focus();n.setSelectionRange(n.value.length,n.value.length);return}
    galTimer=setTimeout(refreshGallery,90);
  });
  const form=el('form',{class:'askform',onsubmit:e=>{e.preventDefault();ASK.gallery=false;runAsk(input.value)}},
    input,
    el('button',{class:'btn main',type:'submit',text:'Grafik getir'}),
    el('button',{class:'btn line',type:'button','aria-expanded':String(ASK.gallery),text:ASK.gallery?'Listeyi kapat':'Tüm grafikler',onclick:()=>{ASK.gallery=!ASK.gallery;ASK.openId=null;if(ASK.gallery){ASK.result=null;ASK.spec=null}renderAsk()}}));
  box.append(form);
  const ex=EXAMPLES();
  if(!ASK.result&&!ASK.gallery&&ex.length){
    box.append(el('div',{class:'askex'},el('span',{class:'finding',text:'Örnekler:'}),ex.map(t=>el('button',{class:'btn',type:'button',text:t,onclick:()=>runAsk(t)}))));
  }
  if(ASK.addedNote) box.append(el('p',{class:'fxnote',text:ASK.addedNote}));
  if(ASK.result) renderAskResult(box);
  if(ASK.gallery) renderGallery(box);
}
function renderAskResult(box){
  const r=ASK.result;
  if(!r.ok){
    box.append(el('p',{class:'fxnote',text:'Bu cümleden bir sütun çıkaramadım. Sütun adlarını kullanmayı dene veya üretilebilir grafikler listesine bak.'}));
    return;
  }
  const res=el('div',{class:'askres'});
  if(r.single){
    const mask=applyWhere({where:r.where},computeMask(null));
    const c=r.single.y,v=overall(mask,c,r.single.agg);
    const lbl=(c&&r.single.agg!=='count'?`${AGG_LABEL[r.single.agg]} ${c.name}`:'Kayıt sayısı')+(whereLabel(r.where)?` (${whereLabel(r.where)})`:'');
    res.append(el('div',{class:'fxresult'},el('span',{class:'kl',text:lbl}),el('b',{text:fmtVal(v,c)})));
    res.append(el('p',{class:'finding',text:'Tek bir sayı olduğu için grafik gerekmiyor. Grafik için kırılım ekle: "bölge bazında" veya "aylık" gibi.'}));
  }else if(ASK.spec){
    const s=ASK.spec;
    const line=describeSpec(s)+(whereLabel(s.where)?`. Filtre: ${whereLabel(s.where)}`:'');
    res.append(el('p',{class:'askunderstood'},el('b',{text:'Anladığım: '}),line+'.'));
    if(r.grain==='year'&&s.type==='line'&&s.agg==='sum') res.append(el('p',{class:'finding',text:'Satırlar yıl içinde toplanır. Yılın tamamı veride yoksa son yıl eksik görünür.'}));
    if(r.yNote) res.append(el('p',{class:'finding',text:r.yNote}));
    res.append(askControls(s));
    const prevWrap=el('div');
    res.append(prevWrap);
    box.append(res);
    drawPreview(prevWrap,s,'askMain');
    res.append(el('div',{class:'fxactions'},
      el('button',{class:'btn main',type:'button',text:'Panoya ekle',onclick:()=>{const t=s;ASK.result=null;ASK.spec=null;ASK.text='';ASK.addedNote='Grafik panonun başına eklendi.';addSpecToBoard(t);window.scrollTo(0,0)}}),
      el('button',{class:'btn',type:'button',text:'Vazgeç',onclick:()=>{ASK.result=null;ASK.spec=null;ASK.text='';renderAsk()}})));
  }else{
    res.append(el('p',{class:'fxnote',text:'Bu seçim için uygun grafik bulamadım. Bir kırılım veya tarih ekle.'}));
  }
  if(r.unknown&&r.unknown.length) res.append(el('p',{class:'finding',text:`Kullanamadığım kelimeler: ${r.unknown.join(', ')}.`}));
  if(!res.parentNode) box.append(res);
}
function askControls(s){
  const nums=STATE.columns.filter(c=>c.type==='number'),wrap=el('div',{class:'edit'});
  const upd=p=>{Object.assign(s,p);renderAsk()};
  const sel=(label,val,opts,fn)=>{const x=el('select',{onchange:e=>fn(e.target.value)},opts.map(([v,t])=>el('option',{value:v,text:t})));x.value=val==null?'':val;return el('label',null,el('span',{text:label}),x)};
  const types=[['bar','Çubuk'],['share','Pay'],['line','Zaman çizgisi'],['column','Zaman sütunu']];
  if(['bar','share'].includes(s.type)){
    wrap.append(sel('Grafik',s.type,types.slice(0,2),v=>upd({type:v,agg:v==='share'?(s.y?'sum':'count'):s.agg})));
  }
  if(s.type==='line'){
    wrap.append(sel('Görünüm',s.asColumn?'column':'line',[['line','Çizgi'],['column','Sütun']],v=>upd({asColumn:v==='column'})));
    wrap.append(sel('Zaman',s.grain||'auto',[['auto','Otomatik'],['day','Gün'],['week','Hafta'],['month','Ay'],['quarter','Çeyrek'],['year','Yıl']],v=>upd({grain:v})));
  }
  if(['bar','share','line','heat'].includes(s.type)){
    wrap.append(sel('Değer',s.y||'',[...nums.map(c=>[c.name,c.name]),['','Kayıt sayısı']],v=>{const c=v?STATE.byName.get(v):null;upd({y:v||null,agg:c?(s.type==='share'?'sum':c.agg):'count'})}));
    if(s.y&&s.type!=='share') wrap.append(sel('Hesap',s.agg,['sum','mean','median','max','min','count'].map(k=>[k,AGG_LABEL[k]]),v=>upd({agg:v})));
  }
  if(s.where) wrap.append(el('div',{class:'askwhere'},el('span',{text:`Yalnızca: ${whereLabel(s.where)}`}),el('button',{class:'btn',type:'button',text:'Filtreyi kaldır',onclick:()=>{delete s.where;renderAsk()}})));
  return wrap;
}
const GAL_ROW=44;
const facetOf={
  fam:it=>famOf(it.kind),kind:it=>it.kind,y:it=>it.s.agg==='count'?'__count':it.s.y||it.s.x,dim:it=>[dimX(it.s),it.s.x2,it.s.split].filter(n=>n&&STATE.byName.get(n)&&STATE.byName.get(n).type!=='date'),agg:it=>it.s.agg,grain:it=>it.s.grain};
function facetSelect(key,label,all,labelFn){
  const counts=new Map();
  filterCandidates(all,ASK.text,ASK.facets,key).forEach(it=>{
    const v=facetOf[key](it);
    (Array.isArray(v)?v:[v]).forEach(x=>{if(x)counts.set(x,(counts.get(x)||0)+1)});
  });
  const sel=el('select',{'aria-label':label,onchange:e=>{ASK.facets[key]=e.target.value;ASK.galScroll=0;refreshGallery()}},
    el('option',{value:'',text:`${label}: tümü`}),
    [...counts.entries()].map(([v,n])=>el('option',{value:v,text:`${labelFn?labelFn(v):v} (${fmtInt(n)})`})));
  sel.value=ASK.facets[key]&&counts.has(ASK.facets[key])?ASK.facets[key]:'';
  if(!sel.value) ASK.facets[key]='';
  return sel;
}
function refreshGallery(){
  const host=$('galHost');if(!host) return;
  host.textContent='';
  [...charts.keys()].filter(k=>k.startsWith('askG')).forEach(k=>{charts.get(k).destroy();charts.delete(k)});
  const all=allCandidates();
  const items=filterCandidates(all,ASK.text,ASK.facets);
  const free=el('input',{type:'checkbox',onchange:e=>{ASK.facets.free=e.target.checked;ASK.galScroll=0;refreshGallery()}});free.checked=!!ASK.facets.free;
  const clear=el('button',{class:'btn',type:'button',text:'Süzgeçleri temizle',onclick:()=>{ASK.facets={};ASK.text='';ASK.galScroll=0;const i=$('askInput');if(i)i.value='';refreshGallery()}});
  host.append(
    el('div',{class:'galhead'},
      el('h3',{id:'galCount',text:items.length===all.length?`Bu veriyle üretilebilen ${fmtInt(all.length)} grafik`:`${fmtInt(items.length)} / ${fmtInt(all.length)} grafik`}),
      el('div',{class:'galfacets'},
        facetSelect('fam','Aile',all),
        facetSelect('kind','Tür',all,v=>kindName(v)),
        facetSelect('y','Değer',all,v=>v==='__count'?'Kayıt sayısı':v),
        facetSelect('dim','Kırılım',all),
        facetSelect('agg','Hesap',all,v=>AGG_LABEL[v]),
        facetSelect('grain','Zaman',all,v=>GRAIN_LABEL[v]),
        el('label',{class:'toggle'},free,el('span',{text:'Panoda olmayanlar'})),
        clear)));
  if(CAND_CACHE.cut) host.append(el('p',{class:'finding',text:`Çok fazla sütun olduğu için ilk ${fmtInt(CAND_LIMIT)} grafik listelendi. Süzgeçler bu liste üzerinde çalışır.`}));
  const prev=el('div',{class:'galprev',id:'galPrev'});
  const list=el('div',{class:'gallist',tabindex:'0',role:'list','aria-label':'Tüm grafikler'});
  const space=el('div',{style:`height:${items.length*GAL_ROW}px;position:relative`});
  list.append(space);
  const draw=()=>{
    const top=list.scrollTop,first=Math.max(0,Math.floor(top/GAL_ROW)-4),last=Math.min(items.length,first+Math.ceil((list.clientHeight||380)/GAL_ROW)+8);
    space.textContent='';
    for(let k=first;k<last;k++){
      const it=items[k],added=onBoard(it.s),open=ASK.openId===it.i;
      space.append(el('div',{class:'galrow'+(open?' sel':''),role:'listitem',style:`top:${k*GAL_ROW}px;height:${GAL_ROW}px`},
        el('span',{class:'galt',title:it.title,text:it.title}),
        el('span',{class:'galk',text:kindName(it.kind)}),
        el('div',{class:'fxbtns'},
          el('button',{class:'btn',type:'button',text:'Önizle','aria-pressed':String(open),onclick:()=>{ASK.openId=open?null:it.i;ASK.galScroll=list.scrollTop;refreshGallery()}}),
          added?el('button',{class:'btn',type:'button',text:'Çıkar','aria-label':`${it.title} panodan çıkar`,onclick:()=>{ASK.galScroll=list.scrollTop;STATE.specs.filter(x=>!x.hidden&&sameSpec(x,it.s)).forEach(x=>{x.hidden=true});markCustom();renderAll()}})
            :el('button',{class:'btn line',type:'button',text:'Ekle','aria-label':`${it.title} ekle`,onclick:()=>{ASK.galScroll=list.scrollTop;addSpecToBoard(it.s)}}))));
    }
  };
  list.addEventListener('scroll',()=>{ASK.galScroll=list.scrollTop;requestAnimationFrame(draw)},{passive:true});
  const body=el('div',{class:'galbody'+(ASK.openId!==null?' two':'')},list,prev);
  host.append(body);
  if(!items.length) host.append(el('p',{class:'finding',text:'Bu süzgeçlere uyan grafik yok. Liste sütun, grafik türü ve hesap adlarıyla süzülür. "Marmara" gibi bir değer için Grafik getir düğmesini kullan.'}));
  list.scrollTop=ASK.galScroll||0;
  draw();
  if(ASK.openId!==null){
    const it=all[ASK.openId];
    if(it) drawPreview(prev,it.s,'askG'+it.i);
  }
}
function renderGallery(box){
  box.append(el('div',{class:'gal',id:'galHost'}));
  refreshGallery();
}
