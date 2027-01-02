'use strict';
/* ---------- Yönetici özeti: sütun adlarına bakmadan, değerlerden tasarım ----------
   Başlıklar yalnız etiket olarak kullanılır. Roller değerlerden çıkarılır:
   tarih türü (olay, ileri tarih, kayıt tarihi), kimlik, toplanan ya da ortalaması alınan ölçü,
   plan çifti (çok yakın ve daha yuvarlak), çarpım ilişkisi (değer = miktar × birim), eşik, alt oran.
   Bir değişimin iyi mi kötü mü olduğu değerlerden bilinemez: renkler nötrdür. */
const OZ={ov:{},roles:false,hane:1};
const ozIsDim=c=>c&&(c.type==='category'||c.type==='text'||c.type==='id');
const ozSignPts=d=>d===null||d===undefined||!isFinite(d)?'—':(d>=0?'+':'−')+new Intl.NumberFormat(I18N_LOC(),{maximumFractionDigits:2}).format(Math.abs(d)*100)+tt(' puan',' pts');
/* Sayı ya da sayısal değerli kategori sütununun sayı dizisi. 1E5, 007 ve 15 haneden uzun numara koddur: sayı sayılınca indirilen Excel'in Veri sayfasına 100000 ve 7 yazılıyor, barkodun sonu kayboluyordu (1 Ocak 2027) */
function ozNumVals(c){
  if(!c) return null;
  if(c.type==='number') return c.values;
  if('_nv' in c) return c._nv;
  /* 1.1 ile 1.10, +5 ile 5 gibi ayrı yazımlar koddur, sayıya inmez */
  let bad=c.type==='category'&&twinCodes(c.values);
  const v=c.values.map(x=>{if(x===null||x===undefined||x==='')return null;if(typeof x==='string'&&(expCode(x)||/^\s*(0\d|\d{16})/.test(x))){bad=true;return null}const n=typeof x==='number'?x:Number(String(x).trim().replace(',','.'));if(!isFinite(n)){bad=true;return null}return n});
  return c._nv=bad?null:v;
}
function ozStats(c){
  if(c._st) return c._st;
  const v=ozNumVals(c)||[];let n=0,sum=0,ss=0,mn=Infinity,mx=-Infinity,ints=0,round=0;const set=new Set();
  for(const x of v){if(x===null)continue;n++;sum+=x;ss+=x*x;if(x<mn)mn=x;if(x>mx)mx=x;if(Number.isInteger(x))ints++;if(x!==0&&Math.abs(x)%100===0)round++;if(set.size<5000)set.add(x)}
  const mean=n?sum/n:0,sd=n>1?Math.sqrt(Math.max(0,(ss-n*mean*mean)/(n-1))):0;
  return c._st={n,sum,mean,sd,cv:mean?sd/Math.abs(mean):0,min:mn,max:mx,int:n?ints/n:0,round:n?round/n:0,uniq:set.size};
}
/* Oran ya da yüzde gibi duran (toplanmaz, ortalaması alınır) */
function ozRate(c){const s=ozStats(c);return s.n>0&&s.min>=0&&((s.max<=1&&s.int<0.9)||(s.max<=100&&s.int<0.7))}
/* Ortalaması alınacak ölçü: oran gibi duruyor ya da kesirli, pozitif ve dar dağılımlı bir ölçüm (süre, sıcaklık gibi) */
/* Adı tutar, ciro, satış, adet olan sütun toplanır (birim fiyat değilse) */
const sumName=c=>{const t=tokens(c.name);return hasPrefix(t,SUM_RANK)&&!hasPrefix(t,['fiyat','price','birim','unit'])};
function ozMeanLike(c){const s=ozStats(c);if(STATE.aggOverride&&STATE.aggOverride[c.name])return STATE.aggOverride[c.name]==='mean';return nonAdd(c)||ozRate(c)||(!sumName(c)&&s.n>1&&s.int<0.5&&s.min>0&&s.cv<0.5)}
/* Ana ölçü olmaya en son aday: oran/puan gibi toplanmayanlar ve süreler (asıl iş miktar ya da tutardır) */
/* Para sütunu: adedin ciroya yüzdesi anlamsızdır ("Adet / Ciro %0,1"); tersi, adet başına ciro okunur. Eklentideki OzMoney ile aynı. */
/* Düzey bildiren adlar (stok, bakiye): kalemler arasında toplanır ama günler boyunca toplanmaz. Aynı kalemin ya da hesabın tarih boyunca
   tekrar ettiği tabloda toplam kanıtı sayılmaz; her kalemin bir kez yazıldığı stok listesinde sayılır. */
const LEVEL_PREFIX=['stok','stock','mevcut','eldeki','envanter','inventory','bakiye','balance'];
const OZ_MONEY=['ciro','tutar','gelir','gider','maliyet','hasilat','bedel','kazanc','revenue','sales','amount','cost','turnover','income','spend','tl','try','usd','eur'];
const ozMoney=c=>['₺','$','€','£'].includes(c.unit)||tokens(c.name).some(t=>OZ_MONEY.includes(t));
const ozLate=c=>nonAdd(c)?2:tokens(c.name).some(t=>/^(sure|duration|dk|sn|dakika|saniye|min|sec)/.test(t)&&t!=='minimum')?1:0;
const ozWrap=c=>c&&c.type!=='number'?{...c,values:ozNumVals(c),type:'number'}:c;
/* Ana ölçüyü en iyi açıklayan kırılım: gruplar arası varyans payı */
function ozEta(d,m){
  const v=ozNumVals(m),g=new Map();let n=0,s=0,ss=0;
  for(let i=0;i<STATE.N;i++){const k=d.values[i],x=v[i];if(k===null||x===null)continue;n++;s+=x;ss+=x*x;let a=g.get(k);if(!a){a=[0,0];g.set(k,a)}a[0]++;a[1]+=x}
  if(n<3||g.size<2) return 0;
  const mean=s/n,tot=ss-n*mean*mean;if(tot<=0) return 0;
  let bet=0;for(const [c,sum] of g.values()) bet+=c*Math.pow(sum/c-mean,2);
  return bet/tot;
}
const OZ_CLOSED=new Set(['bitti','tamamlandi','tamam','kapandi','kapali','teslim edildi','iptal','iptal edildi','done','completed','complete','closed','cancelled','canceled','delivered','finished']);
/* Bozuk okunmuş ondalıklı sayı sütunu kırılım olamaz ("En büyük Sütun 12: 658895,69") */
const ozDecCat=c=>{if('_dc' in c) return c._dc;let n=0,k=0;for(const v of c.values){if(v===null)continue;n++;if(typeof v==='number'?!Number.isInteger(v):/^-?\d+[.,]\d+$/.test(String(v).trim()))k++}return c._dc=n>0&&k/n>.3};
function ozRoles(){
  const cols=STATE.columns,N=STATE.N,ov=OZ.ov,by=n=>n?STATE.byName.get(n)||null:null,notes=[];
  const nums=cols.filter(c=>c.type==='number'&&c.uniq>1);
  /* Her satırda aynı tutar (sabit kira, aidat, abonelik): tabloda başka sayı sütunu yoksa adı ölçü diyen sabit sütun raporun sayısıdır (eklentideki OzRoles ile aynı) */
  const flat=nums.length?[]:cols.filter(c=>c.type==='number'&&c.uniq===1&&!c.geo&&!c.na&&ozStats(c).sum!==0);
  const numCats=cols.filter(c=>c.type==='category'&&c.uniq>1&&c.uniq<=12&&ozNumVals(c));
  /* Çoğu satırda boş olan tarih (ölüm tarihi, iade tarihi) raporun dönemi olamaz */
  const dates=cols.filter(c=>c.type==='date'&&c.uniq>0&&c.missing<=N*0.5&&!hasPrefix(tokens(c.name),['dogum','birth','dob'])); /* doğum tarihi kişinin özelliğidir, olay ya da son hareket değil */
  const dimsAll=cols.filter(c=>ozIsDim(c)&&!c.source);
  /* Gerçek dosyalarda yalnız değerlere bakmak saçma eşleşmeler üretiyordu ("Old Rank, SF altında"). Başlıklar anlamlıysa adın da uyması istenir;
     başlıklar Sütun 1, Sütun 2 gibiyse eskisi gibi yalnız değerlere bakılır */
  const plain=cols.filter(c=>/^(sutun|column|col|alan|field|kolon) ?\d+$/.test(fold(c.name))).length>=cols.length*.5&&cols.length<=20,said=(c,l)=>plain||hasPrefix(tokens(c.name),l);
  const THR=['min','asgari','kritik','emniyet','esik','limit','guvenlik','alt','reorder','safety','threshold','siparis','sinir','hedef','maks','max'],QTY=['stok','adet','aded','miktar','mevcut','eldeki','qty','quant','stock','hand','envanter','koli','palet','sayi','count','birim'],PRC=['fiyat','price','maliyet','cost','birim','unit','deger','value'];
  const stocky=plain||cols.some(c=>tokens(c.name).length<=4&&hasPrefix(tokens(c.name),['stok','mevcut','envanter','bakiye','inventory','stock','balance','eldeki','kalan']))||/stok|stock|envanter|inventory|bakiye/.test(fold(STATE.fileName||''));
  const now=new Date(),today=Date.UTC(now.getFullYear(),now.getMonth(),now.getDate());
  const maxOf=c=>{let m=-Infinity;for(const v of c.values)if(v!==null&&v>m)m=v;return m};
  /* İleri tarih: değerlerin dörtte biri diğer tarihlerin (yoksa bugünün) ötesinde */
  const futShare=c=>{const o=dates.filter(d=>d!==c),ref=o.length?enBuyuk(o.map(maxOf)):today;let n=0,k=0;for(const v of c.values)if(v!==null){n++;if(v>ref)k++}return n?k/n:0};
  const expiry=('expiry' in ov)?by(ov.expiry):((STATE.tidy?[]:dates).filter(c=>futShare(c)>=0.25).sort((a,b)=>futShare(b)-futShare(a))[0]||null);
  /* Satırlar bu sütuna göre mi sıralı? Kayıt tablosu olay tarihiyle dizilir: başlangıç ve bitiş varsa sıralı olan seçilir (eklentideki OzSorted ile aynı) */
  const sorted=c=>{if('_so' in c)return c._so;let p=null,n=0,up=0,dn=0;for(const x of c.values){const v=c.type==='id'?Number(x):x;if(x===null||Number.isNaN(v))continue;if(p!==null){n++;if(v>=p)up++;if(v<=p)dn++}p=v}const r=n>=9?Math.max(up,dn)/n:0;return c._so=r>=0.98?r:0};
  const past=dates.filter(c=>c!==expiry&&c.uniq>1).sort((a,b)=>(sorted(b)-sorted(a))||(b.uniq-a.uniq));
  /* Dönemli anlık kayıt: az sayıda tarih, her tarihte aynı kalemler tekrar ediyor */
  let item=('item' in ov)?by(ov.item):null,series=null;
  /* Görüntüde her kalem bir günde en çok bir kez yazılır: farklı (gün, kalem) çifti satır sayısına yakındır. Satışta kalem gün içinde
     tekrar eder; fatura ve gün sayısı tuttuğu için satış dosyası durum listesi sanılıyordu (23 Aralık 2026, eklentideki OzSnap ile aynı) */
  const snap=(d,c)=>{const k=new Set();let n=0;for(let i=0;i<N;i++){const a=d.values[i],b=c.values[i];if(a===null||b===null)continue;n++;k.add(a+'|'+b)}return n>0&&k.size>=n*0.9};
  if(!('date' in ov)||ov.date){
    for(const d of (('date' in ov)?[by(ov.date)]:past)){
      if(!d||d.uniq<2||d.uniq>60||STATE.tidy||(!stocky&&!('date' in ov)&&ov.profile!=='stok')) continue;
      const per=N/d.uniq,c=item||dimsAll.find(x=>x.uniq>=10&&x.uniq>=per*0.8&&x.uniq<=per*1.25&&snap(d,x));
      if(c&&c.uniq>=per*0.8&&c.uniq<=per*1.25&&snap(d,c)){series=d;item=c;break}
    }
  }
  if(!item&&!('item' in ov)) item=dimsAll.filter(c=>c.uniq>=N*0.9&&N>=10).sort((a,b)=>b.uniq-a.uniq)[0]||null;
  const entity=!series&&!!item&&item.uniq>=N*0.9;
  /* Plan çifti: çok güçlü ilişki, toplamları yakın, biri belirgin daha yuvarlak */
  const meas=nums.filter(c=>!ozRate(c));
  let plan=null,actual=null;
  if(!('target' in ov)){
    for(let i=0;i<meas.length&&!plan;i++) for(let j=i+1;j<meas.length&&!plan;j++){
      const a=meas[i],b=meas[j],sa=ozStats(a),sb=ozStats(b);
      if(!sa.sum||sb.sum/sa.sum<0.6||sb.sum/sa.sum>1.6) continue;
      const r=ozCorrN(a,b);if(r===null||r<0.9) continue;
      if(sb.round-sa.round>=0.3){plan=b;actual=a}else if(sa.round-sb.round>=0.3){plan=a;actual=b}
    }
    /* Adı açıkça plan/hedef olan sütun, düz (her ay aynı) bir plan olsa da toplamı yakınsa plandır (eklentideki OzRoles ile aynı) */
    if(!plan){const pn=meas.find(c=>tokens(c.name).some(t=>/^(plan|hedef|butce|target|budget)/.test(t)));
      if(pn){const sp=ozStats(pn).sum,o=meas.filter(c=>c!==pn&&ozStats(c).sum>0&&sp/ozStats(c).sum>=0.6&&sp/ozStats(c).sum<=1.6).sort((a,b)=>Math.abs(ozStats(a).sum-sp)-Math.abs(ozStats(b).sum-sp))[0];if(o){plan=pn;actual=o}}}
  }else{plan=by(ov.target)}
  /* Çarpım: bir sütun diğer ikisinin çarpımı */
  let product=null;
  const pm=meas.filter(c=>c!==plan).slice(0,8);
  for(const c of pm){ if(product) break;
    for(let i=0;i<pm.length&&!product;i++) for(let j=i+1;j<pm.length&&!product;j++){
      const a=pm[i],b=pm[j];if(a===c||b===c) continue;
      let n=0,ok=0;const va=a.values,vb=b.values,vc=c.values;
      for(let k=0;k<N;k++){const x=va[k],y=vb[k],z=vc[k];if(x===null||y===null||z===null)continue;n++;if(Math.abs(z-x*y)<=Math.abs(z)*0.01+0.011)ok++}
      if(n>=5&&ok/n>=0.9){const qa=ozStats(a).int>=ozStats(b).int;product={value:c,qty:qa?a:b,price:qa?b:a}}
    }
  }
  /* Eşik: az farklı değerli bir sütun, bir ölçü onun altında kalabiliyor */
  let thr=null;
  if(!('minL' in ov)){
    /* Eşik tam sayıdır (en az stok, sınır adedi); kesirli az değerli sütun (birim fiyat gibi) eşik sayılmaz */
    const tc=[...nums.filter(c=>c.uniq<=12),...numCats].filter(c=>c!==plan&&!c.source&&said(c,THR)&&ozStats(c).min>=0&&ozStats(c).int>=0.95);
    for(const t of tc){ if(thr) break;
      for(const q of meas){ if(q===t||q===plan||ozStats(q).int<0.95) continue;
        const vq=q.values,vt=ozNumVals(t);let n=0,k=0;
        for(let i=0;i<N;i++){const x=vq[i],y=vt[i];if(x===null||y===null)continue;n++;if(x<y)k++}
        const mr=ozStats(q).mean/Math.max(1e-9,ozStats(t).mean);
        if(n>=10&&k/n>=0.02&&k/n<=0.7&&mr>=0.3&&mr<=50){thr={q,t};break}
      }
    }
  }
  const minL=('minL' in ov)?ozWrap(by(ov.minL)):(thr?ozWrap(thr.t):null);
  /* Olay günlüğü: her satır tekil kimlikli olsa da tarih, aralığındaki günlerin çoğunu kapsıyorsa
     (satış, işlem, gönderi kaydı) tarih olay tarihidir; kalem listesindeki son hareket tarihi seyrek dağılır */
  const cover=d=>{let a=Infinity,b=-Infinity;for(const v of d.values)if(v!==null){if(v<a)a=v;if(v>b)b=v}return b>a?d.uniq/((b-a)/DAY+1):0};
  const evLog=!series&&entity&&!expiry&&!!past[0]&&!('move' in ov)&&(cover(past[0])>=0.6||(sorted(past[0])&&item.type==='id'&&sorted(item))); /* sıra numarası ve tarihi birlikte artan tablo da olay günlüğüdür */
  /* Olay tarihi: kayıt tablosunda tarih bir özelliktir */
  let date=null,move=null;
  if('date' in ov) date=by(ov.date);
  else if(series) date=series;
  else if(past[0]){
    const d=past[0];
    if(entity&&!evLog&&(d.uniq/N>0.8||expiry||thr||product||past.length>=2)) move=d;
    else date=d;
  }
  if('move' in ov) move=by(ov.move);
  /* Veri türü */
  let profile=ov.profile||(series?'stok':(entity&&!evLog&&(thr||expiry||product)?'stok':(date?'zaman':'liste')));
  if(profile==='zaman'&&!date) profile='liste';
  /* Ana ölçü */
  const pool=meas.filter(c=>c!==plan&&c!==(minL&&minL.name&&by(minL.name))&&!c.geo);
  /* Toplanacağının kanıtı (26 Aralık 2026). Gerçek veride sayı sütunlarının çoğu ölçümdür (basınç, puan, yaş, ücret) ve toplanmaz;
     "toplanmayacağına dair kanıt yoksa topla" varsayımı dört dosyadan birinde yanlış sayı yazdırıyordu. Kanıt: adı ölçü ya da para diyor,
     ya da değerler tutar ve adet gibi dağılıyor: eksiye inmiyor, çoğu satırda küçük, birkaç satırda çok büyük (ortalama medyanın belirgin üstünde). */
  const shape=c=>{if('_sh' in c)return c._sh;const s=ozStats(c);let ok=false;
    if(s.n>=20&&s.min>=0&&s.cv>=0.6){const a=[];const st=Math.max(1,Math.floor(c.values.length/20000));for(let i=0;i<c.values.length;i+=st){const x=c.values[i];if(x!==null)a.push(x)}a.sort((x,y)=>x-y);
      const med=a.length?a[Math.floor(a.length/2)]:0;ok=s.mean>=Math.abs(med)*1.25&&s.mean>0}
    return c._sh=ok};
  /* Ad kanıtı: adı toplanan bir ölçü diyor (tutar, adet, ciro) ve oran, fiyat, puan demiyor */
  /* "count" öneki county ve country adlarını da tutar (ilçe kodu toplanmıştı, 26 Aralık 2026 yeni küme); yer ve dönem adı ölçü kanıtı değildir */
  const notMeasure=c=>tokens(c.name).some(t=>/^(county|counties|country|countries|counter)$/.test(t)||DIM_TOKENS.has(t));
  const namedRank=c=>(hasPrefix(tokens(c.name),MEASURE_PREFIX)||ozMoney(c))&&!nonAdd(c)&&!notMeasure(c);
  /* Düzey adı (stok, bakiye) tarihli tabloda aday sırasını yükseltir ama tek başına emin kılmaz: banka dökümünde bakiye her işlemde yazar,
     stok listesinde her kalem bir kez; ikisini satırlardan ayırmak güvenilir olmadı (gerçek banka dökümünde "bakiye 1,1 milyar") */
  const named=c=>namedRank(c)&&!(date&&profile!=='stok'&&hasPrefix(tokens(c.name),LEVEL_PREFIX));
  const rateNamed=c=>hasPrefix(tokens(c.name),NONADD_PREFIX)||hasPrefix(tokens(c.name),MEAN_NOSUM)||tokens(c.name).some(t=>NONADD_TOK.has(t));
  /* Değer kanıtı tek başına zayıftır (rüzgâr hamlesi de sağa çarpıktır): yalnız dosyada böyle dağılan tek sütun varsa sayılır.
     Çoğu satırda ayrı değer alan büyük tam sayı numaradır (hastane numarası), kanıt sayılmaz. */
  const shapeOk=c=>!c.na&&shape(c)&&!notMeasure(c)&&!(ozStats(c).int>=0.95&&c.uniq>ozStats(c).n*0.5);
  const evid=c=>!c.na&&(named(c)||shapeOk(c));
  let main=('main' in ov)?by(ov.main):null,qty=null,value=null,price=null;
  /* Kullanıcı "sayı yok, kayıtları say" dediyse (ov.main boş) otomatik seçime dönülmez */
  if(!main&&!('main' in ov&&ov.main===null)){
    if(product) main=product.value;
    else if(profile==='stok'&&thr) main=thr.q;
    else{
      const cand=profile==='stok'?pool.filter(c=>ozStats(c).int>=0.95):pool;
      main=(cand.length?cand:pool).slice().sort((a,b)=>(ozLate(a)-ozLate(b))||((namedRank(b)?2:shapeOk(b)?1:0)-(namedRank(a)?2:shapeOk(a)?1:0))||Math.abs(ozStats(b).sum)-Math.abs(ozStats(a).sum))[0]||nums.find(c=>!c.geo)||flat.find(named)||null;
    }
  }
  if(profile==='stok'){
    qty=('qty' in ov)?by(ov.qty):(product?product.qty:(thr?thr.q:main));
    value=('value' in ov)?by(ov.value):(product?product.value:null);
    price=('price' in ov)?by(ov.price):(product?product.price:null);
    if(!('price' in ov)&&!product&&!value&&qty&&ozStats(qty).int>=0.95){
      price=pool.filter(c=>said(qty,QTY)&&said(c,PRC)&&c!==qty&&c!==(thr&&thr.t)&&ozStats(c).min>0&&ozStats(c).int<0.5&&!ozRate(c))[0]||null;
      if(price) notes.push(tt(`${qty.name} tam sayı, ${price.name} kesirli: ${price.name} birim değer sayıldı (değer = ${qty.name} × ${price.name}).`,`${qty.name} is whole numbers and ${price.name} has decimals: ${price.name} was read as unit value (value = ${qty.name} × ${price.name}).`));
    }
    if(value) main=value;
  }
  /* Bu tabloda, kullanıcının daha önce (başka tabloda ya da dosyada) ana sayı seçtiği adı taşıyan sütun varsa o alınır, sorulmaz */
  let knownAgg=null;
  if(!('main' in ov)&&profile!=='stok'&&!STATE.tidy&&!STATE.ind&&typeof ozColMem==='function'){
    const km=ozColMem(),has=c=>km[fold(c.name)];
    const pk=main&&has(main)?main:pool.filter(has).sort((a,b)=>Math.abs(ozStats(b).sum)-Math.abs(ozStats(a).sum))[0];
    if(pk){main=pk;knownAgg=has(pk)}
  }
  const target=main&&plan&&(actual===main||('target' in ov))?plan:null;
  let agg=('agg' in ov)?ov.agg:knownAgg||(main?(ozMeanLike(main)?'mean':'sum'):'count');
  /* Alt oran: küçük bir sayım ana ölçüyle birlikte artıyorsa (hata / işlem gibi) */
  const ratios=[];
  /* Para tutarı kuruşlu olur; tam sayı koşulu yalnız iki sayımın oranında aranır. Birim fiyat sütunu varsa kartı zaten var. */
  if(main&&agg==='sum'&&(ozStats(main).int>=0.95||(ozMoney(main)&&!price))){
    for(const a of pool){ if(a===main||ratios.length) continue;
      const s=ozStats(a);if(s.int<0.95||nonAdd(a)||!ozStats(main).sum) continue;
      const f=s.sum/ozStats(main).sum,r=ozCorrN(a,main),mag=ozStats(main).mean/Math.max(1e-9,s.mean);
      if(ozStats(main).int<0.95&&ozMoney(a)) continue;
      if(f>0&&f<0.3&&mag<=1000&&r!==null&&r>=0.3) ratios.push(ozMoney(main)&&!ozMoney(a)?{l:`${main.name} / ${a.name}`,num:main,den:a,pct:0,sm:a}:{l:`${a.name} / ${main.name}`,num:a,den:main,pct:1,sm:a});
    }
  }
  /* Kırılımlar: ana ölçüyü en iyi açıklayanlar önce */
  let dims=dimsAll.filter(c=>c!==item&&!(STATE.cur&&c.name===STATE.cur.name)&&c.uniq>=2&&c.uniq<=200&&c.type!=='id'&&c!==(minL&&by(minL.name))&&!ozDecCat(c));
  /* Alt kırılım sona: değeri başka bir kırılımı belirleyen (her ürün kodu tek kategoride, her mağaza tek bölgede) ve ondan
     çok değerli sütun, üst kırılımın arkasına gider. Yönetici önce bölge ve kategoriyle düşünür. Eklentideki OzDet ile aynı. */
  const kf=(c,i)=>{const v=c.values[i];if(v===null||v===undefined||v==='')return null;const k=fold(c.type==='date'?fmtDate(v):String(v)).trim();return k||null};
  const det=(c,p)=>{const m=new Map();for(let i=0;i<N;i++){const a=kf(c,i),b=kf(p,i);if(a===null||b===null)continue;const o=m.get(a);if(o===undefined)m.set(a,b);else if(o!==b)return false}return m.size>0};
  const kid=new Set(dims.filter(c=>dims.some(p=>p!==c&&p.uniq<c.uniq&&det(c,p))));
  if(main){const e=new Map(dims.map(d=>[d,ozEta(d,main)-(d.uniq>50?0.5:d.uniq>20?0.1:0)-(ozNumVals(d)?1:0)-(kid.has(d)?1000:0)]));dims.sort((a,b)=>e.get(b)-e.get(a))}
  else dims.sort((a,b)=>(kid.has(a)-kid.has(b))||(a.uniq-b.uniq));
  if('dims' in ov) dims=ov.dims.map(by).filter(Boolean);
  const used=new Set([main,target,qty,value,minL&&by(minL.name),...ratios.map(q=>q.sm||q.num)].filter(Boolean));
  /* Birim fiyat (değer = miktar × birim) toplanmaz, ortalaması alınır */
  /* Kullanıcı "hiçbiri, yalnız kayıtları say" dediyse (ov.main boş) sayı sütunları yan kart olarak da toplanmaz (eklentideki oForceCount) */
  const noNum=('main' in ov)&&ov.main===null;
  /* Yan kartlar: adı toplanan ölçü demeyen sütunun toplamı yazılmaz, ortalaması yazılır (ortalama her sütun için doğru bir cümledir);
     koordinat ve çoğu satırda ayrı değer alan numara benzeri tam sayı hiç gösterilmez */
  const idLike=c=>!named(c)&&!nonAdd(c)&&!ozRate(c)&&ozStats(c).int>=0.95&&ozStats(c).n>=20&&c.uniq>ozStats(c).n*0.9&&!shape(c); /* neredeyse her satırda ayrı değer; dakika cinsinden süreler %50'yi geçer, numara değildir */
  const extra=noNum?[]:nums.filter(c=>!used.has(c)&&c!==plan&&!c.geo&&!idLike(c)).sort((a,b)=>(ozRate(a)||nonAdd(a)?1:0)-(ozRate(b)||nonAdd(b)?1:0)||Math.abs(ozStats(b).sum)-Math.abs(ozStats(a).sum)).slice(0,2).map(c=>({...c,agg:ozMeanLike(c)||(product&&c===product.price)||!(named(c)||(product&&(c===product.qty||c===product.value))||(STATE.aggOverride&&STATE.aggOverride[c.name]==='sum'))?'mean':'sum'}));
  if(plan&&target) notes.push(tt(`${target.name}, ${main.name} ile çok yakın ilerliyor ve daha yuvarlak sayılardan oluşuyor; plan ya da hedef olarak okundu.`,`${target.name} moves very closely with ${main.name} and uses rounder numbers; it was read as plan or target.`));
  if(product) notes.push(tt(`${product.value.name} = ${product.qty.name} × ${product.price.name} ilişkisi bulundu.`,`Found the relation ${product.value.name} = ${product.qty.name} × ${product.price.name}.`));
  /* Kapanmış işler (Bitti, Teslim edildi, İptal) geciken ya da yaklaşan sayılmaz */
  let closed=null;
  if(expiry||move){const cc=cols.find(c=>c.type==='category'&&c.uniq>=2&&c.uniq<=12&&[...c.counts.keys()].some(v=>OZ_CLOSED.has(fold(v))));
    if(cc){const vals=[...cc.counts.keys()].filter(v=>OZ_CLOSED.has(fold(v)));if(vals.length<cc.uniq){closed={col:cc,vals};notes.push(tt(`${cc.name} sütununda ${vals.join(', ')} yazan satırlar geciken ya da yaklaşan sayılmadı.`,`Rows with ${vals.join(', ')} in ${cc.name} were not counted as late or upcoming.`))}}}
  if(minL) notes.push(tt(`${(thr?thr.q:qty||main).name}, ${minL.name} ile karşılaştırıldı (eşik gibi duruyor).`,`${(thr?thr.q:qty||main).name} was compared with ${minL.name} (it looks like a threshold).`));
  if(expiry) notes.push(tt(`${expiry.name} ileriye uzanan bir tarih; yaklaşan ve geçen tarihler sayıldı.`,`${expiry.name} reaches into the future; upcoming and passed dates were counted.`));
  if(ratios[0]&&!ratios[0].pct) notes.push(tt(`${ratios[0].sm.name} başına ${main.name} gösterildi.`,`${main.name} per ${ratios[0].sm.name} is shown.`));
  else if(ratios[0]) notes.push(tt(`${ratios[0].num.name}, ${main.name} ile birlikte artıyor; oranı gösterildi.`,`${ratios[0].num.name} rises together with ${main.name}; their ratio is shown.`));
  /* Ana sayıdan emin miyiz? (25 Aralık 2026) Eminse özet kurulur ve "doğru mu?" diye sorulur; değilse özet kurulmadan önce sorulur.
     Emin olmak için ya ad açıkça ölçü demeli ya da değer kanıt vermeli (çarpım, plan çifti, para birimi). Tam sayı, adı bir şey
     söylemiyorsa numara da olabilir (oda, dolap, raf); birden çok aday varsa hangisinin rapor sayısı olduğunu dosya söylemez. */
  let conf={ok:true};
  /* Stok profili de sınanır: eşik ilişkisi değerden bulunduğunda (bir kod sütunu başka bir kodun "altında kalıyor") ana sayı kanıtsız kalabiliyordu */
  if(!('main' in ov)&&!STATE.tidy&&!STATE.ind&&(profile!=='stok'||(!series&&!product&&!named(main||{name:''})))&&main&&!knownAgg){
    const others=nums.filter(c=>c!==main&&c!==plan&&!nonAdd(c)&&!ozRate(c)&&!c.geo);
    let why=null;
    /* Emin olmak için kanıt gerekir. Toplam için: ad ölçü diyor, çarpım ya da plan çifti var, ya da değerler tutar gibi dağılıyor.
       Ortalama için: ad oran, fiyat ya da puan diyor. Kanıt yoksa sayı yazılmaz; özet kayıt sayısıyla açılır ve seçenekler üstte durur. */
    /* Tek aday: adı oran, fiyat ya da yaş diyenler dışında dosyada başka sayı sütunu yok ve bu sütun tutar gibi dağılıyor */
    const alone=!nums.some(c=>c!==main&&c!==plan&&!c.geo&&!c.na&&!rateNamed(c)&&!tokens(c.name).some(t=>t==='yas'||t==='age')&&!idLike(c));
    /* Tek sayı sütunu tam sayıysa bile kanıt sayılmaz: oda numarası da tabloda tek sayı sütunudur (test/soru.js) */
    const planNamed=plan&&tokens(plan.name).some(t=>/^(plan|hedef|butce|target|budget)/.test(t));
    const onlyShape=shapeOk(main)&&pool.filter(shapeOk).length===1;
    /* Düz zaman serisi: her dönemde tek satır var (yılda bir yolcu sayısı, ayda bir teklif sayısı). Dönemin değeri satırın kendisidir;
       toplam da ortalama da aynı sayıyı verir, hangi sütun seçilirse seçilsin cümle doğrudur. */
    /* Yalnız salt sayı tablosunda: kırılım sütunu olan tabloda (çağrı kaydı, anket) dönem başına tek satır rastlantıdır ve seçilen sütun
       numara olabilir (dahili numarası, yanıtlayan sırası). Art arda giden sıra numarası da seri değildir. */
    const series1=(()=>{if(profile!=='zaman'||!date||main.na||notMeasure(main)||idLike(main)) return false;
      if(cols.some(c=>(c.type==='category'||c.type==='text')&&c.uniq>1)) return false;
      {const st=ozStats(main);if(st.int>=0.95&&main.uniq===st.n&&st.max-st.min+1===st.n) return false}let a=Infinity,b=-Infinity,n=0;for(const x of date.values)if(x!==null){n++;if(x<a)a=x;if(x>b)b=x}
      if(n<8||n<N*0.98) return false;const g=autoGrain(a,b,date),ps=new Set();for(const x of date.values)if(x!==null)ps.add(periodStart(x,g));return ps.size===n})();
    const by=agg!=='sum'?(rateNamed(main)?'rate':series1?'series':null):main.na?null:named(main)?'named':(product&&product.value===main)?'product':(plan&&actual===main&&(planNamed||shapeOk(main)))?'plan':(alone&&shapeOk(main))?'single':series1?'series':null;
    /* Değerin dağılımı tek başına kanıt sayılmaz: 98 gerçek dosyada rüzgâr hamlesi, baryum oranı ve fırtına çapı da "çoğu küçük, birkaçı büyük"
       dağılıyordu. Dağılım yalnız adayların sırasını belirler (onlyShape); karar ad, çarpım ya da plan ilişkisinden gelir. */
    const sure=!!by;OZ.confBy=by;
    /* Her dönemde tek satır varsa "ortalaması" demek yanıltır: dönemin değeri odur */
    if(by==='series'&&!('agg' in ov)) agg='sum';
    if(main.unsure) why='unsure';
    else if(!sure) why=main.na?'meas':(agg==='mean'?'meas':(ozStats(main).int>=0.95?'int':(others.length?'many':(N<30?'small':'meas'))));
    /* Süre: toplanır mı (duruş süresi) ortalaması mı alınır (bekleme süresi), sayı söylemez */
    if(!why&&ozLate(main)===1&&agg==='sum'&&!product) why='sure';
    if(why){
      /* Adaylar: adı ölçü diyen, sonra tutar gibi dağılan, sonra ötekiler; numara benzeri tam sayılar ve koordinat aday olmaz */
      const rk=c=>namedRank(c)?3:shapeOk(c)?2:idLike(c)?-1:nonAdd(c)?0:1;
      const rest=nums.filter(c=>c!==main&&!c.geo).sort((a,b)=>rk(b)-rk(a)||Math.abs(ozStats(b).sum)-Math.abs(ozStats(a).sum));
      conf={ok:false,why,cands:[main,...rest].slice(0,5)};
    }
  }
  return {profile,date,expiry,move,target,minL,maxL:null,price,qty,value,main,agg,low:false,item,closed,dims:dims.slice(0,4),series:!!series,second:extra[0]||null,extra,ratios,notes,entity,conf,known:!!knownAgg};
}
function ozCorrN(a,b){return pearson(ozNumVals(a),ozNumVals(b)).r}

/* ---------- Ortak hesaplar ---------- */
const ozNum=v=>v===null||v===undefined||Number.isNaN(v)?null:v;
function ozRowVal(R){
  /* Stokta satır değeri: değer sütunu, yoksa miktar × birim fiyat */
  if(R.value) return i=>R.value.values[i];
  if(R.qty&&R.price) return i=>{const q=R.qty.values[i],p=R.price.values[i];return q===null||p===null?null:q*p};
  if(R.qty) return i=>R.qty.values[i];
  return ()=>null;
}
function ozAgg(mask,fn,agg){
  const a=newAcc();
  for(let i=0;i<STATE.N;i++) if(mask[i]) addAcc(a,fn(i),agg);
  return finish(a,agg);
}
function ozGroup(mask,keyFn,fn,agg){
  const m=new Map();
  for(let i=0;i<STATE.N;i++){
    if(!mask[i]) continue;
    const k=keyFn(i);if(k===null||k===undefined||k==='') continue;
    let a=m.get(k);if(!a){a=newAcc();m.set(k,a)}
    addAcc(a,fn(i),agg);
  }
  return m;
}
const ozCount=m=>{let n=0;for(let i=0;i<m.length;i++)n+=m[i]?1:0;return n};
const ozAnd=(mask,pred)=>{const m=new Uint8Array(STATE.N);for(let i=0;i<STATE.N;i++) m[i]=mask[i]&&pred(i)?1:0;return m};
const ozPct=(a,b)=>a===null||b===null||!b?null:a/b-1;
/* Birbirine yakın milyonlar tek ondalıkla aynı yazılıyordu (1.028.137 "1 Mn", üç ayrı ay "1,3 Mn"; OTO-06). Aynı grafikte farklı
   değerler aynı yazıya düşüyorsa özetin bütün milyonları iki ondalıkla yazılır; kart, cümle ve grafik aynı kalır. */
function ozHane(vals){const v=[...new Set(vals.filter(x=>typeof x==='number'&&Math.abs(x)>=1e6))].slice(-13);return new Set(v.map(x=>fmtCompact(x,null))).size<v.length?2:1}
function ozFmt(v,col){return v===null||v===undefined?'—':fmtCompact(v,col,OZ.hane)}
function ozPctTxt(v){if(v===null||v===undefined||!isFinite(v))return '—';const t=new Intl.NumberFormat(I18N_LOC(),{maximumFractionDigits:1}).format(v*100);return LANG==='en'?t+'%':'%'+t}
function ozSignPct(v){if(v===null||v===undefined||!isFinite(v))return '—';const t=new Intl.NumberFormat(I18N_LOC(),{maximumFractionDigits:1}).format(Math.abs(v)*100);return (v>=0?'+':'−')+(LANG==='en'?t+'%':'%'+t)}
function ozSignVal(v,col){if(v===null||!isFinite(v))return '—';return (v>0?'+':v<0?'−':'')+fmtCompact(Math.abs(v),col,OZ.hane)}
/* İyi mi: artış iyiyse pozitif değişim iyi */
/* Değişimin iyi mi kötü mü olduğu değerlerden bilinemez: hep nötr */
const ozGood=()=>'notr';
function ozKey(R){
  /* "Ne değişti" için kırılım: iki küçük kırılım varsa birlikte */
  const d=R.dims.filter(c=>c.uniq<=30);
  if(d.length>=2&&d[0].uniq*d[1].uniq<=60) return {cols:[d[0],d[1]],fn:i=>{const a=d[0].values[i],b=d[1].values[i];return a===null||b===null?null:a+' · '+b}};
  if(d.length) return {cols:[d[0]],fn:i=>d[0].values[i]};
  return null;
}

/* ---------- Model: hareket verisi ---------- */
/* Aykırı satır notu (eklentide B4 hücresi): hangi değer hesaba katılmadı */
function ozOutNote(){const ex=(STATE.outList||[]).slice(0,2).map(o=>`${o.name} ${fmtNum(o.v)}`).join(', ');
  return tt(`${STATE.outDropped} aykırı satır hesaba katılmadı (${ex}). Katmak için: Veriyi düzelt > Veri kontrolü.`,`${STATE.outDropped} outlier rows were left out (${ex}). To include them: Fix data > Data check.`)}
function ozModelZaman(R,mask){
  const M=R.main,agg=R.agg,fn=M?i=>M.values[i]:()=>1,mcol=M,name=M?M.name:tt('Kayıt sayısı','Record count');
  const out={kind:'zaman',cards:[],alerts:[],notes:[]};
  const dc=R.date;
  const r=maskedRange(mask,dc);if(!r) return null;
  const span=(r.max-r.min)/DAY;
  const gf=grainFloor(dc),g=gf&&!(gf==='month'&&span>3000)?gf:span<=45?'day':span<=120?'week':span<=3000?'month':'quarter';
  let ps=[];for(let t=periodStart(r.min,g);t<=r.max;t=periodNext(t,g)) ps.push(t);
  const keyOf=i=>{const v=dc.values[i];return v===null?null:periodStart(v,g)};
  const byP=ozGroup(mask,keyOf,fn,agg),byT=R.target?ozGroup(mask,keyOf,i=>R.target.values[i],'sum'):null;
  /* Rapordan çevrilen tabloda hiç yazmayan dönem sıfır değil, yoktur */
  if(STATE.tidy){const all=new Set(dc.values.map(v=>v===null?null:periodStart(v,g)));ps=ps.filter(p=>all.has(p))}
  const val=p=>{const a=byP.get(p);return a?finish(a,agg):(agg==='sum'||agg==='count'?0:null)};
  const tval=p=>{if(!byT)return null;const a=byT.get(p);return a?finish(a,'sum'):null};
  /* Son dönem eksikse kıyas bir önceki tam dönemden */
  let end=ps.length-1;const tol={day:0,week:1,month:3,quarter:7,year:14}[g];
  /* Aylık veri ayın ilk gününe yazılmışsa son ay eksik sayılmaz */
  let stamped=false;
  if(STATE.tidy) stamped=true;
  else if(g==='month'||g==='quarter'||g==='year'){stamped=true;for(let i=0;i<STATE.N&&stamped;i++){const v=dc.values[i];if(mask[i]&&v!==null&&new Date(v).getUTCDate()!==1)stamped=false}}
  /* Haftada eksik gün takvimden değil alışkanlıktan sayılır: pazarı hep dolu olan veride pazar eksikse hafta yarımdır (6 gün 7 günle
     karşılaştırılıp artış düşüş gibi yazılıyordu, 23 Aralık 2026); hafta sonu hiç çalışılmıyorsa cuma biten hafta tamdır. Eklentideki OzWeekGap ile aynı */
  const weekGap=()=>{const days=new Set();for(let i=0;i<STATE.N;i++)if(mask[i]&&dc.values[i]!==null)days.add(Math.floor(dc.values[i]/DAY));
    const seen=Array(7).fill(0),all=Array(7).fill(0);for(let d=Math.floor(r.min/DAY);d<ps[end]/DAY;d++){all[d%7]++;if(days.has(d))seen[d%7]++}
    const act=seen.map((n,k)=>all[k]>=3&&n>=all[k]*0.7);if(!act.some(Boolean))return null;
    let k=0;for(let d=Math.floor(r.max/DAY)+1;d<periodNext(ps[end],g)/DAY;d++)if(act[d%7])k++;return k};
  const wg=g==='week'&&!stamped&&end>0?weekGap():null;
  if(g!=='day'&&!stamped&&end>0&&(wg===null?(periodNext(ps[end],g)-DAY-r.max)/DAY>tol:wg>0)){out.notes.push(tt(`${periodLabel(ps[end],g)} henüz tamamlanmadığı için özet ${periodLabel(ps[end-1],g)} üzerinden.`,`${periodLabel(ps[end],g)} is not complete yet, so the summary uses ${periodLabel(ps[end-1],g)}.`));end--}
  /* Sondaki dönemlerde ana ölçü hiç yazılmamışsa (yalnız tarih girilmiş) özet değer olan son dönemden */
  if(M){const has=new Set();for(let i=0;i<STATE.N;i++)if(mask[i]&&M.values[i]!==null)has.add(keyOf(i));let e=end;while(e>0&&!has.has(ps[e]))e--;
    if(e<end&&has.has(ps[e])){out.notes.push(tt(`${periodLabel(ps[end],g)} için ${name} yazılmamış; özet ${periodLabel(ps[e],g)} üzerinden.`,`No ${name} is given for ${periodLabel(ps[end],g)}; the summary uses ${periodLabel(ps[e],g)}.`));end=e}}
  const cur=ps[end];
  /* Geçen yılın aynı dönemi tarihten bulunur: arada olmayan dönemler sırayı kaydırmaz */
  const cd0=new Date(cur),lagI=g==='month'||g==='quarter'?ps.indexOf(Date.UTC(cd0.getUTCFullYear()-1,cd0.getUTCMonth(),1)):g==='week'&&end>=52?end-52:-1;
  let cmpIdx=lagI>=0?lagI:end-1,cmpWord=lagI>=0?tt('geçen yılın aynı dönemine','the same period last year'):(LANG==='en'?{day:'the previous day',week:'the previous week',month:'the previous month',quarter:'the previous quarter',year:'the previous year'}:{day:'önceki güne',week:'önceki haftaya',month:'önceki aya',quarter:'önceki çeyreğe',year:'önceki yıla'})[g];
  const vs=w=>tt(cap(w)+' göre ','vs '+w+' ');
  if(cmpIdx<0){cmpIdx=null}
  const prev=cmpIdx===null?null:ps[cmpIdx];
  const vNow=val(cur),vPrev=prev===null?null:val(prev),ch=ozPct(vNow,vPrev);
  const cnt=p=>{let n=0;for(let i=0;i<STATE.N;i++)if(mask[i]&&keyOf(i)===p&&(!M||M.values[i]!==null))n++;return n};
  const nCurEarly=cnt(cur),nPrvEarly=prev===null?0:cnt(prev);
  /* Bu değişim verinin kendi olağan oynamasından büyük mü? (25 Aralık 2026)
     Sabit bir satır eşiği yok: aynı 13 satır bir veride yeter, başkasında gürültüdür. Yeterli dönem varsa oynama dönemlerden
     ölçülür (değişimlerin kendi ortancasından sapması: düzenli büyüyen seri "oynak" sayılmaz). Dönem azsa satırlardan ölçülür:
     az ve dağınık satırın toplamı kendiliğinden oynar. Satırı zaten özet olan tabloda (ayın ilk gününe yazılmış) satırdan ölçülmez. */
  const sig=(()=>{
    if(ch===null||!isFinite(ch)||prev===null) return null;
    const idx=ps.indexOf(cur),sv=ps.slice(0,idx+1).map(val),rs=[];
    for(let k=1;k<sv.length-1;k++){const a=sv[k-1],b=sv[k];if(a&&b!==null&&isFinite(b/a))rs.push(b/a-1)}
    const med=a=>{const t=[...a].sort((x,y)=>x-y),h=t.length>>1;return t.length%2?t[h]:(t[h-1]+t[h])/2};
    let per=null;if(rs.length>=4){const m=med(rs);per=1.4826*med(rs.map(x=>Math.abs(x-m)))}
    let row=null;
    if(!stamped&&!STATE.tidy&&nCurEarly&&nPrvEarly){
      let n=0,sm=0,ss=0;for(let i=0;i<STATE.N;i++){if(!mask[i])continue;const k=keyOf(i);if(k!==cur&&k!==prev)continue;const x=M?M.values[i]:1;if(x===null)continue;n++;sm+=x;ss+=x*x}
      if(n>=2){const mean=sm/n,cv2=mean?Math.max(0,(ss/n-mean*mean))/(mean*mean):0;row=Math.sqrt((agg==='mean'?cv2:1+cv2)*(1/nCurEarly+1/nPrvEarly))}
    }
    if(per===null&&row===null) return null;
    /* Yeterli dönem varsa oynama dönemlerden ölçülür (doğrudan ölçüm); yoksa satırlardan kestirilir. "Az kayıt" kararı her zaman satırdan. */
    return {by:per!==null?'donem':'satir',band:per!==null?per:row,row,per,n:rs.length};
  })();
  /* az: kıyas kurulmaz; sakin: değişim olağan aralıkta, yüzde başlığa çıkmaz */
  const thin=!!sig&&sig.row!==null&&sig.row>=0.5&&Math.abs(ch)<=2*sig.row,calm=!!sig&&!thin&&sig.band>0&&Math.abs(ch)<=sig.band;
  out.sig=sig?{...sig,thin,calm,ch}:null;
  /* Plan sütunu yoksa kullanıcının bu dönem için elle girdiği hedef (yalnız toplanan ölçüde) */
  const manOk=!R.target&&!!M&&agg==='sum',manT=manOk?ozManGet(cur):null,tNow=R.target?tval(cur):manT;
  const tName=R.target?R.target.name:tt('Hedef','Target');
  const mCur=ozAnd(mask,i=>keyOf(i)===cur),mPrv=prev===null?null:ozAnd(mask,i=>keyOf(i)===prev),nCur=ozCount(mCur),nPrv=mPrv?ozCount(mPrv):0;
  out.manOk=manOk;out.manT=manT;out.cur=cur;out.headV=vNow;out.headCol=mcol;
  /* Hafta, başladığı günle değil hafta olarak okunur (Excel sayfasıyla aynı) */
  const pl=p=>g==='week'?tt(periodLabel(p,g)+' haftası','week of '+periodLabel(p,g)):periodLabel(p,g);
  out.period=pl(cur);out.grain=g;out.cmpWord=cmpWord;out.cmpLabel=prev===null?null:pl(prev);
  out.series=ps.slice(0,end+1).map(p=>({p,label:periodLabel(p,g),v:val(p),t:tval(p)}));
  OZ.hane=ozHane(out.series.map(x=>x.v));
  const aggWord=agg==='mean'?tt('ortalaması','average'):'';
  out.lead=[[tt(`${out.period}: ${name}${aggWord?' '+aggWord:''} `,`${name}${aggWord?' '+aggWord:''} in ${out.period}: `)],{v:ozFmt(vNow,mcol),strong:1},[ch===null?'. ':', ']];
  if(thin){out.lead[out.lead.length-1]=['. '];out.lead.push([tt(`${out.period} döneminde ${fmtInt(nCurEarly)}, ${out.cmpLabel} döneminde ${fmtInt(nPrvEarly)} kayıt var; karşılaştırma için az. `,`There are ${fmtInt(nCurEarly)} records in ${out.period} and ${fmtInt(nPrvEarly)} in ${out.cmpLabel}; too few to compare. `)])}
  else   if(ch!==null){const yon=ch>0?tt('yüksek','up'):ch<0?tt('düşük','down'):tt('aynı','level'),oran=ozSignPct(Math.abs(ch)).replace(/^\+/,''),c=calm?'notr':ozGood(ch,R.low);
    if(LANG==='en') out.lead.push({v:ch?`${yon} ${oran}`:yon,cls:c,strong:1},[` vs ${cmpWord}. `]);
    else out.lead.push([`${cmpWord} göre `],{v:ch?`${oran} ${yon}`:yon,cls:c,strong:1},['. ']);}
  if(calm) out.lead.push([tt(`Bu, verinin olağan oynaması içinde (dönemden döneme ±${ozPctTxt(sig.band)}${sig.by==='satir'?', dönem başına kayıt az':''}). `,`This is within the data's usual swing (±${ozPctTxt(sig.band)} from period to period${sig.by==='satir'?', few records per period':''}). `)]);
  if(tNow&&R.target) out.lead.push([`${name} / ${R.target.name}${tt(' ',': ')}`],{v:ozPctTxt(vNow/tNow),strong:1},['. ']);
  else if(tNow) out.lead.push([tt(`Hedef ${ozFmt(tNow,mcol)}; ulaşılan `,`Target ${ozFmt(tNow,mcol)}; reached `)],{v:ozPctTxt(vNow/tNow),strong:1},[vNow<tNow?tt(`, kalan ${ozFmt(tNow-vNow,mcol)}. `,`, ${ozFmt(tNow-vNow,mcol)} to go. `):tt(', hedef aşıldı. ',', target exceeded. ')]);
  /* Kartlar */
  const spark=out.series.slice(-12).map(x=>x.v);
  const aggW=agg==='mean'?tt('ortalaması','Average'):tt('toplamı','Sum'),rowsIn=(n,p)=>tt(`${p} dönemindeki ${fmtInt(n)} satırın`,`over ${fmtInt(n)} rows in ${p}`);
  const calcMain=M?[tt(`${rowsIn(nCur,out.period)} ${name} ${aggW}: ${ozFmt(vNow,mcol)}.`,`${aggW} of ${name} ${rowsIn(nCur,out.period)}: ${ozFmt(vNow,mcol)}.`)]:[tt(`${out.period} döneminde ${fmtInt(nCur)} satır var.`,`${fmtInt(nCur)} rows in ${out.period}.`)];
  if(prev!==null) calcMain.push(tt(`Kıyas: ${out.cmpLabel} dönemindeki ${fmtInt(nPrv)} satır, ${ozFmt(vPrev,mcol)}. Değişim = ${ozFmt(vNow,mcol)} ÷ ${ozFmt(vPrev,mcol)} − 1 = ${ozSignPct(ch)}.`,`Comparison: ${fmtInt(nPrv)} rows in ${out.cmpLabel}, ${ozFmt(vPrev,mcol)}. Change = ${ozFmt(vNow,mcol)} ÷ ${ozFmt(vPrev,mcol)} − 1 = ${ozSignPct(ch)}.`));
  out.cards.push({l:cap(name),w:out.period,v:ozFmt(vNow,mcol),d:ch===null||thin?null:[vs(cmpWord),ozSignPct(ch),calm?'notr':ozGood(ch,R.low)],spark,rows:mCur,calc:calcMain,cols:[M,R.target],sort:M});
  (R.ratios||[]).forEach(q=>{
    const gn=ozGroup(mask,keyOf,i=>q.num.values[i],'sum'),gd=ozGroup(mask,keyOf,i=>q.den.values[i],'sum');
    const rv=p=>{const a=gn.get(p),b=gd.get(p),x=a?finish(a,'sum'):null,y=b?finish(b,'sum'):null;return x===null||!y?null:x/y};
    const a=rv(cur),b=prev===null?null:rv(prev),fm=v=>q.pct?ozPctTxt(v):ozFmt(v,null);
    const sn=ozAgg(mCur,i=>q.num.values[i],'sum'),sd=ozAgg(mCur,i=>q.den.values[i],'sum');
    out.cards.push({l:q.l,w:out.period,v:fm(a),d:a!==null&&b!==null?[vs(cmpWord),q.pct?ozSignPts(a-b):ozSignPct(ozPct(a,b)),ozGood(a-b,q.low)]:null,spark:out.series.slice(-12).map(x=>rv(x.p)),
      rows:mCur,cols:[q.num,q.den],sort:q.den,calc:[tt(`${rowsIn(nCur,out.period)} ${q.num.name} toplamı ÷ ${q.den.name} toplamı = ${ozFmt(sn,q.num)} ÷ ${ozFmt(sd,q.den)} = ${fm(a)}.`,`Sum of ${q.num.name} ÷ sum of ${q.den.name} ${rowsIn(nCur,out.period)} = ${ozFmt(sn,q.num)} ÷ ${ozFmt(sd,q.den)} = ${fm(a)}.`)]});
    if(a!==null) out.lead.push([q.l+tt(' ',': ')],{v:fm(a),strong:1,cls:b!==null?ozGood(a-b,q.low):null},['. ']);
    q.cur=a;q.prev=b;q.fm=fm;
  });
  /* Elle hedef kartı en sonda (Excel'deki gibi) */
  const manCards=[];
  if(tNow){
    const tc=R.target?[tt(`${rowsIn(nCur,out.period)} ${name} toplamı ÷ ${tName} toplamı = ${ozFmt(vNow,mcol)} ÷ ${ozFmt(tNow,mcol)} = ${ozPctTxt(vNow/tNow)}.`,`Sum of ${name} ÷ sum of ${tName} ${rowsIn(nCur,out.period)} = ${ozFmt(vNow,mcol)} ÷ ${ozFmt(tNow,mcol)} = ${ozPctTxt(vNow/tNow)}.`)]
      :[tt(`${rowsIn(nCur,out.period)} ${name} toplamı ÷ elle girilen hedef = ${ozFmt(vNow,mcol)} ÷ ${ozFmt(tNow,mcol)} = ${ozPctTxt(vNow/tNow)}.`,`Sum of ${name} ${rowsIn(nCur,out.period)} ÷ the target you entered = ${ozFmt(vNow,mcol)} ÷ ${ozFmt(tNow,mcol)} = ${ozPctTxt(vNow/tNow)}.`),tt('Hedef yalnız bu tarayıcıda, bu sütun yapısı ve dönem için saklanır.','The target is kept only in this browser, for this column layout and period.')];
    (R.target?out.cards:manCards).push({l:`${name} / ${tName}`,w:out.period,v:ozPctTxt(vNow/tNow),d:R.target?[tt(`${tName} ile fark `,`Gap to ${tName} `),ozSignVal(vNow-tNow,mcol),'notr']:vNow<tNow?[tt('Hedefe kalan ','Left to target '),ozFmt(tNow-vNow,mcol),'notr']:[tt('Hedefin üstünde ','Above target by '),ozFmt(vNow-tNow,mcol),'notr'],spark:R.target?out.series.slice(-12).map(x=>x.t?x.v/x.t:null):null,rows:mCur,calc:tc,cols:[M,R.target],sort:M});
  }
  if(agg==='sum'&&(g==='month'||g==='week'||g==='quarter')){
    const y=new Date(cur).getUTCFullYear();
    const ytd=ps.slice(0,end+1).filter(p=>new Date(p).getUTCFullYear()===y);
    const ytdO=ps.filter(p=>{const d=new Date(p);return d.getUTCFullYear()===y-1&&p<=Date.UTC(y-1,new Date(cur).getUTCMonth(),new Date(cur).getUTCDate())});
    if(ytd.length>1||ytdO.length){
      const s=ytd.reduce((a,p)=>a+(val(p)||0),0),so=ytdO.length&&ps[0]<=Date.UTC(y-1,0,1)?ytdO.reduce((a,p)=>a+(val(p)||0),0):null;
      let acc=0;
      const yw=`${periodLabel(ytd[0],g).replace(/ \d{4}$/,'')} – ${out.period}`,mY=ozAnd(mask,i=>ytd.includes(keyOf(i))),nY=ozCount(mY);
      const yc=[tt(`${yw} arasındaki ${fmtInt(nY)} satırın ${name} toplamı: ${ozFmt(s,mcol)}.`,`Sum of ${name} over ${fmtInt(nY)} rows in ${yw}: ${ozFmt(s,mcol)}.`)];
      if(so) yc.push(tt(`Kıyas: geçen yılın aynı dönemi ${ozFmt(so,mcol)}.`,`Comparison: same period last year ${ozFmt(so,mcol)}.`));
      out.cards.push({l:tt('Yılbaşından beri','Year to date'),w:yw,v:ozFmt(s,mcol),d:so?[tt('Geçen yılın aynı dönemine göre ','vs the same period last year '),ozSignPct(ozPct(s,so)),ozGood(s-so,R.low)]:null,spark:ytd.map(p=>acc+=(val(p)||0)),rows:mY,calc:yc,cols:[M],sort:M});
    }
  }
  (R.extra||[]).forEach(S=>{
    const sg=ozGroup(mask,keyOf,i=>S.values[i],S.agg),sv=p=>{const a=sg.get(p);return a?finish(a,S.agg):null};
    const a=sv(cur),b=prev===null?null:sv(prev);
    const sw=S.agg==='mean'?tt('ortalaması','Average'):tt('toplamı','Sum');
    out.cards.push({l:cap(S.name)+(S.agg==='mean'?tt(' (ortalama)',' (average)'):''),w:out.period,v:ozFmt(a,S),d:b!==null?[vs(cmpWord),ozSignPct(ozPct(a,b)),ozGood()]:null,spark:out.series.slice(-12).map(x=>sv(x.p)),
      rows:mCur,cols:[S],sort:S,calc:[tt(`${rowsIn(nCur,out.period)} ${S.name} ${sw}: ${ozFmt(a,S)}.`,`${sw} of ${S.name} ${rowsIn(nCur,out.period)}: ${ozFmt(a,S)}.`)]});
  });
  out.cards.push(...manCards);
  if(out.cards.length<4&&!STATE.tidy) out.cards.push({l:tt('Kayıt','Records'),w:out.period,v:fmtInt(nCur),d:null,rows:mCur,cols:[M],sort:M,calc:[tt(`${out.period} dönemindeki satır sayısı.`,`Number of rows in ${out.period}.`)]});
  /* Ne değişti */
  const K=ozKey(R);
  if(K&&prev!==null){
    const mNow=ozAnd(mask,i=>keyOf(i)===cur),mPrev=ozAnd(mask,i=>keyOf(i)===prev);
    const a=ozGroup(mNow,K.fn,fn,agg),b=ozGroup(mPrev,K.fn,fn,agg);
    const keys=new Set([...a.keys(),...b.keys()]);
    let rows=[...keys].map(k=>{const x=a.get(k)?finish(a.get(k),agg):0,y=b.get(k)?finish(b.get(k),agg):0;return {k,now:x||0,prev:y||0,d:(x||0)-(y||0)}});
    rows.sort((p,q)=>Math.abs(q.d)-Math.abs(p.d));
    const top=rows.slice(0,6),rest=rows.slice(6);
    if(rest.length&&agg==='sum') top.push({k:tt(`Diğerleri (${rest.length})`,`Others (${rest.length})`),other:1,now:rest.reduce((s,x)=>s+x.now,0),prev:rest.reduce((s,x)=>s+x.prev,0),d:rest.reduce((s,x)=>s+x.d,0)});
    out.change={rows:top,cols:K.cols,additive:agg==='sum',title:tt(`${out.period} ile ${out.cmpLabel} arasındaki fark, ${K.cols.map(c=>c.name).join(' ve ')} kırılımında`,`difference between ${out.period} and ${out.cmpLabel}, by ${K.cols.map(c=>c.name).join(' and ')}`)};
    /* Toplam artarken "en büyük kaynak" düşen bir grup olamaz: değişimle aynı yöndeki en büyük katkı yazılır */
    const dir=agg==='sum'?Math.sign(rows.reduce((s,x)=>s+x.d,0)):0,src=(dir&&rows.find(x=>x.d&&Math.sign(x.d)===dir))||top[0];
    if(src&&!src.other&&src.d&&!thin) out.lead.push([agg==='sum'?tt('Değişimin en büyük kaynağı ','Biggest source of change: '):tt('En çok değişen ','Changed most: ')],{v:src.k,strong:1},[' ('],{v:ozSignVal(src.d,mcol),cls:ozGood(src.d,R.low)},[').']);
    /* Dikkat: "Ne değişti" grafiğinin söylemediğini söyler. Her grup kendi geçmişiyle karşılaştırılır (eklentideki OzWatch ile aynı kural). */
    if(agg==='sum') out.alerts.push(...ozWatch(ps.slice(Math.max(0,end-11),end+1),keyOf,mask,K.fn,fn,g,mcol,pl));
    const told=new Set(out.alerts.map(a=>a.k));
    /* Etkisi büyük değişimler, yüzdeye göre değil tutara göre. Grafikte olmayan bir kırılım varsa (ör. ürün) oradan yazılır;
       yoksa grafikteki gruplar tekrarlanır. */
    const oth=R.dims.find(c=>!K.cols.includes(c)&&c.uniq<=200);let more=[];
    if(oth){const kf=i=>oth.values[i],a2=ozGroup(mNow,kf,fn,agg),b2=ozGroup(mPrev,kf,fn,agg);
      more=[...new Set([...a2.keys(),...b2.keys()])].map(k=>{const x=a2.get(k)?finish(a2.get(k),agg)||0:0,y=b2.get(k)?finish(b2.get(k),agg)||0:0;return {k:`${k} (${oth.name})`,now:x,prev:y,d:x-y}})
        .filter(x=>x.prev&&Math.abs(x.d)>=Math.abs(vNow||0)*0.05).sort((p,q)=>Math.abs(q.d)-Math.abs(p.d)).slice(0,4)}
    (more.length?more:rows).forEach(x=>{
      const p=x.prev?x.now/x.prev-1:null;if(p===null||told.has(x.k)||Math.abs(x.d)<Math.abs(vNow||0)*0.03||(p>=-0.15&&p<=0.2)) return;
      out.alerts.push({k:x.k,s:'uyari',t:p<0?tt('Belirgin düşüş','Marked fall'):tt('Belirgin artış','Marked rise'),m:vs(cmpWord),v:`${ozSignVal(x.d,mcol)} (${ozSignPct(p)})`,w:1+Math.min(.9,Math.abs(x.d)/Math.abs(vNow||1))});
    });
    (R.ratios||[]).slice(0,1).forEach(q=>{
      const n1=ozGroup(mNow,K.fn,i=>q.num.values[i],'sum'),d1=ozGroup(mNow,K.fn,i=>q.den.values[i],'sum'),n0=ozGroup(mPrev,K.fn,i=>q.num.values[i],'sum'),d0=ozGroup(mPrev,K.fn,i=>q.den.values[i],'sum');
      for(const [k,acc] of d1){const dn=finish(acc,'sum'),nn=n1.get(k)?finish(n1.get(k),'sum'):0,dp=d0.get(k)?finish(d0.get(k),'sum'):0,np=n0.get(k)?finish(n0.get(k),'sum'):0;
        if(!dn||!dp) continue;const a=nn/dn,b=np/dp;if(!b) continue;const r=a/b-1;
        if(Math.abs(r)>0.25) out.alerts.push({k,s:'uyari',t:q.l+(r>0?tt(' belirgin arttı',' rose markedly'):tt(' belirgin düştü',' fell markedly')),m:tt('Şimdi ','Now '),v:q.fm(a)+tt(' (kıyas ',' (compared ')+q.fm(b)+')',w:1+Math.min(1,Math.abs(r))});}
    });
    if(R.target){
      const last3=ps.slice(Math.max(0,end-2),end+1),m3=ozAnd(mask,i=>last3.includes(keyOf(i)));
      const ga=ozGroup(m3,K.fn,fn,'sum'),gt=ozGroup(m3,K.fn,i=>R.target.values[i],'sum');
      for(const [k,acc] of ga){const t=gt.get(k);if(!t)continue;const x=finish(acc,'sum'),y=finish(t,'sum');if(!y)continue;const q=x/y;
        if(q<0.9||q>1.1) out.alerts.push({k,s:'uyari',t:tt(`Son üç dönemde ${R.target.name} ile arada fark`,`Gap to ${R.target.name} over the last three periods`),m:`${R.main.name} / ${R.target.name}: `,v:ozPctTxt(q),w:3+Math.min(.9,Math.abs(1-q))});}
    }
  }
  if(thin){out.alerts=[];out.change=null}
  out.alerts.sort((a,b)=>b.w-a.w);out.alerts=out.alerts.slice(0,6);
  out.trend={title:`${GRAIN_LABEL[g]} ${name}${R.target?' ve '+R.target.name:''}`,rows:out.series};
  out.breaks=ozBreaks(R,ozAnd(mask,i=>keyOf(i)===cur),fn,agg,mcol,prev===null?null:ozAnd(mask,i=>keyOf(i)===prev));
  out.table=ozDetail(R,ozAnd(mask,i=>keyOf(i)===cur),fn,agg,mcol,prev===null?null:ozAnd(mask,i=>keyOf(i)===prev),K);
  return out;
}
/* Grubun kendi geçmişine göre dikkat çeken durumu: kaydı kesilen, üst üste düşen/artan, son dönemlerin en düşüğü/yükseği.
   Önemsiz gruplar (toplamın %3'ünden az) yazılmaz; her grup için yalnız en önemli durum. */
function ozWatch(W,keyOf,mask,kfn,fn,g,mcol,pl){
  const n=W.length,at=new Map(W.map((p,i)=>[p,i])),out=[];if(n<6) return out;
  const G=new Map();
  for(let i=0;i<STATE.N;i++){if(!mask[i])continue;const j=at.get(keyOf(i));if(j===undefined)continue;const k=kfn(i);if(k===null||k===undefined||k==='')continue;
    let a=G.get(k);if(!a){a=new Array(n).fill(0);G.set(k,a)}a[j]+=fn(i)||0}
  let tot=0,totP=0;for(const a of G.values()){tot+=a[n-1];for(let j=0;j<n-1;j++)totP+=a[j]}
  const base=Math.max(tot,totP/(n-1));if(!(base>0)) return out;
  const word=tt({day:'gün',week:'hafta',month:'ay',quarter:'çeyrek',year:'yıl'}[g],{day:'days',week:'weeks',month:'months',quarter:'quarters',year:'years'}[g]),pct=(a,b)=>ozSignPct(a/b-1);
  for(const [k,a] of G){
    const now=a[n-1],avg=a.slice(0,n-1).reduce((s,x)=>s+x,0)/(n-1),share=Math.max(now,avg)/base;if(share<.03) continue;
    const L=n-1;let r=0;
    if(now===0&&avg>0&&a[L-1]>0&&a[L-2]>0&&a[L-3]>0) r=[tt('Bu dönem hiç kayıt yok','No records this period'),tt('Önceki dönemlerin ortalaması ','Average of earlier periods '),ozFmt(avg,mcol),4];
    else if(a[L]<a[L-1]&&a[L-1]<a[L-2]&&a[L-2]<a[L-3]&&a[L-3]>0&&now/a[L-3]<=.85) r=[tt(`3 ${word}dır düşüyor`.replace('gündır','gündür').replace('çeyrekdır','çeyrektir'),`Falling for 3 ${word}`),'',`${ozFmt(a[L-3],mcol)} → ${ozFmt(now,mcol)} (${pct(now,a[L-3])})`,3];
    else if(now>0&&now<=.8*avg&&now<=enKucuk(a.slice(0,L))) r=[tt(`Son ${n} ${word}ın en düşüğü`.replace('haftaın','haftanın').replace('günın','günün').replace('çeyrekın','çeyreğin'),`Lowest in ${n} ${word}`),tt('Ortalama ','Average ')+ozFmt(avg,mcol)+tt(', şimdi ',', now '),ozFmt(now,mcol),2.5];
    else if(a[L]>a[L-1]&&a[L-1]>a[L-2]&&a[L-2]>a[L-3]&&a[L-3]>0&&now/a[L-3]>=1.2) r=[tt(`3 ${word}dır artıyor`.replace('gündır','gündür').replace('çeyrekdır','çeyrektir'),`Rising for 3 ${word}`),'',`${ozFmt(a[L-3],mcol)} → ${ozFmt(now,mcol)} (${pct(now,a[L-3])})`,2];
    else if(avg>0&&now>=1.25*avg&&now>=enBuyuk(a.slice(0,L))) r=[tt(`Son ${n} ${word}ın en yükseği`.replace('haftaın','haftanın').replace('günın','günün').replace('çeyrekın','çeyreğin'),`Highest in ${n} ${word}`),tt('Ortalama ','Average ')+ozFmt(avg,mcol)+tt(', şimdi ',', now '),ozFmt(now,mcol),2];
    if(r) out.push({k,s:'uyari',t:r[0],m:r[1],v:r[2],w:r[3]+Math.min(.45,share)});
  }
  return out;
}
function ozBreaks(R,mNow,fn,agg,mcol,mPrev){
  return R.dims.slice(0,3).map(c=>{
    const a=ozGroup(mNow,i=>c.values[i],fn,agg),b=mPrev?ozGroup(mPrev,i=>c.values[i],fn,agg):null;
    const t=R.target?ozGroup(mNow,i=>c.values[i],i=>R.target.values[i],'sum'):null;
    let rows=[...a.entries()].map(([k,acc])=>{const v=finish(acc,agg),p=b&&b.get(k)?finish(b.get(k),agg):null,tg=t&&t.get(k)?finish(t.get(k),'sum'):null;return {k,v,ch:ozPct(v,p),t:tg}});
    rows.sort((x,y)=>(y.v||0)-(x.v||0));
    if(rows.length>8){const rest=rows.slice(7);rows=rows.slice(0,7);if(agg==='sum'||agg==='count')rows.push({k:tt(`Diğer (${rest.length})`,`Other (${rest.length})`),other:1,v:rest.reduce((s,x)=>s+(x.v||0),0),ch:null})}
    return {col:c,rows,mcol,low:R.low};
  }).filter(b=>b.rows.length>1&&b.rows.some(r=>r.v));
}
function ozDetail(R,mNow,fn,agg,mcol,mPrev,K){
  if(!K) return null;
  const a=ozGroup(mNow,K.fn,fn,agg),b=mPrev?ozGroup(mPrev,K.fn,fn,agg):null,t=R.target?ozGroup(mNow,K.fn,i=>R.target.values[i],'sum'):null;
  const rows=[...a.entries()].map(([k,acc])=>{const v=finish(acc,agg),p=b&&b.get(k)?finish(b.get(k),agg):null,tg=t&&t.get(k)?finish(t.get(k),'sum'):null;return {k,v,t:tg,g:tg?v/tg:null,ch:ozPct(v,p)}}).sort((x,y)=>(y.v||0)-(x.v||0)).slice(0,30);
  const head=[K.cols.map(c=>c.name).join(' · '),cap(mcol?mcol.name:tt('Kayıt','Records'))];
  const Q=(R.ratios||[])[0];
  if(Q){const gn=ozGroup(mNow,K.fn,i=>Q.num.values[i],'sum'),gd=ozGroup(mNow,K.fn,i=>Q.den.values[i],'sum');rows.forEach(r=>{const a=gn.get(r.k),b=gd.get(r.k),x=a?finish(a,'sum'):null,y=b?finish(b,'sum'):null;r.q=x===null||!y?null:x/y});head.push(Q.l)}
  if(R.target) head.push(R.target.name,'Oran');
  if(b) head.push('Kıyasa göre');
  return {head,rows,cols:K.cols,mcol,target:!!R.target,cmp:!!b,low:R.low,q:Q||null};
}

/* ---------- Model: stok raporu ---------- */
function ozModelStok(R,mask){
  const out={kind:'stok',cards:[],alerts:[],notes:[]};
  if(!R.qty&&!R.value) return null;
  const valFn=ozRowVal(R),vcol=R.value||(R.price?R.price:R.qty),money=!!(R.value||R.price);
  let mNow=mask,mPrev=null,refDate=null;
  if(R.series){
    const ds=[...new Set(R.date.values.filter((v,i)=>mask[i]&&v!==null))].sort((a,b)=>a-b);
    const last=ds[ds.length-1],pr=ds.length>1?ds[ds.length-2]:null;
    mNow=ozAnd(mask,i=>R.date.values[i]===last);mPrev=pr===null?null:ozAnd(mask,i=>R.date.values[i]===pr);
    out.period=fmtDate(last);out.cmpLabel=pr===null?null:fmtDate(pr);
    const tv=ds.map(d=>({p:d,label:fmtDate(d),v:ozAgg(ozAnd(mask,i=>R.date.values[i]===d),valFn,'sum')}));
    out.trend={title:tt('Tarihe göre toplam ','Total by date: ')+`${R.value?R.value.name:(R.price&&R.qty?R.qty.name+' × '+R.price.name:R.qty?R.qty.name:'')}`,rows:tv};
    refDate=last;
  }
  /* Referans gün: veride en geç hareket ya da stok tarihi */
  if(!refDate){let mx=-Infinity;for(const c of [R.move,R.date]) if(c) for(let i=0;i<STATE.N;i++){const v=c.values[i];if(mask[i]&&v!==null&&v>mx)mx=v}
    refDate=mx>-Infinity?mx:Date.UTC(new Date().getUTCFullYear(),new Date().getUTCMonth(),new Date().getUTCDate())}
  const total=ozAgg(mNow,valFn,'sum'),totalPrev=mPrev?ozAgg(mPrev,valFn,'sum'):null;
  const q=R.qty?i=>R.qty.values[i]:null;
  const itemKey=R.item?i=>R.item.values[i]:i=>i;
  const nItems=ozGroup(mNow,itemKey,()=>1,'count').size;
  const out0=q?ozGroup(ozAnd(mNow,i=>q(i)!==null&&q(i)<=0),itemKey,()=>1,'count').size:null;
  const crit=q&&R.minL?ozAnd(mNow,i=>q(i)!==null&&R.minL.values[i]!==null&&q(i)>0&&q(i)<R.minL.values[i]):null;
  const nCrit=crit?ozGroup(crit,itemKey,()=>1,'count').size:null;
  const over=q&&R.maxL?ozAnd(mNow,i=>q(i)!==null&&R.maxL.values[i]!==null&&R.maxL.values[i]>0&&q(i)>R.maxL.values[i]):null;
  const cls0=R.closed?new Set(R.closed.vals):null,open=i=>!cls0||!cls0.has(R.closed.col.values[i]);
  const idle=R.move?ozAnd(mNow,i=>{if(!open(i))return false;const v=R.move.values[i];return v!==null&&(refDate-v)/DAY>180&&(q?q(i)>0:true)}):null;
  const idleVal=idle?ozAgg(idle,valFn,'sum'):null;
  const exp=R.expiry?ozAnd(mNow,i=>{if(!open(i))return false;const v=R.expiry.values[i];return v!==null&&(v-refDate)/DAY<=30&&(q?q(i)>0:true)}):null;
  const expPast=R.expiry?ozAnd(mNow,i=>{if(!open(i))return false;const v=R.expiry.values[i];return v!==null&&v<refDate&&(q?q(i)>0:true)}):null;
  const nExp=exp?ozGroup(exp,itemKey,()=>1,'count').size:null,nPast=expPast?ozGroup(expPast,itemKey,()=>1,'count').size:null;
  const qn=R.qty?R.qty.name:null,vn=R.value?R.value.name:(R.price&&R.qty?`${R.qty.name} × ${R.price.name}`:(R.qty||{name:tt('Değer','Value')}).name),mv=R.move?R.move.name:null,en=R.expiry?R.expiry.name:null,tn=R.minL?R.minL.name:null;
  out.lead=LANG==='en'?[[out.period?'As of '+out.period+', ':''],[`total ${vn} `],{v:ozFmt(total,vcol),strong:1},[', '],{v:fmtInt(nItems),strong:1},[' items. ']]:[[out.period?out.period+' itibarıyla ':''],[`toplam ${vn} `],{v:ozFmt(total,vcol),strong:1},[', '],{v:fmtInt(nItems),strong:1},[' kalem. ']];
  if(out0) out.lead.push({v:fmtInt(out0),strong:1},[tt(` kalemde ${qn} sıfır veya altında. `,` items have ${qn} at or below zero. `)]);
  if(nCrit) out.lead.push({v:fmtInt(nCrit),strong:1},[tt(` kalemde ${qn}, ${tn} değerinin altında. `,` items have ${qn} below ${tn}. `)]);
  if(idleVal!==null&&total) out.lead.push([tt(`Toplam ${vn} değerinin `,`For `)],{v:ozPctTxt(idleVal/total),strong:1},[tt(` kadarında ${mv} 180 günden eski. `,` of total ${vn}, ${mv} is older than 180 days. `)]);
  if(nExp) out.lead.push({v:fmtInt(nExp),strong:1},[tt(` kalemde ${en} 30 gün içinde`+(nPast?`, ${fmtInt(nPast)} kalemde geçmiş.`:'.'),` items have ${en} within 30 days`+(nPast?`, ${fmtInt(nPast)} already passed.`:'.'))]);
  const nNow=ozCount(mNow),how=R.value?'':R.price&&R.qty?tt(' (her satırda çarpılıp toplandı)',' (multiplied on each row, then added up)'):'',sc=R.value||R.qty||R.price,base=[R.qty,R.price,R.value];
  const ref=fmtDate(refDate),asOf=out.period?tt(`${out.period} tarihli `,`dated ${out.period} `):'';
  out.headV=total;out.headCol=vcol;
  out.cards.push({l:tt('Toplam ','Total ')+vn,w:out.period||tt('Tablodaki bütün kalemler','All items in the table'),v:ozFmt(total,vcol),d:totalPrev!==null?[tt('Önceki rapor tarihine göre ','vs the previous report date '),ozSignPct(ozPct(total,totalPrev)),'notr']:null,spark:out.trend?out.trend.rows.slice(-12).map(x=>x.v):null,
    rows:mNow,cols:base,sort:sc,calc:[tt(`${asOf}${fmtInt(nNow)} satırın ${vn} toplamı${how}: ${ozFmt(total,vcol)}.`,`Sum of ${vn} over ${fmtInt(nNow)} rows ${asOf}${how}: ${ozFmt(total,vcol)}.`)].concat(totalPrev!==null?[tt(`Kıyas: ${out.cmpLabel} tarihli satırlar, ${ozFmt(totalPrev,vcol)}.`,`Comparison: rows dated ${out.cmpLabel}, ${ozFmt(totalPrev,vcol)}.`)]:[])});
  out.cards.push({l:tt('Kalem','Items'),w:R.item?tt(R.item.name+' sayısı','Count of '+R.item.name):tt('Satır sayısı','Row count'),v:fmtInt(nItems),d:out0!==null?[tt(`${qn} sıfır olan `,`${qn} at zero: `),fmtInt(out0),'notr']:null,
    rows:mNow,cols:base,sort:sc,calc:[R.item?tt(`${fmtInt(nNow)} satırdaki farklı ${R.item.name} sayısı.`,`Number of distinct ${R.item.name} values in ${fmtInt(nNow)} rows.`):tt('Satır sayısı.','Number of rows.')]});
  if(nCrit!==null) out.cards.push({l:`${qn} < ${tn}`,w:tt('Kalem sayısı','Item count'),v:fmtInt(nCrit),d:[tt(`Toplam ${vn} `,`Total ${vn} `),ozFmt(ozAgg(crit,valFn,'sum'),vcol),'notr'],
    rows:crit,cols:[R.qty,R.minL,R.value],sort:sc,calc:[tt(`${qn} sıfırdan büyük ve ${tn} değerinden küçük olan satırlar (${fmtInt(ozCount(crit))} satır, ${fmtInt(nCrit)} kalem).`,`Rows where ${qn} is above zero and below ${tn} (${fmtInt(ozCount(crit))} rows, ${fmtInt(nCrit)} items).`)]});
  if(idleVal!==null) out.cards.push({l:tt(`${mv} 180 günden eski`,`${mv} older than 180 days`),w:tt(`Toplam ${vn}`,`Total ${vn}`),v:ozFmt(idleVal,vcol),d:[tt('Toplamın ','Share of total '),ozPctTxt(total?idleVal/total:null),'notr'],
    rows:idle,cols:[R.move,...base],sort:sc,calc:[tt(`${mv} tarihi ${ref} gününden 180 günden eski${q?` ve ${qn} sıfırdan büyük`:''} olan ${fmtInt(ozCount(idle))} satırın ${vn} toplamı.`,`Sum of ${vn} over ${fmtInt(ozCount(idle))} rows where ${mv} is more than 180 days before ${ref}${q?` and ${qn} is above zero`:''}.`)]});
  if(nExp!==null) out.cards.push({l:tt(`${en} 30 gün içinde`,`${en} within 30 days`),w:tt('Kalem sayısı (geçmiş dahil)','Item count (incl. passed)'),v:fmtInt(nExp),d:nPast?[tt('Geçmiş ','Passed '),fmtInt(nPast),'notr']:null,
    rows:exp,cols:[R.expiry,...base],sort:R.expiry,asc:1,calc:[tt(`${en} tarihi ${ref} gününden en çok 30 gün sonra olan (geçmiş dahil)${q?`, ${qn} sıfırdan büyük`:''} ${fmtInt(ozCount(exp))} satır.`,`${fmtInt(ozCount(exp))} rows where ${en} is at most 30 days after ${ref} (passed included)${q?` and ${qn} is above zero`:''}.`)]});
  /* ABC: kalem değerine göre */
  const iv=[...ozGroup(mNow,itemKey,valFn,'sum').entries()].map(([k,a])=>({k,v:finish(a,'sum')||0})).filter(x=>x.v>0).sort((a,b)=>b.v-a.v);
  const sumV=iv.reduce((s,x)=>s+x.v,0);let cum=0;const cls={A:{n:0,v:0},B:{n:0,v:0},C:{n:0,v:0}};
  iv.forEach((x,i)=>{cum+=x.v;const c=(cum/sumV<=0.8||i===0)?'A':cum/sumV<=0.95?'B':'C';x.c=c;cls[c].n++;cls[c].v+=x.v});
  if(iv.length>=10) out.abc={rows:['A','B','C'].map(k=>({k,n:cls[k].n,v:cls[k].v,p:sumV?cls[k].v/sumV:0})),money,vcol};
  /* Dikkat listesi: kalem bazında */
  const al=[];
  const itemName=i=>R.item?String(R.item.values[i]):tt('Satır ','Row ')+(i+1);
  for(let i=0;i<STATE.N;i++){
    if(!mNow[i]) continue;
    const qv=q?q(i):null,v=valFn(i)||0;
    if(qv!==null&&qv<=0) al.push({k:itemName(i),s:'uyari',t:tt(`${R.qty.name} sıfır`,`${R.qty.name} at zero`),m:R.minL?R.minL.name+' ':R.qty.name+' ',v:fmtNum(R.minL?R.minL.values[i]:qv),w:3+(R.minL?R.minL.values[i]||0:0)/1e9});
    else if(crit&&crit[i]) al.push({k:itemName(i),s:'uyari',t:tt(`${R.minL.name} altında`,`Below ${R.minL.name}`),m:R.qty.name+' ',v:fmtNum(qv)+' / '+fmtNum(R.minL.values[i]),w:2+(1-qv/R.minL.values[i])});
    if(expPast&&expPast[i]) al.push({k:itemName(i),s:'uyari',t:tt(`${R.expiry.name} geçti`,`${R.expiry.name} passed`),m:'',v:fmtDate(R.expiry.values[i]),w:2.5+v/1e9});
    else if(exp&&exp[i]) al.push({k:itemName(i),s:'uyari',t:tt(`${R.expiry.name} 30 gün içinde`,`${R.expiry.name} within 30 days`),m:'',v:fmtDate(R.expiry.values[i]),w:1.5+v/1e9});
    if(idle&&idle[i]&&v>0) al.push({k:itemName(i),s:'uyari',t:tt(`${R.move.name} 180 günden eski`,`${R.move.name} older than 180 days`),m:'',v:fmtDate(R.move.values[i])+' · '+ozFmt(v,vcol),w:1+v/(sumV||1)});
  }
  /* Her türden önce en önemlisi, sonra kalanlar */
  al.sort((a,b)=>b.w-a.w);const seen=new Set(),first=[],rest=[];al.forEach(a=>{if(seen.has(a.t))rest.push(a);else{seen.add(a.t);first.push(a)}});
  out.alerts=[...first,...rest].slice(0,6);
  out.alertCount=al.length;
  /* Kırılımlar */
  out.breaks=R.dims.slice(0,3).map(c=>{
    const a=ozGroup(mNow,i=>c.values[i],valFn,'sum'),b=mPrev?ozGroup(mPrev,i=>c.values[i],valFn,'sum'):null;
    let rows=[...a.entries()].map(([k,acc])=>{const v=finish(acc,'sum'),p=b&&b.get(k)?finish(b.get(k),'sum'):null;return {k,v,ch:ozPct(v,p)}}).sort((x,y)=>(y.v||0)-(x.v||0));
    if(rows.length>8){const rest=rows.slice(7);rows=rows.slice(0,7);rows.push({k:tt(`Diğer (${rest.length})`,`Other (${rest.length})`),other:1,v:rest.reduce((s,x)=>s+(x.v||0),0),ch:null})}
    return {col:c,rows,mcol:vcol,low:false};
  }).filter(b=>b.rows.length>1&&b.rows.some(r=>r.v));
  /* Detay: riskli kalemler önce, sonra en değerliler */
  const risk=i=>(q&&q(i)!==null&&q(i)<=0?4:0)+(crit&&crit[i]?3:0)+(expPast&&expPast[i]?3:0)+(exp&&exp[i]?2:0)+(idle&&idle[i]?1:0);
  const idx=[];for(let i=0;i<STATE.N;i++) if(mNow[i]) idx.push(i);
  idx.sort((a,b)=>risk(b)-risk(a)||(valFn(b)||0)-(valFn(a)||0));
  const head=[R.item?R.item.name:tt('Satır','Row')];
  const dcols=R.dims.slice(0,2);dcols.forEach(c=>head.push(c.name));
  if(R.qty) head.push(R.qty.name);if(R.minL) head.push(R.minL.name);
  head.push(money?'Değer':'Miktar');
  if(R.move) head.push(R.move.name);if(R.expiry) head.push(R.expiry.name);
  head.push('Durum');
  const abcOf=new Map(iv.map(x=>[x.k,x.c]));
  out.stockTable={head,rows:idx.slice(0,30).map(i=>{
    const st=[];if(q&&q(i)!==null&&q(i)<=0)st.push(['Sıfır','uyari']);if(crit&&crit[i])st.push(['Eşik altı','uyari']);if(expPast&&expPast[i])st.push(['Tarih geçti','uyari']);else if(exp&&exp[i])st.push(['Tarih yakın','uyari']);if(idle&&idle[i])st.push(['180 günden eski','uyari']);
    const c=abcOf.get(itemKey(i));if(c)st.push([tt(c+' sınıfı','Class '+c),'notr']);
    const cells=[itemName(i),...dcols.map(c=>c.values[i]??'—')];
    if(R.qty) cells.push(fmtNum(q(i)));if(R.minL) cells.push(fmtNum(R.minL.values[i]));
    cells.push(ozFmt(valFn(i),vcol));
    if(R.move) cells.push(R.move.values[i]===null?'—':fmtDate(R.move.values[i]));if(R.expiry) cells.push(R.expiry.values[i]===null?'—':fmtDate(R.expiry.values[i]));
    return {cells,st,filter:dcols.length?{col:dcols[0],v:dcols[0].values[i]}:null};
  })};
  out.refDate=refDate;
  if(!R.series&&(R.move||R.expiry)) out.notes.push(tt(`Günler ${fmtDate(refDate)} tarihine göre sayıldı (verideki en geç tarih).`,`Days were counted from ${fmtDate(refDate)} (the latest date in the data).`));
  return out;
}

/* ---------- Model: tarihsiz liste ---------- */
const ozMinMax=(mask,S)=>`${ozFmt(ozAgg(mask,i=>S.values[i],'min'),S)} – ${ozFmt(ozAgg(mask,i=>S.values[i],'max'),S)}`;
function ozModelListe(R,mask){
  const M=R.main,agg=M?R.agg:'count',fn=M?i=>M.values[i]:()=>1,name=M?M.name:tt('Kayıt','Records');
  const out={kind:'liste',cards:[],alerts:[],notes:[]};
  const n=ozAgg(mask,()=>1,'count'),v=M?ozAgg(mask,fn,agg):n;
  const sv0=STATE.survey;out.lead=[{v:fmtInt(n),strong:1},[sv0?tt(` yanıt (${fmtInt(sv0.people)} kişi, ${sv0.questions} soru). `,` answers (${fmtInt(sv0.people)} people, ${sv0.questions} questions). `):tt(' kayıt. ',' records. ')]];
  if(M){const mv=ozAgg(mask,fn,'mean'),sv=ozAgg(mask,fn,'sum');out.lead.push([cap(name)+tt(' ortalaması ',' average ')],{v:ozFmt(mv,M),strong:1},...(nonAdd(M)?[]:[[tt(', toplamı ',', total ')],{v:ozFmt(sv,M),strong:1}]),['. '])}
  out.headV=n;out.headCol=null;
  out.cards.push({l:sv0?tt('Yanıt','Answers'):tt('Kayıt','Records'),w:tt('Süzgeçlerle','With filters'),v:fmtInt(n),d:null,rows:mask,cols:[M],sort:M,calc:[tt('Süzgeçlerden geçen satır sayısı.','Number of rows that pass the filters.')]});
  const both=S=>{const a=ozAgg(mask,i=>S.values[i],S.agg==='mean'?'mean':'sum'),b=ozAgg(mask,i=>S.values[i],S.agg==='mean'?'sum':'mean');
    const x={rows:mask,cols:[S],sort:S,calc:[S.agg==='mean'?tt(`${fmtInt(n)} satırın ${S.name} ortalaması: ${ozFmt(a,S)}.`,`Average of ${S.name} over ${fmtInt(n)} rows: ${ozFmt(a,S)}.`):tt(`${fmtInt(n)} satırın ${S.name} toplamı: ${ozFmt(a,S)}.`,`Sum of ${S.name} over ${fmtInt(n)} rows: ${ozFmt(a,S)}.`)]};
    return S.agg==='mean'?{l:cap(S.name),w:'Ortalama',v:ozFmt(a,S),d:nonAdd(S)?[tt('En düşük – en yüksek ','Lowest – highest '),ozMinMax(mask,S),'notr']:['Toplam ',ozFmt(b,S),'notr'],...x}:{l:cap(S.name),w:'Toplam',v:ozFmt(a,S),d:['Ortalama ',ozFmt(b,S),'notr'],...x};};
  if(M) out.cards.push(both(M));
  (R.extra||[]).forEach(S=>out.cards.push(both(S)));
  out.breaks=ozBreaks(R,mask,fn,agg,M,null);
  /* Her satırı ayrı bir kalem olan listede de sıralama grafiği çizilir */
  if(out.breaks.length<2&&R.item&&M&&!R.dims.includes(R.item)&&(R.item.type!=='id'||STATE.N<=60)) out.breaks.push(...ozBreaks({...R,dims:[R.item]},mask,fn,agg,M,null));
  const b0=out.breaks[0];
  if(b0&&b0.rows.length){const top=b0.rows[0],tot=b0.rows.reduce((s,x)=>s+(x.v||0),0);
    out.lead.push([agg==='mean'?tt(`En yüksek ortalama (${b0.col.name}): `,`Highest average (${b0.col.name}): `):tt(`En büyük ${b0.col.name}: `,`Largest ${b0.col.name}: `)],{v:String(top.k),strong:1},[(agg==='sum'||agg==='count')&&tot&&top.v/tot>0&&top.v/tot<=1?tt(` (toplamın ${ozPctTxt(tot?top.v/tot:null)} kadarı).`,` (${ozPctTxt(tot?top.v/tot:null)} of the total).`):` (${ozFmt(top.v,M)}).`]);}
  /* Dikkat: uç değerler ve eksik veri */
  if(M){
    const vals=[];for(let i=0;i<STATE.N;i++) if(mask[i]&&M.values[i]!==null) vals.push([i,M.values[i]]);
    const xs=vals.map(x=>x[1]).sort((a,b)=>a-b),qf=p=>xs[Math.floor((xs.length-1)*p)];
    if(xs.length>=8){const q1=qf(.25),q3=qf(.75),k=1.5*(q3-q1);
      vals.filter(([,x])=>x<q1-k||x>q3+k).sort((a,b)=>Math.abs(b[1]-(q1+q3)/2)-Math.abs(a[1]-(q1+q3)/2)).slice(0,8).forEach(([i,x])=>{
        if(out.alerts.length>=4) return;
        const lc=[R.item,...R.dims].find(c=>c&&c.values[i]!==null&&c.values[i]!==undefined),lab=lc?String(lc.values[i]):tt('Satır ','Row ')+(i+1);
        if(out.alerts.some(a=>a.k===lab)) return;   /* aynı ad bir kez */
        out.alerts.push({k:lab,s:'uyari',t:tt('Uç değer','Outlier'),m:name+' ',v:ozFmt(x,M),w:1});
      });}
  }
  STATE.columns.filter(c=>c.missing/Math.max(STATE.N,1)>0.2).slice(0,2).forEach(c=>out.alerts.push({k:c.name,s:'uyari',t:tt('Çok boşluk','Many blanks'),m:tt('Boş oranı ','Blank share '),v:ozPctTxt(c.missing/STATE.N),w:.5}));
  const K=ozKey(R);
  out.table=ozDetail(R,mask,fn,agg,M,null,K);
  return out;
}

function ozModel(){
  if(typeof ozMemApply==='function') ozMemApply();
  let R=ozCurRoles();
  /* Güvenli açılış (26 Aralık 2026): ana sayıdan emin değilsek soru sorup ekranı kilitlemek yerine özet kayıt sayısıyla kurulur
     (her dosyada doğrudur) ve adaylar üstte tek satırda durur. Yanlış sayı yazılmaz, kullanıcı bir şeye basmak zorunda kalmaz. */
  if(R.conf&&!R.conf.ok&&!R.tpl){const keep=OZ.ov,c0=R.conf,g0=R.main,a0=R.agg;
    try{OZ.ov={...keep,main:null};delete OZ.ov.agg;const R2=ozCurRoles();R2.safe={why:c0.why,cands:c0.cands,guess:g0,agg:a0};R=R2}finally{OZ.ov=keep}}
  const mask=computeMask(null);OZ.tname=R.target?R.target.name:'Plan';OZ.hane=1;
  let m=null;
  if(R.profile==='stok') m=ozModelStok(R,mask);
  else if(R.profile==='zaman'&&R.date) m=ozModelZaman(R,mask);
  if(!m) m=ozModelListe({...R,profile:'liste'},mask);
  m.R=R;
  return m;
}

/* ---------- Çizim ---------- */
const OZ_NS='http://www.w3.org/2000/svg';
function sv(tag,attrs,...kids){const e=document.createElementNS(OZ_NS,tag);for(const [k,v] of Object.entries(attrs||{})) if(v!==null&&v!==undefined) e.setAttribute(k,v);kids.flat().forEach(k=>k!==null&&k!==undefined&&e.append(k));return e}
function ozTip(box){
  let t=box.querySelector(':scope > .oz-tip');
  if(!t){t=el('div',{class:'oz-tip'});t.hidden=true;box.append(t)}
  return {show(ev,lines){t.replaceChildren(...lines.map(([a,b])=>el('div',null,a?el('span',{text:a+' '}):null,b)));t.hidden=false;
      const r=box.getBoundingClientRect(),x=ev.clientX-r.left,y=ev.clientY-r.top;
      t.style.left=Math.max(0,Math.min(r.width-t.offsetWidth,x+12))+'px';t.style.top=Math.max(0,y-t.offsetHeight-8)+'px'},
    hide(){t.hidden=true}};
}
function ozSpark(vals){
  const v=(vals||[]).map(x=>x===null||x===undefined||!isFinite(x)?null:x);
  if(v.filter(x=>x!==null).length<2) return null;
  const w=200,h=34,ok=v.filter(x=>x!==null),mn=enKucuk(ok),mx=enBuyuk(ok),sx=i=>2+i*(w-6)/(v.length-1),sy=x=>h-4-(mx===mn?.5:(x-mn)/(mx-mn))*(h-8);
  let d='';v.forEach((x,i)=>{if(x===null)return;d+=(d?'L':'M')+sx(i).toFixed(1)+','+sy(x).toFixed(1)});
  const last=v.length-1;
  return sv('svg',{viewBox:`0 0 ${w} ${h}`,class:'oz-spark',preserveAspectRatio:'none','aria-hidden':'true'},sv('path',{d,class:'oz-sl'}),v[last]!==null?sv('path',{d:`M${sx(last).toFixed(1)},${sy(v[last]).toFixed(1)}h0`,class:'oz-sdot'}):null);
}
/* Eksen: yuvarlak adımlar (0, 100 bin, 200 bin…) */
function ozTicks(lo,hi){
  const raw=(hi-lo)/5,p=Math.pow(10,Math.floor(Math.log10(raw||1))),f=raw/p,st=(f<=1?1:f<=2?2:f<=2.5?2.5:f<=5?5:10)*p;
  const a=Math.floor(lo/st)*st;const b=Math.ceil(hi/st)*st;
  return [a,b,st];
}
function ozLine(box,T,mcol){
  const rows=T.rows,w=Math.max(280,box.clientWidth||600),h=230,m={t:16,r:14,b:26,l:56};
  const hasT=rows.some(r=>r.t);
  const [mn,mx,st]=ozTicks(Math.min(0,enKucuk(rows.map(r=>r.v||0))),enBuyuk(rows.map(r=>Math.max(r.v||0,r.t||0)))||1);
  for(let v=mn;v<=mx+st/2;v+=st) m.l=Math.max(m.l,fmtCompact(v,null).length*6.8+14);
  const pad=rows.length<=26?26:0;if(pad) m.r=34;   /* ilk değerin etiketi eksen yazısına binmesin */
  const sx=i=>m.l+pad+(rows.length<2?0:i*(w-m.l-m.r-pad)/(rows.length-1)),sy=v=>h-m.b-(v-mn)/(mx-mn)*(h-m.t-m.b);
  const svg=sv('svg',{viewBox:`0 0 ${w} ${h}`,role:'img','aria-label':T.title,class:'oz-svg'});
  for(let v=mn;v<=mx+st/2;v+=st){svg.append(sv('line',{x1:m.l,x2:w-m.r,y1:sy(v),y2:sy(v),class:'oz-grid'}),sv('text',{x:m.l-6,y:sy(v)+4,'text-anchor':'end',class:'oz-ax'},fmtCompact(v,null)))}
  const lw=Math.max(56,enBuyuk(rows.map(r=>String(r.label).length*6.6+14)));
  const step=Math.ceil(rows.length/Math.max(2,Math.floor((w-m.l-m.r)/lw)));
  const lastX=sx(rows.length-1);
  rows.forEach((r,i)=>{if((i%step===0&&(i===rows.length-1||lastX-sx(i)>lw))||i===rows.length-1)svg.append(sv('text',{x:sx(i),y:h-8,'text-anchor':pad?'middle':i===0?'start':i===rows.length-1?'end':'middle',class:'oz-ax'},r.label))});
  const path=k=>{let d='';rows.forEach((r,i)=>{if(r[k]===null||r[k]===undefined)return;d+=(d?'L':'M')+sx(i).toFixed(1)+','+sy(r[k]).toFixed(1)});return d};
  if(hasT) svg.append(sv('path',{d:path('t'),class:'oz-tl'}));
  svg.append(sv('path',{d:path('v'),class:'oz-vl'}));
  /* Veri etiketleri: 26 noktaya kadar, sığdığı sıklıkta (son nokta ayrıca kalın) */
  const every=rows.length<=26?Math.max(1,Math.ceil((enBuyuk(rows.map(r=>ozFmt(r.v||0,mcol).length))*6+10)/((w-m.l-m.r-pad)/Math.max(1,rows.length-1)))):1;
  if(rows.length<=26) rows.forEach((r,i)=>{if(i===rows.length-1||(rows.length-1-i)%every||r.v===null||r.v===undefined)return;svg.append(sv('text',{x:sx(i),y:sy(r.v)-8,'text-anchor':'middle',class:'oz-pl'},ozFmt(r.v,mcol)))});
  const L=rows.length-1;if(rows[L].v!==null){svg.append(sv('circle',{cx:sx(L),cy:sy(rows[L].v),r:4,class:'oz-sd'}),sv('text',{x:sx(L),y:sy(rows[L].v)-10,'text-anchor':pad?'middle':'end',class:'oz-lb'},ozFmt(rows[L].v,mcol)))}
  const tip=ozTip(box);
  const hit=sv('rect',{x:m.l,y:m.t,width:w-m.l-m.r,height:h-m.t-m.b,fill:'transparent'});
  hit.addEventListener('pointermove',ev=>{const b=svg.getBoundingClientRect(),x=(ev.clientX-b.left)*w/b.width;let i=Math.round((x-m.l-pad)/((w-m.l-m.r-pad)/Math.max(1,L)));i=Math.max(0,Math.min(L,i));const r=rows[i];
    tip.show(ev,[['',r.label],[cap(mcol?mcol.name:'Değer'),ozFmt(r.v,mcol)],...(hasT&&r.t?[[OZ.tname||'Plan',ozFmt(r.t,mcol)],['Oran',ozPctTxt(r.v/r.t)]]:[])])});
  hit.addEventListener('pointerleave',()=>tip.hide());
  svg.append(hit);
  box.replaceChildren(svg,box.querySelector('.oz-tip')||'');
}
function ozFilterKey(cols,k){
  /* "A · B" anahtarını süzgeçlere çevir */
  if(cols.length===1){toggleFilter(cols[0].name,k);return}
  const p=String(k).split(' · ');if(p.length!==cols.length) return;
  cols.forEach((c,i)=>{const s=STATE.filters[c.name]||(STATE.filters[c.name]=new Set());const v=c.values.find(x=>x!==null&&String(x)===p[i]);if(v!==undefined){s.clear();s.add(v)}});
  renderAll();
}
function ozBars(box,B){
  const rows=B.rows,w=Math.max(260,box.clientWidth||400),rh=28,h=rows.length*rh+4;
  const need=enBuyuk(rows.map(r=>String(r.k).length))*7+10,lw=Math.max(60,Math.min(need,w*(w>520?.42:.36))),nch=Math.floor((lw-8)/7),rw=B.rows.some(r=>r.ch!==null&&r.ch!==undefined)?118:Math.max(66,enBuyuk(rows.map(r=>ozFmt(r.v,B.mcol).length))*6.6+16);
  /* "Diğer (150)" ölçeği belirlemez; sığmıyorsa kesik çizilir */
  const mx=enBuyuk(rows.filter(r=>!r.other).map(r=>Math.max(r.v||0,r.t||0)))||1,sx=v=>lw+Math.min(1,Math.max(0,v||0)/mx)*(w-lw-rw);
  const sel=STATE.filters[B.col.name],tip=ozTip(box);
  const svg=sv('svg',{viewBox:`0 0 ${w} ${h}`,role:'img','aria-label':`${B.col.name} kırılımı`,class:'oz-svg'});
  rows.forEach((r,i)=>{
    const y=i*rh+2,on=!sel||!sel.size||sel.has(r.k);
    const lab=String(r.k);
    svg.append(sv('text',{x:0,y:y+rh/2+4,class:'oz-lb'},sv('title',null,lab),lab.length>nch?lab.slice(0,nch-1).trimEnd()+'…':lab));
    const bar=sv('rect',{x:lw,y:y+6,width:Math.max(1,sx(r.v)-lw),height:rh-12,rx:2,class:'oz-bar'+(r.other?' oz-other':'')+(on?'':' oz-off'),tabindex:r.other?null:0,role:r.other?null:'button','aria-label':`${lab}: ${ozFmt(r.v,B.mcol)}`});
    if(!r.other){const go=()=>toggleFilter(B.col.name,r.k);bar.addEventListener('click',go);bar.addEventListener('keydown',e=>{if(e.key==='Enter'||e.key===' '){e.preventDefault();go()}})}
    if(r.other&&r.v>mx){const x=sx(r.v)-26;bar.setAttribute('width',Math.max(1,x-lw));svg.append(sv('rect',{x:x+6,y:y+6,width:20,height:rh-12,rx:2,class:'oz-bar oz-other'}))}
    bar.addEventListener('pointermove',ev=>tip.show(ev,[['',lab],['Değer',ozFmt(r.v,B.mcol)],...(r.t?[[OZ.tname||'Plan',ozFmt(r.t,B.mcol)]]:[]),...(r.ch!==null&&r.ch!==undefined?[['Kıyasa göre',ozSignPct(r.ch)]]:[])]));
    bar.addEventListener('pointerleave',()=>tip.hide());
    svg.append(bar);
    if(r.t) svg.append(sv('line',{x1:sx(r.t),x2:sx(r.t),y1:y+3,y2:y+rh-3,class:'oz-target'}));
    const t=sv('text',{x:w-rw+8,y:y+rh/2+4,class:'oz-lb'},ozFmt(r.v,B.mcol));
    if(r.ch!==null&&r.ch!==undefined) t.append(sv('tspan',{dx:8,class:'oz-'+ozGood(r.ch,B.low)},ozSignPct(r.ch)));
    svg.append(t);
  });
  box.replaceChildren(svg,box.querySelector('.oz-tip')||'');
}
function ozDiverge(box,C,mcol,low){
  const rows=C.rows,w=Math.max(260,box.clientWidth||400),rh=28,h=rows.length*rh+4,lw=Math.max(60,Math.min(enBuyuk(rows.map(r=>String(r.k).length))*7+10,w*(w>520?.4:.36))),nch=Math.floor((lw-8)/7),vw=70;
  const mx=enBuyuk(rows.map(r=>Math.abs(r.d)))||1,sx=v=>lw+vw+(v+mx)/(2*mx)*(w-lw-2*vw),tip=ozTip(box);
  const svg=sv('svg',{viewBox:`0 0 ${w} ${h}`,role:'img','aria-label':C.title,class:'oz-svg'});
  svg.append(sv('line',{x1:sx(0),x2:sx(0),y1:0,y2:h,class:'oz-zero'}));
  rows.forEach((r,i)=>{
    const y=i*rh+2,lab=String(r.k);
    svg.append(sv('text',{x:0,y:y+rh/2+4,class:'oz-lb'},sv('title',null,lab),lab.length>nch?lab.slice(0,nch-1).trimEnd()+'…':lab));
    const bar=sv('rect',{x:Math.min(sx(0),sx(r.d)),y:y+6,width:Math.max(1,Math.abs(sx(r.d)-sx(0))),height:rh-12,rx:2,class:'oz-d '+(r.other?'oz-other':'oz-'+ozGood(r.d,low)),tabindex:r.other?null:0,role:r.other?null:'button','aria-label':`${lab}: ${ozSignVal(r.d,mcol)}`});
    if(!r.other){const go=()=>ozFilterKey(C.cols,r.k);bar.addEventListener('click',go);bar.addEventListener('keydown',e=>{if(e.key==='Enter'||e.key===' '){e.preventDefault();go()}})}
    bar.addEventListener('pointermove',ev=>tip.show(ev,[['',lab],['Şimdi',ozFmt(r.now,mcol)],['Kıyas',ozFmt(r.prev,mcol)],['Fark',ozSignVal(r.d,mcol)]]));
    bar.addEventListener('pointerleave',()=>tip.hide());
    svg.append(bar,sv('text',{x:r.d>=0?sx(r.d)+6:sx(r.d)-6,y:y+rh/2+4,'text-anchor':r.d>=0?'start':'end',class:'oz-ax'},ozSignVal(r.d,mcol)));
  });
  box.replaceChildren(svg,box.querySelector('.oz-tip')||'');
}

/* ---------- Rol şeridi: programın anladığı, kullanıcı düzeltir ---------- */
const OZ_PROFILE_TR={zaman:'Zamana yayılan kayıtlar',stok:'Kalem kalem durum listesi',liste:'Liste'},OZ_PROFILE_EN={zaman:'Records over time',stok:'Item-by-item status list',liste:'List'};
const OZ_PROFILE=new Proxy({},{get:(o,k)=>(LANG==='en'?OZ_PROFILE_EN:OZ_PROFILE_TR)[k],ownKeys:()=>Object.keys(OZ_PROFILE_TR),getOwnPropertyDescriptor:(o,k)=>({enumerable:true,configurable:true,value:(LANG==='en'?OZ_PROFILE_EN:OZ_PROFILE_TR)[k]})});
function ozRolesBar(R){
  const nums=STATE.columns.filter(c=>c.type==='number'),dates=STATE.columns.filter(c=>c.type==='date'),dims=STATE.columns.filter(ozIsDim);
  const set=(k,v)=>{OZ.ov[k]=v;renderOzet()};
  const sel=(label,key,cur,opts,none)=>{
    const s=el('select',{'aria-label':label,onchange:e=>set(key,e.target.value===''?null:e.target.value)});
    if(none) s.append(el('option',{value:'',text:'(yok)'}));
    opts.forEach(c=>s.append(el('option',{value:c.name,text:c.name})));
    s.value=cur?cur.name:'';
    return el('label',{class:'oz-role'},el('span',{text:label}),s);
  };
  const prof=el('select',{'aria-label':'Veri türü',onchange:e=>{OZ.ov={profile:e.target.value};renderOzet()}},Object.entries(OZ_PROFILE).map(([v,t])=>el('option',{value:v,text:t})));prof.value=R.profile;
  const items=[el('label',{class:'oz-role'},el('span',{text:'Veri türü'}),prof)];
  if(R.profile==='stok'){
    const thrOpts=STATE.columns.filter(c=>c.type==='number'||(c.type==='category'&&ozNumVals(c)));
    items.push(sel('Miktar','qty',R.qty,nums,true),sel('Değer','value',R.value,nums,true),sel('Birim (değer = miktar × birim)','price',R.price,nums,true),sel('Eşik (miktar bunun altında mı?)','minL',R.minL,thrOpts,true),sel('Kayıt tarihi (yaş hesabı)','move',R.move,dates,true),sel('İleri tarih (yaklaşan / geçen)','expiry',R.expiry,dates,true),sel('Rapor tarihi','date',R.date,dates,true),sel('Kalem','item',R.item,dims,true));
  }else{
    items.push(sel('Ana ölçü','main',R.main,nums,true));
    if(R.profile==='zaman') items.push(sel('Tarih','date',R.date,dates,false));
    items.push(sel('Plan / hedef','target',R.target,nums,true));
    const ag=el('select',{'aria-label':'Hesap',onchange:e=>set('agg',e.target.value)},[['sum','Toplam'],['mean','Ortalama']].map(([v,t])=>el('option',{value:v,text:t})));ag.value=R.agg==='mean'?'mean':'sum';
    items.push(el('label',{class:'oz-role'},el('span',{text:'Hesap'}),ag));
  }
  const d1=el('select',{'aria-label':'Kırılım',onchange:e=>{const rest=R.dims.map(c=>c.name).filter(n=>n!==e.target.value);OZ.ov.dims=e.target.value?[e.target.value,...rest]:rest;renderOzet()}},el('option',{value:'',text:'(otomatik)'}),...dims.filter(c=>c.uniq<=200&&c.uniq>=2).map(c=>el('option',{value:c.name,text:c.name})));
  d1.value=R.dims[0]?R.dims[0].name:'';
  items.push(el('label',{class:'oz-role'},el('span',{text:'Ana kırılım'}),d1));
  if(Object.keys(OZ.ov).length) items.push(el('button',{class:'btn line',type:'button',text:'Otomatiğe dön',onclick:()=>{OZ.ov={};renderOzet()}}));
  return el('details',{class:'oz-roles',open:OZ.roles||null,ontoggle:e=>{OZ.roles=e.target.open}},
    el('summary',null,el('b',{text:'Program bu veriyi şöyle okudu: '}),ozRolesSummary(R),el('span',{class:'oz-fix',text:' Düzelt'})),
    el('div',{class:'oz-rolegrid'},items));
}
function ozRolesSummary(R){
  const p=[OZ_PROFILE[R.profile]];
  const L=(a,b)=>tt(a,b)+': ';if(R.profile==='stok'){if(R.qty)p.push(L('miktar','quantity')+R.qty.name);if(R.value)p.push(L('değer','value')+R.value.name);else if(R.price)p.push(L('birim','unit')+R.price.name);if(R.minL)p.push(L('eşik','threshold')+R.minL.name);if(R.move)p.push(L('kayıt tarihi','record date')+R.move.name);if(R.expiry)p.push(L('ileri tarih','forward date')+R.expiry.name);if(R.series)p.push(L('rapor tarihi','report date')+R.date.name)}
  else{if(R.main)p.push(L('ölçü','measure')+R.main.name+(R.agg==='mean'?tt(' (ortalama)',' (average)'):''));if(R.profile==='zaman'&&R.date)p.push(L('tarih','date')+R.date.name);if(R.target)p.push(L('plan','plan')+R.target.name)}
  if(R.dims[0])p.push(L('kırılım','breakdown')+R.dims.slice(0,2).map(c=>c.name).join(', '));
  return p.join(' · ')+'.';
}


/* ---------- Emin değilse sor, eminse "doğru mu?" de ---------- */
const OZ_WHY={int:['Sayılar tam sayı ve adı bir ölçü söylemiyor; numara da olabilir.','The values are whole numbers and the name does not say what they measure; they could be codes.'],
  many:['Birden çok sayı sütunu var; hangisinin bu raporun sayısı olduğunu dosya söylemiyor.','There are several number columns; the file does not say which one this report is about.'],
  small:['Dosyada az satır var; sayının ne olduğuna karar vermek için kanıt az.','The file has few rows; there is little evidence to decide what the number is.'],
  sure:['Bu bir süre; toplamı mı (duruş süresi gibi) ortalaması mı (bekleme süresi gibi) anlamlı, sayının kendisi söylemiyor.','This is a duration; whether its total or its average is meaningful cannot be told from the numbers.'],
  again:['Adayların her biriyle özetin nasıl başlayacağı aşağıda.','Below is how the summary would start with each candidate.'],
  meas:['Sayı sütunları ölçüm gibi duruyor (bir değerin çevresinde dağılıyor); toplamı anlamlı olmayabilir.','The number columns look like measurements (spread around a typical value); their total may not mean anything.'],
  unsure:['Bu sütun bir puan ya da kod gibi duruyor; toplanıp toplanmayacağı belli değil.','This column looks like a score or a code; it is unclear whether it should be summed.']};
function ozAskMain(R){
  const pick=(c,agg)=>{if(c){OZ.ov.main=c.name;OZ.ov.agg=agg;ozColLearn(c.name,agg)}else{OZ.ov.main=null}renderOzet()};
  const ex=c=>{const o=[];for(const v of c.values){if(v!==null&&!o.includes(v))o.push(v);if(o.length>=3)break}return o.map(v=>fmtNum(v)).join(', ')};
  /* Önizleme: her aday seçilseydi özetin ilk cümlesi ne olurdu? Kullanıcı soyut bir soruya cevap vermez, yanlış cümleyi görüp tanır
     ("Oda 13,9 bin, önceki aya göre %5 yüksek"). Seçim geçici yazılır, model kurulur, seçim geri alınır; hiçbir şey saklanmaz. */
  const prev=(c,agg)=>{const keep=OZ.ov,hane=OZ.hane;let t='';
    try{OZ.ov={...keep,main:c?c.name:null};if(c)OZ.ov.agg=agg;else delete OZ.ov.agg;const m=ozModel();t=ozLead(m.lead||[]).textContent.trim().split(/(?<=\.)\s/)[0]/* yalnız ilk cümle: telefonda beş aday alt alta okunur */}catch(e){t=''}
    OZ.ov=keep;OZ.hane=hane;return t};
  const lim=STATE.N>60000?2:5;
  const pv=(c,agg,k)=>{if(k>=lim) return null;const t=prev(c,agg);return t?el('p',{class:'oz-askpv',translate:'no'},el('span',{class:'caption',text:tt('Özet şöyle başlar: ','The summary would start: ')}),t):null};
  /* Dosyadan üç gerçek satır, aday sütunlar vurgulu. Sayının ne olduğunu en hızlı anlatan şey satırın içindeki yeridir:
     tarih, poliklinik ve hekimin yanında duran 368'i gören "bu oda numarası" der. Seyir çizgisi denendi, adayları ayırmadı
     (hepsinin toplamı kayıt sayısıyla birlikte inip çıkıyor). Tek tablo: aday başına ayrı tablo ekranı kalabalıklaştırır. */
  const sample=(()=>{const cc=R.conf.cands.slice(0,4),ctx=[R.date,...R.dims.slice(0,2)].filter(Boolean).filter(c=>!cc.includes(c)).slice(0,cc.length>2?2:3);
    const idx=[];for(const at of [0,.5,.999]){let i=Math.floor(STATE.N*at);while(i<STATE.N&&(idx.includes(i)||cc.every(c=>c.values[i]===null)))i++;if(i<STATE.N)idx.push(i)}
    if(!idx.length) return null;
    const cell=(c,i)=>{const v=c.values[i];return v===null||v===undefined?'':c.type==='date'?fmtDate(v):c.type==='number'?fmtNum(v):String(v)};
    return el('div',{class:'oz-asksmp'},el('p',{class:'caption',text:tt('Dosyandan üç satır; koyu sütunlar adaylar:','Three rows from your file; the bold columns are the candidates:')}),
      el('div',{class:'oz-asksc'},el('table',{class:'t oz-asktbl',translate:'no'},el('thead',null,el('tr',null,[...ctx.map(c=>el('th',{text:c.name})),...cc.map(c=>el('th',{class:'n oz-askc',text:c.name}))])),
        el('tbody',null,idx.map(i=>el('tr',null,[...ctx.map(c=>el('td',{text:cell(c,i)})),...cc.map(c=>el('td',{class:'n oz-askc',text:cell(c,i)}))]))))))})();
  const rows=R.conf.cands.map((c,k)=>{const mean=ozMeanLike(c),s=ozStats(c);
    const b=(agg,t)=>el('button',{class:'btn '+((agg==='mean')===mean?'main':'line'),type:'button',text:t,onclick:()=>pick(c,agg)});
    return el('div',{class:'oz-askrow'},el('div',{class:'oz-askinfo'},el('b',{translate:'no',text:c.name}),el('span',{class:'caption',text:' '+tt('örnek','e.g.')+': '+ex(c)+' · '+tt('toplam','sum')+' '+ozFmt(s.sum,c)+' · '+tt('ortalama','average')+' '+ozFmt(s.mean,c)}),pv(c,mean?'mean':'sum',k)),
      el('div',{class:'oz-askbtn'},b('sum',tt('Topla','Sum it')),b('mean',tt('Ortalamasını al','Average it'))))});
  rows.push(el('div',{class:'oz-askrow'},el('div',{class:'oz-askinfo'},el('b',{text:tt('Hiçbiri','None of these')}),el('span',{class:'caption',text:' '+tt('yalnız kayıtları say','just count the records')}),pv(null,null,0)),el('div',{class:'oz-askbtn'},el('button',{class:'btn line',type:'button',text:tt('Kayıtları say','Count records'),onclick:()=>pick(null)}))));
  /* Aday çoksa ekran dolmasın: en olası iki aday açık, gerisi "Öteki adaylar" altında; "Hiçbiri" hep görünür */
  const none=rows.pop(),ac=rows.length>3?2:rows.length,first=rows.slice(0,ac),more=rows.slice(ac); /* tek aday için "Öteki adaylar (1)" açtırmak boşa tıktır */
  const body=[sample,...first,more.length?el('details',{class:'oz-askmore',open:OZ.askMore||null,ontoggle:e=>{OZ.askMore=e.target.open}},el('summary',{text:tt(`Öteki adaylar (${more.length})`,`Other candidates (${more.length})`)}),more):null,none];
  return el('section',{class:'oz-ask',role:'group','aria-label':tt('Ana sayı seçimi','Main number')},
    el('h2',{class:'oz-title',text:tt('Bu raporun ana sayısı hangisi?','Which number is this report about?')}),
    el('p',{class:'caption',text:tt(OZ_WHY[R.conf.why][0]+' Özeti yanlış sayıyla kurmamak için soruyorum; seçimin aynı yapıdaki dosyada hatırlanır.',OZ_WHY[R.conf.why][1]+' I am asking so the summary is not built on the wrong number; your choice is remembered for files with the same layout.')}),
    body);
}
/* Güvenli açılışta özetin üstündeki seçenek satırı: en olası üç aday tek dokunuşla ana sayı olur, seçim hatırlanır */
function ozSafeStrip(R){
  const S=R.safe,pick=(c,agg)=>{OZ.ov.main=c.name;OZ.ov.agg=agg;ozColLearn(c.name,agg);renderOzet()};
  const chip=c=>{const mean=ozMeanLike(c);return el('button',{class:'btn line oz-safec',type:'button',translate:'no',text:`${c.name} ${mean?tt('ortalaması','average'):tt('toplamı','sum')}`,onclick:()=>pick(c,mean?'mean':'sum')})};
  return el('div',{class:'oz-safe oz-np',role:'group','aria-label':tt('Ana sayı seçimi','Main number')},
    el('p',{class:'caption'},el('b',{text:tt('Bu özet kayıt sayısıyla açıldı. ','This summary opened on the record count. ')}),tt(OZ_WHY[S.why][0]+' Raporun sayısı bunlardan biriyse seç; seçimin hatırlanır.',OZ_WHY[S.why][1]+' If the report is about one of these, pick it; your choice is remembered.')),
    el('div',{class:'oz-safebtn'},S.cands.slice(0,3).map(chip),el('button',{class:'btn line',type:'button',text:tt('Öteki seçenekler','More options'),onclick:()=>{OZ.pickAgain=true;renderOzet()}})));
}
function ozConfirmLine(R){
  /* Ana sayıyı kullanıcı seçtiyse: neyi seçtiği yazar, tek tıkla öteki adaylara dönülür */
  if(!R.tpl&&R.profile!=='stok'&&!STATE.tidy&&!STATE.ind&&('main' in OZ.ov)){
    const ad=R.main?`${R.main.name} ${R.agg==='mean'?tt('ortalaması','average'):tt('toplamı','sum')}`:tt('kayıt sayısı','record count');
    return el('p',{class:'caption oz-np oz-confirm oz-chosen'},tt(`Ana sayı senin seçimin: ${ad}. `,`Main number is your choice: ${ad}. `),
      el('button',{class:'btn line',type:'button',text:tt('Başka sayı seç','Pick another'),onclick:()=>{delete OZ.ov.main;delete OZ.ov.agg;OZ.pickAgain=true;renderOzet()}}));
  }
  if(!R.conf||!R.conf.ok||R.tpl||R.profile==='stok'||!R.main||('main' in OZ.ov)||STATE.tidy||STATE.ind) return null;
  /* Sütun adından hatırlandıysa yeniden sorulmaz; neden bu sayının geldiği yazar, tek tıkla değiştirilir */
  if(R.known) return el('p',{class:'caption oz-np oz-confirm oz-known'},tt(`Ana sayı: ${R.main.name} ${R.agg==='mean'?'ortalaması':'toplamı'}. Bu sütun adı için daha önce böyle seçmiştin. `,`Main number: ${R.agg==='mean'?'average':'sum'} of ${R.main.name}. You chose this for this column name before. `),
    el('button',{class:'btn line',type:'button',text:tt('Başka sayı seç','Pick another'),onclick:()=>{OZ.pickAgain=true;renderOzet()}}),' ',
    el('button',{class:'btn line',type:'button',text:tt('Hatırlananları unut','Forget remembered columns'),onclick:()=>{ozColForget();renderOzet()}}));
  return el('p',{class:'caption oz-np oz-confirm'},tt(`Ana sayı olarak ${R.main.name} ${R.agg==='mean'?'ortalamasını':'toplamını'} aldım. Doğru mu? `,`I used the ${R.agg==='mean'?'average':'sum'} of ${R.main.name} as the main number. Is that right? `),
    el('button',{class:'btn line',type:'button',text:tt('Evet, doğru','Yes'),onclick:()=>{OZ.ov.main=R.main.name;OZ.ov.agg=R.agg;ozColLearn(R.main.name,R.agg);renderOzet()}}),' ',
    el('button',{class:'btn line',type:'button',text:tt('Değiştir','Change'),onclick:()=>{OZ.roles=true;renderOzet();const d=document.querySelector('.oz-roles');if(d)d.scrollIntoView({block:'nearest'})}}));
}
/* ---------- Sayfa ---------- */
function ozLead(parts){
  parts=parts.filter(x=>!(Array.isArray(x)&&!x[0]));
  if(parts.length&&Array.isArray(parts[0])) parts[0]=[cap(parts[0][0])];
  return el('p',{class:'oz-lead'},parts.map(x=>Array.isArray(x)?x[0]:el(x.strong?'b':'span',{class:x.cls?'oz-'+x.cls:null,text:x.v})));
}
function renderOzet(){
  const box=$('ozetPanel');if(!box||MODE!=='ozet') return;
  let m;
  try{m=ozModel()}catch(err){console.error(err);box.replaceChildren(el('p',{class:'finding',text:tt('Özet kurulamadı: ','Summary could not be built: ')+(err.message||err)}));return}
  const R=m.R,kids=[ozModeBar()];OZ.lastR=R;OZ.drill=null;
  if(OZ.mode==='tpl'&&(OZ.edit||!OZ.tpl||!R.tpl)){kids.push(OZ.tpl?ozTplMapper():ozTplPicker());box.replaceChildren(el('div',{class:'oz'},kids));return}
  kids.push(R.tpl?ozTplBanner(R):ozRolesBar(R));
  const xlBtn=el('button',{class:'btn line oz-xl',type:'button',text:'Excel\'e aktar',title:'Bu özeti canlı formüllerle .xlsx olarak indirir; makro gerekmez.',onclick:ev=>{try{ozExportXlsx()}catch(e){console.error(e);ev.target.after(el('span',{class:'finding',text:`Excel'e aktarılamadı: ${e.message}`}))}}});
  const pdfBtn=el('button',{class:'btn line oz-pdf',type:'button',text:tt('Tek sayfa PDF','One-page PDF'),title:tt('Özeti tek A4 sayfaya sığdırıp yazdırma penceresini açar; oradan PDF olarak kaydet.','Fits the summary on one A4 page and opens the print dialog; save as PDF from there.'),onclick:()=>ozPrint()});
  const pngBtn=el('button',{class:'btn line oz-png',type:'button',text:tt('Görsel indir','Download image'),title:tt('Özeti PNG resmi olarak indirir (e-postaya ya da sunuma yapıştırmak için).','Downloads the summary as a PNG image (to paste into an e-mail or slide).'),onclick:ev=>ozPng(ev.currentTarget)});
  const cpBtn=el('button',{class:'btn line oz-copy',type:'button',text:tt('Metni kopyala','Copy text'),title:tt('Özeti e-postaya ya da Teams mesajına yapıştırılacak düz metin olarak kopyalar.','Copies the summary as plain text to paste into an e-mail or Teams message.'),onclick:ev=>ozCopy(m,R,ev.currentTarget)});
  const edBtn=el('button',{class:'btn line oz-edit',type:'button','aria-expanded':OZ.meta?'true':'false',text:tt('Başlık ve yorum','Title and note'),title:tt('Başlığı değiştir, altına kendi yorumunu yaz; Excel, PDF, görsel ve metin çıktısına girer.','Change the title and add your own note; both go into the Excel, PDF, image and text output.'),onclick:()=>{OZ.meta=!OZ.meta;renderOzet();if(OZ.meta){const t=$('ozTitleInp');if(t)t.focus()}}});
  if(OZ.pickAgain&&R.safe){R.conf={ok:false,why:R.safe.why,cands:R.safe.cands}}
  else if(OZ.pickAgain&&R.conf&&R.conf.ok&&R.main&&!('main' in OZ.ov)&&!R.tpl&&R.profile!=='stok'){
    const nums=STATE.columns.filter(c=>c.type==='number'&&c.uniq>1&&c!==R.main).sort((a,b)=>(nonAdd(a)?1:0)-(nonAdd(b)?1:0)||Math.abs(ozStats(b).sum)-Math.abs(ozStats(a).sum));
    R.conf={ok:false,why:'again',cands:[R.main,...nums].slice(0,5)};
  }
  OZ.pickAgain=false;
  if(R.conf&&!R.conf.ok&&!R.tpl){kids.pop();/* "şöyle okudu" satırı soru sorulurken gösterilmez: henüz okumadı */kids.push(ozAskMain(R));box.replaceChildren(el('div',{class:'oz'},kids));return}
  OZ.cur=m.cur||0;const note=ozNoteGet();
  kids.push(el('header',{class:'oz-head'},el('div',{class:'oz-titlebar'},el('h2',{class:'oz-title',translate:'no',text:ozTitle(R)}),el('div',{class:'oz-acts oz-np'},xlBtn,pdfBtn,pngBtn,cpBtn,edBtn)),OZ.meta?ozMetaForm(R):null,ozLead(m.lead||[]),note?el('p',{class:'oz-note',translate:'no',text:note}):null));
  {const er=(STATE.notes||[]).filter(n=>n.err);if(er.length) kids.push(el('div',{class:'oz-audit',role:'note'},el('b',{text:tt('Toplam eksik olabilir. ','The total may be incomplete. ')}),er.map(n=>`${n.k} ${n.t}`).join(' ')))}
  const aud=auditEl(),curE=currencyEl(),prt=partsEl();if(prt) kids.push(prt);if(curE) kids.push(curE);if(aud) kids.push(aud);
  const hist=ozHistNote(m);if(hist) kids.push(hist);
  if(R.safe) kids.push(ozSafeStrip(R));
  {const ok=ozConfirmLine(R);if(ok) kids.push(ok)}
  /* Sonuç cümlesinden hemen sonra sayılar gelir; açıklamalar tek satırda kartların altındadır */
  const altNot=[...m.notes,...(R.notes&&R.notes.length?[tt('Program şunları fark etti: ','The program noticed: ')+R.notes.join(' ')]:[])];
  if(STATE.outDropped) kids.push(el('p',{class:'caption oz-out',text:ozOutNote()}));
  const cardEl=(c,i)=>{
    const e=el('div',{class:'oz-card'+(c.rows?' oz-cardx':'')},
      el('div',{class:'oz-cl'},el('span',{text:c.l}),el('span',{text:c.w})),
      el('div',{class:'oz-cv',text:c.v}),
      /* Excel kartıyla aynı yazım: ▼ −%11,2 önceki aya göre */
      c.d?el('div',{class:'oz-cd'},el('b',{class:'oz-'+c.d[2],text:(/^[−-]/.test(String(c.d[1]))?'▼ ':/^\+/.test(String(c.d[1]))?'▲ ':'')+c.d[1]}),' '+(LANG==='en'?String(c.d[0]).trim():String(c.d[0]).trim().replace(/^./,ch=>ch.toLocaleLowerCase('tr')))):el('div',{class:'oz-cd'}),
      ozSpark(c.spark));
    if(c.rows){e.setAttribute('role','button');e.setAttribute('tabindex','0');e.setAttribute('aria-expanded','false');
      e.setAttribute('aria-label',c.l+': '+c.v+'. '+tt('Bu sayının hangi satırlardan geldiğini göster','Show which rows this number comes from'));
      e.addEventListener('click',()=>ozDrillOpen(e,c,i));e.addEventListener('keydown',ev=>{if(ev.key==='Enter'||ev.key===' '){ev.preventDefault();ozDrillOpen(e,c,i)}});}
    return e};
  kids.push(el('div',{class:'oz-cards'+(m.cards.length<3?' oz-few':'')},m.cards.map(cardEl)));
  if(altNot.length) kids.push(el('p',{class:'caption',text:altNot.join(' ')}));
  if(m.cards.some(c=>c.rows)) kids.push(el('p',{class:'caption oz-np',text:tt('Bir karta tıklayınca o sayının hangi satırlardan ve nasıl hesaplandığı görünür.','Click a card to see which rows the number comes from and how it was calculated.')}));
  if(m.manOk) kids.push(ozManRow(m));
  const later=[],indT=indicatorTable();if(indT) kids.push(indT);
  if(m.trend&&m.trend.rows.length>1){const b=el('div',{class:'oz-chart'}),hasT=m.trend.rows.some(r=>r.t);kids.push(el('section',{class:'oz-sec'},el('h3',{text:m.trend.title}),hasT?el('p',{class:'caption oz-legend'},el('i',{class:'oz-lv'}),(R.main?R.main.name:'')+' ',el('i',{class:'oz-lt'}),R.target?R.target.name:'Plan'):null,b));later.push(()=>ozLine(b,m.trend,R.profile==='stok'?(R.value||R.price||R.qty):R.main))}
  const two=[];
  if(m.change&&m.change.rows.length){const b=el('div',{class:'oz-chart'});two.push(el('section',{class:'oz-sec'},el('h3',{text:'Ne değişti?'}),el('p',{class:'caption'},cap(m.change.title)+'.',el('span',{class:'oz-np',text:tt(' Çubuğa tıklayınca sayfa o seçime göre süzülür.',' Click a bar to filter the page to it.')})),b));later.push(()=>ozDiverge(b,m.change,R.main,R.low))}
  if(m.abc){const t=el('table',{class:'t oz-t'},el('thead',null,el('tr',null,['Sınıf','Kalem','Değer','Pay'].map((h,i)=>el('th',{class:i?'n':'',text:h})))),el('tbody',null,m.abc.rows.map(r=>el('tr',null,el('td',{text:r.k}),el('td',{class:'n',text:fmtInt(r.n)}),el('td',{class:'n',text:ozFmt(r.v,m.abc.vcol)}),el('td',{class:'n',text:ozPctTxt(r.p)})))));
    two.push(el('section',{class:'oz-sec'},el('h3',{text:'ABC sınıfları'}),el('p',{class:'caption',text:'Kalemler büyüklüğe göre sıralandı: toplamın ilk %80’i A, sonraki %15’i B, kalanı C.'}),t))}
  const alertBox=el('div',{class:'oz-alerts'});
  if(m.alerts.length) m.alerts.forEach(a=>alertBox.append(el('div',{class:'oz-alert'},el('span',{class:'oz-dot oz-'+a.s}),el('b',{text:String(a.k)}),el('p',null,a.t+(LANG==='en'&&/^vs /.test(a.m)?' ':'. ')+a.m,el('b',{text:a.v})))));
  else alertBox.append(el('p',{class:'caption',text:'Eşiği aşan bir durum yok.'}));
  two.push(el('section',{class:'oz-sec'},el('h3',{text:'Dikkat edilecekler'+(m.alertCount>6?` (ilk 6 / ${fmtInt(m.alertCount)})`:'')}),alertBox));
  if(two.length) kids.push(el('div',{class:'oz-two'},two));
  if(m.breaks&&m.breaks.length){
    kids.push(el('div',{class:'oz-three'},m.breaks.map(B=>{const b=el('div',{class:'oz-chart'});later.push(()=>ozBars(b,B));return el('section',{class:'oz-sec'},el('h3',{text:cap(B.col.name)}),b)})));
  }
  if(m.table){
    const T=m.table;
    const tb=el('tbody',null,T.rows.map(r=>{
      const tds=[el('td',{text:String(r.k)}),el('td',{class:'n',text:ozFmt(r.v,T.mcol)})];
      if(T.q) tds.push(el('td',{class:'n',text:T.q.pct?ozPctTxt(r.q):ozFmt(r.q,null)}));
      if(T.target) tds.push(el('td',{class:'n',text:ozFmt(r.t,T.mcol)}),el('td',{class:'n'},el('span',{class:'oz-pill oz-notr',text:ozPctTxt(r.g)})));
      if(T.cmp) tds.push(el('td',{class:'n oz-'+ozGood(r.ch,T.low),text:ozSignPct(r.ch)}));
      return el('tr',{tabindex:0,onclick:()=>ozFilterKey(T.cols,r.k),onkeydown:e=>{if(e.key==='Enter')ozFilterKey(T.cols,r.k)}},tds);
    }));
    kids.push(el('section',{class:'oz-sec oz-np'},el('h3',{text:'Detay'}),el('p',{class:'caption',text:'Satıra tıklayınca sayfa o seçime göre süzülür.'}),el('div',{class:'tw'},el('table',{class:'t oz-t'},el('thead',null,el('tr',null,T.head.map((h,i)=>el('th',{class:i?'n':'',text:h})))),tb))));
  }
  if(m.stockTable){
    const T=m.stockTable;
    kids.push(el('section',{class:'oz-sec oz-np'},el('h3',{text:'Kalem detayı'}),el('p',{class:'caption',text:'İşaretli kalemler önce, sonra büyüklüğe göre. İlk 30 kalem.'}),el('div',{class:'tw'},el('table',{class:'t oz-t'},
      el('thead',null,el('tr',null,T.head.map((h,i)=>el('th',{class:i&&T.rows.length&&/^[−\d₺$€%\-]/.test(String(T.rows[0].cells[i]))?'n':null,text:h})))),
      el('tbody',null,T.rows.map(r=>el('tr',null,r.cells.map((c,i)=>el('td',{class:i&&/^[−\d₺$€%\-]/.test(String(c))?'n':null,text:String(c)})),el('td',null,r.st.map(([t,c])=>el('span',{class:'oz-pill oz-'+c,text:t}))))))))));
  }
  box.replaceChildren(el('div',{class:'oz'},kids));
  later.forEach(f=>f());
}
