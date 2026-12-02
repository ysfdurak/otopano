'use strict';
/* ---------- Sütun seçimi: önce değer, sonra başlık ----------
   Hazır panolar, raporlar ve otomatik pano sütun seçerken iki kaynağa birlikte bakar:
   1) Değer: sütunun rolü verinin kendisinden çıkar (ana ölçü, plan/hedef, miktar, birim değer,
      ortalaması alınan ölçü, kırılım gücü, yaş aralığı, az değerli durum sütunu).
   2) Başlık: kelime ipucu yalnız değeri aynı role uyan adaylar arasında sırayı belirler ya da
      değer kontrolü tek başına yetmediğinde daha gevşek bir değer kontrolünü yeterli kılar.
   Başlık tek başına bir sütunu seçtiremez; değeri role uymayan sütun adı ne olursa olsun seçilmez.
   Böylece başlıksız ya da "Sütun1, Sütun2" gibi verilerde de aynı pano kurulur, iyi adlandırılmış
   verilerde ise eşit adaylar arasında kullanıcının kastettiği sütun öne geçer. */
let RP_CACHE=null,RP_KEY=null,RP_OV=null;
function rpRoles(){
  if(typeof ozRoles!=='function'||!STATE.columns) return null;
  const ov=typeof OZ!=='undefined'?JSON.stringify(OZ.ov||{}):'';
  if(RP_KEY!==STATE.columns||RP_OV!==ov){RP_KEY=STATE.columns;RP_OV=ov;try{RP_CACHE=ozRoles()}catch(e){RP_CACHE=null}}
  return RP_CACHE;
}
const rpHint=(c,words)=>!!(c&&words&&words.length&&tokens(c.name).some(t=>words.some(w=>t.startsWith(w))));
/* Aday listesinden: ipucu kelimeleri öncelik sırasıyla denenir; hiçbiri uymazsa değer sırasındaki ilk aday */
const rpFirst=(cands,words)=>{for(const w of words||[]){const c=cands.find(x=>rpHint(x,[w]));if(c)return c}return cands[0]||null};

/* Ölçü rolleri. money: ana ölçü (tutar gibi), qty: tam sayılı miktar, level: ortalaması alınan
   (ücret, süre, yaş, fiyat), value: stok değeri ya da ana ölçü */
function rpMeasureCands(role){
  const M=rankColumns().measures,R=rpRoles();
  if(!M.length) return [];
  const ref=new Set([R&&R.target,R&&R.minL&&STATE.byName.get(R.minL.name)].filter(Boolean));
  const pool=M.filter(c=>!ref.has(c));
  const intOk=c=>ozStats(c).int>=0.95&&!ozRate(c);
  let c=[];
  if(role==='qty') c=[R&&R.qty,...pool.filter(intOk)];
  else if(role==='level') c=pool.filter(x=>ozMeanLike(x)||(ozStats(x).min>0&&ozStats(x).cv<0.6&&!intOk(x)));
  else{
    /* Ana ölçü ve onunla aynı büyüklükte (toplamı en az onda biri) toplanan ölçüler: başlık ipucu yalnız bunlar arasında seçer */
    const lead=role==='value'?(R&&(R.value||R.main)):(R&&R.main),ls=lead?Math.abs(ozStats(lead).sum):0;
    const peer=x=>ls>0&&x.agg==='sum'&&!ozRate(x)&&Math.abs(ozStats(x).sum)>=ls*0.1;
    c=[lead,...pool.filter(peer)];
  }
  c=[...new Set(c.filter(Boolean))].filter(x=>pool.includes(x)||x===(R&&R.main)||x===(R&&R.value));
  return c.length?c:pool.length?pool:M;
}
function pickM(words,role){return rpFirst(rpMeasureCands(role||'money'),words)}

/* Kırılım rolleri. group: az değerli, ana ölçüyü en iyi açıklayan (bölge, kategori);
   entity: çok değerli kalem (ürün, müşteri); status: 2-8 değerli durum */
function rpDimCands(role){
  const D=rankColumns().dims,R=rpRoles();
  if(!D.length) return [];
  if(role==='entity'){const e=[R&&R.item,...D.filter(c=>c.uniq>20)].filter(Boolean);return e.length?[...new Set(e)]:D}
  if(role==='status'){const s=D.filter(c=>c.uniq>=2&&c.uniq<=8);return s.length?s:D}
  const g=D.filter(c=>c.uniq<=30&&c!==(R&&R.item));
  return g.length?g:D;
}
function pickD(words,role){return rpFirst(rpDimCands(role||'group'),words)}

/* Plan / hedef / bütçe: değerden (çok güçlü ilişki, yakın toplam, daha yuvarlak sayılar) bulunur.
   Değer kontrolü tek başına yetmezse, adı plan gibi olan sütun daha gevşek değer kontrolünü geçerse kabul edilir. */
const RP_GOAL_W=['hedef','butce','plan','target','budget','forecast','tahmin','kota','quota'];
function rpGoal(m){
  const R=rpRoles(),M=rankColumns().measures;
  if(R&&R.target&&R.target!==m&&(!m||R.main===m||!R.main)) return R.target;
  if(!m) return null;
  const sm=ozStats(m);
  const ok=c=>{if(c===m||ozRate(c))return false;const s=ozStats(c);if(!sm.sum||!s.sum)return false;
    const q=s.sum/sm.sum,r=ozCorrN(c,m);return q>=0.3&&q<=3&&r!==null&&r>=0.6};
  return M.find(c=>rpHint(c,RP_GOAL_W)&&ok(c))||null;
}
/* Yaş: tam sayı, 14-80 arası, ortalama 20-60. Adı yaş ise 0-120 aralığı yeterli */
function rpAge(){
  const nums=STATE.columns.filter(c=>c.type==='number'&&c.uniq>=5);
  const s=c=>ozStats(c),strict=c=>s(c).int>=0.95&&s(c).min>=14&&s(c).max<=80&&s(c).mean>=20&&s(c).mean<=60;
  const loose=c=>rpHint(c,['yas','age'])&&s(c).min>=0&&s(c).max<=120;
  return rpFirst(nums.filter(strict),['yas','age'])||nums.find(loose)||null;
}
/* Durum sütunu: 2-8 değerli kırılım; adı durum ise öne geçer */
function rpStatus(fallback){return rpFirst(rpDimCands('status'),['durum','status','asama','stage'])||fallback||null}

/* Ölçülerin değer puanı: rankColumns bunu kullanır. Başlık en çok +3 ekler (eşitlikte ipucu). */
function rpMeasureScore(c){
  const R=rpRoles();let s=0;
  if(R){
    if(c===R.main) s+=40;
    else if(c===R.value) s+=30;
    else if(c===R.qty) s+=20;
    if(c===R.target||(R.minL&&c.name===R.minL.name)) s-=15;
  }
  if(ozRate(c)) s-=5;
  return s;
}
