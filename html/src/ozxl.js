'use strict';
/* Özet'i makrosuz, formüllü Excel dosyası olarak yazar.
   Düzen, yardımcı hücreler ve formüller Excel eklentisinin (Otooz.vba) kurduğu sayfayla aynıdır;
   böylece makro izni olmayan biri de canlı özeti Excel'de açar. Kartlar, cümle ve tablolar formüldür,
   sarı hücreler (dönem, süzgeçler) değişince yeniden hesaplanır. Uyarılar, ABC ve kalem listesi indirildiği andaki veriye göredir. */
let OZX_SHEET='Özet',OZX_DATA='Veri';
const OZX_TOTALS=new Set(['toplam','genel toplam','ara toplam','total','grand total','subtotal','sub total','sum']);
const OZX_MONTHS_TR=['Ocak','Şubat','Mart','Nisan','Mayıs','Haziran','Temmuz','Ağustos','Eylül','Ekim','Kasım','Aralık'],OZX_MONTHS_EN=['January','February','March','April','May','June','July','August','September','October','November','December'];
const ozxSer=ms=>ms/DAY+25569;
const ozxMs=s=>(s-25569)*DAY;
const ozxQ=s=>String(s).replace(/"/g,'');

function ozxBuild(){
  const R=ozCurRoles();
  OZX_SHEET=tt('Özet','Summary');OZX_DATA=tt('Veri','Data');const OZX_MONTHS=LANG==='en'?OZX_MONTHS_EN:OZX_MONTHS_TR;
  const cols=STATE.columns,N=STATE.N;
  const col=c=>c?STATE.byName.get(c.name)||null:null;
  const W=new Map(),rowH={},charts=[],valids=[],merges=[];
  const put=(r,c,o)=>W.set(r+','+c,{r,c,...o});
  const T=(r,c,s,st)=>put(r,c,{t:'s',v:String(s),s:st||{}});
  /* Sabit etiket: dile göre */
  const TL=(r,c,s,st)=>T(r,c,trS(String(s)),st);
  const V=(r,c,v,st)=>{if(v===null||v===undefined||v==='')return;put(r,c,typeof v==='number'?{t:'n',v,s:st||{}}:{t:'s',v:String(v),s:st||{}})};
  const F=(r,c,f,st)=>put(r,c,{f:String(f).replace(/^=/,''),s:st||{}});
  const sty=(r,c,s)=>{const k=r+','+c,o=W.get(k);if(o)o.s={...o.s,...s};else put(r,c,{t:'e',s})};
  const OA=(r,c)=>'$'+colLetter(c-1)+'$'+r;
  const idx=c=>cols.indexOf(c)+1;
  /* Kaynak sütun adı (eklentideki OzSrc ile aynı): ilk veri satırından son dolu satıra kadar (INDEX ile);
     Veri sayfasının altına yeni ay yapıştırılınca özet onu da hesaba katar */
  const NAMES=[],srcNm=new Map(),DQ=`'${OZX_DATA}'!`,LASTN=tt('Son_satir','Last_row');
  const nameSafe=s=>{let o=String(s).replace(/[çğıöşüÇĞİÖŞÜ]/g,ch=>'cgiosuCGIOSU'['çğıöşüÇĞİÖŞÜ'.indexOf(ch)]).replace(/[^A-Za-z0-9]/g,'_').replace(/_+/g,'_').replace(/^_|_$/g,'');return ('v_'+(o||'sutun')).slice(0,40)};
  const SrcRef=c=>{if(srcNm.has(c))return srcNm.get(c);
    if(!NAMES.length) NAMES.push({n:LASTN,ref:`1+MAX(${cols.map((x,k)=>`COUNTA(${DQ}$${colLetter(k)}$2:$${colLetter(k)}$1048576)`).join(',')})`});
    const L=colLetter(idx(c)-1),used=new Set(NAMES.map(x=>x.n.toLowerCase()));let n=nameSafe(c.name),k=1;
    while(used.has((k>1?n+'_'+k:n).toLowerCase()))k++;if(k>1)n=n+'_'+k;
    /* Addan ada başvuru sayfa adıyla: yazılmayınca gerçek Excel kitap düzeyinde arayıp #NAME? veriyor (LibreOffice buluyor) */
    NAMES.push({n,ref:`${DQ}$${L}$2:INDEX(${DQ}$${L}:$${L},'${OZX_SHEET}'!${LASTN})`});srcNm.set(c,n);return n};
  const nm=c=>c?c.name:'';
  const MUTED={color:'66757F',sz:10},INPUT={fill:'FFF7D6',unlock:1};
  /* Ham değer: tarih Excel seri gününe çevrilir */
  const raw=(c,i)=>{const v=c.values[i];if(v===null||v===undefined||v==='')return null;return c.type==='date'?ozxSer(v):v};
  const num=(c,i)=>{const v=raw(c,i);return typeof v==='number'&&isFinite(v)?v:(c.type!=='date'&&v!==null&&isFinite(Number(v))&&String(v).trim()!==''?Number(v):null)};
  const key=(c,i)=>{const v=c.values[i];if(v===null||v===undefined||v==='')return '';return c.type==='date'?fmtDate(v):String(v)};

  /* Roller (eklentiyle aynı adlar) */
  const prof=R.profile,oMain=col(R.main),oDate=col(R.date),oExp=col(R.expiry),oMove=col(R.move),oTgt=col(R.target),oMin=col(R.minL),oPrice=col(R.price),oQty=col(R.qty),oVal=col(R.value),oItem=col(R.item);
  const oDims=(R.dims||[]).map(col).filter(Boolean).slice(0,4),oND=oDims.length;
  const oExtra=(R.extra||[]).map(col).filter(Boolean).slice(0,2);
  const oAgg=R.agg;
  let oSeries=!!R.series&&prof==='stok';
  const oRats=(R.ratios||[]).slice(0,2).map(q=>({lab:q.l,num:col(q.num),den:col(q.den),pct:!!q.pct})).filter(q=>q.num&&q.den);
  /* Sayı biçimi: tam sayılı toplam virgülsüz, ötekiler iki ondalık ("64," gibi yarım biçim çıkmasın) */
  const NF=(c,agg)=>!c?'#,##0':agg!=='mean'&&ozStats(c).int>=0.95?'#,##0':'#,##0.00';
  const xAgg=new Map((R.extra||[]).map(x=>[x.name,x.agg]));
  const aggOf=c=>xAgg.get(c.name)||(ozMeanLike(c)?'mean':'sum');

  /* Ara toplam satırları */
  const skip=new Array(N).fill(false);let nSkip=0,totCol=null;
  cols.forEach(c=>{if(c.type!=='category'&&c.type!=='text')return;
    for(let i=0;i<N;i++){const v=c.values[i];if(typeof v!=='string')continue;
      if(OZX_TOTALS.has(fold(v).trim())){if(!skip[i]){skip[i]=true;nSkip++}if(!totCol)totCol=c}}});
  /* Farklı para birimleri: dosya seçili para birimiyle açılır, süzgeç hücresi ona ayarlanır */
  const curC0=STATE.cur&&col(STATE.byName.get(STATE.cur.name)),curSel=curC0?[...(STATE.filters[STATE.cur.name]||[])]:[],curV=curSel.length===1?curSel[0]:null;
  if(curV!==null) for(let i=0;i<N;i++) if(curC0.values[i]!==curV) skip[i]=true;

  /* Biçim parçaları (yerel ayardan bağımsız) */
  const SFX=LANG==='en'?['M','K']:[' Mn',' bin'];
  const FN=a=>`IF(ABS(${a})>=1E6,FIXED(${a}/1E6,${OZ.hane})&"${SFX[0]}",IF(ABS(${a})>=1E4,FIXED(${a}/1E3,1)&"${SFX[1]}",FIXED(${a},IF(ABS(${a})<100,1,0))))`;
  const FP=(a,signed)=>LANG==='en'?(signed?`IF(${a}>=0,"+","−")&FIXED(ABS(${a})*100,1)&"%"`:`FIXED(${a}*100,1)&"%"`):(signed?`IF(${a}>=0,"+","−")&"%"&FIXED(ABS(${a})*100,1)`:`"%"&FIXED(${a}*100,1)`);
  const FSN=a=>`IF(${a}>0,"+",IF(${a}<0,"−",""))&`+FN(`ABS(${a})`);
  const FD=(a,g)=>{const m=`CHOOSE(MONTH(${a}),${OZX_MONTHS.map(x=>'"'+x+'"').join(',')})`;
    if(g==='year') return `YEAR(${a})`;
    if(g==='quarter') return LANG==='en'?`YEAR(${a})&" Q"&INT((MONTH(${a})+2)/3)`:`YEAR(${a})&" Ç"&INT((MONTH(${a})+2)/3)`;
    if(g==='month') return `${m}&" "&YEAR(${a})`;
    if(g==='week') return LANG==='en'?`"week of "&DAY(${a})&" "&${m}&" "&YEAR(${a})`:`DAY(${a})&" "&${m}&" "&YEAR(${a})&" haftası"`;
    return `DAY(${a})&" "&${m}&" "&YEAR(${a})`};
  const ValF=(yRef,agg,crit)=>!yRef||agg==='count'?`COUNTIFS(${crit})`:agg==='mean'?`IFERROR(AVERAGEIFS(${yRef},${crit}),0)`:`SUMIFS(${yRef},${crit})`;
  /* Excel ölçütü de metin hücreyi de sayıya çevirir, 15 haneden sonrasını atar: 1E5 ile 10E4, 012 ile 12, son hanesi farklı iki SSCC birlikte toplanır.
     Böyle sütunda ölçüt metin aranır; düz yazılan kod (12) hücrede sayı da olabilir, "=" ile aranır, 012 ve 12E2 dışarıda kalır (eklentideki eşi: ExpCrit) */
  const ExpCrit=k=>{const t=`IF(IFERROR(OR(${k}=""&--${k},ISERROR(--(${k}&0))),FALSE),`;return [`${t}"="&${k},SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(${k},"~","~~"),"*","~*"),"?","~?")&"*")`,
    `${t}IF(ISNUMBER(FIND("E",${k})),"<>"&REPT("?",RIGHT(${k},2)+1),"<>*e*"),REPT("?",LEN(${k})))`,`${t}IF(AND(LEFT(${k})="0",LEN(${k})>1),"<>"&CHAR(1),"<>0?*"),"*")`]};
  const expCol=new Map(),isExp=c=>{if(!expCol.has(c))expCol.set(c,c.type!=='date'&&c.type!=='number'&&(c.values.some(v=>typeof v==='string'&&expCode(v))||twinCodes(c.values)));return expCol.get(c)};
  const CatCrit=(c,cell)=>{const x=SrcRef(c);return isExp(c)?ExpCrit(cell).map(k=>`${x},${k}`).join(','):`${x},"="&${cell}`};
  const PerCrit=(dRef,a,b)=>`${dRef},">="&${a},${dRef},"<"&${b}`;
  const Delta=(a,b,word)=>`=IF(N(${b})=0,"",IF(${a}>=${b},"▲ ","▼ ")&${FP(a+'/'+b+'-1',true)}&" ${word}")`;

  /* cF: kartın altındaki "Hesap" satırı (sayının nereden geldiği) */
  /* Kart görünümü (eklentideki OzCard ile aynı): üstte ince renkli çizgi, küçük başlık, büyük sayı, altında karşılaştırma.
     when: kart yalnız bu koşulda görünür (elle hedef girilmeden boş kart durmasın) */
  const CARDBG='F4F7F9',CFS=[];
  const card=(i,lbl,subF,f,fmt,dF,cF,when)=>{
    const c=2+(i-1)*3;
    const CS={color:'8A979F',sz:8,wrap:1,v:'top',h:'left',in:1};
    if(cF){if(String(cF).startsWith('='))F(12,c,cF,CS);else T(12,c,cF,CS)}
    if(when)F(8,c,`=IF(${when},"${ozxQ(lbl)}","")`,{color:'66757F',sz:10});else T(8,c,lbl,{color:'66757F',sz:10});
    const SB={color:'8A979F',sz:9};
    if(String(subF).startsWith('=')) F(9,c,subF,SB);else T(9,c,subF,SB);
    F(10,c,f,{fmt,sz:20,b:1,h:'left',in:1,color:'1F2D3A'});merges.push(`${colLetter(c-1)}10:${colLetter(c)}10`);
    if(dF) F(11,c,dF,{color:'3F4E59',sz:10});
    if(when) CFS.push({ref:`${colLetter(c-1)}8:${colLetter(c)}12`,f:when});
    else for(let r=8;r<=12;r++)for(let k=c;k<=c+1;k++) sty(r,k,{fill:CARDBG,...(r===8?{bt:1}:{})});
    /* Uzun başlık ve açıklama yandaki karta taşmasın: iki sütuna yayılır, kaydırılır */
    [8,9,11,12].forEach(r=>{sty(r,c,{wrap:1,v:r===8?'center':'top',h:'left',in:1});merges.push(`${colLetter(c-1)}${r}:${colLetter(c)}${r}`)});
  };
  let alertRow=14;
  const alert=txt=>{if(alertRow>18)return;TL(alertRow,2,'●',{color:'B77700'});T(alertRow,3,txt);alertRow++};
  const chart=(kind,r1,c1,r2,c2,title,x,y,y2,n2,fmt)=>charts.push({kind,r1,c1,r2,c2,title,x,y,y2,n2,fmt});
  const rng=(r1,c,r2)=>({r1,c,r2});

  /* Süzgeçler */
  const fDim=[],fCell=[],ALL=tt('(Tümü)','(All)');
  const filters=()=>{
    (curC0?[curC0,...oDims].slice(0,3):oDims.slice(0,3)).forEach((c,k)=>{
      const cc=11+k*3,lc=30+k;
      T(5,cc,nm(c),{b:1,wrap:1,v:'center',sz:9});fCell.push(OA(5,cc+1));fDim.push(c);
      const IN=isExp(c)?{...INPUT,fmt:'@'}:INPUT;T(5,cc+1,ALL,IN);if(c===curC0&&curV!==null) T(5,cc+1,String(curV),IN);T(4,lc,nm(c));T(5,lc,ALL);
      const seen=new Set();let n=0;
      for(let i=0;i<N&&n<300;i++){if(skip[i]&&c!==curC0)continue;const kk=key(c,i);if(!kk||seen.has(kk))continue;seen.add(kk);n++;
        const v=c.type==='date'?raw(c,i):c.values[i];V(5+n,lc,typeof v==='number'?v:String(v),c.type==='date'?{fmt:'dd.mm.yyyy'}:{})}
      valids.push({ref:colLetter(cc)+'5',list:`${OA(5,lc)}:${OA(5+n,lc)}`});
    });
    if(fDim.length) T(4,11,tt('Süzgeç','Filter'),MUTED);
  };
  const FS=except=>{let s='';fDim.forEach((c,k)=>{if(c!==except)for(const q of isExp(c)?ExpCrit(fCell[k]):[fCell[k]])s+=`,${SrcRef(c)},IF(${fCell[k]}="${ALL}","<>"&CHAR(1),${q})`});
    if(totCol){const r=SrcRef(totCol);s+=`,${r},"<>*toplam",${r},"<>*total"`}return s};
  const FM=except=>{let s='';fDim.forEach((c,k)=>{if(c!==except){const t=isExp(c)?'&""':'';s+=`*((${fCell[k]}="${ALL}")+(${SrcRef(c)}${t}=${fCell[k]}${t})>0)`}});
    if(totCol){const r=SrcRef(totCol);s+=`*(RIGHT(LOWER(${r}),6)<>"toplam")*(RIGHT(LOWER(${r}),5)<>"total")`}return s};

  /* Bir kırılımın tablosu ve çubuk grafiği; anahtarlar büyüklüğe göre ilk 8 */
  const brk=(dc,mRef,agg,curC,prevC,ch1,cc1,ch2,cc2,tc,inP)=>{
    const g=new Map();
    for(let i=0;i<N;i++){if(skip[i])continue;const kk=key(dc,i);if(!kk)continue;let a=g.get(kk);if(!a){a={k:kk,t:0,n:0};g.set(kk,a)}
      let y=1;if(oMain){y=num(oMain,i);if(y===null)y=0}a.t+=y;a.n++;if(!a.c){a.c=0;a.m=0}if(inP&&inP(i)){a.c+=y;a.m++}}
    let rows=[...g.values()];if(!rows.length)return;
    if(agg==='mean') rows.forEach(a=>{if(a.n)a.t/=a.n;if(a.m)a.c/=a.m});
    /* Sıra: bu dönemin değeri (grafikte görünen), eşitse tüm kayıtlar */
    rows=rows.sort((a,b)=>(b.c-a.c)||(b.t-a.t)).slice(0,8);
    const r0=57;T(r0-1,tc,nm(dc),{b:1});T(r0,tc,nm(dc),{b:1});TL(r0,tc+1,'Değer',{b:1});
    if(prevC){TL(r0,tc+2,'Kıyas',{b:1});TL(r0,tc+3,'Değişim',{b:1})}
    const bv=(base,crit)=>{base=base.replace(/^,/,'');return ValF(mRef,agg,base?base+','+crit:crit)};
    rows.forEach((a,i)=>{const rr=r0+1+i;T(rr,tc,a.k);
      F(rr,tc+1,'='+bv(curC,CatCrit(dc,OA(rr,tc))),{fmt:NF(oMain,agg)});
      if(prevC){F(rr,tc+2,'='+bv(prevC,CatCrit(dc,OA(rr,tc))),{fmt:NF(oMain,agg)});
        F(rr,tc+3,`=IF(N(${OA(rr,tc+2)})=0,"",${OA(rr,tc+1)}/${OA(rr,tc+2)}-1)`,{fmt:'+0.0%;-0.0%;0.0%'})}});
    const ttl=!oMain?tt(`${nm(dc)} bazında kayıt sayısı`,`Records by ${nm(dc)}`):agg==='mean'?tt(`${nm(dc)} bazında ortalama ${nm(oMain)}`,`Average ${nm(oMain)} by ${nm(dc)}`):tt(`${nm(dc)} bazında ${nm(oMain)}`,`${nm(oMain)} by ${nm(dc)}`);
    chart('bar',ch1,cc1,ch2,cc2,ttl,rng(r0+1,tc,r0+rows.length),rng(r0+1,tc+1,r0+rows.length),null,'');
  };

  /* ---------- Zamana yayılan kayıtlar ---------- */
  const zaman=()=>{
    const ds=[];let mn=Infinity,mx=-Infinity,stamped=true;
    for(let i=0;i<N;i++){const v=oDate.values[i];if(v===null||v===undefined)continue;const s=Math.floor(ozxSer(v));ds[i]=s;if(s<mn)mn=s;if(s>mx)mx=s;if(new Date(v).getUTCDate()!==1)stamped=false}
    const gf=grainFloor(oDate),g=gf&&!(gf==='month'&&mx-mn>3000)?gf:mx-mn<=45?'day':mx-mn<=120?'week':'month';const STEP={month:1,quarter:3,year:12};
    const pStart=x=>{const d=new Date(ozxMs(Math.floor(x)));if(g==='quarter'||g==='year')return ozxSer(periodStart(ozxMs(Math.floor(x)),g));if(g==='month')return ozxSer(Date.UTC(d.getUTCFullYear(),d.getUTCMonth(),1));if(g==='week')return Math.floor(x)-((d.getUTCDay()+6)%7);return Math.floor(x)};
    const pNext=x=>{const d=new Date(ozxMs(x));if(STEP[g])return ozxSer(Date.UTC(d.getUTCFullYear(),d.getUTCMonth()+STEP[g],1));return g==='week'?x+7:x+1};
    const nextF=a=>STEP[g]?`=EDATE(${a},${STEP[g]})`:g==='week'?`=${a}+7`:`=${a}+1`;
    if(STATE.tidy)stamped=true;let ps=[];for(let cur=pStart(mn);cur<=mx&&ps.length<1500;cur=pNext(cur))ps.push(cur);
    if(STATE.tidy){const has=new Set(ds.filter(x=>x!==undefined).map(pStart));ps=ps.filter(p=>has.has(p))}
    let e=ps.length-1,note='';const tol=g==='month'?3:1;
    if(g!=='day'&&!stamped&&e>0&&pNext(ps[e])-1-mx>tol){note=tt('Son dönem henüz tamamlanmadığı için özet bir önceki dönem üzerinden.','The last period is not complete yet, so the summary uses the one before.');e--}
    let pIdx=-1,cmpWord='';
    const e0=new Date(ozxMs(ps[e])),yi=g==='month'||g==='quarter'?ps.indexOf(ozxSer(Date.UTC(e0.getUTCFullYear()-1,e0.getUTCMonth(),1))):-1;
    if(yi>=0){pIdx=yi;cmpWord=g==='quarter'?tt('Geçen yılın aynı çeyreğine','the same quarter last year'):tt('Geçen yılın aynı ayına','the same month last year')}
    else if(e>0){pIdx=e-1;cmpWord=LANG==='en'?(g==='year'?'the previous year':g==='quarter'?'the previous quarter':g==='month'?'the previous month':g==='week'?'the previous week':'the previous day'):(g==='year'?'Önceki yıla':g==='quarter'?'Önceki çeyreğe':g==='month'?'Önceki aya':g==='week'?'Önceki haftaya':'Önceki güne')}
    const dRef=SrcRef(oDate),mRef=oMain?SrcRef(oMain):'',tRef=oTgt?SrcRef(oTgt):'',mname=oMain?nm(oMain):tt('Kayıt sayısı','Record count');
    const D={fmt:'dd.mm.yyyy'};
    T(5,2,tt('Dönem başı','Period start'));V(5,3,ps[e],{...D,...INPUT});T(5,4,tt('Dönem sonu (hariç)','Period end (excl.)'));F(5,5,nextF('$C$5'),D);
    T(5,6,tt('Kıyas başı','Compare start'));if(pIdx>=0)V(5,7,ps[pIdx],{...D,...INPUT});else sty(5,7,INPUT);
    T(5,8,tt('Kıyas sonu (hariç)','Compare end (excl.)'));F(5,9,nextF('$G$5'),D);
    T(6,2,tt('Sarı hücreleri değiştirince sayfa yeniden hesaplanır. ','Change the yellow cells and the page recalculates. ')+note,MUTED);
    filters();
    const curB=PerCrit(dRef,'$C$5','$E$5'),prevB=PerCrit(dRef,'$G$5','$I$5'),curC=curB+FS(null),prevC=prevB+FS(null);
    TL(4,27,'Hesap');TL(5,27,'Bu dönem');F(5,28,'='+ValF(mRef,oAgg,curC));
    TL(6,27,'Kıyas dönemi');if(pIdx>=0)F(6,28,'='+ValF(mRef,oAgg,prevC));else V(6,28,0);
    /* Plan sütunu yoksa elle hedef: sarı hücre (tarayıcıda girildiyse dolu gelir) */
    const manX=!oTgt&&!!oMain&&oAgg==='sum',tName=oTgt?nm(oTgt):tt('Hedef','Target');
    TL(7,27,'Plan');if(oTgt)F(7,28,`=SUMIFS(${tRef},${curC})`);else if(manX){F(7,28,'=N($C$7)');
      T(7,2,tt('Hedef','Target'));const mv=typeof ozManGet==='function'?ozManGet(ozxMs(ps[e])):null;if(mv)V(7,3,mv,{...INPUT,fmt:'#,##0'});else sty(7,3,{...INPUT,fmt:'#,##0'});
      T(7,4,tt('isteğe bağlı','optional'),MUTED)}
    else V(7,28,0);
    const CNT=c=>`COUNTIFS(${c})`,HS=tt('Hesap: ','Calc: '),RW=tt(' satır',' rows');
    TL(8,27,'Yılbaşından beri');F(8,28,'='+ValF(mRef,oAgg,PerCrit(dRef,'DATE(YEAR($C$5),1,1)','$E$5')+FS(null)));
    TL(9,27,'Geçen yıl aynı dönem');F(9,28,'='+ValF(mRef,oAgg,PerCrit(dRef,'DATE(YEAR($C$5)-1,1,1)','EDATE($E$5,-12)')+FS(null)));
    const lw=LANG==='en'?cmpWord:cmpWord.toLocaleLowerCase('tr');const VS=w=>LANG==='en'?'vs '+w:w+' göre';
    let cd=1;
    card(cd,mname+(oAgg==='mean'?tt(' (ortalama)',' (average)'):''),'='+FD('$C$5',g),'=$AB$5','#,##0',pIdx>=0?Delta('$AB$5','$AB$6',VS(lw)):'',
      `="${HS}"&${CNT(curC)}&"${RW}${oMain?(oAgg==='mean'?tt(', '+ozxQ(mname)+' ortalaması',', average of '+ozxQ(mname)):tt(', '+ozxQ(mname)+' toplamı',', sum of '+ozxQ(mname))):''}"`);
    oRats.forEach((oRat,ri)=>{if(cd>=5)return;cd++;const j=15+ri*4;
      T(j,27,oRat.lab+tt(' (pay, bu dönem)',' (numerator, this period)'));F(j,28,`=SUMIFS(${SrcRef(oRat.num)},${curC})`);
      T(j+1,27,oRat.lab+tt(' (payda, bu dönem)',' (denominator, this period)'));F(j+1,28,`=SUMIFS(${SrcRef(oRat.den)},${curC})`);
      F(j,29,`=IF(N(${OA(j+1,28)})=0,0,${OA(j,28)}/${OA(j+1,28)})`);
      if(pIdx>=0){T(j+2,27,oRat.lab+tt(' (pay, kıyas)',' (numerator, comparison)'));F(j+2,28,`=SUMIFS(${SrcRef(oRat.num)},${prevC})`);
        T(j+3,27,oRat.lab+tt(' (payda, kıyas)',' (denominator, comparison)'));F(j+3,28,`=SUMIFS(${SrcRef(oRat.den)},${prevC})`);
        F(j+1,29,`=IF(N(${OA(j+3,28)})=0,0,${OA(j+2,28)}/${OA(j+3,28)})`)}
      const rc=`="${HS}${ozxQ(nm(oRat.num))} ${tt('toplamı ÷','sum ÷')} ${ozxQ(nm(oRat.den))} ${tt('toplamı','sum')}, "&${CNT(curC)}&"${RW}"`;
      if(oRat.pct) card(cd,oRat.lab,'='+FD('$C$5',g),'='+OA(j,29),'0.00%',pIdx>=0?`=IF(N(${OA(j+1,29)})=0,"",IF(${OA(j,29)}>=${OA(j+1,29)},"▲ ","▼ ")&FIXED(ABS(${OA(j,29)}-${OA(j+1,29)})*100,2)&"${tt(' puan ',' pts ')}${VS(lw)}")`:'',rc);
      else card(cd,oRat.lab,'='+FD('$C$5',g),'='+OA(j,29),'#,##0.00',pIdx>=0?Delta(OA(j,29),OA(j+1,29),VS(lw)):'',rc);
    });
    if(oTgt&&cd<5){cd++;card(cd,mname+' / '+nm(oTgt),'='+FD('$C$5',g),'=IF(N($AB$7)=0,"",$AB$5/$AB$7)','0.0%',`=IF(N($AB$7)=0,"","${tt(ozxQ(nm(oTgt))+' ile fark ','Gap to '+ozxQ(nm(oTgt))+' ')}"&${FSN('$AB$5-$AB$7')})`,`="${HS}${ozxQ(mname)} ${tt('toplamı ÷','sum ÷')} ${ozxQ(nm(oTgt))} ${tt('toplamı','sum')}"`)}
    /* Geçen yılın yılbaşından önce başlamayan veride yılbaşı kıyası yanıltır */
    const fullPrev=mn<=ozxSer(Date.UTC(new Date(ozxMs(ps[e])).getUTCFullYear()-1,0,1));
    if(oAgg==='sum'&&g!=='day'&&g!=='year'&&cd<5){cd++;card(cd,tt('Yılbaşından beri','Year to date'),'="'+OZX_MONTHS[STATE.tidy?new Date(ozxMs(Math.max(mn,ps.find(p=>new Date(ozxMs(p)).getUTCFullYear()===e0.getUTCFullYear())))).getUTCMonth():0]+' – "&'+FD('$C$5','month'),'=$AB$8','#,##0',fullPrev?Delta('$AB$8','$AB$9',tt('geçen yılın aynı dönemine göre','vs the same period last year')):'',
      `="${HS}"&${CNT(PerCrit(dRef,'DATE(YEAR($C$5),1,1)','$E$5')+FS(null))}&"${RW}${oMain?tt(', '+ozxQ(mname)+' toplamı',', sum of '+ozxQ(mname)):''}"`)}
    oExtra.forEach((c,k0)=>{const k=k0+1;if(cd>=5)return;cd++;
      T(9+k,27,nm(c));F(9+k,28,'='+ValF(SrcRef(c),aggOf(c),curC));
      T(11+k,27,nm(c)+tt(' kıyas',' comparison'));if(pIdx>=0)F(11+k,28,'='+ValF(SrcRef(c),aggOf(c),prevC));
      card(cd,nm(c)+(aggOf(c)==='mean'?tt(' (ortalama)',' (average)'):''),'='+FD('$C$5',g),'='+OA(9+k,28),NF(c,aggOf(c)),pIdx>=0?Delta(OA(9+k,28),OA(11+k,28),VS(lw)):'',
        `="${HS}"&${CNT(curC)}&"${RW}, ${aggOf(c)==='mean'?tt(ozxQ(nm(c))+' ortalaması','average of '+ozxQ(nm(c))):tt(ozxQ(nm(c))+' toplamı','sum of '+ozxQ(nm(c)))}"`)});
    /* Elle hedef kartı en sonda: yer varsa (diğer kartları itmesin) */
    if(manX&&cd<5){cd++;const HV='$AB$7<>0';card(cd,mname+' / '+tName,`=IF(${HV},${FD('$C$5',g)},"")`,'=IF(N($AB$7)=0,"",$AB$5/$AB$7)','0.0%',
      `=IF(N($AB$7)=0,"",IF($AB$5<$AB$7,"${tt('Hedefe kalan ','Left to target ')}"&${FN('($AB$7-$AB$5)')},"${tt('Hedefin üstünde ','Above target by ')}"&${FN('($AB$5-$AB$7)')}))`,
      `=IF(${HV},"${HS}${ozxQ(mname)} ${tt('toplamı ÷ sarı Hedef hücresi','sum ÷ the yellow Target cell')}","")`,HV)}
    /* Eğilim tablosu */
    const r0=57,first=Math.max(0,e-23);let nT=0;
    TL(r0-1,13,'Eğilim',{b:1});TL(r0,13,'Dönem',{b:1});T(r0,14,mname,{b:1});if(oTgt)T(r0,15,nm(oTgt),{b:1});
    for(let i=first;i<=e;i++){nT++;const rr=r0+nT;V(rr,13,ps[i],{fmt:'dd.mm.yyyy'});
      const f=PerCrit(dRef,OA(rr,13),nextF(OA(rr,13)).slice(1))+FS(null);
      F(rr,14,'='+ValF(mRef,oAgg,f),{fmt:'#,##0'});if(oTgt)F(rr,15,`=SUMIFS(${tRef},${f})`,{fmt:'#,##0'})}
    /* Dönem adı rapor dilinde metin: Windows dilindeki ay kısaltması rapora karışmasın */
    TL(r0,16,'Etiket',{b:1});
    for(let i=1;i<=nT;i++){const d=new Date(ozxMs(ps[first+i-1])),mn=OZX_MONTHS[d.getUTCMonth()];
      T(r0+i,16,g==='year'?String(d.getUTCFullYear()):g==='quarter'?periodLabel(ozxMs(ps[first+i-1]),g):g==='month'?`${mn} ${d.getUTCFullYear()}`:LANG==='en'?`${d.getUTCDate()} ${mn} ${d.getUTCFullYear()}`:`${d.getUTCDate()} ${mn} ${d.getUTCFullYear()}`)}
    const c0=nT>13?nT-12:1;
    chart('line',20,2,36,9,(LANG==='en'?(g==='year'?'Yearly ':g==='quarter'?'Quarterly ':g==='month'?'Monthly ':g==='week'?'Weekly ':'Daily '):(g==='year'?'Yıllık ':g==='quarter'?'Çeyreklik ':g==='month'?'Aylık ':g==='week'?'Haftalık ':'Günlük '))+mname,rng(r0+c0,16,r0+nT),rng(r0+c0,14,r0+nT),oTgt?rng(r0+c0,15,r0+nT):null,nm(oTgt));
    /* Cümle */
    let lead=`=${FD('$C$5',g)}&": ${ozxQ(mname)} "&${FN('$AB$5')}`;
    const CH=FP('ABS($AB$5/$AB$6-1)',false);
    lead+=pIdx<0?'&". "':LANG==='en'?`&IF(N($AB$6)=0,". ",", "&${CH}&IF($AB$5>=$AB$6," higher"," lower")&" than ${cmpWord}. ")`:`&IF(N($AB$6)=0,". ",", ${lw} göre "&${CH}&IF($AB$5>=$AB$6," yüksek. "," düşük. "))`;
    if(oTgt) lead+=`&IF(N($AB$7)=0,"","${ozxQ(mname+' / '+nm(oTgt))}${tt(' ',': ')}"&${FP('$AB$5/$AB$7',false)}&". ")`;
    else if(manX) lead+=`&IF(N($AB$7)=0,"","${tt('Hedef ','Target ')}"&${FN('$AB$7')}&"${tt('; ulaşılan ','; reached ')}"&${FP('$AB$5/$AB$7',false)}&IF($AB$5<$AB$7,"${tt(', kalan ',', ')}"&${FN('($AB$7-$AB$5)')}&"${tt('. ',' to go. ')}","${tt(', hedef aşıldı. ',', target exceeded. ')}"))`;
    oRats.forEach((oRat,ri)=>{const j=15+ri*4;lead+=oRat.pct?`&IF(N(${OA(j+1,28)})=0,"","${ozxQ(oRat.lab)}${tt(' ',': ')}"&${LANG==='en'?`FIXED(${OA(j,29)}*100,2)&"%"`:`"%"&FIXED(${OA(j,29)}*100,2)`}&". ")`:`&IF(N(${OA(j+1,28)})=0,"","${ozxQ(oRat.lab)}${tt(' ',': ')}"&${FN(OA(j,29))}&". ")`});
    if(oND>0&&pIdx>=0){const nK=changeTable(ps[e],ps[pIdx],pStart,ds,e>=2?ps[e-2]:ps[0],curC,prevC,mRef,tRef);
      if(nK>0){const L=`$L$58:$L$${57+nK}`;lead+=`&"${oAgg==='sum'?tt('Değişimin en büyük kaynağı ','Biggest source of change: '):tt('En çok değişen ','Changed most: ')}"&INDEX($K$58:$K$${57+nK},MATCH(MAX(${L}),${L},0))&" ("&${FSN(`INDEX($F$58:$F$${57+nK},MATCH(MAX(${L}),${L},0))`)}&")."`}}
    F(3,2,lead);
    const pLo=ps[e],pHi=pNext(ps[e]),inP=i=>ds[i]!==undefined&&ds[i]>=pLo&&ds[i]<pHi;
    oDims.slice(0,2).forEach((c,k)=>brk(c,mRef,oAgg,curB+FS(c),pIdx>=0?prevB+FS(c):'',37,2+k*7,52,9+k*7,17+k*5,inP));
  };
  const changeTable=(pCur,pPrev,pStart,ds,last3,curC,prevC,mRef,tRef)=>{
    /* HTML'deki gibi: 30'dan az farklı değerli kırılımlar; ikisinin çarpımı 60'ı geçmezse birlikte */
    const small=oDims.filter(c=>c.uniq<=30);if(!small.length)return 0;
    const d1=small[0];let d2=small.length>1&&small[0].uniq*small[1].uniq<=60?small[1]:null;
    const g=new Map();
    for(let i=0;i<N;i++){if(skip[i]||ds[i]===undefined)continue;const p=pStart(ds[i]);
      if(!(p===pCur||p===pPrev||(p>=last3&&p<=pCur)))continue;const k1=key(d1,i);if(!k1)continue;const k2=d2?key(d2,i):'';if(d2&&!k2)continue;
      const kk=d2?k1+' · '+k2:k1;let a=g.get(kk);if(!a){a={k:kk,k1,k2,now:0,prev:0,nn:0,pn:0,a3:0,t3:0};g.set(kk,a)}
      let y=1;if(oMain){y=num(oMain,i);if(y===null)y=0}
      if(p===pCur){a.now+=y;a.nn++}if(p===pPrev){a.prev+=y;a.pn++}
      if(oTgt&&p>=last3&&p<=pCur){a.a3+=y;const q=num(oTgt,i);if(q!==null)a.t3+=q}}
    let rows=[...g.values()];if(!rows.length)return 0;
    if(oAgg==='mean')rows.forEach(a=>{if(a.nn)a.now/=a.nn;if(a.pn)a.prev/=a.pn});
    rows.sort((a,b)=>Math.abs(b.now-b.prev)-Math.abs(a.now-a.prev));rows=rows.slice(0,40);
    /* Dikkat listesi ekrandakiyle aynı hesaptan gelir */
    ozModelZaman(R,new Uint8Array(N).fill(1)).alerts.slice(0,5).forEach(a=>alert(`${a.k}: ${a.t}. ${a.m}${a.v}`));
    const r0=57;TL(r0-1,2,'Ne değişti? Bu dönem ile kıyas dönemi arasındaki fark',{b:1});
    T(r0,2,nm(d1),{b:1});if(d2)T(r0,3,nm(d2),{b:1});TL(r0,4,'Bu dönem',{b:1});TL(r0,5,'Kıyas',{b:1});TL(r0,6,'Fark',{b:1});TL(r0,7,'Değişim',{b:1});
    if(oTgt){T(r0,8,nm(oTgt),{b:1});TL(r0,9,'Oran',{b:1})}
    TL(r0,11,'Etiket',{b:1,color:'969696'});TL(r0,12,'|Fark|',{b:1,color:'969696'});
    rows.forEach((a,i)=>{const rr=r0+1+i;T(rr,2,a.k1);let crit=CatCrit(d1,OA(rr,2));
      if(d2){T(rr,3,a.k2);crit+=','+CatCrit(d2,OA(rr,3))}
      F(rr,4,'='+ValF(mRef,oAgg,curC+','+crit),{fmt:'#,##0'});F(rr,5,'='+ValF(mRef,oAgg,prevC+','+crit),{fmt:'#,##0'});
      F(rr,6,`=${OA(rr,4)}-${OA(rr,5)}`,{fmt:'#,##0'});F(rr,7,`=IF(N(${OA(rr,5)})=0,"",${OA(rr,4)}/${OA(rr,5)}-1)`,{fmt:'+0.0%;-0.0%;0.0%'});
      if(oTgt){F(rr,8,`=SUMIFS(${SrcRef(oTgt)},${curC},${crit})`,{fmt:'#,##0'});F(rr,9,`=IF(N(${OA(rr,8)})=0,"",${OA(rr,4)}/${OA(rr,8)})`,{fmt:'0.0%'})}
      F(rr,11,d2?`=${OA(rr,2)}&" · "&${OA(rr,3)}`:`=${OA(rr,2)}`,{color:'969696'});F(rr,12,`=ABS(${OA(rr,6)})`,{color:'969696'})});
    const n=Math.min(rows.length,7);
    chart('bar',20,10,36,17,tt('Ne değişti? (kıyas dönemine göre fark)','What changed? (difference vs the comparison period)'),rng(r0+1,11,r0+n),rng(r0+1,6,r0+n),null,'','#,##0;−#,##0;0');
    return rows.length;
  };

  /* ---------- Liste ---------- */
  const MM=r=>`="${tt('En düşük – en yüksek ','Lowest – highest ')}"&${FN(`MIN(${r})`)}&" – "&${FN(`MAX(${r})`)}`;
  const liste=()=>{
    const mRef=oMain?SrcRef(oMain):'',mname=oMain?nm(oMain):'',firstRef=SrcRef(cols[0]);
    TL(5,27,'Kayıt');filters();
    F(5,28,FS(null)?`=COUNTIFS(${FS(null).slice(1)})`:`=ROWS(${firstRef})`);
    const HS=tt('Hesap: ','Calc: ');
    let cd=1;card(cd,'Kayıt','Tablodaki satır','=$AB$5','#,##0','',tt('Hesap: süzgeçlerden geçen satır sayısı','Calc: number of rows that pass the filters'));
    let lead=`=FIXED($AB$5,0)&"${tt(' kayıt. ',' records. ')}"`;
    if(oMain){T(6,27,mname+' toplam');T(10,27,mname+' ortalama');
      if(!FS(null)){F(6,28,`=SUM(${mRef})`);F(10,28,`=IFERROR(AVERAGE(${mRef}),0)`)}
      else{F(6,28,`=SUMIFS(${mRef}${FS(null)})`);F(10,28,`=IFERROR(AVERAGEIFS(${mRef}${FS(null)}),0)`)}
      const lc=`="${HS}"&FIXED($AB$5,0)&"${tt(' satırın ',' rows, ')}${oAgg==='mean'?tt(ozxQ(mname)+' ortalaması','average of '+ozxQ(mname)):tt(ozxQ(mname)+' toplamı','sum of '+ozxQ(mname))}"`;
      cd++;if(oAgg==='mean')card(cd,mname,'Ortalama','=$AB$10',NF(oMain,'mean'),nonAdd(oMain)?MM(mRef):'="Toplam "&'+FN('$AB$6'),lc);else card(cd,mname,'Toplam','=$AB$6',NF(oMain,'sum'),'="Ortalama "&'+FN('$AB$10'),lc);
      lead+=`&"${ozxQ(mname)}${tt(' ortalaması ',' average ')}"&${FN('$AB$10')}${nonAdd(oMain)?'':`&"${tt(', toplamı ',', total ')}"&${FN('$AB$6')}`}&". "`}
    oExtra.forEach((c,k0)=>{const k=k0+1;if(cd>=5)return;cd++;const r=SrcRef(c);
      T(6+k,27,nm(c)+' toplam');T(10+k,27,nm(c)+' ortalama');
      if(!FS(null)){F(6+k,28,`=SUM(${r})`);F(10+k,28,`=IFERROR(AVERAGE(${r}),0)`)}
      else{F(6+k,28,`=SUMIFS(${r}${FS(null)})`);F(10+k,28,`=IFERROR(AVERAGEIFS(${r}${FS(null)}),0)`)}
      if(aggOf(c)==='mean')card(cd,nm(c),'Ortalama','='+OA(10+k,28),NF(c,'mean'),nonAdd(c)?MM(r):'="Toplam "&'+FN(OA(6+k,28)));
      else card(cd,nm(c),'Toplam','='+OA(6+k,28),NF(c,'sum'),'="Ortalama "&'+FN(OA(10+k,28)))});
    oDims.slice(0,2).forEach((c,k)=>brk(c,mRef,oAgg,FS(c),'',20,2+k*8,36,9+k*8,2+k*6));
    if(oND>0){const dn=ozxQ(nm(oDims[0]));
      if(oAgg==='mean') lead+=`&"${tt('En yüksek ortalama','Highest average')} (${dn}): "&$B$58&" ("&${FN('$C$58')}&")."`;
      else if(oMain){T(9,27,tt(`${mname} toplam (${nm(oDims[0])} süzgeci hariç)`,`${mname} total (excluding the ${nm(oDims[0])} filter)`));F(9,28,FS(oDims[0])?`=SUMIFS(${mRef}${FS(oDims[0])})`:`=SUM(${mRef})`);
        lead+=`&"${tt('En büyük','Largest')} ${dn}: "&$B$58&IF(N($AB$9)=0,"."," (${tt('toplamın ','')}"&${FP('$C$58/$AB$9',false)}&"${tt(' kadarı).',' of the total).')}")`}
      else lead+=`&"${tt('En büyük','Largest')} ${dn}: "&$B$58&" ("&FIXED($C$58,0)&"${tt(' kayıt).',' records).')}"`}
    F(3,2,lead);
    if(oMain){const xs=[];for(let i=0;i<N;i++){if(skip[i])continue;const x=num(oMain,i);if(x!==null)xs.push(x)}
      if(xs.length>=8){xs.sort((a,b)=>a-b);const n=xs.length,q1=xs[Math.floor((n-1)*0.25)],q3=xs[Math.floor((n-1)*0.75)],kk=1.5*(q3-q1);
        const lab=oItem||cols[0];let c=0;
        for(let i=0;i<N;i++){if(skip[i])continue;const x=num(oMain,i);if(x===null)continue;if(x<q1-kk||x>q3+kk){c++;if(c<=4)alert(tt(`${key(lab,i)}: uç değer, ${mname} ${ozTxtNum(x)}`,`${key(lab,i)}: outlier, ${mname} ${ozTxtNum(x)}`))}}}}
  };
  const ozTxtNum=x=>{const f=(v,h=1)=>new Intl.NumberFormat(I18N_LOC(),{minimumFractionDigits:h,maximumFractionDigits:h}).format(v);return Math.abs(x)>=1e6?f(x/1e6,OZ.hane)+tt(' Mn','M'):Math.abs(x)>=1e4?f(x/1e3)+tt(' bin','K'):fmtInt(x)};

  /* ---------- Kalem kalem durum listesi ---------- */
  const stok=()=>{
    const qRef=oQty?SrcRef(oQty):'',pRef=oPrice?SrcRef(oPrice):'',vRef=oVal?SrcRef(oVal):'',minRef=oMin?SrcRef(oMin):'',mvRef=oMove?SrcRef(oMove):'',xRef=oExp?SrcRef(oExp):'';
    const VE=vRef||(qRef&&pRef?qRef+'*'+pRef:qRef);
    const vn=ozxQ(oVal?nm(oVal):oQty&&oPrice?nm(oQty)+' × '+nm(oPrice):nm(oQty)),qn=ozxQ(nm(oQty));
    let M='1',dRef='',ds=[];
    if(oSeries){dRef=SrcRef(oDate);const s=new Set();for(let i=0;i<N;i++){const v=oDate.values[i];if(v!==null&&v!==undefined)s.add(Math.floor(ozxSer(v)))}ds=[...s].sort((a,b)=>a-b);if(!ds.length)oSeries=false}
    const D={fmt:'dd.mm.yyyy'},nD=ds.length;
    if(oSeries){TL(5,2,'Rapor tarihi');V(5,3,ds[nD-1],{...D,...INPUT});TL(5,6,'Önceki rapor tarihi');if(nD>1)V(5,7,ds[nD-2],{...D,...INPUT});else sty(5,7,INPUT);M=`(${dRef}=$C$5)`}
    filters();
    const M0=M;M=`(${M0}${FM(null)})`;
    TL(5,4,'Gün sayımı için tarih');F(5,5,oMove?`=MAX(${mvRef})`:oSeries?'=$C$5':'=TODAY()',{...D,...INPUT});
    T(6,2,tt('Sarı hücreleri değiştirirsen kartlar ve cümle yeniden hesaplanır. Dikkat listesi, ABC ve kalem listesi dosya indirildiği andaki veriye göredir.','Change the yellow cells and the cards and sentence recalculate. The watch list, ABC and item list reflect the data at download time.')+(!oVal&&oPrice?tt(` Değer = ${nm(oQty)} × ${nm(oPrice)}.`,` Value = ${nm(oQty)} × ${nm(oPrice)}.`):''),MUTED);
    const oCl=R.closed?col(R.closed.col):null,qPos=(qRef?`*(${qRef}>0)`:'')+(oCl?R.closed.vals.map(v=>`*(${SrcRef(oCl)}<>"${ozxQ(v)}")`).join(''):'');
    T(5,27,tt('Toplam ','Total ')+vn);F(5,28,`=SUMPRODUCT(${M}*${VE})`);
    TL(6,27,'Satır (kalem)');
    if(qRef){F(6,28,`=SUMPRODUCT(${M}*(${qRef}<>""))`);T(7,27,qn+tt(' sıfır veya altı',' at or below zero'));F(7,28,`=SUMPRODUCT(${M}*(${qRef}<>"")*(${qRef}<=0))`)}
    else F(6,28,`=SUMPRODUCT(${M}*(${vRef}<>""))`);
    if(minRef&&qRef){TL(8,27,'Eşik altı');F(8,28,`=SUMPRODUCT(${M}*(${qRef}>0)*(${minRef}<>"")*(${qRef}<${minRef}))`);
      TL(9,27,'Eşik altı toplam');F(9,28,`=SUMPRODUCT(${M}*(${qRef}>0)*(${minRef}<>"")*(${qRef}<${minRef})*${VE})`)}
    if(mvRef){TL(10,27,'180 günden eski toplam');F(10,28,`=SUMPRODUCT(${M}*(${mvRef}<>"")*(($E$5-${mvRef})>180)${qPos}*${VE})`)}
    if(xRef){TL(11,27,'İleri tarih 30 gün');F(11,28,`=SUMPRODUCT(${M}*(${xRef}<>"")*((${xRef}-$E$5)<=30)${qPos})`);
      TL(12,27,'İleri tarih geçmiş');F(12,28,`=SUMPRODUCT(${M}*(${xRef}<>"")*(${xRef}<$E$5)${qPos})`)}
    if(oSeries&&nD>1){TL(14,27,'Önceki rapor toplamı');F(14,28,`=SUMPRODUCT((${dRef}=$G$5)${FM(null)}*${VE})`)}
    const SEP=tt('.','/'),dmy=`=DAY($C$5)&"${SEP}"&MONTH($C$5)&"${SEP}"&YEAR($C$5)`;
    const HS=tt('Hesap: ','Calc: '),mvn=oMove?ozxQ(nm(oMove)):'',xn=oExp?ozxQ(nm(oExp)):'',tn=oMin?ozxQ(nm(oMin)):'';
    let cd=1;card(cd,tt('Toplam ','Total ')+vn,oSeries?dmy:tt('Tablodaki bütün kalemler','All items in the table'),'=$AB$5','#,##0',oSeries&&nD>1?Delta('$AB$5','$AB$14',tt('önceki rapor tarihine göre','vs the previous report date')):'',
      `="${HS}"&FIXED($AB$6,0)&"${tt(' satırın '+vn+' toplamı',' rows, sum of '+vn)}"`);
    cd++;card(cd,tt('Kalem','Items'),oItem?tt(nm(oItem)+' sayısı','Count of '+nm(oItem)):tt('Satır sayısı','Row count'),'=$AB$6','#,##0',qRef?`="${tt(qn+' sıfır olan ',qn+' at zero: ')}"&$AB$7`:'',tt(`Hesap: ${qRef?qn:vn} dolu satır sayısı`,`Calc: rows with ${qRef?qn:vn} filled`));
    if(minRef&&qRef){cd++;card(cd,nm(oQty)+' < '+nm(oMin),tt('Kalem sayısı','Item count'),'=$AB$8','#,##0',`="${tt('Toplam ','Total ')}${vn} "&${FN('$AB$9')}`,tt(`Hesap: ${qn} > 0 ve ${qn} < ${tn} olan satırlar`,`Calc: rows where 0 < ${qn} < ${tn}`))}
    if(mvRef){cd++;card(cd,nm(oMove)+tt(' 180 günden eski',' older than 180 days'),tt('Toplam ','Total ')+vn,'=$AB$10','#,##0',`=IF(N($AB$5)=0,"","${tt('Toplamın ','Share of total ')}"&${FP('$AB$10/$AB$5',false)})`,tt(`Hesap: ${mvn}, E5 tarihinden 180 günden eski satırların ${vn} toplamı`,`Calc: sum of ${vn} where ${mvn} is over 180 days before E5`))}
    if(xRef&&cd<5){cd++;card(cd,nm(oExp)+tt(' 30 gün içinde',' within 30 days'),tt('Kalem sayısı (geçmiş dahil)','Item count (incl. passed)'),'=$AB$11','#,##0',`="${tt('Geçmiş ','Passed ')}"&$AB$12`,tt(`Hesap: ${xn}, E5 tarihinden en çok 30 gün sonra olan satırlar`,`Calc: rows where ${xn} is at most 30 days after E5`))}
    const en=LANG==='en';
    let lead='='+(oSeries?(en?`"As of "&DAY($C$5)&"/"&MONTH($C$5)&"/"&YEAR($C$5)&", total ${vn} "`:`DAY($C$5)&"."&MONTH($C$5)&"."&YEAR($C$5)&" itibarıyla toplam ${vn} "`):`"${tt('Toplam ','Total ')}${vn} "`)+`&${FN('$AB$5')}&", "&FIXED($AB$6,0)&"${tt(' kalem. ',' items. ')}"`;
    if(qRef) lead+=`&IF($AB$7=0,"",FIXED($AB$7,0)&"${tt(` kalemde ${qn} sıfır veya altında. `,` items have ${qn} at or below zero. `)}")`;
    if(minRef&&qRef) lead+=`&IF($AB$8=0,"",FIXED($AB$8,0)&"${tt(` kalemde ${qn}, ${ozxQ(nm(oMin))} değerinin altında. `,` items have ${qn} below ${ozxQ(nm(oMin))}. `)}")`;
    if(mvRef) lead+=en?`&IF(N($AB$5)=0,"","For "&${FP('$AB$10/$AB$5',false)}&" of total ${vn}, ${ozxQ(nm(oMove))} is older than 180 days. ")`:`&IF(N($AB$5)=0,"","Toplam ${vn} değerinin "&${FP('$AB$10/$AB$5',false)}&" kadarında ${ozxQ(nm(oMove))} 180 günden eski. ")`;
    if(xRef) lead+=`&IF($AB$11=0,"",FIXED($AB$11,0)&"${tt(` kalemde ${ozxQ(nm(oExp))} 30 gün içinde`,` items have ${ozxQ(nm(oExp))} within 30 days`)}"&IF($AB$12>0,", "&FIXED($AB$12,0)&"${tt(' kalemde geçmiş.',' already passed.')}","."))`;
    F(3,2,lead);
    oDims.slice(0,2).forEach((dc,k)=>{
      const keys=[];const seen=new Set();for(let i=0;i<N&&keys.length<12;i++){if(skip[i])continue;const kk=key(dc,i);if(kk&&!seen.has(kk)){seen.add(kk);keys.push(kk)}}
      if(!keys.length)return;const tc=2+k*4,r0=57,MM=`(${M0}${FM(dc)})`;
      T(r0-1,tc,nm(dc),{b:1});T(r0,tc,nm(dc),{b:1});TL(r0,tc+1,'Değer',{b:1});TL(r0,tc+2,'Pay',{b:1});
      const sumR=`SUM(${OA(r0+1,tc+1)}:${OA(r0+keys.length,tc+1)})`;
      keys.forEach((kk,i)=>{const rr=r0+1+i;T(rr,tc,kk);F(rr,tc+1,`=SUMPRODUCT(${MM}*(${SrcRef(dc)}=${OA(rr,tc)})*${VE})`,{fmt:'#,##0'});
        F(rr,tc+2,`=IF(${sumR}=0,"",${OA(rr,tc+1)}/${sumR})`,{fmt:'0.0%'})});
      chart('bar',20,2+k*8,36,9+k*8,tt(`${nm(dc)} bazında toplam ${vn}`,`Total ${vn} by ${nm(dc)}`),rng(r0+1,tc,r0+keys.length),rng(r0+1,tc+1,r0+keys.length),null,'');
    });
    if(oSeries&&nD>1){const r0=57,first=Math.max(0,nD-26);let n=0;
      T(r0-1,11,tt('Tarihe göre toplam ','Total by date: ')+vn,{b:1});TL(r0,11,'Tarih',{b:1});TL(r0,12,'Toplam',{b:1});
      for(let i=first;i<nD;i++){n++;V(r0+n,11,ds[i],D);F(r0+n,12,`=SUMPRODUCT((${dRef}=${OA(r0+n,11)})*${VE})`,{fmt:'#,##0'})}
      chart('line',38,2,54,9,tt('Tarihe göre toplam ','Total by date: ')+vn,rng(r0+1,11,r0+n),rng(r0+1,12,r0+n),null,'')}
    stokItems(ds);
  };
  const stokItems=ds=>{
    let last=null;if(oSeries)last=ds[ds.length-1];
    let ref;if(oMove){ref=-Infinity;for(let i=0;i<N;i++){const v=num(oMove,i);if(v!==null&&v>ref)ref=v}}else if(oSeries)ref=last;else{const t=new Date();ref=ozxSer(Date.UTC(t.getFullYear(),t.getMonth(),t.getDate()))}
    const items=[];let tot=0;
    for(let i=0;i<N;i++){if(skip[i])continue;if(oSeries){const v=oDate.values[i];if(v===null||v===undefined||Math.floor(ozxSer(v))!==last)continue}
      const q=oQty?(num(oQty,i)??0):0;let v;
      if(oVal)v=num(oVal,i)??0;else if(oPrice){const p=num(oPrice,i);v=p===null?0:q*p}else v=q;
      const it={i,v,risk:0,st:[]};tot+=v>0?v:0;
      if(oQty&&q<=0&&raw(oQty,i)!==null){it.risk+=4;it.st.push(nm(oQty)+tt(' sıfır',' at zero'))}
      if(oMin&&oQty){const mn=num(oMin,i);if(mn!==null&&q>0&&q<mn){it.risk+=3;it.st.push(tt(nm(oMin)+' altında','Below '+nm(oMin)))}}
      const shut=R.closed&&R.closed.vals.includes(cols[cols.indexOf(R.closed.col)].values[i]);
      if(oExp&&!shut){const dt=num(oExp,i);if(dt!==null&&(q>0||!oQty)){if(dt<ref){it.risk+=3;it.st.push(nm(oExp)+tt(' geçti',' passed'))}else if(dt-ref<=30){it.risk+=2;it.st.push(nm(oExp)+tt(' 30 gün içinde',' within 30 days'))}}}
      if(oMove&&!shut){const dt=num(oMove,i);if(dt!==null&&(q>0||!oQty)&&ref-dt>180){it.risk+=1;it.st.push(nm(oMove)+tt(' 180 günden eski',' older than 180 days'))}}
      items.push(it)}
    if(!items.length)return;
    const byV=items.slice().sort((a,b)=>b.v-a.v);let cum=0;const cnt=[0,0,0],cv=[0,0,0];
    byV.forEach((it,j)=>{if(it.v>0&&tot>0){cum+=it.v;const c=cum/tot<=0.8||j===0?0:cum/tot<=0.95?1:2;it.cls='ABC'[c];cnt[c]++;cv[c]+=it.v}});
    const r0=57;
    if(items.length>=10){TL(r0-1,15,'ABC sınıfları',{b:1});['Sınıf','Kalem','Değer','Pay'].forEach((h,k)=>TL(r0,15+k,h,{b:1}));
      for(let c=0;c<3;c++){T(r0+1+c,15,'ABC'[c]);V(r0+1+c,16,cnt[c]);V(r0+1+c,17,cv[c],{fmt:'#,##0'});if(tot>0)V(r0+1+c,18,cv[c]/tot,{fmt:'0.0%'})}}
    const ord=byV.slice().sort((a,b)=>b.risk-a.risk);
    const lbl=it=>oItem?key(oItem,it.i):tt('Satır ','Row ')+(it.i+1);
    const used=new Set(),usedL=new Set();
    ord.forEach(it=>{if(!it.st.length)return;const f=it.st[0];if(used.has(f))return;used.add(f);usedL.add(lbl(it));
      alert(`${lbl(it)}: ${f}${oQty?` (${nm(oQty)} ${fmtInt(num(oQty,it.i)??0)})`:''}`)});
    ord.forEach(it=>{if(!it.st.length||alertRow>18||usedL.has(lbl(it)))return;usedL.add(lbl(it));alert(`${lbl(it)}: ${it.st.join('; ')}`)});
    const R0=72;TL(R0-1,2,'Kalem detayı: işaretli kalemler önce (ilk 30)',{b:1});
    let c=2;const hd=[oItem?nm(oItem):tt('Satır','Row')];if(oND)hd.push(nm(oDims[0]));if(oQty)hd.push(nm(oQty));if(oMin)hd.push(nm(oMin));hd.push('Değer','Sınıf','Durum');
    hd.forEach((h,k)=>TL(R0,2+k,h,{b:1}));
    ord.slice(0,30).forEach((it,j)=>{const rr=R0+1+j;c=2;
      if(oItem)T(rr,c,key(oItem,it.i));else V(rr,c,it.i+1);
      if(oND){c++;T(rr,c,key(oDims[0],it.i))}
      if(oQty){c++;V(rr,c,num(oQty,it.i))}
      if(oMin){c++;V(rr,c,num(oMin,it.i))}
      c++;V(rr,c,it.v,{fmt:'#,##0'});c++;if(it.cls)T(rr,c,it.cls);c++;if(it.st.length)T(rr,c,it.st.join('; '))});
  };

  /* Sayfa başı */
  T(1,2,ozTitle(R),{sz:20,b:1,color:'1F2D3A'});
  const notes=(R.notes||[]).join(' ');
  const tplTxt=R.tpl?`${tt('Şablon','Template')}: ${ozTplName(R.tpl)} · `+R.tpl.slots.filter(s=>OZ.map&&OZ.map[s.k]).map(s=>`${ozSlotName(s).toLocaleLowerCase(LANG==='en'?'en':'tr')}: ${OZ.map[s.k]}`).join(' · ')+'. ':'';
  const SRC=`${tt('Kaynak','Source')}: ${STATE.fileName||tt('veri','data')}`,NOTE=ozNoteGet();
  T(2,2,(NOTE?tt('Yorum: ','Note: ')+NOTE+'\n':'')+(R.tpl?`${tplTxt}${SRC}`:`${SRC} · ${ozRolesSummary(R).replace(/\.$/,'')}${notes?'. '+notes:''}`),NOTE?{color:'0B0B0B'}:MUTED);
  TL(13,2,'Dikkat edilecekler',{b:1,sz:12,color:'1F2D3A'});
  const b4=[];if(nSkip) b4.push(tt(`${nSkip} ara toplam satırı (Toplam, Genel toplam) hesaba katılmadı.`,`${nSkip} subtotal rows (Total, Grand total) were left out.`));
  if(STATE.outDropped) b4.push(ozOutNote().split(tt(' Katmak',' To include'))[0]);
  if(b4.length) T(4,2,b4.join(' '));
  if(prof==='stok') stok();
  else if(prof==='zaman'&&oDate) zaman();
  else liste();
  if(alertRow===14) TL(14,3,'Eşiği aşan bir durum yok.');
  sty(3,2,{sz:13,wrap:1,v:'top'});merges.push('B3:P3');rowH[3]=54;
  sty(2,2,{wrap:1,v:'top'});merges.push('B2:P2');rowH[2]=NOTE?Math.min(120,45+15*Math.floor(NOTE.length/130)):30;
  for(const c of [2,4,6,8]) sty(5,c,{wrap:1,v:'center',sz:9});
  Object.assign(rowH,{1:30,5:30,6:20,7:22,8:28,9:18,10:30,11:30,12:26,13:28});
  /* Tablo başlıkları: küçük gri yazı ve ince alt çizgi; bölüm adı koyu (eklentideki OzTableLook ile aynı) */
  for(const o of W.values()) if(o.c<=26&&o.s&&o.s.b&&(o.r===57||o.r===72)) o.s={...o.s,color:'66757F',sz:10,bb:1};
    else if(o.c<=26&&o.s&&o.s.b&&(o.r===56||o.r===71)) o.s={...o.s,color:'1F2D3A',sz:12};
  /* Yanında başka grafik olmayan grafik sayfanın enini doldurur */
  charts.forEach(ch=>{if(!charts.some(o=>o!==ch&&o.r1<=ch.r2&&o.r2>=ch.r1)) {ch.c1=2;ch.c2=17}});
  /* Girdi adları (eklentideki OzInputNames ile aynı): formüllerde $C$5 yerine Donem_Basi okunur */
  if(prof==='zaman'){
    const IN=[['$C$5',tt('Donem_Basi','Period_Start')],['$E$5',tt('Donem_Sonu','Period_End')],['$G$5',tt('Kiyas_Basi','Compare_Start')],['$I$5',tt('Kiyas_Sonu','Compare_End')]];
    const c7=W.get('7,3');if(c7&&c7.s&&c7.s.fill===INPUT.fill)IN.push(['$C$7',tt('Hedef','Target')]);
    IN.forEach(([a,n])=>NAMES.push({n,ref:`'${OZX_SHEET}'!${a}`}));
    for(const o of W.values())if(o.f!==undefined)for(const [a,n] of IN)o.f=o.f.replace(new RegExp('(?<![A-Za-z_])'+a.replace(/\$/g,'\\$')+'(?![0-9])','g'),n);
  }
  /* Özet cümlesi uzun tek formül olmasın (eklentideki OzLeadSplit ile aynı): üst düzey & yerlerinden
     ~400 karakterlik parçalara bölünür, parçalar AJ sütununda, B3 onları birleştirir */
  const b3=W.get('3,2');
  if(b3&&b3.f!==undefined&&b3.f.length>400){
    const toks=[];let d=0,q=false,cur='';for(const ch of b3.f){if(ch==='"')q=!q;if(!q){if(ch==='(')d++;else if(ch===')')d--;else if(ch==='&'&&d===0){toks.push(cur);cur='';continue}}cur+=ch}toks.push(cur);
    const parts=[];let pc=[];for(const t of toks){if(pc.length&&pc.join('&').length+t.length+1>400){parts.push(pc);pc=[]}pc.push(t)}if(pc.length)parts.push(pc);
    if(parts.length>1){parts.forEach((p,i)=>{T(4+i,35,tt('Cümle parçası ','Sentence part ')+(i+1),MUTED);F(4+i,36,'='+p.join('&'))});b3.f=parts.map((p,i)=>OA(4+i,36)).join('&')}
  }
  /* Grafik ölçeği (eklentideki OzScaleSetup ile aynı): değerler 60 sütun sağdaki yardımcı sütunda canlı formülle
     bine ya da milyona bölünür, başlık birimi hücreden alır. Etiket ve eksen yerleşik General biçiminde:
     özel biçim Türkçe Windows'ta grafiğe bağlanınca yanlış okunuyor, iki sürüm aynı görünsün diye ikisi de böyle. */
  const G={color:'969696'};
  charts.forEach(ch=>{
    const r1=ch.y.r1,r2=ch.y.r2,H=ch.y.c+60,rr=c=>`${OA(r1,c)}:${OA(r2,c)}`;
    let mx=`MAX(${rr(ch.y.c)}),-MIN(${rr(ch.y.c)})`;
    if(ch.y2) mx+=`,MAX(${rr(ch.y2.c)}),-MIN(${rr(ch.y2.c)})`;
    F(r1-1,H,'='+OA(r1-1,ch.y.c),G);
    F(r1-2,H,`=MAX(${mx})`,G);
    const M=OA(r1-2,H),S=OA(r1-3,H);
    F(r1-3,H,`=IF(${M}>=1000000,1000000,IF(${M}>=10000,1000,1))`,G);
    F(r1-4,H,`="${ozxQ(ch.title)}"&IF(${S}=1000,"${tt(' (bin)',' (thousands)')}",IF(${S}=1000000,"${tt(' (milyon)',' (millions)')}",""))`,G);
    const hv=c=>{for(let r=r1;r<=r2;r++){const x=OA(r,c);F(r,c+60,`=IF(ISNUMBER(${x}),ROUND(${x}/${S},IF(${M}/${S}<10,2,IF(${M}/${S}<100,1,0))),"")`,G)}};
    hv(ch.y.c);ch.y={r1,c:H,r2};
    if(ch.y2){if(ch.y2.c+60!==H)F(r1-1,ch.y2.c+60,'='+OA(r1-1,ch.y2.c),G);hv(ch.y2.c);ch.y2={r1,c:ch.y2.c+60,r2}}
    ch.titleRow=r1-4;ch.titleCol=H;ch.fark=!!ch.fmt;ch.fmt='General';
  });
  return {W,charts,valids,merges,rowH,names:NAMES,cfs:CFS};
}

/* ---------- Dosya yazımı ---------- */
function ozxStyles(){
  const fonts=['<font><sz val="11"/><name val="Calibri"/><family val="2"/></font>'],fills=['<fill><patternFill patternType="none"/></fill>','<fill><patternFill patternType="gray125"/></fill>'],fmts=[],bords=['<border><left/><right/><top/><bottom/><diagonal/></border>','<border><left/><right/><top style="medium"><color rgb="FF2F5D7C"/></top><bottom/><diagonal/></border>','<border><left/><right/><top/><bottom style="thin"><color rgb="FF9FB0BC"/></bottom><diagonal/></border>'],xfs=['<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'];
  const fK=new Map(),flK=new Map(),nK=new Map(),xK=new Map([['{}',0]]);
  const BUILTIN={'@':49,'0.0%':null,'0.00%':10,'#,##0':3,'0%':9};
  const font=s=>{const k=`${s.b?1:0}|${s.sz||11}|${s.color||''}`;if(k==='0|11|')return 0;if(!fK.has(k)){fK.set(k,fonts.length);fonts.push(`<font>${s.b?'<b/>':''}<sz val="${s.sz||11}"/>${s.color?`<color rgb="FF${s.color}"/>`:''}<name val="Calibri"/><family val="2"/></font>`)}return fK.get(k)};
  const fill=s=>{if(!s.fill)return 0;if(!flK.has(s.fill)){flK.set(s.fill,fills.length);fills.push(`<fill><patternFill patternType="solid"><fgColor rgb="FF${s.fill}"/><bgColor indexed="64"/></patternFill></fill>`)}return flK.get(s.fill)};
  const nf=s=>{if(!s.fmt)return 0;if(s.fmt==='dd.mm.yyyy')s={...s,fmt:xlDate()};if(BUILTIN[s.fmt])return BUILTIN[s.fmt];if(!nK.has(s.fmt)){nK.set(s.fmt,164+fmts.length);fmts.push(`<numFmt numFmtId="${164+fmts.length}" formatCode="${XML_ESC(s.fmt)}"/>`)}return nK.get(s.fmt)};
  const id=s=>{const k=JSON.stringify(s||{});if(xK.has(k))return xK.get(k);
    const fo=font(s),fi=fill(s),n=nf(s),bo=s.bt?1:s.bb?2:0,al=s.wrap||s.v||s.h?`<alignment${s.h?` horizontal="${s.h}"`:''}${s.in?` indent="${s.in}"`:''}${s.v?` vertical="${s.v}"`:''}${s.wrap?' wrapText="1"':''}/>`:'';
    xfs.push(`<xf numFmtId="${n}" fontId="${fo}" fillId="${fi}" borderId="${bo}" xfId="0"${bo?' applyBorder="1"':''}${n?' applyNumberFormat="1"':''}${fo?' applyFont="1"':''}${fi?' applyFill="1"':''}${al?' applyAlignment="1"':''}${s.unlock?' applyProtection="1"':''}${al||s.unlock?'>'+al+(s.unlock?'<protection locked="0"/>':'')+'</xf>':'/>'}`);
    xK.set(k,xfs.length-1);return xfs.length-1};
  const xml=()=>`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">${fmts.length?`<numFmts count="${fmts.length}">${fmts.join('')}</numFmts>`:''}<fonts count="${fonts.length}">${fonts.join('')}</fonts><fills count="${fills.length}">${fills.join('')}</fills><borders count="${bords.length}">${bords.join('')}</borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="${xfs.length}">${xfs.join('')}</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles><dxfs count="1"><dxf><fill><patternFill patternType="solid"><bgColor rgb="FFF4F7F9"/></patternFill></fill></dxf></dxfs></styleSheet>`;
  return {id,xml};
}
function ozxCellXml(ref,o,S){
  const s=S.id(o.s);const sa=s?` s="${s}"`:'';
  if(o.f!==undefined) return `<c r="${ref}"${sa}><f>${XML_ESC(o.f)}</f></c>`;
  if(o.t==='n') return `<c r="${ref}"${sa}><v>${o.v}</v></c>`;
  if(o.t==='s') return `<c r="${ref}"${sa} t="inlineStr"><is><t xml:space="preserve">${XML_ESC(o.v)}</t></is></c>`;
  return `<c r="${ref}"${sa}/>`;
}
function ozxSheetXml(cells,S,opt){
  const rows=new Map();
  for(const o of cells){if(!rows.has(o.r))rows.set(o.r,[]);rows.get(o.r).push(o)}
  const rs=[...rows.keys()].sort((a,b)=>a-b);
  const body=rs.map(r=>{const cs=rows.get(r).sort((a,b)=>a.c-b.c).map(o=>ozxCellXml(colLetter(o.c-1)+r,o,S)).join('');
    const h=opt.rowH&&opt.rowH[r];return `<row r="${r}"${h?` ht="${h}" customHeight="1"`:''}>${cs}</row>`}).join('');
  const colsX=opt.cols?`<cols>${opt.cols}</cols>`:'';
  const mg=opt.merges&&opt.merges.length?`<mergeCells count="${opt.merges.length}">${opt.merges.map(m=>`<mergeCell ref="${m}"/>`).join('')}</mergeCells>`:'';
  const dv=opt.valids&&opt.valids.length?`<dataValidations count="${opt.valids.length}">${opt.valids.map(v=>`<dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1" sqref="${v.ref}"><formula1>${v.list}</formula1></dataValidation>`).join('')}</dataValidations>`:'';
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">${opt.print?`<sheetPr>${opt.outline?'<outlinePr summaryRight="0"/>':''}<pageSetUpPr fitToPage="1"/></sheetPr>`:''}<sheetViews><sheetView workbookViewId="0"${opt.noGrid?' showGridLines="0"':''}${opt.tab?' tabSelected="1"':''}>${opt.freeze?'<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>':''}</sheetView></sheetViews><sheetFormatPr defaultRowHeight="13.5"${opt.outline?' outlineLevelCol="1"':''}/>${colsX}<sheetData>${body}</sheetData>${opt.prot?'<sheetProtection sheet="1" objects="0" scenarios="1" formatColumns="0" formatRows="0" autoFilter="0"/>':''}${opt.autoFilter?`<autoFilter ref="${opt.autoFilter}"/>`:''}${mg}${(opt.cfs||[]).map((x,i)=>`<conditionalFormatting sqref="${x.ref}"><cfRule type="expression" dxfId="0" priority="${i+1}"><formula>${XML_ESC(x.f)}</formula></cfRule></conditionalFormatting>`).join('')}${dv}<pageMargins left="0.4" right="0.4" top="0.5" bottom="0.6" header="0.3" footer="0.3"/>${opt.print?`<pageSetup paperSize="9" orientation="landscape" fitToWidth="1" fitToHeight="1"/><headerFooter><oddFooter>${XML_ESC('&L&8'+opt.print.replace(/&/g,'&&')+'&R&8&D')}</oddFooter></headerFooter>`:''}${opt.drawing?'<drawing r:id="rIdD1"/>':''}</worksheet>`;
}
function ozxDataCells(){
  const out=[],cols=STATE.columns,N=STATE.N;
  cols.forEach((c,k)=>{out.push({r:1,c:k+1,t:'s',v:c.name,s:{b:1}});const nv=c.type==='category'?ozNumVals(c):null;
    for(let i=0;i<N;i++){const v=c.values[i];if(v===null||v===undefined||v==='')continue;
      if(c.type==='date') out.push({r:i+2,c:k+1,t:'n',v:ozxSer(v),s:{fmt:'dd.mm.yyyy'}});
      else if(typeof v==='number'&&isFinite(v)) out.push({r:i+2,c:k+1,t:'n',v});
      else if(nv&&nv[i]!==null&&nv[i]!==undefined) out.push({r:i+2,c:k+1,t:'n',v:nv[i]});
      else out.push({r:i+2,c:k+1,t:'s',v:String(v)})}});
  return out;
}
function ozXlsxBytes(){
  const B=ozxBuild(),S=ozxStyles();
  const sheetRef=(c,r1,r2)=>`'${OZX_SHEET}'!$${colLetter(c-1)}$${r1}:$${colLetter(c-1)}$${r2}`;
  /* Kısa sayı biçimi (eksen ve etiket): 1,2 Mn / 45,3 B */
  const LBLF=(LANG==='en'?'[>=1000000]#,##0.0,,"M";[>=1000]#,##0.0,"K";General':'[>=1000000]#,##0.0,," Mn";[>=1000]#,##0.0," bin";General').replace('0.0,,',OZ.hane===2?'0.00,,':'0.0,,');
  /* Ana ölçüde eksi yoksa çubuklar sıfırdan başlar; fark grafiği (kendi biçimi olan) süzgeçle eksiye düşebilir, dışarıda */
  const ana=ozCurRoles().main,artiMi=!ana||!ana.values.some(v=>v<0);
  const charts=B.charts.filter(ch=>ch.x.r2>=ch.x.r1).map(ch=>{
    const n=ch.x.r2-ch.x.r1+1,cat=sheetRef(ch.x.c,ch.x.r1,ch.x.r2),cats=[];
    for(let r=ch.x.r1;r<=ch.x.r2;r++){const o=B.W.get(r+','+ch.x.c);cats.push(o&&o.t==='s'?o.v:o&&o.t==='n'?String(o.v):'')}
    const hdr=r=>`'${OZX_SHEET}'!$${colLetter(ch.y.c-1)}$${ch.x.r1-1}`;
    const series=[{name:ch.title,nameRef:hdr(),values:new Array(n).fill(null),ref:sheetRef(ch.y.c,ch.y.r1,ch.y.r2)}];
    if(ch.y2) series.push({name:ch.n2||'Plan',nameRef:`'${OZX_SHEET}'!$${colLetter(ch.y2.c-1)}$${ch.x.r1-1}`,values:new Array(n).fill(null),ref:sheetRef(ch.y2.c,ch.y2.r1,ch.y2.r2)});
    const o0=B.W.get(ch.x.r1+','+ch.x.c),dateFmt=ch.kind==='line'&&o0&&o0.t==='n'?(o0.s&&o0.s.fmt)||'dd.mm.yyyy':null;
    const nums=dateFmt?cats.map(Number):null;
    return {spec:{kind:ch.kind,clean:1,showHidden:1,title:ch.title,titleRef:ch.titleRow?`'${OZX_SHEET}'!$${colLetter(ch.titleCol-1)}$${ch.titleRow}`:null,cats,catRef:cat,fmt:ch.fmt||LBLF,lblFmt:ch.fmt||LBLF,labels:ch.kind==='bar'||(ch.kind==='line'&&n<=13),zero:ch.kind==='bar'&&!ch.fark&&artiMi,series},dateFmt,nums,a:{c1:ch.c1-1,r1:ch.r1-1,c2:ch.c2-1,r2:ch.r2-1}};
  });
  /* Hesap sütunları (AA:AQ) ve grafik yardımcıları (60. sütundan sonrası) gruplanıp gizlenir: kenardaki + ile açılır.
     Sayfa şifresiz korunur; yalnız sarı hücreler (dönem, hedef, süzgeç) yazılabilir. Grafikler gizli hücreleri de çizer. */
  const ozCols=`<col min="1" max="1" width="2.5" customWidth="1"/><col min="2" max="18" width="12" customWidth="1"/><col min="27" max="27" width="28" customWidth="1" hidden="1" outlineLevel="1"/><col min="28" max="43" width="12" customWidth="1" hidden="1" outlineLevel="1"/><col min="60" max="110" width="12" customWidth="1" hidden="1" outlineLevel="1"/>`;
  const ozX=ozxSheetXml([...B.W.values()],S,{outline:1,prot:1,rowH:B.rowH,merges:B.merges,cfs:B.cfs,valids:B.valids,cols:ozCols,noGrid:1,tab:1,drawing:charts.length>0,print:`Otopano · ${tt('Kaynak','Source')}: ${STATE.fileName||tt('veri','data')}`});
  const dataX=ozxSheetXml(ozxDataCells(),S,{freeze:1,autoFilter:`A1:${colLetter(STATE.columns.length-1)}${STATE.N+1}`,cols:STATE.columns.map((c,k)=>`<col min="${k+1}" max="${k+1}" width="${Math.min(40,Math.max(10,c.name.length+2))}" customWidth="1"/>`).join('')});
  const files={
    '[Content_Types].xml':`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>${charts.length?'<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>'+charts.map((_,i)=>`<Override PartName="/xl/charts/chart${i+1}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>`).join(''):''}</Types>`,
    '_rels/.rels':`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
    'xl/workbook.xml':`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><bookViews><workbookView activeTab="0"/></bookViews><sheets><sheet name="${OZX_SHEET}" sheetId="1" r:id="rId1"/><sheet name="${OZX_DATA}" sheetId="2" r:id="rId2"/></sheets><definedNames><definedName name="_xlnm.Print_Area" localSheetId="0">'${OZX_SHEET}'!$A$1:$R$55</definedName><definedName name="_xlnm._FilterDatabase" localSheetId="1" hidden="1">'${OZX_DATA}'!$A$1:$${colLetter(STATE.columns.length-1)}$${STATE.N+1}</definedName>${(B.names||[]).map(x=>`<definedName name="${XML_ESC(x.n)}" localSheetId="0">${XML_ESC(x.ref)}</definedName>`).join('')}</definedNames><calcPr calcId="191029" fullCalcOnLoad="1"/></workbook>`,
    'xl/_rels/workbook.xml.rels':`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>`,
    'xl/worksheets/sheet1.xml':ozX,
    'xl/worksheets/sheet2.xml':dataX,
  };
  if(charts.length){
    files['xl/worksheets/_rels/sheet1.xml.rels']=`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdD1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/></Relationships>`;
    files['xl/drawings/drawing1.xml']=drawingXml(charts.map(c=>c.a));
    files['xl/drawings/_rels/drawing1.xml.rels']=`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${charts.map((_,i)=>`<Relationship Id="rId${i+1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart${i+1}.xml"/>`).join('')}</Relationships>`;
    charts.forEach((c,i)=>{let x=chartXml(c.spec);
      /* Tarih ekseni: kategoriler sayı (tarih) olarak, biçimiyle */
      if(c.dateFmt) x=x.replace(/<c:cat><c:strRef>[\s\S]*?<\/c:strRef><\/c:cat>/g,`<c:cat>${numRef(c.spec.catRef,c.nums,c.dateFmt)}</c:cat>`).replace('<c:numFmt formatCode="General" sourceLinked="0"/>',`<c:numFmt formatCode="${XML_ESC(c.dateFmt)}" sourceLinked="0"/>`);
      files[`xl/charts/chart${i+1}.xml`]=x});
  }
  files['xl/styles.xml']=S.xml();
  const CFB=XLSX.CFB,cfb=CFB.utils.cfb_new(),enc=new TextEncoder();
  Object.entries(files).forEach(([n,s])=>CFB.utils.cfb_add(cfb,'/'+n,enc.encode(s)));
  return new Uint8Array(CFB.write(cfb,{fileType:'zip',type:'array'}));
}
function ozExportXlsx(){
  const out=ozXlsxBytes();
  const blob=new Blob([out],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'});
  const url=URL.createObjectURL(blob);
  const a=el('a',{download:safeName((STATE.fileName||'Otopano').replace(/\.[^.]+$/,''))+'-ozet.xlsx',href:url});
  document.body.append(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(url),3000);
}
