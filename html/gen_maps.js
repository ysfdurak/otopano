// Harita verisini HTML ve eklentinin paylaştığı tek bir küçük biçime çevirir.
// Biçim: bölge adı | halkalar virgülle, her nokta iki karakterlik 36 tabanlı x ve y. Bölgeler arasında satır sonu.
const fs=require('fs'),path=require('path');
const nm=path.join(__dirname,'node_modules');
const topo=require(path.join(nm,'topojson-client/dist/topojson-client.min.js'));
const B=1295;
const enc=v=>{const n=Math.max(0,Math.min(B,Math.round(v)));return n.toString(36).padStart(2,'0')};
function dp(pts,tol){
  if(pts.length<4) return pts;
  const keep=new Uint8Array(pts.length);keep[0]=keep[pts.length-1]=1;
  const st=[[0,pts.length-1]];
  while(st.length){
    const [a,b]=st.pop();let mx=0,ix=-1;
    const [x1,y1]=pts[a],[x2,y2]=pts[b],dx=x2-x1,dy=y2-y1,L=Math.hypot(dx,dy);
    for(let i=a+1;i<b;i++){const d=L<1e-9?Math.hypot(pts[i][0]-x1,pts[i][1]-y1):Math.abs(dy*pts[i][0]-dx*pts[i][1]+x2*y1-y2*x1)/L;if(d>mx){mx=d;ix=i}}
    if(mx>tol&&ix>0){keep[ix]=1;st.push([a,ix],[ix,b])}
  }
  return pts.filter((_,i)=>keep[i]);
}
const area=r=>{let s=0;for(let i=0;i<r.length;i++){const [a,b]=r[i],[c,d]=r[(i+1)%r.length];s+=a*d-c*b}return Math.abs(s)/2};
function unwrap(r){let c=false;for(let i=1;i<r.length;i++)if(Math.abs(r[i][0]-r[i-1][0])>180)c=true;return c?r.map(([x,y])=>[Math.min(180,x<0?x+360:x),y]):r}
function make(id,label,features,opt){
  opt=opt||{};const tol=opt.tol||3,minA=opt.minA||30;
  let polys=[];
  features.forEach(f=>{
    if(!f.geometry) return;
    const g=f.geometry,ps=g.type==='Polygon'?[g.coordinates]:g.coordinates;
    const rings=[];ps.forEach(p=>rings.push(unwrap(p[0])));
    polys.push({n:f.n,rings});
  });
  let x0=1e9,x1=-1e9,y0=1e9,y1=-1e9;
  polys.forEach(p=>p.rings.forEach(r=>r.forEach(([x,y])=>{
    if(opt.clip&&(x<opt.clip[0]||x>opt.clip[2]||y<opt.clip[1]||y>opt.clip[3])) return;
    x0=Math.min(x0,x);x1=Math.max(x1,x);y0=Math.min(y0,y);y1=Math.max(y1,y)})));
  const mid=(y0+y1)/2,kx=Math.cos(mid*Math.PI/180),w=(x1-x0)*kx,h=y1-y0,sc=B/Math.max(w,h);
  const out=[];let pts=0;
  polys.forEach(p=>{
    const rs=[];
    p.rings.forEach(r=>{
      const q=r.map(([x,y])=>[(x-x0)*kx*sc,(y1-y)*sc]);
      const cl=opt.clip?q.map(([a,b])=>[Math.max(0,Math.min(B,a)),Math.max(0,Math.min(B,b))]):q;
      const s=dp(cl,tol);
      if(s.length>=3&&area(s)>=minA) rs.push(s);
    });
    if(!rs.length){
      // en büyük halkayı koru
      const big=p.rings.map(r=>r.map(([x,y])=>[(x-x0)*kx*sc,(y1-y)*sc])).sort((a,b)=>area(b)-area(a))[0];
      const s=dp(big,tol);if(s.length>=3) rs.push(s);else return;
    }
    pts+=rs.reduce((a,r)=>a+r.length,0);
    out.push(p.n+'|'+rs.map(r=>r.map(([a,b])=>enc(a)+enc(b)).join('')).join(','));
  });
  return {id,label,w:Math.round(w*sc),h:Math.round(h*sc),data:out.join('\n'),pts,n:out.length};
}
const res=[];
// Türkiye: ağır SVG yolları kütüphaneden, build.py ile aynı kaynak
const trSrc=fs.readFileSync(path.join(__dirname,'src/_tr_paths.json'),'utf8');
const tr=JSON.parse(trSrc);
{
  const feats=tr.map(p=>{
    const rings=[];let cur=[];
    const toks=p.path.match(/[MLZmlz]|-?\d+(?:\.\d+)?/g);let i=0,cmd='M',lx=0,ly=0;
    while(i<toks.length){
      const t=toks[i];
      if(/[MLZmlz]/.test(t)){cmd=t;i++;if(/[zZ]/.test(t)){if(cur.length)rings.push(cur);cur=[]}continue}
      const x=+toks[i],y=+toks[i+1];i+=2;
      const ax=cmd==='m'||cmd==='l'?lx+x:x,ay=cmd==='m'||cmd==='l'?ly+y:y;
      if(cmd==='M'||cmd==='m'){if(cur.length)rings.push(cur);cur=[]; cmd=cmd==='M'?'L':'l'}
      cur.push([ax,-ay]);lx=ax;ly=ay;
    }
    if(cur.length)rings.push(cur);
    return {n:p.name,geometry:{type:'MultiPolygon',coordinates:rings.map(r=>[r])}};
  });
  res.push(make('tr','Türkiye',feats,{tol:4,minA:60}));
  res[0].kx=1;
}
// Dünya ve Avrupa
const wTopo=JSON.parse(fs.readFileSync(path.join(nm,'world-atlas/countries-110m.json'),'utf8'));
const wf=topo.feature(wTopo,wTopo.objects.countries).features.map(f=>({n:String(f.id||f.properties.name),geometry:f.geometry,name:f.properties.name}));
const _tr=JSON.parse(fs.readFileSync(path.join(nm,'i18n-iso-countries/langs/tr.json'),'utf8')).countries;
const _en=JSON.parse(fs.readFileSync(path.join(nm,'i18n-iso-countries/langs/en.json'),'utf8')).countries;
const _cd=JSON.parse(fs.readFileSync(path.join(nm,'i18n-iso-countries/codes.json'),'utf8'));
const a2n={};_cd.forEach(c=>{a2n[c[2]]=c[0]});
const first=v=>Array.isArray(v)?v[0]:v;
const trName=f=>{const a=a2n[String(f.n).padStart(3,'0')];return (a&&_tr[a]?first(_tr[a]):f.name)};
wf.forEach(f=>{f.tr=trName(f);f.alt=(a2n[String(f.n).padStart(3,'0')]&&_en[a2n[String(f.n).padStart(3,'0')]])?first(_en[a2n[String(f.n).padStart(3,'0')]]):f.name});
const label=f=>f.tr===f.alt?f.tr:`${f.tr}/${f.alt}`;
res.push(make('world','Dünya',wf.filter(f=>f.name!=='Antarctica').map(f=>({n:label(f),geometry:f.geometry})),{tol:3,minA:40}));
const EU=['Albania','Austria','Belarus','Belgium','Bosnia and Herz.','Bulgaria','Croatia','Cyprus','Czechia','Denmark','Estonia','Finland','France','Germany','Greece','Hungary','Iceland','Ireland','Italy','Kosovo','Latvia','Lithuania','Luxembourg','Macedonia','North Macedonia','Moldova','Montenegro','Netherlands','Norway','Poland','Portugal','Romania','Serbia','Slovakia','Slovenia','Spain','Sweden','Switzerland','Turkey','Ukraine','United Kingdom','Russia'];
res.push(make('eu','Avrupa',wf.filter(f=>EU.includes(f.name)).map(f=>({n:label(f),geometry:f.geometry})),{tol:3,minA:40,clip:[-25,34,45,71]}));
// Ülke içi bölgeler: datamaps (MIT)
const C=[['us','ABD','usa'],['de','Almanya','deu'],['fr','Fransa','fra'],['gb','Birleşik Krallık','gbr'],['ca','Kanada','can'],['au','Avustralya','aus'],['br','Brezilya','bra'],['in','Hindistan','ind'],['mx','Meksika','mex'],['es','İspanya','esp'],['it','İtalya','ita'],['jp','Japonya','jpn']];
C.forEach(([id,lab,code])=>{
  const s=fs.readFileSync(path.join(nm,`datamaps/dist/datamaps.${code}.js`),'utf8');
  const a=s.indexOf(`Datamap.prototype.${code}Topo = `);
  const st=s.indexOf('{',a);let d=0,i=st,inS=false;
  for(;i<s.length;i++){const ch=s[i];if(inS){if(ch==='\\')i++;else if(ch==='"')inS=false;continue}if(ch==='"')inS=true;else if(ch==='{')d++;else if(ch==='}'){d--;if(d===0)break}}
  const T=JSON.parse(s.slice(st,i+1));
  const key=Object.keys(T.objects)[0];
  const fc=topo.feature(T,T.objects[key]).features.map(f=>({n:(f.properties.name||f.id||'').replace(/[|\n]/g,' '),geometry:f.geometry})).filter(f=>f.n);
  const opt={tol:4,minA:60};
  if(id==='us') opt.clip=[-126,24,-66,50];
  if(id==='fr') opt.clip=[-6,41,10,52];
  if(id==='es') opt.clip=[-10,35,5,44.5];
  if(id==='ca') opt.tol=6;
  res.push(make(id,lab,fc,opt));
});
res.forEach(r=>console.log(r.id,r.label,'bolge',r.n,'nokta',r.pts,'bayt',r.data.length,r.w,r.h));
console.log('toplam',res.reduce((a,r)=>a+r.data.length,0));
fs.writeFileSync(path.join(__dirname,'src/mapdata.json'),JSON.stringify(res.map(({id,label,w,h,data})=>({id,label,w,h,data}))));
