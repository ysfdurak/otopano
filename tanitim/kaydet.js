/* Kısa tanıtım: gerçek ekran, kurgusal veri. TR/EN mp4 ve paylaşım görseli. Kullanım: NODE_PATH=$(npm root -g) node tanitim/kaydet.js (ffmpeg gerekir) */
const {chromium}=require('playwright');const path=require('path'),fs=require('fs'),{execFileSync}=require('child_process');
const URL='file://'+path.join(__dirname,'..','dist','Otopano.html');
const T={tr:['Raporunu olduğu gibi ver.','Birleştirilmiş hücre, yan yana aylar, ara toplam: önce düzeltmen gerekmez.','Tek sayfa özet: ne oldu, ne değişti, nereye bakmalı.','Karta tıkla: sayı hangi satırlardan geliyor?','Raporundaki toplamlar tutuyor mu?','Tutmayanı satırıyla ve nedeniyle söyler.','Dosyan bilgisayarından çıkmaz.'],
 en:['Give it your report as it is.','Merged cells, side-by-side months, subtotals: no tidying first.','A one-page summary: what happened, what changed, where to look.','Click a card: which rows does the number come from?','Do the totals in your report add up?','It names the row that is off, and why.','Your file never leaves your computer.']};
(async()=>{const b=await chromium.launch();for(const l of ['tr','en']){const dir=fs.mkdtempSync('/tmp/oto-');
 const c=await b.newContext({locale:l==='tr'?'tr-TR':'en-US',viewport:{width:1280,height:720}}),p=await c.newPage();await p.goto(URL);let n=0;const FPS=10;
 const shot=async()=>p.screenshot({path:`${dir}/${String(n++).padStart(4,'0')}.png`});
 const say=t=>p.evaluate(t=>{let e=document.getElementById('tanit');if(!e){e=document.createElement('div');e.id='tanit';e.style.cssText='position:fixed;left:50%;bottom:28px;transform:translateX(-50%);background:#16202c;color:#fff;font:600 24px/1.35 "Schibsted Grotesk",sans-serif;padding:14px 24px;border-radius:8px;z-index:99999;max-width:1000px;text-align:center;white-space:nowrap';document.body.append(e)}e.textContent=t},t);
 const hold=async s=>{await shot();const f=`${dir}/${String(n-1).padStart(4,'0')}.png`;for(let i=1;i<s*FPS;i++)fs.linkSync(f,`${dir}/${String(n++).padStart(4,'0')}.png`)};
 const scroll=async(to,s)=>{const a=await p.evaluate(()=>scrollY),k=Math.round(s*FPS);for(let i=1;i<=k;i++){const t=i/k,e=t<.5?2*t*t:1-Math.pow(-2*t+2,2)/2;await p.evaluate(y=>scrollTo(0,y),a+(to-a)*e);await shot()}};
 const X=T[l];await say(X[0]);await hold(2.2);await say(X[1]);await hold(2.6);
 await p.click('#sampleWide');await p.waitForSelector('.oz-card');await p.waitForTimeout(300);await say(X[2]);await hold(2.6);await scroll(420,1.4);await hold(1.2);
 await scroll(0,.8);await p.click('.oz-card');await p.waitForTimeout(300);await say(X[3]);const y=await p.evaluate(()=>{const c=document.querySelector('.oz-card');return c.getBoundingClientRect().top+scrollY-90});await scroll(y,.6);await hold(2.6);
 await p.reload();await p.click('#sampleBad');await p.waitForSelector('.oz-card');await say(X[4]);await hold(2.2);await p.evaluate(()=>{document.querySelector('.oz-audit').style.outline='4px solid #2a78d6'});await say(X[5]);await hold(3.4);
 await p.evaluate(()=>{document.getElementById('start').hidden=false;document.getElementById('app').hidden=true;scrollTo(0,0)});await say(X[6]);await hold(2.2);
 execFileSync('ffmpeg',['-nostdin','-y','-loglevel','error','-framerate',String(FPS),'-i',dir+'/%04d.png','-c:v','libx264','-pix_fmt','yuv420p','-crf','24','-preset','slow','-movflags','+faststart',path.join(__dirname,`otopano_${l}.mp4`)]);
 if(l==='tr'){await p.evaluate(()=>document.getElementById('tanit').remove());await p.setViewportSize({width:1200,height:630});await p.screenshot({path:path.join(__dirname,'paylasim.png')})}
 await p.setViewportSize({width:1280,height:800});await p.reload();await p.click('#sampleBad');await p.waitForSelector('.oz-card');await p.screenshot({path:path.join(__dirname,`denetim_${l}.png`)});
 fs.rmSync(dir,{recursive:true});await c.close()}await b.close()})();
