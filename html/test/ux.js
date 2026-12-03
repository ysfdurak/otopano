const {chromium}=require('playwright');const path=require('path');const S=process.env.SCR+'/';
(async()=>{const b=await chromium.launch();const p=await (await b.newContext({viewport:{width:1366,height:768},locale:'tr-TR',acceptDownloads:true})).newPage().then(async p=>{await p.addInitScript(()=>{window.OTO_TEST_PANO=1});return p});const e=[];p.on('pageerror',x=>e.push(x.message));
await p.goto('file://'+path.join(__dirname,'..','dist','Otopano.html'));await p.setInputFiles('#file',path.join(__dirname,'out','k3.csv'));await p.waitForSelector('#app:not([hidden])');await p.waitForTimeout(500);
await p.screenshot({path:S+'v1.png'});
console.log('not',await p.locator('.ixnote').innerText());console.log('form yok',await p.locator('.ixask').count());
console.log('ilk grafik y',await p.evaluate(()=>Math.round(document.querySelector('#kpis').getBoundingClientRect().top)));
// Menu
console.log('excel gizli',await p.locator('#exportPano').isVisible());await p.click('#ddExport summary');console.log('acik',await p.locator('#exportPano').isVisible());await p.screenshot({path:S+'v2.png',clip:{x:320,y:0,width:1046,height:320}});
const [d]=await Promise.all([p.waitForEvent('download'),p.click('#exportPano')]);console.log('indirdi',d.suggestedFilename(),'kapandi',!(await p.locator('#exportPano').isVisible()));
await p.click('#ddMore summary');await p.click('#themeBtn');console.log('tema',await p.evaluate(()=>document.documentElement.dataset.theme));await p.click('#ddMore summary');await p.click('#themeBtn');
await p.click('#ddExport summary');await p.mouse.click(30,30);console.log('disari kapandi',!(await p.locator('#exportPano').isVisible()));
// Etkilesim
await p.click('.ixnote button:has-text("Nerede olsun")');await p.waitForTimeout(200);console.log('form',await p.locator('.ixask').count());await p.click('.ixask button:has-text("Şimdilik geç")');await p.waitForTimeout(200);console.log('not kalkti',await p.locator('.ixnote').count());
// Galeri
await p.click('#askBar button:has-text("Tüm grafikler")');await p.waitForTimeout(400);const f=p.locator('select[aria-label="Aile"]');console.log('aile',(await f.locator('option').allInnerTexts()).join(' | '));
const h0=await p.locator('#galCount').innerText();await f.selectOption({index:1});await p.waitForTimeout(300);console.log(h0,'->',await p.locator('#galCount').innerText());await p.screenshot({path:S+'v3.png'});
await p.click('#askBar button:has-text("Listeyi kapat")');
// Duzenleyici
const n0=await p.locator('.panel').count();
await p.locator('.panel button:has-text("Düzenle")').first().click();await p.waitForTimeout(150);console.log('tur gruplari',await p.locator('.edit select').first().locator('optgroup').evaluateAll(a=>a.map(x=>x.label+':'+x.children.length).join(' ')));
await p.locator('.panel button:has-text("Düzenle")').first().click().catch(()=>{});
// Sablon geri al
const before=await p.evaluate(()=>STATE.specs.length);await p.evaluate(()=>{const d=document.querySelector('#panoTools .panoset');if(d&&!d.open)d.open=true});await p.click('#openRep');await p.waitForTimeout(250);await p.click('.repdash .repmore summary');await p.click('.repdash .chip:has-text("Satış panosu")');await p.waitForTimeout(400);console.log('undo',await p.locator('#undoBar').innerText(),await p.evaluate(()=>STATE.specs.length));await p.screenshot({path:S+'v4.png'});
await p.click('#undoBar button:has-text("Önceki düzene dön")');await p.waitForTimeout(300);console.log('geri',await p.evaluate(()=>STATE.specs.length),before,await p.locator('#undoBar').isVisible());
console.log('sekmeler',(await p.locator('#modes button').allInnerTexts()).join(' | '));
await p.evaluate(()=>setMode('fx'));await p.waitForTimeout(150);console.log('fx menu',await p.locator('#ddExport').isVisible());await p.click('#modes button[data-m="pano"]');
await p.setViewportSize({width:390,height:800});await p.waitForTimeout(300);console.log('mobil',await p.evaluate(()=>[document.documentElement.scrollWidth,innerWidth]));await p.click('#ddExport summary');await p.waitForTimeout(100);console.log('mobil menu sigar',await p.evaluate(()=>{const r=document.querySelector('#ddExport .ddm').getBoundingClientRect();return [Math.round(r.left),Math.round(r.right)]}));await p.screenshot({path:S+'v5.png'});
console.log('HATALAR',e);await b.close()})().catch(x=>{console.error(x);process.exit(1)});
