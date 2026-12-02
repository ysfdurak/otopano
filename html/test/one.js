const {chromium}=require('playwright');const path=require('path');
(async()=>{const b=await chromium.launch();const page=await (await b.newContext({viewport:{width:1440,height:900},locale:'tr-TR'})).newPage().then(async p=>{await p.addInitScript(()=>{window.OTO_TEST_PANO=1});return p});
page.on('pageerror',e=>console.log('PAGE',e.message));page.on('console',m=>console.log(m.type(),m.text().slice(0,300)));
await page.goto('file://'+path.join(__dirname,'..','dist','Otopano.html')+'#tumformuller');
const f=path.join(__dirname,'fixtures',process.argv[2]);
await page.setInputFiles('#file',f);await page.waitForTimeout(3000);
console.log(await page.evaluate(()=>({hidden:document.getElementById('app').hidden,err:document.getElementById('error').textContent,names:STATE.names,N:STATE.N,notes:STATE.notes,cols:STATE.columns&&STATE.columns.map(c=>[c.name,c.type,c.agg,c.missing,c.invalid,c.uniq,c.unit].join('|'))})));
await page.screenshot({path:path.join(__dirname,'shots','one.png'),fullPage:true});
await b.close()})();
