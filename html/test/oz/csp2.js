const {chromium}=require('playwright');const path=require('path');
(async()=>{const b=await chromium.launch();const page=await b.newPage();const v=[];
 page.on('console',m=>v.push(m.text().slice(0,140)));
 await page.goto('file://'+path.join(__dirname,'..','..','dist','Otopano.html'));
 const r=await page.evaluate(()=>{window.__x=0;const s=document.createElement('script');s.textContent='window.__x=1';document.body.append(s);
   const i=new Image();i.src='https://example.com/a.png';document.body.append(i);
   let ev='';try{eval('1')}catch(e){ev=e.message.slice(0,60)}return {inline:window.__x,ev}});
 await page.waitForTimeout(500);console.log(r,v.filter(x=>/Content Security|Refused/.test(x)).length);await b.close()})();
