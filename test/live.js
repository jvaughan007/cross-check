// Opens a running copy of the site and does the demo end to end, saving a real file.
// npm i playwright && npx playwright install chromium
// npx serve . -l 8080   then   node test/live.js http://localhost:8080/
const {chromium}=require(process.env.PLAYWRIGHT||'playwright'),fs=require('fs'),path=require('path');
const XLSX=require('../vendor/xlsx.full.min.js');
const base=process.argv[2]||'http://localhost:8080/';
let bad=0;const ok=(name,pass,more)=>{if(!pass)bad++;console.log((pass?'ok    ':'FAIL  ')+name+(more?'  '+more:''))};
(async()=>{
  const b=await chromium.launch();
  const ctx=await b.newContext({viewport:{width:1280,height:900},acceptDownloads:true}),p=await ctx.newPage();
  const errs=[],missing=[];p.on('pageerror',e=>errs.push(e.message));
  p.on('response',r=>{if(r.status()>=400&&r.url().startsWith(base))missing.push(r.url())});
  await p.goto(base);await p.waitForTimeout(1500);
  ok('website opens',(await p.innerText('h1')).includes('One of these'));
  ok('film loads',await p.evaluate(()=>new Promise(r=>{const v=document.createElement('video');v.muted=true;v.onloadedmetadata=()=>r(v.duration>5);v.onerror=()=>r(false);v.src='film.mp4'})));
  await p.click('a[href="app.html"] >> nth=0');await p.waitForSelector('.item');
  const ids=await p.$$eval('.item',e=>e.map(x=>x.dataset.id));ok('example workbook has findings',ids.length>5,ids.length+' shown');
  const orig=Buffer.from(await p.evaluate(()=>Array.from(__cc.exampleWorkbook.bytes)));
  for(const id of ids){await p.click(`.item[data-id="${id}"]`);const k=await p.$('[data-act=fix]');if(k)await k.click()}
  const [d]=await Promise.all([p.waitForEvent('download'),p.click('#saveFixed')]);
  const f=await d.path(),wb=XLSX.read(fs.readFileSync(f),{cellFormula:true,sheetStubs:true});
  ok('corrected copy downloads',/ corrected\.xlsx$/.test(d.suggestedFilename()),d.suggestedFilename());
  const was=XLSX.read(orig,{cellFormula:true});let n=0;
  for(const s of was.SheetNames)for(const a in was.Sheets[s])if(a[0]!=='!'){const x=was.Sheets[s][a],y=wb.Sheets[s][a]||{};if((x.f||'')!==(y.f||''))n++}
  ok('formulas changed in the copy',n>0,n+' cells');
  await p.setInputFiles('input[type=file]',{name:'corrected.xlsx',mimeType:'application/octet-stream',buffer:fs.readFileSync(f)});await p.waitForTimeout(800);
  const again=await p.evaluate(()=>({total:__cc.S.wb.Sheets['Job costing'].H15.v,left:__cc.S.result.findings.filter(x=>['typed','odd','short'].includes(x.type)).length,cells:__cc.S.result.stats.formulas}));
  ok('corrected copy goes back in clean',Math.abs(again.total-48078)<.01&&again.left===0,JSON.stringify(again));
  const tmp=path.join(require('os').tmpdir(),'upload me.xlsx');fs.writeFileSync(tmp,orig);
  await p.setInputFiles('input[type=file]',tmp);await p.waitForTimeout(800);
  ok('a file from disk opens',(await p.evaluate(()=>__cc.S.name))==='upload me.xlsx');
  const m=await (await b.newContext({viewport:{width:390,height:800},isMobile:true,hasTouch:true})).newPage();m.on('pageerror',e=>errs.push(e.message));
  for(const u of ['','app.html']){await m.goto(base+u);await m.waitForTimeout(900);ok('phone width fits: '+(u||'website'),await m.evaluate(()=>document.documentElement.scrollWidth<=innerWidth))}
  ok('no missing files',!missing.length,missing.join(' '));ok('no script errors',!errs.length,errs.join(' | '));
  await b.close();process.exit(bad?1:0);
})();
