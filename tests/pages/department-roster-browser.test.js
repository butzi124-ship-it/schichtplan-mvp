'use strict';
const {test}=require('node:test');
const assert=require('node:assert/strict');
const fs=require('node:fs');
const http=require('node:http');
const path=require('node:path');
const {chromium}=require('@playwright/test');
const {build}=require('../../scripts/pages/build');

test('local roster fills each department without overwrites and survives a reload',{timeout:90000},async()=>{
 const {DIST}=build();
 const mime={'.html':'text/html; charset=utf-8','.js':'application/javascript; charset=utf-8','.css':'text/css; charset=utf-8'};
 const server=http.createServer((req,res)=>{
  const file=path.resolve(DIST,'.'+new URL(req.url,'http://127.0.0.1').pathname);
  if(!file.startsWith(DIST+path.sep)||!fs.existsSync(file)||!fs.statSync(file).isFile()){res.writeHead(404);res.end();return;}
  res.writeHead(200,{'Content-Type':mime[path.extname(file)]||'application/octet-stream','Cache-Control':'no-store'});
  res.end(fs.readFileSync(file));
 });
 await new Promise(resolve=>server.listen(0,'127.0.0.1',resolve));
 let browser;
 try{
  browser=await chromium.launch({executablePath:process.env.HUMBEL_CHROMIUM_PATH||undefined,args:['--no-sandbox']});
  const page=await browser.newPage({viewport:{width:390,height:844},locale:'de-DE',timezoneId:'Europe/Berlin'});
  const url='http://127.0.0.1:'+server.address().port;
  const fresh=await browser.newPage({viewport:{width:390,height:844},locale:'de-DE',timezoneId:'Europe/Berlin'});
  await fresh.goto(url+'/app.html?role=employee');
  await fresh.waitForFunction(()=>window.__FABOS_PAGES_READY);
  await fresh.getByRole('button',{name:'Start / Dashboard',exact:true}).click();
  await fresh.getByRole('button',{name:'Meine Schichten',exact:true}).click();
  await fresh.getByRole('row').filter({hasText:'Montag, 7. Dezember 2026'}).waitFor();
  await fresh.evaluate(()=>{
   const w=window.FABOS_BROWSER_WORKSPACE;
   const existing=w.load()||{data:structuredClone(window.__FABOS_SHIFT_CONTEXT.seed),approved:[]};
   existing.data.shift_assignments=[];w.save(existing);
  });
  await fresh.reload();
  await fresh.waitForFunction(()=>window.__FABOS_PAGES_READY);
  await fresh.getByRole('button',{name:'Start / Dashboard',exact:true}).click();
  await fresh.getByRole('button',{name:'Meine Schichten',exact:true}).click();
  await fresh.getByText('Dir wurde noch keine Schicht zugeteilt.',{exact:true}).waitFor();
  await fresh.close();
  const open=async code=>{
   await page.goto(url+'/app.html?role=lead&department='+code);
   await page.waitForFunction(()=>window.__FABOS_PAGES_READY);
   await page.getByRole('button',{name:'Personalverwaltung',exact:true}).click();
   await page.getByLabel('Planungstag').fill('2026-12-14');
  };
  for(const code of ['DR','FR','VZ','EN','HT','SL','QS','MO']){
   await open(code);
   await page.getByRole('button',{name:'Woche gleichmäßig belegen'}).click();
   await page.getByRole('status').filter({hasText:'Schichten eingetragen.'}).waitFor();
   await page.getByRole('cell',{name:'Normalschicht',exact:true}).waitFor();
  }
  await open('FR');
  await page.getByRole('button',{name:'Woche gleichmäßig belegen'}).click();
  await page.getByRole('status').filter({hasText:'Keine weiteren Schichten einzutragen.'}).waitFor();
  const data=await page.evaluate(()=>window.FABOS_BROWSER_WORKSPACE.load().data);
  for(const date of ['2026-12-07','2026-12-14']){
   const rows=data.shift_assignments.filter(s=>s.date===date);
   assert.deepEqual(['early','late','night','day'].map(k=>rows.filter(s=>s.shift_key===k).length),[14,14,14,8]);
  }
  const monday=data.shift_assignments.filter(s=>s.date==='2026-12-07');
  const counts=Object.fromEntries(['early','late','night','day'].map(k=>[k,monday.filter(s=>s.shift_key===k).length]));
  assert.deepEqual(counts,{early:14,late:14,night:14,day:8});
  assert.equal(data.shift_assignments.filter(s=>s.date==='2026-12-11'&&s.shift_key==='night'||s.date==='2026-12-12'||s.shift_key.startsWith('m50_')).length,0);
  const form=page.locator('[data-shift-form]');
  const extra=await form.getByLabel('Mitarbeiter').locator('option').nth(1).getAttribute('value');
  await page.getByLabel('Planungstag').fill('2026-12-11');
  assert.match(await form.locator('select[name="type"] option[value="night"]').innerText(),/freiwillig/);
  await page.getByLabel('Planungstag').fill('2026-12-12');
  await form.getByLabel('Mitarbeiter').selectOption(extra);
  await form.getByLabel('Schicht').selectOption('m50_early');
  await form.getByRole('button',{name:'Schicht speichern'}).click();
  await page.getByRole('status').filter({hasText:'Schicht gespeichert.'}).waitFor();
  await page.getByRole('cell',{name:/Maschine 50 · Frühschicht · 05:00–13:30/}).waitFor();
  const person=data.employees.find(e=>e.id===monday.find(x=>x.shift_key==='night').employee_id);
  await page.goto(url+'/app.html?role=employee&employee='+person.id);
  await page.waitForFunction(()=>window.__FABOS_PAGES_READY);
  await page.getByRole('button',{name:'Start / Dashboard',exact:true}).click();
  await page.getByRole('button',{name:'Meine Schichten',exact:true}).click();
  await page.getByRole('cell',{name:'Nachtschicht · 22:00–05:00',exact:true}).waitFor();
  assert.equal(await page.getByRole('cell',{name:'Nachtschicht · 21:30–05:00',exact:true}).count(),4);
 }finally{
  await browser?.close();
  await new Promise(resolve=>server.close(resolve));
 }
});
