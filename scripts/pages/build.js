'use strict';
// Build a static, synthetic, browser-local FABOS showcase. No Supabase or Node service in output.
const fs=require('node:fs');
const path=require('node:path');
const {rowsByTable,installSupabaseMock}=require('../../tests/helpers/supabase-mock');
const {buildDemoPreview,renderDemoPlan,renderDemoPlanBody,projectProductionRows}=require('../preview/fabos-demo-adapter');
const {sharedDemoCounts}=require('./shared-counts');
const {demoInventory}=require('./demo-inventory');
const {demoSetup}=require('./demo-setup');
const {demoProductionCounts}=require('./demo-production-counts');
const {demoArticles,seedDemoArticles}=require('./demo-articles');
const {demoLearning}=require('./demo-learning');
const {demoArticleOrders,seedDemoArticlePlans}=require('./demo-article-orders');
const {start:rosterStart,propose:proposeRoster}=require('./demo-shift-planning');
const ROOT=path.resolve(__dirname,'../..');
const DIST=path.join(ROOT,'dist-pages');
function copyDir(dir){
 const dest=path.join(DIST,dir);fs.mkdirSync(dest,{recursive:true});
 for(const item of fs.readdirSync(path.join(ROOT,dir),{withFileTypes:true})){
  const relative=path.join(dir,item.name),from=path.join(ROOT,relative),to=path.join(DIST,relative);
  if(item.isDirectory())copyDir(relative);
  else if(item.isFile())fs.copyFileSync(from,to);
 }
}
function hideInternalNames(text){
 for(const [real,fiction] of [['Lavdrim','Finn'],['Roger','Emil'],['Dashmir','Nico'],['Thomas','Lukas'],['Musa','Leon'],['Ardian','Tim']]){
  text=text.replace(new RegExp('\\b'+real+'\\b','g'),fiction);
 }
 return text;
}
function visibleName(s){return String(s||'').replace(/\bDEMO[ -]?/gi,'').trim();}
function build(){
 fs.rmSync(DIST,{force:true,recursive:true});fs.mkdirSync(DIST,{recursive:true});
 for(const directory of ['js','css','img'])copyDir(directory);
 const tailwind=path.join(DIST,'tests','fixtures');fs.mkdirSync(tailwind,{recursive:true});
 fs.copyFileSync(path.join(ROOT,'tests/fixtures/app-tailwind.css'),path.join(tailwind,'app-tailwind.css'));
 let app=fs.readFileSync(path.join(ROOT,'schichtplan_mvp.js'),'utf8');
 // Change only the generated Pages app, keeping protected product logic untouched.
 const hooks=[
  ["  canCreate: () => canAccessProduction() && articleMaster.hasAccess(),", '  canCreate: () => ["lead","master"].includes(window.__FABOS_SHIFT_CONTEXT?.role) && articleMaster.hasAccess(),'],
  ["  canEnter: () => articleMaster.hasAccess(),", "  canEnter: () => false,"],
  ["function renderProductionStationScrapClarifyControls(station, canEdit) {", "function renderProductionStationScrapClarifyControls(station, canEdit) {\n  if (window.__FABOS_SHIFT_CONTEXT?.role === \"admin\") canEdit = false;"],
  ["async function adjustProductionStationAmount(stationId, type, delta, options = {}) {", "async function adjustProductionStationAmount(stationId, type, delta, options = {}) {\n  if (window.FabosDemoProductionCounts) {\n    if (delta > 0 && !options.qaCauseId) return openProductionQaCauseModal(stationId, type);\n    const station = getProductionOrderStationById(stationId), anchor = `amount:${stationId}:${type}`;\n    const field = type === \"scrap\" ? \"scrap_total\" : \"clarify_total\";\n    const result = window.FabosDemoProductionCounts.book({operation:stationId, kind:type, delta:delta > 0 ? 1 : -1,\n      expected:station?.[field] || 0,cause:options.qaCauseId,note:options.note || \"\"});\n    if (result.error) {\n      setProductionStatus(result.error.message, true, anchor);\n      renderPreservingScroll(anchor);\n      return;\n    }\n    const op = result.data.op;\n    updateProductionOrderStationInState(stationId,{scrap_total:op.scrap_qty,clarify_total:op.clarify_qty || 0});\n    await refreshProductionStationEventsFromSupabase();\n    setProductionStatus(\"\");\n    renderPreservingScroll(anchor,options.scrollAnchorTop);\n    showProductionCounterFeedback(anchor,type,type === \"scrap\" ? \"Ausschuss gespeichert.\" : \"Abklärmenge gespeichert.\");\n    return;\n  }"],
  ["    content = renderModulePlaceholder(\n      \"Ausschuss / Abklärung\",\n      \"Ausschuss-Abklärung wird später mit Stückzahl und Protokoll verbunden.\",\n    );", "    content = renderProductionProtocolTab();"],
  ["  if (currentUser.role === \"employee\") tabs.push(\"werkzeugverwaltung\");", "  if (currentUser.role === \"employee\") { tabs.push(\"werkzeugverwaltung\"); if (!tabs.includes(\"produktion\")) tabs.push(\"produktion\"); }"],
  ["function renderProduction() {", "function renderProduction() {\n  if (currentUser?.role === \"employee\" && state.productionSubTab !== \"articles\") return `<div class=\"h-production bg-white rounded-xl shadow p-4\"><h2>Produktion</h2>${articleMaster.hasAccess() ? `<button onclick=\"setProductionSubTab('articles')\">Artikelstamm</button>` : \"\"}${setupTimes.render()}</div>`;"],
  ["    content = renderModulePlaceholder(\n      \"Spannungen\",\n      \"Spannungen werden später Maschinen und Aufträgen zugeordnet.\",\n    );", "    content = setupTimes.render();"],
  ["${setupTimes.renderGeneral()}", "${[\"produktion\"].includes(currentTab) ? setupTimes.renderGeneral() : \"\"}"],
  ["  if (error) {\n    console.warn(\"Tool-Journal konnte nicht in Supabase gespeichert werden\", error);\n    state.toolJournal.unshift(localEntry);\n    return localEntry;\n  }\n\n  state.toolJournal.unshift(localEntry);\n  return localEntry;", "  // Pages writes the journal with the stock adjustment, then adds the original UI's description.\n  if (error) console.warn(\"Fiktiver Journaleintrag konnte nicht ergänzt werden\", error);\n  await loadToolJournalFromSupabase();\n  return localEntry;"],
  ["  if (currentUser.role === \"department_admin\") tabs.push(\"produktion\");", "  if (currentUser.role === \"department_admin\") {\n    tabs.push(\"produktion\");\n    if (window.FabosDemoShiftPlanning?.canPlan() && !tabs.includes(\"personalverwaltung\")) tabs.push(\"personalverwaltung\");\n  }"],
  ["        ? renderMyShifts()", "        ? window.FabosDemoShiftPlanning.renderEmployee()"],
  ["function renderPersonalManagement() {\n  if (!canManagePersonnel()) {", "function renderPersonalManagement() {\n  if (window.FabosDemoShiftPlanning.canPlan() && currentUser?.role === \"department_admin\") {\n    return `<div class=\"bg-white rounded-xl shadow p-4 space-y-4\">\n      <h2 class=\"text-lg font-semibold\">Personalverwaltung</h2>\n      ${window.FabosDemoShiftPlanning.renderLead()}\n    </div>`;\n  }\n  if (!canManagePersonnel()) {"],
  ["function renderProductionStationEmployeeCounter(station, entry, canEdit) {", "function renderProductionStationEmployeeCounter(station, entry, canEdit) {\n  if (window.__FABOS_SHIFT_CONTEXT?.role === \"admin\") canEdit = false;"],
 ];
 for(const [before,after] of hooks){
  if(app.split(before).length!==2)throw Error('Missing or ambiguous Pages source hook: '+before);
  app=app.replace(before,after);
 }
 let opsSource=fs.readFileSync(path.join(ROOT,'js/operations.js'),'utf8');
 const opsHooks=[
  ['if(entry?.enabled())return entry.render();','/* Pages uses the existing article-based form below. */'],
  ["const editable=row.status==='draft';", 'const editable=row.status==="draft"&&allowed();'],
  ['${root.HUMBEL_OP_ROUTING_ENABLED===true?', '${false?'],
  ['unveränderlicher Snapshot','Auftragskopie im Browser'],
  ['Neue BA mit unveränderlichem OP-Snapshot angelegt.','Fiktiven BA mit OP-Kopie angelegt.'],
 ];
 for(const [before,after] of opsHooks){
  if(opsSource.split(before).length!==2)throw Error('Missing or ambiguous Pages operations hook: '+before);
  opsSource=opsSource.replace(before,after);
 }
 fs.writeFileSync(path.join(DIST,'js','operations.js'),opsSource);
 let articleSource=fs.readFileSync(path.join(ROOT,'js/article-master.js'),'utf8');
 const articleHooks=[
  ['function responsible(department) { return access()', 'function responsible(department) { return ["lead","master"].includes(root.__FABOS_SHIFT_CONTEXT?.role) && access()'],
  ["${button('new','Neuer Artikel')}", '${["lead","master"].includes(root.__FABOS_SHIFT_CONTEXT?.role) ? button("new","Neuer Artikel") : ""}'],
  ['        rows = [result, ...rows.filter(r => r.id !== result.id)];', '        rows = await rpc("article_master_list", {p_query:query});'],
  ['      if (!access()) return;', '      if (!access() || !["lead","master"].includes(root.__FABOS_SHIFT_CONTEXT?.role)) return;'],
 ];
 for(const [before,after] of articleHooks){
  if(articleSource.split(before).length!==2)throw Error('Missing or ambiguous Pages article hook: '+before);
  articleSource=articleSource.replace(before,after);
 }
 fs.writeFileSync(path.join(DIST,'js','article-master.js'),articleSource);
 let learnSource=fs.readFileSync(path.join(ROOT,'js/learning.js'),'utf8');
 function learnReplace(before,after){
  if(learnSource.split(before).length!==2)throw Error('Missing or ambiguous Pages learning hook: '+before.slice(0,90));
  learnSource=learnSource.replace(before,after);
 }
 learnReplace('if(v.game_ready&&v.enabled&&!v.unit&&new Date(v.next_offer)<=new Date())','if(v.auto_offer===true&&v.game_ready&&v.enabled&&!v.unit&&new Date(v.next_offer)<=new Date())');
 learnReplace('Vorgang serverseitig bestätigt.','Fiktiver Lernstand im Browser gespeichert.');
 learnReplace('Pflichtnachweise sind unabhängig von Gamification. Ein Theoriequiz ersetzt keine praktische Unterweisung.','Fiktive Theorieübung. Kein Nachweis einer praktischen Sicherheitsunterweisung oder Tätigkeitsfreigabe.');
 learnReplace('Privater Lernfortschritt · keine öffentliche Fehlerbewertung','Fiktiver Lernfortschritt in diesem Browser · standardmäßig privat');
 learnReplace('Gamification noch nicht serverseitig freigegeben. Sicherheitsunterweisungen bleiben ein eigener Bereich.','Für diese Rolle gibt es kein persönliches Lernspiel. Theorieübungen bleiben ein eigener Bereich.');
 learnReplace("[['30m','30 Minuten'],['today','Später heute'],['next_workday','Nächster bestätigter Arbeitstag']]","[['30m','30 Minuten'],['today','Später heute']]");
 learnReplace("Theorie bestanden – Bestätigung der tatsächlichen Unterweisung offen","Theorie bestanden (Simulation, keine praktische Unterweisung)");
 learnReplace("Aktiviert. Lernangebote werden unregelmäßig geplant, Wiederholungen bevorzugt.","Aktiviert. Fiktive Fragen werden auf Abruf geöffnet.");
 learnReplace("Nächster regulärer Termin: ${escape(new Date(data.next_offer).toLocaleString('de-CH'))}. Ohne passende freigegebene Frage oder bestätigten sicheren Kontext entsteht kein Angebot.","Öffne eine fiktive Testfrage auf Abruf.");
 learnReplace("<label><input type=\"checkbox\" data-learn-visible ${data.visible?'checked':''}> Kollegensichtbarkeit (jederzeit widerrufbar)</label>","");
 const removeLearningStart=learnSource.indexOf('<form data-learn-education>'),removeLearningEnd=learnSource.indexOf('<form data-learn-assign>');
 if(removeLearningStart<0||removeLearningEnd<=removeLearningStart)throw Error('Missing Pages learning administration boundary');
 learnSource=learnSource.slice(0,removeLearningStart)+learnSource.slice(removeLearningEnd);
 const confirmStart=learnSource.indexOf("${a.theory_passed_at&&!a.confirmed_at?'<label>Beleg"),confirmEnd=learnSource.indexOf('</form>',confirmStart);
 if(confirmStart<0||confirmEnd<=confirmStart)throw Error('Missing Pages theory-only boundary');
 learnSource=learnSource.slice(0,confirmStart)+"${a.theory_passed_at?'Fiktive Theorieübung bestanden, keine praktische Unterweisung':'Theorieprüfung offen'}"+learnSource.slice(confirmEnd);
 fs.writeFileSync(path.join(DIST,'js','learning.js'),learnSource);
 const setupSource=fs.readFileSync(path.join(ROOT,'js/setup-times.js'),'utf8');
 const pauseButton=`<button data-setup="\${data.paused?'return':'pause'}" \${busy?'disabled':''}>\${data.paused?'Aus Pause zurückmelden':'Zur Pause abmelden'}</button>`;
 if(setupSource.split(pauseButton).length!==2)throw Error('Missing or ambiguous Pages setup pause button');
 fs.writeFileSync(path.join(DIST,'js','setup-times.js'),setupSource
  .replace(pauseButton,'')
  .replace('Fertigungsdokumentation · MOBATIME bleibt führend für Arbeitszeiten.','Rüstbuchungen sind fiktiv und bleiben in diesem Browser.')
  .replace('Zeitbuchung mit Serverzeit und Audit bestätigt.','Fiktive Rüstzeit im Browser gespeichert.'));
 app=hideInternalNames(app);
 fs.writeFileSync(path.join(DIST,'schichtplan_mvp.js'),app);
 const {data,rows}=buildDemoPreview(rowsByTable);
  if(data.departments.length!==8||data.employees.length!==50||data.machines.length!==48||data.orders.length!==50||rows.production_orders.length!==50)throw Error('Incomplete FABOS seeded test environment');
 // Synthetic shift hours; do not activate the retired company rotation.
 for(const [key,name,start,end] of [['late','Spätschicht','14:00','22:00'],['night','Nachtschicht','22:00','06:00']]){
  rows.shift_definitions.push({id:'shift-'+key,shift_key:key,name,start_time:start,end_time:end,requires_time:true,active:true});
 }
 const actors={
  admin:{role:'admin',uid:'00000000-0000-4000-8000-000000000001',name:'FABOS Administration'},
  lead:{role:'department_admin',uid:'00000000-0000-4000-8000-000000000002',name:data.employees[5].display_name},
  employee:{role:'employee',uid:'00000000-0000-4000-8000-000000000003',name:data.employees[6].display_name}
 };
 const actor=actors.admin;
 rows.employees[0]={...rows.employees[0],auth_user_id:actor.uid,role:actor.role,employee_type:'admin',display_name:actor.name,first_name:'FABOS',last_name:'Administration',department_id:data.departments[0].id};
 for(const [key,employeeIndex] of [['lead',5],['employee',6]]){
  const target=rows.employees.find(e=>e.id===data.employees[employeeIndex].id);
  if(!target)throw Error('Demo persona missing: '+key);
  target.auth_user_id=actors[key].uid;
 }
 for(const machine of rows.production_machines)machine.name=visibleName(machine.name);
 for(const order of rows.production_orders)order.ba_number=visibleName(order.ba_number);
 for(const [i,tool] of rows.tools.entries()){
  tool.t_number=visibleName(tool.t_number);tool.article_no=visibleName(tool.article_no);
  tool.shelf=(i+1)+'A';
 }
 data.inventory={tools:rows.tools.map(t=>Object.fromEntries(['id','shelf','stock','ordered','ordered_qty','is_borrowed','borrowed_to','borrowed_at'].map(k=>[k,t[k]]))),journal:[]};
 for(const machine of data.machines)machine.name=visibleName(machine.name);
 for(const order of data.orders)order.ba_number=visibleName(order.ba_number);
 for(const op of data.operations)op.machine=visibleName(op.machine);
 data.article_revisions=seedDemoArticles(data);
 seedDemoArticlePlans(data);
 data.shift_assignments=data.departments.flatMap(d=>proposeRoster(data,d.id,rosterStart));
 const mock=`(()=>{const rows=${JSON.stringify(rows)},seed=${JSON.stringify(data)},workspace=window.FABOS_BROWSER_WORKSPACE,data=workspace.load()?.data||seed;
  const actors=${JSON.stringify(actors)},params=new URLSearchParams(location.search),requested=params.get('role');
  const role=['master','admin','lead','employee'].includes(requested)?requested:'admin';
  (${projectProductionRows.toString()})(rows,data);
  for(const tool of rows.tools){tool.t_number=tool.t_number.replace(/^DEMO-/,'');tool.article_no=tool.article_no.replace(/^DEMO-/,'');}
  const defaultDept=data.departments.find(d=>d.code==='FR');
  const dept=data.departments.find(d=>d.code===params.get('department'))||defaultDept;
  const person=role==='lead'?data.employees.find(e=>e.id===dept.leader_employee_id)
    :role==='employee'?(data.employees.find(e=>e.id===params.get('employee')&&e.role==='employee')||data.employees.find(e=>e.department_id===defaultDept.id&&e.role==='employee')):null;
  const actor=person?{role:person.role,uid:person.id,name:person.display_name}:actors.admin;
  window.__FABOS_SHIFT_CONTEXT={seed,role,actor,definitions:rows.shift_definitions};
  if(person)rows.employees.find(e=>e.id===person.id).auth_user_id=actor.uid;
  (${installSupabaseMock.toString()})(rows);window.__PREVIEW_ACTORS=actors;window.__PREVIEW_ACTOR=actor;
  window.__FABOS_PAGES_EXPECTED={employees:rows.employees.length,orders:rows.production_orders.length};
  const make=window.supabase.createClient;
  window.supabase.createClient=(...args)=>{
   const client=make(...args);
   const paused=()=>document.querySelector('.fab-personal-pause')?.dataset.paused==='true';
   const counts=(${demoProductionCounts.toString()})(workspace,seed,actor,role,paused);
   window.FabosDemoProductionCounts=counts;
   const production=(${sharedDemoCounts.toString()})(client,rows,counts);
   const stock=(${demoInventory.toString()})(workspace,seed,rows,actor,role,paused);
   const setup=(${demoSetup.toString()})(workspace,seed,actor,role,paused);
   const articles=(${demoArticles.toString()})(workspace,seed,actor,role);
   const learn=(${demoLearning.toString()})(workspace,seed,actor,role);
   // Delay reading the Operations helpers until the scripts have loaded in this page.
   const applyArticleOrder=(${demoArticleOrders.toString()})(workspace,seed,actor,role,
    (...a)=>window.HumbelOperations.normalize(...a),(...a)=>window.HumbelOperations.parseBarcode(...a));
   const articleOrders=async(name,body)=>{
    const result=await applyArticleOrder(name,body);
    if(name==='order_from_article'&&result?.data)(${projectProductionRows.toString()})(rows,workspace.load().data);
    return result;
   };
   return {...client,from:table=>stock(table)||production(table),
    rpc:async(name,body)=>(await setup(name,body))??(await articles(name,body))??(await learn(name,body))??(await articleOrders(name,body))??{data:null,error:{code:'42501',message:'No shared database in this browser-only preview'}}};
  };
 })();window.__PREVIEW_DEMO=true;window.__PREVIEW_ONLINE=true;`;
 fs.writeFileSync(path.join(DIST,'pages-bootstrap.js'),mock);
 let html=fs.readFileSync(path.join(ROOT,'schichtplan_mvp.html'),'utf8');
 const replaced = [
  ['<script src="https://cdn.tailwindcss.com"></script>','<link rel="stylesheet" href="./tests/fixtures/app-tailwind.css">'],
  ['<script src="https://cdn.jsdelivr.net/npm/@supabase/supabase-js@2"></script>','<script src="./browser-workspace.js"></script><script src="./pages-bootstrap.js"></script>'],
 ];
 for(const [before,after] of replaced){if(!html.includes(before))throw Error('Expected HTML dependency not found');html=html.replace(before,after);}
 html=html.replace(/window.SUPABASE_URL = "[^"]+";/,'window.SUPABASE_URL = "https://invalid.example";');
 html=html.replace(/window.SUPABASE_PUBLISHABLE_KEY =\s*"[^"]+";/,'window.SUPABASE_PUBLISHABLE_KEY = "browser-only";');
 html=html.replace(/(window.HUMBEL_(?:ARTICLE_MASTER|OPERATIONS|BA_ENTRY|MACHINE_READINESS|OP_ROUTING|SETUP_TIMES|OP_QUANTITIES|BA_LIFECYCLE|LEARNING_UI|CONTEXT_HELP)_ENABLED = )false/g,'$1true');
 html=html.replace('<title>Humbel-App</title>','<title>FABOS</title>').replace(/(<h1 class="text-2xl font-bold">\s*)Humbel-App/,'$1FABOS');
 html=html.replace('<section id="loginBox"','<section style="display:none!important" id="loginBox"');
 html=hideInternalNames(html);
 html=html.replace('</head>','<link rel="stylesheet" href="./css/pages-pause.css"></head>');
 html=html.replace('</body>','<script src="./demo-pause.js"></script><script src="./demo-shift-planning.js"></script><script src="./pages-boot.js"></script></body>');
 fs.writeFileSync(path.join(DIST,'app.html'),html);
 fs.copyFileSync(path.join(ROOT,'scripts/pages/role-login.html'),path.join(DIST,'index.html'));
 fs.writeFileSync(path.join(DIST,'schichtplan_mvp.html'),'<!doctype html><html lang="de"><meta charset="utf-8"><meta http-equiv="refresh" content="0;url=./index.html"><title>FABOS</title><p>FABOS-Testanmeldung: <a href="./index.html">Weiter zur Rollenwahl</a></p></html>');
 fs.copyFileSync(path.join(ROOT,'scripts/pages/fertigung.html'),path.join(DIST,'fertigung.html'));
 fs.copyFileSync(path.join(ROOT,'scripts/pages/demo-ui-client.js'),path.join(DIST,'demo-ui-client.js'));
 fs.copyFileSync(path.join(ROOT,'scripts/pages/demo-production-counts.js'),path.join(DIST,'demo-production-counts.js'));
 fs.copyFileSync(path.join(ROOT,'scripts/pages/demo-setup.js'),path.join(DIST,'demo-setup.js'));
 fs.copyFileSync(path.join(ROOT,'scripts/pages/demo-shift-planning.js'),path.join(DIST,'demo-shift-planning.js'));
 fs.copyFileSync(path.join(ROOT,'scripts/pages/demo-pause.js'),path.join(DIST,'demo-pause.js'));
 fs.copyFileSync(path.join(ROOT,'scripts/pages/browser-workspace.js'),path.join(DIST,'browser-workspace.js'));
 fs.writeFileSync(path.join(DIST,'demo-dataset.js'),'window.__FABOS_DEMO_DATA='+JSON.stringify(data)+';');
 fs.copyFileSync(path.join(ROOT,'scripts/pages/browser-boot.js'),path.join(DIST,'pages-boot.js'));
 let plan=renderDemoPlan(data);
 plan=plan.replace(/<aside>[\s\S]*?<\/aside>/,'');
 plan=plan.replace(/Synthetische Maschinenbelegung/g,'Maschinenbelegung').replace(/\(nur Demo\)/g,'').replace(/\(Demodaten\)/g,'').replace(/fiktive Personen/g,'Mitarbeiter');
 plan=plan.replace(/href="\/"/g,'href="./index.html"').replace(/Keine Original-Firmendaten\./g,'');
 plan=plan.replace('</html>','<script src="./browser-workspace.js"></script><script src="./pages-op-plan.js"></script></html>');
 fs.writeFileSync(path.join(DIST,'maschinenbelegung.html'),plan);
 fs.writeFileSync(path.join(DIST,'pages-op-plan.js'),`(()=>{
  const snapshot=window.FABOS_BROWSER_WORKSPACE.load(),main=document.getElementById('demo-plan-content');
  if(snapshot&&main)main.innerHTML=(${renderDemoPlanBody.toString()})(snapshot.data,snapshot.approved);
  const backlink=main?.querySelector('a');
  if(!backlink)return;
  backlink.href='./index.html';
  const params=new URLSearchParams(location.search),role=params.get('role');
  if(['master','admin','lead','employee'].includes(role)){
   const next=new URLSearchParams({role});
   for(const name of ['department','employee'])if(params.has(name))next.set(name,params.get(name));
   backlink.href='./fertigung.html?'+next;
  }
 })();`);
 fs.writeFileSync(path.join(DIST,'.nojekyll'),'');
 // Public Pages must not ship real Supabase configuration, user passwords or live personal names.
 for(const name of ['index.html','schichtplan_mvp.html','app.html','fertigung.html','demo-dataset.js','demo-ui-client.js','demo-production-counts.js','demo-setup.js','demo-shift-planning.js','demo-pause.js','browser-workspace.js','schichtplan_mvp.js','pages-bootstrap.js','pages-boot.js','pages-op-plan.js','maschinenbelegung.html']){
  const data=fs.readFileSync(path.join(DIST,name),'utf8');
  if(/supabase\\.co|sb_publishable_|HUMBEL_PREVIEW_PASSWORDS|Lavdrim|Dashmir|Ardian/.test(data))throw Error('Forbidden production reference in published '+name);
 }
 console.log('PAGES_READY',JSON.stringify({departments:rows.departments.length,employees:rows.employees.length,machines:rows.production_machines.length,orders:rows.production_orders.length,tools:rows.tools.length,operations:data.operations.length,files:['index.html','app.html','fertigung.html','maschinenbelegung.html','pages-bootstrap.js']}));
 return{DIST,data,rows};
}
if(require.main===module)build();
module.exports={build};
