'use strict';
// Public synthetic production cockpit. Role choice is presentation-only, NOT authentication.
(()=>{
 const workspace=window.FABOS_BROWSER_WORKSPACE;
 if(!workspace)throw Error('Browser-Testdatenspeicher nicht geladen');
 let data=window.__FABOS_DEMO_DATA;
 const restored=workspace.load();
 if(restored)data=restored.data;

 if(!data||!Array.isArray(data.operations))throw Error('Demo-Datensatz fehlt');
 const params=new URLSearchParams(location.search);
 const role=['master','admin','lead','employee'].includes(params.get('role'))?params.get('role'):'employee';
 const master=role==='master'||role==='admin';
 const canManageOp=op=>role==='master'||(role==='lead'&&op.department_id===actor.department_id);
 const canBookOp=op=>canManageOp(op)||(role==='employee'&&op.department_id===actor.department_id&&op.assigned_employee_id===actor.employee_id);
 const fr=data.departments.find(d=>d.code==='FR');
 const requestedDept=data.departments.find(d=>d.code===params.get('department'))||fr;
  const lead=data.employees.find(e=>e.id===requestedDept.leader_employee_id);
 const worker=data.employees.find(e=>e.id===params.get('employee')&&e.role==='employee')||data.employees.find(e=>e.department_id===fr.id&&e.role==='employee');
 const actor=master?{name:role==='master'?'FABOS Master':'FABOS Administration',role:'Master-Zugang',department_id:null,employee_id:null}:role==='lead'?{name:lead.display_name,role:'Abteilungsleitung '+requestedDept.name,department_id:requestedDept.id,employee_id:lead.id}:{name:worker.display_name,role:'Mitarbeiter '+worker.department,department_id:worker.department_id,employee_id:worker.id};
 const esc=v=>String(v??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;','\'':'&#39;'}[c]));
 const byOrder=new Map(data.orders.map(o=>[o.id,o]));
 const byEmp=new Map(data.employees.map(e=>[e.id,e]));
 const byDept=new Map(data.departments.map(d=>[d.id,d]));
 const fmt=s=>new Date(s).toLocaleString('de-DE',{timeZone:'Europe/Berlin',day:'2-digit',month:'2-digit',hour:'2-digit',minute:'2-digit'});
 const status={running:'Läuft',queued:'Geplant',completed:'Fertig',idle:'Frei'};
 const state={dept:master?'all':actor.department_id,search:'',machine:null,tab:'machines',approved:new Set(restored?.approved||[])};
 function persistDemo(){
  try{
   const permanent=workspace.save({data,approved:[...state.approved]});
   document.getElementById('storageStatus').textContent=permanent?'Im Browser dauerhaft gespeichert':'Nur diese Sitzung · bitte Testdaten sichern';
  }catch(err){
   document.getElementById('storageStatus').textContent='Speicherfehler · Testdaten sichern';
   console.error('Fiktiver Teststand konnte nicht gespeichert werden',err);
  }
 }
  function redraw(){render();switchTab(state.tab);}
 const $=id=>document.getElementById(id);
 const setupActor={uid:actor.employee_id||'00000000-0000-4000-8000-000000000001',name:actor.name};
 const personalPause=window.FabosDemoPause.mount(document.querySelector('.fab-topbar'),actor.employee_id||'admin',async paused=>{
  if(paused){
   const rpc=window.FabosDemoSetup.demoSetup(workspace,data,setupActor,role,()=>paused);
   const result=await rpc('setup_time_command',{p_action:'pause',p_request_id:crypto.randomUUID()});
   if(result.error){alert('Rüstzeit konnte nicht pausiert werden. Bitte im Modul prüfen.');return;}
   if(result.data.closed_intervals){location.reload();return;}
  }
  renderMachineDetail();
 });
 const counts=window.FabosDemoCountFactory(workspace,data,setupActor,role,()=>personalPause.isPaused());
 $('roleLabel').textContent=actor.name+' · '+actor.role;
 const moduleParams=new URLSearchParams({role});
 if(role==='lead')moduleParams.set('department',requestedDept.code);
 if(role==='employee')moduleParams.set('employee',worker.id);
 $('appLink').href='./app.html?'+moduleParams;
 $('fullPlanLink').href='./maschinenbelegung.html?'+moduleParams;
 $('asof').textContent='Planungsstand: '+fmt(data.as_of);
 if(role==='employee'||role==='admin')$('approvalNav').hidden=true;
  if(!master)$('peopleNav').hidden=true;
  $('resetDemo').hidden=!master;
 $('exportDemo').hidden=!master;
 $('importDemoLabel').hidden=!master;
 $('storageStatus').textContent=restored?'Fiktiver Browserstand wiederhergestellt':'Nur lokal · keine Cloud';
 const departmentFilter=$('departmentFilter');
 departmentFilter.innerHTML=(master?'<option value="all">Alle Abteilungen</option>':'')+data.departments.filter(d=>master||d.id===actor.department_id).map(d=>'<option value="'+esc(d.id)+'">'+esc(d.name)+'</option>').join('');
 departmentFilter.value=state.dept;
 const readable=op=>op?status[op.state]||op.state:'Frei';
 const openSetup=op=>data.setup_booking?.runs.some(r=>r.operation_id===op.id&&!r.ended_at);
 const machineInternallyBusy=m=>data.setup_booking?.runs.some(r=>r.machine_id===m.id&&r.segments.some(s=>s.activity==='setup_internal'&&!s.ended_at));
 const current=m=>data.operations.find(o=>o.machine_id===m.id&&o.state==='running');
 const queued=m=>data.operations.filter(o=>o.machine_id===m.id&&o.state==='queued').sort((a,b)=>a.planned_start.localeCompare(b.planned_start));
 const lastCompleted=m=>data.operations.filter(o=>o.machine_id===m.id&&o.state==='completed').sort((a,b)=>b.planned_end.localeCompare(a.planned_end))[0];
 const primary=m=>current(m)||queued(m)[0]||null;
 const visibleMachines=()=>data.machines.filter(m=>(state.dept==='all'||m.department_id===state.dept)&&(!state.search||[m.name,m.machine_code,byDept.get(m.department_id)?.name].join(' ').toLocaleLowerCase('de-DE').includes(state.search)));
 const visibleOps=()=>data.operations.filter(op=>state.dept==='all'||op.department_id===state.dept);
 function renderMetrics(){
  const machines=data.machines.filter(m=>state.dept==='all'||m.department_id===state.dept);
  const ops=visibleOps(),orders=new Set(ops.map(op=>op.order_id));
  const nums=[[machines.length,'Maschinen'],[machines.filter(m=>!!current(m)).length,'Aktuell belegt'],[orders.size,'Betriebsaufträge'],[ops.filter(o=>o.state==='queued').length,'Geplante Arbeitsgänge']];
  $('metrics').innerHTML=nums.map(([n,label])=>'<div class="fab-metric"><strong>'+n+'</strong><span>'+label+'</span></div>').join('');
  const approvals=approvalOps();
  $('approvalCount').textContent=approvals.filter(op=>!state.approved.has(op.id)).length;
 }
 function renderMachines(){
  const machines=visibleMachines();
  if(!machines.some(m=>m.id===state.machine))state.machine=(machines.find(m=>primary(m)&&primary(m).assigned_employee_id===actor.employee_id)||machines.find(m=>current(m))||machines[0])?.id||null;
  $('machineCount').textContent='('+machines.length+')';
  $('machineCards').innerHTML=machines.map(m=>{
   const op=primary(m),order=op?byOrder.get(op.order_id):null,active=current(m),next=queued(m).find(q=>q.id!==op?.id);
   const label=op?(active?'Läuft':'Als Nächstes'):'Frei';
   return '<button type="button" class="fab-machine '+(state.machine===m.id?'selected':'')+'" data-machine="'+esc(m.id)+'" aria-pressed="'+(state.machine===m.id)+'">'+
    '<span class="fab-machine-head"><strong>'+esc(m.name)+'</strong><span class="fab-status '+(op?.state||'idle')+'">'+label+'</span></span>'+
    '<span class="fab-machine-meta">'+esc(byDept.get(m.department_id)?.name||'')+' · '+esc(m.machine_code)+'</span>'+
    '<span class="fab-article">'+esc(order?.article_name||'Keine offene Belegung')+'</span>'+
    '<span class="fab-bano">'+esc(order?.ba_number||'–')+(op?' · OP '+esc(op.op_number):'')+'</span>'+
    '<span class="fab-subline">'+(op?'Soll: '+esc(byOrder.get(op.order_id)?.ba_quantity)+' Stk. · '+esc(byEmp.get(op.assigned_employee_id)?.display_name||'–'):'Aktuell kein laufender oder geplanter Auftrag')+'</span>'+
    (next?'<span class="fab-subline">Danach: '+esc(byOrder.get(next.order_id)?.ba_number)+' · OP '+esc(next.op_number)+'</span>':'')+'</button>';
  }).join('')||'<div class="fab-empty">Keine Maschine zu diesem Filter gefunden.</div>';
  renderMachineDetail();
 }
 function opDetails(op,heading){
  if(!op)return '<div class="fab-empty">Kein '+esc(heading.toLocaleLowerCase('de-DE'))+' vorhanden.</div>';
  const order=byOrder.get(op.order_id),person=byEmp.get(op.assigned_employee_id),ratio=Math.max(0,Math.min(100,Math.round(100*op.good_qty/Math.max(1,order.ba_quantity))));
  const setupRuns=data.setup_booking?.runs.filter(r=>r.operation_id===op.id)||[];
  const actualSetup=setupRuns.some(r=>!r.ended_at)?' · Rüstung offen':setupRuns.length?' · Rüstung beendet':'';
  return '<h3>'+esc(heading)+' <span class="fab-status '+esc(op.state)+'">'+readable(op)+'</span></h3>'+
   '<div class="fab-field-grid"><div class="fab-field"><small>Auftrag / Arbeitsgang</small><strong>'+esc(order.ba_number)+' / OP '+esc(op.op_number)+'</strong></div>'+
   '<div class="fab-field"><small>Artikel / Material</small><strong>'+esc(order.article_name)+' · '+esc(order.material)+'</strong></div>'+
   '<div class="fab-field"><small>Auftragsmenge</small><strong>'+order.ba_quantity+' Stück</strong></div>'+
   '<div class="fab-field"><small>Zugeordneter Mitarbeiter</small><strong>'+esc(person?.display_name||'Nicht zugeteilt')+'</strong></div>'+
   '<div class="fab-field"><small>Geplanter Start</small><strong>'+esc(fmt(op.planned_start))+'</strong></div>'+
   '<div class="fab-field"><small>Geplantes Ende</small><strong>'+esc(fmt(op.planned_end))+'</strong></div>'+
   '<div class="fab-field"><small>Rüstzeit</small><strong>'+(op.setup_minutes===null?'Keine Sollzeit':op.setup_minutes+' Minuten Soll')+actualSetup+'</strong></div>'+
   '<div class="fab-field"><small>Zykluszeit / Teil</small><strong>'+(op.cycle_seconds===null?'Nicht angegeben':op.cycle_seconds+' Sekunden')+'</strong></div></div>'+
   '<h3>Arbeitsanweisung</h3><p class="fab-instruction">'+esc(op.description)+'</p>'+
   '<div class="fab-field"><small>Simulierter Fertigungsfortschritt</small><strong>'+op.good_qty+' / '+order.ba_quantity+' Gutteile ('+ratio+' %)</strong><span>Ausschuss: '+op.scrap_qty+' · In Abklärung: '+(op.clarify_qty||0)+'</span></div><div class="fab-progress" role="progressbar" aria-valuenow="'+ratio+'" aria-valuemin="0" aria-valuemax="100"><span style="width:'+ratio+'%"></span></div>';
 }
 function renderMachineDetail(){
  const m=data.machines.find(x=>x.id===state.machine);
  if(!m){$('machineDetail').innerHTML='<div class="fab-empty">Maschine auswählen, um Arbeitsgänge zu sehen.</div>';return;}
  const running=current(m),q=queued(m),main=running||q[0],next=running?q[0]:q[1],past=lastCompleted(m);
  $('machineDetail').innerHTML='<div class="fab-eyebrow">MASCHINENDETAIL</div><h2>'+esc(m.name)+'</h2><p class="fab-muted">'+esc(byDept.get(m.department_id)?.name||'')+' · '+esc(m.machine_code)+'</p>'+
    (main?opDetails(main,running?'Aktueller Arbeitsgang':'Nächster eingeplanter Arbeitsgang'):'<div class="fab-empty">An dieser Maschine ist zur Demo-Bezugszeit kein Arbeitsgang offen.</div>')+
    '<hr class="fab-divider"><h3>Maschinenfolge</h3>'+(next?'<div class="fab-order-detail"><strong>Danach:</strong> '+esc(byOrder.get(next.order_id).ba_number)+' · OP '+esc(next.op_number)+' · '+esc(byOrder.get(next.order_id).article_name)+'<br>Start '+fmt(next.planned_start)+'</div>':'<p class="fab-muted">Kein weiterer Auftrag eingeplant.</p>')+
    (past?'<div class="fab-order-detail fab-muted">Zuletzt abgeschlossen: '+esc(byOrder.get(past.order_id).ba_number)+' · OP '+esc(past.op_number)+'</div>':'')+operationActions(main,m);
 }
 function visibleOrders(){
  const allowed=new Set(visibleOps().map(o=>o.order_id));
  return data.orders.filter(o=>allowed.has(o.id));
 }
 function renderOrders(){
  $('orderCards').innerHTML=visibleOrders().map(o=>{
   const ops=data.operations.filter(op=>op.order_id===o.id&&(state.dept==='all'||op.department_id===state.dept));
   const rows=ops.map(op=>'<div class="fab-order-detail">OP '+esc(op.op_number)+' · <button type="button" class="fab-second" data-open-machine="'+esc(op.machine_id)+'">'+esc(op.machine)+'</button> · '+esc(op.department)+' · '+fmt(op.planned_start)+' · <span class="fab-status '+op.state+'">'+readable(op)+'</span></div>').join('');
   return '<article class="fab-order"><div class="fab-order-head"><div><h3>'+esc(o.ba_number)+' · '+esc(o.article_name)+'</h3><p>'+esc(o.article_number)+' · '+esc(o.material)+' · '+o.ba_quantity+' Stk.</p></div><span class="fab-status '+o.status+'">'+readable(o)+'</span></div>'+rows+'</article>';
  }).join('')||'<p class="fab-empty">Keine Betriebsaufträge zugeordnet.</p>';
 }
 function approvalOps(){
  if(role==='employee'||role==='admin')return [];
  const dept=state.dept;
  return data.operations.filter(op=>(dept==='all'||op.department_id===dept)&&(op.state==='running'||op.state==='queued')).sort((a,b)=>a.planned_start.localeCompare(b.planned_start));
 }
 function renderApprovals(){
  const ops=approvalOps();
  $('approvalCards').innerHTML=ops.map(op=>{
   const o=byOrder.get(op.order_id),done=state.approved.has(op.id);
   return '<article class="fab-order"><div class="fab-order-head"><div><h3>'+esc(o.ba_number)+' · OP '+esc(op.op_number)+'</h3><p>'+esc(op.machine)+' · '+esc(o.article_name)+' · '+esc(op.department)+'</p></div><span class="fab-status '+(done?'completed':'queued')+'">'+(done?'In dieser Ansicht freigegeben':'Freigabe offen')+'</span></div><p class="fab-order-detail">Prüfschritt: '+(op.state==='running'?'Erststückfreigabe':'Rüst- und Anlauffreigabe')+' · Geplanter Beginn '+fmt(op.planned_start)+'</p><button type="button" class="fab-approve" data-approve="'+esc(op.id)+'" '+(done?'disabled':'')+'>'+(done?'Freigegeben':'Freigeben (Simulation)')+'</button></article>';
  }).join('')||'<div class="fab-empty">In dieser Abteilung sind keine offenen Freigaben simuliert.</div>';
 }
 function switchTab(tab){
  if((tab==='approvals'&&(role==='employee'||role==='admin'))||(tab==='people'&&!master))return;
  state.tab=tab;
  document.querySelectorAll('.fab-nav[data-tab]').forEach(el=>el.classList.toggle('active',el.dataset.tab===tab));
  $('machineView').hidden=tab!=='machines';$('ordersView').hidden=tab!=='orders';$('approvalView').hidden=tab!=='approvals';$('peopleView').hidden=tab!=='people';
  $('pageTitle').textContent={machines:'Maschinenübersicht',orders:'Betriebsaufträge',people:'Personalübersicht',approvals:'Freigabebereich'}[tab];
  $('pageIntro').textContent={machines:'Was läuft an meiner Maschine – und was kommt als Nächstes?',orders:'Alle '+data.orders.length+' Testaufträge und ihre geplanten Maschinen-Arbeitsgänge.',people:'Mitarbeiter und Abteilungszuordnung verwalten.',approvals:'Anstehende Freigaben der gewählten Abteilung.'}[tab];
 }

 function options(items,sel){return items.map(x=>'<option value="'+esc(x.id)+'" '+(x.id===sel?'selected':'')+'>'+esc(x.name||x.display_name)+'</option>').join('');}
 function renderPeople(){
  if(!master)return;
  $('peopleCards').innerHTML=data.departments.map(d=>'<article class="fab-order"><h3>'+esc(d.name)+' · '+data.employees.filter(e=>e.department_id===d.id).length+' Mitarbeiter</h3>'+
   data.employees.filter(e=>e.department_id===d.id).map(e=>'<div class="fab-staff-row"><div><div class="fab-staff-name">'+esc(e.display_name)+'</div><div class="fab-staff-meta">'+esc(e.personnel_no)+'</div></div>'+
   '<label>Abteilung <select data-person-dept="'+esc(e.id)+'" aria-label="Abteilung für '+esc(e.display_name)+'">'+options(data.departments,e.department_id)+'</select></label>'+
   '<span class="fab-staff-meta">'+(e.role==='department_admin'?'Abteilungsleitung':'Mitarbeiter')+'</span></div>').join('')+'</article>').join('');
 }
 function operationActions(op,m){
  if(!op||!canBookOp(op))return '';
  if(personalPause.isPaused())return '<p role="status">In Pause (Simulation). Für Testbuchungen zuerst zurückmelden.</p>';
  const order=byOrder.get(op.order_id),pred=op.predecessor_op_id&&data.operations.find(x=>x.id===op.predecessor_op_id);
  const canStart=op.state==='queued'&&(!pred||pred.state==='completed')&&!current(m)&&!machineInternallyBusy(m)&&!openSetup(op);
  return '<div class="fab-action-row">'+
   (op.state==='queued'?'<button type="button" class="fab-approve" data-start="'+esc(op.id)+'" '+(canStart?'':'disabled title="Vorgänger-OP offen oder Maschine belegt"')+'>Arbeitsgang starten</button>':'')+
   (op.state==='running'?'<label>Gutteile <input id="bookQty" class="fab-count-input" type="number" min="1" max="'+Math.max(1,order.ba_quantity-op.good_qty-op.scrap_qty-(op.clarify_qty||0))+'" value="1"></label><button type="button" class="fab-approve" data-book="'+esc(op.id)+'">Menge buchen</button><button type="button" class="fab-second" data-finish="'+esc(op.id)+'" '+(op.good_qty<order.ba_quantity||openSetup(op)?'disabled':'')+'>Arbeitsgang abschließen</button>':'')+'</div>'+
   (canManageOp(op)&&op.state!=='completed'?'<label>Mitarbeiter umteilen <select data-assign-op="'+esc(op.id)+'">'+options(data.employees.filter(e=>e.department_id===op.department_id&&e.is_active),op.assigned_employee_id)+'</select></label>':'');
 }
 function changed(){persistDemo();render();switchTab(state.tab);}
 function fillOrderOptions(){
  const ds=$('newOrderDepartment'),ms=$('newOrderMachine'),es=$('newOrderEmployee'),previous=ds.value;
  const allowed=data.departments.filter(d=>master||d.id===actor.department_id);
  ds.innerHTML=options(allowed,previous);const dept=allowed.find(d=>d.id===previous)||allowed[0];ds.value=dept.id;
  ms.innerHTML=options(data.machines.filter(m=>m.department_id===dept.id),ms.value);
  es.innerHTML=options(data.employees.filter(e=>e.department_id===dept.id&&e.is_active),es.value);
  $('newEmployeeDepartment').innerHTML=options(data.departments,$('newEmployeeDepartment').value);
 }
 $('newOrderDepartment').addEventListener('change',fillOrderOptions);
 $('newOrderForm').addEventListener('submit',event=>{
  event.preventDefault();if(role!=='lead'&&role!=='master')return;
  const v=new FormData(event.currentTarget),qty=Number(v.get('qty'));
  const dept=byDept.get(v.get('department')),machine=data.machines.find(m=>m.id===v.get('machine')),person=byEmp.get(v.get('employee'));
  if(!dept||!canManageOp({department_id:dept.id})||!machine||!person||!person.is_active||dept.id!==machine.department_id||dept.id!==person.department_id||!Number.isSafeInteger(qty)||qty<1||qty>100000)return;
  let n=900001;
  while(data.orders.some(o=>o.ba_number==='BA-'+n))n++;
  const number='BA-'+n,id='test-order-'+n,opid='test-op-'+n;
  const start=new Date(Math.max(Date.now(),Date.parse(data.as_of))).toISOString(),duration=45+qty*3;
  const order={id,ba_number:number,article_number:String(v.get('article_no')).trim(),article_name:String(v.get('article')).trim(),material:String(v.get('material')).trim(),ba_quantity:qty,release_at:start,operations:[opid],status:'queued',next_operation:opid,promised_date:new Date(Date.parse(start)+86400000).toISOString()};
  const op={id:opid,order_id:id,op_number:'010',sequence:1,department_id:dept.id,department:dept.name,machine_id:machine.id,machine:machine.name,machine_code:machine.machine_code,description:String(v.get('instruction')).trim(),setup_minutes:45,cycle_seconds:180,planned_minutes:duration,planned_start:start,planned_end:new Date(Date.parse(start)+duration*60000).toISOString(),state:'queued',good_qty:0,scrap_qty:0,assigned_employee_id:person.id,predecessor_op_id:null};
  data.orders.push(order);data.operations.push(op);byOrder.set(id,order);$('newOrderStatus').textContent=number+' an '+machine.name+' zugeteilt.';changed();
 });
 $('newEmployeeForm').addEventListener('submit',event=>{
  event.preventDefault();if(!master)return;
  const v=new FormData(event.currentTarget),dept=byDept.get(v.get('department')),first=String(v.get('first')||'').trim(),last=String(v.get('last')||'').trim();
  if(!dept||!first||!last)return;const n=data.employees.length+1;
  const e={id:'test-worker-'+n,first_name:first,last_name:last,display_name:first+' '+last,personnel_no:'TEST-'+n,department_id:dept.id,department:dept.name,employee_type:'core',role:'employee',is_active:true,auth_user_id:null};
  data.employees.push(e);byEmp.set(e.id,e);event.currentTarget.reset();changed();
 });
 $('peopleCards').addEventListener('change',event=>{
  const el=event.target.closest('[data-person-dept]');if(!el||!master)return;
  const emp=byEmp.get(el.dataset.personDept),d=byDept.get(el.value);if(!emp||!d)return;
  if(emp.role==='department_admin'){alert('Abteilungsleitung kann hier nicht umgeteilt werden.');renderPeople();return;}
  if(data.operations.some(op=>op.assigned_employee_id===emp.id&&op.state!=='completed'&&op.department_id!==d.id)){
   alert('Diesem Mitarbeiter sind noch offene Arbeitsgänge in seiner bisherigen Abteilung zugeteilt. Bitte diese zuerst umteilen.');
   renderPeople();return;
  }
  if(data.shift_assignments?.some(s=>s.employee_id===emp.id&&s.department_id!==d.id)){
   alert('Für diesen Mitarbeiter sind noch Schichten geplant. Bitte zuerst aus der Schichtplanung entfernen.');
   renderPeople();return;
  }
  emp.department_id=d.id;emp.department=d.name;changed();
 });
 $('machineDetail').addEventListener('click',event=>{
  if(personalPause.isPaused())return;
  const b=event.target.closest('button');if(!b)return;const id=b.dataset.start||b.dataset.book||b.dataset.finish,op=data.operations.find(x=>x.id===id);
  if(!op)return;const o=byOrder.get(op.order_id),m=data.machines.find(x=>x.id===op.machine_id);
  if(!canBookOp(op))return;
  if(b.dataset.start&&op.state==='queued'&&!current(m)&&!machineInternallyBusy(m)&&!openSetup(op)&&(!op.predecessor_op_id||data.operations.find(x=>x.id===op.predecessor_op_id)?.state==='completed')){
   op.state='running';o.status='running';changed();
  }else if(b.dataset.book&&op.state==='running'){
   const qty=Number($('bookQty')?.value);if(!Number.isSafeInteger(qty)||qty<1){alert('Ungültige Menge.');return;}
   const result=counts.book({operation:op.id,kind:'good',delta:qty,expected:op.good_qty});
   if(result.error){alert(result.error.message);return;}
   Object.assign(op,result.data.op);data.quantity_events=result.data.events;
   render();switchTab(state.tab);
  }else if(b.dataset.finish&&op.state==='running'&&op.good_qty===o.ba_quantity&&!openSetup(op)){
   op.state='completed';o.status=data.operations.filter(x=>x.order_id===o.id).every(x=>x.state==='completed')?'completed':'queued';
   o.next_operation=data.operations.find(x=>x.order_id===o.id&&x.state!=='completed')?.id||null;changed();
  }
 });
 $('machineDetail').addEventListener('change',event=>{
  const el=event.target.closest('[data-assign-op]');if(!el||role==='employee')return;
  const op=data.operations.find(x=>x.id===el.dataset.assignOp),emp=byEmp.get(el.value);
  if(!op||!emp||!emp.is_active||!canManageOp(op)||op.state==='completed'||op.department_id!==emp.department_id)return;
  op.assigned_employee_id=emp.id;changed();
 });
 $('orderCards').addEventListener('click',event=>{
  const btn=event.target.closest('[data-open-machine]');if(!btn)return;
  state.search='';$('machineSearch').value='';state.machine=btn.dataset.openMachine;switchTab('machines');renderMachines();
 });
 $('resetDemo').addEventListener('click',()=>{
  if(master&&confirm('Alle fiktiven Änderungen aus diesem Browser entfernen und 50 Testaufträge wiederherstellen?')){
   workspace.reset();location.reload();
  }
 });
 $('exportDemo').addEventListener('click',()=>{
  if(!master)return;
  try{workspace.download({data,approved:[...state.approved]});}
  catch(err){alert('Sicherung nicht möglich: '+err.message);}
 });
 $('importDemo').addEventListener('change',async event=>{
  if(!master)return;
  const input=event.currentTarget,file=input.files?.[0];
  if(!file)return;
  if(file.size>3*1024*1024){alert('Sicherung darf höchstens 3 MB groß sein.');input.value='';return;}
  try{
   const contents=await file.text();
   const snapshot=workspace.decode(contents);
   if(!confirm('Fiktiven Teststand dieses Browsers durch die gewählte Sicherung ersetzen?'))return;
   const permanent=workspace.save(snapshot);
   if(!permanent)alert('Browser-Dauerspeicher nicht verfügbar. Import gilt nur für diese Sitzung.');
   location.reload();
  }catch(err){alert('Testdatei wurde nicht geladen: '+err.message);}
  finally{input.value='';}
 });
 if(role==='employee'||role==='admin')$('newOrderPanel').hidden=true;
 fillOrderOptions();

 document.querySelectorAll('.fab-nav[data-tab]').forEach(el=>el.addEventListener('click',()=>switchTab(el.dataset.tab)));
 departmentFilter.addEventListener('change',e=>{state.dept=e.target.value;state.machine=null;render();});
 $('machineSearch').addEventListener('input',e=>{state.search=e.target.value.trim().toLocaleLowerCase('de-DE');renderMachines();});
 $('machineCards').addEventListener('click',e=>{const btn=e.target.closest('[data-machine]');if(!btn)return;state.machine=btn.dataset.machine;renderMachines();});
 $('approvalCards').addEventListener('click',e=>{const btn=e.target.closest('[data-approve]');if(!btn||!approvalOps().some(op=>op.id===btn.dataset.approve&&canManageOp(op)))return;state.approved.add(btn.dataset.approve);persistDemo();renderMetrics();renderApprovals();});
 function render(){renderMetrics();renderMachines();renderOrders();renderApprovals();renderPeople();}
 render();switchTab(role==='lead'?'approvals':'machines');
 window.__FABOS_COCKPIT_READY=true;
})();