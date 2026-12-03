'use strict';
// The same fictional plan is editable by its department lead and readable by its employees.
(()=>{
 const workspace=window.FABOS_BROWSER_WORKSPACE;
 const {seed,role,actor,definitions}=window.__FABOS_SHIFT_CONTEXT;
 const esc=value=>String(value??'').replace(/[&<>"']/g,ch=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[ch]));
 const dateFormat=new Intl.DateTimeFormat('sv-SE',{timeZone:'Europe/Berlin'});
 const dateLabel=new Intl.DateTimeFormat('de-DE',{dateStyle:'full',timeZone:'UTC'});
 const snapshot=()=>workspace.load()||{data:structuredClone(seed),approved:[]};
 const person=(data,id)=>data.employees.find(e=>e.id===id&&e.is_active!==false);
 const department=data=>role==='lead'&&data.departments.find(d=>d.leader_employee_id===actor.uid&&person(data,actor.uid)?.department_id===d.id);
 const types=definitions.filter(d=>d.active!==false&&(d.requires_time===false||d.start_time&&d.end_time));
 const label=key=>{
  const d=types.find(x=>x.shift_key===key);
  return d?d.name+(d.start_time&&d.end_time?' · '+d.start_time.slice(0,5)+'–'+d.end_time.slice(0,5):''):key;
 };
 let day=dateFormat.format(new Date()),notice='';
 function shiftRows(shifts,data,byEmployee){
  return shifts.map(s=>'<tr class="border-b"><td class="p-2">'+
   esc(byEmployee?person(data,s.employee_id)?.display_name:dateLabel.format(new Date(s.date+'T12:00:00Z')))+
   '</td><td class="p-2">'+esc(label(s.shift_key))+'</td>'+
   (byEmployee?'<td class="p-2"><button type="button" class="rounded border px-2 py-1" data-remove-shift="'+esc(s.employee_id)+'" aria-label="Schicht von '+esc(person(data,s.employee_id)?.display_name)+' entfernen">Entfernen</button></td>':'')+'</tr>').join('');
 }
 function table(rows,editing){
  return '<div class="overflow-auto border rounded-lg"><table class="w-full text-sm"><thead class="bg-slate-100"><tr><th class="p-2 text-left">'+
   (editing?'Mitarbeiter':'Datum')+'</th><th class="p-2 text-left">Schicht</th>'+
   (editing?'<th class="p-2 text-left">Aktionen</th>':'')+'</tr></thead><tbody>'+rows+'</tbody></table></div>';
 }
 function renderLead(){
  const {data}=snapshot(),dept=department(data);
  if(!dept)return '<p>Für diese Rolle ist keine Abteilung zur Planung zugeteilt.</p>';
  const people=data.employees.filter(e=>e.department_id===dept.id&&e.is_active!==false&&e.role==='employee');
  const shifts=(data.shift_assignments||[]).filter(s=>s.department_id===dept.id&&s.date===day);
  const options=(items,key,display)=>items.map(o=>'<option value="'+esc(o[key])+'">'+esc(display(o))+'</option>').join('');
  return '<section class="space-y-3" data-demo-shift-planning><h3 class="font-semibold">Schichtplanung · '+esc(dept.name)+'</h3>'+
   '<p class="text-sm text-slate-600">Fiktive Planung. Zuteilungen gelten in diesem Browser, auch unter „Meine Schichten“.</p>'+
   '<label class="block">Planungstag <input name="shift-date" class="border rounded p-2" type="date" min="2000-01-01" max="2099-12-31" value="'+esc(day)+'"></label>'+
   (people.length&&types.length?'<form class="flex flex-wrap gap-2 items-end" data-shift-form>'+
   '<label>Mitarbeiter <select name="employee" class="border rounded p-2" required><option value="">Auswählen</option>'+options(people,'id',p=>p.display_name)+'</select></label>'+
   '<label>Schicht <select name="type" class="border rounded p-2" required><option value="">Auswählen</option>'+options(types,'shift_key',d=>label(d.shift_key))+'</select></label>'+
   '<button class="rounded bg-slate-900 px-3 py-2 text-white">Schicht speichern</button></form>':'<p>Keine aktiven Mitarbeiter oder Schichtarten vorhanden.</p>')+
   '<p role="status">'+esc(notice)+'</p>'+
   (shifts.length?table(shiftRows(shifts,data,true),true):'<p>Für diesen Tag ist noch keine Schicht eingetragen.</p>')+'</section>';
 }
 function renderEmployee(){
  const {data}=snapshot(),employee=person(data,actor.uid);
  const mine=(data.shift_assignments||[]).filter(s=>s.employee_id===employee?.id&&s.department_id===employee?.department_id).sort((a,b)=>a.date.localeCompare(b.date));
  return '<section class="h-page h-card space-y-3"><h2 class="h-page-title">Meine Schichten</h2>'+
   '<p class="text-sm text-slate-600">Zuteilungen deiner Abteilungsleitung in diesem Browser.</p>'+
   (mine.length?table(shiftRows(mine,data,false),false):'<p>Dir wurde noch keine Schicht zugeteilt.</p>')+'</section>';
 }
 function write(employeeId,key){
  const next=snapshot(),dept=department(next.data),employee=person(next.data,employeeId);
  if(!dept||employee?.department_id!==dept.id||employee.role!=='employee'||(key&&!types.some(d=>d.shift_key===key)))return;
  const list=next.data.shift_assignments||[];
  const previous=list.find(s=>s.department_id===dept.id&&s.employee_id===employeeId&&s.date===day);
  if(!previous&&!key)return;
  next.data.shift_assignments=list.filter(s=>s!==previous);
  if(key)next.data.shift_assignments.push({department_id:dept.id,employee_id:employeeId,shift_key:key,date:day});
  try {
   const permanent=workspace.save(next);
   notice=(key?'Schicht gespeichert.':'Schicht entfernt.')+(permanent?'':' Nur in diesem Tab.');
  } catch {
   notice='Schicht nicht geändert. Der Plan konnte nicht gespeichert werden.';
  }
  render();
 }
 document.addEventListener('change',event=>{
  if(!event.target.matches('[data-demo-shift-planning] [name="shift-date"]'))return;
  if(event.target.value&&event.target.validity.valid)day=event.target.value;
  notice='';render();
 });
 document.addEventListener('submit',event=>{
  if(!event.target.matches('[data-demo-shift-planning] [data-shift-form]'))return;
  event.preventDefault();
  const values=new FormData(event.target);
  if(values.get('type'))write(values.get('employee'),values.get('type'));
 });
 document.addEventListener('click',event=>{
  const button=event.target.closest('[data-demo-shift-planning] [data-remove-shift]');
  if(button)write(button.dataset.removeShift,null);
 });
 window.FabosDemoShiftPlanning={canPlan:()=>Boolean(department(snapshot().data)),renderLead,renderEmployee};
})();
