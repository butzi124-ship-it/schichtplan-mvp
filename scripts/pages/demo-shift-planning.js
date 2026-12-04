'use strict';
// The same fictional plan is editable by its department lead and readable by its employees.
const FABOS_ROSTER=(()=>{
 const start='2026-12-06';
 const dayMs=86400000;
 const keys=['early','late','night'];
 const hours={
  early:['Frühschicht','05:00','13:30'],late:['Spätschicht','13:30','22:00'],
  night:['Nachtschicht','21:30','05:00'],day:['Normalschicht',null,null],
  m50_early:['Maschine 50 · Frühschicht','05:00','13:30'],
  m50_late:['Maschine 50 · Spät/Nacht','17:00','01:30']
 };
 const stamp=date=>Date.parse(date+'T00:00:00Z');
 const iso=t=>new Date(t).toISOString().slice(0,10);
 const dow=date=>new Date(stamp(date)).getUTCDay();
 const sunday=date=>iso(stamp(date)-dow(date)*dayMs);
 const label=(key,date)=>{
  const h=hours[key]; if(!h)return key;
  return h[0]+(h[1]?' · '+(key==='night'&&dow(date)===0?'22:00':h[1])+'–'+h[2]:'');
 };
 function valid(key,date){
  if(date<start)return ['early','late','night','day'].includes(key);
  const d=dow(date);
  if(key==='night')return d<=4; // Friday night is manual only.
  return ['early','late','day'].includes(key)&&d>=1&&d<=5;
 }
 const optional=(key,date)=>date>=start&&(key==='night'&&dow(date)===5||key==='early'&&dow(date)===6||key==='m50_early'||key==='m50_late');
 function manual(key,date,department){
  if(date<start)return valid(key,date);
  const d=dow(date);
  if(key==='day')return false;
  if(key==='m50_early')return department==='FR'&&d>=1;
  if(key==='m50_late')return department==='FR'&&d>=1&&d<=5;
  return valid(key,date)||optional(key,date);
 }
 function propose(data,departmentId,date){
  const first=sunday(date);
  if(first<start)return [];
  const department=data.departments.find(d=>d.id===departmentId);
  if(!department)return [];
  const active=data.employees.filter(e=>e.department_id===departmentId&&e.is_active!==false);
  const members=active.filter(e=>e.role==='employee').sort((a,b)=>a.id.localeCompare(b.id));
  const lead=active.find(e=>e.id===department.leader_employee_id&&e.role==='department_admin');
  const weeks=Math.floor((stamp(first)-stamp(start))/(7*dayMs));
  const offset=data.departments.indexOf(department);
  const roster=[];
  for(let i=0;i<7;i++){
   const date=iso(stamp(first)+i*dayMs);
   const add=(e,shift_key)=>roster.push({department_id:departmentId,employee_id:e.id,shift_key,date});
   if(lead&&valid('day',date))add(lead,'day');
   members.forEach((e,n)=>{
    const key=keys[(n+weeks+offset)%3];
    if(valid(key,date))add(e,key);
   });
  }
  return roster;
 }
 return {start,hours,dow,label,valid,manual,optional,propose};
})();
if(typeof module!=='undefined')module.exports=FABOS_ROSTER;
if(typeof window!=='undefined')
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
 const label=(key,date=day)=>{
  if(date>=FABOS_ROSTER.start)return FABOS_ROSTER.label(key,date)+(FABOS_ROSTER.optional(key,date)?' · freiwillig/manuell':'');
  const d=types.find(x=>x.shift_key===key);
  return d?d.name+(d.start_time&&d.end_time?' · '+d.start_time.slice(0,5)+'–'+d.end_time.slice(0,5):''):key;
 };
 let day=dateFormat.format(new Date()),notice='';
 function shiftRows(shifts,data,byEmployee){
  return shifts.map(s=>'<tr class="border-b"><td class="p-2">'+
   esc(byEmployee?person(data,s.employee_id)?.display_name:dateLabel.format(new Date(s.date+'T12:00:00Z')))+
   '</td><td class="p-2">'+esc(label(s.shift_key,s.date))+'</td>'+
   (byEmployee&&person(data,s.employee_id)?.role==='employee'?'<td class="p-2"><button type="button" class="rounded border px-2 py-1" data-remove-shift="'+esc(s.employee_id)+'" aria-label="Schicht von '+esc(person(data,s.employee_id)?.display_name)+' entfernen">Entfernen</button></td>':byEmployee?'<td></td>':'')+'</tr>').join('');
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
  const currentTypes=day<FABOS_ROSTER.start?types:Object.keys(FABOS_ROSTER.hours)
   .filter(key=>FABOS_ROSTER.manual(key,day,dept.code)).map(shift_key=>({shift_key}));
  const shifts=(data.shift_assignments||[]).filter(s=>s.department_id===dept.id&&s.date===day);
  const lead=person(data,dept.leader_employee_id);
  if(lead&&day>=FABOS_ROSTER.start&&FABOS_ROSTER.valid('day',day)&&!shifts.some(s=>s.employee_id===lead.id))
   shifts.push({employee_id:lead.id,shift_key:'day',date:day});
  const options=(items,key,display)=>items.map(o=>'<option value="'+esc(o[key])+'">'+esc(display(o))+'</option>').join('');
  return '<section class="space-y-3" data-demo-shift-planning><h3 class="font-semibold">Schichtplanung · '+esc(dept.name)+'</h3>'+
   '<p class="text-sm text-slate-600">Fiktive Planung. Zuteilungen gelten in diesem Browser, auch unter „Meine Schichten“.</p>'+
   '<label class="block">Planungstag <input name="shift-date" class="border rounded p-2" type="date" min="2000-01-01" max="2099-12-31" value="'+esc(day)+'"></label>'+
   (day>=FABOS_ROSTER.start?'<button type="button" class="rounded border px-3 py-2" data-fill-shift-week>Woche gleichmäßig belegen</button><p class="text-sm">Vorhandene Einträge bleiben erhalten. Freitagnacht, Samstagmorgen und Maschine 50 werden nicht automatisch besetzt.</p>':'')+
   (dept.code==='FR'&&day>=FABOS_ROSTER.start?'<p class="text-sm">Maschine 50: Früh 05:00–13:30 · Spät/Nacht 17:00–01:30.</p>':'')+
   (people.length&&currentTypes.length?'<form class="flex flex-wrap gap-2 items-end" data-shift-form>'+
   '<label>Mitarbeiter <select name="employee" class="border rounded p-2" required><option value="">Auswählen</option>'+options(people,'id',p=>p.display_name)+'</select></label>'+
   '<label>Schicht <select name="type" class="border rounded p-2" required><option value="">Auswählen</option>'+options(currentTypes,'shift_key',d=>label(d.shift_key))+'</select></label>'+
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
  if(!dept||employee?.department_id!==dept.id||employee.role!=='employee'||(key&&(!FABOS_ROSTER.manual(key,day,dept.code)||day<FABOS_ROSTER.start&&!types.some(d=>d.shift_key===key))))return;
  const list=next.data.shift_assignments||[];
  const previous=list.find(s=>s.department_id===dept.id&&s.employee_id===employeeId&&s.date===day);
  if(key?.startsWith('m50_')&&list.some(s=>s!==previous&&s.department_id===dept.id&&s.date===day&&s.shift_key===key)){
   notice='Diese Schicht an Maschine 50 ist bereits besetzt.';render();return;
  }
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
 function fillWeek(){
  const next=snapshot(),dept=department(next.data);
  if(!dept)return;
  const list=next.data.shift_assignments||[];
  const existing=new Set(list.map(s=>s.date+':'+s.employee_id));
  const fresh=FABOS_ROSTER.propose(next.data,dept.id,day).filter(s=>!existing.has(s.date+':'+s.employee_id));
  if(!fresh.length){notice='Keine weiteren Schichten einzutragen.';render();return;}
  next.data.shift_assignments=[...list,...fresh];
  try {
   const permanent=workspace.save(next);
   notice=fresh.length+' Schichten eingetragen.'+(permanent?'':' Nur in diesem Tab.');
  } catch {notice='Die Woche konnte nicht gespeichert werden.';}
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
  if(event.target.closest('[data-demo-shift-planning] [data-fill-shift-week]')){fillWeek();return;}
  const button=event.target.closest('[data-demo-shift-planning] [data-remove-shift]');
  if(button)write(button.dataset.removeShift,null);
 });
 window.FabosDemoShiftPlanning={canPlan:()=>Boolean(department(snapshot().data)),renderLead,renderEmployee};
})();
