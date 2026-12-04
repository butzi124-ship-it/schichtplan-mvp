'use strict';
/**
 * FABOS GitHub Pages fictional workspace, with browser-only persistence.
 * IMPORTANT: no authentication, central sync, or real company data.
 */
(function attachBrowserWorkspace(root){
 const KEY='fabos-github-pages-fictional-workspace-v1';
 const LEGACY='fabos-fictitious-workspace-v02019';
 const KIND='FABOS_GITHUB_PAGES_FICTITIOUS_BACKUP';
 const FORMAT=1;
 const maxBytes=3*1024*1024;
 const unique=a=>Array.isArray(a)&&a.every(x=>x&&typeof x==='object')&&new Set(a.map(x=>x.id)).size===a.length;
 function valid(snapshot){
  if(!snapshot||typeof snapshot!=='object'||Array.isArray(snapshot))return false;
  const d=snapshot.data;
  if(!d||typeof d!=='object'||!Array.isArray(snapshot.approved)||!Number.isFinite(Date.parse(d.as_of)))return false;
  if(!unique(d.departments)||d.departments.length!==8||
     !unique(d.employees)||d.employees.length<50||d.employees.length>500||
     !unique(d.machines)||d.machines.length!==48||
     !unique(d.orders)||d.orders.length<50||d.orders.length>2000||
     !unique(d.operations)||d.operations.length<277||d.operations.length>10000||
     snapshot.approved.length>10000)return false;
  const depts=new Set(d.departments.map(x=>x.id)),
   machines=new Map(d.machines.map(x=>[x.id,x])),
   employees=new Map(d.employees.map(x=>[x.id,x])),
   orders=new Map(d.orders.map(x=>[x.id,x])),
   operations=new Set(d.operations.map(x=>x.id));
  if([...depts].some(id=>typeof id!=='string'||!id))return false;
  if(d.departments.some(dep=>d.machines.filter(m=>m.department_id===dep.id).length!==6))return false;
  if(d.machines.some(m=>!depts.has(m.department_id)||typeof m.name!=='string'||m.name.length>150))return false;
  if(d.employees.some(e=>!depts.has(e.department_id)||typeof e.display_name!=='string'||e.display_name.length>150))return false;
  if(d.orders.some(o=>!Array.isArray(o.operations)||!o.operations.every(id=>operations.has(id))||
     typeof o.ba_number!=='string'||o.ba_number.length>40||
     !Number.isSafeInteger(o.ba_quantity)||o.ba_quantity<1||o.ba_quantity>100000))return false;
  if(d.operations.some(op=>{
   const m=machines.get(op.machine_id),e=employees.get(op.assigned_employee_id),o=orders.get(op.order_id);
   return !m||!e||!o||!depts.has(op.department_id)||m.department_id!==op.department_id||
    (op.state!=='completed'&&e.department_id!==op.department_id)||
    !['running','queued','completed'].includes(op.state)||
    !Number.isSafeInteger(op.good_qty)||op.good_qty<0||
    !Number.isSafeInteger(op.scrap_qty)||op.scrap_qty<0||
    (op.clarify_qty!==undefined&&(!Number.isSafeInteger(op.clarify_qty)||op.clarify_qty<0))||
    op.good_qty+op.scrap_qty+(op.clarify_qty||0)>o.ba_quantity||
    (op.predecessor_op_id!==null&&op.predecessor_op_id!==undefined&&!operations.has(op.predecessor_op_id));
  }))return false;
  if(d.shift_assignments!==undefined){
   if(!Array.isArray(d.shift_assignments)||d.shift_assignments.length>10000)return false;
   const slots=new Set(),machineSlots=new Set();
   for(const s of d.shift_assignments){
    if(!s||typeof s!=='object'||!/^20\d{2}-\d{2}-\d{2}$/.test(s.date)||
       Number.isNaN(Date.parse(s.date))||new Date(s.date).toISOString().slice(0,10)!==s.date||
       !['early','late','night','day','m50_early','m50_late'].includes(s.shift_key)||!depts.has(s.department_id))return false;
    const person=employees.get(s.employee_id);
    if(person?.department_id!==s.department_id||person.is_active===false)return false;
    const dept=d.departments.find(x=>x.id===s.department_id);
    const lead=dept?.leader_employee_id===person.id&&person.role==='department_admin';
    if(s.shift_key.startsWith('m50_')){
     const day=new Date(s.date).getUTCDay(), slot=s.date+':'+s.shift_key;
     if(dept?.code!=='FR'||s.date<'2026-12-06'||day===0||day===6&&s.shift_key==='m50_late'||machineSlots.has(slot))return false;
     machineSlots.add(slot);
    }
    if(person.role!=='employee'&&!(lead&&s.shift_key==='day'))return false;
    const slot=JSON.stringify([s.date,s.employee_id]);
    if(slots.has(slot))return false;
    slots.add(slot);
   }
  }
  if(d.inventory!==undefined){
   const v=d.inventory,qty=n=>Number.isSafeInteger(n)&&n>=0&&n<=100000;
   const known=/^demo-tool-0(?:0[1-9]|1\d|20)$/;
   if(!v||!unique(v.tools)||v.tools.length!==20||!unique(v.journal)||v.journal.length>2000||
      new Set(v.tools.map(t=>t.shelf)).size!==20)return false;
   if(v.tools.some(t=>!known.test(t.id)||!qty(t.stock)||!qty(t.ordered_qty)||
      !/^(?:[1-9]|1\d|2[0-6])[A-Y]$/.test(t.shelf)||
      typeof t.ordered!=='boolean'||t.ordered!==(t.ordered_qty>0)||typeof t.is_borrowed!=='boolean'||
      (t.is_borrowed?(typeof t.borrowed_to!=='string'||!t.borrowed_to.trim()||t.borrowed_to.length>120||!Number.isFinite(Date.parse(t.borrowed_at))):
      (t.borrowed_to!==null||t.borrowed_at!==null))))return false;
   const bounded=(value,max)=>typeof value==='string'&&value.length<=max;
   if(v.journal.some(j=>!bounded(j.id,80)||!known.test(j.tool_id)||!bounded(j.tool_t_number,30)||!bounded(j.tool_label,120)||
      !bounded(j.action,250)||!bounded(j.user_name,150)||!Number.isFinite(Date.parse(j.created_at))||
      !qty(j.qty)||!qty(j.stock_before)||!qty(j.stock_after)||j.qty!==Math.abs(j.stock_after-j.stock_before)))return false;
  }
  if(d.setup_booking!==undefined){
   const b=d.setup_booking,stamp=x=>typeof x==='string'&&x.length<=32&&Number.isFinite(Date.parse(x));
   if(!b||!unique(b.runs)||b.runs.length>700||!unique(b.commands)||b.commands.length>3000)return false;
   const byOp=new Map(d.operations.map(op=>[op.id,op])),openOp=new Set(),openPerson=new Set(),runIds=new Set(b.runs.map(r=>r.id));
   const uuid=x=>typeof x==='string'&&/^[a-f0-9-]{36}$/i.test(x);
   for(const r of b.runs){
    const op=byOp.get(r.operation_id);
    if(!uuid(r.id)||!op||r.machine_id!==op.machine_id||!stamp(r.started_at)||!unique(r.segments)||!r.segments.length||r.segments.length>100||
       (r.ended_at!==null&&(!stamp(r.ended_at)||r.ended_at<r.started_at)))return false;
    if(r.ended_at===null){if(openOp.has(op.id)||op.state==='completed')return false;openOp.add(op.id);}
    for(const a of r.segments){
     if(!uuid(a.id)||(!employees.has(a.user_id)&&a.user_id!=='00000000-0000-4000-8000-000000000001')||
        !['setup_internal','setup_external'].includes(a.activity)||!stamp(a.started_at)||a.started_at<r.started_at||
        (a.ended_at!==null&&(!stamp(a.ended_at)||a.ended_at<a.started_at))||
        (r.ended_at!==null&&(a.ended_at===null||a.ended_at>r.ended_at)))return false;
     if(a.ended_at===null){if(openPerson.has(a.user_id))return false;openPerson.add(a.user_id);}
    }
   }
   if(b.commands.some(x=>!uuid(x.id)||typeof x.signature!=='string'||x.signature.length>300||!(x.run_id===null||runIds.has(x.run_id))))return false;
  }
  if(d.quantity_events!==undefined){
   if(!unique(d.quantity_events)||d.quantity_events.length>3000)return false;
   const byOp=new Map(d.operations.map(op=>[op.id,op]));
   for(const e of d.quantity_events){
    const op=byOp.get(e.station_id);
    if(typeof e.id!=='string'||!/^[a-f0-9-]{36}$/i.test(e.id)||!op||e.order_id!==op.order_id||
       !['good','good_correction','scrap','scrap_correction','clarify','clarify_correction'].includes(e.event_type)||
       !Number.isSafeInteger(e.qty)||!e.qty||Math.abs(e.qty)>100000||((e.qty<0)!==e.event_type.endsWith('_correction'))||
       (e.employee_id!==null&&!employees.has(e.employee_id))||
       (e.order_employee_id!==(e.event_type.startsWith('good')?'demo-staff-'+op.id:null))||
       (['scrap','clarify'].includes(e.event_type)?!['qa-cause-human','qa-cause-machine'].includes(e.qa_cause_id):e.qa_cause_id!==null)||
       (e.note!==null&&(typeof e.note!=='string'||e.note.length>400))||
       typeof e.created_at!=='string'||!Number.isFinite(Date.parse(e.created_at)))return false;
   }
  }
  function validPlan(plan,department){
   if(!Array.isArray(plan)||plan.length>40)return false;
   const numbers=new Set(),time=t=>t&&((t.value===null&&t.unit===null)||(typeof t.value==='number'&&Number.isFinite(t.value)&&t.value>=0&&t.value<=1000000&&['s','min','h'].includes(t.unit)));
   const keys=['activity','description','machine_group','technical_notes','inspection_notes','programs','fixtures','tools','drawings','equipment'];
   for(const p of plan){
    if(!p||!Number.isInteger(p.number)||p.number<1||p.number>999||numbers.has(p.number)||
       (p.predecessor!==null&&!numbers.has(p.predecessor))||(p.machine_id!==null&&machines.get(p.machine_id)?.department_id!==department)||
       !time(p.tr)||!time(p.te)||keys.some(k=>typeof p[k]!=='string'||p[k].length>12000)||!p.activity.trim()||!p.machine_group.trim())return false;
    numbers.add(p.number);
   }
   return true;
  }
  if(d.article_revisions!==undefined){
   const bounded=(x,n)=>typeof x==='string'&&x.length<=n;
   if(!unique(d.article_revisions)||d.article_revisions.length>800)return false;
   const keys=new Set(['designation','customer','drawing_number','drawing_revision','material','dimensions','specification','technical_notes',
    'programs','fixtures','tools','equipment','inspection_notes','internal_notes']);
   const versions=new Set(),open=new Set();
   for(const r of d.article_revisions){
    if(!bounded(r.id,80)||!r.id||!depts.has(r.department_id)||!bounded(r.article_number,80)||!r.article_number.trim()||
       !['draft','released','archived'].includes(r.status)||!Number.isSafeInteger(r.revision)||r.revision<1||
       !Number.isSafeInteger(r.row_version)||r.row_version<1||!bounded(r.created_by,150)||
       !Number.isFinite(Date.parse(r.created_at))||!Number.isFinite(Date.parse(r.updated_at))||
       !r.data||typeof r.data!=='object'||Array.isArray(r.data)||Object.entries(r.data).some(([k,v])=>!keys.has(k)||!bounded(v,12000)))return false;
    const series=JSON.stringify([r.department_id,r.article_number.toUpperCase()]),version=series+':'+r.revision;
    if(versions.has(version)||(r.status!=='archived'&&open.has(series+':'+r.status))||(r.operations!==undefined&&!validPlan(r.operations,r.department_id)))return false;
    versions.add(version);
    if(r.status!=='archived')open.add(series+':'+r.status);
   }
  }
  if(d.learning_demo!==undefined){
   const l=d.learning_demo,uuid=x=>typeof x==='string'&&/^[a-f0-9-]{36}$/i.test(x);
   const whole=n=>Number.isSafeInteger(n)&&n>=0&&n<=2500;
   const stamp=x=>typeof x==='string'&&x.length<=32&&Number.isFinite(Date.parse(x));
   if(!l||!unique(l.profiles)||l.profiles.length>d.employees.length||!unique(l.instructions)||l.instructions.length>300||
      !unique(l.requests)||l.requests.length>2500||!Array.isArray(l.disabled_departments)||
      new Set(l.disabled_departments).size!==l.disabled_departments.length||l.disabled_departments.some(id=>!depts.has(id)))return false;
   if(l.profiles.some(p=>!employees.has(p.id)||typeof p.visible!=='boolean'||typeof p.enabled!=='boolean'||
      !whole(p.offered)||!whole(p.completed)||!whole(p.deferrals)||p.completed>p.offered||
      !Array.isArray(p.history)||p.history.length>80||p.history.some(h=>!h||!['answered','deferred'].includes(h.kind)||!stamp(h.created_at)||
       ![0,5].includes(h.competence)||![0,1].includes(h.participation)||h.experience!==h.competence||
       !h.details||typeof h.details!=='object'||Array.isArray(h.details))||
      (p.unit!==null&&(!p.unit||!uuid(p.unit.id)||!['demo-learn-01','demo-learn-02'].includes(p.unit.question_id)||
       !stamp(p.unit.available_at)||!whole(p.unit.deferrals)))))return false;
   if(l.instructions.some(a=>!uuid(a.id)||!employees.has(a.employee_id)||!depts.has(a.department_id)||
      a.question_id!=='demo-theory-01'||typeof a.reason!=='string'||!a.reason.trim()||a.reason.length>500||
      !stamp(a.due_at)||!whole(a.failures)||a.confirmed_at!==null||(a.theory_passed_at!==null&&!stamp(a.theory_passed_at))||
      (a.last_theory!==null&&(!a.last_theory||typeof a.last_theory.passed!=='boolean'||typeof a.last_theory.explanation!=='string'||a.last_theory.explanation.length>250))))return false;
   if(l.requests.some(r=>!uuid(r.id)||typeof r.signature!=='string'||r.signature.length>900))return false;
  }
  for(const order of d.orders.filter(o=>o.article_order_snapshot!==undefined)){
   const r=order.article_order_snapshot;
   if(!r||!depts.has(r.department_id)||typeof r.ba_number!=='string'||order.ba_number!=='BA-'+r.ba_number||
      r.quantity!==order.ba_quantity||r.due_date!==order.promised_date||!/^20\d{2}-\d{2}-\d{2}$/.test(r.due_date)||
      !Number.isSafeInteger(r.article_revision)||r.article_revision<1||typeof r.revision_id!=='string'||
      !r.article_data||typeof r.article_data!=='object'||Array.isArray(r.article_data)||Object.values(r.article_data).some(v=>typeof v!=='string'||v.length>12000)||
      !unique(r.op_rows)||!r.op_rows.length||r.op_rows.length!==order.operations.length||
      !validPlan(r.op_rows.map(x=>x.data),r.department_id)||
      r.op_rows.some((x,i)=>x.id!==order.operations[i]||x.position!==i+1||x.op_number!==x.data.number||x.predecessor!==x.data.predecessor))return false;
  }
  if(snapshot.approved.some(id=>!operations.has(id)))return false;
  return true;
 }
 function parse(value){try{const result=JSON.parse(value);return valid(result)?result:null;}catch{return null;}}
 function load(){
  let raw=null;
  try{raw=root.localStorage?.getItem(KEY)}catch{}
  const preferred=parse(raw);
  if(preferred)return preferred;
  try{raw=root.sessionStorage?.getItem(LEGACY)}catch{raw=null;}
  return parse(raw);
 }
 function save(snapshot){
  if(!valid(snapshot))throw Error('Ungültiger fiktiver Testdatenstand');
  const data=JSON.stringify(snapshot);
  let persistent=false,tab=false;
  try{if(root.localStorage){root.localStorage.setItem(KEY,data);persistent=true;}}catch{}
  try{if(root.sessionStorage){root.sessionStorage.setItem(LEGACY,data);tab=true;}}catch{}
  if(!persistent&&!tab)throw Error('Kein Browserspeicher verfügbar');
  return persistent;
 }
 function reset(){
  try{root.localStorage?.removeItem(KEY);}catch{}
  try{root.sessionStorage?.removeItem(LEGACY);}catch{}
 }
 function encode(snapshot){
  if(!valid(snapshot))throw Error('Ungültiger Testdatenstand');
  return JSON.stringify({kind:KIND,format:FORMAT,exported_at:new Date().toISOString(),snapshot},null,2);
 }
 function decode(contents){
  if(typeof contents!=='string'||contents.length>maxBytes)throw Error('Datei zu groß oder ungültig');
  let file;
  try{file=JSON.parse(contents);}catch{throw Error('Keine gültige JSON-Datei');}
  if(!file||file.kind!==KIND||file.format!==FORMAT||!valid(file.snapshot))
   throw Error('Keine gültige FABOS-Fantasiedaten-Sicherung');
  return file.snapshot;
 }
 function download(snapshot){
  const data=encode(snapshot);
  const url=URL.createObjectURL(new Blob([data],{type:'application/json;charset=utf-8'}));
  const a=document.createElement('a');
  a.href=url;a.download='fabos-fantasiedaten-'+new Date().toISOString().slice(0,10)+'.json';
  a.style.display='none';document.body.appendChild(a);a.click();a.remove();
  setTimeout(()=>URL.revokeObjectURL(url),0);
 }
 if(root.addEventListener)root.addEventListener('storage',event=>{
  if(event.key!==KEY||!(/\/(?:fertigung|app|maschinenbelegung)\.html$/.test(root.location?.pathname||'')))return;
  if(event.newValue===null){try{root.sessionStorage?.removeItem(LEGACY);}catch{}}
  root.location.reload();
 });
 root.FABOS_BROWSER_WORKSPACE={KEY,LEGACY,KIND,valid,load,save,reset,encode,decode,download};
 if(typeof module!=='undefined'&&module.exports)module.exports=root.FABOS_BROWSER_WORKSPACE;
})(typeof window!=='undefined'?window:globalThis);
