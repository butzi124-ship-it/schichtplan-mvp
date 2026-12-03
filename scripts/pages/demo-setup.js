'use strict';
// Local test adapter for the existing Rüstzeiterfassung UI. No server, site-wide clock, or real employee data.
function demoSetup(workspace,seed,actor,role,isPaused){
 const ok=data=>({data,error:null});
 const fail=(code,message)=>({data:null,error:{code,message}});
 const db=()=>workspace.load()||{data:structuredClone(seed),approved:[]};
 const ended=run=>Boolean(run.ended_at);
 const editable=(d,op)=>role==='master'||(role==='lead'&&d.departments.some(x=>x.id===op.department_id&&x.leader_employee_id===actor.uid))||
  (role==='employee'&&op.assigned_employee_id===actor.uid&&d.employees.some(e=>e.id===actor.uid&&e.is_active&&e.department_id===op.department_id));
 const visible=(d,op)=>role==='admin'||editable(d,op);
 const minutes=ms=>Math.max(0,ms/60000);
 function duration(segments,stamp){
  const intervals=segments.map(s=>[Date.parse(s.started_at),Date.parse(s.ended_at||stamp)]).sort((a,b)=>a[0]-b[0]);
  let sum=0,end=-Infinity;
  for(const [a,b] of intervals){sum+=Math.max(0,b-Math.max(a,end));end=Math.max(end,b);}
  return minutes(sum);
 }
 return async(name,args={})=>{
  if(name!=='setup_time_view'&&name!=='setup_time_command')return null;
  const snapshot=db(),d=snapshot.data,b=d.setup_booking||{runs:[],commands:[]};
  const visibleOp=new Map(d.operations.filter(op=>visible(d,op)).map(op=>[op.id,op]));
  const orders=new Map(d.orders.map(o=>[o.id,o]));
  const stamp=new Date().toISOString();
  const canFinish=(op,run)=>role!=='employee'?editable(d,op):run.segments.some(s=>s.user_id===actor.uid);
  if(name==='setup_time_view'){
   const byOp=new Map();
   for(const run of b.runs){const list=byOp.get(run.operation_id)||[];list.push(run);byOp.set(run.operation_id,list);}
   const rows=[...visibleOp.values()].filter(op=>op.state==='running'||(op.state==='queued'&&!d.operations.some(x=>x.machine_id===op.machine_id&&x.state==='running')&&d.operations.filter(x=>x.machine_id===op.machine_id&&x.state==='queued').sort((a,z)=>a.planned_start.localeCompare(z.planned_start))[0]?.id===op.id)||byOp.has(op.id))
    .map(op=>({
    operation_id:op.id,ba_number:orders.get(op.order_id).ba_number,op_number:op.op_number,machine_name:op.machine,
    target_setup:{value:op.setup_minutes,unit:'min'},can_start:op.state!=='completed'&&editable(d,op),predecessors:[],
    runs:(byOp.get(op.id)||[]).map(r=>({...r,can_finish:op.state!=='completed'&&canFinish(op,r),
     person_minutes:r.segments.reduce((sum,s)=>sum+minutes(Date.parse(s.ended_at||stamp)-Date.parse(s.started_at)),0),
     calendar_minutes:minutes(Date.parse(r.ended_at||stamp)-Date.parse(r.started_at)),
     active_calendar_minutes:duration(r.segments,stamp),machine_stop_minutes:duration(r.segments.filter(s=>s.activity==='setup_internal'),stamp),
     segments:r.segments.map(s=>({...s,can_correct:false,correction_count:0})),corrections:[]}))
   }));
   return ok({rows,paused:isPaused(),resume_run:null});
  }
  const action=args.p_action,id=args.p_request_id;
  if(!['start','pause_own','end_own','finish','pause','return','logout'].includes(action)||
    typeof id!=='string'||!/^[a-f0-9-]{36}$/i.test(id))return fail('22023','Nicht unterstützter Testvorgang.');
  const signature=JSON.stringify([actor.uid,action,args.p_operation_id??null,args.p_run_id??null,args.p_mode??null]);
  const saved=b.commands.find(x=>x.id===id);
  if(saved)return saved.signature===signature?ok({run_id:saved.run_id}):fail('PT409','Anfrage wurde bereits anders verwendet.');
  if(b.commands.length>=3000)return fail('PT409','Testspeicher voll; bitte sichern und zurücksetzen.');
  let current=null, closedIntervals=0;
  if(['pause','return','logout'].includes(action)){
   if(action==='return')return ok({run_id:null});
   const active=b.runs.flatMap(r=>r.segments).filter(s=>s.user_id===actor.uid&&!s.ended_at);
   if(!active.length)return ok({run_id:null,closed_intervals:0});
   closedIntervals=active.length;
   for(const s of active)s.ended_at=new Date(Math.max(Date.parse(stamp),Date.parse(s.started_at))).toISOString();
  } else {
   const op=visibleOp.get(args.p_operation_id);
   if(!op||!editable(d,op))return fail('42501','Nur die zuständige Demo-Rolle darf rüsten.');
   if(op.state==='completed')return fail('PT409','Arbeitsgang ist abgeschlossen.');
   current=b.runs.find(r=>r.operation_id===op.id&&!ended(r));
   if((args.p_run_id&&args.p_run_id!==current?.id)||(action!=='start'&&!current))
    return fail('PT409','Der Rüstvorgang ist nicht mehr offen.');
   if(action==='start'){
    if(isPaused()||!['internal','external'].includes(args.p_mode))return fail('22023','Pausenstatus oder Rüstmodus prüfen.');
    const active=b.runs.flatMap(r=>r.segments.filter(s=>!s.ended_at).map(s=>({r,s})));
    if(active.some(x=>x.r!==current&&x.s.user_id===actor.uid))return fail('PT409','Eine andere Rüstzeit dieser Person ist aktiv.');
    if(args.p_mode==='internal'&&(d.operations.some(x=>x.machine_id===op.machine_id&&x.state==='running')||
      active.some(x=>x.r!==current&&x.r.machine_id===op.machine_id&&x.s.activity==='setup_internal')))
     return fail('PT409','Maschine ist belegt.');
    if(!current){
     if(b.runs.length>=700)return fail('PT409','Testspeicher voll; bitte sichern und zurücksetzen.');
     current={id:crypto.randomUUID(),operation_id:op.id,machine_id:op.machine_id,started_at:stamp,ended_at:null,segments:[]};
     b.runs.push(current);
    }
    if(current.segments.length>=100)return fail('PT409','Zu viele Teilbuchungen.');
    for(const s of current.segments.filter(s=>s.user_id===actor.uid&&!s.ended_at))s.ended_at=stamp;
    current.segments.push({id:crypto.randomUUID(),user_id:actor.uid,activity:'setup_'+args.p_mode,started_at:stamp,ended_at:null});
   }else if(action==='finish'){
    if(!canFinish(op,current))return fail('42501','Nur Leitung oder Beteiligte dürfen den Vorgang beenden.');
    for(const s of current.segments.filter(s=>!s.ended_at))s.ended_at=stamp;
    current.ended_at=stamp;
   }else{
    const active=current.segments.find(s=>s.user_id===actor.uid&&!s.ended_at);
    if(!active)return fail('PT409','Keine eigene offene Rüstzeit.');
    active.ended_at=stamp;
   }
  }
  b.commands.push({id,signature,run_id:current?.id??null});d.setup_booking=b;
  try { workspace.save(snapshot); }
  catch { return fail('FABOS_DEMO','Der Browser konnte die fiktive Rüstzeit nicht speichern.'); }
  return ok({run_id:current?.id??null,closed_intervals:closedIntervals});
 };
}
if(typeof module!=='undefined')module.exports={demoSetup};

if(typeof window!=='undefined')window.FabosDemoSetup={demoSetup};
