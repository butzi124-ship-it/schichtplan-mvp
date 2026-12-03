'use strict';
// Preserve an independent fictional article/operations snapshot when placing a Test-BA.
function demoArticleOrders(workspace,seed,actor,role,normalize,parseBarcode){
 const ok=data=>({data,error:null});
 const fail=(code,message)=>({data:null,error:{code,message}});
 return async(name,args={})=>{
  if(!['operation_plan','order_from_article','operation_scan','operation_order_read'].includes(name))return null;
  const snapshot=workspace.load()||{data:structuredClone(seed),approved:[]},d=snapshot.data;
  const revisions=d.article_revisions||structuredClone(seed.article_revisions);
  const oldSeed=new Map(seed.article_revisions.map(r=>[r.id,r]));
  for(const r of revisions)if(r.operations===undefined){
   const initial=oldSeed.get(r.id);
   if(initial&&initial.department_id===r.department_id&&initial.article_number===r.article_number)r.operations=structuredClone(initial.operations||[]);
  }
  const scope=new Set(d.departments.filter(dep=>role==='master'||(role==='lead'&&dep.leader_employee_id===actor.uid)).map(dep=>dep.id));
  const canRead=dep=>role==='admin'||scope.has(dep);
  const date=x=>typeof x==='string'&&/^20\d\d-\d\d-\d\d$/.test(x)&&Number.isFinite(Date.parse(x))&&new Date(x).toISOString().slice(0,10)===x;
  const save=()=>{
   try{workspace.save(snapshot);return null;}
   catch{return fail('FABOS_DEMO','Fiktiver Auftrag oder Plan konnte nicht im Browser gespeichert werden.');}
  };
  if(name==='operation_plan'){
   const r=revisions.find(r=>r.id===args.p_revision_id);
   if(!r||!canRead(r.department_id))return fail('42501','Operationsplan ist nicht in diesem Bereich.');
   if(!Object.hasOwn(args,'p_operations'))return ok({operations:r.operations||[],row_version:r.row_version});
   if(!scope.has(r.department_id))return fail('42501','Nur die zuständige Test-Leitung darf planen.');
   if(r.status!=='draft'||r.row_version!==args.p_expected_version)return fail('40001','Nur der aktuelle Entwurf kann gespeichert werden.');
   let plan;
   try{plan=normalize(args.p_operations);}
   catch{return fail('22023','Ungültiger Operationsplan.');}
   if(plan.length>40||plan.some(op=>op.machine_id&&!d.machines.some(m=>m.id===op.machine_id&&m.department_id===r.department_id&&m.active!==false)))
    return fail('22023','Plan ist zu groß oder enthält eine fremde Maschine.');
   r.operations=plan;r.row_version++;r.updated_at=new Date().toISOString();
   d.article_revisions=revisions;
   return save()||ok({operations:plan,row_version:r.row_version});
  }
  if(name==='operation_scan'||name==='operation_order_read'){
   let barcode=null;
   if(name==='operation_scan'){
    try{barcode=parseBarcode(args.p_barcode);}
    catch{return fail('22023','Ungültiger BA-/OP-Barcode.');}
   }
   const order=d.orders.find(o=>barcode?o.ba_number==='BA-'+barcode.ba:o.id===args.p_order_id);
   const record=order?.article_order_snapshot;
   if(!record||!canRead(record.department_id))return fail('42501','Kein freigegebener fiktiver BA-Snapshot im eigenen Bereich.');
   if(barcode?.op&&!record.op_rows.some(o=>o.op_number===barcode.op))return fail('22023','Arbeitsgang nicht im Auftrag enthalten.');
   return ok({...record,selected_op:barcode?.op??null});
  }
  const r=revisions.find(x=>x.id===args.p_revision_id);
  if(!r||!scope.has(r.department_id))return fail('42501','Nur die zuständige Test-Leitung darf Aufträge anlegen.');
  if(r.status!=='released')return fail('40001','Die Artikelrevision ist nicht mehr freigegeben.');
  const quantity=args.p_quantity,due=args.p_due_date,ba=String(args.p_ba_number??'');
  if(!/^[0-9]{1,24}$/.test(ba)||!Number.isSafeInteger(quantity)||quantity<1||quantity>100000||!date(due))
   return fail('22023','Gültige BA-Nummer, Menge und Liefertermin sind erforderlich.');
  if(d.orders.some(o=>o.ba_number==='BA-'+ba))return fail('23505','BA-Nummer ist bereits vorhanden.');
  const assignedMachine=d.machines.find(m=>m.id===args.p_machine_id&&m.department_id===r.department_id&&m.active!==false);
  let plan;try{plan=normalize(r.operations||[]);}catch{return fail('22023','Ungültiger Artikel-Operationsplan.');}
  if(!assignedMachine||!plan.length)return fail('22023','Gültige BA-Maschine und mindestens ein geplanter Arbeitsgang sind erforderlich.');
  const person=d.employees.find(e=>e.department_id===r.department_id&&e.role==='employee'&&e.is_active!==false),dept=d.departments.find(x=>x.id===r.department_id);
  if(!person)return fail('22023','Keine aktive fiktive Person für die Abteilung gefunden.');
  const orderId=crypto.randomUUID(),ids=new Map(plan.map(op=>[op.number,crypto.randomUUID()]));
  const seconds=t=>t?.value===null?null:t.value*({s:1,min:60,h:3600}[t.unit]);
  const release=new Date().toISOString();
  let time=Math.max(Date.parse(release),Date.parse(d.as_of));
  const newOps=[];
  for(const [i,p] of plan.entries()){
   const m=p.machine_id?d.machines.find(x=>x.id===p.machine_id&&x.department_id===r.department_id&&x.active!==false):assignedMachine;
   if(!m)return fail('22023','Eine im Plan festgelegte Maschine ist nicht verfügbar.');
   const last=d.operations.filter(o=>o.machine_id===m.id&&o.state!=='completed').reduce((n,o)=>Math.max(n,Date.parse(o.planned_end)),time);
   const tr=seconds(p.tr),te=seconds(p.te),minutes=Math.max(1,Math.ceil(((tr||0)+(te||0)*quantity)/60));
   const end=last+minutes*60000;
   if(!Number.isFinite(end)||end>8.64e15)return fail('22023','Fiktiver Planungshorizont überschritten.');
   newOps.push({id:ids.get(p.number),order_id:orderId,op_number:String(p.number).padStart(3,'0'),sequence:i+1,
    department_id:dept.id,department:dept.name,machine_id:m.id,machine:m.name,machine_code:m.machine_code,
    description:p.description||p.activity,setup_minutes:tr===null?null:tr/60,cycle_seconds:te,planned_minutes:minutes,
    planned_start:new Date(last).toISOString(),planned_end:new Date(end).toISOString(),state:'queued',good_qty:0,scrap_qty:0,
    assigned_employee_id:person.id,predecessor_op_id:p.predecessor!==null?ids.get(p.predecessor):null});
   time=end;
  }
  const record={ba_number:ba,department_id:dept.id,quantity,due_date:due,article_revision:r.revision,revision_id:r.id,
   released_at:r.released_at,released_by:r.released_by,article_data:structuredClone(r.data),
   op_rows:plan.map((p,i)=>({id:ids.get(p.number),op_number:p.number,position:i+1,predecessor:p.predecessor,
    data:{...p,machine_id:newOps[i].machine_id}}))};
  d.orders.push({id:orderId,ba_number:'BA-'+ba,article_number:r.article_number,article_name:r.data.designation||r.article_number,
   material:r.data.material||'',ba_quantity:quantity,promised_date:due,release_at:release,status:'queued',
   operations:newOps.map(o=>o.id),next_operation:newOps[0].id,article_order_snapshot:record});
  d.operations.push(...newOps);
  return save()||ok(record);
 };
}
function seedDemoArticlePlans(d){
 const orders=new Map(d.orders.map(o=>[o.id,o])),chosen=new Map(),index=new Map();
 for(const op of d.operations){
  const key=op.department_id+':'+orders.get(op.order_id).article_number.toUpperCase();
  if(!chosen.has(key))chosen.set(key,op.order_id);
  if(chosen.get(key)!==op.order_id)continue;
  const list=index.get(key)||[];
  list.push({number:Number(op.op_number),predecessor:list.at(-1)?.number??null,machine_id:null,
   activity:'Fiktive Bearbeitung',description:op.description,machine_group:op.department,technical_notes:'',inspection_notes:'',
   programs:'',fixtures:'',tools:'',drawings:'',equipment:'',tr:{value:op.setup_minutes,unit:'min'},te:{value:op.cycle_seconds,unit:'s'}});
  index.set(key,list);
 }
 for(const r of d.article_revisions)r.operations=index.get(r.department_id+':'+r.article_number.toUpperCase())||[];
}
module.exports={demoArticleOrders,seedDemoArticlePlans};
