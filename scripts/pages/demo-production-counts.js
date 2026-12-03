'use strict';
// Fictitious OP counts and their audit entry are stored in the same workspace update.
function demoProductionCounts(workspace,seed,actor,role,isPaused){
 const fail=message=>({data:null,error:{code:'FABOS_DEMO',message}});
 const ok=data=>({data,error:null});
 const load=()=>workspace.load()||{data:structuredClone(seed),approved:[]};
 const canBook=(d,op)=>role==='master'||
  (role==='lead'&&d.departments.some(dep=>dep.id===op.department_id&&dep.leader_employee_id===actor.uid))||
  (role==='employee'&&op.assigned_employee_id===actor.uid&&d.employees.some(e=>e.id===actor.uid&&e.is_active&&e.department_id===op.department_id));
 function book({operation,kind,delta,expected,cause=null,note=''}){
  const snapshot=load(),d=snapshot.data,op=d.operations.find(o=>o.id===operation),order=d.orders.find(o=>o.id===op?.order_id);
  if(!op||!order||op.state!=='running'||!canBook(d,op))return fail('Arbeitsgang nicht offen oder nicht im eigenen Bereich.');
  if(isPaused())return fail('Für Testbuchungen zuerst aus der Pause zurückmelden.');
  const fields={good:'good_qty',scrap:'scrap_qty',clarify:'clarify_qty'};
  if(!Object.hasOwn(fields,kind)||!Number.isSafeInteger(delta)||!delta||Math.abs(delta)>100000||(kind!=='good'&&Math.abs(delta)!==1))
   return fail('Ungültige Menge.');
  if(kind!=='good'&&delta>0&&!['qa-cause-human','qa-cause-machine'].includes(cause))return fail('Bitte eine gültige 6M-Ursache wählen.');
  if(typeof note!=='string'||note.length>400)return fail('Notiz darf höchstens 400 Zeichen enthalten.');
  const field=fields[kind],value=op[field]||0;
  if(value!==expected)return fail('Menge hat sich geändert. Seite neu laden.');
  const total=Object.values(fields).reduce((sum,f)=>sum+(op[f]||0),0);
  if(value+delta<0||(delta>0&&total+delta>order.ba_quantity))return fail('Menge liegt außerhalb des fiktiven Auftrags.');
  const events=d.quantity_events||[];
  if(events.length>=3000)return fail('Das fiktive Produktionsprotokoll ist voll. Bitte vorher sichern und zurücksetzen.');
  const event={id:crypto.randomUUID(),order_id:op.order_id,station_id:op.id,
   order_employee_id:kind==='good'?'demo-staff-'+op.id:null,
   employee_id:d.employees.some(e=>e.id===actor.uid)?actor.uid:null,
   event_type:kind+(delta<0?'_correction':''),qty:delta,qa_cause_id:kind!=='good'&&delta>0?cause:null,
   note:kind!=='good'&&delta>0?note.trim()||null:null,created_at:new Date().toISOString()};
  op[field]=value+delta;d.quantity_events=[event,...events];
  try { workspace.save(snapshot); }
  catch { return fail('Der Browser konnte Menge und Protokoll nicht speichern.'); }
  return ok({op,event,events:d.quantity_events});
 }
 function listed(){
  const {data}=load();
  const readable=new Set(data.operations.filter(op=>role==='admin'||canBook(data,op)).map(op=>op.id));
  return data.quantity_events?.filter(e=>readable.has(e.station_id))||[];
 }
 return {book,listed};
}
if(typeof module!=='undefined')module.exports={demoProductionCounts};
if(typeof window!=='undefined')window.FabosDemoCountFactory=demoProductionCounts;
