'use strict';
const {test}=require('node:test');
const assert=require('node:assert/strict');
const fs=require('node:fs');
const vm=require('node:vm');
const {makeDemoData}=require('../../scripts/preview/fabos-demo-data');
const script=fs.readFileSync('scripts/pages/browser-workspace.js','utf8');
function store(backing){
 const map=backing||new Map();
 return {getItem:key=>map.has(key)?map.get(key):null,setItem:(key,val)=>map.set(key,String(val)),
  removeItem:key=>map.delete(key)};
}
function openWorkspace(local,session){
 const window={localStorage:local,sessionStorage:session,location:{pathname:'/fertigung.html',reload(){}},addEventListener(){}};
 vm.runInNewContext(script,{window,console},{filename:'browser-workspace.js'});
 return window.FABOS_BROWSER_WORKSPACE;
}
test('Github-only seeded data and local persistence are fictional and structurally complete',()=>{
 const d=makeDemoData();
 const local=store(),first=openWorkspace(local,store()),snapshot={data:d,approved:[]};
 assert(first.valid(snapshot));
 assert.equal(first.save(snapshot),true);
 const second=openWorkspace(local,store());
 assert.equal(second.load().data.employees.length,50);
 assert.equal(second.load().data.machines.length,48);
 assert.equal(second.load().data.orders.length,50);
 assert.equal(second.load().data.operations.length,277);
 const running=d.operations.find(o=>o.state==='running'&&o.good_qty<d.orders.find(order=>order.id===o.order_id).ba_quantity);
 assert(running);
 snapshot.data.operations.find(o=>o.id===running.id).good_qty+=1;
 snapshot.approved.push(running.id);
 first.save(snapshot);
 assert.equal(second.load().data.operations.find(o=>o.id===running.id).good_qty,running.good_qty);
 assert(second.load().approved.includes(running.id));
 const copy=second.decode(second.encode(snapshot));
 assert.equal(copy.approved[0],running.id);
 assert.equal(copy.data.orders.length,50);
 first.reset();
 assert.equal(second.load(),null);
});
test('only recognized, validated FABOS fictional backups can be imported',()=>{
 const w=openWorkspace(store(),store()),snapshot={data:makeDemoData(),approved:[]};
 assert.throws(()=>w.decode('{"password":"fake"}'),/Keine gültige FABOS/);
 assert.throws(()=>w.decode('{'),/JSON/);
 assert.throws(()=>w.decode('x'.repeat(3*1024*1024+1)),/groß/);
 const parsed=JSON.parse(w.encode(snapshot));
 parsed.snapshot.data.machines[0].department_id='not-a-department';
 assert.throws(()=>w.decode(JSON.stringify(parsed)),/Fantasiedaten/);
 assert.throws(()=>w.save({data:makeDemoData(),approved:['unknown-id']}),/Ungültiger/);
});
test('browser storage blocked falls back only to current tab, never to cloud',()=>{
 const failed={getItem(){throw Error('unavailable')},setItem(){throw Error('unavailable')},removeItem(){throw Error('unavailable')}};
 const session=store(),w=openWorkspace(failed,session);
 const snapshot={data:makeDemoData(),approved:[]};
 assert.equal(w.save(snapshot),false);
 assert.equal(w.load().data.orders.length,50);
 w.reset();
 assert.equal(w.load(),null);
});

test('shift assignments are validated and included in workspace backup and reset',()=>{
 const w=openWorkspace(store(),store()),data=makeDemoData(),snapshot={data,approved:[]};
 const person=data.employees.find(e=>e.role==='employee');
 const slot={employee_id:person.id,department_id:person.department_id,date:'2026-12-03',shift_key:'early'};
 data.shift_assignments=[slot];
 assert.equal(w.save(snapshot),true);
 assert.equal(JSON.stringify(w.decode(w.encode(snapshot)).data.shift_assignments),JSON.stringify([slot]));
 for(const invalid of [{date:'2026-02-31'},{department_id:data.departments.find(d=>d.id!==person.department_id).id},{shift_key:'unknown'},{employee_id:'unknown'}]){
  data.shift_assignments=[{...slot,...invalid}];
  assert.equal(w.valid(snapshot),false);
 }
 data.shift_assignments=[slot,{...slot,shift_key:'late'}];
 assert.equal(w.valid(snapshot),false);
 w.reset();
 assert.equal(w.load(),null);
});
test('fictional inventory enforces roles, stock, collisions and durable journal together',async()=>{
 const {demoInventory}=require('../../scripts/pages/demo-inventory');
 const w=openWorkspace(store(),store());
 const seed=makeDemoData(),rows={tools:[]};
 for(let i=1;i<=20;i++)rows.tools.push({id:'demo-tool-'+String(i).padStart(3,'0'),t_number:'T'+i,label:'Test tool',stock:4,shelf:i+'A',
  ordered:false,ordered_qty:0,is_borrowed:false,borrowed_to:null,borrowed_at:null});
 seed.inventory={tools:rows.tools.map(({t_number,label,...row})=>row),journal:[]};
 const id=rows.tools[0].id;
 const employee=demoInventory(w,seed,rows,{name:'Demo worker'},'employee',()=>false);
 const admin=demoInventory(w,seed,rows,{name:'Demo admin'},'admin',()=>false);
 const paused=demoInventory(w,seed,rows,{name:'Paused worker'},'employee',()=>true);
 assert((await employee('tools').update({shelf:'26Y'}).eq('id',id)).error);
 assert((await admin('tools').update({shelf:'2A'}).eq('id',id)).error);
 assert((await admin('tools').update({stock:-1}).eq('id',id)).error);
 assert((await paused('tools').update({stock:3}).eq('id',id)).error);
 assert((await admin('tools').insert({label:'No fake success'})).error);
 assert.equal(w.load(),null);
 await admin('tools').select('*').eq('id',id).single();
 assert.equal((await employee('tools').update({stock:2}).eq('id',id)).error,null);
 assert((await admin('tools').update({stock:3}).eq('id',id)).error);
 assert.equal(JSON.stringify(w.load().data.inventory.journal.map(j=>[j.stock_before,j.stock_after])),"[[4,2]]");
 assert.equal((await employee('tool_journal').insert({tool_id:id,qty:2,stock_before:4,stock_after:2,action:'Manual withdrawal'})).error,null);
 assert.equal(w.load().data.inventory.journal.length,1);
 assert.equal(w.load().data.inventory.journal[0].action,'Manual withdrawal');
 const copy=w.decode(w.encode(w.load()));
 assert.equal(copy.data.inventory.tools[0].stock,2);
 copy.data.inventory.tools[0].shelf='2A';
 assert.equal(w.valid(copy),false);
 w.reset();
 assert.equal((await admin('tools').select('*').eq('id',id).single()).data.stock,4);
});
test('fictional setup enforces scope, machine occupancy, retry and finished intervals',async()=>{
 const {demoSetup}=require('../../scripts/pages/demo-setup');
 const seed=makeDemoData(),w=openWorkspace(store(),store());
 const active=seed.operations.find(op=>op.state==='running');
 const manager={uid:seed.departments.find(d=>d.id===active.department_id).leader_employee_id};
 const lead=demoSetup(w,seed,manager,'lead',()=>false);
 const admin=demoSetup(w,seed,{uid:'00000000-0000-4000-8000-000000000001'},'admin',()=>false);
 const command=(target,p_action,rest={})=>target('setup_time_command',{p_action,p_operation_id:active.id,p_request_id:crypto.randomUUID(),...rest});
 assert.equal((await admin('setup_time_view')).data.rows.find(op=>op.operation_id===active.id).can_start,false);
 assert.equal((await command(admin,'start',{p_mode:'external'})).error.code,'42501');
 assert.equal((await command(lead,'start',{p_mode:'internal'})).error.code,'PT409');
 const p_request_id=crypto.randomUUID();
 const start=await command(lead,'start',{p_mode:'external',p_request_id});
 assert.equal(start.error,null);
 assert.equal((await command(lead,'start',{p_mode:'external',p_request_id})).data.run_id,start.data.run_id);
 assert.equal(w.load().data.setup_booking.runs[0].segments.length,1);
 assert.equal((await command(lead,'pause')).error,null);
 assert(w.load().data.setup_booking.runs[0].segments[0].ended_at);
 const resumed=await command(lead,'start',{p_mode:'external',p_run_id:start.data.run_id});
 assert.equal(resumed.error,null);
 assert.equal((await command(lead,'finish',{p_run_id:start.data.run_id})).error,null);
 const copy=w.decode(w.encode(w.load()));
 assert.equal(copy.data.setup_booking.runs.length,1);
 assert.equal(copy.data.setup_booking.runs[0].segments.length,2);
 assert.equal(copy.data.setup_booking.runs[0].segments[1].ended_at,copy.data.setup_booking.runs[0].ended_at);
});
test('fictitious production counts enforce shared capacity, roles, 6M cause and atomic protocol',()=>{
 const {demoProductionCounts}=require('../../scripts/pages/demo-production-counts');
 const w=openWorkspace(store(),store()),seed=makeDemoData();
 const op=seed.operations.find(o=>o.state==='running');
 const lead={uid:seed.departments.find(d=>d.id===op.department_id).leader_employee_id};
 const book=demoProductionCounts(w,seed,lead,'lead',()=>false);
 const admin=demoProductionCounts(w,seed,lead,'admin',()=>false);
 const params={operation:op.id,kind:'scrap',delta:1,expected:0};
 assert(admin.book({...params,cause:'qa-cause-human'}).error);
 assert(book.book(params).error);
 assert.equal(w.load(),null);
 assert.equal(book.book({...params,cause:'qa-cause-human',note:'Fiktiv'}).error,null);
 assert.equal(w.load().data.quantity_events[0].note,'Fiktiv');
 assert.equal(w.load().data.operations.find(o=>o.id===op.id).scrap_qty,1);
 const max=seed.orders.find(o=>o.id===op.order_id).ba_quantity;
 assert(book.book({operation:op.id,kind:'good',delta:max-op.good_qty,expected:op.good_qty}).error);
 assert.equal(book.book({operation:op.id,kind:'scrap',delta:-1,expected:1}).error,null);
 assert.equal(book.book({operation:op.id,kind:'good',delta:max-op.good_qty,expected:op.good_qty}).error,null);
 assert.equal(book.listed().length,3);
 assert.equal(w.decode(w.encode(w.load())).data.operations.find(o=>o.id===op.id).good_qty,max);
});
