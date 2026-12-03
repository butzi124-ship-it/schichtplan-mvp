'use strict';
// Browser-only article revisions derived exclusively from the fictional FABOS seed.
function seedDemoArticles(d){
 const orders=new Map(d.orders.map(o=>[o.id,o])),out=new Map();
 for(const op of d.operations){
  const order=orders.get(op.order_id),id=op.department_id+':'+order.article_number.toUpperCase();
  if(!out.has(id))out.set(id,{id:'demo-article-'+(out.size+1),department_id:op.department_id,article_number:order.article_number,
   revision:1,row_version:1,status:'released',created_by:'FABOS-Testdaten',created_at:d.as_of,updated_at:d.as_of,released_by:'FABOS-Testdaten',released_at:d.as_of,
   data:{designation:order.article_name,material:order.material,technical_notes:'Fiktiver Artikel für FABOS-Tests.'}});
 }
 return [...out.values()];
}
function demoArticles(workspace,seed,actor,role){
 const ok=data=>({data,error:null});
 const fail=(code,message)=>({data:null,error:{code,message}});
 const names=new Set(['article_master_capabilities','article_master_list','article_master_get','article_master_command','operations_article_command']);
 const keys=new Set(['designation','customer','drawing_number','drawing_revision','material','dimensions','specification','technical_notes',
  'programs','fixtures','tools','equipment','inspection_notes','internal_notes']);
 return async(name,args={})=>{
  if(!names.has(name))return null;
  const snapshot=workspace.load()||{data:structuredClone(seed),approved:[]},d=snapshot.data;
  const revisions=d.article_revisions||structuredClone(seed.article_revisions);
  const scope=d.departments.filter(dep=>role==='admin'||role==='master'||(role==='lead'&&dep.leader_employee_id===actor.uid));
  const orderById=new Map(d.orders.map(o=>[o.id,o]));
  const assigned=new Set(d.operations.filter(op=>role==='employee'&&op.state==='running'&&op.assigned_employee_id===actor.uid)
   .map(op=>op.department_id+':'+orderById.get(op.order_id).article_number.toUpperCase()));
  const depScope=new Set(scope.map(dep=>dep.id));
  const mayRead=r=>depScope.has(r.department_id)||(r.status==='released'&&assigned.has(r.department_id+':'+r.article_number.toUpperCase()));
  if(name==='article_master_capabilities'){
   const assignments=[...assigned].map(key=>{
    const i=key.indexOf(':'),department_id=key.slice(0,i);
    return {department_id,department_name:d.departments.find(x=>x.id===department_id)?.name,article_number:key.slice(i+1),expires_at:'2099-12-31T23:59:59.000Z'};
   });
   return ok({scopes:scope.map(dep=>({department_id:dep.id,department_name:dep.name})),assignments});
  }
  if(name==='article_master_list'){
   const q=String(args.p_query??'').trim().toUpperCase();
   if(q.length>80)return fail('22023','Suchbegriff ist zu lang.');
   return ok(revisions.filter(r=>mayRead(r)&&r.article_number.toUpperCase().includes(q))
    .sort((a,b)=>a.article_number.localeCompare(b.article_number)||b.revision-a.revision).slice(0,200));
  }
  const action=args.p_action;
  const row=revisions.find(r=>r.id===args.p_revision_id);
  if(name==='article_master_get')return row&&mayRead(row)?ok(row):fail('42501','Artikel nicht in deinem Bereich.');
  const department=action==='create'?args.p_department_id:row?.department_id;
  if(!['lead','master'].includes(role)||!depScope.has(department))return fail('42501','Keine Schreibberechtigung für diesen Artikel.');
  if(!['create','update','release','revise','archive'].includes(action))return fail('22023','Unbekannte Artikelaktion.');
  if(action!=='create'&&(!row||row.row_version!==args.p_expected_version))return fail('40001','Artikelstand hat sich geändert.');
  if((action==='update'||action==='release')&&row.status!=='draft')return fail('40001','Nur Entwürfe können geändert oder freigegeben werden.');
  if((action==='revise'&&row.status!=='released')||(action==='archive'&&row.status==='archived'))return fail('40001','Ungültiger Revisionsstatus.');
  const now=new Date().toISOString();
  const number=action==='create'?String(args.p_article_number||'').trim():row.article_number;
  if(!number||number.length>80)return fail('22023','Artikelnummer fehlt oder ist zu lang.');
  const family=revisions.filter(r=>r.department_id===department&&r.article_number.toUpperCase()===number.toUpperCase());
  if((action==='create'&&family.length)||(action==='revise'&&family.some(r=>r.status==='draft')))return fail('23505','Artikel oder Entwurf existiert bereits.');
  const payload=args.p_data;
  if(['create','update'].includes(action)&&(!payload||typeof payload!=='object'||Array.isArray(payload)||
     Object.keys(payload).some(k=>!keys.has(k)||typeof payload[k]!=='string'||payload[k].length>12000)))return fail('22023','Ungültige fiktive Artikelfelder.');
  const touch=({updated_at,row_version,...r})=>({...r,updated_at:now,row_version:row_version+1});
  const archive=r=>touch({...r,status:'archived',archived_by:actor.uid,archived_at:now});
  let result;
  if(action==='create'||action==='revise'){
   if(revisions.length>=800)return fail('22023','Testdatenspeicher ist voll.');
   result={id:crypto.randomUUID(),department_id:department,article_number:number,revision:Math.max(0,...family.map(r=>r.revision))+1,
    row_version:1,status:'draft',created_at:now,updated_at:now,created_by:actor.uid,data:action==='revise'?{...row.data}:{...payload},operations:action==='revise'?structuredClone(row.operations||[]):[]};
   revisions.push(result);
  } else {
   result=action==='update'?touch({...row,data:{...payload}}):
    action==='release'?touch({...row,status:'released',released_by:actor.uid,released_at:now}):archive(row);
   for(const [i,r] of revisions.entries()){
    if(r.id===row.id)revisions[i]=result;
    else if(action==='release'&&r.status==='released'&&family.includes(r))revisions[i]=archive(r);
   }
  }
  snapshot.data.article_revisions=revisions;
  try { workspace.save(snapshot); }
  catch { return fail('FABOS_DEMO','Artikel konnte nicht im Browser gespeichert werden.'); }
  return ok(result);
 };
}
module.exports={seedDemoArticles,demoArticles};
