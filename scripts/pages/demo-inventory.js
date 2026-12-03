'use strict';
// Run the existing tool and shelf UI against the same fictitious workspace as the cockpit.
function demoInventory(workspace, seed, rows, actor, role, isPaused) {
 const seedInventory=seed.inventory;
 const catalog=new Map(rows.tools.map(row=>[row.id,row]));
 const canAdmin=role==='admin'||role==='master';
 const canBook=canAdmin||role==='employee';
 const fail=message=>({data:null,error:{code:'FABOS_DEMO',message}});
 const ok=data=>({data,error:null});
 const get=()=>workspace.load()||{data:structuredClone(seed),approved:[]};
 const inventory=s=>s.data.inventory||structuredClone(seedInventory);
 const materialize=inv=>inv.tools.map(record=>({...catalog.get(record.id),...record}));
 const pendingJournal=new Map(), seen=new Map();
 function store(snapshot,inv) {
  snapshot.data.inventory=inv;
  try { workspace.save(snapshot);return null; }
  catch { return fail('Der Browser konnte die fiktive Werkzeugbuchung nicht speichern.'); }
 }
 const number=(x,max=100000)=>Number.isSafeInteger(x)&&x>=0&&x<=max;
 function update(inv,patch,id,before,snapshot){
  const row=inv.tools.find(t=>t.id===id);
  if(!row||!before)return fail('Werkzeug nicht gefunden.');
  if(!patch||Array.isArray(patch)||typeof patch!=='object')return fail('Ungültige Werkzeugbuchung.');
  const fields=Object.keys(patch);
  const known=['stock','shelf','ordered','ordered_qty','is_borrowed','borrowed_to','borrowed_at'];
  if(!fields.length||fields.some(key=>!known.includes(key)))return fail('Werkzeug-Stammdaten sind in dieser Testfassung nicht schreibbar.');
  if(!canBook||(fields.some(key=>['shelf','ordered','ordered_qty'].includes(key))&&!canAdmin))
   return fail('Diese fiktive Rolle darf den Vorgang nicht buchen.');
  if(isPaused()&&fields.includes('stock'))return fail('Für Testbuchungen zuerst aus der Pause zurückmelden.');
  if(known.some(key=>before[key]!==row[key]))
   return fail('Das Werkzeug wurde inzwischen geändert. Bitte neu laden.');
  const next={...row,...patch};
  if(!number(next.stock)||!number(next.ordered_qty)||
     typeof next.ordered!=='boolean'||next.ordered!==(next.ordered_qty>0)||
     typeof next.is_borrowed!=='boolean'||
     (next.is_borrowed?(typeof next.borrowed_to!=='string'||!next.borrowed_to.trim()||next.borrowed_to.length>120||!Number.isFinite(Date.parse(next.borrowed_at))):
     (next.borrowed_to!==null||next.borrowed_at!==null)))return fail('Menge, Bestellung oder Ausleihe ungültig.');
  if(fields.includes('shelf')&&(!/^(?:[1-9]|1\d|2[0-6])[A-Y]$/.test(next.shelf)||inv.tools.some(x=>x.id!==id&&x.shelf===next.shelf)))
   return fail('Das Lagerfach ist ungültig oder bereits belegt.');
  const changes=fields.some(key=>row[key]!==next[key]),diff=next.stock-row.stock;
  if(!changes)return ok({...catalog.get(id),...row});
  const action=row.shelf!==next.shelf?`Werkzeug umgelagert ${row.shelf} -> ${next.shelf}`:
   next.is_borrowed&&!row.is_borrowed?'Werkzeug ausgeliehen':!next.is_borrowed&&row.is_borrowed?'Werkzeug zurück':
   diff<0?'Werkzeug entnommen':diff>0?'Werkzeug eingelagert':next.ordered?'Werkzeug als bestellt markiert':'Bestellung aufgehoben';
  const base=catalog.get(id),audit={id:'demo-journal-'+crypto.randomUUID(),tool_id:id,tool_t_number:base.t_number,tool_label:base.label,
   action,qty:Math.abs(diff),stock_before:row.stock,stock_after:next.stock,user_name:actor.name,created_at:new Date().toISOString()};
  if(inv.journal.length>=2000)return fail('Das fiktive Journal ist voll. Bitte vorher sichern und zurücksetzen.');
  inv.tools=inv.tools.map(t=>t.id===id?next:t);inv.journal.unshift(audit);
  const error=store(snapshot,inv);
  if(!error){pendingJournal.set(id,audit);seen.set(id,next);}
  return error||ok({...base,...next});
 }
 function insertJournal(inv,payload,snapshot){
  if(!canBook||!payload||typeof payload.action!=='string'||!payload.action.trim()||payload.action.length>250)
   return fail('Dieser Journaleintrag ist in der Testfassung nicht buchbar.');
  const record=inv.tools.find(t=>t.id===payload.tool_id),audit=pendingJournal.get(payload.tool_id);
  if(!record)return fail('Unbekanntes fiktives Werkzeug.');
  if(audit&&audit.stock_before===payload.stock_before&&audit.stock_after===payload.stock_after&&audit.qty===payload.qty){
   const existing=inv.journal.find(x=>x.id===audit.id);
   if(!existing)return fail('Diesen Journaleintrag gibt es nicht mehr.');
   existing.action=payload.action;
   const error=store(snapshot,inv);
   if(!error)pendingJournal.delete(payload.tool_id);
   return error||ok([existing]);
  }
  if(payload.qty!==0||payload.stock_before!==record.stock||payload.stock_after!==record.stock||inv.journal.length>=2000)
   return fail('Dem Eintrag fehlt eine passende fiktive Buchung.');
  const base=catalog.get(record.id),note={id:'demo-journal-'+crypto.randomUUID(),tool_id:record.id,tool_t_number:base.t_number,
   tool_label:base.label,action:payload.action,qty:0,stock_before:record.stock,stock_after:record.stock,user_name:actor.name,created_at:new Date().toISOString()};
  inv.journal.unshift(note);
  return store(snapshot,inv)||ok([note]);
 }
 return table=>{
  if(!['tools','tool_journal'].includes(table))return null;
  let mode='read',patch=null,filters=[],one=false,limit=Infinity,sort=null,done;
  const before=inventory(get());
  const query={
   select(){return this;},
   order(key,opts){sort=[key,opts?.ascending!==false];return this;},
   limit(n){limit=n;return this;},
   eq(key,value){filters.push([key,value]);return this;},
   single(){one=true;return this;},
   maybeSingle(){one=true;return this;},
   update(payload){mode='update';patch=payload;return this;},
   insert(payload){mode='insert';patch=payload;return this;},
   delete(){mode='delete';return this;},
   upsert(){mode='upsert';return this;},
   then(resolve,reject){
    if(!done)done=Promise.resolve().then(()=>{
     const s=get(),inv=inventory(s);
     if(mode==='read'){
      let result=(table==='tools'?materialize(inv):inv.journal.slice()).filter(r=>filters.every(([k,v])=>r[k]===v));
      if(sort)result.sort((a,b)=>String(a[sort[0]]??'').localeCompare(String(b[sort[0]]??''),undefined,{numeric:true})*(sort[1]?1:-1));
      result=result.slice(0,limit);
      if(table==='tools')for(const row of result)seen.set(row.id,row);
      return ok(one?result[0]??null:result);
     }
     if(mode==='insert'&&table==='tool_journal')return insertJournal(inv,patch,s);
     if(mode==='update'&&table==='tools'&&filters.length===1&&filters[0][0]==='id'){
      const id=filters[0][1],r=update(inv,patch,id,seen.get(id)||before.tools.find(t=>t.id===id),s);
      return r.error||one?r:ok([r.data]);
     }
     return fail('Dieser Vorgang ist in der fiktiven Werkzeug- und Lageransicht nicht angebunden.');
    });
    return done.then(resolve,reject);
   }
  };
  return query;
 };
}
module.exports={demoInventory};
