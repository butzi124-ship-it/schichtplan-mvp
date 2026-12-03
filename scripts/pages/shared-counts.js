'use strict';
// Bridge the existing one-piece counter to the public synthetic workspace.
function sharedDemoCounts(client, workspace, seed, rows, actor, selectedRole, isPaused) {
 const denied=message=>({data:null,error:{code:'FABOS_DEMO',message}});
 return (table)=>{
  const query=client.from(table);
  if(table!=='production_station_counts')return query;
  query.update=patch=>({
   async eq(column,id){
    const row=rows.production_station_counts.find(count=>count.id===id);
    if(column!=='id'||!row||!Number.isSafeInteger(patch.good_qty)||Math.abs(patch.good_qty-row.good_qty)!==1)
     return denied('Kein eindeutiger fiktiver Stückzähler.');
    if(isPaused())return denied('Für Testbuchungen zuerst aus der Pause zurückmelden.');
    const snapshot=workspace.load()||{data:structuredClone(seed),approved:[]};
    const op=snapshot.data.operations.find(o=>o.id===row.station_id);
    const order=snapshot.data.orders.find(o=>o.id===row.order_id);
    const manager=snapshot.data.employees.find(e=>e.id===actor.uid);
    const managed=snapshot.data.departments.some(d=>d.id===op?.department_id&&d.leader_employee_id===manager?.id);
    if(!op||!order||op.order_id!==order.id||op.state!=='running'||
     (selectedRole!=='master'&&(actor.role!=='department_admin'||!managed||op.department_id!==manager?.department_id)))
     return denied('Arbeitsgang nicht offen oder nicht im eigenen Bereich.');
    if(op.good_qty!==row.good_qty)return denied('Stückzahl hat sich geändert. Seite neu laden.');
    if(patch.good_qty<0||patch.good_qty>order.ba_quantity)return denied('Menge liegt außerhalb des fiktiven Auftrags.');
    op.good_qty=patch.good_qty;
    try{workspace.save(snapshot);}catch{return denied('Fiktiver Stand konnte nicht gespeichert werden.');}
    Object.assign(row,patch);
    return {data:[row],error:null};
   }
  });
  return query;
 };
}
module.exports={sharedDemoCounts};
