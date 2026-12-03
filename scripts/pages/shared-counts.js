'use strict';
// Adapt the existing one-piece counter, 6M dialog and protocol to the shared fixture.
function sharedDemoCounts(client, rows, counts){
 const denied=message=>({data:null,error:{code:'FABOS_DEMO',message}});
 const receipts=new Map();
 return (table)=>{
  if(table==='production_station_events'){
   return {
    select(){return this;},
    order(){return this;},
    then(resolve,reject){return Promise.resolve({data:counts.listed(),error:null}).then(resolve,reject);},
    async insert(events){
     const e=events?.[0],stored=receipts.get(e?.station_id);
     if(events?.length!==1||!stored||e.qty!==stored.qty||e.order_id!==stored.order_id||
        e.order_employee_id!==stored.order_employee_id||e.event_type!==stored.event_type)
      return denied('Kein gespeicherter Testvorgang für diesen Protokolleintrag.');
     receipts.delete(e.station_id);
     return {data:[stored],error:null};
    },
   };
  }
  const query=client.from(table);
  if(table!=='production_station_counts')return query;
  query.update=patch=>({
   async eq(column,id){
    const row=rows.production_station_counts.find(count=>count.id===id);
    if(column!=='id'||!row||!Number.isSafeInteger(patch.good_qty)||Math.abs(patch.good_qty-row.good_qty)!==1)
     return denied('Kein eindeutiger fiktiver Stückzähler.');
    const res=counts.book({operation:row.station_id,kind:'good',delta:patch.good_qty-row.good_qty,expected:row.good_qty});
    if(res.error)return res;
    receipts.set(row.station_id,res.data.event);
    Object.assign(row,patch);
    return {data:[row],error:null};
   }
  });
  query.insert=async()=>denied('Fiktive Zähler müssen einem vorbereiteten OP zugeordnet sein.');
  return query;
 };
}
module.exports={sharedDemoCounts};
