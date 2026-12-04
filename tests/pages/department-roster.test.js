'use strict';
const test=require('node:test');
const assert=require('node:assert/strict');
const roster=require('../../scripts/pages/demo-shift-planning');
const {makeDemoData}=require('../../scripts/preview/fabos-demo-data');

test('each department gets balanced rotating crews and its lead gets untimed normal shifts',()=>{
 const data=makeDemoData(), totals={early:0,late:0,night:0};
 for(const d of data.departments){
  const first=roster.propose(data,d.id,'2026-12-07');
  assert.equal(new Set(first.map(x=>x.date+':'+x.employee_id)).size,first.length);
  const monday=first.filter(x=>x.date==='2026-12-07');
  const counts=['early','late','night'].map(k=>monday.filter(x=>x.shift_key===k).length);
  assert(Math.max(...counts)-Math.min(...counts)<=1);
  assert.equal(first.filter(x=>x.employee_id===d.leader_employee_id&&x.shift_key==='day').length,5);
  for(const s of monday.filter(x=>x.shift_key!=='day')){
   totals[s.shift_key]++;
   const next=roster.propose(data,d.id,'2026-12-14').find(x=>x.date==='2026-12-14'&&x.employee_id===s.employee_id);
   assert.notEqual(s.shift_key,next.shift_key);
  }
  assert.deepEqual(first.filter(x=>x.date==='2026-12-06').map(x=>x.employee_id),
   monday.filter(x=>x.shift_key==='night').map(x=>x.employee_id));
  assert.equal(first.filter(x=>x.date==='2026-12-11'&&x.shift_key==='night').length,0);
  assert.equal(first.filter(x=>x.date==='2026-12-12').length,0);
 }
 assert.deepEqual(totals,{early:14,late:14,night:14});
});
test('date-specific labels keep overnight times and separate machine 50 windows',()=>{
 assert.equal(roster.label('early','2026-12-07'),'Frühschicht · 05:00–13:30');
 assert.equal(roster.label('late','2026-12-07'),'Spätschicht · 13:30–22:00');
 assert.equal(roster.label('night','2026-12-06'),'Nachtschicht · 22:00–05:00');
 assert.equal(roster.label('night','2026-12-07'),'Nachtschicht · 21:30–05:00');
 assert.equal(roster.label('day','2026-12-07'),'Normalschicht');
 assert.deepEqual(roster.hours.m50_early.slice(1),['05:00','13:30']);
 assert.deepEqual(roster.hours.m50_late.slice(1),['17:00','01:30']);
 assert.equal(roster.valid('m50_early','2026-12-07'),false);
});
test('optional Friday night, Saturday morning and machine 50 are manual only',()=>{
 assert(roster.manual('night','2026-12-11','DR'));
 assert(roster.manual('early','2026-12-12','FR'));
 assert(!roster.manual('late','2026-12-12','FR'));
 assert(roster.manual('m50_early','2026-12-12','FR'));
 assert(roster.manual('m50_late','2026-12-11','FR'));
 assert(!roster.manual('m50_late','2026-12-12','FR'));
 assert(!roster.manual('m50_early','2026-12-07','DR'));
});
