'use strict';
// Fictional learning and theory-only exercises in the existing UI. Nothing here certifies workplace instruction.
function demoLearning(workspace,seed,actor,role){
 const catalog=[
  {id:'demo-learn-01',kind:'learning',domain:'quality',difficulty:1,source:'FABOS-Testfrage (fiktiv)',
   prompt:'Welche Angaben gehören zur fiktiven Qualitätsmeldung?',options:[{id:'a',label:'Der betroffene Arbeitsgang'},{id:'b',label:'Ein privates Passwort'},{id:'c',label:'Die beobachtete Abweichung'}],correct:['a','c'],
   explanation:'Arbeitsgang und beobachtete Abweichung gehören in die fiktive Qualitätsmeldung.'},
  {id:'demo-learn-02',kind:'learning',domain:'quality',difficulty:1,source:'FABOS-Testfrage (fiktiv)',
   prompt:'Wo bleibt die fiktive 6M-Ursache sichtbar?',options:[{id:'a',label:'Im Produktionsprotokoll'},{id:'b',label:'Nur im Artikelstamm'},{id:'c',label:'Nur im Anmeldefenster'}],correct:['a'],
   explanation:'Die fiktive 6M-Ursache bleibt im Produktionsprotokoll sichtbar.'},
  {id:'demo-theory-01',kind:'safety',domain:'quality',difficulty:1,source:'FABOS-Testfrage (fiktiv)',
   resource:'Fiktive Unterweisung: Nachweis im Testsystem',prompt:'Ersetzt ein bestandener Test die praktische Unterweisung?',options:[{id:'a',label:'Nein, ein Test ist kein Nachweis der praktischen Unterweisung'},{id:'b',label:'Ja, der Test genügt'}],correct:['a'],
   explanation:'Der Klicktest ist keine Unterweisung und keine Tätigkeitsfreigabe.'},
 ];
 const ok=data=>({data,error:null});
 const fail=(code,message)=>({data:null,error:{code,message}});
 const sum=(xs,key)=>xs.reduce((n,x)=>n+(x[key]||0),0);
 const fresh=()=>({profiles:[],instructions:[],requests:[],disabled_departments:[]});
 const defaultProfile=id=>({id,visible:false,enabled:true,offered:0,completed:0,deferrals:0,history:[],unit:null});
 const idOk=id=>typeof id==='string'&&/^[a-f0-9-]{36}$/i.test(id);
 return async(name,args={})=>{
  if(!['learning_view','learning_command','learning_admin_view'].includes(name))return null;
  const snapshot=workspace.load()||{data:structuredClone(seed),approved:[]},d=snapshot.data;
  const l=d.learning_demo||fresh(),person=d.employees.find(e=>e.id===actor.uid&&e.is_active!==false);
  const scope=d.departments.filter(dep=>role==='master'||(role==='lead'&&dep.leader_employee_id===actor.uid));
  const game=Boolean(person&&['employee','lead'].includes(role)),now=new Date(),stamp=now.toISOString();
  const p=l.profiles.find(e=>e.id===actor.uid)||defaultProfile(actor.uid),qOf=id=>catalog.find(q=>q.id===id);
  const manage=dept=>scope.some(x=>x.id===dept);
  const enabled=(p,e)=>p.enabled&&!l.disabled_departments.includes(e?.department_id);
  const publicQuestion=q=>({prompt:q.prompt,options:q.options,source:q.source,resource:q.resource,difficulty:q.difficulty,domain:q.domain});
  const view=()=>{
   const q=p.unit&&qOf(p.unit.question_id);
   const instructions=l.instructions.filter(a=>a.employee_id===actor.uid).map(a=>({...a,...publicQuestion(qOf(a.question_id))}));
   const board=game?l.profiles.filter(other=>other.visible).map(other=>({other,e:d.employees.find(e=>e.id===other.id&&e.is_active!==false)}))
    .filter(({other,e})=>e?.department_id===person.department_id&&enabled(other,e)).map(({other,e})=>({
     name:e.display_name,points:sum(other.history,'competence'),level:1+Math.floor(sum(other.history,'experience')/100),badges:{},
    })).sort((a,b)=>b.points-a.points||a.name.localeCompare(b.name)):[];
   const competence=sum(p.history,'competence');
   return {user_id:actor.uid,installed:true,game_ready:game,safety_ready:true,enabled:game&&enabled(p,person),visible:p.visible,learner:false,
    provisional:true,competence,participation:sum(p.history,'participation'),experience:sum(p.history,'experience'),
    level:1+Math.floor(sum(p.history,'experience')/100),answered_count:p.completed,learned_count:new Set(p.history.filter(h=>h.details.correct).map(h=>h.details.question)).size,
    review_count:0,badges:[{code:'quality',label:'Qualität',motif:'caliper',stage:0,points:competence}],badge_history:[],
    next_offer:stamp,unit:q&&enabled(p,person)?{...p.unit,...publicQuestion(q),repeat:false}:null,history:p.history,
    leaderboard:board,instructions,departments:scope.map(({id,name})=>({id,name})),author_departments:[]};
  };
  if(name==='learning_view')return ok(view());
  if(name==='learning_admin_view'){
   if(!manage(args.p_department))return fail('42501','Nur die zuständige Demo-Leitung kann zuweisen.');
   const people=d.employees.filter(e=>e.department_id===args.p_department&&e.role==='employee'&&e.is_active!==false);
   return ok({people:people.map(e=>{
    const f=l.profiles.find(p=>p.id===e.id)||defaultProfile(e.id);
    return {id:e.id,name:e.display_name,learner:false,enabled:enabled(f,e),offered:f.offered,answered:f.completed,
     deferrals:f.deferrals,participation:sum(f.history,'participation'),last_participation:f.history.find(h=>h.kind==='answered')?.created_at,support_topics:[]};
   }),questions:catalog.filter(q=>q.kind==='safety').map(q=>({id:q.id,prompt:q.prompt,kind:q.kind,released:true,disabled:false})),
   instructions:l.instructions.filter(a=>a.department_id===args.p_department&&people.some(e=>e.id===a.employee_id))});
  }
  const action=args.p_action,b=args.p_body||{},request=args.p_request;
  if(!idOk(request))return fail('22023','Ungültiger Testvorgang.');
  const signature=JSON.stringify([actor.uid,action,b]);
  if(signature.length>900)return fail('22023','Testvorgang ist zu umfangreich.');
  const seen=l.requests.find(x=>x.id===request);
  if(seen)return seen.signature===signature?ok(view()):fail('40001','Vorgang wurde bereits anders verwendet.');
  if(l.requests.length>=2500)return fail('22023','Testverlauf voll, bitte sichern und zurücksetzen.');
  let touch=false;
  const answer=(q,v)=>Array.isArray(v)&&v.length>0&&new Set(v).size===v.length&&v.every(x=>q.options.some(o=>o.id===x))?
   v.length===q.correct.length&&q.correct.every(x=>v.includes(x)):null;
  if(['offer','answer','defer','visibility'].includes(action)){
   if(!game||(action!=='visibility'&&!enabled(p,person)))return fail('42501','Für diese Rolle ist das Lernspiel nicht aktiv.');
   if(action==='visibility'){
    if(typeof b.visible!=='boolean')return fail('22023','Sichtbarkeit fehlt.');
    p.visible=b.visible;touch=true;
   } else if(action==='offer'){
    if(p.unit)return ok(view());
    if(p.history.length>=80)return fail('22023','Persönlicher Testverlauf voll.');
    p.unit={id:crypto.randomUUID(),question_id:catalog[p.completed%2].id,available_at:stamp,deferrals:0};
    p.offered++;touch=true;
   }else{
    const u=p.unit,q=u&&qOf(u.question_id);
    if(!u||b.unit!==u.id||Date.parse(u.available_at)>now.getTime())return fail('40001','Keine aktuell verfügbare eigene Lernfrage.');
    if(p.history.length>=80)return fail('22023','Persönlicher Testverlauf voll.');
    if(action==='defer'){
     if(!['30m','today'].includes(b.until))return fail('22023','Nur 30 Minuten oder später heute sind verfügbar.');
     u.deferrals++;p.deferrals++;
     u.available_at=new Date(now.getTime()+(b.until==='30m'?30:180)*60000).toISOString();
     p.history.unshift({kind:'deferred',created_at:stamp,competence:0,participation:0,experience:0,details:{}});
    }else{
     const correct=answer(q,b.answers);
     if(correct===null)return fail('22023','Bitte gültige Antworten auswählen.');
     p.history.unshift({kind:'answered',created_at:stamp,competence:correct?5:0,participation:1,experience:correct?5:0,
      details:{correct,explanation:q.explanation,source:q.source,question:q.id}});
     p.completed++;p.unit=null;
    }
    touch=true;
   }
  } else if(action==='instruction_answer'){
   const a=l.instructions.find(x=>x.id===b.assignment&&x.employee_id===actor.uid&&x.department_id===person?.department_id);
   if(!a||a.theory_passed_at)return fail('40001','Keine offene eigene fiktive Theorieübung.');
   const q=qOf(a.question_id),passed=answer(q,b.answers);
   if(passed===null)return fail('22023','Bitte gültige Theorieantwort auswählen.');
   a.last_theory={passed,explanation:q.explanation};
   if(passed)a.theory_passed_at=stamp;else a.failures++;
  } else if(['department_enabled','person_enabled','instruction_assign'].includes(action)){
   if(!manage(b.department))return fail('42501','Nur die zuständige Test-Leitung kann diesen Vorgang ausführen.');
   if(action==='department_enabled'){
    if(typeof b.enabled!=='boolean')return fail('22023','Auswahl fehlt.');
    l.disabled_departments=l.disabled_departments.filter(id=>id!==b.department);
    if(!b.enabled)l.disabled_departments.push(b.department);
   } else {
    const target=d.employees.find(e=>e.id===b.person&&e.department_id===b.department&&e.role==='employee'&&e.is_active!==false);
    if(!target)return fail('42501','Diese Person gehört nicht in deine Abteilung.');
    if(action==='person_enabled'){
     if(typeof b.enabled!=='boolean')return fail('22023','Auswahl fehlt.');
     const f=l.profiles.find(e=>e.id===target.id)||defaultProfile(target.id);f.enabled=b.enabled;
     l.profiles=l.profiles.filter(e=>e.id!==target.id).concat(f);
    }else{
     if(b.question!=='demo-theory-01'||typeof b.reason!=='string'||!b.reason.trim()||b.reason.length>500||
        l.instructions.length>=300||l.instructions.some(a=>a.employee_id===target.id&&a.question_id===b.question&&!a.theory_passed_at))
      return fail('22023','Keine gültige oder bereits offene Theorieübung.');
     l.instructions.push({id:crypto.randomUUID(),employee_id:target.id,department_id:b.department,question_id:b.question,reason:b.reason.trim(),
      due_at:new Date(now.getTime()+7*86400000).toISOString(),failures:0,theory_passed_at:null,last_theory:null,confirmed_at:null});
    }
   }
  } else return fail('42501','Diese Funktion ist in der fiktiven Testfassung nicht angebunden.');
  if(touch)l.profiles=l.profiles.filter(x=>x.id!==p.id).concat(p);
  l.requests.push({id:request,signature});snapshot.data.learning_demo=l;
  try { workspace.save(snapshot); }
  catch { return fail('FABOS_DEMO','Lernstand konnte nicht im Browser gespeichert werden.'); }
  return ok(view());
 };
}
module.exports={demoLearning};
