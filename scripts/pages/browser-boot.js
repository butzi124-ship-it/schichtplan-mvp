// Bootstrap the isolated GitHub Pages edition with browser-local test data.
(async()=>{
 const params=new URLSearchParams(location.search);
 const requestedRole=['master','admin','lead','employee'].includes(params.get('role'))?params.get('role'):'admin';
 const destination=new URLSearchParams({role:requestedRole});
 for(const field of ['department','employee'])if(params.has(field))destination.set(field,params.get(field));
 const a=window.__PREVIEW_ACTOR;
 if(!a)throw Error('Keine Testrolle vorhanden');
 const login=document.getElementById('loginBox');
 if(login){login.hidden=true;login.classList.add('hidden');}
 try{
  currentSupabaseUser={id:a.uid};
  currentUser={name:a.name,role:a.role};
  await bootSupabase();
  currentEmployeeRecord=(state.employeesList||[]).find(x=>x.auth_user_id===a.uid&&x.is_active!==false)||null;
  if(!currentEmployeeRecord)throw Error('Der Benutzer konnte nicht zugeordnet werden.');
  if(state.departments.length!==8||state.employeesList.length!==window.__FABOS_PAGES_EXPECTED.employees||state.productionMachines.length!==48||state.productionOrders.length!==window.__FABOS_PAGES_EXPECTED.orders)throw Error('Die Fertigungsdaten wurden nicht vollständig geladen.');
  await loadToolPageData();
  if(!state.tools||state.tools.length!==20)throw Error('Die Werkzeugdaten wurden nicht vollständig geladen.');
  state.ui=state.ui||{};
  state.ui.supabaseReady=true;
  state.ui.toolsInitialLoaded=true;
  currentTab='produktion';
  state.productionSubTab='machines';
  render();
  const header=document.querySelector('.h-app-header');
  if(header){
   const link=document.createElement('a');
   link.href='./fertigung.html?'+destination;
   link.textContent='Maschinenbelegung & OP-Plan';
   link.className='px-3 py-2 rounded bg-blue-700 text-white font-semibold';
   header.appendChild(link);
   if(requestedRole==='lead'){
    const approval=document.createElement('a');
    approval.href='./fertigung.html?'+destination+'#freigaben';
    approval.textContent='Freigabebereich'+(params.has('department')?'':' Fräserei');
    approval.className='px-3 py-2 rounded bg-emerald-700 text-white font-semibold';
    header.appendChild(approval);
   }
  }
  window.FabosDemoPause.mount(header,a.role==='admin'?'admin':a.uid,async paused=>{
   if(paused){
    const res=await supabaseClient.rpc('setup_time_command',{p_action:'pause',p_request_id:crypto.randomUUID()});
    if(res.error)alert('Rüstzeit konnte nicht pausiert werden. Bitte im Modul prüfen.');
   }
   await setupTimes.refresh();
  });
  // There is no backend session; finish any personal intervals before returning to role choice.
  if(typeof window.logout==='function')window.logout=async()=>{
   await supabaseClient.rpc('setup_time_command',{p_action:'logout',p_request_id:crypto.randomUUID()});
   location.href='./index.html';
  };
  window.__FABOS_PAGES_READY=true;
 }catch(e){
  console.error('FABOS initialization error',e);
  const view=document.getElementById('view');
  if(view)view.textContent='Die Anwendung konnte nicht geladen werden. Bitte Seite neu laden.';
  window.__FABOS_PAGES_ERROR=String(e&&e.message||e);
 }
})();
