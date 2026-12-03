'use strict';
// Personal status in the public, synthetic preview only. No time booking or backend session.
(function attachDemoPause(root){
 const prefix='fabos-demo-pause:';
 function mount(header,actor,onChange=()=>{}){
  if(!header||!actor)return {isPaused:()=>false};
  const key=prefix+actor;
  const button=header.ownerDocument.createElement('button');
  button.type='button';
  button.className='fab-personal-pause';
  button.innerHTML='<svg width="24" height="24" viewBox="0 0 24 24" fill="currentColor" aria-hidden="true"><path class="fab-pause-bars" d="M7 5h4v14H7zM13 5h4v14h-4z"/><path class="fab-resume-triangle" d="M8 5v14l11-7z"/></svg>';
  let paused=false;
  try{paused=root.sessionStorage.getItem(key)==='1';}catch{}
  function update(){
   const label=paused?'Aus Pause zurückmelden':'Zur Pause abmelden';
   button.setAttribute('aria-label',label);
   button.dataset.paused=String(paused);
   button.title=label+' (Simulation)';
  }
  update();
  button.addEventListener('click',()=>{
   paused=!paused;
   try{if(paused)root.sessionStorage.setItem(key,'1');else root.sessionStorage.removeItem(key);}catch{}
   update();
   onChange(paused);
  });
  header.append(button);
  return {isPaused:()=>paused};
 }
 root.FabosDemoPause={mount};
})(window);
