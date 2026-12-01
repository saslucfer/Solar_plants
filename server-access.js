(() => {
  'use strict';
  const state={hosted:false,canEdit:false,csrfToken:'',authenticated:false,role:null,username:null};
  const web=['http:','https:'].includes(location.protocol);
  let button,dialog,summary,downloadSection,error;
  const element=(tag,text)=>{const node=document.createElement(tag);if(text)node.textContent=text;return node;};
  const headers=()=>({'Content-Type':'application/json',...(state.csrfToken?{'X-CSRF-Token':state.csrfToken}:{})});
  function apply(value){
    const changed=state.hosted!==value.hosted||state.canEdit!==value.canEdit||state.authenticated!==value.authenticated;
    Object.assign(state,value);
    if(button){
      button.hidden=!state.hosted;
      button.textContent=state.role==='admin'?'حساب مدیر':'حساب کاربر';
      summary.textContent=`${state.username||''} · ${state.role==='admin'?'مدیر سامانه؛ دسترسی به مشاهده و ویرایش اطلاعات':'کاربر؛ دسترسی به مشاهدهٔ اطلاعات و دریافت گزارش‌ها'}`;
      downloadSection.hidden=!state.canEdit;
    }
    if(changed)window.dispatchEvent(new Event('atlas-access-change'));
  }
  function buildDialog(){
    if(button)return;
    button=element('button');button.type='button';button.className='outline-button server-access-button';button.hidden=true;
    (document.querySelector('.topbar-meta, .topbar-right')||document.querySelector('.topbar')).append(button);
    dialog=element('dialog');dialog.className='server-access-dialog';dialog.setAttribute('aria-labelledby','server-access-title');
    const head=element('div');head.className='server-access-head';
    const title=element('h2','حساب کاربری');title.id='server-access-title';
    const close=element('button','بستن');close.type='button';close.className='text-button';close.addEventListener('click',()=>dialog.close());head.append(title,close);
    summary=element('p');summary.className='account-summary';
    downloadSection=element('div');downloadSection.hidden=true;
    const workbookLabel=element('label','دریافت اکسل به‌روز نیروگاه');const select=element('select');
    (window.MDL_DATA?.plants||[]).forEach(plant=>select.append(new Option(plant.name,plant.id)));workbookLabel.append(select);
    const download=element('button','دریافت فایل اکسل');download.type='button';download.className='outline-button';
    download.addEventListener('click',()=>{if(!select.value)return;const link=element('a');link.href=`/api/workbooks/${encodeURIComponent(select.value)}`;link.download='';document.body.append(link);link.click();link.remove();});
    downloadSection.append(workbookLabel,download);
    const logout=element('button','خروج و تغییر حساب');logout.type='button';logout.className='text-button';logout.dataset.logout='';
    error=element('p');error.className='server-access-feedback';error.setAttribute('role','status');
    logout.addEventListener('click',async()=>{
      logout.disabled=true;
      try{const response=await fetch('/api/session',{method:'DELETE',headers:headers()});const result=await response.json();if(!response.ok)throw new Error(result.error);apply(result);location.replace('/login');}
      catch(failure){error.textContent=failure.message;logout.disabled=false;}
    });
    dialog.append(head,summary,downloadSection,logout,error);document.body.append(dialog);
    button.addEventListener('click',()=>{error.textContent='';dialog.showModal();});
  }
  async function refresh(){
    if(!web){apply({hosted:false,canEdit:true});return;}
    try{
      const response=await fetch('/api/session',{cache:'no-store'});
      if(response.status===404){apply({hosted:false,canEdit:true});return;}
      if(!response.ok)throw new Error();
      const value=await response.json();if(value.hosted!==true)throw new Error();
      if(value.loginRequired&&!value.authenticated){apply(value);location.replace('/login');return;}
      buildDialog();apply(value);
    }catch{apply({hosted:true,canEdit:false});}
  }
  window.ATLAS_ACCESS={get hosted(){return state.hosted;},get canEdit(){return state.canEdit;},get role(){return state.role;},get username(){return state.username;},headers,refresh,ready:null};
  window.ATLAS_ACCESS.ready=refresh();
  if(web){window.addEventListener('focus',refresh);window.addEventListener('pageshow',event=>{if(event.persisted)refresh();});setInterval(refresh,60000);}
})();
