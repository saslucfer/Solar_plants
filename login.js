(() => {
  'use strict';
  const form=document.getElementById('login-form'), feedback=document.getElementById('login-feedback');
  const submit=document.getElementById('login-submit'), label=document.getElementById('submit-label');
  const password=document.getElementById('password'), username=document.getElementById('username');
  const toggle=document.getElementById('password-toggle');
  let csrf='', busy=false;
  function message(text,error=false){feedback.textContent=text;feedback.dataset.error=String(error);}
  function loading(value){busy=value;submit.disabled=value;form.setAttribute('aria-busy',String(value));submit.querySelector('.spinner').hidden=!value;label.textContent=value?'در حال ورود…':'ورود به داشبورد';}
  async function session(){
    const response=await fetch('/api/session',{cache:'no-store'});
    const result=await response.json();
    if(!response.ok) throw new Error(result.error||'اتصال به سامانه برقرار نشد. دوباره تلاش کنید.');
    if(result.authenticated){location.replace('/');return false;}
    csrf=result.csrfToken;
    if(!csrf) throw new Error('آماده‌سازی ورود انجام نشد. صفحه را تازه‌سازی کنید.');
    return true;
  }
  toggle.addEventListener('click',()=>{
    const visible=password.type==='password';password.type=visible?'text':'password';
    toggle.setAttribute('aria-pressed',String(visible));toggle.setAttribute('aria-label',visible?'پنهان کردن رمز عبور':'نمایش رمز عبور');
  });
  form.querySelectorAll('input[name=role]').forEach(input=>input.addEventListener('change',()=>{
    document.getElementById('role-description').textContent=input.value==='admin'?'مدیریت وضعیت مدارک، تاریخ‌ها و یادداشت‌های پروژه‌ها':'مشاهدهٔ وضعیت مدارک، یادداشت‌ها و دریافت گزارش‌ها';
    password.value='';message('');
  }));
  form.addEventListener('submit',async event=>{
    event.preventDefault();if(busy)return;loading(true);message('');
    try{
      if(!csrf && !await session())return;
      const response=await fetch('/api/session',{method:'POST',headers:{'Content-Type':'application/json','X-CSRF-Token':csrf},body:JSON.stringify({username:username.value.trim(),password:password.value,role:new FormData(form).get('role')})});
      const result=await response.json();
      if(!response.ok){
        if(response.status===403){csrf='';await session();}
        throw new Error(result.error||'ورود انجام نشد. دوباره تلاش کنید.');
      }
      if(!result.authenticated)throw new Error('ورود تأیید نشد. دوباره تلاش کنید.');
      password.value='';location.replace('/');
    }catch(error){message(error.message||'اتصال به سامانه برقرار نشد. دوباره تلاش کنید.',true);}
    finally{loading(false);}
  });
  session().then(ready=>{if(ready)message('');}).catch(error=>message(error.message,true)).finally(()=>{submit.disabled=false;});
  window.addEventListener('pageshow',event=>{if(event.persisted){password.value='';session().catch(()=>location.reload());}});
})();
