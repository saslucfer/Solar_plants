(() => {
  'use strict';
  const state = { hosted: false, canEdit: false, csrfToken: '', authenticated: false };
  const web = ['http:', 'https:'].includes(location.protocol);
  let button, dialog, error, loginForm, account;
  const element = (tag, text) => { const node = document.createElement(tag); if (text) node.textContent = text; return node; };
  const headers = () => ({ 'Content-Type': 'application/json', ...(state.csrfToken ? { 'X-CSRF-Token': state.csrfToken } : {}) });
  function apply(value) {
    const changed = state.hosted !== value.hosted || state.canEdit !== value.canEdit;
    Object.assign(state, value);
    if (button) {
      button.hidden = !state.hosted;
      button.textContent = state.authenticated ? 'حساب مدیر' : 'ورود مدیر';
      loginForm.hidden = state.authenticated; account.hidden = !state.authenticated;
    }
    if (changed) window.dispatchEvent(new Event('atlas-access-change'));
  }
  function buildDialog() {
    if (button) return;
    button = element('button'); button.type = 'button'; button.className = 'outline-button server-access-button'; button.hidden = true;
    (document.querySelector('.topbar-meta, .topbar-right') || document.querySelector('.topbar')).append(button);
    dialog = element('dialog'); dialog.className = 'server-access-dialog'; dialog.setAttribute('aria-labelledby', 'server-access-title');
    const head = element('div'); head.className = 'server-access-head';
    const title = element('h2', 'دسترسی مدیر'); title.id = 'server-access-title';
    const close = element('button', 'بستن'); close.type = 'button'; close.className = 'text-button'; close.addEventListener('click', () => dialog.close()); head.append(title, close);
    loginForm = element('form');
    const explanation = element('p', 'مشاهدهٔ اطلاعات و دریافت گزارش برای همه آزاد است. برای تغییر وضعیت مدارک یا ثبت توضیحات، وارد شوید.');
    const label = element('label', 'رمز مدیر'); const password = element('input'); password.type = 'password'; password.name = 'password'; password.required = true; password.autocomplete = 'current-password'; password.maxLength = 1000; label.append(password);
    const submit = element('button', 'ورود'); submit.type = 'submit'; submit.className = 'primary-button';
    loginForm.append(explanation, label, submit);
    error = element('p'); error.className = 'server-access-feedback'; error.setAttribute('role', 'status');
    account = element('div'); account.hidden = true;
    account.append(element('p', 'شما به‌عنوان مدیر وارد شده‌اید و می‌توانید اطلاعات را ویرایش کنید.'));
    const workbookLabel = element('label', 'دریافت اکسل به‌روز نیروگاه');
    const select = element('select');
    (window.MDL_DATA?.plants || []).forEach(plant => select.append(new Option(plant.name, plant.id))); workbookLabel.append(select);
    const download = element('button', 'دریافت فایل اکسل'); download.type = 'button'; download.className = 'outline-button';
    download.addEventListener('click', () => {
      if (!select.value) return;
      const link = element('a'); link.href = `/api/workbooks/${encodeURIComponent(select.value)}`; link.download = ''; document.body.append(link); link.click(); link.remove();
    });
    const logout = element('button', 'خروج از حساب مدیر'); logout.type = 'button'; logout.className = 'text-button';
    logout.addEventListener('click', async () => {
      try {
        const response = await fetch('/api/session', { method: 'DELETE', headers: headers() }); const result = await response.json();
        if (!response.ok) throw new Error(result.error);
        apply(result); dialog.close();
      } catch (failure) { error.textContent = failure.message; }
    });
    account.append(workbookLabel, download, logout);
    dialog.append(head, loginForm, account, error); document.body.append(dialog);
    button.addEventListener('click', () => { error.textContent = ''; dialog.showModal(); if (!state.authenticated) password.focus(); });
    dialog.addEventListener('close', () => { password.value = ''; });
    loginForm.addEventListener('submit', async event => {
      event.preventDefault(); submit.disabled = true; error.textContent = 'در حال بررسی…';
      try {
        const response = await fetch('/api/session', { method: 'POST', headers: headers(), body: JSON.stringify({ password: password.value }) });
        const result = await response.json();
        if (!response.ok) throw new Error(result.error || 'ورود انجام نشد.');
        apply(result); password.value = ''; dialog.close();
      } catch (failure) { error.textContent = failure.message; }
      finally { submit.disabled = false; }
    });
  }
  async function refresh() {
    if (!web) { apply({ hosted: false, canEdit: true }); return; }
    try {
      const response = await fetch('/api/session', { cache: 'no-store' });
      if (response.status === 404) { apply({ hosted: false, canEdit: true }); return; }
      if (!response.ok) throw new Error();
      const value = await response.json();
      if (value.hosted !== true) throw new Error();
      buildDialog(); apply(value);
    } catch { apply({ hosted: true, canEdit: false }); }
  }
  window.ATLAS_ACCESS = { get hosted() { return state.hosted; }, get canEdit() { return state.canEdit; }, headers, refresh, ready: null };
  window.ATLAS_ACCESS.ready = refresh();
  if (web) { window.addEventListener('focus', refresh); setInterval(refresh, 60000); }
})();
