// الاتصال بالشيت عبر Apps Script. لا تُحفظ هنا أي بيانات حسابات.
window.APP = (() => {
  const KEY = 'dm-invoices-code', url = (window.APP_CONFIG || {}).API_URL, el = (i) => document.getElementById(i);
  const MSG = {
    unauthorized: 'رمز الدخول غير صحيح أو موقوف', forbidden: 'صلاحيتك مشاهدة فقط', dup_num: 'رقم الفاتورة مستخدم من قبل',
    conflict: 'تغيّرت الفاتورة من جهاز آخر. افتحها من القائمة وأعد التعديل', busy: 'الشيت مشغول الآن، حاول بعد لحظات',
    dup_book: 'هذا الكتاب مضاف من قبل', no_book: 'هذا الكتاب لم يعد موجودًا', stock_changed: 'تغيّر المخزون قبل الحفظ. راجع العدد الجديد ثم أعد المحاولة',
    too_big: 'الفاتورة أكبر من الحد المسموح', not_ready: 'الشيت غير مجهز بعد', bad_request: 'راجع البيانات المكتوبة', network: 'لا يوجد اتصال بالشيت، حاول مرة أخرى'
  };
  let code = '', state = null, seq = 0, applied = 0;
  const subs = [];
  try { code = localStorage.getItem(KEY) || ''; } catch {}
  const fail = (c) => Object.assign(new Error(MSG[c] || 'حدث خطأ، حاول مرة أخرى'), { code: c });
  async function call(action, body) {
    const n = ++seq, ac = new AbortController(), t = setTimeout(() => ac.abort(), 45000);
    let r;
    try {
      r = await (await fetch(url, { method: 'POST', headers: { 'Content-Type': 'text/plain;charset=utf-8' }, body: JSON.stringify({ action, code, ...body }), signal: ac.signal })).json();
    } catch { throw fail('network'); } finally { clearTimeout(t); }
    if (!r.ok) throw fail(r.error);
    if (n > applied) { applied = n; state = r; subs.forEach((f) => f()); }
    return r;
  }
  function login(msg) {
    const d = el('login');
    el('le').textContent = msg || '';
    if (!d.open) d.showModal();
    return new Promise((res) => {
      el('lf').onsubmit = async (e) => {
        e.preventDefault();
        code = el('lc').value.trim(); el('lb').disabled = true; el('le').textContent = 'جارٍ الدخول…';
        try {
          await call('list'); try { localStorage.setItem(KEY, code); } catch {}
          el('lc').value = ''; d.close(); res();
        } catch (x) { el('le').textContent = x.message; } finally { el('lb').disabled = false; }
      };
    });
  }
  const wait = (ms) => new Promise((r) => setTimeout(r, ms));
  async function open(note) {
    if (!url) { note('الصفحة غير مربوطة بالشيت بعد.'); return null; }
    el('login').addEventListener('cancel', (e) => e.preventDefault());
    if (!code) await login();
    while (!state) {
      try { await call('list'); } catch (x) {
        if (x.code === 'unauthorized') await login(x.message);
        else { note(x.message); await wait(12000); }
      }
    }
    note('');
    el('who').textContent = state.user.name + (state.user.role === 'محرر' ? '' : ' (مشاهدة فقط)');
    document.body.classList.toggle('ro', state.user.role !== 'محرر');
    let last = Date.now();
    const again = async () => {
      if (document.hidden || Date.now() - last < 20000) return;
      last = Date.now();
      try { await call('list'); note(''); } catch (x) { if (x.code === 'unauthorized') logout(); else note(x.message); }
    };
    setInterval(again, 60000); document.addEventListener('visibilitychange', again);
    return db;
  }
  function logout() { try { localStorage.removeItem(KEY); localStorage.removeItem('dm-draft'); } catch {} location.reload(); }
  const sub = (f) => { subs.push(f); if (state) setTimeout(f); };
  const inv = (id) => state.invoices.find((v) => v.id === id);
  const save = (v, rev, auto) => { const { rev: _, ...invoice } = v; return call('save', { invoice, rev, auto }); };
  const db = {
    invoices: (f) => sub(() => f(state.invoices)),
    prices: (f) => sub(() => f(state.prices || {})),
    add: (v, auto) => save(v, '', auto),
    change: (id, v, rev) => { const c = inv(id); if (!c) throw fail('conflict'); return save({ ...c, ...v, id }, rev || c.rev, false); },
    remove: (id) => { const c = inv(id); return call('delete', { id, rev: c && c.rev }); },
    setPrice: (p) => call('prices', p),
    books: (f) => sub(() => f(state.books || [])),
    book: (book, del) => call('book', { book, del }),
    pack: (o) => call('pack', o),
    stock: async (o) => { try { return await call('stock', o); } catch (x) { if (x.code === 'stock_changed') await call('list').catch(() => {}); throw x; } }
  };
  function download(name, blob) {
    const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = name; document.body.append(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(a.href), 60000);
  }
  return { open, logout, download };
})();
