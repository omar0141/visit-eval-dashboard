/* GLC visit evaluation dashboard: reads visit_evaluations from Supabase after
 * an email/password sign-in, filters in the browser, exports to Excel.
 * All filtering lives in the grid's column headers; the overview follows it. */
(() => {
  'use strict';

  // Same sections and options as lib/form_def.dart (order matters for export).
  const SECTIONS = [
    { key: 'needs_maintenance', cls: 's-maint', title: 'ما يحتاج إلى صيانة', short: 'صيانة', options: ['لافتة', 'كهرباء استاند', 'طاولة', 'باك دروب', 'كاونتر', 'سي ثرو', 'بوسترات', 'كراسي', 'اضاءة لافتة', 'استاند'] },
    { key: 'needs_cleaning', cls: 's-clean', title: 'ما يحتاج إلى تنضيف', short: 'تنضيف', options: ['لافتة', 'واجهة زجاجية', 'الزي', 'وعاء الزرع', 'المركز (النظافة العامة)'] },
    { key: 'missing_items', cls: 's-missing', title: 'المفقود', short: 'مفقود', options: ['لوجو لافتة أو ستاند', 'الزي', 'كتالوجات', 'عينات', 'بوستر'] },
    { key: 'product_display', cls: 's-display', title: 'عرض المنتجات', short: 'عرض المنتجات', options: ['دهانات GLC', 'دهانات شركة منافسة', 'بالواجهة', 'أمام الاستندات', 'منتجات تكميلية أمام الاستاند'] },
    { key: 'tinting_machine', cls: 's-machine', title: 'ماكينة التلوين', short: 'ماكينة التلوين', options: ['درجات الالوان مختلفة', 'عطل بالسيستم', 'لا تتم الصيانة الدورية', 'ليست نظيفة', 'في غير مكانها الأساسي'] },
  ];
  const SEC = Object.fromEntries(SECTIONS.map((s) => [s.key, s]));
  // Product display records what IS shown, so it does not count as a finding.
  const ISSUE_KEYS = SECTIONS.filter((s) => s.key !== 'product_display').map((s) => s.key);

  // ------------------------------------------------------------------ helpers
  const $ = (id) => document.getElementById(id);
  const nf = new Intl.NumberFormat('en-US');
  const nf1 = new Intl.NumberFormat('en-US', { maximumFractionDigits: 1, minimumFractionDigits: 1 });
  const dtf = new Intl.DateTimeFormat('ar-EG-u-nu-latn', { day: 'numeric', month: 'short', year: 'numeric', hour: 'numeric', minute: '2-digit' });
  const df = new Intl.DateTimeFormat('ar-EG-u-nu-latn', { day: 'numeric', month: 'short', year: 'numeric' });
  const mf = new Intl.DateTimeFormat('ar-EG-u-nu-latn', { month: 'long', year: 'numeric' });
  const mfShort = new Intl.DateTimeFormat('ar-EG-u-nu-latn', { month: 'short' });
  const pct = (n, d) => (d ? Math.round((n / d) * 100) : 0);
  const esc = (s) => String(s ?? '').replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[c]);
  const reEsc = (t) => t.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const norm = (t) => String(t ?? '').trim().toLowerCase();
  const periodDate = (p) => { const [y, m] = p.split('-').map(Number); return new Date(y, m - 1, 1); };
  const isPeriod = (p) => /^\d{4}-\d{2}$/.test(p ?? '');
  const monthName = (p) => (isPeriod(p) ? mf.format(periodDate(p)) : p || '—');
  const monthShort = (p) => (p ? `${mfShort.format(periodDate(p))} ${p.slice(2, 4)}` : '—');
  const issueCount = (r) => ISSUE_KEYS.reduce((n, k) => n + r[k].length, 0);
  const avg = (list) => (list.length ? list.reduce((s, r) => s + r.issues, 0) / list.length : 0);
  const uniq = (arr) => [...new Set(arr.filter(Boolean))].sort((a, b) => a.localeCompare(b, 'ar'));
  const pillCls = (n) => (n === 0 ? 'ok' : n <= 3 ? 'mid' : 'bad');
  const icon = (id, cls = '') => `<svg class="${cls}" aria-hidden="true"><use href="#${id}"/></svg>`;
  const store = {
    get(k) { try { return localStorage.getItem(k); } catch { return null; } },
    set(k, v) { try { localStorage.setItem(k, v); } catch { /* private mode */ } },
    del(k) { try { localStorage.removeItem(k); } catch { /* private mode */ } },
  };

  const USER_DOMAIN = 'dashboard.example.com';   // see supabase/dashboard_user.sql
  const isLocal = ['localhost', '127.0.0.1', ''].includes(location.hostname);
  const demo = isLocal && new URLSearchParams(location.search).has('demo');
  const sb = window.supabase.createClient(window.VE_CONFIG.supabaseUrl, window.VE_CONFIG.supabaseAnonKey);

  let rows = [];
  let monthRows = [];   // rows in the selected month
  let scoped = [];      // monthRows that pass the column filters (feeds the overview)
  let month = null;     // null = all months
  let table = null;

  // ------------------------------------------------------------------ no swipe-back
  // On a Mac trackpad, a sideways scroll that nothing can absorb turns into the
  // browser's back/forward gesture. CSS overscroll-behavior covers Chrome; this
  // covers Safari: swallow sideways wheel events once the scroller hits its edge.
  addEventListener('wheel', (e) => {
    if (Math.abs(e.deltaX) <= Math.abs(e.deltaY)) return;
    for (let el = e.target; el && el.nodeType === 1; el = el.parentElement) {
      const max = el.scrollWidth - el.clientWidth;
      if (max <= 1 || !/(auto|scroll)/.test(getComputedStyle(el).overflowX)) continue;
      const rtl = getComputedStyle(el).direction === 'rtl';
      const x = rtl ? -el.scrollLeft : el.scrollLeft;          // 0 … max, from the start edge
      const toEnd = rtl ? e.deltaX < 0 : e.deltaX > 0;
      if (toEnd ? x < max - 1 : x > 1) return;                   // this element can still scroll
    }
    e.preventDefault();
  }, { passive: false });

  // ------------------------------------------------------------------ filter model
  // Each filterable column holds a list of picks: {v, custom}. A pick from the list
  // matches exactly; a typed (custom) value matches anything that contains it.
  const FILTERS = {
    center_name: { kind: 'text', title: 'المركز' },
    governorate: { kind: 'text', title: 'المحافظة' },
    region: { kind: 'text', title: 'المنطقة' },
    supervisor: { kind: 'text', title: 'المسئول' },
    evaluator_name: { kind: 'text', title: 'المندوب' },
    period: { kind: 'text', title: 'الشهر', label: monthName },
    issues: { kind: 'issues', title: 'الملاحظات' },
    ...Object.fromEntries(SECTIONS.map((s) => [s.key, { kind: 'chips', title: s.short }])),
  };
  const ISSUE_BUCKETS = [{ v: '0', label: 'بدون ملاحظات' }, { v: 'low', label: 'من 1 إلى 3' }, { v: 'high', label: '4 أو أكثر' }];
  const SPECIAL = { __any: 'أي عنصر', __none: 'بدون' };
  const filterValues = {}; // field -> picks
  const picks = (field) => filterValues[field] || [];
  const pickLabel = (field, p) => {
    if (p.custom) return `«${p.v}»`;
    if (FILTERS[field].kind === 'issues') return ISSUE_BUCKETS.find((b) => b.v === p.v)?.label ?? p.v;
    if (SPECIAL[p.v]) return SPECIAL[p.v];
    return FILTERS[field].label ? FILTERS[field].label(p.v) : p.v;
  };

  function matchPick(field, p, val) {
    const kind = FILTERS[field].kind;
    if (kind === 'issues') return p.v === '0' ? val === 0 : p.v === 'low' ? val >= 1 && val <= 3 : val >= 4;
    if (kind === 'chips') {
      const arr = val || [];
      if (p.v === '__any') return arr.length > 0;
      if (p.v === '__none') return arr.length === 0;
      return p.custom ? arr.some((x) => norm(x).includes(norm(p.v))) : arr.includes(p.v);
    }
    if (p.custom) {
      const q = norm(p.v);
      return norm(val).includes(q) || (FILTERS[field].label && val ? norm(FILTERS[field].label(val)).includes(q) : false);
    }
    return String(val ?? '') === p.v;
  }
  // Picks inside one column are OR-ed; columns are AND-ed.
  const matchField = (field, list, val) => !list?.length || list.some((p) => matchPick(field, p, val));
  const passes = (r, except) => Object.keys(filterValues).every((f) => f === except || matchField(f, filterValues[f], r[f]));
  const activeFields = () => Object.keys(filterValues).filter((f) => filterValues[f]?.length);

  function setFilter(field, list) {
    if (list?.length) filterValues[field] = list; else delete filterValues[field];
    editors[field]?.paint();
    table?.refreshFilter();
  }
  function clearAllFilters() {
    Object.keys(filterValues).forEach((f) => delete filterValues[f]);
    Object.values(editors).forEach((e) => e.paint());
    table?.refreshFilter();
  }

  // ------------------------------------------------------------------ auth
  async function boot() {
    await document.fonts.load("600 13px 'Noto Sans Arabic'").catch(() => {});
    if (demo) return showApp('بيانات تجريبية');
    const { data } = await sb.auth.getSession();
    data.session ? showApp(data.session.user.email) : showLogin();
    sb.auth.onAuthStateChange((evt) => { if (evt === 'SIGNED_OUT') showLogin(); });
  }

  function showLogin() {
    $('app').hidden = true;
    $('login').hidden = false;
    $('email').focus();
  }

  $('loginForm').addEventListener('submit', async (e) => {
    e.preventDefault();
    const btn = e.submitter;
    btn.disabled = true;
    btn.textContent = 'جاري الدخول…';
    $('loginError').textContent = '';
    // Dashboard accounts sign in with a username; Supabase stores it as <username>@${USER_DOMAIN}.
    const login = $('email').value.trim().toLowerCase();
    const email = login.includes('@') ? login : `${login}@${USER_DOMAIN}`;
    const { data, error } = await sb.auth.signInWithPassword({ email, password: $('password').value });
    btn.disabled = false;
    btn.textContent = 'تسجيل الدخول';
    if (error) {
      $('loginError').textContent = /invalid/i.test(error.message)
        ? 'اسم المستخدم أو كلمة المرور غير صحيحة.'
        : 'تعذر تسجيل الدخول، تأكد من الاتصال وحاول مرة أخرى.';
      return;
    }
    $('password').value = '';
    showApp(data.user.email);
  });

  $('logoutBtn').addEventListener('click', () => { if (!demo) sb.auth.signOut(); });

  async function showApp(who) {
    $('login').hidden = true;
    $('app').hidden = false;
    $('app').dataset.who = String(who || '').replace(`@${USER_DOMAIN}`, '');
    if (!table) await buildTable();
    await load();
  }

  // ------------------------------------------------------------------ data
  async function load() {
    const app = $('app');
    app.classList.add('loading');
    $('refreshBtn').disabled = true;
    try {
      const raw = demo ? demoRows() : await fetchAll();
      rows = raw.map((r) => {
        SECTIONS.forEach((s) => { r[s.key] = Array.isArray(r[s.key]) ? r[s.key] : []; });
        r.issues = issueCount(r);
        r.evaluator_name = r.evaluator_name || r.evaluator_username || 'غير معروف';
        r.center_name = (r.center_name || '').trim();
        return r;
      });
      const periods = uniq(rows.map((r) => r.period));
      if (!$('months').dataset.ready) month = periods.at(-1) ?? null;
      if (month && !periods.includes(month)) month = periods.at(-1) ?? null;
      renderMonths(periods);
      render();
      $('syncInfo').textContent = `${app.dataset.who} · آخر تحديث ${dtf.format(new Date())}`;
    } catch (err) {
      console.error(err);
      $('syncInfo').textContent = 'تعذر تحميل البيانات. اضغط تحديث للمحاولة مرة أخرى.';
    } finally {
      app.classList.remove('loading');
      $('refreshBtn').disabled = false;
    }
  }

  async function fetchAll() {
    const page = 1000;
    const out = [];
    for (let from = 0; ; from += page) {
      const { data, error } = await sb
        .from('visit_evaluations')
        .select('id,period,center_name,governorate,region,supervisor,needs_maintenance,needs_cleaning,missing_items,product_display,tinting_machine,evaluator_username,evaluator_name,created_at,updated_at')
        .eq('deleted', false)
        .order('updated_at', { ascending: false })
        .range(from, from + page - 1);
      if (error) throw error;
      out.push(...data);
      if (data.length < page) return out;
    }
  }
  $('refreshBtn').addEventListener('click', load);

  // ------------------------------------------------------------------ sliding indicators
  // A thumb that glides to the selected button (month switcher, grouping, tabs).
  function slider(container, selector) {
    const thumb = document.createElement('span');
    thumb.className = 'thumb';
    container.prepend(thumb);
    let first = true;
    const place = () => {
      const on = container.querySelector(selector);
      if (!on || !on.offsetParent) { thumb.style.opacity = '0'; return; }
      if (first) thumb.style.transition = 'none';
      thumb.style.opacity = '1';
      thumb.style.width = `${on.offsetWidth}px`;
      thumb.style.height = `${on.offsetHeight}px`;
      thumb.style.transform = `translate(${on.offsetLeft}px, ${on.offsetTop}px)`;
      if (first) { thumb.getBoundingClientRect(); thumb.style.transition = ''; first = false; }
    };
    new ResizeObserver(place).observe(container);
    return place;
  }

  // ------------------------------------------------------------------ month switcher
  const placeMonth = slider($('months'), '[aria-pressed="true"]');
  function renderMonths(periods) {
    const nav = $('months');
    nav.dataset.ready = '1';
    nav.querySelectorAll('button').forEach((b) => b.remove());
    const btn = (p, label) => `<button type="button" data-p="${p ?? ''}" aria-pressed="${month === p}">${label}</button>`;
    nav.insertAdjacentHTML('beforeend', btn(null, 'كل الشهور') + [...periods].reverse().slice(0, 12).map((p) => btn(p, monthName(p))).join(''));
    requestAnimationFrame(placeMonth);
  }
  $('months').addEventListener('click', (e) => {
    const b = e.target.closest('button');
    if (!b) return;
    month = b.dataset.p || null;
    $('months').querySelectorAll('button').forEach((x) => x.setAttribute('aria-pressed', String(x === b)));
    placeMonth();
    render();
  });

  // ------------------------------------------------------------------ render
  function render() {
    monthRows = month ? rows.filter((r) => r.period === month) : rows;
    table.replaceData(monthRows); // dataFiltered → afterFilter()
  }

  function afterFilter() {
    scoped = monthRows.filter((r) => passes(r));
    $('gridCount').textContent = nf.format(table.getDataCount('active'));
    renderActiveBar();
    renderOverview();
    refreshHighlights();
  }

  function renderOverview() {
    const allMonths = rows.filter((r) => passes(r));
    renderRibbon(allMonths);
    renderBoard();
    $('byRep').innerHTML = rankHtml(groupStats('evaluator_name'));
    $('byGov').innerHTML = rankHtml(groupStats('governorate'));
    renderMonthsChart(allMonths);
    renderWorst();
  }

  // ------------------------------------------------------------------ active filters bar
  function renderActiveBar() {
    const fields = activeFields();
    const bar = $('activebar');
    bar.classList.toggle('show', fields.length > 0);
    if (!fields.length) { bar.innerHTML = ''; return; }
    bar.innerHTML = `<span class="ab-label">${icon('i-funnel')}مفلتر حسب</span>` +
      fields.map((f) => `<span class="ab-chip"><b>${esc(FILTERS[f].title)}:</b> ${picks(f).map((p) => esc(pickLabel(f, p))).join('، ')}
        <button type="button" data-f="${f}" aria-label="إزالة فلتر ${esc(FILTERS[f].title)}">${icon('i-x')}</button></span>`).join('') +
      `<button class="btn ghost sm" type="button" data-clear-all>${icon('i-filter-off')}مسح الكل</button>`;
  }
  $('activebar').addEventListener('click', (e) => {
    const b = e.target.closest('button');
    if (!b) return;
    if (b.hasAttribute('data-clear-all')) clearAllFilters(); else setFilter(b.dataset.f, []);
  });

  // ------------------------------------------------------------------ overview
  function renderRibbon(allMonths) {
    const n = scoped.length;
    const centers = new Set(scoped.map((r) => r.center_name)).size;
    const reps = new Set(scoped.map((r) => r.evaluator_name)).size;
    const clean = scoped.filter((r) => r.issues === 0).length;
    let prev = null;
    if (month) {
      const periods = uniq(rows.map((r) => r.period));
      const p = periods[periods.indexOf(month) - 1];
      if (p) prev = { label: monthName(p), list: allMonths.filter((r) => r.period === p) };
    }
    const diff = (cur, old, digits) => {
      const d = cur - old;
      if (!d) return 'بدون تغيير عن الشهر السابق';
      return `${d > 0 ? '+' : '−'}${digits ? nf1.format(Math.abs(d)) : nf.format(Math.abs(d))} عن ${prev.label}`;
    };
    const stat = (label, value, extra = '') => `<dl class="stat"><dt>${label}</dt><dd>${value}</dd>${extra ? `<div class="delta">${extra}</div>` : ''}</dl>`;
    $('ribbon').innerHTML =
      stat('التقييمات', nf.format(n), prev ? diff(n, prev.list.length) : month ? 'أول شهر مسجل' : `${nf.format(uniq(scoped.map((r) => r.period)).length)} شهور`) +
      stat('المراكز', nf.format(centers), `في ${nf.format(new Set(scoped.map((r) => r.governorate).filter(Boolean)).size)} محافظات`) +
      stat('المندوبون', nf.format(reps)) +
      stat('مراكز بلا ملاحظات', `${nf.format(pct(clean, n))}%`, `${nf.format(clean)} من ${nf.format(n)} بدون صيانة أو تنضيف أو مفقود أو ماكينة`) +
      stat('متوسط الملاحظات', nf1.format(avg(scoped)), prev ? diff(avg(scoped), avg(prev.list), true) : 'لكل تقييم');
  }

  function renderBoard() {
    const n = scoped.length;
    if (!n) {
      $('board').innerHTML = `<div class="panel empty-state" style="grid-column:1/-1"><b>لا توجد تقييمات</b>غيّر الشهر أو امسح الفلاتر لعرض النتائج.</div>`;
      return;
    }
    $('board').innerHTML = SECTIONS.map((s) => {
      const any = scoped.filter((r) => r[s.key].length).length;
      const items = s.options.map((o) => ({ o, c: scoped.filter((r) => r[s.key].includes(o)).length })).sort((a, b) => b.c - a.c);
      const lead = s.key === 'product_display' ? 'من المراكز سجلت عرضًا' : 'من المراكز عليها ملاحظة';
      const sel = picks(s.key);
      return `<article class="sec ${s.cls}">
        <header>
          <h2>${esc(s.title)}</h2>
          <div class="big"><b>${nf.format(pct(any, n))}%</b><span>${lead} · ${nf.format(any)}</span></div>
          <div class="meter"><i style="width:${pct(any, n)}%"></i></div>
        </header>
        <ul class="opts">${items.map(({ o, c }) => `
          <li class="opt ${c ? '' : 'zero'}" role="button" tabindex="0" data-k="${s.key}" data-o="${esc(o)}" aria-pressed="${sel.some((p) => !p.custom && p.v === o)}" title="فلترة المراكز التي بها: ${esc(o)}">
            <span class="name">${esc(o)}</span><span class="n">${nf.format(c)} · ${nf.format(pct(c, n))}%</span>
            <span class="bar"><i style="width:${pct(c, n)}%"></i></span>
          </li>`).join('')}
        </ul></article>`;
    }).join('');
  }
  // Clicking an option adds/removes it in that section's column filter.
  function toggleOption(el) {
    const { k, o } = el.dataset;
    const list = picks(k);
    const has = list.some((p) => !p.custom && p.v === o);
    setFilter(k, has ? list.filter((p) => p.custom || p.v !== o) : [...list, { v: o }]);
  }
  $('board').addEventListener('click', (e) => { const b = e.target.closest('.opt'); if (b) toggleOption(b); });
  $('board').addEventListener('keydown', (e) => { const b = e.target.closest('.opt'); if (b && (e.key === 'Enter' || e.key === ' ')) { e.preventDefault(); toggleOption(b); } });

  function groupStats(key) {
    const m = new Map();
    scoped.forEach((r) => { const k = r[key] || 'غير محدد'; (m.get(k) || m.set(k, []).get(k)).push(r); });
    return [...m.entries()].map(([k, list]) => ({ k, n: list.length, a: avg(list) })).sort((a, b) => b.n - a.n || a.k.localeCompare(b.k, 'ar'));
  }
  function rankHtml(stats, limit = 8) {
    if (!stats.length) return '<p class="hint">لا توجد بيانات.</p>';
    const max = stats[0].n;
    return stats.slice(0, limit).map(({ k, n, a }) => `
      <div class="rank-row"><span class="name">${esc(k)}</span><span class="n"><b>${nf.format(n)}</b> · ${nf1.format(a)}</span>
      <span class="bar"><i style="width:${pct(n, max)}%"></i></span></div>`).join('') +
      (stats.length > limit ? `<p class="more">و${nf.format(stats.length - limit)} آخرين</p>` : '');
  }

  function renderMonthsChart(allMonths) {
    const periods = uniq(allMonths.map((r) => r.period)).slice(-12);
    if (!periods.length) { $('byMonth').innerHTML = '<p class="hint">لا توجد بيانات.</p>'; return; }
    const counts = periods.map((p) => allMonths.filter((r) => r.period === p).length);
    const max = Math.max(...counts);
    $('byMonth').innerHTML = periods.map((p, i) => `
      <div class="col ${month && month !== p ? 'dim' : ''}" title="${monthName(p)}: ${nf.format(counts[i])}">
        <span class="v">${nf.format(counts[i])}</span><span class="b" style="height:${Math.max(2, (counts[i] / max) * 100) * 0.78}%"></span><span class="l">${monthShort(p)}</span>
      </div>`).join('');
  }

  function renderWorst() {
    const list = [...scoped].filter((r) => r.issues > 0).sort((a, b) => b.issues - a.issues || a.center_name.localeCompare(b.center_name, 'ar')).slice(0, 10);
    $('worst').innerHTML = list.length
      ? list.map((r, i) => `<li data-id="${esc(r.id)}" tabindex="0">
          <span class="rk">${nf.format(i + 1)}</span>
          <span class="c"><b>${esc(r.center_name)}</b><span>${esc([r.governorate, r.region].filter(Boolean).join(' · ') || '—')} · ${esc(r.evaluator_name)}</span></span>
          <span class="pill ${pillCls(r.issues)}">${nf.format(r.issues)}</span></li>`).join('')
      : '<li class="empty-state" style="cursor:default"><b>لا توجد مراكز عليها ملاحظات</b>كل المراكز في هذا النطاق بدون ملاحظات.</li>';
  }
  function openInGrid(id) {
    const r = rows.find((x) => x.id === id);
    if (!r) return;
    selectTab('grid');
    setFilter('center_name', [{ v: r.center_name }]);
    requestAnimationFrame(() => {
      const row = table.getRow(id);
      if (row) { row.getData()._open = true; row.reformat(); row.getElement().scrollIntoView({ block: 'center', behavior: 'smooth' }); }
    });
  }
  $('worst').addEventListener('click', (e) => { const li = e.target.closest('li[data-id]'); if (li) openInGrid(li.dataset.id); });
  $('worst').addEventListener('keydown', (e) => { const li = e.target.closest('li[data-id]'); if (li && e.key === 'Enter') openInGrid(li.dataset.id); });

  // ------------------------------------------------------------------ tabs
  const placeTab = slider(document.querySelector('.viewtabs'), '[aria-selected="true"]');
  const PAGES = {
    overview: 'مؤشرات الشهر المختار وأكثر الملاحظات تكرارًا. اضغط على أي عنصر لفلترة الجدول به.',
    grid: 'كل تقييم في صف. فلتر من عنوان أي عمود، واضغط على الصف لعرض كل التفاصيل.',
  };
  function selectTab(which) {
    const grid = which === 'grid';
    const hint = $('pageSub');
    hint.textContent = PAGES[grid ? 'grid' : 'overview'];
    hint.style.animation = 'none'; void hint.offsetWidth; hint.style.animation = '';
    $('tabGrid').setAttribute('aria-selected', String(grid));
    $('tabOverview').setAttribute('aria-selected', String(!grid));
    $('viewGrid').hidden = !grid;
    $('viewOverview').hidden = grid;
    store.set('ve-tab', which);
    placeTab();
    if (grid) table.redraw(true);
  }
  $('tabOverview').addEventListener('click', () => selectTab('overview'));
  $('tabGrid').addEventListener('click', () => selectTab('grid'));

  // ------------------------------------------------------------------ cells
  const TEXT_LIKE = ['center_name', 'governorate', 'region', 'supervisor', 'evaluator_name', 'period'];

  function mark(text, terms) {
    const t = String(text ?? '');
    const list = terms.map((x) => String(x).trim()).filter(Boolean);
    if (!t || !list.length) return esc(t);
    const re = new RegExp(`(${list.map(reEsc).join('|')})`, 'gi');
    return t.split(re).map((part, i) => (i % 2 ? `<mark>${esc(part)}</mark>` : esc(part))).join('');
  }

  const textCell = (field) => (cell) => {
    const v = cell.getValue();
    if (v == null || v === '') return '<span class="none">—</span>';
    const shown = FILTERS[field].label ? FILTERS[field].label(v) : v;
    const list = picks(field);
    if (list.some((p) => !p.custom && p.v === String(v))) return `<mark>${esc(shown)}</mark>`;
    return mark(shown, list.filter((p) => p.custom).map((p) => p.v));
  };

  // One line: the first chip, then "+N" (full list on hover); a filtered option moves to the front.
  const chipsCell = (key) => (cell) => {
    const v = [...(cell.getValue() || [])];
    if (!v.length) return '<span class="none">—</span>';
    const list = picks(key);
    const any = list.some((p) => p.v === '__any');
    const isHit = (o) => any || list.some((p) => (p.custom ? norm(o).includes(norm(p.v)) : p.v === o));
    v.sort((a, b) => isHit(b) - isHit(a));
    const rest = v.length - 1;
    return `<div class="chips one"><span class="chip ${SEC[key].cls}${isHit(v[0]) ? ' hit' : ''}">${esc(v[0])}</span>` +
      `${rest ? `<span class="chip more">+${nf.format(rest)}</span>` : ''}</div>`;
  };

  // ------------------------------------------------------------------ header filter editor
  const editors = {};
  function headerFilter(field) {
    return () => {
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = 'hf';
      const paint = () => {
        const list = picks(field);
        btn.classList.toggle('on', list.length > 0);
        btn.innerHTML = list.length
          ? `<span class="hf-val">${esc(pickLabel(field, list[0]))}</span>${list.length > 1 ? `<span class="hf-more">+${nf.format(list.length - 1)}</span>` : ''}${icon('i-x', 'hf-clear')}`
          : `<span class="hf-ph">الكل</span>${icon('i-chevron', 'hf-chev')}`;
        btn.setAttribute('aria-label', `فلتر ${FILTERS[field].title}: ${list.length ? list.map((p) => pickLabel(field, p)).join('، ') : 'الكل'}`);
      };
      editors[field] = { paint };
      btn.addEventListener('mousedown', (e) => e.stopPropagation());
      btn.addEventListener('click', (e) => {
        e.stopPropagation();
        if (e.target.closest('.hf-clear')) { setFilter(field, []); return; }
        openPopover(field, btn);
      });
      paint();
      return btn;
    };
  }

  // ------------------------------------------------------------------ filter popover
  const pop = $('fpop');
  const popInput = $('fpopInput');
  let popField = null;
  let popAnchor = null;
  let popOptions = [];
  let popActive = 0;

  function optionsFor(field) {
    const kind = FILTERS[field].kind;
    const base = monthRows.filter((r) => passes(r, field));
    const counts = new Map();
    const bump = (k) => counts.set(k, (counts.get(k) || 0) + 1);
    let opts;
    if (kind === 'issues') {
      opts = ISSUE_BUCKETS.map((b) => ({ v: b.v, label: b.label, n: base.filter((r) => matchPick(field, b, r.issues)).length }));
    } else if (kind === 'chips') {
      base.forEach((r) => r[field].forEach(bump));
      opts = [
        { v: '__any', label: SPECIAL.__any, n: base.filter((r) => r[field].length).length, special: true },
        { v: '__none', label: SPECIAL.__none, n: base.filter((r) => !r[field].length).length, special: true },
        ...SEC[field].options.map((o) => ({ v: o, label: o, n: counts.get(o) || 0 })),
      ];
    } else {
      base.forEach((r) => { if (r[field] != null && r[field] !== '') bump(String(r[field])); });
      opts = [...counts.entries()].map(([v, n]) => ({ v, label: FILTERS[field].label ? FILTERS[field].label(v) : v, n }));
      picks(field).filter((p) => !p.custom && !counts.has(p.v)).forEach((p) => opts.push({ v: p.v, label: pickLabel(field, p), n: 0 }));
      opts.sort((a, b) => (field === 'period' ? b.v.localeCompare(a.v) : b.n - a.n || a.label.localeCompare(b.label, 'ar')));
    }
    return opts;
  }

  function openPopover(field, anchor) {
    if (popField === field && !pop.hidden) { closePopover(); return; }
    popField = field;
    popAnchor = anchor;
    popInput.value = '';
    $('fpopTitle').textContent = `فلترة ${FILTERS[field].title}`;
    popInput.placeholder = FILTERS[field].kind === 'issues' ? 'ابحث' : 'ابحث أو اكتب قيمة جديدة';
    pop.hidden = false;
    paintPopover();
    positionPopover();
    void pop.offsetWidth; pop.classList.add('open');
    anchor.classList.add('open');
    // Tabulator refocuses its header after the click; take focus once that settles.
    setTimeout(() => popInput.focus({ preventScroll: true }), 0);
  }

  function closePopover() {
    if (pop.hidden) return;
    pop.classList.remove('open');
    popAnchor?.classList.remove('open');
    const f = popField;
    popField = null;
    setTimeout(() => { if (!popField) pop.hidden = true; }, 180);
    return f;
  }

  function positionPopover() {
    if (!popAnchor) return;
    const r = popAnchor.getBoundingClientRect();
    if (r.right < 0 || r.left > innerWidth || r.bottom < 0 || r.top > innerHeight) { closePopover(); return; }
    const w = Math.max(r.width, 300);
    const left = Math.min(Math.max(8, r.right - w), innerWidth - w - 8);
    pop.style.width = `${w}px`;
    pop.style.left = `${left}px`;
    const below = innerHeight - r.bottom - 12;
    pop.style.top = `${r.bottom + 6}px`;
    pop.style.maxHeight = `${Math.max(240, below)}px`;
  }
  addEventListener('scroll', () => { if (!pop.hidden) positionPopover(); }, { passive: true });
  // A sideways scroll of the grid moves the anchor: keep the popover under its column.
  document.addEventListener('scroll', (e) => { if (!pop.hidden && e.target.classList?.contains('tabulator-tableholder')) positionPopover(); }, { capture: true, passive: true });
  addEventListener('resize', () => closePopover());
  document.addEventListener('keydown', (e) => {
    if (e.key === 'Escape' && !pop.hidden && e.target !== popInput) { const a = popAnchor; closePopover(); a?.focus(); }
  });

  function paintPopover() {
    const field = popField;
    if (!field) return;
    const q = norm(popInput.value);
    const list = picks(field);
    const all = optionsFor(field);
    popOptions = all.filter((o) => !q || norm(o.label).includes(q));
    const canAdd = q && FILTERS[field].kind !== 'issues' && !all.some((o) => norm(o.label) === q) && !list.some((p) => p.custom && norm(p.v) === q);
    if (canAdd) popOptions.unshift({ add: true, v: popInput.value.trim(), label: popInput.value.trim() });
    popActive = Math.min(popActive, Math.max(0, popOptions.length - 1));

    $('fpopSel').innerHTML = list.map((p, i) => `<span class="sel-chip${p.custom ? ' custom' : ''}">${esc(pickLabel(field, p))}<button type="button" data-i="${i}" aria-label="إزالة">${icon('i-x')}</button></span>`).join('');
    $('fpopSel').classList.toggle('show', list.length > 0);

    $('fpopList').innerHTML = popOptions.length ? popOptions.map((o, i) => {
      if (o.add) return `<li role="option" class="opt-add${i === popActive ? ' active' : ''}" data-i="${i}">${icon('i-plus')}<span>يحتوي على «<b>${esc(o.label)}</b>»</span></li>`;
      const on = list.some((p) => !p.custom && p.v === o.v);
      return `<li role="option" aria-selected="${on}" class="${i === popActive ? 'active' : ''}${o.special ? ' special' : ''}${o.n ? '' : ' zero'}" data-i="${i}">
        <span class="cb">${icon('i-check')}</span><span class="lbl">${q ? mark(o.label, [q]) : esc(o.label)}</span><span class="cnt">${nf.format(o.n)}</span></li>`;
    }).join('') : `<li class="none-found">لا توجد قيم مطابقة</li>`;

    $('fpopCount').textContent = list.length ? `${nf.format(list.length)} محدد` : '';
    $('fpopClear').disabled = !list.length;
  }

  function commit(field, list) {
    setFilter(field, list);
    paintPopover();
  }
  function choose(i) {
    const o = popOptions[i];
    if (!o || !popField) return;
    const list = picks(popField);
    if (o.add) {
      commit(popField, [...list, { v: o.v, custom: true }]);
      popInput.value = '';
      paintPopover();
      return;
    }
    const has = list.some((p) => !p.custom && p.v === o.v);
    commit(popField, has ? list.filter((p) => p.custom || p.v !== o.v) : [...list, { v: o.v }]);
  }

  popInput.addEventListener('input', () => { popActive = 0; paintPopover(); });
  popInput.addEventListener('keydown', (e) => {
    if (e.key === 'ArrowDown' || e.key === 'ArrowUp') {
      e.preventDefault();
      popActive = (popActive + (e.key === 'ArrowDown' ? 1 : -1) + popOptions.length) % Math.max(popOptions.length, 1);
      paintPopover();
      $('fpopList').querySelector('.active')?.scrollIntoView({ block: 'nearest' });
    } else if (e.key === 'Enter') {
      e.preventDefault();
      choose(popActive);
    } else if (e.key === 'Escape') {
      e.preventDefault();
      const a = popAnchor;
      closePopover();
      a?.focus();
    } else if (e.key === 'Backspace' && !popInput.value && picks(popField).length) {
      commit(popField, picks(popField).slice(0, -1));
    }
  });
  $('fpopList').addEventListener('mousedown', (e) => e.preventDefault());
  $('fpopList').addEventListener('click', (e) => { const li = e.target.closest('li[data-i]'); if (li) { popActive = +li.dataset.i; choose(popActive); } });
  $('fpopList').addEventListener('mousemove', (e) => {
    const li = e.target.closest('li[data-i]');
    if (li && +li.dataset.i !== popActive) { $('fpopList').querySelector('.active')?.classList.remove('active'); li.classList.add('active'); popActive = +li.dataset.i; }
  });
  $('fpopSel').addEventListener('click', (e) => {
    const b = e.target.closest('button[data-i]');
    if (b) commit(popField, picks(popField).filter((_, i) => i !== +b.dataset.i));
    popInput.focus();
  });
  $('fpopClear').addEventListener('click', () => { commit(popField, []); popInput.focus(); });
  $('fpopDone').addEventListener('click', () => { const a = popAnchor; closePopover(); a?.focus(); });
  document.addEventListener('mousedown', (e) => { if (!pop.hidden && !e.target.closest?.('#fpop') && !e.target.closest?.('.hf')) closePopover(); });

  // ------------------------------------------------------------------ grid
  // The header only hosts the filter field; one table-level filter applies every column at once.
  const filterCol = (field) => ({ headerFilter: headerFilter(field), headerFilterFunc: () => true });

  function columnDefs() {
    return [
      { field: 'center_name', title: 'المركز', frozen: true, minWidth: 210, widthGrow: 2, cssClass: 'center-cell', sorter: 'string', formatter: textCell('center_name'), ...filterCol('center_name') },
      { field: 'governorate', title: 'المحافظة', minWidth: 140, formatter: textCell('governorate'), ...filterCol('governorate') },
      { field: 'region', title: 'المنطقة', minWidth: 140, formatter: textCell('region'), ...filterCol('region') },
      { field: 'supervisor', title: 'المسئول', minWidth: 140, formatter: textCell('supervisor'), ...filterCol('supervisor') },
      { field: 'evaluator_name', title: 'المندوب', minWidth: 145, formatter: textCell('evaluator_name'), ...filterCol('evaluator_name') },
      { field: 'period', title: 'الشهر', minWidth: 145, formatter: textCell('period'), ...filterCol('period') },
      { field: 'issues', title: 'الملاحظات', hozAlign: 'center', minWidth: 130, sorter: 'number',
        formatter: (c) => `<span class="pill ${pillCls(c.getValue())}">${nf.format(c.getValue())}</span>`, ...filterCol('issues') },
      ...SECTIONS.map((s) => ({
        field: s.key, title: s.short, minWidth: 160, widthGrow: 2,
        formatter: chipsCell(s.key), tooltip: (e, cell) => (cell.getValue() || []).join('، '),
        sorter: (a, b) => a.length - b.length,
        ...filterCol(s.key),
      })),
      { field: 'updated_at', title: 'آخر تعديل', minWidth: 130, sorter: (a, b) => String(a).localeCompare(String(b)),
        formatter: (c) => (c.getValue() ? `<span title="${esc(dtf.format(new Date(c.getValue())))}">${esc(df.format(new Date(c.getValue())))}</span>` : '<span class="none">—</span>') },
    ];
  }

  // Re-run formatters so highlights follow the filters, and mark the filtered columns.
  let refreshQueued = false;
  function refreshHighlights() {
    if (refreshQueued || !table) return;
    refreshQueued = true;
    setTimeout(() => {
      refreshQueued = false;
      table.getRows('active').forEach((r) => r.reformat());
      const active = new Set(activeFields());
      table.getColumns().forEach((col) => {
        const on = active.has(col.getField());
        col.getElement().classList.toggle('is-filtered', on);   // cells: see rowFormatter
      });
    }, 0);
  }

  function detailHtml(r) {
    const dl = [['المحافظة', r.governorate], ['المنطقة', r.region], ['المسئول', r.supervisor], ['المندوب', r.evaluator_name], ['الشهر', monthName(r.period)], ['آخر تعديل', r.updated_at && dtf.format(new Date(r.updated_at))]]
      .map(([k, v]) => `<dt>${k}</dt><dd>${esc(v || '—')}</dd>`).join('');
    return `<div><dl>${dl}</dl></div>` + SECTIONS.map((s) => `<div><h3>${esc(s.title)}</h3>${r[s.key].length
      ? `<div class="chips">${r[s.key].map((o) => `<span class="chip ${s.cls}">${esc(o)}</span>`).join('')}</div>`
      : '<span class="none">لا يوجد</span>'}</div>`).join('');
  }

  const LAYOUT_KEY = 've-grid-layout-v1';
  function saveLayout() {
    if (!table) return;
    store.set(LAYOUT_KEY, JSON.stringify(table.getColumns().map((c) => ({ field: c.getField(), visible: c.isVisible() }))));
  }
  function layoutDefs() {
    const defs = columnDefs();
    let saved = null;
    try { saved = JSON.parse(store.get(LAYOUT_KEY)); } catch { saved = null; }
    if (!Array.isArray(saved)) return defs;
    const byField = Object.fromEntries(defs.map((d) => [d.field, d]));
    const ordered = saved.filter((s) => byField[s.field]).map((s) => ({ ...byField[s.field], visible: s.field === 'center_name' ? true : s.visible !== false }));
    defs.forEach((d) => { if (!saved.some((s) => s.field === d.field)) ordered.push(d); });
    return [...ordered.filter((d) => d.frozen), ...ordered.filter((d) => !d.frozen)];
  }

  function buildTable() {
    let ready;
    const built = new Promise((r) => { ready = r; });
    table = new Tabulator('#grid', {
      data: [],
      index: 'id',
      textDirection: 'rtl',
      layout: 'fitColumns',
      renderVertical: 'basic',
      movableColumns: true,
      columns: layoutDefs(),
      initialSort: [{ column: 'updated_at', dir: 'desc' }],
      groupStartOpen: true,
      groupToggleElement: 'header',
      placeholder: 'لا توجد تقييمات مطابقة. غيّر الشهر أو امسح الفلاتر.',
      columnDefaults: { headerSortTristate: false, vertAlign: 'middle', resizable: true, headerTooltip: false },
      headerSortElement: (column, dir) => icon(dir === 'asc' ? 'i-arrow-up' : dir === 'desc' ? 'i-arrow-down' : 'i-sort', 'sort-ico'),
      rowFormatter: (row) => {
        const el = row.getElement();
        const data = row.getData();
        el.querySelector(':scope > .detail')?.remove();
        el.classList.toggle('open', !!data._open);
        // Cells are rebuilt on every reformat (e.g. opening the row), so the filtered-column tint is applied here.
        const active = activeFields();
        row.getCells().forEach((c) => c.getElement().classList.toggle('is-filtered', active.includes(c.getField())));
        if (data._open) {
          const d = document.createElement('div');
          d.className = 'detail';
          d.innerHTML = detailHtml(data);
          const holder = document.querySelector('#grid .tabulator-tableholder');
          if (holder) d.style.width = `${holder.clientWidth}px`;
          el.appendChild(d);
        }
      },
    });
    table.on('rowClick', (e, row) => {
      if (e.target.closest('.detail')) return;
      const d = row.getData();
      d._open = !d._open;
      row.reformat();
    });
    table.on('dataFiltered', () => setTimeout(afterFilter, 0));
    table.on('dataSorted', refreshHighlights);
    table.on('columnMoved', saveLayout);
    table.on('columnVisibilityChanged', saveLayout);
    table.on('tableBuilt', () => {
      table.setFilter((data) => passes(data));
      renderColsList();
      if (store.get('ve-tab') === 'grid') selectTab('grid'); else placeTab();
      setGroup(store.get('ve-group') || '');
      ready();
    });
    return built;
  }

  // grouping
  const GROUP_ICON = { governorate: 'i-pin', region: 'i-map', evaluator_name: 'i-user', period: 'i-calendar' };
  const placeGroup = slider(document.querySelector('.seg'), '[aria-pressed="true"]');
  function setGroup(field) {
    document.querySelectorAll('.seg [data-group]').forEach((b) => b.setAttribute('aria-pressed', String(b.dataset.group === field)));
    placeGroup();
    store.set('ve-group', field);
    $('grpActs').hidden = !field;
    if (!field) { table.setGroupBy(false); return; }
    table.setGroupStartOpen(true);
    // Tabulator redraws the old groups with the new header first, so derive the label from the value itself.
    table.setGroupHeader((value, count, data) => {
      const label = isPeriod(value) ? monthName(value) : value || 'غير محدد';
      return `${icon('i-chevron', 'g-chev')}${icon(GROUP_ICON[field], 'g-ico')}<b>${esc(label)}</b><span class="g-meta">${nf.format(count)} تقييم · متوسط الملاحظات ${nf1.format(avg(data))}</span>`;
    });
    table.setGroupBy(field);
  }
  // Hiding groups one by one redraws between calls; regrouping with a start state is one clean pass.
  const allGroups = (open) => {
    const field = store.get('ve-group');
    if (!field) return;
    table.setGroupBy(false);          // Tabulator remembers each group's state; start over
    table.setGroupStartOpen(open);
    table.setGroupBy(field);
  };
  $('expandAll').addEventListener('click', () => allGroups(true));
  $('collapseAll').addEventListener('click', () => allGroups(false));
  document.querySelector('.seg').addEventListener('click', (e) => { const b = e.target.closest('[data-group]'); if (b) setGroup(b.dataset.group); });

  // column chooser
  function renderColsList() {
    $('colsList').innerHTML = table.getColumns().map((c) => {
      const f = c.getField();
      const locked = f === 'center_name';
      return `<li><label class="${locked ? 'locked' : ''}"><input type="checkbox" data-f="${f}" ${c.isVisible() ? 'checked' : ''} ${locked ? 'disabled' : ''}>${esc(c.getDefinition().title)}</label></li>`;
    }).join('');
  }
  $('colsList').addEventListener('change', (e) => {
    const f = e.target.dataset.f;
    if (!f) return;
    e.target.checked ? table.showColumn(f) : table.hideColumn(f);
    table.redraw(true);
  });
  $('colsReset').addEventListener('click', () => {
    store.del(LAYOUT_KEY);
    table.setColumns(columnDefs());
    renderColsList();
  });
  const colsPop = $('colsPanel');
  const toggleCols = (open) => {
    if (open) { renderColsList(); colsPop.hidden = false; void colsPop.offsetWidth; colsPop.classList.add('open'); }
    else { colsPop.classList.remove('open'); setTimeout(() => { if (!colsPop.classList.contains('open')) colsPop.hidden = true; }, 180); }
    $('colsBtn').setAttribute('aria-expanded', String(open));
  };
  $('colsBtn').addEventListener('click', (e) => { e.stopPropagation(); toggleCols(colsPop.hidden || !colsPop.classList.contains('open')); });
  document.addEventListener('click', (e) => { if (!colsPop.hidden && !e.target.closest('.popover-wrap')) toggleCols(false); });
  document.addEventListener('keydown', (e) => { if (e.key === 'Escape' && !colsPop.hidden) { toggleCols(false); $('colsBtn').focus(); } });

  // ------------------------------------------------------------------ export
  // ExcelJS writes real cell styles (SheetJS community does not); it loads on first export.
  const EXCELJS = 'https://cdn.jsdelivr.net/npm/exceljs@4.4.0/dist/exceljs.min.js';
  let excelReady = null;
  const loadExcel = () => excelReady ??= new Promise((ok, fail) => {
    if (window.ExcelJS) return ok();
    const s = document.createElement('script');
    s.src = EXCELJS;
    s.onload = ok;
    s.onerror = () => { excelReady = null; fail(new Error('ExcelJS failed to load')); };
    document.head.appendChild(s);
  });

  const XL = {
    font: 'Arial',
    ink: 'FF15161A', ink2: 'FF50535B', ink3: 'FF7C7F87',
    accent: 'FF0D7A5F', accentSoft: 'FFE6F3EF',
    line: 'FFE4E5E8', zebra: 'FFF7F8F9', head: 'FF1F2A27',
    sec: {
      needs_maintenance: ['FF9A6200', 'FFFFF4D6'],
      needs_cleaning: ['FF146F99', 'FFE3F2FA'],
      missing_items: ['FFB42318', 'FFFDECEB'],
      product_display: ['FF0B6A52', 'FFE3F3ED'],
      tinting_machine: ['FF6941C6', 'FFF1ECFC'],
    },
    issue: (n) => (n === 0 ? ['FF0B6A52', 'FFE3F3ED'] : n <= 3 ? ['FF9A6200', 'FFFFF4D6'] : ['FFB42318', 'FFFDECEB']),
  };
  const fill = (argb) => ({ type: 'pattern', pattern: 'solid', fgColor: { argb } });
  const thin = { style: 'thin', color: { argb: XL.line } };
  const box = { top: thin, bottom: thin, left: thin, right: thin };
  // Excel stores wall-clock time; shift so the sheet shows local time, not UTC.
  const localDate = (iso) => { const d = new Date(iso); return new Date(d.getTime() - d.getTimezoneOffset() * 60000); };

  function newSheet(wb, name, { cols, title, subtitle, headRow, freezeCols = 0, landscape = true }) {
    const ws = wb.addWorksheet(name, {
      views: [{ rightToLeft: true, state: 'frozen', ySplit: headRow, xSplit: freezeCols, showGridLines: false, zoomScale: 100 }],
      pageSetup: { paperSize: 9, orientation: landscape ? 'landscape' : 'portrait', fitToPage: true, fitToWidth: 1, fitToHeight: 0,
        margins: { left: 0.4, right: 0.4, top: 0.5, bottom: 0.5, header: 0.25, footer: 0.25 }, printTitlesRow: `${headRow}:${headRow}` },
      headerFooter: { oddFooter: '&L&8&P / &N&R&8تقييمات مراكز التلوين — GLC' },
    });
    ws.columns = cols.map((c) => ({ width: c.width }));
    const span = cols.length;
    ws.mergeCells(1, 1, 1, span);
    Object.assign(ws.getCell(1, 1), { value: title });
    ws.getCell(1, 1).font = { name: XL.font, size: 16, bold: true, color: { argb: XL.ink } };
    ws.getCell(1, 1).alignment = { vertical: 'middle', horizontal: 'right', readingOrder: 'rtl' };
    ws.getRow(1).height = 30;
    ws.mergeCells(2, 1, 2, span);
    ws.getCell(2, 1).value = subtitle;
    ws.getCell(2, 1).font = { name: XL.font, size: 10, color: { argb: XL.ink3 } };
    ws.getCell(2, 1).alignment = { vertical: 'middle', horizontal: 'right', readingOrder: 'rtl', wrapText: true };
    ws.getRow(2).height = 20;
    // accent rule under the title block
    for (let c = 1; c <= span; c++) ws.getCell(headRow - 1, c).border = { bottom: { style: 'medium', color: { argb: XL.accent } } };
    ws.getRow(headRow - 1).height = 6;
    return ws;
  }

  function styleHead(row, colors) {
    row.height = 34;
    row.eachCell((cell, i) => {
      const [fg] = colors?.[i - 1] ?? [XL.head];
      cell.fill = fill(fg);
      cell.font = { name: XL.font, size: 10.5, bold: true, color: { argb: 'FFFFFFFF' } };
      cell.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true, readingOrder: 'rtl' };
      cell.border = { ...box, top: { style: 'thin', color: { argb: fg } }, left: { style: 'thin', color: { argb: 'FFFFFFFF' } }, right: { style: 'thin', color: { argb: 'FFFFFFFF' } } };
    });
  }

  function styleBody(ws, from, to, span, align = () => 'right') {
    for (let r = from; r <= to; r++) {
      const row = ws.getRow(r);
      const zebra = (r - from) % 2 === 1;
      for (let c = 1; c <= span; c++) {
        const cell = row.getCell(c);
        cell.font = { name: XL.font, size: 10, color: { argb: XL.ink }, ...(cell.font?.bold ? { bold: true } : {}) };
        cell.alignment = { vertical: 'middle', horizontal: align(c), wrapText: true, readingOrder: 'rtl' };
        cell.border = box;
        if (zebra && !cell.fill) cell.fill = fill(XL.zebra);
      }
    }
  }

  function totalRow(ws, r, span) {
    const row = ws.getRow(r);
    row.height = 24;
    for (let c = 1; c <= span; c++) {
      const cell = row.getCell(c);
      cell.fill = fill(XL.accentSoft);
      cell.font = { name: XL.font, size: 10.5, bold: true, color: { argb: XL.accent } };
      cell.border = { ...box, top: { style: 'medium', color: { argb: XL.accent } } };
      cell.alignment = { vertical: 'middle', horizontal: c === 1 ? 'right' : 'center', readingOrder: 'rtl' };
    }
  }

  $('exportBtn').addEventListener('click', async () => {
    const btn = $('exportBtn');
    if (btn.disabled) return;
    btn.disabled = true;
    btn.classList.add('busy');
    try {
      await loadExcel();
      await buildWorkbook();
    } catch (err) {
      console.error(err);
      alert('تعذر إنشاء ملف Excel. تأكد من الاتصال بالإنترنت وحاول مرة أخرى.');
    } finally {
      btn.disabled = false;
      btn.classList.remove('busy');
    }
  });

  async function buildWorkbook() {
    const list = table.getData('active');   // month + column filters, in grid sort order
    const n = list.length;
    const cols = table.getColumns().filter((c) => c.isVisible()).map((c) => c.getField());
    const defs = columnDefs();
    const title = (f) => defs.find((d) => d.field === f)?.title ?? f;
    const scope = month ? monthName(month) : 'كل الشهور';
    const filterText = activeFields().map((f) => `${FILTERS[f].title}: ${picks(f).map((p) => pickLabel(f, p)).join('، ')}`).join(' · ');
    const stamp = dtf.format(new Date());
    const subtitle = `${scope} · عدد التقييمات: ${nf.format(n)}${filterText ? ` · ${filterText}` : ''} · تم التصدير: ${stamp}`;

    const wb = new ExcelJS.Workbook();
    wb.creator = 'GLC Dashboard';
    wb.created = new Date();
    wb.views = [{ rightToLeft: true }];

    // 1) Evaluations: what the grid shows, visible columns in their order.
    {
      const widths = { center_name: 30, governorate: 14, region: 14, supervisor: 14, evaluator_name: 16, period: 15, issues: 11, updated_at: 18 };
      const ws = newSheet(wb, 'التقييمات', { cols: cols.map((f) => ({ width: SEC[f] ? 34 : widths[f] ?? 14 })), title: `تقييمات المراكز — ${scope}`, subtitle, headRow: 4, freezeCols: cols[0] === 'center_name' ? 1 : 0 });
      const head = ws.getRow(4);
      head.values = cols.map(title);
      styleHead(head, cols.map((f) => (SEC[f] ? XL.sec[f] : null)));
      list.forEach((r, i) => {
        const row = ws.getRow(5 + i);
        row.values = cols.map((f) => {
          if (SEC[f]) return r[f].join('\n');
          if (f === 'period') return monthName(r.period);
          if (f === 'updated_at') return r.updated_at ? localDate(r.updated_at) : '';
          return r[f] ?? '';
        });
        const lines = Math.max(1, ...cols.filter((f) => SEC[f]).map((f) => r[f].length));
        row.height = Math.max(22, lines * 15 + 6);
      });
      styleBody(ws, 5, 4 + n, cols.length, (c) => (['issues', 'period', 'updated_at'].includes(cols[c - 1]) ? 'center' : 'right'));
      cols.forEach((f, ci) => {
        for (let r = 5; r < 5 + n; r++) {
          const cell = ws.getCell(r, ci + 1);
          if (f === 'center_name') cell.font = { name: XL.font, size: 10, bold: true, color: { argb: XL.ink } };
          if (f === 'updated_at') { cell.numFmt = 'yyyy-mm-dd hh:mm'; cell.font = { name: XL.font, size: 9.5, color: { argb: XL.ink2 } }; }
          if (f === 'issues') { const [fg, bg] = XL.issue(cell.value); cell.fill = fill(bg); cell.font = { name: XL.font, size: 10.5, bold: true, color: { argb: fg } }; }
          if (SEC[f] && cell.value) cell.font = { name: XL.font, size: 10, color: { argb: XL.sec[f][0] } };
          if (SEC[f] && !cell.value) { cell.value = '—'; cell.font = { name: XL.font, size: 10, color: { argb: XL.ink3 } }; cell.alignment = { ...cell.alignment, horizontal: 'center' }; }
        }
      });
      if (n) ws.autoFilter = { from: { row: 4, column: 1 }, to: { row: 4 + n, column: cols.length } };
    }

    // 2) Checklist: one column per option, like the original paper sheet.
    {
      const base = [['الشهر', 14], ['اسم المركز', 30], ['المحافظة', 13], ['المنطقة', 13], ['المسئول', 13], ['المندوب', 15], ['الملاحظات', 10]];
      const opts = SECTIONS.flatMap((s) => s.options.map((o) => ({ s, o })));
      const span = base.length + opts.length;
      const ws = newSheet(wb, 'قائمة الفحص', { cols: [...base.map(([, w]) => ({ width: w })), ...opts.map(() => ({ width: 7.5 }))], title: `قائمة الفحص التفصيلية — ${scope}`, subtitle, headRow: 5, freezeCols: 2 });
      // row 4: section bands; row 5: option names (rotated)
      base.forEach(([t], i) => { ws.mergeCells(4, i + 1, 5, i + 1); ws.getCell(4, i + 1).value = t; });
      let c = base.length + 1;
      SECTIONS.forEach((s) => {
        ws.mergeCells(4, c, 4, c + s.options.length - 1);
        ws.getCell(4, c).value = s.title;
        s.options.forEach((o, k) => { ws.getCell(5, c + k).value = o; });
        c += s.options.length;
      });
      // the title rule sits on row 3 for this sheet
      for (let k = 1; k <= span; k++) { ws.getCell(3, k).border = { bottom: { style: 'medium', color: { argb: XL.accent } } }; ws.getCell(4, k).border = undefined; }
      ws.getRow(3).height = 6;
      const colorAt = (k) => (k <= base.length ? [XL.head] : XL.sec[opts[k - base.length - 1].s.key]);
      [4, 5].forEach((r) => {
        const row = ws.getRow(r);
        for (let k = 1; k <= span; k++) {
          const cell = row.getCell(k);
          const [fg, bg] = colorAt(k);
          const optionCell = r === 5 && k > base.length;
          cell.fill = fill(optionCell ? bg : fg);
          cell.font = { name: XL.font, size: optionCell ? 9 : 10.5, bold: true, color: { argb: optionCell ? fg : 'FFFFFFFF' } };
          cell.alignment = { vertical: optionCell ? 'bottom' : 'middle', horizontal: 'center', wrapText: !optionCell, textRotation: optionCell ? 90 : 0, readingOrder: 'rtl' };
          cell.border = { top: { style: 'thin', color: { argb: 'FFFFFFFF' } }, bottom: { style: 'thin', color: { argb: 'FFFFFFFF' } }, left: { style: 'thin', color: { argb: 'FFFFFFFF' } }, right: { style: 'thin', color: { argb: 'FFFFFFFF' } } };
        }
      });
      ws.getRow(4).height = 24;
      ws.getRow(5).height = 120;
      list.forEach((r, i) => {
        const row = ws.getRow(6 + i);
        row.values = [monthName(r.period), r.center_name, r.governorate || '', r.region || '', r.supervisor || '', r.evaluator_name, r.issues, ...opts.map(({ s, o }) => (r[s.key].includes(o) ? '✓' : ''))];
        row.height = 21;
      });
      styleBody(ws, 6, 5 + n, span, (k) => (k === 1 || k >= base.length ? 'center' : 'right'));
      for (let r = 6; r < 6 + n; r++) {
        ws.getCell(r, 2).font = { name: XL.font, size: 10, bold: true, color: { argb: XL.ink } };
        const ic = ws.getCell(r, 7); const [ifg, ibg] = XL.issue(ic.value); ic.fill = fill(ibg); ic.font = { name: XL.font, size: 10.5, bold: true, color: { argb: ifg } };
        opts.forEach(({ s }, k) => {
          const cell = ws.getCell(r, base.length + 1 + k);
          if (cell.value) { const [fg, bg] = XL.sec[s.key]; cell.fill = fill(bg); cell.font = { name: XL.font, size: 11, bold: true, color: { argb: fg } }; }
        });
      }
      // totals per option
      const tr = 6 + n;
      ws.getRow(tr).values = ['الإجمالي', '', '', '', '', '', n ? Math.round(avg(list) * 10) / 10 : 0, ...opts.map(({ s, o }) => list.filter((r) => r[s.key].includes(o)).length)];
      totalRow(ws, tr, span);
      ws.getCell(tr, 7).numFmt = '0.0';
      ws.getCell(tr, 7).note = 'متوسط عدد الملاحظات لكل تقييم';
      if (n) ws.autoFilter = { from: { row: 5, column: 1 }, to: { row: 5 + n, column: span } };
    }

    // 3) Summary: how often each option appears.
    {
      const ws = newSheet(wb, 'ملخص الملاحظات', { cols: [{ width: 24 }, { width: 32 }, { width: 14 }, { width: 14 }], title: `ملخص الملاحظات — ${scope}`, subtitle, headRow: 4, landscape: false });
      ws.getRow(4).values = ['القسم', 'العنصر', 'عدد المراكز', 'النسبة'];
      styleHead(ws.getRow(4));
      let r = 5;
      SECTIONS.forEach((s) => {
        const start = r;
        const [fg, bg] = XL.sec[s.key];
        s.options.forEach((o) => {
          const c = list.filter((x) => x[s.key].includes(o)).length;
          ws.getRow(r).values = [s.title, o, c, n ? c / n : 0];
          r++;
        });
        styleBody(ws, start, r - 1, 4, (k) => (k >= 3 ? 'center' : 'right'));
        for (let k = start; k < r; k++) ws.getCell(k, 4).numFmt = '0%';
        ws.mergeCells(start, 1, r - 1, 1);
        const head = ws.getCell(start, 1);
        head.fill = fill(bg);
        head.font = { name: XL.font, size: 10.5, bold: true, color: { argb: fg } };
        head.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true, readingOrder: 'rtl' };
      });
      ws.getRow(r).values = ['عدد التقييمات', '', n, ''];
      ws.mergeCells(r, 1, r, 2);
      totalRow(ws, r, 4);
    }

    // 4) Per rep.
    {
      const reps = new Map();
      list.forEach((x) => { if (!reps.has(x.evaluator_name)) reps.set(x.evaluator_name, []); reps.get(x.evaluator_name).push(x); });
      const data = [...reps.entries()].sort((a, b) => b[1].length - a[1].length);
      const ws = newSheet(wb, 'حسب المندوب', { cols: [{ width: 26 }, { width: 14 }, { width: 14 }, { width: 16 }, { width: 18 }], title: `أداء المندوبين — ${scope}`, subtitle, headRow: 4, landscape: false });
      ws.getRow(4).values = ['المندوب', 'عدد التقييمات', 'عدد المراكز', 'متوسط الملاحظات', 'تقييمات بدون ملاحظات'];
      styleHead(ws.getRow(4));
      data.forEach(([k, l], i) => {
        ws.getRow(5 + i).values = [k, l.length, new Set(l.map((x) => x.center_name)).size, avg(l), l.filter((x) => !x.issues).length];
        ws.getRow(5 + i).height = 22;
      });
      styleBody(ws, 5, 4 + data.length, 5, (c) => (c === 1 ? 'right' : 'center'));
      for (let r = 5; r < 5 + data.length; r++) {
        ws.getCell(r, 1).font = { name: XL.font, size: 10, bold: true, color: { argb: XL.ink } };
        const c = ws.getCell(r, 4); c.numFmt = '0.0';
        const [fg] = XL.issue(Math.round(c.value)); c.font = { name: XL.font, size: 10.5, bold: true, color: { argb: fg } };
      }
      const tr = 5 + data.length;
      ws.getRow(tr).values = ['الإجمالي', n, new Set(list.map((x) => x.center_name)).size, avg(list), list.filter((x) => !x.issues).length];
      totalRow(ws, tr, 5);
      ws.getCell(tr, 4).numFmt = '0.0';
    }

    // 5) About this file: scope and filters, so the numbers can be reproduced.
    {
      const ws = newSheet(wb, 'معلومات التقرير', { cols: [{ width: 22 }, { width: 70 }], title: 'معلومات التقرير', subtitle: 'الفلاتر المستخدمة عند التصدير', headRow: 4, landscape: false });
      ws.getRow(4).values = ['البند', 'القيمة'];
      styleHead(ws.getRow(4));
      const info = [
        ['تاريخ التصدير', stamp],
        ['بواسطة', $('app').dataset.who || ''],
        ['الشهر', scope],
        ['عدد التقييمات', n],
        ...(activeFields().length ? activeFields().map((f) => [`فلتر: ${FILTERS[f].title}`, picks(f).map((p) => (p.custom ? `يحتوي على «${p.v}»` : pickLabel(f, p))).join('، ')]) : [['الفلاتر', 'بدون فلاتر']]),
      ];
      info.forEach((v, i) => { ws.getRow(5 + i).values = v; ws.getRow(5 + i).height = 22; });
      styleBody(ws, 5, 4 + info.length, 2);
      for (let r = 5; r < 5 + info.length; r++) ws.getCell(r, 1).font = { name: XL.font, size: 10, bold: true, color: { argb: XL.ink2 } };
    }

    const buf = await wb.xlsx.writeBuffer();
    const a = document.createElement('a');
    a.href = URL.createObjectURL(new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }));
    a.download = `تقييمات_المراكز${month ? '_' + month : ''}_${new Date().toISOString().slice(0, 10)}.xlsx`;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(a.href), 4000);
  }

  // ------------------------------------------------------------------ demo (localhost only)
  function demoRows() {
    const govs = { 'القاهرة': ['مدينة نصر', 'المعادي', 'شبرا', 'حلوان'], 'الجيزة': ['الهرم', 'فيصل', '6 أكتوبر'], 'الإسكندرية': ['سموحة', 'العصافرة', 'المنتزه'], 'الدقهلية': ['المنصورة', 'طلخا'], 'الشرقية': ['الزقازيق'] };
    const reps = ['أحمد سمير', 'محمد علي', 'كريم حسن', 'مصطفى عادل', 'عمرو فتحي'];
    const names = ['النور', 'الشروق', 'الأمل', 'السلام', 'الفجر', 'الهدى', 'الرحمة', 'الإخلاص', 'الصفا', 'المدينة', 'الحرمين', 'النصر'];
    let seed = 11;
    const rnd = () => (seed = (seed * 16807) % 2147483647) / 2147483647;
    const pick = (a) => a[Math.floor(rnd() * a.length)];
    const centers = Array.from({ length: 34 }, (_, i) => {
      const gov = pick(Object.keys(govs));
      return { name: `مركز ${names[i % names.length]} للدهانات${i >= names.length ? ` ${Math.floor(i / names.length) + 1}` : ''}`, gov, region: pick(govs[gov]), sup: pick(['أ. سيد', 'أ. هاني', 'أ. وليد', 'أ. شريف', '']), rep: pick(reps), q: rnd() };
    });
    const out = [];
    ['2026-09', '2026-10', '2026-11', '2026-12'].forEach((period, pi) => {
      centers.forEach((c, i) => {
        if (rnd() < 0.12) return;
        const r = { id: `${period}-${i}`, period, center_name: c.name, governorate: c.gov, region: c.region, supervisor: c.sup, evaluator_name: c.rep };
        SECTIONS.forEach((s) => {
          const p = s.key === 'product_display' ? 0.45 : (0.05 + c.q * 0.25) * (1 - pi * 0.08);
          r[s.key] = s.options.filter(() => rnd() < p);
        });
        r.updated_at = new Date(Date.UTC(+period.slice(0, 4), +period.slice(5) - 1, 1 + (i % 27), 8 + (i % 9), 15)).toISOString();
        out.push(r);
      });
    });
    return out;
  }

  boot();
})();
