/* MyMoney phone app – reads data.json that Excel (AppLink macro) pushes to a private
   GitHub repo, and writes phone entries to inbox/<id>.json for Excel to import. */
'use strict';

/* ---------------- storage ---------------- */
const LS = {
  get(k, d) { try { const v = localStorage.getItem('mm.' + k); return v == null ? d : JSON.parse(v); } catch (e) { return d; } },
  set(k, v) { try { localStorage.setItem('mm.' + k, JSON.stringify(v)); } catch (e) { /* storage full or blocked */ } },
  del(k) { try { localStorage.removeItem('mm.' + k); } catch (e) {} },
};
const state = {
  cfg: LS.get('cfg', null),          // {owner, repo, token, branch}
  data: LS.get('data', null),        // snapshot from Excel
  fetchedAt: LS.get('fetchedAt', null),
  sheets: LS.get('sheets', null),
  plan: LS.get('plan', null),
  retireSaved: LS.get('retireSaved', null), retireEdit: null, codeFixes: LS.get('codeFixes', { fixes: [] }), pcode: null,          // net-pay plan {savings, limits:{cat:amt}}
  budgetMode: LS.get('budgetMode', 'plan'), planEdit: null,   // every sheet as Excel shows it
  sheet: null, sheetQ: '', choice: {},   // choice[sheet] = {label, v}
  sheetMode: ['fold', 'tiles', 'table'].includes(LS.get('sheetMode2', 'fold')) ? LS.get('sheetMode2', 'fold') : 'fold', fold: {},
  pending: LS.get('pending', []),    // [{id, sha, entry}] in GitHub inbox, not yet in Excel data
  outbox: LS.get('outbox', []),      // entries saved offline, not uploaded yet
  tab: 'home', lastError: null, syncing: false, stack: [], lastTab: 'home', goingBack: false,
  tx: { q: '', type: 'All', year: 'All', month: 'All', cat: 'All', limit: 100 },
  add: null,
  trades: LS.get('trades', []), tradeDels: LS.get('tradeDels', []),     // buys/sells saved on the phone (trades/*.json), not yet in Excel
  prices: LS.get('prices', null),   // prices.json from the daily GitHub price check
  trade: null,
  balSaved: LS.get('balSaved', null), mfh: LS.get('mfh', null), plats: LS.get('plats', null), gainsFy: null, pfEdit: null, loansSaved: LS.get('loansSaved', null), loanEdit: null,
  docs: Object.assign({ sips: [], bills: [], goals: [] }, LS.get('docs', {})), docEdit: null,   // app/*.json in the data repo
  history: LS.get('history', null), benchmark: LS.get('benchmark', null),  // history.json: daily value of funds and stocks
  locked: false,
  recats: LS.get('recats', []), recat: null,   // category changes waiting for Excel (recat/*.json)   // PF / PPF figures saved on the phone (settings/balances.json)
};

/* ---------------- GitHub ---------------- */
const GH = {
  url(path, withRef) {
    const c = state.cfg;
    return `https://api.github.com/repos/${encodeURIComponent(c.owner)}/${encodeURIComponent(c.repo)}/contents/${path}` +
      (withRef ? `?ref=${encodeURIComponent(c.branch || 'main')}` : '');
  },
  _pre: null,           // small files fetched together in one request (see prefetch)
  async prefetch(paths) {
    const c = state.cfg, br = c.branch || 'main', q = paths.map((p, i) => `f${i}: object(expression: ${JSON.stringify(br + ':' + p)}) { ... on Blob { text isTruncated } }`).join('\n');
    try {
      const r = await fetch('https://api.github.com/graphql', { method: 'POST', cache: 'no-store', headers: { Authorization: 'Bearer ' + c.token, 'Content-Type': 'application/json' },
        body: JSON.stringify({ query: `query($o: String!, $n: String!) { repository(owner: $o, name: $n) { ${q} } }`, variables: { o: c.owner, n: c.repo } }) });
      if (!r.ok) return; const j = await r.json(), repo = j && j.data && j.data.repository; if (!repo) return;
      const m = new Map(); paths.forEach((p, i) => { const b = repo['f' + i]; if (b === null) m.set(p, null); else if (b && !b.isTruncated && typeof b.text === 'string') m.set(p, b.text); });
      this._pre = m;
    } catch (e) { this._pre = null; }       // fall back to one request per file
  },
  async call(method, path, { body, raw } = {}) {
    if (method === 'GET' && raw && this._pre && this._pre.has(path)) { const t = this._pre.get(path); return t === null ? new Response('', { status: 404 }) : new Response(t, { status: 200, headers: { 'Content-Type': 'application/json' } }); }
    if (method !== 'GET' && state.cfg && state.cfg.viewOnly) throw new AppError('This phone is view-only – changes are made on the owner’s phone.');
    const res = await fetch(this.url(path, method === 'GET'), {
      method, cache: method === 'GET' ? 'no-cache' : 'no-store',   // GET: the phone asks GitHub "changed?" and reuses its copy when not (no full re-download)
      headers: {
        Authorization: 'Bearer ' + state.cfg.token,
        Accept: raw ? 'application/vnd.github.raw+json' : 'application/vnd.github+json',
        ...(body ? { 'Content-Type': 'application/json' } : {}),
      },
      body: body ? JSON.stringify(body) : undefined,
    });
    return res;
  },
  async getData() {
    const r = await this.call('GET', 'data.json', { raw: true });
    if (r.status === 404) throw new AppError('No data yet. In Excel, press Alt+F8 and run AppLinkNow once.');
    if (!r.ok) throw httpError(r.status);
    return r.json();
  },
  async getSheets() {
    const r = await this.call('GET', 'sheets.json', { raw: true });
    if (r.status === 404) return null;
    if (!r.ok) throw httpError(r.status);
    return r.json();
  },
  async listInbox() {
    const r = await this.call('GET', 'inbox');
    if (r.status === 404) return [];
    if (!r.ok) throw httpError(r.status);
    const arr = await r.json();
    return Array.isArray(arr) ? arr.filter(f => f.type === 'file' && /\.json$/.test(f.name)) : [];
  },
  async getEntry(path) {
    const r = await this.call('GET', path, { raw: true });
    if (!r.ok) throw httpError(r.status);
    return r.json();
  },
  async putEntry(entry) {
    const r = await this.call('PUT', `inbox/${entry.id}.json`, { body: {
      message: `Phone entry ${entry.id}`, branch: state.cfg.branch || 'main',
      content: b64(JSON.stringify(entry, null, 1)) } });
    if (!r.ok) throw httpError(r.status);
    const j = await r.json();
    return j.content && j.content.sha;
  },
  async deleteEntry(id, sha) {
    const r = await this.call('DELETE', `inbox/${id}.json`, { body: {
      message: `Phone entry removed ${id}`, branch: state.cfg.branch || 'main', sha } });
    if (!r.ok && r.status !== 404) throw httpError(r.status);
  },
  async sha(path) {
    const r = await this.call('GET', path);
    if (r.status === 404) return null;
    if (!r.ok) throw httpError(r.status);
    const j = await r.json(); return j.sha;
  },
  async putJson(path, obj, message) {
    for (let i = 0; i < 4; i++) {          // the file changed since we read it (another save, another phone, GitHub catching up): read it again and retry
      const sha = await this.sha(path);
      const r = await this.call('PUT', path, { body: { message, branch: state.cfg.branch || 'main', content: b64(JSON.stringify(obj, null, 1)), ...(sha ? { sha } : {}) } });
      if (r.ok) return;
      if ((r.status === 409 || r.status === 422) && i < 3) { await new Promise(res => setTimeout(res, 600 * (i + 1))); continue; }
      throw httpError(r.status);
    }
  },
  async putMany(files, message) {          // several files in ONE commit: [{path, obj}]
    const c = state.cfg, br = c.branch || 'main', base = `https://api.github.com/repos/${encodeURIComponent(c.owner)}/${encodeURIComponent(c.repo)}/git`;
    if (c.viewOnly) throw new AppError('This phone is view-only – changes are made on the owner’s phone.');
    const api = async (method, url, body) => { const r = await fetch(base + url, { method, cache: 'no-store', headers: { Authorization: 'Bearer ' + c.token, Accept: 'application/vnd.github+json', ...(body ? { 'Content-Type': 'application/json' } : {}) }, body: body ? JSON.stringify(body) : undefined }); if (!r.ok) throw httpError(r.status); return r.json(); };
    for (let attempt = 0; attempt < 3; attempt++) {
      const ref = await api('GET', `/ref/heads/${encodeURIComponent(br)}`), head = ref.object.sha, cm = await api('GET', `/commits/${head}`);
      const tree = await api('POST', '/trees', { base_tree: cm.tree.sha, tree: files.map(f => ({ path: f.path, mode: '100644', type: 'blob', content: JSON.stringify(f.obj, null, 1) })) });
      const nc = await api('POST', '/commits', { message, tree: tree.sha, parents: [head] });
      try { await api('PATCH', `/refs/heads/${encodeURIComponent(br)}`, { sha: nc.sha }); return; } catch (e) { if (attempt === 2) throw e; }   // someone else pushed: try again on top
    }
  },
  async remove(path, message) {
    const sha = await this.sha(path); if (!sha) return;
    const r = await this.call('DELETE', path, { body: { message, branch: state.cfg.branch || 'main', sha } });
    if (!r.ok && r.status !== 404) throw httpError(r.status);
  },
  async exists(path) { const r = await this.call('GET', path); return r.ok; },
  async testRepo() {
    const c = state.cfg;
    const r = await fetch(`https://api.github.com/repos/${encodeURIComponent(c.owner)}/${encodeURIComponent(c.repo)}`,
      { cache: 'no-store', headers: { Authorization: 'Bearer ' + c.token, Accept: 'application/vnd.github+json' } });
    if (!r.ok) throw httpError(r.status);
    return r.json();
  },
};
class AppError extends Error {}
function httpError(st) {
  if (st === 401) return new AppError('GitHub rejected the token (401). Open ⚙ and paste a new token.');
  if (st === 403) return new AppError('GitHub refused (403). The token needs “Contents: Read and write” on the data repo.');
  if (st === 404) return new AppError('GitHub can’t find the repo (404). Check the names in ⚙ and that the token can see it.');
  if (st === 409 || st === 422) return new AppError(`GitHub reported a conflict (${st}). Try again.`);
  return new AppError(`GitHub returned an error (${st}).`);
}
function b64(str) {
  const bytes = new TextEncoder().encode(str);
  let bin = '';
  for (let i = 0; i < bytes.length; i += 0x8000) bin += String.fromCharCode.apply(null, bytes.subarray(i, i + 0x8000));
  return btoa(bin);
}

/* ---------------- data helpers ---------------- */
const _tblMemo = new WeakMap();             // a table's rows as objects, built once per downloaded data.json
function tbl(name) {
  const t = state.data && state.data.tables && state.data.tables[name];
  if (!t) return [];
  let rows = _tblMemo.get(t); if (!rows || rows._n !== t.rows.length) { rows = t.rows.map(r => Object.fromEntries(t.cols.map((c, i) => [c, r[i]]))); rows._n = t.rows.length; _tblMemo.set(t, rows); }
  if (name === 'AppRecent' && state.archT) {                     // older years, once loaded (Transactions, Year review, reports…)
    const a = state.archT; let all = _tblMemo.get(a);
    if (!all || all._live !== rows) { all = rows.concat(a.rows.map(r => Object.fromEntries(a.cols.map((c, i) => [c, r[i]])))); all._live = rows; _tblMemo.set(a, all); }
    return all.slice();
  }
  return rows.slice();
}
function kpis() {
  const m = {};
  tbl('AppKPIs').forEach(r => { m[r.Key] = r.Value; });
  return m;
}
const n = v => (typeof v === 'number' && isFinite(v)) ? v : (v === '' || v == null ? NaN : Number(v));
const inrFmt = new Intl.NumberFormat('en-IN', { maximumFractionDigits: 0 });
function inr(v, sign) {
  v = n(v); if (!isFinite(v)) return '–';
  const s = '₹' + inrFmt.format(Math.abs(Math.round(v)));
  if (v < 0) return '-' + s;
  return (sign && v > 0 ? '+' : '') + s;
}
function cr(v) {
  v = n(v); if (!isFinite(v)) return '–';
  if (Math.abs(v) >= 1e7) return '₹' + (v / 1e7).toFixed(1) + ' Cr';
  if (Math.abs(v) >= 1e5) return '₹' + (v / 1e5).toFixed(1) + ' L';
  return inr(v);
}
const pct = v => isFinite(n(v)) ? (n(v) * 100).toFixed(1).replace(/\.0$/, '') + '%' : '–';
function pDate(s) { if (!s) return null; const [y, m, d] = String(s).slice(0, 10).split('-').map(Number); return new Date(y, m - 1, d || 1); }
const MON = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
const MONF = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
const fDay = d => d ? `${d.getDate()} ${MON[d.getMonth()]} ${d.getFullYear()}` : '';
const fMon = d => d ? `${MON[d.getMonth()]} ${d.getFullYear()}` : '';
function isoToday() { const d = new Date(); return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`; }
function esc(s) { return String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c])); }
function tone(s) { s = String(s || ''); return /^[✓✅]/.test(s) ? 'good' : /^⚠/.test(s) ? (/Fix|Short|Runs out|off by|overdue/i.test(s) ? 'bad' : 'warn') : ''; }

/* Make bank details readable: "bank: {SBI} UPI/DR/123/SWIGGY/ICIC/... [key]" -> "Swiggy" */
function describe(t, raw) {
  let d = String(t.Details || '');
  const bank = (d.match(/^bank:\s*\{([^}]*)\}/i) || [])[1] || '';
  d = d.replace(/^bank:\s*(\{[^}]*\})?\s*/i, '').replace(/\s*\[[^\]]*\]\s*$/, '');
  const app = (d.match(/\s*app#([A-Za-z0-9-]+)\s*$/) || [])[1] || '';
  d = d.replace(/\s*app#[A-Za-z0-9-]+\s*$/, '');
  let title = d;
  const upi = d.match(/UPI\/(?:DR|CR)\/\d+\/([^/]+)/i) || d.match(/UPI-([A-Za-z][A-Za-z .]{2,})/);
  if (upi) title = upi[1];
  title = title.replace(/\s+/g, ' ').trim();
  if (!raw && upi) { const nk = nickOf(title); if (nk) title = nk; }
  if (/^[A-Z0-9 .&\-]+$/.test(title) && title.length > 3) title = title.toLowerCase().replace(/\b\w/g, c => c.toUpperCase());
  if (!title || /^from payslip/i.test(title)) title = t.Category || 'Entry';
  if (title.length > 42) title = title.slice(0, 40) + '…';
  let src = String(t.Source || '');
  src = bank || (src.startsWith('Bank Statement - ') ? src.slice(17) : src);
  if (app) src = 'Phone entry';
  return { title, src, app };
}

/* ---------------- sync ---------------- */
async function sync(opts = {}) {
  if (!state.cfg || state.syncing) return;
  state.syncing = true; document.getElementById('btn-sync').classList.add('spin');
  try {
    await flushOutbox();
    const shP = GH.getSheets().catch(() => null);   // both big files download together
    const data = await GH.getData();
    state.data = data; state.fetchedAt = new Date().toISOString(); state.lastError = null;
    LS.set('data', data); LS.set('fetchedAt', state.fetchedAt);
    const sh = await shP; if (sh) { state.sheets = sh; LS.set('sheets', sh); }
    render();                                   // show the main figures straight away; the rest loads together
    await GH.prefetch(['plan.json', 'prices.json', 'benchmark.json', 'history.json', 'settings/retirement.json', 'settings/codes.json', 'settings/loans.json', 'settings/balances.json',
      'settings/inputs.json', 'settings/sideincome.json', 'settings/tidy.json', 'settings/platforms.json', 'rulestidy.json', ...Object.values(DOCS)]);
    try {
    await Promise.all([
      (async () => {
      try { const r = await GH.call('GET', 'plan.json', { raw: true }); if (r.ok) { state.plan = await r.json(); LS.set('plan', state.plan); } } catch (e) { /* plan is optional */ }
      })(),
      (async () => {
      try { const r = await GH.call('GET', 'settings/retirement.json', { raw: true }); if (r.ok) { state.retireSaved = await r.json(); LS.set('retireSaved', state.retireSaved); } } catch (e) { /* optional */ }
      })(),
      (async () => {
      try { const r = await GH.call('GET', 'settings/codes.json', { raw: true }); if (r.ok) { state.codeFixes = await r.json(); LS.set('codeFixes', state.codeFixes); } } catch (e) { /* optional */ }
      })(),
      (async () => {
      try { const r = await GH.call('GET', 'settings/loans.json', { raw: true }); if (r.ok) { state.loansSaved = await r.json(); LS.set('loansSaved', state.loansSaved); } } catch (e) { /* optional */ }
      })(),
      (async () => {
      try { const r = await GH.call('GET', 'settings/balances.json', { raw: true }); if (r.ok) { state.balSaved = await r.json(); LS.set('balSaved', state.balSaved); } } catch (e) { /* optional */ }
      })(),
      (async () => {
      try { const r = await GH.call('GET', 'prices.json', { raw: true }); if (r.ok) { state.prices = await r.json(); LS.set('prices', state.prices); } } catch (e) { /* optional */ }
      })(),
      (async () => {
      try { const r = await GH.call('GET', 'benchmark.json', { raw: true }); if (r.ok) { state.benchmark = await r.json(); LS.set('benchmark', state.benchmark); } } catch (e) { /* optional */ }
      })(),
      (async () => {
      try { await refreshTrades(); } catch (e) { /* optional */ }
      })(),
      (async () => {
      try { const r = await GH.call('GET', 'tradedel'); if (r.status === 404) state.tradeDels = []; else if (r.ok) { const fl = (await r.json()).filter(f => /\.json$/.test(f.name)), known = Object.fromEntries(state.tradeDels.map(d => [d.id, d])), out = [];
        for (const f of fl) { const id = f.name.replace(/\.json$/, ''); let d = known[id]; if (!d) { try { d = { id, entry: await GH.getEntry(f.path) }; } catch (e) { continue; } } out.push(d); } state.tradeDels = out; }
        LS.set('tradeDels', state.tradeDels); } catch (e) { /* optional */ }
      })(),
      (async () => {
      await loadDocs();
      })(),
      (async () => {
      try { await refreshRecats(); } catch (e) { /* optional */ }
      })(),
      (async () => {
      try { const r = await GH.call('GET', 'history.json', { raw: true }); if (r.ok) { state.history = await r.json(); LS.set('history', state.history); } } catch (e) { /* optional */ }
      })(),
      (async () => {
      try { const r = await GH.call('GET', 'settings/inputs.json', { raw: true }); if (r.ok) { state.inputsDoc = await r.json(); LS.set('inputsDoc', state.inputsDoc); } } catch (e) { /* optional */ }
      try { const r = await GH.call('GET', 'rulestidy.json', { raw: true }); if (r.ok) { state.tidy = await r.json(); LS.set('tidy', state.tidy); } } catch (e) { /* optional */ }
      try { const r = await GH.call('GET', 'settings/tidy.json', { raw: true }); if (r.ok) { state.tidyReq = await r.json(); LS.set('tidyReq', state.tidyReq); } } catch (e) { /* optional */ }
      })(),
      (async () => {
      try { const r = await GH.call('GET', 'settings/sideincome.json', { raw: true }); if (r.ok) { state.side = await r.json(); LS.set('side', state.side); } } catch (e) { /* optional */ }
      })(),
      (async () => {
      try { const r = await GH.call('GET', 'settings/platforms.json', { raw: true }); if (r.ok) { state.plats = await r.json(); LS.set('plats', state.plats); } } catch (e) { /* optional */ }
      })(),
      (async () => {
      try { const r = await GH.call('GET', 'mfholdings.json', { raw: true }); if (r.ok) { state.mfh = await r.json(); LS.set('mfh', state.mfh); } } catch (e) { /* optional */ }
      })()
    ]);
    } finally { GH._pre = null; }
    await refreshPending();
    try { await autoEmi(); } catch (e) { /* optional */ }
    if (opts.toast) toast('Up to date');
  } catch (e) {
    console.error('sync failed', e);
    if (!(e instanceof AppError) && !opts.retried && navigator.onLine !== false) {     // one quiet retry – a dropped connection usually works the second time
      state.syncing = false; document.getElementById('btn-sync').classList.remove('spin'); await new Promise(r => setTimeout(r, 2500)); return sync({ ...opts, retried: true });
    }
    const why = e && (e.name === 'TypeError' && /fetch|network|load/i.test(e.message || '') ? 'no connection to GitHub' : `${e.name || 'Error'}: ${String(e.message || e).slice(0, 120)}`);
    state.lastError = (e instanceof AppError) ? e.message
      : (navigator.onLine === false ? 'You’re offline – showing the last data loaded.' : `Couldn’t refresh – showing the last data loaded. (${why}) Tap ⟳ to try again.`);
  } finally {
    state.syncing = false; document.getElementById('btn-sync').classList.remove('spin');
    render();
  }
}
function importedIds() {
  const s = new Set();
  tbl('AppRecent').forEach(t => { const m = String(t.Details || '').match(/app#([A-Za-z0-9-]+)/); if (m) s.add(m[1]); });
  return s;
}
async function refreshPending() {
  const files = await GH.listInbox();
  const done = importedIds();
  const known = Object.fromEntries(state.pending.map(p => [p.id, p]));
  const out = [];
  for (const f of files) {
    const id = f.name.replace(/\.json$/, '');
    if (done.has(id)) continue;                         // already in Excel, waiting for a save to clear
    let p = known[id];
    if (!p || p.sha !== f.sha) {
      try { p = { id, sha: f.sha, entry: await GH.getEntry(f.path) }; } catch (e) { continue; }
    }
    out.push(p);
  }
  state.removing = out.filter(p => p.entry && p.entry.remove).map(p => String(p.entry.remove));   // phone entries Excel will delete
  state.pending = out.filter(p => !(p.entry && p.entry.remove)); LS.set('pending', state.pending); LS.set('removing', state.removing);
}
async function flushOutbox() {
  if (!state.outbox.length) return;
  const left = [];
  for (const e of state.outbox) {
    try { const sha = await GH.putEntry(e); state.pending.push({ id: e.id, sha, entry: e }); }
    catch (err) { left.push(e); }
  }
  state.outbox = left; LS.set('outbox', left); LS.set('pending', state.pending);
  if (left.length) throw new AppError(`${left.length} entr${left.length === 1 ? 'y is' : 'ies are'} still waiting to upload.`);
}

/* ---------------- render ---------------- */
const TITLES = { specstocks: 'Speculative stocks', sipgrow: 'SIP step-up planner', holidays: 'Holidays & leave planner', income: 'Income wallet', wallet: 'Wallet Score & life stage', yearplan: 'Year money plan',  stockwatch: 'Stock watch',    ask: 'Ask your money', balance: 'Bank balance ahead', whyover: 'Why over the limit?', alertset: 'Phone alerts',  moneydate: 'Monthly money date',   wrapped: 'Money Wrapped',  rentplan: 'Rent planner',  paycal: 'Bill-pay calendar', dips: 'Price-drop watch',  homeloan: 'Home loan readiness', car: 'Car planner', whatif: 'What if…', fundrev: 'Fund review', famtx: 'Family money', earned: 'Salary to date', credit: 'Credit score', yearend: 'Year-end checklist', moneyin: 'Money in', mplan: 'Money plan', subplan: 'Subscription plan',  tidy: 'Tidy category rules', lic: 'Is LIC worth it?', subcheck: 'Subscriptions', newpay: 'Sort UPI', spends: 'Top payees', afford: 'Can I afford it?', rent: 'Rent receipts',  home: 'MyMoney', worth: 'Wealth', salary: 'Salary', money: 'Expenses', invest: 'Investment', tx: 'All transactions', add: 'Add transaction', budget: 'Net-pay plan', future: 'Retirement', trade: 'Add buy / sell', pfedit: 'Update PF / PPF', sips: 'SIPs', bills: 'Bills', goals: 'Goals', tax: 'Tax & 80C', report: 'Monthly report', coaching: 'Coaching earnings', import: 'Import holdings', lockset: 'Lock, look and this phone', recat: 'Change category', loans: 'Loans', cover: 'Insurance',  sort: 'Sort UPI', shared: 'Shared expenses',    subs: 'Subscriptions', nospend: 'No-spend days',   dupes: 'Possible duplicates', check: 'Data health check',  gains: 'Capital gains', overlap: 'Fund overlap', divs: 'Dividends', restore: 'Backups', ccards: 'Credit cards', holdings: 'Funds and stocks', pcode: 'Change price code', coverage: 'Statements and payslips', mix: 'Rebalance', alerts: 'Price alerts', others: 'FD / NPS / SGB', regime: 'Tax regime & advance tax', emergency: 'Emergency info', documents: 'Documents',  tools: 'All tools',  settings: 'Settings', more: 'More',  };
const NAV_OF = { specstocks: 'invest', sipgrow: 'invest', holidays: 'home', future: 'worth', salary: 'income', wallet: 'home', wallet: 'home', yearplan: 'home',  stockwatch: 'invest',    ask: 'home', balance: 'money', whyover: 'money', alertset: 'home',  moneydate: 'home',   wrapped: 'home',  rentplan: 'money',  paycal: 'money', dips: 'invest',  homeloan: 'worth', car: 'worth', whatif: 'home', fundrev: 'invest', famtx: 'money', earned: 'income', credit: 'worth', yearend: 'home', moneyin: 'income', mplan: 'money', subplan: 'money',  tidy: 'home', lic: 'worth', subcheck: 'money', newpay: 'money', spends: 'money', afford: 'money', rent: 'invest',  trade: 'invest', gains: 'invest', overlap: 'invest', divs: 'invest', restore: 'home',  ccards: 'money', holdings: 'invest', pcode: 'invest', pfedit: 'invest', sips: 'invest', tax: 'invest', import: 'invest', bills: 'money', goals: 'worth', report: 'home', coaching: 'income', lockset: 'home', recat: 'money', loans: 'money', cover: 'worth',  sort: 'money', shared: 'money',    subs: 'money', nospend: 'money',   dupes: 'money', check: 'home', coverage: 'home', mix: 'invest', alerts: 'invest', others: 'invest', regime: 'invest', emergency: 'worth', documents: 'worth',  tools: 'home',  tx: 'money', budget: 'money', add: 'money',  more: 'home', settings: 'home' };
function render() {
  if (state.tab === 'health') state.tab = 'wallet';
  if (state.tab === 'milestones') state.tab = 'worth';          // old screens: Money health → Wallet Score, Milestones → Wealth
  const v = document.getElementById('view');
  const t = document.getElementById('screen-title'), av = document.getElementById('avatar');
  if (state.tab === 'home' && state.data) {
    const nm = userName();
    const hr = new Date().getHours(), greet = hr < 12 ? 'Good morning' : hr < 17 ? 'Good afternoon' : 'Good evening';
    t.innerHTML = `<span class="hi">${greet}</span>Hi, ${esc(nm.split(/\s+/)[0])}`;
    av.hidden = false; av.textContent = nm.split(/\s+/).map(w => w[0]).join('').slice(0, 2).toUpperCase();
  } else { t.textContent = state.tab === 'sheet' ? state.sheet : TITLES[state.tab]; av.hidden = true; }
  document.querySelectorAll('.tab').forEach(b => b.classList.toggle('active', b.dataset.tab === (NAV_OF[state.tab] || state.tab)));
  document.querySelectorAll('.tab[data-tab]').forEach(b => { const al = famAllowed(), t = b.dataset.tab; b.hidden = isViewer() && !(al.includes(t) || (t === 'worth' && al.includes('future')) || (t === 'income' && al.includes('salary'))); });
  if (state.lastTab !== state.tab) { if (!state.goingBack && !MAIN_TABS.includes(state.tab)) state.stack.push(state.lastTab); if (MAIN_TABS.includes(state.tab)) state.stack = []; state.stack = state.stack.slice(-20); state.lastTab = state.tab; }
  state.goingBack = false;
  const bb = document.getElementById('btn-back'); if (bb) bb.hidden = MAIN_TABS.includes(state.tab) || state.tab === 'settings' && !state.cfg;
  renderFreshness();
  if (!state.cfg && state.tab !== 'settings') state.tab = 'settings';
  if (state.tab === 'settings') { v.innerHTML = viewSettings(); bindSettings(); return; }
  if (!state.data) {
    v.innerHTML = `<div class="empty">${state.syncing ? 'Loading your data…' : esc(state.lastError || 'No data loaded yet.')}<br><br>
      <button class="secondary" onclick="sync({toast:true})">Try again</button></div>`;
    return;
  }
  if (state.docEdit && state.docEdit.kind !== state.tab) state.docEdit = null;
  document.body.classList.toggle('viewer', isViewer());
  if (isViewer() && !viewerMay(state.tab)) state.tab = famAllowed()[0] || 'home';
  document.body.dataset.tab = state.tab;
  const views = { home: viewHomeSimple, specstocks: viewSpecStocks, sipgrow: viewSipGrow, holidays: viewHolidays, income: viewIncome, wallet: viewWallet, yearplan: viewYearPlan,  stockwatch: viewStockWatch,    ask: viewAsk, balance: viewBalance, whyover: viewWhyOver, alertset: viewAlertSet,  moneydate: viewMoneyDate,   wrapped: viewWrapped,  rentplan: viewRentPlan,  paycal: viewPayCal, dips: viewDips,  homeloan: viewHomeLoan, car: viewCar, whatif: viewWhatIf, fundrev: viewFundRev,  famtx: viewFamTx, earned: viewEarned, credit: viewCredit, yearend: viewYearEnd, moneyin: viewMoneyIn, mplan: viewMoneyPlan, subplan: () => viewDocKind('subplan'),  tidy: viewTidy, lic: viewLic, subcheck: viewSubsAll, newpay: viewSort, spends: viewSpends, afford: viewAfford, rent: viewRent,  worth: viewWorth, salary: viewSalary, money: viewMoney, invest: viewInvest, tx: viewTx, add: viewAdd, budget: viewBudget, future: viewFuture, more: viewMore,  trade: viewTrade, pfedit: viewPfEdit, sips: viewSips, bills: viewBills, goals: viewGoals, tax: viewTax, report: viewReport, coaching: viewCoaching, import: viewImport, lockset: viewLockSettings, recat: viewRecat, loans: viewLoans, cover: viewCover,  sort: viewSort, shared: viewShared,    subs: viewSubsAll, nospend: viewNoSpend,   dupes: viewDupes, check: viewCheck,  gains: viewGains, overlap: viewOverlap, divs: viewDivs, restore: viewRestore, ccards: viewCards, holdings: viewHoldings, pcode: viewPcode, coverage: viewCoverage,
    mix: viewMix, alerts: () => viewLongTerm() + viewDocKind('alerts'), others: () => viewInvestFds() + viewDocKind('others'), regime: viewRegime, emergency: viewEmergency, efund: () => viewEfMerged(worthNow()), yr2026: () => viewYearReview(), payday: () => viewPayday(), homelayout: () => viewHomeLayout(), screens: () => viewScreens(), saving: () => viewSaving(), warrantyv: () => viewWarrantyV(), spendcal: () => viewSpendCal(), shops: () => viewShops(), refunds: () => viewRefunds(), deposits: () => viewDeposits(), documents: () => viewDocKind('documents'),  tools: viewTools,  };
  v.innerHTML = (state.searchOpen ? homeSearchBox() : '') + helpPanel() + (state.tab === 'home' ? staleBanner() : '') + subnav() + chartBlock(state.tab) + (state.tab === 'home' && !isViewer() ? (() => { try { return homeWalletGrid(); } catch (e) { return ''; } })() : '') + views[state.tab]();
  { const hb = document.getElementById('btn-help'); if (hb) { hb.hidden = !HELP[state.tab]; hb.classList.toggle('on', !!state.helpOpen); } }
  if (state.tab === 'more' || state.tab === 'sheet' || state.tab === 'sheets') bindSheets();
  if (state.tab === 'tx') bindTx();
  if (state.tab === 'add') bindAdd();
  if (state.tab === 'budget') bindBudget();
  if (state.tab === 'salary') bindSalary();
  if (state.tab === 'money') bindMoney();
  if (state.tab === 'invest' || state.tab === 'holdings') bindInvest();
  if (state.tab === 'trade') bindTrade();
  if (state.tab === 'pfedit') bindPfEdit();
  if (state.tab === 'sips' && !state.docEdit) bindSipPlan();
  if (state.tab === 'moneyin') bindMoneyIn();
  if (state.tab === 'credit') bindCredit();
  if (state.tab === 'yearend') bindYearEnd();
  if (state.tab === 'famtx') bindFamTx();
  if (state.tab === 'ccards' && !state.ccEdit) cardsRollDue();
  if (state.tab === 'alertset') bindAlertSet();
  if (state.tab === 'car') bindCar();
  if (state.tab === 'paycal') bindPayCal();
  if (state.tab === 'tools') bindToolsSearch();
  if (state.tab === 'moneydate') bindMoneyDate();
  if (state.tab === 'wrapped') bindWrapped();
  if (state.tab === 'rentplan') bindRentPlan();
  if (state.tab === 'dips') bindDips();
  if (state.tab === 'homeloan') bindHomeLoan();
  if (state.tab === 'sipgrow') bindSipGrow();
  if (state.tab === 'holidays') bindHolidays();
  if (state.tab === 'whatif') bindWhatIf();
  if (state.tab === 'fundrev') bindFundRev();
  if (state.tab === 'moneyin' || state.tab === 'home' || state.tab === 'mplan') bindSplit();
  if (state.tab === 'home' || state.searchOpen) bindHomeSearch();
  bindStepUp();
  if (state.tab === 'loans') bindLoanPayoff();
  document.querySelectorAll('[data-mi-done]').forEach(b => b.onclick = () => markIncomeDone([b.dataset.miDone], true));
  if (['sips', 'bills', 'goals', 'cards', 'others', 'documents', 'alerts', 'subplan'].includes(state.tab)) { if (state.docEdit) bindDocForm(state.tab); else bindDocList(state.tab); if (state.tab === 'goals' && !state.docEdit) { bindGoals(); bindEduCalc(); } }
  if (state.tab === 'subs' || state.tab === 'subcheck') { bindSubs(); bindSubsCheck(); }
  if (state.tab === 'nospend') bindNoSpend();
  if (state.tab === 'dupes') bindDupes();
  if (state.tab === 'mix') bindMix();
  if (state.tab === 'regime') bindRegime();
  if (state.tab === 'emergency') bindEmergency();
  if (state.tab === 'report') { bindReport(); document.querySelectorAll('[data-rp-pdf]').forEach(b => b.onclick = async () => { try { const r = await GH.call('GET', 'reports/' + b.dataset.rpPdf, { raw: true }); if (!r.ok) throw new Error('Couldn’t download'); const u = URL.createObjectURL(await r.blob()); window.open(u, '_blank'); } catch (e) { toast(e.message || 'Couldn’t download'); } }); }
  if (state.tab === 'coaching') bindCoaching();
  if (state.tab === 'import') bindImport();
  if (state.tab === 'pcode') bindPcode();
  if (state.tab === 'lockset') bindLockSettings();
  if (state.tab === 'recat') bindRecat();
  if (state.tab === 'loans') bindLoans();
  if (state.tab === 'ccards') bindCards();
  if (state.tab === 'gains') bindGains();
  if (state.tab === 'overlap') { const b = document.querySelector('[data-ovall]'); if (b) b.onclick = () => { state.ovAll = !state.ovAll; render(); }; }
  if (state.tab === 'restore') bindRestore();
  if (state.tab === 'worth' || state.tab === 'efund') bindWorth();
  if (state.tab === 'cover') { bindCover(); bindCoverGap(); }
  if (state.tab === 'sort') bindSort();
  if (state.tab === 'spends') bindSpends();
  if (state.tab === 'newpay' || state.tab === 'sort') bindNewPayees();
  if (state.tab === 'lic') bindLic();
  if (state.tab === 'tidy') bindTidy();

  if (state.tab === 'afford') bindAfford();
  if (state.tab === 'rent') bindRent();
  if (state.tab === 'shared') bindShared();
  if (state.tab === 'coaching') { bindCoachingMoney(); bindSideIncome(); }
  document.querySelectorAll('[data-sheet-open]').forEach(b => b.onclick = () => { state.sheet = b.dataset.sheetOpen; state.sheetQ = ''; state.tab = 'sheet'; window.scrollTo(0, 0); render(); });
  if (state.tab === 'future') {
    if (state.retireEdit) bindRetireEdit();
    document.querySelectorAll('[data-q]').forEach(inp => inp.oninput = () => {
      const t = state.retireTry; t.x[inp.dataset.q] = Number(inp.value);
      if (t.x.retire <= t.x.age) t.x.retire = t.x.age + 1;
      document.getElementById('rqv-retire').textContent = t.x.retire + ' years';
      document.getElementById('rqv-invest').textContent = inr(t.x.invest);
      document.getElementById('rt-card').innerHTML = retireCard(t.x, t.b);
      { const rp = document.getElementById('rt-path'); if (rp) rp.innerHTML = retirePathChart(t.x, t.b); }
      const base = { ...retireInputs().x, invest: Math.round(sipTotalNow(true)) || retireInputs().x.invest, ...(state.retireSaved && state.retireSaved.values ? state.retireSaved.values : {}) };
      document.getElementById('rq-save').hidden = t.x.retire === base.retire;
    });
    const qs = document.getElementById('rq-save');
    if (qs) qs.onclick = async () => {
      qs.disabled = true; qs.textContent = 'Saving…';
      const t = state.retireTry, v = {}; RETIRE_FIELDS.filter(f => f.row).forEach(f => { v[f.k] = t.x[f.k]; });
      const saved = { id: 'r' + Date.now().toString(36), values: v, savedAt: new Date().toISOString() };
      try { await GH.putJson('settings/retirement.json', saved, 'Retirement plan from the app'); state.retireSaved = saved; LS.set('retireSaved', saved); toast('Retirement plan saved in the app'); }
      catch (err) { toast(err.message || 'Couldn’t reach GitHub – try again'); }
      render();
    };
    const ed = document.getElementById('rp-edit');
    if (ed) ed.onclick = () => { const t = state.retireTry; state.retireEdit = { x: { ...t.x }, b: t.b }; render(); window.scrollTo(0, 0); };
  }
  const cm = document.querySelector('[data-covmore]'); if (cm) cm.onclick = () => { state.covMonths = (state.covMonths || 12) === 12 ? 24 : 12; render(); };
  { const sn = document.querySelector('.subnav'), on = sn && sn.querySelector('.sn.on');      // keep the open sub-tab in view; mouse wheel scrolls sideways
    if (on && sn.scrollWidth > sn.clientWidth) sn.scrollLeft = Math.max(0, on.offsetLeft - sn.offsetLeft - (sn.clientWidth - on.offsetWidth) / 2);
    if (sn) sn.onwheel = e => { if (sn.scrollWidth > sn.clientWidth && Math.abs(e.deltaY) > Math.abs(e.deltaX)) { sn.scrollLeft += e.deltaY; e.preventDefault(); } }; }
  const ha = document.querySelector('[data-homeall]'); if (ha) ha.onclick = () => { state.homeAlertsAll = !state.homeAlertsAll; render(); };
  const hh = document.querySelector('[data-health]'); if (hh) hh.onclick = () => { state.healthOpen = !state.healthOpen; render(); };
  document.querySelectorAll('[data-gotab]').forEach(b => b.onclick = () => { state.tab = b.dataset.gotab; window.scrollTo(0, 0); render(); });
}

/* ---------------- easier navigation: sub-tabs, shortcuts, back ---------------- */
const MAIN_TABS = ['home', 'income', 'money', 'invest', 'worth'];
const SUBNAV = {
  income: [['income', 'Overview'], ['salary', 'Salary'], ['moneyin', 'Money in'], ['earned', 'Salary to date'], ['coaching', 'Coaching'],   ],
  money: [['money', 'Spending'], ['mplan', 'Money plan'], ['whyover', 'Why over'], ['balance', 'Balance ahead'], ['tx', 'Transactions'], ['spends', 'Top payees'], ['bills', 'Bills'], ['subcheck', 'Subscriptions'], ['nospend', 'No-spend'], ['shared', 'Shared'], ['sort', 'Sort UPI'], ['loans', 'Loans'], ['ccards', 'Credit cards'], ['budget', 'Plan'], ['add', '＋ Add']],
  invest: [['invest', 'Overview'], ['holdings', 'Holdings'], ['stockwatch', 'Stock watch'], ['specstocks', 'Speculative'], ['sipgrow', 'Step-up'], ['sips', 'SIPs'], ['trade', 'Buy / sell'], ['pfedit', 'PF / PPF'], ['others', 'FD / NPS / SGB'], ['mix', 'Rebalance'], ['alerts', 'Alerts'], ['gains', 'Gains'], ['overlap', 'Overlap'], ['divs', 'Dividends'], ['tax', 'Tax & 80C'], ['regime', 'Tax regime'], ['rent', 'Rent'], ['import', 'Import']],
  worth: [['worth', 'Net worth'], ['future', 'Retirement'], ['goals', 'Goals'], ['cover', 'Insurance'],   ['credit', 'Credit score'], ['emergency', 'Emergency info'], ['documents', 'Documents']],
};
const VIEW_SUBS = new Set(['coverage', 'sheets', 'glance', 'emergency', 'documents', 'others', 'subs', 'nospend', 'check', 'tx', 'bills', 'loans', 'sips', 'tax', 'review', 'year', 'goals', 'cover', 'shared', 'report', 'family', 'more', 'lockset', 'settings', 'sheet']);
function viewerMay(t) { const a = famAllowed(); return a.includes(t) || (VIEW_SUBS.has(t) && (a.includes(groupOf(t)) || ['family', 'lockset', 'settings', 'more'].includes(t))); }
function groupOf(tab) { return MAIN_TABS.includes(tab) ? tab : (NAV_OF[tab] || 'home'); }
function subnav() {
  const g = groupOf(state.tab), list = SUBNAV[g]; if (!list) return '';
  return `<div class="subnav" role="tablist">${list.filter(([t]) => !isViewer() || viewerMay(t)).map(([t, l]) => `<button class="sn ${state.tab === t ? 'on' : ''}" data-gotab="${t}" role="tab" aria-selected="${state.tab === t}">${l}</button>`).join('')}</div>`;
}
function goBack() {
  let t = state.stack.pop();
  while (t && t === state.tab) t = state.stack.pop();
  state.goingBack = true; state.docEdit = null; state.tab = t || (NAV_OF[state.tab] || 'home'); window.scrollTo(0, 0); render();
}
function userName() {
  try { const me = JSON.parse(localStorage.getItem('crm_me_v1') || 'null'); if (me && me.name) return me.name; } catch (e) {}
  return (state.cfg && state.cfg.owner) || 'MyMoney';
}
function renderFreshness() {
  const f = document.getElementById('freshness'), b = document.getElementById('banner');
  const k = state.data ? kpis() : {};
  const pushed = state.data && state.data.pushedAt ? new Date(state.data.pushedAt) : null;
  f.textContent = state.data
    ? `Updated ${pushed ? fDay(pushed).replace(/ \d{4}$/, '') + ', ' + pushed.toTimeString().slice(0, 5) : '–'}`
    : '';
  let msg = state.lastError, cls = 'banner err';
  if (!msg && state.tab === 'home' && pushed && (Date.now() - pushed) > 2 * 864e5) {
    msg = `Excel hasn’t been opened for ${Math.floor((Date.now() - pushed) / 864e5)} days. Open the workbook on your PC to update.`;
    cls = 'banner';
  }
  if (!msg && state.outbox.length) { msg = `${state.outbox.length} entr${state.outbox.length === 1 ? 'y' : 'ies'} saved on this phone, waiting to upload.`; cls = 'banner'; }
  b.hidden = !msg; b.className = cls; b.textContent = msg || '';
}

function ring(score) {
  const s = Math.max(0, Math.min(100, n(score) || 0)), r = 30, c = 2 * Math.PI * r;
  const col = s >= 75 ? 'var(--good)' : s >= 50 ? 'var(--warn)' : 'var(--bad)';
  return `<svg class="ring" width="48" height="48" viewBox="0 0 76 76" role="img" aria-label="Health score ${s} of 100">
    <circle cx="38" cy="38" r="${r}" fill="none" stroke="#2b373b" stroke-width="9"/>
    <circle cx="38" cy="38" r="${r}" fill="none" stroke="${col}" stroke-width="9" stroke-linecap="round"
      stroke-dasharray="${(c * s / 100).toFixed(1)} ${c.toFixed(1)}" transform="rotate(-90 38 38)"/>
    <text x="38" y="46" text-anchor="middle" font-size="24" font-weight="700" fill="var(--text)">${s}</text></svg>`;
}

function monthlyChart(rows) {
  rows = rows.slice(-12);
  if (!rows.length) return '';
  const W = 340, H = 170, pl = 8, pr = 8, pt = 10, pb = 22, iw = W - pl - pr, ih = H - pt - pb;
  const max = Math.max(1, ...rows.map(r => Math.max(n(r.Income) || 0, n(r.Spending) || 0)));
  const bw = iw / rows.length, y = v => pt + ih - (Math.max(0, v) / max) * ih;
  let g = '';
  rows.forEach((r, i) => {
    const x = pl + i * bw, w = (bw - 6) / 2;
    g += `<rect x="${(x + 2).toFixed(1)}" y="${y(n(r.Income)).toFixed(1)}" width="${w.toFixed(1)}" height="${(pt + ih - y(n(r.Income))).toFixed(1)}" rx="2.5" fill="var(--good)" opacity=".85"/>`;
    g += `<rect x="${(x + 3 + w).toFixed(1)}" y="${y(n(r.Spending)).toFixed(1)}" width="${w.toFixed(1)}" height="${(pt + ih - y(n(r.Spending))).toFixed(1)}" rx="2.5" fill="var(--amber)"/>`;
    const d = pDate(r.Month);
    if (i % 2 === rows.length % 2 || rows.length < 7) g += `<text x="${(x + bw / 2).toFixed(1)}" y="${H - 6}" text-anchor="middle" font-size="10" fill="var(--muted)">${MON[d.getMonth()]}</text>`;
  });
  return `<svg class="chart" viewBox="0 0 ${W} ${H}" role="img" aria-label="Income and spending, last 12 months">${g}</svg>
    <div class="legend"><span><i style="background:var(--good)"></i>Income</span><span><i style="background:var(--amber)"></i>Spending</span></div>`;
}

/* ---------------- net-pay limit ---------------- */
const SUGGEST = { 'Housing': 30000, 'Loans/EMI': 15000, 'Credit Card Bills': 24000, 'UPI – Other': 9000, 'Family & Transfers': 8000,
  'Insurance': 4000, 'Subscriptions': 3000, 'Groceries': 2500, 'Food Online': 1000, 'Paytm': 1000, 'Utilities': 600, 'Medical': 1000,
  'Shopping': 1000, 'Travel': 500, 'Donation': 500, 'Amazon': 300, 'Bank Charges': 0, 'Cash': 0 };
const FIXED = new Set(['Housing', 'Loans/EMI', 'Insurance']);
/* Monthly budget = the salary credited at the end of the PREVIOUS month. Part-time income and family transfers are kept aside. */
function budgetYm() { const m = pDate(kpis().month); return m ? ymKey(m) : isoToday().slice(0, 7); }
/* Payslip row for 'Mon YYYY' → net pay, plus the project bonus / incentive part (and the extra TDS cut on it) */
function payslipRow(label) {
  const sh = sheetList().find(x => x.name === 'Payslips'); if (!sh || sh.rows.length < 2) return null;
  const head = sh.rows[0].c, col = h => head.indexOf(h), iM = col('Month'); if (iM < 0 || col('Net Pay') < 0) return null;
  const rows = sh.rows.slice(1), i = rows.findIndex(x => String(x.c[iM]).trim() === label); if (i < 0) return null;
  const get = (r, h) => col(h) < 0 ? 0 : num(r.c[col(h)]) || 0, r = rows[i];
  const bonus = get(r, 'Performance Incentive'), net = get(r, 'Net Pay');
  let extraTax = 0;
  if (bonus > 0) {                                            // tax on a normal month before this one; the rest is TDS on the bonus
    const prev = rows.slice(0, i).reverse().find(x => !(get(x, 'Performance Incentive') > 0));
    extraTax = Math.max(0, get(r, 'Income Tax') - (prev ? get(prev, 'Income Tax') : 0));
  }
  return { net, bonus, bonusNet: Math.max(0, bonus - extraTax) };
}
function payslipNet(label) { const r = payslipRow(label); return r && r.net ? r.net - r.bonusNet : NaN; }
function payLabelFor(ym) { const [y, m] = String(ym || budgetYm()).split('-').map(Number), prev = new Date(y, m - 2, 1); return `${MON[prev.getMonth()]} ${prev.getFullYear()}`; }
/* project bonus this budget month – bank credits in 'Project Bonus' + any incentive on the payslip – kept out of regular income */
function bonusIn(ym) {
  ym = ym || budgetYm(); const r = payslipRow(payLabelFor(ym));
  const bank = allTx().filter(t => t.Type === 'Income' && /^Project Bonus$/i.test(t.Category || '') && String(t.Date).startsWith(ym)).reduce((s, t) => s + spendAmt(t), 0);
  return (r ? r.bonusNet : 0) + bank;
}
/* regular take-home: payslip net pay without the project bonus */
function netPay(ym) {
  const v = payslipNet(payLabelFor(ym)); if (isFinite(v)) return v;
  const mm = String(kpis().salary_line || '').match(/\/\s*₹\s*([\d,]+)/);         // fallback: latest payslip
  return mm ? Number(mm[1].replace(/,/g, '')) : NaN;
}
const ASIDE_OUT = /^Family & Transfers$/i, ASIDE_IN = /^(Family Support|Other Income)$/i;
function sideKeywords() { const sv = sideJobsSaved(); return (sv ? sv.jobs.map(j => j.keyword) : sheetTable('Side Income', /^Job$/, /^(Total|Used in plan)/).map(r => String(r['Bank keyword'] || '').trim())).filter(k => k && k.length >= 3).map(k => k.toUpperCase()); }
function budgetSpent(ym) {
  ym = ym || budgetYm(); let spent = 0;
  for (const t of allTx()) if (t.Type === 'Expenses' && String(t.Date).startsWith(ym) && !ASIDE_OUT.test(t.Category || '')) spent += spendAmt(t);
  return spent;
}
function budgetAside(ym) {
  ym = ym || budgetYm(); const kw = sideKeywords(); let familyOut = 0, familyIn = 0, partTime = 0;
  for (const t of allTx()) {
    if (!String(t.Date).startsWith(ym)) continue; const a = spendAmt(t), d = String(t.Details || '').toUpperCase();
    if (t.Type === 'Expenses' && ASIDE_OUT.test(t.Category || '')) familyOut += a;
    else if (t.Type === 'Income' && kw.some(k => d.includes(k))) partTime += a;
    else if (t.Type === 'Income' && /Family Support/i.test(t.Category || '')) familyIn += a;
  }
  return { familyOut, familyIn, partTime };
}
function asideNote(ym) {
  const a = budgetAside(ym), b = bonusIn(ym); if (!a.familyOut && !a.familyIn && !a.partTime && !b) return '';
  return `<p class="small muted" style="margin:8px 0 0">Kept aside, not in this budget: ${[b ? `project bonus ${inr(b)} (after TDS) – not regular pay, move it to savings` : '', a.partTime ? `part-time income ${inr(a.partTime)}` : '', a.familyIn ? `from family ${inr(a.familyIn)}` : '', a.familyOut ? `family transfers ${inr(a.familyOut)}` : ''].filter(Boolean).join(' · ')}.</p>`;
}
function budgetCats() { return tbl('AppBudget').map(r => r.Category).filter(Boolean); }
function suggestedPlan() {
  const net = netPay(), savings = 15000, avail = Math.max(0, net - savings);
  const limits = {}; budgetCats().forEach(c => { limits[c] = SUGGEST[c] != null ? SUGGEST[c] : 0; });
  const total = Object.values(limits).reduce((s, v) => s + v, 0);
  if (isFinite(avail) && total > avail) {                    // shrink flexible categories to fit a smaller net pay
    const fixed = Object.entries(limits).filter(([c]) => FIXED.has(c)).reduce((s, [, v]) => s + v, 0);
    const f = Math.max(0, (avail - fixed) / (total - fixed));
    Object.keys(limits).forEach(c => { if (!FIXED.has(c)) limits[c] = Math.floor(limits[c] * f / 100) * 100; });
  }
  return { savings, limits, suggested: true };
}
function activePlan() { return state.plan || suggestedPlan(); }
/* monthly spending limit: your plan's category limits (family money has its own limit), else take-home minus savings */
function spendLimit(net, p) { p = p || activePlan(); const t = planTotal(p); if (state.plan && t > 0) return t - (Number((p.limits || {})['Family & Transfers']) || 0); return isFinite(net) ? net - (Number(p.savings) || 0) : NaN; }
function planTotal(p) { return Object.values(p.limits || {}).reduce((s, v) => s + (Number(v) || 0), 0); }
function monthProgress() {                                   // how far through the data month we are
  const k = kpis(), m = pDate(k.month), asOf = pDate(k.as_of);
  if (!m) return { done: 1, left: 0, dim: 30 };
  const dim = new Date(m.getFullYear(), m.getMonth() + 1, 0).getDate();
  const today = new Date(), sameMonth = today.getFullYear() === m.getFullYear() && today.getMonth() === m.getMonth();
  const day = sameMonth ? today.getDate() : (asOf && asOf.getMonth() === m.getMonth() ? asOf.getDate() : dim);
  return { done: Math.min(1, day / dim), left: sameMonth ? dim - day + 1 : 0, dim, day, complete: !sameMonth && day >= dim };
}
function netPayCard(compact) {
  const k = kpis(), net = netPay(); if (!isFinite(net)) return '';
  const p = activePlan(), limit = spendLimit(net, p), spent = budgetSpent();
  const used = limit > 0 ? spent / limit : 0, left = limit - spent, mp = monthProgress(), m = pDate(k.month);
  const pace = !mp.complete && mp.done > 0 ? spent / mp.done : spent;
  const head = left < 0 ? `${inr(-left)}` : `${inr(left)}`;
  let sub = `<b>${inr(spent)}</b> spent of your <b>${inr(limit)}</b> limit`;
  if (left >= 0 && mp.left > 0) sub += `, about <b>${inr(left / mp.left)}</b> a day for ${mp.left} days`;
  if (!mp.complete && mp.done < 1 && pace > limit && left >= 0) sub += `. At this pace you’ll reach ${inr(pace)}`;
  return `<section class="hero">
    <div class="hero-top"><span>${m ? MONF[m.getMonth()] + ' ' + m.getFullYear() : ''}</span><span>${m ? MON[new Date(m.getFullYear(), m.getMonth() - 1, 1).getMonth()] + ' salary' : 'Net pay'} ${inr(net)}</span></div>
    <p class="hero-k">${left < 0 ? 'Over your spending limit' : 'Left to spend this month'}</p>
    <h2 class="hero-v num">${head}</h2>
    <div class="meter ${used > 1 ? 'over' : ''}"><i style="width:${Math.min(100, used * 100).toFixed(1)}%"></i>${used > 1 ? `<span class="tick" style="left:${(100 / used).toFixed(1)}%"></span>` : ''}</div>
    <p class="hero-s">${sub}.</p>${compact ? '' : asideNote()}
  </section>`;
}

const IC = {
  salary: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round"><rect x="3" y="6" width="18" height="13" rx="2"/><path d="M3 10h18M7 15h3"/></svg>',
  limit: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round"><path d="M4 18a8 8 0 1 1 16 0"/><path d="M12 18l4-6"/></svg>',
  invest: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><path d="M3 17l6-6 4 4 8-8"/><path d="M15 7h6v6"/></svg>',
  retire: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round"><circle cx="12" cy="12" r="9"/><path d="M12 7v5l3 2"/></svg>',
  add: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><path d="M12 5v14M5 12h14"/></svg>',
  receipt: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><path d="M6 3h12v18l-3-2-3 2-3-2-3 2z"/><path d="M9 8h6M9 12h6"/></svg>',
  grid: '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8"><circle cx="7.5" cy="7.5" r="3"/><circle cx="16.5" cy="7.5" r="3"/><circle cx="7.5" cy="16.5" r="3"/><circle cx="16.5" cy="16.5" r="3"/></svg>',
};
function latestPayslip(idx) {
  const sh = sheetList().find(s => s.name === 'Payslips'); if (!sh || sh.rows.length < 2) return null;
  const head = sh.rows[0].c, rows = sh.rows.slice(1).filter(r => r.c[0]);
  const pick = rows[idx == null ? rows.length - 1 : idx]; if (!pick) return null;
  const o = {}; head.forEach((h, k) => { o[h] = pick.c[k]; });
  return { row: o, months: rows.map(r => r.c[0]), index: idx == null ? rows.length - 1 : idx };
}
const num = t => { const v = Number(String(t == null ? '' : t).replace(/[₹,\s]/g, '')); return isFinite(v) ? v : 0; };

/* Home layout: which sections show, in what order (kept on this phone) */




let _txMemo = null;                          // allTx() is asked for many times per screen – rebuild only when something changed
function allTx() {
  const rm0 = state.removing || LS.get('removing', []), key = [state.data, state.archT, state.outbox, state.outbox.length, state.pending, state.pending.length, state.recats, state.recats.length, rm0.length];
  if (_txMemo && _txMemo.key.every((v, i) => v === key[i])) return _txMemo.rows.slice();
  const rows = allTx0(); _txMemo = { key, rows }; return rows.slice();
}
function allTx0() {
  const pend = state.outbox.map(e => ({ e, state: 'outbox' })).concat(state.pending.map(p => ({ e: p.entry, state: 'pending', sha: p.sha, id: p.id })));
  const p = pend.map(x => ({ Date: x.e.date, Type: x.e.type, Category: x.e.category, Amount: Number(x.e.amount),
    Details: (x.e.note || x.e.category) + (x.e.paidWith ? ` (${x.e.paidWith})` : '') + ` app#${x.e.id}`, Source: 'Manual entry',
    _pending: x.state, _id: x.e.id, _sha: x.sha }));
  const rm = state.removing || LS.get('removing', []);
  return p.concat(applyRecatsView(tbl('AppRecent').filter(t => !rm.length || !rm.some(id => String(t.Details || '').includes('app#' + id)))));
}
function txRow(t, compact) {
  const d = describe(t), a = n(t.Amount);
  const cls = t.Type === 'Income' ? 'good' : t.Type === 'Transfer' ? 'muted' : '';
  const sign = t.Type === 'Income' ? '+' : t.Type === 'Expenses' ? '−' : '';
  const tile = { Income: 'in', Savings: 'sv', Transfer: 'tr' }[t.Type] || '';
  const letter = (String(d.title).match(/[A-Za-z0-9]/) || ['•'])[0].toUpperCase();
  return `<div class="tx ${t._pending ? 'pending' : ''}"><div class="ic ${tile}">${letter}</div>
    <div class="mid"><div class="t1">${esc(d.title)}${t._recat ? '<span class="badge">Category change waiting for Excel</span>' : ''}${t._pending ? `<span class="badge">${t._pending === 'outbox' ? 'Not uploaded' : 'Waiting for Excel'}</span>` : ''}</div>
    <div class="t2">${compact ? fDay(pDate(t.Date)).replace(/ \d{4}$/, '') + ', ' : ''}${esc(t.Category)}</div>
    <div class="t3">${esc(fullDetails(t))}<br>${esc(t.Type)}, ${esc(d.src)}, ${fDay(pDate(t.Date))}</div>
    ${t._pending === 'pending' && !compact ? `<button class="link-btn blue" data-edit="${esc(t._id)}">Edit</button> <button class="link-btn" data-del="${esc(t._id)}" data-sha="${esc(t._sha)}">Remove</button>` : ''}
    ${t._pending === 'outbox' && !compact ? `<button class="link-btn" data-delout="${esc(t._id)}">Remove</button>` : ''}
    ${!t._pending && !compact && /^bank:/i.test(String(t.Details || '')) ? `<button class="link-btn blue" data-recat="${esc(txKey(t))}">Change category</button>` : ''}</div>
    <div class="amt num ${cls}">${sign}${inr(Math.abs(a))}</div></div>`;
}
function viewTx() {
  const f = state.tx, all = allTx();
  const years = [...new Set(all.map(t => String(t.Date).slice(0, 4)))].filter(y => /^\d{4}$/.test(y)).sort().reverse();
  if (f.year !== 'All' && !years.includes(f.year)) f.year = 'All';
  const inYear = all.filter(t => f.year === 'All' || String(t.Date).startsWith(f.year));
  const monthsHere = new Set(inYear.map(t => String(t.Date).slice(5, 7)));
  const cats = [...new Set(all.filter(t => f.type === 'All' || t.Type === f.type).map(t => t.Category).filter(Boolean))].sort();
  if (f.cat !== 'All' && !cats.includes(f.cat)) f.cat = 'All';
  const q = f.q.trim().toLowerCase();
  const list = all.filter(t => (f.type === 'All' || t.Type === f.type) &&
    (f.year === 'All' || String(t.Date).startsWith(f.year)) &&
    (f.month === 'All' || String(t.Date).slice(5, 7) === f.month) &&
    (f.cat === 'All' || t.Category === f.cat) &&
    (!q || `${t.Details} ${t.Category} ${t.Source} ${Math.round(spendAmt(t))}`.toLowerCase().includes(q)));
  let tot = { Income: 0, Expenses: 0 };
  list.forEach(t => { if (t.Type in tot) tot[t.Type] += n(t.Amount) || 0; });
  let html = `<input class="search" id="tx-q" type="search" placeholder="Search merchant, category or amount" value="${esc(f.q)}" autocomplete="off">
    <div class="chips" id="tx-types">${['All', 'Expenses', 'Income', 'Savings', 'Transfer'].map(t => `<button class="chip ${f.type === t ? 'on' : ''}" data-type="${t}">${t}</button>`).join('')}</div>
    <div class="filters">
      <select class="inp sel" id="tx-year" aria-label="Year"><option value="All">Year</option>${years.map(y => `<option ${f.year === y ? 'selected' : ''}>${y}</option>`).join('')}</select>
      <select class="inp sel" id="tx-month" aria-label="Month"><option value="All">Month</option>${MON.map((m, i) => { const v = String(i + 1).padStart(2, '0');
        return `<option value="${v}" ${f.month === v ? 'selected' : ''} ${monthsHere.has(v) ? '' : 'disabled'}>${f.year === 'All' ? m + ', any year' : m + ' ' + f.year}</option>`; }).join('')}</select>
      <select class="inp sel" id="tx-cat" aria-label="Category"><option value="All">Category</option>${cats.map(c => `<option ${f.cat === c ? 'selected' : ''}>${esc(c)}</option>`).join('')}</select></div>
    <div class="small muted num" style="margin:8px 2px 0">${list.length.toLocaleString('en-IN')} transactions, ${inr(tot.Income)} in, ${inr(tot.Expenses)} out</div>
    <div style="margin-top:8px">${archBar()}</div>`;
  if (!list.length) return html + `<div class="empty">Nothing matches.</div>`;
  let lastDay = '', open = false;
  list.slice(0, f.limit).forEach(t => {
    const day = String(t.Date).slice(0, 10);
    if (day !== lastDay) { html += `${open ? '</div>' : ''}<div class="day"><span>${fDay(pDate(day))}</span></div><div class="txcard">`; lastDay = day; open = true; }
    html += txRow(t);
  });
  if (open) html += '</div>';
  if (list.length > f.limit) html += `<button class="more" id="tx-more">Show ${Math.min(200, list.length - f.limit)} more (${(list.length - f.limit).toLocaleString('en-IN')} left)</button>`;
  else html += `<p class="small muted" style="text-align:center;margin-top:14px">That’s all ${tbl('AppRecent').length.toLocaleString('en-IN')} transactions from Excel${oldest()}</p>`;
  return html;
}
function fullDetails(t) {
  return String(t.Details || '').replace(/^bank:\s*\{[^}]*\}\s*/i, '').replace(/\s*app#[A-Za-z0-9-]+\s*$/, '') || t.Category;
}
function oldest() {
  const r = tbl('AppRecent'); const d = r.length ? pDate(r[r.length - 1].Date) : null;
  return d ? ` (since ${fMon(d)})` : '';
}
function bindTx() {
  const q = document.getElementById('tx-q');
  q.addEventListener('input', () => { state.tx.q = q.value; state.tx.limit = 100; const pos = q.selectionStart; render(); const nq = document.getElementById('tx-q'); nq.focus(); nq.setSelectionRange(pos, pos); });
  document.querySelectorAll('#tx-types .chip').forEach(b => b.onclick = () => { state.tx.type = b.dataset.type; state.tx.limit = 100; render(); });
  document.getElementById('tx-year').onchange = e => { state.tx.year = e.target.value; state.tx.limit = 100; render(); };
  document.getElementById('tx-month').onchange = e => { state.tx.month = e.target.value; state.tx.limit = 100; render(); };
  document.getElementById('tx-cat').onchange = e => { state.tx.cat = e.target.value; state.tx.limit = 100; render(); };
  const more = document.getElementById('tx-more'); if (more) more.onclick = () => { const y = window.scrollY; state.tx.limit += 200; render(); window.scrollTo(0, y); };
  document.querySelectorAll('[data-del]').forEach(b => b.onclick = async () => {
    if (!confirmInline(b)) return;
    try { await GH.deleteEntry(b.dataset.del, b.dataset.sha); state.pending = state.pending.filter(p => p.id !== b.dataset.del); LS.set('pending', state.pending); toast('Removed'); }
    catch (e) { toast(e.message || 'Couldn’t remove – try again'); }
    render();
  });
  document.querySelectorAll('[data-edit]').forEach(b => b.onclick = () => editPending(b.dataset.edit));
  document.querySelectorAll('[data-recat]').forEach(b => b.onclick = () => { const t = allTx().find(x => !x._pending && txKey(x) === b.dataset.recat); if (t) openRecat(t); });
  document.querySelectorAll('.tx').forEach(el => el.onclick = e => { if (!e.target.closest('button')) el.classList.toggle('open'); });
  document.querySelectorAll('[data-delout]').forEach(b => b.onclick = () => {
    if (!confirmInline(b)) return;
    state.outbox = state.outbox.filter(e => e.id !== b.dataset.delout); LS.set('outbox', state.outbox); toast('Removed'); render();
  });
}
function confirmInline(b) {           // first tap arms, second tap confirms (no browser dialogs)
  if (b.dataset.armed) return true;
  b.dataset.armed = '1'; b.textContent = 'Tap again to remove'; setTimeout(() => { if (b.isConnected) { delete b.dataset.armed; b.textContent = 'Remove'; } }, 3000);
  return false;
}

function viewBudgetExcel() {
  const k = kpis(), rows = tbl('AppBudget').filter(r => r.Category);
  const tT = rows.reduce((s, r) => s + (n(r.Target) || 0), 0), tS = rows.reduce((s, r) => s + (n(r.Spent) || 0), 0);
  const over = rows.filter(r => n(r.Spent) > n(r.Target));
  return `<section class="card">
    <h2>${esc(fMon(pDate(k.month)))} targets from Excel</h2>
    <div class="row"><span style="font-size:26px;font-weight:700" class="num">${inr(tS)}</span><span class="muted small num">of ${inr(tT)}</span></div>
    <div class="bar ${tS > tT ? 'over' : ''}" style="margin-top:8px"><i style="width:${Math.min(100, tT ? tS / tT * 100 : 0).toFixed(1)}%"></i></div>
    <p class="small ${tS > tT ? 'bad' : 'good'}" style="margin:8px 0 0">${tS > tT ? `${inr(tS - tT)} over budget` : `${inr(tT - tS)} left`}, ${over.length} of ${rows.length} categories over</p>
    <p class="small ${tone(k.pace_text)}" style="margin:4px 0 0">${esc(k.pace_text)}</p></section>
  <section class="sec"><div class="sec-h"><h3>By category</h3></div>
    ${rows.map(r => { const t = n(r.Target), s = n(r.Spent), u = t > 0 ? s / t : (s > 0 ? 1.01 : 0);
      return `<div class="brow"><div class="row"><span>${esc(r.Category)}</span><span class="num"><b class="${s > t ? 'bad' : ''}">${inr(s)}</b> <span class="lim">/ ${inr(t)}</span></span></div>
      <div class="meter thin ${s > t ? 'over' : ''}"><i style="width:${Math.min(100, u * 100).toFixed(1)}%"></i></div></div>`; }).join('')}
    <p class="small muted" style="margin:12px 0 0">Targets come from Budget Planning in Excel – they add up to ${inr(tT)}${isFinite(netPay()) ? `, ${Math.round(tT / netPay() * 100)}% of your net pay` : ''}.</p></section>`;
}

const DONUT_COLORS = ['#a9cdf5', '#6fa4e0', '#3f74b3', '#2a4d78', '#8c9aab', '#4d5866'];
function donut(parts, centerLabel, centerValue) {
  const tot = parts.reduce((s, p) => s + p.v, 0); if (!(tot > 0)) return '';
  const R = 80, C = 2 * Math.PI * R, gap = parts.length > 1 ? 3 : 0;
  let off = 0, arcs = '';
  parts.forEach((p, i) => {
    const len = Math.max(0, p.v / tot * C - gap);
    arcs += `<circle cx="110" cy="110" r="${R}" fill="none" stroke="${DONUT_COLORS[i % DONUT_COLORS.length]}" stroke-width="26"
      stroke-dasharray="${len.toFixed(2)} ${(C - len).toFixed(2)}" stroke-dashoffset="${(-off).toFixed(2)}" transform="rotate(-90 110 110)"><title>${esc(p.name)}: ${inr(p.v)}</title></circle>`;
    off += p.v / tot * C;
  });
  return `<div class="donut-wrap"><svg viewBox="0 0 220 220" role="img" aria-label="${esc(centerLabel)} ${inr(tot)}">${arcs}
    <text x="110" y="100" text-anchor="middle" font-size="15" fill="var(--muted)">${esc(centerLabel)}</text>
    <text x="110" y="128" text-anchor="middle" font-size="26" font-weight="600" fill="var(--text)">${esc(centerValue || cr(tot))}</text></svg></div>
    <div class="dlegend">${parts.map((p, i) => `<span><i style="background:${DONUT_COLORS[i % DONUT_COLORS.length]}"></i>${esc(p.name)} <em>${Math.round(p.v / tot * 100)}%</em></span>`).join('')}</div>`;
}
function spendParts() {
  const rows = tbl('AppBudget').filter(r => r.Category && n(r.Spent) > 0).map(r => ({ name: r.Category, v: n(r.Spent) })).sort((x, y) => y.v - x.v);
  const top = rows.slice(0, 5), rest = rows.slice(5).reduce((s, r) => s + r.v, 0);
  return rest > 0 ? top.concat([{ name: 'Other', v: rest }]) : top;
}
function viewBudget() {
  const seg = `<div class="seg seg2" id="bud-mode"><button data-b="plan" class="${state.budgetMode === 'plan' ? 'on' : ''}">Net-pay plan</button><button data-b="excel" class="${state.budgetMode === 'excel' ? 'on' : ''}">Excel targets</button></div>`;
  if (state.budgetMode === 'excel') return seg + viewBudgetExcel();
  if (state.planEdit) return seg + viewPlanEdit();
  const k = kpis(), net = netPay(), p = activePlan(), rows = tbl('AppBudget').filter(r => r.Category);
  const limit = spendLimit(net, p);
  const spentBy = Object.fromEntries(rows.map(r => [r.Category, n(r.Spent) || 0]));
  const cats = Object.keys(p.limits || {}).filter(c => p.limits[c] > 0 || spentBy[c] > 0);
  rows.forEach(r => { if (!cats.includes(r.Category) && spentBy[r.Category] > 0) cats.push(r.Category); });
  const over = cats.filter(c => spentBy[c] > (Number(p.limits[c]) || 0));
  const m = pDate(kpis().month);
  return seg + netPayCard(true) + `
  <section class="sec box"><div class="sec-h"><h3>Where it went</h3><span class="small muted">${m ? MONF[m.getMonth()] : ''}</span></div>
    ${donut(spendParts(), 'Spent', cr(n(kpis().spending_month)))}</section>
  <section class="sec box"><div class="sec-h"><h3>Limits</h3><span class="small">${over.length} of ${cats.length} over · spending is in the chart above</span></div>
    ${state.plan ? '' : `<p class="small muted" style="margin:0 0 6px">Suggested limits that fit your net pay. Edit them to make them yours.</p>`}
    <div class="rows">${cats.map(c => { const t = Number(p.limits[c]) || 0, s = spentBy[c] || 0;
      return `<div class="kv"><span>${esc(c)}${s > t ? ' <span class="small bad">over</span>' : ''}</span><b class="num">${inr(t)}</b></div>`; }).join('')}</div>
    <div class="kv" style="margin-top:6px"><span class="muted">Saved first</span><span class="num">${inr(p.savings || 0)}</span></div>
    <div class="kv"><span class="muted">Limits add up to</span><span class="num">${inr(planTotal(p))} of ${inr(limit)}</span></div>
    <button class="secondary" id="plan-edit">Edit plan</button>
  </section>`;
}
function viewPlanEdit() {
  const e = state.planEdit, net = netPay(), avail = net - (Number(e.savings) || 0), tot = planTotal(e), ok = tot <= avail;
  const cats = budgetCats();
  return `<section class="card"><h2>Your net pay: ${inr(net)}</h2>
    <p class="small muted" style="margin:0 0 6px">Your latest net pay from payslips. Save first, then split the rest. Limits can’t add up to more than what’s left.</p>
    <label class="f" for="pe-sav">Save / invest every month</label>
    <input class="inp num" id="pe-sav" inputmode="numeric" value="${esc(e.savings)}">
    ${cats.map(c => `<div class="pe-row"><label for="pe-${esc(c)}">${esc(c)}${FIXED.has(c) ? ' <span class="muted small">fixed</span>' : ''}</label>
      <input class="inp num pe-inp" data-cat="${esc(c)}" id="pe-${esc(c)}" inputmode="numeric" value="${esc(e.limits[c] || 0)}"></div>`).join('')}
    <div class="kv" style="margin-top:10px"><span>Allocated</span><span class="num ${ok ? 'good' : 'bad'}" id="pe-tot">${inr(tot)} of ${inr(avail)}</span></div>
    <p class="small ${ok ? 'muted' : 'bad'}" id="pe-msg" style="margin:4px 0 0">${ok ? `${inr(avail - tot)} not allocated – a buffer for surprises.` : `${inr(tot - avail)} over your net pay – lower some limits or the saving amount.`}</p>
    <button class="primary" id="pe-save" ${ok ? '' : 'disabled'}>Save plan</button>
    <button class="secondary" id="pe-reset">Reset to suggested</button>
    <button class="secondary" id="pe-cancel">Cancel</button></section>`;
}
function bindBudget() {
  document.querySelectorAll('#bud-mode button').forEach(b => b.onclick = () => { state.budgetMode = b.dataset.b; LS.set('budgetMode', state.budgetMode); state.planEdit = null; render(); });
  const ed = document.getElementById('plan-edit');
  if (ed) ed.onclick = () => { const p = activePlan(); state.planEdit = { savings: p.savings || 0, limits: { ...p.limits } }; render(); window.scrollTo(0, 0); };
  if (!state.planEdit) return;
  const e = state.planEdit, num = v => Math.max(0, Math.round(Number(String(v).replace(/[^\d.]/g, '')) || 0));
  const refresh = () => {
    const avail = netPay() - e.savings, tot = planTotal(e), ok = tot <= avail;
    const t = document.getElementById('pe-tot'); t.textContent = `${inr(tot)} of ${inr(avail)}`; t.className = 'num ' + (ok ? 'good' : 'bad');
    const m = document.getElementById('pe-msg'); m.className = 'small ' + (ok ? 'muted' : 'bad');
    m.textContent = ok ? `${inr(avail - tot)} not allocated – a buffer for surprises.` : `${inr(tot - avail)} over your net pay – lower some limits or the saving amount.`;
    document.getElementById('pe-save').disabled = !ok;
  };
  document.getElementById('pe-sav').oninput = ev => { e.savings = num(ev.target.value); refresh(); };
  document.querySelectorAll('.pe-inp').forEach(inp => inp.oninput = () => { e.limits[inp.dataset.cat] = num(inp.value); refresh(); });
  document.getElementById('pe-reset').onclick = () => { const s = suggestedPlan(); state.planEdit = { savings: s.savings, limits: s.limits }; render(); };
  document.getElementById('pe-cancel').onclick = () => { state.planEdit = null; render(); };
  document.getElementById('pe-save').onclick = async () => {
    const b = document.getElementById('pe-save'); b.disabled = true; b.textContent = 'Saving…';
    const plan = { savings: e.savings, limits: e.limits, netPay: netPay(), updatedAt: new Date().toISOString() };
    state.plan = plan; LS.set('plan', plan); state.planEdit = null;
    try { await GH.putJson('plan.json', plan, 'Net-pay plan'); toast('Plan saved'); }
    catch (err) { toast('Saved on this phone – couldn’t reach GitHub, alerts use it after the next save'); }
    render();
  };
}

/* Same formulas as Goal Planner C16:C28 */
function retirePlan(x, b) {
  const Y = Math.max(0, x.retire - x.age), N = Math.max(0, x.until - x.retire);
  const costR = x.cost * Math.pow(1 + x.inf, Y);                               // C18
  const rr = (1 + x.ra) / (1 + x.inf) - 1;                                     // C19
  const corpus = costR * 12 * (rr ? (1 - Math.pow(1 + rr, -N)) / rr * (1 + rr) : N);   // C20 PV(...,1)
  const epfFV = b.epfToday * Math.pow(1 + b.epfRate, Y);                       // C24
  const ie = b.epfRate / 12;
  const epfFut = b.epfMonthly * (ie ? (Math.pow(1 + ie, Y * 12) - 1) / ie : Y * 12);   // C25 FV
  const need = Math.max(0, corpus - epfFV - epfFut);                           // C26
  const i = x.rb / 12, n = Y * 12;
  const sipFlat = n ? (i ? need * i / (Math.pow(1 + i, n) - 1) : need / n) : 0;       // C27 PMT
  const grow = Math.abs(x.rb - x.step) < 1e-9 ? Y * Math.pow(1 + x.rb, Y - 1)
    : (Math.pow(1 + x.rb, Y) - Math.pow(1 + x.step, Y)) / (x.rb - x.step);
  const sipStart = Y ? need / (12 * grow) : 0;                                  // C28
  const atPace = (x.invest || 0) * 12 * grow + epfFV + epfFut;                 // your pace, same step-up model
  return { Y, N, costR, rr, corpus, epfFV, epfFut, need, sipFlat, sipStart, atPace, gap: corpus - atPace };
}

/* Goal Planner inputs, read from the sheet Excel sends (so the editor starts from your real plan) */
const RETIRE_FIELDS = [
  { k: 'retire', label: 'Retire at age', row: 'Retirement age', min: 35, max: 75, step: 1, fmt: v => `${v}` },
  { k: 'until', label: 'Money should last until age', row: 'Plan money until age', min: 70, max: 100, step: 1, fmt: v => `${v}` },
  { k: 'cost', label: 'Monthly living cost today', row: 'Monthly living cost today', min: 10000, max: 400000, step: 5000, fmt: v => inr(v) },
  { k: 'invest', label: 'You invest each month', row: null, min: 0, max: 300000, step: 1000, fmt: v => inr(v), hint: 'Only for this what-if. Excel takes it from your SIPs.' },
  { k: 'step', label: 'Raise investing each year by', row: 'Yearly SIP step-up', min: 0, max: .25, step: .01, fmt: v => pct(v) },
  { k: 'rb', label: 'Return before retirement', row: 'Return before retirement', min: .04, max: .16, step: .005, fmt: v => pct(v) },
  { k: 'ra', label: 'Return after retirement', row: 'Return after retirement', min: .03, max: .12, step: .005, fmt: v => pct(v) },
  { k: 'inf', label: 'Inflation', row: 'Inflation (yearly)', min: .03, max: .10, step: .005, fmt: v => pct(v) },
  { k: 'age', label: 'Your age now', row: 'Current age', min: 18, max: 65, step: 1, fmt: v => `${v}` },
];
function sheetRowValue(sheetName, label) {
  const sh = sheetList().find(s => s.name === sheetName); if (!sh) return null;
  const r = sh.rows.find(x => (x.c.find(t => t) || '').trim().toLowerCase().startsWith(label.toLowerCase()));
  if (!r) return null;
  const vals = r.c.filter(t => t); const t = vals[1]; if (t == null) return null;
  const num = Number(String(t).replace(/[₹,\s]/g, '').replace(/%$/, ''));
  return isFinite(num) ? (/%\s*$/.test(t) ? num / 100 : num) : null;
}
function retireInputs() {
  const k = kpis(), g = l => sheetRowValue('Goal Planner', l);
  const x = { age: g('Current age') ?? n(k.current_age) ?? 31, retire: g('Retirement age') ?? n(k.retire_age) ?? 60, until: g('Plan money until age') ?? 85,
    inf: g('Inflation (yearly)') ?? .06, rb: g('Return before retirement') ?? .11, ra: g('Return after retirement') ?? .07,
    cost: g('Monthly living cost today') ?? 80000, step: g('Yearly SIP step-up') ?? .10, invest: Math.round(n(k.invest_actual_month) || 0) };
  const b = { epfToday: g('EPF + PPF today') ?? 0, epfRate: g('EPF interest rate') ?? .0825, epfMonthly: g('Monthly EPF going in') ?? 0 };
  return { x, b };
}
function retirePending() {
  const s = state.retireSaved; if (!s || !s.id) return false;
  return !(state.data && state.data.retireApplied === s.id);
}
function viewRetireEdit() {
  const e = state.retireEdit;
  return `<section class="card"><h2>Change your retirement plan</h2>
    <p class="small muted" style="margin:0">Slide to see the effect straight away. Save to Excel to make it your plan.</p>
    ${RETIRE_FIELDS.map(f => `<div class="rf"><div class="row"><label for="rf-${f.k}">${f.label}</label><b class="num" id="rv-${f.k}">${f.fmt(e.x[f.k])}</b></div>
      <input type="range" id="rf-${f.k}" data-k="${f.k}" min="${f.min}" max="${f.max}" step="${f.step}" value="${e.x[f.k]}">
      ${f.hint ? `<p class="small muted" style="margin:2px 0 0">${f.hint}</p>` : ''}</div>`).join('')}
  </section>
  <section class="card" id="rp-res">${retireResults(e.x, e.b)}</section>
  <div id="rp-path">${retirePathChart(e.x, e.b)}</div>
  <button class="primary" id="rp-save">Save plan</button>
  <button class="secondary" id="rp-reset">Reset to Excel’s values</button>
  <button class="secondary" id="rp-cancel">Cancel</button>
  <p class="note">Excel writes these into Goal Planner the next time the workbook opens, or when you run AppLinkNow, then recalculates the whole plan. Your monthly investing isn’t saved; Excel works it out from your SIPs.</p>`;
}
function retireResults(x, b) {
  const r = retirePlan(x, b), ok = r.gap <= 0;
  return `<p class="hero-k" style="margin:0;color:var(--muted)">You’ll need at ${x.retire}</p>
    <h2 class="num" style="margin:2px 0 4px;font-size:34px;font-weight:600">${cr(r.corpus)}</h2>
    <p class="small muted" style="margin:0">To spend ${inr(r.costR)} a month from ${x.retire} until ${x.until}, rising with inflation.</p>
    <div class="kv" style="margin-top:12px"><span>Investing ${inr(x.invest)} a month, +${pct(x.step)} a year</span><b class="num ${ok ? 'good' : 'bad'}">${cr(r.atPace)}</b></div>
    <p class="small ${ok ? 'good' : 'bad'}" style="margin:6px 0 8px">${ok ? `On track, ${cr(-r.gap)} more than you need.` : `Short by ${cr(r.gap)}.`}</p>
    <div class="kv"><span>Start SIP at, then raise ${pct(x.step)} a year</span><b class="num">${inr(r.sipStart)}</b></div>
    <div class="kv"><span>Or the same SIP every month</span><b class="num">${inr(r.sipFlat)}</b></div>
    <div class="kv"><span class="muted">EPF and PPF at ${x.retire}</span><span class="num">${cr(r.epfFV + r.epfFut)}</span></div>
    <div class="kv"><span class="muted">Still needed from your investments</span><span class="num">${cr(r.need)}</span></div>`;
}
function bindRetireEdit() {
  const e = state.retireEdit;
  document.querySelectorAll('#main-rf input[type=range], input[type=range][data-k]').forEach(inp => inp.oninput = () => {
    e.x[inp.dataset.k] = Number(inp.value);
    const f = RETIRE_FIELDS.find(z => z.k === inp.dataset.k); document.getElementById('rv-' + f.k).textContent = f.fmt(e.x[f.k]);
    if (e.x.until <= e.x.retire) { e.x.until = e.x.retire + 1; document.getElementById('rf-until').value = e.x.until; document.getElementById('rv-until').textContent = e.x.until; }
    if (e.x.retire <= e.x.age) { e.x.retire = e.x.age + 1; document.getElementById('rf-retire').value = e.x.retire; document.getElementById('rv-retire').textContent = e.x.retire; }
    document.getElementById('rp-res').innerHTML = retireResults(e.x, e.b);
    { const rp = document.getElementById('rp-path'); if (rp) rp.innerHTML = retirePathChart(e.x, e.b); }
  });
  document.getElementById('rp-cancel').onclick = () => { state.retireEdit = null; render(); window.scrollTo(0, 0); };
  document.getElementById('rp-reset').onclick = () => { const s = retireInputs(); state.retireEdit = { x: s.x, b: s.b }; render(); };
  document.getElementById('rp-save').onclick = async () => {
    const btn = document.getElementById('rp-save'); btn.disabled = true; btn.textContent = 'Saving…';
    const v = {}; RETIRE_FIELDS.filter(f => f.row).forEach(f => { v[f.k] = e.x[f.k]; });
    const saved = { id: 'r' + Date.now().toString(36), values: v, savedAt: new Date().toISOString() };
    try {
      await GH.putJson('settings/retirement.json', saved, 'Retirement plan from the app');
      state.retireSaved = saved; LS.set('retireSaved', saved); state.retireTry = { x: { ...e.x }, b: e.b }; state.retireEdit = null;
      toast('Retirement plan saved in the app'); render(); window.scrollTo(0, 0);
    } catch (err) { btn.disabled = false; btn.textContent = 'Save to Excel'; toast(err.message || 'Couldn’t reach GitHub – try again'); }
  };
}
function viewFuture() { if (state.retireEdit) return viewRetireEdit(); let r = ''; try { r = viewRetireAge(); } catch (e) {} return viewFuture0() + r; }
function viewFuture0() {
  const k = kpis(), rows = tbl('AppProjection').filter(r => r.Year !== '' && r.Year != null);
  const ageR = n(k.retire_age) || 60;
  const pick = rows.filter((r, i) => i === 0 || n(r.Age) % 5 === 0 || n(r.Age) === ageR);
  const ea = n(k.earliest_retire_age);
  const ri = retireInputs(), base = { ...ri.x, invest: Math.round(sipTotalNow(true)) || ri.x.invest, ...(state.retireSaved && state.retireSaved.values ? state.retireSaved.values : {}) };
  const tx = state.retireTry || (state.retireTry = { x: { ...base }, b: ri.b });
  const changed = tx.x.retire !== base.retire;
  const ep = sheetRowRaw('Savings Schemes', 'EPF'), pp = sheetRowRaw('Savings Schemes', 'PPF'), fd = sheetRowRaw('Savings Schemes', 'Fixed deposits');
  const today = [ep && ['Employees’ Provident Fund (EPF)', num(ep[2])], pp && ['Public Provident Fund (PPF)', num(pp[2])], fd && num(fd[2]) > 0 && ['Fixed deposits', num(fd[2])]].filter(Boolean);
  return `<section class="hero" id="rt-card">${retireCard(tx.x, tx.b)}</section>
  <div id="rt-path">${retirePathChart(tx.x, tx.b)}</div>
  <section class="sec box"><div class="sec-h"><h3>Adjust your plan</h3><button id="rp-edit">More settings</button></div>
    <div class="rf"><div class="row"><label for="rq-retire">Retirement age</label><b class="num" id="rqv-retire">${tx.x.retire} years</b></div>
      <input type="range" id="rq-retire" data-q="retire" min="35" max="75" step="1" value="${tx.x.retire}"></div>
    <div class="rf" style="border-bottom:none"><div class="row"><label for="rq-invest">Monthly investment</label><b class="num" id="rqv-invest">${inr(tx.x.invest)}</b></div>
      <input type="range" id="rq-invest" data-q="invest" min="0" max="300000" step="1000" value="${tx.x.invest}"></div>
    <p class="small muted" style="margin:0">Assumes ${pct(tx.x.rb)} return before retirement, ${pct(tx.x.step)} more invested each year, ${pct(tx.x.inf)} inflation.</p>
    <button class="primary" id="rq-save" ${changed ? '' : 'hidden'}>Save plan</button>
  </section>
  ${today.length ? `<section class="sec box"><div class="sec-h"><h3>Retirement savings today</h3><span class="small muted">${inr(today.reduce((s, t) => s + t[1], 0))}</span></div>
    ${today.map(t => `<div class="kv"><span>${t[0]}</span><span class="num">${inr(t[1])}</span></div>`).join('')}</section>` : ''}


`;
}

/* ---------------- Salary, Money, Investments (layout from the reference screens) ---------------- */
/* same row, but every column kept in place (blank cells stay blank) */
function sheetRowRaw(sheetName, startsWith) {
  const sh = sheetList().find(s => s.name === sheetName); if (!sh) return null;
  const r = sh.rows.find(x => String(x.c[0] || '').trim().toLowerCase().startsWith(startsWith.toLowerCase()));
  return r ? r.c : null;
}
function sheetRowCells(sheetName, startsWith) {
  const sh = sheetList().find(s => s.name === sheetName); if (!sh) return null;
  const r = sh.rows.find(x => (x.c.find(t => t) || '').trim().toLowerCase().startsWith(startsWith.toLowerCase()));
  return r ? r.c.filter(t => t) : null;
}
const PAY_LABEL = { 'Basic': 'Basic pay', 'HRA': 'House rent allowance', 'Special Allowance': 'Special allowance', 'Statutory Bonus': 'Statutory bonus',
  'Leave Encashment': 'Leave encashment', 'Performance Incentive': 'Performance bonus', 'PF (Employee)': 'Provident fund (PF)',
  'Professional Tax': 'Professional tax', 'Income Tax': 'Income tax (TDS)', 'ESI': 'ESI', 'Labour Welfare Fund': 'Labour welfare fund', 'Meal Recovery': 'Meal recovery' };
function viewSalary() {
  const first = latestPayslip();
  if (!first) return `<div class="empty">No payslips yet. Excel sends them with your sheets; run AppLinkNow, then tap ⟳.</div>`;
  const idx = state.payIdx == null ? first.index : state.payIdx, ps = latestPayslip(idx), r = ps.row;
  const gross = num(r['Gross Earnings']), ded = num(r['Total Deductions']), net = num(r['Net Pay']);
  const earn = ['Basic', 'HRA', 'Special Allowance', 'Statutory Bonus', 'Leave Encashment', 'Performance Incentive'].filter(h => num(r[h]) > 0);
  const deds = ['PF (Employee)', 'Professional Tax', 'Income Tax', 'ESI', 'Labour Welfare Fund', 'Meal Recovery'].filter(h => num(r[h]) > 0);
  const line = (l, v, b) => `<div class="kv ${b ? 'kvb' : ''}"><span>${l}</span><span class="num">${inr(v)}</span></div>`;
  const fy = (sheetList().find(s => s.name === 'Salary') || { rows: [] }).rows.map(x => x.c.filter(t => t)).filter(c => /^FY \d{4}/.test(c[0] || '') && num(c[1]) > 0);
  const yOf = m => (String(m).match(/\d{4}/) || [''])[0], years = [...new Set(ps.months.map(yOf))].filter(Boolean).sort().reverse(), yr = yOf(ps.months[idx]);
  const inYr = ps.months.map((m, k) => ({ m, k })).filter(x => yOf(x.m) === yr).reverse();
  return `<div class="row2" style="margin-bottom:12px">
      <div><label class="f" for="pay-year" style="margin-top:0">Year</label><select class="inp" id="pay-year">${years.map(y => `<option ${y === yr ? 'selected' : ''}>${y}</option>`).join('')}</select></div>
      <div><label class="f" for="pay-month" style="margin-top:0">Month</label><select class="inp" id="pay-month">${inYr.map(x => `<option value="${x.k}" ${x.k === idx ? 'selected' : ''}>${esc((() => { const t = String(x.m).replace(/[\s-]*\d{4}\s*$/, ''), i = MON.findIndex(mm => mm.toLowerCase() === t.slice(0, 3).toLowerCase()); return i >= 0 ? MONF[i] : (t || x.m); })())}</option>`).join('')}</select></div></div>
    <section class="hero">
      <p class="hero-k" style="margin-top:0">Net take-home pay</p>
      <h2 class="hero-v num">${inr(net)}</h2>
      <div class="meter"><i style="width:${gross ? (net / gross * 100).toFixed(1) : 0}%"></i></div>
      <div class="hero-tiles"><div><span>Gross</span><b class="num">${inr(gross)}</b></div><div><span>Deductions</span><b class="num">${inr(ded)}</b></div></div>
    </section>
    <section class="sec box"><div class="sec-h"><h3>Earnings</h3></div>
      ${earn.map(h => line(PAY_LABEL[h] || h, num(r[h]))).join('')}${line('Gross earnings', gross, true)}</section>
    <section class="sec box"><div class="sec-h"><h3>Deductions</h3></div>
      ${deds.map(h => line(PAY_LABEL[h] || h, num(r[h]))).join('')}${line('Total deductions', ded, true)}</section>
    <section class="sec box"><div class="sec-h"><h3>Details</h3></div>
      <div class="kv"><span class="muted">Employer</span><span>${esc(r.Employer || '')}</span></div>
      <div class="kv"><span class="muted">Role</span><span>${esc(r.Designation || '')}</span></div>
      <div class="kv"><span class="muted">Paid into</span><span>${esc(r.Bank || '')}</span></div>
      <div class="kv"><span class="muted">Employer PF</span><span class="num">${inr(num(r['PF (Employer)']))}</span></div></section>
    <button class="primary" id="pay-share">Share payslip summary</button>
`;
}
function bindSalary() {
  const sel = document.getElementById('pay-month'); if (!sel) return;
  sel.onchange = () => { state.payIdx = Number(sel.value); render(); };
  const ys = document.getElementById('pay-year');
  if (ys) ys.onchange = () => {                                    // newest payslip of the chosen year
    const ps = latestPayslip(); const k = ps.months.map((m, i) => ({ m, i })).filter(x => (String(x.m).match(/\d{4}/) || [''])[0] === ys.value).pop();
    if (k) { state.payIdx = k.i; render(); }
  };
  document.getElementById('pay-share').onclick = async () => {
    const r = latestPayslip(state.payIdx == null ? undefined : state.payIdx).row;
    const t = `Payslip ${r.Month} – ${r.Employer}\nGross ${inr(num(r['Gross Earnings']))}\nDeductions ${inr(num(r['Total Deductions']))}\nNet pay ${inr(num(r['Net Pay']))}`;
    try { if (navigator.share) await navigator.share({ title: `Payslip ${r.Month}`, text: t }); else { await navigator.clipboard.writeText(t); toast('Copied'); } } catch (e) {}
  };
}

function viewMoney() {
  const k = kpis(), m = pDate(k.month), mode = state.moneyMode || 'exp', ym = String(k.month || '').slice(0, 7);
  const seg = `<div class="seg seg2" id="money-mode"><button data-mm="inc" class="${mode === 'inc' ? 'on' : ''}">Income</button><button data-mm="exp" class="${mode === 'exp' ? 'on' : ''}">Expenses</button></div>`;
  const bars = (list, cls) => { const max = Math.max(1, ...list.map(x => x.v));
    return list.map(x => `<div class="brow"><div class="row"><span>${esc(x.name)}${x.flag ? ` <span class="small warn">⚠ ${esc(x.flag)}</span>` : ''}</span><b class="num">${inr(x.v)}</b></div>
      <div class="meter thin ${cls || ''}"><i style="width:${(x.v / max * 100).toFixed(1)}%"></i></div></div>`).join(''); };
  let body;
  if (mode === 'inc') {
    const rows = tbl('AppRecent').filter(t => t.Type === 'Income' && String(t.Date).startsWith(ym));
    const by = {}; rows.forEach(t => { by[t.Category] = (by[t.Category] || 0) + (n(t.Amount) || 0); });
    const list = Object.entries(by).map(([name, v]) => ({ name, v })).sort((x, y) => y.v - x.v);
    const tot = list.reduce((s, x) => s + x.v, 0);
    body = `<section class="hero"><p class="hero-k" style="margin-top:0">Income received${m ? ' in ' + MONF[m.getMonth()] : ''}</p>
        <h2 class="hero-v num">${inr(tot)}</h2><p class="hero-s" style="margin:0">${rows.length} credits, by the date they reached your bank</p></section>
      <section class="sec box"><div class="sec-h"><h3>Where it came from</h3></div>${list.length ? bars(list, 'inc') : '<p class="small muted">No income this month yet.</p>'}</section>`;
  } else {
    const net = netPay(), p = activePlan(), limit = spendLimit(net, p), spent = budgetSpent(), used = limit > 0 ? spent / limit : 0;
    const unu = unusualCats(ym), list = tbl('AppBudget').filter(r => r.Category && n(r.Spent) > 0 && !ASIDE_OUT.test(r.Category)).map(r => ({ name: r.Category, v: n(r.Spent), flag: (unu[r.Category] || {}).label })).sort((x, y) => y.v - x.v);
    body = `<section class="hero"><div class="row"><p class="hero-k" style="margin:0">Total spent${m ? ' in ' + MONF[m.getMonth()] : ''}</p>
          ${isFinite(net) ? `<p class="hero-k" style="margin:0;text-align:right">Limit ${inr(limit)}</p>` : ''}</div>
        <h2 class="hero-v num">${inr(spent)}</h2>
        ${isFinite(net) ? `<div class="meter ${used > 1 ? 'over' : ''}"><i style="width:${Math.min(100, used * 100).toFixed(1)}%"></i></div>
        <p class="hero-s">${used > 1 ? `${inr(spent - limit)} over your net-pay limit (${Math.round(used * 100)}%) · <button class="linkbtn" data-gotab="whyover" style="padding:0">See why</button>` : `${inr(limit - spent)} left, ${Math.round(used * 100)}% of your net-pay limit used`}</p>
        <p class="small muted" style="margin:6px 0 0">Limit = ${(() => { const d = pDate(kpis().month); return d ? MONF[new Date(d.getFullYear(), d.getMonth() - 1, 1).getMonth()] : 'last month’s'; })()} salary ${inr(net)} − savings ${inr(Number(p.savings) || 0)}.</p>${asideNote()}` : ''}</section>
      <section class="sec"><div class="group"><button class="navrow" data-gotab="moneydate"><span class="nt">Monthly check<br><span class="small muted">a few minutes once a month: what went over, what to fix</span></span><span class="chev">›</span></button></div></section>
      ${viewMonthEnd()}
      ${viewTrends()}
      <section class="sec"><div class="group"><button class="navrow" data-gotab="loans"><span class="nt">Loans<br><span class="small muted">${inr(n(kpis().loans_owed))} still owed · prepay what-if</span></span><span class="chev">›</span></button></div></section>
      <section class="sec"><div class="group"><button class="navrow" data-gotab="bills"><span class="nt">Bills and subscriptions<br><span class="small muted">${(() => { const l = statuses('bills'), nx = l.filter(x => x.st.s === 'due').sort((a, b) => a.st.due - b.st.due)[0]; return l.length ? (nx ? `Next: ${esc(nx.it.name)}, ${esc(nx.st.txt.toLowerCase())}` : `${l.filter(x => x.st.s === 'paid').length} of ${l.length} paid`) : 'Rent, EMIs, LIC, subscriptions – with reminders'; })()}</span></span><span class="chev">›</span></button></div></section>
      <section class="sec box"><div class="sec-h"><h3>Last 12 months</h3></div>${monthlyChart(tbl('AppMonthly'))}</section>`;
  }
  return seg + body + `<button class="secondary" data-gotab="tx" style="margin-top:16px">View all transactions</button>
    <button class="fab" data-gotab="add"><span>＋</span> Add transaction</button>`;
}
function bindMoney() {
  document.querySelectorAll('[data-mm]').forEach(b => b.onclick = () => { state.moneyMode = b.dataset.mm; render(); });
}

function viewInvest() {
  const w = worthNow(), parts = w.have.filter(r => r.k !== 'banks' && r.v), tot = parts.reduce((a, r) => a + r.v, 0), k = kpis();
  const mkt = parts.filter(r => r.k === 'mf' || r.k === 'st'), gain = mkt.reduce((a, r) => a + (r.gain || 0), 0), td = portfolioToday();
  const go = { mf: 'holdings', st: 'holdings', epf: 'pfedit', ppf: 'pfedit', fd: 'others', oth: 'others' };
  const COL = { mf: '#6fd3a0', st: '#f2c26b', epf: '#3f74b3', ppf: '#a9cdf5', fd: '#c9a7f0', oth: '#8a96a3' };
  return `<section class="hero">
      <p class="hero-k" style="margin-top:0">All investments</p>
      <h2 class="hero-v num">${inr(tot)}</h2>
      <p class="hero-s" style="margin:-6px 0 0">Funds and stocks <b class="${gain >= 0 ? '' : ''}">${gain >= 0 ? '+' : '−'}${inr(Math.abs(gain))}</b>${td ? ` · today ${td.d >= 0 ? '+' : '−'}${inr(Math.abs(td.d))}` : ''}</p>
      <div class="hero-tiles"><div><span>Investing a month</span><b class="num">${inr(k.invest_actual_month)}</b></div><div><span>SIPs, PPF & LIC a month</span><b class="num">${inr(sipTotalNow())}</b></div></div>
    </section>
    <section class="sec box">
      <div class="stack" style="margin:2px 0 12px">${parts.map(r => `<i style="width:${(r.v / (tot || 1) * 100).toFixed(1)}%;background:${COL[r.k]}"></i>`).join('')}</div>
      ${parts.map(r => `<button class="worth-row" data-gotab="${go[r.k]}"><span class="wr-t"><b><i class="dot-c" style="background:${COL[r.k]}"></i>${esc(r.name)}</b>${r.sub ? `<small>${esc(r.sub)}</small>` : ''}</span>
        <span class="wr-v"><b class="num">${inr(r.v)}</b><small class="${r.gain == null ? '' : r.gain >= 0 ? 'good' : 'bad'}">${r.gain == null ? Math.round(r.v / (tot || 1) * 100) + '%' : (r.gain >= 0 ? '+' : '−') + inr(Math.abs(r.gain))}</small></span></button>`).join('')}
      ${mkt.length ? (() => { const v = mkt.reduce((a, r) => a + r.v, 0), inv = v - gain; return `<button class="worth-row total" data-gotab="holdings"><span class="wr-t"><b>Mutual funds + stocks</b><small>invested ${inr(inv)}</small></span><span class="wr-v"><b class="num">${inr(v)}</b><small class="${gain >= 0 ? 'good' : 'bad'}">${gain >= 0 ? '+' : '−'}${inr(Math.abs(gain))}</small></span></button>`; })() : ''}
    </section>
    <div style="height:64px"></div><button class="fab" data-newtrade><span>＋</span> Add buy / sell</button>`;
}
function viewHoldings() {
  return `${viewInvestFunds()}${viewInvestChart()}
    <button class="secondary" data-sheet-open="Stocks & MF">Funds and stocks in Excel</button>
    <div style="height:64px"></div><button class="fab" data-newtrade><span>＋</span> Add buy / sell</button>`;
}
/* ---------------- Investments: holdings at latest prices, buy / sell from the phone ---------------- */
const INV_TYPES = ['Equity MF', 'Index fund', 'ELSS (tax saver)', 'Small / Mid cap MF', 'Hybrid MF', 'Debt MF', 'Stock', 'ETF', 'Gold'];
const INV_PLATFORMS = ['Groww', 'YES Bank SIP (auto-debit)', 'Paytm Money', 'Zerodha', 'INDmoney', 'Other'];
function inv() { return (state.data && state.data.invest) || null; }
function priceOf(code) {
  const c = String(code || '').trim().toUpperCase(); if (!c || !state.prices) return null;
  const p = (state.prices.prices || []).find(x => x.code === c); if (!p) return null;
  const prev = (state.prices.prev || {})[c]; return prev ? { ...p, prev } : p;
}
/* Holdings as Excel last sent them, plus buys/sells saved on the phone that Excel hasn't added yet,
   valued at the latest price from prices.json (units × price). */
function invHoldings() {
  const x = inv(), list = [];
  const find = nm => list.find(h => h.name.toLowerCase() === String(nm).trim().toLowerCase());
  // A share listed with an exchange symbol (not a numeric fund code) is a stock, even if Excel's Type says "MF".
  const fixType = (code, type) => (code && !/^\d+$/.test(String(code)) && /MF|fund|ELSS|index/i.test(type || '')) ? 'Stock' : (type || '');
  for (const h of (x && x.holdings) || []) list.push({ name: h.name, code: h.code || '', type: fixType(h.code, h.type), platform: h.platform || '',
    units: Number(h.units) || 0, invested: Number(h.invested) || 0, xlValue: Number(h.value) || 0, pending: 0 });
  const inExcel = new Set(((x && x.log) || []).map(r => r[5]));
  for (const p of state.trades.filter(t => !inExcel.has(t.id)).slice().reverse()) {     // oldest first
    const t = p.entry; let h = find(t.name);
    if (!h) { h = { name: t.name, code: t.code || '', type: t.type || '', platform: t.platform || '', units: 0, invested: 0, xlValue: 0, pending: 0 }; list.push(h); }
    if (!h.code && t.code) h.code = t.code;
    if (t.side === 'Buy') { h.units += t.units; h.invested += t.amount; }
    else { h.invested -= h.units > 0 ? h.invested * Math.min(1, t.units / h.units) : 0; h.units -= t.units; }
    h.pending++;
  }
  for (const d of state.tradeDels) {
    const e = d.entry, h = find(e.name); if (!h || !(Number(e.units) > 0)) continue;
    if (e.side === 'Sell') { h.units += Number(e.units); h.invested += Number(e.amount) || 0; } else { h.units -= Number(e.units); h.invested -= Number(e.amount) || 0; }
    h.pending++;
  }
  const fifo = fifoCosts();
  for (const h of list) {
    const f = fifo[h.name.toLowerCase()];         // cost of the units you still hold (FIFO, like Groww) – profit from earlier sales isn't counted again
    if (f && Math.abs(f.units - h.units) <= Math.max(0.01, h.units * 0.001)) { h.avgInvested = h.invested; h.invested = f.cost; }
    const fx = fixedCode(h.name); if (fx && fx !== h.code) { h.codeWas = h.code; h.code = fx; }
    let p = priceOf(h.code); const cpu = h.units > 0 && h.invested > 0 ? h.invested / h.units : 0;
    if (p && cpu && (p.price / cpu > 25 || p.price / cpu < 1 / 50) && !/^\d+$/.test(h.code)) { h.priceOdd = p.price; p = null; }   // price from the wrong company (e.g. a suspended stock's quote page)
    h.price = p ? p.price : null; h.priceDate = p ? p.date : '';
    h.value = p && h.units > 0 ? h.units * p.price : (h.pending ? Math.max(0, h.invested) : h.xlValue);
    h.gain = h.value - h.invested;
  }
  return list.filter(h => h.units > 1e-6 || h.pending).sort((a, b) => b.value - a.value);
}
/* FIFO cost of what you still hold, per holding: oldest units are the ones sold (Groww and the tax rules work this way) */
function fifoCosts() {
  const key = [state.data, state.trades.length, state.tradeDels.length];
  if (state._fifo && state._fifo.key.every((x, i) => x === key[i])) return state._fifo.v;
  const out = {}, rows = tradeLog().filter(r => !r.empty && !r.deleting && Number(r.units) > 0 && /^(Buy|Sell)$/.test(r.side)).sort((a, b) => String(a.date).localeCompare(String(b.date)) || (a.side === 'Buy' ? -1 : 1));
  for (const r of rows) {
    const k = String(r.name).toLowerCase(), o = out[k] || (out[k] = { lots: [] }); let u = Number(r.units);
    if (r.side === 'Buy') { o.lots.push([u, Number(r.amount) || 0]); continue; }
    while (u > 1e-9 && o.lots.length) { const l = o.lots[0], t = Math.min(u, l[0]); l[1] -= l[1] * t / l[0]; l[0] -= t; u -= t; if (l[0] < 1e-9) o.lots.shift(); }
  }
  for (const o of Object.values(out)) { o.units = o.lots.reduce((a, l) => a + l[0], 0); o.cost = o.lots.reduce((a, l) => a + l[1], 0); }
  state._fifo = { key, v: out }; return out;
}
function tradeLog() {
  const x = inv(), inExcel = new Set(((x && x.log) || []).map(r => r[5]));
  const rows = state.trades.filter(t => !inExcel.has(t.id)).map(t => ({ date: t.entry.date, side: t.entry.side, name: t.entry.name, units: t.entry.units, amount: t.entry.amount, id: t.id, pending: true, platform: t.entry.platform || '' }));
  const dels = new Set(state.tradeDels.map(d => d.entry.row));
  for (const r of (x && x.log) || []) rows.push({ date: r[0], side: r[1], name: r[2], units: r[3], amount: r[4], id: r[5], row: r[6], platform: r[7] || '', pending: false,
    empty: !(Number(r[3]) > 0 && (Number(r[4]) > 0 || r[1] === 'Buy')), bonus: Number(r[3]) > 0 && !(Number(r[4]) > 0), deleting: r[6] != null && dels.has(r[6]) });
  return rows.sort((a, b) => String(b.date).localeCompare(String(a.date)));
}
/* Long-term gain watch: every stock you hold, lots older than 1 year (FIFO), worth more than they cost.
   The notification job does the same check on every price update and tells you once per crossing. */
function longTermWatch() {
  const isStock = h => !/debt|gilt|liquid|bond/i.test((h.type || '') + ' ' + h.name);      // stocks and equity funds
  const log = tradeLog().filter(r => !r.empty && !r.deleting && Number(r.units) > 0).sort((a, b) => String(a.date).localeCompare(String(b.date)));
  const now = new Date(), yearAgo = new Date(now.getFullYear() - 1, now.getMonth(), now.getDate());
  return invHoldings().filter(h => h.units > 1e-6 && isStock(h)).map(h => {
    const lots = [];
    for (const r of log.filter(r => String(r.name).toLowerCase() === h.name.toLowerCase())) {
      if (r.side === 'Buy') { lots.push({ date: String(r.date).slice(0, 10), units: Number(r.units), cost: Number(r.amount) || 0 }); continue; }
      let u = Number(r.units);
      while (u > 1e-9 && lots.length) { const l = lots[0], take = Math.min(u, l.units); l.cost -= l.cost * take / l.units; l.units -= take; u -= take; if (l.units < 1e-9) lots.shift(); }
    }
    const old = lots.filter(l => pDate(l.date) < yearAgo), young = lots.filter(l => pDate(l.date) >= yearAgo);
    const units = old.reduce((s, l) => s + l.units, 0), cost = old.reduce((s, l) => s + l.cost, 0);
    const value = h.price != null && units > 0 ? units * h.price : null;
    const nx = young[0] ? pDate(young[0].date) : null;
    return { h, units, cost, value, gain: value != null ? value - cost : null,
      next: nx ? new Date(nx.getFullYear() + 1, nx.getMonth(), nx.getDate() + 1) : null, nextUnits: young[0] ? young[0].units : 0 };
  }).sort((a, b) => (b.gain || -1e12) - (a.gain || -1e12));
}
function viewLongTerm() {
  const w = longTermWatch(); if (!w.length) return '';
  const ready = w.filter(x => x.gain > 0);
  return `<section class="sec box"><div class="sec-h"><h3>Long-term gain watch</h3><span class="small muted">automatic</span></div>
    <p class="small muted" style="margin:-4px 0 8px">Every stock and equity fund you hold is watched. When units you’ve held for more than a year are worth more than you paid, your phone gets a notification straight after the next price update (hourly while the market is open).</p>
    ${ready.length ? `<p class="small good" style="margin:0 0 8px">${ready.length} holding${ready.length === 1 ? '' : 's'} in long-term gain now.</p>` : ''}
    ${w.map(x => `<div class="kv"><span>${esc(x.h.name)}<br><span class="small muted">${x.units > 0 ? `${fUnits(x.units)} of ${fUnits(x.h.units)} units over 1 year · cost ${inr(x.cost)}` : 'Nothing over 1 year yet'}${x.next ? ` · ${fUnits(x.nextUnits)} more turn 1 year on ${fDay(x.next)}` : ''}</span></span>
      <span class="num" style="text-align:right">${x.gain == null ? '<span class="muted">–</span>' : `<b class="${x.gain >= 0 ? 'good' : 'bad'}">${x.gain >= 0 ? '+' : '−'}${inr(Math.abs(x.gain))}</b><br><span class="small muted">${x.cost > 0 ? ((x.gain / x.cost) * 100).toFixed(1) + '%' : ''}</span>`}</span></div>`).join('')}
  </section>`;
}
function fUnits(u) { return (Math.round(u * 1000) / 1000).toLocaleString('en-IN', { maximumFractionDigits: 3 }); }

function viewInvestFunds() {
  const all = invHoldings().filter(h => h.units > 1e-6), isStock = h => /stock|share|etf/i.test(h.type || '') || (h.code && !/^\d+$/.test(h.code));
  const mf = all.filter(h => !isStock(h)).sort((a, b) => b.value - a.value), st = all.filter(isStock).sort((a, b) => b.value - a.value);
  const tv = l => l.reduce((s, h) => s + (Number(h.value) || 0), 0), ti = l => l.reduce((s, h) => s + (Number(h.invested) || 0), 0), tot = tv(all);
  const dates = all.map(h => h.priceDate).filter(Boolean).sort(), short = nm => String(nm).replace(/ (Fund|Direct|Plan|Growth|Limited|Ltd)\b.*$/i, '').replace(/\s+(Fund|Limited)$/i, '');
  const PAL = ['#4b7fbf', '#3fb68b', '#e0a43a', '#b07ad9', '#e06a6a', '#4fb3c8', '#9aa7b8', '#c98b5a'];
  const donut = (l, label) => { const T = tv(l) || 1; let a0 = -Math.PI / 2; const arcs = l.map((h, k) => { const a1 = a0 + (Number(h.value) || 0) / T * Math.PI * 2, big = a1 - a0 > Math.PI ? 1 : 0;
      const p = (a, r) => `${(60 + r * Math.cos(a)).toFixed(2)},${(60 + r * Math.sin(a)).toFixed(2)}`, d = `M${p(a0, 52)} A52,52 0 ${big} 1 ${p(a1 - 0.0001, 52)} L${p(a1 - 0.0001, 32)} A32,32 0 ${big} 0 ${p(a0, 32)} Z`; a0 = a1;
      return `<path d="${d}" fill="${PAL[k % PAL.length]}"/>`; }).join('');
    return `<svg viewBox="0 0 120 120" width="112" height="112" aria-label="${esc(label)} split">${arcs}<text x="60" y="57" text-anchor="middle" font-size="9" fill="currentColor" opacity=".7">${esc(label)}</text><text x="60" y="71" text-anchor="middle" font-size="11" font-weight="700" fill="currentColor">${l.length}</text></svg>`; };
  const block = (title, l) => { if (!l.length) return ''; const v = tv(l), inv = ti(l), g = v - inv, mx = Math.max(...l.map(h => Math.max(h.value || 0, h.invested || 0)), 1);
    return `<section class="sec box"><div class="sec-h"><h3>${title}</h3><span class="small num">${inr(v)} <span class="${g >= 0 ? 'good' : 'bad'}">${g >= 0 ? '+' : '−'}${inr(Math.abs(g))}${inv ? ` (${(g / inv * 100).toFixed(1)}%)` : ''}</span></span></div>
      <div style="display:flex;gap:12px;align-items:center;margin:2px 0 10px">${donut(l, title.split(' ')[0])}<div style="flex:1;font-size:12px">${l.slice(0, 10).map((h, k) => `<div style="display:flex;align-items:center;gap:6px;margin:2px 0"><i style="width:9px;height:9px;border-radius:2px;background:${PAL[k % PAL.length]};flex:none"></i><span style="flex:1;overflow:hidden;white-space:nowrap;text-overflow:ellipsis">${esc(short(h.name))}</span><b class="num">${v ? Math.round(h.value / v * 100) : 0}%</b></div>`).join('')}</div></div>
      ${l.map((h, k) => { const s2 = holdingStats(h), gp = h.invested > 0 ? h.gain / h.invested * 100 : 0;
        return `<div class="hbar" style="margin:10px 0 0"><div style="display:flex;justify-content:space-between;gap:8px;font-size:13px"><span style="overflow:hidden;white-space:nowrap;text-overflow:ellipsis"><i style="display:inline-block;width:8px;height:8px;border-radius:2px;background:${PAL[k % PAL.length]};margin-right:5px"></i>${esc(short(h.name))}</span><span class="num" style="white-space:nowrap"><b>${inr(h.value)}</b> <span class="${h.gain >= 0 ? 'good' : 'bad'}">${h.gain >= 0 ? '+' : ''}${gp.toFixed(1)}%</span></span></div>
          <div style="position:relative;height:10px;border-radius:5px;background:var(--hair,#2a2f36);margin-top:4px;overflow:hidden" title="invested ${inr(h.invested)} · now ${inr(h.value)}"><i style="position:absolute;left:0;top:0;bottom:0;width:${(Math.min(h.invested, h.value) / mx * 100).toFixed(1)}%;background:${PAL[k % PAL.length]};opacity:.9"></i><i style="position:absolute;top:0;bottom:0;left:${(Math.min(h.invested, h.value) / mx * 100).toFixed(1)}%;width:${(Math.abs(h.value - h.invested) / mx * 100).toFixed(1)}%;background:${h.gain >= 0 ? 'var(--good)' : 'var(--bad)'};opacity:${h.gain >= 0 ? .9 : .45}"></i></div>
          <div class="small muted" style="margin-top:2px;font-size:11px">invested ${inr(h.invested)}${s2.day != null ? ` · <span class="${s2.day >= 0 ? 'good' : 'bad'}">${s2.day >= 0 ? '▲' : '▼'}${inr(Math.abs(s2.day))} today</span>` : ''}${s2.xirr != null ? ` · XIRR ${pctTxt(s2.xirr)}` : ''}${h.pending ? ` · <span class="warn">${h.pending} waiting for Excel</span>` : ''} · <button class="linkbtn" data-hcode="${esc(h.name)}" style="font-size:11px">code ${esc(h.code || 'missing')}</button></div></div>`; }).join('')}
      <p class="small muted" style="margin:8px 0 0;font-size:11px">Each bar: colour = money still there, <span class="good">green</span> = gain over what you put in${l.some(h => h.gain < 0) ? ', <span class="bad">dark red</span> = money lost' : ''}. Longer bar = bigger holding.</p></section>`; };
  const log = tradeLog().slice(0, state.logAll ? 60 : 6), pen = '<svg viewBox="0 0 24 24" width="12" height="12" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M4 20h4L19 9l-4-4L4 16v4z"/></svg>';
  const mfV = tv(mf), stV = tv(st);
  return `<section class="sec box"><div class="sec-h"><h3>Funds and stocks</h3>${all.length ? `<span class="small num">${inr(tot)}</span>` : ''}</div>
      ${(() => { const td = portfolioToday(); return td ? `<p class="small" style="margin:-4px 0 8px">Today <b class="num ${td.d >= 0 ? 'good' : 'bad'}">${td.d >= 0 ? '+' : '−'}${inr(Math.abs(td.d))} (${pctTxt(td.pct, 2)})</b></p>` : ''; })()}
      ${tot ? `<div style="display:flex;height:16px;border-radius:8px;overflow:hidden;margin:4px 0 6px"><i style="width:${(mfV / tot * 100).toFixed(1)}%;background:#4b7fbf"></i><i style="width:${(stV / tot * 100).toFixed(1)}%;background:#e0a43a"></i></div>
        <div class="small" style="display:flex;justify-content:space-between"><span><i style="display:inline-block;width:9px;height:9px;border-radius:2px;background:#4b7fbf"></i> Mutual funds ${Math.round(mfV / tot * 100)}% · ${inr(mfV)}</span><span><i style="display:inline-block;width:9px;height:9px;border-radius:2px;background:#e0a43a"></i> Stocks ${Math.round(stV / tot * 100)}% · ${inr(stV)}</span></div>` : '<p class="small muted" style="margin:4px 0 0">No buys or sells yet. Add your first one and it becomes a holding.</p>'}
      <p class="small muted" style="margin:6px 0 0;font-size:11px">Invested ${inr(ti(all))}. ${dates.length ? `Prices from ${fDay(pDate(dates[dates.length - 1]))}.` : ''}</p></section>
    ${block('Mutual funds', mf)}${block('Stocks', st)}
    ${log.length ? `<section class="sec box" style="padding-top:10px;padding-bottom:10px"><div class="sec-h" style="margin-bottom:4px"><h3 style="font-size:.9rem">Recent buys and sells</h3>${tradeLog().length > 6 ? `<button class="linkbtn" id="log-more" style="font-size:12px">${state.logAll ? 'Show fewer' : 'Show all'}</button>` : ''}</div>
      ${log.map(r => `<div class="${r.deleting ? 'striked' : ''}" style="display:flex;align-items:center;gap:6px;font-size:12px;padding:4px 0;border-top:1px solid var(--hair,#2a2f36)">
        <span class="muted" style="width:46px;flex:none">${esc((fDay(pDate(r.date)) || '').replace(/ \d{4}$/, ''))}</span>
        <span style="width:34px;flex:none" class="${r.side === 'Sell' ? 'good' : ''}">${r.empty ? '–' : r.bonus ? 'Bonus' : esc(r.side)}</span>
        <span style="flex:1;overflow:hidden;white-space:nowrap;text-overflow:ellipsis">${r.empty ? `<span class="warn">empty Excel row ${esc(r.row)}</span>` : esc(short(r.name))}${r.pending ? ' <span class="warn">·⏳</span>' : ''}</span>
        <span class="num" style="flex:none">${r.empty ? '' : (r.side === 'Sell' ? '+' : '') + inr(Number(r.amount) || 0)}</span>
        ${r.pending ? `<button class="linkbtn" data-trade-edit="${esc(r.id)}" aria-label="Edit" style="padding:0 4px">${pen}</button><button class="linkbtn" data-trade-del="${esc(r.id)}" aria-label="Remove" style="font-size:12px">✕</button>`
          : r.row && !r.deleting ? `<button class="linkbtn" data-log-edit="${esc(r.row)}" aria-label="Edit" style="padding:0 4px">${pen}</button><button class="linkbtn" data-log-del="${esc(r.row)}" aria-label="Delete" style="font-size:12px">✕</button>` : r.deleting ? `<button class="linkbtn" data-log-undo="${esc(r.row)}" style="font-size:12px">Undo</button>` : ''}</div>`).join('')}
      ${log.some(r => r.empty && !r.deleting) ? `<button class="secondary" id="log-del-empty">Delete all ${log.filter(r => r.empty && !r.deleting).length} empty rows</button>` : ''}
      <p class="small muted" style="margin:4px 0 0;font-size:11px">⏳ = waiting for Excel. Tap ✎ to edit.</p></section>` : ''}`;
}
function viewInvestPf() {
  const x = inv() || {}, e = x.epf, p = x.ppf || {}, b = balPending(), pc = v => (Number(v) * 100).toFixed(2).replace(/\.?0+$/, '') + '%';
  const wait = b ? `<p class="small warn" style="margin:2px 0 8px">Waiting for Excel: EPF ${inr(b.values.epf)}, EPS ${inr(b.values.eps)} (as of ${esc(fDay(pDate(b.values.asOf)))}), PPF ${inr(b.values.ppf)}. Open the workbook to apply.</p>` : '';
  return `<section class="sec box"><div class="sec-h"><h3>PF and PPF</h3><span class="small">from your passbook</span></div>${wait}
      ${e ? `<div class="kv"><span>EPF + EPS<br><span class="small muted">Passbook as of ${e.asOf ? esc(fDay(pDate(e.asOf))) : '–'}${Number(e.invested) > 0 ? ` · invested ${inr(e.invested)}` : ' · invested not entered'}</span></span><span class="num" style="text-align:right">${inr(e.value)}<br>${Number(e.invested) > 0 ? `<span class="small ${e.value >= e.invested ? 'good' : 'bad'}">${e.value >= e.invested ? '+' : '−'}${inr(Math.abs(e.value - e.invested))}</span>` : `<span class="small muted">EPS ${inr(e.epsTotal)}</span>`}</span></div>
      <div class="kv"><span>Into EPF each month<br><span class="small muted">You ${pc(e.yourRate)} = ${inr(e.youMonth)} · employer ${inr(e.employerMonth)} after EPS</span></span><span class="num" style="text-align:right">${inr(e.epfMonth)}<br><span class="small muted">EPS ${inr(e.epsMonth)}</span></span></div>
      <div class="kv"><span>PPF<br><span class="small muted">${p.updated ? 'Updated ' + esc(fDay(pDate(p.updated))) : 'Balance you typed'}</span></span><span class="num">${inr(p.balance)}</span></div>`
      : `<p class="small muted" style="margin:4px 0 0">Run the new AppLink macro once in Excel to see your PF and PPF here.</p>`}
      ${state.tab === 'pfedit' ? '' : '<button class="primary" data-gotab="pfedit" style="margin-top:12px">Update PF / PPF</button>'}
    </section>`;
}
/* Update PF / PPF from the phone: saved as settings/balances.json, Excel writes it into Savings Schemes */
function balPending() { const b = state.balSaved; return b && b.id && (!state.data || state.data.balancesApplied !== b.id) ? b : null; }
function pfMonthly(wage, you, er, cap, rate) {
  const emp = Math.round(wage * er), eps = Math.min(emp, Math.round(Math.min(wage, cap) * rate));
  return { you: Math.round(wage * you), eps, erEpf: emp - eps, epf: Math.round(wage * you) + emp - eps };
}
function viewPfEdit() {
  const x = inv() || {}, e = x.epf || {}, p = x.ppf || {}, s = (balPending() || {}).values || {};
  const f = state.pfEdit || (state.pfEdit = {
    epf: s.epf ?? e.epfPassbook ?? '', eps: s.eps ?? e.epsPassbook ?? '', asOf: s.asOf ?? e.asOf ?? isoToday(), inv: s.epfInvested ?? e.invested ?? '',
    ppf: s.ppf ?? p.balance ?? '', ppfDate: s.ppfDate ?? p.updated ?? isoToday(), ppfInv: s.ppfInvested ?? p.invested ?? '',
    wage: s.wage ?? e.wage ?? 25000, you: +(((s.yourRate ?? e.yourRate ?? 0.12) * 100).toFixed(2)), er: +(((s.employerRate ?? e.employerRate ?? 0.12) * 100).toFixed(2)) });
  const m = pfMonthly(Number(f.wage) || 0, (Number(f.you) || 0) / 100, (Number(f.er) || 0) / 100, Number(e.epsCap) || 25000, Number(e.epsRate) || 0.0833);
  const val = v => v === '' || v == null ? '' : String(Math.round(Number(v) * 100) / 100);
  return viewInvestPf() + `<section class="card">
    <h2 style="margin-top:0">EPF passbook</h2>
    <p class="small muted" style="margin:0 0 4px">From UMANG or passbook.epfindia.gov.in. Overwrites the old figures – nothing is added as a new row.</p>
    <label class="f" for="pf-epf">EPF balance (₹)</label>
    <input class="inp num" id="pf-epf" inputmode="decimal" value="${esc(val(f.epf))}" placeholder="Employee + employer share, with interest">
    <label class="f" for="pf-eps">EPS pension balance (₹)</label>
    <input class="inp num" id="pf-eps" inputmode="decimal" value="${esc(val(f.eps))}" placeholder="Pension contribution total">
    <label class="f" for="pf-inv">Total invested so far (₹)</label>
    <input class="inp num" id="pf-inv" inputmode="decimal" value="${esc(val(f.inv))}" placeholder="Your figure – used for gain and return">
    <label class="f" for="pf-asof">Passbook balance as of</label>
    <input class="inp" id="pf-asof" type="date" value="${esc(f.asOf)}" max="${isoToday()}">
    <p class="small muted" style="margin:8px 0 0">Each full month after this date adds ${inr(m.epf)} to EPF and ${inr(m.eps)} to EPS.</p>
  </section>
  <section class="card">
    <h2 style="margin-top:0">PPF</h2>
    <label class="f" for="pf-ppf">PPF balance (₹)</label>
    <input class="inp num" id="pf-ppf" inputmode="decimal" value="${esc(val(f.ppf))}" placeholder="Balance in your passbook">
    <label class="f" for="pf-ppfinv">Total invested so far (₹)</label>
    <input class="inp num" id="pf-ppfinv" inputmode="decimal" value="${esc(val(f.ppfInv))}" placeholder="Your figure – used for gain and return">
    <label class="f" for="pf-ppfd">Balance date</label>
    <input class="inp" id="pf-ppfd" type="date" value="${esc(f.ppfDate || '')}" max="${isoToday()}">
  </section>
  <section class="card">
    <h2 style="margin-top:0">PF % and wage</h2>
    <p class="small muted" style="margin:0 0 4px">Change these only when your salary or PF % changes.</p>
    <label class="f" for="pf-wage">PF wage per month (Basic + DA, ₹)</label>
    <input class="inp num" id="pf-wage" inputmode="decimal" value="${esc(val(f.wage))}">
    <div class="row2">
      <div><label class="f" for="pf-you">Your PF %</label><input class="inp num" id="pf-you" inputmode="decimal" value="${esc(f.you)}"></div>
      <div><label class="f" for="pf-er">Employer PF %</label><input class="inp num" id="pf-er" inputmode="decimal" value="${esc(f.er)}"></div>
    </div>
    <div class="kv" style="margin-top:10px"><span>You → EPF</span><span class="num" id="pf-m-you">${inr(m.you)}</span></div>
    <div class="kv"><span>Employer → EPS (pension, max ₹2,083)</span><span class="num" id="pf-m-eps">${inr(m.eps)}</span></div>
    <div class="kv"><span>Employer → EPF</span><span class="num" id="pf-m-er">${inr(m.erEpf)}</span></div>
    <div class="kv"><span><b>Into EPF each month</b></span><span class="num"><b id="pf-m-epf">${inr(m.epf)}</b></span></div>
  </section>
  <button class="primary" id="pf-save">Save PF and PPF</button>
  <button class="secondary" id="pf-cancel">Cancel</button>
  <p class="note">Saved on GitHub. Excel writes these into Savings Schemes (blue cells) next time it opens – then save the workbook.</p>`;
}
function bindPfEdit() {
  const f = state.pfEdit, $ = id => document.getElementById(id), e = (inv() || {}).epf || {};
  const n = v => { const t = String(v).replace(/[,₹\s%]/g, ''); return t === '' ? null : Number(t); };
  const read = () => { f.epf = $('pf-epf').value; f.eps = $('pf-eps').value; f.inv = $('pf-inv').value; f.ppfInv = $('pf-ppfinv').value; f.asOf = $('pf-asof').value; f.ppf = $('pf-ppf').value;
    f.ppfDate = $('pf-ppfd').value; f.wage = $('pf-wage').value; f.you = $('pf-you').value; f.er = $('pf-er').value; };
  const live = () => {
    read();
    const m = pfMonthly(n(f.wage) || 0, (n(f.you) || 0) / 100, (n(f.er) || 0) / 100, Number(e.epsCap) || 25000, Number(e.epsRate) || 0.0833);
    $('pf-m-you').textContent = inr(m.you); $('pf-m-eps').textContent = inr(m.eps); $('pf-m-er').textContent = inr(m.erEpf); $('pf-m-epf').textContent = inr(m.epf);
  };
  ['pf-wage', 'pf-you', 'pf-er'].forEach(id => $(id).oninput = live);
  ['pf-epf', 'pf-eps', 'pf-ppf'].forEach(id => liveType(id, () => read()));
  $('pf-cancel').onclick = () => { state.pfEdit = null; state.tab = 'invest'; window.scrollTo(0, 0); render(); };
  $('pf-save').onclick = async () => {
    read();
    const v = { epf: n(f.epf), eps: n(f.eps), epfInvested: n(f.inv), ppfInvested: n(f.ppfInv), asOf: f.asOf, ppf: n(f.ppf), ppfDate: f.ppfDate, wage: n(f.wage), yourRate: n(f.you), employerRate: n(f.er) };
    for (const [k, label] of [['epf', 'EPF balance'], ['eps', 'EPS balance'], ['ppf', 'PPF balance'], ['wage', 'PF wage']])
      if (v[k] == null || !(v[k] >= 0) || Number.isNaN(v[k])) { toast(`Enter the ${label}`); return; }
    if (!(v.yourRate > 0 && v.yourRate <= 50) || !(v.employerRate >= 0 && v.employerRate <= 50)) { toast('PF % should be between 0 and 50'); return; }
    if (!/^\d{4}-\d{2}-\d{2}$/.test(v.asOf)) { toast('Pick the passbook date'); return; }
    v.yourRate = Math.round(v.yourRate * 100) / 10000; v.employerRate = Math.round(v.employerRate * 100) / 10000;
    if (!/^\d{4}-\d{2}-\d{2}$/.test(v.ppfDate || '')) delete v.ppfDate;
    if (v.epfInvested == null || !(v.epfInvested >= 0)) delete v.epfInvested;
    if (v.ppfInvested == null || !(v.ppfInvested >= 0)) delete v.ppfInvested;
    const saved = { id: 'b' + Date.now().toString(36), ...v, values: v, savedAt: new Date().toISOString() };
    const btn = $('pf-save'); btn.disabled = true; btn.textContent = 'Saving…';
    try {
      await GH.putJson('settings/balances.json', saved, 'PF and PPF balances from the app');
      state.balSaved = saved; LS.set('balSaved', saved); state.pfEdit = null; state.tab = 'invest';
      toast('Saved. Excel updates Savings Schemes next time it opens'); window.scrollTo(0, 0); render();
    } catch (err) { toast(err.message || 'Couldn’t reach GitHub – try again'); btn.disabled = false; btn.textContent = 'Save PF and PPF'; }
  };
}

/* Add buy / sell */
function newTrade() { return { side: 'Buy', kind: 'MF', name: '', code: '', type: 'Equity MF', units: '', price: '', amount: '', platform: 'Groww', date: isoToday(), note: '', results: [] }; }
function viewTrade() {
  const t = state.trade || (state.trade = newTrade());
  const mine = invHoldings();
  return `${state.tradeFromAdd && !t.editId && !t.replaceRow ? `<div class="seg seg5" id="tr-addtype" style="margin-bottom:12px">${['Expenses', 'Income', 'Savings', 'Transfer'].map(x => `<button data-t="${x}">${x === 'Expenses' ? 'Spent' : x}</button>`).join('')}<button class="on">Buy / sell</button></div>` : ''}<section class="card">
    <div class="seg" id="tr-side">${['Buy', 'Sell'].map(s => `<button data-v="${s}" class="${t.side === s ? 'on' : ''}">${s}</button>`).join('')}</div>
    <div class="seg" id="tr-kind" style="margin-top:8px">${[['MF', 'Mutual fund'], ['Stock', 'Stock / ETF']].map(([k, l]) => `<button data-v="${k}" class="${t.kind === k ? 'on' : ''}">${l}</button>`).join('')}</div>
    ${(() => { const isMf = h => /^\d+$/.test(h.code || '') || /MF|fund|ELSS/i.test(h.type || ''), list = mine.map((h, i) => ({ h, i })).filter(x => x.h.units > 1e-6 && isMf(x.h) === (t.kind === 'MF'));
      return list.length ? `<label class="f" for="tr-mine">Pick from your ${t.kind === 'MF' ? 'funds' : 'stocks'} (${list.length})</label><select class="inp" id="tr-mine"><option value="">– or type a new one below –</option>${list.map(x => `<option value="${x.i}" ${t.name === x.h.name ? 'selected' : ''}>${esc(x.h.name)}</option>`).join('')}</select>` : ''; })()}
    <label class="f" for="tr-name">${t.kind === 'MF' ? 'Fund name' : 'Stock name'}</label>
    <input class="inp" id="tr-name" autocomplete="off" placeholder="${t.kind === 'MF' ? 'Type 3+ letters to search, e.g. Parag Parikh' : 'Type the company name or symbol, e.g. Infosys'}" value="${esc(t.name)}">
    <div id="tr-results" class="group" ${t.results.length ? '' : 'hidden'}>${t.results.map((r, i) => resultRow(r, i)).join('')}</div>
    <label class="f" for="tr-code">Price code</label>
    <input class="inp" id="tr-code" autocapitalize="characters" autocorrect="off" spellcheck="false" placeholder="${t.kind === 'MF' ? 'AMFI code – filled in when you pick a fund' : 'Filled in when you pick – NSE symbol or BSE:code'}" value="${esc(t.code)}">
    ${t.side === 'Buy' && t.kind !== 'MF' ? `<label class="tick"><input type="checkbox" id="tr-bonus" ${t.bonus ? 'checked' : ''}> Bonus or split shares – no money paid</label>` : ''}
    ${t.bonus && t.side === 'Buy' ? `<label class="f" for="tr-units">Extra shares you received</label><input class="inp num" id="tr-units" inputmode="decimal" placeholder="e.g. 12 for a 1:1 bonus on 12 shares" value="${esc(t.units)}">
      <p class="small muted" style="margin:6px 0 0">Added at ₹0, so your total cost stays the same and the average cost per share goes down – exactly what a bonus or split does. For a split, enter only the new shares (e.g. 1:5 split on 10 shares → 40).</p>
      <input type="hidden" id="tr-price" value=""><input type="hidden" id="tr-amt" value="0">`
    : `<div class="row2">
      <div><label class="f" for="tr-units">Units</label><input class="inp num" id="tr-units" inputmode="decimal" placeholder="0" value="${esc(t.units)}"></div>
      <div><label class="f" for="tr-price">Price per unit (₹)</label><input class="inp num" id="tr-price" inputmode="decimal" placeholder="NAV / price" value="${esc(t.price)}"></div>
    </div>
    <label class="f" for="tr-amt">Amount (₹)</label>
    <input class="inp amount num" id="tr-amt" inputmode="decimal" placeholder="0" value="${esc(t.amount)}">`}
    <div class="row2">
      <div><label class="f" for="tr-type">Type</label><select class="inp" id="tr-type">${INV_TYPES.map(x => `<option ${x === t.type ? 'selected' : ''}>${esc(x)}</option>`).join('')}</select></div>
      <div><label class="f" for="tr-plat">Platform</label><select class="inp" id="tr-plat">${INV_PLATFORMS.map(x => `<option ${x === t.platform ? 'selected' : ''}>${esc(x)}</option>`).join('')}</select></div>
    </div>
    <label class="f" for="tr-date">Date</label>
    <input class="inp" id="tr-date" type="date" value="${esc(t.date)}" max="${isoToday()}">
    <label class="f" for="tr-note">Note</label>
    <input class="inp" id="tr-note" maxlength="80" placeholder="e.g. Monthly SIP" value="${esc(t.note)}">
    <button class="primary" id="tr-save">${t.editId || t.replaceRow ? 'Save changes' : `Save ${t.side === 'Buy' ? 'buy' : 'sell'}`}</button>
    <p class="note">Amount is what you paid (buy) or got back (sell). Each one is added as a new row in Excel’s buy/sell log on Stocks &amp; MF the next time the workbook opens.</p>
  </section>`;
}

/* NSE + BSE company list (stocks.json, saved weekly by the GitHub price check) */
let _stocks = null;
async function stockList() {
  if (_stocks) return _stocks;
  const c = LS.get('stocks', null);
  if (c && c.list && Date.now() - (c.at || 0) < 7 * DAY) return (_stocks = c.list);
  try { const r = await GH.call('GET', 'stocks.json', { raw: true }); if (r.ok) { const j = await r.json(); _stocks = j.list || []; LS.set('stocks', { at: Date.now(), list: _stocks }); return _stocks; } } catch (e) { /* offline */ }
  return (_stocks = c && c.list ? c.list : []);
}
function searchStocks(list, q) {
  const Q = q.toUpperCase().replace(/\s+/g, ' '), words = Q.split(' ').filter(Boolean);
  const scored = [];
  for (const [code, name, ex, id] of list) {
    const N = String(name).toUpperCase(), sym = ex === 'BSE' ? String(id || '').toUpperCase() : code;
    let sc = 0;
    if (sym === Q || code === Q || code === 'BSE:' + Q) sc = 100; else if (sym.startsWith(Q)) sc = 80; else if (N.startsWith(Q)) sc = 70;
    else if (words.every(w => N.includes(w) || sym.includes(w))) sc = 40; else continue;
    if (ex === 'NSE') sc += 5;                                         // same company on both: NSE first
    scored.push({ sc, schemeName: name, schemeCode: code, ex, sym });
  }
  return scored.sort((a, b) => b.sc - a.sc || a.schemeName.length - b.schemeName.length).slice(0, 10);
}
function resultRow(x, i) {
  const sub = x.ex ? `${x.ex} · ${x.ex === 'BSE' ? esc(x.schemeCode.slice(4)) + (x.sym ? ` (${esc(x.sym)})` : '') : esc(x.schemeCode)}` : `Code ${esc(x.schemeCode)}`;
  return `<button class="navrow" data-r="${i}"><span class="nt">${esc(x.schemeName)}<br><span class="small muted">${sub}</span></span></button>`;
}
function bindTrade() {
  document.querySelectorAll('#tr-addtype button[data-t]').forEach(b => b.onclick = () => { if (state.add) { state.add.type = b.dataset.t; state.add.category = ''; } state.tradeFromAdd = false; state.tab = 'add'; window.scrollTo(0, 0); render(); });
  const t = state.trade, $ = id => document.getElementById(id);
  const bx = $('tr-bonus'); if (bx) bx.onchange = () => { read(); t.bonus = bx.checked; if (t.bonus) { t.amount = '0'; t.price = ''; if (!t.note) t.note = 'Bonus / split'; } else if (t.amount === '0') t.amount = ''; render(); };
  const read = () => { t.name = $('tr-name').value; t.code = $('tr-code').value.trim().toUpperCase(); t.units = $('tr-units').value; t.price = $('tr-price').value;
    t.amount = $('tr-amt').value; t.type = $('tr-type').value; t.platform = $('tr-plat').value; t.date = $('tr-date').value; t.note = $('tr-note').value; };
  const n = v => Number(String(v).replace(/[,₹\s]/g, ''));
  document.querySelectorAll('#tr-side button').forEach(b => b.onclick = () => { read(); t.side = b.dataset.v; render(); });
  document.querySelectorAll('#tr-kind button').forEach(b => b.onclick = () => { read(); t.kind = b.dataset.v; t.type = t.kind === 'MF' ? 'Equity MF' : 'Stock'; t.results = []; render(); });
  const mine = invHoldings();
  const pickSel = $('tr-mine'); if (pickSel) pickSel.onchange = () => {
    if (pickSel.value === '') return;
    read(); const h = mine[Number(pickSel.value)];
    Object.assign(t, { name: h.name, code: h.code, type: h.type || t.type, platform: INV_PLATFORMS.includes(h.platform) ? h.platform : t.platform, results: [] });
    t.kind = /^\d+$/.test(h.code) || /MF|fund|ELSS/i.test(h.type) ? 'MF' : 'Stock';
    const p = priceOf(h.code); if (p && !t.price) t.price = String(p.price);
    render();
  };
  // units × price = amount
  $('tr-units').oninput = $('tr-price').oninput = () => { const u = n($('tr-units').value), p = n($('tr-price').value); if (u > 0 && p > 0) $('tr-amt').value = (Math.round(u * p * 100) / 100).toString(); };
  $('tr-amt').oninput = () => { const u = n($('tr-units').value), a = n($('tr-amt').value); if (u > 0 && a > 0) $('tr-price').value = (Math.round(a / u * 10000) / 10000).toString(); };
  // fund search (public mutual fund list)
  let timer;
  $('tr-name').oninput = () => {
    if (t.kind !== 'MF') {                                              // stocks: NSE + BSE list saved by the daily GitHub check
      const q = $('tr-name').value.trim(); if (q.length < 2) { $('tr-results').hidden = true; return; }
      stockList().then(list => { t.results = searchStocks(list, q); const box = $('tr-results'); if (!box) return;
        box.innerHTML = t.results.map((x, i) => resultRow(x, i)).join('') || '<p class="small muted" style="padding:8px 0">No match – type the NSE symbol or BSE:code in Price code.</p>'; box.hidden = false; bindResults(); });
      return;
    }
    clearTimeout(timer); const q = $('tr-name').value.trim();
    if (q.length < 3) { $('tr-results').hidden = true; return; }
    timer = setTimeout(async () => {
      try {
        const r = await fetch('https://api.mfapi.in/mf/search?q=' + encodeURIComponent(q));
        const arr = (await r.json()) || [];
        t.results = arr.filter(x => /direct/i.test(x.schemeName) === /direct/i.test(q) || !/direct|regular/i.test(q)).slice(0, 8);
        if (!t.results.length) t.results = arr.slice(0, 8);
        const box = $('tr-results'); if (!box) return;
        box.innerHTML = t.results.map((x, i) => resultRow(x, i)).join('');
        box.hidden = !t.results.length; bindResults();
      } catch (e) { /* offline or search unavailable: type the code yourself */ }
    }, 350);
  };
  const bindResults = () => document.querySelectorAll('#tr-results [data-r]').forEach(b => b.onclick = () => {
    read(); const x = t.results[Number(b.dataset.r)]; t.name = x.schemeName; t.code = String(x.schemeCode); t.results = [];
    if (x.ex) { t.type = /\bETF\b|BEES/i.test(x.schemeName + ' ' + x.schemeCode) ? 'ETF' : 'Stock'; const p = priceOf(t.code); if (p && !t.price) t.price = String(p.price); render(); return; }
    if (/elss|tax saver/i.test(x.schemeName)) t.type = 'ELSS (tax saver)'; else if (/index|nifty|sensex/i.test(x.schemeName)) t.type = 'Index fund';
    else if (/small|mid ?cap/i.test(x.schemeName)) t.type = 'Small / Mid cap MF'; else if (/hybrid|balanced/i.test(x.schemeName)) t.type = 'Hybrid MF';
    else if (/debt|liquid|gilt|bond/i.test(x.schemeName)) t.type = 'Debt MF';
    render();
  });
  bindResults();
  $('tr-save').onclick = async () => {
    read();
    const units = n(t.units), amount = n(t.amount);
    if (!t.name.trim()) { toast('Enter the fund or stock name'); $('tr-name').focus(); return; }
    if (!(units > 0)) { toast('Enter the units'); $('tr-units').focus(); return; }
    if (!(amount > 0) && !(t.bonus && t.side === 'Buy')) { toast('Enter the amount'); $('tr-amt').focus(); return; }
    if (t.bonus && t.side === 'Buy' && !invHoldings().some(x => x.name.toLowerCase() === t.name.trim().toLowerCase())) { toast('Pick the stock you already hold'); return; }
    if (!/^\d{4}-\d{2}-\d{2}$/.test(t.date)) { toast('Pick a date'); return; }
    if (t.side === 'Sell') {
      const h = invHoldings().find(x => x.name.toLowerCase() === t.name.trim().toLowerCase());
      if (h && t.editId) { const old = state.trades.find(x => x.id === t.editId); if (old && old.entry.side === 'Sell') h.units += old.entry.units; }
      if (h && t.replaceRow && t.replaceRow.side === 'Sell' && t.replaceRow.name.toLowerCase() === h.name.toLowerCase()) h.units += t.replaceRow.units;
      if (!h) { toast('Sell: pick one of your holdings'); return; }
      if (units > h.units + 1e-6) { toast(`You have ${fUnits(h.units)} units – can’t sell more`); return; }
    }
    const now = new Date(), stamp = now.toISOString().replace(/[-:]/g, '').slice(0, 15);
    const entry = { id: t.editId || `${stamp}-${Math.random().toString(36).slice(2, 7)}`, date: t.date, side: t.side, name: t.name.trim().slice(0, 120),
      code: t.code.slice(0, 20), type: t.type, units: Math.round(units * 10000) / 10000, amount: Math.round(amount * 100) / 100,
      platform: t.platform, note: t.note.trim().slice(0, 80), createdAt: t.createdAt || now.toISOString() };
    const btn = $('tr-save'); btn.disabled = true; btn.textContent = 'Saving…';
    try {
      await GH.putJson(`trades/${entry.id}.json`, entry, `${entry.side} ${entry.name}`);
      state.trades = [{ id: entry.id, entry }, ...state.trades.filter(x => x.id !== entry.id)]; LS.set('trades', state.trades);
      if (t.replaceRow) {                                   // edited an Excel row: remove the old one
        const d = { id: uid('d'), ...t.replaceRow, createdAt: new Date().toISOString() };
        await GH.putJson(`tradedel/${d.id}.json`, d, `Replace row ${d.row} ${d.name}`); state.tradeDels.push({ id: d.id, entry: d }); LS.set('tradeDels', state.tradeDels);
        state.trade = null; state.tab = 'invest'; toast('Changes saved – Excel updates the row next time it opens'); window.scrollTo(0, 0); render(); return;
      }
      if (t.editId) toast('Changes saved'); else toastUndo(`${entry.side} saved`, async () => { await GH.remove(`trades/${entry.id}.json`, 'Undo'); state.trades = state.trades.filter(x => x.id !== entry.id); LS.set('trades', state.trades); });
      state.trade = null; state.tab = 'invest'; window.scrollTo(0, 0); render();
    } catch (e) {
      toast(e instanceof AppError ? e.message : 'Couldn’t reach GitHub – try again when you’re online');
      btn.disabled = false; btn.textContent = `Save ${t.side === 'Buy' ? 'buy' : 'sell'}`;
    }
  };
}
async function deleteLogRows(rows) {
  let ok = 0;
  for (const r of rows) {
    const entry = { id: uid('d'), row: r.row, date: String(r.date).slice(0, 10), name: r.name, units: Number(r.units) || 0, amount: Number(r.amount) || 0, side: r.side, createdAt: new Date().toISOString() };
    try { await GH.putJson(`tradedel/${entry.id}.json`, entry, `Delete row ${r.row} ${r.name}`); state.tradeDels.push({ id: entry.id, entry }); ok++; }
    catch (e) { toast(e.message || 'Couldn’t reach GitHub'); break; }
  }
  LS.set('tradeDels', state.tradeDels);
  if (ok) toast(`${ok} row${ok === 1 ? '' : 's'} will be deleted when Excel next opens`);
  render();
}
function bindInvest() {
  const logRows = () => tradeLog().filter(r => !r.pending);
  document.querySelectorAll('[data-log-del]').forEach(b => b.onclick = () => { if (!confirmInline(b)) { b.textContent = 'Tap again to delete'; return; } const r = logRows().find(x => String(x.row) === b.dataset.logDel); if (r) deleteLogRows([r]); });
  document.querySelectorAll('[data-log-undo]').forEach(b => b.onclick = async () => {
    const d = state.tradeDels.find(x => String(x.entry.row) === b.dataset.logUndo); if (!d) return;
    try { await GH.remove(`tradedel/${d.id}.json`, 'Undo delete'); state.tradeDels = state.tradeDels.filter(x => x !== d); LS.set('tradeDels', state.tradeDels); render(); } catch (e) { toast(e.message || 'Couldn’t reach GitHub'); }
  });
  const de = document.getElementById('log-del-empty'); if (de) de.onclick = () => { if (!confirmInline(de)) { de.textContent = 'Tap again to delete the empty rows'; return; } deleteLogRows(logRows().filter(r => r.empty && !r.deleting)); };
  document.querySelectorAll('[data-newtrade]').forEach(b => b.onclick = () => { state.trade = newTrade(); state.tradeFromAdd = false; state.tab = 'trade'; window.scrollTo(0, 0); render(); });
  document.querySelectorAll('[data-trade-edit]').forEach(b => b.onclick = () => editTrade(b.dataset.tradeEdit));
  document.querySelectorAll('[data-log-edit]').forEach(b => b.onclick = () => { const r = tradeLog().find(x => !x.pending && String(x.row) === b.dataset.logEdit); if (r) editLogRow(r); });
  { const lm = document.getElementById('log-more'); if (lm) lm.onclick = () => { state.logAll = !state.logAll; render(); }; }
  document.querySelectorAll('[data-hcode]').forEach(b => b.onclick = () => { const h = invHoldings().find(x => x.name === b.dataset.hcode); if (!h) return;
    const mf = /^\d+$/.test(h.code || '') || /MF|fund|ELSS|index/i.test(h.type || '');
    state.pcode = { name: h.name, kind: mf ? 'MF' : 'Stock', q: h.name.replace(/\s*-?\s*direct.*$/i, '').replace(/\s*\(.*?\)/g, '').trim(), results: [], busy: false };
    state.tab = 'pcode'; window.scrollTo(0, 0); render(); searchPcode(); });
  document.querySelectorAll('[data-trade-del]').forEach(b => b.onclick = async () => {
    const id = b.dataset.tradeDel; b.disabled = true;
    try {
      await GH.remove(`trades/${id}.json`, `Removed ${id}`);
      state.trades = state.trades.filter(t => t.id !== id); LS.set('trades', state.trades); toast('Removed'); render();
    } catch (e) { toast(e.message || 'Couldn’t reach GitHub'); b.disabled = false; }
  });
}
async function refreshTrades() {
  const r = await GH.call('GET', 'trades');
  if (r.status === 404) { state.trades = []; LS.set('trades', []); return; }
  if (!r.ok) return;
  const files = (await r.json()).filter(f => f.type === 'file' && /\.json$/.test(f.name));
  const known = Object.fromEntries(state.trades.map(t => [t.id, t])), out = [];
  for (const f of files) {
    const id = f.name.replace(/\.json$/, '');
    let t = known[id];
    if (!t) { try { t = { id, entry: await GH.getEntry(f.path) }; } catch (e) { continue; } }
    out.push(t);
  }
  out.sort((a, b) => String(b.entry.createdAt || '').localeCompare(String(a.entry.createdAt || '')));
  state.trades = out; LS.set('trades', out);
}

/* ======================================================================
   SIPs, bills & subscriptions, goals (app-owned files in the data repo: app/*.json)
   ====================================================================== */
const DOCS = { efplan: 'app/efplan.json', payees: 'app/payees.json', sips: 'app/sips.json', bills: 'app/bills.json', goals: 'app/goals.json', profile: 'app/profile.json', coaching: 'app/coaching.json', shared: 'app/shared.json', family: 'app/family.json' };
async function loadDocs() {
  await Promise.all(Object.keys(DOCS).map(async k => {
    try { const r = await GH.call('GET', DOCS[k], { raw: true }); if (r.ok) { const j = await r.json(); if (Array.isArray(j) || (j && typeof j === 'object')) state.docs[k] = j; } else if (r.status === 404 && state.docs[k] == null) state.docs[k] = /profile|coaching|family|emergency|advtax|payees|efplan/.test(k) ? {} : []; }
    catch (e) { /* keep the copy on this phone */ }
  }));
  LS.set('docs', state.docs);
}
const _saveQ = {};
/* saves of the same file run one after another (quick taps can't clash); a save that's still waiting is skipped when a newer one follows – the newest state is what gets saved */
function saveDoc(k, msg) {
  LS.set('docs', state.docs);
  const q = _saveQ[k] || (_saveQ[k] = { run: Promise.resolve(), n: 0 }), my = ++q.n;
  q.run = q.run.catch(() => {}).then(async () => { if (my !== q.n) return; await GH.putJson(DOCS[k], state.docs[k], msg || `Update ${k}`); });
  return q.run;
}
function uid(p) { return p + Date.now().toString(36) + Math.random().toString(36).slice(2, 5); }
const DAY = 864e5;
function dayOnly(d) { return new Date(d.getFullYear(), d.getMonth(), d.getDate()); }
function dueIn(y, m, day) { const last = new Date(y, m + 1, 0).getDate(); return new Date(y, m, Math.min(Math.max(1, day), last)); }
function bankEnd() { const r = tbl('AppRecent'); return r.length ? pDate(r[0].Date) : null; }
/* Finds the bank transaction that paid an item: same amount (±tolerance), in the date window, keyword in the details */
function findPayment(item, from, to, types, tol, used) {
  const kw = String(item.keyword || '').trim().toLowerCase(), amt = Number(item.amount) || 0, f0 = +from, t0 = +to;
  return tbl('AppRecent').find(t => {
    if (used && used.has(t)) return false;
    if (t.__ts === undefined) { const d = pDate(t.Date); t.__ts = d ? +d : null; }      // the date is read once per row, not once per bill
    if (t.__ts == null || t.__ts < f0 || t.__ts > t0) return false;
    if (!types.includes(t.Type)) return false;
    if (amt > 0 && Math.abs(spendAmt(t) - amt) > Math.max(2, amt * tol)) return false;
    if (!(amt > 0) && !kw) return false;
    return !kw || `${t.Details} ${t.Category}`.toLowerCase().includes(kw);
  }) || null;
}
/* Status of one SIP or bill for the period that contains its next/current due date */
function itemStatus(item, kind) {
  const today = dayOnly(new Date()), end = bankEnd(), used = state._used || (state._used = new Set());
  let due;
  if (item.fromExcel === 'Yearly Calendar' && !(Number(item.amount) > 0 && item.keyword)) {      // reminder-only: next date on or after today
    const m = (Number(item.month) || 1) - 1; let d = dueIn(today.getFullYear(), m, Number(item.day) || 1); if (d < today) d = dueIn(today.getFullYear() + 1, m, Number(item.day) || 1);
    const days = Math.round((d - today) / DAY);
    return { s: 'due', due: d, txt: days === 0 ? 'Due today' : days === 1 ? 'Due tomorrow' : `Due ${fDay(d)} · ${days} days`, cls: days <= 30 ? 'warn' : 'muted' };
  }
  if (kind === 'bills' && item.every === 'Yearly') {
    const m = (Number(item.month) || 1) - 1;
    due = dueIn(today.getFullYear(), m, Number(item.day) || 1);
    if (due < new Date(today - 20 * DAY)) due = dueIn(today.getFullYear() + 1, m, Number(item.day) || 1);
  } else due = dueIn(today.getFullYear(), today.getMonth(), Number(item.day) || 1);
  const yearly = kind === 'bills' && item.every === 'Yearly';
  const from = yearly ? new Date(due - 20 * DAY) : new Date(due.getFullYear(), due.getMonth(), 1);
  const to = yearly ? new Date(+due + 20 * DAY) : new Date(due.getFullYear(), due.getMonth() + 1, 0);
  const types = kind === 'sips' ? ['Savings', 'Expenses', 'Transfer'] : ['Expenses', 'Savings', 'Transfer'];
  const hit = findPayment(item, from, to, types, kind === 'sips' ? 0.01 : 0.1, used);
  if (hit) { used.add(hit); return { s: 'paid', due, txt: `Paid ${fDay(pDate(hit.Date)).replace(/ \d{4}$/, '')}`, cls: 'good' }; }
  const days = Math.round((due - today) / DAY);
  if (days > 0) return { s: 'due', due, txt: days === 1 ? 'Due tomorrow' : `Due in ${days} days`, cls: days <= 3 ? 'warn' : 'muted' };
  if (days === 0) return { s: 'due', due, txt: 'Due today', cls: 'warn' };
  if (!end || end < due) return { s: 'wait', due, txt: `Due ${fDay(due).replace(/ \d{4}$/, '')} – bank data not synced yet`, cls: 'muted' };
  return { s: 'missed', due, txt: `Not found in bank data (due ${fDay(due).replace(/ \d{4}$/, '')})`, cls: 'bad' };
}
function statuses(kind) { state._used = new Set(); return [...(state.docs[kind] || []), ...(kind === 'bills' ? excelBills() : [])].map(it => ({ it, st: itemStatus(it, kind) })); }

const DOC_FIELDS = {
  sips: [['name', 'Fund name', 'text', 'e.g. Parag Parikh Flexi Cap'], ['amount', 'Amount each month (₹)', 'num'], ['day', 'Day of the month it runs', 'num', '1–28'],
    ['keyword', 'Text in the bank details', 'text', 'e.g. GROWW, ICCL or YESB00709 – leave empty to match by amount'], ['account', 'Paid from', 'acct'],
    ['newAmount', 'New amount (₹) – if it changes soon', 'num'], ['newFrom', 'New amount starts (month)', 'month'], ['stepPct', 'Step-up (% each time) – leave empty for none', 'num', 'e.g. 15'], ['stepEvery', 'Months between step-ups', 'num', '6 or 12'], ['stepNext', 'Next step-up month', 'month'], ['stepMax', 'Stop raising at (₹ a month)', 'num', 'e.g. 25000']],
  bills: [['name', 'Name', 'text', 'e.g. Rent, Netflix, LIC, HDFC credit card'], ['amount', 'Amount (₹) – leave empty if it changes, like a card bill', 'num'], ['every', 'How often', 'sel', ['Monthly', 'Yearly']],
    ['day', 'Due day of the month', 'num', '1–31'], ['month', 'Due month (yearly bills)', 'selm'], ['keyword', 'Text in the bank details', 'text', 'e.g. NETFLIX, LIC, CRED, rent payee name'], ['account', 'Paid from', 'acct']],
  goals: [['name', 'Goal', 'text', 'e.g. Emergency fund, Car, Trip'], ['target', 'Target amount (₹)', 'num'], ['date', 'Target date', 'month'],
    ['saved', 'Saved so far, outside the investments below (₹)', 'num'], ['links', 'Investments set aside for this goal', 'links'], ['monthly', 'Putting in each month (₹)', 'num'], ['from', 'Start putting money in (month)', 'month'], ['ret', 'Expected return (% a year)', 'num', 'e.g. 7 for FD/debt, 12 for equity']],
};
const DOC_NAME = { sips: 'SIP', bills: 'bill', goals: 'goal' };
function viewDocForm(kind) {
  const e = state.docEdit, it = e.item;
  const fld = ([k, label, type, hint]) => {
    const v = it[k] ?? '';
    if (type === 'sel') return `<label class="f">${label}</label><div class="seg" data-sel="${k}">${hint.map(o => `<button data-v="${o}" class="${v === o ? 'on' : ''}">${o}</button>`).join('')}</div>`;
    if (type === 'acct') { const ac = bankAccounts().map(a => a.name); return ac.length ? `<label class="f" for="df-${k}">${label}</label><select class="inp" id="df-${k}"><option value="">Not set</option>${ac.map(a => `<option ${v === a ? 'selected' : ''}>${esc(a)}</option>`).join('')}</select>` : ''; }
    if (type === 'links') { const opts = linkOptions(), on = new Set(it.links || []); return opts.length ? `<label class="f">${label}</label><div class="group" style="padding:4px 14px">${opts.map(o => `<label class="tick"><input type="checkbox" data-link="${esc(o)}" ${on.has(o) ? 'checked' : ''}> ${esc(o)}</label>`).join('')}</div>` : ''; }
    if (type === 'date') return `<label class="f" for="df-${k}">${label}</label><input class="inp" id="df-${k}" type="date" value="${esc(v)}">`;
    if (type === 'selm') return it.every === 'Yearly' ? `<label class="f" for="df-${k}">${label}</label><select class="inp" id="df-${k}">${MONF.map((m, i) => `<option value="${i + 1}" ${Number(v) === i + 1 ? 'selected' : ''}>${m}</option>`).join('')}</select>` : '';
    return `<label class="f" for="df-${k}">${label}</label><input class="inp ${type === 'num' ? 'num' : ''}" id="df-${k}" ${type === 'num' ? 'inputmode="decimal"' : ''} ${type === 'month' ? 'type="month"' : ''} value="${esc(v)}" placeholder="${esc(hint || '')}">`;
  };
  return `<section class="card"><h2 style="margin-top:0">${e.isNew ? 'Add' : 'Edit'} ${DOC_NAME[kind]}</h2>
    ${DOC_FIELDS[kind].map(fld).join('')}
    <button class="primary" id="df-save">Save</button>
    ${e.isNew ? '' : `<button class="secondary" id="df-del" style="color:var(--bad)">Delete</button>`}
    <button class="secondary" id="df-cancel">Cancel</button></section>`;
}
function bindDocForm(kind) {
  const e = state.docEdit, it = e.item, $ = id => document.getElementById(id);
  const read = () => { DOC_FIELDS[kind].forEach(([k, , type]) => { const el = $('df-' + k); if (el) it[k] = type === 'num' ? el.value.replace(/[,₹\s%]/g, '') : el.value.trim(); });
    if (DOC_FIELDS[kind].some(f => f[2] === 'links')) it.links = [...document.querySelectorAll('[data-link]')].filter(i => i.checked).map(i => i.dataset.link); };
  document.querySelectorAll('[data-sel] button').forEach(b => b.onclick = () => { read(); it[b.parentElement.dataset.sel] = b.dataset.v; render(); });
  $('df-cancel').onclick = () => { state.docEdit = null; render(); };
  const save = async (list, msg) => {
    const old = state.docs[kind]; state.docs[kind] = list;
    try { await saveDoc(kind, msg); state.docEdit = null; toastUndo(/^Delete/.test(msg) ? 'Deleted' : 'Saved', async () => { state.docs[kind] = old; await saveDoc(kind, 'Undo'); }); }
    catch (err) { state.docs[kind] = old; toast(err.message || 'Couldn’t reach GitHub – try again'); }
    render();
  };
  if ($('df-del')) $('df-del').onclick = () => { if (!confirmInline($('df-del'))) return; save(state.docs[kind].filter(x => x.id !== it.id), `Delete ${DOC_NAME[kind]} ${it.name}`); };
  $('df-save').onclick = () => {
    read();
    if (!it.name) { toast('Enter a name'); return; }
    for (const [k, label, type] of DOC_FIELDS[kind]) if (type === 'num' && it[k] !== '' && !(Number(it[k]) >= 0)) { toast(`Check ${label.toLowerCase()}`); return; }
    if (kind === 'sips' && !(Number(it.amount) > 0)) { toast('Enter the amount'); return; }
    if (kind === 'bills' && !(Number(it.amount) > 0) && !String(it.keyword || '').trim()) { toast('Enter the amount, or the bank text if the amount changes'); return; }
    if ((kind === 'sips' || kind === 'bills') && !(Number(it.day) >= 1 && Number(it.day) <= 31)) { toast('Enter the day (1–31)'); return; }
    if (kind === 'alerts' && !String(it.code || '').trim()) { toast('Enter the price code'); return; }
    if (kind === 'alerts') it.code = String(it.code).trim().toUpperCase();
    if (kind === 'goals' && !(Number(it.target) > 0)) { toast('Enter the target amount'); return; }
    if (kind === 'goals' && !/^\d{4}-\d{2}$/.test(it.date || '')) { toast('Pick the target date'); return; }
    const clean = { ...it }; DOC_FIELDS[kind].forEach(([k, , type]) => { if (type === 'num') clean[k] = clean[k] === '' ? null : Number(clean[k]); });
    if (kind === 'bills' && clean.every !== 'Yearly') delete clean.month;
    const list = e.isNew ? [...state.docs[kind], clean] : state.docs[kind].map(x => x.id === clean.id ? clean : x);
    save(list, `${e.isNew ? 'Add' : 'Update'} ${DOC_NAME[kind]} ${clean.name}`);
  };
}
function docAdd(kind, extra) { state.docEdit = { kind, isNew: true, item: { id: uid(kind[0]), ...(kind === 'bills' ? { every: 'Monthly' } : {}), ...(extra || {}) } }; render(); window.scrollTo(0, 0); }
function bindDocList(kind) {
  document.querySelectorAll('[data-doc-add]').forEach(b => b.onclick = () => docAdd(b.dataset.docAdd));
  document.querySelectorAll('[data-doc-edit]').forEach(b => b.onclick = () => {
    const [k, id] = b.dataset.docEdit.split(':'); const it = state.docs[k].find(x => x.id === id);
    if (it) { state.docEdit = { kind: k, isNew: false, item: { ...it } }; render(); window.scrollTo(0, 0); }
  });
}

/* SIPs */
function viewSips() {
  if (state.docEdit) return viewDocForm('sips');
  const list = statuses('sips'), tot = list.reduce((s, x) => s + (Number(x.it.amount) || 0), 0), paid = list.filter(x => x.st.s === 'paid').length;
  return `${viewLowBalance()}<section class="hero"><p class="hero-k" style="margin-top:0">SIPs each month</p><h2 class="hero-v num">${inr(tot)}</h2>
      <p class="hero-s" style="margin:0">${list.length ? `${paid} of ${list.length} paid this month` : 'Add your SIPs to track them'}${bankEnd() ? `. Bank data up to ${fDay(bankEnd())}` : ''}</p></section>
    <section class="sec box"><div class="sec-h"><h3>Your SIPs</h3><button data-doc-add="sips">＋ Add</button></div>
      ${list.length ? list.map(({ it, st }) => `<button class="kv rowbtn" data-doc-edit="sips:${esc(it.id)}"><span>${esc(it.name)}<br><span class="small ${st.cls}">${esc(st.txt)}</span>${it.stepPct || it.newAmount ? `<br><span class="small muted">↗ ${esc(sipStepNote(it))}</span>` : ''}</span><span class="num">${inr(it.amount)}<br><span class="small muted">on the ${ord(it.day)}</span></span></button>`).join('')
        : '<p class="small muted">Nothing yet. Tap ＋ Add for each SIP – you get a reminder the day before, and a warning if it doesn’t show up in your bank data.</p>'}
    </section>${state.sipPlanEdit ? '' : viewStepUp()}${viewSipPlan()}<p class="note">Paid / missed is checked against your bank transactions: same amount, in the month, with the text you gave. Reminders need notifications turned on (More → Notifications).</p>`;
}
function ord(d) { d = Number(d) || 0; const s = ['th', 'st', 'nd', 'rd'], v = d % 100; return d + (s[(v - 20) % 10] || s[v] || s[0]); }

/* Bills & subscriptions */
function viewBills() {
  if (state.docEdit) return viewDocForm('bills');
  const list = statuses('bills').sort((a, b) => (a.st.s === 'paid') - (b.st.s === 'paid') || a.st.due - b.st.due);
  const monthly = [...(state.docs.bills || []), ...excelBills()].reduce((s, b) => s + (Number(b.amount) || 0) / (b.every === 'Yearly' ? 12 : 1), 0);
  const next = list.find(x => x.st.s === 'due');
  return `${viewLowBalance()}<section class="hero"><p class="hero-k" style="margin-top:0">Bills and subscriptions</p><h2 class="hero-v num">${inr(monthly)}<span style="font-size:16px;font-weight:500"> a month</span></h2>
      <p class="hero-s" style="margin:0">${next ? `Next: ${esc(next.it.name)}${Number(next.it.amount) > 0 ? ' ' + inr(next.it.amount) : ''} – ${esc(next.st.txt.replace(/^Due /, 'due '))}` : list.length ? 'Nothing due right now' : 'Add rent, EMIs, LIC, phone, OTT…'}</p></section>
    <section class="sec box"><div class="sec-h"><h3>All bills</h3><button data-doc-add="bills">＋ Add</button></div>
      ${list.length ? list.map(({ it, st }) => `<button class="kv rowbtn" ${it.fromExcel ? `data-sheet-open="${esc(it.fromExcel)}"` : `data-doc-edit="bills:${esc(it.id)}"`}><span>${esc(it.name)}${it.fromExcel ? ` <span class="xl-tag">Excel</span>` : ''}<br><span class="small ${st.cls}">${esc(st.txt)}</span></span><span class="num">${Number(it.amount) > 0 ? inr(it.amount) : 'varies'}<br><span class="small muted">${it.every === 'Yearly' ? `yearly, ${MON[(Number(it.month) || 1) - 1]} ${Number(it.day)}` : `monthly, ${ord(it.day)}`}</span></span></button>`).join('')
        : '<p class="small muted">Nothing yet. You get a reminder the day before each bill is due.</p>'}
    </section><p class="note">Rows marked Excel come from your Yearly Calendar and LIC sheets – change them there. Add anything else here with ＋ Add.</p>`;
}

/* Goals with what-if */
function goalCalc(g, extra) {
  const r = (Number(g.ret) || 0) / 1200, saved = (Number(g.saved) || 0) + linkedValue(g), pm = (Number(g.monthly) || 0) + (extra || 0), target = Number(g.target) || 0;
  const [y, m] = String(g.date || '').split('-').map(Number), now = new Date();
  const months = Math.max(0, (y - now.getFullYear()) * 12 + (m - 1 - now.getMonth()));
  const [fy_, fm_] = String(g.from || '').split('-').map(Number), wait = fy_ ? Math.max(0, (fy_ - now.getFullYear()) * 12 + (fm_ - 1 - now.getMonth())) : 0;   // months before the monthly amount starts
  let fv = (n) => { const k = Math.max(0, n - wait); return r ? saved * Math.pow(1 + r, n) + pm * (Math.pow(1 + r, k) - 1) / r : saved + pm * k; };
  const steps = goalStepSips(g);
  if (steps.length && !extra) {                        // linked SIPs that step up: add them month by month
    const ser = [saved]; let bal = saved; const now0 = new Date();
    for (let k = 1; k <= 600; k++) { const d = new Date(now0.getFullYear(), now0.getMonth() + k, 1), ym = ymKey(d);
      bal = bal * (1 + r) + (k > wait ? steps.reduce((a, x) => a + sipAmtAt(x, ym), 0) : 0); ser.push(bal); }
    fv = n => ser[Math.max(0, Math.min(600, n))];
  }
  const atDate = fv(months);
  const mk = Math.max(0, months - wait), need = mk > 0 ? (r ? Math.max(0, (target - saved * Math.pow(1 + r, months)) * r / (Math.pow(1 + r, mk) - 1)) : Math.max(0, (target - saved) / mk)) : Math.max(0, target - saved);
  let reach = null;                                    // months until the target at this pace
  if (saved >= target) reach = 0; else if (pm > 0 || r > 0) { for (let k = 1; k <= 600; k++) if (fv(k) >= target) { reach = k; break; } }
  return { months, atDate, need, reach, pct: target ? Math.min(1, saved / target) : 0 };
}
function monthsLabel(k) { if (k == null) return 'never at this pace'; const d = new Date(); d.setMonth(d.getMonth() + k); return `${MON[d.getMonth()]} ${d.getFullYear()}`; }
function viewGoals() {
  if (state.docEdit) return viewDocForm('goals');
  const gs = state.docs.goals || [], extra = state.goalExtra || {}, xg = excelGoalTargets(), xn = excelGoalNotes();
  const xlBlock = false && xg.length ? `<section class="sec box"><div class="sec-h"><h3>Your targets</h3><span class="small">from Excel · Goals</span></div>
      ${xg.map(g => `<div class="brow"><div class="row"><span>${esc(g.name)}</span><span class="num small"><b>${esc(g.now)}</b> of ${esc(g.target)}</span></div><div class="meter thin ${g.pct >= 1 ? 'inc' : ''}"><i style="width:${(g.pct * 100).toFixed(1)}%"></i></div></div>`).join('')}
      ${xn.map(([a, b]) => `<p class="small muted" style="margin:8px 0 0">${esc(a)}: <b>${esc(b || '')}</b></p>`).join('')}
      <button class="linkbtn" data-sheet-open="Goals">Change targets in the sheet</button></section>` : '';
  return `${xlBlock}${gs.length ? '' : `<section class="hero"><p class="hero-k" style="margin-top:0">Goals</p><h2 class="hero-v" style="font-size:24px">Plan for what’s next</h2><p class="hero-s" style="margin:0">An emergency fund, a car, a trip – see how much to put in each month and when you’ll get there.</p></section>`}
    ${gs.map(g => { const c = goalCalc(g), x = extra[g.id] || 0, w = goalCalc(g, x), ok = c.atDate >= (Number(g.target) || 0);
      return `<section class="sec box"><div class="sec-h"><h3>${esc(g.name)}</h3><button data-doc-edit="goals:${esc(g.id)}">Edit</button></div>
        <div class="row"><span class="num"><b>${inr((Number(g.saved) || 0) + linkedValue(g))}</b> of ${inr(g.target)}</span><span class="small muted">${g.from ? `${inr(g.monthly || 0)}/mo from ${esc(fMon(pDate(g.from + '-01')))} · ` : ''}by ${esc(fMon(pDate(g.date + '-01')))}</span></div>
        <div class="meter" style="margin:8px 0"><i style="width:${(c.pct * 100).toFixed(1)}%"></i></div>
        ${goalPaceTag(g)}${goalRetTag(g)}${goalGlideTag(g)}${goalInflTag(g)}
        <p class="small ${ok ? 'good' : 'warn'}" style="margin:0">${ok ? `On track – about ${inr(c.atDate)} by then` : `Short by ${inr((Number(g.target) || 0) - c.atDate)} at ${inr(g.monthly || 0)} a month. Need ${inr(c.need)} a month`}</p>
        <label class="f" for="gx-${esc(g.id)}">What if I add more each month? <b class="num" id="gxv-${esc(g.id)}">+${inr(x)}</b></label>
        <input type="range" id="gx-${esc(g.id)}" data-gx="${esc(g.id)}" min="0" max="${Math.max(5000, Math.ceil((c.need || 10000) * 2 / 1000) * 1000)}" step="500" value="${x}">
        <p class="small muted" id="gxr-${esc(g.id)}" style="margin:4px 0 0">${goalWhatIf(g, x)}</p></section>`; }).join('')}
    <button class="primary" data-doc-add="goals">＋ Add a goal</button>
    ${viewEduCalc()}
    <p class="note">Goals are kept in your data repo (app/goals.json). Update “saved so far” whenever you check.</p>`;
}
function goalWhatIf(g, x) { const w = goalCalc(g, x), r = x ? goalNeedRet(g, x) : null; return `At ${inr((Number(g.monthly) || 0) + x)} a month you reach ${inr(g.target)} in ${esc(monthsLabel(w.reach))}` + (x ? (r != null ? ` – needs ${r ? r.toFixed(1) + '% a year' : 'no returns at all'}` : '') : ' – move the slider to try more'); }
function bindGoals() {
  document.querySelectorAll('[data-gx]').forEach(inp => inp.oninput = () => {
    const id = inp.dataset.gx, g = state.docs.goals.find(x => x.id === id), x = Number(inp.value);
    (state.goalExtra || (state.goalExtra = {}))[id] = x;
    document.getElementById('gxv-' + id).textContent = '+' + inr(x);
    document.getElementById('gxr-' + id).textContent = goalWhatIf(g, x);
  });
}

/* ======================================================================
   Edit pending phone entries
   ====================================================================== */
function editPending(id) {
  const p = state.pending.find(x => x.id === id); if (!p) return;
  const e = p.entry;
  state.add = { type: e.type, amount: String(e.amount), category: e.category, date: e.date, paidWith: e.paidWith || 'Cash', note: e.note || '', editId: id, createdAt: e.createdAt };
  state.tab = 'add'; window.scrollTo(0, 0); render();
}
/* Edit a row that's already in Excel: saves the changed buy/sell and asks Excel to delete the old row */
function editLogRow(r) {
  const h = invHoldings().find(x => x.name.toLowerCase() === String(r.name).toLowerCase()) || {};
  const units = Number(r.units) || 0, amount = Number(r.amount) || 0, code = h.code || '';
  state.trade = { side: r.side, kind: /^\d+$/.test(code) || /MF|fund|ELSS|index/i.test(h.type || '') ? 'MF' : 'Stock', name: r.name, code, type: h.type || 'Equity MF',
    units: String(units), price: units ? String(Math.round(amount / units * 10000) / 10000) : '', amount: String(amount), platform: h.platform || 'Groww',
    date: String(r.date).slice(0, 10), note: '', results: [], bonus: r.side === 'Buy' && !(amount > 0) && units > 0,
    replaceRow: { row: r.row, date: String(r.date).slice(0, 10), name: r.name, units, amount, side: r.side } };
  state.tab = 'trade'; window.scrollTo(0, 0); render();
}
function editTrade(id) {
  const t = state.trades.find(x => x.id === id); if (!t) return;
  const e = t.entry;
  state.trade = { side: e.side, kind: /^\d+$/.test(e.code || '') || /MF|fund|ELSS/i.test(e.type || '') ? 'MF' : 'Stock', name: e.name, code: e.code || '', type: e.type || 'Equity MF',
    units: String(e.units), price: String(Math.round(e.amount / e.units * 10000) / 10000), amount: String(e.amount), platform: e.platform || 'Groww', date: e.date, note: e.note || '', results: [], editId: id, createdAt: e.createdAt };
  state.tab = 'trade'; window.scrollTo(0, 0); render();
}
/* Quick add: the entries you add most often, newest first */
function quickPicks() {
  const seen = new Set(), out = [];
  const src = state.pending.map(p => p.entry).concat(allTx().filter(t => /app#/.test(t.Details || '')).map(t => ({ type: t.Type, category: t.Category, amount: spendAmt(t),
    note: fullDetails(t).replace(/\s*\((Cash|UPI|Card|Other)\)\s*$/, ''), paidWith: (String(t.Details).match(/\((Cash|UPI|Card|Other)\)/) || [])[1] || 'Cash' })));
  for (const e of src) {
    const key = `${e.type}|${e.category}|${String(e.note || '').toLowerCase()}`;
    if (seen.has(key) || !e.category) continue; seen.add(key); out.push(e);
    if (out.length >= 6) break;
  }
  return out;
}

/* ======================================================================
   Investments extras: value history chart, FDs, tax view
   ====================================================================== */
function lineChart(pts) {
  if (pts.length < 2) return `<p class="small muted">The chart fills in day by day after the price check runs (about 10 pm).</p>`;
  const W = 320, H = 130, P = 6, xs = pts.map((_, i) => P + i * (W - 2 * P) / (pts.length - 1));
  const vals = pts.flatMap(p => [p.v, p.i]), lo = Math.min(...vals) * 0.98, hi = Math.max(...vals) * 1.02 || 1;
  const y = v => H - P - (v - lo) / (hi - lo || 1) * (H - 2 * P);
  const path = k => pts.map((p, i) => `${i ? 'L' : 'M'}${xs[i].toFixed(1)},${y(p[k]).toFixed(1)}`).join('');
  return `<svg viewBox="0 0 ${W} ${H}" width="100%" role="img" aria-label="Portfolio value over time">
      <path d="${path('i')}" fill="none" stroke="var(--slate)" stroke-width="1.6" stroke-dasharray="4 4"/>
      <path d="${path('v')}" fill="none" stroke="var(--blue1)" stroke-width="2.2"/></svg>
    <div class="dlegend"><span><i style="background:var(--blue1)"></i>Value</span><span><i style="background:var(--slate)"></i>Invested</span>
      <span class="muted">${esc(fDay(pDate(pts[0].d)))} – ${esc(fDay(pDate(pts[pts.length - 1].d)))}</span></div>`;
}
function viewInvestChart() {
  const h = (state.history && state.history.points) || [];
  if (!h.length && !invHoldings().length) return '';
  return `<section class="sec box"><div class="sec-h"><h3>Funds and stocks over time</h3></div>${lineChart(h.slice(-180))}</section>`;
}
function fdRows() {
  const sh = sheetList().find(s => s.name === 'Savings Schemes'); if (!sh) return [];
  const out = []; let on = false, hdr = null;
  for (const r of sh.rows) {
    const c0 = String(r.c[0] || '');
    if (/Fixed deposits \(bank/.test(c0)) { on = true; hdr = r.c; continue; }
    if (on && /^Total/.test(c0)) break;
    if (on && c0) { const o = {}; hdr.forEach((h, i) => { o[h] = r.c[i]; }); o.name = c0; out.push(o); }
  }
  return out;
}
function viewInvestFds() {
  const fds = fdRows().filter(f => f.Status === 'Active'); if (!fds.length) return '';
  return `<section class="sec box"><div class="sec-h"><h3>Fixed deposits</h3></div>
    ${fds.map(f => `<div class="kv"><span>${esc(f.name)}<br><span class="small ${Number(String(f['Days left']).replace(/,/g, '')) <= 30 ? 'warn' : 'muted'}">Matures ${esc(f['Maturity date'] || '')} · ${esc(f['Days left'] || '')} days left</span></span>
      <span class="num" style="text-align:right">${esc(f['Value now'] || '')}<br><span class="small muted">at maturity ${esc(f['Maturity value'] || '')}</span></span></div>`).join('')}</section>`;
}
function fyStart(d) { d = d || new Date(); return new Date(d.getMonth() >= 3 ? d.getFullYear() : d.getFullYear() - 1, 3, 1); }
function capitalGains(from, to) {
  const types = Object.fromEntries(((inv() || {}).holdings || []).map(h => [String(h.name).toLowerCase(), h.type]).concat(invHoldings().map(h => [h.name.toLowerCase(), h.type])));
  const pools = {}, sells = [];
  for (const r of tradeLog().slice().reverse()) {                   // oldest first
    const k = String(r.name).toLowerCase(), p = pools[k] || (pools[k] = { units: 0, cost: 0, first: r.date });
    const u = Number(r.units) || 0, a = Number(r.amount) || 0, d = pDate(r.date);
    if (r.side === 'Buy') { if (p.units <= 1e-9) p.first = r.date; p.units += u; p.cost += a; }
    else if (p.units > 0) {
      const cost = p.cost * Math.min(1, u / p.units); p.cost -= cost; p.units -= u;
      if (d >= from && d <= to) {
        const held = (d - pDate(p.first)) / DAY, debt = /Debt/i.test(types[k] || '');
        sells.push({ name: r.name, date: r.date, gain: a - cost, kind: debt ? 'slab' : held > 365 ? 'LT' : 'ST' });
      }
    }
  }
  return sells;
}
function viewTax() {
  const from = fyStart(), to = new Date(from.getFullYear() + 1, 2, 31), fy = `${from.getFullYear()}–${String(from.getFullYear() + 1).slice(2)}`;
  const inFy = t => { const d = pDate(t.Date || t.date); return d && d >= from && d <= to; };
  const e = (inv() || {}).epf || {}, now = new Date();
  const monthsDone = Math.max(0, Math.min(12, (now.getFullYear() - from.getFullYear()) * 12 + now.getMonth() - 3));
  const epf = (Number(e.youMonth) || 0) * monthsDone;
  const ppfC = sheetRowRaw('Savings Schemes', 'Deposited this financial year'), ppf = ppfC ? num(ppfC[1]) : 0;
  const elssNames = new Set(invHoldings().filter(h => /ELSS/i.test(h.type)).map(h => h.name.toLowerCase()));
  const elss = tradeLog().filter(r => r.side === 'Buy' && elssNames.has(String(r.name).toLowerCase()) && inFy(r)).reduce((s, r) => s + (Number(r.amount) || 0), 0);
  const ins = tbl('AppRecent').filter(t => t.Type === 'Expenses' && /insurance|lic/i.test(t.Category) && /\blic\b|life/i.test(t.Details) && inFy(t)).reduce((s, t) => s + spendAmt(t), 0);
  const x80 = excel80C();
  const items = x80 ? x80.items.map(i => [i.label, i.v, i.note]) : [['EPF – your share (estimated)', epf], ['PPF deposits', ppf], ['ELSS buys', elss], ['Life insurance premiums (LIC)', ins]];
  const used = x80 && x80.total != null ? x80.total : items.reduce((s, x) => s + x[1], 0), left = Math.max(0, 150000 - used);
  const cg = capitalGains(from, to), st = cg.filter(x => x.kind === 'ST').reduce((s, x) => s + x.gain, 0), lt = cg.filter(x => x.kind === 'LT').reduce((s, x) => s + x.gain, 0), sl = cg.filter(x => x.kind === 'slab').reduce((s, x) => s + x.gain, 0);
  return `<div class="row" style="gap:8px;margin:0 0 12px"><button class="chip" data-gotab="regime">⚖ Tax regime & advance tax</button><button class="chip" data-gotab="gains">📑 Capital gains</button><button class="chip" data-gotab="rent">🧾 Rent receipts</button></div><section class="hero"><p class="hero-k" style="margin-top:0">Section 80C, FY ${fy}</p><h2 class="hero-v num">${inr(Math.min(used, 150000))}<span style="font-size:16px;font-weight:500"> of ₹1,50,000</span></h2>
      <div class="meter"><i style="width:${Math.min(100, used / 1500).toFixed(1)}%"></i></div>
      <p class="hero-s">${left ? `${inr(left)} left to invest by 31 Mar` : 'Limit reached'}</p></section>
    <section class="sec box"><div class="sec-h"><h3>What counts so far</h3>${x80 ? '<span class="small">from Excel · Goals</span>' : ''}</div>${items.map(([l, v, nt]) => `<div class="kv"><span>${esc(l)}${nt ? `<br><span class="small muted">${esc(nt)}</span>` : ''}</span><span class="num">${inr(v)}</span></div>`).join('')}
      ${x80 && x80.extra.length ? x80.extra.map(e => `<div class="kv"><span class="muted">${esc(e.label)}<br><span class="small">${esc(e.note)}</span></span><span class="num muted">${inr(e.v)}</span></div>`).join('') : ''}
      ${x80 ? '<button class="linkbtn" data-sheet-open="Goals">Enter ELSS / other 80C in the sheet</button>' : ''}
      <p class="small muted" style="margin:8px 0 0">80C only helps in the old tax regime.${x80 ? '' : ' Home-loan principal and tuition fees also count but aren’t tracked here.'}</p></section>
    <section class="sec box"><div class="sec-h"><h3>Capital gains from sells, FY ${fy}</h3></div>
      ${cg.length ? `<div class="kv"><span>Short-term (equity, held ≤ 1 year)<br><span class="small muted">taxed at 20%</span></span><span class="num ${st >= 0 ? '' : 'bad'}">${inr(st)}</span></div>
      <div class="kv"><span>Long-term (equity, held > 1 year)<br><span class="small muted">12.5% above ₹1.25 lakh a year</span></span><span class="num ${lt >= 0 ? '' : 'bad'}">${inr(lt)}</span></div>
      ${sl ? `<div class="kv"><span>Debt funds<br><span class="small muted">added to income, taxed at your slab</span></span><span class="num">${inr(sl)}</span></div>` : ''}
      ${cg.map(x => `<div class="kv small"><span class="muted">${esc(fDay(pDate(x.date)))} · ${esc(x.name)}</span><span class="num ${x.gain >= 0 ? 'good' : 'bad'}">${inr(x.gain)}</span></div>`).join('')}`
        : '<p class="small muted">No sells this financial year.</p>'}
      <p class="small muted" style="margin:8px 0 0">Estimate using average cost from your buy/sell log. Not tax advice – check with your tax filing or a CA.</p></section>
    ${(() => { const hl = tbl('AppRecent').filter(t => t.Type === 'Expenses' && /insurance|medical/i.test(t.Category) && /health|mediclaim|star|niva|care|hdfc ergo|icici lombard|bajaj allianz|tata aig/i.test(t.Details) && inFy(t)).reduce((s, t) => s + spendAmt(t), 0);
      const intr = tbl('AppRecent').filter(t => t.Type === 'Income' && /interest/i.test(t.Category) && inFy(t)).reduce((s, t) => s + spendAmt(t), 0);
      const div = tbl('AppRecent').filter(t => t.Type === 'Income' && /dividend/i.test(t.Category) && inFy(t)).reduce((s, t) => s + spendAmt(t), 0);
      return `<section class="sec box"><div class="sec-h"><h3>Other items for your return</h3></div>
      <div class="kv"><span>80D – health insurance premiums<br><span class="small muted">up to ₹25,000 (₹50,000 for senior-citizen parents)</span></span><span class="num">${inr(hl)}</span></div>
      <div class="kv"><span>Savings bank interest<br><span class="small muted">80TTA: first ₹10,000 tax-free (old regime)</span></span><span class="num">${inr(intr)}</span></div>
      <div class="kv"><span>Dividends<br><span class="small muted">taxable at your slab</span></span><span class="num">${inr(div)}</span></div>
      <div class="kv"><span>EPF + EPS value<br><span class="small muted">for your records</span></span><span class="num">${inr(((inv() || {}).epf || {}).value)}</span></div>
      <div class="kv"><span>Which regime</span><span class="small">${esc(kpis().tax_better || '–')}</span></div></section>`; })()}
    <button class="secondary noprint" onclick="window.print()">Save tax summary as PDF</button>`;
}

/* ======================================================================
   Category trends (Money → Expenses)
   ====================================================================== */
function categoryTrends() {
  const k = kpis(), ym = String(k.month || '').slice(0, 7); if (!ym) return [];
  const [y, m] = ym.split('-').map(Number), prev = [1, 2, 3].map(i => { const d = new Date(y, m - 1 - i, 1); return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}`; });
  const by = {};
  for (const t of tbl('AppRecent')) {
    if (t.Type !== 'Expenses') continue;
    const mo = String(t.Date).slice(0, 7), c = t.Category || 'Other'; if (mo !== ym && !prev.includes(mo)) continue;
    const o = by[c] || (by[c] = { now: 0, before: 0 }); if (mo === ym) o.now += spendAmt(t); else o.before += spendAmt(t) / 3;
  }
  const frac = monthProgress().done || 1;
  return Object.entries(by).map(([name, o]) => ({ name, now: o.now, avg: o.before, diff: o.now - o.before * frac }))
    .filter(x => x.avg > 200 || x.now > 500).sort((a, b) => Math.abs(b.diff) - Math.abs(a.diff)).slice(0, 6);
}
function viewTrends() {
  const list = categoryTrends(); if (!list.length) return '';
  return `<section class="sec box"><div class="sec-h"><h3>Compared with your usual</h3><span class="small">3-month average</span></div>
    ${list.map(x => `<div class="kv"><span>${esc(x.name)}<br><span class="small muted">usually ${inr(x.avg)} a month</span></span>
      <span class="num" style="text-align:right">${inr(x.now)}<br><span class="small ${x.diff > 0 ? 'bad' : 'good'}">${x.diff > 0 ? '▲' : '▼'} ${inr(Math.abs(x.diff))} ${x.diff > 0 ? 'more' : 'less'} so far</span></span></div>`).join('')}</section>`;
}

/* ======================================================================
   Monthly report (print → Save as PDF)
   ====================================================================== */
function reportMonths() {                                 // every month that has transactions, newest first
  const set = new Set(tbl('AppRecent').map(t => String(t.Date).slice(0, 7)).filter(m => /^\d{4}-\d{2}$/.test(m)));
  tbl('AppMonthly').forEach(r => { const m = String(r.Month).slice(0, 7); if (/^\d{4}-\d{2}$/.test(m)) set.add(m); });
  return [...set].sort().reverse();
}
function viewReport() {
  const all = reportMonths(), years = [...new Set(all.map(m => m.slice(0, 4)))];
  let yr = state.reportYear && years.includes(state.reportYear) ? state.reportYear : (state.reportMonth || all[0] || '').slice(0, 4);
  if (!years.includes(yr)) yr = years[0];
  const inYear = all.filter(m => m.startsWith(yr));
  const mk = state.reportMonth && inYear.includes(state.reportMonth) ? state.reportMonth : inYear[0] || String(kpis().month || '').slice(0, 7);
  const tx = tbl('AppRecent').filter(t => String(t.Date).startsWith(mk));
  const sumT = ty => tx.filter(t => t.Type === ty).reduce((s, t) => s + spendAmt(t), 0);
  const xr = tbl('AppMonthly').find(r => String(r.Month).startsWith(mk));
  const row = xr || { Income: sumT('Income'), Spending: sumT('Expenses'), Saved: sumT('Savings') };
  if (!xr) row.LeftOver = row.Income - row.Spending - row.Saved;
  const cats = {}; tx.filter(t => t.Type === 'Expenses').forEach(t => { cats[t.Category] = (cats[t.Category] || 0) + spendAmt(t); });
  const top = Object.entries(cats).sort((a, b) => b[1] - a[1]);
  const inc = {}; tx.filter(t => t.Type === 'Income').forEach(t => { inc[t.Category] = (inc[t.Category] || 0) + spendAmt(t); });
  const k = kpis(), d = pDate(mk + '-01'), hs = invHoldings();
  if (state.rpPdfs == null && !state.rpPdfsBusy) { state.rpPdfsBusy = true; ghList('reports').then(l => { state.rpPdfs = l.filter(f => /\.pdf$/i.test(f.name)).map(f => f.name).sort().reverse(); state.rpPdfsBusy = false; if (state.tab === 'report') render(); }).catch(() => { state.rpPdfs = []; state.rpPdfsBusy = false; }); }
  const pdfs = (state.rpPdfs || []).slice(0, 6), pdfBox = pdfs.length ? `<section class="sec box noprint"><div class="sec-h"><h3>Emailed monthly reports</h3></div>${pdfs.map(f => `<button class="linkbtn" data-rp-pdf="${esc(f)}" style="display:block;margin:4px 0">📄 ${esc(f.replace(/\.pdf$/i, ''))}</button>`).join('')}</section>` : '';
  return pdfBox + `<div class="row2 noprint" style="margin-bottom:10px"><button class="secondary" data-gotab="moneydate" style="margin:0">📝 Monthly check</button><button class="secondary" data-gotab="wrapped" style="margin:0">🎁 Money Wrapped</button></div><div class="noprint"><div class="row2">
        <div><label class="f" for="rp-y">Year</label><select class="inp" id="rp-y">${years.map(y => `<option ${y === yr ? 'selected' : ''}>${y}</option>`).join('')}</select></div>
        <div><label class="f" for="rp-m">Month</label><select class="inp" id="rp-m">${inYear.map(m => `<option value="${m}" ${m === mk ? 'selected' : ''}>${MONF[Number(m.slice(5)) - 1]}</option>`).join('')}</select></div></div>
      <button class="primary" id="rp-print" style="margin-top:12px">Save as PDF / print</button></div>
    <article class="report">
      <h1>MyMoney – ${d ? MONF[d.getMonth()] + ' ' + d.getFullYear() : ''}</h1><p class="small muted">${esc(userName())} · made ${fDay(new Date())}</p>
      <table class="rt"><tr><th>Income</th><th>Spent</th><th>Saved / invested</th><th>Left over</th></tr>
        <tr class="num"><td>${inr(row.Income)}</td><td>${inr(row.Spending)}</td><td>${inr(row.Saved)}</td><td>${inr(row.LeftOver)}</td></tr></table>
      <h2>Where the money went</h2><table class="rt">${top.map(([c, v]) => `<tr><td>${esc(c)}</td><td class="num">${inr(v)}</td></tr>`).join('') || '<tr><td>No spending</td></tr>'}</table>
      <h2>Income</h2><table class="rt">${Object.entries(inc).sort((a, b) => b[1] - a[1]).map(([c, v]) => `<tr><td>${esc(c)}</td><td class="num">${inr(v)}</td></tr>`).join('') || '<tr><td>No income</td></tr>'}</table>
      <h2>Net worth and investments (now)</h2><table class="rt"><tr><td>Net worth</td><td class="num">${inr(k.net_worth)}</td></tr>
        ${hs.map(h => `<tr><td>${esc(h.name)}</td><td class="num">${inr(h.value)}</td></tr>`).join('')}
        ${(inv() || {}).epf ? `<tr><td>EPF + EPS</td><td class="num">${inr(inv().epf.value)}</td></tr><tr><td>PPF</td><td class="num">${inr((inv().ppf || {}).balance)}</td></tr>` : ''}</table>
    </article>`;
}
function bindReport() {
  const y = document.getElementById('rp-y'); if (y) y.onchange = () => { state.reportYear = y.value; state.reportMonth = null; render(); };
  const s = document.getElementById('rp-m'); if (s) s.onchange = () => { state.reportMonth = s.value; state.reportYear = s.value.slice(0, 4); render(); };
  const p = document.getElementById('rp-print'); if (p) p.onclick = () => window.print();
}

/* ======================================================================
   Coaching earnings (receipts kept by receipts.html on this phone)
   ====================================================================== */
function receiptsList() { try { return JSON.parse(localStorage.getItem('crm_receipts_v1') || '[]') || []; } catch (e) { return []; } }
function viewCoaching() {
  const list = receiptsList(), inrOf = r => r.cur === '₹' ? Number(r.total) || 0 : Number(r.inr) || 0, monthOf = r => r.month || String(r.date || '').slice(0, 7);
  const now = new Date(), ms = [...Array(6)].map((_, i) => { const d = new Date(now.getFullYear(), now.getMonth() - 5 + i, 1); return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}`; });
  const byM = ms.map(m => ({ m, v: list.filter(r => monthOf(r) === m).reduce((s, r) => s + inrOf(r), 0) }));
  const max = Math.max(1, ...byM.map(x => x.v)), thisM = ms[5], lastM = ms[4];
  const fyFrom = fyStart(), byC = {};
  list.filter(r => pDate(r.date) >= fyFrom).forEach(r => { byC[r.client] = (byC[r.client] || 0) + inrOf(r); });
  const paidNow = new Set(list.filter(r => monthOf(r) === thisM).map(r => r.client));
  const notYet = [...new Set(list.filter(r => monthOf(r) === lastM).map(r => r.client))].filter(c => !paidNow.has(c));
  const sent = new Set(LS.get('rcSent', []));
  const cash = list.filter(r => /cash/i.test(r.method || '') && !sent.has(r.id));
  return `${viewSideIncome()}<section class="hero"><p class="hero-k" style="margin-top:0">Coaching this month</p><h2 class="hero-v num">${inr(byM[5].v)}</h2>
      <p class="hero-s" style="margin:0">${list.filter(r => monthOf(r) === thisM).length} receipts · last month ${inr(byM[4].v)}</p></section>
    <section class="sec box"><div class="sec-h"><h3>Last 6 months</h3></div>
      ${byM.map(x => `<div class="brow"><div class="row"><span>${MON[Number(x.m.slice(5)) - 1]} ${x.m.slice(0, 4)}</span><b class="num">${inr(x.v)}</b></div><div class="meter thin inc"><i style="width:${(x.v / max * 100).toFixed(1)}%"></i></div></div>`).join('')}</section>
    ${notYet.length ? `<section class="sec box"><div class="sec-h"><h3>Paid last month, not yet this month</h3></div>${notYet.map(c => `<div class="kv"><span>${esc(c)}</span><span class="small warn">no receipt yet</span></div>`).join('')}</section>` : ''}
    <section class="sec box"><div class="sec-h"><h3>By client, this financial year</h3></div>
      ${Object.entries(byC).sort((a, b) => b[1] - a[1]).map(([c, v]) => `<div class="kv"><span>${esc(c)}</span><span class="num">${inr(v)}</span></div>`).join('') || '<p class="small muted">No receipts yet.</p>'}</section>
    <section class="sec box"><div class="sec-h"><h3>Add to MyMoney</h3></div>
      <p class="small muted" style="margin:0 0 8px">Payments into your bank already reach Excel through the bank sync, so only cash receipts are added here (as Income → Other Income).</p>
      ${cash.length ? `${cash.slice(0, 10).map(r => `<div class="kv"><span>${esc(r.client)}<br><span class="small muted">${esc(fDay(pDate(r.date)))} · cash</span></span><span class="num">${inr(inrOf(r))}</span></div>`).join('')}
        <button class="primary" id="rc-add">Add ${cash.length} cash receipt${cash.length === 1 ? '' : 's'} to MyMoney</button>` : '<p class="small muted">No cash receipts waiting.</p>'}
    </section>
    ${viewCoachingMoney()}
    <a class="secondary btnlink" href="receipts.html">Open receipts</a>`;
}
function bindCoaching() {
  const b = document.getElementById('rc-add'); if (!b) return;
  b.onclick = async () => {
    b.disabled = true; b.textContent = 'Adding…';
    const sent = new Set(LS.get('rcSent', [])), inrOf = r => r.cur === '₹' ? Number(r.total) || 0 : Number(r.inr) || 0;
    let ok = 0;
    for (const r of receiptsList().filter(r => /cash/i.test(r.method || '') && !sent.has(r.id))) {
      const now = new Date(), entry = { id: `${now.toISOString().replace(/[-:]/g, '').slice(0, 15)}-${Math.random().toString(36).slice(2, 7)}`, date: String(r.date).slice(0, 10), type: 'Income',
        category: 'Other Income', amount: Math.round(inrOf(r) * 100) / 100, paidWith: 'Cash', note: `Coaching – ${r.client}${r.no ? ' ' + r.no : ''}`.slice(0, 80), createdAt: now.toISOString() };
      if (!(entry.amount > 0) || !/^\d{4}-\d{2}-\d{2}$/.test(entry.date)) { sent.add(r.id); continue; }
      try { const sha = await GH.putEntry(entry); state.pending.unshift({ id: entry.id, sha, entry }); sent.add(r.id); ok++; }
      catch (e) { toast(e.message || 'Couldn’t reach GitHub'); break; }
    }
    LS.set('rcSent', [...sent]); LS.set('pending', state.pending);
    if (ok) toast(`${ok} receipt${ok === 1 ? '' : 's'} added. Excel adds them next time it opens`);
    render();
  };
}

/* ======================================================================
   Groww import: paste the holdings file (Groww → Stocks → Holdings → Download)
   ====================================================================== */
function parseHoldingsText(txt) {
  const lines = String(txt).split(/\r?\n/).map(l => l.trim()).filter(Boolean); if (!lines.length) return [];
  const sep = lines.some(l => l.includes('\t')) ? '\t' : ',';
  const split = l => { const out = []; let cur = '', q = false; for (const ch of l) { if (ch === '"') q = !q; else if (ch === sep && !q) { out.push(cur); cur = ''; } else cur += ch; } out.push(cur); return out.map(s => s.trim()); };
  const rows = lines.map(split);
  const hi = rows.findIndex(r => r.some(c => /quantity|qty|units/i.test(c)) && r.some(c => /name|stock|symbol|scheme/i.test(c)));
  if (hi < 0) return [];
  const h = rows[hi].map(c => c.toLowerCase()), col = re => h.findIndex(c => re.test(c));
  const iName = col(/stock name|scheme name|^name|company/), iSym = col(/symbol|ticker/), iQty = col(/quantity|qty|units/), iAvg = col(/average|avg/), iInv = col(/invested|buy value|cost/), iIsin = col(/isin/);
  const nm = s => Number(String(s || '').replace(/[,₹\s]/g, ''));
  return rows.slice(hi + 1).map(r => {
    const qty = nm(r[iQty]), avg = iAvg >= 0 ? nm(r[iAvg]) : 0, inv = iInv >= 0 ? nm(r[iInv]) : 0;
    return { name: (r[iName >= 0 ? iName : iSym] || '').trim(), code: iSym >= 0 ? String(r[iSym]).trim().toUpperCase() : '', isin: iIsin >= 0 ? r[iIsin] : '', units: qty, amount: inv > 0 ? inv : Math.round(qty * avg * 100) / 100 };
  }).filter(x => x.name && x.units > 0 && x.amount > 0);
}
/* Groww order history (mutual funds): "Name <tab> PURCHASE|REDEEM <tab> units <tab> NAV <tab> amount <tab> 02 Nov 2026".
   The name is sometimes on its own line above. Newest first in Groww; returned oldest first. */
function parseTxnText(txt) {
  const SIDE = /^(PURCHASE|SIP|BUY|SWITCH[ -]?IN|REDEEM|REDEMPTION|SELL|SWITCH[ -]?OUT)\b/i;
  const lines = String(txt).split(/\r?\n/).map(l => l.trim()).filter(Boolean), merged = [];
  for (const l of lines) {
    if (SIDE.test(l) && merged.length && !/\d{1,2}\s+[A-Za-z]{3}\s+\d{4}$/.test(merged[merged.length - 1])) merged[merged.length - 1] += '\t' + l;
    else merged.push(l);
  }
  const out = [], nm = v => Number(String(v).replace(/[,₹\s]/g, ''));
  merged.forEach((l, i) => {
    const m = l.match(/^(.+?)\s+(PURCHASE|SIP|BUY|SWITCH[ -]?IN|REDEEM|REDEMPTION|SELL|SWITCH[ -]?OUT)\s+([\d,.]+)\s+([\d,.]+)\s+([\d,.]+)\s+(\d{1,2})\s+([A-Za-z]{3})[a-z]*\s+(\d{4})\s*$/i);
    if (!m) return;
    const mo = MON.findIndex(x => x.toLowerCase() === m[7].toLowerCase()); if (mo < 0) return;
    const units = nm(m[3]), amount = nm(m[5]); if (!(units > 0)) return;
    out.push({ name: m[1].replace(/\s+/g, ' ').trim(), side: /PURCHASE|SIP|BUY|IN$/i.test(m[2]) ? 'Buy' : 'Sell', units, nav: nm(m[4]), amount,
      date: `${m[8]}-${String(mo + 1).padStart(2, '0')}-${String(Number(m[6])).padStart(2, '0')}`, order: i });
  });
  return out.sort((a, b) => a.date.localeCompare(b.date) || b.order - a.order);
}
function isStockName(name) { return /\b(limited|ltd)\b\.?/i.test(name) && !/\b(fund|scheme|plan|etf)\b/i.test(name); }
function mfType(name) {
  if (isStockName(name)) return 'Stock';
  return /elss|tax saver/i.test(name) ? 'ELSS (tax saver)' : /index|nifty|sensex/i.test(name) ? 'Index fund' : /small|mid ?cap/i.test(name) && !/large/i.test(name) ? 'Small / Mid cap MF'
    : /hybrid|balanced/i.test(name) ? 'Hybrid MF' : /debt|liquid|gilt|bond/i.test(name) ? 'Debt MF' : 'Equity MF';
}
/* AMFI price code for a Groww fund name, from the free mfapi.in search (Direct + Growth plan) */
async function findMfCode(name, nav) {
  const STOP = ['fund', 'direct', 'growth', 'plan', 'option', 'the', 'and', 'of'];
  const words = s => String(s).toLowerCase().replace(/\([^)]*\)/g, ' ').replace(/[^a-z0-9 ]/g, ' ').split(/\s+/).filter(w => w && !STOP.includes(w));
  const want = words(name), base = name.replace(/\s*-?\s*direct.*$/i, '').replace(/\s+fund\s*$/i, '').trim();
  // every word must match; each extra word (e.g. "mid" in "Large & Mid Cap") costs more than a match is worth
  const score = x => { const w = words(x.schemeName); return want.filter(t => w.includes(t)).length - 1.5 * w.filter(t => !want.includes(t)).length; };
  const latest = async code => { try { const j = await (await fetch(`https://api.mfapi.in/mf/${code}/latest`)).json(); return Number(j && j.data && j.data[0] && j.data[0].nav) || 0; } catch (e) { return 0; } };
  for (const q of [base, want.slice(0, 3).join(' ')]) {
    try {
      const arr = await (await fetch('https://api.mfapi.in/mf/search?q=' + encodeURIComponent(q))).json();
      const ok = (arr || []).filter(x => /direct/i.test(x.schemeName) && /growth/i.test(x.schemeName) && !/idcw|dividend|bonus|segregated/i.test(x.schemeName))
        .map(x => ({ ...x, sc: score(x) })).filter(x => x.sc >= Math.min(2, want.length) - 1.5).sort((a, b) => b.sc - a.sc).slice(0, 4);
      if (!ok.length) continue;
      // the NAV in your history must be close to the fund's NAV today – rules out look-alike funds
      if (nav > 0) for (const x of ok) { const v = await latest(x.schemeCode); if (v > 0 && v / nav > 0.6 && v / nav < 1.7) return { code: String(x.schemeCode), match: x.schemeName, nav: v }; }
      if (ok[0].sc >= Math.min(2, want.length)) return { code: String(ok[0].schemeCode), match: ok[0].schemeName, unsure: nav > 0 };
    } catch (e) { return null; }       // offline: codes can be added later with Edit
  }
  return null;
}
/* Change a holding's price code in the app: saved to settings/codes.json, Excel applies it (AppLink 2026-11-18d+) */
function fixedCode(name) { const f = ((state.codeFixes && state.codeFixes.fixes) || []).find(x => String(x.name).toLowerCase() === String(name).toLowerCase()); return f ? String(f.code) : ''; }
async function searchPcode() {
  const pc = state.pcode; if (!pc) return; const q = pc.q.trim(); if (q.length < 2) { pc.results = []; render(); return; }
  pc.busy = true;
  try {
    if (pc.kind === 'MF') {
      const arr = await (await fetch('https://api.mfapi.in/mf/search?q=' + encodeURIComponent(q))).json();
      pc.results = (arr || []).filter(x => !/idcw|dividend|bonus|segregated/i.test(x.schemeName)).sort((a, b) => (/direct/i.test(b.schemeName) - /direct/i.test(a.schemeName))).slice(0, 10)
        .map(x => ({ code: String(x.schemeCode), name: x.schemeName, nav: null }));
      pc.results.forEach(async r => { try { const j = await (await fetch(`https://api.mfapi.in/mf/${r.code}/latest`)).json(); r.nav = Number(j.data[0].nav) || null; } catch (e) {} if (state.pcode === pc && state.tab === 'pcode') render(); });
    } else {
      const list = await stockList(); pc.results = searchStocks(list, q).slice(0, 10).map(x => ({ code: String(x.schemeCode), name: x.schemeName, nav: (priceOf(x.schemeCode) || {}).price || null }));
    }
  } catch (e) { pc.results = []; toast('Search isn’t reachable – type the code instead'); }
  pc.busy = false; if (state.pcode === pc && state.tab === 'pcode') render();
}
function viewPcode() {
  const pc = state.pcode; if (!pc) { state.tab = 'invest'; return viewInvest(); }
  const h = invHoldings().find(x => x.name === pc.name) || {}, paid = h.units > 0 && h.invested > 0 ? h.invested / h.units : 0, p = priceOf(h.code);
  const near = v => paid && v ? v / paid > 0.4 && v / paid < 2.5 : true;
  return `<section class="card"><h2 style="margin-top:0">${esc(pc.name)}</h2>
    <div class="kv"><span>Price code now</span><b>${esc(h.code || '–')}${p ? ` · ₹${p.price}` : ''}</b></div>
    ${paid ? `<div class="kv"><span>You paid on average</span><b>₹${paid.toFixed(2)} a unit</b></div>` : ''}
    <label class="f" for="pc-q">Search ${pc.kind === 'MF' ? 'funds' : 'stocks'}</label>
    <input class="inp" id="pc-q" value="${esc(pc.q)}" autocomplete="off">
    <div class="seg" id="pc-kind" style="margin-top:8px">${[['MF', 'Mutual fund'], ['Stock', 'Stock / ETF']].map(([k, l]) => `<button data-v="${k}" class="${pc.kind === k ? 'on' : ''}">${l}</button>`).join('')}</div>
    <div class="group" style="margin-top:10px">${pc.busy ? '<p class="small muted">Searching…</p>' : pc.results.length ? pc.results.map((r, i) => `<button class="kv pick" data-pc="${i}" style="width:100%;text-align:left;background:none;border:0;color:inherit;font:inherit;padding:10px 0;cursor:pointer"><span>${esc(r.name)}<br><span class="small muted">Code ${esc(r.code)}${r.code === h.code ? ' · current' : ''}</span></span><b class="num ${r.nav && !near(r.nav) ? 'warn' : ''}">${r.nav ? '₹' + r.nav : ''}</b></button>`).join('') : '<p class="small muted">No match – change the search words, or type the code below.</p>'}</div>
    ${paid ? '<p class="small muted">Pick the one whose price is close to what you paid – a very different price means a different fund.</p>' : ''}
    <label class="f" for="pc-code">Or type the code</label>
    <div class="row2"><input class="inp" id="pc-code" placeholder="${pc.kind === 'MF' ? 'AMFI code, e.g. 120586' : 'NSE symbol or BSE:code'}" autocapitalize="characters"><button class="secondary" id="pc-save" style="margin:0">Use this code</button></div>
    <p class="note">The app uses the new code straight away. Excel changes it on Stocks &amp; MF the next time the workbook opens on the PC.</p></section>`;
}
function bindPcode() {
  const pc = state.pcode; if (!pc) return; const $ = id => document.getElementById(id); let tm;
  $('pc-q').oninput = e => { pc.q = e.target.value; clearTimeout(tm); tm = setTimeout(searchPcode, 400); };
  document.querySelectorAll('#pc-kind button').forEach(b => b.onclick = () => { pc.kind = b.dataset.v; searchPcode(); });
  const save = async code => {
    code = String(code || '').trim().toUpperCase(); if (!code) { toast('Pick a result or type a code'); return; }
    const fixes = ((state.codeFixes && state.codeFixes.fixes) || []).filter(x => String(x.name).toLowerCase() !== pc.name.toLowerCase()).concat([{ name: pc.name, code }]);
    try {
      await GH.putJson('settings/codes.json', { fixes }, `Price code ${pc.name} -> ${code}`);
      state.codeFixes = { fixes }; LS.set('codeFixes', state.codeFixes);
      if (!priceOf(code) && /^\d+$/.test(code)) {             // show the value now; the daily price job keeps it fresh
        try { const j = await (await fetch(`https://api.mfapi.in/mf/${code}/latest`)).json(); const d = j.data[0], [dd, mm, yy] = d.date.split('-');
          state.prices = state.prices || { prices: [], prev: {} }; state.prices.prices = state.prices.prices.filter(x => x.code !== code).concat([{ code, price: Number(d.nav), date: `${yy}-${mm}-${dd}`, name: j.meta && j.meta.scheme_name || '' }]); } catch (e) {}
      }
      state.pcode = null; state.tab = 'invest'; toast('Price code changed – Excel takes it next time it opens'); window.scrollTo(0, 0); render();
    } catch (e) { toast(e.message || 'Couldn’t reach GitHub – try again'); }
  };
  document.querySelectorAll('[data-pc]').forEach(b => b.onclick = () => save(pc.results[Number(b.dataset.pc)].code));
  $('pc-save').onclick = () => save($('pc-code').value);
}
function viewImport() {
  const im = state.imp || (state.imp = { text: '', rows: [], date: isoToday(), kind: 'Stock' });
  return `<section class="card"><h2 style="margin-top:0">Import holdings</h2>
    <p class="small muted" style="margin:0 0 6px">In Groww: Stocks (or Mutual funds) → Holdings → download the holdings file. Open it, copy the table, and paste it here. Each holding becomes one buy with your total units and amount invested.</p>
    <p class="small muted" style="margin:0 0 6px">Mutual fund <b>order history</b> works too (fund, PURCHASE / REDEEM, units, NAV, amount, date): every row becomes its own buy or sell on its real date, so long-term gains and XIRR come out right.</p>
    <div class="seg" id="im-kind">${[['Stock', 'Stocks'], ['MF', 'Mutual funds']].map(([k, l]) => `<button data-v="${k}" class="${im.kind === k ? 'on' : ''}">${l}</button>`).join('')}</div>
    <label class="f" for="im-text">Paste here</label>
    <textarea class="inp" id="im-text" rows="6" placeholder="Stock Name, Symbol, Quantity, Average buy price…">${esc(im.text)}</textarea>
    ${im.txns ? `<input type="hidden" id="im-date" value="${esc(im.date)}">` : `<label class="f" for="im-date">Date to use for these buys</label>
    <input class="inp" id="im-date" type="date" value="${esc(im.date)}" max="${isoToday()}">`}
    <button class="secondary" id="im-read">Read the table</button>
    ${im.txns ? viewImportTxns(im) : im.rows.length ? `<div class="group" style="margin-top:10px">${im.rows.map(r => `<div class="kv"><span>${esc(r.name)}<br><span class="small muted">${fUnits(r.units)} units${r.code ? ' · ' + esc(r.code) : ''}</span></span><span class="num">${inr(r.amount)}</span></div>`).join('')}</div>
      <p class="small muted">${im.kind === 'Stock' ? 'Price code is the symbol – check it matches the NSE symbol.' : 'For funds, add the AMFI price code afterwards (Edit on each buy) to get live prices.'}</p>
      <button class="primary" id="im-save">Add ${im.rows.length} holding${im.rows.length === 1 ? '' : 's'}</button>` : ''}
  </section>`;
}
function prepTxns(rows) {
  const have = tradeLog().filter(r => !r.empty && !r.deleting);
  const held = Object.fromEntries(invHoldings().map(h => [h.name.toLowerCase(), h.units])), run = {}, funds = {};
  for (const r of rows) {
    const k = r.name.toLowerCase();
    r.dup = have.some(x => x.side === r.side && String(x.date).slice(0, 10) === r.date && String(x.name).toLowerCase() === k && Math.abs(Number(x.units) - r.units) < 0.01);
    if (!funds[r.name]) funds[r.name] = { code: '', match: '', looking: true, held: held[k] || 0 };
    if (r.dup) continue;
    if (run[k] == null) run[k] = held[k] || 0;
    r.over = r.side === 'Sell' && r.units > run[k] + 0.001;
    r.short = r.over ? r.units - run[k] : 0;
    if (!r.over) run[k] += r.side === 'Buy' ? r.units : -r.units;
  }
  return { rows, funds, anyway: false };
}
function viewImportTxns(im) {
  const T = im.txns, fresh = T.rows.filter(r => !r.dup), over = fresh.filter(r => r.over), dups = T.rows.length - fresh.length;
  const take = fresh.filter(r => !r.over || T.anyway);
  return `<div class="sec-h" style="margin-top:14px"><h3>Price codes</h3></div>
    <div class="group">${Object.entries(T.funds).map(([nm, f], i) => `<div class="kv" style="align-items:flex-start"><span>${esc(nm)}<br><span class="small ${f.code ? 'muted' : 'warn'}">${f.looking ? 'Finding the AMFI code…' : f.code ? esc(f.match) : isStockName(nm) ? 'Share – type its NSE symbol (e.g. ITC) or BSE:code' : 'Not found – type the AMFI code, or add it later with Edit'}</span>${f.held ? `<br><span class="small warn">Already holding ${fUnits(f.held)} units – make sure these aren’t the same buys</span>` : ''}</span>
      <input class="inp" style="width:110px;margin:0" autocapitalize="characters" data-imcode="${i}" value="${esc(f.code)}" placeholder="code" aria-label="AMFI code for ${esc(nm)}"></div>`).join('')}</div>
    <div class="sec-h" style="margin-top:14px"><h3>${fresh.length} new row${fresh.length === 1 ? '' : 's'}</h3>${dups ? `<span class="small muted">${dups} already added</span>` : ''}</div>
    <div class="group">${T.rows.map(r => `<div class="kv ${r.dup || (r.over && !T.anyway) ? 'striked' : ''}"><span>${esc(r.name)}<br><span class="small ${r.over ? 'warn' : 'muted'}">${esc(fDay(pDate(r.date)))} · ${r.side} ${fUnits(r.units)} units at ₹${r.nav}${r.dup ? ' · already added' : r.over ? ` · ${fUnits(r.short)} more units sold than bought before this` : ''}</span></span><span class="num ${r.side === 'Sell' ? 'good' : ''}">${r.side === 'Sell' ? '+' : ''}${inr(r.amount)}</span></div>`).join('')}</div>
    ${over.length ? `<p class="small warn">${over.length} sell${over.length === 1 ? '' : 's'} sold more units than the buys in this list – older buys are probably missing from what you copied. They’re skipped so the fund doesn’t go below zero.</p>
      <label class="small" style="display:flex;gap:8px;align-items:center;margin:0 0 10px"><input type="checkbox" id="im-anyway" ${T.anyway ? 'checked' : ''}> Add them anyway</label>` : ''}
    <button class="primary" id="im-save-tx" ${take.length && !Object.values(T.funds).some(f => f.looking) ? '' : 'disabled'}>${Object.values(T.funds).some(f => f.looking) ? 'Finding price codes…' : take.length ? `Add ${take.length} buy${take.length === 1 ? '' : 's'} / sell${take.length === 1 ? '' : 's'}` : 'Nothing new to add'}</button>`;
}
function bindImport() {
  const im = state.imp, $ = id => document.getElementById(id);
  document.querySelectorAll('#im-kind button').forEach(b => b.onclick = () => { im.text = $('im-text').value; im.kind = b.dataset.v; render(); });
  $('im-read').onclick = () => {
    im.text = $('im-text').value; im.date = $('im-date').value; im.txns = null; im.rows = [];
    const tx = parseTxnText(im.text);
    if (tx.length) {
      im.kind = 'MF'; im.txns = prepTxns(tx); render();
      Object.entries(im.txns.funds).forEach(async ([nm, f]) => {
        const known = invHoldings().find(h => h.name.toLowerCase() === nm.toLowerCase() && h.code);
        const lastNav = [...im.txns.rows].reverse().find(x => x.name === nm && x.nav > 0);
        const r = known ? { code: known.code, match: 'Code you already use' } : isStockName(nm) ? { code: '', match: 'Share – type its NSE symbol (e.g. ITC) or BSE:code' } : await findMfCode(nm, lastNav ? lastNav.nav : 0);
        f.looking = false; if (r) { f.code = r.code; f.match = r.match + (r.unsure ? ' – NAV doesn’t match your history, check this code' : ''); }
        if (state.imp === im && state.tab === 'import') render();
      });
      return;
    }
    im.rows = parseHoldingsText(im.text); if (!im.rows.length) toast('Couldn’t read that – paste the holdings table or the order history'); render();
  };
  const T = im.txns;
  if (T) {
    const keepCodes = () => document.querySelectorAll('[data-imcode]').forEach(i => { const k = Object.keys(T.funds)[Number(i.dataset.imcode)], f = T.funds[k]; f.code = isStockName(k) ? i.value.trim().toUpperCase().replace(/[^A-Z0-9:&-]/g, '') : i.value.trim().replace(/\D/g, ''); });
    document.querySelectorAll('[data-imcode]').forEach(i => i.onchange = keepCodes);
    const aw = $('im-anyway'); if (aw) aw.onchange = () => { keepCodes(); im.text = $('im-text').value; T.anyway = aw.checked; render(); };
    const sv = $('im-save-tx'); if (sv) sv.onclick = async () => {
      keepCodes(); sv.disabled = true; let ok = 0;
      const take = T.rows.filter(r => !r.dup && (!r.over || T.anyway));
      for (const r of take) {
        sv.textContent = `Adding ${ok + 1} of ${take.length}…`;
        const now = new Date(), f = T.funds[r.name], entry = { id: `${now.toISOString().replace(/[-:]/g, '').slice(0, 15)}-${Math.random().toString(36).slice(2, 7)}`, date: r.date, side: r.side,
          name: r.name.slice(0, 120), code: (f && f.code || '').slice(0, 20), type: mfType(r.name), units: Math.round(r.units * 10000) / 10000,
          amount: Math.round(r.amount * 100) / 100, platform: 'Groww', note: `Groww history, NAV ${r.nav}`, createdAt: now.toISOString() };
        try { await GH.putJson(`trades/${entry.id}.json`, entry, `${entry.side} ${entry.name}`); state.trades.unshift({ id: entry.id, entry }); ok++; }
        catch (e) { toast(e.message || 'Couldn’t reach GitHub'); break; }
      }
      LS.set('trades', state.trades); state.imp = null; toast(`${ok} buy${ok === 1 ? '' : 's'} / sell${ok === 1 ? '' : 's'} added – Excel adds them to Stocks & MF next time it opens`); state.tab = 'invest'; render();
    };
  }
  const s = $('im-save'); if (s) s.onclick = async () => {
    im.date = $('im-date').value; if (!/^\d{4}-\d{2}-\d{2}$/.test(im.date)) { toast('Pick a date'); return; }
    s.disabled = true; s.textContent = 'Adding…'; let ok = 0;
    for (const r of im.rows) {
      const now = new Date(), entry = { id: `${now.toISOString().replace(/[-:]/g, '').slice(0, 15)}-${Math.random().toString(36).slice(2, 7)}`, date: im.date, side: 'Buy',
        name: r.name.slice(0, 120), code: im.kind === 'Stock' ? r.code.slice(0, 20) : '', type: im.kind === 'Stock' ? 'Stock' : 'Equity MF', units: Math.round(r.units * 10000) / 10000,
        amount: r.amount, platform: 'Groww', note: 'Imported holding', createdAt: now.toISOString() };
      try { await GH.putJson(`trades/${entry.id}.json`, entry, `Import ${entry.name}`); state.trades.unshift({ id: entry.id, entry }); ok++; }
      catch (e) { toast(e.message || 'Couldn’t reach GitHub'); break; }
    }
    LS.set('trades', state.trades); state.imp = null; toast(`${ok} holding${ok === 1 ? '' : 's'} added`); state.tab = 'invest'; render();
  };
}

/* ======================================================================
   Lock screen: PIN (+ fingerprint / face where the phone supports it)
   ====================================================================== */
const LOCK_AFTER = 5 * 60e3;
const lockAfter = () => { const m = LS.get('lockAfter', 5); return (Number(m) >= 0 ? Number(m) : 5) * 60e3; };   // minutes away before it locks again (0 = every time)
const IS_IOS = /iPhone|iPad|iPod/i.test(navigator.userAgent) || (navigator.platform === 'MacIntel' && navigator.maxTouchPoints > 1);
const BIO = IS_IOS ? 'Face ID / Touch ID' : 'fingerprint / face';
function lockNow() { if (!lockCfg()) { state.tab = 'lockset'; render(); toast('Set a PIN first'); return; } LS.set('lastActive', 0); showLock(); }
document.addEventListener('click', e => { const b = e.target.closest && e.target.closest('[data-locknow]'); if (b) { e.preventDefault(); lockNow(); } });
async function sha256(s) { const b = await crypto.subtle.digest('SHA-256', new TextEncoder().encode(s)); return [...new Uint8Array(b)].map(x => x.toString(16).padStart(2, '0')).join(''); }
function lockCfg() { return LS.get('lock', null); }
function showLock() {
  const c = lockCfg(); if (!c) return;
  let el = document.getElementById('lock');
  if (!el) { el = document.createElement('div'); el.id = 'lock'; document.body.appendChild(el); }
  state.locked = true; state.pinTry = '';
  el.innerHTML = `<div class="lk"><div class="lk-logo">₹</div><h2>MyMoney is locked</h2><p class="small muted" id="lk-msg">Enter your PIN</p>
    <div class="lk-dots" id="lk-dots">${'<i></i>'.repeat(c.len)}</div>
    <div class="lk-pad">${[1, 2, 3, 4, 5, 6, 7, 8, 9, c.bio ? 'bio' : '', 0, 'del'].map(k => k === '' ? '<span></span>' : `<button data-k="${k}" aria-label="${k === 'bio' ? 'Use ' + BIO : k === 'del' ? 'Delete' : k}">${k === 'bio' ? '◉' : k === 'del' ? '⌫' : k}</button>`).join('')}</div></div>`;
  el.hidden = false; document.body.classList.add('locked');
  el.querySelectorAll('[data-k]').forEach(b => b.onclick = () => lockKey(b.dataset.k));
  if (c.bio) setTimeout(bioUnlock, 300);
}
async function lockKey(k) {
  const c = lockCfg(); if (k === 'bio') return bioUnlock();
  if (k === 'del') state.pinTry = state.pinTry.slice(0, -1); else if (state.pinTry.length < c.len) state.pinTry += k;
  document.querySelectorAll('#lk-dots i').forEach((d, i) => d.classList.toggle('on', i < state.pinTry.length));
  if (state.pinTry.length === c.len) {
    if (await sha256(c.salt + state.pinTry) === c.hash) unlock();
    else { document.getElementById('lk-msg').textContent = 'Wrong PIN – try again'; state.pinTry = ''; setTimeout(() => document.querySelectorAll('#lk-dots i').forEach(d => d.classList.remove('on')), 250); }
  }
}
async function bioUnlock() {
  const c = lockCfg(); if (!c || !c.bio || !window.PublicKeyCredential) return;
  try {
    const id = Uint8Array.from(atob(c.bio), ch => ch.charCodeAt(0));
    await navigator.credentials.get({ publicKey: { challenge: crypto.getRandomValues(new Uint8Array(32)), allowCredentials: [{ type: 'public-key', id }], userVerification: 'required', timeout: 60000 } });
    unlock();
  } catch (e) { /* cancelled: PIN still works */ }
}
function unlock() { state.locked = false; LS.set('lastActive', Date.now()); const el = document.getElementById('lock'); if (el) el.hidden = true; document.body.classList.remove('locked'); }
async function setPin(pin) { const salt = crypto.getRandomValues(new Uint32Array(2)).join('-'); LS.set('lock', { salt, hash: await sha256(salt + pin), len: pin.length, bio: (lockCfg() || {}).bio || null }); }
async function addBio() {
  if (!window.PublicKeyCredential || !(await PublicKeyCredential.isUserVerifyingPlatformAuthenticatorAvailable().catch(() => false))) { toast('This phone doesn’t offer fingerprint or face unlock to web apps'); return false; }
  const cred = await navigator.credentials.create({ publicKey: { challenge: crypto.getRandomValues(new Uint8Array(32)), rp: { name: 'MyMoney' },
    user: { id: crypto.getRandomValues(new Uint8Array(16)), name: 'mymoney', displayName: 'MyMoney' }, pubKeyCredParams: [{ type: 'public-key', alg: -7 }, { type: 'public-key', alg: -257 }],
    authenticatorSelection: { authenticatorAttachment: 'platform', userVerification: 'required', residentKey: 'discouraged' }, timeout: 60000 } });
  const c = lockCfg(); c.bio = btoa(String.fromCharCode(...new Uint8Array(cred.rawId))); LS.set('lock', c); return true;
}
function viewLockSettings() {
  const c = lockCfg(), theme = LS.get('theme2', 'sky');
  return `<section class="card"><h2 style="margin-top:0">App lock</h2>
      <p class="small muted" style="margin:0 0 8px">${c ? `On – asks for your ${c.len}-digit PIN${c.bio ? ' or ' + BIO : ''} when the app opens and ${lockAfter() ? `after ${lockAfter() / 60e3} minute${lockAfter() === 60e3 ? '' : 's'} away` : 'every time you come back to it'}.` : 'Off. Set a PIN so nobody can open your finances on this phone.'}${IS_IOS ? ' Set it inside the app you opened from the home screen – Safari keeps its own separate copy.' : ''}</p>
      <label class="f" for="lk-new">${c ? 'New PIN' : 'PIN (4–6 digits)'}</label><input class="inp num" id="lk-new" type="password" inputmode="numeric" maxlength="6" autocomplete="off">
      <label class="f" for="lk-new2">Type it again</label><input class="inp num" id="lk-new2" type="password" inputmode="numeric" maxlength="6" autocomplete="off">
      <button class="primary" id="lk-save">${c ? 'Change PIN' : 'Turn on app lock'}</button>
      ${c ? `${c.bio ? '<button class="secondary" id="lk-bio-off">Stop using ' + BIO + '</button>' : '<button class="secondary" id="lk-bio">Also unlock with ' + BIO + '</button>'}
        <label class="f" for="lk-after" style="margin-top:10px">Lock again after</label>
        <select class="inp" id="lk-after">${[[0, 'Every time I leave the app'], [1, '1 minute away'], [5, '5 minutes away'], [15, '15 minutes away'], [60, '1 hour away']].map(([v, l]) => `<option value="${v}" ${lockAfter() === v * 60e3 ? 'selected' : ''}>${l}</option>`).join('')}</select>
        <button class="primary" data-locknow="1" style="margin-top:10px">🔒 Lock now</button>
        <button class="secondary" id="lk-off" style="color:var(--bad)">Turn off app lock</button>` : ''}
    </section>
    ${viewPhoneCheck()}
    <section class="card"><h2 style="margin-top:0">Look</h2><div class="seg" id="theme-seg">${[['sky', 'Sky'], ['light', 'Light'], ['dark', 'Dark'], ['auto', 'Phone']].map(([k, l]) => `<button data-v="${k}" class="${theme === k ? 'on' : ''}">${l}</button>`).join('')}</div>
      ${theme === 'sky' ? `<p class="small muted" style="margin:14px 0 8px">Background – ${bgPin() === 99 ? 'your own photo' : bgPin() ? 'kept on the one you picked' : 'a new one every Monday (this week: ' + (bgWeek() + 1) + ' of 12)'}</p>
      <div class="bg-pick">${bgOwn() ? `<button data-bgpick="99" class="${bgPin() === 99 ? 'on' : ''}" aria-label="My photo" style="background-image:url(${bgOwn()})"></button>` : ''}${Array.from({ length: BG_N }, (_, i) => `<button data-bgpick="${i + 1}" class="${bgNow() === i + 1 ? 'on' : ''}" aria-label="Background ${i + 1}" style="background-image:url(bg/t${String(i + 1).padStart(2, '0')}.jpg?v=1)"></button>`).join('')}</div>
      <label class="secondary" style="display:block;text-align:center;cursor:pointer">📷 ${bgOwn() ? 'Use a different photo of mine' : 'Use my own photo'}<input type="file" id="bg-own" accept="image/*" hidden></label>
      ${bgOwn() ? '<button class="secondary" id="bg-own-del" style="color:var(--bad)">Remove my photo</button>' : ''}
      <p class="small muted" style="margin:8px 0 0">Your photo stays on this phone only – it isn’t uploaded anywhere.</p>
      ${bgPin() ? '<button class="secondary" data-bgpick="0">Change every Monday again</button>' : '<p class="small muted" style="margin:8px 0 0">Tap one to keep it instead.</p>'}
      <label class="tick" style="margin-top:12px"><input type="checkbox" id="night-look" ${LS.get('nightLook', 'auto') !== 'off' ? 'checked' : ''}> Night look from 7 pm to 6 am (darker sky, easy on the eyes)</label>` : ''}</section>`;
}
function bindLockSettings() {
  const $ = id => document.getElementById(id);
  document.querySelectorAll('#theme-seg button').forEach(b => b.onclick = () => { LS.set('theme2', b.dataset.v); applyTheme(); render(); });
  { const nl = document.getElementById('night-look'); if (nl) nl.onchange = () => { LS.set('nightLook', nl.checked ? 'auto' : 'off'); applyTheme(); render(); }; }
  document.querySelectorAll('[data-bgpick]').forEach(b => b.onclick = () => { const n = Number(b.dataset.bgpick); if (n) LS.set('bgPin', n); else LS.del('bgPin'); applyTheme(); render(); });
  const own = document.getElementById('bg-own');
  if (own) own.onchange = async () => {
    const f = own.files && own.files[0]; if (!f) return;
    try {
      const img = await new Promise((ok, no) => { const i = new Image(); i.onload = () => ok(i); i.onerror = no; i.src = URL.createObjectURL(f); });
      const k = Math.min(1, 1400 / Math.max(img.width, img.height)), c = document.createElement('canvas');
      c.width = Math.round(img.width * k); c.height = Math.round(img.height * k);
      c.getContext('2d').drawImage(img, 0, 0, c.width, c.height); URL.revokeObjectURL(img.src);
      let q = 0.8, url = c.toDataURL('image/jpeg', q);
      while (url.length > 900e3 && q > 0.4) { q -= 0.1; url = c.toDataURL('image/jpeg', q); }
      localStorage.setItem('mm.bgOwn', url); LS.set('bgPin', 99); applyTheme(); toast('Background set'); render();
    } catch (e) { toast('Couldn’t use that photo – try another one'); }
  };
  const del = document.getElementById('bg-own-del');
  if (del) del.onclick = () => { localStorage.removeItem('mm.bgOwn'); if (bgPin() === 99) LS.del('bgPin'); applyTheme(); render(); };
  $('lk-save').onclick = async () => {
    const a = $('lk-new').value, b = $('lk-new2').value;
    if (!/^\d{4,6}$/.test(a)) { toast('PIN must be 4 to 6 digits'); return; }
    if (a !== b) { toast('The two PINs don’t match'); return; }
    await setPin(a); toast('App lock on'); render();
  };
  if ($('lk-off')) $('lk-off').onclick = () => { if (!confirmInline($('lk-off'))) return; LS.del('lock'); toast('App lock off'); render(); };
  if ($('lk-bio')) $('lk-bio').onclick = async () => { try { if (await addBio()) toast(BIO + ' unlock on'); } catch (e) { toast('Not set up – ' + (e.name === 'NotAllowedError' ? 'cancelled' : 'not supported here')); } render(); };
  if ($('lk-bio-off')) $('lk-bio-off').onclick = () => { const c = lockCfg(); c.bio = null; LS.set('lock', c); render(); };
  if ($('lk-after')) $('lk-after').onchange = e => { LS.set('lockAfter', Number(e.target.value)); toast('Saved'); render(); };
}
const BG_N = 12;
function bgWeek(d = new Date()) {   // ISO week number, so the picture changes every Monday
  const t = new Date(Date.UTC(d.getFullYear(), d.getMonth(), d.getDate())), day = t.getUTCDay() || 7;
  t.setUTCDate(t.getUTCDate() + 4 - day);
  const w = Math.ceil(((t - Date.UTC(t.getUTCFullYear(), 0, 1)) / 864e5 + 1) / 7);
  return (t.getUTCFullYear() * 53 + w) % BG_N;
}
function bgOwn() { try { return localStorage.getItem('mm.bgOwn') || ''; } catch (e) { return ''; } }
function bgPin() { const n = Number(LS.get('bgPin', 0)); return n === 99 ? (bgOwn() ? 99 : 0) : n >= 1 && n <= BG_N ? n : 0; }
function bgNow() { return bgPin() || bgWeek() + 1; }
function applyTheme() {
  const t = LS.get('theme2', 'sky'), sky = t === 'sky',
    light = sky || t === 'light' || (t === 'auto' && window.matchMedia && matchMedia('(prefers-color-scheme: light)').matches);
  const h = document.documentElement;
  h.dataset.theme = light ? 'light' : 'dark';
  const hr = new Date().getHours(), night = sky && LS.get('nightLook', 'auto') !== 'off' && (hr >= 19 || hr < 6);
  if (night) h.dataset.theme = 'dark';
  h.classList.toggle('sky', sky); h.classList.toggle('night', night);
  let el = document.getElementById('sky-bg');
  if (sky) {
    if (!el) { el = document.createElement('div'); el.id = 'sky-bg'; el.setAttribute('aria-hidden', 'true'); document.body.prepend(el); }
    el.style.backgroundImage = bgPin() === 99 ? `url(${bgOwn()})` : night ? `url(bg/n${String(bgWeek() % 4 + 1).padStart(2, '0')}.jpg?v=1)` : `url(bg/${String(bgNow()).padStart(2, '0')}.jpg?v=1)`;
  } else if (el) el.remove();
  const m = document.querySelector('meta[name=theme-color]'); if (m) m.content = night ? '#0f1c22' : sky ? '#dce8ea' : light ? '#f4f6f9' : '#0d0f12';
}

/* ======================================================================
   Net worth tab: everything you have minus what you owe
   ====================================================================== */
function worthNow() {
  const banks = bankAccounts(), bankTot = banks.reduce((x, a) => x + a.bal, 0), x = inv() || {};
  const epf = x.epf || {}, ppf = x.ppf || {};
  const hs = invHoldings().filter(h => h.units > 1e-6), isStock = h => /stock|share|etf/i.test(h.type || '') || (h.code && !/^\d+$/.test(h.code));
  const stocks = hs.filter(isStock), funds = hs.filter(h => !isStock(h));
  const sum = (l, f) => l.reduce((a, h) => a + (Number(h[f]) || 0), 0);
  const raw = l => { const c = sheetRowRaw('Savings Schemes', l); return c ? num(c[2]) || 0 : 0; };
  const typedSav = ((state.docs && state.docs.others) || []).filter(o => o.type === 'Savings account').reduce((a, o) => a + (Number(o.value || o.invested) || 0), 0);
  const fd = raw('Fixed deposits'), otherX = raw('Other schemes'), other = Math.max(0, otherX - Math.min(otherX, typedSav));   // Excel copies typed savings accounts into Other schemes; they're already in Banks here
  const lastNum = c => { for (const t of (c || []).slice(1).reverse()) { const v = num(t); if (v) return v; } return 0; };
  const owe = lastNum(sheetRowCells('Balances', 'Liabilities total'));
  const loans = sheetRowCells('Balances', 'Loans outstanding'), cards = sheetRowCells('Balances', 'Credit card dues');
  const epfV = Number(epf.value) || 0, ppfV = Number(ppf.balance) || 0;
  const have = [
    { k: 'banks', name: 'Banks', v: bankTot, sub: `${banks.filter(a => a.type === 'Bank').length} accounts`, tab: 'balance' },
    { k: 'epf', name: 'EPF', v: epfV, sub: epf.epfPassbook != null ? `EPF ${inr(epf.epfPassbook)} + EPS pension ${inr(epf.epsTotal || 0)}${epf.asOf ? ' · ' + fDay(pDate(epf.asOf)) : ''}` : '', tab: 'pfedit' },
    { k: 'ppf', name: 'PPF', v: ppfV, sub: ppf.updated ? fDay(pDate(ppf.updated)) : '', tab: 'pfedit' },
    { k: 'mf', name: 'Mutual funds', v: sum(funds, 'value'), sub: `${funds.length} funds · invested ${inr(sum(funds, 'invested'))}`, gain: sum(funds, 'value') - sum(funds, 'invested'), tab: 'holdings' },
    { k: 'st', name: 'Stocks', v: sum(stocks, 'value'), sub: `${stocks.length} stocks · invested ${inr(sum(stocks, 'invested'))}`, gain: sum(stocks, 'value') - sum(stocks, 'invested'), tab: 'holdings' },
    { k: 'fd', name: 'Fixed deposits', v: fd, tab: 'others' }, { k: 'oth', name: 'Other schemes', v: other, tab: 'others' },
  ].filter(r => r.v || ['banks', 'epf', 'ppf', 'mf', 'st'].includes(r.k));
  const total = have.reduce((a, r) => a + r.v, 0);
  let loanOwe = lastNum(loans), owe2 = owe;
  if (loansPending()) { const lt = allLoans().reduce((a, l) => a + l.owed, 0); owe2 = owe - loanOwe + lt; loanOwe = lt; }
  let cardOwe = lastNum(cards); const cl = (state.docs && state.docs.ccards) || [];
  if (cl.length) { const t = cl.reduce((a, c) => a + (Number(c.outstanding) || 0), 0); owe2 = owe2 - cardOwe + t; cardOwe = t; }
  return { have, total, owe: owe2, loans: loanOwe, cards: cardOwe, net: total - owe2, banks };
}
function viewWorth() {
  if (!state.data) return '<div class="empty">Waiting for figures from Excel.</div>';
  const w = worthNow(), max = Math.max(1, ...w.have.map(r => r.v));
  return `<section class="hero"><p class="hero-k" style="margin-top:0">Net worth</p><h2 class="hero-v num">${inr(w.net)}</h2>
      <p class="hero-s" style="margin:-6px 0 0">${inr(w.total)} you have − ${inr(w.owe)} you owe</p></section>
    <section class="sec box"><div class="sec-h"><h3>What you have</h3><span class="small num">${inr(w.total)}</span></div>
      ${w.have.map(r => `<button class="worth-row" data-gotab="${r.tab}"><span class="wr-t"><b>${esc(r.name)}</b>${r.sub ? `<small>${esc(r.sub)}</small>` : ''}</span>
        <span class="wr-v"><b class="num">${inr(r.v)}</b>${r.gain != null && r.v ? `<small class="${r.gain >= 0 ? 'good' : 'bad'}">${r.gain >= 0 ? '+' : '−'}${inr(Math.abs(r.gain))}</small>` : `<small>${w.total ? Math.round(r.v / w.total * 100) : 0}%</small>`}</span>
        <i class="wr-bar" style="width:${(r.v / max * 100).toFixed(1)}%"></i></button>`).join('')}</section>
    <section class="sec box"><div class="sec-h"><h3>What you owe</h3><span class="small num">${inr(w.owe)}</span></div>
      <button class="worth-row" data-gotab="loans"><span class="wr-t"><b>Loans</b></span><span class="wr-v"><b class="num">${inr(w.loans)}</b></span></button>
      <button class="worth-row" data-gotab="ccards"><span class="wr-t"><b>Credit card dues</b><small>${((state.docs && state.docs.ccards) || []).length ? `${state.docs.ccards.length} cards` : 'Add your cards to track them'}</small></span><span class="wr-v"><b class="num">${inr(w.cards)}</b></span></button></section>
    <button class="strip" data-gotab="efund"><span class="strip-i">🛟</span><span class="strip-t"><span>Emergency fund</span><b class="num">${inr(efHaveNow())}</b></span><span class="strip-a">Update ›</span></button>
    ${viewMilestones(w)}
    ${viewNetWorthChart()}
    ${viewSavingsRate()}
    ${viewForecast()}
    <p class="small muted" style="margin:0 4px 16px">Banks are the last statement balances; funds and stocks use today’s prices; EPF and PPF are your passbook figures. The EPS pension part of EPF is paid as a monthly pension, not as cash.</p>`;
}
/* ======================================================================
   Credit cards: limit, what you owe, due date – typed in or read from a screenshot (on the phone, nothing uploaded)
   ====================================================================== */
const CC_BANKS = ['HDFC', 'ICICI', 'SBI', 'Axis', 'Kotak', 'IDFC', 'AU', 'OneCard', 'Amex', 'American Express', 'RBL', 'Yes', 'IndusInd', 'Federal', 'Scapia', 'Jupiter', 'Slice', 'Uni', 'Standard Chartered', 'HSBC', 'BOB', 'Bank of Baroda', 'Tata Neu', 'Amazon Pay', 'Flipkart', 'Swiggy', 'Airtel'];
function ccDays(d) { const x = pDate(d); return x ? Math.round((x - dayOnly(new Date())) / DAY) : null; }
function viewCards() {
  const list = (state.docs.ccards || []).slice(), ed = state.ccEdit, sum = f => list.reduce((a, c) => a + (Number(c[f]) || 0), 0);
  const owe = sum('outstanding'), lim = sum('limit'), use = lim ? owe / lim : 0;
  const cap = sum('budget'), capPlan = Number(((state.plan || {}).limits || {})['Credit Card Bills']) || 0;
  const form = c => `<section class="card"><h2 style="margin-top:0">${ed.isNew ? 'Add a card' : 'Update ' + esc(c.name || 'card')}</h2>
      ${ed.fromShot ? `<p class="small ${ed.found ? 'good' : 'warn'}" style="margin:0 0 8px">${ed.found ? 'Read from your screenshot – check the numbers, then save.' : 'Couldn’t read much from that screenshot – fill in the rest.'}</p>` : ''}
      ${ed.fromShot && (state.docs.ccards || []).length ? `<label class="f" for="cc-which">Which card is this?</label><select class="inp" id="cc-which">${(state.docs.ccards || []).map((x, k) => `<option value="${k}" ${!ed.isNew && ed.i === k ? 'selected' : ''}>${esc(x.name)}${x.last4 ? ' •• ' + esc(x.last4) : ''}</option>`).join('')}<option value="new" ${ed.isNew ? 'selected' : ''}>A new card</option></select>` : ''}
      <label class="f" for="cc-name">Card name</label><input class="inp" id="cc-name" value="${esc(c.name || '')}" placeholder="HDFC Millennia">
      <label class="f" for="cc-last4">Last 4 digits (optional)</label><input class="inp num" id="cc-last4" inputmode="numeric" maxlength="4" value="${esc(c.last4 || '')}" placeholder="1234">
      <div class="row2"><div><label class="f" for="cc-limit">Credit limit (₹)</label><input class="inp num" id="cc-limit" inputmode="decimal" value="${esc(c.limit ?? '')}"></div>
      <div><label class="f" for="cc-out">You owe now (₹)</label><input class="inp num" id="cc-out" inputmode="decimal" value="${esc(c.outstanding ?? '')}"></div></div>
      <div class="row2"><div><label class="f" for="cc-budget">Monthly spend limit (₹)</label><input class="inp num" id="cc-budget" inputmode="decimal" value="${esc(c.budget ?? '')}" placeholder="12000"></div>
      <div><label class="f" for="cc-use">Use this card for</label><input class="inp" id="cc-use" value="${esc(c.useFor || '')}" placeholder="Groceries, food"></div></div>
      <label class="f" for="cc-fixed">Fixed bills on this card</label><input class="inp" id="cc-fixed" value="${esc(c.fixed || '')}" placeholder="Electricity 1400, Wi-Fi 1000">
      <label class="f" for="cc-tip">Tip (what to remember)</label><input class="inp" id="cc-tip" value="${esc(c.tip || '')}" placeholder="e.g. No 5% on flights">
      <label class="f" for="cc-stmt">Statement day (1–31)</label><input class="inp num" id="cc-stmt" inputmode="numeric" value="${esc(c.stmt ?? '')}" placeholder="e.g. 18 – printed on your card statement">
      <div class="row2"><div><label class="f" for="cc-min">Minimum due (₹)</label><input class="inp num" id="cc-min" inputmode="decimal" value="${esc(c.minDue ?? '')}"></div>
      <div><label class="f" for="cc-dueday">Due day each month (1–31)</label><input class="inp num" id="cc-dueday" inputmode="numeric" value="${esc(cardDueDay(c) ?? '')}" placeholder="e.g. 5"></div></div>
      <p class="small muted" style="margin:4px 0 0">Same day every month. When the bill is paid (or the day passes) the app clears what you owed and moves to next month’s date.</p>
      <button class="primary" id="cc-save">Save</button>
      ${ed.isNew ? '' : '<button class="secondary" id="cc-del" style="color:var(--bad)">Delete card</button>'}
      <button class="secondary" id="cc-cancel">Cancel</button></section>`;
  if (ed) return form(ed.item);
  if (state.swipeFor != null) return viewSwipeForm();
  return `${viewCardPayPrompts()}<section class="hero"><p class="hero-k" style="margin-top:0">You owe on cards</p><h2 class="hero-v num">${inr(owe)}</h2>
      <p class="hero-s" style="margin:-6px 0 0">${list.length} card${list.length === 1 ? '' : 's'} · limit ${inr(lim)} · ${Math.round(use * 100)}% used</p>
      ${lim ? `<div class="cc-bar"><i style="width:${Math.min(100, use * 100).toFixed(1)}%;background:${use > .3 ? 'var(--warn)' : 'var(--good)'}"></i></div>` : ''}
      ${cap || capPlan ? `<p class="hero-s" style="margin:8px 0 0">Monthly card limit <b class="num">${inr(cap || capPlan)}</b>${cap && list.some(c => c.budget) ? ' · ' + list.filter(c => c.budget).map(c => `${esc(c.name)} ${inr(c.budget)}`).join(' · ') : ''}${owe > (cap || capPlan) ? ' · <span class="bad">you owe more than a month’s limit</span>' : ''}</p>` : ''}</section>
    ${viewCardAside(true)}
    ${viewCardScore(list)}
    <div class="row2"><label class="secondary cc-shot" style="margin:0">📷 From screenshot<input type="file" id="cc-file" accept="image/*" hidden></label><button class="primary" id="cc-add" style="margin:0">＋ Add card</button></div>
    <p class="small muted" style="margin:6px 4px 12px">A screenshot of the card page in your bank or CRED app. It’s read on this phone – the picture isn’t uploaded anywhere.</p>
    ${state.ccBusy ? `<p class="small" style="margin:0 4px 12px">${esc(state.ccBusy)}</p>` : ''}
    ${list.map((c, i) => { const l = Number(c.limit) || 0, o = Number(c.outstanding) || 0, u = l ? o / l : 0, dd = c.dueDate ? ccDays(c.dueDate) : null;
      return `<section class="sec box"><div class="sec-h"><h3>${esc(c.name || 'Card')}${c.last4 ? ` <span class="small muted">•• ${esc(c.last4)}</span>` : ''}</h3><button class="edit-btn" data-cc-edit="${i}"><svg class="eb-i" viewBox="0 0 24 24" width="14" height="14" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M4 20h4L19 9l-4-4L4 16v4z"/><path d="M14 6l4 4"/></svg>Update</button></div>
        <div class="kv"><span>You owe<br><button class="linkbtn" data-swipe="${i}" style="font-size:12px;padding:0">＋ Swipe</button></span><b class="num">${inr(o)}</b></div>
        ${c.budget ? `<div class="kv"><span>Monthly limit${c.useFor ? ' · ' + esc(c.useFor) : ''}</span><span class="num ${o > c.budget ? 'bad' : ''}">${inr(c.budget)}${o > c.budget ? ` · ${inr(o - c.budget)} over` : ''}</span></div>` : ''}
        ${(() => { const fx = cardFixed(c), ft = fx.reduce((a, x) => a + x.amt, 0); return fx.length ? `<div class="kv"><span>Fixed bills on this card<br><span class="small muted">${fx.map(x => `${esc(x.name)} ${inr(x.amt)}`).join(' · ')}</span></span><span class="num">${inr(ft)}${c.budget ? `<br><span class="small ${c.budget - ft > 0 ? 'good' : 'bad'}">${inr(Math.max(0, c.budget - ft))} left for the rest</span>` : ''}</span></div>` : ''; })()}
        ${c.tip ? `<p class="small muted" style="margin:6px 0 2px">💡 ${esc(c.tip)}</p>` : ''}
        <div class="kv"><span>Limit · available</span><span class="num">${inr(l)} · ${inr(Math.max(0, l - o))}</span></div>
        ${c.dueDate ? `<a class="linkbtn" href="${esc(calLink(c))}" target="_blank" rel="noopener">📅 Add monthly due date to Google Calendar</a>` : ''}
        ${l ? `<div class="cc-bar sm"><i style="width:${Math.min(100, u * 100).toFixed(1)}%;background:${u > .3 ? 'var(--warn)' : 'var(--good)'}"></i></div>` : ''}
        ${c.dueDate ? `<div class="kv"><span>Due ${esc(fDay(pDate(c.dueDate)))}${c.minDue ? ` · minimum ${inr(c.minDue)}` : ''}<br><button class="linkbtn" data-cc-paid="${i}" style="font-size:12px">✓ Paid this bill</button></span><span class="${dd != null && dd < 0 ? 'bad' : dd != null && dd <= 3 ? 'warn' : 'muted'}">${dd == null ? '' : dd < 0 ? `${-dd} days late` : dd === 0 ? 'today' : `in ${dd} days`}</span></div>` : ''}
        <p class="small muted" style="margin:6px 0 0">Updated ${c.updated ? esc(fDay(pDate(c.updated))) : '–'}${u > .3 ? ' · using more than 30% of the limit can lower your credit score' : ''}</p></section>`; }).join('') || '<div class="empty">No cards yet. Add one, or pick a screenshot of the card page in your bank or CRED app.</div>'}`;
}
async function ocrImage(file) {
  if (!window.Tesseract) await new Promise((ok, bad) => { const sc = document.createElement('script'); sc.src = 'https://cdn.jsdelivr.net/npm/tesseract.js@5/dist/tesseract.min.js'; sc.onload = ok; sc.onerror = () => bad(new Error('Couldn’t load the reader – check your internet')); document.head.appendChild(sc); });
  const r = await window.Tesseract.recognize(file, 'eng');
  return r && r.data ? r.data.text : '';
}
/* Picks card figures out of OCR text: total due / outstanding, credit limit, available limit, minimum due, due date, bank, last 4 digits */
function parseCardText(t) {
  const lines = String(t).split(/\n+/).map(l => l.trim()).filter(Boolean), out = {};
  const amt = s => { const m = String(s).replace(/[oO](?=\d)/g, '0').match(/(?:₹|rs\.?|inr|z|%)?\s*(\d{1,3}(?:,\d{2,3})+(?:\.\d{1,2})?|\d+\.\d{1,2}|\d{3,})/i); return m ? Number(m[1].replace(/,/g, '')) : null; };
  const near = (re, not) => { for (let i = 0; i < lines.length; i++) if (re.test(lines[i]) && !(not && not.test(lines[i]))) { const a = amt(lines[i].replace(re, '')); if (a != null) return a; for (let j = i + 1; j <= i + 2 && j < lines.length; j++) { const b = amt(lines[j]); if (b != null) return b; } } return null; };
  out.outstanding = near(/total (amount )?(due|outstanding)|outstanding( amount| balance)?|current (balance|outstanding|due)|amount due|total due|balance due|you owe/i, /min(imum)?\.? /i);
  out.limit = near(/(total |overall )?credit limit|card limit|total limit|^limit/i, /avail|avl|remaining|unused/i);
  const avail = near(/available (credit )?(limit|balance)?|avl\.? limit/i);
  out.minDue = near(/min(imum)?\.? (amount )?due|min\.? due/i);
  if (!out.limit && avail != null && out.outstanding != null) out.limit = avail + out.outstanding;
  if (out.outstanding == null && avail != null && out.limit) out.outstanding = Math.max(0, out.limit - avail);
  const MONS = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec'];
  for (let i = 0; i < lines.length && !out.dueDate; i++) if (/due (date|by|on)|pay by|payment due/i.test(lines[i])) {
    const s = lines.slice(i, i + 2).join(' ');
    let m = s.match(/(\d{1,2})[\s\-\/.]*([A-Za-z]{3})[a-z]*[\s,\-\/.]*(\d{2,4})?/);
    if (m && MONS.includes(m[2].toLowerCase())) { const y = m[3] ? (m[3].length === 2 ? 2000 + Number(m[3]) : Number(m[3])) : new Date().getFullYear(); out.dueDate = `${y}-${String(MONS.indexOf(m[2].toLowerCase()) + 1).padStart(2, '0')}-${String(m[1]).padStart(2, '0')}`; break; }
    m = s.match(/(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{2,4})/);
    if (m) { const y = m[3].length === 2 ? 2000 + Number(m[3]) : Number(m[3]); out.dueDate = `${y}-${String(m[2]).padStart(2, '0')}-${String(m[1]).padStart(2, '0')}`; }
  }
  const all = lines.join(' '), bank = CC_BANKS.find(b => new RegExp('\\b' + b + '\\b', 'i').test(all)); if (bank) out.bank = bank;
  const l4 = all.match(/(?:x{2,}|\*{2,}|•{2,}|X{2,}|ending( in)?|\.{3,})\s*(\d{4})\b/i); if (l4) out.last4 = l4[2];
  return out;
}
function bindCards() {
  const $ = id => document.getElementById(id), list = state.docs.ccards || (state.docs.ccards = []);
  const add = $('cc-add'); if (add) add.onclick = () => { state.ccEdit = { isNew: true, item: { id: uid('cc') } }; render(); };
  bindCardPayPrompts();
  document.querySelectorAll('[data-cc-edit]').forEach(b => b.onclick = () => { state.ccEdit = { isNew: false, i: Number(b.dataset.ccEdit), item: { ...list[Number(b.dataset.ccEdit)] } }; render(); });
  const f = $('cc-file'); if (f) f.onchange = () => { const file = f.files && f.files[0]; if (file) cardFromShot(file); };
  const pick = $('cc-which'); if (pick) pick.onchange = () => { const e = state.ccEdit, v = pick.value;
    if (v === 'new') { e.isNew = true; e.i = -1; e.item = Object.assign({ id: uid('cc'), name: e.guess ? e.guess + ' card' : '' }, e.read); }
    else { e.isNew = false; e.i = Number(v); e.item = Object.assign({ ...list[e.i] }, e.read); }
    render(); };
  const sv = $('cc-save'); if (sv) sv.onclick = async () => {
    const e = state.ccEdit, it = e.item, n = id => { const v = $(id).value.replace(/[,₹\s]/g, ''); return v === '' ? null : Number(v); };
    it.name = $('cc-name').value.trim(); it.last4 = $('cc-last4').value.replace(/\D/g, '').slice(0, 4);
    if ($('cc-last4').value.replace(/\D/g, '').length > 4) { toast('Only the last 4 digits, please – never the full card number'); return; }
    it.limit = n('cc-limit'); it.outstanding = n('cc-out'); it.minDue = n('cc-min'); it.budget = n('cc-budget'); it.useFor = $('cc-use').value.trim(); it.fixed = $('cc-fixed').value.trim(); it.tip = $('cc-tip').value.trim(); { const dd = Math.round(Number($('cc-dueday').value)); it.dueDay = dd >= 1 && dd <= 31 ? dd : null; it.dueDate = it.dueDay ? ymdOf(cardNextDue(it)) : ''; } { const sd = Math.round(Number($('cc-stmt').value)); it.stmt = sd >= 1 && sd <= 31 ? sd : null; } it.updated = isoToday();
    if (!it.name) { toast('Enter the card name'); return; }
    const old = list.slice(); if (e.isNew) list.push(it); else list[e.i] = it;
    try { await saveDoc('ccards', `${e.isNew ? 'Add' : 'Update'} card ${it.name}`); state.ccEdit = null; toast('Saved'); render(); }
    catch (err) { state.docs.ccards = old; toast(err.message || 'Couldn’t reach GitHub – try again'); }
  };
  const del = $('cc-del'); if (del) del.onclick = async () => { if (!confirmInline(del)) { del.textContent = 'Tap again to delete'; return; }
    const old = list.slice(); list.splice(state.ccEdit.i, 1);
    try { await saveDoc('ccards', 'Delete card'); state.ccEdit = null; toast('Deleted'); render(); } catch (err) { state.docs.ccards = old; toast(err.message || 'Couldn’t reach GitHub'); } };
  const cc = $('cc-cancel'); if (cc) cc.onclick = () => { state.ccEdit = null; render(); };
}
/* ======================================================================
   Automatic EMIs: a loan EMI in the bank statement lowers "EMIs left" by one (once per payment)
   ====================================================================== */
async function autoEmi() {
  if (isViewer() || (state.cfg && state.cfg.viewOnly) || !state.data) return;
  const saved = state.loansSaved, since = (saved && (saved.emiSince || String(saved.savedAt || '').slice(0, 10))) || LS.get('emiSince', null);
  if (!since) { LS.set('emiSince', isoToday()); return; }                 // first run: only payments from today on
  const seen = new Set((saved && saved.emiSeen) || []), all = allLoans(), act = all.filter(l => !l.cleared && l.emi > 0 && l.left > 0);
  if (!act.length) return;
  const words = l => String(l.name).toLowerCase().replace(/[^a-z ]/g, ' ').split(/\s+/).filter(w => w.length > 3 && !['loan', 'bank', 'first', 'finance'].includes(w));
  const ALIAS = { 'credit saison': ['creditsaison', 'kisetsu'], 'fibe': ['earlysalary', 'fibe'], 'kreditbee': ['kreditbee', 'krazybee'], 'groww credit': ['groww'] };
  const pays = tbl('AppRecent').filter(t => t.Type === 'Expenses' && /loan|emi/i.test(t.Category || '') && String(t.Date).slice(0, 10) > since);
  const list = all.map(l => ({ ...l })), newSeen = [], notes = [];
  for (const t of pays) {
    const amt = Number(t.Amount) || 0, det = String(t.Details || '').toLowerCase().replace(/\s+/g, ''), key = `${String(t.Date).slice(0, 10)}|${amt}|${det.slice(0, 30)}`;
    if (seen.has(key)) continue;
    const near = act.filter(l => Math.abs(amt - l.emi) <= Math.max(2, l.emi * 0.02));
    let hit = near.filter(l => (ALIAS[l.name.toLowerCase()] || words(l)).some(w => det.includes(w.replace(/\s+/g, ''))));
    if (!hit.length && near.length === 1) hit = near;
    if (hit.length !== 1) continue;
    const L = list.find(x => x.name === hit[0].name); if (!(L.left > 0)) continue;
    L.left -= 1; if (!L.left) L.cleared = true; newSeen.push(key);
    notes.push(`${L.name}: EMI of ${inr(amt)} on ${fDay(pDate(String(t.Date).slice(0, 10)))} – ${L.left ? L.left + ' left' : 'loan cleared'}`);
  }
  if (!newSeen.length) return;
  await saveLoans(list, 'EMIs from bank statement', newSeen);
  toast(notes.length === 1 ? notes[0] : `${notes.length} EMIs found in your bank statement – loans updated`);
}

/* ======================================================================
   Card bills: payments to cards in the bank statement, matched to a card in one tap
   ====================================================================== */
function cardPayments() {
  const cards = ((state.docs && state.docs.ccards) || []).filter(c => Number(c.outstanding) > 0 && c.updated);
  if (!cards.length) return [];
  const seen = new Set(((state.docs.ccards) || []).flatMap(c => c.seenPays || [])), from = cards.map(c => c.updated).sort()[0];
  return tbl('AppRecent').filter(t => t.Type === 'Expenses' && String(t.Date).slice(0, 10) >= from
      && (/credit card/i.test(t.Category || '') || /cred club|cred\.cl|creditcard|credit card|cc pay|card payment|billdesk.*card/i.test(t.Details || '')))
    .map(t => { const amt = Number(t.Amount) || 0, d = String(t.Date).slice(0, 10), det = String(t.Details || ''), key = `${d}|${amt}|${det.replace(/\s+/g, '').slice(0, 30)}`;
      const match = cards.filter(c => d >= c.updated && (String(c.name).toLowerCase().split(/\s+/).some(w => w.length > 2 && det.toLowerCase().includes(w)) || Math.abs(amt - c.outstanding) <= Math.max(5, c.outstanding * 0.02)));
      return { key, amt, d, det, cards: cards.filter(c => d >= c.updated), suggest: match.length === 1 ? match[0].id : null }; })
    .filter(p => !seen.has(p.key) && p.cards.length);
}
function viewCardPayPrompts() {
  const ps = cardPayments(); if (!ps.length) return '';
  return `<section class="sec box"><div class="sec-h"><h3>Card bills paid – which card?</h3></div>
    ${ps.slice(0, 5).map((p, i) => `<div class="cc-pay"><p style="margin:0 0 6px"><b class="num">${inr(p.amt)}</b> on ${esc(fDay(pDate(p.d)))}<br><span class="small muted">${esc(p.det.replace(/^bank:\s*/, '').slice(0, 70))}</span></p>
      <div class="cc-pay-b">${p.cards.map(c => `<button class="${p.suggest === c.id ? 'edit-btn' : 'secondary'}" data-ccpay="${i}" data-card="${esc(c.id)}">${esc(c.name)}</button>`).join('')}<button class="linkbtn" data-ccpay-no="${i}">Not a card bill</button></div></div>`).join('')}
    <p class="small muted" style="margin:6px 0 0">Choosing a card lowers what you owe on it by the amount paid.</p></section>`;
}
function bindCardPayPrompts() {
  const ps = cardPayments(), list = state.docs.ccards || [];
  const save = async (msg, ok) => { try { await saveDoc('ccards', msg); toast(ok); render(); } catch (e) { toast(e.message || 'Couldn’t reach GitHub – try again'); } };
  document.querySelectorAll('[data-ccpay]').forEach(b => b.onclick = () => { const p = ps[Number(b.dataset.ccpay)], c = list.find(x => x.id === b.dataset.card); if (!p || !c) return;
    c.outstanding = Math.max(0, Math.round(((Number(c.outstanding) || 0) - p.amt) * 100) / 100); c.lastPaid = p.d; (c.seenPays || (c.seenPays = [])).push(p.key);
    { const due = cardDueDay(c) ? cardNextDue(c) : null, pd = pDate(p.d); if (due && pd && (due - pd) / DAY <= 20 && !(c.outstanding > 0)) cardMarkPaid(c); }
    save(`Card paid: ${c.name}`, c.outstanding ? `${c.name}: ${inr(c.outstanding)} still to pay` : `${c.name} paid in full`); });
  document.querySelectorAll('[data-ccpay-no]').forEach(b => b.onclick = () => { const p = ps[Number(b.dataset.ccpayNo)]; if (!p) return;
    list.forEach(c => { (c.seenPays || (c.seenPays = [])).push(p.key); }); save('Not a card bill', 'Ignored'); });
}

/* ======================================================================
   Capital gains: every sell matched to its buys (oldest first), split short / long term, by financial year
   Rules (Budget 2024, unchanged in Budget 2026): listed shares and equity funds held more than 12 months are
   long-term – 12.5% above ₹1.25 lakh a year; short-term 20%. Sells before 23 Jul 2024: 10% above ₹1 lakh / 15%.
   Debt funds bought from April 2023: taxed at your slab rate.
   ====================================================================== */
const fyOf = d => { const [y, m] = String(d).split('-').map(Number); const s = m >= 4 ? y : y - 1; return `${s}-${String((s + 1) % 100).padStart(2, '0')}`; };
const plusYear = d => { const [y, m, dd] = String(d).slice(0, 10).split('-'); return `${Number(y) + 1}-${m}-${dd}`; };
function platformOf(r) {
  const k = `${String(r.date).slice(0, 10)}|${String(r.name).toLowerCase()}|${Number(r.units).toFixed(3)}`;
  const m = (state.plats && state.plats.rows || []).find(x => `${x.date}|${String(x.name).toLowerCase()}|${Number(x.units).toFixed(3)}` === k);
  return (m && m.platform) || r.platform || '';
}
/* Every sale with the buys it used up. Units go oldest-first within the same platform (each platform is its own folio),
   then from other platforms only if that platform runs out. Each row is one sale, split into long- and short-term parts. */
function realisedGains() {
  const typeOf = {}; invHoldings().forEach(h => { typeOf[h.name.toLowerCase()] = h.type || ''; });
  const log = tradeLog().filter(r => !r.empty && !r.deleting && Number(r.units) > 0).map(r => ({ ...r, plat: platformOf(r) || 'Other' }))
    .sort((a, b) => String(a.date).localeCompare(String(b.date)) || (a.side === 'Buy' ? -1 : 1) - (b.side === 'Buy' ? -1 : 1));
  const lots = {}, sales = [];
  for (const r of log) {
    const k = String(r.name).toLowerCase(), d = String(r.date).slice(0, 10), debt = /debt|gilt|liquid|bond/i.test((typeOf[k] || '') + ' ' + r.name);
    if (r.side === 'Buy') { (lots[k] || (lots[k] = [])).push({ date: d, units: Number(r.units), cost: Number(r.amount) || 0, plat: r.plat }); continue; }
    const units = Number(r.units), per = (Number(r.amount) || 0) / units, sale = { sell: d, name: r.name, plat: r.plat, units, proceeds: Number(r.amount) || 0, debt,
      lt: { units: 0, proceeds: 0, cost: 0 }, st: { units: 0, proceeds: 0, cost: 0 }, missing: 0, buys: [] };
    let u = units;
    const pool = () => (lots[k] || []).filter(l => l.units > 1e-9 && l.date <= d);
    for (const pass of [l => l.plat === r.plat, () => true]) {
      for (const l of pool().filter(pass)) {
        if (u <= 1e-9) break;
        const take = Math.min(u, l.units), c = l.cost * take / l.units, part = plusYear(l.date) < d ? sale.lt : sale.st;
        l.cost -= c; l.units -= take; u -= take; part.units += take; part.proceeds += per * take; part.cost += c;
        sale.buys.push({ date: l.date, units: take, term: part === sale.lt ? 'LT' : 'ST' });
      }
      lots[k] = (lots[k] || []).filter(l => l.units > 1e-9);
    }
    if (u > 1e-6) sale.missing = u;
    sales.push(sale);
  }
  return sales.map(x => ({ ...x, ltGain: x.lt.proceeds - x.lt.cost, stGain: x.st.proceeds - x.st.cost, gain: x.lt.proceeds - x.lt.cost + x.st.proceeds - x.st.cost }));
}
function gainsSummary(rows, fy) {
  const r = rows.filter(x => fyOf(x.sell) === fy), fyStart = Number(fy.slice(0, 4)), exempt = fyStart >= 2024 ? 125000 : 100000;
  const eq = r.filter(x => !x.debt), sum = f => eq.reduce((a, x) => a + f(x), 0);
  const st = sum(x => x.stGain), lt = sum(x => x.ltGain), debt = r.filter(x => x.debt).reduce((a, x) => a + x.gain, 0);
  const rate = (t, d) => t === 'LT' ? (d < '2024-07-23' ? 0.10 : 0.125) : (d < '2024-07-23' ? 0.15 : 0.20);
  const avg = t => { const g = eq.filter(x => (t === 'LT' ? x.ltGain : x.stGain) > 0); const tot = g.reduce((a, x) => a + (t === 'LT' ? x.ltGain : x.stGain), 0);
    return tot ? g.reduce((a, x) => a + (t === 'LT' ? x.ltGain : x.stGain) * rate(t, x.sell), 0) / tot : rate(t, '2099'); };
  let stNet = st, ltNet = lt, carry = 0;
  if (stNet < 0) { ltNet += stNet; stNet = 0; }
  if (ltNet < 0) { carry = -ltNet; ltNet = 0; }
  const ltTaxable = Math.max(0, ltNet - exempt), stTax = stNet * avg('ST') * 1.04, ltTax = ltTaxable * avg('LT') * 1.04;
  return { rows: r, st, lt, debt, stNet, ltNet, exempt, ltTaxable, carry, stTax, ltTax, tax: stTax + ltTax, missing: r.filter(x => x.missing > 1e-6).length, proceeds: r.reduce((a, x) => a + x.proceeds, 0) };
}
function harvestPlan(fy) {
  const g = gainsSummary(realisedGains(), fy), room = Math.max(0, g.exempt - g.ltNet), out = [];
  let left = room;
  for (const x of longTermWatch().filter(x => x.gain > 0).sort((a, b) => b.gain - a.gain)) {
    if (left <= 0) break;
    const share = Math.min(1, left / x.gain), units = x.units * share;
    out.push({ name: x.h.name, units, gain: x.gain * share, value: (x.value || 0) * share, all: share >= 0.999, isFund: /^\d+$/.test(x.h.code || '') });
    left -= x.gain * share;
  }
  return { room, plan: out, used: room - Math.max(0, left), available: longTermWatch().reduce((a, x) => a + Math.max(0, x.gain || 0), 0) };
}
function viewGains() {
  const rows = realisedGains(), fys = [...new Set(rows.map(r => fyOf(r.sell)).concat([fyOf(isoToday())]))].sort().reverse();
  const fy = state.gainsFy && fys.includes(state.gainsFy) ? state.gainsFy : fys[0], g = gainsSummary(rows, fy), cur = fy === fyOf(isoToday());
  const sg = v => `<span class="num ${v >= 0 ? 'good' : 'bad'}">${v >= 0 ? '+' : '−'}${inr(Math.abs(v))}</span>`;
  const hv = cur ? harvestPlan(fy) : null;
  return `<section class="card noprint-pad"><div class="row2" style="align-items:end"><div><label class="f" for="g-fy">Financial year</label>
      <select class="inp" id="g-fy">${fys.map(f => `<option ${f === fy ? 'selected' : ''}>${f}</option>`).join('')}</select></div>
      <button class="secondary noprint" id="g-print" style="margin:0">Print / save PDF</button></div></section>
    <section class="hero"><p class="hero-k" style="margin-top:0">Capital gains, FY ${esc(fy)}</p><h2 class="hero-v num">${inr(g.st + g.lt + g.debt)}</h2>
      <p class="hero-s" style="margin:-6px 0 0">${g.rows.length} redemption${g.rows.length === 1 ? '' : 's'} · sold for ${inr(g.proceeds)}</p>
      <div class="hero-tiles"><div><span>Long-term</span><b class="num">${g.lt >= 0 ? '+' : '−'}${inr(Math.abs(g.lt))}</b></div><div><span>Short-term</span><b class="num">${g.st >= 0 ? '+' : '−'}${inr(Math.abs(g.st))}</b></div></div></section>
    <section class="sec box">
      <div class="kv"><span>Short-term (held 12 months or less)<br><span class="small muted">taxed at ${fy >= '2025' ? '20%' : '15% / 20%'}</span></span>${sg(g.st)}</div>
      <div class="kv"><span>Long-term (held more than 12 months)<br><span class="small muted">first ${inr(g.exempt)} tax-free, then 12.5%</span></span>${sg(g.lt)}</div>
      ${g.debt ? `<div class="kv"><span>Debt funds<br><span class="small muted">added to your income, slab rate</span></span>${sg(g.debt)}</div>` : ''}
      <div class="kv"><span>Long-term gain above the tax-free limit</span><span class="num">${inr(g.ltTaxable)}</span></div>
      <div class="kv"><span>Tax on short-term (20% + cess)</span><span class="num">${inr(g.stTax)}</span></div>
      <div class="kv"><span>Tax on long-term (12.5% above the limit + cess)</span><span class="num">${inr(g.ltTax)}</span></div>
      <div class="kv"><span><b>Estimated tax on these gains</b><br><span class="small muted">incl. 4% cess${g.debt ? ', excluding debt funds' : ''}</span></span><b class="num">${inr(g.tax)}</b></div>
      ${g.carry ? `<p class="small warn" style="margin:8px 0 0">Net loss of ${inr(g.carry)} – show it in your ITR to carry it forward for 8 years.</p>` : ''}
      ${g.missing ? `<p class="small warn" style="margin:8px 0 0">${g.missing} sale${g.missing === 1 ? '' : 's'} had no matching buy – add the older buys (Import) for a correct figure.</p>` : ''}
    </section>
    ${hv ? `<section class="sec box noprint"><div class="sec-h"><h3>Tax-free gains still available</h3></div>
      <p style="margin:0 0 8px">You can book <b class="num">${inr(hv.room)}</b> more long-term gain this year without tax${hv.available ? ` – you have <b class="num">${inr(hv.available)}</b> of long-term gain in your holdings now` : ''}.</p>
      ${hv.plan.length ? hv.plan.map(p => `<div class="kv"><span>${esc(p.name)}<br><span class="small muted">sell ${p.all ? 'all ' : ''}${fUnits(p.units)} ${p.isFund ? 'units' : 'shares'} held over a year (about ${inr(p.value)})</span></span><span class="num good">+${inr(p.gain)}</span></div>`).join('')
        + `<p class="small muted" style="margin:8px 0 0">Selling these and buying back straight away books ${inr(hv.used)} of gain tax-free and raises your cost, so less tax later. Do it before 31 March. Check exit loads on funds; brokerage and STT apply.</p>`
        : '<p class="small muted" style="margin:0">Nothing in long-term gain right now.</p>'}</section>` : ''}
    ${cur ? viewLossPlan(fy) : ''}
    <section class="sec box"><div class="sec-h"><h3>Each redemption</h3></div>
      ${g.rows.map(x => `<div class="gain-row"><div class="gr-h"><span><b>${esc(x.name.replace(/\s+(Fund|Direct|Growth).*$/i, ''))}</b><br><span class="small muted">${esc(fDay(pDate(x.sell)))} · ${esc(x.plat)} · ${fUnits(x.units)} units · ${inr(x.proceeds)}</span></span>${sg(x.gain)}</div>
        <div class="gr-s">${x.lt.units > 1e-9 ? `<span>Long-term ${fUnits(x.lt.units)} units <b class="num">${x.ltGain >= 0 ? '+' : '−'}${inr(Math.abs(x.ltGain))}</b></span>` : ''}${x.st.units > 1e-9 ? `<span>Short-term ${fUnits(x.st.units)} units <b class="num">${x.stGain >= 0 ? '+' : '−'}${inr(Math.abs(x.stGain))}</b></span>` : ''}${x.debt ? '<span>Debt fund – slab rate</span>' : ''}${x.missing > 1e-6 ? `<span class="warn">${fUnits(x.missing)} units: buy not found</span>` : ''}</div>
        <p class="small muted" style="margin:4px 0 0">Bought ${esc([...new Set(x.buys.map(b => fDay(pDate(b.date)).replace(/^\d+ /, '')))].join(', '))}</p></div>`).join('') || '<p class="small muted">No sales in this year.</p>'}</section>
    <p class="note">Worked out from your buys and sells: on each platform the oldest units are sold first, as fund houses do. Check with your broker’s capital gains statement before filing.</p>`;
}
function bindGains() {
  const f = document.getElementById('g-fy'); if (f) f.onchange = () => { state.gainsFy = f.value; render(); };
  const p = document.getElementById('g-print'); if (p) p.onclick = () => window.print();
}

/* ======================================================================
   Fund overlap: how much of your funds is the same companies (mfholdings.json from the weekly job)
   ====================================================================== */
function overlapData() {
  const m = state.mfh && state.mfh.funds; if (!m) return null;
  const norm = s => String(s).toLowerCase().replace(/&/g, ' ').replace(/\b(ltd|limited|the|co|company|corporation|corp|inc|and)\b\.?/g, ' ').replace(/[^a-z0-9]/g, '');
  const junk = /^(repo|treps|t-?bill|cblo|cash|net (current|receivable)|others|tri.?party|call money|reverse repo|margin|clearing|govt|government|gsec)/i;
  const hs = invHoldings().filter(h => h.units > 1e-6), funds = [], exp = {};
  for (const h of hs) {
    const f = m[h.code]; if (!f) continue;
    const w = {}; for (const [n, p] of f.holdings) if (!junk.test(n)) w[norm(n)] = { n, p: Number(p) || 0 };
    funds.push({ h, w });
    for (const [k, v] of Object.entries(w)) { const e = exp[k] || (exp[k] = { name: v.n, amt: 0, via: [] }); e.amt += (h.value || 0) * v.p / 100; e.via.push(h.name.replace(/\s+(Fund|Direct|Growth).*$/i, '')); }
  }
  for (const h of hs.filter(h => /stock|share|etf/i.test(h.type || '') && !/^\d+$/.test(h.code || ''))) { const k = norm(h.name), e = exp[k] || (exp[k] = { name: h.name, amt: 0, via: [] }); e.amt += h.value || 0; e.via.push('your shares'); }
  const pairs = [];
  for (let i = 0; i < funds.length; i++) for (let j = i + 1; j < funds.length; j++) {
    const a = funds[i], b = funds[j], common = Object.keys(a.w).filter(k => b.w[k]);
    const ov = common.reduce((s, k) => s + Math.min(a.w[k].p, b.w[k].p), 0);
    pairs.push({ a: a.h.name, b: b.h.name, ov, n: common.length, top: common.sort((x, y) => Math.min(b.w[y].p, a.w[y].p) - Math.min(b.w[x].p, a.w[x].p)).slice(0, 3).map(k => a.w[k].n) });
  }
  const total = hs.reduce((s, h) => s + (h.value || 0), 0);
  return { pairs: pairs.sort((x, y) => y.ov - x.ov), top: Object.values(exp).sort((x, y) => y.amt - x.amt).slice(0, 15), total, missing: hs.filter(h => /^\d+$/.test(h.code || '') && !m[h.code]).map(h => h.name), asOf: state.mfh.updatedAt };
}
function viewOverlap() {
  const o = overlapData();
  if (!o) return '<div class="empty">Fund portfolios haven’t been fetched yet – they update every Monday. Pull down to refresh in a while.</div>';
  const short = n => esc(n.replace(/\s+(Fund|Direct|Growth).*$/i, ''));
  return `<section class="sec box"><div class="sec-h"><h3>Same companies in two funds</h3></div>
      ${o.pairs.slice(0, state.ovAll ? 99 : 6).map(p => `<div class="kv"><span>${short(p.a)} + ${short(p.b)}<br><span class="small muted">${p.n} shared${p.top.length ? ': ' + esc(p.top.join(', ')) : ''}</span></span><b class="num ${p.ov >= 40 ? 'bad' : p.ov >= 20 ? 'warn' : 'good'}">${Math.round(p.ov)}%</b></div>`).join('') || '<p class="small muted">You need two or more funds for this.</p>'}
      ${o.pairs.length > 6 ? `<button class="more-btn" data-ovall>${state.ovAll ? 'Show fewer' : `Show all ${o.pairs.length} pairs`}</button>` : ''}
      <p class="small muted" style="margin:8px 0 0">Over 40% means the two funds mostly hold the same companies – you could keep one and put the SIP into the other.</p></section>
    <section class="sec box"><div class="sec-h"><h3>Where your money really is</h3><span class="small muted">top 15</span></div>
      ${(() => { const mx = Math.max(1, ...o.top.map(e => e.amt)); return o.top.map((e, k) => `<div style="margin:7px 0"><div style="display:flex;justify-content:space-between;gap:8px;font-size:13px"><span style="overflow:hidden;white-space:nowrap;text-overflow:ellipsis">${esc(e.name)}</span><span class="num" style="white-space:nowrap"><b>${inr(e.amt)}</b> <span class="muted">${o.total ? (e.amt / o.total * 100).toFixed(1) : 0}%</span></span></div>
        <div style="height:8px;border-radius:4px;background:var(--hair,#2a2f36);margin:3px 0 2px;overflow:hidden"><i style="display:block;height:100%;width:${(e.amt / mx * 100).toFixed(1)}%;background:${CPAL[k % CPAL.length]}"></i></div><div class="small muted" style="font-size:11px">via ${esc([...new Set(e.via)].join(', '))}</div></div>`).join(''); })()}</section>
    ${o.missing.length ? `<p class="small muted" style="margin:0 4px 8px">No portfolio for: ${esc(o.missing.join(', '))}.</p>` : ''}
    <p class="note">Fund portfolios from Groww, updated ${o.asOf ? esc(fDay(new Date(o.asOf))) : '–'}; funds publish them once a month.</p>`;
}

/* ======================================================================
   Dividends from your bank statements
   ====================================================================== */
function dividendRows() {
  const RE = /\bdiv(idend)?\b|\bfnl\b|\bfinal\b|\binterim\b|\bint div|fin div/i, ACH = /achcr|ach c-|cemtex|nach.*\bcr\b/i, NOT = /refund|cashback|cash back|discount|cashless|reversal|redbus|paytm|\bptm\b|fuel|petrol|service|salary|interest|\bint\.?pd|sbint/i;
  const traded = [...new Set(tradeLog().map(r => String(r.name).toLowerCase().split(/\s+/)[0]).filter(w => w.length >= 3 && !/^(the|indian|india|nippon|icici|axis|kotak|sbi|hdfc|invesco|motilal)$/.test(w)))];
  const STOP = new Set(['bank', 'nach', 'achcr', 'ach', 'cemtex', 'dep', 'credit', 'int', 'div', 'dividend', 'final', 'interim', 'fin', 'neft', 'imps', 'inb', 'sbi', 'hdfc', 'icici', 'idfc', 'first', 'axis', 'kotak', 'payment', 'ltd', 'limited']);
  const held = invHoldings().filter(h => !/^\d+$/.test(h.code || ''));
  return tbl('AppRecent').filter(t => { const det = String(t.Details || ''), low = det.toLowerCase().replace(/\s+/g, '');
    if (t.Type !== 'Income' || !(Number(t.Amount) > 0) || Number(t.Amount) >= 50000) return false;
    if (t.Category === 'Dividend') return true; if (NOT.test(det)) return false;
    return RE.test(det) || (ACH.test(det) && (traded.some(w => low.includes(w)) || /\b(fnl|fin|div|int|final|interim)[a-z]*\s*\d*\s*\d*\s*$/i.test(det))); }).map(t => {
    const det = String(t.Details || '').replace(/^bank:\s*\{[^}]*\}\s*/i, ''), low = det.toLowerCase().replace(/\s+/g, '');
    const h = held.find(x => { const w = x.name.toLowerCase().split(/\s+/)[0]; return w.length >= 3 && low.includes(w); });
    const guess = det.split(/[^A-Za-z]+/).filter(w => w.length >= 3 && !STOP.has(w.toLowerCase()) && !/^(fnl|fin|dep|cemtex)$/i.test(w)).slice(0, 2).join(' ');
    return { date: String(t.Date).slice(0, 10), amt: Number(t.Amount), name: h ? h.name : (guess || 'Unknown'), det };
  });
}
function viewDivs() {
  const rows = dividendRows(), byFy = {};
  rows.forEach(r => { const f = fyOf(r.date); (byFy[f] || (byFy[f] = [])).push(r); });
  const fys = Object.keys(byFy).sort().reverse();
  if (!fys.length) return '<div class="empty">No dividends found in your bank statements yet. They show here when a company pays one (bank details with “DIV” or “ACH Cr”).</div>';
  return `<section class="hero"><p class="hero-k" style="margin-top:0">Dividends received</p><h2 class="hero-v num">${inr(rows.reduce((a, r) => a + r.amt, 0))}</h2>
      <p class="hero-s" style="margin:-6px 0 0">${rows.length} payment${rows.length === 1 ? '' : 's'} since ${esc(fDay(pDate(rows.map(r => r.date).sort()[0])))}</p></section>
    ${fys.map(f => { const by = {}; byFy[f].forEach(r => { (by[r.name] || (by[r.name] = [])).push(r); });
      return `<section class="sec box"><div class="sec-h"><h3>FY ${esc(f)}</h3><span class="num">${inr(byFy[f].reduce((a, r) => a + r.amt, 0))}</span></div>
        ${Object.entries(by).sort((a, b) => b[1].reduce((s, r) => s + r.amt, 0) - a[1].reduce((s, r) => s + r.amt, 0)).map(([n, l]) => `<div class="kv"><span>${esc(n)}<br><span class="small muted">${l.map(r => fDay(pDate(r.date)).replace(/ \d{4}$/, '')).join(', ')}</span></span><b class="num">${inr(l.reduce((s, r) => s + r.amt, 0))}</b></div>`).join('')}</section>`; }).join('')}
    <p class="note">Dividends are added to your income and taxed at your slab rate; companies deduct 10% TDS above ₹10,000 a year (check Form 26AS / AIS).</p>`;
}

/* ======================================================================
   Emergency fund meter (Worth tab): how many months of spending your bank money covers
   ====================================================================== */
/* the three emergency-fund sections (cover, plan, where it sits) as one box */
function jointCard() {                           // the joint emergency account balance, editable right here
  const j = (state.docs.others || []).find(o => o.id === 'jointef'); if (!j) return '';
  const asOf = (String(j.note || '').match(/as of ([^–.]+)/i) || [])[1] || (j.start ? fDay(pDate(j.start)) : '');
  return `<section class="sec box"><div class="sec-h"><h3>Joint account balance</h3><span class="small muted">${esc(j.name.replace(/^Joint emergency fund\s*/i, '').replace(/[()]/g, '') || 'IDFC')}</span></div>
    <div class="kv"><span>Balance now<br><span class="small muted">${asOf ? 'as of ' + esc(asOf.trim()) : 'not dated'}</span></span><b class="num">${inr(Number(j.value) || 0)}</b></div>
    ${state.jEdit ? `<label class="f" for="jt-bal">New balance (₹)</label><input class="inp num" id="jt-bal" inputmode="numeric" value="${Number(j.value) || ''}">
      <div class="row2"><button class="secondary" id="jt-x" style="margin:0">Cancel</button><button class="primary" id="jt-save" style="margin:0">Save</button></div>`
      : `<button class="secondary" id="jt-edit">Update balance</button>`}</section>`;
}
document.addEventListener('click', async e => {
  const id = e.target && e.target.id;
  if (id === 'jt-edit') { state.jEdit = true; render(); const i = document.getElementById('jt-bal'); if (i) { i.focus(); i.select(); } }
  if (id === 'jt-x') { state.jEdit = false; render(); }
  if (id === 'jt-save') {
    const v = numOf(document.getElementById('jt-bal').value); if (!(v >= 0)) { toast('Type the balance'); return; }
    const old = state.docs.others, t = new Date(), d = `${t.getDate()} ${MON[t.getMonth()]} ${t.getFullYear()}`;
    state.docs.others = (old || []).map(o => o.id === 'jointef' ? Object.assign({}, o, { value: v, invested: v, note: `Savings account kept for emergencies. Balance as of ${d} – updated in the app.` }) : o);
    state.jEdit = false; render();
    try { await saveDoc('others', 'Joint account balance'); toast('Saved'); } catch (err) { state.docs.others = old; toast(err.message || 'Couldn’t reach GitHub'); render(); }
  }
});
function viewEfMerged(w) {
  const secs = (viewEmergencyMeter(w) + viewEfPlan(w) + jointCard()).match(/<section class="sec box">[\s\S]*?<\/section>/g) || []; if (secs.length < 2) return secs.join('');
  const inner = s => s.replace(/^<section class="sec box">/, '').replace(/<\/section>$/, '');
  return '<section class="sec box">' + inner(secs[0]) + secs.slice(1).map(s => '<div style="border-top:1px solid var(--hair,#2a2f36);margin-top:12px;padding-top:10px">'
    + inner(s).replace('<h3>Emergency fund plan</h3>', '<h3>Plan</h3>').replace('<h3>Where the emergency money sits</h3>', '<h3>Where it sits</h3>') + '</div>').join('') + '</section>';
}
function viewEmergencyMeter(w) {
  const bank = w.banks.reduce((a, x) => a + x.bal, 0), ym = isoToday().slice(0, 7);
  const months = tbl('AppMonthly').filter(r => String(r.Month).slice(0, 7) < ym).slice(-6), mine = num(efPlanGet().base);
  const avg = mine || (months.length ? months.reduce((a, r) => a + (Number(r.Spending) || 0), 0) / months.length : 0);
  if (!avg) return '';
  const target = efMonths(), cover = bank / avg, need = Math.max(0, target * avg - bank), pct = Math.min(100, cover / target * 100);
  return `<section class="sec box"><div class="sec-h"><h3>Emergency fund</h3><span class="small muted">target ${target} months</span></div>
    <p style="margin:0 0 8px">Your banks cover <b class="${cover >= target ? 'good' : cover >= target / 2 ? 'warn' : 'bad'}">${cover.toFixed(1)} months</b> of spending.</p>
    <div class="cc-bar sm"><i style="width:${pct.toFixed(1)}%;background:${cover >= target ? 'var(--good)' : cover >= target / 2 ? 'var(--warn)' : 'var(--bad)'}"></i></div>
    <div class="kv"><span>${mine ? 'Monthly expenses' : 'Average spending a month'}<br><span class="small muted">${mine ? 'your figure (Emergency fund plan)' : `last ${months.length} months`}</span></span><span class="num">${inr(avg)}</span></div>
    <div class="kv"><span>${need ? 'Still needed' : 'Target reached'}</span><b class="num">${need ? inr(need) : '✓'}</b></div>
    <div class="row2" style="margin-top:8px"><button class="secondary" data-ef="-1" style="margin:0">− 1 month</button><button class="secondary" data-ef="1" style="margin:0">+ 1 month</button></div>
    <p class="small muted" style="margin:8px 0 0">3–6 months of spending kept in a savings account or liquid fund is the usual advice; more if your income is irregular.</p></section>`;
}
function bindWorth() {
  bindEfPlan(); bindForecast();
  document.querySelectorAll('[data-sr]').forEach(b => b.onclick = () => { LS.set('srTarget', Math.max(0, Math.min(80, LS.get('srTarget', 20) + Number(b.dataset.sr)))); render(); });
  { const c = document.getElementById('sr-lic'); if (c) c.onchange = () => { LS.set('srLic', c.checked); render(); }; }
  document.querySelectorAll('[data-ef]').forEach(b => b.onclick = async () => {
    const m = Math.max(1, Math.min(24, efMonths() + Number(b.dataset.ef))); LS.set('efTarget', m);
    const old = state.docs.efplan; state.docs.efplan = Object.assign({}, efPlanGet(), { months: m }); render();
    try { await saveDoc('efplan', `Emergency fund target ${m} months`); } catch (e) { state.docs.efplan = old; toast(e.message || 'Couldn’t reach GitHub'); render(); }
  });
}

/* ======================================================================
   Backups and restore: weekly backups (backups/<date>/) plus "Back up now" from the phone
   ====================================================================== */
const BK_NAMES = { 'app/sips.json': 'SIPs', 'app/bills.json': 'Bills', 'app/goals.json': 'Goals', 'app/profile.json': 'Profile', 'app/coaching.json': 'Coaching receipts',
  'app/shared.json': 'Shared expenses', 'app/family.json': 'Family view', 'app/cards.json': 'Card offers', 'app/creditcards.json': 'Credit cards', 'app/others.json': 'FD / NPS / other schemes',
  'app/documents.json': 'Documents', 'app/alerts.json': 'Price alerts', 'app/emergency.json': 'Emergency card', 'app/advtax.json': 'Advance tax', 'app/efplan.json': 'Emergency fund plan', 'app/subplan.json': 'Subscription plan', 'app/warranty.json': 'Warranty vault', 'app/sinking.json': 'Sinking funds', 'plan.json': 'Net-pay plan',
  'settings/loans.json': 'Loans', 'settings/balances.json': 'PF / PPF update', 'settings/retirement.json': 'Retirement plan', 'settings/codes.json': 'Price codes' };
async function ghList(path) { const r = await GH.call('GET', path); if (r.status === 404) return []; if (!r.ok) throw httpError(r.status); const j = await r.json(); return Array.isArray(j) ? j : []; }
async function ghCopy(from, to, msg) {
  const r = await GH.call('GET', from, { raw: true }); if (!r.ok) throw httpError(r.status);
  const text = await r.text(), sha = await GH.sha(to);
  const w = await GH.call('PUT', to, { body: { message: msg, branch: state.cfg.branch || 'main', content: b64(text), ...(sha ? { sha } : {}) } });
  if (!w.ok) throw httpError(w.status);
}
async function currentFiles() {
  const out = [];
  for (const dir of ['app', 'settings']) for (const f of await ghList(dir)) if (f.type === 'file' && BK_NAMES[f.path]) out.push(f.path);
  if (await GH.exists('plan.json')) out.push('plan.json');
  return out;
}
function viewRestore() {
  const R = state.rs || (state.rs = { dates: null, date: null, files: null, sel: {} });
  return `<section class="card"><h2 style="margin-top:0">Back up now</h2>
      <p class="small muted" style="margin:0 0 10px">Copies your lists, cards, loans, plans and settings to a dated backup. A full backup also runs every Sunday; the last 8 are kept.</p>
      <button class="primary" id="rs-now" ${R.busy ? 'disabled' : ''}>${R.busy === 'backup' ? 'Backing up…' : 'Back up now'}</button></section>
    <section class="sec box"><div class="sec-h"><h3>Restore from a backup</h3></div>
      ${R.dates == null ? '<p class="small muted">Loading backups…</p>' : !R.dates.length ? '<p class="small muted">No backups yet – tap Back up now.</p>'
        : `<label class="f" for="rs-date">Backup</label><select class="inp" id="rs-date"><option value="">Choose a date</option>${R.dates.map(d => `<option ${R.date === d ? 'selected' : ''} value="${esc(d)}">${esc(d.replace(/-phone$/, ' (phone)').replace(/-before-restore$/, ' (before a restore)'))}</option>`).join('')}</select>`}
      ${R.date ? (R.files == null ? '<p class="small muted">Loading…</p>' : !R.files.length ? '<p class="small muted">Nothing in this backup that can be restored here.</p>'
        : `<div class="group" style="padding:4px 14px;margin-top:10px">${R.files.map(f => `<label class="tick"><input type="checkbox" data-rs="${esc(f)}" ${R.sel[f] ? 'checked' : ''}> ${esc(BK_NAMES[f] || f)}</label>`).join('')}</div>
          <button class="primary" id="rs-go" ${R.busy || !Object.values(R.sel).some(Boolean) ? 'disabled' : ''}>${R.busy === 'restore' ? 'Restoring…' : 'Restore selected'}</button>
          <p class="small muted" style="margin:8px 0 0">What you have now is saved as a backup first, so a restore can be undone.</p>`) : ''}
    </section>
    <p class="note">Excel’s own data (transactions, holdings) lives in the workbook; this restores what the app keeps. Every change is also in the data repo’s history on GitHub.</p>`;
}
function bindRestore() {
  const R = state.rs, $ = id => document.getElementById(id);
  if (R.dates == null && !R.loading) { R.loading = true; ghList('backups').then(l => { R.dates = l.filter(x => x.type === 'dir').map(x => x.name).sort().reverse(); }).catch(() => { R.dates = []; }).finally(() => { R.loading = false; if (state.tab === 'restore') render(); }); }
  const d = $('rs-date'); if (d) d.onchange = async () => { R.date = d.value || null; R.files = null; R.sel = {}; render(); if (!R.date) return;
    try { const fs = []; for (const dir of ['app', 'settings']) for (const f of await ghList(`backups/${R.date}/${dir}`)) if (f.type === 'file' && BK_NAMES[`${dir}/${f.name}`]) fs.push(`${dir}/${f.name}`);
      if ((await ghList(`backups/${R.date}`)).some(f => f.name === 'plan.json')) fs.push('plan.json'); R.files = fs; } catch (e) { R.files = []; toast(e.message || 'Couldn’t read that backup'); }
    if (state.tab === 'restore') render(); };
  document.querySelectorAll('[data-rs]').forEach(c => c.onchange = () => { R.sel[c.dataset.rs] = c.checked; render(); });
  const now = $('rs-now'); if (now) now.onclick = async () => { R.busy = 'backup'; render();
    try { const stamp = isoToday() + '-phone', files = await currentFiles(); for (const f of files) await ghCopy(f, `backups/${stamp}/${f}`, `Backup ${stamp}`); toast(`Backed up ${files.length} files`); R.dates = null; }
    catch (e) { toast(e.message || 'Backup failed – try again'); }
    R.busy = null; render(); };
  const go = $('rs-go'); if (go) go.onclick = async () => { if (!confirmInline(go)) { go.textContent = 'Tap again to restore'; return; }
    R.busy = 'restore'; render();
    try { const pick = Object.keys(R.sel).filter(k => R.sel[k]), stamp = isoToday() + '-before-restore';
      for (const f of pick) if (await GH.exists(f)) await ghCopy(f, `backups/${stamp}/${f}`, 'Backup before restore');
      for (const f of pick) await ghCopy(`backups/${R.date}/${f}`, f, `Restore ${f} from ${R.date}`);
      toast(`Restored ${pick.length} item${pick.length === 1 ? '' : 's'} from ${R.date}`); R.sel = {}; R.dates = null; R.busy = null; await sync(); return; }
    catch (e) { toast(e.message || 'Restore failed – nothing else was changed'); }
    R.busy = null; render(); };
}
/* ======================================================================
   Accounts and balances (Balances sheet), low balance before SIPs / bills
   ====================================================================== */
function bankAccounts() {
  const sh = sheetList().find(s => s.name === 'Balances'); if (!sh) return [];
  let hdr = null; const out = [];
  for (const r of sh.rows) {
    if (r.c[0] === 'Account') { hdr = r.c; continue; }
    if (hdr && /total/i.test(r.c[0])) break;
    if (hdr && r.c[0] && /Bank|Cash/.test(r.c[1] || '')) { const used = r.c[hdr.indexOf('Balance used')]; out.push({ name: r.c[0], type: r.c[1], bal: num(used) || 0, asOf: r.c[hdr.indexOf('As of')] || '' }); }
  }
  // savings accounts typed in the app (FD / NPS / SGB → type "Savings account"), e.g. an account whose statement isn't in Drive yet
  for (const o of (state.docs && state.docs.others) || []) if (o.type === 'Savings account' && !out.some(a => a.name.toLowerCase() === String(o.name).toLowerCase()))
    out.push({ name: o.name, type: 'Bank', bal: Number(o.value || o.invested) || 0, asOf: o.start ? fDay(pDate(o.start)) : 'your figure', manual: true });
  return out;
}
/* Upcoming unpaid SIPs and bills (next 7 days) grouped by the account they're paid from */
function lowBalance() {
  const accts = Object.fromEntries(bankAccounts().map(a => [a.name, a])), due = {};
  for (const kind of ['sips', 'bills']) for (const { it, st } of statuses(kind)) {
    if (st.s !== 'due' || !it.account || !accts[it.account]) continue;
    if ((st.due - dayOnly(new Date())) / DAY > 7) continue;
    (due[it.account] || (due[it.account] = [])).push({ it, st });
  }
  return Object.entries(due).map(([a, list]) => ({ account: a, bal: accts[a].bal, need: list.reduce((s, x) => s + (Number(x.it.amount) || 0), 0), list }))
    .filter(x => x.need > x.bal);
}
function viewLowBalance() {
  const lb = lowBalance(); if (!lb.length) return '';
  return lb.map(x => `<section class="sec box warnbox"><div class="sec-h"><h3>Low balance in ${esc(x.account)}</h3></div>
    <p class="small" style="margin:0">${x.list.map(y => `${esc(y.it.name)} ${inr(y.it.amount)} (${esc(y.st.txt.toLowerCase())})`).join(', ')} – needs ${inr(x.need)}, the account had ${inr(x.bal)} at the last statement.</p></section>`).join('');
}

/* ======================================================================
   Change a bank transaction's category (becomes a rule at the top of Auto Rules)
   ====================================================================== */
/* a refund comes in as a NEGATIVE expense: it must reduce spending, not add to it */
function spendAmt(t) { const a = n(t.Amount) || 0; return t && t.Type === 'Expenses' ? a : Math.abs(a); }
function txKey(t) { return `${String(t.Date).slice(0, 10)}|${n(t.Amount)}|${String(t.Details || '').slice(0, 60)}`; }
function upiParts(det) {
  const d = String(det || '').replace(/^bank:\s*\{[^}]*\}\s*/i, '');
  const m = d.match(/UPI\/(?:DR|CR)\/(\d{6,})\/([^/]+)/i);
  if (m) return { ref: m[1], payee: m[2].trim() };
  const ref = (d.match(/\b\d{9,}\b/) || [])[0] || '';
  const words = d.replace(/[^A-Za-z ]+/g, ' ').trim().split(/\s+/).filter(w => w.length > 2 && !/^(UPI|NEFT|IMPS|RTGS|POS|ATM|TFR|DEP|WDL|PAYMENT|FROM|PHONEPE|PAYM|BRANCH|TRANSFER)$/i.test(w));
  return { ref, payee: words.slice(0, 2).join(' ') };
}
function openRecat(t) {
  const p = upiParts(t.Details);
  state.recat = { t, type: t.Type, category: t.Category, scope: p.payee ? 'payee' : 'one', payee: p.payee, ref: p.ref };
  state.tab = 'recat'; window.scrollTo(0, 0); render();
}
function viewRecat() {
  const r = state.recat; if (!r) { state.tab = 'tx'; return viewTx(); }
  const t = r.t, cats = catsFor(r.type);
  return `<section class="card"><p class="small muted" style="margin:0">${esc(fDay(pDate(t.Date)))} · ${esc(t.Source || '')}</p>
      <h2 style="margin:4px 0 2px">${esc(describe(t).title)} <span class="num">${inr(spendAmt(t))}</span></h2>
      <p class="small muted" style="margin:0;overflow-wrap:anywhere">${esc(fullDetails(t))}</p>
      <p class="small" style="margin:8px 0 0">Now: ${esc(t.Type)} → ${esc(t.Category)}</p></section>
    <section class="card">
      <div class="seg" id="rc-type">${['Expenses', 'Income', 'Savings', 'Transfer'].map(x => `<button data-v="${x}" class="${r.type === x ? 'on' : ''}">${x === 'Expenses' ? 'Spent' : x}</button>`).join('')}</div>
      <label class="f" for="rc-cat">New category</label>
      <select class="inp" id="rc-cat">${cats.map(c => `<option ${c === r.category ? 'selected' : ''}>${esc(c)}</option>`).join('')}</select>
      <label class="f">Change</label>
      <div class="seg" id="rc-scope"><button data-v="one" class="${r.scope === 'one' ? 'on' : ''}" ${r.ref ? '' : 'disabled'}>Just this one</button><button data-v="payee" class="${r.scope === 'payee' ? 'on' : ''}">Always for this payee</button></div>
      ${r.scope === 'payee' ? `<label class="f" for="rc-kw">Payee text to match</label><input class="inp" id="rc-kw" value="${esc(r.payee)}" autocapitalize="characters">
        <p class="small muted" style="margin:6px 0 0">Every bank row with this text gets the new category – past and future. Keep it specific (e.g. SWIGGY, not PAY).</p>`
        : `<p class="small muted" style="margin:8px 0 0">Matched by its reference number ${esc(r.ref)}.</p>`}
      <button class="primary" id="rc-save">Save</button><button class="secondary" id="rc-cancel">Cancel</button>
      <p class="note">Excel adds this as a rule at the top of Auto Rules next time it opens, then totals update.</p></section>`;
}
function bindRecat() {
  const r = state.recat, $ = id => document.getElementById(id); if (!r) return;
  const read = () => { r.category = $('rc-cat').value; if ($('rc-kw')) r.payee = $('rc-kw').value.trim(); };
  document.querySelectorAll('#rc-type button').forEach(b => b.onclick = () => { read(); r.type = b.dataset.v; r.category = ''; render(); });
  document.querySelectorAll('#rc-scope button').forEach(b => b.onclick = () => { read(); r.scope = b.dataset.v; render(); });
  $('rc-cancel').onclick = () => { state.recat = null; state.tab = 'tx'; render(); };
  $('rc-save').onclick = async () => {
    read();
    const kw = r.scope === 'one' ? r.ref : r.payee;
    if (!kw || kw.length < 3) { toast('Payee text must be at least 3 letters'); return; }
    if (!r.category) { toast('Pick a category'); return; }
    const now = new Date(), entry = { id: `${now.toISOString().replace(/[-:]/g, '').slice(0, 15)}-${Math.random().toString(36).slice(2, 7)}`,
      keyword: kw.slice(0, 60), direction: n(r.t.Amount) < 0 || r.t.Type !== 'Income' ? 'Debit' : 'Credit', type: r.type, category: r.category,
      scope: r.scope, tx: txKey(r.t), note: `${r.scope === 'one' ? 'One transaction' : 'Payee'} set from phone (was ${r.t.Category})`, createdAt: now.toISOString() };
    try {
      await GH.putJson(`recat/${entry.id}.json`, entry, `Category change ${entry.id}`);
      state.recats.unshift({ id: entry.id, entry }); LS.set('recats', state.recats);
      toastUndo('Category change saved', async () => { await GH.remove(`recat/${entry.id}.json`, 'Undo'); state.recats = state.recats.filter(x => x.id !== entry.id); LS.set('recats', state.recats); }); state.recat = null; state.tab = 'tx'; render();
    } catch (e) { toast(e.message || 'Couldn’t reach GitHub – try again'); }
  };
}
async function refreshRecats() {
  const r = await GH.call('GET', 'recat'); if (r.status === 404) { state.recats = []; LS.set('recats', []); return; } if (!r.ok) return;
  const files = (await r.json()).filter(f => f.type === 'file' && /\.json$/.test(f.name)), known = Object.fromEntries(state.recats.map(x => [x.id, x])), out = [];
  for (const f of files) { const id = f.name.replace(/\.json$/, ''); let x = known[id]; if (!x) { try { x = { id, entry: await GH.getEntry(f.path) }; } catch (e) { continue; } } out.push(x); }
  state.recats = out; LS.set('recats', out);
}
/* a pending payee rule changes how matching rows look until Excel applies it */
function applyRecatsView(rows) {
  if (!state.recats.length) return rows;
  const one = Object.fromEntries(state.recats.filter(x => x.entry.scope === 'one').map(x => [x.entry.tx, x.entry]));
  const payee = state.recats.filter(x => x.entry.scope !== 'one').map(x => x.entry);
  return rows.map(t => {
    if (t._pending) return t;
    const hit = one[txKey(t)] || payee.find(e => String(t.Details || '').toLowerCase().includes(String(e.keyword).toLowerCase()) && (e.direction === 'Credit') === (t.Type === 'Income'));
    return hit && (hit.category !== t.Category || hit.type !== t.Type) ? { ...t, Type: hit.type, Category: hit.category, _recat: true } : t;
  });
}

/* ======================================================================
   Share to MyMoney / paste an SMS: amount, payee and date filled in
   ====================================================================== */
function parseSms(txt) {
  const s = String(txt || '').replace(/\s+/g, ' ');
  const am = s.match(/(?:rs\.?|inr|₹)\s*([\d,]+(?:\.\d{1,2})?)/i) || s.match(/([\d,]+\.\d{2})\b/);
  const amount = am ? Number(am[1].replace(/,/g, '')) : null;
  const credit = /\b(credited|received|deposited|refund)\b/i.test(s) && !/\bdebited\b/i.test(s);
  let payee = (s.match(/\b(?:to|at|towards|paid to|trf to)\s+([A-Za-z][A-Za-z0-9 .&'-]{2,30}?)(?=\s+(?:on|via|ref|upi|for|from|avl|a\/c|\.|,)|[.,]|$)/i) || [])[1] || '';
  if (!payee) payee = (s.match(/VPA\s+([\w.-]+)@/i) || [])[1] || '';
  let date = '';
  const d1 = s.match(/\b(\d{1,2})[-/ ](\d{1,2}|[A-Za-z]{3})[-/ ](\d{2,4})\b/);
  if (d1) {
    const mo = /^\d+$/.test(d1[2]) ? Number(d1[2]) : MON.findIndex(m => m.toLowerCase() === d1[2].slice(0, 3).toLowerCase()) + 1;
    const yr = d1[3].length === 2 ? 2000 + Number(d1[3]) : Number(d1[3]);
    if (mo >= 1 && mo <= 12 && Number(d1[1]) <= 31) date = `${yr}-${String(mo).padStart(2, '0')}-${String(d1[1]).padStart(2, '0')}`;
  }
  if (date > isoToday()) date = '';
  return { amount, type: credit ? 'Income' : 'Expenses', note: payee.trim().slice(0, 60), date };
}
function applySms(txt) {
  const p = parseSms(txt), a = state.add || (state.add = newAdd());
  if (!p.amount) { toast('Couldn’t find an amount in that text'); return false; }
  Object.assign(a, { amount: String(p.amount), type: p.type, note: p.note || a.note, date: p.date || a.date, paidWith: 'UPI', category: '' });
  return true;
}
function handleShared() {
  const q = new URLSearchParams(location.search), txt = [q.get('title'), q.get('text'), q.get('url')].filter(Boolean).join(' ');
  if (!txt) return;
  history.replaceState(null, '', location.pathname);
  state.add = newAdd(); if (applySms(txt)) { state.tab = 'add'; toast('Filled in from what you shared – check and save'); }
}

/* ======================================================================
   Net worth over time, loans with prepayment what-if, month-end forecast
   ====================================================================== */
function viewNetWorthChart() {
  const pts = ((state.history && state.history.nw) || []).map(p => ({ d: p.d, v: p.v, i: p.v }));
  if (!pts.length) return '';
  if (pts.length < 2) return `<section class="sec box"><div class="sec-h"><h3>Net worth over time</h3></div><p class="small muted">Starts today at ${inr(pts[0].v)} – a new point is added each day Excel sends figures.</p></section>`;
  const W = 320, H = 120, P = 6, vs = pts.map(p => p.v), lo = Math.min(...vs) * .98, hi = Math.max(...vs) * 1.02, xs = pts.map((_, i) => P + i * (W - 2 * P) / (pts.length - 1));
  const y = v => H - P - (v - lo) / (hi - lo || 1) * (H - 2 * P), ch = vs[vs.length - 1] - vs[0];
  return `<section class="sec box"><div class="sec-h"><h3>Net worth over time</h3><span class="small ${ch >= 0 ? 'good' : 'bad'}">${ch >= 0 ? '+' : '−'}${inr(Math.abs(ch))}</span></div>
    <svg viewBox="0 0 ${W} ${H}" width="100%" role="img" aria-label="Net worth over time"><path d="${pts.map((p, i) => `${i ? 'L' : 'M'}${xs[i].toFixed(1)},${y(p.v).toFixed(1)}`).join('')}" fill="none" stroke="var(--blue1)" stroke-width="2.2"/></svg>
    <p class="small muted" style="margin:4px 0 0">${esc(fDay(pDate(pts[0].d)))} – ${esc(fDay(pDate(pts[pts.length - 1].d)))}</p></section>`;
}
function loanRows() {
  const sh = sheetList().find(s => s.name === 'Loans'); if (!sh) return [];
  let hdr = null, extra = false; const out = [];
  for (const r of sh.rows) {
    const c0 = String(r.c[0] || '');
    if (/^Other loans/.test(c0)) { extra = true; hdr = null; continue; }
    if (/^Lender/.test(c0)) { hdr = r.c; continue; }
    if (!hdr || !c0) continue; if (/^Total/i.test(c0)) { hdr = null; continue; }
    const o = {}; hdr.forEach((h, i) => { o[String(h).replace(/\s*\(.*\)$/, '')] = r.c[i]; }); o.name = c0; o.kind = extra ? 'app' : 'excel'; out.push(o);
  }
  return out;
}
/* Loans as you see them in the app: Excel's lender rows and the loans you added, with your unsaved-in-Excel edits on top */
function loansPending() { const s = state.loansSaved; return !!(s && s.id && (!state.data || state.data.loansApplied !== s.id)); }
function allLoans() {
  const saved = (state.loansSaved && state.loansSaved.loans) || [], pend = loansPending();
  const fromSheet = loanRows().filter(r => r.kind === 'excel').map(r => ({ kind: 'excel', name: r.name, borrowed: num(r.Borrowed) || 0, repaid: num(r.Repaid) || 0,
    emi: num(r.EMI) || 0, left: num(r['EMIs left']) || 0, cleared: /yes/i.test(r['Cleared?'] || '') || /closed/i.test(r.Status || '') && !(num(r['Still owed']) > 0), start: '' }));
  const out = fromSheet.map(l => { const e = saved.find(x => x.kind === 'excel' && x.name.toLowerCase() === l.name.toLowerCase()); return e && pend ? { ...l, ...e, repaid: l.repaid } : l; });
  const apps = saved.filter(x => x.kind === 'app').length || pend ? saved.filter(x => x.kind === 'app')
    : loanRows().filter(r => r.kind === 'app').map(r => ({ kind: 'app', name: r.name, borrowed: num(r.Borrowed) || 0, emi: num(r.EMI) || 0, left: num(r['EMIs left']) || 0, cleared: /yes/i.test(r['Cleared?'] || ''), start: '' }));
  return out.concat(apps).map(l => ({ ...l, owed: l.cleared ? 0 : (l.emi || 0) * (l.left || 0) }));
}
async function saveLoans(list, msg, extraSeen) {
  const loans = list.map(l => ({ kind: l.kind, name: String(l.name).trim().slice(0, 60), borrowed: Math.round(Number(l.borrowed) || 0), emi: Math.round((Number(l.emi) || 0) * 100) / 100,
    left: Math.max(0, Math.round(Number(l.left) || 0)), cleared: !!l.cleared, start: l.start || '' }));
  const prev = state.loansSaved || {};
  const saved = { id: uid('L'), savedAt: new Date().toISOString(), emiSince: prev.emiSince || isoToday(), emiSeen: (prev.emiSeen || []).concat(extraSeen || []).slice(-200), loans };
  await GH.putJson('settings/loans.json', saved, msg || 'Loans from the app');
  state.loansSaved = saved; LS.set('loansSaved', saved);
}
function loanMonths(bal, emi, r) { if (bal <= 0) return 0; if (!r) return Math.ceil(bal / emi); const x = 1 - r * bal / emi; return x <= 0 ? Infinity : Math.ceil(-Math.log(x) / Math.log(1 + r)); }
function viewLoans() { return viewLoansBody() + (state.loanEdit ? "" : viewLoanPayoff() + viewLoanEnds()); }
function viewLoansBody() {
  const all = allLoans(), act = all.filter(l => !l.cleared && l.owed > 0), done = all.filter(l => !(!l.cleared && l.owed > 0)), rates = LS.get('loanRates', {}), pre = state.prepay || {}, ed = state.loanEdit;
  const form = (l, i) => `<div class="loan-form">
      ${l.kind === 'app' || i === 'new' ? `<label class="f" for="le-name">Lender / loan name</label><input class="inp" id="le-name" value="${esc(l.name || '')}" placeholder="HDFC personal loan">
      <label class="f" for="le-borrowed">Amount borrowed (₹)</label><input class="inp num" id="le-borrowed" inputmode="decimal" value="${esc(l.borrowed || '')}">` : ''}
      <div class="row2"><div><label class="f" for="le-emi">EMI (₹ a month)</label><input class="inp num" id="le-emi" inputmode="decimal" value="${esc(l.emi || '')}"></div>
      <div><label class="f" for="le-left">EMIs left</label><input class="inp num" id="le-left" inputmode="numeric" value="${esc(l.left ?? '')}"></div></div>
      ${i === 'new' ? `<label class="f" for="le-start">First EMI date</label><input class="inp" id="le-start" type="date" value="${esc(l.start || isoToday())}">` : ''}
      ${i === 'new' ? '' : `<label class="tick"><input type="checkbox" id="le-cleared" ${l.cleared ? 'checked' : ''}> Loan is fully paid off</label>`}
      <div class="row2" style="margin-top:10px"><button class="secondary" data-le-cancel style="margin:0">Cancel</button><button class="primary" data-le-save="${i}" style="margin:0">${i === 'new' ? 'Add loan' : 'Save'}</button></div>
      ${i !== 'new' && l.kind === 'app' ? '<button class="linkbtn bad" data-le-del style="margin-top:10px">Remove this loan</button>' : ''}</div>`;
  return `<section class="hero"><p class="hero-k" style="margin-top:0">Still owed</p><h2 class="hero-v num">${inr(act.reduce((s, l) => s + l.owed, 0))}</h2>
      <p class="hero-s" style="margin:0">${act.length} active loan${act.length === 1 ? '' : 's'} · ${inr(act.reduce((s, l) => s + (l.emi || 0), 0))} EMI a month</p></section>
    ${loansPending() ? '<p class="small warn" style="margin:0 4px 12px">Your loan changes are saved – Excel takes them the next time it opens.</p>' : ''}
    ${ed && ed.i === 'new' ? `<section class="sec box"><div class="sec-h"><h3>New loan</h3></div>${form(ed.l, 'new')}</section>` : `<button class="primary" data-le-new>＋ Add a new loan</button>`}
    ${act.map(l => { const i = all.indexOf(l), bal = l.owed, emi = l.emi, left = l.left, key = l.name, rate = rates[key] ?? 18, mr = rate / 1200, p = pre[key] || 0;
      const n0 = loanMonths(bal, emi, mr), n1 = loanMonths(bal - p, emi, mr), saved = isFinite(n0) && isFinite(n1) ? emi * n0 - (emi * n1 + p) : 0;
      const end = new Date(); end.setMonth(end.getMonth() + (left || n0));
      if (ed && ed.i === i) return `<section class="sec box"><div class="sec-h"><h3>${esc(l.name)}</h3></div>${form(ed.l, i)}</section>`;
      return `<section class="sec box"><div class="sec-h"><h3>${esc(l.name)}</h3><button class="edit-btn" data-le-edit="${i}"><svg class="eb-i" viewBox="0 0 24 24" width="14" height="14" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M4 20h4L19 9l-4-4L4 16v4z"/><path d="M14 6l4 4"/></svg>Edit</button></div>
        <div class="kv"><span>Still owed</span><span class="num">${inr(bal)}</span></div>
        <div class="kv"><span>EMI</span><span class="num">${inr(emi)}</span></div>
        <div class="kv"><span>EMIs left</span><span class="num">${left}</span></div>
        <div class="kv"><span>Last EMI about</span><span>${MON[end.getMonth()]} ${end.getFullYear()}</span></div>
        ${l.borrowed ? `<div class="kv"><span>Borrowed${l.repaid ? ' · repaid so far' : ''}</span><span class="num">${inr(l.borrowed)}${l.repaid ? ' · ' + inr(l.repaid) : ''}</span></div>` : ''}
        <div class="row2" style="margin-top:10px"><button class="secondary" data-le-paid="${i}" style="margin:0">Paid 1 EMI</button><button class="secondary" data-le-clear="${i}" style="margin:0">Mark cleared</button></div>
        <details class="loan-more"><summary class="small">Prepayment calculator</summary>
        <label class="f" for="lr-${esc(key)}">Interest rate (% a year)</label><input class="inp num" id="lr-${esc(key)}" data-lrate="${esc(key)}" inputmode="decimal" value="${rate}">
        <label class="f">What if I prepay <b class="num">${inr(p)}</b>?</label>
        <input type="range" data-lpre="${esc(key)}" min="0" max="${Math.max(1000, Math.floor(bal / 1000) * 1000)}" step="1000" value="${p}">
        <p class="small ${p ? 'good' : 'muted'}" style="margin:4px 0 0">${p ? `Ends ${n0 - n1} month${n0 - n1 === 1 ? '' : 's'} sooner and saves about ${inr(saved)} in interest` : 'Move the slider to see the interest you’d save'}</p></details>
      </section>`; }).join('') || '<p class="small muted" style="margin:12px 4px">No active loans – nice.</p>'}
    ${done.length ? `<section class="sec box"><div class="sec-h"><h3>Closed loans</h3><span class="small muted">${done.length} paid off</span></div>${done.map(l => { const i = all.indexOf(l);
      return ed && ed.i === i ? form(ed.l, i) : `<div class="kv"><span>${esc(l.name)}${l.borrowed ? `<br><span class="small muted">Borrowed ${inr(l.borrowed)}</span>` : ''}</span><span><span class="good">Closed ✓</span></span></div>`; }).join('')}</section>` : ''}
    <p class="note">EMIs left and cleared loans are saved to Excel’s Loans sheet the next time the workbook opens; new loans go under “Other loans (added in the app)”. The interest rate is only kept on this phone.</p>`;
}
function bindLoans() {
  document.querySelectorAll('[data-lrate]').forEach(i => i.onchange = () => { const r = LS.get('loanRates', {}); r[i.dataset.lrate] = Number(i.value) || 0; LS.set('loanRates', r); render(); });
  document.querySelectorAll('[data-lpre]').forEach(i => i.oninput = () => { (state.prepay || (state.prepay = {}))[i.dataset.lpre] = Number(i.value); const y = window.scrollY; render(); window.scrollTo(0, y); });
  const all = allLoans(), $ = id => document.getElementById(id);
  const commit = async (list, msg, okMsg) => { try { await saveLoans(list, msg); state.loanEdit = null; toast(okMsg); render(); } catch (e) { toast(e.message || 'Couldn’t reach GitHub – try again'); } };
  const nb = document.querySelector('[data-le-new]'); if (nb) nb.onclick = () => { state.loanEdit = { i: 'new', l: { kind: 'app', name: '', borrowed: '', emi: '', left: '', start: isoToday() } }; render(); };
  document.querySelectorAll('[data-le-edit]').forEach(b => b.onclick = () => { const i = Number(b.dataset.leEdit); if (all[i] && (all[i].cleared || !(all[i].owed > 0))) return; state.loanEdit = { i, l: { ...all[i] } }; render(); });
  document.querySelectorAll('[data-le-cancel]').forEach(b => b.onclick = () => { state.loanEdit = null; render(); });
  document.querySelectorAll('[data-le-paid]').forEach(b => b.onclick = () => { const i = Number(b.dataset.lePaid), list = all.map(l => ({ ...l }));
    list[i].left = Math.max(0, (list[i].left || 0) - 1); if (!list[i].left) list[i].cleared = true;
    commit(list, `EMI paid: ${list[i].name}`, list[i].left ? `${list[i].left} EMIs left on ${list[i].name}` : `${list[i].name} cleared`); });
  document.querySelectorAll('[data-le-clear]').forEach(b => b.onclick = () => { if (!confirmInline(b)) { b.textContent = 'Tap again to confirm'; return; }
    const i = Number(b.dataset.leClear), list = all.map(l => ({ ...l })); list[i].cleared = true; list[i].left = 0; commit(list, `Cleared: ${list[i].name}`, `${list[i].name} marked as cleared`); });
  const del = document.querySelector('[data-le-del]'); if (del) del.onclick = () => { if (!confirmInline(del)) { del.textContent = 'Tap again to remove'; return; }
    const list = all.filter((l, j) => j !== state.loanEdit.i); commit(list, 'Removed a loan', 'Loan removed'); };
  const sv = document.querySelector('[data-le-save]'); if (sv) sv.onclick = () => {
    const isNew = sv.dataset.leSave === 'new', l = state.loanEdit.l;
    if ($('le-name')) l.name = $('le-name').value.trim(); if ($('le-borrowed')) l.borrowed = num($('le-borrowed').value) || 0;
    l.emi = num($('le-emi').value) || 0; l.left = Math.round(num($('le-left').value) || 0); if ($('le-start')) l.start = $('le-start').value;
    if ($('le-cleared')) l.cleared = $('le-cleared').checked;
    if (!l.name) { toast('Enter the loan name'); return; }
    if (!l.cleared && !(l.emi > 0)) { toast('Enter the EMI'); return; }
    if (isNew && all.some(x => x.name.toLowerCase() === l.name.toLowerCase())) { toast('There’s already a loan with that name'); return; }
    const list = all.map(x => ({ ...x }));
    if (isNew) list.push({ ...l, kind: 'app', cleared: false }); else list[state.loanEdit.i] = l;
    commit(list, isNew ? `New loan: ${l.name}` : `Loan updated: ${l.name}`, isNew ? 'Loan added' : 'Saved');
  };
}
function forecast() {
  const accts = bankAccounts(), now = bankAccounts().reduce((s, a) => s + a.bal, 0); if (!accts.length) return null;
  const today = dayOnly(new Date()), end = new Date(today.getFullYear(), today.getMonth() + 1, 0), ym = isoToday().slice(0, 7);
  const salaryIn = tbl('AppRecent').some(t => t.Type === 'Income' && /Employment/i.test(t.Category) && String(t.Date).startsWith(ym));
  const net = netPay(), salary = !salaryIn && isFinite(net) ? net : 0;
  let fixed = 0; const fixedNames = [];
  for (const kind of ['sips', 'bills']) for (const { it, st } of statuses(kind)) if (st.s !== 'paid' && st.due <= end && st.due >= new Date(today.getFullYear(), today.getMonth(), 1)) { fixed += Number(it.amount) || 0; fixedNames.push(it.name); }
  const months = tbl('AppMonthly').slice(-4, -1), avgSpend = months.length ? months.reduce((s, m) => s + (Number(m.Spending) || 0), 0) / months.length : 0;
  const billMonthly = (state.docs.bills || []).reduce((s, b) => s + (Number(b.amount) || 0) / (b.every === 'Yearly' ? 12 : 1), 0);
  const be = bankEnd(), from = be && be > new Date(today.getFullYear(), today.getMonth(), 1) ? be : new Date(today.getFullYear(), today.getMonth(), 0);
  const daysLeft = Math.max(0, Math.round((end - from) / DAY)), dim = end.getDate();
  const variable = Math.max(0, avgSpend - billMonthly) * daysLeft / dim;
  return { now, salary, fixed, fixedNames, variable, end: now + salary - fixed - variable, endDate: end, asOf: be };
}
function spendForecast() {
  const tx = allTx().filter(t => t.Type === 'Expenses' && !ASIDE_OUT.test(t.Category || '')), ym = isoToday().slice(0, 7);
  const cur = tx.filter(t => String(t.Date).startsWith(ym)); if (!cur.length) return null;
  const asOf = cur.reduce((m, t) => String(t.Date).slice(0, 10) > m ? String(t.Date).slice(0, 10) : m, ''), day = Number(asOf.slice(8, 10));
  const spent = cur.reduce((a, t) => a + spendAmt(t), 0), now = new Date(), rest = [];
  for (let i = 1; i <= 3; i++) { const k = ymKey(new Date(now.getFullYear(), now.getMonth() - i, 1));
    const mt = tx.filter(t => String(t.Date).startsWith(k)); if (!mt.length) continue;
    rest.push(mt.filter(t => Number(String(t.Date).slice(8, 10)) > day).reduce((a, t) => a + spendAmt(t), 0)); }
  if (!rest.length) return null;
  const more = rest.reduce((a, x) => a + x, 0) / rest.length, total = spent + more, net = netPay(), p = activePlan(), limit = spendLimit(net, p);
  return { asOf, spent, more, total, limit, over: limit != null && total > limit, months: rest.length };
}
function homeForecastCard() {
  const f = spendForecast(); if (!f || !f.over || new Date().getDate() < 15) return '';
  return `<button class="strip" data-gotab="money"><span class="strip-i bad">📈</span><span class="strip-t"><span>Heading over your limit this month</span><b class="num">≈ ${inr(f.total)} vs ${inr(f.limit)}</b></span><span class="strip-a">See ›</span></button>`;
}
function viewMonthEnd() {
  const sf = spendForecast(), sfHtml = sf ? `<section class="sec box"><div class="sec-h"><h3>Spending by month end</h3><span class="small">at your usual pace</span></div>
    <div class="kv"><span>Spent so far<br><span class="small muted">to ${esc(fDay(pDate(sf.asOf)).replace(/ \d{4}$/, ''))}</span></span><span class="num">${inr(sf.spent)}</span></div>
    <div class="kv"><span>Usually still to go<br><span class="small muted">what you spent after day ${Number(sf.asOf.slice(8, 10))} in the last ${sf.months} months – EMIs, rent, bills too</span></span><span class="num">+${inr(sf.more)}</span></div>
    <div class="kv"><span><b>Likely total</b></span><span class="num ${sf.over ? 'bad' : 'good'}"><b>${inr(sf.total)}</b></span></div>
    ${sf.limit != null ? `<p class="small ${sf.over ? 'bad' : 'good'}" style="margin:8px 0 0">${sf.over ? `About ${inr(sf.total - sf.limit)} over your net-pay limit of ${inr(sf.limit)}. Cutting about ${inr((sf.total - sf.limit) / Math.max(1, new Date(new Date().getFullYear(), new Date().getMonth() + 1, 0).getDate() - new Date().getDate() + 1))} a day for the rest of the month would close it.` : `About ${inr(sf.limit - sf.total)} under your net-pay limit of ${inr(sf.limit)}.`}</p>` : ''}</section>` : '';
  const f = forecast(); if (!f) return sfHtml;
  return `<section class="sec box"><div class="sec-h"><h3>Month-end forecast</h3><span class="small">${fDay(f.endDate).replace(/ \d{4}$/, '')}</span></div>
    <div class="kv"><span>In your banks now<br><span class="small muted">${f.asOf ? 'as of ' + esc(fDay(f.asOf)) : ''}</span></span><span class="num">${inr(f.now)}</span></div>
    ${f.salary ? `<div class="kv"><span>Salary still to come</span><span class="num good">+${inr(f.salary)}</span></div>` : ''}
    <div class="kv"><span>SIPs and bills still due<br><span class="small muted">${esc(f.fixedNames.slice(0, 4).join(', ')) || 'none tracked'}</span></span><span class="num">−${inr(f.fixed)}</span></div>
    <div class="kv"><span>Usual day-to-day spending<br><span class="small muted">3-month average, rest of the month</span></span><span class="num">−${inr(f.variable)}</span></div>
    <div class="kv"><span><b>Expected at month end</b></span><span class="num ${f.end < 0 ? 'bad' : ''}"><b>${inr(f.end)}</b></span></div></section>` + sfHtml;
}

/* ======================================================================
   Insurance cover check (app/profile.json)
   ====================================================================== */
/* Cover already typed in Excel's LIC sheet (LIC sum assured, HDFC Life term cover, HDFC ERGO sum insured) */
function excelCover() {
  const sh = sheetList().find(x => x.name === 'LIC'); if (!sh) return null;
  const val = re => { for (const r of sh.rows || []) { const c = r.c || []; if (re.test(String(c[0] || ''))) { const v = Number(String(c[1] || '').replace(/[^0-9.]/g, '')); if (v) return v; } } return 0; };
  const lic = val(/^LIC sum assured/i), term = val(/term cover/i), total = val(/^Total life cover/i), health = val(/^Health sum insured/i) || val(/^Sum insured/i);
  const life = total || lic + term;
  return life || health ? { life, health, lic, term } : null;
}
function viewCover() { let g = ''; try { g = viewCoverGap(); } catch (e) {} return viewCover0() + g; }
function viewCover0() {
  const p = state.docs.profile || {}, k = kpis(), net = netPay(), yearly = isFinite(net) ? net * 12 : 0, loans = n(k.loans_owed) || 0, xc = excelCover();
  const needLife = Math.round((yearly * 10 + loans) / 100000) * 100000, life = Number(p.lifeCover) || (xc && xc.life) || 0, health = Number(p.healthCover) || (xc && xc.health) || 0, people = Number(p.people) || 1;
  const needHealth = people > 2 ? 1000000 : 500000;
  const row = (l, have, need, why) => `<div class="kv"><span>${l}<br><span class="small muted">${why}</span></span><span class="num" style="text-align:right">${inr(have)}<br><span class="small ${have >= need ? 'good' : 'bad'}">${have >= need ? 'enough' : `short by ${inr(need - have)}`}</span></span></div>`;
  return `<section class="card"><h2 style="margin-top:0">Your cover</h2>
      ${xc ? `<p class="small muted" style="margin:0 0 8px">From your Excel LIC sheet: LIC ${inr(xc.lic)} + HDFC Life term ${inr(xc.term)} = ${inr(xc.life)} life cover; HDFC ERGO health ${inr(xc.health)}. Type below only to override.</p>` : ''}
      <label class="f" for="cv-life">Life cover – all term / LIC policies (₹)</label><input class="inp num" id="cv-life" inputmode="numeric" value="${esc(p.lifeCover ?? '')}" placeholder="Sum assured">
      <label class="f" for="cv-health">Health cover – company + personal (₹)</label><input class="inp num" id="cv-health" inputmode="numeric" value="${esc(p.healthCover ?? '')}">
      <label class="f" for="cv-people">People covered by your health policy</label><input class="inp num" id="cv-people" inputmode="numeric" value="${esc(p.people ?? 1)}">
      <button class="primary" id="cv-save">Save</button></section>
    ${life || health ? `<section class="sec box"><div class="sec-h"><h3>Check</h3></div>
      ${row('Life cover', life, needLife, `About 10 × yearly take-home (${inr(yearly)}) + loans (${inr(loans)})`)}
      ${life < needLife ? `<p class="small muted" style="margin:4px 0 8px">The usual guide is 10–15 × yearly income. A <b>term plan</b> is the cheap way to fill the gap – for a healthy non-smoker in their early 30s, ₹1 crore of cover to age 60 is roughly ₹12,000–18,000 a year (get quotes; buy online from the insurer, not through a bank). LIC endowment policies give little cover for their premium – count only their sum assured here.</p>` : ''}
      ${row('Health cover', health, needHealth, people > 2 ? '₹10 lakh is a sensible floor for a family' : '₹5 lakh is a sensible floor for one or two people')}
      <p class="small muted" style="margin:8px 0 0">Rules of thumb, not advice. Company health cover ends when you change jobs, so personal cover matters.</p></section>` : ''}`;
}
function bindCover() {
  [['cv-life', 'life'], ['cv-health', 'health']].forEach(([id, k]) => liveType(id, v => { state.coverDraft = Object.assign({}, state.coverDraft, { [k]: numOf(v) || null }); }));
  const $ = id => document.getElementById(id);
  $('cv-save').onclick = async () => {
    const v = x => { const t = $(x).value.replace(/[,₹\s]/g, ''); return t === '' ? null : Number(t); };
    const prof = { ...(state.docs.profile || {}), lifeCover: v('cv-life'), healthCover: v('cv-health'), people: v('cv-people') || 1 };
    const old = state.docs.profile; state.coverDraft = null; state.docs.profile = prof;
    try { await saveDoc('profile', 'Insurance cover'); toast('Saved'); } catch (e) { state.docs.profile = old; toast(e.message || 'Couldn’t reach GitHub'); }
    render();
  };
}

/* ======================================================================
   Coaching: monthly fee per client (who still owes), costs, profit, tax set aside (app/coaching.json)
   ====================================================================== */
function viewCoachingMoney() {
  const c = state.docs.coaching || {}, fees = c.fees || {}, list = receiptsList(), inrOf = r => r.cur === '₹' ? Number(r.total) || 0 : Number(r.inr) || 0;
  const ym = isoToday().slice(0, 7), monthOf = r => r.month || String(r.date || '').slice(0, 7);
  const clients = [...new Set(list.map(r => r.client).filter(Boolean))].sort();
  const got = cl => list.filter(r => r.client === cl && monthOf(r) === ym).reduce((s, r) => s + inrOf(r), 0);
  const owed = Object.entries(fees).filter(([cl, f]) => Number(f) > 0).map(([cl, f]) => ({ cl, f: Number(f), got: got(cl) })).filter(x => x.got < x.f);
  const inc = list.filter(r => monthOf(r) === ym).reduce((s, r) => s + inrOf(r), 0), costs = Number(c.costs) || 0, taxPct = Number(c.taxPct ?? 10);
  return `<section class="sec box"><div class="sec-h"><h3>Still to pay this month</h3></div>
      ${owed.length ? owed.map(x => `<div class="kv"><span>${esc(x.cl)}<br><span class="small muted">fee ${inr(x.f)}${x.got ? `, paid ${inr(x.got)}` : ''}</span></span><span class="num warn">${inr(x.f - x.got)}</span></div>`).join('')
        : `<p class="small muted" style="margin:0">${Object.keys(fees).length ? 'Everyone has paid this month.' : 'Set each client’s monthly fee below to see who still owes you.'}</p>`}</section>
    <section class="sec box"><div class="sec-h"><h3>Profit this month</h3></div>
      <div class="kv"><span>Coaching income</span><span class="num">${inr(inc)}</span></div>
      <div class="kv"><span>Costs (tools, transfer fees…)</span><span class="num">−${inr(costs)}</span></div>
      <div class="kv"><span><b>Profit</b></span><span class="num"><b>${inr(inc - costs)}</b></span></div>
      <div class="kv"><span>Set aside for tax (${taxPct}%)</span><span class="num warn">${inr(Math.max(0, (inc - costs) * taxPct / 100))}</span></div></section>
    <section class="card"><h2 style="margin-top:0">Fees and costs</h2>
      ${clients.map((cl, i) => `<label class="f" for="cf-${i}">${esc(cl)} – monthly fee (₹)</label><input class="inp num" id="cf-${i}" data-cl="${esc(cl)}" inputmode="decimal" value="${esc(fees[cl] ?? '')}" placeholder="leave empty if not monthly">`).join('') || '<p class="small muted">Clients appear here once you have receipts.</p>'}
      <label class="f" for="cf-costs">Monthly costs (₹)</label><input class="inp num" id="cf-costs" inputmode="decimal" value="${esc(c.costs ?? '')}">
      <label class="f" for="cf-tax">Set aside for tax (%)</label><input class="inp num" id="cf-tax" inputmode="decimal" value="${esc(taxPct)}">
      <button class="primary" id="cf-save">Save</button></section>`;
}
function bindCoachingMoney() {
  const s = document.getElementById('cf-save'); if (!s) return;
  s.onclick = async () => {
    const fees = {}; document.querySelectorAll('[data-cl]').forEach(i => { const v = i.value.replace(/[,₹\s]/g, ''); if (v !== '' && Number(v) > 0) fees[i.dataset.cl] = Number(v); });
    const num2 = id => { const v = document.getElementById(id).value.replace(/[,₹\s%]/g, ''); return v === '' ? null : Number(v); };
    const old = state.docs.coaching; state.docs.coaching = { fees, costs: num2('cf-costs') || 0, taxPct: num2('cf-tax') ?? 10 };
    try { await saveDoc('coaching', 'Coaching fees and costs'); toast('Saved'); } catch (e) { state.docs.coaching = old; toast(e.message || 'Couldn’t reach GitHub'); }
    render();
  };
}

/* ======================================================================
   This phone: install / notifications / storage check, token expiry
   ====================================================================== */
function viewPhoneCheck() {
  const standalone = matchMedia('(display-mode: standalone)').matches || navigator.standalone === true;
  const perm = 'Notification' in window ? Notification.permission : 'unsupported', sw = 'serviceWorker' in navigator && !!navigator.serviceWorker.controller;
  const ios = /iPhone|iPad/.test(navigator.userAgent);
  const line = (ok, t, fix) => `<div class="kv"><span>${t}${!ok && fix ? `<br><span class="small muted">${fix}</span>` : ''}</span><span class="small ${ok ? 'good' : 'warn'}">${ok ? '✓' : 'Fix'}</span></div>`;
  const te = tokenDays();
  return `<section class="card"><h2 style="margin-top:0">This phone</h2>
    ${line(standalone, 'Installed on the home screen', ios ? 'Safari → Share → Add to Home Screen, then open MyMoney from the icon' : 'Chrome menu ⋮ → Add to Home screen / Install app, then open it from the icon')}
    ${line(perm === 'granted', 'Notifications allowed', perm === 'denied' ? 'Blocked – allow them in the phone’s Settings → Apps → Chrome / MyMoney → Notifications' : 'Turn them on in Notifications and settings')}
    ${line(sw, 'Works offline', 'Close and reopen the app once')}
    ${line(!!state.storageSafe, 'Data kept safe from clean-up', 'Install the app – installed apps keep their storage')}
    ${line(te == null || te > 14, te == null ? 'GitHub token expiry (Excel reports it after the next sync)' : `GitHub token expires in ${te} days`, 'Make a new token on GitHub and paste it here and in Excel’s AppLink')}
  </section>`;
}
function tokenDays() {
  const s = state.data && state.data.tokenExpires; if (!s) return null;
  const d = new Date(String(s).replace(' UTC', 'Z').replace(' ', 'T').replace(/ ([+-]\d{4})$/, '$1'));
  return isNaN(d) ? null : Math.floor((d - Date.now()) / DAY);
}

/* ======================================================================
   Monthly review: last month vs plan, what went over, three suggestions
   ====================================================================== */
function monthReview() {
  const k = kpis(), ym = String(k.month || '').slice(0, 7), mrow = tbl('AppMonthly').find(r => String(r.Month).startsWith(ym)) || {};
  const plan = activePlan(), net = netPay(), limit = spendLimit(net, plan);
  const rows = tbl('AppBudget').filter(r => r.Category).map(r => {
    const lim = plan.limits && plan.limits[r.Category] != null ? Number(plan.limits[r.Category]) : n(r.Target);
    return { cat: r.Category, spent: n(r.Spent) || 0, lim: lim || 0 };
  });
  const over = rows.filter(r => r.lim > 0 && r.spent > r.lim * 1.02).sort((a, b) => (b.spent - b.lim) - (a.spent - a.lim));
  const sugg = [];
  const rate = Number(k.savings_rate) || 0, target = Number(k.savings_target) || 0.2;
  const flex = over.find(o => !FIXED.has(o.cat) && !/Credit Card|UPI – Other/i.test(o.cat));     // fixed costs (EMIs, rent) can't simply be capped
  if (flex) sugg.push(`Cap ${flex.cat} at ${inr(flex.lim)} – it was ${inr(flex.spent)}, ${inr(flex.spent - flex.lim)} over.`);
  const cc = over.find(o => /Credit Card/i.test(o.cat));
  if (cc && sugg.length < 2) sugg.push(`Card bills were ${inr(cc.spent)}. Check the card statement for spends that belong in other categories, and keep new card spends inside the plan.`);
  const upi = rows.find(r => /UPI – Other/i.test(r.cat));
  if (upi && upi.spent > 5000) sugg.push(`${inr(upi.spent)} went to “UPI – Other”. Sort those payees into real categories so the plan is accurate (Money → Sort UPI).`);
  if (rate < target) sugg.push(`You saved ${Math.round(rate * 100)}% of income – aim for ${Math.round(target * 100)}%. Moving ${inr((target - rate) * (Number(mrow.Income) || 0))} a month into a SIP right after salary day closes the gap.`);
  const tr = categoryTrends().find(x => x.diff > 2000);
  if (tr && sugg.length < 3) sugg.push(`${tr.name} is rising: ${inr(tr.now)} against a usual ${inr(tr.avg)}.`);
  if (sugg.length < 3 && (inv() || {}).epf) sugg.push('Check Tax → 80C before March so nothing is left unused.');
  if (sugg.length < 3 && n(k.loans_owed) > 0) sugg.push(`Loans still owed: ${inr(k.loans_owed)}. Even a small prepayment saves interest (Money → Loans).`);
  return { ym, mrow, limit, spent: Number(mrow.Spending) || n(k.spending_month) || 0, over, sugg: sugg.slice(0, 3), rate, target };
}


/* ======================================================================
   Sort "UPI – Other": group by payee, give each payee a real category
   ====================================================================== */
function upiGroups() {
  const since = new Date(); since.setMonth(since.getMonth() - (state.sortAll ? 600 : 6));
  const g = {};
  for (const t of allTx()) {
    if (t._pending || t.Type !== 'Expenses' || !/UPI – Other|Uncategorised/i.test(t.Category)) continue;
    const d = pDate(t.Date); if (!d || d < since) continue;
    const p = upiParts(t.Details).payee; if (!p) continue;
    const key = p.toUpperCase(), o = g[key] || (g[key] = { payee: p, n: 0, sum: 0, last: t, cat: t.Category });
    o.n++; o.sum += spendAmt(t); if (t.Date > o.last.Date) o.last = t;
  }
  return Object.values(g).sort((a, b) => b.sum - a.sum);
}
function viewSort() {
  const gs = upiGroups(), cats = catsFor('Expenses'), tot = gs.reduce((s, x) => s + x.sum, 0);
  const shown = state.sortMore ? gs.length : 40, cnt = gs.reduce((s, x) => s + x.n, 0);
  const np = newPayees();
  return `${np.length ? viewNewPayees().replace(/<p class="note">[\s\S]*?<\/p>\s*$/, '') : ''}<section class="hero"><p class="hero-k" style="margin-top:0">“UPI – Other”, ${state.sortAll ? 'all time' : 'last 6 months'}</p><h2 class="hero-v num">${inr(tot)}</h2>
      <p class="hero-s" style="margin:0">${cnt} payments to ${gs.length} payees left to sort. UPI payments up to ₹3,000 go to Utilities automatically (in Excel); bigger ones wait here for you to choose.</p></section>
    <div class="seg" id="sort-range" style="margin:0 0 12px">${[['6', 'Last 6 months'], ['all', 'All time']].map(([v, l]) => `<button data-v="${v}" class="${(v === 'all') === !!state.sortAll ? 'on' : ''}">${l}</button>`).join('')}</div>
    <section class="sec box">${gs.slice(0, shown).map((x, i) => `<div class="sortrow"><div class="row"><span><b>${esc(nickOf(x.payee) || x.payee)}</b>${nickOf(x.payee) ? ` <span class="small muted">(${esc(x.payee)})</span>` : ''}<br><span class="small muted">${x.n} payment${x.n === 1 ? '' : 's'} · last ${esc(fDay(pDate(x.last.Date)))}</span></span><b class="num">${inr(x.sum)}</b></div>
        <div class="row" style="gap:8px;margin-top:6px">${broadPayee(x.payee) ? `<span class="small muted">Name also matches other payments – change these one by one in Transactions</span>` : `<select class="inp ${(state.sortPick || {})[x.payee] ? 'picked' : ''}" data-sort-cat="${i}"><option value="">${state.sortRest === true ? 'Utilities (not chosen)' : 'Choose category…'}</option>${cats.filter(c => !/UPI – Other/.test(c)).map(c => `<option ${(state.sortPick || {})[x.payee] === c ? 'selected' : ''}>${esc(c)}</option>`).join('')}</select>`}</div></div>`).join('') || '<p class="small muted">Nothing left in “UPI – Other”.</p>'}
      ${gs.length > shown ? `<button class="more-btn" data-sort-more>Show all ${gs.length} payees</button>` : ''}</section>
    ${gs.length || np.length ? (() => { const ok = gs.slice(0, shown).filter(x => !broadPayee(x.payee)), upiPicked = ok.filter(x => (state.sortPick || {})[x.payee]).length, picked = upiPicked + Object.keys(state.npPick || {}).length, rest = state.sortRest === true ? ok.length - upiPicked : 0;
      return `<div class="sort-bar"><label class="tick small"><input type="checkbox" id="sort-rest" ${state.sortRest === true ? 'checked' : ''}> Payees I don’t choose → Utilities</label>
        <button class="primary" id="sort-save" ${picked + rest ? '' : 'disabled'} style="margin:6px 0 0">${state.sortBusy ? 'Saving…' : `Save ${picked} choice${picked === 1 ? '' : 's'}${rest ? ` + ${rest} to Utilities` : ''}`}</button></div>`; })() : ''}
    <p class="note">Pick categories for as many payees as you like, then save once. Each choice becomes a rule for that payee – past and future payments move – and Excel adds them next time it opens.${state.sortMore ? '' : ' “Not chosen → Utilities” only applies to the payees shown on this screen.'}</p>`;
}
function bindSort() {
  const gs = upiGroups();
  document.querySelectorAll('#sort-range button').forEach(b => b.onclick = () => { state.sortAll = b.dataset.v === 'all'; render(); });
  const more = document.querySelector('[data-sort-more]'); if (more) more.onclick = () => { state.sortMore = true; render(); };
  const shown = state.sortMore ? gs.length : 40;
  document.querySelectorAll('[data-sort-cat]').forEach(sel => sel.onchange = () => { const g = gs[Number(sel.dataset.sortCat)], pk = state.sortPick || (state.sortPick = {}); if (sel.value) pk[g.payee] = sel.value; else delete pk[g.payee]; render(); });
  const rest = document.getElementById('sort-rest'); if (rest) rest.onchange = () => { state.sortRest = rest.checked; render(); };
  const save = document.getElementById('sort-save'); if (save) save.onclick = () => sortSaveAll(true);
}

/* ======================================================================
   Where the money goes: top payees by month, and small UPI spends
   ====================================================================== */
function payeeRaw(t) {
  const d = String(t.Details || '').replace(/^bank:\s*\{[^}]*\}\s*/i, '');
  if (/ATM|CASH WITHDRAWAL|NFS\//i.test(d) && !/UPI\//i.test(d)) return 'Cash (ATM)';
  const named = d.match(/(?:IMPS|NEFT|RTGS)[-/][A-Z]*\/?\d+\/([A-Za-z][^/]{2,})/i) || d.match(/^NACH\/([^/]+)/i);
  const p = upiParts(t.Details).payee && /UPI\//i.test(d) ? upiParts(t.Details).payee : named ? named[1] : describe(t, true).title || t.Category || 'Other';
  return String(p).replace(/\s+/g, ' ').trim().replace(/\b\w/g, c => c.toUpperCase()).replace(/\B\w+/g, w => w.toLowerCase());
}
function nickOf(raw) { const m = state.docs && state.docs.payees; return (m && typeof m === 'object' && !Array.isArray(m) && m[String(raw || '').trim().toUpperCase()]) || ''; }
function payeeOf(t) { const r = payeeRaw(t); return nickOf(r) || r; }
async function savePayeeName(raw, name) {
  const key = String(raw).trim().toUpperCase(), old = Object.assign({}, state.docs.payees && !Array.isArray(state.docs.payees) ? state.docs.payees : {}), map = Object.assign({}, old);
  if (name && name.trim() && name.trim().toUpperCase() !== key) map[key] = name.trim().slice(0, 40); else delete map[key];
  state.docs.payees = map; LS.set('docs', state.docs);
  try { await GH.putJson('app/payees.json', map, `Payee name: ${raw}`); toast(map[key] ? `${raw} → ${map[key]}` : 'Name removed'); }
  catch (e) { state.docs.payees = old; toast(e.message || 'Couldn’t reach GitHub – try again'); }
  render();
}
function spendMonths() {
  const set = new Set(); allTx().forEach(t => { if (t.Type === 'Expenses') set.add(String(t.Date).slice(0, 7)); });
  return [...set].filter(m => /^\d{4}-\d\d$/.test(m)).sort().reverse().slice(0, 18);
}
function viewSpends() {
  const months = spendMonths(); if (!months.length) return '<div class="empty">No spending yet.</div>';
  const m = state.spM && months.includes(state.spM) ? state.spM : months[0], prev = months[months.indexOf(m) + 1];
  const SKIP = /Self Transfer|Investments|Savings|Credit Card Bills|Loans|PF/i;
  const group = ym => { const g = {}; allTx().forEach(t => { if (t.Type !== 'Expenses' || !String(t.Date).startsWith(ym) || SKIP.test(t.Category || '')) return;
    const k = payeeOf(t), o = g[k] || (g[k] = { name: k, raw: payeeRaw(t), sum: 0, n: 0, cat: t.Category }); o.sum += spendAmt(t); o.n++; }); return g; };
  const cur = group(m), old = prev ? group(prev) : {}, top = Object.values(cur).sort((a, b) => b.sum - a.sum).slice(0, state.spAll ? 60 : 15);
  const tot = Object.values(cur).reduce((a, x) => a + x.sum, 0);
  // small UPI spends (under ₹200) – last 12 months
  const small = {}; allTx().forEach(t => { const a = spendAmt(t); if (t.Type === 'Expenses' && a > 0 && a < 200 && /UPI|PAYTM|PHONEPE|GPAY/i.test(String(t.Details || '') + t.Category))
    { const k = String(t.Date).slice(0, 7); const o = small[k] || (small[k] = { sum: 0, n: 0 }); o.sum += a; o.n++; } });
  const sm = months.slice(0, 12).reverse().map(k => ({ k, ...(small[k] || { sum: 0, n: 0 }) })), smMax = Math.max(1, ...sm.map(x => x.sum));
  const yr = sm.reduce((a, x) => a + x.sum, 0), full = sm.filter(x => x.k < isoToday().slice(0, 7)), avg = full.length ? full.reduce((a, x) => a + x.sum, 0) / full.length : 0;
  return `<section class="card"><label class="f" for="sp-m">Month</label><select class="inp" id="sp-m">${months.map(x => `<option value="${x}" ${x === m ? 'selected' : ''}>${ymLabel(x)}</option>`).join('')}</select></section>
    <section class="sec box"><div class="sec-h"><h3>Top payees, ${ymLabel(m)}</h3><span class="small muted num">${inr(tot)}</span></div>
      ${top.map(x => { const o = old[x.name], d = o ? x.sum - o.sum : null;
        if (state.pyEdit === x.raw) return `<div class="py-edit"><label class="f" for="py-name">Name for “${esc(x.raw)}”</label><div class="row" style="gap:8px"><input class="inp" id="py-name" value="${esc(nickOf(x.raw) || x.raw)}" maxlength="40"><button class="chip" id="py-save">Save</button><button class="chip" id="py-cancel">Cancel</button></div>
          <p class="small muted" style="margin:6px 0 0">Your bank shortens names to 8 letters. The new name shows everywhere in the app${nickOf(x.raw) ? ' – clear it to go back to the bank’s name' : ''}.</p></div>`;
        return `<div class="kv"><span>${esc(x.name)} <button class="py-pen" data-py="${esc(x.raw)}" aria-label="Rename ${esc(x.name)}">✎</button><br><span class="small muted">${x.n} payment${x.n === 1 ? '' : 's'} · ${esc(x.cat)}${x.name !== x.raw ? ' · bank: ' + esc(x.raw) : ''}</span></span><span style="text-align:right"><b class="num">${inr(x.sum)}</b><br><span class="small ${d == null || Math.abs(d) < 1 ? 'muted' : d > 0 ? 'bad' : 'good'}">${d == null ? 'new this month' : Math.abs(d) < 1 ? 'same as ' + MON[pDate(prev + '-01').getMonth()] : (d > 0 ? '+' : '−') + inr(Math.abs(d)) + ' vs ' + MON[pDate(prev + '-01').getMonth()]}</span></span></div>`; }).join('')}
      ${Object.keys(cur).length > 15 ? `<button class="more-btn" data-sp-all>${state.spAll ? 'Show top 15' : `Show all ${Object.keys(cur).length}`}</button>` : ''}
      <p class="small muted" style="margin:8px 0 0">Leaves out transfers between your accounts, investments, loan EMIs and card bill payments.</p></section>
    <section class="sec box"><div class="sec-h"><h3>Small UPI spends (under ₹200)</h3></div>
      <p style="margin:0 0 10px">About <b class="num">${inr(avg)}</b> a month – <b class="num">${inr(yr)}</b> in the last 12 months.</p>
      <div class="bars">${sm.map(x => `<div class="bar-c" title="${ymLabel(x.k)}: ${inr(x.sum)}"><i style="height:${(x.sum / smMax * 100).toFixed(1)}%"></i><span>${MON[pDate(x.k + '-01').getMonth()].slice(0, 1)}</span></div>`).join('')}</div>
      <p class="small muted" style="margin:8px 0 0">${sm[sm.length - 1].n} small payments so far in ${ymLabel(sm[sm.length - 1].k)}.</p></section>`;
}
function bindSpends() {
  const s = document.getElementById('sp-m'); if (s) s.onchange = () => { state.spM = s.value; render(); };
  const a = document.querySelector('[data-sp-all]'); if (a) a.onclick = () => { state.spAll = !state.spAll; render(); };
  document.querySelectorAll('[data-py]').forEach(b => b.onclick = () => { state.pyEdit = b.dataset.py; render(); const i = document.getElementById('py-name'); if (i) { i.focus(); i.select(); } });
  const c = document.getElementById('py-cancel'); if (c) c.onclick = () => { state.pyEdit = null; render(); };
  const sv = document.getElementById('py-save'); if (sv) sv.onclick = () => { const raw = state.pyEdit; state.pyEdit = null; sv.disabled = true; savePayeeName(raw, document.getElementById('py-name').value); };
}

/* ======================================================================
   Can I afford it?
   ====================================================================== */
function viewAfford() {
  const A = state.afford || (state.afford = { price: '', mode: 'cash', months: 12, rate: 16 });
  const w = worthNow(), bank = w.banks.reduce((a, x) => a + x.bal, 0), net = netPay(), p = activePlan(), k = kpis();
  const ym = isoToday().slice(0, 7), mrows = tbl('AppMonthly').filter(r => String(r.Month).slice(0, 7) < ym).slice(-6), spendAvg = mrows.length ? mrows.reduce((a, r) => a + (Number(r.Spending) || 0), 0) / mrows.length : 0;
  const price = num(A.price) || 0, emiNow = allLoans().filter(l => !l.cleared && l.owed > 0).reduce((a, l) => a + (l.emi || 0), 0);
  const r = (Number(A.rate) || 0) / 1200, nM = Math.max(1, Number(A.months) || 1), emi = A.mode === 'emi' && price ? (r ? price * r / (1 - Math.pow(1 + r, -nM)) : price / nM) : 0;
  const interest = emi ? emi * nM - price : 0, bankAfter = A.mode === 'cash' ? bank - price : bank, efBefore = spendAvg ? bank / spendAvg : 0, efAfter = spendAvg ? bankAfter / spendAvg : 0;
  const emiShare = isFinite(net) && net > 0 ? (emiNow + emi) / net : null, limit = spendLimit(net, p);
  const checks = price ? [
    A.mode === 'cash' ? [bankAfter >= 0, bankAfter >= 0 ? `Banks after paying: ${inr(bankAfter)}` : `You’re ${inr(-bankAfter)} short in your banks`] : null,
    spendAvg ? [efAfter >= 3, `Emergency fund: ${efBefore.toFixed(1)} → ${efAfter.toFixed(1)} months of spending${efAfter < 3 ? ' (below 3 months)' : ''}`] : null,
    A.mode === 'emi' ? [emiShare == null || emiShare <= 0.4, `EMIs would take ${emiShare == null ? '–' : Math.round(emiShare * 100) + '%'} of your net pay${emiShare > 0.4 ? ' – more than the 40% lenders see as a stretch' : ''}`] : null,
    A.mode === 'emi' ? [interest <= price * 0.1, `Interest over ${nM} months: ${inr(interest)} (${price ? Math.round(interest / price * 100) : 0}% extra)`] : null,
    limit != null ? [limit - budgetSpent() - (A.mode === 'cash' ? price : emi) >= 0, `Left to spend this month after it: ${inr(limit - budgetSpent() - (A.mode === 'cash' ? price : emi))}`] : null,
  ].filter(Boolean) : [];
  const ok = checks.filter(c => c[0]).length;
  return `<section class="card"><h2 style="margin-top:0">Can I afford it?</h2>
      <label class="f" for="af-price">Price (₹)</label><input class="inp num" id="af-price" inputmode="decimal" value="${esc(A.price)}" placeholder="60000">
      <div class="seg" id="af-mode" style="margin-top:10px">${[['cash', 'Pay now'], ['emi', 'On EMI']].map(([v, l]) => `<button data-v="${v}" class="${A.mode === v ? 'on' : ''}">${l}</button>`).join('')}</div>
      ${A.mode === 'emi' ? `<div class="row2"><div><label class="f" for="af-m">Months</label><input class="inp num" id="af-m" inputmode="numeric" value="${esc(A.months)}"></div>
        <div><label class="f" for="af-r">Interest (% a year, 0 for no-cost EMI)</label><input class="inp num" id="af-r" inputmode="decimal" value="${esc(A.rate)}"></div></div>
        ${emi ? `<p style="margin:10px 0 0">EMI <b class="num">${inr(emi)}</b> a month for ${nM} months.</p>` : ''}` : ''}
    </section>
    ${price ? `<section class="sec box"><div class="sec-h"><h3>${ok === checks.length ? 'Looks affordable' : ok >= checks.length - 1 ? 'Possible, with care' : 'Better to wait or save first'}</h3></div>
      ${checks.map(([good, text]) => `<div class="kv"><span>${esc(text)}</span><b class="${good ? 'good' : 'bad'}">${good ? '✓' : '✗'}</b></div>`).join('')}
      <p class="small muted" style="margin:8px 0 0">Based on your last bank balances (${inr(bank)}), average spending of ${inr(spendAvg)} a month and current EMIs of ${inr(emiNow)}.</p></section>` : ''}`;
}
function bindAfford() {
  const A = state.afford, $ = id => document.getElementById(id), keep = () => { if ($('af-price')) A.price = $('af-price').value; if ($('af-m')) A.months = $('af-m').value; if ($('af-r')) A.rate = $('af-r').value; };
  ['af-price', 'af-m', 'af-r'].forEach(id => { const e = $(id); if (e) e.onchange = () => { keep(); render(); }; });
  document.querySelectorAll('#af-mode button').forEach(b => b.onclick = () => { keep(); A.mode = b.dataset.v; render(); });
}

/* ======================================================================
   Net worth milestones and savings rate (Worth tab)
   ====================================================================== */
function viewMilestones(w) {
  const ym = isoToday().slice(0, 7), rows = tbl('AppMonthly').filter(r => String(r.Month).slice(0, 7) < ym).slice(-6);
  const epf = (inv() || {}).epf || {}, pace = rows.length ? rows.reduce((a, r) => a + (Number(r.Saved) || 0) + (Number(r.LeftOver) || 0), 0) / rows.length + (Number(epf.epfMonth) || 0) : 0;
  const steps = [100000, 200000, 300000, 500000, 750000, 1000000, 1500000, 2000000, 2500000, 5000000, 10000000], nw = w.net;
  const next = steps.filter(s => s > nw).slice(0, 3), passed = steps.filter(s => s <= nw).pop();
  const seen = LS.get('nwMilestone', 0);
  if (passed && passed > seen) { LS.set('nwMilestone', passed); if (seen) setTimeout(() => toast(`🎉 Your net worth passed ${inr(passed)}!`), 300); }
  const when = s => { if (!(pace > 0)) return null; const m = Math.ceil((s - nw) / pace), d = new Date(); d.setMonth(d.getMonth() + m); return { m, d }; };
  return `<section class="sec box"><div class="sec-h"><h3>Net worth milestones</h3></div>
    <p style="margin:0 0 8px">${passed ? `Passed <b class="num">${inr(passed)}</b>. ` : ''}At your pace of about <b class="num ${pace > 0 ? 'good' : 'bad'}">${pace >= 0 ? '+' : '−'}${inr(Math.abs(pace))}</b> a month:</p>
    ${next.map(s => { const x = when(s); return `<div class="kv"><span>${inr(s)}</span><span>${x ? `${MON[x.d.getMonth()]} ${x.d.getFullYear()} <span class="small muted">· ${x.m < 12 ? x.m + ' months' : (x.m / 12).toFixed(1) + ' years'}</span>` : '<span class="muted">not at this pace</span>'}</span></div>`; }).join('')}
    <p class="small muted" style="margin:8px 0 0">Pace = average of investments plus money left over, last ${rows.length} months, plus PF; market growth would make it sooner.</p></section>`;
}
function viewSavingsRate() {
  // saved from your in-hand salary: money moved to investments (SIPs, PPF, stocks) ÷ the salary that paid for that month; LIC optional
  const ym = isoToday().slice(0, 7), lic = LS.get('srLic', true), by = {};
  for (const t of allTx()) { const k = String(t.Date).slice(0, 7); if (k >= ym) continue; const a = spendAmt(t);
    if (t.Type === 'Savings' && /Investments/i.test(t.Category || '')) by[k] = (by[k] || 0) + a;
    else if (lic && t.Type === 'Expenses' && /Insurance/i.test(t.Category || '') && /LIC OF INDIA|NACH\/LIC/i.test(t.Details || '')) by[k] = (by[k] || 0) + a; }
  const months = []; for (let i = 12; i >= 1; i--) { const d = new Date(); months.push(ymKey(new Date(d.getFullYear(), d.getMonth() - i, 1))); }
  const pts = months.map(k => ({ k, net: netPay(k), s: by[k] || 0 })).filter(p => isFinite(p.net) && p.net > 0).map(p => ({ ...p, v: p.s / p.net * 100 }));
  if (pts.length < 2) return '';
  const target = LS.get('srTarget', 20);
  const max = Math.max(target + 10, ...pts.map(p => p.v)), min = Math.min(0, ...pts.map(p => p.v)), span = max - min, avg = pts.reduce((a, p) => a + p.v, 0) / pts.length;
  const y = v => ((max - v) / span * 100).toFixed(1);
  return `<section class="sec box"><div class="sec-h"><h3>Savings rate</h3><span class="small muted">target ${target}%</span></div>
    <p style="margin:0 0 8px">You saved <b class="${avg >= target ? 'good' : avg >= 0 ? 'warn' : 'bad'}">${Math.round(avg)}%</b> of your in-hand salary on average over ${pts.length} months.</p>
    <div class="sr-chart"><i class="sr-t" style="top:${y(target)}%"></i><i class="sr-z" style="top:${y(0)}%"></i>${pts.map(p => `<div class="sr-c" title="${ymLabel(p.k)}: ${Math.round(p.v)}%"><b class="${p.v >= target ? 'ok' : p.v >= 0 ? 'mid' : 'neg'}" style="top:${p.v >= 0 ? y(p.v) : y(0)}%;height:${(Math.abs(p.v) / span * 100).toFixed(1)}%"></b><span>${MON[pDate(p.k + '-01').getMonth()].slice(0, 1)}</span></div>`).join('')}</div>
    <div class="row2" style="margin-top:8px"><button class="secondary" data-sr="-5" style="margin:0">Target −5%</button><button class="secondary" data-sr="5" style="margin:0">Target +5%</button></div>
    <label class="small" style="display:flex;gap:8px;align-items:center;margin:8px 0 0"><input type="checkbox" id="sr-lic" ${lic ? 'checked' : ''}> Count the LIC premium as saving</label>
    <p class="small muted" style="margin:8px 0 0">Savings rate = what went into SIPs, PPF and stocks${lic ? ' (plus LIC)' : ''} ÷ your in-hand salary for that month. EPF, part-time income and family money aren’t counted.</p></section>`;
}

/* ======================================================================
   Rent receipts for HRA
   ====================================================================== */
function viewRent() {
  const prof = (state.docs && state.docs.profile) || {}, R = state.rent || (state.rent = Object.assign({ tenant: prof.name || '', landlord: '', pan: '', address: '', rent: '', from: '', to: '' }, LS.get('rentInfo', {})));
  if (!R.rent || !R.landlord) {      // suggest from regular Housing transfers
    const g = {}; tbl('AppRecent').forEach(t => { if (t.Type === 'Expenses' && /housing|rent/i.test(t.Category || '') && /IMPS|NEFT|UPI/i.test(t.Details || '')) { const p = (String(t.Details).match(/IMPS-OPM\/\d+\/([^/]+)/) || [])[1] || upiParts(t.Details).payee; if (p) { const k = p.trim() + '|' + n(t.Amount); g[k] = (g[k] || 0) + 1; } } });
    const best = Object.entries(g).sort((a, b) => b[1] - a[1])[0]; if (best) { const [nm, amt] = best[0].split('|'); R.landlord = R.landlord || nm.replace(/\b\w/g, c => c.toUpperCase()).replace(/\B\w+/g, x => x.toLowerCase()); R.rent = R.rent || amt; }
  }
  const fy = fyOf(isoToday()), fyS = Number(fy.slice(0, 4)); R.from = R.from || `${fyS}-04`; R.to = R.to || isoToday().slice(0, 7);
  const months = []; for (let d = pDate(R.from + '-01'); d && d <= pDate(R.to + '-01'); d = new Date(d.getFullYear(), d.getMonth() + 1, 1)) months.push(new Date(d));
  const yearly = (num(R.rent) || 0) * 12, needPan = yearly > 100000;
  return `<section class="card noprint"><h2 style="margin-top:0">Rent receipts</h2>
      <p class="small muted" style="margin:0 0 8px">For HRA: one receipt a month, for your employer or ITR. Print or save as PDF, then get them signed.</p>
      <label class="f" for="rt-tenant">Your name</label><input class="inp" id="rt-tenant" value="${esc(R.tenant)}">
      <label class="f" for="rt-landlord">Landlord’s name</label><input class="inp" id="rt-landlord" value="${esc(R.landlord)}">
      <label class="f" for="rt-pan">Landlord’s PAN ${needPan ? '(needed – rent is over ₹1 lakh a year)' : '(optional)'}</label><input class="inp" id="rt-pan" value="${esc(R.pan)}" maxlength="10" autocapitalize="characters" placeholder="ABCDE1234F">
      <label class="f" for="rt-addr">Rented house address</label><input class="inp" id="rt-addr" value="${esc(R.address)}">
      <label class="f" for="rt-rent">Rent a month (₹)</label><input class="inp num" id="rt-rent" inputmode="decimal" value="${esc(R.rent)}">
      <div class="row2"><div><label class="f" for="rt-from">From</label><input class="inp" id="rt-from" type="month" value="${esc(R.from)}"></div><div><label class="f" for="rt-to">To</label><input class="inp" id="rt-to" type="month" value="${esc(R.to)}"></div></div>
      <button class="primary" id="rt-print">Print / save PDF (${months.length} receipt${months.length === 1 ? '' : 's'})</button></section>
    <div class="rent-receipts">${R.rent && R.landlord ? months.map(d => { const end = new Date(d.getFullYear(), d.getMonth() + 1, 0);
      return `<div class="rent-r"><h3>Rent receipt – ${MONF[d.getMonth()]} ${d.getFullYear()}</h3>
        <p>Received a sum of <b>${inr(num(R.rent))}</b> (Rupees ${esc(inWords(num(R.rent)))} only) from <b>${esc(R.tenant || '________')}</b> towards rent for the period 1 ${MONF[d.getMonth()]} ${d.getFullYear()} to ${end.getDate()} ${MONF[d.getMonth()]} ${d.getFullYear()}, for the property at ${esc(R.address || '________')}.</p>
        <div class="rent-sig"><span>Landlord: <b>${esc(R.landlord)}</b>${R.pan ? `<br>PAN: ${esc(R.pan.toUpperCase())}` : ''}<br>Date: ${end.getDate()} ${MON[d.getMonth()]} ${d.getFullYear()}</span><span class="rent-sign">Signature</span></div></div>`; }).join('') : ''}</div>`;
}
function inWords(x) {
  x = Math.round(x); if (!x) return 'Zero';
  const a = ['', 'One', 'Two', 'Three', 'Four', 'Five', 'Six', 'Seven', 'Eight', 'Nine', 'Ten', 'Eleven', 'Twelve', 'Thirteen', 'Fourteen', 'Fifteen', 'Sixteen', 'Seventeen', 'Eighteen', 'Nineteen'];
  const b = ['', '', 'Twenty', 'Thirty', 'Forty', 'Fifty', 'Sixty', 'Seventy', 'Eighty', 'Ninety'];
  const two = v => v < 20 ? a[v] : b[Math.floor(v / 10)] + (v % 10 ? ' ' + a[v % 10] : ''), three = v => (v >= 100 ? a[Math.floor(v / 100)] + ' Hundred' + (v % 100 ? ' ' : '') : '') + (v % 100 ? two(v % 100) : '');
  const parts = [[10000000, 'Crore'], [100000, 'Lakh'], [1000, 'Thousand']], out = [];
  for (const [d, w] of parts) if (x >= d) { out.push(two(Math.floor(x / d)) + ' ' + w); x %= d; }
  if (x) out.push(three(x)); return out.join(' ');
}
function bindRent() {
  const R = state.rent, $ = id => document.getElementById(id), keep = () => { R.tenant = $('rt-tenant').value.trim(); R.landlord = $('rt-landlord').value.trim(); R.pan = $('rt-pan').value.trim().toUpperCase(); R.address = $('rt-addr').value.trim(); R.rent = $('rt-rent').value; R.from = $('rt-from').value; R.to = $('rt-to').value; LS.set('rentInfo', R); };
  ['rt-tenant', 'rt-landlord', 'rt-pan', 'rt-addr', 'rt-rent', 'rt-from', 'rt-to'].forEach(id => { const e = $(id); if (e) e.onchange = () => { keep(); render(); }; });
  const p = $('rt-print'); if (p) p.onclick = () => { keep(); if (R.pan && !/^[A-Z]{5}\d{4}[A-Z]$/.test(R.pan)) { toast('That PAN doesn’t look right (5 letters, 4 digits, 1 letter)'); return; } document.body.classList.add('print-rent'); render(); setTimeout(() => { window.print(); document.body.classList.remove('print-rent'); }, 200); };
}

/* ======================================================================
   Monthly money routine: a checklist from the 2nd of each month
   ====================================================================== */
let _rtMemo = null;
function routineItems() {
  const key = [state.data, state.docs && state.docs.ccards, isoToday(), JSON.stringify(LS.get('routine', {})[isoToday().slice(0, 7)] || {}), state.outbox.length, state.pending.length];
  if (_rtMemo && _rtMemo.key.every((v, i) => v === key[i])) return _rtMemo.items;
  const items = routineItems0(); _rtMemo = { key, items }; return items;
}
function routineItems0() {
  const ym = isoToday().slice(0, 7), done = LS.get('routine', {})[ym] || {}, last = ymKey(new Date(new Date().getFullYear(), new Date().getMonth() - 1, 1));
  const cov = state.data ? coverage(3).todo.filter(t => t.k === last) : [];
  const cards = (state.docs && state.docs.ccards) || [];
  const pushed = state.data && state.data.pushedAt ? new Date(state.data.pushedAt) : null;
  return [
    { id: 'stmts', t: `Upload ${ymLabel(last)} statements and payslip to Drive`, auto: true, ok: state.data && !cov.length, tab: 'coverage', hint: cov.length ? 'Missing: ' + cov.map(x => x.what.replace(/ \(.*\)$/, '')).join(', ') : '' },
    { id: 'excel', t: 'Open Excel on the PC so it takes everything in', auto: true, ok: !!pushed && (Date.now() - pushed) < 3 * DAY, tab: 'home' },
    { id: 'cards', t: 'Update what you owe on each credit card', auto: true, ok: !cards.length || cards.every(c => String(c.updated || '') >= ym + '-01' && c.outstanding != null), tab: 'ccards', hint: cards.length ? cards.filter(c => !(String(c.updated || '') >= ym + '-01' && c.outstanding != null)).map(c => c.name).join(', ') : '' },
    { id: 'match', t: 'Match card bill payments to cards', auto: true, ok: !cardPayments().length, tab: 'ccards' },
    (() => { const np = state.data ? newPayees().length : 0; return { id: 'sort', t: 'Sort new UPI payees', auto: true, ok: !np, tab: 'sort', hint: np ? `${np} new payee${np === 1 ? '' : 's'} to sort` : '' }; })(),
    { id: 'review', t: `Look over ${ymLabel(last)}: spending, budget and goals`, auto: false, ok: !!done.review, tab: 'report' },
  ];
}
function homeRoutineCard() {
  if (new Date().getDate() < 2 || !state.data) return '';
  const it = routineItems(), ok = it.filter(x => x.ok).length; if (ok === it.length) return '';
  return `<button class="strip" data-gotab="routine"><span class="strip-i">✅</span><span class="strip-t"><span>Monthly money routine</span><b>${ok} of ${it.length} done</b></span><span class="strip-a">Open ›</span></button>`;
}



/* ======================================================================
   New payees: UPI payees paid for the first time last month or this month, still in "UPI – Other"
   ====================================================================== */
function newPayees() {
  const now = new Date(), from = ymKey(new Date(now.getFullYear(), now.getMonth() - 1, 1)) + '-01', first = {}, g = {};
  for (const t of allTx()) {
    if (t.Type !== 'Expenses') continue;
    const p = upiParts(t.Details).payee; if (!p || !/UPI\//i.test(String(t.Details))) continue;
    const k = p.trim().toUpperCase(), d = String(t.Date).slice(0, 10);
    if (!first[k] || d < first[k]) first[k] = d;
    if (d >= from && /UPI – Other|Uncategorised/.test(t.Category || '')) { const o = g[k] || (g[k] = { payee: p.trim(), n: 0, sum: 0, last: t }); o.n++; o.sum += spendAmt(t); if (t.Date > o.last.Date) o.last = t; }
  }
  return Object.entries(g).filter(([k]) => first[k] >= from).map(([k, o]) => ({ ...o, first: first[k] })).sort((a, b) => b.sum - a.sum);
}
function viewNewPayees() {
  const gs = newPayees(), cats = catsFor('Expenses').filter(c => !/UPI – Other/.test(c));
  return `<section class="hero"><p class="hero-k" style="margin-top:0">New payees since ${esc(ymLabel(ymKey(new Date(new Date().getFullYear(), new Date().getMonth() - 1, 1))))}</p>
      <h2 class="hero-v">${gs.length ? gs.length + ' to sort' : 'All sorted'}</h2>
      <p class="hero-s" style="margin:0">People and shops you paid for the first time. Pick a category once – future payments to them follow.</p></section>
    <section class="sec box">${gs.map((x, i) => `<div class="sortrow"><div class="row"><span><b>${esc(nickOf(x.payee) || x.payee.replace(/\b\w+/g, w => w[0].toUpperCase() + w.slice(1).toLowerCase()))}</b><br><span class="small muted">${x.n} payment${x.n === 1 ? '' : 's'} · first ${esc(fDay(pDate(x.first)))}</span></span><b class="num">${inr(x.sum)}</b></div>
        <div class="row" style="gap:8px;margin-top:6px"><select class="inp ${(state.npPick || {})[x.payee] ? 'picked' : ''}" data-np-cat="${i}"><option value="">Choose category…</option>${cats.map(c => `<option ${(state.npPick || {})[x.payee] === c ? 'selected' : ''}>${esc(c)}</option>`).join('')}</select></div></div>`).join('') || '<p class="small muted" style="margin:0">Nothing new to sort. 🎉</p>'}</section>
    ${state.tab === 'newpay' && gs.length ? (() => { const k = Object.keys(state.npPick || {}).length; return `<div class="sort-bar"><button class="primary" id="sort-save" ${k ? '' : 'disabled'} style="margin:0">${state.sortBusy ? 'Saving…' : `Save ${k} choice${k === 1 ? '' : 's'}`}</button></div>`; })() : ''}
    <p class="note">Older payees: Money › Sort UPI.</p>`;
}
function bindNewPayees() {
  const gs = newPayees();
  document.querySelectorAll('[data-np-cat]').forEach(sel => sel.onchange = () => { const g = gs[Number(sel.dataset.npCat)], pk = state.npPick || (state.npPick = {}); if (sel.value) pk[g.payee] = sel.value; else delete pk[g.payee]; render(); });
  if (state.tab === 'newpay') { const b = document.getElementById('sort-save'); if (b) b.onclick = () => sortSaveAll(false); }
}
/* A payee name is too broad for a rule if it also appears in payments that are already sorted (rent, EMIs, card bills,
   savings, other payees) – e.g. "MOB" or "BANGALOR". Those can't be sorted here; Excel's rule would move the wrong rows. */
const BROAD_WORDS = /^(MOB|DR|CR|UPI|PAY|PAYMENT|BANGALOR|BANGALORE|RAZORPAY|PAYTM|PHONEPE|GPAY|BHARATPE|YESB|HDFC|SBIN|ICIC|UTIB|AIRP)\b/i;
function broadPayee(payee) {
  const k = String(payee || '').trim().toUpperCase(); if (k.length < 4 || BROAD_WORDS.test(k)) return true;
  const c = state._broad || (state._broad = { data: null, m: {} }); if (c.data !== state.data) { c.data = state.data; c.m = {}; }
  if (k in c.m) return c.m[k];
  return (c.m[k] = allTx().some(t => String(t.Details || '').toUpperCase().includes(k) && !(t.Type === 'Expenses' && /UPI – Other|Uncategorised/i.test(t.Category || ''))));
}
/* One save for everything picked on Sort UPI / New payees: all rules go up in a single commit */
async function sortSaveAll(withUpi) {
  const now = new Date(), stamp = now.toISOString().replace(/[-:]/g, '').slice(0, 15), todo = [];
  const np = state.npPick || {}; for (const g of newPayees()) if (np[g.payee]) todo.push({ g, cat: np[g.payee], note: 'New payee sorted from phone' });
  if (withUpi) {
    const pk = state.sortPick || {}, gs = upiGroups(), shown = state.sortMore ? gs.length : 40, done = new Set(todo.map(x => x.g.payee.toUpperCase()));
    for (const g of gs.slice(0, shown)) { if (done.has(g.payee.toUpperCase())) continue; const cat = pk[g.payee] || (state.sortRest === true ? 'Utilities' : ''); if (cat) todo.push({ g, cat, note: `Payee sorted from phone (was ${g.cat})${pk[g.payee] ? '' : ' – not chosen, Utilities'}` }); }
  }
  const skipped = todo.filter(x => broadPayee(x.g.payee)).length;
  const entries = todo.filter(x => !broadPayee(x.g.payee)).map(({ g, cat, note }, k) => ({ id: `${stamp}-${String(k).padStart(3, '0')}${Math.random().toString(36).slice(2, 5)}`, keyword: g.payee.slice(0, 60), direction: 'Debit', type: 'Expenses', category: cat,
    scope: 'payee', tx: txKey(g.last), note, createdAt: now.toISOString() }));
  if (!entries.length) { toast(skipped ? 'Those payee names also match other payments – can’t sort them here' : 'Choose at least one category'); return; }
  state.sortBusy = true; render();
  try {
    await GH.putMany(entries.map(e => ({ path: `recat/${e.id}.json`, obj: e })), `Sort UPI: ${entries.length} payees`);
    entries.forEach(e => state.recats.unshift({ id: e.id, entry: e })); LS.set('recats', state.recats); state.sortPick = {}; state.npPick = {};
    toast(`Saved ${entries.length} payees${skipped ? ` · skipped ${skipped} whose name also matches other payments` : ''} – Excel picks them up next time`);
  } catch (e) { toast(e.message || 'Couldn’t reach GitHub – nothing was saved'); }
  state.sortBusy = false; render();
}

/* ======================================================================
   Book losses: sell loss-making units and buy back, to cancel this year's taxable gains
   ====================================================================== */
function lossPlan(fy) {
  const g = gainsSummary(realisedGains(), fy), log = tradeLog().filter(r => !r.empty && !r.deleting && Number(r.units) > 0).sort((a, b) => String(a.date).localeCompare(String(b.date)));
  const yearAgo = (() => { const d = new Date(); return ymKey(new Date(d.getFullYear() - 1, d.getMonth(), 1)) + '-' + String(d.getDate()).padStart(2, '0'); })();
  const items = [];
  for (const h of invHoldings().filter(h => h.units > 1e-6 && h.price > 0 && !/debt|gilt|liquid|bond/i.test((h.type || '') + ' ' + h.name))) {
    const lots = [];
    for (const r of log.filter(r => String(r.name).toLowerCase() === h.name.toLowerCase())) {
      if (r.side === 'Buy') { lots.push({ date: String(r.date).slice(0, 10), units: Number(r.units), cost: Number(r.amount) || 0 }); continue; }
      let u = Number(r.units);
      while (u > 1e-9 && lots.length) { const l = lots[0], take = Math.min(u, l.units); l.cost -= l.cost * take / l.units; l.units -= take; u -= take; if (l.units < 1e-9) lots.shift(); }
    }
    const loss = lots.map(l => ({ ...l, value: l.units * h.price })).filter(l => l.value < l.cost - 0.5);
    if (!loss.length || loss.reduce((x, l) => x + l.cost - l.value, 0) < 50) continue;   // skip tiny losses
    const st = loss.filter(l => l.date > yearAgo), lt = loss.filter(l => l.date <= yearAgo), s = (a, f) => a.reduce((x, l) => x + f(l), 0);
    items.push({ name: h.name, isStock: /stock|share|etf/i.test(h.type || '') || !/^\d+$/.test(h.code || ''), units: s(loss, l => l.units), value: s(loss, l => l.value),
      stLoss: s(st, l => l.cost - l.value), ltLoss: s(lt, l => l.cost - l.value), allUnits: h.units, price: h.price });
  }
  items.sort((a, b) => (b.stLoss + b.ltLoss) - (a.stLoss + a.ltLoss));
  const stLoss = items.reduce((a, x) => a + x.stLoss, 0), ltLoss = items.reduce((a, x) => a + x.ltLoss, 0);
  // set-off: short-term losses against short-term gains first, then taxable long-term; long-term losses only against long-term
  const useSt = Math.min(stLoss, g.stNet), stLeft = stLoss - useSt, ltTaxable = g.ltTaxable;
  const useLt = Math.min(ltLoss, ltTaxable), useSt2 = Math.min(stLeft, ltTaxable - useLt);
  const save = (useSt * 0.20 + (useLt + useSt2) * 0.125) * 1.04, carry = stLoss + ltLoss - useSt - useLt - useSt2;
  return { g, items, stLoss, ltLoss, save, carry, useSt, gainToCancel: g.stNet + g.ltTaxable };
}
function viewLossPlan(fy) {
  const L = lossPlan(fy); if (!L.items.length) return '';
  return `<section class="sec box noprint"><div class="sec-h"><h3>Book losses to save tax</h3></div>
    <p style="margin:0 0 8px">${L.gainToCancel > 0 ? `You have <b class="num">${inr(L.gainToCancel)}</b> of taxable gain this year. ` : 'No taxable gain this year yet, so losses only carry forward. '}
      Your holdings below are in loss: <b class="num bad">${inr(L.stLoss + L.ltLoss)}</b> (short-term ${inr(L.stLoss)}, long-term ${inr(L.ltLoss)}).</p>
    ${L.items.map(x => `<div class="kv"><span>${esc(x.name)}<br><span class="small muted">sell ${x.units >= x.allUnits - 1e-6 ? 'all ' : ''}${fUnits(x.units)} ${x.isStock ? 'shares' : 'units'} (about ${inr(x.value)})${x.stLoss && x.ltLoss ? ' · short and long-term' : x.ltLoss ? ' · long-term' : ' · short-term'}</span></span><span class="num bad">−${inr(x.stLoss + x.ltLoss)}</span></div>`).join('')}
    <div class="kv"><span><b>Tax saved this year</b></span><b class="num good">${inr(L.save)}</b></div>
    <div class="kv"><span>Loss carried forward (8 years)<br><span class="small muted">only if you file your ITR by 31 July</span></span><span class="num">${inr(L.carry)}</span></div>
    <p class="small muted" style="margin:8px 0 0">Sell, then buy the same back the next trading day – you keep your holdings, and the loss is booked. Do it before 31 March. Short-term losses cancel any gain; long-term losses only cancel long-term gains. Brokerage, STT and fund exit loads apply.</p></section>`;
}

/* ======================================================================
   Card screenshot → card dues (also used when a picture is shared to MyMoney)
   ====================================================================== */
async function cardFromShot(file) {
  const list = state.docs.ccards || (state.docs.ccards = []);
  state.tab = 'ccards'; state.ccBusy = 'Reading the screenshot… (the first time takes a few seconds)'; render();
  try {
    const p = parseCardText(await ocrImage(file)), found = ['outstanding', 'limit', 'minDue', 'dueDate'].some(k => p[k] != null);
    const i = list.findIndex(c => (p.last4 && c.last4 === p.last4) || (p.bank && new RegExp(p.bank, 'i').test(c.name || '')));
    const read = {}; for (const k of ['outstanding', 'limit', 'minDue', 'dueDate', 'last4']) if (p[k] != null && p[k] !== '') read[k] = p[k];
    const base = Object.assign(i >= 0 ? { ...list[i] } : { id: uid('cc'), name: p.bank ? p.bank + ' card' : '' }, read);
    state.ccEdit = { isNew: i < 0, i, item: base, fromShot: true, found, read, guess: p.bank || '' };
  } catch (e) { toast(e.message || 'Couldn’t read that picture'); }
  state.ccBusy = null; render();
}
async function handleSharedImage() {
  if (!/(^|[?&])shared=image\b/.test(location.search)) return;
  history.replaceState(null, '', location.pathname);
  try {
    const c = await caches.open('mymoney-share'), r = await c.match('shared-image'); if (!r) { toast('Couldn’t find the shared picture – try again'); return; }
    const blob = await r.blob(); await c.delete('shared-image');
    const wait = () => state.data ? cardFromShot(new File([blob], 'shared.png', { type: blob.type || 'image/png' })) : setTimeout(wait, 400);
    wait();
  } catch (e) { toast('Couldn’t open the shared picture'); }
}
function calLink(c) {
  const d = pDate(c.dueDate); if (!d) return '';
  const ymd = x => `${x.getFullYear()}${String(x.getMonth() + 1).padStart(2, '0')}${String(x.getDate()).padStart(2, '0')}`, nx = new Date(d.getFullYear(), d.getMonth(), d.getDate() + 1);
  const q = new URLSearchParams({ action: 'TEMPLATE', text: `💳 ${c.name} bill due`, dates: `${ymd(d)}/${ymd(nx)}`, recur: `RRULE:FREQ=MONTHLY;BYMONTHDAY=${d.getDate()}`,
    details: 'Credit card payment due. Pay the full amount to avoid interest. Added from MyMoney.' });
  return 'https://calendar.google.com/calendar/render?' + q.toString();
}

/* ======================================================================
   Is the LIC policy worth it? Premiums vs what the same money would grow to
   ====================================================================== */
function licDefaults() {
  const sh = sheetList().find(s => s.name === 'LIC'), get = re => { if (!sh) return null; const r = sh.rows.find(x => re.test(String(x.c[0] || ''))); return r ? r.c[1] : null; };
  const st = String(get(/^Policy start/) || ''), m = st.match(/([A-Za-z]{3})[a-z]*\s+(\d{4})/), mi = m ? MON.findIndex(x => x.toLowerCase() === m[1].toLowerCase()) : -1;
  return { premium: num(get(/^Monthly premium/)) || 0, payYears: num(get(/^Premium paying term/)) || 16, termYears: num(get(/^Policy term/)) || 25,
    start: mi >= 0 ? `${m[2]}-${String(mi + 1).padStart(2, '0')}` : isoToday().slice(0, 7), cover: '', maturity: '', term: '' };
}
function licFv(P, N, M, a) { const r = Math.pow(1 + a, 1 / 12) - 1; let s = 0; for (let k = 0; k < N; k++) s += P * Math.pow(1 + r, M - k); return s; }
function viewLic() {
  const L = state.lic || (state.lic = Object.assign(licDefaults(), LS.get('licCalc', {})));
  const P = num(L.premium) || 0, N = Math.round((num(L.payYears) || 0) * 12), M = Math.round((num(L.termYears) || 0) * 12), mat = num(L.maturity) || 0, T = num(L.term) || 0;
  const paid = P * N, endY = (() => { const [y, m] = String(L.start).split('-').map(Number); return y ? new Date(y, m - 1 + M, 1) : null; })();
  let irr = null; if (mat > 0 && P > 0 && N > 0) { let lo = -0.2, hi = 0.3; for (let i = 0; i < 80; i++) { const mid = (lo + hi) / 2; if (licFv(P, N, M, mid) > mat) hi = mid; else lo = mid; } irr = (lo + hi) / 2; }
  const need = [['FD / PPF (7%)', 0.07], ['Index fund (11%)', 0.11]].map(([l, a]) => [l, licFv(P, N, M, a)]);
  const mf = T > 0 && T < P ? licFv(P - T, N, M, 0.11) : null;
  const verdict = irr == null ? '' : irr < 0.06 ? ['bad', 'Poor: grows slower than a fixed deposit.'] : irr < 0.08 ? ['warn', 'About the same as PPF or an FD.'] : ['good', 'Decent for a guaranteed-type policy.'];
  return `<section class="card"><h2 style="margin-top:0">Is the LIC policy worth it?</h2>
      <p class="small muted" style="margin:0 0 8px">Filled in from Excel’s LIC sheet. Add the maturity amount from your policy bond or the LIC app (sum assured + bonuses) for a full answer.</p>
      <div class="row2"><div><label class="f" for="lc-p">Premium a month (₹)</label><input class="inp num" id="lc-p" inputmode="decimal" value="${esc(L.premium)}"></div>
        <div><label class="f" for="lc-s">First premium (month)</label><input class="inp" id="lc-s" type="month" value="${esc(L.start)}"></div></div>
      <div class="row2"><div><label class="f" for="lc-n">Pay for (years)</label><input class="inp num" id="lc-n" inputmode="numeric" value="${esc(L.payYears)}"></div>
        <div><label class="f" for="lc-m">Policy ends after (years)</label><input class="inp num" id="lc-m" inputmode="numeric" value="${esc(L.termYears)}"></div></div>
      <div class="row2"><div><label class="f" for="lc-mat">Maturity amount (₹)</label><input class="inp num" id="lc-mat" inputmode="decimal" value="${esc(L.maturity)}" placeholder="from the policy"></div>
        <div><label class="f" for="lc-c">Life cover / sum assured (₹)</label><input class="inp num" id="lc-c" inputmode="decimal" value="${esc(L.cover)}"></div></div>
      <label class="f" for="lc-t">Term insurance for the same cover (₹ a month, optional)</label><input class="inp num" id="lc-t" inputmode="decimal" value="${esc(L.term)}" placeholder="e.g. 900 – from any insurer’s quote"></section>
    ${P && N && M ? `<section class="sec box"><div class="sec-h"><h3>The numbers</h3></div>
      <div class="kv"><span>You pay in total<br><span class="small muted">${N} premiums of ${inr(P)}</span></span><b class="num">${inr(paid)}</b></div>
      ${need.map(([l, v]) => `<div class="kv"><span>The same premiums in ${l}<br><span class="small muted">by ${endY ? MON[endY.getMonth()] + ' ' + endY.getFullYear() : 'the end'}</span></span><span class="num">${inr(v)}</span></div>`).join('')}
      ${mat ? `<div class="kv"><span><b>LIC pays at maturity</b></span><b class="num">${inr(mat)}</b></div>
        <div class="kv"><span><b>LIC’s return</b><br><span class="small muted">yearly, like an FD rate</span></span><b class="num ${verdict[0]}">${(irr * 100).toFixed(1)}%</b></div>
        <p class="small ${verdict[0]}" style="margin:6px 0 0">${verdict[1]}${irr < 0.08 ? ` To match an index fund LIC would have to pay ${inr(need[1][1])}.` : ''}</p>`
      : `<p class="small muted" style="margin:6px 0 0">For LIC to beat a fixed deposit it must pay more than <b>${inr(need[0][1])}</b> at maturity. Check your policy bond.</p>`}
      ${mf != null ? `<div class="kv" style="margin-top:8px"><span>Term plan ${inr(T)}/month + invest the other ${inr(P - T)} at 11%<br><span class="small muted">same life cover${L.cover ? ' of ' + inr(num(L.cover)) : ''} while you pay</span></span><b class="num good">${inr(mf)}</b></div>` : ''}
      <p class="small muted" style="margin:8px 0 0">Before stopping a policy: surrendering early usually returns much less than you paid, and a paid-up policy keeps a smaller cover. Get the surrender value from LIC and speak to an adviser – this is a comparison, not advice.</p></section>` : ''}`;
}
function bindLic() {
  const L = state.lic, $ = id => document.getElementById(id), map = { 'lc-p': 'premium', 'lc-s': 'start', 'lc-n': 'payYears', 'lc-m': 'termYears', 'lc-mat': 'maturity', 'lc-c': 'cover', 'lc-t': 'term' };
  Object.entries(map).forEach(([id, k]) => { const e = $(id); if (e) e.onchange = () => { L[k] = e.value; LS.set('licCalc', L); render(); }; });
}

/* ======================================================================
   Subscriptions check: every repeating charge, its yearly cost, keep or cancel
   ====================================================================== */
function subsList() {
  const since = (() => { const d = new Date(); return ymKey(new Date(d.getFullYear() - 1, d.getMonth(), 1)) + '-01'; })(), g = {};
  for (const t of allTx()) {
    if (t.Type !== 'Expenses' || !/Subscriptions/i.test(t.Category || '') || String(t.Date) < since) continue;
    const k = payeeOf(t), o = g[k] || (g[k] = { name: k, n: 0, sum: 0, last: '', months: new Set(), amts: [] });
    o.n++; o.sum += spendAmt(t); o.months.add(String(t.Date).slice(0, 7)); o.amts.push(spendAmt(t)); if (t.Date > o.last) o.last = String(t.Date).slice(0, 10);
  }
  return Object.values(g).map(o => ({ ...o, monthly: o.months.size >= 3, yearly: o.sum })).sort((a, b) => b.yearly - a.yearly);
}
function viewSubsCheck() {
  const l = subsList(), keep = LS.get('subKeep', {}), tot = l.reduce((a, x) => a + x.yearly, 0), cut = l.filter(x => (keep[x.name] || {}).v === 'cancel').reduce((a, x) => a + x.yearly, 0);
  const tick = (x, v, label) => `<button class="chip ${(keep[x.name] || {}).v === v ? 'on' : ''}" data-sk="${esc(x.name)}" data-v="${v}">${label}</button>`;
  return `<section class="hero"><p class="hero-k" style="margin-top:0">Subscriptions, last 12 months</p><h2 class="hero-v num">${inr(tot)}</h2>
      <p class="hero-s" style="margin:0">${l.length} services · about ${inr(tot / 12)} a month${cut ? ` · cancelling the marked ones saves ${inr(cut)} a year` : ''}</p></section>
    <section class="sec box">${l.map(x => `<div class="sortrow"><div class="row"><span><b>${esc(x.name)}</b><br><span class="small muted">${x.n} charge${x.n === 1 ? '' : 's'}${x.monthly ? ' · every month' : ''} · last ${esc(fDay(pDate(x.last)))}</span></span><b class="num">${inr(x.yearly)}<span class="small muted"> /yr</span></b></div>
        <div class="row" style="gap:8px;margin-top:6px;justify-content:flex-start">${tick(x, 'keep', 'Still using')}${tick(x, 'cancel', 'Cancel it')}</div></div>`).join('') || '<p class="small muted" style="margin:0">No subscriptions in the last 12 months.</p>'}</section>
    <p class="note">Charges in the Subscriptions category. To stop one: Google Play › Payments & subscriptions, or the service’s own app – and cancel the UPI AutoPay mandate in PhonePe / your bank app. You’ll get a reminder to check these every January.</p>`;
}
function viewSubsAll() { return viewSubPlanSummary() + viewSubsCheck() + `<div class="sec-h" style="margin-top:18px"><h3>Every repeating payment in your banks</h3></div>` + viewSubs().replace(/^\s*<section class="hero">[\s\S]*?<\/section>/, ''); }
function bindSubsCheck() {
  document.querySelectorAll('[data-sk]').forEach(b => b.onclick = () => { const k = LS.get('subKeep', {}); k[b.dataset.sk] = { v: b.dataset.v, at: isoToday() }; LS.set('subKeep', k); render(); });
}

/* ======================================================================
   After the last EMI: when each loan ends and what to do with the money it frees
   ====================================================================== */
function loanEnds() {
  const now = new Date();
  return allLoans().filter(l => !l.cleared && l.left > 0 && l.emi > 0).map(l => {
    const kw = l.name.split(/[\s(]/)[0].toUpperCase();
    const paidThis = allTx().some(t => t.Type === 'Expenses' && /Loans/i.test(t.Category || '') && String(t.Details || '').toUpperCase().includes(kw) && String(t.Date).startsWith(isoToday().slice(0, 7)));
    const end = new Date(now.getFullYear(), now.getMonth() + l.left - (paidThis ? 0 : 1), 1);
    return { ...l, end, free: new Date(end.getFullYear(), end.getMonth() + 1, 1) };
  });
}
function viewLoanEnds() {
  const l = loanEnds(); if (!l.length) return '';
  return `<section class="sec box"><div class="sec-h"><h3>After your last EMI</h3></div>
    ${l.map(x => `<div class="kv"><span>${esc(x.name)}<br><span class="small muted">last EMI around ${MONF[x.end.getMonth()]} ${x.end.getFullYear()} (${x.left} left)</span></span><span class="num good">+${inr(x.emi)}<br><span class="small muted">a month from ${MON[x.free.getMonth()]} ${x.free.getFullYear()}</span></span></div>`).join('')}
    <p class="small muted" style="margin:8px 0 0">When a loan ends, keep paying that amount – to your emergency fund until it’s full, then into a SIP – before it quietly becomes extra spending. You’ll get a notification the month it ends.</p></section>`;
}

/* ======================================================================
   Emergency fund plan: monthly amount, when you reach 3 and 6 months, progress
   ====================================================================== */
function efLiquid() { return invHoldings().filter(h => h.units > 0 && /liquid|overnight|money market/i.test((h.type || '') + ' ' + h.name)).reduce((a, h) => a + (Number(h.value) || 0), 0); }
function viewEfPlan(w) {
  const bank = w.banks.reduce((a, x) => a + x.bal, 0), liquid = efLiquid(), _x = invHoldings().filter(h => h.units > 0 && /liquid|overnight|money market/i.test((h.type || '') + ' ' + h.name)).reduce((a, h) => a + (Number(h.value) || 0), 0);
  const ym = isoToday().slice(0, 7), rows = tbl('AppMonthly').filter(r => String(r.Month).slice(0, 7) < ym).slice(-6), avg = rows.length ? rows.reduce((a, r) => a + (Number(r.Spending) || 0), 0) / rows.length : 0;
  const P = efPlanGet(), base = num(P.base) || Math.round(avg / 1000) * 1000, monthly = num(P.monthly) || 0, target = efMonths(), have = bank + liquid;
  const ends = loanEnds(), addLoan = P.addLoan !== false;
  const months = goal => { if (have >= goal) return 0; let h = have, m = 0; const now = new Date();
    while (h < goal && m < 600) { m++; const d = new Date(now.getFullYear(), now.getMonth() + m, 1); h += monthly + (addLoan ? ends.filter(x => d >= x.free).reduce((a, x) => a + x.emi, 0) : 0); }
    return m >= 600 ? null : m; };
  const when = m => { if (m === 0) return 'reached ✓'; if (m == null) return 'set a monthly amount'; const d = new Date(); d.setMonth(d.getMonth() + m); return `${MON[d.getMonth()]} ${d.getFullYear()} · ${m < 12 ? m + ' months' : (m / 12).toFixed(1) + ' years'}`; };
  const start = P.start || null;
  return `<section class="sec box"><div class="sec-h"><h3>Emergency fund plan</h3></div>
    <div class="row2"><div><label class="f" for="ef-base">Monthly expenses to cover (₹)</label><input class="inp num" id="ef-base" inputmode="numeric" value="${esc(base)}"></div>
      <div><label class="f" for="ef-month">Put aside each month (₹)</label><input class="inp num" id="ef-month" inputmode="numeric" value="${esc(P.monthly || '')}" placeholder="e.g. 5000"></div></div>
    <p class="small muted" style="margin:6px 0 8px">Your last 6 months averaged ${inr(avg)} of spending, including card bills and EMIs. Lower it to just the essentials (rent, food, EMIs, insurance) if you’d cut back in an emergency.</p>
    ${ends.length ? `<label class="small" style="display:flex;gap:8px;align-items:center;margin:0 0 8px"><input type="checkbox" id="ef-loan" ${addLoan ? 'checked' : ''}> Add the ${ends.map(x => esc(x.name) + ' ' + inr(x.emi)).join(' and ')} EMI once it ends</label>` : ''}
    <div class="kv"><span>You have now<br><span class="small muted">banks ${inr(bank)}${liquid ? ' + liquid funds ' + inr(liquid) : ''}</span></span><b class="num">${inr(have)}</b></div>
    ${[...new Set([3, 6, target].filter(m => m <= target))].map(m => `<div class="kv"><span>${m} months (${inr(m * base)})</span><span>${when(months(m * base))}</span></div>`).join('')}
    ${start ? `<div class="kv"><span>Progress since ${esc(fDay(pDate(start.date)))}</span><span class="num ${have - start.have >= 0 ? 'good' : 'bad'}">${have - start.have >= 0 ? '+' : '−'}${inr(Math.abs(have - start.have))}</span></div>` : ''}
    <p class="small muted" style="margin:8px 0 0">Keep it in a separate savings account or a liquid fund (Invest › Buy / sell – it’s then counted here), not in the account you spend from.</p></section>${viewEfLayers(base, target)}`;
}
function efMonths() { return Number(efPlanGet().months) || LS.get('efTarget', 6); }   // target months, saved with the plan so every phone agrees
function efPlanGet() { const d = state.docs && state.docs.efplan; return d && !Array.isArray(d) && Object.keys(d).length ? d : LS.get('efPlan', {}); }
function bindEfPlan() {
  const $ = id => document.getElementById(id), save = async () => { const P = Object.assign({}, efPlanGet()); P.base = $('ef-base').value; P.monthly = $('ef-month').value; if ($('ef-loan')) P.addLoan = $('ef-loan').checked;
    if (num(P.monthly) > 0 && !P.start) { const w = worthNow(); P.start = { date: isoToday(), have: w.banks.reduce((a, x) => a + x.bal, 0) + efLiquid() }; }
    LS.set('efPlan', P); state.docs.efplan = P; render();
    try { await saveDoc('efplan', 'Emergency fund plan'); } catch (e) { toast('Saved on this phone – couldn’t reach GitHub'); } };
  ['ef-base', 'ef-month', 'ef-loan'].forEach(id => { const e = $(id); if (e) e.onchange = save; });
}


/* ======================================================================
   Tidy category rules: Excel's report (rulestidy.json) and the go-ahead (settings/tidy.json)
   ====================================================================== */
function viewTidy() {
  const t = state.tidy || LS.get('tidy', null), q = state.tidyReq || LS.get('tidyReq', null);
  if (!t) return `<div class="empty">Excel hasn’t sent a rules report yet.<br><br>Import AppLink 2026-11-19f on the PC, open the workbook once, then come back here.</div>`;
  const waiting = q && q.approve && q.id !== t.applied, rm = t.remove || [], lk = t.lock || [], after = t.rules - rm.length - lk.length;
  const list = (l, f) => l.slice(0, state.tidyAll ? 999 : 8).map(f).join('') + (l.length > 8 && !state.tidyAll ? `<button class="more-btn" data-tidy-all>Show all ${l.length}</button>` : '');
  return `<section class="hero"><p class="hero-k" style="margin-top:0">Category rules in Excel</p><h2 class="hero-v num">${t.rules}</h2>
      <p class="hero-s" style="margin:0">${t.phone} added from this phone. ${rm.length + lk.length ? `Tidying brings it to <b>${after}</b>, with every transaction keeping its category.` : 'Nothing to tidy – all rules are in use.'}</p></section>
    ${waiting ? `<p class="small warn" style="margin:0 4px 12px">Waiting for Excel: the tidy-up runs next time the workbook opens on the PC. Save it afterwards.</p>` : ''}
    ${lk.length ? `<section class="sec box"><div class="sec-h"><h3>Move to Locked History</h3><span class="small">${lk.length}</span></div>
      <p class="small muted" style="margin:-4px 0 8px">Rules for a single transaction (a bike payment, one rent, one EMI…). The transaction keeps its category through Locked History, which Excel checks almost for free.</p>
      ${list(lk, x => `<div class="kv"><span class="small">${esc(x.kw)}</span><span class="small muted">${esc(x.cat)}</span></div>`)}</section>` : ''}
    ${rm.length ? `<section class="sec box"><div class="sec-h"><h3>Remove</h3><span class="small">${rm.length}</span></div>
      <p class="small muted" style="margin:-4px 0 8px">These change nothing today: they match no transaction, or another rule always wins first.</p>
      ${list(rm, x => `<div class="kv"><span class="small">${esc(x.kw)}<br><span class="muted">${esc(x.why)}</span></span><span class="small muted">${esc(x.cat)}</span></div>`)}</section>` : ''}
    ${rm.length + lk.length && !waiting ? `<button class="primary" id="tidy-go">Tidy ${rm.length + lk.length} rules</button>` : ''}
    <p class="note">Only rules added from this phone are touched – your own rules in Excel stay as they are. Excel saves a copy of all rules to GitHub (backups/rules-…) before changing anything. Report from ${t.at ? esc(fDay(pDate(t.at))) : 'Excel'}.</p>`;
}
function bindTidy() {
  const a = document.querySelector('[data-tidy-all]'); if (a) a.onclick = () => { state.tidyAll = true; render(); };
  const g = document.getElementById('tidy-go'); if (g) g.onclick = async () => {
    if (!confirmInline(g)) { g.textContent = 'Tap again to confirm'; return; }
    const req = { id: uid('tidy'), approve: true, at: new Date().toISOString(), note: 'Tidy category rules – applied by AppLink on the next Excel sync' };
    g.disabled = true; g.textContent = 'Saving…';
    try { await GH.putJson('settings/tidy.json', req, 'Tidy category rules'); state.tidyReq = req; LS.set('tidyReq', req); toast('Saved. Excel tidies the rules next time it opens'); render(); }
    catch (e) { toast(e.message || 'Couldn’t reach GitHub'); g.disabled = false; g.textContent = 'Tidy rules'; }
  };
}


/* ======================================================================
   Excel inputs: every cell Excel marks "Input …", editable from the phone (settings/inputs.json)
   ====================================================================== */
function excelInputs() {
  const out = [];
  for (const sh of sheetList()) for (const r of sh.rows || []) {
    const c = (r.c || []).map(x => String(x ?? '')), label = c[0].trim();
    const note = c.slice(2).find(x => /^Input\b/.test(x)); if (!label || !note || /^\d+$/.test(label)) continue;
    const v = c[1].trim(), kind = /keyword|account no/i.test(label + ' ' + note) ? 'text' : /%$/.test(v) ? 'pct' : /^(\d{1,2} [A-Z][a-z]{2}( \d{4})?|[A-Z][a-z]{2} \d{4})$/.test(v) ? 'date'
      : /^[₹\d,.\s×-]+( ?(yrs?|mo|months?))?$/.test(v) && /\d/.test(v) || (!v && /₹|amount|premium|payment|balance|price|limit|value/i.test(label)) ? 'num' : 'text';
    out.push({ sheet: sh.name, label, value: v, kind, note: note.replace(/^Input\s*[–-]?\s*/, '') });
  }
  return out;
}
function inputsPending() { const d = state.inputsDoc || LS.get('inputsDoc', null); return d && Array.isArray(d.items) ? d.items : []; }



/* ======================================================================
   Shared expenses: who owes whom (app/shared.json)
   ====================================================================== */
function viewShared() {
  const list = state.docs.shared || [], open = list.filter(x => !x.settled), f = state.shEdit;
  const by = {}; open.forEach(x => { by[x.person] = (by[x.person] || 0) + (x.dir === 'owe' ? -1 : 1) * (Number(x.amount) || 0); });
  const owedToMe = Object.values(by).filter(v => v > 0).reduce((s, v) => s + v, 0), iOwe = -Object.values(by).filter(v => v < 0).reduce((s, v) => s + v, 0);
  return `<section class="hero"><div class="hero-tiles" style="margin-top:0"><div><span>Owed to you</span><b class="num">${inr(owedToMe)}</b></div><div><span>You owe</span><b class="num">${inr(iOwe)}</b></div></div></section>
    ${f ? `<section class="card"><h2 style="margin-top:0">${f.id ? 'Edit' : 'Add'}</h2>
      <div class="seg" id="sh-dir"><button data-v="owed" class="${f.dir !== 'owe' ? 'on' : ''}">They owe me</button><button data-v="owe" class="${f.dir === 'owe' ? 'on' : ''}">I owe them</button></div>
      <label class="f" for="sh-person">Person</label><input class="inp" id="sh-person" list="sh-people" value="${esc(f.person || '')}"><datalist id="sh-people">${[...new Set(list.map(x => x.person))].map(p => `<option value="${esc(p)}">`).join('')}</datalist>
      <label class="f" for="sh-amt">Amount (₹)</label><input class="inp num" id="sh-amt" inputmode="decimal" value="${esc(f.amount || '')}">
      <label class="f" for="sh-note">For</label><input class="inp" id="sh-note" maxlength="60" value="${esc(f.note || '')}" placeholder="e.g. Dinner, movie tickets">
      <label class="f" for="sh-date">Date</label><input class="inp" id="sh-date" type="date" value="${esc(f.date || isoToday())}" max="${isoToday()}">
      <button class="primary" id="sh-save">Save</button><button class="secondary" id="sh-cancel">Cancel</button></section>` : `<button class="primary" id="sh-add">＋ Add who owes what</button>`}
    ${Object.keys(by).length ? `<section class="sec box"><div class="sec-h"><h3>By person</h3></div>${Object.entries(by).filter(([, v]) => Math.abs(v) >= 1).sort((a, b) => Math.abs(b[1]) - Math.abs(a[1])).map(([p, v]) => `<div class="kv"><span>${esc(p)}</span><span class="num ${v > 0 ? 'good' : 'bad'}">${v > 0 ? 'owes you ' : 'you owe '}${inr(Math.abs(v))}</span></div>`).join('')}</section>` : ''}
    <section class="sec box"><div class="sec-h"><h3>Open</h3><span class="small">${open.length}</span></div>
      ${open.map(x => `<div class="kv"><span>${esc(x.person)} · ${esc(x.note || '')}<br><span class="small muted">${esc(fDay(pDate(x.date)))} · ${x.dir === 'owe' ? 'you owe' : 'owes you'}</span></span>
        <span class="num" style="text-align:right">${inr(x.amount)}<br><button class="linkbtn" data-sh-settle="${esc(x.id)}">Settled</button> · <button class="linkbtn" data-sh-edit="${esc(x.id)}">Edit</button></span></div>`).join('') || '<p class="small muted">Nothing open.</p>'}</section>
    ${list.some(x => x.settled) ? `<p class="small muted" style="text-align:center">${list.filter(x => x.settled).length} settled earlier</p>` : ''}`;
}
function bindShared() {
  const $ = id => document.getElementById(id), save = async (list, msg) => {
    const old = state.docs.shared; state.docs.shared = list;
    try { await saveDoc('shared', msg); toast('Saved'); state.shEdit = null; } catch (e) { state.docs.shared = old; toast(e.message || 'Couldn’t reach GitHub'); }
    render();
  };
  if ($('sh-add')) $('sh-add').onclick = () => { state.shEdit = { dir: 'owed' }; render(); };
  document.querySelectorAll('[data-sh-edit]').forEach(b => b.onclick = () => { state.shEdit = { ...(state.docs.shared || []).find(x => x.id === b.dataset.shEdit) }; render(); window.scrollTo(0, 0); });
  document.querySelectorAll('[data-sh-settle]').forEach(b => b.onclick = () => save((state.docs.shared || []).map(x => x.id === b.dataset.shSettle ? { ...x, settled: isoToday() } : x), 'Settled'));
  const f = state.shEdit; if (!f) return;
  const read = () => { f.person = $('sh-person').value.trim(); f.amount = $('sh-amt').value.replace(/[,₹\s]/g, ''); f.note = $('sh-note').value.trim(); f.date = $('sh-date').value; };
  document.querySelectorAll('#sh-dir button').forEach(b => b.onclick = () => { read(); f.dir = b.dataset.v; render(); });
  $('sh-cancel').onclick = () => { state.shEdit = null; render(); };
  $('sh-save').onclick = () => {
    read(); if (!f.person) { toast('Enter the person'); return; } if (!(Number(f.amount) > 0)) { toast('Enter the amount'); return; }
    const item = { id: f.id || uid('x'), dir: f.dir || 'owed', person: f.person, amount: Number(f.amount), note: f.note, date: f.date || isoToday() };
    const list = state.docs.shared || [];
    save(f.id ? list.map(x => x.id === f.id ? item : x) : [...list, item], `${item.dir === 'owe' ? 'I owe' : 'Owed by'} ${item.person}`);
  };
}

/* ======================================================================
   Voice entry: "spent 250 on vegetables cash"
   ====================================================================== */
const CAT_WORDS = { Groceries: /vegetable|grocer|milk|fruit|kirana|zepto|blinkit|instamart|bigbasket/i, 'Food Online': /swiggy|zomato|food|lunch|dinner|breakfast|snack|tea|coffee/i,
  Travel: /auto|cab|uber|ola|rapido|bus|train|metro|petrol|fuel|flight|ticket/i, Medical: /medicine|doctor|hospital|pharmacy|clinic/i, Shopping: /shirt|clothes|shoes|amazon|flipkart|shopping/i,
  Utilities: /electric|power|water bill|gas|recharge|internet|wifi|broadband/i, Housing: /rent/i, Donation: /donat|temple|church|mosque/i };
function parseSpoken(txt) {
  const s = String(txt || '').toLowerCase();
  const words = { hundred: 100, thousand: 1000, lakh: 100000 };
  let amount = null;
  const m = s.match(/(\d[\d,]*(?:\.\d+)?)\s*(k|thousand|lakh|hundred)?/);
  if (m) { amount = Number(m[1].replace(/,/g, '')); if (m[2]) amount *= m[2] === 'k' ? 1000 : words[m[2]]; }
  const type = /\b(got|received|earned|income|salary|credited)\b/.test(s) ? 'Income' : 'Expenses';
  const paid = /\bcash\b/.test(s) ? 'Cash' : /\b(upi|gpay|google pay|phonepe|paytm)\b/.test(s) ? 'UPI' : /\bcard\b/.test(s) ? 'Card' : 'Cash';
  const note = (s.match(/\b(?:on|for|at|from)\s+(.+?)(?:\s+(?:by|in|with|using|via)\s+(?:cash|upi|card|gpay|phonepe|paytm)|\s+(?:cash|upi|card)\b|$)/) || [])[1] || '';
  let category = '';
  const cats = catsFor(type);
  if (type === 'Expenses') for (const [c, re] of Object.entries(CAT_WORDS)) if (re.test(s) && cats.includes(c)) { category = c; break; }
  if (!category) category = cats.find(c => !/^cash$/i.test(c) && s.includes(c.toLowerCase())) || '';
  if (!category && type === 'Income') category = cats.find(c => /other income/i.test(c)) || '';
  const date = /\byesterday\b/.test(s) ? (() => { const d = new Date(Date.now() - DAY); return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`; })() : isoToday();
  return { amount, type, paidWith: paid, note: note.replace(/\b(rupees?|rs)\b/g, '').trim().replace(/^./, c => c.toUpperCase()).slice(0, 60), category, date };
}
function voiceSupported() { return !!(window.SpeechRecognition || window.webkitSpeechRecognition); }
function startVoice() {
  const SR = window.SpeechRecognition || window.webkitSpeechRecognition;
  if (!SR) { toast('Voice input isn’t available in this browser – try Chrome'); return; }
  const r = new SR(); r.lang = 'en-IN'; r.interimResults = false; r.maxAlternatives = 1;
  const b = document.getElementById('add-voice'); if (b) { b.classList.add('on'); b.textContent = '● Listening…'; }
  r.onresult = e => { const txt = e.results[0][0].transcript; applySpoken(txt); };
  r.onerror = e => { toast(e.error === 'not-allowed' ? 'Allow the microphone for MyMoney to use voice' : 'Didn’t catch that – try again'); render(); };
  r.onend = () => { const bb = document.getElementById('add-voice'); if (bb) { bb.classList.remove('on'); bb.textContent = '🎤 Say it'; } };
  r.start();
}
function applySpoken(txt) {
  const p = parseSpoken(txt), a = state.add || (state.add = newAdd());
  if (!p.amount) { toast(`Heard “${txt}” – no amount in it`); return; }
  Object.assign(a, { amount: String(p.amount), type: p.type, paidWith: p.paidWith, note: p.note, date: p.date, category: p.category });
  state.tab = 'add'; render(); toast(`Heard: “${txt}” – check and save`);
}

/* ======================================================================
   Year in review
   ====================================================================== */



/* ======================================================================
   Family view: view-only phones, limited to the screens you choose (app/family.json)
   ====================================================================== */
const FAMILY_SCREENS = [['home', 'Home'], ['worth', 'Net worth'], ['salary', 'Salary'], ['money', 'Money'], ['invest', 'Invest'], ['future', 'Retire'], ['goals', 'Goals'], ['bills', 'Bills'], ['tx', 'Transactions'], ['emergency', 'Emergency info'], ['documents', 'Documents']];
function isViewer() { return !!(state.cfg && state.cfg.viewOnly); }
function famAllowed() { const f = state.docs.family || {}; return Array.isArray(f.screens) && f.screens.length ? f.screens : ['home', 'money', 'future', 'goals']; }


/* opened from the family link: owner/repo filled in, view-only */
function handleFamilyLink() {
  const m = location.hash.match(/^#family=([^/]+)\/(.+)$/); if (!m) return;
  history.replaceState(null, '', location.pathname);
  if (state.cfg && !state.cfg.viewOnly) { toast('This phone is already linked as the owner'); return; }
  state.pendingFamily = { owner: decodeURIComponent(m[1]), repo: decodeURIComponent(m[2]) };
  state.tab = 'settings';
}

/* ======================================================================
   Excel sheets feed the app screens (no double typing)
   ====================================================================== */
/* rows of a table on a sheet: starts after the row whose first cell matches `head`, stops at `stop` or an empty first cell */
function sheetTable(name, head, stop) {
  const sh = sheetList().find(s => s.name === name); if (!sh) return [];
  let hdr = null; const out = [];
  for (const r of sh.rows) {
    const c0 = String(r.c[0] || '');
    if (!hdr) { if (head.test(c0)) hdr = r.c; continue; }
    if (!c0 || (stop && stop.test(c0))) break;
    const o = { _c: r.c }; hdr.forEach((h, i) => { if (h) o[h] = r.c[i]; }); out.push(o);
  }
  return out;
}
/* Yearly Calendar + LIC sheet → bills the app can track and remind about */
function excelBills() {
  const out = [];
  for (const r of sheetTable('Yearly Calendar', /^Item$/, /^Total/i)) {
    const m = String(r['Due (day)'] || '').match(/^(\d{1,2})\s+([A-Za-z]{3})/), amt = num(r['Amount (₹)']);
    if (!m) continue;
    const mo = MON.findIndex(x => x.toLowerCase() === m[2].toLowerCase()) + 1; if (!mo) continue;
    out.push({ id: 'xl-yc-' + r.Item, name: r.Item, amount: amt > 0 ? amt : null, every: 'Yearly', day: Number(m[1]), month: mo, keyword: '', category: r.Category, fromExcel: 'Yearly Calendar', paidFrom: r['Paid from'] });
  }
  for (const r of sheetTable('LIC', /^Payment$/, /^(📜|🏥)/)) {
    const amt = num(r['Per month (avg)'] || r['Avg payment']), last = String(r['Last paid'] || '').match(/^(\d{1,2})\s/);
    if (!(amt > 0)) continue;
    out.push({ id: 'xl-lic-' + r.Payment, name: r.Payment, amount: amt, every: 'Monthly', day: last ? Number(last[1]) : 7, keyword: String(r.Keyword || '').trim(), category: r.Category, fromExcel: 'LIC' });
  }
  const mine = state.docs.bills || [];      // a bill you added yourself wins over the Excel copy
  return out.filter(x => !mine.some(b => String(b.name).toLowerCase() === String(x.name).toLowerCase() || (b.keyword && x.keyword && b.keyword.toLowerCase() === x.keyword.toLowerCase())));
}
/* Goals sheet: Goal | Target | Now | Progress */
function excelGoalTargets() {
  return sheetTable('Goals', /^Goal$/, /^(🧾|Months to|Freed)/).filter(r => r.Goal && r.Target).map(r => {
    const p = Number(r._c[4]); return { name: r.Goal, target: r.Target, now: r.Now, pct: isFinite(p) ? Math.max(0, Math.min(1, p)) : (barPct(r.Progress) || 0) / 100 };
  });
}
function excelGoalNotes() {
  const sh = sheetList().find(s => s.name === 'Goals'); if (!sh) return [];
  return sh.rows.map(r => r.c.filter(Boolean)).filter(c => /^(Months to|Freed up)/.test(c[0] || '')).map(c => [c[0], c[1]]);
}
/* Goals sheet 80C table */
function excel80C() {
  const rows = sheetTable('Goals', /^Item$/, /^(Total 80C|🏥|📊)/), sh = sheetList().find(s => s.name === 'Goals');
  if (!rows.length || !sh) return null;
  const tot = sh.rows.find(r => /^Total 80C/.test(r.c[0] || ''));
  const extra = sh.rows.filter(r => /still to come/i.test(r.c[0] || '')).map(r => ({ label: r.c[0], v: num(r.c[1]), note: r.c[2] || '' }));
  return { items: rows.filter(r => !/^FY start/i.test(r.Item)).map(r => ({ label: r.Item, v: num(r.Amount), note: r['Limit / note'] || '' })), total: tot ? num(tot.c[1]) : null, totalNote: tot ? tot.c[2] : '', extra };
}
/* Side Income sheet: part-time jobs */
function excelSideIncome() {
  return sheetTable('Side Income', /^Job$/, /^(Total|Used in plan)/).filter(r => r.Job).map(r => ({ job: r.Job, expected: num(r['Expected / month']), avg: num(r['Avg / month (last 6)']), months: r['Months paid (of 6)'], fy: num(r['This FY so far']) }));
}
function sideJobsSaved() { const x = state.side || LS.get('side', null); return x && Array.isArray(x.jobs) ? x : null; }
function sidePending() {
  const sv = sideJobsSaved(); if (!sv) return false;
  const ex = sheetTable('Side Income', /^Job$/, /^(Total|Used in plan)/).filter(r => r.Job || r['Bank keyword']).map(r => String(r['Bank keyword'] || '').trim().toUpperCase());
  const want = sv.jobs.filter(j => j.keyword).map(j => j.keyword.trim().toUpperCase());
  return want.join('|') !== ex.join('|');
}
function viewSideIncome() {
  const jobs = excelSideIncome(), ed = state.sideEdit;
  if (ed) return `<section class="card"><h2 style="margin-top:0">Part-time jobs</h2>
      <p class="small muted" style="margin:0 0 8px">Each job is found in your bank credits by a word in the bank text (the payer’s name, or e.g. REMITLY). Up to 3 jobs.</p>
      ${[0, 1, 2].map(i => { const j = ed[i] || {}; return `<div class="sj"><label class="f" for="sj-n${i}">Job ${i + 1} name</label><input class="inp" id="sj-n${i}" value="${esc(j.name || '')}" maxlength="40">
        <div class="row2"><div><label class="f" for="sj-k${i}">Bank word</label><input class="inp" id="sj-k${i}" value="${esc(j.keyword || '')}" maxlength="30" autocapitalize="characters"></div>
        <div><label class="f" for="sj-e${i}">Expected a month (₹)</label><input class="inp num" id="sj-e${i}" inputmode="numeric" value="${esc(j.expected ?? '')}" placeholder="leave empty to use the average"></div></div></div>`; }).join('')}
      <button class="primary" id="sj-save">Save</button><button class="secondary" id="sj-cancel">Cancel</button></section>`;
  const wait = sidePending() ? `<p class="small warn" style="margin:2px 0 8px">Changes saved – Excel updates the Side Income sheet next time it opens on the PC.</p>` : '';
  if (!jobs.length && !sideJobsSaved()) return '';
  return `<section class="sec box"><div class="sec-h"><h3>Part-time jobs</h3><button class="edit-btn" id="sj-edit">Edit</button></div>${wait}
    ${jobs.map(j => `<div class="kv"><span>${esc(j.job)}<br><span class="small muted">expected ${inr(j.expected)} · avg ${inr(j.avg)} · paid ${esc(j.months)} of 6 months</span></span><span class="num" style="text-align:right">${inr(j.fy)}<br><span class="small muted">this FY</span></span></div>`).join('')}
    <button class="linkbtn" data-sheet-open="Side Income">Open the sheet</button></section>`;
}
function bindSideIncome() {
  const $ = id => document.getElementById(id);
  const e = $('sj-edit'); if (e) e.onclick = () => {
    const sv = sideJobsSaved();
    state.sideEdit = sv ? sv.jobs.map(j => ({ ...j })) : sheetTable('Side Income', /^Job$/, /^(Total|Used in plan)/).filter(r => r.Job || r['Bank keyword']).map(r => ({ name: r.Job, keyword: r['Bank keyword'], expected: num(r['Expected / month']) || null }));
    render(); };
  const c = $('sj-cancel'); if (c) c.onclick = () => { state.sideEdit = null; render(); };
  const s = $('sj-save'); if (s) s.onclick = async () => {
    const jobs = [0, 1, 2].map(i => ({ name: $('sj-n' + i).value.trim(), keyword: $('sj-k' + i).value.trim().toUpperCase(), expected: Number($('sj-e' + i).value.replace(/[,₹\s]/g, '')) || null }))
      .filter(j => j.keyword).map((j, i) => ({ ...j, name: j.name || `Part-time job ${i + 1}` }));
    if (jobs.some(j => j.keyword.length < 3)) { toast('Bank word needs at least 3 letters'); return; }
    const saved = { id: uid('sj'), note: 'Part-time jobs for the Side Income sheet (AppLink fills B6:D8)', jobs };
    s.disabled = true; s.textContent = 'Saving…';
    try { await GH.putJson('settings/sideincome.json', saved, 'Part-time jobs from the app'); state.side = saved; LS.set('side', saved); state.sideEdit = null; toast('Saved. Excel updates Side Income next time it opens'); render(); }
    catch (err) { toast(err.message || 'Couldn’t reach GitHub – try again'); s.disabled = false; s.textContent = 'Save'; }
  };
}


/* ======================================================================
   Round 5: investments (dividends, XIRR, day change, alerts, mix, other investments),
   spending tools, tax tools, life & convenience
   ====================================================================== */
const STOP_WORDS = /^(LIMITED|LTD|INDIA|INDIAN|THE|AND|OF|CORPORATION|CORP|COMPANY|INDUSTRIES|FUND|PLAN|DIRECT|GROWTH)$/i;
function nameKey(nm) { return String(nm || '').toUpperCase().replace(/[^A-Z0-9 ]/g, ' ').split(/\s+/).filter(w => w.length >= 3 && !STOP_WORDS.test(w))[0] || ''; }
/* Dividends from bank data (category Dividend), matched to a holding by its first distinctive word */
function dividendsFor(h) {
  const k = nameKey(h.name), code = String(h.code || '').toUpperCase();
  return tbl('AppRecent').filter(t => t.Type === 'Income' && /dividend/i.test(t.Category) && (() => { const d = String(t.Details).toUpperCase(); return (k && d.includes(k)) || (code && !/^\d+$/.test(code) && d.includes(code)); })());
}
/* XIRR from dated cash flows: [{d: Date, v: number}] (money out negative) */
function xirr(flows) {
  if (flows.length < 2 || !flows.some(f => f.v < 0) || !flows.some(f => f.v > 0)) return null;
  const t0 = flows[0].d, yrs = f => (f.d - t0) / (365 * DAY);
  const npv = r => flows.reduce((s, f) => s + f.v / Math.pow(1 + r, yrs(f)), 0);
  let lo = -0.99, hi = 10, flo = npv(lo), fhi = npv(hi);
  if (flo * fhi > 0) return null;
  for (let i = 0; i < 100; i++) { const mid = (lo + hi) / 2, fm = npv(mid); if (Math.abs(fm) < 0.01) return mid; if (flo * fm < 0) { hi = mid; fhi = fm; } else { lo = mid; flo = fm; } }
  return (lo + hi) / 2;
}
function holdingStats(h) {
  const flows = [];
  for (const r of tradeLog()) { if (String(r.name).toLowerCase() !== h.name.toLowerCase() || r.empty || r.deleting) continue; const d = pDate(r.date); if (!d) continue; flows.push({ d, v: (r.side === 'Sell' ? 1 : -1) * (Number(r.amount) || 0) }); }
  const divs = dividendsFor(h), divTot = divs.reduce((s, t) => s + spendAmt(t), 0);
  divs.forEach(t => { const d = pDate(t.Date); if (d) flows.push({ d, v: spendAmt(t) }); });
  flows.sort((a, b) => a.d - b.d);
  const first = flows.length ? flows[0].d : null;
  if (h.value > 0) flows.push({ d: new Date(), v: h.value });
  const days = first ? (Date.now() - first) / DAY : 0;
  const p = priceOf(h.code), day = p && p.prev > 0 && h.units > 0 ? h.units * (p.price - p.prev) : null;
  return { divTot, days: first ? days : null, xirr: days >= 30 ? xirr(flows) : null, day, dayPct: p && p.prev > 0 ? (p.price - p.prev) / p.prev : null };
}
function portfolioToday() {
  let d = 0, base = 0, any = false;
  for (const h of invHoldings()) { const p = priceOf(h.code); if (p && p.prev > 0 && h.units > 0) { d += h.units * (p.price - p.prev); base += h.units * p.prev; any = true; } }
  return any ? { d, pct: base ? d / base : 0 } : null;
}
function pctTxt(x, digits = 1) { return `${x >= 0 ? '+' : '−'}${Math.abs(x * 100).toFixed(digits)}%`; }

/* ---- generic lists kept in app/*.json ---- */
Object.assign(DOCS, { sinking: 'app/sinking.json', warranty: 'app/warranty.json', subplan: 'app/subplan.json', ccards: 'app/creditcards.json', cards: 'app/cards.json', others: 'app/others.json', documents: 'app/documents.json', alerts: 'app/alerts.json', emergency: 'app/emergency.json', advtax: 'app/advtax.json' });
Object.assign(DOC_NAME, { subplan: 'subscription', cards: 'card offer', others: 'investment', documents: 'document', alerts: 'price alert' });
const OTHER_TYPES = ['Savings account', 'FD', 'NPS', 'Sovereign Gold Bond', 'Bond', 'RD', 'Gold', 'Other'];
Object.assign(DOC_FIELDS, {
  subplan: [['name', 'Service', 'text', 'e.g. Netflix, JioHotstar'], ['plan', 'Plan', 'text', 'e.g. Basic, Premium (no ads)'], ['cost', 'Cost each time (₹)', 'num'], ['every', 'How often', 'sel', ['Monthly', 'Yearly']],
    ['renew', 'Next renewal date', 'date', 'optional – reminder 7 days before (yearly)'], ['card', 'Paid with (card name)', 'text', 'e.g. ICICI AMAZON']],
  cards: [['name', 'Card', 'text', 'e.g. HDFC Millennia'], ['cat', 'Best for (category)', 'text', 'e.g. Food Online, Shopping, Fuel'], ['offer', 'Offer', 'text', 'e.g. 5% cashback on Swiggy'], ['cap', 'Monthly cap (₹)', 'num', 'optional']],
  others: [['name', 'Name', 'text', 'e.g. SBI FD 2027, NPS Tier 1, SGB 2023-24 Series III'], ['type', 'Type', 'sel', OTHER_TYPES], ['invested', 'Invested (₹)', 'num'], ['value', 'Value now (₹)', 'num', 'from the statement'],
    ['start', 'Start date (for a savings account: date of the balance)', 'date'], ['maturity', 'Maturity date', 'date', 'optional'], ['rate', 'Interest / return (% a year)', 'num', 'optional'], ['note', 'Note', 'text', 'e.g. interest paid every 6 months']],
  documents: [['name', 'Document', 'text', 'e.g. Passport, Car insurance, PAN card'], ['where', 'Kept where', 'text', 'e.g. Blue file, DigiLocker, bank locker'], ['number', 'Number (last 4 only)', 'text', 'optional'], ['expiry', 'Expires / renews on', 'date', 'optional – you get a reminder 30 days before']],
  alerts: [['name', 'Stock or fund', 'text'], ['code', 'Price code', 'text', 'e.g. ITC or BSE:500325'], ['above', 'Tell me when it goes above (₹)', 'num', 'optional'], ['below', 'Tell me when it goes below (₹)', 'num', 'optional']],
});
function viewDocKind(kind) {
  if (state.docEdit) return viewDocForm(kind);
  const list = state.docs[kind] || [];
  const rows = {
    subplan: it => { const nx = nextRenew(it); return [it.name, `${it.plan || ''}${it.card ? ' · ' + it.card : ''}${nx ? ' · renews ' + fDay(nx) : ' · renewal date not set'}`, `${inr(it.cost)}${it.every === 'Monthly' ? '/mo' : '/yr'}`]; },
    cards: it => [it.name, `${it.cat || ''}${it.offer ? ' · ' + it.offer : ''}`, it.cap ? 'cap ' + inr(it.cap) : ''],
    others: it => [it.name, `${it.type || ''}${it.maturity ? ' · matures ' + fDay(pDate(it.maturity)) : ''}${it.rate ? ' · ' + it.rate + '%' : ''}`, inr(it.value || it.invested)],
    documents: it => [it.name, `${it.where || ''}${it.number ? ' · …' + it.number : ''}`, it.expiry ? (() => { const dl = Math.round((pDate(it.expiry) - dayOnly(new Date())) / DAY); return dl < 0 ? 'expired' : dl <= 30 ? `${dl} days left` : fDay(pDate(it.expiry)); })() : ''],
    alerts: it => [it.name, `${it.code}${priceOf(it.code) ? ' · now ₹' + priceOf(it.code).price : ''}`, [it.above ? '↑ ' + inr(it.above) : '', it.below ? '↓ ' + inr(it.below) : ''].filter(Boolean).join(' ')],
  }[kind];
  const intro = { subplan: 'The subscriptions you’ve decided to keep. Buy them on the service’s website (not Apple or Google Play) and pay with the card shown. You get a reminder 7 days before each yearly renewal.',
    cards: 'Note which card gives which offer. When you add a card spend, the app suggests the best card for that category.',
    others: 'FDs, NPS, gold bonds and anything else not in your other lists. You get a reminder before each maturity date.',
    documents: 'Where each important document is kept, and when it expires. You get a reminder 30 days before.',
    alerts: 'Get a notification when a stock or fund crosses a price. Moves of 5% or more in a day are always alerted.' }[kind];
  return `<p class="small muted" style="margin:0 0 10px">${intro}</p>
    ${kind === 'others' ? viewFdLadder() : ''}
    ${kind === 'subplan' && list.length ? (() => { const yr = list.reduce((a, s) => a + subPlanYear(s), 0); return `<section class="hero"><p class="hero-k" style="margin-top:0">Subscriptions you keep</p><h2 class="hero-v num">${inr(yr)}<span style="font-size:16px;font-weight:500"> a year</span></h2><p class="hero-s" style="margin:0">about ${inr(yr / 12)} a month · ${list.length} services</p></section>`; })() : ''}
    <section class="sec box"><div class="sec-h"><h3>${list.length} saved</h3><button data-doc-add="${kind}">＋ Add</button></div>
      ${list.map(it => { const [a, b, c] = rows(it); return `<button class="kv rowbtn" data-doc-edit="${kind}:${esc(it.id)}"><span>${esc(a)}<br><span class="small muted">${esc(b)}</span></span><span class="num small">${esc(c)}</span></button>`; }).join('') || '<p class="small muted">Nothing yet.</p>'}</section>`;
}
function viewFdLadder() {
  const fx = fdRows().filter(f => f.Status === 'Active').map(f => ({ name: f.name, when: pDate(String(f['Maturity date'] || '').replace(/(\d{1,2}) (\w{3}) (\d{2})$/, (m, d, mo, y) => `20${y}-${String(MON.findIndex(x => x === mo) + 1).padStart(2, '0')}-${d.padStart(2, '0')}`)), amt: num(f['Maturity value']), src: 'Excel' }));
  const ot = (state.docs.others || []).filter(o => o.maturity).map(o => ({ name: o.name, when: pDate(o.maturity), amt: Number(o.value || o.invested) || 0, src: o.type }));
  const all = [...fx, ...ot].filter(x => x.when).sort((a, b) => a.when - b.when); if (!all.length) return '';
  return `<section class="sec box"><div class="sec-h"><h3>Maturity ladder</h3></div>${all.map(x => `<div class="kv"><span>${esc(fDay(x.when))}<br><span class="small muted">${esc(x.name)} · ${esc(x.src)}</span></span><span class="num">${inr(x.amt)}</span></div>`).join('')}</section>`;
}

/* ---- rebalance helper (target mix in app/profile.json) ---- */
function currentMix() {
  const hs = invHoldings(), e = (inv() || {}).epf || {}, ppf = Number(((inv() || {}).ppf || {}).balance) || 0;
  const fds = fdRows().filter(f => f.Status === 'Active').reduce((s, f) => s + num(f['Value now']), 0);
  let eq = 0, safe = (Number(e.value) || 0) + ppf + fds, gold = 0;
  for (const h of hs) { if (/gold/i.test(h.type)) gold += h.value; else if (/debt/i.test(h.type)) safe += h.value; else eq += h.value; }
  for (const o of state.docs.others || []) { const v = Number(o.value || o.invested) || 0; if (/gold/i.test(o.type)) gold += v; else if (/NPS/i.test(o.type)) { eq += v * 0.5; safe += v * 0.5; } else safe += v; }
  return { eq, safe, gold, tot: eq + safe + gold };
}
function viewMix() {
  const m = currentMix(), t = state.mixDraft || (state.docs.profile || {}).mix || { eq: 60, safe: 30, gold: 10 }, add = Number(state.mixAdd) || 10000;
  const after = m.tot + add, need = { eq: Math.max(0, after * t.eq / 100 - m.eq), safe: Math.max(0, after * t.safe / 100 - m.safe), gold: Math.max(0, after * t.gold / 100 - m.gold) };
  const ns = need.eq + need.safe + need.gold || 1, split = k => Math.round(add * need[k] / ns / 100) * 100;
  const row = (k, l) => `<div class="brow"><div class="row"><span>${l}</span><span class="num small"><b>${m.tot ? Math.round(m[k] / m.tot * 100) : 0}%</b> now · target ${t[k]}%</span></div><div class="meter thin"><i style="width:${m.tot ? (m[k] / m.tot * 100).toFixed(1) : 0}%"></i></div></div>`;
  return `${viewCapMix()}${viewVsNifty()}<section class="sec box"><div class="sec-h"><h3>Your mix now</h3><span class="small num">${inr(m.tot)}</span></div>
      ${row('eq', 'Equity (stocks, equity funds, half of NPS)')}${row('safe', 'Safe (EPF, PPF, FDs, debt funds)')}${row('gold', 'Gold')}</section>
    <section class="sec box"><div class="sec-h"><h3>Where should the next money go?</h3></div>
      <label class="f" for="mx-add">Amount to invest (₹)</label><input class="inp num" id="mx-add" inputmode="numeric" value="${add}">
      <div class="kv"><span>Equity</span><b class="num">${inr(split('eq'))}</b></div><div class="kv"><span>Safe</span><b class="num">${inr(split('safe'))}</b></div><div class="kv"><span>Gold</span><b class="num">${inr(split('gold'))}</b></div></section>
    <section class="card"><h2 style="margin-top:0">Target mix</h2>
      <div class="row2" style="grid-template-columns:repeat(3,minmax(0,1fr))">${[['eq', 'Equity %'], ['safe', 'Safe %'], ['gold', 'Gold %']].map(([k, l]) => `<div><label class="f" for="mt-${k}">${l}</label><input class="inp num" id="mt-${k}" inputmode="numeric" value="${t[k]}"></div>`).join('')}</div>
      <button class="primary" id="mt-save">Save target</button><p class="note">A common rule: equity % ≈ 100 − your age, the rest mostly safe, 5–10% gold.</p></section>`;
}
function bindMix() {
  const $ = id => document.getElementById(id);
  $('mx-add').onchange = () => { state.mixAdd = Number($('mx-add').value.replace(/[,₹\s]/g, '')) || 0; render(); };
  liveType('mx-add', v => { state.mixAdd = numOf(v); });
  ['mt-eq', 'mt-safe', 'mt-gold'].forEach(id => liveType(id, () => { const d = { eq: numOf($('mt-eq').value), safe: numOf($('mt-safe').value), gold: numOf($('mt-gold').value) }; if (d.eq + d.safe + d.gold === 100) state.mixDraft = d; }));
  $('mt-save').onclick = async () => {
    const mix = { eq: Number($('mt-eq').value) || 0, safe: Number($('mt-safe').value) || 0, gold: Number($('mt-gold').value) || 0 };
    if (mix.eq + mix.safe + mix.gold !== 100) { toast('The three should add up to 100'); return; }
    const old = state.docs.profile; state.mixDraft = null; state.docs.profile = { ...(state.docs.profile || {}), mix };
    try { await saveDoc('profile', 'Target mix'); toast('Saved'); } catch (e) { state.docs.profile = old; toast(e.message || 'Couldn’t reach GitHub'); } render();
  };
}

/* ---- goal links: holdings / EPF / PPF counted towards a goal ---- */
function linkOptions() { return [...invHoldings().map(h => h.name), 'EPF', 'PPF', ...(state.docs.others || []).map(o => o.name)]; }
function linkedValue(g) {
  let v = 0; const hs = invHoldings(), x = inv() || {};
  for (const l of g.links || []) {
    if (l === 'EPF') v += Number((x.epf || {}).value) || 0; else if (l === 'PPF') v += Number((x.ppf || {}).balance) || 0;
    else { const h = hs.find(y => y.name === l); if (h) v += h.value; else { const o = (state.docs.others || []).find(y => y.name === l); if (o) v += Number(o.value || o.invested) || 0; } }
  }
  return v;
}

/* ======================================================================
   Spending tools
   ====================================================================== */
function payeeKey(t) { const p = upiParts(t.Details).payee; return (p || String(t.Details || '').replace(/^bank:\s*\{[^}]*\}\s*/i, '').replace(/[0-9/]+/g, ' ').trim().split(/\s+/).slice(0, 3).join(' ')).toUpperCase(); }
function findSubscriptions() {
  const since = new Date(); since.setMonth(since.getMonth() - 14);
  const g = {};
  for (const t of tbl('AppRecent')) {
    if (t.Type !== 'Expenses' || /Loans|Housing|Credit Card|Investments/i.test(t.Category)) continue;
    const d = pDate(t.Date); if (!d || d < since) continue;
    const k = payeeKey(t); if (!k || k.length < 3) continue;
    (g[k] || (g[k] = [])).push({ d, a: spendAmt(t), t });
  }
  const out = [];
  for (const [k, rows] of Object.entries(g)) {
    if (rows.length < 2) continue;
    rows.sort((a, b) => a.d - b.d);
    const amts = rows.map(r => r.a).sort((a, b) => a - b), med = amts[Math.floor(amts.length / 2)];
    const same = rows.filter(r => Math.abs(r.a - med) <= Math.max(5, med * 0.08)); if (same.length < 2) continue;
    const gaps = same.slice(1).map((r, i) => (r.d - same[i].d) / DAY), mg = gaps.sort((a, b) => a - b)[Math.floor(gaps.length / 2)];
    let every = null;
    if (mg >= 25 && mg <= 35 && same.length >= 3) every = 'Monthly'; else if (mg >= 80 && mg <= 100) every = 'Quarterly'; else if (mg >= 340 && mg <= 390) every = 'Yearly';
    if (!every) continue;
    const last = same[same.length - 1], perYear = med * ({ Monthly: 12, Quarterly: 4, Yearly: 1 })[every];
    if ((Date.now() - last.d) / DAY > ({ Monthly: 70, Quarterly: 130, Yearly: 420 })[every]) continue;      // stopped already
    out.push({ key: k, amount: med, every, perYear, last: last.d, cat: last.t.Category, n: same.length, day: last.d.getDate(), month: last.d.getMonth() + 1 });
  }
  const al = x => String(x || '').toUpperCase().replace(/[^A-Z0-9]/g, '');
  const known = [...(state.docs.bills || []), ...excelBills()].flatMap(b => [al(b.keyword), al(b.name)]).filter(k => k.length >= 3);
  return out.map(s => { const sk = al(s.key); return { ...s, tracked: known.some(k => sk.includes(k) || k.includes(sk)) }; }).sort((a, b) => b.perYear - a.perYear);
}
function viewSubs() {
  const list = findSubscriptions(), tot = list.reduce((s, x) => s + x.perYear, 0);
  return `<section class="hero"><p class="hero-k" style="margin-top:0">Repeating payments found</p><h2 class="hero-v num">${inr(tot)}<span style="font-size:16px;font-weight:500"> a year</span></h2>
      <p class="hero-s" style="margin:0">${list.length} payments that repeat in your bank data (not loans, rent or investments). Cancel what you don’t use.</p></section>
    <section class="sec box">${list.map((s, i) => `<div class="sortrow"><div class="row"><span><b>${esc(s.key)}</b><br><span class="small muted">${esc(s.every.toLowerCase())} · ${inr(s.amount)} · last ${esc(fDay(s.last))} · ${esc(s.cat)}</span></span><b class="num">${inr(s.perYear)}<span class="small muted">/yr</span></b></div>
        ${s.tracked ? '<p class="small good" style="margin:4px 0 0">In your bills list</p>' : `<button class="chip" data-sub-add="${i}" style="margin-top:6px">＋ Add to bills for reminders</button>`}</div>`).join('') || '<p class="small muted">No repeating payments found.</p>'}</section>`;
}
function bindSubs() {
  const list = findSubscriptions();
  document.querySelectorAll('[data-sub-add]').forEach(b => b.onclick = () => { const s = list[Number(b.dataset.subAdd)]; state.tab = 'bills'; docAdd('bills', { name: s.key.toLowerCase().replace(/\b\w/g, c => c.toUpperCase()), amount: Math.round(s.amount), every: s.every === 'Yearly' ? 'Yearly' : 'Monthly', day: s.day, month: s.month, keyword: s.key.split(' ')[0] }); });
}
/* no-spend days: days with no discretionary spending (fixed costs, investments, card bills ignored) */
function viewNoSpend() {
  const end = bankEnd() || new Date(), ym = state.nsMonth || `${end.getFullYear()}-${String(end.getMonth() + 1).padStart(2, '0')}`;
  const [y, m] = ym.split('-').map(Number), days = new Date(y, m, 0).getDate(), spent = {};
  for (const t of tbl('AppRecent')) { if (t.Type !== 'Expenses' || !String(t.Date).startsWith(ym) || FIXED.has(t.Category) || /Credit Card|Investments|Loans/i.test(t.Category)) continue; const d = Number(String(t.Date).slice(8, 10)); spent[d] = (spent[d] || 0) + spendAmt(t); }
  const lastDay = end.getFullYear() === y && end.getMonth() + 1 === m ? end.getDate() : days, first = new Date(y, m - 1, 1).getDay();
  let nos = 0; for (let d = 1; d <= lastDay; d++) if (!spent[d]) nos++;
  let streak = 0; const all = {}; tbl('AppRecent').forEach(t => { if (t.Type === 'Expenses' && !FIXED.has(t.Category) && !/Credit Card|Investments|Loans/i.test(t.Category)) all[String(t.Date).slice(0, 10)] = 1; });
  for (let d = new Date(end); ; d = new Date(+d - DAY)) { const k = `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`; if (all[k]) break; streak++; if (streak > 400) break; }
  const prev = new Date(y, m - 2, 1), next = new Date(y, m, 1);
  const key = d => `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}`;
  return `<section class="hero"><div class="hero-tiles" style="margin-top:0"><div><span>No-spend days in ${MON[m - 1]}</span><b class="num">${nos} of ${lastDay}</b></div><div><span>Current streak</span><b class="num">${streak} day${streak === 1 ? '' : 's'}</b></div></div></section>
    <div class="row" style="margin:6px 0 10px"><button class="chip" data-ns="${key(prev)}">‹ ${MON[prev.getMonth()]}</button><b>${MONF[m - 1]} ${y}</b><button class="chip" data-ns="${key(next)}" ${next > end ? 'disabled' : ''}>${MON[next.getMonth()]} ›</button></div>
    <div class="cal">${['S', 'M', 'T', 'W', 'T', 'F', 'S'].map(d => `<span class="cal-h">${d}</span>`).join('')}${'<span></span>'.repeat(first)}
      ${Array.from({ length: days }, (_, i) => i + 1).map(d => `<span class="cal-d ${d > lastDay ? 'future' : spent[d] ? 'spent' : 'free'}" title="${spent[d] ? inr(spent[d]) : 'no spending'}">${d}${spent[d] && d <= lastDay ? `<i>${spent[d] >= 1000 ? Math.round(spent[d] / 1000) + 'k' : Math.round(spent[d])}</i>` : ''}</span>`).join('')}</div>
    <p class="note">Green = no day-to-day spending. Rent, EMIs, investments and card bills don’t count. Based on bank data up to ${esc(fDay(end))}.</p>`;
}
function bindNoSpend() { document.querySelectorAll('[data-ns]').forEach(b => b.onclick = () => { state.nsMonth = b.dataset.ns; render(); }); }
/* price of a habit */


/* duplicates */
function findDupes() {
  const rows = allTx().filter(t => t.Type === 'Expenses' || t.Type === 'Income'), out = [], seen = new Set();
  const byAmt = {}; rows.forEach(t => { const k = `${t.Type}|${Math.round(spendAmt(t))}`; (byAmt[k] || (byAmt[k] = [])).push(t); });
  for (const list of Object.values(byAmt)) {
    if (list.length < 2) continue;
    const L = list.map(t => ({ t, ts: +(pDate(t.Date) || NaN) })).filter(x => isFinite(x.ts)).sort((x, y) => x.ts - y.ts);   // by date: only rows within 2 days are compared
    for (let i = 0; i < L.length; i++) for (let j = i + 1; j < L.length && L[j].ts - L[i].ts <= 2 * DAY; j++) {
      const a = L[i].t, b = L[j].t;
      const phoneA = !!a._pending || /app#/.test(a.Details || ''), phoneB = !!b._pending || /app#/.test(b.Details || '');
      if (!phoneA && !phoneB) { if (a.Details !== b.Details || txKey(a) !== txKey(b)) continue; }   // two bank rows only if identical
      else if (phoneA && phoneB && a.Category !== b.Category) continue;
      if (Math.abs(n(a.Amount)) < 50) continue;
      const k = [txKey(a), txKey(b)].sort().join('§'); if (seen.has(k)) continue; seen.add(k);
      out.push({ a, b, phone: phoneA || phoneB });
    }
  }
  return out.sort((x, y) => String(y.a.Date).localeCompare(String(x.a.Date))).slice(0, 40);
}
function viewDupes() {
  const list = findDupes();
  const line = t => `<div class="small" style="margin:2px 0">${esc(fDay(pDate(t.Date)))} · ${esc(t.Category)} · ${inr(spendAmt(t))}<br><span class="muted" style="overflow-wrap:anywhere">${esc(t._pending ? 'Phone entry (waiting for Excel): ' + (t.Details || '') : fullDetails(t))}</span></div>`;
  return `<p class="small muted" style="margin:0 0 10px">Pairs with the same amount within 2 days where at least one is a phone entry – often the same spend added by hand and then found in the bank statement.</p>
    ${list.map(p => `<section class="sec box">${line(p.a)}<hr class="hair">${line(p.b)}
      ${[p.a, p.b].filter(t => t._pending === 'pending').map(t => `<button class="chip" data-dup-del="${esc(t._id)}" data-sha="${esc(t._sha)}">Remove the phone entry</button>`).join('') || '<p class="small muted" style="margin:6px 0 0">Both are already in Excel – delete one row in Budget Tracking if it’s a real duplicate.</p>'}</section>`).join('')
      || '<section class="sec box"><p class="small muted" style="margin:0">No likely duplicates found.</p></section>'}`;
}
function bindDupes() {
  document.querySelectorAll('[data-dup-del]').forEach(b => b.onclick = async () => {
    try { await GH.deleteEntry(b.dataset.dupDel, b.dataset.sha); state.pending = state.pending.filter(p => p.id !== b.dataset.dupDel); LS.set('pending', state.pending); toast('Removed'); render(); }
    catch (e) { toast(e.message || 'Couldn’t reach GitHub'); }
  });
}
/* ======================================================================
   Statements and payslips: which months are in, which are missing
   ====================================================================== */
const ymKey = d => d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0');
const ymLabel = k => { const [y, m] = k.split('-').map(Number); return MON[m - 1] + ' ' + y; };
function coverage(monthsBack) {
  const now = new Date(), lastDone = new Date(now.getFullYear(), now.getMonth() - 1, 1), months = [];
  for (let i = (monthsBack || 12) - 1; i >= 0; i--) months.push(ymKey(new Date(lastDone.getFullYear(), lastDone.getMonth() - i, 1)));
  const pay = new Set(), banks = {};
  for (const r of sheetTable('Payslips', /^Month$/, null)) {
    const m = String(r.Month || '').match(/^([A-Za-z]{3})[a-z]*\s+(\d{4})/); if (!m) continue;
    const mi = MON.findIndex(x => x.toLowerCase() === m[1].toLowerCase()); if (mi >= 0) pay.add(m[2] + '-' + String(mi + 1).padStart(2, '0'));
  }
  for (const t of tbl('AppRecent')) {
    const d = String(t.Date || '').slice(0, 10); if (!/^\d{4}-\d\d-\d\d$/.test(d)) continue;
    if (t.Source === 'Payslip') { pay.add(d.slice(0, 7)); continue; }
    const b = (String(t.Source || '').match(/^Bank Statement - (.+)$/) || [])[1]; if (!b) continue;
    const x = banks[b] || (banks[b] = { first: d, last: d, months: new Set() });
    x.months.add(d.slice(0, 7)); if (d < x.first) x.first = d; if (d > x.last) x.last = d;
  }
  const today = ymKey(now) + '-' + String(now.getDate()).padStart(2, '0');
  const active = Object.keys(banks).filter(b => (pDate(today) - pDate(banks[b].last)) / DAY <= 150).sort();
  const firstPay = [...pay].sort()[0] || '9999';
  const rows = months.map(k => {
    const [y, m] = k.split('-').map(Number), end = new Date(y, m, 0), endKey = k + '-' + String(end.getDate()).padStart(2, '0');
    const bank = {};
    for (const b of active) {
      const x = banks[b];
      if (k < x.first.slice(0, 7)) bank[b] = { st: 'na' };
      else if ((pDate(endKey) - pDate(x.last)) / DAY <= 7) bank[b] = { st: 'ok' };
      else if (x.last.slice(0, 7) === k) bank[b] = { st: 'part', note: 'up to ' + fDay(pDate(x.last)).replace(/ \d{4}$/, '') };
      else bank[b] = { st: 'missing' };
    }
    return { k, pay: k < firstPay ? 'na' : pay.has(k) ? 'ok' : 'missing', bank };
  }).reverse();
  const todo = [];
  for (const r of rows) {
    if (r.pay === 'missing') todo.push({ k: r.k, what: 'Payslip' });
    for (const b of active) if (r.bank[b].st === 'missing' || r.bank[b].st === 'part') todo.push({ k: r.k, what: b + ' statement' + (r.bank[b].note ? ` (${r.bank[b].note})` : '') });
  }
  return { rows, banks: active, todo };
}
function homeMissingCard() {
  if (!state.data || new Date().getDate() < 2) return '';
  const c = coverage(3), last = ymKey(new Date(new Date().getFullYear(), new Date().getMonth() - 1, 1));
  const need = c.todo.filter(t => t.k === last); if (!need.length) return '';
  return `<button class="strip" data-gotab="coverage"><span class="strip-i warn">📅</span><span class="strip-t"><span>Upload for ${ymLabel(last)}</span><b>${esc(need.map(t => t.what.replace(/ \(.*\)$/, '')).join(', '))}</b></span><span class="strip-a">Check ›</span></button>`;
}
function viewCoverage() {
  if (!state.data) return '<section class="sec box"><p class="muted">Waiting for figures from Excel.</p></section>';
  const c = coverage(state.covMonths || 12), cell = (st, note) => st === 'ok' ? '<span class="good" aria-label="in">✓</span>'
    : st === 'na' ? '<span class="muted" aria-label="not needed">–</span>'
    : st === 'part' ? `<span class="warn" title="${esc(note || '')}">½</span>` : '<span class="bad" aria-label="missing">✗</span>';
  const pushed = state.data.pushedAt ? new Date(state.data.pushedAt) : null;
  return `<section class="hero"><p class="hero-k" style="margin-top:0">Statements and payslips</p>
      <h2 class="hero-v">${c.todo.length ? `${c.todo.length} missing` : 'All in'}</h2>
      <p class="hero-s" style="margin:-6px 0 0">Last ${state.covMonths || 12} finished months · Excel last sent figures ${pushed ? fDay(pushed) : '–'}</p></section>
    ${c.todo.length ? `<section class="sec box"><div class="sec-h"><h3>To upload</h3></div>
      ${c.todo.map(t => `<div class="kv"><span>${esc(t.what)}</span><b>${ymLabel(t.k)}</b></div>`).join('')}
      <p class="small muted" style="margin:10px 0 0">Put the files in your Google Drive. Payslips go in the payslip folder with “payslip” in the name; statements can go anywhere with the bank’s name in the file name (XLS or CSV from net banking reads best). Then open Excel on the PC.</p></section>` : ''}
    <section class="sec box"><div class="sec-h"><h3>Month by month</h3></div>
      <div class="cov-wrap"><table class="cov"><thead><tr><th>Month</th><th>Payslip</th>${c.banks.map(b => `<th>${esc(b)}</th>`).join('')}</tr></thead>
      <tbody>${c.rows.map(r => `<tr><td>${ymLabel(r.k)}</td><td>${cell(r.pay)}</td>${c.banks.map(b => `<td>${cell(r.bank[b].st, r.bank[b].note)}</td>`).join('')}</tr>`).join('')}</tbody></table></div>
      <p class="small muted" style="margin:10px 0 0">✓ in · ½ statement stops before month end · ✗ missing · – before you started. Banks with no rows for 5 months are left out.</p>
      <button class="more-btn" data-covmore>${(state.covMonths || 12) === 12 ? 'Show 24 months' : 'Show 12 months'}</button></section>`;
}
/* monthly data health check */
function healthItems() {
  const out = [], end = bankEnd(), k = kpis(), x = inv() || {};
  const ok = (good, title, fix, tab) => out.push({ good, title, fix, tab });
  ok(end && (Date.now() - end) / DAY < 7, end ? `Bank data up to ${fDay(end)}` : 'No bank data', 'Upload the statement to Drive, then open Excel on the PC', 'coverage');
  const ps = latestPayslip(), lastPs = ps && ps.months.length ? ps.months[ps.months.length - 1] : '', lm = new Date(); lm.setMonth(lm.getMonth() - 1);
  ok(new RegExp(MON[lm.getMonth()] + '.*' + lm.getFullYear()).test(lastPs) || new RegExp(MON[new Date().getMonth()] + '.*' + new Date().getFullYear()).test(lastPs), `Latest payslip: ${lastPs || 'none'}`, `Upload the ${MONF[lm.getMonth()]} payslip to Drive, then open Excel on the PC`, 'coverage');
  const upi = tbl('AppRecent').filter(t => t.Type === 'Expenses' && /UPI – Other|Uncategorised/i.test(t.Category) && end && (end - pDate(t.Date)) / DAY < 31).reduce((s, t) => s + spendAmt(t), 0);
  ok(upi < 5000, `Uncategorised spending last 30 days: ${inr(upi)}`, 'Sort UPI – Other into real categories', 'sort');
  ok(x.epf && Number(x.epf.invested) > 0, 'EPF invested entered', 'Enter it in PF / PPF', 'pfedit');
  const noCode = invHoldings().filter(h => !priceOf(h.code));
  ok(!noCode.length, noCode.length ? `${noCode.length} holding(s) without a live price: ${noCode.map(h => h.name).slice(0, 3).join(', ')}` : 'Every holding has a live price', 'Edit the buy and pick it from the search so the price code fills in', 'invest');
  const odd = invHoldings().filter(h => h.units > 0 && h.invested > 0 && h.price && /^\d+$/.test(h.code) && (h.price / (h.invested / h.units) > 2.5 || h.price / (h.invested / h.units) < 0.4));
  ok(!odd.length, odd.length ? `Price code looks wrong for ${odd.map(h => `${h.name} (₹${h.price} now vs ₹${(h.invested / h.units).toFixed(2)} paid)`).join(', ')}` : 'Fund prices match what you paid', 'Change the price code in Excel (Stocks & MF, Code column)', 'invest');
  const neg = ((inv() || {}).holdings || []).map(h => ({ name: h.name, units: Number(h.units) || 0 })).filter(h => h.units < -0.001);
  ok(!neg.length, neg.length ? `Below zero units: ${neg.map(h => `${h.name} ${fUnits(h.units)}`).join(', ')}` : 'No holding below zero', 'Delete the extra sell, or add the missing older buys', 'invest');
  const missed = statuses('sips').filter(s => s.st.s === 'missed'); ok(!missed.length, missed.length ? `SIP not found: ${missed.map(s => s.it.name).join(', ')}` : 'SIPs on track', 'Check the platform / bank balance', 'sips');
  const td = tokenDays(); ok(td == null || td > 14, td == null ? 'GitHub token expiry unknown' : `GitHub token: ${td} days left`, 'Make a new token and paste it in the app and Excel', 'settings');
  ok(!(state.pending.length + state.trades.length + state.recats.length) || (Date.now() - new Date(state.data && state.data.pushedAt)) / DAY < 3, `${state.pending.length + state.trades.length + state.recats.length} change(s) waiting for Excel`, 'Open the workbook and save', null);
  return out;
}
function viewCheck() {
  const items = healthItems(), bad = items.filter(i => !i.good).length;
  return `<section class="hero"><p class="hero-k" style="margin-top:0">Health check</p><h2 class="hero-v">${bad ? `${bad} thing${bad === 1 ? '' : 's'} to fix` : 'All good'}</h2></section>
    <section class="sec box">${items.map(i => `<div class="kv"><span>${esc(i.title)}${i.good ? '' : `<br><span class="small muted">${esc(i.fix)}</span>`}</span>${i.good ? '<span class="good">✓</span>' : i.tab ? `<button class="chip" data-gotab="${i.tab}">Fix</button>` : '<span class="warn">!</span>'}</div>`).join('')}</section>`;
}

/* ======================================================================
   Tax tools (FY 2026-27 slabs; Budget 2026 kept them unchanged)
   ====================================================================== */
function slabTax(inc, slabs) { let t = 0, lo = 0; for (const [hi, r] of slabs) { if (inc > lo) t += (Math.min(inc, hi) - lo) * r; lo = hi; } return t; }
function taxNew(taxable) { let t = slabTax(taxable, [[400000, 0], [800000, .05], [1200000, .10], [1600000, .15], [2000000, .20], [2400000, .25], [Infinity, .30]]); if (taxable <= 1200000) t = 0; else t = Math.min(t, taxable - 1200000); return Math.round(t * 1.04); }
function taxOld(taxable) { let t = slabTax(taxable, [[250000, 0], [500000, .05], [1000000, .20], [Infinity, .30]]); if (taxable <= 500000) t = 0; return Math.round(t * 1.04); }
function fyIncome() {
  const from = fyStart(), months = Math.max(1, Math.min(12, (new Date().getFullYear() - from.getFullYear()) * 12 + new Date().getMonth() - 3 + 1));
  const ps = sheetTable('Payslips', /^Month$/, null).filter(r => /\d{4}/.test(r.Month || '') && String(r['Financial Year'] || '').includes(String(from.getFullYear())));
  const gross = ps.reduce((s, r) => s + num(r['Gross Earnings']), 0), last = ps.length ? num(ps[ps.length - 1]['Gross Earnings']) : 0;
  const basic = ps.length ? num(ps[ps.length - 1].Basic) : 0, hra = ps.length ? num(ps[ps.length - 1].HRA) : 0;
  const salaryYear = gross + last * Math.max(0, 12 - ps.length), inFy = t => { const d = pDate(t.Date); return d && d >= from; };
  const sum = re => tbl('AppRecent').filter(t => t.Type === 'Income' && re.test(t.Category) && inFy(t)).reduce((s, t) => s + spendAmt(t), 0);
  const coach = receiptsList().filter(r => pDate(r.date) >= from).reduce((s, r) => s + (r.cur === '₹' ? Number(r.total) || 0 : Number(r.inr) || 0), 0);
  const side = excelSideIncome().reduce((s, j) => s + j.fy, 0);
  return { months, salaryYear, basicM: basic, hraM: hra, interest: sum(/interest/i), dividend: sum(/dividend/i), coach, side, slips: ps.length };
}
function viewRegime() {
  const f = fyIncome(), p = state.docs.profile || {}, tx = p.tax || {}, x80 = excel80C();
  const c80 = Math.min(150000, x80 && x80.total != null ? x80.total + x80.extra.reduce((s, e) => s + e.v, 0) : 0);
  const v = { rent: tx.rent ?? 0, metro: tx.metro ?? false, d80: tx.d80 ?? 0, hl: tx.homeLoan ?? 0, nps: tx.nps ?? 0, c80: tx.c80 ?? c80 };
  const other = (f.coach + f.side) / f.months * 12 + f.interest / f.months * 12 + f.dividend / f.months * 12;
  const hraEx = v.rent > 0 ? Math.max(0, Math.min(f.hraM * 12, v.rent * 12 - 0.1 * f.basicM * 12, (v.metro ? 0.5 : 0.4) * f.basicM * 12)) : 0;
  const newTaxable = Math.max(0, f.salaryYear - 75000 + other), newT = taxNew(newTaxable);
  const oldTaxable = Math.max(0, f.salaryYear - 50000 - hraEx - 2400 - Math.min(150000, v.c80) - Math.min(100000, v.d80) - Math.min(200000, v.hl) - Math.min(50000, v.nps) + other - Math.min(10000, f.interest / f.months * 12));
  const oldT = taxOld(oldTaxable), better = newT <= oldT ? 'new' : 'old';
  const row = (l, a, b) => `<div class="kv"><span>${l}</span><span class="num" style="display:flex;gap:18px"><span style="min-width:84px;text-align:right">${a}</span><span style="min-width:84px;text-align:right">${b}</span></span></div>`;
  return `<section class="hero"><p class="hero-k" style="margin-top:0">FY ${fyStart().getFullYear()}-${String(fyStart().getFullYear() + 1).slice(2)} estimate</p>
      <h2 class="hero-v" style="font-size:26px">${better === 'new' ? 'New' : 'Old'} regime saves ${inr(Math.abs(oldT - newT))}</h2>
      <div class="hero-tiles"><div><span>New regime tax</span><b class="num">${inr(newT)}</b></div><div><span>Old regime tax</span><b class="num">${inr(oldT)}</b></div></div></section>
    <section class="sec box"><div class="sec-h"><h3>How it’s worked out</h3><span class="small">New · Old</span></div>
      ${row(`Salary for the year<br><span class="small muted">${f.slips} payslips + rest at the latest gross</span>`, inr(f.salaryYear), inr(f.salaryYear))}
      ${row('Other income (coaching, side jobs, interest, dividends – full-year estimate)', inr(other), inr(other))}
      ${row('Standard deduction', '−' + inr(75000), '−' + inr(50000))}
      ${row('HRA exemption', '–', '−' + inr(hraEx))}
      ${row('80C · 80D · home loan · NPS', '–', '−' + inr(Math.min(150000, v.c80) + Math.min(100000, v.d80) + Math.min(200000, v.hl) + Math.min(50000, v.nps)))}
      ${row('<b>Taxable</b>', `<b>${inr(newTaxable)}</b>`, `<b>${inr(oldTaxable)}</b>`)}
      ${row('<b>Tax incl. 4% cess</b>', `<b>${inr(newT)}</b>`, `<b>${inr(oldT)}</b>`)}
      <p class="small muted" style="margin:8px 0 0">New regime: ₹75,000 standard deduction; up to ₹12 lakh taxable is tax-free. Slabs are unchanged by Budget 2026. Estimate only – not tax advice.</p></section>
    <section class="card"><h2 style="margin-top:0">Your deductions (old regime)</h2>
      <label class="f" for="rg-rent">Rent paid per month (₹)</label><input class="inp num" id="rg-rent" inputmode="numeric" value="${esc(v.rent)}">
      <label class="tick"><input type="checkbox" id="rg-metro" ${v.metro ? 'checked' : ''}> I live in Delhi, Mumbai, Kolkata or Chennai</label>
      <label class="f" for="rg-c80">80C total (₹, max 1.5 lakh)</label><input class="inp num" id="rg-c80" inputmode="numeric" value="${esc(v.c80)}">
      <label class="f" for="rg-d80">80D health insurance (₹)</label><input class="inp num" id="rg-d80" inputmode="numeric" value="${esc(v.d80)}">
      <label class="f" for="rg-hl">Home-loan interest (₹ a year)</label><input class="inp num" id="rg-hl" inputmode="numeric" value="${esc(v.hl)}">
      <label class="f" for="rg-nps">NPS 80CCD(1B) (₹, max 50,000)</label><input class="inp num" id="rg-nps" inputmode="numeric" value="${esc(v.nps)}">
      <button class="primary" id="rg-save">Save and recalculate</button></section>
    ${viewAdvTax(newT <= oldT ? 'new' : 'old', f, other)}
    ${viewAis(f)}`;
}
function bindRegime() {
  const $ = id => document.getElementById(id), nv = id => Number(String($(id).value).replace(/[,₹\s]/g, '')) || 0;
  $('rg-save').onclick = async () => {
    const old = state.docs.profile; state.docs.profile = { ...(state.docs.profile || {}), tax: { rent: nv('rg-rent'), metro: $('rg-metro').checked, c80: nv('rg-c80'), d80: nv('rg-d80'), homeLoan: nv('rg-hl'), nps: nv('rg-nps') } };
    try { await saveDoc('profile', 'Tax deductions'); toast('Saved'); } catch (e) { state.docs.profile = old; toast(e.message || 'Couldn’t reach GitHub'); } render();
  };
  const sv = $('adv-save'); if (sv) sv.onclick = async () => {
    const old = state.docs.advtax; state.docs.advtax = state.advPlan;
    try { await saveDoc('advtax', 'Advance tax reminders'); toast('Reminders on – a week and a day before each date'); } catch (e) { state.docs.advtax = old; toast(e.message || 'Couldn’t reach GitHub'); } render();
  };
  const ai = $('ais-save'); if (ai) ai.onclick = async () => {
    const ais = {}; document.querySelectorAll('[data-ais]').forEach(i => { ais[i.dataset.ais] = Number(i.value.replace(/[,₹\s]/g, '')) || 0; });
    const old = state.docs.profile; state.docs.profile = { ...(state.docs.profile || {}), ais };
    try { await saveDoc('profile', 'AIS figures'); toast('Saved'); } catch (e) { state.docs.profile = old; toast(e.message || 'Couldn’t reach GitHub'); } render();
  };
}
/* advance tax on non-salary income: due 15 Jun 15%, 15 Sep 45%, 15 Dec 75%, 15 Mar 100% */
function viewAdvTax(regime, f, other) {
  const salaryOnly = regime === 'new' ? taxNew(Math.max(0, f.salaryYear - 75000)) : taxOld(Math.max(0, f.salaryYear - 50000));
  const withOther = regime === 'new' ? taxNew(Math.max(0, f.salaryYear - 75000 + other)) : taxOld(Math.max(0, f.salaryYear - 50000 + other));
  const extra = Math.max(0, withOther - salaryOnly), y = fyStart().getFullYear();
  const due = [[`${y}-06-15`, .15], [`${y}-09-15`, .45], [`${y}-12-15`, .75], [`${y + 1}-03-15`, 1]].map(([d, p]) => ({ due: d, amount: Math.round(extra * p) }));
  // instalments whose date has passed are added to the next one (that's what you'd actually pay)
  const today0 = dayOnly(new Date()); let carried = 0;
  const sched = due.map((x, i) => { const part = x.amount - (i ? due[i - 1].amount : 0); if (pDate(x.due) < today0) { carried += part; return { due: x.due, amount: 0, missed: part, cumulative: x.amount }; } const amt = part + carried, inc = carried; carried = 0; return { due: x.due, amount: amt, includesMissed: inc, cumulative: x.amount }; });
  state.advPlan = { fy: y, regime, extra, schedule: sched };
  const on = state.docs.advtax && state.docs.advtax.fy === y;
  return `<section class="sec box"><div class="sec-h"><h3>Advance tax on coaching and side income</h3></div>
    <p class="small muted" style="margin:0 0 8px">TDS from salary only covers salary. Tax on other income of ${inr(other)} a year is about <b>${inr(extra)}</b>${extra > 10000 ? ' – over ₹10,000, so advance tax applies (interest under 234B/C if skipped).' : ' – under ₹10,000, so no advance tax is needed.'}</p>
    ${extra > 10000 ? state.advPlan.schedule.map(s => { const past = !!s.missed; return `<div class="kv"><span>${esc(fDay(pDate(s.due)))}<br><span class="small muted">${past ? `${inr(s.missed)} was due – added to the next date` : s.includesMissed ? `includes ${inr(s.includesMissed)} from earlier dates` : 'pay by this date'}</span></span><span class="num ${past ? 'muted' : ''}">${past ? '–' : inr(s.amount)}</span></div>`; }).join('')
      + `<button class="${on ? 'secondary' : 'primary'}" id="adv-save">${on ? 'Update reminders' : 'Remind me before each date'}</button>` : ''}</section>`;
}
/* AIS / 26AS cross-check: your figures vs the tax department's */
function viewAis(f) {
  const a = (state.docs.profile || {}).ais || {}, ours = { salary: f.salaryYear * f.slips / 12, interest: f.interest, dividend: f.dividend, other: f.coach + f.side };
  const lines = [['salary', 'Salary (so far)'], ['interest', 'Savings / FD interest'], ['dividend', 'Dividends'], ['other', 'Other income (coaching, side jobs)']];
  return `<section class="card"><h2 style="margin-top:0">Check against AIS / Form 26AS</h2>
    <p class="small muted" style="margin:0 0 6px">Open AIS on the income-tax portal (Services → Annual Information Statement) and type its totals. Big differences mean income the tax department sees that you haven’t recorded – or the other way round.</p>
    ${lines.map(([k, l]) => { const diff = a[k] ? a[k] - ours[k] : null; return `<label class="f" for="ais-${k}">${l} – yours ${inr(ours[k])}</label><div class="row" style="gap:8px"><input class="inp num" id="ais-${k}" data-ais="${k}" inputmode="numeric" value="${esc(a[k] || '')}" placeholder="AIS figure" style="flex:1;margin:0">${diff != null ? `<span class="small ${Math.abs(diff) > Math.max(1000, ours[k] * 0.05) ? 'bad' : 'good'}" style="min-width:90px;text-align:right">${Math.abs(diff) > Math.max(1000, ours[k] * 0.05) ? (diff > 0 ? 'AIS +' : 'AIS −') + inr(Math.abs(diff)) : 'matches'}</span>` : ''}</div>`; }).join('')}
    <button class="secondary" id="ais-save">Save and compare</button></section>`;
}

/* ======================================================================
   Life & convenience
   ====================================================================== */
const EMERGENCY_FIELDS = [['banks', 'Bank accounts', 'Bank, branch, last 4 digits, nominee'], ['policies', 'Insurance policies', 'Insurer, policy no. (last 4), sum assured, nominee, agent phone'],
  ['investments', 'Investments', 'Groww / demat, EPF UAN, PPF account, where statements are'], ['loans', 'Loans and dues', 'Lender, EMI, who to call'],
  ['documents', 'Where documents are', 'Will, property papers, locker, DigiLocker'], ['contacts', 'People to call', 'Family, CA, lawyer, HR with phone numbers'], ['notes', 'Anything else', '']];
function viewEmergency() {
  const e = state.docs.emergency || {}, edit = state.emEdit;
  if (!edit && !Object.values(e).some(Boolean)) state.emEdit = true;
  return state.emEdit ? `<p class="small muted" style="margin:0 0 8px">What your family needs if something happens to you. Never type full account numbers, passwords or PINs – last 4 digits are enough.</p>
    <section class="card">${EMERGENCY_FIELDS.map(([k, l, h]) => `<label class="f" for="em-${k}">${l}</label><textarea class="inp" id="em-${k}" rows="3" placeholder="${esc(h)}">${esc(e[k] || '')}</textarea>`).join('')}
      <button class="primary" id="em-save">Save</button>${Object.values(e).some(Boolean) ? '<button class="secondary" id="em-cancel">Cancel</button>' : ''}</section>`
    : `<section class="sec box"><div class="sec-h"><h3>Emergency information</h3><button id="em-edit">Edit</button></div>
      ${EMERGENCY_FIELDS.filter(([k]) => e[k]).map(([k, l]) => `<div class="em-b"><b>${l}</b><p>${esc(e[k]).replace(/\n/g, '<br>')}</p></div>`).join('')}</section>
      <p class="note">Family phones can see this if you tick “Emergency card” in Family view. Kept in your private data repo.</p>`;
}
function bindEmergency() {
  const $ = id => document.getElementById(id);
  if ($('em-edit')) $('em-edit').onclick = () => { state.emEdit = true; render(); };
  if ($('em-cancel')) $('em-cancel').onclick = () => { state.emEdit = false; render(); };
  if ($('em-save')) $('em-save').onclick = async () => {
    const e = {}; EMERGENCY_FIELDS.forEach(([k]) => { e[k] = $('em-' + k).value.trim(); });
    if (Object.values(e).some(v => /\b\d{9,18}\b/.test(v))) { toast('Looks like a full account number – keep only the last 4 digits'); return; }
    const old = state.docs.emergency; state.docs.emergency = e;
    try { await saveDoc('emergency', 'Emergency information'); state.emEdit = false; toast('Saved'); } catch (err) { state.docs.emergency = old; toast(err.message || 'Couldn’t reach GitHub'); } render();
  };
}
/* education fund */
function viewEduCalc() {
  const c = state.edu || (state.edu = { age: 5, at: 18, cost: 1500000, infl: 10, ret: 12, have: 0 });
  const yrs = Math.max(1, c.at - c.age), fut = c.cost * Math.pow(1 + c.infl / 100, yrs), r = c.ret / 1200, nM = yrs * 12;
  const haveFv = c.have * Math.pow(1 + c.ret / 100, yrs), sip = Math.max(0, (fut - haveFv) * r / ((Math.pow(1 + r, nM) - 1) * (1 + r)));
  const f = (k, l, s) => `<div><label class="f" for="ed-${k}">${l}</label><input class="inp num" id="ed-${k}" data-ed="${k}" inputmode="numeric" value="${c[k]}" ${s || ''}></div>`;
  return `<section class="card"><h2 style="margin-top:0">Child’s education fund</h2>
    <div class="row2">${f('age', 'Child’s age now')}${f('at', 'Needed at age')}</div>
    <div class="row2">${f('cost', 'Cost today (₹)')}${f('have', 'Already saved (₹)')}</div>
    <div class="row2">${f('infl', 'Fee inflation %')}${f('ret', 'Expected return %')}</div>
    <div class="kv" style="margin-top:10px"><span>Cost in ${yrs} years</span><b class="num">${inr(fut)}</b></div>
    <div class="kv"><span><b>SIP needed each month</b></span><b class="num good">${inr(sip)}</b></div>
    <button class="secondary" id="ed-goal">Save as a goal</button></section>`;
}
function bindEduCalc() {
  document.querySelectorAll('[data-ed]').forEach(i => i.onchange = () => { state.edu[i.dataset.ed] = Number(i.value.replace(/[,₹\s%]/g, '')) || 0; render(); });
  const b = document.getElementById('ed-goal'); if (b) b.onclick = () => {
    const c = state.edu, yrs = Math.max(1, c.at - c.age), d = new Date(); d.setFullYear(d.getFullYear() + yrs);
    docAdd('goals', { name: 'Education fund', target: Math.round(c.cost * Math.pow(1 + c.infl / 100, yrs)), date: `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}`, saved: c.have, ret: c.ret });
  };
}
/* glance: one small screen with the essentials */

/* all tools on one screen */
function viewTools() {
  const g = (title, items) => `<section class="sec tl-sec"><div class="sec-h"><h3>${title}</h3></div><div class="shortcuts">${items.map(([t, i, l]) => `<button class="sc" data-gotab="${t}" data-q="${esc((l + ' ' + (TITLES[t] || '') + ' ' + t + ' ' + title).toLowerCase())}"><span class="sc-i" aria-hidden="true">${i}</span><span>${l}</span></button>`).join('')}</div></section>`;
  return `<input class="inp" id="tl-q" type="search" placeholder="Search tools – rent, car, fund, tax…" autocomplete="off" style="margin:0 0 12px"><p class="small muted" id="tl-none" style="display:none;margin:0 4px 12px">No tool matches.</p>` + g('Spending', [['balance', '📉', 'Bank balance ahead'], ['mplan', '🧭', 'Money plan'], ['moneyin', '💸', 'Money in'], ['subplan', '📺', 'Subscription plan'], ['subcheck', '🔍', 'Subscriptions found'], ['nospend', '🗓', 'No-spend'],   ['dupes', '👯', 'Duplicates'], ['shared', '🤝', 'Shared'], ['sort', '🗂', 'Sort UPI'], ['spends', '🏪', 'Top payees'], ['afford', '🤔', 'Afford it?']])
    + g('Investments', [['stockwatch', '🚩', 'Stock watch'], ['specstocks', '🎲', 'Speculative stocks'], ['sipgrow', '🪜', 'SIP step-up planner'],   ['mix', '⚖️', 'Rebalance'], ['alerts', '🔔', 'Price alerts'], ['gains', '📑', 'Capital gains'], ['overlap', '🧩', 'Fund overlap'], ['divs', '💸', 'Dividends'], ['others', '🏦', 'FD / NPS / SGB'], ['tax', '🧮', 'Tax & 80C'], ['gains', '🌾', 'Tax harvest'], ['import', '📥', 'Import']])
    + g('Look back', [['wallet', '👛', 'Wallet Score & life stage'], ['yearplan', '🗓️', 'Year money plan'],   ['ask', '💬', 'Ask your money'], ['whyover', '🔍', 'Why over the limit?'], ['wrapped', '🎁', 'Money Wrapped'],  ])
    + g('Safety', [ ['rentplan', '🏠', 'Rent planner'], ])
    + g('Plan ahead', [['holidays', '🏖️', 'Holidays & leave planner'], ['moneydate', '☕', 'Monthly check'],  ['paycal', '🗓', 'Bill-pay calendar'],  ['whatif', '🎚', 'What if…'], ['car', '🚗', 'Car planner'], ['homeloan', '🏠', 'Home loan'], ['fundrev', '🔎', 'Fund review'], ['dips', '📉', 'Price-drop watch']])
    + g('Salary', [['earned', '📊', 'Salary to date'], ['salary', '💼', 'Payslips'], ['famtx', '👨‍👩‍👧', 'Family money']])
    + g('Tax', [['yearend', '📆', 'Year-end checklist'], ['moneyin', '💸', 'Money in'], ['rent', '🧾', 'Rent receipts'], ['regime', '⚖', 'Tax regime']])
    + g('Life', [['credit', '📈', 'Credit score'], ['lic', '🛡', 'LIC worth it?'], ['efund', '🛟', 'Emergency fund'], ['emergency', '🆘', 'Emergency contacts'], ['documents', '📁', 'Documents'], ['goals', '🎯', 'Goals'], ['cover', '☂️', 'Insurance'], ])
    + g('App', [['alertset', '🔔', 'Phone alerts'],  ['tidy', '🧹', 'Tidy rules'], ['restore', '🗄', 'Backups'], ['coverage', '📅', 'Statements'], ['check', '🩺', 'Data check'],  ['report', '📄', 'Report'], ]);
}



/* ======================================================================
   Money plan: this month's salary split into buckets, with paid / left
   ====================================================================== */
const MP_BUCKETS = [['Housing', 'Rent', '🏠'], ['Insurance', 'Insurance', '🛡'], ['Loans/EMI', 'Loan EMI', '🏦'], ['Credit Card Bills', 'Cards (all spending)', '💳'], ['Donation', 'Donation', '🙏']];
function mpMonth() { return isoToday().slice(0, 7); }
function mpSpentBy(ym) {
  const by = {}; let other = 0, saved = 0, stocks = 0;
  for (const t of allTx()) {
    if (!String(t.Date).startsWith(ym)) continue; const a = spendAmt(t);
    if (t.Type === 'Savings' && /Investments/i.test(t.Category || '')) saved += a;
    else if (t.Type === 'Expenses' && !ASIDE_OUT.test(t.Category || '')) { if (MP_BUCKETS.some(([c]) => c === t.Category)) by[t.Category] = (by[t.Category] || 0) + a; else other += a; }
  }
  for (const r of tradeLog()) if (String(r.date).startsWith(ym) && r.side === 'Buy' && !r.empty && !r.deleting && !isFundName(r.name)) stocks += Number(r.amount) || 0;
  return { by, other, saved, stocks };
}
function viewMoneyPlan() { return viewSafeToday() + viewCushion(false) + viewWeek() + (famOver() ? `<section class="sec"><div class="group"><button class="navrow" data-gotab="famtx"><span class="nt bad">Family money is over its limit this month<br><span class="small muted">see who got how much</span></span><span class="chev">›</span></button></div></section>` : '') + viewMoneyPlan0(); }
function viewMoneyPlan0() {
  const ym = mpMonth(), [y, m] = ym.split('-').map(Number), net = netPay(ym), plan = activePlan(), lim = plan.limits || {}, sv = Number(plan.savings) || 0;
  const s = mpSpentBy(ym), rows = MP_BUCKETS.map(([c, l, i]) => ({ c, l, i, plan: Number(lim[c]) || 0, done: s.by[c] || 0 })).filter(r => r.plan || r.done);
  const otherPlan = Object.entries(lim).filter(([c]) => !MP_BUCKETS.some(([b]) => b === c) && !ASIDE_OUT.test(c)).reduce((a, [, v]) => a + (Number(v) || 0), 0);
  const planned = rows.reduce((a, r) => a + r.plan, 0) + otherPlan + sv, spare = isFinite(net) ? net - planned : NaN;
  const sipPlan = sipPlanGet(), sipTot = Object.values(sipPlan).reduce((a, v) => a + (Number(v) || 0), 0), ef = Number(efPlanGet().monthly) || 0;
  const ppf = (state.docs.sips || []).filter(x => /PPF/i.test(x.name)).reduce((a, x) => a + (Number(x.amount) || 0), 0);
  const mfDone = fundBuysIn(ym), ppfSt = statuses('sips').filter(x => /PPF/i.test(x.it.name));
  const bar = (done, pl) => `<div class="meter thin ${pl && done > pl * 1.02 ? 'over' : done >= pl * 0.98 && pl ? 'inc' : ''}"><i style="width:${pl ? Math.min(100, done / pl * 100).toFixed(1) : 0}%"></i></div>`;
  const line = (icon, label, pl, done, note, good) => `<div class="brow"><div class="row"><span>${icon} ${esc(label)}${note ? `<br><span class="small muted">${note}</span>` : ''}</span>
      <span class="num small"><b>${inr(done)}</b> of ${inr(pl)}<br><span class="${good ? (done >= pl ? 'good' : 'muted') : done > pl ? 'bad' : 'muted'}">${good ? (done >= pl ? 'done' : inr(pl - done) + ' to go') : done > pl ? inr(done - pl) + ' over' : inr(pl - done) + ' left'}</span></span></div>${bar(done, pl)}</div>`;
  return `<section class="hero"><p class="hero-k" style="margin-top:0">${MONF[m - 1]} plan</p><h2 class="hero-v num">${isFinite(net) ? inr(net) : '—'}</h2>
      <p class="hero-s" style="margin:0">${MONF[(m + 10) % 12]} salary · savings target <b>${inr(sv)}</b>${isFinite(spare) ? ` · ${spare >= 0 ? `${inr(spare)} not planned` : `<span class="bad">planned ${inr(-spare)} more than salary</span>`}` : ''}</p></section>
    <section class="sec box"><div class="sec-h"><h3>Bills and spending</h3><button data-gotab="budget">Change</button></div>
      ${rows.map(r => line(r.i, r.l, r.plan, r.done, r.c === 'Housing' ? '₹10,000 bank + ₹20,000 cash' : r.c === 'Credit Card Bills' ? 'card bills paid this month' : '', false)).join('')}
      ${otherPlan || s.other ? line('🧾', 'Other spending (UPI, cash…)', otherPlan, s.other, otherPlan ? '' : 'Planned ₹0 – everything should go on cards', false) : ''}</section>
    <section class="sec box"><div class="sec-h"><h3>Savings</h3><button data-gotab="sips">SIPs</button></div>
      ${line('🔁', 'Mutual fund SIPs', sipTot, mfDone, 'from your buys this month', true)}
      ${licMonthly() ? line('🛡', 'LIC premium (counts as saving)', licMonthly(), allTx().filter(t => t.Type === 'Expenses' && String(t.Date).startsWith(ym) && isLicTx(t)).reduce((x, t) => x + spendAmt(t), 0), 'paid from your bank on the 7th', true) : ''}
      ${ppf ? line('🏛', 'PPF (deposit by the 5th)', ppf, ppfSt.some(x => x.st.s === 'paid') ? ppf : 0, ppfSt[0] ? esc(ppfSt[0].st.txt) : '', true) : ''}
      ${ef ? `<div class="kv"><span>🛟 Emergency fund<br><span class="small muted">into the joint account – your wife’s money, not from your pay</span></span><span class="num">${inr(ef)}<br><button class="linkbtn" data-gotab="efund">Plan</button></span></div>` : ''}
      <div class="kv"><span>All savings from your banks this month</span><b class="num ${s.saved >= sv ? 'good' : ''}">${inr(s.saved)} <span class="small muted">of ${inr(sv)}</span></b></div>
      ${s.stocks ? `<p class="small muted" style="margin:6px 0 0">Includes ${inr(s.stocks)} of single stocks – not part of the SIP plan.</p>` : ''}</section>
    ${asideNote(ym)}
    ${viewLastMonth()}
    <p class="note">Salary is last month’s payslip. Rent, insurance, EMI and cards come from your bank data; savings count transactions in the Investments category. Family transfers and part-time income are kept out of this plan.</p>`;
}

/* ======================================================================
   SIP plan vs actual, fund mix by company size, funds vs Nifty 50
   ====================================================================== */
const SIP_PLAN_DEFAULT = { 'ICICI Prudential Large Cap Fund Direct Growth': 4000, 'Kotak Nifty Next 50 Index Fund Direct Growth': 3000, 'Axis Multicap Fund Direct Growth': 4000, 'Invesco India Mid Cap Fund Direct Growth': 4500, 'Nippon India Small Cap Fund Direct Growth': 4500 };
function sipPlanGet() { const p = state.docs.profile && state.docs.profile.sipPlan; return p && Object.keys(p).length ? p : SIP_PLAN_DEFAULT; }
function isFundName(nm) { const h = (inv() && inv().holdings || []).find(x => x.name.toLowerCase() === String(nm).toLowerCase()); return h ? /^\d+$/.test(String(h.code || '')) : /fund|index|direct/i.test(nm); }
function fundBuysIn(ym, name) { return tradeLog().filter(r => String(r.date).startsWith(ym) && r.side === 'Buy' && !r.empty && !r.deleting && isFundName(r.name) && (!name || r.name.toLowerCase() === name.toLowerCase())).reduce((a, r) => a + (Number(r.amount) || 0), 0); }
function capOf(h) {
  const s = h.name.toLowerCase();                // size from the fund's name (the Excel type groups small and mid together)
  if (!/^\d+$/.test(String(h.code || ''))) return 'Stocks';
  if (/gilt|debt|liquid|bond|overnight|money market/.test(s + ' ' + (h.type || '').toLowerCase())) return 'Debt';
  if (/psu|infra|bank|pharma|it fund|technology|consumption|thematic|sector/.test(s)) return 'Theme';
  if (/small/.test(s)) return 'Small';
  if (/large and mid|large & mid|multi|flexi/.test(s)) return 'Multi';
  if (/mid/.test(s)) return 'Mid';
  return 'Large';
}
const CAP_LABEL = { Large: 'Large companies', Multi: 'Multicap / large & mid', Mid: 'Mid-size', Small: 'Small companies', Theme: 'Sector / theme', Debt: 'Debt (safe)', Stocks: 'Single stocks' };
function capMix() {
  const m = {}; for (const h of invHoldings()) if (h.value > 0) { const k = capOf(h); m[k] = (m[k] || 0) + h.value; }
  const funds = ['Large', 'Multi', 'Mid', 'Small', 'Theme'].reduce((a, k) => a + (m[k] || 0), 0);
  return { m, funds };
}
function viewCapMix() {
  const { m, funds } = capMix(); if (!funds) return '';
  const small = (m.Small || 0) / funds, steady = ((m.Large || 0) + (m.Multi || 0) * 0.5) / funds;
  return `<section class="sec box"><div class="sec-h"><h3>Equity funds by company size</h3><span class="small num">${inr(funds)}</span></div>
    ${['Large', 'Multi', 'Mid', 'Small', 'Theme'].filter(k => m[k]).map(k => `<div class="brow"><div class="row"><span>${CAP_LABEL[k]}</span><span class="num small"><b>${Math.round(m[k] / funds * 100)}%</b> · ${inr(m[k])}</span></div><div class="meter thin ${k === 'Small' && small > 0.3 ? 'over' : ''}"><i style="width:${(m[k] / funds * 100).toFixed(1)}%"></i></div></div>`).join('')}
    <p class="small ${small > 0.3 ? 'warn' : 'good'}" style="margin:8px 0 0">${small > 0.3 ? `Small caps are ${Math.round(small * 100)}% – above 30%. They can fall 30–40% in a bad year; put more of new SIP money into large and multicap funds until this comes down.` : `Small caps ${Math.round(small * 100)}% – within the 30% guide.`}${steady < 0.35 ? ' The steadier part (large companies) is under 35%.' : ''}</p>
    ${m.Stocks || m.Debt ? `<p class="small muted" style="margin:6px 0 0">Not counted above: ${[m.Stocks ? `single stocks ${inr(m.Stocks)}` : '', m.Debt ? `debt funds ${inr(m.Debt)}` : ''].filter(Boolean).join(' · ')}.</p>` : ''}</section>`;
}
function viewSipPlan() {
  const p = sipPlanGet(), ym = isoToday().slice(0, 7), names = Object.keys(p), tot = names.reduce((a, k) => a + (Number(p[k]) || 0), 0), ed = state.sipPlanEdit;
  const avg3 = nm => { let s = 0; const d = new Date(); for (let i = 1; i <= 3; i++) s += fundBuysIn(ymKey(new Date(d.getFullYear(), d.getMonth() - i, 1)), nm); return s / 3; };
  const short = nm => nm.replace(/ Fund| Direct| Growth|\(.*?\)/gi, '').replace(/\s+/g, ' ').trim();
  if (ed) return `<section class="card"><h2 style="margin-top:0">SIP plan</h2>
      ${names.map((nm, i) => `<label class="f" for="sp-${i}">${esc(short(nm))}</label><input class="inp num" id="sp-${i}" inputmode="numeric" value="${esc(p[nm])}">`).join('')}
      <button class="primary" id="sp-save">Save plan</button><button class="secondary" id="sp-cancel">Cancel</button>
      <p class="note">Change the amount in Groww too – this only tracks the plan.</p></section>`;
  const done = names.reduce((a, nm) => a + fundBuysIn(ym, nm), 0);
  return `<section class="sec box"><div class="sec-h"><h3>SIP plan · ${MON[new Date().getMonth()]}</h3><button id="sp-edit">Change</button></div>
    ${names.map(nm => { const pl = Number(p[nm]) || 0, d = fundBuysIn(ym, nm), a = avg3(nm);
      return `<div class="brow"><div class="row"><span>${esc(short(nm))}<br><span class="small muted">last 3 months avg ${inr(a)}</span></span><span class="num small"><b>${inr(d)}</b> of ${inr(pl)}<br><span class="${d >= pl * 0.98 ? 'good' : 'muted'}">${d >= pl * 0.98 ? 'done' : inr(pl - d) + ' to go'}</span></span></div><div class="meter thin ${d >= pl * 0.98 ? 'inc' : ''}"><i style="width:${pl ? Math.min(100, d / pl * 100).toFixed(1) : 0}%"></i></div></div>`; }).join('')}
    <div class="kv"><span><b>Total</b></span><b class="num">${inr(done)} of ${inr(tot)}</b></div>
    <p class="small muted" style="margin:6px 0 0">Counted from the buys in your investment log for this month.</p></section>`;
}
function bindSipPlan() {
  const $ = id => document.getElementById(id);
  if ($('sp-edit')) $('sp-edit').onclick = () => { state.sipPlanEdit = true; render(); };
  if ($('sp-cancel')) $('sp-cancel').onclick = () => { state.sipPlanEdit = false; render(); };
  if ($('sp-save')) $('sp-save').onclick = async () => {
    const p = sipPlanGet(), np = {}; Object.keys(p).forEach((nm, i) => { np[nm] = Number(String($('sp-' + i).value).replace(/[,₹\s]/g, '')) || 0; });
    const old = state.docs.profile; state.docs.profile = { ...(Array.isArray(old) ? {} : old || {}), sipPlan: np };
    try { await saveDoc('profile', 'SIP plan'); state.sipPlanEdit = false; toast('Saved'); } catch (e) { state.docs.profile = old; toast(e.message || 'Couldn’t reach GitHub'); } render();
  };
}
/* Your funds vs the same money put into a Nifty 50 index fund on the same days (benchmark.json, made by the price job) */
function viewVsNifty() {
  const b = state.benchmark; if (!b || !b.flows || !b.flows.length) return '';
  const fl = b.flows.map(f => ({ d: pDate(f[0]), v: f[1] })).filter(f => f.d);
  const mine = invHoldings().filter(h => /^\d+$/.test(String(h.code || ''))).reduce((a, h) => a + h.value, 0);
  const xm = xirr([...fl, { d: new Date(), v: mine }]), xb = xirr([...fl, { d: new Date(), v: b.value }]);
  if (xm == null || xb == null) return '';
  const diff = mine - b.value, ahead = diff >= 0;
  return `<section class="sec box"><div class="sec-h"><h3>Your funds vs Nifty 50</h3></div>
    <p class="small muted" style="margin:0 0 6px">The same money, on the same days, put into ${esc(b.name || 'a Nifty 50 index fund')} instead.</p>
    <div class="kv"><span>Your mutual funds</span><span class="num"><b>${inr(mine)}</b><br><span class="small">XIRR ${pctTxt(xm)}</span></span></div>
    <div class="kv"><span>Nifty 50 index fund</span><span class="num"><b>${inr(b.value)}</b><br><span class="small">XIRR ${pctTxt(xb)}</span></span></div>
    <p class="small ${ahead ? 'good' : 'warn'}" style="margin:8px 0 0">${ahead ? `You’re ahead of the index by ${inr(diff)}.` : `The index would have ${inr(-diff)} more.`} Judge this over 3+ years – a year or two says little.${b.navDate ? ` Index NAV ${esc(b.navDate)}.` : ''}</p></section>`;
}

/* ======================================================================
   Subscription plan (app/subplan.json): what you pay for, the card, when it renews
   ====================================================================== */
function subPlanYear(s) { return (Number(s.cost) || 0) * (s.every === 'Monthly' ? 12 : 1); }
function viewSubPlanSummary() {
  const l = state.docs.subplan || [], yr = l.reduce((a, s) => a + subPlanYear(s), 0);
  return `<section class="sec box"><div class="sec-h"><h3>Your subscription plan</h3><button data-gotab="subplan">Open</button></div>
    ${l.length ? `<div class="kv"><span>${l.length} services, ad-free</span><b class="num">${inr(yr)} a year<br><span class="small muted">${inr(yr / 12)} a month</span></b></div>` : '<p class="small muted" style="margin:0">List what you pay for, the card it’s on and when it renews – you get a reminder 7 days before each yearly renewal.</p>'}</section>`;
}
function nextRenew(s) {
  if (!s.renew) return null; const [, m, d] = String(s.renew).split('-').map(Number), t = dayOnly(new Date());
  if (s.every === 'Monthly') { let x = new Date(t.getFullYear(), t.getMonth(), d); if (x < t) x = new Date(t.getFullYear(), t.getMonth() + 1, d); return x; }
  let x = new Date(t.getFullYear(), m - 1, d); if (x < t) x = new Date(t.getFullYear() + 1, m - 1, d); return x;
}

/* card helpers: fixed bills on a card ("Electricity 1400, Wi-Fi 1000") + subscriptions put on it */
function cardFixed(c) {
  const out = String(c.fixed || '').split(',').map(x => x.trim()).filter(Boolean).map(x => { const mm = x.match(/^(.*?)\s*₹?\s*([\d,]+)\s*$/); return mm ? { name: mm[1].trim(), amt: Number(mm[2].replace(/,/g, '')) } : null; }).filter(Boolean);
  const key = String(c.name || '').toUpperCase(), subs = (state.docs.subplan || []).filter(s => key && String(s.card || '').toUpperCase() === key).reduce((a, s) => a + subPlanYear(s) / 12, 0);
  if (subs) out.push({ name: 'Subscriptions', amt: Math.round(subs) });
  return out;
}


/* ======================================================================
   Money in: part-time / professional payments – how much to keep for tax, how much to save
   Rules live in app/profile.json → incomeRules: [{name, keyword, tds, save}] ; incomeTax: 'full' | 'half'
   ====================================================================== */
const TAX_RATE = 0.208;                                   // your slab (20%) + 4% cess on extra income
const INCOME_RULES_DEFAULT = [
  { name: 'Remitly (classes)', keyword: 'REMITLY', tds: 0, save: 50 },
  { name: 'Venna L', keyword: 'VENNA L', tds: 0, save: 50 },
  { name: 'Mukku Su', keyword: 'MUKKU SU', tds: 0, save: 50 },
  { name: 'Project bonus', keyword: 'PROJECT BONUS', tds: 10, save: 80 }];
function incomeRules() { const p = state.docs.profile; return p && Array.isArray(p.incomeRules) && p.incomeRules.length ? p.incomeRules : INCOME_RULES_DEFAULT; }
function incomeTaxMode() { const p = state.docs.profile; return (p && p.incomeTax) || 'full'; }
/* share of the money that lands in the bank to keep for tax: (gross × taxed share × rate − TDS already cut) ÷ what you got */
function taxKeepPct(rule) { const t = (Number(rule.tds) || 0) / 100, share = incomeTaxMode() === 'half' ? 0.5 : 1; return Math.max(0, (share * TAX_RATE - t) / (1 - t)); }
function incomeCredits(since) {
  const rules = incomeRules().filter(r => String(r.keyword || '').trim().length >= 3), out = [], from = since || fyStart();
  for (const t of allTx()) {
    if (t.Type !== 'Income') continue; const d = pDate(t.Date); if (!d || d < from) continue;
    const det = String(t.Details || '').toUpperCase(), r = rules.find(x => det.includes(x.keyword.trim().toUpperCase())); if (!r) continue;
    const amt = spendAmt(t), keep = Math.round(amt * taxKeepPct(r)), save = Math.round((amt - keep) * (Number(r.save) || 0) / 100);
    const ef = Math.round(save * efShare() / 100);
    out.push({ t, d, r, amt, keep, save, ef, invest: save - ef, key: `${String(t.Date).slice(0, 10)}|${amt}|${String(t.Details).slice(0, 30)}` });
  }
  return out.sort((a, b) => b.d - a.d);
}
function incomeDone() { const p = state.docs.profile; return new Set((p && p.incomeDone) || []); }
async function markIncomeDone(keys, done) {
  const old = state.docs.profile, s = incomeDone(); keys.forEach(k => done ? s.add(k) : s.delete(k));
  state.docs.profile = Object.assign({}, Array.isArray(old) ? {} : old || {}, { incomeDone: [...s].slice(-200) }); render();
  try { await saveDoc('profile', 'Money in: moved'); } catch (e) { state.docs.profile = old; toast(e.message || 'Couldn’t reach GitHub'); render(); }
}
function homeMoneyInCard() {
  const done = incomeDone(), wk = new Date(Date.now() - 10 * DAY), fresh = incomeCredits(wk).filter(c => !done.has(c.key)); if (!fresh.length) return '';
  const c = fresh[0];
  return `<section class="sec box"><div class="sec-h"><h3>💸 ${inr(c.amt)} from ${esc(c.r.name)}</h3><span class="small muted">${esc(fDay(c.d))}</span></div>
    <div class="kv"><span>Keep for tax<br><span class="small muted">${c.r.tds ? `TDS ${c.r.tds}% already cut` : 'no TDS on this'}</span></span><b class="num">${inr(c.keep)}</b></div>
    ${c.ef ? `<div class="kv"><span>To the emergency fund (joint IDFC)<br><span class="small muted">${efShare()}% of the ${c.r.save}% you save</span></span><b class="num good">${inr(c.ef)}</b></div>` : ''}
    ${c.invest ? `<div class="kv"><span>Invest<br><span class="small muted">a lump sum into your index / flexi-cap fund${c.ef ? '' : ' – emergency fund is full'}</span></span><b class="num good">${inr(c.invest)}</b></div>` : ''}
    <div class="kv"><span>Free to spend</span><span class="num">${inr(c.amt - c.keep - c.save)}</span></div>
    <button class="primary" data-mi-done="${esc(c.key)}" style="margin:8px 0 0">I’ve moved it</button>${fresh.length > 1 ? ` <button class="linkbtn" data-gotab="moneyin" style="display:block;margin-top:6px">${fresh.length - 1} more to sort</button>` : ''}</section>`;
}
function viewMoneyIn() {
  const ed = state.miEdit; const rules = incomeRules(), mode = incomeTaxMode();
  if (ed) return `<section class="card"><h2 style="margin-top:0">Income rules</h2>
      <p class="small muted" style="margin:0 0 8px">Each payment is found by a word in your bank text (the payer’s name, REMITLY…). TDS = tax the payer already cut.</p>
      ${[0, 1, 2, 3, 4].map(i => { const r = ed[i] || {}; return `<div class="sj"><div class="row2"><div><label class="f" for="mi-n${i}">Name</label><input class="inp" id="mi-n${i}" value="${esc(r.name || '')}"></div>
        <div><label class="f" for="mi-k${i}">Bank word</label><input class="inp" id="mi-k${i}" value="${esc(r.keyword || '')}" autocapitalize="characters"></div></div>
        <div class="row2"><div><label class="f" for="mi-t${i}">TDS already cut (%)</label><input class="inp num" id="mi-t${i}" inputmode="numeric" value="${esc(r.tds ?? '')}"></div>
        <div><label class="f" for="mi-s${i}">Save (% after tax)</label><input class="inp num" id="mi-s${i}" inputmode="numeric" value="${esc(r.save ?? 50)}"></div></div></div>`; }).join('')}
      <button class="primary" id="mi-save">Save</button><button class="secondary" id="mi-cancel">Cancel</button></section>`;
  const all = incomeCredits(), done = incomeDone(), keep = all.reduce((a, c) => a + c.keep, 0), moved = all.filter(c => done.has(c.key)).reduce((a, c) => a + c.keep, 0);
  const got = all.reduce((a, c) => a + c.amt, 0), fy = fyStart(), due = new Date(fy.getFullYear() + 1, 2, 15);
  return `<section class="hero"><p class="hero-k" style="margin-top:0">Extra income this FY</p><h2 class="hero-v num">${inr(got)}</h2>
      <p class="hero-s" style="margin:0">Keep about <b>${inr(keep)}</b> for tax · pay by ${esc(fDay(due))}${mode === 'half' ? '' : ' (75% by 15 Dec if your CA says it’s taxed in full)'}</p></section>
    <section class="sec box"><div class="sec-h"><h3>How it’s taxed</h3></div>
      <div class="seg" id="mi-mode">${[['full', 'All of it (safe)'], ['half', '50% (professional scheme)']].map(([v, l]) => `<button data-v="${v}" class="${mode === v ? 'on' : ''}">${l}</button>`).join('')}</div>
      <p class="small muted" style="margin:8px 0 0">Ask your CA which applies. “50%” is the presumptive scheme for professional work: half of what you receive is taxed, and it’s paid in one go by 15 March.</p></section>
    ${viewSplitSetting()}
    ${(() => { const old = incomeCredits().filter(c => !incomeDone().has(c.key) && c.d < new Date(new Date().getFullYear(), new Date().getMonth(), 1)); return old.length ? `<section class="sec box"><p class="small" style="margin:0 0 6px">${old.length} older payment${old.length === 1 ? '' : 's'} (before this month) not ticked – already spent or moved?</p><button class="secondary" id="mi-oldall" style="margin:0">Mark all ${old.length} older as handled</button></section>` : ''; })()}
    <section class="sec box"><div class="sec-h"><h3>Rules</h3><button class="edit-btn" id="mi-edit">Edit</button></div>
      ${rules.map(r => `<div class="kv"><span>${esc(r.name)}<br><span class="small muted">${r.keyword ? 'bank word ' + esc(r.keyword) : '<span class="warn">add the bank word</span>'}${r.tds ? ` · TDS ${r.tds}% cut` : ''}</span></span><span class="num small">keep ${Math.round(taxKeepPct(r) * 100)}% for tax<br>save ${r.save}% of the rest</span></div>`).join('')}</section>
    <section class="sec box"><div class="sec-h"><h3>Payments this FY</h3><span class="small num">${inr(moved)} of ${inr(keep)} moved</span></div>
      ${all.map(c => `<div class="kv"><span>${esc(c.r.name)} · ${esc(fDay(c.d))}<br><span class="small muted">tax ${inr(c.keep)} · emergency ${inr(c.ef)} · invest ${inr(c.invest)}</span></span><span class="num">${inr(c.amt)}<br><label class="small"><input type="checkbox" data-mi-tick="${esc(c.key)}" ${done.has(c.key) ? 'checked' : ''}> moved</label></span></div>`).join('') || '<p class="small muted" style="margin:0">Nothing yet this FY.</p>'}</section>
    <p class="note">Tax estimate uses 20% + 4% cess (your slab). Keep the tax share in a separate savings account and pay it as advance tax on incometax.gov.in → e-Pay Tax.</p>`;
}
function bindMoneyIn() {
  const $ = id => document.getElementById(id), save = async (patch, msg) => { const old = state.docs.profile; state.docs.profile = Object.assign({}, Array.isArray(old) ? {} : old || {}, patch); render();
    try { await saveDoc('profile', msg); toast('Saved'); } catch (e) { state.docs.profile = old; toast(e.message || 'Couldn’t reach GitHub'); render(); } };
  document.querySelectorAll('#mi-mode button').forEach(b => b.onclick = () => save({ incomeTax: b.dataset.v }, 'Money in: tax treatment'));
  if ($('mi-edit')) $('mi-edit').onclick = () => { state.miEdit = incomeRules().map(r => ({ ...r })); render(); };
  if ($('mi-cancel')) $('mi-cancel').onclick = () => { state.miEdit = null; render(); };
  if ($('mi-save')) $('mi-save').onclick = () => {
    const rules = [0, 1, 2, 3, 4].map(i => ({ name: $('mi-n' + i).value.trim(), keyword: $('mi-k' + i).value.trim().toUpperCase(), tds: Number($('mi-t' + i).value) || 0, save: Math.min(100, Math.max(0, Number($('mi-s' + i).value) || 0)) })).filter(r => r.name || r.keyword);
    if (rules.some(r => r.keyword && r.keyword.length < 3)) { toast('Bank word needs at least 3 letters'); return; }
    state.miEdit = null; save({ incomeRules: rules }, 'Money in: rules');
  };
  document.querySelectorAll('[data-mi-tick]').forEach(b => b.onchange = () => markIncomeDone([b.dataset.miTick], b.checked));
  if ($('mi-oldall')) $('mi-oldall').onclick = () => markIncomeDone(incomeCredits().filter(c => c.d < new Date(new Date().getFullYear(), new Date().getMonth(), 1)).map(c => c.key), true);
}

/* ======================================================================
   Loan payoff planner: interest saved by closing early
   ====================================================================== */
function loanPayoff(l, rate, fee) {
  const i = (Number(rate) || 0) / 1200, nLeft = Number(l.left) || 0, emi = Number(l.emi) || 0; if (!i || !nLeft || !emi) return null;
  const principal = emi * (1 - Math.pow(1 + i, -nLeft)) / i, interest = emi * nLeft - principal, feeAmt = principal * (Number(fee) || 0) / 100 * 1.18;
  return { principal, interest, feeAmt, saved: interest - feeAmt };
}
function viewLoanPayoff() {
  const ls = allLoans().filter(l => !l.cleared && l.left > 0 && l.emi > 0); if (!ls.length) return '';
  const p = state.docs.profile || {}, rates = p.loanRates || {};
  return `<section class="sec box"><div class="sec-h"><h3>Close a loan early?</h3></div>
    ${ls.map((l, k) => { const r = rates[l.name] || {}, x = loanPayoff(l, r.rate, r.fee);
      return `<div class="sortrow"><b>${esc(l.name)}</b> <span class="small muted">${inr(l.emi)} × ${l.left} left</span>
        <div class="row2" style="margin-top:6px"><div><label class="f" for="lp-r${k}">Interest rate (% a year)</label><input class="inp num" id="lp-r${k}" data-lp="${esc(l.name)}" inputmode="decimal" value="${esc(r.rate || '')}" placeholder="from the loan app"></div>
        <div><label class="f" for="lp-f${k}">Foreclosure fee (%)</label><input class="inp num" id="lp-f${k}" inputmode="decimal" value="${esc(r.fee ?? '')}" placeholder="0 if none"></div></div>
        ${x ? `<div class="kv"><span>Pay now to close<br><span class="small muted">loan left today${x.feeAmt ? ` + fee ${inr(x.feeAmt)} incl. GST` : ''}</span></span><b class="num">${inr(x.principal + x.feeAmt)}</b></div>
          <div class="kv"><span>Interest you’d still pay</span><span class="num">${inr(x.interest)}</span></div>
          <div class="kv"><span><b>Saved by closing now</b></span><b class="num ${x.saved > 0 ? 'good' : 'bad'}">${inr(x.saved)}</b></div>
          <p class="small muted" style="margin:4px 0 0">Closing early is like earning ${esc(r.rate)}% guaranteed – better than most investments. Then the ${inr(l.emi)} EMI goes into your plan.</p>` : '<p class="small muted" style="margin:6px 0 0">Add the rate to see what closing early saves.</p>'}</div>`; }).join('')}
    <button class="secondary" id="lp-save">Save rates</button></section>`;
}
function bindLoanPayoff() {
  const b = document.getElementById('lp-save'); if (!b) return;
  b.onclick = async () => {
    const old = state.docs.profile, rates = Object.assign({}, (old && old.loanRates) || {});
    document.querySelectorAll('[data-lp]').forEach(inp => { const f = document.getElementById(inp.id.replace('lp-r', 'lp-f')); rates[inp.dataset.lp] = { rate: Number(inp.value) || 0, fee: Number(f && f.value) || 0 }; });
    state.docs.profile = Object.assign({}, Array.isArray(old) ? {} : old || {}, { loanRates: rates }); render();
    try { await saveDoc('profile', 'Loan rates'); toast('Saved'); } catch (e) { state.docs.profile = old; toast(e.message || 'Couldn’t reach GitHub'); render(); }
  };
}

/* ======================================================================
   Emergency fund layers: where the money sits (instant / FD-RD / liquid funds)
   ====================================================================== */
function viewEfLayers(base, target) {
  const oth = (state.docs && state.docs.others) || [], sav = oth.filter(o => o.type === 'Savings account').reduce((a, o) => a + (Number(o.value) || 0), 0);
  const fdrd = oth.filter(o => /^(FD|RD)$/.test(o.type)).reduce((a, o) => a + (Number(o.value || o.invested) || 0), 0), liq = efLiquid();
  const tot = sav + fdrd + liq; if (!tot) return '';
  const row = (l, v, want, hint) => `<div class="brow"><div class="row"><span>${l}<br><span class="small muted">${hint}</span></span><span class="num small"><b>${inr(v)}</b> · aim ${inr(want)}</span></div><div class="meter thin ${v >= want ? 'inc' : ''}"><i style="width:${want ? Math.min(100, v / want * 100).toFixed(1) : 0}%"></i></div></div>`;
  return `<section class="sec box"><div class="sec-h"><h3>Where the emergency money sits</h3><span class="small num">${inr(tot)}</span></div>
    ${row('Instant – savings account', sav, 2 * base, 'with auto-sweep if your bank has it')}
    ${row('FDs / RDs', fdrd, Math.max(0, (target / 2 - 2) * base), 'small finance banks ~7.5–8%, under ₹5 lakh per bank')}
    ${row('Liquid / money-market funds', liq, Math.max(0, target / 2 * base), 'out in 1 day, ~6.5–7%')}
    <p class="small muted" style="margin:8px 0 0">Add FDs and RDs under FD / NPS / SGB (with the maturity date – you get a reminder). Liquid funds bought under Buy / sell count automatically.</p></section>`;
}


/* ======================================================================
   Salary hike → SIP step-up suggestion
   ====================================================================== */
function salaryHike() {
  const sh = sheetList().find(s => s.name === 'Payslips'); if (!sh || sh.rows.length < 3) return null;
  const head = sh.rows[0].c, iM = head.indexOf('Month'), iN = head.indexOf('Net Pay'); if (iM < 0 || iN < 0) return null;
  const rows = sh.rows.slice(1).filter(r => r.c[iM] && num(r.c[iN]) > 0); if (rows.length < 2) return null;
  const last = rows[rows.length - 1], prev = rows[rows.length - 2], a = num(last.c[iN]), b = num(prev.c[iN]);
  if (!(a >= b * 1.03 && a <= b * 1.5)) return null;                       // a real raise, not a one-off bonus month
  const p = state.docs.profile || {}; if (p.stepupSeen === last.c[iM]) return null;
  const add = Math.max(500, Math.round((a - b) / 2 / 500) * 500);
  return { month: last.c[iM], from: b, to: a, rise: a - b, add };
}
function viewStepUp() {
  const h = salaryHike(); if (!h) return '';
  const plan = sipPlanGet(), tot = Object.values(plan).reduce((s, v) => s + (Number(v) || 0), 0) || 1;
  const split = Object.entries(plan).map(([k, v]) => [k, Math.round(h.add * (Number(v) || 0) / tot / 100) * 100]);
  return `<section class="sec box"><div class="sec-h"><h3>🎉 Salary up ${inr(h.rise)} a month</h3><span class="small muted">${esc(h.month)} payslip</span></div>
    <p class="small" style="margin:0 0 6px">${inr(h.from)} → ${inr(h.to)}. Put half of the rise – <b>${inr(h.add)} a month</b> – into your SIPs before it turns into spending:</p>
    ${split.map(([k, v]) => `<div class="kv"><span>${esc(k.replace(/ Fund| Direct| Growth/gi, ''))}</span><span class="num">+${inr(v)}</span></div>`).join('')}
    <div class="row2" style="margin-top:8px"><button class="primary" id="su-yes" style="margin:0">Add to my SIP plan</button><button class="secondary" id="su-no" style="margin:0">Not now</button></div>
    <p class="small muted" style="margin:6px 0 0">Then raise the same SIPs in Groww.</p></section>`;
}
function bindStepUp() {
  const h = salaryHike(); if (!h) return; const $ = id => document.getElementById(id);
  const save = async add => { const old = state.docs.profile, plan = Object.assign({}, sipPlanGet()), tot = Object.values(plan).reduce((s, v) => s + (Number(v) || 0), 0) || 1;
    if (add) for (const k of Object.keys(plan)) plan[k] = (Number(plan[k]) || 0) + Math.round(h.add * (Number(plan[k]) || 0) / tot / 100) * 100;
    state.docs.profile = Object.assign({}, Array.isArray(old) ? {} : old || {}, add ? { sipPlan: plan, stepupSeen: h.month } : { stepupSeen: h.month }); render();
    try { await saveDoc('profile', add ? 'SIP step-up after a raise' : 'Step-up skipped'); toast(add ? 'SIP plan raised' : 'OK'); } catch (e) { state.docs.profile = old; toast(e.message || 'Couldn’t reach GitHub'); render(); } };
  if ($('su-yes')) $('su-yes').onclick = () => save(true);
  if ($('su-no')) $('su-no').onclick = () => save(false);
}

/* ======================================================================
   Credit score (CIBIL) tracker
   ====================================================================== */
const CIBIL_LOANS = ['Fibe (EarlySalary)', 'KreditBee', 'Groww Credit', 'IDFC First loan', 'Credit Saison'];
function cibilList() { const p = state.docs.profile; return ((p && p.cibil) || []).slice().sort((a, b) => String(a.d).localeCompare(String(b.d))); }
function viewCredit() {
  const l = cibilList(), last = l[l.length - 1], p = state.docs.profile || {}, chk = p.cibilChecks || {};
  const band = s => s >= 800 ? ['Excellent', 'good'] : s >= 750 ? ['Very good – best rates at most banks', 'good'] : s >= 700 ? ['Good', 'warn'] : s >= 650 ? ['Fair', 'warn'] : ['Poor', 'bad'];
  const next = last ? (() => { const d = pDate(last.d); return new Date(d.getFullYear(), d.getMonth() + 6, d.getDate()); })() : null;
  const pts = l.slice(-12), lo = Math.min(700, ...pts.map(x => x.s)) - 10, hi = Math.max(820, ...pts.map(x => x.s)) + 5;
  const chart = pts.length >= 2 ? `<svg viewBox="0 0 300 80" width="100%" aria-label="Credit score over time"><polyline fill="none" stroke="var(--blue1)" stroke-width="2.2" points="${pts.map((x, i) => `${(i / (pts.length - 1) * 290 + 5).toFixed(1)},${(75 - (x.s - lo) / (hi - lo) * 70).toFixed(1)}`).join(' ')}"/></svg>` : '';
  return `<section class="hero"><p class="hero-k" style="margin-top:0">Credit score (CIBIL)</p><h2 class="hero-v num">${last ? last.s : '—'}</h2>
      <p class="hero-s" style="margin:0">${last ? `${esc(band(last.s)[0])} · checked ${esc(fDay(pDate(last.d)))}${l.length > 1 ? ` · ${last.s - l[l.length - 2].s >= 0 ? '+' : ''}${last.s - l[l.length - 2].s} since last time` : ''}` : 'Add your score to start tracking'}</p></section>
    <section class="sec"><div class="group"><button class="navrow" data-gotab="ccards"><span class="nt">Card use on statement days (the 10% line)<br><span class="small muted">on Credit cards</span></span><span class="chev">›</span></button></div></section>
    <section class="sec box"><div class="sec-h"><h3>Add a score</h3></div>
      <div class="row2"><div><label class="f" for="cb-s">Score</label><input class="inp num" id="cb-s" inputmode="numeric" placeholder="e.g. 770"></div><div><label class="f" for="cb-d">Date</label><input class="inp" id="cb-d" type="date" value="${isoToday()}"></div></div>
      <button class="primary" id="cb-add">Save score</button>
      ${chart}${l.length ? `<p class="small muted" style="margin:6px 0 0">${l.slice(-6).reverse().map(x => `${x.s} · ${fDay(pDate(x.d))}`).join('<br>')}</p>` : ''}
      ${next ? `<p class="small" style="margin:8px 0 0">Next free check: <b>${esc(fDay(next))}</b> (cibil.com gives one full report a year; OneScore and similar apps are free anytime). You’ll get a reminder.</p>` : ''}</section>
    <section class="sec box"><div class="sec-h"><h3>Old loans show “Closed” in the report?</h3></div>
      ${CIBIL_LOANS.map(n => `<label class="tick" style="display:flex;gap:10px;align-items:center;padding:6px 0"><input type="checkbox" data-cb-chk="${esc(n)}" ${chk[n] ? 'checked' : ''}> <span>${esc(n)}${n === 'Credit Saison' ? ' <span class="small muted">(after the last EMI, ~Mar 2027)</span>' : ''}</span></label>`).join('')}
      <p class="small muted" style="margin:6px 0 0">“Settled” or still “Active” pulls the score down. Get the lender’s closure letter (NOC) and raise a free dispute on cibil.com.</p></section>
    <section class="sec box"><div class="sec-h"><h3>Keeping it high</h3></div>
      <p class="small" style="margin:0">✓ Pay every card in full before the due date (auto-pay the minimum as a safety net)<br>✓ Use under 30% of card limits – your ₹25,000 cap is about 4%<br>✓ No new loans, cards or “check your offer” clicks before the car loan<br>✓ Keep the oldest card (Coral) open and use it a little</p></section>`;
}
function bindCredit() {
  const $ = id => document.getElementById(id), save = async (patch, msg) => { const old = state.docs.profile; state.docs.profile = Object.assign({}, Array.isArray(old) ? {} : old || {}, patch); render();
    try { await saveDoc('profile', msg); toast('Saved'); } catch (e) { state.docs.profile = old; toast(e.message || 'Couldn’t reach GitHub'); render(); } };
  if ($('cb-add')) $('cb-add').onclick = () => { const s = Number($('cb-s').value), d = $('cb-d').value || isoToday(); if (!(s >= 300 && s <= 900)) { toast('Scores are between 300 and 900'); return; }
    save({ cibil: cibilList().filter(x => x.d !== d).concat([{ d, s }]) }, `Credit score ${s}`); };
  document.querySelectorAll('[data-cb-chk]').forEach(b => b.onchange = () => { const c = Object.assign({}, (state.docs.profile || {}).cibilChecks || {}); c[b.dataset.cbChk] = b.checked; save({ cibilChecks: c }, 'Credit report checks'); });
}

/* ======================================================================
   Year-end checklist (before 31 March)
   ====================================================================== */
function viewYearEnd() {
  const fy = fyStart(), fyKey = `${fy.getFullYear()}-${String(fy.getFullYear() + 1).slice(2)}`, end = new Date(fy.getFullYear() + 1, 2, 31);
  const p = state.docs.profile || {}, done = ((p.yearEnd || {})[fyKey]) || {};
  const credits = incomeCredits(), keep = credits.reduce((a, c) => a + c.keep, 0);
  const ltg = longTermWatch().filter(x => x.gain > 0).reduce((a, x) => a + x.gain, 0);
  const ppf = allTx().filter(t => t.Type === 'Savings' && pDate(t.Date) >= fy && /PPF/i.test((t.Details || '') + ' ' + (t.Category || ''))).reduce((a, t) => a + spendAmt(t), 0);
  const items = [
    ['tax', 'Pay advance tax on extra income', `About ${inr(keep)} so far (Money in) – by 15 March on incometax.gov.in → e-Pay Tax`, 'moneyin'],
    ['ppf', 'PPF: at least ₹500 this year', ppf ? `${inr(ppf)} seen in your bank data` : 'Your ₹5,000 monthly deposits cover it – tick once you see them in SBI', 'pfedit'],
    ['ltcg', 'Take tax-free long-term gains', ltg > 0 ? `${inr(ltg)} of gains held over a year – up to ₹1.25 lakh a year is tax-free; sell and buy back to reset the cost` : 'No long-term gains yet – nothing to do', 'alerts'],
    ['loss', 'Book losses only if you have gains', 'Small stock losses aren’t worth the ₹20+ DP charge per sale unless they cut tax on real gains', 'gains'],
    ['docs', 'Keep the tax papers', 'Form 16 (June), bonus TDS, Remitly / payer receipts, advance-tax challan, AIS / Form 26AS', 'moneyin'],
    ['subs', 'Subscriptions check', 'Cancel what you didn’t use this year', 'subplan'],
    ['ef', 'Update the joint emergency account balance', 'Plan → Emergency fund', 'efund']];
  const cnt = items.filter(i => done[i[0]]).length, days = Math.ceil((end - dayOnly(new Date())) / DAY);
  return `<section class="hero"><p class="hero-k" style="margin-top:0">Year-end checklist · FY ${esc(fyKey)}</p><h2 class="hero-v">${cnt} of ${items.length} done</h2>
      <p class="hero-s" style="margin:0">${days > 0 ? `${days} days to 31 March` : 'Year closed'}</p></section>
    <section class="sec box">${items.map(([k, t, s, tab]) => `<div class="kv"><label style="display:flex;gap:10px;align-items:flex-start"><input type="checkbox" data-ye="${k}" ${done[k] ? 'checked' : ''} style="margin-top:4px"><span>${esc(t)}<br><span class="small muted">${esc(s)}</span></span></label><button class="linkbtn" data-gotab="${tab}">Open</button></div>`).join('')}</section>
    <p class="note">You’ll get a reminder on 1 March. Ticks are saved for this financial year only.</p>`;
}
function bindYearEnd() {
  document.querySelectorAll('[data-ye]').forEach(b => b.onchange = async () => {
    const fy = fyStart(), fyKey = `${fy.getFullYear()}-${String(fy.getFullYear() + 1).slice(2)}`, old = state.docs.profile, ye = Object.assign({}, (old && old.yearEnd) || {});
    ye[fyKey] = Object.assign({}, ye[fyKey] || {}, { [b.dataset.ye]: b.checked });
    state.docs.profile = Object.assign({}, Array.isArray(old) ? {} : old || {}, { yearEnd: ye }); render();
    try { await saveDoc('profile', 'Year-end checklist'); } catch (e) { state.docs.profile = old; toast(e.message || 'Couldn’t reach GitHub'); render(); }
  });
}

/* ======================================================================
   Last month at a glance (Home on the 1st–10th, and on Money plan)
   ====================================================================== */
function lastMonthSummary() {
  const d = new Date(), ym = ymKey(new Date(d.getFullYear(), d.getMonth() - 1, 1)), lim = activePlan().limits || {}, sv = Number(activePlan().savings) || 0;
  const FIXEDC = /^(Housing|Insurance|Loans\/EMI|Donation|Utilities|Subscriptions)$/;
  let fixed = 0, cards = 0, other = 0, saved = 0;
  for (const t of allTx()) { if (!String(t.Date).startsWith(ym)) continue; const a = spendAmt(t);
    if (t.Type === 'Savings' && /Investments/i.test(t.Category || '')) saved += a;
    else if (t.Type === 'Expenses' && !ASIDE_OUT.test(t.Category || '')) { if (/Credit Card/i.test(t.Category)) cards += a; else if (FIXEDC.test(t.Category)) fixed += a; else other += a; } }
  const pf = ['Housing', 'Insurance', 'Loans/EMI', 'Donation', 'Utilities', 'Subscriptions'].reduce((a, c) => a + (Number(lim[c]) || 0), 0), pc = Number(lim['Credit Card Bills']) || 0;
  const po = Object.entries(lim).filter(([c]) => !FIXEDC.test(c) && !/Credit Card/.test(c) && !ASIDE_OUT.test(c)).reduce((a, [, v]) => a + (Number(v) || 0), 0);
  return { ym, rows: [['Fixed bills', fixed, pf, false], ['Card bills', cards, pc, false], ['Other spending', other, po, false], ['Saved', saved, sv, true]] };
}
function viewLastMonth() {
  const s = lastMonthSummary();
  return `<section class="sec box"><div class="sec-h"><h3>${esc(ymLabel(s.ym))} at a glance</h3><button data-gotab="moneydate">Monthly check</button></div>
    ${s.rows.map(([l, v, p, good]) => { const ok = good ? v >= p : v <= p; return `<div class="kv"><span>${l}<br><span class="small muted">plan ${inr(p)}</span></span><b class="num ${ok ? 'good' : 'bad'}">${inr(v)} ${ok ? '✓' : good ? `· ${inr(p - v)} short` : `· ${inr(v - p)} over`}</b></div>`; }).join('')}</section>`;
}
function homeLastMonthCard() { return new Date().getDate() <= 10 ? viewLastMonth() : ''; }

/* undo: a toast with an Undo button */
function toastUndo(msg, undo) {
  const el = document.getElementById('toast'); el.innerHTML = `${esc(msg)} <button class="toast-undo">Undo</button>`; el.hidden = false; clearTimeout(toastTimer);
  el.querySelector('.toast-undo').onclick = async () => { el.hidden = true; try { await undo(); toast('Undone'); } catch (e) { toast(e.message || 'Couldn’t undo'); } render(); };
  toastTimer = setTimeout(() => { el.hidden = true; el.textContent = ''; }, 6000);
}

/* Retirement: ring + projection, quick sliders, savings today (format from the reference) */
function retireCard(x, b) {
  const r = Object.assign({}, retirePlan(x, b)); try { retirePathChart(x, b); if (isFinite(state.rtAtR)) { r.atPace = state.rtAtR; r.gap = r.corpus - r.atPace; } } catch (e) {}
  const p = Math.max(0, Math.min(1, r.atPace / (r.corpus || 1))), R = 46, C = 2 * Math.PI * R, ok = r.gap <= 0;
  return `<div class="rc"><svg viewBox="0 0 110 110" width="112" height="112" aria-label="${Math.round(p * 100)}% of goal">
      <circle cx="55" cy="55" r="${R}" fill="none" stroke="rgba(255,255,255,.18)" stroke-width="10"/>
      <circle cx="55" cy="55" r="${R}" fill="none" stroke="#e6f1ff" stroke-width="10" stroke-linecap="round" stroke-dasharray="${(C * p).toFixed(1)} ${C.toFixed(1)}" transform="rotate(-90 55 55)"/>
      <text x="55" y="55" text-anchor="middle" font-size="20" font-weight="600" fill="#fff">${Math.round(p * 100)}%</text>
      <text x="55" y="72" text-anchor="middle" font-size="10" fill="rgba(255,255,255,.75)">of goal</text></svg>
    <div><p class="hero-k" style="margin:0">Projected at age ${x.retire}</p><h2 class="hero-v num" style="font-size:30px;margin:2px 0 4px">${cr(r.atPace)}</h2>
      <p class="hero-s" style="margin:0">${ok ? 'On track' : `Need ${cr(r.corpus)}, short by ${cr(r.gap)}`}${state.rtGoals !== false ? ' · after paying your goals' : ''}</p></div></div>`;
}

/* ---------------- More: every Excel sheet ---------------- */
function sheetList() { return (state.sheets && state.sheets.sheets) || []; }
/* Coaching receipts live in receipts.html on the same site, so their saved copy is readable here */
function receiptsSummary() {
  let list = [];
  try { list = JSON.parse(localStorage.getItem('crm_receipts_v1') || '[]') || []; } catch (e) { list = []; }
  const inrOf = r => r.cur === '₹' ? Number(r.total) || 0 : Number(r.inr) || 0;
  const d = new Date(), ym = `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}`;
  const monthOf = r => r.month || String(r.date || '').slice(0, 7);
  const thisMonth = list.filter(r => monthOf(r) === ym);
  const last = list.slice().sort((x, y) => String(y.date || '').localeCompare(String(x.date || '')))[0];
  return { count: list.length, month: thisMonth.reduce((s, r) => s + inrOf(r), 0), monthCount: thisMonth.length,
    all: list.reduce((s, r) => s + inrOf(r), 0), last };
}
function viewMore() {
  const list = sheetList(), at = state.sheets && state.sheets.exportedAt ? new Date(state.sheets.exportedAt) : null;
  const rc = receiptsSummary();
  const row = (attrs, title, sub) => `<${attrs.startsWith('href') ? 'a' : 'button'} class="navrow" ${attrs}><span class="nt">${title}${sub ? `<br><span class="small muted">${sub}</span>` : ''}</span><span class="chev">›</span></${attrs.startsWith('href') ? 'a' : 'button'}>`;
  return `<section class="sec"><div class="sec-h"><h3>Coaching</h3>${rc.count ? `<span class="small">${inr(rc.month)} this month</span>` : ''}</div>
      <div class="group">
        ${row('href="receipts.html"', 'New receipt', '')}
        ${row('data-go="coaching"', 'Coaching earnings', '')}
        ${row('href="receipts.html#history"', 'Past receipts', rc.count ? `${rc.count} receipts, ${inr(rc.all)} in all${rc.last ? `. Last: ${esc(rc.last.client)}, ${fDay(pDate(rc.last.date))}` : ''}` : '')}
      </div></section>
    <section class="sec"><div class="sec-h"><h3>Plans</h3></div>
      <div class="group">
        ${row('data-go="future"', 'Retirement', '')}
        ${row('data-go="goals"', 'Goals', '')}
        ${row('data-go="sips"', 'SIPs', '')}
        ${row('data-go="bills"', 'Bills and subscriptions', '')}
        ${row('data-go="tax"', 'Tax: 80C, 80D and capital gains', '')}
        ${row('data-go="loans"', 'Loans', '')}
        ${row('data-go="cover"', 'Insurance cover check', '')}
        ${row('data-go="report"', 'Monthly report (PDF)', '')}
        ${row('data-go="moneydate"', 'Monthly check', '')}
        ${row('data-go="wrapped"', 'Money Wrapped', '')}
        ${row('data-go="shared"', 'Shared expenses', '')}
        ${row('data-go="sort"', 'Sort UPI – Other', '')}
        ${row('data-go="budget"', 'Net-pay plan', '')}
        ${lockCfg() ? row('data-locknow="1"', '🔒 Lock now', '') : ''}
        ${row('data-go="lockset"', 'Lock, look and this phone', lockCfg() ? 'Lock on' : 'Lock off – set a PIN')}
        ${row('data-go="settings"', 'Notifications and settings', pushStatus() === 'on' ? 'Notifications on' : '')}
      </div></section>
`;
}

const NUMISH = /^[-−+▲▼(]?\s?₹?\s?-?[\d,]+(\.\d+)?\)?\s?(%|×|Cr|L|mo|yrs)?$/;

const PRIMARY_HDR = /(used|now|owed|current|value|total|balance|net|amount|spent|left|corpus|worth)/i;
const isNum = t => NUMISH.test(String(t || '').trim());
const isStatus = t => /^[✓✅⚠ℹ🟡🔴]/.test(String(t || '').trim());
/* Parse a sheet into sections, then draw it in one of several views. */
function parseSheet(rows) {
  const out = [];
  let sec = null, headers = null, lastTiles = null;
  const open = title => { sec = { title, headers: null, items: [] }; out.push(sec); headers = null; lastTiles = null; };
  const add = it => { if (!sec) open(''); sec.items.push(it); };
  rows.forEach((r, ri) => {
    const c = r.c, b = new Set(r.b || []);
    const f = c.map((t, i) => t ? i : -1).filter(i => i >= 0);
    if (!f.length) return;
    const first = c[f[0]], allBold = f.every(i => b.has(i));
    if (lastTiles && lastTiles.n < 2 && (!allBold || lastTiles.n === 0) && f.every(i => lastTiles.pos.includes(i)) &&
        !f.some(i => isNum(c[i]) || /^→/.test(c[i]))) {
      f.forEach(i => lastTiles.el.tiles[lastTiles.pos.indexOf(i)].sub.push(c[i])); lastTiles.n++; return;
    }
    lastTiles = null;
    if (ri === 0 && b.has(f[0])) {
      open(first); const rest = f.slice(1).map(i => c[i]);
      if (rest.length) add({ type: 'note', t: rest.join(' ') }); return;
    }
    if (f.length === 1) {
      if (b.has(f[0]) && first.length < 70 && !isNum(first)) { open(first); return; }
      if (first.length > 30 || !b.has(f[0])) { add({ type: 'note', t: first }); return; }
    }
    const nonFirstNum = f.slice(1).filter(i => isNum(c[i])).length;
    if (allBold && f.length >= 2 && nonFirstNum === 0 && !isNum(first)) {
      if (!(sec && sec.items.length === 0 && sec.title)) open(first);
      headers = {}; f.forEach(i => { headers[i] = c[i]; }); sec.headers = headers; sec.headCols = f; return;
    }
    if (headers && isNum(first) && f.length >= 2) {
      const el = { type: 'tiles', tiles: f.map(i => ({ h: headers[i] || '', v: c[i], sub: [] })) };
      add(el); lastTiles = { el, pos: f, n: 0 }; return;
    }
    let vals = f.slice(1).map(i => ({ h: headers ? (headers[i] || '') : '', v: c[i], i }));
    if (vals.some(x => barPct(x.v) != null)) vals = vals.filter(x => x.h || !isNum(x.v));
    const nums = vals.filter(x => isNum(x.v));
    const prim = nums.find(x => /\b(used|now|owed|current|balance|spent)\b/i.test(x.h) && !/%/.test(x.h))
      || nums.find(x => PRIMARY_HDR.test(x.h) && !/%/.test(x.h)) || nums.find(x => !/%/.test(x.h)) || nums[0]
      || (f.length === 2 && !headers ? vals[0] : null);
    add({ type: 'row', label: first, bold: b.has(f[0]), prim, cells: c, cols: f,
          vals: vals.filter(x => x !== prim) });
  });
  return out.filter(s => s.items.length || s.title);
}
function barPct(t) { const m = String(t).match(/^[█░]+\s+(-?\d+)%/); return m ? Number(m[1]) : null; }
function vText(t, names) {
  const m = String(t).match(/^→\s*(.+?)(\s+for details)?$/);
  if (m && names.has(m[1].trim())) return `<button class="xl-link" data-sheet="${esc(m[1].trim())}">→ ${esc(m[1].trim())}</button>`;
  const p = barPct(t); if (p != null) return `${p}%`;
  return `<span class="${tone(t)}">${esc(t)}</span>`;
}
function subLine(vals) {
  const plain = vals.filter(x => barPct(x.v) == null && !isStatus(x.v));
  return plain.map(x => x.h ? `${esc(x.h)} <b class="num">${esc(x.v)}</b>` : `<span class="${tone(x.v)}">${esc(x.v)}</span>`).join(', ');
}
function sectionTotal(s) {
  const rows = s.items.filter(it => it.type === 'row' && it.prim && isNum(it.prim.v));
  const tot = rows.filter(r => r.bold).pop() || (rows.length === 1 ? rows[0] : null);
  return tot ? tot.prim.v : '';
}


/* Rows inside an opened section: one line per row, tap for the rest */
function viewList(secs, names) {
  return `<div class="vlist">${secs.map(s => `${s.title ? `<div class="vl-h">${esc(s.title)}</div>` : ''}${s.items.map(it => {
    if (it.type === 'note') return `<div class="vl-note ${tone(it.t)}">${vText(it.t, names)}</div>`;
    if (it.type === 'tiles') return it.tiles.map(t => `<div class="vl-row"><span class="vl-l">${esc(t.h)}</span><span class="vl-v num ${tone(t.v)}">${esc(t.v)}</span></div>`).join('');
    const p = it.vals.map(x => barPct(x.v)).find(x => x != null);
    const st = it.vals.find(x => isStatus(x.v)), sub = subLine(it.vals);
    const more = sub || st;
    return `<div class="vl-row ${it.bold ? 'b' : ''} ${more ? 'tap' : ''}"><span class="vl-l">${vText(it.label, names)}</span>
      <span class="vl-v num">${it.prim ? vText(it.prim.v, names) : ''}${p != null ? ` <span class="muted">${p}%</span>` : ''}${st ? ` <span class="${tone(st.v)}">${st.v.trim().charAt(0)}</span>` : ''}${more ? '<span class="chev2">›</span>' : ''}</span>
      ${more ? `<div class="vl-more">${sub}${st ? `<div class="${tone(st.v)}">${esc(st.v)}</div>` : ''}</div>` : ''}</div>`;
  }).join('')}`).join('')}</div>`;
}


/* Collapsible sections: titles + totals, tap to open (opened ones use the compact list) */
function viewFold(secs, names, sheet) {
  const openSet = state.fold[sheet] || (state.fold[sheet] = new Set());
  const allOpen = secs.every((s, k) => openSet.has(k));
  return `<div class="row small" style="justify-content:flex-end;margin:-4px 2px 6px"><button class="link-btn"  data-foldall="${allOpen ? 0 : 1}">${allOpen ? 'Close all' : 'Open all'}</button></div><div class="vlist">${secs.map((s, k) => {
    const isOpen = openSet.has(k), tot = sectionTotal(s);
    return `<div class="fold ${isOpen ? 'open' : ''}"><button class="fold-h" data-fold="${k}"><span class="fold-c">${isOpen ? '▾' : '▸'}</span><span class="vl-l">${esc(s.title || 'Section')}</span><span class="vl-v num">${esc(tot)}</span></button>
      ${isOpen ? viewList([{ ...s, title: '' }], names).replace('<div class="vlist">', '<div>') : ''}</div>`;
  }).join('')}</div>`;
}

/* Dense tiles: every main figure as a small tile, 3 per row */
function viewTiles(secs, names) {
  return secs.map(s => {
    const tiles = [];
    s.items.forEach(it => {
      if (it.type === 'tiles') it.tiles.forEach(t => tiles.push({ h: t.h, v: t.v, sub: [] }));
      if (it.type === 'row' && it.prim) tiles.push({ h: it.label, v: it.prim.v, sub: [], bold: it.bold });
    });
    const texts = s.items.filter(it => it.type === 'row' && !it.prim);
    if (!tiles.length && !texts.length) return '';
    return `<div class="vl-h">${esc(s.title || '')}</div>
      ${tiles.length ? `<div class="grid3 dtiles">${tiles.map(t => `<div class="stat ${t.bold ? 'tb' : ''}"><div class="l">${esc(t.h)}</div><div class="v num ${tone(t.v)} ${String(t.v).startsWith('-') ? 'bad' : ''}">${esc(t.v)}</div></div>`).join('')}</div>` : ''}
      ${texts.map(it => `<div class="vl-row"><span class="vl-l">${vText(it.label, names)}</span><span class="vl-v small muted">${subLine(it.vals)}</span></div>`).join('')}`;
  }).join('');
}

const SHEET_VIEWS = { fold: ['Sections', viewFold], tiles: ['Tiles', viewTiles] };
function sheetBody(sh, rows, names) {
  const secs = parseSheet(rows);
  if (!secs.length) return '<div class="empty">Nothing matches.</div>';
  const v = SHEET_VIEWS[state.sheetMode] || SHEET_VIEWS.fold;
  return v[1](secs, names, sh.name) + `<p class="small muted" style="text-align:center;margin-top:12px">Read-only – change things in Excel.</p>`;
}

function bindSheets() {
  document.querySelectorAll('[data-chl]').forEach(b => b.onclick = () => { state.choice[state.sheet] = { label: b.dataset.chl, v: b.dataset.chv }; render(); });
  document.querySelectorAll('#sheet-mode button').forEach(b => b.onclick = () => { state.sheetMode = b.dataset.m; LS.set('sheetMode2', state.sheetMode); render(); });
  document.querySelectorAll('[data-fold]').forEach(b => b.onclick = () => { const s = state.fold[state.sheet], k = Number(b.dataset.fold); s.has(k) ? s.delete(k) : s.add(k); render(); });
  document.querySelectorAll('[data-foldall]').forEach(b => b.onclick = () => { const n = document.querySelectorAll('[data-fold]').length;
    state.fold[state.sheet] = new Set(b.dataset.foldall === '1' ? [...Array(n).keys()] : []); render(); });
  document.querySelectorAll('.vl-row.tap').forEach(el => el.onclick = e => { if (!e.target.closest('button')) el.classList.toggle('open'); });
  document.querySelectorAll('[data-sheet]').forEach(b => b.onclick = () => { state.sheet = b.dataset.sheet; state.sheetQ = ''; state.tab = 'sheet'; window.scrollTo(0, 0); render(); });
  document.querySelectorAll('[data-go]').forEach(b => b.onclick = () => { state.tab = b.dataset.go; window.scrollTo(0, 0); render(); });
  const q = document.getElementById('sheet-q');
  if (q) q.addEventListener('input', () => { state.sheetQ = q.value; const pos = q.selectionStart; render(); const nq = document.getElementById('sheet-q'); nq.focus(); nq.setSelectionRange(pos, pos); });
}

/* ---------------- add entry ---------------- */
function catsFor(type) {
  return tbl('AppLists').map(r => r[type]).filter(c => c && !/^Enter /i.test(c));
}
function newAdd() { return { type: 'Expenses', amount: '', category: '', date: isoToday(), paidWith: 'Cash', note: '' }; }
function viewAdd() {
  const a = state.add || (state.add = newAdd());
  const cats = catsFor(a.type);
  if (!cats.includes(a.category)) a.category = a.type === 'Expenses' && cats.includes('Cash') ? 'Cash' : (cats[0] || '');
  const qp = a.editId ? [] : quickPicks();
  return `${qp.length ? `<div class="chips" id="add-quick" style="padding-top:0">${qp.map((e, i) => `<button class="chip" data-q="${i}">${esc((e.note || e.category).slice(0, 22))} ${inr(e.amount)}</button>`).join('')}</div>` : ''}
    ${a.editId ? '<p class="small warn" style="margin:0 0 8px">Editing an entry that’s waiting for Excel</p>' : `<details class="sms"><summary>Paste a bank SMS or UPI message</summary>
      <textarea class="inp" id="add-sms" rows="3" placeholder="e.g. Rs.250.00 debited from A/c XX1234 on 17-11-26 to VPA swiggy@icici…"></textarea>
      <button class="secondary" id="add-sms-go">Fill in from message</button></details>`}<section class="card">
    ${voiceSupported() && !a.editId ? '<button class="secondary voice" id="add-voice">🎤 Say it</button><p class="small muted" style="margin:6px 0 10px;text-align:center">e.g. “spent 250 on vegetables cash”</p>' : ''}
    <div class="seg seg5" id="add-type">${['Expenses', 'Income', 'Savings', 'Transfer'].map(t => `<button data-t="${t}" class="${a.type === t ? 'on' : ''}">${t === 'Expenses' ? 'Spent' : t}</button>`).join('')}<button data-t="Trade">Buy / sell</button></div>
    <label class="f" for="add-amt">Amount (₹)</label>
    <input class="inp amount num" id="add-amt" inputmode="decimal" placeholder="0" value="${esc(a.amount)}" autocomplete="off">
    <label class="f" for="add-cat">Category</label>
    <select class="inp" id="add-cat">${cats.map(c => `<option ${c === a.category ? 'selected' : ''}>${esc(c)}</option>`).join('')}</select>
    <label class="f" for="add-date">Date</label>
    <input class="inp" id="add-date" type="date" value="${esc(a.date)}" max="${isoToday()}">
    <label class="f">Paid with</label>
    <div class="pay" id="add-pay">${['Cash', 'UPI', 'Card', 'Other'].map(p => `<button class="chip ${a.paidWith === p ? 'on' : ''}" data-p="${p}">${p}</button>`).join('')}</div>
    <label class="f" for="add-note">Note</label>
    <input class="inp" id="add-note" maxlength="80" placeholder="e.g. Vegetables at market" value="${esc(a.note)}">
    ${(() => { if (a.paidWith !== 'Card' || !a.category) return ''; const c = (state.docs.cards || []).find(x => String(x.cat || '').toLowerCase().split(/[,/]/).some(w => w.trim() && a.category.toLowerCase().includes(w.trim()))); return c ? `<p class="small good" style="margin:8px 0 0">💳 Best card for ${esc(a.category)}: <b>${esc(c.name)}</b>${c.offer ? ' – ' + esc(c.offer) : ''}</p>` : ''; })()}
    <button class="primary" id="add-save">${a.editId ? 'Save changes' : 'Save entry'}</button>
    ${a.editId ? '<button class="secondary" id="add-cancel">Cancel</button>' : ''}
    <p class="note">Use this for cash, or anything that won’t show up in a bank statement. Bank transactions arrive through your Excel sync, so adding them here too would count them twice.</p>
    <p class="note">Your entry waits on GitHub until Excel next opens or saves. Then it goes into Tracking as a “Manual entry” row, and totals update after the next send.</p>
  </section>`;
}
function bindAdd() {
  const a = state.add;
  const sync1 = () => { a.amount = document.getElementById('add-amt').value; a.category = document.getElementById('add-cat').value;
    a.date = document.getElementById('add-date').value; a.note = document.getElementById('add-note').value; };
  document.querySelectorAll('#add-type button').forEach(b => b.onclick = () => { sync1(); if (b.dataset.t === 'Trade') { if (!state.trade || state.trade.editId || state.trade.replaceRow) state.trade = newTrade(); state.tradeFromAdd = true; state.tab = 'trade'; window.scrollTo(0, 0); render(); return; } a.type = b.dataset.t; a.category = ''; render(); });
  document.querySelectorAll('#add-pay .chip').forEach(b => b.onclick = () => { sync1(); a.paidWith = b.dataset.p; render(); });
  const qp = quickPicks();
  document.querySelectorAll('#add-quick .chip').forEach(b => b.onclick = () => { const e = qp[Number(b.dataset.q)]; Object.assign(a, { type: e.type, category: e.category, amount: String(e.amount), note: e.note || '', paidWith: e.paidWith || 'Cash', date: isoToday() }); render(); });
  document.getElementById('add-cat').onchange = () => { sync1(); if (a.paidWith === 'Card' && (state.docs.cards || []).length) render(); };   // show the best card
  const vb = document.getElementById('add-voice'); if (vb) vb.onclick = () => { sync1(); startVoice(); };
  const sg = document.getElementById('add-sms-go'); if (sg) sg.onclick = () => { sync1(); if (applySms(document.getElementById('add-sms').value)) render(); };
  const ac = document.getElementById('add-cancel'); if (ac) ac.onclick = () => { state.add = newAdd(); state.tab = 'tx'; render(); };
  document.getElementById('add-save').onclick = async () => {
    sync1();
    const amt = Number(String(a.amount).replace(/[,₹\s]/g, ''));
    if (!(amt > 0)) { toast('Enter an amount'); document.getElementById('add-amt').focus(); return; }
    if (!a.category) { toast('Pick a category'); return; }
    if (!/^\d{4}-\d{2}-\d{2}$/.test(a.date)) { toast('Pick a date'); return; }
    const now = new Date(), stamp = now.toISOString().replace(/[-:]/g, '').slice(0, 15);
    const entry = { id: a.editId || `${stamp}-${Math.random().toString(36).slice(2, 7)}`, date: a.date, type: a.type, category: a.category,
      amount: Math.round(amt * 100) / 100, paidWith: a.paidWith, note: a.note.trim().slice(0, 80), createdAt: a.createdAt || now.toISOString(), ...(a.editId ? { editedAt: now.toISOString() } : {}) };
    if (a.editId) {
      try {
        await GH.putJson(`inbox/${entry.id}.json`, entry, `Phone entry edited ${entry.id}`);
        const sha = await GH.sha(`inbox/${entry.id}.json`);
        state.pending = state.pending.map(p => p.id === entry.id ? { id: entry.id, sha, entry } : p); LS.set('pending', state.pending);
        toast('Changes saved');
      } catch (e) { toast(e.message || 'Couldn’t reach GitHub – try again'); return; }
      state.add = newAdd(); state.tab = 'tx'; render(); return;
    }
    const btn = document.getElementById('add-save'); btn.disabled = true; btn.textContent = 'Saving…';
    try {
      const sha = await GH.putEntry(entry);
      state.pending.unshift({ id: entry.id, sha, entry }); LS.set('pending', state.pending);
      toastUndo(`Saved ${inr(entry.amount)}`, async () => { const p = state.pending.find(x => x.id === entry.id); if (p) await GH.deleteEntry(p.id, p.sha); state.pending = state.pending.filter(x => x.id !== entry.id); LS.set('pending', state.pending); });
    } catch (e) {
      state.outbox.push(entry); LS.set('outbox', state.outbox);
      toast(e instanceof AppError && !/offline/i.test(e.message) && navigator.onLine !== false ? e.message + ' Kept on this phone.' : 'Saved on this phone · uploads when you’re online');
    }
    state.add = newAdd(); state.tab = 'tx'; state.tx = { q: '', type: 'All', year: 'All', month: 'All', cat: 'All', limit: 100 }; render();
  };
}

/* ---------------- settings ---------------- */
function viewSettings() {
  const c = state.cfg || (state.pendingFamily ? { ...state.pendingFamily, token: '', branch: 'main' } : { owner: '', repo: 'mymoney-data', token: '', branch: 'main' });
  return `${state.cfg ? viewNotif() : ''}<section class="card">
    <h2>${state.cfg ? 'GitHub link' : state.pendingFamily ? 'Family view – view only' : 'Connect to your data'}</h2>
    ${state.pendingFamily && !state.cfg ? '<p class="small" style="margin:0 0 6px">Paste the read-only token you were given. This phone will only be able to look, not change anything.</p>' : ''}
    <p class="small muted" style="margin:0 0 4px">Same details you put in the AppLink macro. The token is kept only on this phone.</p>
    <label class="f" for="s-owner">GitHub username</label><input class="inp" id="s-owner" autocapitalize="off" autocorrect="off" spellcheck="false" value="${esc(c.owner)}">
    <label class="f" for="s-repo">Private data repo</label><input class="inp" id="s-repo" autocapitalize="off" autocorrect="off" spellcheck="false" value="${esc(c.repo)}">
    <label class="f" for="s-token">Token</label><input class="inp" id="s-token" type="password" autocomplete="off" placeholder="github_pat_…" value="${esc(c.token)}">
    <label class="f" for="s-branch">Branch</label><input class="inp" id="s-branch" autocapitalize="off" value="${esc(c.branch || 'main')}">
    <button class="primary" id="s-save">Save & load data</button>
    <p class="small" id="s-msg" style="margin:10px 0 0"></p>
    ${state.cfg ? `<button class="secondary" id="s-back">Back</button><button class="secondary" id="s-forget" style="color:var(--bad)">Forget this phone</button>` : ''}
  </section>
`;
}
/* ---------------- phone notifications ---------------- */
const b64url = bytes => btoa(String.fromCharCode.apply(null, bytes)).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
const fromB64url = s => Uint8Array.from(atob(s.replace(/-/g, '+').replace(/_/g, '/') + '==='.slice((s.length + 3) % 4)), ch => ch.charCodeAt(0));
const isIOS = () => /iPhone|iPad|iPod/i.test(navigator.userAgent);
const standalone = () => window.navigator.standalone === true || (window.matchMedia && matchMedia('(display-mode: standalone)').matches);
function pushStatus() {
  if (!('serviceWorker' in navigator) || !('PushManager' in window) || !('Notification' in window))
    return isIOS() && !standalone() ? 'homescreen' : 'unsupported';
  if (isIOS() && !standalone()) return 'homescreen';
  if (Notification.permission === 'denied') return 'blocked';
  if (LS.get('pushId', null) && Notification.permission === 'granted') return 'on';
  return 'off';
}
function deviceName() { const u = navigator.userAgent; return /iPhone/.test(u) ? 'iPhone' : /iPad/.test(u) ? 'iPad' : /Android/.test(u) ? 'Android phone' : 'Browser'; }
function viewNotif() {
  const st = pushStatus();
  const body = {
    on: `<p class="small good" style="margin:0 0 4px">✓ On for this ${esc(deviceName())}</p>
         <p class="small muted" style="margin:0">Checked every morning at 8:30 and when Excel sends new figures. You’re told about new alerts, ⚠ warnings still open after a week, and a summary when a month ends.</p>
         <button class="secondary" id="n-test">Send a test notification</button><button class="secondary" id="n-off">Turn off on this phone</button>`,
    off: `<p class="small muted" style="margin:0">Get alerts on this phone for premiums due, spending over budget, out-of-date data, FDs maturing and a monthly summary.</p>
         <button class="primary" id="n-on">Turn on notifications</button>`,
    blocked: `<p class="small warn" style="margin:0">Notifications are blocked for this app. Allow them in your phone’s settings (Settings → Notifications → MyMoney, or the site settings in Chrome), then come back here.</p>`,
    homescreen: `<p class="small warn" style="margin:0">On iPhone, notifications only work when MyMoney is opened from the Home Screen. In Safari tap Share → Add to Home Screen, open MyMoney from there, then come back to ⚙.</p>`,
    unsupported: `<p class="small muted" style="margin:0">This browser can’t receive notifications. Use Chrome on Android, or Safari on iPhone (iOS 16.4 or later) with MyMoney added to the Home Screen.</p>`,
  }[st];
  return `<section class="card"><h2>Phone notifications</h2>${body}<p class="small" id="n-msg" style="margin:10px 0 0"></p><p class="small warn" id="n-wf" style="margin:6px 0 0" hidden></p></section>`;
}
async function ensureVapid() {
  const r = await GH.call('GET', 'push/vapid.json', { raw: true });
  if (r.ok) return r.json();
  if (r.status !== 404) throw httpError(r.status);
  // first phone: create the signing keys for notifications and keep them in the private data repo
  const kp = await crypto.subtle.generateKey({ name: 'ECDSA', namedCurve: 'P-256' }, true, ['sign', 'verify']);
  const pub = new Uint8Array(await crypto.subtle.exportKey('raw', kp.publicKey));
  const jwk = await crypto.subtle.exportKey('jwk', kp.privateKey);
  const v = { publicKey: b64url(pub), privateKey: jwk.d, appUrl: location.origin + location.pathname.replace(/index\.html$/, ''), createdAt: new Date().toISOString() };
  await GH.putJson('push/vapid.json', v, 'Notification keys');
  return v;
}
async function pushOn() {
  const perm = await Notification.requestPermission();
  if (perm !== 'granted') throw new AppError('Notifications weren’t allowed. Tap Turn on again and choose Allow.');
  const reg = await navigator.serviceWorker.ready;
  const v = await ensureVapid();
  let sub = await reg.pushManager.getSubscription();
  if (sub && sub.options && sub.options.applicationServerKey &&
      b64url(new Uint8Array(sub.options.applicationServerKey)) !== v.publicKey) { await sub.unsubscribe(); sub = null; }
  if (!sub) sub = await reg.pushManager.subscribe({ userVisibleOnly: true, applicationServerKey: fromB64url(v.publicKey) });
  const id = LS.get('pushId', null) || ('phone-' + Date.now().toString(36) + Math.random().toString(36).slice(2, 6));
  await GH.putJson(`push/subs/${id}.json`, { device: deviceName(), subscription: sub.toJSON(), createdAt: new Date().toISOString() }, 'Phone notifications on');
  LS.set('pushId', id);
}
async function pushOff() {
  const id = LS.get('pushId', null);
  try { const reg = await navigator.serviceWorker.ready; const sub = await reg.pushManager.getSubscription(); if (sub) await sub.unsubscribe(); } catch (e) {}
  if (id) await GH.remove(`push/subs/${id}.json`, 'Phone notifications off');
  LS.del('pushId');
}
function bindNotif() {
  const msg = document.getElementById('n-msg'); if (!msg) return;
  const busy = (b, t) => { b.disabled = true; b.textContent = t; };
  const fail = e => { render(); const m = document.getElementById('n-msg'); if (m) { m.className = 'small bad'; m.textContent = (e && e.message) || 'Something went wrong – try again.'; } };
  const on = document.getElementById('n-on');
  if (on) on.onclick = async () => { busy(on, 'Turning on…'); try { await pushOn(); render(); const m = document.getElementById('n-msg');
    m.className = 'small good'; m.textContent = 'Done. A “notifications are on” message should arrive within a few minutes.'; } catch (e) { fail(e); } };
  const test = document.getElementById('n-test');
  if (test) test.onclick = async () => { busy(test, 'Sending…'); try { await GH.putJson('push/test-request.json', { at: new Date().toISOString(), from: LS.get('pushId', '') }, 'Test notification');
    test.textContent = 'Test requested ✓'; msg.className = 'small muted'; msg.textContent = 'It should arrive within 1–3 minutes (GitHub has to start the checker).'; } catch (e) { fail(e); } };
  const off = document.getElementById('n-off');
  if (off) off.onclick = async () => { busy(off, 'Turning off…'); try { await pushOff(); render(); toast('Notifications off on this phone'); } catch (e) { fail(e); } };
  const wf = document.getElementById('n-wf');
  if (wf && pushStatus() === 'on') GH.exists('.github/workflows/notify.yml').then(ok => {
    if (!ok && wf.isConnected) { wf.hidden = false; wf.textContent = '⚠ The notification checker isn’t in your data repo yet. Upload notify.yml to mymoney-data/.github/workflows/ (see the update notes) – until then nothing is sent.'; }
  }).catch(() => {});
}
function bindSettings() {
  bindNotif();
  const msg = document.getElementById('s-msg');
  document.getElementById('s-save').onclick = async () => {
    const cfg = { owner: document.getElementById('s-owner').value.trim(), repo: document.getElementById('s-repo').value.trim(),
      token: document.getElementById('s-token').value.trim(), branch: document.getElementById('s-branch').value.trim() || 'main',
      ...((state.cfg && state.cfg.viewOnly) || (!state.cfg && state.pendingFamily) ? { viewOnly: true } : {}) };
    if (!cfg.owner || !cfg.repo || !cfg.token) { msg.className = 'small bad'; msg.textContent = 'Fill in username, repo and token.'; return; }
    const prev = state.cfg; state.cfg = cfg; msg.className = 'small muted'; msg.textContent = 'Checking…';
    try {
      const repo = await GH.testRepo();
      if (!repo.private) { msg.className = 'small bad'; msg.textContent = 'That repo is PUBLIC – anyone could read your figures. Make it private on GitHub first.'; state.cfg = prev; return; }
      LS.set('cfg', cfg); state.pendingFamily = null; state.tab = 'home'; state.lastError = null; render(); sync({ toast: true });
    } catch (e) { state.cfg = prev; msg.className = 'small bad'; msg.textContent = e.message || 'Couldn’t reach GitHub.'; }
  };
  const back = document.getElementById('s-back'); if (back) back.onclick = () => { state.tab = 'home'; render(); };
  const forget = document.getElementById('s-forget');
  if (forget) forget.onclick = () => { if (!confirmInline(forget)) { forget.textContent = 'Tap again to forget this phone'; return; }
    ['cfg', 'data', 'fetchedAt', 'pending', 'outbox', 'sheets', 'plan', 'pushId'].forEach(LS.del); location.reload(); };
}

/* ---------------- shell ---------------- */
let toastTimer;
function toast(t) { const el = document.getElementById('toast'); el.textContent = t; el.hidden = false; clearTimeout(toastTimer); toastTimer = setTimeout(() => el.hidden = true, 3200); }
document.querySelectorAll('.tab').forEach(b => b.onclick = () => { state.tab = b.dataset.tab; window.scrollTo(0, 0); render(); });
document.getElementById('btn-sync').onclick = () => sync({ toast: true });
document.getElementById('btn-search').onclick = () => {          // search from any screen: the same box as on Home
  state.searchOpen = !state.searchOpen; window.scrollTo(0, 0); render();
  const q = document.getElementById('hs-q'); if (q && state.searchOpen) q.focus();
};
{ const hb = document.getElementById('btn-help'); if (hb) hb.onclick = () => { state.helpOpen = !state.helpOpen; window.scrollTo(0, 0); render(); }; }
document.getElementById('btn-back').onclick = goBack;
document.getElementById('btn-settings').onclick = () => { state.tab = 'more'; window.scrollTo(0, 0); render(); };
window.addEventListener('online', () => sync());
setInterval(() => { if (state.outbox.length && navigator.onLine !== false && state.cfg) flushOutbox().then(() => render(), () => {}); }, 60000);   // offline entries: keep trying
document.addEventListener('visibilitychange', () => {
  if (document.visibilityState === 'hidden') { if (!state.locked) LS.set('lastActive', Date.now()); return; }
  if (lockCfg() && !state.locked && Date.now() - (LS.get('lastActive', 0) || 0) > lockAfter()) showLock();
  if (document.visibilityState === 'visible' && state.cfg && (!state.fetchedAt || Date.now() - new Date(state.fetchedAt) > 5 * 60e3)) sync();
});
if ('serviceWorker' in navigator && (location.protocol === 'https:' || /^(localhost|127\.0\.0\.1)$/.test(location.hostname))) {
  const hadSw = !!navigator.serviceWorker.controller;
  navigator.serviceWorker.register('sw.js', { updateViaCache: 'none' }).then(r => r.update()).catch(() => {});
  navigator.serviceWorker.addEventListener('controllerchange', () => { if (hadSw && !window.__mmReloaded) { window.__mmReloaded = true; location.reload(); } });   // new version: show it at once
}

/* ======================================================================
   Next-month cushion: this month's salary (paid at month end) is next month's money
   ====================================================================== */
function cushion() {
  const ym = budgetYm(), [y, m] = ym.split('-').map(Number), p = activePlan(), planned = planTotal(p) + (Number(p.savings) || 0);
  const own = bankAccounts().filter(a => !a.manual), have = own.reduce((a, x) => a + x.bal, 0);
  const spent = budgetSpent(ym), saved = allTx().filter(t => t.Type === 'Savings' && String(t.Date).startsWith(ym) && !/^PF/i.test(t.Category || '')).reduce((a, t) => a + spendAmt(t), 0);
  const still = Math.max(0, planned - spent - saved), landed = !!payslipRow(`${MON[m - 1]} ${y}`), nx = new Date(y, m, 1);
  const net = netPay(`${nx.getFullYear()}-${String(nx.getMonth() + 1).padStart(2, '0')}`), sal = landed || !isFinite(net) ? 0 : net;
  const ready = have - still + sal;
  return { ym, m, nx, planned, have, spent, saved, still, landed, sal, ready, short: Math.max(0, planned - ready), own };
}
function viewCushion(home) {
  if (!state.data) return ''; const c = cushion(); if (!c.planned || !c.own.length) return '';
  const ok = c.ready >= c.planned, nm = MONF[c.nx.getMonth()], cm = MONF[c.m - 1];
  if (home && ok && new Date().getDate() < 20) return '';                  // on Home: only when it needs attention, or in the last 10 days
  const pct = Math.max(0, Math.min(100, c.ready / c.planned * 100));
  return `<section class="sec box"><div class="sec-h"><h3>🛟 Is ${esc(nm)} paid for?</h3><span class="small ${ok ? 'good' : 'warn'}">${ok ? 'yes ✓' : 'short ' + inr(c.short)}</span></div>
    <div class="kv"><span>In your bank accounts now<br><span class="small muted">not counting the joint emergency account</span></span><b class="num">${inr(c.have)}</b></div>
    <div class="kv"><span>Still to pay in ${esc(cm)}<br><span class="small muted">plan ${inr(c.planned)} − spent ${inr(c.spent)} − saved ${inr(c.saved)}</span></span><b class="num">−${inr(c.still)}</b></div>
    ${c.sal ? `<div class="kv"><span>${esc(MON[c.m - 1])} salary<br><span class="small muted">expected at the end of ${esc(cm)}</span></span><b class="num good">+${inr(c.sal)}</b></div>` : ''}
    <div class="kv"><span><b>Ready for ${esc(nm)}</b><br><span class="small muted">${esc(nm)}'s plan needs ${inr(c.planned)}</span></span><b class="num ${ok ? 'good' : 'warn'}">${inr(c.ready)}</b></div>
    <div class="meter thin ${ok ? 'inc' : ''}"><i style="width:${pct.toFixed(1)}%"></i></div>
    <p class="small muted" style="margin:8px 0 0">${ok ? `${esc(nm)} is covered before it starts. Leave the ${esc(MON[c.m - 1])} salary alone until the 1st.` : `Short by ${inr(c.short)}. Put part of the next project bonus or class money here, or lower ${esc(nm)}'s card limit, so each salary pays for the month after it.`}</p></section>`;
}

/* ======================================================================
   Extra money splitter: share of the saved part that goes to the emergency fund (rest is invested)
   ====================================================================== */
function efFull() { const P = efPlanGet(), base = num(P.base) || 0; if (!base) return false; const w = worthNow(); return w.banks.reduce((a, x) => a + x.bal, 0) + efLiquid() >= efMonths() * base; }
function efShare() { const p = state.docs.profile || {}; if (efFull()) return 0; return p.extraEf != null ? Number(p.extraEf) : 70; }
function viewSplitSetting() {
  const p = state.docs.profile || {}, v = p.extraEf != null ? Number(p.extraEf) : 70, full = efFull();
  return `<section class="sec box"><div class="sec-h"><h3>Where the saved part goes</h3></div>
    <div class="seg" id="sp-ef">${[[100, 'All to emergency'], [70, '70% emergency'], [50, '50 / 50'], [0, 'All invested']].map(([x, l]) => `<button data-v="${x}" class="${v === x ? 'on' : ''}">${l}</button>`).join('')}</div>
    <p class="small muted" style="margin:8px 0 0">${full ? 'Your emergency fund has reached its target, so everything saved is invested.' : 'The rest is invested as a lump sum. Once the emergency fund reaches its target, everything is invested.'} Project bonus: 80% saved; class money: 50% (edit in Rules).</p></section>`;
}
function bindSplit() {
  document.querySelectorAll('#sp-ef button').forEach(b => b.onclick = async () => {
    const old = state.docs.profile; state.docs.profile = Object.assign({}, Array.isArray(old) ? {} : old || {}, { extraEf: Number(b.dataset.v) }); render();
    try { await saveDoc('profile', 'Money in: split'); toast('Saved'); } catch (e) { state.docs.profile = old; toast(e.message || 'Couldn’t reach GitHub'); render(); } });
}

/* ======================================================================
   Card limit use for the credit score: keep each card under 10% of its limit on the statement day
   ====================================================================== */
function stmtNext(day) {
  const t = dayOnly(new Date()), mk = (y, m) => new Date(y, m, Math.min(day, new Date(y, m + 1, 0).getDate()));
  let d = mk(t.getFullYear(), t.getMonth()); if (d < t) d = mk(t.getFullYear(), t.getMonth() + 1); return d;
}
function viewCardScore(list, compact) {
  const cs = (list || []).filter(c => Number(c.limit) > 0); if (!cs.length) return '';
  const rows = cs.map(c => { const l = Number(c.limit), cap = Math.round(l * 0.1 / 500) * 500, o = Number(c.outstanding) || 0, b = Number(c.budget) || 0;
    const use = o ? o / l : b / l, sd = Number(c.stmt) ? stmtNext(Number(c.stmt)) : null, days = sd ? Math.round((sd - dayOnly(new Date())) / DAY) : null;
    const pay = sd ? new Date(sd.getFullYear(), sd.getMonth(), sd.getDate() - 2) : null;
    return `<div class="kv"><span>${esc(c.name)}<br><span class="small muted">keep under ${inr(cap)} on the statement day${sd ? ` · next ${esc(fDay(sd))}${days <= 5 ? ` – pay down by ${esc(fDay(pay))}` : ''}` : ' · <span class="warn">add the statement day</span>'}</span></span>
      <span class="num small ${use > .3 ? 'bad' : use > .1 ? 'warn' : 'good'}"><b>${Math.round(use * 100)}%</b><br>${o ? 'owed now' : 'if you spend the limit'}</span></div>`; }).join('');
  const lim = cs.reduce((a, c) => a + Number(c.limit), 0), tot = cs.reduce((a, c) => a + (Number(c.outstanding) || Number(c.budget) || 0), 0);
  return `<section class="sec box"><div class="sec-h"><h3>Statement days and the 10% line</h3><span class="small num">${Math.round(tot / lim * 100)}% of ${inr(lim)}</span></div>
    ${rows}
    <p class="small muted" style="margin:8px 0 0">The bank reports the balance on the <b>statement day</b>, not the due date. Under 10% per card and overall is best for the score; over 30% pulls it down. ${compact ? '' : 'Pay part of a card a couple of days before its statement if it’s above the line – you’ll get a reminder.'}</p></section>`;
}

/* ======================================================================
   Salary to date: take-home by year, how much of it you kept, 6-month average spend
   ====================================================================== */
function payslipYears() {
  const sh = sheetList().find(x => x.name === 'Payslips'); if (!sh || sh.rows.length < 2) return [];
  const h = sh.rows[0].c, col = k => h.indexOf(k), by = {};
  for (const r of sh.rows.slice(1)) { const fy = String(r.c[col('Financial Year')] || '').trim(); if (!fy) continue;
    const g = k => col(k) < 0 ? 0 : num(r.c[col(k)]) || 0, y = by[fy] || (by[fy] = { fy, n: 0, gross: 0, net: 0, pf: 0, tax: 0, bonus: 0, emp: '' });
    y.n++; y.gross += g('Gross Earnings'); y.net += g('Net Pay'); y.pf += g('PF (Employee)') + g('PF (Employer)'); y.tax += g('Income Tax'); y.bonus += g('Performance Incentive'); y.emp = String(r.c[col('Employer')] || y.emp); }
  return Object.values(by).sort((a, b) => a.fy.localeCompare(b.fy));
}
function avgSpend6() {
  const now = new Date(), months = [1, 2, 3, 4, 5, 6].map(k => ymKey(new Date(now.getFullYear(), now.getMonth() - k, 1))), by = {};
  for (const t of allTx()) { if (t.Type !== 'Expenses') continue; const ym = String(t.Date).slice(0, 7); if (!months.includes(ym)) continue; by[t.Category || 'Other'] = (by[t.Category || 'Other'] || 0) + spendAmt(t); }
  return { months, rows: Object.entries(by).map(([c, v]) => [c, v / 6]).sort((a, b) => b[1] - a[1]) };
}
function viewEarned() {
  const ys = payslipYears(); if (!ys.length) return '<div class="empty">No payslips yet – sync Excel.</div>';
  const T = ys.reduce((a, y) => ({ n: a.n + y.n, net: a.net + y.net, gross: a.gross + y.gross, pf: a.pf + y.pf, tax: a.tax + y.tax }), { n: 0, net: 0, gross: 0, pf: 0, tax: 0 });
  const w = worthNow(), hs = invHoldings().filter(h => h.units > 1e-6), invAmt = hs.reduce((a, h) => a + (Number(h.invested) || 0), 0);
  const ppf = Number(((inv() || {}).ppf || {}).balance) || 0, licC = sheetRowCells('LIC', 'Paid so far'), lic = licC ? num(licC[1]) || 0 : 0;
  const own = bankAccounts().filter(a => !a.manual).reduce((a, x) => a + x.bal, 0), joint = bankAccounts().filter(a => a.manual).reduce((a, x) => a + x.bal, 0);
  const loans = allLoans().filter(l => !l.cleared).reduce((a, l) => a + (Number(l.owed) || 0), 0), kept = invAmt + ppf + lic + own + joint - loans, keptOwn = kept - joint;
  const max = Math.max(...ys.map(y => y.net)), sp = avgSpend6(), spT = sp.rows.reduce((a, r) => a + r[1], 0);
  return `<section class="hero"><p class="hero-k" style="margin-top:0">Take-home from salary so far</p><h2 class="hero-v num">${inr(T.net)}</h2>
      <p class="hero-s" style="margin:0">${T.n} payslips · gross ${inr(T.gross)} · PF ${inr(T.pf)} · tax cut ${inr(T.tax)}</p></section>
    <section class="sec box"><div class="sec-h"><h3>By financial year</h3></div>
      ${ys.map(y => `<div class="brow"><div class="row"><span>${esc(y.fy)}<br><span class="small muted">${y.n} payslips · ${esc(y.emp)}${y.bonus ? ` · incl. ${inr(y.bonus)} incentive` : ''}</span></span><b class="num">${inr(y.net)}</b></div>
        <div class="meter thin"><i style="width:${(y.net / max * 100).toFixed(1)}%"></i></div></div>`).join('')}
      <p class="small muted" style="margin:8px 0 0">Project bonus paid straight to the bank isn’t in payslips, so it isn’t counted here.</p></section>
    <section class="sec box"><div class="sec-h"><h3>How much of it you kept</h3><span class="small num">${T.net ? Math.round(kept / T.net * 100) : 0}%</span></div>
      <div class="kv"><span>Funds and stocks (what you put in)</span><span class="num">${inr(invAmt)}</span></div>
      <div class="kv"><span>PPF</span><span class="num">${inr(ppf)}</span></div>
      ${lic ? `<div class="kv"><span>LIC premiums paid</span><span class="num">${inr(lic)}</span></div>` : ''}
      <div class="kv"><span>Your bank accounts</span><span class="num">${inr(own)}</span></div>
      ${joint ? `<div class="kv"><span>Joint emergency account<br><span class="small muted">includes your wife’s money</span></span><span class="num">${inr(joint)}</span></div>` : ''}
      ${loans ? `<div class="kv"><span>Loans still owed</span><span class="num bad">−${inr(loans)}</span></div>` : ''}
      <div class="kv"><span><b>Kept</b>${joint ? `<br><span class="small muted">${inr(keptOwn)} (${T.net ? Math.round(keptOwn / T.net * 100) : 0}%) without the joint account</span>` : ''}</span><b class="num">${inr(kept)}</b></div>
      <p class="small muted" style="margin:8px 0 0">EPF (${inr(Number(((inv() || {}).epf || {}).value) || 0)}) is extra – it’s cut before your take-home. A rough guide: what you hold today against everything you’ve taken home.</p></section>
    <section class="sec box"><div class="sec-h"><h3>Average spend, last 6 months</h3><span class="small num">${inr(spT)} / month</span></div>
      ${sp.rows.slice(0, 10).map(([c, v]) => `<div class="kv"><span>${esc(c)}</span><span class="num">${inr(v)}</span></div>`).join('')}
      <p class="small muted" style="margin:8px 0 0">${esc(MON[Number(sp.months[5].slice(5)) - 1])}–${esc(MON[Number(sp.months[0].slice(5)) - 1])}. Card bills are what you paid to the cards; family transfers and EMIs are included.</p></section>`;
}

/* ======================================================================
   Net worth forecast: 1, 3 and 5 years with today's plan (SIPs, PPF, EPF, emergency fund, extra money, loans ending)
   ====================================================================== */
function forecastRun(o) {
  const w = worthNow(), hv = k => (w.have.find(r => r.k === k) || {}).v || 0;
  const fundSips = (state.docs.sips || []).filter(x => !/PPF|\bLIC\b/i.test(x.name)), ymAt = m => ymKey(new Date(new Date().getFullYear(), new Date().getMonth() + m, 1));
  const planned = fundSips.length && o.sipM == null && o.stepPct == null;
  const sip = o.sipM != null ? o.sipM : fundSips.length ? fundSips.reduce((a, x) => a + sipAmtAt(x, ymAt(1)), 0) : Object.values(sipPlanGet()).reduce((a, v) => a + (Number(v) || 0), 0), ppfM = (state.docs.sips || []).filter(x => /PPF/i.test(x.name)).reduce((a, x) => a + (Number(x.amount) || 0), 0);
  const psh = sheetList().find(x => x.name === 'Payslips'), last = psh && psh.rows.length > 1 ? psh.rows[psh.rows.length - 1] : null, hd = psh ? psh.rows[0].c : [];
  const pf = last ? (num(last.c[hd.indexOf('PF (Employee)')]) || 0) + (num(last.c[hd.indexOf('PF (Employer)')]) || 0) : 0;
  const P = efPlanGet(), efM = o.efM != null ? o.efM : num(P.monthly) || 0, efGoal = efMonths() * (num(P.base) || 0);
  const since = new Date(); since.setMonth(since.getMonth() - 6);
  const extra = o.extraM != null ? o.extraM : o.extra ? incomeCredits(since).reduce((a, c) => a + c.save, 0) / 6 : 0;          // bonus + class money saved, monthly average
  const loans = allLoans().filter(l => !l.cleared && l.left > 0 && l.emi > 0).map(l => ({ owed: Number(l.owed) || l.emi * l.left, emi: l.emi, left: l.left }));
  let mf = hv('mf') + hv('st'), ppf = hv('ppf'), epf = hv('epf'), bank = w.banks.reduce((a, x) => a + x.bal, 0) + hv('fd') + hv('oth'), sipNow = sip;
  const r = { mf: o.ret / 1200, ppf: 7.1 / 1200, epf: 8.25 / 1200, bank: 3 / 1200 }, pts = [{ m: 0, v: w.net }], start = new Date();
  for (let m = 1; m <= 60; m++) {
    if (planned) sipNow = fundSips.reduce((a, x) => a + sipAmtAt(x, ymAt(m)), 0);   // each fund's own amount and step-ups
    else { const sp = o.stepPct != null ? Number(o.stepPct) : (o.step ? 10 : 0); if (sp > 0 && m > 1 && (m - 1) % 12 === 0) sipNow = Math.round(sipNow * (1 + sp / 100)); }
    let freed = 0; loans.forEach(l => { if (l.left > 0) { l.left--; l.owed = Math.max(0, l.owed - l.emi); } else freed += l.emi; });
    mf = mf * (1 + r.mf) + sipNow; ppf = ppf * (1 + r.ppf) + ppfM; epf = epf * (1 + r.epf) + pf;
    let toEf = efM + freed + extra;                                            // emergency fund first; once full, the rest is invested
    bank = bank * (1 + r.bank);
    if (efGoal && bank >= efGoal) { mf += toEf; toEf = 0; } else bank += toEf;
    const owed = loans.reduce((a, l) => a + l.owed, 0);
    pts.push({ m, v: mf + ppf + epf + bank - owed - (w.cards || 0), mf, ppf, epf, bank });
  }
  return { pts, sip, ppfM, pf, efM, extra, efGoal, start, planned };
}
function viewForecast() {
  if (!state.data) return '';
  const o = Object.assign({ ret: 11, extra: false }, LS.get('fcOpt2', {})); const f = forecastRun(o), at = y => f.pts[y * 12];
  const now = f.pts[0].v, max = Math.max(...f.pts.map(p => p.v)), min = Math.min(0, ...f.pts.map(p => p.v));
  const X = i => (i / 60 * 290 + 5).toFixed(1), Y = v => (85 - (v - min) / (max - min || 1) * 78).toFixed(1);
  const lakh = v => v >= 1e7 ? (v / 1e7).toFixed(2) + ' Cr' : (v / 1e5).toFixed(1) + 'L';
  const hit = goal => { const p = f.pts.find(x => x.v >= goal); if (!p) return null; const d = new Date(f.start.getFullYear(), f.start.getMonth() + p.m, 1); return `${MON[d.getMonth()]} ${d.getFullYear()}`; };
  const yr = y => { const d = new Date(f.start.getFullYear() + y, f.start.getMonth(), 1); return `${MON[d.getMonth()]} ${d.getFullYear()}`; };
  return `<section class="sec box"><div class="sec-h"><h3>Net worth in 5 years</h3><span class="small muted">a projection</span></div>
    <svg viewBox="0 0 300 92" width="100%" aria-label="Projected net worth over 5 years"><polyline fill="none" stroke="var(--blue1)" stroke-width="2.2" points="${f.pts.map((p, i) => `${X(i)},${Y(p.v)}`).join(' ')}"/>
      ${[1, 3, 5].map(y => `<circle cx="${X(y * 12)}" cy="${Y(at(y).v)}" r="3" fill="var(--blue1)"/>`).join('')}</svg>
    ${[[0, 'Today'], [1, '1 year · ' + yr(1)], [3, '3 years · ' + yr(3)], [5, '5 years · ' + yr(5)]].map(([y, l]) => `<div class="kv"><span>${l}</span><b class="num">${inr(y ? at(y).v : now)}</b></div>`).join('')}
    <p class="small" style="margin:8px 0 0">${[1e6, 2.5e6, 5e6].map(g => { const h = hit(g); return h && now < g ? `₹${lakh(g)} around <b>${h}</b>` : ''; }).filter(Boolean).join(' · ') || ''}</p>
    <div class="row2" style="margin-top:8px"><div><label class="f" for="fc-ret">Fund return (a year)</label><select class="inp" id="fc-ret">${[8, 10, 11, 12, 14].map(v => `<option ${v === o.ret ? 'selected' : ''} value="${v}">${v}%</option>`).join('')}</select></div>
      <div><label class="f">&nbsp;</label><label class="tick" style="margin-top:8px"><input type="checkbox" id="fc-extra" ${o.extra ? 'checked' : ''}> Also save bonus &amp; class money</label></div></div>
    <p class="small muted" style="margin:8px 0 0">Each month: SIPs ${inr(f.sip)}${f.planned ? ' (rising with each fund’s step-up)' : o.stepPct > 0 ? ` (+${o.stepPct}% a year)` : ''}, PPF ${inr(f.ppfM)} (7.1%), EPF ${inr(f.pf)} (8.25%), emergency fund ${inr(f.efM)} (3%)${f.extra ? `, plus ${inr(f.extra)} saved from bonus and class money (your last 6 months)` : ''}. Loan EMIs go to the emergency fund once a loan ends; when it reaches ${inr(f.efGoal)}, that money is invested. LIC isn’t counted until it matures. Returns are assumptions, not promises.</p></section>`;
}
function bindForecast() {
  const $ = id => document.getElementById(id), set = patch => { LS.set('fcOpt2', Object.assign({ ret: 11, extra: false }, LS.get('fcOpt2', {}), patch)); render(); };
  if ($('fc-ret')) $('fc-ret').onchange = () => set({ ret: Number($('fc-ret').value) });
  
  if ($('fc-extra')) $('fc-extra').onchange = () => set({ extra: $('fc-extra').checked });
}

/* ======================================================================
   Weekly spend check: last 7 days of bank spending, and what's left per week for the rest of the month
   ====================================================================== */
function weekCheck() {
  const all = allTx(); let ls = ''; for (const t of all) { const k = String(t.Date).slice(0, 10); if (k > ls) ls = k; }     // compare dates as text – no date parsing per row
  const last = ls ? pDate(ls) : new Date(0), from = new Date(last.getTime() - 6 * DAY), fs = ls ? ymKey(from) + '-' + String(from.getDate()).padStart(2, '0') : '';
  const FIX = /^(Housing|Credit Card Bills|Loans\/EMI|Insurance|Family & Transfers|Donation)$/;
  const wk = all.filter(t => t.Type === 'Expenses' && (() => { const k = String(t.Date).slice(0, 10); return k >= fs && k <= ls; })());
  const oo = oneOffMap(), one = wk.filter(t => oo.has(txKey(t))), wk2 = wk.filter(t => !oo.has(txKey(t)));
  const flex = wk2.filter(t => !FIX.test(t.Category || '')), fixed = wk2.filter(t => FIX.test(t.Category || ''));
  const sum = l => l.reduce((a, t) => a + spendAmt(t), 0), by = {};
  flex.forEach(t => { const k = payeeOf(t) || t.Category; by[k] = (by[k] || 0) + spendAmt(t); });
  const net = netPay(), p = activePlan(), limit = spendLimit(net, p), spent = budgetSpent(), mp = monthProgress();
  const weeksLeft = Math.max(1, (mp.left || 0) / 7), perWeek = limit != null ? Math.max(0, limit - spent) / weeksLeft : null;
  return { from, last, flex: sum(flex), fixed: sum(fixed), oneOff: sum(one), top: Object.entries(by).sort((a, b) => b[1] - a[1]).slice(0, 3), limit, spent, perWeek, daysLeft: mp.left || 0, n: flex.length };
}
function viewWeek() {
  if (!state.data) return ''; const w = weekCheck(); if (!w.last.getTime()) return '';
  return `<section class="sec box"><div class="sec-h"><h3>📅 This week</h3><span class="small muted">${esc(fDay(w.from))} – ${esc(fDay(w.last))}</span></div>
    <div class="kv"><span>Day-to-day spending<br><span class="small muted">${w.n} payments – UPI, food, shopping…</span></span><b class="num">${inr(w.flex)}</b></div>
    ${w.top.map(([k, v]) => `<div class="kv"><span class="small">· ${esc(k)}</span><span class="num small">${inr(v)}</span></div>`).join('')}
    ${(() => { const b = weekBack(w); if (!b.usual) return ''; const d = b.now - b.usual;
      return `<div class="kv"><span>vs your usual week<br><span class="small muted">average of the 8 weeks before, one-offs left out</span></span><span class="num ${d > 0 ? 'warn' : 'good'}">${d >= 0 ? '+' : '−'}${inr(Math.abs(d))}<br><span class="small muted">usual ${inr(b.usual)}</span></span></div>`
        + (b.up ? `<div class="kv"><span class="small">Most up: ${esc(b.up[0])}</span><span class="num small warn">+${inr(b.up[1])}</span></div>` : '') + (b.down ? `<div class="kv"><span class="small">Most down: ${esc(b.down[0])}</span><span class="num small good">−${inr(-b.down[1])}</span></div>` : '')
        + (b.big ? `<div class="kv"><span class="small">Biggest: ${esc(b.big[0])} · ${esc(b.big[2])}</span><span class="num small">${inr(b.big[1])}</span></div>` : ''); })()}
    ${w.fixed ? `<div class="kv"><span>Bills, cards, rent, family<br><span class="small muted">planned payments</span></span><span class="num">${inr(w.fixed)}</span></div>` : ''}
    ${w.oneOff ? `<div class="kv"><span>One-off payments<br><span class="small muted">kept apart – <button class="linkbtn" data-gotab="whyover" style="padding:0">see which</button></span></span><span class="num">${inr(w.oneOff)}</span></div>` : ''}
    ${w.limit != null ? `<div class="kv"><span>${w.spent > w.limit ? 'Over this month’s limit' : `Left for each week (${w.daysLeft} days to go)`}</span><b class="num ${w.spent > w.limit ? 'bad' : 'good'}">${w.spent > w.limit ? inr(w.spent - w.limit) : inr(w.perWeek)}</b></div>` : ''}
    <p class="small muted" style="margin:8px 0 0">Card swipes count here only once you log them (＋ Swipe in Credit cards). You get this every Sunday at 7 pm.</p></section>`;
}

/* ======================================================================
   Money health score (0–100) for a finished month: savings, spending vs plan, emergency fund, cards, loans
   ====================================================================== */
function healthFor(ym) {
  const net = netPay(ym), p = activePlan(), lim = p.limits || {}, tx = allTx().filter(t => String(t.Date).startsWith(ym)), a = t => spendAmt(t);
  const saved = tx.filter(t => (t.Type === 'Savings' && /Investments/i.test(t.Category || '')) || (t.Type === 'Expenses' && /Insurance/i.test(t.Category || '') && /LIC OF INDIA|NACH\/LIC/i.test(t.Details || ''))).reduce((x, t) => x + a(t), 0);
  const spent = budgetSpent(ym), limit = spendLimit(net, p);
  const cards = tx.filter(t => t.Type === 'Expenses' && /Credit Card/i.test(t.Category || '')).reduce((x, t) => x + a(t), 0), cardCap = Number(lim['Credit Card Bills']) || 0;
  const emi = tx.filter(t => t.Type === 'Expenses' && /Loans/i.test(t.Category || '')).reduce((x, t) => x + a(t), 0);
  const P = efPlanGet(), base = num(P.base) || 60000, bank = worthNow().banks.reduce((x, b) => x + b.bal, 0) + efLiquid(), efm = bank / base;
  const sr = isFinite(net) && net > 0 ? saved / net : 0, over = isFinite(limit) && limit > 0 ? spent / limit : 1, er = isFinite(net) && net > 0 ? emi / net : 0;
  const clamp = v => Math.max(0, Math.min(1, v));
  const parts = [
    { k: 'save', l: 'Savings rate', max: 25, got: Math.round(25 * clamp(sr / 0.3)), v: `${Math.round(sr * 100)}% of salary saved`, fix: 'Aim for 30%: SIPs + PPF + LIC + emergency fund on the 2nd, before spending.' },
    { k: 'plan', l: 'Spending vs plan', max: 25, got: Math.round(25 * clamp(over <= 1 ? 1 : (1.5 - over) / 0.5)), v: isFinite(limit) ? `${inr(spent)} of ${inr(limit)}` : '–', fix: 'Stay inside the monthly limit – check “This week” on Sundays.' },
    { k: 'ef', l: 'Emergency fund', max: 20, got: Math.round(20 * clamp(efm / 6)), v: `${efm.toFixed(1)} months of expenses`, fix: 'Your wife’s ₹15,000 a month goes to the joint account; add bonus money until 6 months.' },
    { k: 'card', l: 'Card bills', max: 15, got: cardCap ? Math.round(15 * clamp(cards <= cardCap ? 1 : (cardCap * 2 - cards) / cardCap)) : 15, v: cardCap ? `${inr(cards)} of ${inr(cardCap)}` : inr(cards), fix: `Keep all cards to ${inr(cardCap)} a month together.` },
    { k: 'debt', l: 'Loan EMIs', max: 15, got: Math.round(15 * clamp(er <= 0 ? 1 : er <= 0.1 ? 0.7 : er <= 0.3 ? 0.35 : 0)), v: emi ? `${inr(emi)} · ${Math.round(er * 100)}% of salary` : 'none', fix: 'No new loans; finish the last EMIs and move that money to savings.' }];
  return { ym, score: parts.reduce((x, q) => x + q.got, 0), parts };
}
function healthMonths() { const d = new Date(); return [1, 2, 3, 4, 5, 6].map(k => ymKey(new Date(d.getFullYear(), d.getMonth() - k, 1))).reverse(); }
function healthBand(s) { return s >= 80 ? ['Strong', 'good'] : s >= 60 ? ['Okay', 'warn'] : s >= 40 ? ['Needs work', 'warn'] : ['Weak', 'bad']; }
function homeHealthStrip() {
  if (!state.data) return ''; const h = healthFor(healthMonths().pop()), b = healthBand(h.score);
  return `<button class="strip" data-gotab="health"><span class="strip-i ${b[1]}">🩺</span><span class="strip-t"><span>Money health, ${esc(MON[Number(h.ym.slice(5)) - 1])}</span><b class="num">${h.score}/100 · ${esc(b[0])}</b></span><span class="chev">›</span></button>`;
}


/* ======================================================================
   Family money: monthly cap (plan "Family & Transfers"), who received how much
   ====================================================================== */
function famData(ym) {
  ym = ym || budgetYm(); const cap = state.famDraft != null ? state.famDraft : Number(((activePlan().limits) || {})['Family & Transfers']) || 0, a = t => spendAmt(t);
  const out = allTx().filter(t => t.Type === 'Expenses' && ASIDE_OUT.test(t.Category || '')), inn = allTx().filter(t => t.Type === 'Income' && /Family Support/i.test(t.Category || ''));
  const mo = out.filter(t => String(t.Date).startsWith(ym)), by = {};
  mo.forEach(t => { const k = payeeOf(t) || 'Other'; by[k] = (by[k] || 0) + a(t); });
  const d = new Date(), last6 = [1, 2, 3, 4, 5, 6].map(k => ymKey(new Date(d.getFullYear(), d.getMonth() - k, 1))), avg = out.filter(t => last6.includes(String(t.Date).slice(0, 7))).reduce((x, t) => x + a(t), 0) / 6;
  const per6 = {}; out.filter(t => last6.includes(String(t.Date).slice(0, 7))).forEach(t => { const k = payeeOf(t) || 'Other'; per6[k] = (per6[k] || 0) + a(t) / 6; });
  return { ym, cap, sent: mo.reduce((x, t) => x + a(t), 0), got: inn.filter(t => String(t.Date).startsWith(ym)).reduce((x, t) => x + a(t), 0), by: Object.entries(by).sort((p, q) => q[1] - p[1]), avg, per6: Object.entries(per6).sort((p, q) => q[1] - p[1]).slice(0, 6) };
}
function famOver() { if (!state.data) return false; const f = famData(); return f.cap > 0 && f.sent > f.cap; }
function viewFamCard() {
  if (!state.data) return ''; const f = famData(); if (!f.cap && !f.sent) return '';
  const pct = f.cap ? Math.min(100, f.sent / f.cap * 100) : 100, over = f.cap && f.sent > f.cap;
  return `<section class="sec box"><div class="sec-h"><h3>👨‍👩‍👧 Family money, ${esc(MON[Number(f.ym.slice(5)) - 1])}</h3><span class="small ${over ? 'bad' : 'muted'}">${inr(f.sent)} of ${inr(f.cap)}</span></div>
    <div class="meter thin ${over ? 'over' : ''}"><i style="width:${pct.toFixed(1)}%"></i></div>
    ${f.by.slice(0, 3).map(([k, v]) => `<div class="kv"><span class="small">${esc(k)}</span><span class="num small">${inr(v)}</span></div>`).join('')}
    <p class="small muted" style="margin:6px 0 0">${over ? `${inr(f.sent - f.cap)} over the family limit – it comes out of savings unless bonus or class money covers it.` : `${inr(Math.max(0, f.cap - f.sent))} left this month.`} <button class="linkbtn" data-gotab="famtx">Details ›</button></p></section>`;
}
function viewFamTx() {
  if (!state.data) return '<div class="empty">Sync Excel first.</div>';
  const f = famData(), p = activePlan();
  return `${viewFamCard()}
    <section class="sec box"><div class="sec-h"><h3>Monthly family limit</h3></div>
      <div class="row2"><div><label class="f" for="fm-cap">Limit a month (₹)</label><input class="inp num" id="fm-cap" inputmode="numeric" value="${esc(f.cap || '')}"></div><div><label class="f">&nbsp;</label><button class="primary" id="fm-save" style="margin:0">Save</button></div></div>
      <p class="small muted" style="margin:6px 0 0">Saved in your plan as “Family & Transfers”. Last 6 months you sent about <b>${inr(f.avg)}</b> a month. A limit you can keep is better than a low one you break – bigger help can come from bonus money.</p></section>`;
}
function bindFamTx() {
  const b = document.getElementById('fm-save'); if (!b) return;
  liveType('fm-cap', v => { state.famDraft = numOf(v); });
  b.onclick = async () => { const v = Math.max(0, Math.round(Number(document.getElementById('fm-cap').value.replace(/[,₹\s]/g, '')) || 0));
    const cur = activePlan(), plan = { savings: cur.savings, limits: Object.assign({}, cur.limits, { 'Family & Transfers': v }), netPay: netPay(), updatedAt: new Date().toISOString() };
    const old = state.plan; state.plan = plan; LS.set('plan', plan);
    try { await GH.putJson('plan.json', plan, 'Family limit'); toast('Saved'); } catch (e) { state.plan = old; LS.set('plan', old); toast(e.message || 'Couldn’t reach GitHub'); } render(); };
}

/* ======================================================================
   Car planner (XUV 3XO): down payment goal, EMI vs take-home, 20/4/10 check, running cost, effect on the plan
   ====================================================================== */
const CAR_DEFAULT = { name: 'Mahindra XUV 3XO AX5 petrol MT', price: 1340000, down: 750000, rate: 7.5, years: 4, fuel: 4500, insYear: 32000, serviceYear: 8000, oldFuel: 3000 };
function carGet() { return Object.assign({}, CAR_DEFAULT, (state.docs.profile || {}).car || {}, state.carDraft || {}); }
function emiOf(P, ratePct, months) { const r = ratePct / 1200; return r ? P * r * Math.pow(1 + r, months) / (Math.pow(1 + r, months) - 1) : P / months; }
function viewCar() {
  const c = carGet(), loan = Math.max(0, c.price - c.down), n = c.years * 12, emi = Math.round(emiOf(loan, c.rate, n)), interest = Math.round(emi * n - loan);
  const run = Math.round(c.fuel + c.insYear / 12 + c.serviceYear / 12), carMonth = emi + run, net = netPay(), extraCost = carMonth - (Number(c.oldFuel) || 0);
  const g = (state.docs.goals || []).find(x => /car/i.test(x.id + ' ' + x.name)), gc = g ? goalCalc(g) : null;
  const gross = (() => { const sh = sheetList().find(x => x.name === 'Payslips'); if (!sh || sh.rows.length < 2) return 0; const h = sh.rows[0].c, r = sh.rows[sh.rows.length - 1].c; return (num(r[h.indexOf('Gross Earnings')]) || 0) * 12; })();
  const pct = isFinite(net) && net ? carMonth / net : 0, otherEmi = allLoans().filter(l => !l.cleared && l.left > 0 && l.emi > 0 && l.left > 0).reduce((a, l) => a + l.emi, 0);
  const ok = (b, t, why) => `<div class="kv"><span>${t}<br><span class="small muted">${why}</span></span><b class="${b ? 'good' : 'warn'}">${b ? '✓' : '⚠'}</b></div>`;
  const p = activePlan(), sv = Number(p.savings) || 0;
  return `<section class="hero"><p class="hero-k" style="margin-top:0">${esc(c.name)}</p><h2 class="hero-v num">${inr(emi)}<small style="font-size:.45em"> / month EMI</small></h2>
      <p class="hero-s" style="margin:0">On-road ${inr(c.price)} · down ${inr(c.down)} · loan ${inr(loan)} at ${c.rate}% for ${c.years} years · interest ${inr(interest)}</p></section>
    <section class="sec box"><div class="sec-h"><h3>Down payment</h3>${gc ? `<span class="small muted">${Math.round(gc.pct * 100)}% saved</span>` : ''}</div>
      ${g ? `<div class="kv"><span>Goal: ${inr(g.target)} by ${esc(monthsLabel(gc.months))}<br><span class="small muted">${inr(g.monthly)} a month${g.from ? ' from ' + esc(g.from) : ''} at ${g.ret || 0}%</span></span><b class="num ${gc.atDate >= g.target ? 'good' : 'warn'}">${inr(gc.atDate)}</b></div>
        <p class="small muted" style="margin:4px 0 0">${gc.atDate >= g.target ? 'On track – the goal is reached by the date.' : `Short at the date – save about ${inr(gc.need)} a month instead.`} Keep it in a safe place (RD / liquid fund), not equity – the date is close.</p>` : '<p class="small muted" style="margin:0">Add a car goal under Goals to track the down payment.</p>'}</section>
    <section class="sec box"><div class="sec-h"><h3>Can you afford it?</h3></div>
      ${ok(c.down >= c.price * 0.2, `Down payment ${Math.round(c.down / c.price * 100)}% of the price`, 'Rule: at least 20% down')}
      ${ok(c.years <= 4, `Loan for ${c.years} years`, 'Rule: 4 years or less')}
      ${ok(pct <= 0.15, `Car costs ${inr(carMonth)} a month = ${Math.round(pct * 100)}% of take-home`, `EMI + fuel ${inr(c.fuel)} + insurance and service ${inr(run - c.fuel)} · rule: under 10–15% of take-home (${inr(net)})`)}
      ${gross ? ok(c.price <= gross * 0.5, `Price is ${(c.price / gross * 100).toFixed(0)}% of yearly gross pay`, `Rule of thumb: car price under 50% of a year’s gross (${inr(gross)})`) : ''}
      ${ok(otherEmi === 0, otherEmi ? `Other EMIs now ${inr(otherEmi)}` : 'No other loans by then', 'Close other loans before a car loan; all EMIs under 30% of take-home')}</section>
    <section class="sec box"><div class="sec-h"><h3>What changes in your month</h3></div>
      <div class="kv"><span>New car costs<br><span class="small muted">minus the ${inr(c.oldFuel)} fuel you spend now</span></span><b class="num bad">+${inr(extraCost)}</b></div>
      <div class="kv"><span>Savings now</span><span class="num">${inr(sv)} · ${isFinite(net) ? Math.round(sv / net * 100) : 0}%</span></div>
      <div class="kv"><span>Savings if paid from today’s salary</span><span class="num ${sv - extraCost < sv * 0.6 ? 'bad' : 'warn'}">${inr(Math.max(0, sv - extraCost))} · ${isFinite(net) ? Math.round(Math.max(0, sv - extraCost) / net * 100) : 0}%</span></div>
      <p class="small muted" style="margin:8px 0 0">By ${(() => { const g = (state.docs.goals || []).find(x => /car/i.test(x.id + ' ' + x.name)); return g && g.date ? g.date.slice(0, 4) : 'then'; })()} your salary should be higher – plan for the hike, not today’s pay, to cover the EMI so SIPs don’t stop.</p></section>
    <section class="sec box"><div class="sec-h"><h3>When to buy</h3></div>
      <p class="small" style="margin:0">• <b>December</b>: biggest discounts (year-end stock), but the car counts as a year older at resale.<br>• <b>March</b>: dealers chase year-end targets – good for extra accessories / insurance deals.<br>• <b>Festive season</b> (Navratri–Diwali): offers, but less room to bargain.<br>• Get loan quotes from 2–3 banks (your salary bank first) on the same day – one hard enquiry window – and compare the on-road price including insurance from outside the dealer.</p></section>
    <section class="sec box"><div class="sec-h"><h3>Change the numbers</h3></div>
      <div class="row2"><div><label class="f" for="car-price">On-road price (₹)</label><input class="inp num" id="car-price" inputmode="numeric" value="${c.price}"></div><div><label class="f" for="car-down">Down payment (₹)</label><input class="inp num" id="car-down" inputmode="numeric" value="${c.down}"></div></div>
      <div class="row2"><div><label class="f" for="car-rate">Loan rate (%)</label><input class="inp num" id="car-rate" inputmode="decimal" value="${c.rate}"></div><div><label class="f" for="car-years">Years</label><input class="inp num" id="car-years" inputmode="numeric" value="${c.years}"></div></div>
      <div class="row2"><div><label class="f" for="car-fuel">Fuel a month (₹)</label><input class="inp num" id="car-fuel" inputmode="numeric" value="${c.fuel}"></div><div><label class="f" for="car-ins">Insurance a year (₹)</label><input class="inp num" id="car-ins" inputmode="numeric" value="${c.insYear}"></div></div>
      <button class="primary" id="car-save">Save</button></section>`;
}
function bindCar() {
  const $ = id => document.getElementById(id); if (!$('car-save')) return;
  [['car-price', 'price'], ['car-down', 'down'], ['car-rate', 'rate'], ['car-years', 'years'], ['car-fuel', 'fuel'], ['car-ins', 'insYear']].forEach(([id, k]) => liveType(id, v => { const x = numOf(v); if (x > 0) state.carDraft = Object.assign({}, state.carDraft, { [k]: k === 'years' ? Math.max(1, Math.round(x)) : x }); }));
  $('car-save').onclick = async () => { const v = id => Number(String($(id).value).replace(/[,₹\s]/g, '')) || 0;
    const car = Object.assign(carGet(), { price: v('car-price'), down: v('car-down'), rate: v('car-rate'), years: Math.max(1, Math.round(v('car-years'))), fuel: v('car-fuel'), insYear: v('car-ins') });
    const old = state.docs.profile; state.carDraft = null; state.docs.profile = Object.assign({}, Array.isArray(old) ? {} : old || {}, { car }); render();
    try { await saveDoc('profile', 'Car planner'); toast('Saved'); } catch (e) { state.docs.profile = old; toast(e.message || 'Couldn’t reach GitHub'); render(); } };
}

/* ======================================================================
   What-if simulator: change a few numbers, see the month, savings rate and 5-year net worth move
   ====================================================================== */
function whatIfBase() {
  const p = activePlan(), lim = p.limits || {}, sip = Object.values(sipPlanGet()).reduce((a, v) => a + (Number(v) || 0), 0);
  const ppf = (state.docs.sips || []).filter(x => /PPF/i.test(x.name)).reduce((a, x) => a + (Number(x.amount) || 0), 0), sv = Number(p.savings) || 0;
  const since = new Date(); since.setMonth(since.getMonth() - 6);
  return { hike: 0, rent: Number(lim.Housing) || 0, sip, family: Number(lim['Family & Transfers']) || 0, cards: Number(lim['Credit Card Bills']) || 0,
    extra: Math.round(incomeCredits(since).reduce((a, c) => a + c.save, 0) / 6 / 1000) * 1000, ppf, efOwn: Math.max(0, sv - sip - ppf), lim };
}
function whatIfCalc(v, b) {
  const net0 = netPay(), net = (isFinite(net0) ? net0 : 0) * (1 + v.hike / 100);
  const fixedOther = Object.entries(b.lim).filter(([c]) => !['Housing', 'Family & Transfers', 'Credit Card Bills'].includes(c)).reduce((a, [, x]) => a + (Number(x) || 0), 0);
  const save = v.sip + b.ppf + b.efOwn, out = v.rent + v.family + v.cards + fixedOther + save, spare = net - out;
  const lic = 10219, rate = net ? (save + lic) / net : 0;
  const P = efPlanGet(), wife = Math.max(0, (num(P.monthly) || 0) - b.efOwn);
  const f = forecastRun({ ret: 11, step: false, extra: true, sipM: v.sip, extraM: v.extra, efM: b.efOwn + wife + Math.max(0, spare) });
  return { net, out, spare, rate, nw5: f.pts[60].v, nw1: f.pts[12].v, fixedOther, pts: f.pts };
}
function viewWhatIf() {
  if (!state.data) return '<div class="empty">Sync Excel first.</div>';
  const b = whatIfBase(), v = Object.assign({ hike: b.hike, rent: b.rent, sip: b.sip, family: b.family, cards: b.cards, extra: b.extra }, state.whatIf || {});
  const now = whatIfCalc(b, b), r = whatIfCalc(v, b), d = (x, y, money = true) => { const k = x - y; if (Math.abs(k) < 1) return ''; return ` <span class="small ${k > 0 ? 'good' : 'bad'}">${k > 0 ? '+' : '−'}${money ? inr(Math.abs(k)) : Math.abs(k).toFixed(0) + ' pts'}</span>`; };
  const S = (id, l, min, max, step, val, fmt) => `<div class="brow"><div class="row"><label for="wi-${id}">${l}</label><b class="num" id="wi-${id}-v">${fmt(val)}</b></div><input type="range" id="wi-${id}" min="${min}" max="${max}" step="${step}" value="${val}" style="width:100%"></div>`;
  const out = `<section class="hero"><p class="hero-k" style="margin-top:0">Spare each month</p><h2 class="hero-v num ${r.spare < 0 ? 'bad' : ''}">${inr(r.spare)}</h2>
      <p class="hero-s" style="margin:0">Take-home ${inr(r.net)} · planned ${inr(r.out)}${d(r.spare, now.spare)}</p></section>
    <section class="sec box"><div class="sec-h"><h3>Results</h3><span class="small muted">vs today’s plan</span></div>
      <div class="kv"><span>Savings rate<br><span class="small muted">SIPs + PPF + emergency + LIC</span></span><b class="num">${Math.round(r.rate * 100)}%${d(r.rate * 100, now.rate * 100, false)}</b></div>
      <div class="kv"><span>Net worth in 1 year</span><b class="num">${inr(r.nw1)}${d(r.nw1, now.nw1)}</b></div>
      <div class="kv"><span>Net worth in 5 years</span><b class="num">${inr(r.nw5)}${d(r.nw5, now.nw5)}</b></div>
      <p class="small muted" style="margin:6px 0 0">Any spare money is assumed to go to the emergency fund, then investments. Funds at 11% a year.</p></section>
    ${cbox('Net worth over 5 years', cLine([['Today’s plan', now.pts.filter((_, i) => i % 3 === 0).map(p => p.v), '#9aa7b8', true], ['With your changes', r.pts.filter((_, i) => i % 3 === 0).map(p => p.v), 'var(--blue1)']], now.pts.filter((_, i) => i % 3 === 0).map(p => { const d = new Date(); d.setMonth(d.getMonth() + p.m); return `${MON[d.getMonth()]} ${String(d.getFullYear()).slice(2)}`; })))}
`;
  if (state.wiOutOnly) return out;
  return `<div id="wi-out">${out}</div>
    <section class="sec box"><div class="sec-h"><h3>Change</h3><button class="edit-btn" id="wi-reset">Reset</button></div>
      ${S('hike', 'Salary hike', 0, 40, 1, v.hike, x => x + '%')}
      ${S('rent', 'Rent', 10000, 50000, 1000, v.rent, inr)}
      ${S('sip', 'SIPs a month', 0, 80000, 1000, v.sip, inr)}
      ${S('family', 'Family money', 0, 50000, 1000, v.family, inr)}
      ${S('cards', 'Card spending', 5000, 70000, 1000, v.cards, inr)}
      ${S('extra', 'Bonus + class money saved / month', 0, 80000, 1000, v.extra, inr)}
      <p class="small muted" style="margin:6px 0 0">Nothing here changes your plan – it’s a playground.</p></section>`;
}
function bindWhatIf() {
  ['hike', 'rent', 'sip', 'family', 'cards', 'extra'].forEach(k => { const el = document.getElementById('wi-' + k); if (!el) return;
    const live = () => { const lab = document.getElementById(`wi-${k}-v`); if (lab) lab.textContent = k === 'hike' ? el.value + '%' : inr(Number(el.value));
      state.whatIf = Object.assign({}, state.whatIf || {}, { [k]: Number(el.value) }); clearTimeout(state.wiT);
      state.wiT = setTimeout(() => { const o = document.getElementById('wi-out'); if (!o) return; state.wiOutOnly = true; try { o.innerHTML = viewWhatIf(); } finally { state.wiOutOnly = false; } }, 60); };
    el.oninput = live; el.onchange = live; });
  const r = document.getElementById('wi-reset'); if (r) r.onclick = () => { state.whatIf = null; render(); };
}

/* ======================================================================
   Fund review: 1/3/5-year returns of each fund vs a matching index fund (mfapi.in), keep / watch / switch
   ====================================================================== */
const BENCH_Q = { Large: ['120716', 'UTI Nifty 50 Index'], Multi: [null, 'Nifty 500 Index Fund Direct Growth'], Mid: [null, 'Nifty Midcap 150 Index Fund Direct Growth'], Small: [null, 'Nifty Smallcap 250 Index Fund Direct Growth'], NN50: [null, 'UTI Nifty Next 50 Index Fund Direct Growth'] };
async function fundHistDoc() {                    // fundhist.json: price history saved daily by the cloud job (no phone download needed)
  if (state.fundhist !== undefined) return state.fundhist;
  try { const r = await GH.call('GET', 'fundhist.json', { raw: true }); state.fundhist = r.ok ? await r.json() : null; } catch (e) { state.fundhist = null; }
  return state.fundhist;
}
async function navHist(code) {
  const fh = await fundHistDoc(), f = fh && fh.funds && fh.funds[code];
  if (f && (f.daily || []).length) { const m = new Map(); [...(f.weekly || []), ...(f.daily || [])].forEach(([d, v]) => m.set(d, Number(v)));
    return { name: f.name, pts: [...m.entries()].sort((a, b) => b[0].localeCompare(a[0])).map(([d, v]) => { const [y, mo, dd] = d.split('-').map(Number); return { t: new Date(y, mo - 1, dd).getTime(), v }; }) }; }
  const j = await (await fetch(`https://api.mfapi.in/mf/${code}`)).json(); if (!j || !Array.isArray(j.data)) return null;
  return { name: j.meta && j.meta.scheme_name, pts: j.data.map(x => { const [d, m, y] = String(x.date).split('-').map(Number); return { t: new Date(y, m - 1, d).getTime(), v: Number(x.nav) }; }).filter(x => x.v > 0) };
}
function cagr(h, yrs) {
  if (!h || !h.pts.length) return null; const last = h.pts[0], target = last.t - yrs * 365.25 * DAY, old = h.pts.find(x => x.t <= target);
  if (!old || (target - old.t) > 15 * DAY) return null; return Math.pow(last.v / old.v, 1 / yrs) - 1;
}
async function benchCode(cap) {
  const q = BENCH_Q[cap] || BENCH_Q.Large; if (q[0]) return q[0];
  { const fh = await fundHistDoc(); if (fh && fh.bench && fh.bench[cap]) return fh.bench[cap]; }
  const cache = LS.get('benchCodes', {}); if (cache[cap]) return cache[cap];
  const arr = await (await fetch('https://api.mfapi.in/mf/search?q=' + encodeURIComponent(q[1]))).json();
  const hit = (arr || []).find(x => /direct/i.test(x.schemeName) && /growth/i.test(x.schemeName) && !/idcw|dividend/i.test(x.schemeName)); if (!hit) return null;
  cache[cap] = String(hit.schemeCode); LS.set('benchCodes', cache); return cache[cap];
}
async function runFundRev() {
  state.frBusy = 'Fetching fund prices…'; render();
  try {
    const funds = invHoldings().filter(h => h.units > 1e-6 && /^\d+$/.test(String(h.code || '')) && !/liquid|overnight|debt|gilt/i.test(h.name + ' ' + (h.type || '')));
    const out = [], bcache = {};
    for (const h of funds) {
      const cap = capOf(h), bc = await benchCode(/next 50/i.test(h.name) ? 'NN50' : cap === 'Theme' ? 'Multi' : cap); if (bc && !bcache[bc]) bcache[bc] = await navHist(bc);
      const fh = await navHist(h.code), b = bc ? bcache[bc] : null;
      out.push({ name: h.name, code: h.code, cap, value: h.value, invested: h.invested, bench: b && b.name, r: [1, 3, 5].map(y => cagr(fh, y)), b: [1, 3, 5].map(y => cagr(b, y)) });
    }
    LS.set('fundRev', { at: isoToday(), out }); state.frBusy = '';
  } catch (e) { state.frBusy = 'Couldn’t reach mfapi.in – check your internet and try again.'; }
  render();
}
function fundVerdict(f) {
  const i = f.r[1] != null && f.b[1] != null ? 1 : f.r[0] != null && f.b[0] != null ? 0 : -1; if (i < 0) return ['New – check again later', 'muted', null];
  const gap = (f.r[i] - f.b[i]) * 100, yrs = [1, 3, 5][i];
  if (/index/i.test(f.name)) return [Math.abs(gap) <= 1 ? 'Keep – tracks its index' : 'Watch – tracking error', Math.abs(gap) <= 1 ? 'good' : 'warn', gap];
  if (gap >= 0) return [`Keep – ahead by ${gap.toFixed(1)}% a year (${yrs}y)`, 'good', gap];
  if (gap > -2) return [`Watch – behind by ${(-gap).toFixed(1)}% a year (${yrs}y)`, 'warn', gap];
  return [`Switch candidate – behind by ${(-gap).toFixed(1)}% a year (${yrs}y)`, 'bad', gap];
}
function viewFundRev() {
  const fr = LS.get('fundRev', null), pc = x => x == null ? '–' : (x * 100).toFixed(1) + '%';
  const due = !fr || (Date.now() - new Date(fr.at).getTime()) / DAY > 180;
  return `<section class="hero"><p class="hero-k" style="margin-top:0">Fund review</p><h2 class="hero-v" style="font-size:1.4rem">${fr ? `Checked ${esc(fDay(pDate(fr.at)))}` : 'Not checked yet'}</h2>
      <p class="hero-s" style="margin:0">Each fund vs a matching index fund over 1, 3 and 5 years, and what your own SIPs earned (XIRR). Review every 6 months – not more often.</p></section>
    <button class="primary" id="fr-run" ${state.frBusy === 'Fetching fund prices…' ? 'disabled' : ''}>${due ? 'Run the review' : 'Run again'}</button>
    ${state.frBusy ? `<p class="small" style="margin:6px 4px">${esc(state.frBusy)}</p>` : ''}
    ${fr ? fr.out.map(f => { const v = fundVerdict(f); return `<section class="sec box"><div class="sec-h"><h3 style="font-size:.95rem">${esc(f.name)}</h3><span class="small muted">${esc(CAP_LABEL[f.cap] || f.cap)}</span></div>
      <div class="kv"><span class="small muted">Return a year</span><span class="small num">1y · 3y · 5y</span></div>
      <div class="kv"><span>This fund</span><span class="num">${f.r.map(pc).join(' · ')}</span></div>
      <div class="kv"><span>Index<br><span class="small muted">${esc(f.bench || '–')}</span></span><span class="num">${f.b.map(pc).join(' · ')}</span></div>
      ${(() => { const h = invHoldings().find(x => x.name === f.name), st = h ? holdingStats(h) : null; if (!st) return ''; return `<div class="kv"><span>Your SIPs (XIRR)<br><span class="small muted">${st.days != null && st.days < 365 ? 'under a year – judge after 3 years' : 'what your own money earned, real dates'}</span></span><span class="num ${st.xirr == null ? '' : st.xirr >= 0 ? 'good' : 'bad'}">${st.xirr == null ? '–' : pctTxt(st.xirr)}</span></div>`; })()}
      <p class="small ${v[1]}" style="margin:6px 0 0"><b>${esc(v[0])}</b></p></section>`; }).join('') : ''}
    <p class="note">Switching costs tax on gains and exit load if within a year – only switch a fund that has lagged its index for 3 years. Past returns don’t promise future ones.</p>`;
}
function bindFundRev() { const b = document.getElementById('fr-run'); if (b) b.onclick = () => runFundRev(); if (!LS.get('fundRev', null) && !state.frAuto) { state.frAuto = true; runFundRev(); } }

/* ======================================================================
   Bill-pay calendar: every due date of the month on one grid
   ====================================================================== */
function lastDayOf(re, cat) {                    // day of the month a repeating payment usually happens (from the latest one in the bank)
  const ds = allTx().filter(x => x.Type === 'Expenses' && (!cat || cat.test(x.Category || '')) && (!re || re.test(String(x.Details || '')))).map(x => pDate(x.Date)).filter(Boolean).sort((a, b) => b - a).slice(0, 6).map(d => d.getDate());
  if (!ds.length) return null; const c = {}; ds.forEach(d => c[d] = (c[d] || 0) + 1); return Number(Object.entries(c).sort((a, b) => b[1] - a[1] || ds.indexOf(Number(a[0])) - ds.indexOf(Number(b[0])))[0][0]);   // most usual day of the last 6
}
function payEvents(y, m) {
  const dim = new Date(y, m + 1, 0).getDate(), ev = [], add = (day, name, amt, kind) => { if (day) ev.push({ d: Math.min(dim, day), name, amt: Number(amt) || 0, kind }); };
  const lim = (activePlan().limits || {});
  add(lastDayOf(null, /^Housing$/) || 1, 'Rent', lim.Housing, 'fixed');
  const ymE = `${y}-${String(m + 1).padStart(2, '0')}`;
  for (const x of state.docs.sips || []) add(Number(x.day), /PPF/i.test(x.name) ? 'PPF' : x.name.replace(/ Fund.*| Direct.*/i, ''), sipAmtAt(x, ymE), 'save');
  const licSip = (state.docs.sips || []).some(x => /\bLIC\b/i.test(x.name));
  for (const x of [...(state.docs.bills || []), ...excelBills()]) { if (x.every === 'Yearly' && Number(x.month) !== m + 1) continue; if (licSip && /\bLIC\b/i.test(x.name)) continue; add(Number(x.day), x.name, x.amount, 'bill'); }
  for (const c of state.docs.ccards || []) { const dd = cardDueDay(c); if (dd) add(dd, c.name + ' bill due', Number(c.outstanding) > 0 && c.dueDate && c.dueDate.slice(0, 7) === ymE ? c.outstanding : c.budget, 'card'); if (Number(c.stmt)) add(Number(c.stmt), c.name + ' statement', 0, 'stmt'); }
  { const d = lastDayOf(/LIC OF INDIA|NACH\/LIC/i); if (d && ![...(state.docs.bills || []), ...excelBills(), ...(state.docs.sips || [])].some(b => /\bLIC\b/i.test(b.name))) add(d, 'LIC premium', 10219, 'bill'); }
  for (const l of allLoans().filter(l => !l.cleared && l.left > 0 && l.emi > 0)) add(lastDayOf(new RegExp(({ 'credit saison': 'credit ?saison|kisetsu|ksfpl' })[l.name.toLowerCase()] || l.name.split(/[\s(]/)[0].replace(/[^A-Za-z]/g, ''), 'i'), /Loans/i) || lastDayOf(null, /Loans/i) || 5, l.name + ' EMI', l.emi, 'loan');
  for (const sp of state.docs.subplan || []) { const r = pDate(sp.renew); if (r && (sp.every === 'Monthly' || r.getMonth() === m)) add(r.getDate(), sp.name, sp.cost, 'sub'); }
  add(dim, 'Salary (for next month)', netPay(), 'in');
  return ev.sort((a, b) => a.d - b.d);
}
function viewPayCal() {
  const t = new Date(), off = state.pcOff || 0, base = new Date(t.getFullYear(), t.getMonth() + off, 1), y = base.getFullYear(), m = base.getMonth();
  const ev = payEvents(y, m), dim = new Date(y, m + 1, 0).getDate(), lead = (base.getDay() + 6) % 7, by = {}; ev.forEach(e => (by[e.d] || (by[e.d] = [])).push(e));
  const out = ev.filter(e => e.kind !== 'in' && e.kind !== 'stmt').reduce((a, e) => a + e.amt, 0), today = off === 0 ? t.getDate() : -1;
  const col = { fixed: 'var(--blue1)', save: 'var(--good)', bill: 'var(--warn)', card: '#b3261e', loan: '#8a3ffc', sub: '#6b7a90', stmt: '#6b7a90', in: 'var(--good)' };
  const cells = []; for (let i = 0; i < lead; i++) cells.push('<div></div>');
  for (let d = 1; d <= dim; d++) { const es = by[d] || [], amt = es.filter(e => e.kind !== 'in' && e.kind !== 'stmt').reduce((a, e) => a + e.amt, 0);
    cells.push(`<div style="border:1px solid var(--line,#e3e8ef);border-radius:8px;min-height:46px;padding:3px;font-size:11px;${d === today ? 'outline:2px solid var(--blue1);' : ''}"><b>${d}</b><div>${es.map(e => `<i style="display:inline-block;width:7px;height:7px;border-radius:50%;background:${col[e.kind]};margin-right:2px"></i>`).join('')}</div>${amt ? `<div class="num" style="font-size:10px">${amt >= 1000 ? Math.round(amt / 1000) + 'k' : amt}</div>` : ''}</div>`); }
  const heavy = Object.entries(by).map(([d, es]) => [d, es.filter(e => e.kind !== 'in' && e.kind !== 'stmt').reduce((a, e) => a + e.amt, 0)]).sort((a, b) => b[1] - a[1])[0];
  return `<section class="hero"><p class="hero-k" style="margin-top:0">${MONF[m]} ${y}</p><h2 class="hero-v num">${inr(out)}</h2><p class="hero-s" style="margin:0">going out on fixed dates${heavy && heavy[1] ? ` · busiest day: ${heavy[0]} ${MON[m]} (${inr(heavy[1])})` : ''}</p></section>
    <div class="row2"><button class="secondary" id="pc-prev" style="margin:0">‹ ${MON[(m + 11) % 12]}</button><button class="secondary" id="pc-next" style="margin:0">${MON[(m + 1) % 12]} ›</button></div>
    <section class="sec box"><div style="display:grid;grid-template-columns:repeat(7,1fr);gap:3px;font-size:10px;text-align:center;color:var(--muted,#6b7a90)">${['M', 'T', 'W', 'T', 'F', 'S', 'S'].map(d => `<div>${d}</div>`).join('')}</div>
      <div style="display:grid;grid-template-columns:repeat(7,1fr);gap:3px;margin-top:3px">${cells.join('')}</div>
      <p class="small muted" style="margin:8px 0 0">${[['fixed', 'rent'], ['save', 'SIP / PPF'], ['bill', 'bills'], ['card', 'card due'], ['loan', 'EMI'], ['sub', 'subscription'], ['in', 'salary']].map(([k, l]) => `<i style="display:inline-block;width:8px;height:8px;border-radius:50%;background:${col[k]}"></i> ${l}`).join(' &nbsp;')}</p></section>
    <section class="sec box">
      <p class="small muted" style="margin:0">Tap a dot in the chart, or a day above, to see what goes out. Days come from your SIPs, bills, cards and the last payment seen in the bank. Edit dates in SIPs, Bills and Credit cards.</p></section>`;
}
function bindPayCal() { const $ = id => document.getElementById(id);
  if ($('pc-prev')) $('pc-prev').onclick = () => { state.pcOff = (state.pcOff || 0) - 1; render(); };
  if ($('pc-next')) $('pc-next').onclick = () => { state.pcOff = (state.pcOff || 0) + 1; render(); }; }

/* ======================================================================
   Price-drop watch: how far each SIP fund is below its 3-month high; extra buy suggestion on dips
   ====================================================================== */
function dipLevels() { const p = state.docs.profile || {}; return { watch: Number(p.dipWatch) || 7, buy: Number(p.dipBuy) || 10 }; }
async function runDips() {
  state.dipBusy = 'Checking prices…'; render();
  try { const funds = invHoldings().filter(h => h.units > 1e-6 && /^\d+$/.test(String(h.code || '')) && !/liquid|overnight|debt|gilt/i.test(h.name + ' ' + (h.type || ''))), out = [];
    for (const h of funds) { const nh = await navHist(h.code); if (!nh) continue; const cut = nh.pts[0].t - 92 * DAY, win = nh.pts.filter(x => x.t >= cut), hi = win.reduce((a, x) => x.v > a.v ? x : a, win[0]);
      out.push({ name: h.name, code: h.code, nav: nh.pts[0].v, hi: hi.v, hiT: hi.t, drop: 1 - nh.pts[0].v / hi.v, sip: Number(sipPlanGet()[h.name]) || 0 }); }
    LS.set('dips', { at: isoToday(), out }); state.dipBusy = ''; } catch (e) { state.dipBusy = 'Couldn’t reach mfapi.in – try again later.'; }
  render();
}
function viewDips() {
  const d = LS.get('dips', null), L = dipLevels(), since = new Date(); since.setMonth(since.getMonth() - 6);
  const invest = Math.round(incomeCredits(since).reduce((a, c) => a + (c.invest || 0), 0) / 6 / 1000) * 1000;
  return `<section class="hero"><p class="hero-k" style="margin-top:0">Price-drop watch</p><h2 class="hero-v" style="font-size:1.4rem">Watch at −${L.watch}% · buy extra at −${L.buy}%</h2>
      <p class="hero-s" style="margin:0">From each fund’s 3-month high. You get a phone alert when a fund crosses a line.</p></section>
    <button class="primary" id="dp-run" ${state.dipBusy === 'Checking prices…' ? 'disabled' : ''}>${d ? 'Check again' : 'Check now'}</button>${state.dipBusy ? `<p class="small" style="margin:6px 4px">${esc(state.dipBusy)}</p>` : ''}
    ${d ? `<section class="sec box"><div class="sec-h"><h3>Your funds</h3><span class="small muted">${esc(fDay(pDate(d.at)))}</span></div>
      ${d.out.sort((a, b) => b.drop - a.drop).map(f => { const pc = f.drop * 100, lvl = pc >= L.buy ? 'bad' : pc >= L.watch ? 'warn' : 'good';
        return `<div class="brow"><div class="row"><span>${esc(f.name.replace(/ Direct.*$/i, ''))}<br><span class="small muted">high ${f.hi.toFixed(2)} on ${esc(fDay(new Date(f.hiT)))} · now ${f.nav.toFixed(2)}</span></span><b class="num ${lvl}">−${pc.toFixed(1)}%</b></div>
          <div class="meter thin ${pc >= L.buy ? 'over' : ''}"><i style="width:${Math.min(100, pc / L.buy * 100).toFixed(0)}%"></i></div>
          ${pc >= L.buy ? `<p class="small" style="margin:4px 0 0">Good moment for an extra lump sum: about <b>${inr(Math.max(2000, f.sip || 4000))}</b> (one month’s SIP) from bonus money – keep the SIP running.</p>` : pc >= L.watch ? '<p class="small muted" style="margin:4px 0 0">Getting cheaper – keep the SIP; get bonus money ready.</p>' : ''}</div>`; }).join('')}</section>` : ''}
    <section class="sec box"><div class="sec-h"><h3>Lines</h3></div>
      <div class="row2"><div><label class="f" for="dp-w">Watch at (−%)</label><input class="inp num" id="dp-w" inputmode="numeric" value="${L.watch}"></div><div><label class="f" for="dp-b">Buy extra at (−%)</label><input class="inp num" id="dp-b" inputmode="numeric" value="${L.buy}"></div></div>
      <button class="secondary" id="dp-save">Save lines</button>
      <p class="small muted" style="margin:6px 0 0">Extra buys come from the “invest” part of bonus and class money (about ${inr(invest)} a month lately) – never from the emergency fund. Don’t stop or cut SIPs when prices fall; that’s when they buy the most units.</p></section>`;
}
function bindDips() { const $ = id => document.getElementById(id);
  if ($('dp-run')) $('dp-run').onclick = () => runDips();
  { const d = LS.get('dips', null); if ((!d || d.at !== isoToday()) && !state.dipAuto) { state.dipAuto = true; runDips(); } }
  if ($('dp-save')) $('dp-save').onclick = async () => { const w = Math.max(1, Number($('dp-w').value) || 7), b = Math.max(w + 1, Number($('dp-b').value) || 10);
    const old = state.docs.profile; state.docs.profile = Object.assign({}, Array.isArray(old) ? {} : old || {}, { dipWatch: w, dipBuy: b }); render();
    try { await saveDoc('profile', 'Price-drop lines'); toast('Saved'); } catch (e) { state.docs.profile = old; toast(e.message || 'Couldn’t reach GitHub'); render(); } }; }

/* ======================================================================
   Money jars: emergency fund, car down payment, next-month buffer, tax set aside – each with its own progress
   ====================================================================== */


/* ======================================================================
   Home loan readiness: how big a loan banks would give, what you can afford, down payment and when
   ====================================================================== */
function homeGet() { return Object.assign({ rate: 8.5, years: 20, hike: 8, foir: 40, price: 6000000, year: 2031 }, (state.docs.profile || {}).home || {}, state.homeDraft || {}); }
function viewHomeLoan() {
  const h = homeGet(), net0 = netPay(), car = carGet(), carEmi = Math.round(emiOf(Math.max(0, car.price - car.down), car.rate, car.years * 12));
  const now = new Date(), yrs = Math.max(0, h.year - now.getFullYear()), net = (isFinite(net0) ? net0 : 0) * Math.pow(1 + h.hike / 100, yrs);
  const carLeft = (() => { const g = (state.docs.goals || []).find(x => /car/i.test(x.id + ' ' + x.name)); const buy = g && g.date ? Number(g.date.slice(0, 4)) : 2029; return h.year < buy + car.years ? carEmi : 0; })();
  const maxEmi = Math.max(0, net * h.foir / 100 - carLeft), r = h.rate / 1200, n = h.years * 12, maxLoan = r ? maxEmi * (Math.pow(1 + r, n) - 1) / (r * Math.pow(1 + r, n)) : maxEmi * n;
  const loanNeed = h.price * 0.8, emiNeed = Math.round(emiOf(loanNeed, h.rate, n)), down = h.price * 0.2, extra = h.price * 0.07, cash = down + extra;
  const months = Math.max(1, yrs * 12 - now.getMonth()), perMonth = Math.round(cash / months), afford = Math.min(maxLoan / 0.8, (maxLoan + cash));
  return `<section class="hero"><p class="hero-k" style="margin-top:0">Home loan in ${h.year}</p><h2 class="hero-v num">${inr(Math.round(maxLoan / 100000) * 100000)}</h2>
      <p class="hero-s" style="margin:0">about the most banks would lend · EMI up to ${inr(Math.round(maxEmi))} at ${h.rate}% for ${h.years} years</p></section>
    <section class="sec box"><div class="sec-h"><h3>How it’s worked out</h3></div>
      <div class="kv"><span>Take-home in ${h.year}<br><span class="small muted">today ${inr(net0)} + ${h.hike}% a year</span></span><span class="num">${inr(Math.round(net))}</span></div>
      <div class="kv"><span>Banks allow EMIs up to ${h.foir}%<br><span class="small muted">of take-home, all loans together</span></span><span class="num">${inr(Math.round(net * h.foir / 100))}</span></div>
      ${carLeft ? `<div class="kv"><span>Car EMI still running</span><span class="num bad">−${inr(carLeft)}</span></div>` : '<div class="kv"><span>Car loan</span><span class="num good">finished by then</span></div>'}
      <div class="kv"><span><b>Room for a home EMI</b></span><b class="num">${inr(Math.round(maxEmi))}</b></div>
      <p class="small muted" style="margin:6px 0 0">A house around <b>${inr(Math.round(afford / 100000) * 100000)}</b> fits this. A credit score above 750 gets the best rates.</p></section>
    <section class="sec box"><div class="sec-h"><h3>Your target: ${inr(h.price)}</h3></div>
      <div class="kv"><span>Loan (80%)</span><span class="num">${inr(loanNeed)}</span></div>
      <div class="kv"><span>EMI</span><span class="num ${emiNeed > maxEmi ? 'bad' : 'good'}">${inr(emiNeed)} ${emiNeed > maxEmi ? '· too high' : '· fits'}</span></div>
      <div class="kv"><span>Down payment (20%)</span><span class="num">${inr(down)}</span></div>
      <div class="kv"><span>Registration, stamp duty, interiors (~7%)</span><span class="num">${inr(extra)}</span></div>
      <div class="kv"><span><b>Cash needed by ${h.year}</b><br><span class="small muted">save about ${inr(perMonth)} a month from now (after the car)</span></span><b class="num">${inr(cash)}</b></div>
      <p class="small muted" style="margin:6px 0 0">Old regime: home-loan interest up to ₹2 lakh and principal (80C) cut tax – check the regime again in the year you buy.</p></section>
    ${homeExtras(h, cash, loanNeed, emiNeed)}
    <section class="sec box"><div class="sec-h"><h3>Change</h3></div>
      <div class="row2"><div><label class="f" for="hl-price">House price (₹)</label><input class="inp num" id="hl-price" inputmode="numeric" value="${h.price}"></div><div><label class="f" for="hl-year">Buy in (year)</label><input class="inp num" id="hl-year" inputmode="numeric" value="${h.year}"></div></div>
      <div class="row2"><div><label class="f" for="hl-rate">Rate (%)</label><input class="inp num" id="hl-rate" inputmode="decimal" value="${h.rate}"></div><div><label class="f" for="hl-years">Years</label><input class="inp num" id="hl-years" inputmode="numeric" value="${h.years}"></div></div>
      <div class="row2"><div><label class="f" for="hl-hike">Salary rise a year (%)</label><input class="inp num" id="hl-hike" inputmode="decimal" value="${h.hike}"></div><div><label class="f" for="hl-foir">EMI limit (% of pay)</label><input class="inp num" id="hl-foir" inputmode="numeric" value="${h.foir}"></div></div>
      <button class="primary" id="hl-save">Save</button></section>`;
}
function bindHomeLoan() { const $ = id => document.getElementById(id); if (!$('hl-save')) return;
  [['hl-price', 'price'], ['hl-year', 'year'], ['hl-rate', 'rate'], ['hl-years', 'years'], ['hl-hike', 'hike'], ['hl-foir', 'foir']].forEach(([id, k]) => liveType(id, v => { const x = numOf(v); if (x > 0 && (k !== 'year' || (x >= 2026 && x <= 2060))) state.homeDraft = Object.assign({}, state.homeDraft, { [k]: x }); }));
  $('hl-save').onclick = async () => { const v = id => Number(String($(id).value).replace(/[,₹\s]/g, '')) || 0;
    const home = Object.assign(homeGet(), { price: v('hl-price'), year: Math.round(v('hl-year')) || 2031, rate: v('hl-rate') || 8.5, years: Math.round(v('hl-years')) || 20, hike: v('hl-hike'), foir: v('hl-foir') || 40 });
    const old = state.docs.profile; state.homeDraft = null; state.docs.profile = Object.assign({}, Array.isArray(old) ? {} : old || {}, { home }); render();
    try { await saveDoc('profile', 'Home loan plan'); toast('Saved'); } catch (e) { state.docs.profile = old; toast(e.message || 'Couldn’t reach GitHub'); render(); } }; }

/* ======================================================================
   If salary stops: how long the money lasts on essentials only, and what to cut first
   ====================================================================== */



/* ======================================================================
   Spending creep: last 6 months vs the 6 before, against how much take-home grew
   ====================================================================== */
function creepData() {
  const d = new Date(), mk = k => ymKey(new Date(d.getFullYear(), d.getMonth() - k, 1)), A = [1, 2, 3, 4, 5, 6].map(mk), B = [7, 8, 9, 10, 11, 12].map(mk);
  const SKIP = /^(Loans\/EMI|Family & Transfers)$/, a = t => spendAmt(t), cA = {}, cB = {};
  const oo = oneOffMap();
  for (const t of allTx()) { if (t.Type !== 'Expenses' || SKIP.test(t.Category || '') || oo.has(txKey(t))) continue; const k = String(t.Date).slice(0, 7); if (A.includes(k)) cA[t.Category] = (cA[t.Category] || 0) + a(t) / 6; else if (B.includes(k)) cB[t.Category] = (cB[t.Category] || 0) + a(t) / 6; }
  const sA = Object.values(cA).reduce((x, v) => x + v, 0), sB = Object.values(cB).reduce((x, v) => x + v, 0);
  const pay = l => { const v = l.map(k => netPay(k)).filter(x => isFinite(x) && x > 0); return v.length ? v.reduce((x, y) => x + y, 0) / v.length : 0; }, pA = pay(A), pB = pay(B);
  const grow = sB ? sA / sB - 1 : 0, payGrow = pB ? pA / pB - 1 : 0;
  const drivers = [...new Set([...Object.keys(cA), ...Object.keys(cB)])].map(c => [c, (cA[c] || 0) - (cB[c] || 0), cA[c] || 0, cB[c] || 0]).sort((x, y) => y[1] - x[1]);
  return { A, B, sA, sB, pA, pB, grow, payGrow, creep: sB > 0 && grow > payGrow + 0.1, drivers };
}
function homeCreepStrip() { if (!state.data) return ''; const c = creepData(); if (!c.creep) return '';
  return `<button class="strip" data-gotab="creep"><span class="strip-i warn">📈</span><span class="strip-t"><span>Spending grew faster than pay</span><b class="num">+${Math.round(c.grow * 100)}% vs pay +${Math.round(c.payGrow * 100)}%</b></span><span class="chev">›</span></button>`; }


/* ======================================================================
   Money Wrapped – by financial year (April–March), with a picture to share
   ====================================================================== */
function fyList() { const ys = new Set(); allTx().forEach(t => { const d = pDate(t.Date); if (d) ys.add(d.getMonth() >= 3 ? d.getFullYear() : d.getFullYear() - 1); }); return [...ys].sort((a, b) => b - a); }
function wrappedData(fy) {
  const from = `${fy}-04`, to = `${fy + 1}-03`, inFy = t => { const k = String(t.Date).slice(0, 7); return k >= from && k <= to; }, a = t => spendAmt(t), tx = allTx().filter(inFy);
  const ys = payslipYears().find(y => y.fy === `FY ${fy}-${String(fy + 1).slice(2)}`) || { net: 0, n: 0 };
  const bonus = tx.filter(t => t.Type === 'Income' && /Project Bonus/i.test(t.Category || '')).reduce((x, t) => x + a(t), 0);
  const kw = sideKeywords(), cls = tx.filter(t => t.Type === 'Income' && kw.some(k => String(t.Details || '').toUpperCase().includes(k))).reduce((x, t) => x + a(t), 0);
  const spent = tx.filter(t => t.Type === 'Expenses').reduce((x, t) => x + a(t), 0), saved = tx.filter(t => t.Type === 'Savings' && /Investments/i.test(t.Category || '')).reduce((x, t) => x + a(t), 0);
  const lic = tx.filter(t => t.Type === 'Expenses' && /LIC OF INDIA|NACH\/LIC/i.test(t.Details || '')).reduce((x, t) => x + a(t), 0);
  const pay = {}; tx.filter(t => t.Type === 'Expenses' && !/Credit Card|Housing|Loans|Insurance/i.test(t.Category || '')).forEach(t => { const k = payeeOf(t); pay[k] = (pay[k] || 0) + a(t); });
  const byM = {}; tx.filter(t => t.Type === 'Expenses').forEach(t => { const k = String(t.Date).slice(0, 7); byM[k] = (byM[k] || 0) + a(t); });
  const months = Object.entries(byM).sort((x, y) => x[1] - y[1]), cats = {}; tx.filter(t => t.Type === 'Expenses').forEach(t => { cats[t.Category] = (cats[t.Category] || 0) + a(t); });
  const nw = ((state.history && state.history.nw) || []).filter(p => p && p.d), nwS = nw.filter(p => p.d < `${fy}-04-01`).pop() || nw.find(p => p.d >= `${fy}-04-01`), nwE = nw.filter(p => p.d <= `${fy + 1}-03-31`).pop();
  return { fy, label: `FY ${fy}-${String(fy + 1).slice(2)}`, salary: ys.net, payslips: ys.n, bonus, cls, earned: ys.net + bonus + cls, spent, saved: saved + lic, topPay: Object.entries(pay).sort((x, y) => y[1] - x[1]).slice(0, 3),
    topCat: Object.entries(cats).sort((x, y) => y[1] - x[1]).slice(0, 3), best: months[0], worst: months[months.length - 1], nwS, nwE, n: tx.length };
}
function viewWrapped() {
  const fys = fyList(); if (!fys.length) return '<div class="empty">No data yet.</div>';
  const fy = state.wrapFy && fys.includes(state.wrapFy) ? state.wrapFy : fys[0], w = wrappedData(fy), mName = k => k ? `${MONF[Number(k.slice(5)) - 1]} ${k.slice(0, 4)}` : '–';
  return `<div class="row2 noprint"><div><label class="f" for="wr-fy">Financial year</label><select class="inp" id="wr-fy">${fys.map(y => `<option value="${y}" ${y === fy ? 'selected' : ''}>FY ${y}-${String(y + 1).slice(2)}</option>`).join('')}</select></div><div><label class="f">&nbsp;</label><button class="primary" id="wr-share" style="margin:0">Share picture</button></div></div>
    <section class="hero" style="background:linear-gradient(135deg,#1b4f8a,#3d7cc9);color:#fff"><p class="hero-k" style="margin-top:0;color:#dbe8f7">Your ${esc(w.label)} in money</p><h2 class="hero-v num" style="color:#fff">${inr(w.earned)}</h2><p class="hero-s" style="margin:0;color:#dbe8f7">earned – salary ${inr(w.salary)} (${w.payslips} payslips)${w.bonus ? ` + bonus ${inr(w.bonus)}` : ''}${w.cls ? ` + classes ${inr(w.cls)}` : ''}</p></section>
    <section class="sec box">
      <div class="kv"><span>💸 Spent</span><b class="num">${inr(w.spent)}</b></div>
      <div class="kv"><span>📈 Saved & invested <span class="small muted">(incl. LIC)</span></span><b class="num good">${inr(w.saved)}</b></div>
      ${w.salary ? `<div class="kv"><span>🎯 Savings rate</span><b class="num">${Math.round(w.saved / w.salary * 100)}% of salary</b></div>` : ''}
      ${w.nwS && w.nwE && w.nwS !== w.nwE ? `<div class="kv"><span>🏦 Net worth</span><b class="num">${inr(w.nwS.v)} → ${inr(w.nwE.v)}</b></div>` : ''}
      <div class="kv"><span>😌 Lightest month</span><span class="num">${esc(mName(w.best && w.best[0]))} · ${inr(w.best && w.best[1])}</span></div>
      <div class="kv"><span>🔥 Heaviest month</span><span class="num">${esc(mName(w.worst && w.worst[0]))} · ${inr(w.worst && w.worst[1])}</span></div></section>
    <section class="sec box"><div class="sec-h"><h3>Top payees</h3><span class="small muted">not counting cards, rent, EMIs, insurance</span></div>${w.topPay.map(([c, v]) => `<div class="kv"><span>${esc(c)}</span><span class="num">${inr(v)}</span></div>`).join('')}</section>
    ${fy === fys[0] && new Date() < new Date(fy + 1, 3, 1) ? '<p class="note">This year isn’t over yet – the full Wrapped arrives on 1 April.</p>' : ''}`;
}
async function wrappedPng(w) {
  const c = document.createElement('canvas'); c.width = 1080; c.height = 1350; const x = c.getContext('2d'), g = x.createLinearGradient(0, 0, 1080, 1350); g.addColorStop(0, '#13355e'); g.addColorStop(1, '#3d7cc9'); x.fillStyle = g; x.fillRect(0, 0, 1080, 1350);
  const T = (t, y, sz, col = '#fff', w2 = 600) => { x.fillStyle = col; x.font = `${w2} ${sz}px -apple-system, Segoe UI, Roboto, sans-serif`; x.fillText(t, 80, y); };
  const r = v => '₹' + Math.round(v).toLocaleString('en-IN');
  T('MyMoney Wrapped', 140, 44, '#bcd4f0'); T(w.label, 220, 76); T('Earned', 360, 36, '#bcd4f0', 400); T(r(w.earned), 440, 88);
  T('Spent', 560, 36, '#bcd4f0', 400); T(r(w.spent), 630, 64); T('Saved & invested', 750, 36, '#bcd4f0', 400); T(r(w.saved), 820, 64, '#a8f0c0');
  if (w.salary) { T('Savings rate', 940, 36, '#bcd4f0', 400); T(Math.round(w.saved / w.salary * 100) + '% of salary', 1010, 56); }
  if (w.topCat[0]) T('Biggest spend: ' + w.topCat[0][0], 1130, 36, '#dbe8f7', 400);
  T('made with MyMoney', 1280, 28, '#9fbbe0', 400);
  return await new Promise(ok => c.toBlob(ok, 'image/png'));
}
function bindWrapped() { const $ = id => document.getElementById(id);
  if ($('wr-fy')) $('wr-fy').onchange = () => { state.wrapFy = Number($('wr-fy').value); render(); };
  if ($('wr-share')) $('wr-share').onclick = async () => { const fys = fyList(), fy = state.wrapFy && fys.includes(state.wrapFy) ? state.wrapFy : fys[0], w = wrappedData(fy), blob = await wrappedPng(w), f = new File([blob], `MyMoney-${w.label.replace(/\s/g, '')}.png`, { type: 'image/png' });
    try { if (navigator.canShare && navigator.canShare({ files: [f] })) await navigator.share({ files: [f], title: `MyMoney ${w.label}` }); else { const u = URL.createObjectURL(blob), aEl = document.createElement('a'); aEl.href = u; aEl.download = f.name; aEl.click(); } } catch (e) {} }; }

/* ======================================================================
   Bonus & class money pattern: which months it arrives, how much, what to expect next
   ====================================================================== */


/* ======================================================================
   Rent planner: agreement renewal, what a hike does to the plan, payment record this FY
   ====================================================================== */
function rentGet() { const lim = activePlan().limits || {}; return Object.assign({ amount: Number(lim.Housing) || 30000, bank: 10000, renew: '', landlord: '', hike: 5 }, (state.docs.profile || {}).rent || {}); }
function viewRentPlan() {
  const r = rentGet(), net = netPay(), p = activePlan(), spare = isFinite(net) ? net - planTotal(p) - (Number(p.savings) || 0) : NaN, rd = pDate(r.renew), days = rd ? Math.round((rd - dayOnly(new Date())) / DAY) : null;
  const fy = fyStart(), rows = []; for (let k = 0; k < 12; k++) { const d = new Date(fy.getFullYear(), fy.getMonth() + k, 1); if (d > new Date()) break; const ym = ymKey(d);
    const bank = allTx().filter(t => t.Type === 'Expenses' && /^Housing$/.test(t.Category || '') && String(t.Date).startsWith(ym)).reduce((a, t) => a + spendAmt(t), 0); rows.push([d, bank]); }
  const cashPart = Math.max(0, r.amount - r.bank);
  return `<section class="hero"><p class="hero-k" style="margin-top:0">Rent</p><h2 class="hero-v num">${inr(r.amount)}<small style="font-size:.45em"> / month</small></h2>
      <p class="hero-s" style="margin:0">${rd ? `Agreement renews ${esc(fDay(rd))}${days != null ? ` · ${days >= 0 ? 'in ' + days + ' days' : Math.abs(days) + ' days ago'}` : ''}` : 'Add the agreement renewal date below'}${r.landlord ? ' · ' + esc(r.landlord) : ''}</p></section>
    <section class="sec box"><div class="sec-h"><h3>If the rent goes up</h3></div>
      ${[5, 10, 15].map(h => { const nr = Math.round(r.amount * (1 + h / 100) / 500) * 500, d = nr - r.amount; return `<div class="kv"><span>+${h}% → ${inr(nr)}<br><span class="small muted">${inr(d)} more a month · ${inr(d * 11)} a year</span></span><span class="num ${isFinite(spare) && spare - d < 0 ? 'bad' : 'muted'}">${isFinite(spare) ? `spare ${inr(spare - d)}` : ''}</span></div>`; }).join('')}
      <p class="small muted" style="margin:6px 0 0">Usual increase is 5–10% a year. Negotiate before the renewal date; a longer agreement (2–3 years) can lock the hike. Cover any increase by trimming cards or family money – not the SIPs.</p></section>
    <section class="sec box"><div class="sec-h"><h3>Paid this financial year</h3><span class="small muted">${inr(r.bank)} by transfer + ${inr(cashPart)} cash</span></div>
      ${rows.map(([d, b]) => `<div class="kv"><span>${MON[d.getMonth()]} ${d.getFullYear()}</span><span class="num ${b >= r.amount * 0.95 && b <= r.amount * 1.05 ? 'good' : 'warn'}">${b ? inr(b) : 'nothing found'}${b && Math.abs(b - r.amount) > r.amount * 0.05 ? `<br><span class="small muted">${b > r.amount ? 'more' : 'less'} than ${inr(r.amount)}</span>` : ''}</span></div>`).join('')}
      <p class="small muted" style="margin:6px 0 0">Total ${inr(rows.reduce((a, x) => a + x[1], 0))} – bank transfers plus cash withdrawn for rent (both are in the Housing category).</p>
      <p class="small muted" style="margin:6px 0 0">Cash rent isn’t in the bank, so keep signed receipts (Rent receipts tool) – needed for HRA in the old regime.</p></section>
    <section class="sec box"><div class="sec-h"><h3>Agreement</h3></div>
      <div class="row2"><div><label class="f" for="rp-amt">Rent a month (₹)</label><input class="inp num" id="rp-amt" inputmode="numeric" value="${r.amount}"></div><div><label class="f" for="rp-bank">Paid by bank (₹)</label><input class="inp num" id="rp-bank" inputmode="numeric" value="${r.bank}"></div></div>
      <div class="row2"><div><label class="f" for="rp-renew">Renewal date</label><input class="inp" id="rp-renew" type="date" value="${esc(r.renew)}"></div><div><label class="f" for="rp-ll">Landlord</label><input class="inp" id="rp-ll" value="${esc(r.landlord)}"></div></div>
      <button class="primary" id="rp-save">Save</button><p class="small muted" style="margin:6px 0 0">You get a reminder 30 days before the renewal.</p></section>`;
}
function bindRentPlan() { const $ = id => document.getElementById(id); if (!$('rp-save')) return;
  $('rp-save').onclick = async () => { const v = id => Number(String($(id).value).replace(/[,₹\s]/g, '')) || 0;
    const rent = Object.assign(rentGet(), { amount: v('rp-amt'), bank: v('rp-bank'), renew: $('rp-renew').value, landlord: $('rp-ll').value.trim() });
    const old = state.docs.profile; state.docs.profile = Object.assign({}, Array.isArray(old) ? {} : old || {}, { rent }); render();
    try { await saveDoc('profile', 'Rent planner'); toast('Saved'); } catch (e) { state.docs.profile = old; toast(e.message || 'Couldn’t reach GitHub'); render(); } }; }

/* ======================================================================
   Warranty vault: bills of phones, laptop, appliances – photo in the private repo, alert before the warranty ends
   ====================================================================== */
function wEnd(w) { const b = pDate(w.bought); return b ? new Date(b.getFullYear(), b.getMonth() + (Number(w.months) || 12), b.getDate()) : null; }

async function photoB64(file) {
  const img = await new Promise((ok, bad) => { const i = new Image(); i.onload = () => ok(i); i.onerror = bad; i.src = URL.createObjectURL(file); });
  const sc = Math.min(1, 1400 / Math.max(img.width, img.height)), c = document.createElement('canvas'); c.width = Math.round(img.width * sc); c.height = Math.round(img.height * sc);
  c.getContext('2d').drawImage(img, 0, 0, c.width, c.height); return c.toDataURL('image/jpeg', 0.72).split(',')[1];
}


/* ======================================================================
   Home "Today": everything that wants attention, in order – the top 3 open, the rest one tap away
   ====================================================================== */


function bindToolsSearch() {
  const q = document.getElementById('tl-q'); if (!q) return;
  const run = () => { const w = q.value.trim().toLowerCase().split(/\s+/).filter(Boolean); let any = 0;
    document.querySelectorAll('.tl-sec').forEach(sec => { let n = 0; sec.querySelectorAll('.sc').forEach(b => { const ok = !w.length || w.every(x => b.dataset.q.includes(x)); b.style.display = ok ? '' : 'none'; if (ok) n++; }); sec.style.display = n ? '' : 'none'; any += n; });
    document.getElementById('tl-none').style.display = any ? 'none' : ''; };
  q.oninput = run; if (state.toolQ) { q.value = state.toolQ; run(); } q.onchange = () => { state.toolQ = q.value; };
}

/* ======================================================================
   Retirement age check: the earliest age today's plan pays for the rest of life – and with a bit more SIP
   ====================================================================== */
function retireAgeCalc(extra, noStep) {
  const { x } = retireInputs(), w = worthNow(), f = forecastRun({ ret: 11, step: false, extra: true });
  const hv = k => (w.have.find(r => r.k === k) || {}).v || 0;     // only money meant for retirement: funds, stocks, PPF, EPF (the emergency fund stays put)
  const sip0 = f.sip + extra, fixed = f.ppfM + f.pf, rb = x.rb / 12, inf = x.inf, ra = x.ra, until = x.until || 85;
  let nw = hv('mf') + hv('st') + hv('ppf') + hv('epf'), sip = sip0, age = x.age;
  const corpus = A => { const c = x.cost * 12 * Math.pow(1 + inf, A - x.age), N = until - A, g = (1 + inf) / (1 + ra); return Math.abs(ra - inf) < 1e-6 ? c * N : c * (1 - Math.pow(g, N)) / (ra - inf); };
  for (let m = 1; m <= (70 - x.age) * 12; m++) { if (!noStep && m > 1 && (m - 1) % 12 === 0) sip *= 1 + (x.step || 0); nw = nw * (1 + rb) + sip + fixed;
    if (m % 12 === 0) { age = x.age + m / 12; if (nw >= corpus(age)) return { age, nw, need: corpus(age) }; } }
  return { age: null, need: corpus(70) };
}
function viewRetireAge() {
  if (!state.data) return ''; const { x } = retireInputs(), a = retireAgeCalc(0), b = retireAgeCalc(5000), c = retireAgeCalc(10000);
  const yr = r => r.age ? `${r.age} <span class="small muted">(${new Date().getFullYear() + r.age - x.age})</span>` : 'after 70';
  return `<section class="sec box"><div class="sec-h"><h3>Retirement age check</h3><span class="small muted">today’s plan</span></div>
    <div class="kv"><span>You could stop working at<br><span class="small muted">money lasts to ${x.until || 85} for ${inr(x.cost)} a month in today’s ₹</span></span><b class="num ${a.age && a.age <= (x.retire || 60) ? 'good' : 'warn'}">${yr(a)}</b></div>
    <div class="kv"><span>If SIPs never go up<br><span class="small muted">same amount every year</span></span><b class="num ${(() => { const z = retireAgeCalc(0, true); return z.age && z.age <= (x.retire || 60) ? 'good' : 'bad'; })()}">${yr(retireAgeCalc(0, true))}</b></div>
    <div class="kv"><span>With ₹5,000 more SIP a month</span><b class="num">${yr(b)}${a.age && b.age && a.age - b.age > 0 ? ` <span class="small good">${a.age - b.age} yr earlier</span>` : ''}</b></div>
    <div class="kv"><span>With ₹10,000 more SIP a month</span><b class="num">${yr(c)}${a.age && c.age && a.age - c.age > 0 ? ` <span class="small good">${a.age - c.age} yr earlier</span>` : ''}</b></div>
    <p class="small muted" style="margin:8px 0 0">Counts funds, stocks, PPF and EPF today, plus your SIPs (+${Math.round((x.step || 0) * 100)}% a year), PPF and EPF each month – not the emergency fund or bonus money. At ${Math.round(x.rb * 100)}% before and ${Math.round(x.ra * 100)}% after retiring, ${Math.round(x.inf * 100)}% inflation. Change these in “Change plan” above.</p></section>`;
}

/* ======================================================================
   Insurance gap check: cover needed now vs after a child / home loan / car loan
   ====================================================================== */
function lifeGet() { return Object.assign({ childYear: '', kids: 1, homeLoan: 4800000, carLoan: 590000, edu: 2500000 }, (state.docs.profile || {}).life || {}, state.lifeDraft || {}); }
function viewCoverGap() {
  const p = state.docs.profile || {}, xc = excelCover(), L = lifeGet(), net = netPay(), yearly = isFinite(net) ? net * 12 : 0, loansNow = n(kpis().loans_owed) || 0;
  const life = Number(p.lifeCover) || (xc && xc.life) || 0, health = Number(p.healthCover) || (xc && xc.health) || 0;
  const rows = [
    ['Today', yearly * 10 + loansNow, 500000, 'you + wife'],
    [`With ${L.kids} child${L.kids > 1 ? 'ren' : ''}${L.childYear ? ' (from ' + L.childYear + ')' : ''}`, yearly * 10 + loansNow + L.edu * L.kids, 1000000, 'family floater + maternity'],
    ['With a home loan', yearly * 10 + L.homeLoan + L.carLoan + L.edu * L.kids, 1000000, 'add a super top-up for big bills'],
  ];
  return `<section class="sec box"><div class="sec-h"><h3>Cover as life changes</h3><span class="small muted">life ${inr(life)} · health ${inr(health)}</span></div>
    ${rows.map(([l, needL, needH, why]) => `<div class="brow"><div class="row"><span><b>${esc(l)}</b><br><span class="small muted">life need ${inr(Math.round(needL / 100000) * 100000)} · health ${inr(needH)}+ (${esc(why)})</span></span>
      <span class="num small"><span class="${life >= needL ? 'good' : 'bad'}">${life >= needL ? 'life ✓' : 'life short ' + inr(Math.round((needL - life) / 100000) * 100000)}</span><br><span class="${health >= needH ? 'good' : 'bad'}">${health >= needH ? 'health ✓' : 'health short'}</span></span></div></div>`).join('')}
    <p class="small muted" style="margin:6px 0 8px">Life need = 10 × yearly take-home + loans + child education (${inr(L.edu)} each). When a child is planned, check maternity cover in the health policy 2–3 years ahead (waiting period), and add a ₹25–50L super top-up – it’s cheap. Buy more term cover <b>before</b> a home loan; banks will push their own costlier policy.</p>
    <div class="row2"><div><label class="f" for="cg-kid">Child planned (year)</label><input class="inp num" id="cg-kid" inputmode="numeric" value="${esc(L.childYear)}" placeholder="e.g. 2028"></div><div><label class="f" for="cg-kids">Children</label><input class="inp num" id="cg-kids" inputmode="numeric" value="${L.kids}"></div></div>
    <div class="row2"><div><label class="f" for="cg-home">Home loan later (₹)</label><input class="inp num" id="cg-home" inputmode="numeric" value="${L.homeLoan}"></div><div><label class="f" for="cg-edu">Education per child (₹)</label><input class="inp num" id="cg-edu" inputmode="numeric" value="${L.edu}"></div></div>
    <button class="secondary" id="cg-save">Save</button><p class="small muted" style="margin:6px 0 0">You get a reminder every January to review cover.</p></section>`;
}
function bindCoverGap() { const $ = id => document.getElementById(id); if (!$('cg-save')) return;
  [['cg-kids', 'kids'], ['cg-home', 'homeLoan'], ['cg-edu', 'edu']].forEach(([id, k]) => liveType(id, v => { state.lifeDraft = Object.assign({}, state.lifeDraft, { [k]: numOf(v) }); }));
  $('cg-save').onclick = async () => { const v = id => Number(String($(id).value).replace(/[,₹\s]/g, '')) || 0;
    const life = Object.assign(lifeGet(), { childYear: $('cg-kid').value.replace(/\D/g, ''), kids: Math.max(0, v('cg-kids')), homeLoan: v('cg-home'), edu: v('cg-edu') });
    const old = state.docs.profile; state.lifeDraft = null; state.docs.profile = Object.assign({}, Array.isArray(old) ? {} : old || {}, { life }); render();
    try { await saveDoc('profile', 'Insurance: life events'); toast('Saved'); } catch (e) { state.docs.profile = old; toast(e.message || 'Couldn’t reach GitHub'); render(); } }; }

/* ======================================================================
   Sinking funds: money for costs you know are coming (Diwali, birthdays, trips) – a little each month
   ====================================================================== */
const SINK_IDEAS = [['Diwali & festivals', 25000, 10], ['Birthdays & gifts', 15000, 12], ['Trip', 40000, 5], ['Phone / gadget', 30000, 9], ['Vehicle service & insurance', 15000, 7]];
function sinkCalc(f) { const d = pDate(f.due), now = new Date(); let m = d ? (d.getFullYear() - now.getFullYear()) * 12 + d.getMonth() - now.getMonth() : 12; if (m < 1) m = 1;
  const left = Math.max(0, (Number(f.target) || 0) - (Number(f.saved) || 0)); return { m, left, monthly: Math.ceil(left / m / 100) * 100, pct: f.target ? Math.min(1, (Number(f.saved) || 0) / f.target) : 0, d }; }



/* ======================================================================
   Monthly money date: a 10-minute guided review on the 1st, one step at a time
   ====================================================================== */
const MD_STEPS = [
  ['report', 'Read last month', 'Open the monthly report: income, spending against the plan, what was saved.', 'report'],
  ['wallet', 'Check the Wallet Score', 'Which wallet lost points? That’s this month’s focus.', 'wallet'],
  ['moneyin', 'Move extra money', 'Bonus or class money that came in: tax share aside, emergency fund, invest. Tick it as moved.', 'moneyin'],
  ['jars', 'Look at your goals', 'Emergency fund, education, car, house – is each one on track?', 'goals'],
  ['caps', 'Cards and family vs limits', 'Card bills and family money against their caps – adjust a cap only if it’s really needed.', 'mplan'],
  ['cal', 'This month’s dates', 'Glance at the bill-pay calendar so nothing surprises you.', 'paycal'],
  ['change', 'Pick one change', 'One small, concrete change for this month – write it down.', null]];
function mdState(ym) { const p = state.docs.profile || {}; return Object.assign({ done: [], note: '' }, ((p.moneyDate || {})[ym]) || {}); }
function homeMoneyDateCard() { const d = new Date(); if (d.getDate() > 7) return ''; const ym = ymKey(d), s2 = mdState(ym); if (s2.done.length >= MD_STEPS.length) return '';
  return `<button class="strip" data-gotab="moneydate"><span class="strip-i">☕</span><span class="strip-t"><span>Monthly check – 10 minutes</span><b class="num">${s2.done.length} of ${MD_STEPS.length} done</b></span><span class="chev">›</span></button>`; }
function viewMoneyDate() {
  const ym = ymKey(new Date()), s2 = mdState(ym), i = Math.min(MD_STEPS.length - 1, state.mdStep != null ? state.mdStep : Math.max(0, MD_STEPS.findIndex(x => !s2.done.includes(x[0])))), st = MD_STEPS[i];
  const prevNote = (() => { const d = new Date(); return mdState(ymKey(new Date(d.getFullYear(), d.getMonth() - 1, 1))).note; })();
  return `<section class="hero"><p class="hero-k" style="margin-top:0">Monthly check · ${MONF[new Date().getMonth()]}</p><h2 class="hero-v num">${s2.done.length} / ${MD_STEPS.length}</h2>
      <div class="meter thin"><i style="width:${(s2.done.length / MD_STEPS.length * 100).toFixed(0)}%"></i></div>${prevNote ? `<p class="hero-s" style="margin:6px 0 0">Last month’s change: “${esc(prevNote)}”</p>` : ''}</section>
    <section class="card"><p class="small muted" style="margin:0">Step ${i + 1} of ${MD_STEPS.length}</p><h2 style="margin:4px 0 6px">${esc(st[1])}</h2><p style="margin:0 0 10px">${esc(st[2])}</p>
      ${st[3] ? `<button class="secondary" data-gotab="${st[3]}">Open ${esc(TITLES[st[3]] || st[1])}</button>` : `<textarea class="inp" id="md-note" rows="3" placeholder="e.g. Move Swiggy to the HSBC card; no Amazon until the 20th">${esc(s2.note)}</textarea>`}
      <button class="primary" id="md-done">${s2.done.includes(st[0]) ? 'Done ✓ – next' : 'Mark done'}</button>
      <div class="row2"><button class="secondary" id="md-back" ${i === 0 ? 'disabled' : ''} style="margin:0">‹ Back</button><button class="secondary" id="md-skip" ${i === MD_STEPS.length - 1 ? 'disabled' : ''} style="margin:0">Skip ›</button></div></section>
    <section class="sec box">${MD_STEPS.map((x, k) => `<div class="kv"><span>${s2.done.includes(x[0]) ? '✅' : '⬜'} ${esc(x[1])}</span>${k === i ? '<span class="small muted">now</span>' : ''}</div>`).join('')}</section>`;
}
function bindMoneyDate() {
  const $ = id => document.getElementById(id), ym = ymKey(new Date());
  const cur = () => { const s2 = mdState(ym); return Math.min(MD_STEPS.length - 1, state.mdStep != null ? state.mdStep : Math.max(0, MD_STEPS.findIndex(x => !s2.done.includes(x[0])))); };
  if ($('md-back')) $('md-back').onclick = () => { state.mdStep = Math.max(0, cur() - 1); render(); };
  if ($('md-skip')) $('md-skip').onclick = () => { state.mdStep = Math.min(MD_STEPS.length - 1, cur() + 1); render(); };
  if ($('md-done')) $('md-done').onclick = async () => { const i = cur(), s2 = mdState(ym), id = MD_STEPS[i][0]; if (!s2.done.includes(id)) s2.done.push(id); if ($('md-note')) s2.note = $('md-note').value.trim();
    const old = state.docs.profile, md = Object.assign({}, (old || {}).moneyDate || {}); md[ym] = s2; Object.keys(md).sort().slice(0, -12).forEach(k => delete md[k]);
    state.docs.profile = Object.assign({}, Array.isArray(old) ? {} : old || {}, { moneyDate: md }); state.mdStep = i < MD_STEPS.length - 1 ? i + 1 : i; render();
    if (s2.done.length === MD_STEPS.length) toast('Money date done – see you next month');
    try { await saveDoc('profile', 'Money date'); } catch (e) { state.docs.profile = old; toast(e.message || 'Couldn’t reach GitHub'); render(); } };
}

/* ======================================================================
   Search on Home: type anything – a screen, a word like "emi", "cibil", "netflix" – and go straight there
   ====================================================================== */
const SEARCH_WORDS = {
  loans: 'emi loan credit saison foreclose prepay', credit: 'cibil score credit report', pfedit: 'pf epf ppf passbook eps', moneyin: 'bonus class remitly extra income split tds',
  subplan: 'netflix prime hotstar crunchyroll zee5 ott subscription renew', subcheck: 'subscription app store play charges', ccards: 'card credit card hsbc icici coral amazon limit statement due',
   tax: 'tax 80c 80d deduction', regime: 'advance tax old new regime itr', gains: 'capital gains stcg ltcg sell profit', rent: 'rent receipt hra',
  rentplan: 'rent landlord agreement hike renewal', car: 'car xuv vehicle down payment', homeloan: 'house home flat property home loan', 
   goals: 'goal target', sips: 'sip mutual fund monthly invest', holdings: 'fund stock share portfolio groww holdings gain',
  dips: 'dip fall crash drop market', fundrev: 'fund review switch performance returns', wrapped: 'year summary fy wrapped recap', report: 'pdf report monthly email',
  paycal: 'calendar due dates bills dates', famtx: 'family parents transfer mother father', whatif: 'simulate what if slider', 
  salary: 'payslip salary pay', earned: 'lifetime earnings total salary', worth: 'net worth assets total', tx: 'transactions payments search history', add: 'add expense spend cash entry',
  sort: 'upi categorise category', newpay: 'new payee upi', cover: 'insurance term health cover mediclaim', lic: 'lic policy endowment maturity', 
  moneydate: 'monthly review checklist money date', mplan: 'safe to spend today daily plan budget next month cushion spare', budget: 'limits budget plan', future: 'retirement retire corpus age fire',
  coaching: 'classes coaching receipts part time', documents: 'passport documents aadhaar pan', emergency: 'emergency info nominee family', bills: 'bills electricity wifi mobile recharge',
  wallet: 'wallet score indwallet life stage 50 30 20 needs wants savings rate band pillar', yearplan: 'year plan 2027 targets goals scorecard resolution', specstocks: 'speculative penny stocks loss alstone hathway franklin axita sell tax loss', sipgrow: 'sip step up stepup increase every april 10% grow plan', holidays: 'holidays holiday list leave plan vacation festival screenshot calendar reminder sankranti',  stockwatch: 'stock watch suspended penny warning red flag fall',    ask: 'ask question how much spent on payee search answer', balance: 'bank balance low cash flow forecast dip salary day by day', whyover: 'why over limit overspent budget one-off double payment plan',   invest: 'investments overview nifty', mix: 'rebalance allocation large mid small',
  dupes: 'duplicate double', shared: 'owe owed split friends', nospend: 'no spend streak',  afford: 'afford buy emi purchase', money: 'spending expenses categories',
    restore: 'backup restore', check: 'data health problems', coverage: 'statements missing upload drive', settings: 'settings token github notifications',
  divs: 'dividend', overlap: 'overlap common stocks', alerts: 'price alert', others: 'fd nps sgb gold fixed deposit joint account idfc balance emergency savings account', trade: 'buy sell redeem', import: 'import groww file', yearend: 'march year end checklist' };
function searchScreens(q) {
  const w = String(q || '').toLowerCase().trim().split(/\s+/).filter(Boolean); if (!w.length) return [];
  const skip = new Set(['sheet', 'more', 'homeedit']);
  return Object.entries(TITLES).filter(([t]) => !skip.has(t) && (!isViewer() || viewerMay(t))).map(([t, title]) => {
    const tl = title.toLowerCase(), hay = `${tl} ${t} ${SEARCH_WORDS[t] || ''}`;
    const words = hay.split(/[^a-z0-9₹]+/).filter(Boolean); if (!w.every(x => words.some(y => y.startsWith(x)))) return null;     // each typed word starts a word – “rent” doesn’t match “parents”
    const first = w[0], sc = tl === w.join(' ') ? 100 : tl.startsWith(first) ? 60 : tl.split(/\W+/).some(x => x.startsWith(first)) ? 45 : (SEARCH_WORDS[t] || '').split(' ').includes(first) ? 40 : 20;
    return { t, title, sc };
  }).filter(Boolean).sort((a, b) => b.sc - a.sc || a.title.length - b.title.length);
}
function homeSearchBox() {
  return `<div class="hsearch" style="position:relative;margin:0 0 12px"><input class="inp" id="hs-q" type="search" enterkeyhint="go" placeholder="🔍 Search or ask – rent, sip, “swiggy last month”…" autocomplete="off" style="margin:0">
    <div id="hs-res" style="display:none;margin-top:6px"></div></div>`;
}
function bindHomeSearch() {
  const q = document.getElementById('hs-q'), res = document.getElementById('hs-res'); if (!q) return; let timer = null;
  const go = t => { if (!t) return; state.tab = t; state.homeQ = ''; state.searchOpen = false; window.scrollTo(0, 0); render(); };
  const show = () => { clearTimeout(timer); const hits = searchScreens(q.value), ans = askLooksLike(q.value) ? askAnswerHtml(q.value, true) : '';
    if (!q.value.trim()) { res.style.display = 'none'; res.innerHTML = ''; return; }
    res.style.display = ''; res.innerHTML = ans + (hits.length ? `<div class="group">${hits.slice(0, 6).map((h, i) => `<button class="navrow" data-hs="${h.t}"><span class="nt">${esc(h.title)}${i === 0 ? ' <span class="small muted">· Enter</span>' : ''}</span><span class="chev">›</span></button>`).join('')}</div>`
      : (ans ? '' : '<p class="small muted" style="margin:4px">Nothing matches – try another word.</p>'));
    res.querySelectorAll('[data-hs]').forEach(b => b.onclick = () => go(b.dataset.hs));
    if (!ans && hits.length === 1 && q.value.trim().length >= 3) timer = setTimeout(() => go(hits[0].t), 700);       // only one screen fits: go there by itself
  };
  q.oninput = show;
  q.onkeydown = e => { if (e.key === 'Escape' && state.searchOpen) { state.searchOpen = false; render(); return; } if (e.key === 'Enter') { e.preventDefault(); if (askLooksLike(q.value)) { state.askQ = q.value; go('ask'); return; } const h = searchScreens(q.value); if (h.length) go(h[0].t); } };
}

const HELP = {"specstocks": ["Shares under ₹20 or down more than 60%: what you put in, what they are worth, the loss you would book if you sold, and what the money could earn in a dividend stock instead."], "sipgrow": ["See what raising your SIP every April does over the years compared with keeping it the same."], "holidays": ["Connect Google Calendar once and each saved holiday gets its reminder there by itself."], "home": ["Money in your banks, this month's budget and spending, the four wallets and your Wallet Score, and a short “Today” list of only the 2–3 things that need you now (money to move, next month’s cushion, routine)."], "worth": ["Everything you own minus what you owe: banks, EPF, PPF, funds, stocks, FDs, loans and card dues."], "salary": ["Each payslip month by month: gross, deductions, net take-home, and every earning and deduction line."], "earned": ["All take-home pay since your first payslip, by financial year, how much of it you kept (funds, PPF, LIC, banks) and your 6-month average spend by category."], "tools": ["Every screen in the app grouped (Spending, Investments, Salary, Look back, Safety, Plan ahead, Tax, Life, App) with a search box."], "money": ["This month’s income and expenses by category with bars, against your plan."], "mplan": ["Next-month cushion (is next month already paid for?), this week’s spending, family money, then every bucket of the month: rent, insurance, EMI, cards, other spending, SIPs, PPF, emergency fund – planned vs done."], "budget": ["Your monthly limits per category and savings target, worked out from take-home pay."], "moneyin": ["Project bonus and class payments: how much to keep for tax, how much goes to the emergency fund, how much to invest, and what’s free – with a “moved” tick per payment."], "tx": ["Every bank, card and phone entry with search and filters by type, year, month and category."], "add": ["Add a cash or card spend on the phone: type it, paste a bank SMS, or say it."], "spends": ["Who you paid the most in a month."], "bills": ["Monthly and yearly bills with paid / due status, matched automatically against the bank."], "subcheck": ["Your ad-free subscription plan (Netflix, Prime, Hotstar, Crunchyroll…) and subscriptions found in the bank."], "subplan": ["Each service, plan, cost, renewal date and the card it’s paid on."], "nospend": ["A calendar of days with no day-to-day spending and your current streak."], "shared": ["Who owes you and whom you owe."], "sort": ["UPI payments still in “UPI – Other”: pick categories for all of them and save once."], "recat": ["Move any transaction to another category; the change is sent to Excel."], "dupes": ["Pairs with the same amount within 2 days where one is a phone entry."], "loans": ["Every loan with EMI, EMIs left and amount owed; early-closure calculator."], "ccards": ["Each card’s limit, monthly spending limit, fixed bills on it, tips, due date and card use for your credit score (keep under 10% on the statement day)."], "famtx": ["This month’s family transfers against your limit, and who received how much (6-month average)."], "afford": ["Pay now vs EMI for a planned purchase, and what it does to the month."], "wallet": ["INDwallet’s Wallet Score from your real data: Income, Spend, Invest and Grow pillars, two measures each (75+ is a Wealth Builder)."], "yearplan": ["A handful of targets for the year – net worth, emergency fund, savings rate, CIBIL, monthly spending and risky stocks to exit – pre-filled from your forecast."], "stockwatch": ["Every stock you hold, checked for no trades (suspended), price under ₹10, or more than 40% below what you paid."], "ask": ["Type a question like “how much on swiggy in october” or “card bills this year vs last year”."], "balance": ["Your bank balance for every day until a week after the next salary: rent, SIPs, bills, EMI and card bills on their dates, plus your usual day-to-day spending."], "whyover": ["Which categories went past your plan this month, which payments were one-offs (big and unusual, or paid twice), and what you'd have spent without them."], "invest": ["All investments, gain/loss, investing per month, SIP plan, fund mix by company size and your return vs Nifty 50."], "holdings": ["Each holding: invested (oldest-first / FIFO cost, like Groww), value today and unrealised gain."], "sips": ["SIPs and PPF each month with paid / due status matched from the bank."], "trade": ["Record a fund or stock buy or sell, including bonus/split shares."], "pfedit": ["EPF + EPS and PPF balances from your passbook."], "others": ["Anything not in other lists: FDs, NPS, gold bonds, typed savings accounts (e.g."], "mix": ["Equity funds by company size against a target mix."], "alerts": ["Long-term gain watch and your own price alerts."], "dips": ["How far each fund is below its 3-month high, against your lines (watch −7%, buy extra −10%)."], "fundrev": ["Each fund’s 1, 3 and 5-year return vs a matching index fund, with Keep / Watch / Switch candidate."], "gains": ["Realised gains per financial year, short and long term, printable."], "overlap": ["Shared stocks between your funds (updated every Monday)."], "divs": ["Dividends received by year and company."], "import": ["Bring in a Groww holdings file."], "tax": ["80C, 80D, interest and dividends for the year."], "regime": ["Old vs new regime for this year and the advance-tax schedule."], "rent": ["Monthly rent receipts for HRA, printable."], "yearend": ["Advance tax, PPF minimum, tax-free gains, papers to keep – with days left to 31 March."], "future": ["Projection to 60, corpus needed, path chart and the retirement age check (earliest age to stop working, and with ₹5k/₹10k more SIP)."], "goals": ["Each goal (car, emergency fund…) with target, date, monthly amount and whether you’ll make it."], "whatif": ["Sliders for salary hike, rent, SIPs, family money, card spending and extra money saved – see spare money, savings rate and net worth change."], "car": ["XUV 3XO: EMI, interest, down-payment goal, affordability rules (20/4/10), running cost and when to buy."], "homeloan": ["How big a home loan banks would give in your buying year, the EMI room after the car, and cash needed for a target price."], "cover": ["Life and health cover from Excel against what you need today, with a child and with a home loan."], "lic": ["Premiums, maturity and the real return of the LIC policy."], "credit": ["CIBIL history, next free check, old loans showing Closed, card use per card."], "rentplan": ["Rent, agreement renewal, effect of a 5/10/15% hike, and rent paid this financial year."], "emergency": ["What your family needs if something happens: banks, policies, investments, contacts (last 4 digits only)."], "documents": ["Where each important document is kept and when it expires."], "moneydate": ["A 10-minute guided review in 7 steps on the 1st: report, health score, extra money, jars, cards & family, dates, one change."], "paycal": ["Every due date of the month on one grid: rent, SIPs, PPF, bills, cards, EMI, subscriptions, salary."], "report": ["A printable report of any month, plus the PDFs emailed on the 1st."], "wrapped": ["Your April–March year: earned, spent, saved, savings rate, lightest/heaviest month, top spends and payees."], "coaching": ["Part-time jobs: expected vs received, months paid, this financial year."], "coverage": ["Which months have every bank statement and payslip."], "check": ["Things to fix in the data: missing prices, uncategorised spending, old statements."], "restore": ["Back up lists, cards, loans, plans and settings; restore from a dated backup."], "more": ["Coaching receipts and links to the planning screens."]};

Object.assign(HELP, { subs: HELP.subcheck, newpay: HELP.sort, review: ['The month in review: spent, over/under the limit, biggest categories and changes.', 'Also reachable from Monthly report.'], routine: HELP.routine || ['Monthly chores – most tick themselves.', ''], alertset: ['Choose which phone alerts you get, and quiet hours when nothing is sent (alerts wait until the morning).', 'Untick a type to stop it.'] });
function helpPanel() {
  const h = state.helpOpen && HELP[state.tab]; if (!h) return '';
  return `<section class="sec box" style="border:1px solid var(--blue1)"><div class="sec-h"><h3>❓ ${esc(TITLES[state.tab] || '')}</h3><button class="edit-btn" id="help-x">Close</button></div><p class="small" style="margin:0">${esc(h[0])}</p>${h[1] ? `<p class="small muted" style="margin:6px 0 0"><b>How to use:</b> ${esc(h[1])}</p>` : ''}</section>`;
}
document.addEventListener('click', e => { if (e.target && e.target.id === 'help-x') { state.helpOpen = false; render(); } });
/* Home banner when Excel hasn't sent data for 3+ days – don't decide on old numbers */
function staleBanner() {
  const k = kpis(), last = pDate((state.data && state.data.pushedAt) || k.as_of); if (!last) return '';
  const days = Math.floor((Date.now() - last.getTime()) / DAY); if (days < 3) return '';
  return `<section class="sec box" style="border:1px solid var(--warn);background:rgba(183,121,31,.12)"><p style="margin:0"><b>⚠ Data is ${days} days old</b></p><p class="small" style="margin:4px 0 0">Excel last sent figures on ${esc(fDay(last))}. Open Excel on the PC (or check the daily task) and upload any new statements before deciding anything from these numbers.</p></section>`;
}
/* Alert settings: each kind of phone alert on/off, and quiet hours (saved in app/profile.json → alertPrefs; the alert job reads it) */
const ALERT_KINDS = [['mymoney-moneyin', 'Money in – bonus / class split'], ['mymoney-ask', 'UPI over ₹3,000 needs a category'], ['mymoney-family', 'Family money over the limit'], ['mymoney-dip', 'Price drops'],
  ['mymoney-week', 'Sunday weekly check'], ['mymoney-dates', 'Coming-up dates (cards, renewals, warranty, money date…)'], ['mymoney-store', 'App Store / Play charges'], ['mymoney-ltg', 'Long-term gain dates'],
  ['mymoney-loanfree', 'A loan finished'], ['mymoney-subs', 'Yearly subscriptions check'], ['mymoney-budget', 'Budget, unusual spends and over-limit alerts'], ['mymoney-price', 'Your price alerts'], ['mymoney-due', 'Bills and SIPs due'], ['mymoney-low', 'Low balance before a payment'], ['mymoney-month', 'Monthly and yearly summaries']];
function alertPrefs() { return Object.assign({ off: [], quietFrom: 22, quietTo: 8 }, (state.docs.profile || {}).alertPrefs || {}); }
function viewAlertSet() {
  const a = alertPrefs(), hrs = [...Array(24).keys()], lab = h => `${(h % 12) || 12} ${h < 12 ? 'am' : 'pm'}`;
  return `<section class="card"><h2 style="margin-top:0">Phone alerts</h2><p class="small muted" style="margin:0 0 8px">Untick what you don’t want. Alerts that come in quiet hours wait and arrive together afterwards.</p>
    ${ALERT_KINDS.map(([k, l]) => `<label class="tick" style="display:flex;gap:10px;align-items:center;padding:6px 0"><input type="checkbox" data-al="${k}" ${a.off.includes(k) ? '' : 'checked'}> ${esc(l)}</label>`).join('')}
    <div class="row2" style="margin-top:8px"><div><label class="f" for="al-from">Quiet from</label><select class="inp" id="al-from">${hrs.map(h => `<option value="${h}" ${h === a.quietFrom ? 'selected' : ''}>${lab(h)}</option>`).join('')}</select></div>
      <div><label class="f" for="al-to">until</label><select class="inp" id="al-to">${hrs.map(h => `<option value="${h}" ${h === a.quietTo ? 'selected' : ''}>${lab(h)}</option>`).join('')}</select></div></div>
    <button class="primary" id="al-save">Save</button></section>`;
}
function bindAlertSet() { const $ = id => document.getElementById(id); if (!$('al-save')) return;
  $('al-save').onclick = async () => { const off = [...document.querySelectorAll('[data-al]')].filter(c => !c.checked).map(c => c.dataset.al);
    const old = state.docs.profile; state.docs.profile = Object.assign({}, Array.isArray(old) ? {} : old || {}, { alertPrefs: { off, quietFrom: Number($('al-from').value), quietTo: Number($('al-to').value) } }); render();
    try { await saveDoc('profile', 'Alert settings'); toast('Saved'); } catch (e) { state.docs.profile = old; toast(e.message || 'Couldn’t reach GitHub'); render(); } }; }


/* ======================================================================
   Charts: small SVG helpers + a chart block for many screens (CHARTS[tab] is drawn above the screen)
   ====================================================================== */
const CPAL = ['#4b7fbf', '#3fb68b', '#e0a43a', '#b07ad9', '#e06a6a', '#4fb3c8', '#9aa7b8', '#c98b5a', '#7aa35a', '#d97ab0'];
const kfmt = v => { const a = Math.abs(v); return (v < 0 ? '−' : '') + (a >= 1e7 ? (a / 1e7).toFixed(1) + 'Cr' : a >= 1e5 ? (a / 1e5).toFixed(1) + 'L' : a >= 1e3 ? Math.round(a / 1e3) + 'k' : Math.round(a)); };
const cbox = (title, body, note) => `<section class="sec box chart"><div class="sec-h"><h3>${title}</h3></div>${body}${note ? `<p class="small muted" style="margin:6px 0 0;font-size:11px">${note}</p>` : ''}</section>`;
function cDonut(items, center, sub) {
  items = items.filter(x => x[1] > 0); const T = items.reduce((a, x) => a + x[1], 0); if (!T) return '';
  let a0 = -Math.PI / 2; const P = (a, r) => `${(60 + r * Math.cos(a)).toFixed(2)},${(60 + r * Math.sin(a)).toFixed(2)}`;
  const arcs = items.map((x, k) => { const a1 = a0 + x[1] / T * Math.PI * 2 - 1e-4, big = a1 - a0 > Math.PI ? 1 : 0, d = `M${P(a0, 54)} A54,54 0 ${big} 1 ${P(a1, 54)} L${P(a1, 34)} A34,34 0 ${big} 0 ${P(a0, 34)} Z`; a0 = a1 + 1e-4; return `<path d="${d}" fill="${x[2] || CPAL[k % CPAL.length]}"/>`; }).join('');
  const leg = items.map((x, k) => `<div style="display:flex;align-items:center;gap:6px;margin:2px 0"><i style="width:9px;height:9px;border-radius:2px;background:${x[2] || CPAL[k % CPAL.length]};flex:none"></i><span style="flex:1;overflow:hidden;white-space:nowrap;text-overflow:ellipsis">${esc(x[0])}</span><b class="num">${kfmt(x[1])}</b><span class="muted" style="width:32px;text-align:right">${Math.round(x[1] / T * 100)}%</span></div>`).join('');
  return `<div style="display:flex;gap:12px;align-items:center"><svg viewBox="0 0 120 120" width="118" height="118" style="flex:none">${arcs}<text x="60" y="58" text-anchor="middle" font-size="12" font-weight="700" fill="currentColor">${esc(center || kfmt(T))}</text><text x="60" y="72" text-anchor="middle" font-size="8.5" fill="currentColor" opacity=".65">${esc(sub || '')}</text></svg><div style="flex:1;font-size:12px;min-width:0">${leg}</div></div>`;
}
function cHBars(items, opt = {}) {
  items = items.filter(x => x[1] > 0); if (!items.length) return ''; const mx = Math.max(...items.map(x => Math.max(x[1], x[3] || 0)));
  return items.map((x, k) => `<div style="margin:6px 0"><div style="display:flex;justify-content:space-between;font-size:12px;gap:8px"><span style="overflow:hidden;white-space:nowrap;text-overflow:ellipsis">${esc(x[0])}</span><b class="num">${opt.fmt ? opt.fmt(x[1]) : inr(x[1])}${x[3] != null ? `<span class="muted" style="font-weight:400"> / ${opt.fmt ? opt.fmt(x[3]) : inr(x[3])}</span>` : ''}</b></div>
    <div style="position:relative;height:9px;border-radius:5px;background:var(--hair,#2a2f36);margin-top:3px;overflow:hidden"><i style="position:absolute;left:0;top:0;bottom:0;width:${(x[1] / mx * 100).toFixed(1)}%;background:${x[2] || (x[3] != null && x[1] > x[3] ? 'var(--bad)' : CPAL[k % CPAL.length])}"></i>${x[3] != null ? `<i style="position:absolute;top:-2px;bottom:-2px;width:2px;left:${(x[3] / mx * 100).toFixed(1)}%;background:currentColor;opacity:.7"></i>` : ''}</div></div>`).join('');
}
function cStack(items, total) {
  items = items.filter(x => x[1] > 0); const T = total || items.reduce((a, x) => a + x[1], 0); if (!T) return '';
  return `<div style="display:flex;height:18px;border-radius:9px;overflow:hidden;margin:4px 0 6px">${items.map((x, k) => `<i title="${esc(x[0])} ${inr(x[1])}" style="width:${(x[1] / T * 100).toFixed(2)}%;background:${x[2] || CPAL[k % CPAL.length]}"></i>`).join('')}</div>
    <div style="display:flex;flex-wrap:wrap;gap:4px 12px;font-size:11px">${items.map((x, k) => `<span><i style="display:inline-block;width:8px;height:8px;border-radius:2px;background:${x[2] || CPAL[k % CPAL.length]}"></i> ${esc(x[0])} <b class="num">${kfmt(x[1])}</b></span>`).join('')}</div>`;
}
function cBars(labels, series, opt = {}) {       // vertical bars; series: [[name, values[], colour]], grouped side by side or stacked
  const n2 = labels.length; if (!n2) return ''; const H = 110, W = 300, gw = (W - 30) / n2;
  const tot = i => opt.stack ? series.reduce((a, s) => a + Math.max(0, s[1][i] || 0), 0) : Math.max(...series.map(s => s[1][i] || 0));
  const mx = Math.max(1, ...labels.map((_, i) => tot(i)), opt.line || 0), y = v => H - v / mx * (H - 12);
  let bars = '';
  labels.forEach((l, i) => { const x0 = 28 + i * gw; let acc = 0;
    series.forEach((s, j) => { const v = Math.max(0, s[1][i] || 0); if (!v) return;
      if (opt.stack) { bars += `<rect x="${(x0 + gw * .15).toFixed(1)}" y="${y(acc + v).toFixed(1)}" width="${(gw * .7).toFixed(1)}" height="${(y(acc) - y(acc + v)).toFixed(1)}" fill="${s[2] || CPAL[j % CPAL.length]}"/>`; acc += v; }
      else { const bw = gw * .8 / series.length; bars += `<rect x="${(x0 + gw * .1 + j * bw).toFixed(1)}" y="${y(v).toFixed(1)}" width="${(bw - 1).toFixed(1)}" height="${(H - y(v)).toFixed(1)}" rx="1.5" fill="${s[2] || CPAL[j % CPAL.length]}"/>`; } });
    bars += `<text x="${(x0 + gw / 2).toFixed(1)}" y="${H + 10}" text-anchor="middle" font-size="7.5" fill="currentColor" opacity=".7">${esc(l)}</text>`; });
  const grid = [0.5, 1].map(f => `<line x1="26" x2="${W}" y1="${y(mx * f).toFixed(1)}" y2="${y(mx * f).toFixed(1)}" stroke="currentColor" opacity=".12"/><text x="0" y="${(y(mx * f) + 3).toFixed(1)}" font-size="7" fill="currentColor" opacity=".6">${kfmt(mx * f)}</text>`).join('');
  const line = opt.line ? `<line x1="26" x2="${W}" y1="${y(opt.line).toFixed(1)}" y2="${y(opt.line).toFixed(1)}" stroke="var(--warn)" stroke-dasharray="4 3"/><text x="${W}" y="${(y(opt.line) - 2).toFixed(1)}" text-anchor="end" font-size="7" fill="var(--warn)">${esc(opt.lineLabel || 'limit')}</text>` : '';
  const leg = series.length > 1 ? `<div style="display:flex;flex-wrap:wrap;gap:4px 12px;font-size:11px;margin-top:2px">${series.map((s, j) => `<span><i style="display:inline-block;width:8px;height:8px;border-radius:2px;background:${s[2] || CPAL[j % CPAL.length]}"></i> ${esc(s[0])}</span>`).join('')}</div>` : '';
  return `<svg viewBox="0 0 ${W} ${H + 14}" width="100%">${grid}${bars}${line}</svg>${leg}`;
}
function cLine(series, labels, opt = {}) {       // series: [[name, values[], colour, dashed]]
  const n2 = Math.max(...series.map(s => s[1].length)); if (n2 < 2) return ''; const H = 110, W = 300, all = series.flatMap(s => s[1]).filter(v => v != null && isFinite(v));
  const mx = Math.max(...all), mn = Math.min(0, ...all), x = i => 28 + i / (n2 - 1) * (W - 32), y = v => H - (v - mn) / (mx - mn || 1) * (H - 12);
  const paths = series.map((s, j) => `<polyline fill="none" stroke="${s[2] || CPAL[j % CPAL.length]}" stroke-width="2" ${s[3] ? 'stroke-dasharray="5 4"' : ''} points="${s[1].map((v, i) => v == null ? '' : `${x(i).toFixed(1)},${y(v).toFixed(1)}`).join(' ')}"/>`).join('');
  const grid = [0.5, 1].map(f => { const v = mn + (mx - mn) * f; return `<line x1="26" x2="${W}" y1="${y(v).toFixed(1)}" y2="${y(v).toFixed(1)}" stroke="currentColor" opacity=".12"/><text x="0" y="${(y(v) + 3).toFixed(1)}" font-size="7" fill="currentColor" opacity=".6">${kfmt(v)}</text>`; }).join('');
  const lab = labels ? [0, Math.floor((n2 - 1) / 2), n2 - 1].map(i => `<text x="${x(i).toFixed(1)}" y="${H + 10}" text-anchor="${i === 0 ? 'start' : i === n2 - 1 ? 'end' : 'middle'}" font-size="7.5" fill="currentColor" opacity=".7">${esc(labels[i] || '')}</text>`).join('') : '';
  const leg = series.length > 1 ? `<div style="display:flex;flex-wrap:wrap;gap:4px 12px;font-size:11px;margin-top:2px">${series.map((s, j) => `<span><i style="display:inline-block;width:12px;height:3px;background:${s[2] || CPAL[j % CPAL.length]};vertical-align:middle"></i> ${esc(s[0])}</span>`).join('')}</div>` : '';
  return `<svg viewBox="0 0 ${W} ${H + 14}" width="100%">${grid}${paths}${lab}</svg>${leg}`;
}
function cRing(pct, big, small, col, size = 120) {
  const p = Math.max(0, Math.min(1, pct)), r = 50, c = 2 * Math.PI * r;
  return `<svg viewBox="0 0 120 120" width="${size}" height="${size}" style="flex:none"><circle cx="60" cy="60" r="${r}" fill="none" stroke="currentColor" stroke-opacity=".12" stroke-width="12"/><circle cx="60" cy="60" r="${r}" fill="none" stroke="${col || 'var(--blue1)'}" stroke-width="12" stroke-linecap="round" stroke-dasharray="${(c * p).toFixed(1)} ${c.toFixed(1)}" transform="rotate(-90 60 60)"/><text x="60" y="58" text-anchor="middle" font-size="17" font-weight="700" fill="currentColor">${esc(big)}</text><text x="60" y="74" text-anchor="middle" font-size="9" fill="currentColor" opacity=".7">${esc(small || '')}</text></svg>`;
}
function cGauge(pct, mark, label) {
  const p = Math.max(0, Math.min(1, pct)), A = a => [60 + 48 * Math.cos(Math.PI * (1 - a)), 62 - 48 * Math.sin(Math.PI * (1 - a))], [x1, y1] = A(p), [mx, my] = A(mark || 0.1);
  const col = pct > .3 ? 'var(--bad)' : pct > (mark || .1) ? 'var(--warn)' : 'var(--good)';
  return `<svg viewBox="0 0 120 74" width="112"><path d="M12,62 A48,48 0 0 1 108,62" fill="none" stroke="currentColor" stroke-opacity=".12" stroke-width="10" stroke-linecap="round"/>${p > 0 ? `<path d="M12,62 A48,48 0 0 1 ${x1.toFixed(1)},${y1.toFixed(1)}" fill="none" stroke="${col}" stroke-width="10" stroke-linecap="round"/>` : ''}<circle cx="${mx.toFixed(1)}" cy="${my.toFixed(1)}" r="3" fill="currentColor"/><text x="60" y="58" text-anchor="middle" font-size="15" font-weight="700" fill="currentColor">${Math.round(pct * 100)}%</text><text x="60" y="72" text-anchor="middle" font-size="8" fill="currentColor" opacity=".7">${esc(label || '')}</text></svg>`;
}
function cRadar(parts) {
  const n2 = parts.length, R = 46, pt = (i, f) => [60 + R * f * Math.sin(2 * Math.PI * i / n2), 60 - R * f * Math.cos(2 * Math.PI * i / n2)];
  const grid = [0.33, 0.66, 1].map(f => `<polygon points="${parts.map((_, i) => pt(i, f).map(v => v.toFixed(1)).join(',')).join(' ')}" fill="none" stroke="currentColor" stroke-opacity=".15"/>`).join('');
  const shape = `<polygon points="${parts.map((q, i) => pt(i, Math.max(0.04, q[1])).map(v => v.toFixed(1)).join(',')).join(' ')}" fill="var(--blue1)" fill-opacity=".35" stroke="var(--blue1)" stroke-width="1.5"/>`;
  const lab = parts.map((q, i) => { const [x, y] = pt(i, 1.28); return `<text x="${x.toFixed(1)}" y="${(y + 3).toFixed(1)}" text-anchor="middle" font-size="7.5" fill="currentColor">${esc(q[0])}</text>`; }).join('');
  return `<svg viewBox="-34 -6 188 132" width="100%" style="max-width:340px;display:block;margin:auto">${grid}${shape}${lab}</svg>`;
}
function cJar(pct, label) {
  const p = Math.max(0, Math.min(1, pct)), top = 18, bot = 96, h = (bot - top) * p, col = p >= 1 ? 'var(--good)' : 'var(--blue1)';
  return `<svg viewBox="0 0 70 104" width="64" style="flex:none"><defs><clipPath id="jc${label}"><path d="M14,18 Q12,22 12,30 L12,90 Q12,98 20,98 L50,98 Q58,98 58,90 L58,30 Q58,22 56,18 Z"/></clipPath></defs>
    <rect x="12" y="${(bot + 2 - h).toFixed(1)}" width="46" height="${(h + 2).toFixed(1)}" fill="${col}" opacity=".85" clip-path="url(#jc${label})"/>
    <path d="M14,18 Q12,22 12,30 L12,90 Q12,98 20,98 L50,98 Q58,98 58,90 L58,30 Q58,22 56,18 Z" fill="none" stroke="currentColor" stroke-opacity=".55" stroke-width="2"/><rect x="16" y="8" width="38" height="9" rx="3" fill="currentColor" opacity=".35"/>
    <text x="35" y="62" text-anchor="middle" font-size="12" font-weight="700" fill="currentColor">${Math.round(p * 100)}%</text></svg>`;
}
function cHeat(days, from, to) {               // days: {yyyy-mm-dd: amount}; one square per day, Monday first
  const d0 = new Date(from), out = [], vals = Object.values(days).filter(v => v > 0).sort((a, b) => a - b), q = f => vals.length ? vals[Math.min(vals.length - 1, Math.floor(vals.length * f))] : 0;
  const lv = v => !v ? 0 : v <= q(.25) ? 1 : v <= q(.5) ? 2 : v <= q(.8) ? 3 : 4, cols = ['rgba(127,127,127,.12)', '#2e5a3e', '#3f8f5a', '#e0a43a', '#e06a6a'];
  const start = new Date(d0); start.setDate(start.getDate() - ((start.getDay() + 6) % 7)); let col = 0, cells = '';
  for (let d = new Date(start); d <= to; d.setDate(d.getDate() + 1)) { const r = (d.getDay() + 6) % 7; if (r === 0 && d > start) col++; if (d < d0) continue; const k = ymKey(d) + '-' + String(d.getDate()).padStart(2, '0'), v = days[k] || 0;
    cells += `<rect x="${14 + col * 13}" y="${r * 13}" width="11" height="11" rx="2" fill="${cols[lv(v)]}"><title>${k}: ${inr(v)}</title></rect>`; }
  return `<svg viewBox="0 0 ${16 + (col + 1) * 13} 92" width="100%">${['M', '', 'W', '', 'F', '', 'S'].map((l, i) => `<text x="0" y="${i * 13 + 9}" font-size="7" fill="currentColor" opacity=".6">${l}</text>`).join('')}${cells}</svg>
    <div class="small muted" style="font-size:11px">less ${cols.slice(1).map(c => `<i style="display:inline-block;width:10px;height:10px;border-radius:2px;background:${c}"></i>`).join(' ')} more · tap a square for the amount</div>`;
}
const monthsBack = (k, from) => { const d = from ? pDate(from + '-01') : new Date(); return [...Array(k).keys()].map(i => ymKey(new Date(d.getFullYear(), d.getMonth() - (k - 1 - i), 1))); };
const mLab = ym => MON[Number(ym.slice(5)) - 1];
const expBy = (ym, skip) => { const o = {}; allTx().forEach(t => { if (t.Type !== 'Expenses' || !String(t.Date).startsWith(ym) || (skip && skip.test(t.Category || ''))) return; o[t.Category || 'Other'] = (o[t.Category || 'Other'] || 0) + spendAmt(t); }); return o; };
const topN = (o, k) => { const e = Object.entries(o).sort((a, b) => b[1] - a[1]), top = e.slice(0, k), rest = e.slice(k).reduce((a, x) => a + x[1], 0); return rest > 0 ? top.concat([['Other', rest]]) : top; };

const CHARTS = {
  salary: () => { const sh = sheetList().find(x => x.name === 'Payslips'); if (!sh || sh.rows.length < 3) return ''; const h = sh.rows[0].c, rows = sh.rows.slice(1).filter(r => r.c[0]), iN = h.indexOf('Net Pay');
    const ps = latestPayslip(state.payIdx == null ? undefined : state.payIdx), r = ps && ps.row, g = r ? num(r['Gross Earnings']) || 0 : 0, d = r ? num(r['Total Deductions']) || 0 : 0;
    return cbox('Take-home pay over time', cLine([['Net pay', rows.map(x => num(x.c[iN]) || 0), 'var(--blue1)']], rows.map(x => x.c[0]))) + (r ? cbox(`${esc(r.Month)}: where the gross went`, cStack([['Take-home', g - d, 'var(--good)'], ...['PF (Employee)', 'Professional Tax', 'Income Tax', 'ESI', 'Labour Welfare Fund', 'Meal Recovery'].map((k, i) => [k.replace(' (Employee)', ''), num(r[k]) || 0, ['#4b7fbf', '#9aa7b8', '#e06a6a', '#b07ad9', '#c98b5a', '#4fb3c8'][i]])], g)) : ''); },
  earned: () => { const ys = payslipYears(); if (!ys.length) return ''; const T = ys.reduce((a, y) => a + y.net, 0), hs = invHoldings().filter(h => h.units > 1e-6), invAmt = hs.reduce((a, h) => a + (Number(h.invested) || 0), 0);
    const ppf = Number(((inv() || {}).ppf || {}).balance) || 0, licC = sheetRowCells('LIC', 'Paid so far'), lic = licC ? num(licC[1]) || 0 : 0, own = bankAccounts().filter(a => !a.manual).reduce((a, x) => a + x.bal, 0), joint = bankAccounts().filter(a => a.manual).reduce((a, x) => a + x.bal, 0);
    const kept = invAmt + ppf + lic + own + joint; return cbox('Where your take-home went', cDonut([['Funds & stocks', invAmt], ['PPF', ppf], ['LIC', lic], ['Your banks', own], ['Joint emergency', joint], ['Spent', Math.max(0, T - kept), '#5b6676']], kfmt(T), 'take-home')); },
  
  money: () => { if (!state.data) return ''; const ym = budgetYm(), SK = /^(Credit Card Bills)$/; const cur = topN(expBy(ym), 6), ms = monthsBack(6, ym), cats = topN(expBy(ym), 5).map(x => x[0]).filter(c => c !== 'Other');
    const ser = cats.map((c, j) => [c, ms.map(m => expBy(m)[c] || 0), CPAL[j]]).concat([['Other', ms.map(m => { const o = expBy(m); return Object.entries(o).filter(([c]) => !cats.includes(c)).reduce((a, x) => a + x[1], 0); }), '#5b6676']]);
    const unu = unusualCats(ym), curF = cur.map(x => unu[x[0]] ? [`${x[0]} ⚠ ${unu[x[0]].label}`, x[1]].concat(x.slice(2)) : x);
    return cbox(`Spending by category, ${mLab(ym)}`, cDonut(curF, kfmt(cur.reduce((a, x) => a + x[1], 0)), 'spent')) + cbox('By category, last 6 months', cBars(ms.map(mLab), ser, { stack: true })); },
  tx: () => { if (!state.data) return ''; const f = state.tx || {}, now = new Date(), days = {};
    let from = new Date(now.getFullYear(), now.getMonth() - 3, now.getDate()), to = now, title = 'Day-to-day spending, last 3 months';
    if (f.year && f.year !== 'All') { const y = Number(f.year); if (f.month && f.month !== 'All') { const mo = Number(f.month) - 1; from = new Date(y, mo, 1); to = new Date(y, mo + 1, 0); title = `Spending each day, ${MONF[mo]} ${y}`; } else { from = new Date(y, 0, 1); to = new Date(y, 11, 31) > now ? now : new Date(y, 11, 31); title = `Spending each day, ${y}`; } }
    const cat = f.cat && f.cat !== 'All' ? f.cat : null, FIX = /Credit Card Bills|Housing|Loans|Insurance/i; if (cat) title += ` – ${cat}`;
    allTx().forEach(t => { if (t.Type !== 'Expenses' || (cat ? t.Category !== cat : FIX.test(t.Category || ''))) return; const k = String(t.Date).slice(0, 10); days[k] = (days[k] || 0) + spendAmt(t); });
    return cbox(title, cHeat(days, from, to), cat ? 'Only this category.' : 'Rent, card bills, EMIs and insurance are left out so everyday spending stands out. Follows the year, month and category you pick below.'); },
  bills: () => `<section class="sec"><div class="group"><button class="navrow" data-gotab="paycal"><span class="nt">Money out by date<br><span class="small muted">every bill, EMI, SIP and card due on the Bill-pay calendar</span></span><span class="chev">›</span></button></div></section>`, paycal: (small) => { const t = new Date(), off = small === true ? 0 : (state.pcOff || 0), b = new Date(t.getFullYear(), t.getMonth() + off, 1), ev = payEvents(b.getFullYear(), b.getMonth()).filter(e => e.amt > 0 && e.kind !== 'in'), dim = new Date(b.getFullYear(), b.getMonth() + 1, 0).getDate();
    if (!ev.length) return ''; const mx = Math.max(...ev.map(e => e.amt)), x = d => 10 + (d - 1) / (dim - 1) * 280, col = { fixed: '#4b7fbf', save: '#3fb68b', bill: '#e0a43a', card: '#e06a6a', loan: '#b07ad9', sub: '#9aa7b8' };
    const dots = ev.map(e => `<circle cx="${x(e.d).toFixed(1)}" cy="40" r="${(3 + Math.sqrt(e.amt / mx) * 13).toFixed(1)}" fill="${col[e.kind] || '#9aa7b8'}" fill-opacity=".75" data-pc="${esc(`${e.d} ${MON[b.getMonth()]} · ${e.name} ${inr(e.amt)}`)}" style="cursor:pointer"><title>${e.d} · ${esc(e.name)} ${inr(e.amt)}</title></circle>`).join('');
    return cbox(`${MONF[b.getMonth()]}: money out by date`, `<svg viewBox="0 0 300 78" width="100%"><line x1="10" x2="290" y1="40" y2="40" stroke="currentColor" opacity=".2"/>${[1, 5, 10, 15, 20, 25, dim].map(d => `<text x="${x(d).toFixed(1)}" y="74" text-anchor="middle" font-size="8" fill="currentColor" opacity=".6">${d}</text>`).join('')}${dots}</svg>`, 'Tap a dot to see the payment. Bigger dot = bigger payment. Blue rent · green SIP/PPF · amber bills · purple EMI · grey subscriptions.'); },
  subcheck: () => { const l = (state.docs.subplan || []).map(s2 => [s2.name, s2.every === 'Monthly' ? (Number(s2.cost) || 0) * 12 : Number(s2.cost) || 0]); return l.length ? cbox('Subscriptions – cost a year', cDonut(l.sort((a, b) => b[1] - a[1]), kfmt(l.reduce((a, x) => a + x[1], 0)), 'a year')) : ''; },
  famtx: () => { if (!state.data) return ''; const f = famData(), ms = monthsBack(12), a = t => spendAmt(t), out = allTx().filter(t => t.Type === 'Expenses' && ASIDE_OUT.test(t.Category || ''));
    return cbox('Who received it (6-month average)', cHBars(f.per6)) + cbox('Family money, last 12 months', cBars(ms.map(mLab), [['Sent', ms.map(m => out.filter(t => String(t.Date).startsWith(m)).reduce((s2, t) => s2 + a(t), 0)), '#b07ad9']], { line: f.cap, lineLabel: 'limit' })); },
  moneyin: () => { const c = incomeCredits().slice(0, 8).reverse(); if (!c.length) return '';
    return cbox('How each payment splits', cBars(c.map(x => `${x.d.getDate()} ${MON[x.d.getMonth()]}`), [['Tax', c.map(x => x.keep), '#e06a6a'], ['Emergency', c.map(x => x.ef), '#4b7fbf'], ['Invest', c.map(x => x.invest), '#3fb68b'], ['Free', c.map(x => x.amt - x.keep - x.save), '#e0a43a']], { stack: true })); },
  loans: () => { const ls = allLoans().filter(l => (Number(l.borrowed) || 0) > 0); if (!ls.length) return ''; const act = ls.filter(l => !l.cleared && l.left > 0);
    return cbox('Loans: repaid vs still owed', ls.map(l => { const b = Number(l.borrowed) || 0, o = l.cleared ? 0 : Number(l.owed) || 0; return `<div style="margin:6px 0"><div style="display:flex;justify-content:space-between;font-size:12px"><span>${esc(l.name)}</span><span class="num">${o ? `${inr(o)} left` : '<span class="good">closed ✓</span>'}</span></div>${cStack([['Repaid', Math.max(0, b - o), 'var(--good)'], ['Owed', o, 'var(--bad)']], b).replace(/<div style="display:flex;flex-wrap.*$/s, '')}</div>`; }).join(''))
      + (act.length ? cbox('Payoff timeline', cBars(monthsBack(Math.max(...act.map(l => l.left)) + 1, ymKey(new Date(new Date().getFullYear(), new Date().getMonth() + Math.max(...act.map(l => l.left)), 1))).map(mLab), act.map((l, j) => [l.name, monthsBack(Math.max(...act.map(x => x.left)) + 1, ymKey(new Date(new Date().getFullYear(), new Date().getMonth() + Math.max(...act.map(x => x.left)), 1))).map((_, i) => Math.max(0, (Number(l.owed) || 0) - l.emi * i)), CPAL[j + 4]]), { stack: true }), 'Still owed at the start of each month if you pay the EMIs.') : ''); },
  ccards: () => { const cs = (state.docs.ccards || []).filter(c => Number(c.limit) > 0); if (!cs.length) return '';
    return cbox('Card use (for your credit score)', `<div style="display:flex;flex-wrap:wrap;justify-content:space-around">${cs.map(c => `<div style="text-align:center;font-size:11px">${cGauge((Number(c.outstanding) || Number(c.budget) || 0) / Number(c.limit), 0.1, Number(c.outstanding) ? 'owed now' : 'if limit spent')}<div>${esc(c.name)}</div></div>`).join('')}</div>`, 'Dot = the 10% line. Green under 10%, amber 10–30%, red over 30%.'); },
  report: () => { if (!state.data) return ''; const all = reportMonths(), ym = (state.reportMonth && all.includes(state.reportMonth)) ? state.reportMonth : (all[0] || budgetYm()), prev = ymKey(new Date(Number(ym.slice(0, 4)), Number(ym.slice(5)) - 2, 1));
    const a = expBy(ym), b = expBy(prev), cats = topN(a, 6).map(x => x[0]).filter(c => c !== 'Other');
    return cbox(`Spending, ${MONF[Number(ym.slice(5)) - 1]}`, cDonut(topN(a, 6), kfmt(Object.values(a).reduce((s2, v) => s2 + v, 0)), 'spent')) + cbox(`${mLab(ym)} vs ${mLab(prev)}`, cBars(cats.map(c => c.split(/[ /]/)[0].slice(0, 8)), [[mLab(prev), cats.map(c => b[c] || 0), '#9aa7b8'], [mLab(ym), cats.map(c => a[c] || 0), 'var(--blue1)']])); },
  invest: () => { if (!state.data) return ''; const w = worthNow(), hv = k => (w.have.find(r => r.k === k) || {}).v || 0;
    let nifty = ''; const b = state.benchmark; if (b && b.flows && b.flows.length) { const mine = invHoldings().filter(h => /^\d+$/.test(String(h.code || ''))).reduce((a, h) => a + h.value, 0), put = -b.flows.reduce((a, f) => a + f[1], 0);
      nifty = cbox('Your funds vs the same money in Nifty 50', cHBars([['Put in', put, '#9aa7b8'], ['Your funds now', mine, 'var(--blue1)'], ['Nifty 50 index now', b.value, '#e0a43a']])); }
    return cbox('What you have invested', cDonut([['Mutual funds', hv('mf')], ['Stocks', hv('st')], ['EPF', hv('epf')], ['PPF', hv('ppf')], ['FD', hv('fd')], ['Other', hv('oth')]], kfmt(hv('mf') + hv('st') + hv('epf') + hv('ppf') + hv('fd') + hv('oth')), 'invested')) + nifty; },
  sips: () => { const st = statuses('sips'); if (!st.length) return ''; const T = st.reduce((a, x) => a + (Number(x.it.amount) || 0), 0);
    return cbox('This month: paid ✓ / still due ○', cStack(st.map((x, j) => [`${x.st.s === 'paid' ? '✓ ' : '○ '}${x.it.name.replace(/ Fund.*| Direct.*/i, '')}`, Number(x.it.amount) || 0, CPAL[j]]), T), '✓ paid this month · ○ still due'); },
  pfedit: () => { const x = inv() || {}, e = x.epf || {}, p = x.ppf || {}, f = state.pfEdit || {}, nn = v => num(v) || 0, epf0 = f.epf != null && String(f.epf).trim() !== '' ? nn(f.epf) + nn(f.eps) : Number(e.value) || 0, ppf0 = f.ppf != null && String(f.ppf).trim() !== '' ? nn(f.ppf) : Number(p.balance) || 0, epfM = Number(e.epfMonth) || 6000, ppfM = (state.docs.sips || []).filter(s2 => /PPF/i.test(s2.name)).reduce((a, s2) => a + (Number(s2.amount) || 0), 0);
    if (!epf0 && !ppf0) return ''; const yrs = [...Array(11).keys()], gr = (v0, m, r) => yrs.map(y => { let v = v0; for (let k = 0; k < y * 12; k++) v = v * (1 + r / 12) + m; return Math.round(v); });
    return cbox('EPF and PPF – next 10 years', cLine([['EPF (8.25%)', gr(epf0, epfM, .0825), 'var(--blue1)'], ['PPF (7.1%)', gr(ppf0, ppfM, .071), 'var(--good)']], yrs.map(y => String(new Date().getFullYear() + y))), `If you keep adding about ${inr(epfM)} to EPF and ${inr(ppfM)} to PPF each month.`); },
  gains: () => { const rows = realisedGains(), fys = [...new Set(rows.map(r => fyOf(r.sell)).concat([fyOf(isoToday())]))].sort().reverse(), fy = state.gainsFy && fys.includes(state.gainsFy) ? state.gainsFy : fys[0], by = {};
    rows.filter(r => fyOf(r.sell) === fy).forEach(r => { const k = r.name.replace(/ Fund.*| Direct.*| Limited/i, ''); const o = by[k] || (by[k] = [0, 0]); o[0] += r.stGain || 0; o[1] += r.ltGain || 0; });
    const ks = Object.keys(by); return ks.length ? cbox(`Gains by holding, FY ${fy}`, cBars(ks.map(k => k.slice(0, 9)), [['Short-term', ks.map(k => by[k][0]), '#e0a43a'], ['Long-term', ks.map(k => by[k][1]), '#3fb68b']]), 'Losses are not drawn (bars start at zero).') : ''; },
  divs: () => { const by = {}; allTx().filter(t => t.Type === 'Income' && /dividend/i.test(t.Category || '')).forEach(t => { const d = pDate(t.Date); if (!d) return; const fy = d.getMonth() >= 3 ? d.getFullYear() : d.getFullYear() - 1; by[fy] = (by[fy] || 0) + spendAmt(t); });
    const ks = Object.keys(by).sort(); return ks.length ? cbox('Dividends by financial year', cBars(ks.map(y => `FY${String(y).slice(2)}`), [['Dividends', ks.map(k => by[k]), '#3fb68b']])) : ''; },
  tax: () => { const from = fyStart(), to = new Date(from.getFullYear() + 1, 2, 31), inFy = t => { const d = pDate(t.Date || t.date); return d && d >= from && d <= to; }, e = (inv() || {}).epf || {}, now = new Date();
    const md = Math.max(0, Math.min(12, (now.getFullYear() - from.getFullYear()) * 12 + now.getMonth() - 3)), ppfC = sheetRowRaw('Savings Schemes', 'Deposited this financial year');
    const ins = tbl('AppRecent').filter(t => t.Type === 'Expenses' && /insurance|lic/i.test(t.Category) && /\blic\b|life/i.test(t.Details) && inFy(t)).reduce((s2, t) => s2 + spendAmt(t), 0);
    const x80 = excel80C(), items = x80 ? x80.items.map(i => [i.label, i.v]) : [['EPF (you)', (Number(e.youMonth) || 0) * md], ['PPF', ppfC ? num(ppfC[1]) : 0], ['LIC', ins]], used = items.reduce((a, x) => a + (Number(x[1]) || 0), 0);
    return cbox(`80C: ${inr(Math.min(used, 150000))} of ₹1,50,000`, cStack(items.map((x, j) => [x[0], Number(x[1]) || 0, CPAL[j]]).concat(used < 150000 ? [['Room left', 150000 - used, 'rgba(127,127,127,.25)']] : []), Math.max(150000, used)), 'Only counts in the old tax regime.'); },
  goals: () => { const gs = (state.docs.goals || []).filter(g => Number(g.target) > 0); if (!gs.length) return '';
    return cbox('Goals', `<div style="display:flex;flex-wrap:wrap;gap:10px;justify-content:space-around">${gs.map(g => { const c = goalCalc(g); return `<div style="text-align:center;font-size:11px;max-width:140px">${cRing(c.pct, Math.round(c.pct * 100) + '%', kfmt(Number(g.target)), c.atDate >= g.target ? 'var(--good)' : 'var(--warn)', 104)}<div><b>${esc(String(g.name).split(/[(–-]/)[0].trim())}</b></div><div class="muted">by ${esc(monthsLabel(c.months))} · ${c.atDate >= g.target ? 'on track' : 'short'}</div></div>`; }).join('')}</div>`, 'Ring = saved so far against the target.'); },
  cover: () => { if (!state.data) return ''; const p = state.docs.profile || {}, xc = excelCover(), L = lifeGet(), net = netPay(), yearly = isFinite(net) ? net * 12 : 0, loansNow = n(kpis().loans_owed) || 0;
    const dr = state.coverDraft || {}, life = (dr.life != null ? dr.life : Number(p.lifeCover)) || (xc && xc.life) || 0, health = (dr.health != null ? dr.health : Number(p.healthCover)) || (xc && xc.health) || 0, needs = [['Today', yearly * 10 + loansNow, 500000], ['With a child', yearly * 10 + loansNow + L.edu * L.kids, 1000000], ['With a home loan', yearly * 10 + L.homeLoan + L.carLoan + L.edu * L.kids, 1000000]];
    return cbox('Life cover vs need', cHBars([['You have', life, 'var(--good)'], ...needs.map(x => [`Need – ${x[0]}`, x[1], '#9aa7b8'])], { fmt: kfmt })) + cbox('Health cover vs need', cHBars([['You have', health, 'var(--good)'], ...needs.map(x => [`Need – ${x[0]}`, x[2], '#9aa7b8'])], { fmt: kfmt })); },
  
  car: () => { const c = carGet(), loan = Math.max(0, c.price - c.down), emi = emiOf(loan, c.rate, c.years * 12), interest = emi * c.years * 12 - loan, net = netPay(), run = c.fuel + c.insYear / 12 + c.serviceYear / 12;
    return cbox('What the car costs', cDonut([['Down payment', c.down, '#4b7fbf'], ['Loan principal', loan, '#e0a43a'], ['Interest', interest, '#e06a6a']], kfmt(c.price + interest), 'total')) + (isFinite(net) ? cbox('Car costs as share of take-home', cStack([['EMI', emi, '#e0a43a'], ['Fuel, insurance, service', run, '#e06a6a'], ['Rest of take-home', Math.max(0, net - emi - run), 'rgba(127,127,127,.25)']], net), `Rule of thumb: under 10–15% (${Math.round((emi + run) / net * 100)}% now).`) : ''); },
  homeloan: () => { const h = homeGet(), loan = h.price * 0.8, emi = emiOf(loan, h.rate, h.years * 12), interest = emi * h.years * 12 - loan, net0 = netPay(), net = isFinite(net0) ? net0 * Math.pow(1 + h.hike / 100, Math.max(0, h.year - new Date().getFullYear())) : 0;
    return cbox(`A ${kfmt(h.price)} home over ${h.years} years`, cDonut([['Down payment + costs', h.price * 0.27, '#4b7fbf'], ['Loan principal', loan, '#e0a43a'], ['Interest', interest, '#e06a6a']], kfmt(h.price * 0.27 + loan + interest), 'total paid')) + (net ? cbox(`EMI vs take-home in ${h.year}`, cStack([['Home EMI', emi, '#e0a43a'], ['Rest', Math.max(0, net - emi), 'rgba(127,127,127,.25)']], net), `${Math.round(emi / net * 100)}% of take-home – banks allow up to ${h.foir}% for all EMIs together.`) : ''); },
  wrapped: () => { const fys = fyList(); if (!fys.length) return ''; const fy = state.wrapFy && fys.includes(state.wrapFy) ? state.wrapFy : fys[0], ms = [...Array(12).keys()].map(i => ymKey(new Date(fy, 3 + i, 1))), a = t => spendAmt(t);
    const inc = ms.map(m => allTx().filter(t => t.Type === 'Income' && String(t.Date).startsWith(m) && !/Loan Received|Unrecorded/i.test(t.Category || '')).reduce((s2, t) => s2 + a(t), 0)), sp = ms.map(m => allTx().filter(t => t.Type === 'Expenses' && String(t.Date).startsWith(m)).reduce((s2, t) => s2 + a(t), 0));
    const cats = {}; allTx().filter(t => t.Type === 'Expenses' && ms.includes(String(t.Date).slice(0, 7))).forEach(t => { cats[t.Category] = (cats[t.Category] || 0) + a(t); });
    return cbox(`FY ${fy}-${String(fy + 1).slice(2)}: money in vs out`, cBars(ms.map(mLab), [['In', inc, '#3fb68b'], ['Spent', sp, '#e06a6a']])) + cbox('Top spending', cDonut(topN(cats, 5), kfmt(Object.values(cats).reduce((s2, v) => s2 + v, 0)), 'spent')); },
  
  overlap: () => { const o = overlapData(); if (!o || !o.pairs.length) return ''; const sh = x => String(x).replace(/\s+(Fund|Direct|Growth|Plan).*$/i, '').replace(/^(ICICI Prudential|Nippon India|Invesco India|Motilal Oswal|Kotak|Axis|SBI)\s+/i, m => m.split(' ')[0] + ' ');
    const names = [...new Set(o.pairs.flatMap(p => [p.a, p.b]))].filter(a => o.pairs.some(p => (p.a === a || p.b === a) && p.ov > 0)), N = names.length, ov = (a, b) => { const p = o.pairs.find(q => (q.a === a && q.b === b) || (q.a === b && q.b === a)); return p ? p.ov : null; };
    const C = 24, L = 96, col = v => v == null ? 'rgba(127,127,127,.1)' : v >= 40 ? `rgba(224,106,106,${(.35 + Math.min(v, 80) / 130).toFixed(2)})` : v >= 20 ? `rgba(224,164,58,${(.3 + v / 100).toFixed(2)})` : `rgba(63,182,139,${(.2 + v / 60).toFixed(2)})`;
    let cells = ''; names.forEach((a, i) => { cells += `<text x="${L - 4}" y="${L + i * C + C / 2 + 3}" text-anchor="end" font-size="7.5" fill="currentColor">${esc(sh(a).slice(0, 18))}</text><text transform="translate(${L + i * C + C / 2 + 3},${L - 4}) rotate(-55)" font-size="7.5" fill="currentColor">${esc(sh(a).slice(0, 18))}</text>`;
      names.forEach((b, j) => { const v = i === j ? null : ov(a, b); cells += `<rect x="${L + j * C}" y="${L + i * C}" width="${C - 2}" height="${C - 2}" rx="3" fill="${i === j ? 'rgba(127,127,127,.22)' : col(v)}"><title>${esc(sh(a))} + ${esc(sh(b))}: ${v == null ? '' : Math.round(v) + '%'}</title></rect>${i !== j && v != null ? `<text x="${L + j * C + (C - 2) / 2}" y="${L + i * C + C / 2 + 2}" text-anchor="middle" font-size="7.5" font-weight="700" fill="#fff">${Math.round(v)}</text>` : ''}`; }); });
    const W = L + N * C + 44, top = o.top.slice(0, 10);
    return cbox('Overlap between your funds (%)', `<svg viewBox="0 0 ${W} ${W}" width="100%" style="max-width:420px;display:block;margin:auto">${cells}</svg>`, 'Each square = how much two funds hold the same companies. <span class="good">Green</span> under 20% is fine · <span class="warn">amber</span> 20–40% · <span class="bad">red</span> over 40%: keep one of the two.')
      + cbox('Each fund’s biggest overlap', cHBars(names.map(a => [sh(a), o.pairs.filter(p => p.a === a || p.b === a).reduce((m, p) => Math.max(m, p.ov), 0)]).sort((x, y) => y[1] - x[1]), { fmt: v => Math.round(v) + '% max' }), 'Highest overlap of each fund with any other fund you own.'); },
  mix: () => { const m = currentMix(); if (!m.tot) return ''; const t = state.mixDraft || (state.docs.profile || {}).mix || { eq: 60, safe: 30, gold: 10 }, add = Number(state.mixAdd) || 10000, K = [['eq', 'Equity', '#4b7fbf'], ['safe', 'Safe', '#3fb68b'], ['gold', 'Gold', '#e0a43a']];
    const after = m.tot + add, need = Object.fromEntries(K.map(([k]) => [k, Math.max(0, after * t[k] / 100 - m[k])])), ns = K.reduce((a, [k]) => a + need[k], 0) || 1;
    const pc = k => m[k] / m.tot * 100, { m: cm, funds } = capMix();
    const gap = K.map(([k, l, c]) => { const d = pc(k) - t[k], w = Math.min(50, Math.abs(d)); return `<div style="display:flex;align-items:center;gap:8px;margin:7px 0;font-size:12px"><span style="width:52px">${l}</span><div style="flex:1;position:relative;height:14px"><i style="position:absolute;left:50%;top:-3px;bottom:-3px;width:1px;background:currentColor;opacity:.5"></i><i style="position:absolute;top:0;bottom:0;border-radius:3px;background:${Math.abs(d) <= 5 ? 'var(--good)' : d > 0 ? 'var(--warn)' : '#4b7fbf'};${d >= 0 ? `left:50%;width:${w}%` : `right:50%;width:${w}%`}"></i></div><b class="num" style="width:62px;text-align:right">${d >= 0 ? '+' : '−'}${Math.abs(d).toFixed(0)} pts</b></div>`; }).join('');
    return cbox('Now vs target', `<div style="display:grid;grid-template-columns:1fr 1fr;gap:8px;align-items:center"><div style="text-align:center;font-size:11px">${cDonut(K.map(([k, l, c]) => [l, m[k], c]), Math.round(pc('eq')) + '%', 'equity now').replace(/<div style="flex:1;font-size:12px;min-width:0">[\s\S]*?<\/div><\/div>$/, '</div>')}<div>Now</div></div><div style="text-align:center;font-size:11px">${cDonut(K.map(([k, l, c]) => [l, t[k], c]), t.eq + '%', 'equity target').replace(/<div style="flex:1;font-size:12px;min-width:0">[\s\S]*?<\/div><\/div>$/, '</div>')}<div>Target</div></div></div><div style="display:flex;justify-content:center;gap:14px;font-size:11px;margin:4px 0 6px">${K.map(([k, l, c]) => `<span><i style="display:inline-block;width:9px;height:9px;border-radius:2px;background:${c}"></i> ${l} ${Math.round(pc(k))}% → ${t[k]}%</span>`).join('')}</div>`
        + cBars(K.map(x => x[1]), [['Now %', K.map(([k]) => pc(k)), '#9aa7b8'], ['Target %', K.map(([k]) => t[k]), 'var(--blue1)']]))
      + cbox('Off target by', gap, 'Centre line = on target. Right = too much, left = too little. Green = within 5 points.')
      + cbox(`Next ${inr(add)}: where to put it`, cStack(K.map(([k, l, c]) => [l, Math.round(add * need[k] / ns / 100) * 100, c]), add), 'Buying the part that is short brings the mix back without selling anything.')
; },
  
};
function chartBlock(tab) { const f = CHARTS[tab]; if (!f || state.docEdit || state.planEdit || state.ccEdit || state.wEdit || state.miEdit) return ''; try { return f() || ''; } catch (e) { console.warn('chart', tab, e); return ''; } }
function homeSpendRing() {
  if (!state.data) return ''; const net = netPay(), p = activePlan(), lim = spendLimit(net, p), spent = budgetSpent(); if (!isFinite(lim) || lim <= 0) return '';
  const ms = monthsBack(6, budgetYm()), used = spent / lim;
  return `<section class="sec box chart" style="display:flex;gap:12px;align-items:center">${cRing(used, Math.round(used * 100) + '%', 'of limit used', used > 1 ? 'var(--bad)' : used > .85 ? 'var(--warn)' : 'var(--good)', 104)}
    <div style="flex:1;min-width:0"><div class="small"><b class="num">${inr(spent)}</b> of ${inr(lim)} · ${MON[Number(budgetYm().slice(5)) - 1]}</div>${cBars(ms.map(mLab), [['Spent', ms.map(m => budgetSpent(m)), 'var(--blue1)']], { line: lim, lineLabel: 'limit' })}</div></section>`;
}

/* ======================================================================
   One-off payments and "Why over the limit?"
   A one-off is a big payment to someone you don't usually pay that much, a payment that looks like it went twice,
   or one you marked yourself (profile.oneOff). profile.notOneOff un-marks one the app picked. Keys are txKey().
   ====================================================================== */
let _ooMemo = null;
function oneOffMap() {
  const rows = allTx(), p = state.docs.profile || {}, mine = p.oneOff || [], notMine = new Set(p.notOneOff || []);
  const key = [rows.length, state.data, state.docs.profile, mine.length, notMine.size];
  if (_ooMemo && _ooMemo.key.every((v, i) => v === key[i])) return _ooMemo.map;
  const a = t => spendAmt(t), map = new Map(), by = {};
  rows.filter(t => t.Type === 'Expenses' && !ASIDE_OUT.test(t.Category || '') && pDate(t.Date)).forEach(t => { const k = String(payeeOf(t) || t.Category).toUpperCase(); (by[k] = by[k] || []).push(t); });
  for (const l of Object.values(by)) {
    l.sort((x, y) => String(x.Date).localeCompare(String(y.Date)));
    l.forEach((t, i) => {
      const d = pDate(t.Date), amt = a(t);
      const cash = /CASH WITHDRAWAL|ATM-|\bATM\b/i.test(t.Details || '');          // rent taken out in two ATM goes is normal
      if (!cash && amt >= 500 && l.slice(Math.max(0, i - 4), i).some(u => a(u) === amt && Math.abs(d - pDate(u.Date)) <= 3 * DAY)) { map.set(txKey(t), 'Paid twice?'); return; }
      if (amt >= 5000 && !/^Credit Card Bills$/.test(t.Category || '') && !l.some(u => u !== t && pDate(u.Date) < d && d - pDate(u.Date) <= 120 * DAY && a(u) >= amt * 0.5)) map.set(txKey(t), 'Big, not usual');
    });
  }
  mine.forEach(k => map.set(k, 'You marked it'));
  notMine.forEach(k => map.delete(k));
  _ooMemo = { key, map }; return map;
}
async function toggleOneOff(k, on) {
  const p = state.docs.profile = Object.assign({}, state.docs.profile || {});
  const auto = (() => { const s = p.oneOff, ns = p.notOneOff; p.oneOff = []; p.notOneOff = []; _ooMemo = null; const r = oneOffMap().has(k); p.oneOff = s || []; p.notOneOff = ns || []; _ooMemo = null; return r; })();
  p.oneOff = (p.oneOff || []).filter(x => x !== k); p.notOneOff = (p.notOneOff || []).filter(x => x !== k);
  if (on && !auto) p.oneOff.push(k); if (!on && auto) p.notOneOff.push(k);
  _ooMemo = null; render();
  try { await saveDoc('profile', on ? 'Mark a one-off payment' : 'Un-mark a one-off payment'); toast(on ? 'Marked as one-off' : 'Counted as regular again'); } catch (e) { toast('Couldn’t save to GitHub – tap again when online'); }
}
document.addEventListener('click', e => { const b = e.target.closest && e.target.closest('[data-oo]'); if (!b) return; e.preventDefault(); toggleOneOff(b.dataset.oo, b.dataset.on === '1'); });

function whyOverData(ym) {
  const net = netPay(ym), p = activePlan(), lim = Object.assign({}, p.limits || {}), limit = spendLimit(net, p), oo = oneOffMap(), a = t => spendAmt(t);
  delete lim['Family & Transfers'];
  const tx = allTx().filter(t => t.Type === 'Expenses' && String(t.Date).startsWith(ym) && !ASIDE_OUT.test(t.Category || ''));
  const cat = {}; tx.forEach(t => { cat[t.Category] = (cat[t.Category] || 0) + a(t); });
  const spent = tx.reduce((x, t) => x + a(t), 0), one = tx.filter(t => oo.has(txKey(t))).sort((x, y) => a(y) - a(x)), oneSum = one.reduce((x, t) => x + a(t), 0);
  const names = [...new Set([...Object.keys(lim), ...Object.keys(cat)])];
  const rows = names.map(c => ({ c, spent: cat[c] || 0, limit: Number(lim[c]) || 0 })).map(r => Object.assign(r, { diff: r.spent - r.limit }));
  const over = rows.filter(r => r.diff > 0 && r.limit > 0).sort((x, y) => y.diff - x.diff), unplanned = rows.filter(r => r.spent > 0 && !r.limit).sort((x, y) => y.spent - x.spent);
  const under = rows.filter(r => r.diff < 0).reduce((x, r) => x - r.diff, 0);
  const big = tx.filter(t => !oo.has(txKey(t))).sort((x, y) => a(y) - a(x)).slice(0, 8);
  return { ym, limit, spent, one, oneSum, over, unplanned, under, big, oo, a };
}
function viewWhyOver() {
  if (!state.data) return '<div class="empty">Sync Excel first.</div>';
  const cur = budgetYm(), d0 = pDate(cur + '-01'), prev = ymKey(new Date(d0.getFullYear(), d0.getMonth() - 1, 1)), ym = state.woM === prev ? prev : cur, D = whyOverData(ym), mon = MONF[pDate(ym + '-01').getMonth()];
  const L = D.limit, hasL = isFinite(L) && L > 0, overBy = hasL ? D.spent - L : 0, reg = D.spent - D.oneSum;
  const seg = `<div class="seg seg2" id="wo-m"><button data-wom="${cur}" class="${ym === cur ? 'on' : ''}">${MONF[d0.getMonth()]}</button><button data-wom="${prev}" class="${ym === prev ? 'on' : ''}">${MONF[pDate(prev + '-01').getMonth()]}</button></div>`;
  const txLine = (t, on) => `<div class="kv"><span>${esc(payeeOf(t) || t.Category)}<br><span class="small muted">${esc(fDay(pDate(t.Date)))} · ${esc(t.Category)}${on ? ` · <b class="${D.oo.get(txKey(t)) === 'Paid twice?' ? 'bad' : 'warn'}">${esc(D.oo.get(txKey(t)))}</b>` : ''}</span></span><span class="num" style="text-align:right">${inr(D.a(t))}<br><button class="linkbtn small" style="padding:0" data-oo="${esc(txKey(t))}" data-on="${on ? '0' : '1'}">${on ? 'It’s regular' : 'Mark one-off'}</button></span></div>`;
  const head = `${seg}<section class="hero"><p class="hero-k" style="margin-top:0">Spent in ${mon}</p><h2 class="hero-v num ${hasL && overBy > 0 ? 'bad' : ''}">${inr(D.spent)}</h2>
    <p class="hero-s" style="margin:0">${hasL ? (overBy > 0 ? `${inr(overBy)} over your ${inr(L)} limit (${Math.round(D.spent / L * 100)}%)` : `${inr(-overBy)} under your ${inr(L)} limit`) : 'Set a plan to see a limit'}</p></section>`;
  if (hasL && overBy <= 0 && !D.one.length) return head + `<section class="sec box"><p class="good" style="margin:0">You’re within the limit in ${mon} ✓</p></section>`;
  return head + `<section class="sec box"><div class="sec-h"><h3>Where the extra came from</h3></div>
      ${D.over.length ? cHBars(D.over.map(r => [`${r.c} · +${inr(r.diff)} over plan`, r.spent, null, r.limit])) : ''}
      ${D.unplanned.length ? `<div class="kv"><span>Categories with no limit in your plan<br><span class="small muted">${esc(D.unplanned.map(r => `${r.c} ${inr(r.spent)}`).join(' · '))}</span></span><b class="num warn">+${inr(D.unplanned.reduce((x, r) => x + r.spent, 0))}</b></div>` : ''}
      ${D.under ? `<div class="kv"><span>Under plan elsewhere</span><span class="num good">−${inr(D.under)}</span></div>` : ''}
      ${D.over.length || D.unplanned.length ? `<p class="small muted" style="margin:8px 0 0">Over-plan categories minus what you saved elsewhere = ${hasL ? inr(Math.max(0, overBy)) + ' over' : 'the gap'}. Give the no-limit categories a small limit in <button class="linkbtn" data-gotab="budget" style="padding:0">Plan</button> so the limit is realistic.</p>` : ''}</section>
    ${viewSuggestLimits()}
    <section class="sec box"><div class="sec-h"><h3>One-off payments</h3><span class="small num">${inr(D.oneSum)}</span></div>
      ${D.one.length ? D.one.map(t => txLine(t, true)).join('') : '<p class="small muted" style="margin:0">None picked out. Mark a payment below if it won’t happen again.</p>'}
      ${hasL && D.one.length ? `<p class="small ${reg > L ? 'bad' : 'good'}" style="margin:8px 0 0">Without these: <b>${inr(reg)}</b> – ${Math.round(reg / L * 100)}% of the limit${reg > L ? '. Still over, so the regular spending is the issue.' : '. Your regular spending is within the limit ✓'}</p>` : ''}
      <p class="small muted" style="margin:6px 0 0">One-offs still count against the limit, but are left out of the weekly check and spending creep.</p></section>
    <section class="sec box"><div class="sec-h"><h3>Biggest regular payments</h3></div>${D.big.map(t => txLine(t, false)).join('') || '<p class="small muted">None.</p>'}
      <p class="small muted" style="margin:6px 0 0">Card bills pay for last month’s swipes, so a big card bill can push this month over.</p></section>`;
}
document.addEventListener('click', e => { const d = e.target.closest && e.target.closest('[data-pc]'); if (d) toast(d.dataset.pc); });
document.addEventListener('click', e => { const b = e.target.closest && e.target.closest('[data-wom]'); if (!b) return; state.woM = b.dataset.wom; render(); });

/* yearly return a goal needs at its monthly amount (+ extra): 0 = saving alone gets there, null = not even at 30% */
function goalNeedRet(g, extra) {
  const t = Number(g.target) || 0; if (!t) return null;
  const base = Object.assign({}, g, { saved: (Number(g.saved) || 0) + linkedValue(g), links: [] }), at = r => goalCalc(Object.assign({}, base, { ret: r }), extra || 0).atDate;
  if (at(0) >= t) return 0; if (at(30) < t) return null;
  let lo = 0, hi = 30; for (let i = 0; i < 30; i++) { const m = (lo + hi) / 2; if (at(m) >= t) hi = m; else lo = m; } return hi;
}
function goalRetTag(g) {
  const r = goalNeedRet(g);
  if (r == null) return `<p class="small bad" style="margin:0 0 4px">● Needs over 30% a year – not realistic. Add more each month or move the date.</p>`;
  if (r === 0) return `<p class="small good" style="margin:0 0 4px">● Needs no returns – the monthly saving alone gets there. A safe option (FD, debt fund) is enough.</p>`;
  const [cls, why] = r <= 7 ? ['good', 'safe options (PPF, debt or hybrid funds) can do this'] : r <= 11 ? ['warn', 'needs equity funds, and some patience in bad years'] : ['bad', 'more than equity usually gives – add more each month or move the date'];
  return `<p class="small ${cls}" style="margin:0 0 4px">● Needs ${r.toFixed(1)}% a year – ${why}</p>`;
}

/* app already open and a home-screen shortcut is used: follow the new #tab */
window.addEventListener('hashchange', () => { const h = location.hash.slice(1); if (h && TITLES[h] && state.cfg && h !== state.tab) { state.tab = h; window.scrollTo(0, 0); render(); } });

/* ======================================================================
   Ask your money: plain questions answered from your transactions, on this phone (no AI service)
   "how much on swiggy in october", "card bills this year vs last year", "food online last 3 months"
   ====================================================================== */
const ASK_STOP = new Set('how much what whats did do i spend spent spending on in for the a an my was is are of to at vs versus compare compared and total paid pay payment payments me tell show money rs this last past so far till until since from with all have has been get got by per average avg month months year years week weeks day days fy financial'.split(' '));
const ASK_SYN = { rent: 'Housing', emi: 'Loans/EMI', emis: 'Loans/EMI', loan: 'Loans/EMI', loans: 'Loans/EMI', card: 'Credit Card Bills', cards: 'Credit Card Bills', lic: 'Insurance', family: 'Family & Transfers', friends: 'Friends & Others' };
const ASK_MON = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec'];
function askPeriod(s) {             // one side of the question → { label, from, to } (to = exclusive)
  const t = dayOnly(new Date()), y = t.getFullYear(), m = t.getMonth(), M = (yy, mm) => new Date(yy, mm, 1), q = ' ' + s.toLowerCase() + ' ';
  let r;
  if (/\btoday\b/.test(q)) return { label: 'today', from: t, to: new Date(t.getTime() + DAY) };
  if ((r = q.match(/\b(?:last|past) (\d+) days?\b/))) return { label: `the last ${r[1]} days`, from: new Date(t.getTime() - (Number(r[1]) - 1) * DAY), to: new Date(t.getTime() + DAY) };
  if (/\bthis week\b/.test(q)) return { label: 'the last 7 days', from: new Date(t.getTime() - 6 * DAY), to: new Date(t.getTime() + DAY) };
  if (/\blast week\b/.test(q)) return { label: 'last week', from: new Date(t.getTime() - 13 * DAY), to: new Date(t.getTime() - 6 * DAY) };
  if ((r = q.match(/\b(?:last|past) (\d+) months?\b/))) return { label: `the last ${r[1]} months`, from: M(y, m - Number(r[1]) + 1), to: M(y, m + 1) };
  if (/\bthis month\b/.test(q)) return { label: MONF[m], from: M(y, m), to: M(y, m + 1) };
  if (/\blast month\b/.test(q)) return { label: MONF[(m + 11) % 12], from: M(y, m - 1), to: M(y, m) };
  if (/\b(?:this|current) (?:fy|financial year)\b/.test(q)) { const f = fyStart(t); return { label: `FY ${f.getFullYear()}-${String(f.getFullYear() + 1).slice(2)}`, from: f, to: M(f.getFullYear() + 1, 3) }; }
  if (/\blast (?:fy|financial year)\b/.test(q)) { const f = fyStart(t); return { label: `FY ${f.getFullYear() - 1}-${String(f.getFullYear()).slice(2)}`, from: M(f.getFullYear() - 1, 3), to: f }; }
  if (/\bthis year\b/.test(q)) return { label: String(y), from: M(y, 0), to: M(y + 1, 0) };
  if (/\blast year\b/.test(q)) return { label: String(y - 1), from: M(y - 1, 0), to: M(y, 0) };
  if ((r = q.match(/\bsince ([a-z]{3})[a-z]*(?: (\d{4}))?\b/)) && ASK_MON.includes(r[1])) { const mi = ASK_MON.indexOf(r[1]), yy = r[2] ? Number(r[2]) : (mi <= m ? y : y - 1); return { label: `since ${MONF[mi]} ${yy}`, from: M(yy, mi), to: new Date(t.getTime() + DAY) }; }
  for (const w of q.split(/[^a-z0-9]+/)) { const mi = ASK_MON.indexOf(w.slice(0, 3)); if (mi >= 0 && (w.length === 3 || MONF[mi].toLowerCase().startsWith(w))) {
    const yr = (q.match(new RegExp(w + '\\s+(\\d{4})')) || [])[1], yy = yr ? Number(yr) : (mi <= m ? y : y - 1); return { label: `${MONF[mi]} ${yy}`, from: M(yy, mi), to: M(yy, mi + 1) }; } }
  if ((r = q.match(/\b(20\d\d)\b/))) return { label: r[1], from: M(Number(r[1]), 0), to: M(Number(r[1]) + 1, 0) };
  return null;
}
function askParse(q) {
  const s = String(q || '').toLowerCase().replace(/[?,.!]/g, ' ').replace(/\s+/g, ' ').trim(); if (!s) return null;
  const sides = s.split(/\s(?:vs|versus|compared to|against)\s/);
  let periods = sides.map(askPeriod); if (!periods[0]) periods[0] = { label: 'the last 12 months', from: new Date(new Date().getFullYear(), new Date().getMonth() - 11, 1), to: new Date(dayOnly(new Date()).getTime() + DAY), dflt: true };
  if (sides.length > 1 && !periods[1]) periods = [periods[0]];
  let type = 'Expenses';
  if (/\b(income|salary|earned|earn|received|credited)\b/.test(s)) type = 'Income'; else if (/\b(invested|invest|saved|sips?|ppf)\b/.test(s)) type = 'Savings';
  const cats = [...new Set(allTx().map(t => t.Category).filter(Boolean))], timeW = new Set([...ASK_MON, ...MONF.map(x => x.toLowerCase()), 'today', 'since', 'income', 'salary', 'earned', 'earn', 'received', 'credited', 'invested', 'invest', 'saved', 'sip', 'sips']);
  const words = s.split(/\s(?:vs|versus|compared to|against)\s/)[0].split(' ').filter(w => w.length >= 3 && !ASK_STOP.has(w) && !timeW.has(w) && !/^\d+$/.test(w));
  const pickCats = new Set(), terms = [];
  for (const w of words) {
    if (ASK_SYN[w] && cats.includes(ASK_SYN[w])) { pickCats.add(ASK_SYN[w]); continue; }
    const hit = cats.filter(c => c.toLowerCase().split(/[^a-z]+/).some(x => x.length >= 3 && (x.startsWith(w) || (w.length >= 4 && w.startsWith(x)))));
    if (hit.length && hit.length <= 4) hit.forEach(c => pickCats.add(c)); else terms.push(w);
  }
  if (type === 'Income' && /\bsalary\b/.test(s)) { cats.filter(c => /salary|^Employment\(NET\)$/i.test(c)).forEach(c => pickCats.add(c)); }
  return { s, periods, type, cats: [...pickCats], terms };
}
function askRun(q) {
  const P = askParse(q); if (!P) return null; const a = t => spendAmt(t);
  const match = t => t.Type === P.type && (P.cats.length ? P.cats.includes(t.Category) : (P.terms.length || P.type !== 'Expenses' ? true : !ASIDE_OUT.test(t.Category || '')))
    && (!P.terms.length || P.terms.every(w => `${t.Details || ''} ${payeeOf(t) || ''}`.toLowerCase().includes(w)));
  const rows = allTx().filter(match);
  const sides = P.periods.map(p => { const l = rows.filter(t => { const d = pDate(t.Date); return d && d >= p.from && d < p.to; }); return { p, l, sum: l.reduce((x, t) => x + a(t), 0) }; });
  const what = [P.cats.join(', '), P.terms.map(w => `“${w}”`).join(' ')].filter(Boolean).join(' · ') || (P.type === 'Income' ? 'income' : P.type === 'Savings' ? 'savings & investing' : 'spending (family money left out)');
  return { P, sides, what, a };
}
function askLooksLike(q) { const s = String(q || '').toLowerCase().trim(); return s.length >= 5 && (/[?]|^(how|what|when|which|total|spent|spend|did)\b|\bvs\b/.test(s) || !!askPeriod(s)); }
function askAnswerHtml(q, compact) {
  const R = askRun(q); if (!R) return '';
  const S = R.sides[0], verb = R.P.type === 'Income' ? 'received' : R.P.type === 'Savings' ? 'put away' : 'spent';
  if (!S.l.length && (R.sides.length < 2 || !R.sides[1].l.length)) return `<section class="sec box"><p style="margin:0"><b>Nothing found</b> for ${esc(R.what)} in ${esc(S.p.label)}.</p><p class="small muted" style="margin:4px 0 0">Try a payee name as it appears in the bank (swiggy, amazon, cred), a category (food, shopping, card bills) and a time (october, last month, this year).</p></section>`;
  let head;
  if (R.sides.length > 1) { const [A, B] = R.sides, d = A.sum - B.sum;
    head = `<p class="hero-k" style="margin-top:0">${esc(R.what)}</p><h2 class="hero-v num">${inr(A.sum)} <span class="small">vs</span> ${inr(B.sum)}</h2>
      <p class="hero-s" style="margin:0">${esc(A.p.label)} vs ${esc(B.p.label)} · ${d >= 0 ? '+' : '−'}${inr(Math.abs(d))}${B.sum ? ` (${d >= 0 ? '+' : '−'}${Math.round(Math.abs(d) / B.sum * 100)}%)` : ''}</p>`;
  } else {
    const mons = Math.max(1, Math.round((Math.min(S.p.to, new Date(dayOnly(new Date()).getTime() + DAY)) - S.p.from) / (30.44 * DAY)));
    head = `<p class="hero-k" style="margin-top:0">${esc(R.what)} · ${esc(S.p.label)}</p><h2 class="hero-v num">${inr(S.sum)}</h2>
      <p class="hero-s" style="margin:0">${verb} in ${S.l.length} payment${S.l.length === 1 ? '' : 's'}${mons > 1 ? ` · about ${inr(S.sum / mons)} a month` : ''}</p>`;
  }
  if (compact) return `<section class="hero" style="margin-bottom:8px">${head}<button class="linkbtn" data-askopen="${esc(q)}" style="padding:4px 0 0">See the details ›</button></section>`;
  const all = R.sides.flatMap(x => x.l), by = {}, mon = {};
  all.forEach(t => { const k = payeeOf(t) || t.Category; by[k] = (by[k] || 0) + R.a(t); const mk = String(t.Date).slice(0, 7); mon[mk] = (mon[mk] || 0) + R.a(t); });
  const mk = Object.keys(mon).sort(), chart = mk.length >= 2 ? cBars(mk.map(k => MON[Number(k.slice(5)) - 1] + (k.slice(5) === '01' || k === mk[0] ? ' ' + k.slice(2, 4) : '')), [['', mk.map(k => mon[k]), 'var(--blue1)']]) : '';
  const recent = all.slice().sort((x, y) => String(y.Date).localeCompare(String(x.Date))).slice(0, 6);
  return `<section class="hero">${head}</section>
    ${chart ? `<section class="sec box"><div class="sec-h"><h3>By month</h3></div>${chart}</section>` : ''}
    <section class="sec box"><div class="sec-h"><h3>Who got it</h3></div>${cHBars(Object.entries(by).sort((x, y) => y[1] - x[1]).slice(0, 6))}</section>
    <section class="sec box"><div class="sec-h"><h3>Latest payments</h3></div>${recent.map(t => `<div class="kv"><span>${esc(payeeOf(t) || t.Category)}<br><span class="small muted">${esc(fDay(pDate(t.Date)))} · ${esc(t.Category)}</span></span><span class="num">${inr(R.a(t))}</span></div>`).join('')}</section>`;
}
function viewAsk() {
  const q = state.askQ || '', ex = ['how much on swiggy last 3 months', 'card bills this year vs last year', 'food online in october', 'family since may', 'salary this fy', 'amazon this month vs last month'];
  return `<section class="sec"><input class="inp" id="ask-q" type="search" enterkeyhint="search" autocomplete="off" placeholder="Ask – how much on swiggy in october?" value="${esc(q)}" style="margin:0 0 8px">
      <div style="display:flex;flex-wrap:wrap;gap:6px">${ex.map(x => `<button class="chip" data-askq="${esc(x)}" style="font-size:12px;padding:4px 10px;border-radius:14px;border:1px solid var(--line,#d9e2ee);background:none;color:inherit">${esc(x)}</button>`).join('')}</div></section>
    <div id="ask-out">${q ? askAnswerHtml(q) : '<p class="small muted" style="margin:4px">Type a payee, a category or both, and a time. Leave out the time for the last 12 months. Answers come from your bank data on this phone.</p>'}</div>`;
}
document.addEventListener('input', e => { if (!e.target || e.target.id !== 'ask-q') return; clearTimeout(state._askT); const v = e.target.value;
  state._askT = setTimeout(() => { state.askQ = v; const o = document.getElementById('ask-out'); if (o) o.innerHTML = v.trim() ? askAnswerHtml(v) : ''; }, 300); });
document.addEventListener('click', e => { const b = e.target.closest && e.target.closest('[data-askq],[data-askopen]'); if (!b) return; e.preventDefault();
  state.askQ = b.dataset.askq || b.dataset.askopen; if (b.dataset.askopen != null) { state.tab = 'ask'; state.homeQ = ''; window.scrollTo(0, 0); } render(); });

/* ======================================================================
   Bank balance ahead: day by day until a week after the next salary, with the lowest point
   ====================================================================== */
function balanceRun() {
  if (!state.data) return null; const own = bankAccounts().filter(a => !a.manual); if (!own.length) return null;
  const start = own.reduce((x, a) => x + a.bal, 0), all = allTx(), a = t => spendAmt(t);
  let ls = ''; for (const t of all) if (/^Bank/.test(t.Source || '')) { const k = String(t.Date).slice(0, 10); if (k > ls) ls = k; }
  const asOf = ls ? pDate(ls) : dayOnly(new Date()), t0 = dayOnly(new Date()), end = new Date(t0.getFullYear(), t0.getMonth() + 1, 10);
  const ymNow = ymKey(asOf), thisM = all.filter(t => t.Type === 'Expenses' && String(t.Date).startsWith(ymNow)), lim = activePlan().limits || {};
  const paidSip = new Set(statuses('sips').filter(x => x.st.s === 'paid').map(x => /PPF/i.test(x.it.name) ? 'PPF' : x.it.name.replace(/ Fund.*| Direct.*/i, '')));
  const paidBill = new Set(statuses('bills').filter(x => x.st.s === 'paid').map(x => x.it.name));
  const catPaid = re => thisM.filter(t => re.test(t.Category || '')).reduce((x, t) => x + a(t), 0);
  const ev = [];
  for (let k = 0; k < 3; k++) { const b = new Date(asOf.getFullYear(), asOf.getMonth() + k, 1); if (b > end) break; const cur = ymKey(b) === ymNow;
    for (const e of payEvents(b.getFullYear(), b.getMonth())) {
      const d = new Date(b.getFullYear(), b.getMonth(), e.d); if (d <= asOf || d > end || e.kind === 'stmt' || e.kind === 'card') continue;
      if (cur && ((e.kind === 'save' && paidSip.has(e.name)) || (e.kind === 'bill' && paidBill.has(e.name)) || (e.name === 'Rent' && catPaid(/^Housing$/) >= 0.9 * (Number(lim.Housing) || 1e12))
        || (e.kind === 'loan' && catPaid(/^Loans\/EMI$/) >= 0.9 * e.amt) || (e.name === 'LIC premium' && thisM.some(t => /LIC/i.test(t.Details || ''))))) continue;
      if (e.kind === 'in' && cur && cushion().landed) continue;
      ev.push({ d, name: e.name, amt: e.kind === 'in' ? e.amt : -e.amt, kind: e.kind });
    } }
  for (const c of state.docs.ccards || []) { const d = cardNextDue(c); if (!d || d <= asOf || d > end) continue; const o = Number(c.outstanding) || 0, b = Number(c.budget) || 0; if (!o && !b) continue;
    ev.push({ d, name: c.name + ' bill', amt: -(o || b), kind: 'card', est: !o }); }
  const SKIP = /^(Housing|Credit Card Bills|Loans\/EMI|Insurance|Family & Transfers|Donation)$/, oo = oneOffMap(), from90 = new Date(asOf.getTime() - 90 * DAY);
  const daily = all.filter(t => t.Type === 'Expenses' && !SKIP.test(t.Category || '') && !ASIDE_OUT.test(t.Category || '') && !oo.has(txKey(t)) && (() => { const d = pDate(t.Date); return d && d > from90 && d <= asOf; })()).reduce((x, t) => x + a(t), 0) / 90;
  ev.sort((x, y) => x.d - y.d);
  const pts = [], labels = []; let bal = start, low = { v: start, d: asOf }, run = [];
  for (let d = new Date(asOf.getTime() + DAY); d <= end; d = new Date(d.getTime() + DAY)) {
    bal -= daily; for (const e of ev.filter(x => x.d.getTime() === d.getTime())) { bal += e.amt; run.push(Object.assign({ bal }, e)); }
    pts.push(Math.round(bal)); labels.push(`${d.getDate()} ${MON[d.getMonth()]}`); if (bal < low.v) low = { v: bal, d: new Date(d) };
  }
  return { start, asOf, end, daily, ev: run, pts, labels, low, own };
}
const BAL_BUFFER = 5000;
function viewBalance() {
  const B = balanceRun(); if (!B) return '<div class="empty">Sync Excel first – this needs your bank balances.</div>';
  const bad = B.low.v < 0, warn = B.low.v < BAL_BUFFER;
  return `<section class="hero"><p class="hero-k" style="margin-top:0">Lowest point before ${esc(fDay(B.end))}</p><h2 class="hero-v num ${bad ? 'bad' : warn ? 'warn' : ''}">${inr(B.low.v)}</h2>
      <p class="hero-s" style="margin:0">on ${esc(fDay(B.low.d))} · starting from ${inr(B.start)} in your banks (${esc(fDay(B.asOf))})</p></section>
    <section class="sec box"><div class="sec-h"><h3>Balance, day by day</h3></div>${cLine([['Bank balance', B.pts, bad ? 'var(--bad)' : 'var(--blue1)'], ['Keep at least', B.pts.map(() => BAL_BUFFER), '#6b7a90', true]], B.labels)}
      <p class="small ${bad ? 'bad' : warn ? 'warn' : 'good'}" style="margin:6px 0 0">${bad ? `You’d go ${inr(-B.low.v)} short on ${esc(fDay(B.low.d))}. Move money in before then, or push a payment to after salary.` : warn ? `Tight around ${esc(fDay(B.low.d))} – keep spending light until then.` : 'You stay comfortable all the way ✓'}</p></section>
    <section class="sec box"><div class="sec-h"><h3>What moves it</h3></div>
      ${B.ev.map(e => `<div class="kv"><span>${esc(fDay(e.d))} · ${esc(e.name)}${e.est ? ' <span class="small muted">(card limit – update what you owe)</span>' : ''}</span><span class="num ${e.amt > 0 ? 'good' : ''}" style="text-align:right">${e.amt > 0 ? '+' : '−'}${inr(Math.abs(e.amt))}<br><span class="small muted">left ${inr(e.bal)}</span></span></div>`).join('') || '<p class="small muted">No fixed payments left in this window.</p>'}
      <div class="kv"><span>Day-to-day spending<br><span class="small muted">your 3-month average, every day</span></span><span class="num">−${inr(B.daily)} a day</span></div>
      <p class="small muted" style="margin:8px 0 0">Dates and amounts come from your plan, SIPs, bills, loans and what you owe on each card. Payments already seen in the bank this month are left out. The joint emergency account isn’t counted.</p></section>`;
}
function homeBalanceStrip() { const B = balanceRun(); if (!B || B.low.v >= BAL_BUFFER) return '';
  return `<button class="strip" data-gotab="balance"><span class="strip-i ${B.low.v < 0 ? 'bad' : 'warn'}">📉</span><span class="strip-t"><span>Bank balance dips to ${inr(B.low.v)}</span><b class="num">on ${esc(fDay(B.low.d))}</b></span><span class="strip-a">See ›</span></button>`; }

/* ======================================================================
   Card money set aside: count card swipes when they happen, not when the bill is paid
   ====================================================================== */
function cardAside() {
  const list = state.docs.ccards || [], owe = list.reduce((x, c) => x + (Number(c.outstanding) || 0), 0), banks = bankAccounts().filter(a => !a.manual).reduce((x, a) => x + a.bal, 0);
  const ym = budgetYm(), billsPaid = allTx().filter(t => t.Type === 'Expenses' && /^Credit Card Bills$/.test(t.Category || '') && String(t.Date).startsWith(ym)).reduce((x, t) => x + spendAmt(t), 0);
  const spent = budgetSpent(), asSwiped = spent - billsPaid + owe;
  return { owe, banks, free: banks - owe, billsPaid, spent, asSwiped };
}
function viewCardAside(full) {
  const A = cardAside(); if (!(state.docs.ccards || []).length) return '';
  return `<section class="sec box"><div class="sec-h"><h3>💳 Money set aside for card bills</h3></div>
    <div class="kv"><span>In your banks</span><span class="num">${inr(A.banks)}</span></div>
    <div class="kv"><span>Already swiped on cards<br><span class="small muted">treat it as spent – it’s waiting for the bill</span></span><span class="num">−${inr(A.owe)}</span></div>
    <div class="kv"><span><b>Really yours to spend</b></span><b class="num ${A.free < 0 ? 'bad' : 'good'}">${inr(A.free)}</b></div>
    ${full ? `<div class="kv"><span>This month, counted as swiped<br><span class="small muted">spent ${inr(A.spent)} − card bills paid ${inr(A.billsPaid)} (last month’s swipes) + swiped now ${inr(A.owe)}</span></span><b class="num">${inr(A.asSwiped)}</b></div>` : ''}
    <p class="small muted" style="margin:8px 0 0">Tap <b>＋ Swipe</b> on a card after you use it, or update “You owe now” from the card app – then the bill is never a surprise.</p></section>`;
}
function viewSwipeForm() { const i = state.swipeFor, c = (state.docs.ccards || [])[i]; if (!c) return '';
  return `<section class="card"><h2 style="margin-top:0">Swipe on ${esc(c.name)}</h2><p class="small muted" style="margin:0 0 8px">Owed now ${inr(Number(c.outstanding) || 0)}</p>
    <label class="f" for="sw-amt">Amount (₹)</label><input class="inp num" id="sw-amt" inputmode="decimal" autofocus>
    <label class="f" for="sw-note">What for (optional)</label><input class="inp" id="sw-note" placeholder="e.g. groceries">
    <button class="primary" id="sw-save">Add to what I owe</button><button class="secondary" id="sw-cancel">Cancel</button></section>`; }
document.addEventListener('click', async e => {
  const t = e.target.closest && e.target.closest('[data-swipe],#sw-save,#sw-cancel'); if (!t) return; e.preventDefault();
  if (t.dataset.swipe != null) { state.swipeFor = Number(t.dataset.swipe); window.scrollTo(0, 0); render(); return; }
  if (t.id === 'sw-cancel') { state.swipeFor = null; render(); return; }
  const c = (state.docs.ccards || [])[state.swipeFor], amt = numOf(document.getElementById('sw-amt').value); if (!c || !(amt > 0)) { toast('Type the amount'); return; }
  c.outstanding = Math.round(((Number(c.outstanding) || 0) + amt) * 100) / 100; c.updated = isoToday();
  c.swipes = [...(c.swipes || []), { d: isoToday(), amt, note: (document.getElementById('sw-note').value || '').trim() }].slice(-60);
  state.swipeFor = null; render();
  try { await saveDoc('ccards', `Card swipe ${c.name}`); toast(`${inr(amt)} added to ${c.name}`); } catch (er) { toast('Couldn’t save to GitHub – try again'); }
});

/* ======================================================================
   Goals: ahead / on track / at risk today
   ====================================================================== */
function goalPace(g) {
  const target = Number(g.target) || 0; if (!target || !g.date) return null;
  const have = (Number(g.saved) || 0) + linkedValue(g), base = Object.assign({}, g, { saved: 0, links: [] }), at = S => goalCalc(Object.assign({}, base, { saved: S }), 0).atDate;
  let needNow = 0; if (at(0) < target) { let lo = 0, hi = target; for (let i = 0; i < 40; i++) { const mid = (lo + hi) / 2; if (at(mid) >= target) hi = mid; else lo = mid; } needNow = hi; }
  const c = goalCalc(g, 0), more = Math.max(0, c.need - (Number(g.monthly) || 0));
  const st = !needNow || have >= needNow * 1.05 + 1 ? 'ahead' : have >= needNow * 0.95 ? 'on' : 'risk';
  return { st, have, needNow, gap: needNow - have, more };
}
function goalPaceTag(g) { const p = goalPace(g); if (!p) return '';
  const L = { ahead: ['good', 'Ahead', p.needNow ? `${inr(p.have - p.needNow)} more than you need today` : 'nothing more needed today'], on: ['good', 'On track', `you have what you need today (${inr(p.needNow)})`], risk: ['bad', 'At risk', `${inr(p.gap)} behind today – catch up with ${inr(p.more)} more a month`] }[p.st];
  return `<p class="small" style="margin:0 0 4px"><b class="${L[0]}" style="border:1px solid currentColor;border-radius:10px;padding:0 7px">${L[1]}</b> <span class="muted">${esc(L[2])}</span></p>`; }

/* ======================================================================
   Unusual spending: a category well above its usual by this day of the month
   ====================================================================== */
function unusualCats(ym) {
  ym = ym || budgetYm(); const d0 = pDate(ym + '-01'); if (!d0) return {};
  const today = dayOnly(new Date()), day = ymKey(today) === ym ? today.getDate() : 31, a = t => spendAmt(t);
  const SKIP = /^(Housing|Credit Card Bills|Loans\/EMI|Insurance|Family & Transfers|Donation)$/, tx = allTx().filter(t => t.Type === 'Expenses' && !SKIP.test(t.Category || '') && !ASIDE_OUT.test(t.Category || ''));
  const now = {}, past = {}, prevKeys = [1, 2, 3, 4, 5, 6].map(i => ymKey(new Date(d0.getFullYear(), d0.getMonth() - i, 1)));
  for (const t of tx) { const k = String(t.Date).slice(0, 7), dd = Number(String(t.Date).slice(8, 10)); if (dd > day) continue;
    if (k === ym) now[t.Category] = (now[t.Category] || 0) + a(t); else if (prevKeys.includes(k)) past[t.Category] = (past[t.Category] || 0) + a(t); }
  const out = {};
  for (const [c, v] of Object.entries(now)) { const avg = (past[c] || 0) / 6;
    if (avg < 300 && v >= 3000) out[c] = { v, avg, x: null, label: 'new this month' };
    else if (avg >= 300 && v >= 1.6 * avg && v - avg >= 1500) out[c] = { v, avg, x: v / avg, label: `${(v / avg).toFixed(1)}× usual` }; }
  return out;
}
function homeUnusualStrip() { const u = Object.entries(unusualCats()).filter(([, x]) => x.x == null || x.x >= 2).sort((p, q) => (q[1].v - q[1].avg) - (p[1].v - p[1].avg))[0]; if (!u) return '';
  return `<button class="strip" data-gotab="money"><span class="strip-i warn">⚠</span><span class="strip-t"><span>${esc(u[0])} is ${esc(u[1].label)}</span><b class="num">${inr(u[1].v)} vs ~${inr(u[1].avg)} by now</b></span><span class="strip-a">See ›</span></button>`; }

/* ======================================================================
   Weekly look-back: this week against your usual week
   ====================================================================== */
function weekBack(w) {
  const all = allTx(), oo = oneOffMap(), FIX = /^(Housing|Credit Card Bills|Loans\/EMI|Insurance|Family & Transfers|Donation)$/, a = t => spendAmt(t);
  const flex = all.filter(t => t.Type === 'Expenses' && !FIX.test(t.Category || '') && !ASIDE_OUT.test(t.Category || '') && !oo.has(txKey(t)));
  const win = k => { const to = new Date(w.last.getTime() - k * 7 * DAY), fr = new Date(to.getTime() - 6 * DAY), fs = ymdOf(fr), ts = ymdOf(to); return flex.filter(t => { const s = String(t.Date).slice(0, 10); return s >= fs && s <= ts; }); };
  const cur = win(0), prev = [1, 2, 3, 4, 5, 6, 7, 8].map(win), usual = prev.reduce((x, l) => x + l.reduce((y, t) => y + a(t), 0), 0) / 8;
  const cc = {}, pc = {}; cur.forEach(t => { cc[t.Category] = (cc[t.Category] || 0) + a(t); }); prev.flat().forEach(t => { pc[t.Category] = (pc[t.Category] || 0) + a(t) / 8; });
  const ch = Object.keys({ ...cc, ...pc }).map(c => [c, (cc[c] || 0) - (pc[c] || 0)]).sort((x, y) => y[1] - x[1]);
  const big = cur.slice().sort((x, y) => a(y) - a(x))[0];
  return { now: cur.reduce((x, t) => x + a(t), 0), usual, up: ch[0] && ch[0][1] >= 300 ? ch[0] : null, down: ch.length && ch[ch.length - 1][1] <= -300 ? ch[ch.length - 1] : null, big: big ? [payeeOf(big) || big.Category, a(big), big.Category] : null };
}

/* ======================================================================
   Money rules scorecard: the rules of thumb checked against your own numbers
   ====================================================================== */
function moneyRules() {
  if (!state.data) return [];
  const net = netPay(), w = worthNow(), pct = x => Math.round(x * 100) + '%', out = [];
  const add = (name, ok, now, want, fix, tab) => out.push({ name, ok, now, want, fix, tab });
  if (isFinite(net) && net > 0) {
    const emi = allLoans().filter(l => !l.cleared && l.left > 0).reduce((a, l) => a + (Number(l.emi) || 0), 0);
    add('All EMIs under 30% of take-home', emi / net <= 0.3, `${pct(emi / net)} (${inr(emi)})`, '≤ 30%', 'Don’t take a new loan until an old one ends.', 'loans');
    const sip = Object.values(sipPlanGet()).reduce((a, v) => a + (Number(v) || 0), 0) + (state.docs.sips || []).filter(x => /PPF/i.test(x.name)).reduce((a, x) => a + (Number(x.amount) || 0), 0);
    { const nw2 = needsWants(), ex = nw2.need + nw2.want + nw2.mixed; add('Spending under 50% of income (3-month average)', ex / (nw2.net || 1) <= 0.5, `${pct(ex / (nw2.net || 1))} (${inr(ex)})`, '< 50%', 'Cut wants first – food online, shopping, Paytm. See the 50/30/20 split in Wallet Score.', 'wallet'); }
    const sipL = sip + licMonthly(); add('SIPs + PPF + LIC at least 30% of take-home', sipL / net >= 0.3, `${pct(sipL / net)} (${inr(sipL)})`, '≥ 30%', `Add ${inr(Math.max(0, 0.3 * net - sipL))} a month – or step up 10% next April.`, 'sips');
    const xc = excelCover(), life = Number((state.docs.profile || {}).lifeCover) || (xc && xc.life) || 0;
    if (life) add('Life cover at least 10× yearly income', life >= net * 12 * 10, inr(life), inr(net * 120), 'Top up the term plan (not LIC).', 'cover');
    const health = Number((state.docs.profile || {}).healthCover) || (xc && xc.health) || 0;
    if (health) add('Health cover at least ₹5 lakh', health >= 500000, inr(health), '₹5,00,000', 'Buy a personal health policy or super top-up.', 'cover');
  }
  const P = efPlanGet(), base = num(P.base) || 0;
  if (base) { const have = w.banks.reduce((a, x) => a + x.bal, 0) + efLiquid(), mo = have / base, tgt = efMonths();
    add(`Emergency fund: ${tgt} months of expenses`, mo >= tgt, `${mo.toFixed(1)} months (${inr(have)})`, `${tgt} months (${inr(tgt * base)})`, 'Keep sending the monthly amount to the joint account; extra money goes here first.', 'ef'); }
  const cards = state.docs.ccards || [], lim = cards.reduce((a, c) => a + (Number(c.limit) || 0), 0), owe = cards.reduce((a, c) => a + (Number(c.outstanding) || 0), 0);
  if (lim) add('Credit cards under 30% of the limit', owe / lim <= 0.3, `${pct(owe / lim)} (${inr(owe)})`, '≤ 30% (10% is best)', 'Pay part of the bill before the statement date.', 'ccards');
  const hs = invHoldings().filter(h => h.units > 1e-6), isSt = h => /stock|share|etf/i.test(h.type || '') || (h.code && !/^\d+$/.test(h.code));
  const penny = hs.filter(h => isSt(h) && h.price != null && h.price < 10);
  add('No shares priced under ₹10', !penny.length, penny.length ? penny.map(h => h.name.split(' ')[0]).join(', ') : 'none', 'none', 'Exit them when you can and move the money to a SIP fund.', 'holdings');
  const funds = hs.filter(h => !isSt(h) && (Number(h.value) || 0) > 0);
  add('At most 6 mutual funds', funds.length <= 6, `${funds.length} funds`, '≤ 6', 'Stop the small one-off funds; keep adding only to your core SIPs.', 'holdings');
  const k = kpis(), sr = savingsRateAdj(), st = n(k.savings_target) || 0.2;
  if (sr) add('Savings rate on target this year', sr >= st, pct(sr), pct(st), 'Keep one-offs and card bills in check – see “Why over the limit?”.', 'whyover');
  const cur = budgetYm(), d0 = pDate(cur + '-01'), prev = ymKey(new Date(d0.getFullYear(), d0.getMonth() - 1, 1)), D = whyOverData(prev);
  if (isFinite(D.limit) && D.limit > 0) add(`Spending within the limit in ${MONF[pDate(prev + '-01').getMonth()]}`, D.spent <= D.limit, inr(D.spent), `≤ ${inr(D.limit)}`, 'Give the ₹0 categories a limit in Plan so the limit is real.', 'whyover');
  return out;
}

function homeRulesStrip() { const R = moneyRules(), bad = R.filter(r => !r.ok); if (!R.length || !bad.length) return '';
  return `<button class="strip" data-gotab="rules"><span class="strip-i warn">📏</span><span class="strip-t"><span>Money rules: ${R.length - bad.length} of ${R.length} kept</span><b class="num">${esc(bad[0].name)}</b></span><span class="strip-a">See ›</span></button>`; }

/* ======================================================================
   Goals: safe-money glide path and the target in future rupees
   ====================================================================== */
function goalMonthsLeft(g) { const [y, m] = String(g.date || '').split('-').map(Number); if (!y) return null; const t = new Date(); return (y - t.getFullYear()) * 12 + (m - 1 - t.getMonth()); }
function goalGlideTag(g) {
  const mL = goalMonthsLeft(g); if (mL == null || mL < 0) return '';
  const links = (g.links || []).map(nm => invHoldings().find(h => h.name === nm)).filter(Boolean), safeRe = /debt|gilt|liquid|overnight|money market|fd|ppf|bond/i;
  const total = (Number(g.saved) || 0) + linkedValue(g), safe = (Number(g.saved) || 0) + links.filter(h => safeRe.test((h.type || '') + ' ' + h.name)).reduce((a, h) => a + (Number(h.value) || 0), 0);
  if (mL > 36) { const d = new Date(); d.setMonth(d.getMonth() + mL - 36);
    return `<p class="small muted" style="margin:0 0 4px">🛬 From ${MON[d.getMonth()]} ${d.getFullYear()} start moving this money to safer funds – about a third each year, all safe a year before ${esc(monthsLabel(mL))}.</p>`; }
  const share = Math.max(0, Math.min(1, (36 - mL) / 24)), want = share * total, move = Math.max(0, want - safe);
  return `<p class="small ${move > 500 ? 'warn' : 'good'}" style="margin:0 0 4px">🛬 ${mL} months left – keep ${Math.round(share * 100)}% (${inr(want)}) in safe funds now${move > 500 ? `: move ${inr(move)} from equity to a debt or liquid fund` : ' ✓'}.</p>`;
}
function goalInflTag(g) {
  const mL = goalMonthsLeft(g), t = Number(g.target) || 0; if (mL == null || mL < 24 || !t) return '';
  const rate = /educat|school|college|study/i.test(g.name || '') ? 10 : 6, fut = t * Math.pow(1 + rate / 100, mL / 12), at = goalCalc(g, 0).atDate, cov = Math.round(at / fut * 100);
  return `<p class="small muted" style="margin:0 0 4px">📈 If ${inr(t)} is in today’s money, it’s <b>${inr(fut)}</b> by ${esc(monthsLabel(mL))} (${rate}% ${rate === 10 ? 'education ' : ''}inflation) – you’re on course for <b class="${cov >= 100 ? 'good' : 'warn'}">${cov}%</b> of that.</p>`;
}

/* ======================================================================
   Market crash test: equity falls by X% – what happens to net worth, goals and the emergency fund
   ====================================================================== */
function crashRun(f) {
  const w = worthNow(), hs = invHoldings().filter(h => h.units > 1e-6), safeRe = /debt|gilt|liquid|overnight|money market|bond/i;
  const eq = hs.filter(h => !safeRe.test((h.type || '') + ' ' + h.name)), eqV = eq.reduce((a, h) => a + (Number(h.value) || 0), 0), loss = eqV * f;
  const goals = (state.docs.goals || []).filter(g => Number(g.target) > 0).map(g => {
    const links = (g.links || []).map(nm => hs.find(h => h.name === nm)).filter(Boolean), cut = links.filter(h => !safeRe.test((h.type || '') + ' ' + h.name)).reduce((a, h) => a + (Number(h.value) || 0), 0) * f;
    const before = goalCalc(g, 0).atDate, after = goalCalc(Object.assign({}, g, { saved: (Number(g.saved) || 0) + linkedValue(g) - cut, links: [] }), 0).atDate;
    return { name: g.name, target: Number(g.target), before, after, cut };
  });
  const P = efPlanGet(), efHave = w.banks.reduce((a, x) => a + x.bal, 0) + efLiquid();
  return { f, net: w.net, after: w.net - loss, eqV, loss, goals, efHave, efTgt: efMonths() * (num(P.base) || 0), years: Math.log(1 / (1 - f)) / Math.log(1.12) };
}

function crashOut(f) {
  const C = crashRun(f / 100);
  return `<section class="hero"><p class="hero-k" style="margin-top:0">Net worth after a ${f}% fall</p><h2 class="hero-v num">${inr(C.after)}</h2>
      <p class="hero-s" style="margin:0">from ${inr(C.net)} · −${inr(C.loss)} (${C.net ? Math.round(C.loss / C.net * 100) : 0}% of net worth) · about ${C.years < 1 ? Math.round(C.years * 12) + ' months' : C.years.toFixed(1) + ' years'} to recover at 12% a year</p></section>
    <section class="sec box"><div class="sec-h"><h3>Your goals</h3></div>
      ${C.goals.map(g => `<div class="kv"><span>${esc(g.name)}<br><span class="small muted">${g.cut ? `linked funds −${inr(g.cut)}` : 'no equity linked'}</span></span><span class="num" style="text-align:right">${inr(g.after)}<br><span class="small ${g.after >= g.target ? 'good' : 'warn'}">${g.after >= g.target ? 'still reaches ✓' : `short ${inr(g.target - g.after)}`}</span></span></div>`).join('') || '<p class="small muted">No goals yet.</p>'}
      <p class="small muted" style="margin:6px 0 0">Goal figures assume the market then grows at each goal’s usual return – a fall early on hurts much less than one near the goal date. That’s why the 🛬 safe-money plan matters.</p></section>
    <section class="sec box"><div class="sec-h"><h3>Emergency fund</h3></div>
      <p class="small ${C.efHave >= C.efTgt ? 'good' : ''}" style="margin:0">${inr(C.efHave)} in banks and liquid funds – a crash doesn’t touch it ✓. ${C.efHave < C.efTgt ? `It’s still ${inr(C.efTgt - C.efHave)} short of your ${efMonths()}-month target, so keep building it.` : ''}</p>
      <p class="small muted" style="margin:6px 0 0">What to do in a real fall: keep every SIP running, don’t sell, and put extra money in only from bonus or free cash (Price-drop watch).</p></section>`;
}
document.addEventListener('input', e => { if (!e.target || e.target.id !== 'cr-f') return; state.crashF = Number(e.target.value);
  const v = document.getElementById('cr-v'), o = document.getElementById('cr-out'); if (v) v.textContent = state.crashF + '%'; if (o) o.innerHTML = crashOut(state.crashF); });

/* ======================================================================
   Lock-ins: when each piece of money becomes free to use
   ====================================================================== */
function lockins() {
  const t = dayOnly(new Date()), out = [], cell = (sh, l) => { const c = sheetRowRaw(sh, l); return c ? String(c[1] || '').trim() : ''; }, pd = s => { const d = new Date(s); return isNaN(d) ? null : d; };
  const fy = d => d.getMonth() >= 3 ? d.getFullYear() : d.getFullYear() - 1, x = inv() || {};
  const open = pd(cell('Savings Schemes', 'Account opened')), mat = pd(cell('Savings Schemes', 'Maturity date')), ppfB = Number((x.ppf || {}).balance) || 0;
  if (open) { const f0 = fy(open), loanFrom = new Date(f0 + 2, 3, 1), loanTo = new Date(f0 + 6, 2, 31), wdFrom = new Date(f0 + 6, 3, 1);
    out.push({ name: 'PPF', v: ppfB, free: mat, now: t >= wdFrom ? 'part withdrawal allowed (once a year)' : t >= loanFrom && t <= loanTo ? 'loan allowed now (up to 25% of the balance 2 years ago)' : 'locked',
      steps: [[loanFrom, 'Loan allowed (to ' + fDay(loanTo) + ')'], [wdFrom, 'Part withdrawal, up to 50%, once a year'], [mat, 'Matures – take it all, or extend in 5-year blocks']].filter(s => s[0]) }); }
  const lstart = cell('LIC', 'Policy start'), lmat = pd('1 ' + cell('LIC', 'Policy maturity')), lpaid = (() => { const c = sheetRowRaw('LIC', 'Paid so far'); return c ? num(c[1]) || 0 : 0; })();
  if (lmat) { const s = pd('1 ' + lstart), sur = s ? new Date(s.getFullYear() + 2, s.getMonth(), 1) : null, last = pd('1 ' + cell('LIC', 'Last premium due'));
    out.push({ name: 'LIC policy', v: lpaid, vLab: 'paid so far', free: lmat, now: sur && t >= sur ? 'can be surrendered (you get back much less than paid)' : 'locked',
      steps: [[sur, 'Surrender value starts (after 2 years of premiums)'], [last, 'Last premium'], [lmat, 'Maturity payout']].filter(s => s[0]) }); }
  const epf = x.epf || {}; if (Number(epf.value)) out.push({ name: 'EPF + EPS pension', v: Number(epf.value), free: null, now: 'locked until you retire (58) – part withdrawals allowed for a home, education, marriage or illness',
    steps: [[null, 'Leaving a job: transfer it, don’t withdraw – it keeps earning ' + (cell('Savings Schemes', 'EPF interest rate') || '8.25%')]] });
  for (const o of state.docs.others || []) { const m = pd(o.maturity);
    out.push({ inBanks: o.type === 'Savings account', name: o.name, v: Number(o.value || o.invested) || 0, free: m, now: !m || m <= t ? 'free any time' : 'locked till maturity (early exit has a penalty)', steps: m ? [[m, 'Matures']] : [] }); }
  for (const h of invHoldings().filter(h => h.units > 1e-6 && /elss|tax ?saver/i.test(h.name + ' ' + (h.type || '')))) out.push({ name: h.name, v: Number(h.value) || 0, free: null, now: 'each SIP instalment is locked 3 years from its date', steps: [] });
  const stuck = h => h.priceDate && (t - pDate(h.priceDate)) > 30 * DAY && !/^\d+$/.test(h.code || '');      // a stock with no price for a month: suspended, can't be sold
  const hs = invHoldings().filter(h => h.units > 1e-6 && !/elss|tax ?saver/i.test(h.name)), liq = hs.filter(h => !stuck(h)).reduce((a, h) => a + (Number(h.value) || 0), 0);
  if (liq) out.push({ name: 'Mutual funds and stocks', v: liq, free: t, now: 'free any time (2–3 working days to reach your bank; small exit load within a year on some funds)', steps: [] });
  for (const h of hs.filter(stuck)) out.push({ name: h.name, v: Number(h.value) || 0, free: null, now: `stuck – no trading since ${fDay(pDate(h.priceDate))} (suspended), can’t be sold for now`, steps: [] });
  return out;
}


/* ======================================================================
   Safe to spend today: what's left of this month's limit after the fixed payments still to come, per day
   ====================================================================== */
function safeToday() {
  if (!state.data) return null; const ym = budgetYm(), net = netPay(ym), lim = spendLimit(net, activePlan()); if (!isFinite(lim) || lim <= 0) return null;
  const spent = budgetSpent(ym), t = dayOnly(new Date()), [y, m] = ym.split('-').map(Number), end = new Date(y, m, 0), daysLeft = Math.max(1, Math.round((end - t) / DAY) + 1);
  const B = balanceRun(), fixed = B ? B.ev.filter(e => e.amt < 0 && e.kind !== 'save' && e.d >= t && e.d <= end) : [], fixedLeft = fixed.reduce((a, e) => a - e.amt, 0);
  const left = lim - spent - fixedLeft;
  return { lim, spent, fixed, fixedLeft, left, daysLeft, perDay: Math.max(0, left / daysLeft), end, low: B ? B.low : null };
}
function homeSafeCard() {
  const S = safeToday(); if (!S) return '';
  const over = S.left <= 0;
  return `<button class="strip" data-gotab="mplan"><span class="strip-i ${over ? 'bad' : 'good'}">🪙</span><span class="strip-t"><span>Safe to spend today</span><b class="num ${over ? 'bad' : ''}">${over ? '₹0 – essentials only' : inr(S.perDay) + ' a day'}</b></span><span class="strip-a small">${over ? `over by ${inr(-S.left)}` : `${S.daysLeft} days left`}</span></button>`;
}
function viewSafeToday() {
  const S = safeToday(); if (!S) return '';
  return `<section class="sec box"><div class="sec-h"><h3>🪙 Safe to spend today</h3><b class="num ${S.left <= 0 ? 'bad' : 'good'}">${S.left <= 0 ? '₹0' : inr(S.perDay) + '/day'}</b></div>
    <div class="kv"><span>This month’s limit</span><span class="num">${inr(S.lim)}</span></div>
    <div class="kv"><span>Spent so far</span><span class="num">−${inr(S.spent)}</span></div>
    <div class="kv"><span>Fixed payments still to come<br><span class="small muted">${esc(S.fixed.map(e => `${e.name} ${fDay(e.d)}`).join(' · ') || 'none')}</span></span><span class="num">−${inr(S.fixedLeft)}</span></div>
    <div class="kv"><span><b>Left for day-to-day</b><br><span class="small muted">${S.daysLeft} days to ${esc(fDay(S.end))}</span></span><b class="num ${S.left <= 0 ? 'bad' : ''}">${inr(S.left)}</b></div>
    ${S.left <= 0 ? `<p class="small bad" style="margin:6px 0 0">Over the limit this month – groceries, travel to work and bills only until salary. <button class="linkbtn" data-gotab="whyover" style="padding:0">See why</button></p>` : ''}</section>`;
}

/* ======================================================================
   Suggested limits: categories you spend on with no limit (₹0) get one from the 6-month average
   ====================================================================== */
function suggestLimits() {
  const p = activePlan(), lim = Object.assign({}, p.limits || {}), oo = oneOffMap(), cur = budgetYm(), d0 = pDate(cur + '-01'), a = t => spendAmt(t);
  const months = [1, 2, 3, 4, 5, 6].map(i => ymKey(new Date(d0.getFullYear(), d0.getMonth() - i, 1))), by = {};
  for (const t of allTx()) { if (t.Type !== 'Expenses' || ASIDE_OUT.test(t.Category || '') || oo.has(txKey(t)) || !months.includes(String(t.Date).slice(0, 7))) continue; by[t.Category] = (by[t.Category] || 0) + a(t); }
  const rows = Object.entries(by).filter(([c]) => !(Number(lim[c]) > 0)).map(([c, v]) => ({ c, avg: v / 6, sug: Math.max(500, Math.ceil(v / 6 / 500) * 500) })).filter(r => r.avg >= 200).sort((x, y) => y.sug - x.sug);
  const net = netPay(), room = isFinite(net) ? net - (Number(p.savings) || 0) - planTotal(p) : 0, need = rows.reduce((x, r) => x + r.sug, 0);
  return { rows, need, room, fits: need <= room, plan: p };
}
function viewSuggestLimits() {
  const S = suggestLimits(); if (!S.rows.length || !state.plan) return '';
  return `<section class="sec box"><div class="sec-h"><h3>Suggested limits for ₹0 categories</h3><span class="small num">${inr(S.need)}</span></div>
    <p class="small muted" style="margin:0 0 6px">You spend on these every month but your plan gives them nothing, so every rupee counts as “over”. Suggested from your 6-month average (one-offs left out), rounded up to ₹500.</p>
    ${S.rows.map(r => `<div class="kv"><span>${esc(r.c)}<br><span class="small muted">average ${inr(r.avg)}</span></span><b class="num">${inr(r.sug)}</b></div>`).join('')}
    ${S.fits ? `<p class="small good" style="margin:8px 0">Fits – your take-home has ${inr(S.room)} not given to any limit yet.</p><button class="primary" id="sl-use">Use these limits</button>`
      : `<p class="small warn" style="margin:8px 0">These don’t fit: after the ₹${(Number(S.plan.savings) || 0).toLocaleString('en-IN')} saving and your other limits, only ${inr(Math.max(0, S.room))} of take-home is free – <b>${inr(S.need - Math.max(0, S.room))} a month short</b>. Your usual spending is more than your plan allows, so something has to give:</p>
        <p class="small" style="margin:0 0 4px">1. Put these on a credit card so they sit inside the ₹${(Number((S.plan.limits || {})['Credit Card Bills']) || 0).toLocaleString('en-IN')} card limit (your plan’s idea) – then cut card spending to match.<br>2. Or cut the biggest ones – ${esc(S.rows.slice(0, 3).map(r => r.c).join(', '))} – by about ${inr((S.need - Math.max(0, S.room)) / 3)} each.<br>3. Lowering the saving is the last resort.</p>
        <button class="secondary" data-gotab="budget">Open Plan to rebalance</button>`}</section>`;
}
document.addEventListener('click', async e => {
  const b = e.target.closest && e.target.closest('#sl-use'); if (!b) return; e.preventDefault();
  const S = suggestLimits(), k = S.fits || S.need <= 0 ? 1 : Math.max(0, S.room) / S.need, limits = Object.assign({}, S.plan.limits || {});
  S.rows.forEach(r => { limits[r.c] = Math.max(0, Math.floor(r.sug * k / 100) * 100); });
  const plan = Object.assign({}, S.plan, { limits, netPay: netPay(), updatedAt: new Date().toISOString() }), old = state.plan;
  state.plan = plan; LS.set('plan', plan); b.disabled = true; b.textContent = 'Saving…';
  try { await GH.putJson('plan.json', plan, 'Plan: limits for ₹0 categories'); toast('Limits added – Excel picks them up at the next sync'); } catch (er) { state.plan = old; LS.set('plan', old); toast(er.message || 'Couldn’t reach GitHub'); }
  render();
});

/* ======================================================================
   Stock watch: suspended / no trades, very cheap shares, big falls from what you paid
   ====================================================================== */
function stockFlags() {
  const t = dayOnly(new Date()), isSt = h => /stock|share|etf/i.test(h.type || '') || (h.code && !/^\d+$/.test(h.code));
  return invHoldings().filter(h => h.units > 1e-6 && isSt(h)).map(h => {
    const why = [], age = h.priceDate ? Math.round((t - pDate(h.priceDate)) / DAY) : null, fall = h.invested > 0 ? 1 - h.value / h.invested : 0;
    if (h.priceOdd) why.push(['bad', `price looked wrong (₹${h.priceOdd}) – ignored`]);
    if (age != null && age > 7) why.push(['bad', `no trades for ${age} days – likely suspended`]);
    if (h.price != null && h.price < 10) why.push(['warn', `₹${h.price} a share – very cheap, very risky`]);
    if (fall >= 0.4) why.push(['bad', `${Math.round(fall * 100)}% below what you paid`]);
    const tip = age != null && age > 7 ? 'You can’t sell while it’s suspended. Count it as ₹0 for planning and keep the shares in case trading restarts.' : fall >= 0.4 || (h.price != null && h.price < 10) ? 'Check the news before doing anything. Don’t buy more to average down – exiting and moving the money into a SIP fund is the usual fix.' : '';
    return { h, why, tip, fall };
  });
}
function viewStockWatch() {
  if (!state.data) return '<div class="empty">Sync Excel first.</div>';
  const L = stockFlags(), bad = L.filter(x => x.why.length), ok = L.filter(x => !x.why.length);
  return `<section class="hero"><p class="hero-k" style="margin-top:0">Stocks to look at</p><h2 class="hero-v num ${bad.length ? 'warn' : 'good'}">${bad.length} of ${L.length}</h2>
      <p class="hero-s" style="margin:0">Checked every time prices update; a phone alert every Sunday if any are flagged.</p></section>
    ${bad.map(x => `<section class="sec box"><div class="sec-h"><h3>${esc(x.h.name)}</h3><span class="num small">${inr(x.h.value)} <span class="${x.h.gain < 0 ? 'bad' : 'good'}">(${x.h.gain < 0 ? '−' : '+'}${inr(Math.abs(x.h.gain))})</span></span></div>
      ${x.why.map(w => `<p class="small ${w[0]}" style="margin:0 0 2px">● ${esc(w[1])}</p>`).join('')}${x.tip ? `<p class="small muted" style="margin:4px 0 0">${esc(x.tip)}</p>` : ''}</section>`).join('')}
    ${ok.length ? `<section class="sec box"><div class="sec-h"><h3>No warning signs</h3></div>${ok.map(x => `<div class="kv"><span>${esc(x.h.name)}</span><span class="num ${x.h.gain < 0 ? 'bad' : 'good'}">${x.h.gain < 0 ? '−' : '+'}${inr(Math.abs(x.h.gain))}</span></div>`).join('')}</section>` : ''}
    <p class="small muted" style="margin:4px">Exchange surveillance lists (ASM/GSM) can’t be read automatically – a stock in them usually also shows here as a big fall or no trades.</p>`;
}

/* ======================================================================
   Year money plan (2027): a handful of targets, on track / behind each month, scorecard in December
   ====================================================================== */
function yearPlanYear() { const t = new Date(); return t.getMonth() >= 10 ? t.getFullYear() + 1 : t.getFullYear(); }
function efHaveNow() { return worthNow().banks.reduce((a, x) => a + x.bal, 0) + efLiquid(); }
function yearPlanDefaults(Y) {
  let nw = 0; try { const f = forecastRun({ ret: 11, step: false, extra: false }), mm = (Y - new Date().getFullYear()) * 12 + (11 - new Date().getMonth()); nw = f.pts[Math.min(60, Math.max(0, mm))].v; } catch (e) {}
  const P = efPlanGet(), ef = Math.min(efMonths() * (num(P.base) || 0) || Infinity, efHaveNow() + 12 * (num(P.monthly) || 0));
  const exits = stockFlags().filter(x => x.why.length && !x.why.some(w => /suspended/.test(w[1]))).map(x => x.h.name);
  return { year: Y, nw: Math.round(nw / 50000) * 50000, ef: Math.round(ef / 10000) * 10000, sr: 20, cibil: 790, cibilNow: '', spend: Math.round(spendLimit(netPay(), activePlan()) / 1000) * 1000, exits };
}
function yearPlanRows(P) {
  const Y = P.year, t = new Date(), j1 = new Date(Y, 0, 1), frac = Math.max(0, Math.min(1, (t - j1) / (365 * DAY))), st = P.start || {};
  const lin = (from, to) => from + (to - from) * frac, nw = worthNow().net, ef = efHaveNow(), k = kpis(), sr = savingsRateAdj() * 100;
  const months = frac > 0 ? [...Array(Math.max(1, t.getMonth())).keys()].map(i => ymKey(new Date(Y, i, 1))).filter(m => m < ymKey(t)) : [];
  const spendAvg = months.length ? months.reduce((a, m) => a + budgetSpent(m), 0) / months.length : null;
  const held = new Set(invHoldings().filter(h => h.units > 1e-6).map(h => h.name)), left = (P.exits || []).filter(x => held.has(x));
  const R = [];
  if (P.nw) { const want = lin(st.nw || nw, P.nw); R.push(['Net worth', `${inr(nw)}`, `${inr(P.nw)} by Dec`, frac ? nw >= want * 0.98 : null, frac ? `should be about ${inr(want)} by now` : '']); }
  if (P.ef) { const want = lin(st.ef || ef, P.ef); R.push(['Emergency fund', inr(ef), inr(P.ef), frac ? ef >= want * 0.98 : null, frac ? `should be about ${inr(want)} by now` : '']); }
  if (P.sr) R.push(['Savings rate', `${Math.round(sr)}%`, `${P.sr}%`, frac ? sr >= P.sr : null, 'Excel’s savings rate this year']);
  if (P.cibil) R.push(['CIBIL score', P.cibilNow ? String(P.cibilNow) : '–', String(P.cibil), P.cibilNow ? Number(P.cibilNow) >= P.cibil : null, 'type the latest score when you check it']);
  if (P.spend) R.push(['Spending a month', spendAvg != null ? inr(spendAvg) : '–', `≤ ${inr(P.spend)}`, spendAvg != null ? spendAvg <= P.spend : null, spendAvg != null ? `average of ${months.length} month${months.length > 1 ? 's' : ''}` : '']);
  if ((P.exits || []).length) R.push(['Exit risky stocks', `${(P.exits || []).length - left.length} of ${(P.exits || []).length} done`, 'all', left.length === 0, left.length ? 'still held: ' + left.map(x => x.split(' ')[0]).join(', ') : '']);
  return { R, frac, Y };
}
function viewYearPlan() {
  if (!state.data) return '<div class="empty">Sync Excel first.</div>';
  const Y = yearPlanYear(), saved = (state.docs.profile || {}).yearPlan, P = state.ypEdit || (saved && saved.year === Y ? saved : null);
  if (!P || state.ypEdit) {
    const D = state.ypEdit || yearPlanDefaults(Y), stocks = invHoldings().filter(h => h.units > 1e-6 && (/stock|share/i.test(h.type || '') || (h.code && !/^\d+$/.test(h.code))));
    if (!state.ypEdit) state.ypEdit = D;
    const f = (id, lab, v, hint) => `<label class="f" for="${id}">${lab}</label><input class="inp num" id="${id}" inputmode="numeric" value="${esc(v ?? '')}">${hint ? `<p class="small muted" style="margin:2px 0 6px">${hint}</p>` : ''}`;
    return `<section class="card"><h2 style="margin-top:0">Your ${Y} money plan</h2><p class="small muted" style="margin:0 0 8px">Pre-filled from your forecast and plan – change anything.</p>
      ${f('yp-nw', `Net worth by 31 Dec ${Y} (₹)`, D.nw, 'From the Net worth forecast without bonuses')}
      ${f('yp-ef', 'Emergency fund by December (₹)', D.ef, 'What you have now + 12 months of the joint-account saving')}
      ${f('yp-sr', 'Savings rate (%)', D.sr, 'Share of income saved; the rule is 20%+')}
      ${f('yp-cibil', 'CIBIL target', D.cibil)}${f('yp-cibilnow', 'CIBIL now', D.cibilNow, 'Update it whenever you check')}
      ${f('yp-spend', 'Spend at most a month (₹)', D.spend, 'Your current monthly limit')}
      <label class="f">Stocks to exit during the year</label>${stocks.map(h => `<label class="small" style="display:block;margin:2px 0"><input type="checkbox" class="yp-x" value="${esc(h.name)}" ${(D.exits || []).includes(h.name) ? 'checked' : ''}> ${esc(h.name)}</label>`).join('')}
      <button class="primary" id="yp-save" style="margin-top:10px">Save plan</button>${saved && saved.year === Y ? '<button class="secondary" id="yp-cancel">Cancel</button>' : ''}</section>`;
  }
  const { R, frac } = yearPlanRows(P), ok = R.filter(r => r[3] === true).length, dec = new Date().getFullYear() === Y && new Date().getMonth() === 11;
  return `<section class="hero"><p class="hero-k" style="margin-top:0">${dec ? `${Y} year-end scorecard` : `${Y} money plan`}</p><h2 class="hero-v num">${frac ? `${ok} of ${R.length} on track` : 'Starts 1 January'}</h2>
      ${frac ? `<div class="meter thin"><i style="width:${(frac * 100).toFixed(0)}%"></i></div><p class="hero-s" style="margin:4px 0 0">${Math.round(frac * 100)}% of the year gone</p>` : '<p class="hero-s" style="margin:0">Where you stand today, before the year begins:</p>'}</section>
    <section class="sec box">${R.map(r => `<div class="kv" style="align-items:flex-start"><span>${r[3] === true ? '<b class="good">✓</b>' : r[3] === false ? '<b class="bad">✗</b>' : '○'} ${esc(r[0])}<br><span class="small muted">${esc(r[4] || '')}</span></span><span class="num" style="text-align:right">${esc(r[1])}<br><span class="small muted">target ${esc(r[2])}</span></span></div>`).join('')}
      <button class="linkbtn" id="yp-edit" style="padding:6px 0 0">Change targets or CIBIL now</button></section>`;
}
document.addEventListener('click', async e => {
  const b = e.target.closest && e.target.closest('#yp-save,#yp-cancel,#yp-edit'); if (!b) return; e.preventDefault();
  if (b.id === 'yp-edit') { state.ypEdit = Object.assign({}, state.docs.profile.yearPlan); render(); return; }
  if (b.id === 'yp-cancel') { state.ypEdit = null; render(); return; }
  const v = id => numOf(document.getElementById(id).value), old = (state.docs.profile || {}).yearPlan || {};
  const P = { year: yearPlanYear(), nw: v('yp-nw'), ef: v('yp-ef'), sr: v('yp-sr'), cibil: v('yp-cibil'), cibilNow: v('yp-cibilnow') || '', spend: v('yp-spend'),
    exits: [...document.querySelectorAll('.yp-x:checked')].map(x => x.value), start: old.year === yearPlanYear() && old.start ? old.start : { nw: Math.round(worthNow().net), ef: Math.round(efHaveNow()), date: isoToday() } };
  state.docs.profile = Object.assign({}, state.docs.profile || {}, { yearPlan: P }); state.ypEdit = null; render();
  try { await saveDoc('profile', `${P.year} money plan`); toast('Plan saved'); } catch (er) { toast('Couldn’t save to GitHub – try again'); }
});

/* ======================================================================
   Hike splitter: split a raise before it turns into spending
   ====================================================================== */
function hikeCalc(H) {
  const now = netPay(), inc = Math.max(0, (H.nw || 0) - (isFinite(now) ? now : 0)), sip = Math.round(inc * H.sip / 100 / 100) * 100, ef = Math.round(inc * H.ef / 100 / 100) * 100, fun = inc - sip - ef;
  const plan = sipPlanGet(), tot = Object.values(plan).reduce((a, v) => a + (Number(v) || 0), 0);
  const newPlan = Object.fromEntries(Object.entries(plan).map(([k, v]) => [k, Math.round(((Number(v) || 0) + (tot ? sip * (Number(v) || 0) / tot : 0)) / 100) * 100]));
  return { now, inc, sip, ef, fun, plan, newPlan, tot, newTot: Object.values(newPlan).reduce((a, v) => a + v, 0), efNow: num(efPlanGet().monthly) || 0 };
}

function hikeOut(H) {
  const C = hikeCalc(H); if (!C.inc) return '<p class="small muted" style="margin:4px">Type a take-home higher than now to see the split.</p>';
  return `<section class="hero"><p class="hero-k" style="margin-top:0">Extra each month</p><h2 class="hero-v num">+${inr(C.inc)}</h2>
      <p class="hero-s" style="margin:0">${C.now ? '+' + Math.round(C.inc / C.now * 100) + '% take-home' : ''}</p></section>
    <section class="sec box">${cHBars([['SIPs', C.sip, 'var(--blue1)'], ['Emergency fund', C.ef, 'var(--good)'], ['Yours to enjoy', Math.max(0, C.fun), 'var(--warn)']])}
      <div class="kv"><span>SIPs<br><span class="small muted">${inr(C.tot)} → ${inr(C.newTot)} a month</span></span><b class="num">+${inr(C.sip)}</b></div>
      ${Object.entries(C.newPlan).map(([k, v]) => `<div class="kv"><span class="small">· ${esc(k)}</span><span class="num small">${inr(C.plan[k])} → ${inr(v)}</span></div>`).join('')}
      <div class="kv"><span>Emergency fund<br><span class="small muted">${inr(C.efNow)} → ${inr(C.efNow + C.ef)} a month</span></span><b class="num">+${inr(C.ef)}</b></div>
      <div class="kv"><span>Yours to enjoy<br><span class="small muted">add it to the plan limits you want</span></span><b class="num ${C.fun < 0 ? 'bad' : ''}">${C.fun < 0 ? '−' : '+'}${inr(Math.abs(C.fun))}</b></div>
      ${C.fun < 0 ? '<p class="small bad">SIP + emergency fund add up to more than 100% – lower one.</p>' : `<button class="primary" id="hk-apply" style="margin-top:8px">Apply: update SIP plan and emergency-fund saving</button>
      <p class="small muted" style="margin:6px 0 0">This changes the app’s plans. Change the SIP amounts in Groww and the standing instruction to the joint account yourself, the week the raise lands.</p>`}</section>`;
}
document.addEventListener('input', e => { const id = e.target && e.target.id; if (!['hk-new', 'hk-sip', 'hk-ef'].includes(id)) return; const H = state.hike || (state.hike = {});
  if (id === 'hk-new') H.nw = numOf(e.target.value); if (id === 'hk-sip') { H.sip = Number(e.target.value); const v = document.getElementById('hk-sipv'); if (v) v.textContent = H.sip + '%'; }
  if (id === 'hk-ef') { H.ef = Number(e.target.value); const v = document.getElementById('hk-efv'); if (v) v.textContent = H.ef + '%'; }
  const o = document.getElementById('hk-out'); if (o) o.innerHTML = hikeOut(H); });
document.addEventListener('click', async e => { const b = e.target.closest && e.target.closest('#hk-apply'); if (!b) return; e.preventDefault();
  const C = hikeCalc(state.hike); b.disabled = true; b.textContent = 'Saving…';
  state.docs.profile = Object.assign({}, state.docs.profile || {}, { sipPlan: C.newPlan });
  state.docs.efplan = Object.assign({}, efPlanGet(), { monthly: String(C.efNow + C.ef) });
  try { await saveDoc('profile', 'Hike: SIP plan'); await saveDoc('efplan', 'Hike: emergency-fund saving'); toast('Plans updated – now change the SIPs in Groww'); } catch (er) { toast('Couldn’t save to GitHub – try again'); }
  render(); });

/* ======================================================================
   Wallet Score (INDwallet method): 4 pillars × 2 measures, each 0–100
   Income: stability (salary ≥ 80% of income), streams · Spend: expenses < 50% of income, months within the limit
   Invest: 4+ asset classes, SIPs 20–30% of income · Grow: 6-month emergency fund, EMIs < 30% of income
   ====================================================================== */
const NEEDS_RE = /^(Housing|Utilities|Groceries|Insurance|Loans\/EMI|Medical|Bank Charges|Education|Family & Transfers|Travel|Fuel|Rent)$/i, MIXED_RE = /^Credit Card Bills$/i;
function lastFullMonths(k) { const d0 = pDate(budgetYm() + '-01'); return [...Array(k).keys()].map(i => ymKey(new Date(d0.getFullYear(), d0.getMonth() - 1 - i, 1))); }
function walletData() {
  const M6 = lastFullMonths(6), M3 = M6.slice(0, 3), a = t => spendAmt(t), tx = allTx(), net = netPay();
  const inM = (t, L) => L.includes(String(t.Date).slice(0, 7));
  const salary = M6.reduce((x, m) => { const v = netPay(m); return x + (isFinite(v) ? v : 0); }, 0);
  const otherIn = tx.filter(t => t.Type === 'Income' && inM(t, M6) && !/^(Employment|PF|Loan Received|Investment Redemption|Family Support|Fixed Deposits|Salary)/i.test(t.Category || '')).reduce((x, t) => x + a(t), 0);
  const streams = 1 + new Set(tx.filter(t => t.Type === 'Income' && inM(t, M6) && /Other Income|Side|Rent|Dividend|Interest|Coaching|Freelance/i.test(t.Category || '')).map(t => t.Category)).size;
  const exp3 = tx.filter(t => t.Type === 'Expenses' && inM(t, M3)).reduce((x, t) => x + a(t), 0) / 3;
  const within = M6.filter(m => { const D = whyOverData(m); return isFinite(D.limit) && D.limit > 0 && D.spent <= D.limit; }).length;
  const hs = invHoldings().filter(h => h.units > 1e-6), w = worthNow(), hv = k => (w.have.find(r => r.k === k) || {}).v || 0;
  const classes = { Equity: hs.some(h => !/debt|gilt|liquid|overnight|money market|gold/i.test((h.type || '') + ' ' + h.name)), Debt: hv('ppf') + hv('epf') > 0 || hs.some(h => /debt|gilt|liquid|bond/i.test((h.type || '') + ' ' + h.name)),
    Gold: hs.some(h => /gold|sgb/i.test((h.type || '') + ' ' + h.name)) || (state.docs.others || []).some(o => /gold|sgb/i.test(o.type + ' ' + o.name)), 'FD / cash savings': hv('fd') + w.banks.filter(b => /emergency|fd|joint/i.test(b.name)).reduce((x, b) => x + b.bal, 0) > 0 };
  const sip = Object.values(sipPlanGet()).reduce((x, v) => x + (Number(v) || 0), 0) + (state.docs.sips || []).filter(x => /PPF/i.test(x.name)).reduce((x2, s) => x2 + (Number(s.amount) || 0), 0);
  const P = efPlanGet(), base = num(P.base) || exp3, efMo = (w.banks.reduce((x, b) => x + b.bal, 0) + efLiquid()) / (base || 1);
  const emi = allLoans().filter(l => !l.cleared && l.left > 0).reduce((x, l) => x + (Number(l.emi) || 0), 0);
  const sal1 = salary / 6 || net, inc1 = sal1 + otherIn / 6;
  const cap = v => Math.max(0, Math.min(100, Math.round(v)));
  const m = {
    stability: { v: salary / (salary + otherIn || 1), score: cap(salary / (salary + otherIn || 1) / 0.8 * 100), lab: 'Regular salary share of income', want: '≥ 80%', fmt: x => Math.round(x * 100) + '%' },
    streams: { v: streams, score: cap(streams >= 2 ? 100 : 60), lab: 'Income streams', want: '2 or more', fmt: x => String(x) },
    expense: { v: exp3 / (inc1 || 1), score: cap(exp3 / (inc1 || 1) <= 0.5 ? 100 : (1 - exp3 / (inc1 || 1)) / 0.5 * 100), lab: 'Spending vs income (3-month average)', want: '< 50%', fmt: x => Math.round(x * 100) + '%' },
    adherence: { v: within, score: cap(within / 6 * 100), lab: 'Months within your limit (last 6)', want: '6 of 6', fmt: x => `${x} of 6` },
    classes: { v: Object.values(classes).filter(Boolean).length, score: cap(Object.values(classes).filter(Boolean).length / 4 * 100), lab: 'Asset classes: ' + Object.entries(classes).map(([k, v]) => (v ? '✓' : '✗') + k).join(' '), want: '4 (equity, debt, gold, FD)', fmt: x => `${x} of 4` },
    sip: { v: (sip + licMonthly()) / (net || 1), score: cap((sip + licMonthly()) / (net || 1) / 0.2 * 100), lab: 'SIPs + PPF + LIC vs take-home', want: '20–30%', fmt: x => Math.round(x * 100) + '%' },
    ef: { v: efMo, score: cap(efMo / 6 * 100), lab: 'Emergency fund', want: '6 months', fmt: x => x.toFixed(1) + ' months' },
    debt: { v: emi / (net || 1), score: cap(emi / (net || 1) <= 0.3 ? 100 : (0.6 - emi / (net || 1)) / 0.3 * 100), lab: 'EMIs vs take-home', want: '< 30%', fmt: x => Math.round(x * 100) + '%' },
  };
  const pillars = [['Income', ['stability', 'streams']], ['Spend', ['expense', 'adherence']], ['Invest', ['classes', 'sip']], ['Grow', ['ef', 'debt']]].map(([nm, ks]) => ({ nm, ks, score: Math.round(ks.reduce((x, k) => x + m[k].score, 0) / ks.length) }));
  const total = Math.round(pillars.reduce((x, p) => x + p.score, 0) / 4);
  return { m, pillars, total, net, inc1, exp3, sip, emi, efMo, M3, classes };
}
/* 50/30/20: needs / wants / card bills (a mix) / saved, as a share of take-home, last 3 full months */
function needsWants() {
  const M3 = lastFullMonths(3), a = t => spendAmt(t), net = M3.reduce((x, m) => { const v = netPay(m); return x + (isFinite(v) ? v : 0); }, 0) / 3 || netPay();
  const oo = oneOffMap(), all3 = allTx().filter(t => t.Type === 'Expenses' && M3.includes(String(t.Date).slice(0, 7))), ex = all3.filter(t => !oo.has(txKey(t))), one = all3.filter(t => oo.has(txKey(t))).reduce((x, t) => x + a(t), 0) / 3;
  const lic3 = ex.filter(isLicTx).reduce((x, t) => x + a(t), 0) / 3;
  const need = ex.filter(t => NEEDS_RE.test(t.Category || '') && !isLicTx(t)).reduce((x, t) => x + a(t), 0) / 3, mixed = ex.filter(t => MIXED_RE.test(t.Category || '')).reduce((x, t) => x + a(t), 0) / 3;
  const want = ex.filter(t => !NEEDS_RE.test(t.Category || '') && !MIXED_RE.test(t.Category || '')).reduce((x, t) => x + a(t), 0) / 3;
  const saved = lic3 + allTx().filter(t => t.Type === 'Savings' && M3.includes(String(t.Date).slice(0, 7)) && !/^PF/i.test(t.Category || '')).reduce((x, t) => x + a(t), 0) / 3;
  return { net, need, want, mixed, saved, one, M3 };
}
const STAGES = {
  student: ['Student', 'Start right', s => [['Save 20% of pocket money / stipend', s.sr >= 20], ['Track every expense for 30 days', null], ['No credit cards – debit / UPI only', null], ['A ₹500 SIP to start the habit', s.sip > 0]]],
  professional: ['Early career', 'Grow fast', s => [['Savings rate 20%+ (aim 20–30%, add a little every year)', s.sr >= 20], ['Debts (EMIs) under 40% of income', s.debt < 0.4], ['Investing 15%+ of income', s.sipR >= 0.15],
    ['Emergency fund: 3 months first, then start SIPs, then build to 6', s.efMo >= 3], ['Term life cover 10–15× yearly income', s.life >= s.yearly * 10], ['Repay loans above 24% interest before investing more', null], ['50/30/20: needs ≤ 50%, wants ≤ 30%, save ≥ 20%', s.nw.need / s.nw.net <= 0.5 && s.nw.want / s.nw.net <= 0.3]]],
  family: ['Family', 'Balance', s => [['Savings rate 30%+ (strong for a family with kids)', s.sr >= 30], ['Education SIP at least 10% of income', s.eduSip / s.net >= 0.1], ['Emergency fund 6× monthly expenses', s.efMo >= 6],
    ['Term cover ₹2–3 crore, for both spouses', s.life >= 20000000], ['Health cover for the whole family', null], ['A will, and nominees on every account', null]]],
  preret: ['Pre-retirement', 'Accelerate', s => [['Retirement corpus 30–40× yearly expenses', null], ['Plan withdrawals under 4% a year', null], ['Shift towards safer funds each year', null]]],
  retired: ['Retirement', 'Sustain', s => [['Withdraw under 4% of the corpus a year', null], ['Keep 2–3 years of expenses in safe funds', null]]],
};
document.addEventListener('click', async e => { const b = e.target.closest && e.target.closest('[data-stage]'); if (!b) return; e.preventDefault();
  state.docs.profile = Object.assign({}, state.docs.profile || {}, { lifeStage: b.dataset.stage }); render();
  try { await saveDoc('profile', 'Life stage'); } catch (er) { toast('Couldn’t save to GitHub – try again'); } });

/* ======================================================================
   Four wallets + 6-part Wallet Score (INDwallet model)
   Income 15% · Expenses 18% · Liquidity 18% · Investment 18% · Wealth 16% · Protection 15%
   Bands: under 35 urgent · 35–49 below average · 50–64 moderate · 65–79 good · 80+ excellent
   ====================================================================== */
const W6 = [['income', 'Income', 15, '💼'], ['expenses', 'Expenses', 18, '🧾'], ['liquidity', 'Liquidity', 18, '🛟'], ['investment', 'Investment', 18, '📈'], ['wealth', 'Wealth', 16, '🏦'], ['protection', 'Protection', 15, '🛡']];
const CITY_HEALTH = { metro: 1000000, tier1: 1000000, tier2: 500000, rural: 500000 };
function score6() {
  if (!state.data) return null;
  const W = walletData(), NW = needsWants(), k = kpis(), sr = savingsRateAdj(), net = W.net || 1, annual = net * 12, cap = v => Math.max(0, Math.min(100, Math.round(v))), avg = l => Math.round(l.reduce((a, x) => a + x, 0) / l.length);
  const p = state.docs.profile || {}, xc = excelCover(), life = Number(p.lifeCover) || (xc && xc.life) || 0, health = Number(p.healthCover) || (xc && xc.health) || 0, tier = p.cityTier || 'tier1', hBench = CITY_HEALTH[tier] || 1000000;
  const age = Number(retireInputs().x.age) || 31, retire = Number(retireInputs().x.retire) || 60, nw = worthNow().net, nwBench = annual * age / 10;
  const ess = NW.need / (NW.net || 1), wants = NW.want / (NW.net || 1);
  const flagged = stockFlags().filter(x => x.why.length).reduce((a, x) => a + (Number(x.h.value) || 0), 0), invTot = invHoldings().filter(h => h.units > 1e-6).reduce((a, h) => a + (Number(h.value) || 0), 0), riskShare = invTot ? flagged / invTot : 0;
  const parts = {
    income: { score: avg([W.m.stability.score, W.m.streams.score]), facts: [`Salary ${Math.round(W.m.stability.v * 100)}% of income (≥ 80%)`, `${W.m.streams.v} income streams (≥ 2)`],
      act: W.m.stability.v < 0.8 ? 'Salary is under 80% of income – fine while side income is steady; don’t plan fixed costs on it.' : W.m.streams.v < 2 ? 'Add a second income stream – classes, freelance or rent.' : 'Keep side income going and save most of it.' },
    expenses: { score: avg([cap(ess <= 0.5 ? 100 : (1 - ess) / 0.5 * 100), cap(wants <= 0.3 ? 100 : (0.6 - wants) / 0.3 * 100), W.m.adherence.score]), facts: [`Needs ${Math.round(ess * 100)}% of take-home (≤ 50%)`, `Wants ${Math.round(wants * 100)}% (≤ 30%)`, `${W.m.adherence.v} of 6 months within the limit`],
      act: ess > 0.5 ? 'Keep essentials under 50% – card bills and EMIs are the big ones.' : wants > 0.3 ? 'Wants are over 30% – trim food online, shopping and Paytm.' : 'Stay within the monthly limit.' },
    liquidity: { score: W.m.ef.score, facts: [`Emergency fund ${W.efMo.toFixed(1)} months (6 = full marks)`], act: W.efMo < 6 ? `Build the emergency fund to 6 months – ${inr(Math.max(0, (num(efPlanGet().base) || W.exp3) * 6 - (W.efMo * (num(efPlanGet().base) || W.exp3))))} to go.` : 'Emergency fund is full – invest the extra.' },
    investment: { score: avg([W.m.sip.score, W.m.classes.score, cap(100 - riskShare * 500)]), facts: [`SIPs + PPF + LIC ${Math.round(W.m.sip.v * 100)}% of take-home (20–30%)`, `${W.m.classes.v} of 4 asset classes`, `${Math.round(riskShare * 100)}% in flagged stocks`],
      act: riskShare > 0.05 ? 'Exit the flagged stocks and move the money into your SIP funds.' : W.m.classes.v < 4 ? `Add ${Object.entries(W.classes).filter(([, v]) => !v).map(([k2]) => k2).join(' / ')} – e.g. a small gold fund or SGB.` : 'Step SIPs up 10% every April.' },
    wealth: { score: avg([cap(sr / 0.2 * 100), W.m.debt.score, cap(nw / (nwBench || 1) * 100)]), facts: [`Savings rate ${Math.round(sr * 100)}% (≥ 20%)`, `EMIs ${Math.round(W.m.debt.v * 100)}% of take-home (< 30%)`, `Net worth ${inr(nw)} vs ${inr(nwBench)} benchmark (age × yearly income ÷ 10)`],
      act: sr < 0.2 ? 'Raise the savings rate to 20% – save bonuses and class money, not just salary.' : 'Keep the savings rate up as income grows.' },
    protection: { score: avg([cap(life / (annual * 10 || 1) * 100), cap(health / hBench * 100)]), facts: [`Life cover ${inr(life)} (10× yearly income = ${inr(annual * 10)})`, `Health cover ${inr(health)} (${inr(hBench)} for your city)`],
      act: life < annual * 10 ? 'Add term cover (and critical-illness cover).' : health < hBench ? 'Raise health cover – a super top-up is cheap.' : 'Review cover once a year and when life changes.' },
  };
  const total = Math.round(W6.reduce((a, [key, , w]) => a + parts[key].score * w, 0) / 100);
  const wallets = { income: parts.income.score, expenses: parts.expenses.score, investment: parts.investment.score, wealth: Math.round((parts.liquidity.score * 18 + parts.wealth.score * 16 + parts.protection.score * 15) / 49) };
  const wl = Object.entries(wallets).sort((a, b) => b[1] - a[1]);
  const badges = [[sr >= 0.3, '💰 Super saver'], [W.m.sip.v >= 0.2, '🔁 SIP champion'], [W.m.debt.v < 0.1, '🪶 Debt light'], [W.efMo >= 6, '🛟 Safety net'], [life >= annual * 10 && health >= hBench, '🛡 Fully covered'], [W.m.classes.v >= 4, '🧺 Diversified'], [W.m.streams.v >= 2, '🎓 Side earner']].filter(b => b[0]).map(b => b[1]);
  return { parts, total, wallets, dominant: wl[0][0], weakest: wl[wl.length - 1][0], badges, years: Math.max(0, retire - age), age, retire, tier, W };
}
function band6(s) { return s >= 80 ? ['good', 'Excellent'] : s >= 65 ? ['good', 'Good'] : s >= 50 ? ['', 'Moderate'] : s >= 35 ? ['warn', 'Below average'] : ['bad', 'Needs urgent attention']; }
const WALLET_NAME = { income: 'Income', expenses: 'Expenses', investment: 'Investment', wealth: 'Wealth' };
function persona6(S) {
  if (S.total >= 80) return ['🏛', 'Wealth Architect', 'Every wallet is strong – protect what you’ve built and keep compounding.'];
  if (S.total < 35) return ['🌱', 'Fresh Starter', 'Start with the basics: a small emergency fund, a spending limit you keep, one SIP.'];
  if (S.total < 50) return ['🔧', 'Rebuilder', `Your ${WALLET_NAME[S.weakest]} wallet is holding you back – fix that one first.`];
  return ({ investment: ['🚀', 'Growth Builder', 'You invest well; now make the other wallets as strong.'], income: ['💼', 'Strong Earner', 'Good income – the next step is keeping more of it.'],
    wealth: ['🛡', 'Safety-First Saver', 'Well protected – put more to work in investments.'], expenses: ['🧭', 'Careful Planner', 'Spending is in control – grow income and investments.'] })[S.dominant];
}
function viewWallet() {
  if (!state.data) return '<div class="empty">Sync Excel first.</div>';
  const S = score6(), B = band6(S.total), P = persona6(S), NW = needsWants(), k = kpis(), sr = Math.round(savingsRateAdj() * 100), xc = excelCover(), W = S.W;
  const stage = (state.docs.profile || {}).lifeStage || 'professional', [stName, stTag, stRules] = STAGES[stage];
  const edu = (state.docs.goals || []).filter(g => /educat|school|college|child/i.test(g.name || '')).reduce((x, g) => x + (Number(g.monthly) || 0), 0);
  const St = { sr, debt: W.emi / (W.net || 1), sipR: W.sip / (W.net || 1), sip: W.sip, efMo: W.efMo, life: Number((state.docs.profile || {}).lifeCover) || (xc && xc.life) || 0, yearly: (W.net || 0) * 12, nw: NW, eduSip: edu, net: W.net || 1 };
  const srBand = sr >= 50 ? ['good', 'exceptional'] : sr >= 30 ? ['good', 'strong'] : sr >= 20 ? ['', 'workable'] : ['bad', 'urgent'];
  const pct = v => Math.round(v / (NW.net || 1) * 100), col = s => s >= 65 ? 'good' : s >= 50 ? '' : s >= 35 ? 'warn' : 'bad';
  return `<section class="hero"><p class="hero-k" style="margin-top:0">Wallet Score</p><h2 class="hero-v num ${B[0]}">${S.total}<span class="small">/100</span></h2>
      <p class="hero-s" style="margin:0">${B[1]} · bands: under 35 urgent · 35–49 below average · 50–64 moderate · 65–79 good · 80+ excellent</p></section>
    <section class="sec box"><div class="sec-h"><h3>${P[0]} ${esc(P[1])}</h3></div><p class="small" style="margin:0 0 6px">${esc(P[2])}</p>
      ${S.badges.length ? `<div style="display:flex;flex-wrap:wrap;gap:6px">${S.badges.map(b => `<span class="small" style="border:1px solid var(--line,#d9e2ee);border-radius:12px;padding:2px 8px">${b}</span>`).join('')}</div>` : '<p class="small muted" style="margin:0">No badges yet – they come with a 30% savings rate, SIPs at 20%+, a full emergency fund, full cover…</p>'}
      <div class="kv" style="margin-top:6px"><span class="small">Strongest wallet</span><b class="small">${esc(WALLET_NAME[S.dominant])} (${S.wallets[S.dominant]})</b></div>
      <div class="kv"><span class="small">Weakest wallet</span><b class="small bad">${esc(WALLET_NAME[S.weakest])} (${S.wallets[S.weakest]})</b></div>
      <div class="kv"><span class="small">Years of compounding ahead</span><b class="small">${S.years} (age ${S.age} → ${S.retire})</b></div></section>
    <section class="sec box"><div class="sec-h"><h3>Six parts</h3><span class="small muted">weight</span></div>${cRadar(W6.map(([key, nm]) => [`${nm} ${S.parts[key].score}`, S.parts[key].score / 100]))}
      ${W6.map(([key, nm, w, ic]) => { const x = S.parts[key]; return `<div style="margin:10px 0 2px"><div class="kv" style="margin:0"><span>${ic} <b>${nm}</b> <span class="small muted">${w}%</span></span><b class="num ${col(x.score)}">${x.score}</b></div>
        <div class="meter thin"><i style="width:${x.score}%"></i></div>${x.facts.map(f => `<p class="small muted" style="margin:2px 0 0">· ${esc(f)}</p>`).join('')}<p class="small" style="margin:2px 0 0">→ ${esc(x.act)}</p></div>`; }).join('')}
      <label class="small" style="display:block;margin-top:10px">Your city (sets the health-cover benchmark): <select id="w-tier">${[['metro', 'Metro'], ['tier1', 'Tier-1'], ['tier2', 'Tier-2'], ['rural', 'Rural']].map(([v, l]) => `<option value="${v}" ${S.tier === v ? 'selected' : ''}>${l}</option>`).join('')}</select></label></section>
    <section class="sec box"><div class="sec-h"><h3>50 / 30 / 20 – last 3 months</h3><span class="small muted">of take-home ${inr(NW.net)}</span></div>
      ${cStack([['Needs', NW.need, 'var(--blue1)'], ['Wants', NW.want, 'var(--warn)'], ['Card bills (mix)', NW.mixed, '#8a6fd1'], ['Saved', NW.saved, 'var(--good)']])}
      <div class="kv"><span>Needs – rent, bills, EMI, insurance, groceries, family<br><span class="small muted">rule ≤ 50%</span></span><span class="num ${pct(NW.need) <= 50 ? 'good' : 'bad'}">${pct(NW.need)}% · ${inr(NW.need)}</span></div>
      <div class="kv"><span>Wants – food online, shopping, Paytm, subscriptions, friends<br><span class="small muted">rule ≤ 30%</span></span><span class="num ${pct(NW.want) <= 30 ? 'good' : 'bad'}">${pct(NW.want)}% · ${inr(NW.want)}</span></div>
      <div class="kv"><span>Card bills – needs and wants mixed<br><span class="small muted">log swipes to split them</span></span><span class="num">${pct(NW.mixed)}% · ${inr(NW.mixed)}</span></div>
      <div class="kv"><span>Saved and invested<br><span class="small muted">SIPs, PPF, LIC · rule ≥ 20%</span></span><span class="num ${pct(NW.saved) >= 20 ? 'good' : 'bad'}">${pct(NW.saved)}% · ${inr(NW.saved)}</span></div>
      <p class="small muted" style="margin:6px 0 0">${NW.one ? `One-off payments (${inr(NW.one)} a month on average) are left out. ` : ''}Over 100% in total means part of the month was paid from bonus, class money or savings.</p></section>
    <section class="sec box"><div class="sec-h"><h3>Your life stage</h3></div>
      <div style="display:flex;flex-wrap:wrap;gap:6px;margin-bottom:8px">${Object.entries(STAGES).map(([key, v]) => `<button class="chip" data-stage="${key}" style="font-size:12px;padding:4px 10px;border-radius:14px;border:1px solid ${key === stage ? 'var(--blue1)' : 'var(--line,#d9e2ee)'};background:${key === stage ? 'var(--blue1)' : 'none'};color:${key === stage ? '#fff' : 'inherit'}">${v[0]}</button>`).join('')}</div>
      <p class="small" style="margin:0 0 6px"><b>${esc(stName)} – ${esc(stTag)}.</b> Savings rate this year <b class="${srBand[0]}">${sr}% (${srBand[1]})</b> · under 20% urgent, 20–30% workable, 30%+ strong, 50%+ exceptional.</p>
      ${stRules(St).map(([t, ok]) => `<div class="kv"><span class="small">${ok === true ? '<b class="good">✓</b>' : ok === false ? '<b class="bad">✗</b>' : '○'} ${esc(t)}</span></div>`).join('')}
      <p class="small muted" style="margin:8px 0 0">Model and benchmarks from INDwallet’s Wallet Score and LifeStages guides. ○ = check it yourself. An educational benchmark, not a credit score or advice.</p></section>`;
}
document.addEventListener('change', async e => { if (!e.target || e.target.id !== 'w-tier') return;
  state.docs.profile = Object.assign({}, state.docs.profile || {}, { cityTier: e.target.value }); render();
  try { await saveDoc('profile', 'City tier'); } catch (er) { toast('Couldn’t save to GitHub – try again'); } });

/* the four wallets: Home grid, and a header on each wallet's main screen */
function walletFigures() {
  const S = score6(); if (!S) return null; const w = worthNow(), hv = key => (w.have.find(r => r.k === key) || {}).v || 0, net = netPay(), ym = budgetYm(), lim = spendLimit(net, activePlan()), sp = budgetSpent(ym);
  const inv = invHoldings().filter(h => h.units > 1e-6), iv = inv.reduce((a, h) => a + (Number(h.value) || 0), 0), ii = inv.reduce((a, h) => a + (Number(h.invested) || 0), 0);
  return { S, rows: [
    ['income', '💼', 'Income', 'money in', inr(net), 'take-home a month'],
    ['money', '🧾', 'Expenses', 'money out', inr(sp), isFinite(lim) ? `of ${inr(lim)} limit` : 'this month'],
    ['invest', '📈', 'Investment', 'money growing', inr(iv + hv('ppf') + hv('epf')), `${iv - ii >= 0 ? '+' : '−'}${inr(Math.abs(iv - ii))} on funds & stocks`],
    ['worth', '🏦', 'Wealth', 'money protected', inr(w.net), 'net worth']] };
}
const WALLET_KEY = { income: 'income', money: 'expenses', invest: 'investment', worth: 'wealth' };
function homeWalletGrid() {
  const F = walletFigures(); if (!F) return ''; const col = s => s >= 65 ? 'good' : s >= 50 ? '' : s >= 35 ? 'warn' : 'bad';
  return `<section class="sec"><div class="sec-h"><h3>Your four wallets</h3><button class="linkbtn" data-gotab="wallet" style="padding:0">Wallet Score ${F.S.total} ›</button></div>
    <div style="display:grid;grid-template-columns:1fr 1fr;gap:8px">${F.rows.map(([tab, ic, nm, sub, big, small]) => { const s = F.S.wallets[WALLET_KEY[tab]];
      return `<button class="box" data-gotab="${tab}" style="text-align:left;padding:10px;border-radius:12px;cursor:pointer;font:inherit;color:inherit"><div style="display:flex;justify-content:space-between"><span>${ic} <b>${nm}</b></span><b class="num small ${col(s)}">${s}</b></div>
        <div class="small muted">${sub}</div><div class="num" style="font-weight:600;margin-top:4px">${big}</div><div class="small muted">${small}</div></button>`; }).join('')}</div></section>`;
}

/* Income wallet: salary, side income, bonuses */
function viewIncome() {
  if (!state.data) return '<div class="empty">Sync Excel first.</div>';
  const M6 = lastFullMonths(6).reverse(), a = t => spendAmt(t), tx = allTx();
  const side = m => tx.filter(t => t.Type === 'Income' && String(t.Date).startsWith(m) && /Other Income|Side|Rent|Dividend|Interest|Coaching|Freelance/i.test(t.Category || '')).reduce((x, t) => x + a(t), 0);
  const bonus = m => tx.filter(t => t.Type === 'Income' && String(t.Date).startsWith(m) && /Bonus/i.test(t.Category || '')).reduce((x, t) => x + a(t), 0);
  const sal = M6.map(m => { const v = netPay(m); return isFinite(v) ? v : 0; }), sd = M6.map(side), bn = M6.map(bonus), S = score6();
  const avg = l => l.reduce((x, v) => x + v, 0) / (l.length || 1);
  const row = (t, title, sub) => `<button class="navrow" data-gotab="${t}"><span class="nt">${title}<br><span class="small muted">${sub}</span></span><span class="chev">›</span></button>`;
  return `<section class="hero"><p class="hero-k" style="margin-top:0">Money in – last 6 months, a month</p><h2 class="hero-v num">${inr(avg(sal) + avg(sd) + avg(bn))}</h2>
      <p class="hero-s" style="margin:0">salary ${inr(avg(sal))} · side income ${inr(avg(sd))} · bonus ${inr(avg(bn))}</p></section>
    <section class="sec box"><div class="sec-h"><h3>By month</h3></div>${cBars(M6.map(m => MON[Number(m.slice(5)) - 1]), [['Salary', sal, 'var(--blue1)'], ['Side income', sd, 'var(--good)'], ['Bonus', bn, 'var(--warn)']])}
      <p class="small muted" style="margin:6px 0 0">Salary is ${S ? Math.round(S.W.m.stability.v * 100) : '–'}% of what comes in. Bonus and side income are kept out of the monthly budget – they go to savings first.</p></section>
    <section class="sec"><div class="group">${row('salary', 'Salary', 'payslips, take-home, PF')}${row('moneyin', 'Money in', 'every credit, and what to keep for tax / save')}${row('earned', 'Salary to date', 'earned and saved since you started')}
      ${row('coaching', 'Coaching earnings', 'class money')}</div></section>`;
}

/* LIC premium counts as saving (owner's choice): monthly premium, and the savings rate with LIC added */
function licMonthly() { const c = sheetRowRaw('LIC', 'Monthly premium'); return c ? num(c[1]) || 0 : 0; }
const isLicTx = t => /\bLIC\b/i.test(String(t.Details || '')) || /LIC/i.test(String(t.Category || ''));
function savingsRateAdj() {
  const k = kpis(), sr = n(k.savings_rate) || 0, y = String(new Date().getFullYear()), a = t => spendAmt(t), tx = allTx().filter(t => String(t.Date).startsWith(y));
  const lic = tx.filter(t => t.Type === 'Expenses' && isLicTx(t)).reduce((x, t) => x + a(t), 0);
  const inc = tx.filter(t => t.Type === 'Income' && !/^(Loan Received|Investment Redemption|Family Support|PF)/i.test(t.Category || '')).reduce((x, t) => x + a(t), 0);
  return sr + (inc ? lic / inc : 0);
}
/* ======================================================================
   v122: speculative stocks, SIP step-up planner, interest-recovery SIP for the home loan,
         holidays list (from a screenshot) with leave-planning reminders 60 days before
   ====================================================================== */
Object.assign(DOCS, { holidays: 'app/holidays.json' });
GH.putB64 = async function (path, content, message) {          // binary file (a picture) – content is base64 without the data: prefix
  for (let i = 0; i < 4; i++) {
    const sha = await this.sha(path);
    const r = await this.call('PUT', path, { body: { message, branch: state.cfg.branch || 'main', content, ...(sha ? { sha } : {}) } });
    if (r.ok) return;
    if ((r.status === 409 || r.status === 422) && i < 3) { await new Promise(res => setTimeout(res, 600 * (i + 1))); continue; }
    throw httpError(r.status);
  }
};
GH.blobUrl = async function (path) {
  const r = await fetch(this.url(path, true), { cache: 'no-cache', headers: { Authorization: 'Bearer ' + state.cfg.token, Accept: 'application/vnd.github.raw+json' } });
  if (!r.ok) throw httpError(r.status); return URL.createObjectURL(await r.blob());
};
const pad2 = x => String(x).padStart(2, '0');
const isoOf = d => `${d.getFullYear()}-${pad2(d.getMonth() + 1)}-${pad2(d.getDate())}`;
const dOf = iso => { const [y, m, d] = String(iso).split('-').map(Number); return new Date(y, m - 1, d); };
const WDAY = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];

/* ---------------- Speculative stocks: tiny, falling or suspended shares in one place ---------------- */
const SPEC_NOTE = { 'BSE:539277': 'Suspended / hardly trades – sell only on a day buyers appear', HATHWAY: 'No dividend; cable business shrinking', 'BSE:540190': 'Penny stock, very few buyers', AXITA: 'Tiny dividend; price fell over 50%' };
function specStocks() {
  return invHoldings().filter(h => /stock/i.test(h.type || '') && h.units > 0 && h.invested > 0).map(h => {
    const val = h.value > 0 ? h.value : 0, px = h.units ? val / h.units : 0, loss = h.invested - val;
    return Object.assign({}, h, { val, px, loss, lossPct: h.invested ? loss / h.invested : 0 });
  }).filter(h => h.px < 20 || (h.lossPct > 0.6 && h.val < 5000)).sort((a, b) => b.loss - a.loss);
}
function heldDays(h) {
  const ds = tradeLog().filter(r => String(r.name).toLowerCase() === h.name.toLowerCase() && !r.empty && !r.deleting && r.side !== 'Sell').map(r => pDate(r.date)).filter(Boolean).sort((a, b) => a - b);
  return ds.length ? (Date.now() - ds[0]) / DAY : null;
}
function viewSpecStocks() {
  const l = specStocks();
  if (!l.length) return `<section class="hero"><p class="hero-k" style="margin-top:0">Speculative stocks</p><h2 class="hero-v" style="font-size:1.4rem">None right now</h2><p class="hero-s" style="margin:0">Shares under ₹20, or down more than 60%, show up here.</p></section>`;
  const inv = l.reduce((a, h) => a + h.invested, 0), val = l.reduce((a, h) => a + h.val, 0), loss = inv - val;
  const lt = l.filter(h => { const d = heldDays(h); return d != null && d > 365; }).reduce((a, h) => a + Math.max(0, h.loss), 0);
  return `<section class="hero"><p class="hero-k" style="margin-top:0">Speculative stocks · ${l.length}</p><h2 class="hero-v num">${inr(val)}</h2>
      <p class="hero-s" style="margin:0">from ${inr(inv)} put in · down <b>${inr(loss)}</b> (${Math.round(loss / inv * 100)}%) · they pay little or no dividend</p></section>
    <section class="sec box"><div class="sec-h"><h3>Each one</h3></div>
      ${l.map(h => { const d = heldDays(h); return `<div class="kv"><span>${esc(h.name.replace(/ Limited| Ltd\.?|\(India\)/gi, '').trim())}<br><span class="small muted">${fmtUnits(h.units)} shares · bought at ${inr2(h.invested / h.units)} · now ${inr2(h.px)}${d != null ? ` · held ${d > 365 ? (d / 365).toFixed(1) + ' yrs' : Math.round(d / 30) + ' months'}` : ''}<br>${esc(SPEC_NOTE[h.code] || (h.px < 20 ? 'Penny stock – few buyers, big swings' : 'Down a lot – check the latest results'))}</span></span>
        <span class="num">${inr(h.val)}<br><span class="small bad">−${inr(h.loss)} · ${Math.round(h.lossPct * 100)}%</span></span></div>`; }).join('')}</section>
    <section class="sec box"><div class="sec-h"><h3>If you sell them</h3></div>
      <div class="kv"><span>Loss you’d book<br><span class="small muted">${lt ? `${inr(lt)} of it is long-term (held over a year)` : 'short-term loss'}</span></span><b class="num">${inr(loss)}</b></div>
      <p class="small muted" style="margin:4px 0 0">A booked loss can be set off against gains this year, and carried forward for 8 years if the return is filed on time. Ask your CA when you file.</p></section>
    <section class="sec box"><div class="sec-h"><h3>Where the money could work instead</h3></div>
      <div class="kv"><span>Coal India<br><span class="small muted">dividend about 6.5% a year</span></span><span class="num">~${inr(val * 0.065)} / year</span></div>
      <div class="kv"><span>ITC<br><span class="small muted">dividend about 3.5% a year, steady</span></span><span class="num">~${inr(val * 0.035)} / year</span></div>
      <div class="kv"><span>Your index fund SIP<br><span class="small muted">Kotak Nifty Next 50 – no single-company risk</span></span><span class="num">long-term growth</span></div>
      <p class="small muted" style="margin:6px 0 0">These shares pay you almost nothing while you wait. Selling and moving the money doesn’t undo the loss, but it starts earning again. Keep all single stocks under 10% of your investments.</p>
      <div class="row2" style="margin-top:8px"><button class="secondary" data-gotab="stockwatch" style="margin:0">Stock watch</button><button class="secondary" data-gotab="trade" style="margin:0">Record a sale</button></div></section>
    <p class="note">Information, not advice – the decision is yours.</p>`;
}
const fmtUnits = u => (Math.round(u * 1000) / 1000).toLocaleString('en-IN');
const inr2 = v => '₹' + (v >= 100 ? Math.round(v).toLocaleString('en-IN') : (Math.round(v * 100) / 100).toFixed(2));

/* ---------------- SIP step-up planner ---------------- */
function sipGrowGet() {
  const fs = (state.docs.sips || []).filter(x => !/PPF|\bLIC\b/i.test(x.name)), nx = ymKey(new Date(new Date().getFullYear(), new Date().getMonth() + 1, 1));
  const tot = (fs.length ? fs.reduce((a, x) => a + sipAmtAt(x, nx), 0) : Object.values(sipPlanGet()).reduce((s, v) => s + (Number(v) || 0), 0)) || 20000;
  return Object.assign({ amt: tot, step: 15, years: 15, ret: 12 }, ((state.docs.profile || {}).sipGrow) || {}, state.sgDraft || {});
}
function sipGrowRun(o, step) {
  let v = 0, inv = 0, m = Number(o.amt) || 0; const r = (Number(o.ret) || 0) / 1200, yearly = [], sips = [];
  for (let y = 0; y < (Number(o.years) || 0); y++) { sips.push(m); for (let k = 0; k < 12; k++) { v = v * (1 + r) + m; inv += m; } yearly.push(v); m = m * (1 + (Number(step) || 0) / 100); }
  return { v, inv, yearly, sips };
}
function viewSipGrow() {
  const o = sipGrowGet(), up = sipGrowRun(o, o.step), flat = sipGrowRun(o, 0), y0 = new Date().getFullYear(), apr = new Date().getMonth() >= 3 ? y0 + 1 : y0;
  const lakh = v => v >= 1e7 ? '₹' + (v / 1e7).toFixed(2) + ' Cr' : '₹' + (v / 1e5).toFixed(1) + ' L';
  return `<section class="hero"><p class="hero-k" style="margin-top:0">SIP step-up · ${o.years} years</p><h2 class="hero-v num">${lakh(up.v)}</h2>
      <p class="hero-s" style="margin:0">raising ${inr(o.amt)} by ${o.step}% every April · vs <b>${lakh(flat.v)}</b> keeping it the same · <b class="good">+${lakh(up.v - flat.v)}</b></p></section>
    <section class="sec box"><div class="sec-h"><h3>Growth</h3><span class="small muted">at ${o.ret}% a year</span></div>
      ${cLine([[`+${o.step}% a year`, up.yearly, 'var(--good)'], ['Same SIP', flat.yearly, '#6b7a90', true]], up.yearly.map((_, i) => String(y0 + i + 1)), { fmt: v => lakh(v) })}
      <div class="kv"><span>You put in (step-up)</span><span class="num">${lakh(up.inv)}</span></div>
      <div class="kv"><span>You put in (same SIP)</span><span class="num">${lakh(flat.inv)}</span></div></section>
    <section class="sec box"><div class="sec-h"><h3>Your SIP each April</h3></div>
      ${up.sips.slice(0, 6).map((m, i) => `<div class="kv"><span>${i ? 'From April ' + (apr + i - 1) : 'Now'}</span><span class="num">${inr(Math.round(m / 100) * 100)} / month${i ? ` <span class="small muted">(+${inr(Math.round((m - up.sips[i - 1]) / 100) * 100)})</span>` : ''}</span></div>`).join('')}
      <p class="small muted" style="margin:6px 0 0">You’ll get a reminder on 5 April each year. Keep the raise to about half of your salary hike.</p></section>
    <section class="sec box"><div class="sec-h"><h3>Change</h3></div>
      <div class="row2"><div><label class="f" for="sg-amt">SIP now (₹ a month)</label><input class="inp num" id="sg-amt" inputmode="numeric" value="${o.amt}"></div><div><label class="f" for="sg-step">Raise every April (%)</label><input class="inp num" id="sg-step" inputmode="decimal" value="${o.step}"></div></div>
      <div class="row2"><div><label class="f" for="sg-years">Years</label><input class="inp num" id="sg-years" inputmode="numeric" value="${o.years}"></div><div><label class="f" for="sg-ret">Return a year (%)</label><input class="inp num" id="sg-ret" inputmode="decimal" value="${o.ret}"></div></div>
      <button class="primary" id="sg-save">Save</button></section>
    <p class="note">12% is a long-run guess for equity funds, not a promise. Markets fall some years.</p>`;
}
function bindSipGrow() { const $ = id => document.getElementById(id); if (!$('sg-save')) return;
  [['sg-amt', 'amt'], ['sg-step', 'step'], ['sg-years', 'years'], ['sg-ret', 'ret']].forEach(([id, k]) => liveType(id, v => { const x = numOf(v); if (x >= 0 && (k !== 'years' || (x >= 1 && x <= 40))) { state.sgDraft = Object.assign({}, state.sgDraft || {}, { [k]: x }); render(); } }));
  $('sg-save').onclick = async () => { const o = sipGrowGet(), old = state.docs.profile; state.sgDraft = null;
    state.docs.profile = Object.assign({}, Array.isArray(old) ? {} : old || {}, { sipGrow: { step: o.step, years: o.years, ret: o.ret } }); render();
    try { await saveDoc('profile', 'SIP step-up plan'); toast('Saved'); } catch (e) { state.docs.profile = old; toast(e.message || 'Couldn’t reach GitHub'); render(); } }; }

/* ---------------- Home loan: total interest and the SIP that earns it back ---------------- */
function recoverySip(target, years, ret, step) { const one = sipGrowRun({ amt: 1, years, ret }, step).v; return one > 0 ? target / one : 0; }
function homeExtras(h, cash, loan, emi) {
  const n = h.years * 12, interest = Math.max(0, emi * n - loan), ret = 12;
  const flat = recoverySip(interest, h.years, ret, 0), up = recoverySip(interest, h.years, ret, 10), r100 = x => Math.ceil(x / 100) * 100;
  const g = (state.docs.goals || []).find(x => x.id === 'house'), gc = g ? goalCalc(g) : null, gDate = `${h.year - 1}-12`;
  const off = g && (Math.abs((Number(g.target) || 0) - cash) > 1000 || g.date !== gDate);
  return `<section class="sec box"><div class="sec-h"><h3>Interest you’d pay</h3></div>
      <div class="kv"><span>Loan ${inr(loan)} · EMI ${inr(emi)} × ${n} months</span><span class="num">${inr(emi * n)}</span></div>
      <div class="kv"><span><b>Interest over ${h.years} years</b></span><b class="num bad">${inr(interest)}</b></div>
      <p class="small muted" style="margin:4px 0 0">That’s ${Math.round(interest / loan * 100)}% of the loan amount, paid on top of it.</p></section>
    <section class="sec box"><div class="sec-h"><h3>Interest-recovery SIP</h3><span class="small muted">start with the loan</span></div>
      <p class="small" style="margin:0 0 6px">Run a SIP for the whole loan. At about ${ret}% a year it grows to roughly the interest you paid – so the house costs you no extra in the end.</p>
      <div class="kv"><span>Start ${inr(r100(up))} a month<br><span class="small muted">and raise it 10% every April</span></span><b class="num good">best</b></div>
      <div class="kv"><span>Or ${inr(r100(flat))} a month<br><span class="small muted">same amount every month</span></span><span class="num">${inr(r100(flat) * n)} put in</span></div>
      <p class="small muted" style="margin:6px 0 0">Use an index fund (Nifty 50 / Next 50). If money is tight, pay the EMI first; the SIP can wait a month, the EMI can’t.</p></section>
    <section class="sec box"><div class="sec-h"><h3>Down-payment goal</h3>${gc ? `<span class="small muted">${Math.round(gc.pct * 100)}% saved</span>` : ''}</div>
      ${g ? `<div class="kv"><span>${inr(g.target)} by ${esc(monthsLabel(gc.months))}<br><span class="small muted">${inr(g.monthly)} a month${g.note ? ' · ' + esc(g.note) : ''}</span></span><span class="num ${gc.atDate >= g.target ? 'good' : 'warn'}">${gc.atDate >= g.target ? 'on track' : 'behind'}</span></div>
        <p class="small muted" style="margin:4px 0 0">${gc.atDate >= g.target ? 'At this pace the cash is ready in time.' : `At this pace you’d have about ${inr(gc.atDate)}. To reach it, save about ${inr(gc.need)} a month – or add bonuses, or buy a year later.`}</p>`
        : `<p class="small muted" style="margin:0">No down-payment goal yet.</p>`}
      ${!g || off ? `<button class="secondary" id="hl-goal" style="margin-top:8px">${g ? 'Match the goal to this plan' : 'Make this my goal'} (${inr(cash)} by Dec ${h.year - 1})</button>` : ''}
      <button class="linkbtn" data-gotab="goals" style="margin-top:6px">Open Goals</button></section>`;
}
async function homeGoalSync() {
  const h = homeGet(), cash = Math.round(h.price * 0.27), old = state.docs.goals || [], gs = old.map(x => Object.assign({}, x));
  let g = gs.find(x => x.id === 'house'); if (!g) { g = { id: 'house', name: 'House down payment (+ registration)', saved: 0, ret: 7, monthly: 10000, from: isoToday().slice(0, 7), links: [], note: 'IDFC RD + bonuses' }; gs.push(g); }
  g.target = cash; g.date = `${h.year - 1}-12`; state.docs.goals = gs; render();
  try { await saveDoc('goals', 'House down-payment goal'); toast('Goal updated'); } catch (e) { state.docs.goals = old; toast(e.message || 'Couldn’t reach GitHub'); render(); }
}

/* ---------------- Holidays & leave planner ---------------- */
function holList() { const h = state.docs.holidays; return (Array.isArray(h) ? h : []).filter(x => x && /^\d{4}-\d{2}-\d{2}$/.test(x.date)).sort((a, b) => a.date.localeCompare(b.date)); }
function holTip(iso) {
  const w = dOf(iso).getDay();
  return ({ 0: 'Sunday – falls on a weekend', 6: 'Saturday – falls on a weekend', 1: 'Long weekend: Sat–Mon (3 days)', 5: 'Long weekend: Fri–Sun (3 days)',
    4: 'Take Friday off → 4 days (Thu–Sun)', 2: 'Take Monday off → 4 days (Sat–Tue)', 3: 'Take Thu + Fri off → 5 days (Wed–Sun)' })[w];
}
function holRemind(iso) { const d = dOf(iso); d.setDate(d.getDate() - 60); return d; }
function holRemindAt(iso) { const d = holRemind(iso), now = new Date(), t = dOf(isoToday()); if (now.getHours() >= 9) t.setDate(t.getDate() + 1); return d < t ? t : d; }   // for the calendar: the next 9:00 am if the 60-day mark has passed
function holGcal(h) {
  const r = holRemindAt(h.date), f = d => isoOf(d).replace(/-/g, '');
  const q = new URLSearchParams({ action: 'TEMPLATE', ctz: 'Asia/Kolkata', text: `Plan leave: ${h.name} (${fDay(dOf(h.date))})`, dates: `${f(r)}T090000/${f(r)}T091500`, details: `${h.name} is on ${WDAY[dOf(h.date).getDay()]} ${fDay(dOf(h.date))}. ${holTip(h.date)}. Apply for leave and book travel now.` });
  return 'https://calendar.google.com/calendar/render?' + q.toString();
}
function holInG(date) { return (((state.docs.profile || {}).holGcal) || []).includes(date); }
async function holMarkG(date) {
  if (holInG(date)) return; const old = state.docs.profile, p = Object.assign({}, Array.isArray(old) ? {} : old || {});
  p.holGcal = [...(p.holGcal || []).filter(d => d >= isoToday()), date]; state.docs.profile = p; render();
  try { await saveDoc('profile', 'Holiday reminder added to Google Calendar'); } catch (e) { /* stays on this phone */ }
}
function holGoogleCard() {
  const want = holList().filter(h => h.date > isoToday() && (state.holNew || []).includes(h.date)); if (!want.length) return '';
  if (gcalOn()) { const n = want.filter(h => !holInG(h.date)).length; if (!n) return '';
    return `<section class="sec box" style="border:2px solid var(--blue1)"><div class="sec-h"><h3>📅 ${n} new reminder${n > 1 ? 's' : ''} for Google Calendar</h3></div>
      <p class="small" style="margin:0 0 6px">${state.gBusy ? 'Adding…' : 'One tap adds them all (9:00 am, 60 days before each holiday).'}</p>
      ${state.gBusy ? '' : '<button class="primary" data-gcsync="1">Add to Google Calendar</button>'}</section>`; }
  const left = want.filter(h => !holInG(h.date)).length;
  return `<section class="sec box" style="border:2px solid var(--blue1)"><div class="sec-h"><h3>📅 Set the Google reminders</h3><span class="small muted">${want.length - left} of ${want.length} done</span></div>
    <p class="small" style="margin:0 0 6px">Tap each one – Google Calendar opens with the reminder filled in (60 days before, 9:00 am). Tap <b>Save</b> there, then come back.</p>
    ${want.map(h => `<div class="kv"><span>${esc(h.name)}<br><span class="small muted">holiday ${fDay(dOf(h.date))} · reminder ${fDay(holRemindAt(h.date))}</span></span>
      ${holInG(h.date) ? '<span class="good small">✓ added</span>' : `<a class="secondary" style="margin:0;padding:6px 10px;text-decoration:none" data-holg="${esc(h.date)}" href="${holGcal(h)}" target="_blank" rel="noopener">Add</a>`}</div>`).join('')}
    <button class="linkbtn" id="hol-gdone" style="margin-top:6px">${left ? 'Skip – the phone notification still comes' : 'Done'}</button></section>`;
}
/* ---------------- Google Calendar: add the "plan leave" reminders by itself (Google sign-in in the browser, calendar events only) ---------------- */
const GCAL_CLIENT = '577415033929-79a1qdfrblo4ggfv781bpqhdii469qp3.apps.googleusercontent.com';
const GCAL_SCOPE = 'https://www.googleapis.com/auth/calendar.events';
function gcalOn() { return !!((state.docs.profile || {}).gcalOn); }
const GCAL_BACK = location.origin + location.pathname.replace(/index\.html$/, '');      // where Google sends you back (iPhone home-screen app)
const gcalStandalone = () => navigator.standalone === true || (window.matchMedia && matchMedia('(display-mode: standalone)').matches);
function gcalRedirect(next) {                       // iPhone home-screen app: no pop-up windows, so go to Google and come back
  const st = Math.random().toString(36).slice(2); LS.set('gcalWait', { st, next, at: Date.now() });
  const q = new URLSearchParams({ client_id: GCAL_CLIENT, redirect_uri: GCAL_BACK, response_type: 'token', scope: GCAL_SCOPE, include_granted_scopes: 'true', state: st });
  if (!gcalOn()) q.set('prompt', 'consent');
  location.href = 'https://accounts.google.com/o/oauth2/v2/auth?' + q.toString();
}
{ // back from Google: #access_token=…&state=…  → keep the token for its hour, open Holidays and finish the job
  const h = new URLSearchParams(location.hash.slice(1)), w = LS.get('gcalWait', null);
  if ((h.get('access_token') || h.get('error')) && w && h.get('state') === w.st) {
    history.replaceState(null, '', location.pathname); LS.set('gcalWait', null); state.tab = 'holidays';
    if (h.get('access_token') && /calendar\.events/.test(h.get('scope') || GCAL_SCOPE)) { state.gTok = { t: h.get('access_token'), exp: Date.now() + (Number(h.get('expires_in')) || 3600) * 1000 }; LS.set('gTok', state.gTok); state.gResume = w.next; }
    else setTimeout(() => toast('Google didn’t allow it' + (h.get('error') ? ` (${h.get('error')})` : '')), 800);
  } else { const t = LS.get('gTok', null); if (t && t.exp > Date.now() + 60000) state.gTok = t; }
}
function gcalTokOk() { return state.gTok && state.gTok.exp > Date.now() + 60000; }
function gcalLoad() {                               // load Google's sign-in script early, so the tap opens the window straight away
  if (window.google && google.accounts && google.accounts.oauth2) return Promise.resolve();
  if (state.gLoad) return state.gLoad;
  state.gLoad = new Promise((ok, no) => { const sc = document.createElement('script'); sc.src = 'https://accounts.google.com/gsi/client'; sc.async = true; sc.onload = ok; sc.onerror = () => { state.gLoad = null; no(new Error('Couldn’t reach Google')); }; document.head.appendChild(sc); });
  return state.gLoad;
}
function gcalAuth(then, next) {                     // must run inside a tap; Google shows its window, then calls back with a 1-hour token
  if (!(window.google && google.accounts && google.accounts.oauth2)) { if (gcalStandalone()) { gcalRedirect(next || 'sync'); return; } toast('Google is still loading – tap again in a second'); gcalLoad().catch(() => {}); return; }
  const tc = google.accounts.oauth2.initTokenClient({ client_id: GCAL_CLIENT, scope: GCAL_SCOPE,
    callback: r => { if (!r || r.error || !r.access_token) { toast('Google didn’t allow it' + (r && r.error ? ` (${r.error})` : '')); return; }
      if (!google.accounts.oauth2.hasGrantedAllScopes(r, GCAL_SCOPE)) { toast('Please allow access to calendar events'); return; }
      state.gTok = { t: r.access_token, exp: Date.now() + (Number(r.expires_in) || 3600) * 1000 }; LS.set('gTok', state.gTok); then && then(); },
    error_callback: e => { if (e && e.type === 'popup_closed') toast('Google window closed'); else gcalRedirect(next || 'sync'); } });
  tc.requestAccessToken({ prompt: gcalOn() ? '' : 'consent' });
}
const gcalId = date => 'mmhol' + date.replace(/-/g, '');           // fixed id per holiday, so adding twice never makes a copy
async function gcalApi(method, path, body) {
  const r = await fetch('https://www.googleapis.com/calendar/v3/calendars/primary/events' + path, { method, headers: { Authorization: 'Bearer ' + state.gTok.t, 'Content-Type': 'application/json' }, body: body ? JSON.stringify(body) : undefined });
  if (r.status === 401) { state.gTok = null; LS.set('gTok', null); throw new Error('Google sign-in expired – tap again'); }
  return r;
}
function gcalEvent(h) {
  const r = isoOf(holRemindAt(h.date)), wd = WDAY[dOf(h.date).getDay()];
  return { id: gcalId(h.date), summary: `Plan leave: ${h.name} (${fDay(dOf(h.date))})`,
    description: `${h.name} is on ${wd} ${fDay(dOf(h.date))}. ${holTip(h.date)}. Apply for leave and book travel now.\n\nAdded by MyMoney.`,
    start: { dateTime: `${r}T09:00:00+05:30`, timeZone: 'Asia/Kolkata' }, end: { dateTime: `${r}T09:15:00+05:30`, timeZone: 'Asia/Kolkata' },
    reminders: { useDefault: false, overrides: [{ method: 'popup', minutes: 0 }] }, status: 'confirmed' };
}
async function gcalSync() {                         // add every upcoming holiday not yet in Google; remove the ones deleted here
  if (!gcalTokOk()) return; if (state.gBusy) return; state.gBusy = true; render();
  const p0 = state.docs.profile || {}, done = new Set((p0.holGcal || []).filter(d => d > isoToday())), del = (p0.gcalDel || []).slice();
  let added = 0, fail = 0;
  try {
    for (const h of holList().filter(x => x.date > isoToday() && !done.has(x.date))) {
      const ev = gcalEvent(h); let r = await gcalApi('POST', '', ev);
      if (r.status === 409) r = await gcalApi('PUT', '/' + ev.id, ev);           // made before (maybe deleted): bring it back
      if (r.ok) { done.add(h.date); added++; } else fail++;
    }
    const left = [];
    for (const d of del) { const r = await gcalApi('DELETE', '/' + gcalId(d)); if (!(r.ok || r.status === 404 || r.status === 410)) left.push(d); }
    const p = Object.assign({}, Array.isArray(state.docs.profile) ? {} : state.docs.profile || {}, { gcalOn: true, holGcal: [...done].sort(), gcalDel: left });
    state.docs.profile = p; await saveDoc('profile', 'Google Calendar reminders');
    toast(fail ? `Added ${added}, ${fail} failed – try again` : added ? `Added ${added} reminder${added > 1 ? 's' : ''} to Google Calendar` : 'Google Calendar is up to date');
  } catch (e) { toast(e.message || 'Couldn’t reach Google'); }
  state.gBusy = false; state.holNew = null; render();
}
function gcalNeed() { const done = new Set((((state.docs.profile || {}).holGcal) || [])); return holList().filter(h => h.date > isoToday() && !done.has(h.date)).length + ((((state.docs.profile || {}).gcalDel) || []).length); }
function gcalSection() {
  const on = gcalOn(), need = gcalNeed(), ok = gcalTokOk();
  if (!on) return `<section class="sec box"><div class="sec-h"><h3>Google Calendar</h3><span class="small muted">not connected</span></div>
      <p class="small" style="margin:0 0 6px">Connect once and every holiday you save gets its “Plan leave” reminder in Google Calendar by itself – 9:00 am, 60 days before. Deleting a holiday removes it.</p>
      <button class="primary" id="gc-connect">Connect Google Calendar</button>
      <p class="small muted" style="margin:6px 0 0">Google may say the app isn’t verified (it’s your own private app): tap <b>Continue</b>, then <b>Allow</b>. Only calendar events are shared.</p></section>`;
  return `<section class="sec box"><div class="sec-h"><h3>Google Calendar</h3><span class="small good">connected</span></div>
      <p class="small" style="margin:0 0 6px">${state.gBusy ? 'Adding reminders…' : need ? `<b>${need}</b> reminder${need > 1 ? 's' : ''} to send to Google.` : 'All upcoming holidays are in Google Calendar (📅✓).'}${ok ? '' : ' Google asks you to tap Allow about once an hour.'}</p>
      ${need && !state.gBusy ? `<button class="primary" data-gcsync="1">Add ${need > 1 ? 'them' : 'it'} to Google Calendar</button>` : ''}
      <button class="linkbtn" id="gc-off" style="margin-top:6px">Disconnect</button></section>`;
}
function bindGcal() {
  const $ = id => document.getElementById(id); gcalLoad().catch(() => {});
  const connect = async () => { const old = state.docs.profile; state.docs.profile = Object.assign({}, Array.isArray(old) ? {} : old || {}, { gcalOn: true }); render(); await gcalSync(); };
  if (state.gResume && gcalTokOk() && state.docs.profile) { const nx = state.gResume; state.gResume = null; setTimeout(nx === 'connect' ? connect : gcalSync, 300); }
  if ($('gc-connect')) $('gc-connect').onclick = () => gcalAuth(connect, 'connect');
  document.querySelectorAll('[data-gcsync]').forEach(b => b.onclick = () => gcalTokOk() ? gcalSync() : gcalAuth(gcalSync, 'sync'));
  if ($('gc-off')) $('gc-off').onclick = async () => { try { if (state.gTok && window.google) google.accounts.oauth2.revoke(state.gTok.t, () => {}); } catch (e) {}
    state.gTok = null; LS.set('gTok', null); const old = state.docs.profile, p = Object.assign({}, Array.isArray(old) ? {} : old || {}); p.gcalOn = false; state.docs.profile = p; render();
    try { await saveDoc('profile', 'Google Calendar disconnected'); toast('Disconnected – reminders already in Google stay there'); } catch (e) { state.docs.profile = old; toast(e.message || 'Couldn’t reach GitHub'); render(); } };
}
function holIcs(list) {
  const f = d => isoOf(d).replace(/-/g, ''), stamp = new Date().toISOString().replace(/[-:]/g, '').replace(/\.\d+/, ''), esc2 = s => String(s).replace(/([,;\\])/g, '\\$1');
  const ev = list.map(h => { const r = holRemindAt(h.date), nx = new Date(r); nx.setDate(nx.getDate() + 1);
    return ['BEGIN:VEVENT', `UID:mymoney-hol-${h.date}@mymoney`, `DTSTAMP:${stamp}`, `DTSTART:${f(r)}T033000Z`, `DTEND:${f(r)}T034500Z`,
      `SUMMARY:${esc2('Plan leave: ' + h.name + ' (' + fDay(dOf(h.date)) + ')')}`, `DESCRIPTION:${esc2(h.name + ' is on ' + WDAY[dOf(h.date).getDay()] + '. ' + holTip(h.date) + '. Apply for leave and book travel now.')}`,
      'BEGIN:VALARM', 'ACTION:DISPLAY', 'DESCRIPTION:Plan your leave', 'TRIGGER:PT0M', 'END:VALARM', 'END:VEVENT'].join('\r\n'); });
  return ['BEGIN:VCALENDAR', 'VERSION:2.0', 'PRODID:-//MyMoney//Holidays//EN', 'CALSCALE:GREGORIAN', ...ev, 'END:VCALENDAR'].join('\r\n');
}
const HOL_MON = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec'];
function holParse(text, year) {
  const out = [], seen = new Set(); let prev = '';
  { const hy = String(text || '').match(/holidays?\D{0,25}(20\d{2})|(20\d{2})\s*holidays?/i); if (hy) year = Number(hy[1] || hy[2]); }   // "Holidays for 2026" sets the year
  const WD = /(?<!good\s)\b(mon|tue|wed|thu|fri|sat|sun)(day|sday|nesday|rsday|urday)?\b\.?/gi;
  const tidy = s => String(s).replace(/[^A-Za-z0-9'&().\- ]+/g, ' ').replace(/\s+/g, ' ').replace(/^[\s\-.()]+|[\s\-.(]+$/g, '').trim();
  const nameOf = s => tidy(String(s).replace(WD, ' ').replace(/^\W*\d{1,3}\s*[.)\-:]?\s+/, ' ').replace(/\b\d{4}\b/g, ' '));
  for (const raw of String(text || '').split(/\r?\n/)) {
    const line = raw.replace(/[|_]/g, ' ').replace(/\s+/g, ' ').trim(); if (!line) continue;
    if (/\b\d{1,2}:\d{2}\b/.test(line)) continue;                    // a chat / screenshot time stamp, not a holiday
    let d = null, used = '';
    const a = line.match(/\b(\d{1,2})\s?([\/\-.])\s?(\d{1,2})\s?\2\s?(\d{4}|\d{2})\b/);
    if (a) { let x = +a[1], y2 = +a[3], yy = +a[4]; if (yy < 100) yy += 2000; if (y2 > 12 && x <= 12) [x, y2] = [y2, x]; d = [yy, y2, x]; used = a[0]; }
    else {
      const df = line.match(/\b(\d{1,2})(?:st|nd|rd|th)?[\s\-.,]*(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*\.?(?:[\s\-.,']*(\d{4})\b)?/i);
      const mf = line.match(/\b(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*\.?\s*(\d{1,2})(?:st|nd|rd|th)?\b(?:,?\s*(\d{4})\b)?/i);
      const useMf = mf && (!df || (mf[3] && !df[3]) || (!df[3] && !mf[3] && df.index === 0 && /^\d{1,3}\s/.test(line)));
      if (useMf) { d = [mf[3] ? +mf[3] : year, HOL_MON.indexOf(mf[1].toLowerCase()) + 1, +mf[2]]; used = mf[0]; }
      else if (df) { d = [df[3] ? +df[3] : year, HOL_MON.indexOf(df[2].toLowerCase()) + 1, +df[1]]; used = df[0]; }
    }
    if (!d) { const c = nameOf(line); if (c.length >= 3 && !/^(s\.?\s?no|sl|date|day|holiday|occasion|festival|list)\b/i.test(c)) prev = c; continue; }
    const [y, mo, da] = d, dt = new Date(y, mo - 1, da);
    if (dt.getMonth() !== mo - 1 || dt.getDate() !== da || y < 2020 || y > 2100) continue;
    let name = nameOf(line.replace(used, ' ')); if (name.length < 3 || /^\d+$/.test(name)) name = prev;
    const iso = isoOf(dt); if (seen.has(iso)) continue; seen.add(iso);
    out.push({ date: iso, name: (name || 'Holiday').slice(0, 60), keep: true }); prev = '';
  }
  return out.sort((a, b) => a.date.localeCompare(b.date));
}
function shrinkImage(file, max = 1800) {
  return new Promise((ok, no) => { const fr = new FileReader(); fr.onerror = () => no(new Error('Couldn’t open the picture'));
    fr.onload = () => { const im = new Image(); im.onerror = () => no(new Error('Couldn’t open the picture'));
      im.onload = () => { const k = Math.min(1, max / Math.max(im.width, im.height)), c = document.createElement('canvas'); c.width = Math.round(im.width * k); c.height = Math.round(im.height * k);
        const x = c.getContext('2d'); x.fillStyle = '#fff'; x.fillRect(0, 0, c.width, c.height); x.drawImage(im, 0, 0, c.width, c.height); ok(c.toDataURL('image/jpeg', 0.85)); };
      im.src = fr.result; }; fr.readAsDataURL(file); });
}
function holYear() { const t = new Date(); return state.holYear || (t.getMonth() >= 9 ? t.getFullYear() + 1 : t.getFullYear()); }
function viewHolidays() {
  const l = holList(), today = isoToday(), next = l.find(h => h.date >= today), s = state.hol || {}, yr = holYear();
  const left = next ? Math.round((dOf(next.date) - dOf(today)) / DAY) : 0;
  const row = (r, i) => `<div class="row2" style="align-items:end;margin-top:6px"><div style="flex:0 0 42%"><input class="inp" type="date" data-holr="${i}" data-k="date" value="${esc(r.date)}"></div>
      <div style="display:flex;gap:6px;align-items:center"><input class="inp" data-holr="${i}" data-k="name" value="${esc(r.name)}" placeholder="Holiday name"><input type="checkbox" data-holr="${i}" data-k="keep" ${r.keep ? 'checked' : ''} aria-label="Keep"></div></div>`;
  return `${holGoogleCard()}<section class="hero"><p class="hero-k" style="margin-top:0">Next holiday</p>
      ${next ? `<h2 class="hero-v" style="font-size:1.5rem">${esc(next.name)}</h2><p class="hero-s" style="margin:0">${WDAY[dOf(next.date).getDay()]} ${fDay(dOf(next.date))} · in ${left} days<br>${esc(holTip(next.date))}</p>`
        : `<h2 class="hero-v" style="font-size:1.4rem">No holidays saved</h2><p class="hero-s" style="margin:0">Add your office holiday list from a screenshot below.</p>`}</section>
    <section class="sec box"><div class="sec-h"><h3>Add from a screenshot</h3></div>
      <p class="small muted" style="margin:0 0 6px">Pick a photo or screenshot of the holiday list. The app reads the dates on this phone, then you check them before saving. Only the dates are kept – the picture isn’t saved. Adding the same list again just updates it.</p>
      <div class="row2"><div><label class="f" for="hol-year">Year of the list</label><input class="inp num" id="hol-year" inputmode="numeric" value="${yr}"></div><div><label class="f" for="hol-file">Screenshot</label><input class="inp" id="hol-file" type="file" accept="image/*"></div></div>
      ${s.img ? `<img src="${s.img}" alt="Holiday list screenshot" style="width:100%;max-height:260px;object-fit:contain;border-radius:8px;margin-top:8px;background:#fff">` : ''}
      ${s.busy ? `<p class="small" style="margin:8px 0 0">${esc(s.busy)}</p>` : ''}
      ${s.rows ? `<p class="small" style="margin:8px 0 0"><b>${s.rows.filter(r => r.keep && r.date).length} found</b> – fix any wrong date or name, untick anything that isn’t a holiday. Dates already gone are unticked.</p>
        ${s.rows.map(row).join('')}
        <div class="row2" style="margin-top:8px"><button class="secondary" id="hol-addrow" style="margin:0">+ Add a row</button><button class="primary" id="hol-save" style="margin:0">Save ${s.rows.filter(r => r.keep && r.date && String(r.name).trim()).length} holidays</button></div>` : `<button class="secondary" id="hol-manual" style="margin-top:8px">Type them in instead</button>`}</section>
    <section class="sec box"><div class="sec-h"><h3>Your holidays</h3><span class="small muted">${l.length}</span></div>
      ${l.length ? l.map(h => { const past = h.date < today, rm = holRemind(h.date); return `<div class="kv" style="${past ? 'opacity:.5' : ''}"><span><b>${esc(h.name)}</b><br><span class="small muted">${WDAY[dOf(h.date).getDay()].slice(0, 3)} ${fDay(dOf(h.date))} · ${esc(holTip(h.date))}${past ? '' : `<br>Reminder ${isoOf(rm) <= today ? 'already passed – plan now' : 'on ' + fDay(rm)}`}</span></span>
        <span class="num" style="white-space:nowrap">${past ? '' : holInG(h.date) ? '<span class="small good" title="Reminder is in Google Calendar">📅✓</span> ' : `<a class="linkbtn" data-holg="${esc(h.date)}" href="${holGcal(h)}" target="_blank" rel="noopener" title="Add the reminder to Google Calendar">📅</a> `}<button class="linkbtn" data-holdel="${esc(h.date)}" aria-label="Delete">✕</button></span></div>`; }).join('') : '<p class="small muted" style="margin:0">Nothing yet.</p>'}</section>
    ${gcalSection()}
    <section class="sec box"><div class="sec-h"><h3>Reminders</h3></div>
      <p class="small" style="margin:0 0 6px">📱 The app notifies this phone <b>60 days before</b> each holiday at 8:30 am (or the next morning, if a holiday you add is closer than that), so you can apply for leave and book tickets early.</p>
      <p class="small" style="margin:0 0 6px">📅 <b>Google Calendar</b>: connected, the reminders go in by themselves (9:00 am, 60 days before); not connected, tap 📅 next to a holiday. 📅✓ means it’s already there. You can also download all of them as one file to import on a computer.</p>
      <button class="secondary" id="hol-ics" ${l.some(h => h.date >= today) ? '' : 'disabled'}>Download all reminders (.ics)</button></section>
`;
}
async function holDropImgs() {                 // screenshots are only read, never kept: delete any saved earlier
  const p = state.docs.profile || {}, imgs = (p.holidayImgs || []).slice(); if (!imgs.length) return;
  for (const x of imgs) { try { await GH.remove(x.path, 'Remove holiday screenshot'); } catch (e) { /* try again next time */ return; } }
  const q = Object.assign({}, state.docs.profile); delete q.holidayImgs; state.docs.profile = q; await saveDoc('profile', 'Holiday screenshots removed');
}
async function holSave() {
  const s = state.hol || {}, yr = holYear(), keep = (s.rows || []).filter(r => r.keep && /^\d{4}-\d{2}-\d{2}$/.test(r.date) && String(r.name).trim());
  if (!keep.length) { toast('Nothing to save'); return; }
  const old = state.docs.holidays, by = new Map(holList().map(h => [h.date, h]));
  keep.forEach(r => by.set(r.date, { id: 'h' + r.date.replace(/-/g, ''), date: r.date, name: String(r.name).trim().slice(0, 60) }));
  state.docs.holidays = [...by.values()].sort((a, b) => a.date.localeCompare(b.date)); state.hol = { busy: 'Saving…' }; render();
  try {
    await saveDoc('holidays', `Holidays: ${keep.length} saved`);
    await holDropImgs();
    state.hol = null; state.holNew = keep.map(r => r.date).filter(d => d > isoToday() && !holInG(d)); toast(`Saved ${keep.length} holidays`); window.scrollTo(0, 0); if (gcalOn() && gcalTokOk()) setTimeout(gcalSync, 50);
  } catch (e) { state.docs.holidays = old; state.hol = s; toast(e.message || 'Couldn’t reach GitHub'); }
  render();
}
function bindHolidays() {
  const $ = id => document.getElementById(id); if (!$('hol-year')) return;
  liveType('hol-year', v => { const x = numOf(v); if (x >= 2020 && x <= 2100) state.holYear = x; }, 600);
  if ($('hol-file')) $('hol-file').onchange = async e => {
    const f = e.target.files && e.target.files[0]; if (!f) return;
    try { const img = await shrinkImage(f); state.hol = { img, busy: 'Reading the dates… (first time takes a little longer)' }; render();
      const text = await ocrImage(img), rows = holParse(text, holYear()), t0 = isoToday(); rows.forEach(r => { r.keep = r.date >= t0; });
      state.hol = { img, rows: rows.length ? rows : [{ date: '', name: '', keep: true }], busy: rows.length ? '' : 'Couldn’t find dates in the picture – type them below.' };
    } catch (err) { state.hol = Object.assign({}, state.hol || {}, { rows: (state.hol && state.hol.rows) || [{ date: '', name: '', keep: true }], busy: (err.message || 'Couldn’t read the picture') + ' – type the dates below.' }); }
    render(); };
  if ($('hol-manual')) $('hol-manual').onclick = () => { state.hol = { rows: [{ date: '', name: '', keep: true }] }; render(); };
  if ($('hol-addrow')) $('hol-addrow').onclick = () => { state.hol.rows.push({ date: '', name: '', keep: true }); render(); };
  document.querySelectorAll('[data-holr]').forEach(el => { const i = Number(el.dataset.holr), k = el.dataset.k;
    el.onchange = el.oninput = () => { const r = state.hol && state.hol.rows[i]; if (!r) return; r[k] = k === 'keep' ? el.checked : el.value; if (k === 'keep') render(); }; });
  if ($('hol-save')) $('hol-save').onclick = () => holSave();
  if ($('hol-gdone')) $('hol-gdone').onclick = () => { state.holNew = null; render(); };
  bindGcal();
  document.querySelectorAll('[data-holg]').forEach(a => a.addEventListener('click', () => setTimeout(() => holMarkG(a.dataset.holg), 300)));
  if ($('hol-ics')) $('hol-ics').onclick = () => { const l = holList().filter(h => h.date >= isoToday()), url = URL.createObjectURL(new Blob([holIcs(l)], { type: 'text/calendar' })), a = document.createElement('a');
    a.href = url; a.download = 'holiday-leave-reminders.ics'; document.body.appendChild(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(url), 4000); };
  document.querySelectorAll('[data-holdel]').forEach(b => b.onclick = async () => { const d = b.dataset.holdel, old = state.docs.holidays; state.docs.holidays = holList().filter(h => h.date !== d);
    if (holInG(d)) { const p = Object.assign({}, state.docs.profile); p.holGcal = (p.holGcal || []).filter(x => x !== d); if (gcalOn()) p.gcalDel = [...new Set([...(p.gcalDel || []), d])]; state.docs.profile = p; saveDoc('profile', 'Holiday reminder removed').catch(() => {}).then(() => { if (gcalOn() && gcalTokOk()) gcalSync(); }); }
    render();
    try { await saveDoc('holidays', 'Holiday removed'); toast('Removed'); } catch (e) { state.docs.holidays = old; toast(e.message || 'Couldn’t reach GitHub'); render(); } });
  if (((state.docs.profile || {}).holidayImgs || []).length && !state.holClean) { state.holClean = true; holDropImgs().catch(() => {}); }
}
document.addEventListener('click', e => { const b = e.target.closest && e.target.closest('#hl-goal'); if (b) homeGoalSync(); });

/* ---------- Older transactions: Excel keeps them in 5-year archive files; loaded only when a screen needs old years ---------- */
const archList = () => ((state.data && state.data.archive) || []).filter(x => x && x.path);
const archSig = () => archList().map(x => x.path + ':' + x.sum).join('|');
const archYears = () => { const l = archList(); return l.length ? `${Math.min(...l.map(x => x.first || x.from))}–${Math.max(...l.map(x => x.last || x.to))}` : ''; };
const archRows = () => archList().reduce((a, x) => a + (Number(x.rows) || 0), 0);
{ const c = LS.get('arch', null); if (c && c.sig && c.sig === archSig() && c.rows) state.archT = { cols: c.cols, rows: c.rows }; }
async function archLoad() {
  if (state.archBusy || !archList().length) return; const sig = archSig(); state.archBusy = true; render();
  try {
    const parts = await Promise.all(archList().slice().sort((a, b) => b.from - a.from).map(async x => { const r = await GH.call('GET', x.path, { raw: true }); if (!r.ok) throw httpError(r.status); return r.json(); }));
    state.archT = { cols: parts[0].cols, rows: [].concat(...parts.map(p => p.rows)) };
    LS.set('arch', { sig, cols: state.archT.cols, rows: state.archT.rows });
    toast(`Loaded ${state.archT.rows.length.toLocaleString('en-IN')} older transactions`);
  } catch (e) { toast('Couldn’t load older years – ' + (e.message || 'no connection')); }
  state.archBusy = false; render();
}
function archEnsure() { if (archList().length && (!state.archT || (LS.get('arch', {}) || {}).sig !== archSig()) && !state.archBusy) setTimeout(archLoad, 0); }
function archBar() {
  if (!archList().length) return '';
  if (state.archT) return `<p class="small muted" style="margin:0 0 8px">Including older years (${archYears()}) ✓</p>`;
  return `<div class="kv" style="margin:0 0 8px"><span class="small muted">Showing ${esc(fMon(pDate(state.data.liveFrom)) || 'recent years')} onward${state.archBusy ? ' · loading older…' : ''}</span>${state.archBusy ? '' : `<button class="chip" data-archload="1">Show ${archYears()}</button>`}</div>`;
}
document.addEventListener('click', e => { const b = e.target.closest && e.target.closest('[data-archload]'); if (b) archLoad(); });

/* ---------- speed: the heaviest figures are worked out once per screen draw, not again for every card that shows them ---------- */
const _memo = new Map();
['statuses', 'balanceRun', 'safeToday', 'walletData', 'payEvents'].forEach(n => {
  const f = window[n]; if (typeof f !== 'function') return;
  window[n] = function (...a) { const k = n + '|' + JSON.stringify(a); let v;
    if (_memo.has(k)) v = _memo.get(k); else { v = f.apply(this, a); _memo.set(k, v); }
    return Array.isArray(v) ? v.slice() : v; };          // a copy of the list, so one card sorting it doesn't change it for the next
});
{ const r0 = window.render; window.render = function (...a) { _memo.clear(); if (['report', 'year', 'divs'].includes(state.tab) || (state.tab === 'tx' && state.tx && String(state.tx.q || '').trim().length >= 3)) archEnsure(); try { return r0.apply(this, a); } finally { _memo.clear(); } }; }

/* ======================================================================
   v136: 5 tabs (Home · Spend · Invest · Plan · More), a simpler Home, thin lines instead of donuts, goal rings on Plan
   ====================================================================== */
MAIN_TABS.splice(0, MAIN_TABS.length, 'home', 'money', 'invest', 'worth', 'more');
Object.assign(TITLES, { money: 'Spend', invest: 'Invest', worth: 'Plan', more: 'More' });
Object.keys(NAV_OF).forEach(k => { if (NAV_OF[k] === 'home' && k !== 'home') NAV_OF[k] = 'more'; if (NAV_OF[k] === 'income') NAV_OF[k] = 'money'; });
Object.assign(NAV_OF, { income: 'money', salary: 'money', more: 'more', homeedit: 'home' });
SUBNAV.money = [['money', 'This month'], ['tx', 'Transactions'], ['bills', 'Bills'], ['ccards', 'Cards'], ['income', 'Income'], ['mplan', 'Money plan'], ['budget', 'Limits']];
SUBNAV.invest = [['invest', 'Overview'], ['holdings', 'Holdings'], ['sips', 'SIPs'], ['trade', 'Buy / sell'], ['pfedit', 'PF / PPF'], ['gains', 'Gains'], ['tax', 'Tax']];
SUBNAV.worth = [['worth', 'Net worth'], ['goals', 'Goals'], ['efund', 'Emergency fund'], ['future', 'Retirement'], ['cover', 'Insurance'], ['emergency', 'Emergency contacts']];
delete SUBNAV.income;
subnav = function () {           // the screen you're on always shows as the black chip, even if it lives under All tools
  const g = groupOf(state.tab), list = (SUBNAV[g] || []).slice(); if (!list.length) return '';
  if (!list.some(([t]) => t === state.tab) && TITLES[state.tab]) list.push([state.tab, TITLES[state.tab]]);
  return `<div class="subnav" role="tablist">${list.filter(([t]) => !isViewer() || viewerMay(t)).map(([t, l]) => `<button class="sn ${state.tab === t ? 'on' : ''}" data-gotab="${t}" role="tab" aria-selected="${state.tab === t}">${l}</button>`).join('')}</div>`;
};
// donuts → a total and thin bars (easier to read than slices)
cDonut = function (items, center, sub) {
  items = items.filter(x => x[1] > 0); const T = items.reduce((a, x) => a + x[1], 0); if (!T) return '';
  return `<div style="display:flex;align-items:baseline;gap:8px;margin:-2px 0 6px"><b class="num" style="font-size:26px;font-weight:500">${esc(center || kfmt(T))}</b><span class="small muted">${esc(sub || '')}</span></div>
    ${items.map((x, k) => `<div style="margin:9px 0 0"><div style="display:flex;justify-content:space-between;gap:10px;font-size:14px"><span style="overflow:hidden;white-space:nowrap;text-overflow:ellipsis">${esc(x[0])}</span><span class="num"><b>${kfmt(x[1])}</b> <span class="muted small">${Math.round(x[1] / T * 100)}%</span></span></div>
      <div style="height:4px;border-radius:2px;background:var(--hair);margin-top:5px"><i style="display:block;height:4px;border-radius:2px;width:${(x[1] / T * 100).toFixed(1)}%;background:${x[2] && !/^#5b6676$/i.test(x[2]) ? x[2] : 'var(--text)'};opacity:${k === 0 ? 1 : .75}"></i></div></div>`).join('')}`;
};
function spendRace(ym) {         // running total of spending day by day, this month against last month
  const [y, m] = ym.split('-').map(Number), prev = ymKey(new Date(y, m - 2, 1)), days = new Date(y, m, 0).getDate(), today = new Date();
  const isNow = ym === ymKey(today), upto = isNow ? today.getDate() : days;
  const run = (k, n2) => { const per = Array(32).fill(0); allTx().forEach(t => { if (t.Type === 'Expenses' && String(t.Date).startsWith(k)) per[Number(String(t.Date).slice(8, 10))] += spendAmt(t); });
    const out = []; let a = 0; for (let d = 1; d <= days; d++) { a += per[d] || 0; out.push(d <= n2 ? a : null); } return out; };
  const cur = run(ym, upto), last = run(prev, days), nowV = cur[upto - 1] || 0, lastV = last[upto - 1] || 0;
  const diff = lastV ? (nowV - lastV) / lastV : 0;
  return cbox(`Money out, ${mLab(ym)}`, `<div style="display:flex;align-items:baseline;gap:10px;flex-wrap:wrap"><b class="num" style="font-size:30px;font-weight:500">${inr(nowV)}</b>
      ${lastV ? `<span class="small ${diff > 0.05 ? 'bad' : 'good'}" style="font-weight:600">${diff >= 0 ? '▲' : '▼'} ${Math.abs(Math.round(diff * 100))}%</span><span class="small muted">vs ${mLab(prev)} by day ${upto}</span>` : ''}</div>
    ${cLine([[mLab(ym), cur, 'var(--text)'], [mLab(prev), last, 'var(--faint)', true]], Array.from({ length: days }, (_, i) => `${i + 1} ${mLab(ym)}`))}`);
}
CHARTS.money = () => { if (!state.data) return ''; const ym = budgetYm(), cur = topN(expBy(ym), 6), unu = unusualCats(ym);
  return spendRace(ym) + cbox('Where it went', cDonut(cur.map(x => unu[x[0]] ? [`${x[0]} ⚠ ${unu[x[0]].label}`, x[1]] : x), kfmt(cur.reduce((a, x) => a + x[1], 0)), 'spent so far')); };
// goal rings at the top of Plan
function goalRings() {
  if (!state.data) return ''; const rings = [];
  try { const P = efPlanGet(), base = num(P.base) || 0; if (base) { const need = efMonths() * base, have = efHaveNow(); rings.push(['Emergency fund', have / need, kfmt(need), have >= need ? 'done' : `${kfmt(have)} so far`, 'efund']); } } catch (e) {}
  (state.docs.goals || []).filter(g => Number(g.target) > 0).forEach(g => { const c = goalCalc(g); let ok = c.atDate >= g.target; try { ok = goalAfterTax(g).ok; } catch (e) {} rings.push([String(g.name).split(/[(–]/)[0].trim(), c.pct, kfmt(Number(g.target)), ok ? 'on track' : 'behind', 'goals']); });
  if (!rings.length) return '';
  return `<section class="sec box"><div class="sec-h"><h3>Your goals</h3><button data-gotab="goals">All ›</button></div>
    <p class="small muted" style="margin:-4px 0 10px">On track = enough after capital-gains tax.</p><div class="goal-rings">${rings.map(([nm, p, tgt, st, tab]) => `<button data-gotab="${tab}">${cRing(p, Math.round(Math.min(1, p) * 100) + '%', tgt, p >= 1 || st === 'on track' || st === 'done' ? 'var(--good)' : 'var(--text)', 84)}<b>${esc(nm)}</b><span class="${st === 'behind' ? 'warn' : 'muted'}">${esc(st)}</span></button>`).join('')}</div></section>`;
}
{ const oldW = CHARTS.worth; CHARTS.worth = () => goalRings() + (oldW ? oldW() : ''); }
// the simpler Home: safe to spend, next 3 payments, at most 2 alerts, net worth
function homeComing() {
  const B = balanceRun(), t = dayOnly(new Date()); if (!B) return [];
  return B.ev.filter(e => e.amt < 0 && e.d >= t).sort((a, b) => a.d - b.d).slice(0, 3);
}
function homeAlerts2() {
  const out = [];
  const d = tokenDays(); if (d != null && d <= 14) out.push(['bad', `<b>GitHub token ${d < 0 ? 'has expired' : `expires in ${d} day${d === 1 ? '' : 's'}`}.</b> Make a new one and paste it in ⚙︎.`]);
  tbl('AppAlerts').map(x => String(x.Alert || '')).filter(x => /^⚠/.test(x)).forEach(x => out.push(['warn', esc(x.replace(/^[⚠ℹ]\s*/, ''))]));
  return out.slice(0, 2);
}
const ICON_OF = e => /card/i.test(e.name) ? '💳' : /rent|house|home/i.test(e.name) ? '🏠' : /sip|fund|ppf|rd\b/i.test(e.name) || e.kind === 'save' ? '📈' : /emi|loan/i.test(e.name) ? '🏦' : '🧾';
function viewHomeSimple() {
  const S = safeToday(), net = netPay(), lim = S ? S.lim : spendLimit(net, activePlan()), spent = S ? S.spent : budgetSpent(), used = lim > 0 ? spent / lim : 0;
  const coming = homeComing(), al = homeAlerts2(), td = (() => { try { return portfolioToday(); } catch (e) { return null; } })();
  const dueIn = d => { const k = Math.round((d - dayOnly(new Date())) / DAY); return k <= 0 ? 'Today' : k === 1 ? 'Tomorrow' : `In ${k} days`; };
  return `<section class="hero">
      <p class="hero-k" style="margin-top:0">Safe to spend today</p>
      <h2 class="hero-v num">${S ? (S.left <= 0 ? '₹0' : inr(S.perDay)) : '–'}</h2>
      <p class="hero-s" style="margin:-6px 0 0">${S ? (S.left <= 0 ? 'Over this month’s limit – essentials only until salary' : `a day for ${S.daysLeft} day${S.daysLeft === 1 ? '' : 's'}, after rent, SIPs and card bills still to come`) : 'Set your monthly limits to see this'}</p>
      ${lim > 0 ? `<div class="meter ${used > 1 ? 'over' : ''}" style="margin-top:16px"><i style="width:${Math.min(100, used * 100).toFixed(1)}%"></i></div>
      <div style="display:flex;justify-content:space-between;margin-top:8px;font-size:13px" class="hero-s"><span class="num">${inr(spent)} of ${inr(lim)} spent</span><span>${Math.round(used * 100)}%</span></div>` : ''}
    </section>
    <!--hp:pills--><div class="pill-row"><button class="pill dark" data-csquick>＋ Card spend</button><button class="pill" data-cashquick>＋ Cash</button><button class="pill" data-gotab="bills">Bills</button><button class="pill" data-gotab="tx">Transactions</button><button class="pill" data-gotab="goals">Goals</button><a class="pill dark" href="receipts.html">Receipt</a></div>
    <!--hp:coming-->${coming.length ? `<section class="sec box"><div class="sec-h"><h3>Coming up</h3><button data-gotab="paycal">See all</button></div>
      ${coming.map(e => `<div class="cu-row"><span class="cu-i" aria-hidden="true">${ICON_OF(e)}</span><span class="cu-t"><b>${esc(e.name)}</b><span>${esc(fDay(e.d).replace(/ \d{4}$/, ''))}</span></span><span class="cu-v"><b class="num">${inr(-e.amt)}</b><span class="${(e.d - dayOnly(new Date())) / DAY <= 3 ? 'warn' : 'muted'}">${dueIn(e.d)}</span></span></div>`).join('')}</section>` : ''}
    <!--hp:alerts-->${al.map(([c, h]) => `<div class="home-alert ${c}">${h}</div>`).join('')}
    <!--hp:worth--><button class="strip" data-gotab="worth"><span class="strip-i">₹</span><span class="strip-t"><span>Net worth</span><b class="num">${inr(worthNow().net)}</b></span><span class="strip-a">Plan ›</span></button>
    <!--hp:today-->${td ? `<button class="strip" data-gotab="invest"><span class="strip-i">${td.d >= 0 ? '▲' : '▼'}</span><span class="strip-t"><span>Stocks & funds today</span><b class="num ${td.d >= 0 ? 'good' : 'bad'}">${td.d >= 0 ? '+' : '−'}${inr(Math.abs(td.d))} · ${pctTxt(td.pct, 2)}</b></span><span class="strip-a">Invest ›</span></button>` : ''}
    <!--hp:end--><div style="height:16px"></div>`;
}

homeWalletGrid = (orig => function () { return state.homeFull ? orig() : ''; })(homeWalletGrid);
staleBanner = (orig => function () { return state.tab === 'home' && !state.homeFull ? '' : orig(); })(staleBanner);
// More: the things that used to be bottom tabs
{ const oldMore = viewMore;
  viewMore = function () { return `<section class="sec box"><div class="sec-h"><h3>Go to</h3></div>
      ${[['tools', '🧰', 'All tools', 'every screen, with search'], ['income', '💼', 'Income', 'salary, bonuses, classes'], ['holidays', '🌴', 'Holidays & leave', 'reminders 60 days before'], ['lockset', '🔒', 'Lock & look', 'PIN, Face ID, background']].map(([t, i, l, s]) => `<button class="navrow" data-gotab="${t}"><span aria-hidden="true">${i}</span><span class="nt">${l}<br><span class="small muted">${s}</span></span><span class="chev">›</span></button>`).join('')}
      <a class="navrow" href="receipts.html"><span aria-hidden="true">🧾</span><span class="nt">Coaching receipts<br><span class="small muted">make and share a receipt</span></span><span class="chev">›</span></a></section>` + oldMore(); }; }


/* SIP step-ups (sips.json: stepPct, stepEvery months, stepNext YYYY-MM, stepMax) – the daily job raises 'amount' on each step month */
function sipAmtAt(x, ym) {
  let a = Number(x.amount) || 0; const p = Number(x.stepPct) || 0, ev = Number(x.stepEvery) || 12, cap = Number(x.stepMax) || Infinity;
  if (Number(x.newAmount) > 0 && /^\d{4}-\d{2}$/.test(x.newFrom || '') && ym >= x.newFrom) a = Number(x.newAmount);
  if (!p || !/^\d{4}-\d{2}$/.test(x.stepNext || '')) return a;
  let [y, m] = x.stepNext.split('-').map(Number);
  while (`${y}-${String(m).padStart(2, '0')}` <= ym && a < cap) { a = Math.min(cap, Math.round(a * (1 + p / 100) / 100) * 100); m += ev; while (m > 12) { m -= 12; y++; } }
  return a;
}
function goalStepSips(g) {
  const links = (g.links || []).map(String); if (!links.length) return [];
  return (state.docs.sips || []).filter(x => x && x.stepPct && (links.includes(x.fund) || links.some(l => x.name && l.startsWith(x.name))));
}
function sipStepNote(x) {
  if (!x) return ''; const nw = Number(x.newAmount) > 0 && x.newFrom ? `${inr(x.newAmount)} from ${MON[Number(x.newFrom.slice(5)) - 1]} ${x.newFrom.slice(0, 4)}` : '';
  if (!x.stepPct || !x.stepNext) return nw; const [y, m] = x.stepNext.split('-').map(Number);
  return (nw ? nw + ' · then ' : '') + `+${x.stepPct}% every ${Number(x.stepEvery) === 6 ? '6 months' : 'year'} · next ${MON[m - 1]} ${y} → ${inr(sipAmtAt(x, x.stepNext))}${Number(x.amount) >= (Number(x.stepMax) || Infinity) ? ' (at its limit)' : ''}`;
}

function sipTotalNow(marketOnly) { const l = (state.docs.sips || []).filter(x => x && Number(x.amount) > 0 && !(marketOnly && /\bLIC\b/i.test(x.name))); return l.length ? l.reduce((a, x) => a + Number(x.amount), 0) : n(kpis().invest_plan_month) || 0; }

/* Goals after tax: equity funds – 12.5% LTCG (+4% cess) on gains above ₹1.25 L a financial year, 0.005% stamp duty on buys, 0.001% STT on selling */
const TAX = { ltcg: 0.125, cess: 0.04, free: 125000, stamp: 0.00005, stt: 0.00001 };
function goalAfterTax(g) {
  const c = goalCalc(g), st = goalStepSips(g), n0 = new Date(); let put = 0;
  if (st.length) for (let k = 1; k <= c.months; k++) { const ym = ymKey(new Date(n0.getFullYear(), n0.getMonth() + k, 1)); if (ym >= (g.from || '')) put += st.reduce((a, x) => a + sipAmtAt(x, ym), 0); }
  else put = (Number(g.monthly) || 0) * c.months;
  const cost0 = invHoldings().filter(h => (g.links || []).includes(h.name)).reduce((a, h) => a + (Number(h.invested) || 0), 0) + (Number(g.saved) || 0);
  const cost = cost0 + put * (1 - TAX.stamp), gain = Math.max(0, c.atDate - cost), tax1 = Math.max(0, gain - TAX.free) * TAX.ltcg * (1 + TAX.cess), tax2 = Math.max(0, gain - 2 * TAX.free) * TAX.ltcg * (1 + TAX.cess);
  const stt = c.atDate * TAX.stt;
  return { gross: c.atDate, cost, gain, tax: tax1 + stt, net: c.atDate - tax1 - stt, net2: c.atDate - tax2 - stt, ok: c.atDate - tax1 - stt >= (Number(g.target) || 0) };
}
goalPaceTag = (orig => function (g) {
  let t = ''; try { const T = goalAfterTax(g); if (T.gross > 0) t = `<p class="small" style="margin:6px 0 0">After tax: <b class="num ${T.ok ? 'good' : 'warn'}">≈ ${inr(T.net)}</b> <span class="muted">(${inr(T.tax)} tax on ${inr(T.gain)} gain${T.net2 > T.net + 500 ? ` · selling over 2 financial years keeps ${inr(T.net2 - T.net)} more` : ''})</span></p>`; } catch (e) {}
  return t + orig(g);
})(goalPaceTag);


function appGoalsOut() { return (state.docs.goals || []).filter(g => Number(g.target) > 0 && /^\d{4}/.test(g.date || '') && !/retire/i.test(g.name || '')).map(g => ({ year: Number(String(g.date).slice(0, 4)), cost: Number(g.target), short: String(g.name).split(/[(–-]/)[0].trim() })); }

/* v143: screens that were merged or removed open their replacement */
const GONE = { health: 'wallet', rules: 'wallet', review: 'moneydate', routine: 'moneydate', year: 'wrapped', glance: 'home', jars: 'goals', sinking: 'goals', creep: 'money', habits: 'money', homeedit: 'home', sheet: 'home', sheets: 'home', inputs: 'more', telegram: 'more', hike: 'income', nosalary: 'income', extrapat: 'income', crash: 'worth', lockins: 'worth', cards: 'ccards', warranty: 'more', family: 'more' };
render = (orig => function () { if (GONE[state.tab]) state.tab = GONE[state.tab]; return orig.apply(this, arguments); })(render);
TITLES.moneydate = 'Monthly check';

/* Correct a bank balance in the app (profile.bankFix): used until Excel sends a statement dated after the correction */
const BANK_DAY = s => { const m = String(s || '').match(/^(\d{1,2})[- ]([A-Za-z]{3})[- ](\d{2,4})/); if (m) { const mo = MON.findIndex(x => x.toLowerCase() === m[2].toLowerCase()); if (mo >= 0) { const y = m[3].length === 2 ? 2000 + Number(m[3]) : Number(m[3]); return `${y}-${String(mo + 1).padStart(2, '0')}-${m[1].padStart(2, '0')}`; } }
  const d = pDate(s); return d && !isNaN(d) ? ymdOf(d) : ''; };
bankAccounts = (orig => function () {
  const fx = (state.docs && state.docs.profile && state.docs.profile.bankFix) || {};
  return orig().map(a => { const f = fx[a.name]; if (!f || a.manual) return a; const xl = BANK_DAY(a.asOf);
    return !xl || f.at >= xl ? Object.assign({}, a, { bal: Number(f.bal) || 0, asOf: fDay(pDate(f.at)) + ' (you)', fixed: true, xlBal: a.bal }) : a; });
})(bankAccounts);
function bankFixCard() {
  const acc = bankAccounts().filter(a => !a.manual); if (!acc.length) return '';
  const e = state.bankEdit;
  return `<section class="sec box"><div class="sec-h"><h3>Bank balances</h3><span class="small muted">tap to correct</span></div>
    ${acc.map(a => e === a.name ? `<div style="padding:8px 0;border-top:1px solid var(--hair)"><label class="f" for="bf-bal">${esc(a.name)} – balance right now (₹)</label><input class="inp num" id="bf-bal" inputmode="decimal" value="${Math.round(a.bal)}">
        <div class="row2"><button class="secondary" id="bf-x" style="margin:0">Cancel</button><button class="primary" id="bf-save" style="margin:0">Save</button></div>${a.fixed ? `<button class="text-btn" id="bf-undo" style="margin-top:8px">Use Excel’s figure again (${inr(a.xlBal)})</button>` : ''}</div>`
      : `<button class="navrow" data-bankedit="${esc(a.name)}"><span class="nt">${esc(a.name)}<br><span class="small muted">as of ${esc(a.asOf || '–')}</span></span><b class="num">${inr(a.bal)}</b><span class="chev">✎</span></button>`).join('')}
    <p class="small muted" style="margin:8px 0 0">Your figure is used until Excel sends a newer statement for that account.</p></section>`;
}
document.addEventListener('click', async e => {
  const b = e.target.closest && e.target.closest('[data-bankedit]'), id = e.target && e.target.id;
  if (b) { state.bankEdit = b.dataset.bankedit; render(); const i = document.getElementById('bf-bal'); if (i) { i.focus(); i.select(); } return; }
  if (id === 'bf-x') { state.bankEdit = null; render(); return; }
  if (id === 'bf-save' || id === 'bf-undo') {
    const name = state.bankEdit, old = state.docs.profile, fx = Object.assign({}, (old && old.bankFix) || {});
    if (id === 'bf-save') { const v = numOf(document.getElementById('bf-bal').value); if (!isFinite(v)) { toast('Type the balance'); return; } fx[name] = { bal: v, at: ymdOf(new Date()) }; } else delete fx[name];
    state.docs.profile = Object.assign({}, old || {}, { bankFix: fx }); state.bankEdit = null; render();
    try { await saveDoc('profile', 'Bank balance correction'); toast('Saved'); } catch (err) { state.docs.profile = old; toast(err.message || 'Couldn’t reach GitHub'); render(); }
  }
});
{ const oldW2 = CHARTS.worth; CHARTS.worth = () => (oldW2 ? oldW2() : '') + bankFixCard(); }
{ const oldB = CHARTS.balance; CHARTS.balance = () => bankFixCard() + (oldB ? oldB() : ''); }
SEARCH_WORDS.worth = (SEARCH_WORDS.worth || '') + ' bank balance correct fix hdfc sbi icici account';

Object.assign(TITLES, { efund: 'Emergency fund', emergency: 'Emergency contacts' }); NAV_OF.efund = 'worth';
SEARCH_WORDS.efund = 'emergency fund joint account idfc balance update months safety'; SEARCH_WORDS.emergency = 'emergency contacts nominee family info';

/* v148: a calmer Goals page – one card per goal, the rest under "More" */
const shortGoal = nm => String(nm || '').split(/\s[(–-]\s?|\(/)[0].trim();
const lakh = v => (Math.abs(v) >= 1e7 ? '₹' + (v / 1e7).toFixed(2).replace(/\.?0+$/, '') + ' Cr' : Math.abs(v) >= 1e5 ? '₹' + (v / 1e5).toFixed(1).replace(/\.0$/, '') + ' L' : inr(v));
function goalFundLine(g) {
  const st = goalStepSips(g), ym = ymKey(new Date(new Date().getFullYear(), new Date().getMonth() + 1, 1));
  if (!st.length) return `${inr(g.monthly || 0)} a month`;
  const amt = st.reduce((a, x) => a + sipAmtAt(x, ym), 0), names = st.map(x => String(x.name).replace(/ (Prudential|India|Index|Nifty|Fund).*$/i, '').replace(/\s+/g, ' ').trim());
  const steps = [...new Set(st.filter(x => x.stepPct).map(x => `+${x.stepPct}% every ${Number(x.stepEvery) === 6 ? '6 months' : 'year'}`))];
  return `${inr(amt)} a month · ${esc(names.join(' + '))}${steps.length ? ' · ' + steps.join(', ') : ''}`;
}
viewGoals = function () {
  if (state.docEdit) return viewDocForm('goals');
  const gs = state.docs.goals || [], extra = state.goalExtra || {};
  if (!gs.length) return `<section class="hero"><p class="hero-k" style="margin-top:0">Goals</p><h2 class="hero-v" style="font-size:24px">Plan for what’s next</h2><p class="hero-s" style="margin:0">A car, a house, your child’s studies – see what to put in each month.</p></section><button class="primary" data-doc-add="goals">＋ Add a goal</button>`;
  const rows = gs.map(g => { let T = null; try { T = goalAfterTax(g); } catch (e) {} const c = goalCalc(g), tgt = Number(g.target) || 0, net = T ? T.net : c.atDate;
    return { g, c, T, tgt, net, ok: net >= tgt, have: (Number(g.saved) || 0) + linkedValue(g) }; });
  const real = rows.filter(r => !/retire/i.test(r.g.id + r.g.name)), okN = real.filter(r => r.ok).length;
  return `<section class="hero"><p class="hero-k" style="margin-top:0">Your goals</p><h2 class="hero-v num">${okN} of ${real.length} on track</h2>
      <p class="hero-s" style="margin:-6px 0 0">${inr(rows.reduce((a, r) => a + r.have, 0))} saved so far · judged after tax</p></section>
    ${rows.map(({ g, c, T, tgt, net, ok, have }) => { const x = extra[g.id] || 0, pct = tgt ? Math.min(1, have / tgt) : 0;
      return `<section class="sec box goal-card">
        <div style="display:flex;justify-content:space-between;align-items:flex-start;gap:10px"><div style="min-width:0"><h3 style="margin:0;font-size:18px">${esc(shortGoal(g.name))}</h3>
          <p class="small muted" style="margin:2px 0 0">${lakh(tgt)} by ${esc(fMon(pDate(g.date + '-01')))}</p></div>
          ${/retire/i.test(g.id + g.name) && !ok ? '<span class="goal-chip">One part</span>' : `<span class="goal-chip ${ok ? 'ok' : 'short'}">${ok ? '✓ On track' : 'Short ' + lakh(tgt - net)}</span>`}</div>
        <div class="meter" style="margin:12px 0 6px"><i style="width:${(pct * 100).toFixed(1)}%"></i></div>
        <div class="row small"><span><b class="num">${inr(have)}</b> saved</span><span class="muted">${Math.round(pct * 100)}%</span></div>
        <div class="kv" style="margin-top:8px"><span>Expected by then<br><span class="small muted">after tax, ~${Math.round((Number(g.ret) || 10))}% a year</span></span><b class="num ${ok ? 'good' : 'warn'}">${lakh(net)}</b></div>
        <p class="small" style="margin:6px 0 0">${goalFundLine(g)}</p>
        ${ok ? '' : /retire/i.test(g.id + g.name) ? `<p class="small muted" style="margin:6px 0 0">This fund is one part – EPF, PPF and your other savings make up the rest. <button class="linkbtn" data-gotab="future">See Retirement ›</button></p>` : `<p class="small warn" style="margin:6px 0 0">At this pace you reach it around ${esc(monthsLabel(c.reach))}.</p>`}
        <details class="goal-more"><summary>More</summary>
          ${T ? `<p class="small" style="margin:8px 0 0">Before tax ${lakh(T.gross)} · tax about ${inr(T.tax)} on ${lakh(T.gain)} gain${T.net2 > T.net + 500 ? ` · selling over 2 financial years saves ${inr(T.net2 - T.net)}` : ''}</p>` : ''}
          ${goalGlideTag(g)}${goalInflTag(g)}
          <label class="f" for="gx-${esc(g.id)}">What if I add more each month? <b class="num" id="gxv-${esc(g.id)}">+${inr(x)}</b></label>
          <input type="range" id="gx-${esc(g.id)}" data-gx="${esc(g.id)}" min="0" max="${Math.max(5000, Math.ceil((c.need || 10000) * 2 / 1000) * 1000)}" step="500" value="${x}">
          <p class="small muted" id="gxr-${esc(g.id)}" style="margin:4px 0 8px">${goalWhatIf(g, x)}</p>
          <label class="f" for="ga-${esc(g.id)}">Add money to this goal (bonus, gift…)</label>
          <div class="row2" style="margin-bottom:10px"><input class="inp num" id="ga-${esc(g.id)}" inputmode="decimal" placeholder="₹" style="margin:0"><button class="primary" data-goal-add="${esc(g.id)}" style="margin:0">Add</button></div>
          ${(g.adds || []).length ? `<p class="small muted" style="margin:0 0 10px">Added: ${(g.adds || []).slice(-3).map(a => `${inr(a.amount)} (${esc(fDay(pDate(a.date)).replace(/ \d{4}$/, ''))})`).join(' · ')}</p>` : ''}
          <button class="secondary" data-doc-edit="goals:${esc(g.id)}" style="margin:0">Edit goal</button>
        </details></section>`; }).join('')}
    <button class="primary" data-doc-add="goals">＋ Add a goal</button>
    ${viewEduCalc()}`;
};
CHARTS.goals = () => '';

/* v155: night look re-checked every 10 minutes; add money to a goal; tax-loss list on Gains */
setInterval(() => { if (!document.hidden) applyTheme(); }, 600000);
document.addEventListener('click', async e => {
  const b = e.target.closest && e.target.closest('[data-goal-add]'); if (!b) return;
  const id = b.dataset.goalAdd, inp = document.getElementById('ga-' + id), v = numOf(inp && inp.value);
  if (!(v > 0)) { toast('Type the amount'); if (inp) inp.focus(); return; }
  const old = state.docs.goals, t = isoToday();
  state.docs.goals = (old || []).map(g => g.id === id ? Object.assign({}, g, { saved: (Number(g.saved) || 0) + v, adds: [...(g.adds || []), { date: t, amount: v }].slice(-24) }) : g); render();
  try { await saveDoc('goals', `Added ${inr(v)} to a goal`); toast(`Added ${inr(v)}`); } catch (err) { state.docs.goals = old; toast(err.message || 'Couldn’t reach GitHub'); render(); }
});
function lossList() {
  return invHoldings().filter(h => h.units > 1e-6 && h.invested > 0).map(h => { const v = (h.value != null ? h.value : h.xlValue) || 0; return { name: h.name, loss: h.invested - v, v, pct: v / h.invested - 1 }; })
    .filter(x => x.loss > 100).sort((a, b) => b.loss - a.loss);
}

viewGains = (orig => function () {
  const L = lossList(); if (!L.length) return orig();
  return orig() + `<section class="sec box noprint"><div class="sec-h"><h3>Losses you could book</h3><span class="small muted">${inr(L.reduce((a, x) => a + x.loss, 0))}</span></div>
    ${L.map(x => `<div class="kv"><span>${esc(x.name.replace(/ Limited| Ltd\.?|\(India\)| Direct.*$/gi, ''))}<br><span class="small muted">worth ${inr(x.v)} · ${Math.round(x.pct * 100)}%</span></span><b class="num bad">−${inr(x.loss)}</b></div>`).join('')}
    <p class="small muted" style="margin:8px 0 0">Selling before 31 March books the loss: it is set off against this year’s gains, and what’s left carries forward for 8 years if you file your return on time. Only sell what you don’t expect to recover. Check with your CA first.</p></section>`;
})(viewGains);
TITLES.gains = 'Gains & tax harvesting';
SEARCH_WORDS.gains = (SEARCH_WORDS.gains || '') + ' tax harvest harvesting loss booking set off ltcg stcg';

/* v156: card spends – what you buy on a credit card, told by Siri or typed here (cardspends/*.json, Excel never reads them).
   The bank only shows the bill payment; this shows what the bill was made of. Not added to spending totals (the bill already is). */
const CS_CATS = ['Groceries', 'Food Online', 'Eating out', 'Shopping', 'Amazon', 'Travel', 'Fuel', 'Medical', 'Bills', 'Subscriptions', 'Other'];
async function loadCardSpends(force) {
  if (!state.cfg || !state.cfg.token || (state.csLoading && !force)) return; state.csLoading = true;
  try {
    const r = await GH.call('GET', 'cardspends'); let list = [];
    if (r.ok) { const a = await r.json(); list = Array.isArray(a) ? a.filter(f => f.type === 'file' && /\.json$/.test(f.name)) : []; } else if (r.status !== 404) throw httpError(r.status);
    const cache = LS.get('cardSpends', {}), next = {};
    for (const f of list) {
      if (cache[f.name] && cache[f.name].sha === f.sha) { next[f.name] = cache[f.name]; continue; }
      try { const e = await GH.getEntry('cardspends/' + f.name); next[f.name] = { sha: f.sha, e }; } catch (err) { /* skip a broken file */ }
    }
    LS.set('cardSpends', next); state.cardSpends = Object.entries(next).map(([name, v]) => ({ name, sha: v.sha, ...v.e })).filter(x => Number(x.amount) > 0);
    if (state.tab === 'ccards' || state.tab === 'home') render();
  } catch (err) { /* offline: keep what we have */ } finally { state.csLoading = false; }
}
function cardSpendsIn(ym) {
  if (!state.cardSpends) state.cardSpends = Object.entries(LS.get('cardSpends', {})).map(([name, v]) => ({ name, sha: v.sha, ...v.e })).filter(x => Number(x.amount) > 0);
  return state.cardSpends.filter(x => String(x.date || '').startsWith(ym));
}
function cardKey(nm) { const v = String(nm || '').toLowerCase().replace(/\s+/g, ' ').trim(), c = v && (state.docs.ccards || []).find(c => { const n = c.name.toLowerCase(); return n === v || n.includes(v) || v.includes(n); }); return c ? c.name : (nm || 'Card'); }
function cardSpendCard() {
  const ym = ymKey(new Date()), L = cardSpendsIn(ym).map(x => ({ ...x, category: csNorm(x.category) })), cards = (state.docs.ccards || []).map(c => c.name), byCard = {}, byCat = {};
  L.forEach(x => { const k = cardKey(x.card); byCard[k] = (byCard[k] || 0) + Number(x.amount); byCat[x.category || 'Other'] = (byCat[x.category || 'Other'] || 0) + Number(x.amount); });
  const tot = L.reduce((a, x) => a + Number(x.amount), 0), f = state.csForm || {};
  return `<section class="sec box"><div class="sec-h"><h3>Spent on cards · ${MON[new Date().getMonth()]}</h3><span class="small num"><b>${inr(tot)}</b></span></div>
    ${cards.map(nm => { const c = (state.docs.ccards || []).find(x => x.name === nm), v = byCard[nm] || 0, b = Number(c && c.budget) || 0;
      return `<div class="brow"><div class="row"><span>${esc(nm)}</span><span class="num small"><b>${inr(v)}</b>${b ? ` of ${inr(b)}` : ''}</span></div>${b ? `<div class="meter thin ${v > b ? 'over' : ''}"><i style="width:${Math.min(100, v / b * 100).toFixed(1)}%"></i></div>` : ''}${c ? billCheckLine(c) : ''}</div>`; }).join('')}
    ${Object.keys(byCat).length ? `<p class="small" style="margin:10px 0 0">${Object.entries(byCat).sort((a, b) => b[1] - a[1]).map(([k, v]) => `${esc(k)} <b class="num">${inr(v)}</b>`).join(' · ')}</p>` : '<p class="small muted" style="margin:8px 0 0">Nothing yet this month. Say “Hey Siri, Card spend” or add one below.</p>'}
    ${L.length ? `<div style="margin-top:8px">${L.slice().sort((a, b) => String(b.date).localeCompare(String(a.date))).slice(0, 6).map(x => `<div class="kv"><span>${esc(x.category || 'Other')}${x.note ? ' · ' + esc(String(x.note).slice(0, 30)) : ''}<br><span class="small muted">${esc(cardKey(x.card))} · ${esc(fDay(pDate(x.date)).replace(/ \d{4}$/, ''))}</span></span><span><b class="num">${inr(x.amount)}</b> <button class="linkbtn" data-csdel="${esc(x.name)}" aria-label="Delete this card spend">✕</button></span></div>`).join('')}</div>` : ''}
    ${csLimitsBox()}
    <details class="goal-more"><summary>Add a card spend</summary>
      <div class="row2"><div><label class="f" for="cs-amt">Amount (₹)</label><input class="inp num" id="cs-amt" inputmode="decimal" value="${esc(f.amt || '')}"></div>
        <div><label class="f" for="cs-card">Card</label><select class="inp" id="cs-card">${cards.map(n => `<option ${f.card === n ? 'selected' : ''}>${esc(n)}</option>`).join('')}</select></div></div>
      <label class="f" for="cs-cat">What for</label><select class="inp" id="cs-cat">${CS_CATS.map(c => `<option ${f.cat === c ? 'selected' : ''}>${c}</option>`).join('')}</select>
      <label class="f" for="cs-note">Note (optional)</label><input class="inp" id="cs-note" value="${esc(f.note || '')}" placeholder="e.g. DMart">
      <button class="primary" id="cs-save">Save card spend</button></details>
    <p class="small muted" style="margin:8px 0 0">Only to see what your card bills are made of – these aren’t added to your spending again (the bill paid from the bank already is).</p></section>`;
}
document.addEventListener('click', async e => {
  const t = e.target; if (!t) return;
  if (t.id === 'cs-save') {
    const v = numOf(document.getElementById('cs-amt').value); if (!(v > 0)) { toast('Type the amount'); return; }
    const now = new Date(), id = now.toISOString().replace(/[-:]/g, '').slice(0, 15) + '-app', entry = { id, date: isoToday(), card: document.getElementById('cs-card').value, category: document.getElementById('cs-cat').value, amount: Math.round(v * 100) / 100, note: document.getElementById('cs-note').value.trim().slice(0, 60) };
    t.disabled = true; t.textContent = 'Saving…';
    try { await GH.putJson(`cardspends/${id}.json`, entry, 'Card spend'); state.csForm = { card: entry.card, cat: entry.category }; toast(`Saved ${inr(v)} on ${entry.card}`); await loadCardSpends(true); render(); }
    catch (err) { toast(err.message || 'Couldn’t reach GitHub'); t.disabled = false; t.textContent = 'Save card spend'; }
  }
  const d = t.closest && t.closest('[data-csdel]');
  if (d) {
    if (!confirmInline(d)) { d.textContent = 'Delete?'; return; }
    const x = (state.cardSpends || []).find(y => y.name === d.dataset.csdel); if (!x) return;
    try { const r = await GH.call('DELETE', 'cardspends/' + x.name, { body: { message: 'Delete card spend', sha: x.sha, branch: state.cfg.branch || 'main' } }); if (!r.ok) throw httpError(r.status);
      const c = LS.get('cardSpends', {}); delete c[x.name]; LS.set('cardSpends', c); state.cardSpends = state.cardSpends.filter(y => y.name !== x.name); toast('Deleted'); render(); }
    catch (err) { toast(err.message || 'Couldn’t reach GitHub'); }
  }
});
{ const oldC = CHARTS.ccards; CHARTS.ccards = () => cardSpendCard() + (oldC ? oldC() : ''); }
render = (orig => function () { const r = orig.apply(this, arguments); if (state.cfg && !state._csDone) { state._csDone = true; setTimeout(() => loadCardSpends(), 3000); } return r; })(render);
SEARCH_WORDS.ccards = (SEARCH_WORDS.ccards || '') + ' card spend spent groceries siri';

/* v157: one tap from Home to the card-spend form (amount box ready to type) */
function openCardSpend() {
  state.tab = 'ccards'; window.scrollTo(0, 0); render();
  setTimeout(() => { const a = document.getElementById('cs-amt'); if (!a) return; const d = a.closest('details'); if (d) d.open = true; a.closest('section').scrollIntoView({ block: 'start' }); a.focus(); }, 60);
}
document.addEventListener('click', e => { if (e.target.closest && e.target.closest('[data-csquick]')) { e.preventDefault(); openCardSpend(); } });

/* v158: card spends – tidy categories, bill check per card, category limits; 2026 in review; 2027 limits from 2026; backup download */
function csNorm(c) { const v = String(c || '').trim(); return CS_CATS.find(x => x.toLowerCase() === v.toLowerCase()) || (v ? v[0].toUpperCase() + v.slice(1) : 'Other'); }
function csAll() { if (!state.cardSpends) cardSpendsIn('0000'); return (state.cardSpends || []).map(x => ({ ...x, category: csNorm(x.category), card: cardKey(x.card) })); }
cardSpendsIn = (orig => ym => orig(ym).map(x => ({ ...x, category: csNorm(x.category) })))(cardSpendsIn);
const ymdL = d => `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
function cardCycle(c) {                       // the statement period the card's current bill covers
  const due = /^\d{4}-\d{2}-\d{2}$/.test(c.dueDate || '') ? new Date(c.dueDate + 'T00:00:00') : null, S = Number(c.stmt) || 0; if (!due || !S) return null;
  const dd = Number(c.dueDay) || due.getDate(); let st = new Date(due.getFullYear(), due.getMonth(), S); if (S >= dd) st = new Date(due.getFullYear(), due.getMonth() - 1, S);
  const from = new Date(st.getFullYear(), st.getMonth() - 1, S + 1); return { from: ymdL(from), to: ymdL(st), stmt: st };
}
function billCheckLine(c) {
  const cy = cardCycle(c), bill = Number(c.outstanding) || 0; if (!cy || !(bill > 0)) return '';
  const logged = csAll().filter(x => x.card === c.name && x.date >= cy.from && x.date <= cy.to).reduce((a, x) => a + Number(x.amount), 0), gap = bill - logged, future = cy.stmt > new Date();
  const msg = !logged ? 'nothing logged for this bill yet' : Math.abs(gap) < 1 ? 'all of it logged ✓' : gap > 0 ? `<b class="bad">${inr(gap)} not logged</b>` : `logged ${inr(-gap)} more than the bill`;
  return `<p class="small muted" style="margin:4px 0 0">${future ? 'Bill so far' : 'Bill'} ${inr(bill)} (${esc(fDay(pDate(cy.from)).replace(/ \d{4}$/, ''))} – ${esc(fDay(cy.stmt).replace(/ \d{4}$/, ''))}) · logged ${inr(logged)} · ${msg}</p>`;
}
function csLimitsBox() {
  const L = (state.docs.profile || {}).csLimits || {}, ym = ymKey(new Date()), by = {}; cardSpendsIn(ym).forEach(x => { by[x.category] = (by[x.category] || 0) + Number(x.amount); });
  const set = Object.entries(L).filter(([, v]) => Number(v) > 0);
  return `<div style="margin-top:10px">${set.length ? set.map(([c, l]) => { const v = by[c] || 0, r = v / l;
      return `<div class="brow"><div class="row"><span>${esc(c)}</span><span class="num small"><b>${inr(v)}</b> of ${inr(l)}${r >= 1 ? ' <span class="bad">over</span>' : r >= 0.8 ? ' <span class="warn">80%+</span>' : ''}</span></div><div class="meter thin ${r > 1 ? 'over' : ''}"><i style="width:${Math.min(100, r * 100).toFixed(1)}%"></i></div></div>`; }).join('') : ''}
    <details class="goal-more"><summary>${set.length ? 'Change category limits' : 'Set limits per category'}</summary>
      <p class="small muted" style="margin:4px 0 8px">A month’s limit for card spends in each category. You get an alert at 80% and when it’s crossed. Leave 0 for no limit.</p>
      ${CS_CATS.map(c => `<div class="pe-row"><label for="csl-${esc(c)}">${esc(c)}</label><input class="inp num csl" data-cat="${esc(c)}" id="csl-${esc(c)}" inputmode="numeric" value="${Number(L[c]) || 0}"></div>`).join('')}
      <button class="primary" id="csl-save">Save limits</button></details></div>`;
}
document.addEventListener('click', async e => {
  const t = e.target; if (!t || t.id !== 'csl-save') return;
  const L = {}; document.querySelectorAll('.csl').forEach(i => { const v = Math.round(numOf(i.value) || 0); if (v > 0) L[i.dataset.cat] = v; });
  const old = state.docs.profile; state.docs.profile = { ...(old || {}), csLimits: L }; t.disabled = true;
  try { await saveDoc('profile', 'Card category limits'); toast('Limits saved'); } catch (err) { state.docs.profile = old; toast(err.message || 'Couldn’t reach GitHub'); } render();
});
// after saving a card spend: warn right away if that category is near or over its limit
document.addEventListener('click', e => { if (!e.target || e.target.id !== 'cs-save') return; const cat = (document.getElementById('cs-cat') || {}).value, amt = numOf((document.getElementById('cs-amt') || {}).value) || 0;
  setTimeout(() => { const l = Number(((state.docs.profile || {}).csLimits || {})[cat]) || 0; if (!l) return; const v = cardSpendsIn(ymKey(new Date())).filter(x => x.category === cat).reduce((a, x) => a + Number(x.amount), 0);
    if (v >= l) toast(`${cat} on cards: ${inr(v)} – over your ${inr(l)} limit`); else if (v >= 0.8 * l) toast(`${cat} on cards: ${inr(v)} of ${inr(l)}`); }, 2500); }, true);

/* 2026 in review – the calendar year */
function calYearData(y) {
  const k = t => String(t.Date).slice(0, 7), a = t => spendAmt(t), tx = allTx().filter(t => k(t).startsWith(String(y)));
  const exp = tx.filter(t => t.Type === 'Expenses'), sum = l => l.reduce((x, t) => x + a(t), 0);
  const salary = sum(tx.filter(t => t.Type === 'Income' && /Employment|Salary/i.test(t.Category || ''))), spent = sum(exp);
  const saved = sum(tx.filter(t => t.Type === 'Savings' && /Investments/i.test(t.Category || ''))) + sum(exp.filter(t => /LIC OF INDIA|NACH\/LIC/i.test(t.Details || '')));
  const byM = {}; exp.forEach(t => { byM[k(t)] = (byM[k(t)] || 0) + a(t); }); const months = Object.entries(byM).sort((p, q) => p[1] - q[1]);
  const cats = {}; exp.forEach(t => { cats[t.Category || 'Other'] = (cats[t.Category || 'Other'] || 0) + a(t); });
  const nw = ((state.history && state.history.nw) || []).filter(p => p && p.d).sort((p, q) => String(p.d).localeCompare(String(q.d)));
  const nwS = nw.filter(p => p.d < `${y}-01-01`).pop() || nw.find(p => String(p.d).startsWith(String(y))), nwE = nw.filter(p => p.d <= `${y}-12-31`).pop();
  const cs = csAll().filter(x => String(x.date).startsWith(String(y))), csBy = {}; cs.forEach(x => { csBy[x.category] = (csBy[x.category] || 0) + Number(x.amount); });
  const lastM = tx.reduce((m, t) => k(t) > m ? k(t) : m, '');
  return { y, salary, spent, saved, months, cats: Object.entries(cats).sort((p, q) => q[1] - p[1]).slice(0, 5), nwS, nwE, cs: cs.reduce((x, e) => x + Number(e.amount), 0), csTop: Object.entries(csBy).sort((p, q) => q[1] - p[1]).slice(0, 3), lastM, n: tx.length };
}
function viewYearReview() {
  const y = state.ryYear || 2026, w = calYearData(y), mName = k => k ? `${MONF[Number(k.slice(5)) - 1]}` : '–', nwD = w.nwS && w.nwE ? w.nwE.v - w.nwS.v : null;
  if (!w.n) return '<div class="empty">No transactions for this year yet.</div>';
  return `<section class="hero"><p class="hero-k" style="margin-top:0">Your ${y} in money</p><h2 class="hero-v num">${inr(w.saved)}</h2><p class="hero-s" style="margin:-6px 0 0">saved & invested${w.salary ? ` · ${Math.round(w.saved / w.salary * 100)}% of salary` : ''}</p></section>
    ${w.lastM && w.lastM < `${y}-12` ? `<div class="home-alert info">Bank data so far runs to ${mName(w.lastM)} ${y}. ${MONF[11]} fills in once Excel sends it (open the workbook and run AppLinkNow).</div>` : ''}
    <section class="sec box">
      <div class="kv"><span>💼 Salary</span><b class="num">${inr(w.salary)}</b></div>
      <div class="kv"><span>💸 Spent</span><b class="num">${inr(w.spent)}</b></div>
      <div class="kv"><span>📈 Saved & invested <span class="small muted">(incl. LIC)</span></span><b class="num good">${inr(w.saved)}</b></div>
      ${nwD != null ? `<div class="kv"><span>🏦 Net worth<br><span class="small muted num">${inr(w.nwS.v)} → ${inr(w.nwE.v)}</span></span><b class="num ${nwD >= 0 ? 'good' : 'bad'}">${nwD >= 0 ? '+' : '−'}${inr(Math.abs(nwD))}</b></div>` : ''}
      <div class="kv"><span>😌 Lightest month</span><span class="num">${mName(w.months[0] && w.months[0][0])} · ${inr(w.months[0] && w.months[0][1])}</span></div>
      <div class="kv"><span>🔥 Heaviest month</span><span class="num">${mName(w.months.length && w.months[w.months.length - 1][0])} · ${inr(w.months.length && w.months[w.months.length - 1][1])}</span></div>
      <div class="kv"><span>📅 Average month</span><span class="num">${inr(w.months.length ? w.spent / w.months.length : 0)}</span></div></section>
    <section class="sec box"><div class="sec-h"><h3>Where it went</h3></div>${w.cats.map(([c, v]) => `<div class="kv"><span>${esc(c)}</span><b class="num">${inr(v)}</b></div>`).join('')}</section>
    ${w.cs ? `<section class="sec box"><div class="sec-h"><h3>On cards (logged)</h3><b class="num">${inr(w.cs)}</b></div>${w.csTop.map(([c, v]) => `<div class="kv"><span>${esc(c)}</span><span class="num">${inr(v)}</span></div>`).join('')}</section>` : ''}
    <section class="sec box"><div class="sec-h"><h3>For ${y + 1}</h3></div>
      <p class="small" style="margin:0 0 8px">Start next year’s monthly limits from what ${y} really cost, then adjust.</p>
      <button class="primary" data-gotab="budget" data-ry-plan="1">Set ${y + 1} limits from ${y}</button></section>`;
}
TITLES.yr2026 = '2026 in review'; NAV_OF.yr2026 = 'home';
viewWrapped = (orig => function () { return `<div class="pill-row noprint"><button class="pill dark" data-gotab="yr2026">2026 in review (Jan–Dec)</button></div>` + orig(); })(viewWrapped);

/* 2027 limits from 2026 averages (in the plan editor) */
function avgByCat(y) {
  const tx = allTx().filter(t => t.Type === 'Expenses' && String(t.Date).startsWith(String(y))), months = new Set(tx.map(t => String(t.Date).slice(0, 7))).size || 1, by = {};
  tx.forEach(t => { by[t.Category || 'Other'] = (by[t.Category || 'Other'] || 0) + spendAmt(t); });
  return Object.fromEntries(Object.entries(by).map(([c, v]) => [c, Math.round(v / months / 100) * 100]));
}
viewPlanEdit = (orig => function () {
  const h = orig(); return h.replace('<button class="secondary" id="pe-reset">', `<button class="secondary" id="pe-avg">Use 2026 monthly averages</button><button class="secondary" id="pe-reset">`);
})(viewPlanEdit);
document.addEventListener('click', e => {
  if (e.target && e.target.closest && e.target.closest('[data-ry-plan]')) { setTimeout(() => { const p = activePlan(); state.planEdit = { savings: p.savings || 0, limits: { ...p.limits } }; state.budgetMode = 'plan'; render(); window.scrollTo(0, 0); }, 50); }
  if (!e.target || e.target.id !== 'pe-avg' || !state.planEdit) return;
  const avg = avgByCat(2026), ed = state.planEdit, cats = budgetCats(), avail = netPay() - (Number(ed.savings) || 0);
  cats.forEach(c => { if (avg[c] != null && !FIXED.has(c)) ed.limits[c] = avg[c]; });
  let tot = planTotal(ed); if (tot > avail && avail > 0) { const flex = cats.filter(c => !FIXED.has(c)), fx = tot - flex.reduce((a, c) => a + (Number(ed.limits[c]) || 0), 0), f = Math.max(0, (avail - fx)) / Math.max(1, tot - fx); flex.forEach(c => { ed.limits[c] = Math.floor((Number(ed.limits[c]) || 0) * f / 100) * 100; }); }
  render(); window.scrollTo(0, 0); toast(tot > avail ? 'Filled from 2026 – scaled down to fit your net pay' : 'Filled from your 2026 monthly averages – adjust, then Save plan');
});

/* Backup download: every app list, card spends and settings in one file, to this phone */
async function backupDownload(btn) {
  btn.disabled = true; btn.textContent = 'Collecting…';
  try {
    const out = { app: 'MyMoney', made: new Date().toISOString(), files: {} };
    for (const dir of ['app', 'settings', 'cardspends', 'trades', 'inbox']) {
      const r = await GH.call('GET', dir); if (r.status === 404) continue; if (!r.ok) throw httpError(r.status);
      const list = (await r.json()).filter(f => f.type === 'file' && /\.json$/.test(f.name));
      for (const f of list) { try { out.files[`${dir}/${f.name}`] = await GH.getEntry(`${dir}/${f.name}`); } catch (err) { /* skip */ } }
    }
    for (const f of ['plan.json', 'history.json']) { try { out.files[f] = await GH.getEntry(f); } catch (err) { /* none */ } }
    const blob = new Blob([JSON.stringify(out, null, 1)], { type: 'application/json' }), a = document.createElement('a');
    a.href = URL.createObjectURL(blob); a.download = `MyMoney-backup-${isoToday()}.json`; document.body.appendChild(a); a.click(); setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 4000);
    toast(`Backup ready – ${Object.keys(out.files).length} files`);
  } catch (err) { toast(err.message || 'Couldn’t reach GitHub'); }
  btn.disabled = false; btn.textContent = 'Download a copy to this phone';
}
viewRestore = (orig => function () { return orig().replace('</button></section>', `</button><button class="secondary" id="bk-dl" style="margin-top:8px">Download a copy to this phone</button><p class="small muted" style="margin:6px 0 0">One file with all your lists, cards, card spends, trades and settings – keep it in Files or iCloud.</p></section>`); })(viewRestore);
document.addEventListener('click', e => { if (e.target && e.target.id === 'bk-dl') backupDownload(e.target); });
{ const m0 = viewMore; viewMore = function () { return m0().replace("<a class=\"navrow\" href=\"receipts.html\">", `<button class="navrow" data-gotab="restore"><span aria-hidden="true">💾</span><span class="nt">Backups<br><span class="small muted">back up, restore, download a copy</span></span><span class="chev">›</span></button><button class="navrow" data-gotab="yr2026"><span aria-hidden="true">🎁</span><span class="nt">2026 in review<br><span class="small muted">your year in money</span></span><span class="chev">›</span></button><a class="navrow" href="receipts.html">`); }; }
homeAlerts2 = (orig => function () { const l = orig(), d = new Date(); if ((d.getMonth() === 11 && d.getDate() >= 20) || (d.getMonth() === 0 && d.getFullYear() === 2027)) l.push(['info', `🎁 <button class="linkbtn" data-gotab="yr2026">Your 2026 in money is ready ›</button>`]); return l; })(homeAlerts2);

/* v159: card spends – best card tip, one-tap repeats, edit, 6-month chart; payday checklist; goal milestones; cash quick add; returns vs index; SIP calendar */
const CARD_RULES = [   // which card pays back most for each kind of spend (from your cards' terms)
  { cats: ['Groceries', 'Food Online', 'Eating out'], card: 'HSBC LIVE', pct: 10, capSpend: 12000, why: '10% back (up to ₹1,200 a month)' },
  { cats: ['Amazon'], card: 'ICICI AMAZON', pct: 5, why: '5% back on Amazon with Prime' },
  { cats: ['Fuel'], card: 'ICICI CORAL', pct: 1, why: 'HPCL pumps only – 1% fuel surcharge waived on ₹400–4,000 a fill' },
  { cats: ['Shopping', 'Travel', 'Medical', 'Bills', 'Subscriptions', 'Other'], card: 'ICICI AMAZON', pct: 1, why: '1% back' },
];
function bestCard(cat) {
  const r = CARD_RULES.find(x => x.cats.includes(cat)); if (!r) return null;
  const ym = ymKey(new Date()), used = cardSpendsIn(ym).filter(x => cardKey(x.card) === r.card && r.cats.includes(x.category)).reduce((a, x) => a + Number(x.amount), 0);
  if (r.capSpend && used >= r.capSpend && r.card === 'HSBC LIVE') return { card: 'ICICI AMAZON', line: `HSBC cashback used up this month (₹${Math.round(used).toLocaleString('en-IN')} spent) – use ICICI AMAZON (1% back)` };
  return { card: r.card, line: `Best: ${r.card} – ${r.why}${r.capSpend ? ` · ${inr(Math.max(0, r.capSpend - used))} left this month` : ''}` };
}
function csRepeats() {
  const seen = new Set(), out = [];
  csAll().sort((a, b) => String(b.date).localeCompare(String(a.date))).forEach(x => { const k = `${x.card}|${x.category}|${String(x.note || '').toLowerCase()}`; if (!x.auto && !seen.has(k) && out.length < 4) { seen.add(k); out.push(x); } });
  return out;
}
function csChart() {
  const now = new Date(), ms = []; for (let i = 5; i >= 0; i--) { const d = new Date(now.getFullYear(), now.getMonth() - i, 1); ms.push(ymKey(d)); }
  const all = csAll(), tot = ms.map(m => all.filter(x => String(x.date).startsWith(m)).reduce((a, x) => a + Number(x.amount), 0)), mx = Math.max(1, ...tot);
  if (!tot.some(v => v > 0)) return '';
  return `<div style="margin-top:12px"><p class="small muted" style="margin:0 0 6px">Last 6 months on cards (logged)</p><div style="display:flex;gap:6px;align-items:flex-end;height:96px">${ms.map((m, i) => `<div style="flex:1;display:flex;flex-direction:column;align-items:center;justify-content:flex-end;height:100%"><span class="num" style="font-size:10px;opacity:.8">${tot[i] ? (tot[i] >= 1e5 ? (tot[i] / 1e5).toFixed(1) + 'L' : (tot[i] / 1e3).toFixed(1) + 'k') : ''}</span><i style="display:block;width:100%;border-radius:6px 6px 2px 2px;background:var(--accent,#7fb3ff);opacity:${i === 5 ? 1 : .55};height:${Math.max(2, tot[i] / mx * 70)}px"></i><span style="font-size:11px;margin-top:3px">${MON[Number(m.slice(5)) - 1]}</span></div>`).join('')}</div></div>`;
}
{ const old = cardSpendCard; cardSpendCard = function () {
  let h = old(); const f = state.csForm || {}, rp = csRepeats();
  // edit buttons next to the delete ✕
  h = h.replace(/<button class="linkbtn" data-csdel="([^"]+)" aria-label="Delete this card spend">✕<\/button>/g, (m0, nm) => `<button class="linkbtn" data-csedit="${nm}" aria-label="Edit this card spend">✎</button> ${m0}`);
  const rep = rp.length ? `<div class="chips" style="padding:0 0 8px">${rp.map((x, i) => `<button class="chip" data-csrep="${i}">${esc((x.note || x.category).slice(0, 18))} · ${esc(x.card.split(' ').pop())}</button>`).join('')}</div>` : '';
  h = h.replace('<details class="goal-more"><summary>Add a card spend</summary>', `<details class="goal-more" ${state.csEdit ? 'open' : ''}><summary>${state.csEdit ? 'Edit card spend' : 'Add a card spend'}</summary>${state.csEdit ? '' : rep}`);
  h = h.replace('<label class="f" for="cs-cat">What for</label>', '<label class="f" for="cs-cat">What for</label><p class="small good" id="cs-best" style="margin:0 0 4px"></p>');
  if (state.csEdit) h = h.replace('>Save card spend</button>', '>Save changes</button><button class="secondary" id="cs-cancel">Cancel</button>');
  const ch = csChart(); if (ch) h = h.replace('<details class="goal-more"', ch + '<details class="goal-more"');
  return h; }; }
function csFill(x, editing) {
  state.csEdit = editing ? x : null; state.csForm = { amt: editing ? x.amount : '', card: x.card, cat: x.category, note: x.note || '' }; render();
  setTimeout(() => { const a = document.getElementById('cs-amt'); if (!a) return; a.closest('details').open = true; if (state.csForm.note != null) document.getElementById('cs-note').value = state.csForm.note; a.scrollIntoView({ block: 'center' }); a.focus(); csBestShow(false); }, 60);
}
function csBestShow(pick) {
  const sel = document.getElementById('cs-cat'), out = document.getElementById('cs-best'); if (!sel || !out) return; const b = bestCard(sel.value); out.textContent = b ? b.line : '';
  if (pick && b) { const cs = document.getElementById('cs-card'); if (cs && [...cs.options].some(o => o.value === b.card)) cs.value = b.card; }
}
document.addEventListener('change', e => { if (e.target && e.target.id === 'cs-cat') csBestShow(true); });
document.addEventListener('toggle', e => { if (e.target && e.target.querySelector && e.target.querySelector('#cs-cat') && e.target.open) csBestShow(!state.csEdit); }, true);
document.addEventListener('click', async e => {
  const t = e.target; if (!t || !t.closest) return;
  const r = t.closest('[data-csrep]'); if (r) { csFill(csRepeats()[Number(r.dataset.csrep)], false); return; }
  const ed = t.closest('[data-csedit]'); if (ed) { const x = csAll().find(y => y.name === ed.dataset.csedit); if (x) csFill(x, true); return; }
  if (t.id === 'cs-cancel') { state.csEdit = null; state.csForm = {}; render(); return; }
  if (t.id === 'cs-save' && state.csEdit) {
    e.stopImmediatePropagation(); const v = numOf(document.getElementById('cs-amt').value); if (!(v > 0)) { toast('Type the amount'); return; }
    const x = state.csEdit, entry = { id: x.id || x.name.replace(/\.json$/, ''), date: x.date, card: document.getElementById('cs-card').value, category: document.getElementById('cs-cat').value, amount: Math.round(v * 100) / 100, note: document.getElementById('cs-note').value.trim().slice(0, 60) };
    t.disabled = true; t.textContent = 'Saving…';
    try { await GH.putJson('cardspends/' + x.name, entry, 'Card spend changed'); const c = LS.get('cardSpends', {}); c[x.name] = { sha: 'edited-' + Date.now(), e: entry }; LS.set('cardSpends', c); state.cardSpends = Object.entries(c).map(([name, v]) => ({ name, sha: v.sha, ...v.e })).filter(y => Number(y.amount) > 0); state.csEdit = null; state.csForm = {}; toast('Changed'); render(); setTimeout(() => loadCardSpends(true), 4000); }
    catch (err) { toast(err.message || 'Couldn’t reach GitHub'); t.disabled = false; t.textContent = 'Save changes'; }
  }
}, true);

/* Cash quick add from Home: the normal Add screen, set to a cash expense */
document.addEventListener('click', e => { const b = e.target.closest && e.target.closest('[data-cashquick]'); if (!b) return; e.preventDefault(); state.add = { ...newAdd(), paidWith: 'Cash', type: 'Expenses' }; state.tab = 'add'; window.scrollTo(0, 0); render(); setTimeout(() => { const a = document.querySelector('#view input[inputmode="decimal"], #view input[inputmode="numeric"]'); if (a) a.focus(); }, 80); });

/* Payday checklist: everything that goes out this month, to tick off (ticks stay on this phone) */
function paydayList() { const d = new Date(); try { return payEvents(d.getFullYear(), d.getMonth()).filter(x => x.amt > 0).sort((a, b) => a.d - b.d); } catch (e) { return []; } }
function viewPayday() {
  const d = new Date(), ym = ymKey(d), ticks = LS.get('payTicks', {})[ym] || {}, L = paydayList(), key = x => `${x.d}|${x.name}`;
  const left = L.filter(x => !ticks[key(x)]), tot = L.reduce((a, x) => a + x.amt, 0), done = L.filter(x => ticks[key(x)]).reduce((a, x) => a + x.amt, 0);
  return `<section class="hero"><p class="hero-k" style="margin-top:0">Payday checklist · ${MONF[d.getMonth()]}</p><h2 class="hero-v num">${left.length ? `${left.length} to do` : 'All done ✓'}</h2><p class="hero-s" style="margin:-6px 0 0">${inr(done)} of ${inr(tot)} paid or set aside</p>
      <div class="meter" style="margin-top:14px"><i style="width:${tot ? Math.min(100, done / tot * 100).toFixed(1) : 0}%"></i></div></section>
    <section class="sec box">${L.map(x => `<label class="tick" style="display:flex;align-items:center;gap:10px;padding:10px 0;border-bottom:1px solid var(--line,rgba(255,255,255,.08))"><input type="checkbox" data-payt="${esc(key(x))}" ${ticks[key(x)] ? 'checked' : ''}><span style="flex:1">${esc(x.name)}<br><span class="small muted">${x.d} ${MON[d.getMonth()]}${x.kind === 'save' ? ' · saving' : ''}</span></span><b class="num ${ticks[key(x)] ? 'muted' : ''}">${inr(x.amt)}</b></label>`).join('') || '<p class="small muted">Nothing set up for this month.</p>'}</section>
    <p class="note">Ticks are just for you, on this phone. SIPs, bills and card payments themselves still show up from your bank statements.</p>`;
}
document.addEventListener('change', e => { const t = e.target; if (!t || !t.dataset || t.dataset.payt == null) return; const ym = ymKey(new Date()), all = LS.get('payTicks', {}), m = all[ym] || {}; if (t.checked) m[t.dataset.payt] = 1; else delete m[t.dataset.payt]; LS.set('payTicks', { [ym]: m }); render(); });
TITLES.payday = 'Payday checklist'; NAV_OF.payday = 'money';

/* Goal milestones: a note on Home when a goal passes 25 / 50 / 75 / 100% (remembered on this phone) */
function goalMilestones() {
  const seen = LS.get('goalMs', null), first = seen == null, cur = {}, out = [];
  (state.docs.goals || []).filter(g => Number(g.target) > 0).forEach(g => { let p = 0; try { p = goalCalc(g).pct || 0; } catch (e) {} const ms = [100, 75, 50, 25].find(v => p * 100 >= v) || 0; cur[g.id || g.name] = ms;
    const was = (seen || {})[g.id || g.name] || 0; if (!first && ms > was) out.push([String(g.name).split(/[(–]/)[0].trim(), ms]); });
  if (first || out.length) LS.set('goalMs', { ...(seen || {}), ...cur });
  if (out.length) LS.set('goalMsNew', out.concat(LS.get('goalMsNew', [])).slice(0, 4));
  return LS.get('goalMsNew', []);
}
document.addEventListener('click', e => { if (e.target && e.target.closest && e.target.closest('[data-msok]')) { LS.set('goalMsNew', []); render(); } });
homeAlerts2 = (orig => function () { const l = orig();
  try { goalMilestones().forEach(([nm, ms]) => l.unshift(['good', `🎉 <b>${esc(nm)}</b> goal passed <b>${ms}%</b>${ms === 100 ? ' – reached!' : ''} <button class="linkbtn" data-msok>OK</button>`])); } catch (e) {}
  const d = new Date(), ym = ymKey(d), L = paydayList(), ticks = LS.get('payTicks', {})[ym] || {}, left = L.filter(x => !ticks[`${x.d}|${x.name}`]).length;
  if (d.getDate() <= 10 && left) l.push(['info', `✅ Payday checklist: ${left} of ${L.length} left this month <button class="linkbtn" data-gotab="payday">Open ›</button>`]);
  return l; })(homeAlerts2);

/* Returns per fund vs index: Invest → Returns (the fund review, always available) */
SUBNAV.invest = SUBNAV.invest.slice(0, 2).concat([['fundrev', 'Returns']], SUBNAV.invest.slice(2));
TITLES.fundrev = 'Returns vs index'; NAV_OF.fundrev = 'invest';
viewFundRev = (orig => function () {
  const fr = LS.get('fundRev', null); let top = '';
  if (fr && fr.out && fr.out.length) {
    const pc = x => x == null ? '–' : (x * 100).toFixed(1) + '%';
    top = `<section class="sec box"><div class="sec-h"><h3>Your funds at a glance</h3><span class="small muted">a year, 3y</span></div>
      <div class="kv small muted"><span>Fund</span><span>Your XIRR · fund vs index</span></div>
      ${fr.out.map(f => { const h = invHoldings().find(x => x.name === f.name), st = h ? holdingStats(h) : null, i = f.r[1] != null ? 1 : 0, gap = f.r[i] != null && f.b[i] != null ? f.r[i] - f.b[i] : null;
        return `<div class="kv"><span>${esc(String(f.name).replace(/ Fund.*| Direct.*| Growth.*/i, ''))}</span><span class="num small"><b>${st && st.xirr != null ? pc(st.xirr) : '–'}</b> · ${pc(f.r[i])} vs ${pc(f.b[i])} <span class="${gap == null ? '' : gap >= 0 ? 'good' : 'bad'}">${gap == null ? '' : (gap >= 0 ? '▲' : '▼')}</span></span></div>`; }).join('')}
      <p class="small muted" style="margin:6px 0 0">XIRR = what your own SIPs earned a year. ▲ fund beat its index over ${'3 years (or 1 year if newer)'}.</p></section>`;
  }
  return top + orig();
})(viewFundRev);

/* SIP calendar: this month's SIP / PPF / LIC debits by date (SIPs tab) */
function sipCalendar() {
  const d = new Date(), ym = ymKey(d), today = d.getDate(), by = {};
  for (const x of state.docs.sips || []) { const day = Number(x.day) || 0; if (!day) continue; (by[day] = by[day] || []).push([x.name.replace(/ Fund.*| Direct.*/i, ''), sipAmtAt(x, ym), x.account || '']); }
  const days = Object.keys(by).map(Number).sort((a, b) => a - b); if (!days.length) return '';
  const nx = new Date(d.getFullYear(), d.getMonth() + 1, 1), ymN = ymKey(nx);
  return `<section class="sec box"><div class="sec-h"><h3>SIP calendar · ${MON[d.getMonth()]}</h3><span class="small num">${inr(days.reduce((a, k) => a + by[k].reduce((b, y) => b + y[1], 0), 0))}</span></div>
    ${days.map(k => `<div style="display:flex;gap:12px;padding:8px 0;border-bottom:1px solid var(--line,rgba(255,255,255,.08))"><div style="min-width:44px;text-align:center"><b class="num" style="font-size:20px">${k}</b><br><span class="small ${k < today ? 'muted' : k === today ? 'warn' : ''}">${k < today ? 'done' : k === today ? 'today' : MON[d.getMonth()]}</span></div>
      <div style="flex:1">${by[k].map(([nm, a, acc]) => `<div class="kv" style="padding:2px 0;border:0"><span>${esc(nm)}${acc ? ` <span class="small muted">· ${esc(acc)}</span>` : ''}</span><span class="num">${inr(a)}</span></div>`).join('')}</div></div>`).join('')}
    ${(() => { const ch = (state.docs.sips || []).filter(x => sipAmtAt(x, ymN) !== sipAmtAt(x, ym)); return ch.length ? `<p class="small" style="margin:8px 0 0">From ${MON[nx.getMonth()]}: ${ch.map(x => `${esc(x.name.replace(/ Fund.*| Direct.*/i, ''))} ${inr(sipAmtAt(x, ym))} → <b>${inr(sipAmtAt(x, ymN))}</b>`).join(', ')}</p>` : ''; })()}</section>`;
}
viewSips = (orig => function () { return sipCalendar() + orig(); })(viewSips);

/* v160: Home layout, spend streak, bill price watch, net-worth milestones, monthly statement */
const HOME_PARTS = [['pills', 'Quick buttons (＋ Card spend, ＋ Cash…)'], ['streak', 'Spend streak'], ['coming', 'Coming up'], ['alerts', 'Alerts & reminders'], ['goals', 'Goal rings'], ['worth', 'Net worth'], ['today', 'Stocks & funds today']];
function homeLayout() { const d = HOME_PARTS.map(([k]) => ({ k, on: k !== 'goals' })), L = LS.get('homeLayout', null); if (!Array.isArray(L)) return d; const out = L.filter(x => HOME_PARTS.some(([k]) => k === x.k)); HOME_PARTS.forEach(([k]) => { if (!out.some(x => x.k === k)) out.push({ k, on: false }); }); return out; }
viewHomeSimple = (orig => function () {
  const h = orig(), i0 = h.indexOf('<!--hp:'), head = h.slice(0, i0), parts = {}; let end = '';
  h.slice(i0).split(/<!--hp:(\w+)-->/).forEach((v, i, arr) => { if (i % 2 === 1) { if (v === 'end') end = arr[i + 1]; else parts[v] = arr[i + 1]; } });
  parts.streak = spendStreakCard(); try { parts.salary = salaryMeterCard(); } catch (e) { parts.salary = ''; } parts.goals = (() => { try { return goalRings(); } catch (e) { return ''; } })();
  return head + homeLayout().filter(x => x.on).map(x => parts[x.k] || '').join('') + `<p style="text-align:center;margin:10px 0 0"><button class="linkbtn small" data-gotab="homelayout">Change Home layout</button></p>` + end;
})(viewHomeSimple);
function viewHomeLayout() {
  const L = homeLayout(), name = k => (HOME_PARTS.find(p => p[0] === k) || [k, k])[1];
  return `<section class="sec box"><div class="sec-h"><h3>What shows on Home</h3></div><p class="small muted" style="margin:-4px 0 10px">“Safe to spend today” always stays on top. Turn boxes on or off and move them up or down.</p>
    ${L.map((x, i) => `<div class="kv" style="align-items:center"><label style="display:flex;gap:10px;align-items:center;flex:1"><input type="checkbox" data-hl-on="${i}" ${x.on ? 'checked' : ''}><span>${esc(name(x.k))}</span></label>
      <span><button class="linkbtn" data-hl-up="${i}" ${i ? '' : 'disabled'} aria-label="Move ${esc(name(x.k))} up">▲</button> <button class="linkbtn" data-hl-dn="${i}" ${i < L.length - 1 ? '' : 'disabled'} aria-label="Move ${esc(name(x.k))} down">▼</button></span></div>`).join('')}
    <button class="secondary" id="hl-reset" style="margin-top:10px">Back to the standard layout</button></section><p class="note">Saved on this phone.</p>`;
}
document.addEventListener('click', e => { const t = e.target; if (!t || !t.closest) return; const L = homeLayout(); let ch = false;
  const u = t.closest('[data-hl-up]'), d = t.closest('[data-hl-dn]');
  if (u) { const i = Number(u.dataset.hlUp); [L[i - 1], L[i]] = [L[i], L[i - 1]]; ch = true; }
  if (d) { const i = Number(d.dataset.hlDn); [L[i + 1], L[i]] = [L[i], L[i + 1]]; ch = true; }
  if (t.id === 'hl-reset') { LS.set('homeLayout', null); render(); return; }
  if (ch) { LS.set('homeLayout', L); render(); } });
document.addEventListener('change', e => { const t = e.target; if (!t || !t.dataset || t.dataset.hlOn == null) return; const L = homeLayout(); L[Number(t.dataset.hlOn)].on = t.checked; LS.set('homeLayout', L); });
TITLES.homelayout = 'Home layout'; NAV_OF.homelayout = 'home';

/* Spend streak: days in a row your everyday spending stayed under its daily share */
const STREAK_SKIP = /Housing|Loans|EMI|Credit Card Bills|Insurance|Investments|Family & Transfers|Donation/i;
function spendStreak() {
  if (!state.data) return null; const plan = activePlan(), lims = plan.limits || {}, total = spendLimit(netPay(), plan);
  const fixed = Object.entries(lims).filter(([c]) => STREAK_SKIP.test(c) && !/Credit Card Bills/i.test(c)).reduce((a, [, v]) => a + (Number(v) || 0), 0);
  const daily = (total - fixed) / 30; if (!(daily > 0)) return null;
  const by = {}; let last = '';
  for (const t of allTx()) { if (t.Type !== 'Expenses') continue; const d = String(t.Date).slice(0, 10); if (d > last) last = d; if (STREAK_SKIP.test(t.Category || '')) continue; by[d] = (by[d] || 0) + spendAmt(t); }
  for (const x of csAll()) { const d = String(x.date).slice(0, 10); if (d > last) last = d; by[d] = (by[d] || 0) + Number(x.amount); }   // card purchases count on the day you made them
  if (!last) return null; if (last > isoToday()) last = isoToday();
  let k = 0, best = 0, run = 0; const end = new Date(last + 'T00:00:00');
  for (let i = 0; i < 120; i++) { const key = ymdL(new Date(end.getFullYear(), end.getMonth(), end.getDate() - i)); if ((by[key] || 0) <= daily) k++; else break; }
  for (let i = 119; i >= 0; i--) { const key = ymdL(new Date(end.getFullYear(), end.getMonth(), end.getDate() - i)); run = (by[key] || 0) <= daily ? run + 1 : 0; best = Math.max(best, run); }
  return { days: k, best, daily, upto: last };
}
function spendStreakCard() {
  const s = spendStreak(); if (!s) return '';
  const flame = s.days >= 7 ? '🔥' : s.days >= 3 ? '✨' : '🌱';
  return `<button class="strip" data-gotab="spends"><span class="strip-i">${flame}</span><span class="strip-t"><span>Spend streak<br><span class="small muted">days under ${inr(Math.round(s.daily / 10) * 10)} a day · best ${s.best}${s.upto < isoToday() ? ` · to ${esc(fDay(pDate(s.upto)).replace(/ \d{4}$/, ''))}` : ''}</span></span><b class="num">${s.days} day${s.days === 1 ? '' : 's'}</b></span><span class="chev">›</span></button>`;
}

/* Bill price watch: a repeating payment that now costs more than before */
function billPriceUps() {
  const key = t => String(t.Details || '').toLowerCase().replace(/app#\S+/g, '').replace(/[^a-z ]+/g, ' ').replace(/\s+/g, ' ').trim().split(' ').filter(w => w.length > 2).slice(0, 3).join(' ');
  const g = {}, since = ymKey(new Date(new Date().getFullYear(), new Date().getMonth() - 7, 1));
  for (const t of allTx()) { if (t.Type !== 'Expenses' || /Credit Card Bills|Investments|Family|Friends|Cash|UPI/i.test(t.Category || '')) continue; const m = String(t.Date).slice(0, 7); if (m < since) continue; const k = key(t); if (!k) continue; (g[k] = g[k] || []).push({ m, d: String(t.Date).slice(0, 10), a: spendAmt(t), c: t.Category, name: String(t.Details || '').replace(/app#\S+/, '').trim() }); }
  const out = [], dis = LS.get('billUpSeen', {});
  for (const [k, l] of Object.entries(g)) {
    const months = [...new Set(l.map(x => x.m))]; if (months.length < 3) continue;
    const per = months.sort().map(m => l.filter(x => x.m === m).sort((p, q) => q.d.localeCompare(p.d))[0]); if (per.some(x => l.filter(y => y.m === x.m).length > 2)) continue;
    const last = per[per.length - 1], prev = per[per.length - 2], med = per.slice(0, -1).map(x => x.a).sort((p, q) => p - q)[Math.floor((per.length - 1) / 2)];
    if (Math.max(...per.slice(0, -1).map(x => x.a)) > med * 1.4) continue;                 // not a steady bill
    const up = last.a - prev.a; if (up >= 30 && up / prev.a >= 0.08 && up / prev.a < 1.5 && (Date.now() - new Date(last.d)) / DAY <= 60 && !dis[`${k}|${last.d}`]) out.push({ k, name: last.name.slice(0, 40), cat: last.c, from: prev.a, to: last.a, d: last.d });
  }
  return out.sort((p, q) => (q.to - q.from) - (p.to - p.from)).slice(0, 4);
}
document.addEventListener('click', e => { const b = e.target.closest && e.target.closest('[data-billup]'); if (!b) return; const s = LS.get('billUpSeen', {}); s[b.dataset.billup] = 1; LS.set('billUpSeen', s); render(); });

/* Net-worth milestones (history.json is saved daily by the cloud job) */
const lakhS = v => v >= 1e7 ? '₹' + +(v / 1e7).toFixed(2) + ' Cr' : '₹' + +(v / 1e5).toFixed(1) + ' L';
const NW_STEPS = [1, 2, 3, 4, 5, 7.5, 10, 15, 20, 25, 30, 40, 50, 75, 100, 150, 200, 300, 500].map(x => x * 1e5);
function nwMilestones() {
  const nw = ((state.history && state.history.nw) || []).filter(p => p && p.d).sort((p, q) => String(p.d).localeCompare(String(q.d))), out = [];
  for (const s of NW_STEPS) { const hit = nw.find(p => p.v >= s); if (hit) out.push({ s, d: hit.d }); }
  const cur = nw.length ? nw[nw.length - 1].v : worthNow().net, next = NW_STEPS.find(s => s > cur);
  return { out, cur, next };
}
function nwMilestoneCard() {
  const { out, cur, next } = nwMilestones(); if (!out.length && !next) return '';
  return `<section class="sec box"><div class="sec-h"><h3>Net-worth milestones</h3></div>
    ${next ? `<div class="brow"><div class="row"><span>Next: <b>${lakhS(next)}</b></span><span class="num small">${inr(next - cur)} to go</span></div><div class="meter thin"><i style="width:${Math.min(100, cur / next * 100).toFixed(1)}%"></i></div></div>` : ''}
    ${out.slice().reverse().map(x => `<div class="kv"><span>🏁 ${lakhS(x.s)}</span><span class="small muted">${esc(fDay(pDate(x.d)))}</span></div>`).join('')}
    ${out.length ? '<p class="small muted" style="margin:6px 0 0">Date each was first crossed (from mid-Nov 2026, when daily tracking started).</p>' : ''}</section>`;
}
viewWorth = (orig => function () { return orig.apply(this, arguments) + nwMilestoneCard(); })(viewWorth);

homeAlerts2 = (orig => function () { const l = orig();
  try { billPriceUps().forEach(b => l.push(['warn', `📈 <b>${esc(b.name)}</b> went up ${inr(b.to - b.from)} (${inr(b.from)} → ${inr(b.to)}, ${esc(fDay(pDate(b.d)).replace(/ \d{4}$/, ''))}) <button class="linkbtn" data-billup="${esc(b.k + '|' + b.d)}">OK</button>`])); } catch (e) {}
  try { const { out } = nwMilestones(), last = out[out.length - 1], seen = LS.get('nwMsSeen', null);
    if (last && seen == null) LS.set('nwMsSeen', last.s); else if (last && last.s > seen) l.unshift(['good', `🏁 Net worth crossed <b>${lakhS(last.s)}</b>! <button class="linkbtn" data-nwok="${last.s}">OK</button>`]); } catch (e) {}
  return l; })(homeAlerts2);
document.addEventListener('click', e => { const b = e.target.closest && e.target.closest('[data-nwok]'); if (b) { LS.set('nwMsSeen', Number(b.dataset.nwok)); render(); } });

/* Monthly statement: the month report, with card spends, as a PDF (More → Monthly statement) */
viewReport = (orig => function () {
  const h = orig(), all = reportMonths(), mk = state.reportMonth && all.includes(state.reportMonth) ? state.reportMonth : (all.find(m => m.startsWith(state.reportYear || '')) || all[0] || '');
  const cs = csAll().filter(x => String(x.date).startsWith(mk)); if (!cs.length) return h;
  const byC = {}, byK = {}; cs.forEach(x => { byC[x.card] = (byC[x.card] || 0) + Number(x.amount); byK[x.category] = (byK[x.category] || 0) + Number(x.amount); });
  const sec = `<section class="sec box"><div class="sec-h"><h3>On cards (logged)</h3><b class="num">${inr(cs.reduce((a, x) => a + Number(x.amount), 0))}</b></div>
    ${Object.entries(byC).sort((p, q) => q[1] - p[1]).map(([k, v]) => `<div class="kv"><span>${esc(k)}</span><span class="num">${inr(v)}</span></div>`).join('')}
    <p class="small muted" style="margin:6px 0 0">${Object.entries(byK).sort((p, q) => q[1] - p[1]).map(([k, v]) => `${esc(k)} ${inr(v)}`).join(' · ')}</p></section>`;
  const i = h.indexOf('<button class="primary" id="rp-print"'); if (i < 0) return h + sec; const j = h.lastIndexOf('<section', i); return j > 0 ? h.slice(0, j) + sec + h.slice(j) : h + sec;
})(viewReport);
{ const m1 = viewMore; viewMore = function () { return m1().replace('<a class="navrow" href="receipts.html">', `<button class="navrow" data-gotab="report"><span aria-hidden="true">📄</span><span class="nt">Monthly statement<br><span class="small muted">any month as a PDF to save or share</span></span><span class="chev">›</span></button><button class="navrow" data-gotab="homelayout"><span aria-hidden="true">🧩</span><span class="nt">Home layout<br><span class="small muted">choose what shows on Home</span></span><span class="chev">›</span></button><a class="navrow" href="receipts.html">`); }; }

/* v161: health check, hide unused screens, saving for (big purchases), warranty vault */
// ---- Health check: Data check plus what's stale or missing
healthItems = (orig => function () {
  const out = orig(), ok = (good, title, fix, tab) => out.push({ good, title, fix, tab });
  const pa = state.data && state.data.pushedAt ? new Date(/[Zz]|[+-]\d\d:?\d\d$/.test(state.data.pushedAt) ? state.data.pushedAt : state.data.pushedAt + '+05:30') : null, age = pa ? Math.floor((Date.now() - pa) / DAY) : null;
  ok(age != null && age < 7, age == null ? 'Excel has never sent data' : `Excel last sent data ${age === 0 ? 'today' : age + ' days ago'}`, 'Open the workbook on the PC and run AppLinkNow (Alt+F8)', 'coverage');
  (state.docs.ccards || []).forEach(c => { const cy = cardCycle(c), bill = Number(c.outstanding) || 0; if (!cy || !(bill > 0)) return;
    const logged = csAll().filter(x => x.card === c.name && x.date >= cy.from && x.date <= cy.to).reduce((a, x) => a + Number(x.amount), 0);
    ok(logged >= bill * 0.8, `${c.name}: ${inr(logged)} of the ${inr(bill)} bill logged`, 'Add the card purchases you remember (Spend → Cards → Add a card spend)', 'ccards'); });
  (state.docs.goals || []).filter(g => Number(g.target) > 0).forEach(g => ok((g.links || []).length > 0 || Number(g.monthly) > 0, `Goal “${String(g.name).split(/[(–]/)[0].trim()}” has a fund or monthly saving`, 'Link a fund or set a monthly amount on the goal', 'goals'));
  const soon = [];
  (state.docs.subplan || []).forEach(x => { if (x && x.renew) { const d = pDate(x.renew), k2 = d ? Math.round((d - dayOnly(new Date())) / DAY) : null; if (k2 != null && k2 >= 0 && k2 <= 30) soon.push(`${x.name} ${fDay(d).replace(/ \d{4}$/, '')}`); } });
  (state.docs.warranty || []).forEach(w => { const e = wEnd(w), k2 = e ? Math.round((e - dayOnly(new Date())) / DAY) : null; if (k2 != null && k2 >= 0 && k2 <= 30) soon.push(`${w.name} warranty ${fDay(e).replace(/ \d{4}$/, '')}`); });
  ok(!soon.length, soon.length ? `Renewing in 30 days: ${soon.join(', ')}` : 'No renewals or warranties ending in the next 30 days', 'Check the price before it renews, or claim the warranty', 'subplan');
  const lim = (state.docs.profile || {}).csLimits || {}; ok(Object.keys(lim).length > 0, 'Card category limits set', 'Spend → Cards → Set limits per category', 'ccards');
  return out;
})(healthItems);
TITLES.check = 'Health check';
homeAlerts2 = (orig => function () { const l = orig(); try { const bad = healthItems().filter(i => !i.good).length; if (bad >= 3) l.push(['info', `🩺 Health check: ${bad} things to look at <button class="linkbtn" data-gotab="check">Open ›</button>`]); } catch (e) {} return l; })(homeAlerts2);

// ---- Hide unused screens: count which screens are opened (on this phone), suggest hiding the never-used ones
const KEEP_TABS = new Set(['home', 'money', 'invest', 'worth', 'more', 'tools', 'screens', 'settings', 'add', 'check', 'ccards', 'tx']);
render = (orig => function () { try { const t = state.tab, u = LS.get('tabUse', {}); if (t && t !== state._lastTab) { u[t] = { n: ((u[t] || {}).n || 0) + 1, at: isoToday() }; LS.set('tabUse', u); state._lastTab = t; } if (!LS.get('tabUseSince', null)) LS.set('tabUseSince', isoToday()); } catch (e) {} return orig.apply(this, arguments); })(render);
let hiddenTabs = () => new Set(LS.get('hiddenTabs', []));
subnav = (orig => function () { const H = hiddenTabs(); if (!H.size) return orig(); const g = groupOf(state.tab), keep = SUBNAV[g]; if (!keep) return orig(); SUBNAV[g] = keep.filter(([t]) => !H.has(t) || t === state.tab); try { return orig(); } finally { SUBNAV[g] = keep; } })(subnav);
viewTools = (orig => function () { const H = hiddenTabs(); let h = orig(); H.forEach(t => { h = h.replace(new RegExp(`<button class="sc" data-gotab="${t}"[\\s\\S]*?</button>`, 'g'), ''); }); return h + (H.size ? `<p class="small muted" style="text-align:center">${H.size} screen${H.size === 1 ? '' : 's'} hidden · <button class="linkbtn" data-gotab="screens">Show again</button></p>` : ''); })(viewTools);
function allScreens() {
  const seen = new Map(); Object.values(SUBNAV).forEach(l => l.forEach(([t, lab]) => { if (!seen.has(t)) seen.set(t, lab); }));
  const H0 = LS.get('hiddenTabs', []); LS.set('hiddenTabs', []); const tl = viewTools(); LS.set('hiddenTabs', H0);
  for (const m2 of tl.matchAll(/<button class="sc" data-gotab="(\w+)"[^>]*>([\s\S]*?)<\/button>/g)) { const lab = m2[2].replace(/<[^>]+>/g, ' ').replace(/\s+/g, ' ').trim(); if (!seen.has(m2[1])) seen.set(m2[1], lab); }
  return [...seen].filter(([t]) => !KEEP_TABS.has(t));
}
function viewScreens() {
  const u = LS.get('tabUse', {}), since = LS.get('tabUseSince', isoToday()), days = Math.max(0, Math.round((Date.now() - pDate(since)) / DAY)), H = hiddenTabs();
  const L = allScreens().map(([t, lab]) => ({ t, lab, n: (u[t] || {}).n || 0, at: (u[t] || {}).at })).sort((a, b) => a.n - b.n || a.lab.localeCompare(b.lab)), never = L.filter(x => !x.n && !H.has(x.t));
  return `<section class="hero"><p class="hero-k" style="margin-top:0">Screens you use</p><h2 class="hero-v num">${never.length} never opened</h2><p class="hero-s" style="margin:-6px 0 0">counted on this phone for ${days} day${days === 1 ? '' : 's'}${days < 30 ? ' – suggestions get better after a month' : ''}</p></section>
    ${never.length && days >= 30 ? `<button class="primary" id="sc-hideall" style="margin:0 0 12px">Hide the ${never.length} never-opened screens</button>` : ''}
    <section class="sec box">${L.map(x => `<div class="kv" style="align-items:center"><span>${esc(x.lab)}<br><span class="small muted">${x.n ? `opened ${x.n}× · last ${esc(fDay(pDate(x.at)).replace(/ \d{4}$/, ''))}` : 'never opened'}</span></span>
      <label class="tick small"><input type="checkbox" data-schide="${x.t}" ${H.has(x.t) ? 'checked' : ''}> Hide</label></div>`).join('')}</section>
    <p class="note">Hidden screens drop off the tabs and All tools. Nothing is deleted – untick to bring one back. Search still finds them.</p>`;
}
document.addEventListener('change', e => { const t = e.target; if (!t || !t.dataset || t.dataset.schide == null) return; const H = hiddenTabs(); if (t.checked) H.add(t.dataset.schide); else H.delete(t.dataset.schide); LS.set('hiddenTabs', [...H]); });
document.addEventListener('click', e => { if (e.target && e.target.id === 'sc-hideall') { const u = LS.get('tabUse', {}), H = hiddenTabs(); allScreens().forEach(([t]) => { if (!(u[t] || {}).n) H.add(t); }); LS.set('hiddenTabs', [...H]); toast(`${H.size} screens hidden`); render(); } });
TITLES.screens = 'Screens you use'; NAV_OF.screens = 'more';
homeAlerts2 = (orig => function () { const l = orig(); try { const since = LS.get('tabUseSince', null); if (since && (Date.now() - pDate(since)) / DAY >= 30 && !LS.get('screensAsked', false)) { const u = LS.get('tabUse', {}), H = hiddenTabs(), nv = allScreens().filter(([t]) => !(u[t] || {}).n && !H.has(t)).length; if (nv >= 5) l.push(['info', `🧹 ${nv} screens you never opened in a month – <button class="linkbtn" data-gotab="screens" data-scask>hide them?</button>`]); } } catch (e) {} return l; })(homeAlerts2);
document.addEventListener('click', e => { if (e.target.closest && e.target.closest('[data-scask]')) LS.set('screensAsked', true); });

// ---- Saving for: big purchases and yearly costs (app/sinking.json) – what to put aside each month
function skMonthsLeft(x) { if (!x.due) return null; const [y, m] = String(x.due).split('-').map(Number), now = new Date(); return Math.max(1, (y - now.getFullYear()) * 12 + (m - 1 - now.getMonth())); }
function viewSaving() {
  const L = state.docs.sinking || [], ed = state.skEdit;
  const rows = L.map(x => { const left = Math.max(0, (Number(x.target) || 0) - (Number(x.saved) || 0)), ml = skMonthsLeft(x), per = ml ? left / ml : 0, pct = x.target ? Math.min(1, (Number(x.saved) || 0) / x.target) : 0;
    return { x, left, ml, per, pct }; });
  const monthly = rows.reduce((a, r) => a + r.per, 0);
  return `<section class="hero"><p class="hero-k" style="margin-top:0">Saving for</p><h2 class="hero-v num">${inr(monthly)}</h2><p class="hero-s" style="margin:-6px 0 0">to put aside a month for ${L.length} thing${L.length === 1 ? '' : 's'}</p></section>
    ${rows.map(({ x, left, ml, per, pct }) => `<section class="sec box"><div class="sec-h"><h3>${esc(x.name)}</h3><span class="small num">${inr(x.saved || 0)} of ${inr(x.target)}</span></div>
      <div class="meter ${pct >= 1 ? '' : ''}"><i style="width:${(pct * 100).toFixed(1)}%"></i></div>
      <p class="small" style="margin:8px 0 0">${pct >= 1 ? '<b class="good">Ready ✓</b>' : `<b class="num">${inr(per)}</b> a month · ${inr(left)} to go · by ${esc(x.due ? MON[Number(x.due.slice(5)) - 1] + ' ' + x.due.slice(0, 4) : '–')}${ml ? ` (${ml} month${ml === 1 ? '' : 's'})` : ''}`}</p>
      ${x.note ? `<p class="small muted" style="margin:4px 0 0">${esc(x.note)}</p>` : ''}
      <div class="row2" style="margin-top:10px"><input class="inp num" inputmode="numeric" placeholder="₹ add" id="sk-amt-${esc(x.id)}" aria-label="Amount to add to ${esc(x.name)}"><button class="secondary" data-skadd="${esc(x.id)}">Add money</button></div>
      <p style="margin:8px 0 0"><button class="linkbtn" data-skedit="${esc(x.id)}">Edit</button>${pct >= 1 ? ` · <button class="linkbtn" data-skdone="${esc(x.id)}">${x.yearly ? 'Paid – start next year' : 'Bought – remove'}</button>` : ''}</p></section>`).join('')}
    <section class="sec box"><div class="sec-h"><h3>${ed ? 'Edit' : 'Add something to save for'}</h3></div>
      <label class="f" for="sk-name">What</label><input class="inp" id="sk-name" placeholder="e.g. New phone, Goa trip, TV" value="${esc(ed ? ed.name : '')}">
      <div class="row2"><div><label class="f" for="sk-target">Cost (₹)</label><input class="inp num" id="sk-target" inputmode="numeric" value="${ed ? ed.target : ''}"></div><div><label class="f" for="sk-due">By (month)</label><input class="inp" id="sk-due" type="month" value="${esc(ed ? ed.due || '' : '')}"></div></div>
      <div class="row2"><div><label class="f" for="sk-saved">Already saved (₹)</label><input class="inp num" id="sk-saved" inputmode="numeric" value="${ed ? ed.saved || 0 : 0}"></div><div><label class="tick" style="margin-top:28px"><input type="checkbox" id="sk-yearly" ${ed && ed.yearly ? 'checked' : ''}> Every year</label></div></div>
      <button class="primary" id="sk-save">${ed ? 'Save changes' : 'Add'}</button>${ed ? `<button class="secondary" id="sk-cancel">Cancel</button><button class="linkbtn bad" id="sk-del" style="margin-top:8px">Delete</button>` : ''}</section>
    <p class="note">Money you add here is just a note of what you’ve put aside (e.g. in your savings account) – it doesn’t move any money.</p>`;
}
document.addEventListener('click', async e => {
  const t = e.target; if (!t || !t.closest) return; const L = state.docs.sinking || (state.docs.sinking = []);
  const save = async msg => { try { await saveDoc('sinking', msg); toast('Saved'); } catch (err) { toast(err.message || 'Couldn’t reach GitHub'); } render(); };
  const a = t.closest('[data-skadd]'); if (a) { const x = L.find(y => y.id === a.dataset.skadd), v = numOf((document.getElementById('sk-amt-' + x.id) || {}).value); if (!(v > 0)) { toast('Type the amount'); return; } x.saved = Math.round((Number(x.saved) || 0) + v); await save(`Saved for ${x.name}`); return; }
  const ed = t.closest('[data-skedit]'); if (ed) { state.skEdit = { ...L.find(y => y.id === ed.dataset.skedit) }; render(); setTimeout(() => { const n2 = document.getElementById('sk-name'); if (n2) n2.scrollIntoView({ block: 'center' }); }, 50); return; }
  const dn = t.closest('[data-skdone]'); if (dn) { const i = L.findIndex(y => y.id === dn.dataset.skdone), x = L[i]; if (x.yearly && x.due) { const [y, m] = x.due.split('-').map(Number); x.due = `${y + 1}-${String(m).padStart(2, '0')}`; x.saved = 0; } else L.splice(i, 1); await save('Saving pot done'); return; }
  if (t.id === 'sk-cancel') { state.skEdit = null; render(); return; }
  if (t.id === 'sk-del' && state.skEdit) { if (!confirmInline(t)) { t.textContent = 'Delete? Tap again'; return; } const i = L.findIndex(y => y.id === state.skEdit.id); if (i >= 0) L.splice(i, 1); state.skEdit = null; await save('Saving pot deleted'); return; }
  if (t.id === 'sk-save') { const name = document.getElementById('sk-name').value.trim(), target = Math.round(numOf(document.getElementById('sk-target').value)); if (!name || !(target > 0)) { toast('Type what and how much'); return; }
    const vals = { name, target, due: document.getElementById('sk-due').value || '', saved: Math.round(numOf(document.getElementById('sk-saved').value)), yearly: document.getElementById('sk-yearly').checked };
    if (state.skEdit) Object.assign(L.find(y => y.id === state.skEdit.id) || {}, vals); else L.push({ id: uid('sk'), ...vals }); state.skEdit = null; await save('Saving for'); }
});
TITLES.saving = 'Saving for'; NAV_OF.saving = 'worth';
SUBNAV.worth = SUBNAV.worth.slice(0, 2).concat([['saving', 'Saving for']], SUBNAV.worth.slice(2));

// ---- Warranty vault (app/warranty.json; bill photos in warranty/<id>.jpg in the private repo; phone alerts 30 and 7 days before the end)
function viewWarrantyV() {
  const L = (state.docs.warranty || []).slice().sort((a, b) => (wEnd(a) || 0) - (wEnd(b) || 0)), today = dayOnly(new Date()), ed = state.wEdit;
  const live = L.filter(w => (wEnd(w) || 0) >= today), over = L.filter(w => (wEnd(w) || 0) < today);
  const row = w => { const e = wEnd(w), k = e ? Math.round((e - today) / DAY) : null;
    return `<div class="kv" style="align-items:flex-start"><span>${esc(w.name)}<br><span class="small muted">bought ${esc(fDay(pDate(w.bought)))}${w.price ? ' · ' + inr(w.price) : ''}${w.shop ? ' · ' + esc(w.shop) : ''}</span>
      <br><span class="small">${w.photo ? `<button class="linkbtn" data-wphoto="${esc(w.id)}">🧾 Bill</button> · ` : ''}<button class="linkbtn" data-wedit="${esc(w.id)}">Edit</button></span></span>
      <span style="text-align:right"><b class="${k == null ? '' : k < 0 ? 'muted' : k <= 30 ? 'warn' : 'good'}">${k == null ? '–' : k < 0 ? 'Ended' : k === 0 ? 'Ends today' : k <= 60 ? `${k} days left` : 'Covered'}</b><br><span class="small muted">${e ? 'until ' + esc(fDay(e)) : ''}</span></span></div>`; };
  return `<section class="hero"><p class="hero-k" style="margin-top:0">Warranty vault</p><h2 class="hero-v num">${live.length} covered</h2><p class="hero-s" style="margin:-6px 0 0">${live.filter(w => Math.round((wEnd(w) - today) / DAY) <= 30).length ? 'one ends within 30 days – check it now' : 'phone alert 30 and 7 days before each ends'}</p></section>
    ${state.wPhoto ? `<section class="sec box"><div class="sec-h"><h3>Bill</h3><button class="linkbtn" id="w-phx">Close</button></div><img src="${state.wPhoto}" alt="Bill photo" style="width:100%;border-radius:12px"></section>` : ''}
    ${live.length ? `<section class="sec box">${live.map(row).join('')}</section>` : ''}
    <section class="sec box"><div class="sec-h"><h3>${ed ? 'Edit' : 'Add a purchase'}</h3></div>
      <label class="f" for="w-name">What</label><input class="inp" id="w-name" placeholder="e.g. iPhone 15, Samsung fridge" value="${esc(ed ? ed.name : '')}">
      <div class="row2"><div><label class="f" for="w-bought">Bought on</label><input class="inp" id="w-bought" type="date" value="${esc(ed ? ed.bought : isoToday())}"></div><div><label class="f" for="w-months">Warranty (months)</label><input class="inp num" id="w-months" inputmode="numeric" value="${ed ? ed.months : 12}"></div></div>
      <div class="row2"><div><label class="f" for="w-price">Price (₹)</label><input class="inp num" id="w-price" inputmode="numeric" value="${ed && ed.price ? ed.price : ''}"></div><div><label class="f" for="w-shop">Shop</label><input class="inp" id="w-shop" value="${esc(ed ? ed.shop || '' : '')}" placeholder="Amazon, Croma…"></div></div>
      <label class="f" for="w-file">Bill photo (optional)</label><input class="inp" id="w-file" type="file" accept="image/*">
      <button class="primary" id="w-save">${ed ? 'Save changes' : 'Add'}</button>${ed ? `<button class="secondary" id="w-cancel">Cancel</button><button class="linkbtn bad" id="w-del" style="margin-top:8px">Delete</button>` : ''}</section>
    ${over.length ? `<details class="goal-more"><summary>Ended (${over.length})</summary>${over.map(row).join('')}</details>` : ''}
    <p class="note">Bill photos are kept in your private data repo, shrunk to save space.</p>`;
}
document.addEventListener('click', async e => {
  const t = e.target; if (!t || !t.closest) return; const L = state.docs.warranty || (state.docs.warranty = []);
  const ph = t.closest('[data-wphoto]'); if (ph) { const w = L.find(y => y.id === ph.dataset.wphoto); try { const r = await GH.call('GET', w.photo, { raw: true }); if (!r.ok) throw httpError(r.status); state.wPhoto = URL.createObjectURL(await r.blob()); render(); window.scrollTo(0, 0); } catch (err) { toast(err.message || 'Couldn’t load the photo'); } return; }
  if (t.id === 'w-phx') { state.wPhoto = null; render(); return; }
  const ed = t.closest('[data-wedit]'); if (ed) { state.wEdit = { ...L.find(y => y.id === ed.dataset.wedit) }; render(); setTimeout(() => document.getElementById('w-name').scrollIntoView({ block: 'center' }), 50); return; }
  if (t.id === 'w-cancel') { state.wEdit = null; render(); return; }
  if (t.id === 'w-del' && state.wEdit) { if (!confirmInline(t)) { t.textContent = 'Delete? Tap again'; return; } const i = L.findIndex(y => y.id === state.wEdit.id); if (i >= 0) L.splice(i, 1); state.wEdit = null; try { await saveDoc('warranty', 'Warranty deleted'); toast('Deleted'); } catch (err) { toast(err.message || 'Couldn’t reach GitHub'); } render(); return; }
  if (t.id === 'w-save') {
    const name = document.getElementById('w-name').value.trim(), bought = document.getElementById('w-bought').value; if (!name || !bought) { toast('Type what and when'); return; }
    const vals = { name, bought, months: Math.max(1, Math.round(numOf(document.getElementById('w-months').value) || 12)), price: Math.round(numOf(document.getElementById('w-price').value)) || 0, shop: document.getElementById('w-shop').value.trim() };
    const w = state.wEdit ? Object.assign(L.find(y => y.id === state.wEdit.id) || {}, vals) : (L.push({ id: uid('w'), ...vals }), L[L.length - 1]);
    t.disabled = true; t.textContent = 'Saving…';
    try { const f = document.getElementById('w-file').files[0];
      if (f) { const b = await photoB64(f), path = `warranty/${w.id}.jpg`; let sha; try { const r0 = await GH.call('GET', path); if (r0.ok) sha = (await r0.json()).sha; } catch (err) {}
        const r = await GH.call('PUT', path, { body: { message: `Warranty bill ${w.name}`, content: b, branch: state.cfg.branch || 'main', ...(sha ? { sha } : {}) } }); if (!r.ok) throw httpError(r.status); w.photo = path; }
      await saveDoc('warranty', 'Warranty'); state.wEdit = null; toast('Saved'); } catch (err) { toast(err.message || 'Couldn’t reach GitHub'); }
    render();
  }
});
TITLES.warrantyv = 'Warranty vault'; NAV_OF.warrantyv = 'more';
{ const m2 = viewMore; viewMore = function () { return m2().replace('<a class="navrow" href="receipts.html">', `<button class="navrow" data-gotab="check"><span aria-hidden="true">🩺</span><span class="nt">Health check<br><span class="small muted">what’s stale or missing</span></span><span class="chev">›</span></button><button class="navrow" data-gotab="warrantyv"><span aria-hidden="true">🧾</span><span class="nt">Warranty vault<br><span class="small muted">bills and warranty end dates</span></span><span class="chev">›</span></button><button class="navrow" data-gotab="screens"><span aria-hidden="true">🧹</span><span class="nt">Screens you use<br><span class="small muted">hide the ones you never open</span></span><span class="chev">›</span></button><a class="navrow" href="receipts.html">`); }; }

/* v162: tidy-up (one More list, payday + bill calendar together, one SIP calendar), search everything, simple mode, help tour */
// ---- Payday checklist lives under the bill-pay calendar now
GONE.payday = 'paycal'; TITLES.paycal = 'Payday & bill calendar';
viewPayCal = (orig => function () { const h = orig(); return (state.pcOff || 0) === 0 ? h + viewPayday().replace(/<section class="hero">[\s\S]*?<\/section>/, m0 => m0.replace('class="hero"', 'class="sec box"').replace(/hero-v/, 'small').replace(/hero-k|hero-s/g, 'small muted')) : h; })(viewPayCal);
homeAlerts2 = (orig => function () { return orig().map(([c, h]) => [c, String(h).replace('data-gotab="payday"', 'data-gotab="paycal"')]); })(homeAlerts2);
// ---- one SIP calendar (with paid ✓) instead of two boxes
CHARTS.sips = () => '';
sipCalendar = (orig => function () { let h = orig(); try { statuses('sips').forEach(x => { if (x.st && x.st.s === 'paid') { const nm = esc(x.it.name.replace(/ Fund.*| Direct.*/i, '')); h = h.replace(`<span>${nm}`, `<span><span class="good">✓</span> ${nm}`); } }); } catch (e) {} return h; })(sipCalendar);
// ---- More: one tidy list, grouped
{ const mOld = viewMore;
  const row = (t, i, title, sub, attr) => `<button class="navrow" ${attr || `data-gotab="${t}"`}><span aria-hidden="true">${i}</span><span class="nt">${title}<br><span class="small muted">${sub}</span></span><span class="chev">›</span></button>`;
  const grp = (h, rows) => { const r = rows.filter(Boolean); return r.length ? `<section class="sec"><div class="sec-h"><h3>${h}</h3></div><div class="group">${r.join('')}</div></section>` : ''; };
  viewMore = function () {
    if (isViewer()) return mOld(); const H = hiddenTabs(), ok = t => !H.has(t);
    return `${row('', simpleMode() ? '🟢' : '⚪', `Simple mode: ${simpleMode() ? 'on' : 'off'}`, simpleMode() ? 'only the main screens show – tap for everything' : 'tap to show only the main screens', 'data-simple')}
      ${grp('Everyday', [ok('check') && row('check', '🩺', 'Health check', 'what’s stale or missing'), ok('paycal') && row('paycal', '🗓', 'Payday & bill calendar', 'what goes out when, tick it off'), ok('warrantyv') && row('warrantyv', '🧾', 'Warranty vault', 'bills and warranty end dates'), ok('holidays') && row('holidays', '🌴', 'Holidays & leave', 'reminders 60 days before'), ok('income') && row('income', '💼', 'Income', 'salary, bonuses, classes'), ok('loans') && row('loans', '🏦', 'Loans', 'EMIs and what’s left'), ok('shared') && row('shared', '🤝', 'Shared expenses', 'split with others'), ok('sort') && row('sort', '🗂', 'Sort UPI – Other', 'put payments in the right group')])}
      ${grp('Reports', [ok('report') && row('report', '📄', 'Monthly statement', 'any month as a PDF'), ok('yr2026') && row('yr2026', '🎁', '2026 in review', 'your year in money'), ok('wrapped') && row('wrapped', '🎀', 'Money Wrapped', 'financial year story'), ok('moneydate') && row('moneydate', '☕', 'Monthly check', '10 minutes once a month')])}
      ${grp('Coaching', [`<a class="navrow" href="receipts.html"><span aria-hidden="true">🧾</span><span class="nt">New receipt<br><span class="small muted">make and share a fee receipt</span></span><span class="chev">›</span></a>`, row('coaching', '📚', 'Coaching earnings', 'fees by month', 'data-go="coaching"'), `<a class="navrow" href="receipts.html#history"><span aria-hidden="true">🗂</span><span class="nt">Past receipts<br><span class="small muted">find and resend</span></span><span class="chev">›</span></a>`])}
      ${grp('App', [row('tools', '🧰', 'All tools', 'every screen, with search'), row('', '🧭', 'Take the tour', '1 minute: where things are', 'data-tour'), row('homelayout', '🧩', 'Home layout', 'choose what shows on Home'), row('screens', '🧹', 'Screens you use', 'hide the ones you never open'), row('restore', '💾', 'Backups', 'back up, restore, download a copy'), row('lockset', '🔒', 'Lock, look and this phone', 'Face ID, background, night look'), row('settings', '⚙️', 'Notifications and settings', 'GitHub, alerts, family', 'data-go="settings"')])}`;
  }; }
// ---- Simple mode: only the main screens (switch in More)
const SIMPLE_KEEP = new Set(['money', 'tx', 'bills', 'ccards', 'budget', 'invest', 'holdings', 'sips', 'worth', 'goals', 'saving', 'efund', 'check', 'paycal', 'report', 'warrantyv']);
function simpleMode() { return LS.get('simpleMode', false) === true; }
hiddenTabs = (orig => function () { const H = orig(); if (simpleMode()) allScreensRaw().forEach(([t]) => { if (!SIMPLE_KEEP.has(t) && !KEEP_TABS.has(t)) H.add(t); }); return H; })(hiddenTabs);
function allScreensRaw() { if (state._allScr) return state._allScr; const sm = LS.get('simpleMode', false); LS.set('simpleMode', false); try { state._allScr = allScreens(); } finally { LS.set('simpleMode', sm); } return state._allScr; }
allScreens = (orig => function () { const sm = LS.get('simpleMode', false); if (!sm) return orig(); LS.set('simpleMode', false); try { return orig(); } finally { LS.set('simpleMode', sm); } })(allScreens);
document.addEventListener('click', e => { if (e.target.closest && e.target.closest('[data-simple]')) { LS.set('simpleMode', !simpleMode()); toast(simpleMode() ? 'Simple mode on – only the main screens' : 'Everything is back'); render(); } });

// ---- Search everything: screens plus your goals, bills, subscriptions, card spends, holdings, savings and warranties
searchScreens = (orig => function (q) {
  const base = orig(q), w = String(q || '').toLowerCase().trim().split(/\s+/).filter(Boolean); if (!w.length) return base;
  const hit = str => { const words = String(str).toLowerCase().split(/[^a-z0-9₹]+/).filter(Boolean); return w.every(x => words.some(y => y.startsWith(x))); }, out = [];
  const add = (t, title, hay) => { if (hit(hay || title)) out.push({ t, title, sc: 30 }); };
  const D = state.docs || {};
  (D.goals || []).forEach(g => add('goals', `🎯 ${String(g.name).split(/[(–]/)[0].trim()} – goal ${g.target ? inr(g.target) : ''}`, `${g.name} goal`));
  (D.bills || []).forEach(b => add('bills', `🧾 ${b.name} – ${inr(b.amount)} on the ${b.day}${b.every === 'Yearly' ? ` ${MON[(Number(b.month) || 1) - 1]}` : ''}`, `${b.name} bill`));
  (D.subplan || []).forEach(x => add('subplan', `📺 ${x.name} – ${inr(x.cost)}${x.renew ? ' · renews ' + fDay(pDate(x.renew)).replace(/ \d{4}$/, '') : ''}`, `${x.name} subscription`));
  (D.sinking || []).forEach(x => add('saving', `🐷 ${x.name} – ${inr(x.saved || 0)} of ${inr(x.target)}`, `${x.name} saving`));
  (D.warranty || []).forEach(x => add('warrantyv', `🧾 ${x.name} warranty – until ${wEnd(x) ? fDay(wEnd(x)) : '–'}`, `${x.name} warranty ${x.shop || ''}`));
  (D.ccards || []).forEach(c => add('ccards', `💳 ${c.name}${Number(c.outstanding) ? ' – ' + inr(c.outstanding) + ' due' : ''}`, `${c.name} card`));
  try { invHoldings().forEach(h => add('holdings', `📈 ${h.name} – ${inr(h.value)}`, `${h.name} ${h.type || ''}`)); } catch (e) {}
  try { const cs = csAll().filter(x => hit(`${x.note || ''} ${x.category} ${x.card}`)); if (cs.length) { const tot = cs.reduce((a, x) => a + Number(x.amount), 0); out.push({ t: 'ccards', title: `💳 ${cs.length} card spend${cs.length === 1 ? '' : 's'} – ${inr(tot)} (${esc(cs[0].note || cs[0].category)}…)`, sc: 30 }); } } catch (e) {}
  const seen = new Set(base.map(b => b.title)); return base.concat(out.filter(o => !seen.has(o.title)).slice(0, 8));
})(searchScreens);
homeSearchBox = (orig => function () { return orig().replace('Search or ask – rent, sip, “swiggy last month”…', 'Search anything – a goal, bill, fund, “swiggy last month”…'); })(homeSearchBox);

// ---- Help tour: 7 steps, shown once (also More → Take the tour; family view-only phones get it on first open)
const TOUR = [
  ['.hero', 'Safe to spend today', 'How much you can spend each day for the rest of the month, after bills and SIPs.'],
  ['[data-csquick]', 'Log a card or cash spend', 'Tap ＋ Card spend after a card purchase – the app shows the best card and tracks each card’s bill.'],
  ['.tabs [data-tab="money"]', 'Spend', 'This month, every transaction, bills, cards and your limits.'],
  ['.tabs [data-tab="invest"]', 'Invest', 'Funds, stocks, SIPs and how each fund is doing against its index.'],
  ['.tabs [data-tab="worth"]', 'Plan', 'Net worth, goals, saving for big things, emergency fund and retirement.'],
  ['#btn-search', 'Search anything', 'Find a screen, a goal, a bill, a fund – or ask “swiggy last month”.'],
  ['.tabs [data-tab="more"]', 'More', 'Health check, reports, warranty vault, Home layout and simple mode.'],
];
function tourShow(i) {
  document.getElementById('mm-tour')?.remove(); if (i >= TOUR.length) { LS.set('tourDone', true); return; }
  if (i === 0 && state.tab !== 'home') { state.tab = 'home'; render(); }
  const [sel, h, p] = TOUR[i], el = document.querySelector(sel); if (!el) { tourShow(i + 1); return; }
  el.scrollIntoView({ block: 'center' }); const r = el.getBoundingClientRect(), below = r.top < innerHeight / 2;
  const d = document.createElement('div'); d.id = 'mm-tour'; d.setAttribute('role', 'dialog'); d.setAttribute('aria-label', h);
  d.innerHTML = `<div style="position:fixed;inset:0;z-index:9998;background:transparent"></div>
    <div style="position:fixed;z-index:9999;left:${r.left - 6}px;top:${r.top - 6}px;width:${r.width + 12}px;height:${r.height + 12}px;border-radius:16px;box-shadow:0 0 0 3px #fff,0 0 0 9999px rgba(0,0,0,.55);pointer-events:none"></div>
    <div style="position:fixed;z-index:10000;left:16px;right:16px;${below ? `top:${Math.min(innerHeight - 190, r.bottom + 14)}px` : `bottom:${Math.min(innerHeight - 190, innerHeight - r.top + 14)}px`};background:#fff;color:#111;border-radius:16px;padding:16px;box-shadow:0 10px 30px rgba(0,0,0,.35)">
      <p style="margin:0;font-size:12px;opacity:.6">${i + 1} of ${TOUR.length}</p><h3 style="margin:4px 0 6px;font-size:18px">${h}</h3><p style="margin:0 0 12px;font-size:15px;line-height:1.4">${p}</p>
      <div style="display:flex;gap:10px;justify-content:flex-end"><button id="tour-skip" style="background:none;border:0;color:#555;font-size:15px;padding:8px">Skip</button><button id="tour-next" style="background:#111;color:#fff;border:0;border-radius:10px;font-size:15px;padding:8px 16px">${i === TOUR.length - 1 ? 'Done' : 'Next'}</button></div></div>`;
  document.body.appendChild(d); d.querySelector('#tour-next').onclick = () => tourShow(i + 1); d.querySelector('#tour-skip').onclick = () => { d.remove(); LS.set('tourDone', true); }; d.querySelector('#tour-next').focus();
}
document.addEventListener('click', e => { if (e.target.closest && e.target.closest('[data-tour]')) { state.tab = 'home'; render(); setTimeout(() => tourShow(0), 120); } });
setTimeout(() => { if (state.cfg && state.data && !LS.get('tourDone', false) && (isViewer() || !LS.get('tourSeenOwner', false)) && state.tab === 'home' && !document.querySelector('.lock')) { if (!isViewer()) LS.set('tourSeenOwner', true); if (isViewer()) tourShow(0); } }, 2500);

viewTools = (orig => function () { return orig().replace(/(data-gotab="check"[^>]*>[\s\S]*?)Data check/, '$1Health check').replace(/(data-gotab="report"[^>]*>[\s\S]*?)Report</, '$1Monthly statement<').replace(/(data-gotab="paycal"[^>]*>[\s\S]*?)Bill-pay calendar/, '$1Payday & bill calendar'); })(viewTools);
/* v164: a SIP instalment skipped on purpose (sips.json "skipped": ["YYYY-MM"]) shows as skipped, not missed */
itemStatus = (orig => function (item, kind) { const r = orig(item, kind); if (kind === 'sips' && r && r.s === 'missed' && Array.isArray(item.skipped) && item.skipped.includes(ymKey(r.due || new Date()))) return { ...r, s: 'skipped', txt: `Skipped this month (${MON[(r.due || new Date()).getMonth()]})`, cls: 'warn' }; return r; })(itemStatus);

/* v165: PF / PPF typed on the phone show straight away (before Excel takes them in) */
inv = (orig => function () {
  const x = orig(), b = balPending(); if (!x || !b || !b.values) return x;
  const v = b.values, out = { ...x };
  if (Number(v.ppf) > 0) out.ppf = { ...(x.ppf || {}), balance: Number(v.ppf), updated: v.ppfDate || (x.ppf || {}).updated, invested: Number(v.ppfInvested) || (x.ppf || {}).invested };
  if (Number(v.epf) > 0 && x.epf) { const e = x.epf, d = (Number(v.epf) - (Number(e.epfPassbook) || 0)) + (Number(v.eps) - (Number(e.epsPassbook) || 0));
    out.epf = { ...e, epfPassbook: Number(v.epf), epsPassbook: Number(v.eps) || e.epsPassbook, value: Math.round((Number(e.value) || 0) + d), invested: Number(v.epfInvested) || e.invested, asOf: v.asOf || e.asOf }; }
  return out;
})(inv);


/* v169: spending calendar, top shops, days-to-salary meter, refund tracker, FD / RD tracker */
DOCS.refunds = 'app/refunds.json'; DOCS.deposits = 'app/deposits.json';
const dayMs = 864e5;
// ---- everyday spend per day (bank spends without rent/EMI/card bills/insurance/investments, plus card purchases you logged)
function daySpends(ym) {
  const by = {};
  for (const t of allTx()) { if (t.Type !== 'Expenses') continue; const d = String(t.Date).slice(0, 10); if (!d.startsWith(ym) || STREAK_SKIP.test(t.Category || '')) continue; (by[d] = by[d] || []).push({ what: (upiParts(t.Details).payee || t.Category || 'Spend'), cat: t.Category || '', amt: spendAmt(t), src: 'bank' }); }
  for (const x of csAll()) { const d = String(x.date).slice(0, 10); if (!d.startsWith(ym)) continue; (by[d] = by[d] || []).push({ what: x.note || x.category, cat: x.category, amt: Number(x.amount), src: x.card }); }
  return by;
}
function viewSpendCal() {
  const now = new Date(), off = state.scOff || 0, base = new Date(now.getFullYear(), now.getMonth() + off, 1), ym = ymKey(base), by = daySpends(ym);
  const dim = new Date(base.getFullYear(), base.getMonth() + 1, 0).getDate(), first = (base.getDay() + 6) % 7, tot = d => (by[d] || []).reduce((a, x) => a + x.amt, 0);
  const vals = Object.keys(by).map(tot), mx = Math.max(1, ...vals), sum = vals.reduce((a, v) => a + v, 0), days = vals.filter(v => v > 0).length;
  const sel = state.scDay && state.scDay.startsWith(ym) ? state.scDay : null, cells = [];
  for (let i = 0; i < first; i++) cells.push('<span></span>');
  for (let d = 1; d <= dim; d++) { const k = `${ym}-${String(d).padStart(2, '0')}`, v = tot(k), a = v > 0 ? 0.15 + 0.85 * Math.min(1, v / mx) : 0, fut = k > isoToday();
    cells.push(`<button class="sc-day" data-scday="${k}" aria-label="${d} ${MON[base.getMonth()]}: ${v ? inr(v) : 'no spend'}" style="aspect-ratio:1;border-radius:10px;border:${k === sel ? '2px solid #fff' : '1px solid rgba(255,255,255,.12)'};background:${v ? `rgba(255,120,90,${a.toFixed(2)})` : 'rgba(255,255,255,.04)'};color:inherit;opacity:${fut ? .35 : 1};padding:2px;display:flex;flex-direction:column;align-items:center;justify-content:center"><b style="font-size:13px">${d}</b><span style="font-size:9px">${v ? (v >= 1000 ? (v / 1000).toFixed(1) + 'k' : Math.round(v)) : ''}</span></button>`); }
  const list = sel ? (by[sel] || []).sort((p, q) => q.amt - p.amt) : [];
  return `<section class="sec box"><div class="sec-h"><button class="linkbtn" data-scoff="-1" aria-label="Previous month">‹</button><h3>${MONF[base.getMonth()]} ${base.getFullYear()}</h3><button class="linkbtn" data-scoff="1" ${off >= 0 ? 'disabled' : ''} aria-label="Next month">›</button></div>
      <p class="small muted" style="margin:-4px 0 10px">Everyday spending ${inr(sum)} on ${days} day${days === 1 ? '' : 's'} · rent, EMIs, card bills, insurance and investments left out · darker = more</p>
      <div style="display:grid;grid-template-columns:repeat(7,1fr);gap:5px;font-size:11px;text-align:center;margin-bottom:5px">${['M', 'T', 'W', 'T', 'F', 'S', 'S'].map(x => `<span class="muted">${x}</span>`).join('')}</div>
      <div style="display:grid;grid-template-columns:repeat(7,1fr);gap:5px">${cells.join('')}</div></section>
    ${sel ? `<section class="sec box"><div class="sec-h"><h3>${esc(fDay(pDate(sel)))}</h3><b class="num">${inr(tot(sel))}</b></div>${list.length ? list.map(x => `<div class="kv"><span>${esc(String(x.what).slice(0, 34))}<br><span class="small muted">${esc(x.cat)}${x.src !== 'bank' ? ' · ' + esc(x.src) : ''}</span></span><b class="num">${inr(x.amt)}</b></div>`).join('') : '<p class="small muted">No everyday spending this day.</p>'}</section>` : '<p class="note">Tap a day to see what you spent.</p>'}`;
}
document.addEventListener('click', e => { const t = e.target.closest && e.target.closest('[data-scday],[data-scoff]'); if (!t) return; if (t.dataset.scday) state.scDay = state.scDay === t.dataset.scday ? null : t.dataset.scday; else { state.scOff = Math.min(0, (state.scOff || 0) + Number(t.dataset.scoff)); state.scDay = null; } render(); });
TITLES.spendcal = 'Spending calendar'; NAV_OF.spendcal = 'money';

// ---- top shops: where the money goes most
function shopName(t) { const p = upiParts(t.Details).payee || ''; let s = p.replace(/\s+/g, ' ').trim(); const d = String(t.Details || '');
  const known = [[/swiggy|instamart/i, 'Swiggy'], [/zomato/i, 'Zomato'], [/zepto/i, 'Zepto'], [/blinkit/i, 'Blinkit'], [/amazon|amzn/i, 'Amazon'], [/flipkart/i, 'Flipkart'], [/hungerbo/i, 'HungerBox'], [/apollo/i, 'Apollo Pharmacy'], [/netflix/i, 'Netflix'], [/irctc/i, 'IRCTC'], [/uber/i, 'Uber'], [/ola\b/i, 'Ola'], [/rapido/i, 'Rapido'], [/pvr|inox/i, 'PVR INOX'], [/hdfc lif/i, 'HDFC Life'], [/bigbasket/i, 'BigBasket'], [/dmart/i, 'DMart']];
  const k = known.find(([re]) => re.test(d)); if (k) return k[1]; return s ? s.replace(/\b\w/g, c => c.toUpperCase()).slice(0, 24) : (t.Category || 'Other'); }
function viewShops() {
  const now = new Date(), ym = ymKey(now), pm = ymKey(new Date(now.getFullYear(), now.getMonth() - 1, 1)), from3 = ymKey(new Date(now.getFullYear(), now.getMonth() - 3, 1));
  const g = {}; for (const t of allTx()) { if (t.Type !== 'Expenses' || STREAK_SKIP.test(t.Category || '') || /Cash|Transfer/i.test(t.Category || '')) continue; const m2 = String(t.Date).slice(0, 7); if (m2 < from3) continue;
    const k = shopName(t), o = g[k] || (g[k] = { now: 0, prev: 0, q: 0, n: 0, cat: t.Category }); const a = spendAmt(t); if (m2 === ym) o.now += a; if (m2 === pm) o.prev += a; if (m2 < ym) o.q += a; o.n++; }
  for (const x of csAll()) { const m2 = String(x.date).slice(0, 7); if (m2 < from3) continue; const k = (x.note || x.category).replace(/\b\w/g, c => c.toUpperCase()).slice(0, 24), o = g[k] || (g[k] = { now: 0, prev: 0, q: 0, n: 0, cat: x.category }); const a = Number(x.amount); if (m2 === ym) o.now += a; if (m2 === pm) o.prev += a; if (m2 < ym) o.q += a; o.n++; }
  const span = 3 + now.getDate() / new Date(now.getFullYear(), now.getMonth() + 1, 0).getDate(), rows = Object.entries(g).map(([k, o]) => ({ k, ...o, yr: (o.q + o.now) / span * 12 })).filter(r => r.now + r.q > 0).sort((p, q) => (q.now + q.q / 3) - (p.now + p.q / 3)).slice(0, 15);
  return `<section class="sec box"><div class="sec-h"><h3>Where your money goes</h3><span class="small muted">${MON[now.getMonth()]} vs ${MON[(now.getMonth() + 11) % 12]}</span></div>
    ${rows.map(r => { const up = r.prev ? (r.now - r.prev) / r.prev : null; return `<div class="kv"><span>${esc(r.k)}<br><span class="small muted">${esc(r.cat || '')} · about ${inr(Math.round(r.yr / 100) * 100)} a year</span></span><span style="text-align:right"><b class="num">${inr(r.now)}</b><br><span class="small ${up == null ? 'muted' : up > 0.1 ? 'bad' : up < -0.1 ? 'good' : 'muted'}">${r.prev ? `last month ${inr(r.prev)}` : r.now ? 'new this month' : 'none last month'}</span></span></div>`; }).join('') || '<p class="small muted">Not enough spending yet.</p>'}
    <p class="small muted" style="margin:6px 0 0">“A year” = your average over the last 3 months and this month, × 12. Rent, EMIs, card bills, insurance, investments, cash and transfers are left out.</p></section>`;
}
TITLES.shops = 'Top shops'; NAV_OF.shops = 'money';
SUBNAV.money = SUBNAV.money.concat([['spendcal', 'Calendar'], ['shops', 'Top shops']]);

// ---- days to salary: does the money in the bank last till payday?
function salaryMeter() {
  const sal = allTx().filter(t => t.Type === 'Income' && /Employment|Salary/i.test(t.Category || '')).map(t => String(t.Date).slice(0, 10)).sort(), last = sal[sal.length - 1]; if (!last) return null;
  const ld = pDate(last), today = dayOnly(new Date()); let next = new Date(ld.getFullYear(), ld.getMonth() + 1, Math.min(ld.getDate(), new Date(ld.getFullYear(), ld.getMonth() + 2, 0).getDate()));
  while (next < today) next = new Date(next.getFullYear(), next.getMonth() + 1, next.getDate());
  const days = Math.max(0, Math.round((next - today) / dayMs)), cash = bankAccounts().filter(a => a.type === 'Bank' && !/joint|emergency/i.test(a.name)).reduce((a, x) => a + (Number(x.bal) || 0), 0);
  let due = 0; try { const add = (y, m) => payEvents(y, m).forEach(ev => { const d = new Date(y, m, ev.d); if (d >= today && d < next && ev.amt > 0 && ev.kind !== 'in') due += ev.amt; }); add(today.getFullYear(), today.getMonth()); if (next.getMonth() !== today.getMonth()) add(next.getFullYear(), next.getMonth()); } catch (e) {}
  const left = cash - due; return { next, days, cash, due, left, perDay: days ? left / days : left };
}
function salaryMeterCard() {
  const s = salaryMeter(); if (!s) return ''; const ok = s.left >= 0;
  return `<button class="strip" data-gotab="paycal"><span class="strip-i">${ok ? '🗓' : '⚠️'}</span><span class="strip-t"><span>${s.days === 0 ? 'Salary due today' : `${s.days} day${s.days === 1 ? '' : 's'} to salary`}<br><span class="small muted">bank ${inr(s.cash)} − due before then ${inr(s.due)} = ${ok ? `${inr(s.left)} (${inr(Math.max(0, s.perDay))}/day)` : `<span class="bad">short by ${inr(-s.left)}</span>`}</span></span></span><span class="chev">›</span></button>`;
}
HOME_PARTS.splice(1, 0, ['salary', 'Days to salary']);

// ---- refund tracker (app/refunds.json; reminder after 7 days on Home and by phone push)
function viewRefunds() {
  const L = state.docs.refunds || [], open = L.filter(r => !r.got), done = L.filter(r => r.got), today = dayOnly(new Date());
  const age = r => Math.round((today - pDate(r.date)) / dayMs);
  return `<section class="hero"><p class="hero-k" style="margin-top:0">Refunds you’re waiting for</p><h2 class="hero-v num">${inr(open.reduce((a, r) => a + (Number(r.amount) || 0), 0))}</h2><p class="hero-s" style="margin:-6px 0 0">${open.length} open${open.filter(r => age(r) >= 7).length ? ` · <span class="warn">${open.filter(r => age(r) >= 7).length} over 7 days</span>` : ''}</p></section>
    ${open.length ? `<section class="sec box">${open.map(r => `<div class="kv" style="align-items:center"><span>${esc(r.what)}<br><span class="small ${age(r) >= 7 ? 'warn' : 'muted'}">${esc(r.shop || '')}${r.shop ? ' · ' : ''}${age(r)} day${age(r) === 1 ? '' : 's'} ago${r.note ? ' · ' + esc(r.note) : ''}</span></span><span style="text-align:right"><b class="num">${inr(r.amount)}</b><br><button class="linkbtn" data-rfgot="${esc(r.id)}">Got it ✓</button> · <button class="linkbtn" data-rfdel="${esc(r.id)}">✕</button></span></div>`).join('')}</section>` : ''}
    <section class="sec box"><div class="sec-h"><h3>Add a refund</h3></div>
      <label class="f" for="rf-what">What</label><input class="inp" id="rf-what" placeholder="e.g. Shoes return, cancelled order">
      <div class="row2"><div><label class="f" for="rf-amt">Amount (₹)</label><input class="inp num" id="rf-amt" inputmode="decimal"></div><div><label class="f" for="rf-shop">From</label><input class="inp" id="rf-shop" placeholder="Amazon, Myntra…"></div></div>
      <div class="row2"><div><label class="f" for="rf-date">Returned on</label><input class="inp" id="rf-date" type="date" value="${isoToday()}" max="${isoToday()}"></div><div><label class="f" for="rf-note">Note</label><input class="inp" id="rf-note" placeholder="order no., card…"></div></div>
      <button class="primary" id="rf-save">Add</button></section>
    ${done.length ? `<details class="goal-more"><summary>Received (${done.length})</summary>${done.slice(-10).reverse().map(r => `<div class="kv"><span>${esc(r.what)}<br><span class="small muted">back ${esc(fDay(pDate(r.got)))}</span></span><span class="num">${inr(r.amount)}</span></div>`).join('')}</details>` : ''}
    <p class="note">You get a reminder on Home and on your phone when a refund isn’t back after 7 days.</p>`;
}
document.addEventListener('click', async e => {
  const t = e.target; if (!t || !t.closest) return; const L = state.docs.refunds || (state.docs.refunds = []);
  const save = async (msg, before) => { try { await saveDoc('refunds', msg); toast('Saved'); } catch (err) { state.docs.refunds = before; toast(err.message || 'Couldn’t reach GitHub'); } render(); };
  if (t.id === 'rf-save') { const what = document.getElementById('rf-what').value.trim(), amount = numOf(document.getElementById('rf-amt').value); if (!what || !(amount > 0)) { toast('Type what and how much'); return; }
    const before = JSON.parse(JSON.stringify(L)); L.push({ id: uid('rf'), what, amount: Math.round(amount * 100) / 100, shop: document.getElementById('rf-shop').value.trim(), date: document.getElementById('rf-date').value || isoToday(), note: document.getElementById('rf-note').value.trim() }); await save('Refund added', before); return; }
  const g = t.closest('[data-rfgot]'); if (g) { const before = JSON.parse(JSON.stringify(L)), r = L.find(x => x.id === g.dataset.rfgot); if (r) r.got = isoToday(); await save('Refund received', before); return; }
  const d = t.closest('[data-rfdel]'); if (d) { if (!confirmInline(d)) { d.textContent = 'Delete?'; return; } const before = JSON.parse(JSON.stringify(L)); state.docs.refunds = L.filter(x => x.id !== d.dataset.rfdel); await save('Refund removed', before); }
});
TITLES.refunds = 'Refund tracker'; NAV_OF.refunds = 'money';

// ---- FD / RD tracker (app/deposits.json) – value today and at maturity; counted in net worth
function depMaturity(x) {                               // quarterly compounding, the usual for Indian bank FDs / RDs
  const r = (Number(x.rate) || 0) / 100, mths = Number(x.months) || 0;
  if (x.kind === 'RD') { let v = 0; const m = Number(x.monthly) || 0; for (let i = 0; i < mths; i++) v += m * Math.pow(1 + r / 4, (mths - i) / 3); return Math.round(v); }
  return Math.round((Number(x.amount) || 0) * Math.pow(1 + r / 4, mths / 3));
}
function depEnd(x) { const s = pDate(x.start); return s ? new Date(s.getFullYear(), s.getMonth() + (Number(x.months) || 0), s.getDate()) : null; }
function depNow(x) {
  const s = pDate(x.start), e = depEnd(x); if (!s || !e) return 0; const r = (Number(x.rate) || 0) / 100, today = dayOnly(new Date());
  if (today >= e) return depMaturity(x); const el = Math.max(0, (today - s) / dayMs / 30.44);
  if (x.kind === 'RD') { const paid = Math.min(Number(x.months) || 0, Math.floor(el) + 1), m = Number(x.monthly) || 0; let v = 0; for (let i = 0; i < paid; i++) v += m * Math.pow(1 + r / 4, Math.max(0, el - i) / 3); return Math.round(v); }
  return Math.round((Number(x.amount) || 0) * Math.pow(1 + r / 4, el / 3));
}
function viewDeposits() {
  const L = (state.docs.deposits || []).filter(x => !x.closed), today = dayOnly(new Date()), ed = state.depEdit;
  const now = L.reduce((a, x) => a + depNow(x), 0), mat = L.reduce((a, x) => a + depMaturity(x), 0);
  return `<section class="hero"><p class="hero-k" style="margin-top:0">FDs & RDs</p><h2 class="hero-v num">${inr(now)}</h2><p class="hero-s" style="margin:-6px 0 0">worth today · ${inr(mat)} at maturity · counted in net worth</p></section>
    ${L.length ? `<section class="sec box">${L.sort((p, q) => depEnd(p) - depEnd(q)).map(x => { const e = depEnd(x), k = Math.round((e - today) / dayMs);
      return `<div class="kv" style="align-items:flex-start"><span>${esc(x.bank)} ${x.kind}<br><span class="small muted">${x.kind === 'RD' ? inr(x.monthly) + '/month' : inr(x.amount)} · ${x.rate}% · ${x.months} months</span><br><span class="small"><button class="linkbtn" data-depedit="${esc(x.id)}">Edit</button>${k <= 0 ? ` · <button class="linkbtn" data-depclose="${esc(x.id)}">Matured – remove</button>` : ''}</span></span>
        <span style="text-align:right"><b class="num">${inr(depNow(x))}</b><br><span class="small ${k <= 30 ? 'warn' : 'muted'}">${k <= 0 ? 'matured' : 'matures ' + esc(fDay(e))}</span><br><span class="small muted">→ ${inr(depMaturity(x))}</span></span></div>`; }).join('')}</section>` : ''}
    <section class="sec box"><div class="sec-h"><h3>${ed ? 'Edit deposit' : 'Add an FD or RD'}</h3></div>
      <div class="row2"><div><label class="f" for="fd-kind">Type</label><select class="inp" id="fd-kind"><option ${ed && ed.kind === 'RD' ? '' : 'selected'}>FD</option><option ${ed && ed.kind === 'RD' ? 'selected' : ''}>RD</option></select></div><div><label class="f" for="fd-bank">Bank</label><input class="inp" id="fd-bank" value="${esc(ed ? ed.bank : '')}" placeholder="SBI, IDFC…"></div></div>
      <div class="row2"><div><label class="f" for="fd-amt">Amount (FD) / per month (RD) ₹</label><input class="inp num" id="fd-amt" inputmode="numeric" value="${ed ? (ed.kind === 'RD' ? ed.monthly : ed.amount) : ''}"></div><div><label class="f" for="fd-rate">Interest %</label><input class="inp num" id="fd-rate" inputmode="decimal" value="${ed ? ed.rate : ''}"></div></div>
      <div class="row2"><div><label class="f" for="fd-start">Started</label><input class="inp" id="fd-start" type="date" value="${esc(ed ? ed.start : isoToday())}"></div><div><label class="f" for="fd-months">Months</label><input class="inp num" id="fd-months" inputmode="numeric" value="${ed ? ed.months : 12}"></div></div>
      <button class="primary" id="fd-save">${ed ? 'Save changes' : 'Add'}</button>${ed ? `<button class="secondary" id="fd-cancel">Cancel</button><button class="linkbtn bad" id="fd-del" style="margin-top:8px">Delete</button>` : ''}</section>
    <p class="note">Value today assumes quarterly compounding (most bank FDs/RDs). You get a reminder 30 and 7 days before each matures.</p>`;
}
document.addEventListener('click', async e => {
  const t = e.target; if (!t || !t.closest) return; const L = state.docs.deposits || (state.docs.deposits = []);
  const save = async (msg, before) => { try { await saveDoc('deposits', msg); toast('Saved'); } catch (err) { state.docs.deposits = before; toast(err.message || 'Couldn’t reach GitHub'); } render(); };
  const ed = t.closest('[data-depedit]'); if (ed) { state.depEdit = { ...L.find(x => x.id === ed.dataset.depedit) }; render(); setTimeout(() => document.getElementById('fd-bank').scrollIntoView({ block: 'center' }), 50); return; }
  if (t.id === 'fd-cancel') { state.depEdit = null; render(); return; }
  const cl = t.closest('[data-depclose]'); if (cl) { const before = JSON.parse(JSON.stringify(L)), x = L.find(y => y.id === cl.dataset.depclose); if (x) x.closed = isoToday(); await save('Deposit matured', before); return; }
  if (t.id === 'fd-del' && state.depEdit) { if (!confirmInline(t)) { t.textContent = 'Delete? Tap again'; return; } const before = JSON.parse(JSON.stringify(L)); state.docs.deposits = L.filter(x => x.id !== state.depEdit.id); state.depEdit = null; await save('Deposit deleted', before); return; }
  if (t.id === 'fd-save') { const kind = document.getElementById('fd-kind').value, amt = Math.round(numOf(document.getElementById('fd-amt').value)), rate = numOf(document.getElementById('fd-rate').value), months = Math.round(numOf(document.getElementById('fd-months').value));
    if (!(amt > 0) || !(rate > 0) || !(months > 0)) { toast('Fill amount, interest and months'); return; }
    const before = JSON.parse(JSON.stringify(L)), vals = { kind, bank: document.getElementById('fd-bank').value.trim() || 'Bank', rate, months, start: document.getElementById('fd-start').value || isoToday(), ...(kind === 'RD' ? { monthly: amt, amount: undefined } : { amount: amt, monthly: undefined }) };
    if (state.depEdit) Object.assign(L.find(x => x.id === state.depEdit.id) || {}, vals); else L.push({ id: uid('dp'), ...vals }); state.depEdit = null; await save('Deposit', before); }
});
TITLES.deposits = 'FDs & RDs'; NAV_OF.deposits = 'worth';
SUBNAV.worth = SUBNAV.worth.slice(0, 3).concat([['deposits', 'FDs & RDs']], SUBNAV.worth.slice(3));
worthNow = (orig => function () { const w = orig(), v = (state.docs.deposits || []).filter(x => !x.closed).reduce((a, x) => a + depNow(x), 0); if (!v) return w;
  const have = w.have.slice(), i = have.findIndex(r => r.k === 'fd'); if (i >= 0) have[i] = { ...have[i], v: have[i].v + v, tab: 'deposits' }; else have.push({ k: 'fd', name: 'FDs & RDs', v, tab: 'deposits' });
  return { ...w, have, total: w.total + v, net: w.net + v }; })(worthNow);

homeAlerts2 = (orig => function () { const l = orig(), today = dayOnly(new Date());
  (state.docs.refunds || []).filter(r => !r.got && (today - pDate(r.date)) / dayMs >= 7).slice(0, 2).forEach(r => l.push(['warn', `↩️ Refund not back yet: <b>${esc(r.what)}</b> ${inr(r.amount)} (${Math.round((today - pDate(r.date)) / dayMs)} days) <button class="linkbtn" data-gotab="refunds">Open ›</button>`]));
  (state.docs.deposits || []).filter(x => !x.closed).forEach(x => { const k = Math.round((depEnd(x) - today) / dayMs); if (k >= 0 && k <= 30) l.push(['info', `🏦 ${esc(x.bank)} ${x.kind} matures ${k === 0 ? 'today' : `in ${k} days`} – ${inr(depMaturity(x))} <button class="linkbtn" data-gotab="deposits">Open ›</button>`]); });
  return l; })(homeAlerts2);
{ const m3 = viewMore; viewMore = function () { return m3().replace(/(<h3>Everyday<\/h3><\/div><div class="group">)/, `$1<button class="navrow" data-gotab="refunds"><span aria-hidden="true">↩️</span><span class="nt">Refund tracker<br><span class="small muted">returns you’re waiting on</span></span><span class="chev">›</span></button>`); }; }

/* ======================================================================
   Start-up – kept at the very END so every screen, list and help text above is defined before the first draw
   ====================================================================== */
{ const h = location.hash.slice(1); if (h && h !== 'sheet' && (TITLES[h] || h === 'more') && state.cfg) state.tab = h; }
applyTheme(); document.addEventListener('visibilitychange', () => { if (!document.hidden) applyTheme(); });
handleShared();
handleSharedImage();
handleFamilyLink();
if (location.hash === '#cardspend' && state.cfg) { history.replaceState(null, '', location.pathname); setTimeout(openCardSpend, 300); }
if (location.hash === '#voice' && state.cfg) { history.replaceState(null, '', location.pathname); state.tab = 'add'; setTimeout(() => { if (voiceSupported()) startVoice(); }, 600); }
if (navigator.storage && navigator.storage.persist) navigator.storage.persisted().then(v => v || navigator.storage.persist()).then(v => { state.storageSafe = !!v; }).catch(() => {});
if (window.matchMedia) matchMedia('(prefers-color-scheme: light)').addEventListener?.('change', applyTheme);
render();
if (lockCfg()) showLock();
if (state.cfg) sync();

/* redraw the screen while a number is typed (after a short pause), keeping the cursor in the same box */
function liveType(id, apply, wait = 450) {
  const el = document.getElementById(id); if (!el) return;
  el.oninput = () => { clearTimeout(state.ltT); state.ltT = setTimeout(() => { const pos = el.selectionStart; apply(el.value); const y = window.scrollY; render(); window.scrollTo(0, y);
    const n2 = document.getElementById(id); if (n2) { n2.focus(); try { n2.setSelectionRange(pos, pos); } catch (e) {} } }, wait); };
}
const numOf = v => Number(String(v).replace(/[,₹\s]/g, '')) || 0;

/* Retirement path drawn from the slider values (redrawn live): money growing until retirement, then spent until the last year */
function retirePathChart(x, b) {
  const r = retirePlan(x, b), w = worthNow(), hv = k => (w.have.find(q => q.k === k) || {}).v || 0;
  let pot = hv('mf') + hv('st'), epf = b.epfToday || 0; const ages = [], have = [], need = [], yr0 = new Date().getFullYear(), useG = state.rtGoals !== false;
  const goals = useG ? appGoalsOut() : [], out = {}; state.rtShort = 0; goals.forEach(g => { out[g.year] = (out[g.year] || 0) + g.cost; });
  for (let a = x.age, y = 0; a <= x.until; a++, y++) {
    if (out[yr0 + y]) { const take = Math.min(out[yr0 + y], Math.max(0, pot)); pot -= take; if (out[yr0 + y] > take) state.rtShort = (state.rtShort || 0) + out[yr0 + y] - take; }   // goals paid from this money (what it can't cover needs a loan / other savings)
    ages.push(String(a)); have.push(Math.max(0, pot + epf));
    if (a < x.retire) { pot = pot * (1 + x.rb) + (x.invest || 0) * 12 * Math.pow(1 + x.step, y); epf = epf * (1 + b.epfRate) + (b.epfMonthly || 0) * 12; need.push(null); }
    else { const spend = r.costR * 12 * Math.pow(1 + x.inf, a - x.retire); pot = (pot + epf) * (1 + x.ra) - spend; epf = 0; need.push(null); }
  }
  const atR = have[Math.max(0, x.retire - x.age)]; state.rtAtR = atR; const ok = atR >= r.corpus, lastsTo = (() => { const i = have.findIndex((v, k) => k > x.retire - x.age && v <= 0); return i < 0 ? x.until : x.age + i; })();
  const proj = {}; tbl('AppProjection').forEach(q => { const a = n(q.Age); if (isFinite(a)) proj[a] = n(q.NetWorth); });
  const ex = ages.map(a => proj[Number(a)] != null && isFinite(proj[Number(a)]) ? proj[Number(a)] : null), hasEx = ex.some(v => v != null);
  const line = cLine([['Your money (this screen)', have, ok ? 'var(--good)' : 'var(--warn)'], ['Needed at ' + x.retire, ages.map((a, i) => i <= x.retire - x.age ? r.corpus : null), '#9aa7b8', true]], ages);
  const gl = goals.length ? `<label class="tick" style="font-size:12px"><input type="checkbox" id="rt-goals" ${useG ? 'checked' : ''}> Pay goals from this money: ${goals.map(g => `${esc(g.short)} ${cr(g.cost)} (${g.year})`).join(' · ')}</label>` : (state.rtGoals === false ? '<label class="tick" style="font-size:12px"><input type="checkbox" id="rt-goals"> Pay goals (car, house, baby, education) from this money</label>' : '');
  return cbox('Your path with these settings', line + gl, `At ${x.retire}: ${cr(atR)} against ${cr(r.corpus)} needed – ${ok ? `<span class="good">enough</span>` : `<span class="bad">short by ${cr(r.corpus - atR)}</span>`}. ${lastsTo < x.until ? `<span class="bad">Money runs out around age ${lastsTo}.</span>` : `Lasts until ${x.until}.`}${state.rtShort > 0 ? ` <span class="warn">Goals need ${cr(state.rtShort)} more than this money has at the time (a loan or other savings).</span>` : ''} Moves as you slide.`);
}

/* the goals table in Excel's Goal Planner (car, house, baby, education – not the emergency fund or retirement itself) */
function excelGoals() {
  const sh = sheetList().find(q => q.name === 'Goal Planner'); if (!sh) return [];
  const i = sh.rows.findIndex(r => String(r.c[0]).trim() === 'Goal' && /Target year/i.test(String(r.c[1]))); if (i < 0) return [];
  const out = []; for (const r of sh.rows.slice(i + 1)) { const nm = String(r.c[0] || '').trim(); if (!nm || /^Total/i.test(nm)) break;
    if (/emergency|retirement/i.test(nm)) continue; const y = Number(r.c[1]), cost = num(r.c[4]) || 0; if (y && cost > 0) out.push({ name: nm, short: nm.replace(/\s*[(–-].*$/, '').replace(/ down payment/i, '').trim(), year: y, cost }); }
  return out;
}
document.addEventListener('change', e => { if (e.target && e.target.id === 'rt-goals') { state.rtGoals = e.target.checked; const t = state.retireTry, rp = document.getElementById('rt-path'); if (rp && t) rp.innerHTML = retirePathChart(t.x, t.b); const e2 = state.retireEdit, rp2 = document.getElementById('rp-path'); if (rp2 && e2) rp2.innerHTML = retirePathChart(e2.x, e2.b); } });

/* ======================================================================
   Card due date repeats on the same day each month: paid (or passed) → clear what was owed, move to next month
   ====================================================================== */
function ymdOf(d) { return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`; }
function cardDueDay(c) { const n2 = Number(c.dueDay); if (n2 >= 1 && n2 <= 31) return n2; const d = pDate(c.dueDate); return d ? d.getDate() : null; }
function cardDueIn(y, m, day) { return new Date(y, m, Math.min(day, new Date(y, m + 1, 0).getDate())); }
function cardNextDue(c) {
  const day = cardDueDay(c); if (!day) return null; const t = dayOnly(new Date());
  let d = cardDueIn(t.getFullYear(), t.getMonth(), day);
  if (d < t || c.paidFor === ymKey(d)) d = cardDueIn(d.getFullYear(), d.getMonth() + 1, day);     // passed, or already paid → next month
  if (c.paidFor === ymKey(d)) d = cardDueIn(d.getFullYear(), d.getMonth() + 1, day);
  return d;
}
function cardMarkPaid(c) { const d = cardNextDue(c); if (!d) return; c.paidFor = ymKey(d); c.outstanding = 0; c.minDue = null; c.lastPaid = c.lastPaid || isoToday(); c.dueDate = ymdOf(cardNextDue(c)); c.updated = isoToday(); }
/* run when the cards screen opens: any bill whose date has passed is treated as paid (you pay before the due date) */
async function cardsRollDue() {
  const list = state.docs.ccards || []; let changed = 0; const t = dayOnly(new Date());
  for (const c of list) { if (!cardDueDay(c)) continue; const old = pDate(c.dueDate), next = ymdOf(cardNextDue(c));
    if (old && old < t) { c.outstanding = 0; c.minDue = null; c.paidFor = c.paidFor && c.paidFor > ymKey(old) ? c.paidFor : ymKey(old); }
    if (c.dueDate !== next) { c.dueDate = next; changed++; } }
  if (changed && !state.ccRolling) { state.ccRolling = true; try { await saveDoc('ccards', `Cards: next due dates (${changed})`); } catch (e) {} state.ccRolling = false; if (state.tab === 'ccards') render(); }
}
document.addEventListener('click', async e => { const b = e.target && e.target.closest && e.target.closest('[data-cc-paid]'); if (!b) return;
  const list = state.docs.ccards || [], c = list[Number(b.dataset.ccPaid)]; if (!c) return; const before = JSON.stringify(c); cardMarkPaid(c); render();
  try { await saveDoc('ccards', `Card paid: ${c.name}`); toast(`${c.name}: paid – next due ${fDay(pDate(c.dueDate))}`); } catch (err) { Object.assign(c, JSON.parse(before)); toast(err.message || 'Couldn’t reach GitHub'); render(); } });
