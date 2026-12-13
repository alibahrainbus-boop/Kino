import { readWorkbook, toDoc, norm } from './xlsx-import.js';

// ---------- basics ----------
const FILE = 'on-my-list.json';
const K = { doc: 'oml.doc', cache: 'oml.cache', sync: 'oml.sync' };
const $ = (s, r = document) => r.querySelector(s);
const esc = v => String(v ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const store = {
  get(k) { try { return JSON.parse(localStorage.getItem(k)); } catch { return null; } },
  set(k, v) { try { localStorage.setItem(k, JSON.stringify(v)); } catch { /* storage full or blocked */ } },
  del(k) { try { localStorage.removeItem(k); } catch { } },
};
const sleep = ms => new Promise(r => setTimeout(r, ms));
const pad = n => String(n).padStart(2, '0');
const MON = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
const MONTH_LONG = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
const today = () => { const d = new Date(); return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`; };
const thisMonth = () => today().slice(0, 7);
const fmtDate = s => { if (!s) return ''; const [y, m, d] = s.split('-').map(Number); return d ? `${d} ${MON[m - 1]} ${y}` : `${MONTH_LONG[m - 1]} ${y}`; };
const fmtMonth = s => s ? `${MONTH_LONG[+s.slice(5, 7) - 1]} ${s.slice(0, 4)}` : '';
const daysUntil = s => { const [y, m, d] = s.split('-').map(Number); const t = new Date(); t.setHours(0, 0, 0, 0); return Math.round((new Date(y, m - 1, d) - t) / 864e5); };
const inDays = n => n === 0 ? 'today' : n === 1 ? 'tomorrow' : n < 0 ? `${-n} days ago` : n < 60 ? `in ${n} days` : `in ${Math.round(n / 30.4)} months`;
const S = n => 'S' + pad(n || 1);
const uid = () => Date.now().toString(36) + Math.random().toString(36).slice(2, 7);
const rate = r => r == null ? '–' : (Math.round(r * 10) / 10).toFixed(1);

let doc = store.get(K.doc);
let cache = store.get(K.cache) || {};
let sync = store.get(K.sync) || {};
const empty = () => ({ v: 1, updatedAt: 0, shows: {}, log: {} });

const shows = () => Object.values(doc?.shows || {}).filter(s => !s.del);
const logs = () => Object.values(doc?.log || {}).filter(l => !l.del);
const logsOf = sid => logs().filter(l => l.sid === sid).sort((a, b) => a.s - b.s || a.date.localeCompare(b.date));
const lastDone = sid => logsOf(sid).reduce((m, l) => Math.max(m, l.s), doc?.shows[sid]?.seen || 0);
const firstDate = sid => logsOf(sid).reduce((m, l) => (!m || l.date < m ? l.date : m), null);

function touch(o) { o.mt = Date.now(); doc.updatedAt = o.mt; }
function save(quiet) { store.set(K.doc, doc); schedulePush(); if (!quiet) render(); }
function setShow(sid, patch) { const s = doc.shows[sid]; Object.assign(s, patch); touch(s); save(); }

// ---------- what's the status of a show? ----------
// Uses cached TVmaze data: which season is next for you, and has it aired yet?
function info(s) {
  const done = lastDone(s.sid);
  const want = ['watching', 'next', 'later'].includes(s.state) ? (s.season || done + 1) : done + 1;
  const c = s.tvId && cache[s.tvId];
  if (!s.tvId) return { kind: 'nomatch', want, done };
  if (!c) return { kind: 'unknown', want, done };
  const t = today();
  const seasons = c.seasons.filter(x => x[0] > 0);
  const ns = seasons.find(x => x[0] === want);
  const lastSeason = seasons.reduce((m, x) => Math.max(m, x[0]), 0);
  const aired = seasons.filter(x => x[1] && x[1] <= t).map(x => x[0]);
  const behind = aired.filter(n => n > done).length;
  if (ns && ns[1] && ns[1] <= t) return { kind: 'out', want, done, behind, airing: !!(ns[2] && ns[2] >= t), finale: ns[2], premiere: ns[1], eps: ns[3] };
  if (ns && ns[1]) return { kind: 'soon', want, done, date: ns[1] };
  if (c.next && c.next.s >= want && c.next.date) return { kind: 'soon', want, done, date: c.next.date };
  if (ns) return { kind: 'announced', want, done };
  if (c.status === 'Ended') return { kind: 'ended', want, done, lastSeason };
  if (c.status === 'In Development') return { kind: 'dev', want, done };
  return { kind: 'waiting', want, done, status: c.status };
}
function statusText(s, i = info(s)) {
  switch (i.kind) {
    case 'out': return i.airing ? `${S(i.want)} airing now · finale ${fmtDate(i.finale)}` : `${S(i.want)} is out${i.behind > 1 ? ` · ${i.behind} seasons to catch up` : ''}`;
    case 'soon': return `${S(i.want)} ${daysUntil(i.date) < 0 ? 'started' : 'premieres'} ${fmtDate(i.date)}`;
    case 'announced': return `${S(i.want)} announced · no date yet`;
    case 'ended': return 'Ended or cancelled';
    case 'dev': return 'Next season in development';
    case 'waiting': return i.status === 'To Be Determined' ? 'Not renewed yet · waiting for news' : 'Still running · next season not announced';
    case 'nomatch': return 'Not linked to TVmaze yet';
    default: return 'Checking…';
  }
}

function shortStatus(s) {
  const i = info(s);
  if (i.kind === 'out') return [i.airing ? 'Airing now' : 'Available now', net(s)].filter(Boolean).join(' · ');
  return statusText(s, i);
}

// ---------- TVmaze (free TV database, includes IMDb ids) ----------
const TM = 'https://api.tvmaze.com';
let tmQueue = Promise.resolve(), tmLast = 0;
function tm(path) {
  const run = tmQueue.then(async () => {
    for (let i = 0; i < 5; i++) {
      const wait = tmLast + 550 - Date.now();
      if (wait > 0) await sleep(wait);
      tmLast = Date.now();
      const r = await fetch(TM + path);
      if (r.status === 429) { await sleep(2500 * (i + 1)); continue; }
      if (r.status === 404) return null;
      if (!r.ok) throw new Error('TVmaze error ' + r.status);
      return r.json();
    }
    throw new Error('TVmaze is busy, try again in a minute.');
  });
  tmQueue = run.catch(() => { });
  return run;
}
const strip = h => h ? (new DOMParser().parseFromString(h, 'text/html').body.textContent || '').trim() : '';
function slim(j) {
  const e = j._embedded || {}, n = e.nextepisode;
  return {
    id: j.id, name: j.name, imdb: j.externals?.imdb || null, img: j.image?.medium || null,
    net: (j.network || j.webChannel)?.name || '', status: j.status, premiered: j.premiered, ended: j.ended,
    genres: j.genres || [], sum: strip(j.summary).slice(0, 700), url: j.url,
    seasons: (e.seasons || []).map(s => [s.number, s.premiereDate, s.endDate, s.episodeOrder]),
    next: n ? { s: n.season, e: n.number, date: n.airdate } : null, checked: Date.now(),
  };
}
async function fetchDetails(s) {
  const j = await tm(`/shows/${s.tvId}?embed[]=seasons&embed[]=nextepisode`);
  if (!j) return;
  const c = cache[s.tvId] = slim(j);
  store.set(K.cache, cache);
  const patch = {};
  if (c.name !== s.name) patch.name = c.name;
  if (c.img !== s.img) patch.img = c.img;
  if (c.imdb !== s.imdb) patch.imdb = c.imdb;
  if (s.state === 'tracking' && info(s).kind === 'ended') patch.state = 'done';
  if (Object.keys(patch).length) { Object.assign(s, patch); touch(s); save(true); }
}
const netMatch = (hint, net) => {
  const h = norm(hint), n = norm(net);
  if (!h || !n) return false;
  return n.includes(h) || h.includes(n) || (h === 'amazon' && n.includes('prime'));
};
async function autoMatch(s) {
  const q = s.q || s.name, qn = norm(q);
  const first = firstDate(s.sid);
  const res = (await tm('/search/shows?q=' + encodeURIComponent(q))) || [];
  res.forEach((r, i) => {
    const c = r.show, py = c.premiered ? +c.premiered.slice(0, 4) : null;
    let sc = 10 - i * 1.5;
    if (norm(c.name) === qn) sc += 4;
    if (netMatch(s.hint, (c.network || c.webChannel)?.name)) sc += 6;
    if (py && first && py > +first.slice(0, 4)) sc -= 12;
    if (c.image) sc += 1;
    r.sc = sc;
  });
  res.sort((a, b) => b.sc - a.sc);
  const best = res[0];
  if (!best) { s.matched = 'none'; touch(s); return; }
  const sure = (res.length === 1 || best.sc - res[1].sc >= 4) &&
    (norm(best.show.name) === qn || netMatch(s.hint, (best.show.network || best.show.webChannel)?.name));
  Object.assign(s, { tvId: best.show.id, name: best.show.name, imdb: best.show.externals?.imdb || null, img: best.show.image?.medium || null, matched: sure ? 'auto' : 'check' });
  touch(s);
}

// Background job: link shows to TVmaze, then refresh season info.
let working = false;
async function work(force = false) {
  if (working || !doc) return;
  working = true;
  try {
    const toMatch = shows().filter(s => !s.tvId && s.matched !== 'none');
    let i = 0;
    for (const s of toMatch) {
      status.work = `Finding posters ${++i} of ${toMatch.length}`; paintStatus();
      await autoMatch(s);
      if (i % 10 === 0) save();
    }
    if (toMatch.length) save();
    const maxAge = 20 * 3600e3;
    const toRefresh = shows().filter(s => s.tvId && s.state !== 'dropped' &&
      (!cache[s.tvId] || (s.state !== 'done' && (force || Date.now() - cache[s.tvId].checked > maxAge))));
    i = 0;
    for (const s of toRefresh) {
      status.work = `Checking for new seasons ${++i} of ${toRefresh.length}`; paintStatus();
      await fetchDetails(s);
      if (i % 12 === 0) render();
    }
    status.err = '';
  } catch (e) {
    status.err = navigator.onLine === false ? 'Offline. Show info will update when you reconnect.'
      : e instanceof TypeError ? "Couldn't reach TVmaze right now. It will try again next time you open the app." : e.message;
  } finally {
    working = false; status.work = ''; render();
  }
}

// ---------- GitHub Gist sync ----------
async function gh(path, opt = {}) {
  const r = await fetch('https://api.github.com' + path, {
    method: opt.method || 'GET', cache: 'no-store',
    headers: { Authorization: 'Bearer ' + sync.token, Accept: 'application/vnd.github+json', ...(opt.body ? { 'Content-Type': 'application/json' } : {}) },
    body: opt.body && JSON.stringify(opt.body),
  });
  if (r.status === 401) throw new Error('GitHub did not accept the token. Check it in Settings.');
  if (r.status === 403 || r.status === 404) throw new Error('The token cannot read or write gists. Give it Gists read & write access.');
  if (!r.ok) throw new Error('GitHub error ' + r.status);
  return r.json();
}
function merge(a, b) {
  const out = { v: 1, updatedAt: Math.max(a.updatedAt || 0, b.updatedAt || 0), shows: {}, log: {} };
  let aNewer = 0;
  for (const f of ['shows', 'log']) {
    const A = a[f] || {}, B = b[f] || {};
    for (const id of new Set([...Object.keys(A), ...Object.keys(B)])) {
      const x = A[id], y = B[id];
      if (x && (!y || (x.mt || 0) > (y.mt || 0))) { out[f][id] = x; aNewer++; }
      else out[f][id] = y;
    }
  }
  return [out, aNewer];
}
async function pullRemote() {
  const g = await gh('/gists/' + sync.gistId);
  const f = g.files?.[FILE];
  if (!f) return empty();
  let text = f.content;
  if (f.truncated) text = await (await fetch(f.raw_url, { cache: 'no-store' })).text();
  try { return JSON.parse(text || '{}'); } catch { return empty(); }
}
let pushTimer, syncing = false, again = false;
function schedulePush() {
  if (!sync.gistId) return;
  clearTimeout(pushTimer);
  pushTimer = setTimeout(syncNow, 1500);
}
async function syncNow() {
  if (!sync.token || !sync.gistId) return;
  if (syncing) { again = true; return; }
  syncing = true; status.sync = 'Syncing…'; paintStatus();
  try {
    const remote = await pullRemote();
    const hadDoc = !!doc;
    const [merged, aNewer] = merge(doc || empty(), remote);
    doc = merged;
    store.set(K.doc, doc);
    if (aNewer) await gh('/gists/' + sync.gistId, { method: 'PATCH', body: { files: { [FILE]: { content: JSON.stringify(doc) } } } });
    sync.last = Date.now(); sync.err = ''; store.set(K.sync, sync);
    status.sync = '';
    render();
    if (!hadDoc && shows().length) work();
  } catch (e) {
    sync.err = e instanceof TypeError ? "Couldn't reach GitHub to sync. Your changes are saved on this device." : e.message;
    store.set(K.sync, sync); status.sync = '';
    render();
  } finally {
    syncing = false;
    if (again) { again = false; syncNow(); }
  }
}
async function connect(token) {
  sync = { token: token.trim() };
  const list = await gh('/gists?per_page=100');
  const found = list.find(g => g.files && g.files[FILE]);
  if (found) sync.gistId = found.id;
  else {
    const c = await gh('/gists', { method: 'POST', body: { description: 'On My List — TV tracker data', public: false, files: { [FILE]: { content: JSON.stringify(doc || empty()) } } } });
    sync.gistId = c.id;
  }
  store.set(K.sync, sync);
  await syncNow();
}

// ---------- status line in the header ----------
const status = { work: '', sync: '', err: '' };
function paintStatus() {
  const el = $('#status');
  if (!el) return;
  const msg = status.work || status.sync || status.err || sync.err || '';
  el.textContent = msg;
  el.className = 'status' + ((status.err || sync.err) && !status.work && !status.sync ? ' bad' : '') + (msg ? '' : ' idle');
  const dot = $('#syncdot');
  if (dot) {
    dot.className = 'dot ' + (!sync.gistId ? 'off' : sync.err ? 'bad' : 'ok');
    dot.title = !sync.gistId ? 'Sync is off' : sync.err ? sync.err : `Synced ${sync.last ? new Date(sync.last).toLocaleString() : ''}`;
  }
}

// ---------- small render helpers ----------
function poster(s, cls = '') {
  const src = s.img || cache[s.tvId]?.img;
  const initials = esc((s.name || '?').split(/\s+/).filter(Boolean).slice(0, 2).map(w => w[0]).join('').toUpperCase());
  return src ? `<img class="pimg ${cls}" src="${esc(src)}" alt="" loading="lazy">` : `<span class="pimg ph ${cls}">${initials}</span>`;
}
const net = s => cache[s.tvId]?.net || s.hint || '';
const imdbUrl = s => s.imdb ? `https://www.imdb.com/title/${encodeURIComponent(s.imdb)}/` : `https://www.imdb.com/find/?q=${encodeURIComponent(s.name)}&s=tt&ttype=tv`;
const btn = (act, sid, label, cls = '') => `<button class="btn ${cls}" data-act="${act}" data-sid="${esc(sid)}">${label}</button>`;

// ---------- views ----------
function vWelcome() {
  return `<section class="hero">
    <div class="wrap">
      <h1>On My List</h1>
      <p class="lead">Track the shows you're streaming, what's up next, and when your shows come back.</p>
      <div class="two">
        <div class="panel">
          <h2>Import my Excel list</h2>
          <p>Choose your <b>On My List</b> workbook. Your TV sheets from 2019 onward become your history, and the Now / Next columns become Streaming and Up Next.</p>
          <label class="btn pri file">Choose .xlsx file<input type="file" id="xlsx" accept=".xlsx"></label>
          <div id="importPreview"></div>
        </div>
        <div class="panel">
          <h2>Already set up on another device?</h2>
          <p>Connect GitHub sync to load your list here.</p>
          ${syncForm()}
          <p class="fine">Or <button class="link" data-act="startEmpty">start with an empty list</button>.</p>
        </div>
      </div>
    </div>
  </section>`;
}

function vHome() {
  if (!doc) return vWelcome();
  const all = shows();
  const watching = all.filter(s => s.state === 'watching').sort((a, b) => (a.order ?? 0) - (b.order ?? 0));
  const next = all.filter(s => s.state === 'next').sort((a, b) => (a.order ?? 0) - (b.order ?? 0));
  const later = all.filter(s => s.state === 'later').sort((a, b) => (a.remindAt || '').localeCompare(b.remindAt || ''));
  const due = later.filter(s => (s.remindAt || '') <= thisMonth());
  const tracked = all.filter(s => s.state === 'tracking').map(s => [s, info(s)]);
  const out = tracked.filter(([, i]) => i.kind === 'out').sort((a, b) => (b[1].premiere || '').localeCompare(a[1].premiere || ''));
  const soon = tracked.filter(([, i]) => i.kind === 'soon').sort((a, b) => a[1].date.localeCompare(b[1].date));
  const wait = tracked.filter(([, i]) => !['out', 'soon'].includes(i.kind)).sort((a, b) => a[0].name.localeCompare(b[0].name));
  const review = all.filter(s => s.matched === 'check' || s.matched === 'none' || (!s.tvId && s.state !== 'dropped')).length;

  return `
  ${due.length ? `<section class="band due"><div class="wrap">
    <h2>Reminders</h2>
    <ul class="rows">${due.map(s => `<li class="row">
      <button class="pbtn sm" data-act="open" data-sid="${esc(s.sid)}">${poster(s)}</button>
      <div class="rt"><b>${esc(s.name)}</b><small>You asked to be reminded in ${esc(fmtMonth(s.remindAt))} · ${esc(S(s.season))} · ${esc(statusText(s))}</small></div>
      <div class="acts">${btn('start', s.sid, 'Start')}${btn('toNext', s.sid, 'Up Next')}${btn('remind', s.sid, 'Snooze', 'ghost')}</div>
    </li>`).join('')}</ul></div></section>` : ''}

  <section class="band streaming"><div class="wrap">
    <div class="sh"><h2>Streaming</h2><span class="count">${watching.length}</span></div>
    ${watching.length ? `<div class="grid big">${watching.map(s => {
      const i = info(s);
      const note = i.kind === 'out' && i.airing ? `Airing · finale ${fmtDate(i.finale)}` : i.kind === 'soon' ? `Premieres ${fmtDate(i.date)}` : net(s);
      return `<article class="card">
        <button class="pbtn" data-act="open" data-sid="${esc(s.sid)}">${poster(s)}<span class="badge">${esc(S(s.season))}</span></button>
        <h3>${esc(s.name)}</h3><p class="meta">${esc(note)}</p>
        ${btn('finish', s.sid, `Finished ${esc(S(s.season))}`, 'pri wide')}
      </article>`;
    }).join('')}</div>` : `<p class="emptynote">Nothing streaming right now. Start something from Up Next below.</p>`}
  </div></section>

  <section class="band"><div class="wrap">
    <div class="sh"><h2>Up Next</h2><span class="count">${next.length}</span></div>
    ${next.length ? `<ol class="rows">${next.map((s, n) => `<li class="row">
      <span class="num">${n + 1}</span>
      <button class="pbtn sm" data-act="open" data-sid="${esc(s.sid)}">${poster(s)}</button>
      <div class="rt"><b>${esc(s.name)}</b><small>${esc(S(s.season))} · ${esc(shortStatus(s))}</small></div>
      <div class="acts">
        <button class="btn icon ghost" data-act="up" data-sid="${esc(s.sid)}" aria-label="Move up" ${n ? '' : 'disabled'}>↑</button>
        <button class="btn icon ghost" data-act="down" data-sid="${esc(s.sid)}" aria-label="Move down" ${n < next.length - 1 ? '' : 'disabled'}>↓</button>
        ${btn('start', s.sid, 'Start')}
      </div></li>`).join('')}</ol>` : `<p class="emptynote">Your queue is empty. Add a show, or pick one from New seasons out.</p>`}
  </div></section>

  ${out.length ? `<section class="band"><div class="wrap">
    <div class="sh"><h2>New seasons out</h2><span class="count">${out.length}</span></div>
    <p class="sub">You've finished these, and a newer season is available now.</p>
    <div class="grid out">${out.slice(0, folds.showAllOut ? out.length : 12).map(([s, i]) => `<article class="card sm">
      <button class="pbtn" data-act="open" data-sid="${esc(s.sid)}">${poster(s)}<span class="badge hot">${esc(S(i.want))}${i.airing ? ' airing' : ' out'}</span></button>
      <h3>${esc(s.name)}</h3><p class="meta">${i.behind > 1 ? `${i.behind} seasons to catch up` : `Premiered ${esc(fmtDate(i.premiere))}`}</p>
      ${btn('toNext', s.sid, 'Up Next', 'wide')}
    </article>`).join('')}</div>
    ${out.length > 12 ? `<div class="more"><button class="btn ghost" data-act="toggleOut">${folds.showAllOut ? 'Show fewer' : `Show all ${out.length}`}</button></div>` : ''}</div></section>` : ''}

  ${soon.length ? `<section class="band"><div class="wrap">
    <div class="sh"><h2>Coming back</h2><span class="count">${soon.length}</span></div>
    <ul class="rows">${soon.map(([s, i]) => `<li class="row">
      <span class="date"><b>${esc(i.date.slice(8))}</b>${esc(MON[+i.date.slice(5, 7) - 1])} ${esc(i.date.slice(2, 4))}</span>
      <button class="pbtn sm" data-act="open" data-sid="${esc(s.sid)}">${poster(s)}</button>
      <div class="rt"><b>${esc(s.name)}</b><small>${esc(S(i.want))} · ${esc(inDays(daysUntil(i.date)))} · ${esc(net(s))}</small></div>
      <div class="acts">${btn('remind', s.sid, 'Remind me', 'ghost')}</div>
    </li>`).join('')}</ul></div></section>` : ''}

  ${later.length - due.length ? `<section class="band"><div class="wrap">
    <div class="sh"><h2>Remind me later</h2><span class="count">${later.length - due.length}</span></div>
    <ul class="rows">${later.filter(s => !due.includes(s)).map(s => `<li class="row">
      <span class="date"><b>${esc(MON[+s.remindAt.slice(5, 7) - 1])}</b>${esc(s.remindAt.slice(0, 4))}</span>
      <button class="pbtn sm" data-act="open" data-sid="${esc(s.sid)}">${poster(s)}</button>
      <div class="rt"><b>${esc(s.name)}</b><small>${esc(S(s.season))} · ${esc(statusText(s))}</small></div>
      <div class="acts">${btn('remind', s.sid, 'Change', 'ghost')}</div>
    </li>`).join('')}</ul></div></section>` : ''}

  ${wait.length ? `<section class="band"><div class="wrap">
    <details class="fold" id="fWait" ${folds.fWait ? 'open' : ''}><summary><span class="sh"><h2>Waiting for news</h2><span class="count">${wait.length}</span></span></summary>
    <p class="sub">You're caught up on these. They move to Coming back or New seasons out by themselves when a date is announced.</p>
    <ul class="rows tight">${wait.map(([s, i]) => `<li class="row">
      <button class="pbtn xs" data-act="open" data-sid="${esc(s.sid)}">${poster(s)}</button>
      <div class="rt"><b>${esc(s.name)}</b><small>Watched to ${esc(S(i.done || 0))} · ${esc(statusText(s, i))}</small></div>
      ${btn('open', s.sid, 'Details', 'ghost')}
    </li>`).join('')}</ul></details></div></section>` : ''}

  ${review ? `<section class="band"><div class="wrap"><p class="notice">${review} show${review > 1 ? 's' : ''} may be linked to the wrong title or need a link. <a href="#review">Check them</a></p></div></section>` : ''}
  `;
}

function vHistory() {
  if (!doc) return vWelcome();
  const L = logs().sort((a, b) => b.date.localeCompare(a.date) || b.s - a.s);
  const rated = L.filter(l => l.rating != null);
  const avg = rated.length ? rated.reduce((m, l) => m + l.rating, 0) / rated.length : null;
  const years = {};
  for (const l of L) { const y = l.date.slice(0, 4); (years[y] ||= []).push(l); }
  const yList = Object.keys(years).sort();
  const maxN = Math.max(1, ...yList.map(y => years[y].length));
  const y0 = today().slice(0, 4);
  const finished = shows().filter(s => s.state === 'done' || s.state === 'dropped').sort((a, b) => a.name.localeCompare(b.name));
  const top = [...rated].sort((a, b) => b.rating - a.rating).slice(0, 5);
  const name = sid => doc.shows[sid]?.name || '?';
  return `<section class="band"><div class="wrap">
    <h1 class="pt">Seasons finished</h1>
    <div class="figs">
      <div><b>${L.length}</b><span>seasons</span></div>
      <div><b>${new Set(L.map(l => l.sid)).size}</b><span>shows</span></div>
      <div><b>${avg ? rate(avg) : '–'}</b><span>average rating</span></div>
      <div><b>${(years[y0] || []).length}</b><span>this year</span></div>
    </div>
    <div class="two">
      <div><h2 class="h3">Seasons per year</h2>
        <div class="bars">${yList.map(y => { const r = years[y].filter(l => l.rating != null); const a = r.length ? r.reduce((m, l) => m + l.rating, 0) / r.length : null;
          return `<div class="yb"><span>${esc(y)}</span><i style="width:${(years[y].length / maxN * 100).toFixed(1)}%"></i><em>${years[y].length}${a ? ` · avg ${rate(a)}` : ''}</em></div>`; }).join('')}</div></div>
      <div><h2 class="h3">Highest rated</h2>
        <ol class="toplist">${top.map(l => `<li><button class="link" data-act="open" data-sid="${esc(l.sid)}">${esc(name(l.sid))} ${esc(S(l.s))}</button><b>${rate(l.rating)}</b></li>`).join('')}</ol></div>
    </div>
    <div class="sh"><h2>All seasons</h2><input id="hq" class="search" type="search" placeholder="Filter by show" aria-label="Filter by show" value="${esc(histQ)}"></div>
    <table class="tbl stack"><thead><tr><th>#</th><th>Show</th><th>Season</th><th>Finished</th><th>Rating</th></tr></thead>
    <tbody id="hbody">${histRows(L)}</tbody></table>
    ${finished.length ? `<details class="fold" id="fDone" ${folds.fDone ? 'open' : ''}><summary><span class="sh"><h2>Finished shows</h2><span class="count">${finished.length}</span></span></summary>
      <div class="grid mini">${finished.map(s => `<button class="pbtn" data-act="open" data-sid="${esc(s.sid)}" title="${esc(s.name)}">${poster(s)}<span class="cap">${esc(s.name)}${s.state === 'dropped' ? ' · dropped' : ''}</span></button>`).join('')}</div></details>` : ''}
  </div></section>`;
}
let histQ = '';
const folds = {};
document.addEventListener('toggle', e => { if (e.target.id) folds[e.target.id] = e.target.open; }, true);
function histRows(L) {
  const q = norm(histQ);
  return L.filter(l => !q || norm(doc.shows[l.sid]?.name).includes(q)).map(l => `<tr data-act="editLog" data-id="${esc(l.id)}" tabindex="0">
    <td>${l.no ? esc(l.no) : ''}</td><td>${esc(doc.shows[l.sid]?.name || '?')}</td><td>${esc(S(l.s))}</td><td>${esc(fmtDate(l.date))}</td><td><b>${rate(l.rating)}</b></td></tr>`).join('');
}

function vReview() {
  if (!doc) return vWelcome();
  const rank = s => (!s.tvId ? 0 : s.matched === 'check' ? 1 : 2);
  const list = shows().filter(s => s.state !== 'dropped').sort((a, b) => rank(a) - rank(b) || a.name.localeCompare(b.name));
  return `<section class="band"><div class="wrap">
    <h1 class="pt">Check show links</h1>
    <p class="sub">Each show is linked to a TVmaze title for posters and new-season dates. Titles marked "check" were a close call. Tap <b>Change</b> to pick the right one.</p>
    <ul class="rows tight">${list.map(s => { const c = cache[s.tvId]; return `<li class="row">
      <button class="pbtn xs" data-act="open" data-sid="${esc(s.sid)}">${poster(s)}</button>
      <div class="rt"><b>${esc(s.name)}</b><small>${s.q && norm(s.q) !== norm(s.name) ? `Your list: “${esc(s.q)}” · ` : ''}${c ? `${esc(c.premiered?.slice(0, 4) || '')} · ${esc(c.net)}` : s.tvId ? '' : 'Not linked'}</small></div>
      ${!s.tvId ? '<span class="tag bad">not linked</span>' : s.matched === 'check' ? '<span class="tag">check</span>' : ''}
      <div class="acts">${s.matched === 'check' ? btn('okMatch', s.sid, 'Looks right', 'ghost') : ''}${btn('fix', s.sid, 'Change')}</div>
    </li>`; }).join('')}</ul></div></section>`;
}

function syncForm() {
  return `<form data-form="connect" class="stackf">
    <label for="tok">GitHub token (Gists: read and write)</label>
    <input id="tok" type="password" autocomplete="off" placeholder="github_pat_… or ghp_…" required>
    <button class="btn pri">Connect sync</button>
    <p class="fine">Create one at github.com → Settings → Developer settings → Fine-grained tokens, with only “Gists: Read and write”. It stays on this device.</p>
  </form>`;
}
function vSettings() {
  return `<section class="band"><div class="wrap narrow">
    <h1 class="pt">Settings</h1>
    <div class="panel">
      <h2>Sync between devices</h2>
      ${sync.gistId ? `<p>Connected. Your list is saved in a secret GitHub Gist, so your phone and computer stay in step.</p>
        <p class="fine">${sync.last ? `Last synced ${esc(new Date(sync.last).toLocaleString())}` : 'Not synced yet'}${sync.err ? ` · <span class="bad">${esc(sync.err)}</span>` : ''}</p>
        <div class="btns"><button class="btn pri" data-act="syncNow">Sync now</button><a class="btn ghost" href="https://gist.github.com/${esc(sync.gistId)}" target="_blank" rel="noopener">Open the gist</a><button class="btn ghost" data-act="disconnect">Disconnect this device</button></div>`
      : `<p>Your list is only on this device. Connect GitHub to sync it with your phone or computer.</p>${syncForm()}`}
    </div>
    <div class="panel">
      <h2>Show info</h2>
      <p>Posters, seasons and premiere dates come from TVmaze and refresh once a day when you open the app.</p>
      <div class="btns"><button class="btn" data-act="refreshAll">Check all shows now</button><a class="btn ghost" href="#review">Check show links</a></div>
    </div>
    <div class="panel">
      <h2>Your data</h2>
      <p>Import the Excel workbook again (new rows are added, nothing you changed here is overwritten), or keep a backup.</p>
      <label class="btn file">Import Excel workbook<input type="file" id="xlsx" accept=".xlsx"></label>
      <div id="importPreview"></div>
      <div class="btns"><button class="btn" data-act="export">Download backup</button><button class="btn ghost" data-act="copy">Copy backup</button>
        <label class="btn ghost file">Restore backup<input type="file" id="restore" accept=".json,application/json"></label></div>
      <p class="fine"><button class="link danger" data-act="wipe">Remove all data from this device</button></p>
    </div>
  </div></section>`;
}

// ---------- sheets (pop-up panels) ----------
let sheet = null;
function openSheet(kind, data = {}) { sheet = { kind, ...data }; paintSheet(); }
function closeSheet() { sheet = null; paintSheet(); }
function paintSheet() {
  const el = $('#sheet');
  if (!sheet) { el.hidden = true; el.innerHTML = ''; document.body.classList.remove('locked'); return; }
  const body = { show: shShow, finish: shFinish, add: shAdd, remind: shRemind, editLog: shEditLog, fix: shFix }[sheet.kind]();
  if (!body) { closeSheet(); return; }
  el.innerHTML = `<div class="scrim" data-act="close"></div><div class="panel sheetp" role="dialog" aria-modal="true" aria-label="${esc(sheet.title || 'Details')}">
    <button class="btn icon ghost x" data-act="close" aria-label="Close">✕</button>${body}</div>`;
  el.hidden = false;
  document.body.classList.add('locked');
  const f = el.querySelector('[autofocus]');
  if (f) f.focus();
}
const stateLabel = s => ({ watching: `Streaming ${S(s.season)}`, next: `Up Next · ${S(s.season)}`, later: `Remind me ${fmtMonth(s.remindAt)} · ${S(s.season)}`, tracking: 'Caught up · watching for new seasons', done: 'Finished', dropped: 'Dropped' }[s.state] || '');

function shShow() {
  const s = doc.shows[sheet.sid];
  if (!s) return '';
  sheet.title = s.name;
  const c = cache[s.tvId], i = info(s), L = logsOf(s.sid);
  if (s.tvId && !c && !sheet.loading) { sheet.loading = true; fetchDetails(s).then(() => paintSheet()).catch(() => { }); }
  const years = c ? `${c.premiered?.slice(0, 4) || ''}${c.ended ? '–' + c.ended.slice(0, 4) : c.premiered ? '–' : ''}` : '';
  const seasonCtl = ['watching', 'next', 'later'].includes(s.state);
  const acts = [];
  if (s.state === 'watching') acts.push(btn('finish', s.sid, `Finished ${S(s.season)}`, 'pri'));
  if (s.state !== 'watching') acts.push(btn('start', s.sid, `Start streaming ${S(seasonCtl ? s.season : i.want)}`, s.state === 'done' ? '' : 'pri'));
  if (s.state !== 'next') acts.push(btn('toNext', s.sid, 'Add to Up Next'));
  acts.push(btn('remind', s.sid, s.state === 'later' ? 'Change reminder' : 'Remind me later'));
  if (s.state !== 'tracking' && s.state !== 'done') acts.push(btn('toTracking', s.sid, 'Back to waiting list', 'ghost'));
  if (s.state !== 'dropped') acts.push(btn('drop', s.sid, 'Not interested', 'ghost'));
  return `<div class="sd">
    <div class="sdp">${poster(s)}</div>
    <div>
      <h2>${esc(s.name)}</h2>
      <p class="meta">${esc([c?.net || s.hint, years, c?.genres?.slice(0, 3).join(', ')].filter(Boolean).join(' · '))}</p>
      <p class="state">${esc(stateLabel(s))}</p>
      <p class="status ${i.kind}">${esc(statusText(s, i))}</p>
      <div class="links"><a href="${esc(imdbUrl(s))}" target="_blank" rel="noopener">IMDb</a>${c?.url ? `<a href="${esc(c.url)}" target="_blank" rel="noopener">TVmaze</a>` : ''}</div>
    </div>
  </div>
  ${seasonCtl ? `<div class="stepper"><span>Season</span><button class="btn icon ghost" data-act="seasonDown" data-sid="${esc(s.sid)}" aria-label="Previous season">−</button><b>${esc(S(s.season))}</b><button class="btn icon ghost" data-act="seasonUp" data-sid="${esc(s.sid)}" aria-label="Next season">+</button></div>` : ''}
  <div class="btns">${acts.join('')}</div>
  <h3 class="h3">Your seasons</h3>
  ${L.length ? `<ul class="slog">${L.map(l => `<li><button class="logbtn" data-act="editLog" data-id="${esc(l.id)}"><b>${esc(S(l.s))}</b><span>${esc(fmtDate(l.date))}</span><em>${rate(l.rating)}</em></button></li>`).join('')}</ul>` : '<p class="fine">No seasons logged yet.</p>'}
  <button class="link" data-act="addLog" data-sid="${esc(s.sid)}">+ Log a season you watched</button>
  ${c?.seasons?.length ? `<h3 class="h3">All seasons</h3><ul class="seasons">${c.seasons.filter(x => x[0] > 0).map(x => `<li class="${x[0] <= i.done ? 'seen' : ''}"><b>${esc(S(x[0]))}</b><span>${x[1] ? esc(fmtDate(x[1])) : 'date TBA'}</span><span>${x[3] ? esc(x[3]) + ' eps' : ''}</span></li>`).join('')}</ul>` : ''}
  ${c?.sum ? `<p class="sum">${esc(c.sum)}</p>` : ''}
  <p class="fine sdfoot"><button class="link" data-act="fix" data-sid="${esc(s.sid)}">Wrong show? Change the link</button> · <button class="link danger" data-act="remove" data-sid="${esc(s.sid)}">${sheet.confirmRemove ? 'Tap again to remove for good' : 'Remove from my list'}</button></p>`;
}

function shFinish() {
  const s = doc.shows[sheet.sid];
  sheet.title = `Finished ${s.name}`;
  const c = cache[s.tvId];
  const n = s.season || 1, nx = n + 1;
  const nsx = c?.seasons.find(x => x[0] === nx);
  const outNext = nsx && nsx[1] && nsx[1] <= today();
  const ended = c && c.status === 'Ended' && !nsx;
  const opts = outNext
    ? [['watching', `Keep streaming ${S(nx)}`], ['next', `Put ${S(nx)} in Up Next`], ['later', 'Remind me later'], ['tracking', 'Waiting list']]
    : ended ? [['done', 'That was the last season: mark the show finished']]
      : [['tracking', `Watch for ${S(nx)} (I'll show it when it's announced)`], ['later', 'Remind me on a date']];
  return `<form data-form="finish" class="stackf">
    <div class="sd"><div class="sdp sm">${poster(s)}</div><div><h2>${esc(s.name)} ${esc(S(n))}</h2><p class="meta">${esc(nsx?.[1] ? `${S(nx)}: ${outNext ? 'out since' : 'premieres'} ${fmtDate(nsx[1])}` : statusText({ ...s, state: 'tracking' }, info({ ...s, state: 'tracking', sid: s.sid })))}</p></div></div>
    <label for="rt">Your rating</label>
    <div class="rate"><input id="rt" name="rating" type="range" min="1" max="10" step="0.1" value="8"><output id="rto">8.0</output></div>
    <label for="fd">Finished on</label><input id="fd" name="date" type="date" value="${today()}" required>
    <fieldset><legend>What next?</legend>${opts.map((o, k) => `<label class="opt"><input type="radio" name="next" value="${o[0]}" ${k ? '' : 'checked'}> ${esc(o[1])}</label>`).join('')}
    <div class="remindpick" hidden>${monthPicker(nsx?.[1]?.slice(0, 7))}</div></fieldset>
    <button class="btn pri">Save season</button>
  </form>`;
}

function monthPicker(def) {
  const d = def || (() => { const t = new Date(); t.setMonth(t.getMonth() + 1); return `${t.getFullYear()}-${pad(t.getMonth() + 1)}`; })();
  const y = +d.slice(0, 4), m = +d.slice(5, 7), y0 = new Date().getFullYear();
  return `<div class="mp"><select name="rm" aria-label="Month">${MONTH_LONG.map((x, k) => `<option value="${pad(k + 1)}" ${k + 1 === m ? 'selected' : ''}>${x}</option>`).join('')}</select>
    <select name="ry" aria-label="Year">${[0, 1, 2, 3].map(k => `<option ${y0 + k === y ? 'selected' : ''}>${y0 + k}</option>`).join('')}</select></div>`;
}
function shRemind() {
  const s = doc.shows[sheet.sid];
  sheet.title = `Remind me: ${s.name}`;
  const i = info(s);
  const def = s.remindAt || (i.kind === 'soon' ? i.date.slice(0, 7) : null);
  return `<form data-form="remind" class="stackf">
    <h2>Remind me about ${esc(s.name)}</h2>
    <p class="meta">${esc(statusText(s, i))}</p>
    <label>When?</label>${monthPicker(def)}
    <label for="rs">Season to watch</label><input id="rs" name="season" type="number" min="1" max="99" value="${esc(s.season || i.want)}">
    <p class="fine">It appears at the top of your home page from the 1st of that month.</p>
    <button class="btn pri">Set reminder</button>
  </form>`;
}

function shEditLog() {
  const l = sheet.id ? doc.log[sheet.id] : null;
  const sid = l ? l.sid : sheet.sid;
  const s = doc.shows[sid];
  sheet.title = 'Season';
  const def = l || { s: lastDone(sid) + 1, date: today(), rating: 8 };
  return `<form data-form="log" class="stackf">
    <h2>${esc(s?.name)}</h2>
    <label for="ls">Season</label><input id="ls" name="s" type="number" min="1" max="99" value="${esc(def.s)}" required>
    <label for="ld">Finished on</label><input id="ld" name="date" type="date" value="${esc(def.date)}" required>
    <label for="lr">Rating (1–10)</label><input id="lr" name="rating" type="number" min="1" max="10" step="0.1" value="${esc(def.rating ?? '')}" inputmode="decimal">
    <div class="btns"><button class="btn pri">Save</button>${l ? `<button type="button" class="btn ghost danger" data-act="delLog" data-id="${esc(l.id)}">Delete this season</button>` : ''}</div>
  </form>`;
}

function shAdd() {
  sheet.title = 'Add a show';
  if (sheet.pick) {
    const r = sheet.pick;
    return `<form data-form="add" class="stackf">
      <div class="sd"><div class="sdp sm">${r.image?.medium ? `<img class="pimg" src="${esc(r.image.medium)}" alt="">` : ''}</div>
      <div><h2>${esc(r.name)}</h2><p class="meta">${esc([(r.network || r.webChannel)?.name, r.premiered?.slice(0, 4), r.status].filter(Boolean).join(' · '))}</p></div></div>
      <fieldset><legend>Put it in</legend>
        <label class="opt"><input type="radio" name="state" value="watching"> Streaming now</label>
        <label class="opt"><input type="radio" name="state" value="next" checked> Up Next</label>
        <label class="opt"><input type="radio" name="state" value="later"> Remind me later</label>
        <label class="opt"><input type="radio" name="state" value="tracking"> I'm caught up, watch for new seasons</label>
        <div class="remindpick" hidden>${monthPicker()}</div>
      </fieldset>
      <label for="as">Season <span class="fine">(for “caught up”: the last season you watched)</span></label><input id="as" name="season" type="number" min="1" max="99" value="1">
      <div class="btns"><button class="btn pri">Add show</button><button type="button" class="btn ghost" data-act="unpick">Back to results</button></div>
    </form>`;
  }
  return `<h2>${sheet.fixSid ? 'Change the linked show' : 'Add a show'}</h2>
    <input id="addq" class="search" type="search" placeholder="Search for a TV show" aria-label="Search for a TV show" value="${esc(sheet.q || '')}" autofocus>
    <ul class="results" id="addres">${resultsHtml()}</ul>`;
}
function shFix() { sheet.fixSid = sheet.sid; sheet.q = sheet.q ?? doc.shows[sheet.sid]?.q ?? doc.shows[sheet.sid]?.name; if (!sheet.results && !sheet.searching) runSearch(sheet.q); return shAdd(); }
function resultsHtml() {
  if (sheet.searching) return '<li class="fine">Searching…</li>';
  if (sheet.err) return `<li class="bad">${esc(sheet.err)}</li>`;
  if (!sheet.results) return '';
  if (!sheet.results.length) return '<li class="fine">No shows found.</li>';
  return sheet.results.map((r, k) => { const c = r.show; return `<li><button class="res" data-act="pick" data-k="${k}">
    ${c.image?.medium ? `<img class="pimg" src="${esc(c.image.medium)}" alt="" loading="lazy">` : '<span class="pimg ph"></span>'}
    <span><b>${esc(c.name)}</b><small>${esc([c.premiered?.slice(0, 4), (c.network || c.webChannel)?.name, c.status].filter(Boolean).join(' · '))}</small></span></button></li>`; }).join('');
}
let searchTimer;
async function runSearch(q) {
  if (!sheet) return;
  sheet.q = q;
  if (!q.trim()) { sheet.results = null; repaintResults(); return; }
  sheet.searching = true; sheet.err = ''; repaintResults();
  try {
    const res = await tm('/search/shows?q=' + encodeURIComponent(q));
    if (sheet && sheet.q === q) { sheet.results = res || []; sheet.searching = false; repaintResults(); }
  } catch (e) { if (sheet) { sheet.searching = false; sheet.err = e.message; repaintResults(); } }
}
function repaintResults() { const el = $('#addres'); if (el) el.innerHTML = resultsHtml(); else paintSheet(); }

// ---------- actions ----------
function nextOrder() { return Math.max(0, ...shows().map(s => s.order ?? 0)) + 1; }
const actions = {
  close: closeSheet,
  toggleOut: () => { folds.showAllOut = !folds.showAllOut; render(); },
  open: ({ sid }) => openSheet('show', { sid }),
  finish: ({ sid }) => openSheet('finish', { sid }),
  remind: ({ sid }) => openSheet('remind', { sid }),
  fix: ({ sid }) => openSheet('fix', { sid }),
  addLog: ({ sid }) => openSheet('editLog', { sid }),
  editLog: ({ id }) => openSheet('editLog', { id }),
  start: ({ sid }) => { const s = doc.shows[sid]; const season = ['next', 'later', 'watching'].includes(s.state) ? s.season : info(s).want; setShow(sid, { state: 'watching', season, order: nextOrder() }); if (sheet) closeSheet(); toast(`Streaming ${s.name} ${S(season)}`); },
  toNext: ({ sid }) => { const s = doc.shows[sid]; const season = ['later', 'watching'].includes(s.state) ? s.season : info(s).want; setShow(sid, { state: 'next', season, order: nextOrder() }); if (sheet) closeSheet(); toast(`${s.name} added to Up Next`); },
  toTracking: ({ sid }) => { setShow(sid, { state: 'tracking' }); closeSheet(); },
  drop: ({ sid }) => { setShow(sid, { state: 'dropped' }); closeSheet(); toast('Moved to Finished shows as dropped'); },
  okMatch: ({ sid }) => setShow(sid, { matched: 'ok' }),
  seasonUp: ({ sid }) => { setShow(sid, { season: (doc.shows[sid].season || 1) + 1 }); paintSheet(); },
  seasonDown: ({ sid }) => { setShow(sid, { season: Math.max(1, (doc.shows[sid].season || 1) - 1) }); paintSheet(); },
  up: ({ sid }) => reorder(sid, -1),
  down: ({ sid }) => reorder(sid, 1),
  remove: ({ sid }) => {
    if (!sheet.confirmRemove) { sheet.confirmRemove = true; paintSheet(); return; }
    const s = doc.shows[sid]; s.del = true; touch(s);
    for (const l of logs().filter(l => l.sid === sid)) { l.del = true; touch(l); }
    closeSheet(); save(); toast(`${s.name} removed`);
  },
  delLog: ({ id }) => { const l = doc.log[id]; l.del = true; touch(l); closeSheet(); save(); toast('Season deleted'); },
  pick: ({ k }) => {
    const r = sheet.results[+k].show;
    if (sheet.fixSid) {
      const s = doc.shows[sheet.fixSid];
      Object.assign(s, { tvId: r.id, name: r.name, img: r.image?.medium || null, imdb: r.externals?.imdb || null, matched: 'ok' });
      touch(s); save();
      const sid = s.sid; openSheet('show', { sid });
      fetchDetails(s).then(() => { render(); paintSheet(); }).catch(() => { });
      return;
    }
    const existing = shows().find(s => s.tvId === r.id);
    if (existing) { openSheet('show', { sid: existing.sid }); toast('Already on your list'); return; }
    sheet.pick = r; paintSheet();
  },
  unpick: () => { sheet.pick = null; paintSheet(); },
  add: () => openSheet('add'),
  startEmpty: () => { doc = empty(); doc.updatedAt = Date.now(); save(); },
  syncNow: () => syncNow(),
  disconnect: () => { sync = {}; store.del(K.sync); render(); },
  refreshAll: () => work(true),
  export: () => { const a = document.createElement('a'); a.href = URL.createObjectURL(new Blob([JSON.stringify(doc, null, 1)], { type: 'application/json' })); a.download = `on-my-list-backup-${today()}.json`; a.click(); setTimeout(() => URL.revokeObjectURL(a.href), 5000); },
  copy: async () => { try { await navigator.clipboard.writeText(JSON.stringify(doc)); toast('Backup copied'); } catch { toast('Copy was blocked by the browser'); } },
  wipe: ({ el }) => {
    if (el.dataset.sure) { store.del(K.doc); store.del(K.cache); store.del(K.sync); doc = null; cache = {}; sync = {}; location.hash = '#home'; render(); return; }
    el.dataset.sure = '1'; el.textContent = 'Tap again to remove everything from this device';
  },
  doImport: () => {
    if (!pendingImport) return;
    const [m] = doc ? merge(doc, pendingImport.doc) : [pendingImport.doc];
    // Keep the existing document's newer copies; only add what's missing.
    if (doc) { for (const f of ['shows', 'log']) for (const [id, v] of Object.entries(doc[f])) m[f][id] = v; }
    m.updatedAt = Date.now();
    doc = m; pendingImport = null;
    location.hash = '#home'; save();
    toast('Imported. Finding posters and season info…');
    work();
  },
};
function reorder(sid, dir) {
  const s = doc.shows[sid];
  const list = shows().filter(x => x.state === s.state).sort((a, b) => (a.order ?? 0) - (b.order ?? 0));
  const k = list.indexOf(s), j = k + dir;
  if (j < 0 || j >= list.length) return;
  [list[k], list[j]] = [list[j], list[k]];
  list.forEach((x, n) => { if (x.order !== n) { x.order = n; touch(x); } });
  save();
}

let pendingImport = null;
async function handleXlsx(file) {
  const box = $('#importPreview');
  box.innerHTML = '<p class="fine">Reading workbook…</p>';
  try {
    pendingImport = toDoc(await readWorkbook(file));
    const p = pendingImport.summary;
    box.innerHTML = `<div class="preview">
      <p><b>${p.seasons}</b> finished seasons of <b>${p.shows}</b> shows from ${p.sheets.map(esc).join(', ')}.</p>
      <p><b>Streaming:</b> ${p.watching.map(esc).join(', ') || 'none'}</p>
      <p><b>Up Next:</b> ${p.next.map(esc).join(', ') || 'none'}</p>
      <button class="btn pri" data-act="doImport">Import</button></div>`;
  } catch (e) {
    pendingImport = null;
    box.innerHTML = `<p class="bad">${esc(e.message)}</p>`;
  }
}

function toast(msg) {
  const t = $('#toast');
  t.textContent = msg; t.hidden = false;
  clearTimeout(toast.t); toast.t = setTimeout(() => { t.hidden = true; }, 2800);
}

// ---------- form submits ----------
const forms = {
  connect: async f => {
    const b = f.querySelector('button'); b.disabled = true; b.textContent = 'Connecting…';
    try { await connect(f.tok.value); toast('Sync connected'); render(); }
    catch (e) { sync = {}; store.del(K.sync); b.disabled = false; b.textContent = 'Connect sync'; toast(e.message); }
  },
  finish: f => {
    const s = doc.shows[sheet.sid], n = s.season || 1;
    const id = 'l' + uid();
    doc.log[id] = { id, sid: s.sid, s: n, date: f.date.value, rating: +f.rating.value, mt: 0 };
    touch(doc.log[id]);
    const nx = f.next.value;
    const patch = { state: nx, season: n + 1 };
    if (nx === 'later') patch.remindAt = `${f.ry.value}-${f.rm.value}`;
    if (nx === 'watching' || nx === 'next') patch.order = nextOrder();
    Object.assign(s, patch); touch(s);
    closeSheet(); save();
    toast(`${s.name} ${S(n)} rated ${rate(+f.rating.value)}`);
  },
  remind: f => { setShow(sheet.sid, { state: 'later', remindAt: `${f.ry.value}-${f.rm.value}`, season: Math.max(1, +f.season.value || 1) }); closeSheet(); toast(`Reminder set for ${fmtMonth(`${f.ry.value}-${f.rm.value}`)}`); },
  log: f => {
    const old = sheet.id ? doc.log[sheet.id] : null;
    const id = old ? old.id : 'l' + uid();
    const rating = f.rating.value === '' ? null : Math.min(10, Math.max(1, +f.rating.value));
    doc.log[id] = { ...(old || { id, sid: sheet.sid }), s: Math.max(1, +f.s.value), date: f.date.value, rating };
    touch(doc.log[id]);
    const sid = doc.log[id].sid;
    openSheet('show', { sid }); save();
  },
  add: f => {
    const r = sheet.pick, sid = 'tm' + r.id;
    const st = f.state.value;
    doc.shows[sid] = { sid, tvId: r.id, name: r.name, q: r.name, img: r.image?.medium || null, imdb: r.externals?.imdb || null,
      hint: (r.network || r.webChannel)?.name || '', state: st, season: Math.max(1, +f.season.value || 1), order: nextOrder(), matched: 'ok', del: false };
    if (st === 'later') doc.shows[sid].remindAt = `${f.ry.value}-${f.rm.value}`;
    if (st === 'tracking') doc.shows[sid].seen = Math.max(0, +f.season.value || 0);
    touch(doc.shows[sid]);
    closeSheet(); save();
    toast(`${r.name} added`);
    fetchDetails(doc.shows[sid]).then(render).catch(() => { });
  },
};

// ---------- rendering & routing ----------
const VIEWS = { home: vHome, history: vHistory, review: vReview, settings: vSettings };
const route = () => { const h = location.hash.slice(1); return VIEWS[h] ? h : 'home'; };
function render() {
  const r = route();
  const y = scrollY;
  $('#view').innerHTML = VIEWS[r]();
  for (const a of document.querySelectorAll('nav a')) a.setAttribute('aria-current', a.getAttribute('href') === '#' + r ? 'page' : 'false');
  $('#addBtn').hidden = !doc;
  paintStatus();
  scrollTo(0, y);
}

document.addEventListener('click', e => {
  const el = e.target.closest('[data-act]');
  if (!el) return;
  const fn = actions[el.dataset.act];
  if (!fn) return;
  e.preventDefault();
  fn({ ...el.dataset, el });
});
document.addEventListener('keydown', e => {
  if (e.key === 'Escape' && sheet) closeSheet();
  if (e.key === 'Enter' && e.target.matches('tr[data-act]')) e.target.click();
});
document.addEventListener('submit', e => {
  const f = e.target.closest('form[data-form]');
  if (!f) return;
  e.preventDefault();
  forms[f.dataset.form]?.(f);
});
document.addEventListener('input', e => {
  const t = e.target;
  if (t.id === 'addq') { clearTimeout(searchTimer); searchTimer = setTimeout(() => runSearch(t.value), 350); }
  if (t.id === 'hq') { histQ = t.value; const L = logs().sort((a, b) => b.date.localeCompare(a.date) || b.s - a.s); $('#hbody').innerHTML = histRows(L); }
  if (t.id === 'rt') $('#rto').textContent = rate(+t.value);
});
document.addEventListener('change', e => {
  const t = e.target;
  if (t.id === 'xlsx' && t.files[0]) handleXlsx(t.files[0]);
  if (t.id === 'restore' && t.files[0]) t.files[0].text().then(txt => {
    try { const d = JSON.parse(txt); if (!d.shows || !d.log) throw 0; [doc] = merge(doc || empty(), d); doc.updatedAt = Date.now(); save(); toast('Backup restored'); work(); }
    catch { toast('That file is not an On My List backup'); }
  });
  if (t.name === 'next' || t.name === 'state') { const p = t.form.querySelector('.remindpick'); if (p) p.hidden = t.value !== 'later'; }
});
addEventListener('hashchange', () => { closeSheet(); render(); scrollTo(0, 0); });
document.addEventListener('visibilitychange', () => { if (document.visibilityState === 'visible') { syncNow(); work(); } });
addEventListener('online', () => { syncNow(); work(); });
setInterval(() => { if (document.visibilityState === 'visible') syncNow(); }, 5 * 60e3);

render();
syncNow();
work();
