import { readWorkbook, toDoc, norm } from './xlsx-import.js';
import * as cloud from './cloud.js';
import { sharedTmdbKey, sharedOmdbKey } from './config.js';

// ---------- basics ----------
const FILE = 'on-my-list.json';
const K = { doc: 'oml.doc', cache: 'oml.cache', sync: 'oml.sync', tmdb: 'oml.tmdb', imdb: 'oml.imdb', owner: 'oml.owner', me: 'oml.me' };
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
let tcache = store.get(K.tmdb) || {};
let icache = store.get(K.imdb) || {};   // IMDb ratings by IMDb id: { r, checked }
let sync = store.get(K.sync) || {};
const empty = () => ({ v: 1, updatedAt: 0, shows: {}, log: {}, cfg: {} });

const shows = () => Object.values(doc?.shows || {}).filter(s => !s.del);
const logs = () => Object.values(doc?.log || {}).filter(l => !l.del);
const logsOf = sid => logs().filter(l => l.sid === sid).sort((a, b) => a.s - b.s || a.date.localeCompare(b.date));
const lastDone = sid => logsOf(sid).reduce((m, l) => Math.max(m, l.s), doc?.shows[sid]?.seen || 0);
const firstDate = sid => logsOf(sid).reduce((m, l) => (!m || l.date < m ? l.date : m), null);
const byTv = tv => shows().find(s => s.tvId === tv);
const tmdbKey = () => doc?.cfg?.tmdb || sharedTmdbKey || '';
const omdbKey = () => doc?.cfg?.omdb || sharedOmdbKey || '';

// Your own rating of a show: the average of the seasons you rated.
function myRating(sid) {
  if (!sid || !doc) return null;
  const r = logsOf(sid).filter(l => l.rating != null && isFinite(l.rating));
  return r.length ? { avg: r.reduce((m, l) => m + l.rating, 0) / r.length, n: r.length } : null;
}
// "7" or "7.5": no trailing .0 on thumbnails.
const rate1 = r => String(Math.round(r * 10) / 10);

function touch(o) { o.mt = Date.now(); doc.updatedAt = o.mt; }
function save(quiet) { if (settled()) advanceStale(); store.set(K.doc, doc); schedulePush(); if (!quiet) render(); }
function setShow(sid, patch) { const s = doc.shows[sid]; Object.assign(s, patch); touch(s); save(); }

// ---------- seasons you've already watched ----------
// Up Next and reminders should point at the season after the last one you've
// watched. If you logged Fargo S05, an old "Fargo S04" in Up Next moves on to S06.
// Stepping the season down by hand pins it, so a rewatch stays where you put it.
// Waits for the first copy from your account so a stale device can't undo a newer edit.
const settled = () => !cloud.enabled || !acct.first;
function advanceStale() {
  let n = 0;
  for (const s of shows()) {
    if (!s.sid || !['next', 'later'].includes(s.state) || s.pin === s.season) continue;
    const want = lastDone(s.sid) + 1;
    if ((s.season || 1) < want) { s.season = want; touch(s); n++; }
  }
  return n;
}

// ---------- what's the status of a show? ----------
const ACTIVE = ['watching', 'next', 'later', 'watchlist'];
function info(s) {
  const done = s.sid ? lastDone(s.sid) : 0;
  const want = ACTIVE.includes(s.state) ? (s.season || done + 1) : done + 1;
  const c = s.tvId && cache[s.tvId];
  if (!s.tvId) return { kind: 'nomatch', want, done };
  if (!c) return { kind: 'unknown', want, done };
  const t = today();
  const seasons = c.seasons.filter(x => x[0] > 0);
  const ns = seasons.find(x => x[0] === want);
  const lastSeason = seasons.reduce((m, x) => Math.max(m, x[0]), 0);
  const behind = seasons.filter(x => x[1] && x[1] <= t && x[0] > done).length;
  if (ns && ns[1] && ns[1] <= t) return { kind: 'out', want, done, behind, airing: !!(ns[2] && ns[2] >= t), finale: ns[2], premiere: ns[1], eps: ns[3] };
  if (ns && ns[1]) return { kind: 'soon', want, done, date: ns[1] };
  if (c.next && c.next.s >= want && c.next.date) return { kind: 'soon', want, done, date: c.next.date };
  if (ns) return { kind: 'announced', want, done };
  if (c.status === 'Ended') return { kind: 'ended', want, done, lastSeason };
  if (c.status === 'In Development') return { kind: 'dev', want, done };
  return { kind: 'waiting', want, done, status: c.status };
}
// Shows finished around this time last year (last month, this month or next
// month, one year back) whose next season is out now: a nudge to keep the habit.
function seasonal() {
  const t = new Date(), y = t.getFullYear(), m = t.getMonth();
  const ym = d => `${d.getFullYear()}-${pad(d.getMonth() + 1)}`;
  const from = ym(new Date(y - 1, m - 1, 1)) + '-01', to = ym(new Date(y - 1, m + 1, 1)) + '-31';
  const last = new Map();
  for (const l of logs()) if (l.date >= from && l.date <= to && (!last.has(l.sid) || l.s > last.get(l.sid).s)) last.set(l.sid, l);
  const out = [];
  for (const [sid, l] of last) {
    const s = doc.shows[sid];
    if (!s || s.del || ['watching', 'next', 'dropped'].includes(s.state)) continue;
    const i = info(s);
    if (i.kind !== 'out' || i.want <= l.s) continue;
    if (s.skipSeasonal === `${y}:${i.want}`) continue;
    out.push([s, i, l]);
  }
  // Closest to today's date first (last year's date moved forward one year).
  const gap = l => Math.abs(daysUntil(`${+l.date.slice(0, 4) + 1}${l.date.slice(4)}`));
  return out.sort((a, b) => gap(a[2]) - gap(b[2]) || a[0].name.localeCompare(b[0].name));
}
// Up Next only holds shows whose next season is officially out, dated or announced.
// If the show has ended, or no new season has been announced, it waits under
// "Waiting for news" and returns to Up Next by itself once a season is announced.
const confirmed = i => ['out', 'soon', 'announced', 'unknown', 'nomatch'].includes(i.kind);
const ordBy = (a, b) => (a.order ?? 0) - (b.order ?? 0);
const upNext = () => shows().filter(s => s.state === 'next' && confirmed(info(s))).sort(ordBy);
function nextNote(s) {
  const i = info(s);
  return confirmed(i) ? '' : i.kind === 'ended' ? '. But the show has ended' : `. ${S(i.want)} isn't announced yet, so it waits under Waiting for news`;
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
  if (i.kind === 'out') return i.airing ? 'Airing now' : 'Available';
  if (i.kind === 'soon') return `Premieres ${fmtDate(i.date)}`;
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
    id: j.id, name: j.name, imdb: j.externals?.imdb || null, img: j.image?.medium || null, big: j.image?.original || null,
    net: (j.network || j.webChannel)?.name || '', status: j.status, premiered: j.premiered, ended: j.ended,
    genres: j.genres || [], sum: strip(j.summary).slice(0, 900), url: j.url,
    seasons: (e.seasons || []).map(s => [s.number, s.premiereDate, s.endDate, s.episodeOrder]),
    next: n ? { s: n.season, e: n.number, date: n.airdate } : null, checked: Date.now(),
  };
}
async function fetchTv(tvId) {
  const j = await tm(`/shows/${tvId}?embed[]=seasons&embed[]=nextepisode`);
  if (!j) return null;
  cache[tvId] = slim(j);
  store.set(K.cache, cache);
  return cache[tvId];
}
async function fetchDetails(s) {
  const c = await fetchTv(s.tvId);
  if (!c) return;
  s = live(s);
  const patch = {};
  if (c.name !== s.name) patch.name = c.name;
  if (c.img !== s.img) patch.img = c.img;
  if (c.imdb && c.imdb !== s.imdb) patch.imdb = c.imdb;
  if (['tracking', 'next', 'later'].includes(s.state) && info(s).kind === 'ended') patch.state = 'done';
  if (Object.keys(patch).length) { Object.assign(s, patch); touch(s); save(true); }
}
const netMatch = (hint, net) => {
  const h = norm(hint), n = norm(net);
  if (!h || !n) return false;
  return n.includes(h) || h.includes(n) || (h === 'amazon' && n.includes('prime'));
};
// The list can be replaced by a synced copy while a lookup is waiting: edit the current one.
const live = s => (doc?.shows[s.sid]) || s;
function link(s, show, matched) {
  s = live(s);
  Object.assign(s, { tvId: show.id, name: show.name, imdb: show.externals?.imdb || s.imdb || null, img: show.image?.medium || null, matched });
  touch(s);
}
async function autoMatch(s) {
  if (s.imdb) {
    const exact = await tm('/lookup/shows?imdb=' + encodeURIComponent(s.imdb));
    if (exact) { link(s, exact, 'ok'); return; }
  }
  const q = s.q || s.name, qn = norm(q);
  const first = firstDate(s.sid);
  const res = (await tm('/search/shows?q=' + encodeURIComponent(q))) || [];
  res.forEach((r, i) => {
    const c = r.show, py = c.premiered ? +c.premiered.slice(0, 4) : null;
    let sc = 10 - i * 1.5;
    if (norm(c.name) === qn) sc += 4;
    if (netMatch(s.hint, (c.network || c.webChannel)?.name)) sc += 6;
    if (py && first && py > +first.slice(0, 4)) sc -= 12;
    if (s.year && py && Math.abs(py - s.year) <= 1) sc += 5;
    if (c.image) sc += 1;
    r.sc = sc;
  });
  res.sort((a, b) => b.sc - a.sc);
  const best = res[0];
  if (!best) { s = live(s); s.matched = 'none'; touch(s); return; }
  const sure = (res.length === 1 || best.sc - res[1].sc >= 4) &&
    (norm(best.show.name) === qn || netMatch(s.hint, (best.show.network || best.show.webChannel)?.name));
  link(s, best.show, sure ? 'auto' : 'check');
}

// ---------- TMDB (optional: "More like this" and wide artwork) ----------
const TMDB = 'https://api.themoviedb.org/3';
const TIMG = (p, size = 'w500') => p ? `https://image.tmdb.org/t/p/${size}${p}` : null;
async function tmdb(path) {
  const key = tmdbKey();
  if (!key) return null;
  const bearer = key.startsWith('eyJ');
  const url = TMDB + path + (bearer ? '' : (path.includes('?') ? '&' : '?') + 'api_key=' + encodeURIComponent(key));
  const r = await fetch(url, { headers: bearer ? { Authorization: 'Bearer ' + key } : {} });
  if (r.status === 401) throw new Error('TMDB did not accept the key. Check it in Settings.');
  if (!r.ok) return null;
  return r.json();
}
const tmdbBusy = {};
async function loadTmdb(tvId) {
  const c = cache[tvId];
  if (!tmdbKey() || !c || tmdbBusy[tvId]) return;
  const t = tcache[tvId];
  if (t && Date.now() - t.checked < 7 * 864e5) return;
  tmdbBusy[tvId] = true;
  try {
    let id = t?.id;
    if (!id && c.imdb) id = (await tmdb(`/find/${encodeURIComponent(c.imdb)}?external_source=imdb_id`))?.tv_results?.[0]?.id;
    if (!id) id = (await tmdb(`/search/tv?query=${encodeURIComponent(c.name)}${c.premiered ? '&first_air_date_year=' + c.premiered.slice(0, 4) : ''}`))?.results?.[0]?.id;
    if (!id) { tcache[tvId] = { none: true, checked: Date.now() }; return; }
    const d = await tmdb(`/tv/${id}?append_to_response=recommendations,similar`);
    if (!d) return;
    const recs = (d.recommendations?.results?.length ? d.recommendations.results : d.similar?.results || [])
      .filter(r => r.poster_path).slice(0, 18).map(r => ({ id: r.id, name: r.name, poster: r.poster_path, year: (r.first_air_date || '').slice(0, 4) }));
    tcache[tvId] = { id, poster: d.poster_path, backdrop: d.backdrop_path, recs, checked: Date.now() };
    store.set(K.tmdb, tcache);
  } catch (e) { toast(e.message); }
  finally { tmdbBusy[tvId] = false; if (detail && detailTv() === tvId) paintDetail(); }
}
async function openRec(id) {
  toast('Opening…');
  try {
    const ext = await tmdb(`/tv/${id}/external_ids`);
    let show = ext?.imdb_id ? await tm('/lookup/shows?imdb=' + encodeURIComponent(ext.imdb_id)) : null;
    if (!show && ext?.tvdb_id) show = await tm('/lookup/shows?thetvdb=' + ext.tvdb_id);
    if (!show) { toast('That show is not on TVmaze yet'); return; }
    if (!cache[show.id]) await fetchTv(show.id);
    openDetail({ tv: show.id });
  } catch (e) { toast(e.message); }
}

// ---------- IMDb ratings ----------
// TVmaze has no IMDb rating, so it comes from Cinemeta (Stremio's public catalog, no key
// needed) by IMDb id, or from OMDb when you add a free key in Settings. Ratings are kept
// on this device and refreshed weekly.
const IMDB_AGE = 7 * 864e5;
let imdbErr = '', imdbBusy = false;
const imdbTried = {};
async function omdbRating(id) {
  const r = await fetch(`https://www.omdbapi.com/?i=${encodeURIComponent(id)}&apikey=${encodeURIComponent(omdbKey())}`);
  let j = null;
  try { j = await r.json(); } catch { /* not JSON */ }
  if (r.status === 401 || /api key|limit/i.test(j?.Error || '')) {
    throw new Error(/limit/i.test(j?.Error || '') ? "OMDb's free daily limit was reached. IMDb ratings will continue tomorrow." : 'OMDb did not accept the key. Check it in Settings.');
  }
  if (!r.ok) throw new Error('OMDb error ' + r.status);
  const v = j?.Response === 'False' ? NaN : parseFloat(j?.imdbRating);
  return isFinite(v) ? v : null;
}
async function cinemeta(id) {
  const r = await fetch(`https://v3-cinemeta.strem.io/meta/series/${encodeURIComponent(id)}.json`);
  if (r.status === 404) return { r: null, bg: null };
  if (!r.ok) throw new Error('Cinemeta error ' + r.status);
  const m = (await r.json())?.meta;
  const v = parseFloat(m?.imdbRating);
  return { r: isFinite(v) ? v : null, bg: /^https:\/\//.test(m?.background || '') ? m.background : null };
}
const imdbFresh = id => { const e = icache[id]; return !!e && Date.now() - e.checked < (e.r == null ? 2 * 864e5 : IMDB_AGE); };
async function fetchImdb(id) {
  imdbTried[id] = Date.now();
  // Cinemeta gives the rating and a wide background; an OMDb key replaces the rating.
  let c = { r: null, bg: null };
  try { c = await cinemeta(id); } catch (e) { if (!omdbKey()) throw e; }
  icache[id] = { r: omdbKey() ? await omdbRating(id) : c.r, bg: c.bg, checked: Date.now() };
  store.set(K.imdb, icache);
}
async function loadImdb() {
  if (imdbBusy || !doc) return;
  const rated = new Set(logs().map(l => l.sid));
  const ids = [...new Map(shows().filter(s => s.imdb && s.state !== 'dropped' && !imdbFresh(s.imdb))
    .sort((a, b) => rated.has(b.sid) - rated.has(a.sid)).map(s => [s.imdb, s])).keys()];
  if (!ids.length) return;
  imdbBusy = true; imdbErr = '';
  let n = 0;
  try {
    for (const id of ids) {
      status.work = `Getting IMDb ratings ${++n} of ${ids.length}`; paintStatus();
      await fetchImdb(id);
      if (n % 10 === 0) { render(); if (detail) paintDetail(); }
      await sleep(120);
    }
  } catch (e) {
    imdbErr = e instanceof TypeError ? "Couldn't load IMDb ratings right now. They will load next time." : e.message;
    toast(imdbErr);
  } finally {
    imdbBusy = false; status.work = ''; render(); if (detail) paintDetail();
  }
}
// One show, when its page is open.
async function loadImdbOne(id) {
  if (!id || imdbBusy || (imdbFresh(id) && icache[id].bg !== undefined) || Date.now() - (imdbTried[id] || 0) < 10 * 60e3) return;
  imdbTried[id] = Date.now();
  try { await fetchImdb(id); } catch { return; }
  render(); if (detail) paintDetail();
}
const imdbOf = s => s?.imdb || cache[s?.tvId]?.imdb || null;
function imdbBadge(s) {
  const e = icache[imdbOf(s)];
  return e && e.r != null ? `<span class="imdbr" title="IMDb rating, out of 10">IMDb <b>${rate(e.r)}</b></span>` : '';
}

// Background job: link shows to TVmaze, then refresh season info.
let working = false;
async function work(force = false) {
  if (working || !doc) return;
  working = true;
  try {
    // Ended shows with nothing left to watch are finished, even before the next refresh.
    const over = shows().filter(s => ['tracking', 'next', 'later'].includes(s.state) && info(s).kind === 'ended');
    for (const s of over) { s.state = 'done'; touch(s); }
    if (over.length) save(true);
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
      (!cache[s.tvId] || !cache[s.tvId].big || (s.state !== 'done' && (force || Date.now() - cache[s.tvId].checked > maxAge))));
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
  loadImdb();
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
  const out = { v: 1, updatedAt: Math.max(a.updatedAt || 0, b.updatedAt || 0), shows: {}, log: {}, cfg: {} };
  let aNewer = 0;
  for (const f of ['shows', 'log']) {
    const A = a[f] || {}, B = b[f] || {};
    for (const id of new Set([...Object.keys(A), ...Object.keys(B)])) {
      const x = A[id], y = B[id];
      if (x && (!y || (x.mt || 0) > (y.mt || 0))) { out[f][id] = x; aNewer++; }
      else if (x && (x.mt || 0) === (y.mt || 0)) out[f][id] = x;
      else out[f][id] = y;
    }
  }
  const ca = a.cfg || {}, cb = b.cfg || {};
  if ((ca.mt || 0) > (cb.mt || 0)) { out.cfg = ca; aNewer++; } else if ((ca.mt || 0) === (cb.mt || 0) && a.cfg) out.cfg = ca; else out.cfg = cb;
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
  if (cloud.enabled) return cloudSchedule();
  if (!sync.gistId) return;
  clearTimeout(pushTimer);
  pushTimer = setTimeout(syncNow, 1500);
}
async function syncNow() {
  if (cloud.enabled) { if (acct.dirty) cloudPush(); return; }
  if (!sync.token || !sync.gistId) return;
  if (syncing) { again = true; return; }
  syncing = true; status.sync = 'Syncing…'; paintStatus();
  try {
    const remote = await pullRemote();
    const hadDoc = !!doc;
    const [merged, aNewer0] = merge(doc || empty(), remote);
    doc = merged;
    const aNewer = aNewer0 + advanceStale();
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

// ---------- accounts and live sync (Firebase) ----------
// Signed in, the list lives in the person's account and every device sees
// changes within seconds. A copy stays on the device so the app opens offline.
let user = null;
let authReady = !cloud.enabled;
let authMode = 'in';
const acct = { state: '', err: '', dirty: false, last: 0, unwatch: null, first: true, migrated: false };
const AUTH_ERR = {
  'auth/invalid-credential': "That email and password don't match. Try again or reset your password.",
  'auth/wrong-password': "That email and password don't match. Try again or reset your password.",
  'auth/user-not-found': "There's no account with that email yet. Create one instead.",
  'auth/invalid-email': "That doesn't look like an email address.",
  'auth/missing-email': 'Enter your email address.',
  'auth/missing-password': 'Enter your password.',
  'auth/email-already-in-use': 'There is already an account with that email. Sign in instead.',
  'auth/weak-password': 'Choose a password with at least 6 characters.',
  'auth/too-many-requests': 'Too many tries. Wait a few minutes, or reset your password.',
  'auth/network-request-failed': "Couldn't reach the server. Check your connection.",
  'auth/popup-closed-by-user': 'Google sign-in was closed before it finished.',
  'auth/cancelled-popup-request': 'Google sign-in was closed before it finished.',
  'auth/popup-blocked': 'The browser blocked the Google window. Allow pop-ups for this site, or use email and password.',
  'auth/unauthorized-domain': "Google sign-in isn't allowed on this address yet. Use email and password for now.",
  'auth/operation-not-allowed': "This way of signing in isn't turned on yet. Use the other option.",
  'auth/requires-recent-login': 'For safety, sign out, sign in again, and then delete your account.',
};
const authErr = e => AUTH_ERR[e?.code] || 'Something went wrong. Please try again.';
const syncErr = e => e?.code === 'permission-denied' ? 'Your list could not be opened. Sign out and in again.'
  : "You're offline. Changes are saved on this device and will sync when you're back online.";

async function startAccounts() {
  try { await cloud.onUser(signedIn); }
  catch { authReady = true; acct.err = "Couldn't load sign-in. Check your connection and reload."; render(); }
}
function signedIn(u) {
  if (acct.unwatch) { acct.unwatch(); acct.unwatch = null; }
  user = u; authReady = true;
  if (!u) { render(); return; }
  const owner = store.get(K.owner);
  if (owner && owner !== u.uid) { doc = null; store.del(K.doc); }
  // A list made on this device before accounts existed moves into the account.
  acct.migrated = !owner && !!doc && (shows().length > 0 || logs().length > 0);
  store.set(K.owner, u.uid);
  if (sync.token) { sync = {}; store.del(K.sync); }
  acct.first = true; acct.state = 'syncing'; acct.err = '';
  render();
  acct.unwatch = cloud.watch(u.uid, onRemote, e => { acct.state = 'err'; acct.err = syncErr(e); paintStatus(); });
}
function onRemote(remote) {
  const first = acct.first; acct.first = false;
  if (!remote && !doc) { acct.state = 'ok'; render(); return; }
  const hadDoc = !!doc;
  const [merged, localNewer] = merge(doc || empty(), remote || empty());
  const remoteNewer = doc && remote ? merge(remote, doc)[1] : 1;
  doc = merged;
  const advanced = advanceStale();
  store.set(K.doc, doc);
  if (localNewer || advanced || !remote) cloudSchedule(0);
  else if (!acct.dirty) { acct.state = 'ok'; acct.err = ''; acct.last = Date.now(); }
  if (remoteNewer || advanced) { render(); if (detail) paintDetail(); } else paintStatus();
  if (first && acct.migrated) { acct.migrated = false; toast('Your list on this device is now saved to your account'); }
  if (!hadDoc && shows().length) work();
}
let cloudTimer, cloudBusy = false, cloudAgain = false;
function cloudSchedule(ms = 1200) {
  if (!user) return;
  acct.dirty = true;
  clearTimeout(cloudTimer); cloudTimer = setTimeout(cloudPush, ms);
}
async function cloudPush() {
  if (!user || user.pending || !doc) return;
  if (cloudBusy) { cloudAgain = true; return; }
  cloudBusy = true; acct.state = 'syncing'; paintStatus();
  const uidNow = user.uid, local = doc;
  try {
    const out = await cloud.save(uidNow, remote => {
      if (!remote) return local;
      const [m, localNewer] = merge(local, remote);
      return localNewer ? m : null;
    });
    if (user?.uid !== uidNow) return;
    if (out && doc) { [doc] = merge(doc, out); store.set(K.doc, doc); }
    acct.dirty = false; acct.state = 'ok'; acct.err = ''; acct.last = Date.now();
  } catch (e) {
    acct.state = 'err'; acct.err = syncErr(e);
  } finally {
    cloudBusy = false; paintStatus();
    if (cloudAgain) { cloudAgain = false; cloudPush(); }
  }
}
function leaveAccount() {
  if (acct.unwatch) { acct.unwatch(); acct.unwatch = null; }
  clearTimeout(cloudTimer);
  Object.assign(acct, { state: '', err: '', dirty: false, last: 0 });
  doc = null; undoState = null; store.del(K.doc); store.del(K.owner); store.del(K.me);
  if (detail) closeDetail();
  if (modal) closeModal();
  if (location.hash && location.hash !== '#home') location.hash = '#home';
}

// ---------- status line ----------
const status = { work: '', sync: '', err: '' };
function paintStatus() {
  const el = $('#status');
  if (!el) return;
  const serr = cloud.enabled ? (user ? acct.err || (acct.dirty && !navigator.onLine ? syncErr() : '') : '') : sync.err;
  const msg = status.work || status.sync || status.err || serr || '';
  el.textContent = msg;
  el.className = 'status' + ((status.err || serr) && !status.work && !status.sync ? ' bad' : '') + (msg ? '' : ' idle');
  const me = $('#me');
  if (me) {
    const u = cloud.enabled && user && !user.pending ? user : null;
    if (u) store.set(K.me, { n: u.displayName || u.email || '', p: u.photoURL || '' });
    const m = u ? { n: u.displayName || u.email || '', p: u.photoURL || '' } : cloud.enabled && user ? store.get(K.me) : null;
    me.hidden = !m && cloud.enabled;
    if (!cloud.enabled) { me.innerHTML = '⚙'; me.setAttribute('aria-label', 'Settings'); }
    else if (m) {
      const key = m.n + m.p;
      if (me.dataset.k !== key) { me.dataset.k = key; me.innerHTML = m.p ? `<img src="${esc(m.p)}" alt="" referrerpolicy="no-referrer">` : initials(m.n); }
      me.setAttribute('aria-label', `Your profile: ${m.n}`); me.title = m.n;
    }
  }
  const dot = $('#syncdot');
  if (dot) dot.className = 'dot ' + (cloud.enabled
    ? (!user ? 'off' : acct.err ? 'bad' : acct.state === 'syncing' || acct.dirty ? 'busy' : 'ok')
    : (!sync.gistId ? 'off' : sync.err ? 'bad' : 'ok'));
}

// ---------- icons ----------
const ic = (d, extra = '') => `<svg class="ic" viewBox="0 0 24 24" aria-hidden="true" ${extra}>${d}</svg>`;
const I = {
  x: ic('<path d="M6 6l12 12M18 6L6 18"/>'),
  more: ic('<circle cx="5" cy="12" r="1.6" class="f"/><circle cx="12" cy="12" r="1.6" class="f"/><circle cx="19" cy="12" r="1.6" class="f"/>'),
  home: ic('<path d="M4 11l8-7 8 7v8a1 1 0 0 1-1 1h-4v-6h-6v6H5a1 1 0 0 1-1-1z"/>'),
  bookmark: ic('<path d="M7 4h10a1 1 0 0 1 1 1v15l-6-4-6 4V5a1 1 0 0 1 1-1z"/>'),
  search: ic('<circle cx="11" cy="11" r="6.5"/><path d="M20 20l-4.2-4.2"/>'),
  chart: ic('<path d="M5 20V10M12 20V4M19 20v-7"/>'),
  clock: ic('<circle cx="12" cy="12" r="8"/><path d="M12 7.5V12l3 2"/>'),
  gear: ic('<circle cx="12" cy="12" r="3"/><path d="M19.4 15a1.7 1.7 0 0 0 .3 1.8l.1.1a2 2 0 1 1-2.8 2.8l-.1-.1a1.7 1.7 0 0 0-1.8-.3 1.7 1.7 0 0 0-1 1.5V21a2 2 0 1 1-4 0v-.1a1.7 1.7 0 0 0-1.1-1.5 1.7 1.7 0 0 0-1.8.3l-.1.1a2 2 0 1 1-2.8-2.8l.1-.1a1.7 1.7 0 0 0 .3-1.8 1.7 1.7 0 0 0-1.5-1H3a2 2 0 1 1 0-4h.1a1.7 1.7 0 0 0 1.5-1.1 1.7 1.7 0 0 0-.3-1.8l-.1-.1a2 2 0 1 1 2.8-2.8l.1.1a1.7 1.7 0 0 0 1.8.3H9a1.7 1.7 0 0 0 1-1.5V3a2 2 0 1 1 4 0v.1a1.7 1.7 0 0 0 1 1.5 1.7 1.7 0 0 0 1.8-.3l.1-.1a2 2 0 1 1 2.8 2.8l-.1.1a1.7 1.7 0 0 0-.3 1.8V9a1.7 1.7 0 0 0 1.5 1H21a2 2 0 1 1 0 4h-.1a1.7 1.7 0 0 0-1.5 1z"/>'),
  play: ic('<path d="M8 5l11 7-11 7z" class="f"/>'),
  queue: ic('<path d="M4 7h11M4 12h11M4 17h7M17 14l4 3-4 3z"/>'),
  check: ic('<path d="M5 12.5l4.5 4.5L19 7.5"/>'),
  bell: ic('<path d="M6 16V11a6 6 0 1 1 12 0v5l1.5 2h-15z"/><path d="M10 20.5a2 2 0 0 0 4 0"/>'),
  left: ic('<path d="M15 5l-7 7 7 7"/>'),
  right: ic('<path d="M9 5l7 7-7 7"/>'),
  down: ic('<path d="M6 9l6 6 6-6"/>'),
  plus: ic('<path d="M12 5v14M5 12h14"/>'),
  minus: ic('<path d="M5 12h14"/>'),
  sync: ic('<path d="M20 11a8 8 0 0 0-14.5-4.5L4 8M4 4v4h4M4 13a8 8 0 0 0 14.5 4.5L20 16M20 20v-4h-4"/>'),
  ext: ic('<path d="M14 4h6v6M20 4l-9 9M18 14v5a1 1 0 0 1-1 1H5a1 1 0 0 1-1-1V7a1 1 0 0 1 1-1h5"/>'),
};
const STAR = '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M12 2.8l2.8 5.9 6.4.8-4.7 4.4 1.2 6.4L12 17.2l-5.7 3.1 1.2-6.4-4.7-4.4 6.4-.8z"/></svg>';
function stars(r, cls = '') {
  const p = r == null ? 0 : Math.max(0, Math.min(100, r * 10));
  return `<span class="stars ${cls}" style="--p:${p}%" role="img" aria-label="${r == null ? 'Not rated' : `Rated ${rate(r)} out of 10`}"><span class="s0">${STAR.repeat(10)}</span><span class="s1">${STAR.repeat(10)}</span></span>`;
}

// ---------- render helpers ----------
const bigImg = s => tcache[s.tvId]?.poster ? TIMG(tcache[s.tvId].poster, 'w780') : cache[s.tvId]?.big || s.img || cache[s.tvId]?.img;
const smallImg = s => s.img || cache[s.tvId]?.img || (tcache[s.tvId]?.poster ? TIMG(tcache[s.tvId].poster, 'w342') : null);
const initials = n => esc((n || '?').split(/\s+/).filter(Boolean).slice(0, 2).map(w => w[0]).join('').toUpperCase());
function pimg(s, big = false) {
  const src = big ? bigImg(s) : smallImg(s);
  return src ? `<img class="pimg" src="${esc(src)}" alt="" loading="lazy" decoding="async">` : `<span class="pimg ph">${initials(s.name)}</span>`;
}
const net = s => cache[s.tvId]?.net || s.hint || '';
const imdbUrl = s => s.imdb ? `https://www.imdb.com/title/${encodeURIComponent(s.imdb)}/` : `https://www.imdb.com/find/?q=${encodeURIComponent(s.name)}&s=tt&ttype=tv`;
const ref = s => s.sid ? `data-sid="${esc(s.sid)}"` : `data-tv="${esc(s.tvId)}"`;
const rail = (id, items) => `<div class="rail" id="${id}" tabindex="-1">${items}</div>`;
const railNav = id => `<span class="rnav"><button class="gbtn sm" data-act="railPrev" data-rail="${id}" aria-label="Scroll left">${I.left}</button><button class="gbtn sm" data-act="railNext" data-rail="${id}" aria-label="Scroll right">${I.right}</button></span>`;
const head = (title, count, extra = '') => `<div class="sh"><h2>${title}</h2>${count != null ? `<span class="count">${count}</span>` : ''}${extra}</div>`;
// Your rating on a poster: "7 ★" (the average of the seasons you rated).
function rbadge(s) {
  const m = myRating(s.sid);
  return m ? `<span class="rbadge" title="Your rating${m.n > 1 ? `: average of ${m.n} seasons` : ''}"><b>${rate1(m.avg)}</b>${STAR}</span>` : '';
}
function card(s, chip = '', sub = '', chipCls = '') {
  return `<button class="rc" data-act="open" ${ref(s)}>${pimg(s, true)}${rbadge(s)}${chip ? `<span class="chip ${chipCls}">${esc(chip)}</span>` : ''}
    <span class="rcov"><b>${esc(s.name)}</b>${sub ? `<small>${esc(sub)}</small>` : ''}</span></button>`;
}

// ---------- views ----------
function vWelcome() {
  return `<section class="welcome wrap">
    <h1>On My List</h1>
    <p class="lead">Track what you're streaming, what's up next, and when your shows come back.</p>
    <div class="two">
      ${cloud.enabled ? `<div class="glass panel">
        <h2>Start your list</h2>
        <p>Find the shows you're watching and add them to Streaming or Up Next. You can also bring in your IMDb watchlist from the Watchlist tab.</p>
        <button class="btn pri" data-act="startEmpty" data-go="search">Find shows</button>
      </div>` : ''}
      <div class="glass panel">
        <h2>Import an Excel list</h2>
        <p>Choose an <b>On My List</b> workbook. The TV sheets from 2019 onward become your history, and the Now / Next columns become Streaming and Up Next.</p>
        <label class="btn ${cloud.enabled ? '' : 'pri '}file">Choose .xlsx file<input type="file" id="xlsx" accept=".xlsx"></label>
        <div id="importPreview"></div>
      </div>
      ${cloud.enabled ? '' : `<div class="glass panel">
        <h2>Already set up on another device?</h2>
        <p>Connect GitHub sync to load your list here.</p>
        ${syncForm()}
        <p class="fine">Or <button class="link" data-act="startEmpty">start with an empty list</button>.</p>
      </div>`}
    </div>
  </section>`;
}

function vAuth() {
  if (!authReady) return `<p class="wrap fine loading">Loading…</p>`;
  const up = authMode === 'up', reset = authMode === 'reset';
  return `<section class="auth">
    <div class="authcard glass">
      <img class="authlogo" src="icon-192.png" alt="">
      <h1>${reset ? 'Reset your password' : up ? 'Create your account' : 'Welcome back'}</h1>
      <p class="lead">${reset ? "Enter your email and we'll send you a link to choose a new password." : 'Track what you\'re streaming, what\'s up next, and when your shows come back. Your list syncs to every device you sign in on.'}</p>
      ${reset ? '' : `<div class="authtabs" role="group" aria-label="Sign in or create an account">
        <button type="button" data-act="authMode" data-m="in" aria-pressed="${!up}">Sign in</button>
        <button type="button" data-act="authMode" data-m="up" aria-pressed="${up}">Create account</button>
      </div>`}
      <form data-form="auth" class="stackf" novalidate>
        ${up ? `<label for="an">Your name</label><input id="an" name="name" autocomplete="name" placeholder="What friends call you">` : ''}
        <label for="ae">Email</label><input id="ae" name="email" type="email" autocomplete="${up ? 'email' : 'username'}" inputmode="email" required>
        ${reset ? '' : `<label for="ap">Password</label><input id="ap" name="password" type="password" autocomplete="${up ? 'new-password' : 'current-password'}" minlength="6" required>${up ? '<p class="fine">At least 6 characters.</p>' : ''}`}
        <p class="autherr" role="alert" hidden></p>
        <button class="btn pri wide">${reset ? 'Send reset link' : up ? 'Create account' : 'Sign in'}</button>
      </form>
      ${reset ? '' : `<div class="or"><span>or</span></div>
      <button type="button" class="btn wide google" data-act="google"><svg viewBox="0 0 24 24" aria-hidden="true"><path fill="#4285F4" d="M23.5 12.3c0-.8-.1-1.6-.2-2.3H12v4.5h6.5a5.6 5.6 0 0 1-2.4 3.6v3h3.9c2.2-2.1 3.5-5.1 3.5-8.8z"/><path fill="#34A853" d="M12 24c3.2 0 6-1.1 7.9-2.9l-3.9-3c-1 .7-2.4 1.2-4 1.2-3.1 0-5.7-2.1-6.7-4.9h-4v3.1A12 12 0 0 0 12 24z"/><path fill="#FBBC05" d="M5.3 14.4a7.2 7.2 0 0 1 0-4.7V6.6h-4a12 12 0 0 0 0 10.9z"/><path fill="#EA4335" d="M12 4.8c1.8 0 3.3.6 4.6 1.8l3.4-3.4A12 12 0 0 0 1.3 6.6l4 3.1C6.3 6.9 8.9 4.8 12 4.8z"/></svg>Continue with Google</button>`}
      <p class="fine authlinks">${reset ? '<button class="link" data-act="authMode" data-m="in">Back to sign in</button>' : up ? '' : '<button class="link" data-act="authMode" data-m="reset">Forgot your password?</button>'}</p>
    </div>
  </section>`;
}
function authFail(msg) {
  const p = $('.autherr'); if (p) { p.textContent = msg; p.hidden = false; }
  const b = $('form[data-form=auth] .btn.pri'); if (b) { b.disabled = false; b.textContent = b.dataset.label || b.textContent; }
}

function vHome() {
  if (!doc) return vWelcome();
  const all = shows();
  const ord = (a, b) => (a.order ?? 0) - (b.order ?? 0);
  const watching = all.filter(s => s.state === 'watching').sort(ord);
  const next = upNext();
  const held = all.filter(s => s.state === 'next' && !confirmed(info(s)));
  const later = all.filter(s => s.state === 'later').sort((a, b) => (a.remindAt || '').localeCompare(b.remindAt || ''));
  const due = later.filter(s => (s.remindAt || '') <= thisMonth());
  const tracked = all.filter(s => s.state === 'tracking').map(s => [s, info(s)]);
  const sea = seasonal();
  const seaIds = new Set(sea.map(([s]) => s.sid));
  const out = tracked.filter(([s, i]) => i.kind === 'out' && !seaIds.has(s.sid)).sort((a, b) => (b[1].premiere || '').localeCompare(a[1].premiere || ''));
  const soon = tracked.filter(([, i]) => i.kind === 'soon').sort((a, b) => a[1].date.localeCompare(b[1].date));
  const wait = [...tracked, ...held.map(s => [s, info(s)])].filter(([, i]) => !['out', 'soon'].includes(i.kind)).sort((a, b) => a[0].name.localeCompare(b[0].name));
  const review = all.filter(s => s.matched === 'check' || s.matched === 'none' || (!s.tvId && s.state !== 'dropped')).length;

  return `
  <section class="stream">
    <div class="amb" id="amb"></div>
    <div class="wrap">${head('Streaming', watching.length, watching.length > 1 ? `<span class="rnav"><button class="gbtn sm" data-act="deckPrev" aria-label="Previous show">${I.left}</button><button class="gbtn sm" data-act="deckNext" aria-label="Next show">${I.right}</button></span>` : '')}</div>
    ${watching.length ? `<div class="deck" id="deck" tabindex="0" aria-label="Shows you're streaming">${watching.map(s => {
      const note = shortStatus(s);
      return `<button class="dcard" data-act="open" data-sid="${esc(s.sid)}" data-bg="${esc(bigImg(s) || '')}">
        ${pimg(s, true)}${rbadge(s)}
        <span class="chip">${esc(S(s.season))}</span>
        <span class="dov"><b>${esc(s.name)}</b><small>${esc([net(s), note !== 'Available' ? note : ''].filter(Boolean).join(' · '))}</small></span>
      </button>`;
    }).join('')}</div>
    <div class="dots" id="dots">${watching.map((s, k) => `<i class="${k ? '' : 'on'}"></i>`).join('')}</div>`
    : `<p class="wrap emptynote">Nothing streaming right now. Pick something from Up Next below.</p>`}
  </section>

  ${due.length ? `<section class="wrap"><div class="glass panel due">
    <h2>Reminders</h2>
    ${due.map(s => `<div class="drow">
      <button class="thumb" data-act="open" data-sid="${esc(s.sid)}">${pimg(s)}</button>
      <div class="rt"><b>${esc(s.name)}</b><small>Reminder for ${esc(fmtMonth(s.remindAt))} · ${esc(S(s.season))} · ${esc(shortStatus(s))}</small></div>
      <button class="btn pri sm" data-act="setst" data-st="watching" data-sid="${esc(s.sid)}">Start</button>
    </div>`).join('')}
  </div></section>` : ''}

  <section>
    <div class="wrap">${head('Up Next', next.length, next.length > 1 ? `<span class="hint2">Hold and drag to reorder</span>${railNav('rNext')}` : '')}</div>
    ${!next.length ? `<p class="wrap emptynote">Your queue is empty. Add a show from Search, or from New seasons out.</p>`
      : rail('rNext', next.map((s, n) => card(s, `${n + 1} · ${S(s.season)}`, [net(s), shortStatus(s)].filter(Boolean).join(' · '))).join(''))}
  </section>

  ${sea.length ? `<section class="wrap"><div class="glass panel due seasonal">
    <h2>This time last year</h2>
    <p class="fine">You watched these around ${MONTH_LONG[new Date().getMonth()]} last year, and the next season is out now.</p>
    ${sea.slice(0, folds.sea ? sea.length : 3).map(([s, i, l]) => `<div class="drow">
      <button class="thumb" data-act="open" data-sid="${esc(s.sid)}">${pimg(s)}</button>
      <div class="rt"><span class="tl">Time for <b>${esc(s.name)}</b> ${esc(S(i.want))}</span><small>You finished ${esc(S(l.s))} in ${esc(fmtMonth(l.date.slice(0, 7)))} · ${esc(S(i.want))} ${i.airing ? 'airing now' : 'out now'}${i.behind > 1 ? ` · ${i.behind} seasons to catch up` : ''}${net(s) ? ' · ' + esc(net(s)) : ''}</small></div>
      <div class="sea-acts"><button class="btn pri sm" data-act="seaAdd" data-sid="${esc(s.sid)}">${I.plus}<span>Up Next</span></button>
      <button class="gbtn sm" data-act="seaSkip" data-sid="${esc(s.sid)}" aria-label="Not now: hide ${esc(s.name)}" title="Not now">${I.x}</button></div>
    </div>`).join('')}
    ${sea.length > 3 ? `<button class="link sm seamore" data-act="seaMore">${folds.sea ? 'Show fewer' : `Show ${sea.length - 3} more`}</button>` : ''}
  </div></section>` : ''}

  ${out.length ? `<section>
    <div class="wrap">${head('New seasons out', out.length, railNav('rOut'))}</div>
    ${rail('rOut', out.map(([s, i]) => card(s, `${S(i.want)} ${i.airing ? 'airing' : 'out'}`, i.behind > 1 ? `${i.behind} seasons to catch up` : `Premiered ${fmtDate(i.premiere)}`, 'hot')).join(''))}
  </section>` : ''}

  ${soon.length ? `<section>
    <div class="wrap">${head('Coming back', soon.length, railNav('rSoon'))}</div>
    ${rail('rSoon', soon.map(([s, i]) => card(s, `${+i.date.slice(8)} ${MON[+i.date.slice(5, 7) - 1]}${i.date.slice(0, 4) !== today().slice(0, 4) ? ' ' + i.date.slice(0, 4) : ''}`, `${S(i.want)} · ${inDays(daysUntil(i.date))}`, 'blue')).join(''))}
  </section>` : ''}

  ${later.length - due.length ? `<section>
    <div class="wrap">${head('Remind me later', later.length - due.length, railNav('rLater'))}</div>
    ${rail('rLater', later.filter(s => !due.includes(s)).map(s => card(s, fmtMonth(s.remindAt), `${S(s.season)} · ${shortStatus(s)}`, 'blue')).join(''))}
  </section>` : ''}

  ${wait.length ? `<section>
    <div class="wrap">${head('Waiting for news', wait.length, railNav('rWait'))}</div>
    <div class="rail stories" id="rWait">${wait.map(([s, i]) => `<button class="story" data-act="open" data-sid="${esc(s.sid)}" title="${esc(s.name + ': ' + statusText(s, i))}">${pimg(s)}<span>${esc(s.name)}</span></button>`).join('')}</div>
  </section>` : ''}

  ${review ? `<section class="wrap"><p class="glass notice">${review} show${review > 1 ? 's' : ''} may be linked to the wrong title or need a link. <a href="#review">Check them</a></p></section>` : ''}`;
}

function vWatchlist() {
  if (!doc) return vWelcome();
  const list = shows().filter(s => s.state === 'watchlist').sort((a, b) => (b.mt || 0) - (a.mt || 0));
  return `<section class="wrap page">
    <h1 class="pt">Watchlist</h1>
    <p class="sub">Shows you want to try someday. Open one and tap Up Next or Streaming when you're ready.</p>
    <div class="glass panel">
      <h2 class="h3">Bring in your IMDb watchlist</h2>
      <p class="fine">On IMDb, open <a href="https://www.imdb.com/list/watchlist" target="_blank" rel="noopener">Your Watchlist</a>, then the ⋯ menu → <b>Export</b>. Choose the downloaded .csv file here. TV series and mini-series are added; movies are skipped. Importing again only adds new titles.</p>
      <label class="btn pri file">Import IMDb watchlist (.csv)<input type="file" id="imdbcsv" accept=".csv,text/csv"></label>
      <div id="wlPreview"></div>
    </div>
    ${list.length ? `<div class="grid">${list.map(s => card(s, '', [cache[s.tvId]?.premiered?.slice(0, 4) || s.year, net(s)].filter(Boolean).join(' · '))).join('')}</div>`
      : '<p class="emptynote">Nothing here yet. Import from IMDb, or use Search and tap Watchlist on a show.</p>'}
  </section>`;
}

let searchQ = '', searchRes = null, searching = false, searchErr = '';
function vSearch() {
  return `<section class="wrap page">
    <h1 class="pt">Find a show</h1>
    <input id="addq" class="glass search" type="search" placeholder="Search for a TV show" aria-label="Search for a TV show" value="${esc(searchQ)}" autocomplete="off">
    <div id="addres">${resultsHtml()}</div>
  </section>`;
}
function resultsHtml() {
  if (searching) return '<p class="fine">Searching…</p>';
  if (searchErr) return `<p class="bad">${esc(searchErr)}</p>`;
  if (!searchRes) return '<p class="fine">Tap a result to see it full screen, then choose Watchlist, Up Next or Streaming.</p>';
  if (!searchRes.length) return '<p class="fine">No shows found.</p>';
  return `<div class="grid">${searchRes.map(r => {
    const c = r.show, mine = byTv(c.id);
    const s = mine || { tvId: c.id, name: c.name, img: c.image?.medium };
    return card(s, mine ? 'On your list' : '', [c.premiered?.slice(0, 4), (c.network || c.webChannel)?.name].filter(Boolean).join(' · '));
  }).join('')}</div>`;
}
let searchTimer;
async function runSearch(q) {
  searchQ = q;
  if (!q.trim()) { searchRes = null; paintResults(); return; }
  searching = true; searchErr = ''; paintResults();
  try {
    const res = await tm('/search/shows?q=' + encodeURIComponent(q));
    if (searchQ !== q) return;
    searchRes = res || [];
    for (const r of searchRes) if (!cache[r.show.id]) cache[r.show.id] = { ...slim(r.show), checked: 0 };
  } catch (e) { searchErr = e instanceof TypeError ? "Couldn't reach TVmaze. Check your connection." : e.message; }
  searching = false; paintResults();
}
function paintResults() { const el = $('#addres'); if (el) el.innerHTML = resultsHtml(); }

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
  const top = [...rated].sort((a, b) => b.rating - a.rating).slice(0, 6);
  const name = sid => doc.shows[sid]?.name || '?';
  return `<section class="wrap page">
    <h1 class="pt">Seasons finished</h1>
    <div class="figs">
      <div class="glass"><b>${L.length}</b><span>seasons</span></div>
      <div class="glass"><b>${new Set(L.map(l => l.sid)).size}</b><span>shows</span></div>
      <div class="glass"><b>${avg ? rate(avg) : '–'}</b><span>average rating</span></div>
      <div class="glass"><b>${(years[y0] || []).length}</b><span>this year</span></div>
    </div>
    <div class="two">
      <div class="glass panel"><h2 class="h3">Seasons per year</h2>
        <div class="bars">${yList.map(y => { const r = years[y].filter(l => l.rating != null); const a = r.length ? r.reduce((m, l) => m + l.rating, 0) / r.length : null;
          return `<div class="yb"><span>${esc(y)}</span><i style="width:${(years[y].length / maxN * 100).toFixed(1)}%"></i><em>${years[y].length}${a ? ` · avg ${rate(a)}` : ''}</em></div>`; }).join('')}</div></div>
      <div class="glass panel"><h2 class="h3">Highest rated</h2>
        <ol class="toplist">${top.map(l => `<li><button class="link" data-act="open" data-sid="${esc(l.sid)}">${esc(name(l.sid))} ${esc(S(l.s))}</button><span class="hr"><b>${rate(l.rating)}</b>${imdbBadge(doc.shows[l.sid])}</span></li>`).join('')}</ol></div>
    </div>
    <div class="sh"><h2>All seasons</h2><input id="hq" class="glass search sm" type="search" placeholder="Filter by show" aria-label="Filter by show" value="${esc(histQ)}"></div>
    <ul class="hlist" id="hbody">${histRows(L)}</ul>
    ${finished.length ? `<details class="fold" id="fDone" ${folds.fDone ? 'open' : ''}><summary>${head('Finished shows', finished.length, `<span class="link sm">${folds.fDone ? 'Hide' : 'Show'}</span>`)}</summary>
      <div class="grid mini">${finished.map(s => card(s, s.state === 'dropped' ? 'Dropped' : '', '')).join('')}</div></details>` : ''}
  </section>`;
}
let histQ = '';
const folds = {};
document.addEventListener('toggle', e => { if (e.target.id) { folds[e.target.id] = e.target.open; } }, true);
function histRows(L) {
  const q = norm(histQ);
  return L.filter(l => !q || norm(doc.shows[l.sid]?.name).includes(q)).slice(0, q ? 400 : 150).map(l => {
    const s = doc.shows[l.sid] || {};
    return `<li><button class="hrow" data-act="editLog" data-id="${esc(l.id)}">
      <span class="thumb">${pimg(s)}</span>
      <span class="rt"><b>${esc(s.name || '?')} <span class="mute">${esc(S(l.s))}</span></b><small>${esc(fmtDate(l.date))}${l.no ? ` · #${esc(l.no)}` : ''}</small></span>
      <span class="hr"><b>${rate(l.rating)}</b>${STAR}${imdbBadge(s)}</span></button></li>`;
  }).join('');
}

// The shows you marked as finished most recently: the latest finished season of each.
let recentN = 20;
const badBg = new Set();   // wide backgrounds that failed to load: fall back to the poster
const ago = d => d >= 0 ? 'today' : d === -1 ? 'yesterday' : d > -45 ? `${-d} days ago` : d > -700 ? `${Math.round(-d / 30.4)} months ago` : `${Math.round(-d / 365)} years ago`;
let recentView = 'cal', recentMonths = 4, recentYear = null;   // recentYear: null = latest months, or a year to browse
const DOW = ['M', 'T', 'W', 'T', 'F', 'S', 'S'];
// A show from an earlier year can be queued again, unless it's already queued/streaming or has nothing left to watch.
const canQueue = s => !!s && !['next', 'watching', 'dropped'].includes(s.state) && info(s).kind !== 'ended';
// One month as a calendar: days you finished a season show that show's poster.
// Past days, today and days still to come each get their own tint. `ago` marks the earlier-year side.
function calMonth(y, m, byDay, ago) {
  const key = d => `${y}-${pad(m + 1)}-${pad(d)}`;
  const first = (new Date(y, m, 1).getDay() + 6) % 7, n = new Date(y, m + 1, 0).getDate();
  const t = today(), older = y < new Date().getFullYear();
  let count = 0, cells = '';
  for (let k = 0; k < first; k++) cells += '<i class="cd blank"></i>';
  for (let d = 1; d <= n; d++) {
    const k = key(d), L = byDay[k];
    const cls = `cd ${k < t ? 'past' : k > t ? 'future' : 'now'}`;
    if (!L) { cells += `<span class="${cls}"><b>${d}</b>${k === t ? '<em class="td">Today</em>' : ''}</span>`; continue; }
    count += L.length;
    const l = L[0], s = doc.shows[l.sid];
    const label = L.map(x => `${doc.shows[x.sid]?.name || '?'} ${S(x.s)}`).join(', ');
    const add = older && L.length === 1 && canQueue(s);
    const queued = older && L.length === 1 && s.state === 'next';
    cells += `<div class="${cls} has${add ? ' canadd' : ''}"><button class="cdo" data-act="day" data-d="${k}" title="${esc(label)}" aria-label="${esc(`${fmtDate(k)}: ${label}`)}">${pimg(s)}</button><b>${d}</b><em>${esc(S(l.s))}</em>${L.length > 1 ? `<u>+${L.length - 1}</u>` : ''}${queued ? `<s title="In Up Next" aria-label="In Up Next">${I.check}</s>` : ''}${add ? `<button class="qa" data-act="calAdd" data-sid="${esc(s.sid)}" aria-label="Add ${esc(s.name)} to Up Next">+ Up Next</button>` : ''}</div>`;
  }
  return `<div class="glass mon${ago ? ' ago' : ''}">
    <header><h3><span class="yr">${y}</span><span class="mn">${MONTH_LONG[m]}${ago ? ' · last year' : ''}</span></h3><span class="mc">${count ? `${count} season${count > 1 ? 's' : ''} finished` : 'nothing finished'}</span></header>
    <div class="dow">${DOW.map(x => `<span>${x}</span>`).join('')}</div>
    <div class="days">${cells}</div></div>`;
}
function recentCalendar() {
  const byDay = {};
  for (const l of logs()) if (doc.shows[l.sid] && !doc.shows[l.sid].del) (byDay[l.date] ||= []).push(l);
  for (const k in byDay) byDay[k].sort((a, b) => (b.mt || 0) - (a.mt || 0) || b.s - a.s);
  const dates = Object.keys(byDay).sort();
  const has = (y, m) => dates.some(k => k.startsWith(`${y}-${pad(m + 1)}`));
  const now = new Date(), y0 = now.getFullYear(), m0 = now.getMonth();
  const years = [...new Set(dates.map(k => +k.slice(0, 4)).concat(y0))].sort((a, b) => b - a);
  if (recentYear && !years.includes(recentYear)) recentYear = null;
  const months = [];
  if (recentYear) {
    // One whole year, December back to January, each month beside the same month a year before.
    for (let m = recentYear === y0 ? m0 : 11; m >= 0; m--) if ((recentYear === y0 && m === m0) || has(recentYear, m) || has(recentYear - 1, m)) months.push([recentYear, m]);
  } else {
    const stop = dates.length ? +dates[0].slice(0, 4) * 12 + +dates[0].slice(5, 7) - 1 : y0 * 12 + m0;
    for (let k = y0 * 12 + m0; k >= stop; k--) {
      const y = Math.floor(k / 12), m = k % 12;
      if (k === y0 * 12 + m0 || has(y, m) || has(y - 1, m)) months.push([y, m]);
    }
  }
  const shown = recentYear ? months : months.slice(0, recentMonths);
  const chips = years.length > 1 ? `<div class="seg2 glass yrs" role="group" aria-label="Browse by year">
      <button data-act="recentYear" data-y="" aria-pressed="${!recentYear}">Latest</button>
      ${years.map(y => `<button data-act="recentYear" data-y="${y}" aria-pressed="${recentYear === y}">${y}</button>`).join('')}
    </div>` : '';
  const legend = `<p class="legend"><span><i class="lg past"></i>Past days</span><span><i class="lg now"></i>Today</span><span><i class="lg future"></i>Still to come</span><span class="lgtip">Hover a poster from an earlier year (or tap it on a phone) to add it to Up Next</span></p>`;
  if (!shown.length) return `${chips}<p class="emptynote">Nothing yet. When you finish a season it shows up here.</p>`;
  return `${chips}${legend}
    ${shown.map(([y, m]) => `<div class="calrow">${calMonth(y, m, byDay)}${calMonth(y - 1, m, byDay, true)}</div>`).join('')}
    ${!recentYear && months.length > shown.length ? `<button class="btn glassy calmore" data-act="recentMore">Show earlier months</button>` : ''}`;
}
function vRecent() {
  if (!doc) return vWelcome();
  const seg = `<div class="seg2 glass" role="group" aria-label="View">
      <button data-act="recentView" data-v="cal" aria-pressed="${recentView === 'cal'}">Calendar</button>
      ${[10, 20].map(n => `<button data-act="recentN" data-n="${n}" aria-pressed="${recentView === 'list' && recentN === n}">Last ${n}</button>`).join('')}
    </div>`;
  if (recentView === 'cal') return `<section class="wrap page recentcal">
    <h1 class="pt">Recently watched</h1>
    <p class="sub">The days you finished a season, with the same month a year earlier beside it. Tap a poster to open the show.</p>
    ${seg}${recentCalendar()}</section>`;
  const last = new Map();
  for (const l of logs()) {
    const s = doc.shows[l.sid];
    if (!s || s.del) continue;
    const p = last.get(l.sid);
    if (!p || l.date > p.date || (l.date === p.date && (l.s > p.s || (l.s === p.s && (l.mt || 0) > (p.mt || 0))))) last.set(l.sid, l);
  }
  const all = [...last.values()].sort((a, b) => b.date.localeCompare(a.date) || (b.mt || 0) - (a.mt || 0) || b.s - a.s);
  const list = all.slice(0, recentN);
  return `<section class="wrap page">
    <h1 class="pt">Recently watched</h1>
    <p class="sub">The last ${list.length === 1 ? 'show' : `${list.length} shows`} you marked as finished, newest first.</p>
    ${seg}
    ${list.length ? `<ul class="hlist" id="recent">${list.map(l => {
      const s = doc.shows[l.sid], d = daysUntil(l.date);
      return `<li><button class="hrow rrow" data-act="open" data-sid="${esc(l.sid)}">
        <span class="thumb">${pimg(s)}</span>
        <span class="rt"><b>${esc(s.name)} <span class="mute">${esc(S(l.s))}</span></b><small>${esc(fmtDate(l.date))} · ${esc(ago(d))}${net(s) ? ' · ' + esc(net(s)) : ''}</small></span>
        <span class="hr">${l.rating != null ? `<b>${rate(l.rating)}</b>${STAR}` : '<span class="mute">not rated</span>'}${imdbBadge(s)}</span></button></li>`;
    }).join('')}</ul>`
      : '<p class="emptynote">Nothing yet. When you finish a season it shows up here.</p>'}
  </section>`;
}

function vReview() {
  if (!doc) return vWelcome();
  const rank = s => (!s.tvId ? 0 : s.matched === 'check' ? 1 : 2);
  const list = shows().filter(s => s.state !== 'dropped').sort((a, b) => rank(a) - rank(b) || a.name.localeCompare(b.name));
  return `<section class="wrap page">
    <h1 class="pt">Check show links</h1>
    <p class="sub">Each show is linked to a TVmaze title for posters and new-season dates. Titles marked "check" were a close call. Tap <b>Change</b> to pick the right one.</p>
    <ul class="olist">${list.map(s => { const c = cache[s.tvId]; return `<li class="glass orow">
      <button class="thumb" data-act="open" data-sid="${esc(s.sid)}">${pimg(s)}</button>
      <div class="rt"><b>${esc(s.name)}</b><small>${s.q && norm(s.q) !== norm(s.name) ? `Your list: “${esc(s.q)}” · ` : ''}${c ? `${esc(c.premiered?.slice(0, 4) || '')} · ${esc(c.net)}` : s.tvId ? '' : 'Not linked'}</small></div>
      ${!s.tvId ? '<span class="chip static bad">not linked</span>' : s.matched === 'check' ? '<span class="chip static">check</span>' : ''}
      ${s.matched === 'check' ? `<button class="btn sm" data-act="okMatch" data-sid="${esc(s.sid)}">Looks right</button>` : ''}
      <button class="btn sm" data-act="fix" data-sid="${esc(s.sid)}">Change</button>
    </li>`; }).join('')}</ul></section>`;
}

function syncForm() {
  return `<form data-form="connect" class="stackf">
    <label for="tok">GitHub token (Gists: read and write)</label>
    <input id="tok" type="password" autocomplete="off" placeholder="github_pat_… or ghp_…" required>
    <button class="btn pri">Connect sync</button>
    <p class="fine">Create one at github.com → Settings → Developer settings → Fine-grained tokens, with only “Gists: Read and write”. It stays on this device.</p>
  </form>`;
}
function accountPanel() {
  const when = acct.last ? `Synced ${new Date(acct.last).toLocaleTimeString([], { hour: 'numeric', minute: '2-digit' })}` : '';
  const state = acct.err ? `<span class="bad">${esc(acct.err)}</span>` : acct.state === 'syncing' || acct.dirty ? 'Syncing…' : when || 'Up to date';
  return `<div class="glass panel acct">
      <div class="who"><span class="avatar">${initials(user?.displayName || user?.email || '?')}</span>
        <div><b>${esc(user?.displayName || 'Your account')}</b><span>${esc(user?.email || '')}</span></div></div>
      <p>Your list is saved to your account and stays in step on every phone and computer you sign in on.</p>
      <p class="fine">${state}</p>
      <div class="btns"><button class="btn" data-act="signOut">Sign out</button></div>
      <p class="fine">Signing out removes your list from this device. It stays safe in your account.</p>
      <p class="fine"><button class="link danger" data-act="deleteAcct">Delete my account and list</button></p>
    </div>`;
}
function vSettings() {
  return `<section class="wrap narrow page">
    <h1 class="pt">Settings</h1>
    ${cloud.enabled ? accountPanel() : `<div class="glass panel">
      <h2>Sync between devices</h2>
      ${sync.gistId ? `<p>Connected. Your list is saved in a secret GitHub Gist, so your phone and computer stay in step.</p>
        <p class="fine">${sync.last ? `Last synced ${esc(new Date(sync.last).toLocaleString())}` : 'Not synced yet'}${sync.err ? ` · <span class="bad">${esc(sync.err)}</span>` : ''}</p>
        <div class="btns"><button class="btn pri" data-act="syncNow">Sync now</button><a class="btn" href="https://gist.github.com/${esc(sync.gistId)}" target="_blank" rel="noopener">Open the gist</a><button class="btn" data-act="disconnect">Disconnect this device</button></div>`
      : `<p>Your list is only on this device. Connect GitHub to sync it with your phone or computer.</p>${syncForm()}`}
    </div>`}
    <div class="glass panel">
      <h2>More like this</h2>
      <p>Recommendations and wide artwork come from TMDB.${sharedTmdbKey && !doc?.cfg?.tmdb ? ' This site already has a shared key, so it works without one. If you want your own:' : ' Get a free key:'} sign up at themoviedb.org → Settings → API → request an API key (choose "Personal use"). Paste the <b>API Key</b> or the <b>API Read Access Token</b> here. It syncs to your other devices.</p>
      <form data-form="tmdb" class="stackf">
        <label for="tk">TMDB key</label>
        <input id="tk" type="password" autocomplete="off" value="${esc(tmdbKey())}" placeholder="Paste your TMDB key">
        <div class="btns"><button class="btn pri">Save key</button>${tmdbKey() ? '<button type="button" class="btn" data-act="tmdbClear">Remove key</button>' : ''}</div>
      </form>
    </div>
    <div class="glass panel">
      <h2>IMDb ratings</h2>
      <p>IMDb ratings show next to yours, in a different color, with nothing to set up. They come from Cinemeta and refresh weekly. For IMDb's own data through OMDb instead, ${sharedOmdbKey && !doc?.cfg?.omdb ? 'this site already has a shared key. If you want your own, ' : ''}get a free key at <a href="https://www.omdbapi.com/apikey.aspx" target="_blank" rel="noopener">omdbapi.com/apikey.aspx</a> (choose FREE, then confirm the email they send) and paste it here. It syncs to your other devices.</p>
      <form data-form="omdb" class="stackf">
        <label for="ok">OMDb key</label>
        <input id="ok" name="ok" type="password" autocomplete="off" value="${esc(omdbKey())}" placeholder="Paste your OMDb key">
        <div class="btns"><button class="btn pri">Save key</button>${omdbKey() ? '<button type="button" class="btn" data-act="omdbClear">Remove key</button>' : ''}</div>
        ${imdbErr ? `<p class="bad">${esc(imdbErr)}</p>` : ''}
      </form>
    </div>
    <div class="glass panel">
      <h2>Show info</h2>
      <p>Posters, seasons and premiere dates come from TVmaze and refresh once a day when you open the app.</p>
      <div class="btns"><button class="btn" data-act="refreshAll">Check all shows now</button><a class="btn" href="#review">Check show links</a></div>
    </div>
    <div class="glass panel">
      <h2>Your data</h2>
      <p>Import the Excel workbook again (new rows are added, nothing you changed here is overwritten), or keep a backup.</p>
      <label class="btn file">Import Excel workbook<input type="file" id="xlsx" accept=".xlsx"></label>
      <div id="importPreview"></div>
      <div class="btns"><button class="btn" data-act="export">Download backup</button><button class="btn" data-act="copy">Copy backup</button>
        <label class="btn file">Restore backup<input type="file" id="restore" accept=".json,application/json"></label></div>
      ${cloud.enabled ? '' : '<p class="fine"><button class="link danger" data-act="wipe">Remove all data from this device</button></p>'}
    </div>
  </section>`;
}

// ---------- full-screen show page ----------
document.addEventListener('error', e => {
  const i = e.target;
  if (i?.classList?.contains('bd')) { badBg.add(i.getAttribute('src')); if (detail) paintDetail(); }
}, true);
let detail = null;   // { sid } or { tv }
let modal = null;    // { kind, ... }
const detailShow = () => {
  if (!detail) return null;
  if (detail.sid) return doc.shows[detail.sid];
  const mine = byTv(detail.tv);
  if (mine) { detail = { sid: mine.sid, shown: detail.shown }; return mine; }
  const c = cache[detail.tv];
  return { tvId: detail.tv, name: c?.name || '…', img: c?.img, imdb: c?.imdb, state: 'none' };
};
const detailTv = () => detailShow()?.tvId;
function openDetail(d) { detail = d; modal = null; document.body.classList.add('locked'); paintDetail(); const sc = $('#detail .dscroll'); if (sc) sc.scrollTop = 0; }
function closeDetail() { detail = null; modal = null; document.body.classList.remove('locked'); paintDetail(); paintModal(); }

const SEGS = [['watchlist', 'Watchlist', I.bookmark], ['next', 'Up Next', I.queue], ['watching', 'Streaming', I.play], ['done', 'Finished', I.check]];
// A show on the waiting list only counts as Finished once nothing is left to watch.
// While a next season is out, dated or announced, no button is lit: it isn't finished.
const hasMore = i => ['out', 'soon', 'announced'].includes(i.kind);
const segActive = (st, i) => st === 'tracking' ? (i && hasMore(i) ? null : 'done') : ({ watchlist: 'watchlist', next: 'next', watching: 'watching', done: 'done' }[st]);

function paintDetail() {
  const el = $('#detail');
  const s = detailShow();
  if (!s) { el.hidden = true; el.innerHTML = ''; return; }
  const c = cache[s.tvId], t = tcache[s.tvId];
  if (s.tvId && (!c || !c.checked) && !detail.loading) { detail.loading = true; (s.sid ? fetchDetails(s) : fetchTv(s.tvId)).then(() => { if (detail) { detail.loading = false; paintDetail(); render(); } }).catch(() => { }); }
  if (s.tvId && c && tmdbKey()) loadTmdb(s.tvId);
  loadImdbOne(imdbOf(s));
  const i = info(s);
  const L = s.sid ? logsOf(s.sid) : [];
  const years = c ? `${c.premiered?.slice(0, 4) || ''}${c.ended ? '–' + c.ended.slice(0, 4) : c.premiered && c.status !== 'Ended' ? '–' : ''}` : '';
  const act = segActive(s.state, i);
  const mine = s.sid ? myRating(s.sid) : null;
  const wide = icache[imdbOf(s)]?.bg;
  const tb = t?.backdrop ? TIMG(t.backdrop, 'w1280') : null;
  const bd = tb && !badBg.has(tb) ? tb : wide && !badBg.has(wide) ? wide : null;
  const poster = bigImg(s);
  const quiet = s.state === 'watching' && i.kind === 'out' && !i.airing;
  const statusChip = quiet ? null : { out: i.airing ? 'Airing now' : `${S(i.want)} out`, soon: `${S(i.want)} · ${fmtDate(i.date)}`, ended: 'Ended' }[i.kind];
  const stateLine = { watching: `Streaming ${S(s.season)}`, next: `Up Next · ${S(s.season)}`, later: `Reminder · ${fmtMonth(s.remindAt)}`, watchlist: 'On your watchlist', tracking: hasMore(i) ? `Watched to ${S(i.done)} · ${S(i.want)} next` : `Watched to ${S(i.done)}`, done: 'Finished', dropped: 'Not interested' }[s.state] || 'Not on your list';

  // One row per season: your rating (filled stars) or empty stars for seasons not rated yet.
  const nSeasons = Math.max(c ? c.seasons.filter(x => x[0] > 0).length : 0, ...L.map(l => l.s), s.state === 'watching' ? s.season : 0);
  const rows = [];
  const seen = s.seen || 0, top = Math.max(seen, ...L.map(l => l.s));
  for (let n = 1; n <= nSeasons; n++) {
    const ls = L.filter(l => l.s === n);
    const l = ls[ls.length - 1];
    const cs = c?.seasons.find(x => x[0] === n);
    const live = s.state === 'watching' && s.season === n;
    const marked = !l && n <= seen;                       // watched, but never logged with a date and rating
    const aired = !!(cs && cs[1] && cs[1] <= today());
    // The season you're heading into (Up Next, waiting list, reminder) can be rated the moment you finish it.
    const upcoming = !l && !marked && !live && !!s.sid && n === (s.state === 'tracking' ? i.want : s.season) && ['next', 'tracking', 'later'].includes(s.state) && (aired || s.state === 'next');
    const label = l ? `Finished ${fmtDate(l.date)}` : marked ? 'Watched · no rating' : live ? 'Streaming now' : upcoming ? 'Up next · tap a star when you finish' : cs?.[1] ? (cs[1] > today() ? `Premieres ${fmtDate(cs[1])}` : `Aired ${cs[1].slice(0, 4)}${cs[3] ? ` · ${cs[3]} episodes` : ''}`) : 'Date not announced';
    // Seasons before one you've finished, and aired seasons you haven't logged, can be marked as already watched.
    const canMark = !l && !marked && !live && (aired || n < top);
    rows.push(`<li class="srow ${live ? 'live' : ''} ${l || marked ? 'seen' : ''}">
      <span class="sn">${esc(S(n))}</span>
      <span class="sl">${esc(label)}</span>
      ${l ? `<button class="sstars" data-act="editLog" data-id="${esc(l.id)}" aria-label="Edit ${esc(S(n))}">${stars(l.rating)}<b>${rate(l.rating)}</b></button>`
        : live ? `<span class="sstars tap">${starPick(n)}</span>`
        : upcoming ? `<span class="sstars tap">${starPick(n)}${canMark ? `<button class="link sm" data-act="markSeen" ${ref(s)} data-n="${n}" title="Counts ${esc(S(1))} to ${esc(S(n))} as watched">Mark watched</button>` : ''}</span>`
        : marked ? `<span class="sstars"><span class="wtick">${I.check}Watched</span>${s.sid ? `<button class="link sm" data-act="rateOld" data-sid="${esc(s.sid)}" data-n="${n}">Rate</button>` : ''}</span>`
        : canMark ? `<span class="sstars"><button class="btn sm glassy" data-act="markSeen" ${ref(s)} data-n="${n}" title="Counts ${esc(S(1))} to ${esc(S(n))} as watched">Mark watched</button></span>`
        : `<span class="sstars">${stars(null)}</span>`}
    </li>`);
  }

  const keep = $('#detail .dscroll')?.scrollTop || 0;
  const first = !detail.shown; detail.shown = true;
  el.innerHTML = `<div class="det ${bd ? 'has-bd' : ''} ${first ? 'anim' : ''}" role="dialog" aria-modal="true" aria-label="${esc(s.name)}">
    <div class="dbg">
      ${poster ? `<div class="blur" style="background-image:url('${esc(poster)}')"></div>` : ''}
      ${bd ? `<img class="bd" src="${esc(bd)}" alt="">` : ''}
      ${poster ? `<img class="po" src="${esc(poster)}" alt="">` : `<span class="po ph">${initials(s.name)}</span>`}
      <div class="shade"></div>
    </div>
    <div class="dtop">
      <button class="gbtn" data-act="closeDetail" aria-label="Close">${I.x}</button>
      <button class="gbtn" data-act="menu" aria-label="More options">${I.more}</button>
    </div>
    <div class="dscroll">
      <div class="dhero">
        <div class="chips">${statusChip ? `<span class="chip static ${i.kind === 'out' ? 'hot' : 'blue'}">${esc(statusChip)}</span>` : ''}<span class="chip static glassy">${esc(stateLine)}</span></div>
        <h1>${esc(s.name)}</h1>
        <p class="dmeta">${esc([c?.net || s.hint, years].filter(Boolean).join(' · '))}</p>
        ${c?.genres?.length ? `<p class="dmeta sm">${esc(c.genres.slice(0, 3).join(' · '))}</p>` : ''}
        ${mine || imdbBadge(s) ? `<p class="ratings">${mine ? `<span class="myr" title="Average of your ${mine.n} rated season${mine.n > 1 ? 's' : ''}"><b>${rate(mine.avg)}</b>${STAR}</span>` : ''}${imdbBadge(s)}</p>` : ''}
        ${quiet ? '' : `<p class="dstat">${esc(statusText(s, i))}</p>`}
        <div class="seg glass" role="group" aria-label="List">
          ${SEGS.map(([st, lab, icon]) => `<button data-act="setst" data-st="${st}" ${ref(s)} aria-pressed="${act === st}"${act === st ? ' title="Tap again to undo"' : ''}>${act === st ? I.check : icon}<span>${lab}</span></button>`).join('')}
        </div>
        <div class="drow2">
          ${s.sid && ['watching', 'next', 'later', 'watchlist'].includes(s.state) ? `<div class="stepper glass"><button class="gbtn sm" data-act="seasonDown" data-sid="${esc(s.sid)}" aria-label="Previous season">${I.minus}</button><b>${esc(S(s.season))}</b><button class="gbtn sm" data-act="seasonUp" data-sid="${esc(s.sid)}" aria-label="Next season">${I.plus}</button></div>` : ''}
          <button class="btn glassy ${s.state === 'later' ? 'on' : ''}" data-act="remind" ${ref(s)}>${I.bell}${s.state === 'later' ? esc(fmtMonth(s.remindAt)) : 'Remind me'}</button>
        </div>
        <span class="hint">${I.down}Scroll for seasons${tmdbKey() ? ' and more like this' : ''}</span>
      </div>
      <div class="dbody">
        ${rows.length ? `<div class="glass panel"><h2 class="h3">Seasons</h2><ul class="slist">${rows.join('')}</ul>
          ${s.sid ? `<button class="link sm" data-act="addLog" data-sid="${esc(s.sid)}">+ Log a season you watched</button>` : ''}
          ${seen ? `<p class="fine seennote">Marked as watched up to ${esc(S(seen))}. <button class="link sm" data-act="clearSeen" data-sid="${esc(s.sid)}">Clear</button></p>` : ''}</div>` : ''}
        ${c?.sum ? `<div class="glass panel"><h2 class="h3">About</h2><p class="sum">${esc(c.sum)}</p>
          <div class="btns"><a class="btn glassy" href="${esc(imdbUrl(s))}" target="_blank" rel="noopener">IMDb ${I.ext}</a>${c.url ? `<a class="btn glassy" href="${esc(c.url)}" target="_blank" rel="noopener">TVmaze ${I.ext}</a>` : ''}</div></div>` : ''}
        ${moreLikeThis(s)}
      </div>
    </div>
  </div>`;
  el.hidden = false;
  if (!first) $('#detail .dscroll').scrollTop = keep;
}
function starPick(n) {
  return `<span class="stars pick" role="group" aria-label="Rate ${esc(S(n))}">${Array.from({ length: 10 }, (_, k) => `<button data-act="quickRate" data-n="${n}" data-r="${k + 1}" aria-label="${k + 1} stars">${STAR}</button>`).join('')}</span>`;
}
function moreLikeThis(s) {
  if (!s.tvId) return '';
  if (!tmdbKey()) return `<div class="glass panel"><h2 class="h3">More like this</h2><p class="fine">Add a free TMDB key in <a href="#settings">Settings</a> to see shows like this one.</p></div>`;
  const t = tcache[s.tvId];
  if (!t) return `<div class="glass panel"><h2 class="h3">More like this</h2><p class="fine">Loading…</p></div>`;
  if (t.none || !t.recs?.length) return '';
  return `<div class="mlt"><h2 class="h3">More like this</h2>${rail('rMore', t.recs.map(r => `<button class="rc" data-act="rec" data-id="${r.id}">
    <img class="pimg" src="${esc(TIMG(r.poster, 'w342'))}" alt="" loading="lazy"><span class="rcov"><b>${esc(r.name)}</b>${r.year ? `<small>${esc(r.year)}</small>` : ''}</span></button>`).join(''))}</div>`;
}

// ---------- small dialogs over the show page ----------
function openModal(kind, data = {}) { modal = { kind, ...data }; paintModal(); }
function closeModal() { modal = null; paintModal(); }
function paintModal() {
  const el = $('#modal');
  if (!modal) { el.hidden = true; el.innerHTML = ''; if (!detail) document.body.classList.remove('locked'); return; }
  const body = { finish: mFinish, remind: mRemind, editLog: mEditLog, menu: mMenu, fix: mFix, day: mDay }[modal.kind]();
  if (!body) { closeModal(); return; }
  const first = !modal.shown; modal.shown = true;
  el.innerHTML = `<div class="scrim" data-act="closeModal"></div><div class="glass mpanel ${first ? 'anim' : ''}" role="dialog" aria-modal="true">
    <button class="gbtn x" data-act="closeModal" aria-label="Close">${I.x}</button>${body}</div>`;
  el.hidden = false;
  document.body.classList.add('locked');
  const f = el.querySelector('[autofocus]');
  if (f) f.focus();
}
function ratePicker(v) {
  return `<div class="rpick">
    <div class="rstars" id="rstars">${Array.from({ length: 10 }, (_, k) => `<button type="button" data-act="pickStar" data-r="${k + 1}" aria-label="${k + 1} stars" class="${v >= k + 1 ? 'on' : v > k ? 'half' : ''}">${STAR}</button>`).join('')}</div>
    <div class="rfine"><button type="button" class="gbtn sm" data-act="nudge" data-d="-0.1" aria-label="Lower by 0.1">${I.minus}</button><output id="rto">${rate(v)}</output><button type="button" class="gbtn sm" data-act="nudge" data-d="0.1" aria-label="Raise by 0.1">${I.plus}</button></div>
    <input type="hidden" name="rating" id="rt" value="${v}">
  </div>`;
}
function paintRating(v) {
  const box = $('#rstars');
  if (!box) return;
  box.querySelectorAll('button').forEach((b, k) => { b.className = v >= k + 1 ? 'on' : v > k ? 'half' : ''; });
  $('#rto').textContent = rate(v);
  $('#rt').value = v;
}
function mFinish() {
  const s = doc.shows[modal.sid];
  const n = modal.season || s.season || info(s).want;
  const c = cache[s.tvId];
  const nx = n + 1;
  const nsx = c?.seasons.find(x => x[0] === nx);
  const outNext = nsx && nsx[1] && nsx[1] <= today();
  const ended = c && c.status === 'Ended' && !nsx;
  const opts = outNext
    ? [['watching', `Keep streaming ${S(nx)}`], ['next', `Put ${S(nx)} in Up Next`], ['later', 'Remind me later'], ['tracking', 'Waiting list']]
    : ended ? [['done', 'That was the last season']]
      : [['tracking', `Watch for ${S(nx)}`], ['later', 'Remind me on a date']];
  return `<form data-form="finish" class="stackf">
    <h2>Finished ${esc(s.name)}</h2>
    <div class="stepper glass"><span>Season</span><button type="button" class="gbtn sm" data-act="finSeason" data-d="-1" aria-label="Previous season">${I.minus}</button><b>${esc(S(n))}</b><button type="button" class="gbtn sm" data-act="finSeason" data-d="1" aria-label="Next season">${I.plus}</button></div>
    <label>Your rating</label>${ratePicker(modal.rating ?? 8)}
    <label for="fd">Finished on</label><input id="fd" name="date" type="date" value="${today()}" required>
    <fieldset><legend>What next?</legend><div class="pills">${opts.map((o, k) => `<label class="pill"><input type="radio" name="next" value="${o[0]}" ${k ? '' : 'checked'}><span>${esc(o[1])}</span></label>`).join('')}</div>
    <div class="remindpick" hidden>${monthPicker(nsx?.[1]?.slice(0, 7))}</div></fieldset>
    <input type="hidden" name="season" value="${n}">
    <button class="btn pri wide">Save season</button>
  </form>`;
}
function monthPicker(def) {
  const d = def || (() => { const t = new Date(); t.setMonth(t.getMonth() + 1); return `${t.getFullYear()}-${pad(t.getMonth() + 1)}`; })();
  const y = +d.slice(0, 4), m = +d.slice(5, 7), y0 = new Date().getFullYear();
  return `<div class="mp"><select name="rm" aria-label="Month">${MONTH_LONG.map((x, k) => `<option value="${pad(k + 1)}" ${k + 1 === m ? 'selected' : ''}>${x}</option>`).join('')}</select>
    <select name="ry" aria-label="Year">${[0, 1, 2, 3].map(k => `<option ${y0 + k === y ? 'selected' : ''}>${y0 + k}</option>`).join('')}</select></div>`;
}
function mRemind() {
  const s = detailShow();
  const i = info(s);
  const def = s.remindAt || (i.kind === 'soon' ? i.date.slice(0, 7) : null);
  return `<form data-form="remind" class="stackf">
    <h2>Remind me</h2>
    <p class="fine">${esc(s.name)} · ${esc(statusText(s, i))}</p>
    <label>When?</label>${monthPicker(def)}
    <label for="rs">Season to watch</label><input id="rs" name="season" type="number" min="1" max="99" value="${esc(s.season || i.want)}">
    <p class="fine">It appears at the top of Home from the 1st of that month.</p>
    <button class="btn pri wide">Set reminder</button>
  </form>`;
}
function mEditLog() {
  const l = modal.id ? doc.log[modal.id] : null;
  const sid = l ? l.sid : modal.sid;
  const s = doc.shows[sid];
  const def = l || { s: modal.season || lastDone(sid) + 1, date: today(), rating: null };
  return `<form data-form="log" class="stackf">
    <h2>${esc(s?.name)}</h2>
    <label for="ls">Season</label><input id="ls" name="s" type="number" min="1" max="99" value="${esc(def.s)}" required>
    <label for="ld">Finished on</label><input id="ld" name="date" type="date" value="${esc(def.date)}" required>
    <label>Rating</label>${ratePicker(def.rating ?? 8)}
    <div class="btns"><button class="btn pri">Save</button>${l ? `<button type="button" class="btn danger" data-act="delLog" data-id="${esc(l.id)}">Delete this season</button>` : ''}</div>
  </form>`;
}
function logsOn(d) { return logs().filter(l => l.date === d && doc.shows[l.sid] && !doc.shows[l.sid].del).sort((a, b) => (b.mt || 0) - (a.mt || 0) || b.s - a.s); }
function mDay() {
  const L = logsOn(modal.d);
  if (!L.length) return '';
  const older = +modal.d.slice(0, 4) < new Date().getFullYear();
  return `<h2>${esc(fmtDate(modal.d))}</h2><p class="fine">${L.length} season${L.length > 1 ? 's' : ''} finished</p>
    <ul class="hlist">${L.map(l => { const s = doc.shows[l.sid]; return `<li class="dayrow"><button class="hrow" data-act="openDay" data-sid="${esc(l.sid)}">
      <span class="thumb">${pimg(s)}</span>
      <span class="rt"><b>${esc(s.name)} <span class="mute">${esc(S(l.s))}</span></b><small>${esc(net(s))}</small></span>
      <span class="hr">${l.rating != null ? `<b>${rate(l.rating)}</b>${STAR}` : '<span class="mute">not rated</span>'}</span></button>
      ${older && canQueue(s) ? `<button class="btn pri sm" data-act="calAdd" data-sid="${esc(s.sid)}">+ Up Next</button>` : older && s.state === 'next' ? '<span class="wtick">' + I.check + 'In Up Next</span>' : ''}</li>`; }).join('')}</ul>`;
}
function mMenu() {
  const s = detailShow();
  return `<h2>${esc(s.name)}</h2><div class="menu">
    <a class="btn wide" href="${esc(imdbUrl(s))}" target="_blank" rel="noopener">Open on IMDb ${I.ext}</a>
    ${cache[s.tvId]?.url ? `<a class="btn wide" href="${esc(cache[s.tvId].url)}" target="_blank" rel="noopener">Open on TVmaze ${I.ext}</a>` : ''}
    ${s.sid ? `<button class="btn wide" data-act="fix" data-sid="${esc(s.sid)}">Wrong show? Change the link</button>
    ${s.state !== 'tracking' && s.state !== 'done' ? `<button class="btn wide" data-act="setst" data-st="tracking" data-sid="${esc(s.sid)}">Move to waiting list</button>` : ''}
    ${s.state !== 'dropped' ? `<button class="btn wide" data-act="setst" data-st="dropped" data-sid="${esc(s.sid)}">Not interested</button>` : ''}
    <button class="btn wide danger" data-act="remove" data-sid="${esc(s.sid)}">${modal.confirmRemove ? 'Tap again to remove for good' : 'Remove from my list'}</button>` : ''}
  </div>`;
}
let fixQ = '', fixRes = null;
function mFix() {
  const s = doc.shows[modal.sid];
  if (!modal.started) { modal.started = true; fixQ = s.q || s.name; runFix(fixQ); }
  return `<h2>Change the linked show</h2>
    <input id="fixq" class="search" type="search" value="${esc(fixQ)}" aria-label="Search for the right show" autofocus>
    <ul class="results" id="fixres">${fixHtml()}</ul>`;
}
function fixHtml() {
  if (!fixRes) return '<li class="fine">Searching…</li>';
  if (!fixRes.length) return '<li class="fine">No shows found.</li>';
  return fixRes.map((r, k) => { const c = r.show; return `<li><button class="res" data-act="fixPick" data-k="${k}">
    ${c.image?.medium ? `<img class="pimg" src="${esc(c.image.medium)}" alt="" loading="lazy">` : '<span class="pimg ph"></span>'}
    <span><b>${esc(c.name)}</b><small>${esc([c.premiered?.slice(0, 4), (c.network || c.webChannel)?.name, c.status].filter(Boolean).join(' · '))}</small></span></button></li>`; }).join('');
}
let fixTimer;
async function runFix(q) {
  fixQ = q; fixRes = null;
  const el = $('#fixres'); if (el) el.innerHTML = fixHtml();
  try { const r = await tm('/search/shows?q=' + encodeURIComponent(q)); if (fixQ === q) { fixRes = r || []; const e2 = $('#fixres'); if (e2) e2.innerHTML = fixHtml(); } } catch { fixRes = []; }
}

// ---------- undo ----------
let undoState = null;
const copy = o => o == null ? null : JSON.parse(JSON.stringify(o));
const snapOf = ({ sid, tv }) => { const k = sid || byTv(+tv)?.sid || 'tm' + tv; return { sid: k, data: copy(doc.shows[k]) }; };
function offerUndo(msg, shots, newLogs = [], oldLogs = []) {
  undoState = { shots, newLogs, oldLogs };
  toast(msg, true);
}
function undo() {
  const u = undoState;
  if (!u) return;
  undoState = null;
  for (const { sid, data } of u.shots) {
    if (data) doc.shows[sid] = { ...data };
    else if (doc.shows[sid]) doc.shows[sid].del = true;
    if (doc.shows[sid]) touch(doc.shows[sid]);
  }
  for (const id of u.newLogs) if (doc.log[id]) { doc.log[id].del = true; touch(doc.log[id]); }
  for (const l of u.oldLogs) { doc.log[l.id] = { ...l }; touch(doc.log[l.id]); }
  save();
  if (detail) { if (detail.sid && (!doc.shows[detail.sid] || doc.shows[detail.sid].del)) detail = { tv: u.shots[0]?.data?.tvId || detail.tv, shown: true }; paintDetail(); }
  toast('Undone');
}

// ---------- actions ----------
function nextOrder() { return Math.max(0, ...shows().map(s => s.order ?? 0)) + 1; }
function ensureShow({ sid, tv }) {
  if (sid) return doc.shows[sid];
  const mine = byTv(+tv);
  if (mine) return mine;
  const c = cache[tv] || {};
  const nsid = 'tm' + tv;
  if (doc.shows[nsid]) { doc.shows[nsid].del = false; return doc.shows[nsid]; }
  doc.shows[nsid] = { sid: nsid, tvId: +tv, name: c.name, q: c.name, img: c.img || null, imdb: c.imdb || null, hint: c.net || '', state: 'none', season: 1, matched: 'ok' };
  return doc.shows[nsid];
}
const prevOf = s => ({ state: s.state || 'none', season: s.season ?? null, order: s.order ?? null, remindAt: s.remindAt ?? null });
function setState(s, st) {
  const i = info(s);
  s.prev = prevOf(s);
  const season = ['next', 'later', 'watching', 'watchlist'].includes(s.state) ? (s.season || i.want) : i.want;
  const patch = { state: st, season };
  if (st === 'watching' || st === 'next') patch.order = nextOrder();
  Object.assign(s, patch); touch(s);
  if (detail && !detail.sid) detail = { sid: s.sid, shown: detail.shown };
  save();
  if (detail) paintDetail();
}
const LABEL = { watchlist: 'on your watchlist', next: 'in Up Next', watching: 'streaming', tracking: 'on the waiting list', done: 'finished', later: 'set to remind you later', dropped: 'marked not interested', none: 'off your lists' };
const SEGNAME = { watchlist: 'Watchlist', next: 'Up Next', watching: 'Streaming', done: 'Finished' };
// Tapping the status that is already on puts back the one before it.
function toggleBack(s, st) {
  const before = [{ sid: s.sid, data: copy(s) }];
  const p = s.prev;
  if (!p && st === 'done') { toast('Tap Watchlist, Up Next or Streaming to move it'); return; }
  const oldLogs = [];
  if (p?.log && doc.log[p.log] && !doc.log[p.log].del) { oldLogs.push(copy(doc.log[p.log])); doc.log[p.log].del = true; touch(doc.log[p.log]); }
  if (p) Object.assign(s, { state: p.state, season: p.season ?? s.season, order: p.order, remindAt: p.remindAt });
  else s.state = 'none';
  s.prev = null; touch(s);
  if (detail && !detail.sid) detail = { sid: s.sid, shown: detail.shown };
  save(); if (detail) paintDetail();
  offerUndo(p ? `${s.name} is ${LABEL[s.state] || 'back'} again` : `${s.name} removed from ${SEGNAME[st]}`, before, [], oldLogs);
}
const actions = {
  closeDetail, closeModal,
  open: ({ sid, tv }) => openDetail(sid ? { sid } : { tv: +tv }),
  setst: ({ sid, tv, st }) => {
    if (!doc) { doc = empty(); }
    const before = [snapOf({ sid, tv })];
    const s = ensureShow({ sid, tv });
    if (SEGNAME[st] && segActive(s.state, info(s)) === st) { toggleBack(s, st); if (modal?.kind === 'menu') closeModal(); return; }
    if (st === 'done') {
      if (detail && !detail.sid) detail = { sid: s.sid, shown: detail.shown };
      openModal('finish', { sid: s.sid, before });
      return;
    }
    if (s.state === st) return;
    setState(s, st);
    if (modal?.kind === 'menu') closeModal();
    offerUndo(`${s.name} is ${LABEL[st]}${st === 'next' ? nextNote(s) : ''}`, before);
  },
  finSeason: ({ d }) => { const s = doc.shows[modal.sid]; modal.season = Math.max(1, (modal.season || s.season || info(s).want) + +d); modal.rating = +$('#rt').value; paintModal(); },
  quickRate: ({ n, r }) => openModal('finish', { sid: detail.sid, season: +n, rating: +r }),
  pickStar: ({ r }) => paintRating(+r),
  nudge: ({ d }) => paintRating(Math.min(10, Math.max(1, Math.round((+$('#rt').value + +d) * 10) / 10))),
  remind: ({ sid, tv }) => { const before = [snapOf({ sid, tv })]; const s = ensureShow({ sid, tv }); if (!s.mt) touch(s); if (detail && !detail.sid) detail = { sid: s.sid, shown: detail.shown }; openModal('remind', { before }); },
  undo: () => undo(),
  menu: () => openModal('menu'),
  fix: ({ sid }) => openModal('fix', { sid }),
  fixPick: ({ k }) => {
    const r = fixRes[+k].show, s = doc.shows[modal.sid];
    link(s, r, 'ok'); save();
    closeModal();
    fetchDetails(s).then(() => { render(); if (detail) paintDetail(); }).catch(() => { });
    toast(`Linked to ${r.name}`);
  },
  addLog: ({ sid }) => openModal('editLog', { sid }),
  rateOld: ({ sid, n }) => openModal('editLog', { sid, season: +n }),
  // "Already watched": everything up to this season counts as watched, with no date or rating.
  markSeen: ({ sid, tv, n }) => {
    const before = [snapOf({ sid, tv })];
    const s = ensureShow({ sid, tv });
    s.seen = Math.max(s.seen || 0, +n);
    touch(s); save(); if (detail) paintDetail();
    offerUndo(`${s.name} marked as watched up to ${S(+n)}`, before);
  },
  clearSeen: ({ sid }) => {
    const before = [snapOf({ sid })];
    const s = doc.shows[sid];
    s.seen = 0; touch(s); save(); if (detail) paintDetail();
    offerUndo(`${s.name} watched marks cleared`, before);
  },
  editLog: ({ id }) => openModal('editLog', { id }),
  okMatch: ({ sid }) => setShow(sid, { matched: 'ok' }),
  seasonUp: ({ sid }) => { const n = (doc.shows[sid].season || 1) + 1; setShow(sid, { season: n, pin: n }); paintDetail(); },
  seasonDown: ({ sid }) => { const n = Math.max(1, (doc.shows[sid].season || 1) - 1); setShow(sid, { season: n, pin: n }); paintDetail(); },
  up: ({ sid }) => reorder(sid, -1),
  down: ({ sid }) => reorder(sid, 1),
  railPrev: ({ rail: id }) => { const r = $('#' + id); r?.scrollBy({ left: -r.clientWidth * 0.8, behavior: 'smooth' }); },
  railNext: ({ rail: id }) => { const r = $('#' + id); r?.scrollBy({ left: r.clientWidth * 0.8, behavior: 'smooth' }); },
  deckPrev: () => deckGo(-1),
  deckNext: () => deckGo(1),
  rec: ({ id }) => openRec(id),
  remove: ({ sid }) => {
    if (!modal.confirmRemove) { modal.confirmRemove = true; paintModal(); return; }
    const before = [{ sid, data: copy(doc.shows[sid]) }];
    const s = doc.shows[sid];
    const gone = logs().filter(l => l.sid === sid);
    const oldLogs = gone.map(copy);
    s.del = true; touch(s);
    for (const l of gone) { l.del = true; touch(l); }
    closeDetail(); save(); offerUndo(`${s.name} removed`, before, [], oldLogs);
  },
  delLog: ({ id }) => { const l = doc.log[id]; const old = copy(l); l.del = true; touch(l); closeModal(); save(); if (detail) paintDetail(); offerUndo('Season deleted', [], [], [old]); },
  seaAdd: ({ sid }) => {
    const s = doc.shows[sid], before = [snapOf({ sid })];
    setState(s, 'next');
    offerUndo(`${s.name} ${S(s.season)} added to Up Next`, before);
  },
  refreshNow: () => {
    toast('Refreshing your list and show info…');
    if (cloud.enabled) { if (user && !user.pending) cloudPush(); } else syncNow();
    work(true);
  },
  seaMore: () => { folds.sea = !folds.sea; render(); },
  seaSkip: ({ sid }) => {
    const s = doc.shows[sid], before = [snapOf({ sid })];
    s.skipSeasonal = `${new Date().getFullYear()}:${info(s).want}`; touch(s); save();
    offerUndo(`${s.name} hidden from This time last year`, before);
  },
  startEmpty: ({ go }) => { doc = empty(); doc.updatedAt = Date.now(); save(); if (go) location.hash = '#' + go; },
  authMode: ({ m }) => { authMode = m; render(); $(m === 'up' ? '#an' : '#ae')?.focus(); },
  google: async ({ el }) => {
    el.disabled = true;
    try { await cloud.signInGoogle(); } catch (e) { authFail(authErr(e)); } finally { el.disabled = false; }
  },
  signOut: async ({ el }) => {
    el.disabled = true; el.textContent = 'Signing out…';
    if (acct.dirty) { clearTimeout(cloudTimer); await cloudPush(); }
    if (acct.dirty && !el.dataset.sure) { el.disabled = false; el.dataset.sure = '1'; el.textContent = 'Sign out anyway'; toast("Some changes haven't synced yet. Connect to the internet first, or sign out anyway to lose them."); return; }
    leaveAccount(); await cloud.signOut(); toast('Signed out');
  },
  deleteAcct: async ({ el }) => {
    if (!cloud.signedInRecently()) { toast('For safety, sign out and sign in again, then delete your account within 5 minutes.'); return; }
    if (!el.dataset.sure) { el.dataset.sure = '1'; el.textContent = 'Tap again to delete your account and list for good'; return; }
    el.disabled = true; el.textContent = 'Deleting…';
    try { if (acct.unwatch) { acct.unwatch(); acct.unwatch = null; } await cloud.deleteAccount(); leaveAccount(); toast('Your account and list were deleted'); }
    catch (e) { el.disabled = false; el.textContent = 'Delete my account and list'; delete el.dataset.sure; toast(authErr(e)); }
  },
  syncNow: () => syncNow(),
  disconnect: () => { sync = {}; store.del(K.sync); render(); },
  refreshAll: () => work(true),
  tmdbClear: () => { doc.cfg = { ...(doc.cfg || {}), tmdb: '', mt: Date.now() }; doc.updatedAt = doc.cfg.mt; save(); toast('TMDB key removed'); },
  omdbClear: () => { doc.cfg = { ...(doc.cfg || {}), omdb: '', mt: Date.now() }; doc.updatedAt = doc.cfg.mt; save(); toast('OMDb key removed'); },
  recentN: ({ n }) => { recentN = +n; recentView = 'list'; render(); },
  recentView: ({ v }) => { recentView = v; render(); },
  recentMore: () => { recentMonths += 4; render(); },
  day: ({ d, el }) => {
    const cell = el.closest('.cd');
    // On a touch screen the first tap on an earlier-year poster shows "+ Up Next"; the second opens the show.
    if (cell?.classList.contains('canadd') && matchMedia('(hover: none)').matches && !cell.classList.contains('peek')) { cell.classList.add('peek'); return; }
    const L = logsOn(d);
    if (L.length === 1) openDetail({ sid: L[0].sid }); else if (L.length) openModal('day', { d });
  },
  calAdd: ({ sid }) => {
    const s = doc.shows[sid], before = [snapOf({ sid })];
    setState(s, 'next');
    if (modal?.kind === 'day') paintModal();
    offerUndo(`${s.name} ${S(s.season)} added to Up Next${nextNote(s)}`, before);
  },
  recentYear: ({ y }) => { recentYear = y ? +y : null; recentMonths = 4; render(); },
  openDay: ({ sid }) => { closeModal(); openDetail({ sid }); },
  export: () => { const a = document.createElement('a'); a.href = URL.createObjectURL(new Blob([JSON.stringify(doc, null, 1)], { type: 'application/json' })); a.download = `on-my-list-backup-${today()}.json`; a.click(); setTimeout(() => URL.revokeObjectURL(a.href), 5000); },
  copy: async () => { try { await navigator.clipboard.writeText(JSON.stringify(doc)); toast('Backup copied'); } catch { toast('Copy was blocked by the browser'); } },
  wipe: ({ el }) => {
    if (el.dataset.sure) { store.del(K.doc); store.del(K.cache); store.del(K.sync); store.del(K.tmdb); store.del(K.imdb); doc = null; cache = {}; tcache = {}; icache = {}; sync = {}; location.hash = '#home'; render(); return; }
    el.dataset.sure = '1'; el.textContent = 'Tap again to remove everything from this device';
  },
  doImport: () => {
    if (!pendingImport) return;
    const [m] = doc ? merge(doc, pendingImport.doc) : [pendingImport.doc];
    if (doc) { for (const f of ['shows', 'log']) for (const [id, v] of Object.entries(doc[f])) m[f][id] = v; m.cfg = doc.cfg || {}; }
    m.updatedAt = Date.now();
    doc = m; pendingImport = null;
    location.hash = '#home'; save();
    toast('Imported. Finding posters and season info…');
    work();
  },
  doWatchlist: () => {
    if (!pendingWl) return;
    let n = 0;
    for (const w of pendingWl.add) {
      const sid = 'im' + w.imdb;
      doc.shows[sid] = { sid, imdb: w.imdb, name: w.title, q: w.title, year: w.year, hint: '', state: 'watchlist', season: 1, del: false };
      touch(doc.shows[sid]); n++;
    }
    pendingWl = null; save();
    toast(`${n} show${n === 1 ? '' : 's'} added to your watchlist`);
    work();
  },
};
function moveTo(sid, to) {
  const s = doc.shows[sid];
  const list = s.state === 'next' ? upNext() : shows().filter(x => x.state === s.state).sort(ordBy);
  const from = list.indexOf(s);
  if (from < 0 || from === to) { render(); return; }
  const before = list.map(x => ({ sid: x.sid, data: copy(x) }));
  list.splice(from, 1); list.splice(to, 0, s);
  list.forEach((x, n) => { if (x.order !== n) { x.order = n; touch(x); } });
  save();
  offerUndo(`${s.name} moved to #${to + 1}`, before);
}
function reorder(sid, dir) {
  const s = doc.shows[sid];
  const list = s.state === 'next' ? upNext() : shows().filter(x => x.state === s.state).sort(ordBy);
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

// IMDb watchlist export (.csv): Const, Title, Title Type, Year …
function parseCSV(t) {
  const rows = []; let row = [], f = '', q = false;
  for (let i = 0; i < t.length; i++) {
    const c = t[i];
    if (q) { if (c === '"') { if (t[i + 1] === '"') { f += '"'; i++; } else q = false; } else f += c; }
    else if (c === '"') q = true;
    else if (c === ',') { row.push(f); f = ''; }
    else if (c === '\n' || c === '\r') { if (c === '\r' && t[i + 1] === '\n') i++; row.push(f); rows.push(row); row = []; f = ''; }
    else f += c;
  }
  if (f || row.length) { row.push(f); rows.push(row); }
  return rows.filter(r => r.some(x => x.trim()));
}
let pendingWl = null;
async function handleImdbCsv(file) {
  const box = $('#wlPreview');
  try {
    const rows = parseCSV((await file.text()).replace(/^﻿/, ''));
    const H = (rows.shift() || []).map(h => h.trim().toLowerCase());
    const col = n => H.indexOf(n);
    const ci = col('const'), ti = col('title'), ty = col('title type'), yi = col('year');
    if (ci < 0 || ti < 0) throw new Error('This does not look like an IMDb watchlist export.');
    const items = rows.map(r => ({ imdb: (r[ci] || '').trim(), title: (r[ti] || '').trim(), type: ty >= 0 ? (r[ty] || '').trim() : '', year: yi >= 0 ? +r[yi] || null : null })).filter(x => /^tt\d+$/.test(x.imdb));
    const tv = items.filter(x => /tv\s*(mini[\s-]*)?series/i.test(x.type));
    const have = new Set(shows().map(s => s.imdb).filter(Boolean));
    const add = tv.filter(x => !have.has(x.imdb));
    pendingWl = { add };
    box.innerHTML = `<div class="preview"><p>Found <b>${tv.length}</b> TV show${tv.length === 1 ? '' : 's'}${items.length - tv.length ? ` (${items.length - tv.length} movie${items.length - tv.length === 1 ? '' : 's'} and other titles skipped)` : ''}. ${tv.length - add.length ? `${tv.length - add.length} already on your list. ` : ''}<b>${add.length}</b> new.</p>
      ${add.length ? `<p class="fine">${add.slice(0, 12).map(x => esc(x.title)).join(', ')}${add.length > 12 ? '…' : ''}</p><button class="btn pri" data-act="doWatchlist">Add ${add.length} to my watchlist</button>` : ''}</div>`;
  } catch (e) { pendingWl = null; box.innerHTML = `<p class="bad">${esc(e.message)}</p>`; }
}

function toast(msg, canUndo = false) {
  const t = $('#toast');
  if (!canUndo) undoState = null;
  t.innerHTML = `<span>${esc(msg)}</span>${canUndo ? '<button class="undo" data-act="undo">Undo</button>' : ''}`;
  t.hidden = false;
  clearTimeout(toast.t); toast.t = setTimeout(() => { t.hidden = true; undoState = null; }, canUndo ? 7000 : 2800);
}

// ---------- form submits ----------
const forms = {
  auth: async f => {
    const email = f.email.value.trim(), pw = f.password?.value || '';
    const b = f.querySelector('.btn.pri'); b.dataset.label = b.textContent;
    if (!email) return authFail('Enter your email address.');
    if (authMode !== 'reset' && !pw) return authFail('Enter your password.');
    b.disabled = true; b.textContent = authMode === 'up' ? 'Creating your account…' : authMode === 'reset' ? 'Sending…' : 'Signing in…';
    try {
      if (authMode === 'reset') { await cloud.resetPassword(email); authMode = 'in'; render(); $('#ae').value = email; toast('Check your email for a link to reset your password'); return; }
      if (authMode === 'up') await cloud.signUp(f.name.value.trim(), email, pw);
      else await cloud.signIn(email, pw);
    } catch (e) { authFail(authErr(e)); }
  },
  connect: async f => {
    const b = f.querySelector('button'); b.disabled = true; b.textContent = 'Connecting…';
    try { await connect(f.tok.value); toast('Sync connected'); render(); }
    catch (e) { sync = {}; store.del(K.sync); b.disabled = false; b.textContent = 'Connect sync'; toast(e.message); }
  },
  tmdb: f => {
    if (!doc) doc = empty();
    doc.cfg = { ...(doc.cfg || {}), tmdb: f.tk.value.trim(), mt: Date.now() };
    doc.updatedAt = doc.cfg.mt; tcache = {}; store.set(K.tmdb, tcache);
    save(); toast('TMDB key saved');
  },
  omdb: f => {
    if (!doc) doc = empty();
    doc.cfg = { ...(doc.cfg || {}), omdb: f.ok.value.trim(), mt: Date.now() };
    doc.updatedAt = doc.cfg.mt; imdbErr = '';
    save(); toast(doc.cfg.omdb ? 'OMDb key saved. Fetching ratings…' : 'OMDb key removed');
    loadImdb();
  },
  finish: f => {
    const s = doc.shows[modal.sid], n = +f.season.value || 1;
    if (!modal.before) modal.before = [{ sid: s.sid, data: copy(s) }];
    const id = 'l' + uid();
    doc.log[id] = { id, sid: s.sid, s: n, date: f.date.value, rating: +f.rating.value, mt: 0 };
    touch(doc.log[id]);
    const nx = f.next.value;
    const patch = { state: nx, season: n + 1, prev: { ...prevOf(s), log: id } };
    if (nx === 'later') patch.remindAt = `${f.ry.value}-${f.rm.value}`;
    if (nx === 'watching' || nx === 'next') patch.order = nextOrder();
    const before = modal.before || [{ sid: s.sid, data: copy(s) }];
    Object.assign(s, patch); touch(s);
    closeModal(); save(); if (detail) paintDetail();
    offerUndo(`${s.name} ${S(n)} rated ${rate(+f.rating.value)}`, before, [id]);
  },
  remind: f => {
    const s = detailShow();
    const before = modal.before || [{ sid: s.sid, data: copy(s) }];
    Object.assign(s, { prev: prevOf(s), state: 'later', remindAt: `${f.ry.value}-${f.rm.value}`, season: Math.max(1, +f.season.value || 1) }); touch(s);
    closeModal(); save(); paintDetail();
    offerUndo(`Reminder set for ${fmtMonth(`${f.ry.value}-${f.rm.value}`)}`, before);
  },
  log: f => {
    const old = modal.id ? doc.log[modal.id] : null;
    const id = old ? old.id : 'l' + uid();
    const prev = copy(old);
    doc.log[id] = { ...(old || { id, sid: modal.sid }), s: Math.max(1, +f.s.value), date: f.date.value, rating: +f.rating.value };
    touch(doc.log[id]);
    closeModal(); save(); if (detail) paintDetail();
    offerUndo(old ? 'Season updated' : 'Season added', [], old ? [] : [id], old ? [prev] : []);
  },
};

// ---------- streaming deck ----------
function deckGo(dir) {
  const d = $('#deck');
  if (!d) return;
  const cards = [...d.children];
  const k = Math.max(0, Math.min(cards.length - 1, deckIndex() + dir));
  d.scrollTo({ left: cards[k].offsetLeft - (d.clientWidth - cards[k].offsetWidth) / 2, behavior: matchMedia('(prefers-reduced-motion: reduce)').matches ? 'auto' : 'smooth' });
}
function deckIndex() {
  const d = $('#deck');
  if (!d) return 0;
  const mid = d.scrollLeft + d.clientWidth / 2;
  let best = 0, bd = Infinity;
  [...d.children].forEach((c, k) => { const dist = Math.abs(c.offsetLeft + c.offsetWidth / 2 - mid); if (dist < bd) { bd = dist; best = k; } });
  return best;
}
let deckRaf = 0, deckBg = '';
function paintDeck() {
  const d = $('#deck');
  if (!d) return;
  const mid = d.scrollLeft + d.clientWidth / 2;
  [...d.children].forEach(c => {
    const t = Math.min(1, Math.abs(c.offsetLeft + c.offsetWidth / 2 - mid) / c.offsetWidth);
    c.style.transform = `scale(${1 - t * 0.14})`;
    c.style.opacity = 1 - t * 0.45;
  });
  const k = deckIndex();
  document.querySelectorAll('#dots i').forEach((x, j) => x.classList.toggle('on', j === k));
  const bg = d.children[k]?.dataset.bg || '';
  if (bg !== deckBg) { deckBg = bg; const a = $('#amb'); if (a) a.style.backgroundImage = bg ? `url("${bg.replace(/"/g, '%22')}")` : ''; }
}
function bindDeck() {
  const d = $('#deck');
  deckBg = '';
  if (!d) return;
  d.addEventListener('scroll', () => { cancelAnimationFrame(deckRaf); deckRaf = requestAnimationFrame(paintDeck); }, { passive: true });
  d.addEventListener('keydown', e => { if (e.key === 'ArrowLeft') { e.preventDefault(); deckGo(-1); } if (e.key === 'ArrowRight') { e.preventDefault(); deckGo(1); } });
  if (deckPos) d.scrollLeft = deckPos;
  paintDeck();
}
let deckPos = 0;

// ---------- slide any row with the mouse; hold and drag to reorder Up Next ----------
// Touch screens already swipe rows natively. With a mouse, press on any row and slide
// to scroll it. In Up Next the two coexist: slide right away to scroll, or press and
// hold for a moment (the card lifts) and then drag to reorder.
let drag = null, suppressClick = false;
const HOLD = 380;
function bindDrag() {
  const rail = $('#rNext');
  if (!rail || rail.children.length < 2) return;
  rail.addEventListener('pointerdown', dragDown);
  rail.addEventListener('touchmove', e => { if (drag?.active) e.preventDefault(); }, { passive: false });
  rail.addEventListener('contextmenu', e => { if (drag) e.preventDefault(); });
}
document.addEventListener('dragstart', e => { if (e.target.closest?.('.rail, .deck')) e.preventDefault(); });
// Every other row (and the Streaming deck): mouse slide to scroll.
document.addEventListener('pointerdown', e => {
  if (e.pointerType !== 'mouse' || e.button > 0 || drag) return;
  const box = e.target.closest?.('.rail, .deck');
  if (!box || box.id === 'rNext' || box.scrollWidth <= box.clientWidth + 2) return;
  if (e.target.closest('input, textarea, select')) return;
  panDown(e, box);
});
function panDown(e, box, d = {}) {
  const x0 = d.x0 ?? e.clientX, s0 = d.s0 ?? box.scrollLeft, id = e.pointerId;
  let on = false;
  const move = ev => {
    if (ev.pointerId !== id) return;
    const dx = ev.clientX - x0;
    if (!on) { if (Math.abs(dx) < 6) return; on = true; box.classList.add('panning'); box.style.scrollSnapType = 'none'; }
    box.scrollLeft = s0 - dx;
  };
  const up = ev => {
    if (ev.pointerId !== id) return;
    removeEventListener('pointermove', move); removeEventListener('pointerup', up); removeEventListener('pointercancel', up);
    if (!on) return;
    box.classList.remove('panning');
    suppressClick = true; setTimeout(() => { suppressClick = false; }, 80);
    // Let the row settle on the nearest card again, smoothly.
    const from = box.scrollLeft; box.style.scrollSnapType = '';
    box.scrollLeft = from;
  };
  addEventListener('pointermove', move); addEventListener('pointerup', up); addEventListener('pointercancel', up);
  return () => { removeEventListener('pointermove', move); removeEventListener('pointerup', up); removeEventListener('pointercancel', up); };
}
function dragDown(e) {
  const card = e.target.closest('.rc');
  if (!card || e.button > 0 || drag) return;
  const rail = card.parentElement, cards = [...rail.children];
  const d = drag = { card, rail, cards, from: cards.indexOf(card), to: cards.indexOf(card), x0: e.clientX, y0: e.clientY, x: e.clientX, s0: rail.scrollLeft, id: e.pointerId, touch: e.pointerType !== 'mouse', active: false, auto: 0 };
  let stopPan = null;
  const move = ev => {
    if (ev.pointerId !== d.id) return;
    const dx = ev.clientX - d.x0, dy = ev.clientY - d.y0;
    if (!d.active) {
      if (d.touch) { if (Math.hypot(dx, dy) > 10) end(true); return; }
      // Mouse, slid before the hold finished: this is a scroll, not a reorder.
      if (Math.abs(dx) >= 6 && !stopPan) { clearTimeout(d.timer); stopPan = panDown(ev, rail, { x0: d.x0, s0: d.s0 }); end(true); }
      return;
    }
    d.x = ev.clientX;
    const r = rail.getBoundingClientRect();
    d.auto = d.x < r.left + 60 ? -1 : d.x > r.right - 60 ? 1 : 0;
    dragPaint(d);
  };
  const up = ev => { if (ev.pointerId === d.id) end(ev.type === 'pointercancel' && !d.active); };
  const end = cancelled => {
    clearTimeout(d.timer); cancelAnimationFrame(d.raf);
    removeEventListener('pointermove', move); removeEventListener('pointerup', up); removeEventListener('pointercancel', up);
    drag = null;
    if (!d.active) return;
    suppressClick = true; setTimeout(() => { suppressClick = false; }, 80);
    rail.classList.remove('sorting');
    d.cards.forEach(c => { c.style.transform = ''; c.classList.remove('dragging'); });
    rail.style.scrollSnapType = '';
    if (!cancelled && d.to !== d.from) moveTo(card.dataset.sid, d.to);
  };
  addEventListener('pointermove', move); addEventListener('pointerup', up); addEventListener('pointercancel', up);
  d.timer = setTimeout(() => dragStart(d), HOLD);
}
function dragStart(d) {
  if (d.active) return;
  d.active = true;
  d.w = d.cards[1].offsetLeft - d.cards[0].offsetLeft;
  d.rail.style.scrollSnapType = 'none';
  d.rail.classList.add('sorting');
  d.card.classList.add('dragging');
  try { navigator.vibrate?.(15); } catch { }
  const tick = () => {
    if (d.auto) { d.rail.scrollLeft += d.auto * 9; dragPaint(d); }
    d.raf = requestAnimationFrame(tick);
  };
  d.raf = requestAnimationFrame(tick);
  dragPaint(d);
}
function dragPaint(d) {
  const dx = d.x - d.x0 + (d.rail.scrollLeft - d.s0);
  const to = Math.max(0, Math.min(d.cards.length - 1, Math.round(d.from + dx / d.w)));
  d.to = to;
  d.cards.forEach((c, i) => {
    if (c === d.card) { c.style.transform = `translateX(${dx}px) scale(1.06)`; return; }
    const shift = d.from < i && i <= to ? -d.w : to <= i && i < d.from ? d.w : 0;
    c.style.transform = shift ? `translateX(${shift}px)` : '';
  });
}

// ---------- rendering & routing ----------
const VIEWS = { home: vHome, watchlist: vWatchlist, search: vSearch, recent: vRecent, history: vHistory, review: vReview, settings: vSettings };
const route = () => { const h = location.hash.slice(1); return VIEWS[h] ? h : 'home'; };
function render() {
  const r = route();
  const y = scrollY;
  const d = $('#deck'); if (d) deckPos = d.scrollLeft;
  const rails = {}; document.querySelectorAll('#view .rail').forEach(x => { rails[x.id] = x.scrollLeft; });
  const focusId = document.activeElement?.id;
  const gate = cloud.enabled && !user;
  document.body.classList.toggle('noauth', gate);
  $('#view').innerHTML = gate ? vAuth() : VIEWS[r]();
  document.querySelectorAll('#view .rail').forEach(x => { if (rails[x.id]) x.scrollLeft = rails[x.id]; });
  for (const a of document.querySelectorAll('.tabs a')) a.setAttribute('aria-current', a.getAttribute('href') === '#' + r ? 'page' : 'false');
  document.body.classList.toggle('nodoc', !doc);
  paintStatus();
  bindDeck();
  bindDrag();
  scrollTo(0, y);
  if (focusId === 'addq' || focusId === 'hq') { const f = $('#' + focusId); if (f) { f.focus(); f.setSelectionRange(f.value.length, f.value.length); } }
}

document.addEventListener('click', e => {
  if (suppressClick) { suppressClick = false; e.preventDefault(); e.stopPropagation(); return; }
  if (!e.target.closest('.cd.peek')) document.querySelectorAll('.cd.peek').forEach(c => c.classList.remove('peek'));
  const el = e.target.closest('[data-act]');
  if (!el) return;
  const fn = actions[el.dataset.act];
  if (!fn) return;
  e.preventDefault();
  fn({ ...el.dataset, el });
});
document.addEventListener('keydown', e => {
  if (e.key === 'Escape') { if (modal) closeModal(); else if (detail) closeDetail(); }
  const kc = e.altKey && (e.key === 'ArrowLeft' || e.key === 'ArrowRight') && e.target.closest?.('#rNext .rc');
  if (kc) {
    e.preventDefault();
    const sid = kc.dataset.sid, k = [...kc.parentElement.children].indexOf(kc);
    moveTo(sid, Math.max(0, Math.min(kc.parentElement.children.length - 1, k + (e.key === 'ArrowLeft' ? -1 : 1))));
    $(`#rNext [data-sid="${CSS.escape(sid)}"]`)?.focus();
  }
  if ((e.metaKey || e.ctrlKey) && e.key.toLowerCase() === 'z' && undoState && !e.target.closest('input,textarea')) { e.preventDefault(); undo(); }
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
  if (t.id === 'fixq') { clearTimeout(fixTimer); fixTimer = setTimeout(() => runFix(t.value), 350); }
  if (t.id === 'hq') { histQ = t.value; const L = logs().sort((a, b) => b.date.localeCompare(a.date) || b.s - a.s); $('#hbody').innerHTML = histRows(L); }
});
document.addEventListener('change', e => {
  const t = e.target;
  if (t.id === 'xlsx' && t.files[0]) handleXlsx(t.files[0]);
  if (t.id === 'imdbcsv' && t.files[0]) handleImdbCsv(t.files[0]);
  if (t.id === 'restore' && t.files[0]) t.files[0].text().then(txt => {
    try { const d = JSON.parse(txt); if (!d.shows || !d.log) throw 0; [doc] = merge(doc || empty(), d); doc.updatedAt = Date.now(); save(); toast('Backup restored'); work(); }
    catch { toast('That file is not an On My List backup'); }
  });
  if (t.name === 'next') { const p = t.form.querySelector('.remindpick'); if (p) p.hidden = t.value !== 'later'; }
});
addEventListener('hashchange', () => { if (detail) closeDetail(); render(); scrollTo(0, 0); });
document.addEventListener('visibilitychange', () => { if (document.visibilityState === 'visible') { syncNow(); work(); } });
addEventListener('online', () => { syncNow(); work(); });
addEventListener('offline', () => paintStatus());
addEventListener('resize', () => paintDeck());
setInterval(() => { if (document.visibilityState === 'visible') syncNow(); }, 5 * 60e3);

if (cloud.enabled) {
  // Show the last copy of the list straight away while sign-in is checked.
  if (store.get(K.owner) && doc) authReady = true, user = { uid: store.get(K.owner), pending: true };
  render();
  startAccounts();
  if (doc) work();
} else {
  if (doc && advanceStale()) save(true);
  render();
  syncNow();
  work();
}
