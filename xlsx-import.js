// Reads the "On My List" Excel workbook in the browser (no libraries) and turns
// the TV sheets into the app's data document.

async function unzip(buf) {
  const dv = new DataView(buf);
  let e = buf.byteLength - 22;
  while (e >= 0 && dv.getUint32(e, true) !== 0x06054b50) e--;
  if (e < 0) throw new Error('This does not look like an .xlsx file.');
  const n = dv.getUint16(e + 10, true);
  let p = dv.getUint32(e + 16, true);
  const files = new Map();
  const td = new TextDecoder();
  for (let i = 0; i < n; i++) {
    const method = dv.getUint16(p + 10, true), size = dv.getUint32(p + 20, true);
    const nl = dv.getUint16(p + 28, true), xl = dv.getUint16(p + 30, true), cl = dv.getUint16(p + 32, true);
    const off = dv.getUint32(p + 42, true);
    files.set(td.decode(new Uint8Array(buf, p + 46, nl)), { method, size, off });
    p += 46 + nl + xl + cl;
  }
  return async name => {
    const f = files.get(name);
    if (!f) return null;
    const start = f.off + 30 + dv.getUint16(f.off + 26, true) + dv.getUint16(f.off + 28, true);
    const data = new Uint8Array(buf, start, f.size);
    if (f.method === 0) return td.decode(data);
    const stream = new Blob([data]).stream().pipeThrough(new DecompressionStream('deflate-raw'));
    return new Response(stream).text();
  };
}

const xml = s => new DOMParser().parseFromString(s, 'application/xml');
const tags = (node, name) => Array.from(node.getElementsByTagName(name));

export async function readWorkbook(file) {
  const read = await unzip(await file.arrayBuffer());
  const wb = xml(await read('xl/workbook.xml'));
  const rels = xml(await read('xl/_rels/workbook.xml.rels'));
  const target = {};
  for (const r of tags(rels, 'Relationship')) target[r.getAttribute('Id')] = r.getAttribute('Target');
  const ssText = await read('xl/sharedStrings.xml');
  const strings = ssText ? tags(xml(ssText), 'si').map(si => tags(si, 't').map(t => t.textContent).join('')) : [];
  const sheets = [];
  for (const s of tags(wb, 'sheet')) {
    const rid = s.getAttribute('r:id') || s.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id');
    let path = target[rid] || '';
    path = path.startsWith('/') ? path.slice(1) : 'xl/' + path.replace(/^\.\//, '');
    const text = await read(path);
    if (!text) continue;
    const cells = {};
    for (const c of tags(xml(text), 'c')) {
      const t = c.getAttribute('t'), v = c.getElementsByTagName('v')[0];
      let val;
      if (t === 's' && v) val = strings[+v.textContent];
      else if (t === 'inlineStr') val = tags(c, 't').map(x => x.textContent).join('');
      else if (t === 'str' || t === 'e') val = v ? v.textContent : undefined;
      else if (t === 'b') val = v ? v.textContent === '1' : undefined;
      else if (v) val = Number(v.textContent);
      if (val !== undefined && val !== '') cells[c.getAttribute('r')] = val;
    }
    sheets.push({ name: s.getAttribute('name'), cells });
  }
  return sheets;
}

// ---------- turning sheets into data ----------

export const norm = s => String(s ?? '').toLowerCase().replace(/[^a-z0-9]/g, '');

// Spellings in the workbook -> the show's real title (used to search TVmaze).
const FIX = {
  '13reseaonswhy': '13 Reasons Why',
  lacasadepapel: 'Money Heist', lacasadepapelv01: 'Money Heist',
  curbyourenthusism: 'Curb Your Enthusiasm',
  gomorra: 'Gomorrah',
  thehandmaidstale: "The Handmaid's Tale",
  theendoffworld: 'The End of the F***ing World',
  iknowthismuchtrue: 'I Know This Much Is True',
  cathedraldelmar: 'Cathedral of the Sea',
  themarvelousofmrsmaisel: 'The Marvelous Mrs. Maisel', themarvelousofmrsmiasel: 'The Marvelous Mrs. Maisel',
  imnotokaywiththis: 'I Am Not Okay with This',
  behinghereyes: 'Behind Her Eyes',
  suburrabloodonrome: 'Suburra: Blood on Rome',
  lovedeathrebot: 'Love, Death & Robots',
  dexternewblood: 'Dexter: New Blood',
  houseofdragon: 'House of the Dragon',
  americanrus: 'American Rust',
  theonewholives: 'The Walking Dead: The Ones Who Live',
  yourfriendsneigbohrs: 'Your Friends & Neighbors',
  louieck: 'Louie',
  tbbt: 'The Big Bang Theory',
};
// Extra hints that help pick the right show when the name is common.
const HINT = { theoffice: 'NBC', louie: 'FX', episodes: 'Showtime', fargo: 'FX', thebear: 'FX', godless: 'Netflix',
  theoutsider: 'HBO', entourage: 'HBO', warpeace: 'BBC', thisisus: 'NBC', friends: 'NBC', howimetyourmother: 'CBS' };

const SMALL = new Set(['a', 'an', 'and', 'at', 'by', 'for', 'from', 'in', 'of', 'on', 'or', 'the', 'to', 'with']);
function tidy(raw) {
  const s = String(raw).replace(/\*/g, '').replace(/\s+/g, ' ').trim();
  return s.split(' ').map((w, i) => (i && SMALL.has(w.toLowerCase())) ? w.toLowerCase()
    : w === w.toLowerCase() ? w.charAt(0).toUpperCase() + w.slice(1) : w).join(' ');
}
export function canon(raw) {
  const k = norm(String(raw).replace(/\*/g, ''));
  const title = FIX[k] || tidy(raw);
  return { key: norm(title), title };
}
const seasonNum = v => { const m = String(v ?? '').match(/(\d+)/); return m ? +m[1] : null; };
const MONTHS = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec'];
const pad = n => String(n).padStart(2, '0');
export function parseDate(v) {
  if (typeof v === 'number' && v > 20000) {
    const d = new Date(Date.UTC(1899, 11, 30) + v * 864e5);
    return `${d.getUTCFullYear()}-${pad(d.getUTCMonth() + 1)}-${pad(d.getUTCDate())}`;
  }
  const m = String(v ?? '').match(/(\d{1,2})\s*([A-Za-z]{3})[a-z]*\.?\s*'?\s*'?\s*(\d{2,4})/);
  if (!m) return null;
  const mo = MONTHS.indexOf(m[2].toLowerCase());
  if (mo < 0) return null;
  const y = m[3].length === 2 ? 2000 + +m[3] : +m[3];
  return `${y}-${pad(mo + 1)}-${pad(+m[1])}`;
}
function rows(cells) {
  const out = new Map();
  for (const [ref, v] of Object.entries(cells)) {
    const m = ref.match(/^([A-Z]+)(\d+)$/);
    if (!m) continue;
    const r = +m[2];
    if (!out.has(r)) out.set(r, {});
    out.get(r)[m[1]] = v;
  }
  return [...out.entries()].sort((a, b) => a[0] - b[0]);
}
const ENDED = new Set(['ended', 'minis', 'no']);

// Imported items carry mt:1 so anything edited in the app later always wins a merge.
export function toDoc(sheets) {
  const tv = sheets.filter(s => /^TV\s*'/i.test(s.name));
  if (!tv.length) throw new Error('No sheets named like "TV \'19_to_\'21" were found in this workbook.');
  const shows = {}, log = {};
  const showFor = (raw, hint) => {
    const { key, title } = canon(raw);
    const sid = 'x' + key;
    if (!shows[sid]) shows[sid] = { sid, name: title, q: title, hint: hint || HINT[key] || '', state: 'tracking', mt: 1 };
    else if (hint) shows[sid].hint = hint;
    return shows[sid];
  };
  for (const sheet of tv) {
    let header = 0;
    for (const [r, row] of rows(sheet.cells)) {
      if (String(row.B ?? '').trim().toLowerCase() === 'tv show') { header = r; continue; }
      if (!header || row.B == null || String(row.B).trim() === '') continue;
      const s = seasonNum(row.C), date = parseDate(row.F);
      if (!s || !date) continue;
      const show = showFor(row.B, row.E ? String(row.E).trim() : '');
      const id = 'n' + (typeof row.A === 'number' ? row.A : `${norm(sheet.name)}-${r}`);
      const rating = typeof row.G === 'number' ? row.G : parseFloat(row.G);
      log[id] = { id, sid: show.sid, s, date, rating: isFinite(rating) ? rating : null,
        no: typeof row.A === 'number' ? row.A : null, ren: row.D ? String(row.D).trim() : '', mt: 1 };
    }
  }
  // Last known status for each show from the workbook.
  const last = {};
  for (const l of Object.values(log)) {
    const p = last[l.sid];
    if (!p || l.date > p.date || (l.date === p.date && l.s > p.s)) last[l.sid] = l;
  }
  const maxS = sid => Object.values(log).filter(l => l.sid === sid).reduce((m, l) => Math.max(m, l.s), 0);
  for (const s of Object.values(shows)) if (last[s.sid] && ENDED.has(norm(last[s.sid].ren))) s.state = 'done';

  // "Now" / "Next" side lists on the most recent sheet.
  const latest = rows(tv[tv.length - 1].cells);
  const hdr = latest.find(([, row]) => /^(now|next)$/i.test(String(row.J ?? '').trim()));
  const watchCol = hdr && /^now$/i.test(String(hdr[1].J).trim());
  const items = { watching: [], next: [] };
  const parseItem = v => { const m = String(v).trim().match(/^(.*?)\s+S(\d+)\s*$/i); return m ? [m[1], +m[2]] : [String(v).trim(), null]; };
  if (hdr) {
    const cols = { L: [], M: [], N: [], Q: [] };
    for (const [r, row] of latest) {
      if (r <= hdr[0]) continue;
      if (row.J) items[watchCol ? 'watching' : 'next'].push([String(row.J).trim(), seasonNum(row.K)]);
      for (const c of ['L', 'M', 'N']) if (typeof row[c] === 'string') cols[c].push(parseItem(row[c]));
      if (typeof row.Q === 'string' && !/ended/i.test(String(row.R ?? ''))) cols.Q.push([row.Q.trim(), seasonNum(row.R)]);
    }
    items.next.push(...cols.L, ...cols.M, ...cols.N, ...cols.Q);
  }
  let order = 0;
  for (const state of ['watching', 'next']) {
    for (const [name, season] of items[state]) {
      if (!name || /^new show$/i.test(name)) continue;
      const show = showFor(name);
      if (show.state === 'watching' || show.state === 'next') continue;
      const done = maxS(show.sid);
      let s = season || done + 1;
      // Listed a season you already logged as finished, or an older one than the
      // latest you finished (S04 when S05 is logged)? Move on to the one after it.
      if (s <= done) {
        if (show.state === 'done') continue; // finished, and the show is over
        s = done + 1;
      }
      Object.assign(show, { state, season: s, order: order++ });
    }
  }
  const all = Object.values(shows);
  return {
    doc: { v: 1, updatedAt: Date.now(), shows, log },
    summary: {
      seasons: Object.keys(log).length, shows: all.length,
      watching: all.filter(s => s.state === 'watching').sort((a, b) => a.order - b.order).map(s => `${s.name} S${pad(s.season)}`),
      next: all.filter(s => s.state === 'next').sort((a, b) => a.order - b.order).map(s => `${s.name} S${pad(s.season)}`),
      sheets: tv.map(s => s.name),
    },
  };
}
