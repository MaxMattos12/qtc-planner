/**
 * @OnlyCurrentDoc
 * This keeps the script's permission to the one Sheet it is attached to, not every Sheet in the account.
 */
/* Crew day planner: the Google side.
   Google Sheets holds the data. Each person has a private link, and this script decides what that link may see or change.
   Never share the Google Sheet itself: it holds every price, and the owner's link. */

const TABS_ = {jobs: 'Jobs', checks: 'Daily checks', setup: 'Setup', fleet: 'Fleet'};
/* Do not change the number of headings here: the saved records are read from the columns after them. */
const HEAD_ = {
  jobs: ['Date', 'Job #', 'Customer', 'Type', 'Crew leader', 'Crew', 'Price', 'Expenses', 'Planned hours', 'Actual hours'],
  checks: ['Date'],
  setup: ['What'],
  fleet: ['Truck or equipment', 'What', 'Due', 'Status']
};
const PART_ = 45000; /* a Sheet cell holds at most 50,000 characters */

/* ---------- ways in ---------- */

/* The planner page straight from Google. Works on its own; the installed app uses doPost instead. */
function doGet(e) {
  init_();
  const key = String((e && e.parameter && e.parameter.k) || '').replace(/[^a-z0-9]/gi, '');
  return HtmlService.createHtmlOutput(PAGE.join('\n').replace('__KEY__', key))
    .setTitle(setup_().title || 'Crew day planner')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}
function doPost(e) {
  return ContentService.createTextOutput(api(e && e.postData && e.postData.contents)).setMimeType(ContentService.MimeType.JSON);
}
/* Every request comes through here. "final" means trying again will not help. */
function api(request) {
  try {
    const q = JSON.parse(request), args = q.args || [], key = String(q.key || '');
    init_();
    if (q.fn === 'load') return JSON.stringify({ok: load_(key, Number(args[0]) || 0)});
    if (q.fn === 'save') return JSON.stringify({ok: save_(key, args[0])});
    if (q.fn === 'links') return JSON.stringify({ok: links_(key, args[0], args[1])});
    if (q.fn === 'toSpanish') return JSON.stringify({ok: toSpanish_(key, args[0])});
    stop_('Unknown request');
  } catch (err) {
    return JSON.stringify({error: err.message || String(err), final: !!err.final});
  }
}
function stop_(message) { const e = new Error(message); e.final = true; throw e; }
function locked_(work) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return work(); } finally { lock.releaseLock(); }
}

/* Makes any missing tab, and loads the starting setup the first time only. */
function init_() {
  const book = SpreadsheetApp.getActiveSpreadsheet(), props = PropertiesService.getScriptProperties();
  if (Object.values(TABS_).every(n => book.getSheetByName(n)) && book.getSheetByName(OWNER_TAB_) && props.getProperty('link:owner')) return;
  locked_(() => {
    for (const col in TABS_) {
      if (book.getSheetByName(TABS_[col])) continue;
      const sh = book.insertSheet(TABS_[col]);
      sh.appendRow(['ID (do not edit)', 'Version (do not edit)', ...HEAD_[col], 'Planner data (do not edit)']);
      sh.setFrozenRows(1);
      if (col === 'setup') put_(col, 'lists', SEED);
    }
    SpreadsheetApp.flush();
    const now = setup_();
    if (now.people.some(p => !p.id)) {
      const version = version_() + 1;
      put_('setup', 'lists', withIds_(now, now), row_('setup', 'lists'), version);
      SpreadsheetApp.flush();
      props.setProperty('version', String(version));
    }
    ownerTab_(book, props);
  });
}

/* ---------- who may see what ---------- */

const OWNER_TAB_ = 'Owner link';
const SCREENS_ = ['plan', 'prep', 'crew', 'results', 'leaders', 'phc', 'fleet', 'reports', 'setup'];
/* the built-in screens plus any note places added in Setup */
const screens_ = setup => SCREENS_.concat(((setup && setup.places) || []).map(p => p.id).filter(id => SCREENS_.indexOf(id) < 0));
const newCode_ = () => Utilities.getUuid().replace(/-/g, '');

function url_() {
  const props = PropertiesService.getScriptProperties(), saved = props.getProperty('url');
  if (saved) return saved;
  let url = '';
  try { url = ScriptApp.getService().getUrl() || ''; } catch (e) {}
  if (!/\/exec$/.test(url)) return '';
  props.setProperty('url', url);
  return url;
}
/* A person's link: the installed app if it has been opened by an administrator, otherwise the Google page. */
function linkFor_(code) {
  const url = url_(), app = PropertiesService.getScriptProperties().getProperty('app');
  if (!url) return '';
  const id = url.replace(/^https:\/\/script\.google\.com\//, '').replace(/\/exec$/, '').replace(/^macros\/s\//, '');
  return app ? app + '#s=' + id + '&k=' + code : url + '?k=' + code;
}
function ownerTab_(book, props) {
  if (!props.getProperty('link:owner')) props.setProperty('link:owner', newCode_());
  const code = props.getProperty('link:owner'), link = linkFor_(code), sh = book.getSheetByName(OWNER_TAB_) || book.insertSheet(OWNER_TAB_);
  sh.getRange(1, 1, 4, 1).setValues([
    ['This is the owner\'s private way in. It opens everything, so do not share it or this Sheet.'],
    [link ? '=HYPERLINK("' + link + '","Click here to open your planner")' : 'Open your planner link and paste in the code below.'],
    ['Your code:'], ['~' + code]]);
}

/* the setup record, straight from the Sheet */
function setup_() {
  const at = row_('setup', 'lists'), sh = sheet_('setup');
  return at ? parse_(sh.getRange(at, 1, 1, sh.getLastColumn()).getValues()[0], 'setup') : SEED;
}
/* row number of a record, or 0 */
function row_(col, id) { const i = index_(sheet_(col)).findIndex(r => r[0] === col + ':' + id); return i < 0 ? 0 : i + 2; }
/* every person keeps one id for life, so a link follows them through a rename */
function withIds_(next, now) {
  const used = new Set(next.people.map(p => p.id).filter(Boolean));
  return Object.assign({}, next, {people: next.people.map(p => {
    if (p.id) return p;
    const old = now.people.find(o => o.name === p.name && o.id && !used.has(o.id)), id = old ? old.id : 'p' + newCode_().slice(0, 10);
    used.add(id);
    return Object.assign({}, p, {id: id});
  })});
}

/* Finds the person behind a link. The role decides the basic screens; "opens" adds to them. */
function who_(key, setup) {
  key = String(key || '');
  if (key.length < 20) return null;
  const all = PropertiesService.getScriptProperties().getProperties();
  const hit = Object.keys(all).find(k => k.indexOf('link:') === 0 && all[k] === key);
  if (!hit) return null;
  if (hit === 'link:owner') return {name: 'Owner', screens: screens_(setup), full: true};
  const p = setup.people.find(x => x.id === hit.slice(5));
  if (!p) return null;
  const extra = p.opens || [], leader = p.role ? p.role === 'Crew leader' : !!p.leader;
  const has = s => extra.includes('setup') || extra.includes(s) || s === 'crew' || (s === 'leaders' && leader);
  const screens = screens_(setup).filter(has);
  return {name: p.name, screens: screens, full: screens.some(s => ['plan', 'reports', 'setup'].includes(s))};
}
const can_ = (me, screen) => me.screens.includes(screen);

const usualTo_ = (t, setup) => (setup.noteTo && setup.noteTo[t]) || (/prep/i.test(t) ? ['prep'] : /plant health|phc/i.test(t) ? ['phc'] : /leader/i.test(t) ? ['leaders'] : /result/i.test(t) ? ['results'] : ['crew']);
const recent_ = date => String(date) >= new Date(Date.now() - 30 * 864e5).toISOString().slice(0, 10);
/* the break-even rate and target in force on a date, so a change never rewrites past jobs */
const rateOn_ = (setup, date) => (setup.rates || []).filter(r => r.from <= date).pop() || {rate: setup.rate, target: setup.target};

/* Cuts a record down to what this person may have. undefined means: do not send it. */
function view_(me, col, id, v, setup) {
  if (me.full || !v) return v;
  if (col === 'fleet') return can_(me, 'fleet') ? v : undefined;
  if (col === 'setup') {
    const out = {title: v.title || '', company: v.company || '', cphone: v.cphone || '', color: v.color || '', tabs: v.tabs || null, places: v.places || null, fields: (v.fields || []).filter(f => f.crew), checks: v.checks, trucks: v.trucks, trailers: v.trailers, machines: v.machines, noteTitles: v.noteTitles || null, noteTo: v.noteTo || {}, prepTeam: v.prepTeam || [], expItems: [], roles: [],
      people: v.people.map(p => ({name: p.name, check: p.check !== false}))};
    if (can_(me, 'leaders')) { out.rate = v.rate; out.target = v.target; out.rates = v.rates || null; out.basis = v.basis || ''; }
    return out;
  }
  if (col === 'checks') {
    if (!recent_(id)) return undefined;
    return can_(me, 'prep') ? {done: v.done || {}, who: v.who || null} : {done: {}};
  }
  if (!recent_(v.date)) return undefined;
  const out = {}, own = can_(me, 'leaders') && v.leader === me.name;
  /* Someone with only the crew screens gets the address, phone and notes for jobs they are on, and not for the rest. */
  const near = v.leader === me.name || (v.members || []).includes(me.name) || me.screens.some(s => s !== 'crew' && s !== 'leaders');
  for (const k of ['date', 'num', 'name', 'type', 'start', 'hours', 'each', 'leader', 'members', 'trucks', 'trailers', 'machines', 'tow', 'ride', 'drivers'].concat(near ? ['addr', 'phone'] : [])) if (k in v) out[k] = v[k];
  const price = Number(v.price) || 0, net = price - spent_(v), r = rateOn_(setup, v.date);
  out.extra = {};
  if (near) for (const f of setup.fields || []) if (f.crew && v.extra && v.extra[f.id]) out.extra[f.id] = v.extra[f.id];
  const room = setup.basis === 'price' ? net - price * r.target / 100 : net * (1 - r.target / 100);
  out.max = Math.round(Math.max(0, room) / r.rate * 10) / 10;
  if (own) { out.net = net; out.base = price; }
  if (own || can_(me, 'results')) out.actual = v.actual || '';
  out.notes = !near ? [] : (v.notes || []).map(n => {
    const to = (n.to && n.to.length ? n.to : usualTo_(n.title, setup)).filter(s => can_(me, s) && (s !== 'leaders' || own));
    return Object.assign({}, n, {to: to});
  }).filter(n => n.to.length);
  return out;
}

/* What will be stored, or an error if this person may not change it. */
function allowed_(me, q, now) {
  const no = () => stop_('Your link does not allow that change');
  if (!/^[\w-]{1,40}$/.test(q.id)) no();
  const merged = () => q.val && now ? merge_(q.before, q.val, now) : q.val;
  if (q.col === 'jobs') {
    if (can_(me, 'plan')) return merged();
    if (can_(me, 'results') && now && q.val) return Object.assign({}, now, {actual: String(q.val.actual || '').slice(0, 12)});
    no();
  }
  if (q.col === 'fleet') { if (can_(me, 'fleet') || can_(me, 'plan')) return merged(); no(); }
  if (q.col === 'checks') {
    if (!q.val || !/^\d{4}-\d\d-\d\d$/.test(q.id)) no();
    if (can_(me, 'plan')) return merged();
    if (can_(me, 'prep')) {
      const out = Object.assign({}, now, {done: merge_((q.before || {}).done, q.val.done || {}, (now || {}).done || {})});
      if (Array.isArray(q.val.who)) out.who = q.val.who.slice(0, 2).map(String);
      return out;
    }
    no();
  }
  if (q.col !== 'setup' || q.id !== 'lists' || !q.val) no();
  if (can_(me, 'setup')) return withIds_(merged(), now);
  if (can_(me, 'plan') && Array.isArray(q.val.noteTitles)) return Object.assign({}, now, {noteTitles: q.val.noteTitles.map(String)});
  no();
}

/* Personal links, for administrators. action: "", "new", "off", "url" or "app" */
function links_(key, action, id) {
  return locked_(() => {
    const setup = setup_(), me = who_(key, setup), props = PropertiesService.getScriptProperties();
    if (!me || !can_(me, 'setup')) stop_('Only an administrator can manage links');
    if (action === 'url') {
      if (!/^https:\/\/script\.google\.com\/[\w\-./]+\/exec$/.test(id)) stop_('That is not a planner link. It ends in /exec');
      props.setProperty('url', id);
      ownerTab_(SpreadsheetApp.getActiveSpreadsheet(), props);
    } else if (action === 'app') {
      if (!/^https:\/\/[\w\-.]+\/[\w\-./]*$/.test(id)) stop_('That is not a web address');
      props.setProperty('app', id);
      ownerTab_(SpreadsheetApp.getActiveSpreadsheet(), props);
    } else if (action) {
      if (!setup.people.some(p => p.id === id)) stop_('That person is not in Setup');
      if (action === 'new') props.setProperty('link:' + id, newCode_());
      if (action === 'off') props.deleteProperty('link:' + id);
    }
    const all = props.getProperties(), out = {};
    for (const p of setup.people) if (all['link:' + p.id]) out[p.id] = linkFor_(all['link:' + p.id]) || all['link:' + p.id];
    return {url: url_(), app: all.app || '', links: out};
  });
}

/* ---------- the Sheet ---------- */

function sheet_(col) {
  if (!Object.prototype.hasOwnProperty.call(TABS_, col)) stop_('Unknown list');
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(TABS_[col]);
  if (!sh) throw new Error('The "' + TABS_[col] + '" tab is missing');
  return sh;
}
/* [[id, version], ...] for every row under the heading */
function index_(sh) {
  const n = sh.getLastRow() - 1;
  return n > 0 ? sh.getRange(2, 1, n, 2).getValues() : [];
}
function parse_(row, col) {
  const text = row.slice(2 + HEAD_[col].length).map(x => String(x)).filter(x => x).map(x => x.slice(1)).join('');
  return text ? JSON.parse(text) : null;
}
function version_() {
  const p = PropertiesService.getScriptProperties(), v = Number(p.getProperty('version'));
  if (v) return v;
  let top = 1;
  for (const col in TABS_) for (const r of index_(sheet_(col))) top = Math.max(top, Number(r[1]) || 0);
  p.setProperty('version', String(top));
  return top;
}
const spent_ = v => Object.values(v.exp || {}).reduce((a, b) => a + (Number(b) || 0), 0);
/* text that starts like a formula is stored as plain text */
const plain_ = v => /^[=+\-@']/.test(String(v == null ? '' : v)) ? "'" + v : (v == null ? '' : v);
function columns_(col, id, v) {
  if (!v) return HEAD_[col].map((h, i) => i ? '' : 'Deleted');
  if (col === 'fleet') return [plain_(v.item), plain_(v.what), v.due ? "'" + v.due : '', v.out ? 'Out of service' : v.done ? 'Done' : 'Open'];
  if (col !== 'jobs') return ["'" + id];
  return ["'" + v.date, plain_(v.num), plain_(v.name), plain_(v.type), plain_(v.leader), plain_((v.members || []).join(', ')), plain_(v.price), spent_(v), plain_(v.hours), plain_(v.actual)];
}
/* writes one row; the caller holds the lock */
function put_(col, id, v, at, version) {
  const sh = sheet_(col), text = v ? JSON.stringify(v) : '', parts = [];
  for (let i = 0; i < text.length; i += PART_) parts.push('~' + text.slice(i, i + PART_));
  const row = [col + ':' + id, version || 1, ...columns_(col, id, v), ...parts];
  while (row.length < sh.getLastColumn()) row.push('');
  if (!at) { sh.appendRow(row); return; }
  if (row.length > sh.getMaxColumns()) sh.insertColumnsAfter(sh.getMaxColumns(), row.length - sh.getMaxColumns());
  sh.getRange(at, 1, 1, row.length).setValues([row]);
}

/* Everything this person may see that changed after version "since". 0 returns it all. */
function load_(key, since) {
  const version = version_(), out = [], setup = setup_(), me = who_(key, setup);
  if (!me) return {denied: true};
  if (since === version) return {version: version, docs: out, me: me};
  let all = !since || since > version;
  /* a change in Setup can change what a crew link shows on every job, so start them over */
  if (!all && !me.full) all = index_(sheet_('setup')).some(r => Number(r[1]) > since);
  if (all) since = 0;
  for (const col in TABS_) {
    const sh = sheet_(col), rows = index_(sh), wide = sh.getLastColumn();
    let first = -1, last = -1;
    rows.forEach((r, i) => { if (r[0] && Number(r[1]) > since) { if (first < 0) first = i; last = i; } });
    if (first < 0) continue;
    sh.getRange(first + 2, 1, last - first + 1, wide).getValues().forEach(r => {
      const id = String(r[0]);
      if (id.indexOf(col + ':') !== 0 || !(Number(r[1]) > since)) return;
      const name = id.slice(col.length + 1), val = view_(me, col, name, parse_(r, col), setup);
      if (val !== undefined && !(all && val === null)) out.push({col: col, id: name, version: Number(r[1]), val: val});
    });
  }
  return {version: version, docs: out, me: me, all: all};
}

const isObj_ = x => !!x && typeof x === 'object' && !Array.isArray(x);
const same_ = (a, b) => {
  if (a === b) return true;
  if (Array.isArray(a) && Array.isArray(b)) return a.length === b.length && a.every((x, i) => same_(x, b[i]));
  if (!isObj_(a) || !isObj_(b)) return false;
  const k = Object.keys(a);
  return k.length === Object.keys(b).length && k.every(x => x in b && same_(a[x], b[x]));
};
/* what tells one list entry from another, or null when the list cannot be matched up */
const keys_ = list => {
  const k = list.map(x => isObj_(x) ? x.id || x.key || x.title || x.name : typeof x === 'string' ? x : null);
  return k.every(Boolean) && new Set(k).size === k.length ? k : null;
};
/* Keeps both people's changes when two screens change different parts of the same record. */
function merge_(base, mine, theirs) {
  if (same_(base, theirs)) return mine;
  if (same_(base, mine)) return theirs;
  if (Array.isArray(mine) && Array.isArray(theirs) && Array.isArray(base)) {
    const kb = keys_(base), km = keys_(mine), kt = keys_(theirs);
    if (!kb || !km || !kt) return mine;
    const out = [];
    mine.forEach((x, i) => {
      const b = kb.indexOf(km[i]), t = kt.indexOf(km[i]);
      if (t >= 0) out.push(merge_(b >= 0 ? base[b] : undefined, x, theirs[t]));
      else if (b < 0) out.push(x); /* added here; if it was in base, the other person removed it */
    });
    theirs.forEach((x, i) => { if (km.indexOf(kt[i]) < 0 && kb.indexOf(kt[i]) < 0) out.push(x); });
    return out;
  }
  if (!isObj_(mine) || !isObj_(theirs)) return mine;
  const b = isObj_(base) ? base : {}, out = {};
  for (const k of new Set([...Object.keys(theirs), ...Object.keys(mine)])) {
    const v = merge_(b[k], mine[k], theirs[k]);
    if (v !== undefined) out[k] = v;
  }
  return out;
}

/* Saves one record. "before" is what the screen had before the change; val null deletes. */
function save_(key, q) {
  return locked_(() => {
    const setup = setup_(), me = who_(key, setup);
    if (!me) stop_('This link no longer works');
    const sh = sheet_(q.col), at = row_(q.col, q.id);
    const now = at ? parse_(sh.getRange(at, 1, 1, sh.getLastColumn()).getValues()[0], q.col) : null;
    const val = allowed_(me, q, now), version = version_() + 1;
    put_(q.col, q.id, val, at, version);
    SpreadsheetApp.flush();
    PropertiesService.getScriptProperties().setProperty('version', String(version));
    return {col: q.col, id: q.id, version: version, val: view_(me, q.col, q.id, val, q.col === 'setup' ? val : setup)};
  });
}

/* English to Spanish with Google's translator, one line at a time so line breaks stay put. */
function toSpanish_(key, texts) {
  const me = who_(key, setup_());
  if (!me || !can_(me, 'plan')) stop_('Your link does not allow that');
  return texts.map(t => String(t).split('\n').map(l => l.trim() ? LanguageApp.translate(l, 'en', 'es') : '').join('\n'));
}

/* The starting setup. Used once, when the Sheet is new. */
const SEED = {"title":"Crew day planner","rate":125,"target":20,"people":[],"trucks":[],"trailers":[],"machines":[],"roles":[],"checks":["Fuel trucks and machines","Saws, fuel and bar oil","Climbing gear and PPE","Cones and signs"],"expItems":[{"key":"dump","label":"Dump fees","amt":0,"equip":false},{"key":"permit","label":"Permit","amt":0,"equip":false},{"key":"crane","label":"Crane","amt":0,"equip":true}],"noteTitles":["Job details","Morning prep","Results notes","Customer concerns","Neighbor concerns","Access and parking","Gate code","Hazards","Pets on site"],"noteTo":{"Job details":["crew","prep","results"],"Morning prep":["crew","prep","results"]}};

/* The planner page, one line of it per line here. Made by tools/build.mjs from index.html, app.css and app.js. */
const PAGE = [
"<!DOCTYPE html>",
"<html lang=\"en\"><head><meta charset=\"utf-8\"><title>Crew day planner</title>",
"<style>",
"/* Quality Tree Care black and gold. --acc is the owner's \"Main colour\" from Setup, gold unless changed. */",
":root{color-scheme:light dark;--black:#161513;--onblack:#f6f3ea;--acc:#e3b130;--accink:#161513;",
"--bg:light-dark(#eceded,#111110);--card:light-dark(#fff,#1d1c1a);--ink:light-dark(#1a1917,#f2f0ea);--mute:light-dark(#57554f,#b5b1a6);--line:light-dark(#cfcfcb,#3b3934);--field:light-dark(#86847c,#77736a);",
"--good:light-dark(#125c2b,#93dba5);--goodbg:light-dark(#dcf1e0,#16361f);--bad:light-dark(#97200f,#ffb1a4);--badbg:light-dark(#fde3dd,#4a1c13);--warnbg:light-dark(#fff0c4,#40330c);",
"--head:\"Barlow Semi Condensed\",\"Arial Narrow\",system-ui,sans-serif;--safeb:env(safe-area-inset-bottom,0px)}",
"*{box-sizing:border-box;min-width:0}",
"html{font:100%/1.5 system-ui,-apple-system,\"Segoe UI\",Roboto,sans-serif;-webkit-text-size-adjust:100%}",
"/* phones follow the text size chosen in the phone's own settings */",
"@supports(font:-apple-system-body){@media(pointer:coarse){html{font:-apple-system-body}}}",
"body{margin:0;background:var(--bg);color:var(--ink);font-size:1rem;line-height:1.5;overflow-x:clip;padding-bottom:calc(5.5rem + var(--safeb))}",
"[hidden]{display:none!important}",
"h1,h2,h3,p{margin:0}.screen{font:700 1.7rem/1.1 var(--head);margin:.1rem 0 .9rem}h2{font:700 1.35rem/1.15 var(--head)}h3,.sub{font:700 1.12rem/1.2 var(--head)}",
"a{color:inherit;text-underline-offset:.18em}",
"button,input,select,textarea{font:inherit;color:inherit;margin:0}",
"button{cursor:pointer;min-height:2.75rem;border-radius:.6rem;border:1.5px solid var(--field);background:var(--card);padding:.5rem .95rem;font-weight:600;touch-action:manipulation}",
"button:disabled{opacity:.45;cursor:default}",
"button.main{background:var(--acc);border-color:var(--acc);color:var(--accink)}",
"button.plain{border-color:transparent;background:none;text-decoration:underline;text-underline-offset:.2em;padding-inline:.5rem}",
"button.risk{color:var(--bad);border-color:var(--bad)}",
"button.icon{padding:0;width:2.75rem;display:inline-grid;place-items:center;flex:none}",
"svg{width:1.5rem;height:1.5rem;display:block;fill:none;stroke:currentColor;stroke-width:1.9;stroke-linecap:round;stroke-linejoin:round;flex:none}",
":focus-visible{outline:3px solid light-dark(#0b57d0,#9cc3ff);outline-offset:2px}",
"main:focus{outline:none}",
"input,select,textarea{width:100%;min-height:2.9rem;border:1.5px solid var(--field);border-radius:.6rem;background:var(--card);padding:.5rem .75rem;font-size:max(1rem,16px)}",
"textarea{min-height:5.5rem;resize:vertical;line-height:1.45}",
"input[type=checkbox]{width:1.6rem;height:1.6rem;min-height:0;flex:none;accent-color:light-dark(#125c2b,#93dba5);margin:0}",
"input[type=color]{padding:.2rem}",
"input[aria-invalid=true]{border-color:var(--bad);border-width:2.5px}",
".skip{position:absolute;left:-999px;top:0;z-index:20;background:var(--card);padding:.75rem}.skip:focus{left:.5rem;top:.5rem}",
"",
".vh{position:absolute;width:1px;height:1px;overflow:hidden;clip-path:inset(50%);white-space:nowrap}",
".top{background:var(--black);color:var(--onblack);display:flex;align-items:center;gap:.75rem;padding:calc(.5rem + env(safe-area-inset-top,0px)) 1rem .5rem}",
".top .icon{background:none;border-color:#6d6a61}",
".brand{flex:1;display:flex;flex-direction:column;line-height:1.15}.brand b{font:700 1.3rem/1.1 var(--head)}.brand>span{font-size:.88rem;color:#d0ccbf;display:flex;flex-wrap:wrap;gap:0 .8rem}.brand a{padding:.15rem 0}",
".status{font-size:.85rem;color:#e9e4d5;text-align:end;max-width:46%}",
".daybar{background:var(--black);color:var(--onblack);display:flex;align-items:center;gap:.5rem;padding:.25rem 1rem .75rem;border-bottom:.3rem solid var(--acc)}",
".daybar button{background:none;border-color:#6d6a61}",
".dayname{position:relative;flex:1;text-align:center;font:700 1.35rem/1.15 var(--head);border:1.5px solid #6d6a61;border-radius:.6rem;min-height:2.75rem;display:grid;place-content:center;padding:.15rem .5rem}",
".dayname small{display:block;font:500 .82rem/1.2 system-ui,sans-serif;color:#d0ccbf}",
".dayname input{position:absolute;inset:0;opacity:0;width:100%;height:100%;cursor:pointer}",
".dayname:focus-within{outline:3px solid #9cc3ff;outline-offset:2px}",
"#nav{position:fixed;inset:auto 0 0;z-index:8;background:var(--card);border-top:1.5px solid var(--line);display:flex;padding:.3rem .3rem calc(.3rem + var(--safeb))}",
"#nav button{flex:1 1 0;border:0;background:none;display:flex;flex-direction:column;align-items:center;gap:.15rem;padding:.35rem .1rem;font-size:.8rem;line-height:1.15;position:relative;color:var(--mute);min-height:3.5rem}",
"#nav button[aria-current]{color:var(--ink);font-weight:700}",
"#nav button[aria-current] svg{background:var(--acc);color:var(--accink);box-shadow:0 0 0 .35rem var(--acc);border-radius:.15rem}",
"#nav svg{margin:.3rem}",
"#nav .wideonly{display:none}",
".badge{position:absolute;top:.1rem;left:calc(50% + .6rem);background:var(--bad);color:var(--card);border-radius:1rem;font-size:.8rem;min-width:1.35rem;padding:0 .3rem;line-height:1.35rem;font-weight:700}",
"main{padding:1rem;max-width:78rem;margin:0 auto;display:block}",
".wait{padding:3rem 0;text-align:center;color:var(--mute)}",
".card{background:var(--card);border-radius:.85rem;padding:1rem;margin-bottom:.9rem;border:1px solid var(--line)}",
".stackv>*+*{margin-top:.75rem}",
".row{display:flex;gap:.6rem;align-items:center;flex-wrap:wrap}.between{justify-content:space-between}.grow{flex:1 1 9rem}",
".mute{color:var(--mute);font-size:.95rem}",
".grid{display:grid;gap:.75rem;grid-template-columns:repeat(auto-fit,minmax(min(100%,13rem),1fr))}",
".f{display:block;font-weight:600;font-size:.95rem}.f>*{margin-top:.25rem;font-weight:400}",
".f small{font-weight:400;color:var(--mute);display:block}",
".pill{display:inline-block;border-radius:.45rem;padding:.1rem .55rem;font-weight:700;font-variant-numeric:tabular-nums;white-space:nowrap}",
".good{background:var(--goodbg);color:var(--good)}.bad{background:var(--badbg);color:var(--bad)}",
".warn{background:var(--warnbg);border-radius:.6rem;padding:.6rem .8rem;display:flex;gap:.6rem}.warn svg{width:1.25rem;height:1.25rem;margin-top:.12rem}.warn+.warn{margin-top:.5rem}",
".num{font:700 2.1rem/1 var(--head);font-variant-numeric:tabular-nums}",
".line{border-top:1px solid var(--line);padding-top:.8rem;margin-top:.8rem}",
".note{margin-top:.5rem;white-space:pre-wrap;overflow-wrap:anywhere}.note i{font-style:normal;color:var(--mute)}",
".tel{display:inline-flex;align-items:center;gap:.5rem;min-height:2.75rem;font-weight:600}.tel svg{width:1.2rem;height:1.2rem}",
"/* the margin bar: stays in view while a job is being filled in */",
".calc{position:sticky;top:0;z-index:5;background:var(--black);color:var(--onblack);margin:0 -1rem 1rem;padding:.7rem 1rem .75rem;border-bottom:.3rem solid var(--acc)}",
".calc .big{font:700 2.7rem/.95 var(--head);font-variant-numeric:tabular-nums}",
".calc .good,.calc .bad{background:none}.calc .good{color:#8fe0a4}.calc .bad{color:#ffb1a4}",
".calc .right{text-align:end;margin-inline-start:auto}.calc .right b{font:700 1.8rem/1 var(--head);display:block}",
".calc p{font-size:.92rem;color:#ddd8c9;margin-top:.35rem}",
".gauge{height:.5rem;border-radius:.3rem;background:#4a4740;margin-top:.5rem;position:relative}",
".gauge i{position:absolute;inset:0 auto 0 0;border-radius:.3rem;background:#8fe0a4}.gauge i.low{background:#ffb1a4}",
".gauge u{position:absolute;top:-.2rem;bottom:-.2rem;width:3px;background:var(--onblack)}",
".editor .card{padding-top:0;overflow:clip}",
".edhead{display:flex;justify-content:space-between;align-items:center;gap:.5rem;padding:.8rem 0}",
"details{border-top:1px solid var(--line)}details:last-of-type{border-bottom:1px solid var(--line)}",
"summary{list-style:none;cursor:pointer;display:flex;align-items:center;gap:.75rem;min-height:3.4rem;padding:.6rem 0}",
"summary::-webkit-details-marker{display:none}",
"summary>span{flex:1;overflow-wrap:anywhere}summary>span b{display:block;font:700 1.12rem/1.2 var(--head)}summary>span small{display:block;color:var(--mute);font-size:.95rem;line-height:1.35}",
"summary>svg:last-child{transition:transform .15s}details[open]>summary>svg:last-child{transform:rotate(180deg)}",
".in{padding:0 0 1.1rem}.in>*+*{margin-top:.8rem}",
".card>details:first-child{border-top:0;margin-top:-.6rem}.card>details:last-child{border-bottom:0;margin-bottom:-.6rem}",
".chips{display:flex;flex-wrap:wrap;gap:.5rem}",
".chip{display:inline-flex;align-items:center;gap:.4rem;border-radius:1.5rem;font-weight:500;text-align:start}",
".chip svg{width:1.1rem;height:1.1rem;stroke-width:3}",
".chip[aria-pressed=true]{background:var(--acc);border-color:var(--acc);color:var(--accink);font-weight:700}",
".check{display:flex;gap:.75rem;align-items:center;min-height:2.75rem;cursor:pointer}",
".tick{display:flex;gap:.9rem;align-items:center;min-height:3.4rem;padding:.45rem 0;border-top:1px solid var(--line);cursor:pointer;font-size:1.05rem}",
".tick input{width:1.95rem;height:1.95rem}.tick:has(:checked) span{color:var(--mute);text-decoration:line-through}",
".savebar{position:sticky;bottom:0;background:var(--card);margin:1rem -1rem 0;padding:.75rem 1rem calc(.75rem + var(--safeb));border-top:1.5px solid var(--line);display:flex;gap:.6rem;align-items:center;flex-wrap:wrap;z-index:4}",
".savebar .main{flex:1 1 9rem;min-height:3.1rem;font-size:1.08rem}",
".err{color:var(--bad);font-weight:600;flex:1 1 100%}.err:empty{display:none}",
".money{position:relative}.money::before{content:\"$\";position:absolute;left:.75rem;bottom:.68rem;color:var(--mute)}.money input{padding-left:1.6rem}",
".bar{height:.75rem;border-radius:.4rem;background:var(--line);overflow:hidden}.bar i{display:block;height:100%;background:var(--good)}",
".mine{border:2.5px solid var(--acc)}",
".toast{position:fixed;left:50%;transform:translateX(-50%);bottom:calc(5.2rem + var(--safeb));z-index:30;background:var(--black);color:var(--onblack);border:1.5px solid #6d6a61;border-radius:.7rem;padding:.8rem 1.1rem;width:max-content;max-width:calc(100vw - 2rem);font-weight:600}",
"dialog{border:0;border-radius:1rem;background:var(--card);color:var(--ink);padding:1.25rem;width:min(27rem,calc(100vw - 2rem))}dialog::backdrop{background:#000a}",
"dialog .row{margin-top:1.1rem}",
".sheet{margin:auto auto 0;width:100%;max-width:34rem;max-height:88dvh;overflow:auto;border-radius:1rem 1rem 0 0;padding-bottom:calc(1.25rem + var(--safeb))}",
".sheet .list button{display:flex;width:100%;align-items:center;gap:.9rem;border:0;border-top:1px solid var(--line);border-radius:0;min-height:3.4rem;text-align:start;padding:.4rem .2rem;font-size:1.05rem}",
".steps{padding-inline-start:1.4rem;margin:.5rem 0 0}.steps li{margin-top:.5rem}",
"table{border-collapse:collapse;width:100%;font-variant-numeric:tabular-nums}th,td{text-align:end;padding:.6rem .5rem;border-top:1px solid var(--line)}th{font-size:.9rem;color:var(--mute);border-top:0;vertical-align:bottom}th:first-child,td:first-child{text-align:start}td:first-child{font-weight:600}",
".scrollx{overflow-x:auto}",
".inline{display:flex;gap:.6rem;align-items:end;flex-wrap:wrap}.inline>.f{flex:1 1 9rem}",
"@media(max-width:47.99rem){",
"  body.editing{padding-bottom:0}body.editing #nav,body.editing .daybar,body.editing .list{display:none}",
"  body.editing main{padding-top:0;padding-inline:0}body.editing .editor .card{border-radius:0;border:0;margin:0;min-height:100dvh}",
"  body:not(.editing) .editor{display:none}",
"  thead{display:block;position:absolute;width:1px;height:1px;overflow:hidden;clip-path:inset(50%)}tbody tr{display:grid;grid-template-columns:1fr 1fr;gap:.15rem .75rem;padding:.7rem 0;border-top:1px solid var(--line)}",
"  td{border:0;padding:0;text-align:start}td:first-child{grid-column:1/-1;font-size:1.05rem}td[data-l]::before{content:attr(data-l) \" \";color:var(--mute);font-size:.92rem}",
"}",
"@media(min-width:48rem){",
"  body{padding-bottom:0;display:grid;grid-template:\"side top\" auto \"side day\" auto \"side view\" 1fr/14.5rem minmax(0,1fr);min-height:100dvh}",
"  .top{grid-area:top}.daybar{grid-area:day}main{grid-area:view;width:100%;padding:1.25rem}",
"  .daybar{justify-content:flex-start}.dayname{flex:0 1 19rem}",
"  #nav{grid-area:side;position:sticky;top:0;height:100dvh;flex-direction:column;background:var(--black);border:0;padding:1rem .75rem;overflow:auto;gap:.15rem}",
"  #nav button{flex:none;flex-direction:row;justify-content:flex-start;gap:.7rem;color:#ddd8c9;font-size:1.02rem;min-height:3rem;padding:.4rem .7rem;text-align:start}",
"  #nav button[aria-current]{background:var(--acc);color:var(--accink)}#nav button[aria-current] svg{box-shadow:none;background:none}",
"  #nav svg{margin:0}#nav .wideonly{display:flex}#nav .phoneonly{display:none}.badge{position:static;margin-inline-start:auto}",
"  .phoneadd,.edhead .phoneonly{display:none}body.solo{grid-template-columns:0 minmax(0,1fr)}",
"  .toast{bottom:1.5rem}.two{columns:2;column-gap:1rem}.two>.card{break-inside:avoid}",
"  .sheet{margin:auto;border-radius:1rem}",
"}",
"@media(min-width:68rem){.plan{display:grid;grid-template-columns:minmax(0,1fr) minmax(0,1.15fr);gap:1.1rem;align-items:start}.plan .editor{order:2}}",
"@media(prefers-reduced-motion:reduce){*,*::before,*::after{animation:none!important;transition:none!important}}",
"@media(forced-colors:active){.chip[aria-pressed=true]{border-width:4px}}",
"</style></head>",
"<body class=\"solo\">",
"<a class=\"skip\" href=\"#view\" data-do=\"skip\">Skip to the page</a>",
"<header class=\"top\" id=\"top\">",
"  <div class=\"brand\"><b id=\"title\">Crew day planner</b><span id=\"company\"></span></div>",
"  <span class=\"status\" id=\"status\" role=\"status\"></span>",
"  <button type=\"button\" class=\"icon\" data-do=\"menu\" id=\"menuBtn\" aria-label=\"Menu\"></button>",
"</header>",
"<nav id=\"nav\" aria-label=\"Screens\" hidden></nav>",
"<div class=\"daybar\" id=\"daybar\" hidden></div>",
"<main id=\"view\" tabindex=\"-1\"><p class=\"wait\" id=\"wait\">Loading…</p></main>",
"<div id=\"toast\" class=\"toast\" role=\"alert\" hidden></div>",
"<dialog id=\"ask\" aria-labelledby=\"askTitle\"></dialog>",
"<dialog id=\"sheet\" class=\"sheet\" aria-labelledby=\"sheetTitle\"></dialog>",
"<script>window.QTC_KEY = \"__KEY__\";</script>",
"<script>",
"/* Crew day planner: the app.",
"   Rule for this file: use block comments only, and never write two slashes in a row outside a plain string.",
"   The build puts this file inside a Google page, which cuts off anything that looks like a line comment. */",
"'use strict';",
"",
"/* ---------- small helpers ---------- */",
"const $ = id => document.getElementById(id);",
"const esc = v => String(v ?? '').replace(/[&<>\"']/g, c => ({'&': '&amp;', '<': '&lt;', '>': '&gt;', '\"': '&quot;', \"'\": '&#39;'}[c]));",
"const num = v => Number(v) || 0;",
"const uniq = a => [...new Set(a)];",
"const clone = v => structuredClone(v);",
"const same = (a, b) => JSON.stringify(a ?? null) === JSON.stringify(b ?? null);",
"const iso = d => new Date(d - d.getTimezoneOffset() * 6e4).toISOString().slice(0, 10);",
"const today = () => iso(new Date());",
"const asDate = s => { const [y, m, d] = String(s).split('-').map(Number); return new Date(y, m - 1, d); };",
"const plus = (s, n) => { const d = asDate(s); d.setDate(d.getDate() + n); return iso(d); };",
"const daysTo = s => Math.round((asDate(s) - asDate(today())) / 864e5);",
"const newId = p => p + Date.now().toString(36) + Math.floor(Math.random() * 1296).toString(36);",
"const money = n => (Math.round(n) < 0 ? '-$' : '$') + Math.abs(Math.round(n)).toLocaleString('en-US');",
"const usd = n => '$' + num(n).toLocaleString('en-US');",
"const hrs = n => String(Math.round(num(n) * 10) / 10);",
"const clock = v => { const m = /^(\\d\\d?):(\\d\\d)/.exec(v || ''); if (!m) return v || ''; const h = +m[1]; return `${h % 12 || 12}:${m[2]} ${h < 12 ? 'AM' : 'PM'}`; };",
"const andList = a => a.length < 2 ? a.join('') : a.slice(0, -1).join(', ') + ' ' + t('and') + ' ' + a[a.length - 1];",
"const DEMO = !!window.QTC_DEMO;",
"const keep = {",
"  get(k) { try { return JSON.parse(localStorage.getItem((DEMO ? 'qtcdemo.' : 'qtc.') + k)); } catch (e) { return null; } },",
"  set(k, v) { try { const n = (DEMO ? 'qtcdemo.' : 'qtc.') + k; v === null ? localStorage.removeItem(n) : localStorage.setItem(n, JSON.stringify(v)); return true; } catch (e) { return false; } }",
"};",
"",
"/* ---------- Spanish for the screens the crew uses ---------- */",
"const ES = {",
"  'Plan': 'Plan', 'Morning prep': 'Preparación', 'Crew': 'Cuadrilla', 'Crew and crew leaders': 'Cuadrilla y líderes', 'Results': 'Resultados', 'Crew leaders': 'Líderes', 'Plant health': 'Salud de plantas', 'Fleet': 'Vehículos', 'Reports': 'Informes', 'Setup': 'Ajustes', 'More': 'Más', 'Menu': 'Menú',",
"  'and': 'y', 'Today': 'Hoy', 'Tomorrow': 'Mañana', 'Yesterday': 'Ayer', 'Go to today': 'Ir a hoy', 'Previous day': 'Día anterior', 'Next day': 'Día siguiente', 'Choose a day': 'Elegir un día',",
"  'No jobs planned for this day.': 'No hay trabajos planeados para este día.', 'Your crew': 'Tu cuadrilla', 'You are not on a crew this day.': 'No estás en una cuadrilla este día.', 'Other crews': 'Otras cuadrillas', 'No leader yet': 'Sin líder todavía',",
"  'most crew hours': 'horas máximas de la cuadrilla', 'planned': 'planeadas', 'Trucks': 'Camiones', 'Trailers and chippers': 'Remolques y trituradoras', 'Machines': 'Máquinas', 'None': 'Ninguno', 'Driver': 'Conductor', 'unassigned': 'sin asignar', 'You drive': 'Tú manejas',",
"  'h max': 'h máx.', 'Phone': 'Teléfono', 'Open in Maps': 'Abrir en Mapas', 'Not on the schedule': 'Fuera del horario', 'Your hours here': 'Tus horas aquí', 'Start': 'Empieza',",
"  'Nothing to prep. Plan jobs for this day first.': 'Nada que preparar. Primero hay que planear trabajos para este día.', 'done': 'listo', 'of': 'de', 'First job': 'Primer trabajo', 'Pull out': 'Sacar', 'Hook up': 'Enganchar', 'to': 'a', 'Load': 'Cargar', 'on': 'en', 'Also get ready': 'También preparar', 'Every crew': 'Todas las cuadrillas', 'Doing morning prep': 'Quién prepara', 'Second person (optional)': 'Segunda persona (opcional)', 'Nobody picked': 'Nadie elegido',",
"  'Saved': 'Guardado', 'Saving…': 'Guardando…', 'Loading…': 'Cargando…', 'No connection. Showing the last saved copy.': 'Sin conexión. Se muestra la última copia.', 'change waiting to save': 'cambio por guardar', 'changes waiting to save': 'cambios por guardar',",
"  'Language': 'Idioma', 'Put this on your home screen': 'Poner en la pantalla de inicio', 'Sign out on this device': 'Cerrar sesión en este aparato', 'Close': 'Cerrar', 'Not now': 'Ahora no', 'Show me how': 'Mostrar cómo', 'Open it with one tap, like any other app.': 'Ábrelo con un toque, como cualquier app.', 'Skip to the page': 'Saltar a la página'",
"};",
"let lang = keep.get('lang') || (/^es/i.test(navigator.language || '') ? 'es' : 'en');",
"const t = s => (lang === 'es' && ES[s]) || s;",
"",
"/* ---------- icons ---------- */",
"const ICON = {",
"  plan: '<rect x=\"3.5\" y=\"5\" width=\"17\" height=\"15.5\" rx=\"2\"/><path d=\"M3.5 10h17M8 3v4M16 3v4M8 14.5l2.5 2.5 5-5\"/>', prep: '<path d=\"M2.5 16V6.5h11V16M13.5 9.5h4l4 3.8V16\"/><circle cx=\"7\" cy=\"17.5\" r=\"2\"/><circle cx=\"17.5\" cy=\"17.5\" r=\"2\"/><path d=\"M9 17.5h6.500\"/>',",
"  crew: '<circle cx=\"9\" cy=\"8\" r=\"3.300\"/><path d=\"M2.800 20c.3-4 2.800-6 6.200-6s5.900 2 6.200 6M16 5a3.300 3.300 0 0 1 0 6.200M18 14.500c2 .8 3.100 2.600 3.300 5.500\"/>', results: '<circle cx=\"12\" cy=\"13\" r=\"7.500\"/><path d=\"M12 8.500V13l3 2M9.500 2.500h5\"/>',",
"  leaders: '<circle cx=\"12\" cy=\"9\" r=\"5.500\"/><path d=\"m8.500 13.500-1.500 7 5-2.700 5 2.700-1.500-7\"/>', phc: '<path d=\"M5 19C4 10 9 4 20 4c.5 10-4.500 16-13 14.500M5 20.500C7 15 10 12 14 9.500\"/>', fleet: '<path d=\"M14.500 6.500a4.500 4.500 0 0 1 5.800-1.800l-3 3 .3 2 2 .3 3-3a4.500 4.500 0 0 1-6.300 5.300L8.500 20a2.500 2.500 0 0 1-3.500-3.500l7.700-7.700a4.500 4.500 0 0 1 1.800-2.300z\" transform=\"translate(-1.300 .5)\"/>',",
"  reports: '<path d=\"M4 20.500V11M10 20.500V4M16 20.500v-7M21.500 20.500h-19\"/>', setup: '<path d=\"M4 7h9M18 7h2M4 17h2M11 17h9\"/><circle cx=\"15.500\" cy=\"7\" r=\"2.500\"/><circle cx=\"8.500\" cy=\"17\" r=\"2.500\"/>', note: '<path d=\"M5 3.500h14v12l-5 5H5zM14 20.500v-5h5M8.500 8h7M8.500 12h5\"/>',",
"  more: '<path d=\"M4 6.500h16M4 12h16M4 17.500h16\"/>', left: '<path d=\"m14.500 5-7 7 7 7\"/>', right: '<path d=\"m9.500 5 7 7-7 7\"/>', down: '<path d=\"m5 9 7 7 7-7\"/>', check: '<path d=\"m5 12.500 4.700 4.700L19.500 7\"/>', warn: '<path d=\"M12 3.500 2.500 20h19zM12 10v4.500M12 17.200v.1\"/>', plus: '<path d=\"M12 5v14M5 12h14\"/>', close: '<path d=\"m6 6 12 12M18 6 6 18\"/>',",
"  map: '<path d=\"M12 21c4.500-4.700 6.800-8 6.800-11a6.800 6.800 0 0 0-13.600 0c0 3 2.300 6.300 6.800 11z\"/><circle cx=\"12\" cy=\"10\" r=\"2.300\"/>', phone: '<path d=\"M6 3.500h3l1.500 4.500-2 1.500a12 12 0 0 0 6 6l1.500-2 4.500 1.500v3a2.500 2.500 0 0 1-2.700 2.500A16 16 0 0 1 3.500 6.200 2.500 2.500 0 0 1 6 3.500z\"/>', globe: '<circle cx=\"12\" cy=\"12\" r=\"8.500\"/><path d=\"M3.500 12h17M12 3.500c3 2.500 3 14.500 0 17M12 3.500c-3 2.500-3 14.500 0 17\"/>', home: '<rect x=\"6\" y=\"2.500\" width=\"12\" height=\"19\" rx=\"2.500\"/><path d=\"M12 8v6M9 11h6\"/>', out: '<path d=\"M10 4H5v16h5M14 8l4.500 4-4.500 4M18 12H9\"/>'",
"};",
"const icon = n => `<svg viewBox=\"0 0 24 24\" aria-hidden=\"true\">${ICON[n] || ICON.note}</svg>`;",
"",
"/* ---------- what is loaded ---------- */",
"const BLANK = {rate: 1, target: 0, people: [], trucks: [], trailers: [], machines: [], checks: [], expItems: [], roles: []};",
"let S = clone(BLANK), J = {}, C = {}, F = {}, me = null, tab = '', day = '', draft = null, before = '';",
"let linkInfo = null, period = 'month', fd = null, renaming = '', installEvent = null;",
"const STORE = {jobs: () => J, checks: () => C, fleet: () => F};",
"const may = s => !!me && me.screens.includes(s);",
"const admin = () => may('setup');",
"",
"const TYPES = ['Removal', 'Trimming', 'Stump grinding'];",
"const REASONS = ['Called in sick', 'Requested day off', 'Vacation', 'Shop / office'];",
"const TITLES = ['Job details', 'Morning prep', 'Results notes', 'Customer concerns', 'Neighbor concerns', 'Access and parking', 'Gate code', 'Hazards', 'Pets on site'];",
"const OLD_NOTES = [['noteJob', 'Job details'], ['notePrep', 'Preparation'], ['noteCustomer', 'Customer concerns'], ['noteNeighbor', 'Neighbor concerns']];",
"const TABS0 = {plan: 'Plan', prep: 'Morning prep', crew: 'Crew and crew leaders', results: 'Results', leaders: 'Crew leaders', phc: 'Plant health', fleet: 'Fleet', reports: 'Reports', setup: 'Setup'};",
"const OLD_TABS = {plan: '1. Plan', prep: '2. Morning prep', crew: '3. Crew and crew leaders', results: '4. Results', leaders: '5. Crew leaders'};",
"const PLACES0 = [['prep', 'Morning prep'], ['crew', 'Crew and crew leaders'], ['leaders', 'Crew leaders'], ['results', 'Results'], ['phc', 'Plant health care']].map(([id, name]) => ({id, name}));",
"const GEAR = ['trucks', 'trailers', 'machines'];",
"const places = s => s.places || PLACES0;",
"const placeName = id => places(S).find(p => p.id === id)?.name;",
"const gear = () => [...S.trucks.map(x => x.name), ...S.trailers.map(x => x.name), ...S.machines];",
"/* tab order and names, with any of the owner's own note places */",
"function tabList(s) {",
"  const own = places(s).filter(x => !PLACES0.some(b => b.id === x.id)), names = {...TABS0}, ids = Object.keys(TABS0);",
"  for (const x of own) { names[x.id] = x.name; ids.splice(ids.indexOf('reports'), 0, x.id); }",
"  const saved = (s.tabs || []).filter(x => x.id in names), order = saved.map(x => x.id);",
"  for (const i of ids) if (!order.includes(i)) order.splice(i !== 'setup' && order.includes('reports') ? order.indexOf('reports') : order.length, 0, i);",
"  return order.map(id => { const n = saved.find(x => x.id === id)?.name; return {id, name: own.some(x => x.id === id) || !n || n === OLD_TABS[id] ? names[id] : n}; });",
"}",
"const listNow = (s, k) => k === 'tabs' ? tabList(s) : k === 'places' ? places(s) : k === 'fields' ? s.fields || [] : k === 'types' ? s.types || TYPES : k === 'reasons' ? s.reasons || REASONS : k === 'noteTitles' ? s.noteTitles || TITLES : s[k];",
"/* the same list, stored on the copy so it can be changed */",
"const listOf = (s, k) => ['tabs', 'places', 'fields', 'types', 'reasons', 'noteTitles'].includes(k) ? (s[k] = clone(listNow(s, k))) : s[k];",
"",
"/* ---------- money and hours ---------- */",
"const expenses = j => Object.values(j.exp || {}).reduce((a, b) => a + num(b), 0);",
"const net = j => 'net' in j ? j.net : num(j.price) - expenses(j);",
"const priceOf = j => 'base' in j ? j.base : num(j.price);",
"/* the break-even rate and target on a job's date: changing them in Setup leaves earlier jobs alone */",
"const rateOn = date => (S.rates || []).filter(r => r.from <= date).pop() || {rate: S.rate, target: S.target};",
"const share = (profit, base, h) => base > 0 && h > 0 ? profit / base * 100 : null;",
"function figures(jobs, hoursOf) {",
"  let n = 0, p = 0, h = 0, cost = 0, plan = 0;",
"  for (const j of jobs) { const x = hoursOf(j); n += net(j); p += priceOf(j); h += x; cost += x * rateOn(j.date).rate; plan += num(j.hours); }",
"  const profit = n - cost;",
"  return {n, p, h, plan, profit, margin: share(profit, S.basis === 'price' ? p : n, h), after: share(profit, n, h), full: share(profit, p, h), per: h ? profit / h : 0};",
"}",
"const planned = j => num(j.hours), actual = j => num(j.actual);",
"function maxHours(j) {",
"  if ('max' in j) return j.max;",
"  const r = rateOn(j.date), room = S.basis === 'price' ? net(j) - priceOf(j) * r.target / 100 : net(j) * (1 - r.target / 100);",
"  return Math.max(0, room) / r.rate;",
"}",
"const hits = (m, target) => Math.round(m * 10) / 10 >= target;",
"const pill = (m, date = today()) => m === null ? '' : `<span class=\"pill ${hits(m, rateOn(date).target) ? 'good' : 'bad'}\">${m.toFixed(1)}%</span>`;",
"const savesDefault = x => x.saves ?? !!x.equip;",
"/* gain from one item: hours saved at the break-even rate, less what it cost */",
"const gain = (j, k, h) => (num(j.save[k]) - h) * rateOn(j.date).rate - num(j.exp[k]);",
"",
"/* ---------- crews, training and hauling ---------- */",
"const jobsOn = d => Object.entries(J).filter(([, j]) => j && j.date === d).sort((a, b) => (a[1].start || '').localeCompare(b[1].start || ''));",
"function crews(d) { const g = {}; for (const [id, j] of jobsOn(d)) (g[j.leader || ''] ??= []).push([id, j]); return Object.entries(g).sort((a, b) => (!a[0]) - (!b[0]) || a[0].localeCompare(b[0])); }",
"const roleOf = p => p.role || (p.leader ? 'Crew leader' : 'Crew member');",
"const roles = () => uniq(['Crew member', 'Crew leader', ...(S.roles || []), ...S.people.map(roleOf)]);",
"const can = (name, item) => !!S.people.find(p => p.name === name)?.can?.includes(item);",
"const trained = (members, item) => members.some(n => can(n, item));",
"const pulls = (h, i) => !!S.trucks.find(x => x.name === h)?.pulls?.includes(i);",
"const carries = (h, i) => !!S.trailers.find(x => x.name === h)?.carries?.includes(i);",
"const holds = h => S.trailers.find(x => x.name === h)?.holds || 1;",
"const outOf = item => Object.values(F).find(x => x && x.item === item && x.out && !x.done);",
"const jobName = j => j.name || 'Job ' + j.num;",
"/* every truck needs its own trained driver */",
"function undriven(j) {",
"  const seat = {};",
"  const seatIt = (x, seen) => j.members.some(n => { if (!can(n, x) || seen.has(n)) return false; seen.add(n); if (!seat[n] || seatIt(seat[n], seen)) { seat[n] = x; return true; } return false; });",
"  return j.trucks.filter(x => trained(j.members, x) && !seatIt(x, new Set()));",
"}",
"const untrained = j => [...j.trucks, ...j.trailers, ...j.machines].filter(i => !trained(j.members, i));",
"/* seat as many items as possible; earlier items keep their preferred host when they can */",
"function assign(items, hosts, fits, cap, pref = {}) {",
"  const load = {}; for (const h of hosts) load[h] = [];",
"  const put = (i, seen) => {",
"    const opts = hosts.filter(h => fits(h, i) && !seen.has(h)).sort((a, b) => (b === pref[i]) - (a === pref[i]));",
"    for (const h of opts) if (load[h].length < cap(h)) { load[h].push(i); return true; }",
"    for (const h of opts) { seen.add(h); for (let k = 0; k < load[h].length; k++) if (put(load[h][k], seen)) { load[h][k] = i; return true; } }",
"    return false;",
"  };",
"  for (const i of items) put(i, new Set());",
"  return Object.fromEntries(hosts.flatMap(h => load[h].map(i => [i, h])));",
"}",
"/* what a crew would leave behind, given everything it takes that day */",
"function stranded(j) {",
"  const out = [], tow = assign(j.trailers, j.trucks, pulls, () => 1), ride = assign(j.machines, j.trailers, carries, holds);",
"  for (const x of j.trailers) if (!tow[x]) {",
"    const ok = S.trucks.filter(h => h.pulls?.includes(x)).map(h => h.name);",
"    out.push(j.trucks.some(h => pulls(h, x)) ? `Add another truck for ${x}. Each truck pulls one trailer.` : ok.length ? `Add a truck for ${x}: ${ok.join(' or ')}.` : `No truck in Setup is set to pull ${x}.`);",
"  }",
"  for (const m of j.machines) if (!ride[m]) {",
"    const ok = S.trailers.filter(h => h.carries?.includes(m)).map(h => h.name);",
"    out.push(!ok.length ? `No trailer in Setup is set to carry ${m}.` : j.trailers.some(h => carries(h, m)) ? `${m} needs another trailer. The ones picked are full.` : `Add a trailer for ${m}: ${ok.join(' or ')}.`);",
"  }",
"  return out;",
"}",
"function warnings(j, id) {",
"  const w = [], others = jobsOn(j.date).filter(([oid]) => oid !== id).map(([, o]) => o);",
"  for (const o of others) {",
"    if (!j.leader || o.leader === j.leader) continue;",
"    for (const k of ['members', ...GEAR]) for (const n of j[k]) if ((o[k] || []).includes(n) && !(k === 'members' && j.each && o.each)) w.push(`${n} is already with ${o.leader || 'another crew'} on ${jobName(o)}.`);",
"  }",
"  if (j.each) for (const n of j.members) { const h = [j, ...others].reduce((a, o) => a + num(o.each?.[n]), 0); if (h > 8) w.push(`${n} has ${hrs(h)} hours across this day's jobs.`); }",
"  const mates = [j, ...others.filter(o => j.leader && o.leader === j.leader)];",
"  w.push(...stranded(Object.fromEntries(GEAR.map(k => [k, uniq(mates.flatMap(x => x[k] || []))]))));",
"  for (const i of untrained(j)) w.push(`Nobody on this job is trained on ${i}.`);",
"  for (const x of undriven(j)) w.push(`${x} has no driver of its own. Add another person trained to drive it.`);",
"  for (const i of GEAR.flatMap(k => j[k])) { const o = outOf(i); if (o) w.push(`${i} is out of service: ${o.what}.`); }",
"  for (const k in j.exp || {}) if (j.exp[k] === '') w.push(`${S.expItems.find(x => x.key === k)?.label || 'An expense'} has no amount, so it counts as $0.`);",
"  if (!j.leader) w.push('Pick a crew leader.');",
"  return uniq(w);",
"}",
"const missing = d => { const on = new Set(jobsOn(d).flatMap(([, j]) => [j.leader, ...(j.members || [])])); return S.people.filter(p => p.check !== false).map(p => p.name).filter(n => !on.has(n)); };",
"const driverOf = (jobs, x) => uniq(jobs.map(([, j]) => j.drivers?.[x]).filter(Boolean)).join(', ') || t('unassigned');",
"",
"/* ---------- notes ---------- */",
"const notesOf = j => j.notes?.length ? j.notes : OLD_NOTES.filter(([k]) => j[k]?.trim()).map(([k, title]) => ({title, text: j[k]}));",
"const usualTo = x => S.noteTo?.[x] || (/prep/i.test(x) ? ['prep'] : /plant health|phc/i.test(x) ? ['phc'] : /leader/i.test(x) ? ['leaders'] : /result/i.test(x) ? ['results'] : ['crew']);",
"const toOf = n => n.to?.length ? n.to : usualTo(n.title);",
"const fresh = n => !!n.es && n.esFrom === n.text;",
"function noteText(j, who) {",
"  return notesOf(j).filter(n => n.text.trim() && (!who || toOf(n).includes(who))).map(n => {",
"    const es = fresh(n) ? n.es.trim() : '', en = n.text.trim(), first = lang === 'es' && es;",
"    return `<div class=\"note\"><b>${esc(n.title)}:</b> <span lang=\"${first ? 'es' : 'en'}\">${esc(first ? es : en)}</span>${es ? `\\n<i lang=\"${first ? 'en' : 'es'}\">${esc(first ? en : es)}</i>` : ''}${who ? '' : `\\n<i>Goes to ${esc(andList(toOf(n).map(placeName).filter(Boolean)))}</i>`}</div>`;",
"  }).join('');",
"}",
"const place = j => (j.addr?.trim() ? `<div><a class=\"tel\" href=\"${'https:/' + '/www.google.com/maps/search/?api=1&query=' + encodeURIComponent(j.addr.trim())}\" target=\"_blank\" rel=\"noreferrer\">${icon('map')}<span>${esc(j.addr.trim())}</span></a></div>` : '')",
"  + (j.phone?.trim() ? `<div><a class=\"tel\" href=\"tel:${esc(j.phone.replace(/[^0-9+]/g, ''))}\">${icon('phone')}<span>${esc(j.phone.trim())}</span></a></div>` : '')",
"  + (S.fields || []).filter(x => String(j.extra?.[x.id] || '').trim()).map(x => `<div class=\"note\"><b>${esc(x.name)}:</b> ${esc(j.extra[x.id].trim())}</div>`).join('');",
"",
"/* ---------- the connection ---------- */",
"const conn = {s: '', k: ''};",
"const HOST = 'https:/' + '/script.google.com/';",
"const inGoogle = () => !!window.google?.script?.run;",
"const appUrl = () => location.origin + location.pathname.replace(/index\\.html$/, '');",
"/* reads a whole planner link, old or new, or just the code */",
"function readLink(text) {",
"  text = String(text || '').trim();",
"  const k = (text.match(/[?&#]k=([a-z0-9]+)/i) || [])[1] || (/^~?[a-z0-9]{20,}$/i.test(text) ? text.replace('~', '') : '');",
"  const s = (text.match(/[#&]s=([\\w\\-.]+(?:[/][\\w\\-.]+)*)/) || [])[1] || (text.match(/script\\.google\\.com[/](?:macros[/]s[/])?([\\w\\-.]+(?:[/][\\w\\-.]+)*)[/]exec/) || [])[1] || '';",
"  return {s, k};",
"}",
"async function call(fn, ...args) {",
"  const body = JSON.stringify({fn, key: conn.k, args});",
"  let text;",
"  if (DEMO) text = await window.QTC_DEMO(body);",
"  else if (inGoogle()) text = await new Promise((ok, no) => window.google.script.run.withSuccessHandler(ok).withFailureHandler(no).api(body));",
"  else {",
"    if (!conn.s) { const e = new Error('no address'); e.address = true; throw e; }",
"    const stop = new AbortController(), timer = setTimeout(() => stop.abort(), 45000);",
"    try {",
"      const r = await fetch(HOST + (conn.s.includes('/') ? '' : 'macros/s/') + conn.s + '/exec', {method: 'POST', body, redirect: 'follow', credentials: 'omit', signal: stop.signal});",
"      if (!r.ok) throw new Error('Google answered ' + r.status);",
"      text = await r.text();",
"    } finally { clearTimeout(timer); }",
"  }",
"  let out; try { out = JSON.parse(text); } catch (e) { throw new Error('Google sent back a page instead of data'); }",
"  if ('error' in out) { const e = new Error(out.error); e.final = out.final; throw e; }",
"  return out.ok;",
"}",
"",
"/* ---------- loading and saving ----------",
"   Every change is kept on this device first, then sent to the Google Sheet with what this screen had before it,",
"   so two people's changes can be combined. Changes made with no signal are sent when it comes back. */",
"let seen = 0, vers = {}, loaded = false, offline = false, copyFrom = '', out = {}, flushing = false, fails = 0, retry = 0, pulling = null;",
"const mark = () => conn.s + '/' + conn.k.slice(-8);",
"let cacheTimer = 0;",
"function keepCopy() { if (DEMO) return; clearTimeout(cacheTimer); cacheTimer = setTimeout(() => { if (me && loaded && !keep.set('copy', {mark: mark(), at: Date.now(), S, J, C, F, me, seen, vers})) keep.set('copy', null); }, 800); }",
"const keepOut = () => { if (!DEMO) keep.set('out', Object.keys(out).length ? {mark: mark(), out} : null); };",
"const keepDraft = () => { if (!DEMO) keep.set('draft', draft && dirty() ? {mark: mark(), draft, before} : null); };",
"",
"/* Redraws wait until the finger or mouse is up and focus has moved on. Drawing sooner would swallow the tap. */",
"let drawing = null, pressing = false, drawTimer = 0;",
"function later(fn) { if (drawing !== render) drawing = fn; clearTimeout(drawTimer); drawTimer = setTimeout(drawNow, 30); }",
"function drawNow() { if (pressing || !drawing) return; const fn = drawing; drawing = null; fn(); }",
"addEventListener('pointerdown', () => { pressing = true; }, true);",
"for (const k of ['pointerup', 'pointercancel']) addEventListener(k, () => { pressing = false; if (drawing) { clearTimeout(drawTimer); drawTimer = setTimeout(drawNow, 60); } }, true);",
"",
"function save(col, id, val) {",
"  if (!loaded) return;",
"  const path = col + '/' + id, had = col === 'setup' ? S : STORE[col]()[id] ?? null;",
"  if (col === 'setup') S = val; else if (val === null) delete STORE[col]()[id]; else STORE[col]()[id] = val;",
"  const q = out[path] ??= {col, id, before: had};",
"  q.val = val; q.rev = (q.rev || 0) + 1;",
"  keepOut(); keepCopy(); later(render); flush();",
"}",
"const setSetup = change => { const s = clone(S); change(s); save('setup', 'lists', s); };",
"async function flush() {",
"  if (flushing || !me) return;",
"  flushing = true; clearTimeout(retry); showStatus();",
"  while (Object.keys(out).length) {",
"    const path = Object.keys(out)[0], q = out[path], rev = q.rev, val = q.val;",
"    let r;",
"    try { r = await call('save', {col: q.col, id: q.id, before: q.before, val}); }",
"    catch (e) {",
"      if (e.final) { delete out[path]; keepOut(); toast(`That change was not saved. ${e.message}.`); startOver(); continue; }",
"      fails++; offline = true; retry = setTimeout(flush, Math.min(60000, 2000 * 2 ** fails)); break;",
"    }",
"    fails = 0; offline = false;",
"    if (q.rev === rev) { delete out[path]; take([r]); } else q.before = val;",
"    keepOut();",
"  }",
"  flushing = false; showStatus();",
"}",
"const startOver = () => { seen = 0; vers = {}; pull().catch(() => {}); };",
"/* take in records from the Sheet, except any this screen is still sending */",
"function take(docs) {",
"  let hit = false, lists = false;",
"  for (const {col, id, version, val} of docs) {",
"    const path = col + '/' + id;",
"    if (out[path] || (vers[path] || 0) >= version) continue;",
"    vers[path] = version;",
"    if (col === 'setup') { if (val && !same(S, {...BLANK, ...val})) { S = {...BLANK, ...val}; hit = lists = true; } continue; }",
"    const store = STORE[col]?.(); if (!store || same(store[id], val)) continue;",
"    hit = true; if (val === null) delete store[id]; else store[id] = val;",
"  }",
"  if (hit && loaded) { keepCopy(); later(() => redraw(lists)); }",
"}",
"function pull() { return pulling ??= pullNow().finally(() => { pulling = null; }); }",
"async function pullNow() {",
"  const r = await call('load', seen);",
"  offline = false; copyFrom = '';",
"  if (r.denied) { locked(true); return; }",
"  if (r.version < seen) { seen = 0; vers = {}; return pullNow(); }",
"  const changed = !same(me, r.me);",
"  if (changed && me && seen && !r.all) { seen = 0; vers = {}; linkInfo = null; me = r.me; return pullNow(); }",
"  if (r.all) { J = pick(J, 'jobs'); C = pick(C, 'checks'); F = pick(F, 'fleet'); vers = {}; }",
"  const first = !loaded; me = r.me;",
"  take(r.docs); loaded = true;",
"  if (first) { open_(); render(); } else if (r.all || changed) later(() => redraw(true));",
"  if (!r.docs.some(d => out[d.col + '/' + d.id])) seen = r.version;",
"  keepCopy(); showStatus(); flush();",
"}",
"/* on a full reload, keep only records that are still waiting to be sent */",
"const pick = (store, col) => Object.fromEntries(Object.entries(store).filter(([id]) => out[col + '/' + id]));",
"",
"/* first screen after signing in */",
"function open_() {",
"  if (!day) { day = today(); if (may('plan')) { day = plus(day, 1); if (asDate(day).getDay() === 0) day = plus(day, 1); } }",
"  const list = tabList(S).filter(x => may(x.id)), last = keep.get('tab');",
"  tab = list.some(x => x.id === last) ? last : (list[0]?.id || 'crew');",
"  const d = DEMO ? null : keep.get('draft'); if (d?.mark === mark() && may('plan')) { draft = d.draft; before = d.before; }",
"}",
"/* no link, or a link that was turned off */",
"function locked(refused) {",
"  loaded = false; me = null; S = clone(BLANK); J = {}; C = {}; F = {}; vers = {}; seen = 0; draft = null; out = {}; linkInfo = null;",
"  conn.k = ''; for (const k of ['copy', 'out', 'draft', ...(refused ? ['conn'] : [])]) keep.set(k, null);",
"  $('nav').hidden = $('daybar').hidden = true; document.body.classList.remove('editing'); document.body.classList.add('solo'); showStatus();",
"  if ($('code') && !refused) return;",
"  $('view').innerHTML = `<div class=\"card stackv\" style=\"max-width:34rem;margin-inline:auto\"><h2>${refused ? 'This link does not work anymore' : 'Open the planner with your own link'}</h2>",
"    <p>${refused ? 'It may have been replaced or turned off. Ask the office to send you a new one.' : 'Tap the link the office sent you. Or paste it here, and this device will remember it.'}</p>",
"    <p lang=\"es\" class=\"mute\">${refused ? 'Este enlace ya no funciona. Pide uno nuevo en la oficina.' : 'Toca el enlace que te mandó la oficina, o pégalo aquí.'}</p>",
"    <label class=\"f\">Your link or code<input id=\"code\" autocomplete=\"off\" autocapitalize=\"off\" spellcheck=\"false\"></label><p class=\"err\" id=\"codeErr\" role=\"alert\"></p>",
"    <button type=\"button\" class=\"main\" data-do=\"useCode\">Open the planner</button>",
"    <p class=\"mute\">Owner: open the Google Sheet and use the link on the \"Owner link\" tab.</p>${inGoogle() || DEMO ? '' : '<p><a href=\"demo.html\">Try the demo with made-up data</a></p>'}</div>`;",
"}",
"async function start() {",
"  $('menuBtn').innerHTML = icon('more');",
"  const embed = window.QTC_KEY, here = embed !== undefined ? {s: 'google', k: embed} : readLink(location.hash), kept = embed !== undefined ? null : keep.get('conn');",
"  if (DEMO) Object.assign(conn, {s: 'demo', k: 'demo'});",
"  else if (here.k && (here.s || kept?.s)) { Object.assign(conn, {s: here.s || kept.s, k: here.k}); if (embed === undefined) keep.set('conn', conn); }",
"  else if (kept?.k) Object.assign(conn, kept);",
"  /* On Apple devices the link stays in the address, because the home screen icon opens exactly that address. */",
"  if (!DEMO && embed === undefined && location.hash && !APPLE) history.replaceState(null, '', location.pathname);",
"  if (!conn.k) { locked(); return; }",
"  const c = keep.get('copy'), o = keep.get('out');",
"  if (o?.mark === mark()) out = o.out;",
"  if (c?.mark === mark() && c.me) {",
"    ({S, J, C, F, me, seen, vers} = c); F ||= {}; for (const q of Object.values(out)) if (q.col === 'setup') S = q.val; else if (q.val === null) delete STORE[q.col]()[q.id]; else STORE[q.col]()[q.id] = q.val; loaded = true; copyFrom = new Date(c.at).toLocaleString(lang === 'es' ? 'es-MX' : 'en-US', {weekday: 'short', hour: 'numeric', minute: '2-digit'}); open_(); render();",
"  } else say('Loading…');",
"  loop();",
"}",
"let looping = false;",
"async function loop() {",
"  if (looping) return; looping = true;",
"  for (;;) {",
"    if (!conn.k) { looping = false; return; }",
"    if (!document.hidden || !loaded) {",
"      try { await pull(); }",
"      catch (e) {",
"        offline = true; showStatus();",
"        if (!loaded) say(e.address ? 'This link is missing its address. Ask the office to send you the full link.' : navigator.onLine === false ? 'You are offline. This will open when you have a signal.' : 'Could not reach Google. Trying again. If this is a new setup, check that \"Who has access\" is set to Anyone.');",
"      }",
"    }",
"    if (!conn.k) { looping = false; return; }",
"    await new Promise(r => setTimeout(r, !loaded ? 5000 : me.full ? 20000 : 45000));",
"  }",
"}",
"const say = m => { $('view').innerHTML = `<p class=\"wait\" id=\"wait\">${esc(t(m))}</p>`; };",
"function showStatus() {",
"  const n = Object.keys(out).length;",
"  $('status').textContent = !me ? '' : n && offline ? `${n} ${t(n === 1 ? 'change waiting to save' : 'changes waiting to save')}` : n ? t('Saving…') : offline ? t('No connection. Showing the last saved copy.') : copyFrom ? t('Loading…') : t('Saved');",
"}",
"let toastTimer = 0;",
"function toast(m) { const e = $('toast'); e.textContent = m; e.hidden = false; clearTimeout(toastTimer); toastTimer = setTimeout(() => { e.hidden = true; }, 4500); }",
"function ask(title, text, yes, risk) {",
"  return new Promise(done => {",
"    const d = $('ask');",
"    d.innerHTML = `<h2 id=\"askTitle\">${esc(title)}</h2><p style=\"margin-top:.5rem\">${esc(text)}</p><div class=\"row\"><button type=\"button\" value=\"yes\" class=\"${risk ? 'risk' : 'main'}\">${esc(yes)}</button><button type=\"button\" value=\"\" autofocus>Cancel</button></div>`;",
"    d.onclick = e => { const b = e.target.closest('button'); if (b) d.close(b.value); };",
"    d.onclose = () => { done(d.returnValue === 'yes'); d.returnValue = ''; };",
"    d.returnValue = ''; d.showModal();",
"  });",
"}",
"",
"/* ---------- building blocks ---------- */",
"const opened = new Set();",
"const fold = (key, title, small, inner, lead = '') => `<details data-fold=\"${esc(key)}\" ${opened.has(key) ? 'open' : ''}><summary>${lead}<span><b>${title}</b>${small ? `<small>${small}</small>` : ''}</span>${icon('down')}</summary><div class=\"in\">${inner}</div></details>`;",
"const chip = (on, attrs, label) => `<button type=\"button\" class=\"chip\" aria-pressed=\"${!!on}\" ${attrs}>${on ? icon('check') : ''}<span>${esc(label)}</span></button>`;",
"const warnBox = a => a.map(w => `<div class=\"warn\">${icon('warn')}<span>${esc(w)}</span></div>`).join('');",
"const choices = (list, cur, blank) => (blank !== undefined ? `<option value=\"\">${esc(blank)}</option>` : '') + list.map(x => { const [v, l] = Array.isArray(x) ? x : [x, x]; return `<option value=\"${esc(v)}\" ${v === cur ? 'selected' : ''}>${esc(l)}</option>`; }).join('');",
"const leaderName = l => l || t('No leader yet');",
"",
"/* ---------- Plan: the list for the day ---------- */",
"function planView() {",
"  document.body.classList.toggle('editing', !!draft && !draft.idle);",
"  return `<div class=\"plan\"><section class=\"editor\" id=\"editor\" aria-label=\"Job form\">${draft ? editor() : ''}</section><section class=\"list\" id=\"list\" aria-label=\"Jobs for this day\">${planList()}</section></div>`;",
"}",
"function planList() {",
"  const jobs = jobsOn(day), f = figures(jobs.map(x => x[1]), planned);",
"  return `${installCard()}<div class=\"card stackv\"><div class=\"row between\" style=\"flex-wrap:nowrap;align-items:start\"><div><h2>${jobs.length ? jobs.length + (jobs.length === 1 ? ' job' : ' jobs') : 'No jobs yet'}</h2>${jobs.length ? `<p class=\"mute\">${hrs(f.h)} planned crew hours, ${money(f.profit)} profit</p>` : ''}</div>${f.margin === null ? '' : `<div style=\"text-align:end;flex:none\"><span class=\"num pill ${hits(f.margin, rateOn(day).target) ? 'good' : 'bad'}\">${f.margin.toFixed(1)}%</span><div class=\"mute\">day margin</div></div>`}</div>",
"    <button type=\"button\" class=\"main phoneadd\" data-do=\"newJob\" style=\"width:100%\">Add a job</button></div>",
"    ${jobs.map(([id, j]) => { const w = warnings(j, id), notes = noteText(j), m = figures([j], planned).margin, got = GEAR.flatMap(k => j[k] || []); return `<article class=\"card\"><div class=\"row between\" style=\"flex-wrap:nowrap;align-items:start\"><div><h3>${esc([j.num, j.name].filter(Boolean).join(' '))}</h3><p class=\"mute\">${esc([clock(j.start), j.type, j.leader && j.leader + \"'s crew\"].filter(Boolean).join(', '))}</p></div>${pill(m, j.date)}</div>",
"      <p style=\"margin-top:.5rem\">${hrs(j.hours)} hours planned, ${maxHours(j).toFixed(1)} max</p>${j.members?.length ? `<p class=\"mute\">${esc(j.members.map(n => n + (j.each ? ` ${hrs(j.each[n])} h` : '')).join(', '))}</p>` : ''}${got.length ? `<p class=\"mute\">${esc(got.join(', '))}</p>` : ''}${place(j)}${w.length ? `<div style=\"margin-top:.6rem\">${warnBox(w)}</div>` : ''}${notes}",
"      <div class=\"row\" style=\"margin-top:.8rem\"><button type=\"button\" data-do=\"editJob\" data-id=\"${esc(id)}\">Edit<span class=\"vh\"> ${esc(jobName(j))}</span></button></div></article>`; }).join('')}${roster()}`;",
"}",
"function roster() {",
"  const off = C[day]?.off || {}, who = missing(day), open = who.filter(n => !off[n]).length;",
"  if (!who.length) return S.people.length ? `<div class=\"card\"><h3>Crew check</h3><p style=\"margin-top:.4rem\"><span class=\"pill good\">Everyone is on the schedule</span></p></div>` : '';",
"  const all = listNow(S, 'reasons');",
"  return `<div class=\"card\"><h3>Crew check</h3><p class=\"mute\" style=\"margin-bottom:.5rem\">${open ? `${open} ${open === 1 ? 'person is' : 'people are'} not on a job and ${open === 1 ? 'has' : 'have'} no reason yet.` : 'Everyone is accounted for.'}</p>",
"    ${who.map((n, i) => { const r = off[n] || '', opts = r && !all.includes(r) ? [...all, r] : all; return `<div class=\"line inline\" style=\"align-items:center\"><b class=\"grow\">${esc(n)}</b><div class=\"grow\"><select id=\"off_${i}\" data-ch=\"off\" data-name=\"${esc(n)}\" aria-label=\"Why ${esc(n)} is not on a job\">${choices(opts, r, 'Pick a reason')}<option value=\"__other\">Type another reason</option></select><input id=\"offt_${i}\" data-ch=\"offText\" data-name=\"${esc(n)}\" placeholder=\"Type the reason\" aria-label=\"Reason for ${esc(n)}\" hidden style=\"margin-top:.4rem\"></div></div>`; }).join('')}</div>`;",
"}",
"",
"/* ---------- Plan: one job ---------- */",
"const blankJob = () => ({date: day, num: '', name: '', type: listNow(S, 'types')[0] || '', price: '', hours: '', start: S.start || '08:00', addr: '', phone: '', extra: {}, leader: '', members: [], trucks: [], trailers: [], machines: [], tow: {}, ride: {}, drivers: {}, exp: {}, save: {}, pre: {}, permitType: '', actual: '', notes: []});",
"function newDraft(j, id, idle) {",
"  draft = {...blankJob(), ...clone(j || {}), id, idle: !!idle};",
"  draft.notes = clone(notesOf(draft)); for (const [k] of OLD_NOTES) delete draft[k];",
"  before = shape(draft); esMsg = ''; formErr = ''; for (const k of [...opened]) if (k.startsWith('job:')) opened.delete(k); for (const x of document.querySelectorAll('#editor details[open]')) x.open = false;",
"}",
"const shape = d => { const {idle, moved, ...rest} = d; return JSON.stringify(rest); };",
"const dirty = () => !!draft && shape(draft) !== before;",
"let esMsg = '', translating = false, formErr = '';",
"function pair() {",
"  const d = draft, first = (list, x) => x && list.includes(x) ? [x, ...list.filter(y => y !== x)] : list;",
"  d.drivers = Object.fromEntries(Object.entries(d.drivers || {}).filter(([x, n]) => d.trucks.includes(x) && d.members.includes(n) && can(n, x)));",
"  d.tow = assign(first(d.trailers, d.moved), d.trucks, pulls, () => 1, d.tow);",
"  d.ride = assign(first(d.machines, d.moved), d.trailers, carries, holds, d.ride);",
"  if (d.each) { d.each = Object.fromEntries(d.members.map(n => [n, d.each[n] ?? ''])); d.hours = Object.values(d.each).reduce((a, b) => a + num(b), 0) || ''; }",
"}",
"function calcBar() {",
"  const d = draft, f = figures([d], planned), r = rateOn(d.date), m = f.margin, ex = expenses(d), h = f.h;",
"  const other = ex && m !== null ? (S.basis === 'price' ? `After expenses: ${f.after.toFixed(1)}%.` : `Of the full price: ${f.full.toFixed(1)}%.`) : '';",
"  return `<div class=\"row\" style=\"flex-wrap:nowrap;align-items:end\"><div>${m === null ? '<div class=\"big\">–</div>' : `<div class=\"big ${hits(m, r.target) ? 'good' : 'bad'}\">${m.toFixed(1)}%</div>`}<div>${m === null ? 'Enter price and hours' : hits(m, r.target) ? `Meets your ${r.target}% target` : `Below your ${r.target}% target`}</div></div><div class=\"right\"><b>${maxHours(d).toFixed(1)}</b>max crew hours</div></div>",
"    <div class=\"gauge\" aria-hidden=\"true\"><i class=\"${m !== null && !hits(m, r.target) ? 'low' : ''}\" style=\"width:${Math.max(0, Math.min(100, (m || 0) * 2))}%\"></i><u style=\"left:${Math.min(99, r.target * 2)}%\"></u></div>",
"    ${num(d.price) ? `<p>${ex ? `${money(num(d.price))} less ${money(ex)} expenses is ${money(f.n)}. ` : ''}${m === null ? '' : `${money(f.profit)} profit, ${money(f.n / h)} per crew hour${d.members.length ? `, about ${hrs(h / d.members.length)} h each` : ''}. ${other}`}</p>` : ''}`;",
"}",
"function saveLine(k) {",
"  const d = draft; if (!(num(d.save?.[k]) > 0)) return 'Leave blank if you are not tracking it.'; if (!(num(d.hours) > 0)) return 'Enter planned hours first.';",
"  const g = gain(d, k, num(d.hours)); return `Saves ${hrs(num(d.save[k]) - num(d.hours))} hours. <span class=\"pill ${g >= 0 ? 'good' : 'bad'}\">${g >= 0 ? 'Gain' : 'Loss'} ${money(Math.abs(g))}</span>`;",
"}",
"const field = (k, label, type, more = '') => `<label class=\"f ${type === 'money' ? 'money' : ''}\">${label}<input id=\"f_${k}\" data-in=\"field\" data-k=\"${k}\" type=\"${type === 'money' ? 'number' : type}\" value=\"${esc(draft[k])}\" ${more}></label>`;",
"function gearFold(k, title) {",
"  const d = draft, all = k === 'machines' ? S.machines : S[k].map(x => x.name), ok = all.filter(x => d[k].includes(x) || trained(d.members, x)), no = all.filter(x => !ok.includes(x));",
"  const label = x => outOf(x) ? x + ' (out of service)' : x;",
"  const maps = k === 'trailers' ? ['tow', d.trucks, pulls, 'pulled by'] : ['ride', d.trailers, carries, 'rides on'];",
"  const pairs = k === 'trucks' ? d.trucks.map((x, n) => { const taken = Object.entries(d.drivers).filter(([y]) => y !== x).map(([, p]) => p); return `<label class=\"f\">Who drives ${esc(x)}?<select id=\"drv_${n}\" data-ch=\"driver\" data-v=\"${esc(x)}\">${choices(d.members.filter(p => can(p, x) && !taken.includes(p)), d.drivers[x], 'Not picked yet')}</select></label>`; }).join('')",
"    : d[k].map(i => { const [map, hosts, fits, words] = maps, can_ = hosts.filter(h => fits(h, i)); return can_.length ? `<label class=\"f\">${esc(i)} ${words}<select data-ch=\"map\" data-map=\"${map}\" data-v=\"${esc(i)}\" id=\"m_${map}_${esc(i)}\">${choices(can_, d[map][i], d[map][i] ? undefined : 'None free')}</select></label>` : ''; }).join('');",
"  return fold('job:' + k, title, esc(d[k].join(', ')) || 'None picked', !all.length ? '<p class=\"mute\">Add some in Setup.</p>' : !d.members.length && !d[k].length ? '<p class=\"mute\">Pick the crew first. Then you will see what they are trained on.</p>'",
"    : `<div class=\"chips\">${ok.map(x => chip(d[k].includes(x), `data-do=\"pick\" data-k=\"${k}\" data-v=\"${esc(x)}\"`, label(x))).join('') || '<p class=\"mute\">Nobody picked is trained on any of these.</p>'}</div>${pairs ? `<div class=\"grid\">${pairs}</div>` : ''}${no.length ? `<div class=\"mute\"><b>Needs someone trained:</b>${no.map(x => { const w = S.people.filter(p => p.can?.includes(x)).map(p => p.name); return `<div>${esc(x)}: ${w.length ? 'add ' + esc(w.length > 4 ? w.slice(0, 4).join(', ') + ` or ${w.length - 4} more` : w.join(' or ')) : 'nobody is set up for this'}</div>`; }).join('')}</div>` : ''}`);",
"}",
"function expenseRow(x) {",
"  const d = draft, k = x.key, v = d.exp[k], tracked = k in (d.save || {}), all = x.prices || [], hit = all.findIndex(p => p.name === d.pre?.[k] && num(p.amt) === num(v)), isDef = hit < 0 && num(x.amt) > 0 && num(v) === num(x.amt);",
"  return `<div class=\"line stackv\"><div class=\"inline\">${all.length ? `<label class=\"f\">${esc(x.label)} price<select id=\"p_${k}\" data-ch=\"price\" data-k=\"${k}\">${v === '' ? '<option value=\"\" selected>Pick a price</option>' : ''}${num(x.amt) ? `<option value=\"def\" ${isDef ? 'selected' : ''}>Usual, ${usd(x.amt)}</option>` : ''}${all.map((p, n) => `<option value=\"${n}\" ${hit === n ? 'selected' : ''}>${esc(p.name)}, ${usd(p.amt)}</option>`).join('')}<option value=\"own\" ${hit < 0 && !isDef && v !== '' ? 'selected' : ''}>Type my own</option></select></label>` : ''}",
"    <label class=\"f money\">${esc(x.label)} amount<input type=\"number\" inputmode=\"decimal\" min=\"0\" id=\"a_${k}\" data-in=\"amt\" data-k=\"${k}\" value=\"${esc(v)}\"></label>${k === 'permit' ? field('permitType', 'Permit type', 'text') : ''}</div>",
"    ${x.equip || x.saves || tracked ? `<label class=\"check\"><input type=\"checkbox\" data-ch=\"saves\" data-k=\"${k}\" id=\"s_${k}\" ${tracked ? 'checked' : ''}> Saves crew hours</label>${tracked ? `<label class=\"f\">Crew hours without it<input type=\"number\" inputmode=\"decimal\" min=\"0\" step=\"0.5\" id=\"h_${k}\" data-in=\"without\" data-k=\"${k}\" value=\"${esc(d.save[k])}\"><small id=\"g_${k}\">${saveLine(k)}</small></label>` : ''}` : ''}</div>`;",
"}",
"function editor() {",
"  pair(); const d = draft, exps = S.expItems.filter(x => !x.hidden || x.key in d.exp), on = S.expItems.filter(x => x.key in d.exp), leaders = S.people.filter(p => p.leader || roleOf(p) === 'Crew leader').map(p => p.name), left = listNow(S, 'noteTitles').filter(x => !d.notes.some(n => n.title === x));",
"  return `<form class=\"card\" id=\"jobForm\" novalidate><div class=\"edhead\"><h2>${d.id ? 'Edit job' : 'Add a job'}<span class=\"mute\" id=\"forDay\" style=\"display:block;font-weight:500\">${dayWords(d.date)}</span></h2><button type=\"button\" class=\"icon phoneonly\" data-do=\"closeJob\" aria-label=\"Close\">${icon('close')}</button></div>",
"  <div class=\"calc\" id=\"calc\">${calcBar()}</div>",
"  <div class=\"grid\">${field('num', 'Job number', 'text', 'autocomplete=\"off\" required')}${field('price', 'Job price', 'money', 'inputmode=\"decimal\" min=\"0\" required')}${field('hours', 'Planned crew hours', 'number', `inputmode=\"decimal\" min=\"0\" step=\"0.5\" required ${d.each ? 'readonly aria-describedby=\"eachNote\"' : ''}`)}</div>${d.each ? '<p class=\"mute\" id=\"eachNote\" style=\"margin-top:.4rem\">Planned hours add up from the hours per person, under Crew.</p>' : ''}",
"  <div style=\"margin-top:1rem\">",
"  ${fold('job:info', 'Customer and details', esc([d.name, d.addr, d.type, clock(d.start)].filter(Boolean).join(', ')), `<div class=\"grid\">${field('name', 'Customer name', 'text', 'autocomplete=\"off\"')}${field('addr', 'Job address', 'text', 'autocomplete=\"off\"')}${field('phone', 'Customer phone', 'tel', 'autocomplete=\"off\"')}<label class=\"f\">Job type<select id=\"f_type\" data-in=\"field\" data-k=\"type\">${choices(uniq([...listNow(S, 'types'), d.type].filter(Boolean)), d.type)}</select></label>${field('date', 'Work day', 'date')}${field('start', 'Start time', 'time')}${(S.fields || []).map(x => `<label class=\"f\">${esc(x.name)}<input id=\"xf_${esc(x.id)}\" data-in=\"extra\" data-k=\"${esc(x.id)}\" autocomplete=\"off\" value=\"${esc(d.extra?.[x.id] || '')}\"></label>`).join('')}</div>`)}",
"  ${fold('job:exp', 'Expenses and fees', on.length ? esc(on.map(x => `${x.label} ${d.exp[x.key] === '' ? '(no amount)' : usd(d.exp[x.key])}`).join(', ')) : 'None', `<div class=\"chips\">${exps.map(x => chip(x.key in d.exp, `data-do=\"expense\" data-k=\"${esc(x.key)}\"`, x.label + (num(x.amt) ? ' ' + usd(x.amt) : ''))).join('')}</div>${on.map(expenseRow).join('')}${admin() ? '<p class=\"mute\">Usual prices are changed in Setup, under Expenses.</p>' : ''}`)}",
"  ${fold('job:crew', 'Crew', esc(d.members.map(n => n === d.leader ? n + ' (leader)' : n).join(', ')) || 'Nobody picked', `<h3>Crew leader</h3><div class=\"chips\">${leaders.map(n => chip(d.leader === n, `data-do=\"leader\" data-v=\"${esc(n)}\"`, n)).join('') || '<p class=\"mute\">Give someone the Crew leader role in Setup.</p>'}</div><h3>Crew members</h3><div class=\"chips\">${S.people.map(p => chip(d.members.includes(p.name), `data-do=\"pick\" data-k=\"members\" data-v=\"${esc(p.name)}\"`, p.name)).join('')}</div>",
"    ${d.members.length ? `<label class=\"check\"><input type=\"checkbox\" id=\"eachOn\" data-ch=\"each\" ${d.each ? 'checked' : ''}> Different hours for each person</label>${d.each ? `<p class=\"mute\">Use this when someone splits the day between jobs.</p><div class=\"grid\">${d.members.map((n, i) => `<label class=\"f\">${esc(n)}<input type=\"number\" inputmode=\"decimal\" min=\"0\" step=\"0.5\" id=\"each_${i}\" data-in=\"eachHours\" data-v=\"${esc(n)}\" value=\"${esc(d.each[n])}\"></label>`).join('')}</div>` : ''}` : ''}`)}",
"  ${gearFold('trucks', 'Trucks')}${gearFold('trailers', 'Trailers and chippers')}${gearFold('machines', 'Machines')}",
"  ${fold('job:notes', 'Notes', esc(d.notes.map(n => n.title).join(', ')) || 'None', `${d.notes.map((n, i) => `<div class=\"stackv ${i ? 'line' : ''}\"><div class=\"row between\"><h3 id=\"nt_${i}\">${esc(n.title)}</h3><div class=\"row\">${noTalk ? '' : `<button type=\"button\" class=\"${talk?.note === n ? 'main' : ''}\" data-do=\"speak\" data-i=\"${i}\" aria-pressed=\"${talk?.note === n}\">${talk?.note === n ? 'Stop' : 'Speak'}</button>`}<button type=\"button\" class=\"plain\" data-do=\"dropNote\" data-i=\"${i}\">Remove</button></div></div><textarea id=\"f_n${i}\" data-in=\"note\" data-i=\"${i}\" aria-labelledby=\"nt_${i}\">${esc(n.text)}</textarea>${n.es ? `<label class=\"f\">Spanish<textarea id=\"f_es${i}\" data-in=\"noteEs\" data-i=\"${i}\" lang=\"es\">${esc(n.es)}</textarea></label>` : ''}<p class=\"mute\" id=\"s_n${i}\">${esState(n)}</p><div><p class=\"f\">Who sees it</p><div class=\"chips\" style=\"margin-top:.35rem\">${places(S).map(p => chip(toOf(n).includes(p.id), `data-do=\"noteTo\" data-i=\"${i}\" data-v=\"${esc(p.id)}\"`, p.name)).join('')}</div></div></div>`).join('')}",
"    ${d.notes.length ? `<div class=\"row\"><button type=\"button\" data-do=\"translate\" ${translating ? 'disabled' : ''}>Translate to Spanish</button><span class=\"mute\" role=\"status\">${esc(esMsg)}</span></div>` : ''}${d.notes.length && noTalk ? '<p class=\"mute\">To talk instead of type, tap in a box and use the microphone on your keyboard.</p>' : ''}<label class=\"f\">Add a note<select id=\"addNote\" data-ch=\"addNote\">${choices(left, '', 'Pick a title')}<option value=\"__other\">Type a new title</option></select></label><div class=\"inline\" id=\"newNoteRow\" hidden><label class=\"f\">New title<input id=\"newNote\" autocomplete=\"off\"></label><button type=\"button\" data-do=\"newNote\">Add</button></div>`)}",
"  </div><div id=\"warns\" style=\"margin-top:1rem\" aria-live=\"polite\">${warnBox(warnings(d, d.id))}</div>",
"  <div class=\"savebar\"><p class=\"err\" id=\"formErr\" role=\"alert\">${esc(formErr)}</p><button type=\"submit\" class=\"main\">Save job</button>${d.id ? '<button type=\"button\" class=\"risk\" data-do=\"deleteJob\">Delete</button>' : ''}<button type=\"button\" class=\"plain\" data-do=\"clearJob\">${d.id ? 'Cancel' : 'Clear'}</button></div></form>`;",
"}",
"const esState = n => !n.es ? '' : fresh(n) ? '' : 'The English changed. Translate again: the Spanish stays hidden until you do.';",
"/* Talk instead of type. Some browsers and home screen apps do not allow it; then the keyboard's own microphone is the way. */",
"const Talk = window.SpeechRecognition || window.webkitSpeechRecognition;",
"let talk = null, noTalk = !Talk || inGoogle();",
"function speak(i) {",
"  const n = draft.notes[i]; if (talk) { const was = talk.note; talk.stop(); if (was === n) return; }",
"  const r = new Talk(); r.note = n; r.lang = lang === 'es' ? 'es-MX' : 'en-US'; r.continuous = true; r.interimResults = false;",
"  r.onresult = e => {",
"    let said = ''; for (let k = e.resultIndex; k < e.results.length; k++) if (e.results[k].isFinal) said += e.results[k][0].transcript;",
"    said = said.trim(); const at = draft ? draft.notes.indexOf(n) : -1; if (!said || at < 0) return;",
"    n.text = (n.text.trim() ? n.text.trimEnd() + ' ' : '') + said; if ($('f_n' + at)) { $('f_n' + at).value = n.text; $('s_n' + at).textContent = esState(n); } keepDraft();",
"  };",
"  r.onerror = e => { if (/no-speech|aborted/.test(e.error)) return; noTalk = e.error !== 'audio-capture'; toast(/not-allowed/.test(e.error) ? 'The microphone is off for this app. You can use the one on your keyboard.' : 'Speaking does not work here. Use the microphone on your keyboard.'); };",
"  r.onend = () => { if (talk === r) talk = null; r.over?.(); if (draft && $('editor')) form(); };",
"  talk = r; try { r.start(); } catch (e) { talk = null; noTalk = true; } form();",
"}",
"/* let the last words arrive before saving */",
"const hush = () => !talk ? Promise.resolve() : new Promise(ok => { talk.over = ok; talk.stop(); setTimeout(ok, 1500); });",
"/* redraw the job form without losing the reader's place */",
"function form() { keepPlace(() => { $('editor').innerHTML = editor(); }); keepDraft(); }",
"function live() {",
"  const d = draft; if (!$('calc')) return;",
"  $('calc').innerHTML = calcBar(); $('warns').innerHTML = warnBox(warnings(d, d.id)); keepDraft();",
"  for (const k in d.save || {}) if ($('g_' + k)) $('g_' + k).innerHTML = saveLine(k);",
"}",
"async function closeJob() {",
"  if (dirty() && !await ask('Leave this job?', 'What you typed has not been saved.', 'Leave without saving', true)) return;",
"  talk?.abort(); draft = null; keepDraft(); if (wide()) newDraft(null, undefined, true); render(); scrollTo(0, 0);",
"}",
"async function saveJob() {",
"  if (talk) await hush();",
"  if (!draft) return;",
"  const d = draft, bad = [['num', String(d.num).trim()], ['price', num(d.price) > 0], ['hours', num(d.hours) > 0]].filter(([, ok]) => !ok).map(([k]) => k), names = {num: 'a job number', price: 'a price', hours: 'planned hours'};",
"  for (const k of ['num', 'price', 'hours']) $('f_' + k).setAttribute('aria-invalid', bad.includes(k));",
"  if (bad.length) { $('formErr').textContent = `Enter ${andList(bad.map(k => names[k]))} to save.`; $('f_' + bad[0]).focus(); return; }",
"  if (untrained(d).length) { $('formErr').textContent = `Nobody on this job is trained on ${andList(untrained(d))}. Add someone who is, or take it off.`; return; }",
"  const {id, idle, moved, ...j} = clone(d); j.notes = j.notes.filter(n => n.text.trim()); if (!j.each) delete j.each; j.date ||= day;",
"  const key = id || newId('j'); if (id) j.actual = J[id]?.actual ?? '';",
"  draft = null; keepDraft(); if (wide()) { day = j.date; newDraft(null, undefined, true); } else day = j.date;",
"  save('jobs', key, j); toast(`Saved ${jobName(j)} for ${dayWords(j.date)}.`); scrollTo(0, 0);",
"}",
"const wide = () => matchMedia('(min-width:48rem)').matches;",
"async function translate() {",
"  const d = draft, todo = d.notes.filter(n => n.text.trim() && !fresh(n)).map(n => ({n, text: n.text}));",
"  if (!todo.length) { esMsg = d.notes.some(n => n.text.trim()) ? 'Already translated.' : 'Type a note first.'; form(); return; }",
"  translating = true; esMsg = 'Translating…'; form();",
"  try {",
"    const got = await call('toSpanish', todo.map(x => x.text));",
"    if (!Array.isArray(got) || got.length !== todo.length || got.some(x => typeof x !== 'string' || !x.trim())) throw new Error('bad answer');",
"    todo.forEach(({n, text}, i) => { n.es = got[i]; n.esFrom = text; }); esMsg = 'Translated. Save the job to keep it.';",
"  } catch (e) { esMsg = 'The translation did not work. Check your connection and try again.'; }",
"  translating = false; if (draft === d && $('editor')) form();",
"}",
"function addNote(title) {",
"  title = title.trim(); if (!title) return;",
"  const known = listNow(S, 'noteTitles').find(x => x.toLowerCase() === title.toLowerCase()); title = known || title;",
"  let i = draft.notes.findIndex(n => n.title.toLowerCase() === title.toLowerCase()); if (i < 0) i = draft.notes.push({title, text: '', to: usualTo(title)}) - 1;",
"  if (!known) setSetup(s => { listOf(s, 'noteTitles').push(title); });",
"  form(); $('f_n' + i).focus();",
"}",
"",
"/* ---------- Morning prep ---------- */",
"function prepView() {",
"  const done = C[day]?.done || {}, team = C[day]?.who || S.prepTeam || [], off = C[day]?.off || {}, names = S.people.map(p => p.name); let total = 0, got = 0;",
"  const tick = (key, text) => { total++; if (done[key]) got++; return `<label class=\"tick\"><input type=\"checkbox\" data-ch=\"tick\" data-key=\"${esc(key)}\" ${done[key] ? 'checked' : ''}><span>${text}</span></label>`; };",
"  const cards = crews(day).map(([leader, jobs]) => {",
"    const all = k => uniq(jobs.flatMap(([, j]) => j[k] || [])), tow = Object.assign({}, ...jobs.map(([, j]) => j.tow)), ride = Object.assign({}, ...jobs.map(([, j]) => j.ride)), L = leader || 'No leader yet';",
"    const body = all('trucks').map(x => `<div class=\"line\"><h3>${esc(x)}</h3><p class=\"mute\">${t('Driver')}: ${esc(driverOf(jobs, x))}</p>` + tick(`${L}|truck|${x}`, `${t('Pull out')} ${esc(x)}`) + all('trailers').filter(y => tow[y] === x).map(y => tick(`${L}|tow|${y}|${x}`, `${t('Hook up')} ${esc(y)} ${t('to')} ${esc(x)}`) + all('machines').filter(m => ride[m] === y).map(m => tick(`${L}|ride|${m}|${y}`, `${t('Load')} ${esc(m)} ${t('on')} ${esc(y)}`)).join('')).join('') + '</div>').join('');",
"    const loose = [...all('trailers').filter(x => !tow[x]), ...all('machines').filter(m => !ride[m])], short = stranded(Object.fromEntries(GEAR.map(k => [k, all(k)])));",
"    return `<article class=\"card\"><h2>${esc(crewTitle(leader))}</h2><p class=\"mute\">${t('First job')}: ${esc([clock(jobs[0][1].start), jobName(jobs[0][1])].filter(Boolean).join(', '))}</p>${place(jobs[0][1])}${short.length ? `<div style=\"margin-top:.6rem\">${warnBox(short)}</div>` : ''}${jobs.map(([, j]) => { const n = noteText(j, 'prep'); return n ? `<div class=\"line\"><b>${esc(jobName(j))}</b>${n}</div>` : ''; }).join('')}${body}${loose.length ? `<div class=\"line\"><h3>${t('Also get ready')}</h3>${loose.map(x => tick(`${L}|loose|${x}`, esc(x))).join('')}</div>` : ''}<div class=\"line\"><h3>${t('Every crew')}</h3>${S.checks.map(c => tick(`${L}|check|${c}`, esc(c))).join('')}</div></article>`;",
"  }).join('');",
"  const who = names.length ? `<div class=\"card stackv\"><div class=\"grid\">${[0, 1].map(i => `<label class=\"f\">${t(i ? 'Second person (optional)' : 'Doing morning prep')}<select id=\"who_${i}\" data-ch=\"who\" data-i=\"${i}\">${choices(uniq([...names, team[i]].filter(Boolean)), team[i], t('Nobody picked'))}</select></label>`).join('')}</div>${team.filter(n => n && off[n]).map(n => warnBox([`${n} is off this day: ${off[n]}. Pick someone else.`])).join('')}${admin() && C[day]?.who && !same(C[day].who, S.prepTeam) ? '<button type=\"button\" data-do=\"prepUsual\">Use this team every day</button>' : ''}</div>` : '';",
"  return cards ? `${who}<div class=\"card\"><div class=\"row between\"><b>${got} ${t('of')} ${total} ${t('done')}</b></div><div class=\"bar\" style=\"margin-top:.5rem\"><i style=\"width:${total ? got / total * 100 : 0}%\"></i></div></div><div class=\"two\">${cards}</div>` : `${who}<p class=\"card\">${t('Nothing to prep. Plan jobs for this day first.')}</p>`;",
"}",
"const crewTitle = l => !l ? t('No leader yet') : lang === 'es' ? 'Cuadrilla de ' + l : l + \"'s crew\";",
"",
"/* ---------- Crew ---------- */",
"function crewView() {",
"  const list = crews(day), on = ([l, jobs]) => l === me.name || jobs.some(([, j]) => (j.members || []).includes(me.name)), mine = list.filter(on), rest = list.filter(x => !on(x));",
"  const card = own => ([leader, jobs]) => {",
"    const all = k => uniq(jobs.flatMap(([, j]) => j[k] || [])), h = jobs.reduce((a, [, j]) => a + maxHours(j), 0), p = jobs.reduce((a, [, j]) => a + num(j.hours), 0), drive = all('trucks').filter(x => jobs.some(([, j]) => j.drivers?.[x] === me.name));",
"    return `<article class=\"card ${own ? 'mine' : ''}\"><div class=\"row between\" style=\"flex-wrap:nowrap;align-items:start\"><h2>${esc(crewTitle(leader))}</h2><div style=\"text-align:end\"><span class=\"num\">${h.toFixed(1)}</span><div class=\"mute\">${t('most crew hours')}${me.full || may('leaders') ? ` (${rateOn(day).target}%)` : ''}<br>${hrs(p)} ${t('planned')}</div></div></div>",
"      ${drive.length ? `<p style=\"margin-top:.5rem\"><b>${t('You drive')} ${esc(andList(drive))}</b></p>` : ''}<p style=\"margin-top:.5rem\"><b>${t('Crew')}:</b> ${esc(all('members').join(', ')) || t('None')}</p><p><b>${t('Trucks')}:</b> ${esc(all('trucks').map(x => `${x} (${driverOf(jobs, x)})`).join(', ')) || t('None')}</p><p><b>${t('Trailers and chippers')}:</b> ${esc(all('trailers').join(', ')) || t('None')}</p><p><b>${t('Machines')}:</b> ${esc(all('machines').join(', ')) || t('None')}</p>",
"      ${jobs.map(([, j]) => `<div class=\"line\"><div class=\"row between\" style=\"flex-wrap:nowrap;align-items:start\"><div><h3>${esc([clock(j.start), jobName(j)].filter(Boolean).join(', '))}</h3><p class=\"mute\">${esc([j.name && j.num, j.type].filter(Boolean).join(', '))}</p></div><span class=\"pill ${num(j.hours) <= maxHours(j) + .05 ? 'good' : 'bad'}\">${maxHours(j).toFixed(1)} ${t('h max')}</span></div>${jobs.length > 1 || j.each ? `<p>${esc((j.members || []).map(n => n + (j.each ? ` ${hrs(j.each[n])} h` : '')).join(', '))}</p>` : ''}${place(j)}${noteText(j, 'crew')}</div>`).join('')}</article>`;",
"  };",
"  if (!list.length) return `${installCard()}<p class=\"card\">${t('No jobs planned for this day.')}</p>`;",
"  const off = C[day]?.off || {}, away = missing(day), person = S.people.some(p => p.name === me.name);",
"  return `${installCard()}${mine.map(card(true)).join('')}${person && !mine.length ? `<p class=\"card\">${t('You are not on a crew this day.')}</p>` : ''}${mine.length && rest.length ? `<h2 style=\"margin:1.3rem 0 .7rem\">${t('Other crews')}</h2>` : ''}<div class=\"two\">${rest.map(card(false)).join('')}</div>${away.length ? `<div class=\"card\"><h3>${t('Not on the schedule')}</h3><p style=\"margin-top:.4rem\">${esc(away.map(n => me.full ? `${n} (${off[n] || 'no reason yet'})` : n).join(', '))}</p></div>` : ''}`;",
"}",
"/* Plant health, and any note places added in Setup */",
"function noteView(w) {",
"  const jobs = jobsOn(day).filter(([, j]) => noteText(j, w));",
"  return jobs.length ? `<div class=\"two\">${jobs.map(([, j]) => `<article class=\"card\"><h2>${esc([clock(j.start), jobName(j)].filter(Boolean).join(', '))}</h2><p class=\"mute\">${esc([j.num, j.type, j.leader].filter(Boolean).join(', '))}</p>${place(j)}${noteText(j, w)}</article>`).join('')}</div>` : `<p class=\"card\">No notes for ${esc(placeName(w) || 'this screen')} on this day.</p>`;",
"}",
"",
"/* ---------- Results and crew leaders ---------- */",
"function resultsView() {",
"  const jobs = jobsOn(day);",
"  if (!jobs.length) return '<p class=\"card\">No jobs for this day.</p>';",
"  const cards = crews(day).map(([l, js]) => { const f = js.map(x => x[1]).filter(j => actual(j) > 0); if (!f.length) return ''; const g = figures(f, actual); return `<div class=\"card\"><h3>${esc(leaderName(l))}</h3><p class=\"num\" style=\"margin:.5rem 0 .3rem\">${hrs(g.h)} of ${hrs(f.reduce((s, j) => s + maxHours(j), 0))}</p><p class=\"mute\">hours used of the most allowed, ${f.length} of ${js.length} jobs finished</p>${pill(g.margin, day)}</div>`; }).join('');",
"  return `<div class=\"card\"><h2>Actual crew hours</h2><p class=\"mute\">Enter the total hours everyone worked on each job. It saves by itself.</p>${jobs.map(([id, j]) => `<div class=\"line\"><div class=\"row between\" style=\"flex-wrap:nowrap\"><div><h3><label for=\"act_${esc(id)}\">${esc(jobName(j))}</label></h3><p class=\"mute\">${esc([j.name && j.num, j.leader].filter(Boolean).join(', '))}<br>${hrs(j.hours)} planned, ${maxHours(j).toFixed(1)} max</p>${pill(figures([j], actual).margin, j.date)}</div><input type=\"number\" inputmode=\"decimal\" min=\"0\" step=\"0.25\" id=\"act_${esc(id)}\" data-ch=\"actual\" data-id=\"${esc(id)}\" value=\"${esc(j.actual)}\" style=\"width:7rem;flex:none;font-size:1.3rem;font-weight:700;text-align:center\" placeholder=\"0\"></div>${noteText(j, 'results')}</div>`).join('')}</div>${cards ? `<div class=\"grid\">${cards}</div>` : ''}`;",
"}",
"function leadersView() {",
"  const list = crews(day).filter(([l]) => me.full || l === me.name);",
"  return list.map(([leader, jobs]) => {",
"    const js = jobs.map(x => x[1]), fin = js.filter(j => actual(j) > 0), p = figures(js, planned), a = figures(fin, actual);",
"    return `<article class=\"card\"><h2>${esc(leaderName(leader))}</h2><div class=\"row\" style=\"margin-top:.6rem;gap:1.5rem\"><div><div class=\"mute\">Planned margin</div>${pill(p.margin, day) || '–'}</div><div><div class=\"mute\">Actual, ${fin.length} of ${js.length} finished</div>${pill(a.margin, day) || '–'}</div></div>${js.map(j => `<div class=\"line\"><h3>${esc([clock(j.start), jobName(j)].filter(Boolean).join(', '))}</h3><p class=\"mute\">${esc([j.name && j.num, j.type].filter(Boolean).join(', '))}</p><p>${hrs(j.hours)} hours planned, ${maxHours(j).toFixed(1)} max${actual(j) > 0 ? `, ${hrs(j.actual)} actual` : ''}</p><div class=\"row\">Planned ${pill(figures([j], planned).margin, j.date)}${actual(j) > 0 ? ` Actual ${pill(figures([j], actual).margin, j.date)}` : ''}</div>${noteText(j, 'leaders')}</div>`).join('')}</article>`;",
"  }).join('') || `<p class=\"card\">${t('No jobs planned for this day.')}</p>`;",
"}",
"",
"/* ---------- Fleet: repairs, service and inspections ---------- */",
"const WHATS = ['Oil change', 'BIT inspection', 'Annual inspection', 'Registration', 'Brakes', 'Tires', 'Hydraulic service', 'Sharpen or replace knives', 'Repair'];",
"const EVERY = [['', 'Does not repeat'], ['1', 'Every month'], ['3', 'Every 3 months'], ['6', 'Every 6 months'], ['12', 'Every year'], ['24', 'Every 2 years']];",
"const dueSoon = () => Object.values(F).filter(x => x && !x.done && (x.out || (x.due && daysTo(x.due) < 0))).length;",
"function fleetView() {",
"  const all = Object.entries(F).filter(([, x]) => x).sort((a, b) => (a[1].due || '').localeCompare(b[1].due || '')), open = all.filter(([, x]) => !x.done), used = new Set();",
"  const grab = f => open.filter(([id, x]) => !used.has(id) && f(x) && used.add(id));",
"  const when = x => !x.due ? 'No due date' : daysTo(x.due) < 0 ? `Overdue by ${-daysTo(x.due)} ${daysTo(x.due) === -1 ? 'day' : 'days'}` : daysTo(x.due) === 0 ? 'Due today' : `Due ${dayWords(x.due, true)}`;",
"  const row = ([id, x]) => `<div class=\"line\"><div class=\"row between\"><div class=\"grow\"><h3>${esc(x.item)}</h3><p>${esc(x.what)}</p><p class=\"mute\">${x.done ? `Done ${dayWords(x.doneOn, true)}` : when(x)}${x.every ? `, ${EVERY.find(e => e[0] === String(x.every))?.[1].toLowerCase() || ''}` : ''}${x.log?.length ? `, last done ${dayWords(x.log[x.log.length - 1], true)}` : ''}</p>${x.note ? `<p class=\"mute\">${esc(x.note)}</p>` : ''}</div><div class=\"row\">${x.done ? '' : `<button type=\"button\" class=\"main\" data-do=\"fleetDone\" data-id=\"${esc(id)}\">Mark done</button><button type=\"button\" data-do=\"fleetEdit\" data-id=\"${esc(id)}\">Edit</button>`}<button type=\"button\" class=\"plain\" data-do=\"fleetDrop\" data-id=\"${esc(id)}\">Delete</button></div></div></div>`;",
"  const group = (title, list) => list.length ? `<div class=\"card\"><h2>${title}</h2>${list.map(row).join('')}</div>` : '';",
"  const groups = [group('Out of service', grab(x => x.out)), group('Overdue', grab(x => x.due && daysTo(x.due) < 0)), group('To do', grab(x => !x.due)), group('Due in the next 30 days', grab(x => daysTo(x.due) <= 30)), group('Later', grab(() => true))].join(''), done = all.filter(([, x]) => x.done).reverse().slice(0, 50), d = fd;",
"  return `${d ? `<form class=\"card stackv\" id=\"fleetForm\" novalidate><h2>${d.id ? 'Edit' : 'Add a repair or service'}</h2><div class=\"grid\"><label class=\"f\">Truck or equipment<select id=\"fl_item\" data-in=\"fleet\" data-k=\"item\">${choices(uniq([...gear(), d.item].filter(Boolean)), d.item, 'Pick one')}</select></label><label class=\"f\">What it needs<input id=\"fl_what\" data-in=\"fleet\" data-k=\"what\" list=\"whats\" autocomplete=\"off\" value=\"${esc(d.what)}\"></label><datalist id=\"whats\">${WHATS.map(w => `<option value=\"${esc(w)}\">`).join('')}</datalist><label class=\"f\">Due date<input type=\"date\" id=\"fl_due\" data-in=\"fleet\" data-k=\"due\" value=\"${esc(d.due)}\"><small>Leave blank for a repair with no date.</small></label><label class=\"f\">Repeats<select id=\"fl_every\" data-in=\"fleet\" data-k=\"every\">${choices(EVERY, String(d.every || ''))}</select></label></div><label class=\"f\">Notes<input id=\"fl_note\" data-in=\"fleet\" data-k=\"note\" autocomplete=\"off\" value=\"${esc(d.note)}\"></label><label class=\"check\"><input type=\"checkbox\" id=\"fl_out\" data-in=\"fleet\" data-k=\"out\" ${d.out ? 'checked' : ''}> Out of service until this is done</label><p class=\"err\" id=\"fleetErr\" role=\"alert\"></p><div class=\"row\"><button class=\"main\" type=\"submit\">Save</button><button type=\"button\" data-do=\"fleetCancel\">Cancel</button></div></form>` : '<button type=\"button\" class=\"main\" data-do=\"fleetNew\" style=\"width:100%;margin-bottom:.9rem\">Add a repair or service</button>'}",
"    ${groups || (d ? '' : '<p class=\"card\">Nothing on the list. Add oil changes and inspections once, and they come back when they are due.</p>')}${done.length ? `<div class=\"card\">${fold('fleet:done', 'Done', `${done.length} finished`, done.map(row).join(''))}</div>` : ''}`;",
"}",
"function fleetSave() {",
"  const {id, ...x} = fd; x.what = String(x.what || '').trim();",
"  if (!x.item || !x.what) { $('fleetErr').textContent = 'Pick the truck or equipment, and say what it needs.'; $(x.item ? 'fl_what' : 'fl_item').focus(); return; }",
"  if (x.every && !x.due) { $('fleetErr').textContent = 'Add the first due date so it can repeat.'; $('fl_due').focus(); return; }",
"  fd = null; save('fleet', id || newId('v'), x); toast('Saved.');",
"}",
"function fleetDone(id) {",
"  const x = clone(F[id]), now = today(); x.log = [...(x.log || []), now].slice(-20); x.out = false;",
"  if (num(x.every)) { const d = asDate(now), at = d.getDate(); d.setDate(1); d.setMonth(d.getMonth() + num(x.every)); d.setDate(Math.min(at, new Date(d.getFullYear(), d.getMonth() + 1, 0).getDate())); x.due = iso(d); toast(`Done. Next one is due ${dayWords(x.due, true)}.`); } else { x.done = true; x.doneOn = now; toast('Marked done.'); }",
"  save('fleet', id, x);",
"}",
"",
"/* ---------- Reports ---------- */",
"const PERIODS = {week: 'This week', lastweek: 'Last week', month: 'This month', lastmonth: 'Last month', year: 'This year', lastyear: 'Last year', all: 'All time', day: 'The day picked at the top'};",
"function range() {",
"  const n = new Date(), y = n.getFullYear(), m = n.getMonth(), mon = n.getDate() - (n.getDay() + 6) % 7, r = (a, b) => [iso(a), iso(b)];",
"  return {week: r(new Date(y, m, mon), new Date(y, m, mon + 6)), lastweek: r(new Date(y, m, mon - 7), new Date(y, m, mon - 1)), month: r(new Date(y, m, 1), new Date(y, m + 1, 0)), lastmonth: r(new Date(y, m - 1, 1), new Date(y, m, 0)), year: r(new Date(y, 0, 1), new Date(y, 11, 31)), lastyear: r(new Date(y - 1, 0, 1), new Date(y - 1, 11, 31)), all: ['0000', '9999'], day: [day, day]}[period];",
"}",
"const HEADS = ['Profit', 'Margin', 'Profit per hour', 'Hours over plan'];",
"const cells = f => [money(f.profit), pill(f.margin), money(f.per), (f.h - f.plan > 0 ? '+' : '') + hrs(f.h - f.plan)].map((c, i) => `<td data-l=\"${HEADS[i]}\">${c}</td>`).join('');",
"const table = (heads, rows) => `<table><thead><tr>${heads.map(h => `<th scope=\"col\">${h}</th>`).join('')}</tr></thead><tbody>${rows.join('')}</tbody></table>`;",
"function group(title, first, fin, keys, note = '') {",
"  const rows = keys.map(([label, test]) => { const a = fin.filter(test); return a.length ? {label, c: a.length, f: figures(a, actual)} : null; }).filter(Boolean).sort((a, b) => b.f.per - a.f.per);",
"  return rows.length ? `<div class=\"card scrollx\"><h2>${title}</h2>${note ? `<p class=\"mute\">${note}</p>` : ''}${table([first, 'Jobs', ...HEADS], rows.map(r => `<tr><td>${esc(r.label)}</td><td data-l=\"Jobs\">${r.c}</td>${cells(r.f)}</tr>`))}</div>` : '';",
"}",
"function reportsView() {",
"  const [from, to] = range(), all = Object.values(J).filter(j => j && j.date >= from && j.date <= to), fin = all.filter(j => actual(j) > 0), f = figures(fin, actual), open = all.length - fin.length, names = a => uniq(a.filter(Boolean));",
"  const saved = S.expItems.map(x => { const a = fin.filter(j => x.key in (j.exp || {}) && num(j.save?.[x.key]) > 0); return a.length ? {label: x.label, c: a.length, cost: a.reduce((s, j) => s + num(j.exp[x.key]), 0), h: a.reduce((s, j) => s + num(j.save[x.key]) - actual(j), 0), g: a.reduce((s, j) => s + gain(j, x.key, actual(j)), 0)} : null; }).filter(Boolean).sort((a, b) => b.g - a.g);",
"  const per = table(['Job', 'Date', 'Leader', ...HEADS], fin.map(j => ({j, f: figures([j], actual)})).sort((a, b) => b.f.per - a.f.per).map(({j, f}) => `<tr><td>${esc([j.num, j.name].filter(Boolean).join(' '))}</td><td data-l=\"Date\">${esc(dayWords(j.date, true))}</td><td data-l=\"Leader\">${esc(j.leader)}</td>${cells(f)}</tr>`));",
"  return `<div class=\"card stackv\"><label class=\"f\">Show<select id=\"period\" data-ch=\"period\">${choices(Object.entries(PERIODS), period)}</select></label>${fin.length ? `<div class=\"row\" style=\"gap:1rem\"><span class=\"num\">${money(f.profit)}</span>${pill(f.margin)}</div>` : ''}<p class=\"mute\">${fin.length ? `Profit after break-even, from ${fin.length} finished ${fin.length === 1 ? 'job' : 'jobs'}.` : 'No finished jobs in this period. A job counts once its actual hours are entered in Results.'}${open ? ` ${open} without actual hours ${open === 1 ? 'is' : 'are'} not counted.` : ''}</p></div>",
"    ${group('Crew leaders', 'Leader', fin, names(fin.map(j => j.leader)).map(n => [n, j => j.leader === n]))}${group('Crew members', 'Name', fin, names(fin.flatMap(j => j.members || [])).map(n => [n, j => (j.members || []).includes(n)]), 'Results of the jobs each person was on, not what they did alone.')}${group('Job types', 'Type', fin, names([...listNow(S, 'types'), ...fin.map(j => j.type)]).map(x => [x, j => j.type === x]))}",
"    ${fin.length ? `<div class=\"card scrollx\"><h2>Jobs, best to worst</h2>${per}</div>` : ''}${saved.length ? `<div class=\"card scrollx\"><h2>Crew hours saved by equipment</h2><p class=\"mute\">From jobs where \"Saves crew hours\" was on. Gain is hours saved at break-even, less the cost.</p>${table(['Equipment', 'Jobs', 'Cost', 'Hours saved', 'Gain or loss'], saved.map(r => `<tr><td>${esc(r.label)}</td><td data-l=\"Jobs\">${r.c}</td><td data-l=\"Cost\">${money(r.cost)}</td><td data-l=\"Hours saved\">${hrs(r.h)}</td><td data-l=\"Gain or loss\"><span class=\"pill ${r.g >= 0 ? 'good' : 'bad'}\">${money(r.g)}</span></td></tr>`))}</div>` : ''}`;",
"}",
"",
"/* ---------- Setup ---------- */",
"const nameOf = x => typeof x === 'string' ? x : x.name ?? x.label;",
"const EXTRA = {plan: 'Plan (sees prices)', prep: 'Morning prep', results: 'Results', phc: 'Plant health', fleet: 'Fleet', reports: 'Reports (sees prices)', setup: 'Administrator (everything)'};",
"function neighbor(s, k, i, by) { const list = listNow(s, k); for (let n = i + by; n >= 0 && n < list.length; n += by) if (!list[n].hidden) return n; return -1; }",
"/* rename, move and delete, the same on every list */",
"function tools(k, i, name, no = '') {",
"  if (renaming === k + ':' + i) return `<div class=\"inline\"><label class=\"f\">New name<input id=\"rn\" data-k=\"${k}\" data-i=\"${i}\" value=\"${esc(name)}\" autocomplete=\"off\"></label><button type=\"button\" class=\"main\" data-do=\"renameSave\" data-k=\"${k}\" data-i=\"${i}\">Save</button><button type=\"button\" data-do=\"renameCancel\">Cancel</button></div>`;",
"  return `<div class=\"row\">${no.includes('ren') ? '' : `<button type=\"button\" data-do=\"rename\" data-k=\"${k}\" data-i=\"${i}\" aria-label=\"Rename ${esc(name)}\">Rename</button>`}<button type=\"button\" class=\"icon\" data-do=\"move\" data-k=\"${k}\" data-i=\"${i}\" data-by=\"-1\" aria-label=\"Move ${esc(name)} up\" ${neighbor(S, k, i, -1) < 0 ? 'disabled' : ''}><svg viewBox=\"0 0 24 24\" aria-hidden=\"true\"><path d=\"m5 15 7-7 7 7\"/></svg></button><button type=\"button\" class=\"icon\" data-do=\"move\" data-k=\"${k}\" data-i=\"${i}\" data-by=\"1\" aria-label=\"Move ${esc(name)} down\" ${neighbor(S, k, i, 1) < 0 ? 'disabled' : ''}>${icon('down')}</button>${no.includes('rm') ? '' : `<button type=\"button\" class=\"plain risk\" data-do=\"remove\" data-k=\"${k}\" data-i=\"${i}\" aria-label=\"Delete ${esc(name)}\">Delete</button>`}</div>`;",
"}",
"const adder = (k, label, more = '') => `<div class=\"line inline\"><label class=\"f\">${label}<input id=\"new_${k}\" data-enter=\"add\" data-k=\"${k}\" autocomplete=\"off\"></label>${more}<button type=\"button\" class=\"main\" data-do=\"add\" data-k=\"${k}\">Add</button></div>`;",
"const multi = (k, i, f, all, have) => `<div class=\"chips\">${all.map(x => chip(have.includes(x), `data-do=\"multi\" data-k=\"${k}\" data-i=\"${i}\" data-f=\"${f}\" data-v=\"${esc(x)}\"`, x)).join('') || '<p class=\"mute\">Nothing to choose yet.</p>'}</div>`;",
"function personFold(p, i) {",
"  const o = p.opens || [], link = linkInfo?.links[p.id], lead = roleOf(p) === 'Crew leader', have = gear().filter(x => p.can?.includes(x));",
"  return fold('p:' + (p.id || p.name), esc(p.name), `${esc(roleOf(p))}, trained on ${have.length}${linkInfo ? link ? ', has a link' : ', no link yet' : ''}`, `",
"    <label class=\"f\">Role<select id=\"role_${i}\" data-ch=\"role\" data-i=\"${i}\">${choices(roles(), roleOf(p))}<option value=\"__other\">Type a new role</option></select><input id=\"other_${i}\" data-ch=\"roleText\" data-i=\"${i}\" placeholder=\"Type the role\" aria-label=\"New role for ${esc(p.name)}\" hidden></label>",
"    <p class=\"sub\">Their private link</p>${!linkInfo ? '<p class=\"mute\">Loading…</p>' : link ? `<input id=\"lk_${i}\" readonly value=\"${esc(link)}\" aria-label=\"Link for ${esc(p.name)}\"><div class=\"row\"><button type=\"button\" class=\"main\" data-do=\"sendLink\" data-i=\"${i}\">Send link</button><button type=\"button\" data-do=\"copyLink\" data-i=\"${i}\">Copy</button><button type=\"button\" data-do=\"link\" data-act=\"new\" data-i=\"${i}\">Replace</button><button type=\"button\" class=\"risk\" data-do=\"link\" data-act=\"off\" data-i=\"${i}\">Turn off</button></div><p class=\"mute\">Whoever has this link sees what ${esc(p.name)} sees. Replace it if a phone is lost.</p>` : p.id ? `<button type=\"button\" class=\"main\" data-do=\"link\" data-act=\"new\" data-i=\"${i}\">Make a link</button>` : '<p class=\"mute\">Saving this person…</p>'}",
"    <p class=\"sub\">What they can open</p><p class=\"mute\">Everyone gets Crew${lead ? '. Crew leaders also get their own jobs under Crew leaders' : ''}. Add anything else they need.</p><div class=\"chips\">${Object.entries({...EXTRA, ...Object.fromEntries(places(S).filter(x => !(x.id in TABS0)).map(x => [x.id, x.name]))}).map(([k, l]) => chip(o.includes(k), `data-do=\"multi\" data-k=\"people\" data-i=\"${i}\" data-f=\"opens\" data-v=\"${esc(k)}\"`, l)).join('')}</div>",
"    <p class=\"sub\">Trained on</p>${[['Trucks', S.trucks.map(x => x.name)], ['Trailers and chippers', S.trailers.map(x => x.name)], ['Machines', S.machines]].filter(g => g[1].length).map(([g, a]) => `<p class=\"mute\">${g}</p>${multi('people', i, 'can', a, p.can || [])}`).join('')}",
"    <label class=\"check\"><input type=\"checkbox\" id=\"chk_${i}\" data-ch=\"onCheck\" data-i=\"${i}\" ${p.check !== false ? 'checked' : ''}> Include in the daily crew check</label>${tools('people', i, p.name)}`);",
"}",
"function setupView() {",
"  if (!linkInfo && !setupView.asked) { setupView.asked = true; getLinks().finally(() => { setupView.asked = false; }); }",
"  const simple = (k, help, label, no = () => '') => `<p class=\"mute\">${help}</p>${listNow(S, k).map((x, i) => `<div class=\"line row between\"><b class=\"grow\">${esc(nameOf(x))}</b>${tools(k, i, nameOf(x), no(x))}</div>`).join('')}${label ? adder(k, label) : ''}`;",
"  const n = k => listNow(S, k).filter(x => !x.hidden).length, txt = (k, l, type, max, v) => `<label class=\"f\">${l}<input id=\"s_${k}\" type=\"${type}\" data-ch=\"text\" data-k=\"${k}\" ${max ? `maxlength=\"${max}\"` : ''} value=\"${esc(S[k] || v || '')}\"></label>`, rates = (S.rates || []).filter(r => r.from !== '0000');",
"  const sec = (k, title, small, inner) => fold('set:' + k, title, small, inner);",
"  return `<div class=\"card\">${sec('people', 'People and links', `${S.people.length} people`, `${linkInfo && !linkInfo.url && !DEMO ? `<div class=\"warn\">${icon('warn')}<span>Paste your Google web app address (it ends in /exec) so links can be made.</span></div><div class=\"inline\"><label class=\"f\">Google web app address<input id=\"planUrl\" autocomplete=\"off\"></label><button type=\"button\" class=\"main\" data-do=\"saveUrl\">Save</button></div>` : ''}${S.people.map(personFold).join('')}${adder('people', 'Add a person', `<label class=\"f\">Role<select id=\"newRole\" data-ch=\"newRole\">${choices(roles(), 'Crew member')}<option value=\"__other\">Type a new role</option></select><input id=\"newRoleText\" placeholder=\"Type the role\" aria-label=\"New role\" autocomplete=\"off\" hidden></label>`)}`)}",
"    ${sec('money', 'Company and numbers', `${usd(S.rate)} an hour to break even, ${S.target}% target`, `<div class=\"grid\"><label class=\"f money\">Break-even per crew hour<input type=\"number\" inputmode=\"decimal\" min=\"1\" id=\"s_rate\" data-ch=\"rate\" data-k=\"rate\" value=\"${esc(S.rate)}\"></label><label class=\"f\">Target margin (%)<input type=\"number\" inputmode=\"decimal\" min=\"0\" max=\"99\" id=\"s_target\" data-ch=\"rate\" data-k=\"target\" value=\"${esc(S.target)}\"></label></div><p class=\"mute\">A change counts for jobs from today on. Earlier jobs keep the numbers they had.</p>${rates.length ? `<div class=\"mute\">${rates.map(r => `<div>From ${dayWords(r.from, true)}: ${usd(r.rate)} and ${r.target}%</div>`).join('')}</div><button type=\"button\" class=\"plain\" data-do=\"rateAll\">Use today's numbers for every job</button>` : ''}",
"      <fieldset style=\"border:0;padding:0;margin:0\" class=\"stackv\"><legend class=\"f\">Work out margin as a share of</legend><label class=\"check\"><input type=\"radio\" name=\"basis\" data-ch=\"basis\" value=\"\" ${S.basis !== 'price' ? 'checked' : ''} style=\"width:1.5rem;min-height:1.5rem;flex:none\"><span>The price after expenses (how it works today)</span></label><label class=\"check\"><input type=\"radio\" name=\"basis\" data-ch=\"basis\" value=\"price\" ${S.basis === 'price' ? 'checked' : ''} style=\"width:1.5rem;min-height:1.5rem;flex:none\"><span>The full job price (lower on jobs with expenses, and allows fewer hours)</span></label></fieldset>",
"      <div class=\"grid\">${txt('company', 'Company name', 'text', 60)}${txt('cphone', 'Company phone', 'tel', 30)}${txt('title', 'Planner name', 'text', 60, 'Crew day planner')}${txt('start', 'Usual job start time', 'time', 0, '08:00')}${txt('color', 'Main color', 'color', 0, '#e3b130')}</div>`)}",
"    ${sec('trucks', 'Trucks', `${n('trucks')} trucks`, `<p class=\"mute\">Pick the trailers each truck can pull.</p>${S.trucks.map((x, i) => fold('t:' + x.name, esc(x.name), `Pulls ${(x.pulls || []).length}`, multi('trucks', i, 'pulls', S.trailers.map(y => y.name), x.pulls || []) + tools('trucks', i, x.name))).join('')}${adder('trucks', 'Add a truck')}`)}",
"    ${sec('trailers', 'Trailers and chippers', `${n('trailers')} trailers and chippers`, `<p class=\"mute\">Pick the machines each trailer can carry.</p>${S.trailers.map((x, i) => fold('r:' + x.name, esc(x.name), `Carries ${(x.carries || []).length}`, multi('trailers', i, 'carries', S.machines, x.carries || []) + `<label class=\"f\">Machines it holds at once<select id=\"holds_${i}\" data-ch=\"holds\" data-i=\"${i}\">${choices(['1', '2', '3', '4', '5', '6'], String(x.holds || 1))}</select></label>` + tools('trailers', i, x.name))).join('')}${adder('trailers', 'Add a trailer or chipper')}`)}",
"    ${sec('machines', 'Machines', `${n('machines')} machines`, `${S.machines.map((x, i) => `<div class=\"line\"><div class=\"row between\"><b class=\"grow\">${esc(x)}</b>${tools('machines', i, x)}</div>${S.trailers.some(y => y.carries?.includes(x)) ? '' : warnBox(['No trailer is set to carry this. Pick one under Trailers.'])}</div>`).join('')}${adder('machines', 'Add a machine')}`)}",
"    ${sec('expItems', 'Expenses', `${n('expItems')} choices with usual prices`, `<p class=\"mute\">The usual price fills in when you pick an expense on a job. You can still change it there.</p>${S.expItems.map((x, i) => x.hidden ? '' : fold('e:' + x.key, esc(x.label), num(x.amt) ? usd(x.amt) : x.prices?.length ? `${x.prices.length} preset prices` : 'No usual price', `<label class=\"f money\">Usual price<input type=\"number\" inputmode=\"decimal\" min=\"0\" id=\"amt_${i}\" data-ch=\"usual\" data-i=\"${i}\" value=\"${num(x.amt) || ''}\"></label><label class=\"check\"><input type=\"checkbox\" data-ch=\"expFlag\" data-f=\"equip\" data-i=\"${i}\" id=\"eq_${i}\" ${x.equip ? 'checked' : ''}> This is equipment</label><label class=\"check\"><input type=\"checkbox\" data-ch=\"expFlag\" data-f=\"saves\" data-i=\"${i}\" id=\"sv_${i}\" ${savesDefault(x) ? 'checked' : ''}> Usually saves crew hours</label><p class=\"sub\">Other preset prices</p>${(x.prices || []).map((p, q) => `<div class=\"inline\"><label class=\"f money\">${esc(p.name)}<input type=\"number\" inputmode=\"decimal\" min=\"0\" id=\"pa_${i}_${q}\" data-ch=\"preset\" data-i=\"${i}\" data-n=\"${q}\" value=\"${esc(num(p.amt))}\"></label><button type=\"button\" data-do=\"presetDrop\" data-i=\"${i}\" data-n=\"${q}\" aria-label=\"Remove ${esc(p.name)}\">Remove</button></div>`).join('')}<div class=\"inline\"><label class=\"f\">Name, such as a city<input id=\"pn_${i}\" autocomplete=\"off\"></label><label class=\"f money\">Price<input type=\"number\" inputmode=\"decimal\" min=\"0\" id=\"pv_${i}\"></label><button type=\"button\" data-do=\"presetAdd\" data-i=\"${i}\">Add price</button></div>${tools('expItems', i, x.label)}`)).join('')}${adder('expItems', 'Add an expense', '<label class=\"f money\">Usual price<input type=\"number\" inputmode=\"decimal\" min=\"0\" id=\"newAmt\"></label>')}`)}",
"    ${sec('checks', 'Morning checklist', `${n('checks')} checks for every crew`, simple('checks', 'Every crew gets these each morning.', 'Add a check'))}",
"    ${sec('noteTitles', 'Note titles', `${n('noteTitles')} titles`, `<p class=\"mute\">The choices when you add a note, and who usually sees each one.</p>${listNow(S, 'noteTitles').map((x, i) => fold('n:' + x, esc(x), esc(andList(usualTo(x).map(placeName).filter(Boolean))), `<div class=\"chips\">${places(S).map(p => chip(usualTo(x).includes(p.id), `data-do=\"usualTo\" data-t=\"${esc(x)}\" data-v=\"${esc(p.id)}\"`, p.name)).join('')}</div>${tools('noteTitles', i, x)}`)).join('')}${adder('noteTitles', 'Add a title')}`)}",
"    ${sec('places', 'Places a note can go', `${n('places')} places`, simple('places', 'A new place gets its own tab with the notes sent there.', 'Add a place', x => PLACES0.some(p => p.id === x.id) ? 'rm' : ''))}",
"    ${sec('fields', 'Your own job boxes', n('fields') ? `${n('fields')} boxes` : 'None yet', `<p class=\"mute\">Extra boxes on a job, such as Salesperson. The crew sees one only if you turn it on.</p>${(S.fields || []).map((x, i) => `<div class=\"line stackv\"><b>${esc(x.name)}</b><label class=\"check\"><input type=\"checkbox\" id=\"fc_${i}\" data-ch=\"fieldCrew\" data-i=\"${i}\" ${x.crew ? 'checked' : ''}> The crew can see it</label>${tools('fields', i, x.name)}</div>`).join('')}${adder('fields', 'Add a box')}`)}",
"    ${sec('types', 'Job types', `${n('types')} types`, simple('types', 'Deleting one leaves past jobs as they are.', 'Add a job type'))}",
"    ${sec('reasons', 'Reasons someone is off', `${n('reasons')} reasons`, simple('reasons', 'The choices in the daily crew check.', 'Add a reason'))}",
"    ${sec('tabs', 'Screen names and order', '', simple('tabs', 'Rename the screens or change their order. On a phone the first four show at the bottom.', '', x => x.id in TABS0 ? 'rm' : 'ren rm'))}</div>`;",
"}",
"/* change a name everywhere it is stored: setup, jobs, daily records, fleet and the open form */",
"function rename(k, i, to) {",
"  const s = clone(S), list = listOf(s, k), from = nameOf(list[i]); to = to.trim();",
"  if (!to || to === from) { renaming = ''; render(); return; }",
"  const others = (GEAR.includes(k) ? GEAR : [k]).flatMap(g => listNow(s, g).filter((x, n) => !(g === k && n === i) && !x.hidden).map(nameOf));",
"  if (others.some(x => x.toLowerCase() === to.toLowerCase())) { toast(`\"${to}\" is already used. Pick a different name.`); return; }",
"  const sw = a => (a || []).map(x => x === from ? to : x), vals = o => Object.fromEntries(Object.entries(o || {}).map(([a, b]) => [a, b === from ? to : b])), both = o => Object.fromEntries(Object.entries(o || {}).map(([a, b]) => [a === from ? to : a, b === from ? to : b])), gearK = GEAR.includes(k);",
"  if (typeof list[i] === 'string') list[i] = to; else list[i][k === 'expItems' ? 'label' : 'name'] = to;",
"  if (gearK) { for (const p of s.people) p.can = sw(p.can); for (const x of s.trucks) x.pulls = sw(x.pulls); for (const x of s.trailers) x.carries = sw(x.carries); }",
"  if (k === 'people' && s.prepTeam) s.prepTeam = sw(s.prepTeam);",
"  if (k === 'noteTitles' && s.noteTo?.[from]) { s.noteTo[to] = s.noteTo[from]; delete s.noteTo[from]; }",
"  const fix = j => {",
"    if (k === 'types' && j.type === from) j.type = to;",
"    if (k === 'people') { if (j.leader === from) j.leader = to; j.members = sw(j.members); if (j.drivers) j.drivers = vals(j.drivers); if (j.each && from in j.each) { j.each[to] = j.each[from]; delete j.each[from]; } }",
"    if (gearK) { j[k] = sw(j[k]); j.tow = both(j.tow); j.ride = both(j.ride); if (j.drivers && from in j.drivers) { j.drivers[to] = j.drivers[from]; delete j.drivers[from]; } }",
"    return j;",
"  };",
"  const changed = [];",
"  for (const [id, j] of Object.entries(J)) { const x = fix(clone(j)); if (!same(x, j)) changed.push(['jobs', id, x]); }",
"  for (const [id, c] of Object.entries(C)) {",
"    const x = clone(c);",
"    if (k === 'reasons') x.off &&= vals(x.off);",
"    if (k === 'people') { if (x.off && from in x.off) { x.off[to] = x.off[from]; delete x.off[from]; } if (x.who) x.who = sw(x.who); }",
"    if (k === 'people' || k === 'checks' || gearK) x.done = Object.fromEntries(Object.entries(x.done || {}).map(([a, v]) => [a.split('|').map((p, n) => n !== 1 && p === from ? to : p).join('|'), v]));",
"    if (!same(x, c)) changed.push(['checks', id, x]);",
"  }",
"  if (gearK) for (const [id, x] of Object.entries(F)) if (x?.item === from) changed.push(['fleet', id, {...x, item: to}]);",
"  if (draft) { fix(draft); if (!dirty()) before = shape(draft); }",
"  renaming = ''; if (opened.has('p:' + from)) opened.add('p:' + to); for (const c of ['t:', 'r:', 'n:']) if (opened.has(c + from)) opened.add(c + to);",
"  for (const c of changed) save(...c);",
"  save('setup', 'lists', s);",
"}",
"async function remove(k, i) {",
"  const name = nameOf(listNow(S, k)[i]);",
"  if (!await ask(`Delete ${name}?`, k === 'people' ? 'Their link stops working. Past jobs keep their name.' : 'Past jobs stay as they are.', 'Delete', true)) return;",
"  setSetup(s => {",
"    const list = listOf(s, k), at = list.findIndex(x => nameOf(x) === name); if (at < 0) return;",
"    if (k === 'expItems') list[at].hidden = true; else list.splice(at, 1);",
"    if (GEAR.includes(k)) { const drop = a => (a || []).filter(x => x !== name); for (const p of s.people) p.can = drop(p.can); for (const x of s.trucks) x.pulls = drop(x.pulls); for (const x of s.trailers) x.carries = drop(x.carries); if (draft) draft[k] = drop(draft[k]); }",
"    if (k === 'places') for (const x in s.noteTo || {}) s.noteTo[x] = s.noteTo[x].filter(w => list.some(p => p.id === w));",
"    if (k === 'people') { if (s.prepTeam) s.prepTeam = s.prepTeam.filter(x => x !== name); if (draft) { draft.members = draft.members.filter(x => x !== name); if (draft.leader === name) draft.leader = ''; } }",
"  });",
"}",
"function add(k) {",
"  const e = $('new_' + k), n = e.value.trim(); if (!n) { e.focus(); return; }",
"  if (listNow(S, k).some(x => !x.hidden && nameOf(x).toLowerCase() === n.toLowerCase())) { toast(`\"${n}\" is already on the list.`); return; }",
"  const typed = $('newRoleText')?.value.trim(), role = $('newRole')?.value === '__other' ? typed : $('newRole')?.value, amt = num($('newAmt')?.value);",
"  if (k === 'people' && !role) { $('newRoleText').focus(); return; }",
"  e.value = '';",
"  setSetup(s => { listOf(s, k); if (k === 'people' && !roles().includes(role)) s.roles = uniq([...(s.roles || []), role]); (s[k] ||= []).push(k === 'people' ? {name: n, role, leader: role === 'Crew leader', can: []} : k === 'expItems' ? {key: newId('x'), label: n, amt, equip: false} : k === 'places' ? {id: newId('c'), name: n} : k === 'fields' ? {id: newId('f'), name: n, crew: false} : k === 'trucks' ? {name: n, pulls: []} : k === 'trailers' ? {name: n, carries: []} : n); });",
"}",
"function setRate(k, v) {",
"  setSetup(s => {",
"    const from = today(); s.rates ||= [{from: '0000', rate: s.rate, target: s.target}]; s[k] = v;",
"    const last = s.rates[s.rates.length - 1], now = {from, rate: s.rate, target: s.target};",
"    if (last.from === from) Object.assign(last, now); else s.rates.push(now);",
"  });",
"}",
"async function getLinks(act = '', id = '') {",
"  try { linkInfo = await call('links', act, id); if (!DEMO && !inGoogle() && linkInfo.url && linkInfo.app !== appUrl() && location.protocol === 'https:') linkInfo = await call('links', 'app', appUrl()); }",
"  catch (e) { linkInfo ||= {url: '', app: '', links: {}}; toast(e.final ? e.message + '.' : 'Could not reach Google. Try again.'); }",
"  if (tab === 'setup') redraw();",
"}",
"async function copy(text, field_) {",
"  try { await navigator.clipboard.writeText(text); toast('Copied.'); return; } catch (e) {}",
"  if (field_) { field_.focus(); field_.select(); let ok = false; try { ok = document.execCommand('copy'); } catch (e) {} toast(ok ? 'Copied.' : 'Press and hold the link to copy it.'); }",
"}",
"async function sendLink(i) {",
"  const p = S.people[i], link = linkInfo.links[p.id], text = `${S.company ? S.company + ' ' : ''}crew planner for ${p.name}. Open it, then add it to your home screen. This link is only for you. / Ábrelo y agrégalo a tu pantalla de inicio. Este enlace es solo para ti.`;",
"  if (navigator.share) { try { await navigator.share({text, url: link}); return; } catch (e) { if (e.name === 'AbortError') return; } }",
"  copy(text + ' ' + link, $('lk_' + i));",
"}",
"",
"/* ---------- putting it on a home screen ---------- */",
"const UA = navigator.userAgent, IPHONE = /iPhone|iPad|iPod/.test(UA) || (/Macintosh/.test(UA) && navigator.maxTouchPoints > 1), MACSAFARI = !IPHONE && /Macintosh/.test(UA) && /Safari/.test(UA) && !/Chrome|Chromium|Edg|Firefox/.test(UA), APPLE = IPHONE || MACSAFARI;",
"const installed = () => matchMedia('(display-mode: standalone)').matches || navigator.standalone === true;",
"const installable = () => !DEMO && !inGoogle() && !installed();",
"const installCard = () => installable() && !keep.get('noInstall') ? `<div class=\"card mine\"><h3>${t('Put this on your home screen')}</h3><p class=\"mute\">${t('Open it with one tap, like any other app.')}</p><div class=\"row\" style=\"margin-top:.7rem\"><button type=\"button\" class=\"main\" data-do=\"install\">${t('Show me how')}</button><button type=\"button\" class=\"plain\" data-do=\"noInstall\">${t('Not now')}</button></div></div>` : '';",
"function installSteps() {",
"  const es = lang === 'es', a = IPHONE ? (es ? ['Abre este enlace en Safari.', 'Toca Compartir (el cuadro con una flecha hacia arriba).', 'Toca \"Agregar a inicio\", luego \"Agregar\".'] : ['Open this link in Safari.', 'Tap Share, the square with an arrow pointing up.', 'Tap Add to Home Screen. Leave \"Open as Web App\" on, then tap Add.'])",
"    : MACSAFARI ? ['In Safari, open the File menu.', 'Choose Add to Dock, then Add.'] : /Android/.test(UA) ? (es ? ['Abre el menú del navegador (tres puntos).', 'Toca \"Agregar a la pantalla principal\" o \"Instalar app\".'] : ['Open the browser menu, the three dots.', 'Tap Add to Home screen, or Install app.']) : ['Open this page in Chrome or Edge.', 'Choose the install icon at the end of the address bar, or Install in the browser menu.'];",
"  return `<ol class=\"steps\">${a.map(x => `<li>${x}</li>`).join('')}</ol>`;",
"}",
"async function install() {",
"  if (installEvent) { const e = installEvent; installEvent = null; e.prompt(); return; }",
"  openSheet(t('Put this on your home screen'), installSteps());",
"}",
"",
"/* ---------- the frame ---------- */",
"const dayWords = (d, short) => { if (!/^\\d{4}-\\d\\d-\\d\\d$/.test(d || '')) return ''; const x = asDate(d), y = x.getFullYear() !== new Date().getFullYear() ? {year: 'numeric'} : {}; return x.toLocaleDateString(lang === 'es' ? 'es-MX' : 'en-US', short ? {month: 'short', day: 'numeric', ...y} : {weekday: 'short', month: 'short', day: 'numeric', ...y}); };",
"const NODAY = ['setup', 'fleet', 'reports'];",
"function openSheet(title, body) { const d = $('sheet'); d.innerHTML = `<div class=\"row between\" style=\"margin:0 0 .5rem\"><h2 id=\"sheetTitle\">${esc(title)}</h2><button type=\"button\" class=\"icon\" data-do=\"closeSheet\" aria-label=\"${t('Close')}\">${icon('close')}</button></div>${body}`; if (!d.open) d.showModal(); }",
"function menu() {",
"  const list = tabList(S).filter(x => may(x.id));",
"  openSheet(t('Menu'), `<div class=\"list\">${list.length > 1 ? list.map(x => `<button type=\"button\" data-do=\"tab\" data-v=\"${esc(x.id)}\">${icon(x.id)}<span>${esc(t(x.name))}</span></button>`).join('') : ''}<button type=\"button\" data-do=\"lang\">${icon('globe')}<span>${lang === 'es' ? 'English' : 'Español'}</span></button>${installable() ? `<button type=\"button\" data-do=\"install\">${icon('home')}<span>${t('Put this on your home screen')}</span></button>` : ''}${me && !DEMO && !inGoogle() ? `<button type=\"button\" data-do=\"signOut\">${icon('out')}<span>${t('Sign out on this device')}</span></button>` : ''}</div>${me ? `<p class=\"mute\" style=\"margin-top:.8rem\">${esc(me.name)}${S.cphone ? `. <a href=\"tel:${esc(S.cphone.replace(/[^0-9+]/g, ''))}\">${esc(S.cphone)}</a>` : ''}</p>` : ''}`);",
"}",
"/* the owner's chosen colour, with readable text on it */",
"function paint() {",
"  const c = /^#[0-9a-f]{6}$/i.test(S.color || '') ? S.color : '', r = document.documentElement.style;",
"  if (!c) { r.removeProperty('--acc'); r.removeProperty('--accink'); return; }",
"  const lum = [1, 3, 5].map(i => parseInt(c.slice(i, i + 2), 16) / 255).map(v => v <= .04045 ? v / 12.92 : ((v + .055) / 1.055) ** 2.4), l = lum[0] * .2126 + lum[1] * .7152 + lum[2] * .0722;",
"  r.setProperty('--acc', c); r.setProperty('--accink', l > .18 ? '#161513' : '#ffffff');",
"}",
"/* redraw and put the reader back on the same button or box */",
"const spot = e => !e || e === document.body ? '' : e.id ? '#' + CSS.escape(e.id) : e.dataset?.do ? '[data-do]' + Object.entries(e.dataset).map(([k, v]) => `[data-${k.replace(/[A-Z]/g, c => '-' + c.toLowerCase())}=\"${CSS.escape(v)}\"]`).join('') : e.tagName === 'SUMMARY' ? `[data-fold=\"${CSS.escape(e.parentNode.dataset.fold || '')}\"]>summary` : '';",
"function keepPlace(draw) {",
"  for (const d of document.querySelectorAll('details[data-fold]')) d.open ? opened.add(d.dataset.fold) : opened.delete(d.dataset.fold);",
"  const e = document.activeElement, at = spot(e), sel = e && 'selectionStart' in e ? (() => { try { return [e.selectionStart, e.selectionEnd]; } catch (x) { return null; } })() : null, y = scrollY;",
"  draw();",
"  const n = at && document.querySelector(at); if (n && n !== document.activeElement) { n.focus({preventScroll: true}); if (sel && sel[0] !== null) try { n.setSelectionRange(...sel); } catch (x) {} }",
"  if (scrollY !== y) scrollTo(0, y);",
"}",
"/* a redraw that came from someone else's change waits while this person is typing */",
"let stale = false;",
"const typing = () => { const a = document.activeElement; return !!a && (a.tagName === 'TEXTAREA' || a.tagName === 'SELECT' || (a.tagName === 'INPUT' && !/checkbox|radio|date/.test(a.type))); };",
"function redraw(lists) {",
"  if (tab === 'plan' && $('list')) { frame(); if (!$('list').contains(document.activeElement) || !typing()) keepPlace(() => { $('list').innerHTML = planList(); }); else stale = true; if (draft && !typing()) form(); else if (draft) { live(); stale ||= !!lists; } return; }",
"  if (typing()) { stale = true; return; }",
"  render();",
"}",
"document.addEventListener('focusout', () => setTimeout(() => { if (stale && !typing()) { stale = false; render(); } }, 250));",
"function frame() {",
"  const list = tabList(S).filter(x => may(x.id)); if (!list.some(x => x.id === tab)) tab = list[0]?.id || 'crew';",
"  document.documentElement.lang = lang; paint();",
"  const name = S.title || 'Crew day planner'; document.title = name; $('title').textContent = name; $('company').innerHTML = [S.company ? `<span>${esc(S.company)}</span>` : '', S.cphone ? `<a href=\"tel:${esc(S.cphone.replace(/[^0-9+]/g, ''))}\">${esc(S.cphone)}</a>` : ''].join(' '); $('company').hidden = !S.company && !S.cphone; $('menuBtn').setAttribute('aria-label', t('Menu'));",
"  const few = list.length <= 5, badge = x => { const n = x.id === 'fleet' ? dueSoon() : 0; return n ? `<span class=\"badge\">${n}<span class=\"vh\"> need attention</span></span>` : ''; };",
"  $('nav').hidden = list.length < 2; document.body.classList.toggle('solo', list.length < 2);",
"  $('nav').innerHTML = list.map((x, i) => `<button type=\"button\" data-do=\"tab\" data-v=\"${esc(x.id)}\" ${x.id === tab ? 'aria-current=\"page\"' : ''} class=\"${few || i < 4 ? '' : 'wideonly'}\">${icon(x.id)}${x.name === TABS0.crew ? `<span class=\"phoneonly\">${t('Crew')}</span><span class=\"wideonly\">${esc(t(x.name))}</span>` : `<span>${esc(t(x.name))}</span>`}${badge(x)}</button>`).join('') + (few ? '' : `<button type=\"button\" data-do=\"menu\" class=\"phoneonly\" ${list.findIndex(x => x.id === tab) > 3 ? 'aria-current=\"page\"' : ''}>${icon('more')}<span>${t('More')}</span></button>`);",
"  const n = daysTo(day), rel = n === 0 ? t('Today') : n === 1 ? t('Tomorrow') : n === -1 ? t('Yesterday') : '';",
"  $('daybar').hidden = NODAY.includes(tab) && !(tab === 'reports' && period === 'day');",
"  $('daybar').innerHTML = `<button type=\"button\" class=\"icon\" data-do=\"step\" data-by=\"-1\" aria-label=\"${t('Previous day')}\">${icon('left')}</button><div class=\"dayname\"><span>${esc(dayWords(day))}</span>${rel ? `<small>${rel}</small>` : ''}<input type=\"date\" id=\"day\" data-ch=\"day\" value=\"${esc(day)}\" aria-label=\"${t('Choose a day')}\"></div><button type=\"button\" class=\"icon\" data-do=\"step\" data-by=\"1\" aria-label=\"${t('Next day')}\">${icon('right')}</button>${n ? `<button type=\"button\" data-do=\"goToday\">${t('Today')}</button>` : ''}`;",
"  showStatus();",
"}",
"function render() {",
"  if (!me) return;",
"  stale = false;",
"  keepPlace(() => {",
"    frame();",
"    if (tab === 'plan' && !draft && wide()) newDraft(null, undefined, true);",
"    if (tab !== 'plan') document.body.classList.remove('editing');",
"    const v = {plan: planView, prep: prepView, crew: crewView, results: resultsView, leaders: leadersView, phc: () => noteView('phc'), fleet: fleetView, reports: reportsView, setup: setupView}[tab] || (() => noteView(tab));",
"    $('view').innerHTML = `<h1 class=\"${NODAY.includes(tab) ? 'screen' : 'vh'}\">${esc(t(tabList(S).find(x => x.id === tab)?.name || ''))}</h1>` + v();",
"  });",
"}",
"function go(id) { talk?.abort(); tab = id; keep.set('tab', id); renaming = ''; $('sheet').open && $('sheet').close(); if (id !== 'plan' && draft && !dirty()) draft = null; if (id === 'plan' && draft && !draft.idle && !dirty()) draft = null; render(); scrollTo(0, 0); }",
"const setDay = d => { if (!d) return; day = d; if (draft && !dirty()) { if (draft.id) draft = null; else { draft.date = d; before = shape(draft); } } render(); };",
"const toggle = (list, v) => list.includes(v) ? list.filter(x => x !== v) : [...list, v];",
"const checks = change => { const x = clone(C[day] || {done: {}}); change(x); save('checks', day, x); };",
"",
"/* ---------- taps ---------- */",
"const DO = {",
"  skip: () => $('view').focus(), menu, tab: d => go(d.v), step: d => setDay(plus(day, +d.by)), goToday: () => setDay(today()), closeSheet: () => $('sheet').close(),",
"  lang() { lang = lang === 'es' ? 'en' : 'es'; keep.set('lang', lang); $('sheet').close(); if (me) render(); }, install, noInstall() { keep.set('noInstall', 1); render(); },",
"  async signOut() { $('sheet').close(); if (!await ask('Sign out on this device?', 'You will need your link to get back in.' + (Object.keys(out).length ? ' Changes still waiting to save will be lost.' : ''), 'Sign out', true)) return; keep.set('conn', null); Object.assign(conn, {s: '', k: ''}); history.replaceState(null, '', location.pathname); $('view').innerHTML = ''; locked(); },",
"  useCode() { const r = readLink($('code').value); if (!r.k) { $('codeErr').textContent = 'That does not look like a planner link or code.'; return; } if (!r.s && !conn.s && !inGoogle()) { $('codeErr').textContent = 'Paste the whole link, not just the code.'; return; } Object.assign(conn, {s: r.s || conn.s, k: r.k}); if (!inGoogle()) { keep.set('conn', conn); if (APPLE) history.replaceState(null, '', '#s=' + conn.s + '&k=' + conn.k); } say('Loading…'); loop(); },",
"  newJob() { newDraft(); render(); scrollTo(0, 0); if (!wide()) $('f_num').focus(); }, closeJob,",
"  async editJob(d) { if (dirty() && !await ask('Leave this job?', 'What you typed has not been saved.', 'Leave without saving', true)) return; newDraft(J[d.id], d.id); render(); $('editor').scrollIntoView(); },",
"  async clearJob() { if (dirty() && !await ask(draft.id ? 'Stop editing?' : 'Clear this form?', 'What you typed has not been saved.', draft.id ? 'Stop editing' : 'Clear', true)) return; const was = draft.id; newDraft(null, undefined, wide()); keepDraft(); if (was && !wide()) draft = null; render(); },",
"  async deleteJob() { const id = draft.id; if (!await ask(`Delete ${jobName(draft)}?`, 'This removes the job for everyone.', 'Delete job', true)) return; draft = null; keepDraft(); save('jobs', id, null); toast('Job deleted.'); scrollTo(0, 0); },",
"  pick(d) { draft[d.k] = toggle(draft[d.k], d.v); if (d.k === 'members' && draft.leader === d.v && !draft.members.includes(d.v)) draft.leader = ''; form(); },",
"  leader(d) { draft.leader = draft.leader === d.v ? '' : d.v; if (draft.leader && !draft.members.includes(d.v)) draft.members.push(d.v); form(); },",
"  expense(d) { const k = d.k, x = S.expItems.find(e => e.key === k), j = draft; j.save ||= {}; if (k in j.exp) { delete j.exp[k]; delete j.save[k]; delete j.pre?.[k]; } else { j.exp[k] = num(x.amt) || ''; if (savesDefault(x)) j.save[k] = ''; } form(); },",
"  noteTo(d) { const n = draft.notes[+d.i], to = toggle(toOf(n), d.v); if (to.length) n.to = to; else toast('A note has to go to at least one place.'); form(); },",
"  async dropNote(d) { if (draft.notes[+d.i].text.trim() && !await ask('Remove this note?', 'Its text will be cleared.', 'Remove', true)) return; if (talk?.note === draft.notes[+d.i]) talk.abort(); draft.notes.splice(+d.i, 1); form(); },",
"  newNote: () => addNote($('newNote').value), speak: d => speak(+d.i), translate,",
"  prepUsual: () => setSetup(s => { s.prepTeam = clone(C[day].who); }),",
"  fleetNew() { fd = {item: '', what: '', due: '', every: '', note: '', out: false}; render(); $('fl_item').focus(); }, fleetEdit(d) { fd = {...clone(F[d.id]), id: d.id}; render(); scrollTo(0, 0); }, fleetCancel() { fd = null; render(); }, fleetDone: d => fleetDone(d.id),",
"  async fleetDrop(d) { const x = F[d.id]; if (await ask(`Delete ${x.what}?`, `${x.item}. This also removes its history.`, 'Delete', true)) save('fleet', d.id, null); },",
"  rename(d) { renaming = d.k + ':' + d.i; render(); $('rn').focus(); $('rn').select(); }, renameSave: d => rename(d.k, +d.i, $('rn').value), renameCancel() { renaming = ''; render(); }, remove: d => remove(d.k, +d.i), add: d => add(d.k),",
"  move: d => setSetup(s => { const list = listOf(s, d.k), i = +d.i, n = neighbor(s, d.k, i, +d.by); if (n >= 0) [list[i], list[n]] = [list[n], list[i]]; }),",
"  multi: d => setSetup(s => { const o = s[d.k][+d.i]; o[d.f] = toggle(o[d.f] || [], d.v); }),",
"  usualTo(d) { const to = toggle(usualTo(d.t), d.v); if (!to.length) { toast('A note has to go to at least one place.'); return; } setSetup(s => { s.noteTo = {...s.noteTo, [d.t]: to}; }); },",
"  presetAdd(d) { const n = $('pn_' + d.i).value.trim(), v = $('pv_' + d.i).value; if (!n || v === '') { $((n ? 'pv_' : 'pn_') + d.i).focus(); return; } $('pn_' + d.i).value = $('pv_' + d.i).value = ''; setSetup(s => { const x = s.expItems[+d.i]; x.prices = [...(x.prices || []).filter(p => p.name !== n), {name: n, amt: num(v)}].sort((a, b) => a.name.localeCompare(b.name)); }); },",
"  presetDrop: d => setSetup(s => { s.expItems[+d.i].prices.splice(+d.n, 1); }), async rateAll() { if (await ask(\"Use today's numbers for every job?\", 'Past reports will change to match.', 'Use for every job')) setSetup(s => { delete s.rates; }); },",
"  saveUrl: () => getLinks('url', $('planUrl').value.trim()), copyLink: d => copy(linkInfo.links[S.people[+d.i].id], $('lk_' + d.i)), sendLink: d => sendLink(+d.i),",
"  async link(d) { const p = S.people[+d.i], has = linkInfo.links[p.id]; if (has && !await ask(d.act === 'off' ? `Turn off ${p.name}'s link?` : `Replace ${p.name}'s link?`, d.act === 'off' ? 'They will not be able to open the planner.' : 'The old link stops working. Send them the new one.', d.act === 'off' ? 'Turn off' : 'Replace', true)) return; getLinks(d.act, p.id); }",
"};",
"/* ---------- typing: kept as you go ---------- */",
"const IN = {",
"  field(e, d) { draft[d.k] = e.value; if (d.k === 'date') $('forDay').textContent = dayWords(e.value); live(); }, extra(e, d) { draft.extra = {...draft.extra, [d.k]: e.value}; keepDraft(); },",
"  amt(e, d) { draft.exp[d.k] = e.value === '' ? '' : num(e.value); const l = $('p_' + d.k); if (l) { delete draft.pre?.[d.k]; l.value = 'own'; } live(); }, without(e, d) { draft.save[d.k] = e.value; live(); },",
"  eachHours(e, d) { draft.each[d.v] = e.value; pair(); $('f_hours').value = draft.hours; live(); }, note(e, d) { const n = draft.notes[+d.i]; n.text = e.value; $('s_n' + d.i).textContent = esState(n); keepDraft(); }, noteEs(e, d) { draft.notes[+d.i].es = e.value; keepDraft(); },",
"  fleet(e, d) { fd[d.k] = e.type === 'checkbox' ? e.checked : e.value; }",
"};",
"/* ---------- choices: saved when made ---------- */",
"const CH = {",
"  day: e => setDay(e.value), period(e) { period = e.value; render(); },",
"  off(e, d) { if (e.value === '__other') { const o = e.nextElementSibling; o.hidden = false; o.focus(); return; } checks(x => { x.off = {...x.off}; if (e.value) x.off[d.name] = e.value; else delete x.off[d.name]; }); }, offText(e, d) { const v = e.value.trim(); if (v) checks(x => { x.off = {...x.off, [d.name]: v}; }); },",
"  driver(e, d) { draft.drivers = {...draft.drivers, [d.v]: e.value}; if (!e.value) delete draft.drivers[d.v]; form(); }, map(e, d) { if (e.value) { draft[d.map][d.v] = e.value; draft.moved = d.v; } form(); },",
"  price(e, d) { const k = d.k, x = S.expItems.find(y => y.key === k), p = x.prices?.[+e.value]; draft.pre = {...draft.pre}; delete draft.pre[k]; if (e.value === 'own') { draft.exp[k] = ''; form(); $('a_' + k).focus(); return; } if (p) { draft.exp[k] = num(p.amt); draft.pre[k] = p.name; } else if (e.value === 'def') draft.exp[k] = num(x.amt); form(); },",
"  saves(e, d) { draft.save ||= {}; if (e.checked) draft.save[d.k] = ''; else delete draft.save[d.k]; form(); }, each(e) { if (e.checked) { const n = draft.members.length, h = num(draft.hours); draft.each = Object.fromEntries(draft.members.map(m => [m, h ? Math.round(h / n * 4) / 4 : 8])); } else delete draft.each; form(); },",
"  addNote(e) { if (e.value === '__other') { $('newNoteRow').hidden = false; $('newNote').focus(); } else addNote(e.value); },",
"  who(e, d) { checks(x => { const w = [...(x.who || S.prepTeam || [])]; w[0] ||= ''; w[1] ||= ''; w[+d.i] = e.value; x.who = w; }); }, tick(e, d) { checks(x => { x.done = {...x.done, [d.key]: e.checked}; }); }, actual(e, d) { save('jobs', d.id, {...J[d.id], actual: e.value}); },",
"  role(e, d) { if (e.value === '__other') { const o = $('other_' + d.i); o.hidden = false; o.focus(); return; } setSetup(s => { const p = s.people[+d.i]; p.role = e.value; p.leader = e.value === 'Crew leader'; }); }, newRole(e) { const o = $('newRoleText'); o.hidden = e.value !== '__other'; if (!o.hidden) o.focus(); }, roleText(e, d) { const r = e.value.trim(); if (r) setSetup(s => { const p = s.people[+d.i]; p.role = r; p.leader = r === 'Crew leader'; s.roles = uniq([...(s.roles || []), r]); }); },",
"  onCheck: (e, d) => setSetup(s => { s.people[+d.i].check = e.checked; }), text(e, d) { const v = e.value.trim(); if (d.k === 'start' && !v) return; setSetup(s => { s[d.k] = v; }); }, rate(e, d) { const v = num(e.value); if (d.k === 'rate' ? v > 0 : v >= 0 && v < 100) setRate(d.k, v); else { e.value = S[d.k]; toast(d.k === 'rate' ? 'Break-even has to be more than $0.' : 'The target has to be between 0 and 99.'); } }, basis: e => setSetup(s => { s.basis = e.value; }),",
"  holds: (e, d) => setSetup(s => { s.trailers[+d.i].holds = num(e.value); }), usual: (e, d) => setSetup(s => { s.expItems[+d.i].amt = num(e.value); }), expFlag: (e, d) => setSetup(s => { const x = s.expItems[+d.i]; if (d.f === 'equip') x.saves ??= e.checked; x[d.f] = e.checked; }), preset: (e, d) => setSetup(s => { s.expItems[+d.i].prices[+d.n].amt = num(e.value); }), fieldCrew: (e, d) => setSetup(s => { s.fields[+d.i].crew = e.checked; })",
"};",
"document.addEventListener('click', e => { const b = e.target.closest('[data-do]'); if (!b || b.disabled) return; if (b.tagName === 'A') e.preventDefault(); DO[b.dataset.do]?.(b.dataset, b); });",
"document.addEventListener('input', e => { const f = IN[e.target.dataset?.in]; if (f && (draft || fd)) f(e.target, e.target.dataset); });",
"document.addEventListener('change', e => { const f = CH[e.target.dataset?.ch]; if (f) f(e.target, e.target.dataset); });",
"document.addEventListener('submit', e => { e.preventDefault(); if (e.target.id === 'jobForm') saveJob(); if (e.target.id === 'fleetForm') fleetSave(); });",
"document.addEventListener('keydown', e => {",
"  if (e.key !== 'Enter' || e.isComposing) return; const x = e.target;",
"  if (x.id === 'rn') { e.preventDefault(); rename(x.dataset.k, +x.dataset.i, x.value); } else if (x.id === 'newNote') { e.preventDefault(); addNote(x.value); } else if (x.id === 'code') DO.useCode(); else if (x.dataset?.enter) add(x.dataset.k);",
"});",
"document.addEventListener('toggle', e => { const k = e.target.dataset?.fold; if (k !== undefined) e.target.open ? opened.add(k) : opened.delete(k); }, true);",
"document.addEventListener('visibilitychange', () => { if (!document.hidden && loaded) { pull().catch(() => { offline = true; showStatus(); }); flush(); } });",
"addEventListener('online', () => { if (loaded) { fails = 0; pull().catch(() => {}); flush(); } });",
"addEventListener('offline', () => { offline = true; showStatus(); });",
"addEventListener('beforeunload', e => { if (Object.keys(out).length && (DEMO || inGoogle())) e.preventDefault(); });",
"addEventListener('beforeinstallprompt', e => { e.preventDefault(); installEvent = e; });",
"addEventListener('hashchange', () => { const r = readLink(location.hash); if (r.k && r.k !== conn.k) location.reload(); });",
"/* On Apple devices the icon opens the page's own address, so no manifest there: it would open without the person's link. */",
"if (!DEMO && window.QTC_KEY === undefined) {",
"  if (!APPLE) document.head.append(Object.assign(document.createElement('link'), {rel: 'manifest', href: 'manifest.webmanifest'}));",
"  if ('serviceWorker' in navigator && (location.protocol === 'https:' || location.hostname === 'localhost')) navigator.serviceWorker.register('sw.js').catch(() => {});",
"}",
"start();",
"</script></body></html>"
];
