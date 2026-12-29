/* Made by tools/build.mjs. Sample data only. */
/* A small stand-in for Google's services, so the real server script can run in a browser (the demo) or in Node (the tests).
   It behaves like a Sheet for the few calls the script uses. It never talks to Google. */
function standIn() {
  const props = {}, sheets = {};
  const cell = x => {
    if (typeof x !== 'string') return x === undefined || x === null ? '' : x;
    if (x.length > 50000) throw new Error('Your input contains more than the maximum of 50000 characters in a single cell.');
    if (x[0] === "'") return x.slice(1);
    if (/^-?\d+(\.\d+)?$/.test(x)) return Number(x);
    return x;
  };
  const sheet = () => {
    const d = []; let wide = 26;
    return {
      d, appendRow(r) { d.push(r.map(cell)); }, setFrozenRows() {}, getLastRow: () => d.length,
      getLastColumn: () => Math.max(0, ...d.map(r => { let k = r.length; while (k && r[k - 1] === '') k--; return k; })),
      getMaxColumns: () => wide, insertColumnsAfter(a, n) { wide += n; },
      getRange(r, c, n = 1, m = 1) {
        return {
          getValues: () => Array.from({length: n}, (_, i) => Array.from({length: m}, (_, j) => (d[r - 1 + i] || [])[c - 1 + j] ?? '')),
          setValues(v) { if (v.length !== n || v.some(x => x.length !== m)) throw new Error('The number of columns in the data does not match'); v.forEach((row, i) => row.forEach((x, j) => { (d[r - 1 + i] ??= [])[c - 1 + j] = cell(x); })); }
        };
      }
    };
  };
  const book = {getSheetByName: n => sheets[n] || null, insertSheet: n => (sheets[n] = sheet())};
  const store = {getProperty: k => props[k] ?? null, setProperty(k, v) { props[k] = String(v); }, deleteProperty(k) { delete props[k]; }, getProperties: () => ({...props})};
  let n = 0;
  return {
    props, sheets,
    SpreadsheetApp: {getActiveSpreadsheet: () => book, flush() {}}, PropertiesService: {getScriptProperties: () => store},
    LockService: {getScriptLock: () => ({waitLock() {}, releaseLock() {}})}, Utilities: {getUuid: () => (globalThis.crypto?.randomUUID ? crypto.randomUUID() : 'xxxxxxxx-xxxx-4xxx-8xxx-xxxxxxxxxxxx'.replace(/x/g, () => (Math.random() * 16 | 0).toString(16)))},
    ScriptApp: {getService: () => ({getUrl: () => 'https://script.google.com/macros/s/SAMPLE' + (n ? n : '') + '/exec'})},
    LanguageApp: {translate: x => '[español] ' + x},
    HtmlService: {createHtmlOutput: html => ({html, setTitle() { return this; }, addMetaTag() { return this; }})},
    ContentService: {MimeType: {JSON: 'json'}, createTextOutput: text => ({text, setMimeType() { return this; }})}
  };
}
if (typeof module !== 'undefined') module.exports = {standIn};

/* Made-up company, people and jobs for the demo. */
const DEMO_SEED = (() => {
  const trucks = [['Chip truck 1', ['Chipper A', 'Chipper B', 'Tilt trailer']], ['Chip truck 2', ['Chipper A', 'Chipper B', 'Tilt trailer']], ['Bucket truck', ['Chipper A', 'Chipper B', 'Flatbed trailer']], ['Crane truck', []], ['Pickup', ['Flatbed trailer', 'Tilt trailer']]].map(([name, pulls]) => ({name, pulls}));
  const trailers = [['Chipper A', []], ['Chipper B', []], ['Tilt trailer', ['Mini skid steer', 'Stump grinder']], ['Flatbed trailer', ['Stump grinder']]].map(([name, carries]) => ({name, carries}));
  const all = [...trucks, ...trailers].map(x => x.name).concat('Mini skid steer', 'Stump grinder'), no = (...a) => all.filter(x => !a.includes(x));
  const who = [['Marco', 'Crew leader', no('Crane truck')], ['Dana', 'Crew leader', no('Crane truck', 'Bucket truck')], ['Luis', 'Crew member', all], ['Pete', 'Crew member', no('Crane truck')], ['Andre', 'Crew member', ['Pickup', 'Flatbed trailer', 'Stump grinder', 'Mini skid steer']], ['Rosa', 'Crew member', ['Mini skid steer']], ['Tomas', 'Crew member', no('Crane truck', 'Bucket truck')], ['Gil', 'Mechanic', all]];
  return {title: 'Crew day planner', company: 'Sample Tree Company', cphone: '555-0100', rate: 125, target: 20, roles: ['Mechanic'], prepTeam: ['Gil'],
    people: who.map(([name, role, can]) => ({name, role, leader: role === 'Crew leader', can, ...(name === 'Gil' ? {opens: ['prep', 'fleet'], check: false} : {})})), trucks, trailers, machines: ['Mini skid steer', 'Stump grinder'],
    checks: ['Fuel trucks and machines', 'Saws, fuel and bar oil', 'Climbing gear and PPE', 'Cones and signs'],
    expItems: [{key: 'dump', label: 'Dump fees', amt: 0, equip: false, prices: [{name: 'Chip truck load', amt: 170}, {name: 'Grapple load', amt: 725}]}, {key: 'permit', label: 'Permit', amt: 0, equip: false}, {key: 'crane', label: 'Crane', amt: 1500, equip: true, saves: false}, {key: 'skid', label: 'Mini skid steer', amt: 300, equip: true, saves: true}],
    noteTitles: ['Job details', 'Morning prep', 'Results notes', 'Customer concerns', 'Gate code', 'Hazards', 'Pets on site'], noteTo: {'Job details': ['crew', 'prep', 'results']}};
})();
function demoJobs(iso) {
  const at = n => { const d = new Date(); d.setDate(d.getDate() + n); return iso(d); }, next = (() => { const d = new Date(); d.setDate(d.getDate() + 1); return d.getDay() === 0 ? 2 : 1; })();
  const job = (n, num, name, type, price, hours, start, leader, members, more = {}) => ({date: at(n), num, name, type, price: String(price), hours: String(hours), start, addr: '', phone: '', extra: {}, leader, members, trucks: [], trailers: [], machines: [], tow: {}, ride: {}, drivers: {}, exp: {}, save: {}, pre: {}, permitType: '', actual: '', notes: [], ...more});
  const marco = {trucks: ['Chip truck 1'], trailers: ['Chipper A'], tow: {'Chipper A': 'Chip truck 1'}, drivers: {'Chip truck 1': 'Luis'}}, dana = {trucks: ['Chip truck 2', 'Pickup'], trailers: ['Chipper B', 'Flatbed trailer'], machines: ['Stump grinder'], tow: {'Chipper B': 'Chip truck 2', 'Flatbed trailer': 'Pickup'}, ride: {'Stump grinder': 'Flatbed trailer'}, drivers: {'Chip truck 2': 'Tomas', 'Pickup': 'Andre'}};
  const day = n => [
    job(n, '1041', 'Redwood Court HOA', 'Removal', 4600, 24, '08:00', 'Marco', ['Marco', 'Luis', 'Pete'], {...marco, addr: '100 Sample Street', phone: '555-0101', exp: {dump: 170}, pre: {dump: 'Chip truck load'}, notes: [{title: 'Job details', text: 'Remove the leaning pine by the garage.\nKeep the fence clear.', to: ['crew', 'prep', 'results'], es: 'Quitar el pino inclinado junto al garaje.\nNo tocar la cerca.', esFrom: 'Remove the leaning pine by the garage.\nKeep the fence clear.'}, {title: 'Gate code', text: '0000', to: ['crew']}]}),
    job(n, '1042', 'Garcia', 'Trimming', 1450, 8, '08:00', 'Dana', ['Dana', 'Andre', 'Tomas'], {...dana, addr: '22 Example Avenue'}),
    job(n, '1043', 'Lakeside Office', 'Stump grinding', 900, 7, '13:00', 'Dana', ['Dana', 'Andre', 'Tomas'], {...dana})];
  return [...day(0), ...day(next), job(-1, '1038', 'Nguyen', 'Removal', 3900, 22, '08:00', 'Marco', ['Marco', 'Luis', 'Pete'], {...marco, actual: '21'}), job(-1, '1039', 'Oak Hill Church', 'Trimming', 2100, 14, '08:00', 'Dana', ['Dana', 'Tomas', 'Rosa'], {actual: '16', exp: {skid: 300}, save: {skid: '22'}}), job(-2, '1036', 'Patel', 'Removal', 5200, 26, '08:00', 'Marco', ['Marco', 'Luis', 'Pete', 'Rosa'], {...marco, actual: '25', exp: {crane: 1500}}), job(-3, '1035', 'Brooks', 'Stump grinding', 700, 4, '09:00', 'Dana', ['Dana', 'Andre'], {actual: '3.5'})];
}
function demoFleet(iso) {
  const at = n => { const d = new Date(); d.setDate(d.getDate() + n); return iso(d); };
  return [{item: 'Bucket truck', what: 'Hydraulic leak at the lower boom', due: '', every: '', note: 'Parts ordered', out: true}, {item: 'Chip truck 1', what: 'Oil change', due: at(-6), every: '3', note: '', out: false, log: [at(-98)]}, {item: 'Crane truck', what: 'Annual inspection', due: at(18), every: '12', note: '', out: false}, {item: 'Chipper A', what: 'Sharpen or replace knives', due: at(45), every: '1', note: '', out: false}];
}
if (typeof module !== 'undefined') module.exports = {DEMO_SEED, demoJobs, demoFleet};

const {SpreadsheetApp, PropertiesService, LockService, Utilities, ScriptApp, LanguageApp, HtmlService, ContentService} = standIn();
const SEED = DEMO_SEED, PAGE = [];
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

/* Runs the real server script on made-up data inside the page. Nothing is sent anywhere, and a reload starts over. */
const demoIso = d => new Date(d - d.getTimezoneOffset() * 6e4).toISOString().slice(0, 10);
const demoKeys = {};
(() => {
  api(JSON.stringify({fn: 'load', key: '', args: [0]}));
  const owner = PropertiesService.getScriptProperties().getProperty('link:owner');
  const run = (fn, ...args) => JSON.parse(api(JSON.stringify({fn, key: owner, args}))).ok;
  demoJobs(demoIso).forEach((val, i) => run('save', {col: 'jobs', id: 'd' + i, before: null, val}));
  demoFleet(demoIso).forEach((val, i) => run('save', {col: 'fleet', id: 'v' + i, before: null, val}));
  demoKeys.Owner = owner;
  for (const p of run('load', 0).docs.find(d => d.col === 'setup').val.people) if (['Marco', 'Luis', 'Gil'].includes(p.name)) { run('links', 'new', p.id); demoKeys[p.name] = PropertiesService.getScriptProperties().getProperty('link:' + p.id); }
})();
let demoKey = demoKeys.Owner;
window.QTC_DEMO = body => new Promise(ok => setTimeout(() => ok(api(JSON.stringify({...JSON.parse(body), key: demoKey}))), 60));
