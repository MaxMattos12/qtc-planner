/* Checks the Google script's rules on made-up data. Run: node --test */
const test = require('node:test'), assert = require('node:assert/strict'), fs = require('fs'), vm = require('vm'), path = require('path');
const {standIn} = require('../tools/google-stand-in.js'), {DEMO_SEED} = require('../tools/demo-data.js');
const plain = x => JSON.parse(JSON.stringify(x));
function google(seed = DEMO_SEED) {
  const g = standIn(), ctx = {console, ...g}; vm.createContext(ctx);
  vm.runInContext(fs.readFileSync(path.join(__dirname, '../google/server.gs'), 'utf8') + `;const SEED=${JSON.stringify(seed)},PAGE=['key __KEY__'];this.merge_=merge_;`, ctx);
  const ask = (key, fn, ...args) => JSON.parse(ctx.doPost({postData: {contents: JSON.stringify({fn, key, args})}}).text);
  const ok = (...a) => { const r = ask(...a); assert.ok(!r.error, r.error); return r.ok; };
  ask('', 'load', 0); const owner = g.props['link:owner'], find = (key, col, id) => ok(key, 'load', 0).docs.find(d => d.col === col && (!id || d.id === id))?.val;
  const link = name => { const id = find(owner, 'setup').people.find(p => p.name === name).id; ok(owner, 'links', 'new', id); return g.props['link:' + id]; };
  return {g, ctx, ask, ok, owner, find, link, save: (key, col, id, before, val) => ask(key, 'save', {col, id, before, val})};
}
const today = new Date().toISOString().slice(0, 10), job = more => ({date: today, num: '1', name: 'Test', addr: '1 A St', phone: '555', type: 'Removal', price: '5000', hours: '30', leader: 'Marco', members: ['Marco', 'Luis'], trucks: [], trailers: [], machines: [], exp: {crane: 1500}, extra: {}, notes: [{title: 'Gate code', text: '0000', to: ['crew']}, {title: 'Office', text: 'secret', to: ['results']}], ...more});

test('no link, a wrong link and a turned-off link get nothing', () => {
  const x = google(); assert.deepEqual(x.ok('', 'load', 0), {denied: true}); assert.deepEqual(x.ok('a'.repeat(32), 'load', 0), {denied: true});
  const k = x.link('Luis'); assert.equal(x.ok(k, 'load', 0).me.name, 'Luis');
  x.ok(x.owner, 'links', 'off', x.find(x.owner, 'setup').people.find(p => p.name === 'Luis').id); assert.deepEqual(x.ok(k, 'load', 0), {denied: true});
});
test('crew never get prices, and get address, phone and notes only for their own jobs', () => {
  const x = google(); x.save(x.owner, 'jobs', 'a', null, job()); x.save(x.owner, 'jobs', 'b', null, job({leader: 'Dana', members: ['Dana', 'Rosa']}));
  const k = x.link('Luis'), a = x.find(k, 'jobs', 'a'), b = x.find(k, 'jobs', 'b');
  for (const j of [a, b]) for (const f of ['price', 'exp', 'net', 'base', 'actual', 'rate']) assert.ok(!(f in j), f);
  assert.equal(a.phone, '555'); assert.deepEqual(a.notes.map(n => n.title), ['Gate code']);
  assert.ok(!('phone' in b) && !('addr' in b)); assert.deepEqual(b.notes, []); assert.equal(x.find(k, 'fleet'), undefined);
});
test('a crew link cannot change anything', () => {
  const x = google(); x.save(x.owner, 'jobs', 'a', null, job()); const k = x.link('Luis');
  for (const r of [x.save(k, 'jobs', 'a', null, job({price: 1})), x.save(k, 'jobs', 'a', null, null), x.save(k, 'setup', 'lists', {}, {people: []}), x.save(k, 'checks', today, null, {done: {a: true}}), x.save(k, 'fleet', 'v', null, {item: 'x'}), x.ask(k, 'links', ''), x.ask(k, 'toSpanish', ['hi']), x.save(k, 'props', 'a', null, {})]) assert.ok(r.error && r.final, JSON.stringify(r));
});
test('the mechanic can use Fleet and Morning prep, and nothing with prices', () => {
  const x = google(), k = x.link('Gil'); x.save(x.owner, 'jobs', 'a', null, job());
  assert.ok(x.save(k, 'fleet', 'v1', null, {item: 'Pickup', what: 'Brakes', out: true}).ok); assert.equal(x.g.sheets.Fleet.d[1][5], 'Out of service');
  assert.ok(x.save(k, 'checks', today, null, {done: {a: true}, who: ['Gil', ''], off: {Luis: 'x'}}).ok);
  const c = x.find(x.owner, 'checks', today); assert.deepEqual(c, {done: {a: true}, who: ['Gil', '']}); assert.ok(!('price' in x.find(k, 'jobs', 'a')));
});
test('two administrators changing the same list both keep their change', () => {
  const x = google(), base = x.find(x.owner, 'setup'), a = plain(base), b = plain(base);
  a.people[5].can.push('Pickup'); b.people[2].check = false; b.trucks.push({name: 'New truck', pulls: []}); a.machines = a.machines.filter(m => m !== 'Stump grinder');
  x.save(x.owner, 'setup', 'lists', base, a); x.save(x.owner, 'setup', 'lists', base, b); const s = x.find(x.owner, 'setup');
  assert.ok(s.people[5].can.includes('Pickup')); assert.equal(s.people[2].check, false); assert.ok(s.trucks.some(t => t.name === 'New truck')); assert.ok(!s.machines.includes('Stump grinder'));
});
test('sending the same change twice does no harm', () => {
  const x = google(), v = job(); x.save(x.owner, 'jobs', 'a', null, v); x.save(x.owner, 'jobs', 'a', null, v); assert.deepEqual(x.find(x.owner, 'jobs', 'a'), plain(v));
  const w = {...v, price: '6000'}; x.save(x.owner, 'jobs', 'a', v, w); x.save(x.owner, 'jobs', 'a', v, w); assert.equal(x.find(x.owner, 'jobs', 'a').price, '6000');
});
test('hours allowed: after expenses, of the full price, and by date', () => {
  const x = google(), k = x.link('Luis'); x.save(x.owner, 'jobs', 'a', null, job({price: '8500', exp: {crane: 1750}}));
  assert.equal(x.find(k, 'jobs', 'a').max, 43.2);
  const s = x.find(x.owner, 'setup'); x.save(x.owner, 'setup', 'lists', s, {...s, basis: 'price'}); assert.equal(x.find(k, 'jobs', 'a').max, 40.4);
  const s2 = x.find(x.owner, 'setup'); x.save(x.owner, 'setup', 'lists', s2, {...s2, basis: '', rate: 200, rates: [{from: '0000', rate: 125, target: 20}, {from: '9999-01-01', rate: 200, target: 20}]}); assert.equal(x.find(k, 'jobs', 'a').max, 43.2);
});
test('a Setup change sends crew links everything again; the office gets only what changed', () => {
  const x = google(), k = x.link('Luis'); x.save(x.owner, 'jobs', 'a', null, job()); const v = x.ok(k, 'load', 0).version, s = x.find(x.owner, 'setup');
  x.save(x.owner, 'setup', 'lists', s, {...s, target: 30}); const r = x.ok(k, 'load', v); assert.ok(r.all && r.docs.some(d => d.id === 'a')); assert.deepEqual(x.ok(x.owner, 'load', v).docs.map(d => d.col), ['setup']);
});
test('links point at the installed app once it has been opened', () => {
  const x = google(); x.link('Luis'); let l = Object.values(x.ok(x.owner, 'links', '').links)[0]; assert.match(l, /exec\?k=\w{32}$/);
  l = Object.values(x.ok(x.owner, 'links', 'app', 'https://sample.github.io/planner/').links)[0]; assert.match(l, /^https:\/\/sample\.github\.io\/planner\/#s=SAMPLE&k=\w{32}$/);
  assert.match(String(x.g.sheets['Owner link'].d[1][0]), /github\.io/); assert.ok(x.ask(x.owner, 'links', 'app', 'javascript:alert(1)').error);
});
test('an older planner Sheet without a Fleet tab still opens', () => {
  const x = google(); x.save(x.owner, 'jobs', 'a', null, job()); delete x.g.sheets.Fleet; assert.ok(x.find(x.owner, 'jobs', 'a')); assert.ok(x.g.sheets.Fleet);
});
