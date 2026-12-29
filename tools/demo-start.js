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
