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
