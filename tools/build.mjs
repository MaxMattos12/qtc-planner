/* Puts the app and the Google script together. Run: node tools/build.mjs [starting-data.json output.gs]
   Makes google/Code.gs (paste into Apps Script), demo.html + demo.js, and stamps sw.js.
   With the two extra arguments it also writes a private script with a company's own starting data. */
import {readFileSync as read, writeFileSync as write} from 'node:fs';
import {createHash} from 'node:crypto';
import {fileURLToPath} from 'node:url';
process.chdir(fileURLToPath(new URL('..', import.meta.url)));
const text = f => read(f, 'utf8'), js = text('app.js'), css = text('app.css'), html = text('index.html'), server = text('google/server.gs');
if (/\/\//.test(js)) throw new Error('app.js has two slashes in a row. The Google page would cut that line off.');
const body = html.match(/<!--app-->([\s\S]*)<!--\/app-->/)[1].trim(), cssPlain = css.replace(/@font-face\{[^}]*\}\n/g, '');
const page = `<!DOCTYPE html>\n<html lang="en"><head><meta charset="utf-8"><title>Crew day planner</title>\n<style>\n${cssPlain}</style></head>\n<body class="solo">\n${body}\n<script>window.QTC_KEY = "__KEY__";</script>\n<script>\n${js}</script></body></html>`;
const script = seed => `${server}\n/* The starting setup. Used once, when the Sheet is new. */\nconst SEED = ${JSON.stringify(seed)};\n\n/* The planner page, one line of it per line here. Made by tools/build.mjs from index.html, app.css and app.js. */\nconst PAGE = [\n${page.split('\n').map(l => JSON.stringify(l)).join(',\n')}\n];\n`;
write('google/Code.gs', script(JSON.parse(text('tools/starter.json'))));
const [, , data, out] = process.argv; if (data && out) write(out, script(JSON.parse(text(data))));
/* the demo runs the same server script on made-up data */
const names = ['SpreadsheetApp', 'PropertiesService', 'LockService', 'Utilities', 'ScriptApp', 'LanguageApp', 'HtmlService', 'ContentService'];
write('demo.js', `/* Made by tools/build.mjs. Sample data only. */\n${text('tools/google-stand-in.js')}\n${text('tools/demo-data.js')}\nconst {${names.join(', ')}} = standIn();\nconst SEED = DEMO_SEED, PAGE = [];\n${server}\n${text('tools/demo-start.js')}`);
const bar = `<div class="demobar"><label for="demoAs">Sample data. See it as</label><select id="demoAs"><option value="Owner">the owner</option><option value="Marco">a crew leader</option><option value="Luis">a crew member</option><option value="Gil">the mechanic</option></select></div>`;
const demoCss = `.demobar{grid-column:1/-1;background:var(--warnbg);color:var(--ink);display:flex;gap:.6rem;align-items:center;justify-content:center;flex-wrap:wrap;padding:.4rem 1rem;font-size:.95rem}.demobar select{width:auto;min-height:2.75rem;padding:.2rem .5rem}@media(min-width:48rem){body{grid-template:"bar bar" auto "side top" auto "side day" auto "side view" 1fr/14.5rem minmax(0,1fr)}.demobar{grid-area:bar}}@media(max-width:47.99rem){body.editing .demobar{display:none}}`;
const demoJs = `/* switch whose screen the demo shows */\ndocument.getElementById('demoAs').addEventListener('change', e => { demoKey = demoKeys[e.target.value]; seen = 0; vers = {}; me = null; loaded = false; S = clone(BLANK); J = {}; C = {}; F = {}; draft = null; fd = null; linkInfo = null; day = ''; keep.set('tab', null); document.body.classList.remove('editing'); pull(); });\n`;
write('demo-switch.js', demoJs);
write('demo.html', html.replace('<title>Crew day planner</title>', '<title>Crew day planner demo</title>').replace('</head>', `<style>${demoCss}</style>\n</head>`).replace('<!--app-->', '<!--app-->\n' + bar).replace('<script src="app.js"></script>', '<script src="demo.js"></script>\n<script src="app.js"></script>\n<script src="demo-switch.js"></script>'));
/* a new stamp makes installed apps pick up the new files */
const stamp = createHash('sha256').update(js + css + html).digest('hex').slice(0, 10); write('sw.js', text('sw.js').replace(/planner-\w+'/, `planner-${stamp}'`));
console.log('built', stamp, 'Code.gs', Math.round(text('google/Code.gs').length / 1024) + ' KB');
