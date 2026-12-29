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
