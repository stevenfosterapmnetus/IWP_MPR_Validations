// Compares the engine with the Power BI results exported to samples/ (git-ignored: it holds real-looking data).
// node tests/parity.js
const fs = require('fs'), path = require('path');
const XLSX = require('../lib/xlsx.full.min.js'), RC = require('../src/engine.js');
const S = p => path.join(__dirname, '..', 'samples', p);
if (!['IWP_Examples.xlsx', 'pbi_hmis_test.csv', 'pbi_issues.csv', 'pbi_pairs.csv'].every(f => fs.existsSync(S(f)))) { console.log('parity: skipped (no private samples in samples/)'); process.exit(0); }
const sheet = (file) => { const wb = XLSX.read(fs.readFileSync(file), { cellDates: true }); const rows = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { header: 1, raw: true, defval: null }); return { headers: rows[0], rows: rows.slice(1), rowNumbers: rows.slice(1).map((_, i) => i + 1) }; };
const csv = (file) => { const wb = XLSX.read(fs.readFileSync(file, 'utf8'), { type: 'string', raw: true }); const rows = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { header: 1, raw: true, defval: null }); return rows; };
const A = sheet(S('IWP_Examples.xlsx'));
const hr = csv(S('pbi_hmis_test.csv')); const B = { headers: hr[0].map(h => h.replace(/^\[|\]$/g, '')), rows: hr.slice(1), rowNumbers: hr.slice(1).map(r => +r[0]) };
const mapA = RC.guessMap(A.headers, RC.FIELDS_A); delete mapA.full;
const mapB = RC.guessMap(B.headers, RC.FIELDS_B); delete mapB.first; delete mapB.last;
console.log('mapA', JSON.stringify(Object.fromEntries(Object.entries(mapA).map(([k, v]) => [k, A.headers[v]]))));
console.log('mapB', JSON.stringify(Object.fromEntries(Object.entries(mapB).map(([k, v]) => [k, B.headers[v]]))));
const res = RC.run(A, mapA, B, mapB, { labelA: 'MPR', labelB: 'HMIS' });
// Intended differences from Power BI: 1a uses the resolved UID here (the report uses the UID as entered).
// The report still uses the old codes, so its codes are converted to the page's numbering first.
const OLD = { '1a': '1a', '1b': '1b', '1c': '2a', '1d': '2b', '1e': '2c', '1f': '2d', '1g': '2e', '1h': '2f', '2': '3', '3a': '4a', '3b': '4b', '3c': '4c', '4': '5', '5a': '6a', '5b': '6b', '5c': '6c', '5d': '6d', '6': '7', '7': '8' };
const SKIP = new Set(['1a']);
const mine = res.issues.filter(i => !SKIP.has(i.code)).map(i => [i.code, i.srcRow ?? '', i.tgtRow ?? '', i.uid ?? '', i.confidence ?? ''].join(','));
const pbi = csv(S('pbi_issues.csv')).slice(1).map(r => { r[1] = OLD[String(r[1]).trim()]; return r; }).filter(r => !SKIP.has(r[1])).map(r => [r[1], r[2] ?? '', r[3] ?? '', r[4] ?? '', r[5] ?? ''].join(','));
let bad = 0; const n = Math.max(mine.length, pbi.length);
for (let k = 0; k < n; k++) if (mine[k] !== pbi[k]) { bad++; console.log('DIFF', k + 1, 'engine:', mine[k], ' pbi:', pbi[k]); }
console.log('issues engine', mine.length, 'pbi', pbi.length, 'differences', bad);
const pp = csv(S('pbi_pairs.csv')).slice(1).map(r => r.slice(0, 6).join(',')).sort();
const mp = res.pairs.map(p => [p.a.row, p.b.row, p.matchType, p.confidence, p.nameScore, p.dobScore].join(',')).sort();
console.log('pairs engine', mp.length, 'pbi', pp.length, 'same', JSON.stringify(mp) === JSON.stringify(pp));
if (JSON.stringify(mp) !== JSON.stringify(pp)) { console.log(mp.filter(x => !pp.includes(x))); console.log(pp.filter(x => !mp.includes(x))); }
console.log('timing', JSON.stringify(res.timing));
process.exitCode = bad ? 1 : 0;
