// Speed check with made-up people: node tests/load.js [recordsRows] [referenceRows]
const RC = require('../src/engine.js');
const nA = +process.argv[2] || 20000, nB = +process.argv[3] || 60000;
const F = ['JAMES','MARY','JOHN','PATRICIA','ROBERT','JENNIFER','MICHAEL','LINDA','WILLIAM','ELIZABETH','DAVID','BARBARA','RICHARD','SUSAN','JOSEPH','JESSICA','THOMAS','SARAH','CHARLES','KAREN','PRIYA','LIN','ELIAS','AALIYAH','JOSIAH','LILLIAN','JAMESON','RILEY','TIANA','NATHAN'];
const L = ['SMITH','JOHNSON','WILLIAMS','BROWN','JONES','GARCIA','MILLER','DAVIS','RODRIGUEZ','MARTINEZ','HERNANDEZ','LOPEZ','GONZALEZ','WILSON','ANDERSON','THOMAS','TAYLOR','MOORE','JACKSON','MARTIN','LEE','PEREZ','THOMPSON','WHITE','HARRIS','SANCHEZ','CLARK','RAMIREZ','LEWIS','ROBINSON','WALKER','YOUNG','ALLEN','KING','WRIGHT','SCOTT','TORRES','NGUYEN','HILL','FLORES'];
let seed = 7; const rnd = () => (seed = (seed * 1103515245 + 12345) % 2147483648) / 2147483648, pick = a => a[Math.floor(rnd() * a.length)];
const people = Array.from({ length: Math.round(nB / 3) }, (_, i) => ({ uid: 'U' + (100000 + i), f: pick(F), l: pick(L), dob: `19${50 + Math.floor(rnd() * 50)}-0${1 + Math.floor(rnd() * 9)}-1${Math.floor(rnd() * 9)}` }));
const day = d => `2025-0${1 + Math.floor(d / 28)}-${String(1 + (d % 28)).padStart(2, '0')}`;
const A = { headers: ['UID', 'FIRST NAME', 'LAST NAME', 'DATE OF BIRTH', 'CHECK IN', 'EXIT DATE', 'HOUSEHOLD'], rows: [], rowNumbers: [] };
for (let i = 0; i < nA; i++) { const p = pick(people), s = Math.floor(rnd() * 200); A.rows.push([rnd() < 0.3 ? null : p.uid, rnd() < 0.02 ? p.f.slice(0, -1) : p.f, p.l, p.dob, day(s), day(s + 1 + Math.floor(rnd() * 5)), 1]); A.rowNumbers.push(i + 2); }
const B = { headers: ['CLIENT', 'UNIQUE IDENTIFIER', 'BIRTH DATE', 'ENROLL DATE', 'EXIT DATE'], rows: [], rowNumbers: [] };
for (let i = 0; i < nB; i++) { const p = pick(people), s = Math.floor(rnd() * 200); B.rows.push([p.l + ', ' + p.f, p.uid, p.dob, day(s), day(s + 2)]); B.rowNumbers.push(i + 2); }
const t = Date.now();
const res = RC.run(A, RC.guessMap(A.headers, RC.FIELDS_A), B, RC.guessMap(B.headers, RC.FIELDS_B), {});
console.log(nA, 'records,', nB, 'reference rows:', Date.now() - t, 'ms', JSON.stringify(res.timing), 'issues', res.issues.length, 'pairs', res.pairs.length);
