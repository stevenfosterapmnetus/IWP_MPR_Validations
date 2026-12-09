// Engine checks with made-up data only (safe to commit).  node tests/engine.test.js
const assert = require('assert');
const RC = require('../src/engine.js');
let n = 0; const t = (name, fn) => { fn(); n++; console.log('ok', name); };

t('Jaro-Winkler', () => {
  assert.strictEqual(RC.jaroWinkler('MARTHA', 'MARTHA'), 1);
  assert.strictEqual(RC.jaroWinkler('', ''), 1);
  assert.strictEqual(RC.jaroWinkler('ABC', ''), 0);
  assert.ok(Math.abs(RC.jaroWinkler('MARTHA', 'MARHTA') - 0.961) < 0.001);
  assert.ok(Math.abs(RC.jaroWinkler('DIXON', 'DICKSONX') - 0.813) < 0.001);
});
t('DOB score', () => {
  const d = (s) => RC.toDay(s);
  assert.strictEqual(RC.dobScore(d('1977-03-11'), d('1977-03-11')), 1);
  assert.strictEqual(RC.dobScore(d('1977-03-11'), d('1978-03-11')), 0.85);
  assert.strictEqual(RC.dobScore(d('1977-03-11'), d('1977-11-03')), 0.85);
  assert.strictEqual(RC.dobScore(d('1977-03-11'), d('1977-03-12')), 0.7);
  assert.strictEqual(RC.dobScore(d('1977-03-11'), d('1990-03-11')), 0.6);
  assert.strictEqual(RC.dobScore(null, d('1990-03-11')), 0.5);
  assert.strictEqual(RC.dobScore(d('1977-03-11'), d('1990-07-01')), 0);
});
t('dates', () => {
  assert.strictEqual(RC.fmtISO(RC.toDay('03/04/2025')), '2025-03-04');
  assert.strictEqual(RC.fmtISO(RC.toDay('03/04/2025', true)), '2025-04-03');
  assert.strictEqual(RC.fmtISO(RC.toDay('25/04/2025')), '2025-04-25');
  assert.strictEqual(RC.fmtISO(RC.toDay(45658)), '2025-01-01');
  assert.strictEqual(RC.fmtISO(RC.toDay('4 Mar 2025')), '2025-03-04');
  assert.strictEqual(RC.fmtISO(RC.toDay(new Date(2025, 6, 16))), '2025-07-16');
  assert.strictEqual(RC.toDay('31/02/2025', true), null);
  assert.strictEqual(RC.toDay('not a date'), null);
});
t('round half to even (as Power Query)', () => {
  assert.strictEqual(RC.roundEven(94.5), 94);
  assert.strictEqual(RC.roundEven(95.5), 96);
  assert.strictEqual(RC.roundEven(0.9945, 3), 0.994);
});
t('name and UID keys', () => {
  assert.strictEqual(RC.nameKey("  o'brien  smith "), 'OBRIEN SMITH');
  assert.notStrictEqual(RC.nameKey('Sullivan McDonald'), RC.nameKey('Sullivan-McDonald'));
  assert.strictEqual(RC.uidKey(' ab-12 3 '), 'AB123');
});
t('column guessing', () => {
  const m = RC.guessMap(['RECORD ID', 'UNIQUE IDENTIFIER NUMBER', 'FIRST NAME', 'LAST NAME', 'HOTEL NAME', 'DATE OF BIRTH'], RC.FIELDS_A);
  assert.deepStrictEqual([m.uid, m.first, m.last, m.dob, m.place, m.full], [1, 2, 3, 5, 4, undefined]);
  const b = RC.guessMap(['PROGRAM NAME', 'CLIENT', 'UNIQUE IDENTIFIER', 'BIRTH DATE'], RC.FIELDS_B);
  assert.deepStrictEqual([b.full, b.uid, b.dob, b.first], [1, 2, 3, undefined]);
});
t('checks on a small made-up file', () => {
  const A = { headers: ['UID', 'FIRST NAME', 'LAST NAME', 'DATE OF BIRTH', 'CHECK IN', 'EXIT DATE', 'HOUSEHOLD'], rows: [
    ['X1', 'Ana', 'Lee', '1990-01-02', '2025-07-01', '2025-07-05', 1],
    [null, 'Ana', 'Lee', '1990-01-02', '2025-07-03', '2025-07-06', 1],   // filled in from row 2; overlaps; household without UID
    ['X2', 'Ana', 'Lee', '1991-01-02', '2025-08-01', '2025-08-02', 1],   // same name, DOB a year off, another UID
    ['X3', 'Bob', 'Stone', '1980-05-05', '2025-07-10', '2025-07-11', 0], // UID but household 0
    ['X3', 'Rob', 'Stone', '1981-05-05', '2025-07-20', '2025-07-21', 1]  // same UID, different person
  ], rowNumbers: [2, 3, 4, 5, 6] };
  const B = { headers: ['CLIENT', 'UNIQUE IDENTIFIER', 'BIRTH DATE', 'ENROLL DATE', 'EXIT DATE'], rows: [
    ['LEE, ANA', 'X1', '1990-01-02', '2025-07-01', '2025-07-05'],
    ['STONE, ROBERT', 'X3', '1980-05-05', '2025-07-10', '2025-07-11'],
    ['NEW, PERSON', 'Z9', '1970-01-01', '2025-07-15', '2025-07-16']
  ], rowNumbers: [2, 3, 4] };
  const r = RC.run(A, RC.guessMap(A.headers, RC.FIELDS_A), B, RC.guessMap(B.headers, RC.FIELDS_B), {});
  const codes = r.issues.map(i => i.code);
  for (const c of ['1b', '2a', '2b', '2d', '2e', '3', '4a', '8']) assert.ok(codes.includes(c), 'expected ' + c + ' in ' + codes.join(','));
  assert.strictEqual(r.A[1].uidResolved, 'X1');
  assert.strictEqual(r.issues[r.issues.length - 1].code, '8', 'filled-in UIDs come last');
  for (let k = 1; k < r.issues.length; k++) assert.ok(r.issues[k - 1].priority <= r.issues[k].priority, 'sorted by priority');
});

t('same name, unrelated DOBs far apart: still flagged, score halved', () => {
  const A = { headers: ['UID', 'FIRST NAME', 'LAST NAME', 'DATE OF BIRTH', 'GENDER', 'CHECK IN'], rows: [
    ['P1', 'Sam', 'Ortiz', '1976-04-02', 'male', '2025-07-01'],
    ['P2', 'Sam', 'Ortiz', '2008-09-15', 'female', '2025-07-02'],  // 32 years, nothing in common: flagged at half score
    [null, 'Sam', 'Ortiz', '2008-09-16', 'female', '2025-07-03'],  // UID filled from row 3 (close DOB), not from row 2
    ['P3', 'Kim', 'Ray', '1990-01-01', 'female', '2025-07-04'],
    ['P4', 'Kim', 'Ray', '1990-07-01', 'male', '2025-07-05'],      // same year: normal score
    ['P5', 'Lee', 'Fox', '1976-04-02', 'male', '2025-07-06'],
    ['P6', 'Lee', 'Fox', '1996-04-02', 'male', '2025-07-07']       // 20 years apart but same birthday: likely typo, not halved
  ], rowNumbers: [2, 3, 4, 5, 6, 7, 8] };
  const map = RC.guessMap(A.headers, RC.FIELDS_A);
  const r = RC.run(A, map, null, {}, {});
  const find = (c, x, y) => r.issues.find(i => i.code === c && [i.srcRow, i.tgtRow].sort().join() === [x, y].sort().join());
  assert.ok(find('6a', 2, 3) && find('6b', 2, 3), 'still flagged');
  assert.strictEqual(find('6a', 2, 3).confidence, 30, 'score 60 halved to 30');
  assert.ok(/score halved/.test(find('6a', 2, 3).detail));
  assert.strictEqual(r.A[2].uidResolved, 'P2');
  assert.strictEqual(find('6a', 5, 6).confidence, 88, 'close DOB: normal score');
  assert.strictEqual(find('6a', 7, 8).confidence, 84, 'same birthday 20 years apart: likely typo, normal score');
  const off = RC.run(A, map, null, {}, { maxDobYears: 0 });
  assert.strictEqual(off.issues.find(i => i.code === '6a' && i.srcRow === 2 && i.tgtRow === 3).confidence, 60, 'rule off: full score');
  assert.strictEqual(off.A[2].uidResolved, null, 'rule off: two UIDs match, so not filled in');
});
t('1a uses the resolved UID', () => {
  const A = { headers: ['UID', 'FIRST NAME', 'LAST NAME', 'DATE OF BIRTH', 'CHECK IN', 'EXIT DATE'], rows: [
    ['Q1', 'Ana', 'Cruz', '1980-02-02', '2025-07-01', '2025-07-02'],
    [null, 'Ana', 'Cruz', '1980-02-02', '2025-07-20', '2025-07-22']   // UID filled in: same UID, same month
  ], rowNumbers: [2, 3] };
  const r = RC.run(A, RC.guessMap(A.headers, RC.FIELDS_A), null, {}, {});
  const i = r.issues.find(x => x.code === '1a');
  assert.ok(i && i.srcRow === 2 && i.tgtRow === 3 && i.uid === 'Q1', '1a found through the filled-in UID');
  assert.ok(/filled in from row 2/.test(i.detail));
});
console.log(n, 'checks passed');
