/* Record Check engine: every check, no DOM. Runs in the browser and in Node (tests).
   Ported from the Power BI queries stage_MPR, validation_NamePairs, validation_HMIS and validation_Issues,
   with keyed lookups throughout so the work grows with the file size, not its square. */
(function (root) {
  'use strict';

  // ---------------------------------------------------------------- fields
  // Fields the person maps to their columns. key = internal name.
  var FIELDS_A = [
    { key: 'uid', label: 'Unique ID', hint: 'The person’s ID, if entered', guess: ['unique identifier number', 'unique identifier', 'uid', 'client id', 'person id', 'id number'] },
    { key: 'first', label: 'First name', need: 'name', guess: ['first name', 'firstname', 'given name', 'first'] },
    { key: 'last', label: 'Last name', need: 'name', guess: ['last name', 'lastname', 'surname', 'family name', 'last'] },
    { key: 'full', label: 'Full name ("LAST, FIRST")', need: 'name', hint: 'Only if there are no separate name columns', guess: ['client', 'client name', 'full name', 'name'] },
    { key: 'dob', label: 'Date of birth', guess: ['date of birth', 'birth date', 'dob', 'birthdate'] },
    { key: 'start', label: 'Start date', hint: 'Check-in or enrolment date', guess: ['hotel check in', 'hotel check-in date & time', 'check in', 'check-in', 'enroll date', 'enrollment date', 'enrolment date', 'start date', 'entry date'] },
    { key: 'end', label: 'End date', hint: 'Exit date', guess: ['exit date', 'end date', 'check out', 'checkout', 'discharge date'] },
    { key: 'place', label: 'Place', hint: 'Hotel or site, shown with stays', guess: ['hotel name', 'hotel', 'site', 'location', 'program name', 'programme name'] },
    { key: 'household', label: 'Household size', guess: ['household', 'total individuals in household (including adults & children)', 'household size'] },
    { key: 'gender', label: 'Gender', guess: ['gender', 'sex'] },
    { key: 'veteran', label: 'Veteran', guess: ['veteran', 'veteran status'] },
    { key: 'disability', label: 'Disability', guess: ['disability', 'disabling condition', 'disability status'] }
  ];
  var FIELDS_B = [
    { key: 'uid', label: 'Unique ID', guess: ['unique identifier', 'unique identifier number', 'uid', 'client id', 'person id'] },
    { key: 'full', label: 'Full name ("LAST, FIRST")', need: 'name', guess: ['client', 'client name', 'full name', 'name'] },
    { key: 'first', label: 'First name', need: 'name', hint: 'Only if there is no full name column', guess: ['first name', 'firstname', 'given name'] },
    { key: 'last', label: 'Last name', need: 'name', guess: ['last name', 'lastname', 'surname', 'family name'] },
    { key: 'dob', label: 'Date of birth', guess: ['birth date', 'date of birth', 'dob', 'birthdate'] },
    { key: 'start', label: 'Start date', hint: 'Enrolment date', guess: ['enroll date', 'enrollment date', 'enrolment date', 'entry date', 'start date', 'hotel check in', 'check in'] },
    { key: 'end', label: 'End date', hint: 'Exit date', guess: ['exit date', 'end date', 'discharge date'] }
  ];

  function normHeader(h) { return String(h == null ? '' : h).replace(/[\r\n]+/g, ' ').replace(/\s+/g, ' ').trim().toLowerCase(); }

  // Best guess of column index per field from the header names.
  function guessMap(headers, fields) {
    var hs = headers.map(normHeader), map = {}, used = {};
    fields.forEach(function (f) {
      for (var g = 0; g < f.guess.length; g++) {
        var i = hs.indexOf(f.guess[g]);
        if (i >= 0 && !used[i]) { map[f.key] = i; used[i] = true; return; }
      }
    });
    fields.forEach(function (f) {          // second pass: header contains the guess
      if (map[f.key] != null) return;
      for (var g = 0; g < f.guess.length; g++) {
        if (f.guess[g].length < 5) continue;
        for (var i = 0; i < hs.length; i++) if (!used[i] && hs[i].indexOf(f.guess[g]) >= 0) { map[f.key] = i; used[i] = true; return; }
      }
    });
    // Separate first/last columns win over a full name column for file 1; a full name column wins for file 2.
    var full1 = fields === FIELDS_A;
    if (map.full != null && (map.first != null || map.last != null)) { if (full1) delete map.full; else { delete map.first; delete map.last; } }
    return map;
  }

  // ---------------------------------------------------------------- values
  function txt(v) {
    if (v == null) return null;
    if (v instanceof Date) return isNaN(v) ? null : fmtISO(dayFromDate(v));
    var s = String(v).trim();
    return s === '' ? null : s;
  }
  // Name: trim, drop line breaks and quotes, keep letters, digits, spaces and hyphens, upper case; then collapse spaces.
  function nameKey(v) {
    var s = txt(v);
    if (s == null) return null;
    s = s.replace(/[\r\n"]/g, '').replace(/[^A-Za-z0-9 \-\t ]/g, '').toUpperCase();
    s = s.split(/[ \t ]+/).filter(Boolean).join(' ');
    return s === '' ? null : s;
  }
  // UID: letters and digits only, upper case.
  function uidKey(v) {
    var s = txt(v);
    if (s == null) return null;
    s = s.replace(/[^A-Za-z0-9]/g, '').toUpperCase();
    return s === '' ? null : s;
  }
  function attrNorm(v) {
    var s = txt(v);
    if (s == null) return null;
    s = s.toLowerCase();
    return ({ y: 'yes', n: 'no', m: 'male', f: 'female' })[s] || s;
  }
  function toInt(v) {
    if (v == null || v === '') return null;
    var n = typeof v === 'number' ? v : Number(String(v).replace(/[, ]/g, ''));
    return isFinite(n) ? Math.round(n) : null;
  }

  // Dates are whole day numbers (days since 1 Jan 1970).
  function dayUTC(y, m, d) {
    if (!(y > 1800 && y < 2200 && m >= 1 && m <= 12 && d >= 1 && d <= 31)) return null;
    var t = Date.UTC(y, m - 1, d), back = new Date(t);
    if (back.getUTCMonth() !== m - 1) return null;
    return Math.round(t / 864e5);
  }
  function dayFromDate(dt) { return dayUTC(dt.getFullYear(), dt.getMonth() + 1, dt.getDate()); }
  function ymd(n) { var d = new Date(n * 864e5); return { y: d.getUTCFullYear(), m: d.getUTCMonth() + 1, d: d.getUTCDate() }; }
  function pad(n) { return (n < 10 ? '0' : '') + n; }
  function fmtISO(n) { if (n == null) return null; var p = ymd(n); return p.y + '-' + pad(p.m) + '-' + pad(p.d); }
  function year2(y) { return y < 100 ? (y > 40 ? 1900 + y : 2000 + y) : y; }
  var MONTHS = { jan: 1, feb: 2, mar: 3, apr: 4, may: 5, jun: 6, jul: 7, aug: 8, sep: 9, oct: 10, nov: 11, dec: 12 };
  function toDay(v, dayFirst) {
    if (v == null || v === '') return null;
    if (v instanceof Date) return isNaN(v) ? null : dayFromDate(v);
    if (typeof v === 'number') {                     // Excel day number
      if (v > 0 && v < 2958466) return Math.floor(v) - 25569;
      return null;
    }
    var s = String(v).trim(), m;
    if ((m = s.match(/^(\d{4})[-\/.](\d{1,2})[-\/.](\d{1,2})/))) return dayUTC(+m[1], +m[2], +m[3]);
    if ((m = s.match(/^(\d{1,2})[-\/.](\d{1,2})[-\/.](\d{2,4})/))) {
      var a = +m[1], b = +m[2], y = year2(+m[3]);
      if (a > 12) return dayUTC(y, b, a);
      if (b > 12) return dayUTC(y, a, b);
      return dayFirst ? dayUTC(y, b, a) : dayUTC(y, a, b);
    }
    if ((m = s.match(/^(\d{1,2})[ \-]([A-Za-z]{3})[A-Za-z]*[ \-,]+(\d{2,4})/))) return dayUTC(year2(+m[3]), MONTHS[m[2].toLowerCase()], +m[1]);
    if ((m = s.match(/^([A-Za-z]{3})[A-Za-z]*[ \-](\d{1,2}),?[ \-](\d{2,4})/))) return dayUTC(year2(+m[3]), MONTHS[m[1].toLowerCase()], +m[2]);
    if (/^\d+(\.\d+)?$/.test(s)) return toDay(Number(s), dayFirst);
    return null;
  }

  // ---------------------------------------------------------------- scoring (same as Power BI)
  // Number.Round in Power Query rounds half to even.
  function roundEven(x, digits) {
    var f = Math.pow(10, digits || 0), v = x * f, r = Math.round(v);
    if (Math.abs(v - Math.trunc(v)) === 0.5) r = 2 * Math.round(v / 2);
    return r / f;
  }
  function jaroWinkler(s1, s2) {
    var a = s1 == null ? '' : s1, b = s2 == null ? '' : s2, la = a.length, lb = b.length;
    if (la === 0 && lb === 0) return 1;
    if (la === 0 || lb === 0) return 0;
    if (a === b) return 1;
    var win = Math.max(0, Math.floor(Math.max(la, lb) / 2) - 1), used = new Array(lb), ia = [], ib = [];
    for (var i = 0; i < la; i++) {
      var lo = Math.max(0, i - win), hi = Math.min(lb - 1, i + win);
      for (var j = lo; j <= hi; j++) if (!used[j] && b[j] === a[i]) { used[j] = true; ia.push(i); ib.push(j); break; }
    }
    var m = ia.length;
    if (m === 0) return 0;
    ib.sort(function (x, y) { return x - y; });
    var t = 0;
    for (var k = 0; k < m; k++) if (a[ia[k]] !== b[ib[k]]) t++;
    t = t / 2;
    var jaro = (m / la + m / lb + (m - t) / m) / 3, maxP = Math.min(4, la, lb), p = 0;
    while (p < maxP && a[p] === b[p]) p++;
    return jaro + p * 0.1 * (1 - jaro);
  }
  function dobScore(d1, d2) {
    if (d1 == null || d2 == null) return 0.5;
    if (d1 === d2) return 1;
    var a = ymd(d1), b = ymd(d2);
    if (a.m === b.m && a.d === b.d && Math.abs(a.y - b.y) <= 1) return 0.85;
    if (a.y === b.y && a.m === b.d && a.d === b.m) return 0.85;
    if (a.y === b.y && (a.m === b.m || a.d === b.d)) return 0.7;
    if (a.m === b.m && a.d === b.d) return 0.6;
    return 0;
  }
  function confidence(nameScore, dScore, floor) {
    var scaled = Math.max(0, (nameScore - floor) / (1 - floor));
    return roundEven(100 * scaled * (0.6 + 0.4 * dScore), 0);
  }
  function pairNameScore(f1, l1, f2, l2) {
    return Math.max((jaroWinkler(f1, f2) + jaroWinkler(l1, l2)) / 2, (jaroWinkler(f1, l2) + jaroWinkler(l1, f2)) / 2);
  }

  // ---------------------------------------------------------------- helpers
  function groupBy(list, keyFn) {
    var m = new Map();
    for (var i = 0; i < list.length; i++) {
      var k = keyFn(list[i]);
      if (k == null) continue;
      var g = m.get(k);
      if (!g) m.set(k, g = []);
      g.push(list[i]);
    }
    return m;
  }
  function allPairs(list, cb) { for (var i = 0; i < list.length - 1; i++) for (var j = i + 1; j < list.length; j++) cb(list[i], list[j]); }
  function splitFull(v) {
    var s = txt(v);
    if (s == null) return { first: null, last: null };
    var parts = s.split(',');
    if (parts.length > 1) return { last: nameKey(parts[0]), first: nameKey(parts.slice(1).join(' ')) };
    var w = s.trim().split(/\s+/);                   // "FIRST LAST" without a comma
    return w.length > 1 ? { first: nameKey(w.slice(0, -1).join(' ')), last: nameKey(w[w.length - 1]) } : { first: null, last: nameKey(s) };
  }
  function cell(row, idx) { return idx == null || idx < 0 ? null : row[idx]; }

  // ---------------------------------------------------------------- read the two files
  // table = { headers: [...], rows: [[...]], rowNumbers: [sheet row per data row] }
  function readA(table, map, opt) {
    var out = [];
    table.rows.forEach(function (r, i) {
      var first = nameKey(cell(r, map.first)), last = nameKey(cell(r, map.last));
      if (map.first == null && map.last == null && map.full != null) { var sp = splitFull(cell(r, map.full)); first = sp.first; last = sp.last; }
      var dispFirst = txt(cell(r, map.first)), dispLast = txt(cell(r, map.last));
      var name = (dispFirst || dispLast) ? [dispFirst, dispLast].filter(Boolean).join(' ') : (txt(cell(r, map.full)) || '');
      out.push({
        i: i, row: table.rowNumbers[i], raw: r,
        uid: uidKey(cell(r, map.uid)), F: first, L: last, name: name,
        dob: toDay(cell(r, map.dob), opt.dayFirst), start: toDay(cell(r, map.start), opt.dayFirst), end: toDay(cell(r, map.end), opt.dayFirst),
        place: txt(cell(r, map.place)), household: map.household == null ? undefined : toInt(cell(r, map.household)),
        gender: attrNorm(cell(r, map.gender)), veteran: attrNorm(cell(r, map.veteran)), disability: attrNorm(cell(r, map.disability))
      });
    });
    // A row with nothing mapped in it (blank line) is skipped.
    return out.filter(function (x) { return x.uid || x.F || x.L || x.dob != null || x.start != null; });
  }
  function readB(table, map, opt) {
    var out = [];
    table.rows.forEach(function (r, i) {
      var first, last, client;
      if (map.full != null) { var sp = splitFull(cell(r, map.full)); first = sp.first; last = sp.last; client = txt(cell(r, map.full)); }
      else { first = nameKey(cell(r, map.first)); last = nameKey(cell(r, map.last)); client = [txt(cell(r, map.last)), txt(cell(r, map.first))].filter(Boolean).join(', '); }
      out.push({ i: i, row: table.rowNumbers[i], raw: r, uid: uidKey(cell(r, map.uid)), F: first, L: last, client: client || '',
        dob: toDay(cell(r, map.dob), opt.dayFirst), start: toDay(cell(r, map.start), opt.dayFirst), end: toDay(cell(r, map.end), opt.dayFirst) });
    });
    return out.filter(function (x) { return x.uid || x.F || x.L; });
  }

  // ---------------------------------------------------------------- run
  var TIER_NAMES = ['First+Last+DOB', 'Last/First swapped+DOB', 'First+Last only', 'Last/First swapped only'];
  var GROUPS = ['Stays - same UID in a month / overlapping', 'Identity - duplicate UID / multiple identities', 'Household', 'Coverage between the files', 'Names', 'Demographics', 'Other', 'UID filled in (backfilled)'];

  function run(tableA, mapA, tableB, mapB, options) {
    var o = Object.assign({ minConfidence: 80, nameFloor: 0.75, maxDobYears: 10, dayFirst: false, onlyInBWindow: true, labelA: 'Records', labelB: 'Reference', checks: {} }, options || {});
    var on = function (code) { return o.checks[code] !== false; };
    var LA = o.labelA, LB = o.labelB;
    var t0 = Date.now(), timing = {};
    var dfmt = function (n) { if (n == null) return 'blank'; var p = ymd(n); return o.dayFirst ? pad(p.d) + '/' + pad(p.m) + '/' + p.y : pad(p.m) + '/' + pad(p.d) + '/' + p.y; };
    var T = function (x) { return x == null || x === '' ? 'blank' : String(x); };

    // Unrelated dates of birth: more than maxDobYears apart AND no sign of a typo (DOB score 0: not a year off, not
    // day/month swapped, no part in common). Such pairs are still flagged, but their score is halved, and they are not
    // used to fill in a UID or to find someone by name only. 0 turns the rule off.
    var farApart = function (d1, d2) { return o.maxDobYears > 0 && d1 != null && d2 != null && Math.abs(d1 - d2) > o.maxDobYears * 365.25 && dobScore(d1, d2) === 0; };
    var yearsApart = function (d1, d2) { return Math.round(Math.abs(d1 - d2) / 365.25); };

    var A = readA(tableA, mapA, o);
    var B = tableB ? readB(tableB, mapB, o) : null;
    var hasHousehold = mapA.household != null;
    var keyFL = function (f, l) { return f == null || l == null ? null : f + '|' + l; };
    var keyFLD = function (f, l, d) { return f == null || l == null || d == null ? null : f + '|' + l + '#' + d; };

    // ---- 1. UID backfill (tiers), keyed
    var donors = A.filter(function (r) { return r.uid && r.F != null && r.L != null; });
    var idx = function (keyFn) {
      var m = new Map();
      donors.forEach(function (d) { var k = keyFn(d); if (k == null) return; var g = m.get(k); if (!g) m.set(k, g = []); g.push(d); });
      m.forEach(function (g) { g.sort(function (a, b) { return a.row - b.row; }); });
      return m;
    };
    var byFLD = idx(function (d) { return keyFLD(d.F, d.L, d.dob); }), byFL = idx(function (d) { return keyFL(d.F, d.L); });
    A.forEach(function (r) {
      r.uidEntered = r.uid;
      if (r.uid) { r.uidResolved = r.uid; r.tier = 0; r.method = 'Original'; r.srcRow = null; r.candRows = null; return; }
      r.uidResolved = null; r.tier = null; r.method = 'No match'; r.srcRow = null; r.candRows = null;
      if (r.F == null || r.L == null) return;
      // Name-only tiers (3, 4) skip rows whose date of birth is far from this one: same name, different person.
      var near = function (list) { return (list || []).filter(function (d) { return !farApart(r.dob, d.dob); }); };
      var hits = [byFLD.get(keyFLD(r.F, r.L, r.dob)) || [], byFLD.get(keyFLD(r.L, r.F, r.dob)) || [], near(byFL.get(keyFL(r.F, r.L))), near(byFL.get(keyFL(r.L, r.F)))];
      for (var t = 0; t < 4; t++) {
        var h = hits[t];
        if (!h.length) continue;
        var uids = []; h.forEach(function (d) { if (uids.indexOf(d.uid) < 0) uids.push(d.uid); });
        r.tier = t + 1; r.candRows = h.map(function (d) { return d.row; }).join(', ');
        if (uids.length > 1) { r.method = 'Ambiguous - ' + TIER_NAMES[t]; }
        else { r.uidResolved = uids[0]; r.method = TIER_NAMES[t]; r.srcRow = h[0].row; }
        return;
      }
    });
    var rowOf = new Map(); A.forEach(function (r) { rowOf.set(r.row, r); });

    // ---- household rule (UID as entered)
    A.forEach(function (r) {
      r.flagHousehold = null;
      if (!hasHousehold) return;
      if (!r.uidEntered && r.household != null && r.household >= 1) r.flagHousehold = 'No UID but household is ' + r.household + ' (should be 0 without a UID)';
      else if (r.uidEntered && (r.household == null || r.household < 1)) r.flagHousehold = 'UID present but household is ' + T(r.household) + ' (should be 1 or more)';
    });

    // ---- stays
    var stayEnd = function (r) { return r.end == null ? r.start : r.end; };
    var overlaps = function (a, b) { return a.start != null && b.start != null && a.start < stayEnd(b) && b.start < stayEnd(a); };
    var stayText = function (r) { return 'row ' + r.row + ' ' + dfmt(r.start) + ' to ' + dfmt(r.end) + (r.place ? ' @ ' + r.place : ''); };
    var byResolved = groupBy(A, function (r) { return r.uidResolved; });
    A.forEach(function (r) {
      r.stayMonth = r.start == null ? null : (function (p) { return p.y * 100 + p.m; })(ymd(r.start));
      var g = r.uidResolved && r.start != null ? byResolved.get(r.uidResolved) : null;
      var ov = g ? g.filter(function (s) { return s !== r && overlaps(r, s); }).map(function (s) { return s.row; }).sort(function (a, b) { return a - b; }) : [];
      r.overlapRows = ov.length ? ov.join(', ') : null;
    });
    timing.prepare = Date.now() - t0;

    // ---- 2. name pairs (blocked: same DOB, or same pair of initials in either order)
    var t1 = Date.now();
    var named = A.filter(function (r) { return r.F != null && r.L != null; });
    var blocks = new Map();
    named.forEach(function (r, k) {
      var x = r.F[0], y = r.L[0], ini = x <= y ? x + y : y + x;
      var keys = ['I' + ini]; if (r.dob != null) keys.push('D' + r.dob);
      keys.forEach(function (bk) { var g = blocks.get(bk); if (!g) blocks.set(bk, g = []); g.push(k); });
    });
    var seen = new Set(), pairs = [];
    blocks.forEach(function (members) {
      for (var p = 0; p < members.length - 1; p++) for (var q = p + 1; q < members.length; q++) {
        var code = members[p] * 4194304 + members[q];
        if (seen.has(code)) continue;
        seen.add(code);
        var sp = scorePair(named[members[p]], named[members[q]]);
        if (sp.confidence > 0) pairs.push(sp);   // pairs scoring 0 are unrelated people; keeping them only costs memory
      }
    });
    function scorePair(a0, b0) {
      var swapSide = !a0.uidEntered && !!b0.uidEntered, a = swapSide ? b0 : a0, b = swapSide ? a0 : b0;
      var exactDirect = a.F === b.F && a.L === b.L, exactSwap = a.F === b.L && a.L === b.F;
      var direct = exactDirect ? 1 : (jaroWinkler(a.F, b.F) + jaroWinkler(a.L, b.L)) / 2;
      var swapped = direct === 1 ? 0 : exactSwap ? 1 : (jaroWinkler(a.F, b.L) + jaroWinkler(a.L, b.F)) / 2;
      var isSwapped = swapped > direct, ns = Math.max(direct, swapped), ds = dobScore(a.dob, b.dob);
      var diffs = [];
      if (a.dob !== b.dob) diffs.push('DOB');
      if (a.gender !== b.gender) diffs.push('GENDER');
      if (a.veteran !== b.veteran) diffs.push('VETERAN');
      if (a.disability !== b.disability) diffs.push('DISABILITY');
      if (a.uidResolved && b.uidResolved && a.uidResolved !== b.uidResolved) diffs.push('UID');
      var lowered = farApart(a.dob, b.dob), conf = confidence(ns, ds, o.nameFloor);
      if (lowered) { conf = roundEven(conf / 2, 0); diffs.push('DOB ' + yearsApart(a.dob, b.dob) + ' years apart: score halved'); }
      return {
        a: a, b: b, exact: exactDirect || exactSwap,
        matchType: ((exactDirect || exactSwap) ? 'Exact name' : 'Similar name') + (isSwapped ? ' (first/last swapped)' : ''),
        confidence: conf, nameScore: roundEven(ns, 3), dobScore: ds, differences: diffs.join(', ') || null, lowered: lowered
      };
    }
    pairs.sort(function (x, y) { return y.confidence - x.confidence || x.a.row - y.a.row || x.b.row - y.b.row; });
    timing.pairs = Date.now() - t1;

    // ---- 3. compare with the reference file (by UID, then by name)
    var t2 = Date.now(), refRows = [];
    if (B) {
      var ix = function (keyFn) { var m = new Map(); B.forEach(function (h) { var k = keyFn(h); if (k == null) return; var g = m.get(k); if (!g) m.set(k, g = []); g.push(h); }); return m; };
      var bUID = ix(function (h) { return h.uid; }), bFLD = ix(function (h) { return keyFLD(h.F, h.L, h.dob); }), bFL = ix(function (h) { return keyFL(h.F, h.L); }), bDOB = ix(function (h) { return h.dob; });
      var get = function (m, k) { return k == null ? [] : (m.get(k) || []); };
      A.forEach(function (r) {
        var uid = r.uidResolved, f = r.F, l = r.L, dob = r.dob, ci = r.start, ex = r.end == null ? ci : r.end;
        var uidRecs = uid ? get(bUID, uid) : [], h = uidRecs[0] || null;
        var nameExact = !!h && h.F === f && h.L === l, nameSwapped = !!h && !nameExact && h.F === l && h.L === f;
        var ns = !h ? null : (nameExact || nameSwapped) ? 1 : pairNameScore(f, l, h.F, h.L);
        var dobOk = !!h && h.dob === dob;
        var stays = ci == null ? [] : uidRecs.filter(function (s) { return s.start != null && s.start <= ex && ci <= (s.end == null ? s.start : s.end); });
        var tiers = [[1, TIER_NAMES[0], get(bFLD, keyFLD(f, l, dob))], [2, TIER_NAMES[1], get(bFLD, keyFLD(l, f, dob))], [3, TIER_NAMES[2], get(bFL, keyFL(f, l)).filter(function (x) { return !farApart(dob, x.dob); })], [4, TIER_NAMES[3], get(bFL, keyFL(l, f)).filter(function (x) { return !farApart(dob, x.dob); })]];
        var hit = null;
        for (var t = 0; t < 4; t++) if (tiers[t][2].length) { hit = tiers[t]; break; }
        if (!hit && dob != null && f != null && l != null) {
          var good = get(bDOB, dob).map(function (x) { return { rec: x, s: pairNameScore(f, l, x.F, x.L) }; }).filter(function (z) { return z.s >= 0.85; });
          good.sort(function (x, y) { return y.s - x.s; });
          if (good.length) hit = [5, 'Similar name + same DOB', get(bDOB, dob).filter(function (x) { return x.uid === good[0].rec.uid; }), good[0].s];
        }
        var hitRecs = hit ? hit[2] : [], hitUIDs = [];
        hitRecs.forEach(function (x) { if (hitUIDs.indexOf(x.uid) < 0) hitUIDs.push(x.uid); });
        var hitFirst = hitRecs.length ? (hitRecs.filter(function (x) { return x.uid !== uid; })[0] || hitRecs[0]) : null;
        var hitNs = hit ? (hit[0] === 5 ? hit[3] : 1) : null;
        var other = hitUIDs.filter(function (u) { return u !== uid; });
        var status = [];
        if (!uid) status.push('No UID in ' + LA);
        if (uid && !h) status.push('UID not in ' + LB);
        if (h && !nameExact) status.push(nameSwapped ? LB + ' name has first/last swapped' : 'Name differs from ' + LB);
        if (h && !dobOk) status.push('DOB differs from ' + LB);
        if (other.length) status.push(LB + ' has this person under UID ' + other.join(', '));
        if (!hit && !h) status.push('Person not found in ' + LB + ' by name');
        refRows.push({
          r: r, uid: uid, found: uid ? (h ? 'Yes' : 'No') : null, h: h, uidRows: uidRecs.map(function (x) { return x.row; }),
          nameCheck: !h ? null : nameExact ? 'Match' : nameSwapped ? 'Match (first/last swapped)' : 'Different', nameScore: ns == null ? null : roundEven(ns, 3),
          dobCheck: !h ? null : dobOk ? 'Match' : 'Different', uidConfidence: h ? confidence(ns, dobScore(dob, h.dob), o.nameFloor) : null,
          stayRows: stays.map(function (x) { return x.row; }),
          matchMethod: hit ? hit[1] : null, matchUIDs: hitUIDs.join(', ') || null, matchRec: hitFirst,
          matchConfidence: hitFirst ? confidence(hitNs, dobScore(dob, hitFirst.dob), o.nameFloor) : null,
          otherUIDs: other.join(', ') || null, status: status.length ? status.join('; ') : 'Match'
        });
      });
    }
    timing.reference = Date.now() - t2;

    // ---- 4. issues
    var issues = [];
    var add = function (code, type, src, tgtFile, tgt, uid, conf, detail) {
      if (!on(code)) return;
      issues.push({ code: code, priority: +code[0], group: GROUPS[+code[0] - 1], type: code + ' ' + type, srcRow: src ? src.row : null, src: src || null,
        targetFile: tgtFile, tgtRow: tgt ? tgt.row : null, tgt: tgt || null, uid: uid || null, confidence: conf == null ? null : conf, detail: detail });
    };
    var nameOf = function (r) { return r.name; };
    var sameName = function (a, b) { return (a.F === b.F && a.L === b.L) || (a.F === b.L && a.L === b.F); };
    var uidText = function (u) { return u ? 'UID ' + u : 'no UID'; };
    var exactPairs = pairs.filter(function (p) { return p.exact; });
    var similarPairs = pairs.filter(function (p) { return !p.exact && p.confidence >= o.minConfidence; });

    // 1a same UID (resolved: entered, or filled in from another row) on more than one record in the same start month
    var uidHow = function (r) { return r.uidEntered ? '' : ' [UID filled in from row ' + r.srcRow + ']'; };
    groupBy(A.filter(function (r) { return r.uidResolved && r.stayMonth != null; }), function (r) { return r.uidResolved + '#' + r.stayMonth; }).forEach(function (g) {
      if (g.length < 2) return;
      g.sort(function (x, y) { return x.row - y.row; });
      var mo = ymd(g[0].start), mname = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'][mo.m - 1] + ' ' + mo.y;
      allPairs(g, function (a, b) { add('1a', 'Same UID on more than one record in a month', a, LA, b, a.uidResolved, null, g.length + ' records in ' + mname + ': ' + stayText(a) + uidHow(a) + ' | ' + stayText(b) + uidHow(b) + (overlaps(a, b) ? ' | DATES OVERLAP' : '')); });
    });
    var multi = []; byResolved.forEach(function (g) { if (g.length > 1) multi.push(g.slice().sort(function (x, y) { return x.row - y.row; })); });
    // 1b overlapping stays
    multi.forEach(function (g) { allPairs(g, function (a, b) { if (overlaps(a, b)) add('1b', 'Overlapping stays (same UID)', a, LA, b, a.uidResolved, null, 'Stay dates overlap: ' + stayText(a) + ' | ' + stayText(b)); }); });
    // 1c one UID, different name or DOB
    multi.forEach(function (g) {
      allPairs(g, function (a, b) {
        if (sameName(a, b) && a.dob === b.dob) return;
        var how = function (r) { return r.uidEntered ? 'entered' : 'filled in'; };
        add('2a', 'Same UID - different name or DOB', a, LA, b, a.uidResolved, null,
          'UID ' + a.uidResolved + ': \'' + nameOf(a) + '\' DOB ' + dfmt(a.dob) + ' (row ' + a.row + ', UID ' + how(a) + ') vs \'' + nameOf(b) + '\' DOB ' + dfmt(b.dob) + ' (row ' + b.row + ', UID ' + how(b) + ') | differs on: ' + [sameName(a, b) ? null : 'NAME', a.dob !== b.dob ? 'DOB' : null].filter(Boolean).join(', '));
      });
    });
    // 1d identical name + close DOB, different UIDs entered
    exactPairs.forEach(function (p) {
      if (p.a.uidEntered && p.b.uidEntered && p.a.uidEntered !== p.b.uidEntered && p.confidence >= o.minConfidence && p.dobScore >= 0.85)
        add('2b', 'Same name + DOB with different UIDs', p.a, LA, p.b, p.a.uidEntered, p.confidence, p.matchType + ': \'' + p.a.name + '\' DOB ' + dfmt(p.a.dob) + ' UID ' + p.a.uidEntered + ' (row ' + p.a.row + ') vs \'' + p.b.name + '\' DOB ' + dfmt(p.b.dob) + ' UID ' + p.b.uidEntered + ' (row ' + p.b.row + ')');
    });
    // 1e similar names should share a UID
    similarPairs.forEach(function (p) {
      var su = p.a.uidResolved, tu = p.b.uidResolved;
      if (su && tu && su === tu) return;
      var d = !su && !tu ? 'Neither record has a UID' : !su ? 'Row ' + p.a.row + ' has no UID; row ' + p.b.row + ' has ' + tu : !tu ? 'Row ' + p.b.row + ' has no UID; row ' + p.a.row + ' has ' + su : 'Different UIDs: ' + su + ' (row ' + p.a.row + ') vs ' + tu + ' (row ' + p.b.row + ')';
      add('2c', 'Similar name - UID differs or missing', p.a, LA, p.b, su, p.confidence, d + ' | \'' + p.a.name + '\' vs \'' + p.b.name + '\' | DOB ' + dfmt(p.a.dob) + ' vs ' + dfmt(p.b.dob));
    });
    // 1f-1h against the reference file
    var src = function (v) { return LA + ' UID ' + v.uid + ' (' + (v.r.uidEntered ? 'entered' : 'filled in from row ' + v.r.srcRow) + ')'; };
    refRows.forEach(function (v) {
      if (v.otherUIDs && v.uid) add('2d', LB + ' has the person under a different UID', v.r, LB, v.matchRec, v.uid, v.matchConfidence,
        src(v) + ' \'' + v.r.name + '\' DOB ' + dfmt(v.r.dob) + ' | ' + LB + ' has \'' + v.matchRec.client + '\' DOB ' + dfmt(v.matchRec.dob) + ' under UID ' + v.otherUIDs + ' (' + v.matchMethod + ')' + (v.found === 'Yes' ? ' | the ' + LA + ' UID is also in ' + LB + ' as \'' + v.h.client + '\' (row ' + v.h.row + ')' : ' | the ' + LA + ' UID is not in ' + LB));
      if (v.nameCheck && v.nameCheck !== 'Match') add('2e', LB + ' name differs for the UID', v.r, LB, v.h, v.uid, v.uidConfidence, src(v) + ': ' + LA + ' name \'' + v.r.name + '\' vs ' + LB + ' \'' + v.h.client + '\' (' + v.nameCheck + ', name score ' + v.nameScore + ')');
      if (v.dobCheck === 'Different') add('2f', LB + ' DOB differs for the UID', v.r, LB, v.h, v.uid, v.uidConfidence, src(v) + ' \'' + v.r.name + '\': ' + LA + ' DOB ' + dfmt(v.r.dob) + ' vs ' + LB + ' DOB ' + dfmt(v.h.dob) + ' (\'' + v.h.client + '\')');
    });
    // 2 household
    A.forEach(function (r) { if (r.flagHousehold) add('3', 'Household check', r, LA, r, r.uidEntered, null, r.flagHousehold); });
    // 3a only in the reference file
    var windowStart = null, windowEnd = null;
    if (B) {
      var inA = new Set(A.map(function (r) { return r.uidResolved; }).filter(Boolean));
      A.forEach(function (r) { if (r.start != null) { if (windowStart == null || r.start < windowStart) windowStart = r.start; var e = stayEnd(r); if (windowEnd == null || e > windowEnd) windowEnd = e; } });
      var useWin = o.onlyInBWindow && windowStart != null;
      var cands = B.filter(function (h) { return h.uid && !inA.has(h.uid) && (!useWin || (h.start != null && h.start <= windowEnd && (h.end == null ? h.start : h.end) >= windowStart)); });
      groupBy(cands, function (h) { return h.uid; }).forEach(function (g, u) {
        g.sort(function (x, y) { return x.row - y.row; });
        var h = g[0];
        add('4a', 'Only in ' + LB + ' - UID not in ' + LA, null, LB, h, u, null,
          LB + ' UID ' + u + ' \'' + h.client + '\' DOB ' + dfmt(h.dob) + ' has ' + g.length + ' record(s)' + (useWin ? ' in the ' + LA + ' date range ' + dfmt(windowStart) + ' to ' + dfmt(windowEnd) : '') + ' (rows ' + g.slice(0, 10).map(function (x) { return x.row; }).join(', ') + (g.length > 10 ? ' ...' : '') + '; first ' + dfmt(h.start) + ' to ' + dfmt(h.end) + ') but no ' + LA + ' record has this UID');
      });
      refRows.forEach(function (v) {
        if (v.found === 'No' && !v.otherUIDs) add('4b', 'Only in ' + LA + ' - UID not in ' + LB, v.r, LB, null, v.uid, null, src(v) + ' for \'' + v.r.name + '\' DOB ' + dfmt(v.r.dob) + ' is not in ' + LB + ', and ' + LB + ' has no record with this name');
        if (!v.uid) add('4c', 'No UID in ' + LA + ' - check ' + LB, v.r, LB, v.matchRec, null, v.matchConfidence, 'No UID for \'' + v.r.name + '\' DOB ' + dfmt(v.r.dob) + (v.matchUIDs ? ' | ' + LB + ' UID ' + v.matchUIDs + ' (\'' + v.matchRec.client + '\', ' + v.matchMethod + ')' : ' | not found in ' + LB + ' by name'));
      });
    }
    // 4 names
    similarPairs.forEach(function (p) {
      add('5', 'Name mismatch - possible misspelling', p.a, LA, p.b, p.a.uidResolved, p.confidence, p.matchType + ': \'' + p.a.name + '\' vs \'' + p.b.name + '\' | DOB ' + dfmt(p.a.dob) + ' vs ' + dfmt(p.b.dob) + ' | ' + uidText(p.a.uidResolved) + ' vs ' + uidText(p.b.uidResolved) + ' | name score ' + p.nameScore + ', DOB score ' + p.dobScore + (p.differences ? ' | differs on: ' + p.differences : ''));
    });
    // 5 demographics (same name). DOB differences between records sharing a UID are already 1c.
    [['6a', 'Same name - different DOB', 'DOB', 'dob'], ['6b', 'Same name - different gender', 'gender', 'gender'], ['6c', 'Same name - different veteran status', 'veteran', 'veteran'], ['6d', 'Same name - different disability status', 'disability', 'disability']].forEach(function (c) {
      if (c[3] !== 'dob' && mapA[c[3]] == null) return;
      exactPairs.forEach(function (p) {
        var x = p.a[c[3]], y = p.b[c[3]];
        if (x === y) return;
        if (c[3] === 'dob' && p.a.uidResolved && p.a.uidResolved === p.b.uidResolved) return;
        var show = function (v) { return c[3] === 'dob' ? dfmt(v) : T(v); };
        add(c[0], c[1], p.a, LA, p.b, p.a.uidResolved, p.confidence, p.matchType + ' \'' + p.a.name + '\': ' + c[2] + ' ' + show(x) + ' (row ' + p.a.row + ') vs ' + show(y) + ' (row ' + p.b.row + ')' +
          (p.lowered ? ' | DOBs ' + yearsApart(p.a.dob, p.b.dob) + ' years apart, score halved: may be different people, or a typo' : ''));
      });
    });
    // 6 / 7 backfill
    A.forEach(function (r) {
      if (!(r.tier > 0)) return;
      if (!r.uidResolved) add('7', 'UID match ambiguous', rowOf.get(+r.candRows.split(', ')[0]), LA, r, null, null, r.method + ': rows ' + r.candRows + ' carry different UIDs - UID not filled in');
      else add('8', 'UID filled in (backfilled)', rowOf.get(r.srcRow), LA, r, r.uidResolved, null, 'Tier ' + r.tier + ' (' + r.method + '): UID ' + r.uidResolved + ' copied from row ' + r.srcRow + ' to row ' + r.row + '. Matching rows: ' + r.candRows);
    });

    var nz = function (v) { return v == null ? -Infinity : v; };
    issues.sort(function (x, y) { return x.priority - y.priority || (x.type < y.type ? -1 : x.type > y.type ? 1 : 0) || nz(x.srcRow) - nz(y.srcRow) || nz(x.tgtRow) - nz(y.tgtRow); });
    issues.forEach(function (it, k) { it.id = k + 1; });
    timing.total = Date.now() - t0;

    return { A: A, B: B, pairs: pairs, refRows: refRows, issues: issues, groups: GROUPS, options: o, timing: timing, dfmt: dfmt, window: [windowStart, windowEnd] };
  }

  var RC = { FIELDS_A: FIELDS_A, FIELDS_B: FIELDS_B, guessMap: guessMap, run: run, toDay: toDay, fmtISO: fmtISO, jaroWinkler: jaroWinkler, dobScore: dobScore, nameKey: nameKey, uidKey: uidKey, roundEven: roundEven, GROUPS: GROUPS };
  root.RC = RC;
  if (typeof module !== 'undefined' && module.exports) module.exports = RC;
})(typeof window !== 'undefined' ? window : globalThis);
