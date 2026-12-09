/* Record Check page wiring. All checking lives in engine.js (RC). File contents are only ever shown with textContent. */
(function () {
  'use strict';
  var $ = function (s, r) { return (r || document).querySelector(s); };
  var $$ = function (s, r) { return Array.prototype.slice.call((r || document).querySelectorAll(s)); };
  function h(tag, attrs, kids) {
    var el = document.createElement(tag);
    if (attrs) Object.keys(attrs).forEach(function (k) {
      var v = attrs[k];
      if (v == null || v === false) return;
      if (k === 'text') el.textContent = v;
      else if (k === 'class') el.className = v;
      else if (k.slice(0, 2) === 'on') el.addEventListener(k.slice(2), v);
      else el.setAttribute(k, v === true ? '' : v);
    });
    (kids || []).forEach(function (c) { if (c != null && c !== false) el.appendChild(typeof c === 'string' || typeof c === 'number' ? document.createTextNode(String(c)) : c); });
    return el;
  }
  function clear(el) { while (el.firstChild) el.removeChild(el.firstChild); return el; }
  function msg(el, kind, text) { clear(el); if (text) el.appendChild(h('div', { class: 'msg ' + (kind || '') }, [h('p', { text: text })])); }
  function fmtNum(n) { return Number(n).toLocaleString('en-AU'); }

  if (typeof XLSX === 'undefined' || typeof RC === 'undefined') { msg($('#fileMsg'), 'err', 'Part of this page did not load. Download the page again.'); return; }

  // ---------------------------------------------------------------- saved settings (never data)
  var KEY = 'recordcheck.settings.v1';
  // Check codes were renumbered in 1.1 (stays became priority 1, identity 2). Settings saved before that are converted.
  var OLD_CODES = { '1a': '1a', '1b': '1b', '1c': '2a', '1d': '2b', '1e': '2c', '1f': '2d', '1g': '2e', '1h': '2f', '2': '3', '3a': '4a', '3b': '4b', '3c': '4c', '4': '5', '5a': '6a', '5b': '6b', '5c': '6c', '5d': '6d', '6': '7', '7': '8' };
  function upgrade(s) { if (s && s.checks && s.codes !== 2) { var c = {}; Object.keys(s.checks).forEach(function (k) { c[OLD_CODES[k] || k] = s.checks[k]; }); s.checks = c; } if (s) s.codes = 2; return s; }
  function loadSaved() { try { return upgrade(JSON.parse(localStorage.getItem(KEY)) || {}); } catch (e) { return {}; } }
  function store(s) { try { localStorage.setItem(KEY, JSON.stringify(s)); } catch (e) { /* storage blocked: settings just won't persist */ } }
  var saved = loadSaved();

  var CHECKS = [
    ['2a', 'Same UID with a different name or DOB'],
    ['2b', 'Same name and DOB with different UIDs'], ['2c', 'Similar names with different or missing UIDs'],
    ['2d', 'Reference file has the person under a different UID', 'B'], ['2e', 'Name differs from the reference file for the UID', 'B'], ['2f', 'DOB differs from the reference file for the UID', 'B'],
    ['1a', 'Same UID on more than one record in a month'], ['1b', 'Overlapping stays for the same UID'],
    ['3', 'Household size does not fit the UID'], ['4a', 'UID only in the reference file', 'B'], ['4b', 'UID only in the records file', 'B'], ['4c', 'No UID - look it up in the reference file', 'B'],
    ['5', 'Name mismatch - possible misspelling'], ['6a', 'Same name, different DOB'], ['6b', 'Same name, different gender'], ['6c', 'Same name, different veteran status'], ['6d', 'Same name, different disability status'],
    ['7', 'UID could not be filled in (more than one match)'], ['8', 'UID filled in from another row']
  ];

  var S = { files: { A: null, B: null }, maps: { A: {}, B: {} }, result: null, view: { tab: 'issues', group: null } };

  // ---------------------------------------------------------------- step 1: files
  function readFile(which, file) {
    msg($('#fileMsg'));
    var info = $('[data-info="' + which + '"]');
    clear(info).classList.remove('hidden');
    info.appendChild(h('span', { class: 'busy' }, [h('span', { class: 'spin' }), 'Reading ' + file.name + '...']));
    var fr = new FileReader();
    fr.onerror = function () { msg($('#fileMsg'), 'err', 'That file could not be read.'); clear(info).classList.add('hidden'); };
    fr.onload = function () {
      setTimeout(function () {
        try {
          var isText = /\.(csv|txt)$/i.test(file.name);
          var wb = XLSX.read(new Uint8Array(fr.result), { type: 'array', cellDates: true, raw: isText, dense: true });
          if (!wb.SheetNames.length) throw new Error('no sheets');
          var f = { name: file.name, wb: wb, sheet: wb.SheetNames[0] };
          S.files[which] = f;
          loadSheet(which);
        } catch (e) {
          S.files[which] = null; clear(info).classList.add('hidden');
          msg($('#fileMsg'), 'err', file.name + ' could not be opened as a spreadsheet. Save it as .xlsx or .csv and try again.');
        }
        refresh();
      }, 20);
    };
    fr.readAsArrayBuffer(file);
  }

  function sheetRows(f) {
    var ws = f.wb.Sheets[f.sheet];
    var rows = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: null, blankrows: true });
    var r0 = ws['!ref'] ? XLSX.utils.decode_range(ws['!ref']).s.r : 0;
    return { rows: rows, r0: r0 };
  }
  function guessHeader(rows) {
    var best = 0, bestN = -1;
    for (var i = 0; i < Math.min(rows.length, 25); i++) {
      var n = (rows[i] || []).filter(function (v) { return typeof v === 'string' && v.trim() !== ''; }).length;
      if (n > bestN + 1 || (bestN < 0 && n > 0)) { best = i; bestN = n; }
      if (n >= 3) { best = i; break; }
    }
    return best;
  }
  function loadSheet(which, headerIdx) {
    var f = S.files[which], sr = sheetRows(f), rows = sr.rows;
    f.headerIdx = headerIdx == null ? guessHeader(rows) : headerIdx;
    var raw = rows[f.headerIdx] || [], width = rows.reduce(function (m, r) { return Math.max(m, (r || []).length); }, 0), seen = {};
    var headers = [];
    for (var c = 0; c < width; c++) {
      var name = raw[c] == null || String(raw[c]).trim() === '' ? 'Column ' + XLSX.utils.encode_col(c) : String(raw[c]).replace(/\s+/g, ' ').trim();
      if (seen[name]) name += ' (' + (++seen[name]) + ')'; else seen[name] = 1;
      headers.push(name);
    }
    var data = [], nums = [];
    for (var i = f.headerIdx + 1; i < rows.length; i++) {
      var r = rows[i];
      if (!r || !r.some(function (v) { return v != null && String(v).trim() !== ''; })) continue;
      data.push(r); nums.push(sr.r0 + i + 1);
    }
    f.table = { headers: headers, rows: data, rowNumbers: nums };
    // Column choices: saved ones (by heading) first, else a guess.
    var fields = which === 'A' ? RC.FIELDS_A : RC.FIELDS_B, guess = RC.guessMap(headers, fields), keep = saved['map' + which] || {}, map = {};
    var hn = headers.map(function (x) { return x.toLowerCase(); });
    var usedSaved = Object.keys(keep).length && Object.keys(keep).every(function (k) { return keep[k] == null || hn.indexOf(String(keep[k]).toLowerCase()) >= 0; });
    fields.forEach(function (fd) {
      if (usedSaved) { var at = keep[fd.key] == null ? -1 : hn.indexOf(String(keep[fd.key]).toLowerCase()); if (at >= 0) map[fd.key] = at; }
      else if (guess[fd.key] != null) map[fd.key] = guess[fd.key];
    });
    S.maps[which] = map;
    f.mapFrom = usedSaved ? 'saved' : 'guess';
    S.result = null;
    showInfo(which);
  }
  function showInfo(which) {
    var f = S.files[which], info = clear($('[data-info="' + which + '"]'));
    info.classList.remove('hidden');
    info.appendChild(h('div', { class: 'name', text: f.name }));
    info.appendChild(h('span', { class: 'tag', text: fmtNum(f.table.rows.length) + ' rows' }));
    if (f.wb.SheetNames.length > 1) {
      var sel = h('select', { 'aria-label': 'Sheet', onchange: function () { f.sheet = sel.value; loadSheet(which); refresh(); } });
      f.wb.SheetNames.forEach(function (n) { sel.appendChild(h('option', { value: n, text: n, selected: n === f.sheet })); });
      info.appendChild(h('label', { class: 'f' }, ['Sheet', sel]));
    }
    var hr = h('input', { type: 'number', min: 1, value: f.headerIdx + 1, style: 'width:90px', onchange: function () { var v = Math.max(1, parseInt(hr.value, 10) || 1); loadSheet(which, v - 1); refresh(); } });
    info.appendChild(h('label', { class: 'f' }, ['Headings are on row', hr]));
    info.appendChild(h('button', { class: 'linkbtn', type: 'button', text: 'Remove', onclick: function () { S.files[which] = null; S.maps[which] = {}; S.result = null; clear(info).classList.add('hidden'); refresh(); } }));
  }

  $$('[data-pick]').forEach(function (inp) {
    inp.addEventListener('change', function () { if (inp.files[0]) readFile(inp.getAttribute('data-pick'), inp.files[0]); inp.value = ''; });
  });
  $$('label.btn[tabindex]').forEach(function (lab) {
    lab.addEventListener('keydown', function (e) { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); lab.querySelector('input').click(); } });
  });
  $$('[data-drop]').forEach(function (z) {
    var w = z.getAttribute('data-drop');
    ['dragenter', 'dragover'].forEach(function (t) { z.addEventListener(t, function (e) { e.preventDefault(); z.classList.add('over'); }); });
    ['dragleave', 'drop'].forEach(function (t) { z.addEventListener(t, function (e) { e.preventDefault(); z.classList.remove('over'); }); });
    z.addEventListener('drop', function (e) { var fl = e.dataTransfer && e.dataTransfer.files; if (fl && fl[0]) readFile(w, fl[0]); });
  });
  window.addEventListener('dragover', function (e) { e.preventDefault(); });
  window.addEventListener('drop', function (e) { e.preventDefault(); });

  // ---------------------------------------------------------------- step 2: columns
  function example(which, col) {
    var t = S.files[which].table;
    for (var i = 0; i < Math.min(t.rows.length, 50); i++) { var v = t.rows[i][col]; if (v != null && String(v).trim() !== '') return showVal(v); }
    return '';
  }
  function showVal(v) {
    if (v == null) return '';
    if (v instanceof Date) { var d = RC.toDay(v); return d == null ? '' : S.result ? S.result.dfmt(d) : RC.fmtISO(d); }
    return String(v);
  }
  function buildMap(which) {
    var tbl = clear($('#map' + which)), f = S.files[which];
    if (!f) return;
    var fields = which === 'A' ? RC.FIELDS_A : RC.FIELDS_B;
    fields.forEach(function (fd) {
      var sel = h('select', { id: 'm' + which + fd.key, onchange: function () { if (sel.value === '') delete S.maps[which][fd.key]; else S.maps[which][fd.key] = +sel.value; S.result = null; persist(); refresh(); } });
      sel.appendChild(h('option', { value: '', text: 'Not in this file' }));
      f.table.headers.forEach(function (hd, i) { sel.appendChild(h('option', { value: i, text: hd, selected: S.maps[which][fd.key] === i })); });
      var cur = S.maps[which][fd.key];
      tbl.appendChild(h('tr', null, [
        h('td', null, [h('label', { class: 'lab', for: 'm' + which + fd.key, text: fd.label }), fd.hint ? h('span', { class: 'eg', text: fd.hint }) : null]),
        h('td', null, [sel, cur != null ? h('span', { class: 'eg', text: 'e.g. ' + (example(which, cur) || '(empty)') }) : null])
      ]));
    });
  }
  function mapProblems() {
    var out = [], a = S.maps.A, b = S.maps.B;
    if (!S.files.A) return ['Choose a records file.'];
    var nameA = (a.first != null && a.last != null) || a.full != null;
    if (!nameA) out.push('Records file: choose First name and Last name, or a Full name column.');
    if (a.dob == null) out.push('Records file: choose the Date of birth column. Without it, name matches are weaker.');
    if (a.uid == null) out.push('Records file: there is no Unique ID column, so only the name checks can run.');
    if (S.files.B) {
      if (b.uid == null) out.push('Reference file: choose the Unique ID column.');
      if (!((b.first != null && b.last != null) || b.full != null)) out.push('Reference file: choose a Full name column, or First name and Last name.');
    }
    return out;
  }
  function blocking(p) { return /choose First|choose the Unique ID|choose a Full|Choose a records/.test(p); }

  // ---------------------------------------------------------------- step 3: settings
  // Checks, grouped by priority. Each group has its own switch (e.g. turn off all coverage checks at once).
  var checkList = $('#checkList');
  RC.GROUPS.forEach(function (g, k) {
    var p = String(k + 1), items = CHECKS.filter(function (c) { return c[0][0] === p; });
    var gcb = h('input', { type: 'checkbox', 'data-group': p, onchange: function () { $$('[data-code]', box).forEach(function (cb) { cb.checked = gcb.checked; }); checksChanged(); } });
    var box = h('div', { class: 'cgroup' }, [h('label', { class: 'chk ghead' }, [gcb, h('span', null, [h('strong', { text: p + ' ' + g })])])]);
    items.forEach(function (c) {
      var cb = h('input', { type: 'checkbox', 'data-code': c[0], checked: !(saved.checks && saved.checks[c[0]] === false), onchange: checksChanged });
      box.appendChild(h('label', { class: 'chk' }, [cb, h('span', null, [h('strong', { text: c[0] + ' ' }), c[1]])]));
    });
    checkList.appendChild(box);
  });
  function offCodes() { return $$('[data-code]').filter(function (cb) { return !cb.checked; }).map(function (cb) { return cb.getAttribute('data-code'); }); }
  function syncGroups() {
    $$('[data-group]').forEach(function (g) {
      var kids = $$('[data-code]', g.closest('.cgroup')), on = kids.filter(function (cb) { return cb.checked; }).length;
      g.checked = on === kids.length; g.indeterminate = on > 0 && on < kids.length;
    });
    var off = offCodes().length;
    $('#checksSummary').textContent = off ? 'Choose which checks to run (' + off + ' of ' + CHECKS.length + ' turned off)' : 'Choose which checks to run (all on)';
  }
  // Turning checks on or off updates results straight away (it takes a moment, the files are already read).
  function checksChanged() { syncGroups(); persist(); if (S.result) doRun(true); }
  syncGroups();
  if (saved.labelA) $('#labelA').value = saved.labelA;
  if (saved.labelB) $('#labelB').value = saved.labelB;
  if (saved.dayFirst) $('#dayFirst').value = '1';
  if (saved.minConf != null) $('#minConf').value = saved.minConf;
  if (saved.maxDobYears != null) $('#maxDobYears').value = saved.maxDobYears;
  if (saved.onlyWindow === false) $('#onlyWindow').checked = false;
  ['#labelA', '#labelB', '#dayFirst', '#minConf', '#maxDobYears', '#onlyWindow'].forEach(function (s) { $(s).addEventListener('change', function () { S.result = null; persist(); refresh(); }); });

  function settingsNow() {
    var named = function (which) { var m = {}, f = S.files[which]; if (!f) return saved['map' + which] || {}; Object.keys(S.maps[which]).forEach(function (k) { m[k] = f.table.headers[S.maps[which][k]]; }); return m; };
    var checks = {}; $$('[data-code]').forEach(function (cb) { if (!cb.checked) checks[cb.getAttribute('data-code')] = false; });
    var mc = parseInt($('#minConf').value, 10), my = parseInt($('#maxDobYears').value, 10);
    return { labelA: $('#labelA').value.trim() || 'Records', labelB: $('#labelB').value.trim() || 'Reference', dayFirst: $('#dayFirst').value === '1',
      minConf: isFinite(mc) ? Math.min(100, Math.max(0, mc)) : 80, maxDobYears: isFinite(my) ? Math.min(150, Math.max(0, my)) : 10, onlyWindow: $('#onlyWindow').checked, checks: checks, codes: 2, mapA: named('A'), mapB: named('B') };
  }
  function persist() { saved = settingsNow(); store(saved); }
  $('#saveSettings').addEventListener('click', function () {
    var blob = new Blob([JSON.stringify({ tool: 'Record Check', version: 1, settings: settingsNow() }, null, 2)], { type: 'application/json' });
    download(blob, 'record-check-settings.json');
  });
  $('#openSettings').addEventListener('change', function () {
    var inp = this, file = inp.files[0]; inp.value = '';
    if (!file) return;
    file.text().then(function (t) {
      var j = JSON.parse(t);
      if (!j || j.tool !== 'Record Check' || !j.settings) throw new Error('not ours');
      saved = j.settings; store(saved); location.reload();
    }).catch(function () { msg($('#mapMsg'), 'err', 'That is not a Record Check settings file.'); });
  });
  $('#resetSettings').addEventListener('click', function () { try { localStorage.removeItem(KEY); } catch (e) { } location.reload(); });

  // ---------------------------------------------------------------- run
  $('#runBtn').addEventListener('click', function () { doRun(false); });
  $('#editChecks').addEventListener('click', function () { var d = $('#checksBox'); d.open = true; d.scrollIntoView({ behavior: 'smooth', block: 'start' }); var f = $('[data-group]', d); if (f) f.focus({ preventScroll: true }); });
  function doRun(quiet) {
    var st = $('#runState');
    clear(st).appendChild(h('span', { class: 'busy' }, [h('span', { class: 'spin' }), 'Checking...']));
    $('#runBtn').disabled = true;
    setTimeout(function () {
      try {
        persist();
        var s = settingsNow(), t = Date.now();
        S.result = RC.run(S.files.A.table, S.maps.A, S.files.B ? S.files.B.table : null, S.maps.B,
          { labelA: s.labelA, labelB: s.labelB, dayFirst: s.dayFirst, minConfidence: s.minConf, maxDobYears: s.maxDobYears, onlyInBWindow: s.onlyWindow, checks: s.checks });
        S.result.seconds = (Date.now() - t) / 1000;
        S.result.ranAt = new Date();
        if (!quiet) S.view = { tab: 'issues', group: null, page: {} }; else S.view.page = {};
        clear(st);
        refresh();
        if (!quiet) $('#s4').scrollIntoView({ behavior: 'smooth', block: 'start' });
      } catch (e) {
        clear(st); msg($('#mapMsg'), 'err', 'The checks stopped with an error: ' + (e && e.message ? e.message : e));
        if (window.console) console.error(e);
      }
      $('#runBtn').disabled = false;
    }, 30);
  }

  // ---------------------------------------------------------------- results
  var PAGE = 200;
  function renderResults() {
    var R = S.result, o = R.options;
    $('#runSummary').textContent = 'Checked ' + fmtNum(R.A.length) + ' ' + o.labelA + ' rows' + (R.B ? ' against ' + fmtNum(R.B.length) + ' ' + o.labelB + ' rows' : '') + ' in ' + R.seconds.toFixed(1) + ' s. ' + fmtNum(R.issues.length) + ' issues found.' + (Object.keys(o.checks).length ? ' Turned off: ' + Object.keys(o.checks).sort().join(', ') + '.' : '');
    var cards = clear($('#cards')), counts = [0, 0, 0, 0, 0, 0, 0, 0];
    R.issues.forEach(function (i) { counts[i.priority - 1]++; });
    R.groups.forEach(function (g, k) {
      var on = S.view.group === k + 1;
      cards.appendChild(h('button', { type: 'button', class: 'card' + (counts[k] ? '' : ' zero') + (on ? ' on' : ''), 'aria-pressed': on ? 'true' : 'false',
        onclick: function () { S.view.group = on ? null : k + 1; S.view.tab = 'issues'; S.view.page = {}; renderResults(); } },
        [h('div', { class: 'p', text: 'Priority ' + (k + 1) }), h('div', { class: 'n', text: fmtNum(counts[k]) }), h('div', { class: 't', text: g })]));
    });
    var tabs = clear($('#tabs')), list = [['issues', 'Issues', R.issues.length], ['pairs', 'Name pairs', R.pairs.length], ['records', o.labelA + ' rows', R.A.length]];
    if (R.B) list.push(['ref', 'Compared with ' + o.labelB, R.refRows.length]);
    list.forEach(function (t) {
      tabs.appendChild(h('button', { type: 'button', role: 'tab', 'aria-selected': S.view.tab === t[0] ? 'true' : 'false', text: t[1] + ' (' + fmtNum(t[2]) + ')', onclick: function () { S.view.tab = t[0]; renderResults(); } }));
    });
    var body = clear($('#tabBody'));
    ({ issues: tabIssues, pairs: tabPairs, records: tabRecords, ref: tabRef })[S.view.tab](body);
  }

  function filterBar(parent, items) { var bar = h('div', { class: 'filters' }, items); parent.appendChild(bar); return bar; }
  function searchBox(key, placeholder) {
    var inp = h('input', { type: 'search', placeholder: placeholder, value: S.view[key] || '', 'aria-label': placeholder });
    var t; inp.addEventListener('input', function () { clearTimeout(t); t = setTimeout(function () { S.view[key] = inp.value; S.view.page = {}; var pos = inp.selectionStart; renderResults(); var again = $('#tabBody input[type=search]'); if (again) { again.focus(); try { again.setSelectionRange(pos, pos); } catch (e) { } } }, 250); });
    return inp;
  }
  function pager(parent, total, shown, key) {
    if (total <= shown) return;
    parent.appendChild(h('div', { class: 'more-rows' }, [h('span', { class: 'small muted', text: 'Showing ' + fmtNum(shown) + ' of ' + fmtNum(total) + '. ' }),
      h('button', { class: 'btn light', type: 'button', text: 'Show ' + fmtNum(Math.min(PAGE, total - shown)) + ' more', onclick: function () { S.view.page[key] = shown + PAGE; renderResults(); } })]));
  }
  function table(parent, heads) {
    var tb = h('tbody'), t = h('table', { class: 'data' }, [h('thead', null, [h('tr', null, heads.map(function (x) { return h('th', { text: x }); }))]), tb]);
    parent.appendChild(h('div', { class: 'tablewrap' }, [t]));
    return tb;
  }
  function has(text, q) { return !q || String(text).toLowerCase().indexOf(q.toLowerCase()) >= 0; }

  function tabIssues(body) {
    var R = S.result, o = R.options, v = S.view;
    var types = []; R.issues.forEach(function (i) { if (types.indexOf(i.type) < 0) types.push(i.type); });
    var gsel = h('select', { onchange: function () { v.group = gsel.value ? +gsel.value : null; v.page = {}; renderResults(); } });
    gsel.appendChild(h('option', { value: '', text: 'All priorities' }));
    R.groups.forEach(function (g, k) { gsel.appendChild(h('option', { value: k + 1, text: (k + 1) + ' ' + g, selected: v.group === k + 1 })); });
    var tsel = h('select', { onchange: function () { v.type = tsel.value || null; v.page = {}; renderResults(); } });
    tsel.appendChild(h('option', { value: '', text: 'All issue types' }));
    types.forEach(function (t) { tsel.appendChild(h('option', { value: t, text: t, selected: v.type === t })); });
    var conf = h('input', { type: 'number', min: 0, max: 100, value: v.minScore || '', placeholder: '0', onchange: function () { v.minScore = parseInt(conf.value, 10) || 0; v.page = {}; renderResults(); } });
    filterBar(body, [h('label', { class: 'f' }, ['Priority', gsel]), h('label', { class: 'f' }, ['Issue type', tsel]), h('label', { class: 'f' }, ['Lowest score', conf]),
      h('label', { class: 'f' }, ['Search', searchBox('qIssues', 'Row, UID or text')])]);
    var rows = R.issues.filter(function (i) {
      return (!v.group || i.priority === v.group) && (!v.type || i.type === v.type) && (!v.minScore || i.confidence == null || i.confidence >= v.minScore) &&
        (!v.qIssues || has([i.type, i.srcRow, i.tgtRow, i.uid, i.detail].join(' '), v.qIssues));
    });
    if (!rows.length) { body.appendChild(h('div', { class: 'empty', text: R.issues.length ? 'No issues match these filters.' : 'No issues found.' })); return; }
    var tb = table(body, ['', 'Issue', o.labelA + ' row', 'Compared with', 'UID', 'Score', 'Detail']);
    var shown = Math.min(rows.length, (v.page && v.page.issues) || PAGE);
    rows.slice(0, shown).forEach(function (i) {
      var tr = h('tr', { class: 'it', tabindex: 0, 'aria-expanded': 'false' }, [
        h('td', null, [h('span', { class: 'pri p' + i.priority, title: 'Priority ' + i.priority + ': ' + i.group, text: i.priority })]),
        h('td', null, [h('span', { class: 'type', text: i.type })]),
        h('td', { class: 'nr', text: i.srcRow == null ? '' : i.srcRow }),
        h('td', { text: i.tgtRow == null ? i.targetFile : i.targetFile + ' row ' + i.tgtRow }),
        h('td', { text: i.uid || '' }),
        h('td', { class: 'nr', text: i.confidence == null ? '' : i.confidence }),
        h('td', { class: 'detail', text: i.detail })]);
      var toggle = function () {
        var nx = tr.nextSibling;
        if (nx && nx.classList.contains('cmp')) { nx.remove(); tr.classList.remove('open'); tr.setAttribute('aria-expanded', 'false'); return; }
        tr.classList.add('open'); tr.setAttribute('aria-expanded', 'true');
        tr.parentNode.insertBefore(h('tr', { class: 'cmp' }, [h('td', { colspan: 7 }, [compareView(i)])]), tr.nextSibling);
      };
      tr.addEventListener('click', toggle);
      tr.addEventListener('keydown', function (e) { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); toggle(); } });
      tb.appendChild(tr);
    });
    pager(body, rows.length, shown, 'issues');
  }

  // Side-by-side view of the two rows behind an issue. Values that differ are highlighted.
  function compareView(i) {
    var R = S.result, o = R.options, d = R.dfmt;
    var aFields = function (r) {
      return [['Row', r.row], ['Name', r.name], ['Date of birth', d(r.dob)], ['UID entered', r.uidEntered || 'blank'], ['UID used', r.uidResolved || 'blank'],
        ['How the UID was found', r.method + (r.srcRow ? ' (row ' + r.srcRow + ')' : '')], ['Start', d(r.start)], ['End', d(r.end)], ['Place', r.place || 'blank'],
        ['Household', r.household === undefined ? null : r.household == null ? 'blank' : r.household], ['Gender', r.gender == null ? (S.maps.A.gender == null ? null : 'blank') : r.gender],
        ['Veteran', r.veteran == null ? (S.maps.A.veteran == null ? null : 'blank') : r.veteran], ['Disability', r.disability == null ? (S.maps.A.disability == null ? null : 'blank') : r.disability]].filter(function (x) { return x[1] != null; });
    };
    var bFields = function (b) { return [['Row', b.row], ['Name', b.client], ['Date of birth', d(b.dob)], ['UID used', b.uid || 'blank'], ['Start', d(b.start)], ['End', d(b.end)]]; };
    var left = i.src ? aFields(i.src) : null, isB = ['2d', '2e', '2f', '4a', '4c'].indexOf(i.code) >= 0;
    var right = i.tgt ? (isB ? bFields(i.tgt) : aFields(i.tgt)) : null;
    if (i.code === '3') right = null;
    var cmpKey = function (k, val) { return k === 'Name' ? String(val).toUpperCase().replace(/[^A-Z0-9]/g, '') : String(val).toLowerCase(); };
    var other = function (list, k) { if (!list) return undefined; for (var x = 0; x < list.length; x++) if (list[x][0] === k) return list[x][1]; return undefined; };
    var compareKeys = ['Name', 'Date of birth', 'UID used', 'Gender', 'Veteran', 'Disability', 'Household'];
    var card = function (title, list, otherList, rawRow, headers) {
      if (!list) return h('div', { class: 'rec' }, [h('h4', { text: title }), h('div', { class: 'none', text: i.code === '4b' ? 'Not in ' + o.labelB + '.' : i.code === '3' ? 'The household rule looks at this row only.' : 'No matching row.' })]);
      var dl = h('dl');
      list.forEach(function (f) {
        var ov = other(otherList, f[0]), diff = ov !== undefined && compareKeys.indexOf(f[0]) >= 0 && cmpKey(f[0], ov) !== cmpKey(f[0], f[1]);
        dl.appendChild(h('dt', { class: diff ? 'diff' : null, text: f[0] })); dl.appendChild(h('dd', { class: diff ? 'diff' : null, text: String(f[1]) }));
      });
      var all = h('details', { class: 'more', style: 'margin:0;padding:8px 12px;border-top:1px solid var(--apm-grey-200)' }, [h('summary', { text: 'All columns in the file' })]);
      var dl2 = h('dl', { style: 'margin-top:8px' });
      headers.forEach(function (hd, k) { dl2.appendChild(h('dt', { text: hd })); dl2.appendChild(h('dd', { text: showVal(rawRow[k]) || '' })); });
      all.appendChild(dl2);
      return h('div', { class: 'rec' }, [h('h4', { text: title }), dl, all]);
    };
    var A = S.files.A.table.headers, Bh = S.files.B ? S.files.B.table.headers : [];
    return h('div', { class: 'compare' }, [h('div', { class: 'grid2' }, [
      card(i.src ? o.labelA + ' row ' + i.src.row : o.labelA, left, right, i.src ? i.src.raw : [], A),
      card(i.tgt && i.code !== '3' ? (isB ? o.labelB : o.labelA) + ' row ' + i.tgt.row : (isB ? o.labelB : o.labelA), right, left, i.tgt ? i.tgt.raw : [], isB ? Bh : A)])]);
  }

  function tabPairs(body) {
    var R = S.result, v = S.view, d = R.dfmt;
    var conf = h('input', { type: 'number', min: 0, max: 100, value: v.pairMin == null ? R.options.minConfidence : v.pairMin, onchange: function () { v.pairMin = parseInt(conf.value, 10) || 0; v.page = {}; renderResults(); } });
    var kind = h('select', { onchange: function () { v.pairKind = kind.value; v.page = {}; renderResults(); } }, [h('option', { value: '', text: 'All' }), h('option', { value: 'Exact', text: 'Exact names', selected: v.pairKind === 'Exact' }), h('option', { value: 'Similar', text: 'Similar names', selected: v.pairKind === 'Similar' })]);
    filterBar(body, [h('label', { class: 'f' }, ['Lowest score', conf]), h('label', { class: 'f' }, ['Match', kind]), h('label', { class: 'f' }, ['Search', searchBox('qPairs', 'Row, name or UID')])]);
    body.appendChild(h('p', { class: 'small muted', text: 'Pairs of rows with the same or similar names. Score 100 = same name and date of birth. Pairs that score 0 are left out.' }));
    var min = v.pairMin == null ? R.options.minConfidence : v.pairMin;
    var rows = R.pairs.filter(function (p) { return p.confidence >= min && (!v.pairKind || p.matchType.indexOf(v.pairKind) === 0) && (!v.qPairs || has([p.a.row, p.b.row, p.a.name, p.b.name, p.a.uidResolved, p.b.uidResolved].join(' '), v.qPairs)); });
    if (!rows.length) { body.appendChild(h('div', { class: 'empty', text: 'No pairs at this score.' })); return; }
    var tb = table(body, ['Score', 'Match', 'Row', 'Name', 'DOB', 'UID', 'Row', 'Name', 'DOB', 'UID', 'Differs on']);
    var shown = Math.min(rows.length, (v.page && v.page.pairs) || PAGE);
    rows.slice(0, shown).forEach(function (p) {
      tb.appendChild(h('tr', null, [h('td', { class: 'nr', text: p.confidence }), h('td', { text: p.matchType }),
        h('td', { class: 'nr', text: p.a.row }), h('td', { text: p.a.name }), h('td', { text: d(p.a.dob) }), h('td', { text: p.a.uidResolved || '' }),
        h('td', { class: 'nr', text: p.b.row }), h('td', { text: p.b.name }), h('td', { text: d(p.b.dob) }), h('td', { text: p.b.uidResolved || '' }), h('td', { text: p.differences || '' })]));
    });
    pager(body, rows.length, shown, 'pairs');
  }

  function issueIndex() {
    var R = S.result;
    if (R.byRow) return R.byRow;
    var m = new Map();
    R.issues.forEach(function (i) { [i.src, i.tgt].forEach(function (r) { if (!r || !r.hasOwnProperty('uidResolved')) return; var e = m.get(r); if (!e) m.set(r, e = { n: 0, top: 9, codes: [] }); if (e.codes.indexOf(i.code) < 0) { e.codes.push(i.code); } e.n++; e.top = Math.min(e.top, i.priority); }); });
    return (R.byRow = m);
  }
  function tabRecords(body) {
    var R = S.result, v = S.view, d = R.dfmt, idx = issueIndex();
    var only = h('input', { type: 'checkbox', checked: v.onlyIssues !== false, onchange: function () { v.onlyIssues = only.checked; v.page = {}; renderResults(); } });
    filterBar(body, [h('label', { class: 'chk' }, [only, h('span', { text: 'Only rows with an issue' })]), h('label', { class: 'f' }, ['Search', searchBox('qRec', 'Row, name or UID')])]);
    var rows = R.A.filter(function (r) { return (v.onlyIssues === false || idx.has(r)) && (!v.qRec || has([r.row, r.name, r.uidEntered, r.uidResolved].join(' '), v.qRec)); });
    if (!rows.length) { body.appendChild(h('div', { class: 'empty', text: 'No rows to show.' })); return; }
    var tb = table(body, ['Row', 'Name', 'DOB', 'UID entered', 'UID used', 'How found', 'From row', 'Household', 'Overlaps rows', 'Issues', 'Top priority']);
    var shown = Math.min(rows.length, (v.page && v.page.records) || PAGE);
    rows.slice(0, shown).forEach(function (r) {
      var e = idx.get(r);
      tb.appendChild(h('tr', null, [h('td', { class: 'nr', text: r.row }), h('td', { text: r.name }), h('td', { text: d(r.dob) }), h('td', { text: r.uidEntered || '' }), h('td', { text: r.uidResolved || '' }),
        h('td', { text: r.method }), h('td', { class: 'nr', text: r.srcRow || '' }), h('td', { text: r.flagHousehold || '' }), h('td', { text: r.overlapRows || '' }),
        h('td', { text: e ? e.codes.join(', ') : '' }), h('td', null, [e ? h('span', { class: 'pri p' + e.top, text: e.top }) : null])]));
    });
    pager(body, rows.length, shown, 'records');
  }
  function tabRef(body) {
    var R = S.result, v = S.view, d = R.dfmt, o = R.options;
    var only = h('input', { type: 'checkbox', checked: v.onlyRefIssues !== false, onchange: function () { v.onlyRefIssues = only.checked; v.page = {}; renderResults(); } });
    filterBar(body, [h('label', { class: 'chk' }, [only, h('span', { text: 'Only rows that don’t match' })]), h('label', { class: 'f' }, ['Search', searchBox('qRef', 'Row, name or UID')])]);
    var rows = R.refRows.filter(function (x) { return (v.onlyRefIssues === false || x.status !== 'Match') && (!v.qRef || has([x.r.row, x.r.name, x.uid, x.status].join(' '), v.qRef)); });
    if (!rows.length) { body.appendChild(h('div', { class: 'empty', text: 'Every row matches ' + o.labelB + '.' })); return; }
    var tb = table(body, [o.labelA + ' row', 'Name', 'DOB', 'UID', 'In ' + o.labelB, o.labelB + ' row', o.labelB + ' name', o.labelB + ' DOB', 'Name', 'DOB', 'Status']);
    var shown = Math.min(rows.length, (v.page && v.page.ref) || PAGE);
    rows.slice(0, shown).forEach(function (x) {
      tb.appendChild(h('tr', null, [h('td', { class: 'nr', text: x.r.row }), h('td', { text: x.r.name }), h('td', { text: d(x.r.dob) }), h('td', { text: x.uid || '' }), h('td', { text: x.found || '' }),
        h('td', { class: 'nr', text: x.h ? x.h.row : '' }), h('td', { text: x.h ? x.h.client : '' }), h('td', { text: x.h ? d(x.h.dob) : '' }), h('td', { text: x.nameCheck || '' }), h('td', { text: x.dobCheck || '' }), h('td', { text: x.status })]));
    });
    pager(body, rows.length, shown, 'ref');
  }

  // ---------------------------------------------------------------- downloads
  function download(blob, name) {
    var url = URL.createObjectURL(blob), a = h('a', { href: url, download: name });
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(function () { URL.revokeObjectURL(url); }, 4000);
  }
  function stamp() { var t = S.result.ranAt, p = function (n) { return (n < 10 ? '0' : '') + n; }; return t.getFullYear() + '-' + p(t.getMonth() + 1) + '-' + p(t.getDate()); }
  function issuesAoA() {
    var R = S.result, o = R.options;
    return [['Issue', 'Priority', 'Priority group', 'Issue type', o.labelA + ' row', 'Compared with', 'Compared row', 'UID', 'Score', 'Detail']].concat(R.issues.map(function (i) {
      return [i.id, i.priority, i.group, i.type, i.srcRow, i.targetFile, i.tgtRow, i.uid, i.confidence, i.detail];
    }));
  }
  function sheet(aoa, widths) { var ws = XLSX.utils.aoa_to_sheet(aoa, { cellDates: true }); if (widths) ws['!cols'] = widths.map(function (w) { return { wch: w }; }); ws['!autofilter'] = { ref: XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: Math.max(0, aoa.length - 1), c: aoa[0].length - 1 } }) }; return ws; }
  function isoDate(n) { return n == null ? null : RC.fmtISO(n); }
  $('#dlXlsx').addEventListener('click', function () {
    var R = S.result, o = R.options, wb = XLSX.utils.book_new(), idx = issueIndex();
    XLSX.utils.book_append_sheet(wb, sheet(issuesAoA(), [7, 8, 34, 44, 10, 14, 12, 14, 7, 120]), 'Issues');
    XLSX.utils.book_append_sheet(wb, sheet([['Score', 'Match', 'Row', 'Name', 'DOB', 'UID', 'Row 2', 'Name 2', 'DOB 2', 'UID 2', 'Name score', 'DOB score', 'Differs on']].concat(R.pairs.map(function (p) {
      return [p.confidence, p.matchType, p.a.row, p.a.name, isoDate(p.a.dob), p.a.uidResolved, p.b.row, p.b.name, isoDate(p.b.dob), p.b.uidResolved, p.nameScore, p.dobScore, p.differences];
    })), [7, 26, 7, 24, 12, 14, 7, 24, 12, 14, 10, 10, 30]), 'Name pairs');
    var ha = S.files.A.table.headers, extra = ['ROW', 'UID_USED', 'UID_HOW_FOUND', 'UID_FROM_ROW', 'UID_MATCHING_ROWS', 'HOUSEHOLD_CHECK', 'OVERLAPPING_STAY_ROWS', 'ISSUE_TYPES', 'TOP_PRIORITY'];
    XLSX.utils.book_append_sheet(wb, sheet([extra.concat(ha)].concat(R.A.map(function (r) {
      var e = idx.get(r);
      return [r.row, r.uidResolved, r.method, r.srcRow, r.candRows, r.flagHousehold, r.overlapRows, e ? e.codes.join(', ') : null, e ? e.top : null].concat(ha.map(function (_, k) { return r.raw[k] == null ? null : r.raw[k]; }));
    }))), o.labelA.slice(0, 25) + ' rows');
    if (R.B) XLSX.utils.book_append_sheet(wb, sheet([[o.labelA + ' row', 'Name', 'DOB', 'UID', 'UID source', 'In ' + o.labelB, o.labelB + ' row', o.labelB + ' rows for UID', o.labelB + ' name', o.labelB + ' DOB', 'Name check', 'Name score', 'DOB check', 'UID score', o.labelB + ' rows overlapping the stay', 'Found by name', 'UIDs found by name', 'Row found by name', 'Score found by name', 'Other UIDs', 'Status']].concat(R.refRows.map(function (x) {
      return [x.r.row, x.r.name, isoDate(x.r.dob), x.uid, x.uid ? (x.r.uidEntered ? 'Entered' : 'Filled in from row ' + x.r.srcRow) : null, x.found, x.h ? x.h.row : null, x.uidRows.slice(0, 20).join(', ') || null, x.h ? x.h.client : null, x.h ? isoDate(x.h.dob) : null,
        x.nameCheck, x.nameScore, x.dobCheck, x.uidConfidence, x.stayRows.slice(0, 20).join(', ') || null, x.matchMethod, x.matchUIDs, x.matchRec ? x.matchRec.row : null, x.matchConfidence, x.otherUIDs, x.status];
    }))), ('Compared with ' + o.labelB).slice(0, 31));
    XLSX.utils.book_append_sheet(wb, sheet([['Setting', 'Value'], ['Checked on', S.result.ranAt.toLocaleString('en-AU')], [o.labelA + ' file', S.files.A.name + ' / ' + S.files.A.sheet], [o.labelB + ' file', S.files.B ? S.files.B.name + ' / ' + S.files.B.sheet : 'none'],
      ['Lowest name score flagged', o.minConfidence], ['Same name, unrelated DOBs more than this many years apart: score halved', o.maxDobYears || 'off'], ['Dates', o.dayFirst ? 'Day first' : 'Month first'], ['Only-in-reference date range', o.onlyInBWindow ? 'Within the records file’s dates' : 'All dates'],
      ['Checks turned off', Object.keys(o.checks).join(', ') || 'none'], ['Score', 'Name similarity above 0.75 scaled to 0-100, multiplied by 60% (DOB unrelated) to 100% (same DOB)']], [30, 80]), 'About');
    XLSX.writeFile(wb, 'record-check-results-' + stamp() + '.xlsx', { compression: true });
  });
  $('#dlCsv').addEventListener('click', function () {
    var csv = XLSX.utils.sheet_to_csv(XLSX.utils.aoa_to_sheet(issuesAoA()));
    download(new Blob(['﻿' + csv], { type: 'text/csv;charset=utf-8' }), 'record-check-issues-' + stamp() + '.csv');
  });

  // ---------------------------------------------------------------- state -> page
  function refresh() {
    var hasA = !!S.files.A;
    $('#s2').classList.toggle('locked', !hasA);
    $('#mapBWrap').classList.toggle('hidden', !S.files.B);
    buildMap('A'); buildMap('B');
    var probs = hasA ? mapProblems() : [], stop = probs.some(blocking);
    var mm = clear($('#mapMsg'));
    if (hasA && (S.files.A.mapFrom === 'saved' || (S.files.B && S.files.B.mapFrom === 'saved'))) mm.appendChild(h('div', { class: 'msg' }, [h('p', { text: 'Column choices from last time were used where the headings match.' })]));
    probs.forEach(function (p) { mm.appendChild(h('div', { class: 'msg ' + (blocking(p) ? 'err' : 'warn') }, [h('p', { text: p })])); });
    $('#s3').classList.toggle('locked', !hasA || stop);
    $$('[data-code]').forEach(function (cb) { var c = CHECKS.filter(function (x) { return x[0] === cb.getAttribute('data-code'); })[0]; cb.closest('label').classList.toggle('muted', c[2] === 'B' && !S.files.B); });
    var have = !!S.result;
    $('#s4').classList.toggle('locked', !have);
    $('#results').classList.toggle('hidden', !have);
    $('#resultsEmpty').classList.toggle('hidden', have);
    if (have) renderResults();
  }
  refresh();
  window.__RC_STATE = S;   // for the browser checks in tests/
})();
