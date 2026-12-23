(function () {
  'use strict';
  window.RB = window.RB || {};
  var data = null;
  var servers = [];
  var FIELDS = ['role', 'hostname', 'fqdn', 'ip', 'site', 'side', 'version', 'newHostname', 'newIp'];
  var FIELD_LABELS = { role: 'Role', hostname: 'Hostname', fqdn: 'FQDN', ip: 'IP', site: 'Site', side: 'Side', version: 'Version', newHostname: 'New hostname', newIp: 'New IP' };
  var parseToken = 0;
  var mp = null; // mapper state in memory only: { sheets, idx, mapping }. Never saved.
  var MONO = { hostname: 1, fqdn: 1, ip: 1, newHostname: 1, newIp: 1 };
  var TEXT_IDS = ['customer', 'current', 'target', 'window', 'approver', 'rollbackOwner', 'testNumbers', 'domain', 'sideASite', 'sideBSite'];

  function $(id) { return document.getElementById(id); }
  function el(tag, attrs, text) {
    var e = document.createElement(tag);
    if (attrs) Object.keys(attrs).forEach(function (k) { e.setAttribute(k, attrs[k]); });
    if (text != null) e.textContent = text;
    return e;
  }
  // Render text with <Placeholder> pieces in red, safely (no innerHTML).
  function phText(parent, text) {
    String(text == null ? '' : text).split(/(<[^<>]+>)/).forEach(function (part) {
      if (!part) return;
      if (/^<[^<>]+>$/.test(part)) parent.appendChild(el('span', { 'class': 'ph' }, part));
      else parent.appendChild(document.createTextNode(part));
    });
  }
  function setStatus(msg, kind) {
    var s = $('status');
    s.textContent = '';
    if (!msg) return;
    var d = el('div', { 'class': 'alert alert-' + (kind || 'ok') }, msg);
    if (kind === 'error') d.setAttribute('role', 'alert');
    s.appendChild(d);
  }

  function fatal(msg) {
    var f = $('fatal');
    f.textContent = msg;
    f.hidden = false;
  }

  // ---------- build choice controls ----------
  function buildChoices(containerId, items, type, name, checkedFirst) {
    var c = $(containerId);
    c.textContent = '';
    items.forEach(function (it, i) {
      var lab = el('label', { 'class': 'choice' });
      var inp = el('input', { type: type, name: name, value: it.id });
      if (checkedFirst && i === 0) inp.checked = true;
      lab.appendChild(inp);
      lab.appendChild(document.createTextNode(' ' + it.label));
      c.appendChild(lab);
    });
  }
  function buildComponents(items) {
    var c = $('components');
    c.textContent = '';
    var groups = [];
    items.forEach(function (it) {
      var g = it.group || 'Components';
      var found = groups.filter(function (x) { return x.name === g; })[0];
      if (!found) { found = { name: g, items: [] }; groups.push(found); }
      found.items.push(it);
    });
    groups.forEach(function (g, gi) {
      var box = el('div', { 'class': 'comp-group' });
      var head = el('label', { 'class': 'choice comp-group-head' });
      var gi_ = el('input', { type: 'checkbox', 'data-group': String(gi) });
      head.appendChild(gi_);
      head.appendChild(document.createTextNode(' ' + g.name));
      box.appendChild(head);
      var list = el('div', { 'class': 'choices' });
      g.items.forEach(function (it) {
        var lab = el('label', { 'class': 'choice' });
        var inp = el('input', { type: 'checkbox', name: 'components', value: it.id, 'data-group': String(gi) });
        lab.appendChild(inp);
        lab.appendChild(document.createTextNode(' ' + it.label));
        list.appendChild(lab);
      });
      box.appendChild(list);
      c.appendChild(box);
    });
  }
  function buildOwners(sections) {
    var c = $('owners');
    c.textContent = '';
    sections.forEach(function (s) {
      if (s.ownerFrom) return;
      var id = 'owner-' + s.num;
      var f = el('div', { 'class': 'field' });
      f.appendChild(el('label', { 'for': id }, s.num + '. ' + s.title));
      f.appendChild(el('input', { id: id, type: 'text', 'data-owner': String(s.num) }));
      c.appendChild(f);
    });
  }
  function ownerValues() {
    var o = {};
    Array.prototype.forEach.call(document.querySelectorAll('input[data-owner]'), function (i) { o[i.getAttribute('data-owner')] = i.value.trim(); });
    return o;
  }
  function syncComponentBoxes() {
    var boxes = document.querySelectorAll('input[name="components"]');
    var checked = document.querySelectorAll('input[name="components"]:checked');
    $('compAll').checked = boxes.length > 0 && checked.length === boxes.length;
    Array.prototype.forEach.call(document.querySelectorAll('input[data-group]:not([name])'), function (gb) {
      var mine = document.querySelectorAll('input[name="components"][data-group="' + gb.getAttribute('data-group') + '"]');
      var on = document.querySelectorAll('input[name="components"][data-group="' + gb.getAttribute('data-group') + '"]:checked');
      gb.checked = mine.length > 0 && on.length === mine.length;
      gb.indeterminate = on.length > 0 && on.length < mine.length;
    });
  }
  function checkedValues(name) {
    return Array.prototype.slice.call(document.querySelectorAll('input[name="' + name + '"]:checked')).map(function (i) { return i.value; });
  }
  function radioValue(name) {
    var r = document.querySelector('input[name="' + name + '"]:checked');
    return r ? r.value : '';
  }
  function setChecked(name, values) {
    Array.prototype.forEach.call(document.querySelectorAll('input[name="' + name + '"]'), function (i) {
      i.checked = values.indexOf(i.value) >= 0;
    });
  }

  // ---------- server table ----------
  function blankServer() {
    var s = {};
    FIELDS.forEach(function (f) { s[f] = ''; });
    return s;
  }
  function renderTable() {
    var tb = $('serverTable').querySelector('tbody');
    tb.textContent = '';
    updateNewCols();
    servers.forEach(function (s, i) {
      var tr = el('tr');
      tr.appendChild(el('td', { 'class': 'n' }, String(i + 1)));
      FIELDS.forEach(function (f) {
        var td = el('td', (f === 'newHostname' || f === 'newIp') ? { 'class': 'col-new' } : null);
        var inp = el('input', { type: 'text', value: s[f] || '', 'aria-label': FIELD_LABELS[f] + ' for server ' + (i + 1) });
        if (MONO[f]) inp.className = 'mono';
        inp.addEventListener('input', function () { s[f] = inp.value; refresh(); });
        td.appendChild(inp);
        tr.appendChild(td);
      });
      var td = el('td');
      var b = el('button', { type: 'button', 'class': 'btn secondary', 'aria-label': 'Remove server ' + (i + 1) }, 'Remove');
      b.addEventListener('click', function () {
        servers.splice(i, 1);
        renderTable();
        var btns = $('serverTable').querySelectorAll('tbody button');
        var next = btns[i] || btns[i - 1] || $('addRow');
        next.focus();
        announce('Server removed. ' + servers.length + (servers.length === 1 ? ' server' : ' servers') + '.');
        refresh();
      });
      td.appendChild(b);
      tr.appendChild(td);
      tb.appendChild(tr);
    });
  }
  function updateNewCols() {
    var inPlace = radioValue('upgradeType') === 'in_place';
    var t = $('serverTable');
    if (t) t.classList.toggle('hide-new', inPlace);
    var hp = $('newColsHelp');
    if (hp) hp.textContent = inPlace ? 'In place upgrade: servers keep their names and IPs, so the new hostname and new IP columns are hidden.' : 'The New hostname and New IP columns are used for new build and mixed upgrades.';
  }
  function announce(msg) { var l = $('tableLive'); if (l) l.textContent = msg; }
  function setMode(mode) {
    var r = document.querySelector('input[name="serverMode"][value="' + mode + '"]');
    if (r) r.checked = true;
    $('panel-upload').hidden = mode !== 'upload';
    $('panel-paste').hidden = mode !== 'paste';
    $('panel-table').hidden = mode !== 'table';
    $('panel-none').hidden = mode !== 'none';
    $('mapper').hidden = !(mp && (mode === 'upload' || mode === 'paste'));
    updateNewCols();
    $('noneNote').hidden = !(mode === 'none' && $('parseMsg').childNodes.length > 0);
    refresh();
  }

  // ---------- gather inputs ----------
  function gatherInputs() {
    var inp = {};
    TEXT_IDS.forEach(function (id) { inp[id] = $(id).value.trim(); });
    inp.owners = ownerValues();
    inp.sideALabel = inp.sideASite;
    inp.sideBLabel = inp.sideBSite;
    inp.upgradeType = radioValue('upgradeType');
    inp.components = checkedValues('components');
    inp.integrations = checkedValues('integrations');
    inp.outputFormat = radioValue('outputFormat') || 'both';
    var mode = radioValue('serverMode');
    inp.servers = mode === 'none' ? [] : servers.filter(function (s) {
      return FIELDS.some(function (f) { return (s[f] || '').trim() !== ''; });
    }).map(function (s, i) {
      var o = { n: String(i + 1) };
      FIELDS.forEach(function (f) { o[f] = (s[f] || '').trim(); });
      return o;
    });
    return inp;
  }

  // ---------- keep entries across a refresh (this browser tab only) ----------
  var STORE_KEY = 'rb-runbook-state-v1';
  var saveTimer = null;
  function storeGet() {
    try { return window.sessionStorage.getItem(STORE_KEY); } catch (e) { return null; }
  }
  function storeSet(v) {
    try { if (v === null) window.sessionStorage.removeItem(STORE_KEY); else window.sessionStorage.setItem(STORE_KEY, v); } catch (e) { /* storage blocked: ignore */ }
  }
  function saveState() {
    if (!data) return;
    var st = { v: 1, text: {}, upgradeType: radioValue('upgradeType'), components: checkedValues('components'),
      integrations: checkedValues('integrations'), outputFormat: radioValue('outputFormat'),
      serverMode: radioValue('serverMode'), servers: servers };
    TEXT_IDS.forEach(function (id) { st.text[id] = $(id).value; });
    st.owners = ownerValues();
    storeSet(JSON.stringify(st));
  }
  function scheduleSave() {
    clearTimeout(saveTimer);
    saveTimer = setTimeout(saveState, 200);
  }
  function restoreState() {
    var raw = storeGet();
    if (!raw) return false;
    var st;
    try { st = JSON.parse(raw); } catch (e) { return false; }
    if (!st || st.v !== 1) return false;
    TEXT_IDS.forEach(function (id) { if (st.text && typeof st.text[id] === 'string') $(id).value = st.text[id]; });
    Array.prototype.forEach.call(document.querySelectorAll('input[data-owner]'), function (i) { var v = (st.owners || {})[i.getAttribute('data-owner')]; if (typeof v === 'string') i.value = v; });
    var r = st.upgradeType && document.querySelector('input[name="upgradeType"][value="' + st.upgradeType + '"]');
    if (r) r.checked = true;
    setChecked('components', st.components || []);
    syncComponentBoxes();
    setChecked('integrations', st.integrations || []);
    var o = st.outputFormat && document.querySelector('input[name="outputFormat"][value="' + st.outputFormat + '"]');
    if (o) o.checked = true;
    if (Array.isArray(st.servers)) {
      servers = st.servers.map(function (s) { var x = blankServer(); FIELDS.forEach(function (k) { x[k] = typeof s[k] === 'string' ? s[k] : ''; }); return x; });
      renderTable();
    }
    setMode(st.serverMode === 'table' || st.serverMode === 'none' || st.serverMode === 'paste' ? st.serverMode : (servers.length ? 'table' : 'upload'));
    return true;
  }

  // ---------- open items preview ----------
  var timer = null;
  function refresh() {
    updateNewCols();
    scheduleSave();
    clearTimeout(timer);
    timer = setTimeout(renderOpen, 150);
  }
  function renderOpen() {
    var ul = $('openList');
    ul.textContent = '';
    if (!data || !window.RB.buildModel) return;
    try {
      var m = window.RB.buildModel(gatherInputs(), data);
      if (!m.openItems.length) { ul.appendChild(el('li', null, 'No open items. Everything has a value.')); return; }
      m.openItems.forEach(function (o) {
        var li = el('li');
        li.appendChild(el('strong', null, o.item + ': '));
        phText(li, o.value);
        if (o.owner) { li.appendChild(document.createTextNode(' (owner: ')); phText(li, o.owner); li.appendChild(document.createTextNode(')')); }
        ul.appendChild(li);
      });
    } catch (e) {
      ul.appendChild(el('li', null, 'Preview unavailable: ' + e.message));
    }
  }

  // ---------- upload ----------
  function listAlert(kind, title, items) {
    var d = el('div', { 'class': 'alert alert-' + kind });
    if (kind === 'error') d.setAttribute('role', 'alert');
    d.appendChild(el('strong', null, title));
    var ul = el('ul');
    items.forEach(function (t) { ul.appendChild(el('li', null, t)); });
    d.appendChild(ul);
    return d;
  }
  var MAP_OPTIONS = [['ignore', 'Ignore'], ['hostname', 'Hostname'], ['fqdn', 'FQDN'], ['ip', 'IP address'], ['role', 'Role'], ['site', 'Site'], ['side', 'Side (A or B)'], ['version', 'Version'], ['newHostname', 'New hostname'], ['newIp', 'New IP'], ['domain', 'Domain'], ['descr', 'Description'], ['ip2', 'Second IP (not used)']];
  var MAP_LABELS = {};
  MAP_OPTIONS.forEach(function (o) { MAP_LABELS[o[0]] = o[1]; });
  var PREFS_KEY = 'rb-mapping-prefs-v1';
  var LOCK_NOTE = 'Locked to Ignore. This looks like a password, key, token or SNMP string and is never read.';

  function onFile(ev) {
    var f = ev.target.files && ev.target.files[0];
    $('parseMsg').textContent = '';
    if (!f) return;
    ev.target.value = '';
    handleRead(window.RB.readGrids ? window.RB.readGrids(f, 'file') : null, f.name);
  }
  function onReadPaste() {
    var ta = $('pasteText');
    var text = ta.value;
    $('parseMsg').textContent = '';
    if (!text.trim()) {
      $('parseMsg').appendChild(el('div', { 'class': 'alert alert-error', role: 'alert' }, 'Paste some cells first, then press Read pasted cells.'));
      ta.focus();
      return;
    }
    handleRead(window.RB.readGrids ? window.RB.readGrids(text, 'paste') : null, 'pasted cells', function () { ta.value = ''; });
  }
  function handleRead(promise, label, onOk) {
    var box = $('parseMsg');
    var token = ++parseToken;
    if (!promise) { box.appendChild(el('div', { 'class': 'alert alert-error' }, 'The worksheet parser did not load.')); return; }
    box.appendChild(el('div', { 'class': 'alert alert-ok' }, 'Reading ' + label + ' ...'));
    promise.then(function (rg) {
      if (token !== parseToken) return;
      box.textContent = '';
      var warns = rg.warnings || [];
      if (warns.length) box.appendChild(listAlert('error', 'Warnings. Read these before continuing.', warns));
      var usable = (rg.sheets || []).filter(function (s) { return s.grid.some(function (r) { return r.some(function (c) { return c !== ''; }); }); });
      if (!usable.length) {
        mp = null;
        $('mapper').hidden = true;
        box.appendChild(el('div', { 'class': 'alert alert-error', role: 'alert' }, 'No cells were found. You can add servers in the table instead.'));
        return;
      }
      if (onOk) onOk();
      openMapper(usable);
      box.appendChild(el('div', { 'class': 'alert alert-ok' }, 'Read ' + label + '. Check how it was read below, then press Use these servers.'));
    }, function (err) {
      if (token !== parseToken) return;
      box.textContent = '';
      box.appendChild(el('div', { 'class': 'alert alert-error' }, 'Could not read the file: ' + (err && err.message ? err.message : err)));
    });
  }

  // ---------- mapper ----------
  function mapGrid() { return mp.sheets[mp.idx].grid; }
  function mapWidth(grid) {
    var w = 0;
    grid.forEach(function (r) { if (r.length > w) w = r.length; });
    return w;
  }
  function colLetter(i) {
    var s = '';
    i = i + 1;
    while (i > 0) { var m = (i - 1) % 26; s = String.fromCharCode(65 + m) + s; i = Math.floor((i - 1) / 26); }
    return s;
  }
  function loadPrefs() {
    try { var p = JSON.parse(window.sessionStorage.getItem(PREFS_KEY) || 'null'); return p && p.v === 1 ? p : null; } catch (e) { return null; }
  }
  function savePrefs(m) {
    // Only the choices are kept: layout, numbers, field keys. Never any cell text.
    try { window.sessionStorage.setItem(PREFS_KEY, JSON.stringify({ v: 1, layout: m.layout, headerRow: m.headerRow, labelCol: m.labelCol, sectionMode: m.sectionMode, keepNoHost: !!m.keepNoHost, foldRows: !!m.foldRows, sideFromRole: !!m.sideFromRole, newRows: m.newRows, fields: m.fields })); } catch (e) { /* ignore */ }
  }
  function enforceLocks(m) {
    var sec = window.RB.secretIndexes(mapGrid(), m);
    Object.keys(sec.cols).forEach(function (c) { m.fields[c] = 'ignore'; });
    Object.keys(sec.rows).forEach(function (r) { m.fields[r] = 'ignore'; });
  }
  function guessForSheet() {
    var grid = mapGrid();
    var m = window.RB.guessMapping(grid);
    var p = m.confidence === 'low' ? loadPrefs() : null;
    if (p && (p.layout === 'rows' || p.layout === 'cols') && p.fields && typeof p.fields === 'object') {
      var okNum = function (n, max) { return typeof n === 'number' && n >= 0 && n < max; };
      if (okNum(p.headerRow, grid.length) && okNum(p.labelCol, Math.max(mapWidth(grid), 1))) {
        m.layout = p.layout; m.headerRow = p.headerRow; m.labelCol = p.labelCol;
        m.sectionMode = (p.sectionMode === 'site' || p.sectionMode === 'role') ? p.sectionMode : 'ignore';
        if (typeof p.keepNoHost === 'boolean') m.keepNoHost = p.keepNoHost;
        if (typeof p.foldRows === 'boolean') m.foldRows = p.foldRows;
        if (typeof p.sideFromRole === 'boolean') m.sideFromRole = p.sideFromRole;
        m.newRows = (p.newRows === 'ignore' || p.newRows === 'asis') ? p.newRows : 'fold';
        m.fields = {};
        Object.keys(p.fields).forEach(function (k) {
          if (/^\d{1,3}$/.test(k) && window.RB.FIELD_KEYS.indexOf(p.fields[k]) >= 0) m.fields[k] = p.fields[k];
        });
        enforceLocks(m);
        m.fromPrefs = true;
      }
    }
    mp.mapping = m;
  }
  function openMapper(sheets) {
    mp = { sheets: sheets, idx: window.RB.bestSheetIndex(sheets), mapping: null };
    var sel = $('mapSheet');
    sel.textContent = '';
    sheets.forEach(function (s, i) {
      var o = el('option', { value: String(i) }, s.name + (i === mp.idx ? ' (best match)' : ''));
      sel.appendChild(o);
    });
    sel.value = String(mp.idx);
    $('mapSheetField').hidden = sheets.length < 2;
    guessForSheet();
    $('mapper').hidden = false;
    renderMapper();
    $('mapper-h').focus();
  }
  function renderMapper() {
    var m = mp.mapping, grid = mapGrid();
    var rows = m.layout !== 'cols';
    Array.prototype.forEach.call(document.querySelectorAll('input[name="mapLayout"]'), function (r) { r.checked = r.value === m.layout; });
    Array.prototype.forEach.call(document.querySelectorAll('input[name="mapSection"]'), function (r) { r.checked = r.value === m.sectionMode; });
    $('mapHeaderLabel').textContent = rows ? 'Header row number' : 'Label column number';
    var num = $('mapHeader');
    num.max = String(rows ? Math.max(grid.length, 1) : Math.max(mapWidth(grid), 1));
    num.value = String((rows ? m.headerRow : m.labelCol) + 1);
    $('mapHeaderHelp').textContent = rows ? 'Count like Excel: 1 is the first row. Press Enter or Tab to apply.' : 'Count like Excel: 1 is the first column, A. Press Enter or Tab to apply.';
    Array.prototype.forEach.call(document.querySelectorAll('input[name="mapNew"]'), function (r) { r.checked = r.value === (m.newRows || 'fold'); });
    $('mapSectionField').hidden = !rows;
    $('mapOptsField').hidden = !rows;
    $('mapKeep').checked = !!m.keepNoHost;
    $('mapFold').checked = !!m.foldRows;
    $('mapSideRole').checked = !!m.sideFromRole;
    $('mapColsLegend').textContent = (rows ? 'What each column holds' : 'What each row label holds');
    var low = $('mapLow');
    low.hidden = m.confidence !== 'low';
    low.textContent = m.fromPrefs ? 'The automatic guess is uncertain for this sheet, so your last choices from this tab were used. Check every dropdown carefully.' : 'The automatic guess is uncertain for this sheet. Check every dropdown carefully.';
    renderMapFields();
    renderPreview();
  }
  function shortLabel(s) {
    s = String(s || '');
    return s.length > 40 ? s.slice(0, 37) + '...' : s;
  }
  function renderMapFields() {
    var m = mp.mapping, grid = mapGrid(), mg = window.RB.maskGrid(grid, m), sec = window.RB.secretIndexes(grid, m);
    var box = $('mapCols');
    box.textContent = '';
    var rows = m.layout !== 'cols';
    var items = [];
    var i, w = mapWidth(grid);
    if (rows) {
      for (i = 0; i < w; i++) {
        var lab = (mg[m.headerRow] || [])[i] || '';
        var has = lab !== '';
        for (var r = m.headerRow + 1; r < mg.length && !has; r++) if ((mg[r] || [])[i]) has = true;
        if (has) items.push({ idx: i, text: 'Column ' + colLetter(i) + ': ' + (lab ? shortLabel(lab) : '(no header)'), locked: !!sec.cols[i] });
      }
    } else {
      for (i = 0; i < grid.length; i++) {
        var l2 = (mg[i] || [])[m.labelCol] || '';
        if (l2) items.push({ idx: i, text: 'Row ' + (i + 1) + ': ' + shortLabel(l2), locked: !!sec.rows[i] });
      }
    }
    if (!items.length) box.appendChild(el('p', { 'class': 'help' }, rows ? 'No columns found. Check the header row number.' : 'No row labels found. Check the label column number.'));
    $('mapColsLegend').textContent = (rows ? 'What each column holds' : 'What each row label holds') + ' (' + items.length + ' to check)';
    items.forEach(function (it) {
      var d = el('div', { 'class': 'map-col' });
      var id = 'mapf-' + it.idx;
      d.appendChild(el('label', { 'for': id }, it.text + (it.locked ? ' (locked, ignored)' : '')));
      var sel = el('select', { id: id });
      MAP_OPTIONS.forEach(function (o) { sel.appendChild(el('option', { value: o[0] }, o[1])); });
      sel.value = m.fields[it.idx] && MAP_LABELS[m.fields[it.idx]] ? m.fields[it.idx] : 'ignore';
      if (it.locked) {
        sel.value = 'ignore';
        sel.disabled = true;
        sel.setAttribute('aria-describedby', id + '-lock');
      }
      sel.addEventListener('change', function () {
        m.fields[it.idx] = sel.value;
        mp.touched = true;
        mp.resetNote = '';
        renderPreview();
      });
      d.appendChild(sel);
      if (it.locked) d.appendChild(el('p', { 'class': 'lock', id: id + '-lock' }, LOCK_NOTE));
      box.appendChild(d);
    });
  }
  var SECTION_TEXT = { ignore: 'ignored', site: 'used as Site', role: 'used as Role group' };
  function renderPreview() {
    var m = mp.mapping, grid = mapGrid(), mg = window.RB.maskGrid(grid, m);
    var res = window.RB.applyMapping(grid, m), kinds = res.rowKinds || {}, info = res.info || {};
    var table = $('mapPreview'), thead = table.querySelector('thead'), tbody = table.querySelector('tbody');
    thead.textContent = '';
    tbody.textContent = '';
    var shown = 0, cols = [], i;
    var hr = el('tr');
    function fieldOf(idx) { var f = m.fields[idx]; return f && MAP_LABELS[f] ? f : 'ignore'; }
    function srcOf(idx) {
      if (m.layout === 'cols') return 'Row ' + (idx + 1) + ((mg[idx] || [])[m.labelCol] ? ': ' + shortLabel(mg[idx][m.labelCol]) : '');
      return 'Column ' + colLetter(idx) + ((mg[m.headerRow] || [])[idx] ? ': ' + shortLabel(mg[m.headerRow][idx]) : '');
    }
    function addTh(idx) {
      var f = fieldOf(idx);
      hr.appendChild(el('th', { scope: 'col', 'class': f === 'ignore' ? 'ign' : '' }, (f === 'ignore' ? 'Ignored' : MAP_LABELS[f]) + ' (' + srcOf(idx) + ')'));
    }
    function addTd(tr, v, f) {
      var td = el('td', { 'class': v === '[hidden]' ? 'sec' : (f === 'ignore' ? 'ign' : '') }, v);
      tr.appendChild(td);
    }
    if (m.layout === 'cols') {
      var lrows = [];
      for (i = 0; i < grid.length; i++) if ((mg[i] || [])[m.labelCol]) lrows.push(i);
      lrows.forEach(addTh);
      var w = mapWidth(grid);
      for (var c = m.labelCol + 1; c < w && shown < 8; c++) {
        var any = lrows.some(function (r) { return (mg[r] || [])[c]; });
        if (!any) continue;
        var tr = el('tr');
        lrows.forEach(function (r) { addTd(tr, (mg[r] || [])[c] || '', fieldOf(r)); });
        tbody.appendChild(tr);
        shown++;
      }
      cols = lrows;
    } else {
      var w2 = mapWidth(grid), hdrRow = mg[m.headerRow] || [];
      for (i = 0; i < w2; i++) {
        var has = !!hdrRow[i] || fieldOf(i) !== 'ignore';
        if (has) cols.push(i);
      }
      cols.forEach(addTh);
      var span = String(Math.max(cols.length, 1));
      for (var r2 = m.headerRow + 1; r2 < grid.length && shown < 8; r2++) {
        if (!mg[r2] || !mg[r2].some(function (x) { return x !== ''; })) continue;
        var kind = kinds[r2];
        var tr2 = el('tr');
        if (kind === 'heading') {
          var txt = mg[r2].filter(function (x) { return x !== ''; })[0] || '';
          tr2.appendChild(el('td', { 'class': 'heading', colspan: span }, 'Section heading (' + SECTION_TEXT[m.sectionMode] + '): ' + txt));
        } else if (kind === 'block') {
          tr2.appendChild(el('td', { 'class': 'sec', colspan: span }, 'Credential labels or values [hidden]. This row is not read.'));
          shown++;
        } else if (kind === 'newfolded' || kind === 'newignored') {
          tr2.appendChild(el('td', { 'class': 'fold', colspan: span }, kind === 'newfolded' ? 'Under a New heading: used as New hostname and New IP of a current server' : 'Under a New heading: ignored'));
          shown++;
        } else if (kind === 'folded') {
          tr2.appendChild(el('td', { 'class': 'fold', colspan: span }, 'Folded into the server above (no hostname, extra IP not used)'));
          shown++;
        } else {
          cols.forEach(function (ci) { addTd(tr2, mg[r2][ci] || '', fieldOf(ci)); });
          shown++;
        }
        tbody.appendChild(tr2);
      }
    }
    thead.appendChild(hr);
    if (!tbody.childNodes.length) {
      var e = el('tr');
      e.appendChild(el('td', { colspan: String(Math.max(cols.length, 1)) }, 'No data rows found with these choices.'));
      tbody.appendChild(e);
    }
    var notes = [];
    if (info.folded) notes.push(info.folded + (info.folded === 1 ? ' row' : ' rows') + ' with no hostname but an IP ' + (info.folded === 1 ? 'was' : 'were') + ' folded into the server above.');
    if (info.kept) notes.push(info.kept + (info.kept === 1 ? ' server is' : ' servers are') + ' kept without a hostname and will show red placeholders.');
    if (info.blocks) notes.push(info.blocks + (info.blocks === 1 ? ' row' : ' rows') + ' of credential labels or values ' + (info.blocks === 1 ? 'was' : 'were') + ' hidden and not read.');
    if (info.newFolded) notes.push(info.newFolded + (info.newFolded === 1 ? ' row' : ' rows') + ' under a New heading filled New hostname and New IP.');
    (info.dupFields || []).forEach(function (d) { notes.push(d); });
    var countText = res.servers.length + (res.servers.length === 1 ? ' server' : ' servers') + ' will be used with these choices.';
    notes.push(countText);
    if (mp.resetNote) notes.push(mp.resetNote);
    $('mapNote').textContent = notes.join(' ');
    $('mapNewField').hidden = !info.newHeading;
    var nl = $('mapNotList');
    var warn = res.servers.length < 2 ? window.RB.SHEET_WARNING : '';
    nl.hidden = !warn;
    nl.textContent = warn;
    $('mapSheetField').classList.toggle('prominent', !!warn);
    $('mapLive').textContent = 'Preview updated. ' + countText + ' ' + shown + (shown === 1 ? ' row' : ' rows') + ' shown.' + (warn ? ' ' + warn : '') + (mp.resetNote ? ' ' + mp.resetNote : '');
  }
  var RESET_TEXT = 'Your dropdown choices were reset to the new automatic guess.';
  function reguess(force) {
    var wasTouched = !!mp.touched;
    var m = window.RB.guessMapping(mapGrid(), force);
    mp.mapping = m;
    mp.touched = false;
    mp.resetNote = wasTouched ? RESET_TEXT : '';
    renderMapper();
  }
  function onMapHeader() {
    var grid = mapGrid(), m = mp.mapping, rows = m.layout !== 'cols';
    var max = rows ? grid.length : mapWidth(grid);
    var n = parseInt($('mapHeader').value, 10);
    if (n === (rows ? m.headerRow : m.labelCol) + 1) return;
    if (!(n >= 1 && n <= max)) { $('mapHeader').value = String((rows ? m.headerRow : m.labelCol) + 1); $('mapLive').textContent = 'Enter a number from 1 to ' + max + '.'; return; }
    reguess(rows ? { layout: 'rows', headerRow: n - 1 } : { layout: 'cols', labelCol: n - 1 });
  }
  function useServers() {
    var grid = mapGrid(), m = mp.mapping;
    enforceLocks(m);
    var r = window.RB.applyMapping(grid, m);
    var box = $('parseMsg'), useMsg = $('mapUseMsg');
    useMsg.textContent = '';
    box.textContent = '';
    var warns = r.warnings || [], gaps = r.gaps || [];
    if (warns.length) box.appendChild(listAlert('error', 'Warnings. Read these before continuing.', warns));
    if (gaps.length) box.appendChild(listAlert('warn', 'Gaps (these stay as placeholders)', gaps));
    if (!r.servers.length) {
      useMsg.appendChild(el('div', { 'class': 'alert alert-error' }, 'No servers were read with these choices. Set one column to Hostname and check the header row, then try again.'));
      useMsg.focus();
      return;
    }
    savePrefs(m);
    servers = r.servers.map(function (s) { var o = blankServer(); FIELDS.forEach(function (k) { o[k] = s[k] || ''; }); return o; });
    if (r.domain && !$('domain').value.trim()) $('domain').value = r.domain;
    box.appendChild(el('div', { 'class': 'alert alert-ok' }, 'Using ' + servers.length + (servers.length === 1 ? ' server' : ' servers') + ' from sheet "' + mp.sheets[mp.idx].name + '". ' + warns.length + (warns.length === 1 ? ' warning' : ' warnings') + ' and ' + gaps.length + (gaps.length === 1 ? ' gap' : ' gaps') + ' to read above. Review the table below and fix any cell.'));
    renderTable();
    setMode('table');
    box.focus();
  }
  function initMapper() {
    $('mapSheet').addEventListener('change', function () {
      var wasTouched = !!mp.touched;
      mp.idx = parseInt($('mapSheet').value, 10) || 0;
      guessForSheet();
      mp.touched = false;
      mp.resetNote = wasTouched ? RESET_TEXT : '';
      renderMapper();
    });
    Array.prototype.forEach.call(document.querySelectorAll('input[name="mapLayout"]'), function (r) {
      r.addEventListener('change', function () { if (r.checked && mp) reguess({ layout: r.value }); });
    });
    Array.prototype.forEach.call(document.querySelectorAll('input[name="mapSection"]'), function (r) {
      r.addEventListener('change', function () { if (r.checked && mp) { mp.mapping.sectionMode = r.value; renderPreview(); } });
    });
    [['mapKeep', 'keepNoHost'], ['mapFold', 'foldRows'], ['mapSideRole', 'sideFromRole']].forEach(function (pair) {
      $(pair[0]).addEventListener('change', function () { if (mp) { mp.mapping[pair[1]] = $(pair[0]).checked; renderPreview(); } });
    });
    // Apply on Enter or when the field loses focus, not on every spinner step.
    $('mapHeader').addEventListener('keydown', function (ev) { if (ev.key === 'Enter') { ev.preventDefault(); if (mp) onMapHeader(); } });
    $('mapHeader').addEventListener('blur', function () { if (mp) onMapHeader(); });
    Array.prototype.forEach.call(document.querySelectorAll('input[name="mapNew"]'), function (r) {
      r.addEventListener('change', function () { if (r.checked && mp) { mp.mapping.newRows = r.value; renderPreview(); } });
    });
    $('mapSkip').addEventListener('click', function (ev) { ev.preventDefault(); $('mapPreviewH').focus(); });
    $('mapUse').addEventListener('click', function () { if (mp) useServers(); });
    $('readPaste').addEventListener('click', onReadPaste);
  }

  // ---------- generate ----------
  function safeName(s) {
    var n = String(s || '').trim().replace(/[^A-Za-z0-9]+/g, '_').replace(/^_+|_+$/g, '');
    return n || 'Customer';
  }
  function download(blob, name) {
    var a = document.createElement('a');
    var url = URL.createObjectURL(blob);
    a.href = url; a.download = name;
    document.body.appendChild(a);
    a.click();
    setTimeout(function () { URL.revokeObjectURL(url); a.remove(); }, 2000);
  }
  function generate() {
    var btn = $('generate');
    var inp = gatherInputs();
    if (!inp.upgradeType) { setStatus('Choose an upgrade type first.', 'error'); return; }
    var missing = [];
    if (typeof docx === 'undefined' && inp.outputFormat !== 'excel') missing.push('docx');
    if (typeof ExcelJS === 'undefined' && inp.outputFormat !== 'word') missing.push('ExcelJS');
    if (missing.length) { setStatus('The ' + missing.join(' and ') + ' library did not load from the CDN. Check your network and reload.', 'error'); return; }
    btn.disabled = true;
    setStatus('Building ...', 'ok');
    var base = safeName(inp.customer) + '_UCCE_Upgrade_Runbook';
    var model, jobs = [];
    try { model = window.RB.buildModel(inp, data); } catch (e) { btn.disabled = false; setStatus('Could not build the model: ' + e.message, 'error'); return; }
    if (inp.outputFormat !== 'excel') jobs.push(window.RB.makeDocx(model).then(function (b) { download(b, base + '.docx'); return base + '.docx'; }));
    if (inp.outputFormat !== 'word') jobs.push(window.RB.makeXlsx(model).then(function (b) { download(b, base + '_Tracker.xlsx'); return base + '_Tracker.xlsx'; }));
    Promise.all(jobs).then(function (names) {
      setStatus('Done: ' + names.join(', ') + '. Open the Word file and update fields (select all, F9) to fill the table of contents.', 'ok');
    }, function (e) {
      setStatus('Build failed: ' + (e && e.message ? e.message : e), 'error');
    }).then(function () { btn.disabled = false; });
  }

  // ---------- sample and clear ----------
  function sample() {
    $('customer').value = 'Example Health';
    $('current').value = 'VERIFY in Cisco docs';
    $('target').value = 'VERIFY in Cisco docs';
    $('domain').value = 'example.test';
    $('sideASite').value = 'Site A';
    $('sideBSite').value = 'Site B';
    $('window').value = '';
    $('approver').value = 'Example Approver';
    $('rollbackOwner').value = '';
    $('testNumbers').value = '';
    var ut = document.querySelector('input[name="upgradeType"][value="new_build"]') || document.querySelector('input[name="upgradeType"]');
    if (ut) ut.checked = true;
    var comps = (data.components || []).filter(function (c) { return c.group === 'UCCE or ICM core' || c.group === 'Voice and IVR'; }).map(function (c) { return c.id; });
    setChecked('components', comps);
    syncComponentBoxes();
    setChecked('integrations', ['crm']);
    var rows = [
      ['Router A', 'ex-ucce-rgr-01', '192.0.2.11', 'Site A', 'A'],
      ['Router B', 'ex-ucce-rgr-02', '198.51.100.11', 'Site B', 'B'],
      ['AW/HDS A', 'ex-ucce-aw-01', '192.0.2.12', 'Site A', 'A'],
      ['PG A', 'ex-ucce-pg-01', '192.0.2.13', 'Site A', 'A'],
      ['CVP A', 'ex-cvp-01', '192.0.2.21', 'Site A', 'A'],
      ['Finesse A', 'ex-fin-01', '192.0.2.31', 'Site A', 'A']
    ];
    servers = rows.map(function (r) {
      var s = blankServer();
      s.role = r[0]; s.hostname = r[1]; s.ip = r[2]; s.site = r[3]; s.side = r[4];
      if (r[0] === 'Router A') { s.newHostname = 'ex-ucce-rgr-11'; s.newIp = '192.0.2.111'; }
      return s;
    });
    renderTable();
    setMode('table');
    setStatus('Sample data loaded. It is fake and safe to share.', 'ok');
  }
  function clearAll() {
    $('form').reset();
    servers = [];
    renderTable();
    $('parseMsg').textContent = '';
    var first = document.querySelector('input[name="upgradeType"]');
    if (first) first.checked = true;
    setChecked('components', []);
    syncComponentBoxes();
    setChecked('integrations', []);
    $('compAll').checked = false;
    parseToken++;
    mp = null;
    $('mapper').hidden = true;
    $('pasteText').value = '';
    try { window.sessionStorage.removeItem(PREFS_KEY); } catch (e) { /* ignore */ }
    setMode('upload');
    setStatus('');
    storeSet(null);
  }

  // ---------- init ----------
  function init() {
    if (location.protocol === 'file:') {
      fatal('This page cannot run from a file. Serve it over http or https, for example with "python3 -m http.server" in this folder, or open it on GitHub Pages.');
      return;
    }
    fetch('data/runbook.json', { cache: 'no-cache' }).then(function (r) {
      if (!r.ok) throw new Error('HTTP ' + r.status);
      return r.json();
    }).then(function (d) {
      data = d;
      $('dataVersion').textContent = d.version || 'unknown';
      buildChoices('upgradeTypes', d.upgradeTypes || [], 'radio', 'upgradeType', true);
      updateNewCols();
      buildComponents(d.components || []);
      buildChoices('integrations', d.integrations || [], 'checkbox', 'integrations', false);
      if (d.title) { /* page title stays as specified */ }
      buildOwners(d.sections || []);
      $('generate').disabled = false;
      restoreState();
      renderOpen();
    }).catch(function (e) {
      $('dataVersion').textContent = 'not loaded';
      fatal('Could not load data/runbook.json (' + e.message + '). Make sure the file exists next to index.html and the page is served over http or https, not opened as a file.');
    });
  }

  document.addEventListener('DOMContentLoaded', function () {
    $('form').addEventListener('submit', function (e) { e.preventDefault(); });
    $('form').addEventListener('input', refresh);
    $('form').addEventListener('change', refresh);
    Array.prototype.forEach.call(document.querySelectorAll('input[name="serverMode"]'), function (r) {
      r.addEventListener('change', function () { setMode(r.value); });
    });
    $('file').addEventListener('change', onFile);
    initMapper();
    $('addRow').addEventListener('click', function () {
      servers.push(blankServer());
      renderTable();
      var rows = $('serverTable').querySelectorAll('tbody tr');
      var inp = rows[rows.length - 1].querySelector('input');
      if (inp) inp.focus();
      announce('Server added. ' + servers.length + (servers.length === 1 ? ' server' : ' servers') + '.');
      refresh();
    });
    $('clearRows').addEventListener('click', function () { servers = []; renderTable(); announce('All servers removed.'); refresh(); });
    $('compAll').addEventListener('change', function () {
      var all = $('compAll').checked;
      Array.prototype.forEach.call(document.querySelectorAll('input[name="components"]'), function (i) { i.checked = all; });
      syncComponentBoxes();
      refresh();
    });
    $('components').addEventListener('change', function (e) {
      var t = e.target;
      if (t && t.hasAttribute('data-group') && !t.getAttribute('name')) {
        var g = t.getAttribute('data-group');
        Array.prototype.forEach.call(document.querySelectorAll('input[name="components"][data-group="' + g + '"]'), function (i) { i.checked = t.checked; });
      }
      syncComponentBoxes();
    });
    $('generate').addEventListener('click', generate);
    $('sample').addEventListener('click', function () { if (data) sample(); });
    $('clear').addEventListener('click', clearAll);
    init();
  });
})();
