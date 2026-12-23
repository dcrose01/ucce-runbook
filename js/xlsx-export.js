/* xlsx-export.js: builds the Excel step tracker in the browser with ExcelJS (global ExcelJS). */
(function () {
  'use strict';
  window.RB = window.RB || {};

  var HDR_FILL = 'FF007395';
  var ALT_FILL = 'FFF2F2F2';
  var WHITE_FILL = 'FFFFFFFF';
  var BODY_GRAY = 'FF5F6062';
  var RED = 'FFFF0000';
  var STOP_FILL = 'FFFFF4D6';
  var MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
  var PH_RE = /<[^<>\r\n]+>/g;
  var STOP_FONT = 'FF8B6900';
  var BASE_MONO = '\\b\\d{1,3}(?:\\.\\d{1,3}){3}\\b|\\b[a-z0-9][a-z0-9-]*(?:\\.[a-z][a-z0-9-]*)+\\b';
  var MONO_RE = new RegExp('(' + BASE_MONO + ')', 'gi');
  var MAX_CELL = 32000;

  // Strip characters invalid in XML 1.0 and cap very long text.
  function str(v) {
    return v === null || v === undefined ? '' : String(v).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '');
  }

  function buildMonoRe(model) {
    var names = {};
    (model.servers || []).forEach(function (s) {
      [s.hostname, s.fqdn, s.newHostname].forEach(function (v) {
        v = str(v).trim();
        if (v.length >= 3 && !/[<>]/.test(v)) names[v] = true;
      });
    });
    var list = Object.keys(names).sort(function (a, b) { return b.length - a.length; })
      .map(function (n) { return n.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'); });
    var src = (list.length ? '(?<![A-Za-z0-9-])(?:' + list.join('|') + ')(?![A-Za-z0-9-])|' : '') + BASE_MONO;
    try { MONO_RE = new RegExp('(' + src + ')', 'gi'); }
    catch (e) { MONO_RE = new RegExp('(' + BASE_MONO + ')', 'gi'); }
  }

  function baseFont(mono, bold, color) {
    return { name: mono ? 'Consolas' : 'Arial', size: 10, bold: !!bold, color: { argb: color || BODY_GRAY } };
  }

  // Segments: placeholders (red) and, for non-mono cells, hostnames/IPs (Consolas).
  function segments(text, wholeMono) {
    var segs = [], last = 0, m;
    PH_RE.lastIndex = 0;
    function plain(chunk) {
      if (!chunk) return;
      if (wholeMono) { segs.push({ text: chunk, mono: true }); return; }
      var l2 = 0, k;
      MONO_RE.lastIndex = 0;
      while ((k = MONO_RE.exec(chunk)) !== null) {
        if (k[0] === '') { MONO_RE.lastIndex++; continue; }
        if (k.index > l2) segs.push({ text: chunk.slice(l2, k.index) });
        segs.push({ text: k[0], mono: true });
        l2 = k.index + k[0].length;
      }
      if (l2 < chunk.length) segs.push({ text: chunk.slice(l2) });
    }
    while ((m = PH_RE.exec(text)) !== null) {
      plain(text.slice(last, m.index));
      segs.push({ text: m[0], ph: true, mono: wholeMono });
      last = m.index + m[0].length;
    }
    plain(text.slice(last));
    return segs;
  }

  // Value for a cell: plain string when nothing needs special formatting, rich text otherwise.
  function cellValue(text, mono, bold, color) {
    text = str(text).slice(0, MAX_CELL);
    if (!text) return '';
    var segs = segments(text, mono);
    if (!segs.some(function (sg) { return sg.ph || (sg.mono && !mono); })) return text;
    return { richText: segs.map(function (sg) {
      var f = baseFont(!!sg.mono, bold, color);
      if (sg.ph) f.color = { argb: RED };
      return { font: f, text: sg.text };
    }) };
  }

  function setCell(cell, text, mono, bold, fillArgb, color) {
    cell.value = cellValue(text, mono, bold, color);
    cell.font = baseFont(mono, bold, color);
    cell.alignment = { wrapText: true, vertical: 'top' };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: fillArgb } };
    cell.border = {
      top: { style: 'thin', color: { argb: 'FFD9D9D9' } },
      left: { style: 'thin', color: { argb: 'FFD9D9D9' } },
      bottom: { style: 'thin', color: { argb: 'FFD9D9D9' } },
      right: { style: 'thin', color: { argb: 'FFD9D9D9' } }
    };
  }

  function styleHeader(row, count) {
    for (var c = 1; c <= count; c++) {
      var cell = row.getCell(c);
      cell.font = { name: 'Arial', size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: HDR_FILL } };
      cell.alignment = { wrapText: true, vertical: 'middle' };
    }
    row.height = 22;
  }

  function sanitizeName(name, used) {
    var base = str(name).replace(/[:\\\/?*\[\]]/g, '-').replace(/^'+|'+$/g, '').trim();
    if (!base) base = 'Sheet';
    base = base.slice(0, 31);
    var candidate = base, n = 2;
    while (used[candidate.toLowerCase()]) {
      var suffix = ' ' + n++;
      candidate = base.slice(0, 31 - suffix.length) + suffix;
    }
    used[candidate.toLowerCase()] = true;
    return candidate;
  }

  // cols: [{header, width, mono}], rows: array of arrays of strings.
  // rowOpts(i) may return {stop:true} to emphasize.
  function addTable(wb, used, name, cols, rows, opts) {
    opts = opts || {};
    var ws = wb.addWorksheet(sanitizeName(name, used), {
      views: [{ state: 'frozen', ySplit: 1 }],
      pageSetup: { orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0 }
    });
    ws.columns = cols.map(function (c) { return { width: c.width }; });
    var hr = ws.getRow(1);
    cols.forEach(function (c, i) { hr.getCell(i + 1).value = c.header; });
    styleHeader(hr, cols.length);
    ws.autoFilter = { from: { row: 1, column: 1 }, to: { row: 1, column: cols.length } };
    ws.headerFooter = { oddFooter: '&L' + sanitizeFooter(opts.footer) + '&RPage &P of &N' };
    ws.pageSetup.printTitlesRow = '1:1';

    rows.forEach(function (r, i) {
      var row = ws.getRow(i + 2);
      var stop = opts.stopFn ? opts.stopFn(i) : false;
      var fill = stop ? STOP_FILL : (i % 2 === 0 ? ALT_FILL : WHITE_FILL);
      cols.forEach(function (c, j) {
        var mono = !!c.mono;
        setCell(row.getCell(j + 1), r[j], mono, stop, fill, stop ? STOP_FONT : null);
      });
    });
    return ws;
  }

  // Excel allows 255 characters in a footer including codes: cap the text, then escape.
  function sanitizeFooter(t) { return str(t).slice(0, 100).replace(/&/g, '&&'); }

  function addValidation(ws, colLetter, firstRow, lastRow) {
    if (lastRow < firstRow) return;
    ws.dataValidations.model[colLetter + firstRow + ':' + colLetter + lastRow] = {
      type: 'list',
      allowBlank: true,
      formulae: ['"Pass,Fail,N/A"'],
      showErrorMessage: true,
      errorStyle: 'warning',
      errorTitle: 'Result',
      error: 'Choose Pass, Fail or N/A.'
    };
  }

  RB.makeXlsx = function (model) {
    if (typeof ExcelJS === 'undefined') {
      return Promise.reject(new Error('ExcelJS library did not load.'));
    }
    model = model || {};
    var wb = new ExcelJS.Workbook();
    wb.creator = 'UCCE Upgrade Runbook Builder';
    wb.created = new Date();
    buildMonoRe(model);
    var used = {};
    var footer = (model.customer ? model.customer + ' ' : '') + 'UCCE Upgrade Runbook';

    // Open items
    var oi = (model.openItems || []).map(function (o) { return [o.item, o.value, o.owner || '<Owner>']; });
    addTable(wb, used, 'Open items', [
      { header: 'Item', width: 44 },
      { header: 'Value or placeholder', width: 48 },
      { header: 'Owner', width: 22 }
    ], oi, { footer: footer });

    // Servers
    var wide = model.upgradeType === 'new_build' || model.upgradeType === 'mixed';
    var scols = [
      { header: '#', width: 6 },
      { header: 'Role', width: 28 },
      { header: 'Hostname', width: 26, mono: true },
      { header: 'FQDN', width: 36, mono: true },
      { header: 'IP', width: 18, mono: true },
      { header: 'Site', width: 18 },
      { header: 'Side', width: 12 },
      { header: 'Version', width: 18 }
    ];
    if (wide) {
      scols.push({ header: 'New hostname', width: 26, mono: true });
      scols.push({ header: 'New IP', width: 18, mono: true });
    }
    var srows = (model.servers || []).map(function (s, i) {
      var r = [s.n !== undefined && s.n !== '' ? s.n : i + 1, s.role, s.hostname, s.fqdn, s.ip, s.site, s.side, s.version];
      if (wide) { r.push(s.newHostname, s.newIp); }
      return r;
    });
    addTable(wb, used, 'Servers', scols, srows, { footer: footer });

    // Step sheets
    var stepCols = [
      { header: 'ID', width: 8 },
      { header: 'Owner', width: 18 },
      { header: 'Action', width: 60 },
      { header: 'Check', width: 44 },
      { header: 'Expected result', width: 44 },
      { header: 'Result', width: 12 },
      { header: 'Initials', width: 10 }
    ];
    (model.sections || []).forEach(function (sec) {
      var rows = sec.rows || [];
      var data = rows.map(function (r) {
        var action = str(r.action);
        var check = str(r.check);
        var expected = str(r.expected);
        if (r.kind) {
          action = r.kind + ': ' + action.replace(new RegExp('^' + r.kind + '\\s*:\\s*'), '');
          if (r.kind === 'HOLD') check = check ? check + '\nApprover: ____  Time: ____' : 'Approver: ____  Time: ____';
        }
        return [r.id, r.owner || '<Owner>', action, check, expected, '', ''];
      });
      var ws = addTable(wb, used, sec.num + ' ' + sec.title, stepCols, data, {
        footer: footer,
        stopFn: function (i) { return !!rows[i].kind; }
      });
      if (data.length) addValidation(ws, 'F', 2, data.length + 1);
    });

    // Risks
    var rk = (model.risks || []).map(function (r) {
      return [r.risk, r.impact, r.mitigation, r.owner || '<Owner>', r.status || 'Open'];
    });
    addTable(wb, used, 'Risks', [
      { header: 'Risk', width: 40 },
      { header: 'Impact', width: 36 },
      { header: 'Mitigation', width: 48 },
      { header: 'Owner', width: 20 },
      { header: 'Status', width: 12 }
    ], rk, { footer: footer });

    // Contacts
    var ct = (model.contacts || []).map(function (c) { return [c.role, c.name, c.phone, c.email]; });
    addTable(wb, used, 'Contacts', [
      { header: 'Role', width: 30 },
      { header: 'Name', width: 28 },
      { header: 'Phone', width: 22 },
      { header: 'Email', width: 34 }
    ], ct, { footer: footer });

    return wb.xlsx.writeBuffer().then(function (buf) {
      return new Blob([buf], { type: MIME });
    });
  };
})();
