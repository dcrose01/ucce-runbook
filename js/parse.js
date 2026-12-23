/* parse.js: reads a customer server worksheet (.xlsx or .csv) in the browser.
   Follows references/spreadsheet-intake.md. Never copies or echoes secrets.
   Classic script. Attaches to window.RB. */
(function () {
  "use strict";
  var RB = (window.RB = window.RB || {});

  var MAX_ROWS = 2000;
  var MAX_COLS = 60;
  var IPV4 = /^(25[0-5]|2[0-4]\d|1?\d?\d)(\.(25[0-5]|2[0-4]\d|1?\d?\d)){3}$/;
  var HOSTNAME = /^[A-Za-z0-9][A-Za-z0-9_-]*(\.[A-Za-z0-9_-]+)*$/;

  var CTRL = /[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g;

  function t(v) {
    return v === undefined || v === null ? "" : String(v).replace(CTRL, "").trim();
  }

  // Placeholder words that count as an empty cell everywhere.
  var NULLISH = /^(n\/a|none|null|unknown|\(unknown\)|tbd|\(tbd\)|-+)$/i;
  function cv(v) {
    var s = t(v);
    return NULLISH.test(s) ? "" : s;
  }

  // ---------- secrets ----------
  var SECRET_LABEL = /pass(word|wd|phrase)?\b|passw|\bpwd\b|\blogin\b|secret|token|api[\s_-]?key|\bkey\b|community|snmp|credential|\bpsk\b|private\s*key|\b(ro|rw)\s*string\b|\bpin\b/i;
  function isSecretLabel(label) {
    return SECRET_LABEL.test(label);
  }
  function isSecretValue(v) {
    if (!v) return false;
    if (/-----BEGIN/.test(v)) return true;
    if (/(passw(or)?d?|pwd|secret|token|community|api[\s_-]?key)\s*[:=]/i.test(v)) return true;
    if (/^[A-Za-z0-9+\/=_-]{32,}$/.test(v) && !/\./.test(v)) return true;
    return false;
  }
  // Free text cells (description, role, site, version) are rejected when they
  // mention a secret keyword at all, even without a colon or equals sign.
  var SECRET_WORD = /\b(passw(or)?d?s?|pwd|secret|token|community|snmp|api[\s_-]?key|psk)\b/i;
  function isSecretText(v) {
    return isSecretValue(v) || SECRET_WORD.test(v);
  }
  // A single token with a letter, a digit and a symbol, such as Winter2024! or p@ssw0rd.
  // Hostnames, IPs, versions and role names never contain these symbols.
  function passwordShaped(v) {
    return !!v && v.length >= 6 && v.length <= 64 && !/\s/.test(v) && /[A-Za-z]/.test(v) && /\d/.test(v) && /[!@#$%^&*+=?<>{}\[\]|~`;:'"\\]/.test(v);
  }
  function hostOrIpShaped(v) {
    return IPV4.test(v) || (HOSTNAME.test(v) && /\d/.test(v));
  }
  // Only echo a label if it is short and plain.
  function safeLabel(label) {
    if (label.length <= 40 && !/[:=]/.test(label) && !isSecretValue(label)) return '"' + label + '"';
    return "(label not shown)";
  }

  // ---------- label classification ----------
  function classify(label) {
    var s = t(label).toLowerCase();
    if (!s) return "";
    if (isSecretLabel(s)) return "secret";
    if (/fqdn|dns name|full(y)? qualified/.test(s)) return "fqdn";
    if (/\bnew\b.*(\bip\b|addr)/.test(s)) return "newIp";
    if (/\bnew\b.*(name|host)/.test(s)) return "newHostname";
    if (/\bnew\b.*\b(server|vm)\b/.test(s)) return "newHostname";
    if (/\b(old|current|existing)\b.*(\bip\b|addr)/.test(s)) return "ip";
    if (/\bmac\b/.test(s)) return "other";
    if (/(^|[^a-z])ip([^a-z]|$)|ip ?addr|^address$/.test(s)) return "ip";
    if (/^domain|domain name/.test(s)) return "domain";
    if (/^side$|\bside\b|cluster side/.test(s)) return "side";
    if (/\b(os|operating system|sql|windows|firmware|bios|esxi|vmware|hardware|ova)\b.*(version|release)/.test(s)) return "other";
    if (/version|release/.test(s)) return "version";
    if (/site|location|data ?cent|\bdc\b/.test(s)) return "site";
    if (/^role|\brole\b|function|designation|^type$|server type|component|purpose/.test(s)) return "role";
    if (/descr/.test(s)) return "descr";
    if (/host ?name|device name|server name|vm name|node name|machine name|current name|old name|existing name|^names?$|^host$|^server$|^device$|^vm$|^node$|^(current|existing|old) (server|vm)$/.test(s)) return "hostname";
    if (/\bname\b/.test(s)) return "hostname";
    return "other";
  }

  // ---------- grid helpers ----------
  function cellText(v) {
    if (v === null || v === undefined) return "";
    if (v instanceof Date) return v.toISOString().slice(0, 10);
    if (typeof v === "object") {
      if (v.richText) return v.richText.map(function (x) { return x.text; }).join("");
      if (v.result !== undefined && v.result !== null) return cellText(v.result);
      if (v.text !== undefined) return cellText(v.text);
      if (v.hyperlink) return String(v.hyperlink);
      if (v.error) return "";
      return "";
    }
    return String(v);
  }

  // info (optional) receives rowsCut and colsCut when the sheet is larger than the caps.
  function sheetToGrid(ws, info) {
    var rows = Math.min(ws.rowCount || 0, MAX_ROWS);
    var cols = Math.min(ws.columnCount || 0, MAX_COLS);
    if (info) { info.rowsCut = (ws.rowCount || 0) > MAX_ROWS; info.colsCut = (ws.columnCount || 0) > MAX_COLS; }
    var grid = [];
    for (var r = 1; r <= rows; r++) {
      var row = ws.getRow(r);
      var line = [];
      for (var c = 1; c <= cols; c++) {
        var cell = row.getCell(c);
        // A horizontally merged banner repeats its text in every cell of the merge. Keep it once.
        if (cell.isMerged && cell.master && cell.master !== cell && cell.master.row === cell.row) { line.push(""); continue; }
        line.push(t(cellText(cell.value)));
      }
      grid.push(line);
    }
    return grid;
  }

  function g(grid, r, c) {
    var row = grid[r];
    return row && row[c] !== undefined ? cv(row[c]) : "";
  }

  function rowIsEmpty(row) {
    return !row || row.every(function (x) { return cv(x) === ""; });
  }

  // ---------- CSV ----------
  function parseCsvText(text, forceDelim) {
    text = String(text || "").replace(/^\uFEFF/, "");
    var firstLine = text.split(/\r?\n/)[0] || "";
    var delim = ",";
    var counts = { ",": 0, ";": 0, "\t": 0 };
    firstLine.replace(/[,;\t]/g, function (m) { counts[m]++; return m; });
    if (counts[";"] > counts[delim]) delim = ";";
    if (counts["\t"] > counts[delim]) delim = "\t";
    if (forceDelim) delim = forceDelim;
    var rows = [], row = [], cur = "", q = false, i = 0, ch;
    var colsCut = false;
    for (; i < text.length && rows.length <= MAX_ROWS; i++) {
      ch = text[i];
      if (q) {
        if (ch === '"') {
          if (text[i + 1] === '"') { cur += '"'; i++; } else q = false;
        } else cur += ch;
      } else if (ch === '"') q = true;
      else if (ch === delim) { row.push(cur); cur = ""; }
      else if (ch === "\n" || ch === "\r") {
        if (ch === "\r" && text[i + 1] === "\n") i++;
        row.push(cur); cur = ""; rows.push(row); row = [];
      } else cur += ch;
    }
    if (cur !== "" || row.length) { row.push(cur); rows.push(row); }
    var out = rows.slice(0, MAX_ROWS).map(function (r) { if (r.length > MAX_COLS) colsCut = true; return r.slice(0, MAX_COLS).map(t); });
    out.rowsCut = rows.length > MAX_ROWS;
    out.colsCut = colsCut;
    return out;
  }

  // ---------- layout analysis ----------
  function bestHeaderRow(grid) {
    var best = { idx: -1, score: 0 };
    var limit = Math.min(grid.length, 30);
    for (var r = 0; r < limit; r++) {
      var seen = {}, score = 0;
      (grid[r] || []).forEach(function (cell) {
        if (hostOrIpShaped(t(cell))) return;
        var k = classify(cell);
        if (k && k !== "other" && k !== "secret" && !seen[k]) { seen[k] = true; score++; }
      });
      if (score > best.score) best = { idx: r, score: score };
    }
    return best;
  }

  function labelColumnInfo(grid) {
    var counts = {}, hits = 0;
    for (var r = 0; r < grid.length; r++) {
      var row = grid[r] || [];
      var first = -1;
      for (var c = 0; c < row.length; c++) if (t(row[c]) !== "") { first = c; break; }
      if (first < 0) continue;
      var lab = t(row[first]);
      if (hostOrIpShaped(lab) || lab.split(/\s+/).length > 3) continue;
      var k = classify(lab);
      var hasMore = row.slice(first + 1).some(function (x) { return t(x) !== ""; });
      if (k && k !== "other" && k !== "secret" && hasMore) {
        counts[first] = (counts[first] || 0) + 1;
        hits++;
      }
    }
    var bestCol = -1, bestN = 0;
    Object.keys(counts).forEach(function (c) {
      if (counts[c] > bestN) { bestN = counts[c]; bestCol = +c; }
    });
    return { col: bestCol, score: bestN };
  }

  function looksLikeHost(v) {
    return v !== "" && HOSTNAME.test(v) && !IPV4.test(v) && !isSecretValue(v) && !/^\d+$/.test(v);
  }

  function makeServer() {
    return { n: "", role: "", hostname: "", fqdn: "", ip: "", site: "", side: "", version: "", newHostname: "", newIp: "" };
  }

  function applyField(srv, field, value, ctx, where) {
    if (!value) return;
    var hostField = field === "hostname" || field === "newHostname" || field === "ip" || field === "newIp";
    if (hostField ? isSecretValue(value) : (isSecretText(value) || passwordShaped(value))) {
      ctx.secretCells[where] = true;
      return;
    }
    if ((field === "hostname" || field === "newHostname" || field === "fqdn") && !HOSTNAME.test(value)) {
      if (!ctx.badCells) ctx.badCells = {};
      ctx.badCells[where] = true;
      return;
    }
    if (field === "hostname") {
      if (value.indexOf(".") > 0 && !IPV4.test(value)) {
        srv.fqdn = srv.fqdn || value;
        srv.hostname = value.split(".")[0];
      } else srv.hostname = value;
    } else if (field === "newHostname") {
      srv.newHostname = value.indexOf(".") > 0 && !IPV4.test(value) ? value.split(".")[0] : value;
    } else if (field === "ip" || field === "newIp") {
      if (IPV4.test(value)) srv[field] = value;
      else {
        var m = value.match(/(\d{1,3}\.){3}\d{1,3}/);
        if (m && IPV4.test(m[0])) srv[field] = m[0];
      }
    } else if (field === "role") {
      srv.role = value.length > 80 ? value.slice(0, 80) : value;
    } else if (field === "descr") {
      if (!srv._descr) srv._descr = value.length > 80 ? value.slice(0, 80) : value;
    } else if (field === "domain") {
      srv._domain = value;
    } else if (srv.hasOwnProperty(field)) {
      srv[field] = value;
    }
  }

  function finishServer(srv, ctx) {
    if (!srv.role && srv._descr) {
      // A description like "RGR 12.0" holds the role and a version. Split them.
      var dm = srv._descr.match(/^(.*?)\s+v?(\d+(?:\.\d+)+(?:\([^)]*\))?)$/);
      if (dm && dm[1]) {
        srv.role = dm[1];
        if (!srv.version) srv.version = dm[2];
      } else srv.role = srv._descr;
    }
    if (!srv.fqdn && srv._domain && srv.hostname) srv.fqdn = srv.hostname + "." + srv._domain.replace(/^\.+/, "");
    if (srv._domain && !ctx.domain) ctx.domain = srv._domain;
    delete srv._descr;
    delete srv._domain;
  }

  function parseRowLayout(grid, hdr, ctx) {
    var cols = {}, secretCols = [];
    var headers = grid[hdr.idx] || [];
    function ipContent(c) {
      var n = 0, ips = 0;
      for (var q = hdr.idx + 1; q < grid.length; q++) {
        var v = g(grid, q, c);
        if (v) { n++; if (IPV4.test(v)) ips++; }
      }
      return n > 0 && ips / n >= 0.6;
    }
    var isSecretCol = headers.map(function (label, c) {
      return classify(label) === "secret" && !ipContent(c);
    });
    headers.forEach(function (label, c) {
      var k = classify(label);
      if (!k) return;
      if (k === "secret") { if (isSecretCol[c]) secretCols.push(label); return; }
      if (k !== "other" && cols[k] === undefined) cols[k] = c;
    });
    secretCols.forEach(function (label) {
      ctx.warnings.push("Column " + safeLabel(label) + " looks like it holds a password, key, token or SNMP community string. It was not read or copied. Remove it from the file.");
    });
    var skipCols = {};
    isSecretCol.forEach(function (f, c) { if (f) skipCols[c] = true; });

    // Content based detection for IP columns.
    var assigned = {};
    Object.keys(cols).forEach(function (k) { assigned[cols[k]] = true; });
    var ipCandidates = [];
    for (var c = 0; c < MAX_COLS; c++) {
      if (skipCols[c]) continue;
      var vals = [], ips = 0;
      for (var r = hdr.idx + 1; r < grid.length; r++) {
        var v = g(grid, r, c);
        if (v) { vals.push(v); if (IPV4.test(v)) ips++; }
      }
      if (vals.length >= 1 && ips / vals.length >= 0.6) ipCandidates.push(c);
    }
    ipCandidates.forEach(function (c) {
      if (cols.ip === c || cols.newIp === c) return;
      var label = classify(headers[c]);
      if (cols.ip === undefined && label !== "newIp") { cols.ip = c; ctx.notes.push("IP column matched by content (column " + (c + 1) + ")."); }
      else if (cols.newIp === undefined && /new/i.test(t(headers[c]))) cols.newIp = c;
    });
    // Hostname fallback: first unassigned column mostly hostname-like.
    if (cols.hostname === undefined) {
      for (var cc = 0; cc < MAX_COLS && cols.hostname === undefined; cc++) {
        if (skipCols[cc] || cc === cols.ip || cc === cols.newIp) continue;
        var n = 0, h = 0;
        for (var rr = hdr.idx + 1; rr < grid.length; rr++) {
          var vv = g(grid, rr, cc);
          if (vv) { n++; if (looksLikeHost(vv) && !IPV4.test(vv)) h++; }
        }
        if (n >= 2 && h / n >= 0.7) cols.hostname = cc;
      }
    }
    if (cols.hostname === undefined) return [];
    ctx.cols = cols;

    var out = [], currentSite = "", hostHeader = t(headers[cols.hostname]).toLowerCase();
    var secretRowsSeen = {};
    for (var r2 = hdr.idx + 1; r2 < grid.length; r2++) {
      var row = grid[r2];
      if (rowIsEmpty(row)) continue;
      var name = g(grid, r2, cols.hostname);
      if (!name) {
        var filled = row.filter(function (x, i) { return t(x) !== "" && !skipCols[i]; });
        var only = filled.length === 1 ? t(filled[0]) : "";
        var onlyIdx = only ? row.map(t).indexOf(only) : -1;
        var siteLike = only && only.length <= 40 && !/[:.;]/.test(only) && only.split(/\s+/).length <= 4 && !isSecretValue(only) &&
          (onlyIdx === 0 || onlyIdx === cols.site);
        if (siteLike) currentSite = only;
        else ctx.skipped++;
        continue;
      }
      if (name.toLowerCase() === hostHeader || !looksLikeHost(name)) { ctx.skipped++; continue; }
      var srv = makeServer();
      Object.keys(cols).forEach(function (k) {
        applyField(srv, k, g(grid, r2, cols[k]), ctx, "row " + (r2 + 1));
      });
      // Scan remaining non-secret cells for secret looking content (never copied).
      row.forEach(function (cell, ci) {
        if (skipCols[ci]) return;
        var tc = t(cell);
        if (hostOrIpShaped(tc) ? isSecretValue(tc) : isSecretText(tc)) ctx.secretCells["row " + (r2 + 1)] = true;
      });
      if (!srv.site && currentSite) srv.site = currentSite;
      finishServer(srv, ctx);
      out.push(srv);
    }
    return out;
  }

  function parseColLayout(grid, info, ctx) {
    var lc = info.col;
    var rowsByField = {}, secretRows = [];
    var skipRows = {};
    for (var r = 0; r < grid.length; r++) {
      var label = g(grid, r, lc);
      if (!label) continue;
      var k = classify(label);
      if (k === "secret") { secretRows.push(label); skipRows[r] = true; continue; }
      if (k && k !== "other" && rowsByField[k] === undefined) rowsByField[k] = r;
    }
    secretRows.forEach(function (label) {
      ctx.warnings.push("Row labeled " + safeLabel(label) + " looks like it holds a password, key, token or SNMP community string. It was not read or copied. Remove it from the file.");
    });
    var nameRow = rowsByField.hostname;
    if (nameRow === undefined) {
      return [];
    }
    ctx.rowsByField = rowsByField;
    var out = [];
    var width = 0;
    grid.forEach(function (row) { if (row.length > width) width = row.length; });
    for (var c = 0; c < width; c++) {
      if (c === lc) continue;
      var name = g(grid, nameRow, c);
      if (!name) {
        var any = false;
        for (var rr = 0; rr < grid.length; rr++) if (!skipRows[rr] && g(grid, rr, c)) { any = true; break; }
        if (any) ctx.skipped++;
        continue;
      }
      if (!looksLikeHost(name)) { ctx.skipped++; continue; }
      var srv = makeServer();
      Object.keys(rowsByField).forEach(function (k) {
        applyField(srv, k, g(grid, rowsByField[k], c), ctx, "column " + (c + 1));
      });
      for (var r3 = 0; r3 < grid.length; r3++) {
        if (skipRows[r3]) continue;
        var tc2 = g(grid, r3, c);
        if (hostOrIpShaped(tc2) ? isSecretValue(tc2) : isSecretText(tc2)) ctx.secretCells["column " + (c + 1)] = true;
      }
      finishServer(srv, ctx);
      out.push(srv);
    }
    return out;
  }

  function analyzeGrid(grid) {
    var hdr = bestHeaderRow(grid);
    var info = labelColumnInfo(grid);
    var hdrOk = hdr.score >= 2 || (hdr.score === 1 && classify((grid[hdr.idx] || []).filter(function (x) { return classify(x) === "hostname"; })[0] || "") === "hostname");
    var colOk = info.score >= 3;
    var order = colOk && info.score > hdr.score ? ["col", "row"] : ["row", "col"];
    var warnings = [];
    for (var i = 0; i < order.length; i++) {
      var ctx = { warnings: [], notes: [], secretCells: {}, skipped: 0, domain: "" };
      var res = [];
      if (order[i] === "row" && hdrOk) res = parseRowLayout(grid, hdr, ctx);
      else if (order[i] === "col" && colOk) res = parseColLayout(grid, info, ctx);
      else continue;
      if (res.length) return { servers: res, ctx: ctx, layout: order[i] };
      warnings = warnings.concat(ctx.warnings);
    }
    return { servers: [], ctx: { warnings: warnings, notes: [], secretCells: {}, skipped: 0, domain: "" }, layout: "" };
  }

  function addGapsAndDuplicates(servers, ctx, gaps, warnings) {
    var missing = { hostname: [], fqdn: [], version: [], side: [], ip: [], role: [] };
    var seenHost = Object.create(null), seenIp = Object.create(null), dupHost = Object.create(null), dupIp = Object.create(null);
    var complete = 0;
    servers.forEach(function (s, i) {
      s.n = String(i + 1);
      var nm = s.hostname || (s.role ? s.role + (s.side ? " " + s.side : "") : "row " + s.n);
      ["hostname", "fqdn", "version", "side", "ip", "role"].forEach(function (k) { if (!s[k]) missing[k].push(nm); });
      if (s.hostname) {
        var hk = nm.toLowerCase();
        if (seenHost[hk]) dupHost[nm] = true; else seenHost[hk] = true;
      }
      if (s.ip) { if (seenIp[s.ip]) dupIp[s.ip] = true; else seenIp[s.ip] = true; }
      if (s.hostname && s.newHostname && s.ip) complete++;
    });
    var labels = { hostname: "hostname", fqdn: "FQDN", version: "version", side: "side (A or B)", ip: "IP address", role: "role" };
    Object.keys(missing).forEach(function (k) {
      if (missing[k].length) {
        var list = missing[k].slice(0, 8).join(", ") + (missing[k].length > 8 ? ", and " + (missing[k].length - 8) + " more" : "");
        gaps.push(missing[k].length + " of " + servers.length + " servers have no " + labels[k] + ": " + list);
      }
    });
    if (servers.length) gaps.push(complete + " of " + servers.length + " rows have a current name, a new name and an IP.");
    Object.keys(dupHost).forEach(function (h) { warnings.push("Duplicate hostname in the worksheet: " + h); });
    Object.keys(dupIp).forEach(function (ip) { warnings.push("Duplicate IP address in the worksheet: " + ip); });
    if (ctx.skipped) gaps.push(ctx.skipped + " row(s) or column(s) were skipped because they have no usable server name (notes or stray text).");
    var cells = Object.keys(ctx.secretCells);
    if (cells.length) {
      warnings.push("A cell on " + cells.slice(0, 10).join(", ") + " looks like a password, key or token. It was not copied. Remove it from the file.");
    }
    var bad = Object.keys(ctx.badCells || {});
    if (bad.length) {
      warnings.push("A cell on " + bad.slice(0, 10).join(", ") + " is mapped as a hostname but does not look like one. It was not copied.");
    }
  }

  // grids: [{name, grid}]
  function parseGrids(grids, preferred) {
    var res = { sheets: grids.map(function (x) { return x.name; }), chosenSheet: "", servers: [], gaps: [], warnings: [], domain: "" };
    var results = grids.map(function (x) {
      var a = analyzeGrid(x.grid);
      return { name: x.name, a: a };
    });
    var pick = null;
    if (preferred) pick = results.filter(function (r) { return r.name === preferred; })[0] || null;
    if (!pick) {
      results.forEach(function (r) {
        if (!pick || r.a.servers.length > pick.a.servers.length) pick = r;
      });
    }
    if (!pick || !pick.a.servers.length) {
      res.chosenSheet = pick ? pick.name : "";
      res.warnings.push("No server rows were found. Check that the sheet has a header row with a name column (for example Hostname or Device Name), or one column per server with labels on the left.");
      if (pick) pick.a.ctx.warnings.forEach(function (w) { res.warnings.push(w); });
      return res;
    }
    var usable = results.filter(function (r) { return r.a.servers.length > 0; });
    if (!preferred && usable.length > 1) {
      res.warnings.push("Several sheets look usable (" + usable.map(function (r) { return r.name; }).join(", ") + "). Using " + pick.name + ". Confirm this is the right sheet.");
    }
    res.chosenSheet = pick.name;
    res.servers = pick.a.servers;
    res.domain = pick.a.ctx.domain || "";
    pick.a.ctx.warnings.forEach(function (w) { res.warnings.push(w); });
    addGapsAndDuplicates(res.servers, pick.a.ctx, res.gaps, res.warnings);
    pick.a.ctx.notes.forEach(function (n) { res.gaps.push(n); });
    return res;
  }

  RB.parseGrids = parseGrids;
  RB.parseCsvText = parseCsvText;
  RB.classifyHeader = classify;

  RB.parseWorksheetFromWorkbook = function (workbook, preferredSheet) {
    var grids = [];
    workbook.eachSheet(function (ws) {
      grids.push({ name: ws.name, grid: sheetToGrid(ws) });
    });
    return parseGrids(grids, preferredSheet);
  };

  function emptyResult(warning) {
    return { sheets: [], chosenSheet: "", servers: [], gaps: [], warnings: [warning], domain: "" };
  }

  function readBuffer(file) {
    if (file.arrayBuffer) return file.arrayBuffer();
    return new Promise(function (resolve, reject) {
      var fr = new FileReader();
      fr.onload = function () { resolve(fr.result); };
      fr.onerror = function () { reject(fr.error); };
      fr.readAsArrayBuffer(file);
    });
  }

  // =====================================================================
  // Mapping API: readGrids, guessMapping, applyMapping, maskGrid
  // =====================================================================
  var HIDDEN = "[hidden]";
  var FIELD_KEYS = ["hostname", "fqdn", "ip", "role", "site", "side", "version", "newHostname", "newIp", "domain", "descr", "ip2", "ignore"];
  // Labels like Function or Type hold things such as "virtual - app", not a role.
  var AMBIGUOUS_ROLE = /function|\btype\b|type of|kind of|category/i;
  var VM_KIND_VALUE = /^(virtual|physical|vm|bare[\s-]?metal)\b/i;
  var XLS_WARNING = "Legacy .xls files are not supported. Open the file and save it as .xlsx or .csv, then upload it again.";

  RB.FIELD_KEYS = FIELD_KEYS;

  function gridWidth(grid) {
    var w = 0;
    grid.forEach(function (row) { if (row.length > w) w = row.length; });
    return Math.min(w, MAX_COLS);
  }

  function cleanGrid(grid) {
    return grid.slice(0, MAX_ROWS).map(function (row) {
      return row.slice(0, MAX_COLS).map(function (c) { return t(c).replace(/\s*[\r\n]+\s*/g, " "); });
    });
  }

  var MAX_TEXT_BYTES = 2 * 1024 * 1024;
  var MAX_XLSX_BYTES = 5 * 1024 * 1024;
  var MAX_SHEETS = 20;
  RB.LIMITS = { text: MAX_TEXT_BYTES, xlsx: MAX_XLSX_BYTES, sheets: MAX_SHEETS, rows: MAX_ROWS, cols: MAX_COLS };
  function cutWarning(rowsCut, colsCut, label) {
    if (!rowsCut && !colsCut) return "";
    return (label ? label + ": only" : "Only") + " the first " + MAX_ROWS + " rows and " + MAX_COLS + " columns were read. Servers beyond that are missing.";
  }

  RB.readGrids = function (src, kind) {
    var isText = typeof src === "string";
    if (isText) {
      var text = src;
      if (text.length > MAX_TEXT_BYTES) return Promise.resolve({ sheets: [], warnings: ["The pasted text is larger than 2 MB, so it was not read. Paste only the server rows."] });
      var delim = /\t/.test(text) ? "\t" : null;
      var parsed = parseCsvText(text, delim);
      var grid = cleanGrid(parsed);
      var w = [];
      if (!grid.some(function (r) { return !rowIsEmpty(r); })) w.push("Nothing was found in the pasted text. Copy the cells in Excel and paste them again.");
      var cw = cutWarning(parsed.rowsCut, parsed.colsCut, "");
      if (cw) w.push(cw);
      return Promise.resolve({ sheets: grid.length ? [{ name: kind === "paste" ? "Pasted cells" : "Text", grid: grid }] : [], warnings: w });
    }
    var name = (src && src.name ? src.name : "").toLowerCase();
    if (/\.xls$/.test(name)) return Promise.resolve({ sheets: [], warnings: [XLS_WARNING] });
    var isCsv = /\.(csv|txt|tsv)$/.test(name);
    if (src && typeof src.size === "number" && src.size > (isCsv ? MAX_TEXT_BYTES : MAX_XLSX_BYTES)) {
      return Promise.resolve({ sheets: [], warnings: ["The file is larger than " + (isCsv ? "2 MB" : "5 MB") + ", so it was not read. Remove unused sheets and rows, or copy only the server rows and use the paste option."] });
    }
    return readBuffer(src).then(function (buf) {
      if (isCsv) {
        var txt = new TextDecoder("utf-8").decode(buf);
        var pc = parseCsvText(txt);
        var cwc = cutWarning(pc.rowsCut, pc.colsCut, "");
        return { sheets: [{ name: "CSV", grid: cleanGrid(pc) }], warnings: cwc ? [cwc] : [] };
      }
      if (typeof ExcelJS === "undefined") {
        return { sheets: [], warnings: ["The spreadsheet library did not load, so .xlsx files cannot be read. Check your connection or upload a .csv."] };
      }
      var wb = new ExcelJS.Workbook();
      return wb.xlsx.load(buf).then(function () {
        var sheets = [], warnings = [], skippedSheets = 0;
        wb.eachSheet(function (ws) {
          if (sheets.length >= MAX_SHEETS) { skippedSheets++; return; }
          var info = {};
          sheets.push({ name: ws.name, grid: cleanGrid(sheetToGrid(ws, info)) });
          var cw2 = cutWarning(info.rowsCut, info.colsCut, 'Sheet "' + shortName(ws.name) + '"');
          if (cw2) warnings.push(cw2);
        });
        if (skippedSheets) warnings.push("Only the first " + MAX_SHEETS + " sheets were read. " + skippedSheets + " other sheet(s) were skipped.");
        return { sheets: sheets, warnings: warnings };
      });
    }).catch(function () {
      return { sheets: [], warnings: ["The file could not be read. Save it as .xlsx or .csv and try again."] };
    });
  };
  function shortName(n) { n = String(n || ""); return n.length > 40 ? n.slice(0, 37) + "..." : n; }

  var CRED_CELL = /\b(pwd|passw(or)?d|passwd|secret|app[\s_-]*id|admin[\s_-]*id|snmp|community|credentials?)\b/i;
  var ID_LABEL = /\b(admin|app)[\s_-]*id\b/i;
  var PWD_LABEL = /pwd|passw/i;
  var WEAK_HOST = /^(server|device|host|vm|node|names?|current server|current vm|existing server|old server)$/i;
  var SECOND_IP = /lbdc|load[\s-]?balanc|private|secondary|second\b|alternate|\bvip\b/i;
  var STATE_RE = /\b(current|new|existing|proposed|old|production|prod|dr|servers?|vms?|virtual|physical|esxi?|vmware|vmhost|hosts?|cluster)\b/i;
  var SITE_WORD = /site|data ?cent|\bdc\b|location|campus|building|region|city/i;
  var ESXI_HOST = /esx|vmhost/i;
  var SIDE_TOKEN_A = /(^|[\s\/,&+])A($|[\s\/,&+])/;
  var SIDE_TOKEN_B = /(^|[\s\/,&+])B($|[\s\/,&+])/;

  // A short label cell that names a credential, for example "APP PWD" or "UCCE APP ID".
  function isCredCell(v) {
    return v !== "" && v.split(/\s+/).length <= 6 && !hostOrIpShaped(v) && CRED_CELL.test(v);
  }

  // Derive A or B from a trailing A or B in a role value, only when unambiguous.
  function deriveSide(role) {
    var v = t(role);
    if (!v) return "";
    if (SIDE_TOKEN_A.test(v) && SIDE_TOKEN_B.test(v)) return "";
    var m = v.match(/(?:\s|[-_\/]|\d)([AB])$/);
    return m ? m[1] : "";
  }
  RB.deriveSide = deriveSide;

  function nonNeg(n) { n = parseInt(n, 10); return n > 0 ? n : 0; }
  // A copy of the mapping with the row and column numbers clamped to 0 or more.
  function normMapping(m) {
    var o = {};
    Object.keys(m).forEach(function (k) { o[k] = m[k]; });
    o.headerRow = nonNeg(m.headerRow);
    o.labelCol = nonNeg(m.labelCol);
    return o;
  }

  function colIpContent(grid, hdrIdx, c) {
    var n = 0, ips = 0;
    for (var q = hdrIdx + 1; q < grid.length; q++) {
      var v = g(grid, q, c);
      if (v) { n++; if (IPV4.test(v)) ips++; }
    }
    return n > 0 && ips / n >= 0.6;
  }

  // An admin id or app id label is locked when a password label sits within 3 positions.
  function lockIdLabels(labelAt, n, locked) {
    for (var i = 0; i < n; i++) {
      if (locked[i]) continue;
      var l = labelAt(i);
      if (!l || !ID_LABEL.test(l)) continue;
      for (var j = Math.max(0, i - 3); j <= i + 3; j++) {
        if (locked[j] && PWD_LABEL.test(labelAt(j))) { locked[i] = true; break; }
      }
    }
  }

  // Which columns (rows layout) or rows (cols layout) are locked to Ignore.
  RB.secretIndexes = function (grid, mapping) {
    mapping = normMapping(mapping);
    var out = { cols: {}, rows: {} };
    if (mapping.layout === "cols") {
      var lc = mapping.labelCol || 0;
      for (var r = 0; r < grid.length; r++) {
        var lab = g(grid, r, lc);
        if (lab && classify(lab) === "secret") out.rows[r] = true;
      }
      lockIdLabels(function (i) { return g(grid, i, lc); }, grid.length, out.rows);
    } else {
      var hdr = mapping.headerRow || 0, w = gridWidth(grid);
      for (var c = 0; c < w; c++) {
        var l = g(grid, hdr, c);
        if (l && classify(l) === "secret" && !colIpContent(grid, hdr, c)) out.cols[c] = true;
      }
      lockIdLabels(function (i) { return g(grid, hdr, i); }, w, out.cols);
    }
    return out;
  };

  function nameColsOf(mapping, sec) {
    var nameCols = [];
    Object.keys(mapping.fields || {}).forEach(function (c) {
      var f = mapping.fields[c];
      if ((f === "hostname" || f === "fqdn") && !sec.cols[c]) nameCols.push(+c);
    });
    return nameCols;
  }
  function roleColsOf(mapping, sec) {
    var cols = [];
    Object.keys(mapping.fields || {}).forEach(function (c) {
      if (mapping.fields[c] === "role" && !sec.cols[c]) cols.push(+c);
    });
    return cols;
  }

  // Rows that hold stray credential labels (for example "APP PWD") and the
  // value rows right under them. They are never read, copied or shown.
  function credBlockRows(grid, hdr, sec, nameCols) {
    var blocks = {}, active = false;
    for (var r = 0; r < grid.length; r++) {
      if (r === hdr) { active = false; continue; }
      var row = grid[r];
      if (rowIsEmpty(row)) { active = false; continue; }
      var hasHost = nameCols.some(function (c) {
        var v = g(grid, r, c);
        return v !== "" && looksLikeHost(v) && !isCredCell(v);
      });
      var hit = row.some(function (x, i) { return !sec.cols[i] && isCredCell(cv(x)); });
      if (!hasHost && (hit || active)) { blocks[r] = true; active = true; }
      else active = false;
    }
    return blocks;
  }

  function kindFromLabel(label, raw) {
    if (!raw || raw === "other" || raw === "secret") return "ignore";
    if (raw === "role" && AMBIGUOUS_ROLE.test(label)) return "ignore";
    return raw;
  }

  function hdrIsOk(grid, hdr) {
    if (hdr.score >= 2) return true;
    if (hdr.score === 1) {
      return (grid[hdr.idx] || []).some(function (x) { return classify(x) === "hostname"; });
    }
    return false;
  }

  function guessRowFields(grid, hdrIdx, structureOk) {
    var headers = grid[hdrIdx] || [], w = gridWidth(grid), fields = {}, used = {};
    var c, k, i, hostCands = [], ipCols = [];
    for (c = 0; c < w; c++) {
      var label = t(headers[c]);
      var raw = classify(label);
      if (raw === "secret") {
        if (colIpContent(grid, hdrIdx, c)) raw = "ip"; else { fields[c] = "ignore"; continue; }
      }
      k = kindFromLabel(label, raw);
      if (k === "role") {
        var n = 0, vm = 0;
        for (var q = hdrIdx + 1; q < grid.length; q++) {
          var v = g(grid, q, c);
          if (v) { n++; if (VM_KIND_VALUE.test(v)) vm++; }
        }
        if (n > 0 && vm / n >= 0.6) k = "ignore";
      }
      if (k === "hostname") { hostCands.push(c); fields[c] = "ignore"; continue; }
      if (k === "ip") { ipCols.push(c); fields[c] = "ignore"; continue; }
      if (k !== "ignore" && used[k]) k = "ignore";
      if (k !== "ignore") used[k] = true;
      fields[c] = k;
    }
    // A strong label (Hostname) wins over a weak one (Server). A weak label
    // column then usually holds the role.
    var strong = hostCands.filter(function (x) { return !WEAK_HOST.test(t(headers[x]).toLowerCase()); });
    var hostCol = strong.length ? strong[0] : (hostCands.length ? hostCands[0] : -1);
    if (hostCol >= 0) { fields[hostCol] = "hostname"; used.hostname = true; }
    if (strong.length) {
      hostCands.forEach(function (x) {
        if (x !== hostCol && WEAK_HOST.test(t(headers[x]).toLowerCase()) && !used.role) { fields[x] = "role"; used.role = true; }
      });
    }
    // Content based IP detection for unlabeled or oddly labeled columns.
    for (c = 0; c < w; c++) {
      if (fields[c] !== "ignore" || ipCols.indexOf(c) >= 0 || hostCands.indexOf(c) >= 0 || !colIpContent(grid, hdrIdx, c)) continue;
      var lab2 = t(headers[c]);
      if (classify(lab2) === "secret") continue;
      if (/new/i.test(lab2)) { if (!used.newIp) { fields[c] = "newIp"; used.newIp = true; } }
      else ipCols.push(c);
    }
    ipCols.sort(function (a, b) { return a - b; });
    var main = -1;
    for (i = 0; i < ipCols.length && main < 0; i++) if (!SECOND_IP.test(t(headers[ipCols[i]]))) main = ipCols[i];
    if (main < 0 && ipCols.length) main = ipCols[0];
    ipCols.forEach(function (x) { fields[x] = x === main ? "ip" : "ip2"; });
    if (main >= 0) used.ip = true;
    if (!used.hostname && structureOk) {
      for (c = 0; c < w; c++) {
        if (fields[c] !== "ignore" || classify(headers[c]) === "secret") continue;
        var cnt = 0, hh = 0;
        for (var rr = hdrIdx + 1; rr < grid.length; rr++) {
          var vv = g(grid, rr, c);
          if (vv) { cnt++; if (looksLikeHost(vv)) hh++; }
        }
        if (cnt >= 2 && hh / cnt >= 0.7) { fields[c] = "hostname"; used.hostname = true; break; }
      }
    }
    return fields;
  }

  function guessColFields(grid, lc) {
    var fields = {}, used = {};
    for (var r = 0; r < grid.length; r++) {
      var label = g(grid, r, lc);
      if (!label) { fields[r] = "ignore"; continue; }
      var k = kindFromLabel(label, classify(label));
      if (k === "ip" && used.ip) { fields[r] = "ip2"; continue; }
      if (k !== "ignore" && used[k]) k = "ignore";
      if (k !== "ignore") used[k] = true;
      fields[r] = k;
    }
    return fields;
  }

  // The text of a section heading row, or null. A heading is a row with text in
  // exactly one cell. A single cell that is a plain server name (digits, dots,
  // hyphens) in a name column is a server, unless it names an ESXi host.
  // A single cell in a role column is kept as a role when roleCols is given.
  function sectionHeadingText(grid, r, skipCols, nameCols, roleCols) {
    var row = grid[r] || [], filled = [];
    row.forEach(function (x, i) { if (cv(x) !== "" && !skipCols[i]) filled.push(i); });
    // A banner repeated across several cells (merged or exported that way) is still one heading.
    if (filled.length > 1) {
      var firstTxt = cv(row[filled[0]]);
      if (filled.every(function (i) { return cv(row[i]) === firstTxt; })) filled = [filled[0]];
    }
    if (filled.length !== 1) return null;
    var ci = filled[0], txt = cv(row[ci]);
    if (IPV4.test(txt)) return null;
    if (roleCols && roleCols.indexOf(ci) >= 0) return null;
    if (nameCols.indexOf(ci) >= 0 && looksLikeHost(txt) && /[\d._-]/.test(txt) && !ESXI_HOST.test(txt)) return null;
    return txt;
  }

  function guessSectionMode(grid, m, sec) {
    var nameCols = nameColsOf(m, sec), roleCols = roleColsOf(m, sec), siteMapped = false, roleMapped = roleCols.length > 0, plain = [];
    Object.keys(m.fields).forEach(function (c) {
      if (m.fields[c] === "site") siteMapped = true;
      if (m.fields[c] === "descr") roleMapped = true;
    });
    for (var r = m.headerRow + 1; r < grid.length; r++) {
      var h = sectionHeadingText(grid, r, sec.cols, nameCols, roleCols);
      if (h === null || STATE_RE.test(h) || ESXI_HOST.test(h)) continue;
      plain.push(h);
    }
    if (!plain.length) return "ignore";
    if (roleMapped && siteMapped) return plain.some(function (h) { return SITE_WORD.test(h); }) ? "site" : "role";
    if (roleMapped) return "role";
    return "site";
  }

  RB.guessMapping = function (grid, force) {
    force = force || {};
    if (force.headerRow !== undefined && force.headerRow !== null) force = Object.assign({}, force, { headerRow: nonNeg(force.headerRow) });
    if (force.labelCol !== undefined && force.labelCol !== null) force = Object.assign({}, force, { labelCol: nonNeg(force.labelCol) });
    var hdr = bestHeaderRow(grid), info = labelColumnInfo(grid);
    var hdrOk = hdrIsOk(grid, hdr), colOk = info.score >= 3;
    var layout = force.layout || ((colOk && info.score > hdr.score) ? "cols" : "rows");
    var m = { layout: layout, headerRow: Math.max(hdr.idx, 0), labelCol: info.col >= 0 ? info.col : 0, fields: {}, sectionMode: "ignore", keepNoHost: false, foldRows: false, sideFromRole: false, newRows: "fold", confidence: "low" };
    if (force.headerRow !== undefined && force.headerRow !== null) m.headerRow = force.headerRow;
    if (force.labelCol !== undefined && force.labelCol !== null) m.labelCol = force.labelCol;
    var structureOk;
    if (layout === "cols") {
      m.fields = guessColFields(grid, m.labelCol);
      structureOk = colOk;
    } else {
      structureOk = hdrOk;
      m.fields = guessRowFields(grid, m.headerRow, structureOk);
    }
    var sec = RB.secretIndexes(grid, m);
    Object.keys(sec.cols).forEach(function (c) { m.fields[c] = "ignore"; });
    Object.keys(sec.rows).forEach(function (r) { m.fields[r] = "ignore"; });
    if (layout !== "cols") {
      m.sectionMode = guessSectionMode(grid, m, sec);
      // Probe with the optional behaviours on to choose sensible defaults.
      var probe = JSON.parse(JSON.stringify(m));
      probe.keepNoHost = true; probe.foldRows = true;
      var pc = { warnings: [], notes: [], secretCells: {}, skipped: 0, domain: "" };
      var res = applyRows(grid, probe, sec, pc);
      m.keepNoHost = pc.kept >= 2 && pc.kept >= 0.3 * res.length;
      m.foldRows = pc.folded >= 1;
      if (!res.some(function (s) { return s.side; })) {
        var withRole = res.filter(function (s) { return s.role; });
        var derived = withRole.filter(function (s) { return deriveSide(s.role); });
        m.sideFromRole = derived.length >= 2 && derived.length * 2 >= withRole.length;
      }
    }
    var mapped = 0, hasHost = false;
    Object.keys(m.fields).forEach(function (k) {
      if (m.fields[k] !== "ignore") mapped++;
      if (m.fields[k] === "hostname") hasHost = true;
    });
    if (hasHost && mapped >= 2 && (structureOk || force.layout)) m.confidence = "high";
    return m;
  };

  // For the preview: the heading text if row r is a section heading, else null.
  RB.sectionHeading = function (grid, r, mapping) {
    mapping = normMapping(mapping);
    if (mapping.layout === "cols") return null;
    var sec = RB.secretIndexes(grid, mapping);
    return sectionHeadingText(grid, r, sec.cols, nameColsOf(mapping, sec), mapping.keepNoHost ? roleColsOf(mapping, sec) : null);
  };

  function rowRole(grid, r, cols) {
    var pass, i;
    for (pass = 0; pass < 2; pass++) {
      var want = pass === 0 ? "role" : "descr";
      for (i = 0; i < cols.length; i++) {
        if (cols[i][1] !== want) continue;
        var v = g(grid, r, cols[i][0]);
        if (v && !isSecretText(v) && !isCredCell(v)) return v;
      }
    }
    return "";
  }

  var NEW_HEAD = /\bproposed\b|\btarget\b|\bfuture\b|\bnew\b.*\b(servers?|vms?|hosts?|build|environment|machines?|systems?|nodes?)\b/i;
  var CUR_HEAD = /\b(current|existing|old|as[\s-]?is)\b/i;

  // Rows under a New or Proposed heading: fill New hostname and New IP of the matching
  // current server with the same role and side. Rows that match nothing are kept as
  // servers so none are lost. Returns the number not matched.
  function foldNewRows(out, newRows, ctx) {
    var used = {}, lost = 0;
    function same(a, b) { return a && b && a.toLowerCase() === b.toLowerCase(); }
    newRows.forEach(function (ns) {
      var idx = -1, i, cands = [];
      for (i = 0; i < out.length; i++) {
        if (used[i]) continue;
        if (same(out[i].role, ns.role) && (out[i].side === ns.side || !out[i].side || !ns.side)) cands.push(i);
      }
      if (cands.length) idx = cands[0];
      var rowNo = ns._r;
      delete ns._r;
      if (idx < 0) {
        ctx.rowKinds[rowNo] = "server";
        out.push(ns);
        lost++;
        return;
      }
      used[idx] = true;
      var tgt = out[idx];
      if (!tgt.newHostname) tgt.newHostname = ns.newHostname || ns.hostname;
      if (!tgt.newIp) tgt.newIp = ns.newIp || ns.ip;
      ctx.newFolded++;
    });
    return lost;
  }

  function applyRows(grid, mapping, sec, ctx) {
    var hdr = mapping.headerRow || 0, headers = grid[hdr] || [], fields = mapping.fields || {};
    var cols = [], hostCol, fqdnCol;
    Object.keys(fields).map(Number).sort(function (a, b) { return a - b; }).forEach(function (c) {
      var f = fields[c];
      if (FIELD_KEYS.indexOf(f) < 0 || f === "ignore" || f === "ip2" || sec.cols[c]) return;
      cols.push([c, f]);
      if (f === "hostname" && hostCol === undefined) hostCol = c;
      if (f === "fqdn" && fqdnCol === undefined) fqdnCol = c;
    });
    ctx.kept = 0; ctx.folded = 0; ctx.blocks = 0; ctx.rowKinds = {}; ctx.newFolded = 0; ctx.newHeading = false; ctx.newIgnored = 0; ctx.newUnmatched = 0;
    var newMode = mapping.newRows === "ignore" || mapping.newRows === "asis" ? mapping.newRows : "fold";
    var inNew = false, newRows = [];
    Object.keys(sec.cols).forEach(function (c) {
      ctx.warnings.push("Column " + safeLabel(t(headers[c])) + " looks like it holds a password, key, token or SNMP community string. It was not read or copied. Remove it from the file.");
    });
    if (hostCol === undefined && fqdnCol === undefined && !mapping.keepNoHost) {
      ctx.warnings.push("No column is set as Hostname or FQDN, so no servers can be read. Set one column to Hostname.");
      return [];
    }
    var nameCols = [hostCol, fqdnCol].filter(function (x) { return x !== undefined; });
    var roleCols = mapping.keepNoHost ? roleColsOf(mapping, sec) : null;
    var hostHeader = nameCols.length ? t(headers[nameCols[0]]).toLowerCase() : "";
    var blocks = credBlockRows(grid, hdr, sec, nameCols);
    var out = [], currentSite = "", currentRole = "";
    for (var r = hdr + 1; r < grid.length; r++) {
      var row = grid[r];
      if (blocks[r]) {
        ctx.blocks++; ctx.rowKinds[r] = "block";
        if (!ctx.credNote) { ctx.credNote = true; ctx.warnings.push("A block of credential labels (for example a password or app id label) was found in the data rows. It was not read or copied. Remove it from the file."); }
        continue;
      }
      if (rowIsEmpty(row)) continue;
      var heading = sectionHeadingText(grid, r, sec.cols, nameCols, roleCols);
      if (heading !== null) {
        ctx.rowKinds[r] = "heading";
        if (!isSecretText(heading) && !ESXI_HOST.test(heading)) {
          if (NEW_HEAD.test(heading)) { inNew = true; ctx.newHeading = true; }
          else if (CUR_HEAD.test(heading)) inNew = false;
        }
        if (isSecretText(heading)) ctx.secretCells["row " + (r + 1)] = true;
        else if (mapping.sectionMode === "site" && heading.length <= 60) currentSite = heading;
        else if (mapping.sectionMode === "role" && heading.length <= 60) currentRole = heading;
        continue;
      }
      var name = hostCol !== undefined ? g(grid, r, hostCol) : "";
      if (!name && fqdnCol !== undefined) {
        var fv = g(grid, r, fqdnCol);
        if (fv && !IPV4.test(fv)) name = fv.split(".")[0];
      }
      var ownRole = "";
      if (name) {
        if (name.toLowerCase() === hostHeader || !looksLikeHost(name)) { ctx.skipped++; ctx.rowKinds[r] = "skipped"; continue; }
      } else {
        ownRole = rowRole(grid, r, cols);
        var hasIp = row.some(function (x, i) { return !sec.cols[i] && IPV4.test(cv(x)); });
        var prev = out.length ? out[out.length - 1] : null;
        if (mapping.foldRows && prev && hasIp && (!ownRole || ownRole === prev.role)) { ctx.folded++; ctx.rowKinds[r] = "folded"; continue; }
        if (!(mapping.keepNoHost && ownRole)) { ctx.skipped++; ctx.rowKinds[r] = "skipped"; continue; }
        ctx.kept++;
      }
      if (inNew && newMode === "ignore") { ctx.newIgnored++; ctx.rowKinds[r] = "newignored"; continue; }
      var srv = makeServer(), done = {};
      cols.forEach(function (cf) {
        if (done[cf[1]]) return;
        var v = g(grid, r, cf[0]);
        if (v) done[cf[1]] = true;
        applyField(srv, cf[1], v, ctx, "row " + (r + 1));
      });
      if (!srv.hostname && name) srv.hostname = name.split(".")[0];
      row.forEach(function (cell, ci) {
        if (sec.cols[ci]) return;
        var tc = cv(cell);
        if (hostOrIpShaped(tc) ? isSecretValue(tc) : isSecretText(tc)) ctx.secretCells["row " + (r + 1)] = true;
      });
      if (!srv.site && currentSite) srv.site = currentSite;
      finishServer(srv, ctx);
      if (!srv.role && currentRole) srv.role = currentRole;
      if (mapping.sideFromRole && !srv.side) srv.side = deriveSide(srv.role);
      if (inNew && newMode === "fold") { ctx.rowKinds[r] = "newfolded"; srv._r = r; newRows.push(srv); continue; }
      ctx.rowKinds[r] = name ? "server" : "kept";
      out.push(srv);
    }
    if (newRows.length) ctx.newUnmatched = foldNewRows(out, newRows, ctx);
    return out;
  }

  function applyCols(grid, mapping, sec, ctx) {
    var lc = mapping.labelCol || 0, fields = mapping.fields || {}, rows = [], nameRow, fqdnRow;
    Object.keys(fields).map(Number).sort(function (a, b) { return a - b; }).forEach(function (r) {
      var f = fields[r];
      if (FIELD_KEYS.indexOf(f) < 0 || f === "ignore" || f === "ip2" || sec.rows[r]) return;
      rows.push([r, f]);
      if (f === "hostname" && nameRow === undefined) nameRow = r;
      if (f === "fqdn" && fqdnRow === undefined) fqdnRow = r;
    });
    Object.keys(sec.rows).forEach(function (r) {
      ctx.warnings.push("Row labeled " + safeLabel(g(grid, +r, lc)) + " looks like it holds a password, key, token or SNMP community string. It was not read or copied. Remove it from the file.");
    });
    if (nameRow === undefined && fqdnRow === undefined) {
      ctx.warnings.push("No row is set as Hostname or FQDN, so no servers can be read. Set one row label to Hostname.");
      return [];
    }
    var out = [], width = gridWidth(grid);
    for (var c = lc + 1; c < width; c++) {
      var name = nameRow !== undefined ? g(grid, nameRow, c) : "";
      if (!name && fqdnRow !== undefined) {
        var fv = g(grid, fqdnRow, c);
        if (fv && !IPV4.test(fv)) name = fv.split(".")[0];
      }
      if (!name) {
        for (var rr = 0; rr < grid.length; rr++) if (!sec.rows[rr] && g(grid, rr, c)) { ctx.skipped++; break; }
        continue;
      }
      if (!looksLikeHost(name)) { ctx.skipped++; continue; }
      var srv = makeServer(), done = {};
      rows.forEach(function (rf) {
        if (done[rf[1]]) return;
        var v = g(grid, rf[0], c);
        if (v) done[rf[1]] = true;
        applyField(srv, rf[1], v, ctx, "column " + (c + 1));
      });
      if (!srv.hostname) srv.hostname = name.split(".")[0];
      for (var r3 = 0; r3 < grid.length; r3++) {
        if (sec.rows[r3]) continue;
        var tc = g(grid, r3, c);
        if (hostOrIpShaped(tc) ? isSecretValue(tc) : isSecretText(tc)) ctx.secretCells["column " + (c + 1)] = true;
      }
      finishServer(srv, ctx);
      if (mapping.sideFromRole && !srv.side) srv.side = deriveSide(srv.role);
      out.push(srv);
    }
    return out;
  }

  var FIELD_NAMES = { hostname: "Hostname", fqdn: "FQDN", ip: "IP address", role: "Role", site: "Site", side: "Side", version: "Version", newHostname: "New hostname", newIp: "New IP", domain: "Domain", descr: "Description" };
  // Fields set on more than one column or row. Only the first filled value is used.
  function duplicateFields(mapping, sec) {
    var counts = {}, out = [], lockedSet = mapping.layout === "cols" ? sec.rows : sec.cols;
    Object.keys(mapping.fields || {}).forEach(function (k) {
      var f = mapping.fields[k];
      if (!FIELD_NAMES[f] || lockedSet[k]) return;
      counts[f] = (counts[f] || 0) + 1;
    });
    Object.keys(counts).forEach(function (f) {
      if (counts[f] > 1) out.push(FIELD_NAMES[f] + " is set on " + counts[f] + " " + (mapping.layout === "cols" ? "rows" : "columns") + ". Only the first filled value is used for each server.");
    });
    return out;
  }

  var SHEET_WARNING = "This sheet does not look like a server list. Try another sheet or the paste option.";
  RB.SHEET_WARNING = SHEET_WARNING;

  RB.applyMapping = function (grid, mapping) {
    mapping = normMapping(mapping || RB.guessMapping(grid));
    var ctx = { warnings: [], notes: [], secretCells: {}, badCells: {}, skipped: 0, domain: "", kept: 0, folded: 0, blocks: 0, rowKinds: {} };
    var gaps = [], warnings = [];
    var sec = RB.secretIndexes(grid, mapping);
    var dupFields = duplicateFields(mapping, sec);
    var servers = mapping.layout === "cols" ? applyCols(grid, mapping, sec, ctx) : applyRows(grid, mapping, sec, ctx);
    ctx.warnings.forEach(function (w) { warnings.push(w); });
    addGapsAndDuplicates(servers, ctx, gaps, warnings);
    dupFields.forEach(function (d) { gaps.push(d); });
    if (ctx.newFolded) gaps.push(ctx.newFolded + " row(s) under a New heading were used as the New hostname and New IP of matching current servers.");
    if (ctx.newUnmatched) gaps.push(ctx.newUnmatched + " row(s) under a New heading matched no current server by role and side, so they were added as servers. Check them.");
    if (ctx.newIgnored) gaps.push(ctx.newIgnored + " row(s) under a New heading were ignored.");
    if (ctx.newHeading && mapping.newRows === "asis") warnings.push("Rows under a New heading were read as current servers. Check the table for duplicates.");
    if (ctx.folded) gaps.push(ctx.folded + " row(s) with no hostname but an IP were treated as part of the server above. The extra IP is not used.");
    return {
      servers: servers, gaps: gaps, warnings: warnings, domain: ctx.domain || "",
      info: { folded: ctx.folded, kept: ctx.kept, blocks: ctx.blocks, skipped: ctx.skipped, newHeading: !!ctx.newHeading, newFolded: ctx.newFolded || 0, newIgnored: ctx.newIgnored || 0, newUnmatched: ctx.newUnmatched || 0, dupFields: dupFields },
      rowKinds: ctx.rowKinds
    };
  };

  // The warning text when the sheet has fewer than 2 server-like rows, else "".
  RB.sheetWarning = function (grid, mapping) {
    var r = RB.applyMapping(grid, mapping || RB.guessMapping(grid));
    return r.servers.length < 2 ? SHEET_WARNING : "";
  };

  RB.maskGrid = function (grid, mapping) {
    mapping = normMapping(mapping || RB.guessMapping(grid));
    var sec = RB.secretIndexes(grid, mapping);
    var colsLayout = mapping.layout === "cols", fields = mapping.fields || {};
    function unmapped(r, c) {
      var f = fields[colsLayout ? r : c];
      return !f || f === "ignore";
    }
    var blocks = mapping.layout === "cols" ? {} : credBlockRows(grid, mapping.headerRow || 0, sec, nameColsOf(mapping, sec));
    return grid.map(function (row, r) {
      return row.map(function (cell, c) {
        var tc = t(cell);
        if (!tc) return "";
        if (sec.cols[c] || sec.rows[r] || blocks[r]) return HIDDEN;
        if (hostOrIpShaped(tc) ? isSecretValue(tc) : isSecretText(tc)) return HIDDEN;
        if (unmapped(r, c) && passwordShaped(tc)) return HIDDEN;
        return tc;
      });
    });
  };

  // Index of the sheet that yields the most servers with the automatic guess.
  RB.bestSheetIndex = function (sheets) {
    var best = 0, bestN = -1;
    sheets.forEach(function (s, i) {
      var n = 0;
      try { n = RB.applyMapping(s.grid, RB.guessMapping(s.grid)).servers.length; } catch (e) { n = 0; }
      if (n > bestN) { bestN = n; best = i; }
    });
    return best;
  };

  RB.parseWorksheet = function (file, preferredSheet) {
    return RB.readGrids(file, "file").then(function (rg) {
      if (!rg.sheets.length) {
        return { sheets: [], chosenSheet: "", servers: [], gaps: [], warnings: rg.warnings.slice(), domain: "" };
      }
      var results = rg.sheets.map(function (s) {
        return { name: s.name, res: RB.applyMapping(s.grid, RB.guessMapping(s.grid)) };
      });
      var pick = null;
      if (preferredSheet) pick = results.filter(function (x) { return x.name === preferredSheet; })[0] || null;
      if (!pick) results.forEach(function (x) { if (!pick || x.res.servers.length > pick.res.servers.length) pick = x; });
      var res = { sheets: results.map(function (x) { return x.name; }), chosenSheet: pick.name, servers: pick.res.servers, gaps: pick.res.gaps, warnings: [], domain: pick.res.domain };
      if (!pick.res.servers.length) {
        res.warnings.push("No server rows were found. Check that the sheet has a header row with a name column (for example Hostname or Device Name), or one column per server with labels on the left.");
      } else {
        var usable = results.filter(function (x) { return x.res.servers.length > 0; });
        if (!preferredSheet && usable.length > 1) {
          res.warnings.push("Several sheets look usable (" + usable.map(function (x) { return x.name; }).join(", ") + "). Using " + pick.name + ". Confirm this is the right sheet.");
        }
      }
      pick.res.warnings.forEach(function (w) { res.warnings.push(w); });
      return res;
    });
  };
})();
