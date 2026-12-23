/* Word runbook export. Uses the global `docx` (docx@8.5.0 UMD build).
   Public API: RB.makeDocx(model) -> Promise<Blob>
   Customer data stays in the browser. */
(function () {
  "use strict";
  window.RB = window.RB || {};

  var BLUE = "009AC7", GRAY = "5F6062", GOLD = "8B6900", HDR = "007395";
  var RED = "FF0000", ALT = "F2F2F2", WHITE = "FFFFFF", GREEN = "B2BB1E";
  var EMPH_FILL = "FFF4D6"; // light gold tint for STOP and HOLD rows
  var BORDER = "BFBFBF";
  var PH_RE = /(<[^<>]+>)/;
  var PH_FULL = /^<[^<>]+>$/;

  // Landscape Letter in DXA: 15840 wide, 0.7 inch margins (1008) -> 13824 text width.
  var PAGE_W = 15840, PAGE_H = 12240, MARGIN = 1008;
  var TEXT_W = PAGE_W - 2 * MARGIN; // 13824

  // Strip characters that are invalid in XML 1.0 (they corrupt the .docx).
  function str(v) { return v === null || v === undefined ? "" : String(v).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, ""); }

  // Hostnames, IPs and FQDNs are shown in Consolas. monoRe is rebuilt per document
  // so that the server names in the model are also matched when they have no dot.
  var BASE_MONO = "\\b\\d{1,3}(?:\\.\\d{1,3}){3}\\b|\\b[a-z0-9][a-z0-9-]*(?:\\.[a-z][a-z0-9-]*)+\\b";
  var monoRe = new RegExp("(" + BASE_MONO + ")", "gi");
  function buildMonoRe(model) {
    var names = {};
    (model.servers || []).forEach(function (s) {
      [s.hostname, s.fqdn, s.newHostname].forEach(function (v) {
        v = str(v).trim();
        if (v.length >= 3 && !/[<>]/.test(v)) { names[v] = true; }
      });
    });
    var list = Object.keys(names).sort(function (a, b) { return b.length - a.length; })
      .map(function (n) { return n.replace(/[.*+?^${}()|[\]\\]/g, "\\$&"); });
    var src = (list.length ? "(?<![A-Za-z0-9-])(?:" + list.join("|") + ")(?![A-Za-z0-9-])|" : "") + BASE_MONO;
    try { monoRe = new RegExp("(" + src + ")", "gi"); }
    catch (e) { monoRe = new RegExp("(" + BASE_MONO + ")", "gi"); }
  }
  function splitMono(text) {
    var out = [], last = 0, m;
    monoRe.lastIndex = 0;
    while ((m = monoRe.exec(text)) !== null) {
      if (m[0] === "") { monoRe.lastIndex++; continue; }
      if (m.index > last) { out.push({ text: text.slice(last, m.index), mono: false }); }
      out.push({ text: m[0], mono: true });
      last = m.index + m[0].length;
    }
    if (last < text.length) { out.push({ text: text.slice(last), mono: false }); }
    return out;
  }

  function checkWidths(w) {
    var s = w.reduce(function (a, b) { return a + b; }, 0);
    if (s > TEXT_W) { throw new Error("Table widths exceed text width: " + s); }
    return w;
  }

  // Build runs for a text. Placeholders like <Name> become red runs.
  // opts: size (pt), bold, color, font, italics
  function makeRuns(D, text, opts) {
    opts = opts || {};
    var out = [];
    var lines = str(text).split("\n");
    lines.forEach(function (line, li) {
      var pendingBreak = li > 0;
      line.split(PH_RE).forEach(function (part) {
        if (!part) { return; }
        var isPh = PH_FULL.test(part);
        var pieces = isPh ? [{ text: part, mono: false }] : splitMono(part);
        pieces.forEach(function (pc) {
          var cfg = {
            text: pc.text,
            font: pc.mono ? "Consolas" : (opts.font || "Arial"),
            size: Math.round((opts.size || 11) * 2),
            bold: !!opts.bold || isPh,
            italics: !!opts.italics,
            color: isPh ? RED : (opts.color || GRAY)
          };
          if (pendingBreak) { cfg.break = 1; pendingBreak = false; }
          out.push(new D.TextRun(cfg));
        });
      });
      // an empty line still needs its break
      if (pendingBreak) { out.push(new D.TextRun({ text: "", break: 1 })); }
    });
    return out;
  }

  function para(D, text, opts) {
    opts = opts || {};
    return new D.Paragraph({
      children: makeRuns(D, text, opts),
      spacing: { before: opts.before || 0, after: opts.after === undefined ? 120 : opts.after },
      alignment: opts.align,
      pageBreakBefore: !!opts.pageBreakBefore,
      keepNext: !!opts.keepNext
    });
  }

  function heading(D, level, text, pageBreakBefore) {
    var lv = { 1: D.HeadingLevel.HEADING_1, 2: D.HeadingLevel.HEADING_2, 3: D.HeadingLevel.HEADING_3 }[level];
    var col = { 1: BLUE, 2: GRAY, 3: GOLD }[level];
    var sz = { 1: 14, 2: 12, 3: 11 }[level];
    return new D.Paragraph({
      heading: lv,
      pageBreakBefore: !!pageBreakBefore,
      keepNext: true,
      children: makeRuns(D, text, { size: sz, bold: true, color: col })
    });
  }

  function border(D) {
    var b = { style: D.BorderStyle.SINGLE, size: 4, color: BORDER };
    return { top: b, bottom: b, left: b, right: b };
  }

  function cell(D, content, width, o) {
    o = o || {};
    var paras = (Array.isArray(content) ? content : [content]).map(function (t) {
      return new D.Paragraph({
        children: makeRuns(D, t, { size: o.size || 9, bold: o.bold, color: o.color, font: o.font }),
        spacing: { before: 20, after: 20 }
      });
    });
    return new D.TableCell({
      children: paras,
      width: { size: width, type: D.WidthType.DXA },
      shading: { type: D.ShadingType.CLEAR, color: "auto", fill: o.fill || WHITE },
      margins: { top: 40, bottom: 40, left: 80, right: 80 },
      verticalAlign: D.VerticalAlign.TOP
    });
  }

  // headers: array of strings. rows: array of arrays (string or {text|lines, ...}).
  // monoCols: indexes rendered in Consolas. rowFmt(rowIndex,row) -> {fill,bold,color} optional.
  function table(D, headers, rows, widths, monoCols, rowFmt) {
    checkWidths(widths);
    monoCols = monoCols || [];
    var total = widths.reduce(function (a, b) { return a + b; }, 0);
    var hdrRow = new D.TableRow({
      tableHeader: true,
      cantSplit: true,
      children: headers.map(function (h, i) {
        return cell(D, h, widths[i], { fill: HDR, color: WHITE, bold: true });
      })
    });
    var body = rows.map(function (r, n) {
      var fmt = (rowFmt && rowFmt(n, r)) || {};
      return new D.TableRow({
        cantSplit: true,
        children: r.map(function (v, i) {
          return cell(D, v, widths[i], {
            fill: fmt.fill || (n % 2 === 0 ? ALT : WHITE),
            bold: fmt.bold,
            color: fmt.color,
            font: monoCols.indexOf(i) >= 0 ? "Consolas" : "Arial"
          });
        })
      });
    });
    return new D.Table({
      width: { size: total, type: D.WidthType.DXA },
      columnWidths: widths,
      layout: D.TableLayoutType.FIXED,
      borders: {
        top: { style: D.BorderStyle.SINGLE, size: 4, color: BORDER },
        bottom: { style: D.BorderStyle.SINGLE, size: 4, color: BORDER },
        left: { style: D.BorderStyle.SINGLE, size: 4, color: BORDER },
        right: { style: D.BorderStyle.SINGLE, size: 4, color: BORDER },
        insideHorizontal: { style: D.BorderStyle.SINGLE, size: 4, color: BORDER },
        insideVertical: { style: D.BorderStyle.SINGLE, size: 4, color: BORDER }
      },
      rows: [hdrRow].concat(body)
    });
  }

  function spacer(D) { return new D.Paragraph({ children: [], spacing: { after: 120 } }); }

  function isoDay(d) { return str(d).slice(0, 10); }

  function buildServerTable(D, model) {
    var ext = model.upgradeType === "new_build" || model.upgradeType === "mixed";
    var headers = ["#", "Role", "Hostname", "FQDN", "IP", "Site", "Side", "Version"];
    var widths = [500, 1700, 2600, 3600, 1700, 1200, 800, 1724];
    var mono = [2, 3, 4];
    if (ext) {
      headers = headers.concat(["New hostname", "New IP"]);
      widths = [450, 1300, 1900, 2500, 1300, 900, 600, 1100, 2174, 1600];
      mono = [2, 3, 4, 8, 9];
    }
    var rows = (model.servers || []).map(function (s, i) {
      var r = [str(s.n || i + 1), s.role, s.hostname, s.fqdn, s.ip, s.site, s.side, s.version];
      if (ext) { r.push(s.newHostname, s.newIp); }
      return r.map(str);
    });
    if (!rows.length) { return para(D, "No servers listed. <Server inventory>"); }
    return table(D, headers, rows, widths, mono);
  }

  function buildStepSection(D, sec) {
    var widths = [700, 1300, 4400, 2900, 2700, 900, 924];
    var headers = ["ID", "Owner", "Action", "Check", "Expected result", "Result", "Initials"];
    var kinds = [];
    var rows = (sec.rows || []).map(function (r) {
      kinds.push(r.kind || null);
      var check = str(r.check);
      if (r.kind === "HOLD") {
        check = [check, "Approver: ____  Time: ____"].filter(function (x) { return x; });
      }
      var action = str(r.action);
      return [str(r.id), str(r.owner || "<Owner>"), action, check, str(r.expected), "", ""];
    });
    return table(D, headers, rows, widths, [], function (n) {
      if (kinds[n]) { return { fill: EMPH_FILL, bold: true, color: GOLD }; }
      return null;
    });
  }

  function buildCover(D, model) {
    var cur = str(model.current) || "<Current version>";
    var tgt = str(model.target) || "<Target version>";
    var cust = str(model.customer) || "<Customer Name>";
    var kids = [];
    for (var i = 0; i < 4; i++) { kids.push(new D.Paragraph({ children: [] })); }
    kids.push(para(D, "UCCE Upgrade Runbook", { size: 28, bold: true, color: BLUE, after: 160 }));
    kids.push(new D.Paragraph({
      children: [new D.TextRun({ text: " ", size: 4 })],
      border: { bottom: { style: D.BorderStyle.SINGLE, size: 18, color: GREEN, space: 1 } },
      spacing: { after: 240 }
    }));
    kids.push(para(D, cur + " to " + tgt, { size: 16, bold: true, after: 200 }));
    kids.push(para(D, "Customer: " + cust, { size: 14, after: 120 }));
    kids.push(para(D, "Revision: " + str(model.revision), { size: 12, after: 120 }));
    kids.push(para(D, "Date: " + isoDay(model.date), { size: 12, after: 120 }));
    return kids;
  }

  function buildDocument(D, model) {
    var children = [];

    // Cover
    children = children.concat(buildCover(D, model));

    // Table of contents
    children.push(heading(D, 1, "Table of Contents", true));
    children.push(new D.TableOfContents("Table of Contents", { hyperlink: true, headingStyleRange: "1-2" }));
    children.push(para(D, "If the table above is empty, right click it in Word and choose Update Field, then Update entire table.", { size: 9, italics: true, before: 120 }));

    // Revision history
    children.push(heading(D, 1, "Revision History", true));
    children.push(table(D, ["Revision", "Date", "Author", "Change"], [[
      str(model.revision).replace(/\s*\(draft\)\s*$/, "") || "0.1",
      isoDay(model.date),
      "<Author>",
      "Draft generated by the UCCE Upgrade Runbook Builder, tool version " + str(model.toolVersion)
    ]], checkWidths([1600, 2000, 3600, 6624])));

    // Section 1
    children.push(heading(D, 1, "1.0 Summary", true));
    children.push(table(D, ["Item", "Value"], (model.summary || []).map(function (p) { return [str(p[0]), str(p[1])]; }), [3000, 10824]));
    children.push(spacer(D));
    children.push(heading(D, 2, "1.1 Server inventory"));
    children.push(buildServerTable(D, model));
    children.push(para(D, "FQDNs are the hostname plus the domain entered in the builder. Confirm they are correct.", { size: 9, before: 120 }));

    // Section 2
    children.push(heading(D, 1, "2.0 Open Items", true));
    if ((model.openItems || []).length) {
      children.push(table(D, ["Item", "Value or action", "Owner"],
        model.openItems.map(function (o) { return [str(o.item), str(o.value), str(o.owner || "<Owner>")]; }),
        [7000, 4800, 2024]));
    } else {
      children.push(para(D, "No open items. Every placeholder input was provided."));
    }

    // Sections 3 to 12
    (model.sections || []).forEach(function (sec) {
      children.push(heading(D, 1, sec.num + ".0 " + str(sec.title), true));
      children.push(buildStepSection(D, sec));
    });

    // Section 13
    children.push(heading(D, 1, "13.0 Risks and Open Questions", true));
    children.push(table(D, ["Risk", "Impact", "Mitigation", "Owner", "Status"],
      (model.risks || []).map(function (r) {
        return [str(r.risk), str(r.impact), str(r.mitigation), str(r.owner || "<Owner>"), str(r.status)];
      }), [3600, 2900, 3600, 1900, 1824]));

    // Section 14
    children.push(heading(D, 1, "14.0 Contact and Escalation List", true));
    children.push(table(D, ["Role", "Name", "Phone", "Email"],
      (model.contacts || []).map(function (c) { return [str(c.role), str(c.name), str(c.phone), str(c.email)]; }),
      [3400, 3400, 3000, 4024]));

    var cust = str(model.customer) || "<Customer Name>";
    var header = new D.Header({
      children: [new D.Paragraph({
        alignment: D.AlignmentType.RIGHT,
        children: makeRuns(D, "UCCE Upgrade Runbook  |  " + cust, { size: 9, color: GRAY })
      })]
    });
    var footer = new D.Footer({
      children: [new D.Paragraph({
        alignment: D.AlignmentType.CENTER,
        children: [
          new D.TextRun({ text: "Page ", font: "Arial", size: 18, color: GRAY }),
          new D.TextRun({ children: [D.PageNumber.CURRENT], font: "Arial", size: 18, color: GRAY }),
          new D.TextRun({ text: " of ", font: "Arial", size: 18, color: GRAY }),
          new D.TextRun({ children: [D.PageNumber.TOTAL_PAGES], font: "Arial", size: 18, color: GRAY })
        ]
      })]
    });

    function hStyle(size, color) {
      return {
        run: { font: "Arial", size: size * 2, bold: true, color: color },
        paragraph: { spacing: { before: 240, after: 120 }, keepNext: true }
      };
    }

    return new D.Document({
      creator: "UCCE Upgrade Runbook Builder",
      title: "UCCE Upgrade Runbook",
      features: { updateFields: true },
      styles: {
        default: {
          document: { run: { font: "Arial", size: 22, color: GRAY } },
          heading1: hStyle(14, BLUE),
          heading2: hStyle(12, GRAY),
          heading3: hStyle(11, GOLD)
        }
      },
      sections: [{
        properties: {
          page: {
            // docx 8 swaps width and height when orientation is LANDSCAPE, so give portrait values.
            size: { orientation: D.PageOrientation.LANDSCAPE, width: PAGE_H, height: PAGE_W },
            margin: { top: MARGIN, bottom: MARGIN, left: MARGIN, right: MARGIN, header: 500, footer: 500 }
          }
        },
        headers: { default: header },
        footers: { default: footer },
        children: children
      }]
    });
  }

  RB.makeDocx = function (model) {
    return new Promise(function (resolve, reject) {
      try {
        var D = window.docx;
        if (!D) { throw new Error("The docx library did not load."); }
        buildMonoRe(model);
        var doc = buildDocument(D, model);
        D.Packer.toBlob(doc).then(resolve, reject);
      } catch (e) { reject(e); }
    });
  };
})();
