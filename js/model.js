/* model.js: builds the runbook model from form inputs and data/runbook.json.
   Classic script. Attaches to window.RB. */
(function () {
  "use strict";
  var RB = (window.RB = window.RB || {});

  function str(v) {
    return v === undefined || v === null ? "" : String(v).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, "").trim();
  }
  function nonEmpty(v) {
    if (Array.isArray(v)) return v.length > 0;
    return str(v) !== "";
  }
  function arr(v) {
    return Array.isArray(v) ? v : [];
  }

  // Replace every placeholder token that has a value in inputs.
  function makeSubstituter(inputs, data) {
    var tokens = (data && data.tokens) || {};
    var list = Object.keys(tokens)
      .map(function (ph) {
        return { ph: ph, val: str(inputs[tokens[ph]]) };
      })
      .filter(function (t) {
        return t.val !== "";
      })
      .sort(function (a, b) {
        return b.ph.length - a.ph.length;
      });
    return function (text) {
      if (typeof text !== "string" || text === "") return text === undefined || text === null ? "" : text;
      var out = text;
      for (var i = 0; i < list.length; i++) {
        if (out.indexOf(list[i].ph) !== -1) out = out.split(list[i].ph).join(list[i].val);
      }
      return out;
    };
  }

  // when = null or { upgradeType:[ids], components:[ids] }
  function matches(when, ctx) {
    if (!when) return true;
    if (when.upgradeType) {
      var types = when.upgradeType;
      var ok;
      if (ctx.upgradeType === "mixed") {
        // mixed gets both the in place and the new build sets
        ok = types.indexOf("mixed") !== -1 || types.indexOf("in_place") !== -1 || types.indexOf("new_build") !== -1;
      } else {
        ok = types.indexOf(ctx.upgradeType) !== -1;
      }
      if (!ok) return false;
    }
    if (when.components && when.components.length) {
      // No components chosen means everything is treated as in scope.
      if (ctx.components.length === 0) return true;
      var hit = when.components.some(function (c) {
        return ctx.components.indexOf(c) !== -1;
      });
      if (!hit) return false;
    }
    return true;
  }

  function labelFor(list, id) {
    var found = arr(list).filter(function (x) {
      return x.id === id;
    })[0];
    return found ? found.label : "";
  }

  function pad2(n) {
    return (n < 10 ? "0" : "") + n;
  }

  function todayIso() {
    var d = new Date();
    return d.getFullYear() + "-" + pad2(d.getMonth() + 1) + "-" + pad2(d.getDate());
  }

  function isPlaceholder(s) {
    return /^<[^<>]+>$/.test(s);
  }

  function buildServers(inputs, sub) {
    var domain = str(inputs.domain).replace(/^\.+/, "");
    var aSite = str(inputs.sideASite).toLowerCase();
    var bSite = str(inputs.sideBSite).toLowerCase();
    return arr(inputs.servers).map(function (s, i) {
      s = s || {};
      var hostname = str(s.hostname);
      var fqdn = str(s.fqdn);
      if (!fqdn && hostname && domain) fqdn = hostname + "." + domain;
      var site = str(s.site);
      var side = str(s.side);
      if (!side && site) {
        var ls = site.toLowerCase();
        if (aSite && ls === aSite) side = "A";
        else if (bSite && ls === bSite) side = "B";
      }
      return {
        n: String(i + 1),
        role: str(s.role) || "<Role>",
        hostname: hostname || "<Hostname>",
        fqdn: fqdn || "<FQDN>",
        ip: str(s.ip) || "<IP>",
        site: site || "<Site>",
        side: side || "<Side>",
        version: str(s.version) || "<Version>",
        newHostname: str(s.newHostname) || "<New Hostname>",
        newIp: str(s.newIp) || "<New IP>"
      };
    });
  }

  RB.buildModel = function (inputs, data) {
    inputs = inputs || {};
    data = data || {};
    var sub = makeSubstituter(inputs, data);
    var upgradeType = str(inputs.upgradeType);
    var components = arr(inputs.components);
    var ctx = { upgradeType: upgradeType, components: components };

    var customer = str(inputs.customer) || "<Customer Name>";
    var current = str(inputs.current) || "<Current Version>";
    var target = str(inputs.target) || "<Target Version>";
    var upgradeTypeLabel = labelFor(data.upgradeTypes, upgradeType) || "<Upgrade Type>";
    var scopeLabels = components.map(function (c) {
      return labelFor(data.components, c) || c;
    });
    var scope = scopeLabels.length ? scopeLabels.join(", ") : "<Scope>";

    var summary = [
      ["Customer", customer],
      ["Current version", current],
      ["Target version", target],
      ["Upgrade type", upgradeTypeLabel],
      ["Scope", scope],
      ["Maintenance window", str(inputs.window) || "<Window>"],
      ["Approver", str(inputs.approver) || "<Approver>"],
      ["Rollback owner", str(inputs.rollbackOwner) || "<Rollback Owner>"],
      ["Test numbers", str(inputs.testNumbers) || "<Test Numbers>"]
    ];

    var servers = buildServers(inputs, sub);

    // Open items from data, dropped when every resolvedBy input is filled.
    var openItems = arr(data.openItems)
      .filter(function (oi) {
        if (oi.when && !matches(oi.when, ctx)) return false;
        var rb = arr(oi.resolvedBy);
        if (rb.length && rb.every(function (k) { return nonEmpty(inputs[k]); })) return false;
        return true;
      })
      .map(function (oi) {
        return { item: sub(oi.item), value: sub(oi.value), owner: sub(oi.owner || "<Owner>") };
      });

    // Extra open item for server inventory gaps (not in data).
    var gapCols = [];
    var cols = [["role", "role"], ["hostname", "hostname"], ["fqdn", "FQDN"], ["ip", "IP"], ["site", "site"], ["side", "side"], ["version", "version"]];
    if (upgradeType === "new_build" || upgradeType === "mixed") {
      cols.push(["newHostname", "new hostname"], ["newIp", "new IP"]);
    }
    if (servers.length === 0) {
      openItems.push({ item: "Server inventory", value: "No servers given. Fill the placeholders or upload the worksheet.", owner: "<Owner>" });
    } else {
      cols.forEach(function (c) {
        if (servers.some(function (s) { return isPlaceholder(s[c[0]]); })) gapCols.push(c[1]);
      });
      if (gapCols.length) {
        openItems.push({ item: "Server inventory gaps", value: "Still placeholders: " + gapCols.join(", "), owner: "<Owner>" });
      }
    }

    var sections = [];
    arr(data.sections).forEach(function (sec) {
      if (sec.when && !matches(sec.when, ctx)) return;
      var rows = [];
      var n = 0;
      // One owner per phase. A section with ownerFrom reuses that form input.
      var phaseOwner = str(sec.ownerFrom ? inputs[sec.ownerFrom] : (inputs.owners || {})[sec.num]) || "<Owner>";
      arr(sec.rows).forEach(function (r) {
        if (!matches(r.when, ctx)) return;
        n++;
        rows.push({
          id: sec.num + "." + pad2(n),
          owner: r.owner ? sub(r.owner) : phaseOwner,
          action: sub(r.action || ""),
          check: sub(r.check || ""),
          expected: sub(r.expected || "")
        });
      });
      if (rows.length === 0) return;
      if (sec.stop) {
        rows.push({
          id: sec.num + ".99",
          owner: phaseOwner,
          action: sub(sec.stop),
          check: "",
          expected: "",
          kind: sec.stopKind === "HOLD" ? "HOLD" : "STOP"
        });
      }
      sections.push({ num: sec.num, title: sec.title, rows: rows });
    });

    var risks = arr(data.risks)
      .filter(function (r) { return matches(r.when, ctx); })
      .map(function (r) {
        return {
          risk: sub(r.risk || ""),
          impact: sub(r.impact || ""),
          mitigation: sub(r.mitigation || ""),
          owner: sub(r.owner || "<Owner>"),
          status: sub(r.status || "Open")
        };
      });

    var contacts = arr(data.contacts).map(function (c) {
      return { role: sub(c.role || ""), name: sub(c.name || "<Name>"), phone: sub(c.phone || "<Phone>"), email: sub(c.email || "<Email>") };
    });

    return {
      customer: customer,
      current: current,
      target: target,
      upgradeType: upgradeType,
      upgradeTypeLabel: upgradeTypeLabel,
      components: components,
      outputFormat: str(inputs.outputFormat) || "both",
      date: todayIso(),
      revision: "0.1 (draft)",
      toolVersion: data.version || "",
      summary: summary.map(function (p) { return [p[0], sub(p[1])]; }),
      servers: servers,
      openItems: openItems,
      sections: sections,
      risks: risks,
      contacts: contacts
    };
  };
})();
