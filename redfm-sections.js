/* RED FM — collapsible dashboard sections (Dec 2026).
   Loaded by RED_FM_Compliance_Dashboard.html and view.html. One copy of the logic so the two
   pages cannot drift apart.

   Every "section heading + card" pair inside #board becomes one closed row showing a status
   dot and a one-line summary; tapping the row opens the full detail exactly as it was before.
   Nothing about how a card is rendered changes — this file only wraps the cards and READS what
   the page's own renderers put in them (row classes, badges, stage tiles) to write the summary.
   If a renderer's markup changes, the worst case is a neutral "Open to view" summary: the
   detail underneath is never affected, and a card the page hides (e.g. Incomplete submissions
   on Border's view) hides its whole row. */
(function () {
  "use strict";
  var GROUPS = [
    ["Contract performance", ["incompletebox", "latebox", "rdmbox", "pcbox"]],
    ["Maintenance & compliance", ["regimes", "compliance", "fgbox", "prvbox"]],
    ["Faults & works", ["faults", "sitereports", "fwbox"]]
  ];
  var SHORT = { latebox: "Late submissions", rdmbox: "RDM alarms", pcbox: "Parameter changes",
    regimes: "Refrigeration maintenance", compliance: "Building compliance", faults: "Refrigeration faults" };
  var WORD = { r: "Action needed", a: "To watch", g: "All clear", n: "For information" };

  var CSS = "" +
    ".sxbar{display:flex;align-items:center;gap:12px;flex-wrap:wrap;margin:22px 4px 4px;}" +
    ".sxover{font-size:14px;font-weight:700;display:flex;gap:8px;flex-wrap:wrap;align-items:center;}" +
    ".sxpill{display:inline-flex;align-items:center;gap:6px;font-size:13px;font-weight:800;padding:5px 11px;border-radius:20px;}" +
    ".sxpill.r{background:#fdecee;color:#C8102E;}.sxpill.a{background:#fdf3e3;color:#b9770b;}.sxpill.g{background:#e7f5ec;color:#1a7f37;}" +
    ".sxall{margin-left:auto;font:inherit;font-size:13px;font-weight:700;color:#C8102E;background:#fff;border:1.5px solid #e3e3e8;border-radius:9px;padding:7px 12px;cursor:pointer;}" +
    ".sxgroup{font-size:12px;font-weight:800;letter-spacing:1px;text-transform:uppercase;color:#6b6b72;margin:22px 6px 8px;}" +
    ".sx{background:#fff;border:1px solid #e3e3e8;border-left:5px solid #c9c9d0;border-radius:12px;margin:0 0 8px;overflow:hidden;}" +
    ".sx.r{border-left-color:#C8102E;}.sx.a{border-left-color:#e0a030;}.sx.g{border-left-color:#1e8e3e;}" +
    ".sxhead{all:unset;box-sizing:border-box;display:flex;align-items:center;gap:12px;width:100%;padding:14px 16px;cursor:pointer;font-family:inherit;}" +
    ".sxhead:focus-visible{outline:2px solid #C8102E;outline-offset:-2px;border-radius:10px;}" +
    ".sxdot{flex:0 0 26px;width:26px;height:26px;border-radius:50%;display:flex;align-items:center;justify-content:center;font-size:14px;font-weight:900;color:#fff;background:#c9c9d0;}" +
    ".sx.r .sxdot{background:#C8102E;}.sx.a .sxdot{background:#e0a030;}.sx.g .sxdot{background:#1e8e3e;}" +
    ".sxmain{flex:1 1 auto;min-width:0;}" +
    ".sxtitle{font-size:16px;font-weight:800;color:#1E1E1E;line-height:1.25;}" +
    ".sxsum{font-size:13.5px;color:#6b6b72;margin-top:2px;line-height:1.35;}" +
    ".sx.r .sxsum b{color:#C8102E;}.sx.a .sxsum b{color:#b9770b;}" +
    ".sxword{flex:0 0 auto;font-size:11px;font-weight:800;text-transform:uppercase;letter-spacing:.4px;padding:4px 9px;border-radius:20px;background:#eef0f2;color:#6b6b72;white-space:nowrap;}" +
    ".sx.r .sxword{background:#fdecee;color:#C8102E;}.sx.a .sxword{background:#fdf3e3;color:#b9770b;}.sx.g .sxword{background:#e7f5ec;color:#1a7f37;}" +
    ".sxchev{flex:0 0 auto;font-size:18px;color:#6b6b72;transition:transform .15s;}" +
    ".sx.open .sxchev{transform:rotate(180deg);}" +
    ".sxbody{border-top:1px solid #e3e3e8;padding:4px 0 0;}" +
    ".sxbody[hidden]{display:none;}" +
    ".sxbody>.sechead{margin:10px 16px 8px;}.sxbody>.sechead h2{display:none;}" +
    ".sxbody>.card{border:0;border-radius:0;margin:0;box-shadow:none;}" +
    "@media(max-width:560px){.sxword{display:none;}.sxhead{padding:13px 12px;gap:10px;}.sxtitle{font-size:15px;}}" +
    "@media print{.sxbody[hidden]{display:block!important;}.sxall,.sxchev{display:none!important;}.sx{break-inside:auto;}}";

  function q(el, sel) { return el.querySelectorAll(sel); }
  function n(el, sel) { return q(el, sel).length; }
  function num(s) { var m = /-?\d+(\.\d+)?/.exec(String(s || "").replace(/,/g, "")); return m ? Number(m[0]) : 0; }
  function pl(c, one, many) { return c + " " + (c === 1 ? one : (many || one + "s")); }
  function esc(s) { return String(s == null ? "" : s).replace(/[&<>"]/g, function (c) { return { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]; }); }
  function tiles(card) {
    return Array.prototype.map.call(q(card, ".stage"), function (s) {
      var c = s.querySelector(".c"), l = s.querySelector(".s");
      return { cls: s.className, v: num(c && c.textContent), raw: c ? c.textContent.trim() : "", label: l ? l.textContent.trim() : "" };
    });
  }
  function emptyText(card) { var e = card.querySelector(".empty"); return e ? e.textContent.replace(/^[\s✓✓]+/, "").trim() : ""; }
  function emptyState(card) {            // {lvl,text} when the card is just a message, else null
    var e = card.querySelector(".empty");
    if (!e || n(card, "tbody tr") || n(card, ".stage") || n(card, ".badge")) return null;
    return { lvl: /\bok\b/.test(e.className) || /^[\s]*[✓✓]/.test(e.textContent) ? "g" : "n", text: esc(emptyText(card)) };
  }
  function names(card, sel) {
    return Array.prototype.map.call(q(card, sel), function (b) {
      var reg = b.closest(".reg"), nm = reg && reg.querySelector(".rname"); return nm ? nm.textContent.trim() : "";
    }).filter(Boolean);
  }

  var SUM = {
    incompletebox: function (c) {
      var r = n(c, "tr.inc-r"), a = n(c, "tr.inc-a");
      if (!r && !a) return emptyState(c) || { lvl: "g", text: "All submitted visits are complete" };
      return { lvl: r ? "r" : "a", text: "<b>" + pl(r + a, "visit") + " awaiting completion</b>" + (r ? " · " + r + " for 3 days or more" : "") };
    },
    latebox: function (c) {
      var r = n(c, "tr.late-r");
      if (!r) return emptyState(c) || { lvl: "g", text: "All reports in within 48 hours" };
      return { lvl: "r", text: "<b>" + pl(r, "report") + " completed more than 48 hours after the visit</b>" };
    },
    rdmbox: function (c) {
      var r = n(c, "tr.rdm-r"), a = n(c, "tr.rdm-a"), all = n(c, "tbody tr");
      if (!all) return emptyState(c) || { lvl: "g", text: "No RDM alarms this period" };
      var parts = [];
      if (r) parts.push("<b>" + pl(r, "alarm") + " active more than 24 hours</b>");
      if (a) parts.push((r ? "" : "<b>") + a + " acknowledged with no action" + (r ? "" : "</b>"));
      if (all - r - a > 0) parts.push((all - r - a) + " actioned");
      return { lvl: r ? "r" : a ? "a" : "g", text: parts.join(" · ") };
    },
    pcbox: function (c) {
      var r = n(c, "tr.pc-r"), all = n(c, "tbody tr");
      if (!all) return emptyState(c) || { lvl: "g", text: "No parameter changes this period" };
      return r ? { lvl: "r", text: "<b>" + pl(r, "change") + " past its revert-by date</b> · " + all + " recorded" }
               : { lvl: "g", text: pl(all, "change") + " recorded, none overdue for reverting" };
    },
    regimes: function (c) { return ragRows(c, "on track", "in progress", "behind"); },
    compliance: function (c) { return ragRows(c, "in date", "due soon or awaiting upload", "overdue"); },
    faults: function (c) {
      var t = tiles(c); if (!t.length) return emptyState(c);
      var open = 0, sign = 0;
      t.forEach(function (x) { if (/closed|fixed|call-?out/i.test(x.label)) return; open += x.v; if (/sign-?off/i.test(x.label)) sign += x.v; });
      var tbl = c.querySelector("#faulttable") || c, high = n(tbl, ".sev.High");
      if (!open) return { lvl: "g", text: "No open faults" };
      var parts = ["<b>" + pl(open, "open fault") + "</b>"];
      if (high) parts.push("<b>" + high + " high severity</b>");
      if (sign) parts.push(sign + " awaiting sign-off");
      return { lvl: high ? "r" : "a", text: parts.join(" · ") };
    },
    sitereports: function (c) {
      var t = tiles(c); if (!t.length) return emptyState(c);
      var wait = 0, parts = [];
      t.forEach(function (x, i) {
        if (i === 0 || !x.v) return;
        var live = /them|us/.test(x.cls); if (live) wait += x.v;
        parts.push((live ? "<b>" : "") + x.v + " " + esc(x.label.charAt(0).toLowerCase() + x.label.slice(1)) + (live ? "</b>" : ""));
      });
      return { lvl: wait ? "a" : "g", text: parts.join(" · ") || pl(t[0].v, "report") + " from site" };
    },
    fwbox: function (c) {
      var t = tiles(c); if (!t.length) return emptyState(c);
      var out = t.filter(function (x) { return /outstanding/i.test(x.label); })[0];
      var rec = t.filter(function (x) { return /^recommended$/i.test(x.label); })[0];
      var o = out ? out.v : 0;
      return { lvl: "n", text: o ? pl(o, "item") + " outstanding" + (rec && rec.v ? " · " + rec.v + " awaiting a decision" : "") : "Nothing outstanding" };
    },
    fgbox: function (c) {
      var t = tiles(c); if (!t.length) return emptyState(c);
      var stock = [], leak = 0, unver = 0, recon = 0;
      t.forEach(function (x) {
        if (/in stock/i.test(x.label)) { if (x.v) stock.push(x.raw + " " + x.label.replace(/\s*in stock/i, "")); }
        else if (/after a leak/i.test(x.label)) leak = x.v;
        else if (/not label-checked/i.test(x.label)) unver = x.v;
        else if (/reconcile/i.test(x.label)) recon = x.v;
      });
      var parts = [esc(stock.join(" + ") || "No gas") + " in stock"];
      if (recon) parts.push("<b>" + pl(recon, "cylinder balance") + " to reconcile</b>");
      if (leak) parts.push("<b>" + leak + " kg added after a leak</b> (12 months)");
      if (unver) parts.push(pl(unver, "cylinder") + " not label-checked");
      return { lvl: recon ? "r" : (leak || unver) ? "a" : "g", text: parts.join(" · ") };
    },
    prvbox: function (c) {
      var t = tiles(c); if (!t.length) return emptyState(c);
      var total = 0, over = 0, soon = 0, next = "";
      t.forEach(function (x) {
        if (/in service/i.test(x.label)) total = x.v; else if (/overdue/i.test(x.label)) over = x.v;
        else if (/within/i.test(x.label)) soon = x.v; else if (/next due/i.test(x.label)) next = x.raw;
      });
      var parts = [pl(total, "valve") + " in service"];
      if (over) parts.push("<b>" + over + " overdue</b>");
      if (soon) parts.push("<b>" + soon + " due within 6 months</b>");
      if (!over && !soon && next && next !== "—") parts.push("next due " + esc(next));
      return { lvl: over ? "r" : soon ? "a" : "g", text: parts.join(" · ") };
    }
  };
  function ragRows(c, gw, aw, rw) {
    var g = n(c, ".badge.g"), a = n(c, ".badge.a"), r = n(c, ".badge.r");
    if (!g && !a && !r) return emptyState(c);
    var parts = [];
    if (r) { var nm = names(c, ".badge.r"); parts.push("<b>" + r + " " + rw + (nm.length ? ": " + esc(nm.join(", ")) : "") + "</b>"); }
    if (a) parts.push((r ? "" : "<b>") + a + " " + aw + (r ? "" : "</b>"));
    if (g) parts.push(g + " " + gw);
    return { lvl: r ? "r" : a ? "a" : "g", text: parts.join(" · ") };
  }

  var SECS = [], built = false, timer = null;

  function keyOf(card) { return card.id || (card.querySelector("#pipe") ? "faults" : ""); }

  function build() {
    var board = document.getElementById("board"); if (!board || built) return;
    var pairs = [];
    Array.prototype.forEach.call(board.children, function (el) {
      if (el.classList && el.classList.contains("card") && el.previousElementSibling && el.previousElementSibling.classList.contains("sechead"))
        pairs.push({ head: el.previousElementSibling, card: el });
    });
    if (!pairs.length) return;
    built = true;
    var st = document.createElement("style"); st.textContent = CSS; document.head.appendChild(st);

    var bar = document.createElement("div"); bar.className = "sxbar";
    bar.innerHTML = '<div class="sxover" id="sxover"></div><button type="button" class="sxall" id="sxall">Open all</button>';
    var anchor = pairs[0].head; board.insertBefore(bar, anchor);

    var byKey = {};
    pairs.forEach(function (p) {
      var key = keyOf(p.card), h2 = p.head.querySelector("h2");
      var title = SHORT[key] || (h2 ? h2.textContent.trim() : "Section");
      var sec = document.createElement("section"); sec.className = "sx"; sec.id = "sx-" + (key || "x" + SECS.length);
      var btn = document.createElement("button"); btn.type = "button"; btn.className = "sxhead"; btn.setAttribute("aria-expanded", "false");
      btn.innerHTML = '<span class="sxdot" aria-hidden="true"></span><span class="sxmain"><span class="sxtitle"></span><div class="sxsum"></div></span><span class="sxword"></span><span class="sxchev" aria-hidden="true">▾</span>';
      btn.querySelector(".sxtitle").textContent = title;
      var body = document.createElement("div"); body.className = "sxbody"; body.hidden = true;
      sec.appendChild(btn); sec.appendChild(body);
      var s = { key: key, sec: sec, btn: btn, body: body, card: p.card, head: p.head };
      btn.onclick = function () { setOpen(s, body.hidden); syncAll(); };
      byKey[key] = s; SECS.push(s);
    });
    // lay the sections out group by group; anything unrecognised goes in a last group
    var placed = {};
    GROUPS.forEach(function (g) {
      var mine = g[1].map(function (k) { return byKey[k]; }).filter(Boolean); if (!mine.length) return;
      var gh = document.createElement("div"); gh.className = "sxgroup"; gh.textContent = g[0]; board.insertBefore(gh, anchor);
      mine.forEach(function (s) { board.insertBefore(s.sec, anchor); placed[s.key] = 1; s.group = gh; });
    });
    var rest = SECS.filter(function (s) { return !placed[s.key]; });
    if (rest.length) { var gh = document.createElement("div"); gh.className = "sxgroup"; gh.textContent = "Other"; board.insertBefore(gh, anchor);
      rest.forEach(function (s) { board.insertBefore(s.sec, anchor); s.group = gh; }); }
    SECS.forEach(function (s) { s.body.appendChild(s.head); s.body.appendChild(s.card); });

    document.getElementById("sxall").onclick = function () {
      var anyClosed = SECS.some(function (s) { return s.sec.style.display !== "none" && s.body.hidden; });
      SECS.forEach(function (s) { setOpen(s, anyClosed); }); syncAll();
    };
    // re-summarise whenever a renderer rewrites a card, or the page shows/hides one
    var mo = new MutationObserver(function () { clearTimeout(timer); timer = setTimeout(refresh, 60); });
    SECS.forEach(function (s) { mo.observe(s.card, { childList: true, subtree: true, attributes: true, attributeFilter: ["style", "class"] }); });
    refresh();
  }
  function setOpen(s, open) { s.body.hidden = !open; s.sec.classList.toggle("open", open); s.btn.setAttribute("aria-expanded", open ? "true" : "false"); }
  function syncAll() {
    var b = document.getElementById("sxall"); if (!b) return;
    b.textContent = SECS.some(function (s) { return s.sec.style.display !== "none" && s.body.hidden; }) ? "Open all" : "Close all";
  }
  function refresh() {
    var count = { r: 0, a: 0, g: 0, n: 0 };
    SECS.forEach(function (s) {
      var hidden = s.card.style.display === "none";
      s.sec.style.display = hidden ? "none" : "";
      if (hidden) return;
      var out = null; try { out = SUM[s.key] ? SUM[s.key](s.card) : emptyState(s.card); } catch (e) { out = null; }
      if (!out) out = { lvl: "n", text: s.card.textContent.trim() ? "Open to view" : "Loading…" };
      s.sec.classList.remove("r", "a", "g", "n"); s.sec.classList.add(out.lvl);
      s.btn.querySelector(".sxsum").innerHTML = out.text;
      s.btn.querySelector(".sxword").textContent = WORD[out.lvl];
      s.btn.querySelector(".sxdot").textContent = out.lvl === "r" ? "!" : out.lvl === "g" ? "✓" : out.lvl === "a" ? "•" : "";
      count[out.lvl]++;
    });
    // hide a group heading when every row under it is hidden
    var groups = [];
    SECS.forEach(function (s) { if (s.group && groups.indexOf(s.group) < 0) groups.push(s.group); });
    groups.forEach(function (g) { g.style.display = SECS.some(function (s) { return s.group === g && s.sec.style.display !== "none"; }) ? "" : "none"; });
    var o = document.getElementById("sxover");
    if (o) o.innerHTML = (count.r ? '<span class="sxpill r">! ' + count.r + " need" + (count.r === 1 ? "s" : "") + " action</span>" : "") +
      (count.a ? '<span class="sxpill a">• ' + count.a + " to watch</span>" : "") +
      (count.g ? '<span class="sxpill g">✓ ' + count.g + " all clear</span>" : "");
    syncAll();
  }

  window.REDFMSections = { refresh: refresh, build: build };
  if (document.readyState === "loading") document.addEventListener("DOMContentLoaded", build); else build();
})();
