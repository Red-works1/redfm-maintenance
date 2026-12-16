/* RED FM — Pressure relief valve (PRV) register: shared logic.
   Loaded by RED_FM_PRV_Register.html, RED_FM_Compliance_Dashboard.html and view.html so the
   three never drift apart.

   One SharePoint list, PRVRegister — one row per valve. A valve is never deleted: when it is
   changed, its row is set to Status "Replaced" (with ReplacedBy) and the new valve gets its own
   row. Due date = DateFitted + IntervalYears (default 5). No money in this list, ever. */
(function () {
  "use strict";
  var PLANTS = ["A", "B", "C1", "C2", "C3", "C4", "D1", "D2", "D3", "D4", "E1", "E2", "Other"];
  var DEFAULT_YEARS = 5;
  var SOON_DAYS = 183;            // amber from six months out — time to plan and quote

  function d10(v) { return v ? String(v).slice(0, 10) : ""; }
  function esc(s) { return String(s == null ? "" : s).replace(/[&<>"]/g, function (c) { return { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]; }); }
  function dmy(v) { var s = d10(v); return s ? s.slice(8, 10) + "/" + s.slice(5, 7) + "/" + s.slice(0, 4) : "—"; }
  function addYears(ds, y) {
    var s = d10(ds); if (!s) return "";
    var p = s.split("-").map(Number), yy = p[0] + y, mm = p[1], dd = p[2];
    var last = new Date(Date.UTC(yy, mm, 0)).getUTCDate();   // 29 Feb → 28 Feb
    return yy + "-" + String(mm).padStart(2, "0") + "-" + String(Math.min(dd, last)).padStart(2, "0");
  }
  function daysTo(ds, today) {
    if (!ds) return null;
    return Math.round((Date.UTC(+ds.slice(0, 4), +ds.slice(5, 7) - 1, +ds.slice(8, 10)) -
      Date.UTC(+today.slice(0, 4), +today.slice(5, 7) - 1, +today.slice(8, 10))) / 86400000);
  }
  function inService(r) { return String(r.Status || "In service") !== "Replaced"; }

  function row(r, today) {
    var yrs = Number(r.IntervalYears) > 0 ? Number(r.IntervalYears) : DEFAULT_YEARS;
    var fitted = d10(r.DateFitted), due = fitted ? addYears(fitted, yrs) : "";
    var days = daysTo(due, today);
    var state = !due ? "nodate" : days < 0 ? "overdue" : days <= SOON_DAYS ? "soon" : "ok";
    return { ref: r.Title || "", plant: r.Plant || "", location: r.Location || "", make: r.MakeModel || "",
      setp: r.SetPressure || "", serial: r.SerialNo || "", fitted: fitted, years: yrs, due: due, days: days,
      state: state, cert: r.CertRef || "", certFile: r.CertFile || "", status: r.Status || "In service",
      replacedBy: r.ReplacedBy || "", notes: r.Notes || "", _id: r._id };
  }
  function plantOrder(p) { var i = PLANTS.indexOf(p); return i < 0 ? 99 : i; }
  function rows(list, today) {
    return (list || []).map(function (r) { return row(r, today); })
      .sort(function (a, b) { return plantOrder(a.plant) - plantOrder(b.plant) || a.location.localeCompare(b.location) || a.ref.localeCompare(b.ref); });
  }
  function summary(list, today) {
    var live = rows((list || []).filter(inService), today);
    var s = { total: live.length, overdue: 0, soon: 0, nodate: 0, next: "" };
    live.forEach(function (r) {
      if (r.state === "overdue") s.overdue++; else if (r.state === "soon") s.soon++; else if (r.state === "nodate") s.nodate++;
      if (r.due && (!s.next || r.due < s.next)) s.next = r.due;
    });
    return s;
  }
  function chip(r) {
    if (r.state === "overdue") return '<span class="chip red" style="background:#fdecee;color:#C8102E">Overdue ' + (-r.days) + 'd</span>';
    if (r.state === "soon") return '<span class="chip amb" style="background:#fdf3e3;color:#b9770b">Due in ' + r.days + 'd</span>';
    if (r.state === "nodate") return '<span class="chip amb" style="background:#fdf3e3;color:#b9770b">No fitted date</span>';
    return '<span class="chip ok" style="background:#eef7f0;color:#1a7f37">In date</span>';
  }

  /* Dashboard / view.html card. data = the PRVRegister rows, or null when the list isn't published. */
  function renderBox(el, data, opts) {
    opts = opts || {};
    if (!el) return;
    if (data == null) { el.innerHTML = '<div class="empty">The PRV register is not available in this view yet.</div>'; return; }
    var today = opts.today || new Date().toISOString().slice(0, 10);
    var s = summary(data, today);
    if (!s.total) { el.innerHTML = '<div class="empty">No pressure relief valves recorded yet.</div>' + (opts.note ? '<div class="srcnote">' + esc(opts.note) + '</div>' : ""); return; }
    var live = rows(data.filter(inService), today);
    var h = '<div class="pipe">' +
      '<div class="stage"><div class="c">' + s.total + '</div><div class="s">valves in service</div></div>' +
      '<div class="stage ' + (s.overdue ? "them" : "fixed") + '"><div class="c">' + s.overdue + '</div><div class="s">overdue</div></div>' +
      '<div class="stage ' + (s.soon ? "us" : "fixed") + '"><div class="c">' + s.soon + '</div><div class="s">due within 6 months</div></div>' +
      '<div class="stage co"><div class="c" style="font-size:20px;padding:6px 0">' + (s.next ? dmy(s.next) : "—") + '</div><div class="s">next due</div></div></div>';
    h += '<div class="tblscroll" style="overflow-x:auto"><table><thead><tr><th>System</th><th>Valve</th><th>Location</th><th>Set pressure</th><th>Fitted</th><th>Due</th><th>Status</th></tr></thead><tbody>' +
      live.map(function (r) {
        return '<tr' + (r.state === "overdue" ? ' class="bad"' : "") + '><td data-label="System"><b>' + esc(r.plant) + '</b></td><td data-label="Valve">' + esc(r.ref) +
          (r.serial ? '<div style="font-size:12px;color:#6b6b72">S/N ' + esc(r.serial) + '</div>' : "") + '</td><td data-label="Location">' + esc(r.location) +
          '</td><td data-label="Set pressure">' + esc(r.setp || "—") + '</td><td data-label="Fitted">' + dmy(r.fitted) + '</td><td data-label="Due">' + dmy(r.due) +
          '</td><td data-label="Status">' + chip(r) + '</td></tr>';
      }).join("") + '</tbody></table></div>';
    h += '<div class="srcnote">Pressure relief valves are replaced or re-certified every ' + DEFAULT_YEARS + ' years (Pressure Systems Safety Regulations 2000 written scheme). Certificates are filed in the reports library.' + (opts.note ? " " + esc(opts.note) : "") + '</div>';
    el.innerHTML = h;
  }

  window.REDFMPRV = { PLANTS: PLANTS, DEFAULT_YEARS: DEFAULT_YEARS, SOON_DAYS: SOON_DAYS, d10: d10, dmy: dmy, esc: esc,
    addYears: addYears, inService: inService, row: row, rows: rows, summary: summary, chip: chip, renderBox: renderBox };
})();
