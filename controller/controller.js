// Fleet Controller page (PC): records work done, parts and costs into the Vehicle Checks Sheet,
// closes defects, and shows the fleet's service status. Talks to the same Apps Script web app as the phones.
(function () {
  "use strict";
  const CFG = window.APP_CONFIG;
  const $ = (s, el = document) => el.querySelector(s), $$ = (s, el = document) => [...el.querySelectorAll(s)];
  const store = {
    get: (k, d) => { try { const v = localStorage.getItem("ctl." + k); return v === null ? d : JSON.parse(v); } catch (e) { return d; } },
    set: (k, v) => { try { localStorage.setItem("ctl." + k, JSON.stringify(v)); } catch (e) {} },
    del: k => { try { localStorage.removeItem("ctl." + k); } catch (e) {} }
  };
  const esc = s => String(s == null ? "" : s).replace(/[&<>"]/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]));
  const fmt = n => n == null || n === "" || isNaN(n) ? "" : Number(n).toLocaleString("en-GB", { maximumFractionDigits: 2 });
  const today = () => { const d = new Date(); return d.getFullYear() + "-" + String(d.getMonth() + 1).padStart(2, "0") + "-" + String(d.getDate()).padStart(2, "0"); };
  let DATA = null;
  const form = $("#workForm");

  function toast(msg, ms = 3500) { const t = $("#toast"); t.textContent = msg; t.classList.remove("hidden"); clearTimeout(t._h); t._h = setTimeout(() => t.classList.add("hidden"), ms); }

  // ---------- date boxes shown as "21 Nov 2026" ----------
  // The browser's own date box always uses the PC's regional format (21/11/2026), so the
  // date is shown as text over it; the calendar button and picking a date work as normal.
  const MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
  const longDate = v => { const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(v || ""); return m ? m[3] + " " + MONTHS[+m[2] - 1] + " " + m[1] : ""; };
  const desc = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, "value");
  $$('input[type="date"]').forEach(inp => {
    const wrap = document.createElement("span"); wrap.className = "datebox";
    inp.parentNode.insertBefore(wrap, inp); wrap.appendChild(inp);
    const shown = document.createElement("span"); shown.className = "datetext"; wrap.appendChild(shown);
    const show = () => { shown.textContent = longDate(desc.get.call(inp)); wrap.classList.toggle("has", !!shown.textContent); };
    // also catch dates set by the page itself (new job, draft restored, form cleared)
    Object.defineProperty(inp, "value", { get() { return desc.get.call(this); }, set(v) { desc.set.call(this, v); show(); } });
    ["input", "change"].forEach(ev => inp.addEventListener(ev, show));
    inp.form && inp.form.addEventListener("reset", () => setTimeout(show));
    show();
  });

  // ---------- loading ----------
  async function load() {
    const ckey = store.get("ckey", "");
    if (!ckey) return showGate();
    $("#loading").classList.remove("hidden");
    try {
      const res = await fetch(CFG.ENDPOINT + "?action=fleet&ckey=" + encodeURIComponent(ckey), { redirect: "follow" });
      const j = await res.json();
      if (!j.ok) { if (/key/.test(j.error)) { store.del("ckey"); return showGate("That key wasn't accepted. Check the Settings tab."); } throw new Error(j.error); }
      DATA = j;
      $("#loading").classList.add("hidden"); $("#gate").classList.add("hidden");
      $("#tabs").classList.remove("hidden"); $("#reload").classList.remove("hidden");
      const me = DATA.me || {};
      $("#who").textContent = "DM27 Fleet · " + (me.name ? me.name + " · " : "") + (me.all ? "all groups" : (me.groups || []).join(" + "));
      fillLists(); renderFleet(); renderRecent(); vehicleChanged();
      route();
    } catch (e) {
      $("#loading").innerHTML = '<span class="err">Could not reach the Sheet: ' + esc(e.message) + '</span> <button class="btn sec" onclick="location.reload()">Try again</button>';
    }
  }
  function showGate(msg) {
    $("#loading").classList.add("hidden"); $("#gate").classList.remove("hidden"); $("#gateMsg").textContent = msg || "";
  }
  $("#gateForm").addEventListener("submit", e => { e.preventDefault(); store.set("ckey", $("#ckey").value.trim()); $("#gate").classList.add("hidden"); load(); });
  $("#reload").addEventListener("click", () => load());

  // ---------- tabs ----------
  const TABS = ["vehicle", "work", "fleet", "recent", "reports"];
  function showTab(t) {
    if (!TABS.includes(t)) t = "vehicle";
    $$("#tabs button").forEach(b => b.classList.toggle("on", b.dataset.tab === t));
    TABS.forEach(x => $("#tab-" + x).classList.toggle("hidden", x !== t));
    if (t === "vehicle") renderVehicle();
    if (t === "reports") openReports();
    history.replaceState(null, "", "#" + t + (t === "vehicle" && $("#vsel").value ? "/" + normReg($("#vsel").value) : ""));
  }
  $$("#tabs button").forEach(b => b.addEventListener("click", () => showTab(b.dataset.tab)));
  // #vehicle/ACI668MC (the link in the controller emails) opens that vehicle's summary
  function route() {
    const [t, r] = location.hash.replace("#", "").split("/");
    if (r && DATA) { const v = DATA.fleet.find(x => normReg(x.reg) === normReg(decodeURIComponent(r))); if (v) $("#vsel").value = v.reg; }
    showTab(t || "vehicle");
  }
  window.addEventListener("hashchange", () => { if (DATA && location.hash.indexOf("#vehicle/") === 0) route(); });
  const normReg = s => String(s || "").toUpperCase().replace(/[^A-Z0-9]/g, "");

  // ---------- lists ----------
  function fillLists() {
    const sites = [...new Set(DATA.fleet.map(v => v.site))].sort();
    const sel = form.reg, cur = sel.value || store.get("draft", {}).reg || "";
    sel.innerHTML = '<option value="">– choose vehicle –</option>' + sites.map(s =>
      `<optgroup label="${esc(s)}">` + DATA.fleet.filter(v => v.site === s).sort((a, b) => a.reg.localeCompare(b.reg))
        .map(v => `<option value="${esc(v.reg)}"${v.openDefects ? ' class="fault"' : ""}>${esc(v.reg)} – ${esc(v.make)}${v.active ? "" : " (inactive)"}${v.openDefects ? " ⚠ " + v.openDefects + " fault" + (v.openDefects > 1 ? "s" : "") : ""}</option>`).join("") + "</optgroup>").join("");
    sel.value = cur; shadeReg();
    const vs = $("#vsel"), vcur = vs.value;
    vs.innerHTML = sel.innerHTML.replace('<option value="">– choose vehicle –</option>', '<option value="">📋 Latest checks – all vehicles</option>'); vs.value = vcur; vs.classList.toggle("fault", !!(vs.selectedOptions[0] && vs.selectedOptions[0].classList.contains("fault")));
    form.type.innerHTML = '<option value="">– choose –</option>' + DATA.types.map(t => `<option>${esc(t)}</option>`).join("");
    const parts = new Set((window.SERVICE_PARTS || []).map(p => p.en).concat(Object.keys(DATA.parts || {})));
    $("#partNames").innerHTML = [...parts].sort().map(p => `<option value="${esc(p)}">`).join("");
    $("#workshops").innerHTML = (DATA.workshops || []).map(w => `<option value="${esc(w)}">`).join("");
    $("#siteFilter").innerHTML = '<option value="">All sites</option>' + sites.map(s => `<option>${esc(s)}</option>`).join("");
    $$(".cur").forEach(el => el.textContent = DATA.currency);
    restoreDraft();
  }

  // ---------- fleet status ----------
  function renderFleet() {
    const site = $("#siteFilter").value, act = $("#onlyActive").checked;
    const rows = DATA.fleet.filter(v => (!site || v.site === site) && (!act || v.active));
    // grouped by site, then vehicle type (make/model), then registration
    const cmp = (x, y) => String(x || "").localeCompare(String(y || ""), "en", { sensitivity: "base", numeric: true });
    rows.sort((a, b) => cmp(a.site, b.site) || cmp(a.make, b.make) || cmp(a.reg, b.reg));
    const n = s => rows.filter(v => v.status === s).length;
    $("#summary").innerHTML = [[rows.length, "vehicles"], [rows.filter(v => v.operational === false).length, "not operational"], [n("OVERDUE"), "service overdue"], [n("Due soon"), "service due soon"],
      [rows.reduce((t, v) => t + v.openDefects, 0), "open defects"]].map(x => `<div><b>${x[0]}</b><span>${x[1]}</span></div>`).join("");
    $("#fleetTable").innerHTML = `<thead><tr><th>Site</th><th>Matrícula</th><th>Make</th><th>Operational</th><th>Service</th><th class="num">Latest km</th><th class="num">Next service km</th><th class="num">Km to go</th><th>Date limit</th><th>Last service</th><th>Last check</th><th class="num">Open defects</th></tr></thead><tbody>` +
      rows.map((v, i) => `<tr data-reg="${esc(v.reg)}"${i && rows[i - 1].site !== v.site ? ' class="site-start"' : ""}><td>${esc(v.site)}</td><td><b>${esc(v.reg)}</b></td><td>${esc(v.make)}</td>
        <td>${v.operational === false ? '<span class="pill p-OVERDUE" title="' + esc(v.opWhy) + '">NO</span>' : '<span class="muted">Yes</span>'}</td>
        <td><span class="pill p-${esc(v.status.split(" ")[0])}">${esc(v.label || v.status)}</span></td><td class="num">${fmt(v.latestKm)}</td>
        <td class="num">${fmt(v.nextKm)}</td><td class="num">${fmt(v.kmTo)}</td><td>${esc(v.nextDate)}</td><td>${esc(v.lastService)}</td>
        <td>${esc(v.lastCheck) || '<span class="muted">never</span>'}</td><td class="num">${v.openDefects || ""}</td></tr>`).join("") + "</tbody>";
    $$("#fleetTable tbody tr").forEach(tr => tr.addEventListener("click", () => { $("#vsel").value = tr.dataset.reg; showTab("vehicle"); scrollTo(0, 0); }));
  }
  $("#siteFilter").addEventListener("change", renderFleet);
  $("#onlyActive").addEventListener("change", renderFleet);

  function renderRecent() {
    $("#recentTable").innerHTML = `<thead><tr><th>Date</th><th>Matrícula</th><th>Type</th><th>Workshop</th><th>Work</th><th class="num">Total (${esc(DATA.currency)})</th></tr></thead><tbody>` +
      (DATA.recent.length ? DATA.recent.map(r => `<tr><td>${esc(r.date)}</td><td><b>${esc(r.reg)}</b></td><td>${esc(r.type)}${srcTag(r)}</td><td>${esc(r.workshop)}</td><td>${esc(r.work)}</td><td class="num">${r.total != null ? fmt(r.total) : '<span class="muted">to cost</span>'}</td></tr>`).join("")
        : '<tr><td colspan="6" class="muted">Nothing recorded yet.</td></tr>') + "</tbody>";
  }

  const srcTag = r => r.src === "supervisor" ? ` <span class="tag t-grey" title="Sent from the supervisor app${r.by ? " by " + esc(r.by) : ""}">supervisor app</span>` : "";
  function workCard(v) {
    const list = (DATA.work || []).filter(w => w.reg === v.reg).slice(0, 8);
    return `<div class="card"><h2>Work &amp; service reports</h2>
      ${list.length ? `<div class="scroll"><table class="list"><thead><tr><th>Date</th><th>Type</th><th>Workshop</th><th>Work / parts</th><th class="num">Km</th><th class="num">Total (${esc(DATA.currency)})</th></tr></thead><tbody>${list.map(r =>
        `<tr><td>${esc(r.date)}</td><td>${esc(r.type)}${srcTag(r)}</td><td>${esc(r.workshop)}</td><td>${esc(r.work)}</td><td class="num">${r.km ? fmt(r.km) : ""}</td><td class="num">${r.total != null ? fmt(r.total) : '<span class="muted">to cost</span>'}</td></tr>`).join("")}</tbody></table></div>`
        : '<p class="muted">No work or service reports on this vehicle yet.</p>'}</div>`;
  }

  // ---------- vehicle summary ----------
  const START_ITEM = "Vehicle starts & runs";
  function renderVehicle() {
    const vs = $("#vsel"), v = DATA && DATA.fleet.find(x => x.reg === vs.value), out = $("#vsum");
    vs.classList.toggle("fault", !!(vs.selectedOptions[0] && vs.selectedOptions[0].classList.contains("fault")));
    if (!DATA) return;
    if (!v) return renderFeed();
    const c = v.check, ds = DATA.defects.filter(d => d.reg === v.reg)
      .sort((a, b) => (b.item === START_ITEM) - (a.item === START_ITEM));
    const startOpen = c && ds.find(d => d.item === START_ITEM && (d.sid === c.sid || (d.also || []).includes(c.sid))); // the problem from the newest check
    // 1. does it start?
    let st;
    if (!c) st = ["grey", "❔", "No driver check yet", "Starting is reported on the driver's vehicle check."];
    else if (c.starts === "No" && c.closed) st = ["ok", "✓", "Reported not starting on " + c.date + " – faults closed", esc(c.closed)];
    else if (c.starts === "No" && startOpen) st = ["bad", "⛔", "WILL NOT START", esc(startOpen.problem.replace(/^Will not start – /, "")) + ` · reported ${esc(c.date)} by ${esc(c.by)}`];
    else if (c.starts === "No") st = ["ok", "✓", "Reported not starting on " + c.date + " – marked fixed since", "Check it on the next driver check."];
    else if (c.starts === "Yes" && c.running === "No" && startOpen) st = ["warn", "⚠", "STARTS – BUT NOT RUNNING WELL", esc(startOpen.problem.replace(/^Not running well – /, "")) + ` · reported ${esc(c.date)} by ${esc(c.by)}`];
    else if (c.starts === "Yes") st = ["ok", "✓", "Starts" + (c.running === "No" ? " – running problem marked fixed" : " and runs well"), `Last driver check ${esc(c.date)} by ${esc(c.by)}`];
    else st = ["grey", "❔", "Starting not recorded", `The last check (${esc(c.date)}) was sent before this question was added.`];
    const exp = (v.expiries || []).map(e => `<span class="${e.days < 0 ? "bad" : e.days <= 30 ? "warn" : ""}">${esc(e.what)} ${esc(e.date)}${e.days < 0 ? " – EXPIRED" : e.days <= 30 ? " – " + e.days + " days" : ""}</span>`).join("");
    const fact = (k, val) => val ? `<div><span>${k}</span><b>${val}</b></div>` : "";
    out.innerHTML = `
      <div class="card vhead">
        <div class="vtitle"><h2>${esc(v.reg)}</h2><span>${esc(v.make)} · ${esc(v.site)}${v.active ? "" : " · inactive"}</span>
          <span class="pill p-${esc(v.status.split(" ")[0])}">Service: ${esc(v.label || v.status)}</span></div>
        <div class="facts">
          ${fact("Latest km", v.latestKm ? fmt(v.latestKm) : "")}
          ${fact("Next service", v.nextKm ? fmt(v.nextKm) + " km" + (v.kmTo != null ? ` <small>(${fmt(v.kmTo)} to go)</small>` : "") : "")}
          ${fact("Service date limit", esc(v.nextDate))}
          ${fact("Last service", esc(v.lastService))}
          ${fact("Last driver check", c ? `${esc(c.date)}${c.days != null ? ` <small>(${c.days === 0 ? "today" : c.days + " day" + (c.days > 1 ? "s" : "") + " ago"})</small>` : ""}` : '<span class="muted">never</span>')}
          ${fact("Last check result", c ? esc(c.result) + (c.closed && c.result !== "ALL OK" ? " <small>(faults closed)</small>" : "") : "")}
        </div>
        ${exp ? `<div class="exps">${exp}</div>` : ""}
      </div>
      <div class="opline ${v.operational === false ? "op-no" : "op-yes"}">
        <b>${v.operational === false ? "⛔ NOT OPERATIONAL" : "✓ Operational"}</b>
        <span>${esc(v.opWhy || (v.opSource === "auto" ? "automatic – from the driver checks" : ""))}</span>
        <span class="opbtns">
          ${v.operational === false ? '<button type="button" class="btn sec sm" data-op="operational">Mark operational</button>' : '<button type="button" class="btn sec sm" data-op="not">Mark not operational</button>'}
          ${v.opSource === "controller" ? '<button type="button" class="btn sec sm" data-op="auto">Back to automatic</button>' : ""}
        </span>
      </div>
      <div class="startban s-${st[0]}"><span class="ico">${st[1]}</span><div><b>${esc(st[2])}</b><small>${st[3]}</small></div></div>
      <div class="card">
        <h2>Problems ${ds.length ? `<span class="count">${ds.length}</span>` : ""}</h2>
        ${ds.length ? `<ol class="probs">${ds.map(d => `<li class="${d.item === START_ITEM ? "first" : ""}">
            <div><b>${esc(d.item)}</b>: ${esc(d.problem)}${d.latest ? `<br><span class="muted">Latest: ${esc(d.latest)}</span>` : ""}${d.photo ? ` · <a href="${esc(d.photo)}" target="_blank" rel="noopener">📷 photo</a>` : ""}</div>
            <small>${esc(d.date)}${d.times > 1 ? ` · <b>reported ${d.times}× – last ${esc(d.last)}</b>` : ""} · ${esc(d.by)} · <span class="pill ${d.status === "In progress" ? "p-Due" : "p-OVERDUE"}">${esc(d.status)}</span></small></li>`).join("")}</ol>`
          : '<p class="muted">No open problems on this vehicle.</p>'}
      </div>
      ${workCard(v)}
      <div class="actions"><button type="button" class="btn sec" id="goFeed">← Latest checks</button>
        <button type="button" class="btn sec" id="goChecks">📋 Driver checklists</button>
        <button type="button" class="btn sec" id="goCosts">💰 Cost list ${new Date().getFullYear()}</button>
        <button type="button" class="btn" id="goWork">Record work on ${esc(v.reg)} →</button></div>`;
    $("#goChecks").addEventListener("click", () => { REP.tab = 4; REP.veh = v.reg; REP.checkId = ""; showTab("reports"); });
    $("#goCosts").addEventListener("click", () => openPrintable({ action: "ledger", reg: v.reg, year: new Date().getFullYear() }, true));
    $$("[data-op]", out).forEach(b => b.addEventListener("click", () => setOp(v, b.dataset.op)));
    $("#goFeed").addEventListener("click", () => { $("#vsel").value = ""; showTab("vehicle"); scrollTo(0, 0); });
    $("#goWork").addEventListener("click", () => {
      form.reg.value = v.reg; shadeReg(); vehicleChanged(); saveDraft(); showTab("work"); scrollTo(0, 0);
    });
  }
  $("#vsel").addEventListener("change", () => { showTab("vehicle"); scrollTo(0, 0); });

  // latest driver checks, newest received at the top, problems highlighted
  function renderFeed() {
    const list = DATA.checks || [];
    const badge = c => c.closed && (c.starts === "No" || c.problems) ? `<span class="tag t-grey">✓ ${c.problems} fault${c.problems === 1 ? "" : "s"} closed</span>`
      : c.starts === "No" ? '<span class="tag t-bad">⛔ WILL NOT START</span>'
      : c.result === "ALL OK" ? '<span class="tag t-ok">✓ All OK</span>'
      : `<span class="tag t-bad">⚠ ${c.problems} problem${c.problems === 1 ? "" : "s"}</span>` + (c.running === "No" ? ' <span class="tag t-warn">Not running well</span>' : "");
    $("#vsum").innerHTML = `<div class="card"><h2>Latest checks <span class="muted small">– newest received first · click one to open the vehicle</span></h2>
      ${list.length ? `<div class="feed">${list.map(c => `
        <div class="chk ${(c.starts === "No" || c.problems) && !c.closed ? "bad" : "ok"}" data-reg="${esc(c.reg)}">
          <div class="chead"><span class="when">${esc(c.received)}</span><b class="reg">${esc(c.reg)}</b><span class="muted">${esc(c.make)} · ${esc(c.site)}</span>${badge(c)}${c.edits ? ' <span class="tag t-grey">edited</span>' : ""}</div>
          <div class="meta">${esc(c.type)} check ${esc(c.date)} · ${esc(c.by)}${c.km ? " · " + fmt(c.km) + " km" : ""}</div>
          ${c.details ? `<ul class="pd">${c.details.split("\n").filter(Boolean).map(l => { const i = l.indexOf(": "); return `<li>${i > 0 ? `<b>${esc(l.slice(0, i))}</b>: ${esc(l.slice(i + 2))}` : esc(l)}</li>`; }).join("")}</ul>` : ""}
          ${c.warnings ? `<div class="warnl">⚠ ${esc(c.warnings)}</div>` : ""}
          ${c.notes ? `<div class="meta">📝 <b>Controller:</b> ${esc(c.notes)}</div>` : ""}
        </div>`).join("")}</div>` : '<p class="muted">No checks received yet.</p>'}</div>`;
    $$("#vsum .chk").forEach(el => el.addEventListener("click", () => { $("#vsel").value = el.dataset.reg; showTab("vehicle"); scrollTo(0, 0); }));
  }

  // ---------- operational status ----------
  async function setOp(v, set) {
    let note = "";
    if (set === "not") { note = prompt("Why is " + v.reg + " not operational? (e.g. in workshop, accident, waiting for parts)", ""); if (note === null) return; }
    if (set === "operational" && !confirm("Mark " + v.reg + " as operational again?")) return;
    try {
      const res = await fetch(CFG.ENDPOINT, { method: "POST", headers: { "Content-Type": "text/plain;charset=utf-8" }, redirect: "follow",
        body: JSON.stringify({ key: CFG.APP_KEY, kind: "opstatus", ckey: store.get("ckey", ""), reg: v.reg, set, note, by: (DATA.me || {}).name || "" }) });
      const j = await res.json(); if (!j.ok) throw new Error(j.error);
      const keep = v.reg; await load(); $("#vsel").value = keep; showTab("vehicle");
    } catch (e) { alert("Could not save: " + e.message); }
  }

  // ---------- printable reports (Tab 1–4, cost lists) ----------
  const REP = { tab: 1, group: "", veh: "", html: "", q: null };
  function openReports() {
    const me = DATA.me || {}, gs = me.groups || [];
    const sel = $("#rgroup");
    if (!sel.options.length) {
      sel.innerHTML = (me.all ? '<option value="All groups">All groups</option>' : "") + gs.map(g => `<option>${esc(g)}</option>`).join("");
      sel.value = store.get("rgroup", sel.options[0] ? sel.options[0].value : "");
      if (!sel.value && sel.options[0]) sel.value = sel.options[0].value;
    }
    $("#rgroupWrap").classList.toggle("hidden", sel.options.length < 2);
    $$("#rtabs button").forEach(b => b.classList.toggle("on", +b.dataset.r === REP.tab));
    $("#r4pick").classList.toggle("hidden", REP.tab !== 4);
    const ys = $("#ryear");
    if (!ys.options.length) { const now = new Date().getFullYear(); ys.innerHTML = [now, now - 1, now - 2].map(y => `<option>${y}</option>`).join("") + '<option value="">All years</option>'; }
    $("#ryearWrap").classList.toggle("hidden", REP.tab !== 5);
    $("#rvehWrap").classList.toggle("hidden", REP.tab !== 5);
    const rv = $("#rveh");
    if (!rv.options.length) {   // vehicles of the chosen group, by depot then registration
      const gs = ((DATA.me || {}).groupSites || {})[sel.value], keep = REP.partsVeh || "";
      rv.innerHTML = '<option value="">All vehicles</option>' + DATA.fleet.filter(v => !gs || gs.includes(String(v.site).toLowerCase()))
        .sort((a, b) => String(a.site).localeCompare(b.site) || String(a.reg).localeCompare(b.reg))
        .map(v => `<option value="${esc(v.reg)}">${esc(v.reg)} – ${esc(v.make)} (${esc(v.site)})</option>`).join("");
      rv.value = [...rv.options].some(o => o.value === keep) ? keep : "";
    }
    if (REP.tab === 4) return openChecks();
    openPrintable(Object.assign({ action: "report", tab: REP.tab, group: sel.value }, REP.tab === 5 ? { year: ys.value, reg: rv.value } : {}));
  }
  $$("#rtabs button").forEach(b => b.addEventListener("click", () => { REP.tab = +b.dataset.r; openReports(); }));
  $("#rgroup").addEventListener("change", () => { store.set("rgroup", $("#rgroup").value); $("#r4veh").innerHTML = ""; $("#rveh").innerHTML = ""; openReports(); });
  $("#rveh").addEventListener("change", () => { REP.partsVeh = $("#rveh").value; openReports(); });
  $("#ryear").addEventListener("change", openReports);
  function q(params) { return CFG.ENDPOINT + "?" + Object.entries(Object.assign({ ckey: store.get("ckey", "") }, params)).map(([k, x]) => k + "=" + encodeURIComponent(x)).join("&"); }
  async function openPrintable(params, popup) {
    if (popup) { showTab("reports"); $$("#rtabs button").forEach(b => b.classList.remove("on")); $("#r4pick").classList.add("hidden"); }
    REP.q = params; const ticket = REP.ticket = (REP.ticket || 0) + 1;
    $("#rmsg").textContent = "Building the page…"; $("#rmsg").classList.remove("hidden"); $("#rframe").classList.add("hidden");
    try {
      const j = await (await fetch(q(params), { redirect: "follow" })).json();
      if (ticket !== REP.ticket) return;            // a newer choice was made while this one was loading
      if (!j.ok) throw new Error(j.error);
      REP.html = j.html; REP.name = j.name || ""; const f = $("#rframe"); f.srcdoc = j.html; f.classList.remove("hidden"); $("#rmsg").classList.add("hidden");
      f.onload = () => { try { f.style.height = (f.contentDocument.documentElement.scrollHeight + 30) + "px"; } catch (e) {} };
    } catch (e) { if (ticket === REP.ticket) $("#rmsg").innerHTML = '<span class="err">Could not build the page: ' + esc(e.message) + "</span>"; }
  }
  async function openChecks() {
    const vs = $("#r4veh");
    if (!vs.options.length) {
      const g = $("#rgroup").value, gs = ((DATA.me || {}).groupSites || {})[g];
      const list = DATA.fleet.filter(v => !gs || gs.includes(String(v.site).toLowerCase()))
        .sort((a, b) => String(a.site).localeCompare(b.site) || String(a.reg).localeCompare(b.reg));
      vs.innerHTML = list.map(v => `<option value="${esc(v.reg)}">${esc(v.reg)} – ${esc(v.make)} (${esc(v.site)})</option>`).join("");
    }
    if (REP.veh && [...vs.options].some(o => o.value === REP.veh)) vs.value = REP.veh; REP.veh = vs.value;
    if (!vs.value) { $("#r4list").innerHTML = '<span class="muted">No vehicles in this group.</span>'; return; }
    const box = $("#r4list"); box.innerHTML = '<span class="muted">Loading checks…</span>';
    $("#rframe").classList.add("hidden"); $("#rmsg").textContent = "Choose a check to see it as an A4 page."; $("#rmsg").classList.remove("hidden");
    try {
      const j = await (await fetch(q({ action: "vchecks", reg: vs.value }), { redirect: "follow" })).json();
      if (!j.ok) throw new Error(j.error);
      box.innerHTML = j.checks.length ? j.checks.map(c => `<button type="button" class="r4c ${(c.starts === "No" || c.problems) && !c.closed ? "bad" : "ok"}" data-id="${esc(c.id)}">
          <b>${esc(c.date)}</b> ${esc(c.type || "")} · ${esc(c.by || "")} · ${c.closed && (c.starts === "No" || c.problems) ? "✓ " + c.problems + " fault" + (c.problems === 1 ? "" : "s") + " closed" : c.starts === "No" ? "⛔ won't start" : c.problems ? "⚠ " + c.problems + " problem" + (c.problems > 1 ? "s" : "") : "✓ All OK"}</button>`).join("")
        : '<span class="muted">No driver checks for this vehicle yet.</span>';
      $$("#r4list .r4c").forEach(b => b.addEventListener("click", () => { $$("#r4list .r4c").forEach(x => x.classList.remove("on")); b.classList.add("on");
        REP.checkId = b.dataset.id; $("#r4act").classList.remove("hidden"); $("#cedit").classList.add("hidden"); openPrintable({ action: "checksheet", id: b.dataset.id }); }));
      const want = REP.checkId && $(`#r4list .r4c[data-id="${CSS.escape(REP.checkId)}"]`), first = want || $("#r4list .r4c"); if (first) first.click(); else $("#r4act").classList.add("hidden");
    } catch (e) { box.innerHTML = '<span class="err">' + esc(e.message) + "</span>"; }
  }
  $("#r4veh").addEventListener("change", () => { REP.veh = $("#r4veh").value; REP.checkId = ""; $("#cedit").classList.add("hidden"); openChecks(); });

  // ---------- controller edits a driver checklist + notes ----------
  const CE = { fields: [], orig: {} };
  $("#r4edit").addEventListener("click", openCheckEdit);
  async function openCheckEdit() {
    if (!REP.checkId) return;
    const box = $("#cedit"); box.classList.remove("hidden"); box.innerHTML = '<span class="muted">Loading the check…</span>';
    box.scrollIntoView({ behavior: "smooth", block: "start" });
    try {
      const j = await (await fetch(q({ action: "checkrow", id: REP.checkId }), { redirect: "follow" })).json();
      if (!j.ok) throw new Error(j.error);
      CE.fields = j.fields; CE.orig = {}; j.fields.forEach(f => CE.orig[f.k] = f.v);
      renderCheckEdit();
    } catch (e) { box.innerHTML = '<span class="err">Could not load the check: ' + esc(e.message) + "</span>"; }
  }
  function renderCheckEdit() {
    const F = CE.fields, by = t => F.filter(f => f.type === t), val = k => (F.find(f => f.k === k) || {}).v || "";
    const opt = (list, v) => (list.some(([o]) => o === v) ? list : list.concat([[v, v]])).map(([o, l]) => `<option value="${esc(o)}"${o === v ? " selected" : ""}>${esc(l)}</option>`).join("");
    const tick = [["", "–"], ["✓", "✓ OK"], ["X", "✗ Fault"]], yn = [["", "–"], ["Yes", "Yes"], ["No", "No"]], hl = [["", "–"], ["H", "H"], ["L", "L"]];
    const cls = (k, v) => v === "✓" || (v === "No" && /damage|Noises|other fault/i.test(k)) || (v === "Yes" && /^(Vehicle starts|Running well)$/.test(k)) ? "ok"
      : v === "X" || (v === "Yes" && /damage|Noises|other fault/i.test(k)) || (v === "No" && /^(Vehicle starts|Running well)$/.test(k)) ? "bad" : "";
    const sel = f => `<div class="ceitem"><span>${esc(f.k)}</span><select data-k="${esc(f.k)}" class="${cls(f.k, f.v)}">${opt(f.type === "tick" ? tick : f.type === "hl" ? hl : yn, f.v)}</select></div>`;
    const inp = f => f.k === "Check type" ? `<label>${esc(f.k)}<select data-k="${esc(f.k)}">${opt([["Weekly", "Weekly"], ["Before service", "Before service"], ["After service", "After service"], ["Other", "Other"], ["Fault report", "Fault report"]], f.v)}</select></label>` : `<label>${esc(f.k)}<input data-k="${esc(f.k)}" type="${f.type === "date" ? "date" : f.k === "Km" ? "number" : "text"}" value="${esc(f.v)}"></label>`;
    const area = (k, rows) => `<label>${esc(k)}<textarea data-k="${esc(k)}" rows="${rows}">${esc(val(k))}</textarea></label>`;
    const lines = F.filter(f => f.type === "date" || f.type === "line");
    const starts = F.filter(f => /^(Vehicle starts|Running well|Knows why)/.test(f.k));
    const items = F.filter(f => ["tick", "yesno", "hl"].includes(f.type) && !starts.includes(f));
    $("#cedit").innerHTML = `<h2>✏ Edit check – ${esc(val("Matrícula"))} · ${esc(val("Vehicle"))}</h2>
      <p class="muted small">Received ${esc(val("Received"))}. Changes are saved to the Checklists tab and listed in the Edit Log with your name. Result and the problem count update automatically from the items.</p>
      <div class="cenotes">${area("Controller notes", 3)}</div>
      <div class="cegrid" style="grid-template-columns:1fr auto;align-items:end;margin-top:8px"><label>Faults closed <small class="muted">(leave empty while the faults are still open)</small><input data-k="Faults closed" type="text" value="${esc(val("Faults closed"))}"></label>
        <button type="button" class="btn sec" id="ceClose">✓ Close all faults</button></div>
      <h3>Details</h3><div class="cegrid">${lines.map(inp).join("")}</div>
      <h3>Starting</h3><div class="ceitems">${starts.map(sel).join("")}</div>
      <h3>Checklist items</h3><div class="ceitems">${items.map(sel).join("")}</div>
      <h3>Notes from the check</h3><div class="cegrid" style="grid-template-columns:1fr">${area("Problem details", 4)}${area("Remarks", 3)}${val("Work done") || val("Check type") === "After service" ? area("Work done", 3) : ""}</div>
      <div class="cebar"><button type="button" class="btn sec" id="ceCancel">Cancel</button><button type="button" class="btn" id="ceSave">💾 Save changes</button></div>`;
    $$("#cedit [data-k]").forEach(el => el.addEventListener("input", () => {
      const ch = el.value !== (CE.orig[el.dataset.k] || "");
      (el.closest(".ceitem") || el.closest("label")).classList.toggle("chg", ch);
      if (el.tagName === "SELECT") el.className = cls(el.dataset.k, el.value);
    }));
    $("#ceCancel").onclick = () => { $("#cedit").classList.add("hidden"); };
    $("#ceClose").onclick = () => { const el = $('#cedit [data-k="Faults closed"]'); el.value = "Closed " + new Date().toLocaleDateString("en-GB") + " by " + ((DATA.me || {}).name || "fleet controller"); el.dispatchEvent(new Event("input")); };
    $("#ceSave").onclick = saveCheckEdit;
  }
  async function saveCheckEdit() {
    const changes = {};
    $$("#cedit [data-k]").forEach(el => { if (el.value !== (CE.orig[el.dataset.k] || "")) changes[el.dataset.k] = el.value; });
    if (!Object.keys(changes).length) { toast("Nothing has changed."); return; }
    const b = $("#ceSave"); b.disabled = true; b.textContent = "Saving…";
    try {
      const res = await fetch(CFG.ENDPOINT, { method: "POST", headers: { "Content-Type": "text/plain;charset=utf-8" }, redirect: "follow",
        body: JSON.stringify({ key: CFG.APP_KEY, kind: "checkedit", ckey: store.get("ckey", ""), id: REP.checkId, changes, by: (DATA.me || {}).name || "" }) });
      const j = await res.json(); if (!j.ok) throw new Error(j.error);
      toast("Saved – " + j.changed + " change" + (j.changed === 1 ? "" : "s") + (j.result ? " · " + j.result : ""));
      $("#cedit").classList.add("hidden");
      load().catch(() => {});
    } catch (e) { alert("Could not save: " + e.message); b.disabled = false; b.textContent = "💾 Save changes"; }
  }
  $("#rprint").addEventListener("click", () => {
    const f = $("#rframe"); if (f.classList.contains("hidden")) return;
    const old = document.title; if (REP.name) document.title = REP.name;     // "Save as PDF" uses this as the file name
    f.contentWindow.print(); setTimeout(() => { document.title = old; }, 1000);
  });
  $("#rpdf").addEventListener("click", async () => {
    if (!REP.q) return; const b = $("#rpdf"); b.disabled = true; b.textContent = "Making PDF…";
    try {
      const j = await (await fetch(q(Object.assign({}, REP.q, { format: "pdf" })), { redirect: "follow" })).json();
      if (!j.ok) throw new Error(j.error);
      const bytes = Uint8Array.from(atob(j.pdf), ch => ch.charCodeAt(0)), a = document.createElement("a");
      a.href = URL.createObjectURL(new Blob([bytes], { type: "application/pdf" })); a.download = j.name; a.click();
    } catch (e) { alert("Could not make the PDF: " + e.message); }
    b.disabled = false; b.textContent = "⬇ PDF";
  });

  // ---------- vehicle info + its open defects ----------
  function vehicleChanged() {
    const v = DATA && DATA.fleet.find(x => x.reg === form.reg.value);
    $("#vehInfo").innerHTML = v ? [esc(v.site), esc(v.make), `<span class="pill p-${esc(v.status.split(" ")[0])}">${esc(v.label || v.status)}</span>`,
      v.latestKm ? "latest " + fmt(v.latestKm) + " km" : "", v.nextKm ? "next service " + fmt(v.nextKm) + " km" + (v.kmTo != null ? " (" + fmt(v.kmTo) + " to go)" : "") : "",
      v.nextDate ? "date limit " + esc(v.nextDate) : "", v.interval ? "every " + fmt(v.interval) + " km" : ""].filter(Boolean).join(" · ") : "";
    const ds = DATA ? DATA.defects.filter(d => d.reg === form.reg.value) : [];
    const saved = store.get("draft", {}).close || {};
    $("#defectList").innerHTML = !v ? "Choose a vehicle." : !ds.length ? '<span class="muted">No open defects on this vehicle.</span>' :
      ds.map(d => { const k = d.sid + "|" + d.item, s = saved[k] || {};
        return `<div class="defect" data-k="${esc(k)}" data-r="${d.r}" data-sid="${esc(d.sid)}" data-item="${esc(d.item)}">
          <div class="what"><b>${esc(d.item)}</b>: ${esc(d.problem)}${d.latest ? `<br><span class="muted">Latest: ${esc(d.latest)}</span>` : ""}<br><small>${esc(d.date)}${d.times > 1 ? ` · reported ${d.times}× – last ${esc(d.last)}` : ""} · ${esc(d.by)} · now ${esc(d.status)}</small></div>
          <select><option value="">Leave as is</option><option ${s.status === "In progress" ? "selected" : ""}>In progress</option><option ${s.status === "Closed" ? "selected" : ""}>Closed</option></select>
          <input placeholder="Action taken" value="${esc(s.action || "")}"></div>`; }).join("");
    $$("#defectList select, #defectList input").forEach(el => el.addEventListener("input", saveDraft));
  }
  // vehicles with open faults (defects not yet closed) are shaded in the list, and the box stays shaded when one is chosen
  function shadeReg() { const o = form.reg.selectedOptions[0]; form.reg.classList.toggle("fault", !!(o && o.classList.contains("fault"))); }
  form.reg.addEventListener("change", shadeReg);
  form.addEventListener("reset", () => setTimeout(shadeReg));
  form.reg.addEventListener("change", vehicleChanged);

  // ---------- parts ----------
  function addPart(p = {}) {
    const tr = document.createElement("tr");
    tr.innerHTML = `<td><input class="p-part" list="partNames" value="${esc(p.part || "")}"></td><td><input class="p-no" value="${esc(p.partNo || "")}"></td>
      <td><input class="p-qty" type="number" min="0" step="any" value="${esc(p.qty || 1)}"></td><td><input class="p-unit" type="number" min="0" step="0.01" value="${esc(p.unit || "")}"></td>
      <td class="num p-line">0</td><td><button type="button" class="btn x" title="Remove">×</button></td>`;
    $("#partRows").appendChild(tr);
    $(".x", tr).addEventListener("click", () => { tr.remove(); totals(); saveDraft(); });
    $(".p-part", tr).addEventListener("change", e => {   // remember last part no. / price for this part
      const known = (DATA && DATA.parts || {})[e.target.value];
      if (known) { if (!$(".p-no", tr).value) $(".p-no", tr).value = known.partNo || ""; if (!$(".p-unit", tr).value) $(".p-unit", tr).value = known.unit || ""; }
      totals();
    });
    totals();
  }
  $("#addPart").addEventListener("click", () => { addPart(); $("#partRows tr:last-child .p-part").focus(); });
  const partsOf = () => $$("#partRows tr").map(tr => ({ part: $(".p-part", tr).value.trim(), partNo: $(".p-no", tr).value.trim(),
    qty: Number($(".p-qty", tr).value) || 1, unit: Number($(".p-unit", tr).value) || 0 })).filter(p => p.part);
  function totals() {
    let parts = 0;
    $$("#partRows tr").forEach(tr => { const l = (Number($(".p-qty", tr).value) || 0) * (Number($(".p-unit", tr).value) || 0); $(".p-line", tr).textContent = fmt(l); parts += l; });
    $("#partsTotal").textContent = fmt(parts) + " " + (DATA ? DATA.currency : "");
    const total = parts + (Number(form.labour.value) || 0) + (Number(form.other.value) || 0);
    $("#grandTotal").textContent = fmt(total) + " " + (DATA ? DATA.currency : "");
    return total;
  }
  form.addEventListener("input", () => { totals(); saveDraft(); });

  // ---------- draft (so nothing is lost if the page is closed) ----------
  function saveDraft() {
    const f = new FormData(form), d = {};
    ["reg", "date", "km", "type", "workshop", "invoiceNo", "work", "labour", "other", "followups", "notes"].forEach(k => d[k] = f.get(k) || "");
    d.parts = $$("#partRows tr").map(tr => ({ part: $(".p-part", tr).value, partNo: $(".p-no", tr).value, qty: $(".p-qty", tr).value, unit: $(".p-unit", tr).value }));
    d.close = {};
    $$("#defectList .defect").forEach(el => { const s = $("select", el).value, a = $("input", el).value; if (s || a) d.close[el.dataset.k] = { status: s, action: a }; });
    store.set("draft", d);
    if (form.enteredBy.value) store.set("me", form.enteredBy.value);
  }
  function restoreDraft() {
    const d = store.get("draft", null);
    form.date.value = (d && d.date) || today();
    form.enteredBy.value = store.get("me", "");
    $("#partRows").innerHTML = "";
    if (d) {
      ["reg", "km", "type", "workshop", "invoiceNo", "work", "labour", "other", "followups", "notes"].forEach(k => { if (form[k] && d[k] != null) form[k].value = d[k]; });
      (d.parts || []).forEach(p => addPart(p));
    }
    if (!$$("#partRows tr").length) addPart();
    totals();
  }
  $("#clearForm").addEventListener("click", () => {
    if (!confirm("Clear the whole form?")) return;
    store.del("draft"); form.reset(); form.invoice.value = ""; restoreDraft(); vehicleChanged(); $("#formMsg").textContent = "";
  });

  // ---------- submit ----------
  const readFile = file => new Promise((ok, bad) => { const r = new FileReader(); r.onload = () => ok(String(r.result).split(",")[1]); r.onerror = bad; r.readAsDataURL(file); });
  form.addEventListener("submit", async e => {
    e.preventDefault();
    $$(".invalid", form).forEach(el => el.classList.remove("invalid"));
    const errs = [];
    ["reg", "date", "type", "work", "enteredBy"].forEach(k => { if (!String(form[k].value).trim()) { form[k].classList.add("invalid"); errs.push(k); } });
    const v = DATA.fleet.find(x => x.reg === form.reg.value);
    const km = Number(form.km.value);
    if (km && v && v.latestKm && km < v.latestKm - 50 && !confirm(`The km (${fmt(km)}) is lower than the latest known for this vehicle (${fmt(v.latestKm)}). Save anyway?`)) return;
    const file = form.invoice.files[0];
    if (file && file.size > 15 * 1024 * 1024) { errs.push("invoice"); form.invoice.classList.add("invalid"); }
    if (errs.length) { $("#formMsg").textContent = "Please complete the highlighted fields" + (errs.includes("invoice") ? " (invoice must be under 15 MB)" : "") + "."; return; }
    $("#formMsg").textContent = "";
    const btn = $("#submitBtn"); btn.disabled = true; btn.textContent = "Saving…";
    try {
      const close = $$("#defectList .defect").map(el => ({ r: el.dataset.r, sid: el.dataset.sid, item: el.dataset.item, status: $("select", el).value, action: $("input", el).value.trim() }))
        .filter(c => c.status);
      const payload = {
        key: CFG.APP_KEY, kind: "work", ckey: store.get("ckey", ""), id: "W-" + Date.now().toString(36) + "-" + Math.random().toString(36).slice(2, 6),
        row: { "Date": form.date.value, "Matrícula": form.reg.value, "Type": form.type.value, "Km": form.km.value, "Workshop": form.workshop.value.trim(),
          "Work done": form.work.value.trim(), "Invoice no.": form.invoiceNo.value.trim(), "Labour cost": form.labour.value, "Other cost": form.other.value,
          "Entered by": form.enteredBy.value.trim(), "Notes": form.notes.value.trim() },
        parts: partsOf(), close,
        followups: form.followups.value.split("\n").map(s => s.trim()).filter(Boolean),
        invoice: file ? { name: file.name, mime: file.type, data: await readFile(file) } : null
      };
      const res = await fetch(CFG.ENDPOINT, { method: "POST", body: JSON.stringify(payload), headers: { "Content-Type": "text/plain;charset=utf-8" }, redirect: "follow" });
      const j = await res.json();
      if (!j.ok) throw new Error(j.error || "server error");
      store.del("draft"); const me = form.enteredBy.value;
      form.reset(); form.enteredBy.value = me; form.invoice.value = "";
      toast(`Saved – ${payload.row["Matrícula"]}, total ${fmt(j.total)} ${DATA.currency}`, 5000);
      await load();
    } catch (err) {
      $("#formMsg").textContent = "Not saved: " + err.message + ". Your entries are kept – try again.";
    } finally { btn.disabled = false; btn.textContent = "Save work record"; }
  });

  if (!CFG || !CFG.ENDPOINT) { $("#loading").textContent = "config.js is missing the database address."; return; }
  load();
})();
