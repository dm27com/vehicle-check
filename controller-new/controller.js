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
  // speed: the last data is kept on this PC, so the page opens at once from that copy while the Sheet is asked for fresh data
  const hhmm = t => new Date(t).toLocaleTimeString("en-GB", { hour: "2-digit", minute: "2-digit" });
  function fresh(txt, cls) { const f = $("#fresh"); if (f) { f.textContent = txt; f.className = "fresh " + (cls || ""); } }
  function show(j, firstTime) {
    DATA = j;
    $("#loading").classList.add("hidden"); $("#gate").classList.add("hidden");
    $("#tabs").classList.remove("hidden"); $("#reload").classList.remove("hidden");
    const me = DATA.me || {};
    $("#who").textContent = "DM27 Fleet · " + (me.name ? me.name + " · " : "") + (me.all ? "all groups" : (me.groups || []).join(" + "));
    // a depot login (sees only its own group) gets its own title
    const role = me.all ? "Fleet Controller" : "Depot Manager – " + (me.groups || []).join(" + ");
    $("#role").textContent = role; document.title = role + " – DM27 Fleet";
    LOGINS.remember(store.get("ckey", ""), role);
    fillLists(); renderFleet(); renderRecent();
    const ae = document.activeElement, typing = !!(ae && /^(INPUT|TEXTAREA|SELECT)$/.test(ae.tagName) && ae.closest("#tab-work, #tab-reports, #jobBox"));
    if (firstTime) { vehicleChanged(); route(); return; }
    // fresh data arrived while the page is in use: update what is on screen without losing anything being typed
    if (!typing) vehicleChanged();
    const cur = ($("#tabs button.on") || {}).dataset;
    if (cur && ["today", "vehicles"].includes(cur.tab) && !typing) { const y = scrollY; showTab(cur.tab); scrollTo(0, y); }
  }
  async function load(useSaved) {
    const ckey = store.get("ckey", "");
    if (!ckey) return showGate();
    const saved = useSaved ? store.get("data." + ckey, null) : null;
    const haveSaved = !!(saved && saved.key === ckey && saved.d && saved.d.fleet);
    if (haveSaved) { show(saved.d, true); fresh("Saved copy from " + hhmm(saved.at) + " · updating…", "busy"); }
    else if (!DATA) $("#loading").classList.remove("hidden");
    else fresh("Updating…", "busy");
    try {
      const res = await fetch(CFG.ENDPOINT + "?action=fleet&ckey=" + encodeURIComponent(ckey), { redirect: "follow" });
      const j = await res.json();
      if (!j.ok) { if (/key/.test(j.error)) { LOGINS.forget(ckey); store.del("ckey"); return showGate("That key wasn't accepted. Check the Settings tab (or the Logins tab for a depot)."); } throw new Error(j.error); }
      const now = Date.now();
      try { store.set("data." + ckey, { key: ckey, at: now, d: j }); } catch (e) { /* storage full – the page still works */ }
      show(j, !DATA);
      fresh("Up to date " + hhmm(now), "ok");
    } catch (e) {
      if (DATA) { fresh("Could not update – showing the copy from " + (haveSaved ? hhmm(saved.at) : "earlier") + ". Press Refresh to try again.", "bad"); return; }
      $("#loading").innerHTML = '<span class="err">Could not reach the Sheet: ' + esc(e.message) + '</span> <button class="btn sec" onclick="location.reload()">Try again</button>';
    }
  }
  function showGate(msg) {
    $("#loading").classList.add("hidden"); $("#gate").classList.remove("hidden"); $("#gateMsg").textContent = msg || "";
    $("#gateCancel").classList.toggle("hidden", !store.get("ckey", "") || !DATA);
    $("#ckey").value = ""; $("#ckey").focus();
  }
  $("#gateForm").addEventListener("submit", e => { e.preventDefault(); store.set("ckey", $("#ckey").value.trim()); location.reload(); });
  $("#gateCancel").addEventListener("click", () => $("#gate").classList.add("hidden"));

  // ---------- logins on this PC: the controller key and any depot links opened here, to switch between ----------
  const LOGINS = {
    list() { const l = store.get("logins", []); return Array.isArray(l) ? l : []; },
    remember(k, role) { if (!k) return; const l = this.list().filter(x => x.k !== k); l.unshift({ k, role }); store.set("logins", l.slice(0, 12)); },
    forget(k) { store.set("logins", this.list().filter(x => x.k !== k)); store.del("data." + k); }
  };
  store.del("data");   // old single saved copy (before logins were kept apart)
  function switchTo(k) { store.set("ckey", k); location.reload(); }
  function loginMenu() {
    const cur = store.get("ckey", ""), m = $("#loginMenu"), l = LOGINS.list();
    m.innerHTML = '<div class="lmhead">Logins on this computer</div>' +
      l.map((x, i) => `<button type="button" data-li="${i}" class="${x.k === cur ? "cur" : ""}">${x.k === cur ? "✓ " : ""}${esc(x.role || "Login")}</button>`).join("") +
      '<hr><button type="button" id="lmAdd">＋ Use another key…</button>' +
      '<button type="button" id="lmOut">Sign out of this login</button>';
    $$("[data-li]", m).forEach(b => b.onclick = () => { const x = l[+b.dataset.li]; if (x.k !== cur) switchTo(x.k); else m.classList.add("hidden"); });
    $("#lmAdd").onclick = () => { m.classList.add("hidden"); showGate(); };
    $("#lmOut").onclick = () => {
      if (!confirm("Sign out of " + ($("#role").textContent || "this login") + " on this computer?")) return;
      LOGINS.forget(cur); const next = LOGINS.list()[0];
      if (next) switchTo(next.k); else { store.del("ckey"); location.reload(); }
    };
  }
  $("#roleBtn").addEventListener("click", e => { e.stopPropagation(); const m = $("#loginMenu"); if (m.classList.contains("hidden")) { loginMenu(); m.classList.remove("hidden"); } else m.classList.add("hidden"); });
  document.addEventListener("click", e => { if (!e.target.closest("#loginMenu")) $("#loginMenu").classList.add("hidden"); });
  $("#reload").addEventListener("click", () => load());

  // ---------- tabs ----------
  // three areas: Today (what needs action), Vehicles (list → one page per vehicle), Reports
  const TABS = ["today", "vehicles", "reports"];
  function showTab(t) {
    if (["vehicle", "fleet", "recent", "work"].includes(t)) t = "vehicles";   // old links and bookmarks
    if (!TABS.includes(t)) t = "today";
    $$("#tabs button").forEach(b => b.classList.toggle("on", b.dataset.tab === t));
    TABS.forEach(x => $("#tab-" + x).classList.toggle("hidden", x !== t));
    if (t === "today") renderToday();
    if (t === "vehicles") renderVehiclesTab();
    if (t === "reports") openReports();
    history.replaceState(null, "", "#" + (t === "vehicles" && $("#vsel").value ? "vehicle/" + normReg($("#vsel").value) : t));
  }
  function renderVehiclesTab() {
    const one = !!$("#vsel").value;
    $("#vlist").classList.toggle("hidden", one); $("#vpage").classList.toggle("hidden", !one);
    if (one) renderVehicle(); else renderFleet();
  }
  function openVehicle(reg) { $("#vsel").value = reg; showTab("vehicles"); scrollTo(0, 0); }
  $("#backList").addEventListener("click", () => { closeWork(); $("#vsel").value = ""; showTab("vehicles"); scrollTo(0, 0); });
  $$("#tabs button").forEach(b => b.addEventListener("click", () => {
    if (b.dataset.tab === "vehicles") { closeWork(); $("#vsel").value = ""; }   // the Vehicles button always shows the list
    showTab(b.dataset.tab); scrollTo(0, 0);
  }));
  // #vehicle/ACI668MC (the link in the controller emails) opens that vehicle's summary
  function route() {
    const [t, r] = location.hash.replace("#", "").split("/");
    if (r && DATA) { const v = DATA.fleet.find(x => normReg(x.reg) === normReg(decodeURIComponent(r))); if (v) $("#vsel").value = v.reg; }
    showTab(r ? "vehicles" : (t || "today"));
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
    vs.innerHTML = sel.innerHTML; vs.value = vcur; vs.classList.toggle("fault", !!(vs.selectedOptions[0] && vs.selectedOptions[0].classList.contains("fault")));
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
    const site = $("#siteFilter").value, act = $("#onlyActive").checked, q = $("#vsearch").value.trim().toLowerCase().replace(/\s+/g, "");
    const rows = DATA.fleet.filter(v => (!site || v.site === site) && (!act || v.active) && (!q || (v.reg + v.make).toLowerCase().replace(/\s+/g, "").includes(q)));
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
    $$("#fleetTable tbody tr").forEach(tr => tr.addEventListener("click", () => openVehicle(tr.dataset.reg)));
  }
  $("#vsearch").addEventListener("input", renderFleet);
  $("#vsearch").addEventListener("keydown", e => { const r = $("#fleetTable tbody tr"); if (e.key === "Enter" && r) openVehicle(r.dataset.reg); });
  $("#siteFilter").addEventListener("change", renderFleet);
  $("#onlyActive").addEventListener("change", renderFleet);

  function renderRecent() {
    const since = Date.now() - 7 * 864e5, list = (DATA.work || []).filter(w => (w.rec || w.t) >= since).sort((a, b) => (b.rec || b.t) - (a.rec || a.t));
    $("#recentTable").innerHTML = `<thead><tr><th>Date</th><th>Matrícula</th><th>Type</th><th>Work</th><th class="num">Total (${esc(DATA.currency)})</th></tr></thead><tbody>` +
      (list.length ? list.map(r => `<tr data-reg="${esc(r.reg)}"><td>${esc(r.date)}</td><td><b>${esc(r.reg)}</b></td><td>${esc(r.type)}${srcTag(r)}</td><td>${esc(r.work)}</td><td class="num">${r.total != null ? fmt(r.total) : '<span class="muted">to cost</span>'}</td></tr>`).join("")
        : '<tr><td colspan="5" class="muted">No work recorded in the last 7 days.</td></tr>') + "</tbody>";
    $$("#recentTable tbody tr[data-reg]").forEach(tr => tr.addEventListener("click", () => openVehicle(tr.dataset.reg)));
  }

  // ---------- Today: only what needs action ----------
  function renderToday() {
    if (!DATA) return;
    const act = DATA.fleet.filter(v => v.active), byReg = {}; act.forEach(v => byReg[v.reg] = v);
    const off = act.filter(v => v.operational === false);
    const faults = {}; DATA.defects.forEach(d => { if (byReg[d.reg]) (faults[d.reg] = faults[d.reg] || []).push(d); });
    const fregs = Object.keys(faults).sort((a, b) => faults[b].some(d => d.item === START_ITEM) - faults[a].some(d => d.item === START_ITEM) || faults[b].length - faults[a].length);
    const svc = act.filter(v => /^(OVERDUE|Due)/.test(v.status)).sort((a, b) => (a.status === "OVERDUE" ? 0 : 1) - (b.status === "OVERDUE" ? 0 : 1) || (a.kmTo ?? 1e9) - (b.kmTo ?? 1e9));
    const docs = []; act.forEach(v => (v.expiries || []).forEach(e => { if (e.days != null && e.days <= 30) docs.push({ v, e }); })); docs.sort((a, b) => a.e.days - b.e.days);
    const missed = act.filter(v => !v.check || v.check.days > 7).sort((a, b) => (b.check ? b.check.days : 1e9) - (a.check ? a.check.days : 1e9));
    const nFaults = Object.values(faults).reduce((t, l) => t + l.length, 0);
    $("#todayTiles").innerHTML = [[act.length, "vehicles", ""], [off.length, "off the road", off.length ? "bad" : ""], [nFaults, "open faults", nFaults ? "warn" : ""],
      [svc.filter(v => v.status === "OVERDUE").length, "services overdue", svc.some(v => v.status === "OVERDUE") ? "bad" : ""], [svc.filter(v => v.status !== "OVERDUE").length, "services due soon", ""],
      [docs.filter(x => x.e.days < 0).length, "documents expired", docs.some(x => x.e.days < 0) ? "bad" : ""], [missed.length, "no check for 7+ days", missed.length ? "warn" : ""]]
      .map(x => `<div class="tile ${x[2]}"><b>${x[0]}</b><span>${x[1]}</span></div>`).join("");
    const box = (id, title, n, rows, empty) => { $(id).innerHTML = `<h2>${title} ${n ? `<span class="count">${n}</span>` : ""}</h2>` + (n ? `<div class="tlist">${rows}</div>` : `<p class="muted">${empty}</p>`); };
    const row = (reg, main, side, cls) => `<div class="trow ${cls || ""}" data-reg="${esc(reg)}"><b>${esc(reg)}</b><span>${main}</span><small>${side || ""}</small></div>`;
    box("#tOff", "⛔ Off the road", off.length, off.map(v => row(v.reg, esc(v.opWhy || "Not operational"), esc(v.site), "bad")).join(""), "Every vehicle is operational.");
    box("#tFaults", "⚠ Vehicles with faults", fregs.length, fregs.map(r => { const l = faults[r], first = l[0];
      return row(r, `${l.length} fault${l.length > 1 ? "s" : ""} – ${esc(first.item)}${l.length > 1 ? " …" : ""}`, "since " + esc(l.map(d => d.date).sort((x, y) => new Date(x) - new Date(y))[0] || first.date), l.some(d => d.item === START_ITEM) ? "bad" : ""); }).join(""), "No open faults.");
    box("#tService", "🔧 Service due", svc.length, svc.map(v => row(v.reg, esc(v.label || v.status), v.kmTo != null ? fmt(v.kmTo) + " km to go" : esc(v.nextDate || ""), v.status === "OVERDUE" ? "bad" : "")).join(""), "No services due.");
    box("#tDocs", "📄 Documents", docs.length, docs.map(x => row(x.v.reg, esc(x.e.what) + " " + esc(x.e.date), x.e.days < 0 ? "EXPIRED" : x.e.days + " days", x.e.days < 0 ? "bad" : "")).join(""), "No documents expiring in the next 30 days.");
    box("#tMissed", "📋 No driver check for 7+ days", missed.length, missed.map(v => row(v.reg, esc(v.make), v.check ? "last " + esc(v.check.date) : "never")).join(""), "Every vehicle was checked this week.");
    $$("#tab-today .trow").forEach(el => el.addEventListener("click", () => openVehicle(el.dataset.reg)));
    renderFeed($("#tChecks"));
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
    $("#workHolder").appendChild(form);   // keep the work panel safe while the page is redrawn
    if (!v) { $("#vsel").value = ""; return renderVehiclesTab(); }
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
        <div class="phead"><h2>Open faults ${ds.length ? `<span class="count">${ds.length}</span>` : ""}</h2>
          <span class="pbtns">${ds.length > 1 ? '<button type="button" class="btn sec sm" id="fixTicked" disabled>✓ Fixed – ticked faults</button>' : ""}
          <button type="button" class="btn sm" id="addWork">＋ Record work</button></span></div>
        ${ds.length ? `<ol class="probs fx">${ds.map(d => `<li class="${d.item === START_ITEM ? "first" : ""}">
            ${ds.length > 1 ? `<input type="checkbox" class="ftick" data-fk="${esc(d.sid + "|" + d.item)}" title="Tick to record several faults as one job">` : ""}
            <div class="ptxt"><div><b>${esc(d.item)}</b>: ${esc(d.problem)}${d.latest ? `<br><span class="muted">Latest: ${esc(d.latest)}</span>` : ""}${d.photo ? ` · <a href="${esc(d.photo)}" target="_blank" rel="noopener">📷 photo</a>` : ""}</div>
            <small>${esc(d.date)}${d.times > 1 ? ` · <b>reported ${d.times}× – last ${esc(d.last)}</b>` : ""} · ${esc(d.by)} · <span class="pill ${d.status === "In progress" ? "p-Due" : "p-OVERDUE"}">${esc(d.status)}</span></small></div>
            <button type="button" class="btn sec sm fixone" data-fk="${esc(d.sid + "|" + d.item)}">✓ Fixed</button></li>`).join("")}</ol>`
          : '<p class="muted">No open faults on this vehicle.</p>'}
      </div>
      <div id="workSlot"></div>
      <div id="jobBox"></div>
      ${workCard(v)}
      <div class="vacts">
        ${(DATA.me || {}).all ? '<button type="button" class="btn sec" id="goJob">🧾 Job card</button>' : ""}
        <button type="button" class="btn sec" id="goChecks">📋 Driver checklists</button>
        <button type="button" class="btn sec" id="goCosts">💰 Cost list ${new Date().getFullYear()}</button></div>`;
    if ($("#goJob")) {   // job cards: fleet controller only, not depot logins
      $("#goJob").addEventListener("click", () => jobCard(v, ds));
      if (JOB.open === v.reg) jobCard(v, ds);
    }
    $("#goChecks").addEventListener("click", () => { REP.tab = 4; REP.veh = v.reg; REP.checkId = ""; showTab("reports"); });
    $("#goCosts").addEventListener("click", () => openPrintable({ action: "ledger", reg: v.reg, year: new Date().getFullYear() }, true));
    $$("[data-op]", out).forEach(b => b.addEventListener("click", () => setOp(v, b.dataset.op)));
    $("#addWork").addEventListener("click", () => openWork(v, []));
    $$(".fixone", out).forEach(b => b.addEventListener("click", () => openWork(v, [b.dataset.fk])));
    const ticked = () => $$(".ftick:checked", out).map(c => c.dataset.fk);
    $$(".ftick", out).forEach(c => c.addEventListener("change", () => { const n = ticked().length, b = $("#fixTicked"); b.disabled = !n; b.textContent = "✓ Fixed – " + (n ? n + " ticked fault" + (n > 1 ? "s" : "") : "ticked faults"); }));
    if ($("#fixTicked")) $("#fixTicked").addEventListener("click", () => openWork(v, ticked()));
    if (WP.open && WP.reg === v.reg) $("#workSlot").appendChild(form);   // the panel stays open while the page refreshes
  }
  $("#vsel").addEventListener("change", () => { closeWork(); showTab("vehicles"); scrollTo(0, 0); });

  // ---------- the work panel on a vehicle page: "Fixed" on a fault, or "Record work" ----------
  const WP = { open: false, reg: "" };
  function openWork(v, fix) {
    if (form.reg.value && form.reg.value !== v.reg && workText()) {
      if (!confirm("There is unsaved work for " + form.reg.value + ". Discard it and start on " + v.reg + "?")) return openVehicle(form.reg.value);
      store.del("draft"); const me = form.enteredBy.value; form.reset(); restoreDraft(); form.enteredBy.value = me;
    }
    if (form.reg.value !== v.reg) { form.reg.value = v.reg; vehicleChanged(); }
    let first = null;
    $$("#jobList .job.fault").forEach(el => { if (fix.includes(el.dataset.k)) { $(".jstat", el).value = "Closed"; el._sync(); first = first || el; } });
    if (fix.length && !form.type.value && DATA.types.includes("Repair")) form.type.value = "Repair";
    if (!form.km.value && v.latestKm) form.km.value = v.latestKm;
    if (!form.enteredBy.value) form.enteredBy.value = store.get("me", "") || ((DATA.me || {}).name || "");
    $("#wpTitle").textContent = (fix.length ? "✓ Fixed – " : "Record work – ") + v.reg;
    WP.open = true; WP.reg = v.reg; $("#workSlot").appendChild(form);
    totals(); saveDraft(); dateNote();
    form.scrollIntoView({ behavior: "smooth", block: "start" });
    const target = first || $("#jobList .job.other:last-child") || $("#jobList .job");
    setTimeout(() => target && $(".jwork", target).focus(), 300);
  }
  function closeWork() { WP.open = false; $("#workHolder").appendChild(form); }
  $("#cancelWork").addEventListener("click", () => closeWork());

  // ---------- job card: the vehicle's open faults + any extra jobs, printed for the workshop to fill in by hand ----------
  const JOB = { open: "", reg: "", skip: {}, extra: [], workshop: "", notes: "" };
  const QUICK_JOBS = [
    ["Service", "Revisão", "service"], ["Tyres", "Pneus"], ["Wheel alignment & balancing", "Alinhamento e calibragem"],
    ["Brakes – check", "Travões – verificar"], ["Battery – check / replace", "Bateria – verificar / substituir"], ["Diagnostic scan", "Diagnóstico"]];
  const SVC_ITEMS = [["Engine oil", "Óleo do motor"], ["Oil filter", "Filtro de óleo"], ["Fuel filter", "Filtro de combustível"], ["Air filter", "Filtro de ar"],
    ["AC filter", "Filtro do AC"], ["Coolant", "Líquido refrigerante"], ["Belts", "Correias"], ["Brake fluid", "Fluido de travões"],
    ["Gearbox oil", "Óleo da caixa"], ["Diff oil", "Óleo do diferencial"], ["Grease points", "Pontos de massa"], ["Lights & wipers", "Luzes e escovas"]];
  function jobCard(v, ds) {
    if (JOB.reg !== v.reg) Object.assign(JOB, { reg: v.reg, skip: {}, extra: [], workshop: "", notes: "" });
    JOB.open = v.reg;
    const box = $("#jobBox");
    box.innerHTML = `<div class="card jobcard">
      <h2>🧾 Job card – ${esc(v.reg)} <button type="button" class="linkbtn" id="jcClose">close</button></h2>
      <p class="muted small">Tick what goes on the card, add any other jobs, then print it for the workshop. They write by hand what they did; record it afterwards with <b>Record work</b>.</p>
      <h3>Open faults</h3>
      ${ds.length ? ds.map((d, i) => `<label class="jcrow"><input type="checkbox" data-jf="${i}" ${JOB.skip[i] ? "" : "checked"}> <span><b>${esc(d.item)}</b>: ${esc(d.latest || d.problem)} <small class="muted">· ${esc(d.date)}${d.times > 1 ? " · reported " + d.times + "×" : ""}</small></span></label>`).join("") : '<p class="muted">No open faults.</p>'}
      <h3>Other jobs</h3>
      <div class="jcquick">${QUICK_JOBS.map((q, i) => `<button type="button" class="btn sec sm" data-jq="${i}">+ ${esc(q[0])}</button>`).join("")}</div>
      <div class="jcadd"><input type="text" id="jcText" placeholder="Other job, e.g. Replace rear bumper cover"><button type="button" class="btn sec sm" id="jcAdd">+ Add</button></div>
      ${JOB.extra.length ? `<ol class="jcextra">${JOB.extra.map((x, i) => `<li>${esc(x.en)}${x.service ? ' <small class="muted">(with the service checklist)</small>' : ""} <button type="button" class="linkbtn" data-jx="${i}">✕ remove</button></li>`).join("")}</ol>` : ""}
      <div class="two"><label>Workshop / mechanic <small class="muted">(optional – or leave blank to fill in)</small><input type="text" id="jcWs" value="${esc(JOB.workshop)}" list="workshops"></label>
        <label>Instructions for the workshop <small class="muted">(optional)</small><input type="text" id="jcNotes" value="${esc(JOB.notes)}" placeholder="e.g. Call before replacing anything over 5,000 MZN"></label></div>
      <div class="actions" style="position:static"><button type="button" class="btn" id="jcPrint">🖨 Print job card</button></div>
    </div>`;
    const redraw = () => jobCard(v, ds);
    $("#jcClose").onclick = () => { JOB.open = ""; box.innerHTML = ""; };
    $$("[data-jf]", box).forEach(c => c.onchange = () => { JOB.skip[c.dataset.jf] = !c.checked; });
    $$("[data-jq]", box).forEach(b => b.onclick = () => { const q = QUICK_JOBS[+b.dataset.jq]; if (!JOB.extra.some(x => x.en === q[0])) JOB.extra.push({ en: q[0], pt: q[1], service: q[2] === "service" }); redraw(); });
    $$("[data-jx]", box).forEach(b => b.onclick = () => { JOB.extra.splice(+b.dataset.jx, 1); redraw(); });
    const add = () => { const t = $("#jcText").value.trim(); if (t) { JOB.extra.push({ en: t }); redraw(); $("#jcText").focus(); } };
    $("#jcAdd").onclick = add; $("#jcText").onkeydown = e => { if (e.key === "Enter") { e.preventDefault(); add(); } };
    $("#jcWs").oninput = e => { JOB.workshop = e.target.value; };
    $("#jcNotes").oninput = e => { JOB.notes = e.target.value; };
    $("#jcPrint").onclick = () => printJobCard(v, ds.filter((d, i) => !JOB.skip[i]), JOB.extra);
    box.scrollIntoView({ behavior: "smooth", block: "start" });
  }
  function printJobCard(v, faults, extra) {
    if (!faults.length && !extra.length) return toast("Tick a fault or add a job first.");
    const now = new Date(), p2 = n => String(n).padStart(2, "0");
    const ymd = `${now.getFullYear()}-${p2(now.getMonth() + 1)}-${p2(now.getDate())}`;
    const no = "JC-" + v.reg.replace(/\s+/g, "") + "-" + ymd.replace(/-/g, "").slice(2) + "-" + p2(now.getHours()) + p2(now.getMinutes());
    const logo = new URL("../icons/dm27fleet-header.png", location.href).href;
    const lines = n => '<div class="ln"></div>'.repeat(n);
    const c = v.check, exp = (v.expiries || []).filter(e => e.days < 0).map(e => e.what + " expired " + e.date);
    let n = 0;
    const rows = faults.map(d => `<tr><td class="no">${++n}</td><td><b>${esc(d.item)}</b><div>${esc(d.problem)}</div>${d.latest ? `<div class="lt">Latest / Último: ${esc(d.latest)}</div>` : ""}
        <div class="sm">Reported / Reportado ${esc(d.date)}${d.times > 1 ? " · " + d.times + "× – last " + esc(d.last) : ""} · ${esc(d.by)}</div></td>
        <td>${lines(3)}</td><td class="bx">☐</td><td></td></tr>`).join("") +
      extra.map(x => `<tr><td class="no">${++n}</td><td><b>${esc(x.en)}</b>${x.pt ? ` <span class="sm">/ ${esc(x.pt)}</span>` : ""}
        ${x.service ? `<div class="svc">${SVC_ITEMS.map(s => `<span>☐ ${esc(s[0])} <i>${esc(s[1])}</i></span>`).join("")}</div>` : ""}</td>
        <td>${lines(x.service ? 4 : 3)}</td><td class="bx">☐</td><td></td></tr>`).join("") +
      [1, 2].map(() => `<tr class="blank"><td class="no">${++n}</td><td>${lines(2)}</td><td>${lines(2)}</td><td class="bx">☐</td><td></td></tr>`).join("");
    const html = `<!DOCTYPE html><html><head><meta charset="utf-8"><title>${esc(v.reg)} - Job card - ${ymd}</title><style>
      @page{size:A4;margin:12mm}*{box-sizing:border-box}body{font:10.5pt/1.35 Arial,Helvetica,sans-serif;color:#111;margin:0}
      .hd{display:flex;align-items:center;gap:14px;border-bottom:3px solid #011439;padding-bottom:8px}.hd img{height:46px}
      .hd h1{font-size:18pt;margin:0;color:#011439;flex:1}.hd h1 small{display:block;font-size:10pt;color:#555;font-weight:normal}
      .no{white-space:nowrap}.hd .ref{text-align:right;font-size:9pt}.hd .ref b{font-size:11pt}
      .veh{display:grid;grid-template-columns:repeat(4,1fr);gap:0;border:1px solid #999;margin:10px 0}
      .veh div{padding:5px 7px;border-right:1px solid #ccc;border-bottom:1px solid #ccc}.veh span{display:block;font-size:7.5pt;color:#555;text-transform:uppercase}
      .veh b{font-size:11pt}.alert{background:#fde8e8;color:#b00020;font-weight:bold;padding:5px 8px;margin:6px 0;border:1px solid #e3a3a3}
      .fill{display:grid;grid-template-columns:2fr 1fr 1fr 1fr 1fr;border:1px solid #999;margin:8px 0}.fill div{padding:4px 7px 18px;border-right:1px solid #ccc;font-size:7.5pt;color:#555;text-transform:uppercase}
      .note{border-left:4px solid #f5a623;background:#fff7e6;padding:5px 8px;margin:6px 0}
      table{width:100%;border-collapse:collapse;margin-top:8px}th{background:#011439;color:#fff;font-size:8pt;text-align:left;padding:5px;text-transform:uppercase}
      td{border:1px solid #999;padding:5px;vertical-align:top}td.no{width:22px;text-align:center;font-weight:bold}td.bx{width:42px;text-align:center;font-size:16pt}
      tr{page-break-inside:avoid}.sm{font-size:8pt;color:#555}.lt{font-size:9pt;color:#333}
      .ln{border-bottom:1px solid #bbb;height:19px}.svc{display:grid;grid-template-columns:1fr 1fr 1fr;gap:1px 8px;margin-top:4px;font-size:8.5pt}.svc i{color:#777;font-size:8pt}
      h2{font-size:10pt;margin:12px 0 0;color:#011439;text-transform:uppercase}
      .parts td{height:22px}.sign{display:grid;grid-template-columns:1fr 1fr;gap:16px;margin-top:14px}
      .sign div{border-top:1px solid #333;padding-top:3px;font-size:8pt;color:#555;height:34px}
      .keep{page-break-inside:avoid}h2{page-break-after:avoid}.ft{margin-top:10px;font-size:8pt;color:#666;text-align:center}</style></head><body>
      <div class="hd"><img src="${logo}" alt=""><h1>JOB CARD<small>Ficha de trabalho</small></h1>
        <div class="ref">No. / Nº<br><b>${no}</b><br>Issued / Emitida ${esc(ymd.split("-").reverse().join("/"))}</div></div>
      <div class="veh">
        <div><span>Matrícula</span><b>${esc(v.reg)}</b></div><div><span>Vehicle / Viatura</span><b>${esc(v.make || "")}</b></div>
        <div><span>Site / Local</span><b>${esc(v.site || "")}</b></div><div><span>Latest km / Últimos km</span><b>${v.latestKm ? fmt(v.latestKm) : "–"}</b></div>
        <div><span>Next service / Próxima revisão</span><b>${v.nextKm ? fmt(v.nextKm) + " km" : "–"}${v.nextDate ? " / " + esc(v.nextDate) : ""}</b></div>
        <div><span>Service status / Estado</span><b>${esc(v.label || v.status || "")}</b></div>
        <div><span>Last check / Última inspeção</span><b>${c ? esc(c.date) : "–"}</b></div>
        <div><span>Workshop / Oficina</span><b>${esc(JOB.workshop || "")}</b></div></div>
      ${v.operational === false ? `<div class="alert">⛔ NOT OPERATIONAL / VIATURA PARADA – ${esc(v.opWhy || "")}</div>` : ""}
      ${exp.length ? `<div class="alert" style="background:#fff4df;color:#8a5300;border-color:#e8c27a">Documents / Documentos: ${esc(exp.join(" · "))}</div>` : ""}
      ${JOB.notes ? `<div class="note"><b>Instructions / Instruções:</b> ${esc(JOB.notes)}</div>` : ""}
      <div class="fill"><div>Mechanic / Mecânico</div><div>Date in / Entrada</div><div>Km in / Km entrada</div><div>Date out / Saída</div><div>Km out / Km saída</div></div>
      <table><thead><tr><th>#</th><th>Job / Trabalho</th><th style="width:40%">Work done – parts used / Trabalho feito – peças</th><th>Done<br>Feito</th><th style="width:52px">Hours<br>Horas</th></tr></thead><tbody>${rows}</tbody></table>
      <div class="keep"><h2>Parts used / Peças usadas</h2>
      <table class="parts"><thead><tr><th style="width:45%">Part / Peça</th><th>Part no. / Nº da peça</th><th style="width:60px">Qty / Qtd</th><th style="width:90px">Cost / Custo</th></tr></thead>
        <tbody>${"<tr><td></td><td></td><td></td><td></td></tr>".repeat(6)}</tbody></table>
      <h2>Other faults found / Outras avarias encontradas</h2>${lines(3)}
      <div class="sign"><div>Mechanic name &amp; signature / Nome e assinatura do mecânico</div><div>Checked by supervisor – name, signature, date / Verificado pelo supervisor</div></div></div>
      <div class="ft">Return this card to the fleet controller · Devolva esta ficha ao controlador da frota · DM27 Fleet ${no}</div>
      </body></html>`;
    let f = $("#jcFrame");
    if (!f) { f = document.createElement("iframe"); f.id = "jcFrame"; f.style.cssText = "position:fixed;right:0;bottom:0;width:0;height:0;border:0"; document.body.appendChild(f); }
    f.onload = () => {
      const old = document.title; document.title = `${v.reg} - Job card - ${ymd}`;   // "Save as PDF" file name
      setTimeout(() => { f.contentWindow.focus(); f.contentWindow.print(); setTimeout(() => { document.title = old; }, 1500); }, 300);
    };
    f.srcdoc = html;
  }

  // latest driver checks, newest received at the top, problems highlighted
  function renderFeed(target) {
    const list = (DATA.checks || []).slice(0, 12);
    const badge = c => c.closed && (c.starts === "No" || c.problems) ? `<span class="tag t-grey">✓ ${c.problems} fault${c.problems === 1 ? "" : "s"} closed</span>`
      : c.starts === "No" ? '<span class="tag t-bad">⛔ WILL NOT START</span>'
      : c.result === "ALL OK" ? '<span class="tag t-ok">✓ All OK</span>'
      : `<span class="tag t-bad">⚠ ${c.problems} problem${c.problems === 1 ? "" : "s"}</span>` + (c.running === "No" ? ' <span class="tag t-warn">Not running well</span>' : "");
    target.innerHTML = `<h2>Latest driver checks <span class="muted small">– newest received first · click one to open the vehicle</span></h2>
      ${list.length ? `<div class="feed">${list.map(c => `
        <div class="chk ${(c.starts === "No" || c.problems) && !c.closed ? "bad" : "ok"}" data-reg="${esc(c.reg)}">
          <div class="chead"><span class="when">${esc(c.received)}</span><b class="reg">${esc(c.reg)}</b><span class="muted">${esc(c.make)} · ${esc(c.site)}</span>${badge(c)}${c.edits ? ' <span class="tag t-grey">edited</span>' : ""}</div>
          <div class="meta">${esc(c.type)} check ${esc(c.date)} · ${esc(c.by)}${c.km ? " · " + fmt(c.km) + " km" : ""}</div>
          ${c.details ? `<ul class="pd">${c.details.split("\n").filter(Boolean).map(l => { const i = l.indexOf(": "); return `<li>${i > 0 ? `<b>${esc(l.slice(0, i))}</b>: ${esc(l.slice(i + 2))}` : esc(l)}</li>`; }).join("")}</ul>` : ""}
          ${c.warnings ? `<div class="warnl">⚠ ${esc(c.warnings)}</div>` : ""}
          ${c.notes ? `<div class="meta">📝 <b>Controller:</b> ${esc(c.notes)}</div>` : ""}
        </div>`).join("")}</div>` : '<p class="muted">No checks received yet.</p>'}`;
    $$(".chk", target).forEach(el => el.addEventListener("click", () => openVehicle(el.dataset.reg)));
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
      const keep = v.reg; await load(); $("#vsel").value = keep; showTab("vehicles");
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
    renderJobs(v);
  }
  // vehicles with open faults (defects not yet closed) are shaded in the list, and the box stays shaded when one is chosen
  function shadeReg() { const o = form.reg.selectedOptions[0]; form.reg.classList.toggle("fault", !!(o && o.classList.contains("fault"))); }
  form.reg.addEventListener("change", shadeReg);
  form.addEventListener("reset", () => setTimeout(shadeReg));
  form.reg.addEventListener("change", vehicleChanged);

  // ---------- jobs: one box per open fault (+ extra jobs); type what was done, then that job's parts ----------
  const cur = () => (DATA ? DATA.currency : "");
  function renderJobs(v) {
    const d = store.get("draft", {}) || {};
    const saved = {}; (d.reg === form.reg.value ? d.jobs || [] : []).forEach(j => { if (j.k) saved[j.k] = j; });
    const extra = (d.reg === form.reg.value ? d.jobs || [] : []).filter(j => !j.k);
    const list = $("#jobList"); list.innerHTML = "";
    if (!v) { list.innerHTML = '<p class="muted">Choose a vehicle.</p>'; return; }
    DATA.defects.filter(x => x.reg === v.reg).forEach(x => list.appendChild(jobBox(x, saved[x.sid + "|" + x.item])));
    extra.forEach(j => list.appendChild(jobBox(null, j)));
    if (!$$(".job", list).length || !extra.length) list.appendChild(jobBox(null, null));
    totals();
  }
  function jobBox(def, j) {
    j = j || {};
    const el = document.createElement("div");
    el.className = "job" + (def ? " fault" : " other");
    if (def) Object.assign(el.dataset, { k: def.sid + "|" + def.item, r: def.r, sid: def.sid, item: def.item });
    el.innerHTML = (def ? `<div class="jhead"><div class="what"><b>${esc(def.item)}</b>: ${esc(def.problem)}${def.latest ? ` <span class="muted">· latest: ${esc(def.latest)}</span>` : ""}
          <br><small>${esc(def.date)}${def.times > 1 ? ` · reported ${def.times}× – last ${esc(def.last)}` : ""} · ${esc(def.by)} · now ${esc(def.status)}</small></div>
          <select class="jstat"><option value="">Not this job</option><option value="In progress">Started – in progress</option><option value="Closed">✓ Fixed</option></select></div>`
        : `<div class="jhead"><div class="what"><b>Other work</b> <span class="muted">– not one of the faults above</span></div><button type="button" class="linkbtn jdel" title="Remove this job">remove</button></div>`) +
      `<textarea class="jwork" rows="1" placeholder="${def ? "What was done on this fault…" : "What was done, e.g. Oil and filter changed"}"></textarea>
       <div class="jparts hidden"><table class="parts"><thead><tr><th style="width:36%">Part</th><th style="width:20%">Part no.</th><th style="width:9%">Qty</th><th style="width:15%">Unit cost</th><th style="width:14%" class="num">Line</th><th></th></tr></thead><tbody class="prows"></tbody></table>
         <button type="button" class="btn sec sm jadd">＋ Part</button> <span class="muted small">No parts? Leave blank.</span></div>`;
    const st = $(".jstat", el), wk = $(".jwork", el), box = $(".jparts", el);
    if (st) st.value = j.status || "";
    wk.value = j.action || "";
    (j.parts || []).forEach(p => partRow(el, p));
    const sync = () => {
      if (st && !st.value && wk.value.trim()) st.value = "Closed";      // typing the work on a fault = it was fixed (change to Started if not)
      const on = !!wk.value.trim() || !!(st && st.value);
      if (wk.value.trim()) { box.classList.remove("hidden"); if (!$$(".prows tr", el).length) partRow(el); }   // parts lines come once the work is typed
      el.classList.toggle("on", on);
      wk.style.height = "auto"; wk.style.height = Math.max(40, wk.scrollHeight + 2) + "px";
    };
    wk.addEventListener("input", sync); if (st) st.addEventListener("change", sync);
    $(".jadd", el).addEventListener("click", () => { partRow(el); $(".prows tr:last-child .p-part", el).focus(); });
    const del = $(".jdel", el); if (del) del.addEventListener("click", () => { el.remove(); if (!$$(".job.other", $("#jobList")).length) $("#jobList").appendChild(jobBox(null, null)); totals(); saveDraft(); });
    el._sync = sync; setTimeout(sync);
    if (j.parts && j.parts.length) box.classList.remove("hidden");
    return el;
  }
  $("#addJob").addEventListener("click", () => { const el = jobBox(null, null); $("#jobList").appendChild(el); $(".jwork", el).focus(); });
  function partRow(job, p = {}) {
    const tr = document.createElement("tr");
    tr.innerHTML = `<td><input class="p-part" list="partNames" value="${esc(p.part || "")}" placeholder="Part"></td><td><input class="p-no" value="${esc(p.partNo || "")}"></td>
      <td><input class="p-qty" type="number" min="0" step="any" value="${esc(p.qty || 1)}"></td><td><input class="p-unit" type="number" min="0" step="0.01" value="${esc(p.unit || "")}"></td>
      <td class="num p-line">0</td><td><button type="button" class="btn x" title="Remove">×</button></td>`;
    $(".prows", job).appendChild(tr);
    $(".x", tr).addEventListener("click", () => { tr.remove(); totals(); saveDraft(); });
    $(".p-part", tr).addEventListener("change", e => {   // remember last part no. / price for this part
      const known = (DATA && DATA.parts || {})[e.target.value];
      if (known) { if (!$(".p-no", tr).value) $(".p-no", tr).value = known.partNo || ""; if (!$(".p-unit", tr).value) $(".p-unit", tr).value = known.unit || ""; }
      totals();
    });
    totals();
  }
  const rowsOf = job => $$(".prows tr", job).map(tr => ({ part: $(".p-part", tr).value.trim(), partNo: $(".p-no", tr).value.trim(), qty: $(".p-qty", tr).value, unit: $(".p-unit", tr).value }));
  const jobsOf = () => $$("#jobList .job").map(el => ({ k: el.dataset.k || "", r: el.dataset.r, sid: el.dataset.sid, item: el.dataset.item,
    status: el.dataset.k ? $(".jstat", el).value : "", action: $(".jwork", el).value.trim(), parts: rowsOf(el) }));
  const partsOf = () => jobsOf().filter(j => j.status || j.action).flatMap(j => j.parts).filter(p => p.part)
    .map(p => ({ part: p.part, partNo: p.partNo, qty: Number(p.qty) || 1, unit: Number(p.unit) || 0 }));
  // the "Work done" text the server keeps: one line per job
  const workText = () => jobsOf().map(j => j.k ? (j.status ? j.item + " – " + (j.action || (j.status === "Closed" ? "fixed" : "started")) : (j.action ? j.item + " – " + j.action : "")) : j.action)
    .filter(Boolean).join("\n");
  function totals() {
    let parts = 0;
    $$("#jobList .job").forEach(job => {
      let jt = 0;
      $$(".prows tr", job).forEach(tr => { const l = (Number($(".p-qty", tr).value) || 0) * (Number($(".p-unit", tr).value) || 0); $(".p-line", tr).textContent = fmt(l); jt += l; });
      if (job.dataset.k ? $(".jstat", job).value || $(".jwork", job).value.trim() : $(".jwork", job).value.trim()) parts += jt;
    });
    $("#partsTotal").textContent = fmt(parts) + " " + cur();
    const total = parts + (Number(form.labour.value) || 0) + (Number(form.other.value) || 0);
    $("#grandTotal").textContent = fmt(total) + " " + cur();
    return total;
  }
  form.addEventListener("input", () => { totals(); saveDraft(); dateNote(); });
  // warn when the work date is not today, so an old date is not saved by mistake
  function dateNote() {
    let n = $("#dateNote");
    if (!n) { n = document.createElement("small"); n.id = "dateNote"; n.className = "datenote"; form.date.insertAdjacentElement("afterend", n); }
    const v = form.date.value, t = today();
    n.textContent = !v || v === t ? "" : v > t ? "⚠ This date is in the future" : "⚠ Not today – the work was done on " + v.split("-").reverse().join("/") + "?";
  }

  // ---------- draft (so nothing is lost if the page is closed) ----------
  function saveDraft() {
    const f = new FormData(form), d = {};
    ["reg", "date", "km", "type", "workshop", "invoiceNo", "labour", "other", "followups", "notes"].forEach(k => d[k] = f.get(k) || "");
    d.jobs = jobsOf().filter(j => j.status || j.action || j.parts.some(p => p.part)).map(j => ({ k: j.k, status: j.status, action: j.action, parts: j.parts }));
    d.savedOn = today();   // a draft's date is only kept on the day it was typed
    store.set("draft", d);
    if (form.enteredBy.value) store.set("me", form.enteredBy.value);
  }
  function restoreDraft() {
    const d = store.get("draft", null);
    // the work date starts as today; a draft keeps its date only if it was typed today (an old draft must not carry an old date)
    form.date.value = (d && d.date && d.savedOn === today()) ? d.date : today();
    dateNote();
    form.enteredBy.value = store.get("me", "");
    if (d) ["reg", "km", "type", "workshop", "invoiceNo", "labour", "other", "followups", "notes"].forEach(k => { if (form[k] && d[k] != null) form[k].value = d[k]; });
    totals();
  }
  $("#clearForm").addEventListener("click", () => {
    if (!confirm("Clear the whole form?")) return;
    const r = form.reg.value, me = form.enteredBy.value;
    store.del("draft"); form.reset(); form.invoice.value = ""; restoreDraft(); form.reg.value = r; form.enteredBy.value = me; vehicleChanged(); $("#formMsg").textContent = "";
  });

  // ---------- submit ----------
  const readFile = file => new Promise((ok, bad) => { const r = new FileReader(); r.onload = () => ok(String(r.result).split(",")[1]); r.onerror = bad; r.readAsDataURL(file); });
  form.addEventListener("submit", async e => {
    e.preventDefault();
    $$(".invalid", form).forEach(el => el.classList.remove("invalid"));
    const errs = [];
    form.work.value = workText();
    if (!form.work.value) { $("#jobList").classList.add("invalid"); errs.push("work"); }
    ["reg", "date", "type", "enteredBy"].forEach(k => { if (!String(form[k].value).trim()) { form[k].classList.add("invalid"); errs.push(k); } });
    const v = DATA.fleet.find(x => x.reg === form.reg.value);
    const km = Number(form.km.value);
    if (km && v && v.latestKm && km < v.latestKm - 50 && !confirm(`The km (${fmt(km)}) is lower than the latest known for this vehicle (${fmt(v.latestKm)}). Save anyway?`)) return;
    const file = form.invoice.files[0];
    if (file && file.size > 15 * 1024 * 1024) { errs.push("invoice"); form.invoice.classList.add("invalid"); }
    if (errs.length) { $("#formMsg").textContent = "Please complete the highlighted fields – at least one job needs what was done" + (errs.includes("invoice") ? " (invoice must be under 15 MB)" : "") + "."; return; }
    $("#formMsg").textContent = "";
    const btn = $("#submitBtn"); btn.disabled = true; btn.textContent = "Saving…";
    try {
      const close = jobsOf().filter(j => j.k && j.status).map(j => ({ r: j.r, sid: j.sid, item: j.item, status: j.status, action: j.action }));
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
      form.reset(); form.enteredBy.value = me; form.invoice.value = ""; form.date.value = today(); dateNote();
      toast(`Saved – ${payload.row["Matrícula"]}${j.total ? ", total " + fmt(j.total) + " " + DATA.currency : ""}`, 5000);
      closeWork(); await load();
    } catch (err) {
      $("#formMsg").textContent = "Not saved: " + err.message + ". Your entries are kept – try again.";
    } finally { btn.disabled = false; btn.textContent = "Save work record"; }
  });

  if (!CFG || !CFG.ENDPOINT) { $("#loading").textContent = "config.js is missing the database address."; return; }
  // personal login link: …/controller/?k=KEY logs in once, then the key is taken out of the address bar
  try {
    const qk = new URLSearchParams(location.search).get("k");
    if (qk) {
      store.set("ckey", qk.trim());   // added to the logins on this PC – the others (e.g. the controller key) are kept
      history.replaceState(null, "", location.pathname + location.hash);
    }
  } catch (e) {}
  load(true);
})();
