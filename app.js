/* Vehicle Check – LBH Vehicles
   Offline-first phone app. Checks are saved on the phone (IndexedDB) and sent
   to the Google Apps Script endpoint in config.js whenever there is signal. */
(function () {
  "use strict";
  // Supervisor service/repair report: only "Service" and "Service + Repair" restart the service schedule
  const JOB_TYPES = [["Service", "Service", "Revisão"], ["Repair", "Repair", "Reparação"], ["Service + Repair", "Service + repair", "Revisão + reparação"],
    ["Tyres", "Tyres", "Pneus"], ["Bodywork", "Bodywork", "Chaparia"], ["Other", "Other", "Outro"]];
  const CFG = window.APP_CONFIG || {};
  const MODE = window.APP_MODE === "supervisor" ? "supervisor" : "driver";   // set in supervisor/index.html
  const BASE = window.APP_BASE || "";                                        // "../" for the supervisor page
  const LIGHTS = window.LIGHT_LIST || [], ITEMS = window.CHECK_ITEMS, PARTS = window.SERVICE_PARTS, TYRES = window.TYRE_POSITIONS || [], TACTS = window.TYRE_ACTIONS || [];
  const $ = (s, el = document) => el.querySelector(s);
  const $$ = (s, el = document) => Array.from(el.querySelectorAll(s));
  const view = $("#view");

  // ---------- small helpers ----------
  const ls = {
    get(k, d) { try { const v = localStorage.getItem("vc." + k); return v == null ? d : JSON.parse(v); } catch (e) { return d; } },
    set(k, v) { try { localStorage.setItem("vc." + k, JSON.stringify(v)); } catch (e) {} }
  };
  let lang = ls.get("lang", (navigator.language || "en").toLowerCase().startsWith("pt") ? "pt" : "en");
  const t = (k, vars) => {
    let s = (T[lang] && T[lang][k]) || T.en[k] || k;
    if (vars) for (const v in vars) s = s.replace("{" + v + "}", vars[v]);
    return s;
  };
  const esc = s => String(s == null ? "" : s).replace(/[&<>"']/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
  const today = () => { const d = new Date(); d.setMinutes(d.getMinutes() - d.getTimezoneOffset()); return d.toISOString().slice(0, 10); };
  const uid = () => Date.now().toString(36) + "-" + Math.random().toString(36).slice(2, 8);
  const configured = () => CFG.ENDPOINT && /^https:\/\//.test(CFG.ENDPOINT);
  const itemName = (it, l = lang) => l === "pt" ? it.pt : it.en;
  function toast(msg, ms = 2600) {
    const el = $("#toast"); el.textContent = msg; el.classList.remove("hidden");
    clearTimeout(toast._t); toast._t = setTimeout(() => el.classList.add("hidden"), ms);
  }

  // ---------- IndexedDB (queue + drafts; holds photos) ----------
  const DB = (() => {
    let p;
    const open = () => p || (p = new Promise((res, rej) => {
      const r = indexedDB.open("vehicle-check", 1);
      r.onupgradeneeded = () => { r.result.createObjectStore("queue", { keyPath: "id" }); r.result.createObjectStore("drafts"); };
      r.onsuccess = () => res(r.result); r.onerror = () => rej(r.error);
    }));
    const tx = (store, mode, fn) => open().then(db => new Promise((res, rej) => {
      const x = db.transaction(store, mode), s = x.objectStore(store); const out = fn(s);
      x.oncomplete = () => res(out && "result" in out ? out.result : undefined); x.onerror = () => rej(x.error);
    }));
    return {
      put: (store, val, key) => tx(store, "readwrite", s => s.put(val, key)),
      get: (store, key) => tx(store, "readonly", s => s.get(key)),
      del: (store, key) => tx(store, "readwrite", s => s.delete(key)),
      all: store => tx(store, "readonly", s => s.getAll())
    };
  })();

  // ---------- history (small list, no photos) ----------
  const history = {
    list: () => ls.get("history", []),
    add(h) { const l = history.list().filter(x => x.id !== h.id); l.unshift(h); ls.set("history", l.slice(0, 30)); },
    get: id => history.list().find(x => x.id === id),
    mark(id, status) { const l = history.list(); const h = l.find(x => x.id === id); if (h) { h.status = status; ls.set("history", l); } }
  };
  // remembered names / vehicles for quick filling
  const prefs = {
    get: () => ls.get("prefs", { names: [], depts: [], vehicles: {} }),
    learn(f) {
      const p = prefs.get();
      const addTo = (arr, v) => { v = (v || "").trim(); if (!v) return arr; return [v, ...arr.filter(x => x.toUpperCase() !== v.toUpperCase())].slice(0, 25); };
      p.names = addTo(addTo(addTo(p.names, f.regularDriver), f.inspector2), f.inspector1);
      p.depts = addTo(p.depts, f.department);
      const m = (f.matricula || "").trim().toUpperCase();
      if (m) {
        const prev = p.vehicles[m] || {};
        p.vehicles[m] = Object.assign(prev, { vehicle: f.vehicle || prev.vehicle, inspExp: f.inspExp || prev.inspExp, licExp: f.licExp || prev.licExp,
          insExp: f.insExp || prev.insExp, nextService: f.nextService || prev.nextService, department: f.department || prev.department });
      }
      ls.set("prefs", p);
    }
  };

  // ---------- network banner ----------
  function updateNet() {
    const b = $("#netBanner");
    if (!configured()) { b.textContent = t("notConfigured"); b.classList.remove("hidden"); return; }
    if (!navigator.onLine) { b.textContent = t("offline"); b.classList.remove("hidden"); } else b.classList.add("hidden");
  }
  window.addEventListener("online", () => { updateNet(); sync(); refreshFleetList(); });
  window.addEventListener("offline", updateNet);

  // ---------- sending ----------
  let syncing = false;
  async function sync(manual) {
    if (syncing || !configured()) return;
    syncing = true; refreshPending();
    let sentAny = false, failed = false;
    try {
      const q = (await DB.all("queue")).sort((a, b) => a.created.localeCompare(b.created));
      for (const rec of q) {
        try {
          const ctrl = new AbortController(); const to = setTimeout(() => ctrl.abort(), 90000);
          const res = await fetch(CFG.ENDPOINT, { method: "POST", body: JSON.stringify(buildPayload(rec)),
            headers: { "Content-Type": "text/plain;charset=utf-8" }, redirect: "follow", signal: ctrl.signal });
          clearTimeout(to);
          const j = await res.json();
          if (!j.ok) throw new Error(j.error || "server");
          await DB.del("queue", rec.id); history.mark(rec.id, "sent"); sentAny = true;
        } catch (e) { failed = true; console.warn("send failed", e); break; }
      }
    } finally { syncing = false; }
    if (manual && failed) toast(t("sendFail"));
    refreshPending(); if (sentAny && (location.hash === "" || location.hash === "#/")) renderHome();
    return !failed;
  }
  setInterval(() => { if (navigator.onLine) sync(); }, 60000);
  document.addEventListener("visibilitychange", () => { if (!document.hidden) sync(); });

  async function refreshPending() {
    const el = $("#pendingBox"); if (!el) return;
    const n = (await DB.all("queue")).length;
    el.classList.toggle("zero", n === 0);
    $(".n", el).textContent = n;
    $(".lbl", el).textContent = n ? t("pending") : t("pendingNone");
    const b = $("button", el); b.classList.toggle("hidden", n === 0); b.disabled = syncing; b.textContent = syncing ? t("sending") : t("sendNow");
  }

  // ---------- turning a saved record into the spreadsheet row ----------
  function expiryState(dateStr, ref) {
    if (!dateStr) return "";
    const d = new Date(dateStr), r = new Date(ref || today());
    if (d < r) return "expired";
    if ((d - r) / 864e5 <= 30) return "soon";
    return "";
  }
  const isBad = v => v === "bad" || v === "yes";
  // Question 1: does the vehicle start? Kept in form.items.starts = { v: "yes"|"no", run, why, note, photos }
  const START_IT = { id: "starts", en: "Vehicle starts & runs", pt: "A viatura arranca e trabalha" };
  const startOf = f => (f.items && f.items.starts) || {};
  const noStart = f => startOf(f).v === "no";
  function startProblem(f) {
    const s = startOf(f), note = String(s.note || "").trim();
    if (s.v === "no") return "Will not start – " + (note || (s.why === "yes" ? "reason given: none" : "reason unknown"));
    if (s.v === "yes" && s.run === "no") return "Not running well – " + note;
    return "";
  }
  function defectsOf(f) {
    const sp = startProblem(f);
    return (sp ? [{ it: START_IT, note: sp }] : [])
      .concat(...ITEMS.filter(it => f.items[it.id] && isBad(f.items[it.id].v)).map(it => {
        const a = f.items[it.id];
        if (it.multi === "other") return (a.faults && a.faults.length ? a.faults : [{ note: a.note || "" }]).map((x, k) =>
          ({ it: { id: it.id, en: "Other fault" + (k ? " " + (k + 1) : ""), pt: "Outra avaria" + (k ? " " + (k + 1) : "") }, note: x.note || "" }));
        if (it.multi !== "lights") return [{ it, note: a.note || "" }];
        const fl = (a.faults || []).filter(x => x.id);
        return fl.length ? fl.map(x => { const L = LIGHTS.find(l => l.id === x.id) || { en: x.id, pt: x.id };
          return { it: { id: it.id, en: it.en + " – " + L.en, pt: it.pt + " – " + L.pt }, note: x.note || "" }; }) : [{ it, note: a.note || "" }];
      }));
  }
  // ---------- quick fault report: turned into a check form that only has the faulty items, so it flags exactly like a check ----------
  const FAULT_REPORT = "Fault report";
  function faultOptions() {
    const o = [["start_no", t("faultStartNo")], ["start_run", t("faultStartRun")]];
    ITEMS.filter(it => it.id !== "other_fault").forEach(it => {
      if (it.multi === "lights") LIGHTS.forEach(l => o.push(["lights:" + l.id, itemName(it) + " – " + (lang === "pt" ? l.pt : l.en)]));
      else o.push([it.id, itemName(it)]);
    });
    o.push(["other", t("faultOther")]);
    return o;
  }
  function faultToCheck(f) {
    const items = {};
    (f.faults || []).filter(x => x.w).forEach(x => {
      const note = x.note || "", ph = x.photos || [];
      if (x.w === "start_no") items.starts = { v: "no", why: "yes", note, photos: ph };
      else if (x.w === "start_run") items.starts = { v: "yes", run: "no", note, photos: ph };
      else if (x.w.startsWith("lights:")) { const a = items.lights = items.lights || { v: "bad", faults: [], more: "no", photos: [] }; a.faults.push({ id: x.w.slice(7), note }); a.photos = a.photos.concat(ph); }
      else if (x.w === "other") { const a = items.other_fault = items.other_fault || { v: "yes", faults: [], more: "no", photos: [] }; a.faults.push({ note }); a.photos = a.photos.concat(ph); }
      else { const it = ITEMS.find(i => i.id === x.w); if (it) items[it.id] = { v: it.kind === "yesno" ? "yes" : "bad", note, photos: ph }; }
    });
    return Object.assign({}, f, { type: "check", checkType: "fault", items, inspector2: "", remarks: f.remarks || "" });
  }
  const asCheck = f => f.type === "fault" ? faultToCheck(f) : f;

  function warningsOf(f) {
    const w = [];
    [["inspExp", "Inspection"], ["licExp", "Imposto"], ["insExp", "Insurance"]].forEach(([k, n]) => {
      const s = expiryState(f[k], f.date); if (s) w.push(n + (s === "expired" ? " EXPIRED " : " expires ") + f[k]);
    });
    const ex = f.items.extinguisher && f.items.extinguisher.expiry, s = expiryState(ex, f.date);
    if (s) w.push("Fire extinguisher" + (s === "expired" ? " EXPIRED " : " expires ") + ex);
    return w;
  }
  const b64 = dataUrl => dataUrl.split(",")[1];
  function buildPayload(rec) {
    const f = asCheck(rec.form), photos = [], isCheck = rec.type === "check" || rec.type === "fault";
    const base = { key: CFG.APP_KEY, id: rec.id, kind: isCheck ? "check" : rec.type, version: CFG.VERSION, edit: !!rec.edit };
    if (isCheck) {
      const defects = defectsOf(f), warnings = warningsOf(f);
      const row = {
        "Submission ID": rec.id, "Check type": f.checkType === "preservice" ? "Before service" : f.checkType === "postservice" ? "After service" : f.checkType === "other" ? "Other" : f.checkType === "fault" ? FAULT_REPORT : "Weekly",
        "Check type – other": f.checkType === "other" ? (f.otherWhat || "") : "",
        "Work done": f.checkType === "postservice" ? (f.workDone || "") : "",
        "Date": f.date, "Department": f.department, "Vehicle": f.vehicle, "Matrícula": (f.matricula || "").toUpperCase(),
        "Km": f.km ? Number(f.km) : "", "Next service due": f.nextService,
        "Inspection expires": f.inspExp, "Imposto expires": f.licExp, "Insurance expires": f.insExp,
        "Inspector": f.inspector1, "Second person (lights)": f.inspector2, "Regular driver": f.regularDriver,
        "Result": defects.length ? "PROBLEMS" : "ALL OK", "Problems": defects.length,
        "Warnings": warnings.join("; ")
      };
      const st = startOf(f), yn = v => v === "yes" ? "Yes" : v === "no" ? "No" : "";
      row["Vehicle starts"] = yn(st.v);
      row["Running well"] = st.v === "yes" ? yn(st.run) : "";
      row["Knows why it won't start"] = st.v === "no" ? yn(st.why) : "";
      ITEMS.forEach(it => {
        const a = f.items[it.id] || {};
        row[it.en] = a.v === "ok" ? "✓" : a.v === "bad" ? "X" : a.v === "yes" ? "Yes" : a.v === "no" ? "No" : "";
      });
      row["Faulty lights"] = ((f.items.lights || {}).v === "bad" ? ((f.items.lights || {}).faults || []) : []).filter(x => x.id)
        .map(x => (LIGHTS.find(l => l.id === x.id) || { en: x.id }).en).join(", ");
      row["Fire extinguisher expiry"] = (f.items.extinguisher || {}).expiry || "";
      row["Oil level (H/L)"] = (f.items.oil || {}).hl || "";
      row["Coolant level (H/L)"] = (f.items.coolant || {}).hl || "";
      row["Problem details"] = defects.map(d => d.it.en + ": " + d.note).join("\n");
      row["Remarks"] = f.remarks;
      row["Submitted on phone"] = rec.created; row["App language"] = rec.lang.toUpperCase();
      (st.photos || []).forEach((p, i) => photos.push({ ref: "starts", name: "Starting " + (i + 1), mime: "image/jpeg", data: b64(p) }));
      ITEMS.forEach(it => ((f.items[it.id] || {}).photos || []).forEach((p, i) => photos.push({ ref: it.id, name: it.en + " " + (i + 1), mime: "image/jpeg", data: b64(p) })));
      (f.remarkPhotos || []).forEach((p, i) => photos.push({ ref: "remarks", name: "Remarks " + (i + 1), mime: "image/jpeg", data: b64(p) }));
      return Object.assign(base, {
        sheet: "Checklists", row, photos,
        defects: defects.map(d => ({ ref: d.it.id, row: {
          "Submission ID": rec.id, "Date": f.date, "Vehicle": f.vehicle, "Matrícula": (f.matricula || "").toUpperCase(),
          "Km": f.km ? Number(f.km) : "", "Item": d.it.en, "Problem": d.note,
          "Reported by": [f.inspector1, f.inspector2].filter(Boolean).join(" / "), "Status": "Open", "Action taken": "", "Closed on": ""
        } }))
      });
    }
    // service record
    const row = {
      "Submission ID": rec.id, "Date": f.date, "Vehicle": f.vehicle, "Matrícula": (f.matricula || "").toUpperCase(),
      "Km": f.km ? Number(f.km) : "", "Type of work": f.jobType || "", "Type of work – other": f.jobType === "Other" ? (f.otherJob || "") : "",
      "Workshop / mechanic": f.workshop, "Entered by": f.enteredBy
    };
    const withParts = showParts(f.jobType), withTyres = f.jobType === "Tyres" || tyresAllowed(f.jobType);
    PARTS.forEach(p => { const a = (withParts && f.parts[p.id]) || {}; row[p.en] = a.v === "ok" ? "✓" : a.v === "bad" ? "X" : ""; row[p.en + " – qty & part no."] = a.pn || ""; });
    const ty = withTyres ? (f.tyres || {}) : {};
    if (TYRES.some(p => (ty[p.id] || {}).a) || ty.align || ty.balance) {
      TYRES.forEach(p => { const x = ty[p.id] || {}, act = TACTS.find(k => k.id === x.a); row["Tyre " + p.en] = act ? act.en : ""; row["Tyre " + p.en + " – size & brand"] = x.d || ""; });
      row["Wheel alignment"] = ty.align ? "✓" : ""; row["Wheel balancing"] = ty.balance ? "✓" : "";
    }
    row["Remarks"] = f.remarks; row["Submitted on phone"] = rec.created; row["App language"] = rec.lang.toUpperCase();
    (f.remarkPhotos || []).forEach((p, i) => photos.push({ ref: "remarks", name: "Service " + (i + 1), mime: "image/jpeg", data: b64(p) }));
    return Object.assign(base, { sheet: "Service Records", row, photos, defects: [] });
  }

  // ---------- photos ----------
  function compress(file) {
    return new Promise((res, rej) => {
      const url = URL.createObjectURL(file), img = new Image();
      img.onload = () => {
        const max = 1280, sc = Math.min(1, max / Math.max(img.width, img.height));
        const c = document.createElement("canvas"); c.width = Math.round(img.width * sc); c.height = Math.round(img.height * sc);
        c.getContext("2d").drawImage(img, 0, 0, c.width, c.height); URL.revokeObjectURL(url);
        res(c.toDataURL("image/jpeg", 0.7));
      };
      img.onerror = () => { URL.revokeObjectURL(url); rej(new Error("img")); };
      img.src = url;
    });
  }
  const photoStrip = (arr, key) =>
    `<div class="photos">${(arr || []).map((p, i) => `<div class="ph"><img src="${p}" alt=""><button type="button" data-delphoto="${key}" data-i="${i}">✕</button></div>`).join("")}
     <label class="addph">📷 ${t("addPhoto")}<input type="file" accept="image/*" capture="environment" data-photo="${key}"></label></div>`;

  // ---------- editing a sent check ----------
  const EDIT_HOURS = Number(CFG.EDIT_HOURS || 24);
  const canEdit = h => !!(h && h.form && Date.now() - new Date(h.firstSent || h.created || 0).getTime() < EDIT_HOURS * 3600e3);
  function stripPhotos(f) {
    const c = JSON.parse(JSON.stringify(f)); let n = (c.remarkPhotos || []).length; c.remarkPhotos = [];
    if (c.items) Object.values(c.items).forEach(a => { n += (a.photos || []).length; a.photos = []; });
    if (c.faults) c.faults.forEach(a => { n += (a.photos || []).length; a.photos = []; });
    return { form: c, photos: n };
  }
  async function startEdit(id) {
    const h = history.get(id); if (!canEdit(h)) return;
    const queued = await DB.get("queue", id); // not sent yet: its photos are still only on this phone, so edit the full copy
    form = JSON.parse(JSON.stringify(queued ? queued.form : h.form));
    form.editOf = id; form.prevPhotos = queued ? 0 : (h.photos || 0); delete form._auto;
    location.hash = "#/" + h.type;
  }
  const editBanner = () => form && form.editOf ? `<div class="editbar">✏️ ${t("editing")}${form.prevPhotos ? `<br><small>📷 ${t("photosKept", { n: form.prevPhotos })}</small>` : ""}</div>` : "";

  // ---------- routing ----------
  let form = null, lastDone = null;
  function route() {
    const h = location.hash.replace(/^#\/?/, "");
    $("#backBtn").classList.toggle("hidden", !h);
    $("#langBtn").textContent = lang === "pt" ? "EN" : "PT";
    $("#hdrTitle").textContent = t("appName");
    $("#hdrSub").textContent = MODE === "supervisor" ? "DM27 Fleet · LBH · " + t("supervisor") : "DM27 Fleet · LBH Vehicles";
    document.documentElement.lang = lang;
    updateNet();
    if (h === "check") return openForm("check");
    if (h === "fault") return openForm("fault");
    if (h === "service" && MODE === "supervisor") return openForm("service");
    if (h === "done" && lastDone) return renderDone();
    form = null; renderHome();
  }
  window.addEventListener("hashchange", route);
  $("#backBtn").onclick = () => { location.hash = "#/"; };
  $("#langBtn").onclick = () => { lang = lang === "pt" ? "en" : "pt"; ls.set("lang", lang); const y = scrollY; route(); scrollTo(0, y); };

  // ---------- home ----------
  function renderHome() {
    view.classList.add("is-home");
    const hist = history.list().slice(0, 8);
    view.innerHTML = `<div class="home">
      <div class="hhero${BASE ? " sup" : ""}">
        <div class="hh-top"><img class="dm" src="${BASE}icons/dm27fleet-panel.webp" alt="DM27 Fleet"><span class="chip"><img src="${BASE}icons/lbh-logo.png" alt="LBH Group"></span></div>
        <div class="hh-eye">${MODE === "supervisor" ? t("heroEyeSup") : t("heroEye")}</div>
        <h1>${MODE === "supervisor" ? t("heroTitleSup") : t("heroTitle")}</h1>
        <p>${MODE === "supervisor" ? t("heroSubSup") : t("heroSub")}</p>
      </div>
      <button class="bigbtn main" data-go="check"><span class="ico"><img src="${BASE}icons/vehicle.png" alt=""></span><span><b>${t("newCheck")}</b><small>${t("newCheckSub")}</small></span></button>
      <button class="bigbtn fault" data-go="fault"><span class="ico">⚠️</span><span><b>${t("reportFault")}</b><small>${t("reportFaultSub")}</small></span></button>
      ${MODE === "supervisor" ? `<button class="bigbtn" data-go="service"><span class="ico">🔧</span><span><b>${t("newService")}</b><small>${t("newServiceSub")}</small></span></button>` : ""}
      <div class="card pending" id="pendingBox"><div><div class="n">0</div><div class="lbl"></div></div><button class="btn sec">${t("sendNow")}</button></div>
      ${hist.length ? `<h2>${t("recent")}</h2><div class="card list">${hist.map(h => `
        <div class="row"><span><b>${esc(h.label)}</b><br><small>${esc(h.date)} · ${h.type === "service" ? "🔧" : h.type === "fault" ? "⚠️" : "🚐"}${h.defects ? ` · <span style="color:var(--bad)">${t("defectsFound", { n: h.defects })}</span>` : ""}</small></span>
        <span class="rowend"><span class="tag ${h.status === "sent" ? "ok" : "q"}">${h.status === "sent" ? t("sent") : t("notSent")}</span>${h.edits ? `<small class="edited">${t("edited")}</small>` : ""}
        ${canEdit(h) ? `<button class="editbtn" data-edit="${esc(h.id)}">✏️ ${t("edit")}</button>` : ""}</span></div>`).join("")}</div>` : ""}
      <div class="logo-foot">DM27 Fleet · dm27.com</div></div>`;
    $$("[data-go]").forEach(b => b.onclick = () => { location.hash = "#/" + b.dataset.go; });
    $("#pendingBox button").onclick = () => sync(true);
    $$("[data-edit]").forEach(b => b.onclick = () => startEdit(b.dataset.edit));
    refreshPending();
  }

  // ---------- forms ----------
  function blankCheck() {
    const p = prefs.get();
    return { type: "check", checkType: "weekly", department: p.depts[0] || "", inspector1: ls.get("me", ""), inspector2: "", regularDriver: "",
      date: today(), vehicle: "", matricula: "", km: "", nextService: "", inspExp: "", licExp: "", insExp: "",
      items: {}, remarks: "", remarkPhotos: [] };
  }
  function blankFault() {
    const p = prefs.get();
    return { type: "fault", date: today(), vehicle: "", matricula: "", km: "", department: p.depts[0] || "", inspector1: ls.get("me", ""), faults: [{}], more: "", items: {}, remarks: "", remarkPhotos: [] };
  }
  function blankService() {
    return { type: "service", jobType: "", date: today(), vehicle: "", matricula: "", km: "", workshop: "", enteredBy: ls.get("me", ""), parts: {}, tyres: {}, tyresOpen: false, remarks: "", remarkPhotos: [] };
  }
  async function openForm(type) {
    if (!form || form.type !== type) {
      const ed = await DB.get("drafts", "edit");
      const d = ed && ed.type === type ? ed : await DB.get("drafts", type);
      if (d) { form = d; setTimeout(() => { if (location.hash === "#/" + type) toast(t("resume")); }, 300); } else form = type === "check" ? blankCheck() : type === "fault" ? blankFault() : blankService();
    }
    type === "check" ? renderCheck() : type === "fault" ? renderFault() : renderService();
  }
  let saveT;
  const draftKey = f => f.editOf ? "edit" : f.type;
  const saveDraft = () => { clearTimeout(saveT); saveT = setTimeout(() => form && DB.put("drafts", form, draftKey(form)), 500); };

  const field = (k, label, type = "text", extra = "") =>
    `<label class="f"><span>${label}</span><input name="${k}" type="${type}" value="${esc(form[k])}" ${extra}><div class="exp-warn" data-warn="${k}"></div></label>`;

  function vehicleDatalists() {
    const p = prefs.get();
    return `<datalist id="dl-names">${p.names.map(n => `<option value="${esc(n)}">`).join("")}</datalist>
      <datalist id="dl-depts">${p.depts.map(n => `<option value="${esc(n)}">`).join("")}</datalist>
      <datalist id="dl-mat">${Object.keys(p.vehicles).map(m => `<option value="${esc(m)}">${esc(p.vehicles[m].vehicle || "")}</option>`).join("")}</datalist>
      <datalist id="dl-veh">${[...new Set(Object.values(p.vehicles).map(v => v.vehicle).filter(Boolean))].map(n => `<option value="${esc(n)}">`).join("")}</datalist>`;
  }

  function renderCheck() {
    view.classList.remove("is-home");
    const f = form;
    view.innerHTML = `
      ${vehicleDatalists()}
      <div id="errBox"></div>
      ${editBanner()}
      <h2>${t("checkType")}</h2>
      <div class="seg${MODE === "supervisor" ? " wrap" : ""}" data-seg="checkType">
        <button type="button" data-val="weekly" class="${f.checkType === "weekly" ? "on" : ""}">${t("weekly")}</button>
        <button type="button" data-val="preservice" class="${f.checkType === "preservice" ? "on" : ""}">${t("preService")}</button>
        ${MODE === "supervisor" ? `<button type="button" data-val="postservice" class="${f.checkType === "postservice" ? "on" : ""}">${t("postService")}</button>` : ""}
        <button type="button" data-val="other" class="${f.checkType === "other" ? "on" : ""}">${t("otherCheck")}</button>
      </div>
      <div class="card ${f.checkType === "other" ? "" : "hidden"}" id="otherWhatBox" style="margin-top:12px">
        <label for="otherWhat"><b>${t("otherWhat")} *</b></label>
        <input name="otherWhat" id="otherWhat" placeholder="${esc(t("otherWhatPh"))}" value="${esc(f.otherWhat || "")}">
      </div>
      <div class="card ${f.checkType === "postservice" ? "" : "hidden"}" id="workDoneBox" style="margin-top:12px">
        <label for="workDone"><b>${t("workDone")} *</b></label>
        <textarea name="workDone" id="workDone" rows="4" placeholder="${t("workDonePh")}">${esc(f.workDone || "")}</textarea>
      </div>
      <h2>${t("details")}</h2>
      <div class="card">
        ${regPicker()}
        <div class="two">${field("km", t("km"), "number", 'inputmode="numeric" min="0"')}${field("vehicle", t("vehicle"), "text", 'list="dl-veh" autocomplete="off"')}</div>
        <div class="two">${field("date", t("date"), "date")}${field("department", t("department"), "text", 'list="dl-depts" autocomplete="off"')}</div>
        ${field("inspector1", t("inspector1"), "text", 'list="dl-names" autocapitalize="characters" autocomplete="off"')}
        ${field("inspector2", t("inspector2"), "text", 'list="dl-names" autocapitalize="characters" autocomplete="off"')}
        <div class="help" style="margin:-8px 0 12px">💡 ${t("inspector2Help")}</div>
        ${field("regularDriver", t("regularDriver"), "text", 'list="dl-names" autocapitalize="characters" autocomplete="off"')}
        <div class="two">${field("inspExp", t("inspExp"), "date")}${field("licExp", t("licExp"), "date")}</div>
        <div class="two">${field("insExp", t("insExp"), "date")}${field("nextService", t("nextService"), "text")}</div>
      </div>
      <div class="progress"><div class="bar"><i id="pbar"></i></div><small id="ptext"></small></div>
      <h2 style="margin-top:6px">${t("checklist")}</h2>
      ${startHtml()}
      <div class="nostart-note ${noStart(f) ? "" : "hidden"}" id="noStartNote">ℹ️ ${t("noStartNote")}</div>
      ${ITEMS.map((it, i) => itemHtml(it, i + 1)).join("")}
      <h2>${t("remarks")}</h2>
      <div class="help" style="margin:-4px 0 10px">💡 ${t("remarksNotFault")}</div>
      <div class="card"><textarea name="remarks" rows="4" placeholder="${t("remarksPh")}">${esc(f.remarks)}</textarea>${photoStrip(f.remarkPhotos, "remarks")}</div>
      <div class="stop">⛔ ${t("stopWork")}</div>
      <div style="text-align:center"><button class="linkbtn" id="clearBtn">${form.editOf ? t("cancelEdit") : t("clear")}</button></div>
      <div class="footer"><button class="btn" id="submitBtn">${form.editOf ? t("saveChanges") : t("submit")}</button></div>`;
    bindCommon();
    $$("[data-item]").forEach(el => bindItem(el));
    bindStart();
    $("#submitBtn").onclick = submitCheck;
    updateProgress(); ["inspExp", "licExp", "insExp"].forEach(showExpiry);
  }

  function ynButtons(key, val) {
    return `<div class="choice"><button type="button" class="good ${val === "yes" ? "on" : ""}" data-${key}="yes">${t("yes")}</button><button type="button" class="bad ${val === "no" ? "on" : ""}" data-${key}="no">${t("no")}</button></div>`;
  }
  function startHtml() {
    const s = startOf(form), bad = s.v === "no" || (s.v === "yes" && s.run === "no"), done = s.v === "no" ? !!s.why : s.v === "yes" ? !!s.run : false;
    const noteOn = s.v === "no" || (s.v === "yes" && s.run === "no");
    const ph = s.v === "no" ? (s.why === "yes" ? t("describeWhy") : t("describeWhyUnknown")) : t("describeRun");
    return `<div class="item start ${done ? (bad ? "isbad" : "isok") : ""}" id="it-starts">
      <div class="head"><span class="num">1</span><span class="name">${t("startQ")}</span></div>
      ${ynButtons("st", s.v)}
      <div class="sub ${s.v === "yes" ? "" : "hidden"}" id="stRun"><div class="subq">${t("runQ")}</div>${ynButtons("run", s.run)}</div>
      <div class="sub ${s.v === "no" ? "" : "hidden"}" id="stWhy"><div class="subq">${t("whyQ")}</div>${ynButtons("why", s.why)}</div>
      <div class="sub badbox ${noteOn ? "" : "hidden"}" id="stNote">
        <textarea rows="2" data-stnote placeholder="${esc(ph)}">${esc(s.note || "")}</textarea>
        ${photoStrip(s.photos, "starts")}
      </div>
    </div>`;
  }
  function bindStart() {
    const el = $("#it-starts"); if (!el) return;
    const s = () => (form.items.starts = form.items.starts || {});
    const redraw = () => {
      const keepNote = s().note, keepPh = s().photos;
      el.outerHTML = startHtml(); bindStart();
      $("#noStartNote").classList.toggle("hidden", !noStart(form));
      void keepNote; void keepPh; updateProgress(); saveDraft();
    };
    $$("[data-st]", el).forEach(b => b.onclick = () => { s().v = b.dataset.st; el.classList.remove("err"); redraw(); });
    $$("[data-run]", el).forEach(b => b.onclick = () => { s().run = b.dataset.run; redraw(); if (b.dataset.run === "no") setTimeout(() => $("[data-stnote]").focus(), 50); });
    $$("[data-why]", el).forEach(b => b.onclick = () => { s().why = b.dataset.why; redraw(); if (b.dataset.why === "yes") setTimeout(() => $("[data-stnote]").focus(), 50); });
    $("[data-stnote]", el).oninput = e => { s().note = e.target.value; e.target.classList.remove("err"); saveDraft(); };
  }
  function itemHtml(it, i) {
    const a = form.items[it.id] || {}, L = it.kind === "yesno";
    const cls = a.v ? (isBad(a.v) ? "isbad" : "isok") : "";
    const goodVal = L ? "no" : "ok", badVal = L ? "yes" : "bad";
    const goodTxt = L ? t("no") : "✓ " + t("ok"), badTxt = L ? t("yes") : "✕ " + t("notOk");
    const noteLabel = it.id === "noises" ? t("describeNoise") : it.id === "body_damage" ? t("describeDamage") : t("describe");
    return `<div class="item ${cls}" data-item="${it.id}" id="it-${it.id}">
      <div class="head"><span class="num">${i + 1}</span><span class="name">${esc(itemName(it))}${it.lights ? `<span class="lightsTag">👥 2</span>` : ""}</span>
        <button type="button" class="info" aria-label="${t("whatToLook")}">ⓘ</button></div>
      <div class="guide hidden"><b>${t("whatToLook")}:</b> ${esc(lang === "pt" ? it.gpt : it.gen)}</div>
      ${it.multi === "lights" ? `<div class="lightlist"><b>${t("lightsCheck")}</b> ${LIGHTS.filter(l => !l.other).map(l => `<span>${esc(lang === "pt" ? l.pt : l.en)}</span>`).join("")}</div>` : ""}
      <div class="choice">
        ${L ? `<button type="button" class="bad ${a.v === badVal ? "on" : ""}" data-v="${badVal}">${badTxt}</button><button type="button" class="good ${a.v === goodVal ? "on" : ""}" data-v="${goodVal}">${goodTxt}</button>`
            : `<button type="button" class="good ${a.v === goodVal ? "on" : ""}" data-v="${goodVal}">${goodTxt}</button><button type="button" class="bad ${a.v === badVal ? "on" : ""}" data-v="${badVal}">${badTxt}</button>`}
      </div>
      ${it.extra === "hl" ? `<div class="hl">${t("level")}: <button type="button" data-hl="H" class="${a.hl === "H" ? "on" : ""}">H</button><button type="button" data-hl="L" class="${a.hl === "L" ? "on" : ""}">L</button></div>` : ""}
      ${it.extra === "expiry" ? `<label class="f sub" style="margin-bottom:0"><span>${t("expiry")}</span><input type="date" data-expiry value="${esc(a.expiry || "")}"><div class="exp-warn" data-warn="ext"></div></label>` : ""}
      <div class="sub badbox ${isBad(a.v) ? "" : "hidden"}">
        ${it.multi === "lights" ? `<div class="lfaults">${lightFaultsHtml(a)}</div>` : it.multi === "other" ? `<div class="ofaults">${otherFaultsHtml(a)}</div>` : `<textarea rows="2" data-note placeholder="${esc(noteLabel)}">${esc(a.note || "")}</textarea>`}
        ${photoStrip(a.photos, it.id)}
      </div>
    </div>`;
  }

  // ---------- lights: pick each faulty light from a list, say what is wrong, then "another one?" ----------
  function lightFaultsHtml(a) {
    const fl = a.faults && a.faults.length ? a.faults : [{}];
    return fl.map((x, k) => {
      const taken = fl.filter((y, j) => j !== k && y.id).map(y => y.id), L = LIGHTS.find(l => l.id === x.id);
      return `<div class="lfault" data-k="${k}">
        <div class="subq">${t("whichLight")}${k ? ` <button type="button" class="linkbtn lrm" data-lrm="${k}">✕ ${t("removeLight")}</button>` : ""}</div>
        <select data-lsel="${k}"><option value="">${t("chooseLight")}</option>${LIGHTS.filter(l => !taken.includes(l.id)).map(l => `<option value="${l.id}"${l.id === x.id ? " selected" : ""}>${esc(lang === "pt" ? l.pt : l.en)}</option>`).join("")}</select>
        ${x.id ? `<textarea rows="2" data-lnote="${k}" placeholder="${esc(L && L.other ? t("otherLightNote") : t("lightNote"))}">${esc(x.note || "")}</textarea>` : ""}
      </div>`;
    }).join("") + (fl[fl.length - 1].id && fl.length < LIGHTS.length ? `<div class="lmore"><div class="subq">${t("anotherLight")}</div>${ynButtons("lmore", a.more)}</div>` : "");
  }
  function bindLights(el) {
    const a = () => (form.items.lights = form.items.lights || {});
    const box = $(".lfaults", el); if (!box) return;
    const redraw = focusK => { box.innerHTML = lightFaultsHtml(a()); bindLights(el); if (focusK !== undefined) { const n = $(`[data-lnote="${focusK}"]`, el); n && n.focus(); } saveDraft(); };
    if (!a().faults || !a().faults.length) a().faults = [{}];
    $$("[data-lsel]", box).forEach(s => s.onchange = () => { const k = +s.dataset.lsel; a().faults[k].id = s.value; s.classList.remove("err"); redraw(s.value ? k : undefined); });
    $$("[data-lnote]", box).forEach(n => n.oninput = () => { a().faults[+n.dataset.lnote].note = n.value; n.classList.remove("err"); saveDraft(); });
    $$("[data-lrm]", box).forEach(b => b.onclick = () => { a().faults.splice(+b.dataset.lrm, 1); a().more = ""; redraw(); });
    $$("[data-lmore]", box).forEach(b => b.onclick = () => {
      a().more = b.dataset.lmore;
      if (b.dataset.lmore === "yes") { a().faults.push({}); a().more = ""; }
      redraw(); if (b.dataset.lmore === "yes") { const s = $$("[data-lsel]", box).pop(); s && s.focus(); }
    });
  }

  // ---------- "Any other fault?": one or more faults not on the list, each flagged like the other items ----------
  function otherFaultsHtml(a) {
    const fl = a.faults && a.faults.length ? a.faults : [{}];
    return fl.map((x, k) => `<div class="lfault" data-k="${k}">
        <div class="subq">${t("faultOther")}${fl.length > 1 ? " " + (k + 1) : ""}${k ? ` <button type="button" class="linkbtn lrm" data-orm="${k}">✕ ${t("removeLight")}</button>` : ""}</div>
        <textarea rows="2" data-onote="${k}" placeholder="${esc(t("faultNote"))}">${esc(x.note || "")}</textarea></div>`).join("") +
      `<div class="lmore"><div class="subq">${t("anotherFault")}</div>${ynButtons("omore", a.more)}</div>`;
  }
  function bindOther(el) {
    const a = () => (form.items.other_fault = form.items.other_fault || {});
    const box = $(".ofaults", el); if (!box) return;
    if (!a().faults || !a().faults.length) a().faults = [{}];
    const redraw = () => { box.innerHTML = otherFaultsHtml(a()); bindOther(el); saveDraft(); };
    $$("[data-onote]", box).forEach(n => n.oninput = () => { a().faults[+n.dataset.onote].note = n.value; n.classList.remove("err"); saveDraft(); });
    $$("[data-orm]", box).forEach(b => b.onclick = () => { a().faults.splice(+b.dataset.orm, 1); a().more = ""; redraw(); });
    $$("[data-omore]", box).forEach(b => b.onclick = () => {
      if (b.dataset.omore === "yes") { a().faults.push({}); a().more = ""; redraw(); const n = $$("[data-onote]", box).pop(); n && n.focus(); }
      else { a().more = "no"; redraw(); }
    });
  }

  function bindItem(el) {
    const id = el.dataset.item, it = ITEMS.find(x => x.id === id);
    const a = () => (form.items[id] = form.items[id] || {});
    $(".info", el).onclick = () => $(".guide", el).classList.toggle("hidden");
    $$("[data-v]", el).forEach(b => b.onclick = () => {
      a().v = b.dataset.v;
      $$("[data-v]", el).forEach(x => x.classList.toggle("on", x === b));
      el.classList.toggle("isbad", isBad(a().v)); el.classList.toggle("isok", !isBad(a().v)); el.classList.remove("err");
      $(".badbox", el).classList.toggle("hidden", !isBad(a().v));
      if (isBad(a().v) && $("[data-note], [data-onote]", el)) setTimeout(() => $("[data-note], [data-onote]", el).focus(), 50);
      updateProgress(); saveDraft();
    });
    $$("[data-hl]", el).forEach(b => b.onclick = () => { a().hl = b.dataset.hl; $$("[data-hl]", el).forEach(x => x.classList.toggle("on", x === b)); saveDraft(); });
    const ex = $("[data-expiry]", el);
    if (ex) { ex.onchange = ex.oninput = () => { a().expiry = ex.value; showExpiry("ext"); saveDraft(); }; showExpiry("ext"); }
    const nt = $("[data-note]", el); if (nt) nt.oninput = e => { a().note = e.target.value; e.target.classList.remove("err"); saveDraft(); };
    if (it && it.multi === "lights") bindLights(el);
    if (it && it.multi === "other") bindOther(el);
  }

  function showExpiry(k) {
    const el = $(`[data-warn="${k}"]`); if (!el) return;
    const v = k === "ext" ? (form.items.extinguisher || {}).expiry : form[k];
    const s = expiryState(v, form.date);
    el.className = "exp-warn " + (s === "expired" ? "bad" : s === "soon" ? "soon" : "");
    el.textContent = s === "expired" ? "⚠ " + t("expired") : s === "soon" ? "⚠ " + t("expiresSoon") : "";
  }

  function updateProgress() {
    const n = ITEMS.filter(it => form.items[it.id] && form.items[it.id].v).length + (startOf(form).v ? 1 : 0), tot = ITEMS.length + 1;
    $("#pbar").style.width = (100 * n / tot) + "%";
    $("#ptext").textContent = t("progress", { n, t: tot });
  }

  // ---------- fleet drop-down: the live Fleet tab of the sheet (kept on the phone), fleet.js only as a first-day fallback ----------
  let FLEET = (() => { const l = ls.get("fleetLive", null); return l && l.length ? l : (window.FLEET || []); })();
  async function refreshFleetList() {
    if (!configured() || !navigator.onLine) return;
    try {
      const r = await fetch(CFG.ENDPOINT + "?action=vehicles&key=" + encodeURIComponent(CFG.APP_KEY), { cache: "no-store" });
      const j = await r.json();
      if (j && j.ok && Array.isArray(j.vehicles) && j.vehicles.length) {
        const changed = JSON.stringify(j.vehicles) !== JSON.stringify(FLEET);
        FLEET = j.vehicles; ls.set("fleetLive", FLEET);
        if (changed && $("#regSel")) { const y = scrollY; route(); scrollTo(0, y); }   // a form with the vehicle list is open: show the new list
      }
    } catch (e) { /* offline or slow – keep the list we have */ }
  }
  const normReg = s => String(s || "").toUpperCase().replace(/[^A-Z0-9]/g, ""); // ignores spaces, hyphens and dots
  const fleetFind = m => m ? FLEET.find(v => normReg(v.reg) === normReg(m)) : null;
  const fmtKm = n => Number(n).toLocaleString(lang === "pt" ? "pt-PT" : "en-GB");
  function regPicker() {
    const v = fleetFind(form.matricula), other = !!(form.regOther || (form.matricula && !v));
    const sites = [...new Set(FLEET.map(x => x.site))];
    return `<label class="f"><span>${t("matricula")}</span>
      <select id="regSel">
        <option value="">${t("selectVehicle")}</option>
        ${sites.map(st => `<optgroup label="${esc(st)}">${FLEET.filter(x => x.site === st).map(x =>
          `<option value="${esc(x.reg)}" ${!other && v && v.reg === x.reg ? "selected" : ""}>${esc(x.reg)} – ${esc(x.make)}</option>`).join("")}</optgroup>`).join("")}
        <option value="__other" ${other ? "selected" : ""}>✏️ ${t("otherVehicle")}</option>
      </select>
      <input name="matricula" class="${other ? "" : "hidden"}" style="margin-top:8px" placeholder="${t("enterReg")}" value="${esc(other ? form.matricula : "")}" list="dl-mat" autocapitalize="characters" autocomplete="off">
      <div class="help" id="fleetInfo"></div></label>`;
  }
  function bindReg() {
    const sel = $("#regSel"), inp = $('[name="matricula"]'); if (!sel) return;
    sel.onchange = () => {
      sel.classList.remove("err");
      if (sel.value === "__other") {
        form.regOther = true; form.matricula = ""; inp.value = ""; inp.classList.remove("hidden");
        if (form._auto) Object.keys(form._auto).forEach(k => { if (k in form && form[k] === form._auto[k]) { form[k] = ""; const i = $(`[name="${k}"]`); if (i) i.value = ""; } });
        form._auto = null; inp.focus();
      } else {
        form.regOther = false; inp.classList.add("hidden");
        form.matricula = sel.value; applyFleet(fleetFind(sel.value));
      }
      fleetInfo(); kmWarn(); saveDraft();
    };
    fleetInfo(); kmWarn();
  }
  function applyFleet(v) {
    if (!v) return;
    const auto = { vehicle: v.make, department: v.site, nextService: v.next ? fmtKm(v.next) + " km" : "" };
    Object.keys(auto).forEach(k => {
      if (!(k in form)) return;
      if (k !== "department" || !form[k] || (form._auto && form[k] === form._auto[k])) { form[k] = auto[k]; const i = $(`[name="${k}"]`); if (i) { i.value = auto[k]; i.classList.remove("err"); } }
    });
    form._auto = auto;
    fillFromVehicle(v.reg); // expiry dates remembered on this phone from earlier checks
  }
  function fleetInfo() {
    const el = $("#fleetInfo"); if (!el) return;
    const v = !form.regOther && fleetFind(form.matricula);
    el.textContent = v ? [v.site, v.interval ? t("serviceEvery") + " " + fmtKm(v.interval) + " km" : "", v.next ? t("nextAt") + " " + fmtKm(v.next) + " km" : ""].filter(Boolean).join(" · ") : "";
  }
  function kmWarn() {
    const el = $('[data-warn="km"]'); if (!el || form.type !== "check") return;
    const v = fleetFind(form.matricula), km = Number(form.km);
    el.className = "exp-warn"; el.textContent = "";
    if (!v || !v.next || !km) return;
    if (km >= v.next) { el.className = "exp-warn bad"; el.textContent = "⚠ " + t("svcOverdue", { km: fmtKm(v.next) }); }
    else if (v.next - km <= 500) { el.className = "exp-warn soon"; el.textContent = "⚠ " + t("svcSoon", { n: fmtKm(v.next - km) }); }
  }

  // fields, photos, segments – shared by both forms
  function bindCommon() {
    $$("input[name], textarea[name]").forEach(inp => {
      inp.oninput = inp.onchange = () => {
        form[inp.name] = inp.value; inp.classList.remove("err");
        if (inp.name === "matricula") { fillFromVehicle(inp.value); fleetInfo(); kmWarn(); }
        if (inp.name === "km") kmWarn();
        if (["inspExp", "licExp", "insExp"].includes(inp.name)) showExpiry(inp.name);
        if (inp.name === "date") { ["inspExp", "licExp", "insExp", "ext"].forEach(showExpiry); }
        saveDraft();
      };
    });
    $$("[data-seg]").forEach(seg => $$("button", seg).forEach(b => b.onclick = () => {
      form[seg.dataset.seg] = b.dataset.val; seg.classList.remove("err"); $$("button", seg).forEach(x => x.classList.toggle("on", x === b));
      if (seg.dataset.seg === "checkType" && $("#workDoneBox")) $("#workDoneBox").classList.toggle("hidden", b.dataset.val !== "postservice");
      if (seg.dataset.seg === "checkType" && $("#otherWhatBox")) $("#otherWhatBox").classList.toggle("hidden", b.dataset.val !== "other");
      saveDraft();
    }));
    bindReg();
    const cb = $("#clearBtn");
    if (cb) cb.onclick = async () => {
      if (form.editOf) { if (!confirm(t("cancelEditQ"))) return; await DB.del("drafts", "edit"); form = null; location.hash = "#/"; return; }
      if (!confirm(t("discard"))) return; await DB.del("drafts", form.type); form = null; openForm(location.hash.includes("service") ? "service" : location.hash.includes("fault") ? "fault" : "check"); scrollTo(0, 0);
    };
  }
  function fillFromVehicle(m) {
    const v = prefs.get().vehicles[(m || "").trim().toUpperCase()]; if (!v) return;
    ["vehicle", "inspExp", "licExp", "insExp", "nextService", "department"].forEach(k => {
      if (k in form && !form[k] && v[k]) { form[k] = v[k]; const i = $(`[name="${k}"]`); if (i) i.value = v[k]; }
    });
    ["inspExp", "licExp", "insExp"].forEach(showExpiry);
  }
  const photoArr = key => {
    if (key === "remarks") return form.remarkPhotos = form.remarkPhotos || [];
    if (key.startsWith("flt:")) { const x = form.faults[+key.slice(4)]; return x.photos = x.photos || []; }
    const a = form.items[key] = form.items[key] || {}; return a.photos = a.photos || [];
  };
  async function onPhoto(e) {
    const inp = e.target; if (!inp.dataset || !inp.dataset.photo) return;
    const files = Array.from(inp.files || []); if (!files.length) return;
    const key = inp.dataset.photo;
    for (const file of files) { try { photoArr(key).push(await compress(file)); } catch (er) { toast(t("photoFail")); } }
    rerenderPhotos(key, inp.closest(".photos")); saveDraft();
  }
  function onDelPhoto(e) {
    const b = e.target.closest("[data-delphoto]"); if (!b) return;
    const key = b.dataset.delphoto; photoArr(key).splice(+b.dataset.i, 1);
    rerenderPhotos(key, b.closest(".photos")); saveDraft();
  }
  function rerenderPhotos(key, strip) {
    const tmp = document.createElement("div"); tmp.innerHTML = photoStrip(photoArr(key), key);
    strip.replaceWith(tmp.firstElementChild);
  }

  // ---------- validation + submit ----------
  function showErrors(list, firstEl) {
    $("#errBox").innerHTML = `<div class="errors"><b>${t("missing")}</b><ul>${list.map(x => `<li>${esc(x)}</li>`).join("")}</ul></div>`;
    (firstEl || $("#errBox")).scrollIntoView({ behavior: "smooth", block: "center" });
  }
  function req(names, errs, labels) {
    let first = null;
    names.forEach(n => { if (!String(form[n] || "").trim()) { const i = n === "matricula" && !form.regOther && $("#regSel") ? $("#regSel") : $(`[name="${n}"]`); i && i.classList.add("err"); first = first || i; errs.push(labels[n]); } });
    return first;
  }
  async function submitCheck() {
    const f = form, errs = [];
    let first = req(["matricula", "km", "vehicle", "date", "inspector1"].concat(noStart(f) ? [] : ["inspector2"]), errs,
      { matricula: t("matricula"), km: t("km"), vehicle: t("vehicle"), date: t("date"), inspector1: t("inspector1"), inspector2: t("inspector2") });
    const st = startOf(f), stEl = $("#it-starts");
    if (!st.v || (st.v === "yes" && !st.run) || (st.v === "no" && !st.why)) { stEl.classList.add("err"); first = first || stEl; errs.push(t("mStart")); }
    else if ((st.v === "yes" && st.run === "no") || (st.v === "no" && st.why === "yes")) {
      if (!String(st.note || "").trim()) { const n = $("[data-stnote]"); n.classList.add("err"); first = first || n; errs.push(t("mStartNote")); }
    }
    // A vehicle that will not start can't be driven, so the other items become optional
    const unanswered = noStart(f) ? [] : ITEMS.filter(it => !(f.items[it.id] && f.items[it.id].v));
    unanswered.forEach(it => { const el = $("#it-" + it.id); el.classList.add("err"); first = first || el; });
    if (unanswered.length) errs.push(t("mItems", { n: unanswered.length }) + " (" + unanswered.map(it => ITEMS.indexOf(it) + 2).join(", ") + ")");
    ITEMS.forEach(it => {
      const a = f.items[it.id];
      if (a && isBad(a.v) && it.multi === "lights") {
        const fl = a.faults || [], el = $("#it-" + it.id);
        fl.forEach((x, k) => {
          if (!x.id) { const s = $(`[data-lsel="${k}"]`, el); s && s.classList.add("err"); first = first || s || el; errs.push(t("mLightPick")); }
          else if (!String(x.note || "").trim()) { const n = $(`[data-lnote="${k}"]`, el); n && n.classList.add("err"); first = first || n || el; errs.push(t("mLightNote", { item: (LIGHTS.find(l => l.id === x.id) || {})[lang === "pt" ? "pt" : "en"] || x.id })); }
        });
        if (!fl.length) { first = first || el; errs.push(t("mLightPick")); }
        else if (fl[fl.length - 1].id && a.more !== "no" && fl.length < LIGHTS.length) { const m = $(".lmore", el); m && m.classList.add("err"); first = first || m || el; errs.push(t("mLightMore")); }
      } else if (a && isBad(a.v) && it.multi === "other") {
        const fl = a.faults || [], el = $("#it-" + it.id);
        fl.forEach((x, k) => { if (!String(x.note || "").trim()) { const n = $(`[data-onote="${k}"]`, el); n && n.classList.add("err"); first = first || n || el; errs.push(t("mComment", { item: itemName(it) })); } });
        if (a.more !== "no") { const m = $(".ofaults .lmore", el); m && m.classList.add("err"); first = first || m || el; errs.push(t("mFaultMore")); }
      } else if (a && isBad(a.v) && !String(a.note || "").trim()) { const n = $("#it-" + it.id + " [data-note]"); n.classList.add("err"); first = first || n; errs.push(t("mComment", { item: itemName(it) })); }
      if (a && a.v === "ok" && it.extra === "expiry" && !a.expiry) { const n = $("#it-" + it.id + " [data-expiry]"); n.classList.add("err"); first = first || n; errs.push(itemName(it) + " – " + t("expiry")); }
      if (a && a.v === "ok" && it.extra === "hl" && !a.hl) { const n = $("#it-" + it.id); n.classList.add("err"); first = first || n; errs.push(itemName(it) + " – " + t("level") + " H / L"); }
    });
    if (f.checkType === "postservice" && !String(f.workDone || "").trim()) { const n = $("#workDone"); n.classList.add("err"); first = n; errs.unshift(t("mWorkDone")); }
    if (f.checkType === "other" && !String(f.otherWhat || "").trim()) { const n = $("#otherWhat"); n.classList.add("err"); first = n; errs.unshift(t("mOtherCheck")); }
    if (errs.length) return showErrors(errs, first);
    await finish();
  }
  async function finish() {
    const f = form, editOf = f.editOf, prev = editOf ? history.get(editOf) : null;
    const rec = { id: editOf || uid(), type: f.type, created: new Date().toISOString(), lang, form: f, edit: !!editOf };
    $("#submitBtn").disabled = true;
    await DB.put("queue", rec);
    await DB.del("drafts", draftKey(f));
    if (f.type === "check") prefs.learn(f);
    if (f.inspector1 || f.enteredBy) ls.set("me", f.inspector1 || f.enteredBy);
    const defects = f.type === "check" || f.type === "fault" ? defectsOf(asCheck(f)).length : 0;
    const sp = stripPhotos(f); delete sp.form.editOf; delete sp.form.prevPhotos;
    history.add({ id: rec.id, type: f.type, label: [f.vehicle, (f.matricula || "").toUpperCase()].filter(Boolean).join(" · "), date: f.date, defects, status: "queued",
      firstSent: prev ? (prev.firstSent || prev.created) : rec.created, created: rec.created, edits: prev ? (prev.edits || 0) + 1 : 0,
      form: sp.form, photos: (prev && prev.status === "sent" ? prev.photos || 0 : 0) + sp.photos });
    lastDone = { rec, status: "queued" }; form = null;
    location.hash = "#/done";
    if (navigator.onLine) { const ok = await sync(); if (lastDone && lastDone.rec.id === rec.id && ok && !(await DB.get("queue", rec.id))) { lastDone.status = "sent"; if (location.hash === "#/done") renderDone(); } }
  }

  // what each type of work shows: Service = service items only; Tyres = tyres only; Bodywork = description only
  const showParts = jt => !!jt && ["Service", "Repair", "Service + Repair", "Other"].includes(jt);
  const tyresAllowed = jt => ["Repair", "Service + Repair", "Other"].includes(jt);

  // ---------- tyres (on the service / repair record) ----------
  function tyreCard(f) {
    f.tyres = f.tyres || {};
    if (f.jobType !== "Tyres" && !tyresAllowed(f.jobType)) return "";
    const show = f.jobType === "Tyres" || f.tyresOpen || TYRES.some(p => (f.tyres[p.id] || {}).a);
    if (!show) return `<div style="margin:-2px 0 14px"><button type="button" class="linkbtn" id="addTyres">${t("addTyres")}</button></div>`;
    const L = o => lang === "pt" ? o.pt : o.en;
    return `<h2>${t("tyres")}</h2>
      <div class="card" id="tyreCard"><div class="help" style="margin-bottom:6px">${t("tyresIntro")}</div>
      ${TYRES.map(p => { const x = f.tyres[p.id] || {}; return `<div class="tyre" data-tyre="${p.id}">
          <b>${esc(L(p))}</b>
          <div class="seg wrap">${TACTS.map(k => `<button type="button" data-a="${k.id}" class="${x.a === k.id ? "on" : ""}">${esc(L(k))}</button>`).join("")}</div>
          <input class="pn${x.a ? "" : " hidden"}" placeholder="${esc(t("tyreDetails"))}" value="${esc(x.d || "")}"></div>`; }).join("")}
      <div class="tyre-x">
        <label><input type="checkbox" data-tx="align" ${f.tyres.align ? "checked" : ""}> ${t("alignment")}</label>
        <label><input type="checkbox" data-tx="balance" ${f.tyres.balance ? "checked" : ""}> ${t("balancing")}</label>
      </div></div>`;
  }
  function bindTyres() {
    const f = form; f.tyres = f.tyres || {};
    const add = $("#addTyres");
    if (add) add.onclick = () => { f.tyresOpen = true; $("#tyreWrap").innerHTML = tyreCard(f); bindTyres(); saveDraft(); };
    $$("[data-tyre]").forEach(row => {
      const id = row.dataset.tyre, x = () => (f.tyres[id] = f.tyres[id] || {});
      $$("[data-a]", row).forEach(b => b.onclick = () => {
        x().a = x().a === b.dataset.a ? "" : b.dataset.a;
        $$("[data-a]", row).forEach(o => o.classList.toggle("on", o.dataset.a === x().a));
        $(".pn", row).classList.toggle("hidden", !x().a);
        const c = $("#tyreCard"); if (c) c.classList.remove("err");
        saveDraft();
      });
      $(".pn", row).oninput = e => { x().d = e.target.value; saveDraft(); };
    });
    $$("[data-tx]").forEach(cb => cb.onchange = () => { f.tyres[cb.dataset.tx] = cb.checked; const c = $("#tyreCard"); if (c) c.classList.remove("err"); saveDraft(); });
  }

  // ---------- service record ----------
  // ---------- quick fault report form ----------
  function faultEntriesHtml(f) {
    const opts = faultOptions(), fl = f.faults && f.faults.length ? f.faults : (f.faults = [{}]);
    return fl.map((x, k) => {
      const taken = fl.filter((y, j) => j !== k && y.w && y.w !== "other").map(y => y.w)
        .concat(fl.some((y, j) => j !== k && y.w === "start_no") ? ["start_run"] : [], fl.some((y, j) => j !== k && y.w === "start_run") ? ["start_no"] : []);
      return `<div class="card fentry" data-k="${k}">
        <div class="subq"><b>${t("faultWhat")}${fl.length > 1 ? " (" + (k + 1) + ")" : ""}</b>${k ? ` <button type="button" class="linkbtn lrm" data-frm="${k}">✕ ${t("removeLight")}</button>` : ""}</div>
        <select data-fsel="${k}"><option value="">${t("faultChoose")}</option>${opts.filter(o => !taken.includes(o[0])).map(o => `<option value="${o[0]}"${o[0] === x.w ? " selected" : ""}>${esc(o[1])}</option>`).join("")}</select>
        ${x.w ? `<textarea rows="3" data-fnote="${k}" placeholder="${esc(x.w === "other" ? t("faultOtherNote") : t("faultNote"))}">${esc(x.note || "")}</textarea>${photoStrip(x.photos, "flt:" + k)}` : ""}
      </div>`;
    }).join("") + (fl[fl.length - 1].w ? `<div class="card lmore" id="fmore"><div class="subq"><b>${t("anotherFault")}</b></div>${ynButtons("fmore", f.more)}</div>` : "");
  }
  function bindFaults() {
    const box = $("#faultBox"); if (!box) return;
    const f = form, redraw = focus => { box.innerHTML = faultEntriesHtml(f); bindFaults(); if (focus) { const n = $(focus, box); n && n.focus(); } saveDraft(); };
    $$("[data-fsel]", box).forEach(s => s.onchange = () => { const k = +s.dataset.fsel; f.faults[k].w = s.value; s.classList.remove("err"); redraw(s.value ? `[data-fnote="${k}"]` : null); });
    $$("[data-fnote]", box).forEach(n => n.oninput = () => { f.faults[+n.dataset.fnote].note = n.value; n.classList.remove("err"); saveDraft(); });
    $$("[data-frm]", box).forEach(b => b.onclick = () => { f.faults.splice(+b.dataset.frm, 1); f.more = ""; redraw(); });
    $$("[data-fmore]", box).forEach(b => b.onclick = () => {
      if (b.dataset.fmore === "yes") { f.faults.push({}); f.more = ""; redraw(`[data-fsel="${f.faults.length - 1}"]`); }
      else { f.more = "no"; redraw(); }
    });
  }
  function renderFault() {
    view.classList.remove("is-home");
    view.innerHTML = `
      ${vehicleDatalists()}
      <div id="errBox"></div>
      ${editBanner()}
      <h2>${t("details")}</h2>
      <div class="card">
        ${regPicker()}
        <div class="two">${field("km", t("km"), "number", 'inputmode="numeric" min="0"')}${field("vehicle", t("vehicle"), "text", 'list="dl-veh" autocomplete="off"')}</div>
        <div class="two">${field("date", t("date"), "date")}${field("department", t("department"), "text", 'list="dl-depts" autocomplete="off"')}</div>
        ${field("inspector1", t("yourName"), "text", 'list="dl-names" autocapitalize="characters" autocomplete="off"')}
      </div>
      <h2>${t("faultsH")}</h2>
      <div class="help" style="margin:-4px 0 10px">${t("faultHelp")}</div>
      <div id="faultBox">${faultEntriesHtml(form)}</div>
      <div class="stop">⛔ ${t("stopWork")}</div>
      <div style="text-align:center"><button class="linkbtn" id="clearBtn">${form.editOf ? t("cancelEdit") : t("clear")}</button></div>
      <div class="footer"><button class="btn" id="submitBtn">${form.editOf ? t("saveChanges") : t("submitFault")}</button></div>`;
    bindCommon(); bindFaults();
    $("#submitBtn").onclick = submitFault;
  }
  async function submitFault() {
    const f = form, errs = [];
    let first = req(["matricula", "km", "vehicle", "date", "inspector1"], errs,
      { matricula: t("matricula"), km: t("km"), vehicle: t("vehicle"), date: t("date"), inspector1: t("yourName") });
    const opts = faultOptions(), fl = f.faults || [];
    fl.forEach((x, k) => {
      if (!x.w) { const s = $(`[data-fsel="${k}"]`); s && s.classList.add("err"); first = first || s; errs.push(t("mFaultPick")); }
      else if (!String(x.note || "").trim()) { const n = $(`[data-fnote="${k}"]`); n && n.classList.add("err"); first = first || n; errs.push(t("mFaultNote", { item: (opts.find(o => o[0] === x.w) || [, x.w])[1] })); }
    });
    if (fl.length && fl[fl.length - 1].w && f.more !== "no") { const m = $("#fmore"); m && m.classList.add("err"); first = first || m; errs.push(t("mFaultMore")); }
    if (errs.length) return showErrors(errs, first);
    await finish();
  }

  function renderService() {
    view.classList.remove("is-home");
    const f = form;
    view.innerHTML = `
      ${vehicleDatalists()}
      <div id="errBox"></div>
      ${editBanner()}
      <h2>${t("jobType")}</h2>
      <div class="seg wrap" data-seg="jobType" id="jobTypeSeg">
        ${JOB_TYPES.map(([v, en, pt]) => `<button type="button" data-val="${v}" class="${f.jobType === v ? "on" : ""}">${lang === "pt" ? pt : en}</button>`).join("")}
      </div>
      <div class="help" style="margin:-4px 0 12px">${t("jobTypeHelp")}</div>
      <div class="card ${f.jobType === "Other" ? "" : "hidden"}" id="otherJobBox" style="margin-bottom:12px">
        <label for="otherJob"><b>${t("otherJob")} *</b></label>
        <input name="otherJob" id="otherJob" placeholder="${esc(t("otherJobPh"))}" value="${esc(f.otherJob || "")}">
      </div>
      <h2>${t("details")}</h2>
      <div class="card">
        ${regPicker()}
        <div class="two">${field("km", t("km"), "number", 'inputmode="numeric" min="0"')}${field("vehicle", t("vehicle"), "text", 'list="dl-veh" autocomplete="off"')}</div>
        <div class="two">${field("date", t("date"), "date")}${field("workshop", t("workshop"))}</div>
        ${field("enteredBy", t("yourName"), "text", 'list="dl-names" autocapitalize="characters" autocomplete="off"')}
      </div>
      <div id="tyreWrap">${tyreCard(f)}</div>
      <div id="partsWrap" class="${showParts(f.jobType) ? "" : "hidden"}">
      <h2>${t("checklist")}</h2>
      <div class="card"><div class="help" style="margin-bottom:6px">${t("serviceIntro")}</div>
      ${PARTS.map(p => { const a = f.parts[p.id] || {}; return `<div class="svc" data-part="${p.id}">
          <b>${esc(lang === "pt" ? p.pt : p.en)}</b>
          <button type="button" class="tick ${a.v === "ok" ? "on" : a.v === "bad" ? "x" : ""}">${a.v === "ok" ? "✓" : a.v === "bad" ? "✕" : "–"}</button>
          <input class="pn" placeholder="${p.other ? t("otherPartPh") : t("qtyPart")}" value="${esc(a.pn || "")}"></div>`; }).join("")}
      </div></div>
      <h2>${t("remarks")}</h2>
      <div class="card"><textarea name="remarks" rows="4" placeholder="${t("remarksPh")}">${esc(f.remarks)}</textarea>${photoStrip(f.remarkPhotos, "remarks")}</div>
      <div style="text-align:center"><button class="linkbtn" id="clearBtn">${form.editOf ? t("cancelEdit") : t("clear")}</button></div>
      <div class="footer"><button class="btn" id="submitBtn">${form.editOf ? t("saveChanges") : t("submitService")}</button></div>`;
    bindCommon();
    $$("[data-part]").forEach(row => {
      const id = row.dataset.part, a = () => (f.parts[id] = f.parts[id] || {});
      const tb = $(".tick", row);
      tb.onclick = () => {
        a().v = a().v === "ok" ? "bad" : a().v === "bad" ? "" : "ok";
        tb.className = "tick " + (a().v === "ok" ? "on" : a().v === "bad" ? "x" : ""); tb.textContent = a().v === "ok" ? "✓" : a().v === "bad" ? "✕" : "–"; saveDraft();
      };
      $(".pn", row).oninput = e => { a().pn = e.target.value; saveDraft(); };
    });
    bindTyres();
    $$("#jobTypeSeg button").forEach(b => b.addEventListener("click", () => {
      $("#tyreWrap").innerHTML = tyreCard(form); bindTyres();
      $("#partsWrap").classList.toggle("hidden", !showParts(form.jobType));
      $("#otherJobBox").classList.toggle("hidden", form.jobType !== "Other");
    }));
    $("#submitBtn").onclick = async () => {
      const errs = [];
      let first = req(["matricula", "km", "date", "enteredBy"], errs, { matricula: t("matricula"), km: t("km"), date: t("date"), enteredBy: t("yourName") });
      if (!form.jobType) { const sg = $("#jobTypeSeg"); sg.classList.add("err"); first = first || sg; errs.unshift(t("jobType")); }
      const ty = form.tyres || {};
      if (form.jobType === "Other" && !String(form.otherJob || "").trim()) { const n = $("#otherJob"); n.classList.add("err"); first = first || n; errs.push(t("mOtherJob")); }
      const op = (form.parts || {}).other;
      if (showParts(form.jobType) && op && op.v && !String(op.pn || "").trim()) { const n = $('[data-part="other"] .pn'); n.classList.add("err"); first = first || n; errs.push(t("mOtherPart")); }
      if (form.jobType === "Tyres" && !TYRES.some(p => (ty[p.id] || {}).a) && !ty.align && !ty.balance) { const c = $("#tyreCard"); if (c) c.classList.add("err"); first = first || c; errs.push(t("mTyres")); }
      if (errs.length) return showErrors(errs, first);
      await finish();
    };
  }

  // ---------- done + WhatsApp ----------
  function shareText(rec) {
    const f = asCheck(rec.form), L = rec.lang, tt = k => T[L][k];
    const lines = [];
    if (rec.type === "check" || rec.type === "fault") {
      lines.push(rec.type === "fault" ? tt("waFault") : tt("waHeader") + (f.checkType === "preservice" ? " (" + tt("preService") + ")" : f.checkType === "postservice" ? " (" + tt("postService") + ")" : f.checkType === "other" ? " (" + (f.otherWhat || tt("otherCheck")) + ")" : ""));
      if (f.checkType === "postservice" && f.workDone) { lines.push(""); lines.push(tt("workDone") + ": " + f.workDone); lines.push(""); }
      lines.push(`${f.vehicle} · ${(f.matricula || "").toUpperCase()}`);
      lines.push(`${tt("date")}: ${f.date} · ${tt("km")}: ${f.km}`);
      lines.push(`${tt("inspector1")}: ${f.inspector1} / ${f.inspector2}`);
      const d = defectsOf(f), w = warningsOf(f);
      lines.push("");
      if (!d.length) lines.push(tt("waAllOk"));
      else { lines.push(tt("waDefects")); d.forEach(x => lines.push(`• ${itemName(x.it, L)}: ${x.note}`)); }
      const o = (f.items.oil || {}).hl, c = (f.items.coolant || {}).hl;
      if (o || c) lines.push(`🛢 ${L === "pt" ? "Óleo" : "Oil"} ${o || "-"} · ${L === "pt" ? "Refrigerante" : "Coolant"} ${c || "-"}`);
      if (w.length) { lines.push(""); w.forEach(x => lines.push("⚠ " + x)); }
    } else {
      lines.push(tt("waService") + (f.jobType ? " – " + (f.jobType === "Other" ? (f.otherJob || "") : (JOB_TYPES.find(j => j[0] === f.jobType) || [, f.jobType, f.jobType])[L === "pt" ? 2 : 1]) : ""));
      lines.push(`${f.vehicle || ""} · ${(f.matricula || "").toUpperCase()}`);
      lines.push(`${tt("date")}: ${f.date} · ${tt("km")}: ${f.km}`);
      PARTS.forEach(p => { const a = f.parts[p.id]; if (a && a.v) lines.push(`${a.v === "ok" ? "✓" : "✕"} ${L === "pt" ? p.pt : p.en}${a.pn ? " – " + a.pn : ""}`); });
      const ty = f.tyres || {};
      TYRES.forEach(p => { const x = ty[p.id] || {}, k = TACTS.find(q => q.id === x.a); if (k) lines.push(`🛞 ${L === "pt" ? p.pt : p.en}: ${L === "pt" ? k.pt : k.en}${x.d ? " – " + x.d : ""}`); });
      if (ty.align) lines.push("🛞 " + tt("alignment")); if (ty.balance) lines.push("🛞 " + tt("balancing"));
    }
    if (f.remarks) { lines.push(""); lines.push(f.remarks); }
    return lines.join("\n");
  }
  function allPhotos(rec) {
    const f = rec.form, out = [...(f.remarkPhotos || [])];
    if (f.items) Object.values(f.items).forEach(a => (a.photos || []).forEach(p => out.push(p)));
    if (f.faults) f.faults.forEach(a => (a.photos || []).forEach(p => out.push(p)));
    return out;
  }
  async function share(rec) {
    const text = shareText(rec), photos = allPhotos(rec);
    if (photos.length && navigator.canShare) {
      try {
        const files = await Promise.all(photos.map(async (p, i) => new File([await (await fetch(p)).blob()], `photo-${i + 1}.jpg`, { type: "image/jpeg" })));
        if (navigator.canShare({ files })) { await navigator.share({ files, text }); return; }
      } catch (e) { if (e && e.name === "AbortError") return; }
    }
    location.href = "https://wa.me/?text=" + encodeURIComponent(text);
  }
  function renderDone() {
    view.classList.remove("is-home");
    const { rec, status } = lastDone, f = asCheck(rec.form);
    const d = rec.type === "check" || rec.type === "fault" ? defectsOf(f) : [];
    view.innerHTML = `<div class="done">
      <div class="big">${d.length ? "⚠️" : "✅"}</div>
      <h1>${rec.edit ? t("editSavedTitle") : rec.type === "fault" ? t("faultSaved") : t("savedTitle")}</h1>
      <p class="donemsg">${status === "sent" ? t("savedSent") : t("savedQueued")}</p>
      <div class="card summary">
        <b>${esc(f.vehicle || "")} · ${esc((f.matricula || "").toUpperCase())}</b><br><small>${esc(f.date)} · ${esc(f.km)} km</small>
        ${rec.type === "check" || rec.type === "fault" ? `<p style="margin:10px 0 0;font-weight:700;color:${d.length ? "var(--bad)" : "var(--ok)"}">${d.length ? t("defectsFound", { n: d.length }) : t("allOk")}</p>
          ${d.length ? `<ul style="margin:6px 0 0 18px;padding:0">${d.map(x => `<li>${esc(itemName(x.it))}: ${esc(x.note)}</li>`).join("")}</ul>` : ""}` : ""}
      </div>
      ${d.length ? `<div class="stop">⛔ ${t("stopWork")}</div>` : ""}
      <button class="btn wa" id="waBtn">💬 ${t("share")}</button>
      <button class="btn sec" id="doneBtn">${t("done")}</button></div>`;
    $("#waBtn").onclick = () => share(rec);
    $("#doneBtn").onclick = () => { lastDone = null; location.hash = "#/"; };
    $("#backBtn").classList.add("hidden");
  }

  // ---------- start ----------
  view.addEventListener("change", e => form && onPhoto(e));
  view.addEventListener("click", e => form && onDelPhoto(e));
  if ("serviceWorker" in navigator && location.protocol !== "file:") navigator.serviceWorker.register(BASE + "sw.js").catch(() => {});
  if (location.hash === "#/done") location.hash = "#/";
  route();
  refreshFleetList();
  sync();
  // test hook
  window.__vc = { buildPayload, DB, sync, shareText };
})();
