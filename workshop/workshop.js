/* DM27 Fleet – workshop app.
   Each workshop has its own link (?k=KEY) and a PIN typed every time the app opens.
   Only the link key is kept on the phone. The PIN and the vehicle data stay in memory and are wiped when the
   app is locked, closed, or left in the background for more than 5 minutes. */
(function () {
  "use strict";
  const CFG = window.APP_CONFIG;
  const $ = (s, el = document) => el.querySelector(s), $$ = (s, el = document) => [...el.querySelectorAll(s)];
  const esc = s => String(s == null ? "" : s).replace(/[&<>"]/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]));
  const store = {
    get(k, d) { try { const v = localStorage.getItem("ws." + k); return v == null ? d : JSON.parse(v); } catch (e) { return d; } },
    set(k, v) { try { localStorage.setItem("ws." + k, JSON.stringify(v)); } catch (e) {} },
    del(k) { try { localStorage.removeItem("ws." + k); } catch (e) {} }
  };
  const fmt = n => (Math.round((Number(n) || 0) * 100) / 100).toLocaleString("en-GB");
  const today = () => { const d = new Date(); return d.getFullYear() + "-" + String(d.getMonth() + 1).padStart(2, "0") + "-" + String(d.getDate()).padStart(2, "0"); };
  const uid = () => Date.now().toString(36) + "-" + Math.random().toString(36).slice(2, 6);

  // ---------------------------------------------------------------- words (EN / PT)
  const W = {
    en: {
      sub: "Workshop", noLink: "Open the workshop link your fleet controller sent you (WhatsApp). Or paste it here:", pasteLink: "Paste the link", go: "Continue",
      pinTitle: "Enter your PIN", pinSub: "For safety the PIN is asked every time the app opens.", unlock: "Open", wrongPin: n => "Wrong PIN – " + n + " tr" + (n === 1 ? "y" : "ies") + " left.",
      locked: "Too many wrong PINs. Try again in 15 minutes, or ask the fleet controller.", badLink: "This workshop link is no longer active. Ask the fleet controller for a new one.",
      offline: "No connection – check the signal and try again.", loading: "Loading…", search: "Search registration or make", withFaults: "Vehicles with open faults",
      allVehicles: "All vehicles", showAll: "Show all vehicles", faults: n => n + " open fault" + (n === 1 ? "" : "s"), noFaults: "No open faults", notOp: "Not operational",
      reported: "Reported", by: "by", times: n => "reported " + n + "×", photo: "Photo", fixed: "✓ Fixed", started: "Started", waiting: "Waiting for parts",
      whatDone: "What was done *", whatDonePh: "e.g. Replaced AC pressure valve and re-gassed", note: "Note (optional)", partsHead: "Parts", part: "Part", partNo: "Part no.", qty: "Qty",
      unit: "Unit cost", addPart: "＋ Part", other: "Other work or service", otherSub: "Work not on the fault list", otherPh: "e.g. 10,000 km service – oil and filters",
      saveHead: "Save", date: "Date", km: "Km", type: "Type of work", workshop: "Workshop", labour: "Labour", otherCost: "Other costs", invoice: "Invoice / quote no.",
      total: "Total", save: "Save", saving: "Saving…", saved: "Saved ✓", needWhat: "Write what was done for each fault marked Fixed.", nothing: "Mark a fault or fill in other work first.",
      noCost: "No parts or labour cost entered. Save anyway?", newFault: "＋ Report a new fault", nfTitle: "Report a new fault", item: "What part of the vehicle", problem: "Problem *",
      sendFault: "Add fault", faultAdded: "Fault added ✓", opBtn: "✓ Mark operational again", opAsk: "Mark this vehicle as operational again?", opDone: "Marked operational ✓",
      refresh: "Refresh", lock: "Lock", cancel: "Cancel", lastKm: "Last km", depot: "Depot", otherItem: "Other", choose: "Choose…",
      statusIn: "In progress", hint: "Tap ✓ Fixed on each fault you repaired, then Save at the bottom.",
      instTitle: "Put this app on your home screen", instBtn: "Install the app", instAnd: "In Chrome tap ⋮ then \u201cAdd to Home screen\u201d (or Install app). It then opens like any app.", instIos: "In Safari tap the Share button, then \u201cAdd to Home Screen\u201d. Open the app from that icon."
    },
    pt: {
      sub: "Oficina", noLink: "Abra o link da oficina que o controlador da frota lhe enviou (WhatsApp). Ou cole-o aqui:", pasteLink: "Cole o link", go: "Continuar",
      pinTitle: "Introduza o seu PIN", pinSub: "Por segurança, o PIN é pedido sempre que a aplicação abre.", unlock: "Abrir", wrongPin: n => "PIN errado – resta" + (n === 1 ? " " : "m ") + n + " tentativa" + (n === 1 ? "" : "s") + ".",
      locked: "Demasiados PINs errados. Tente novamente dentro de 15 minutos, ou fale com o controlador da frota.", badLink: "Este link da oficina já não está activo. Peça um novo ao controlador da frota.",
      offline: "Sem ligação – verifique o sinal e tente novamente.", loading: "A carregar…", search: "Procurar matrícula ou marca", withFaults: "Viaturas com avarias em aberto",
      allVehicles: "Todas as viaturas", showAll: "Mostrar todas as viaturas", faults: n => n + " avaria" + (n === 1 ? "" : "s") + " em aberto", noFaults: "Sem avarias em aberto", notOp: "Fora de serviço",
      reported: "Reportado", by: "por", times: n => "reportado " + n + "×", photo: "Foto", fixed: "✓ Reparado", started: "Iniciado", waiting: "À espera de peças",
      whatDone: "O que foi feito *", whatDonePh: "ex.: Substituída a válvula de pressão do AC e recarregado o gás", note: "Nota (opcional)", partsHead: "Peças", part: "Peça", partNo: "Ref.", qty: "Qtd",
      unit: "Preço unit.", addPart: "＋ Peça", other: "Outro trabalho ou revisão", otherSub: "Trabalho que não está na lista de avarias", otherPh: "ex.: Revisão dos 10.000 km – óleo e filtros",
      saveHead: "Gravar", date: "Data", km: "Km", type: "Tipo de trabalho", workshop: "Oficina", labour: "Mão de obra", otherCost: "Outros custos", invoice: "N.º factura / cotação",
      total: "Total", save: "Gravar", saving: "A gravar…", saved: "Gravado ✓", needWhat: "Escreva o que foi feito em cada avaria marcada como Reparado.", nothing: "Marque uma avaria ou preencha outro trabalho primeiro.",
      noCost: "Não indicou peças nem mão de obra. Gravar assim mesmo?", newFault: "＋ Reportar nova avaria", nfTitle: "Reportar nova avaria", item: "Que parte da viatura", problem: "Problema *",
      sendFault: "Adicionar avaria", faultAdded: "Avaria adicionada ✓", opBtn: "✓ Marcar como operacional", opAsk: "Marcar esta viatura como operacional novamente?", opDone: "Marcada como operacional ✓",
      refresh: "Actualizar", lock: "Bloquear", cancel: "Cancelar", lastKm: "Últimos km", depot: "Depósito", otherItem: "Outro", choose: "Escolha…",
      statusIn: "Em curso", hint: "Toque em ✓ Reparado em cada avaria que reparou e depois em Gravar, no fim.",
      instTitle: "Coloque esta aplicação no ecrã inicial", instBtn: "Instalar a aplicação", instAnd: "No Chrome toque em ⋮ e depois em \u201cAdicionar ao ecrã inicial\u201d (ou Instalar aplicação). Depois abre como qualquer aplicação.", instIos: "No Safari toque no botão Partilhar e depois em \u201cAdicionar ao ecrã principal\u201d. Abra a aplicação a partir desse ícone."
    }
  };
  const TYPES_PT = { "Service": "Revisão", "Repair": "Reparação", "Service + Repair": "Revisão + Reparação", "Tyres": "Pneus", "Inspection": "Inspecção", "Bodywork": "Chaparia", "Other": "Outro" };
  let lang = store.get("lang", "pt");
  const t = (k, ...a) => { const v = (W[lang] || W.en)[k]; return typeof v === "function" ? v(...a) : v; };
  const typeName = x => lang === "pt" ? (TYPES_PT[x] || x) : x;
  const itemName = en => {
    if (lang !== "pt") return en;
    const it = (window.CHECK_ITEMS || []).find(i => i.en === en); if (it) return it.pt;
    return String(en).replace(/^Other fault/, "Outra avaria").replace(/^Follow-up/, "Pendente").replace(/^Vehicle starts & runs$/, "A viatura arranca e funciona");
  };

  // ---------------------------------------------------------------- state (in memory only)
  let KEY = "", PIN = "", DATA = null, VIEW = { name: "list", reg: "" }, SHOWALL = false, hiddenAt = 0;
  const view = $("#view");

  function toast(msg, ms = 2600) { const el = $("#toast"); el.textContent = msg; el.classList.remove("hidden"); clearTimeout(toast._t); toast._t = setTimeout(() => el.classList.add("hidden"), ms); }
  function header(title, back) {
    $("#hdrTitle").textContent = title || "DM27 Fleet";
    $("#hdrSub").textContent = "DM27 Fleet · " + t("sub") + (DATA && DATA.me ? " · " + DATA.me.name : "");
    $("#backBtn").classList.toggle("hidden", !back);
    $("#lockBtn").classList.toggle("hidden", !DATA);
    $("#langBtn").textContent = lang === "pt" ? "EN" : "PT";
  }
  function lockApp() { PIN = ""; DATA = null; VIEW = { name: "list", reg: "" }; render(); }

  // ---------------------------------------------------------------- the link key
  (function readKey() {
    const u = new URL(location.href), k = (u.searchParams.get("k") || "").trim();
    if (k) store.set("key", k);   // the link stays in the address so "Add to Home Screen" on an iPhone keeps it
    KEY = store.get("key", "");
  })();

  // ---------------------------------------------------------------- server
  async function api(params) {
    const q = new URLSearchParams(Object.assign({ action: "wfleet", wkey: KEY, pin: PIN }, params));
    const res = await fetch(CFG.ENDPOINT + "?" + q.toString(), { redirect: "follow", cache: "no-store" });
    return res.json();
  }
  async function post(body) {
    const res = await fetch(CFG.ENDPOINT, { method: "POST", headers: { "Content-Type": "text/plain;charset=utf-8" }, redirect: "follow",
      body: JSON.stringify(Object.assign({ key: CFG.APP_KEY, wkey: KEY, pin: PIN }, body)) });
    return res.json();
  }
  async function load(quiet) {
    if (!quiet) { view.innerHTML = `<div class="card wsload">${t("loading")}</div>`; }
    let j;
    try { j = await api({}); } catch (e) { if (!quiet) pinScreen(t("offline")); else toast(t("offline")); return false; }
    if (!j.ok) {
      PIN = ""; DATA = null;
      if (j.badLink) { store.del("key"); KEY = ""; return render(t("badLink")); }
      return pinScreen(j.locked ? t("locked") : j.badPin ? t("wrongPin", j.triesLeft) : String(j.error || "Error"));
    }
    DATA = j; render(); return true;
  }

  // ---------------------------------------------------------------- screens
  function render(msg) {
    if (!KEY) return linkScreen(msg);
    if (!DATA) return pinScreen(msg);
    if (VIEW.name === "vehicle") return vehicleScreen(VIEW.reg);
    return listScreen();
  }

  function linkScreen(msg) {
    header("DM27 Fleet", false);
    view.innerHTML = `<div class="card">${msg ? `<p class="wserr">${esc(msg)}</p>` : ""}<p>${t("noLink")}</p>
      <input id="lnk" type="url" placeholder="${t("pasteLink")}" autocomplete="off"><button class="btn wide" id="lnkGo">${t("go")}</button></div>`;
    $("#lnkGo").onclick = () => {
      const v = $("#lnk").value.trim(), m = v.match(/[?&]k=([A-Za-z0-9]+)/) || v.match(/^([A-Za-z0-9]{8,})$/);
      if (!m) return toast(t("pasteLink"));
      store.set("key", m[1]); KEY = m[1]; render();
    };
  }

  function pinScreen(msg) {
    header("DM27 Fleet", false);
    view.innerHTML = `<div class="card pincard"><div class="pinico">🔧</div><h3>${t("pinTitle")}</h3><p class="muted">${t("pinSub")}</p>
      ${msg ? `<p class="wserr">${esc(msg)}</p>` : ""}
      <form id="pinForm" autocomplete="off"><input id="pin" type="password" inputmode="numeric" pattern="[0-9]*" maxlength="6" autocomplete="one-time-code" aria-label="PIN">
      <button class="btn wide" type="submit">${t("unlock")}</button></form></div>
      ${standalone ? "" : `<div class="card install"><b>📲 ${t("instTitle")}</b><p class="small">${/iphone|ipad/i.test(navigator.userAgent) ? t("instIos") : t("instAnd")}</p>
        ${INSTALL ? `<button class="btn sec wide" id="instBtn">${t("instBtn")}</button>` : ""}</div>`}`;
    const ib = $("#instBtn"); if (ib) ib.onclick = async () => { INSTALL.prompt(); try { await INSTALL.userChoice; } catch (e) {} INSTALL = null; ib.remove(); };
    const inp = $("#pin"); setTimeout(() => inp.focus(), 50);
    $("#pinForm").onsubmit = e => { e.preventDefault(); const p = inp.value.replace(/\D/g, ""); if (p.length < 4) return inp.focus(); PIN = p; load(); };
  }

  function listScreen() {
    header("DM27 Fleet", false);
    const vs = DATA.vehicles.slice().sort((a, b) => (b.faults.length - a.faults.length) || (a.op - b.op) || a.reg.localeCompare(b.reg));
    const q = (listScreen.q || "").toLowerCase();
    const match = v => !q || (v.reg + " " + v.make + " " + v.site).toLowerCase().replace(/\s/g, "").includes(q.replace(/\s/g, ""));
    const withF = vs.filter(v => (v.faults.length || !v.op) && match(v)), rest = vs.filter(v => !v.faults.length && v.op && match(v));
    const row = v => {
      const ws = v.faults.some(f => f.item === "Vehicle starts & runs");
      return `<button class="vrow" data-reg="${esc(v.reg)}"><span class="vreg">${esc(v.reg)}</span><span class="vmk">${esc(v.make)} · ${esc(v.site)}</span>
        <span class="vchips">${!v.op ? `<span class="chip bad">${t("notOp")}</span>` : ""}${ws ? `<span class="chip bad">⚠</span>` : ""}
        ${v.faults.length ? `<span class="chip warn">${t("faults", v.faults.length)}</span>` : `<span class="chip ok">${t("noFaults")}</span>`}</span></button>`;
    };
    view.innerHTML = `<input id="vq" class="wssearch" type="search" placeholder="${t("search")}" value="${esc(listScreen.q || "")}">
      <h2>${t("withFaults")} (${withF.length})</h2><div class="vlist">${withF.map(row).join("") || `<p class="muted">–</p>`}</div>
      ${SHOWALL || q ? `<h2>${t("allVehicles")} (${rest.length})</h2><div class="vlist">${rest.map(row).join("")}</div>` : `<button class="btn sec wide" id="showAll">${t("showAll")}</button>`}
      <button class="btn sec wide" id="refresh">↻ ${t("refresh")}</button>`;
    const vq = $("#vq"); vq.oninput = () => { listScreen.q = vq.value; const pos = vq.selectionStart; listScreen(); const n = $("#vq"); n.focus(); n.setSelectionRange(pos, pos); };
    $$(".vrow").forEach(b => b.onclick = () => { VIEW = { name: "vehicle", reg: b.dataset.reg }; window.scrollTo(0, 0); render(); });
    const sa = $("#showAll"); if (sa) sa.onclick = () => { SHOWALL = true; listScreen(); };
    $("#refresh").onclick = () => load();
  }

  // ---------------------------------------------------------------- vehicle page
  function vehicleScreen(reg) {
    const v = DATA.vehicles.find(x => x.reg === reg);
    if (!v) { VIEW = { name: "list" }; return listScreen(); }
    header(v.reg, true);
    const d = store.get("draft", null), dr = d && d.reg === v.reg ? d : null;   // a half-filled form survives a lost signal (no vehicle data kept)
    view.innerHTML = `<div class="card vhead"><div><b class="vbig">${esc(v.reg)}</b><div class="muted">${esc(v.make)} · ${t("depot")} ${esc(v.site)}${v.km ? ` · ${t("lastKm")} ${fmt(v.km)}` : ""}</div></div>
        ${!v.op ? `<div class="opbad"><b>${t("notOp")}</b>${v.opWhy ? `<div class="small">${esc(v.opWhy)}</div>` : ""}<button class="btn okbtn" id="opBtn">${t("opBtn")}</button></div>` : ""}</div>
      ${v.faults.length ? `<p class="hint">${t("hint")}</p>` : ""}
      <div id="jobs"></div>
      <button class="btn sec wide" id="nfBtn">${t("newFault")}</button>
      <div id="nfBox" class="card hidden"></div>
      <div class="card savebox" id="saveBox">
        <h3>${t("saveHead")}</h3>
        <div class="g2"><label>${t("date")}<input type="date" id="wDate" value="${today()}" max="${today()}"></label><label>${t("km")}<input type="number" id="wKm" inputmode="numeric" value="${esc(dr && dr.km || v.km || "")}"></label></div>
        <div class="g2"><label>${t("type")}<select id="wType">${(DATA.types || []).map(x => `<option value="${esc(x)}">${esc(typeName(x))}</option>`).join("")}</select></label>
          <label>${t("workshop")}<input id="wShop" list="shops" value="${esc(dr && dr.shop || DATA.me.name)}"></label></div>
        <datalist id="shops">${(DATA.workshops || []).map(x => `<option value="${esc(x)}">`).join("")}</datalist>
        <datalist id="partNames">${Object.keys(DATA.parts || {}).map(x => `<option value="${esc(x)}">`).join("")}</datalist>
        <div class="g2"><label>${t("labour")}<input type="number" id="wLab" inputmode="decimal" min="0" value="${esc(dr && dr.lab || "")}"></label><label>${t("otherCost")}<input type="number" id="wOth" inputmode="decimal" min="0" value="${esc(dr && dr.oth || "")}"></label></div>
        <label>${t("invoice")}<input id="wInv" value="${esc(dr && dr.inv || "")}"></label>
        <div class="totrow"><span>${t("partsHead")} <b id="tParts">0</b></span><span>${t("total")} <b id="tAll">0</b> ${esc(DATA.currency || "")}</span></div>
        <button class="btn wide big" id="saveBtn">${t("save")}</button>
      </div>`;
    const jobs = $("#jobs");
    v.faults.forEach(f => jobs.appendChild(jobBox(f, dr && (dr.jobs || []).find(j => j.k === f.sid + "|" + f.item))));
    jobs.appendChild(jobBox(null, dr && (dr.jobs || []).find(j => !j.k)));
    if (dr && dr.type) $("#wType").value = dr.type; else $("#wType").value = v.faults.length ? "Repair" : "Service";
    $("#saveBox").addEventListener("input", () => { totals(); saveDraft(v.reg); });
    $("#saveBtn").onclick = () => saveWork(v);
    $("#nfBtn").onclick = () => newFault(v);
    const ob = $("#opBtn"); if (ob) ob.onclick = async () => {
      if (!confirm(t("opAsk"))) return;
      ob.disabled = true;
      try { const j = await post({ kind: "wop", reg: v.reg, id: uid() }); if (!j.ok) throw new Error(j.error); toast(t("opDone")); await load(true); }
      catch (e) { toast(String(e.message || e) === "Failed to fetch" ? t("offline") : String(e.message || e)); ob.disabled = false; }
    };
    totals();
  }

  function jobBox(f, saved) {
    saved = saved || {};
    const el = document.createElement("div");
    el.className = "card job" + (f ? "" : " other");
    if (f) Object.assign(el.dataset, { k: f.sid + "|" + f.item, r: f.r, sid: f.sid, item: f.item });
    el.innerHTML = f
      ? `<div class="jt"><b>${esc(itemName(f.item))}</b>${/progress/i.test(f.status) ? ` <span class="chip warn">${t("statusIn")}</span>` : ""}</div>
         <div class="jp">${esc(f.problem)}</div>
         <div class="jm">${t("reported")} ${esc(f.date)} ${t("by")} ${esc(f.by)}${f.times > 1 ? " · " + t("times", f.times) : ""}${f.photo ? ` · <a href="${esc(f.photo)}" target="_blank" rel="noopener">${t("photo")}</a>` : ""}</div>
         ${f.latest ? `<div class="jm">${esc(f.latest)}</div>` : ""}
         <div class="seg jseg"><button type="button" data-s="Closed">${t("fixed")}</button><button type="button" data-s="Started">${t("started")}</button><button type="button" data-s="Waiting">${t("waiting")}</button></div>`
      : `<div class="jt"><b>${t("other")}</b></div><div class="jm">${t("otherSub")}</div>`;
    el.insertAdjacentHTML("beforeend", `<div class="jbody${f ? " hidden" : ""}">
        <label class="jl">${f ? t("whatDone") : ""}<textarea class="jw" rows="2" placeholder="${f ? t("whatDonePh") : t("otherPh")}"></textarea></label>
        <div class="jparts hidden"><div class="ph">${t("partsHead")}</div><div class="prows"></div><button type="button" class="btn sec sm padd">${t("addPart")}</button></div></div>`);
    const body = $(".jbody", el), wk = $(".jw", el), lbl = $(".jl", el), pz = $(".jparts", el);
    const setS = s => {
      el.dataset.s = s || "";
      $$(".jseg button", el).forEach(b => b.classList.toggle("on", b.dataset.s === s));
      body.classList.toggle("hidden", !!f && !s);
      if (f) { lbl.firstChild.textContent = s === "Closed" ? t("whatDone") : t("note"); wk.placeholder = s === "Closed" ? t("whatDonePh") : ""; }
      el.classList.toggle("on", !!s || (!f && !!wk.value.trim()));
      sync();
    };
    const sync = () => {
      const want = (f ? el.dataset.s === "Closed" : true) && !!wk.value.trim();
      if (want || $$(".prow", el).length) { pz.classList.remove("hidden"); if (!$$(".prow", el).length) partRow(el); }
      if (!f) el.classList.toggle("on", !!wk.value.trim());
      totals();
    };
    $$(".jseg button", el).forEach(b => b.onclick = () => { setS(el.dataset.s === b.dataset.s ? "" : b.dataset.s); saveDraft(VIEW.reg); if (el.dataset.s) setTimeout(() => wk.focus(), 60); });
    wk.oninput = () => { sync(); saveDraft(VIEW.reg); };
    $(".padd", el).onclick = () => { partRow(el); $(".prow:last-child .pp", el).focus(); };
    wk.value = saved.action || "";
    (saved.parts || []).forEach(p => partRow(el, p));
    setS(saved.s || "");
    return el;
  }
  function partRow(job, p = {}) {
    const r = document.createElement("div"); r.className = "prow";
    r.innerHTML = `<input class="pp" list="partNames" placeholder="${t("part")}" value="${esc(p.part || "")}">
      <input class="pn" placeholder="${t("partNo")}" value="${esc(p.partNo || "")}">
      <input class="pq" type="number" inputmode="decimal" min="0" step="any" placeholder="${t("qty")}" value="${esc(p.qty || 1)}">
      <input class="pu" type="number" inputmode="decimal" min="0" step="0.01" placeholder="${t("unit")}" value="${esc(p.unit || "")}">
      <button type="button" class="px" aria-label="remove">×</button>`;
    $(".prows", job).appendChild(r);
    $(".px", r).onclick = () => { r.remove(); totals(); saveDraft(VIEW.reg); };
    $(".pp", r).onchange = e => { const k = (DATA.parts || {})[e.target.value]; if (k && !$(".pn", r).value) $(".pn", r).value = k.partNo || ""; };
    r.oninput = () => { totals(); saveDraft(VIEW.reg); };
  }

  const jobsOf = () => $$("#jobs .job").map(el => ({ k: el.dataset.k || "", r: el.dataset.r, sid: el.dataset.sid, item: el.dataset.item, s: el.dataset.s || "",
    action: $(".jw", el).value.trim(),
    parts: $$(".prow", el).map(r => ({ part: $(".pp", r).value.trim(), partNo: $(".pn", r).value.trim(), qty: $(".pq", r).value, unit: $(".pu", r).value })) }));
  const activeParts = () => jobsOf().filter(j => (j.k ? j.s === "Closed" : j.action)).flatMap(j => j.parts).filter(p => p.part);
  function totals() {
    if (!$("#tParts")) return 0;
    const parts = activeParts().reduce((s, p) => s + (Number(p.qty) || 0) * (Number(p.unit) || 0), 0);
    const all = parts + (Number($("#wLab").value) || 0) + (Number($("#wOth").value) || 0);
    $("#tParts").textContent = fmt(parts); $("#tAll").textContent = fmt(all);
    return all;
  }
  function saveDraft(reg) {
    if (!$("#wKm")) return;
    store.set("draft", { reg, km: $("#wKm").value, type: $("#wType").value, shop: $("#wShop").value, lab: $("#wLab").value, oth: $("#wOth").value, inv: $("#wInv").value,
      jobs: jobsOf().filter(j => j.s || j.action || j.parts.some(p => p.part)).map(j => ({ k: j.k, s: j.s, action: j.action, parts: j.parts })) });
  }

  async function saveWork(v) {
    const js = jobsOf(), fixed = js.filter(j => j.k && j.s === "Closed"), prog = js.filter(j => j.k && (j.s === "Started" || j.s === "Waiting")), other = js.find(j => !j.k && j.action);
    if (!fixed.length && !prog.length && !other) return toast(t("nothing"));
    if (fixed.some(j => !j.action)) { $$("#jobs .job").forEach(el => { if (el.dataset.s === "Closed" && !$(".jw", el).value.trim()) el.classList.add("invalid"); }); return toast(t("needWhat"), 3500); }
    const btn = $("#saveBtn"); btn.disabled = true; btn.textContent = t("saving");
    const progNote = j => (j.s === "Waiting" ? "Waiting for parts" : "Started") + (j.action ? ": " + j.action : "");
    try {
      let j;
      if (!fixed.length && !other) {   // only "started / waiting for parts" – no work record
        j = await post({ kind: "wstatus", reg: v.reg, close: prog.map(p => ({ r: p.r, sid: p.sid, item: p.item, action: progNote(p) })) });
      } else {
        const parts = activeParts().map(p => ({ part: p.part, partNo: p.partNo, qty: Number(p.qty) || 1, unit: Number(p.unit) || 0 }));
        if (!parts.length && !(Number($("#wLab").value) > 0) && !(Number($("#wOth").value) > 0) && !confirm(t("noCost"))) { btn.disabled = false; btn.textContent = t("save"); return; }
        const work = fixed.map(f => f.item + " – " + f.action).concat(prog.map(p => p.item + " – " + progNote(p).toLowerCase())).concat(other ? [other.action] : []).join("\n");
        j = await post({ kind: "wwork", id: "WS-" + uid(), reg: v.reg, parts,
          row: { "Date": $("#wDate").value || today(), "Matrícula": v.reg, "Type": $("#wType").value, "Km": $("#wKm").value, "Workshop": $("#wShop").value.trim(),
            "Work done": work, "Labour cost": $("#wLab").value, "Other cost": $("#wOth").value, "Invoice no.": $("#wInv").value.trim() },
          close: fixed.map(f => ({ r: f.r, sid: f.sid, item: f.item, status: "Closed", action: f.action }))
            .concat(prog.map(p => ({ r: p.r, sid: p.sid, item: p.item, status: "In progress", action: progNote(p) }))) });
      }
      if (!j.ok) throw new Error(j.error || "error");
      store.del("draft"); toast(t("saved")); await load(true);
    } catch (e) {
      toast(String(e.message || e) === "Failed to fetch" ? t("offline") : String(e.message || e), 4000);
      btn.disabled = false; btn.textContent = t("save");
    }
  }

  function newFault(v) {
    const box = $("#nfBox"); box.classList.toggle("hidden");
    if (box.classList.contains("hidden")) return;
    const items = (window.CHECK_ITEMS || []).map(i => i.en).filter((x, i, a) => a.indexOf(x) === i);
    box.innerHTML = `<h3>${t("nfTitle")}</h3>
      <label>${t("item")}<select id="nfItem"><option value="">${t("choose")}</option>${items.map(x => `<option value="${esc(x)}">${esc(itemName(x))}</option>`).join("")}<option value="Other fault">${t("otherItem")}</option></select></label>
      <label>${t("problem")}<textarea id="nfProb" rows="2"></textarea></label>
      <div class="g2"><button class="btn sec" id="nfCancel">${t("cancel")}</button><button class="btn" id="nfSend">${t("sendFault")}</button></div>`;
    box.scrollIntoView({ behavior: "smooth", block: "center" });
    $("#nfCancel").onclick = () => box.classList.add("hidden");
    $("#nfSend").onclick = async () => {
      const item = $("#nfItem").value || "Other fault", prob = $("#nfProb").value.trim();
      if (!prob) return $("#nfProb").focus();
      const b = $("#nfSend"); b.disabled = true;
      try { const j = await post({ kind: "wfault", id: uid(), reg: v.reg, item, problem: prob, km: $("#wKm").value }); if (!j.ok) throw new Error(j.error); toast(t("faultAdded")); await load(true); }
      catch (e) { toast(String(e.message || e) === "Failed to fetch" ? t("offline") : String(e.message || e)); b.disabled = false; }
    };
  }

  // ---------------------------------------------------------------- phone app: install + offline shell
  const standalone = matchMedia("(display-mode: standalone)").matches || navigator.standalone === true;
  let INSTALL = null;
  window.addEventListener("beforeinstallprompt", e => { e.preventDefault(); INSTALL = e; if (!DATA && KEY) pinScreen(); });
  if ("serviceWorker" in navigator && location.protocol !== "file:") navigator.serviceWorker.register("../sw.js", { scope: "../" }).catch(() => {});

  // ---------------------------------------------------------------- header buttons, auto-lock
  $("#backBtn").onclick = () => { VIEW = { name: "list" }; render(); };
  $("#lockBtn").onclick = lockApp;
  $("#langBtn").onclick = () => { lang = lang === "pt" ? "en" : "pt"; store.set("lang", lang); document.documentElement.lang = lang; render(); };
  document.addEventListener("visibilitychange", () => {
    if (document.hidden) hiddenAt = Date.now();
    else if (DATA && hiddenAt && Date.now() - hiddenAt > 5 * 60 * 1000) lockApp();
  });
  window.addEventListener("pagehide", () => { PIN = ""; DATA = null; });
  document.documentElement.lang = lang;
  render();
})();
