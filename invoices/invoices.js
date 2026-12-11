/* DM27 Fleet – invoice app.
   Each person has their own link (?k=KEY) and a PIN typed every time the app opens, so every scan is recorded under their name.
   Photograph (or pick) an invoice → the AI reads it → each line goes onto a vehicle → the person checks it and saves.
   Lines the AI is not sure about are asked: "Which vehicle?". Differences against work already recorded are flagged.
   Only the link key is kept on the phone; the PIN, the fleet data and the invoice pictures stay in memory. */
(function () {
  "use strict";
  const CFG = window.APP_CONFIG;
  const $ = (s, el = document) => el.querySelector(s), $$ = (s, el = document) => [...el.querySelectorAll(s)];
  const esc = s => String(s == null ? "" : s).replace(/[&<>"]/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]));
  const store = {
    get(k, d) { try { const v = localStorage.getItem("iv." + k); return v == null ? d : JSON.parse(v); } catch (e) { return d; } },
    set(k, v) { try { localStorage.setItem("iv." + k, JSON.stringify(v)); } catch (e) {} },
    del(k) { try { localStorage.removeItem("iv." + k); } catch (e) {} }
  };
  const r2 = n => Math.round((Number(n) || 0) * 100) / 100;
  const fmt = n => n === null || n === undefined || n === "" ? "–" : r2(n).toLocaleString("en-GB", { minimumFractionDigits: 0, maximumFractionDigits: 2 });
  const uid = () => Date.now().toString(36) + Math.random().toString(36).slice(2, 6);

  // ---------------------------------------------------------------- words (EN / PT)
  const W = {
    en: {
      sub: "Invoices", noLink: "Open the invoice-app link the fleet controller sent you (WhatsApp). Or paste it here:", pasteLink: "Paste the link", go: "Continue",
      pinTitle: "Enter your PIN", pinSub: "For safety the PIN is asked every time the app opens.", unlock: "Open", wrongPin: n => "Wrong PIN – " + n + " tr" + (n === 1 ? "y" : "ies") + " left.",
      locked: "Too many wrong PINs. Try again in 15 minutes, or ask the fleet controller.", badLink: "This link is no longer active. Ask the fleet controller for a new one.",
      offline: "No connection – check the signal and try again.", loading: "Loading…",
      scan: "Scan an invoice", scanSub: "Take a photo of each page", pick: "Choose a PDF or photo", pickSub: "An invoice already on this phone",
      noAi: "Invoice reading is not switched on yet – the fleet controller needs to add the AI key.", mine: "Your recent invoices", none: "None yet.",
      pages: "Invoice pages", addPage: "＋ Take another page", addFile: "＋ Add a file", read: "Read the invoice", cancel: "Cancel", page: "page",
      reading: "Reading the invoice…", readingSub: "This takes up to a minute. Keep the app open.", tooBig: "That file is too big (max 10 MB).",
      supplier: "Supplier", invNo: "Invoice no.", date: "Invoice date", total: "Invoice total", tax: "Tax (IVA)", linesSum: "Lines add up to",
      dup: (by, on) => "This invoice was already scanned by " + by + " on " + on + ". It cannot be saved twice.",
      askHead: n => "Which vehicle? (" + n + ")", askSub: "The invoice does not say which vehicle these lines are for. Choose one for each.",
      choose: "Choose vehicle…", suggested: "suggested", useSug: v => "✓ Yes, " + v, split: "Split between vehicles…", skip: "Not a vehicle cost – leave it off",
      splitPick: "Tick the vehicles to share this line equally:", splitOk: "Share it", left: "Left off", change: "Move to…",
      part: "Part", labour: "Labour", other: "Other", tapKind: "tap to change",
      type: "Type of work", work: "What was done", km: "Km", linkHead: "Already recorded for this vehicle:",
      linkNew: "New job (nothing recorded yet)", linkTo: (d, w, by) => d + " – " + w + " (" + by + ")",
      noCostYet: "no cost yet", hasCost: "already costed",
      fQty: (p, a, b, by) => p + ": invoice says " + a + ", " + by + " recorded " + b,
      fNotOnInv: (p, by) => p + " – recorded by " + by + " but not on the invoice",
      fNotRec: p => p + " – on the invoice but not in the recorded job",
      fSum: (a, b) => "The lines add up to " + a + " but the invoice total is " + b,
      fLeft: (d, a) => "Left off (not a vehicle cost): " + d + " " + a,
      fCosted: (d) => "This vehicle already has a costed job on " + d + " – check it is not the same work",
      flags: "Differences to check", edit: "✎", save: "Save", saving: "Saving…", needAll: "Choose a vehicle for every line first.",
      scannedBy: n => "Scanned by " + n, saved: "Saved ✓", savedHead: "Saved on the vehicles", again: "Scan another invoice", home: "Done",
      descL: "Description", qtyL: "Qty", amtL: "Amount", ok: "OK", lock: "Lock", refresh: "Refresh",
      partsT: "Parts", labourT: "Labour", otherT: "Other", taxShare: "+ tax share",
      instTitle: "Put this app on your home screen", instAnd: "In Chrome tap ⋮ then “Add to Home screen” (or Install app).", instIos: "In Safari tap Share, then “Add to Home Screen”.", instBtn: "Install the app",
      notRead: "Nothing could be read. Try a clearer, flatter photo in good light.", leaveAsk: "Leave this invoice without saving?"
    },
    pt: {
      sub: "Facturas", noLink: "Abra o link da aplicação de facturas que o controlador da frota lhe enviou (WhatsApp). Ou cole-o aqui:", pasteLink: "Cole o link", go: "Continuar",
      pinTitle: "Introduza o seu PIN", pinSub: "Por segurança, o PIN é pedido sempre que a aplicação abre.", unlock: "Abrir", wrongPin: n => "PIN errado – resta" + (n === 1 ? " " : "m ") + n + " tentativa" + (n === 1 ? "" : "s") + ".",
      locked: "Demasiados PINs errados. Tente dentro de 15 minutos, ou fale com o controlador da frota.", badLink: "Este link já não está activo. Peça um novo ao controlador da frota.",
      offline: "Sem ligação – verifique o sinal e tente novamente.", loading: "A carregar…",
      scan: "Digitalizar uma factura", scanSub: "Tire uma foto de cada página", pick: "Escolher um PDF ou foto", pickSub: "Uma factura que já está no telefone",
      noAi: "A leitura de facturas ainda não está ligada – o controlador da frota tem de adicionar a chave de IA.", mine: "As suas facturas recentes", none: "Nenhuma ainda.",
      pages: "Páginas da factura", addPage: "＋ Tirar outra página", addFile: "＋ Juntar um ficheiro", read: "Ler a factura", cancel: "Cancelar", page: "página",
      reading: "A ler a factura…", readingSub: "Demora até um minuto. Mantenha a aplicação aberta.", tooBig: "Esse ficheiro é demasiado grande (máx. 10 MB).",
      supplier: "Fornecedor", invNo: "N.º factura", date: "Data da factura", total: "Total da factura", tax: "IVA", linesSum: "As linhas somam",
      dup: (by, on) => "Esta factura já foi digitalizada por " + by + " em " + on + ". Não pode ser gravada duas vezes.",
      askHead: n => "Que viatura? (" + n + ")", askSub: "A factura não diz para que viatura são estas linhas. Escolha uma para cada.",
      choose: "Escolha a viatura…", suggested: "sugerida", useSug: v => "✓ Sim, " + v, split: "Dividir entre viaturas…", skip: "Não é custo de viatura – deixar de fora",
      splitPick: "Marque as viaturas para dividir esta linha em partes iguais:", splitOk: "Dividir", left: "Deixada de fora", change: "Mudar para…",
      part: "Peça", labour: "Mão de obra", other: "Outro", tapKind: "toque para mudar",
      type: "Tipo de trabalho", work: "O que foi feito", km: "Km", linkHead: "Já registado para esta viatura:",
      linkNew: "Trabalho novo (nada registado ainda)", linkTo: (d, w, by) => d + " – " + w + " (" + by + ")",
      noCostYet: "sem custo ainda", hasCost: "já com custo",
      fQty: (p, a, b, by) => p + ": a factura diz " + a + ", " + by + " registou " + b,
      fNotOnInv: (p, by) => p + " – registado por " + by + " mas não está na factura",
      fNotRec: p => p + " – está na factura mas não no trabalho registado",
      fSum: (a, b) => "As linhas somam " + a + " mas o total da factura é " + b,
      fLeft: (d, a) => "Deixada de fora (não é custo de viatura): " + d + " " + a,
      fCosted: (d) => "Esta viatura já tem um trabalho com custo em " + d + " – confirme que não é o mesmo",
      flags: "Diferenças a verificar", edit: "✎", save: "Gravar", saving: "A gravar…", needAll: "Escolha primeiro uma viatura para cada linha.",
      scannedBy: n => "Digitalizada por " + n, saved: "Gravado ✓", savedHead: "Gravado nas viaturas", again: "Digitalizar outra factura", home: "Concluído",
      descL: "Descrição", qtyL: "Qtd", amtL: "Valor", ok: "OK", lock: "Bloquear", refresh: "Actualizar",
      partsT: "Peças", labourT: "Mão de obra", otherT: "Outro", taxShare: "+ parte do IVA",
      instTitle: "Coloque esta aplicação no ecrã inicial", instAnd: "No Chrome toque em ⋮ e depois em “Adicionar ao ecrã inicial”.", instIos: "No Safari toque em Partilhar e depois em “Adicionar ao ecrã principal”.", instBtn: "Instalar a aplicação",
      notRead: "Não foi possível ler nada. Tente uma foto mais nítida e plana, com boa luz.", leaveAsk: "Sair desta factura sem gravar?"
    }
  };
  const TYPES_PT = { "Service": "Revisão", "Repair": "Reparação", "Service + Repair": "Revisão + Reparação", "Tyres": "Pneus", "Inspection": "Inspecção", "Bodywork": "Chaparia", "Other": "Outro" };
  let lang = store.get("lang", "pt");
  const t = (k, ...a) => { const v = (W[lang] || W.en)[k]; return typeof v === "function" ? v(...a) : v; };
  const typeName = x => lang === "pt" ? (TYPES_PT[x] || x) : x;
  const KINDS = ["part", "labour", "other"];

  // ---------------------------------------------------------------- state (memory only)
  let KEY = "", PIN = "", DATA = null, PAGES = [], SCAN = null, LINES = [], G = {}, VIEW = "home", hiddenAt = 0, SAVED = null, BUSY = false;
  const view = $("#view");
  const vehicle = reg => DATA && DATA.vehicles.find(v => v.reg === reg);

  function toast(msg, ms = 2800) { const el = $("#toast"); el.textContent = msg; el.classList.remove("hidden"); clearTimeout(toast._t); toast._t = setTimeout(() => el.classList.add("hidden"), ms); }
  function header(back) {
    $("#hdrTitle").textContent = "DM27 Fleet";
    $("#hdrSub").textContent = t("sub") + (DATA && DATA.me ? " · " + DATA.me.name : "");
    $("#backBtn").classList.toggle("hidden", !back);
    $("#lockBtn").classList.toggle("hidden", !DATA);
    $("#langBtn").textContent = lang === "pt" ? "EN" : "PT";
  }
  function resetScan() { PAGES.forEach(p => p.url && URL.revokeObjectURL(p.url)); PAGES = []; SCAN = null; LINES = []; G = {}; SAVED = null; }
  function lockApp() { PIN = ""; DATA = null; resetScan(); VIEW = "home"; render(); }

  (function readKey() {
    const u = new URL(location.href), k = (u.searchParams.get("k") || "").trim();
    if (k) store.set("key", k);
    KEY = store.get("key", "");
  })();

  // ---------------------------------------------------------------- server
  async function api() {
    const q = new URLSearchParams({ action: "ifleet", ikey: KEY, pin: PIN });
    const res = await fetch(CFG.ENDPOINT + "?" + q.toString(), { redirect: "follow", cache: "no-store" });
    return res.json();
  }
  async function post(body) {
    const res = await fetch(CFG.ENDPOINT, { method: "POST", headers: { "Content-Type": "text/plain;charset=utf-8" }, redirect: "follow",
      body: JSON.stringify(Object.assign({ key: CFG.APP_KEY, ikey: KEY, pin: PIN }, body)) });
    return res.json();
  }
  const errText = e => String(e && e.message || e) === "Failed to fetch" ? t("offline") : String(e && e.message || e);
  async function load(quiet) {
    if (!quiet) view.innerHTML = `<div class="card load">${t("loading")}</div>`;
    let j;
    try { j = await api(); } catch (e) { if (!quiet) pinScreen(t("offline")); else toast(t("offline")); return false; }
    if (!j.ok) {
      PIN = ""; DATA = null;
      if (j.badLink) { store.del("key"); KEY = ""; return render(t("badLink")); }
      return pinScreen(j.locked ? t("locked") : j.badPin ? t("wrongPin", j.triesLeft) : String(j.error || "Error"));
    }
    DATA = j; if (!quiet) render(); return true;
  }

  // ---------------------------------------------------------------- screens
  function render(msg) {
    if (!KEY) return linkScreen(msg);
    if (!DATA) return pinScreen(msg);
    if (VIEW === "pages") return pagesScreen();
    if (VIEW === "review") return reviewScreen();
    if (VIEW === "saved") return savedScreen();
    return homeScreen();
  }

  function linkScreen(msg) {
    header(false);
    view.innerHTML = `<div class="card">${msg ? `<p class="err">${esc(msg)}</p>` : ""}<p>${t("noLink")}</p>
      <input id="lnk" type="url" placeholder="${t("pasteLink")}" autocomplete="off"><button class="btn wide" id="lnkGo">${t("go")}</button></div>`;
    $("#lnkGo").onclick = () => {
      const v = $("#lnk").value.trim(), m = v.match(/[?&]k=([A-Za-z0-9]+)/) || v.match(/^([A-Za-z0-9]{8,})$/);
      if (!m) return toast(t("pasteLink"));
      store.set("key", m[1]); KEY = m[1]; render();
    };
  }

  function pinScreen(msg) {
    header(false);
    view.innerHTML = `<div class="card pincard"><div class="pinico">🧾</div><h3>${t("pinTitle")}</h3><p class="muted">${t("pinSub")}</p>
      ${msg ? `<p class="err">${esc(msg)}</p>` : ""}
      <form id="pinForm" autocomplete="off"><input id="pin" type="password" inputmode="numeric" pattern="[0-9]*" maxlength="6" autocomplete="one-time-code" aria-label="PIN">
      <button class="btn wide" type="submit">${t("unlock")}</button></form></div>
      ${standalone ? "" : `<div class="card"><b>📲 ${t("instTitle")}</b><p class="small">${/iphone|ipad/i.test(navigator.userAgent) ? t("instIos") : t("instAnd")}</p>
        ${INSTALL ? `<button class="btn sec wide" id="instBtn">${t("instBtn")}</button>` : ""}</div>`}`;
    const ib = $("#instBtn"); if (ib) ib.onclick = async () => { INSTALL.prompt(); try { await INSTALL.userChoice; } catch (e) {} INSTALL = null; ib.remove(); };
    const inp = $("#pin"); setTimeout(() => inp.focus(), 50);
    $("#pinForm").onsubmit = e => { e.preventDefault(); const p = inp.value.replace(/\D/g, ""); if (p.length < 4) return inp.focus(); PIN = p; load(); };
  }

  function homeScreen() {
    header(false);
    const mine = DATA.mine || [];
    view.innerHTML = `${DATA.aiReady ? "" : `<p class="wrn">${t("noAi")}</p>`}
      <button class="scanbtn" id="scanBtn"><span class="ico">📷</span><span><b>${t("scan")}</b><span class="s">${t("scanSub")}</span></span></button>
      <button class="scanbtn sec" id="pickBtn"><span class="ico">📄</span><span><b>${t("pick")}</b><span class="s">${t("pickSub")}</span></span></button>
      <h2>${t("mine")}</h2>
      <div class="card">${mine.length ? mine.map(h => `<div class="hist"><div><b>${esc(h.supplier || "–")}</b>${h.no ? ` · ${esc(h.no)}` : ""}<div class="small muted">${esc(h.received)} · ${esc(h.vehicles)}</div></div>
        <div class="r"><b>${fmt(h.total)}</b>${h.diffs ? `<div class="small" style="color:var(--bad)">⚠</div>` : ""}</div></div>`).join("") : `<p class="muted">${t("none")}</p>`}</div>
      <button class="btn sec wide" id="refresh">↻ ${t("refresh")}</button>`;
    $("#scanBtn").onclick = () => { resetScan(); $("#camIn").click(); };
    $("#pickBtn").onclick = () => { resetScan(); $("#fileIn").click(); };
    $("#refresh").onclick = () => load();
  }

  // ---------------------------------------------------------------- pages (photos / PDF)
  async function addFiles(files) {
    for (const f of files) {
      if (/pdf/i.test(f.type) || /\.pdf$/i.test(f.name)) {
        if (f.size > 10 * 1024 * 1024) { toast(t("tooBig")); continue; }
        const data = await new Promise((ok, no) => { const r = new FileReader(); r.onload = () => ok(String(r.result).split(",")[1]); r.onerror = no; r.readAsDataURL(f); });
        PAGES.push({ data, mime: "application/pdf", name: f.name, url: "" });
      } else {
        try { PAGES.push(await shrink(f)); } catch (e) { toast(String(e.message || e)); }
      }
    }
    if (PAGES.length) { VIEW = "pages"; render(); }
  }
  async function shrink(file) {   // phone photos are huge – 2000 px on the long side is plenty to read
    const url = URL.createObjectURL(file);
    const img = await new Promise((ok, no) => { const i = new Image(); i.onload = () => ok(i); i.onerror = () => no(new Error("Could not open that picture")); i.src = url; });
    const max = 2000, k = Math.min(1, max / Math.max(img.naturalWidth, img.naturalHeight));
    const c = document.createElement("canvas"); c.width = Math.round(img.naturalWidth * k); c.height = Math.round(img.naturalHeight * k);
    const x = c.getContext("2d"); x.fillStyle = "#fff"; x.fillRect(0, 0, c.width, c.height); x.drawImage(img, 0, 0, c.width, c.height);
    const data = c.toDataURL("image/jpeg", 0.85).split(",")[1];
    return { data, mime: "image/jpeg", name: file.name, url };
  }
  $("#camIn").onchange = e => { const f = [...e.target.files]; e.target.value = ""; addFiles(f); };
  $("#fileIn").onchange = e => { const f = [...e.target.files]; e.target.value = ""; addFiles(f); };

  function pagesScreen() {
    header(true);
    view.innerHTML = `<div class="card"><h3 style="margin:0">${t("pages")} (${PAGES.length})</h3>
        <div class="thumbs">${PAGES.map((p, i) => `<div class="thumb">${p.url ? `<img src="${p.url}" alt="">` : `📄 PDF<br>${esc(p.name)}`}<span class="pg">${i + 1}</span><button class="x" data-i="${i}">×</button></div>`).join("")}</div>
        <div class="g2"><button class="btn sec wide" id="more">${t("addPage")}</button><button class="btn sec wide" id="moreF">${t("addFile")}</button></div></div>
      <button class="btn wide big" id="readBtn" ${DATA.aiReady ? "" : "disabled"}>${t("read")}</button>
      ${DATA.aiReady ? "" : `<p class="wrn" style="margin-top:10px">${t("noAi")}</p>`}`;
    $$(".thumb .x").forEach(b => b.onclick = () => { const p = PAGES.splice(Number(b.dataset.i), 1)[0]; if (p && p.url) URL.revokeObjectURL(p.url); if (!PAGES.length) { VIEW = "home"; } render(); });
    $("#more").onclick = () => $("#camIn").click();
    $("#moreF").onclick = () => $("#fileIn").click();
    $("#readBtn").onclick = readInvoice;
  }

  async function readInvoice() {
    if (BUSY) return; BUSY = true;
    header(false);
    view.innerHTML = `<div class="card load"><div class="spin"></div><b>${t("reading")}</b><p class="small">${t("readingSub")}</p></div>`;
    let j;
    try { j = await post({ kind: "iread", pages: PAGES.map(p => ({ data: p.data, mime: p.mime })) }); }
    catch (e) { BUSY = false; toast(errText(e)); VIEW = "pages"; return render(); }
    BUSY = false;
    if (!j.ok) { toast(j.error || "Error", 5000); VIEW = "pages"; return render(); }
    if (!j.lines || !j.lines.length) { toast(t("notRead"), 5000); VIEW = "pages"; return render(); }
    SCAN = j;
    LINES = j.lines.map(l => Object.assign({}, l, { assign: l.sure ? l.reg : "", split: [] }));
    G = {};
    VIEW = "review"; window.scrollTo(0, 0); render();
  }

  // ---------------------------------------------------------------- matching recorded work
  const PTEN = [[/pastilh\w*/g, "pad"], [/trav[aã]o|travoes|travões|freio\w*/g, "brake"], [/filtro\w*/g, "filter"], [/[oó]leo\w*/g, "oil"], [/pneu\w*/g, "tyre"], [/\btires?\b|\btyres\b/g, "tyre"],
    [/bateria\w*/g, "battery"], [/l[aâ]mpada\w*/g, "bulb"], [/correia\w*/g, "belt"], [/amortecedor\w*/g, "shock"], [/embraiag\w*/g, "clutch"], [/\bvelas?\b/g, "plug"],
    [/escova\w*|palheta\w*/g, "wiper"], [/rolamento\w*/g, "bearing"], [/junta\w*/g, "gasket"], [/mangueira\w*/g, "hose"], [/radiador\w*/g, "radiator"],
    [/extintor\w*/g, "extinguisher"], [/macaco\w*/g, "jack"], [/tri[aâ]ngulo\w*/g, "triangle"], [/colete\w*/g, "vest"], [/espelho\w*/g, "mirror"], [/farol|far[oó]is/g, "headlight"],
    [/injector\w*|injetor\w*/g, "injector"], [/compressor\w*/g, "compressor"], [/discos?\b/g, "disc"], [/sapata\w*|cal[çc]o\w*/g, "shoe"]];
  const STOP = /^(the|and|for|with|new|novo|nova|para|com|de|do|da|dos|das|unit|unid|qty|each|fit|fitted|replace|replaced|supply|substituir|substitu\w*|montagem)$/;
  function words(s) {
    let x = String(s || "").toLowerCase().normalize("NFD").replace(/[̀-ͯ]/g, "");
    PTEN.forEach(([a, b]) => { x = x.replace(a, b); });
    return x.split(/[^a-z0-9]+/).filter(w => w.length >= 3 && !STOP.test(w) && !/^\d+$/.test(w));
  }
  const same = (a, b) => { const A = words(a), B = words(b); return A.some(w => B.includes(w)); };

  // ---------------------------------------------------------------- groups (one per vehicle)
  function groups() {
    const out = {};
    LINES.forEach(l => {
      if (l.assign === "__skip" || !l.assign) return;
      if (l.assign === "__split") {
        const n = l.split.length; if (n < 2) return;
        l.split.forEach(reg => (out[reg] = out[reg] || []).push(Object.assign({}, l, { qty: r2(l.qty / n), total: r2((l.total || 0) / n), shared: n })));
      } else (out[l.assign] = out[l.assign] || []).push(l);
    });
    Object.keys(out).forEach(reg => {
      if (G[reg]) return;
      const v = vehicle(reg) || { recent: [] }, ls = out[reg], all = ls.map(l => l.desc).join(" ").toLowerCase();
      const invD = SCAN.inv.date || new Date().toISOString().slice(0, 10), dd = s => Math.abs((new Date(s) - new Date(invD)) / 864e5);
      const open = v.recent.filter(w => !w.total && dd(w.iso) <= 30);
      const byNo = SCAN.inv.number ? v.recent.filter(w => w.invoiceNo && w.invoiceNo.replace(/\W/g, "") === SCAN.inv.number.replace(/\W/g, "")) : [];
      const link = (byNo.find(w => !w.total) || open[0] || {}).id || "";
      const type = /revis|service|servi[cç]o/.test(all) ? (ls.some(l => l.kind === "labour") && /repar|repair/.test(all) ? "Service + Repair" : "Service") : /pneu|tyre|tire/.test(all) && ls.every(l => /pneu|tyre|tire|valv|balanc|alinh|align/i.test(l.desc) || l.kind === "labour") ? "Tyres" : "Repair";
      G[reg] = { linkTo: link, type, work: (SCAN.summary || {})[reg] || "", km: SCAN.inv.km || "" };
    });
    return out;
  }

  function flags(gs) {
    const inv = SCAN.inv, out = { all: [], by: {} }, add = (reg, s) => { (out.by[reg] = out.by[reg] || []).push(s); out.all.push((reg ? reg + ": " : "") + s); };
    const sum = r2(LINES.reduce((a, l) => a + (Number(l.total) || 0), 0));
    if (inv.total) {
      const ok = [sum, sum + (inv.tax || 0)].some(x => Math.abs(x - inv.total) <= Math.max(1, inv.total * 0.01));
      if (!ok) add("", t("fSum", fmt(sum), fmt(inv.total)));
    }
    LINES.filter(l => l.assign === "__skip").forEach(l => add("", t("fLeft", l.desc, fmt(l.total))));
    Object.keys(gs).forEach(reg => {
      const v = vehicle(reg) || { recent: [] }, g = G[reg], ls = gs[reg];
      const rec = v.recent.find(w => w.id === g.linkTo);
      if (rec) {
        const by = (rec.by || rec.workshop || "").replace(/ \((workshop|invoice app)\)$/, "");
        const invParts = ls.filter(l => l.kind === "part"), used = new Set();
        rec.parts.forEach(p => {
          const m = invParts.filter(l => same(l.desc, p.part));
          m.forEach(l => used.add(l));
          if (!m.length) add(reg, t("fNotOnInv", p.part, by || "?"));
          else { const q = m.reduce((a, l) => a + (Number(l.qty) || 0), 0); if (Math.abs(q - (Number(p.qty) || 1)) > 0.01) add(reg, t("fQty", p.part, fmt(q), fmt(p.qty), by || "?")); }
        });
        if (rec.parts.length) invParts.filter(l => !used.has(l)).forEach(l => add(reg, t("fNotRec", l.desc)));
      } else {
        const invD = SCAN.inv.date || new Date().toISOString().slice(0, 10);
        const costed = v.recent.find(w => w.total && Math.abs((new Date(w.iso) - new Date(invD)) / 864e5) <= 7 && w.src !== "Invoice app" && (!SCAN.inv.number || w.invoiceNo !== SCAN.inv.number));
        if (costed) add(reg, t("fCosted", costed.date));
      }
    });
    return out;
  }

  // ---------------------------------------------------------------- review
  const vOpt = (v, sug) => v ? `<option value="${esc(v.reg)}">${sug ? "★ " : ""}${esc(v.reg)} – ${esc(v.make)} · ${esc(v.site)}${sug ? " (" + t("suggested") + ")" : ""}</option>` : "";
  const vOptions = (sel, sug) => DATA.vehicles.map(v => `<option value="${esc(v.reg)}" ${v.reg === sel ? "selected" : ""}>${v.reg === sug ? "★ " : ""}${esc(v.reg)} – ${esc(v.make)} · ${esc(v.site)}${v.reg === sug ? " (" + t("suggested") + ")" : ""}</option>`).join("");
  const kindBtn = (l) => `<button class="kind ${l.kind}" data-k="${l.n}" title="${t("tapKind")}">${t(l.kind)}</button>`;
  function lineHtml(l, where) {
    const amt = `<span class="amt">${fmt(l.total)}</span>`;
    let extra = "";
    if (where === "ask") {
      extra = `${l.reg ? `<button class="btn sm okbtn" data-use="${l.n}">${t("useSug", esc(l.reg))}</button>` : ""}
        <select data-as="${l.n}"><option value="">${t("choose")}</option>${l.reg ? vOpt(vehicle(l.reg), true) : ""}${DATA.vehicles.filter(v => v.reg !== l.reg).map(v => vOpt(v, false)).join("")}
          <option value="__split">${t("split")}</option><option value="__skip">${t("skip")}</option></select>
        ${l.why ? `<div class="why">${esc(l.why)}</div>` : ""}`;
    }
    return `<div class="ln" data-n="${l.n}"><div class="top1"><div class="d">${esc(l.desc)}${l.partNo ? ` <span class="small muted">${esc(l.partNo)}</span>` : ""}${l.shared ? ` <span class="small muted">÷${l.shared}</span>` : ""}</div>${amt}</div>
      <div class="meta">${kindBtn(l)}<span class="small muted">${fmt(l.qty)} × ${fmt(l.qty ? (l.total || 0) / l.qty : l.unit)}</span>
        <button class="btn sm sec" data-ed="${l.n}">${t("edit")}</button>
        ${where === "veh" ? `<select data-mv="${l.n}" class="mv"><option value="">${t("change")}</option>${vOptions("", "")}<option value="__split">${t("split")}</option><option value="__skip">${t("skip")}</option></select>` : ""}
      </div>${extra}<div class="edbox" id="ed${l.n}"></div><div class="spbox" id="sp${l.n}"></div></div>`;
  }

  function reviewScreen() {
    header(true);
    const inv = SCAN.inv, gs = groups(), fl = flags(gs), ask = LINES.filter(l => !l.assign), skipped = LINES.filter(l => l.assign === "__skip");
    const tot = ls => r2(ls.reduce((a, l) => a + (Number(l.total) || 0), 0));
    const k = (ls, kd) => r2(ls.filter(l => l.kind === kd).reduce((a, l) => a + (Number(l.total) || 0), 0));
    view.innerHTML = `
      ${SCAN.dup ? `<p class="err">⛔ ${t("dup", esc(SCAN.dup.by), esc(SCAN.dup.on))}</p>` : ""}
      <div class="card hdrcard">
        <div class="g2"><label>${t("supplier")}<input id="iSup" value="${esc(inv.supplier)}"></label><label>${t("invNo")}<input id="iNo" value="${esc(inv.number)}"></label></div>
        <label>${t("date")}<input id="iDate" type="date" value="${esc(inv.date)}"></label><div class="g2"><label>${t("total")}<input id="iTot" type="number" inputmode="decimal" value="${esc(inv.total == null ? "" : inv.total)}"></label><label>${t("tax")}<input id="iTax" type="number" inputmode="decimal" value="${esc(inv.tax || "")}"></label></div>
        <div class="sum"><span>${t("linesSum")} <b>${fmt(tot(LINES))}</b></span><span>${esc(inv.currency || DATA.currency)}</span></div>
        ${inv.notes ? `<p class="small muted" style="margin:8px 0 0">${esc(inv.notes)}</p>` : ""}
      </div>
      ${ask.length ? `<div class="card ask"><h3>⚠ ${t("askHead", ask.length)}</h3><p class="small">${t("askSub")}</p>${ask.map(l => lineHtml(l, "ask")).join("")}</div>` : ""}
      ${Object.keys(gs).sort().map(reg => {
        const v = vehicle(reg) || { make: "", site: "", recent: [] }, g = G[reg], ls = gs[reg];
        const cands = v.recent.slice(0, 6);
        return `<div class="card vcard" data-reg="${esc(reg)}"><div class="vh"><div><b>${esc(reg)}</b> <span class="muted">${esc(v.make)} · ${esc(v.site)}</span></div><span class="tot">${fmt(tot(ls))}</span></div>
          <div class="small muted">${t("partsT")} ${fmt(k(ls, "part"))} · ${t("labourT")} ${fmt(k(ls, "labour"))} · ${t("otherT")} ${fmt(k(ls, "other"))}${inv.tax ? " " + t("taxShare") : ""}</div>
          ${ls.map(l => lineHtml(l, "veh")).join("")}
          ${(fl.by[reg] || []).map(f => `<div class="flag">⚠ ${esc(f)}</div>`).join("")}
          ${cands.length ? `<div class="link"><b class="small">${t("linkHead")}</b>
            ${cands.map(w => `<label><input type="radio" name="lk_${esc(reg)}" value="${esc(w.id)}" ${g.linkTo === w.id ? "checked" : ""}><span>${esc(t("linkTo", w.date, w.work.slice(0, 70) || w.type, w.by || w.workshop || "?"))}
              <span class="small" style="color:${w.total ? "var(--muted)" : "var(--warn)"}"> · ${w.total ? t("hasCost") + " " + fmt(w.total) : t("noCostYet")}</span></span></label>`).join("")}
            <label><input type="radio" name="lk_${esc(reg)}" value="" ${!g.linkTo ? "checked" : ""}><span>${t("linkNew")}</span></label></div>` : ""}
          ${!g.linkTo ? `<div class="g2"><label>${t("type")}<select data-ty="${esc(reg)}">${DATA.types.map(x => `<option value="${esc(x)}" ${x === g.type ? "selected" : ""}>${esc(typeName(x))}</option>`).join("")}</select></label>
            <label>${t("km")}<input type="number" inputmode="numeric" data-km="${esc(reg)}" value="${esc(g.km || "")}" placeholder="${esc(v.km || "")}"></label></div>
            <label>${t("work")}<input data-wk="${esc(reg)}" value="${esc(g.work)}" placeholder="${esc(ls.map(l => l.desc).join(", ").slice(0, 80))}"></label>` : ""}
        </div>`;
      }).join("")}
      ${skipped.length ? `<div class="card"><b class="small muted">${t("left")}</b>${skipped.map(l => lineHtml(l, "veh")).join("")}</div>` : ""}
      ${fl.by[""] ? `<div class="card"><b>${t("flags")}</b>${fl.by[""].map(f => `<div class="flag">⚠ ${esc(f)}</div>`).join("")}</div>` : ""}
      <p class="who">${t("scannedBy", esc(DATA.me.name))}</p>
      <div class="savebar"><button class="btn wide big" id="saveBtn" ${SCAN.dup ? "disabled" : ""}>${t("save")}</button></div>`;
    wireReview();
  }

  function setAssign(n, val) {
    const l = LINES.find(x => x.n === n); if (!l) return;
    if (val === "__split") return showSplit(l);
    l.assign = val; l.split = []; reviewScreen();
  }
  function showSplit(l) {
    const box = $("#sp" + l.n); if (!box) return;
    box.innerHTML = `<div class="link"><b class="small">${t("splitPick")}</b>${DATA.vehicles.map(v => `<label><input type="checkbox" value="${esc(v.reg)}" ${l.split.includes(v.reg) ? "checked" : ""}><span>${esc(v.reg)} – ${esc(v.make)} · ${esc(v.site)}</span></label>`).join("")}
      <button class="btn wide" data-spok="${l.n}">${t("splitOk")}</button></div>`;
    box.querySelector("[data-spok]").onclick = () => {
      const regs = $$("input:checked", box).map(i => i.value);
      if (regs.length < 2) return toast(t("splitPick"));
      l.assign = "__split"; l.split = regs; reviewScreen();
    };
  }
  function showEdit(l) {
    const box = $("#ed" + l.n); if (!box) return;
    if (box.innerHTML) { box.innerHTML = ""; return; }
    box.innerHTML = `<div class="link"><label>${t("descL")}<input id="eD${l.n}" value="${esc(l.desc)}"></label>
      <div class="g2"><label>${t("qtyL")}<input id="eQ${l.n}" type="number" inputmode="decimal" value="${esc(l.qty)}"></label><label>${t("amtL")}<input id="eA${l.n}" type="number" inputmode="decimal" value="${esc(l.total == null ? "" : l.total)}"></label></div>
      <button class="btn wide" id="eOk${l.n}">${t("ok")}</button></div>`;
    $("#eOk" + l.n).onclick = () => {
      l.desc = $("#eD" + l.n).value.trim() || l.desc; l.qty = Number($("#eQ" + l.n).value) || 1;
      const a = $("#eA" + l.n).value; l.total = a === "" ? null : Number(a); reviewScreen();
    };
  }
  function wireReview() {
    const inv = SCAN.inv;
    $("#iSup").onchange = e => inv.supplier = e.target.value.trim();
    $("#iNo").onchange = e => inv.number = e.target.value.trim();
    $("#iDate").onchange = e => inv.date = e.target.value;
    $("#iTot").onchange = e => { inv.total = e.target.value === "" ? null : Number(e.target.value); reviewScreen(); };
    $("#iTax").onchange = e => { inv.tax = Number(e.target.value) || 0; reviewScreen(); };
    $$("[data-k]").forEach(b => b.onclick = () => { const l = LINES.find(x => x.n === Number(b.dataset.k)); l.kind = KINDS[(KINDS.indexOf(l.kind) + 1) % 3]; reviewScreen(); });
    $$("[data-use]").forEach(b => b.onclick = () => { const l = LINES.find(x => x.n === Number(b.dataset.use)); setAssign(l.n, l.reg); });
    $$("[data-as]").forEach(s => s.onchange = () => s.value && setAssign(Number(s.dataset.as), s.value));
    $$("[data-mv]").forEach(s => s.onchange = () => s.value && setAssign(Number(s.dataset.mv), s.value));
    $$("[data-ed]").forEach(b => b.onclick = () => showEdit(LINES.find(x => x.n === Number(b.dataset.ed))));
    $$("[data-ty]").forEach(s => s.onchange = () => { G[s.dataset.ty].type = s.value; });
    $$("[data-km]").forEach(s => s.oninput = () => { G[s.dataset.km].km = s.value; });
    $$("[data-wk]").forEach(s => s.oninput = () => { G[s.dataset.wk].work = s.value; });
    $$('.link input[type=radio]').forEach(r => r.onchange = () => { const reg = r.name.slice(3); G[reg].linkTo = r.value; reviewScreen(); });
    $("#saveBtn").onclick = saveInvoice;
  }

  async function saveInvoice() {
    if (BUSY) return;
    if (LINES.some(l => !l.assign || (l.assign === "__split" && l.split.length < 2))) return toast(t("needAll"));
    const gs = groups(), fl = flags(gs), inv = SCAN.inv;
    const body = { kind: "isave", scanId: SCAN.scanId, folderId: SCAN.folderId,
      inv: { supplier: inv.supplier, number: inv.number, date: inv.date, currency: inv.currency, total: inv.total, tax: inv.tax || 0 },
      groups: Object.keys(gs).map(reg => ({ reg, linkTo: G[reg].linkTo || "", type: G[reg].type, work: G[reg].work, km: G[reg].km, date: inv.date, split: gs[reg].some(l => l.shared),
        lines: gs[reg].map(l => ({ desc: l.desc + (l.shared ? " (shared ÷" + l.shared + ")" : ""), partNo: l.partNo, qty: l.qty, total: l.total || 0, kind: l.kind })) })),
      flags: fl.all };
    const b = $("#saveBtn"); b.disabled = true; b.textContent = t("saving"); BUSY = true;
    try {
      const j = await post(body); BUSY = false;
      if (!j.ok) { b.disabled = false; b.textContent = t("save"); if (j.dup) { SCAN.dup = j.dup; reviewScreen(); } return toast(j.error || "Error", 5000); }
      SAVED = { saved: j.saved || [], flags: fl.all };
      PAGES.forEach(p => p.url && URL.revokeObjectURL(p.url)); PAGES = [];
      VIEW = "saved"; window.scrollTo(0, 0); render(); load(true);
    } catch (e) { BUSY = false; b.disabled = false; b.textContent = t("save"); toast(errText(e)); }
  }

  function savedScreen() {
    header(false);
    view.innerHTML = `<div class="card"><p class="okm">${t("saved")}</p><b>${t("savedHead")}</b>
        ${SAVED.saved.map(s => `<div class="hist"><div>${esc(s)}</div><div></div></div>`).join("")}
        ${SAVED.flags.length ? `<p style="margin:12px 0 4px"><b>${t("flags")}</b></p>${SAVED.flags.map(f => `<div class="flag">⚠ ${esc(f)}</div>`).join("")}` : ""}
        <p class="who">${t("scannedBy", esc(DATA.me.name))}</p></div>
      <button class="btn wide big" id="again">📷 ${t("again")}</button><button class="btn sec wide" id="home">${t("home")}</button>`;
    $("#again").onclick = () => { resetScan(); VIEW = "home"; render(); $("#camIn").click(); };
    $("#home").onclick = () => { resetScan(); VIEW = "home"; render(); };
  }

  // ---------------------------------------------------------------- install, header buttons, auto-lock
  const standalone = matchMedia("(display-mode: standalone)").matches || navigator.standalone === true;
  let INSTALL = null;
  window.addEventListener("beforeinstallprompt", e => { e.preventDefault(); INSTALL = e; if (!DATA && KEY) pinScreen(); });
  if ("serviceWorker" in navigator && location.protocol !== "file:") navigator.serviceWorker.register("../sw.js", { scope: "../" }).catch(() => {});

  $("#backBtn").onclick = () => {
    if (VIEW === "review" && !confirm(t("leaveAsk"))) return;
    if (VIEW === "review") { VIEW = "pages"; SCAN = null; LINES = []; G = {}; } else { resetScan(); VIEW = "home"; }
    render();
  };
  $("#lockBtn").onclick = lockApp;
  $("#langBtn").onclick = () => { lang = lang === "pt" ? "en" : "pt"; store.set("lang", lang); document.documentElement.lang = lang; render(); };
  document.addEventListener("visibilitychange", () => {
    if (document.hidden) hiddenAt = Date.now();
    else if (DATA && hiddenAt && Date.now() - hiddenAt > 10 * 60 * 1000 && !BUSY) lockApp();   // camera trips count as "hidden" – 10 minutes
  });
  window.addEventListener("pagehide", () => { PIN = ""; DATA = null; });
  document.documentElement.lang = lang;
  render();
})();
