/**
 * Vehicle Check – central database (Google Apps Script)
 * ------------------------------------------------------
 * Receives checks from the phone app and writes them into THIS Google Sheet:
 *   • "Checklists"      – one row per vehicle check
 *   • "Defects"         – one row per problem found (with Status column for the workshop)
 *   • "Service Records" – one row per service/repair record
 * Photos are saved in Google Drive in a folder called "Vehicle Check Photos".
 *
 * Setup (once): see the setup guide. In short — paste this file into
 * Extensions ▸ Apps Script, run `setup`, then Deploy ▸ New deployment ▸ Web app
 * (Execute as: Me, Who has access: Anyone) and copy the URL into the app's config.js.
 */

// Must match APP_KEY in the app's config.js. Change both if you want a different key.
const APP_KEY = "lbh-vehicles-2026";

const PHOTO_FOLDER_NAME = "Vehicle Check Photos";
const SHEETS = {
  Checklists: { color: "#0b3d5c" },
  Defects: { color: "#c62828" },
  "Service Records": { color: "#1e8e4e" },
  "Edit Log": { color: "#5f6368" }
};
const EDITLOG_HEADERS = ["Edited on", "Submission ID", "Sheet", "Vehicle", "Matrícula", "Edit no.", "Changes", "Photos added"];
const REMOVED_BY_EDIT = "Removed by driver edit";
const DEFECT_HEADERS = ["Received", "Submission ID", "Date", "Vehicle", "Matrícula", "Km", "Item", "Problem",
  "Photo", "Reported by", "Status", "Action taken", "Closed on"];

// ---------------------------------------------------------------- web endpoints
function doGet(e) {
  const p = (e && e.parameter) || {};
  READ_MEMO_ = {};   // read-only request: read each tab once
  if (p.action === "wfleet") {   // the workshop app: link key + PIN every time
    const ss = SpreadsheetApp.getActiveSpreadsheet(), w = workshopFor_(ss, p.wkey, p.pin);
    if (!w.ok) return json_(w);
    const wk = readyKey_("wf", ""), wh = cacheGet_(wk);
    if (wh) return jsonText_(wh.replace(/\}$/, ',"me":' + JSON.stringify({ name: w.name }) + "}"));
    try { const o = workshopData_(ss), t = JSON.stringify(o); cachePut_(wk, t); o.me = { name: w.name }; return json_(o); }
    catch (err) { return json_({ ok: false, error: String(err) }); }
  }
  if (p.action === "ifleet") {   // the invoice app: personal link key + PIN every time
    const ss = SpreadsheetApp.getActiveSpreadsheet(), u = invUserFor_(ss, p.ikey, p.pin);
    if (!u.ok) return json_(u);
    try { return json_(invoiceAppData_(ss, u)); } catch (err) { return json_({ ok: false, error: String(err) }); }
  }
  if (p.action === "fleet") {   // the controller page – reports how long the server took (ms) so speed can be checked
    const t0 = Date.now(), key = readyKey_("fl", p.ckey), hit = cacheGet_(key);
    if (hit) return jsonText_(hit.replace(/\}$/, ',"ms":' + (Date.now() - t0) + ',"ready":true}'));
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const login = loginFor_(ss, p.ckey);
    if (!login) return json_({ ok: false, error: "bad controller key" });
    try {
      const o = controllerData_(ss, login); o.builtAt = new Date().toISOString();
      cachePut_(key, JSON.stringify(o)); rememberKey_(p.ckey);
      o.ms = Date.now() - t0; return json_(o);
    } catch (err) { return json_({ ok: false, error: String(err) }); }
  }
  // vehicle list for the phone apps: straight from the Fleet tab, so a vehicle added there shows on the phones
  if (p.action === "vehicles") {
    if (p.key !== APP_KEY) return json_({ ok: false, error: "bad key" });
    const vkey = readyKey_("vh", ""), vhit = cacheGet_(vkey);
    if (vhit) return jsonText_(vhit);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const list = uniqueFleet_(table_(ss, "Fleet").rows).filter(function (r) {
      return String(r["Matrícula"] || "").trim() && String(r["Active"]).trim().toLowerCase() !== "no";
    }).map(function (r) {
      const o = { reg: prettyReg_(r["Matrícula"]), make: String(r["Make"] || "").trim(), site: String(r["Site"] || "").trim() || "Other" };
      const iv = num_(r["Service every (km)"]), last = num_(r["Last service km"]) || num_(r["Schedule last service km"]),
        next = num_(r["Next service km"]) || num_(r["Schedule next service km"]);
      if (iv) o.interval = iv; if (last) o.lastKm = last; if (next) o.next = next;
      return o;
    });
    const vout = JSON.stringify({ ok: true, vehicles: list }); cachePut_(vkey, vout);
    return jsonText_(vout);
  }
  if (p.action === "fleet") {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const login = loginFor_(ss, p.ckey);
    if (!login) return json_({ ok: false, error: "bad controller key" });
    try { return json_(controllerData_(ss, login)); } catch (err) { return json_({ ok: false, error: String(err) }); }
  }
  if (p.action === "report" && p.format !== "pdf") {   // speed: reports are kept ready-made too (until the data changes)
    const rk = reportKey_(p), rh = cacheGet_(rk);
    if (rh) return jsonText_(rh);
    try { const o = printables_(SpreadsheetApp.getActiveSpreadsheet(), p), t = JSON.stringify(o); if (o.ok) cachePut_(rk, t); return jsonText_(t); }
    catch (err) { return json_({ ok: false, error: String(err) }); }
  }
  if (["report", "checksheet", "vchecks", "ledger", "checkrow"].indexOf(p.action) >= 0) {
    try { return json_(printables_(SpreadsheetApp.getActiveSpreadsheet(), p)); } catch (err) { return json_({ ok: false, error: String(err) }); }
  }
  if (p.action === "accounts") {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    ensureAccounts_(ss);
    if (!accountsOk_(ss, p.akey)) return json_({ ok: false, error: "bad accounts key" });
    try { return json_(accountsData_(ss)); } catch (err) { return json_({ ok: false, error: String(err) }); }
  }
  return json_({ ok: true, app: "vehicle-check", time: new Date().toISOString() });
}

function doPost(e) {
  try { return doPostMain_(e); } finally { dataChanged_(); }   // speed: the ready-made copies are now out of date
}
function doPostMain_(e) {
  let body;
  try { body = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false, error: "bad json" }); }
  if (body.key !== APP_KEY) return json_({ ok: false, error: "bad key" });
  if (body.kind === "work") {   // controller page: work done, parts, costs
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const login = loginFor_(ss, body.ckey);
    if (!login) return json_({ ok: false, error: "bad controller key" });
    if (!body.id || !body.row || !body.row["Matrícula"]) return json_({ ok: false, error: "bad payload" });
    if (!login.all) {
      const fv = fleetState_(ss).byReg[normReg_(body.row["Matrícula"])];
      if (!fv || !canSee_(login, fv.site)) return json_({ ok: false, error: "This vehicle is not in your group" });
    }
    const lk = LockService.getScriptLock(); lk.waitLock(30000);
    try { return json_(saveWork_(ss, body)); } catch (err) { return json_({ ok: false, error: String(err) }); } finally { lk.releaseLock(); }
  }
  if (/^w(work|status|op|fault)$/.test(body.kind || "")) {   // the workshop app
    const ss = SpreadsheetApp.getActiveSpreadsheet(), w = workshopFor_(ss, body.wkey, body.pin);
    if (!w.ok) return json_(w);
    const lk = LockService.getScriptLock(); lk.waitLock(30000);
    try { return json_(saveWorkshop_(ss, body, w)); } catch (err) { return json_({ ok: false, error: String(err) }); } finally { lk.releaseLock(); }
  }
  if (body.kind === "iread" || body.kind === "isave") {   // the invoice app
    const ss = SpreadsheetApp.getActiveSpreadsheet(), u = invUserFor_(ss, body.ikey, body.pin);
    if (!u.ok) return json_(u);
    if (body.kind === "iread") { try { return json_(readInvoice_(ss, body, u)); } catch (err) { return json_({ ok: false, error: String(err) }); } }
    const lk = LockService.getScriptLock(); lk.waitLock(30000);
    try { return json_(saveInvoice_(ss, body, u)); } catch (err) { return json_({ ok: false, error: String(err) }); } finally { lk.releaseLock(); }
  }
  if (body.kind === "checkedit") {   // controller page: correct a driver checklist and add notes
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const login = loginFor_(ss, body.ckey);
    if (!login) return json_({ ok: false, error: "bad controller key" });
    const lk = LockService.getScriptLock(); lk.waitLock(30000);
    try { return json_(saveCheckEdit_(ss, body, login)); } catch (err) { return json_({ ok: false, error: String(err) }); } finally { lk.releaseLock(); }
  }
  if (body.kind === "opstatus") {   // controller page: operational / not operational / automatic
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const login = loginFor_(ss, body.ckey);
    if (!login) return json_({ ok: false, error: "bad controller key" });
    const lk = LockService.getScriptLock(); lk.waitLock(30000);
    try { return json_(saveOpStatus_(ss, body, login)); } catch (err) { return json_({ ok: false, error: String(err) }); } finally { lk.releaseLock(); }
  }
  if (body.kind === "jobcost" || body.kind === "running") {   // accounts page
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    if (!accountsOk_(ss, body.akey)) return json_({ ok: false, error: "bad accounts key" });
    if (!body.id) return json_({ ok: false, error: "bad payload" });
    const lk = LockService.getScriptLock(); lk.waitLock(30000);
    try { return json_(body.kind === "jobcost" ? saveJobCost_(ss, body) : saveRunningCost_(ss, body)); }
    catch (err) { return json_({ ok: false, error: String(err) }); } finally { lk.releaseLock(); }
  }
  if (!body.id || !body.sheet || !body.row || !SHEETS[body.sheet]) return json_({ ok: false, error: "bad payload" });
  if ("Regular driver consulted" in body.row) { body.row["Regular driver"] = body.row["Regular driver consulted"]; delete body.row["Regular driver consulted"]; } // older phones

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sh = getSheet_(ss, body.sheet);
    const existing = findRow_(sh, body.id);
    // Already received? (the phone retries if the signal drops mid-send)
    if (existing && !body.edit) return json_({ ok: true, duplicate: true });

    const now = new Date();
    let old = null;
    if (existing) {
      old = readRow_(sh, existing);
      const sent = new Date(body.row["Submitted on phone"]);
      if (old["Submitted on phone"] instanceof Date && !isNaN(sent) && old["Submitted on phone"].getTime() === sent.getTime())
        return json_({ ok: true, duplicate: true }); // this exact edit was already saved
    }
    const row = Object.assign({ "Received": old ? old["Received"] : now }, body.row);

    // Photos → Drive (an edit adds to the same folder as the original check)
    const photos = body.photos || [];
    const byRef = {};
    let folder = old ? findPhotoFolder_(body.id) : null;
    if (photos.length) {
      folder = folder || photoFolder_(body.row["Matrícula"], body.row["Date"], body.id);
      photos.forEach(function (p) {
        const blob = Utilities.newBlob(Utilities.base64Decode(p.data), p.mime || "image/jpeg",
          (body.row["Date"] || "") + " " + (body.row["Matrícula"] || "") + " " + p.name + ".jpg");
        const file = folder.createFile(blob);
        (byRef[p.ref] = byRef[p.ref] || []).push(file.getUrl());
      });
      const n = countFiles_(folder);
      row["Photos"] = '=HYPERLINK("' + folder.getUrl() + '","' + n + ' photo' + (n > 1 ? "s" : "") + '")';
    } else if (!old) {
      row["Photos"] = "";
    } // edit without new photos: the existing Photos link is kept

    if (old) {
      row["Edits"] = (Number(old["Edits"]) || 0) + 1;
      row["Last edited"] = now;
      logEdit_(ss, body, old, row, now, photos.length);
      writeRow_(sh, existing, row);
      updateDefects_(ss, body, byRef, folder, now);
    } else {
      appendRow_(sh, row);
      // Defects → their own sheet so the workshop can track them
      if (body.defects && body.defects.length) {
        const dsh = getSheet_(ss, "Defects"), open = openDefectsByKey_(dsh);
        body.defects.forEach(function (d) {
          const link = photoLink_(byRef[d.ref], folder) || "";
          const same = open[defectKey_(d.row["Matrícula"], d.row["Item"])];
          if (same) { repeatDefect_(dsh, same, d.row, body.id, link); return; }   // still open from an earlier check: mark it reported again
          const r = Object.assign({ "Received": now }, d.row);
          r["Photo"] = link;
          appendRow_(dsh, r);
        });
      }
    }
    // Email the fleet controller (never stops the report being saved)
    try { notifyController_(ss, body, row, !!old, folder, byRef); } catch (mailErr) { console.warn("controller email failed: " + mailErr); }
    // WhatsApp the controller for every new vehicle check (never stops the report being saved)
    if (body.sheet === "Checklists" && !old) { try { whatsappCheck_(ss, body, row); } catch (waErr) { console.warn("whatsapp failed: " + waErr); } }
    // keep the Fleet tab's km / service figures current (never stops the report being saved)
    try { writeFleet_(ss, fleetState_(ss), true); } catch (fleetErr) { console.warn("fleet refresh failed: " + fleetErr); }
    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

// ---------------------------------------------------------------- sheet helpers
function getSheet_(ss, name) {
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    const headers = name === "Defects" ? DEFECT_HEADERS : name === "Edit Log" ? EDITLOG_HEADERS : ["Received", "Submission ID"];
    sh.getRange(1, 1, 1, headers.length).setValues([headers]);
    styleHeader_(sh, SHEETS[name].color);
    if (name === "Defects") defectsFormatting_(sh);
  }
  return sh;
}

function styleHeader_(sh, color) {
  sh.setFrozenRows(1);
  const r = sh.getRange(1, 1, 1, Math.max(sh.getLastColumn(), 1));
  r.setFontWeight("bold").setFontColor("#ffffff").setBackground(color).setWrap(true).setVerticalAlignment("middle");
  sh.setRowHeight(1, 42);
}

function headers_(sh) {
  const lc = sh.getLastColumn();
  return lc ? sh.getRange(1, 1, 1, lc).getValues()[0].map(String) : [];
}

function findRow_(sh, id) {
  const h = headers_(sh), col = (h.indexOf("Submission ID") >= 0 ? h.indexOf("Submission ID") : h.indexOf("Work ID")) + 1;
  if (!col || sh.getLastRow() < 2) return 0;
  const c = sh.getRange(2, col, sh.getLastRow() - 1, 1).createTextFinder(id).matchEntireCell(true).findNext();
  return c ? c.getRow() : 0;
}

function readRow_(sh, r) {
  const h = headers_(sh), rg = sh.getRange(r, 1, 1, h.length), v = rg.getValues()[0], f = rg.getFormulas()[0], o = {};
  h.forEach(function (k, i) { o[k] = f[i] || v[i]; });
  return o;
}

// Adds any new column headers the row needs (so new checklist items need no script change).
function ensureHeaders_(sh, obj) {
  let h = headers_(sh);
  const missing = Object.keys(obj).filter(function (k) { return h.indexOf(k) < 0; });
  if (missing.length) {
    sh.getRange(1, h.length + 1, 1, missing.length).setValues([missing]);
    h = h.concat(missing);
    styleHeader_(sh, (SHEETS[sh.getName()] || { color: "#1e8e4e" }).color);
  }
  return h;
}

// Writes an object as a new row, matching by column header.
/** Tyre lines from a supervisor service record: "Tyre Front left: New – 265/65R17 Bridgestone". */
/** "Other – after an accident" when the phone chose Other and said what it was. */
function typeTxt_(row, key) {
  const v = String(row[key] || ""), o = String(row[key + " – other"] || "").trim();
  return o ? (v || "Other") + " – " + o : v;
}

function tyreLines_(s) {
  return Object.keys(s).filter(function (k) { return /^Tyre [^–]+$/.test(k) && String(s[k] || "").trim(); })
    .map(function (k) { const d = String(s[k + " – size & brand"] || "").trim(); return k + ": " + s[k] + (d ? " – " + d : ""); });
}

function appendRow_(sh, obj) {
  const h = ensureHeaders_(sh, obj);
  const vals = h.map(function (k) { return k in obj ? toCell_(k, obj[k]) : ""; });
  sh.appendRow(vals);
  formatRow_(sh, sh.getLastRow(), h, vals, obj);
}

// Overwrites an existing row; columns not in obj keep what is there (e.g. notes the office added).
function writeRow_(sh, r, obj) {
  const h = ensureHeaders_(sh, obj), cur = readRow_(sh, r);
  const vals = h.map(function (k) { return k in obj ? toCell_(k, obj[k]) : (cur[k] === undefined ? "" : cur[k]); });
  const rg = sh.getRange(r, 1, 1, h.length);
  rg.setValues([vals]);
  rg.setBackground(null).setFontColor(null).setFontWeight("normal");
  formatRow_(sh, r, h, vals, Object.assign({}, cur, obj));
}

function formatRow_(sh, r, h, vals, obj) {
  h.forEach(function (k, i) {
    if (vals[i] instanceof Date) sh.getRange(r, i + 1).setNumberFormat(/^(Received|Submitted on phone|Last edited|Edited on|Closed on)$/.test(k) ? "dd/mm/yyyy hh:mm" : "dd/mm/yyyy");
  });
  const ri = h.indexOf("Result");
  if (ri >= 0 && obj["Result"]) sh.getRange(r, ri + 1).setBackground(obj["Result"] === "ALL OK" ? "#e3f5ea" : "#fdeaea").setFontWeight("bold");
  const wi = h.indexOf("Warnings");
  if (wi >= 0 && obj["Warnings"]) sh.getRange(r, wi + 1).setBackground("#fff4df");
  const ei = h.indexOf("Edits");
  if (ei >= 0 && Number(obj["Edits"]) > 0) sh.getRange(r, ei + 1).setBackground("#e8f0fe").setFontWeight("bold");
  if (sh.getName() === "Edit Log") { sh.getRange(r, h.indexOf("Changes") + 1).setWrap(true); return; }
  h.forEach(function (k, i) { if (vals[i] === "X" || (vals[i] === "Yes" && /damage|Noises|other fault/i.test(k)) || (vals[i] === "No" && /^(Vehicle starts|Running well)$/.test(k))) sh.getRange(r, i + 1).setBackground("#fdeaea").setFontColor("#c62828").setFontWeight("bold"); });
}

function photoLink_(links, folder) {
  if (!links || !links.length) return null;
  return '=HYPERLINK("' + (links.length === 1 ? links[0] : folder.getUrl()) + '","View ' + (links.length === 1 ? "photo" : links.length + " photos") + '")';
}

// Edit: update this check's defect rows, keeping the workshop's Status / Action taken.
// "Check type" of a quick fault report from the driver app (saved on the Checklists tab so it flags faults like a check)
const FAULT_REPORT = "Fault report";

/** The km in a driver's "Next service due" entry ("223000", "175 716 km", "119,000 / June 26"); 0 if none. */
function nextDueKm_(x) {
  const m = String(x === null || x === undefined ? "" : x).match(/\d{1,3}(?:[ ,.\u00a0]\d{3})+|\d{4,7}/);
  const n = m ? Number(m[0].replace(/\D/g, "")) : 0;
  return n >= 1000 ? n : 0;
}

// ---- the same fault reported on a later check is one fault, not two
// Defects tab extra columns: "Times reported", "Last reported", "Latest report", "Also reported in" (submission IDs)
function defectKey_(reg, item) { return normReg_(reg) + "|" + String(item || "").trim().toLowerCase(); }
function alsoIds_(v) { return String(v || "").split(/[\s,]+/).filter(String); }
function openDefectsByKey_(dsh) {
  const t = table_(dsh.getParent ? dsh.getParent() : SpreadsheetApp.getActiveSpreadsheet(), dsh.getName()), o = {};
  t.rows.forEach(function (d) { if (String(d["Status"]) !== "Closed") o[defectKey_(d["Matrícula"], d["Item"])] = d; });
  return o;
}
function repeatDefect_(dsh, d, row, sid, link) {
  const ids = alsoIds_(d["Also reported in"]);
  if (ids.indexOf(sid) < 0) ids.push(sid);
  const upd = { "Times reported": ids.length + 1, "Last reported": row["Date"] || new Date(), "Also reported in": ids.join(", ") };
  if (String(row["Problem"] || "").trim() && String(row["Problem"]).trim() !== String(d["Problem"] || "").trim()) upd["Latest report"] = row["Problem"];
  if (row["Km"]) upd["Km"] = row["Km"];
  if (link && !String(d["Photo"] || "").trim()) upd["Photo"] = link;
  writeRow_(dsh, d._r, upd);
}

function updateDefects_(ss, body, byRef, folder, now) {
  const dsh = getSheet_(ss, "Defects"), h = headers_(dsh);
  const idCol = h.indexOf("Submission ID"), itemCol = h.indexOf("Item"), alsoCol = h.indexOf("Also reported in");
  const rows = {}, repeats = {};
  if (dsh.getLastRow() > 1) {
    dsh.getRange(2, 1, dsh.getLastRow() - 1, h.length).getValues().forEach(function (v, i) {
      if (String(v[idCol]) === body.id) rows[v[itemCol]] = { r: i + 2, status: v[h.indexOf("Status")], action: v[h.indexOf("Action taken")] };
      else if (alsoCol >= 0 && alsoIds_(v[alsoCol]).indexOf(body.id) >= 0) repeats[v[itemCol]] = i + 2;   // this check repeated an older open fault
    });
  }
  const seen = {}, open = openDefectsByKey_(dsh);
  (body.defects || []).forEach(function (d) {
    const item = d.row["Item"], link = photoLink_(byRef[d.ref], folder);
    seen[item] = true;
    if (repeats[item] && !rows[item]) { const cur = readRow_(dsh, repeats[item]); cur._r = repeats[item]; repeatDefect_(dsh, cur, d.row, body.id, link); return; }
    if (!rows[item] && open[defectKey_(d.row["Matrícula"], item)]) { repeatDefect_(dsh, open[defectKey_(d.row["Matrícula"], item)], d.row, body.id, link); return; }
    if (rows[item]) {
      const r = Object.assign({}, d.row);
      delete r["Status"]; delete r["Action taken"]; delete r["Closed on"]; delete r["Received"];
      if (link) r["Photo"] = link;
      if (rows[item].status === "Closed" && rows[item].action === REMOVED_BY_EDIT) { r["Status"] = "Open"; r["Action taken"] = ""; r["Closed on"] = ""; }
      writeRow_(dsh, rows[item].r, r);
    } else {
      const r = Object.assign({ "Received": now }, d.row);
      r["Photo"] = link || "";
      appendRow_(dsh, r);
    }
  });
  Object.keys(rows).forEach(function (item) {
    if (!seen[item] && rows[item].status !== "Closed")
      writeRow_(dsh, rows[item].r, { "Status": "Closed", "Action taken": REMOVED_BY_EDIT, "Closed on": now });
  });
  // an edit took a repeated fault off this check: just drop this check from "Also reported in"
  Object.keys(repeats).forEach(function (item) {
    if (seen[item]) return;
    const cur = readRow_(dsh, repeats[item]), ids = alsoIds_(cur["Also reported in"]).filter(function (x) { return x !== body.id; });
    writeRow_(dsh, repeats[item], ids.length ? { "Also reported in": ids.join(", "), "Times reported": ids.length + 1 }
      : { "Also reported in": "", "Times reported": "", "Last reported": "", "Latest report": "" });
  });
}

function logEdit_(ss, body, old, row, now, photosAdded) {
  const tz = ss.getSpreadsheetTimeZone();
  const show = function (k, v) {
    if (v instanceof Date) return Utilities.formatDate(v, tz, /Submitted|Received|edited/i.test(k) ? "dd/MM/yyyy HH:mm" : "dd/MM/yyyy");
    return v === null || v === undefined ? "" : String(v);
  };
  const changes = [];
  Object.keys(body.row).forEach(function (k) {
    if (/^(Submitted on phone|App language|Submission ID)$/.test(k)) return;
    const a = show(k, old[k]), b = show(k, toCell_(k, body.row[k])).replace(/^'/, "");
    if (a !== b) changes.push(k + ": " + (a || "(blank)") + " → " + (b || "(blank)"));
  });
  appendRow_(getSheet_(ss, "Edit Log"), {
    "Edited on": now, "Submission ID": body.id, "Sheet": body.sheet, "Vehicle": body.row["Vehicle"], "Matrícula": body.row["Matrícula"],
    "Edit no.": row["Edits"], "Changes": changes.length ? changes.join("\n") : "(no field changes)", "Photos added": photosAdded || ""
  });
}

function findPhotoFolder_(id) {
  const it = DriveApp.searchFolders('title contains "' + id + '" and trashed = false');
  return it.hasNext() ? it.next() : null;
}
function countFiles_(folder) {
  let n = 0; const it = folder.getFiles();
  while (it.hasNext()) { it.next(); n++; }
  return n;
}

function toCell_(key, v) {
  if (v === null || v === undefined) return "";
  if (typeof v === "string") {
    let m = v.match(/^(\d{4})-(\d{2})-(\d{2})$/);
    if (m) return new Date(+m[1], +m[2] - 1, +m[3]);
    if (/^\d{4}-\d{2}-\d{2}T/.test(v)) { const d = new Date(v); if (!isNaN(d)) return d; }
    if (/^[=+\-@]/.test(v) && v.indexOf("=HYPERLINK(") !== 0) return "'" + v; // never let typed text become a formula
  }
  return v;
}

function defectsFormatting_(sh) {
  const statusCol = DEFECT_HEADERS.indexOf("Status") + 1;
  const range = sh.getRange(2, statusCol, sh.getMaxRows() - 1, 1);
  range.setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(["Open", "In progress", "Closed"], true).build());
  const rules = sh.getConditionalFormatRules();
  rules.push(SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo("Open").setBackground("#fdeaea").setFontColor("#c62828").setRanges([range]).build());
  rules.push(SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo("In progress").setBackground("#fff4df").setFontColor("#b26a00").setRanges([range]).build());
  rules.push(SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo("Closed").setBackground("#e3f5ea").setFontColor("#1e8e4e").setRanges([range]).build());
  sh.setConditionalFormatRules(rules);
}

function photoFolder_(matricula, date, id) {
  const props = PropertiesService.getScriptProperties();
  let root;
  const rid = props.getProperty("PHOTO_FOLDER_ID");
  if (rid) { try { root = DriveApp.getFolderById(rid); } catch (e) { root = null; } }
  if (!root) { root = DriveApp.createFolder(PHOTO_FOLDER_NAME); props.setProperty("PHOTO_FOLDER_ID", root.getId()); }
  const vname = String(matricula || "UNKNOWN").toUpperCase();
  const it = root.getFoldersByName(vname);
  const vf = it.hasNext() ? it.next() : root.createFolder(vname);
  return vf.createFolder((date || "") + " " + id);
}

function jsonText_(t) { return ContentService.createTextOutput(t).setMimeType(ContentService.MimeType.JSON); }

// ---------------------------------------------------------------- ready-made copies (speed)
// The controller data and the phones' vehicle list are built once and kept for up to 30 minutes in Google's cache.
// Any save (doPost) or any edit typed into the Sheet (onEdit) changes the data version, so the old copies are no longer used.
// warmReadyCopies runs every 10 minutes and rebuilds missing copies, so they are usually ready before anyone asks.
const READY_TTL_ = 1800;   // seconds
function dataVer_() { return PropertiesService.getScriptProperties().getProperty("DATA_VERSION") || "0"; }
function dataChanged_() { try { PropertiesService.getScriptProperties().setProperty("DATA_VERSION", String(Date.now())); } catch (e) {} }
function onEdit(e) { dataChanged_(); }   // someone typed in the Sheet
function readyKey_(kind, secret) {
  const day = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyyMMdd");   // "days to go" etc. change at midnight
  const h = secret ? Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_1, String(secret))).slice(0, 16) : "all";
  return kind + ":" + h + ":" + dataVer_() + ":" + day + ":r46";   // r42: bump when report layouts change, so old ready-made copies are not served
}
function cachePut_(key, str) {   // a cache value is limited to 100 KB, so long text is stored in pieces
  try {
    const n = Math.ceil(str.length / 40000), o = {};
    for (let i = 0; i < n; i++) o[key + "#" + i] = str.substr(i * 40000, 40000);
    o[key] = String(n);
    CacheService.getScriptCache().putAll(o, READY_TTL_);
  } catch (e) { console.warn("cache put failed: " + e); }
}
function cacheGet_(key) {
  try {
    const c = CacheService.getScriptCache(), n = Number(c.get(key) || 0); if (!n) return null;
    const ks = []; for (let i = 0; i < n; i++) ks.push(key + "#" + i);
    const got = c.getAll(ks); let out = "";
    for (let i = 0; i < n; i++) { if (got[ks[i]] == null) return null; out += got[ks[i]]; }
    return out;
  } catch (e) { return null; }
}
/** Controller keys that have been used, so the 10-minute job knows which copies to rebuild. */
function rememberKey_(ckey) {
  const props = PropertiesService.getScriptProperties();
  let keys = []; try { keys = JSON.parse(props.getProperty("READY_KEYS") || "[]"); } catch (e) {}
  if (keys.indexOf(String(ckey)) < 0) { keys.push(String(ckey)); props.setProperty("READY_KEYS", JSON.stringify(keys.slice(-20))); }
}
/** Run once from the editor (or the Vehicle Check menu): starts the 10-minute rebuild. Started from the editor so it always runs the latest saved code. */
function startReadyCopies() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === "warmReadyCopies") ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger("warmReadyCopies").timeBased().everyMinutes(10).create();
  return "started";
}
/** Ready-made reports: one per login, report, group, year and vehicle, as the Reports tab asks for them. */
function reportKey_(p) { return readyKey_("rp", p.ckey || p.akey) + "|" + [p.tab || 1, p.group || "", p.year || "", p.reg || ""].join("|"); }
/** The fleet worked out once per run and shared by every report built in that run. */
function reportState_(ss) {
  if (READ_MEMO_) return READ_MEMO_.rstate || (READ_MEMO_.rstate = enrichState_(ss, fleetState_(ss)));
  return enrichState_(ss, fleetState_(ss));
}
/** The reports a login usually opens: tabs 1, 2, 3 and 5 (this year, all vehicles) for each group it can choose. */
function warmReports_(ss, k, login) {
  const groups = login.all ? [ALL_GROUPS_].concat(login.groups) : login.groups.slice(0, 1);
  let n = 0;
  groups.forEach(function (g) {
    [{ tab: "1" }, { tab: "2" }, { tab: "3" }, { tab: "5", year: String(new Date().getFullYear()), reg: "" }].forEach(function (t) {
      const p = Object.assign({ action: "report", ckey: k, group: g }, t), rk = reportKey_(p);
      if (cacheGet_(rk)) return;
      try { const o = printables_(ss, p); if (o.ok) { cachePut_(rk, JSON.stringify(o)); n++; } } catch (e) { console.warn(e); }
    });
  });
  return n;
}
/** Every 10 minutes: rebuild any ready-made copy that is missing or out of date. Cheap when nothing has changed. */
function warmReadyCopies() {
  const props = PropertiesService.getScriptProperties();
  let keys = []; try { keys = JSON.parse(props.getProperty("READY_KEYS") || "[]"); } catch (e) {}
  const todo = keys.filter(function (k) { return !cacheGet_(readyKey_("fl", k)); });
  const rtodo = keys.filter(function (k) { return !CacheService.getScriptCache().get("rpdone:" + readyKey_("rp", k)); });
  const vkey = readyKey_("vh", ""), needV = !cacheGet_(vkey);
  const wfk = readyKey_("wf", ""), needW = !!SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Workshops") && !cacheGet_(wfk);
  if (!todo.length && !rtodo.length && !needV && !needW) return "all ready";
  READ_MEMO_ = {};   // read each tab once for all the copies
  const ss = SpreadsheetApp.getActiveSpreadsheet(), keep = keys.slice();
  todo.forEach(function (k) {
    const key = readyKey_("fl", k), login = loginFor_(ss, k);
    if (!login) { keep.splice(keep.indexOf(k), 1); return; }   // key no longer valid – forget it
    try { const o = controllerData_(ss, login); o.builtAt = new Date().toISOString(); cachePut_(key, JSON.stringify(o)); } catch (e) { console.warn(e); }
  });
  let reps = 0;
  rtodo.forEach(function (k) {
    if (keep.indexOf(k) < 0) return;
    const login = loginFor_(ss, k); if (!login) return;
    reps += warmReports_(ss, k, login);
    CacheService.getScriptCache().put("rpdone:" + readyKey_("rp", k), "1", READY_TTL_);
  });
  if (keep.length !== keys.length) props.setProperty("READY_KEYS", JSON.stringify(keep));
  if (needV) doGet({ parameter: { action: "vehicles", key: APP_KEY } });
  if (needW) { try { cachePut_(wfk, JSON.stringify(workshopData_(ss))); } catch (e) { console.warn(e); } }   // workshop app list
  READ_MEMO_ = null;
  return "rebuilt " + todo.length + " + " + reps + " reports" + (needV ? " + vehicles" : "");
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

// ---------------------------------------------------------------- menu + one-time setup
function onOpen() {
  SpreadsheetApp.getUi().createMenu("Vehicle Check")
    .addItem("Email me an Excel copy now", "emailExcelCopy")
    .addItem("Send me an Excel copy every Monday", "scheduleWeeklyExcel")
    .addItem("Stop the weekly Excel email", "stopWeeklyExcel")
    .addSeparator()
    .addItem("Refresh Fleet & Dashboard now", "refreshFleet")
    .addItem("Send weekly reports now", "sendWeeklyReports")
    .addItem("Start weekly reports (Mondays) + daily refresh", "startWeeklyReports")
    .addItem("Stop weekly reports", "stopWeeklyReports")
    .addItem("Send the group PDFs (Tab 1 + 2) now", "sendGroupReports")
    .addSeparator()
    .addItem("Send the daily summary now", "sendDailySummary")
    .addItem("Send a daily summary preview to me only", "dailySummaryPreview")
    .addItem("Start the daily summary (every day 06:00)", "startDailySummary")
    .addItem("Stop the daily summary", "stopDailySummary")
    .addSeparator()
    .addItem("Send a test WhatsApp", "testWhatsApp")
    .addItem("Start the 10-minute speed-up job", "startReadyCopies")
    .addItem("Set up the Workshops tab (workshop app logins)", "setupWorkshops")
    .addItem("Set up daily email days & language (Supervisors tab)", "setupDailyGrid")
    .addItem("Preview today's daily emails (sent to you)", "dailySummaryPreview")
    .addItem("Send a test email", "sendTestEmail")
    .addItem("Preview the Today-screen email (sent to you)", "todayEmailPreview")
    .addItem("Set up the invoice app (Invoice users tab)", "setupInvoiceApp")
    .addItem("Preview today's invoice report (sent to you)", "invoiceReportPreview")
    .addSeparator()
    .addItem("Run setup again", "setup")
    .addToUi();
}

/** Run this once from the Apps Script editor (select "setup" ▸ Run). */
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  Object.keys(SHEETS).forEach(function (n) { getSheet_(ss, n); });
  const s1 = ss.getSheetByName("Sheet1");
  if (s1 && s1.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(s1);
  photoFolder_root_();
  setupFleet_(ss);
  refreshFleet();
  try { SpreadsheetApp.getUi().alert("Setup complete. Now deploy as a Web app (Deploy ▸ New deployment)."); } catch (e) { Logger.log("Setup complete."); }
}
function photoFolder_root_() {
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty("PHOTO_FOLDER_ID")) props.setProperty("PHOTO_FOLDER_ID", DriveApp.createFolder(PHOTO_FOLDER_NAME).getId());
}

// ---------------------------------------------------------------- Excel copies
function emailExcelCopy() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const url = "https://docs.google.com/spreadsheets/d/" + ss.getId() + "/export?format=xlsx";
  const blob = UrlFetchApp.fetch(url, { headers: { Authorization: "Bearer " + ScriptApp.getOAuthToken() } })
    .getBlob().setName("Vehicle Checks " + Utilities.formatDate(new Date(), ss.getSpreadsheetTimeZone(), "yyyy-MM-dd") + ".xlsx");
  const to = Session.getEffectiveUser().getEmail();
  const defects = ss.getSheetByName("Defects");
  let open = 0;
  if (defects && defects.getLastRow() > 1) {
    const col = DEFECT_HEADERS.indexOf("Status") + 1;
    open = defects.getRange(2, col, defects.getLastRow() - 1, 1).getValues().filter(function (r) { return r[0] !== "Closed"; }).length;
  }
  sendMail_({ to: to, subject: "Vehicle checks – Excel copy (" + open + " open defects)",
    body: "Attached is the latest copy of the vehicle check database.\n\nLive sheet: " + ss.getUrl(), attachments: [blob] });
  try { SpreadsheetApp.getActive().toast("Excel copy emailed to " + to); } catch (e) {}
}
function scheduleWeeklyExcel() {
  stopWeeklyExcel();
  ScriptApp.newTrigger("emailExcelCopy").timeBased().onWeekDay(ScriptApp.WeekDay.MONDAY).atHour(7).create();
  try { SpreadsheetApp.getUi().alert("Done – you'll get an Excel copy every Monday around 07:00."); } catch (e) {}
}
function stopWeeklyExcel() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === "emailExcelCopy") ScriptApp.deleteTrigger(t); });
}

// =====================================================================================
//  FLEET MANAGEMENT
//  Tabs: Fleet (register) · Work Log · Parts Used · Supervisors · Settings · Dashboard
//  The controller records work from the PC page (controller/), drivers' checks come
//  from the phone app, and a weekly email goes to each site's supervisor.
// =====================================================================================

const FLEET_HEADERS = ["Matrícula", "Make", "Site", "Active", "Service every (km)", "Service every (months)",
  "Schedule last service km", "Schedule next service km",
  // ↓ filled in by the script – don't type in these columns
  "Last service date", "Last service km", "Next service km", "Next service date", "Km to service", "Service status",
  "Latest km", "Latest km date", "Last check date", "Inspection expires", "Imposto expires", "Insurance expires",
  "Open defects", "Notes"];
const FLEET_AUTO_FROM = "Last service date";
const WORK_HEADERS = ["Received", "Work ID", "Date", "Matrícula", "Vehicle", "Site", "Type", "Km", "Workshop",
  "Work done", "Parts", "Parts cost", "Labour cost", "Other cost", "Total cost", "Invoice no.", "Invoice",
  "Follow-up needed", "Defects closed", "Entered by", "Source", "Notes"];
const PARTS_HEADERS = ["Work ID", "Date", "Matrícula", "Site", "Part", "Part no.", "Qty", "Unit cost", "Line cost", "Workshop"];
const SUPERVISOR_HEADERS = ["Site", "Name", "Email", "Receives", "Active", "Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun", "Language", "Report"];
const WORK_TYPES = ["Service", "Repair", "Service + Repair", "Tyres", "Inspection", "Bodywork", "Other"];
const INVOICE_FOLDER_NAME = "Vehicle Invoices";
const DEFAULT_SETTINGS = [
  ["Controller key", "", "Typed once into the controller page on the PC. Change it here to lock out old PCs."],
  ["Email test mode", "YES", "YES = every report goes only to the test address below, marked with who it would have gone to. Set to NO to email the real supervisors."],
  ["Test emails go to", "", "Your address for test-mode emails."],
  ["Due soon (km)", 1000, "A service counts as 'due soon' within this many km."],
  ["Due soon (days)", 30, "…or within this many days of its date limit."],
  ["Expiry warning (days)", 30, "Documents expiring within this many days are listed."],
  ["Currency", "MZN", "Shown on costs."],
  ["Daily summary to", "rod@lbhmozambique.com, 27@dm27.com", "Gets the daily summary email every morning at 06:00 (Maputo time). Several addresses allowed, separated by commas. Not affected by Email test mode."],
  ["Copy of every email to", "", "A hidden copy (BCC) of every email the system sends goes here – e.g. fleet@yourcompany.com, so it shows in that mailbox. Blank = off."],
  ["Replies go to", "", "When someone replies to a system email, the reply goes to this address. Blank = the Google account that sends them."],
  ["Send emails from", "", "Emails show as from this address – it must be added in Gmail (Settings → Accounts and Import → Send mail as) of the Google account that runs the system. Blank = that Google account's own address."]
];
const FLEET_SEED = [
  ["ACI 668 MC", "Mazda BT50", "Maputo", "Yes", 7500, 6, 168216, 175716, ""],
  ["ACJ 204 MC", "Mazda BT50", "Maputo", "Yes", 7500, 6, 186932, 194432, ""],
  ["ADG 339 MC", "Mazda BT50", "Maputo", "Yes", 7500, 6, 221595, 229095, ""],
  ["ACG 006 MC", "Mazda BT50", "Maputo", "Yes", 10000, 6, 195069, 205069, ""],
  ["AMA 597 MC", "Hyundai i20", "Maputo", "Yes", 10000, 6, 6000, 16000, ""],
  ["AMA 594 MC", "Hyundai i20", "Maputo", "Yes", 10000, 6, 30000, 40000, ""],
  ["AFU 441 MP", "Toyota Corolla", "Maputo", "Yes", 10000, 6, 167495, 177495, ""],
  ["AJK 012 MP", "Isuzu Traga", "Maputo", "Yes", 10000, 6, 16032, 26032, ""],
  ["ADC 278 MP", "Hyundai H1", "Maputo", "Yes", 10000, 6, 108912, 118912, ""],
  ["AMZ 692 MC", "Hyundai Staria", "Maputo", "Yes", 10000, 6, 4787, 14787, ""],
  ["AMT 614 MC", "Mitsubishi Triton", "Maputo", "Yes", 10000, 6, 23540, 33540, ""],
  ["AMU 845 MC", "Mitsubishi Triton", "Maputo", "Yes", 10000, 6, 9272, 19272, ""],
  ["AMU 846 MC", "Mitsubishi Triton", "Nacala", "Yes", 10000, 6, 20550, 30550, ""],
  ["AFI 225 MC", "Nissan Xtrail", "Maputo", "Yes", 7500, 6, 175273, 182773, ""],
  ["AMS 766 MC", "Mahindra", "Maputo", "Yes", 5000, 6, 98950, 103950, ""],
  ["AIY 639 MC", "Land Cruiser", "Maputo", "Yes", 10000, 6, 67299, 77299, ""],
  ["ALL 515 MC", "Mazda BT50", "Beira", "Yes", 10000, 6, 70129, 80129, ""],
  ["ALL 520 MC", "Mazda BT50", "Beira", "Yes", 10000, 6, 71713, 81713, ""],
  ["ABT 039 MC", "Mazda BT50", "Beira", "Yes", 7500, 6, 164484, 171984, ""],
  ["AEZ 478 MP", "Nissan NP300 SC", "Beira", "Yes", 7500, 6, 148404, 155904, ""],
  ["AEZ 477 MP", "Nissan NP300 DC", "Beira", "Yes", 7500, 6, 213870, 221370, ""],
  ["ALW 807 MC", "Mazda BT50", "Nacala", "Yes", 10000, 6, 59960, 69960, ""],
  ["ALO 479 MC", "Mazda BT50", "Nacala", "Yes", 10000, 6, 68721, 88721, ""],
  ["AHT 582 MC", "Mazda BT50", "Nacala", "Yes", 7500, 6, 140329, 147829, ""],
  ["AFJ 088 MC", "Mazda BT50", "Nacala", "Yes", 7500, 6, 120226, 127726, ""],
  ["ABQ 407 MC", "Mazda BT50 SC", "Nacala", "Yes", 7500, 6, 169143, 176643, ""],
  ["AEE 689 MC", "Mazda BT50", "Nacala", "Yes", 7500, 6, 174720, 182220, ""],
  ["ALO 450 MC", "Mazda BT50", "Pemba", "Yes", 10000, 6, 74039, 84039, ""],
  ["AHT 584 MC", "Mazda BT50", "Pemba", "Yes", 7500, 6, 108961, 116461, ""],
  ["AGP 241 MP", "Nissan NP300 SC", "Pemba", "Yes", 10000, 6, 139068, 149068, ""],
  ["AGQ 507 MP", "Nissan NP300 SC", "Pemba", "Yes", 10000, 6, 55667, 65667, ""],
  ["ADP 554 MC", "Peugeot Partner", "SB2 Maputo", "Yes", 10000, 6, 138648, 148648, ""],
  ["AHF 992 MP", "Mercedes Sprinter", "SB2 Maputo", "Yes", 5000, 6, 360322, 365322, ""],
  ["AGF 189 MC", "Nissan Sunny", "SB2 Maputo", "Yes", 7500, 6, 106234, 113734, ""],
  ["ABX 554 MC", "Mazda BT50", "Maputo", "No", "", 6, "", "", "In Maputo service-report folder but not in the service schedule – set Active to Yes if it is in use"],
  ["ACE 205 MC", "Mazda BT50", "Maputo", "No", "", 6, "", "", "In Maputo service-report folder but not in the service schedule – set Active to Yes if it is in use"],
  ["ADQ 380 MC", "Mazda BT50", "Maputo", "No", "", 6, "", "", "In Maputo service-report folder but not in the service schedule – set Active to Yes if it is in use"]
];

// ---------------------------------------------------------------- small helpers
function normReg_(s) { return String(s || "").toUpperCase().replace(/[^A-Z0-9]/g, ""); }
function prettyReg_(s) {
  const k = normReg_(s), m = k.match(/^([A-Z]{3})(\d{3})([A-Z]{2})$/);
  return m ? m[1] + " " + m[2] + " " + m[3] : String(s || "").trim().toUpperCase();
}
function num_(v) {
  if (typeof v === "number") return v;
  const s = String(v || "").replace(/[^\d.\-]/g, "");
  return s ? Number(s) : null;
}
function asDate_(v) {
  if (v instanceof Date && !isNaN(v)) return v;
  const s = String(v || "");
  let m = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (m) return new Date(+m[1], +m[2] - 1, +m[3]);
  m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/);
  if (m) return new Date(+m[3], +m[2] - 1, +m[1]);
  return null;
}
function dayStart_(d) { const x = new Date(d); x.setHours(0, 0, 0, 0); return x; }
function addDays_(d, n) { const x = new Date(d); x.setDate(x.getDate() + n); return x; }
function addMonths_(d, n) { const x = new Date(d); x.setMonth(x.getMonth() + n); return x; }
function daysBetween_(a, b) { return Math.round((dayStart_(b) - dayStart_(a)) / 86400000); }
// speed: the spreadsheet's time zone is looked up once per run, not once per date (each lookup is a slow call to Google)
let TZ_ = null;
function tz_() { return TZ_ || (TZ_ = SpreadsheetApp.getActive().getSpreadsheetTimeZone()); }
function fmtDate_(d) { return d ? Utilities.formatDate(d, tz_(), "dd MMM yyyy") : ""; }
function fmtNum_(n) { return n === null || n === undefined || n === "" ? "" : Number(n).toLocaleString("en-GB", { maximumFractionDigits: 0 }); }
function esc_(s) { return String(s === null || s === undefined ? "" : s).replace(/[&<>"]/g, function (c) { return { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]; }); }

/** Reads a tab as objects keyed by header (plus _r = sheet row). Formulas are returned for HYPERLINK cells. */
// speed: during a read-only request each tab is read from Google once and reused (copies, so callers can't change the shared one)
let READ_MEMO_ = null;
function table_(ss, name) {
  if (READ_MEMO_) {
    const m = READ_MEMO_["t:" + name] || (READ_MEMO_["t:" + name] = tableRead_(ss, name));
    return { sh: m.sh, h: m.h.slice(), rows: m.rows.map(function (r) { return Object.assign({}, r); }) };
  }
  return tableRead_(ss, name);
}
function tableRead_(ss, name) {
  const sh = ss.getSheetByName(name);
  if (!sh || sh.getLastRow() < 2) return { sh: sh, h: sh ? headers_(sh) : [], rows: [] };
  const h = headers_(sh), rg = sh.getRange(2, 1, sh.getLastRow() - 1, h.length), v = rg.getValues();
  return { sh: sh, h: h, rows: v.map(function (r, i) { const o = { _r: i + 2 }; h.forEach(function (k, j) { o[k] = r[j]; }); return o; }) };
}

function settings_(ss) {
  if (READ_MEMO_) return Object.assign({}, READ_MEMO_.set || (READ_MEMO_.set = settingsRead_(ss)));
  return settingsRead_(ss);
}
function settingsRead_(ss) {
  const sh = ss.getSheetByName("Settings"), o = {};
  if (sh && sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(function (r) { o[String(r[0]).trim()] = r[1]; });
  DEFAULT_SETTINGS.forEach(function (d) { if (o[d[0]] === undefined || o[d[0]] === "") o[d[0]] = d[1]; });
  return o;
}

function newSheet_(ss, name, headers, color) {
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, headers.length).setValues([headers]);
    sh.getRange(1, 1, 1, headers.length).setFontWeight("bold").setFontColor("#ffffff").setBackground(color).setWrap(true).setVerticalAlignment("middle");
    sh.setFrozenRows(1);
    sh.setRowHeight(1, 42);
  }
  return sh;
}

// ---------------------------------------------------------------- setup of the fleet tabs
function setupFleet_(ss) {
  // Settings
  let st = ss.getSheetByName("Settings");
  if (!st) {
    st = newSheet_(ss, "Settings", ["Setting", "Value", "What it does"], "#5f6368");
    const rows = DEFAULT_SETTINGS.map(function (r) { return r.slice(); });
    rows[0][1] = Utilities.getUuid().replace(/-/g, "").slice(0, 10);
    rows[2][1] = Session.getEffectiveUser().getEmail();
    st.getRange(2, 1, rows.length, 3).setValues(rows);
    st.setColumnWidth(1, 200); st.setColumnWidth(2, 220); st.setColumnWidth(3, 520);
    st.getRange(2, 3, rows.length, 1).setWrap(true).setFontColor("#5d6b7a");
  }
  // Supervisors (dummy entries until the real ones are known)
  let sup = ss.getSheetByName("Supervisors");
  if (!sup) {
    sup = newSheet_(ss, "Supervisors", SUPERVISOR_HEADERS, "#5f6368");
    const sites = ["Maputo", "SB2 Maputo", "Beira", "Nacala", "Pemba"];
    const rows = sites.map(function (s) {
      const slug = s.toLowerCase().replace(/[^a-z0-9]+/g, ".");
      return [s, "Supervisor " + s + " (dummy)", slug + ".supervisor@example.com", "Own site", "Yes"];
    });
    rows.push(["All sites", "Fleet manager", Session.getEffectiveUser().getEmail(), "All sites", "Yes"]);
    sup.getRange(2, 1, rows.length, 5).setValues(rows);
    sup.getRange(2, 6, 200, 7).insertCheckboxes().setHorizontalAlignment("center");
    sup.getRange(2, 6, rows.length, 8).setValues(rows.map(function () { return [true, true, true, true, true, false, false, "English"]; }));
    sup.getRange(2, 13, 200, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(["English", "Português"], true).build());
    sup.getRange(2, 4, 200, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(["Own site", "All sites"], true).build());
    sup.getRange(2, 5, 200, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(["Yes", "No"], true).build());
    [120, 240, 280, 110, 70].forEach(function (w, i) { sup.setColumnWidth(i + 1, w); });
  }
  // Fleet register
  let fl = ss.getSheetByName("Fleet");
  if (!fl) {
    fl = newSheet_(ss, "Fleet", FLEET_HEADERS, "#0b3d5c");
    const auto = FLEET_HEADERS.indexOf(FLEET_AUTO_FROM) + 1;
    fl.getRange(1, auto, 1, FLEET_HEADERS.indexOf("Open defects") - auto + 2).setBackground("#5f6368");
    const rows = FLEET_SEED.map(function (r) {
      const o = {}; ["Matrícula", "Make", "Site", "Active", "Service every (km)", "Service every (months)", "Schedule last service km", "Schedule next service km", "Notes"]
        .forEach(function (k, i) { o[k] = r[i]; });
      return FLEET_HEADERS.map(function (k) { return k in o ? o[k] : ""; });
    });
    fl.getRange(2, 1, rows.length, FLEET_HEADERS.length).setValues(rows);
    fl.getRange(2, 4, 300, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(["Yes", "No"], true).build());
    fl.setFrozenColumns(1);
    fl.getRange(1, 1, 1, FLEET_HEADERS.length).setNote(null);
    fl.getRange(1, auto).setNote("Grey columns are filled in by the script from checks and work records. Edit the blue columns.");
  }
  // Work Log + Parts Used
  const wl = newSheet_(ss, "Work Log", WORK_HEADERS, "#1e8e4e");
  wl.getRange(2, WORK_HEADERS.indexOf("Type") + 1, 2000, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(WORK_TYPES, false).build());
  newSheet_(ss, "Parts Used", PARTS_HEADERS, "#1e8e4e");
  // Dashboard
  if (!ss.getSheetByName("Dashboard")) ss.insertSheet("Dashboard", 0);
}

// ---------------------------------------------------------------- the fleet picture
/** Works out everything about every vehicle from the register, checks, service records, work log and defects. */
/** Fleet rows with a registration, one row per vehicle: a registration typed in twice keeps its active row (or the first). */
function uniqueFleet_(rows) {
  const out = [], at = {};
  rows.forEach(function (v) {
    const k = normReg_(v["Matrícula"]); if (!k) return;
    const on = String(v["Active"] || "Yes").trim().toLowerCase() !== "no";
    if (!(k in at)) { at[k] = out.length; out.push(v); return; }
    const cur = out[at[k]];
    if (on && String(cur["Active"] || "Yes").trim().toLowerCase() === "no") out[at[k]] = v;   // the active copy wins
  });
  return out;
}

function fleetState_(ss) {
  const set = settings_(ss), today = dayStart_(new Date());
  const fleet = uniqueFleet_(table_(ss, "Fleet").rows);
  const byReg = {};
  fleet.forEach(function (v) {
    byReg[normReg_(v["Matrícula"])] = {
      row: v, reg: prettyReg_(v["Matrícula"]), make: v["Make"], site: String(v["Site"] || "").trim(),
      active: String(v["Active"] || "Yes").toLowerCase() !== "no",
      interval: num_(v["Service every (km)"]), months: num_(v["Service every (months)"]),
      baseKm: num_(v["Schedule last service km"]), baseNext: num_(v["Schedule next service km"]),
      services: [], kms: [], checks: [], work: [], defects: [], exp: {}
    };
  });
  const veh = function (reg) { return byReg[normReg_(reg)]; };
  table_(ss, "Checklists").rows.forEach(function (c) {
    const v = veh(c["Matrícula"]); if (!v) return;
    const d = asDate_(c["Date"]) || asDate_(c["Received"]), km = num_(c["Km"]);
    v.checks.push({ date: d, km: km, type: typeTxt_(c, "Check type"), result: c["Result"], starts: c["Vehicle starts"] || "", running: c["Running well"] || "",
      knowsWhy: c["Knows why it won't start"] || "", by: [c["Inspector"], c["Second person (lights)"]].filter(String).join(" / "), sid: String(c["Submission ID"] || ""),
      closed: String(c["Faults closed"] || "") });
    if (km) v.kms.push({ km: km, date: d });
    // "Next service due" written on the check – used only for vehicles with no service history or schedule
    const ns = nextDueKm_(c["Next service due"]);
    if (ns && (!v.checkNext || (d && (!v.checkNext.date || d >= v.checkNext.date)))) v.checkNext = { km: ns, date: d, atKm: km };
    ["Inspection expires", "Imposto expires", "Insurance expires"].forEach(function (k) {
      const e = asDate_(c[k]);
      if (e && d && (!v.exp[k] || d >= v.exp[k].from)) v.exp[k] = { date: e, from: d };
    });
  });
  table_(ss, "Service Records").rows.forEach(function (s) {
    const v = veh(s["Matrícula"]); if (!v) return;
    const d = asDate_(s["Date"]), km = num_(s["Km"]);
    if (isServiceJob_(s["Type of work"], true)) v.services.push({ date: d, km: km });   // repairs etc. don't restart the schedule
    if (km) v.kms.push({ km: km, date: d });
  });
  table_(ss, "Work Log").rows.forEach(function (w) {
    const v = veh(w["Matrícula"]); if (!v) return;
    const d = asDate_(w["Date"]), km = num_(w["Km"]);
    v.work.push({ date: d, km: km, type: w["Type"], total: num_(w["Total cost"]) || 0, row: w });
    if (isServiceJob_(w["Type"], false)) v.services.push({ date: d, km: km });
    if (km) v.kms.push({ km: km, date: d });
  });
  table_(ss, "Defects").rows.forEach(function (d) {
    const v = veh(d["Matrícula"]); if (!v) return;
    if (String(d["Status"]) !== "Closed") v.defects.push(d);
  });

  Object.keys(byReg).forEach(function (k) {
    const v = byReg[k];
    // latest km
    v.kms.sort(function (a, b) { return a.km - b.km; });
    const top = v.kms[v.kms.length - 1];
    v.latestKm = top ? top.km : v.baseKm;
    v.latestKmDate = top ? top.date : null;
    if (v.baseKm && (!v.latestKm || v.baseKm > v.latestKm)) { v.latestKm = v.baseKm; v.latestKmDate = null; }
    // last service: newest recorded service at/after the schedule's last service, else the schedule
    const svc = v.services.filter(function (s) { return s.km || s.date; })
      .sort(function (a, b) { return (a.km || 0) - (b.km || 0) || (a.date || 0) - (b.date || 0); });
    const last = svc.length ? svc[svc.length - 1] : null;
    if (last && last.km && (!v.baseKm || last.km >= v.baseKm)) {
      v.lastSvcKm = last.km; v.lastSvcDate = last.date;
      v.nextKm = v.interval ? last.km + v.interval : null;
    } else {
      v.lastSvcKm = v.baseKm;
      const same = svc.filter(function (s) { return s.km && v.baseKm && Math.abs(s.km - v.baseKm) < 300; }).pop();
      v.lastSvcDate = same ? same.date : null;
      v.nextKm = v.baseNext || (v.baseKm && v.interval ? v.baseKm + v.interval : null);
    }
    // no service recorded and no schedule (e.g. a vehicle just added to the Fleet tab): use the latest check's "Next service due"
    if (!v.nextKm && v.checkNext) {
      const cn = v.checkNext, ref = cn.atKm || v.latestKm || 0, iv = v.interval || 10000;
      if (!ref || (cn.km > ref - 2 * iv && cn.km < ref + 2 * iv)) { v.nextKm = cn.km; v.nextFromCheck = true; }
    }
    v.nextDate = v.lastSvcDate && v.months ? addMonths_(v.lastSvcDate, v.months) : null;
    v.kmTo = v.nextKm && v.latestKm ? v.nextKm - v.latestKm : null;
    v.daysTo = v.nextDate ? daysBetween_(today, v.nextDate) : null;
    if (v.kmTo === null && v.daysTo === null) v.status = "No data";
    else if ((v.kmTo !== null && v.kmTo < 0) || (v.daysTo !== null && v.daysTo < 0)) v.status = "OVERDUE";
    else if ((v.kmTo !== null && v.kmTo <= Number(set["Due soon (km)"])) || (v.daysTo !== null && v.daysTo <= Number(set["Due soon (days)"]))) v.status = "Due soon";
    else v.status = "OK";
    // why: which limit made it overdue / due soon (km, date or both), shown as e.g. "OVERDUE – date"
    const soonKm = Number(set["Due soon (km)"]), soonDays = Number(set["Due soon (days)"]);
    const byKm = v.kmTo !== null && (v.status === "OVERDUE" ? v.kmTo < 0 : v.kmTo <= soonKm);
    const byDate = v.daysTo !== null && (v.status === "OVERDUE" ? v.daysTo < 0 : v.daysTo <= soonDays);
    v.why = (v.status === "OVERDUE" || v.status === "Due soon") ? (byKm && byDate ? "km & date" : byKm ? "km" : byDate ? "date" : "") : "";
    v.label = v.status + (v.why ? " – " + v.why : "");
    v.checks.sort(function (a, b) { return (a.date || 0) - (b.date || 0); });
    // a driver's fault report flags problems like a check but is not the vehicle's check
    const realChecks = v.checks.filter(function (c) { return c.type !== FAULT_REPORT; });
    v.lastCheck = realChecks.length ? realChecks[realChecks.length - 1].date : null;
  });
  return { set: set, today: today, list: fleet.map(function (f) { return byReg[normReg_(f["Matrícula"])]; }), byReg: byReg };
}

/** Writes the grey (automatic) columns of the Fleet tab. */
function writeFleet_(ss, state, valuesOnly) {
  const sh = ss.getSheetByName("Fleet"); if (!sh || !state.list.length) return;
  const h = headers_(sh), from = h.indexOf(FLEET_AUTO_FROM), to = h.indexOf("Open defects");
  const vals = state.list.map(function (v) {
    const o = {
      "Last service date": v.lastSvcDate || "", "Last service km": v.lastSvcKm || "", "Next service km": v.nextKm || "",
      "Next service date": v.nextDate || "", "Km to service": v.kmTo === null ? "" : v.kmTo, "Service status": v.label,
      "Latest km": v.latestKm || "", "Latest km date": v.latestKmDate || "", "Last check date": v.lastCheck || "",
      "Inspection expires": v.exp["Inspection expires"] ? v.exp["Inspection expires"].date : "",
      "Imposto expires": v.exp["Imposto expires"] ? v.exp["Imposto expires"].date : "",
      "Insurance expires": v.exp["Insurance expires"] ? v.exp["Insurance expires"].date : "",
      "Open defects": v.defects.length || ""
    };
    return h.slice(from, to + 1).map(function (k) { return k in o ? o[k] : ""; });
  });
  const rows = state.list.map(function (v) { return v.row._r; });
  // rows are contiguous from 2 in normal use; write row by row only if not
  const contiguous = rows.every(function (r, i) { return r === rows[0] + i; });
  if (contiguous) sh.getRange(rows[0], from + 1, vals.length, vals[0].length).setValues(vals);
  else vals.forEach(function (r, i) { sh.getRange(rows[i], from + 1, 1, r.length).setValues([r]); });
  if (valuesOnly) return;
  ["Last service date", "Next service date", "Latest km date", "Last check date", "Inspection expires", "Imposto expires", "Insurance expires"]
    .forEach(function (k) { sh.getRange(2, h.indexOf(k) + 1, sh.getLastRow() - 1, 1).setNumberFormat("dd/mm/yyyy"); });
  ["Last service km", "Next service km", "Km to service", "Latest km", "Schedule last service km", "Schedule next service km", "Service every (km)"]
    .forEach(function (k) { sh.getRange(2, h.indexOf(k) + 1, sh.getLastRow() - 1, 1).setNumberFormat("#,##0"); });
  const stc = h.indexOf("Service status") + 1, rng = sh.getRange(2, stc, Math.max(sh.getLastRow() - 1, 1), 1);
  const rules = sh.getConditionalFormatRules().filter(function (r) {
    return !r.getRanges().some(function (x) { return x.getColumn() === stc; });
  });
  [["OVERDUE", "#fdeaea", "#c62828"], ["Due soon", "#fff4df", "#b26a00"], ["OK", "#e3f5ea", "#1e8e4e"]].forEach(function (c) {
    rules.push(SpreadsheetApp.newConditionalFormatRule().whenTextStartsWith(c[0]).setBackground(c[1]).setFontColor(c[2]).setBold(true).setRanges([rng]).build());
  });
  sh.setConditionalFormatRules(rules);
}

// ---------------------------------------------------------------- reports
/** Previous Monday–Sunday (the week the weekly checks are judged on). */
function lastWeek_(today) {
  const dow = (today.getDay() + 6) % 7;           // Monday = 0
  const thisMon = addDays_(dayStart_(today), -dow);
  return { from: addDays_(thisMon, -7), to: addDays_(thisMon, -1) };
}

/** Everything a report needs, for one site (or all sites when site is null). */
function buildReport_(state, site) {
  const set = state.set, today = state.today, wk = lastWeek_(today);
  const inSite = function (v) { return !site || v.site.toLowerCase() === String(site).toLowerCase(); };
  const vs = state.list.filter(function (v) { return v.active && inSite(v); });
  const r = { site: site || "All sites", week: wk, vehicles: vs.length, currency: set["Currency"] };
  const order = { "OVERDUE": 0, "Due soon": 1 };
  r.services = vs.filter(function (v) { return v.status === "OVERDUE" || v.status === "Due soon"; })
    .sort(function (a, b) { return order[a.status] - order[b.status] || (a.kmTo === null ? 1e9 : a.kmTo) - (b.kmTo === null ? 1e9 : b.kmTo); });
  r.missing = vs.filter(function (v) {
    return !v.checks.some(function (c) { return c.date && c.date >= wk.from && c.date < addDays_(wk.to, 1); });
  });
  r.defects = [];
  vs.forEach(function (v) {
    v.defects.forEach(function (d) {
      const dd = asDate_(d["Date"]) || asDate_(d["Received"]);
      r.defects.push({ v: v, date: dd, item: d["Item"], problem: d["Problem"], status: d["Status"] || "Open", by: d["Reported by"], age: dd ? daysBetween_(dd, today) : null });
    });
  });
  r.defects.sort(function (a, b) { return (b.age || 0) - (a.age || 0); });
  r.expiry = [];
  const warn = Number(set["Expiry warning (days)"]);
  vs.forEach(function (v) {
    ["Inspection expires", "Imposto expires", "Insurance expires"].forEach(function (k) {
      if (!v.exp[k]) return;
      const left = daysBetween_(today, v.exp[k].date);
      if (left <= warn) r.expiry.push({ v: v, doc: k.replace(" expires", ""), date: v.exp[k].date, left: left });
    });
  });
  r.expiry.sort(function (a, b) { return a.left - b.left; });
  // costs
  const mStart = new Date(today.getFullYear(), today.getMonth(), 1), pmStart = new Date(today.getFullYear(), today.getMonth() - 1, 1),
    yStart = new Date(today.getFullYear(), 0, 1);
  r.costs = vs.map(function (v) {
    const c = { v: v, month: 0, lastMonth: 0, ytd: 0, jobs: 0 };
    v.work.forEach(function (w) {
      if (!w.date) return;
      if (w.date >= mStart) c.month += w.total;
      else if (w.date >= pmStart) c.lastMonth += w.total;
      if (w.date >= yStart) { c.ytd += w.total; c.jobs++; }
    });
    return c;
  }).filter(function (c) { return c.ytd || c.lastMonth; }).sort(function (a, b) { return b.ytd - a.ytd; });
  r.totals = r.costs.reduce(function (t, c) { t.month += c.month; t.lastMonth += c.lastMonth; t.ytd += c.ytd; return t; }, { month: 0, lastMonth: 0, ytd: 0 });
  r.work = [];
  vs.forEach(function (v) { v.work.forEach(function (w) { if (w.date && w.date >= wk.from && w.date < addDays_(wk.to, 1)) r.work.push({ v: v, w: w }); }); });
  r.work.sort(function (a, b) { return a.w.date - b.w.date; });
  r.overdue = r.services.filter(function (v) { return v.status === "OVERDUE"; }).length;
  return r;
}

/** Rebuilds the Dashboard tab and the automatic Fleet columns. Run from the menu or the daily trigger. */
function refreshFleet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const state = fleetState_(ss);
  writeFleet_(ss, state);
  writeDashboard_(ss, buildReport_(state, null));
  try { ss.toast("Fleet and Dashboard updated"); } catch (e) {}
  return state;
}

function writeDashboard_(ss, r) {
  let sh = ss.getSheetByName("Dashboard") || ss.insertSheet("Dashboard", 0);
  sh.clear(); sh.clearConditionalFormatRules();
  sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns()).setFontFamily("Arial").setVerticalAlignment("top");
  let row = 1;
  const title = function (t, color, note) {
    row++;
    sh.getRange(row, 1, 1, 8).merge().setValue(t).setFontWeight("bold").setFontSize(12).setFontColor("#ffffff").setBackground(color);
    row++;
    if (note) { sh.getRange(row, 1, 1, 8).merge().setValue(note).setFontColor("#5d6b7a").setFontStyle("italic"); row++; }
  };
  const table = function (head, rows, empty) {
    sh.getRange(row, 1, 1, head.length).setValues([head]).setFontWeight("bold").setBackground("#e6eef4");
    row++;
    if (!rows.length) { sh.getRange(row, 1).setValue(empty).setFontColor("#1e8e4e"); row++; return; }
    sh.getRange(row, 1, rows.length, head.length).setValues(rows).setWrap(true);
    const start = row; row += rows.length; return start;
  };
  sh.getRange(1, 1, 1, 8).merge().setValue("FLEET DASHBOARD – updated " + Utilities.formatDate(new Date(), ss.getSpreadsheetTimeZone(), "dd MMM yyyy HH:mm"))
    .setFontSize(15).setFontWeight("bold").setFontColor("#0b3d5c");
  row = 2;
  sh.getRange(row, 1, 1, 8).merge().setValue(
    r.vehicles + " active vehicles · " + r.overdue + " services overdue · " + (r.services.length - r.overdue) + " due soon · " +
    r.missing.length + " weekly checks missing (" + fmtDate_(r.week.from) + "–" + fmtDate_(r.week.to) + ") · " +
    r.defects.length + " open defects · spend this month " + fmtNum_(r.totals.month) + " " + r.currency).setFontWeight("bold");

  title("SERVICES OVERDUE / DUE SOON", "#c62828");
  let s = table_rows_services_(r);
  const sStart = table(["Site", "Matrícula", "Make", "Status", "Latest km", "Next service km", "Km to go", "Next service date"], s, "No services due ✓");
  if (sStart) s.forEach(function (x, i) { sh.getRange(sStart + i, 4).setFontColor(String(x[3]).indexOf("OVERDUE") === 0 ? "#c62828" : "#b26a00").setFontWeight("bold"); });

  title("WEEKLY CHECKS NOT DONE – " + fmtDate_(r.week.from) + " to " + fmtDate_(r.week.to), "#b26a00");
  table(["Site", "Matrícula", "Make", "Last check", "Days since"], r.missing.map(function (v) {
    return [v.site, v.reg, v.make, v.lastCheck || "never", v.lastCheck ? daysBetween_(v.lastCheck, new Date()) : ""];
  }), "Every active vehicle was checked ✓");

  title("WORK NEEDED – open defects and follow-ups", "#0b3d5c");
  table(["Site", "Matrícula", "Reported", "Item", "Problem", "Status", "Days open", "Reported by"], r.defects.map(function (d) {
    return [d.v.site, d.v.reg, d.date || "", d.item, d.problem, d.status, d.age, d.by];
  }), "No open defects ✓");

  title("DOCUMENTS EXPIRING", "#6a1b9a", "From the latest vehicle check. Blank if drivers haven't entered the dates.");
  table(["Site", "Matrícula", "Document", "Expires", "Days left"], r.expiry.map(function (e) {
    return [e.v.site, e.v.reg, e.doc, e.date, e.left < 0 ? "EXPIRED" : e.left];
  }), "Nothing expiring ✓");

  title("COSTS (" + r.currency + ")", "#1e8e4e");
  const cStart = table(["Site", "Matrícula", "Make", "This month", "Last month", "Year to date", "Jobs this year"], r.costs.map(function (c) {
    return [c.v.site, c.v.reg, c.v.make, c.month, c.lastMonth, c.ytd, c.jobs];
  }).concat(r.costs.length ? [["TOTAL", "", "", r.totals.month, r.totals.lastMonth, r.totals.ytd, ""]] : []), "No costs recorded yet");
  if (cStart) { sh.getRange(cStart, 4, r.costs.length + 1, 3).setNumberFormat("#,##0"); sh.getRange(row - 1, 1, 1, 7).setFontWeight("bold"); }

  [110, 110, 140, 150, 260, 110, 110, 140].forEach(function (w, i) { sh.setColumnWidth(i + 1, w); });
  // dates
  const dr = sh.getDataRange(), vals = dr.getValues();
  dr.setNumberFormats(vals.map(function (rr) { return rr.map(function (c, j) {
    return c instanceof Date ? "dd/mm/yyyy" : (typeof c === "number" && Math.abs(c) > 999 && j >= 3) ? "#,##0" : "General"; }); }));
  sh.setFrozenRows(2);
  sh.setTabColor("#0b3d5c");
}
function table_rows_services_(r) {
  return r.services.map(function (v) {
    return [v.site, v.reg, v.make, v.label, v.latestKm || "", v.nextKm || "", v.kmTo === null ? "" : v.kmTo, v.nextDate || ""];
  });
}

// ---------------------------------------------------------------- weekly email
function reportHtml_(r, ss) {
  const cur = r.currency;
  const th = function (cols) { return "<tr>" + cols.map(function (c) { return '<th style="text-align:left;background:#e6eef4;padding:6px 8px;font-size:13px">' + esc_(c) + "</th>"; }).join("") + "</tr>"; };
  const td = function (cols, style) { return "<tr>" + cols.map(function (c) { return '<td style="padding:5px 8px;border-bottom:1px solid #e3e8ed;font-size:13px;vertical-align:top;' + (style || "") + '">' + c + "</td>"; }).join("") + "</tr>"; };
  const tbl = function (head, rows, empty) {
    if (!rows.length) return '<p style="color:#1e8e4e;margin:4px 0 14px">' + esc_(empty) + "</p>";
    return '<table style="border-collapse:collapse;width:100%;margin-bottom:16px">' + th(head) + rows.join("") + "</table>";
  };
  const h2 = function (t, c) { return '<h3 style="margin:22px 0 6px;color:' + c + ';font-size:15px;border-bottom:2px solid ' + c + ';padding-bottom:3px">' + esc_(t) + "</h3>"; };
  const badge = function (t, c) { return '<b style="color:' + c + '">' + esc_(t) + "</b>"; };
  let h = '<div style="font-family:Arial,sans-serif;color:#1b2430;max-width:860px">';
  h += '<h2 style="color:#0b3d5c;margin:0 0 4px">Fleet weekly report – ' + esc_(r.site) + "</h2>";
  h += '<p style="margin:0 0 10px;color:#5d6b7a">Week ' + fmtDate_(r.week.from) + " – " + fmtDate_(r.week.to) + " · " + r.vehicles + " active vehicles</p>";
  h += '<table style="border-collapse:collapse;margin-bottom:6px"><tr>' + [
    [r.overdue, "services overdue", "#c62828"], [r.services.length - r.overdue, "due soon", "#b26a00"],
    [r.missing.length, "checks missing", "#b26a00"], [r.defects.length, "open defects", "#0b3d5c"],
    [fmtNum_(r.totals.month), cur + " this month", "#1e8e4e"]
  ].map(function (k) { return '<td style="padding:8px 14px;background:#f4f6f8;border:2px solid #fff;text-align:center"><div style="font-size:22px;font-weight:bold;color:' + k[2] + '">' + k[0] + '</div><div style="font-size:12px;color:#5d6b7a">' + k[1] + "</div></td>"; }).join("") + "</tr></table>";

  h += h2("Services overdue / due soon", "#c62828");
  h += tbl(["Site", "Matrícula", "Make", "Status", "Latest km", "Next service", "Km to go", "Date limit"], r.services.map(function (v) {
    return td([esc_(v.site), "<b>" + esc_(v.reg) + "</b>", esc_(v.make), badge(v.label, v.status === "OVERDUE" ? "#c62828" : "#b26a00"),
      fmtNum_(v.latestKm), fmtNum_(v.nextKm), v.kmTo === null ? "" : fmtNum_(v.kmTo), fmtDate_(v.nextDate)]);
  }), "No services due ✓");

  h += h2("Weekly checks not done (" + fmtDate_(r.week.from) + " – " + fmtDate_(r.week.to) + ")", "#b26a00");
  h += tbl(["Site", "Matrícula", "Make", "Last check"], r.missing.map(function (v) {
    return td([esc_(v.site), "<b>" + esc_(v.reg) + "</b>", esc_(v.make), v.lastCheck ? fmtDate_(v.lastCheck) : badge("never", "#c62828")]);
  }), "Every vehicle was checked ✓");

  h += h2("Work needed – open defects and follow-ups", "#0b3d5c");
  h += tbl(["Site", "Matrícula", "Reported", "Item", "Problem", "Status", "Days open"], r.defects.map(function (d) {
    return td([esc_(d.v.site), "<b>" + esc_(d.v.reg) + "</b>", fmtDate_(d.date), esc_(d.item), esc_(d.problem), esc_(d.status), d.age === null ? "" : d.age]);
  }), "No open defects ✓");

  h += h2("Documents expiring", "#6a1b9a");
  h += tbl(["Site", "Matrícula", "Document", "Expires", "Days left"], r.expiry.map(function (e) {
    return td([esc_(e.v.site), "<b>" + esc_(e.v.reg) + "</b>", esc_(e.doc), fmtDate_(e.date), e.left < 0 ? badge("EXPIRED", "#c62828") : e.left]);
  }), "Nothing expiring in the next weeks ✓");

  h += h2("Work done last week", "#1e8e4e");
  h += tbl(["Date", "Matrícula", "Type", "Workshop", "Work done", "Cost (" + cur + ")"], r.work.map(function (x) {
    return td([fmtDate_(x.w.date), "<b>" + esc_(x.v.reg) + "</b>", esc_(x.w.type), esc_(x.w.row["Workshop"]),
      esc_(String(x.w.row["Work done"] || "")).replace(/\n/g, "<br>"), fmtNum_(x.w.total)]);
  }), "No work recorded last week");

  h += h2("Costs (" + cur + ")", "#1e8e4e");
  h += tbl(["Matrícula", "Make", "This month", "Last month", "Year to date", "Jobs"], r.costs.map(function (c) {
    return td(["<b>" + esc_(c.v.reg) + "</b>", esc_(c.v.make), fmtNum_(c.month), fmtNum_(c.lastMonth), fmtNum_(c.ytd), c.jobs]);
  }).concat(r.costs.length ? [td(["<b>Total</b>", "", "<b>" + fmtNum_(r.totals.month) + "</b>", "<b>" + fmtNum_(r.totals.lastMonth) + "</b>", "<b>" + fmtNum_(r.totals.ytd) + "</b>", ""])] : []), "No costs recorded this year");

  h += '<p style="color:#5d6b7a;font-size:12px;margin-top:20px">Live sheet: <a href="' + ss.getUrl() + '">Vehicle Checks</a>. Automatic email from the LBH vehicle check system.</p></div>';
  return h;
}

/** Sends this week's report to every active supervisor (their own site, or all sites). */
function sendWeeklyReports() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const state = refreshFleet();
  const set = state.set, test = String(set["Email test mode"]).toUpperCase() !== "NO";
  const testTo = String(set["Test emails go to"] || Session.getEffectiveUser().getEmail());
  const sups = table_(ss, "Supervisors").rows.filter(function (s) { return s["Email"] && String(s["Active"]).toLowerCase() !== "no"; });
  let excel = null;
  const sent = [];
  sups.forEach(function (s) {
    const all = String(s["Receives"]).toLowerCase().indexOf("all") === 0;
    const r = buildReport_(state, all ? null : s["Site"]);
    const subject = "Fleet weekly report – " + r.site + " – w/c " + fmtDate_(r.week.from) + ": " +
      r.overdue + " overdue, " + r.missing.length + " checks missing, " + r.defects.length + " open defects";
    const opts = { htmlBody: reportHtml_(r, ss), name: "LBH Vehicle Checks" };
    if (all) {
      if (!excel) excel = excelBlob_(ss);
      opts.attachments = [excel];
    }
    const to = test ? testTo : String(s["Email"]);
    const subj = test ? "[TEST – for " + s["Name"] + " <" + s["Email"] + ">] " + subject : subject;
    sendMail_(to, subj, "This email needs HTML to display. Open the live sheet: " + ss.getUrl(), opts);
    sent.push((test ? "TEST " : "") + s["Name"] + " → " + to);
  });
  try { sendGroupReports().forEach(function (x) { sent.push("Group PDF: " + x); }); } catch (err) { sent.push("Group PDFs failed: " + err); }
  Logger.log(sent.join("\n"));
  try { SpreadsheetApp.getUi().alert("Weekly reports sent" + (test ? " in TEST MODE (all to " + testTo + ")" : "") + ":\n\n" + sent.join("\n")); } catch (e) {}
  return sent;
}

function excelBlob_(ss) {
  const url = "https://docs.google.com/spreadsheets/d/" + ss.getId() + "/export?format=xlsx";
  return UrlFetchApp.fetch(url, { headers: { Authorization: "Bearer " + ScriptApp.getOAuthToken() } })
    .getBlob().setName("Vehicle Checks " + Utilities.formatDate(new Date(), ss.getSpreadsheetTimeZone(), "yyyy-MM-dd") + ".xlsx");
}

function startWeeklyReports() {
  stopWeeklyReports();
  ScriptApp.newTrigger("sendWeeklyReports").timeBased().onWeekDay(ScriptApp.WeekDay.MONDAY).atHour(6).create();
  ScriptApp.newTrigger("refreshFleet").timeBased().everyDays(1).atHour(5).create();
  try { SpreadsheetApp.getUi().alert("Done. Weekly reports go out every Monday around 06:00, and the Dashboard refreshes every morning.\n\nWhile Settings ▸ Email test mode is YES, they only go to the test address."); } catch (e) {}
}
function stopWeeklyReports() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (["sendWeeklyReports", "refreshFleet"].indexOf(t.getHandlerFunction()) >= 0) ScriptApp.deleteTrigger(t);
  });
}

// ---------------------------------------------------------------- daily summary email
/** Every morning: what came in over the last 24 hours, and what needs attention now. */
function startDailySummary() {
  stopDailySummary();
  ScriptApp.newTrigger("sendDailySummary").timeBased().everyDays(1).atHour(6).inTimezone("Africa/Maputo").create();
  try { SpreadsheetApp.getUi().alert("Done. The daily summary goes out every morning around 06:00 Maputo time to: " + settings_(SpreadsheetApp.getActiveSpreadsheet())["Daily summary to"]); } catch (e) {}
  return "started";
}
function stopDailySummary() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === "sendDailySummary") ScriptApp.deleteTrigger(t); });
  return "stopped";
}

// ---------------------------------------------------------------- daily summary – who gets it, which days, which language
// Supervisors tab: each Active person ticks the days (Mon…Sun) they want the 06:00 email, and picks English or Português.
// "All sites" → whole fleet; "Own site" → that person's depot group only. Settings → "Daily summary to" = extra addresses
// that are NOT on the Supervisors tab: they get the whole-fleet English summary every day.
const DAY_COLS_ = ["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"];
const LANG_COL_ = "Language", LANG_EN_ = "English", LANG_PT_ = "Português";

function dailyRecipients_(ss, dayKey, ignoreDays) {
  const set = settings_(ss), gs = groups_(ss), versions = {}, notes = [], onTab = {};
  const add = function (key, login, lang, email, name, fmt) {
    fmt = fmt || "daily";
    const k = key + "|" + lang + "|" + fmt;
    (versions[k] = versions[k] || { login: login, lang: lang, fmt: fmt, to: [], names: [] }).to.push(email);
    versions[k].names.push(name);
  };
  const sh = ss.getSheetByName("Supervisors"), hasDays = sh && headers_(sh).indexOf("Mon") >= 0;
  if (sh) table_(ss, "Supervisors").rows.forEach(function (r) {
    const email = String(r["Email"] || "").trim(), name = String(r["Name"] || "").trim();
    if (email) onTab[email.toLowerCase()] = 1;
    if (String(r["Active"]).trim().toLowerCase() !== "yes") return;
    if (!hasDays) return;   // grid not set up yet – tab people get nothing daily (as before)
    const ticked = r[dayKey] === true || /^(yes|true|x|✓)$/i.test(String(r[dayKey] || "").trim());
    if (!ignoreDays && !ticked) return;
    if (!/^[^@\s,]+@[^@\s,]+\.[a-z]{2,}$/i.test(email)) { notes.push("SKIPPED – bad address: " + name + " <" + email + ">"); return; }
    const lang = /^p/i.test(String(r[LANG_COL_] || "")) ? "pt" : "en", fmt = /^today/i.test(String(r[REPORT_COL_] || "")) ? "today" : "daily";
    if (/^all/i.test(String(r["Receives"] || ""))) return add("ALL", null, lang, email, name, fmt);
    const site = String(r["Site"] || "").trim().toLowerCase();
    const g = gs.filter(function (x) { return x.sites.indexOf(site) >= 0; })[0];
    const login = g ? { name: g.name, all: false, groups: [g.name], sites: g.sites } : { name: String(r["Site"]).trim(), all: false, groups: [], sites: [site] };
    add(login.name, login, lang, email, name, fmt);
  });
  String(set["Daily summary to"] || "").split(/[,;\s]+/).filter(function (x) { return /@/.test(x); }).forEach(function (x) {
    if (!onTab[x.toLowerCase()]) add("ALL", null, "en", x, x);
  });
  return { versions: versions, notes: notes };
}

function dailySubject_(d, login, lang) {
  const pt = lang === "pt", n = function (k, one, many) { return k + " " + (k === 1 ? one : many); };
  return pt
    ? "DM27 Fleet resumo diário" + (login ? " – " + login.name : "") + " – " + ptMonths_(d.day) + ": " + n(d.checks.length, "inspeção", "inspeções") + ", " +
      n(d.newProblems, "problema novo", "problemas novos") + ", " + d.notOp.length + " fora de serviço, " + n(d.overdue.length, "revisão atrasada", "revisões atrasadas")
    : "DM27 Fleet daily summary" + (login ? " – " + login.name : "") + " – " + d.day + ": " + n(d.checks.length, "check", "checks") + ", " +
      n(d.newProblems, "new problem", "new problems") + ", " + d.notOp.length + " not operational, " + d.overdue.length + " service overdue";
}

/** The 06:00 run (and previews). previewTo: every version goes to that address only, marked [Preview for …]. */
function sendDailySummary_(previewTo, ignoreDays) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  try { refreshFleet(); } catch (e) { console.warn("refresh before daily summary failed: " + e); }
  const set = settings_(ss), dayKey = Utilities.formatDate(new Date(), ss.getSpreadsheetTimeZone(), "EEE");
  const rc = dailyRecipients_(ss, dayKey, ignoreDays), out = rc.notes.slice(), cache = {};
  Object.keys(rc.versions).forEach(function (k) {
    const v = rc.versions[k], dk = (v.login ? v.login.name : "ALL") + "|" + v.fmt;
    const d = cache[dk] = cache[dk] || (v.fmt === "today" ? todayEmailData_(ss, v.login) : dailySummaryData_(ss, v.login));
    const subj = v.fmt === "today" ? todayEmailSubject_(d, v.lang) : dailySubject_(d, v.login, v.lang);
    if (v.fmt === "today") d.fleetSize = d.cd.fleet.filter(function (x) { return x.active !== false; }).length;
    sendMail_({ to: previewTo || v.to.join(","), subject: (previewTo ? "[Preview for " + v.to.join(", ") + "] " : "") + subj,
      name: "DM27 Fleet", htmlBody: v.fmt === "today" ? todayEmailHtml_(ss, d, set, v.lang) : dailySummaryHtml_(ss, d, set, v.lang),
      body: (v.lang === "pt" ? "Este email precisa de HTML. Abra a página do controlador: " : "This email needs HTML to display. Open the controller page: ") + CONTROLLER_PAGE_URL });
    out.push((previewTo ? "PREVIEW " : "SENT ") + (v.fmt === "today" ? "TODAY SCREEN " : "") + (v.login ? v.login.name : "whole fleet") + " · " + (v.lang === "pt" ? "Português" : "English") + " (" + d.fleetSize + " vehicles) → " + v.to.join(", "));
  });
  if (!Object.keys(rc.versions).length) out.push("Nobody is ticked for " + dayKey + ".");
  console.log(dayKey + "\n" + out.join("\n"));
  return out.join("\n");
}
function sendDailySummary() { return sendDailySummary_(null, false); }
/** Preview of today's emails (only people ticked for today) – all sent to you. */
function dailySummaryPreview() { return sendDailySummary_(Session.getEffectiveUser().getEmail(), false); }
/** Preview of every version, whatever the day ticks – all sent to you. */
function dailySummaryPreviewAll() { return sendDailySummary_(Session.getEffectiveUser().getEmail(), true); }

/** Adds the day ticks and the language column to the Supervisors tab (menu: DM27 Fleet ▸ Set up daily email days & language). */
function setupDailyGrid() {
  const ss = SpreadsheetApp.getActiveSpreadsheet(), sh = ss.getSheetByName("Supervisors");
  if (!sh) return "no Supervisors tab";
  let hs = headers_(sh);
  if (hs.indexOf("Mon") >= 0) return "already set up";
  const first = hs.length + 1, cols = DAY_COLS_.concat([LANG_COL_]);
  sh.getRange(1, first, 1, cols.length).setValues([cols]).setFontWeight("bold").setFontColor("#ffffff").setBackground("#5f6368").setHorizontalAlignment("center");
  const n = Math.max(sh.getLastRow() - 1, 1), extra = 40;
  const set = settings_(ss), daily = String(set["Daily summary to"] || "").toLowerCase();
  const rows = sh.getRange(2, 1, n, hs.length).getValues();
  const ie = hs.indexOf("Email"), ia = hs.indexOf("Active");
  const vals = rows.map(function (r) {
    const active = String(r[ia]).trim().toLowerCase() === "yes", every = daily.indexOf(String(r[ie]).trim().toLowerCase()) >= 0 && String(r[ie]).trim() !== "";
    return DAY_COLS_.map(function (d, i) { return active && (every || i < 5); }).concat([LANG_EN_]);
  });
  sh.getRange(2, first, n + extra, DAY_COLS_.length).insertCheckboxes();
  sh.getRange(2, first, n, cols.length).setValues(vals);
  sh.getRange(2 + n, first + DAY_COLS_.length, extra, 1).setValue(LANG_EN_);
  sh.getRange(2, first + DAY_COLS_.length, n + extra, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList([LANG_EN_, LANG_PT_], true).build());
  for (let i = 0; i < DAY_COLS_.length; i++) sh.setColumnWidth(first + i, 46);
  sh.setColumnWidth(first + DAY_COLS_.length, 100);
  sh.getRange(2, first, n + extra, DAY_COLS_.length).setHorizontalAlignment("center");
  sh.getRange(1, first).setNote("Tick the days this person gets the 06:00 daily summary email. Active must also be Yes.");
  sh.getRange(1, first + DAY_COLS_.length).setNote("Language of the daily summary: English or Português. Drivers' notes are translated automatically.");
  return "Day ticks and Language added to the Supervisors tab";
}

/** One depot group's daily summary to chosen people (to, cc: comma-separated). */
function sendDailyGroupTo_(groupName, to, cc, lang) {
  const ss = SpreadsheetApp.getActiveSpreadsheet(), set = settings_(ss);
  const g = groups_(ss).filter(function (x) { return x.name === groupName; })[0];
  if (!g) throw new Error("No group " + groupName);
  const login = { name: g.name, all: false, groups: [g.name], sites: g.sites }, d = dailySummaryData_(ss, login);
  sendMail_({ to: to, cc: cc || "", subject: dailySubject_(d, login, lang || "en"), name: "DM27 Fleet", htmlBody: dailySummaryHtml_(ss, d, set, lang || "en"),
    body: "This email needs HTML to display. Open the controller page: " + CONTROLLER_PAGE_URL });
  console.log("SENT " + g.name + " (" + d.fleetSize + " vehicles) → " + to + (cc ? " cc " + cc : ""));
}
/** Preview of the Portuguese version (Nacala & Pemba) – sent to you only. */
function dailySummaryPreviewPortuguese() { sendDailyGroupTo_("Nacala & Pemba", Session.getEffectiveUser().getEmail(), "", "pt"); }
function ptMonths_(s) {
  const m = { Jan: "Jan", Feb: "Fev", Mar: "Mar", Apr: "Abr", May: "Mai", Jun: "Jun", Jul: "Jul", Aug: "Ago", Sep: "Set", Oct: "Out", Nov: "Nov", Dec: "Dez" };
  return String(s == null ? "" : s).replace(/\b(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)\b/g, function (x) { return m[x]; });
}

function dailySummaryData_(ss, login) {   // login = null → whole fleet; a depot login → only its sites
  const tz = ss.getSpreadsheetTimeZone(), now = new Date(), since = now.getTime() - 24 * 3600 * 1000;
  const cd = controllerData_(ss, login || null), set = settings_(ss), warn = Number(set["Expiry warning (days)"]) || 30;
  const fleet = cd.fleet.filter(function (v) { return v.active !== false; });
  const checks = cd.checks.filter(function (c) { return c.t >= since; });
  // work ENTERED in the last 24 hours (by when it was typed in, not the job date – a job dated earlier but entered yesterday must still be reported)
  const work = (cd.work || []).filter(function (w) { return (w.rec || w.t) >= since; });
  const docs = [];
  fleet.forEach(function (v) {
    (v.expiries || []).forEach(function (x) { if (x.days !== "" && x.days !== null && x.days <= warn) docs.push({ v: v, what: x.what, date: x.date, days: x.days }); });
  });
  docs.sort(function (a, b) { return a.days - b.days; });
  let needCost = [];
  try { needCost = accountsData_(ss).jobs.filter(function (j) { return j.needsCost; }); } catch (e) {}
  if (login && !login.all) { const mine = {}; fleet.forEach(function (v) { mine[normReg_(v.reg)] = 1; }); needCost = needCost.filter(function (j) { return mine[normReg_(j.reg)]; }); }
  return {
    day: Utilities.formatDate(now, tz, "d MMM yyyy"), checks: checks, work: work, scope: login && !login.all ? login.name : "",
    newProblems: checks.reduce(function (n, c) { return n + (c.closed ? 0 : c.faults && c.faults.length ? c.open : (Number(c.problems) || 0)); }, 0),
    notOp: fleet.filter(function (v) { return v.operational === false; }),
    overdue: fleet.filter(function (v) { return /OVERDUE/i.test(v.label || v.status || ""); }),
    dueSoon: fleet.filter(function (v) { return /due soon/i.test(v.label || v.status || ""); }),
    docs: docs,
    noCheck: fleet.filter(function (v) { return !v.check || v.check.days === undefined || v.check.days > 7; }),
    openDefects: cd.defects.length, needCost: needCost, fleetSize: fleet.length
  };
}

function dailySummaryHtml_(ss, d, set, lang) {
  const pt = lang === "pt", L = function (en, p) { return pt ? p : en; }, e = esc_, cur = e(set["Currency"] || "MZN");
  const D = function (x) { return e(pt ? ptMonths_(x) : x); };                       // dates: month names in Portuguese
  const T = function (x) { return trTo_(x, pt ? "pt" : "en", e, C.muted); };         // free text typed by people: translated, original in grey
  const TL = function (x) { return trTo_(x, pt ? "pt" : "en", e, C.muted, true); };  // short labels (item names, check type): translated only
  const C = { navy: "#011439", gold: "#b7791f", ink: "#0f172a", muted: "#64748b", line: "#e2e8f0", bad: "#dc2626", badbg: "#fdecec", warn: "#b45309", warnbg: "#fff4e0", ok: "#16a34a" };
  const link = function (reg) { return '<a href="' + CONTROLLER_PAGE_URL + "#vehicle/" + encodeURIComponent(normReg_(reg)) + '" style="color:' + C.navy + ';font-weight:700;text-decoration:none">' + e(reg) + "</a>"; };
  const tile = function (n, label, bad) {
    return '<td style="padding:4px"><div style="background:' + (bad && n ? C.badbg : "#f8fafc") + ";border:1px solid " + C.line + ';border-radius:12px;padding:10px 6px;text-align:center">' +
      '<div style="font-size:24px;font-weight:800;color:' + (bad && n ? C.bad : C.navy) + '">' + n + '</div><div style="font-size:11px;color:' + C.muted + '">' + label + "</div></div></td>";
  };
  const sec = function (title, n, body, empty) {
    return '<h2 style="font-size:12px;letter-spacing:.12em;text-transform:uppercase;color:' + C.gold + ';margin:26px 0 8px">— ' + title + (n !== null ? " (" + n + ")" : "") + "</h2>" +
      (body || '<p style="color:' + C.muted + ';margin:0;font-size:14px">' + empty + "</p>");
  };
  const table = function (head, rows) {
    if (!rows.length) return "";
    return '<table cellpadding="0" cellspacing="0" style="width:100%;border-collapse:collapse;font-size:14px">' +
      "<tr>" + head.map(function (h) { return '<th style="text-align:left;font-size:11px;color:' + C.muted + ";text-transform:uppercase;letter-spacing:.06em;padding:6px 8px;border-bottom:1px solid " + C.line + '">' + h + "</th>"; }).join("") + "</tr>" +
      rows.map(function (r) { return "<tr>" + r.map(function (x) { return '<td style="padding:7px 8px;border-bottom:1px solid #eef2f7;vertical-align:top">' + x + "</td>"; }).join("") + "</tr>"; }).join("") + "</table>";
  };
  const svcLabel = function (x) {   // "OVERDUE – km", "Due soon – date"…
    x = String(x || ""); if (!pt) return e(x);
    return e(x.replace(/OVERDUE/i, "ATRASADA").replace(/Due soon/i, "Em breve").replace(/\bdate\b/i, "data").replace(/ and /i, " e "));
  };
  const docName = function (x) { return pt ? ({ Inspection: "Inspeção", Imposto: "Imposto", Insurance: "Seguro" }[x] || x) : x; };
  const typeName = function (x) {
    if (!pt) return e(x);
    const m = { "Weekly": "Semanal", "Before service": "Antes da revisão", "After service": "Depois da revisão", "Fault report": "Reporte de avaria",
      "Service": "Revisão", "Repair": "Reparação", "Service + Repair": "Revisão + Reparação", "Tyres": "Pneus", "Inspection": "Inspeção", "Bodywork": "Chaparia", "Other": "Outro" };
    return m[x] ? e(m[x]) : TL(x);
  };
  let h = '<div style="font-family:Inter,Segoe UI,Roboto,Arial,sans-serif;color:' + C.ink + ';max-width:760px;margin:0 auto">' +
    '<div style="background:' + C.navy + ';border-radius:16px;padding:18px 22px;color:#fff">' +
    '<img src="https://dm27.com/fleet/app/icons/dm27fleet-header.png" alt="DM27 Fleet" height="40" style="height:40px;border-radius:6px;vertical-align:middle">' +
    '<span style="font-size:20px;font-weight:800;margin-left:12px;vertical-align:middle">' + L("Daily summary", "Resumo diário") + "</span>" +
    '<div style="color:#cbd5e1;font-size:13px;margin-top:6px">' + D(d.day) + " · " + L("last 24 hours", "últimas 24 horas") + " · " + (d.scope ? e(d.scope) + " · " : "") +
      d.fleetSize + " " + L("active vehicles", "viaturas activas") + "</div></div>" +
    '<table cellpadding="0" cellspacing="0" style="width:100%;margin-top:12px"><tr>' +
    tile(d.checks.length, L("checks in", "inspeções"), false) + tile(d.newProblems, L("new problems", "problemas novos"), true) +
    tile(d.notOp.length, L("not operational", "fora de serviço"), true) + tile(d.overdue.length, L("service overdue", "revisão atrasada"), true) +
    tile(d.docs.filter(function (x) { return x.days < 0; }).length, L("documents expired", "documentos vencidos"), true) +
    tile(d.needCost.length, L("jobs to cost", "trabalhos sem custo"), false) + "</tr></table>";
  h += sec(L("Checks received", "Inspeções recebidas"), d.checks.length, table(L(["Received", "Vehicle", "Check", "By", "Result"], ["Recebida", "Viatura", "Tipo", "Por", "Resultado"]), d.checks.map(function (c) {
    const fl = function (f) {
      const fixed = /^closed$/i.test(f.status), prog = /progress/i.test(f.status);
      return '<div style="font-size:13px;color:' + (fixed ? C.ok : prog ? C.warn : C.bad) + '">' + (fixed ? "✓ " : prog ? "◐ " : "✗ ") + "<b>" + TL(f.item) + "</b>: " + T(f.problem) +
        (fixed ? ' <span style="color:' + C.muted + '">– ' + L("fixed", "reparado") + " " + D(f.on) + (f.action ? ": " + T(f.action) : "") + "</span>"
          : prog ? ' <span style="color:' + C.muted + '">– ' + L("in progress", "em curso") + (f.action ? ": " + T(f.action) : "") + "</span>" : "") + "</div>";
    };
    const wont = ' <b style="color:' + C.bad + '">· ' + L("WON'T START", "NÃO ARRANCA") + "</b>";
    const res = c.faults && c.faults.length
      ? (c.open ? '<b style="color:' + C.bad + '">' + c.open + " " + L("still open", c.open === 1 ? "em aberto" : "em aberto") + "</b>"
               : '<b style="color:' + C.ok + '">✓ ' + L("all " + c.faults.length + " fixed", (c.faults.length === 1 ? "reparada" : "todas as " + c.faults.length + " reparadas")) + "</b>") +
        (c.open && c.open < c.faults.length ? ' <span style="color:' + C.muted + '">· ' + (c.faults.length - c.open) + " " + L("fixed", "reparadas") + "</span>" : "") +
        (c.starts === "No" && c.open ? wont : "") + c.faults.map(fl).join("")
      : c.closed ? '<span style="color:' + C.muted + '">' + (c.problems || 0) + " " + L("problems · faults closed", "problemas · avarias fechadas") + "</span>"
      : c.problems ? '<b style="color:' + C.bad + '">' + c.problems + " " + L(c.problems > 1 ? "problems" : "problem", c.problems > 1 ? "problemas" : "problema") + "</b>" + (c.starts === "No" ? wont : "") +
        '<div style="color:' + C.bad + ';font-size:13px">' + String(c.details || "").split("\n").map(function (l) { return T(l); }).join("<br>") + "</div>"
      : '<span style="color:' + C.ok + ';font-weight:700">✓ ' + L("All OK", "Tudo OK") + "</span>";
    return [D(c.received), link(c.reg) + '<div style="color:' + C.muted + ';font-size:12px">' + e(c.make) + " · " + e(c.site) + "</div>", typeName(c.type), e(c.by), res];
  })), L("No checks came in over the last 24 hours.", "Não chegou nenhuma inspeção nas últimas 24 horas."));
  h += sec(L("Work and service reports", "Trabalhos e revisões"), d.work.length, table(L(["Date", "Vehicle", "Type", "Workshop", "Work / parts"], ["Data", "Viatura", "Tipo", "Oficina", "Trabalho / peças"]), d.work.map(function (w) {
    return [D(w.date) + (w.entered && w.entered !== w.date ? '<div style="color:' + C.muted + ';font-size:12px">' + L("entered", "registado") + " " + D(w.entered) + "</div>" : ""), link(w.reg),
      typeName(w.type) + (w.src === "supervisor" ? '<div style="color:' + C.muted + ';font-size:12px">' + L("supervisor app", "app do supervisor") + "</div>" : ""), e(w.workshop || ""),
      String(w.work || "").split("\n").map(function (l) { return T(l); }).join("<br>")];
  })), L("None since yesterday.", "Nada desde ontem."));
  h += sec(L("Not operational", "Fora de serviço"), d.notOp.length, table(L(["Vehicle", "Depot", "Why"], ["Viatura", "Depósito", "Motivo"]), d.notOp.map(function (v) {
    return [link(v.reg) + '<div style="color:' + C.muted + ';font-size:12px">' + e(v.make) + "</div>", e(v.site), T(v.opWhy || "")];
  })), L("Every vehicle is operational.", "Todas as viaturas estão operacionais."));
  h += sec(L("Services", "Revisões"), d.overdue.length + d.dueSoon.length, table(L(["Vehicle", "Depot", "Status", "Km now", "Next service"], ["Viatura", "Depósito", "Estado", "Km atuais", "Próxima revisão"]), d.overdue.concat(d.dueSoon).map(function (v) {
    const bad = /OVERDUE/i.test(v.label || "");
    return [link(v.reg), e(v.site), '<b style="color:' + (bad ? C.bad : C.warn) + '">' + svcLabel(v.label) + "</b>", v.latestKm ? fmtNum_(v.latestKm) : "",
      (v.nextKm ? fmtNum_(v.nextKm) + " km" : "") + (v.kmTo !== undefined && v.kmTo !== "" && v.kmTo !== null ? ' <span style="color:' + (v.kmTo < 0 ? C.bad : C.muted) + '">(' +
        (v.kmTo < 0 ? fmtNum_(-v.kmTo) + L(" km over", " km a mais") : L(fmtNum_(v.kmTo) + " km to go", "faltam " + fmtNum_(v.kmTo) + " km")) + ")</span>" : "") +
      (v.nextDate ? "<br>" + D(v.nextDate) : "")];
  })), L("No services overdue or due soon.", "Nenhuma revisão atrasada ou para breve."));
  h += sec(L("Documents expired or expiring", "Documentos vencidos ou a vencer"), d.docs.length, table(L(["Vehicle", "Depot", "Document", "Expires"], ["Viatura", "Depósito", "Documento", "Validade"]), d.docs.map(function (x) {
    return [link(x.v.reg), e(x.v.site), e(docName(x.what)), '<b style="color:' + (x.days < 0 ? C.bad : C.warn) + '">' + D(x.date) + "</b> " +
      '<span style="color:' + C.muted + '">(' + (x.days < 0 ? L(-x.days + " days ago", "há " + -x.days + " dias") : x.days === 0 ? L("today", "hoje") : L("in " + x.days + " days", "daqui a " + x.days + " dias")) + ")</span>"];
  })), L("Nothing expires in the next ", "Nada vence nos próximos ") + (Number(set["Expiry warning (days)"]) || 30) + L(" days.", " dias."));
  const bySite = {};
  d.noCheck.forEach(function (v) { (bySite[v.site] = bySite[v.site] || []).push(v); });
  h += sec(L("No check for over 7 days", "Sem inspeção há mais de 7 dias"), d.noCheck.length, table(L(["Depot", "Vehicles (last check)"], ["Depósito", "Viaturas (última inspeção)"]), Object.keys(bySite).sort().map(function (s) {
    return ["<b>" + e(s) + "</b> (" + bySite[s].length + ")", bySite[s].map(function (v) {
      return link(v.reg) + ' <span style="color:' + C.muted + ';font-size:12px">' + (v.check && v.check.date ? D(v.check.date) : L("never", "nunca")) + "</span>";
    }).join(" &nbsp;· ")];
  })), L("Every vehicle was checked in the last 7 days.", "Todas as viaturas foram inspecionadas nos últimos 7 dias."));
  h += '<p style="margin:26px 0 0;font-size:14px">' +
    L(d.openDefects + " open defect" + (d.openDefects === 1 ? "" : "s") + (d.scope ? " in " + e(d.scope) : " across the fleet"),
      d.openDefects + (d.openDefects === 1 ? " avaria em aberto" : " avarias em aberto") + (d.scope ? " em " + e(d.scope) : " em toda a frota")) + " · " +
    L(d.needCost.length + " job" + (d.needCost.length === 1 ? "" : "s") + " waiting for costs", d.needCost.length + (d.needCost.length === 1 ? " trabalho à espera de custos" : " trabalhos à espera de custos")) + " (" + cur + ").</p>" +
    '<p style="margin:18px 0 0"><a href="' + CONTROLLER_PAGE_URL + '" style="background:' + C.navy + ';color:#fff;text-decoration:none;font-weight:700;padding:10px 18px;border-radius:999px;display:inline-block">' +
      L("Open the controller page", "Abrir a página do controlador") + "</a></p>" +
    '<p style="color:' + C.muted + ';font-size:12px;margin-top:22px">' +
    L("Automatic email from DM27 Fleet, every morning at 06:00." + (d.scope ? " This version covers " + e(d.scope) + " only." : "") +
        " Notes typed in Portuguese are translated automatically – the original is shown in grey. To change your days or language, or to be removed, reply to this email.",
      "Email automático do DM27 Fleet, todas as manhãs às 06:00." + (d.scope ? " Esta versão cobre só " + e(d.scope) + "." : "") +
        " Notas escritas em inglês são traduzidas automaticamente – o original aparece a cinzento. Para mudar os dias ou a língua, ou deixar de receber, responda a este email.") + "</p></div>";
  return h;
}
// ---------------------------------------------------------------- controller endpoints
/** GET ?action=fleet&ckey=… – data for the controller page. */
function controllerData_(ss, login) {
  const state = enrichState_(ss, fleetState_(ss));
  login = login || { name: "", all: true, groups: [], sites: [] };
  const allList = state.list;
  state.list = allList.filter(function (v) { return canSee_(login, v.site); });
  const fleet = state.list.map(function (v) {
    return { reg: v.reg, make: v.make, site: v.site, active: v.active, interval: v.interval, latestKm: v.latestKm || null,
      nextKm: v.nextKm || null, kmTo: v.kmTo, nextDate: v.nextDate ? fmtDate_(v.nextDate) : "", status: v.status, label: v.label,
      lastCheck: v.lastCheck ? fmtDate_(v.lastCheck) : "", lastService: v.lastSvcDate ? fmtDate_(v.lastSvcDate) : "",
      openDefects: v.defects.length, check: lastCheckInfo_(v), operational: v.operational, opWhy: v.opWhy, opSource: v.opSource,
      discs: v.discs, ext: v.extExp ? fmtDate_(v.extExp) : "", latestKmDate: v.latestKmDate ? fmtDate_(v.latestKmDate) : "",
      expiries: ["Inspection expires", "Imposto expires", "Insurance expires"].map(function (k) {
        return v.exp[k] ? { what: k.replace(" expires", ""), date: fmtDate_(v.exp[k].date), days: daysBetween_(new Date(), v.exp[k].date) } : null;
      }).filter(Boolean) };
  });
  // photo links on the Defects tab are HYPERLINK formulas – pull the address out for the vehicle page
  const photoUrl = {};
  const dsh = ss.getSheetByName("Defects");
  if (dsh && dsh.getLastRow() > 1) {
    const pc = headers_(dsh).indexOf("Photo");
    if (pc >= 0) dsh.getRange(2, pc + 1, dsh.getLastRow() - 1, 1).getFormulas().forEach(function (f, i) {
      const m = String(f[0] || "").match(/HYPERLINK\("([^"]+)"/); if (m) photoUrl[i + 2] = m[1];
    });
  }
  const defects = [];
  state.list.forEach(function (v) {
    v.defects.forEach(function (d) {
      defects.push({ r: d._r, sid: String(d["Submission ID"]), reg: v.reg, date: fmtDate_(asDate_(d["Date"]) || asDate_(d["Received"])),
        item: d["Item"], problem: d["Problem"], status: d["Status"] || "Open", by: d["Reported by"], photo: photoUrl[d._r] || "",
        times: num_(d["Times reported"]) || 1, last: fmtDate_(asDate_(d["Last reported"])), latest: String(d["Latest report"] || ""), also: alsoIds_(d["Also reported in"]) });
    });
  });
  const wl = table_(ss, "Work Log").rows, pu = table_(ss, "Parts Used").rows;
  const workshops = {}; wl.forEach(function (w) { if (w["Workshop"]) workshops[w["Workshop"]] = 1; });
  const parts = {}; pu.forEach(function (p) { if (p["Part"]) parts[p["Part"]] = { partNo: p["Part no."], unit: p["Unit cost"] }; });
  const seen = {}; state.list.forEach(function (v) { seen[normReg_(v.reg)] = 1; });
  // work: controller/accounts Work Log + supervisor-app service reports not yet costed (once costed they are in the Work Log as SR-…)
  const costedIds = {}; wl.forEach(function (w) { costedIds[String(w["Work ID"])] = 1; });
  const work = wl.filter(function (w) { return login.all || seen[normReg_(w["Matrícula"])]; }).map(function (w) {
    const d = asDate_(w["Date"]), rc = w["Received"] instanceof Date ? w["Received"] : asDate_(w["Received"]);
    return { t: d ? d.getTime() : 0, rec: rc ? rc.getTime() : 0, entered: rc ? fmtDate_(rc) : "", date: fmtDate_(d), reg: prettyReg_(w["Matrícula"]), type: w["Type"], workshop: w["Workshop"], km: num_(w["Km"]),
      total: num_(w["Total cost"]), work: String(w["Work done"] || "").split("\n")[0], src: "work" };
  });
  table_(ss, "Service Records").rows.forEach(function (s) {
    if (costedIds["SR-" + s["Submission ID"]] || !(login.all || seen[normReg_(s["Matrícula"])])) return;
    const d = asDate_(s["Date"]) || asDate_(s["Received"]), rc = s["Received"] instanceof Date ? s["Received"] : asDate_(s["Received"]);
    const done = Object.keys(s).filter(function (k) { return k + " – qty & part no." in s && (s[k] === "✓" || String(s[k + " – qty & part no."] || "").trim()); })
      .map(function (k) { const pn = String(s[k + " – qty & part no."] || "").trim(); return k + (pn ? " (" + pn + ")" : ""); });
    work.push({ t: d ? d.getTime() : 0, rec: rc ? rc.getTime() : 0, entered: rc ? fmtDate_(rc) : "", date: fmtDate_(d), reg: prettyReg_(s["Matrícula"]), type: typeTxt_(s, "Type of work"), workshop: s["Workshop / mechanic"], km: num_(s["Km"]),
      total: null, work: done.concat(tyreLines_(s), ["Wheel alignment", "Wheel balancing"].filter(function (k) { return s[k] === "✓"; }), s["Remarks"] ? [String(s["Remarks"])] : []).join(" · "), by: s["Entered by"] || "", src: "supervisor" });
  });
  work.sort(function (a, b) { return b.t - a.t; });
  const recent = work.slice(0, 25);
  // the newest driver checks, latest received first, for the front of the vehicle page
  const tz = ss.getSpreadsheetTimeZone(), siteOf = {};
  state.list.forEach(function (v) { siteOf[normReg_(v.reg)] = v; });
  // each check's faults with their CURRENT status (closed from the work form, the vehicle page or the Sheet)
  const faultsOf = {};
  table_(ss, "Defects").rows.forEach(function (d) {
    const st = String(d["Status"] || "Open"), on = d["Closed on"] instanceof Date ? d["Closed on"] : asDate_(d["Closed on"]);
    const f = { item: String(d["Item"] || ""), problem: String(d["Problem"] || ""), status: st, action: String(d["Action taken"] || ""),
      on: on ? Utilities.formatDate(on, tz, "dd MMM HH:mm") : "", t: on ? on.getTime() : 0 };
    [String(d["Submission ID"])].concat(alsoIds_(d["Also reported in"])).forEach(function (id) { (faultsOf[id] = faultsOf[id] || []).push(f); });
  });
  const checks = table_(ss, "Checklists").rows.filter(function (c) { return login.all || seen[normReg_(c["Matrícula"])]; }).map(function (c) {
    const rec = c["Received"] instanceof Date ? c["Received"] : asDate_(c["Date"]), v = siteOf[normReg_(c["Matrícula"])];
    return { t: rec ? rec.getTime() : 0, received: rec ? Utilities.formatDate(rec, tz, "dd MMM yyyy HH:mm") : "", date: fmtDate_(asDate_(c["Date"])),
      reg: v ? v.reg : prettyReg_(c["Matrícula"]), make: v ? v.make : c["Vehicle"], site: v ? v.site : c["Department"], km: num_(c["Km"]),
      by: [c["Inspector"], c["Second person (lights)"]].filter(String).join(" / "), type: typeTxt_(c, "Check type"), result: c["Result"],
      problems: num_(c["Problems"]) || 0, details: String(c["Problem details"] || ""), starts: c["Vehicle starts"] || "", running: c["Running well"] || "",
      warnings: String(c["Warnings"] || ""), edits: num_(c["Edits"]) || 0, notes: String(c["Controller notes"] || ""), id: String(c["Submission ID"]),
      closed: String(c["Faults closed"] || ""), faults: faultsOf[String(c["Submission ID"])] || [] };
  }).sort(function (a, b) { return b.t - a.t; }).slice(0, 40);
  checks.forEach(function (c) {   // every fault from this check fixed → treat the check as closed, even if nobody typed "Faults closed"
    const fs = c.faults, last = fs.reduce(function (m, f) { return f.t > m.t ? f : m; }, { t: 0 });
    if (!c.closed && fs.length && fs.every(function (f) { return /^closed$/i.test(f.status); })) c.closed = "All fixed – last " + last.on;
    c.open = fs.filter(function (f) { return !/^closed$/i.test(f.status); }).length;
    fs.forEach(function (f) { delete f.t; });
  });
  return { ok: true, fleet: fleet, defects: defects, workshops: Object.keys(workshops).sort(), parts: parts, recent: recent, work: work,
    checks: checks, types: WORK_TYPES, currency: state.set["Currency"],
    me: { name: login.name, all: login.all, groups: login.groups,
      groupSites: groups_(ss).reduce(function (o, g) { o[g.name] = g.sites; return o; }, {}) } };
}

/** The newest driver check on a vehicle, for the controller's vehicle page (starting first). */
function lastCheckInfo_(v) {
  if (!v.checks.length) return null;
  const c = v.checks.slice().sort(function (a, b) { return (a.date || 0) - (b.date || 0); }).pop();
  return { date: c.date ? fmtDate_(c.date) : "", km: c.km || null, type: c.type || "", result: c.result || "", starts: c.starts,
    running: c.running, knowsWhy: c.knowsWhy, by: c.by, sid: c.sid, closed: c.closed || "", days: c.date ? daysBetween_(c.date, new Date()) : null };
}

/** POST {kind:"work"} from the controller page. */
function saveWork_(ss, body) {
  const wl = getFleetSheet_(ss, "Work Log", WORK_HEADERS);
  if (findRow_(wl, body.id)) return { ok: true, duplicate: true };
  const now = new Date(), row = body.row || {};
  const fr = table_(ss, "Fleet").rows.filter(function (f) { return normReg_(f["Matrícula"]) === normReg_(row["Matrícula"]); })[0];
  const v = fr ? { make: fr["Make"], site: String(fr["Site"] || "").trim() } : null;
  const parts = (body.parts || []).filter(function (p) { return p.part; });
  const partsCost = parts.reduce(function (t, p) { return t + (Number(p.qty) || 1) * (Number(p.unit) || 0); }, 0);
  const labour = Number(row["Labour cost"]) || 0, other = Number(row["Other cost"]) || 0;
  let total = partsCost + labour + other;
  if (!total && num_(row["Total cost"])) total = num_(row["Total cost"]);

  // invoice → Drive
  let invoice = "";
  if (body.invoice && body.invoice.data) {
    const root = folderByName_(INVOICE_FOLDER_NAME, "INVOICE_FOLDER_ID");
    const reg = prettyReg_(row["Matrícula"]);
    const it = root.getFoldersByName(reg), vf = it.hasNext() ? it.next() : root.createFolder(reg);
    const ext = (body.invoice.name || "").split(".").pop() || "pdf";
    const file = vf.createFile(Utilities.newBlob(Utilities.base64Decode(body.invoice.data), body.invoice.mime || "application/pdf",
      (row["Date"] || "") + " " + reg + (row["Invoice no."] ? " inv " + row["Invoice no."] : "") + "." + ext));
    invoice = '=HYPERLINK("' + file.getUrl() + '","View invoice")';
  }

  // close defects the controller ticked
  const closed = [];
  if (body.close && body.close.length) {
    const ds = ss.getSheetByName("Defects"), dh = headers_(ds);
    body.close.forEach(function (c) {
      const cur = readRow_(ds, Number(c.r));
      if (String(cur["Submission ID"]) !== String(c.sid) || String(cur["Item"]) !== String(c.item)) return; // row moved – skip safely
      writeRow_(ds, Number(c.r), { "Status": c.status || "Closed", "Action taken": c.action || ("Work " + body.id), "Closed on": c.status === "In progress" ? "" : now });
      closed.push(c.item + (c.status === "In progress" ? " (in progress)" : ""));
    });
  }

  appendRow_(wl, {
    "Received": now, "Work ID": body.id, "Date": row["Date"], "Matrícula": prettyReg_(row["Matrícula"]),
    "Vehicle": v ? v.make : (row["Vehicle"] || ""), "Site": v ? v.site : (row["Site"] || ""), "Type": row["Type"],
    "Km": row["Km"] ? Number(row["Km"]) : "", "Workshop": row["Workshop"], "Work done": row["Work done"],
    "Parts": parts.length ? parts.map(function (p) { return (p.qty || 1) + " × " + p.part + (p.partNo ? " (" + p.partNo + ")" : ""); }).join("\n") : (row["Parts"] || ""),
    "Parts cost": partsCost || "", "Labour cost": labour || "", "Other cost": other || "", "Total cost": total || "",
    "Invoice no.": row["Invoice no."], "Invoice": invoice, "Follow-up needed": (body.followups || []).join("\n"),
    "Defects closed": closed.join("\n"), "Entered by": row["Entered by"], "Source": row["Source"] || "Controller page", "Notes": row["Notes"] || ""
  });
  const wh = headers_(wl), lr = wl.getLastRow();
  ["Parts cost", "Labour cost", "Other cost", "Total cost", "Km"].forEach(function (k) { wl.getRange(lr, wh.indexOf(k) + 1).setNumberFormat("#,##0"); });
  wl.getRange(lr, 1, 1, wh.length).setVerticalAlignment("top");
  ["Work done", "Parts", "Follow-up needed", "Defects closed", "Notes"].forEach(function (k) { wl.getRange(lr, wh.indexOf(k) + 1).setWrap(true); });

  if (parts.length) {
    const ps = getFleetSheet_(ss, "Parts Used", PARTS_HEADERS);
    parts.forEach(function (p) {
      const q = Number(p.qty) || 1, u = Number(p.unit) || 0;
      appendRow_(ps, { "Work ID": body.id, "Date": row["Date"], "Matrícula": prettyReg_(row["Matrícula"]), "Site": v ? v.site : "",
        "Part": p.part, "Part no.": p.partNo || "", "Qty": q, "Unit cost": u || "", "Line cost": u ? q * u : "", "Workshop": row["Workshop"] });
    });
  }
  // follow-ups become open items in Defects so they stay on the list until done
  if (body.followups && body.followups.length) {
    const ds = getSheet_(ss, "Defects");
    body.followups.forEach(function (f, i) {
      appendRow_(ds, { "Received": now, "Submission ID": body.id, "Date": row["Date"], "Vehicle": v ? v.make : "", "Matrícula": prettyReg_(row["Matrícula"]),
        "Km": row["Km"] ? Number(row["Km"]) : "", "Item": "Follow-up " + (i + 1), "Problem": f, "Photo": "", "Reported by": (row["Entered by"] || "Controller") + " (controller)",
        "Status": "Open", "Action taken": "", "Closed on": "" });
    });
  }
  writeFleet_(ss, fleetState_(ss), true);
  return { ok: true, total: total };
}

function getFleetSheet_(ss, name, headers) {
  return ss.getSheetByName(name) || newSheet_(ss, name, headers, "#1e8e4e");
}
function folderByName_(name, prop) {
  const props = PropertiesService.getScriptProperties(), id = props.getProperty(prop);
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  const f = DriveApp.createFolder(name); props.setProperty(prop, f.getId()); return f;
}
function controllerOk_(ss, key) {
  const k = String(settings_(ss)["Controller key"] || "");
  return k && String(key || "") === k;
}

// ---------------------------------------------------------------- accounts page
const RUNNING_HEADERS = ["Received", "Cost ID", "Date", "Matrícula", "Vehicle", "Site", "Category", "Description", "Amount",
  "Litres", "Km", "Supplier", "Invoice no.", "Invoice", "Entered by", "Notes"];
const RUNNING_CATEGORIES = ["Fuel", "Insurance", "Imposto", "Inspection", "Tyres", "Tolls", "Fines", "Other"];

/** Adds the Accounts key to Settings and the Running Costs tab the first time the accounts page is used. */
function ensureAccounts_(ss) {
  const st = ss.getSheetByName("Settings");
  if (st) {
    const names = st.getLastRow() > 1 ? st.getRange(2, 1, st.getLastRow() - 1, 1).getValues().map(function (r) { return String(r[0]).trim(); }) : [];
    if (names.indexOf("Accounts key") < 0) {
      st.appendRow(["Accounts key", Utilities.getUuid().replace(/-/g, "").slice(0, 10),
        "Typed once into the accounts page on the PC. Change it here to lock out old PCs."]);
      st.getRange(st.getLastRow(), 3).setWrap(true).setFontColor("#5d6b7a");
    }
  }
  if (!ss.getSheetByName("Running Costs")) {
    const rc = newSheet_(ss, "Running Costs", RUNNING_HEADERS, "#7b5e00");
    rc.getRange(2, RUNNING_HEADERS.indexOf("Category") + 1, 2000, 1)
      .setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(RUNNING_CATEGORIES, false).build());
  }
}
function accountsOk_(ss, key) {
  const k = String(settings_(ss)["Accounts key"] || "");
  return k && String(key || "") === k;
}
function isoDate_(d) { return d ? Utilities.formatDate(d, tz_(), "yyyy-MM-dd") : ""; }
/** Pulls the URL out of a =HYPERLINK("url","text") formula. */
function linkOf_(f) { const m = /HYPERLINK\("([^"]+)"/i.exec(String(f || "")); return m ? m[1] : ""; }
/** Same as table_ but HYPERLINK formulas in the given columns come back as their URL. */
function tableLinks_(ss, name, linkCols) {
  const t = table_(ss, name);
  if (!t.sh || !t.rows.length) return t;
  linkCols.forEach(function (k) {
    const c = t.h.indexOf(k); if (c < 0) return;
    const f = t.sh.getRange(2, c + 1, t.rows.length, 1).getFormulas();
    t.rows.forEach(function (r, i) { r[k] = linkOf_(f[i][0]); });
  });
  return t;
}

/** GET ?action=accounts&akey=… – everything the accounts page needs. */
function accountsData_(ss) {
  const set = settings_(ss);
  const fleetRows = uniqueFleet_(table_(ss, "Fleet").rows);
  const site = {}, make = {};
  const fleet = fleetRows.map(function (v) {
    const reg = prettyReg_(v["Matrícula"]); site[normReg_(reg)] = String(v["Site"] || "").trim(); make[normReg_(reg)] = v["Make"];
    return { reg: reg, make: v["Make"], site: String(v["Site"] || "").trim(), active: String(v["Active"] || "Yes").toLowerCase() !== "no" };
  });
  const siteOf = function (reg, fallback) { return site[normReg_(reg)] || String(fallback || "").trim(); };
  const n = function (x) { const v = num_(x); return v === null || v === undefined || isNaN(v) ? null : v; };

  const jobs = [], linked = {};
  tableLinks_(ss, "Work Log", ["Invoice"]).rows.forEach(function (w) {
    if (!normReg_(w["Matrícula"])) return;
    const id = String(w["Work ID"] || ""); linked[id] = 1;
    const total = n(w["Total cost"]);
    jobs.push({ id: id, date: isoDate_(asDate_(w["Date"])), reg: prettyReg_(w["Matrícula"]), make: w["Vehicle"] || make[normReg_(w["Matrícula"])] || "",
      site: siteOf(w["Matrícula"], w["Site"]), type: w["Type"] || "", km: n(w["Km"]), workshop: w["Workshop"] || "",
      work: String(w["Work done"] || ""), parts: String(w["Parts"] || ""), partsCost: n(w["Parts cost"]), labour: n(w["Labour cost"]),
      other: n(w["Other cost"]), total: total, invNo: String(w["Invoice no."] || ""), invoice: w["Invoice"] || "",
      enteredBy: w["Entered by"] || "", source: w["Source"] || "", costedBy: w["Costed by"] || "", notes: w["Notes"] || "",
      needsCost: !total });
  });
  // service records from the supervisor app that have not been costed yet (no Work Log row)
  const sr = table_(ss, "Service Records");
  sr.rows.forEach(function (r) {
    const sid = String(r["Submission ID"] || ""); if (!sid || !normReg_(r["Matrícula"]) || linked["SR-" + sid]) return;
    const parts = sr.h.filter(function (k) { return r[k] === "✓" && !/–/.test(k); })
      .map(function (k) { const pn = r[k + " – qty & part no."]; return k + (pn ? " (" + pn + ")" : ""); }).concat(tyreLines_(r));
    jobs.push({ id: "SR-" + sid, date: isoDate_(asDate_(r["Date"])), reg: prettyReg_(r["Matrícula"]), make: r["Vehicle"] || make[normReg_(r["Matrícula"])] || "",
      site: siteOf(r["Matrícula"]), type: r["Type of work"] || "Service", km: n(r["Km"]), workshop: r["Workshop / mechanic"] || "",
      work: [String(r["Type of work – other"] || ""), String(r["Remarks"] || "")].filter(String).join("\n"), parts: parts.join("\n"), partsCost: null, labour: null, other: null, total: null,
      invNo: "", invoice: "", enteredBy: r["Entered by"] || "", source: "Supervisor app", costedBy: "", notes: "", needsCost: true });
  });
  const running = tableLinks_(ss, "Running Costs", ["Invoice"]).rows.filter(function (c) { return normReg_(c["Matrícula"]); }).map(function (c) {
    return { id: String(c["Cost ID"] || ""), date: isoDate_(asDate_(c["Date"])), reg: prettyReg_(c["Matrícula"]), make: c["Vehicle"] || make[normReg_(c["Matrícula"])] || "",
      site: siteOf(c["Matrícula"], c["Site"]), category: c["Category"] || "Other", desc: c["Description"] || "", amount: n(c["Amount"]),
      litres: n(c["Litres"]), km: n(c["Km"]), supplier: c["Supplier"] || "", invNo: String(c["Invoice no."] || ""), invoice: c["Invoice"] || "",
      enteredBy: c["Entered by"] || "", notes: c["Notes"] || "" };
  });
  const suppliers = {}; running.forEach(function (c) { if (c.supplier) suppliers[c.supplier] = 1; });
  const workshops = {}; jobs.forEach(function (j) { if (j.workshop) workshops[j.workshop] = 1; });
  return { ok: true, fleet: fleet, jobs: jobs, running: running, categories: RUNNING_CATEGORIES, currency: set["Currency"],
    suppliers: Object.keys(suppliers).sort(), workshops: Object.keys(workshops).sort() };
}

/** Saves an invoice file to Drive (Vehicle Invoices/<reg>/) and returns a HYPERLINK formula. */
function saveInvoiceFile_(inv, date, reg, invNo) {
  if (!inv || !inv.data) return "";
  const root = folderByName_(INVOICE_FOLDER_NAME, "INVOICE_FOLDER_ID");
  const it = root.getFoldersByName(reg), vf = it.hasNext() ? it.next() : root.createFolder(reg);
  const ext = (inv.name || "").split(".").pop() || "pdf";
  const file = vf.createFile(Utilities.newBlob(Utilities.base64Decode(inv.data), inv.mime || "application/pdf",
    (date || "") + " " + reg + (invNo ? " inv " + invNo : "") + "." + ext));
  return '=HYPERLINK("' + file.getUrl() + '","View invoice")';
}
/** Row number of the row whose <col> equals id (0 if none). */
function findByCol_(sh, col, id) {
  const h = headers_(sh), c = h.indexOf(col) + 1;
  if (!c || sh.getLastRow() < 2) return 0;
  const f = sh.getRange(2, c, sh.getLastRow() - 1, 1).createTextFinder(String(id)).matchEntireCell(true).findNext();
  return f ? f.getRow() : 0;
}
function money_(v) { const x = Number(v); return v === "" || v === null || v === undefined || isNaN(x) ? "" : x; }

/** POST {kind:"jobcost"} – costs for a workshop job (Work Log row, or a supervisor service record). */
function saveJobCost_(ss, body) {
  const wl = getFleetSheet_(ss, "Work Log", WORK_HEADERS), c = body.costs || {}, now = new Date();
  const partsCost = money_(c.parts), labour = money_(c.labour), other = money_(c.other);
  const total = (Number(partsCost) || 0) + (Number(labour) || 0) + (Number(other) || 0);
  if (!total) return { ok: false, error: "Enter at least one cost." };
  let r = findByCol_(wl, "Work ID", body.id);
  let cur = r ? readRow_(wl, r) : null;
  if (!r) {
    if (!/^SR-/.test(body.id)) return { ok: false, error: "Job not found – press Refresh." };
    const sid = body.id.slice(3), sr = getSheet_(ss, "Service Records"), sRow = findRow_(sr, sid);
    if (!sRow) return { ok: false, error: "Service record not found – press Refresh." };
    const s = readRow_(sr, sRow), h = headers_(sr);
    const fr = table_(ss, "Fleet").rows.filter(function (f) { return normReg_(f["Matrícula"]) === normReg_(s["Matrícula"]); })[0];
    const parts = h.filter(function (k) { return s[k] === "✓" && !/–/.test(k); })
      .map(function (k) { const pn = s[k + " – qty & part no."]; return k + (pn ? " (" + pn + ")" : ""); }).concat(tyreLines_(s));
    appendRow_(wl, { "Received": now, "Work ID": body.id, "Date": s["Date"], "Matrícula": prettyReg_(s["Matrícula"]),
      "Vehicle": fr ? fr["Make"] : (s["Vehicle"] || ""), "Site": fr ? String(fr["Site"] || "").trim() : "", "Type": s["Type of work"] || "Service",
      "Km": s["Km"] || "", "Workshop": s["Workshop / mechanic"] || "", "Work done": [String(s["Type of work – other"] || ""), String(s["Remarks"] || "")].filter(String).join("\n"), "Parts": parts.join("\n"),
      "Entered by": s["Entered by"] || "", "Source": "Supervisor app (service record " + sid + ")", "Notes": "" });
    r = wl.getLastRow(); cur = readRow_(wl, r);
  }
  const reg = prettyReg_(cur["Matrícula"]);
  const upd = { "Parts cost": partsCost, "Labour cost": labour, "Other cost": other, "Total cost": total,
    "Costed by": body.by || "", "Costed on": now };
  if (c.invNo !== undefined) upd["Invoice no."] = c.invNo;
  if (c.workshop) upd["Workshop"] = c.workshop;
  if (c.notes) upd["Notes"] = [cur["Notes"], "Accounts: " + c.notes].filter(Boolean).join("\n");
  const inv = saveInvoiceFile_(body.invoice, isoDate_(asDate_(cur["Date"])), reg, c.invNo || cur["Invoice no."]);
  if (inv) upd["Invoice"] = inv;
  writeRow_(wl, r, upd);
  const wh = headers_(wl);
  ["Parts cost", "Labour cost", "Other cost", "Total cost", "Km"].forEach(function (k) { if (wh.indexOf(k) >= 0) wl.getRange(r, wh.indexOf(k) + 1).setNumberFormat("#,##0.##"); });
  wl.getRange(r, 1, 1, wh.length).setVerticalAlignment("top");
  return { ok: true, total: total, row: r };
}

/** POST {kind:"running"} – add, change or delete a running cost (fuel, insurance, tolls…). */
function saveRunningCost_(ss, body) {
  ensureAccounts_(ss);
  const sh = ss.getSheetByName("Running Costs"), now = new Date();
  const r = findByCol_(sh, "Cost ID", body.id);
  if (body.del) { if (r) sh.deleteRow(r); return { ok: true, deleted: !!r }; }
  const row = body.row || {};
  if (!normReg_(row["Matrícula"]) || !row["Date"] || money_(row["Amount"]) === "") return { ok: false, error: "Vehicle, date and amount are needed." };
  const fr = table_(ss, "Fleet").rows.filter(function (f) { return normReg_(f["Matrícula"]) === normReg_(row["Matrícula"]); })[0];
  const reg = prettyReg_(row["Matrícula"]);
  const o = { "Cost ID": body.id, "Date": row["Date"], "Matrícula": reg, "Vehicle": fr ? fr["Make"] : (row["Vehicle"] || ""),
    "Site": fr ? String(fr["Site"] || "").trim() : (row["Site"] || ""), "Category": row["Category"] || "Other",
    "Description": row["Description"] || "", "Amount": money_(row["Amount"]), "Litres": money_(row["Litres"]), "Km": money_(row["Km"]),
    "Supplier": row["Supplier"] || "", "Invoice no.": row["Invoice no."] || "", "Entered by": row["Entered by"] || "", "Notes": row["Notes"] || "" };
  const inv = saveInvoiceFile_(body.invoice, row["Date"], reg, row["Invoice no."]);
  if (inv) o["Invoice"] = inv;
  let at = r;
  if (r) writeRow_(sh, r, o);
  else { o["Received"] = now; if (!inv) o["Invoice"] = ""; appendRow_(sh, o); at = sh.getLastRow(); }
  const h = headers_(sh);
  ["Amount", "Litres", "Km"].forEach(function (k) { sh.getRange(at, h.indexOf(k) + 1).setNumberFormat("#,##0.##"); });
  return { ok: true, row: at };
}

// =====================================================================================
//  INSTANT EMAIL TO THE FLEET CONTROLLER – every check and service report from the phones
//  Address(es) in Settings ▸ "Fleet controller email" (several allowed, separated by commas).
// =====================================================================================
const CONTROLLER_EMAIL_SETTING = "Fleet controller email";
const CONTROLLER_PAGE_URL = "https://dm27.com/fleet/app/controller/";

/** Adds a Settings row the first time it is needed; returns the current value. */
function ensureSetting_(ss, name, value, help) {
  const st = ss.getSheetByName("Settings");
  if (!st) return "";
  const n = st.getLastRow() > 1 ? st.getLastRow() - 1 : 0;
  const rows = n ? st.getRange(2, 1, n, 2).getValues() : [];
  for (let i = 0; i < rows.length; i++) if (String(rows[i][0]).trim() === name) return String(rows[i][1] || "").trim();
  st.appendRow([name, value, help]);
  st.getRange(st.getLastRow(), 3).setWrap(true).setFontColor("#5d6b7a");
  return String(value || "").trim();
}

// ---------------------------------------------------------------- WhatsApp alert (CallMeBot)
const WA_TO_SETTING = "WhatsApp alerts to", WA_KEY_SETTING = "WhatsApp API key (CallMeBot)";
/** Numbers and CallMeBot keys from Settings, matched in order: "+258823137210, +33…" and "123456, 789012". */
function waTargets_(ss) {
  const to = ensureSetting_(ss, WA_TO_SETTING, "",
    "Gets a WhatsApp for every new vehicle check. Number with country code, e.g. +258823137210. Several allowed, separated by commas. Leave blank to switch off.");
  const keys = ensureSetting_(ss, WA_KEY_SETTING, "",
    "One CallMeBot key per number above, same order. To get one: on that phone, add +34 644 66 32 62 to contacts and send it the WhatsApp “I allow callmebot to send me messages”. The reply holds the key.");
  const nums = String(to).split(/[,;]+/).map(function (x) { return x.replace(/[^\d+]/g, ""); }).filter(String);
  const ks = String(keys).split(/[,;\s]+/).filter(String);
  return nums.map(function (n, i) { return { phone: n, key: ks[i] || "" }; }).filter(function (t) { return t.key; });
}
function whatsappSend_(t, text) {
  const url = "https://api.callmebot.com/whatsapp.php?phone=" + encodeURIComponent(t.phone) + "&apikey=" + encodeURIComponent(t.key) + "&text=" + encodeURIComponent(text);
  const r = UrlFetchApp.fetch(url, { muteHttpExceptions: true, followRedirects: true });
  if (r.getResponseCode() >= 300) console.warn("CallMeBot " + r.getResponseCode() + ": " + r.getContentText().slice(0, 200));
  return r.getResponseCode();
}
function whatsappCheck_(ss, body, row) {
  const targets = waTargets_(ss);
  if (!targets.length) return;
  const tz = ss.getSpreadsheetTimeZone(), dt = asDate_(row["Date"]);
  const reg = String(row["Matrícula"] || ""), problems = (body.defects || []).map(function (x) { return x.row; });
  const noStart = row["Vehicle starts"] === "No";
  const lines = [
    (noStart ? "⛔" : problems.length ? "⚠️" : "✅") + " *" + (row["Check type"] === FAULT_REPORT ? "Fault report" : "Vehicle check") + " – " + reg + "*",
    [row["Vehicle"], row["Department"]].filter(String).join(" · "),
    [typeTxt_(row, "Check type"), dt ? Utilities.formatDate(dt, tz, "dd/MM/yyyy") : "", row["Km"] !== "" && row["Km"] !== undefined ? fmtNum_(row["Km"]) + " km" : ""].filter(String).join(" · "),
    "By: " + [row["Inspector"], row["Second person (lights)"]].filter(String).join(" / ")
  ];
  if (noStart) lines.push("*WILL NOT START*");
  if (problems.length) {
    lines.push("*" + problems.length + " problem" + (problems.length > 1 ? "s" : "") + ":*");
    problems.slice(0, 12).forEach(function (p) { lines.push("• " + p["Item"] + ": " + p["Problem"]); });
    if (problems.length > 12) lines.push("… and " + (problems.length - 12) + " more");
  } else lines.push("All OK");
  if (row["Warnings"]) lines.push("Note: " + row["Warnings"]);
  if (row["Remarks"]) lines.push("Remarks: " + String(row["Remarks"]).slice(0, 300));
  lines.push(CONTROLLER_PAGE_URL + "#vehicle/" + encodeURIComponent(normReg_(reg)));
  const text = lines.filter(String).join("\n");
  targets.forEach(function (t) { whatsappSend_(t, text); });
}
/** Menu: send a test WhatsApp to every number set up in Settings. */
function testWhatsApp() {
  const ss = SpreadsheetApp.getActiveSpreadsheet(), targets = waTargets_(ss);
  const res = targets.map(function (t) { return t.phone + " → " + whatsappSend_(t, "✅ DM27 Fleet test – WhatsApp alerts for vehicle checks are working."); });
  try { SpreadsheetApp.getUi().alert(res.length ? "Test sent:\n" + res.join("\n") + "\n\n(200 = accepted by CallMeBot)" : "No WhatsApp number with a key yet – fill in “" + WA_TO_SETTING + "” and “" + WA_KEY_SETTING + "” on the Settings tab."); } catch (e) {}
  return res;
}

function notifyController_(ss, body, row, isEdit, folder, byRef) {
  const to = ensureSetting_(ss, CONTROLLER_EMAIL_SETTING, "",
    "Gets an email straight away for every vehicle check and service report sent from the phones. Several addresses allowed, separated by commas. Leave blank to switch off.");
  if (!to) return;
  const tz = ss.getSpreadsheetTimeZone();
  const d = function (v) {
    const x = asDate_(v);
    return x ? Utilities.formatDate(x, tz, "dd MMM yyyy") : esc_(v);
  };
  const reg = row["Matrícula"] || "", veh = row["Vehicle"] || "";
  const line = function (k, v) { return v === "" || v === null || v === undefined ? "" : '<tr><td style="padding:4px 12px 4px 0;color:#5d6b7a;vertical-align:top">' + esc_(k) + '</td><td style="padding:4px 0;vertical-align:top"><b>' + v + "</b></td></tr>"; };
  const link = function (url, text) { return '<a href="' + url + '">' + esc_(text) + "</a>"; };
  const photosUrl = folder ? folder.getUrl() : "";
  let subj, banner, h = "";

  if (body.sheet === "Checklists") {
    const problems = (body.defects || []).map(function (x) { return x.row; });
    const noStart = row["Vehicle starts"] === "No";
    const flag = noStart ? "WILL NOT START" : problems.length ? problems.length + " problem" + (problems.length > 1 ? "s" : "") : "All OK";
    subj = (problems.length ? "⚠ " : "✓ ") + (row["Check type"] === FAULT_REPORT ? "Fault report " : "Vehicle check ") + reg + " – " + flag + (isEdit ? " (edited)" : "");
    banner = noStart ? ["#c62828", "⛔ Vehicle will not start"] : problems.length ? ["#c62828", "⚠ " + flag + " found"] : ["#1e8e4e", "✓ All OK"];
    h += line("Vehicle", esc_(reg + (veh ? " – " + veh : "")));
    h += line("Site / department", esc_(row["Department"]));
    h += line("Date", d(row["Date"]));
    h += line("Km", row["Km"] !== "" ? esc_(fmtNum_(row["Km"])) : "");
    h += line("Check type", esc_(typeTxt_(row, "Check type")));
    h += line("Checked by", esc_([row["Inspector"], row["Second person (lights)"]].filter(String).join(" / ")));
    h += line("Starts", esc_(row["Vehicle starts"]) + (row["Running well"] ? " · running well: " + esc_(row["Running well"]) : "") +
      (row["Knows why it won't start"] ? " · knows why: " + esc_(row["Knows why it won't start"]) : ""));
    h += line("Warnings", esc_(row["Warnings"]));
    if (row["Work done"]) h += line("Work done", esc_(row["Work done"]).replace(/\n/g, "<br>"));
    h += "</table>";
    if (problems.length) {
      h += '<h3 style="color:#c62828;margin:18px 0 6px">Problems</h3><ul style="margin:0;padding-left:20px">';
      body.defects.forEach(function (x) {
        const urls = byRef[x.ref] || [];
        h += "<li style=\"margin-bottom:6px\"><b>" + esc_(x.row["Item"]) + "</b>: " + esc_(x.row["Problem"]) +
          (urls.length ? " – " + urls.map(function (u, i) { return link(u, "photo" + (urls.length > 1 ? " " + (i + 1) : "")); }).join(", ") : "") + "</li>";
      });
      h += "</ul>";
    }
  } else {
    subj = "🔧 Service report " + reg + (isEdit ? " (edited)" : "");
    banner = ["#0b3d5c", "🔧 Service / repair report"];
    h += line("Vehicle", esc_(reg + (veh ? " – " + veh : "")));
    h += line("Date", d(row["Date"]));
    h += line("Km", row["Km"] !== "" ? esc_(fmtNum_(row["Km"])) : "");
    h += line("Workshop / mechanic", esc_(row["Workshop / mechanic"]));
    h += line("Entered by", esc_(row["Entered by"]));
    h += "</table>";
    const done = [];
    Object.keys(row).forEach(function (k) {
      if (row[k] === "✓" || row[k] === "X") {
        const pn = row[k + " – qty & part no."];
        done.push("<li>" + (row[k] === "X" ? '<span style="color:#c62828">✗</span> ' : "✓ ") + esc_(k) + (pn ? " – " + esc_(pn) : "") + "</li>");
      }
    });
    if (done.length) h += '<h3 style="margin:18px 0 6px">Parts / work</h3><ul style="margin:0;padding-left:20px">' + done.join("") + "</ul>";
  }
  if (row["Remarks"]) h += '<h3 style="margin:18px 0 6px">Remarks</h3><p style="margin:0;white-space:pre-wrap">' + esc_(row["Remarks"]) + "</p>";
  const links = [link(CONTROLLER_PAGE_URL + "#vehicle/" + encodeURIComponent(normReg_(reg)), "Open the vehicle page"),
    link(ss.getUrl() + "#gid=" + ss.getSheetByName(body.sheet).getSheetId(), "Open in the sheet")];
  if (photosUrl) links.push(link(photosUrl, "All photos"));
  const html = '<div style="font-family:Arial,sans-serif;font-size:14px;color:#1b2430;max-width:640px">' +
    '<div style="background:' + banner[0] + ';color:#fff;padding:12px 16px;border-radius:8px;font-size:17px;font-weight:bold">' + esc_(banner[1]) + (isEdit ? " (edited by the driver)" : "") + "</div>" +
    '<table style="border-collapse:collapse;margin-top:12px">' + h +
    '<p style="margin-top:18px">' + links.join(" · ") + "</p>" +
    '<p style="color:#5d6b7a;font-size:12px;margin-top:20px">Automatic email from DM27 Fleet. To change who gets these, edit "' + CONTROLLER_EMAIL_SETTING + '" on the Settings tab.</p></div>';
  sendMail_(to, subj, "This email needs HTML to display. Open the sheet: " + ss.getUrl(), { htmlBody: html, name: "DM27 Fleet" });
}

// =====================================================================================
//  GROUPS, LOGINS, OPERATIONAL STATUS, PRINTABLE REPORTS (Tabs 1–4), COST LISTS, MONDAY PDF
// =====================================================================================
const GROUP_HEADERS = ["Group", "Sites", "Monday email to", "Notes"];
const LOGIN_HEADERS = ["Name", "Key", "Sees", "Active", "Notes"];
const VSTATUS_HEADERS = ["Changed on", "Matrícula", "Set to", "By", "Note"];
const HISTORY_HEADERS = ["Matrícula", "Make", "Site", "Service no.", "Scheduled km", "Actual km", "Date", "Date note", "Source"];
const START_ITEM_ = "Vehicle starts & runs";
const DISC_COLS_ = [["Insurance", "Insurance disc on windscreen", "Insurance expires"],
  ["Inspection", "Inspection disc on windscreen", "Inspection expires"],
  ["Imposto", "Imposto disc on windscreen", "Imposto expires"]];
const ALL_GROUPS_ = "All groups";

function newKey_() { return Utilities.getUuid().replace(/-/g, "").slice(0, 10); }

/** Creates the Groups and Logins tabs the first time they are needed. */
function ensureGroups_(ss) {
  if (!ss.getSheetByName("Groups")) {
    const g = newSheet_(ss, "Groups", GROUP_HEADERS, "#0b3d5c");
    g.getRange(2, 1, 5, 4).setValues([
      ["Maputo", "Maputo", "", "Sites = the Site names on the Fleet tab, separated by commas"],
      ["Beira", "Beira", "", ""],
      ["Nacala & Pemba", "Nacala, Pemba", "", ""],
      ["SB2 – UPS", "SB2 Maputo", "", ""],
      ["LBH Xpress", "", "", "Add the Site name(s) here once the Xpress vehicles are on the Fleet tab"]]);
    [160, 200, 380, 420].forEach(function (w, i) { g.setColumnWidth(i + 1, w); });
    g.getRange(1, 3).setNote("Who gets the Monday PDF (Tab 1 + Tab 2) for this group. Several addresses allowed, separated by commas.");
  }
  if (!ss.getSheetByName("Logins")) {
    const l = newSheet_(ss, "Logins", LOGIN_HEADERS, "#0b3d5c");
    const master = String(settings_(ss)["Controller key"] || newKey_());
    l.getRange(2, 1, 9, 5).setValues([
      ["Rod Morgan", master, ALL_GROUPS_, "Yes", "Same key as Settings ▸ Controller key, so existing PCs keep working"],
      ["Accounts", newKey_(), ALL_GROUPS_, "Yes", ""],
      ["Athol", newKey_(), ALL_GROUPS_, "Yes", ""],
      ["Jacques (CFO)", newKey_(), ALL_GROUPS_, "Yes", ""],
      ["Area managers", newKey_(), ALL_GROUPS_, "Yes", "Copy this row once per manager to give each their own key"],
      ["Maputo team", newKey_(), "Maputo", "Yes", ""],
      ["Beira team", newKey_(), "Beira", "Yes", ""],
      ["Nacala & Pemba team", newKey_(), "Nacala & Pemba", "Yes", ""],
      ["SB2 – UPS team", newKey_(), "SB2 – UPS", "Yes", ""]]);
    l.getRange(2, 4, 300, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(["Yes", "No"], true).build());
    [180, 120, 220, 70, 460].forEach(function (w, i) { l.setColumnWidth(i + 1, w); });
    l.getRange(1, 3).setNote('"All groups", or one or more group names from the Groups tab separated by commas.');
    l.getRange(1, 2).setNote("Typed once into the controller page. Change a key to lock that person out; set Active to No to switch them off.");
  }
}

function groups_(ss) {
  return table_(ss, "Groups").rows.filter(function (g) { return String(g["Group"] || "").trim(); }).map(function (g) {
    return { name: String(g["Group"]).trim(),
      sites: String(g["Sites"] || "").split(",").map(function (s) { return s.trim().toLowerCase(); }).filter(String),
      to: String(g["Monday email to"] || "").split(/[,;\s]+/).filter(function (x) { return /@/.test(x); }) };
  });
}

/** Who is this key? → { name, all, groups:[names], sites:[lower-case site names] } or null. */
function loginFor_(ss, key) {
  key = String(key || "").trim(); if (!key) return null;
  ensureGroups_(ss);
  const set = settings_(ss), gs = groups_(ss);
  const allGroups = { name: "", all: true, groups: gs.map(function (g) { return g.name; }), sites: [] };
  const hit = table_(ss, "Logins").rows.filter(function (r) { return String(r["Key"]).trim() === key && String(r["Active"]).toLowerCase() !== "no"; })[0];
  if (hit) {
    const sees = String(hit["Sees"] || "").trim();
    if (!sees || /^all/i.test(sees)) return Object.assign(allGroups, { name: String(hit["Name"]) });
    const names = sees.split(",").map(function (s) { return s.trim().toLowerCase(); });
    const mine = gs.filter(function (g) { return names.indexOf(g.name.toLowerCase()) >= 0; });
    return { name: String(hit["Name"]), all: false, groups: mine.map(function (g) { return g.name; }),
      sites: [].concat.apply([], mine.map(function (g) { return g.sites; })) };
  }
  if (String(set["Controller key"] || "") === key) return Object.assign(allGroups, { name: "Fleet controller" });
  if (String(set["Accounts key"] || "") === key) return Object.assign(allGroups, { name: "Accounts" });
  return null;
}
function canSee_(login, site) { return !!login && (login.all || login.sites.indexOf(String(site || "").trim().toLowerCase()) >= 0); }
function groupSites_(ss, groupName) {
  const g = groups_(ss).filter(function (x) { return x.name === groupName; })[0];
  return g ? g.sites : null;
}

/** Extra per-vehicle facts used by the reports: operational, discs, extinguisher, full service list. */
function enrichState_(ss, state) {
  const byReg = state.byReg, veh = function (r) { return byReg[normReg_(r)]; };
  // newest driver check (full row) per vehicle
  table_(ss, "Checklists").rows.forEach(function (c) {
    const v = veh(c["Matrícula"]); if (!v) return;
    const d = asDate_(c["Date"]) || asDate_(c["Received"]), rec = c["Received"] instanceof Date ? c["Received"] : d;
    if (!v.full || (d || 0) > (v.full._d || 0) || ((d || 0) - (v.full._d || 0) === 0 && (rec || 0) >= (v.full._rec || 0))) {
      v.full = Object.assign({ _d: d, _rec: rec }, c);
    }
    const ex = asDate_(c["Fire extinguisher expiry"]);
    if (ex && (!v.extFrom || d >= v.extFrom)) { v.extExp = ex; v.extFrom = d; }
  });
  // controller overrides of operational status (newest per vehicle wins)
  table_(ss, "Vehicle Status").rows.forEach(function (s) {
    const v = veh(s["Matrícula"]); if (!v) return;
    const at = s["Changed on"] instanceof Date ? s["Changed on"] : asDate_(s["Changed on"]);
    if (!v.override || (at || 0) >= (v.override.at || 0)) v.override = { to: String(s["Set to"] || ""), at: at, by: s["By"], note: s["Note"] };
  });
  // imported service history (Rod's Service Schedule workbook)
  table_(ss, "Service History").rows.forEach(function (h) {
    const v = veh(h["Matrícula"]); if (!v) return;
    (v.hist = v.hist || []).push({ no: num_(h["Service no."]), sched: num_(h["Scheduled km"]), km: num_(h["Actual km"]),
      date: asDate_(h["Date"]), note: String(h["Date note"] || ""), src: "Service schedule" });
  });
  const svcRec = table_(ss, "Service Records").rows;
  Object.keys(byReg).forEach(function (k) {
    const v = byReg[k], lc = v.full;
    // operational
    const startOpen = lc && String(lc["Vehicle starts"]) === "No" &&
      v.defects.some(function (d) { return d["Item"] === START_ITEM_ && (String(d["Submission ID"]) === String(lc["Submission ID"]) || alsoIds_(d["Also reported in"]).indexOf(String(lc["Submission ID"])) >= 0); });
    const o = v.override, t = function (d) { return d ? fmtDate_(d) : ""; };
    if (o && /^not/i.test(o.to)) { v.operational = false; v.opWhy = "Set by " + (o.by || "controller") + " " + t(o.at) + (o.note ? " – " + o.note : ""); v.opSource = "controller"; }
    else if (o && /^operational/i.test(o.to) && (!lc || (o.at || 0) >= (lc._rec || 0))) { v.operational = true; v.opWhy = "Set by " + (o.by || "controller") + " " + t(o.at) + (o.note ? " – " + o.note : ""); v.opSource = "controller"; }
    else if (startOpen) { v.operational = false; v.opWhy = "Won't start – driver check " + t(lc._d); v.opSource = "auto"; }
    else { v.operational = true; v.opWhy = ""; v.opSource = "auto"; }
    // windscreen discs from the newest check that answered them
    v.discs = {};
    DISC_COLS_.forEach(function (dc) { v.discs[dc[0]] = lc ? String(lc[dc[1]] || "") : ""; });
    // every service we know about, oldest first
    const list = [];
    (v.hist || []).forEach(function (h) { list.push({ km: h.km, date: h.date, sched: h.sched, src: h.src, note: h.note }); });
    svcRec.forEach(function (s) { if (normReg_(s["Matrícula"]) === k && isServiceJob_(s["Type of work"], true)) list.push({ km: num_(s["Km"]), date: asDate_(s["Date"]), src: "Supervisor app" }); });
    v.work.forEach(function (w) { if (isServiceJob_(w.type, false)) list.push({ km: w.km, date: w.date, src: /import/i.test(String(w.row["Entered by"])) ? "Service report" : "Controller" }); });
    const merged = [];
    list.filter(function (s) { return s.km || s.date; }).forEach(function (s) {
      const same = merged.filter(function (m) {
        return (s.km && m.km && Math.abs(s.km - m.km) <= 300) || (!s.km || !m.km) && s.date && m.date && Math.abs(daysBetween_(s.date, m.date)) <= 3;
      })[0];
      if (same) { if (!same.date && s.date) same.date = s.date; if (s.src !== "Service schedule" && s.date) same.date = s.date; if (!same.km && s.km) same.km = s.km; if (!same.sched && s.sched) same.sched = s.sched; if (s.note && !same.note) same.note = s.note; }
      else merged.push(Object.assign({}, s));
    });
    merged.sort(function (a, b) { return (a.km || 0) - (b.km || 0) || (a.date || 0) - (b.date || 0); });
    merged.forEach(function (s, i) {
      const p = merged[i - 1];
      if (!s.sched && p && p.km && v.interval) s.sched = p.km + v.interval;
      s.kmDiff = s.sched && s.km ? s.km - s.sched : null;
      s.driven = p && p.km && s.km ? s.km - p.km : null;
      s.due = p && p.date && v.months ? addMonths_(p.date, v.months) : null;
      s.dayDiff = s.due && s.date ? daysBetween_(s.due, s.date) : null;
    });
    v.svcList = merged;
  });
  return state;
}

// ---------------------------------------------------------------- printable pages
function pageCss_(landscape) {
  return "<style>@page{size:A4 " + (landscape ? "landscape" : "portrait") + ";margin:8mm}" +
    "*{box-sizing:border-box}body{font-family:Arial,Helvetica,sans-serif;color:#1b2430;margin:0;font-size:8.6pt}" +
    ".hd{display:flex;justify-content:space-between;align-items:flex-end;border-bottom:2.5px solid #0b2a40;padding-bottom:4px;margin-bottom:6px}" +
    ".hd h1{font-size:13.5pt;margin:0;color:#0b2a40}.hd .s{font-size:8.5pt;color:#5d6b7a}.hd .r{text-align:right;font-size:8pt;color:#5d6b7a}" +
    "table{border-collapse:collapse;width:100%}th{background:#0b2a40;color:#fff;font-size:7.8pt;text-align:left;padding:3px 4px;vertical-align:bottom}" +
    "td{border-bottom:1px solid #d9dee4;padding:2.5px 4px;vertical-align:top}tr:nth-child(even) td{background:#f6f8fa}" +
    ".n{text-align:right;white-space:nowrap}.c{text-align:center}.b{font-weight:bold}.sm{font-size:7pt;color:#5d6b7a}" +
    ".bad{background:#fdeaea!important;color:#b71c1c;font-weight:bold}.warn{background:#fff4df!important;color:#8a5200;font-weight:bold}" +
    ".ok{color:#1e7e45;font-weight:bold}.no{color:#b71c1c;font-weight:bold}.grey{color:#8a96a3}" +
    "tr.job td{border-top:2px solid #b9c6d3;background:#fafbfd}tr.pl td{border-top:0;padding-top:1px;padding-bottom:1px;color:#1f2d3a}" +
    ".key{margin-top:6px;font-size:7pt;color:#5d6b7a}.brk{page-break-before:always}" +
    ".svc{font-size:6.8pt;line-height:1.2;white-space:nowrap;padding:2px 3px}.svc .k{font-weight:bold;font-size:7.2pt}.svc .sm{font-size:6.4pt}" +
    "h2{font-size:10pt;color:#0b2a40;margin:10px 0 4px;border-bottom:1px solid #0b2a40}" +
    ".prob{color:#b71c1c;font-weight:bold}.grid2{display:flex;gap:10px}.grid2>div{flex:1}" +
    "</style>";
}
const DM27F_LOGO_ = "data:image/jpeg;base64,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";
function pageHead_(title, sub, ss) {
  return '<div class="hd"><img src="' + DM27F_LOGO_ + '" alt="DM27 Fleet" style="height:50px;width:auto;margin-right:10px;align-self:center"><div style="flex:1"><h1>' + esc_(title) + '</h1><div class="s">' + esc_(sub) + "</div></div>" +
    '<div class="r"><b>DM27 Fleet</b> · LBH<br>Printed ' + Utilities.formatDate(new Date(), ss.getSpreadsheetTimeZone(), "dd MMM yyyy HH:mm") + "</div></div>";
}
function d2_(d) { return d ? Utilities.formatDate(d, tz_(), "dd/MM/yy") : ""; }
function vehiclesFor_(state, sites) {
  const order = function (a, b) { return String(a.site).localeCompare(String(b.site)) || String(a.make).localeCompare(String(b.make)) || String(a.reg).localeCompare(String(b.reg)); };
  return state.list.filter(function (v) { return v.active && (!sites || sites.indexOf(String(v.site).toLowerCase()) >= 0); }).sort(order);
}
function opCell_(v) { return v.operational ? '<td class="ok c">Yes</td>' : '<td class="bad c" title="' + esc_(v.opWhy) + '">NO</td>'; }
function kmCell_(v) { return '<td class="n">' + (v.latestKm ? fmtNum_(v.latestKm) : "") + (v.latestKmDate ? '<div class="sm">' + d2_(v.latestKmDate) + "</div>" : "") + "</td>"; }

/** Tab 1 – documents & expiries. */
function tab1Html_(ss, state, sites, title) {
  const warn = Number(state.set["Expiry warning (days)"]) || 30, today = state.today, vs = vehiclesFor_(state, sites);
  const exp = function (date, disc) {
    let cls = "", txt = date ? d2_(date) : '<span class="grey">–</span>';
    if (date) { const left = daysBetween_(today, date); if (left < 0) { cls = "bad"; txt += "<div>EXPIRED</div>"; } else if (left <= warn) { cls = "warn"; txt += "<div>" + left + " days</div>"; } }
    if (disc === "X") { cls = "bad"; txt += "<div>NO DISC</div>"; }
    return '<td class="c ' + cls + '">' + txt + "</td>";
  };
  let rows = vs.map(function (v, i) {
    const flags = [];
    if (!v.operational) flags.push(v.opWhy);
    DISC_COLS_.forEach(function (dc) { if (v.discs[dc[0]] === "X") flags.push(dc[0] + " disc missing"); });
    return "<tr><td class=c>" + (i + 1) + "</td><td>" + esc_(v.make) + (sites && sites.length === 1 ? "" : '<div class="sm">' + esc_(v.site) + "</div>") + '</td><td class="b">' + esc_(v.reg) + "</td>" + opCell_(v) + kmCell_(v) +
      exp(v.exp["Insurance expires"] && v.exp["Insurance expires"].date, v.discs.Insurance) +
      exp(v.exp["Inspection expires"] && v.exp["Inspection expires"].date, v.discs.Inspection) +
      exp(v.exp["Imposto expires"] && v.exp["Imposto expires"].date, v.discs.Imposto) +
      exp(v.extExp, "") + '<td class="sm">' + esc_(flags.join(" · ")) + "</td></tr>";
  }).join("");
  return pageHead_("Vehicles & documents – " + title, vs.length + " vehicles · Tab 1", ss) +
    "<table><tr><th>#</th><th>Type</th><th>Registration</th><th>Opera&shy;tional</th><th class=n>Current km</th><th>Insurance</th><th>Inspection</th><th>Imposto</th><th>Extin&shy;guisher</th><th>Notes</th></tr>" + rows + "</table>" +
    '<div class="key">Dates from the latest driver check. Red = expired, or the disc is not on the windscreen (reported on the driver check). Amber = expires within ' + warn + " days.</div>";
}

/** Tab 2 – service status. */
function tab2Html_(ss, state, sites, title) {
  const soon = Number(state.set["Due soon (km)"]) || 1000, vs = vehiclesFor_(state, sites);
  const rows = vs.map(function (v, i) {
    const cls = v.kmTo === null ? "" : v.kmTo < 0 ? "bad" : v.kmTo <= soon ? "warn" : "";
    return "<tr><td class=c>" + (i + 1) + "</td><td>" + esc_(v.make) + (sites && sites.length === 1 ? "" : '<div class="sm">' + esc_(v.site) + "</div>") + '</td><td class="b">' + esc_(v.reg) + "</td>" + opCell_(v) + kmCell_(v) +
      '<td class="n">' + fmtNum_(v.interval) + "</td>" +
      '<td class="n">' + (v.lastSvcKm ? fmtNum_(v.lastSvcKm) : "") + (v.lastSvcDate ? '<div class="sm">' + d2_(v.lastSvcDate) + "</div>" : "") + "</td>" +
      '<td class="n b">' + fmtNum_(v.nextKm) + (v.nextFromCheck ? '<div class="sm">from driver check</div>' : "") + "</td>" +
      '<td class="n ' + cls + '">' + (v.kmTo === null ? "" : fmtNum_(v.kmTo)) + "</td></tr>";
  }).join("");
  return pageHead_("Service status – " + title, vs.length + " vehicles · Tab 2", ss) +
    "<table><tr><th>#</th><th>Type</th><th>Registration</th><th>Opera&shy;tional</th><th class=n>Current km</th><th class=n>Service interval km</th><th class=n>Last service km / date</th><th class=n>Next service km</th><th class=n>Km to next service</th></tr>" + rows + "</table>" +
    '<div class="key">Red = service overdue by km. Amber = due within ' + fmtNum_(soon) + " km.</div>";
}

/** Tab 3 – service record (one row per vehicle, the latest services across the page). */
function tab3Html_(ss, state, sites, title) {
  const vs = vehiclesFor_(state, sites), COLS = 6;
  const sgn = function (n, u) { return n === null || n === undefined ? "" : (n > 0 ? "+" : "") + fmtNum_(n) + u; };
  const rows = vs.map(function (v, i) {
    const list = (v.svcList || []).slice(-COLS), cells = [], pad = COLS - list.length;
    for (let j = 0; j < COLS; j++) {
      const s = list[j - pad];
      if (!s) { cells.push("<td></td>"); continue; }
      const late = (s.kmDiff !== null && s.kmDiff > 0) || (s.dayDiff !== null && s.dayDiff > 0);
      cells.push('<td class="svc' + (late ? " warn" : "") + '"><span class="k">' + (s.date ? d2_(s.date) : "date ?") + "</span>" + (s.km ? " · " + fmtNum_(s.km) : "") +
        "<br>" + ([sgn(s.kmDiff, " km"), sgn(s.dayDiff, " d")].filter(String).join(" · ") || "&nbsp;") + (s.driven ? '<br><span class="sm">' + fmtNum_(s.driven) + " km driven</span>" : "") + "</td>");
    }
    const late = v.kmTo !== null && v.kmTo < 0;
    return "<tr><td class=c>" + (i + 1) + "</td><td>" + esc_(v.make) + '<div class="b">' + esc_(v.reg) + "</div>" + (sites && sites.length === 1 ? "" : '<div class="sm">' + esc_(v.site) + "</div>") + "</td>" + opCell_(v) +
      '<td class="n">' + fmtNum_(v.interval) + (v.months ? '<div class="sm">' + v.months + " months</div>" : "") + "</td>" + cells.join("") +
      '<td class="svc ' + (late ? "bad" : "") + '"><span class="k">' + fmtNum_(v.nextKm) + " km</span>" + (v.kmTo !== null ? "<br>" + fmtNum_(Math.abs(v.kmTo)) + (v.kmTo < 0 ? " km over" : " km to go") : "") + (v.nextDate ? '<br><span class="sm">date limit ' + d2_(v.nextDate) + "</span>" : "") + "</td></tr>";
  }).join("");
  let head = "<tr><th>#</th><th>Vehicle</th><th>Opera&shy;tional</th><th class=n>Interval</th>";
  for (let j = 0; j < COLS; j++) head += "<th>" + (j === COLS - 1 ? "Latest service" : j === 0 ? "← older" : "") + "</th>";
  head += "<th>Next service</th></tr>";
  return pageHead_("Service record – " + title, vs.length + " vehicles · Tab 3 · up to the last " + COLS + " services per vehicle", ss) + "<table>" + head + rows + "</table>" +
    '<div class="key">Each service: date · km · km early (−) or late (+) against the scheduled km · days early (−) or late (+) against the date limit · km driven since the previous service. Amber = late. Older services: see the vehicle\'s full list.</div>';
}

/** Tab 4 – one driver check on one A4 page. */
function checkSheetHtml_(ss, id) {
  const t = table_(ss, "Checklists"), c = t.rows.filter(function (r) { return String(r["Submission ID"]) === String(id); })[0];
  if (!c) return null;
  const skip = ["Faulty lights", "Received", "Submission ID", "Work done", "Controller notes", "Faults closed", "Problem details", "Remarks", "Photos", "Edits", "Last edited", "Submitted on phone", "App language"];
  const head = ["Check type", "Check type – other", "Date", "Department", "Vehicle", "Matrícula", "Km", "Inspector", "Second person (lights)", "Regular driver",
    "Inspection expires", "Imposto expires", "Insurance expires", "Fire extinguisher expiry", "Next service due", "Result", "Problems", "Warnings",
    "Livrete & Título", "Insurance disc on windscreen", "Inspection disc on windscreen", "Imposto disc on windscreen", "Fire extinguisher"];
  const val = function (k) { const x = c[k]; return x instanceof Date ? fmtDate_(x) : String(x === null || x === undefined ? "" : x); };
  const probs = String(c["Problem details"] || "").split("\n").filter(String);
  const bad = function (k, x) { return x === "X" || (x === "Yes" && /damage|Noises|other fault/i.test(k)) || (x === "No" && /^(Vehicle starts|Running well)$/.test(k)); };
  // the three old light items were merged into "Lights" (Dec 2026): show whichever this check has, not empty rows
  const oldLights = ["Headlights & side lights", "Turn signals & hazards", "Tail / brake / reverse lights", "Lights"];
  const rest = t.h.filter(function (k) { return head.indexOf(k) < 0 && skip.indexOf(k) < 0 && k && !(oldLights.indexOf(k) >= 0 && !val(k)); });
  const half = Math.ceil(rest.length / 2);
  const itemTable = function (ks) {
    return "<table>" + ks.map(function (k) { const x = val(k); return "<tr><td>" + esc_(k) + '</td><td class="c ' + (bad(k, x) ? "bad" : x === "✓" ? "ok" : "") + '" style="width:70px">' + esc_(x || "–") + "</td></tr>"; }).join("") + "</table>";
  };
  const photo = linkOf_(c["Photos"]);
  let h = pageHead_("Driver check – " + val("Matrícula") + " – " + val("Date"), val("Vehicle") + " · " + val("Department") + " · " + typeTxt_(c, "Check type") + " check", ss);
  const kmNow = num_(c["Km"]), nsRaw = String(c["Next service due"] || "").trim();
  const nsKm = /km/i.test(nsRaw) || /^[\d\s.,]+$/.test(nsRaw) ? num_(String(nsRaw).replace(/[^\d]/g, "")) : 0;
  let nsHtml = "";
  if (nsRaw) {
    nsHtml = ' <span style="margin-left:28px"><b>Next service due</b> ' + esc_(nsKm ? fmtNum_(nsKm) + " km" : val("Next service due")) + "</span>";
    if (nsKm && kmNow) { const left = nsKm - kmNow; nsHtml += ' <span class="' + (left < 0 ? "bad" : left <= 1000 ? "warn" : "ok") + '" style="padding:1px 5px">' + (left < 0 ? fmtNum_(-left) + " km overdue" : fmtNum_(left) + " km to go") + "</span>"; }
  }
  if (kmNow) c["Km"] = fmtNum_(kmNow);
  h += '<table style="margin-bottom:6px">' + [["Date", "Date"], ["Km", "Km"], ["Checked by", "Inspector"], ["Second person (lights)", "Second person (lights)"],
    ["Regular driver", "Regular driver"], ["Result", "Result"]].map(function (p) { return "<tr><td class=b style=\"width:180px\">" + p[0] + "</td><td" + (p[1] === "Result" && val("Result") !== "ALL OK" ? ' class="bad"' : "") + ">" + esc_(val(p[1])) + (p[1] === "Km" ? nsHtml : "") + "</td></tr>"; }).join("") + "</table>";
  if (c["Work done"]) h += "<h2>Work done (after service)</h2><p style=\"white-space:pre-wrap;margin:2px 0 6px\">" + esc_(c["Work done"]) + "</p>";
  if (c["Faults closed"] && probs.length) h += '<p style="margin:4px 0;padding:4px 6px;background:#e3f5ea;border-left:3px solid #1e8e4e;color:#1e5e3a"><b>✓ All faults on this check are closed</b> – ' + esc_(c["Faults closed"]) + "</p>";
  h += "<h2>Problems found (" + probs.length + ")" + (c["Faults closed"] && probs.length ? " – closed" : "") + "</h2>" + (probs.length ? "<ul style=\"margin:2px 0 6px 16px;padding:0\">" + probs.map(function (p) { return '<li class="prob">' + esc_(p) + "</li>"; }).join("") + "</ul>" : '<p class="ok">None – all OK</p>');
  if (c["Warnings"]) h += '<p class="warn" style="padding:3px 5px">⚠ ' + esc_(c["Warnings"]) + "</p>";
  const docRow = function (name, item, exp) {
    const x = item ? val(item) : "", d = exp ? asDate_(c[exp]) : null, days = d ? Math.floor((d - new Date()) / 864e5) : null;
    const ec = days === null ? "" : days < 0 ? "bad" : days <= 30 ? "warn" : "ok";
    const note = days === null ? "" : days < 0 ? " (expired)" : days <= 30 ? " (" + days + " days)" : "";
    return "<tr><td>" + esc_(name) + '</td><td class="c ' + (item ? (bad(item, x) ? "bad" : x === "✓" ? "ok" : "") : "") + '" style="width:70px">' + esc_(item ? x || "–" : "") +
      '</td><td class="' + ec + '">' + esc_(exp ? (d ? fmtDate_(d) : val(exp) || "–") + note : "") + "</td></tr>";
  };
  h += "<h2>Documents</h2><table><tr><th>Document</th><th>In vehicle</th><th>Expires</th></tr>" +
    docRow("Livrete & Título", "Livrete & Título") +
    docRow("Insurance (disc on windscreen)", "Insurance disc on windscreen", "Insurance expires") +
    docRow("Inspection (disc on windscreen)", "Inspection disc on windscreen", "Inspection expires") +
    docRow("Imposto (disc on windscreen)", "Imposto disc on windscreen", "Imposto expires") +
    docRow("Fire extinguisher", "Fire extinguisher", "Fire extinguisher expiry")  + "</table>";
  h += '<h2>Checklist</h2><div class="grid2"><div>' + itemTable(rest.slice(0, half)) + "</div><div>" + itemTable(rest.slice(half)) + "</div></div>";
  if (c["Controller notes"]) h += '<h2>Fleet controller notes</h2><p style="white-space:pre-wrap;margin:2px 0;padding:4px 6px;background:#eef4fa;border-left:3px solid #0b2a40">' + esc_(c["Controller notes"]) + "</p>";
  if (c["Remarks"]) h += "<h2>Remarks</h2><p style=\"white-space:pre-wrap;margin:2px 0\">" + esc_(c["Remarks"]) + "</p>";
  h += '<div class="key">Received ' + esc_(val("Received")) + (num_(c["Edits"]) ? " · edited " + num_(c["Edits"]) + "× by the driver" : "") + (photo ? ' · photos: <a href="' + photo + '">' + photo + "</a>" : "") + " · ID " + esc_(id) + "</div>";
  return h;
}

/** A vehicle's costs for a year: every job and running cost with a running total. */
function ledgerHtml_(ss, reg, year) {
  const state = fleetState_(ss), v = state.byReg[normReg_(reg)];
  if (!v) return null;
  const y = Number(year) || new Date().getFullYear(), from = new Date(y, 0, 1), to = new Date(y + 1, 0, 1), cur = state.set["Currency"] || "MZN";
  const lines = [];
  table_(ss, "Work Log").rows.forEach(function (w) {
    if (normReg_(w["Matrícula"]) !== normReg_(reg)) return;
    const d = asDate_(w["Date"]); if (!d || d < from || d >= to) return;
    lines.push({ d: d, cat: "Workshop – " + (w["Type"] || "job"), what: [String(w["Work done"] || ""), String(w["Parts"] || "")].filter(String).join("\n"),
      sup: w["Workshop"], inv: w["Invoice no."], km: num_(w["Km"]), amt: num_(w["Total cost"]), detail: [["Parts", num_(w["Parts cost"])], ["Labour", num_(w["Labour cost"])], ["Other", num_(w["Other cost"])]] });
  });
  // supervisor-app service reports that accounts haven't costed yet (once costed they are in the Work Log as SR-…)
  const costedIds = {};
  table_(ss, "Work Log").rows.forEach(function (w) { costedIds[String(w["Work ID"])] = 1; });
  table_(ss, "Service Records").rows.forEach(function (s) {
    if (normReg_(s["Matrícula"]) !== normReg_(reg) || costedIds["SR-" + s["Submission ID"]]) return;
    const d = asDate_(s["Date"]); if (!d || d < from || d >= to) return;
    const done = Object.keys(s).filter(function (k) { return s[k] === "✓"; }).map(function (k) { const pn = s[k + " – qty & part no."]; return k + (pn ? " (" + pn + ")" : ""); });
    lines.push({ d: d, cat: "Service report (supervisor app)", what: done.join("\n") + (s["Remarks"] ? "\n" + s["Remarks"] : ""), sup: s["Workshop / mechanic"], km: num_(s["Km"]), amt: null });
  });
  table_(ss, "Running Costs").rows.forEach(function (r) {
    if (normReg_(r["Matrícula"]) !== normReg_(reg)) return;
    const d = asDate_(r["Date"]); if (!d || d < from || d >= to) return;
    lines.push({ d: d, cat: r["Category"], what: [r["Description"], r["Litres"] ? r["Litres"] + " litres" : ""].filter(String).join(" · "), sup: r["Supplier"], inv: r["Invoice no."], km: num_(r["Km"]), amt: num_(r["Amount"]) });
  });
  lines.sort(function (a, b) { return a.d - b.d; });
  let run = 0; const byCat = {}; let uncosted = 0;
  const rows = lines.map(function (l) {
    if (l.amt) { run += l.amt; const k = String(l.cat).replace(/ – .*/, ""); byCat[k] = (byCat[k] || 0) + l.amt; } else uncosted++;
    const det = (l.detail || []).filter(function (x) { return x[1]; }).map(function (x) { return x[0] + " " + fmtNum_(x[1]); }).join(" · ");
    return "<tr><td style=\"white-space:nowrap\">" + d2_(l.d) + "</td><td>" + esc_(l.cat) + '</td><td style="white-space:pre-wrap">' + esc_(l.what) + (det ? '<div class="sm">' + det + "</div>" : "") + "</td><td>" + esc_(l.sup || "") +
      (l.inv ? '<div class="sm">Inv ' + esc_(l.inv) + "</div>" : "") + '</td><td class="n">' + (l.km ? fmtNum_(l.km) : "") + '</td><td class="n ' + (l.amt ? "b" : "warn") + '">' + (l.amt ? fmtNum_(l.amt) : "to cost") + '</td><td class="n">' + fmtNum_(run) + "</td></tr>";
  }).join("");
  const cats = Object.keys(byCat).sort().map(function (k) { return "<tr><td>" + esc_(k) + '</td><td class="n">' + fmtNum_(byCat[k]) + "</td></tr>"; }).join("");
  return pageHead_("Costs " + y + " – " + v.reg, v.make + " · " + v.site + " · " + lines.length + " entries" + (uncosted ? " · " + uncosted + " still to cost" : ""), ss) +
    "<table><tr><th>Date</th><th>Type</th><th>Work, parts or description</th><th>Supplier</th><th class=n>Km</th><th class=n>Amount " + esc_(cur) + "</th><th class=n>Running total</th></tr>" +
    (rows || '<tr><td colspan="7" class="grey">Nothing recorded for ' + y + "</td></tr>") + "</table>" +
    (cats ? '<h2>Total ' + y + ": " + fmtNum_(run) + " " + esc_(cur) + '</h2><table style="width:auto;min-width:40%">' + cats + "</table>" : "");
}

function reportDoc_(ss, tabs, sites, title, landscape) {
  const state = enrichState_(ss, fleetState_(ss));
  const parts = tabs.map(function (t, i) {
    const h = t === 1 ? tab1Html_(ss, state, sites, title) : t === 2 ? tab2Html_(ss, state, sites, title) : tab3Html_(ss, state, sites, title);
    return (i ? '<div class="brk"></div>' : "") + h;
  });
  return { state: state, html: wrapDoc_(parts.join(""), landscape) };
}
function wrapDoc_(body, landscape, title) { return "<!DOCTYPE html><html><head><meta charset=\"utf-8\">" + (title ? "<title>" + esc_(title) + "</title>" : "") + pageCss_(landscape) + "</head><body>" + body + "</body></html>"; }
function pdfOf_(html, name) { return Utilities.newBlob(html, "text/html", name + ".html").getAs("application/pdf").setName(name + ".pdf"); }

/** GET ?action=report|checksheet|vchecks|ledger – printable pages for the controller and accounts pages. */
function printables_(ss, p) {
  const login = loginFor_(ss, p.ckey || p.akey);
  if (!login) return { ok: false, error: "bad key" };
  const wantPdf = p.format === "pdf";
  const tz = ss.getSpreadsheetTimeZone(), iso = function (d) { return Utilities.formatDate(d || new Date(), tz, "yyyy-MM-dd"); };
  // file name / page title: registration first (when the report is for one vehicle), then what it is, then the date
  const out = function (html, name, landscape) {
    name = String(name).replace(/[\\/:*?"<>|]+/g, "-").replace(/\s+/g, " ").trim();
    const doc = wrapDoc_(html, landscape, name);
    return wantPdf ? { ok: true, name: name + ".pdf", pdf: Utilities.base64Encode(pdfOf_(doc, name).getBytes()) } : { ok: true, html: doc, name: name };
  };
  if (p.action === "report") {
    const tab = Number(p.tab) || 1;
    let sites = null, title = "All groups";
    if (p.group && p.group !== ALL_GROUPS_) {
      if (!login.all && login.groups.indexOf(p.group) < 0) return { ok: false, error: "not your group" };
      sites = groupSites_(ss, p.group); title = p.group;
      if (!sites) return { ok: false, error: "unknown group" };
    } else if (!login.all) { sites = login.sites; title = login.groups.join(" + "); }
    const state = reportState_(ss);
    const html = tab === 1 ? tab1Html_(ss, state, sites, title) : tab === 2 ? tab2Html_(ss, state, sites, title)
      : tab === 5 ? tab5Html_(ss, state, sites, title, p.year, p.reg) : tab3Html_(ss, state, sites, title);
    const what = ["", "Vehicles & documents", "Service status", "Service record", "", "Jobs & parts used" + (p.year ? " " + p.year : "")][tab] || "Tab " + tab;
    const v1 = tab === 5 && p.reg ? state.byReg[normReg_(p.reg)] : null;
    return out(html, (v1 ? v1.reg + " - " + what : what + " - " + title) + " - " + iso(), tab === 3);
  }
  const vehOk = function (reg) {
    const v = fleetState_(ss).byReg[normReg_(reg)];
    return v && canSee_(login, v.site);
  };
  if (p.action === "checksheet") {
    const c = table_(ss, "Checklists").rows.filter(function (r) { return String(r["Submission ID"]) === String(p.id); })[0];
    if (!c || !(login.all || vehOk(c["Matrícula"]))) return { ok: false, error: "not found" };
    return out(checkSheetHtml_(ss, p.id), prettyReg_(c["Matrícula"]) + " - Driver check - " + iso(asDate_(c["Date"]) || asDate_(c["Received"])), false);
  }
  if (p.action === "checkrow") {
    const t = table_(ss, "Checklists"), c = t.rows.filter(function (r) { return String(r["Submission ID"]) === String(p.id); })[0];
    if (!c || !(login.all || vehOk(c["Matrícula"]))) return { ok: false, error: "not found" };
    return { ok: true, fields: checkFields_(ss, t, c) };
  }
  if (p.action === "vchecks") {
    if (!vehOk(p.reg)) return { ok: false, error: "not found" };
    const list = table_(ss, "Checklists").rows.filter(function (c) { return normReg_(c["Matrícula"]) === normReg_(p.reg); }).map(function (c) {
      const rec = c["Received"] instanceof Date ? c["Received"] : asDate_(c["Date"]);
      return { id: String(c["Submission ID"]), t: rec ? rec.getTime() : 0, date: fmtDate_(asDate_(c["Date"])), received: rec ? Utilities.formatDate(rec, tz, "dd MMM yyyy HH:mm") : "",
        type: typeTxt_(c, "Check type"), result: c["Result"], problems: num_(c["Problems"]) || 0, by: c["Inspector"], starts: c["Vehicle starts"] || "",
        closed: String(c["Faults closed"] || "") };
    }).sort(function (a, b) { return b.t - a.t; });
    return { ok: true, checks: list };
  }
  if (p.action === "ledger") {
    if (!vehOk(p.reg)) return { ok: false, error: "not found" };
    const h = ledgerHtml_(ss, p.reg, p.year);
    return h ? out(h, prettyReg_(p.reg) + " - Costs " + (p.year || new Date().getFullYear()) + " - " + iso(), false) : { ok: false, error: "not found" };
  }
  return { ok: false, error: "unknown action" };
}

// ---------------------------------------------------------------- controller edits a driver checklist
const CHECK_LOCKED_ = ["Received", "Submission ID", "Submitted on phone", "App language", "Photos", "Edits", "Last edited", "Result", "Problems", "Warnings", "Matrícula", "Vehicle"];
const CHECK_TEXT_ = ["Problem details", "Remarks", "Work done", "Controller notes", "Faults closed"];
const CHECK_DATES_ = ["Date", "Inspection expires", "Imposto expires", "Insurance expires"];
const badCheckVal_ = function (k, x) { return x === "X" || (x === "Yes" && /damage|Noises|other fault/i.test(k)) || (x === "No" && /^(Vehicle starts|Running well)$/.test(k)); };

/** The fields of one check, typed for the controller's edit form (tick / yesno / hl / date / text / line). */
function checkFields_(ss, t, c) {
  const tz = ss.getSpreadsheetTimeZone(), seen = {};
  t.rows.forEach(function (r) { t.h.forEach(function (k) { const x = String(r[k]); if (x === "✓" || x === "X") (seen[k] = seen[k] || {}).tick = 1; if (x === "Yes" || x === "No") (seen[k] = seen[k] || {}).yn = 1; if (x === "H" || x === "L") (seen[k] = seen[k] || {}).hl = 1; }); });
  const h = t.h.indexOf("Controller notes") < 0 ? t.h.concat(["Controller notes"]) : t.h;
  return h.filter(String).map(function (k) {
    const v = c[k], sk = seen[k] || {};
    const type = CHECK_LOCKED_.indexOf(k) >= 0 ? "locked" : CHECK_TEXT_.indexOf(k) >= 0 ? "text" : CHECK_DATES_.indexOf(k) >= 0 ? "date"
      : /^(Vehicle starts|Running well|Knows why)/.test(k) || sk.yn ? "yesno" : sk.tick ? "tick" : sk.hl || /\(H\/L\)/.test(k) ? "hl" : "line";
    const val = v instanceof Date ? Utilities.formatDate(v, tz, type === "date" ? "yyyy-MM-dd" : "dd/MM/yyyy HH:mm") : v === null || v === undefined ? "" : String(v).replace(/^=HYPERLINK\("([^"]+)".*$/, "$1");
    return { k: k, type: type, v: val };
  });
}

/** POST {kind:"checkedit", id, changes:{header:value}, by} – the controller corrects a check; Result / Problems follow the items. */
function saveCheckEdit_(ss, body, login) {
  const sh = ss.getSheetByName("Checklists"); if (!sh) return { ok: false, error: "no Checklists tab" };
  const r = findRow_(sh, String(body.id)); if (!r) return { ok: false, error: "check not found" };
  const old = readRow_(sh, r);
  const v = fleetState_(ss).byReg[normReg_(old["Matrícula"])];
  if (!login.all && !(v && canSee_(login, v.site))) return { ok: false, error: "This vehicle is not in your group" };
  const tz = ss.getSpreadsheetTimeZone(), ch = body.changes || {}, upd = {}, log = [];
  const show = function (k, x) { return x instanceof Date ? Utilities.formatDate(x, tz, "dd/MM/yyyy") : x === null || x === undefined ? "" : String(x); };
  const cols = headers_(sh);
  Object.keys(ch).forEach(function (k) {
    if (CHECK_LOCKED_.indexOf(k) >= 0 || (cols.indexOf(k) < 0 && k !== "Controller notes")) return;
    let nv = ch[k]; if (k === "Km" && nv !== "") nv = num_(nv);
    const a = show(k, old[k]), b = show(k, toCell_(k, nv)).replace(/^'/, "");
    if (a === b) return;
    upd[k] = nv; log.push(k + ": " + (a || "(blank)") + " → " + (b || "(blank)"));
  });
  if (!log.length) return { ok: true, changed: 0 };
  const now = Object.assign({}, old, upd), h = cols;
  // problem list: drop lines for items now OK, add a line for items now marked bad (unless the controller rewrote the list)
  if (!("Problem details" in upd)) {
    let lines = String(old["Problem details"] || "").split("\n").filter(String);
    Object.keys(upd).forEach(function (k) {
      if (CHECK_TEXT_.indexOf(k) >= 0) return;
      const was = badCheckVal_(k, show(k, old[k])), is = badCheckVal_(k, show(k, upd[k]));
      const item = /^(Vehicle starts|Running well)$/.test(k) ? "Vehicle starts & runs" : k;
      if (was && !is && !(item === "Vehicle starts & runs" && (badCheckVal_("Vehicle starts", now["Vehicle starts"]) || badCheckVal_("Running well", now["Running well"]))))
        lines = lines.filter(function (l) { return l.indexOf(item + ":") !== 0; });
      if (is && !was && !lines.some(function (l) { return l.indexOf(item + ":") === 0; })) lines.push(item + ": marked by fleet controller");
    });
    upd["Problem details"] = lines.join("\n");
  }
  let bad = h.filter(function (k) { return CHECK_TEXT_.indexOf(k) < 0 && CHECK_LOCKED_.indexOf(k) < 0 && !/^(Vehicle starts|Running well)$/.test(k) && badCheckVal_(k, show(k, now[k])); }).length;
  if (badCheckVal_("Vehicle starts", now["Vehicle starts"]) || badCheckVal_("Running well", now["Running well"])) bad++;
  upd["Problems"] = bad;
  upd["Result"] = bad ? "PROBLEMS" : "ALL OK";
  writeRow_(sh, r, upd);
  appendRow_(getSheet_(ss, "Edit Log"), {
    "Edited on": new Date(), "Submission ID": body.id, "Sheet": "Checklists", "Vehicle": old["Vehicle"], "Matrícula": old["Matrícula"],
    "Edit no.": "Controller", "Edited by": body.by || login.name || "Fleet controller", "Changes": log.join("\n"), "Photos added": ""
  });
  return { ok: true, changed: log.length, result: upd["Result"], problems: upd["Problems"] };
}

/** POST {kind:"opstatus"} – controller marks a vehicle operational / not operational / back to automatic. */
function saveOpStatus_(ss, body, login) {
  const v = fleetState_(ss).byReg[normReg_(body.reg)];
  if (!v || !canSee_(login, v.site)) return { ok: false, error: "not your vehicle" };
  const to = { "not": "Not operational", "operational": "Operational", "auto": "Automatic" }[body.set];
  if (!to) return { ok: false, error: "bad status" };
  const sh = ss.getSheetByName("Vehicle Status") || newSheet_(ss, "Vehicle Status", VSTATUS_HEADERS, "#0b3d5c");
  appendRow_(sh, { "Changed on": new Date(), "Matrícula": v.reg, "Set to": to, "By": (body.by || login.name), "Note": body.note || "" });
  return { ok: true };
}

// ---------------------------------------------------------------- Monday PDF to each group's department heads
/** Every Monday (called from sendWeeklyReports): Tab 1 + Tab 2 as one PDF per group to the addresses on the Groups tab. */
function sendGroupReports() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ensureGroups_(ss);
  const set = settings_(ss), test = String(set["Email test mode"]).toUpperCase() !== "NO";
  const testTo = String(set["Test emails go to"] || Session.getEffectiveUser().getEmail());
  const tz = ss.getSpreadsheetTimeZone(), when = Utilities.formatDate(new Date(), tz, "dd MMM yyyy");
  const sent = [];
  groups_(ss).forEach(function (g) {
    if (!g.to.length || !g.sites.length) return;
    const doc = reportDoc_(ss, [1, 2], g.sites, g.name, false), vs = vehiclesFor_(doc.state, g.sites);
    const notOp = vs.filter(function (v) { return !v.operational; }).length;
    const over = vs.filter(function (v) { return v.kmTo !== null && v.kmTo < 0; }).length;
    const docs = vs.reduce(function (n, v) {
      return n + DISC_COLS_.filter(function (dc) { const e = v.exp[dc[2]]; return v.discs[dc[0]] === "X" || (e && daysBetween_(doc.state.today, e.date) < 0); }).length;
    }, 0);
    const name = "DM27 Fleet " + g.name + " " + Utilities.formatDate(new Date(), tz, "yyyy-MM-dd");
    const subject = "DM27 Fleet – " + g.name + " – " + when + ": " + vs.length + " vehicles, " + notOp + " not operational, " + over + " service overdue, " + docs + " document problems";
    const html = '<div style="font-family:Arial,sans-serif;font-size:14px;color:#1b2430"><p>Good morning,</p><p>Attached: the weekly <b>' + esc_(g.name) +
      "</b> fleet sheets (Tab 1 vehicles & documents, Tab 2 service status).</p><ul><li><b>" + notOp + "</b> not operational</li><li><b>" + over +
      "</b> service overdue by km</li><li><b>" + docs + "</b> expired documents or missing windscreen discs</li></ul>" +
      '<p style="color:#5d6b7a;font-size:12px">Automatic email from DM27 Fleet. To change who receives it, edit the Groups tab of the Vehicle Checks sheet.</p></div>';
    const to = test ? testTo : g.to.join(",");
    sendMail_(to, test ? "[TEST – for " + g.to.join(", ") + "] " + subject : subject, "Weekly fleet sheets attached.",
      { htmlBody: html, attachments: [pdfOf_(doc.html, name)], name: "DM27 Fleet" });
    sent.push((test ? "TEST " : "") + g.name + " → " + to);
  });
  Logger.log(sent.join("\n"));
  return sent;
}

/** Tab 5 – jobs done and parts used, by depot then vehicle (controller parts list, workshop service reports, supervisor-app reports). */
function tab5Html_(ss, state, sites, title, year, onlyReg) {
  const y = String(year || "").trim(), from = y ? new Date(Number(y), 0, 1) : null, to = y ? new Date(Number(y) + 1, 0, 1) : null;
  const inRange = function (d) { return !from || (d && d >= from && d < to); };
  const vs = vehiclesFor_(state, sites).filter(function (v) { return !onlyReg || normReg_(v.reg) === normReg_(onlyReg); }), byReg = {};
  if (onlyReg && vs.length) title = vs[0].reg + " (" + vs[0].make + ", " + vs[0].site + ")";
  vs.forEach(function (v) { byReg[normReg_(v.reg)] = { v: v, lines: [], jobs: [] }; });
  const add = function (reg, l) { const b = byReg[normReg_(reg)]; if (b && inRange(l.d)) b.lines.push(l); };
  const addJob = function (reg, j) { const b = byReg[normReg_(reg)]; if (b && inRange(j.d)) b.jobs.push(j); };
  // 1) parts entered on the controller page (structured)
  const withParts = {};
  table_(ss, "Parts Used").rows.forEach(function (p) {
    withParts[String(p["Work ID"])] = 1;
    const q = num_(p["Qty"]), u = num_(p["Unit cost"]);
    add(p["Matrícula"], { job: String(p["Work ID"]), d: asDate_(p["Date"]), part: String(p["Part"] || ""), detail: [q ? String(Math.round(q * 100) / 100) + " ×" : "", p["Part no."], q && q !== 1 && u ? "@ " + fmtNum_(u) : ""].filter(String).join(" "),
      where: p["Workshop"], cost: num_(p["Line cost"]), src: "Controller" });
  });
  // 2) parts written on workshop jobs (imported service reports etc.) that have no structured lines
  const costed = {};
  table_(ss, "Work Log").rows.forEach(function (w) {
    costed[String(w["Work ID"])] = 1;
    addJob(w["Matrícula"], { id: String(w["Work ID"]), d: asDate_(w["Date"]), type: String(w["Type"] || ""), work: String(w["Work done"] || "").trim(), where: w["Workshop"], km: w["Km"],
      cost: num_(w["Total cost"]), src: /^SR-/.test(String(w["Work ID"])) ? "Supervisor app" : /^W-/.test(String(w["Work ID"])) ? "Controller" : /^WS-/.test(String(w["Work ID"])) ? "Workshop app" : "Workshop report" });
    if (withParts[String(w["Work ID"])]) return;
    const pc = num_(w["Parts cost"]), jt = pc ? 0 : num_(w["Total cost"]);   // older jobs only have one figure for the whole job
    String(w["Parts"] || "").split("\n").map(function (x) { return x.trim(); }).filter(function (x) { return x && !/^no parts/i.test(x); }).forEach(function (line, i) {
      const m = line.match(/^(.+?)\s+[–-]\s+(.+)$/);
      // the job's parts cost is one figure for all its lines – show it once, on the first line
      add(w["Matrícula"], { job: String(w["Work ID"]), d: asDate_(w["Date"]), part: m ? m[1] : line, detail: m ? m[2] : "", where: w["Workshop"], cost: i === 0 && pc ? pc : null, jobCost: i === 0 && !!pc, costedJob: !!pc, wholeJob: jt ? (i === 0 ? jt : -1) : 0,
        src: /^SR-/.test(String(w["Work ID"])) ? "Supervisor app" : "Workshop report" });
    });
  });
  // 3) supervisor-app service reports not yet in the Work Log
  table_(ss, "Service Records").rows.forEach(function (s) {
    if (costed["SR-" + s["Submission ID"]]) return;
    addJob(s["Matrícula"], { id: "SR-" + s["Submission ID"], d: asDate_(s["Date"]), type: typeTxt_(s, "Type of work") || "Service", work: "Service report", where: s["Workshop / mechanic"], km: s["Km"], cost: 0, src: "Supervisor app" });
    Object.keys(s).forEach(function (k) {
      if (!(k + " – qty & part no." in s)) return;            // only the part columns
      const pn = String(s[k + " – qty & part no."] || "").trim();
      if (s[k] === "✓" || (s[k] !== "X" && pn)) add(s["Matrícula"], { job: "SR-" + s["Submission ID"], d: asDate_(s["Date"]), part: k, detail: pn, where: s["Workshop / mechanic"], cost: null, src: "Supervisor app" });
    });
    tyreLines_(s).forEach(function (l) {
      const m = l.match(/^(Tyre [^:]+): (.*)$/);
      add(s["Matrícula"], { job: "SR-" + s["Submission ID"], d: asDate_(s["Date"]), part: m ? m[1] : l, detail: m ? m[2] : "", where: s["Workshop / mechanic"], cost: null, src: "Supervisor app" });
    });
  });
  const cur = esc_(state.set["Currency"] || "MZN");
  let total = 0, count = 0, uncosted = 0, whole = 0, body = "", lastSite = null, siteTot = null, jobCount = 0;
  const sumRow = function (label, s, bg) {
    return '<tr style="background:' + bg + ';font-weight:bold"><td colspan="5">' + label + ' <span class="sm" style="font-weight:normal">' + s.n + " part line" + (s.n === 1 ? "" : "s") +
      (s.wj ? " · " + s.wj + " priced only in a whole-job total" : "") + (s.un ? " · " + s.un + " not yet costed" : "") + '</span></td><td class="n">' + fmtNum_(s.cost) + "</td></tr>";
  };
  const closeSite = function () { if (siteTot) body += sumRow("Total " + esc_(siteTot.name), siteTot, "#d6e2ee"); };
  vs.forEach(function (v) {
    const b = byReg[normReg_(v.reg)];
    b.lines.sort(function (a, c) { return (c.d || 0) - (a.d || 0); });   // most recent first
    b.jobs.sort(function (a, c) { return (c.d || 0) - (a.d || 0); });
    if (!b.lines.length && !b.jobs.length) return;
    if (v.site !== lastSite) {
      closeSite(); siteTot = { name: v.site, n: 0, un: 0, wj: 0, cost: 0 };
      body += '<tr><td colspan="6" style="background:#0b3d5c;color:#fff;font-weight:bold;font-size:9pt">' + esc_(v.site) + "</td></tr>"; lastSite = v.site;
    }
    body += '<tr><td colspan="6" style="background:#e8eef4;font-weight:bold">' + esc_(v.reg) + ' <span class="sm">' + esc_(v.make) + " · " + b.jobs.length + " job" + (b.jobs.length === 1 ? "" : "s") +
      " · " + b.lines.length + " part line" + (b.lines.length === 1 ? "" : "s") + "</span></td></tr>";
    jobCount += b.jobs.length;
    const vt = { n: 0, un: 0, wj: 0, cost: 0 };
    const partRow = function (l, under) {
      vt.n++; if (l.cost) vt.cost += l.cost; else if (l.wholeJob) vt.wj++; else if (!l.costedJob) vt.un++;
      const price = l.cost ? fmtNum_(l.cost) + (l.jobCost ? ' <span class="sm">job parts</span>' : "") : l.wholeJob > 0 ? '<span class="sm">whole job ' + fmtNum_(l.wholeJob) + "</span>" : '<span class="sm grey">–</span>';
      return under
        ? '<tr class="pl"><td></td><td style="padding-left:14px">· ' + esc_(l.part) + "</td><td>" + esc_(l.detail) + '</td><td></td><td></td><td class="n">' + price + "</td></tr>"
        : '<tr><td style="white-space:nowrap">' + (l.d ? d2_(l.d) : "") + "</td><td>" + esc_(l.part) + "</td><td>" + esc_(l.detail) + "</td><td>" + esc_(l.where || "") + '</td><td class="sm">' + esc_(l.src) + '</td><td class="n">' + price + "</td></tr>";
    };
    const ids = {}; b.jobs.forEach(function (j) { if (j.id) ids[j.id] = 1; });
    b.jobs.forEach(function (j) {
      const lines = j.work ? j.work.split("\n").map(function (x) { return x.trim(); }).filter(String) : [];
      const mine = b.lines.filter(function (l) { return l.job && l.job === j.id; });
      body += '<tr class="job"><td style="white-space:nowrap"><b>' + (j.d ? d2_(j.d) : "") + '</b></td><td colspan="2"><b>' + esc_(j.type || "Work") + "</b>" + (j.km ? ' <span class="sm">· ' + fmtNum_(num_(j.km)) + " km</span>" : "") +
        (lines.length ? '<br><span class="sm">' + lines.map(esc_).join("<br>") + "</span>" : "") + "</td><td>" + esc_(j.where || "") + '</td><td class="sm">' + esc_(j.src) + '</td><td class="n"><b>' + (j.cost ? fmtNum_(j.cost) : "") + "</b>" + (j.cost ? '<br><span class="sm">whole job</span>' : "") + "</td></tr>";
      mine.forEach(function (l) { body += partRow(l, true); });
    });
    const loose = b.lines.filter(function (l) { return !l.job || !ids[l.job]; });
    if (loose.length) { body += '<tr><td colspan="6" class="sm" style="font-weight:bold;padding-top:4px">Other parts</td></tr>'; loose.forEach(function (l) { body += partRow(l, false); }); }
    body += sumRow("Total " + esc_(v.reg), vt, "#f2f5f8");
    count += vt.n; uncosted += vt.un; whole += vt.wj; total += vt.cost;
    siteTot.n += vt.n; siteTot.un += vt.un; siteTot.wj += vt.wj; siteTot.cost += vt.cost;
  });
  closeSite();
  if (body) body += '<tr style="background:#0b3d5c;color:#fff;font-weight:bold"><td colspan="5">GRAND TOTAL <span style="font-weight:normal">' + count + " part line" + (count === 1 ? "" : "s") +
    (whole ? " · " + whole + " priced only in a whole-job total" : "") + (uncosted ? " · " + uncosted + " not yet costed" : "") + '</span></td><td class="n">' + fmtNum_(total) + " " + cur + "</td></tr>";
  return pageHead_("Jobs & parts used" + (y ? " " + y : "") + " – " + title, jobCount + " job" + (jobCount === 1 ? "" : "s") + " · " + count + " part lines · parts total " + fmtNum_(total) + " " + cur + " · by depot, then vehicle · Tab 5", ss) +
    "<table><tr><th>Date</th><th>Job / part</th><th>Qty / part no.</th><th>Workshop</th><th>From</th><th class=n>Cost " + cur + "</th></tr>" +
    (body || '<tr><td colspan="6" class="grey">No jobs or parts recorded' + (y ? " in " + y : "") + "</td></tr>") + "</table>" +
    '<div class="key">Most recent first. Each job is shown with its parts and prices underneath. The bold figure on a job is the whole job cost (parts, labour and other) and is not added to the totals. Totals are parts costs.</div>' +
    (uncosted || whole ? '<div class="key">Totals are parts costs only. A workshop job\'s parts cost is one figure for the whole job, shown on its first line ("job parts"). Older imported reports only have one figure for the whole job, parts and labour together ("whole job"), so it is shown but not added to the parts total. Lines "not yet costed" get a price when accounts enter the job cost.</div>' : "");
}

/** Does this job restart the service schedule? Only "Service" or "Service + Repair" – never Repair, Tyres, Bodywork…
 *  Supervisor reports sent before the "Type of work" question existed count as a service (blankIsService). */
function isServiceJob_(type, blankIsService) {
  const t = String(type || "").trim();
  if (!t) return !!blankIsService;
  return /service|revis/i.test(t);
}


// =====================================================================================
//  WORKSHOP APP – each workshop has its own link (key) and a PIN typed every time the app opens.
//  Nothing is remembered on the phone except the link; the PIN is checked on every request.
// =====================================================================================
const WORKSHOP_HEADERS = ["Name", "Key", "PIN", "Active", "Link", "Notes"];
const WORKSHOP_PAGE_URL = "https://dm27.com/fleet/app/workshop/";
const WS_MAX_TRIES_ = 5, WS_LOCK_SECS_ = 900;

/** Creates the Workshops tab (menu: DM27 Fleet ▸ Set up the Workshops tab). Adds the workshops already named in the Work Log. */
function setupWorkshops() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (ss.getSheetByName("Workshops")) return "Workshops tab already there";
  const sh = newSheet_(ss, "Workshops", WORKSHOP_HEADERS, "#b7791f");
  sh.getRange(2, 2, 300, 2).setNumberFormat("@");   // keys and PINs are text – keep leading zeros
  sh.getRange(2, 4, 300, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(["Yes", "No"], true).build());
  const seen = {}, names = [];
  table_(ss, "Work Log").rows.forEach(function (w) {
    const n = String(w["Workshop"] || "").trim(), k = n.toLowerCase().replace(/[^a-z0-9]/g, "");
    if (n && !seen[k]) { seen[k] = 1; names.push(n); }
  });
  const rows = (names.length ? names : ["Workshop 1"]).slice(0, 20).map(function (n) {
    const key = newKey_(), pin = String(1000 + Math.floor(Math.random() * 9000));
    return [n, key, pin, "Yes", WORKSHOP_PAGE_URL + "?k=" + key, ""];
  });
  sh.getRange(2, 1, rows.length, WORKSHOP_HEADERS.length).setValues(rows);
  [220, 120, 80, 70, 420, 300].forEach(function (w, i) { sh.setColumnWidth(i + 1, w); });
  sh.getRange(1, 2).setNote("Part of the workshop's personal link. Change it to lock that workshop out.");
  sh.getRange(1, 3).setNote("4–6 digits, typed every time the app opens. 5 wrong tries locks that link for 15 minutes.");
  sh.getRange(1, 5).setNote("Send this link to the workshop (WhatsApp). Tell them the PIN separately, e.g. by phone.");
  return "Workshops tab created with " + rows.length + " workshops";
}

function workshopFor_(ss, key, pin) {
  key = String(key || "").trim(); pin = String(pin || "").trim();
  if (!key) return { ok: false, error: "no workshop link" };
  const cache = CacheService.getScriptCache(), ck = "wsfail:" + key, fails = Number(cache.get(ck)) || 0;
  if (fails >= WS_MAX_TRIES_) return { ok: false, error: "locked", locked: true };
  const sh = ss.getSheetByName("Workshops");
  const hit = sh ? table_(ss, "Workshops").rows.filter(function (r) { return String(r["Key"]).trim() === key; })[0] : null;
  if (!hit || String(hit["Active"]).trim().toLowerCase() === "no") return { ok: false, error: "This workshop link is not active", badLink: true };
  if (!pin || String(hit["PIN"]).trim() !== pin) {
    cache.put(ck, String(fails + 1), WS_LOCK_SECS_);
    return { ok: false, error: "wrong PIN", badPin: true, triesLeft: Math.max(0, WS_MAX_TRIES_ - fails - 1) };
  }
  if (fails) cache.remove(ck);
  return { ok: true, name: String(hit["Name"]).trim() };
}

/** What the workshop app shows: every active vehicle with its open faults (no costs, no reports). */
function workshopData_(ss) {
  const cd = controllerData_(ss, { name: "", all: true, groups: [], sites: [] });
  const byReg = {};
  cd.defects.forEach(function (d) { (byReg[d.reg] = byReg[d.reg] || []).push({ r: d.r, sid: d.sid, item: d.item, problem: d.problem, status: d.status,
    date: d.date, by: d.by, photo: d.photo, times: d.times, last: d.last, latest: d.latest }); });
  const vehicles = cd.fleet.filter(function (v) { return v.active !== false; }).map(function (v) {
    return { reg: v.reg, make: v.make, site: v.site, km: v.latestKm || "", op: v.operational !== false, opWhy: v.opWhy || "", faults: byReg[v.reg] || [] };
  });
  const parts = {};
  Object.keys(cd.parts || {}).forEach(function (k) { parts[k] = { partNo: (cd.parts[k] || {}).partNo || "" }; });   // part names / numbers only – no prices
  return { ok: true, vehicles: vehicles, types: cd.types, workshops: cd.workshops, parts: parts, currency: cd.currency, builtAt: new Date().toISOString() };
}

function saveWorkshop_(ss, body, w) {
  const who = w.name + " (workshop)", now = new Date();
  const v = fleetState_(ss).byReg[normReg_(body.reg || (body.row || {})["Matrícula"])];
  if (!v) return { ok: false, error: "unknown vehicle" };
  if (body.kind === "wwork") {
    if (!/^WS-/.test(String(body.id || "")) || !body.row) return { ok: false, error: "bad payload" };
    body.row["Matrícula"] = v.reg; body.row["Entered by"] = who; body.row["Source"] = "Workshop app";
    body.row["Workshop"] = String(body.row["Workshop"] || "").trim() || w.name;
    body.followups = (body.followups || []).filter(String);
    (body.close || []).forEach(function (c) { if (c.status !== "In progress") c.status = "Closed"; });
    return saveWork_(ss, body);
  }
  if (body.kind === "wstatus") {   // started / waiting for parts – no work record
    const ds = ss.getSheetByName("Defects"); let n = 0;
    (body.close || []).forEach(function (c) {
      const cur = readRow_(ds, Number(c.r));
      if (String(cur["Submission ID"]) !== String(c.sid) || String(cur["Item"]) !== String(c.item)) return;
      writeRow_(ds, Number(c.r), { "Status": "In progress", "Action taken": (c.action || "Started") + " – " + w.name + " " + Utilities.formatDate(now, ss.getSpreadsheetTimeZone(), "dd/MM"), "Closed on": "" });
      n++;
    });
    return { ok: true, updated: n };
  }
  if (body.kind === "wop") return saveOpStatus_(ss, { reg: v.reg, set: "operational", note: body.note || "", by: who }, { all: true, name: who });
  if (body.kind === "wfault") {
    if (!body.item || !body.problem) return { ok: false, error: "bad payload" };
    const ds = getSheet_(ss, "Defects"), fid = "WF-" + String(body.id || newKey_()).replace(/^WF-/, "");
    if (findRow_(ds, fid)) return { ok: true, duplicate: true };   // sent twice (bad signal) – keep one
    appendRow_(ds, { "Received": now, "Submission ID": fid, "Date": now, "Vehicle": v.make, "Matrícula": v.reg,
      "Km": num_(body.km) || "", "Item": String(body.item).slice(0, 120), "Problem": String(body.problem).slice(0, 1000), "Photo": "",
      "Reported by": who, "Status": "Open", "Action taken": "", "Closed on": "" });
    writeFleet_(ss, fleetState_(ss), true);
    return { ok: true };
  }
  return { ok: false, error: "bad kind" };
}


const PT_VEHICLE_WORDS_ = [
  [/\bmacacos?\b/gi, "jack"], [/\bchaves? de rodas?\b/gi, "wheel spanner"], [/\btri[âa]ngulos?\b/gi, "warning triangle"],
  [/\bcoletes?( refletor(es)?| reflector(es)?)?\b/gi, "reflective vest"], [/\bextintor(es)?\b/gi, "fire extinguisher"],
  [/\bpastilhas?\b/gi, "brake pads"], [/\bcal[çc]os?\b/gi, "brake shoes"], [/\bpara-?brisas?\b/gi, "windscreen"],
  [/\bpiscas?\b/gi, "indicator"], [/\bpneus? sobressalentes?\b/gi, "spare tyre"], [/\bsuplente\b/gi, "spare tyre"]
];
/** Notes typed in the other language: "translation" + the original in small grey text (labelOnly: just the translation).
 *  Google's built-in translator (free, no key); results kept 6 hours. Falls back to the original text. */
function trTo_(text, target, e, muted, labelOnly) {
  text = String(text == null ? "" : text).trim(); if (!text) return "";
  let tr = "";
  try {
    const cache = CacheService.getScriptCache(), k = "tr3:" + target + ":" + Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, text, Utilities.Charset.UTF_8));
    tr = cache.get(k);
    if (tr === null) {
      let src = text;
      if (target === "en") PT_VEHICLE_WORDS_.forEach(function (w) { src = src.replace(w[0], w[1]); });   // vehicle words the translator gets wrong
      tr = LanguageApp.translate(src, "", target) || ""; cache.put(k, tr, 21600);
    }
  } catch (err) { tr = ""; }
  const same = function (a, b) { return String(a).toLowerCase().replace(/[^a-z0-9]/g, "") === String(b).toLowerCase().replace(/[^a-z0-9]/g, ""); };
  if (!tr || same(tr, text)) return e(text);
  if (labelOnly) return e(tr);
  return e(tr) + ' <span style="color:' + (muted || "#64748b") + ';font-size:11px;font-style:italic">(' + e(text) + ")</span>";
}
function enPt_(text, e, muted) { return trTo_(text, "en", e, muted); }


/** Test email to you – checks the "Copy of every email to" copy arrives (menu: Send a test email). */
function sendTestEmail() {
  const me = Session.getEffectiveUser().getEmail(), set = settings_(SpreadsheetApp.getActiveSpreadsheet());
  sendMail_({ to: me, subject: "DM27 Fleet – test email " + new Date().toISOString().slice(0, 16).replace("T", " "),
    htmlBody: "<p>Test email from DM27 Fleet.</p><p>A hidden copy should arrive at: <b>" + esc_(set["Copy of every email to"] || "(none set)") + "</b><br>Replies go to: <b>" +
      esc_(set["Replies go to"] || "(this Google account)") + "</b></p>" });
  return "sent to " + me;
}

/** Every system email goes through here: adds the "Copy of every email to" BCC and the "Replies go to" address from Settings.
 *  Accepts both MailApp forms: sendMail_({to, subject, …}) and sendMail_(to, subject, body, options). */
function sendMail_(a, subject, body, opts) {
  let o;
  if (typeof a === "object" && a !== null) o = Object.assign({}, a);
  else o = Object.assign({ to: a, subject: subject, body: body }, opts || {});
  try {
    const set = settings_(SpreadsheetApp.getActiveSpreadsheet());
    const copy = String(set["Copy of every email to"] || "").trim(), reply = String(set["Replies go to"] || "").trim();
    const have = (String(o.to || "") + "," + String(o.cc || "") + "," + String(o.bcc || "")).toLowerCase();
    if (/@/.test(copy) && have.indexOf(copy.toLowerCase()) < 0) o.bcc = o.bcc ? o.bcc + "," + copy : copy;
    if (/@/.test(reply) && !o.replyTo) o.replyTo = reply;
  } catch (e) { console.warn("mail settings: " + e); }
  if (!o.name) o.name = "DM27 Fleet";
  // GmailApp mangles 4-byte characters (most emoji) – send them as HTML codes, and keep them out of the subject
  if (o.htmlBody) o.htmlBody = String(o.htmlBody).replace(/[\uD800-\uDBFF][\uDC00-\uDFFF]/g, function (c) { return "&#" + c.codePointAt(0) + ";"; });
  if (o.subject) o.subject = String(o.subject).replace(/[\uD800-\uDBFF][\uDC00-\uDFFF]\uFE0F?\s?/g, "");
  let from = "";
  try { from = String(settings_(SpreadsheetApp.getActiveSpreadsheet())["Send emails from"] || "").trim(); } catch (e) {}
  if (/@/.test(from)) {
    try {
      if (GmailApp.getAliases().map(function (x) { return x.toLowerCase(); }).indexOf(from.toLowerCase()) < 0) throw new Error(from + " is not a Gmail 'Send mail as' address");
      const opt = { from: from, name: o.name };
      ["htmlBody", "cc", "bcc", "replyTo", "attachments", "inlineImages"].forEach(function (k) { if (o[k]) opt[k] = o[k]; });
      return GmailApp.sendEmail(o.to, o.subject, o.body || "This email needs HTML to display.", opt);
    } catch (e) { console.warn("sending as " + from + " failed – sent from the Google account instead: " + e); }
  }
  return MailApp.sendEmail(o);
}

// ---------------------------------------------------------------- "Today screen" email – the controller's Today page as an email
/** Same sections and order as dm27.com/fleet/app/controller/#today: tiles, off the road, vehicles with faults, service due,
 *  documents, no check for 7+ days, work recorded in the last 7 days, latest driver checks. login = null → whole fleet. */
function todayEmailData_(ss, login) {
  const cd = controllerData_(ss, login || null), tz = ss.getSpreadsheetTimeZone();
  return { cd: cd, day: Utilities.formatDate(new Date(), tz, "d MMM yyyy"), scope: login && !login.all ? login.name : "" };
}
function todayEmailSubject_(t, lang) {
  const s = todayStats_(t.cd), pt = lang === "pt";
  return pt
    ? "DM27 Fleet – Hoje" + (t.scope ? " – " + t.scope : "") + " – " + ptMonths_(t.day) + ": " + s.off.length + " fora de serviço, " + s.fregs.length + " viaturas com avarias, " + s.overdue + " revisões atrasadas"
    : "DM27 Fleet – Today" + (t.scope ? " – " + t.scope : "") + " – " + t.day + ": " + s.off.length + " off the road, " + s.fregs.length + " vehicle" + (s.fregs.length === 1 ? "" : "s") + " with faults, " + s.overdue + " service" + (s.overdue === 1 ? "" : "s") + " overdue";
}
function todayStats_(cd) {
  const START = "Vehicle starts & runs";
  const act = cd.fleet.filter(function (v) { return v.active !== false; }), byReg = {};
  act.forEach(function (v) { byReg[v.reg] = v; });
  const off = act.filter(function (v) { return v.operational === false; });
  const faults = {};
  cd.defects.forEach(function (d) { if (byReg[d.reg]) (faults[d.reg] = faults[d.reg] || []).push(d); });
  const ws = function (r) { return faults[r].some(function (d) { return d.item === START; }) ? 1 : 0; };
  const fregs = Object.keys(faults).sort(function (a, b) { return ws(b) - ws(a) || faults[b].length - faults[a].length; });
  const svc = act.filter(function (v) { return /^(OVERDUE|Due)/.test(v.status || ""); }).sort(function (a, b) {
    return ((a.status === "OVERDUE" ? 0 : 1) - (b.status === "OVERDUE" ? 0 : 1)) || ((a.kmTo == null ? 1e9 : a.kmTo) - (b.kmTo == null ? 1e9 : b.kmTo)); });
  const docs = [];
  act.forEach(function (v) { (v.expiries || []).forEach(function (e) { if (e.days !== "" && e.days !== null && e.days !== undefined && e.days <= 30) docs.push({ v: v, e: e }); }); });
  docs.sort(function (a, b) { return a.e.days - b.e.days; });
  const missed = act.filter(function (v) { return !v.check || v.check.days === undefined || v.check.days > 7; })
    .sort(function (a, b) { return (b.check && b.check.days !== undefined ? b.check.days : 1e9) - (a.check && a.check.days !== undefined ? a.check.days : 1e9); });
  const since = Date.now() - 7 * 864e5;
  const work = (cd.work || []).filter(function (w) { return (w.rec || w.t) >= since; }).sort(function (a, b) { return (b.rec || b.t) - (a.rec || a.t); });
  return { START: START, act: act, off: off, faults: faults, fregs: fregs, ws: ws, svc: svc, docs: docs, missed: missed, work: work,
    nFaults: cd.defects.filter(function (d) { return byReg[d.reg]; }).length, overdue: svc.filter(function (v) { return v.status === "OVERDUE"; }).length,
    checks: (cd.checks || []).slice(0, 12) };
}
function todayEmailHtml_(ss, t, set, lang) {
  // Built to look like the Today page itself: navy header with the gold line, a row of tiles, white cards in two columns,
  // one line per vehicle, then the work table and the driver-check feed.
  const pt = lang === "pt", L = function (en, p) { return pt ? p : en; }, e = esc_, s = todayStats_(t.cd), cur = e(set["Currency"] || "MZN");
  const C = { navy: "#011439", gold: "#f5a623", head: "#b7791f", ink: "#0f172a", muted: "#64748b", line: "#e2e8f0", row: "#eef1f4", bg: "#f4f6fa",
    bad: "#c62828", red: "#dc2626", badbg: "#fffafa", warn: "#b45309", warnbar: "#f59e0b", warnbg: "#fff4e0", ok: "#16a34a", okbg: "#e7f6ec" };
  const F = "font-family:Inter,'Segoe UI',Roboto,Helvetica,Arial,sans-serif;";
  const D = function (x) { return e(pt ? ptMonths_(x) : x); };
  const T = function (x) { return trTo_(x, pt ? "pt" : "en", e, C.muted); };
  const TL = function (x) { return trTo_(x, pt ? "pt" : "en", e, C.muted, true); };
  const vlink = function (reg) { return CONTROLLER_PAGE_URL + "#vehicle/" + encodeURIComponent(normReg_(reg)); };
  const tag = function (txt, bg, col) { return '<span style="display:inline-block;padding:2px 10px;border-radius:999px;font-size:12px;font-weight:700;background:' + bg + ";color:" + col + '">' + txt + "</span>"; };
  const count = function (n) { return n ? ' <span style="display:inline-block;min-width:12px;padding:0 7px;border-radius:999px;background:' + C.red + ';color:#fff;font-size:12px;font-weight:700;letter-spacing:0;text-align:center;vertical-align:middle">' + n + "</span>" : ""; };
  const h2 = function (title, n, extra) {
    return '<div style="font-size:12px;font-weight:800;letter-spacing:.12em;text-transform:uppercase;color:' + C.head + ';margin:0 0 10px">' +
      '<span style="display:inline-block;width:18px;height:2px;background:' + C.head + ';vertical-align:middle;margin-right:8px"></span>' + title + count(n) +
      (extra ? ' <span style="font-size:12px;font-weight:400;letter-spacing:0;text-transform:none;color:' + C.muted + '">' + extra + "</span>" : "") + "</div>";
  };
  const card = function (inner) { return '<table cellpadding="0" cellspacing="0" border="0" width="100%"><tr><td bgcolor="#ffffff" style="background:#ffffff;border:1px solid ' + C.line + ';border-radius:18px;padding:18px 20px;' + F + '">' + inner + "</td></tr></table>"; };
  // a Today-page row: registration · what · when
  const row = function (reg, main, side, bad) {
    const col = bad ? C.bad : C.ink;
    return '<tr><td style="padding:8px 10px 8px 0;border-bottom:1px solid ' + C.row + ';vertical-align:top;white-space:nowrap;width:100px">' +
      '<a href="' + vlink(reg) + '" style="color:' + col + ';font-weight:700;text-decoration:none">' + e(reg) + "</a></td>" +
      '<td style="padding:8px 10px 8px 0;border-bottom:1px solid ' + C.row + ';vertical-align:top;color:' + C.ink + '">' + main + "</td>" +
      '<td style="padding:8px 0;border-bottom:1px solid ' + C.row + ';vertical-align:top;text-align:right;white-space:nowrap;font-size:12px;color:' + (bad ? C.bad : C.muted) + '">' + (side || "") + "</td></tr>";
  };
  const MAXROWS = 9;   // the page shows about this many before its list scrolls
  const box = function (title, n, rows, empty) {
    const more = rows.length > MAXROWS ? '<p style="margin:10px 0 0;font-size:13px"><a href="' + CONTROLLER_PAGE_URL + '#today" style="color:' + C.navy + ';font-weight:700">' +
      L("+ " + (rows.length - MAXROWS) + " more – open the Today page", "+ " + (rows.length - MAXROWS) + " – abrir a página Hoje") + "</a></p>" : "";
    return card(h2(title, n) + (n ? '<table cellpadding="0" cellspacing="0" width="100%" style="border-collapse:collapse;font-size:14px">' + rows.slice(0, MAXROWS).join("") + "</table>" + more
      : '<p style="margin:0;color:' + C.muted + ';font-size:14px">' + empty + "</p>"));
  };
  const pair = function (a, b) {
    return '<table cellpadding="0" cellspacing="0" width="100%" class="tpair" style="border-collapse:separate;margin-top:16px"><tr>' +
      '<td class="tcol" width="50%" style="vertical-align:top;padding-right:8px">' + a + "</td>" +
      '<td class="tcol" width="50%" style="vertical-align:top;padding-left:8px">' + (b || "") + "</td></tr></table>";
  };
  const tile = function (n, label, kind) {
    // headline boxes: solid red = problem, amber = needs attention, green = all clear, white = plain count.
    // Each box is a cell of one table row, so every mail program (Outlook too) makes them the same size.
    const st = kind === "" ? "info" : n ? kind : "good";
    const sty = { bad: ["#c62828", "#c62828", "#ffffff", "#ffffff"], warn: ["#f59e0b", "#f59e0b", "#1f1300", "#3b2500"],
      good: ["#e8f5ec", "#9fd3b0", "#15803d", "#166534"], info: ["#ffffff", "#cbd5e1", C.navy, "#334155"] }[st];
    return '<td class="tile" width="14%" height="78" valign="top" bgcolor="' + sty[0] + '" style="width:14%;height:78px;vertical-align:top;background:' + sty[0] + ";border:1px solid " + sty[1] +
      ';border-radius:12px;padding:12px 12px 10px;' + F + '">' +
      '<div style="font-size:34px;line-height:38px;font-weight:800;color:' + sty[2] + '">' + (st === "good" ? "&#10003;&nbsp;0" : n) + "</div>" +
      '<div style="font-size:13px;line-height:17px;font-weight:600;color:' + sty[3] + ';margin-top:4px">' + label + "</div></td>";
  };

  // --- sections
  const offRows = s.off.map(function (v) { return row(v.reg, '<span style="color:' + C.ink + '">' + T(v.opWhy || L("Not operational", "Fora de serviço")) + "</span>", e(v.site), true); });
  const faultRows = s.fregs.map(function (r) {
    const l = s.faults[r], first = l[0], since = l.map(function (d) { return d.date; }).filter(String).sort(function (a, b) { return new Date(a) - new Date(b); })[0] || first.date;
    return row(r, l.length + " " + L(l.length === 1 ? "fault" : "faults", l.length === 1 ? "avaria" : "avarias") + " – " + TL(first.item) + (l.length > 1 ? " …" : ""), L("since ", "desde ") + D(since), !!s.ws(r));
  });
  const svcRows = s.svc.map(function (v) {
    const lab = pt ? String(v.label || v.status || "").replace(/OVERDUE/i, "ATRASADA").replace(/Due soon/i, "Em breve") : String(v.label || v.status || "");
    return row(v.reg, e(lab), v.kmTo !== null && v.kmTo !== undefined && v.kmTo !== "" ? L(fmtNum_(v.kmTo) + " km to go", "faltam " + fmtNum_(v.kmTo) + " km") : D(v.nextDate || ""), v.status === "OVERDUE");
  });
  const docName = function (x) { return pt ? ({ Inspection: "Inspeção", Insurance: "Seguro" }[x] || x) : x; };
  const docRows = s.docs.map(function (x) { return row(x.v.reg, e(docName(x.e.what)) + " " + D(x.e.date), x.e.days < 0 ? L("EXPIRED", "VENCIDO") : L(x.e.days + " days", x.e.days + " dias"), x.e.days < 0); });
  const missRows = s.missed.map(function (v) { return row(v.reg, e(v.make), v.check && v.check.date ? L("last ", "última ") + D(v.check.date) : L("never", "nunca")); });

  let h = '<!DOCTYPE html><html><head><meta name="viewport" content="width=device-width,initial-scale=1"><style>' +
    "@media only screen and (max-width:700px){.tcol{display:block!important;width:100%!important;padding:0 0 16px 0!important}.tpair{margin-top:0!important}.tiles{table-layout:auto!important}.tile{display:inline-block!important;width:30%!important;height:auto!important;min-height:84px;margin:0 1% 8px 0!important;box-sizing:border-box}.wk-hide{display:none!important}.chk-when{display:none!important}.chk-mob{display:inline!important}}</style></head>" +
    '<body style="margin:0;padding:0;background:' + C.bg + '">' +
    '<table cellpadding="0" cellspacing="0" border="0" width="100%" bgcolor="' + C.bg + '" style="background:' + C.bg + '"><tr><td style="' + F + "color:" + C.ink + '">' +
    // header bar, like the controller
    '<table cellpadding="0" cellspacing="0" border="0" width="100%"><tr><td bgcolor="' + C.navy + '" style="background:' + C.navy + ";border-bottom:3px solid " + C.gold + ';padding:12px 20px">' +
    '<table cellpadding="0" cellspacing="0" width="100%" style="max-width:1100px;margin:0 auto"><tr>' +
    '<td style="width:60px;vertical-align:middle"><img src="https://dm27.com/fleet/app/icons/dm27fleet-header.png" alt="DM27 Fleet" height="42" style="height:42px;border-radius:8px;display:block"></td>' +
    '<td style="vertical-align:middle;padding-left:12px;' + F + '"><div style="color:#fff;font-weight:800;font-size:17px">Fleet Controller</div>' +
    '<div style="color:#cbd5e1;font-size:12px">DM27 Fleet · ' + (t.scope ? e(t.scope) : L("all groups", "todos os grupos")) + " · " + D(t.day) + "</div></td>" +
    '<td style="vertical-align:middle" align="right"><table cellpadding="0" cellspacing="0" border="0"><tr><td bgcolor="' + C.gold + '" style="background:' + C.gold + ';border-radius:999px;padding:9px 18px">' +
    '<a href="' + CONTROLLER_PAGE_URL + '#today" style="color:' + C.navy + ';font-weight:800;font-size:15px;text-decoration:none;' + F + '">' + L("Open Today", "Abrir Hoje") + "</a></td></tr></table></td>" +
    "</tr></table></td></tr></table>" +
    '<div style="max-width:1100px;margin:0 auto;padding:18px 16px 24px">';
  // tiles
  h += '<table cellpadding="0" cellspacing="8" border="0" width="100%" class="tiles" style="table-layout:fixed;border-collapse:separate;border-spacing:8px;margin:-8px 0 0"><tr>' +
    tile(s.act.length, L("vehicles", "viaturas"), "") + tile(s.off.length, L("off the road", "fora de serviço"), "bad") + tile(s.nFaults, L("open faults", "avarias em aberto"), "warn") +
    tile(s.overdue, L("service overdue", "revisão atrasada"), "bad") + tile(s.svc.length - s.overdue, L("service due soon", "revisão em breve"), "warn") +
    tile(s.docs.filter(function (x) { return x.e.days < 0; }).length, L("docs expired", "docs vencidos"), "bad") + tile(s.missed.length, L("no check 7+ days", "sem inspeção 7+ dias"), "warn") + "</tr></table>";
  // two columns of cards, in the page's order
  h += pair(box("⛔ " + L("Off the road", "Fora de serviço"), s.off.length, offRows, L("Every vehicle is operational.", "Todas as viaturas estão operacionais.")),
            box("⚠ " + L("Vehicles with faults", "Viaturas com avarias"), s.fregs.length, faultRows, L("No open faults.", "Sem avarias em aberto.")));
  h += pair(box("&#128295; " + L("Service due", "Revisões"), s.svc.length, svcRows, L("No services due.", "Nenhuma revisão para breve.")),
            box("&#128196; " + L("Documents", "Documentos"), s.docs.length, docRows, L("No documents expiring in the next 30 days.", "Nenhum documento vence nos próximos 30 dias.")));
  h += pair(box("&#128203; " + L("No driver check for 7+ days", "Sem inspeção do motorista há 7+ dias"), s.missed.length, missRows, L("Every vehicle was checked this week.", "Todas as viaturas foram inspecionadas esta semana.")), "");
  // work recorded – full width table, like the page
  const th = function (x, right, cls) { return '<th class="' + (cls || "") + '" style="text-align:' + (right ? "right" : "left") + ";font-size:11px;letter-spacing:.08em;text-transform:uppercase;color:" + C.muted + ";font-weight:700;padding:8px 8px;background:#f8fafc;border-bottom:1px solid " + C.line + '">' + x + "</th>"; };
  const td = function (x, right, cls, bold) { return '<td class="' + (cls || "") + '" style="padding:8px 8px;' + (bold || cls ? "white-space:nowrap;" : "") + 'border-bottom:1px solid ' + C.row + ";vertical-align:top;text-align:" + (right ? "right" : "left") + (bold ? ";font-weight:700" : "") + '">' + x + "</td>"; };
  h += '<div style="margin-top:16px">' + card(h2(L("Work recorded – last 7 days", "Trabalhos registados – últimos 7 dias"), 0) + (s.work.length
    ? '<table cellpadding="0" cellspacing="0" width="100%" style="border-collapse:collapse;font-size:14px"><tr>' + th(L("Date", "Data"), false, "wk-hide") + th(L("Matrícula", "Matrícula")) + th(L("Type", "Tipo"), false, "wk-hide") + th(L("Work", "Trabalho")) + th("Total (" + cur + ")", true) + "</tr>" +
      s.work.map(function (w) {
        return "<tr>" + td(D(w.date), false, "wk-hide") + td('<a href="' + vlink(w.reg) + '" style="color:' + C.ink + ';text-decoration:none">' + e(w.reg) + "</a>", false, "", true) +
          td(w.src === "supervisor" ? tag(L("supervisor app", "app do supervisor"), "#eef1f4", "#5d6b7a") : e(w.type || ""), false, "wk-hide") + td(T(w.work || "")) +
          td(w.total !== null && w.total !== undefined && w.total !== "" ? fmtNum_(w.total) : '<span style="color:' + C.muted + '">' + L("to cost", "sem custo") + "</span>", true) + "</tr>";
      }).join("") + "</table>"
    : '<p style="margin:0;color:' + C.muted + ';font-size:14px">' + L("No work recorded in the last 7 days.", "Nenhum trabalho registado nos últimos 7 dias.") + "</p>")) + "</div>";
  // latest driver checks – the same feed of boxes as the page
  const chk = function (c) {
    const open = c.faults && c.faults.length ? c.open : (c.closed ? 0 : c.problems), bad = (c.starts === "No" || c.problems) && open;
    const badge = c.starts === "No" && open ? tag("⛔ " + L("WILL NOT START", "NÃO ARRANCA"), C.red, "#fff")
      : c.result === "ALL OK" || !c.problems ? tag("✓ " + L("All OK", "Tudo OK"), C.okbg, C.ok)
      : !open ? tag("✓ " + L(c.problems + " fault" + (c.problems === 1 ? "" : "s") + " closed", c.problems + (c.problems === 1 ? " avaria fechada" : " avarias fechadas")), "#eef1f4", "#5d6b7a")
      : tag("⚠ " + L(open + " problem" + (open === 1 ? "" : "s"), open + (open === 1 ? " problema" : " problemas")), C.red, "#fff");
    const lines = c.faults && c.faults.length ? '<ul style="margin:6px 0 0;padding-left:18px;font-size:14px">' + c.faults.map(function (f) {
      const fixed = /^closed$/i.test(f.status), prog = /progress/i.test(f.status), col = fixed ? C.ok : prog ? C.warn : C.red;
      return '<li style="color:' + col + '"><b>' + TL(f.item) + "</b>: " + T(f.problem) + (fixed ? " – " + L("fixed", "reparada") : prog ? " – " + L("in progress", "em curso") : "") + "</li>";
    }).join("") + "</ul>" : "";
    return '<a href="' + vlink(c.reg) + '" style="display:block;text-decoration:none;color:' + C.ink + ';margin-bottom:8px">' +
      '<div style="border:1px solid ' + C.line + ";border-left:5px solid " + (bad ? C.red : C.ok) + ";border-radius:14px;padding:10px 14px;background:" + (bad ? C.badbg : "#fff") + '">' +
      '<table cellpadding="0" cellspacing="0" width="100%"><tr><td class="chk-when" style="width:130px;vertical-align:top;font-size:13px;color:' + C.muted + ';padding-top:2px">' + D(c.received) + "</td>" +
      '<td style="vertical-align:top"><div class="chk-in"><b style="font-size:16px">' + e(c.reg) + '</b> <span style="color:' + C.muted + '">' + e(c.make) + " · " + e(c.site) + "</span> " + badge + "</div>" +
      '<div style="font-size:13px;color:' + C.muted + ';margin-top:3px"><span class="chk-mob" style="display:none">' + L("Received ", "Recebida ") + D(c.received) + " · </span>" + e(c.type || "") + " " + L("check", "inspeção") + " " + D(c.date || "") + " · " + e(c.by) + (c.km ? " · " + fmtNum_(c.km) + " km" : "") + "</div>" +
      lines + "</td></tr></table></div></a>";
  };
  h += '<div style="margin-top:16px">' + card(h2(L("Latest driver checks", "Últimas inspeções dos motoristas"), 0, L("– newest received first · click one to open the vehicle", "– as mais recentes primeiro · clique para abrir a viatura")) +
    (s.checks.length ? s.checks.map(chk).join("") : '<p style="margin:0;color:' + C.muted + ';font-size:14px">' + L("No checks received yet.", "Ainda não chegaram inspeções.") + "</p>")) + "</div>";
  h += '<p style="color:' + C.muted + ';font-size:12px;margin:18px 4px 0">' +
    L("Automatic email from DM27 Fleet – the Today page of the controller, every morning at 06:00." + (t.scope ? " This version covers " + e(t.scope) + " only." : "") +
        " Click a vehicle to open it. Notes typed in Portuguese are translated – the original is shown in grey. To change your days, language or report, reply to this email.",
      "Email automático do DM27 Fleet – a página Hoje do controlador, todas as manhãs às 06:00." + (t.scope ? " Esta versão cobre só " + e(t.scope) + "." : "") +
        " Clique numa viatura para a abrir. Notas escritas em inglês são traduzidas – o original aparece a cinzento. Para mudar os dias, a língua ou o relatório, responda a este email.") +
    "</p></div></td></tr></table></body></html>";
  return h;
}
/** Preview of the Today-screen email (whole fleet, English) – sent to you only. */
function todayEmailPreview() {
  const ss = SpreadsheetApp.getActiveSpreadsheet(), t = todayEmailData_(ss, null);
  sendMail_({ to: Session.getEffectiveUser().getEmail(), subject: "[Preview] " + todayEmailSubject_(t, "en"), htmlBody: todayEmailHtml_(ss, t, settings_(ss), "en") });
  return "sent";
}
/** Adds the Report column (Daily summary / Today screen) to the Supervisors tab. */
function setupReportColumn() {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Supervisors"); if (!sh) return "no Supervisors tab";
  const hs = headers_(sh); if (hs.indexOf(REPORT_COL_) >= 0) return "already there";
  const c = hs.length + 1, n = Math.max(sh.getLastRow() - 1, 1) + 40;
  sh.getRange(1, c).setValue(REPORT_COL_).setFontWeight("bold").setFontColor("#ffffff").setBackground("#5f6368").setHorizontalAlignment("center")
    .setNote("Which email: Daily summary (the last 24 hours) or Today screen (the same as the Today page of the controller: everything that needs action now).");
  sh.getRange(2, c, n, 1).setValue(REPORT_DAILY_).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList([REPORT_DAILY_, REPORT_TODAY_], true).build());
  sh.setColumnWidth(c, 120);
  return "Report column added";
}
const REPORT_COL_ = "Report", REPORT_DAILY_ = "Daily summary", REPORT_TODAY_ = "Today screen";


/* =====================================================================================================
   INVOICE APP – scan a supplier invoice on a phone, the AI reads it, every line goes onto the right vehicle.
   Each person has their own link (?k=KEY) + PIN on the "Invoice users" tab, so every scan shows who did it.
   The AI key lives in Project Settings ▸ Script properties ▸ ANTHROPIC_API_KEY (never in the sheet).
   ===================================================================================================== */
const INVUSER_HEADERS = ["Name", "Key", "PIN", "Role", "Sees", "Active", "Link", "Notes"];
const INVOICE_LOG_HEADERS = ["Received", "Invoice ID", "Supplier", "Invoice no.", "Invoice date", "Currency", "Invoice total", "Tax",
  "Vehicles", "Work IDs", "Scanned by", "Differences", "Invoice", "Status", "Notes"];
const INVOICE_APP_URL = "https://dm27.com/fleet/app/invoices/";
const INV_ROLES = ["Fleet controller", "Depot manager", "Workshop", "Office / accounts"];
const INV_SETTINGS_ = [
  ["Invoice report to", "rod@lbhmozambique.com", "Gets the daily invoice report at 18:00 (Maputo): every invoice scanned that day, who scanned it, and any differences found. Several addresses allowed."],
  ["Invoice costs include tax", "Yes", "Yes = each vehicle's share of the invoice tax (IVA) is added to its costs as 'Other cost'. No = costs are recorded without tax."],
  ["AI model", "claude-sonnet-5-5", "The AI that reads invoices. Only change if told to."]
];
INV_SETTINGS_.forEach(function (r) { if (!DEFAULT_SETTINGS.some(function (d) { return d[0] === r[0]; })) DEFAULT_SETTINGS.push(r); });

/** Creates the Invoice users and Invoices tabs, the settings rows and the 18:00 report (menu: DM27 Fleet ▸ Set up the invoice app). */
function setupInvoiceApp() {
  const ss = SpreadsheetApp.getActiveSpreadsheet(), out = [];
  if (!ss.getSheetByName("Invoice users")) {
    const sh = newSheet_(ss, "Invoice users", INVUSER_HEADERS, "#7c3aed");
    sh.getRange(2, 2, 300, 2).setNumberFormat("@");
    sh.getRange(2, 4, 300, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(INV_ROLES, true).build());
    sh.getRange(2, 6, 300, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(["Yes", "No"], true).build());
    const people = [["Rod Morgan", "Fleet controller", "All"]];
    table_(ss, "Supervisors").rows.forEach(function (r) {
      if (String(r["Active"]).toLowerCase() !== "yes" || String(r["Receives"]) !== "Own site") return;
      const g = groups_(ss).filter(function (x) { return x.sites.indexOf(String(r["Site"]).trim().toLowerCase()) >= 0; })[0];
      people.push([String(r["Name"]).trim(), "Depot manager", g ? g.name : "All"]);
    });
    table_(ss, "Workshops").rows.forEach(function (r) { if (String(r["Active"]).toLowerCase() !== "no" && String(r["Name"]).trim()) people.push([String(r["Name"]).trim(), "Workshop", "All"]); });
    people.push(["Office", "Office / accounts", "All"]);
    const rows = people.map(function (p) {
      const key = newKey_(), pin = String(1000 + Math.floor(Math.random() * 9000));
      return [p[0], key, pin, p[1], p[2], "Yes", INVOICE_APP_URL + "?k=" + key, ""];
    });
    sh.getRange(2, 1, rows.length, INVUSER_HEADERS.length).setValues(rows);
    [200, 110, 70, 140, 140, 60, 400, 260].forEach(function (w, i) { sh.setColumnWidth(i + 1, w); });
    sh.getRange(1, 2).setNote("Part of the person's own link. Change it to lock that person out.");
    sh.getRange(1, 3).setNote("4–6 digits, typed every time the app opens. 5 wrong tries locks that link for 15 minutes.");
    sh.getRange(1, 5).setNote("All = every vehicle. Or a group name from the Groups tab (e.g. Maputo) = only that group's vehicles.");
    sh.getRange(1, 7).setNote("Send this link to the person (WhatsApp). Tell them the PIN separately, e.g. by phone.");
    out.push("Invoice users tab created with " + rows.length + " people");
  }
  if (!ss.getSheetByName("Invoices")) { newSheet_(ss, "Invoices", INVOICE_LOG_HEADERS, "#7c3aed"); out.push("Invoices tab created"); }
  const st = ss.getSheetByName("Settings"), have = st.getRange(1, 1, st.getLastRow(), 1).getValues().map(function (r) { return String(r[0]).trim(); });
  INV_SETTINGS_.forEach(function (r) { if (have.indexOf(r[0]) < 0) { st.appendRow(r); out.push("setting added: " + r[0]); } });
  if (!ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === "sendInvoiceReport"; })) {
    ScriptApp.newTrigger("sendInvoiceReport").timeBased().everyDays(1).atHour(18).inTimezone("Africa/Maputo").create();
    out.push("18:00 invoice report scheduled");
  }
  out.push(aiKey_() ? "AI key is set" : "AI key NOT set yet – Project Settings ▸ Script properties ▸ ANTHROPIC_API_KEY");
  return out.join(" · ");
}

function aiKey_() { return String(PropertiesService.getScriptProperties().getProperty("ANTHROPIC_API_KEY") || "").trim(); }

function invUserFor_(ss, key, pin) {
  key = String(key || "").trim(); pin = String(pin || "").trim();
  if (!key) return { ok: false, error: "no link" };
  const cache = CacheService.getScriptCache(), ck = "invfail:" + key, fails = Number(cache.get(ck)) || 0;
  if (fails >= WS_MAX_TRIES_) return { ok: false, error: "locked", locked: true };
  const hit = ss.getSheetByName("Invoice users") ? table_(ss, "Invoice users").rows.filter(function (r) { return String(r["Key"]).trim() === key; })[0] : null;
  if (!hit || String(hit["Active"]).trim().toLowerCase() === "no") return { ok: false, error: "This link is not active", badLink: true };
  if (!pin || String(hit["PIN"]).trim() !== pin) {
    cache.put(ck, String(fails + 1), WS_LOCK_SECS_);
    return { ok: false, error: "wrong PIN", badPin: true, triesLeft: Math.max(0, WS_MAX_TRIES_ - fails - 1) };
  }
  if (fails) cache.remove(ck);
  const sees = String(hit["Sees"] || "").trim(), gs = groups_(ss);
  let login = { name: String(hit["Name"]).trim(), all: true, groups: gs.map(function (g) { return g.name; }), sites: [] };
  if (sees && !/^all/i.test(sees)) {
    const names = sees.split(",").map(function (s) { return s.trim().toLowerCase(); }), mine = gs.filter(function (g) { return names.indexOf(g.name.toLowerCase()) >= 0; });
    login = { name: login.name, all: false, groups: mine.map(function (g) { return g.name; }), sites: [].concat.apply([], mine.map(function (g) { return g.sites; })) };
  }
  return { ok: true, name: login.name, role: String(hit["Role"] || ""), login: login };
}

/** What the invoice app needs: the vehicles this person can see, their open faults and the work recorded in the last 60 days (with parts). */
function invoiceAppData_(ss, u) {
  const fs = fleetState_(ss), d60 = addDays_(new Date(), -60);
  const vis = Object.keys(fs.byReg).map(function (k) { return fs.byReg[k]; }).filter(function (v) { return v.active !== false && canSee_(u.login, v.site); });
  const by = {};
  vis.forEach(function (v) { by[normReg_(v.reg)] = { reg: v.reg, make: v.make, site: v.site, km: v.latestKm || "", faults: [], recent: [] }; });
  table_(ss, "Defects").rows.forEach(function (d) {
    const x = by[normReg_(d["Matrícula"])]; if (!x || /^closed$/i.test(String(d["Status"] || "").trim())) return;
    x.faults.push({ item: String(d["Item"] || ""), problem: String(d["Problem"] || "").slice(0, 160), status: String(d["Status"] || "Open") });
  });
  const parts = {};
  if (ss.getSheetByName("Parts Used")) table_(ss, "Parts Used").rows.forEach(function (p) { const id = String(p["Work ID"]); (parts[id] = parts[id] || []).push({ part: String(p["Part"] || ""), qty: num_(p["Qty"]) || 1, line: num_(p["Line cost"]) }); });
  if (ss.getSheetByName("Work Log")) table_(ss, "Work Log").rows.forEach(function (w) {
    const x = by[normReg_(w["Matrícula"])], dt = w["Date"] instanceof Date ? w["Date"] : (w["Received"] instanceof Date ? w["Received"] : null);
    if (!x || !dt || dt < d60) return;
    const id = String(w["Work ID"]);
    x.recent.push({ id: id, date: fmtDate_(dt), iso: Utilities.formatDate(dt, ss.getSpreadsheetTimeZone(), "yyyy-MM-dd"), workshop: String(w["Workshop"] || ""), type: String(w["Type"] || ""),
      work: String(w["Work done"] || "").slice(0, 300), parts: parts[id] || [], total: num_(w["Total cost"]), invoiceNo: String(w["Invoice no."] || ""),
      by: String(w["Entered by"] || ""), src: String(w["Source"] || "") });
  });
  const vehicles = Object.keys(by).map(function (k) { return by[k]; }).sort(function (a, b) { return a.reg.localeCompare(b.reg); });
  vehicles.forEach(function (v) { v.recent.sort(function (a, b) { return b.iso.localeCompare(a.iso); }); });
  const set = settings_(ss);
  return { ok: true, me: { name: u.name, role: u.role }, vehicles: vehicles, types: WORK_TYPES, currency: set["Currency"] || "MZN",
    aiReady: !!aiKey_(), mine: invoiceHistory_(ss, u.name), builtAt: new Date().toISOString() };
}

/** The last 15 invoices this person scanned (shown in the app). */
function invoiceHistory_(ss, name) {
  if (!ss.getSheetByName("Invoices")) return [];
  return table_(ss, "Invoices").rows.filter(function (r) { return String(r["Scanned by"]).trim() === name; }).slice(-15).reverse().map(function (r) {
    return { received: r["Received"] instanceof Date ? fmtDate_(r["Received"]) : String(r["Received"] || ""), supplier: String(r["Supplier"] || ""), no: String(r["Invoice no."] || ""),
      total: num_(r["Invoice total"]), vehicles: String(r["Vehicles"] || ""), status: String(r["Status"] || ""), diffs: String(r["Differences"] || "") ? 1 : 0 };
  });
}

/** POST kind "iread": keep the pages in Drive, ask the AI to read them, tidy the answer. */
function readInvoice_(ss, body, u) {
  const key = aiKey_();
  if (!key) return { ok: false, error: "The AI reading is not switched on yet – the fleet controller needs to add the AI key.", noKey: true };
  const pages = (body.pages || []).filter(function (p) { return p && p.data; }).slice(0, 6);
  if (!pages.length) return { ok: false, error: "no pages" };
  // 1. keep the pages (Drive ▸ Vehicle Invoices ▸ _Scanned ▸ <scan id>)
  const root = folderByName_(INVOICE_FOLDER_NAME, "INVOICE_FOLDER_ID");
  const it = root.getFoldersByName("_Scanned"), inbox = it.hasNext() ? it.next() : root.createFolder("_Scanned");
  const scanId = "IN-" + Utilities.formatDate(new Date(), "Africa/Maputo", "yyMMdd-HHmmss") + "-" + newKey_().slice(0, 4);
  const sf = inbox.createFolder(scanId), files = [];
  pages.forEach(function (p, i) {
    const mime = /pdf/i.test(p.mime) ? "application/pdf" : (/png/i.test(p.mime) ? "image/png" : "image/jpeg");
    files.push(sf.createFile(Utilities.newBlob(Utilities.base64Decode(p.data), mime, "page " + (i + 1) + (mime === "application/pdf" ? ".pdf" : mime === "image/png" ? ".png" : ".jpg"))));
  });
  // 2. what the AI is told about the fleet
  const app = invoiceAppData_(ss, u);
  const fleetTxt = app.vehicles.map(function (v) {
    return v.reg + " | " + v.make + " | " + v.site + (v.faults.length ? " | open faults: " + v.faults.slice(0, 8).map(function (f) { return f.item + " – " + f.problem.slice(0, 60); }).join("; ") : "") +
      (v.recent.length ? " | recent work: " + v.recent.slice(0, 4).map(function (w) { return w.date + " " + w.workshop + ": " + w.work.slice(0, 80) + (w.parts.length ? " [" + w.parts.map(function (p) { return p.qty + "× " + p.part; }).join(", ") + "]" : "") + (w.total ? "" : " (no cost yet)"); }).join("; ") : "");
  }).join("\n");
  const sys = "You read vehicle workshop and parts invoices for a vehicle fleet in Mozambique (documents are usually in Portuguese, amounts usually in MZN/Meticais). " +
    "Return ONLY one JSON object, no other text. Read every line item. Never invent lines or amounts: if a value cannot be read, use null.";
  const prompt = "The fleet's vehicles (registration | make | depot | open faults | recent work):\n" + fleetTxt + "\n\n" +
    "Read this invoice (" + pages.length + " page" + (pages.length > 1 ? "s" : "") + ") and return JSON exactly like this:\n" +
    '{"supplier":"","invoice_number":"","invoice_date":"YYYY-MM-DD","currency":"MZN","subtotal":0,"tax":0,"total":0,' +
    '"document_regs":["registrations printed anywhere on the invoice"],"km":null,' +
    '"lines":[{"description":"as printed","part_number":null,"qty":1,"unit_price":0,"line_total":0,"kind":"part|labour|other",' +
    '"reg":"registration from the list above, or null","reg_source":"on_line|on_invoice|matched_work|none","confidence":0.0,"why":"short reason"}],' +
    '"work_summary":{"<reg>":"one short English line saying what was done on that vehicle"},"notes":"anything odd, in English"}\n' +
    "Rules: kind = part for parts/materials/oil/tyres/fluids, labour for mão de obra/labour/service hours, other for anything else (transport, towing, sundries, discount lines). " +
    "Amounts are numbers without thousands separators (Portuguese invoices use 1.234,56 – convert to 1234.56). line_total excludes tax when the invoice shows tax separately. " +
    "reg: only a registration from the list above (registrations look like ABC 123 MC; ignore spacing and dashes). Use on_line when the line itself names it, on_invoice when the invoice names one vehicle for all lines, " +
    "matched_work when you chose it because it matches an open fault or recent work, none (reg null) when you cannot tell. confidence: 0.9+ only when the registration is printed; matched_work at most 0.6. " +
    "If several vehicles are on one invoice, give each line its own vehicle.";
  const content = pages.map(function (p) {
    return /pdf/i.test(p.mime) ? { type: "document", source: { type: "base64", media_type: "application/pdf", data: p.data } }
      : { type: "image", source: { type: "base64", media_type: /png/i.test(p.mime) ? "image/png" : "image/jpeg", data: p.data } };
  });
  content.push({ type: "text", text: prompt });
  const model = String(settings_(ss)["AI model"] || "claude-sonnet-5-5").trim();
  let res, txt;
  try {
    res = UrlFetchApp.fetch("https://api.anthropic.com/v1/messages", { method: "post", contentType: "application/json", muteHttpExceptions: true,
      headers: { "x-api-key": key, "anthropic-version": "2023-06-01" },
      payload: JSON.stringify({ model: model, max_tokens: 6000, system: sys, messages: [{ role: "user", content: content }] }) });
    txt = res.getContentText();
  } catch (err) { return { ok: false, error: "Could not reach the AI: " + err }; }
  if (res.getResponseCode() !== 200) {
    console.error("AI " + res.getResponseCode() + ": " + txt.slice(0, 500));
    return { ok: false, error: "The AI could not read it (" + res.getResponseCode() + ")" + (res.getResponseCode() === 401 ? " – the AI key is wrong" : res.getResponseCode() === 529 || res.getResponseCode() === 429 ? " – busy, try again in a minute" : "") };
  }
  let inv;
  try {
    const j = JSON.parse(txt), t = (j.content || []).filter(function (c) { return c.type === "text"; }).map(function (c) { return c.text; }).join("");
    inv = JSON.parse(t.slice(t.indexOf("{"), t.lastIndexOf("}") + 1));
  } catch (err) { console.error("AI answer not JSON: " + String(txt).slice(0, 800)); return { ok: false, error: "The AI answer could not be understood – try a clearer photo." }; }
  return tidyInvoice_(ss, inv, app, { scanId: scanId, folderId: sf.getId(), pages: files.length });
}

/** Cleans the AI answer: registrations checked against the fleet, numbers made numbers, duplicate invoices found. */
function tidyInvoice_(ss, inv, app, file) {
  const known = {}; app.vehicles.forEach(function (v) { known[normReg_(v.reg)] = v.reg; });
  const fix = function (r) {
    const n = normReg_(r || ""); if (!n) return null;
    if (known[n]) return known[n];
    const close = Object.keys(known).filter(function (k) { return k.length === n.length && k.split("").filter(function (c, i) { return c !== n[i]; }).length === 1; });
    return close.length === 1 ? known[close[0]] : null;   // one letter misread (O/0, I/1)
  };
  const N = function (x) { if (x === null || x === undefined || x === "") return null; const v = Number(String(x).replace(/[^\d.\-]/g, "")); return isNaN(v) ? null : v; };
  const docRegs = (inv.document_regs || []).map(fix).filter(String);
  const lines = (inv.lines || []).map(function (l, i) {
    let qty = N(l.qty) || 1, unit = N(l.unit_price), tot = N(l.line_total);
    if (tot === null && unit !== null) tot = Math.round(unit * qty * 100) / 100;
    if (unit === null && tot !== null) unit = Math.round(tot / qty * 100) / 100;
    let reg = fix(l.reg), src = String(l.reg_source || "none"), conf = Number(l.confidence) || 0;
    if (!reg && docRegs.length === 1) { reg = docRegs[0]; src = "on_invoice"; conf = Math.max(conf, 0.85); }
    if (l.reg && !reg) { src = "none"; conf = 0; }
    const kind = /labou?r|m[ãa]o/i.test(l.kind) ? "labour" : /part/i.test(l.kind) ? "part" : "other";
    return { n: i + 1, desc: String(l.description || "").trim(), partNo: l.part_number ? String(l.part_number) : "", qty: qty, unit: unit, total: tot, kind: kind,
      reg: reg, src: src, conf: conf, sure: !!reg && conf >= 0.75 && src !== "matched_work", why: String(l.why || "") };
  });
  const sum = lines.reduce(function (t, l) { return t + (l.total || 0); }, 0);
  const out = { ok: true, scanId: file.scanId, folderId: file.folderId, pages: file.pages,
    inv: { supplier: String(inv.supplier || "").trim(), number: String(inv.invoice_number || "").trim(), date: /^\d{4}-\d\d-\d\d$/.test(inv.invoice_date || "") ? inv.invoice_date : "",
      currency: String(inv.currency || app.currency || "").trim() || app.currency, subtotal: N(inv.subtotal), tax: N(inv.tax) || 0, total: N(inv.total), km: N(inv.km),
      docRegs: docRegs, notes: String(inv.notes || ""), linesSum: Math.round(sum * 100) / 100 },
    summary: inv.work_summary || {}, lines: lines, dup: null };
  out.dup = invoiceDuplicate_(ss, out.inv.supplier, out.inv.number);
  return out;
}

function invoiceDuplicate_(ss, supplier, number) {
  const n = String(number || "").replace(/[^a-z0-9]/gi, "").toLowerCase(); if (!n) return null;
  const sup = String(supplier || "").toLowerCase().replace(/[^a-z0-9]/g, "").slice(0, 6);
  if (ss.getSheetByName("Invoices")) {
    const hit = table_(ss, "Invoices").rows.filter(function (r) {
      return String(r["Status"]) !== "Removed" && String(r["Invoice no."]).replace(/[^a-z0-9]/gi, "").toLowerCase() === n &&
        (!sup || String(r["Supplier"]).toLowerCase().replace(/[^a-z0-9]/g, "").slice(0, 6) === sup);
    })[0];
    if (hit) return { by: String(hit["Scanned by"]), on: hit["Received"] instanceof Date ? fmtDate_(hit["Received"]) : "", vehicles: String(hit["Vehicles"] || "") };
  }
  return null;
}

/** POST kind "isave": one record per vehicle (or the costs added to the job already recorded), the Invoices log row, files tidied. */
function saveInvoice_(ss, body, u) {
  const inv = body.inv || {}, groups = (body.groups || []).filter(function (g) { return g.reg && (g.lines || []).length; });
  if (!groups.length) return { ok: false, error: "nothing to save" };
  const dup = invoiceDuplicate_(ss, inv.supplier, inv.number);
  if (dup) return { ok: false, error: "This invoice was already scanned by " + dup.by + " on " + dup.on + ".", dup: dup };
  const fs = fleetState_(ss), set = settings_(ss), withTax = !/^no/i.test(String(set["Invoice costs include tax"] || "Yes"));
  for (let i = 0; i < groups.length; i++) {
    const v = fs.byReg[normReg_(groups[i].reg)];
    if (!v) return { ok: false, error: "unknown vehicle " + groups[i].reg };
    if (!canSee_(u.login, v.site)) return { ok: false, error: groups[i].reg + " is not one of your vehicles" };
  }
  // files: _Scanned/<id> → <reg>/<date reg inv no> (one vehicle) or _Invoices/<supplier no> (several)
  let link = "", folder = null;
  try {
    folder = DriveApp.getFolderById(String(body.folderId));
    const root = folderByName_(INVOICE_FOLDER_NAME, "INVOICE_FOLDER_ID");
    const label = (inv.date || "") + " " + (inv.supplier || "Supplier").slice(0, 30) + (inv.number ? " inv " + inv.number : "");
    const dest = groups.length === 1 ? (function () { const r = prettyReg_(groups[0].reg), it = root.getFoldersByName(r); return it.hasNext() ? it.next() : root.createFolder(r); })()
      : (function () { const it = root.getFoldersByName("_Invoices"); return it.hasNext() ? it.next() : root.createFolder("_Invoices"); })();
    folder.setName(label.trim() + (groups.length > 1 ? " – " + groups.map(function (g) { return prettyReg_(g.reg); }).join(", ") : " " + prettyReg_(groups[0].reg)));
    folder.moveTo(dest);
    const fl = folder.getFiles(), list = []; while (fl.hasNext()) list.push(fl.next());
    link = list.length === 1 ? list[0].getUrl() : folder.getUrl();
  } catch (err) { console.warn("invoice files: " + err); }
  const linkF = link ? '=HYPERLINK("' + link + '","View invoice")' : "";
  const who = u.name + " (invoice app)", wl = getFleetSheet_(ss, "Work Log", WORK_HEADERS), done = [], workIds = [];
  const lineSum = groups.reduce(function (t, g) { return t + g.lines.reduce(function (s, l) { return s + (Number(l.total) || 0); }, 0); }, 0);
  const tax = withTax ? (Number(inv.tax) || 0) : 0;
  groups.forEach(function (g, gi) {
    const reg = prettyReg_(g.reg), lines = g.lines;
    const parts = lines.filter(function (l) { return l.kind === "part"; }).map(function (l) {
      const q = Number(l.qty) || 1, tot = Number(l.total) || 0; return { part: String(l.desc || "").slice(0, 150), partNo: l.partNo || "", qty: q, unit: Math.round(tot / q * 100) / 100 };
    });
    const labour = lines.filter(function (l) { return l.kind === "labour"; }).reduce(function (t, l) { return t + (Number(l.total) || 0); }, 0);
    let other = lines.filter(function (l) { return l.kind === "other"; }).reduce(function (t, l) { return t + (Number(l.total) || 0); }, 0);
    const own = lines.reduce(function (t, l) { return t + (Number(l.total) || 0); }, 0);
    const taxShare = tax && lineSum ? Math.round(tax * own / lineSum * 100) / 100 : 0;
    other += taxShare;
    const partsCost = parts.reduce(function (t, p) { return t + p.qty * p.unit; }, 0), total = Math.round((partsCost + labour + other) * 100) / 100;
    const note = "Invoice " + (inv.supplier || "") + (inv.number ? " no. " + inv.number : "") + " scanned by " + u.name + (taxShare ? " · includes tax share " + taxShare : "") +
      (g.split ? " · part of a shared line" : "");
    const r = g.linkTo ? findRow_(wl, String(g.linkTo)) : 0;
    if (r) {   // the workshop/controller already recorded the job without costs – fill them in
      const cur = readRow_(wl, r), ps = getFleetSheet_(ss, "Parts Used", PARTS_HEADERS);
      // the parts the workshop typed without prices are replaced by the invoice's priced lines (kept in Notes for the record)
      if (parts.length && ps.getLastRow() > 1) {
        const ph = headers_(ps), iw = ph.indexOf("Work ID"), ic = ph.indexOf("Line cost"), iu = ph.indexOf("Unit cost"), pv = ps.getRange(2, 1, ps.getLastRow() - 1, ph.length).getValues();
        for (let k = pv.length - 1; k >= 0; k--) if (String(pv[k][iw]) === String(g.linkTo) && !num_(pv[k][ic]) && !num_(pv[k][iu])) ps.deleteRow(k + 2);
      }
      const typed = String(cur["Parts"] || "").trim();
      writeRow_(wl, r, { "Parts cost": partsCost || "", "Labour cost": labour || "", "Other cost": other || "", "Total cost": total || "",
        "Invoice no.": inv.number || cur["Invoice no."], "Invoice": linkF || cur["Invoice"],
        "Parts": parts.length ? parts.map(function (p) { return p.qty + " × " + p.part + (p.partNo ? " (" + p.partNo + ")" : ""); }).join("\n") : cur["Parts"],
        "Notes": (String(cur["Notes"] || "").trim() ? cur["Notes"] + "\n" : "") + "Costs added from " + note + (parts.length && typed ? "\nParts as typed by " + String(cur["Entered by"] || "the workshop") + ": " + typed.replace(/\n/g, ", ") : "") });
      parts.forEach(function (p) { appendRow_(ps, { "Work ID": g.linkTo, "Date": cur["Date"], "Matrícula": reg, "Site": cur["Site"], "Part": p.part, "Part no.": p.partNo, "Qty": p.qty, "Unit cost": p.unit || "", "Line cost": p.unit ? p.qty * p.unit : "", "Workshop": inv.supplier || cur["Workshop"] }); });
      workIds.push(String(g.linkTo)); done.push(reg + " " + total + " (added to " + g.linkTo + ")");
    } else {
      const id = "IV-" + String(body.scanId || newKey_()).replace(/^IN-/, "") + "-" + (gi + 1);
      saveWork_(ss, { id: id, parts: parts, row: { "Date": g.date || inv.date || Utilities.formatDate(new Date(), "Africa/Maputo", "yyyy-MM-dd"), "Matrícula": reg,
        "Type": g.type || "Repair", "Km": g.km || "", "Workshop": inv.supplier || "", "Work done": String(g.work || "").trim() || lines.map(function (l) { return l.desc; }).join(", ").slice(0, 400),
        "Labour cost": labour, "Other cost": other, "Total cost": total, "Invoice no.": inv.number || "", "Entered by": who, "Source": "Invoice app", "Notes": note } });
      const rr = findRow_(wl, id); if (rr && linkF) writeRow_(wl, rr, { "Invoice": linkF });
      workIds.push(id); done.push(reg + " " + total);
    }
  });
  const il = getFleetSheet_(ss, "Invoices", INVOICE_LOG_HEADERS);
  appendRow_(il, { "Received": new Date(), "Invoice ID": body.scanId || "", "Supplier": inv.supplier || "", "Invoice no.": inv.number || "", "Invoice date": inv.date || "",
    "Currency": inv.currency || "", "Invoice total": Number(inv.total) || "", "Tax": Number(inv.tax) || "", "Vehicles": groups.map(function (g) { return prettyReg_(g.reg); }).join(", "),
    "Work IDs": workIds.join(", "), "Scanned by": u.name, "Differences": (body.flags || []).map(String).join("\n"), "Invoice": linkF, "Status": "Saved",
    "Notes": (body.note ? String(body.note) + "\n" : "") + done.join("\n") });
  writeFleet_(ss, fleetState_(ss), true);
  return { ok: true, saved: done, workIds: workIds };
}

/** 18:00 every day: the invoices scanned today, who scanned them, and the differences – to "Invoice report to". */
function sendInvoiceReport(previewTo) {
  const ss = SpreadsheetApp.getActiveSpreadsheet(), set = settings_(ss), tz = "Africa/Maputo";
  const to = previewTo || String(set["Invoice report to"] || "").split(/[,;\s]+/).filter(function (x) { return /@/.test(x); }).join(",");
  if (!to || !ss.getSheetByName("Invoices")) return "no invoices tab / nobody to send to";
  const day = Utilities.formatDate(new Date(), tz, "yyyy-MM-dd");
  const rows = table_(ss, "Invoices").rows.filter(function (r) { return r["Received"] instanceof Date && Utilities.formatDate(r["Received"], tz, "yyyy-MM-dd") === day; });
  if (!rows.length && !previewTo) return "no invoices today";
  const e = esc_, cur = e(set["Currency"] || "MZN"), withD = rows.filter(function (r) { return String(r["Differences"] || "").trim(); });
  const total = rows.reduce(function (t, r) { return t + (num_(r["Invoice total"]) || 0); }, 0);
  const F = "font-family:Inter,'Segoe UI',Roboto,Helvetica,Arial,sans-serif;";
  const link = function (f) { const m = String(f || "").match(/HYPERLINK\("([^"]+)"/); return m ? '<a href="' + m[1] + '" style="color:#011439;font-weight:700">View</a>' : ""; };
  const tr = function (r, bad) {
    return '<tr><td style="padding:8px;border-bottom:1px solid #eef1f4;vertical-align:top;white-space:nowrap">' + Utilities.formatDate(r["Received"], tz, "HH:mm") + "</td>" +
      '<td style="padding:8px;border-bottom:1px solid #eef1f4;vertical-align:top"><b>' + e(r["Scanned by"]) + "</b></td>" +
      '<td style="padding:8px;border-bottom:1px solid #eef1f4;vertical-align:top">' + e(r["Supplier"]) + (r["Invoice no."] ? "<br><span style=\"color:#64748b;font-size:12px\">no. " + e(r["Invoice no."]) + "</span>" : "") + "</td>" +
      '<td style="padding:8px;border-bottom:1px solid #eef1f4;vertical-align:top"><b>' + e(r["Vehicles"]) + "</b>" +
      (bad ? '<div style="color:#c62828;font-size:13px;margin-top:4px">⚠ ' + e(r["Differences"]).replace(/\n/g, "<br>⚠ ") + "</div>" : "") + "</td>" +
      '<td style="padding:8px;border-bottom:1px solid #eef1f4;vertical-align:top;text-align:right;white-space:nowrap">' + (num_(r["Invoice total"]) ? fmtNum_(num_(r["Invoice total"])) : "") + "</td>" +
      '<td style="padding:8px;border-bottom:1px solid #eef1f4;vertical-align:top">' + link(r["Invoice"]) + "</td></tr>";
  };
  const th = function (x, right) { return '<th style="text-align:' + (right ? "right" : "left") + ';font-size:11px;letter-spacing:.08em;text-transform:uppercase;color:#64748b;padding:8px;background:#f8fafc;border-bottom:1px solid #e2e8f0">' + x + "</th>"; };
  const tbl = function (list, bad) { return '<table cellpadding="0" cellspacing="0" width="100%" style="border-collapse:collapse;font-size:14px;' + F + '"><tr>' + th("Time") + th("Scanned by") + th("Supplier") + th("Vehicles") + th("Total (" + cur + ")", true) + th("") + "</tr>" + list.map(function (r) { return tr(r, bad); }).join("") + "</table>"; };
  let h = '<div style="' + F + 'color:#0f172a;max-width:900px">' +
    '<table cellpadding="0" cellspacing="0" width="100%"><tr><td bgcolor="#011439" style="background:#011439;border-bottom:3px solid #f5a623;padding:14px 18px;color:#fff;' + F + '"><b style="font-size:17px">Invoices scanned today</b><br><span style="color:#cbd5e1;font-size:13px">DM27 Fleet · ' + Utilities.formatDate(new Date(), tz, "d MMM yyyy") + "</span></td></tr></table>" +
    '<p style="font-size:15px;margin:16px 0">' + rows.length + " invoice" + (rows.length === 1 ? "" : "s") + " · " + fmtNum_(total) + " " + cur + " · " +
    (withD.length ? '<b style="color:#c62828">' + withD.length + " with differences to check</b>" : '<b style="color:#15803d">no differences found</b>') + "</p>";
  if (withD.length) h += '<h3 style="color:#c62828;font-size:14px;text-transform:uppercase;letter-spacing:.08em;margin:18px 0 6px">⚠ Check these</h3>' + tbl(withD, true);
  const okRows = rows.filter(function (r) { return withD.indexOf(r) < 0; });
  if (okRows.length) h += '<h3 style="color:#b7791f;font-size:14px;text-transform:uppercase;letter-spacing:.08em;margin:18px 0 6px">All invoices</h3>' + tbl(okRows, false);
  h += '<p style="color:#64748b;font-size:12px;margin-top:18px">Every line is on the vehicle\'s work and parts record, marked with who scanned it. To undo a wrong scan, delete its rows in the Work Log and set its Invoices row to Removed.</p></div>';
  sendMail_({ to: to, subject: (previewTo ? "[Preview] " : "") + "DM27 Fleet – invoices scanned " + Utilities.formatDate(new Date(), tz, "d MMM") + ": " + rows.length + (withD.length ? ", " + withD.length + " with differences" : ""), htmlBody: h, name: "DM27 Fleet" });
  return "sent to " + to + " (" + rows.length + " invoices)";
}
function invoiceReportPreview() { return sendInvoiceReport(Session.getEffectiveUser().getEmail()); }
