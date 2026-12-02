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
  if (p.action === "fleet") {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const login = loginFor_(ss, p.ckey);
    if (!login) return json_({ ok: false, error: "bad controller key" });
    try { return json_(controllerData_(ss, login)); } catch (err) { return json_({ ok: false, error: String(err) }); }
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
        const dsh = getSheet_(ss, "Defects");
        body.defects.forEach(function (d) {
          const r = Object.assign({ "Received": now }, d.row);
          r["Photo"] = photoLink_(byRef[d.ref], folder) || "";
          appendRow_(dsh, r);
        });
      }
    }
    // Email the fleet controller (never stops the report being saved)
    try { notifyController_(ss, body, row, !!old, folder, byRef); } catch (mailErr) { console.warn("controller email failed: " + mailErr); }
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
  h.forEach(function (k, i) { if (vals[i] === "X" || (vals[i] === "Yes" && /damage|Noises/i.test(k)) || (vals[i] === "No" && /^(Vehicle starts|Running well)$/.test(k))) sh.getRange(r, i + 1).setBackground("#fdeaea").setFontColor("#c62828").setFontWeight("bold"); });
}

function photoLink_(links, folder) {
  if (!links || !links.length) return null;
  return '=HYPERLINK("' + (links.length === 1 ? links[0] : folder.getUrl()) + '","View ' + (links.length === 1 ? "photo" : links.length + " photos") + '")';
}

// Edit: update this check's defect rows, keeping the workshop's Status / Action taken.
function updateDefects_(ss, body, byRef, folder, now) {
  const dsh = getSheet_(ss, "Defects"), h = headers_(dsh);
  const idCol = h.indexOf("Submission ID"), itemCol = h.indexOf("Item");
  const rows = {};
  if (dsh.getLastRow() > 1) {
    dsh.getRange(2, 1, dsh.getLastRow() - 1, h.length).getValues().forEach(function (v, i) {
      if (String(v[idCol]) === body.id) rows[v[itemCol]] = { r: i + 2, status: v[h.indexOf("Status")], action: v[h.indexOf("Action taken")] };
    });
  }
  const seen = {};
  (body.defects || []).forEach(function (d) {
    const item = d.row["Item"], link = photoLink_(byRef[d.ref], folder);
    seen[item] = true;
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
  MailApp.sendEmail({ to: to, subject: "Vehicle checks – Excel copy (" + open + " open defects)",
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
const SUPERVISOR_HEADERS = ["Site", "Name", "Email", "Receives", "Active"];
const WORK_TYPES = ["Service", "Repair", "Service + Repair", "Tyres", "Inspection", "Bodywork", "Other"];
const INVOICE_FOLDER_NAME = "Vehicle Invoices";
const DEFAULT_SETTINGS = [
  ["Controller key", "", "Typed once into the controller page on the PC. Change it here to lock out old PCs."],
  ["Email test mode", "YES", "YES = every report goes only to the test address below, marked with who it would have gone to. Set to NO to email the real supervisors."],
  ["Test emails go to", "", "Your address for test-mode emails."],
  ["Due soon (km)", 1000, "A service counts as 'due soon' within this many km."],
  ["Due soon (days)", 30, "…or within this many days of its date limit."],
  ["Expiry warning (days)", 30, "Documents expiring within this many days are listed."],
  ["Currency", "MZN", "Shown on costs."]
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
  ["ACN 869 MC", "Mazda BT50", "Maputo", "No", "", 6, "", "", "In Maputo service-report folder but not in the service schedule – set Active to Yes if it is in use"],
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
function fmtDate_(d) { return d ? Utilities.formatDate(d, SpreadsheetApp.getActive().getSpreadsheetTimeZone(), "dd MMM yyyy") : ""; }
function fmtNum_(n) { return n === null || n === undefined || n === "" ? "" : Number(n).toLocaleString("en-GB", { maximumFractionDigits: 0 }); }
function esc_(s) { return String(s === null || s === undefined ? "" : s).replace(/[&<>"]/g, function (c) { return { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]; }); }

/** Reads a tab as objects keyed by header (plus _r = sheet row). Formulas are returned for HYPERLINK cells. */
function table_(ss, name) {
  const sh = ss.getSheetByName(name);
  if (!sh || sh.getLastRow() < 2) return { sh: sh, h: sh ? headers_(sh) : [], rows: [] };
  const h = headers_(sh), rg = sh.getRange(2, 1, sh.getLastRow() - 1, h.length), v = rg.getValues();
  return { sh: sh, h: h, rows: v.map(function (r, i) { const o = { _r: i + 2 }; h.forEach(function (k, j) { o[k] = r[j]; }); return o; }) };
}

function settings_(ss) {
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
function fleetState_(ss) {
  const set = settings_(ss), today = dayStart_(new Date());
  const fleet = table_(ss, "Fleet").rows.filter(function (v) { return normReg_(v["Matrícula"]); });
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
    v.checks.push({ date: d, km: km, type: c["Check type"], result: c["Result"], starts: c["Vehicle starts"] || "", running: c["Running well"] || "",
      knowsWhy: c["Knows why it won't start"] || "", by: [c["Inspector"], c["Second person (lights)"]].filter(String).join(" / "), sid: String(c["Submission ID"] || "") });
    if (km) v.kms.push({ km: km, date: d });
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
    v.lastCheck = v.checks.length ? v.checks[v.checks.length - 1].date : null;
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
    MailApp.sendEmail(to, subj, "This email needs HTML to display. Open the live sheet: " + ss.getUrl(), opts);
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
        item: d["Item"], problem: d["Problem"], status: d["Status"] || "Open", by: d["Reported by"], photo: photoUrl[d._r] || "" });
    });
  });
  const wl = table_(ss, "Work Log").rows, pu = table_(ss, "Parts Used").rows;
  const workshops = {}; wl.forEach(function (w) { if (w["Workshop"]) workshops[w["Workshop"]] = 1; });
  const parts = {}; pu.forEach(function (p) { if (p["Part"]) parts[p["Part"]] = { partNo: p["Part no."], unit: p["Unit cost"] }; });
  const seen = {}; state.list.forEach(function (v) { seen[normReg_(v.reg)] = 1; });
  const recent = wl.filter(function (w) { return login.all || seen[normReg_(w["Matrícula"])]; }).slice(-25).reverse().map(function (w) {
    return { date: fmtDate_(asDate_(w["Date"])), reg: w["Matrícula"], type: w["Type"], workshop: w["Workshop"], total: num_(w["Total cost"]), work: String(w["Work done"] || "").split("\n")[0] };
  });
  // the newest driver checks, latest received first, for the front of the vehicle page
  const tz = ss.getSpreadsheetTimeZone(), siteOf = {};
  state.list.forEach(function (v) { siteOf[normReg_(v.reg)] = v; });
  const checks = table_(ss, "Checklists").rows.filter(function (c) { return login.all || seen[normReg_(c["Matrícula"])]; }).map(function (c) {
    const rec = c["Received"] instanceof Date ? c["Received"] : asDate_(c["Date"]), v = siteOf[normReg_(c["Matrícula"])];
    return { t: rec ? rec.getTime() : 0, received: rec ? Utilities.formatDate(rec, tz, "dd MMM yyyy HH:mm") : "", date: fmtDate_(asDate_(c["Date"])),
      reg: v ? v.reg : prettyReg_(c["Matrícula"]), make: v ? v.make : c["Vehicle"], site: v ? v.site : c["Department"], km: num_(c["Km"]),
      by: [c["Inspector"], c["Second person (lights)"]].filter(String).join(" / "), type: c["Check type"], result: c["Result"],
      problems: num_(c["Problems"]) || 0, details: String(c["Problem details"] || ""), starts: c["Vehicle starts"] || "", running: c["Running well"] || "",
      warnings: String(c["Warnings"] || ""), edits: num_(c["Edits"]) || 0, notes: String(c["Controller notes"] || ""), id: String(c["Submission ID"]) };
  }).sort(function (a, b) { return b.t - a.t; }).slice(0, 40);
  return { ok: true, fleet: fleet, defects: defects, workshops: Object.keys(workshops).sort(), parts: parts, recent: recent,
    checks: checks, types: WORK_TYPES, currency: state.set["Currency"],
    me: { name: login.name, all: login.all, groups: login.groups,
      groupSites: groups_(ss).reduce(function (o, g) { o[g.name] = g.sites; return o; }, {}) } };
}

/** The newest driver check on a vehicle, for the controller's vehicle page (starting first). */
function lastCheckInfo_(v) {
  if (!v.checks.length) return null;
  const c = v.checks.slice().sort(function (a, b) { return (a.date || 0) - (b.date || 0); }).pop();
  return { date: c.date ? fmtDate_(c.date) : "", km: c.km || null, type: c.type || "", result: c.result || "", starts: c.starts,
    running: c.running, knowsWhy: c.knowsWhy, by: c.by, sid: c.sid, days: c.date ? daysBetween_(c.date, new Date()) : null };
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
function isoDate_(d) { return d ? Utilities.formatDate(d, SpreadsheetApp.getActive().getSpreadsheetTimeZone(), "yyyy-MM-dd") : ""; }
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
  const fleetRows = table_(ss, "Fleet").rows.filter(function (v) { return normReg_(v["Matrícula"]); });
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
      .map(function (k) { const pn = r[k + " – qty & part no."]; return k + (pn ? " (" + pn + ")" : ""); });
    jobs.push({ id: "SR-" + sid, date: isoDate_(asDate_(r["Date"])), reg: prettyReg_(r["Matrícula"]), make: r["Vehicle"] || make[normReg_(r["Matrícula"])] || "",
      site: siteOf(r["Matrícula"]), type: r["Type of work"] || "Service", km: n(r["Km"]), workshop: r["Workshop / mechanic"] || "",
      work: String(r["Remarks"] || ""), parts: parts.join("\n"), partsCost: null, labour: null, other: null, total: null,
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
      .map(function (k) { const pn = s[k + " – qty & part no."]; return k + (pn ? " (" + pn + ")" : ""); });
    appendRow_(wl, { "Received": now, "Work ID": body.id, "Date": s["Date"], "Matrícula": prettyReg_(s["Matrícula"]),
      "Vehicle": fr ? fr["Make"] : (s["Vehicle"] || ""), "Site": fr ? String(fr["Site"] || "").trim() : "", "Type": s["Type of work"] || "Service",
      "Km": s["Km"] || "", "Workshop": s["Workshop / mechanic"] || "", "Work done": s["Remarks"] || "", "Parts": parts.join("\n"),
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
const CONTROLLER_PAGE_URL = "https://dm27com.github.io/vehicle-check/controller/";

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
    subj = (problems.length ? "⚠ " : "✓ ") + "Vehicle check " + reg + " – " + flag + (isEdit ? " (edited)" : "");
    banner = noStart ? ["#c62828", "⛔ Vehicle will not start"] : problems.length ? ["#c62828", "⚠ " + flag + " found"] : ["#1e8e4e", "✓ All OK"];
    h += line("Vehicle", esc_(reg + (veh ? " – " + veh : "")));
    h += line("Site / department", esc_(row["Department"]));
    h += line("Date", d(row["Date"]));
    h += line("Km", row["Km"] !== "" ? esc_(fmtNum_(row["Km"])) : "");
    h += line("Check type", esc_(row["Check type"]));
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
    '<p style="color:#5d6b7a;font-size:12px;margin-top:20px">Automatic email from Frota360. To change who gets these, edit "' + CONTROLLER_EMAIL_SETTING + '" on the Settings tab.</p></div>';
  MailApp.sendEmail(to, subj, "This email needs HTML to display. Open the sheet: " + ss.getUrl(), { htmlBody: html, name: "Frota360" });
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
      v.defects.some(function (d) { return d["Item"] === START_ITEM_ && String(d["Submission ID"]) === String(lc["Submission ID"]); });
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
    ".key{margin-top:6px;font-size:7pt;color:#5d6b7a}.brk{page-break-before:always}" +
    ".svc{font-size:6.8pt;line-height:1.2;white-space:nowrap;padding:2px 3px}.svc .k{font-weight:bold;font-size:7.2pt}.svc .sm{font-size:6.4pt}" +
    "h2{font-size:10pt;color:#0b2a40;margin:10px 0 4px;border-bottom:1px solid #0b2a40}" +
    ".prob{color:#b71c1c;font-weight:bold}.grid2{display:flex;gap:10px}.grid2>div{flex:1}" +
    "</style>";
}
const F360_LOGO_ = "data:image/jpeg;base64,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";
function pageHead_(title, sub, ss) {
  return '<div class="hd"><img src="' + F360_LOGO_ + '" alt="Frota360" style="height:46px;width:auto;margin-right:10px;align-self:center"><div style="flex:1"><h1>' + esc_(title) + '</h1><div class="s">' + esc_(sub) + "</div></div>" +
    '<div class="r"><b>Frota360</b> · LBH<br>Printed ' + Utilities.formatDate(new Date(), ss.getSpreadsheetTimeZone(), "dd MMM yyyy HH:mm") + "</div></div>";
}
function d2_(d) { return d ? Utilities.formatDate(d, SpreadsheetApp.getActive().getSpreadsheetTimeZone(), "dd/MM/yy") : ""; }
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
      '<td class="n b">' + fmtNum_(v.nextKm) + "</td>" +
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
  const skip = ["Received", "Submission ID", "Work done", "Controller notes", "Problem details", "Remarks", "Photos", "Edits", "Last edited", "Submitted on phone", "App language"];
  const head = ["Check type", "Date", "Department", "Vehicle", "Matrícula", "Km", "Inspector", "Second person (lights)", "Regular driver",
    "Inspection expires", "Imposto expires", "Insurance expires", "Fire extinguisher expiry", "Next service due", "Result", "Problems", "Warnings",
    "Livrete & Título", "Insurance disc on windscreen", "Inspection disc on windscreen", "Imposto disc on windscreen", "Fire extinguisher"];
  const val = function (k) { const x = c[k]; return x instanceof Date ? fmtDate_(x) : String(x === null || x === undefined ? "" : x); };
  const probs = String(c["Problem details"] || "").split("\n").filter(String);
  const bad = function (k, x) { return x === "X" || (x === "Yes" && /damage|Noises/i.test(k)) || (x === "No" && /^(Vehicle starts|Running well)$/.test(k)); };
  const rest = t.h.filter(function (k) { return head.indexOf(k) < 0 && skip.indexOf(k) < 0 && k; });
  const half = Math.ceil(rest.length / 2);
  const itemTable = function (ks) {
    return "<table>" + ks.map(function (k) { const x = val(k); return "<tr><td>" + esc_(k) + '</td><td class="c ' + (bad(k, x) ? "bad" : x === "✓" ? "ok" : "") + '" style="width:70px">' + esc_(x || "–") + "</td></tr>"; }).join("") + "</table>";
  };
  const photo = linkOf_(c["Photos"]);
  let h = pageHead_("Driver check – " + val("Matrícula") + " – " + val("Date"), val("Vehicle") + " · " + val("Department") + " · " + val("Check type") + " check", ss);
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
  h += "<h2>Problems found (" + probs.length + ")</h2>" + (probs.length ? "<ul style=\"margin:2px 0 6px 16px;padding:0\">" + probs.map(function (p) { return '<li class="prob">' + esc_(p) + "</li>"; }).join("") + "</ul>" : '<p class="ok">None – all OK</p>');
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
function wrapDoc_(body, landscape) { return "<!DOCTYPE html><html><head><meta charset=\"utf-8\">" + pageCss_(landscape) + "</head><body>" + body + "</body></html>"; }
function pdfOf_(html, name) { return Utilities.newBlob(html, "text/html", name + ".html").getAs("application/pdf").setName(name + ".pdf"); }

/** GET ?action=report|checksheet|vchecks|ledger – printable pages for the controller and accounts pages. */
function printables_(ss, p) {
  const login = loginFor_(ss, p.ckey || p.akey);
  if (!login) return { ok: false, error: "bad key" };
  const wantPdf = p.format === "pdf";
  const out = function (html, name, landscape) {
    const doc = wrapDoc_(html, landscape);
    return wantPdf ? { ok: true, name: name + ".pdf", pdf: Utilities.base64Encode(pdfOf_(doc, name).getBytes()) } : { ok: true, html: doc };
  };
  if (p.action === "report") {
    const tab = Number(p.tab) || 1;
    let sites = null, title = "All groups";
    if (p.group && p.group !== ALL_GROUPS_) {
      if (!login.all && login.groups.indexOf(p.group) < 0) return { ok: false, error: "not your group" };
      sites = groupSites_(ss, p.group); title = p.group;
      if (!sites) return { ok: false, error: "unknown group" };
    } else if (!login.all) { sites = login.sites; title = login.groups.join(" + "); }
    const state = enrichState_(ss, fleetState_(ss));
    const html = tab === 1 ? tab1Html_(ss, state, sites, title) : tab === 2 ? tab2Html_(ss, state, sites, title)
      : tab === 5 ? tab5Html_(ss, state, sites, title, p.year, p.reg) : tab3Html_(ss, state, sites, title);
    return out(html, (tab === 5 ? "Parts used " + (p.year || "") + " – " : "Tab " + tab + " – ") + title, tab === 3);
  }
  const vehOk = function (reg) {
    const v = fleetState_(ss).byReg[normReg_(reg)];
    return v && canSee_(login, v.site);
  };
  if (p.action === "checksheet") {
    const c = table_(ss, "Checklists").rows.filter(function (r) { return String(r["Submission ID"]) === String(p.id); })[0];
    if (!c || !(login.all || vehOk(c["Matrícula"]))) return { ok: false, error: "not found" };
    return out(checkSheetHtml_(ss, p.id), "Driver check " + prettyReg_(c["Matrícula"]) + " " + d2_(asDate_(c["Date"])).replace(/\//g, "-"), false);
  }
  if (p.action === "checkrow") {
    const t = table_(ss, "Checklists"), c = t.rows.filter(function (r) { return String(r["Submission ID"]) === String(p.id); })[0];
    if (!c || !(login.all || vehOk(c["Matrícula"]))) return { ok: false, error: "not found" };
    return { ok: true, fields: checkFields_(ss, t, c) };
  }
  if (p.action === "vchecks") {
    if (!vehOk(p.reg)) return { ok: false, error: "not found" };
    const tz = ss.getSpreadsheetTimeZone();
    const list = table_(ss, "Checklists").rows.filter(function (c) { return normReg_(c["Matrícula"]) === normReg_(p.reg); }).map(function (c) {
      const rec = c["Received"] instanceof Date ? c["Received"] : asDate_(c["Date"]);
      return { id: String(c["Submission ID"]), t: rec ? rec.getTime() : 0, date: fmtDate_(asDate_(c["Date"])), received: rec ? Utilities.formatDate(rec, tz, "dd MMM yyyy HH:mm") : "",
        type: c["Check type"], result: c["Result"], problems: num_(c["Problems"]) || 0, by: c["Inspector"], starts: c["Vehicle starts"] || "" };
    }).sort(function (a, b) { return b.t - a.t; });
    return { ok: true, checks: list };
  }
  if (p.action === "ledger") {
    if (!vehOk(p.reg)) return { ok: false, error: "not found" };
    const h = ledgerHtml_(ss, p.reg, p.year);
    return h ? out(h, "Costs " + (p.year || new Date().getFullYear()) + " " + prettyReg_(p.reg), false) : { ok: false, error: "not found" };
  }
  return { ok: false, error: "unknown action" };
}

// ---------------------------------------------------------------- controller edits a driver checklist
const CHECK_LOCKED_ = ["Received", "Submission ID", "Submitted on phone", "App language", "Photos", "Edits", "Last edited", "Result", "Problems", "Warnings", "Matrícula", "Vehicle"];
const CHECK_TEXT_ = ["Problem details", "Remarks", "Work done", "Controller notes"];
const CHECK_DATES_ = ["Date", "Inspection expires", "Imposto expires", "Insurance expires"];
const badCheckVal_ = function (k, x) { return x === "X" || (x === "Yes" && /damage|Noises/i.test(k)) || (x === "No" && /^(Vehicle starts|Running well)$/.test(k)); };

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
    const name = "Frota360 " + g.name + " " + Utilities.formatDate(new Date(), tz, "yyyy-MM-dd");
    const subject = "Frota360 – " + g.name + " – " + when + ": " + vs.length + " vehicles, " + notOp + " not operational, " + over + " service overdue, " + docs + " document problems";
    const html = '<div style="font-family:Arial,sans-serif;font-size:14px;color:#1b2430"><p>Good morning,</p><p>Attached: the weekly <b>' + esc_(g.name) +
      "</b> fleet sheets (Tab 1 vehicles & documents, Tab 2 service status).</p><ul><li><b>" + notOp + "</b> not operational</li><li><b>" + over +
      "</b> service overdue by km</li><li><b>" + docs + "</b> expired documents or missing windscreen discs</li></ul>" +
      '<p style="color:#5d6b7a;font-size:12px">Automatic email from Frota360. To change who receives it, edit the Groups tab of the Vehicle Checks sheet.</p></div>';
    const to = test ? testTo : g.to.join(",");
    MailApp.sendEmail(to, test ? "[TEST – for " + g.to.join(", ") + "] " + subject : subject, "Weekly fleet sheets attached.",
      { htmlBody: html, attachments: [pdfOf_(doc.html, name)], name: "Frota360" });
    sent.push((test ? "TEST " : "") + g.name + " → " + to);
  });
  Logger.log(sent.join("\n"));
  return sent;
}

/** Tab 5 – parts used, by depot then vehicle (controller parts list, workshop service reports, supervisor-app reports). */
function tab5Html_(ss, state, sites, title, year, onlyReg) {
  const y = String(year || "").trim(), from = y ? new Date(Number(y), 0, 1) : null, to = y ? new Date(Number(y) + 1, 0, 1) : null;
  const inRange = function (d) { return !from || (d && d >= from && d < to); };
  const vs = vehiclesFor_(state, sites).filter(function (v) { return !onlyReg || normReg_(v.reg) === normReg_(onlyReg); }), byReg = {};
  if (onlyReg && vs.length) title = vs[0].reg + " (" + vs[0].make + ", " + vs[0].site + ")";
  vs.forEach(function (v) { byReg[normReg_(v.reg)] = { v: v, lines: [] }; });
  const add = function (reg, l) { const b = byReg[normReg_(reg)]; if (b && inRange(l.d)) b.lines.push(l); };
  // 1) parts entered on the controller page (structured)
  const withParts = {};
  table_(ss, "Parts Used").rows.forEach(function (p) {
    withParts[String(p["Work ID"])] = 1;
    add(p["Matrícula"], { d: asDate_(p["Date"]), part: String(p["Part"] || ""), detail: [p["Qty"] ? p["Qty"] + " ×" : "", p["Part no."]].filter(String).join(" "),
      where: p["Workshop"], cost: num_(p["Line cost"]), src: "Controller" });
  });
  // 2) parts written on workshop jobs (imported service reports etc.) that have no structured lines
  const costed = {};
  table_(ss, "Work Log").rows.forEach(function (w) {
    costed[String(w["Work ID"])] = 1;
    if (withParts[String(w["Work ID"])]) return;
    String(w["Parts"] || "").split("\n").map(function (x) { return x.trim(); }).filter(function (x) { return x && !/^no parts/i.test(x); }).forEach(function (line) {
      const m = line.match(/^(.+?)\s+[–-]\s+(.+)$/);
      add(w["Matrícula"], { d: asDate_(w["Date"]), part: m ? m[1] : line, detail: m ? m[2] : "", where: w["Workshop"], cost: null, src: "Workshop report" });
    });
  });
  // 3) supervisor-app service reports not yet in the Work Log
  table_(ss, "Service Records").rows.forEach(function (s) {
    if (costed["SR-" + s["Submission ID"]]) return;
    Object.keys(s).forEach(function (k) {
      if (!(k + " – qty & part no." in s)) return;            // only the part columns
      const pn = String(s[k + " – qty & part no."] || "").trim();
      if (s[k] === "✓" || (s[k] !== "X" && pn)) add(s["Matrícula"], { d: asDate_(s["Date"]), part: k, detail: pn, where: s["Workshop / mechanic"], cost: null, src: "Supervisor app" });
    });
  });
  let total = 0, count = 0, body = "", lastSite = null;
  vs.forEach(function (v) {
    const b = byReg[normReg_(v.reg)];
    b.lines.sort(function (a, c) { return (a.d || 0) - (c.d || 0); });
    if (!b.lines.length) return;
    if (v.site !== lastSite) { body += '<tr><td colspan="6" style="background:#0b3d5c;color:#fff;font-weight:bold;font-size:9pt">' + esc_(v.site) + "</td></tr>"; lastSite = v.site; }
    body += '<tr><td colspan="6" style="background:#e8eef4;font-weight:bold">' + esc_(v.reg) + ' <span class="sm">' + esc_(v.make) + " · " + b.lines.length + " part line" + (b.lines.length > 1 ? "s" : "") + "</span></td></tr>";
    b.lines.forEach(function (l) {
      count++; if (l.cost) total += l.cost;
      body += "<tr><td style=\"white-space:nowrap\">" + (l.d ? d2_(l.d) : "") + "</td><td>" + esc_(l.part) + "</td><td>" + esc_(l.detail) + "</td><td>" + esc_(l.where || "") +
        '</td><td class="sm">' + esc_(l.src) + '</td><td class="n">' + (l.cost ? fmtNum_(l.cost) : "") + "</td></tr>";
    });
  });
  return pageHead_("Parts used" + (y ? " " + y : "") + " – " + title, count + " part lines · by depot, then vehicle · Tab 5", ss) +
    "<table><tr><th>Date</th><th>Part</th><th>Qty / part no.</th><th>Workshop</th><th>From</th><th class=n>Cost " + esc_(state.set["Currency"] || "MZN") + "</th></tr>" +
    (body || '<tr><td colspan="6" class="grey">No parts recorded' + (y ? " in " + y : "") + "</td></tr>") + "</table>" +
    (total ? '<div class="key">Costed parts total: ' + fmtNum_(total) + " " + esc_(state.set["Currency"] || "MZN") + ". Parts from workshop reports and the supervisor app have no price until accounts enter the job cost.</div>" : "");
}

/** Does this job restart the service schedule? Only "Service" or "Service + Repair" – never Repair, Tyres, Bodywork…
 *  Supervisor reports sent before the "Type of work" question existed count as a service (blankIsService). */
function isServiceJob_(type, blankIsService) {
  const t = String(type || "").trim();
  if (!t) return !!blankIsService;
  return /service|revis/i.test(t);
}
